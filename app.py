#!/usr/bin/env python3
"""
DCR Extractor web app.  Run:  python app.py   then open http://127.0.0.1:5000
Serves the frontend from ./static and exposes the extraction engine (dcr_extract.py) as a small JSON API.
Everything runs on this PC. Nothing is sent anywhere else.
"""
import io, os, re, shutil, tempfile, threading, time, uuid, webbrowser
from flask import Flask, jsonify, request, send_file, send_from_directory
import dcr_extract as dx

HERE = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, static_folder=os.path.join(HERE, 'static'), static_url_path='/static')
app.config['MAX_CONTENT_LENGTH'] = 1024 * 1024 * 1024
JOBS, LOCK = {}, threading.Lock()
EDITABLE = ('cinema', 'movie', 'week', 'net', 'ded')


def safe_name(s, default='upload'):
    s = re.sub(r'[^\w .\-]', '', (s or '').strip())[:120].strip(' .')
    return s or default


def public_row(i, r, period):
    wk = 'Week %s (%s)' % (r['week'] if r['week'] is not None else '?', period)
    return dict(id=i, file=r['file'], cinema=r['cinema'], movie=r['movie'], week=r['week'], weekPeriod=wk,
                net=r['net'], ded=r['ded'], total=r['total'], status=r['status'], flags=r['flags'], notes=r['notes'],
                layout=r['fam'], how=r['how'], nameSource=r['src'], verified=r.get('verified', []))


def summary(job):
    rows = job['rows']
    s = lambda k: round(sum((r[k] or 0) for r in rows), 2)
    cnt = lambda st: sum(1 for r in rows if r['status'] == st)
    return dict(rows=len(rows), net=s('net'), ded=s('ded'), total=s('total'), ok=cnt('OK'), manual=cnt('MANUAL'),
                review=cnt('REVIEW'), edited=cnt('EDITED'), files=job['total'], ignored=len(job['skipped']))


def run_job(job, work, tmp):
    def progress(done, total, name):
        job.update(done=done, total=total, current=name)
    try:
        job['status'] = 'running'
        rows, period, skipped = dx.extract_folder(work, job['period_in'], progress=progress)
        job.update(rows=rows, period=period, skipped=job['ignored_in'] + skipped, status='done', finished=time.time())
    except Exception as e:                                             # surfaced to the UI
        job.update(status='error', error='%s: %s' % (type(e).__name__, e), finished=time.time())
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def purge():
    cutoff = time.time() - 6 * 3600
    with LOCK:
        for k in [k for k, j in JOBS.items() if j['created'] < cutoff]: JOBS.pop(k, None)


@app.get('/')
def index():
    return send_from_directory(app.static_folder, 'index.html')


@app.get('/api/health')
def health():
    return jsonify(ok=True, engine='dcr_extract', jobs=len(JOBS))


@app.post('/api/jobs')
def create_job():
    purge()
    files = request.files.getlist('files')
    if not files: return jsonify(error='No files received.'), 400
    period_in = (request.form.get('period') or '').strip() or None
    tmp = tempfile.mkdtemp(prefix='dcr_')
    work = os.path.join(tmp, safe_name(request.form.get('folder_name')))
    os.makedirs(work)
    saved, ignored = 0, []
    for f in files:
        base = os.path.basename((f.filename or '').replace('\\', '/'))
        if not base.lower().endswith('.pdf'): ignored.append(base); continue
        dest = os.path.join(work, base)
        if os.path.exists(dest): dest = os.path.join(work, '%d_%s' % (saved, base))
        f.save(dest); saved += 1
    try:
        if not saved: raise ValueError('No PDF files found in the upload.')
        dx.parse_period(work, period_in)                                 # fail fast on a bad folder name / period
    except ValueError as e:
        shutil.rmtree(tmp, ignore_errors=True)
        return jsonify(error=str(e), needPeriod=True), 400
    ignored += [x for x in request.form.getlist('ignored') if x]
    job = dict(id=uuid.uuid4().hex[:12], status='queued', done=0, total=saved, current='', rows=None, period=None,
               skipped=[], error=None, created=time.time(), period_in=period_in, ignored_in=ignored)
    with LOCK: JOBS[job['id']] = job
    threading.Thread(target=run_job, args=(job, work, tmp), daemon=True).start()
    return jsonify(id=job['id'], total=saved)


def get_job(jid):
    j = JOBS.get(jid)
    if not j: raise KeyError
    return j


@app.get('/api/jobs/<jid>')
def job_status(jid):
    try: j = get_job(jid)
    except KeyError: return jsonify(error='Unknown job'), 404
    out = dict(id=j['id'], status=j['status'], done=j['done'], total=j['total'], current=j['current'], error=j['error'])
    if j['status'] == 'done':
        out.update(period=j['period'], skipped=j['skipped'], summary=summary(j),
                   rows=[public_row(i, r, j['period']) for i, r in enumerate(j['rows'])])
    return jsonify(out)


@app.patch('/api/jobs/<jid>/rows/<int:i>')
def edit_row(jid, i):
    try: j = get_job(jid)
    except KeyError: return jsonify(error='Unknown job'), 404
    if j['status'] != 'done' or not (0 <= i < len(j['rows'])): return jsonify(error='Row not available'), 404
    r, body = j['rows'][i], request.get_json(silent=True) or {}
    try:
        for k, v in body.items():
            if k not in EDITABLE: continue
            if k in ('cinema', 'movie'):
                v = (v or '').strip()
                if k == 'cinema' and not v: raise ValueError('Cinema name cannot be empty')
                r[k] = v or None
            elif k == 'week':
                r[k] = None if v in (None, '') else int(v)
            else:
                r[k] = None if v in (None, '') else round(float(str(v).replace(',', '')), 2)
    except (ValueError, TypeError) as e:
        return jsonify(error='Invalid value: %s' % e), 400
    r['total'] = None if (r['net'] is None or r['ded'] is None) else round(r['net'] - r['ded'], 2)
    if r['status'] in ('REVIEW', 'MANUAL', 'OK'):
        if 'edited in the app' not in r['notes']: r['notes'].append('edited in the app')
        r['status'] = 'EDITED'
    return jsonify(row=public_row(i, r, j['period']), summary=summary(j))


@app.get('/api/jobs/<jid>/download')
def download(jid):
    try: j = get_job(jid)
    except KeyError: return jsonify(error='Unknown job'), 404
    if j['status'] != 'done': return jsonify(error='Not finished'), 409
    buf = io.BytesIO()
    dx.write_excel(j['rows'], j['period'], buf, j['skipped'])
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='Distributor_Collection_Summary.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
    port = int(os.environ.get('PORT', '5000'))
    url = 'http://127.0.0.1:%d' % port
    print('\n  DCR Extractor is running at %s  (Ctrl+C to stop)\n' % url)
    if not os.environ.get('NO_BROWSER'): threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    app.run(host='127.0.0.1', port=port, threaded=True)
