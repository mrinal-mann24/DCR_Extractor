# DCR Extractor

Reads every PDF in a Distributor Collection Report folder and writes `Distributor_Collection_Summary.xlsx`
(Cinema Name | Movie Name | Week Period | Net Amount | Deduction Amount | Total Amount). Images are ignored.

## Layout
| Path | What |
|---|---|
| `dcr_extract.py` | extraction engine + CLI |
| `app.py`, `static/index.html` | Flask backend + frontend |
| `data/manual_entries.csv` | figures for scanned PDFs (no text layer), one block per week |
| `data/cinema_aliases.csv` | `raw_name,canonical_name` to force a cinema spelling |
| `Dockerfile`, `docker-compose.yml` | VPS deploy (Traefik) |
| `run_app.bat`, `run.bat` | Windows local helpers |

## Run locally
    pip install -r requirements.txt
    python app.py              (or run_app.bat)       -> http://127.0.0.1:5000
    python dcr_extract.py "D:\...\DCR 06.11.26 TO 12.11.26"   (CLI; -o out.xlsx, --period "06-Nov-26 to 12-Nov-26")

Windows has no gunicorn: for a production-style local run use `pip install waitress` then
`waitress-serve --listen=127.0.0.1:5000 --threads=8 app:app`.

## Deploy on the VPS (Docker + Traefik)
Same pattern as the Payment Automation app: published on 127.0.0.1:3031, Traefik routes the host to it. No .env file needed.

1. `git clone <repo> && cd <repo>` on the VPS
2. `docker compose up -d --build`
3. Open `https://dcr.187-127-173-25.sslip.io` (host is in the labels of `docker-compose.yml`; change it there for a real domain)

Update: `git pull && docker compose up -d --build`. Only `data/*.csv` changed: `git pull && docker compose restart dcr-extractor`.

Notes
- Login: the app has no login of its own, so Traefik basic auth (user `admin`) is set in the labels. To change the password: `openssl passwd -apr1 'NEWPASS'`, paste the output in the `basicauth.users` label with every `$` doubled to `$$`.
- Port 3031 must be free on the VPS (Payment Automation uses 3030).
- One gunicorn worker on purpose: jobs live in memory. A restart drops unfinished jobs, so download the Excel first.
- Traefik v3 closes a request that takes longer than 60 s to arrive (`readTimeout`). On a slow link a 180-PDF upload can hit that. Fix in Traefik static config: `entryPoints.websecure.transport.respondingTimeouts.readTimeout: 600s`.
- `data/manual_entries.csv` holds real collection figures: use a private repo.

## Output
- Sheet `Collection Report`: the table. Yellow rows need a manual look (hover the cell for the reason).
- Sheet `Audit`: per file, layout, how Net and Deduction were read, flags, notes and the checks that passed.

## Checks on every PDF
1. Net - Deduction = Total
2. The 7 daily nets printed in the report add up to the weekly Net
3. The Grand Total row contains the Net
4. Net and Deduction are numbers actually printed in the PDF
5. A report date (or the weekday table) falls inside the selected week; print and generated-on time stamps do not count
6. No duplicate Cinema + Movie + Week rows

A row is OK only when it passes what applies to it; anything else is REVIEW (needs a human) or MANUAL (typed in from a scan).

## Weekly routine for scanned PDFs
Add rows to `data/manual_entries.csv` with the `period` column set (e.g. `13-Nov-26 to 19-Nov-26`).
Rows for another week are ignored, so an old scan figure can never leak into a new week; the file is flagged instead.
Columns: `file,period,cinema,movie,week,net,deduction,note`. Leave `deduction` blank if unknown (Total stays blank and the row is flagged).

## New layout from a new theatre
The file shows up flagged (NET NOT FOUND or a failed check). Add a parser in `amounts()` / `header()`; `detect_family()` picks the layout.
