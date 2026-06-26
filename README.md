# Clip Review Studio

A small, self-contained **local web app** to review video clips, read their transcript,
**capture screenshots** / **record video segments**, annotate them (Flow, Scenario, Testcase,
System, Description, Comment), and **export to Excel** — organised per date.

Runs as a single Python file (stdlib HTTP server) or via Docker. No cloud, no database.

---

## 1. Folder / data layout
The app reads & writes these folders (mounted as volumes in Docker):

```
<data>/
├── ORIGINAL-RECORD/     # input video clips, named YYYYMMDD_<clip>.mp4  (read-only)
├── TRANSCRIPT/<clip>/<clip>.csv   # optional transcript per clip       (read-only)
├── EDIT-EXCEL/          # drop .xlsx here to re-open/edit old work
└── OUTPUT/              # created by the app: screenshots, recordings, captures, exports
    └── <YYYYMMDD>/
        ├── screenshots/*.png
        ├── recordings/*.webm
        ├── captures.json          # your NEW work (manual store)
        ├── captures_auto.json     # auto-extracted work (optional)
        └── <date>_review.xlsx     # Excel export
```
> Filenames must start with a date: `20260525_1.mp4` → date **2026-05-25**, clip **1**.

---

## 2. Run locally (without Docker)
Requirements: **Python 3.9+**. For Excel export with embedded images: `openpyxl`, `pillow`.

```bash
pip install -r requirements.txt          # openpyxl + pillow (optional but recommended)
python clip_review_studio.py             # then open http://localhost:8000
```
Put the script in the same folder as `ORIGINAL-RECORD/` and `TRANSCRIPT/` (or set `CRS_DATA`, below).
Use **Chrome or Edge** for the video-recording feature.

---

## 3. Run with Docker  (recommended for sharing)
Requirements: Docker + Docker Compose.

```bash
# 1) put your data folders next to docker-compose.yml (ORIGINAL-RECORD, TRANSCRIPT, ...)
#    OR copy .env.example -> .env and set DATA_DIR to where your data lives
cp .env.example .env        # optional; edit DATA_DIR if data is elsewhere

# 2) build & start
docker compose up -d --build

# 3) open the app
#    http://localhost:8000          (same machine)
#    http://<this-machine-ip>:8000  (others on the network)

# logs / stop
docker compose logs -f
docker compose down
```

Build the image only (no compose):
```bash
docker build -t clip-review-studio .
docker run -d -p 8000:8000 \
  -e CRS_DATA=/data \
  -v "$PWD/ORIGINAL-RECORD:/data/ORIGINAL-RECORD:ro" \
  -v "$PWD/TRANSCRIPT:/data/TRANSCRIPT:ro" \
  -v "$PWD/OUTPUT:/data/OUTPUT" \
  -v "$PWD/EDIT-EXCEL:/data/EDIT-EXCEL" \
  --name clip-review-studio clip-review-studio
```

---

## 4. Configuration (environment variables)
| Variable | Default | Meaning |
|---|---|---|
| `CRS_DATA` | folder of the script | Root that contains the data subfolders |
| `CRS_HOST` | `127.0.0.1` (Docker: `0.0.0.0`) | Bind address |
| `CRS_PORT` | `8000` | Port |
| `CRS_VIDEOS` / `CRS_TRANSCRIPTS` / `CRS_OUTPUT` / `CRS_EDIT` | derived from `CRS_DATA` | Override individual folders |
| `DATA_DIR` (compose only) | `.` | Host folder mounted into the container |

---

## 5. Using the app
1. **Landing page** → choose **New work** or **Edit old work**.
2. **New work**: put `.mp4` in `ORIGINAL-RECORD`; pick a clip; play; tick **Flow** / **Scenario** as needed;
   set **Testcase / System / Description / Comment**; press **Capture (C)** or **Record (R)**.
3. **Edit old work**: pick a saved project (auto/manual) or an `.xlsx` from `EDIT-EXCEL`,
   edit in the grid, then **Export Excel**.
4. **Import test cases** (top-right, in edit mode): upload a CSV/XLSX of test IDs for Testcase autocomplete.
5. **🏠 กลับหน้าแรก / Home** returns to the landing page.

---

## 6. Push to GitHub (web part only)
Data & generated outputs are excluded by `.gitignore` (videos/transcripts/OUTPUT are **not** committed).
```bash
git init
git add clip_review_studio.py Dockerfile docker-compose.yml requirements.txt \
        .dockerignore .gitignore .env.example README.md
git commit -m "Clip Review Studio (web app + Docker)"
git branch -M main
git remote add origin https://github.com/<you>/<repo>.git
git push -u origin main
```
Others clone the repo, add their own `ORIGINAL-RECORD/` + `TRANSCRIPT/` (or set `DATA_DIR`), then `docker compose up -d --build`.

---

## Notes
- Video **recording** uses the browser MediaRecorder API → **Chrome/Edge** recommended; output is `.webm`.
- Recordings are saved to `OUTPUT/<date>/recordings/` (not embedded in Excel — Excel embeds images only).
- "Future work": push results to Zephyr/Jira from the imported test-case list.
