# B/C Grade Daily Monitor

A browser-based daily B/C grade monitoring and monthly PowerPoint deck builder.

## Features
- Daily entry by date, building (A–D), line (1–17), and sub-line (-1/-2)
- B-grade and C-grade quantities with automatic total
- Findings, corrective action, recorder, and evidence filename references
- Dashboard with building, line, and daily trend summaries
- Searchable records and CSV export
- Monthly PowerPoint generation (requires internet access for PptxGenJS CDN)

## Run locally
Open `index.html` in a modern browser.

## Deploy with GitHub Pages
1. Open repository **Settings → Pages**.
2. Under **Build and deployment**, choose **GitHub Actions** as the source.
3. Pushes to the `main` branch will deploy the site using the included workflow.
4. When the first workflow completes, open the Pages URL shown under **Settings → Pages**.

## Important data/storage note
This starter version stores records in the browser's localStorage. Data is not synchronized between users or devices. Evidence images are previewed locally and only their filenames are saved; actual image files are not uploaded to shared cloud storage. Before team-wide production use, connect a shared database with authentication and object storage for evidence uploads.

## Factory structure
Four buildings (A, B, C, D), each with 17 lines and two sub-lines per line (34 sub-lines per building).
