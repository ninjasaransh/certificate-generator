# Certificate Generator

Connects to a Google Sheet, overlays row data onto a certificate image template, and exports one PDF per row.

## Setup

1. **Install Python dependencies:**
   ```
   pip install -r requirements.txt
   ```

2. **Set up Google OAuth (one-time):**
   - Go to https://console.cloud.google.com/
   - Create a project → enable **Google Sheets API** and **Google Drive API**
   - Configure the OAuth consent screen (add yourself as a test user)
   - Create credentials → **OAuth Client ID** → type **Desktop app**
   - Download the JSON and save it as `credentials.json` in this folder

3. **Run the app:**
   ```
   python app.py
   ```

## Building the EXE

```
python -m PyInstaller --noconfirm --onefile --windowed --name "CertificateGenerator" app.py
```

The exe is created in the `dist\` folder.

## Distributing just the EXE (no setup for users)

The exe works with **zero setup** if the Google Sheet is shared publicly:

1. In Google Sheets: **Share → Anyone with the link → Viewer**
2. Send users only `CertificateGenerator.exe`
3. Users paste the sheet link into the app and click **Connect & Load** — no Google Cloud setup, no credentials file, no login needed.

If you need a **private** sheet, place a `credentials.json` next to the exe (OAuth flow, see Setup above).

## Over-the-Air Updates (GitHub Releases)

1. In `app.py`, set `GITHUB_REPO = "yourusername/repo-name"` and bump `APP_VERSION` (e.g. `"1.1.0"`).
2. Rebuild the exe (command above).
3. On GitHub, create a **Release** with tag `v1.1.0` and attach `CertificateGenerator.exe` as an asset.
4. Users' apps check GitHub on startup — when a newer tag appears, they get an "Update now?" prompt, the new exe downloads, replaces the old one, and relaunches automatically.

Update checks fail silently (no internet / no repo = app works normally).

## Usage

1. Paste your **Google Sheet URL** and click **Connect & Load** (a browser window opens for Google login the first time).
2. Browse to your **certificate template** image (PNG/JPG).
3. In the layout editor: select a column from the list, then **click on the preview image** where that field should appear. Adjust font size/color before clicking.
4. Click **Save Layout** so positions persist between runs.
5. Click **Generate PDFs** — one PDF per sheet row is written to the output folder, named after the first column.

## Notes

- The first row of the sheet must contain column headers.
- Layout positions are saved in `layout.json`; OAuth token is cached in `token.json`.
- For best results, make the template image the same size as your final PDF page (e.g. 2480×1754 px for A4 landscape at 150 DPI).