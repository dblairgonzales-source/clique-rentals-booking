# Clique Dance Studio — Booking Site

## Repo structure
```
clique-booking/
├── public/
│   └── index.html     ← the entire site
├── vercel.json        ← Vercel config
├── .gitignore
└── README.md
```

## Deploy steps

### 1. Google Apps Script (do this first)
1. Create a Google Sheet → copy the Spreadsheet ID from the URL
2. Create a Google Drive folder called **Clique — Payment Proofs** → copy its ID
3. Go to Extensions → Apps Script → paste `Code.gs` (keep this file local, do not commit)
4. Replace `YOUR_SPREADSHEET_ID_HERE` and `YOUR_DRIVE_FOLDER_ID_HERE`
5. Run `setupSheets()` once
6. Deploy → New deployment → Web App → Execute as: Me → Anyone
7. Copy the Web App URL

### 2. Update index.html
In `public/index.html` find and replace:
```
YOUR_APPS_SCRIPT_WEB_APP_URL_HERE
```
with your Web App URL from step 7.

### 3. Push to GitHub → Deploy on Vercel
- Import repo on vercel.com
- Framework: **Other**
- Output directory: `public` (auto-detected)
- Deploy
