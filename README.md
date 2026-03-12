# Equip Auditor

Ecosys vs HCSS equipment cost comparison workbook generator — Version 6 format.

## What it does
Upload Ecosys Transaction Detail Inquiry exports and HCSS Equipment Detail Grid exports for one or more jobs. Click Generate. Download a fully formatted Excel workbook matching the V6 standard.

## Deploy to Streamlit (free, 3 steps)

### Step 1 — Put these files on GitHub
1. Go to github.com and create a free account if you don't have one
2. Click **New repository** → name it `equip-auditor` → set to Public → Create
3. Upload these 3 files: `app.py`, `builder.py`, `requirements.txt`

### Step 2 — Deploy on Streamlit Community Cloud
1. Go to share.streamlit.io and sign in with your GitHub account
2. Click **New app**
3. Select your `equip-auditor` repo, branch `main`, file `app.py`
4. Click **Deploy**

### Step 3 — Share the link
Streamlit gives you a URL like:  
`https://your-username-equip-auditor-app-xxxx.streamlit.app`

Share that link with anyone. No login required to use the app.

## Files
- `app.py` — Streamlit frontend
- `builder.py` — Workbook builder (V6 format, exact fills/fonts/widths)
- `requirements.txt` — Python dependencies

## Supported exports
- **Ecosys**: Transaction Detail Inquiry (.xlsx)
- **HCSS**: Equipment Detail Grid (.xlsx)
