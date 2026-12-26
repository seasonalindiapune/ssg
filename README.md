# Shree Siddhivinayak Group — Housekeeping & Smart Evidence Portal

A lightweight, mobile-first Housekeeping Activity Tracking & Smart Evidence Web Portal hosted on **GitHub Pages** and backed by **Google Drive & Google Sheets**.

## Live Database Links (Configured in `Code.gs`)
- **Photos Folder (Google Drive):** https://drive.google.com/drive/folders/1jtp5zMSiR3vSq8X3c_F08X9dLjUFtvxa
- **Database Sheet (Google Sheets):** https://docs.google.com/spreadsheets/d/1YZPIdrtvnD4bADhReSpZmGfs8V8u9-L1nnfIW01eues/edit

## One-Time Apps Script Deployment
1. Open the Google Sheet above → **Extensions → Apps Script**.
2. Paste `Code.gs` (the real Drive Folder ID is already filled in).
3. Click **Deploy → New deployment → Select type: Web app**.
4. Set **Execute as:** `Me` and **Who has access:** `Anyone`.
5. Click **Deploy**, authorize permissions, and copy the `/exec` URL.
6. In the portal, log in as **Admin** (`9000000001`) → **DB & Server Backend** → switch to **Remote Server API** → paste the `/exec` URL → **Save Config**.

## Demo Logins
- **Employee:** `9876543210` (Rajesh Sharma), `9876543211` (Sunita Patil), `9876543212` (Vikram Kale), `9876543213` (Priya Deshmukh)
- **Admin:** `9000000001` (Facility Admin)
