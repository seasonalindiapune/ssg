# Shree Siddhivinayak Group — Housekeeping & Smart Evidence Portal

A lightweight, mobile-first Housekeeping Activity Tracking & Smart Evidence Web Portal hosted on **GitHub Pages** and backed by **Google Drive & Google Sheets**.

## Live Database Links (Configured in `Code.gs` & `index.html`)
- **Database Sheet (Google Sheets):** https://docs.google.com/spreadsheets/d/1-lVE751unv9RE5Httm58vencLOGj-AKmtTizuC9JNi4/edit
- **Photos Folder (Google Drive):** https://drive.google.com/drive/folders/10kdc1ibgnka7Lrofkjv5d2WlT40MEUhF

## Required Sheet Tabs (Row 1 Headers)
- `Employees`: `id | name | mobile | role | defaultShift | status`
- `Admins`: `id | name | mobile | role`
- `Attendance`: `timestamp | staffId | staffName | shift | type | clockTime`
- `TimeRequests`: `id | staffId | staffName | type | requestedTime | reason | status | adminRemark | createdAt`
- `Evidence`: `id | staffName | area | notes | photoUrl | status | adminRemark | createdAt`

## One-Time Apps Script Deployment
1. Open the Google Sheet above → **Extensions → Apps Script**.
2. Paste `Code.gs` (both IDs are already filled in).
3. Click **Deploy → New deployment → Select type: Web app**.
4. Set **Execute as:** `Me` and **Who has access:** `Anyone`.
5. Click **Deploy**, authorize permissions, and copy the `/exec` URL.
6. Paste that `/exec` URL into `DEFAULT_SERVER_API_URL` near the top of `<script>` in `index.html` (or in **Admin → DB & Server Backend → Remote Server API**).

## Demo Logins
- **Employee:** `9876543210` (Rajesh Sharma), `9876543211` (Sunita Patil), `9876543212` (Vikram Kale), `9876543213` (Priya Deshmukh)
- **Admin:** `9000000001` (Facility Admin)
