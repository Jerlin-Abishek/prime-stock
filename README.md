# Prime Stock — Website & Installable App (Godown, Office & Client Tracker)

A complete **Website + Installable Mobile/Desktop App (PWA)** designed for cinema equipment & office stock holders to track **Godown**, **Office**, **Ready to Ship**, and **Client Side** materials — from small parts (KU / SPG boards, lamps, filters) to big main units (cinema projectors) — with **Combined Product & Faulty Part Replacement tracking** and **Google Drive + Excel (`.xlsx`) team sync** (zero `.json` files).

---

## Key Capabilities

1. **3 Main Zones + Ready-to-Ship View**:
   - **Godown** (warehouse, spares, faulty rack)
   - **Office** (assembly bay, testing, repair bench, Ready to Ship staging)
   - **Client Side** (shipped & installed at client theatres)
2. **Small Parts to Big Units (`Item Scale`)**:
   - Track **Big Units** (Cinema Projectors, Servers), **Medium Components** (Lenses, Speakers), and **Small Parts** (KU / SPG Boards, Xenon Lamps, Filters, Cables) including bulk quantities with partial moves.
3. **Combined Product & Faulty Swap Logic**:
   - When you take a spare (e.g., **KU / SPG Board** or **Xenon Lamp**) from **Godown** to **Office** and fix it into a **Cinema Projector**, it is absorbed into that projector so it is tracked as **1 Combined Product** (no double-counting in loose stock).
   - **Handles BOTH faulty scenarios**:
     - **Old Faulty Part Exists**: Remove either an already-tracked part or log an original factory faulty part directly into `Godown Faulty Rack` / `Office Repair Bench` as `Faulty`.
     - **No Faulty Part / Not Present**: Direct install without creating fake faulty records.
   - Moving/shipping the projector to **Client Side** automatically moves all parts fixed inside it together as 1 unit.
   - Searching any serial number finds it even if it is installed *inside* a projector.
4. **Teammate Gmail + Google Drive + Excel (`.xlsx`) Only**:
   - **1-Click Download Excel (`.xlsx`)** with 4 clean tabs (`All_Stock`, `Combined_Parts_Inside`, `Movement_History`, `Summary_Report`).
   - **Import / Restore directly from Excel (`.xlsx`)** — no `.json` files needed.
   - **Live Google Drive / Google Sheets Sync** shared with all teammates' Gmail accounts + **1-Click Save `.xlsx` Snapshot to Google Drive**.

---

## 1. Run Locally (Right Now)

Because ES modules and PWA features require HTTP (not `file://`), run a quick local server from this folder:

```powershell
npx -y serve "d:\App projects\prime_stock"
```

Then open the shown `http://localhost:3000` link in Chrome/Edge.

---

## 2. Host as a Live Website + Install as Phone / Desktop App

### Publish Website (Free, 1 Minute)
Upload the `prime_stock` folder to any free static host with HTTPS:
- **Netlify Drop**: Go to https://app.netlify.com/drop and drag-and-drop the `prime_stock` folder.
- **GitHub Pages / Vercel / Firebase Hosting**: Deploy this folder as-is (no build step required).

### Install as an App
Once opened on HTTPS (or `localhost`):
- **Android (Chrome)**: Tap the **"Install App"** button in the header (or Chrome menu → *Install app* / *Add to Home screen*).
- **iPhone / iPad (Safari)**: Tap **Share → Add to Home Screen**.
- **Windows / Mac (Chrome/Edge)**: Click **"Install App"** in the header or the install icon in the address bar.

---

## 3. Connect Teammates' Gmails & Google Drive Excel Sync (Free, 3 Minutes)

1. Open **https://sheets.new** in your Google account and name the sheet **`Prime Stock Inventory`**.
2. Click **Share** and add all your teammates' Gmail addresses as **Editor**.
3. In the Google Sheet menu, click **Extensions → Apps Script**.
4. Delete any default code in `Code.gs` and paste the entire contents of [`google-apps-script/Code.gs`](./google-apps-script/Code.gs).
5. Click **Save**, then click **Deploy → New deployment**:
   - Type: **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Authorize permissions and copy the **Web App URL** (`https://script.google.com/macros/s/.../exec`).
7. Inside Prime Stock, click **Team & Google Drive**, paste the Web App URL, add your teammates' Gmail IDs, and click **Save & Connect**.
8. Click **Copy 1-Click Teammate Connect Link** and send it to your team — when they open it on their phone or PC, they are instantly connected to the same live Google Drive inventory!

