# 5-Minute Setup & Deployment Guide

This **Clinic Machine Maintenance & Equipment Tracker (CMMS)** runs at **₹0/month** using a static mobile-first frontend on Vercel and **Google Sheets + Google Apps Script + Google Drive** as the backend.

---

## Part 1: Test on Personal Gmail (2 Minutes)

1. **Create a Google Sheet**
   - Sign in to your personal Google account and open [Google Sheets](https://sheets.google.com).
   - Create a **Blank spreadsheet** and name it (e.g., `Clinic Equipment & Maintenance DB`).

2. **Add the Apps Script Backend**
   - In the spreadsheet menu, click **Extensions → Apps Script**.
   - Delete any placeholder code in `Code.gs`.
   - Copy the entire contents of `google-apps-script/Code.gs` from this repository and paste it into `Code.gs`.
   - Click **Save** (`Ctrl+S` / `Cmd+S`).

3. **Run the 1-Click Initializer (`setupMachineMaintenance`)**
   - In the Apps Script toolbar, select `setupMachineMaintenance` from the function dropdown and click **Run**.
   - Click **Review permissions** → choose your Google account → **Advanced** → **Go to <Project Name> (unsafe)** → **Allow**.
   - Within a few seconds, `setupMachineMaintenance()` automatically creates:
     - Google Drive folder **`Clinic_Maintenance_Docs`** (for compressed service bills, reports, and breakdown photos; folder ID saved automatically in `Settings`).
     - All **7 formatted tabs**: `Settings`, `Machines`, `Service_Logs`, `Breakdowns`, `Checklist_Templates`, `Checklist_Logs`, and `Cost_Summary`.
     - **4 sample starter machines** (`MCH001`–`MCH004` covering Clinical/Aesthetic lasers and Surgical/OT autoclave/RF units) and **10 Daily/Weekly OT checklist items**.
     - Automated **daily 9:00 AM IST trigger** (`runDailyMaintenanceCheck`) for overdue services, AMC expiry, laser shot-limit alerts, and open breakdowns.

4. **Deploy as a Web App**
   - Click **Deploy → New deployment**.
   - Click the gear icon next to *Select type* and choose **Web app**.
   - Configure:
     - **Description**: `v1`
     - **Execute as**: `Me`
     - **Who has access**: `Anyone`
   - Click **Deploy** and copy the **Web app URL** (`https://script.google.com/macros/s/.../exec`).

> **Note:** Default `Admin_Passcode` is `123456`. Placeholder emails (`replace-with-manager@gmail.com`, `replace-with-doctor@gmail.com`) are safely skipped until you enter real email addresses in **Admin Panel → Settings & Alerts**.

---

## Part 2: Connect `APPS_SCRIPT_URL` & Deploy to Vercel (3 Minutes)

1. **Connect `config.js`**
   - Open `config.js` in this repository.
   - Paste your copied Web App URL into `APPS_SCRIPT_URL`:
     ```js
     const APPS_SCRIPT_URL = "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec";
     ```
   - Save the file.

2. **Push to GitHub**
   ```bash
   git init
   git add .
   git commit -m "Initial Clinic Equipment CMMS setup"
   git branch -M main
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```

3. **Deploy on Vercel (Free Hobby Plan)**
   - Open [vercel.com](https://vercel.com) → **Add New → Project** → import your GitHub repository.
   - Leave **Framework Preset** as `Other` (no build step required; it is pure static HTML/JS).
   - Click **Deploy**.
   - Open your live `https://<your-project>.vercel.app` URL on mobile or desktop!

4. **Quick Verification Checklist**
   - **Dashboard:** Verify `MCH001`–`MCH004` load cleanly.
   - **QR Direct Link:** Visit `https://<your-project>.vercel.app/?machine=MCH001` to test the mobile QR scan view.
   - **Admin Panel:** Unlock with `123456`, change `Clinic_Title`, `Manager_Email`, `Doctor_Email`, and set a strong new `Admin_Passcode`.
   - **Print QR Stickers:** Click **Admin Panel → Machines & QR → Print QR Stickers** to print scannable machine labels.

---

## Part 3: Migrate Cleanly to the Clinic's Official Gmail Later

When moving from personal testing to the clinic's official Google account:

1. **Initialize on the Clinic's Official Gmail**
   - Sign into the clinic's official Google account and create a new Google Sheet.
   - Paste `google-apps-script/Code.gs` into **Extensions → Apps Script**, save, and run `setupMachineMaintenance()` once.
   - (Optional) If you already added real machines in your testing sheet, copy the data rows from `Machines` (and `Checklist_Templates` if customized) into the new Sheet, then run `syncCostSummary_` or click **Sync Cost_Summary Now** in Admin.

2. **Deploy New Web App & Update `config.js`**
   - Deploy the clinic account's Apps Script as a **Web app** (`Execute as: Me`, `Who has access: Anyone`).
   - Copy the new `https://script.google.com/macros/s/.../exec` URL, replace `APPS_SCRIPT_URL` in `config.js`, and push to GitHub (Vercel auto-redeploys in ~20 seconds).

3. **Configure Clinic Settings**
   - Unlock **Admin Panel → Settings & Alerts**:
     - Set your clinic's official `Clinic_Title`
     - Enter real `Manager_Email` and `Doctor_Email` for dual alerts
     - Set a private `Admin_Passcode`
     - Click **Run Daily Alert Check & Email Now** to verify dual-email delivery.
