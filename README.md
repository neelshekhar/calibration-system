# Calibration System

A Google Sheets-native web app for running multi-level performance calibration across teams. Built entirely with Google Apps Script — no servers, no databases, no infrastructure to manage.

## What It Does

- **Import employees** from a CSV/spreadsheet export from your HRIS
- **Multi-level rating workflow** — managers submit ratings, HR reviews and overrides, ratings lock at end of cycle
- **Live distribution dashboard** — see rating spreads across departments, bands, designations in real time
- **Analytics** — manager-wise breakdowns, promotion recommendations, alignment with distribution targets
- **Audit log** — every rating change is recorded with who, when, and what changed
- **Role-based access** — HR Admins, HR Business Partners, and Managers each see different views

## Prerequisites

- A Google account (Gmail or Google Workspace)
- [Node.js](https://nodejs.org/) (v16+)
- [clasp](https://github.com/google/clasp) — Google's Apps Script CLI

```bash
npm install -g @google/clasp
clasp login
```

---

## Deployment Guide

### Step 1 — Create a new Google Sheet

1. Go to [sheets.new](https://sheets.new) and create a blank spreadsheet
2. Name it something like "Calibration 2025"
3. Open **Extensions → Apps Script**
4. Copy the **Script ID** from the URL: `https://script.google.com/home/projects/SCRIPT_ID_HERE/edit`

### Step 2 — Clone this repo and configure clasp

```bash
git clone https://github.com/YOUR_USERNAME/calibration-system.git
cd calibration-system
cp .clasp.json.example .clasp.json
```

Open `.clasp.json` and paste your Script ID:
```json
{
  "scriptId": "PASTE_YOUR_SCRIPT_ID_HERE",
  "rootDir": ""
}
```

### Step 3 — Push the code

```bash
clasp push --force
```

> If prompted to overwrite existing files, confirm with `y`.

### Step 4 — Initialize the sheets

1. Open your Google Sheet
2. Refresh the page — a **⚖️ Calibration** menu will appear in the menu bar
3. Click **Calibration → Setup / Reset Sheets**
4. This creates all 8 required sheets with correct headers and formatting

> The setup is safe to re-run at any time. It never deletes existing employee or rating data.

### Step 5 — Configure access

1. Open the **Access_Control** sheet
2. In the **HR_Admin** column (row 3 onwards), add your email address — this gives you full admin access
3. Add HR Business Partner emails to the **HR_BP** column
4. Managers don't need explicit entries — any email that appears in the **Manager Email** column of the Employees sheet automatically gets Manager access

### Step 6 — Configure the cycle

Open the **Config** sheet and set:

| Setting | Description | Example |
|---|---|---|
| `Cycle_Name` | Name of this calibration cycle | `Annual Calibration 2025` |
| `Cycle_Status` | Current phase | `SETUP` → `L1_OPEN` → `LOCKED` |
| `L1_Open` / `L1_Close` | Date range for manager rating submissions | `01/04/2025` / `15/04/2025` |
| `Top` / `Core` / `Low` | Distribution targets (%) | `30` / `60` / `10` |

> Dates use `dd/mm/yyyy` format. Timezone defaults to UTC — update `appsscript.json` → `timeZone` to your local timezone (e.g. `Asia/Kolkata`, `America/New_York`).

### Step 7 — Deploy the web app

1. In the Apps Script editor, click **Deploy → New deployment**
2. Set type to **Web app**
3. Set **"Execute as"** → `Me`
4. Set **"Who has access"** → `Anyone with a Google account`
5. Click **Deploy** and copy the web app URL
6. Share this URL with your team

---

## Importing Employees

Use **Calibration → Import Employee Data** (HR Admin only) to upload a CSV or paste data from a spreadsheet.

### Required columns
| Column | Notes |
|---|---|
| `Employee ID` | Unique identifier |
| `Name` | Full name |
| `Department` | Department name |
| `Designation` | Job title / level |
| `Manager Email` | Email of the direct manager |

### Optional columns
`Team`, `Band`, `Location`, `Employee Email`, `Manager Name`, `Start Date`, `Self_Rating`, `Manager_Rating`, `Promotion_Rec`, `Oct_25_Rating`, `Apr_25_Rating`, `Last_Promotion`, `ME_Score`, `NPS_Score`

Column names are matched case-insensitively and common aliases are accepted (e.g. `Manager Rating`, `manager_rating`).

---

## Role Reference

| Role | Access |
|---|---|
| **HR_Admin** | Full access — setup, import, all ratings, export, lock cycle |
| **HR_BP** | View distribution, override ratings, export, send invites |
| **Manager** | Submit ratings for their direct/full span only |

---

## Architecture

All 25 files are Google Apps Script `.gs` (server-side) and `.html` (frontend). Key files:

| File | Purpose |
|---|---|
| `Code.gs` | Entry point, menu, web app router |
| `Constants.gs` | All shared constants (sheet names, column headers, rating codes) |
| `SheetSetup.gs` | Creates and formats all 8 sheets |
| `ImportData.gs` | Employee CSV import pipeline |
| `L1Workflow.gs` | Rating submission and approval logic |
| `Sidebar.gs` | Distribution data for the web app |
| `WebApp.html` | Main frontend (Submit Ratings, Distribution, Analytics tabs) |
| `Utils.gs` | Shared utilities: role detection, caching, config reads |

---

## License

MIT
