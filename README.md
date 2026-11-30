# Enterprise SDLC & Project Tracker (Google Apps Script + Google Sheets)

A lightweight, serverless **Project, Change Request (CR/BR), and Production Firefight Management Portal** built with **Google Apps Script**, **Google Sheets** (as the relational database), **Bootstrap 5**, and **Google Charts**.

Designed for operational teams, IT project managers, and business units looking for a Jira-style lifecycle workflow with zero server costs or manual database setup.

---

## Screenshots
<img width="1470" height="755" alt="Dashbord" src="https://github.com/user-attachments/assets/0b238037-90e6-4b41-a6ab-31a730fff5eb" />

<img width="1470" height="804" alt="Project Detailed view" src="https://github.com/user-attachments/assets/8ee2c6e4-97f1-489e-93af-24f76afd7365" />

<img width="1470" height="832" alt="Project Timeline visual view" src="https://github.com/user-attachments/assets/96b773ef-143d-4288-9bdf-3094745439ac" />

<img width="1469" height="834" alt="Overall Timeline view" src="https://github.com/user-attachments/assets/a711ecd0-9ac3-4340-9b8b-63e6e048c132" />

<img width="1470" height="838" alt="Smart Graphs" src="https://github.com/user-attachments/assets/2e0c58c8-c126-4013-aaf7-d243e7d8859b" />


## Key Features

* **Zero-Config Auto-Database:** Automatically creates a linked Google Sheet database, all 4 required tabs (`Projects`, `CR_BR_Tracker`, `Remarks_History`, `Firefights`), and formatted Row 1 headers on first launch.
* **Interactive Management KPI Cards:** Real-time hover dropdowns displaying Total Portfolio, Ongoing, On Hold, In UAT, Live Projects/CRs, and Active/Resolved Firefights—clicking any record opens its full lifecycle view.
* **10-Stage SDLC Workflow Engine:** Tracks items from *Requirement Gathering* through *UAT Testing*, *IS Audit Review*, and *Live*, with automatic **On Hold** pause detection and delay tracking.
* **Dedicated Firefight & Escalation Tracker:** Separate workflow to log critical production issues, post investigation remarks, and archive resolved incidents.
* **Gantt Lifecycle & Global Portfolio Timeline:** Interactive Google Charts Gantt view per project (calculating business days per stage) plus a chronological horizontal portfolio roadmap.
* **Resource Workload & Status Analytics:** Interactive donut and bar charts tracking active tasks per PM, BA, Developer, and QA resource.

---

## Quick Setup & Customization (3 Minutes)

### Step 1: Set Up Google Apps Script
1. Go to [script.google.com](https://script.google.com) and click **New project**.
2. Paste the contents of **`Code.gs`** into the default script file.
3. Click **+** next to **Files** → **HTML**, name it **`Index`** (creates `Index.html`), and paste the contents of **`Index.html`**.

### Step 2: Customize Branding
Open **`Code.gs`** and edit the `APP_CONFIG` block at the top:

```javascript
const APP_CONFIG = {
  SPREADSHEET_ID: 'YOUR_GOOGLE_SPREADSHEET_ID_HERE', // Optional: leave as-is to auto-create a new Sheet in Drive
  COMPANY_NAME: 'Your Company Name',
  DEPARTMENT_NAME: 'Your Department Name',
  PORTAL_TITLE: 'Your Company Name - Project Tracker',
  FAVICON_URL: '' // Optional: public logo/favicon URL
};
