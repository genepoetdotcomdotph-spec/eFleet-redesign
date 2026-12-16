# eFleet (redesign)

A quieter eFleet for the DPWH Bureau of Equipment: monthly heavy-equipment reports (ESPMUR and EDAUR under DO 134 s. 2016), the approval trail from Prepared to Received, and a dashboard built from the figures. One signature element, the fleet utilization strip, appears wherever a fleet or a report is named.

This is a separate build. The original eFleet portal and its repository are untouched.

## What is in here

| File | Where it goes | What it does |
|---|---|---|
| `Code.gs` | Apps Script | Server: Google Sheet database, sign-in by e-mail code, the Central Office trial sign-in, report figures, approval steps, dashboard aggregates. |
| `App.html` | Apps Script | The whole app screen (sign-in, Home, Dashboard, Monthly report, To do, DO 134 forms, All offices, Equipment, Team). |
| `index.html` | GitHub Pages | The same app screen as `App.html`, served as a plain page. It talks to the Apps Script web app with anonymous JSON requests (`doPost` in `Code.gs`), so it loads for any visitor, whatever Google accounts their browser is signed in to. The logo is inlined, so this one file is the whole site. |

## Deploy in 10 minutes

### 1. The Google Sheet
The script builds and seeds its own sheet. It first tries to use the sheet called **eFleet Demo Database** already in this Google Drive; if it cannot open that one it creates a new sheet with the same name. Nothing to do by hand.

### 2. Apps Script
1. Go to https://script.google.com and choose **New project**. Name it `eFleet`.
2. Replace the contents of `Code.gs` with the `Code.gs` from this folder.
3. **Files → + → HTML**, name it `App`, replace its contents with `App.html` from this folder.
4. In the editor toolbar pick the function **`setup`** and press **Run**. Allow the permissions when asked (Sheets, Drive, Mail). The log prints the sheet URL. This fills nine tabs with demo offices, users, equipment and reports.
5. **Deploy → New deployment → Web app**. Description `eFleet`, **Execute as: Me**, **Who has access: Anyone**. Deploy and copy the URL that ends in `/exec`.

### 3. GitHub Pages
1. Create a new public repository, for example `eFleet-redesign`.
2. Upload `index.html` (and this README).
3. Open `index.html` in the GitHub editor and paste the `/exec` URL into `API_URL` near the top of the script. Do the same in `App.html` so the two files stay identical apart from the `boot` template tag.
4. **Settings → Pages → Deploy from a branch**, branch `main`, folder `/ (root)`. The live link appears within a minute.

After any later change to `Code.gs` or `App.html`, publish it with **Deploy → Manage deployments → edit → Version: New version → Deploy**; the `/exec` URL stays the same.

## Trial sign-in for demos
On the sign-in screen, **Trial · admin sign-in** opens the Central Office Motor Pool with every role (Admin, BOE, Preparer, Reviewer, Approver, Validator, Receiver), so you can walk a report from figures to Received in one sitting. It is controlled on the **Settings** tab of the sheet:

| Key | Default | Meaning |
|---|---|---|
| Trial Enabled | TRUE | Set FALSE to hide the trial sign-in. |
| Trial Office | CO-MP | The office the trial opens. |
| Trial Email | trial.admin@dpwh.gov.ph | The Users row that carries the trial roles. |

Everything done in the trial is written to the sheet, so reset by re-running `setup` after clearing the data tabs, or keep a copy of the seeded sheet.

## Sheet tabs
`Settings` keys and values · `Offices` one row per office (`Registered` TRUE lets it sign in) · `Users` people and roles per office · `Equipment` the register (DPCN, type, make, status, `DownSince`) · `Reports` one row per office-month with totals and the approval dates · `UnitMonth` the per-unit figures (A idle, B utilized, C maintenance, D awaiting repair, hours, reading, fuel) · `Codes` sign-in codes · `Sessions` tokens · `AuditLog`.

## Roles and steps
Preparer saves the figures and marks the report **Prepared**. Reviewer → **Reviewed**. Approver (head of office) → **Approved**. For district offices, a BOE Validator → **Validated**. A BOE Receiver closes it as **Received**. Any reviewer or above can **Return** a report with a note. Due dates follow the 5th, 8th and 10th working day of the following month, skipping the holidays listed on the Settings tab.
