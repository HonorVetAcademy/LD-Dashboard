# L&D Dashboard

A lightweight Learning & Development dashboard for tracking every employee
(active or inactive) and their training records — built to run as a static
site on GitHub Pages with no backend or database.

## How it works

- Everything runs **client-side** in the browser. There is no server.
- Data is held as an Excel workbook (`.xlsx`) with two sheets: **Employees**
  and **Training Records**. Upload that workbook to load the dashboard.
- While you work, changes autosave to your browser's local storage so a
  refresh won't lose anything.
- Use **Export Workbook** to turn your edits into an updated `.xlsx` file.
  That file is your shareable source of truth — hand it off to teammates,
  drop it in a shared drive, or commit it to this repo (e.g. under `/data`)
  so the next person picks up where you left off.
- Because there's no shared database, only one person should be "holding"
  the master file at a time — export, share, and have the next editor
  re-upload the latest version before making changes.

## Weekly workflow (adding new joiners / updating training)

1. Open the dashboard and upload the current master workbook.
2. Go to **Employees → + Add Employee** for each new joiner.
3. Go to **Training Records → + Add Training Record** to assign their
   required trainings, or update status/dates on existing records
   (the status dropdown in the table updates a record inline).
4. When done, go to **Data & Export → Export Workbook** and replace the
   master file wherever your team keeps it.

## Sheets & columns

**Employees**
| Column | Notes |
|---|---|
| Employee ID | Any unique code; auto-generated if left blank |
| Full Name | Required |
| Personal Email | |
| Work Email | |
| Department | Used for the department charts/filters |
| Job Title | |
| Manager | |
| Location | |
| Join Date | `YYYY-MM-DD` (Excel date cells also work) |
| Status | `Active` or `Inactive` |
| Exit Date | Only used when Status is Inactive |

**Training Records**
| Column | Notes |
|---|---|
| Record ID | Any unique code; auto-generated if left blank |
| Employee ID | Should match an Employee ID above |
| Employee Name | Filled in automatically if Employee ID matches |
| Training Name | Required |
| Category | Free text, e.g. Compliance, Onboarding, Technical |
| Assigned Date | |
| Due Date | Used to flag a record **Overdue** once it passes and the record isn't Completed |
| Completed Date | |
| Status | `Not Started`, `In Progress`, or `Completed` |
| Notes | |

Column headers are matched case-insensitively and ignore spacing, so small
variations (e.g. "Emp ID" vs "Employee ID", "Emp. Code", "D.O.J", "Email ID")
are tolerated. Use **Data & Export → Download Blank Template** to get a
correctly-formatted starter workbook, or **Explore with sample data** from
the landing screen to see the dashboard populated before using your own data.

### Alternate layout: separate Active / Inactive sheets

If your workbook instead has separate sheets per status — e.g. **Active**
and **Inactive** (also matches names like `NIG-Active`, `Philippines
Inactive`, `1Inactive` by substring) — the dashboard reads each sheet as
employee rows and sets Status from the sheet name instead of a column. Any
number of such sheets are merged together, so you can upload a trimmed copy
of a larger master tracker (e.g. just its `Active`/`Inactive` tabs) directly.
A sheet with "training" in its name is still read as Training Records either
way. Sheets that match neither pattern (admin/document/leave-policy tabs,
country-specific OJT lists, etc.) are ignored rather than guessed at.

**Only L&D-relevant fields are ever read in** — Employee ID/Code, Name,
Email, Department/Vertical, Title/Designation, Manager, Location, Join
Date (`D.O.J`), Status, and Exit Date (`LWD` / Date of Resignation).

**Personal vs. work email.** If your sheet has separate "Personal Email"
and "Work Email" (or similarly-named) columns, those are used directly.
If it only has one generic email column, the dashboard classifies each
address by domain — common personal webmail providers (Gmail, Yahoo,
Outlook/Hotmail/Live, iCloud, Rediffmail, ProtonMail, AOL, etc.) go into
Personal Email, anything else goes into Work Email. This heuristic is a
best effort, not a guarantee — check it against your data after import.

Fields
that sometimes live in the same real-world HR trackers but have nothing to
do with training — PAN/Aadhar numbers, date of birth, home addresses,
emergency contacts, blood group, father's name, document checklists, salary
slips — are **not** mapped to anything and are never imported, stored, or
exported by this tool. That's deliberate: this dashboard is meant to be
safe to host on GitHub, so it should never end up holding that kind of
sensitive identifier data.

## Hosting on GitHub Pages

1. Push this repo to GitHub.
2. In the repo, go to **Settings → Pages**.
3. Under **Build and deployment**, choose **Deploy from a branch**, branch
   `main`, folder `/ (root)`.
4. Save — GitHub will publish the site at
   `https://<your-username>.github.io/<repo-name>/` within a minute or two.

No build step is required — it's plain HTML/CSS/JS.

## Local development

```powershell
python -m http.server 8080
```

Then open `http://localhost:8080` in a browser.
