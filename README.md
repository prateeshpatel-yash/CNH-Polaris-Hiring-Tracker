# CNH Polaris Hiring Tracker

A local-first web app to manage the full recruitment lifecycle — from requirement initiation through to system allocation. All data stored on your machine, nothing sent to the cloud.

---

## Features

- **Full hiring pipeline** — 27 steps across two flows: Internal Candidate Path and External TAC Hiring
- **Multi-candidate tracking** — each position can track multiple candidates independently
- **Shared & individual steps** — Steps 1–9 are shared across all candidates; Steps 10+ are per-candidate
- **TAC Screening Loop** — recurring Steps 15–18 for each external candidate profile
- **L2 + Client Round** — full interview pipeline after L1 pass
- **Decision branching** — Yes/No decisions dynamically show/hide the correct next steps
- **Timestamps** — every step records when it was started and completed, with total duration
- **Step notes** — attach timestamped notes to any step, per candidate
- **Overdue alerts** — flashing red indicator for steps in-progress for more than 24 hours
- **Email reports** — send position snapshots or full status summary via SMTP
- **TAC POC & Panel management** — maintain lists that populate dropdowns in the new position form
- **Excel export** — all data exported to `rmg_tracker.xlsx` with 4 sheets
- **Help page** — built-in tabbed user guide with UI mockups

---

## Project Structure

```
CNH-Polaris-Hiring-Tracker/
├── index.html          ← Frontend (single-file, no build step needed)
├── server.py           ← Flask backend (REST API + Excel persistence)
├── requirements.txt    ← Python dependencies
├── START.bat           ← Windows one-click launcher
├── START_MAC.sh        ← macOS one-click launcher
├── .gitignore
├── README.md
└── data/               ← Created at runtime (gitignored)
    ├── rmg_tracker.xlsx    ← All positions & step data (4 sheets)
    ├── candidates.json     ← Per-candidate statuses, timestamps, notes
    ├── people.json         ← TAC POC and Panel member lists
    └── email_config.json   ← SMTP settings
```

---

## Quick Start

### Windows
Double-click `START.bat`

> If Windows blocks it: right-click → **More info** → **Run anyway**

### macOS
```bash
bash START_MAC.sh
```
Or double-click `START_MAC.sh` (right-click → Open if blocked)

The launcher will:
1. Check Python 3 is installed
2. Auto-install Flask and openpyxl if missing
3. Start the backend server
4. Open `index.html` in your browser

---

## Manual Setup

### Requirements
- Python 3.8 or later
- Any modern browser (Chrome, Edge, Firefox, Safari)

### Install & Run

```bash
# 1. Clone the repo
git clone https://github.com/your-username/CNH-Polaris-Hiring-Tracker.git
cd CNH-Polaris-Hiring-Tracker

# 2. Install Python dependencies
pip install -r requirements.txt

# 3. Start the backend server
python server.py

# 4. Open the app
# Open index.html in your browser, or:
open index.html          # macOS
start index.html         # Windows
```

---

## Step Flow

### Phase 1 — Shared (Steps 1–9, all candidates)
| Step | Title | Owner |
|------|-------|-------|
| 1 | Requirement Initiation | Praveen Kumar |
| 2 | Email RMG Team for Internal Candidate | Prateesh Patel |
| 3 | Create RRFid for Tracking | Ranjeet |
| 4 | RRFid Approval by Account Manager | Shreyas |
| 5 | **Is Internal Candidate Available?** *(decision)* | — |
| 6 | RRFid Approval by BUH Head | Shailendra Ji |
| 7 | Block Candidate in the System | Ranjeet |
| 8 | Interview by Project Team | Prateesh Patel |
| 9 | RRFid Approval by Vertical Head | — |

### Phase 2A — Internal Path (Steps 10–12, if Step 5 = Yes)
| Step | Title | Owner |
|------|-------|-------|
| 10 | **Candidate Fit for Requirement?** *(decision)* | — |
| 11 | Schedule Client Interview | Praveen Kumar |
| 12 | **Client Approved Internal Candidate?** *(decision)* | — |

### Phase 2B — External Hiring (Steps 13–27, if Step 5 = No)
| Step | Title | Owner |
|------|-------|-------|
| 13 | Initiate External Hiring | Prateesh Patel |
| **TAC Screening Loop (recurring per profile)** | | |
| 14 | Send Position Details to TAC Team | Prateesh Patel |
| 15 | TAC Team Sends Profiles for Screening | TAC Team POC |
| 16 | Reply to TAC for L1 Interview Scheduling | Prateesh Patel |
| 17 | Provide Interview Slots for L1 | Ranjeet |
| 18 | **Candidate Fit for L1?** *(decision)* | Tech Panel |
| **L2 + Client Round (Steps 19–25, if Step 18 = Yes)** | | |
| 19 | Review L1 Interview Recording | Prateesh Patel |
| 20 | **Candidate Fit for L2 Round?** *(decision)* | Prateesh Patel |
| 21 | Schedule L2 Interview (Prateesh & Praveen) | Prateesh Patel |
| 22 | **Candidate Fit for Customer Round?** *(decision)* | Prateesh Patel |
| 23 | Schedule Interview with Client | Praveen Kumar |
| 24 | **Client Feedback Positive?** *(decision)* | Praveen Kumar |
| 25 | Inform TAC Team on Selection / Rejection | Prateesh Patel |
| **Closure** | | |
| 26 | Allocate in System | Ranjeet |
| 27 | Close RRFid | Ranjeet |

> **Recurring loop:** Steps 15–18 repeat for each candidate profile. Add a new candidate tab for each new profile TAC sends.
> **Termination:** Decision steps 18, 20, 22, or 24 answered **No** = terminate that candidate; go back to Step 15 for the next profile.

---

## API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/api/positions` | List all positions |
| POST | `/api/positions` | Create position |
| PUT | `/api/positions/:id` | Update position |
| DELETE | `/api/positions/:id` | Delete position |
| PUT | `/api/positions/:id/steps` | Update step statuses & timestamps |
| GET | `/api/export` | Download rmg_tracker.xlsx |
| GET | `/api/people` | Get TAC POC and Panel lists |
| POST | `/api/people` | Add a person |
| DELETE | `/api/people/:type/:idx` | Remove a person |
| GET | `/api/email/config` | Get email config (password masked) |
| POST | `/api/email/config` | Save email config |
| POST | `/api/email/test` | Send test email |
| POST | `/api/email/position/:id` | Email position snapshot |
| POST | `/api/email/summary` | Email overall status |

---

## Email Setup (Optional)

Configure via the **⚙** button in the app header.

**Gmail:** Use an App Password — Google Account → Security → 2-Step Verification → App Passwords

**Outlook / Office 365:** IT admin must enable SMTP AUTH — admin.microsoft.com → Users → your account → Mail → Authenticated SMTP ✓

---

## Data & Backup

All data lives in the `data/` folder (gitignored). Back up by copying this folder.

The Excel file `rmg_tracker.xlsx` updates on every change and contains:
- **Positions** — one row per position with all details
- **Step Tracker** — every step for every candidate with started/completed timestamps and duration
- **Candidates** — per-candidate progress summary
- **Summary** — overall stats

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| "Save failed — is the server running?" | Run `python server.py` in the project folder |
| Port 5000 in use | Kill the process or change `PORT = 5000` in `server.py` |
| `ModuleNotFoundError: flask` | Run `pip install -r requirements.txt` |
| Windows blocks START.bat | Right-click → More info → Run anyway |
| Mac blocks START_MAC.sh | Right-click → Open → Open |

---

## License

MIT
