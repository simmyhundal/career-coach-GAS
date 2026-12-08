# 🚀 AI Daily Career Coach (Google Apps Script)

An agentic daily planning system that bridges Google Calendar availability with monthly OKR progress to deliver a personalized, high-leverage action plan via email each morning.

<img width="865" height="610" alt="image" src="https://github.com/user-attachments/assets/756cedbf-e0f4-4692-9018-90250793451e" />


## 📌 Project Overview

The goal is to eliminate decision fatigue. Instead of staring at a long OKR sheet and a busy calendar, this script:

1. **Analyzes** multiple Google Calendars to find available "White Space."
2. **Syncs** OKR running counts from Airtable (interview prep, CRM) and Google Calendar (French classes).
3. **Prioritizes** tasks using Google Gemini based on effort remaining vs. calendar availability.
4. **Delivers** a curated HTML + plain-text plan to Gmail by 8 AM.

---

## 🏗 System Architecture

| Layer | Technology |
|-------|-----------|
| Runtime | Google Apps Script (V8) |
| OKR data | Google Sheets (`Mon_YY` tab per month) |
| Calendar data | Google Calendar API (free/busy across multiple calendars) |
| CRM & job data | Airtable REST API (interview prep base + CRM base) |
| AI engine | Google Gemini (`gemini-2.0-flash`, with lite fallback) |
| Email delivery | GmailApp (HTML + plain-text) |
| Secrets | GAS Script Properties (never in code) |

### Pipeline (`runDailyCoach`)

```
Config (Sheet2)
  → updateFrenchProgress   — calendar keyword scan → OKR Running Count
  → updateInterviewOKR     — Airtable counts → OKR Running Count
  → getDailyAvailability   — free/busy → totalMinutes + largestBlock
  → getActiveOKRs          — OKR sheet → task list
  → prioritizeTasksWithAI  — Gemini → ranked plan (fallback: deterministic)
  → getFeaturedProductJobs — Airtable CRM → 5 unsent job postings
  → sendCoachEmail         — Gmail HTML + plain-text (only if DAILY_EMAIL_ENABLED is true; off by default)
```

### Weekly digest (`runWeeklyDigest`, Sundays)

One planning email that replaces the daily email (`weekly-digest.js`):

1. Stories Done in the last 7 days, grouped by key result.
2. Each Goals key result: current value / target, % done, % of the month gone; behind-pace ones flagged.
3. Open stories not in an open or future sprint, as suggestions for next week's sprint.
4. Links to the Jira project and Goals, built from `ATLASSIAN_SITE` and `JIRA_PROJECT_KEY`.

It also lists Goals sync warnings, collected from a dry run of `syncGoals` (nothing is written). It goes to `USER_EMAIL` in `Sheet2`.

---

## 🚀 Installation & Setup

1. **Clone & push:** `clasp push` syncs `code.js` and `appsscript.json` to your GAS project.
2. **Enable services** in the GAS editor sidebar: Google Sheets API v4, Google Calendar API v3.
3. **Script Properties:** Add all keys listed in the table below under *Project Settings → Script Properties*.
4. **OKR sheet tab:** Create a tab named `Mon_YY` (e.g. `May_26`) in your OKR Google Sheet before the 1st of each month.
5. **Triggers** (Apps Script editor → Triggers → Add trigger):
   - `runDailyCoach`: Time-driven → Day timer → 7am to 8am. It syncs counts; it sends no email unless `DAILY_EMAIL_ENABLED` is `true`.
   - `runWeeklyDigest`: Time-driven → Week timer → Every Sunday → 5pm to 6pm. Sends the weekly digest. Run `previewWeeklyDigest()` first to see it in the log without sending.

### Script Properties (Secrets)

| Key | Purpose |
|-----|---------|
| `GEMINI_API_KEY` | Google Gemini API key |
| `GEMINI_MODEL` | Primary model (default: `gemini-2.0-flash`) |
| `GEMINI_FALLBACK_MODEL` | Fallback model (default: `gemini-2.0-flash-lite`) |
| `AIRTABLE_PAT` | Airtable Personal Access Token |
| `AIRTABLE_BASE_ID` | Interview prep Airtable base |
| `AIRTABLE_BASE_ID_CRM` | CRM Airtable base (jobs + meetings) |
| `AIRTABLE_TABLE_NAME` | Interview responses table (default: `Responses`) |
| `AIRTABLE_TABLE_NAME_JOBS` | Jobs table (default: `Jobs`) |
| `AIRTABLE_TABLE_NAME_MEETINGS` | Meetings table (default: `Meetings`) |
| `ATLASSIAN_SITE` | Atlassian site host, e.g. `yoursite.atlassian.net` |
| `ATLASSIAN_EMAIL` | Atlassian account email used with the API token |
| `ATLASSIAN_API_TOKEN` | Atlassian API token (Basic auth with the email) |
| `ATLASSIAN_CLOUD_ID` | Site cloud ID, used to build the Goals container ID |
| `JIRA_PROJECT_KEY` | Jira project holding the OKR epics (default: `KAN`) |
| `ATLASSIAN_SYNC_ENABLED` | `true` to allow writes to Atlassian (default: `false`) |
| `ATLASSIAN_DRY_RUN` | `true` to log writes instead of sending them, even when sync is enabled |
| `DAILY_EMAIL_ENABLED` | `true` to send the old daily email again (default: `false`; the Sunday digest replaces it) |
| `CALENDAR_BLOCKS_ENABLED` | `true` to time-block open sprint stories on the "Coach plan" calendar each run (default off; `ATLASSIAN_DRY_RUN` `true` logs the plan instead) |

Atlassian writes happen only when `ATLASSIAN_SYNC_ENABLED` is `true` **and** `ATLASSIAN_DRY_RUN` is not `true`. If any of the first four Atlassian keys is missing, the Atlassian code logs it and skips; the sheet flow is unaffected.

---

## 🗂 Project Management

All feature work and bug fixes are tracked as **GitHub Issues** on this repo, managed via the [Career Coach - GAS](https://github.com/users/simmyhundal/projects/4) project board.

### Milestones = Epics

Milestones group issues by theme rather than by time box. A milestone is closed when all its issues are resolved. Current milestones:

| Milestone | Purpose |
|-----------|---------|
| OKR Sync Accuracy | Correct, reliable data flowing into OKR Running Counts |
| Relevant Tasks are listed in Daily Email | Email content quality and completeness |
| Filter Applicable Key Results to be included in Daily Task List | OKR filtering and task selection logic |

New milestones are created when work doesn't fit an existing theme.

### Story Points (Estimate field)

Effort is tracked via the **Estimate** numeric field on the project board. Use this scale:

| Points | Effort |
|--------|--------|
| 1 | ≤ 30 min |
| 2 | ~2 hours |
| 3 | ~half day |
| 5 | ~full day |
| 8 | multi-day |
| 13 | week+ |

### Labels

| Label | Meaning |
|-------|---------|
| `bug` | Something broken that was previously working |
| `enhancement` | New feature or improvement |
| `maintenance` | Keeps existing features working (refactor, rename fix, etc.) |
| `data-sync` | OKR / Airtable / Calendar data pipeline |
| `priority:high` | Blocking or high user impact |
| `priority:medium` | Important, not urgent |
| `priority:low` | Nice to have |

### Velocity

Velocity = sum of **Estimate** points closed in a given week, visible by filtering the project board by closed date. Use this to calibrate how many points to take on per week.

### Prioritization

- `priority:high` bugs jump the queue automatically.
- For enhancements: rank by **Impact ÷ Estimate** — high impact, low effort goes first.
- Groom the backlog column briefly each week.

---

## 🛠 Development Workflow

```bash
# Manual sync (normally done by the deploy workflow on merge to main)
clasp push

# Test the full daily pipeline (sends the daily email only if DAILY_EMAIL_ENABLED is true)
# → Run runDailyCoach() in the GAS editor

# See the weekly digest in the log without sending it (read-only; Goals sync runs as a dry run)
# → Run previewWeeklyDigest() in the GAS editor

# Test Airtable job fetching only
# → Run previewFeaturedProductJobs() in the GAS editor

# Test French OKR sync only
# → Run updateFrenchProgress() in the GAS editor

# Read-only check of Atlassian Goals key results + Jira (writes nothing)
# → Run previewAtlassian() in the GAS editor

# Dry run of the daily Goals sync: logs what it would set in Goals and in the sheet (writes nothing)
# → Run previewGoalsSync() in the GAS editor

# Unit tests for the pure helpers (Node 18+, local only, never pushed)
node --test tests/*.test.js
```

### Deploy

A merge to `main` deploys automatically. `.github/workflows/ci.yml` runs the tests on every PR and push to `main`. `.github/workflows/deploy.yml` runs on push to `main` (never on PRs) or by hand from the Actions tab: it runs the tests, then `clasp push -f`, then an optional read-only `clasp run previewGoalsSync`.

Repo secrets (Settings → Secrets and variables → Actions):

| Secret | Required | What it is |
|---|---|---|
| `CLASPRC_JSON` | Yes | Contents of `~/.clasprc.json` after `clasp login` |
| `GCP_PROJECT_ID` | For `clasp run` | Google Cloud project linked to the script, added to `.clasp.json` at runtime only |
| `CLASP_RUN_ENABLED` | No | `true` turns on the smoke test |

Refresh `CLASPRC_JSON` after logging in again:

```bash
clasp login --creds <client_secret.json> --use-project-scopes --include-clasp-scopes
gh secret set CLASPRC_JSON < ~/.clasprc.json
```

### Monthly maintenance

On the 1st of each month, create a new tab in the OKR Google Sheet named `Mon_YY` (e.g. `Jun_26`). The script will silently abort if the tab is missing.

---

## ⚠️ Key Invariants

- **OKR task names are load-bearing.** Gemini is instructed to use exact names from the sheet. Renaming a key result in the sheet requires no code change, but the new name takes effect immediately — including in `updateFrenchProgress` and `updateInterviewOKR` row lookups.
- **`_CM` fields drive Airtable sync.** Current-month counts live in Airtable formula fields suffixed `_CM`. The script reads these as numbers; the formula logic lives entirely in Airtable.
- **Airtable pagination is handled.** `fetchAirtableRecords()` follows `offset` tokens automatically.
