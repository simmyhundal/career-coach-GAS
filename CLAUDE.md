# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a **Google Apps Script (GAS)** project — a single `code.js` file that runs entirely in the Google cloud, not locally. It sends a daily email with an AI-prioritized task plan based on Google Calendar availability and OKR progress.

## Deployment

- **Auto-deploy:** merging to `main` runs `.github/workflows/deploy.yml` (tests, `clasp push -f`, optional `clasp run previewGoalsSync` if secret `CLASP_RUN_ENABLED` is `true`). It never runs on `pull_request`. Secrets: `CLASPRC_JSON` (required), `GCP_PROJECT_ID`, `CLASP_RUN_ENABLED`; see README "Deploy". Never commit a project ID or credentials.
- **CI:** `.github/workflows/ci.yml` runs the Node tests on every PR.

Other workflow:
- **Edit via GAS editor:** Copy `code.js` content directly into the Google Apps Script project at [script.google.com](https://script.google.com).
- **Or use clasp:** `clasp push` by hand only when needed; merges to `main` deploy automatically.
- **Test manually:** Run `runDailyCoach()` from the GAS editor to execute the full pipeline. Use `Logger.log()` output in the GAS Execution Log to debug.
- **Preview jobs only:** Call `previewFeaturedProductJobs()` to test Airtable job fetching without sending an email.
- **Local tests:** `node --test tests/*.test.js` covers the pure helpers in `atlassian.js` and `goals-sync.js` with GAS services stubbed. `tests/**` is in `.claspignore`.
- **Preview Atlassian:** Call `previewAtlassian()` to log this month's Goals key results and the Jira issue count without writing anything. Atlassian Script Properties are listed in the README.
- **Preview Goals sync:** Call `previewGoalsSync()` to log what `syncGoals()` would set in Goals and in the sheet today, writing nothing.
- **Preview calendar blocks:** Call `previewCalendarBlocks()` to log which sprint stories today's run would block on the "Coach plan" calendar, writing nothing. Real blocks need Script Property `CALENDAR_BLOCKS_ENABLED` = `true`.
- **Preview weekly digest:** Call `previewWeeklyDigest()` to log the Sunday email without sending it.
- **Triggers:** A time-driven GAS trigger calls `runDailyCoach()` daily at 7–8 AM, and `runWeeklyDigest()` on Sundays at 5–6 PM.

## Architecture

The pipeline runs top-to-bottom in `runDailyCoach()`:

1. **Config** — Read from the active spreadsheet's `Sheet2` tab, range `B2:C10`. Keys: `OKR_SHEET_ID`, `WORK_START`, `WORK_END`, `USER_EMAIL`.
2. **Calendar IDs** — Read from the `Google CalendarIds` sheet tab, column B. Multiple calendars are merged for free/busy analysis.
3. **OKR sheet** — A separate Google Sheet (identified by `OKR_SHEET_ID`). Each month gets its own tab named `Mon_YY` (e.g., `May_26`). Columns that matter: `Key Results`, `Effort (mins)`, `Daily`, `Completed?`, `Running Count`.
4. **OKR syncing** (`updateInterviewOKR`) — Before building the plan, the script pulls counts from two Airtable bases and writes them back to the `Running Count` column:
   - Interview prep base (`AIRTABLE_BASE_ID`) — table `Responses`, field `Updated Response Modified This Month`.
   - CRM base (`AIRTABLE_BASE_ID_CRM`) — tables `Meetings` and `Jobs`, using `_CM` suffixed fields for current-month counts.
5. **French OKR syncing** (`updateFrenchProgress`) — Reads yesterday's default calendar events for keyword matches (`FLE`, `PMF`, `pmf`, `Soignant d'aide`, `Pâtisserie`, `Preply`, `preply`) and increments the Running Count for the `French Courses` key result.
6. **AI prioritization** (`prioritizeTasksWithAI`) — Calls Google Gemini API. Primary model from script property `GEMINI_MODEL` (default `gemini-2.0-flash`), fallback to `GEMINI_FALLBACK_MODEL`. If Gemini is unavailable or returns malformed output, `buildFallbackPlan()` runs a deterministic local fallback. The AI output is validated via `hasValidStructuredTasks()` — responses must use `### Task Name: X mins` or `### Task Name` headings exactly matching OKR task names.
7. **Email** (`sendCoachEmail`) — Off by default: sent only when Script Property `DAILY_EMAIL_ENABLED` is `true`. The Sunday digest (`runWeeklyDigest` in `weekly-digest.js`) replaces it. Sends both plain-text and HTML versions via `GmailApp`. Markdown is converted to HTML inline; HTML is never constructed from unescaped user data.

## Script Properties (Secrets)

All secrets live in **GAS Project Settings > Script Properties** — never in code:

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
| `DAILY_EMAIL_ENABLED` | `true` to send the daily email (default: `false`) |

## Key Invariants

- **Monthly tab must exist:** The OKR sheet must have a tab named `Mon_YY` for the current month before the trigger fires on the 1st. No tab = silent abort.
- **OKR task names are load-bearing:** The AI prompt instructs Gemini to use exact task names from the OKR sheet. `hasValidStructuredTasks()` enforces this — any mismatch triggers the fallback plan. When renaming OKR rows in the sheet, no code changes are needed, but be aware the AI prompt uses whatever strings are in the sheet.
- **`_CM` fields drive OKR sync:** Airtable fields with `_CM` suffixes represent current-month computed counts. The script reads these as numbers and writes them to `Running Count` in the OKR sheet. The Airtable formula logic for `_CM` fields lives in Airtable itself, not here.
- **Airtable pagination:** `fetchAirtableRecords()` handles Airtable's `offset`-based pagination automatically. All filtered queries (interview responses) use a separate `filterByFormula` fetch, while full record sets are fetched unfiltered for aggregation.
- **KR name changes break OKR sync silently.** Both `updateFrenchProgress` and `updateInterviewOKR` use `.includes()` string matching against the `Key Results` column. When a KR is renamed in the sheet, update the matching string in code and push via `clasp push`.

## GitHub Workflow

**Every piece of work completed in this repo — bug fixes, features, refactors — must have a corresponding GitHub issue.** Create the issue at the end of the session (or before starting, for planned work) using the `gh` CLI.

### Issue checklist

1. **Check for an existing issue first:** `gh issue list --state open` — avoid duplicates.
2. **Create the issue** with:
   - A clear title: `Bug:` / `Feature:` / `Chore:` prefix
   - Body sections: **Problem**, **Fix** (or **Approach**), **Acceptance Criteria** (checkboxes)
   - Labels: one type (`bug` / `enhancement` / `maintenance`) + one domain (`data-sync`, etc.) + one priority (`priority:high/medium/low`)
   - Milestone: assign to the most relevant existing milestone; if none fits, create one (`gh api repos/simmyhundal/career-coach-GAS/milestones --method POST --field title="..."`)
3. **Add to the project board** and set the **Estimate** field (numeric story points):

```bash
# 1. Get the issue node ID
ISSUE_ID=$(gh api repos/simmyhundal/career-coach-GAS/issues/<N> --jq '.node_id')

# 2. Add to the Career Coach - GAS project (ID: PVT_kwHOBiThXs4BQ47E)
ITEM_ID=$(gh api graphql -f query="
mutation {
  addProjectV2ItemById(input: {projectId: \"PVT_kwHOBiThXs4BQ47E\", contentId: \"$ISSUE_ID\"}) {
    item { id }
  }
}" --jq '.data.addProjectV2ItemById.item.id')

# 3. Set Estimate (field ID: PVTF_lAHOBiThXs4BQ47Ezg-4RKY)
gh api graphql -f query="
mutation {
  updateProjectV2ItemFieldValue(input: {
    projectId: \"PVT_kwHOBiThXs4BQ47E\",
    itemId: \"$ITEM_ID\",
    fieldId: \"PVTF_lAHOBiThXs4BQ47Ezg-4RKY\",
    value: { number: <POINTS> }
  }) {
    projectV2Item { id }
  }
}"
```

### Story point scale

| Points | Effort |
|--------|--------|
| 1 | ≤ 30 min |
| 2 | ~2 hours |
| 3 | ~half day |
| 5 | ~full day |
| 8 | multi-day |
| 13 | week+ |

### Milestones

Milestones are **epics, not sprints** — they group issues by theme and stay open until all issues are resolved.

| Milestone | Theme |
|-----------|-------|
| OKR Sync Accuracy | Reliable data flowing into OKR Running Counts |
| Relevant Tasks are listed in Daily Email | Email content quality and completeness |
| Filter Applicable Key Results to be included in Daily Task List | OKR filtering and task selection logic |

Create a new milestone when work doesn't fit an existing theme.
