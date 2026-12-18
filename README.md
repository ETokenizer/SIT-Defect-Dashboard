# CALM Defect Status Dashboard V2.3
Connect PPG Phase 2 · PMO Governance Toolkit · Developed by Leon, Powered by AI

## What's new in V2.3
1. "Aging of Open Defects": every bar (0–7 d, 8–14 d, ...) is a click filter for the Defect Details.
2. "Defect Status Mix": every bar (Retest Required, In Process, ...) is a click filter.
3. Priority chips (Very High / High / Medium / Low) under both charts are click filters
   (a priority legend was added under Defect Status Mix as well).
4. Click again, remove the chip under "Applied", or press Reset to clear. Filters combine with
   Workstream, Aged, Quality rule etc. Keyboard: Tab + Enter.
5. Reminder email: after "Create Outlook draft" succeeds, the email window closes automatically
   (confirmation and any unresolved names are shown in a message at the bottom of the page).

## What's new in V2.2
1. Aged threshold configurable per view (⚙ Settings): Data Migration and SIT2 separately, default 7 days
   (Scope blank uses 7). Stored in dm_config.json -> views -> DM / SIT2 -> aging_days.
2. Header KPI "Aged > N days" for the current view; click it to list only those open defects.
3. "Open Defects by Workstream & Priority": column "Aged > N d" between Total and Δ vs prior
   (incl. TOTAL row); click a number to filter the Defect Details.

## Upgrade from V2.1 / V2.2
Close the old server window, unzip V2.3 into a new folder, copy dm_config.json and dm_defect_history.db
from the old folder, start Start_CALM_Defect_Dashboard.bat and check the header shows V2.3.
(From V2.1: then set the Aged thresholds in ⚙ Settings.)

---
Previous version notes:

# CALM Defect Status Dashboard V2.1
Connect PPG Phase 2 · PMO Governance Toolkit · Developed by Leon, Powered by AI

## What's new in V2.1
1. Defect Quality Check integrated (Data Quality section -> "Defect Quality Check", collapsed by default)
   - Same Category 1-10 rules and parameters as SIT2 Defect Quality Check V3.6 (quality_rules.json,
     engine in defect_quality_rules.py). Verified: identical findings to V3.6 for open SIT2 defects.
   - Only OPEN defects are checked (closed = workstream_rules.json -> closed_statuses; Resolved = closed).
   - KPI cards, clickable rule findings (filter the table), compliance by workstream, rule-by-view reference.
   - Data Migration view: MOCK1/MOCK2 both valid, Release and Data-team rule not checked,
     wrong tag format = Warning. SIT2 and Scope blank: exactly as V3.6.
   - Table: new "Quality" column (E/W badges, filter + sort). Drawer: list of findings.
   - Email: "Include required fixes" (on by default for creator correction): Required-fixes column,
     non-compliant cells highlighted (red = Error, amber = Warning).
2. Similar Defects & Recurring Themes (bottom of the page, collapsed by default)
   - Possible duplicates: open defects with similar Title/Description, across Data Migration, SIT2, Scope blank.
   - Possible recurrence: open defect similar to a CLOSED defect.
   - Recurring themes: word cloud + top 10 of the current view; click a word to filter the table.
   - Local TF-IDF text similarity, adjustable threshold (default 70%). No data leaves the PC. Hints only.

## Upgrade from V2.0
Close the old server window, unzip V2.1 into a new folder, copy dm_config.json and dm_defect_history.db
from the V2.0 folder, start Start_CALM_Defect_Dashboard.bat and check the header shows V2.1.

---
Previous version notes:

# CALM Defect Status Dashboard V2.0
Connect PPG Phase 2 · PMO Governance Toolkit · Developed by Leon, Powered by AI
(previously "Data Migration Defect Dashboard" V1.x)

## What's new in V2.0
1. One dashboard, three views (tabs): Data Migration | SIT2 | Scope blank
   - Scope = MOCK1 / MOCK2 -> Data Migration (Workstream derived from Title/Tags/Team rules)
   - any other Scope       -> SIT2 (Workstream = Scope)
   - blank Scope           -> "Scope blank": needs correction; reminder goes to Created by
   The Data Migration Scope list is editable in Settings.
2. Open vs Closed trend by DATE (no longer by snapshot):
   red = open defects at the end of each day, green = cumulative closed,
   grey dashed = linear forecast of open up to the view's milestone date.
   The same mini-trend is shown per workstream in the table.
   Built from Created On and the closed date (Actual Completion Date; Changed On if empty).
   -> The CALM export must INCLUDE CLOSED DEFECTS and ALL SCOPES (one Excel file).
3. New / Closed since last report calculated from dates
   (Open now = open at prior report + new - closed).
4. Created by (from V1.2): column, filter, sort, group, search, CSV;
   follow-up reminder = To Responsible, Cc Created by; click Created by = correction request to the creator.
5. Per-view milestone (e.g. Dress Rehearsal for Data Migration, SIT2 Exit for SIT2) and email subject.

## Upgrade from V1.x
1. Close the old server window.
2. Unzip V2.0 into a NEW folder.
3. Copy dm_config.json and dm_defect_history.db from the old folder into the V2.0 folder.
   - Settings are migrated automatically (Dress Rehearsal date -> Data Migration milestone, port 8766 -> 8767).
   - The database is upgraded in place; old snapshots are kept as Data Migration history.
4. Double-click Start_CALM_Defect_Dashboard.bat -> http://127.0.0.1:8767, header shows V2.0.
5. Settings: point the Excel path to the new CALM export (all Scopes, incl. closed), set the SIT2 milestone.

## Check once
Data Quality -> "Which Defect Status values count as closed?" - every closed CALM status must be
listed in workstream_rules.json -> "closed_statuses", otherwise it is counted as open.

## Files
Start_CALM_Defect_Dashboard.bat · calm_defect_server.py · calm_defect_dashboard.html ·
workstream_rules.json (DM workstream rules, RAG, closed statuses) · people_email_map.json (optional) ·
dm_config.json / dm_defect_history.db (created on first run or copied from V1.x)
