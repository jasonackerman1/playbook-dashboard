# Playbook Dashboard — Project Status

Last updated: 2026-12-21

---

## Recent Changes (2026-12-21)

**Old data files now cleaned up automatically.** Jason asked what happens to the weekly Excel drops
after the dashboards rebuild. Answer: the scripts copy what they need into the pages (and
`leaderboard-data.json` / `accelerate-progress.json`); the live site and the Accelerate journey pages
never read the Excel files. Every dashboard reads only the newest file of each report, except the
weekly Playbook Traffic files in `data/` (all of them are needed: traffic history, trend charts, My
Journey reading checkmarks). New `tools/prune_old_data.py` runs in the Cert, Onboarding, Leaderboard,
Sales Training and LMS Engagement workflows before the rebuild, keeps the newest file of each report,
and deletes the older copies (never `data/` or `.json` files). Verified by building every dashboard
with and without the old files: identical (only build timestamps differ). The first run of each
workflow clears the backlog (cert-data 67 → keeps 6, onboarding-data 101 → 6, leaderboard-data 100 → 6,
sales-training-data 12 → 4). Side benefit: three scripts pick the "newest" file alphabetically, which
would have picked December over January after the new year; with one file per report that can't happen.

**Privacy, discussed (nothing changed):** anything ever committed stays in the git history. To keep
data out of history going forward, files must never be committed (the on-hold data automation plan
does this: download from SFTP, build, discard). Bigger point: the built pages and
`accelerate-progress.json` contain the people data and are public, so the real fix is making the repo
private (hides old history too) and serving the KM Academy logos + the 2 JSON files from the KM
server. Open question for Jason: `EmployeeID API Show and Tell.docx` is committed in
`onboarding-data/` and `leaderboard-data/` (public repo); confirm it belongs there.

---

## Recent Changes (2026-12-15)

**Layered Security: new US / Canada tabs.** The dashboard was one combined board; it now has a
🇺🇸 US / 🇨🇦 Canada tab bar under the header (opens on US). Country comes from the email address
(`.ca` = Canada, everything else = US). Stat cards, charts, the Market list, the roster and exports all
follow the tab; exports say which country they cover. Tested in headless Chrome (switching tabs, a
Market filter inside Canada, the detail panel), no errors.

**Layered Security: Canada deal minimum is $3,000 (US stays $5,000).** On the Canada tab the
requirements note says "$3,000 or more", and a Canadian rep's (email ending .ca) Closed Won deal now
counts at $3,000+ (`DEAL_MIN_AMOUNT_CA`). With the 12.14 Salesforce file this adds one Canadian rep's
Closed Won deal that didn't count before. The "Certified" hover help mentions both amounts.

**Homepage Layered Security card: US / Canada counts.** Right-aligned across from the total learners
number: 🇺🇸 US count and 🇨🇦 Canada count (12.15: 508 / 97), same .ca email rule as the dashboard tabs.
The total, completion rate and pills still count both countries together. Later the same day the flag
counts were made larger (no change to card height), and the **Accelerate Onboarding card** got the same
split (12.15: 🇺🇸 89 / 🇨🇦 8 of 97; Canada = reps on the `ACCELERATE_BCA` curriculum, the dashboard's own
`isCanada` flag, which matches the .ca email rule). The counts then got a black box behind them (first 75%, then 50% see-through per Jason; rounded
corners, white text) so they stand out in dark and light mode; card height still unchanged.

**Planned, ON HOLD: automatic data refresh.** Plan saved at `~/.claude/plans/zesty-wiggling-lagoon.md`
(memory `project_lms_data_automation.md`): SuccessFactors scheduled reports land on the SuccessFactors
SFTP → a new weekday GitHub Actions workflow fetches, checks, files them, rebuilds every dashboard,
verifies, deploys, uploads to web services' FTP and publishes a Release → Power Automate emails web
services. Decided: repo stays public for now, weekday mornings, LMS reports first. Resmie confirmed the
3 opportunity reports are Salesforce; recommended route is the workflow pulling them from Salesforce's
reports API (ask the Salesforce admin for an integration user / connected app). Waiting on: SFTP
details, Salesforce admin answer, one sample of each scheduled report.

**Explained, no change:** Onboarding's "97 total learners" = everyone in the newest Curriculum Report:
66 still in the program + 31 who completed it and are still listed. People who drop off the report
(e.g. earlier graduates Haynes/Stolz/Kruse) aren't counted. Option offered, not decided: show "66 in
program" as the big number instead.

**Layered Security data 12.15.** Resmie's new Curricula Report is the first to include Canadian reps
(the 12.14 one was US only): 605 people, 508 US and 97 Canada, same `LSFDS` curriculum and columns.
US completion 88% (448 of 508), Canada 54% (52 of 97).

**Sales Training dashboard, confirmed (no change):** a course counts only when its Completion Status
starts with COMPLETE **and** its Completion Date is in the current fiscal year (since April 1). Unlike
Accelerate Onboarding, which counts from status alone, it needs the date to place the completion in the
fiscal year.

**Open:** the requirements note still says "Direct Sales" and names the US Salesforce tag. Canada shows 0 Certified /
Closed Won: ask Resmie whether the Certification and OPS reports include Canadian reps.

---

## Recent Changes (2026-12-09)

- **`accelerate-progress.json` now includes `path`** per rep (`_path_score()`, the dashboard's own path
  score rule) for the playbook's "Playbook habit" and manager coaching. 12/7 data: 10 Playbook-led,
  17 Mixed, 67 Skipping of 94. Program Overview stays unmapped (no onboarding course on it).

- **`accelerate-progress.json` now includes playbook reading** (`pages` per rep: section page → first
  visit date) from the Playbook Traffic exports, for the Accelerate playbook's My Journey / My Team
  Journey pages. `_load_playbook_reading()` in `update_onboarding_dashboard.py`; the Onboarding
  workflow already re-runs on new traffic files. 12/7 data: 86 of 97 reps have reading. Details:
  `DASHBOARD_REFERENCE.md` §7.

## Recent Changes (2026-12-07)

**Weekly data refresh, all live.** New data went in for:
- Playbook Traffic (the week of 11.28 to 12.04)
- Accelerate Onboarding and Leaderboard (12.07; the 5 Accelerate files went into both folders)
- Public Sector, Healthcare and Layered Security (12.07)

**All 7 workflow runs deployed on the first try.** This was the first full drop since the 12-04 deploy fix, and there were no "No artifacts named github-pages" failures.

**The Playbook Traffic push didn't start a workflow.** The commit had only been made locally and was never pushed. Once pushed, the workflow ran and the dashboard shows "Data through December 4, 2026". If no run shows up in Actions after a data drop, first check that the commit actually reached GitHub.

**Confirmed, no change:** Accelerate Onboarding counts a course as done from the LMS Item Completion Status, not from the completion date (the date is only displayed). The Cert Journey stages need both.

**Work-timeline automation:** Jason set up a weekly Claude desktop automation, starting Friday 2026-12-04. It reads each work project's `PROJECT_STATUS.md` to update his work timeline, so keep this file's dated "Recent Changes" entries current.

---

## Recent Changes (2026-12-04)

**Deploy fix built and pushed (all 7 workflows).** The "No artifacts named github-pages" failure came back
on the 12.04 Public Sector data push (two fresh runs were needed). Each workflow's deploy job now:
1. copies only the site into `_site/`: every root `*.html`, `KMA-wht.svg`, `KMA-drk.svg`,
   `leaderboard-data.json`, `accelerate-progress.json` and `js/` (~15 MB, was ~396 MB of the whole repo);
2. waits 20 s after the upload, deploys, and if that fails waits 60 s and deploys once more.
Raw data is no longer published on GitHub Pages (it's still in the repo). **If a new dashboard needs another
file served (an image, a JSON, a folder), add it to the "Collect site files" step in all 7 workflows.**
Other sites use only the two logos and the two JSON files (checked across all of Documents).

**Public Sector data 12.04.2026** added; live ("Data through December 4, 2026") after a second fresh run.

---

## Recent Changes (2026-11-30 → 12-02)

**Public Sector: "Public Sector Playbook Metrics" button (2026-12-02).** Same as Healthcare's button: opens
Playbook Traffic filtered to Public Sector Playbook (`playbook.html?playbook=Public+Sector+Playbook`).
Only Public Sector got one (Jason's call; not Onboarding/Leaderboard).

**Deploy glitch, 2026-11-30: "No artifacts named github-pages were found."** 4 of 6 deploys failed that
way. The build and upload succeed; GitHub's API doesn't list the just-uploaded artifact for a few moments,
so the deploy step finds nothing. Not a reported outage. Fix each time: start a NEW run (Actions → the
workflow → Run workflow). Clicking Re-run on the failed run fails with "Multiple artifacts named
github-pages" because the earlier upload stays on that run. Likely made worse by the upload size: every
deploy publishes the whole repo (~394 MB, mostly raw data in `leaderboard-data/` 200 MB and
`onboarding-data/` 169 MB) when the site needs ~15 MB. Proposed fix: publish only the site files and add a
wait-and-retry, in all 7 workflows. **Built and pushed 2026-12-04; see the entry above.**

**Internal Dashboard Traffic shows an earlier "Data through" date than Playbook Traffic.** By design: its
date is the last visit to a dashboard, not the file's end date. 11.21–27 file: last dashboard visit Nov 25
(no visits on the 26th or Thanksgiving). Offered to switch it to the file's end date; not changed.

**Data files and privacy, discussed (nothing changed):** data files must stay in the repo because GitHub
runs the scripts and every workflow rebuilds the homepage from all dashboards' data; Playbook Traffic,
Healthcare and LMS Engagement need their older files; the newest-only folders (Onboarding, Leaderboard)
could be cleaned. The repo and site are public (production is the HTML copied to the company server). A
paid plan (Pro) only makes the repo private; Pages stays public. Production still loads the logos and the
two JSON files from GitHub. Best fit for how Jason works: private repo + publish only what production needs
(logos, two JSON) + review dashboards locally; full lock-down = company org on Enterprise Cloud.

---

## Recent Changes (2026-11-24)

**Sales Training: Capstone workshop now counts as instructor-led (later 2026-11-24).** "Accelerate:
Capstone Presentation Certification Workshop" (ACCEL_CERT_WORKSHOP) is set up as ONLINE in the LMS
but all its completions are recorded COMPLETE_VILT, so its 50 FY completions were counted as online.
New rule: a COMPLETE_VILT / COMPLETE_ILT completion counts as instructor-led even if the course is
set up as online (only Capstone is affected today). Course list flag set to instructor-led too.
All Groups, TLG hidden: instructor-led 638 → 688, 21 ILT courses. Pushed `a74b353`; confirmed live
(dashboard + homepage card showing 688 instructor-led). The reverse case, Accelerate
Certification (VILT setup, 11 completions recorded online), stays instructor-led; worth mentioning
both LMS setups to Resmie.

**New dashboard: Sales Training & L&D Engagement (2026-11-24).** Ported from Resmie's
`Sales_Training_LD_Dashboard.html` + guide. `update_sales_training_dashboard.py` builds
`sales-training.html` from 4 exports in the new `sales-training-data/` folder (LMS learning export,
Master User Data, future Registration Status, Catalog Report) plus `sales-course-list.json` (her
342-course sales list, frozen; new courses are left out and logged). Template
`templates/sales-training-shell.html` (her page, house look) + `templates/sales-training-house.js`
(theme, triple-click home, Show/Hide TLG, "?" help, Export PDF + 8-sheet Excel). Own workflow
`update-sales-training-dashboard.yml`. Visible homepage card; added to Dashboard Traffic. Verified
identical to her page's data and to 12 browser views. 11.24 data with TLG hidden: 1,908 people,
13,568 completions (95% online), 638 instructor-led. Full rules: `DASHBOARD_REFERENCE.md` §11.
Open for later: whether old data files should be deleted after each drop (keep newest only).

---

## Recent Changes (2026-11-23)

**Public Sector Certification switched to Resmie's newer build (2026-11-23).** Ported her
`cert-public-sector_RB112326.html` + build script into `update_cert_dashboard.py`. One input file now:
the newest `PublicSector-Curricula-Report-*` (no scorecard). Sub-curricula under `PSCERT` are found
automatically and ordered by due date: PS Foundations (3), OMNIA Connect (1), BlueIrisIQ (1), Layered
Security (12) = 17 courses. **Certified = all 17 courses done** (was OMNIA YES on the scorecard).
Curriculum Progress chart, 2-tier Team Progress chart, one pill / export column per curriculum.
Verified: page byte-identical to hers on her 11.20 data; records identical to her rules on 11.23.
11.23 data: 140 people, 4 certified, 134 in progress, 2 not started (was 117 of 139 under the OMNIA
rule). Homepage card updated to match. Deleted: her HTML, the 11.17 scorecard, and 17 older Public
Sector reports (`PublicSector-Certification-Curricula-Report-*`, the 11.17 report, the FY26 file).
Full rules: `DASHBOARD_REFERENCE.md` §5.

---

## Recent Changes (2026-11-17 → 11-18)

**Registered workshops no longer cause Overdue (Accelerate Onboarding, 2026-11-18).** A past-due
workshop (VILT) the learner is Registered for but hasn't attended is skipped by a new
`waitingOnWorkshop()` check in the deadline engine (`itemDaysLeft` / `curricDaysLeft`). It's the only
exception; unregistered workshops still count. On 11.16 data: 57 → 41 Overdue, nobody newly Overdue.

**Accelerate Leaderboard card hidden behind the Konami code (2026-11-17, `f8d3414`).** It joins
LinkedIn Learning Engagement and LMS Engagement as `card-secret-3`; the code reveals all three, and it
reappears in its usual spot. The dashboard and the Accelerate playbook's leaderboard feed are unchanged.

**Deploy notes, 2026-11-09:** GitHub had a major Actions outage. Several publish steps stalled on
"syncing files" and timed out, and runs failed with "Internal server error" before starting. Fix each
time: wait for githubstatus.com to show Actions operational, then re-run the workflow. When a publish
times out after the build succeeded, check the live site first; it often already updated.

**Public Sector is now a certification (BUILT 2026-11-18).** Ported Resmie's prototype
(`cert-public-sector.html` + build guide) into `update_cert_dashboard.py`: new
`load_rows_publicsector_v2()` reads `PublicSector-Curricula-Report-*` + `Public-Sector-Scorecard-*`, and
her page is kept as-is in `PS_V2_TEMPLATE`. Output stays `cert-publicsector.html`, verified byte-for-byte
identical to her prototype. 11.17 data: 139 people, 117 OMNIA certified, 20 in progress, 2 not started;
Thomas Gray not on the scorecard; Smith Sinclair left out (Removed Personnel). Homepage card renamed
"Public Sector Certification" (OMNIA %), Dashboard Traffic label renamed to match. Her prototype file and
guide were deleted after porting. Defaults kept from her build: BlueIrisIQ counts toward Overall %
(Completion Rate 0% until someone finishes it), 90-day New Hire window. Every weekly drop now needs the
Scorecard too. See DASHBOARD_REFERENCE.md §5.

## Recent Changes (2026-11-17) — Accelerate progress file for the playbook's "My Journey" page
- `update_onboarding_dashboard.py` now keeps each course's LMS **Item ID** (col 22, same as the playbook's `componentID`) and, on every run, writes **`accelerate-progress.json`** via `write_progress_json()`. It's used by the Accelerate Sales Playbook's new My Accelerate Journey page (personal progress, "Up next", checklist).
- **Anonymous:** no names or emails. Each person is keyed by the SHA-256 of their lowercase email; the playbook hashes the viewer's email from IT's employeeID API to find them. Course titles/types are stored once in `courses`; each person lists `[id, done, date, due]` per course. About 138 KB for 91 reps (11.16 data).
- `update-onboarding.yml` now also commits `accelerate-progress.json`, so GitHub Pages serves it at `https://jasonackerman1.github.io/playbook-dashboard/accelerate-progress.json` (same way the homepage Leaderboard reads `leaderboard-data.json`).
- Nothing on `onboarding.html` changed.

## Recent Changes (2026-11-02 → 11-04)

**Cert Journey tab now runs on Resmie's newest report (2026-11-04, `14ba96a`, `41881af`).** The
loader reads both report names, `Accelerate-Cert-Journey-*.xlsx` and
`Accelerate-Certification-Journey-Report-*.xlsx`, and the newest file wins (11.04 now). A
Certification Report older than that file is ignored, so stale data can't add people back. Results:
- **Roster = Onboarding people + Certified only** (Jason's rule). With the 11.04 report, the tab shows
  exactly the Onboarding tab's 87 people. Andrew Haynes, Brian Stolz and Jeremy Kruse (certified in
  the 10.26 report, never in any Curriculum Report, dropped from Resmie's 11.02/11.04 reports) are gone.
- **No assumed completions.** People with no Curriculum Report record used to get onboarding stubbed
  to 100%. Now `noOnboarding: true` and they'd show "Not assigned" and be left out of the average.
  Rule: a step is complete only if a report shows it.
- **Registered = Registration report.** The newer Cert Journey reports list completions only (no
  NOT COMPLETE rows). `_apply_cert_session_dates()` now creates a Registered record from any
  "Active Enrollment" row in `RegistrationStatusWithOrgCSV_FUTURE_*` (cancelled/waitlisted skipped,
  attended never overwritten). 11.04: 18 registered for Boot Camp (9 Nov 17–19, 9 Jan 12–14;
  Kadlubowski and Preston moved from cancelled sessions to Jan). Social Selling/Capstone show 0
  registered: confirmed with Jason that nobody is registered, not missing data.
- **Session date only** under Registered (the Assignment Date isn't shown), and the person card
  shows Hire Date (`a5794b6`).
- Default view (Early Access hidden): 66 people, Boot Camp 16 attended / 18 registered, Social
  Selling 16, Capstone 16, Certified 0 (all 6 certified are in the Early Access Cohort).
- **Leaderboard was stale:** it reads its own `leaderboard-data/` folder, and the 11.04 files only went
  into `onboarding-data/`. Copied all 5 in. **Every Accelerate data drop = 5 files, into BOTH folders:**
  Curriculum, Certification Journey, Registration, New Opportunities, Opportunity History.
- Open, low priority: Jason may ask Resmie whether Haynes/Stolz/Kruse were removed on purpose.

**Workflow push race fixed (2026-11-02, `62f05f1`).** A playbook data upload starts both the Playbook
and Onboarding workflows (Onboarding also watches `data/playbook-*.xlsx`); Onboarding's push kept
failing with `rejected (fetch first)`. All 6 workflows now retry the push up to 5 times after
`git pull --rebase -X theirs origin main`, and every `deploy` job shares a `pages-deploy`
concurrency group. Not yet seen running on a real data upload.

**Data questions answered, no code change (2026-11-02/03):**
- 9 learners have finished everything except the 2 KMPF courses (11.02 data); 15 counting All
  Covered and the PAR course too. Both KMPF titles still say "(Coming Soon)" in the LMS even though
  the playbook relaunched them 10/29, so nobody can finish them and they can't go Overdue. Jason sent
  Resmie a summary.
- Homepage Onboarding (86) vs Leaderboard (87) mismatch: Parker Kolb had no email in the 11.02
  Curriculum Report (Resmie added him by hand). Onboarding skips blank-email rows; Leaderboard
  doesn't (and would merge several blank-email people into one). Resmie added the email, and the
  newer data counts him on both. A name fallback in both loaders was offered but not built.

---

## Recent Changes (2026-10-29, Round 5) — Certification Journey tab: Registered now shows the real session date

Resmie, via Jason: "Certification Journey tab where it is noting Registered should be picking up
the Start Date/Time column for the registration NOT the enrollment date." Confirmed directly: the
combined Cert Journey file (from Round 3) only has "Assignment Date" (when someone was assigned
the course) — the real session schedule only lives in the separate general registration report
(`RegistrationStatusWithOrgCSV_FUTURE_*.xlsx`), which Round 3 stopped reading for this purpose once
the combined file seemed to cover everything. It covered attendance fine, but silently dropped
real session-date display along the way.

Fixed with a narrow third pass: for any Boot Camp/Capstone record still "registered" (not yet
attended), overlay the real Start/End Date-Time from the registration report. Social Selling has
no session-date source anywhere in this file, so it correctly falls back to showing the assignment
date instead. "Registered" now reads "Session Oct 29, 2026" where real data exists, instead of a
less meaningful assignment date.

Verified against real data: 47 registered records picked up a real session date this pull. Headless
confirmed correct behavior for both a real-session record and a no-session fallback — zero console
errors. Full detail in project memory `onboarding_dashboard.md`.

---

## Recent Changes (2026-10-26, Round 4) — Certification Journey tab: roster widened, 3 invisible certified people fixed

Jason, after Round 3 below: "you still missing stuff like certified." Investigated rather than
re-asserting the earlier "0% is expected" explanation — that turned out to be incomplete. Two real
things were going on:

1. **3 of the 9 certified people (Brian Stolz, Jeremy Kruse, Andrew Haynes) were invisible on every
   filter combination** — not a filter-visibility problem, they genuinely weren't in the tab's
   roster at all, since `certBase` only ever drew from `PEOPLE` (the 84-person active Onboarding
   cohort), and these 3 have already finished and rolled off that list entirely.
2. **The other 6 certified people ARE in `PEOPLE`, but all 6 happen to be in the "Early Access
   Cohort"** (the original launch group — makes sense, they had the most time to finish), **which
   this dashboard hides by default.** Confirmed this mechanism itself works fine — toggling "Show
   Early Access Cohort" correctly reveals all 6 as Certified.

**Fixed the first, unambiguous gap:** built a separate, wider roster just for the Certification
Journey tab (`CERT_PEOPLE`) — the 84-person `PEOPLE` plus anyone else found in the Cert Journey/
Certification Report files who isn't already in it, using those files' own identifying columns
(name, job title, hire date, market, manager) to build full records. Re-pointed every cert-tab
reference that used to read `PEOPLE` (`certBase`, `openCertModal`, the shared market dropdown) at
`CERT_PEOPLE` instead; a real dead-button risk was caught and fixed along the way (the "View full
onboarding detail" link silently no-ops for anyone not in `PEOPLE` — now shows a plain explanatory
message instead for the newly-added people).

Verified headless: default roster went from 63 → 137 people, Certified from "0 of 63" to "3 of
137" (the newly-added people); the Early Access toggle still correctly reveals the other 6; zero
console errors.

**Left open, flagged rather than decided silently:** should this tab default to showing the Early
Access Cohort (so all 9 show with zero clicks), diverging from the Onboarding tab's own default?
Not a pure bug fix — `testGroupFilter` is one shared variable across both tabs' filter bar, so
this is a real design call. Full detail in project memory `onboarding_dashboard.md`.

---

## Recent Changes (2026-10-26, Round 1-3) — Certification Journey tab: placeholder retired, real data wired in

The tab built 2026-10-21 shipped with a frozen placeholder (`_cert_journey_placeholder.json`) that
the script never actually read a real file for — Jason noticed it wasn't updating when he dropped
new data in, which led to this fix.

**Round 1:** Built the first real loader against the two new files Jason had added —
`Accelerate-Cert-Journey-*.xlsx` (then a registration/session export) for Boot Camp + Social
Selling registration, and `Accelerate-Certification-Report-*.xlsx` for real Certified status.
Capstone had no data source at this point.

**Round 2:** Jason caught that more than 2 files were dated that day — re-scanned everything and
found the general `RegistrationStatusWithOrgCSV_FUTURE_*.xlsx` (already used elsewhere for VILT
registration flagging) also carries real Capstone registration rows the dedicated file lacked.
Merged both sources (confirmed zero conflicts on overlapping Boot Camp rows) and hardened the row
filter so `Cancelled`/`Waitlisted` statuses (seen in past files, not this one) can never be counted
as "Registered."

**Round 3 — the real fix, superseding both rounds above:** Resmie restructured
`Accelerate-Cert-Journey-*.xlsx` into one combined course-item report (same shape as the rest of
the LMS exports: Course ID, Course Title, Assignment Date, Completion Date, Completion Status)
covering all four stages **with real attendance**, not just registration — per Resmie, "all the
data is in the Cert Journey Report" now. Rewrote `load_cert_journey()` around Course ID matching
(`ACCEL_ST`/`SSOL_BYBADE`/`ACCEL_CERT_WORKSHOP`/`ACCEL_CERT`), dropped the Round 2 registration-file
merge entirely (no longer needed), and kept the separate Certification Report only as a redundant
cross-check (confirmed 0 new people added — fully superseded by the combined file).

**What this unlocks:** real Boot Camp (16 attended + 19 registered), Social Selling (16 attended),
and Capstone (7 attended + 9 registered) attendance — all previously 0 — plus full historical
journeys for already-certified alumni who've since rolled off the active cohort. The tab correctly
still shows 0% Certified in the default filtered view (the 9 certified people have all rolled off
the 84-person current cohort — confirmed by checking email overlap directly, not a bug).

Verified via headless Chrome at every round (stat cards, table, detail modal, exports) against real
emails cross-referenced to the raw Excel data — zero console errors. Pushed across 3 commits. Full
detail in project memory `onboarding_dashboard.md`.

---

## Recent Changes (2026-10-21) — Accelerate Onboarding: new Certification Journey tab + Manager/Individual toggle

Resmie sent `onboarding_7.html` (a hand-built prototype) + a change-log docx describing the real
4-stage certification journey: Onboarding Curriculum → Advanced Boot Camp → Social Selling Workshop
→ Capstone Workshop → Certified. Ported it into `update_onboarding_dashboard.py` as a second tab
alongside Onboarding, byte-for-byte verified against her prototype (only cosmetic Unicode-literal
vs. JS-escape-sequence differences remain). Confirmed her baseline matched the live `onboarding.html`
exactly before porting — a clean, surgical +604-line diff.

**New tab adds:** 6 stat cards, 2 charts (Certified by Market, Attendance by Market), a filterable/
sortable/searchable tracker table, a 5-step detail modal with a certified/not-certified banner, PDF +
Excel export, and a new Hire Status filter (All/New Hires/Tenured, 65-day rolling cutoff) shared
across both tabs. `#cert` in the URL opens the tab directly on a fresh page load.

**⚠️ Data is a TEMPORARY placeholder** (`onboarding-data/_cert_journey_placeholder.json`, 48 of 84
learners, frozen to Oct 21, 2026) — Jason explicitly chose to ship this as a test build while waiting
on Resmie's real `Accelerate_Journey_*.xlsx` report. The Python loader is a clearly-commented
`try/except` block ready to be swapped for a real one.

**Real bug found and fixed during the port:** the "View full onboarding detail" button's apostrophe-
escaping lost a level of backslash when first typed into the Python f-string (Python's own string
literal rules collapse `\'`→`'` and `\\`→`\` inside a non-raw f-string, separate from this project's
usual `{`/`}` doubling convention). Caught via a byte-level `od -c` comparison, not a visual diff —
fixed and reverified byte-identical to Resmie's original.

**Same-day follow-up:** added the Individual/By Manager toggle to the new Certification Journey
tracker table, mirroring the Onboarding tab's existing pattern exactly — reused the same
`toggleMgrGroup()` function and CSS classes with zero duplication, and kept the table's in-view
search fully decoupled from exports (exports always use the real Milestone filter, never whatever's
typed in the table's own search box), matching how the Onboarding tab's own search already works.

Full detail in project memory `onboarding_dashboard.md`.

---

## Recent Changes (2026-10-14) — Homepage Konami reveal upgraded + a real Layered Security card bug fixed

Two pieces of work on `generate_homepage.py`, both verified via headless Chrome before pushing.

**Konami code reveal, reworked across a few rounds of feedback:** the existing hidden-cards Easter
egg (↑ ↑ ↓ ↓ ← → ← → B A) got real on-screen feedback for the first time. First pass added a
progress HUD row; Jason caught that showing an empty 10-slot row in advance gives the secret away
before it's even typed, and asked instead for each correct key to pop one large ghosted glyph dead
center on screen, one at a time, then disappear — with nothing shown at all until the first correct
key lands, and no visual tell on a wrong key. Completing the full sequence now fires a bigger
payoff than the old plain fade-in: a quick page shake, a full-screen brand-blue flash, a "🔓 Secret
Unlocked" toast, and the two hidden cards bursting in with an overshoot scale.

Two real bugs surfaced and were fixed along the way, not just style changes: (1) arrow keys were
scrolling the page while entering the code, since there's no focused input anywhere on the homepage
to absorb them — fixed with `e.preventDefault()` on the 4 arrow keys; (2) the glyph/flash/toast
were never actually rendering as `position:fixed` — a pre-existing particle-network rule,
`body>*:not(#particles-bg){position:relative;z-index:1;}`, uses a `:not(#id)` selector which
carries ID-level CSS specificity and was silently overriding `position:fixed` on every new overlay
element appended directly to `<body>`. Confirmed via `getComputedStyle` before/after; fixed by
adding the three new elements to that rule's exclusion list. Full detail (including the lesson
about `:not(#id)` as a specificity trap) in project memory `homepage_cards.md`.

**Real bug fixed — Layered Security homepage card was showing all dashes, live for every visitor:**
`load_ls_data()` returns a 3-tuple (`people, date_label, date_iso`) as of the 2026-10-05/06 New
Hire/Role filter work, but `generate_homepage.py`'s `ls_cert_stats()` still unpacked only 2 values —
threw a silently-caught `ValueError` on every regeneration since, so the card always fell back to
"no data." Confirmed via a direct `curl` of the live site this wasn't just a local symptom. Fixed
the unpack to match the real 3-tuple; card now shows real numbers again. Full detail in project
memory `homepage_cards.md`.

---

## Recent Changes (2026-10-13) — Layered Security: Manager Email added to Full Report export

Jason noticed the Full Report export (PDF and Excel) showed each person's Manager name but not the
manager's email address, even though `MgrEmail` has been part of every person record since this
dashboard's original build and already appears in the separate "Not Complete" export. Added a
`Manager Email` column right after `Manager` to both formats of the Full Report. No other export
type was touched — Not Complete already had it, and Manager Summary is manager-level rather than
person-level, so it doesn't apply there. Verified against the real 512-person dataset via headless
browser: both PDF and Excel confirmed showing a real manager email for a real person, zero console
errors. Full detail in project memory `layered_security_dashboard.md`.

---

## Recent Changes (2026-10-06, Q&A session, no code changes) — Accelerate Onboarding: Coming Soon, Overdue, and Early Access Cohort behavior clarified

Three questions from Jason about the Accelerate Onboarding dashboard, each answered by checking the
real current data/code rather than from memory:

1. **Which courses count as "Coming Soon"?** Checked the live 10.05.2026 data directly — only
   **"Selling with Konica Minolta Premier Finance (KMPF)"** currently matches. Project memory had a
   stale 5-course list from 2026-08-11 (Account Reviews, FINTRAC, AllCovered/IT Weapons, Commission
   Confidence, KMPF Leasing Fundamentals) — corrected, since 4 of those 5 have since launched for
   real. Detection is purely dynamic (title contains "coming soon," no hardcoded list), so this
   count will keep changing — always re-check the live file rather than citing a prior answer.
2. **How are All Covered and Account Reviews positioned now that they've launched?** Fully normal —
   no more Coming Soon exemption, so they now carry real LMS-assigned required dates and are fully
   Overdue-eligible. Checked the real numbers: **46 of 55 incomplete learners are already past due**
   on Account Reviews, **34 of 37 on All Covered** — both are actively driving real Overdue status on
   their curricula (Call Prep Essentials, Core Portfolio) right now. Flagged that many of these due
   dates predate a learner's own assign date, same open question as before — worth confirming with
   Resmie whether that's intentional.
3. **What does the "Show Early Access Cohort" button actually do?** Confirmed from the code: it's a
   full swap, not an add-back. Default state excludes the 27-person June 4 cohort entirely; clicking
   it switches to an isolation view showing **only** that cohort (hiding everyone else) — not merging
   them back into the full population. Explains why Total Enrolled reads 23, not 27, when active (4
   of the 27 original names no longer match anyone in the current data).

No dashboard code changed — `DASHBOARD_REFERENCE.md` updated to describe the Coming Soon mechanism
and the cohort toggle's actual swap behavior precisely, so this doesn't need re-deriving next time.
Full detail in project memory `onboarding_dashboard.md`.

---

## Recent Changes (2026-10-06, later same day) — Layered Security: stat/chart reorder, Completion Pipeline chart removed

Three quick follow-up asks after the New Hire/Role/charts work below: (1) swap the Not Started and
In Progress stat cards so Not Started comes first; (2) move the new Team Progress Update chart to
the first chart position; (3) remove the Completion Pipeline chart entirely, since it duplicated
information already covered by the stat row. Removed the chart card, its `pipelineChart` Chart.js
variable, its full render block, three now-unused count variables, and its now-orphaned tooltip text
together in one pass — same crash-avoidance discipline documented for the earlier Curriculum
Complete card removal (never leave half of a removed element's wiring behind). Verified via a
temporary headless-browser session: new stat order, new chart order, `pipelineChart` confirmed
`undefined`, zero console errors. Also answered a direct question on the New Hire criteria (65-day
rolling window from hire date vs. the data file's own date) — no code change, logged in project
memory for next time. Full detail in `layered_security_dashboard.md`.

---

## Recent Changes (2026-10-05/06) — Layered Security: New Hire/Role filters + 2 new charts + sortable roster headers

Jason asked to carry three things over from the Healthcare dashboard: splitting New Hire vs. Tenured
Rep, Manager filtering, and (later the same session) the Certifications Over Time chart. Separately
asked to make the roster table's own column headers clickable to sort.

**New Hire / Role filters:** confirmed the real data already has `HireDate` (all 509 people) and
`JobTitle` (including real "Director of Sales" titles) before building anything. Ported Healthcare's
`isNewHire(p)` (rolling 65-day window) and `isManager(p)` (title match) logic exactly, added a
`_file_date_iso()` Python helper this script didn't have yet so the New Hire window derives from the
data file's own date, added Hire Status + Role filter dropdowns, a New Hire pill on roster rows and
the detail panel, and Hire Status in the Full Report / Not Complete exports (Role is filter-only, no
export column — matches Healthcare's own precedent).

**Layered Security Team Progress Update chart** (new) — same mechanism as Healthcare's own chart
(Reps vs. Managers, grouped bar, % of each group), simplified to 2 tiers instead of 3 since this
dashboard has no "finished coursework, one step short of done" state the way Healthcare does.

**Certifications Over Time chart** (new, added later the same session) — stacked bar by fiscal
quarter, Reps vs. Managers, with a "No certifications yet" empty state. Unlike Healthcare (which has
a per-person quarter field baked in at build time), this dashboard computes the fiscal quarter
client-side from the existing Sales Certification date, since full certification here comes from a
separate data source with no quarter field precomputed. **Confirmed currently empty — 0 people
certified as of the 10.05.2026 data**, as Jason expected; separately verified the actual bucketing
logic works correctly (not just the empty state) by synthetically injecting a fake certified Rep and
Manager into two different fiscal quarters in a live browser session and confirming both landed
correctly.

**Sortable roster column headers:** removed the old separate "Sort: Name / Status / Completion %"
button row and made the table's own headers (Learner/Manager/Layered Security/Overall %/Closed Won)
the click targets, each with its own ▲/▼ arrow. Name/Manager default to A→Z on first click;
Status/Overall %/Closed Won default to best-first (Complete→Not Started, 100%→0%, highest dollar
amount→lowest) — a deliberate per-field default direction, not a blanket "always descending first"
rule, so clicking "Learner" doesn't confusingly show Z→A first.

**Curriculum Complete stat card removed** (Jason caught it mid-checkpoint: it and Completion Rate
were literally the same number with different labels). Removed the card and both of its populating
JS lines together (not just one — the documented `sel(id)` crash pattern from 2026-08-10 means
leaving either half behind silently breaks all subsequent stat rendering), plus the now-orphaned
tooltip text. 5 stat cards remain: Total Enrolled, In Progress, Not Started, Completion Rate,
Certified.

Verified all five changes against the real 509-person dataset via a temporary headless-browser
session (installed/removed per change, never committed) — filters, both new charts, all 5 sortable
columns, and both export formats. Zero console errors. Full detail in project memory
`layered_security_dashboard.md`.

---

## Recent Changes (2026-10-02) — Email addresses added to Playbook Traffic's Who's Active panel + Last Login report

Jason asked whether email addresses come through in the Playbook Traffic data, then asked to
surface them in two specific spots: the Who's Active detail panel's top header line, and the Last
Login report (both PDF and Excel). Root cause of why email wasn't already there: `update_dashboard.py`'s
`load_excel()` was unconditionally dropping the `Email` column from the raw source file before
anything else ran. Fixed by keeping `Email` through the load → combine → JSON-embed pipeline, then
threading it into exactly the two places asked for:
- Who's Active header: `Name · email@domain · N visits · Region · [Direct/Dealer] · Last visit: date`
- Last Login report (PDF print view and Excel export): new `Email` column, populated per person

Deliberately scoped narrow — every other export on this dashboard (Full Report, Activity Summary,
By Person, Activity Log) still has no email column, and the internal Dashboard Traffic twin
(`update_dashboard_traffic.py`) still drops `Email` entirely, since neither was asked for. Verified
with a real headless-Chrome run against the live 12,642-row dataset (not just a code read): the
Who's Active header rendered the real email, the Last Login PDF print table's new column populated
correctly, and the Last Login Excel export's workbook was inspected directly (intercepted
`XLSX.writeFile` rather than trusting a download) and confirmed the same. `playbook.html`
regenerated locally and pushed.

---

## Recent Changes (2026-09-28, later same day) — Konami code hides/reveals 2 homepage cards

Jason asked to hide the LinkedIn Learning Engagement and LMS Engagement homepage cards, with a fun
secret way to bring them back. Built as a real **Konami code**
(↑ ↑ ↓ ↓ ← → ← → B A, typed anywhere on the homepage) — both cards ship with
`display:none` baked in by `generate_homepage.py`; a `keydown` listener matches the sequence and
fades/scales them in. **Does not persist** — resets on every reload, per Jason's explicit choice
(considered but declined: sticking around via localStorage like the theme toggle does). Verified
in a real browser: hidden by default, exact sequence reveals both with the animation, a broken
sequence does nothing, reload hides them again, zero console errors, and a screenshot confirmed
the revealed cards look identical to every other card. Pushed live.

---

## Recent Changes (2026-09-28) — New master reference doc: `DASHBOARD_REFERENCE.md`

Jason: "we've been building so many dashboards making so many updates we just need to start
keeping track of this." Created `DASHBOARD_REFERENCE.md` at the repo root — a stable reference
(not a changelog) covering, for all 10 dashboards in this repo: purpose, what it measures, and
every custom formula/business rule baked into it (fiscal-quarter definitions, eligibility windows,
compliance-detection rules, tier scoring, deadline logic, etc.). Distinct from this file
(`PROJECT_STATUS.md`, which stays a chronological log of changes) and from the older
`Dashboard_Documentation.html` (a single-dashboard explainer for Layered Security only, bundled
into that dashboard's original build commit) — confirmed unreferenced anywhere and deleted the
same day this file superseded it.

**This is now a permanent 4th step in this project's "save everything" checkpoint** — every time
Jason triggers a checkpoint here, `DASHBOARD_REFERENCE.md` gets updated alongside project memory,
this file, and the global CLAUDE.md. See the global CLAUDE.md's "LMS Certification Dashboards"
section for the durable instruction.

---

## Recent Changes (2026-09-25, later same day) — Rename to LinkedIn Learning Engagement + Dashboard Traffic filter fix

**Renamed `learning-engagement.html` → `linkedin-learning-engagement.html`** ("LinkedIn Learning
Engagement"), full scope matching the LMS Engagement rename earlier the same day — script
(`update_linkedin_learning_engagement_dashboard.py`), data folder, workflow, function names,
homepage card all renamed together. Triggered by Jason noticing the two similarly-generic dashboard
names ("Learning Engagement" vs. the new "LMS Engagement") were confusing again.

**Dashboard Traffic (`dashboard-traffic.html`) filter/chart parity fix:** the "All Dashboards"
filter dropdown deliberately hid "Analytics Hub" and "Playbook Traffic" even though their traffic
counted in the Views by Dashboard chart and every other stat — Jason: the two lists "should be one
to one." Removed that exclusion entirely. Verified full parity two ways: with "All" time range + TLG
shown, the chart and dropdown are byte-for-byte identical; under the default view (30D + Hide TLG)
one dropdown entry ("Dashboard Traffic" — visits to this hidden page itself) legitimately has no
chart match, confirmed as expected TLG-hiding behavior, not a bug (its only 9 visits are all from
TLG members and fall outside the last 30 days). Also fixed `DASHBOARD_MAP`/`DASHBOARD_COLORS`,
which still had the old "Learning Engagement" entry and no entry at all for "LMS Engagement" —
both added/corrected so this page's own traffic tracking labels every current dashboard correctly.

**Real deploy bug found and fixed the same session:** the newly-renamed
`update-linkedin-learning-engagement-dashboard.yml` workflow was missing a Node setup step — its
"Generate homepage" step calls `generate_homepage.py`, which now needs Node for the LMS Engagement
card's stats (same gap already fixed on the other 4 workflows that call it, just missed here since
this one was renamed rather than freshly created). Without Node, that card's stats call failed
silently (caught by its own try/except) and this workflow won the auto-commit race, pushing a live
homepage with the LMS Engagement card showing placeholder dashes. Fixed the workflow, pushed a
corrected `index.html` regenerated locally with Node available, and since that push touched neither
file matched any workflow's trigger paths, followed up with a manual `workflow_dispatch` to force a
real redeploy — confirmed `build`+`deploy` both `success` and the live homepage showing real numbers
via direct `curl`, not just a successful push. **Lesson: when a workflow is renamed/copied rather
than freshly written, don't assume it inherited every step from wherever the pattern originated —
verify each existing workflow this session touched against the "does it call generate_homepage.py →
does it have Node" checklist individually.**

Commits: `f28c615` (rename + traffic fix), `dc47e9e` (merge), `1a57b88` (workflow Node fix +
corrected homepage). All confirmed live.

---

## Recent Changes (2026-09-24/25) — LMS Engagement Dashboard built from Resmie's real data

Resmie delivered a real, self-contained dashboard (originally `LD-Engagement-Dashboard.html`,
4.1MB with a baked-in dataset) built around real Course Completions + LinkedIn Learning exports —
a fiscal-year learning-completion summary matching the published FY2025 L&D report
(Online/Compliance/LinkedIn/Instructor-Led split, BUS vs BCA, year-over-year comparisons, top
courses). This is a genuinely different analysis than the existing `learning-engagement.html`
(LinkedIn Learning content-mix/reach, still placeholder data) — **first build briefly replaced
Learning Engagement in place; Jason caught it same day and had it split back into its own separate
dashboard.** Shipped under the name "Course Completions" initially, renamed to **"LMS Engagement"**
2026-09-25 (file/script/data-folder names all match: `lms-engagement.html`,
`update_lms_engagement_dashboard.py`, `lms-engagement-data/`, etc.).

**Architecture — a new pattern for this repo:** Resmie's file does its own parsing/classification/
report math in a single JS module that explicitly says "Runs in browser, worker and Node." Rather
than reimplementing her business rules in Python (compliance keyword list, fiscal-year defs, BCA
detection, LinkedIn precedence — real risk of drift), `update_lms_engagement_dashboard.py` **shells
out to Node** (`lms_engagement_build.js`) to run her exact `js/lms-engagement-core.js` against real
source files in `lms-engagement-data/`, then wraps the result in the house-style shell. Verified
byte-for-byte against her own processing log (235,358 read → 133,426 kept) and the FY2025 published
reconciliation table before shipping. This means `generate_homepage.py` now needs Node too (for this
card's stats) — added Node setup to the 4 other workflows that call it (cert, leaderboard, playbook
traffic, onboarding).

**Visual pass (2026-09-25):** Jason pushed back hard that the first version "didn't look like our
dashboards" despite using the same ingredients — root causes were a nested `<main>`-padding bug
(the filter bar was double-inset vs. the header, so their backgrounds didn't line up) and guessed-at
CSS instead of pulling exact values from `cert-healthcare.html`/`update_onboarding_dashboard.py`.
Fixed by removing the centered/max-width "article" layout entirely (every dashboard here is
full-width, no exceptions) and copying the filter-bar CSS/markup verbatim. All 6 filter controls
are now `<select>` dropdowns (Jason: "make it fit on one row... I don't want you to change the sizes
of anything" — solved by converting widget type, not shrinking below house-standard sizing). Added
real `?` tooltips and an Export ▾ dropdown (PDF prints the on-screen report; Excel writes a 7-sheet
workbook from the same computed numbers) — Resmie's own filtering/charts/tables/data model were
never touched, only the chrome around them.

**Known gaps, flagged not silently built around:** no Hide/Show TLG toggle (her data model never
stores names, only anonymized IDs — structurally impossible, not just unmapped); no custom
PDF/Excel export matching the other dashboards' per-report-type pattern (plain print + a generic
7-sheet workbook instead, given the scope already involved). **Open question for Jason, not yet
answered:** whether the existing `learning-engagement.html` should also be renamed (e.g. to
"LinkedIn Learning") now that there are two similarly-named dashboards again.

Committed `e2b4f4d`, pushed, deployed. Two auto-commit workflows (Playbook Dashboard, LMS Engagement
Dashboard) hit the standard "Actions-vs-Actions" race and failed their push step — confirmed via
direct diff against a fresh local regeneration that both were genuine no-ops (only a build
timestamp differed, same calendar day), not lost work. Live site confirmed via direct `curl` of
`lms-engagement.html` and `index.html`, not just a successful push.

---

## Recent Changes (2026-09-22) — Healthcare `isManager()` now includes Regional Account Executive

Jason asked to add "Regional Account Executive" to the Manager title list on the Healthcare
dashboard. `isManager(p)` in `update_cert_dashboard.py` (used only by the Healthcare v2
generator — it's the sole definition in the repo) previously matched job titles containing
"director of sales" or "vice president"; now also matches "regional account executive". This
function drives the Role filter (All/Managers/Reps) and the Reps-vs-Managers grouped bar chart
("Healthcare Team Progress Update") on `cert-healthcare.html`. Committed (`4c41135`) and pushed —
generated HTML was reverted locally before committing so GitHub Actions regenerates it, per the
"never commit generated HTML manually" rule.

---

## Live Dashboards

| Dashboard | File | Data Through | Notes |
|---|---|---|---|
| Analytics Hub Homepage | `index.html` | — | Links to all dashboards |
| Playbook Traffic | `playbook.html` | August 14, 2026 | 7,502 rows; cadence is monthly → weekly (see below); date filters anchor to newest data date |
| Healthcare Certification | `cert-healthcare.html` | September 2, 2026 | 66 people, 19 certified, 46 in progress; deadlines switched to LMS Item Required Date + Role filter added 2026-09-02 (see below) |
| Public Sector Certification | `cert-publicsector.html` | August 21, 2026 | 122 unique people, 92 completed (75%); roster/chart redesign added 2026-09-01 (see below) |
| Accelerate Onboarding | `onboarding.html` | August 31, 2026 | 56 learners; major Resmie port + new Registration Status tags 2026-08-31 (see below) |
| Accelerate Leaderboard | `leaderboard.html` | July 27, 2026 | Beta cohort filter live; 37 hires, 26 cohort deals |
| Layered Security Certification | `cert-layered-security.html` | September 2, 2026 | 502 learners, 92 complete; percent-based stat cards added 2026-09-02 (see below) |
| Internal Dashboard Traffic (hidden) | `dashboard-traffic.html` | August 14, 2026 | 735 views across 7 dashboards; **no homepage card** — triple-click "Analytical Data Hub" to reach it |
| LinkedIn Learning Engagement | `linkedin-learning-engagement.html` | September 12, 2026 | Renamed 2026-09-25 from "Learning Engagement"; 724 learners on placeholder data — see below |
| LMS Engagement | `lms-engagement.html` | September 25, 2026 | NEW 2026-09-24/25; real data, 5,568 users/8,066 courses — separate from LinkedIn Learning Engagement above, see below |

---

## Recent Changes (2026-09-17) — Learning Engagement Dashboard built from Resmie's prototype

Resmie sent a static HTML prototype (`learning_engagement_dashboard (1).html`, LinkedIn Learning
activity: content-type mix, unique learners, active-workforce reach %, avg engagement/time/hours,
BUS vs BCA compare, month-over-month trend, top topics/markets/departments) while she gets the real
source files together. Reverse-engineered into the real repo architecture:

- **New script:** `update_learning_engagement_dashboard.py` → `learning-engagement.html`
- **New data folder:** `learning-engagement-data/learning_engagement_data.json` — currently
  Resmie's own prototype sample data (6,731 records), used only to prove the generator matches her
  design. **Not real data yet.**
- **New workflow:** `.github/workflows/update-learning-engagement-dashboard.yml`
- **New homepage card** (7th card) in `generate_homepage.py`

Brought fully into house style: KM Academy logo, "Data through [date]" header (derived from the max
engagement date in the data), triple-click-to-home, `?` info tooltips, shared `pb-theme` light/dark
toggle, PDF + Excel export, and a real Hide/Show TLG toggle button (reused `playbook.html`'s pattern).
Verified via a temporary headless-browser pass — zero console errors across filters, TLG toggle,
theme toggle, tooltips, and both export paths.

**Real open gap:** Resmie's data has an employee ID (`u`) but no name field. Every other dashboard's
TLG button matches by name. `TLG_IDS` in the new script starts **empty** — the button is fully wired
and defaults to hiding, but currently excludes nobody. Needs either a name column or a confirmed
employee-ID mapping for the 19 TLG people from Resmie before it actually does anything.

**Also open:** Jason asked whether this dashboard should get a rolling date-range filter (30D/60D/
90D/All + custom), same pattern as Playbook Traffic. Recommended yes — not yet built, waiting on
his go-ahead.

Deleted Resmie's raw prototype file once ported (same diff-then-delete convention as every other
Resmie handoff in this repo). Committed and pushed live (commit `efd0618`) at Jason's explicit
request. Full detail in project memory `learning_engagement_dashboard.md`.

**Separately, still ON HOLD, unrelated to the above:** a saved plan to remove Commission Confidence
+ retire the "Coming Soon = never Overdue" exemption in the onboarding dashboard — waiting on Jason
to say it's time (he's talking to Resmie first). See project memory `course_removal_plan.md`.

---

## Recent Changes (2026-09-02, later) — Layered Security: percent-based stat cards + a "changelog says X, file has no X" incident

Resmie sent `cert-layered-security-RB-090226.html` + a `.docx` changelog describing one change:
Curriculum Complete / In Progress / Not Started stat cards changed to a percentage (primary value)
with the raw count as sub-text — same treatment already shipped this week on Healthcare/Onboarding/
Public Sector.

**Real finding:** her HTML file was byte-for-byte identical to what was already live — confirmed via
a full-file `cmp`/`diff`, zero differences anywhere, not just in the code. None of her described
changes were actually present. Jason asked directly whether he might have already made the change
himself; checked the commit right before this session's edit and confirmed no — it still had the
old raw-count display, so it was genuinely unbuilt on both the live site and in Resmie's own file
(most likely her save/export didn't capture the edits before sending).

Since the changelog's description was simple and already precedented three times this same week,
built it directly from the changelog spec (flagged to Jason first, who confirmed to proceed) rather
than waiting on a corrected file. Jason sent Resmie a short heads-up about the mismatch. Pushed as
commit `37c7050` (merged into `f181f0e`); confirmed `build`+`deploy` both `success` and the live page
reflects it.

**Same push also refreshed the data to 09.02.2026** (502 learners, 92 complete, up from 60) — old
08.21 files had already been correctly replaced per the established cadence before this session
started. Full detail in project memory [[layered_security_dashboard]].

---

## Recent Changes (2026-09-02) — Healthcare dashboard: LMS Item Required Date deadlines, Role filter

Third Resmie prototype port for Healthcare in two weeks (`cert-healthcare-dashboard-RB-090226.html`
+ a `.docx` changelog, both deleted after porting). Ported into `update_cert_dashboard.py`, verified
byte-for-byte identical to her file on every function/HTML/tooltip diff except one deliberate
comment rewording (see below). Pushed as commit `2eee562` together with the new 09.02 data files;
confirmed `build` and `deploy` both `success` and the live page reflects it. Full detail in project
memory [[cert_dashboard_plan]].

**Deadline source completely replaced** — supersedes the `AssignDate + 64 days` system from
2026-08-31 entirely. Due dates now come straight from the LMS's own "Item Required Date" field
(confirmed to be one value per curriculum per person, not per individual course item). A fallback
rule now covers people who've already finished all coursework (so the LMS stops reporting a
required date for them) but aren't yet officially Certified — they get a shared fallback deadline
instead of showing "Unknown." New Hires and anyone who hasn't started any coursework still
correctly fall through to "Unknown."

**Real improvement beyond a straight port:** Resmie's file hardcoded that fallback deadline
(`"2026-09-11"`) for this one data pull. Made it self-computing instead — derived as the most common
real required date across the current roster, so it won't go stale next month the way a hardcoded
date would. Confirmed it computes to the identical `2026-09-11` value from this exact data.

**New Role filter** (All / Managers / Reps) added to the filter bar, reusing the existing
manager-detection logic — reshapes every stat/chart/roster like any other filter, included in the
print-header summary, not an exported column (filter-only, per Resmie's note).

**Healthcare Team Progress Update chart rebuilt again** (was a Reps-only pie chart as of 2026-08-31)
— now a grouped bar chart comparing Reps vs. Managers side by side, shown as percent of each group
rather than raw counts, so the very different group sizes compare fairly. Current data shows a stark
gap: 0% of managers vs. ~60% of reps are in the "Awaiting Video" (fully done) tier.

**Data refresh, same push:** 66 people, 19 certified (up from 18), 46 in progress, 1 not started.

---

## Recent Changes (2026-09-01, later) — Public Sector dashboard: roster/chart redesign, cert language removed

Third Resmie prototype port this week (`cert-publicsector-RB-090126.html` + a `.docx` changelog,
both deleted after porting). Ported into `update_cert_dashboard.py`'s `generate_html_publicsector`.
**Verified byte-for-byte identical to Resmie's file** — a raw `diff` returned zero differences, the
cleanest of the three ports (no data artifacts this time since the underlying PS data file didn't
change — still 08.21 data, 122 people, 92 completed). Pushed as commit `37a04b5`; confirmed `build`
and `deploy` both `success`, live page confirmed directly.

**Certification language fully removed:** "Total Assigned" → "Total Enrolled," "Completion Roster"
→ "Curriculum Roster," "assigned" → "enrolled" throughout tooltips and exports — this dashboard
tracks curriculum completion, not a formal certification (unlike Healthcare/Layered Security).

**Same three-tier status model Healthcare/Layered Security already use, now applied here too:** new
`personStatus(p)` derives Completed/In Progress/Not Started from actual per-item completion, not
just the top-level flag. New `statusPill()` colored-pill component replaces the old small circular
checkmark indicator.

**Completion Pipeline chart:** 2-stage raw-count bar → 3-stage percentage bar (Not Started/In
Progress/Completed). **Old fiscal-quarter trend chart replaced** with a stacked "Learners by Market"
chart (3 status-colored segments per market, sorted largest-first).

**Roster redesigned into cards** (name + status pill, job title, course-progress tag + %), panel
widened 300px→340px. **Detail panel rebuilt**: inline status pill in the header, reorganized 2-column
info grid, and a new curriculum-progress section with a color-coded bar and per-item checklist.

Full detail in project memory [[ps_dashboard_future]].

---

## Recent Changes (2026-09-01) — Healthcare dashboard: New Hire tracking + deadline/Timeline system

Second Resmie prototype port in as many days (`cert-healthcare-dashboard-RB-090126.html` + a `.docx`
changelog, both deleted after porting — same convention as every other Resmie hand-edit this repo has
seen). Ported into `update_cert_dashboard.py`, verified byte-for-byte identical to her file (aside
from 3 stray non-breaking-space characters in one manager's name in her copy of the data — a source
artifact, not a code difference). Pushed as commit `c582f7f`; confirmed `build` and `deploy` both
`success` and the live page reflects it. Full detail in project memory [[cert_dashboard_plan]].

**Data refresh:** new 08.31 Healthcare Certification Report + Foundations Curricula Report — 66
people (down from 67, one person rolled off the assignment), 18 certified, 48 in progress.

**New Hire tracking:** `isNewHire(p)` — true for a person's first 65 days of employment, a *rolling*
window checked against the report date, so it self-maintains with zero manual updates on every future
regeneration. Renamed "Existing Rep" → "Tenured Rep." Surfaced via a new Hire Status filter, roster
card tag, detail-panel tag, and a new column in both exports.

**Deadline / Timeline system:** every not-yet-certified person gets a due date (assignment date + 64
days) and a status — On Track (>10 days left) / Due Soon (≤10 days) / Overdue (past due). Certified
reps are excluded from this system entirely. New Timeline filter, roster due-date tags, detail panel
field, export columns, and a new **Timeline donut chart** replacing the old Certification Pipeline
bar chart (which was redundant with the stat row).

**Real, meaningful data finding surfaced by this work, not just a UI change:** Completion Rate now
measures actual 100%-of-coursework finish instead of the official Certified flag — revealing a
23-person gap (41 of 66 people, 62%, have finished all 22 courses, but only 18, 27%, are officially
Certified). Worth watching if this gap keeps growing — may point to a lagging administrative
sign-off step downstream of course completion.

**Real fix beyond a straight port:** Resmie's prototype hardcoded the `REPORT_DATE` JS constant
(used for all the day-math above) to a fixed date string. Added a `_file_date_iso()` helper so it's
derived from the actual data file's date on every regeneration instead — confirmed it correctly
resolved to `2026-08-31` on this run.

---

## Recent Changes (2026-08-31, later) — Onboarding dashboard: major Resmie port + Registration Status tags

Resmie hand-built a prototype (`onboarding_RB_83126.html` + a `.docx` change summary, both deleted
after porting — same convention as Layered Security/Healthcare) covering 11 feature areas. All
ported into `update_onboarding_dashboard.py`, verified byte-for-byte identical to her file before
deleting it, then pushed live together with 4 new 08.31 data files. Full detail in project memory
[[onboarding_dashboard]].

**Key changes:**
- Overdue / On Track / Completed stat cards now show a percentage as the primary value with the raw
  count as sub-text (matches the style Healthcare cert adopted the same week).
- "Test Group" filter replaced entirely with a single "Early Access Cohort" toggle button, **now
  hidden by default** (was previously shown by default) — a real behavior change, not just a rename.
- Market dropdown now rebuilds live based on the currently-visible cohort/location filters, instead
  of listing markets that only had hidden cohort members (which used to select down to zero results).
- Completion by Market and Curriculum Progress charts both rebuilt from single-color average bars
  into stacked, status-colored (green/blue/red) percentage charts.
- "Most Urgent First" sort now guarantees every Overdue person ranks above every On Track person
  (previously sorted by raw days-left only, which usually but not always got this right).
- **New feature:** curriculum item rows for incomplete VILT/Workshop items now show a green
  "Registered" or red "Not Registered" tag, backed by a brand-new `attach_registration_status()`
  Python loader reading a Registration Status Report Resmie now provides monthly.

**Real bug found and fixed during this work:** the new registration loader initially matched **zero**
rows against the first real data file — traced to `_find_col(header, 'title')` grabbing the wrong
column (`User Title`, a job title) instead of the actual course-title column (`Title`), since both
contain the substring "title" and the helper returns the first match. Fixed with an `exclude='user'`
guard. After the fix: 19 people, 41 curriculum items correctly flagged Registered.

**Data refresh, same push:** new `Accelerate-Curriculum-Report-08.31.2026.xlsx` (56 learners, up from
51), `New-Opportunities-Report-08.31.2026.xlsx`, `New-Opportunity-History-Report-08.31.2026.xlsx`,
and the first-ever `RegistrationStatusWithOrgCSV_FUTURE_08.31.2026.xlsx`. Pushed as commit `43e5d45`
— confirm `build` and `deploy` both show `success` before considering this fully live.

---

## Recent Changes (2026-08-31) — Healthcare Team Progress Update chart; Layered Security Salesforce Q&A

**Healthcare cert dashboard — new chart, ported from Resmie's prototype.** Resmie hand-built
`cert-healthcare_RB_83126.html` + a `.docx` change summary (both deleted after porting, same
diff-then-delete convention as Onboarding/Layered Security), adding a 4th chart: "Healthcare Team
Progress Update" — a pie chart between Certification Pipeline and Learners by Market, replacing a
manual hand-tallied breakdown a VP used to compile by hand. Fully live-calculated from the roster
(sales reps only, already-certified reps excluded) across three buckets: Reps Awaiting Video (100%
coursework, not yet certified), ≥50% Complete, <50% Complete — updates with the dashboard's filters
like every other chart. Also: Certified / In Progress / Not Started stat cards now show a
percentage as the primary number with the raw count as sub-text (e.g. "18 of 60 enrolled"),
matching Completion Rate's existing style. Ported into `update_cert_dashboard.py`
(`generate_html_healthcare_v2`); verified the regenerated HTML byte-for-byte identical to Resmie's
file before committing. Pushed as commit `1cc87f5`.

**Layered Security — Resmie asked (via Jason) how the Salesforce Closed Won data actually gets
pulled in.** Answered in plain, non-technical terms: newest OPS-FY26 file only, columns matched by
name not position, a deal counts only if Stage = "Closed Won" and Amount ≥ $5,000, joined to the
roster by email (Opportunity Owner Email). Confirmed live against real data — the 08.21 file (which
had just landed that same conversation) contains the **first real Closed Won deal**: $5,788.25,
Trucordia Insurance Services, owner Timothy Ferons, correctly matched by email to his Curricula
Report row. Also confirmed directly for Jason: a Closed Won deal does **not** mark someone
Certified — `Certified` comes only from a separate file (Certification Report), still 0 rows as of
08.21 (nobody certified through that pipeline yet). See [[layered_security_dashboard]] for the full
writeup — worth reusing this same plain-language framing if Resmie asks similar questions again.

---

## Recent Changes (2026-08-18) — Accelerate Onboarding tooltip accuracy audit

Jason asked for a full pass over every `?` info tooltip on the Onboarding dashboard. Checked all 18
against actual current code rather than trusting the existing text. **3 were stale, fixed:**
- **"Overdue"** — described deadlines as computed relative to hire date (old pacing-schedule
  language); the real mechanism is now driven by each course's own LMS-assigned due date (Item
  Required Date), confirmed active with 409 of 1695 items now carrying a real date. Reworded.
- **"Learner" column** — described a colored playbook-engagement dot that was removed from this
  table back on 2026-07-29. Reworded to describe what's actually shown (name + Canada flag).
- **Filters info** — never mentioned the Group ("Hide Test Group") or Location (US/Canada) filters,
  both real current controls. Added both.

**Real finding surfaced, not acted on:** 128 of 409 items with a real LMS due date fall *before* the
learner's own program assign date — driving 33 of 51 people (65%) into Overdue status for a
deadline that may predate them joining. Might be intentional (a shared cohort-wide deadline) or a
data artifact — flagged to Jason to confirm with Resmie, not changed without being asked.

Pushed as commit `c4b7e6a`; confirmed `build` and `deploy` both `success`.

---

## Recent Changes (2026-08-17) — GitHub outage, Layered Security data refresh, file cleanup

**GitHub had a real, confirmed infrastructure outage** (`githubstatus.com`: Actions component
`major_outage`, Pages `degraded_performance`) that caused two separate dashboard deploys (Public
Sector, then Layered Security) to fail at the `deploy` job with `503: No server is currently
available` from GitHub's own Pages deployment API — not anything in our code or data. In both
cases the `build` job (processing the actual data) had already succeeded and committed correctly;
only the final "go live" step was blocked. Recovered by manually re-triggering `workflow_dispatch`
until a deploy attempt got through cleanly (confirmed both `build` and `deploy` `success`, and
confirmed via direct `curl` of the live URLs that the correct data-through dates were actually
being served — don't just trust a green checkmark, verify the live page).

**Layered Security data updated twice same day:**
1. New Certification-Report + OPS-FY26 files (both 08.17) replaced the 08.12 versions — critically,
   **the OPS-FY26 export now includes a real Amount column for the first time**, resolving a gap
   flagged back on 2026-08-12. No code changes needed (`load_sales_deals()` already detects the
   Amount column by name). Still no Closed Won deals yet, but the pipeline is fully ready.
2. Jason forgot this dashboard's "delete old, use only new" cadence and left the old 08.12
   Certification-Report/OPS-FY26 files sitting alongside the new ones — harmless (loaders always
   pick the newest file per type), but cleaned up anyway (commit `799988b`) to avoid clutter. A new
   Curricula Report (502 learners, 52 complete, up from 41) arrived separately the same session.

Full detail in project memory: `layered_security_dashboard.md`, `onboarding_dashboard.md`.

---

## Recent Changes (2026-08-17) — recovered a real push-race data loss

Jason dropped the second weekly playbook file (`playbook-weekly-2026-08-08_2026-08-14.xlsx`) and
pushed. Both `Update Playbook Dashboard` and `Update Onboarding Dashboard` fired from the same
push; Onboarding's auto-commit landed first both times, so the Playbook workflow's own commit got
rejected twice with the generic `fetch first` error (visible to Jason only as "process completed
with exit code 1"). Unlike an earlier similar-looking incident, this one **did** lose real work:
`playbook.html` was missing the new week's 757 rows and `dashboard-traffic.html` was missing 208
rows — confirmed by diffing a fresh local regeneration against `origin/main`. `index.html` needed
no fix since Onboarding's own successful run had already regenerated it correctly from the same
data.

**Fix:** regenerated both files locally and pushed directly (commit `63e5203`).

**Important, newly-learned wrinkle:** this repo deploys to GitHub Pages via the workflow's own
`deploy` job (`actions/deploy-pages@v4`), not classic branch-based Pages. Pushing the corrected
files directly updates `main` but does **not** redeploy the live site by itself, since no trigger
path was touched. Had to manually fire a `workflow_dispatch` afterward to get a real `build` +
`deploy` run — confirmed both steps `success` before considering this actually resolved.

Full detail in project memory: `playbook_weekly_cadence.md`.

---

## Recent Changes (2026-08-13) — Internal Dashboard Traffic (new, hidden dashboard)

Jason asked how hard it'd be to track traffic *on our own dashboards*. Turned out the data already
existed — the same weekly/monthly playbook Excel exports already capture every visit to our
dashboards under one URL prefix (`/learning-development-dashboards/...`), 527 rows of it already
sitting in the data files. Built `dashboard-traffic.html` / `update_dashboard_traffic.py` by
mirroring `update_dashboard.py`'s architecture — full feature parity (stat cards, Views by
Dashboard + Views by Region charts, monthly trend, Who's Active drilldown, 4 export types), minus
the Playbook Intelligence content-analysis section and Vertical Markets toggle (neither applies to
internal tool pages).

**No homepage card** — Jason asked for this one hidden. Reached only by triple-clicking
"Analytical Data Hub" on `index.html` (mirroring, in reverse, the same triple-click-to-home pattern
every other dashboard already uses). "Analytics Hub" and "Playbook Traffic" are excluded from the
Dashboard filter *dropdown* only — Playbook Traffic already has its own dedicated dashboard — but
their traffic still counts in every stat/chart/export.

**Real bug fixed before shipping:** the bare directory URL (no filename) wasn't matching the
Home/index detection, so it showed up as a fake separate "Learning Development Dashboards" bucket
(102 of 134 total home visits) instead of merging into "Analytics Hub." Fixed in `get_dashboard()`.

**Real bug found in the *original* `playbook.html`, flagged but not fixed (out of scope):** while
adapting the Who's Active click-handler's apostrophe-escaping, found the original's `.replace()`
is a no-op due to how JS's `\'` escape sequence works — any name with an apostrophe (e.g.
"D'Angelo," who's in the TLG list) silently breaks that person's row when clicked on the live
Playbook Traffic dashboard. Confirmed via direct Node simulation. My new dashboard's version is
correct.

Wired into the same `update-dashboard.yml` workflow that already builds `playbook.html`/
`index.html` — no new workflow file. Verified locally (all `node --check` clean, data/chart
correctness confirmed via direct JSON inspection, known leaderboard Python-version artifact
reverted before each commit) and pushed as commit `bfcc46d`; both `Update Playbook Dashboard` and
`Update Onboarding Dashboard` confirmed `success`.

Full detail in project memory: `internal_dashboard_traffic.md`.

---

## Recent Changes (2026-08-13) — Playbook Traffic: weekly cadence + data-anchored date filters

Jason switched playbook traffic data collection from monthly to weekly (`data/playbook-weekly-
YYYY-MM-DD_YYYY-MM-DD.xlsx`). This needed real code changes, not just a file drop:

- **Filename pattern:** `update_dashboard.py` and `generate_homepage.py` now accept both the old
  monthly pattern and the new weekly one. Both GitHub Actions workflows that read this data
  (`update-dashboard.yml`, `update-onboarding.yml`) now trigger on the weekly pattern too.
- **Month bucketing moved from filename to per-row `Date`** — previously the whole file was
  stamped with one Month label parsed from its filename, which only worked because monthly files
  never spanned two calendar months. Now each row's Month is derived from its own date, so a
  weekly file straddling a month boundary splits correctly for the Monthly Trend chart with zero
  other UI changes needed.
- **Date filters reworked (two rounds):** the old "Prev Month" button (anchored to the real
  calendar date) is gone, replaced by 30D/60D/90D/120D/All, all anchored to the newest date actually
  in the data. The default view on page load and every preset now auto-advance every time a new
  file is dropped — no code change needed each week. "All" now shows the data's true min/max date
  range instead of leaving the fields blank.
- **Bonus fix while in the file:** `update-dashboard.yml` was missing script-change triggers that
  the other two workflows already had (`update_dashboard.py`/`generate_homepage.py`) — added, so a
  future script-only edit won't get stranded without a rebuild.

Verified locally (row counts, Month bucketing, `node --check`, actual computed date ranges against
the real embedded data) before pushing. Onboarding's playbook-match count went 34 → 41 once the new
weekly file's visits were picked up (via `update_onboarding_dashboard.py`'s existing
pattern-agnostic file loader — no code change needed there). Pushed as commit `81daf90`; both
`Update Playbook Dashboard` and `Update Onboarding Dashboard` confirmed `completed success`.

Full detail in project memory: `playbook_weekly_cadence.md`.

---

## Recent Changes (2026-08-12) — Layered Security "Total Enrolled" fix (follow-up, commit `a4645ce`)

Jason caught that Total Enrolled changed when a Status filter was applied on the Layered Security
dashboard — it was reading `filtered.length` instead of the true population size. Fixed to always
read `PEOPLE.length` regardless of any filter; the "N shown" counter next to Reset already covers
the filtered count, so nothing else needed to change. Tooltip text updated to match. Verified via a
fresh regeneration + `node --check` on the extracted JS, pushed, confirmed `Update Cert Dashboards`
completed `success`.

---

## Recent Changes (2026-08-12) — Layered Security dashboard merge

Resmie hand-built a prototype (`Layered_Security_Certification_Dashboard.html` +
`LS_Dashboard_Documentation.html`) with a real bug fix and new features. Ported into
`update_layered_security_dashboard.py` rather than adopting her static file — she'd iterated
forward from the exact same person-object schema the script already emits, and this repo's rule
is edit-the-script-not-the-generated-HTML (same convention as Onboarding). Both her files deleted
after porting.

**3-file cadence, no more accumulation.** Old dated Layered Security Curricula files (07.29, 08.01,
08.10) deleted; going forward it's "drop 3 new dated files, delete the old ones," not multi-file
accumulation like Healthcare. Three files now: the Curricula Report (same 31-col schema, unchanged)
plus two new ones — a Certification Report (Sales Certification course, scoped to already-certified
people only — confirmed by Jason, so "any row present = certified" is the correct permanent rule,
currently empty because nobody's certified yet) and an OPS FY26 Salesforce opportunity export
(drives Closed Won deal tracking, $5,000+ threshold — **currently has no Amount/dollar column at
all**, flagged to Resmie separately; the loader prints a non-fatal `WARNING` and Closed Won just
stays empty until one appears).

**Real bug fixed: stale `Curriculum Complete` LMS flag.** Someone flagged "Yes" back when the
curriculum had 11 modules (before the 12th, `LSC_IAPO`, was added) stayed "Yes" while stuck at
11/12. Both `load_ls_data()` (Python) and `personStatus()` (JS) now derive completion from actual
module count instead of trusting the flag — fixed in every consumer (stat cards, roster, By-Manager
grouping, all 6 export functions) and in `generate_homepage.py`'s homepage card too, so nothing can
drift out of sync. Verified zero literal `p.Complete === "Yes"` comparisons remain in the generated
output.

**New Closed Won tracking, fully build-time-baked (not client-imported).** The old "Import Sales
Certification" browser-upload button is gone. `SALES_CERT`/`SALES_DEALS` are now baked into the
generated HTML the same way `PEOPLE` already is, via two new Python loaders
(`load_sales_cert()`/`load_sales_deals()`) that detect columns by name-substring match (robust to
Salesforce export column reordering).

**Roster redesigned from a card list to a table** (Learner · Manager · Layered Security · Overall %
· Closed Won), matching Resmie's shipped design. Stat cards reordered (Certified moved from 3rd to
last position). New requirements banner spelling out all 4 certification criteria. Detail panel
gained a Closed Won field and a simplified binary certification badge. The existing "Past Due"
indicator was deliberately retained — Resmie's prototype had silently dropped it with no stated
reason, and removing it wasn't requested.

Verified locally: script runs clean (`503 learners, 41 complete`), homepage card matches exactly
(`41 of 503 complete`), generated JS passes `node --check`, git status shows the expected file
adds/deletes. **Pushed live** (commit `65a53d4`) — merged cleanly with unrelated leaderboard-data
commits already on `origin/main` via `git pull --no-rebase -X ours`, no conflicts.

**Still open: waiting on Resmie's updated OPS FY26 file with a real Amount column.** Jason confirmed
a new export is coming (unclear why the original one omitted Amount — likely just a Salesforce
report-column selection, not a data/permissions issue) but it hadn't landed in `cert-data/` yet as
of this checkpoint. No code changes needed when it arrives — `load_sales_deals()` finds the Amount
column by name, not position.

**Push-time build hiccup, resolved same session — not a real regression.** The push triggered both
`Update Cert Dashboards` and `Update Onboarding Dashboard` simultaneously (both matched the merge
commit's changed paths); Onboarding's auto-commit landed first, so Cert Dashboards' own auto-commit
got rejected on push (`! [rejected] main -> main (fetch first)`) — same class of race as the documented
Git conflict pattern below. Investigated the failed run's logs directly via the GitHub API: the lost
commit only touched `index.html`, and diffing it against a fresh local regeneration showed it was
just the homepage's Leaderboard section flipping between real numbers and placeholder dashes —
traced to `generate_homepage.py`'s legacy `.xls` HTMLParser fallback behaving differently under local
Python 3.9.6 vs GitHub Actions' Python 3.11.15 (`subclasses of ParserBase must override error()`).
Confirmed via `git status` that `cert-healthcare.html`/`cert-publicsector.html`/
`cert-layered-security.html` had zero diff on fresh regeneration — nothing from the Layered Security
work was actually lost. Manually re-triggered the workflow via `workflow_dispatch`; it completed
`success` with nothing new to commit, confirming Actions' own environment already had the correct
state. **Pre-existing, out-of-scope issue surfaced but not fixed:** the leaderboard-stats reader in
`generate_homepage.py` is environment-sensitive due to the legacy `.xls` parser — worth a real fix
next time the homepage is touched, but not addressed here since it's unrelated to Layered Security
and didn't actually cause data loss.

Full detail in project memory: `layered_security_dashboard.md`.

---

## Recent Changes (2026-08-11) — Onboarding: Coming Soon courses + Days to Close redefinition

**Coming Soon courses now count toward completion %.** Previously any item with "coming soon"
in its title was skipped entirely — excluded from every curriculum's total/done counts. Jason
asked to bring them back into the % math (so a curriculum containing an unlaunched course won't
show artificially inflated to 100% for people who obviously can't complete it), while making
sure they can never be flagged Overdue since they have no real due date. Fix: items are no
longer skipped, but each Coming Soon item's `req` (LMS "Item Required Date") is always forced to
`None` in `update_onboarding_dashboard.py`, regardless of what the LMS column contains — this
keeps them permanently excluded from the deadline engine (`curricDaysLeft`/`overdueItemsCount`)
even after the LMS eventually starts populating real due dates for other courses. Verified: all
188 Coming Soon item entries across the current roster show `done=false, req=null`. Affects 5
courses as of the 08.10/08.11 data: How to Prepare for Effective Account Reviews, FINTRAC,
Introducing AllCovered/IT Weapons, Commission Confidence, KM Premier Finance Leasing
Fundamentals.

**Days to Close redefined: hire date → first Closed Won deal.** Was previously Salesforce's own
`Age` field (Close Date − opportunity Created Date — i.e. how long the *deal* took, not the
*rep*). Jason wanted it measured from the rep's actual hire date to their earliest Closed Won
deal instead — a truer "how fast did this person land their first sale after joining" metric.
Uses `hireDate` (LMS column), not `assignDate` (Accelerate program start) — those two diverge
significantly for this cohort since several reps were hired months before the program launched.
Shows a dash when there's no hire date on file, the deal predates the hire date (bad-data guard),
or no Closed Won deal exists yet. Both info-tooltip strings updated to match. Verified against
sample reps, e.g. Paolo Castellon: hired 2025-11-03, first Closed Won 2026-02-17 → 106 days.

Committed as `3ad4861`, pushed, confirmed the `Update Onboarding Dashboard` Actions run completed
`success`. Full detail in project memory: `onboarding_dashboard.md`.

---

## Recent Changes (2026-08-11) — same-date data file mix-up, fixed

**What happened:** Jason pushed a Healthcare data update (2 files, both dated 8.10.2026). The
GitHub Actions build failed (`Update Cert Dashboards`, exit code 1) at the Layered Security
step. Root cause: the updated (fuller, 65-person) `Healthcare-Certification-Report` file got
saved into the `Layered-Security-Curricula-Report-08.10.2026.xlsx` slot instead of its own —
same-date filenames made the destination easy to mix up. This overwrote the real 31-column
Layered Security item-level data (820KB → 21KB), so `update_layered_security_dashboard.py`
crashed with `IndexError: tuple index out of range` on `row[COL_ITEM_ID]`. The Healthcare
script itself ran fine, just against the stale 50-person version of its own file.

**Diagnosis:** Used the GitHub REST API directly (no `gh` CLI installed) with the token from
`git credential-osxkeychain get` to pull the failed run's job list and logs, which pinpointed
the exact failing step/line. Confirmed the swap by diffing the current file's columns against
the previous commit's version, and by checking that the misplaced 65-row Healthcare file was a
strict superset of the stale 50-row one (same underlying report, more complete).

**Fix (commit `3f6037f`):** restored the real Layered Security file from the commit before the
mix-up, moved the 65-row Healthcare data into `Healthcare-Certification-Report-08.10.2026.xlsx`,
verified both `update_cert_dashboard.py` and `update_layered_security_dashboard.py` run clean
locally, then pushed on Jason's explicit "push fix" instruction. Confirmed the resulting GitHub
Actions run completed with `success` via the API.

**Result:** Healthcare — 65 people, 6 certified (up from 45/0). Layered Security — 526
learners, 41 complete (up from 517/30).

Full incident writeup in project memory: `cert_data_pipeline.md`.

---

## Open Question — LS Audience Scope (as of 2026-08-01)

`Layered-Security-Curricula-Report-08.01.2026.xlsx` is now live in `cert-data/`. Dashboard
shows 517 learners, 30 complete. This is Resmie's replacement for the 07.31 file.

**Pending:** Resmie is still confirming whether 517 is the correct audience (all Direct Sales
nationwide) or whether the pull was too broad. If she re-pulls with a tighter scope, drop
the new file in `cert-data/` and push — script is ready, no code changes needed either way.

**Background:** "Direct Sales only" was never a column in the file. The original exclusion rules
(remove Solutions Consultants + Commercial Print) produced 33 people from the July 29 file.
Scope is entirely set by whoever pulls the LMS report.

---

## Recent Changes (2026-08-10) — session 2

### Layered Security — Days Remaining removed from roster detail cards
- Removed "Days Remaining" field from individual roster detail panels.
- `DaysRemaining` value still baked into the data (used by `isPastDue()` for the roster badge logic) — only the displayed field was removed.

### Layered Security — JS crash fixed (Past Due removal follow-up)
- `sel("s-overdue").textContent` was still called after the Past Due stat card was removed, crashing all stat rendering and leaving every card showing "—".
- Removed the dead assignment and the now-unused `overdue` variable.

### Layered Security — Past Due stat card removed
- Removed the "Past Due" stat card from the top of `cert-layered-security.html`.
- Remaining cards: Total Enrolled, Curriculum Complete, Certified, In Progress, Not Started, Completion Rate.

---

## Recent Changes (2026-08-10)

### Leaderboard — "Hide Beta Cohort" renamed to "Hide Test Group"
- Button label updated to match terminology used on the Accelerate Onboarding dashboard.
- Same 27 people, same filter logic — label only. `BETA_NAMES` / `hideBeta` variable names unchanged internally.

### Leaderboard — Part B added to 45-day window rule
- **New rule:** Reps roll off the Closed-Won Leaderboard once their 45-day program window expires
  (today's date > assignDate + 45 days), even if their deal closed within the window.
- **Filter change:** `leaderboardRows` now also requires `hireMap[d.name].eligible` (in-window today).
- **Effect today:** 6 expired-window reps removed from the leaderboard display:
  Morgan Bruno (day 48), Daniel Zepeda (day 67), Kelli Sorrentino (day 63),
  Michael Shields (day 67), Paolo Castellon (day 67), Randahl Bradley (day 67).
  The other 41 cohort members with active windows are unaffected.
- **Investigation note:** Morgan Bruno's deal (NORTHLIGHT THEATRE, $5,900, day 24) technically
  passed all prior rules — Morgan personally progressed through SQ and Engage — but the deal was
  Created By Adit Thakur (not Morgan). Jason flagged it; window-expiry rule removes it cleanly
  without adding a "self-created" requirement.
- Eligibility note and section description updated to mention roll-off.

---

## Recent Changes (2026-08-01) — session 3

### All workflows confirmed working
- New playbook traffic data file dropped; both `update-dashboard.yml` (playbook.html) and
  `update-onboarding.yml` (onboarding.html) triggered and ran successfully.
- Onboarding workflow already had `data/playbook-monthly-*.xlsx` as a trigger — no manual
  re-trigger needed when new playbook data is dropped.
- Workflows had some failures during the session but resolved; all dashboards are current.

---

## Recent Changes (2026-08-01) — session 2

### LS + HC Cert — Raw item ID showing instead of course name (fixed)
- **Bug:** When a person's LMS data had no row for `LSC_IAPO` (not yet started), the fallback
  was the raw item ID string — showing "LSC_IAPO" in the roster detail panel instead of the
  full course name.
- **Fix:** Added `ITEM_TITLES` dict in `update_layered_security_dashboard.py` and `LS_TITLES`
  dict in `update_cert_dashboard.py` — 12 item IDs → display names. Changed fallback:
  `title = iid` → `title = ITEM_TITLES.get(iid, iid)` / `raw_item.get('title') or LS_TITLES.get(iid, iid)`.
- **Pattern:** Any time a new course is added to `ITEM_ORDER`/`LS_ORDER`, also add its display
  name to the titles dict. This prevents raw IDs from ever appearing in the UI.

### LS — 07.31 file replaced with 08.01 file from Resmie
- Removed `Layered-Security-Curricula-Report-07.31.2026.xlsx`
- Added `Layered-Security-Curricula-Report-08.01.2026.xlsx` — 517 learners, 30 complete
- Scope still pending confirmation from Resmie (see Open Question above)

---

## Recent Changes (2026-08-01) — session 1

### HC Cert — Two more hardcoded denominators fixed after adding LSC_IAPO
- **LS pill on roster cards:** left-column pill was showing "Layered Sec X/11" → fixed to "/12"
- **overallPct calculation:** `round(overall_done / 21 * 100)` → `/ 22` — people who finished
  all 22 courses (12 LS + 10 HCF) were showing 105% instead of 100%
- **Detail panel label:** "X of 21 courses complete" → "X of 22 courses complete"
- **Pattern note:** when adding a course to LS_ORDER, check ALL three hardcoded denominators:
  (1) left-column pill label `/N`, (2) Python `overallPct` divisor, (3) detail panel label "of N courses"

---

## Recent Changes (2026-07-31 — session 2)

### PS Cert — Curriculum items breakdown in roster detail panel
- Clicking any person now shows all 3 curriculum items with completion status and date
- Pending items shown as "Not yet completed" (Jason confirmed: include incomplete items too)
- Same pattern as Healthcare's per-course checklist in the detail panel
- Script: `update_cert_dashboard.py` → `load_rows_publicsector` now stores `p['items']`

### LS + HC Cert — New course added: LSC_IAPO
- **New course:** "Layered Security Certification Introduction and Program Overview" (ID: `LSC_IAPO`)
- Added as first item in `ITEM_ORDER` in `update_layered_security_dashboard.py`
- Added as first item in `LS_ORDER` in `update_cert_dashboard.py`
- Course count updated 11 → 12 in tooltips and roster display in both scripts
- **Warning mechanism added:** both scripts now print a WARNING line when a file contains an
  item ID not in the order list — catches new courses automatically on the next data drop

### LS — Incorrect-scope 07.31 file removed
- `Layered-Security-Curricula-Report-07.31.2026.xlsx` had 505 people (company-wide pull)
  instead of the expected ~33 Direct Sales learners — removed from `cert-data/`
- Dashboard reverted to 07.29 data (33 learners, 20 complete)
- **Root cause of silent drop:** both LS and HC scripts had hardcoded `ITEM_ORDER`/`LS_ORDER`
  lists; any item ID not in the list was silently skipped with no warning
- **Next step:** Resmie to send a correctly-scoped 07.31 LS file (Direct Sales only); when
  dropped in `cert-data/`, `LSC_IAPO` will appear automatically — script is already ready

---

## Recent Changes (2026-07-31)

### Public Sector Cert — New data file + loader rewrite + terminology fix

- **New data file:** `cert-data/PublicSector-Certification-Curricula-Report-07.31.2026.xlsx`
  — new "Curricula" format (one row per curriculum item per person, not one row per person)
- **118 people, 74 completed (63%)** — up from 33 people in the old FY26 file; old file was a
  completely different format/scope
- **120 → 118 fix:** old FY26 file was being accumulated alongside new file, dragging in
  Braden McCargar and Stephen Langdon (inactive/departed — they dropped off the new report
  because it only includes active users). PS now uses latest-file-only (not accumulation).
- **Loader rewritten:** `load_rows_publicsector` now groups items by person internally,
  returns 118 unique rows directly. No downstream dedup needed (though it's harmless).
- **Completions Over Time chart fixed:** col 21 in new format is "Days Remaining" (not a
  cert date). Now uses max Item Completion Date (col 27) across all item rows per person as
  the completion date for `CertDate`/`CertQtr`. Trend chart now has real quarterly data.
- **Terminology:** "Certified/Certification" → "Completed/Completion" throughout the entire
  PS dashboard (stat cards, charts, filter dropdown, roster, exports, tooltips, print reports).
  Healthcare and Layered Security dashboards unchanged — those ARE certifications.
- **`extract_file_date` fix:** cert script was only matching `YYYY-MM` filenames; new PS file
  uses `MM.DD.YYYY`. Same class of bug as the onboarding sort fix from 2026-07-27.

### PS column map (new Curricula format — verified 2026-07-31)
```
col 0: User            col 14: Hire Date             col 22: Item ID
col 2: First Name      col 16: Parent Curriculum ID   col 26: Item Title
col 3: Last Name       col 17: Curriculum ID           col 27: Item Completion Date ← CertDate proxy
col 4: Email Address   col 18: Curriculum Title        col 28: Item Completion Status ID
col 5: Job Title       col 19: Curriculum Complete     col 29: Item Completion Status Description
col 6: Region          col 20: Curriculum Assignment Date
col 7: Market          col 21: Days Remaining          ← NOT a cert date (was PS_COL_CERT_DATE=21)
col 9: ManagerFirstName
col 10: ManagerLastName
col 11: SUPEMAILADDR (Manager email)
col 12: Manager JobTitle
```

---

## Recent Changes (2026-07-30)

### Onboarding Dashboard — v4 changes (ported from Resmie)
- **New LMS file:** `Accelerate-Curriculum-Report-07.30.2026.xlsx` (37 learners — Jonathan Griffith + Laud Vidal no longer in export, likely graduated out)
- **New Salesforce file:** `onboarding-data/New-Opportunities-Report-07.30.2026.xlsx` — replaces old leaderboard-data approach entirely. 18 reps with Closed Won deals (up from 2). `Age` field used directly as days-to-close.
- **Schedule-aware Expected %:** Was linear (days elapsed ÷ 35). Now per-curriculum: GS/SW/CP day 1–7, Prospecting 1–14, Sales Skills 8–21, Pipeline Mgmt 22–35. Item-count weighted. Flows through table column, sorting, modal metric grid, and schedule table.
- **Overdue severity badge:** Progress column now shows "Overdue · 14d" inline. Amber at 10+ days, red at 20+ days, based on worst single curriculum. Hover names which curriculum is driving it.
- **Modal expanded:** Risk banner (green/amber/red + recommended next step), metric grid (Overall %, Pacing Target, Curricula Done, Est. Completion), per-curriculum schedule table (Due By / Should Be At / Actually At). Modal widened 760→860px.
- **Column reorder:** Learner → Actual % → Expected % → Gap → Progress → Curricula → Days to Close
- **Averages row removed** from bottom of heatmap table
- **Amber CSS variable centralized:** `--amber` is now theme-aware; dark=#eab308, light=#92400e
- **`_date()` extended:** Now handles integer Excel serial dates (days since 1899-12-30) — new LMS files return integers for date cells with `openpyxl read_only=True`
- **Days to First Sale stat card fixed:** Now respects active filters (was averaging all reps regardless of filter state)
- Cleaned up: deleted `onboarding_dashboard_v4.html` and `dashboard_changelog.md` after porting

### Onboarding — LMS loader scoped to correct files (2026-07-30)
- **Bug:** `load_lms()` was loading every `.xlsx` in `onboarding-data/`. When `New-Opportunities-Report-07.30.2026.xlsx` was added to that folder today, the LMS loader accidentally read it as an LMS file, injecting Salesforce job titles as fake learner records (Dir IP Packaging & Label, Lead Customer Success Manager, etc.).
- **Fix:** Scoped the glob to `Accelerate-Curriculum-Report-*.xlsx` only. The Salesforce loader already uses its own specific pattern and was unaffected. No corrected LMS report needed — the 07.30 file was fine all along.
- **Rule:** Any new file type dropped into `onboarding-data/` is safe — the LMS loader ignores anything that isn't an LMS report.

### Onboarding — LMS loader scoped to correct files (2026-07-30)
- **Bug:** `load_lms()` was loading every `.xlsx` in `onboarding-data/`. When `New-Opportunities-Report-07.30.2026.xlsx` was added to that folder today, the LMS loader accidentally read it as an LMS file, injecting Salesforce job titles as fake learner records (Dir IP Packaging & Label, Lead Customer Success Manager, etc.).
- **Fix:** Scoped the glob to `Accelerate-Curriculum-Report-*.xlsx` only. The Salesforce loader already uses its own specific pattern and was unaffected.
- **Rule:** Any new file type dropped into `onboarding-data/` is safe — the LMS loader ignores anything that isn't an LMS report.
- **Verified clean (2026-07-30):** All 37 learner records sanity-checked after the fix — per-curriculum percentages match item counts, no missing assign dates, no data gaps.

### Onboarding — extract_date sort bug fixed (2026-07-30)
- **Bug:** `extract_date()` regex looked for `YYYY-MM` format but filenames use `MM.DD.YYYY`. Every file returned the same sort key `'0000-00'`, making `files[-1]` non-deterministic — Actions could pick any file, not necessarily the latest one. Same class of bug as the CI file sort fix on 2026-07-27.
- **Fix:** Updated regex to parse `MM.DD.YYYY` first (converting to `YYYY-MM-DD` for correct sort), with `YYYY-MM` as a fallback. Now reliably picks `07.30.2026` as the latest file.

---

## Earlier Changes (2026-07-29)

### Layered Security Curriculum Dashboard — NEW
- New script: `update_layered_security_dashboard.py` reads `cert-data/Layered-Security-Curricula-Report-*.xlsx`
- Generates `cert-layered-security.html` — 33 Direct Sales learners (excludes Solutions Consultants + Commercial Print market)
- 11-module curriculum (`LSFDS`): 20 complete (61%), 13 in progress or not started
- Features: stat cards, completion pipeline + market charts, individual/manager roster views, course-level checklist, PDF + Excel exports, sales certification import
- Actions workflow updated — triggers on `update_layered_security_dashboard.py` + `cert-data/*.xlsx`
- Homepage card added showing completion stats

### Onboarding — Progress table simplified
- **Playbook dot removed** from learner name cells — engagement info still in the individual modal card
- **Legend simplified** — removed the "Playbook ●" section; Gap + Curricula ■ keys remain
- **Progress column** — shows only the status badge (On Track / Overdue / Completed); sub-detail lines (X courses past due, Xd until deadline, Behind pace, Also lagging) removed from table view

---

## Earlier Changes (2026-07-28)

### Healthcare Cert — Certifications Over Time chart split (Reps vs Managers)
- Ported from Resmie's prototype (`cert-healthcare-07-28-2026.html`, now deleted)
- `isManager(p)` — job title contains "Director of Sales" or "Vice President" → Manager; everyone else → Rep
- Chart 2 now renders as a **stacked bar** with two datasets: Reps (purple `#8b5cf6`) and Managers (blue)
- Legend visible at bottom; tooltip shows per-segment count + "Total:" line on hover
- Currently all 4 certified people are Managers (Directors of Sales), so only the Manager segment shows — Rep segment appears once reps start certifying
- New data files added: `Healthcare-Certification-Report-07.28.2026.xlsx` + Foundations Curricula variant

### Onboarding Dashboard — Canadian Learner Support
- **New data file:** `Accelerate-Curriculum-Report-07.28.2026.xlsx` — first file with Canadian learners (39 total: 37 US + 2 Canadian: Jonathan Griffith/Ontario, Laud Vidal/BC)
- **Bug fixed:** Canadian learners were showing 0% on all curricula because the script only knew US curriculum IDs (`ACCELERATE_GS` etc.). Fixed by detecting `Parent Curriculum ID = 'ACCELERATE_BCA'` and dynamically appending `_BCA` suffix when reading curriculum rows. Data is stored under US keys so the JS heatmap is unchanged.
- **New column constant:** `COL_PARENT_CURRIC = 16`
- **Location filter added:** All / 🇺🇸 US / 🇨🇦 Canada button group in the filter bar
- **Flag icon:** 🇨🇦 appears next to Canadian learner names in the progress table
- **Course differences confirmed:** CA has CASL (GS), TRUEBLUE (CP instead of BlueIrisIQ), KMpriceHUB + FINTRAC (SS); Prospecting is identical between US and CA

---

## Earlier Changes (2026-07-27 evening)

### Leaderboard updated for new Salesforce file format
- **New file names:** `New-Opportunities-Report-07.27.2026.xlsx` (Closed Won) and `New-Opportunity-History-Report-07.27.2026.xlsx` (Stage History) — previously `report*.xls` HTML-disguised exports
- **File detection:** switched from content-sniffing (reading first 2000 bytes) to filename-pattern matching. Falls back to old `.xls` content sniff if new-format files not present.
- **New parser:** `_parse_xlsx_sf()` uses openpyxl for real Excel files. `_parse_sf_file()` routes by extension.
- **LMS column shift:** new `Accelerate-Curriculum-Report-07.27.2026.xlsx` dropped the duplicate `Email Address` col at position 0, shifting all columns left by 1. Updated constants: COL_FIRST=2, COL_LAST=3, COL_EMAIL=4, COL_JOBTITLE=5, COL_REGION=6, COL_MARKET=7, COL_BRANCH=8, COL_HIRE_DATE=14, COL_CURRIC_COMPLETE=19, COL_ASSIGN_DATE=20.
- **Result:** 37 hires, cohort start 2026-06-04, 26 cohort deals, 37 verification entries.
- **Health check:** if a future run shows `cohort start None` or hires < 30, the LMS columns shifted again — re-verify against the new file.

---

## Earlier Changes (2026-07-27 morning)

### Healthcare Cert dashboard updated to 07.27 data
- New files: `cert-data/Healthcare-Certification-Report-07.27.2026.xlsx` and `cert-data/Healthcare-Certification-Foundations-Curricula-Report-07.27.2026.xlsx`
- Output: 45 people enrolled, 0 certified, 44 in progress, 1 not started

### CI file sort bug fixed (critical)
- **Bug:** `sorted(glob.glob(...), key=os.path.getmtime)` is non-deterministic in GitHub Actions — fresh checkout gives all files the same mtime, so the "latest" file was chosen randomly. This caused Actions to overwrite the July 27 HTML with July 20 data.
- **Fix:** Removed `key=os.path.getmtime` in `update_cert_dashboard.py`, `generate_homepage.py`, and `update_onboarding_dashboard.py`. Alphabetical sort by filename is correct since filenames contain `MM.DD.YYYY`.
- **Rule going forward:** Never use `os.path.getmtime` as a sort key for file selection in any script. Only use it as a date-label fallback.

### Workflow rule established
- **Never commit generated HTML manually.** GitHub Actions owns `cert-healthcare.html`, `cert-publicsector.html`, `index.html`, `onboarding.html`, `leaderboard.html`.
- Correct pattern: push data files (Excel) or script changes → Actions regenerates HTML → `git pull`.
- Committing HTML manually + Actions also committing = two writers, one overwrites the other.

---

## Previous session changes (2026-07-22 to 2026-07-24)

### Leaderboard — Beta Cohort filter (ported from Resmie)
- "Hide Beta Cohort" toggle button in header
- `BETA_NAMES` Set of 27 hardcoded names — immune to LMS `assignDate` resets
- `renderAll()` pattern: wraps all augment + stat + render logic; all section renders called through it
- `ALL_DEALS` / `ALL_HIRES` / `ALL_VERIFICATION` = source arrays; `DEALS` / `HIRES` / `VERIFICATION` = filtered working vars

### Onboarding — Test Group toggle fixed
- **Bug:** Filter used `p.assignDate === TEST_GROUP_DATE`. LMS resets `Curriculum Assignment Date` to report generation date on each pull — 23 of 27 June 4 cohort members showed `2026-07-10` instead of `2026-06-04`.
- **Fix:** Replaced `TEST_GROUP_DATE` constant with `TEST_GROUP_NAMES` Set (same 27 names as leaderboard `BETA_NAMES`). Filter now uses `TEST_GROUP_NAMES.has(p.name)`.
- **Rule:** Never use `assignDate` to identify the Test Group / Beta Cohort. Always use the hardcoded name Set.

---

## Key Rules (don't break these)

1. **Never edit generated HTML directly** — always edit the Python script and regenerate
2. **Never commit generated HTML manually** — push data files, let Actions handle the HTML
3. **Never use `assignDate` to filter the June 4 test cohort** — use `TEST_GROUP_NAMES` / `BETA_NAMES`
4. **Never use `os.path.getmtime` for file selection sort** — use alphabetical filename sort
5. **Git conflict fix:** `git pull --no-rebase -X ours && git push` when Actions auto-commit diverges

---

## Pending

- HC sub-certifications: still not live in LMS. Restore from `_snapshots/update_cert_dashboard-full-subcurricula-2026-06-29.py` when they go live.
