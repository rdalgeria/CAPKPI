# Team KPI — Google Sheets Workbook + Apps Script (Version 1)

**Team KPI** is a Google Sheets workbook with an Apps Script add-on. Download the ready-made workbook, upload it to Google Sheets, and your team is ready to go.

**This is Version 1.** It gives you a working KPI system for one team, with six weighted dimensions, a Dashboard, a manager panel and a KPI engine. We are now working toward **Version 2**. Version 2 aims to add more features, better charts and easier setup. This version is still useful now, and your feedback can help shape Version 2.

## Why I built this

I am an aspiring data analyst. I built Team KPI because I saw two problems in my own group works:

- Some groupmates submit their work with low effort. This is hard to see until it is too late.
- At the end of the semester, team evaluation becomes a guessing game. Members guess how many points to give their groupmates, instead of using facts.

Team KPI is the solution I came up with. It records tasks, deadlines and evidence. It turns them into clear scores. The team sees the real effort during the term, and the final evaluation has a fair basis.

## Use it for your college team

Team KPI is made for student teams and college group projects. Use it to manage your team and to see how productive your team really is.

- **Track every task.** See who owns each task, when it is due, and its status.
- **Check evidence.** Keep a link for each task deliverable and record if it was verified.
- **Score performance fairly.** Score task completion, timeliness, quality, attendance, collaboration and communication.
- **See the whole picture.** The Dashboard shows team averages, the top performer, weak areas and the members who need follow-up.
- **Fix problems early.** Weekly or monthly periods show trends, so you can act before the deadline.
- **Share results with confidence.** Weights are clear, and missing data is never treated as zero.

Your team can use it for one course project, a capstone project, or a whole semester of group work.

## How it works (flowchart)

![Team KPI flowchart](Team_KPI_Flowchart.png)

Team KPI has five stages:

1. **Set up once.** Download `Team_KPI.xlsx`, upload it to Google Drive, open it with Google Sheets, and add the Apps Script files for the menu and panel.
2. **Enter team data.** Add members, roles, periods, tasks and evidence. Add meetings, attendance and peer scores from the Manager Panel.
3. **Calculate KPI.** Pick a period and run the KPI engine. It scores the six weighted dimensions, leaves missing data blank, and writes one row per member to `KPI_Results`.
4. **Read the Dashboard.** Choose a period and read the cards, the follow-up list, the missing data list and the charts.
5. **Act and repeat.** Fix weak areas, set follow-up actions, then calculate the next period. Repeat this loop each week or month.

## Use case diagram

![Team KPI use case diagram](Team_KPI_UseCase.png)

Team KPI has two users: **Project Manager** and **Member**.

- **Project Manager** sets up members, roles, departments, periods, tasks and evidence. The Project Manager also records meetings, attendance and peer scores, calculates KPI, reads the Dashboard, sets follow-up actions and validates the workbook.
- **Member** updates task status, adds evidence links, gives peer scores, and sees own score and follow-up.
- **Both users** can read the Dashboard.
- **Calculate KPI for a period** always includes the data rules: missing data stays blank and is never counted as zero.

## Files

| File | Purpose |
| --- | --- |
| `Team_KPI.xlsx` | Ready-made workbook with sample data, Dashboard, charts, formulas, dropdowns and hidden tables. Download this for the easy setup. |
| `Team_KPI_Flowchart.png` | One-page flowchart that shows how Team KPI works, from setup to follow-up. |
| `Team_KPI_UseCase.png` | Use case diagram that shows what the Project Manager and the Member can do in Team KPI. |
| `Code.gs` | Menu, manager panel backend, CRUD for all tables, auto IDs, audit log, task role check, workbook validation, friendly reference lists |
| `Panel.html` | Sidebar to search, add, edit and delete records with name dropdowns |
| `KPI.gs` | KPI calculation engine: six weighted dimensions, Insufficient Data rule, writes `KPI_Results` |
| `Workbook.gs` | Simplifies the workbook: merges lookup tabs, removes empty Reports tab, hides technical tabs |

## Install (easy way)

This is the fastest way to start. You only need a Google account.

1. Download `Team_KPI.xlsx` from this repository (open the file, then click the download button).
2. Go to Google Drive and upload the file.
3. Right-click the file and choose **Open with > Google Sheets**. To keep it as a normal Google Sheet, click **File > Save as Google Sheets**.
4. The workbook already works: it has sample data, the Dashboard, charts, formulas and dropdowns. Replace the sample rows with your own team.
5. To use the **Team KPI** menu, the manager panel and automatic KPI calculation, add the script:
   - Click **Extensions > Apps Script**.
   - Add each script file: `Code.gs`, `KPI.gs`, `Workbook.gs`.
   - Click **+ > HTML**, name it `Panel`, and paste `Panel.html`.
   - Save, reload the spreadsheet, and allow the script for your account on first use.

The hidden tabs and the `Dashboard_Data` helper tab are already set up in the workbook. Do not edit them by hand.

## Install (manual way)

Use this if you already have the live Team KPI spreadsheet, or if you want to build it by hand.

1. Open the Team KPI spreadsheet.
2. Click **Extensions > Apps Script**.
3. Add each file: `Code.gs`, `KPI.gs`, `Workbook.gs`.
4. Click **+ > HTML**, name it `Panel`, paste `Panel.html`.
5. Save, then reload the spreadsheet. The **Team KPI** menu appears.

Allow the script for your account on first use.

## Menu

| Item | Action |
| --- | --- |
| Open manager panel | Sidebar to search, add, edit and delete records in every table (Dashboard is read only) |
| Go to Dashboard | Opens the performance dashboard tab |
| Calculate KPI for a period | Asks for a Period_ID, calculates all active team members, writes `KPI_Results` |
| Calculate KPI for all periods | Runs the engine for every row in `Evaluation_Periods` |
| Simplify workbook layout | Merges Positions + Roles + Access_Roles into `Lookups`, removes empty `Reports`, hides technical tabs |
| Show all hidden tabs | Makes every tab visible again |
| Validate workbook | Checks duplicate IDs, broken references, and tasks that break the role rule |

## Dashboard (graphs, not rows)

The **Dashboard** tab shows the KPI results as cards, one follow-up list and charts. The row list and the old lowest-area banner are gone.

- **Select Period** dropdown at `Dashboard!C4`. Every tile, the follow-up list and every chart update for the chosen period.
- **KPI tiles (8 cards):** average score, top performer, open follow-ups, tasks completed, and the four status counts. Each card has a short hint line. **Open follow-ups** counts the members whose follow-up status is not Done. **Average score** also shows the change against the previous period (▲/▼ or no change). **Last updated** stamp at `Dashboard!F2` shows when the selected period was calculated.
- **Follow-up needed** block at rows 14 to 28. The heading shows how many members need a follow-up. The table lists each member with status Needs Improvement or Needs Attention in the selected period (up to 12 rows, rows 16 to 27), with member, score, status, action, owner and due date. Each row shows the follow-up status (Open / In progress / Done) and a due note (overdue by N days, due today, due in N days, or no due date). Edit action, owner, due date and status in the Manager Panel under **KPI Results (auto)**. They are stored in `KPI_Results` columns `O:T`.
- **Missing data** list at `Dashboard!H76:K87` shows members with Insufficient Data and the dimension or dimensions that are missing.
- **Member scores by area** heatmap at `Dashboard!B99:L113` shows all six dimension scores for every member, colour coded Green / Yellow / Orange.
- **Team score trend** line chart at `Dashboard!B76` plots the team average across periods.
- **Print:** use File > Print (or Export to PDF) in landscape. Page setup is not stored by the sheet tools.
- **Overall KPI Score by Member:** column chart sorted highest to lowest, with score labels on the bars.
- **KPI Status Breakdown:** pie chart of Performing Well, Needs Improvement, Needs Attention, Insufficient Data.
- **Team Average by KPI Dimension:** column chart for the six weighted areas, with score labels.
- **Task Status Overview:** column chart of task counts, with count labels.
- **Explore the data:** links to Organization, Member Roles, Tasks and Evidence at row 31, followed by a tip at row 32.
- **Margins and padding:** column A (24 px) is the left page margin. Columns D, G and J (16 px) are empty gap columns between the four card columns (B:C, E:F, H:I, K:L). Rows 3, 5, 9, 13, 29 and 33 are thin empty spacer rows between sections. Cards and table cells have inner padding. Do not type in the margin or gap columns; they keep the layout airy.

The chart source data lives on the hidden `Dashboard_Data` tab. It is filled by formulas, so new records and KPI calculations appear without editing charts. Helper columns `V:W` hold clean chart feeds, and `X:Z` hold the active Role, Position and Access lists used by data validation.

## Friendly names instead of IDs

IDs still link the tables, but they are hidden from the working view.

- **Organization:** shows Full Name, Position, Access, Status, Notes. Member, Position and Access IDs are hidden.
- **Member_Roles:** shows Member, Role, Status, Notes. Role-link IDs are hidden.
- **Tasks:** shows Task Title, Assigned Member, Role, Team, Description, dates, Priority, Weight, Status. Link IDs are hidden.
- **Evidence:** shows Task, Member, Verified By, Link, Submission Date, Status, Verification Date, Feedback. Link IDs are hidden.
- The name columns are formulas (for example `Position`, `Assigned Member`, `Verified By`). Do not type over them. The manager panel treats them as read only.
- **KPI_Results** is hidden. It stays as the raw automatic score table; use the Dashboard to read results.

## Data validation (dropdowns and rules)

Validation is applied to rows 2 to 1000, so new rows keep it.

- **Dashboard:** `C4` period dropdown from `Dashboard_Data!A3:A22`.
- **Tasks:** Team, Role (active roles only), Assigned Member, Priority and Task Status dropdowns; valid-date rules on Date Assigned, Deadline, Revised Deadline and Completion Date; weight must be above 0. Each rule has a short input hint.
- **Evidence:** Task, Member and Verified By dropdowns; Verification Status dropdown; link must be a valid URL; Submission Date and Verification Date must be valid dates.
- **Organization:** Position and Access dropdowns from active Lookups; Member Status dropdown.
- **Member_Roles:** Member dropdown; Role dropdown (active roles only); Status dropdown.
- **KPI_Results:** Follow-Up Owner dropdown from Organization; Follow-Up Due Date must be a valid date.
- Inactive lookups (for example `ROLE003`) do not appear in any dropdown.

## Manager Panel

- **How to use** box at the top gives the four setup steps: members and roles, tasks, evidence, then calculate KPI.
- Table list uses plain names such as **Members**, **Member Roles**, **Tasks**, **Evidence** and **Evaluation Periods**.
- Records show a friendly title (name or task title) with a short detail line, not just an ID.
- Reference fields use dropdowns: pick a member name, role name, team name, period name or task title. The panel saves the matching ID in the hidden column.
- Status, priority and similar fields use dropdowns too.
- Dates use date inputs; weights and scores use number inputs.
- Search box filters the current table.
- Add and edit write only editable cells. Formula columns are not overwritten.
- New rows get the next ID automatically and an Audit_Log entry.
- **KPI Results (auto)** rows show the member name, period, score and status. The score fields are read only. The **Follow-Up Action**, **Follow-Up Owner** and **Follow-Up Due Date** fields can be edited. Add is disabled for this table; calculate KPI to create rows.

## KPI engine rules

Weights come from `Settings` (SET001 to SET006, default 25 / 20 / 20 / 15 / 10 / 10):

| Dimension | Source | Score |
| --- | --- | --- |
| Task Completion | Tasks for the member in the period | completed weight / all task weight (Cancelled excluded) |
| Timeliness | Completed tasks with dates | on-time weight / dated completed weight. `Revised_Deadline` replaces `Deadline` when present |
| Quality | Evidence on those tasks | verified / (verified + rejected). Pending evidence is not counted |
| Attendance | Attendance rows for team meetings in the period | (Present + Excused) / (Present + Excused + Absent). Cancelled meetings are ignored |
| Collaboration | Peer_Evaluation where Criterion contains "collab" | Peer scores, scaled by max score (default 5, Setting SET020) |
| Communication | Peer_Evaluation where Criterion contains "communi" | same scale |

- Missing data stays blank. It is never counted as zero.
- `Overall_Score` is the weighted average of the dimensions that have data.
- If `Data_Completeness` is below `SET017` (default 0.6) or no dimension has data, the status is **Insufficient Data** and `Overall_Score` stays blank.
- Status thresholds: Green = Performing Well at `SET007` (85), Yellow = Needs Improvement at `SET008` (60), Orange below that. Gray = Insufficient Data.
- Each member is scored once per team per period, even with several roles.
- Recalculating updates the existing row for the same Team + Member + Period. The follow-up fields (`Follow_Up_Action`, `Follow_Up_Owner`, `Follow_Up_Due_Date`) are kept.

### Period setup

Add a row in `Evaluation_Periods`: Period_ID, Team_ID, Period_Name, Evaluation_Type (Weekly Monitoring / Monthly Evaluation / Final Evaluation), Start_Date, End_Date. Use `yyyy-mm-dd` dates. The Dashboard period dropdown reads this table.

## Sample data in the workbook

The live sheet has one complete sample month for team `T001` and period `PER001` (November 2026, Monthly Evaluation):

- 3 milestones, 3 deliverables, 7 task templates, 16 tasks, 7 progress updates.
- 16 evidence rows: 13 Verified, 1 Needs Revision, 3 Pending.
- 4 meetings (1 Cancelled), 33 attendance rows (Present, Excused, Absent).
- 22 peer scores (Collaboration and Communication, 1 to 5).
- 11 `KPI_Results` rows, one per member, calculated with the six weighted dimensions.

The sample shows the main rules:

- `TSK004` uses an approved extension (`Revised_Deadline`) and still counts as on time.
- Excused absences do not lower attendance; the cancelled meeting is ignored.
- `EV007` (Needs Revision) lowers quality for `M006`; Pending evidence is not counted.
- `M006`, `M007`, `M009`, `M010`, and `M011` hold several roles but are each scored once.
- Overall scores in the sample: 7 Performing Well, 4 Needs Improvement, average 89.20.
- The sample has 4 members in the Dashboard follow-up table (M006, M008, M010, M011), each with a sample action, owner and due date. The lowest area is Communication at 80.0.

## Work sheet layout

- **Visible (5):** Dashboard, Organization, Member_Roles, Tasks, Evidence.
- **Hidden (16):** KPI_Results, Projects, Teams, Progress, Settings, Team_Members, Role_Task_Library, Lookups, Milestones, Deliverables, Meetings, Attendance, Evaluation_Periods, Peer_Evaluation, Audit_Log and the helper tab Dashboard_Data.
- **Removed:** Reports (empty, generated on demand) and the three lookup tabs merged into Lookups.

Hidden tabs stay fully usable through the Manager Panel. Use **Show all hidden tabs** to reveal them, or right-click a tab and pick **Unhide sheet**.

## Version 2 (planned)

This project is at Version 1. Work on Version 2 is planned. Ideas for Version 2 include:

- More charts and clearer score explanations.
- Easier setup and onboarding for new teams.
- More reports that you can print and share.
- More checks and better error messages.

Have an idea or found a bug? Send feedback so it can be added to the Version 2 list.

## Note

The layout, validation and chart changes are already applied to the live **Team KPI** sheet. The files pass a Node syntax check. The KPI engine logic was tested locally with sample records. `Team_KPI.xlsx` was uploaded to Google Sheets and checked: all 21 tabs, the Dashboard values, the follow-up list and all 5 charts load correctly. The menu items were not yet executed inside the Google Sheets script editor.
