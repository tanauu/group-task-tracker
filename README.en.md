# Group Task Tracker (Excel template)

[日本語](README.md) | **English**

An Excel template for running a team's tasks in a daily 30-minute meeting. **Enter each task once in the Task Log**, and the meeting view, minutes, Gantt chart, workload, KPIs and monthly report update automatically.

No macros. Available in English and Japanese.

![Meeting view](docs/en/meeting.png)

> [!IMPORTANT]
> This repository is public and holds templates only. **Do not upload files that contain real tasks or people's names.** Keep those in your own company storage.

## Download

Open a file, then click the download arrow at the top right (Download raw file).

| Use | English | Japanese |
|---|---|---|
| For real use (blank) | [Group_Task_Tracker.xlsx](templates/Group_Task_Tracker.xlsx) | [グループ業務管理表.xlsx](templates/グループ業務管理表.xlsx) |
| To look around (14 sample tasks) | [Group_Task_Tracker_Sample.xlsx](templates/Group_Task_Tracker_Sample.xlsx) | [グループ業務管理表_サンプル入り.xlsx](templates/グループ業務管理表_サンプル入り.xlsx) |

## Getting started

1. Open the file in Excel. If a yellow bar appears, click **Enable Editing**
2. In **Settings**, enter your requesters, assignees, categories, KPI targets and company holidays. You are done when the top left shows "Settings check: no problems"
3. In the **Task Log**, click **+ New task** and enter your tasks
4. In the meeting, open **Meeting** and go through the list from the top
5. After the meeting, open **Minutes** and paste the result into an email or chat

The **How to Use** sheet in the file has the details. Team members only need its first section, "1. Start here".

## What to enter

Everything goes into the Task Log. Cell colors show what is needed.

| When | Enter |
|---|---|
| New task | Assignee, task, category, request date, original due date |
| Work started | Status = In Progress, next action and its due date |
| Due date changes | Adjusted due date and the cause. Leave the original date as it is |
| Work finished | Done date and first review (OK / Rework). The status becomes Completed automatically |
| Task cancelled | Status = Cancelled. Do not delete the row |

| Color | Meaning |
|---|---|
| Yellow | Required |
| Blue | Fill in when it applies |
| White | Optional |
| Orange | Missing entry. Fill in now |
| Gray | Calculated and locked |

## What you can see

Sheet tabs are colored by use: **blue = daily**, green = monthly review, orange = hours, gray = setup and help. Team members only need the blue ones.

| Question | Sheet |
|---|---|
| What needs attention today? | Meeting (sorted by due date, with alerts) |
| Need meeting minutes? | Minutes (email text and table, chat text, attendance) |
| Where do due dates pile up? | Gantt Chart (1 to 12 months) |
| Who can take more work? | By Member (load for the next 4 weeks) |
| Do we have enough hours? | Hours (budget, actual and year-end forecast; optional) |
| Are we taking on too much? Are estimates right? | Compare (forecast, estimate and actual) |
| What stops if someone is away? | Coverage (assignee x category) |
| Which category struggles? | By Category |
| Are we meeting targets? | Monthly KPI (OTD / FCA / FTR) |
| Is work piling up? | Trends |
| Why are we late? | Cause Analysis (Pareto chart) |
| Need a report? | Monthly Report (3 landscape A4 pages, for PDF) |

<details>
<summary>See Minutes, Gantt Chart, Cause Analysis and Hours</summary>

![Minutes](docs/en/minutes.png)

![Gantt Chart](docs/en/gantt.png)

![Cause Analysis](docs/en/causes.png)

![Hours](docs/en/hours.png)

![Compare](docs/en/compare.png)

</details>

## KPI definitions

| KPI | Meaning | Example: original due 10/23, adjusted 10/30, done 10/29 |
|---|---|---|
| OTD | Share finished by the adjusted due date (the original date if not adjusted) | Met |
| FCA | Share finished by the original due date | Missed |
| FTR | Share of finished tasks with "OK" at the first review | Depends on the review |

The done date is the day the requester approved the work. Cancelled tasks are not counted.

## Moving to a new version

1. Open the blank file of the new version
2. Copy columns B to U of the old Task Log and paste them into the same place, **values only**
   - **From v2.1.3 or earlier: copy B to T only.** Column U was a calculated column, so do not paste it (v2.0.0: B to S)
   - Links in column U (Related Documents) become plain text when you paste values. Press F2 then Enter to make a link again
   - From v1: paste columns B to P into the same place, and **Memo (column Q) into column S** (v2.0.0 added Cause 2 and Cause 3)
3. Do the same for the yellow cells in Settings, Timesheet and Budget, **except the As-of date**

See [CHANGELOG.md](CHANGELOG.md) (in Japanese) for changes. Do not use v1.0.0 to v1.3.0: alert colors do not show in Excel.

## Good to know

- Limits: 1,000 tasks, 20 categories, 15 causes (up to 3 per task), and 50 open tasks in the Gantt Chart
- Column U of the Task Log, Related Documents, holds an optional URL of a file or folder in SharePoint, Teams, etc. Press F2, paste, then press Enter to make it a link
- Sheets are protected to keep the formulas safe. There is no password (Review > Unprotect Sheet)
- When several people have the file open, changing a filter such as the assignee changes it for everyone
- Attendance and notes in Minutes stay until you change them. The task list changes every day, so send the minutes the same day
- Use Excel. Some charts may not show in other apps such as Google Sheets
- The pictures here are examples. The look varies slightly between Excel versions

## Adding tasks from email (optional)

You can flag an email in Outlook and have Power Automate add it to an inbox list in Microsoft Lists. See the [setup guide](docs/outlook-power-automate.md) (in Japanese). It has not been tested in a real environment yet.

## Changing the template

Do not edit the Excel files directly. Rebuild them from the script.

```
pip install -r requirements.txt
python build.py            # writes to dist/
python tests/regression.py # tests dist/ (78 checks, needs LibreOffice)
python build.py --release  # updates templates/
```

| File | Purpose |
|---|---|
| `src/tracker_ja.py` | Builds the workbook. Make feature changes here |
| `src/translations_en.json` | English text. Add an entry for any new Japanese text |
| `src/translate.py` | Turns the Japanese script into the English one |
| `tests/regression.py` | Regression test with made-up data |

After a release build, open each file in Excel once and save it, so that the calculated values are stored. The checklist for Excel is in [docs/regression-test.md](docs/regression-test.md) (in Japanese).
