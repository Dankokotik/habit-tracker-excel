<div align="center">

# Excel Habit Tracker

A full-year habit tracker with charts, streaks and a week planner. Dark theme, no macros.

![Excel](https://img.shields.io/badge/Excel-Microsoft_365-76E02E?style=flat-square&labelColor=12404F)
![Habits](https://img.shields.io/badge/habits-up_to_50-76E02E?style=flat-square&labelColor=12404F)
![Macros](https://img.shields.io/badge/macros-none-76E02E?style=flat-square&labelColor=12404F)

<img src="docs/dashboard.png" alt="Dashboard with a year map, monthly progress and a habit table" width="900">

</div>

## Download

| File | Use it with |
|---|---|
| [**habit-tracker.xlsx**](habit-tracker.xlsx) | Microsoft 365, with real checkboxes you click |
| [**habit-tracker-old-excel.xlsx**](habit-tracker-old-excel.xlsx) | Older Excel versions, where you pick ✓ from a list |

Open a file on GitHub and press **Download raw file**. If the first file shows `TRUE/FALSE` or `###` instead of checkboxes, use the second one.

## Getting started

1. On the **Start** sheet, enter your habits and how many days a week you want to do them.
2. Check off what you did each day on the current month's sheet. You can log sleep and mood there too.
3. Everything else is calculated for you.

## What's inside

### Month

A daily grid with sleep, mood, and the goal, streak and best streak of each habit.

<img src="docs/month.png" alt="Month sheet with checked habits" width="900">

### Charts

Daily progress, sleep and mood for any month you pick from the list.

<img src="docs/charts.png" alt="Charts for the selected month" width="900">

### Week

Tasks for each day. Finished tasks are crossed out and the ring fills up.

<img src="docs/week.png" alt="Week planner with progress rings" width="900">

The screenshots use made-up data. In the files, all 12 months are empty. The **Example** sheet shows a filled month and does not affect your statistics.

## How it is calculated

| Metric | Rule |
|---|---|
| Monthly goal | days per week ÷ 7 × days in the month |
| Progress | done ÷ goal, capped at 100% per habit |
| Pace | the same, measured against the days that have passed |
| Streak | days in a row, carried across months |
| Strong day | at least 80% of habits done |
| XP | 10 per check + 50 per strong day, a new level every 500 |

Streaks count consecutive days, so a rest day breaks one even if the habit is not planned daily.

## Build it yourself

[`build.py`](build.py) generates both files. Edit it to change the colours, the starting habits or how many habits fit.

```bash
pip install -r requirements.txt
python build.py
```

The year doesn't need the script: change it on the **Start** sheet.
