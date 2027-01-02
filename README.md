# ATP2intervals.icu

These scripts transfer data from an Annual Training Plan (ATP) in Excel to intervals.icu. They distribute weekly training loads across different activity types and synchronize those targets and notes with intervals.icu.

The scripts are separated so the plan can be synchronized in stages:

1. weekly activity targets,
2. weekly ATP summary notes,
3. period notes,
4. load comparisons,
5. training-load feedback,
6. race exports.

The synchronization scripts use stable event UIDs, bulk API requests, change detection, and API retry/backoff handling. Existing events are updated only when their managed fields change, and obsolete events may be removed.

## What's included

**Scripts**

- **ATP_common_config.py** — Shared configuration, workbook paths, athlete credentials, note settings, and API URLs.
- **1_ATP_LOAD.py** — Synchronizes weekly TSS, time, and distance targets with intervals.icu.
  
From:

<img width="1056" height="214" alt="image" src="https://github.com/user-attachments/assets/84a011e8-ed53-4f35-a8c9-fedef38f91da" />

To:

<img width="251" height="234" alt="image" src="https://github.com/user-attachments/assets/41e1b88a-821a-44f9-8e4b-e1ad8536bae0" />

  The script asks whether past targets should be overwritten. It fetches existing targets for the ATP period, creates or updates changed events in one bulk request, and deletes obsolete ATP targets.

- **2_ATP_NOTES.py** — Creates or updates one weekly ATP summary note and bulk-synchronizes notes by `ATP-NOTE-<year>-<week>` UID. It includes period context, test instructions, focus areas, race information, and the planned TSS for the week.
- **3_ATP_PERIOD_NOTE.py** — Creates or updates notes covering each complete ATP period (Base, Build, Peak, Race, Transition, Rest, and other period names) for easier interpretation of the fitness chart.
In the calendar:

<img width="466" height="203" alt="image" src="https://github.com/user-attachments/assets/d7bd0689-f2ba-4215-ae5c-3c3bb459034f" />

In the Fitness Chart:

<img width="305" height="192" alt="image" src="https://github.com/user-attachments/assets/af0fbb1d-68c8-4063-a279-eb58fd992364" />

  It supports `--include-past`, `--exclude-past`, and `--dry-run`. Past periods are handled with a confirmation prompt unless one of the past-period flags is supplied.

- **4_LOAD_CHECK.py** — Retrieves workouts, race workouts, and target events from intervals.icu, aggregates them by week, and writes actual, target, and difference loads to the `WTL` and `WLC` workbook sheets.
- **5_ATP_WEEKLY_LOAD_FEEDBACK_NOTES.py** — Compares the previous week of training loads with the ATP target and bulk-synchronizes weekly feedback notes. The first week of the ATP receives a short no-feedback note.

<img width="468" height="204" alt="image" src="https://github.com/user-attachments/assets/3bcc4ecc-b93d-49a8-9b96-8ac985b79358" />
  
- **6_RACES.py** — Exports RACE_A, RACE_B, and RACE_C events for the ATP year to an in-place `Races` worksheet in the workbook.
- **NOTE_REMOVER.py** — Deletes NOTE events containing a keyword for a specific year. Supports both interactive prompts and `--year`, `--rip_word`, and `--verbose` command-line arguments.

## Features

- Read Excel sheets containing weekly load, time, and distance targets for activities such as Bike, Run, and Swim.
- Create, update, or remove weekly target events and weekly/period/feedback NOTE events.
- Synchronize multiple events in bulk with stable UIDs so rerunning a script avoids unnecessary updates.
- Skip fields that have not changed and remove obsolete managed events.
- Retry recoverable API failures (429, 500, 502, 503, and 504) with backoff; honor `Retry-After` where available.
- Convert Bike and Run distances according to the `DISTANCE_SYSTEM` workbook setting (`metric` or `imperial`); keep Swim and Open Water Swim distances in meters.
- Add test instructions and training-focus comments from the workbook columns.
- Add race-category descriptions, upcoming-race context, period descriptions, and personalized athlete notes.
- Export race categories and load comparisons back to the Excel workbook.

## Usage

1. Install Python and the required packages:

   ```bash
   pip install pandas requests openpyxl xlwings
   ```

   `xlwings` requires Microsoft Excel and is therefore intended for Windows. `logging`, `os`, `random`, `time`, and `argparse` are provided by Python.

2. Copy `ATP2intervals_TLA_YYYY.xlsm` to `C:\TEMP\TLA\ATP2intervals_TLA_YYYY.xlsm`, replacing `TLA` and `YYYY` with the athlete acronym and ATP year (for example, `C:\TEMP\RAA\ATP2intervals_RAA_2026.xlsm`).
3. Update `ATP_common_config.py` with the athlete and workbook configuration. The workbook path is currently built from `athlete_TLA` and `ATP_year`.
4. In the workbook tab `User_Data`, provide `ATHLETE_ID`, `API_KEY`, `USERNAME`, `DISTANCE_SYSTEM`, and the note color settings. The script reads these values directly from the workbook.
5. Fill in the `ATP_Data` and `ATP_Conditions` sheets, including the ATP start/end dates, weekly targets, period names, focus columns, tests, and races.
6. Run the scripts in this order:

   ```bash
   python 1_ATP_LOAD.py
   python 2_ATP_NOTES.py
   python 3_ATP_PERIOD_NOTE.py
   python 4_LOAD_CHECK.py
   python 5_ATP_WEEKLY_LOAD_FEEDBACK_NOTES.py
   python 6_RACES.py
   ```

7. Review the generated period notes with a dry run before changing existing notes:

   ```bash
   python 3_ATP_PERIOD_NOTE.py --dry-run --exclude-past
   ```

   Use `--include-past` or `--exclude-past` to control past-period handling without an interactive prompt.

8. To remove generated notes by keyword:

   ```bash
   python NOTE_REMOVER.py --year 2026 --rip_word "Weekly feedback" --verbose
   ```

## To Do

1. Store coach-specific parameters and athlete lists in a separate configuration.
2. Centralize variables currently spread across scripts and workbook sheets so all configuration is in a single location.
