# ZBATCH_JOB_STATUS_UPLOAD

SAP ABAP cutover tool to **suspend and release background jobs** in bulk, either from an Excel list or for all jobs at once. Every change is logged in table `ZBTCTRNS_LOG`, and a test-run mode lets you preview results without changing anything.

## Features

- Selective suspend/release driven by an Excel (`.xlsx`) upload.
- Release only the jobs this program suspended (exact job names, no log needed).
- Suspend all released jobs, or release all suspended jobs, using SAP standard programs.
- Test run (`P_TEST = 'X'`, default): changes nothing and writes no log.
- ALV-style result list with status icon, old/new status, requested action, result and message.
- Excel template download from the selection screen.

## Mind map

```mermaid
mindmap
  root((ZBATCH_JOB_STATUS_UPLOAD))
    Modes
      1 Excel list
        SUSPEND exact name or pattern
        RELEASE exact names only
        BP_JOB_SELECT
        BP_JOB_MODIFY
      2 Release by name
        Scheduled or suspended Z jobs
        Select-option S_RJOB
      3 Suspend all
        SUBMIT BTCTRNS1
      4 Release all
        SUBMIT BTCTRNS2
    Inputs
      P_FILE xlsx path
      S_RJOB release jobs
      S_EXCL excluded jobs
      P_USER job owner
      P_TEST test run
    Release rules
      Future start kept
      Periodic past start moved forward by whole periods
      Other past or missing start skipped
        Manual decision required
    Safety
      Test run default on
      Log in ZBTCTRNS_LOG
      Row validation and rejects
      Auth object ZBTCTRNS
        Activity 05 suspend
        Activity 43 release
    Output
      Result list
      Success
      Skipped
      Error
```

## Modes (selection screen)

| Radio button | Action | Mechanism |
|---|---|---|
| `RB_XLS` (default) | Suspend/release per Excel row | `BP_JOB_SELECT` + `BP_JOB_MODIFY` |
| `RB_XLSUS` | Excel list: SUSPEND rows (exact name or `*` pattern) and RELEASE rows (exact names) | `BP_JOB_SELECT` + `BP_JOB_MODIFY` |
| `RB_RSEL` | Release jobs by exact name (scheduled or suspended Z jobs) | `BP_JOB_MODIFY` |
| `RB_SALL` | Suspend all released jobs | `SUBMIT BTCTRNS1` |
| `RB_RALL` | Release all suspended jobs | `SUBMIT BTCTRNS2` |

> Note: the source header contains two slightly different descriptions of options 1 and 2 (an older and a newer wording). The table above reflects the selection-screen radio buttons; adjust to match your final code.

## Selection screen parameters

| Parameter | Type | Purpose |
|---|---|---|
| `P_FILE` | Char 255 | Local path of the `.xlsx` file (F4 help available) |
| `PB_TMPL` | Pushbutton | Download Excel template |
| `S_RJOB` | Select-option (job name) | Jobs to release by name |
| `S_EXCL` | Select-option (job name) | Jobs excluded from the bulk action |
| `P_USER` | `BTCSDLNM` | Filter by job scheduler/owner |
| `P_TEST` | Checkbox, default `X` | Simulate only: no changes, no log |

## Excel file format

Sheet 1, header in row 1 (skipped). Column A = job name, column B = action. Values are upper-cased and trimmed automatically.

| JOBNAME | ACTION |
|---|---|
| ZEXAMPLE_JOB_01 | SUSPEND |
| ZEXAMPLE_JOB_02 | RELEASE |
| ZEXAMPLE_JOB_03 | EXCLUDE |

Validation rules (rows failing these are rejected and reported):

- Job name must not be empty and must be 32 characters or fewer.
- Patterns (`*`, `+`) are not allowed in this validation path; use the exact name.
- Action must be `SUSPEND`, `RELEASE` or `EXCLUDE`.
- Duplicate job names: all rows for that job are rejected.

## Release start-condition logic

| Situation | Behaviour |
|---|---|
| Start time in the future | Kept as is |
| Periodic job with start in the past | Moved forward by whole periods |
| Other past or missing start | Skipped, flagged for manual decision |

## Example walkthrough

**Scenario:** freeze custom batch jobs before an S/4HANA cutover, then restore them afterwards.

1. Run `ZBATCH_JOB_STATUS_UPLOAD` (SE38 / SA38).
2. Choose the Excel option, click the template button, and fill the file:

   | JOBNAME | ACTION |
   |---|---|
   | ZFI_DAILY_POSTING | SUSPEND |
   | ZMM_STOCK_SYNC | SUSPEND |

3. Enter the file path via F4, keep **Test run** checked, and execute. Review the result list.
4. Untick **Test run** and execute again. Jobs move from Released (`S`) to Suspended (`Z`), and each change is written to `ZBTCTRNS_LOG`.
5. After cutover, choose *Release jobs this program suspended* (or add `RELEASE` rows to the Excel) and run test first, then live.

Example result list:

| Icon | Job | Old | New | Requested | Result | Message |
|---|---|---|---|---|---|---|
| green | ZFI_DAILY_POSTING | S | Z | SUSPEND | Success | |
| green | ZMM_STOCK_SYNC | S | Z | SUSPEND | Success | |
| yellow | ZSD_OLD_JOB | P | P | RELEASE | Skipped | start time in the past or missing, manual decision required |

## Job status codes used

| Code | Meaning |
|---|---|
| `P` | Scheduled |
| `S` | Released |
| `Z` | Suspended |
| `Y` | Ready |
| `R` | Active |

## Installation

1. Create report `ZBATCH_JOB_STATUS_UPLOAD` in SE38 and paste the source.
2. Create log table `ZBTCTRNS_LOG`.
3. Maintain text elements (`text-b01` to `text-b04`, messages `m01`, `m02`).
4. Optionally create authorization object `ZBTCTRNS` (activities 05 and 43; check not active yet in the current code).

## Requirements

- SAP ECC or S/4HANA with SAP GUI (file dialog and upload use `CL_GUI_FRONTEND_SERVICES`).
- `.xlsx` parsing via `CL_FDT_XL_SPREADSHEET`.
- Authorization to run `BP_JOB_MODIFY`, `BTCTRNS1` and `BTCTRNS2`.

## Disclaimer

Always run with **Test run** first in a non-production system. Suspending jobs in production affects business processes.