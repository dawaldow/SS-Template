# Smartsheet Export

## Setup

Follow the [Smartsheet Export Setup Guide (Windows 11)](https://republicservices.sharepoint.com/:w:/r/teams/IT-PMO/_layouts/15/Doc.aspx?sourcedoc=%7BC054A661-FFE3-46CB-8469-4CDAD332ADF5%7D&file=Smartsheet_Export_Setup_Guide_Windows11.docx&action=default&mobileredirect=true).

## Multiple projects

Each asset ID must identify a project **workspace**, not a sheet. A single ID
remains supported. The same token must have access to each workspace, its folders,
and the sheet to export. Existing operating-system environment
variables take priority over `.env`.

No project name or expected-name setting is required: the workspace API `name`
supplies the project title.

For each workspace, the exporter finds **Project Schedule** directly in the
workspace or in its nested folders. Matching is case-insensitive and ignores
surrounding spaces. If exactly one sheet has that name, it is exported without
asking. An inaccessible sheet or folder fails that project rather than treating
incomplete discovery as successful.

### Choosing another sheet

If no sheet is named Project Schedule, or more than one is, the exporter lists the
sheets and asks which one to export. Sheets with different names can be exported
together (`1, 3`). Afterwards it prints the line for `.env` that answers the
question in future runs, for example:

```
SMARTSHEET_SHEET_ID=1111111111111111
```

It never chooses a sheet by itself. If nobody can answer, as in a scheduled run,
the project fails and the error message lists the sheets with their IDs.

Columns are read by their exact names, so another sheet needs the column names of a
Project Schedule. A sheet without a **Task Name** column fails, because there would
be nothing to export. If a column that the summary counts depend on is missing, the
console, the Word document, and the workbook's Summary tab name it.

### Asset ID and sheet ID

| Filled in | What is exported |
|---|---|
| Only `SMARTSHEET_ASSET_ID` | Each project's Project Schedule, or the sheet you pick |
| Only `SMARTSHEET_SHEET_ID` | Exactly those sheets, whatever their names |
| Both | `SMARTSHEET_ASSET_ID` comes first: the same as with only that one. `SMARTSHEET_SHEET_ID` just answers the question, for sheets in those projects |

An empty setting and the untouched text from `.env.example` count as not filled in.

In both settings, IDs are comma-separated positive numbers. Spaces around IDs are
ignored; repeated IDs are skipped with a notice, preserving the first occurrence's
order. Blank entries (including a trailing comma) and nonnumeric IDs reject the
configuration before any API requests. If only `SMARTSHEET_SHEET_ID` has such a
mistake while `SMARTSHEET_ASSET_ID` is filled in, the sheet IDs are left out with a
notice.

The exporter discovers, downloads, and validates all projects sequentially before
generating files. Every project has its own records, summaries, workbook, and Word
document; projects are not merged. All filenames use the local date at batch start.

### Failures and filename collisions

If different workspaces or sheets would write the same filenames, the **entire batch
is cancelled before any project exports are written**, leaving existing exports
unchanged. Checks include Windows case-insensitive names and names that become
identical after filename sanitization. Give them distinct names and rerun.

Other project-specific discovery, download, validation, or export failures are
reported while remaining valid projects continue. A project is successful only if both files were
written. A file-writing failure may leave partial or preexisting output; do not
use that pair as a successful current snapshot.

Unsuccessful runs write `output/export_errors_YYYYMMDD_HHMMSS.csv` with columns
`sheet_id`, `project_name`, `stage`, `error_message`, and `asset_id`. `asset_id`
identifies the configured workspace; `sheet_id` identifies the discovered schedule
when available. Same-second reports get
a numeric suffix rather than overwrite each other. The report contains no API
token. Text that could be interpreted as an Excel formula is prefixed with an
apostrophe. If the output folder is unwritable, the report-writing error is shown
in the console instead.

The console prints progress and attempted/succeeded/failed/cancelled counts.
Cancelled counts identify prepared projects not exported on a batch cancellation;
collision-affected projects also count as failed. Each exported sheet counts
separately. Exit code **0** means every one of them succeeded; **1** means
configuration, collision, or expected export errors, or a project that was skipped.
Successful runs do not create an error report (older reports remain on disk).

## Export names

The project name (`sheet_name`) comes from the workspace's API **name**. Row 1's
Task Name is not used for project naming. A sheet that isn't named Project Schedule
adds its own name (`Project - Sheet`), so that sheets from one project don't replace
each other's files. With only `SMARTSHEET_SHEET_ID`, the name comes from the
workspace the sheet is in; a sheet outside a workspace uses only its own name.

Files are saved in the `output` folder beside the script or executable:

- `{sheet_name}_project_data_YYMMDD.xlsx`
- `{sheet_name}_project_summary_YYMMDD.docx`

Characters Windows forbids in filenames are replaced with underscores, and trailing
spaces and periods are removed from the filename prefix. The project title inside
the exports is unchanged. `YYMMDD` is the local export date: a second export on the same
day replaces the first, and exports from earlier dates remain available.

## The Windows app

Releases are for Windows only. Pushing a version tag such as `v1.1` has GitHub build the app
(`.github/workflows/build-apps.yml`) and put `ss_export-windows.zip` in a draft release. Nobody sees it until the
draft is published.

To build on your own computer:

```bash
python build_app.py --install
```

The zip is written to `dist`. It holds the app, everything in `launchers/windows` or `launchers/mac`, and the
example settings file. In the zip, `settings` opens the settings file and `run-export` starts the export.

On a Mac, this makes an app for that Mac only. It isn't in the releases, because macOS blocks downloaded apps that
aren't signed and notarized by Apple.

The setup guide links to `ss_export.exe` in this repository. As long as it does, replace that file with the one
from the Windows zip after each release.

## Tests

With the packages from `requirements.txt` installed, run:

```bash
python -m unittest discover -s tests
```

They use made-up data and never contact Smartsheet. GitHub also runs them on Windows before it builds the app.
