# Smartsheet Export

## Setup

Follow the [Smartsheet Export Setup Guide (Windows 11)](https://republicservices.sharepoint.com/:w:/r/teams/IT-PMO/_layouts/15/Doc.aspx?sourcedoc=%7BC054A661-FFE3-46CB-8469-4CDAD332ADF5%7D&file=Smartsheet_Export_Setup_Guide_Windows11.docx&action=default&mobileredirect=true).

## Multiple projects

Each asset ID must identify a project **workspace**, not a sheet. A single ID
remains supported. The same token must have access to each workspace, its folders,
and its Project Schedule sheet. Existing operating-system environment
variables take priority over `.env`.

No project name or expected-name setting is required: the workspace API `name`
supplies the project title.

For each workspace, the exporter finds **Project Schedule** directly in the
workspace or in its nested folders. Matching is case-insensitive and ignores
surrounding spaces. Exactly one distinct matching sheet is required. A missing,
duplicate, or inaccessible schedule/folder fails that project rather than
selecting the first match or treating incomplete discovery as successful. The
error message names the sheets that were found.

IDs are comma-separated positive numbers. Spaces around IDs are ignored;
repeated IDs are skipped with a notice, preserving the first occurrence's order.
Blank entries (including a trailing comma) and nonnumeric IDs reject the
configuration before any API requests.

The exporter discovers, downloads, and validates all projects sequentially before
generating files. Every project has its own records, summaries, workbook, and Word
document; projects are not merged. All filenames use the local date at batch start.

### Failures and filename collisions

If different workspaces would write the same filenames, the **entire batch is
cancelled before any project exports are written**, leaving existing exports
unchanged. Checks include Windows case-insensitive names and names that become
identical after filename sanitization. Give the workspaces distinct names
and rerun.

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
collision-affected projects also count as failed. Exit code **0** means every unique
workspace succeeded; **1** means configuration, collision, or expected export errors.
Successful runs do not create an error report (older reports remain on disk).

## Export names

The project name (`sheet_name`) comes from the configured workspace's API **name**.
Row 1's Task Name and the sheet title are not used for project naming. Schedule
row processing, calculations, workbook tabs, and Word sections are unchanged.

Files are saved in the `output` folder beside the script or executable:

- `{sheet_name}_project_data_YYMMDD.xlsx`
- `{sheet_name}_project_summary_YYMMDD.docx`

Characters Windows forbids in filenames are replaced with underscores, and trailing
spaces and periods are removed from the filename prefix. The project title inside
the exports is unchanged. `YYMMDD` is the local export date: a second export on the same
day replaces the first, and exports from earlier dates remain available.

## Windows and Mac apps

PyInstaller only builds for the system it runs on, so GitHub builds the apps: one for Windows, one for Macs with
an Apple chip and one for Intel Macs. Pushing a version tag such as `v1.1` starts the build
(`.github/workflows/build-apps.yml`) and puts three zips in a draft release. Nobody sees them until the draft is
published.

To build only for the computer you are on:

```bash
python build_app.py --install
```

The zip is written to `dist`. It holds the app, everything in `launchers/windows` or `launchers/mac`, and the
example settings file. In the zip, `settings` opens the settings file and `run-export` starts the export.

The setup guide links to `ss_export.exe` in this repository. As long as it does, replace that file with the one
from the Windows zip after each release.

## Tests

With the packages from `requirements.txt` installed, run:

```bash
python -m unittest discover -s tests
```

They use made-up data and never contact Smartsheet. GitHub also runs them on Windows and on both kinds of Mac
before it builds the apps.
