import csv
import os
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import requests
import urllib3
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from dotenv import dotenv_values, load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ==========================================================
# CONFIGURATION
# ==========================================================

# Determine the application folder first.
if getattr(sys, "frozen", False):
    # Running from a PyInstaller executable.
    SCRIPT_FOLDER = Path(sys.executable).resolve().parent
else:
    # Running from a Python script.
    SCRIPT_FOLDER = Path(__file__).resolve().parent

# Always look for .env beside the script or executable.
ENV_FILE = SCRIPT_FOLDER / ".env"

def get_configuration_source(
    variable_name: str,
    existing_environment: dict,
    env_file_values: dict,
) -> str:
    """
    Identify the source of the effective configuration value.

    Existing operating-system environment variables take priority
    because load_dotenv() is called with override=False.
    """
    existing_value = existing_environment.get(variable_name)
    dotenv_value = env_file_values.get(variable_name)

    if existing_value:
        if dotenv_value:
            return "Environment variable (takes priority over .env)"
        return "Environment variable"

    if dotenv_value:
        return f".env file: {ENV_FILE}"

    return "Not found"


OUTPUT_FOLDER = SCRIPT_FOLDER / "output"

# Set this to None to include every row in Word summary sections.
# The complete inventories always include every record.
SUMMARY_SECTION_LIMIT: Optional[int] = 50  # noqa: UP045

# Workbook table names cannot contain spaces.
EXCEL_TABLE_STYLE = "TableStyleMedium2"

# The summary counts are only right if the sheet has columns with exactly these names.
COUNTED_COLUMNS = (
    "End Date",
    "% Complete",
    "% Expected",
    "At Risk",
    "Assigned To",
    "Is Parent Row",
    "Is Phase Row",
)


# ==========================================================
# GENERAL HELPERS
# ==========================================================


def clean_value(value: Any) -> str:
    """
    Convert None and other values to safe display strings.
    """
    if value is None:
        return ""

    if isinstance(value, bool):
        return "Yes" if value else "No"

    return str(value).strip()


def get_cell_value(cell: dict) -> Any:
    """
    Prefer displayValue when it exists. Otherwise use value.
    """
    if cell.get("displayValue") is not None:
        return cell.get("displayValue")

    return cell.get("value")


def build_row_dict(row: dict, column_map: dict) -> dict:
    """
    Convert a Smartsheet row's cells into:
        {"Column Title": value}
    """
    row_data = {}

    for cell in row.get("cells", []):
        column_name = column_map.get(cell.get("columnId"))

        if not column_name:
            continue

        row_data[column_name] = get_cell_value(cell)

    return row_data


def parse_date(value: Any) -> Optional[date]:  # noqa: UP045
    """
    Parse common Smartsheet date formats.
    """
    if value in (None, ""):
        return None

    value_text = str(value).strip()

    formats = [
        "%Y-%m-%d",
        "%m/%d/%Y",
        "%m/%d/%y",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M:%SZ",
        "%Y-%m-%dT%H:%M:%S.%fZ",
    ]

    for date_format in formats:
        try:
            return datetime.strptime(value_text, date_format).date()  # noqa: DTZ007
        except ValueError:
            continue

    # Handle ISO strings containing timezone information.
    try:
        normalized = value_text.replace("Z", "+00:00")
        return datetime.fromisoformat(normalized).date()
    except ValueError:
        return None


def safe_float(value: Any) -> float:
    """
    Convert a numeric or percentage value to a float.
    """
    if value in (None, ""):
        return 0.0

    try:
        cleaned = str(value).replace("%", "").replace(",", "").strip()
        return float(cleaned)
    except (TypeError, ValueError):
        return 0.0


def bool_value(value: Any) -> bool:
    """
    Convert common truthy values to a Boolean.
    """
    if value is None:
        return False

    normalized = str(value).strip().lower()

    return normalized in {
        "yes",
        "y",
        "true",
        "1",
        "red",
        "high",
        "at risk",
    }


def normalize_percentage(value: float) -> float:
    """
    Smartsheet may return percentages as either:
        0.50
    or:
        50

    Convert values between 0 and 1 to 0 through 100.
    """
    if 0 < value <= 1:
        return value * 100

    return value


def display_number(value: Any) -> str:
    """
    Display whole-number floats without a trailing .0.
    """
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value)


def calculate_risk_reason(
    overdue: bool,
    at_risk: bool,
    schedule_variance: float,
    assigned_to: Any,
) -> str:
    """
    Explain why the calculated risk score was assigned.
    """
    reasons = []

    if overdue:
        reasons.append("Overdue")

    if at_risk:
        reasons.append("Marked at risk")

    if schedule_variance < -20:
        reasons.append(
            f"Behind expected completion by "
            f"{abs(schedule_variance):g} percentage points"
        )

    if not assigned_to:
        reasons.append("No owner assigned")

    if not reasons:
        return "No calculated risk indicators"

    return "; ".join(reasons)


def limit_items(items: list[dict]) -> list[dict]:
    """
    Limit only the highlight sections.

    Complete inventories are never limited.
    """
    if SUMMARY_SECTION_LIMIT is None:
        return items

    return items[:SUMMARY_SECTION_LIMIT]


# ==========================================================
# BATCH COORDINATION
# ==========================================================

@dataclass
class PreparedSheet:
    sheet_id: str
    data: dict
    name: str
    docx_path: Path
    xlsx_path: Path
    asset_id: str = ""


@dataclass
class ExportFailure:
    sheet_id: str
    project_name: str
    stage: str
    message: str
    asset_id: str = ""


def is_filled_in(value: str) -> bool:
    """
    An empty setting and the untouched text from .env.example both count as not filled in.
    """
    return bool(value.strip()) and not value.strip().upper().startswith("SMARTSHEET ")


def parse_ids(variable_name: str, value: str) -> list[str]:
    ids = []
    seen = set()
    for position, entry in enumerate(value.split(","), start=1):
        entry = entry.strip()
        if not entry or not entry.isascii() or not entry.isdecimal():
            raise ValueError(f"{variable_name} entry {position} must be a non-empty numeric ID.")
        item_id = entry.lstrip("0")
        if not item_id:
            raise ValueError(f"{variable_name} entry {position} must be positive.")
        if item_id in seen:
            print(f"Skipping repeated ID in {variable_name}: {item_id}")
            continue
        seen.add(item_id)
        ids.append(item_id)
    return ids


def read_ids(asset_value: str, sheet_value: str) -> tuple[list[str], list[str]]:
    """
    Read SMARTSHEET_ASSET_ID and SMARTSHEET_SHEET_ID. One of them is enough.

    With both, the asset IDs come first: they decide which projects are exported. The sheet IDs
    only settle which sheet to use in a project without exactly one Project Schedule, so a
    mistake in them doesn't stop the export.
    """
    if not is_filled_in(asset_value):
        if not is_filled_in(sheet_value):
            raise ValueError("Neither SMARTSHEET_ASSET_ID nor SMARTSHEET_SHEET_ID is configured.")
        return [], parse_ids("SMARTSHEET_SHEET_ID", sheet_value)

    asset_ids = parse_ids("SMARTSHEET_ASSET_ID", asset_value)
    if not is_filled_in(sheet_value):
        return asset_ids, []
    try:
        return asset_ids, parse_ids("SMARTSHEET_SHEET_ID", sheet_value)
    except ValueError as error:
        print(f"SMARTSHEET_SHEET_ID is not used: {error}")
        return asset_ids, []


def download_sheet(sheet_id: str, token: str) -> dict:
    url = f"https://api.smartsheet.com/2.0/sheets/{sheet_id}?include=rowPermalink"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    response = requests.get(url, headers=headers, timeout=120, verify=False)
    response.raise_for_status()
    data = response.json()
    if not isinstance(data, dict):
        raise ValueError("Smartsheet response must be a sheet object.")
    return data


def is_schedule(title: str) -> bool:
    return title.casefold() == "project schedule"


def shorten(items: list[str], separator: str, limit: int = 15) -> str:
    """
    Join the first items and say how many more there are.
    """
    more = f"{separator}and {len(items) - limit} more" if len(items) > limit else ""
    return separator.join(items[:limit]) + more


def find_sheets(asset_id: str, token: str) -> tuple[str, dict[str, str], dict[str, str]]:
    """
    Return the project's name, all its sheets, and those of them named Project Schedule.

    Both groups of sheets are {ID: name with its folders}.
    """
    def download_object(endpoint: str, params: Optional[dict] = None) -> dict:  # noqa: UP045
        response = requests.get(
            f"https://api.smartsheet.com/2.0/{endpoint}",
            headers={"Authorization": f"Bearer {token}", "Accept": "application/json"},
            params=params,
            timeout=120,
            verify=False,
        )
        response.raise_for_status()
        result = response.json()
        if not isinstance(result, dict):
            raise ValueError("Smartsheet response must be a workspace or folder object.")
        return result

    def list_children(container: str, kind: str) -> list[dict]:
        """
        List the "sheets" or "folders" directly inside a workspace or folder.

        Smartsheet returns them in pages. Each page except the last has a
        "lastKey", which asks for the next one.
        """
        children: list[dict] = []
        params = {"childrenResourceTypes": kind}
        while True:
            page = download_object(f"{container}/children", params)
            entries = page.get("data")
            if not isinstance(entries, list):
                raise ValueError(f"Smartsheet {kind} must be a list.")
            for entry in entries:
                if not isinstance(entry, dict) or not isinstance(entry.get("id"), int):
                    raise ValueError(f"Smartsheet {kind} entry must have a numeric ID.")
            children.extend(entries)
            last_key = page.get("lastKey")
            if not last_key:
                return children
            if last_key == params.get("lastKey"):
                raise ValueError(f"Smartsheet kept returning the same page of {kind}.")
            params = {**params, "lastKey": last_key}

    workspace = download_object(f"workspaces/{asset_id}/metadata")
    name = workspace.get("name")
    if str(workspace.get("id")) != asset_id or not isinstance(name, str) or not name.strip():
        raise ValueError("Workspace response must contain the requested ID and a non-empty name.")

    # Look in the workspace and in all its nested folders.
    sheets: dict[str, str] = {}
    schedules: dict[str, str] = {}
    visited = set()
    pending = [(f"workspaces/{asset_id}", "")]
    while pending:
        container, location = pending.pop()
        for sheet in list_children(container, "sheets"):
            title = clean_value(sheet.get("name"))
            sheets[str(sheet["id"])] = f"{location}{title}"
            if is_schedule(title):
                schedules[str(sheet["id"])] = f"{location}{title}"
        for folder in list_children(container, "folders"):
            if folder["id"] not in visited:
                visited.add(folder["id"])
                pending.append(
                    (f"folders/{folder['id']}", f"{location}{clean_value(folder.get('name'))} / ")
                )

    if not sheets:
        raise ValueError(
            f"No sheets were found in workspace {name!r}. "
            "Check that the owner of this token can open the project in Smartsheet."
        )
    return name, sheets, schedules


def can_ask() -> bool:
    """
    Only ask when somebody can see the question and answer it, not in a scheduled run.
    """
    return all(stream is not None and stream.isatty() for stream in (sys.stdin, sys.stdout))


def choose_sheets(
    project_name: str, sheets: dict[str, str], schedules: dict[str, str], sheet_ids: list[str],
) -> tuple[list[str], bool]:
    """
    Decide which sheets of a project to export, and say whether the user was asked.

    A single sheet named Project Schedule is used without asking. Otherwise the sheet IDs from
    the settings decide, if they belong to this project. Otherwise the user picks.
    """
    if len(schedules) == 1:
        return list(schedules), False
    configured = [sheet_id for sheet_id in sheet_ids if sheet_id in sheets]
    if configured:
        return configured, False

    if schedules:
        problem = f"More than one sheet is named Project Schedule in workspace {project_name!r}."
        advice = "Keep that name for only one of them"
    else:
        problem = f"No sheet is named Project Schedule in workspace {project_name!r}."
        advice = "Rename the schedule"
    if sheet_ids:
        problem += " SMARTSHEET_SHEET_ID has no sheet from this project."
    options = sorted(
        (schedules or sheets).items(), key=lambda option: (option[1].casefold(), option[0])
    )
    if not can_ask():
        found = [f"{label} (ID {sheet_id})" for sheet_id, label in options]
        raise ValueError(
            f"{problem} {advice}, or set SMARTSHEET_SHEET_ID to the ID of the sheet to export. "
            f"Sheets found: {shorten(found, '; ')}"
        )

    print()
    print(problem)
    print("These sheets were found:")
    labels = [label for _, label in options]
    for number, (sheet_id, label) in enumerate(options, start=1):
        print(f"{number:>4}. {label}" + (f" (ID {sheet_id})" if labels.count(label) > 1 else ""))
    # Sheets with the same name would write the same files, so don't offer to export them together.
    several = " For more than one, put commas between them." if len(sheets) > 1 and not schedules else ""
    print(f"Type the number of the sheet to export and press Enter.{several}")
    print("To skip this project, just press Enter.")
    while True:
        try:
            numbers = input("Sheet number: ").replace(",", " ").split()
        except EOFError:
            numbers = []
        if not numbers:
            raise ValueError(f"{problem} No sheet was chosen, so this project was skipped.")
        if all(entry.isascii() and entry.isdecimal() for entry in numbers) and all(
            1 <= int(entry) <= len(options) for entry in numbers
        ):
            return list(dict.fromkeys(options[int(entry) - 1][0] for entry in numbers)), True
        print(f"Please type a number from 1 to {len(options)}.")


def get_export_name(data: dict, project_name: str) -> str:
    """
    Name the export of a Project Schedule after its project. Any other sheet adds its own name,
    so that sheets from one project don't replace each other's files.
    """
    title = clean_value(data.get("name"))
    if not project_name:  # Without an asset ID, the sheet itself says which workspace it is in.
        workspace = data.get("workspace")
        project_name = clean_value(workspace.get("name")) if isinstance(workspace, dict) else ""
    if not project_name:
        return title
    return project_name if not title or is_schedule(title) else f"{project_name} - {title}"


def show_how_to_skip_the_question(sheet_ids: list[str]) -> None:
    """
    Tell the user which setting makes future runs use the same sheets without asking.
    """
    launcher = "settings.bat" if os.name == "nt" else "settings.command"
    has_launcher = (SCRIPT_FOLDER / launcher).is_file()
    print()
    print("=" * 70)
    print("TO SKIP THE QUESTION NEXT TIME")
    print("=" * 70)
    print(f"1. Double-click {launcher}." if has_launcher else f"1. Open {ENV_FILE}")
    print("2. Add this line. If there already is a SMARTSHEET_SHEET_ID line, replace it:")
    print()
    print(f"SMARTSHEET_SHEET_ID={','.join(sheet_ids)}")
    print()
    print("3. Leave SMARTSHEET_ASSET_ID as it is, and save.")


def prepare_sheet(
    sheet_id: str, data: dict, output_folder: Path, today: date,
    project_name: str, asset_id: str = "",
) -> PreparedSheet:
    columns = data.get("columns")
    rows = data.get("rows")
    if not isinstance(columns, list) or not isinstance(rows, list):
        raise ValueError("Smartsheet response must contain columns and rows lists.")
    for column in columns:
        if not isinstance(column, dict) or not isinstance(column.get("id"), int):
            raise ValueError("Smartsheet column is missing a numeric ID.")
        if "title" in column and not isinstance(column["title"], str):
            raise ValueError("Smartsheet column title must be text.")
    titles = [column.get("title", "") for column in columns]
    if "Task Name" not in titles:
        raise ValueError(
            f"{project_name!r} has no column named Task Name, so there is nothing to export. "
            f"Its columns: {shorten(titles, ', ')}"
        )
    for row in rows:
        if not isinstance(row, dict) or not isinstance(row.get("cells"), list):
            raise ValueError("Smartsheet row must contain a cells list.")
        for cell in row["cells"]:
            if not isinstance(cell, dict) or not isinstance(cell.get("columnId"), int):
                raise ValueError("Smartsheet cell is missing a numeric columnId.")

    sheet_name = project_name
    if not isinstance(sheet_name, str) or not sheet_name.strip():
        raise ValueError("Workspace must have a non-empty name.")
    filename_sheet_name = "".join(
        "_" if character in '<>:"/\\|?*' or ord(character) < 32 else character
        for character in sheet_name
    ).rstrip(" .")
    if not filename_sheet_name:
        raise ValueError("Workspace name cannot be used as an export filename.")
    return PreparedSheet(
        sheet_id,
        data,
        sheet_name,
        output_folder / f"{filename_sheet_name}_project_summary_{today:%y%m%d}.docx",
        output_folder / f"{filename_sheet_name}_project_data_{today:%y%m%d}.xlsx",
        asset_id,
    )


def find_collisions(sheets: list[PreparedSheet]) -> list[ExportFailure]:
    paths: dict[str, list[PreparedSheet]] = {}
    for sheet in sheets:
        for path in (sheet.docx_path, sheet.xlsx_path):
            paths.setdefault(str(path).casefold(), []).append(sheet)
    failures = []
    for path, owners in paths.items():
        if len(owners) < 2:
            continue
        ids = ", ".join(sheet.sheet_id for sheet in owners)
        for sheet in owners:
            failures.append(
                ExportFailure(
                    sheet.sheet_id,
                    sheet.name,
                    "collision",
                    f"Output path {path} is shared by sheet IDs {ids}. Batch cancelled.",
                    sheet.asset_id,
                )
            )
    return failures


def write_error_report(failures: list[ExportFailure], output_folder: Path) -> Path:
    output_folder.mkdir(parents=True, exist_ok=True)
    prefix = f"export_errors_{datetime.now():%Y%m%d_%H%M%S}"
    suffix = 0
    while True:
        path = output_folder / f"{prefix}{'_' + str(suffix) if suffix else ''}.csv"
        try:
            report = path.open("x", encoding="utf-8-sig", newline="")
            break
        except FileExistsError:
            suffix += 1
    with report:
        writer = csv.writer(report)
        writer.writerow(["sheet_id", "project_name", "stage", "error_message", "asset_id"])
        for failure in failures:
            # These fields can contain sheet-supplied text; do not create Excel formulas.
            fields = (
                failure.sheet_id, failure.project_name, failure.stage, failure.message,
                failure.asset_id,
            )
            writer.writerow([
                "'" + field if field.lstrip().startswith(("=", "+", "-", "@")) else field
                for field in fields
            ])
    return path


def finish_batch(
    failures: list[ExportFailure],
    output_folder: Path,
    attempted: int,
    succeeded: int,
    cancelled: int = 0,
) -> int:
    failed_ids = {
        (failure.asset_id, failure.sheet_id) for failure in failures
        if failure.asset_id or failure.sheet_id
    }
    print()
    print(
        f"BATCH RESULTS: attempted={attempted}, succeeded={succeeded}, "
        f"failed={len(failed_ids)}, cancelled={cancelled}"
    )
    if not failures:
        return 0
    for failure in failures:
        print(
            f"ERROR [{failure.asset_id or failure.sheet_id or 'configuration'} / {failure.stage}]: "
            f"{failure.message}"
        )
    try:
        report_path = write_error_report(failures, output_folder)
    except OSError as error:
        print(f"ERROR: Could not write the error report: {error}")
    else:
        print(f"Error report: {report_path}")
    return 1


def run_batch(
    asset_ids: list[str],
    token: str,
    output_folder: Path,
    sheet_ids: Optional[list[str]] = None,  # noqa: UP045
) -> int:
    """
    Export the projects in asset_ids. Without any, export the sheets in sheet_ids.
    """
    today = date.today()  # noqa: DTZ011
    sheet_ids = sheet_ids or []
    failures: list[ExportFailure] = []
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    # First settle which sheets to export, so that all questions come before the downloads.
    targets: list[tuple[str, str, str]] = []  # (asset ID, project name, sheet ID)
    picked: list[str] = []
    for index, asset_id in enumerate(asset_ids, start=1):
        print(f"Preflight {index}/{len(asset_ids)}: workspace {asset_id}")
        try:
            project_name, found, schedules = find_sheets(asset_id, token)
            chosen, asked = choose_sheets(project_name, found, schedules, sheet_ids)
        except (requests.exceptions.RequestException, ValueError) as error:
            failures.append(
                ExportFailure("", "", "download", str(error).replace(token, "[redacted]"), asset_id)
            )
            continue
        targets.extend((asset_id, project_name, sheet_id) for sheet_id in chosen)
        if asked:
            picked.extend(chosen)
    if not asset_ids:
        targets = [("", "", sheet_id) for sheet_id in sheet_ids]
    attempted = len(targets) + len(failures)

    sheets = []
    for index, (asset_id, project_name, sheet_id) in enumerate(targets, start=1):
        print(f"Downloading sheet {index}/{len(targets)}: {sheet_id}")
        try:
            data = download_sheet(sheet_id, token)
        except (requests.exceptions.RequestException, ValueError) as error:
            message = str(error).replace(token, "[redacted]")
            failures.append(ExportFailure(sheet_id, project_name, "download", message, asset_id))
            continue
        export_name = get_export_name(data, project_name)
        try:
            sheet = prepare_sheet(sheet_id, data, output_folder, today, export_name, asset_id)
        except ValueError as error:
            failures.append(ExportFailure(sheet_id, export_name, "preflight", str(error), asset_id))
            continue
        sheets.append(sheet)

    collisions = find_collisions(sheets)
    if collisions:
        failures.extend(collisions)
        return finish_batch(failures, output_folder, attempted, 0, len(sheets))

    try:
        output_folder.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        failures.append(ExportFailure("", "", "output", str(error)))
        return finish_batch(failures, output_folder, attempted, 0, len(sheets))

    succeeded = []
    for sheet in sheets:
        print(f"Exporting sheet {sheet.sheet_id}: {sheet.name}")
        try:
            export_sheet(sheet, today)
        except (OSError, ValueError) as error:
            failures.append(
                ExportFailure(
                    sheet.sheet_id,
                    sheet.name,
                    "export",
                    f"{error}. Partial or preexisting output may remain at "
                    f"{sheet.docx_path} and {sheet.xlsx_path}; this export pair "
                    "is not a successful current snapshot.",
                    sheet.asset_id,
                )
            )
            continue
        succeeded.append(sheet.sheet_id)
    result = finish_batch(failures, output_folder, attempted, len(succeeded))
    remember = [sheet_id for sheet_id in picked if sheet_id in succeeded]
    if remember:
        show_how_to_skip_the_question(sheet_ids + remember)
    return result


def main() -> int:
    variables = ("SMARTSHEET_TOKEN", "SMARTSHEET_ASSET_ID", "SMARTSHEET_SHEET_ID")
    existing_environment = {name: os.environ.get(name) for name in variables}
    try:
        env_file_values = dotenv_values(ENV_FILE) if ENV_FILE.exists() else {}
        load_dotenv(dotenv_path=ENV_FILE, override=False)
        token = os.getenv("SMARTSHEET_TOKEN")
        if not token or not token.strip():
            raise ValueError("SMARTSHEET_TOKEN is not configured.")
        asset_ids, sheet_ids = read_ids(
            os.getenv("SMARTSHEET_ASSET_ID", ""), os.getenv("SMARTSHEET_SHEET_ID", "")
        )
    except (ValueError, OSError) as error:
        print(f"Configure SMARTSHEET_TOKEN and SMARTSHEET_ASSET_ID in {ENV_FILE}")
        print("Example: SMARTSHEET_ASSET_ID=1111111111111111,2222222222222222")
        return finish_batch(
            [ExportFailure("", "", "configuration", str(error))], OUTPUT_FOLDER, 0, 0
        )
    for name, used in zip(variables, (True, asset_ids, sheet_ids)):
        if used:
            print(
                f"{name} loaded from: "
                f"{get_configuration_source(name, existing_environment, env_file_values)}"
            )
    if asset_ids and sheet_ids:
        print("Both IDs are set, so SMARTSHEET_ASSET_ID comes first.")
        print("SMARTSHEET_SHEET_ID is only used if a project has no sheet named Project Schedule, or several.")
    return run_batch(asset_ids, token, OUTPUT_FOLDER, sheet_ids)


def export_sheet(sheet: PreparedSheet, today: date) -> None:
    data = sheet.data
    column_map = {
        column["id"]: column.get("title", str(column["id"]))
        for column in data["columns"]
    }
    sheet_name = sheet.name
    DOCX_FILE = sheet.docx_path
    XLSX_FILE = sheet.xlsx_path

    print(f"Sheet Name : {sheet_name}")
    print(f"Rows       : {len(data.get('rows', []))}")

    absent = [title for title in COUNTED_COLUMNS if title not in column_map.values()]
    column_note = (
        f"Note: this sheet has no column named {', '.join(absent)}. "
        "Counts that depend on these columns are not reliable."
        if absent
        else ""
    )

    tasks: list[dict] = []
    parent_rows: list[dict] = []
    phase_rows: list[dict] = []

    for row in data.get("rows", []):
        row_data = build_row_dict(row, column_map)
        row_number = row.get("rowNumber")

        # task_name = row_data.get("Task Name")
        task_name = clean_value(row_data.get("Task Name"))

        if not task_name:
            continue

        start_date = parse_date(row_data.get("Start Date"))
        end_date = parse_date(row_data.get("End Date"))

        percent_complete = normalize_percentage(safe_float(row_data.get("% Complete")))

        expected_percent = normalize_percentage(safe_float(row_data.get("% Expected")))

        assigned_to = row_data.get("Assigned To")
        status = row_data.get("Status")
        at_risk = bool_value(row_data.get("At Risk"))
        predecessors = row_data.get("Predecessors")
        notes = row_data.get("Notes")
        parent = row_data.get("Parent")
        children = row_data.get("Children")
        ancestors = row_data.get("Ancestors")
        duration = row_data.get("Duration")
        level = row_data.get("Level")
        task_id = row_data.get("Task ID")

        is_parent = bool_value(row_data.get("Is Parent Row"))
        is_phase = bool_value(row_data.get("Is Phase Row"))

        row_permalink = row.get("rowPermalink") or row.get("permalink") or ""

        # ------------------------------------------------------
        # SCHEDULE CALCULATIONS
        # ------------------------------------------------------

        schedule_variance = percent_complete - expected_percent

        overdue = False
        days_overdue = 0

        if end_date and percent_complete < 100:
            overdue = end_date < today

            if overdue:
                days_overdue = (today - end_date).days

        days_until_due: Optional[int] = None  # noqa: UP045
        due_next_7_days = False
        due_next_30_days = False

        if end_date:
            days_until_due = (end_date - today).days
            due_next_7_days = 0 <= days_until_due <= 7
            due_next_30_days = 0 <= days_until_due <= 30

        # ------------------------------------------------------
        # RISK SCORE
        # ------------------------------------------------------

        risk_score = 0

        if overdue:
            risk_score += 50

        if at_risk:
            risk_score += 30

        if schedule_variance < -20:
            risk_score += 20

        if not assigned_to:
            risk_score += 10

        if risk_score >= 70:
            risk_level = "High"
        elif risk_score >= 40:
            risk_level = "Medium"
        else:
            risk_level = "Low"

        risk_reason = calculate_risk_reason(
            overdue=overdue,
            at_risk=at_risk,
            schedule_variance=schedule_variance,
            assigned_to=assigned_to,
        )

        # ------------------------------------------------------
        # RECORD TYPE
        # ------------------------------------------------------

        if is_phase:
            record_type = "Phase"
        elif is_parent:
            record_type = "Parent"
        else:
            record_type = "Task"

        # ------------------------------------------------------
        # COMPLETE RECORD
        # ------------------------------------------------------

        task_record = {
            "record_type": record_type,
            "row_number": row_number,
            "task_id": task_id,
            "task_name": task_name,
            "assigned_to": assigned_to,
            "status": status,
            "at_risk": at_risk,
            "percent_complete": percent_complete,
            "expected_percent": expected_percent,
            "schedule_variance": schedule_variance,
            "start_date": start_date.isoformat() if start_date else "",
            "end_date": end_date.isoformat() if end_date else "",
            "duration": duration,
            "predecessors": predecessors,
            "notes": notes,
            "parent": parent,
            "children": children,
            "ancestors": ancestors,
            "level": level,
            "is_parent_row": is_parent,
            "is_phase_row": is_phase,
            "days_until_due": days_until_due,
            "overdue": overdue,
            "days_overdue": days_overdue,
            "due_next_7_days": due_next_7_days,
            "due_next_30_days": due_next_30_days,
            "risk_score": risk_score,
            "risk_level": risk_level,
            "risk_reason": risk_reason,
            "row_id": row.get("id"),
            "row_permalink": row_permalink,
        }

        if is_phase:
            phase_rows.append(task_record)
        elif is_parent:
            parent_rows.append(task_record)
        else:
            tasks.append(task_record)


    # ==========================================================
    # BUILD LEAF-TASK VIEWS
    # ==========================================================

    overdue_tasks = [task for task in tasks if task["overdue"]]

    at_risk_tasks = [task for task in tasks if task["at_risk"]]

    coming_due_7_days = [task for task in tasks if task["due_next_7_days"]]

    coming_due_30_days = [task for task in tasks if task["due_next_30_days"]]

    behind_schedule_tasks = [task for task in tasks if task["schedule_variance"] < -20]

    unassigned_tasks = [task for task in tasks if not task["assigned_to"]]

    high_risk_tasks = [task for task in tasks if task["risk_level"] == "High"]

    overdue_parent_rows = [task for task in parent_rows if task["overdue"]]

    at_risk_parent_rows = [task for task in parent_rows if task["at_risk"]]

    overdue_phases = [task for task in phase_rows if task["overdue"]]

    at_risk_phases = [task for task in phase_rows if task["at_risk"]]


    # ==========================================================
    # SORT VIEWS
    # ==========================================================

    overdue_tasks.sort(
        key=lambda item: item["days_overdue"],
        reverse=True,
    )

    at_risk_tasks.sort(
        key=lambda item: item["risk_score"],
        reverse=True,
    )

    high_risk_tasks.sort(
        key=lambda item: item["risk_score"],
        reverse=True,
    )

    coming_due_7_days.sort(
        key=lambda item: (
            item["days_until_due"] if item["days_until_due"] is not None else 999999
        )
    )

    coming_due_30_days.sort(
        key=lambda item: (
            item["days_until_due"] if item["days_until_due"] is not None else 999999
        )
    )

    behind_schedule_tasks.sort(key=lambda item: item["schedule_variance"])

    tasks.sort(
        key=lambda item: (
            clean_value(item.get("wbs")),
            clean_value(item.get("task_name")),
        )
    )

    parent_rows.sort(
        key=lambda item: (
            clean_value(item.get("wbs")),
            clean_value(item.get("task_name")),
        )
    )

    phase_rows.sort(
        key=lambda item: (
            clean_value(item.get("wbs")),
            clean_value(item.get("task_name")),
        )
    )


    # ==========================================================
    # SUMMARY METRICS
    # ==========================================================

    summary_metrics = [
        ("Leaf Tasks", len(tasks)),
        ("Parent Rows", len(parent_rows)),
        ("Phase Rows", len(phase_rows)),
        ("High-Risk Tasks", len(high_risk_tasks)),
        ("Overdue Tasks", len(overdue_tasks)),
        ("Tasks Marked At Risk", len(at_risk_tasks)),
        ("Tasks Due Within 7 Days", len(coming_due_7_days)),
        ("Tasks Due Within 30 Days", len(coming_due_30_days)),
        ("Tasks Behind Schedule", len(behind_schedule_tasks)),
        ("Unassigned Tasks", len(unassigned_tasks)),
        ("At-Risk Parent Rows", len(at_risk_parent_rows)),
        ("Overdue Parent Rows", len(overdue_parent_rows)),
        ("At-Risk Phases", len(at_risk_phases)),
        ("Overdue Phases", len(overdue_phases)),
    ]


    # ==========================================================
    # WORD HELPERS
    # ==========================================================


    def set_cell_shading(cell, fill: str) -> None:
        """
        Apply a background color to a Word table cell.
        """
        cell_properties = cell._tc.get_or_add_tcPr()
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), fill)
        cell_properties.append(shading)


    def set_cell_text(
        cell,
        value: Any,
        bold: bool = False,
        color: Optional[str] = None,  # noqa: UP045
    ) -> None:
        """
        Replace cell content with formatted text.
        """
        cell.text = ""

        paragraph = cell.paragraphs[0]
        run = paragraph.add_run(clean_value(value))
        run.bold = bold

        if color:
            run.font.color.rgb = RGBColor.from_string(color)

        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


    def add_word_hyperlink(
        paragraph,
        text: str,
        url_value: str,
    ) -> None:
        """
        Add a true clickable hyperlink to a Word paragraph.
        """
        if not url_value:
            return

        relationship_id = paragraph.part.relate_to(
            url_value,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            is_external=True,
        )

        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), relationship_id)

        new_run = OxmlElement("w:r")
        run_properties = OxmlElement("w:rPr")

        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        run_properties.append(color)

        underline = OxmlElement("w:u")
        underline.set(qn("w:val"), "single")
        run_properties.append(underline)

        new_run.append(run_properties)

        text_element = OxmlElement("w:t")
        text_element.text = text

        new_run.append(text_element)
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)


    def add_word_field(
        document: Document,
        label: str,
        value: Any,
    ) -> None:
        """
        Add a labeled field to a Word task record.
        """
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(2)

        label_run = paragraph.add_run(f"{label}: ")
        label_run.bold = True

        paragraph.add_run(clean_value(value))


    def add_word_link_field(
        document: Document,
        label: str,
        url_value: str,
    ) -> None:
        """
        Add a labeled clickable link to Word.
        """
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(2)

        label_run = paragraph.add_run(f"{label}: ")
        label_run.bold = True

        if url_value:
            add_word_hyperlink(
                paragraph,
                "Open Smartsheet row",
                url_value,
            )
        else:
            paragraph.add_run("")


    def add_word_task_table(
        document: Document,
        title: str,
        records: list[dict],
        limit_records: bool = True,
    ) -> None:
        """
        Add a compact highlight table to Word.
        """
        document.add_heading(title, level=2)

        display_records = limit_items(records) if limit_records else records

        if not display_records:
            document.add_paragraph("None found.")
            return

        table = document.add_table(rows=1, cols=9)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        headings = [
            "Row #",
            "Task",
            "Owner",
            "End Date",
            "Risk",
            "Risk Reason",
            "Status",
            "% Complete",
            "Link",
        ]

        for index, heading in enumerate(headings):
            set_cell_text(
                table.rows[0].cells[index],
                heading,
                bold=True,
                color="FFFFFF",
            )
            set_cell_shading(
                table.rows[0].cells[index],
                "1F4E78",
            )

        for record in display_records:
            cells = table.add_row().cells

            values = [
                record.get("row_number"),
                record.get("task_name"),
                record.get("assigned_to"),
                record.get("end_date"),
                record.get("risk_level"),
                record.get("risk_reason"),
                record.get("status"),
                display_number(record.get("percent_complete")),
            ]

            for index, value in enumerate(values):
                set_cell_text(cells[index], value)

            risk_level = record.get("risk_level")

            if risk_level == "High":
                set_cell_shading(cells[4], "F4CCCC")
            elif risk_level == "Medium":
                set_cell_shading(cells[4], "FCE5CD")
            else:
                set_cell_shading(cells[4], "D9EAD3")

            link_paragraph = cells[8].paragraphs[0]

            if record.get("row_permalink"):
                add_word_hyperlink(
                    link_paragraph,
                    "Link",
                    record["row_permalink"],
                )

        if SUMMARY_SECTION_LIMIT is not None and len(records) > len(display_records):
            document.add_paragraph(
                f"Showing {len(display_records)} of "
                f"{len(records)} records. "
                f"See {XLSX_FILE.name} for the complete data set."
            )

        document.add_paragraph()


    def add_complete_word_inventory(
        document: Document,
        title: str,
        records: list[dict],
        heading_level: int = 2,
    ) -> None:
        """
        Add every record as searchable heading and field-value text.

        This format is intentionally used instead of one extremely
        large Word table so task names, owners, notes, hierarchy,
        dates, and dependencies remain explicit searchable text.
        """
        document.add_heading(title, level=1)

        if not records:
            document.add_paragraph("None found.")
            return

        for index, record in enumerate(records, start=1):
            task_name = clean_value(record.get("task_name"))
            task_id = clean_value(record.get("task_id"))

            if task_name and task_id:
                heading_text = f"{task_name} [{task_id}]"
            elif task_name:
                heading_text = task_name
            elif task_id:
                heading_text = f"Task {task_id}"
            else:
                heading_text = f"Record {index}"

            document.add_heading(
                heading_text,
                level=heading_level,
            )

            add_word_field(
                document,
                "Record Type",
                record.get("record_type"),
            )
            add_word_field(
                document,
                "Row #",
                record.get("row_number"),
            )
            add_word_field(
                document,
                "WBS",
                record.get("wbs"),
            )
            add_word_field(
                document,
                "Task Name",
                record.get("task_name"),
            )
            add_word_field(
                document,
                "Owner",
                record.get("assigned_to"),
            )
            add_word_field(
                document,
                "Status",
                record.get("status"),
            )
            add_word_field(
                document,
                "At Risk",
                record.get("at_risk"),
            )
            add_word_field(
                document,
                "Risk Level",
                record.get("risk_level"),
            )
            add_word_field(
                document,
                "Risk Score",
                record.get("risk_score"),
            )
            add_word_field(
                document,
                "Risk Reason",
                record.get("risk_reason"),
            )
            add_word_field(
                document,
                "Percent Complete",
                display_number(record.get("percent_complete")),
            )
            add_word_field(
                document,
                "Expected Percent Complete",
                display_number(record.get("expected_percent")),
            )
            add_word_field(
                document,
                "Schedule Variance",
                display_number(record.get("schedule_variance")),
            )
            add_word_field(
                document,
                "Start Date",
                record.get("start_date"),
            )
            add_word_field(
                document,
                "End Date",
                record.get("end_date"),
            )
            add_word_field(
                document,
                "Duration",
                record.get("duration"),
            )
            add_word_field(
                document,
                "Days Until Due",
                record.get("days_until_due"),
            )
            add_word_field(
                document,
                "Overdue",
                record.get("overdue"),
            )
            add_word_field(
                document,
                "Days Overdue",
                record.get("days_overdue"),
            )
            add_word_field(
                document,
                "Due Within 7 Days",
                record.get("due_next_7_days"),
            )
            add_word_field(
                document,
                "Due Within 30 Days",
                record.get("due_next_30_days"),
            )
            add_word_field(
                document,
                "Parent",
                record.get("parent"),
            )
            add_word_field(
                document,
                "Ancestors",
                record.get("ancestors"),
            )
            add_word_field(
                document,
                "Children",
                record.get("children"),
            )
            add_word_field(
                document,
                "Predecessors",
                record.get("predecessors"),
            )
            add_word_field(
                document,
                "Level",
                record.get("level"),
            )
            add_word_field(
                document,
                "Notes",
                record.get("notes"),
            )
            add_word_field(
                document,
                "Smartsheet Row ID",
                record.get("row_id"),
            )
            add_word_link_field(
                document,
                "Smartsheet Link",
                clean_value(record.get("row_permalink")),
            )

            separator = document.add_paragraph()
            separator.paragraph_format.space_after = Pt(4)
            separator.add_run("─" * 80)


    # ==========================================================
    # CREATE WORD DOCUMENT
    # ==========================================================


    def create_word_document() -> None:
        document = Document()

        # Standard margins for narrative sections.
        section = document.sections[0]
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

        styles = document.styles

        styles["Normal"].font.name = "Aptos"
        styles["Normal"].font.size = Pt(10)

        styles["Title"].font.name = "Aptos Display"
        styles["Heading 1"].font.name = "Aptos Display"
        styles["Heading 2"].font.name = "Aptos Display"

        title = document.add_heading(
            "Project Health Summary",
            level=0,
        )
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        subtitle = document.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle.add_run(sheet_name).bold = True

        generated_paragraph = document.add_paragraph()
        generated_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        generated_paragraph.add_run(
            f"Generated: {datetime.now().astimezone().strftime('%Y-%m-%d %H:%M:%S %Z (%z)')}"
        )

        document.add_paragraph(
            "This document contains project-health summaries and "
            "highlighted records requiring attention."
        )

        # ------------------------------------------------------
        # EXECUTIVE SUMMARY
        # ------------------------------------------------------

        document.add_heading("Executive Summary", level=1)

        executive_text = (
            f"The export contains {len(tasks)} leaf tasks, "
            f"{len(parent_rows)} parent rows, and "
            f"{len(phase_rows)} phase rows. "
            f"There are {len(overdue_tasks)} overdue leaf tasks, "
            f"{len(high_risk_tasks)} high-risk leaf tasks, "
            f"{len(at_risk_tasks)} leaf tasks explicitly marked at risk, "
            f"{len(behind_schedule_tasks)} leaf tasks more than "
            f"20 percentage points behind expected completion, and "
            f"{len(unassigned_tasks)} leaf tasks without an owner. "
            f"{len(coming_due_7_days)} leaf tasks are due within "
            f"the next 7 days, and {len(coming_due_30_days)} are due "
            f"within the next 30 days."
        )

        document.add_paragraph(executive_text)

        if column_note:
            document.add_paragraph(column_note)

        document.add_paragraph(
            "Calculated risk levels use the following rules: "
            "50 points for overdue work, 30 points when the Smartsheet "
            "At Risk field is true, 20 points when completion is more "
            "than 20 percentage points behind expectation, and "
            "10 points when no owner is assigned. "
            "High risk is 70 or more points, medium risk is 40 through "
            "69 points, and low risk is below 40 points."
        )

        # ------------------------------------------------------
        # PORTFOLIO METRICS
        # ------------------------------------------------------

        document.add_heading("Portfolio Metrics", level=1)

        metrics_table = document.add_table(rows=1, cols=2)
        metrics_table.style = "Table Grid"
        metrics_table.alignment = WD_TABLE_ALIGNMENT.CENTER

        set_cell_text(
            metrics_table.rows[0].cells[0],
            "Metric",
            bold=True,
            color="FFFFFF",
        )
        set_cell_text(
            metrics_table.rows[0].cells[1],
            "Count",
            bold=True,
            color="FFFFFF",
        )
        set_cell_shading(
            metrics_table.rows[0].cells[0],
            "1F4E78",
        )
        set_cell_shading(
            metrics_table.rows[0].cells[1],
            "1F4E78",
        )

        for metric_name, metric_value in summary_metrics:
            cells = metrics_table.add_row().cells
            set_cell_text(cells[0], metric_name)
            set_cell_text(cells[1], metric_value)

        document.add_page_break()

        # ------------------------------------------------------
        # HIGHLIGHT SECTIONS
        # ------------------------------------------------------

        add_word_task_table(
            document,
            "High-Risk Leaf Tasks",
            high_risk_tasks,
        )

        add_word_task_table(
            document,
            "Overdue Leaf Tasks",
            overdue_tasks,
        )

        add_word_task_table(
            document,
            "Leaf Tasks Marked At Risk",
            at_risk_tasks,
        )

        add_word_task_table(
            document,
            "Leaf Tasks Due Within 7 Days",
            coming_due_7_days,
        )

        add_word_task_table(
            document,
            "Leaf Tasks Due Within 30 Days",
            coming_due_30_days,
        )

        add_word_task_table(
            document,
            "Leaf Tasks Behind Schedule",
            behind_schedule_tasks,
        )

        add_word_task_table(
            document,
            "Unassigned Leaf Tasks",
            unassigned_tasks,
        )

        add_word_task_table(
            document,
            "At-Risk Parent Rows",
            at_risk_parent_rows,
        )

        add_word_task_table(
            document,
            "Overdue Parent Rows",
            overdue_parent_rows,
        )

        add_word_task_table(
            document,
            "At-Risk Phases",
            at_risk_phases,
        )

        add_word_task_table(
            document,
            "Overdue Phases",
            overdue_phases,
        )

        document.save(DOCX_FILE)

        # ------------------------------------------------------
        # FULL SEARCHABLE INVENTORIES
        # ------------------------------------------------------

        """document.add_page_break()

        add_complete_word_inventory(
            document,
            "Complete Leaf Task Inventory",
            tasks,
        )

        document.add_page_break()

        add_complete_word_inventory(
            document,
            "Complete Parent Row Inventory",
            parent_rows,
        )

        document.add_page_break()

        add_complete_word_inventory(
            document,
            "Complete Phase Inventory",
            phase_rows,
        ) """


    # ==========================================================
    # EXCEL HELPERS
    # ==========================================================

    EXCEL_FIELDS = [
        ("Record Type", "record_type"),
        ("WBS", "wbs"),
        ("Row #", "row_number"),
        ("Task Name", "task_name"),
        ("Owner", "assigned_to"),
        ("Status", "status"),
        ("At Risk", "at_risk"),
        ("Risk Level", "risk_level"),
        ("Risk Score", "risk_score"),
        ("Risk Reason", "risk_reason"),
        ("% Complete", "percent_complete"),
        ("% Expected", "expected_percent"),
        ("Schedule Variance", "schedule_variance"),
        ("Start Date", "start_date"),
        ("End Date", "end_date"),
        ("Duration", "duration"),
        ("Days Until Due", "days_until_due"),
        ("Overdue", "overdue"),
        ("Days Overdue", "days_overdue"),
        ("Due Next 7 Days", "due_next_7_days"),
        ("Due Next 30 Days", "due_next_30_days"),
        ("Parent", "parent"),
        ("Ancestors", "ancestors"),
        ("Children", "children"),
        ("Predecessors", "predecessors"),
        ("Level", "level"),
        ("Notes", "notes"),
        ("Is Parent Row", "is_parent_row"),
        ("Is Phase Row", "is_phase_row"),
        ("Smartsheet Row ID", "row_id"),
        ("Smartsheet Link", "row_permalink"),
    ]


    def safe_excel_value(value: Any) -> Any:
        """
        Preserve numbers and Booleans while converting None to blank.
        """
        if value is None:
            return ""

        if isinstance(value, (int, float, bool)):
            return value

        return str(value)


    def create_excel_record_sheet(
        workbook: Workbook,
        sheet_title: str,
        records: list[dict],
        table_name: str,
    ) -> None:
        """
        Create a structured Excel worksheet from record dictionaries.
        """
        worksheet = workbook.create_sheet(sheet_title)

        headers = [display_name for display_name, _ in EXCEL_FIELDS]

        worksheet.append(headers)

        for record in records:
            worksheet.append(
                [safe_excel_value(record.get(field_name)) for _, field_name in EXCEL_FIELDS]
            )

        header_fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78",
        )

        header_font = Font(
            color="FFFFFF",
            bold=True,
        )

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        worksheet.freeze_panes = "A2"
        # worksheet.auto_filter.ref = worksheet.dimensions

        if records:
            table_reference = f"A1:{get_column_letter(len(headers))}{len(records) + 1}"

            excel_table = Table(
                displayName=table_name,
                ref=table_reference,
            )

            table_style = TableStyleInfo(
                name=EXCEL_TABLE_STYLE,
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )

            excel_table.tableStyleInfo = table_style
            worksheet.add_table(excel_table)

        header_index = {header: index + 1 for index, header in enumerate(headers)}

        risk_column = header_index["Risk Level"]
        link_column = header_index["Smartsheet Link"]
        notes_column = header_index["Notes"]
        risk_reason_column = header_index["Risk Reason"]

        for row_number in range(2, worksheet.max_row + 1):
            risk_cell = worksheet.cell(
                row=row_number,
                column=risk_column,
            )

            if risk_cell.value == "High":
                risk_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="F4CCCC",
                )
            elif risk_cell.value == "Medium":
                risk_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="FCE5CD",
                )
            elif risk_cell.value == "Low":
                risk_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="D9EAD3",
                )

            link_cell = worksheet.cell(
                row=row_number,
                column=link_column,
            )

            if link_cell.value:
                link_cell.hyperlink = str(link_cell.value)
                link_cell.value = "Open row"
                link_cell.style = "Hyperlink"

            worksheet.cell(
                row=row_number,
                column=notes_column,
            ).alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )

            worksheet.cell(
                row=row_number,
                column=risk_reason_column,
            ).alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )

        widths = {
            "A": 14,
            "B": 13,
            "C": 14,
            "D": 42,
            "E": 25,
            "F": 20,
            "G": 12,
            "H": 13,
            "I": 12,
            "J": 42,
            "K": 13,
            "L": 13,
            "M": 18,
            "N": 13,
            "O": 13,
            "P": 13,
            "Q": 15,
            "R": 11,
            "S": 13,
            "T": 16,
            "U": 17,
            "V": 35,
            "W": 40,
            "X": 35,
            "Y": 30,
            "Z": 10,
            "AA": 55,
            "AB": 14,
            "AC": 13,
            "AD": 20,
            "AE": 14,
        }

        for column_letter, width in widths.items():
            worksheet.column_dimensions[column_letter].width = width

        for row in worksheet.iter_rows():
            for cell in row:
                if cell.row > 1:
                    cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=cell.column
                        in {
                            4,
                            10,
                            22,
                            23,
                            24,
                            25,
                            27,
                        },
                    )


    def create_excel_summary_sheet(
        workbook: Workbook,
    ) -> None:
        """
        Create the workbook summary worksheet.
        """
        worksheet = workbook.active
        worksheet.title = "Summary"

        worksheet["A1"] = "Project Health Summary"
        worksheet["A1"].font = Font(
            size=18,
            bold=True,
            color="FFFFFF",
        )
        worksheet["A1"].fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78",
        )

        worksheet.merge_cells("A1:D1")

        worksheet["A2"] = "Sheet"
        worksheet["B2"] = sheet_name

        worksheet["A3"] = "Generated"
        worksheet["B3"] = datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z (%z)")

        worksheet["A5"] = "Metric"
        worksheet["B5"] = "Count"

        for row in worksheet["A5:B5"]:
            for cell in row:
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="1F4E78",
                )

                cell.font = Font(
                    color="FFFFFF",
                    bold=True,
                )

        for row_number, (metric_name, metric_value) in enumerate(
            summary_metrics,
            start=6,
        ):
            worksheet.cell(
                row=row_number,
                column=1,
                value=metric_name,
            )
            worksheet.cell(
                row=row_number,
                column=2,
                value=metric_value,
            )

        summary_end_row = 5 + len(summary_metrics)

        summary_table = Table(
            displayName="SummaryMetrics",
            ref=f"A5:B{summary_end_row}",
        )

        summary_table.tableStyleInfo = TableStyleInfo(
            name=EXCEL_TABLE_STYLE,
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )

        worksheet.add_table(summary_table)

        executive_row = summary_end_row + 3

        worksheet.cell(
            row=executive_row,
            column=1,
            value="Executive Summary",
        )
        worksheet.cell(
            row=executive_row,
            column=1,
        ).font = Font(
            bold=True,
            size=14,
            color="FFFFFF",
        )
        worksheet.cell(
            row=executive_row,
            column=1,
        ).fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78",
        )

        worksheet.merge_cells(
            start_row=executive_row,
            start_column=1,
            end_row=executive_row,
            end_column=4,
        )

        executive_text = (
            f"The export contains {len(tasks)} leaf tasks, "
            f"{len(parent_rows)} parent rows, and "
            f"{len(phase_rows)} phase rows. "
            f"There are {len(overdue_tasks)} overdue leaf tasks, "
            f"{len(high_risk_tasks)} high-risk leaf tasks, "
            f"{len(at_risk_tasks)} leaf tasks marked at risk, "
            f"{len(behind_schedule_tasks)} leaf tasks behind schedule, "
            f"and {len(unassigned_tasks)} unassigned leaf tasks."
        )

        worksheet.cell(
            row=executive_row + 1,
            column=1,
            value=executive_text,
        )

        worksheet.merge_cells(
            start_row=executive_row + 1,
            start_column=1,
            end_row=executive_row + 3,
            end_column=4,
        )

        worksheet.cell(
            row=executive_row + 1,
            column=1,
        ).alignment = Alignment(
            vertical="top",
            wrap_text=True,
        )

        if column_note:
            note_cell = worksheet.cell(row=executive_row + 5, column=1, value=column_note)
            note_cell.alignment = Alignment(vertical="top", wrap_text=True)
            worksheet.merge_cells(
                start_row=executive_row + 5,
                start_column=1,
                end_row=executive_row + 7,
                end_column=4,
            )

        worksheet.column_dimensions["A"].width = 36
        worksheet.column_dimensions["B"].width = 18
        worksheet.column_dimensions["C"].width = 18
        worksheet.column_dimensions["D"].width = 18

        worksheet.freeze_panes = "A5"


    def create_excel_workbook() -> None:
        workbook = Workbook()

        create_excel_summary_sheet(workbook)

        create_excel_record_sheet(
            workbook,
            sheet_title="Tasks",
            records=tasks,
            table_name="LeafTasksTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Parent Rows",
            records=parent_rows,
            table_name="ParentRowsTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Phase Rows",
            records=phase_rows,
            table_name="PhaseRowsTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="High Risk",
            records=high_risk_tasks,
            table_name="HighRiskTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Overdue",
            records=overdue_tasks,
            table_name="OverdueTasksTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="At Risk",
            records=at_risk_tasks,
            table_name="AtRiskTasksTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Due 7 Days",
            records=coming_due_7_days,
            table_name="DueSevenDaysTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Due 30 Days",
            records=coming_due_30_days,
            table_name="DueThirtyDaysTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Behind Schedule",
            records=behind_schedule_tasks,
            table_name="BehindScheduleTable",
        )

        create_excel_record_sheet(
            workbook,
            sheet_title="Unassigned",
            records=unassigned_tasks,
            table_name="UnassignedTasksTable",
        )

        workbook.save(XLSX_FILE)


    # ==========================================================
    # GENERATE COPILOT FILES
    # ==========================================================

    print()
    print("Creating Copilot-readable Word document...")
    create_word_document()

    print("Creating Copilot-readable Excel workbook...")
    create_excel_workbook()


    # ==========================================================
    # RESULTS
    # ==========================================================

    print()
    print("=" * 70)
    print("EXPORT COMPLETE")
    print("=" * 70)

    print(f"Sheet             : {sheet_name}")
    print(f"Leaf Tasks        : {len(tasks)}")
    print(f"Parent Rows       : {len(parent_rows)}")
    print(f"Phase Rows        : {len(phase_rows)}")
    print(f"High Risk         : {len(high_risk_tasks)}")
    print(f"Overdue           : {len(overdue_tasks)}")
    print(f"Marked At Risk    : {len(at_risk_tasks)}")
    print(f"Due Within 7 Days : {len(coming_due_7_days)}")
    print(f"Due Within 30 Days: {len(coming_due_30_days)}")
    print(f"Behind Schedule   : {len(behind_schedule_tasks)}")
    print(f"Unassigned        : {len(unassigned_tasks)}")
    if column_note:
        print()
        print(column_note)

    print()
    print(f"Word Knowledge File : {DOCX_FILE}")
    print(f"Excel Data File      : {XLSX_FILE}")

    print()
    print("Add this project's two files individually to the Copilot agent:")
    print(f"  1. {DOCX_FILE.name}")
    print(f"  2. {XLSX_FILE.name}")


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit("\nStopped.")
