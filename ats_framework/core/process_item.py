"""Module to handle item processing"""

import logging
import time
from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo

import pandas as pd
from mbu_msoffice_integration.sharepoint_class import Sharepoint
from mbu_rpa_core.exceptions import ProcessError
from openpyxl import load_workbook

from ats_framework.core.application_handler import get_app
from ats_framework.helpers import config
from ats_framework.helpers.excel_styling import style_report_sheet

logger = logging.getLogger(__name__)

SID_COLUMN = "Besvarelses-ID"

COLUMNS = [
    "Dagtilbud",
    "Dagtilbudsleder",
    "LISID",
    "Enhedens kaldenavn",
    "Afdelingstype",
    "Ledertype",
    "Navn på leder",
    "Leder e-mail",
    "Ejertype",
    "Bestyrelsens beslutning (frokost/madpakke)",
    "Aldersopdelt valg ja/nej",
    "Type måltid (egenproduktion/samproduktion eller ekstern)",
    "Hvorfra samproduktion",
    "Ekstern leverandør",
    "Bemærkning",
    "Indsendt",
    SID_COLUMN,
]

FROKOST_ELLER_MADPAKKE_LABELS = {
    "frokost": "Frokostmåltid",
    "madpakke": "Madpakke",
}

ALDERSOPDELING_LABELS = {
    "aldersopdelt": "Ja",
    "samlet": "Nej",
}

FROKOSTTYPE_LABELS = {
    "egenproduktion": "Egenproduktion",
    "samproduktion_fra_en_anden_afdeling": "Samproduktion",
    "ekstern_leveret_fra_leverandoer_eller_skole": "Ekstern",
}


def format_timestamp(value: str) -> str:
    """Format an ISO timestamp as Danish local time, e.g. "21-09-2026 14:09"."""
    try:
        parsed = datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return value or ""

    if parsed.tzinfo is not None:
        parsed = parsed.astimezone(ZoneInfo("Europe/Copenhagen"))

    return parsed.strftime("%d-%m-%Y %H:%M")


def build_rows(submission: dict) -> list[dict]:
    """
    Turn one queued submission into Excel rows - one row per afdeling.

    Afdelinger found in masterdata but missing from the submission get a row
    as well, so it is visible that they have not been answered.
    """
    dagtilbud_md = submission.get("dagtilbud_masterdata", {})
    beslutning = FROKOST_ELLER_MADPAKKE_LABELS.get(
        submission.get("frokost_eller_madpakke", ""), ""
    )

    common = {
        "Dagtilbud": dagtilbud_md.get("enhedsnavn") or submission["dagtilbud_navn"],
        "Dagtilbudsleder": dagtilbud_md.get("leder_navn", ""),
        "Bestyrelsens beslutning (frokost/madpakke)": beslutning,
        "Indsendt": format_timestamp(
            submission.get("completed") or submission.get("form_submitted_date")
        ),
        SID_COLUMN: int(submission["sid"]),
    }

    def unit_columns(md: dict, fallback_name: str) -> dict:
        return {
            "LISID": md.get("lisid", ""),
            "Enhedens kaldenavn": md.get("enhedsnavn") or fallback_name,
            "Afdelingstype": md.get("afdelingstype", ""),
            "Ledertype": md.get("ledertype", ""),
            "Navn på leder": md.get("leder_navn", ""),
            "Leder e-mail": md.get("leder_email", ""),
            "Ejertype": md.get("ejertype", ""),
        }

    rows = []

    for afdeling in submission.get("afdelinger", []):
        rows.append(
            {
                **common,
                **unit_columns(
                    afdeling.get("masterdata", {}), afdeling["afdeling_navn"]
                ),
                "Aldersopdelt valg ja/nej": ALDERSOPDELING_LABELS.get(
                    afdeling["aldersopdeling"], ""
                ),
                "Type måltid (egenproduktion/samproduktion eller ekstern)": (
                    FROKOSTTYPE_LABELS.get(afdeling["frokosttype"], "")
                ),
                "Hvorfra samproduktion": afdeling["samproduktion_fra"],
                "Ekstern leverandør": afdeling["ekstern_leverandoer"],
                "Bemærkning": afdeling["bemaerkning"],
            }
        )

    # Madpakke is decided for the whole dagtilbud, so the form has no afdelinger.
    # List every afdeling from masterdata with the decision instead of marking
    # them as missing from the submission.
    is_madpakke = submission.get("frokost_eller_madpakke") == "madpakke"
    bemaerkning = "" if is_madpakke else "Ikke med i besvarelsen"

    for md in submission.get("ikke_besvarede_afdelinger", []):
        rows.append(
            {
                **common,
                **unit_columns(md, ""),
                "Bemærkning": bemaerkning,
            }
        )

    # No afdelinger at all (e.g. madpakke without child units) - still
    # register the dagtilbud's decision
    if not rows:
        rows.append({**common, **unit_columns(dagtilbud_md, "")})

    return [{col: row.get(col, "") for col in COLUMNS} for row in rows]


def fetch_existing_sheet(sharepoint: Sharepoint) -> pd.DataFrame | None:
    """Return the sheet with submissions, or None if the file does not exist yet."""
    files = sharepoint.fetch_files_list(folder_name=config.SHAREPOINT_FOLDER_NAME)
    if files is None:
        raise ProcessError(
            f"Could not list files in SharePoint folder '{config.SHAREPOINT_FOLDER_NAME}'"
        )

    if config.EXCEL_FILE_NAME not in {f["Name"] for f in files}:
        return None

    content = sharepoint.fetch_file_using_open_binary(
        config.EXCEL_FILE_NAME, config.SHAREPOINT_FOLDER_NAME
    )
    if content is None:
        raise ProcessError(f"Could not download '{config.EXCEL_FILE_NAME}'")

    return pd.read_excel(BytesIO(content), sheet_name=config.EXCEL_SHEET_NAME)


def get_sids(df: pd.DataFrame) -> set[int]:
    """Return the submission IDs already in the sheet."""
    return set(pd.to_numeric(df[SID_COLUMN], errors="coerce").dropna().astype(int))


def validate_headers(headers: list[str]) -> None:
    """
    Check that the sheet starts with the expected columns.

    Case workers may add their own columns after them, e.g. "Tilmelding til
    udbud". Those are left blank on new rows and otherwise kept as is.
    """
    found = headers[: len(COLUMNS)]
    if found != COLUMNS:
        raise ProcessError(
            f"Header mismatch in sheet '{config.EXCEL_SHEET_NAME}'! "
            f"Extra columns are only allowed after the expected ones.\n"
            f"Expected: {COLUMNS}\n"
            f"Found:    {headers}"
        )


def create_excel_file(sharepoint: Sharepoint, rows: list[dict]) -> None:
    """Create the Excel file with the given rows and upload it."""
    stream = BytesIO()
    pd.DataFrame(rows, columns=COLUMNS).to_excel(
        stream, index=False, engine="openpyxl", sheet_name=config.EXCEL_SHEET_NAME
    )

    sharepoint.upload_file_from_bytes(
        binary_content=stream.getvalue(),
        file_name=config.EXCEL_FILE_NAME,
        folder_name=config.SHAREPOINT_FOLDER_NAME,
    )


def style_excel_file(sharepoint: Sharepoint, sid: int) -> None:
    """
    Download the sorted file, verify the submission landed, apply the report
    styling and upload it again.

    Sharepoint only prints upload errors, so the check on the downloaded file
    is what confirms that the append and sort uploads succeeded.
    """
    content = sharepoint.fetch_file_using_open_binary(
        config.EXCEL_FILE_NAME, config.SHAREPOINT_FOLDER_NAME
    )
    if content is None:
        raise ProcessError(f"Could not download '{config.EXCEL_FILE_NAME}'")

    wb = load_workbook(BytesIO(content))
    ws = wb[config.EXCEL_SHEET_NAME]

    sid_col = [c.value for c in ws[1]].index(SID_COLUMN) + 1
    sids = {
        int(v)
        for (v,) in ws.iter_rows(
            min_row=2, min_col=sid_col, max_col=sid_col, values_only=True
        )
        if v is not None
    }
    if sid not in sids:
        raise ProcessError(
            f"Submission {sid} was not found in '{config.EXCEL_FILE_NAME}' after upload"
        )

    style_report_sheet(ws)

    stream = BytesIO()
    wb.save(stream)
    sharepoint.upload_file_from_bytes(
        binary_content=stream.getvalue(),
        file_name=config.EXCEL_FILE_NAME,
        folder_name=config.SHAREPOINT_FOLDER_NAME,
    )


def process_item(item_data: dict, item_reference: str):
    """
    Write the rows for one submission to the Excel file in SharePoint.

    Creates the file if it does not exist, otherwise appends. Submissions
    already present in the file (matched on Besvarelses-ID) are skipped, so
    the process can safely be rerun.
    """
    sharepoint: Sharepoint = get_app()

    time.sleep(1)

    rows = build_rows(item_data)
    sid = int(item_data["sid"])

    existing_sheet = fetch_existing_sheet(sharepoint)

    if existing_sheet is None:
        logger.info("Creating '%s' with submission %s", config.EXCEL_FILE_NAME, sid)
        create_excel_file(sharepoint, rows)

    elif sid in get_sids(existing_sheet):
        logger.info(
            "Submission %s (%s) already in '%s' - skipping",
            sid,
            item_reference,
            config.EXCEL_FILE_NAME,
        )
        return

    else:
        validate_headers(list(existing_sheet.columns))

        logger.info("Appending %d rows for submission %s", len(rows), sid)
        sharepoint.append_row_to_sharepoint_excel(
            folder_name=config.SHAREPOINT_FOLDER_NAME,
            excel_file_name=config.EXCEL_FILE_NAME,
            sheet_name=config.EXCEL_SHEET_NAME,
            new_rows=rows,
        )

    # Sort by Dagtilbud, then Enhedens kaldenavn
    sharepoint.format_and_sort_excel_file(
        folder_name=config.SHAREPOINT_FOLDER_NAME,
        excel_file_name=config.EXCEL_FILE_NAME,
        sheet_name=config.EXCEL_SHEET_NAME,
        sorting_keys=[
            {"key": "A", "ascending": True},
            {"key": "D", "ascending": True},
        ],
        bold_rows=[1],
        align_horizontal="center",
        align_vertical="center",
        column_widths="auto",
        freeze_panes="A2",
    )

    # format_and_sort_excel_file rewrites all rows, so styling is applied afterwards
    style_excel_file(sharepoint, sid)
