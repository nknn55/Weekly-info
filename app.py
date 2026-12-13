import json
from pathlib import Path
import gspread
import streamlit as st
import streamlit.components.v1 as components

try:
    from fetch_sheet import (
        CREDENTIALS_FILE,
        OUTPUT_JSON,
        build_tab_payload,
        create_gspread_client,
        open_spreadsheet,
        render_fallback_dashboard_html,
        select_worksheet,
    )
    _FETCH_SHEET_IMPORT_ERROR = None
except Exception as exc:
    CREDENTIALS_FILE = "credentials.json"
    OUTPUT_JSON = "latest_week.json"
    build_tab_payload = None
    create_gspread_client = None
    open_spreadsheet = None
    render_fallback_dashboard_html = None
    select_worksheet = None
    _FETCH_SHEET_IMPORT_ERROR = exc


def _fallback_create_gspread_client(credentials_file: str = CREDENTIALS_FILE) -> gspread.Client:
    """Create a gspread client from Streamlit Secrets if available, else local credentials.json."""
    try:
        secrets_dict = st.secrets.get("gcp_service_account")
        if secrets_dict:
            return gspread.service_account_from_dict(dict(secrets_dict))
    except Exception:
        pass

    creds_path = Path(credentials_file)
    if not creds_path.exists():
        raise FileNotFoundError(
            f"Service account key '{credentials_file}' was not found in {Path.cwd()}, "
            "and no 'gcp_service_account' entry was found in Streamlit secrets."
        )
    return gspread.service_account(filename=str(creds_path))

st.set_page_config(
    page_title="Restaurant Performance Dashboard",
    layout="wide",
)


def load_payload_from_sheet(selected_tab: str = "") -> dict:
    """Fetch all WE tabs and build the dashboard payload from Google Sheets."""
    client_factory = create_gspread_client if callable(create_gspread_client) else _fallback_create_gspread_client
    if not all([build_tab_payload, open_spreadsheet, select_worksheet]):
        raise RuntimeError(
            f"Required helpers in fetch_sheet.py are missing ({_FETCH_SHEET_IMPORT_ERROR}). "
            "Upload the latest fetch_sheet.py to GitHub."
        )

    gc = client_factory(CREDENTIALS_FILE)
    spreadsheet = open_spreadsheet(gc)
    available_tabs = [ws.title for ws in spreadsheet.worksheets()]
    worksheet = select_worksheet(spreadsheet, selected_tab)

    tabs_data = {}
    for ws in spreadsheet.worksheets():
        try:
            tab_payload = build_tab_payload(ws)
            tab_payload["available_tabs"] = available_tabs
            if tab_payload["store_count"] > 0:
                tabs_data[ws.title] = dict(tab_payload)
        except Exception:
            continue

    payload = build_tab_payload(worksheet)
    payload["available_tabs"] = available_tabs
    payload["tabs_data"] = tabs_data
    return payload


def load_local_fallback_payload() -> dict:
    """Load latest_week.json if available so the app can still render offline."""
    json_path = Path(OUTPUT_JSON)
    if json_path.exists():
        try:
            data = json.loads(json_path.read_text(encoding="utf-8"))
            if isinstance(data, dict) and data.get("stores"):
                return data
        except Exception:
            pass
    return {
        "week_ending": "Latest Week",
        "source_tab": "Offline Snapshot",
        "available_tabs": ["Offline Snapshot"],
        "tabs_data": {},
        "totals": {},
        "stores": [],
    }


def main() -> None:
    try:
        payload = load_payload_from_sheet("")
    except Exception as exc:
        payload = load_local_fallback_payload()
        st.warning(f"Showing fallback snapshot because live Google Sheet sync failed: {exc}")

    if callable(render_fallback_dashboard_html):
        html_doc = render_fallback_dashboard_html(payload)
    else:
        html_doc = f"<pre style='color:#e2e8f0;background:#0f172a;padding:16px;'>{json.dumps(payload, indent=2)}</pre>"
    if hasattr(st, "iframe"):
        st.iframe(html_doc, height=1350)
    else:
        components.html(html_doc, height=1350, scrolling=True)


if __name__ == "__main__":
    main()
