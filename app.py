import json
from pathlib import Path
import hmac
import gspread
import streamlit as st
import streamlit.components.v1 as components

try:
    from fetch_sheet import (
        CREDENTIALS_FILE,
        OUTPUT_JSON,
        build_tab_payload,
        open_spreadsheet,
        select_worksheet,
    )
    _FETCH_SHEET_IMPORT_ERROR = None
except Exception as exc:
    CREDENTIALS_FILE = "credentials.json"
    OUTPUT_JSON = "latest_week.json"
    build_tab_payload = None
    open_spreadsheet = None
    select_worksheet = None
    _FETCH_SHEET_IMPORT_ERROR = exc


def _create_gspread_client(credentials_file: str = CREDENTIALS_FILE) -> gspread.Client:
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


try:
    from fetch_sheet import render_fallback_dashboard_html as _fetch_render_fallback_dashboard_html
except Exception:
    _fetch_render_fallback_dashboard_html = None


st.set_page_config(
    page_title="Restaurant Performance Dashboard",
    layout="wide",
)


@st.cache_data(ttl=300, show_spinner="Syncing Google Sheet data...")
def load_payload_from_sheet(selected_tab: str = "") -> dict:
    """Fetch WE tabs with caching to avoid Google Sheets API 429 rate limits."""
    if not all([build_tab_payload, open_spreadsheet, select_worksheet]):
        raise RuntimeError(
            f"Required helpers in fetch_sheet.py are missing ({_FETCH_SHEET_IMPORT_ERROR}). "
            "Upload the latest fetch_sheet.py to GitHub."
        )

    gc = _create_gspread_client(CREDENTIALS_FILE)
    spreadsheet = open_spreadsheet(gc)
    worksheets = spreadsheet.worksheets()
    available_tabs = [ws.title for ws in worksheets]
    worksheet = select_worksheet(spreadsheet, selected_tab)

    # Only read WE tabs (plus the selected/latest tab) so we don't burn API read quota on unrelated tabs
    target_worksheets = [
        ws for ws in worksheets
        if ws.title == worksheet.title or "we" in ws.title.lower()
    ]

    tabs_data = {}
    for ws in target_worksheets:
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


def build_dashboard_html(payload: dict) -> str:
    """Render full HTML dashboard when available, else clean formatted fallback HTML."""
    if callable(_fetch_render_fallback_dashboard_html):
        try:
            return _fetch_render_fallback_dashboard_html(payload)
        except Exception:
            pass
    return (
        "<!DOCTYPE html><html><body style='background:#020617;color:#e2e8f0;font-family:sans-serif;padding:24px;'>"
        f"<h2>{payload.get('week_ending', 'Dashboard')}</h2>"
        f"<pre style='background:#0f172a;padding:16px;border-radius:12px;overflow:auto;'>{json.dumps(payload, indent=2)}</pre>"
        "</body></html>"
    )


def _get_expected_password() -> str:
    """Read dashboard password from Streamlit Secrets, falling back to a default."""
    try:
        secret_pwd = st.secrets.get("dashboard_password")
        if secret_pwd is not None and str(secret_pwd).strip():
            return str(secret_pwd)
    except Exception:
        pass
    return "changeme123"


def _require_password() -> bool:
    """Render a password gate and return True once the user is authenticated in session_state."""
    if st.session_state.get("authenticated", False):
        return True

    expected_password = _get_expected_password()
    st.subheader("Dashboard Access Protected")
    st.caption("Enter the dashboard password to view restaurant performance data.")

    with st.form("dashboard_password_form", clear_on_submit=False):
        entered_password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Unlock Dashboard")

    if submitted:
        if hmac.compare_digest(entered_password or "", expected_password):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("Incorrect password.")

    return False


def main() -> None:
    if not _require_password():
        return

    try:
        payload = load_payload_from_sheet("")
    except Exception as exc:
        payload = load_local_fallback_payload()
        st.warning(f"Showing fallback snapshot because live Google Sheet sync failed: {exc}")

    html_doc = build_dashboard_html(payload)
    if hasattr(st, "iframe"):
        st.iframe(html_doc, height=1350)
    else:
        components.html(html_doc, height=1350, scrolling=True)


if __name__ == "__main__":
    main()
