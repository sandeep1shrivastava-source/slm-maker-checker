import datetime
import pandas as pd
import streamlit as st
from zoneinfo import ZoneInfo

IST = ZoneInfo("Asia/Kolkata")
LOG_COLUMNS = [
    "timestamp_ist",
    "date",
    "user_email",
    "app_layer",
    "model",
    "action",
    "input_tokens",
    "output_tokens",
    "thought_tokens",
    "total_tokens",
]


def _get_current_user() -> str:
    for k in ("user_email", "auth_email", "logged_in_email", "email"):
        val = str(st.session_state.get(k, "")).strip().lower()
        if "@" in val:
            return val
    return "unknown_user"


def _compute_periods(df: pd.DataFrame) -> pd.DataFrame:
    """Adds Indian FY (Apr-Mar), Quarter, Half-Year, and Month columns."""
    dt = pd.to_datetime(df["date"], errors="coerce")
    df = df.copy()
    df["month"] = dt.dt.strftime("%Y-%m")
    # Indian Financial Year: Apr–Mar
    fy_start = dt.dt.year.where(dt.dt.month >= 4, dt.dt.year - 1)
    df["fy"] = fy_start.apply(lambda y: f"FY{int(y)}-{str(int(y)+1)[-2:]}" if pd.notna(y) else "")
    # FY Quarters: Q1=Apr-Jun, Q2=Jul-Sep, Q3=Oct-Dec, Q4=Jan-Mar
    q_map = {4: "Q1", 5: "Q1", 6: "Q1", 7: "Q2", 8: "Q2", 9: "Q2",
             10: "Q3", 11: "Q3", 12: "Q3", 1: "Q4", 2: "Q4", 3: "Q4"}
    df["quarter"] = dt.dt.month.map(q_map).fillna("")
    # Six-Monthly (H1=Apr-Sep, H2=Oct-Mar)
    df["half_year"] = dt.dt.month.apply(lambda m: "H1 (Apr-Sep)" if 4 <= m <= 9 else "H2 (Oct-Mar)" if pd.notna(m) else "")
    return df


def log_gemini_usage(
    sheets_svc,
    spreadsheet_id: str,
    response,
    app_layer: str,
    model: str,
    action: str,
    user_email: str = "",
    sheet_name: str = "TokenLog",
):
    """Extracts usage_metadata from a Gemini response and appends 1 row to Google Sheets."""
    um = getattr(response, "usage_metadata", None)
    if um is None:
        return
    in_tok = int(getattr(um, "prompt_token_count", 0) or 0)
    out_tok = int(getattr(um, "candidates_token_count", 0) or 0)
    th_tok = int(getattr(um, "thoughts_token_count", 0) or 0)
    tot_tok = int(getattr(um, "total_token_count", 0) or (in_tok + out_tok + th_tok))

    now = datetime.datetime.now(IST)
    row = [[
        now.strftime("%Y-%m-%d %H:%M:%S"),
        now.strftime("%Y-%m-%d"),
        user_email or _get_current_user(),
        app_layer,
        model,
        action,
        in_tok,
        out_tok,
        th_tok,
        tot_tok,
    ]]
    if sheets_svc and spreadsheet_id:
        svc.spreadsheets().values().append(
            spreadsheetId=spreadsheet_id,
            range=f"{sheet_name}!A1",
            valueInputOption="USER_ENTERED",
            insertDataOption="INSERT_ROWS",
            body={"values": row},
        ).execute()


def render_token_usage_index(sheets_svc, spreadsheet_id: str, sheet_name: str = "TokenLog"):
    """Renders the Token Usage Index inside Streamlit (Date / Month / Quarter / 6-Month / FY)."""
    st.subheader("Gemini Token Consumption Index")
    spreadsheet_id = _extract_sheet_id(spreadsheet_id or st.secrets.get("TOKEN_LOG_SHEET_ID", ""))
    sheets_svc = sheets_svc or _get_sheets_svc_auto()
    if not sheets_svc or not spreadsheet_id:
        st.info("Configure `TOKEN_LOG_SHEET_ID` in Streamlit Secrets to view live usage.")
        return

    res = sheets_svc.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id, range=f"{sheet_name}!A:J"
    ).execute()
    values = res.get("values", [])
    if len(values) < 2:
        st.info("No token usage logged yet.")
        return

    df = pd.DataFrame(values[1:], columns=LOG_COLUMNS)
    for col in ("input_tokens", "output_tokens", "thought_tokens", "total_tokens"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    df = _compute_periods(df)

    view = st.radio(
        "Aggregate by:",
        ["Datewise", "Monthwise", "Quarterwise (FY)", "Six-Monthly (FY)", "FY"],
        horizontal=True,
    )
    group_map = {
        "Datewise": ["date", "user_email"],
        "Monthwise": ["month", "user_email"],
        "Quarterwise (FY)": ["fy", "quarter", "user_email"],
        "Six-Monthly (FY)": ["fy", "half_year", "user_email"],
        "FY": ["fy", "user_email"],
    }
    summary = (
        df.groupby(group_map[view], as_index=False)[
            ["input_tokens", "output_tokens", "thought_tokens", "total_tokens"]
        ]
        .sum()
        .sort_values(by="total_tokens", ascending=False)
    )
    st.dataframe(summary, use_container_width=True)


def log_gemini_rest_usage(
    usage_metadata: dict,
    app_layer: str,
    model: str,
    action: str,
    sheets_svc=None,
    spreadsheet_id: str = "",
    user_email: str = "",
    sheet_name: str = "TokenLog",
):
    """Logs token usage from Gemini REST API usageMetadata dict (camelCase keys)."""
    if not isinstance(usage_metadata, dict) or not usage_metadata:
        return
    in_tok = int(usage_metadata.get("promptTokenCount", 0) or 0)
    out_tok = int(usage_metadata.get("candidatesTokenCount", 0) or 0)
    th_tok = int(usage_metadata.get("thoughtsTokenCount", 0) or 0)
    tot_tok = int(usage_metadata.get("totalTokenCount", 0) or (in_tok + out_tok + th_tok))

    now = datetime.datetime.now(IST)
    row = [[
        now.strftime("%Y-%m-%d %H:%M:%S"),
        now.strftime("%Y-%m-%d"),
        user_email or _get_current_user(),
        app_layer,
        model,
        action,
        in_tok,
        out_tok,
        th_tok,
        tot_tok,
    ]]
    sid = _extract_sheet_id(spreadsheet_id or st.secrets.get("TOKEN_LOG_SHEET_ID", ""))
    svc = sheets_svc or _get_sheets_svc_auto()
    if svc and sid:
        svc.spreadsheets().values().append(
            spreadsheetId=sid,
            range=f"{sheet_name}!A1",
            valueInputOption="USER_ENTERED",
            insertDataOption="INSERT_ROWS",
            body={"values": row},
        ).execute()

import re as _re

def _extract_sheet_id(raw: str) -> str:
    raw = str(raw or "").strip()
    m = _re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", raw)
    return m.group(1) if m else raw

def _get_sheets_svc_auto():
    """Reuses active OAuth Sheets client/creds from st.session_state, or falls back to gcp_service_account."""
    try:
        from googleapiclient.discovery import build
        # 1. Reuse already-built Sheets service from session_state if present
        for k in ("sheets_svc", "l5_sheets_svc", "layer5_sheets_svc", "google_sheets_svc"):
            svc = st.session_state.get(k)
            if svc is not None and hasattr(svc, "spreadsheets"):
                return svc
        # 2. Reuse active Google OAuth credentials object from session_state if present
        for k in ("gcp_creds", "google_creds", "oauth_creds", "l5_gcp_creds", "creds", "credentials"):
            c = st.session_state.get(k)
            if c is not None and hasattr(c, "valid"):
                return build("sheets", "v4", credentials=c, cache_discovery=False)
        # 2b. Fallback: gcp_user_oauth with refresh_token in Streamlit Secrets
        if "gcp_user_oauth" in st.secrets:
            raw = dict(st.secrets["gcp_user_oauth"])
            if raw.get("refresh_token") and raw.get("client_id") and raw.get("client_secret"):
                from google.oauth2.credentials import Credentials as UserCredentials
                creds = UserCredentials(
                    token=raw.get("token"),
                    refresh_token=raw.get("refresh_token"),
                    token_uri=raw.get("token_uri", "https://oauth2.googleapis.com/token"),
                    client_id=raw.get("client_id"),
                    client_secret=raw.get("client_secret"),
                    scopes=raw.get("scopes") or ["https://www.googleapis.com/auth/spreadsheets"],
                )
                return build("sheets", "v4", credentials=creds, cache_discovery=False)
        # 3. Fallback: Service Account in Streamlit Secrets
        if "gcp_service_account" in st.secrets:
            from google.oauth2.service_account import Credentials
            creds = Credentials.from_service_account_info(
                dict(st.secrets["gcp_service_account"]),
                scopes=["https://www.googleapis.com/auth/spreadsheets"],
            )
            return build("sheets", "v4", credentials=creds, cache_discovery=False)
    except Exception:
        pass
    return None
