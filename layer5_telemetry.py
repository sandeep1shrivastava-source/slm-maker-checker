from datetime import datetime
from typing import Any, Dict, List, Optional
import pandas as pd
import plotly.express as px
import streamlit as st

USD_TO_INR = 92.09125

# (input_usd_per_1m, output_usd_per_1m)
MODEL_TARIFFS_USD = {
    "2026": {
        "gemini-3.1-pro-preview": (1.25, 5.00),
        "gemini-3-flash-preview": (0.75, 3.75),
        "gemini-3.8-flash": (0.75, 3.75),
        "gemini-3.5-flash-lite": (0.30, 2.50),
        "gpt-4o": (2.50, 10.00),
        "gpt-4o-mini": (0.15, 0.60),
        "claude-sonnet-4-6": (3.00, 15.00),
        "claude-sonnet-5-5": (3.00, 15.00),
    },
    "2027": {
        "gemini-3.1-pro-preview": (2.50, 10.00),
        "gemini-3-flash-preview": (1.50, 7.50),
        "gemini-3.8-flash": (1.50, 7.50),
        "gemini-3.5-flash-lite": (0.30, 2.50),
        "gpt-4o": (2.50, 10.00),
        "gpt-4o-mini": (0.15, 0.60),
        "claude-sonnet-4-6": (3.00, 15.00),
        "claude-sonnet-5-5": (3.00, 15.00),
    },
}

LOG_TAB_NAME = "Token_Usage_Log"
LOG_HEADERS = [
    "Timestamp",
    "Date",
    "Key / Mode",
    "Model",
    "Execution Mode",
    "Subject",
    "Input Tokens",
    "Output Tokens",
    "Cached Tokens",
    "Total Tokens",
    "Tokens Saved (Det.)",
    "Cost (INR)",
    "Saved (INR)",
]


def mask_api_key(ai_provider: str, api_keys: Optional[Dict[str, str]]) -> str:
    if not ai_provider or ai_provider.startswith("Deterministic"):
        return "Deterministic Offline (₹0)"
    keys = api_keys or {}
    p_low = ai_provider.lower()
    raw = ""
    if "gemini" in p_low:
        raw = keys.get("gemini") or keys.get("GEMINI_API_KEY") or keys.get("GOOGLE_API_KEY") or ""
    elif "openai" in p_low or "gpt" in p_low:
        raw = keys.get("openai") or keys.get("OPENAI_API_KEY") or ""
    elif "anthropic" in p_low or "claude" in p_low:
        raw = keys.get("anthropic") or keys.get("ANTHROPIC_API_KEY") or ""
    raw = str(raw).strip()
    suffix = f"...{raw[-4:]}" if len(raw) >= 4 else "secrets"
    short_name = ai_provider.split("(")[0].strip()
    return f"{short_name} [{suffix}]"


def _compute_cost_inr(model_id: str, in_tok: int, out_tok: int, cache_tok: int = 0) -> float:
    era = "2027" if datetime.now().year >= 2027 else "2026"
    t_map = MODEL_TARIFFS_USD[era]
    in_r, out_r = t_map.get(model_id, (0.75, 3.75))
    billable_in = max(0, in_tok - cache_tok)
    usd = (billable_in * in_r + cache_tok * (in_r * 0.10) + out_tok * out_r) / 1_000_000.0
    return round(usd * USD_TO_INR, 4)


def _append_row_to_sheet(sheets_svc: Any, spreadsheet_id: str, row_vals: List[Any]) -> None:
    if not sheets_svc or not spreadsheet_id:
        return
    try:
        meta = sheets_svc.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
        existing = [s["properties"]["title"] for s in meta.get("sheets", [])]
        if LOG_TAB_NAME not in existing:
            sheets_svc.spreadsheets().batchUpdate(
                spreadsheetId=spreadsheet_id,
                body={"requests": [{"addSheet": {"properties": {"title": LOG_TAB_NAME}}}]},
            ).execute()
            sheets_svc.spreadsheets().values().update(
                spreadsheetId=spreadsheet_id,
                range=f"'{LOG_TAB_NAME}'!A1",
                valueInputOption="USER_ENTERED",
                body={"values": [LOG_HEADERS]},
            ).execute()
        sheets_svc.spreadsheets().values().append(
            spreadsheetId=spreadsheet_id,
            range=f"'{LOG_TAB_NAME}'!A1",
            valueInputOption="USER_ENTERED",
            insertDataOption="INSERT_ROWS",
            body={"values": [row_vals]},
        ).execute()
    except Exception:
        pass


def record_token_usage(
    ai_provider: str,
    api_keys: Optional[Dict[str, str]] = None,
    model_id: str = "",
    input_tokens: int = 0,
    output_tokens: int = 0,
    cached_tokens: int = 0,
    prompt_chars: int = 0,
    exec_mode: str = "",
    subject: str = "",
) -> Dict[str, Any]:
    ctx_mode = exec_mode or st.session_state.get("l5_active_exec_mode", "Standard Run")
    ctx_subj = subject or st.session_state.get("l5_active_subject", "General")
    is_det = not ai_provider or ai_provider.startswith("Deterministic")

    if is_det:
        in_tok, out_tok, cache_tok = 0, 0, 0
        saved_tok = max(1, int(prompt_chars) // 4)
        cost_inr = 0.0
        saved_inr = _compute_cost_inr("gemini-3.8-flash", saved_tok, max(250, saved_tok // 5), 0)
        m_label = "deterministic-offline"
    else:
        in_tok = int(input_tokens or 0)
        out_tok = int(output_tokens or 0)
        cache_tok = int(cached_tokens or 0)
        saved_tok, saved_inr = 0, 0.0
        m_label = model_id or ai_provider
        cost_inr = _compute_cost_inr(m_label, in_tok, out_tok, cache_tok)

    now_dt = datetime.now()
    rec = {
        "Timestamp": now_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "Date": now_dt.strftime("%Y-%m-%d"),
        "Key / Mode": mask_api_key(ai_provider, api_keys),
        "Model": m_label,
        "Execution Mode": ctx_mode,
        "Subject": ctx_subj,
        "Input Tokens": in_tok,
        "Output Tokens": out_tok,
        "Cached Tokens": cache_tok,
        "Total Tokens": in_tok + out_tok,
        "Tokens Saved (Det.)": saved_tok,
        "Cost (INR)": cost_inr,
        "Saved (INR)": saved_inr,
    }
    st.session_state.setdefault("token_usage_log", []).append(rec)

    sheets_svc = st.session_state.get("l5_sheets_svc")
    tracker_id = st.session_state.get("l5_tracker_id", "")
    if sheets_svc and tracker_id:
        _append_row_to_sheet(sheets_svc, tracker_id, [rec[h] for h in LOG_HEADERS])
    return rec


def load_sheet_token_logs(sheets_svc: Any, spreadsheet_id: str) -> List[Dict[str, Any]]:
    if not sheets_svc or not spreadsheet_id:
        return []
    try:
        vals = sheets_svc.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id,
            range=f"'{LOG_TAB_NAME}'!A1:M5000",
        ).execute().get("values", [])
        if len(vals) < 2:
            return []
        hdrs = vals[0]
        rows = []
        for r in vals[1:]:
            item = {hdrs[i]: (r[i] if i < len(r) else "") for i in range(len(hdrs))}
            for int_col in ("Input Tokens", "Output Tokens", "Cached Tokens", "Total Tokens", "Tokens Saved (Det.)"):
                try:
                    item[int_col] = int(float(item.get(int_col) or 0))
                except Exception:
                    item[int_col] = 0
            for flt_col in ("Cost (INR)", "Saved (INR)"):
                try:
                    item[flt_col] = float(item.get(flt_col) or 0.0)
                except Exception:
                    item[flt_col] = 0.0
            rows.append(item)
        return rows
    except Exception:
        return []


def render_token_analytics_panel(sheets_svc: Any = None, tracker_id: str = "") -> None:
    st.markdown("### Token Consumption & Cost Analytics (Multi-Key & Deterministic Tracker)")
    col_src, col_refresh = st.columns([3, 1])
    with col_src:
        data_scope = st.radio(
            "Telemetry Source",
            ["Current Session (Live)", "All Team Runs (Google Sheet History)"],
            horizontal=True,
            key="l5_telemetry_scope",
        )
    with col_refresh:
        if st.button("Refresh Usage Charts", key="l5_refresh_telemetry", use_container_width=True):
            st.session_state.pop("l5_sheet_token_cache", None)

    if data_scope.startswith("All Team") and sheets_svc and tracker_id:
        if "l5_sheet_token_cache" not in st.session_state:
            st.session_state["l5_sheet_token_cache"] = load_sheet_token_logs(sheets_svc, tracker_id)
        logs = st.session_state.get("l5_sheet_token_cache") or st.session_state.get("token_usage_log", [])
    else:
        logs = st.session_state.get("token_usage_log", [])

    if not logs:
        st.info("No token telemetry recorded yet. Run any batch or single remediation (LLM or Deterministic) to see live token & cost graphs.")
        return

    df = pd.DataFrame(logs)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Tokens Used", f"{int(df['Total Tokens'].sum()):,}")
    k2.metric("Total Spend (INR)", f"₹{df['Cost (INR)'].sum():,.2f}")
    k3.metric("Tokens Saved (Deterministic)", f"{int(df['Tokens Saved (Det.)'].sum()):,}")
    k4.metric("Est. INR Saved", f"₹{df['Saved (INR)'].sum():,.2f}")

    c_left, c_right = st.columns(2)
    with c_left:
        by_key = df.groupby("Key / Mode", as_index=False)[["Input Tokens", "Output Tokens", "Tokens Saved (Det.)"]].sum()
        fig_key = px.bar(
            by_key,
            x="Key / Mode",
            y=["Input Tokens", "Output Tokens", "Tokens Saved (Det.)"],
            title="Tokens Consumed vs. Saved by API Key & Deterministic Mode",
            barmode="stack",
        )
        fig_key.update_layout(legend_title_text="Token Type", xaxis_title="", yaxis_title="Tokens")
        st.plotly_chart(fig_key, use_container_width=True)

    with c_right:
        by_mode = df.groupby("Execution Mode", as_index=False)[["Total Tokens", "Cost (INR)"]].sum()
        fig_mode = px.bar(
            by_mode,
            x="Execution Mode",
            y="Cost (INR)",
            color="Execution Mode",
            title="INR Expense by Execution Mode (Split Savings Check)",
            text_auto=".2f",
        )
        fig_mode.update_layout(showlegend=False, xaxis_title="", yaxis_title="Spend (INR)")
        st.plotly_chart(fig_mode, use_container_width=True)

    c_b1, c_b2 = st.columns(2)
    with c_b1:
        by_day = df.groupby(["Date", "Key / Mode"], as_index=False)["Total Tokens"].sum()
        fig_day = px.line(
            by_day,
            x="Date",
            y="Total Tokens",
            color="Key / Mode",
            markers=True,
            title="Daily Token Burn by Key / Mode",
        )
        st.plotly_chart(fig_day, use_container_width=True)

    with c_b2:
        by_subj = df.groupby("Subject", as_index=False)[["Total Tokens", "Cost (INR)"]].sum().sort_values("Total Tokens", ascending=False).head(10)
        fig_subj = px.bar(
            by_subj,
            x="Total Tokens",
            y="Subject",
            orientation="h",
            title="Top Subjects by Token Consumption",
            text_auto=True,
        )
        st.plotly_chart(fig_subj, use_container_width=True)

    with st.expander("View Raw Token Audit Log Table"):
        st.dataframe(df.iloc[::-1], use_container_width=True)
