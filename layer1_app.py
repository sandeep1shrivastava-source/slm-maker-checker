import streamlit as st
from layer3_auth import require_team_auth
from layer5_cloud import get_layer5_gcp_services, extract_drive_id
from layer1_script_maker import render_script_maker_ui

# ==============================================================================
# LAYER-1 CONTENT & SCRIPT MAKER PORTAL (PRE-AUDIT GENERATION WORKBENCH)
# ==============================================================================

st.session_state["_app_layer_mode"] = "l1"
st.set_page_config(
    page_title="Layer-1 Maker Workbench: Syllabus to UGC-DEB / SWAYAM Content",
    page_icon="Studio",
    layout="wide",
    initial_sidebar_state="expanded",
)





if not require_team_auth():
    st.stop()

active_user = st.session_state.get("layer3_auth_user", "Layer-1 Creator")

with st.sidebar:
    st.markdown("### Layer-1 Maker Pipeline")
    st.info(
        "**Workflow Stage 1 (Pre-Audit):**\n"
        "1. Generate assets from Syllabus in **Layer-1 Maker**\n"
        "2. Run compliance check in **Layer-4 QA Auditor**\n"
        "3. Remediate flagged items in **Layer-5 Studio**"
    )
    st.markdown("---")
    st.markdown("### Gemini Engine Settings")
    model_choice = st.selectbox(
        "Gemini Model",
        options=["gemini-3.8-flash", "gemini-2.5-flash", "gemini-2.5-pro", "gemini-3.1-pro-preview"],
        index=0,
        key="l1_model_choice",
    )
    default_drive_url = st.text_input(
        "Default Root Google Drive Folder URL",
        placeholder="https://drive.google.com/drive/folders/...",
        key="l1_default_drive",
    )
    _ = extract_drive_id(default_drive_url)

st.markdown("# Layer-1 Content & Video Script Maker Portal")
st.caption(
    f"Signed in as **{active_user}** | Pre-Audit Asset Generation (UGC-DEB / SWAYAM Compliant) | "
    "Outputs sync directly to Master Tracker Google Sheet for Layer-4 QA Audit"
)

drive_svc, sheets_svc, google_email, gcp_msg, oauth_url = get_layer5_gcp_services()
if drive_svc is not None:
    st.success(
        f"Google Drive & Master Tracker Connected ({google_email}) — supportsAllDrives=True active"
    )
else:
    c_g1, c_g2 = st.columns([3, 1])
    c_g1.info(f"Google OAuth Required for Master Tracker Sync: {gcp_msg}")
    if oauth_url:
        c_g2.link_button(
            "Sign In with Google (Drive & Sheets)",
            url=oauth_url,
            type="primary",
            use_container_width=True,
        )

gemini_api_key = str(st.secrets.get("GEMINI_API_KEY") or st.secrets.get("GOOGLE_API_KEY") or (st.secrets.get("api_keys", {}) or {}).get("gemini") or "").strip()

(
    tab_scripts,
    tab_slm_chapters,
    tab_pptx,
    tab_case_faq,
    tab_qb,
) = st.tabs([
    "1A. Video Scripts (TP + SR)",
    "1B. Core SLM Chapters (Coming Next)",
    "1C. Lecture PPTX Decks (Coming Next)",
    "1D. Case Studies & FAQs (Coming Next)",
    "1E. MCQ & Subjective Question Banks (Coming Next)",
])

with tab_scripts:
    import subprocess
try:
    _rev = subprocess.check_output(["git", "rev-parse", "--short", "HEAD"], stderr=subprocess.DEVNULL).decode().strip()
except Exception:
    _rev = "unknown"
st.sidebar.caption(f"Live Build: `{_rev}`")
render_script_maker_ui(
        gemini_api_key=gemini_api_key,
        model_name=model_choice,
        drive_svc=drive_svc,
        sheets_svc=sheets_svc,
        default_drive_folder=default_drive_url,
    )

with tab_slm_chapters:
    st.info("Phase-1B Core SLM Chapter Maker (UGC-DEB Four-Quadrant e-Content) — ready to wire next.")

with tab_pptx:
    st.info("Phase-1C Lecture PPTX Slide Deck Maker — ready to wire next.")

with tab_case_faq:
    st.info("Phase-1D Indian Case Studies & Unit FAQs Generator — ready to wire next.")

with tab_qb:
    st.info("Phase-1E Bloom's Taxonomy MCQ & Subjective Question Bank Generator — ready to wire next.")