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



# ==============================================================================
# STAGE 0 (TOP OF PIPELINE): SYLLABUS VS. SUBJECT STRUCTURE VERIFICATION GATE
# ==============================================================================
def _render_layer0_stage0_gate():
    try:
        import layer0_structure_verifier as _l0_ver
    except Exception as _imp_err:
        st.warning(f"Layer 0 module load notice: {_imp_err}")
        return

    def _extract_pdf_text(uploaded_pdf) -> str:
        raw = uploaded_pdf.getvalue()
        for mod_name in ("pypdf", "PyPDF2"):
            try:
                import io
                mod = __import__(mod_name)
                rdr = mod.PdfReader(io.BytesIO(raw))
                return "\n".join((pg.extract_text() or "") for pg in rdr.pages)
            except Exception:
                pass
        try:
            import io, pdfplumber
            with pdfplumber.open(io.BytesIO(raw)) as pdf:
                return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
        except Exception:
            raise RuntimeError("No PDF reader library (pypdf / PyPDF2 / pdfplumber) installed.")

    with st.expander("Stage 0: Structure vs. Syllabus Review Gate (Run Before Manuscript Audit)", expanded=True):
        st.info(
            "Pipeline Sequence: **Stage 0 (Structure Review)** → **Stage 1 (Layer 4 Audit 1)** → "
            "**Stage 2 (Layer 5 Remediation)** → **Stage 3 (Layer 4 Audit 2)**"
        )
        c_l0_1, c_l0_2 = st.columns(2)
        with c_l0_1:
            l0_syl_file = st.file_uploader(
                "1. Upload Official University Syllabus (.pdf)", type=["pdf"], key="l0_top_syllabus_pdf"
            )
        with c_l0_2:
            l0_struct_file = st.file_uploader(
                "2. Upload Content Team Structure (.docx)", type=["docx"], key="l0_top_structure_docx"
            )

        l0_subj_input = st.text_input(
            "Subject Name (optional — auto-detected from Structure filename if left blank)",
            value="",
            key="l0_top_subject_name",
        )

        if l0_syl_file is not None and l0_struct_file is not None:
            if st.button("Verify Structure Against Syllabus (Stage 0)", key="l0_top_run_btn", type="primary"):
                with st.spinner("Verifying Subject Structure against Syllabus rules..."):
                    syl_text = _extract_pdf_text(l0_syl_file)
                    subj_name = l0_subj_input.strip()
                    if not subj_name:
                        subj_name = (
                            l0_struct_file.name.rsplit(".", 1)[0]
                            .replace("Units & Structure", "")
                            .replace("Units and Structure", "")
                            .strip(" -_")
                        )
                    struct_bytes = l0_struct_file.getvalue()
                    syl_meta = _l0_ver.extract_course_from_syllabus_text(syl_text, subj_name)
                    audit_res = _l0_ver.verify_structure_against_syllabus(syl_meta, struct_bytes)
                    st.session_state["l0_last_audit"] = audit_res
                    st.session_state["l0_last_struct_bytes"] = struct_bytes
                    st.session_state["l0_last_struct_name"] = l0_struct_file.name

        if "l0_last_audit" in st.session_state:
            res = st.session_state["l0_last_audit"]
            if res["status"].startswith("APPROVED"):
                st.success(f"Stage 0 Gate Passed: {res['status']} — {res['subject']} (Ready for SLM Authoring & Layer 4 Audit)")
            else:
                st.warning(f"Stage 0 Gate Flagged: {res['status']} — {res['subject']}")

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Assigned Credits", res["credits"])
            m2.metric("Unit Count", f"{res['actual_units']} / {res['expected_units']}")
            m3.metric("Syllabus Topic Coverage", f"{res['topic_coverage_pct']}%")
            m4.metric("Emoji Hits", res["emoji_count"])

            if res["missing_topics"]:
                st.error(f"Omitted Syllabus Topics ({len(res['missing_topics'])}):")
                for t in res["missing_topics"]:
                    st.write(f"- {t}")

            if res["missing_self_study"]:
                st.error(f"Omitted Self-Study Topics ({len(res['missing_self_study'])}):")
                for s in res["missing_self_study"]:
                    st.write(f"- {s}")

            if res["leaked_self_study_labels"]:
                st.warning(
                    f"Explicit 'Self-Study / Self-Learning Topic' labels detected ({len(res['leaked_self_study_labels'])}) — "
                    "must be included as regular topics without the label:"
                )
                for lbl in res["leaked_self_study_labels"]:
                    st.write(f"- {lbl}")

            if res["sequence_violations"]:
                st.warning(f"Sequence Order Mismatches ({len(res['sequence_violations'])}):")
                for sv in res["sequence_violations"]:
                    st.write(f"- {sv}")

            if res["schema_gaps"]:
                st.info(f"Unit Schema / 5-LO Checks ({len(res['schema_gaps'])}):")
                for sg in res["schema_gaps"][:15]:
                    st.write(f"- {sg}")

            reconciled_bytes = _l0_ver.build_reconciled_structure_bytes(
                st.session_state["l0_last_struct_bytes"], res
            )
            st.download_button(
                label="Download Reconciled / Cleaned Structure (.docx)",
                data=reconciled_bytes,
                file_name=f"Verified_{st.session_state['l0_last_struct_name']}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="l0_top_dl_btn",
            )
    st.markdown("---")

_render_layer0_stage0_gate()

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