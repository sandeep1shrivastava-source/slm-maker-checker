import streamlit as st
from services.llm_client import run_maker_generation, run_stage_3_audits
from services.deterministic_qa import run_pre_checks
from services.report_generator import build_audit_excel
from services.docx_handler import extract_text_from_docx, generate_slm_docx
from services.prompt_auditor import run_deep_prompt_audit

st.set_page_config(page_title="Academic Content Maker-Checker Hub", layout="wide")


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

st.title("University Academic Content Maker–Checker Hub")
st.caption("Automated Authoring, Pedagogical QA, and Deep Prompt Compliance Auditing")

if "stage" not in st.session_state:
    st.session_state.stage = "INPUT"
if "draft_text" not in st.session_state:
    st.session_state.draft_text = ""
if "audit_results" not in st.session_state:
    st.session_state.audit_results = None
if "prompt_results" not in st.session_state:
    st.session_state.prompt_results = None

# ==========================================
# SIDEBAR CONFIGURATION (INCLUDES EMAIL TAG)
# ==========================================
st.sidebar.header("Operator & Access")
operator_email = st.sidebar.text_input("Assigned User Email", value="sandeep@university.edu")
assigned_role = st.sidebar.selectbox("Active Workflow Role", ["Lead Reviewer (Full Access)", "Maker (Author)", "Checker (Auditor)"])

st.sidebar.divider()
st.sidebar.header("Institutional Details")
university_name = st.sidebar.text_input("Name of the University", value="State Open University")
program_name = st.sidebar.text_input("Program / Discipline", value="Master of Business Administration (MBA)")

st.sidebar.header("Workflow Settings")
deliverable_type = st.sidebar.selectbox("Deliverable Format", ["Self-Learning Material (SLM)", "Question Bank (QB)"])
academic_level = st.sidebar.selectbox("Academic Level", ["Postgraduate (PG)", "Undergraduate (UG)"])

app_metadata = {
    "university_name": university_name,
    "program_name": program_name,
    "deliverable_type": deliverable_type,
    "academic_level": academic_level,
    "operator_email": operator_email,
    "assigned_role": assigned_role
}

# ==========================================
# INPUT SECTION (EXISTING WORKING CODE)
# ==========================================
col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Syllabus Input")
    uploaded_syllabus = st.file_uploader("Upload Syllabus (.docx or .txt)", type=["docx", "txt"], key="syl_file")
    syl_text_input = st.text_area("Or Paste Syllabus Manually", height=150, placeholder="Paste topics or syllabus list here...")
    
    if uploaded_syllabus:
        if uploaded_syllabus.name.endswith(".docx"):
            syllabus_data = extract_text_from_docx(uploaded_syllabus.read())
        else:
            syllabus_data = uploaded_syllabus.read().decode("utf-8")
        st.success(f"Loaded syllabus from {uploaded_syllabus.name}")
    else:
        syllabus_data = syl_text_input

with col2:
    st.subheader("2. Reference Materials")
    uploaded_ref = st.file_uploader("Upload Prescribed References (.docx or .txt)", type=["docx", "txt"], key="ref_file")
    ref_text_input = st.text_area("Or Paste References Manually", height=150, placeholder="Paste textbook extracts or authorized notes...")
    
    if uploaded_ref:
        if uploaded_ref.name.endswith(".docx"):
            reference_data = extract_text_from_docx(uploaded_ref.read())
        else:
            reference_data = uploaded_ref.read().decode("utf-8")
        st.success(f"Loaded references from {uploaded_ref.name}")
    else:
        reference_data = ref_text_input

st.divider()

# ==========================================
# ACTION BUTTONS: STEP 1, STEP 2, AND STEP 3
# ==========================================
b_col1, b_col2, b_col3 = st.columns(3)

with b_col1:
    if st.button("Step 1: Run AI Maker (Draft Content)", type="primary", use_container_width=True):
        if not syllabus_data.strip() or not reference_data.strip():
            st.error("Please supply both syllabus and reference sources.")
        else:
            with st.spinner(f"Authoring {deliverable_type}..."):
                try:
                    st.session_state.draft_text = run_maker_generation(syllabus_data, reference_data, academic_level)
                    st.session_state.stage = "DRAFT_READY"
                    st.session_state.audit_results = None
                    st.session_state.prompt_results = None
                    st.rerun()
                except Exception as err:
                    st.error(f"Generation Failed: {err}")

with b_col2:
    if st.button("Step 2: Run Stage 2 & 3 Quality Audits", use_container_width=True, disabled=(st.session_state.draft_text == "")):
        with st.spinner("Executing Deterministic Pre-checks and Academic Auditing..."):
            try:
                qa_res = run_pre_checks(st.session_state.draft_text)
                if not qa_res["passed"]:
                    st.warning(f"Deterministic QA Flags: {qa_res['flags']}")

                audit_res = run_stage_3_audits(st.session_state.draft_text, syllabus_data, reference_data)
                st.session_state.audit_results = audit_res
                st.session_state.stage = "AUDITED"
                st.rerun()
            except Exception as err:
                st.error(f"Audit Failed: {err}")

with b_col3:
    if st.button("Step 3: Run Deep Prompt Checking", use_container_width=True, disabled=(st.session_state.draft_text == "")):
        with st.spinner("Analyzing Prompt Adherence, Negative Constraints, and Schemas..."):
            try:
                p_res = run_deep_prompt_audit(st.session_state.draft_text, deliverable_type)
                st.session_state.prompt_results = p_res
                st.rerun()
            except Exception as err:
                st.error(f"Prompt Audit Failed: {err}")

# ==========================================
# STEP 1: OUTPUT & MAKER DOCX DOWNLOAD
# ==========================================
if st.session_state.draft_text:
    st.subheader(f"Generated {deliverable_type} Output")
    with st.expander("Preview Content in Markdown", expanded=False):
        st.markdown(st.session_state.draft_text)

    maker_docx_bytes = generate_slm_docx(
        title=f"{deliverable_type} Unit Manuscript",
        content_markdown=st.session_state.draft_text,
        metadata=app_metadata
    )
    st.download_button(
        label=f"Download {deliverable_type} Manuscript (.docx)",
        data=maker_docx_bytes,
        file_name=f"{university_name.replace(' ', '_')}_{deliverable_type.replace(' ', '_')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

# ==========================================
# STEP 2: CHECKER AUDIT DOSSIER
# ==========================================
if st.session_state.audit_results:
    res = st.session_state.audit_results
    st.divider()
    st.subheader("Stage 2: Independent Academic Quality Audit")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Final Gate Decision", res["decision"])
    m2.metric("Weighted Quality Score", f"{res['score']:.1f}%")
    m3.metric("Syllabus Coverage", f"{res['coverage_pct']:.1f}%")
    m4.metric("Audited By", operator_email)

    tab_err, tab_syl, tab_prompt = st.tabs(["Error Register", "Syllabus Matrix", "Standard Prompt Logs"])
    with tab_err:
        st.dataframe(res["error_register"], use_container_width=True)
    with tab_syl:
        st.dataframe(res["syllabus_mapping"], use_container_width=True)
    with tab_prompt:
        st.dataframe(res["prompt_adherence_logs"], use_container_width=True)

    excel_bytes = build_audit_excel(res, metadata=app_metadata)
    st.download_button(
        label="Download Comprehensive Checker Audit Report (.xlsx)",
        data=excel_bytes,
        file_name=f"{university_name.replace(' ', '_')}_Quality_Audit_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

# ==========================================
# STEP 3: DEEP PROMPT AUDIT FINDINGS
# ==========================================
if st.session_state.prompt_results:
    p_data = st.session_state.prompt_results
    st.divider()
    st.subheader("Stage 3: Deep Prompt Compliance & Constraint Verification")

    pm1, pm2, pm3 = st.columns(3)
    pm1.metric("Prompt Compliance Score", f"{p_data.get('prompt_score', 0):.1f}%")
    pm2.metric("Compliance Status", p_data.get("status", "COMPLIANT"))
    pm3.metric("Negative Constraint Violations", p_data.get("negative_constraint_violations", 0))

    st.dataframe(p_data.get("checks", []), use_container_width=True)
    st.info(f"**Structural Drift Assessment:** {p_data.get('drift_notes', 'Adhered to target guidelines.')}")