import json, tempfile
from dataclasses import asdict
from pathlib import Path
import streamlit as st
from offline_slm_auditor import run_deterministic_audit, export_qa_docx

st.set_page_config(page_title="Zero-Key SLM Pre-Audit Gate", layout="wide")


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

st.title("Zero-Key Deterministic SLM Pre-Audit and Remediation Gate")
st.caption("Offline 12-Parameter UGC Rubric Audit and Original-vs-Updated Diff Verification (No API Keys Required)")

col1, col2, col3 = st.columns([2, 2, 1])
with col1:
    target_file = st.file_uploader("Target Manuscript (.docx)", type=["docx"])
with col2:
    base_file = st.file_uploader("Optional Original Baseline (.docx) for Remediation Diff", type=["docx"])
with col3:
    exp_chapters = st.number_input("Expected Chapters", min_value=1, max_value=20, value=3)

if target_file and st.button("Run Zero-Key Deterministic Audit", type="primary"):
    with tempfile.TemporaryDirectory() as tmp:
        t_path = Path(tmp) / target_file.name
        t_path.write_bytes(target_file.getvalue())
        b_path = None
        if base_file:
            b_path = Path(tmp) / f"base_{base_file.name}"
            b_path.write_bytes(base_file.getvalue())
        rep = run_deterministic_audit(t_path, b_path, int(exp_chapters))
        out_docx = Path(tmp) / f"QA_Report_{t_path.stem}.docx"
        export_qa_docx(rep, out_docx)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Overall Score", f"{rep.overall_score}%")
        m2.metric("Verdict", rep.verdict)
        m3.metric("Body Delta", f"{rep.body_change_pct}%")
        m4.metric("Tables / Images", f"{rep.stats['table_count']} / {rep.stats['image_count']}")

        if rep.critical_flags:
            for f in rep.critical_flags:
                st.error(f)
        else:
            st.success(rep.remediation_status)

        st.subheader("UGC 12-Parameter Rubric Breakdown")
        st.table([{"#": p.number, "Dimension": p.dimension, "Score": f"{p.score}/{p.max_score}", "Findings": " ".join(p.findings)} for p in rep.parameters])

        c_dl1, c_dl2 = st.columns(2)
        c_dl1.download_button("Download QA Report (.docx)", data=out_docx.read_bytes(), file_name=out_docx.name)
        c_dl2.download_button("Download Audit JSON (.json)", data=json.dumps(asdict(rep), indent=2), file_name=f"QA_{t_path.stem}.json")