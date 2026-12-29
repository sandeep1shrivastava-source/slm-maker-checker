import re
import json, tempfile
from dataclasses import asdict
from pathlib import Path
import streamlit as st
from offline_slm_auditor import run_deterministic_audit, export_qa_docx

st.set_page_config(page_title="Zero-Key SLM Pre-Audit Gate", layout="wide")




st.session_state["_stage0_rendered_in_current_script_run"] = False


# ==============================================================================
# STAGE 0: SYLLABUS VS. SUBJECT STRUCTURE VERIFICATION GATE (SINGLE INSTANCE)
# ==============================================================================
if not st.session_state.get("_stage0_rendered_in_current_script_run", False):
    st.session_state["_stage0_rendered_in_current_script_run"] = True
    try:
        import layer0_structure_verifier as _l0_ver
    except Exception as _l0_imp_err:
        st.error(f"Stage 0 Module Load Error: {_l0_imp_err}")
        _l0_ver = None

    if _l0_ver is not None:
        with st.expander("Stage 0: Structure vs. Syllabus Review Gate (Run Before Manuscript Audit)", expanded=True):
            st.info(
                "Pipeline Sequence: **Stage 0 (Structure Review)** → **Stage 1 (Layer 4 Audit 1)** → "
                "**Stage 2 (Layer 5 Remediation)** → **Stage 3 (Layer 4 Audit 2)** | "
                "Supported Formats: **PDF, DOC/DOCX, TXT, Excel (XLSX/XLS), CSV, Google Drive/Docs/Sheets**"
            )
            l0_mode = st.radio(
                "Select Stage 0 Input Source:",
                ["Google Drive / Docs / Sheets Link", "Direct File Upload (PDF / DOC / TXT / Excel / CSV)"],
                horizontal=True,
                key="auditor_app_s0_src_mode_v3",
            )

            l0_syl_bytes, l0_syl_name = None, ""
            l0_struct_bytes, l0_struct_name = None, ""

            if l0_mode == "Google Drive / Docs / Sheets Link":
                c_u1, c_u2 = st.columns(2)
                with c_u1:
                    l0_syl_url = st.text_input(
                        "1. Paste Syllabus URL (Drive PDF / Doc / Sheet / CSV / TXT)",
                        placeholder="https://drive.google.com/file/d/... or https://docs.google.com/...",
                        key="auditor_app_s0_syl_url_v3",
                    )
                with c_u2:
                    l0_struct_url = st.text_input(
                        "2. Paste Structure URL (Google Doc / Sheet / Drive File)",
                        placeholder="https://docs.google.com/document/d/... or https://docs.google.com/spreadsheets/d/...",
                        key="auditor_app_s0_doc_url_v3",
                    )
            else:
                c_l0_1, c_l0_2 = st.columns(2)
                with c_l0_1:
                    l0_syl_file = st.file_uploader(
                        "1. Upload Official Syllabus (PDF / DOC / DOCX / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="auditor_app_s0_syl_file_v3",
                    )
                    if l0_syl_file is not None:
                        l0_syl_bytes, l0_syl_name = l0_syl_file.getvalue(), l0_syl_file.name
                with c_l0_2:
                    l0_struct_file = st.file_uploader(
                        "2. Upload Content Team Structure (DOCX / DOC / PDF / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="auditor_app_s0_doc_file_v3",
                    )
                    if l0_struct_file is not None:
                        l0_struct_bytes, l0_struct_name = l0_struct_file.getvalue(), l0_struct_file.name

            l0_subj_input = st.text_input(
                "Subject Name (optional — auto-detected from Structure filename if left blank)",
                value="",
                key="auditor_app_s0_subj_v3",
            )

            if st.button("Verify Structure Against Syllabus (Stage 0)", key="auditor_app_s0_btn_v3", type="primary"):
                try:
                    with st.spinner("Fetching files and verifying Subject Structure against Syllabus..."):
                        if l0_mode == "Google Drive / Docs / Sheets Link":
                            if not l0_syl_url.strip() or not l0_struct_url.strip():
                                st.warning("Please paste both the Syllabus URL and the Structure URL.")
                                st.stop()
                            l0_syl_bytes, l0_syl_name, _ = _l0_ver.fetch_drive_file_bytes(l0_syl_url.strip())
                            l0_struct_bytes, l0_struct_name, _ = _l0_ver.fetch_drive_file_bytes(l0_struct_url.strip())
                        else:
                            if l0_syl_bytes is None or l0_struct_bytes is None:
                                st.warning("Please upload both the Syllabus file and the Structure file.")
                                st.stop()

                        syl_text = _l0_ver.extract_universal_text(l0_syl_bytes, l0_syl_name)
                        norm_struct_docx = _l0_ver.ensure_structure_docx_bytes(l0_struct_bytes, l0_struct_name)

                        subj_name = l0_subj_input.strip()
                        if not subj_name:
                            subj_name = (
                                l0_struct_name.rsplit(".", 1)[0]
                                .replace("Units & Structure", "")
                                .replace("Units and Structure", "")
                                .strip(" -_")
                            )
                        syl_meta = _l0_ver.extract_course_from_syllabus_text(syl_text, subj_name)
                        audit_res = _l0_ver.verify_structure_against_syllabus(syl_meta, norm_struct_docx)
                        st.session_state["l0_last_audit"] = audit_res
                        st.session_state["l0_last_struct_bytes"] = norm_struct_docx
                        st.session_state["l0_last_struct_name"] = l0_struct_name
                except Exception as _run_err:
                    st.error(f"Stage 0 Verification Error: {_run_err}")

            if "l0_last_audit" in st.session_state:
                res = st.session_state["l0_last_audit"]
                if res["status"].startswith("APPROVED"):
                    st.success(f"Stage 0 Gate Passed: {res['status']} — {res['subject']}")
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
                        f"Explicit 'Self-Study / Self-Learning Topic' labels detected ({len(res['leaked_self_study_labels'])}):"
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
                base_dl = st.session_state["l0_last_struct_name"].rsplit(".", 1)[0] + ".docx"
                st.download_button(
                    label="Download Reconciled / Cleaned Structure (.docx)",
                    data=reconciled_bytes,
                    file_name=f"Verified_{base_dl}",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="auditor_app_s0_dl_v3",
                )


# === STAGE 0 BATCH MULTI-FILE UI (AUTO-PATCH) ===
def _render_stage0_batch_ui_auditor():
    import streamlit as _st
    try:
        import layer0_structure_verifier as _l0_b
    except Exception as _e:
        _st.error(f"Stage 0 Batch Module Error: {_e}")
        return

    with _st.expander("Stage 0 (Batch Mode): Map Multiple Subject Structures vs. Master Syllabus PDF", expanded=False):
        _st.caption("Upload 1 Master Program Syllabus PDF and any number of Subject Structure .docx files (12+ subjects supported).")
        _mc1, _mc2, _mc3 = _st.columns(3)
        _univ_name = _mc1.text_input("University Name", placeholder="e.g., DY Patil", key="auditor_s0_batch_univ")
        _prog_name = _mc2.text_input("Program / Semester", placeholder="e.g., MBA Sem 2", key="auditor_s0_batch_prog")
        _batch_name = _mc3.text_input("Batch", placeholder="e.g., July 2026", key="auditor_s0_batch_batch")
        _title_parts = [x.strip() for x in [_univ_name, _prog_name, _batch_name] if x.strip()]
        _report_title = " — ".join(_title_parts) + " Syllabus & Structure Mapping Report" if _title_parts else "Batch Syllabus & Structure Mapping Report"
        import re as _re_fn
        _slug = _re_fn.sub(r"[^A-Za-z0-9]+", "_", "_".join(_title_parts)).strip("_")
        _base_fname = f"{_slug}_Mapping_Report" if _slug else "Stage0_Batch_Mapping_Report"
        _syl_up = _st.file_uploader(
            "1. Upload Master Program Syllabus (PDF / DOCX)",
            type=["pdf", "docx"],
            key="auditor_s0_batch_syl",
        )
        _str_ups = _st.file_uploader(
            "2. Upload Subject Structure Files (Multiple .docx)",
            type=["docx", "doc", "pdf", "xlsx", "xls", "txt"],
            accept_multiple_files=True,
            key="auditor_s0_batch_structs",
        )
        if _st.button("Run Batch Stage 0 Mapping", key="auditor_s0_batch_btn", type="primary"):
            if not _syl_up or not _str_ups:
                _st.warning("Please upload both the Master Syllabus file and at least one Subject Structure .docx file.")
            else:
                with _st.spinner(f"Mapping {len(_str_ups)} structure file(s) against syllabus..."):
                    _syl_text = _l0_b.extract_universal_text(_syl_up.getvalue(), _syl_up.name)
                    _struct_list = [(f.name, f.getvalue()) for f in _str_ups]
                    _res = _l0_b.verify_batch_structures(_syl_text, _struct_list)
                    _st.session_state["auditor_s0_batch_res"] = _res
                    _st.session_state["auditor_s0_batch_fname"] = _base_fname
                    _st.session_state["auditor_s0_batch_xlsx"] = _l0_b.build_batch_mapping_excel(_res)
                    _st.session_state["auditor_s0_batch_docx"] = _l0_b.build_batch_mapping_docx(_res, program_title=_report_title)
                    _st.session_state["auditor_s0_batch_pdf"] = _l0_b.build_batch_mapping_pdf(_res, program_title=_report_title)

        _bres = _st.session_state.get("auditor_s0_batch_res")
        _bxlsx = _st.session_state.get("auditor_s0_batch_xlsx")
        if _bres and _bxlsx:
            import pandas as _pd_b
            _st.success(f"Indexed {_bres['courses_indexed']} course(s) | Mapped {len(_bres['summary_rows'])} structure file(s).")
            _st.dataframe(_pd_b.DataFrame(_bres["summary_rows"]), use_container_width=True)
            _st.download_button(
                "Download Tracker Excel Report (Stage0_Batch_Mapping_Report.xlsx)",
                data=_bxlsx,
                file_name=f"{_st.session_state.get('auditor_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="auditor_s0_batch_dl",
            )
            _bdocx = _st.session_state.get("auditor_s0_batch_docx")
            if _bdocx:
                _st.download_button(
                    "Download Formatted Mapping Report (Stage0_Batch_Mapping_Report.docx)",
                    data=_bdocx,
                    file_name=f"{_st.session_state.get('auditor_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="auditor_s0_batch_docx_dl",
                )
            _bpdf = _st.session_state.get("auditor_s0_batch_pdf")
            if _bpdf:
                _st.download_button(
                    "Download Non-Editable PDF Report (Stage0_Batch_Mapping_Report.pdf)",
                    data=_bpdf,
                    file_name=f"{_st.session_state.get('auditor_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.pdf",
                    mime="application/pdf",
                    key="auditor_s0_batch_pdf_dl",
                )

        st.markdown("---")


_render_stage0_batch_ui_auditor()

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

# ==============================================================================
# STAGE 0: SYLLABUS VS. SUBJECT STRUCTURE VERIFICATION GATE (ISOLATED)
# ==============================================================================
if __name__ == "__main__":
    try:
        import layer0_structure_verifier as _l0_ver

        with st.expander("Stage 0: Structure vs. Syllabus Review Gate (Run Before Manuscript Audit)", expanded=False):
            st.info(
                "Pipeline Sequence: **Stage 0 (Structure Review)** → **Stage 1 (Layer 4 Audit 1)** → "
                "**Stage 2 (Layer 5 Remediation)** → **Stage 3 (Layer 4 Audit 2)** | "
                "Supported Formats: **PDF, DOC/DOCX, TXT, Excel (XLSX/XLS), CSV, Google Drive/Docs/Sheets**"
            )
            l0_mode = st.radio(
                "Select Stage 0 Input Source:",
                ["Google Drive / Docs / Sheets Link", "Direct File Upload (PDF / DOC / TXT / Excel / CSV)"],
                horizontal=True,
                key="auditor_app_s0_src_mode",
            )

            l0_syl_bytes, l0_syl_name = None, ""
            l0_struct_bytes, l0_struct_name = None, ""

            if l0_mode == "Google Drive / Docs / Sheets Link":
                c_u1, c_u2 = st.columns(2)
                with c_u1:
                    l0_syl_url = st.text_input(
                        "1. Paste Syllabus URL (Drive PDF / Doc / Sheet / CSV / TXT)",
                        placeholder="https://drive.google.com/file/d/... or https://docs.google.com/...",
                        key="auditor_app_s0_syl_url",
                    )
                with c_u2:
                    l0_struct_url = st.text_input(
                        "2. Paste Structure URL (Google Doc / Sheet / Drive File)",
                        placeholder="https://docs.google.com/document/d/... or https://docs.google.com/spreadsheets/d/...",
                        key="auditor_app_s0_doc_url",
                    )
            else:
                c_l0_1, c_l0_2 = st.columns(2)
                with c_l0_1:
                    l0_syl_file = st.file_uploader(
                        "1. Upload Official Syllabus (PDF / DOC / DOCX / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="auditor_app_s0_syl",
                    )
                    if l0_syl_file is not None:
                        l0_syl_bytes, l0_syl_name = l0_syl_file.getvalue(), l0_syl_file.name
                with c_l0_2:
                    l0_struct_file = st.file_uploader(
                        "2. Upload Content Team Structure (DOCX / DOC / PDF / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="auditor_app_s0_doc",
                    )
                    if l0_struct_file is not None:
                        l0_struct_bytes, l0_struct_name = l0_struct_file.getvalue(), l0_struct_file.name

            l0_subj_input = st.text_input(
                "Subject Name (optional — auto-detected from Structure filename if left blank)",
                value="",
                key="auditor_app_s0_subj",
            )

            if st.button("Verify Structure Against Syllabus (Stage 0)", key="auditor_app_s0_btn", type="primary"):
                try:
                    with st.spinner("Fetching files and verifying Subject Structure against Syllabus..."):
                        if l0_mode == "Google Drive / Docs / Sheets Link":
                            if not l0_syl_url.strip() or not l0_struct_url.strip():
                                st.warning("Please paste both the Syllabus URL and the Structure URL.")
                                st.stop()
                            l0_syl_bytes, l0_syl_name, _ = _l0_ver.fetch_drive_file_bytes(l0_syl_url.strip())
                            l0_struct_bytes, l0_struct_name, _ = _l0_ver.fetch_drive_file_bytes(l0_struct_url.strip())
                        else:
                            if l0_syl_bytes is None or l0_struct_bytes is None:
                                st.warning("Please upload both the Syllabus file and the Structure file.")
                                st.stop()

                        syl_text = _l0_ver.extract_universal_text(l0_syl_bytes, l0_syl_name)
                        norm_struct_docx = _l0_ver.ensure_structure_docx_bytes(l0_struct_bytes, l0_struct_name)

                        subj_name = l0_subj_input.strip()
                        if not subj_name:
                            subj_name = (
                                l0_struct_name.rsplit(".", 1)[0]
                                .replace("Units & Structure", "")
                                .replace("Units and Structure", "")
                                .strip(" -_")
                            )
                        syl_meta = _l0_ver.extract_course_from_syllabus_text(syl_text, subj_name)
                        audit_res = _l0_ver.verify_structure_against_syllabus(syl_meta, norm_struct_docx)
                        st.session_state["l0_last_audit"] = audit_res
                        st.session_state["l0_last_struct_bytes"] = norm_struct_docx
                        st.session_state["l0_last_struct_name"] = l0_struct_name
                except Exception as _run_err:
                    st.error(f"Stage 0 Verification Error: {_run_err}")

            if "l0_last_audit" in st.session_state:
                res = st.session_state["l0_last_audit"]
                if res["status"].startswith("APPROVED"):
                    st.success(f"Stage 0 Gate Passed: {res['status']} — {res['subject']}")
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
                        f"Explicit 'Self-Study / Self-Learning Topic' labels detected ({len(res['leaked_self_study_labels'])}):"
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
                base_dl = st.session_state["l0_last_struct_name"].rsplit(".", 1)[0] + ".docx"
                st.download_button(
                    label="Download Reconciled / Cleaned Structure (.docx)",
                    data=reconciled_bytes,
                    file_name=f"Verified_{base_dl}",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="auditor_app_s0_dl",
                )
        st.markdown("---")
    except Exception:
        pass

# === SAFE QB AUTO-ROUTING & SYLLABUS FILTER (NON-DESTRUCTIVE) ===
def _is_qb_filename(_name: str) -> bool:
    """Return True if filename clearly indicates a Question Bank / MCQ / Descriptive sheet."""
    _n = str(_name or "").lower()
    return (
        _n.endswith((".xlsx", ".xls", ".csv"))
        or any(k in _n for k in ("mcq", "descriptive", "question bank", "_qb", "-qb", " qb", "complete bank"))
    )

def _filter_syllabus_boilerplate(_lines: list) -> list:
    """Strip QA Report headers, PO1-PO8 outcomes, and university regulation boilerplate from syllabus topic lists."""
    _skip_re = re.compile(
        r"(?i)^(qa report:|manuscript title:|overall score:|ugc\s*&?\s*ai|ugc\s*12-parameter|"
        r"score breakdown|plagiarism\s*/|ai generation index|independent checker audit|"
        r"syllabus mapping:|mapping verdict:|fixes that would lift|program outcomes|"
        r"po\d+|the university reserves|bachelor of computer applications|\[online mode\]|"
        r"structure doc\s*\d+|section references follow|no significant conceptual repetition|"
        r"no major grammatical|all items align with|3b\.\s*clarity)"
    )
    _cleaned = []
    for _ln in _lines:
        _s = str(_ln or "").strip()
        if not _s or len(_s) < 4:
            continue
        if _skip_re.search(_s):
            continue
        _cleaned.append(_s)
    return _cleaned if _cleaned else list(_lines)

# --- Sidebar Logout Control ---
with st.sidebar:
    st.divider()
    if st.button("Logout", key="sidebar_logout_btn", use_container_width=True):
        for _k in list(st.session_state.keys()):
            if any(_tok in _k.lower() for _tok in ("auth", "user", "role", "login", "token", "email", "session")):
                st.session_state.pop(_k, None)
        st.rerun()
