import re
import os
import io, json, re, zipfile, openpyxl, pptx
import pandas as pd
import streamlit as st
from datetime import datetime
from layer3_auth import require_team_auth
from layer5_content_enhancer import (
    auto_clean_mcq_workbook,
    build_surgical_fixit_prompt,
    build_surgical_fixit_docx,
    parse_layer4_docx_report,
    extract_manuscript_text,
    build_updated_manuscript_bytes,
    resolve_clean_unit_title,
    build_deterministic_remediation_payload,
)
from layer5_university_deliverables import (
    load_university_template_registry,
    load_university_templates_from_drive_folder,
    classify_requested_deliverable_type,
    remediate_pptx_bytes,
    run_university_deliverables_for_row,
)
from layer5_cloud import (
    get_layer5_gcp_services,
    extract_drive_id,
    download_drive_file_bytes,
    upload_file_to_drive,
    upload_to_drive_hierarchy,
    sanitize_drive_name,
    load_master_tracker_tabs,
    read_master_tracker_tab,
    sync_layer5_sheet_row,
    call_layer5_llm,
    build_complete_mirrored_book_docx,
    build_subject_cumulative_dossier,
)

st.session_state["_app_layer_mode"] = "l5"
st.set_page_config(
    page_title="Layer-5 Workbench: Batch Master Tracker, Remediation & Book Studio",
    page_icon="Studio",
    layout="wide",
    initial_sidebar_state="expanded",
)
from theme_ui import apply_executive_theme
apply_executive_theme(
    title="SLM Maker-Checker (Layer 5)",
    subtitle="Manuscript Remediation & University Template Engine",
    badge="PORTAL 03 • CONTENT QA",
)






st.session_state["_stage0_rendered_in_current_script_run"] = False


# [SIDE-BY-SIDE LANDING: STAGE 0 LEFT | LOGIN RIGHT]
_s0_auth_ok = bool(st.session_state.get('layer3_auth_ok', False) or st.session_state.get('layer3_auth_user'))
if not _s0_auth_ok:
    _col_s0, _col_auth = st.columns([1.35, 1.0], gap='large')
    with _col_s0:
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
                        key="layer5_app_s0_src_mode_v3",
                    )

                    l0_syl_bytes, l0_syl_name = None, ""
                    l0_struct_bytes, l0_struct_name = None, ""

                    if l0_mode == "Google Drive / Docs / Sheets Link":
                        c_u1, c_u2 = st.columns(2)
                        with c_u1:
                            l0_syl_url = st.text_input(
                                "1. Paste Syllabus URL (Drive PDF / Doc / Sheet / CSV / TXT)",
                                placeholder="https://drive.google.com/file/d/... or https://docs.google.com/...",
                                key="layer5_app_s0_syl_url_v3",
                            )
                        with c_u2:
                            l0_struct_url = st.text_input(
                                "2. Paste Structure URL (Google Doc / Sheet / Drive File)",
                                placeholder="https://docs.google.com/document/d/... or https://docs.google.com/spreadsheets/d/...",
                                key="layer5_app_s0_doc_url_v3",
                            )
                    else:
                        c_l0_1, c_l0_2 = st.columns(2)
                        with c_l0_1:
                            l0_syl_file = st.file_uploader(
                                "1. Upload Official Syllabus (PDF / DOC / DOCX / TXT / Excel / CSV)",
                                type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                                key="layer5_app_s0_syl_file_v3",
                            )
                            if l0_syl_file is not None:
                                l0_syl_bytes, l0_syl_name = l0_syl_file.getvalue(), l0_syl_file.name
                        with c_l0_2:
                            l0_struct_file = st.file_uploader(
                                "2. Upload Content Team Structure (DOCX / DOC / PDF / TXT / Excel / CSV)",
                                type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                                key="layer5_app_s0_doc_file_v3",
                            )
                            if l0_struct_file is not None:
                                l0_struct_bytes, l0_struct_name = l0_struct_file.getvalue(), l0_struct_file.name

                    l0_subj_input = st.text_input(
                        "Subject Name (optional — auto-detected from Structure filename if left blank)",
                        value="",
                        key="layer5_app_s0_subj_v3",
                    )

                    if st.button("Verify Structure Against Syllabus (Stage 0)", key="layer5_app_s0_btn_v3", type="primary"):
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
                            key="layer5_app_s0_dl_v3",
                        )


        # === STAGE 0 BATCH MULTI-FILE UI (AUTO-PATCH) ===
        def _render_stage0_batch_ui_l5():
            import streamlit as _st
            try:
                import layer0_structure_verifier as _l0_b
            except Exception as _e:
                _st.error(f"Stage 0 Batch Module Error: {_e}")
                return

            with _st.expander("Stage 0 (Batch Mode): Map Multiple Subject Structures vs. Master Syllabus PDF", expanded=False):
                _st.caption("Upload 1 Master Program Syllabus PDF and any number of Subject Structure .docx files (12+ subjects supported).")
                _mc1, _mc2, _mc3 = _st.columns(3)
                _univ_name = _mc1.text_input("University Name", placeholder="e.g., DY Patil", key="l5_s0_batch_univ")
                _prog_name = _mc2.text_input("Program / Semester", placeholder="e.g., MBA Sem 2", key="l5_s0_batch_prog")
                _batch_name = _mc3.text_input("Batch", placeholder="e.g., July 2026", key="l5_s0_batch_batch")
                _title_parts = [x.strip() for x in [_univ_name, _prog_name, _batch_name] if x.strip()]
                _report_title = " — ".join(_title_parts) + " Syllabus & Structure Mapping Report" if _title_parts else "Batch Syllabus & Structure Mapping Report"
                import re as _re_fn
                _slug = _re_fn.sub(r"[^A-Za-z0-9]+", "_", "_".join(_title_parts)).strip("_")
                _base_fname = f"{_slug}_Mapping_Report" if _slug else "Stage0_Batch_Mapping_Report"
                _syl_up = _st.file_uploader(
                    "1. Upload Master Program Syllabus (PDF / DOCX)",
                    type=["pdf", "docx"],
                    key="l5_s0_batch_syl",
                )
                _str_ups = _st.file_uploader(
                    "2. Upload Subject Structure Files (Multiple .docx)",
                    type=["docx", "doc", "pdf", "xlsx", "xls", "txt"],
                    accept_multiple_files=True,
                    key="l5_s0_batch_structs",
                )
                if _st.button("Run Batch Stage 0 Mapping", key="l5_s0_batch_btn", type="primary"):
                    if not _syl_up or not _str_ups:
                        _st.warning("Please upload both the Master Syllabus file and at least one Subject Structure .docx file.")
                    else:
                        with _st.spinner(f"Mapping {len(_str_ups)} structure file(s) against syllabus..."):
                            _syl_text = _l0_b.extract_universal_text(_syl_up.getvalue(), _syl_up.name)
                            _struct_list = [(f.name, f.getvalue()) for f in _str_ups]
                            _res = _l0_b.verify_batch_structures(_syl_text, _struct_list)
                            _st.session_state["l5_s0_batch_res"] = _res
                            _st.session_state["l5_s0_batch_fname"] = _base_fname
                            _st.session_state["l5_s0_batch_xlsx"] = _l0_b.build_batch_mapping_excel(_res)
                            _st.session_state["l5_s0_batch_docx"] = _l0_b.build_batch_mapping_docx(_res, program_title=_report_title)
                            _st.session_state["l5_s0_batch_pdf"] = _l0_b.build_batch_mapping_pdf(_res, program_title=_report_title)

                _bres = _st.session_state.get("l5_s0_batch_res")
                _bxlsx = _st.session_state.get("l5_s0_batch_xlsx")
                if _bres and _bxlsx:
                    import pandas as _pd_b
                    _st.success(f"Indexed {_bres['courses_indexed']} course(s) | Mapped {len(_bres['summary_rows'])} structure file(s).")
                    _st.dataframe(_pd_b.DataFrame(_bres["summary_rows"]), use_container_width=True)
                    _st.download_button(
                        "Download Tracker Excel Report (Stage0_Batch_Mapping_Report.xlsx)",
                        data=_bxlsx,
                        file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="l5_s0_batch_dl",
                    )
                    _bdocx = _st.session_state.get("l5_s0_batch_docx")
                    if _bdocx:
                        _st.download_button(
                            "Download Formatted Mapping Report (Stage0_Batch_Mapping_Report.docx)",
                            data=_bdocx,
                            file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key="l5_s0_batch_docx_dl",
                        )
                    _bpdf = _st.session_state.get("l5_s0_batch_pdf")
                    if _bpdf:
                        _st.download_button(
                            "Download Non-Editable PDF Report (Stage0_Batch_Mapping_Report.pdf)",
                            data=_bpdf,
                            file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.pdf",
                            mime="application/pdf",
                            key="l5_s0_batch_pdf_dl",
                        )

                st.markdown("---")


        _render_stage0_batch_ui_l5()

    with _col_auth:
        if not require_team_auth():
            st.stop()
else:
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
                    key="layer5_app_s0_src_mode_v3",
                )

                l0_syl_bytes, l0_syl_name = None, ""
                l0_struct_bytes, l0_struct_name = None, ""

                if l0_mode == "Google Drive / Docs / Sheets Link":
                    c_u1, c_u2 = st.columns(2)
                    with c_u1:
                        l0_syl_url = st.text_input(
                            "1. Paste Syllabus URL (Drive PDF / Doc / Sheet / CSV / TXT)",
                            placeholder="https://drive.google.com/file/d/... or https://docs.google.com/...",
                            key="layer5_app_s0_syl_url_v3",
                        )
                    with c_u2:
                        l0_struct_url = st.text_input(
                            "2. Paste Structure URL (Google Doc / Sheet / Drive File)",
                            placeholder="https://docs.google.com/document/d/... or https://docs.google.com/spreadsheets/d/...",
                            key="layer5_app_s0_doc_url_v3",
                        )
                else:
                    c_l0_1, c_l0_2 = st.columns(2)
                    with c_l0_1:
                        l0_syl_file = st.file_uploader(
                            "1. Upload Official Syllabus (PDF / DOC / DOCX / TXT / Excel / CSV)",
                            type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                            key="layer5_app_s0_syl_file_v3",
                        )
                        if l0_syl_file is not None:
                            l0_syl_bytes, l0_syl_name = l0_syl_file.getvalue(), l0_syl_file.name
                    with c_l0_2:
                        l0_struct_file = st.file_uploader(
                            "2. Upload Content Team Structure (DOCX / DOC / PDF / TXT / Excel / CSV)",
                            type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                            key="layer5_app_s0_doc_file_v3",
                        )
                        if l0_struct_file is not None:
                            l0_struct_bytes, l0_struct_name = l0_struct_file.getvalue(), l0_struct_file.name

                l0_subj_input = st.text_input(
                    "Subject Name (optional — auto-detected from Structure filename if left blank)",
                    value="",
                    key="layer5_app_s0_subj_v3",
                )

                if st.button("Verify Structure Against Syllabus (Stage 0)", key="layer5_app_s0_btn_v3", type="primary"):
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
                        key="layer5_app_s0_dl_v3",
                    )


    # === STAGE 0 BATCH MULTI-FILE UI (AUTO-PATCH) ===
    def _render_stage0_batch_ui_l5():
        import streamlit as _st
        try:
            import layer0_structure_verifier as _l0_b
        except Exception as _e:
            _st.error(f"Stage 0 Batch Module Error: {_e}")
            return

        with _st.expander("Stage 0 (Batch Mode): Map Multiple Subject Structures vs. Master Syllabus PDF", expanded=False):
            _st.caption("Upload 1 Master Program Syllabus PDF and any number of Subject Structure .docx files (12+ subjects supported).")
            _mc1, _mc2, _mc3 = _st.columns(3)
            _univ_name = _mc1.text_input("University Name", placeholder="e.g., DY Patil", key="l5_s0_batch_univ")
            _prog_name = _mc2.text_input("Program / Semester", placeholder="e.g., MBA Sem 2", key="l5_s0_batch_prog")
            _batch_name = _mc3.text_input("Batch", placeholder="e.g., July 2026", key="l5_s0_batch_batch")
            _title_parts = [x.strip() for x in [_univ_name, _prog_name, _batch_name] if x.strip()]
            _report_title = " — ".join(_title_parts) + " Syllabus & Structure Mapping Report" if _title_parts else "Batch Syllabus & Structure Mapping Report"
            import re as _re_fn
            _slug = _re_fn.sub(r"[^A-Za-z0-9]+", "_", "_".join(_title_parts)).strip("_")
            _base_fname = f"{_slug}_Mapping_Report" if _slug else "Stage0_Batch_Mapping_Report"
            _syl_up = _st.file_uploader(
                "1. Upload Master Program Syllabus (PDF / DOCX)",
                type=["pdf", "docx"],
                key="l5_s0_batch_syl",
            )
            _str_ups = _st.file_uploader(
                "2. Upload Subject Structure Files (Multiple .docx)",
                type=["docx", "doc", "pdf", "xlsx", "xls", "txt"],
                accept_multiple_files=True,
                key="l5_s0_batch_structs",
            )
            if _st.button("Run Batch Stage 0 Mapping", key="l5_s0_batch_btn", type="primary"):
                if not _syl_up or not _str_ups:
                    _st.warning("Please upload both the Master Syllabus file and at least one Subject Structure .docx file.")
                else:
                    with _st.spinner(f"Mapping {len(_str_ups)} structure file(s) against syllabus..."):
                        _syl_text = _l0_b.extract_universal_text(_syl_up.getvalue(), _syl_up.name)
                        _struct_list = [(f.name, f.getvalue()) for f in _str_ups]
                        _res = _l0_b.verify_batch_structures(_syl_text, _struct_list)
                        _st.session_state["l5_s0_batch_res"] = _res
                        _st.session_state["l5_s0_batch_fname"] = _base_fname
                        _st.session_state["l5_s0_batch_xlsx"] = _l0_b.build_batch_mapping_excel(_res)
                        _st.session_state["l5_s0_batch_docx"] = _l0_b.build_batch_mapping_docx(_res, program_title=_report_title)
                        _st.session_state["l5_s0_batch_pdf"] = _l0_b.build_batch_mapping_pdf(_res, program_title=_report_title)

            _bres = _st.session_state.get("l5_s0_batch_res")
            _bxlsx = _st.session_state.get("l5_s0_batch_xlsx")
            if _bres and _bxlsx:
                import pandas as _pd_b
                _st.success(f"Indexed {_bres['courses_indexed']} course(s) | Mapped {len(_bres['summary_rows'])} structure file(s).")
                _st.dataframe(_pd_b.DataFrame(_bres["summary_rows"]), use_container_width=True)
                _st.download_button(
                    "Download Tracker Excel Report (Stage0_Batch_Mapping_Report.xlsx)",
                    data=_bxlsx,
                    file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="l5_s0_batch_dl",
                )
                _bdocx = _st.session_state.get("l5_s0_batch_docx")
                if _bdocx:
                    _st.download_button(
                        "Download Formatted Mapping Report (Stage0_Batch_Mapping_Report.docx)",
                        data=_bdocx,
                        file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key="l5_s0_batch_docx_dl",
                    )
                _bpdf = _st.session_state.get("l5_s0_batch_pdf")
                if _bpdf:
                    _st.download_button(
                        "Download Non-Editable PDF Report (Stage0_Batch_Mapping_Report.pdf)",
                        data=_bpdf,
                        file_name=f"{_st.session_state.get('l5_s0_batch_fname', 'Stage0_Batch_Mapping_Report')}.pdf",
                        mime="application/pdf",
                        key="l5_s0_batch_pdf_dl",
                    )

            st.markdown("---")


    _render_stage0_batch_ui_l5()

    if not require_team_auth():
        st.stop()


active_user = st.session_state.get("layer3_auth_user", "Layer-5 User")

with st.sidebar:
    st.markdown("### University Brand Profile")
    brand_preset = st.selectbox(
        "Institution Preset",
        ["Ajeenkya DY Patil University", "Custom University / Institution"],
        key="l5_brand_preset",
    )
    if brand_preset == "Ajeenkya DY Patil University":
        brand_cfg = {
            "name": "Ajeenkya DY Patil University (ADYPU)",
            "primary": "#8B1E3F",
            "accent": "#D4AF37",
            "footer": "Ajeenkya DY Patil University - Centre for Online & Distance Learning (SLM Master)",
        }
    else:
        b_name = st.text_input("Institution Name", value="University Academic Press", key="l5_b_name")
        b_prim = st.color_picker("Primary Color", value="#1E3A8A", key="l5_b_prim")
        b_acc = st.color_picker("Accent Color", value="#D97706", key="l5_b_acc")
        b_foot = st.text_input("Statutory Footer", value=f"{b_name} - Approved Academic Edition", key="l5_b_foot")
        brand_cfg = {"name": b_name, "primary": b_prim, "accent": b_acc, "footer": b_foot}

    st.markdown("---")
    st.markdown("### AI Remediation Engine")
    ai_provider = st.selectbox(
        "AI Provider",
        [
            "Gemini 3.1 Pro (Default)",
            "OpenAI (ChatGPT gpt-4o)",
            "Anthropic (Claude Sonnet 4.6)",
            "Deterministic Offline Scaffolding (No AI Key)",
        ],
        key="l5_ai_provider",
    )
    target_drive_url = st.text_input(
        "Destination Google Drive Root Folder URL (For Batch & Cloud Sync)",
        placeholder="https://drive.google.com/drive/folders/...",
        key="l5_target_drive",
    )
    univ_repo_folder_url = st.text_input(
        "University Format Repository Folder URL (Optional — Auto-generates FAQ, Misconception & PPT deliverables)",
        value="",
        placeholder="https://drive.google.com/drive/folders/...",
        key="l5_univ_repo_folder_url",
    )
    gen_all_deliv_for_slm = st.checkbox(
        "Also generate all university templates (FAQ, Misconceptions, PPT) for SLM rows",
        value=False,
        key="l5_gen_all_deliv_for_slm",
        help="When unchecked (default), each row generates ONLY its own deliverable type (SLM -> SLM only, PPT -> PPT template only, FAQ -> FAQ template only, Misconception -> Misconception template only).",
    )
    target_folder_id = extract_drive_id(target_drive_url)

st.markdown("# Layer-5 Academic QA Remediation, Enrichment & Book Studio")
st.caption(
    f"Signed in as **{active_user}** | Zero-Risk Clone-on-Write Guarantee | "
    "Batch Master Tracker Google Sheet & Report-Gated Remediation (R1 -> R2 Verification)"
)

drive_svc, sheets_svc, google_email, gcp_msg, oauth_url = get_layer5_gcp_services()
if drive_svc is not None:
    st.success(f"Google Drive & Master Tracker Connected ({google_email}) - supportsAllDrives=True active")
else:
    c_g1, c_g2 = st.columns([3, 1])
    c_g1.info(f"Google OAuth Required for Master Tracker Batch Sync: {gcp_msg}")
    if oauth_url:
        c_g2.link_button("Sign In with Google (Drive & Sheets)", url=oauth_url, type="primary", use_container_width=True)

def _resolve_input_asset(uploaded_file, drive_link: str, drive_client) -> tuple[bytes | None, str]:
    if uploaded_file is not None:
        return uploaded_file.getvalue(), uploaded_file.name
    fid = extract_drive_id(drive_link)
    if fid and drive_client is not None:
        return download_drive_file_bytes(drive_client, fid)
    return None, ""

api_keys = {
    "gemini": str(st.secrets.get("GEMINI_API_KEY", "")).strip(),
    "openai": str(st.secrets.get("OPENAI_API_KEY", "")).strip(),
    "anthropic": str(st.secrets.get("ANTHROPIC_API_KEY", "")).strip(),
}


def _extract_l5_smart_chip_links(sheets_svc, spreadsheet_id: str, tab_title: str) -> dict:
    """Returns {(row_1idx, col_1idx): uri} for Google Smart Chips & hyperlinks in a sheet tab."""
    chip_map = {}
    if sheets_svc is None or not spreadsheet_id or not tab_title:
        return chip_map
    try:
        resp = (
            sheets_svc.spreadsheets()
            .get(
                spreadsheetId=spreadsheet_id,
                ranges=[f"'{tab_title}'"],
                includeGridData=True,
                fields="sheets(data(startRow,startColumn,rowData(values(hyperlink,textFormatRuns(format(link(uri))),chipRuns(chip(richLinkProperties(uri)))))))",
            )
            .execute()
        )
        for sh in resp.get("sheets", []):
            for grid in sh.get("data", []):
                r0 = int(grid.get("startRow", 0))
                c0 = int(grid.get("startColumn", 0))
                for r_off, r_obj in enumerate(grid.get("rowData", [])):
                    for c_off, cell in enumerate(r_obj.get("values", [])):
                        uri = cell.get("hyperlink") or ""
                        if not uri:
                            for crun in cell.get("chipRuns", []):
                                chip_uri = crun.get("chip", {}).get("richLinkProperties", {}).get("uri", "")
                                if chip_uri:
                                    uri = chip_uri
                                    break
                        if not uri:
                            for run in cell.get("textFormatRuns", []):
                                link_uri = run.get("format", {}).get("link", {}).get("uri", "")
                                if link_uri:
                                    uri = link_uri
                                    break
                        if uri:
                            chip_map[(r0 + r_off + 1, c0 + c_off + 1)] = uri.strip()
    except BaseException:
        pass
    return chip_map

tab_batch, tab_mcq, tab_slm, tab_book, tab_subj = st.tabs(["1. Layer-5 Batch Tracker (Post-Layer-4 Audit)", "2. Single MCQ / QB Remediator (.xlsx)", "3. Aspect 1: Single Unit and PPTX Studio", "4. Aspect 2: 1-to-N Complete Book Compiler", "5. Aspect 3: Subject-Wide Cumulative QA"])

with tab_batch:
    st.subheader("Batch Multi-File Remediation via Master Tracker Google Sheet")
    st.info(
        "Connect the same Master Tracker Google Sheet used in Layer-4. Layer-5 reads each selected row's Manuscript Link AND "
        "Layer-4 QA Report Link (.docx), builds the full Updated Manuscript (.docx / .pptx / .xlsx), saves it into Google Drive, "
        "and writes 'Layer-5 Remediated Link' & 'Layer-5 Status' directly into the next columns of the sheet."
    )
    if drive_svc is None or sheets_svc is None:
        st.warning("Click 'Sign In with Google (Drive & Sheets)' at the top of the page to load and update your Master Tracker Google Sheet.")
    else:
        tracker_url = st.text_input(
            "Master Tracker Google Sheet URL (Same Sheet Used in Layer-4)",
            placeholder="https://docs.google.com/spreadsheets/d/1AbC.../edit",
            key="l5_tracker_url",
        )
        tracker_id = extract_drive_id(tracker_url)
        if tracker_id:
            try:
                tabs = load_master_tracker_tabs(sheets_svc, tracker_id)
                c_t1, c_t2 = st.columns([3, 1])
                selected_tab = c_t1.selectbox("Select Worksheet Tab", tabs, key="l5_tracker_tab")
                auto_hdr_1idx, _, _ = read_master_tracker_tab(sheets_svc, tracker_id, selected_tab)
                chosen_hdr_1idx = int(c_t2.number_input("Header Row (1-based)", min_value=1, max_value=25, value=int(auto_hdr_1idx), key=f"l5_hdr_row_{selected_tab}"))
                hdr_row_1idx, raw_headers, data_rows = read_master_tracker_tab(sheets_svc, tracker_id, selected_tab, header_row_1idx=chosen_hdr_1idx)

                if not raw_headers or not data_rows:
                    st.warning("No data rows found in the selected sheet tab.")
                else:
                    def guess_idx(keywords, allow_none=False):
                        opts = (["(None)"] + raw_headers) if allow_none else raw_headers
                        for i, o in enumerate(opts):
                            if any(k in o.lower() for k in keywords):
                                return i
                        return 0

                    none_opts = ["(None)"] + raw_headers
                    c_m1, c_m2, c_m3, c_m4 = st.columns(4)
                    col_ms = c_m1.selectbox("Manuscript Link Column (Required)", raw_headers, index=guess_idx(["manuscript", "content link", "file link", "drive link", "url"]), key="l5_col_ms")
                    col_rep = c_m2.selectbox("Layer-4 QA Report Link Column (Required)", raw_headers, index=guess_idx(["qa report", "report link", "audit report", "l4 report"]), key="l5_col_rep")
                    col_subj = c_m3.selectbox("Subject / Course Column", none_opts, index=guess_idx(["subject", "course", "paper"], True), key="l5_col_subj")
                    col_topic = c_m4.selectbox("Topic / Unit Column", none_opts, index=guess_idx(["topic", "unit", "module", "chapter", "title"], True), key="l5_col_topic")

                    c_m5, c_m6, c_m7, c_m8 = st.columns(4)
                    col_univ = c_m5.selectbox("University Column", none_opts, index=guess_idx(["university", "univ", "partner"], True), key="l5_col_univ")
                    col_prog = c_m6.selectbox("Program Column", none_opts, index=guess_idx(["program", "degree"], True), key="l5_col_prog")
                    col_sem = c_m7.selectbox("Semester Column", none_opts, index=guess_idx(["semester", "sem", "term"], True), key="l5_col_sem")
                    col_l4st = c_m8.selectbox("Layer-4 Audit Status Column", none_opts, index=guess_idx(["audit status", "status"], True), key="l5_col_l4st")

                    _l5_chips = _extract_l5_smart_chip_links(sheets_svc, tracker_id, selected_tab)
                    st.caption(f"Smart Chips / Hyperlinks resolved in `{selected_tab}`: **{len(_l5_chips)}** | Active Manuscript Column: `{col_ms}`")
                    def _cell(row_vals, col_name, sheet_row_1idx: int = 0):
                        if not col_name or col_name == "(None)":
                            return ""
                        ci = raw_headers.index(col_name)
                        if sheet_row_1idx > 0:
                            chip_u = _l5_chips.get((sheet_row_1idx, ci + 1), "")
                            if chip_u:
                                return chip_u
                        return str(row_vals[ci]).strip() if ci < len(row_vals) else ""

                    lower_h_scan = [h.lower() for h in raw_headers]
                    latest_ms_col = next((raw_headers[lower_h_scan.index(k)] for k in ("updated manuscript v2 link", "latest manuscript link", "layer-5 remediated link") if k in lower_h_scan), None)
                    latest_rp_col = raw_headers[lower_h_scan.index("latest qa report link")] if "latest qa report link" in lower_h_scan else None
                    hist_col_existing = raw_headers[lower_h_scan.index("audit & remediation history")] if "audit & remediation history" in lower_h_scan else None
                    deliv_col_existing = next(
                        (raw_headers[i] for i, h in enumerate(lower_h_scan) if any(k in h for k in ("deliverable", "content type", "document type", "doc type", "asset type", "format", "output type"))),
                        None,
                    )

                    preview_records = []
                    for offset, rvals in enumerate(data_rows):
                        sheet_r = hdr_row_1idx + 1 + offset
                        orig_ms_u = _cell(rvals, col_ms, sheet_r)
                        prev_l5_u = _cell(rvals, latest_ms_col, sheet_r) if latest_ms_col else ""
                        ms_u = orig_ms_u if st.session_state.get("l5_force_orig", True) else (prev_l5_u if extract_drive_id(prev_l5_u) else orig_ms_u)
                        prev_rp_u = _cell(rvals, latest_rp_col, sheet_r) if latest_rp_col else ""
                        rp_u = prev_rp_u if extract_drive_id(prev_rp_u) else _cell(rvals, col_rep, sheet_r)
                        hist_txt = _cell(rvals, hist_col_existing, sheet_r) if hist_col_existing else ""
                        cycle_num = hist_txt.count("[Layer-5 v") + 1
                        if not ms_u and not rp_u:
                            continue
                        ready = bool(extract_drive_id(ms_u) and extract_drive_id(rp_u))
                        gate_lbl = "READY (Manuscript + L4 Report)" if ready else "LOCKED (Missing L4 Report or Link)"
                        _raw_deliv_cell = _cell(rvals, deliv_col_existing, sheet_r) if deliv_col_existing else ""
                        _raw_topic_cell = _cell(rvals, col_topic, sheet_r) or f"Row_{sheet_r}"
                        _detected_dtype = classify_requested_deliverable_type(
                            deliverable_col_val=_raw_deliv_cell,
                            topic_title=_raw_topic_cell,
                            orig_filename="",
                            force_all=bool(st.session_state.get("l5_gen_all_deliv_for_slm", False)),
                        )
                        preview_records.append({
                            "Select": ready,
                            "Sheet Row": sheet_r,
                            "Subject": _cell(rvals, col_subj, sheet_r) or "General",
                            "Topic / Unit": _raw_topic_cell,
                            "Deliverable": _raw_deliv_cell or _detected_dtype,
                            "Layer-4 Status": _cell(rvals, col_l4st, sheet_r),
                            "Gate Check": gate_lbl,
                            "_ms_url": ms_u,
                            "_rep_url": rp_u,
                            "_cycle_num": cycle_num,
                            "_univ": _cell(rvals, col_univ, sheet_r) or brand_cfg["name"],
                            "_prog": _cell(rvals, col_prog, sheet_r) or "Program",
                            "_sem": _cell(rvals, col_sem, sheet_r) or "Semester",
                            "_deliv_type": _raw_deliv_cell,
                            "_raw_topic": _raw_topic_cell,
                        })

                    if preview_records:
                        all_subjs = ["All Subjects"] + sorted({r["Subject"] for r in preview_records if r["Subject"]})
                        all_gates = ["All Rows", "READY Only", "LOCKED Only"]
                        cf1, cf2, cf3, cf4 = st.columns([2, 1.5, 1, 1])
                        f_subj = cf1.selectbox("Filter by Subject", all_subjs, key="l5_f_subj")
                        f_gate = cf2.selectbox("Filter by Gate Status", all_gates, index=1, key="l5_f_gate")
                        min_r = min(r["Sheet Row"] for r in preview_records)
                        max_r = max(r["Sheet Row"] for r in preview_records)
                        r_from = int(cf3.number_input("From Row", min_value=min_r, max_value=max_r, value=min_r, key="l5_r_from"))
                        r_to = int(cf4.number_input("To Row", min_value=min_r, max_value=max_r, value=max_r, key="l5_r_to"))
                        filtered_records = [
                            r for r in preview_records
                            if (f_subj == "All Subjects" or r["Subject"] == f_subj)
                            and (f_gate == "All Rows" or (f_gate == "READY Only" and r["Gate Check"].startswith("READY")) or (f_gate == "LOCKED Only" and not r["Gate Check"].startswith("READY")))
                            and (r_from <= r["Sheet Row"] <= r_to)
                        ]
                        cb1, cb2, _ = st.columns([1, 1, 4])
                        if cb1.button("Select All Filtered", key="l5_sel_all"):
                            st.session_state["l5_bulk_sel"] = True
                        if cb2.button("Deselect All", key="l5_desel_all"):
                            st.session_state["l5_bulk_sel"] = False
                        bulk_override = st.session_state.get("l5_bulk_sel", None)
                        if bulk_override is not None:
                            for r in filtered_records:
                                r["Select"] = bool(bulk_override and r["Gate Check"].startswith("READY"))
                        if not filtered_records:
                            st.info("No rows match the active filter. Change Filter by Gate Status to 'All Rows' to inspect locked rows.")
                            selected_rows = []
                        else:
                            df_prev = pd.DataFrame(filtered_records)
                            edited_df = st.data_editor(
                                df_prev[["Select", "Sheet Row", "Subject", "Topic / Unit", "Layer-4 Status", "Gate Check"]],
                                use_container_width=True,
                                hide_index=True,
                                disabled=["Sheet Row", "Subject", "Topic / Unit", "Layer-4 Status", "Gate Check"],
                                key=f"l5_batch_editor_{f_subj}_{f_gate}_{r_from}_{r_to}_{bulk_override}",
                            )
                            selected_rows = [
                                filtered_records[i]
                                for i, sel in enumerate(edited_df["Select"].tolist())
                                if sel and filtered_records[i]["Gate Check"].startswith("READY")
                            ]
                        st.caption(f"{len(selected_rows)} gate-verified row(s) selected for batch Layer-5 execution.")
                        if not target_folder_id:
                            st.warning("Paste a Destination Google Drive Root Folder URL in the left sidebar so updated manuscripts can be saved and linked in the next columns of the sheet.")

                        st.checkbox("Source from Clean Original Manuscripts (recommended to bypass any prior corrupted _v1_ files)", value=True, key="l5_force_orig")
                        batch_exec_mode = st.radio(
                            "Batch Execution Mode (Split to Save Tokens)",
                            options=[
                                "Updated Manuscript Only (Remediate Source File Only — Zero Deliverable Tokens)",
                                "Deliverables Only (Generate University Templates Only)",
                                "Combined: Updated Manuscript + University Deliverables",
                            ],
                            horizontal=False,
                            key="l5_batch_exec_mode",
                        )
                        if st.button(f"Run Batch Layer-5 Remediation on {len(selected_rows)} Selected Row(s)", type="primary", use_container_width=True, disabled=not (selected_rows and target_folder_id)):
                            lower_hdrs = [h.lower() for h in raw_headers]
                            write_l5_hdrs = False
                            write_hist_hdr = False
                            next_free_col = len(raw_headers)
                            l5_mode_idx = lower_hdrs.index("layer 5 enhancement mode") if "layer 5 enhancement mode" in lower_hdrs else None
                            if "updated manuscript v2 link" in lower_hdrs:
                                l5_link_idx = lower_hdrs.index("updated manuscript v2 link")
                            elif "latest manuscript link" in lower_hdrs:
                                l5_link_idx = lower_hdrs.index("latest manuscript link")
                            elif "layer-5 remediated link" in lower_hdrs:
                                l5_link_idx = lower_hdrs.index("layer-5 remediated link")
                            else:
                                l5_link_idx = next_free_col
                                next_free_col += 1
                                write_l5_hdrs = True
                            if "layer 5 actions applied" in lower_hdrs:
                                l5_stat_idx = lower_hdrs.index("layer 5 actions applied")
                            elif "layer-5 status" in lower_hdrs:
                                l5_stat_idx = lower_hdrs.index("layer-5 status")
                            else:
                                l5_stat_idx = next_free_col
                                next_free_col += 1
                                write_l5_hdrs = True
                            if "audit & remediation history" in lower_hdrs:
                                hist_idx = lower_hdrs.index("audit & remediation history")
                            elif "final signoff status" in lower_hdrs:
                                hist_idx = None
                            else:
                                hist_idx = next_free_col
                                next_free_col += 1
                                write_hist_hdr = True

                            prog_bar = st.progress(0.0)
                            batch_logs = []
                            zip_buf = io.BytesIO()
                            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                _run_manuscript = not batch_exec_mode.startswith("Deliverables Only")
                                _run_deliverables = not batch_exec_mode.startswith("Updated Manuscript Only")
                                _repo_fid = extract_drive_id(univ_repo_folder_url) if _run_deliverables else ""
                                _univ_tpl_registry = (
                                    (
                                        load_university_templates_from_drive_folder(drive_svc, _repo_fid)
                                        if _repo_fid
                                        else load_university_template_registry(sheets_svc, tracker_id)
                                    )
                                    if _run_deliverables
                                    else {}
                                )
                                for step_i, item in enumerate(selected_rows, start=1):
                                    s_row = item["Sheet Row"]
                                    subj = item["Subject"]
                                    topic = item["Topic / Unit"]
                                    st.session_state["l5_sheets_svc"] = sheets_svc
                                    st.session_state["l5_tracker_id"] = tracker_id
                                    st.session_state["l5_active_subject"] = f"{subj} — {topic}"
                                    st.session_state["l5_active_exec_mode"] = (
                                        "Updated Manuscript Only" if batch_exec_mode.startswith("Updated Manuscript Only")
                                        else ("Deliverables Only" if batch_exec_mode.startswith("Deliverables Only") else "Combined")
                                    )
                                    try:
                                        m_bytes, m_fname = download_drive_file_bytes(drive_svc, extract_drive_id(item["_ms_url"]))
                                        r_bytes, r_fname = download_drive_file_bytes(drive_svc, extract_drive_id(item["_rep_url"]))
                                        r1_parsed = parse_layer4_docx_report(r_bytes)
                                        ts = datetime.now().strftime("%Y%m%d_%H%M")
                                        hierarchy = [item["_univ"], item["_prog"], item["_sem"], subj, "Layer-5 Updated Manuscripts"]

                                        cyc_n = item.get("_cycle_num", 1)
                                        _raw_deliv_hint = " ".join(
                                            str(item.get(k, ""))
                                            for k in ("Deliverable", "Deliverable Type", "Content Type", "Format", "Document Type", "Type", "_deliv_type")
                                            if item.get(k)
                                        )
                                        _row_deliv_type = classify_requested_deliverable_type(
                                            deliverable_col_val=_raw_deliv_hint,
                                            topic_title=f"{item.get('_raw_topic', '')} {topic}",
                                            orig_filename=f"{m_fname} {r_fname}",
                                            force_all=bool(gen_all_deliv_for_slm),
                                        )
                                        _is_src_pptx = m_fname.lower().endswith(".pptx")
                                        if not _is_src_pptx:
                                            try:
                                                with zipfile.ZipFile(io.BytesIO(m_bytes)) as _zm:
                                                    _is_src_pptx = any(n.startswith("ppt/") for n in _zm.namelist())
                                            except Exception:
                                                pass
                                        if _is_src_pptx and not gen_all_deliv_for_slm:
                                            _row_deliv_type = "PPT"
                                        if m_fname.lower().endswith((".xlsx", ".xlsm")):
                                            def _batch_mcq_llm_fn(batch_items, rep_dict):
                                                items_payload = [
                                                    {"sr_no": b[2], "question": b[3], "syllabus_subpoint": b[4], "flagged_in_l4": b[5]}
                                                    for b in batch_items
                                                ]
                                                p_mcq = (
                                                    "You are a Psychometric Assessment Editor fixing flagged MCQ items per a Layer-4 QA Audit Report.\n"
                                                    "Rules:\n"
                                                    "1. Replace any forced 'Where/When' stem opening where the answer is a concept/mechanism with 'Which/What'.\n"
                                                    "2. Diversify repetitive 'Identify the / Choose the / Select the' openings into natural academic phrasing without changing the correct answer.\n"
                                                    "3. If a question's syllabus_subpoint is flagged as drifted in the L4 findings below, correct the syllabus_subpoint.\n"
                                                    f"L4 Findings & Rubric Breakdown: {json.dumps((rep_dict.get('technical_errors', []) + rep_dict.get('score_breakdown', []))[:20], ensure_ascii=False)}\n"
                                                    f"Items: {json.dumps(items_payload, ensure_ascii=False)}\n"
                                                    'Return strictly a JSON object: {"items": [{"sr_no": 1, "question": "...", "syllabus_subpoint": "...", "reason": "..."}]}'
                                                )
                                                res_j = call_layer5_llm(p_mcq, ai_provider, api_keys, {"items": []})
                                                raw_items = res_j if isinstance(res_j, list) else (res_j.get("items", []) if isinstance(res_j, dict) else [])
                                                fixed_map = {}
                                                for x in raw_items:
                                                    if isinstance(x, dict) and x.get("sr_no") is not None:
                                                        m_num = re.search(r"\d+", str(x["sr_no"]))
                                                        if m_num:
                                                            fixed_map[int(m_num.group(0))] = x
                                                return [fixed_map.get(b[2], {"question": b[3], "syllabus_subpoint": b[4]}) for b in batch_items]

                                            out_bytes, stats = auto_clean_mcq_workbook(m_bytes, audit_res=r1_parsed, llm_rephrase_fn=_batch_mcq_llm_fn)
                                            wb = openpyxl.load_workbook(io.BytesIO(out_bytes))
                                            # Populate Model Answer Key on Subjective sheet if present and missing answers
                                            subj_sheets = [s for s in wb.sheetnames if "subjective" in s.lower()]
                                            try:
                                              if subj_sheets and ai_provider.startswith("Deterministic"):
                                                ws_sub = wb[subj_sheets[0]]
                                                s_hdrs = [str(ws_sub.cell(1, c).value or "").strip().lower() for c in range(1, ws_sub.max_column + 1)]
                                                if "question" in s_hdrs and not any("answer" in h or "solution" in h for h in s_hdrs):
                                                    q_c = s_hdrs.index("question") + 1
                                                    sr_c = (s_hdrs.index("sr. no.") + 1) if "sr. no." in s_hdrs else 1
                                                    sp_c = next((i + 1 for i, h in enumerate(s_hdrs) if "subpoint" in h or "topic" in h), None)
                                                    ans_c = ws_sub.max_column + 1
                                                    ws_sub.cell(1, ans_c, value="Model Answer / Key Points")
                                                    ws_log_ref = wb["Audit_Change_Log"] if "Audit_Change_Log" in wb.sheetnames else None
                                                    mcq_lookup = {}
                                                    for ms_n in [s for s in wb.sheetnames if "mcq" in s.lower()]:
                                                        ws_m = wb[ms_n]
                                                        mh = [str(ws_m.cell(1, c).value or "").strip().lower() for c in range(1, ws_m.max_column + 1)]
                                                        msp_c = next((i + 1 for i, h in enumerate(mh) if "subpoint" in h), None)
                                                        mans_c = next((i + 1 for i, h in enumerate(mh) if "correct answer" in h), None)
                                                        if msp_c and mans_c:
                                                            for mr in range(2, ws_m.max_row + 1):
                                                                sp_k = str(ws_m.cell(mr, msp_c).value or "").strip()[:12].lower()
                                                                av = str(ws_m.cell(mr, mans_c).value or "").strip()
                                                                if sp_k and av:
                                                                    mcq_lookup.setdefault(sp_k, []).append(av)
                                                    for r_i in range(2, ws_sub.max_row + 1):
                                                        q_val = str(ws_sub.cell(r_i, q_c).value or "").strip()
                                                        if not q_val:
                                                            continue
                                                        sp_val = str(ws_sub.cell(r_i, sp_c).value or "").strip() if sp_c else ""
                                                        pts = mcq_lookup.get(sp_val[:12].lower(), [])[:3]
                                                        ma_txt = f"Key Points ({sp_val}): " + "; ".join(pts) if pts else f"Structured UGC Rubric Answer covering {sp_val or q_val[:60]}: (1) Core definition & framework; (2) Analytical mechanism; (3) Practical business application."
                                                        ws_sub.cell(r_i, ans_c, value=ma_txt)
                                                        stats["metadata_realigned"] = stats.get("metadata_realigned", 0) + 1
                                                        if ws_log_ref is not None:
                                                            ws_log_ref.append([subj_sheets[0].strip(), r_i, ws_sub.cell(r_i, sr_c).value or (r_i - 1), "Added Deterministic Model Answer Key per L4 Finding", "(missing)", ma_txt[:110]])
                                              elif subj_sheets and not ai_provider.startswith("Deterministic"):
                                                ws_sub = wb[subj_sheets[0]]
                                                s_hdrs = [str(ws_sub.cell(1, c).value or "").strip().lower() for c in range(1, ws_sub.max_column + 1)]
                                                if "question" in s_hdrs and not any("answer" in h or "solution" in h for h in s_hdrs):
                                                    q_c = s_hdrs.index("question") + 1
                                                    sr_c = (s_hdrs.index("sr. no.") + 1) if "sr. no." in s_hdrs else 1
                                                    ans_c = ws_sub.max_column + 1
                                                    ws_sub.cell(1, ans_c, value="Model Answer / Key Points")
                                                    ws_log_ref = wb["Audit_Change_Log"] if "Audit_Change_Log" in wb.sheetnames else None
                                                    for chunk_start in range(2, ws_sub.max_row + 1, 20):
                                                        chunk_q = []
                                                        for r_i in range(chunk_start, min(chunk_start + 20, ws_sub.max_row + 1)):
                                                            q_val = str(ws_sub.cell(r_i, q_c).value or "").strip()
                                                            sr_val = ws_sub.cell(r_i, sr_c).value or (r_i - 1)
                                                            if q_val:
                                                                chunk_q.append({"row": r_i, "sr_no": sr_val, "question": q_val})
                                                        if chunk_q:
                                                            p_sub = (
                                                                "Generate concise, UGC-aligned academic model answer key points (3-4 bullet points per question) for these subjective questions.\n"
                                                                f"Questions: {json.dumps(chunk_q, ensure_ascii=False)}\n"
                                                                'Return strictly JSON: {"answers": [{"row": 2, "model_answer": "..."}]}'
                                                            )
                                                            ans_res = call_layer5_llm(p_sub, ai_provider, api_keys, {"answers": []})
                                                            raw_ans = ans_res if isinstance(ans_res, list) else (ans_res.get("answers", []) if isinstance(ans_res, dict) else [])
                                                            ans_map = {}
                                                            for a in raw_ans:
                                                                if isinstance(a, dict) and a.get("row") is not None:
                                                                    m_r = re.search(r"\d+", str(a["row"]))
                                                                    if m_r:
                                                                        ans_map[int(m_r.group(0))] = str(a.get("model_answer", "")).strip()
                                                            for item_q in chunk_q:
                                                                ma_txt = ans_map.get(item_q["row"], "")
                                                                if ma_txt:
                                                                    ws_sub.cell(item_q["row"], ans_c, value=ma_txt)
                                                                    stats["metadata_realigned"] = stats.get("metadata_realigned", 0) + 1
                                                                    if ws_log_ref is not None:
                                                                        ws_log_ref.append([subj_sheets[0].strip(), item_q["row"], item_q["sr_no"], "Added Model Answer Key per L4 Finding", "(missing)", ma_txt[:110]])
                                            except Exception as _sub_err:
                                                st.warning(f"Subjective model answer generation partial/skipped: {_sub_err}")
                                            ws_b = wb.create_sheet(title="L4_Report_v1_Baseline")
                                            ws_b.append(["Layer-4 Report File", r_fname])
                                            ws_b.append(["Baseline Score (R1)", str(r1_parsed.get("overall_score", ""))])
                                            ws_b.append(["Total L4 Findings", r1_parsed.get("total_findings", 0)])
                                            ws_b.append(["Headers Fixed", stats.get("headers_fixed", 0)])
                                            ws_b.append(["Keys Normalized", stats.get("keys_normalized", 0)])
                                            ws_b.append(["Metadata Realigned", stats.get("metadata_realigned", 0)])
                                            ws_b.append(["Duplicates Removed", stats.get("duplicates_removed", 0)])
                                            b_io = io.BytesIO()
                                            wb.save(b_io)
                                            final_bytes = b_io.getvalue()
                                            out_name = f"updated_{sanitize_drive_name(re.sub(r"^updated_", "", os.path.splitext(os.path.basename((m_fname or topic or "Manuscript").strip()))[0], flags=re.I), "Manuscript")}.xlsx"
                                            mime_t = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                            edits_cnt = sum(stats.get(k, 0) for k in ("headers_fixed", "keys_normalized", "metadata_realigned", "duplicates_removed", "banners_stripped", "stems_diversified"))
                                            st_lbl = f"Remediated v{cyc_n} ({edits_cnt} fixes | R1={r1_parsed.get('overall_score', '')})"
                                        else:
                                            ch_txt = extract_manuscript_text(m_bytes, m_fname)
                                            topic = resolve_clean_unit_title(topic, ch_txt, m_fname)
                                            fb = build_deterministic_remediation_payload(topic, subj, ch_txt, r1_parsed)
                                            _is_templates_only = not _run_manuscript
                                            if _is_templates_only:
                                                if not _univ_tpl_registry:
                                                    raise ValueError("Paste a University Format Repository Folder URL in the left sidebar to run Templates-Only mode.")
                                                _existing_l5_url = ""
                                                if l5_link_idx is not None:
                                                    _st_safe_r = selected_tab.replace("'", "''")
                                                    from layer5_cloud import col_idx_to_a1 as _c2a1_r
                                                    _prev_l5 = sheets_svc.spreadsheets().values().get(
                                                        spreadsheetId=tracker_id,
                                                        range=f"'{_st_safe_r}'!{_c2a1_r(l5_link_idx)}{s_row}",
                                                    ).execute().get("values", [])
                                                    if _prev_l5 and _prev_l5[0]:
                                                        _existing_l5_url = str(_prev_l5[0][0]).strip()
                                                _src_upd_id = extract_drive_id(_existing_l5_url) or extract_drive_id(item.get("_ms_url", item.get("Manuscript Link", "")))
                                                if not _src_upd_id:
                                                    raise ValueError("No existing Updated Manuscript link found in Layer-5 Remediated Link or Manuscript Link.")
                                                _upd_bytes_existing, _upd_fname_existing = download_drive_file_bytes(drive_svc, _src_upd_id)
                                                if _upd_fname_existing.lower().endswith(".pptx"):
                                                    _fallback_ms_id = extract_drive_id(item.get("_ms_url", item.get("Manuscript Link", "")))
                                                    if _fallback_ms_id and _fallback_ms_id != _src_upd_id:
                                                        _upd_bytes_existing, _upd_fname_existing = download_drive_file_bytes(drive_svc, _fallback_ms_id)
                                                _extra_links = run_university_deliverables_for_row(
                                                    drive_svc=drive_svc,
                                                    sheets_svc=sheets_svc,
                                                    spreadsheet_id=tracker_id,
                                                    tab_name=selected_tab,
                                                    header_row_1idx=hdr_row_1idx,
                                                    data_row_1idx=s_row,
                                                    headers_list=None,
                                                    university_name=item.get("_univ", item.get("University", "")),
                                                    program_name=item.get("_prog", item.get("Program", "")),
                                                    subject_name=subj,
                                                    topic_title=topic,
                                                    orig_filename=_upd_fname_existing,
                                                    updated_manuscript_bytes=_upd_bytes_existing,
                                                    target_folder_id=target_folder_id,
                                                    hierarchy=hierarchy,
                                                    cycle_num=cyc_n,
                                                    ts_str=ts,
                                                    ai_provider=ai_provider,
                                                    api_keys=api_keys,
                                                    template_registry=_univ_tpl_registry,
                                                    target_deliverable_type=_row_deliv_type,
                                                )
                                                _gen_summary = ", ".join(f"{k}" for k in _extra_links.keys()) or "No matching templates"
                                                batch_logs.append({
                                                    "Sheet Row": s_row,
                                                    "Subject": subj,
                                                    "Topic / Unit": topic,
                                                    "Status": f"Templates Generated ({_gen_summary})",
                                                    "Updated Manuscript Link": _existing_l5_url or item.get("_ms_url", ""),
                                                })
                                                continue

                                            # Always remediate manuscript first (updated_<original>), then generate Deliverable_<original>

                                            if _is_src_pptx:
                                                final_bytes = remediate_pptx_bytes(
                                                    m_bytes,
                                                    program=item.get("_prog", "MBA"),
                                                    subject=subj,
                                                    module_lbl=topic,
                                                    title=topic,
                                                    r1_parsed=r1_parsed,
                                                    ai_provider=ai_provider,
                                                    api_keys=api_keys,
                                                )
                                                out_name = f"updated_{sanitize_drive_name(re.sub(r"^updated_", "", os.path.splitext(os.path.basename((m_fname or topic or "Manuscript").strip()))[0], flags=re.I), "Manuscript")}.pptx"
                                                mime_t = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                                                st_lbl = f"PPT Remediated v{cyc_n} (R1={r1_parsed.get('overall_score', '')})"
                                                drv_url = upload_to_drive_hierarchy(drive_svc, target_folder_id, hierarchy, out_name, final_bytes, mime_t)
                                                zf.writestr(out_name, final_bytes)
                                                hist_line = f"[Layer-5 v{cyc_n} | {ts} | {st_lbl}] {drv_url}"
                                                sync_layer5_sheet_row(
                                                    sheets_svc=sheets_svc,
                                                    spreadsheet_id=tracker_id,
                                                    tab_name=selected_tab,
                                                    header_row_1idx=hdr_row_1idx,
                                                    data_row_1idx=s_row,
                                                    l5_link_col_0idx=l5_link_idx,
                                                    l5_status_col_0idx=l5_stat_idx,
                                                    remediated_link=drv_url,
                                                    status_text=st_lbl,
                                                    write_headers=(write_l5_hdrs and step_i == 1),
                                                    history_col_0idx=hist_idx,
                                                    history_entry=hist_line,
                                                    write_history_header=(write_hist_hdr and step_i == 1),
                                                )
                                                _extra_pptx_links = {}
                                                if _run_deliverables and _univ_tpl_registry:
                                                    _extra_pptx_links = run_university_deliverables_for_row(
                                                        drive_svc=drive_svc,
                                                        sheets_svc=sheets_svc,
                                                        spreadsheet_id=tracker_id,
                                                        tab_name=selected_tab,
                                                        header_row_1idx=hdr_row_1idx,
                                                        data_row_1idx=s_row,
                                                        headers_list=None,
                                                        university_name=item.get("_univ", item.get("University", "")),
                                                        program_name=item.get("_prog", item.get("Program", "")),
                                                        subject_name=subj,
                                                        topic_title=topic,
                                                        orig_filename=m_fname,
                                                        updated_manuscript_bytes=final_bytes,
                                                        target_folder_id=target_folder_id,
                                                        hierarchy=hierarchy,
                                                        cycle_num=cyc_n,
                                                        ts_str=ts,
                                                        ai_provider=ai_provider,
                                                        api_keys=api_keys,
                                                        template_registry=_univ_tpl_registry,
                                                        target_deliverable_type=_row_deliv_type,
                                                    )
                                                _deliv_tag = f" | Deliverables: {', '.join(_extra_pptx_links.keys())}" if _extra_pptx_links else ""
                                                batch_logs.append({"Sheet Row": s_row, "Subject": subj, "Topic / Unit": topic, "Status": st_lbl + _deliv_tag, "Updated Manuscript Link": drv_url})
                                                continue

                                            if ai_provider.startswith("Deterministic"):
                                                pl = fb
                                                try:
                                                    from layer5_telemetry import record_token_usage
                                                    record_token_usage(ai_provider, api_keys, prompt_chars=len(ch_txt or ""))
                                                except Exception:
                                                    pass
                                            else:
                                                pr = build_surgical_fixit_prompt(topic, subj, ch_txt[:14000], r1_parsed)
                                                import time as _t; _t.sleep(2.5)
                                                pl = call_layer5_llm(pr, ai_provider, api_keys, fb)
                                                pl = {'prose_rewrites': pl} if isinstance(pl, list) else (pl if isinstance(pl, dict) else {})
                                                if not any(pl.get(k) for k in ("prose_rewrites", "cyp_questions", "glossary_terms", "executive_remediation_summary", "technical_and_conceptual_patches", "missing_pedagogical_blocks", "ai_burstiness_rewrites", "diagram_and_citation_addenda")):
                                                    _lerr = st.session_state.get("_l5_last_llm_err", "")
                                                    _pkeys = list(pl.keys()) if isinstance(pl, dict) else type(pl).__name__
                                                    st.warning(f"Row {s_row} ({topic}): LLM returned empty remediation JSON (keys={_pkeys}, err={_lerr!r}); applying domain-aware deterministic fallback.")
                                                    pl = fb
                                                else:
                                                    pl.setdefault("summary_table_rows", fb.get("summary_table_rows", []))
                                                    pl.setdefault("inline_citations", fb.get("inline_citations", []))
                                                    pl["clean_title"] = topic
                                                    # Map Gemini remediation schema keys so Word builder applies audit fixes
                                                    if not pl.get("prose_rewrites") and pl.get("ai_burstiness_rewrites"):
                                                        pl["prose_rewrites"] = pl["ai_burstiness_rewrites"]
                                                    if not pl.get("cyp_questions") and pl.get("missing_pedagogical_blocks"):
                                                        pl["cyp_questions"] = pl["missing_pedagogical_blocks"]
                                                    if not pl.get("glossary_terms") and pl.get("technical_and_conceptual_patches"):
                                                        pl["glossary_terms"] = pl["technical_and_conceptual_patches"]
                                            _bld_res = build_updated_manuscript_bytes(m_bytes, m_fname, topic, subj, pl)
                                            if isinstance(_bld_res, (bytes, bytearray)):
                                                final_bytes, ext_out, mime_t = bytes(_bld_res), ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                                            else:
                                                final_bytes, ext_out, mime_t = _bld_res[0], _bld_res[1], _bld_res[2]
                                            out_name = f"updated_{sanitize_drive_name(re.sub(r"^updated_", "", os.path.splitext(os.path.basename((m_fname or topic or "Manuscript").strip()))[0], flags=re.I), "Manuscript")}{ext_out}"
                                            st_lbl = f"Remediated v{cyc_n} (R1={r1_parsed.get('overall_score', '')})"

                                        zf.writestr(out_name, final_bytes)
                                        drv_link = upload_to_drive_hierarchy(drive_svc, target_folder_id, hierarchy, out_name, final_bytes, mime_t)
                                        hist_line = f"[Layer-5 v{cyc_n} | {ts} | {st_lbl}] {drv_link}"
                                        if l5_mode_idx is not None:
                                            from layer5_cloud import col_idx_to_a1 as _c2a1
                                            _st_safe = selected_tab.replace("'", "''")
                                            sheets_svc.spreadsheets().values().update(spreadsheetId=tracker_id, range=f"'{_st_safe}'!{_c2a1(l5_mode_idx)}{s_row}", valueInputOption="USER_ENTERED", body={"values": [[ai_provider]]}).execute()
                                        sync_layer5_sheet_row(
                                            sheets_svc=sheets_svc,
                                            spreadsheet_id=tracker_id,
                                            tab_name=selected_tab,
                                            header_row_1idx=hdr_row_1idx,
                                            data_row_1idx=s_row,
                                            l5_link_col_0idx=l5_link_idx,
                                            l5_status_col_0idx=l5_stat_idx,
                                            remediated_link=drv_link,
                                            status_text=st_lbl,
                                            write_headers=(write_l5_hdrs and step_i == 1),
                                            history_col_0idx=hist_idx,
                                            history_entry=hist_line,
                                            write_history_header=(write_hist_hdr and step_i == 1),
                                        )
                                        if _run_deliverables and _univ_tpl_registry and ext_out in (".docx", ".pptx"):
                                            _extra_links = run_university_deliverables_for_row(
                                                drive_svc=drive_svc,
                                                sheets_svc=sheets_svc,
                                                spreadsheet_id=tracker_id,
                                                tab_name=selected_tab,
                                                header_row_1idx=hdr_row_1idx,
                                                data_row_1idx=s_row,
                                                headers_list=None,
                                                university_name=item.get("_univ", item.get("University", "")),
                                                program_name=item.get("_prog", item.get("Program", "")),
                                                subject_name=subj,
                                                topic_title=topic,
                                                orig_filename=m_fname,
                                                updated_manuscript_bytes=final_bytes,
                                                target_folder_id=target_folder_id,
                                                hierarchy=hierarchy,
                                                cycle_num=cyc_n,
                                                ts_str=ts,
                                                ai_provider=ai_provider,
                                                api_keys=api_keys,
                                                template_registry=_univ_tpl_registry,
                                                target_deliverable_type=_row_deliv_type,
                                            )
                                        batch_logs.append({"Sheet Row": s_row, "Subject": subj, "Topic / Unit": topic, "Status": st_lbl, "Updated Manuscript Link": drv_link})
                                    except Exception as row_err:
                                        import traceback
                                        st.error(f"Row {s_row} ({topic}) failed: {row_err}")
                                        st.code(traceback.format_exc())
                                        err_txt = f"Error: {str(row_err)[:110]}"
                                        try:
                                            sync_layer5_sheet_row(sheets_svc, tracker_id, selected_tab, hdr_row_1idx, s_row, l5_link_idx, l5_stat_idx, "", err_txt, write_headers=(write_l5_hdrs and step_i == 1))
                                        except Exception:
                                            pass
                                        batch_logs.append({"Sheet Row": s_row, "Subject": subj, "Topic / Unit": topic, "Status": err_txt, "Updated Manuscript Link": ""})
                                    prog_bar.progress(step_i / len(selected_rows))

                            st.success(f"Batch Layer-5 Complete! Saved {len(batch_logs)} updated manuscript(s) to Drive and wrote links into the next columns of Master Tracker.")
                            st.dataframe(pd.DataFrame(batch_logs), use_container_width=True, hide_index=True)
                            st.download_button(
                                "Download All Updated Manuscripts (.zip)",
                                data=zip_buf.getvalue(),
                                file_name=f"Layer5_Updated_Manuscripts_{datetime.now().strftime('%Y%m%d_%H%M')}.zip",
                                mime="application/zip",
                                type="primary",
                                use_container_width=True,
                            )
            except Exception as exc:
                st.error(f"Could not read Master Tracker Google Sheet: {exc}")

with tab_mcq:
    st.subheader("Single MCQ / QB Excel Remediator (Layer-4 Report v1 Gated)")
    c1, c2 = st.columns(2)
    mcq_up = c1.file_uploader("Slot 1 (Required): Original MCQ / QB Workbook (.xlsx, .xlsm)", type=["xlsx", "xlsm"], key="l5_mcq_up")
    mcq_drv = c1.text_input("Or paste Google Drive / Sheet URL for MCQ Workbook", key="l5_mcq_drv", disabled=(drive_svc is None))
    rep1_up = c2.file_uploader("Slot 2 (Required): Layer-4 QA Audit Report (.docx)", type=["docx"], key="l5_mcq_rep_up")
    rep1_drv = c2.text_input("Or paste Google Drive URL for Layer-4 Report (.docx)", key="l5_mcq_rep_drv", disabled=(drive_svc is None))

    mcq_bytes, mcq_name = _resolve_input_asset(mcq_up, mcq_drv, drive_svc)
    rep1_bytes, rep1_name = _resolve_input_asset(rep1_up, rep1_drv, drive_svc)

    if rep1_bytes:
        r1_mcq = parse_layer4_docx_report(rep1_bytes)
        st.success(f"Layer-4 Report v1 Verified ({rep1_name}): {r1_mcq['total_findings']} findings extracted | Score: {r1_mcq['overall_score']}")
    elif mcq_bytes:
        st.warning("Remediation Locked: Provide the matching Layer-4 QA Audit Report (.docx) in Slot 2 to unlock MCQ fixes.")

    if st.button("Run Layer-4 Report-Anchored MCQ Remediation (Cleaned .xlsx)", type="primary", use_container_width=True, disabled=not (mcq_bytes and rep1_bytes)):
        with st.spinner("Remediating MCQ workbook against Layer-4 Report v1 baseline..."):
            r1_mcq = parse_layer4_docx_report(rep1_bytes)
            cleaned_bytes, stats = auto_clean_mcq_workbook(mcq_bytes, audit_res=r1_mcq)
            wb = openpyxl.load_workbook(io.BytesIO(cleaned_bytes))
            ws = wb.create_sheet(title="L4_Report_v1_Baseline")
            ws.append(["Layer-4 Report File", rep1_name])
            ws.append(["Baseline Score (R1)", str(r1_mcq.get("overall_score", ""))])
            ws.append(["Baseline Verdict (R1)", str(r1_mcq.get("verdict", ""))])
            ws.append(["Total L4_Report_v1 Findings", r1_mcq.get("total_findings", 0)])
            ws.append(["Headers Fixed", stats.get("headers_fixed", 0)])
            ws.append(["Keys Normalized", stats.get("keys_normalized", 0)])
            ws.append(["Metadata Realigned", stats.get("metadata_realigned", 0)])
            ws.append(["Duplicates Removed", stats.get("duplicates_removed", 0)])
            out_b = io.BytesIO()
            wb.save(out_b)
            cleaned_bytes = out_b.getvalue()

        out_fname = "updated_" + (mcq_name if mcq_name.lower().endswith(".xlsx") else mcq_name + ".xlsx")
        st.success("Updated workbook ready with Audit_Change_Log & L4_Report_v1_Baseline! Re-upload into Layer-4 to verify Report v2.")
        st.download_button(f"Download {out_fname}", data=cleaned_bytes, file_name=out_fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
        if drive_svc and target_folder_id:
            link = upload_file_to_drive(drive_svc, target_folder_id, out_fname, cleaned_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.markdown(f"**Synced Updated Workbook to Google Drive:** [{out_fname}]({link})")

with tab_slm:
    st.subheader("Aspect 1: Unit & PPTX Remediation (Track A) & Audit-Verified Enrichment (Track B)")
    ca, cb = st.columns(2)
    slm_title = ca.text_input("Chapter / Unit / Deck Title", value="Unit 1: Core Concepts", key="l5_u_title")
    slm_subj = cb.text_input("Course / Subject Name", value="Data Science & Analytics", key="l5_u_subj")

    u1, u2 = st.columns(2)
    man_up = u1.file_uploader("Slot 1 (Required): Original Manuscript (.docx, .pdf, .pptx, .txt)", type=["docx", "pdf", "pptx", "txt"], key="l5_u_man")
    man_drv = u1.text_input("Or paste Google Drive URL for Manuscript", key="l5_u_man_drv", disabled=(drive_svc is None))
    rep2_up = u2.file_uploader("Slot 2 (Required): Layer-4 QA Audit Report (.docx)", type=["docx"], key="l5_u_rep")
    rep2_drv = u2.text_input("Or paste Google Drive URL for Layer-4 Report (.docx)", key="l5_u_rep_drv", disabled=(drive_svc is None))

    man_bytes, man_name = _resolve_input_asset(man_up, man_drv, drive_svc)
    rep2_bytes, rep2_name = _resolve_input_asset(rep2_up, rep2_drv, drive_svc)

    r1_slm = None
    score_num = 0.0
    if rep2_bytes:
        r1_slm = parse_layer4_docx_report(rep2_bytes)
        m_sc = re.search(r"(\d+(?:\.\d+)?)", str(r1_slm.get("overall_score", "")))
        score_num = float(m_sc.group(1)) if m_sc else 0.0
        st.success(f"Layer-4 Report v1 Verified ({rep2_name}): Score = {r1_slm['overall_score']} | {r1_slm['total_findings']} findings extracted")
    elif man_bytes:
        st.warning("Remediation & Enrichment Locked: Upload the Layer-4 QA Audit Report (.docx) in Slot 2.")

    col_ta, col_tb = st.columns(2)
    with col_ta:
        st.markdown("#### Track A: Surgical Auto-Remediation (Full Updated Manuscript)")
        if st.button("Generate Track A Fix-It Draft (Human Preview)", type="primary", use_container_width=True, disabled=not (man_bytes and rep2_bytes)):
            ch_text = extract_manuscript_text(man_bytes, man_name)
            fallback_fix = {
                "executive_summary": f"Deterministic remediation scaffold anchored to {r1_slm['total_findings']} Layer-4 Report v1 findings.",
                "prose_rewrites": [{"section": slm_title, "issue": f, "original_excerpt": "Flagged in Layer-4 Report v1", "revised_text": f"Revised academic prose addressing: {f}"} for f in (r1_slm.get("technical_errors", [])[:5] or ["Improve Bloom cognitive depth and academic cadence."])],
                "cyp_questions": [{"question": f"Explain the core principles of {slm_title} with an applied industry example.", "answer": "Model answer aligned to course learning outcomes."}],
                "glossary_terms": [{"term": slm_title, "definition": "Core instructional unit validated against institutional rubric."}],
            }
            with st.spinner("Drafting Track A Surgical Fix-It items..."):
                prompt = build_surgical_fixit_prompt(slm_title, slm_subj, ch_text[:45000], r1_slm)
                st.session_state["l5_staged_fix"] = call_layer5_llm(prompt, ai_provider, api_keys, fallback_fix)

        if st.session_state.get("l5_staged_fix"):
            staged = st.session_state["l5_staged_fix"]
            approved_rewrites = []
            for idx, rw in enumerate(staged.get("prose_rewrites", [])):
                if st.checkbox(f"Approve Fix #{idx+1}: {rw.get('issue', 'Prose Fix')[:85]}", value=True, key=f"l5_chk_{idx}"):
                    approved_rewrites.append(rw)
            if st.button("Compile Full Updated Manuscript", use_container_width=True):
                final_payload = dict(staged)
                final_payload["prose_rewrites"] = approved_rewrites
                _bld_res2 = build_updated_manuscript_bytes(man_bytes, man_name, slm_title, slm_subj, final_payload)
                if isinstance(_bld_res2, (bytes, bytearray)):
                    upd_bytes, ext_o, mime_o = bytes(_bld_res2), ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                else:
                    upd_bytes, ext_o, mime_o = _bld_res2[0], _bld_res2[1], _bld_res2[2]
                safe_n = sanitize_drive_name(slm_title, "Unit")
                fn_out = f"updated_{sanitize_drive_name(os.path.splitext(os.path.basename((man_name or slm_title or 'Manuscript').strip()))[0], 'Manuscript')}{ext_o}"
                st.download_button(f"Download {fn_out}", data=upd_bytes, file_name=fn_out, mime=mime_o, type="primary", use_container_width=True)
                if drive_svc and target_folder_id:
                    lnk = upload_file_to_drive(drive_svc, target_folder_id, fn_out, upd_bytes, mime_o)
                    st.markdown(f"**Synced Updated Manuscript to Google Drive:** [{fn_out}]({lnk})")

    with col_tb:
        st.markdown("#### Track B: Audit-Verified Creative Enrichment & PPTX Animation")
        track_b_unlocked = bool(man_bytes and rep2_bytes and (score_num >= 85.0 or "accept" in r1_slm.get("verdict", "").lower() or "pass" in r1_slm.get("verdict", "").lower()))
        if rep2_bytes and not track_b_unlocked:
            st.warning(f"Track B Locked: Layer-4 Report v1 score ({r1_slm['overall_score']}) is below 85%. Run Track A remediation first.")
        pptx_trans = st.selectbox("PPTX Slide Transition Style", ["fade", "push"], key="l5_pptx_trans", disabled=not track_b_unlocked)
        if st.button("Generate Track B Enriched Deliverable", type="primary", use_container_width=True, disabled=not track_b_unlocked):
            safe_n = sanitize_drive_name(slm_title, "Unit")
            if man_name.lower().endswith(".pptx"):
                prs = pptx.Presentation(io.BytesIO(man_bytes))
                for slide in prs.slides:
                    if not slide.has_notes_slide:
                        _ = slide.notes_slide
                    prev = slide.notes_slide.notes_text_frame.text or ""
                    slide.notes_slide.notes_text_frame.text = f"{prev}\n[Layer-5 Track B Verified | Transition: {pptx_trans} | Brand: {brand_cfg['name']}]".strip()
                p_buf = io.BytesIO()
                prs.save(p_buf)
                fn_p = f"{safe_n}_Enriched_Animated.pptx"
                st.download_button(f"Download {fn_p}", data=p_buf.getvalue(), file_name=fn_p, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary", use_container_width=True)
            else:
                enr_payload = {
                    "executive_summary": f"Track B Creative Enrichment for {slm_title} ({brand_cfg['name']})",
                    "prose_rewrites": [{"section": "Visual Infographic & Callout Card", "issue": "Learner Engagement", "original_excerpt": slm_title, "revised_text": f"[Callout Card - {brand_cfg['name']}]: Key Takeaways & Industry Caselet for {slm_title}."}],
                    "cyp_questions": [{"question": f"[QR Micro-Quiz] Apply the main framework from {slm_title}.", "answer": "Step-by-step rubric solution."}],
                    "glossary_terms": [{"term": f"{slm_title} Framework", "definition": "Verified academic concept enriched with visual callout."}],
                }
                enr_docx = build_surgical_fixit_docx(f"{slm_title} (Enriched Edition)", slm_subj, enr_payload)
                fn_e = f"{safe_n}_Enriched_Approved.docx"
                st.download_button(f"Download {fn_e}", data=enr_docx, file_name=fn_e, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

with tab_book:
    st.subheader("Aspect 2: 1-to-N Complete Mirrored SLM Book Compiler (.docx)")
    b1, b2, b3, b4 = st.columns(4)
    prog_name = b1.text_input("Program Name", value="MBA / M.Sc. Data Science", key="l5_bk_prog")
    crs_name = b2.text_input("Course Name", value="Essentials of Data Science", key="l5_bk_crs")
    crs_code = b3.text_input("Course Code", value="DSC-501", key="l5_bk_code")
    crs_cred = b4.text_input("Credits", value="4 Credits", key="l5_bk_cred")
    g_col, co_col = st.columns(2)
    gov_board = g_col.text_area("Editorial Governance Board", value="Chair: Dean of Academics\nSubject Matter Editor: Senior Faculty Lead\nQuality Assurance: Layer-4/5 Academic QA Board", height=100)
    co_raw = co_col.text_area("Course Objectives (CO1-CO5, one per line)", value="Analyze structured and unstructured datasets.\nApply statistical and machine learning models.\nEvaluate model performance and ethical governance.", height=100)
    unit_ups = st.file_uploader("Upload 2 or more Approved Unit .docx Files (in sequence)", type=["docx"], accept_multiple_files=True, key="l5_bk_units")
    if st.button("Compile Complete Mirrored SLM Book (.docx)", type="primary", use_container_width=True, disabled=not (unit_ups and len(unit_ups) >= 2)):
        with st.spinner("Compiling print-ready mirrored book..."):
            units_seq = [(f"Block 1 - Unit {i}", uf.name.rsplit(".", 1)[0], uf.getvalue()) for i, uf in enumerate(unit_ups, start=1)]
            book_bytes = build_complete_mirrored_book_docx(brand_cfg, prog_name, crs_name, crs_code, crs_cred, gov_board, co_raw.splitlines(), units_seq)
        bk_fname = f"{sanitize_drive_name(crs_code)}_{sanitize_drive_name(crs_name)}_Complete_Book.docx"
        st.success("Complete Mirrored Book compiled! Open in Word and press Ctrl+A then F9 to refresh Master Index page numbers.")
        st.download_button(f"Download {bk_fname}", data=book_bytes, file_name=bk_fname, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

with tab_subj:
    st.subheader("Aspect 3: Subject-Wide Cumulative QA Dossier & Release Certificate")
    s1, s2, s3 = st.columns(3)
    s_prog = s1.text_input("Program Name", value="MBA / M.Sc. Data Science", key="l5_s_prog")
    s_code = s2.text_input("Subject Code", value="DSC-501", key="l5_s_code")
    s_name = s3.text_input("Subject Name", value="Essentials of Data Science", key="l5_s_name")
    sub_reps = st.file_uploader("Upload All Layer-4 QA Audit Reports (.docx) for this Subject", type=["docx"], accept_multiple_files=True, key="l5_sub_reps")
    if st.button("Generate Cumulative Subject QA & Enrichment Dossier", type="primary", use_container_width=True, disabled=not sub_reps):
        parsed_list = []
        for rf in sub_reps:
            pr = parse_layer4_docx_report(rf.getvalue())
            pr["filename"] = rf.name
            fn_up = rf.name.upper()
            pr["asset_type"] = next((t for t in ("MCQ", "QB", "PPT", "FAQ") if t in fn_up), "SLM")
            parsed_list.append(pr)
        xl_bytes, cert_bytes, avg_sc = build_subject_cumulative_dossier(brand_cfg, s_prog, s_code, s_name, parsed_list)
        st.success(f"Subject Dossier Generated | Deliverables: {len(parsed_list)} | Cumulative QA Score: {avg_sc}%")
        d1, d2 = st.columns(2)
        d1.download_button(f"Download {s_code}_Cumulative_QA_Dossier.xlsx", data=xl_bytes, file_name=f"{s_code}_Cumulative_QA_Dossier.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
        d2.download_button(f"Download {s_code}_Subject_QA_Release_Certificate.docx", data=cert_bytes, file_name=f"{s_code}_Subject_QA_Release_Certificate.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)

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
                key="layer5_app_s0_src_mode",
            )

            l0_syl_bytes, l0_syl_name = None, ""
            l0_struct_bytes, l0_struct_name = None, ""

            if l0_mode == "Google Drive / Docs / Sheets Link":
                c_u1, c_u2 = st.columns(2)
                with c_u1:
                    l0_syl_url = st.text_input(
                        "1. Paste Syllabus URL (Drive PDF / Doc / Sheet / CSV / TXT)",
                        placeholder="https://drive.google.com/file/d/... or https://docs.google.com/...",
                        key="layer5_app_s0_syl_url",
                    )
                with c_u2:
                    l0_struct_url = st.text_input(
                        "2. Paste Structure URL (Google Doc / Sheet / Drive File)",
                        placeholder="https://docs.google.com/document/d/... or https://docs.google.com/spreadsheets/d/...",
                        key="layer5_app_s0_doc_url",
                    )
            else:
                c_l0_1, c_l0_2 = st.columns(2)
                with c_l0_1:
                    l0_syl_file = st.file_uploader(
                        "1. Upload Official Syllabus (PDF / DOC / DOCX / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="layer5_app_s0_syl",
                    )
                    if l0_syl_file is not None:
                        l0_syl_bytes, l0_syl_name = l0_syl_file.getvalue(), l0_syl_file.name
                with c_l0_2:
                    l0_struct_file = st.file_uploader(
                        "2. Upload Content Team Structure (DOCX / DOC / PDF / TXT / Excel / CSV)",
                        type=['pdf', 'docx', 'doc', 'txt', 'xlsx', 'xls', 'csv'],
                        key="layer5_app_s0_doc",
                    )
                    if l0_struct_file is not None:
                        l0_struct_bytes, l0_struct_name = l0_struct_file.getvalue(), l0_struct_file.name

            l0_subj_input = st.text_input(
                "Subject Name (optional — auto-detected from Structure filename if left blank)",
                value="",
                key="layer5_app_s0_subj",
            )

            if st.button("Verify Structure Against Syllabus (Stage 0)", key="layer5_app_s0_btn", type="primary"):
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
                    key="layer5_app_s0_dl",
                )
        st.markdown("---")
    except Exception:
        pass

try:
    from layer5_telemetry import render_token_analytics_panel
    render_token_analytics_panel(
        sheets_svc=st.session_state.get("l5_sheets_svc"),
        tracker_id=st.session_state.get("l5_tracker_id", ""),
    )
except Exception as _tel_err:
    st.warning(f"Telemetry panel notice: {_tel_err}")

# === SAFE QB AUTO-ROUTING & SYLLABUS FILTER (NON-DESTRUCTIVE) ===
def _is_qb_filename(_name: str) -> bool:
    """Return True if filename clearly indicates a Question Bank / MCQ / Descriptive sheet."""
    _n = str(_name or "").lower()
    return (
        _n.endswith((".xlsx", ".xls", ".csv"))
        or any(k in _n for k in ("mcq", "descriptive", "question bank", "_qb", "-qb", " qb"))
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


# --- Gemini Token Usage Index ---
try:
    with st.expander("Gemini Token Usage Index (Date / Month / Quarter / 6-Month / FY)", expanded=False):
        from token_usage_logger import render_token_usage_index
        render_token_usage_index(None, st.secrets.get("TOKEN_LOG_SHEET_ID", ""))
except Exception as _tok_ui_err:
    pass

# --- Sidebar Logout Control ---
with st.sidebar:
    st.divider()
    if st.button("Logout", key="sidebar_logout_btn", use_container_width=True):
        for _k in list(st.session_state.keys()):
            if any(_tok in _k.lower() for _tok in ("auth", "user", "role", "login", "token", "email", "session")):
                st.session_state.pop(_k, None)
        st.rerun()
