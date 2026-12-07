import json, tempfile
from dataclasses import asdict
from pathlib import Path
import streamlit as st
from offline_slm_auditor import run_deterministic_audit, export_qa_docx

st.set_page_config(page_title="Zero-Key SLM Pre-Audit Gate", layout="wide")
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