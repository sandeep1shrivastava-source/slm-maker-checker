import io
import json
import streamlit as st
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

# Modular Project Services (V2 Access Manager)
from services.access_manager_v2 import (
    load_access_config_v2,
    authenticate_user_v2,
    register_user_with_password,
    add_university_v2,
    add_program_with_fields,
    get_programs_for_university_v2
)
from services.unified_engine import run_stage_1_maker, run_stage_2_checker, run_stage_3_prompt_audit
from services.depository_manager import list_manuscripts, park_manuscript, update_manuscript_review

# -------------------------------------------------------------
# PAGE CONFIGURATION
# -------------------------------------------------------------
st.set_page_config(
    page_title="Academic Content Pipeline V2 (Credentials & Metadata)",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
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

# -------------------------------------------------------------
# 12-PARAMETER ACADEMIC QA FRAMEWORK DEFINITION
# -------------------------------------------------------------
QA_12_PARAMETERS = [
    {"id": 1, "name": "Syllabus & Curriculum Mapping", "weight": 10, "desc": "Alignment of all draft units/topics to the prescribed university syllabus."},
    {"id": 2, "name": "Bloom's Taxonomy & Action Verbs", "weight": 10, "desc": "Adequacy of cognitive action verbs across learning outcomes and assessments."},
    {"id": 3, "name": "Conceptual Depth & Pedagogical Rigor", "weight": 10, "desc": "Technical thoroughness, conceptual depth, and academic sufficiency."},
    {"id": 4, "name": "Real-world Case Studies & Applications", "weight": 8, "desc": "Inclusion of illustrative real-world examples, corporate scenarios, or case studies."},
    {"id": 5, "name": "Quadrant-II Structural Architecture", "weight": 8, "desc": "Compliance with UGC/DEB self-learning material pedagogical flow."},
    {"id": 6, "name": "Self-Assessment & Formative Review Questions", "weight": 8, "desc": "Quality of self-assessment questions, MCQs, and reflective exercises."},
    {"id": 7, "name": "Factual & Theoretical Accuracy", "weight": 10, "desc": "Verification of domain formulas, theorems, dates, data, and claims."},
    {"id": 8, "name": "Originality, Attribution & Non-Hallucination", "weight": 10, "desc": "Zero unverified AI assertions, phantom citations, or unattributed blocks."},
    {"id": 9, "name": "Academic Tone, Style & Language Clarity", "weight": 6, "desc": "Objective scholarly voice, clarity of prose, grammatical precision."},
    {"id": 10, "name": "Key Takeaways & Summary Synthesis", "weight": 6, "desc": "Clarity of unit summaries, review checklists, and concept recaps."},
    {"id": 11, "name": "Benchmark & Reference Adherence", "weight": 8, "desc": "Direct correlation to prescribed university benchmark texts and references."},
    {"id": 12, "name": "Pedagogical Scaffolding & Formatting", "weight": 6, "desc": "Use of formatting, tables, highlight callouts, and visual cues."}
]

# -------------------------------------------------------------
# SAFE DOCUMENT EXTRACTION & FORMAT DETECTION
# -------------------------------------------------------------
def extract_text_safely(file_input) -> str:
    if file_input is None:
        return ""
    fname = getattr(file_input, "name", "").lower()
    
    if hasattr(file_input, "getvalue"):
        raw_data = file_input.getvalue()
    elif hasattr(file_input, "read"):
        raw_data = file_input.read()
    else:
        raw_data = file_input

    if fname.endswith(".docx") or (isinstance(raw_data, bytes) and raw_data.startswith(b"PK")):
        try:
            doc = Document(io.BytesIO(raw_data))
            text_blocks = []
            for p in doc.paragraphs:
                if p.text.strip():
                    text_blocks.append(p.text.strip())
            for tbl in doc.tables:
                for row in tbl.rows:
                    row_vals = [c.text.strip() for c in row.cells if c.text.strip()]
                    if row_vals:
                        text_blocks.append(" | ".join(row_vals))
            return "\n".join(text_blocks)
        except Exception:
            pass

    if isinstance(raw_data, bytes):
        try:
            return raw_data.decode("utf-8")
        except Exception:
            return raw_data.decode("latin-1", errors="ignore")
    return str(raw_data)

def extract_styles_from_reference(ref_file):
    font_name = 'Arial'
    font_size = Pt(11)
    alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    if not ref_file or not getattr(ref_file, "name", "").lower().endswith(".docx"):
        return font_name, font_size, alignment
        
    try:
        raw_data = ref_file.getvalue() if hasattr(ref_file, "getvalue") else ref_file.read()
        if hasattr(ref_file, "seek"): 
            ref_file.seek(0)
        
        ref_doc = Document(io.BytesIO(raw_data))
        for p in ref_doc.paragraphs:
            if p.text.strip():
                if p.alignment is not None:
                    alignment = p.alignment
                for r in p.runs:
                    if r.font.name:
                        font_name = r.font.name
                    if r.font.size:
                        font_size = r.font.size
                break
    except Exception:
        pass
        
    return font_name, font_size, alignment

# -------------------------------------------------------------
# STAGE 1: DELIVERABLE MANUSCRIPT DOCX BUILDER
# -------------------------------------------------------------
def build_manuscript_docx(title: str, content: str, ref_file=None, metadata: dict = None) -> io.BytesIO:
    doc = Document()
    font_name, font_size, user_alignment = extract_styles_from_reference(ref_file)
    
    style = doc.styles['Normal']
    style.font.name = font_name
    style.font.size = font_size

    for s in doc.sections:
        s.top_margin = Inches(1.0)
        s.bottom_margin = Inches(1.0)
        s.left_margin = Inches(1.0)
        s.right_margin = Inches(1.0)

    p_title = doc.add_paragraph()
    r_title = p_title.add_run(title)
    r_title.bold = True
    r_title.font.size = Pt(16)
    r_title.font.color.rgb = RGBColor(0, 51, 102)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if metadata:
        meta_p = doc.add_paragraph()
        meta_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        spec_text = f"Track: {metadata.get('specialization', 'N/A')} | Dept: {metadata.get('department', 'N/A')}"
        r_meta = meta_p.add_run(spec_text)
        r_meta.font.size = Pt(9.5)
        r_meta.font.italic = True
        r_meta.font.color.rgb = RGBColor(100, 100, 100)

    doc.add_paragraph("―" * 50)
    for block in content.split("\n\n"):
        if block.strip():
            p = doc.add_paragraph(block.strip())
            p.alignment = user_alignment

    stream = io.BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream

# -------------------------------------------------------------
# REALISTIC QA SCORING LOGIC
# -------------------------------------------------------------
def calculate_realistic_score(weight: float, related_errors: list) -> float:
    score = float(weight)
    for e in related_errors:
        sev = str(e.get("severity", "")).lower()
        if "critical" in sev:
            score -= (weight * 0.40)
        elif "high" in sev or "major" in sev:
            score -= (weight * 0.20)
        else:
            score -= (weight * 0.10)
    return max(0.0, round(score, 1))

# -------------------------------------------------------------
# STAGE 2: 12-QA EXCEL WORKBOOK GENERATOR (WITH PROGRAMME FIELDS)
# -------------------------------------------------------------
def build_stage2_qa_excel(stage2_data: dict, university: str, program: str, deliverable: str, batch: str = "", semester_year: str = "", metadata: dict = None) -> io.BytesIO:
    output = io.BytesIO()
    meta = metadata or {}
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        score = stage2_data.get("score", 92.0)
        coverage = stage2_data.get("coverage_pct", 100.0)
        critical_count = stage2_data.get("critical_count", 0)
        decision = stage2_data.get("decision", "PASS")
        
        summary_rows = [
            ["PARAMETER / FIELD", "METRIC / VALUE"],
            ["Institution / Governing University", university],
            ["Academic Program / Discipline", program],
            ["Programme Code", meta.get("code", "N/A")],
            ["Specialization / Track", meta.get("specialization", "General")],
            ["Academic Department / School", meta.get("department", "Academic Affairs")],
            ["Batch / Cohort", batch or "N/A"],
            ["Academic Term / Semester", semester_year or "N/A"],
            ["Deliverable Format Under Review", deliverable],
            ["Audit Framework Standard", "12-Parameter Academic Quality Assurance Framework"],
            ["Overall QA Quality Score", f"{score} / 100"],
            ["Syllabus Topic Coverage", f"{coverage}%"],
            ["Critical Defects Count", critical_count],
            ["Final Audit Determination", decision],
            ["Institutional Certification Status", "ACCREDITED FOR INSTRUCTION" if decision == "PASS" else "REQUIRES SME REVISION"]
        ]
        df_sum = pd.DataFrame(summary_rows[1:], columns=summary_rows[0])
        df_sum.to_excel(writer, sheet_name="Executive QA Summary", index=False)
        
        errs = stage2_data.get("error_register", [])
        matrix_rows = []
        for p in QA_12_PARAMETERS:
            related = [e for e in errs if p["name"].lower() in str(e).lower() or str(e.get("category", "")).lower() in p["name"].lower()]
            achieved = calculate_realistic_score(p["weight"], related)
            percent_achieved = round((achieved / p["weight"]) * 100, 1)

            if related:
                has_crit = any(str(e.get("severity", "")).lower() == "critical" for e in related)
                status = "REVISE" if has_crit else "OBSERVATION"
                findings = "; ".join([str(e.get("description", e.get("finding", "Defect identified"))) for e in related])
                remediation = "; ".join([str(e.get("recommendation", e.get("remediation", "Align with standard"))) for e in related])
            else:
                status = "COMPLIANT"
                findings = "Meets institutional pedagogical quality benchmarks."
                remediation = "None required. Maintain benchmark standard."

            matrix_rows.append({
                "Param #": p["id"],
                "QA Dimension": p["name"],
                "Weight": p["weight"],
                "Score Achieved": achieved,
                "Success (%)": f"{percent_achieved}%",
                "Compliance Status": status,
                "Auditor Findings": findings,
                "Remediation Guidance": remediation,
            })
        df_matrix = pd.DataFrame(matrix_rows)
        df_matrix.to_excel(writer, sheet_name="12 QA Parameter Matrix", index=False)

        if errs:
            df_errs = pd.DataFrame(errs)
        else:
            df_errs = pd.DataFrame([{
                "Issue ID": "LOG-00",
                "Category": "General QA",
                "Severity": "None",
                "Description": "Zero critical defects detected during evaluation.",
                "Remediation": "Content cleared for production."
            }])
        df_errs.to_excel(writer, sheet_name="Error Register", index=False)

        wb = writer.book
        h_fill = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        h_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                        top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        for ws in wb.worksheets:
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 15), 52)
            for cell in ws[1]:
                cell.fill = h_fill
                cell.font = h_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.border = border
                    cell.alignment = Alignment(vertical="center")

    output.seek(0)
    return output

# -------------------------------------------------------------
# STAGE 2: ACADEMIC QUALITY REVIEW REPORT DOCX BUILDER
# -------------------------------------------------------------
def build_stage2_qa_docx(stage2_data: dict, university: str, program: str, deliverable: str, batch: str = "", semester_year: str = "", metadata: dict = None) -> io.BytesIO:
    doc = Document()
    meta = metadata or {}
    for s in doc.sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    title_p = doc.add_paragraph()
    r_title = title_p.add_run("ACADEMIC CONTENT QUALITY REVIEW REPORT")
    r_title.bold = True
    r_title.font.size = Pt(16)
    r_title.font.color.rgb = RGBColor(0, 51, 102)
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub_p = doc.add_paragraph()
    r_sub = sub_p.add_run(f"Stage 2 SME Quality & 12-Parameter Pedagogical Audit | {batch} ({semester_year})")
    r_sub.font.size = Pt(10)
    r_sub.font.italic = True
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("―" * 55)

    meta_tbl = doc.add_table(rows=5, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    score = stage2_data.get("score", 0.0)
    cov = stage2_data.get("coverage_pct", 0.0)
    dec = stage2_data.get("decision", "PASS")
    crit = stage2_data.get("critical_count", 0)

    meta_tbl.rows[0].cells[0].text = f"University: {university}"
    meta_tbl.rows[0].cells[1].text = f"Verification Status: {dec}"
    meta_tbl.rows[1].cells[0].text = f"Academic Program: {program}"
    meta_tbl.rows[1].cells[1].text = f"Quality Audit Score: {score} / 100"
    meta_tbl.rows[2].cells[0].text = f"Specialization: {meta.get('specialization', 'General')}"
    meta_tbl.rows[2].cells[1].text = f"Programme Code: {meta.get('code', 'N/A')}"
    meta_tbl.rows[3].cells[0].text = f"Batch / Cohort: {batch}"
    meta_tbl.rows[3].cells[1].text = f"Academic Term: {semester_year}"
    meta_tbl.rows[4].cells[0].text = f"Deliverable Format: {deliverable}"
    meta_tbl.rows[4].cells[1].text = f"Syllabus Coverage: {cov}% (Critical Errors: {crit})"

    doc.add_paragraph("")

    h1 = doc.add_heading("1. Executive Quality Scorecard", level=2)
    h1.style.font.color.rgb = RGBColor(0, 51, 102)
    p_card = doc.add_paragraph()
    p_card.add_run(f"• Overall Audit Score: {score}%\n")
    p_card.add_run(f"• Syllabus Topic Coverage: {cov}%\n")
    p_card.add_run(f"• Critical Academic Defects: {crit} detected\n")
    p_card.add_run(f"• Regulatory Status: {'VERIFIED FOR INSTITUTIONAL USE' if dec == 'PASS' else 'ACTION REQUIRED BY SME REVIEWER'}")

    h2 = doc.add_heading("2. 12-Parameter Academic Quality Matrix", level=2)
    h2.style.font.color.rgb = RGBColor(0, 51, 102)

    table = doc.add_table(rows=1, cols=6)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    headers = ["#", "QA Dimension", "Weight", "Achieved", "Status", "Auditor Findings"]
    for idx, text in enumerate(headers):
        c = table.rows[0].cells[idx]
        c.text = text
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True

    errs = stage2_data.get("error_register", [])
    for param in QA_12_PARAMETERS:
        related_errs = [e for e in errs if param["name"].lower() in str(e).lower() or str(e.get("category", "")).lower() in param["name"].lower()]
        achieved = calculate_realistic_score(param["weight"], related_errs)
        pct = round((achieved / param["weight"]) * 100, 1)

        status = "REVISE" if any(str(e.get("severity", "")).lower() == "critical" for e in related_errs) else ("OBSERVATION" if related_errs else "COMPLIANT")
        findings = "; ".join([str(e.get("description", e.get("finding", "Minor variance"))) for e in related_errs]) if related_errs else "Meets institutional pedagogical quality standards."

        r_cells = table.add_row().cells
        r_cells[0].text = str(param["id"])
        r_cells[1].text = param["name"]
        r_cells[2].text = f"{param['weight']}"
        r_cells[3].text = f"{achieved} ({pct}%)"
        r_cells[4].text = status
        r_cells[5].text = findings

    doc.add_paragraph("")

    h3 = doc.add_heading("3. Detailed Error & Remediation Register", level=2)
    h3.style.font.color.rgb = RGBColor(0, 51, 102)
    if errs:
        t_err = doc.add_table(rows=1, cols=4)
        t_err.alignment = WD_TABLE_ALIGNMENT.CENTER
        t_err.style = "Table Grid"
        for idx, text in enumerate(["Issue Category", "Severity", "Finding Description", "Corrective Action"]):
            c = t_err.rows[0].cells[idx]
            c.text = text
            for p in c.paragraphs:
                for r in p.runs:
                    r.bold = True
        for e in errs:
            rc = t_err.add_row().cells
            rc[0].text = str(e.get("category", "General"))
            rc[1].text = str(e.get("severity", "Medium"))
            rc[2].text = str(e.get("description", e.get("finding", "")))
            rc[3].text = str(e.get("recommendation", e.get("remediation", "Revise content")))
    else:
        doc.add_paragraph("Zero critical or major defects identified. Draft is compliant with university authoring guidelines.")

    doc.add_paragraph("\n" + "―" * 55)
    footer = doc.add_paragraph("Certified by University Academic Quality Board & SME Review Panel")
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.style.font.italic = True
    footer.style.font.size = Pt(9)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# -------------------------------------------------------------
# STAGE 3: PROMPT AUDITOR DOCX BUILDER
# -------------------------------------------------------------
def build_prompt_audit_docx(audit_data: dict, deliverable_type: str = "SLM", university: str = "State Open University", program: str = "MBA", batch: str = "", semester_year: str = "") -> io.BytesIO:
    doc = Document()
    for s in doc.sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    title_p = doc.add_paragraph()
    title_run = title_p.add_run("ACADEMIC PROMPT & INSTRUCTION AUDIT REPORT")
    title_run.bold = True
    title_run.font.size = Pt(16)
    title_run.font.color.rgb = RGBColor(0, 51, 102)
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub_p = doc.add_paragraph()
    sub_run = sub_p.add_run(f"Stage 3 Meta-Audit Dossier | {university} - {program} | {batch} ({semester_year})")
    sub_run.font.size = Pt(10)
    sub_run.font.italic = True
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("―" * 55)

    meta_tbl = doc.add_table(rows=3, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.rows[0].cells[0].text = f"University: {university}"
    meta_tbl.rows[0].cells[1].text = f"Audit Status: {audit_data.get('overall_compliance_status', 'COMPLIANT')}"
    meta_tbl.rows[1].cells[0].text = f"Academic Program: {program}"
    meta_tbl.rows[1].cells[1].text = f"Prompt Score: {audit_data.get('prompt_score', 0.0)} / 100"
    meta_tbl.rows[2].cells[0].text = f"Batch: {batch}"
    meta_tbl.rows[2].cells[1].text = f"Term: {semester_year}"

    doc.add_paragraph("")

    h1 = doc.add_heading("1. Executive Compliance Summary", level=2)
    h1.style.font.color.rgb = RGBColor(0, 51, 102)

    p_sum = doc.add_paragraph()
    p_sum.add_run("• Compliance Status: ").bold = True
    p_sum.add_run(f"{audit_data.get('overall_compliance_status', 'COMPLIANT')}\n")
    p_sum.add_run("• Prompt Fidelity Score: ").bold = True
    p_sum.add_run(f"{audit_data.get('prompt_score', 0.0)}%\n")
    p_sum.add_run("• Negative Constraint Violations: ").bold = True
    p_sum.add_run(f"{audit_data.get('negative_constraint_violations', 0)} detected\n")

    h2 = doc.add_heading("2. Pedagogical & Prompt Compliance Matrix", level=2)
    h2.style.font.color.rgb = RGBColor(0, 51, 102)

    checks = audit_data.get("compliance_checks", [])
    if checks:
        tbl = doc.add_table(rows=1, cols=4)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"

        headers = ["Dimension", "Status", "Severity", "Auditor Findings"]
        for idx, text in enumerate(headers):
            cell = tbl.rows[0].cells[idx]
            cell.text = text
            for p in cell.paragraphs:
                for r in p.runs:
                    r.bold = True

        for item in checks:
            row = tbl.add_row().cells
            row[0].text = str(item.get("dimension", ""))
            row[1].text = str(item.get("status", ""))
            row[2].text = str(item.get("severity", "None"))
            row[3].text = str(item.get("finding", ""))

    doc.add_paragraph("")

    h3 = doc.add_heading("3. Structural Drift & Guardrail Analysis", level=2)
    h3.style.font.color.rgb = RGBColor(0, 51, 102)
    doc.add_paragraph(audit_data.get("structural_drift_analysis", "Zero structural drift detected."))

    doc.add_paragraph("\n" + "―" * 55)
    footer = doc.add_paragraph("Certified by University Academic AI Meta-Auditor")
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.style.font.italic = True
    footer.style.font.size = Pt(9)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# -------------------------------------------------------------
# SESSION STATE MANAGEMENT
# -------------------------------------------------------------
cfg_v2 = load_access_config_v2()

if "v2_logged_in" not in st.session_state:
    st.session_state.v2_logged_in = False
if "v2_user_email" not in st.session_state:
    st.session_state.v2_user_email = ""
if "v2_user_role" not in st.session_state:
    st.session_state.v2_user_role = ""

if "stage" not in st.session_state:
    st.session_state.stage = "INPUT"
if "draft_text" not in st.session_state:
    st.session_state.draft_text = ""
if "stage2_results" not in st.session_state:
    st.session_state.stage2_results = None
if "stage3_results" not in st.session_state:
    st.session_state.stage3_results = None
if "loaded_manuscript_id" not in st.session_state:
    st.session_state.loaded_manuscript_id = None
if "active_batch" not in st.session_state:
    st.session_state.active_batch = "Batch 2026-A"
if "active_term" not in st.session_state:
    st.session_state.active_term = "Semester 1"

# ==========================================
# SIDEBAR: EMAIL + PASSWORD AUTHENTICATION GATE
# ==========================================
st.sidebar.header("🔐 User Authentication")

if not st.session_state.v2_logged_in:
    login_email = st.sidebar.text_input(
        "Official Email (@upgrad.com)",
        value="sandeep1.shrivastava@upgrad.com",
        key="v2_login_email"
    ).strip().lower()
    
    login_pass = st.sidebar.text_input(
        "Password",
        value="",
        type="password",
        placeholder="Enter your account password",
        key="v2_login_pass"
    )

    if st.sidebar.button("🔑 Sign In to Workspace", type="primary", use_container_width=True):
        if not login_email or not login_pass:
            st.sidebar.error("Please enter both email and password.")
        else:
            success, role, msg = authenticate_user_v2(login_email, login_pass)
            if success:
                st.session_state.v2_logged_in = True
                st.session_state.v2_user_email = login_email
                st.session_state.v2_user_role = role
                st.rerun()
            else:
                st.sidebar.error(msg)

    # Stop rendering workspace for unauthenticated sessions
    st.info("### 🎓 University Academic Content & Audit Pipeline (v2.0)")
    st.markdown(
        """
        Welcome to the **upGrad Academic Pipeline V2**.
        
        This environment enforces password-protected Role-Based Access Control (RBAC). 
        Please enter your credentials in the sidebar to proceed.
        
        *Default Lead Admin credentials:*  
        • **Email:** `sandeep1.shrivastava@upgrad.com`  
        • **Password:** `Admin@upgrad2026`
        """
    )
    st.stop()

# User is authenticated
user_email = st.session_state.v2_user_email
user_role = st.session_state.v2_user_role

st.sidebar.success(f"👤 **{user_email}**\n\n**Role:** {user_role}")
if st.sidebar.button("🚪 Sign Out", use_container_width=True):
    st.session_state.v2_logged_in = False
    st.session_state.v2_user_email = ""
    st.session_state.v2_user_role = ""
    st.rerun()

# Team Permissions
can_run_maker = user_role in [
    "Lead Administrator",
    "Content Author (Maker Team)"
]

can_run_checker = user_role in [
    "Lead Administrator",
    "Academic Reviewer (Checker & Auditor Team)"
]

can_run_auditor = user_role in [
    "Lead Administrator",
    "Academic Reviewer (Checker & Auditor Team)"
]

# ==========================================
# SIDEBAR: ADMIN CONSOLE (CREDENTIALS & FIELDS)
# ==========================================
known_unis = cfg_v2.get("universities", ["State Open University"])

if user_role == "Lead Administrator":
    with st.sidebar.expander("🛠️ Admin Console (Institutions & Credentials)", expanded=False):
        # 1. Add University
        st.markdown("##### 🏛️ Add University")
        new_uni = st.text_input("University Name", placeholder="e.g., Apex University", key="admin_v2_add_uni")
        if st.button("➕ Register University", use_container_width=True, key="btn_v2_reg_uni"):
            if new_uni.strip():
                add_university_v2(new_uni.strip())
                st.success(f"Registered: {new_uni.strip()}")
                st.rerun()
            else:
                st.warning("Enter a valid name.")

        st.divider()
        # 2. Add Programme with Custom Fields
        st.markdown("##### 🎓 Add Programme with Custom Metadata")
        target_uni = st.selectbox("Assign to University", known_unis, key="admin_v2_target_uni")
        new_prog_name = st.text_input("Programme Name", placeholder="e.g., MBA in Technology Management", key="admin_v2_prog_name")
        new_prog_code = st.text_input("Programme Code (Optional)", placeholder="e.g., MBA-TM-2026", key="admin_v2_prog_code")
        new_prog_spec = st.text_input("Specialization / Track", placeholder="e.g., Enterprise Cloud Architecture", key="admin_v2_prog_spec")
        new_prog_dept = st.text_input("School / Department", placeholder="e.g., Faculty of Management Studies", key="admin_v2_prog_dept")
        
        if st.button("➕ Save Programme with Fields", use_container_width=True, key="btn_v2_save_prog"):
            if new_prog_name.strip():
                add_program_with_fields(
                    uni_name=target_uni,
                    prog_name=new_prog_name.strip(),
                    prog_code=new_prog_code.strip(),
                    specialization=new_prog_spec.strip(),
                    department=new_prog_dept.strip()
                )
                st.success(f"Saved '{new_prog_name.strip()}' under '{target_uni}'")
                st.rerun()
            else:
                st.warning("Programme name is required.")

        st.divider()
        # 3. Create / Reset User Password
        st.markdown("##### 👤 User Credentials & Role Assignment")
        user_reg_email = st.text_input("Official Email (@upgrad.com)", placeholder="colleague@upgrad.com", key="admin_v2_reg_email")
        user_reg_pass = st.text_input("Set User Password (min 6 chars)", type="password", key="admin_v2_reg_pass")
        user_reg_role = st.selectbox(
            "Assign Team Role",
            [
                "Content Author (Maker Team)",
                "Academic Reviewer (Checker & Auditor Team)",
                "Lead Administrator"
            ],
            key="admin_v2_reg_role"
        )
        if st.button("💾 Create / Update Account", use_container_width=True, key="btn_v2_save_user"):
            cleaned = user_reg_email.strip().lower()
            if cleaned and user_reg_pass:
                try:
                    register_user_with_password(cleaned, user_reg_pass, user_reg_role)
                    st.success(f"Account for '{cleaned}' created with role '{user_reg_role}'.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Failed to register account: {e}")
            else:
                st.warning("Provide both official email and a valid password.")

        # 4. View Registered Records
        with st.popover("📋 View Directory & Programme Registry"):
            st.markdown("**Registered Universities:**")
            st.write(cfg_v2.get("universities", []))
            st.markdown("**University Programmes & Field Metadata:**")
            st.write(cfg_v2.get("university_programs", {}))
            st.markdown("**Registered Users (Protected):**")
            safe_users = {
                u: {"role": d.get("role", "Maker")} 
                for u, d in cfg_v2.get("users", {}).items()
            }
            st.write(safe_users)

st.sidebar.divider()
st.sidebar.header("🏛️ Institutional Scope & Cohort Mapping")

selected_university = st.sidebar.selectbox("Select University", known_unis, index=0)

# Fetch programmes for selected university
uni_program_records = get_programs_for_university_v2(selected_university)

prog_display_map = {}
for p in uni_program_records:
    label = f"{p['name']} [{p.get('code', 'N/A')}] - {p.get('specialization', 'General')}"
    prog_display_map[label] = p

prog_options = list(prog_display_map.keys()) + ["➕ Other / Custom Programme..."]

selected_prog_choice = st.sidebar.selectbox(
    "Program / Discipline",
    prog_options,
    index=0
)

# Active metadata container
active_metadata = {
    "code": "N/A",
    "specialization": "General",
    "department": "Academic Affairs"
}

if selected_prog_choice == "➕ Other / Custom Programme...":
    custom_prog_name = st.sidebar.text_input("Enter Custom Programme Name", placeholder="e.g., Executive MBA in AI").strip()
    custom_prog_spec = st.sidebar.text_input("Enter Specialization / Track", placeholder="e.g., Financial Engineering").strip()
    selected_program = custom_prog_name if custom_prog_name else "Custom Academic Programme"
    active_metadata["specialization"] = custom_prog_spec if custom_prog_spec else "Custom Track"
else:
    matched = prog_display_map[selected_prog_choice]
    selected_program = matched["name"]
    active_metadata = {
        "code": matched.get("code", "N/A"),
        "specialization": matched.get("specialization", "General"),
        "department": matched.get("department", "Academic Affairs")
    }

# Display subtle badge of programme attributes
st.sidebar.caption(
    f"📌 **Code:** `{active_metadata['code']}` | **Track:** {active_metadata['specialization']} | **Dept:** {active_metadata['department']}"
)

selected_batch = st.sidebar.text_input(
    "Batch / Cohort", 
    value=st.session_state.active_batch, 
    placeholder="e.g., Cohort 15 (Jan 2026)"
)

selected_term = st.sidebar.selectbox(
    "Year / Semester",
    [
        "Semester 1", "Semester 2", "Semester 3", "Semester 4", 
        "Semester 5", "Semester 6", "Year 1", "Year 2", "Year 3", 
        "Executive Term 1", "Executive Term 2"
    ],
    index=0
)

selected_deliverable = st.sidebar.selectbox(
    "Deliverable Format",
    ["SLM", "PPT", "Question Bank", "MCQ", "FAQs & Misconceptions Review"],
    index=0
)

selected_level = st.sidebar.selectbox(
    "Academic Level",
    ["Postgraduate (PG)", "Undergraduate (UG)", "Diploma / Executive"],
    index=0
)

# -------------------------------------------------------------
# MAIN APP HEADER & HIERARCHICAL DEPOSITORY
# -------------------------------------------------------------
st.title("University Unified 3-Tier Academic Content & Audit Pipeline (V2)")
st.caption(f"Authenticated as: **{user_email}** ({user_role}) | University: **{selected_university}** ➔ **{selected_program}**")

all_manuscripts = list_manuscripts()

with st.expander("📚 Shared Depository: Search by University ➔ Programme ➔ Batch ➔ Year/Semester", expanded=can_run_checker):
    st.markdown("##### 🔍 Depository Hierarchy Filter")
    
    f_col1, f_col2, f_col3, f_col4, f_col5 = st.columns(5)
    
    all_unis = sorted(list(set([m.get("university", "") for m in all_manuscripts if m.get("university")])))
    all_progs = sorted(list(set([m.get("program", "") for m in all_manuscripts if m.get("program")])))
    all_batches = sorted(list(set([m.get("batch", "") for m in all_manuscripts if m.get("batch")])))
    all_terms = sorted(list(set([m.get("semester_year", "") for m in all_manuscripts if m.get("semester_year")])))

    with f_col1:
        filter_uni = st.selectbox("1. Filter University", ["All Universities"] + all_unis)
    with f_col2:
        filter_prog = st.selectbox("2. Filter Programme", ["All Programmes"] + all_progs)
    with f_col3:
        filter_batch = st.selectbox("3. Filter Batch", ["All Batches"] + all_batches)
    with f_col4:
        filter_term = st.selectbox("4. Filter Year/Sem", ["All Terms"] + all_terms)
    with f_col5:
        filter_status = st.selectbox("5. Filter Status", ["All Statuses", "Pending Review", "PASS", "REVISE"])

    filtered_manuscripts = all_manuscripts
    if filter_uni != "All Universities":
        filtered_manuscripts = [m for m in filtered_manuscripts if m.get("university") == filter_uni]
    if filter_prog != "All Programmes":
        filtered_manuscripts = [m for m in filtered_manuscripts if m.get("program") == filter_prog]
    if filter_batch != "All Batches":
        filtered_manuscripts = [m for m in filtered_manuscripts if m.get("batch") == filter_batch]
    if filter_term != "All Terms":
        filtered_manuscripts = [m for m in filtered_manuscripts if m.get("semester_year") == filter_term]
    if filter_status != "All Statuses":
        filtered_manuscripts = [m for m in filtered_manuscripts if m.get("status") == filter_status]

    st.divider()

    dep_col1, dep_col2 = st.columns([3, 1])
    with dep_col1:
        if filtered_manuscripts:
            dep_options = {
                f"[{m.get('status', 'Pending')}] {m.get('university')} ➔ {m.get('program')} ➔ {m.get('batch')} ➔ {m.get('semester_year')} ➔ {m.get('deliverable')} (Author: {m.get('author_email')})": m.get("id")
                for m in filtered_manuscripts
            }
            selected_dep_label = st.selectbox("Select Filtered Manuscript from Depository:", list(dep_options.keys()))
            selected_dep_id = dep_options[selected_dep_label]
        else:
            st.info("No manuscripts match the selected filters.")
            selected_dep_id = None

    with dep_col2:
        st.write("")
        st.write("")
        if st.button("📥 Load Manuscript for Audit", disabled=(selected_dep_id is None), use_container_width=True):
            chosen = next((m for m in all_manuscripts if m["id"] == selected_dep_id), None)
            if chosen:
                st.session_state.draft_text = chosen.get("draft_text", "")
                st.session_state.loaded_manuscript_id = chosen["id"]
                st.session_state.stage2_results = chosen.get("stage2_results")
                st.session_state.stage3_results = chosen.get("stage3_results")
                st.session_state.active_batch = chosen.get("batch", "General Batch")
                st.session_state.active_term = chosen.get("semester_year", "Semester 1")
                st.session_state.stage = "STAGE_1_COMPLETE"
                st.success(f"Loaded '{chosen.get('program')}' into workspace! Stages 2 & 3 are unlocked.")
                st.rerun()

    if all_manuscripts:
        dep_summary_table = [
            {
                "ID": m["id"],
                "University": m.get("university"),
                "Programme": m.get("program"),
                "Batch / Cohort": m.get("batch"),
                "Year / Sem": m.get("semester_year"),
                "Deliverable": m.get("deliverable", "SLM"),
                "Author": m.get("author_email"),
                "Date": m.get("created_at"),
                "Status": m.get("status", "Pending Review"),
                "Reviewer": m.get("reviewer_email", "Unassigned")
            }
            for m in filtered_manuscripts
        ]
        st.dataframe(pd.DataFrame(dep_summary_table), use_container_width=True)

st.divider()

# -------------------------------------------------------------
# WORKSPACE INPUTS: DUAL MODE
# -------------------------------------------------------------
st.subheader("Workspace Content & Input Ingestion")

direct_draft_upload = None
if can_run_checker:
    with st.expander("📂 Independent Reviewer Mode: Upload Existing Older DOCX Draft Directly (Optional)", expanded=False):
        st.caption("Upload a pre-existing manuscript (.docx) to immediately audit without waiting for a Maker.")
        direct_draft_upload = st.file_uploader("Upload Maker's DOCX Draft Directly", type=["docx"], key="direct_draft_uploader_v2")
        if direct_draft_upload:
            uploaded_draft_text = extract_text_safely(direct_draft_upload)
            if uploaded_draft_text.strip():
                st.session_state.draft_text = uploaded_draft_text
                st.session_state.loaded_manuscript_id = None
                st.session_state.stage = "STAGE_1_COMPLETE"
                st.success(f"Successfully loaded '{direct_draft_upload.name}'! Stage 2 and Stage 3 are now active.")

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Syllabus Outline")
    uploaded_syllabus = st.file_uploader("Upload Syllabus Outline (.docx, .txt)", type=["docx", "txt"], key="uploader_syl_v2")
    manual_syllabus = st.text_area("Or Paste Syllabus Manually", placeholder="Paste topics or unit syllabus here...", height=120)
    
    syllabus_text = ""
    if uploaded_syllabus:
        syllabus_text = extract_text_safely(uploaded_syllabus)
        st.success(f"Loaded: {uploaded_syllabus.name}")
    elif manual_syllabus.strip():
        syllabus_text = manual_syllabus.strip()

with col2:
    st.subheader("2. Reference & Benchmark Material")
    uploaded_ref = st.file_uploader("Upload Prescribed References (.docx, .txt)", type=["docx", "txt"], key="uploader_ref_v2")
    manual_ref = st.text_area("Or Paste References Manually", placeholder="Paste source extracts or textbook notes...", height=120)
    
    ref_text = ""
    if uploaded_ref:
        ref_text = extract_text_safely(uploaded_ref)
        st.success(f"Loaded: {uploaded_ref.name}")
    elif manual_ref.strip():
        ref_text = manual_ref.strip()

st.divider()

# -------------------------------------------------------------
# 3. CREATIVE DIRECTION (Maker Scope)
# -------------------------------------------------------------
st.subheader("3. Creative Direction & Customization (Maker Scope)")
creative_instructions = st.text_area(
    "Add Creative Content, Case Studies, or Custom Guidelines (Optional)",
    placeholder="E.g., Include a real-world case study for the specialization, or structure review questions around executive scenarios...",
    height=80
)

st.divider()

# -------------------------------------------------------------
# SEQUENTIAL PIPELINE CONTROLS
# -------------------------------------------------------------
st.subheader("Sequential Pipeline Execution")

btn_col1, btn_col2, btn_col3 = st.columns(3)

with btn_col1:
    st.markdown("#### Stage 1: AI Maker")
    run_maker = st.button(
        "Step 1: Run AI Maker",
        type="primary",
        disabled=(not can_run_maker),
        help="Execute AI drafting (Maker Team)" if can_run_maker else "Restricted to Maker Team / Admin",
        use_container_width=True
    )

with btn_col2:
    st.markdown("#### Stage 2: Quality Checker")
    run_checker = st.button(
        "Step 2: Run Academic Audit",
        disabled=(not can_run_checker or not bool(st.session_state.draft_text)),
        help="Execute Academic QA Audit (Reviewer Team)" if can_run_checker else "Restricted to Reviewer Team / Admin",
        use_container_width=True
    )

with btn_col3:
    st.markdown("#### Stage 3: Prompt Auditor")
    run_auditor = st.button(
        "Step 3: Run Prompt Audit",
        disabled=(not can_run_auditor or not bool(st.session_state.draft_text)),
        help="Execute Deep Prompt Meta-Audit (Reviewer Team)" if can_run_auditor else "Restricted to Reviewer Team / Admin",
        use_container_width=True
    )

# --- EXECUTE STAGE 1 ---
if run_maker:
    if not syllabus_text:
        st.error("Please provide an approved Syllabus outline first.")
    else:
        with st.spinner("Stage 1 generation in progress (streaming enabled)..."):
            try:
                final_syllabus = syllabus_text
                if creative_instructions.strip():
                    final_syllabus += f"\n\n[AUTHOR CREATIVE DIRECTIONS TO INTEGRATE]:\n{creative_instructions.strip()}"

                draft = run_stage_1_maker(
                    syllabus=final_syllabus,
                    reference=ref_text,
                    level=selected_level,
                    deliverable=selected_deliverable
                )
                st.session_state.draft_text = draft
                st.session_state.loaded_manuscript_id = None
                st.session_state.stage2_results = None
                st.session_state.stage3_results = None
                st.session_state.stage = "STAGE_1_COMPLETE"
                st.success("Stage 1 Content Generation Complete!")
            except Exception as e:
                st.error(f"Maker Failed: {e}")

# --- EXECUTE STAGE 2 ---
if run_checker:
    with st.spinner("Stage 2 Academic & Mapping QA Audit running..."):
        try:
            res_checker = run_stage_2_checker(
                draft=st.session_state.draft_text,
                syllabus=syllabus_text,
                reference=ref_text
            )
            st.session_state.stage2_results = res_checker
            st.session_state.stage = "STAGE_2_COMPLETE"
            
            if st.session_state.loaded_manuscript_id:
                update_manuscript_review(
                    item_id=st.session_state.loaded_manuscript_id,
                    reviewer_email=user_email,
                    stage2_results=res_checker
                )
            st.success("Stage 2 Academic Quality Audit Complete!")
        except Exception as e:
            st.error(f"Checker Failed: {e}")

# --- EXECUTE STAGE 3 ---
if run_auditor:
    with st.spinner("Stage 3 Deep Prompt & Guardrail Audit running..."):
        try:
            res_auditor = run_stage_3_prompt_audit(
                draft=st.session_state.draft_text,
                deliverable=selected_deliverable
            )
            st.session_state.stage3_results = res_auditor
            st.session_state.stage = "STAGE_3_COMPLETE"
            
            if st.session_state.loaded_manuscript_id:
                update_manuscript_review(
                    item_id=st.session_state.loaded_manuscript_id,
                    reviewer_email=user_email,
                    stage3_results=res_auditor
                )
            st.success("Stage 3 Prompt Compliance Audit Complete!")
        except Exception as e:
            st.error(f"Auditor Failed: {e}")

st.divider()

# -------------------------------------------------------------
# STAGE 1 RESULTS & DEPOSITORY PARKING
# -------------------------------------------------------------
if st.session_state.draft_text:
    st.subheader(f"Stage 1 Deliverable: {selected_deliverable} Manuscript")
    
    park_col1, park_col2 = st.columns([3, 1])
    with park_col1:
        st.caption(
            f"Scope: **{selected_university}** ➔ **{selected_program}** "
            f"({active_metadata['specialization']}) ➔ **{selected_batch}** ➔ **{selected_term}**"
        )
    with park_col2:
        if can_run_maker:
            if st.button("💾 Park to Depository for Review", type="primary", use_container_width=True):
                new_id = park_manuscript(
                    title=f"{selected_university} | {selected_program} [{active_metadata['code']}] | {selected_batch} | {selected_term} - {selected_deliverable}",
                    author_email=user_email,
                    university=selected_university,
                    program=f"{selected_program} ({active_metadata['specialization']})",
                    batch=selected_batch,
                    semester_year=selected_term,
                    deliverable=selected_deliverable,
                    level=selected_level,
                    syllabus_text=syllabus_text,
                    ref_text=ref_text,
                    draft_text=st.session_state.draft_text
                )
                st.session_state.loaded_manuscript_id = new_id
                st.success(f"Parked successfully! Depository ID: {new_id}.")
                st.rerun()

    with st.expander("📄 Click to Preview Generated Manuscript", expanded=True):
        st.markdown(st.session_state.draft_text)

    manuscript_docx = build_manuscript_docx(
        title=f"{selected_university} - {selected_program} ({selected_batch} / {selected_term})",
        content=st.session_state.draft_text,
        ref_file=uploaded_ref,
        metadata=active_metadata
    )
    st.download_button(
        label=f"📥 Download {selected_deliverable} Manuscript (.DOCX)",
        data=manuscript_docx,
        file_name=f"{selected_program}_{selected_batch}_{selected_term}_{selected_deliverable}.docx".replace(" ", "_"),
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

# -------------------------------------------------------------
# STAGE 2 RESULTS, 12-QA MATRIX & DUAL EXPORTS (DOCX + XLSX)
# -------------------------------------------------------------
if st.session_state.stage2_results:
    st.divider()
    st.subheader("Stage 2: Academic Quality & Syllabus Verification (12 QA Framework)")
    s2 = st.session_state.stage2_results

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Audit Score", f"{s2.get('score', 0.0)} / 100")
    m2.metric("Syllabus Coverage", f"{s2.get('coverage_pct', 0.0)}%")
    m3.metric("Critical Errors", s2.get("critical_count", 0))
    status_dec = s2.get("decision", "PENDING")
    m4.metric("Verification Status", status_dec)

    if status_dec == "PASS":
        st.success(f"Audit Status: {status_dec} — Meets institutional quality benchmarks.")
    else:
        st.warning(f"Audit Status: {status_dec} — Revision recommended before publishing.")

    with st.expander("📋 View 12-Parameter Academic Quality Matrix", expanded=True):
        matrix_display = []
        errs = s2.get("error_register", [])
        for p in QA_12_PARAMETERS:
            related = [e for e in errs if p["name"].lower() in str(e).lower() or str(e.get("category", "")).lower() in p["name"].lower()]
            achieved = calculate_realistic_score(p["weight"], related)
            percent_achieved = round((achieved / p["weight"]) * 100, 1)

            status = "REVISE" if any(str(e.get("severity", "")).lower() == "critical" for e in related) else ("OBSERVATION" if related else "COMPLIANT")
            findings = "; ".join([str(e.get("description", e.get("finding", "Defect identified"))) for e in related]) if related else "Meets quality standards."
            
            matrix_display.append({
                "#": p["id"],
                "QA Dimension": p["name"],
                "Weight": p["weight"],
                "Achieved": achieved,
                "Success (%)": f"{percent_achieved}%",
                "Compliance Status": status,
                "Auditor Findings": findings
            })
        st.dataframe(pd.DataFrame(matrix_display), use_container_width=True)

    if errs:
        st.markdown("##### Quality Checker Error Register")
        st.dataframe(pd.DataFrame(errs), use_container_width=True)

    s2_col1, s2_col2 = st.columns(2)

    with s2_col1:
        s2_docx_stream = build_stage2_qa_docx(
            stage2_data=s2,
            university=selected_university,
            program=selected_program,
            deliverable=selected_deliverable,
            batch=selected_batch,
            semester_year=selected_term,
            metadata=active_metadata
        )
        st.download_button(
            label="📄 Download Stage 2 QA Review Report (.DOCX)",
            data=s2_docx_stream,
            file_name=f"{selected_program}_{selected_batch}_{selected_term}_QA_Review_Report.docx".replace(" ", "_"),
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True
        )

    with s2_col2:
        s2_excel_stream = build_stage2_qa_excel(
            stage2_data=s2,
            university=selected_university,
            program=selected_program,
            deliverable=selected_deliverable,
            batch=selected_batch,
            semester_year=selected_term,
            metadata=active_metadata
        )
        st.download_button(
            label="📊 Download 12-QA Evaluation Report (.XLSX)",
            data=s2_excel_stream,
            file_name=f"{selected_program}_{selected_batch}_{selected_term}_12_QA_Report.xlsx".replace(" ", "_"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

# -------------------------------------------------------------
# STAGE 3 RESULTS & PROMPT AUDIT DOCX EXPORT
# -------------------------------------------------------------
if st.session_state.stage3_results:
    st.divider()
    st.subheader("Stage 3: Deep Prompt & Instruction Compliance Audit")
    s3 = st.session_state.stage3_results

    p1, p2, p3 = st.columns(3)
    p1.metric("Compliance Status", s3.get("overall_compliance_status", "COMPLIANT"))
    p2.metric("Prompt Score", f"{s3.get('prompt_score', 0.0)}%")
    p3.metric("Negative Constraint Violations", s3.get("negative_constraint_violations", 0))

    compliance_matrix = s3.get("compliance_checks", [])
    if compliance_matrix:
        st.markdown("##### Meta-Audit Compliance Matrix")
        st.dataframe(pd.DataFrame(compliance_matrix), use_container_width=True)

    st.markdown("##### Structural Drift Analysis")
    st.info(s3.get("structural_drift_analysis", "Zero structural drift detected."))

    docx_stream = build_prompt_audit_docx(
        audit_data=s3,
        deliverable_type=selected_deliverable,
        university=selected_university,
        program=selected_program,
        batch=selected_batch,
        semester_year=selected_term
    )
    st.download_button(
        label="📄 Download Stage 3 Prompt Audit Report (.DOCX)",
        data=docx_stream,
        file_name=f"{selected_program}_{selected_batch}_{selected_term}_Prompt_Audit_Report.docx".replace(" ", "_"),
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )