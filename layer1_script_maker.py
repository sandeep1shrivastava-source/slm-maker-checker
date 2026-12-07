import io
import json
import re
import time
from typing import Any, Dict, List, Optional, Tuple

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt
from google import genai
from google.genai import types
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

# ==============================================================================
# PHASE-1A: UGC-DEB / SWAYAM VIDEO SCRIPT MAKER (v3.20)
# ==============================================================================

DEFAULT_MODEL = "gemini-3.8-flash"
FALLBACK_MODELS = ["gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3-flash-preview"]

SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets",
]


# ------------------------------------------------------------------------------
# GOOGLE DRIVE & SHEETS HELPERS
# ------------------------------------------------------------------------------
def get_google_services(credentials):
    drive_svc = build("drive", "v3", credentials=credentials, cache_discovery=False)
    sheets_svc = build("sheets", "v4", credentials=credentials, cache_discovery=False)
    return drive_svc, sheets_svc


def extract_id_from_url(url_or_id: str) -> str:
    if not url_or_id:
        return ""
    val = str(url_or_id).strip()
    patterns = [
        r"/spreadsheets/d/([a-zA-Z0-9-_]+)",
        r"/document/d/([a-zA-Z0-9-_]+)",
        r"/file/d/([a-zA-Z0-9-_]+)",
        r"/folders/([a-zA-Z0-9-_]+)",
        r"[?&]id=([a-zA-Z0-9-_]+)",
    ]
    for pat in patterns:
        m = re.search(pat, val)
        if m:
            return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9-_]{15,}", val):
        return val
    return ""


def read_sheet_rows(
    sheets_svc, spreadsheet_id: str, sheet_name: str
) -> Tuple[List[str], List[List[str]]]:
    range_name = f"'{sheet_name}'!A1:ZZ" if sheet_name else "A1:ZZ"
    resp = (
        sheets_svc.spreadsheets()
        .values()
        .get(spreadsheetId=spreadsheet_id, range=range_name)
        .execute()
    )
    values = resp.get("values", [])
    if not values:
        return [], []
    headers = [str(h).strip() for h in values[0]]
    rows = values[1:]
    return headers, rows


def col_index_to_letter(idx: int) -> str:
    """0-based column index to A1 column letter."""
    result = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def ensure_output_column(
    sheets_svc,
    spreadsheet_id: str,
    sheet_name: str,
    headers: List[str],
    target_col_name: str = "Video Script Link",
) -> Tuple[int, List[str]]:
    for idx, h in enumerate(headers):
        if h.strip().lower() == target_col_name.strip().lower():
            return idx, headers

    new_idx = len(headers)
    col_letter = col_index_to_letter(new_idx)
    cell_range = f"'{sheet_name}'!{col_letter}1" if sheet_name else f"{col_letter}1"
    sheets_svc.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=cell_range,
        valueInputOption="USER_ENTERED",
        body={"values": [[target_col_name]]},
    ).execute()
    updated_headers = headers + [target_col_name]
    return new_idx, updated_headers


def write_sheet_cell(
    sheets_svc,
    spreadsheet_id: str,
    sheet_name: str,
    row_number_1based: int,
    col_idx_0based: int,
    value: str,
):
    col_letter = col_index_to_letter(col_idx_0based)
    cell_range = (
        f"'{sheet_name}'!{col_letter}{row_number_1based}"
        if sheet_name
        else f"{col_letter}{row_number_1based}"
    )
    sheets_svc.spreadsheets().values().update(
        spreadsheetId=spreadsheet_id,
        range=cell_range,
        valueInputOption="USER_ENTERED",
        body={"values": [[value]]},
    ).execute()


update_sheet_cell = write_sheet_cell


def fetch_drive_text_or_docx(drive_svc, url_or_id: str) -> str:
    file_id = extract_id_from_url(url_or_id)
    if not file_id:
        return str(url_or_id).strip()

    meta = (
        drive_svc.files()
        .get(fileId=file_id, fields="id,name,mimeType", supportsAllDrives=True)
        .execute()
    )
    mime = meta.get("mimeType", "")

    buf = io.BytesIO()
    if mime == "application/vnd.google-apps.document":
        request = drive_svc.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        buf.seek(0)
        return extract_text_from_docx_bytes(buf.getvalue())

    if mime == "application/vnd.google-apps.spreadsheet":
        request = drive_svc.files().export_media(fileId=file_id, mimeType="text/csv")
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return buf.getvalue().decode("utf-8", errors="ignore")

    request = drive_svc.files().get_media(fileId=file_id, supportsAllDrives=True)
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    raw = buf.getvalue()

    if (
        mime == "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        or meta.get("name", "").lower().endswith(".docx")
    ):
        return extract_text_from_docx_bytes(raw)

    return raw.decode("utf-8", errors="ignore")


def extract_text_from_docx_bytes(data: bytes) -> str:
    doc = Document(io.BytesIO(data))
    parts: List[str] = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t:
            parts.append(t)
    for tbl in doc.tables:
        for row in tbl.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def get_or_create_subfolder(drive_svc, parent_folder_id: str, folder_name: str) -> str:
    safe_name = folder_name.replace("'", "\\'")
    query = (
        f"name = '{safe_name}' and "
        f"'{parent_folder_id}' in parents and "
        f"mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    res = (
        drive_svc.files()
        .list(
            q=query,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    files = res.get("files", [])
    if files:
        return files[0]["id"]

    folder_meta = {
        "name": folder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_folder_id],
    }
    created = (
        drive_svc.files()
        .create(body=folder_meta, fields="id", supportsAllDrives=True)
        .execute()
    )
    return created["id"]


def upload_docx_to_drive(
    drive_svc, parent_folder_id: str, filename: str, docx_bytes: bytes
) -> str:
    safe_name = filename.replace("'", "\\'")
    query = (
        f"name = '{safe_name}' and "
        f"'{parent_folder_id}' in parents and trashed = false"
    )
    existing = (
        drive_svc.files()
        .list(
            q=query,
            fields="files(id, webViewLink)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
        .get("files", [])
    )

    media = MediaIoBaseUpload(
        io.BytesIO(docx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        resumable=True,
    )

    if existing:
        file_id = existing[0]["id"]
        updated = (
            drive_svc.files()
            .update(
                fileId=file_id,
                media_body=media,
                fields="id, webViewLink",
                supportsAllDrives=True,
            )
            .execute()
        )
        return updated.get("webViewLink", f"https://drive.google.com/file/d/{file_id}/view")

    file_meta = {
        "name": filename,
        "parents": [parent_folder_id],
        "mimeType": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }
    created = (
        drive_svc.files()
        .create(
            body=file_meta,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    return created.get(
        "webViewLink", f"https://drive.google.com/file/d/{created['id']}/view"
    )


# ------------------------------------------------------------------------------
# GEMINI GENERATION WITH RETRY & JSON STRUCTURE EXTRACTION
# ------------------------------------------------------------------------------
def call_gemini_with_retry(
    client: genai.Client,
    prompt: str,
    model_name: str = DEFAULT_MODEL,
    response_mime_type: Optional[str] = None,
    max_retries: int = 4,
) -> str:
    models_to_try = [model_name] + [m for m in FALLBACK_MODELS if m != model_name]
    last_err = None
    all_errs: List[str] = []

    for m in models_to_try:
        for attempt in range(max_retries):
            try:
                cfg_kwargs: Dict[str, Any] = {
                    "temperature": 0.45,
                    "max_output_tokens": 8192,
                }
                if response_mime_type:
                    cfg_kwargs["response_mime_type"] = response_mime_type

                response = client.models.generate_content(
                    model=m,
                    contents=prompt,
                    config=types.GenerateContentConfig(**cfg_kwargs),
                )
                text = (response.text or "").strip()
                if text:
                    return text
            except Exception as e:
                last_err = e
                all_errs.append(f"{m}[try {attempt+1}]: {type(e).__name__}: {e}")
                err_str = str(e)
                if "404" in err_str or "NOT_FOUND" in err_str or "API_KEY_INVALID" in err_str or "403" in err_str:
                    break
                wait_s = min(15, (2 ** attempt) * 2)
                time.sleep(wait_s)
    raise RuntimeError("Gemini generation failed -- " + " | ".join(dict.fromkeys(all_errs)))


def parse_syllabus_structure(
    client: genai.Client,
    course_title: str,
    syllabus_text: str,
    units_per_subject: int,
    topics_per_unit: int,
    scripts_per_unit: int,
    model_name: str,
) -> Dict[str, Any]:
    prompt = f"""
You are an Indian Higher Education curriculum architect adhering strictly to UGC-DEB and SWAYAM Four-Quadrant guidelines.

Analyze the provided syllabus / course structure for "{course_title}" and map it cleanly into an exact credit-based modular plan:
- Target Units: {units_per_subject}
- Target Topics per Unit: {topics_per_unit}
- Target Video Scripts per Unit: {scripts_per_unit}

SYLLABUS / REFERENCE CONTENT:
{syllabus_text[:28000]}

Return ONLY valid JSON with this exact schema:
{{
  "course_title": "{course_title}",
  "units": [
    {{
      "unit_number": 1,
      "unit_title": "Unit Title",
      "topics": ["1.1 Topic 1", "1.2 Topic 2"],
      "subtopics_map": {{"1.1 Topic 1": ["1.1.1 Subtopic A", "1.1.2 Subtopic B"]}},
      "scripts": [
        {{
          "script_number": 1,
          "script_title": "Descriptive Script Title",
          "covered_topics": ["1.1 Topic 1"],
          "covered_subtopics": ["1.1.1 Subtopic A", "1.1.2 Subtopic B"],
          "learning_objectives": ["LO1", "LO2"],
          "indian_case_context": "Specific Indian industry, policy, or real-world example relevant to this script"
        }}
      ]
    }}
  ]
}}
Ensure every unit has exactly {scripts_per_unit} script entries covering the unit's topics logically without overlap or omission.
"""
    raw = call_gemini_with_retry(
        client=client,
        prompt=prompt,
        model_name=model_name,
        response_mime_type="application/json",
    )
    cleaned = re.sub(r"^```json\s*|\s*```$", "", raw.strip(), flags=re.IGNORECASE)
    return json.loads(cleaned)


def generate_tp_script(
    client: genai.Client,
    course_title: str,
    unit_num: int,
    unit_title: str,
    script_meta: Dict[str, Any],
    syllabus_excerpt: str,
    model_name: str,
    next_section_title: str = "",
) -> str:
    prompt = f"""
You are a senior Indian university professor recording a SWAYAM / UGC-DEB Quadrant-1 e-Tutorial video lecture.
Write a complete, broadcast-ready Teleprompter Script (TP) for a 20 to 30 minute lecture (target 2,800 to 3,600 words of spoken essay prose).

COURSE: {course_title}
UNIT {unit_num}: {unit_title}
SCRIPT {script_meta.get('script_number')}: {script_meta.get('script_title')}
TOPICS COVERED: {', '.join(script_meta.get('covered_topics', []))}
SUBTOPICS COVERED (TEACH ALL IN SEQUENCE WITHOUT NUMBERED SUB-HEADINGS IN SPOKEN PROSE): {', '.join(script_meta.get('covered_subtopics', []))}
LEARNING OBJECTIVES: {', '.join(script_meta.get('learning_objectives', []))}
SUGGESTED INDIAN CONTEXT HOOK: {script_meta.get('indian_case_context', '')}

SYLLABUS REFERENCE:
{syllabus_excerpt[:10000]}

MANDATORY INSTITUTIONAL & STYLE RULES (STRICTLY ENFORCED):
1. Opening: Begin the spoken script directly with "Hello Learners!" followed by a warm, engaging academic welcome and an Indian real-world hook (Indian enterprise, RBI/SEBI/NITI Aayog/ISRO/MSME/Indian market context).
2. Continuous Teleprompter Essay Prose: Write strictly as smooth, natural spoken paragraphs meant to be read off a studio teleprompter.
3. ZERO Numbered Sub-Headings: Do NOT use numbered headings (no "1.", "1.1", "2.", "Section 1", or Markdown `#` headers) anywhere inside the body prose. Transition between concepts naturally using spoken connective prose.
4. Mandatory Bold Inline Pedagogical Cues: Weave these exact bold cues naturally inside the spoken paragraphs where appropriate:
   - **Pause and ask** (at least 2–3 reflective questions posed directly to learners mid-lecture)
   - **Quick consolidation** (mid-lecture synthesis checkpoints)
   - **In short** (crisp spoken takeaways after complex explanations)
   - **Coming up next** (smooth bridge to the next concept or next session at the close)
5. Academic Depth: Explain theoretical foundations, step-by-step frameworks, applied numerical/analytical illustrations where relevant, common misconceptions, and Indian regulatory/industry applications at postgraduate/undergraduate university rigor.
6. Output ONLY the clean teleprompter text—no meta-commentary, no camera/B-roll brackets, no word count notes.
"""
    return call_gemini_with_retry(client=client, prompt=prompt, model_name=model_name)


def generate_sr_script(
    client: genai.Client,
    course_title: str,
    unit_num: int,
    unit_title: str,
    script_meta: Dict[str, Any],
    tp_text: str,
    model_name: str,
) -> str:
    prompt = f"""
You are a senior Indian university faculty presenter recording a SWAYAM / UGC-DEB studio anchor segment (SR — Studio Recording Intro & Outro) accompanying the main Teleprompter lecture.

COURSE: {course_title}
UNIT {unit_num}: {unit_title}
SCRIPT {script_meta.get('script_number')}: {script_meta.get('script_title')}
TOPICS COVERED: {', '.join(script_meta.get('covered_topics', []))}
SUBTOPICS COVERED (TEACH ALL IN SEQUENCE WITHOUT NUMBERED SUB-HEADINGS IN SPOKEN PROSE): {', '.join(script_meta.get('covered_subtopics', []))}

MAIN LECTURE SUMMARY CONTEXT:
{tp_text[:6000]}

MANDATORY FORMAT & RULES:
Produce TWO clearly labeled spoken blocks only:
1. STUDIO INTRO (2 Minutes | ~260–320 words):
   - Open with "Hello Learners!"
   - Introduce the course, Unit {unit_num}, and the specific focus of this session.
   - Establish why this topic matters in contemporary Indian industry, governance, or research, and state the session's learning outcomes in clear spoken prose.
2. STUDIO OUTRO (2 Minutes | ~260–320 words):
   - Recap the core conceptual pillars covered in this lecture using spoken transitions.
   - Prompt learners to engage with the Quadrant-2 e-Content (SLM chapter) and Quadrant-3 self-assessment quiz on the LMS.
   - Close with a forward-looking **Coming up next** teaser for the next module and a warm academic sign-off.

STRICT CONSTRAINTS:
- Write natural, unhurried spoken teleprompter paragraphs.
- Do NOT use numbered sub-headings, bullet lists, tables, or production/camera cues.
"""
    return call_gemini_with_retry(client=client, prompt=prompt, model_name=model_name)


# ------------------------------------------------------------------------------
# INSTITUTIONAL .DOCX BUILDER (PLAIN TEXT, RUNNING HEADER/FOOTER, PAGE BREAKS)
# ------------------------------------------------------------------------------
def set_cell_border_plain(cell):
    """Ensure clean, unshaded, standard black hairline border for metadata grid only."""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tcBorders>"
    )
    tcPr.append(borders)


def add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(
        r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w")
    )
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_formatted_paragraph(doc: Document, text: str, space_after: float = 8.0):
    """Render plain paragraph preserving **bold** inline cues without color or boxes."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    tokens = re.split(r"(\*\*.*?\*\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
        else:
            r = p.add_run(tok)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
    return p


def build_institutional_script_docx(
    course_title: str,
    unit_num: int,
    unit_title: str,
    script_meta: Dict[str, Any],
    tp_text: str,
    sr_text: str,
) -> bytes:
    """
    Strictly compliant UGC-DEB / SWAYAM .docx:
    - Plain text layout (Times New Roman 12pt)
    - Running header & footer with page numbers
    - Page breaks between modules (Metadata -> TP -> SR)
    - Zero color-coded boxes or shaded tables
    """
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

        # Running Header
        header = section.header
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hrun = hp.add_run(
            f"{course_title} | Unit {unit_num} | Script {script_meta.get('script_number')}"
        )
        hrun.font.name = "Times New Roman"
        hrun.font.size = Pt(9)

        # Running Footer
        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        frun1 = fp.add_run("UGC-DEB / SWAYAM Quadrant-1 Video Script   |   Page ")
        frun1.font.name = "Times New Roman"
        frun1.font.size = Pt(9)
        add_page_number_to_run(frun1)

    # Normal style defaults
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)

    # Title Block (Plain text, bold)
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(12)
    tr = title_p.add_run("SWAYAM / UGC-DEB QUADRANT-1 VIDEO LECTURE SCRIPT")
    tr.bold = True
    tr.font.name = "Times New Roman"
    tr.font.size = Pt(14)

    # Plain unshaded metadata table
    meta_rows = [
        ("Course Title", course_title),
        ("Unit Number & Title", f"Unit {unit_num}: {unit_title}"),
        (
            "Script Number & Title",
            f"Script {script_meta.get('script_number')}: {script_meta.get('script_title')}",
        ),
        ("Topics Covered", ", ".join(script_meta.get("covered_topics", []))),
        ("Learning Objectives", "; ".join(script_meta.get("learning_objectives", []))),
        ("Target Duration", "TP: 20–30 Minutes | SR (Intro + Outro): 4 Minutes"),
    ]
    tbl = doc.add_table(rows=len(meta_rows), cols=2)
    for idx, (k, v) in enumerate(meta_rows):
        row = tbl.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(2.2)
        c1.width = Inches(4.3)
        set_cell_border_plain(c0)
        set_cell_border_plain(c1)

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(3)
        r0 = p0.add_run(k)
        r0.bold = True
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(11)

        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(3)
        r1 = p1.add_run(str(v))
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(11)

    # Page Break before Module 1: TP Script
    doc.add_page_break()

    tp_hdr = doc.add_paragraph()
    tp_hdr.paragraph_format.space_after = Pt(10)
    tpr = tp_hdr.add_run("PART A: TELEPROMPTER LECTURE SCRIPT (TP)")
    tpr.bold = True
    tpr.font.name = "Times New Roman"
    tpr.font.size = Pt(13)

    for para in tp_text.splitlines():
        clean_p = para.strip()
        if not clean_p:
            continue
        # Strip accidental markdown heading hashes if model emitted any
        clean_p = re.sub(r"^#+\s*", "", clean_p)
        add_formatted_paragraph(doc, clean_p, space_after=8.0)

    # Page Break before Module 2: SR Script
    doc.add_page_break()

    sr_hdr = doc.add_paragraph()
    sr_hdr.paragraph_format.space_after = Pt(10)
    srr = sr_hdr.add_run("PART B: STUDIO RECORDING SCRIPT — INTRO & OUTRO (SR)")
    srr.bold = True
    srr.font.name = "Times New Roman"
    srr.font.size = Pt(13)

    for para in sr_text.splitlines():
        clean_p = para.strip()
        if not clean_p:
            continue
        clean_p = re.sub(r"^#+\s*", "", clean_p)
        add_formatted_paragraph(doc, clean_p, space_after=8.0)

    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue()



NON_VIDEO_MARKERS = ("introductory caselet", "summary", "key terms", "descriptive questions", "references", "case study")


CITY_SECTOR_SLOTS = [
    ("Bengaluru, Karnataka", "enterprise SaaS & digital technology"),
    ("Ahmedabad, Gujarat", "pharmaceuticals & specialty healthcare"),
    ("Gurugram, Haryana", "BFSI, FinTech & financial services"),
    ("Kochi, Kerala", "maritime logistics, retail & hospitality"),
    ("Hyderabad, Telangana", "renewable energy, infrastructure & biotech"),
    ("Jaipur, Rajasthan", "handicrafts export, FMCG & consumer goods"),
    ("Kolkata, West Bengal", "heavy engineering, tea estates & supply chain"),
    ("Indore, Madhya Pradesh", "agro-processing, edtech & mid-market manufacturing"),
]


def generate_ehcb_unit_video_tp(
    client: genai.Client,
    course_title: str,
    semester_label: str,
    unit_num: int,
    unit_title: str,
    video_num: int,
    total_videos: int,
    section_title: str,
    subtopics: List[str],
    prior_protagonists: List[str],
    model_name: str,
    next_section_title: str = "",
) -> str:
    sub_str = " · ".join(subtopics) if subtopics else section_title
    slot_idx = (video_num - 1) % len(CITY_SECTOR_SLOTS)
    assigned_city, assigned_sector = CITY_SECTOR_SLOTS[slot_idx]
    is_last = (video_num % total_videos == 0) if total_videos > 0 else False
    used_str = "; ".join(prior_protagonists) if prior_protagonists else "None yet"

    closing_rule = (
        f"6. FINAL UNIT SYNTHESIS (NO 'Coming up next —'): Because this is the final video of {unit_title} ({total_videos} videos total), "
        f"DO NOT include 'Coming up next —'. Instead, after 'In short —', write a warm, thorough closing synthesis of all 5 sections of Unit {unit_num} "
        f"AND explicitly callback by full name and city to EVERY protagonist from this unit: {used_str}, plus today's protagonist in {assigned_city}."
        if is_last else
        f"6. BRIDGE TO NEXT VIDEO: End with a bold inline **Coming up next —** previewing Video {video_num + 1} ({next_section_title}). Use ONLY that exact section title."
    )

    prompt = f"""You are a senior Indian MBA professor recording a SWAYAM / UGC-DEB Teleprompter (TP) video lecture.
Write Video {video_num} ({total_videos} videos in this unit) for a complete Unit lecture bundle matching exact broadcast prose standards.

COURSE: {course_title} ({semester_label})
UNIT: {unit_title}
VIDEO HEADER: Video {video_num} — Section {section_title}
SUB-TOPICS: {sub_str}
MANDATORY SETTING FOR THIS VIDEO: {assigned_city} — {assigned_sector} sector (DO NOT use Coimbatore or CNC machining).
PRIOR PROTAGONISTS ALREADY USED IN THIS UNIT (DO NOT REUSE ANY FIRST NAME, SURNAME, COMPANY, OR CITY): {used_str}

MANDATORY STRUCTURE & STYLE RULES:
1. OPENING & STORY ANCHOR: Start spoken prose with 'Hello learners!' (or 'Hello learners, welcome back!'), and in your second or third sentence explicitly set the story in {assigned_city} in the {assigned_sector} sector. Introduce a realistic Indian HR/business protagonist (distinct Indian full name, role, realistic company name in {assigned_city}) facing a concrete operational dilemma tied directly to {section_title}. NEVER use Coimbatore, Pune, Bhubaneswar, or Rajkot unless explicitly specified in MANDATORY SETTING FOR THIS VIDEO, and NEVER name any company starting with 'Apex' or 'Kovai'.
2. SEQUENTIAL COVERAGE: Teach ALL sub-topics ({sub_str}) thoroughly in sequence (target 2,600–3,200 words of rich spoken essay prose, 20–25 minutes). Weave the protagonist's dilemma throughout every concept rather than dropping the story after the intro.
3. ZERO NUMBERED SUB-HEADINGS OR MARKDOWN SYMBOLS: Do NOT output headings, bullet lists, or single-asterisk italics like *what* or *how* inside the spoken script. Write pure, clean spoken paragraphs.
4. MANDATORY BOLD INLINE CUES: Include bold inline cues naturally at the start of transition paragraphs:
   - **Pause and ask —** (at least 2 reflective learner questions)
   - **Quick consolidation —** (mid-video recap)
   - **In short —** (end-of-topic synthesis)
5. DEPTH & NUANCE: Include concrete operational examples, nuances/trade-offs, and practical managerial takeaways.
{closing_rule}

Output ONLY the spoken Teleprompter paragraphs (no markdown headers, no stage directions in brackets, no bullet points, no single asterisks)."""
    return call_gemini_with_retry(client=client, prompt=prompt, model_name=model_name)


def build_consolidated_unit_docx(
    course_title: str,
    semester_label: str,
    unit_title: str,
    video_blocks: List[Dict[str, Any]],
    faculty_name: str = "[Faculty Name]",
    institution_name: str = "[Institution Name]",
) -> bytes:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(12)

    def add_cover_line(text: str, bold: bool = False, size: float = 12, space_after: float = 10):
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(space_after)
        run = para.add_run(text)
        run.bold = bold
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        return para

    first_v = video_blocks[0]["video_num"] if video_blocks else 1
    last_v = video_blocks[-1]["video_num"] if video_blocks else len(video_blocks)

    # Centered Cover Page matching reference layout
    add_cover_line(course_title, bold=True, size=20, space_after=10)
    add_cover_line(semester_label, bold=False, size=14, space_after=30)
    add_cover_line(unit_title, bold=True, size=16, space_after=60)
    add_cover_line(f"Video Lecture Scripts — Videos {first_v} to {last_v}", bold=False, size=13, space_after=10)
    add_cover_line("Format: Teleprompter (TP)", bold=False, size=12, space_after=60)
    add_cover_line(f"Faculty: {faculty_name}", bold=False, size=12, space_after=10)
    add_cover_line(f"Institution: {institution_name}", bold=False, size=12, space_after=10)

    cues = (
        "Pause and ask —",
        "Quick consolidation —",
        "In short —",
        "Coming up next —",
        "Pause and ask -",
        "Quick consolidation -",
        "In short -",
        "Coming up next -",
    )

    for vb in video_blocks:
        doc.add_page_break()

        # Video Header (16pt Bold, Justified, 1.5 line spacing)
        p_hdr = doc.add_paragraph()
        p_hdr.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_hdr.paragraph_format.space_before = Pt(0)
        p_hdr.paragraph_format.space_after = Pt(10)
        p_hdr.paragraph_format.line_spacing = 1.5
        r_hdr = p_hdr.add_run(f"Video {vb['video_num']} — Section {vb['section_title']}")
        r_hdr.bold = True
        r_hdr.font.name = "Calibri"
        r_hdr.font.size = Pt(16)

        # Sub-topics Metadata Line (12pt Regular, Justified, 1.5 line spacing)
        sub_line = " · ".join(vb.get("subtopics", []))
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(10)
        p_sub.paragraph_format.line_spacing = 1.5
        r_sub = p_sub.add_run(f"Sub-topics: {sub_line}  |  Format: TP  |  Target duration: 20–25 minutes")
        r_sub.font.name = "Calibri"
        r_sub.font.size = Pt(12)

        # Justified Spoken Teleprompter Paragraphs (12pt Calibri, 1.5 line spacing, 10pt after)
        for raw_para in vb["tp_text"].splitlines():
            txt = raw_para.strip()
            if not txt:
                continue
            clean_txt = txt.replace("**", "").replace("*", "")
            para = doc.add_paragraph()
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(10)
            para.paragraph_format.line_spacing = 1.5
            matched_cue = next((c for c in cues if clean_txt.startswith(c)), None)
            if matched_cue:
                r1 = para.add_run(matched_cue)
                r1.bold = True
                r1.font.name = "Calibri"
                r1.font.size = Pt(12)
                r2 = para.add_run(clean_txt[len(matched_cue):])
                r2.font.name = "Calibri"
                r2.font.size = Pt(12)
            else:
                r = para.add_run(clean_txt)
                r.font.name = "Calibri"
                r.font.size = Pt(12)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


NON_VIDEO_MARKERS = ("introductory caselet", "summary", "key terms", "descriptive questions", "references", "case study")


def parse_tutorial_dev_plan(
    headers: List[str],
    rows: List[List[str]],
    unit_col: str,
    topic_col: str,
    subtopic_col: str,
    video_no_col: str,
    script_name_col: str,
    faculty_col: str,
) -> List[Dict[str, Any]]:
    u_idx = headers.index(unit_col)
    t_idx = headers.index(topic_col)
    s_idx = headers.index(subtopic_col)
    v_idx = headers.index(video_no_col) if video_no_col in headers else -1
    sc_idx = headers.index(script_name_col) if script_name_col in headers else -1
    f_idx = headers.index(faculty_col) if faculty_col in headers else -1

    units_list: List[Dict[str, Any]] = []
    cur_unit: Optional[Dict[str, Any]] = None
    cur_sec: Optional[Dict[str, Any]] = None

    for r_idx, r in enumerate(rows):
        u_val = r[u_idx].strip() if len(r) > u_idx else ""
        t_val = r[t_idx].strip() if len(r) > t_idx else ""
        s_val = r[s_idx].strip() if len(r) > s_idx else ""
        v_val = r[v_idx].strip() if v_idx >= 0 and len(r) > v_idx else ""
        sc_val = r[sc_idx].strip() if sc_idx >= 0 and len(r) > sc_idx else ""
        f_val = r[f_idx].strip() if f_idx >= 0 and len(r) > f_idx else ""

        if u_val and not u_val.isdigit():
            cur_unit = {
                "unit_number": len(units_list) + 1,
                "unit_title": u_val,
                "sheet_row_idx": r_idx,
                "script_name": sc_val or f"Unit {len(units_list) + 1}_EHCB",
                "faculty_name": f_val if (f_val and f_val != "0") else "[Faculty Name]",
                "sections": [],
            }
            units_list.append(cur_unit)
            cur_sec = None

        if not cur_unit:
            continue

        if t_val and not t_val.isdigit():
            low_t = t_val.lower()
            if any(m in low_t for m in NON_VIDEO_MARKERS):
                cur_sec = None
                continue
            v_num = len(cur_unit["sections"]) + 1
            if v_val:
                try:
                    v_num = int(float(v_val))
                except ValueError:
                    pass
            cur_sec = {
                "video_num": v_num,
                "section_title": t_val,
                "subtopics": [],
            }
            cur_unit["sections"].append(cur_sec)

        if cur_sec and s_val and "minutes" not in s_val.lower():
            if s_val not in cur_sec["subtopics"]:
                cur_sec["subtopics"].append(s_val)

    return [u for u in units_list if u["sections"]]

# ------------------------------------------------------------------------------
# STREAMLIT UI WORKFLOW (STEPS 1 -> 2 -> 3)
# ------------------------------------------------------------------------------
def render_script_maker_ui(credentials=None, gemini_api_key="", model_name=DEFAULT_MODEL, drive_svc=None, sheets_svc=None, default_drive_folder=""):
    st.subheader("Phase-1A: UGC-DEB / SWAYAM Video Script Maker (v3.20)")
    if drive_svc is None or sheets_svc is None:
        if not credentials:
            st.warning("Sign in with Google Drive and Sheets first.")
            return
        drive_svc, sheets_svc = get_google_services(credentials)
    if not gemini_api_key:
        st.warning("GEMINI_API_KEY is missing.")
        return
    client = genai.Client(api_key=gemini_api_key, http_options={"api_version": "v1beta"})

    build_mode = st.radio("Generation Mode", ["Tutorial Development Plan Mode (Complete Unit .docx — EHCB Spec)", "Course Syllabus Doc Mode (Individual Scripts per Row)"], horizontal=True, key="sm_build_mode")
    with st.expander("1. Master Tracker & Credit Structure Configuration", expanded=True):
        c1, c2 = st.columns(2)
        with c1:
            sheet_url = st.text_input(
                "Master Tracker Google Sheet URL / ID",
                key="sm_sheet_url",
                placeholder="https://docs.google.com/spreadsheets/d/...",
            )
            sheet_tab = st.text_input(
                "Worksheet Tab Name",
                value="Tutorial Development Plan",
                key="sm_sheet_tab",
            )
            root_drive_folder = st.text_input(
                "Target Root Google Drive Folder URL / ID",
                key="sm_drive_folder",
                placeholder="https://drive.google.com/drive/folders/...",
            )
        with c2:
            units_per_subject = st.number_input(
                "Units per Subject", min_value=1, max_value=20, value=4, key="sm_units"
            )
            topics_per_unit = st.number_input(
                "Topics per Unit", min_value=1, max_value=15, value=4, key="sm_topics"
            )
            scripts_per_unit = st.number_input(
                "Scripts per Unit", min_value=1, max_value=10, value=2, key="sm_scripts"
            )
            overwrite_existing = st.checkbox(
                "Overwrite rows that already have a Video Script Link",
                value=False,
                key="sm_overwrite",
            )

    # STEP 1: Load & Inspect Master Tracker Sheet
    if st.button("Step 1: Load Master Tracker Sheet", use_container_width=True):
        sp_id = extract_id_from_url(sheet_url)
        if not sp_id:
            st.error("Invalid Google Sheet URL or ID.")
        else:
            try:
                try:
                    headers, rows = read_sheet_rows(sheets_svc, sp_id, sheet_tab)
                except HttpError as e:
                    if e.resp.status == 400 and "Office file" in str(e):
                        meta = drive_svc.files().get(fileId=sp_id, fields="name", supportsAllDrives=True).execute()
                        copied = drive_svc.files().copy(fileId=sp_id, body={"name": meta.get("name", "Tracker") + " (Google Sheet)", "mimeType": "application/vnd.google-apps.spreadsheet"}, supportsAllDrives=True).execute()
                        sp_id = copied["id"]
                        headers, rows = read_sheet_rows(sheets_svc, sp_id, sheet_tab)
                        st.info(f"Auto-converted Excel (.xlsx) to native Google Sheet: https://docs.google.com/spreadsheets/d/{sp_id}")
                    else:
                        raise
                st.session_state["sm_headers"] = headers
                st.session_state["sm_rows"] = rows
                st.session_state["sm_sp_id"] = sp_id
                st.success(f"Loaded {len(rows)} rows with columns: {', '.join(headers)}")
            except HttpError as err:
                st.error(f"Google Sheets API error: {err}")

    headers: List[str] = st.session_state.get("sm_headers", [])
    rows: List[List[str]] = st.session_state.get("sm_rows", [])
    sp_id: str = st.session_state.get("sm_sp_id", "")

    if not headers or not rows:
        return

    if build_mode.startswith("Tutorial Development Plan"):
        def def_find(pats):
            for i, h in enumerate(headers):
                if any(p in h.lower() for p in pats):
                    return i
            return 0

        m1, m2, m3 = st.columns(3)
        with m1:
            unit_col = st.selectbox("Unit Name Column", options=headers, index=def_find(["unit name", "module name"]))
            video_no_col = st.selectbox("Video No. Column", options=headers, index=def_find(["video no"]))
        with m2:
            topic_col = st.selectbox("Topic / Section Column", options=headers, index=def_find(["section", "topic"]))
            script_name_col = st.selectbox("Recording Script / Output Link Column", options=headers, index=def_find(["recording script", "ehcb script", "script"]))
        with m3:
            subtopic_col = st.selectbox("Subtopic Name Column", options=headers, index=def_find(["subtopic", "sub-topic"]))
            faculty_col = st.selectbox("Faculty Name Column", options=headers, index=def_find(["faculty"]))

        c_a1, c_a2, c_a3 = st.columns([2, 1, 1])
        with c_a1:
            tdp_course = st.text_input("Course / Subject Title", value="Enterprise HR Capabilities Building", key="tdp_course")
        with c_a2:
            tdp_sem = st.text_input("Programme / Semester", value="MBA Semester 2", key="tdp_sem")
        with c_a3:
            tdp_inst = st.text_input("Institution", value="[Institution Name]", key="tdp_inst")

        parsed_units = parse_tutorial_dev_plan(headers, rows, unit_col, topic_col, subtopic_col, video_no_col, script_name_col, faculty_col)
        if not parsed_units:
            st.warning("No units/chapters detected in the selected columns. Check the worksheet tab and column mapping.")
            return

        unit_labels = [f"{u['unit_title']} (Sheet Row {u['sheet_row_idx'] + 2} | {len(u['sections'])} Videos | Output: {u['script_name']}.docx)" for u in parsed_units]
        sel_unit_labels = st.multiselect("Select Unit(s) to Generate Complete Unit Script Bundle (.docx)", options=unit_labels, default=unit_labels[1:2] if len(unit_labels) > 1 else unit_labels)

        for lbl in sel_unit_labels:
            u_obj = parsed_units[unit_labels.index(lbl)]
            with st.expander(f"Preview Unit Structure - {u_obj['unit_title']}", expanded=True):
                st.json(u_obj)

        if st.button("Generate Complete Unit Production Scripts (.docx), Upload to Drive & Write Link in Tutorial Plan", type="primary", use_container_width=True):
            folder_id = extract_id_from_url(root_drive_folder)
            if not folder_id:
                st.error("Provide a valid Target Root Google Drive Folder URL or ID.")
                return
            sc_idx = headers.index(script_name_col)
            for lbl in sel_unit_labels:
                u_obj = parsed_units[unit_labels.index(lbl)]
                r_idx = u_obj["sheet_row_idx"]
                row_vals = rows[r_idx]
                existing = row_vals[sc_idx].strip() if len(row_vals) > sc_idx else ""
                if "drive.google.com" in existing and not overwrite_existing:
                    st.info(f"Skipping {u_obj['unit_title']} - Drive link already exists: {existing}")
                    continue

                video_blocks: List[Dict[str, Any]] = []
                protagonists: List[str] = []
                secs = u_obj["sections"]
                prog = st.progress(0.0)
                try:
                    for v_idx, sec in enumerate(secs):
                        with st.spinner(f"Generating Video {sec['video_num']} - Section {sec['section_title']}..."):
                            tp_text = generate_ehcb_unit_video_tp(
                                client=client,
                                course_title=tdp_course,
                                semester_label=tdp_sem,
                                unit_num=u_obj["unit_number"],
                                unit_title=u_obj["unit_title"],
                                video_num=sec["video_num"],
                                total_videos=len(secs),
                                section_title=sec["section_title"],
                                subtopics=sec["subtopics"],
                                prior_protagonists=protagonists,
                                next_section_title=next((x["section_title"] for x in secs if x["video_num"] == sec["video_num"] + 1), ""),
                                model_name=model_name,
                            )
                            m_p = re.search(
                                r"(?:Meet|meet|Picture this:|introduce|case of|where)\s+([A-Z](?:\.|[a-z]+)\s+(?:[A-Z](?:\.|[a-z]+)\s+)?[A-Z][a-z]+)",
                                tp_text[:1800],
                            )
                            p_name = m_p.group(1).strip() if m_p else f"Protagonist of Video {sec['video_num']}"
                            m_city = re.search(r"\b(?:in|of|at|from|based in|headquartered in)\s+([A-Z][a-z]+(?:,\s*[A-Z][a-z]+)?)", tp_text[:1800])
                            actual_city = m_city.group(1).strip() if m_city else CITY_SECTOR_SLOTS[(sec["video_num"] - 1) % len(CITY_SECTOR_SLOTS)][0]
                            protagonists.append(f"Video {sec['video_num']} ({sec['section_title']}): {p_name} ({actual_city})")
                            video_blocks.append({
                                "video_num": sec["video_num"],
                                "section_title": sec["section_title"],
                                "subtopics": sec["subtopics"],
                                "tp_text": tp_text,
                            })
                        prog.progress((v_idx + 1) / max(1, len(secs)))
                        if v_idx < len(secs) - 1:
                            time.sleep(13)

                    raw_fname = re.sub(r'[\/*?:"<>|]', '_', u_obj["script_name"])
                    filename = raw_fname if raw_fname.lower().endswith(".docx") else f"{raw_fname}.docx"
                    docx_bytes = build_consolidated_unit_docx(
                        course_title=tdp_course,
                        semester_label=tdp_sem,
                        unit_title=u_obj["unit_title"],
                        video_blocks=video_blocks,
                        faculty_name=u_obj["faculty_name"],
                        institution_name=tdp_inst,
                    )
                    file_url = upload_docx_to_drive(drive_svc, folder_id, filename, docx_bytes)
                    update_sheet_cell(sheets_svc, sp_id, sheet_tab, r_idx + 2, sc_idx, file_url)
                    st.success(f"Completed {u_obj['unit_title']} - {filename} uploaded & linked in Row {r_idx + 2}: {file_url}")
                except Exception as exc:
                    st.error(f"Failed generating {u_obj['unit_title']}: {type(exc).__name__}: {exc}")
        return

    # Column mapping
    col_map1, col_map2, col_map3 = st.columns(3)
    with col_map1:
        course_col = st.selectbox("Course / Subject Column", options=headers, index=0)
    with col_map2:
        default_syl_idx = min(1, len(headers) - 1)
        syllabus_col = st.selectbox(
            "Syllabus / Structure Link Column", options=headers, index=default_syl_idx
        )
    with col_map3:
        out_col_name = st.text_input(
            "Output Column Header", value="Video Script Link", key="sm_out_col"
        )

    row_options = [
        f"Row {i + 2}: {r[headers.index(course_col)] if len(r) > headers.index(course_col) else 'Untitled'}"
        for i, r in enumerate(rows)
    ]
    selected_labels = st.multiselect(
        "Select Rows to Process",
        options=row_options,
        default=row_options[:1],
        key="sm_selected_rows",
    )

    # STEP 2: Parse Syllabus & Preview Dynamic Script Plan
    if st.button("Step 2: Parse Syllabus & Preview Unit/Script Plan", use_container_width=True):
        plans: Dict[int, Dict[str, Any]] = {}
        progress = st.progress(0.0)
        for idx, label in enumerate(selected_labels):
            row_idx = row_options.index(label)
            row_vals = rows[row_idx]
            c_idx = headers.index(course_col)
            s_idx = headers.index(syllabus_col)

            course_title = row_vals[c_idx].strip() if len(row_vals) > c_idx else f"Course_{row_idx+2}"
            syl_ref = row_vals[s_idx].strip() if len(row_vals) > s_idx else ""

            if not syl_ref:
                st.warning(f"Row {row_idx + 2} ({course_title}) has an empty syllabus cell; skipping.")
                continue

            with st.spinner(f"Fetching & structuring syllabus for {course_title}..."):
                try:
                    syl_text = fetch_drive_text_or_docx(drive_svc, syl_ref)
                    if not (syl_text or "").strip():
                        st.error(f"Row {row_idx + 2} ({course_title}): Syllabus file is empty or unreadable (check Drive permissions / scanned PDF).")
                        continue
                    plan = parse_syllabus_structure(
                        client=client,
                        course_title=course_title,
                        syllabus_text=syl_text,
                        units_per_subject=int(units_per_subject),
                        topics_per_unit=int(topics_per_unit),
                        scripts_per_unit=int(scripts_per_unit),
                        model_name=model_name,
                    )
                except Exception as exc:
                    st.error(f"Row {row_idx + 2} ({course_title}) failed: {type(exc).__name__}: {exc}")
                    continue
                plans[row_idx] = {
                    "course_title": course_title,
                    "syllabus_text": syl_text,
                    "plan": plan,
                }
            progress.progress((idx + 1) / max(1, len(selected_labels)))

        st.session_state["sm_plans"] = plans
        if plans:
            st.success(f"Parsed structure for {len(plans)} subject(s).")

    plans: Dict[int, Dict[str, Any]] = st.session_state.get("sm_plans", {})
    if plans:
        for r_idx, item in plans.items():
            with st.expander(f"Preview Plan — Row {r_idx + 2}: {item['course_title']}", expanded=False):
                st.json(item["plan"])

    # STEP 3: Generate TP + SR .docx, Upload to Drive, Sync Sheet Link
    if st.button(
        "Step 3: Generate Video Scripts (.docx), Upload to Drive & Update Sheet",
        type="primary",
        use_container_width=True,
    ):
        folder_id = extract_id_from_url(root_drive_folder)
        if not folder_id:
            st.error("Provide a valid Target Root Google Drive Folder URL or ID.")
            return
        if not plans:
            st.error("Run Step 2 first to parse syllabus structures.")
            return

        out_col_idx, updated_headers = ensure_output_column(
            sheets_svc, sp_id, sheet_tab, headers, out_col_name
        )
        st.session_state["sm_headers"] = updated_headers

        for r_idx, item in plans.items():
            row_vals = rows[r_idx]
            existing_link = (
                row_vals[out_col_idx].strip() if len(row_vals) > out_col_idx else ""
            )
            if existing_link and not overwrite_existing:
                st.info(
                    f"Skipping Row {r_idx + 2} ({item['course_title']}) — already has link: {existing_link}"
                )
                continue

            course_title = item["course_title"]
            syl_text = item["syllabus_text"]
            units = item["plan"].get("units", [])

            safe_course_folder = re.sub(r'[\\/*?:"<>|]', "_", course_title)[:80]
            course_folder_id = get_or_create_subfolder(
                drive_svc, folder_id, f"{safe_course_folder} - Video Scripts"
            )
            course_folder_link = f"https://drive.google.com/drive/folders/{course_folder_id}"

            total_scripts = sum(len(u.get("scripts", [])) for u in units)
            done_scripts = 0
            prog_bar = st.progress(0.0)
            status_box = st.empty()

            for u in units:
                u_num = u.get("unit_number", 1)
                u_title = u.get("unit_title", f"Unit {u_num}")
                for sc in u.get("scripts", []):
                    s_num = sc.get("script_number", 1)
                    s_title = sc.get("script_title", f"Script {s_num}")
                    status_box.info(
                        f"[{course_title}] Generating Unit {u_num} / Script {s_num}: {s_title}..."
                    )

                    tp_text = generate_tp_script(
                        client=client,
                        course_title=course_title,
                        unit_num=u_num,
                        unit_title=u_title,
                        script_meta=sc,
                        syllabus_excerpt=syl_text,
                        model_name=model_name,
                    )
                    sr_text = generate_sr_script(
                        client=client,
                        course_title=course_title,
                        unit_num=u_num,
                        unit_title=u_title,
                        script_meta=sc,
                        tp_text=tp_text,
                        model_name=model_name,
                    )

                    docx_bytes = build_institutional_script_docx(
                        course_title=course_title,
                        unit_num=u_num,
                        unit_title=u_title,
                        script_meta=sc,
                        tp_text=tp_text,
                        sr_text=sr_text,
                    )

                    clean_s_title = re.sub(r'[\\/*?:"<>|]', "_", s_title)[:60]
                    filename = f"U{u_num:02d}_S{s_num:02d}_{clean_s_title}.docx"
                    upload_docx_to_drive(
                        drive_svc, course_folder_id, filename, docx_bytes
                    )

                    done_scripts += 1
                    prog_bar.progress(done_scripts / max(1, total_scripts))

            write_sheet_cell(
                sheets_svc,
                sp_id,
                sheet_tab,
                row_number_1based=r_idx + 2,
                col_idx_0based=out_col_idx,
                value=course_folder_link,
            )
            status_box.success(
                f"Completed {done_scripts} scripts for '{course_title}' -> {course_folder_link}"
            )


if __name__ == "__main__":
    st.set_page_config(page_title="SLM Phase-1A Video Script Maker", layout="wide")
    st.title("SLM Automation Pipeline — Phase-1A Video Script Maker (v3.20)")
    api_key = st.sidebar.text_input("Gemini API Key", type="password")
    model_choice = st.sidebar.selectbox(
        "Gemini Model",
        options=["gemini-3-flash-preview", "gemini-2.5-flash"],
        index=0,
    )
    st.sidebar.info(
        "Import `render_script_maker_ui` inside `layer5_app.py` to pass active Google OAuth/Service Account credentials, or configure `st.secrets`."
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
