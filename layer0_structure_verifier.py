"""
Layer 0: Subject Structure vs. University Syllabus Verification & Change-Sync Engine
Standalone module (zero modifications to Layer 1, Layer 4, or Layer 5):
- Credit-to-Unit count (4->14, 3->9, 2->5)
- Zero addition / zero omission of syllabus topics
- Strict syllabus sequence preservation
- Self-study topics included in content WITHOUT printing "Self-Study / Self-Learning Topic" labels
- Exactly 5 Learning Outcomes (1-2 lines each) + X.1 / X.1.1 numbering + Summary/Keywords/SAQ/References + No emojis
"""
import io
import re
import docx
from docx.shared import Pt

CREDIT_UNIT_MAP = {4: 14, 3: 9, 2: 5}

STOPWORDS = {
    "and", "or", "the", "of", "in", "to", "for", "with", "on", "a", "an", "using",
    "via", "by", "from", "into", "basics", "overview", "introduction", "concepts",
    "principles", "fundamentals", "techniques", "tools", "applications", "management",
    "self", "learning", "study", "topic", "topics", "module", "unit"
}

EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]")


def _tokenize(text: str) -> set:
    words = re.findall(r"[a-zA-Z0-9\+\#\-]{2,}", text.lower())
    return {w for w in words if w not in STOPWORDS}


def extract_course_from_syllabus_text(syllabus_text: str, subject_name: str) -> dict:
    """Extracts credits, ordered modules/topics, and self-study topics for subject_name."""
    lines = [ln.strip() for ln in syllabus_text.splitlines() if ln.strip()]
    clean_subj = re.sub(r"[^a-z0-9]+", " ", subject_name.lower()).strip()
    subj_tokens = [t for t in clean_subj.split() if len(t) > 2]

    best_idx = -1
    best_hits = 0
    for idx, ln in enumerate(lines):
        low = re.sub(r"[^a-z0-9]+", " ", ln.lower())
        if clean_subj in low and idx > 120:
            best_idx = idx
            break
        hits = sum(1 for t in subj_tokens if t in low)
        if idx > 120 and hits > best_hits and hits >= max(2, len(subj_tokens) - 1):
            best_hits = hits
            best_idx = idx

    if best_idx == -1:
        best_idx = 0

    window = lines[max(0, best_idx - 25): min(len(lines), best_idx + 140)]
    block = "\n".join(window)

    credits = 4
    m_cr = re.search(r"Credits\s+Assigned[\s\S]{0,120}?\b0?([2348])\b", block, re.I)
    if not m_cr:
        m_cr = re.search(r"\b0?([2348])\s+\-\s+\-\s+0?\1\b", block)
    if m_cr:
        credits = int(m_cr.group(1))

    mod_area_m = re.search(r"Detailed\s+Content([\s\S]*?)(?:Text\s*Books?|TEXTBOOK)", block, re.I)
    mod_area = mod_area_m.group(1) if mod_area_m else block

    self_study = []
    for sl_m in re.finditer(
        r"Self[\-\s]*(?:learning|study)(?:\s+topics?)?\s*:\s*([^\n]+(?:\n(?![0-9]\b|Module|Text|CO\d)[^\n]+)?)",
        mod_area,
        re.I,
    ):
        raw_sl = re.sub(r"\s+", " ", sl_m.group(1)).strip(" .;")
        for item in re.split(r"[;,]", raw_sl):
            it = item.strip(" .")
            if len(it) >= 4:
                self_study.append(it)

    cleaned_area = re.sub(
        r"Self[\-\s]*(?:learning|study)(?:\s+topics?)?\s*:\s*[^\n]+", " ", mod_area, flags=re.I
    )
    cleaned_area = re.sub(r"\bCO\d(?:\s*,\s*CO\d)*\b", " ", cleaned_area)
    cleaned_area = re.sub(r"\b0?\d{1,2}\b", " ", cleaned_area)
    raw_phrases = re.split(r"[;\.]", cleaned_area)
    topics = []
    for ph in raw_phrases:
        ph_c = re.sub(r"\s+", " ", ph).strip(" :-,")
        if len(ph_c) >= 6 and not ph_c.lower().startswith(("hours", "co mapping", "module no")):
            topics.append(ph_c)

    return {
        "subject": subject_name,
        "credits": credits,
        "expected_units": CREDIT_UNIT_MAP.get(credits, 14),
        "topics": topics[:45],
        "self_study_topics": self_study,
    }


def parse_structure_docx(docx_bytes: bytes) -> dict:
    """Parses a Subject Units & Structure .docx file against Content Team formatting rules."""
    doc = docx.Document(io.BytesIO(docx_bytes))
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    units = {}
    cur_u = None
    in_lo = False
    for p in paras:
        m_u = re.match(r"^Unit\s+(\d+)\s*[:\-]\s*(.+)", p, re.I)
        if m_u:
            u_num = int(m_u.group(1))
            u_title = m_u.group(2).strip()
            if u_num not in units:
                units[u_num] = {
                    "unit_no": u_num,
                    "title": u_title,
                    "lines": [],
                    "lo_items": [],
                    "has_subtopics": False,
                    "closing": set(),
                }
            cur_u = u_num
            in_lo = False
            continue

        if cur_u is not None:
            if re.match(r"^Learning\s+(?:Objectives|Outcomes)", p, re.I):
                in_lo = True
                continue
            if re.match(r"^(?:Detailed\s+Unit\s+Structure|Structure\s*:|\d+\.1\b)", p, re.I):
                in_lo = False

            if in_lo:
                if not p.lower().startswith("after completing this unit"):
                    units[cur_u]["lo_items"].append(p)
            else:
                units[cur_u]["lines"].append(p)
                if re.match(r"^\d+\.\d+\.\d+\b", p):
                    units[cur_u]["has_subtopics"] = True
                for cl in ("summary", "keywords", "self-assessment", "references"):
                    if re.search(rf"\b{re.escape(cl)}", p, re.I):
                        units[cur_u]["closing"].add(cl)

    full_text = "\n".join(paras)
    return {
        "unit_count": len(units),
        "units": units,
        "full_text": full_text,
        "lines": paras,
        "tokens": _tokenize(full_text),
    }


def verify_structure_against_syllabus(syllabus_data: dict, struct_bytes: bytes) -> dict:
    """Verifies Structure .docx against Syllabus + Content Team prompt constraints."""
    st_data = parse_structure_docx(struct_bytes)
    exp_u = syllabus_data["expected_units"]
    act_u = st_data["unit_count"]
    unit_count_ok = (act_u == exp_u)

    indexed_lines = [(idx, ln, _tokenize(ln)) for idx, ln in enumerate(st_data["lines"])]

    matched_topics = []
    missing_topics = []
    matched_positions = []
    for tp in syllabus_data["topics"]:
        t_toks = _tokenize(tp)
        if not t_toks:
            continue
        best_pos = None
        for idx, _, l_toks in indexed_lines:
            if len(t_toks & l_toks) / len(t_toks) >= 0.5:
                best_pos = idx
                break
        if best_pos is not None:
            matched_topics.append(tp)
            matched_positions.append((tp, best_pos))
        else:
            missing_topics.append(tp)

    sequence_violations = []
    for i in range(1, len(matched_positions)):
        prev_tp, prev_pos = matched_positions[i - 1]
        cur_tp, cur_pos = matched_positions[i]
        if cur_pos + 25 < prev_pos:
            sequence_violations.append(f"'{cur_tp}' appears earlier than '{prev_tp}'")

    missing_self_study = []
    leaked_self_study_labels = []
    for sl in syllabus_data["self_study_topics"]:
        sl_toks = _tokenize(sl)
        if not sl_toks:
            continue
        found = False
        for _, ln, l_toks in indexed_lines:
            if len(sl_toks & l_toks) / len(sl_toks) >= 0.5:
                found = True
                if re.search(r"self[\-\s]*(?:learning|study)\s*topic", ln, re.I):
                    leaked_self_study_labels.append(ln)
                break
        if not found:
            missing_self_study.append(sl)

    schema_gaps = []
    for u_no, u_info in sorted(st_data["units"].items()):
        if len(u_info["lo_items"]) != 5:
            schema_gaps.append(
                f"Unit {u_no}: has {len(u_info['lo_items'])} Learning Outcomes (expected exactly 5)"
            )
        if not u_info["has_subtopics"]:
            schema_gaps.append(f"Unit {u_no}: missing X.Y.Z subtopic numbering")
        miss_cl = {"summary", "keywords", "self-assessment", "references"} - u_info["closing"]
        if miss_cl:
            schema_gaps.append(f"Unit {u_no}: missing closing blocks {sorted(miss_cl)}")

    emoji_hits = EMOJI_RE.findall(st_data["full_text"])

    total_t = max(1, len(matched_topics) + len(missing_topics))
    cov_pct = round((len(matched_topics) / total_t) * 100, 1)

    is_clean = (
        unit_count_ok
        and not missing_topics
        and not missing_self_study
        and not leaked_self_study_labels
        and not sequence_violations
        and not schema_gaps
        and not emoji_hits
    )

    return {
        "subject": syllabus_data["subject"],
        "credits": syllabus_data["credits"],
        "expected_units": exp_u,
        "actual_units": act_u,
        "unit_count_ok": unit_count_ok,
        "topic_coverage_pct": cov_pct,
        "matched_topics": matched_topics,
        "missing_topics": missing_topics,
        "missing_self_study": missing_self_study,
        "leaked_self_study_labels": leaked_self_study_labels,
        "sequence_violations": sequence_violations,
        "schema_gaps": schema_gaps,
        "emoji_count": len(emoji_hits),
        "status": "APPROVED (100% Aligned)" if is_clean else "CHANGES REQUIRED",
    }


def build_reconciled_structure_bytes(struct_bytes: bytes, audit_res: dict) -> bytes:
    """Strips leaked self-study labels/emojis and reconciles missing syllabus topics cleanly."""
    doc = docx.Document(io.BytesIO(struct_bytes))

    for p in doc.paragraphs:
        txt = p.text
        cleaned = re.sub(
            r"\s*\(\s*Self[\-\s]*(?:Learning|Study)\s*Topics?\s*\)", "", txt, flags=re.I
        )
        cleaned = EMOJI_RE.sub("", cleaned)
        if cleaned != txt:
            p.text = cleaned.strip()

    miss_t = audit_res.get("missing_topics", [])
    miss_sl = audit_res.get("missing_self_study", [])
    if miss_t or miss_sl or not audit_res.get("unit_count_ok", True):
        target_p = None
        for p in doc.paragraphs:
            if re.match(r"^Unit\s+1\s*[:\-]", p.text.strip(), re.I):
                target_p = p

        def _add_before(text_val: str, bold: bool = False):
            np = target_p.insert_paragraph_before("") if target_p is not None else doc.add_paragraph("")
            r = np.add_run(text_val)
            r.bold = bold
            r.font.size = Pt(10.5)
            return np

        _add_before("Syllabus Verification & Change-Sync Reconciliation Notes", bold=True)
        _add_before(
            f"Credits: {audit_res['credits']} | Expected Units: {audit_res['expected_units']} | "
            f"Submitted Units: {audit_res['actual_units']} | Topic Coverage: {audit_res['topic_coverage_pct']}%"
        )
        for t in miss_t:
            _add_before(f"[Missing Syllabus Topic to Include] {t}")
        for s in miss_sl:
            _add_before(f"[Missing Syllabus Topic to Include] {s}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def fetch_drive_file_bytes(url_or_id: str, creds=None) -> tuple:
    """Fetches bytes and filename from Google Drive, Google Docs, or Google Sheets URLs."""
    import io
    m = re.search(r"/d/([a-zA-Z0-9_-]{15,})", url_or_id) or re.search(r"[?&]id=([a-zA-Z0-9_-]{15,})", url_or_id)
    file_id = m.group(1) if m else url_or_id.strip()

    if creds is None:
        try:
            import streamlit as _st
            for k in ("creds", "credentials", "google_creds", "oauth_creds", "drive_creds"):
                if k in _st.session_state and _st.session_state[k] is not None:
                    creds = _st.session_state[k]
                    break
        except Exception:
            pass

    if creds is None:
        try:
            import layer5_cloud as _l5c
            if hasattr(_l5c, "get_credentials"):
                creds = _l5c.get_credentials()
        except Exception:
            pass

    if creds is None:
        raise RuntimeError("Google Drive credentials not found in session. Please sign in at the top of the app first.")

    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload

    drive = build("drive", "v3", credentials=creds, cache_discovery=False)
    meta = drive.files().get(fileId=file_id, fields="name,mimeType", supportsAllDrives=True).execute()
    name = meta.get("name", f"drive_{file_id}")
    mime = meta.get("mimeType", "")

    buf = io.BytesIO()
    if mime == "application/vnd.google-apps.document":
        req = drive.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        if not name.lower().endswith(".docx"):
            name += ".docx"
        out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif mime == "application/vnd.google-apps.spreadsheet":
        req = drive.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        if not name.lower().endswith(".xlsx"):
            name += ".xlsx"
        out_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        req = drive.files().get_media(fileId=file_id, supportsAllDrives=True)
        out_mime = mime

    downloader = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()

    return buf.getvalue(), name, out_mime


def extract_universal_text(raw: bytes, filename: str) -> str:
    """Extracts structured plain text from PDF, DOCX/DOC, TXT/MD, XLSX/XLS, or CSV."""
    import csv, io
    low = (filename or "").lower().strip()

    if low.endswith(".docx"):
        d = docx.Document(io.BytesIO(raw))
        parts = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        for tbl in d.tables:
            for row in tbl.rows:
                row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_txt:
                    parts.append(row_txt)
        return "\n".join(parts)

    if low.endswith(".xlsx") or low.endswith(".xls"):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
            lines = []
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for row in ws.iter_rows(values_only=True):
                    vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                    if vals:
                        lines.append(" | ".join(vals))
            return "\n".join(lines)
        except Exception:
            import pandas as pd
            xl = pd.ExcelFile(io.BytesIO(raw))
            lines = []
            for s in xl.sheet_names:
                df = xl.parse(s).fillna("")
                for _, r in df.iterrows():
                    vals = [str(v).strip() for v in r.tolist() if str(v).strip()]
                    if vals:
                        lines.append(" | ".join(vals))
            return "\n".join(lines)

    if low.endswith(".csv"):
        txt = raw.decode("utf-8", errors="ignore")
        reader = csv.reader(io.StringIO(txt))
        lines = []
        for row in reader:
            vals = [c.strip() for c in row if c and c.strip()]
            if vals:
                lines.append(" | ".join(vals))
        return "\n".join(lines)

    if low.endswith(".txt") or low.endswith(".md"):
        return raw.decode("utf-8", errors="ignore")

    if low.endswith(".doc"):
        txt = raw.decode("utf-8", errors="ignore")
        if txt.count("\x00") > len(txt) * 0.2:
            txt = re.sub(r"[^\x20-\x7E\r\n\t]", " ", raw.decode("latin-1", errors="ignore"))
        return "\n".join(ln.strip() for ln in txt.splitlines() if len(ln.strip()) > 2)

    for mod_name in ("pypdf", "PyPDF2"):
        try:
            mod = __import__(mod_name)
            rdr = mod.PdfReader(io.BytesIO(raw))
            return "\n".join((pg.extract_text() or "") for pg in rdr.pages)
        except Exception:
            pass
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(raw)) as pdf:
            return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
    except Exception:
        raise RuntimeError(f"Unsupported or unreadable file format: {filename}")


def ensure_structure_docx_bytes(raw: bytes, filename: str) -> bytes:
    """Converts PDF, TXT, Excel, CSV, or legacy DOC structure files into a clean .docx for Layer 0."""
    if (filename or "").lower().strip().endswith(".docx"):
        return raw
    text = extract_universal_text(raw, filename)
    out_doc = docx.Document()
    for line in text.splitlines():
        for seg in line.split("|"):
            seg_c = seg.strip()
            if seg_c:
                out_doc.add_paragraph(seg_c)
    buf = io.BytesIO()
    out_doc.save(buf)
    return buf.getvalue()



# === BATCH SYLLABUS-VS-STRUCTURE MAPPING (STAGE 0 UPGRADE) ===
import io as _io
import difflib as _difflib
import pandas as _pd


def _clean_match_key(text: str) -> str:
    t = re.sub(r"\.(docx|doc|pdf|xlsx)$", "", str(text or ""), flags=re.I)
    t = re.sub(r"^\d+[\s_\-\.]*", "", t)  # strip leading numbering like '01 '
    t = re.sub(r"\b(structure|syllabus|units?|revised|final|copy|v\d+)\b", " ", t, flags=re.I)
    t = re.sub(r"[^a-z0-9]+", " ", t.lower()).strip()
    return t


def extract_all_courses_from_syllabus(syllabus_text: str) -> list[dict]:
    """Splits a multi-course Program Syllabus PDF into individual courses via 'Course Name:' or 'Subject:'."""
    pattern = re.compile(r"(?:^|\n)\s*(?:Course\s+Name|Subject)\s*:\s*([^\n]+)", re.I)
    matches = list(pattern.finditer(syllabus_text or ""))
    courses = []

    for idx, m in enumerate(matches):
        name = re.sub(r"\s+", " ", m.group(1)).strip(" :-")
        if len(name) < 3 or name.lower() in ("name", "course"):
            continue
        start = m.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(syllabus_text)
        body = syllabus_text[start:end].strip()

        # Trim trailing next-semester headings if attached
        body = re.split(r"\n\s*MBA\s+Semester\s+\d", body, flags=re.I)[0].strip()

        # Extract ordered Units / Modules / Chapters
        unit_pat = re.compile(
            r"(?:^|\n)\s*((?:Unit|Module|Chapter)\s+\d+[A-Z]?)\s*[:\-–]\s*([^\n]+)", re.I
        )
        units = []
        u_matches = list(unit_pat.finditer(body))
        for u_i, um in enumerate(u_matches):
            u_label = um.group(1).strip()
            u_title = re.sub(r"\s+", " ", um.group(2)).strip()
            u_start = um.end()
            u_end = u_matches[u_i + 1].start() if u_i + 1 < len(u_matches) else len(body)
            u_body = body[u_start:u_end].strip()
            topics = [
                re.sub(r"^[\-\•\*\d\.\)\s]+", "", ln).strip()
                for ln in u_body.splitlines()
                if len(ln.strip()) >= 5
                and not ln.strip().lower().startswith(("syllabus", "learning outcomes", "learning objectives", "text book"))
            ]
            units.append({
                "unit_label": u_label,
                "unit_title": u_title,
                "topics": topics[:20],
            })

        courses.append({
            "course_name": name,
            "match_key": _clean_match_key(name),
            "raw_body": body,
            "units": units,
            "unit_count": len(units),
        })

    return courses


def _extract_structure_units_text(docx_bytes: bytes, filename: str) -> tuple[str, list[dict]]:
    """Extracts unit/module headings and combined text from a subject structure .docx."""
    text = extract_universal_text(docx_bytes, filename)
    unit_pat = re.compile(
        r"(?:^|\n)\s*((?:Unit|Module|Chapter)\s+(?:\d+[A-Z]?|[IVX]+))\s*[:\-–]?\s*([^\n]*)",
        re.I,
    )
    found = []
    for m in unit_pat.finditer(text or ""):
        lbl = m.group(1).strip()
        title = re.sub(r"\s+", " ", m.group(2)).strip()
        found.append({"label": lbl, "title": title})
    return text, found


def verify_batch_structures(syllabus_text: str, structure_files: list[tuple[str, bytes]]) -> dict:
    """
    Compares 1 master program syllabus against N uploaded structure files.
    structure_files: list of (filename, raw_bytes).
    Returns {'summary_rows': [...], 'detail_rows': [...], 'courses_indexed': int}.
    """
    courses = extract_all_courses_from_syllabus(syllabus_text)
    summary_rows = []
    detail_rows = []
    seen_fkeys = set()

    for fname, raw in structure_files:
        f_key = _clean_match_key(re.sub(r"\s*\(\d+\)", "", fname))
        if f_key in seen_fkeys:
            continue
        seen_fkeys.add(f_key)
        struct_docx_bytes = ensure_structure_docx_bytes(raw, fname)
        struct_text, struct_units = _extract_structure_units_text(struct_docx_bytes, fname)
        struct_tokens = _tokenize(struct_text)

        # Match structure file to best course in syllabus PDF
        best_course = None
        best_ratio = 0.0
        for c in courses:
            r = _difflib.SequenceMatcher(None, f_key, c["match_key"]).ratio()
            # Boost exact substring match
            if c["match_key"] and (c["match_key"] in f_key or f_key in c["match_key"]):
                r = max(r, 0.90)
            if r > best_ratio:
                best_ratio = r
                best_course = c

        if not best_course or best_ratio < 0.52:
            summary_rows.append({
                "Structure File": fname,
                "Matched Syllabus Course": "NOT FOUND IN SYLLABUS",
                "Match Confidence": f"{best_ratio*100:.0f}%",
                "Syllabus Units": 0,
                "Structure Units Found": len(struct_units),
                "Topics Covered": "0 / 0",
                "Coverage %": 0.0,
                "Status": "Not in Program Syllabus (Mismatch)",
                "Remarks": "File does not match any Course Name in the uploaded syllabus PDF.",
            })
            continue

        covered_count = 0
        total_units = max(len(best_course["units"]), 1)
        for u in best_course["units"]:
            u_tokens = _tokenize(u["unit_title"] + " " + " ".join(u["topics"]))
            if not u_tokens:
                overlap = 0.0
            else:
                overlap = len(u_tokens & struct_tokens) / len(u_tokens)
            is_cov = overlap >= 0.30
            if is_cov:
                covered_count += 1
            detail_rows.append({
                "Structure File": fname,
                "Syllabus Course": best_course["course_name"],
                "Syllabus Unit": u["unit_label"],
                "Syllabus Topic": u["unit_title"],
                "Term Overlap %": round(overlap * 100, 1),
                "Status": "Covered" if is_cov else "Missing / Low Coverage",
            })

        cov_pct = round((covered_count / total_units) * 100, 1)
        if cov_pct >= 85.0:
            status = "Fully Mapped"
        elif cov_pct >= 50.0:
            status = "Partly Mapped"
        else:
            status = "Major Gap"

        summary_rows.append({
            "Structure File": fname,
            "Matched Syllabus Course": best_course["course_name"],
            "Match Confidence": f"{best_ratio*100:.0f}%",
            "Syllabus Units": len(best_course["units"]),
            "Structure Units Found": len(struct_units),
            "Topics Covered": f"{covered_count} / {len(best_course['units'])}",
            "Coverage %": cov_pct,
            "Status": status,
            "Remarks": "" if status == "Fully Mapped" else "Review missing units in Detailed_Topic_Map tab.",
        })

    return {
        "courses_indexed": len(courses),
        "summary_rows": summary_rows,
        "detail_rows": detail_rows,
    }


def build_batch_mapping_excel(batch_result: dict) -> bytes:
    """Exports a Tracker-ready .xlsx workbook with Subject_Summary and Detailed_Topic_Map tabs."""
    buf = _io.BytesIO()
    df_sum = _pd.DataFrame(batch_result.get("summary_rows", []))
    df_det = _pd.DataFrame(batch_result.get("detail_rows", []))
    with _pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_sum.to_excel(writer, sheet_name="Subject_Summary", index=False)
        df_det.to_excel(writer, sheet_name="Detailed_Topic_Map", index=False)
    buf.seek(0)
    return buf.getvalue()


def build_batch_mapping_docx(batch_res: dict, program_title: str = "Batch Syllabus & Structure Mapping Report") -> bytes:
    """Generate a formatted, executive-ready DOCX report matching the DY Patil MBA mapping report layout."""
    import io
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.table import WD_TABLE_ALIGNMENT

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    # Header Title
    h = doc.add_heading(program_title, level=0)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    summary_rows = batch_res.get("summary_rows", [])
    detail_rows = batch_res.get("detail_rows", [])
    courses_indexed = batch_res.get("courses_indexed", 0)

    n_total = len(summary_rows)
    n_full = sum(1 for r in summary_rows if "Fully" in str(r.get("Status", "")))
    p_exec = doc.add_paragraph()
    r_b = p_exec.add_run("Executive Summary: ")
    r_b.bold = True
    p_exec.add_run(
        f"Indexed {courses_indexed} course(s) from the Master Syllabus PDF. "
        f"Evaluated {n_total} structure file(s); {n_full} achieved full mapping."
    )

    # 1. Overview Table
    doc.add_heading("1. Subject-Wise Mapping Overview", level=1)
    cols = ["Subject / Matched Course", "Source Structure Document", "Status", "Mapping %"]
    tbl = doc.add_table(rows=1, cols=len(cols))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, c in enumerate(cols):
        cell = tbl.rows[0].cells[i]
        cell.text = c
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9.5)

    for row in summary_rows:
        rc = tbl.add_row().cells
        rc[0].text = str(row.get("Matched Syllabus Course", ""))
        rc[1].text = str(row.get("Structure File", ""))
        rc[2].text = str(row.get("Status", ""))
        rc[3].text = f"{row.get('Coverage %', 0)}%"
        for cell in rc:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)

    # 2. Detailed Subject-by-Subject Mapping
    doc.add_heading("2. Detailed Subject-by-Subject Mapping", level=1)
    from collections import defaultdict
    grouped = defaultdict(list)
    for d in detail_rows:
        grouped[d.get("Structure File", "Unknown")].append(d)

    for idx, row in enumerate(summary_rows, start=1):
        sf = row.get("Structure File", "")
        course = row.get("Matched Syllabus Course", "")
        cov = row.get("Coverage %", 0)
        doc.add_heading(f"2.{idx} {course} — {cov}% Mapped", level=2)
        p_sub = doc.add_paragraph()
        p_sub.add_run(f"Source File: {sf} | Status: {row.get('Status', '')}").italic = True

        sub_rows = grouped.get(sf, [])
        if not sub_rows:
            doc.add_paragraph("No detailed unit-level mapping rows available (file not found in syllabus).")
            continue

        dt = doc.add_table(rows=1, cols=3)
        dt.style = "Table Grid"
        dt.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, htxt in enumerate(["Syllabus Unit / Topic", "Matched?", "Alignment Remarks"]):
            cell = dt.rows[0].cells[i]
            cell.text = htxt
            for p in cell.paragraphs:
                for r in p.runs:
                    r.bold = True
                    r.font.size = Pt(9)
        for sr in sub_rows:
            rc = dt.add_row().cells
            _u = str(sr.get("Syllabus Unit", "")).strip()
            _t = str(sr.get("Syllabus Topic", "")).strip()
            rc[0].text = f"{_u}: {_t}" if (_u and _t) else (_t or _u)
            rc[1].text = str(sr.get("Status", sr.get("Matched", "")))
            _ov = sr.get("Term Overlap %", "")
            rc[2].text = f"Term Overlap: {_ov}%" if _ov != "" else str(sr.get("Remarks", sr.get("Notes", "")))
            for cell in rc:
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(8.5)

    # 3. Pending / Mismatched & Next Steps
    doc.add_heading("3. Pending / Mismatched Subjects", level=1)
    gaps = [r for r in summary_rows if "Fully" not in str(r.get("Status", ""))]
    if not gaps:
        doc.add_paragraph("None. All uploaded structure documents are fully mapped against the master syllabus PDF.")
    else:
        for g in gaps:
            doc.add_paragraph(
                f"{g.get('Structure File', '')} — {g.get('Status', '')} ({g.get('Coverage %', 0)}%)",
                style="List Bullet",
            )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_batch_mapping_pdf(batch_res: dict, program_title: str = "Batch Syllabus & Structure Mapping Report") -> bytes:
    """Generate a non-editable, formatted executive PDF report using ReportLab."""
    import io
    from collections import defaultdict
    from reportlab.lib.pagesizes import letter
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=letter,
        topMargin=0.55 * inch,
        bottomMargin=0.55 * inch,
        leftMargin=0.55 * inch,
        rightMargin=0.55 * inch,
    )
    styles = getSampleStyleSheet()
    navy = colors.HexColor("#1B365D")
    light_bg = colors.HexColor("#F2F5F9")
    border_col = colors.HexColor("#CBD5E1")

    title_style = ParagraphStyle("TitleNavy", parent=styles["Heading1"], textColor=navy, fontSize=16, spaceAfter=6)
    h1_style = ParagraphStyle("H1Navy", parent=styles["Heading2"], textColor=navy, fontSize=12, spaceBefore=12, spaceAfter=4)
    h2_style = ParagraphStyle("H2Navy", parent=styles["Heading3"], textColor=navy, fontSize=10, spaceBefore=8, spaceAfter=3)
    cell_style = ParagraphStyle("Cell", parent=styles["Normal"], fontSize=7.5, leading=9.5)
    cell_bold = ParagraphStyle("CellBold", parent=cell_style, fontName="Helvetica-Bold", textColor=colors.white)

    elements = []
    elements.append(Paragraph(program_title, title_style))

    summary_rows = batch_res.get("summary_rows", [])
    detail_rows = batch_res.get("detail_rows", [])
    courses_indexed = batch_res.get("courses_indexed", 0)
    n_total = len(summary_rows)
    n_full = sum(1 for r in summary_rows if "Fully" in str(r.get("Status", "")))

    elements.append(Paragraph(
        f"<b>Executive Summary:</b> Indexed {courses_indexed} course(s) from the Master Syllabus PDF. "
        f"Evaluated {n_total} structure file(s); {n_full} achieved full mapping.",
        styles["Normal"]
    ))
    elements.append(Spacer(1, 8))

    # 1. Overview Table
    elements.append(Paragraph("1. Subject-Wise Mapping Overview", h1_style))
    ov_data = [[
        Paragraph("Subject / Matched Course", cell_bold),
        Paragraph("Source Structure Document", cell_bold),
        Paragraph("Status", cell_bold),
        Paragraph("Mapping %", cell_bold),
    ]]
    for row in summary_rows:
        ov_data.append([
            Paragraph(str(row.get("Matched Syllabus Course", "")), cell_style),
            Paragraph(str(row.get("Structure File", "")), cell_style),
            Paragraph(str(row.get("Status", "")), cell_style),
            Paragraph(f"{row.get('Coverage %', 0)}%", cell_style),
        ])

    ov_tbl = Table(ov_data, colWidths=[2.1 * inch, 3.0 * inch, 1.3 * inch, 0.9 * inch], repeatRows=1)
    ov_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), navy),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, light_bg]),
        ("GRID", (0, 0), (-1, -1), 0.4, border_col),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elements.append(ov_tbl)

    # 2. Detailed Subject-by-Subject Mapping
    elements.append(Paragraph("2. Detailed Subject-by-Subject Mapping", h1_style))
    grouped = defaultdict(list)
    for d in detail_rows:
        grouped[d.get("Structure File", "Unknown")].append(d)

    for idx, row in enumerate(summary_rows, start=1):
        sf = row.get("Structure File", "")
        course = row.get("Matched Syllabus Course", "")
        cov = row.get("Coverage %", 0)
        elements.append(Paragraph(f"2.{idx} {course} — {cov}% Mapped", h2_style))
        elements.append(Paragraph(f"<i>Source File: {sf} | Status: {row.get('Status', '')}</i>", cell_style))
        elements.append(Spacer(1, 3))

        sub_rows = grouped.get(sf, [])
        if not sub_rows:
            elements.append(Paragraph("No detailed unit-level mapping rows available.", cell_style))
            continue

        dt_data = [[
            Paragraph("Syllabus Unit / Topic", cell_bold),
            Paragraph("Status", cell_bold),
            Paragraph("Alignment Remarks", cell_bold),
        ]]
        for sr in sub_rows:
            _u = str(sr.get("Syllabus Unit", "")).strip()
            _t = str(sr.get("Syllabus Topic", "")).strip()
            topic_txt = f"{_u}: {_t}" if (_u and _t) else (_t or _u)
            _ov = sr.get("Term Overlap %", "")
            rem_txt = f"Term Overlap: {_ov}%" if _ov != "" else str(sr.get("Remarks", ""))
            dt_data.append([
                Paragraph(topic_txt, cell_style),
                Paragraph(str(sr.get("Status", "")), cell_style),
                Paragraph(rem_txt, cell_style),
            ])

        dt_tbl = Table(dt_data, colWidths=[4.3 * inch, 1.0 * inch, 2.0 * inch], repeatRows=1)
        dt_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), navy),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, light_bg]),
            ("GRID", (0, 0), (-1, -1), 0.4, border_col),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        elements.append(dt_tbl)
        elements.append(Spacer(1, 6))

    # 3. Pending / Mismatched Subjects
    elements.append(Paragraph("3. Pending / Mismatched Subjects", h1_style))
    gaps = [r for r in summary_rows if "Fully" not in str(r.get("Status", ""))]
    if not gaps:
        elements.append(Paragraph("None. All uploaded structure documents are fully mapped against the master syllabus PDF.", cell_style))
    else:
        for g in gaps:
            elements.append(Paragraph(f"• {g.get('Structure File', '')} — {g.get('Status', '')} ({g.get('Coverage %', 0)}%)", cell_style))

    doc.build(elements)
    return buf.getvalue()
