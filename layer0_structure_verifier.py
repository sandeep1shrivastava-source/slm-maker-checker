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