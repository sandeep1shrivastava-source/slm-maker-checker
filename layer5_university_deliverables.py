import io
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple


def _clean_xml_str(val: str) -> str:
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]", "", str(val or "")).strip()


def _extract_module_label(topic: str, filename: str = "") -> str:
    for src in (topic, filename):
        m = re.search(r"(?:module|unit|chapter|ch)\s*[-_:]?\s*(\d+)", str(src or ""), re.I)
        if m:
            return f"MODULE  {m.group(1)}"
    return "MODULE  1"


def inspect_template_signature(template_bytes: bytes, filename: str, target_col: str = "") -> Dict[str, Any]:
    """Detect template type (PPTX vs DOCX SLM vs DOCX table-box vs DOCX narrative) and target deliverable tag."""
    low_name = (filename or "").lower()
    low_col = (target_col or "").lower()
    hint = f"{low_name} {low_col}"

    if "ppt" in hint or "slide" in hint or low_name.endswith(".pptx"):
        tag = "PPT"
    elif "misconception" in hint or re.search(r"\bmis\b", hint) or "_mis" in hint:
        tag = "Misconceptions"
    elif "faq" in hint:
        tag = "FAQ"
    else:
        tag = "SLM"

    import zipfile as _zf
    _is_pptx_bytes = False
    try:
        with _zf.ZipFile(io.BytesIO(template_bytes)) as _z:
            _is_pptx_bytes = any(n.startswith("ppt/") for n in _z.namelist())
    except Exception:
        pass
    if low_name.endswith(".pptx") or _is_pptx_bytes or tag == "PPT":
        return {"kind": "PPTX", "tag": "PPT"}

    import docx
    doc = docx.Document(io.BytesIO(template_bytes))
    has_pair_table = False
    for tbl in doc.tables:
        if len(tbl.rows) >= 2 and len(tbl.columns) >= 2:
            has_pair_table = True
            break
    if has_pair_table and tag in ("FAQ", "Misconceptions"):
        return {"kind": "DOCX_PAIR_TABLE", "tag": tag}
    return {"kind": "DOCX_NARRATIVE", "tag": tag}


def _extract_module_subtopics(manuscript_text: str, module_lbl: str, topic_title: str) -> List[str]:
    """Extract subtopics belonging specifically to the target module/unit from a syllabus or manuscript."""
    lines = [ln.strip(" •\t-–—*,;") for ln in (manuscript_text or "").splitlines() if ln.strip()]
    mod_num_m = re.search(r"(\d+)", module_lbl or topic_title or "")
    target_mod = mod_num_m.group(1) if mod_num_m else ""
    in_target = False if target_mod else True
    collected: List[str] = []
    for ln in lines:
        if ln.lower().startswith("subject:"):
            continue
        m_hdr = re.match(r"^(?:module|unit|chapter)\s*(\d+)\s*[:\-–]?", ln, flags=re.IGNORECASE)
        if m_hdr:
            if target_mod:
                if m_hdr.group(1) == target_mod:
                    in_target = True
                    rest = re.sub(r"^(?:module|unit|chapter)\s*\d+\s*[:\-–]?\s*", "", ln, flags=re.IGNORECASE).strip()
                    if rest and rest.lower() not in (topic_title or "").lower():
                        collected.append(rest)
                    continue
                elif in_target:
                    break
            else:
                in_target = True
                continue
        if in_target and 3 <= len(ln) <= 120:
            collected.append(ln)
    if not collected:
        collected = [
            f"Foundational Concepts of {topic_title}",
            f"Core Frameworks and Operational Models in {topic_title}",
            f"Strategic Integration and Synchronization in {topic_title}",
            f"Performance Measurement and Risk Management in {topic_title}",
            f"Industry Applications and Best Practices in {topic_title}",
        ]
    return collected[:8]


def generate_deliverable_content(
    manuscript_text: str,
    topic_title: str,
    subject_name: str,
    module_lbl: str,
    sig: Dict[str, Any],
    ai_provider: str = "Deterministic Offline Scaffolding",
    api_keys: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """Generate structured, subtopic-specific content for SLM, FAQ, Misconceptions, or PPT deliverables."""
    from layer5_cloud import call_layer5_llm

    tag = sig.get("tag", "SLM")
    _raw_s = re.sub(r"\.(pptx|docx|pdf)$", "", subject_name or "", flags=re.I).strip()
    _raw_s = re.sub(r"\b(?:Unit|Module|Chapter)\s*\d+\s*(?:PPT|SLM|FAQ).*$", "", _raw_s, flags=re.I).strip(" -–:")
    _abbr_map = {"p&om": "Production and Operations Management", "pom": "Principles of Marketing", "scm": "Supply Chain Management", "mis": "Management Information Systems", "fm": "Financial Management"}
    subject_name = _abbr_map.get(_raw_s.lower(), _raw_s or subject_name)
    _noise_titles = {"thank you", "summary", "introduction", "overview", "objectives", "conclusion", "references", "recap"}
    _clean_topic_bare = re.sub(r"^(?:Unit|Module|Chapter)\s*[0-9A-Za-z]+\s*[:\-–]\s*", "", topic_title or "", flags=re.I).strip().lower()
    pptx_slide_blocks = []
    seen_st = set()
    if "[--- SLIDE " in (manuscript_text or ""):
        raw_blocks = re.split(r"\[---\s*SLIDE\s*\d+\s*---\]", manuscript_text)
        for sl_pos, blk in enumerate(raw_blocks[1:], start=1):
            b_lines = [
                ln.strip() for ln in blk.splitlines()
                if ln.strip() and not ln.strip().lower().startswith(("course:", "subject:", "program:"))
            ]
            if not b_lines:
                continue
            # Strip running header/footer equal to Unit number or bare topic title ("Product Design", "Unit 4")
            while b_lines and (
                b_lines[0].lower() in (_clean_topic_bare, (topic_title or "").lower())
                or re.match(r"^(?:unit|module)\s*[0-9a-z]+$", b_lines[0].lower())
            ):
                b_lines.pop(0)
            while b_lines and (
                b_lines[-1].lower() in (_clean_topic_bare, (topic_title or "").lower())
                or re.match(r"^(?:unit|module)\s*[0-9a-z]+$", b_lines[-1].lower())
            ):
                b_lines.pop()
            if not b_lines:
                continue
            # Skip Slide 2 Agenda-only list (all short lines, no sentences > 65 chars) if real content slides follow
            if sl_pos == 2 and len(b_lines) >= 4 and max(len(x) for x in b_lines) < 65:
                continue
            s_title = re.sub(r"^(?:Continued\.+|Continued…)\s*", "", b_lines[0], flags=re.I).strip().rstrip(":").strip()
            if not s_title:
                continue
            low_st = s_title.lower()
            if low_st in _noise_titles or low_st in seen_st:
                continue
            seen_st.add(low_st)

            # Split dense lecture paragraphs into crisp, scannable slide bullets
            s_bullets = []
            for ln in b_lines[1:]:
                cln = re.sub(r"^(?:Continued\.+|Continued…)\s*", "", ln, flags=re.I).strip()
                if not cln or cln.lower() in (low_st, _clean_topic_bare, "introduction:", "introduction"):
                    continue
                sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", cln) if len(s.strip()) > 18]
                for s_item in (sents or [cln]):
                    if len(s_item) > 155:
                        s_item = s_item[:152].rsplit(" ", 1)[0] + "..."
                    if s_item not in s_bullets:
                        s_bullets.append(s_item)
                    if len(s_bullets) >= 4:
                        break
                if len(s_bullets) >= 4:
                    break
            if s_bullets:
                pptx_slide_blocks.append({"title": s_title, "bullets": s_bullets[:4]})

    subtopics = [b["title"] for b in pptx_slide_blocks][:10] or _extract_module_subtopics(manuscript_text, module_lbl, topic_title)
    _dedup_subs = []
    _seen_sub = {_clean_topic_bare, (topic_title or "").strip().lower()}
    for s in subtopics:
        s_cln = s.rstrip(":").strip()
        if not s_cln or s_cln.lower() in _noise_titles or s_cln.lower() in _seen_sub:
            continue
        _seen_sub.add(s_cln.lower())
        _dedup_subs.append(s_cln)
    subtopics = _dedup_subs
    sub_list_str = "; ".join(subtopics)
    snippet = re.sub(r"\s+", " ", (manuscript_text or "")).strip()[:6500]
    # Extract real topic-aligned sentences from manuscript_text so Deterministic mode uses actual lecture content
    _clean_ms_lines = [
        re.sub(r"^(?:Continued\.+|Continued…|\[---\s*SLIDE\s*\d+\s*---\])\s*", "", ln, flags=re.I).strip()
        for ln in (manuscript_text or "").splitlines()
    ]
    _clean_ms_lines = [
        ln for ln in _clean_ms_lines
        if len(ln) > 25 and not ln.lower().startswith(("course:", "subject:", "program:"))
    ]

    _sub_set_lower = {s.lower().rstrip(":").strip() for s in subtopics}
    _used_bullets_global = set()

    def _norm_h(txt: str) -> str:
        t = re.sub(r"^[\s•\-\*\d\.\)]+", "", (txt or "").lower())
        t = re.sub(r"is(ation|ing|ed|e)\b", r"iz\1", t)
        return re.sub(r"[^a-z0-9]+", " ", t).strip()

    _sub_norm_set = {_norm_h(s) for s in subtopics if _norm_h(s)}

    def _bullets_for_subtopic(st_label: str) -> List[str]:
        st_norm = _norm_h(st_label)
        st_tokens = [
            w for w in st_norm.split()
            if len(w) >= 4 and w not in ("and", "the", "for", "with", "into", "from", "unit", "module", "overview", "introduction")
        ]
        matched = []
        for idx_l, ln in enumerate(_clean_ms_lines):
            ln_norm = _norm_h(ln)
            if not ln_norm:
                continue
            # Match true section heading (exact or high token overlap on a heading-length line), skipping Slide 2 Agenda
            is_exact = (st_norm == ln_norm) or (len(st_norm) >= 10 and st_norm in ln_norm and len(ln_norm) <= len(st_norm) + 25)
            tok_hits = sum(1 for tk in st_tokens if tk in ln_norm.split()) if st_tokens else 0
            is_tok_match = bool(st_tokens) and len(ln_norm) <= 95 and tok_hits >= max(2, len(st_tokens) - 1) and (tok_hits / len(st_tokens)) >= 0.65
            if not (is_exact or is_tok_match):
                continue

            lookahead = _clean_ms_lines[idx_l + 1 : idx_l + 14]
            # Skip Slide 2 Agenda where following lines are just the other subtopic titles
            prose_cands = [
                c for c in lookahead
                if _norm_h(c) not in _sub_norm_set and (len(c) >= 65 or c.endswith((".", "!", "?")))
            ]
            if not prose_cands:
                continue

            for cand in lookahead:
                cand_norm = _norm_h(cand)
                if not cand_norm or cand_norm in _sub_norm_set or cand_norm == _norm_h(_clean_topic_bare):
                    if matched:
                        break
                    continue
                if cand_norm in ("introduction", "summary", "thank you"):
                    if matched:
                        break
                    continue
                # Stop when reaching the next major subtopic section heading
                if any(
                    sub_n != st_norm and len(sub_n) >= 10 and (cand_norm == sub_n or cand_norm.startswith(sub_n + " "))
                    for sub_n in _sub_norm_set
                ):
                    break
                if len(cand) < 50 and not cand.endswith((".", "!", "?")):
                    continue
                sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", cand) if len(s.strip()) > 35]
                for s_item in sents:
                    s_n = _norm_h(s_item)
                    if s_n in _sub_norm_set or s_n in _used_bullets_global:
                        continue
                    if len(s_item) > 220:
                        s_item = s_item[:217].rsplit(" ", 1)[0] + "."
                    if s_item not in matched:
                        matched.append(s_item)
                        _used_bullets_global.add(s_n)
                    if len(matched) >= 4:
                        break
                if len(matched) >= 4:
                    break
            if len(matched) >= 2:
                break

        if len(matched) >= 2:
            return matched[:4]
        return [
            f"Core principles and operational scope of {st_label} in {subject_name}.",
            f"Key frameworks, trade-offs, and implementation strategies for {st_label}.",
            f"Practical industry application and measurable impact within {topic_title}.",
        ]

    fallback_slides = pptx_slide_blocks if len(pptx_slide_blocks) >= 2 else [
        {"title": f"{module_lbl}: {re.sub(r'^(?:Unit|Module)\s*\d+\s*[:\-–]\s*', '', topic_title, flags=re.I)}", "bullets": [f"Subject: {subject_name}", f"Core Focus: {subtopics[0] if subtopics else topic_title}", "Intended Learning Outcomes & Practical Applications"]},
        *[
            {
                "title": st_name,
                "bullets": _bullets_for_subtopic(st_name),
            }
            for st_name in subtopics
        ],
    ]

    _real_sum_bullets = []
    for _si, _sln in enumerate(_clean_ms_lines):
        _sln_c = re.sub(r"^[\s•\-\*]+", "", _sln).strip()
        if re.match(r"^summary\b[:\s]*$", _sln_c, re.I) or _sln_c.lower().startswith("summary:"):
            _after_s = [_sln_c.split(":", 1)[1].strip()] if ":" in _sln_c and len(_sln_c.split(":", 1)[1].strip()) > 30 else []
            _after_s.extend(_clean_ms_lines[_si + 1 : _si + 12])
            for _sc in _after_s:
                _sc_c = re.sub(r"^[\s•\-\*]+", "", _sc).strip()
                if _sc_c.lower() in ("thank you", "references"):
                    break
                for _ss in re.split(r"(?<=[.!?])\s+", _sc_c):
                    _ss = _ss.strip()
                    if len(_ss) > 35 and _ss not in _real_sum_bullets:
                        _real_sum_bullets.append(_ss[:220])
                    if len(_real_sum_bullets) >= 5:
                        break
                if len(_real_sum_bullets) >= 5:
                    break
            if len(_real_sum_bullets) >= 2:
                break
    _final_sum_b = _real_sum_bullets if len(_real_sum_bullets) >= 2 else [
        s["bullets"][0] for s in fallback_slides[1:] if s.get("bullets")
    ][:5]

    if tag == "SLM":
        fallback = {
            "pairs": [
                (
                    f"{i}. {st_name}",
                    f"Overview & Conceptual Framework: {st_name} is a foundational pillar of {topic_title} in {subject_name}. "
                    f"In modern organizational practice, {st_name.lower()} aligns strategic planning with day-to-day operational execution, "
                    f"ensuring resource efficiency, end-to-end visibility, and customer value delivery.\n"
                    f"Key Operational Mechanisms: (1) Establishing standardized process definitions and governance metrics for {st_name.lower()}; "
                    f"(2) Integrating cross-functional data flows to eliminate bottlenecks; and (3) Evaluating trade-offs between cost, speed, and service reliability.\n"
                    f"Practical Illustration: Leading enterprises apply {st_name.lower()} principles to synchronize upstream supplier capabilities with downstream demand signals, "
                    f"reducing cycle variability and improving working capital performance.",
                )
                for i, st_name in enumerate(subtopics, start=1)
            ],
            "slides": fallback_slides,
            "summary_bullets": _final_sum_b or fallback_slides[-1].get("bullets", []),
        }
    elif tag == "Misconceptions":
        fallback = {
            "pairs": [
                (
                    f"Students often assume that '{st_name}' operates in isolation from broader {subject_name} strategy and has minimal impact on cross-functional performance.",
                    f"Clarification: Within {topic_title}, {st_name} directly shapes end-to-end coordination, cost efficiency, and customer value. "
                    f"Effective management requires integrating {st_name.lower()} with upstream and downstream processes rather than treating it as a standalone clerical task.",
                )
                for st_name in subtopics
            ],
            "slides": fallback_slides,
            "summary_bullets": _final_sum_b or fallback_slides[-1].get("bullets", []),
        }
    else:
        fallback = {
            "pairs": [
                (
                    f"What is the role of {st_name} in {topic_title}, and how does it create value in {subject_name}?",
                    f"{st_name} is a core component of {topic_title} that enables organizations to align operational capabilities with strategic customer objectives. "
                    f"By structuring workflows around {st_name.lower()}, managers improve responsiveness, reduce operational friction, and achieve measurable performance gains across the value chain.",
                )
                for st_name in subtopics
            ],
            "slides": fallback_slides,
            "summary_bullets": _final_sum_b or fallback_slides[-1].get("bullets", []),
        }

    if ai_provider and not ai_provider.startswith("Deterministic") and api_keys:
        if tag == "SLM":
            prompt = (
                f"You are an Academic SLM Author writing a comprehensive university Self-Learning Material chapter for {subject_name} — {module_lbl}: {topic_title}.\n"
                f"Cover ALL of these module subtopics in depth: {sub_list_str}.\n"
                "For each subtopic, write a rich, well-structured academic section (150-220 words each) containing: (a) Clear theoretical explanation, "
                "(b) Analytical framework/mechanisms, and (c) A concrete real-world industry example. Do NOT simply repeat the syllabus bullet list.\n"
                f"Reference Context:\n{snippet}\n"
                'Return strictly JSON: {"pairs": [["1. Subtopic Heading", "Full academic prose..."]]}'
            )
        elif tag == "PPT":
            prompt = (
                f"You are an Instructional Designer building a 7-slide university lecture deck for {subject_name} ({module_lbl}: {topic_title}).\n"
                f"Cover these specific module subtopics: {sub_list_str}.\n"
                "Each slide must have a crisp title and 3-4 concise, high-impact academic bullet points (max 18 words per bullet). Do NOT paste raw syllabus text.\n"
                f"Reference Context:\n{snippet}\n"
                'Return strictly JSON: {"slides": [{"title": "...", "bullets": ["...", "..."]}], "summary_bullets": ["...", "..."]}'
            )
        elif tag == "Misconceptions":
            prompt = (
                f"You are a University Subject Matter Expert creating 5 Concept Misconceptions & Academic Clarifications for {subject_name} ({module_lbl}: {topic_title}).\n"
                f"Base them specifically on these module subtopics: {sub_list_str}.\n"
                "Each pair must state a realistic student misconception and a clear, authoritative academic clarification (60-90 words) with an example.\n"
                f"Reference Context:\n{snippet}\n"
                'Return strictly JSON: {"pairs": [["Misconception statement...", "Clarification: ..."]]}'
            )
        else:
            prompt = (
                f"You are a University Subject Matter Expert creating 5 Student FAQs for {subject_name} ({module_lbl}: {topic_title}).\n"
                f"Base the 5 questions and answers specifically on these module subtopics: {sub_list_str}.\n"
                "Each answer must be 60-90 words of clear, self-contained academic explanation (never repeat the raw syllabus list).\n"
                f"Reference Context:\n{snippet}\n"
                'Return strictly JSON: {"pairs": [["Question...", "Detailed academic answer..."]]}'
            )
        res = call_layer5_llm(prompt, ai_provider, api_keys, fallback)
        if isinstance(res, dict):
            raw_pairs = res.get("pairs")
            if isinstance(raw_pairs, list) and len(raw_pairs) >= 2:
                clean_pairs = []
                for item in raw_pairs:
                    if isinstance(item, (list, tuple)) and len(item) >= 2:
                        clean_pairs.append((str(item[0]).strip(), str(item[1]).strip()))
                    elif isinstance(item, dict):
                        q = item.get("question") or item.get("misconception") or item.get("heading") or item.get("q") or ""
                        a = item.get("answer") or item.get("clarification") or item.get("explanation") or item.get("content") or item.get("a") or ""
                        if q and a:
                            clean_pairs.append((str(q).strip(), str(a).strip()))
                if clean_pairs:
                    fallback["pairs"] = clean_pairs
            raw_slides = res.get("slides")
            if isinstance(raw_slides, list) and len(raw_slides) >= 2:
                fallback["slides"] = raw_slides
            raw_sum = res.get("summary_bullets")
            if isinstance(raw_sum, list) and raw_sum:
                fallback["summary_bullets"] = [str(x).strip() for x in raw_sum if str(x).strip()]
    return fallback


def populate_docx_box_template(
    template_bytes: bytes,
    module_lbl: str,
    pairs: List[Tuple[str, str]],
) -> bytes:
    """Clones any 2-column paired university .docx table template while preserving exact borders, shading & fonts."""
    import docx

    doc = docx.Document(io.BytesIO(template_bytes))
    if not doc.tables:
        tbl = doc.add_table(rows=1 + len(pairs) * 2, cols=2)
        tbl.rows[0].cells[0].merge(tbl.rows[0].cells[1])
        tbl.rows[0].cells[0].text = _clean_xml_str(module_lbl)
        for idx, _pr in enumerate(pairs):
            q_txt, a_txt = _pr[0], _pr[1]
            tbl.rows[1 + idx * 2].cells[0].text = f"Item {idx + 1}"
            tbl.rows[1 + idx * 2].cells[1].text = _clean_xml_str(q_txt)
            tbl.rows[2 + idx * 2].cells[0].text = "Explanation"
            tbl.rows[2 + idx * 2].cells[1].text = _clean_xml_str(a_txt)
    else:
        tbl = doc.tables[0]
        if len(tbl.rows) > 0:
            c0 = tbl.rows[0].cells[0]
            if c0.paragraphs and c0.paragraphs[0].runs:
                c0.paragraphs[0].runs[0].text = _clean_xml_str(module_lbl)
                for r_extra in c0.paragraphs[0].runs[1:]:
                    r_extra.text = ""
            else:
                c0.text = _clean_xml_str(module_lbl)

        for idx, _pr in enumerate(pairs):
            q_txt, a_txt = _pr[0], _pr[1]
            q_row_idx = 1 + idx * 2
            a_row_idx = 2 + idx * 2
            if a_row_idx >= len(tbl.rows):
                break
            for r_i, val_txt in ((q_row_idx, q_txt), (a_row_idx, a_txt)):
                cell = tbl.rows[r_i].cells[-1]
                clean_v = _clean_xml_str(val_txt)
                if cell.paragraphs and cell.paragraphs[0].runs:
                    cell.paragraphs[0].runs[0].text = clean_v
                    for r_extra in cell.paragraphs[0].runs[1:]:
                        r_extra.text = ""
                    for p_extra in cell.paragraphs[1:]:
                        p_extra.text = ""
                else:
                    cell.text = clean_v

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def populate_docx_narrative_template(
    template_bytes: bytes,
    program: str,
    subject: str,
    module_lbl: str,
    title: str,
    pairs: List[Tuple[str, str]],
) -> bytes:
    """Populates non-table university .docx templates via {{PLACEHOLDERS}} or structured sections."""
    import docx

    doc = docx.Document(io.BytesIO(template_bytes))
    replacements = {
        "{{PROGRAM}}": _clean_xml_str(program),
        "{{SUBJECT}}": _clean_xml_str(subject),
        "{{MODULE}}": _clean_xml_str(module_lbl),
        "{{TITLE}}": _clean_xml_str(title),
    }
    replaced_any = False
    for p in doc.paragraphs:
        for k, v in replacements.items():
            if k in p.text:
                p.text = p.text.replace(k, v)
                replaced_any = True

    if not replaced_any:
        doc.add_heading(f"{_clean_xml_str(module_lbl)}: {_clean_xml_str(title)}", level=1)
        for _pr in pairs:
            p_head, p_body = _pr[0], _pr[1]
            doc.add_heading(_clean_xml_str(p_head), level=2)
            doc.add_paragraph(_clean_xml_str(p_body))

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def populate_pptx_template(
    template_bytes: bytes,
    program: str,
    subject: str,
    module_lbl: str,
    title: str,
    slides_data: List[Dict[str, Any]],
    summary_bullets: List[str],
) -> bytes:
    """Populates any university .pptx master template while preserving logos, layouts, and footer shapes."""
    from pptx import Presentation

    prs = Presentation(io.BytesIO(template_bytes))
    total_existing = len(prs.slides)

    if total_existing >= 1:
        s0 = prs.slides[0]
        for shp in s0.shapes:
            if not shp.has_text_frame:
                continue
            txt = shp.text_frame.text or ""
            if "Course:" in txt or "Subject:" in txt or "Module" in txt:
                _clean_s = _clean_xml_str(re.sub(r'\.(pptx|docx|pdf)$', '', subject or title, flags=re.I))
                _clean_s = re.sub(r'\bUnit\s*\d+\s*PPT.*$', '', _clean_s, flags=re.I).strip(" -–:") or _clean_s
                _clean_s = {"p&om": "Production and Operations Management", "pom": "Principles of Marketing", "scm": "Supply Chain Management"}.get(_clean_s.lower(), _clean_s)
                _clean_t = re.sub(r'^(?:Module|Unit|Chapter)\s*\d+\s*[:\-–]\s*', '', _clean_xml_str(title), flags=re.I).strip() or _clean_xml_str(title)
                new_txt = (
                    f"Course: {_clean_xml_str(program or 'MBA / BBA')}\n"
                    f"Subject: {_clean_s}\n"
                    f"{_clean_xml_str(module_lbl)}: {_clean_t}"
                )
                if shp.text_frame.paragraphs and shp.text_frame.paragraphs[0].runs:
                    shp.text_frame.paragraphs[0].runs[0].text = new_txt
                    for r_ex in shp.text_frame.paragraphs[0].runs[1:]:
                        r_ex.text = ""
                    for p_ex in shp.text_frame.paragraphs[1:]:
                        p_ex.text = ""
                else:
                    shp.text_frame.text = new_txt

    summary_indices = []
    thank_idx = None
    for i, sl in enumerate(prs.slides):
        joined = " ".join(sh.text_frame.text.strip() for sh in sl.shapes if sh.has_text_frame)
        if re.search(r"\bThank\s*You\b", joined, re.I):
            thank_idx = i
        elif re.search(r"\b(?:Summary|Key\s*Takeaways)\b", joined, re.I) and i > 0:
            summary_indices.append(i)
    summary_idx = summary_indices[0] if summary_indices else None

    content_indices = [i for i in range(1, total_existing) if i not in summary_indices and i != thank_idx]

    unused_slide_indices = []
    for c_pos, slide_idx in enumerate(content_indices):
        sl = prs.slides[slide_idx]
        item = slides_data[c_pos] if c_pos < len(slides_data) else None
        if item is None:
            unused_slide_indices.append(slide_idx)
            continue
        all_tf_shapes = [sh for sh in sl.shapes if sh.has_text_frame]
        non_empty_shapes = [sh for sh in all_tf_shapes if sh.text_frame.text.strip()]
        if not all_tf_shapes:
            continue

        title_shp = non_empty_shapes[0] if non_empty_shapes else all_tf_shapes[0]
        if title_shp.text_frame.paragraphs and title_shp.text_frame.paragraphs[0].runs:
            title_shp.text_frame.paragraphs[0].runs[0].text = _clean_xml_str(item["title"])
            for r_ex in title_shp.text_frame.paragraphs[0].runs[1:]:
                r_ex.text = ""
        else:
            title_shp.text_frame.text = _clean_xml_str(item["title"])

        # Deduplicate "MODULE 4: Unit 4: ..." on Slide 1 if item["title"] has redundant prefix
        _item_title = _clean_xml_str(item["title"])
        if c_pos == 0:
            _item_title = re.sub(r"^(?:MODULE|UNIT)\s*\d+\s*[:\-–]\s*(?=(?:Unit|Module)\s*\d+)", "", _item_title, flags=re.I).strip()
            if title_shp.text_frame.paragraphs and title_shp.text_frame.paragraphs[0].runs:
                title_shp.text_frame.paragraphs[0].runs[0].text = _item_title

        other_tf_shapes = [sh for sh in all_tf_shapes if sh != title_shp]
        if not other_tf_shapes and item.get("bullets"):
            from pptx.util import Inches
            body_shp = sl.shapes.add_textbox(Inches(0.85), Inches(2.15), Inches(11.6), Inches(4.5))
            body_shp.text_frame.word_wrap = True
            other_tf_shapes = [body_shp]
        if other_tf_shapes:
            body_shp = max(other_tf_shapes, key=lambda s: (getattr(s, "width", 0) * getattr(s, "height", 0)))
            body_shp.text_frame.word_wrap = True
            tf = body_shp.text_frame
            bullets = [re.sub(r"^[\s•\-\*]+", "", str(b)).strip() for b in (item.get("bullets") or []) if str(b).strip()]
            if tf.paragraphs:
                p0 = tf.paragraphs[0]
                if p0.runs:
                    p0.runs[0].text = f"• {_clean_xml_str(bullets[0])}" if bullets else ""
                    for r_ex in p0.runs[1:]:
                        r_ex.text = ""
                else:
                    p0.text = f"• {_clean_xml_str(bullets[0])}" if bullets else ""
                for p_ex in tf.paragraphs[1:]:
                    p_ex.text = ""
                for b_txt in bullets[1:]:
                    np = tf.add_paragraph()
                    np.text = f"• {_clean_xml_str(b_txt)}"
                    if p0.runs and p0.runs[0].font.size:
                        for nr in np.runs:
                            nr.font.size = p0.runs[0].font.size

    if summary_idx is not None and summary_bullets:
        sl_sum = prs.slides[summary_idx]
        t_all = sorted([sh for sh in sl_sum.shapes if sh.has_text_frame], key=lambda s: (getattr(s, "top", 0), getattr(s, "left", 0)))
        if t_all:
            t0 = t_all[0]
            t0.text_frame.word_wrap = True
            sum_hdr = f"Key Takeaways — {_clean_xml_str(module_lbl)}"
            if t0.text_frame.paragraphs and t0.text_frame.paragraphs[0].runs:
                t0.text_frame.paragraphs[0].runs[0].text = sum_hdr
                for r_ex in t0.text_frame.paragraphs[0].runs[1:]:
                    r_ex.text = ""
            else:
                t0.text_frame.text = sum_hdr
        _clean_sum_items = [re.sub(r"^[\s•\-\*]+", "", str(b)).strip() for b in summary_bullets if str(b).strip()]
        if len(t_all) >= 2:
            body_s = max(t_all[1:], key=lambda s: (getattr(s, "width", 0) * getattr(s, "height", 0)))
        else:
            from pptx.util import Inches
            body_s = sl_sum.shapes.add_textbox(Inches(0.85), Inches(2.15), Inches(11.6), Inches(4.5))
        body_s.text_frame.word_wrap = True
        body_s.text_frame.text = "\n".join(f"• {_clean_xml_str(b)}" for b in _clean_sum_items)

    # Remove unused extra template slides in reverse order so no leftover sample slides remain
    for del_idx in sorted(set(unused_slide_indices + summary_indices[1:]), reverse=True):
        rId = prs.slides._sldIdLst[del_idx].rId
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[del_idx]

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def load_university_template_registry(
    sheets_svc: Any, spreadsheet_id: str, tab_name: str = "University_Templates"
) -> Dict[str, List[Dict[str, str]]]:
    """Optional fallback reader if a University_Templates tab exists in Google Sheets."""
    from layer5_cloud import extract_drive_id

    registry: Dict[str, List[Dict[str, str]]] = {}
    if not sheets_svc or not spreadsheet_id:
        return registry
    try:
        meta = sheets_svc.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
        existing_tabs = [s["properties"]["title"] for s in meta.get("sheets", [])]
        matched_tab = next((t for t in existing_tabs if t.strip().lower() == tab_name.strip().lower()), None)
        if not matched_tab:
            return registry

        safe_t = matched_tab.replace("'", "''")
        res = sheets_svc.spreadsheets().get(
            spreadsheetId=spreadsheet_id,
            ranges=[f"'{safe_t}'!A1:Z200"],
            includeGridData=True,
        ).execute()
        row_data = res["sheets"][0]["data"][0].get("rowData", [])
        if len(row_data) < 2:
            return registry

        def _cell_url_or_val(cell: dict) -> str:
            if not cell:
                return ""
            if cell.get("hyperlink"):
                return str(cell["hyperlink"]).strip()
            for cr in cell.get("chipRuns", []):
                uri = cr.get("chip", {}).get("richLinkProperties", {}).get("uri", "")
                if uri:
                    return str(uri).strip()
            fv = cell.get("formattedValue")
            return str(fv).strip() if fv is not None else ""

        headers = [_cell_url_or_val(c).lower() for c in row_data[0].get("values", [])]
        u_idx = next((i for i, h in enumerate(headers) if "univ" in h or "institution" in h), 0)
        l_idx = next((i for i, h in enumerate(headers) if "link" in h or "template" in h or "url" in h), 1)
        c_idx = next((i for i, h in enumerate(headers) if "col" in h or "target" in h or "tracker" in h), 2)

        for r in row_data[1:]:
            vals = r.get("values", [])
            univ = _cell_url_or_val(vals[u_idx]) if u_idx < len(vals) else ""
            t_url = _cell_url_or_val(vals[l_idx]) if l_idx < len(vals) else ""
            if not extract_drive_id(t_url):
                t_url = next((_cell_url_or_val(c) for c in vals if extract_drive_id(_cell_url_or_val(c))), "")
            t_col = _cell_url_or_val(vals[c_idx]) if c_idx < len(vals) else ""
            if univ and extract_drive_id(t_url):
                registry.setdefault(univ.lower(), []).append(
                    {"template_url": t_url, "target_col": t_col}
                )
    except Exception:
        pass
    return registry


def load_university_templates_from_drive_folder(
    drive_svc: Any, repo_folder_id: str
) -> Dict[str, List[Dict[str, str]]]:
    """
    Scans a Google Drive Format Repository folder at execution time.
    - Subfolders named after universities map all templates inside them to that university.
    - Template files placed directly in the root repository folder map to '*' (all universities).
    """
    registry: Dict[str, List[Dict[str, str]]] = {}
    if not drive_svc or not repo_folder_id:
        return registry
    try:
        q_root = f"'{repo_folder_id}' in parents and trashed = false"
        res = drive_svc.files().list(
            q=q_root,
            fields="files(id, name, mimeType)",
            pageSize=200,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        items = res.get("files", [])
        allowed_mimes = {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "application/vnd.google-apps.document",
            "application/vnd.google-apps.presentation",
        }
        for it in items:
            fid = it.get("id", "")
            fname = it.get("name", "")
            mime = it.get("mimeType", "")
            if mime == "application/vnd.google-apps.folder":
                sub_res = drive_svc.files().list(
                    q=f"'{fid}' in parents and trashed = false",
                    fields="files(id, name, mimeType)",
                    pageSize=100,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute()
                for sf in sub_res.get("files", []):
                    if sf.get("mimeType") in allowed_mimes or sf.get("name", "").lower().endswith((".docx", ".pptx")):
                        _sf_n = sf.get("name", "")
                        _sf_u = _sf_n.upper()
                        _sf_dt = "PPT" if ("PPT" in _sf_u or _sf_n.lower().endswith(".pptx")) else ("FAQ" if "FAQ" in _sf_u else ("MISCONCEPTION" if ("MISCONCEPTION" in _sf_u or "_MIS" in _sf_u or re.search(r"\bMIS\b", _sf_u)) else "SLM"))
                        registry.setdefault(fname.strip().lower(), []).append(
                            {"template_url": f"https://drive.google.com/open?id={sf['id']}", "target_col": "", "template_name": _sf_n, "deliverable_type": _sf_dt}
                        )
            elif mime in allowed_mimes or fname.lower().endswith((".docx", ".pptx")):
                _rf_u = fname.upper()
                _rf_dt = "PPT" if ("PPT" in _rf_u or fname.lower().endswith(".pptx")) else ("FAQ" if "FAQ" in _rf_u else ("MISCONCEPTION" if ("MISCONCEPTION" in _rf_u or "_MIS" in _rf_u or re.search(r"\bMIS\b", _rf_u)) else "SLM"))
                registry.setdefault("*", []).append(
                    {"template_url": f"https://drive.google.com/open?id={fid}", "target_col": "", "template_name": fname, "deliverable_type": _rf_dt}
                )
    except Exception:
        pass
    return registry



def classify_requested_deliverable_type(
    deliverable_col_val: str = "",
    topic_title: str = "",
    orig_filename: str = "",
    force_all: bool = False,
) -> str:
    """Return canonical deliverable type for a row: 'SLM', 'PPT', 'FAQ', 'MISCONCEPTION', or 'ALL'."""
    if force_all:
        return "ALL"
    combined = f"{deliverable_col_val} {topic_title} {orig_filename}".lower()
    if any(k in combined for k in ("all deliverable", "all template", "full pack")):
        return "ALL"
    if re.search(r"\b(ppt|pptx|presentation|slide|slides|deck)\b", combined):
        return "PPT"
    if re.search(r"\b(faq|faqs|frequently asked)\b", combined):
        return "FAQ"
    if re.search(r"\b(misconception|misconceptions|mis)\b", combined):
        return "MISCONCEPTION"
    return "SLM"


def run_university_deliverables_for_row(
    drive_svc: Any,
    sheets_svc: Any,
    spreadsheet_id: str,
    tab_name: str,
    header_row_1idx: int,
    data_row_1idx: int,
    headers_list: Optional[List[str]],
    university_name: str,
    program_name: str,
    subject_name: str,
    topic_title: str,
    orig_filename: str,
    updated_manuscript_bytes: bytes,
    target_folder_id: str,
    hierarchy: List[str],
    cycle_num: int,
    ts_str: str,
    ai_provider: str = "Deterministic Offline Scaffolding",
    api_keys: Optional[Dict[str, str]] = None,
    template_registry: Optional[Dict[str, List[Dict[str, str]]]] = None,
    target_deliverable_type: str = "ALL",
) -> Dict[str, str]:
    """
    Auto-discriminates every template in the Drive Repository folder, builds each deliverable from the
    updated manuscript, uploads to Drive, writes each template into its own dedicated Master Tracker column,
    and appends a cumulative multi-run version entry into 'University Deliverables History'.
    """
    from layer5_cloud import (
        col_idx_to_a1,
        download_drive_file_bytes,
        extract_drive_id,
        sanitize_drive_name,
        upload_to_drive_hierarchy,
    )
    from layer5_content_enhancer import extract_manuscript_text

    outputs: Dict[str, str] = {}
    if not template_registry:
        return outputs

    u_norm = (university_name or "").strip().lower()
    matched_templates = template_registry.get(u_norm)
    if not matched_templates:
        for reg_u, items in template_registry.items():
            if reg_u and reg_u != "*" and (reg_u in u_norm or u_norm in reg_u):
                matched_templates = items
                break
    if not matched_templates and "*" in template_registry:
        matched_templates = template_registry["*"]
    if not matched_templates:
        return outputs

    _req_t = (target_deliverable_type or "ALL").strip().upper()
    if _req_t != "ALL":
        _filtered_tpls = []
        for _t_item in matched_templates:
            _t_hint = f"{_t_item.get('deliverable_type', '')} {_t_item.get('template_name', '')} {_t_item.get('target_col', '')}".upper()
            if _req_t == "PPT" and ("PPT" in _t_hint or _t_item.get("template_name", "").lower().endswith(".pptx")):
                _filtered_tpls.append(_t_item)
            elif _req_t == "FAQ" and "FAQ" in _t_hint:
                _filtered_tpls.append(_t_item)
            elif _req_t == "MISCONCEPTION" and ("MISCONCEPTION" in _t_hint or "_MIS" in _t_hint or re.search(r"\bMIS\b", _t_hint)):
                _filtered_tpls.append(_t_item)
            elif _req_t == "SLM" and ("SLM" in _t_hint or "STUDY MATERIAL" in _t_hint):
                _filtered_tpls.append(_t_item)
        matched_templates = _filtered_tpls
        if not matched_templates:
            return outputs

    upd_text = extract_manuscript_text(updated_manuscript_bytes, orig_filename or f"{topic_title}.docx")
    mod_lbl = _extract_module_label(topic_title, orig_filename)
    safe_subj = sanitize_drive_name(subject_name, "Subject")
    safe_top = sanitize_drive_name(os.path.splitext(topic_title.strip())[0], "Module")
    safe_tab = tab_name.replace("'", "''")
    if headers_list is None:
        headers_list = []
        if sheets_svc and spreadsheet_id:
            try:
                _h_res = sheets_svc.spreadsheets().values().get(
                    spreadsheetId=spreadsheet_id,
                    range=f"'{safe_tab}'!A{header_row_1idx}:ZZ{header_row_1idx}",
                ).execute()
                _h_vals = _h_res.get("values", [])
                if _h_vals and _h_vals[0]:
                    headers_list = [str(x).strip() for x in _h_vals[0]]
            except Exception:
                headers_list = []

    canonical_col_map = {
        "FAQ": "FAQ Deliverable Link",
        "Misconceptions": "Misconception Deliverable Link",
        "PPT": "PPT Deliverable Link",
    }

    for idx_t, spec in enumerate(matched_templates, start=1):
        tpl_id = extract_drive_id(spec.get("template_url", ""))
        target_col_name = spec.get("target_col", "").strip()
        if not tpl_id:
            continue

        tpl_bytes, tpl_fname = download_drive_file_bytes(drive_svc, tpl_id)
        sig = inspect_template_signature(tpl_bytes, tpl_fname, target_col_name)
        gen_data = generate_deliverable_content(
            upd_text, topic_title, subject_name, mod_lbl, sig, ai_provider=ai_provider, api_keys=api_keys
        )

        tag = sig.get("tag") or f"Deliverable_{idx_t}"
        if sig["kind"] == "PPTX":
            out_bytes = populate_pptx_template(
                tpl_bytes,
                program=program_name,
                subject=subject_name,
                module_lbl=mod_lbl,
                title=topic_title,
                slides_data=gen_data["slides"],
                summary_bullets=gen_data["summary_bullets"],
            )
            out_ext = ".pptx"
            out_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        elif sig["kind"] == "DOCX_PAIR_TABLE":
            out_bytes = populate_docx_box_template(tpl_bytes, mod_lbl, gen_data["pairs"])
            out_ext = ".docx"
            out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        else:
            out_bytes = populate_docx_narrative_template(
                tpl_bytes, program_name, subject_name, mod_lbl, topic_title, gen_data["pairs"]
            )
            out_ext = ".docx"
            out_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

        _orig_base = os.path.splitext(os.path.basename((orig_filename or topic_title or "Manuscript").strip()))[0]
        _orig_base = re.sub(r"^updated_", "", _orig_base, flags=re.I).strip() or "Manuscript"
        _safe_orig_stem = sanitize_drive_name(_orig_base, "Manuscript")
        _tag_prefix = f"{tag}_" if (len(matched_templates) > 1 and str(tag).upper() not in ("PPT", "PPTX")) else ""
        out_fname = f"Deliverable_{_tag_prefix}{_safe_orig_stem}{out_ext}"
        drv_url = upload_to_drive_hierarchy(
            drive_svc, target_folder_id, hierarchy, out_fname, out_bytes, out_mime
        )
        outputs[tag] = drv_url

        final_col_name = target_col_name or canonical_col_map.get(tag, f"{tag} Deliverable Link")
        if sheets_svc and spreadsheet_id:
            col_idx = next(
                (i for i, h in enumerate(headers_list) if h.strip().lower() == final_col_name.lower()),
                None,
            )
            if col_idx is None:
                col_idx = len(headers_list)
                headers_list.append(final_col_name)
                sheets_svc.spreadsheets().values().update(
                    spreadsheetId=spreadsheet_id,
                    range=f"'{safe_tab}'!{col_idx_to_a1(col_idx)}{header_row_1idx}",
                    valueInputOption="USER_ENTERED",
                    body={"values": [[final_col_name]]},
                ).execute()
            sheets_svc.spreadsheets().values().update(
                spreadsheetId=spreadsheet_id,
                range=f"'{safe_tab}'!{col_idx_to_a1(col_idx)}{data_row_1idx}",
                valueInputOption="USER_ENTERED",
                body={"values": [[drv_url]]},
            ).execute()

    # Append cumulative version history for multiple remediation runs (v1, v2, v3...)
    if outputs and sheets_svc and spreadsheet_id:
        hist_col_name = "University Deliverables History"
        h_idx = next(
            (i for i, h in enumerate(headers_list) if h.strip().lower() == hist_col_name.lower()),
            None,
        )
        if h_idx is None:
            h_idx = len(headers_list)
            headers_list.append(hist_col_name)
            sheets_svc.spreadsheets().values().update(
                spreadsheetId=spreadsheet_id,
                range=f"'{safe_tab}'!{col_idx_to_a1(h_idx)}{header_row_1idx}",
                valueInputOption="USER_ENTERED",
                body={"values": [[hist_col_name]]},
            ).execute()

        h_cell_ref = f"'{safe_tab}'!{col_idx_to_a1(h_idx)}{data_row_1idx}"
        prev_res = sheets_svc.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id, range=h_cell_ref
        ).execute()
        prev_vals = prev_res.get("values", [])
        prev_txt = str(prev_vals[0][0]).strip() if prev_vals and prev_vals[0] else ""
        summary_links = " | ".join(f"{k}: {v}" for k, v in outputs.items())
        new_entry = f"[v{cycle_num} | {ts_str}] {summary_links}"
        combined_hist = f"{prev_txt}\n{new_entry}".strip() if prev_txt else new_entry
        sheets_svc.spreadsheets().values().update(
            spreadsheetId=spreadsheet_id,
            range=h_cell_ref,
            valueInputOption="USER_ENTERED",
            body={"values": [[combined_hist]]},
        ).execute()

    return outputs

def remediate_pptx_bytes(
    pptx_bytes: bytes,
    program: str,
    subject: str,
    module_lbl: str,
    title: str,
    r1_parsed: Optional[Dict[str, Any]] = None,
    ai_provider: str = "Deterministic Offline Scaffolding",
    api_keys: Optional[Dict[str, str]] = None,
) -> bytes:
    """Remedate and enhance a source .pptx presentation slide-by-slide (LLM + deterministic instructional upgrades)."""
    from pptx import Presentation
    from pptx.util import Pt
    from layer5_cloud import call_layer5_llm

    prs = Presentation(io.BytesIO(pptx_bytes))
    clean_subj = _clean_xml_str(re.sub(r"\.(pptx|docx|pdf)$", "", subject or title, flags=re.I))
    clean_title = _clean_xml_str(title or module_lbl)

    # 1. Extract current slide text so we can enhance each slide
    slide_snapshots = []
    for idx, sl in enumerate(prs.slides):
        t_shps = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        raw_lines = []
        for sh in t_shps:
            for p in sh.text_frame.paragraphs:
                txt = _clean_xml_str(p.text or "").strip()
                if txt:
                    raw_lines.append(txt)
        slide_snapshots.append({"idx": idx, "lines": raw_lines})

    # 2. Build enhanced slide content (via LLM when active, or structured deterministic academic synthesis)
    enhanced_map: Dict[int, Dict[str, Any]] = {}
    for snap in slide_snapshots[1:]:
        idx = snap["idx"]
        lines = snap["lines"]
        if not lines:
            continue
        raw_head = re.sub(r"^(?:Continued\.+|Continued…)\s*", "", lines[0], flags=re.I).strip()
        if raw_head.lower() in ("thank you", "summary"):
            continue
        body_lines = [
            re.sub(r"^(?:Continued\.+|Continued…)\s*", "", ln, flags=re.I).strip()
            for ln in lines[1:]
            if ln.strip().lower() not in (clean_title.lower(), clean_subj.lower())
        ]
        # Convert dense prose paragraphs into crisp, high-impact academic bullets
        bullets: List[str] = []
        for bl in body_lines:
            parts = [s.strip() for s in re.split(r"(?<=[.!?])\s+", bl) if len(s.strip()) > 12]
            for pt_s in (parts or [bl]):
                if len(pt_s) > 220:
                    pt_s = pt_s[:217].rsplit(" ", 1)[0] + "."
                bullets.append(pt_s)
        bullets = bullets[:5]
        while len(bullets) > 1 and bullets[-1].rstrip().endswith(":"):
            bullets.pop()
        if not bullets:
            bullets = [
                f"Core conceptual scope and analytical framework of {raw_head}.",
                f"Practical implementation and strategic relevance within {clean_title}.",
            ]
        enhanced_map[idx] = {
            "title": raw_head or clean_title,
            "bullets": bullets,
        }

    if ai_provider and not ai_provider.startswith("Deterministic") and api_keys and enhanced_map:
        slide_digest = "\n".join(
            f"Slide {k+1} ({v['title']}): " + " | ".join(v["bullets"][:3])
            for k, v in list(enhanced_map.items())[:14]
        )
        prompt = (
            f"You are an Instructional Designer remediating a university lecture presentation for {clean_subj} — {clean_title}.\n"
            "Upgrade every slide below so each has a crisp academic title (no 'Continued...') and 3-4 clear, well-structured, "
            "actionable academic bullet points with concrete industry terminology.\n"
            f"Current Slides:\n{slide_digest}\n"
            'Return strictly JSON: {"slides": {"2": {"title": "...", "bullets": ["...", "..."]}}}'
        )
        res = call_layer5_llm(prompt, ai_provider, api_keys, {"slides": {}})
        if isinstance(res, dict) and isinstance(res.get("slides"), dict):
            for k_str, s_val in res["slides"].items():
                try:
                    k_int = int(k_str) - 1
                except Exception:
                    continue
                if k_int in enhanced_map and isinstance(s_val, dict):
                    if s_val.get("title"):
                        enhanced_map[k_int]["title"] = _clean_xml_str(str(s_val["title"]))
                    if isinstance(s_val.get("bullets"), list) and s_val["bullets"]:
                        enhanced_map[k_int]["bullets"] = [_clean_xml_str(str(b)) for b in s_val["bullets"][:5] if str(b).strip()]

    # 3. Write enhanced content back into each slide while preserving template layout, fonts, and logos
    has_existing_summary = False
    for idx, sl in enumerate(prs.slides):
        t_shps = sorted(
            [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()],
            key=lambda s: (getattr(s, "top", 0), getattr(s, "left", 0)),
        )
        if not t_shps:
            continue
        full_sl_txt = " ".join(sh.text_frame.text.strip() for sh in t_shps)
        if re.search(r"\bsummary\b", full_sl_txt, re.I):
            has_existing_summary = True

        if idx == 0:
            for sh in t_shps:
                txt = sh.text_frame.text or ""
                if "Course:" in txt or "Subject:" in txt or "Unit" in txt or "Module" in txt:
                    m_orig_subj = re.search(r"(?im)^Subject\s*:\s*(.+)$", txt)
                    orig_subj_val = m_orig_subj.group(1).strip() if m_orig_subj else ""
                    use_subj = (
                        orig_subj_val
                        if (orig_subj_val and (".ppt" in clean_subj.lower() or "chapter" in clean_subj.lower() or "unit " in clean_subj.lower()))
                        else (clean_subj or orig_subj_val)
                    )
                    new_cov = f"Course: {_clean_xml_str(program or 'MBA')}\nSubject: {_clean_xml_str(use_subj)}\n{clean_title}"
                    if sh.text_frame.paragraphs and sh.text_frame.paragraphs[0].runs:
                        sh.text_frame.paragraphs[0].runs[0].text = new_cov
                        for r_ex in sh.text_frame.paragraphs[0].runs[1:]:
                            r_ex.text = ""
                        for p_ex in sh.text_frame.paragraphs[1:]:
                            p_ex.text = ""
                    else:
                        sh.text_frame.text = new_cov
            continue

        # Skip Agenda / TOC slide (Slide 2) and Thank You slide so existing design stays intact
        is_agenda_slide = (idx == 1 and re.search(r"\bsummary\b", full_sl_txt, re.I) and len(full_sl_txt) < 350)
        is_thank_you = bool(re.search(r"^\s*thank\s+you\s*$", full_sl_txt, re.I))
        if idx not in enhanced_map or is_agenda_slide or is_thank_you:
            for sh in t_shps:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text:
                            r.text = _clean_xml_str(re.sub(r"\bContinued\.{2,}|Continued…", "Continued", r.text))
            continue

        up = enhanced_map[idx]
        title_shp = t_shps[0]
        if title_shp.text_frame.paragraphs and title_shp.text_frame.paragraphs[0].runs:
            title_shp.text_frame.paragraphs[0].runs[0].text = up["title"]
            for r_ex in title_shp.text_frame.paragraphs[0].runs[1:]:
                r_ex.text = ""
        else:
            title_shp.text_frame.text = up["title"]

        if len(t_shps) >= 2:
            body_shp = max(t_shps[1:], key=lambda s: len(s.text_frame.text))
            tf = body_shp.text_frame
            tf.word_wrap = True
            bullets = up["bullets"]
            if tf.paragraphs:
                p0 = tf.paragraphs[0]
                base_sz = p0.runs[0].font.size if (p0.runs and p0.runs[0].font.size) else Pt(15)
                if p0.runs:
                    p0.runs[0].text = f"• {bullets[0]}" if bullets else ""
                    for r_ex in p0.runs[1:]:
                        r_ex.text = ""
                else:
                    p0.text = f"• {bullets[0]}" if bullets else ""
                for p_ex in tf.paragraphs[1:]:
                    p_ex.text = ""
                for b_txt in bullets[1:]:
                    np = tf.add_paragraph()
                    np.text = f"• {b_txt}"
                    for nr in np.runs:
                        nr.font.size = base_sz

    # 4. Only add a Summary slide if the deck does NOT already have one (never append after Thank You)
    if not has_existing_summary:
        blank_layout = prs.slide_layouts[min(1, len(prs.slide_layouts) - 1)]
        sum_sl = prs.slides.add_slide(blank_layout)
        if sum_sl.shapes.title:
            sum_sl.shapes.title.text = f"Intended Learning Outcomes & Key Takeaways — {clean_title}"
        body_placeholders = [sh for sh in sum_sl.placeholders if sh.placeholder_format.idx != 0]
        if body_placeholders:
            btf = body_placeholders[0].text_frame
            btf.text = f"• Analyze the core frameworks and strategic components of {clean_title}."
            for extra_pt in [
                f"• Evaluate operational trade-offs and real-world industry practices in {clean_subj}.",
                f"• Apply structured decision-making models across {len(enhanced_map)} core unit dimensions.",
                "• Check Your Progress: Compare key mechanisms covered across this module and synthesize practical applications.",
            ]:
                p_add = btf.add_paragraph()
                p_add.text = extra_pt

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
