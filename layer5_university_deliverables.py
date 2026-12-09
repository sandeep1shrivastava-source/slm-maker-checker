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


def inspect_template_signature(
    tpl_bytes: bytes, tpl_filename: str = "", target_col: str = ""
) -> Dict[str, Any]:
    """
    Auto-discriminates any university template (.pptx or .docx) by inspecting its MIME/extension,
    internal table labels, headings, and filename—eliminating manual key matching.
    """
    import docx

    fname_l = (tpl_filename or "").lower()
    col_l = (target_col or "").lower()

    # 1. Presentation template (.pptx)
    if fname_l.endswith(".pptx") or (tpl_bytes[:2] == b"PK" and b"ppt/presentation.xml" in tpl_bytes[:4096]):
        return {"kind": "PPTX", "tag": "PPT", "item_label": "Slide", "body_label": "Bullets", "pair_count": 12}

    # 2. Word template (.docx) — inspect internal table structure
    try:
        doc = docx.Document(io.BytesIO(tpl_bytes))
        if doc.tables:
            tbl = doc.tables[0]
            row_labels = [
                _clean_xml_str(r.cells[0].text).lower()
                for r in tbl.rows[1:]
                if len(r.cells) >= 2
            ]
            joined_labels = " | ".join(row_labels)
            pair_count = max(1, len(row_labels) // 2)

            if "misconception" in joined_labels or "clarification" in joined_labels or "misc" in fname_l or "misc" in col_l:
                return {
                    "kind": "DOCX_PAIR_TABLE",
                    "subtype": "MISCONCEPTION",
                    "tag": "Misconceptions",
                    "item_label": "Misconception",
                    "body_label": "Explanation",
                    "body_prefix_text": "Clarification: ",
                    "pair_count": pair_count,
                }

            if "question" in joined_labels or "faq" in fname_l or "faq" in col_l:
                return {
                    "kind": "DOCX_PAIR_TABLE",
                    "subtype": "FAQ",
                    "tag": "FAQ",
                    "item_label": "Question",
                    "body_label": "Answer",
                    "body_prefix_text": "",
                    "pair_count": pair_count,
                }

            # Generic 2-column paired university template (e.g., Case Study / Analysis, Scenario / Solution)
            first_item_lbl = re.sub(r"\s*\d+\s*$", "", _clean_xml_str(tbl.rows[1].cells[0].text)) if len(tbl.rows) > 1 else "Item"
            first_body_lbl = _clean_xml_str(tbl.rows[2].cells[0].text) if len(tbl.rows) > 2 else "Details"
            clean_tag = re.sub(r"[^A-Za-z0-9]+", "_", first_item_lbl or os.path.splitext(tpl_filename)[0] or "Deliverable").strip("_")
            return {
                "kind": "DOCX_PAIR_TABLE",
                "subtype": "CUSTOM_PAIR",
                "tag": clean_tag or "Deliverable",
                "item_label": first_item_lbl or "Item",
                "body_label": first_body_lbl or "Explanation",
                "body_prefix_text": "",
                "pair_count": pair_count,
            }
    except Exception:
        pass

    # 3. Narrative / non-table .docx template
    base_tag = re.sub(r"[^A-Za-z0-9]+", "_", os.path.splitext(tpl_filename)[0] or target_col or "Companion_Doc").strip("_")
    return {"kind": "DOCX_NARRATIVE", "subtype": "NARRATIVE", "tag": base_tag or "Companion_Doc", "pair_count": 5}


def _build_deliverable_content_offline(
    updated_text: str, title: str, subject: str, module_lbl: str, sig: Dict[str, Any]
) -> Dict[str, Any]:
    clean_lines = [
        _clean_xml_str(ln)
        for ln in (updated_text or "").splitlines()
        if len(_clean_xml_str(ln)) >= 35
    ]
    headings = [
        _clean_xml_str(ln)
        for ln in (updated_text or "").splitlines()
        if 6 <= len(_clean_xml_str(ln)) <= 85 and not _clean_xml_str(ln).endswith(".")
    ]
    topic_label = _clean_xml_str(title) or _clean_xml_str(subject) or "Core Concepts"
    n_items = max(1, int(sig.get("pair_count", 5)))
    subtype = sig.get("subtype", "FAQ")

    pairs: List[Tuple[str, str]] = []
    if subtype == "MISCONCEPTION":
        base_misc = [
            (
                f"{topic_label} is purely theoretical and has limited practical applicability in day-to-day operations.",
                f"Clarification: {topic_label} directly informs operational workflows, resource allocation, and measurable performance outcomes across {subject or 'modern organizations'}.",
            ),
            (
                f"A single standardized approach to {topic_label} works identically across all organizational contexts.",
                f"Clarification: Effective application requires adapting frameworks to industry scale, regulatory requirements, and institutional objectives rather than applying rigid one-size-fits-all rules.",
            ),
            (
                f"Implementing {topic_label} is solely the responsibility of a single specialist department.",
                f"Clarification: Sustainable execution requires cross-functional coordination, leadership sponsorship, and clear governance across operational, technical, and administrative teams.",
            ),
            (
                f"Short-term cost reduction is the only metric used to evaluate success in {topic_label}.",
                f"Clarification: Evaluation encompasses both tangible efficiency gains and long-term strategic benefits including quality improvement, risk mitigation, and stakeholder satisfaction.",
            ),
            (
                f"Once established, systems and processes in {topic_label} require minimal ongoing review or maintenance.",
                f"Clarification: Continuous monitoring, periodic audits, and iterative updates are essential to keep practices aligned with evolving standards and organizational needs.",
            ),
        ]
        for idx in range(n_items):
            m_stmt, c_base = base_misc[idx % len(base_misc)]
            if clean_lines:
                snippet = clean_lines[-(idx % len(clean_lines) + 1)]
                if len(snippet) > 340 and "." in snippet[150:]:
                    snippet = snippet[: snippet.rfind(".") + 1]
                c_base = f"{c_base} {snippet}"
            pairs.append((m_stmt, c_base))
    else:
        item_lbl = sig.get("item_label", "Question")
        q_templates = [
            f"What are the core objectives and strategic importance of {topic_label}?" if item_lbl.lower() == "question" else f"{item_lbl} 1: Core Foundations of {topic_label}",
            f"How do key frameworks and operational components function within {topic_label}?" if item_lbl.lower() == "question" else f"{item_lbl} 2: Analytical Framework & Structure",
            f"What are the primary classifications or methodological approaches in {topic_label}?" if item_lbl.lower() == "question" else f"{item_lbl} 3: Methodological Classification",
            f"How is {topic_label} applied in real-world organizational and industry environments?" if item_lbl.lower() == "question" else f"{item_lbl} 4: Industry & Enterprise Application",
            f"What challenges, risks, and best practices govern effective implementation of {topic_label}?" if item_lbl.lower() == "question" else f"{item_lbl} 5: Governance, Risks & Best Practices",
        ]
        for idx in range(n_items):
            para_chunk = clean_lines[idx % len(clean_lines)] if clean_lines else (
                f"{topic_label} provides structured principles, analytical models, and operational practices essential for effective decision-making in {subject or 'management'}."
            )
            if len(para_chunk) > 480 and "." in para_chunk[220:]:
                para_chunk = para_chunk[: para_chunk.rfind(".") + 1]
            pairs.append((q_templates[idx % len(q_templates)], para_chunk))

    slide_topics = headings[:12] if len(headings) >= 6 else [
        f"Definition and Importance of {topic_label}",
        f"Core Characteristics of {topic_label}",
        f"Conceptual Evolution & Background",
        f"Key Frameworks and Components",
        f"Classification and Structural Dimensions",
        f"Operational Processes and Implementation",
        f"Applications in Business and Management",
        f"Applications in Industry and Service Sectors",
        f"Strategic Advantages and Value Creation",
        f"Limitations, Risks, and Mitigation Strategies",
    ]
    slides: List[Dict[str, Any]] = []
    for s_idx, s_head in enumerate(slide_topics[:12]):
        body_src = clean_lines[s_idx % len(clean_lines)] if clean_lines else f"Key principles of {s_head}."
        sentences = [s.strip() + "." for s in body_src.split(".") if len(s.strip()) >= 15][:4]
        if not sentences:
            sentences = [f"Core concepts and structured analysis of {s_head}."]
        slides.append({"title": s_head[:80], "bullets": sentences})

    return {
        "module_label": module_lbl,
        "pairs": pairs,
        "slides": slides,
        "summary_bullets": [s["title"] for s in slides[:5]],
    }


def generate_deliverable_content(
    updated_text: str,
    title: str,
    subject: str,
    module_lbl: str,
    sig: Dict[str, Any],
    ai_provider: str = "Deterministic Offline Scaffolding",
    api_keys: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    fallback = _build_deliverable_content_offline(updated_text, title, subject, module_lbl, sig)
    if not ai_provider or ai_provider.startswith("Deterministic"):
        return fallback

    try:
        from layer5_content_enhancer import call_layer5_llm

        n_items = sig.get("pair_count", 5)
        item_lbl = sig.get("item_label", "Question")
        body_lbl = sig.get("body_label", "Answer")
        prefix_req = f" Each '{body_lbl}' MUST begin with '{sig['body_prefix_text']}'." if sig.get("body_prefix_text") else ""

        prompt = (
            f"You are an academic instructional designer for {subject} ({module_lbl}: {title}).\n"
            f"Target Deliverable Type: {sig.get('tag')} ({sig.get('kind')}).\n"
            "Based strictly on the updated manuscript below, return a valid JSON object with:\n"
            f'1. "pairs": list of {n_items} objects {{"prompt": "{item_lbl} text...", "response": "{body_lbl} text..."}} '
            f"(4-5 crisp academic sentences per response.{prefix_req})\n"
            '2. "slides": list of 10-12 objects {"title": "...", "bullets": ["...", "...", "..."]}.\n'
            '3. "summary_bullets": list of 4-5 concise takeaway bullets.\n\n'
            f"MANUSCRIPT EXCERPT:\n{(updated_text or '')[:14000]}"
        )
        raw = call_layer5_llm(prompt, ai_provider, api_keys or {}, fallback)
        if isinstance(raw, str):
            raw = json.loads(raw)
        if isinstance(raw, dict):
            if isinstance(raw.get("pairs"), list) and raw["pairs"]:
                parsed_pairs = []
                for x in raw["pairs"][:n_items]:
                    pr_t = _clean_xml_str(x.get("prompt") or x.get("question") or x.get("misconception") or "")
                    rs_t = _clean_xml_str(x.get("response") or x.get("answer") or x.get("explanation") or "")
                    if sig.get("body_prefix_text") and rs_t and not rs_t.startswith(sig["body_prefix_text"].strip()):
                        rs_t = f"{sig['body_prefix_text']}{rs_t}"
                    if pr_t and rs_t:
                        parsed_pairs.append((pr_t, rs_t))
                if parsed_pairs:
                    fallback["pairs"] = parsed_pairs
            if isinstance(raw.get("slides"), list) and len(raw["slides"]) >= 4:
                fallback["slides"] = [
                    {
                        "title": _clean_xml_str(s.get("title", "")),
                        "bullets": [_clean_xml_str(b) for b in (s.get("bullets") or []) if _clean_xml_str(b)][:5],
                    }
                    for s in raw["slides"][:13]
                ]
            if isinstance(raw.get("summary_bullets"), list) and raw["summary_bullets"]:
                fallback["summary_bullets"] = [_clean_xml_str(b) for b in raw["summary_bullets"][:6]]
    except Exception:
        pass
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
                new_txt = (
                    f"Course: {_clean_xml_str(program or 'MBA / BBA')}\n"
                    f"Subject: {_clean_xml_str(subject or title)}\n"
                    f"{_clean_xml_str(module_lbl)}: {_clean_xml_str(title)}"
                )
                if shp.text_frame.paragraphs and shp.text_frame.paragraphs[0].runs:
                    shp.text_frame.paragraphs[0].runs[0].text = new_txt
                    for r_ex in shp.text_frame.paragraphs[0].runs[1:]:
                        r_ex.text = ""
                    for p_ex in shp.text_frame.paragraphs[1:]:
                        p_ex.text = ""
                else:
                    shp.text_frame.text = new_txt

    summary_idx = None
    thank_idx = None
    for i, sl in enumerate(prs.slides):
        joined = " ".join(sh.text_frame.text.strip() for sh in sl.shapes if sh.has_text_frame)
        if re.search(r"\bThank\s*You\b", joined, re.I):
            thank_idx = i
        elif re.search(r"\bSummary\b", joined, re.I) and i > 0:
            summary_idx = i

    content_indices = [i for i in range(1, total_existing) if i not in (summary_idx, thank_idx)]

    for c_pos, slide_idx in enumerate(content_indices):
        sl = prs.slides[slide_idx]
        item = slides_data[c_pos] if c_pos < len(slides_data) else None
        text_shapes = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        if not text_shapes:
            continue
        if item is None:
            for sh in text_shapes[1:]:
                sh.text_frame.text = ""
            continue

        title_shp = text_shapes[0]
        if title_shp.text_frame.paragraphs and title_shp.text_frame.paragraphs[0].runs:
            title_shp.text_frame.paragraphs[0].runs[0].text = _clean_xml_str(item["title"])
            for r_ex in title_shp.text_frame.paragraphs[0].runs[1:]:
                r_ex.text = ""
        else:
            title_shp.text_frame.text = _clean_xml_str(item["title"])

        if len(text_shapes) >= 2:
            body_shp = max(text_shapes[1:], key=lambda s: len(s.text_frame.text))
            tf = body_shp.text_frame
            bullets = item.get("bullets") or []
            if tf.paragraphs:
                p0 = tf.paragraphs[0]
                if p0.runs:
                    p0.runs[0].text = bullets[0] if bullets else ""
                    for r_ex in p0.runs[1:]:
                        r_ex.text = ""
                else:
                    p0.text = bullets[0] if bullets else ""
                for p_ex in tf.paragraphs[1:]:
                    p_ex.text = ""
                for b_txt in bullets[1:]:
                    np = tf.add_paragraph()
                    np.text = _clean_xml_str(b_txt)
                    if p0.runs and p0.runs[0].font.size:
                        for nr in np.runs:
                            nr.font.size = p0.runs[0].font.size

    if summary_idx is not None and summary_bullets:
        sl_sum = prs.slides[summary_idx]
        t_shps = [sh for sh in sl_sum.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        if len(t_shps) >= 2:
            body_s = max(t_shps[1:], key=lambda s: len(s.text_frame.text))
            body_s.text_frame.text = "\n".join(f"• {_clean_xml_str(b)}" for b in summary_bullets)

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
                        _sf_dt = "PPT" if ("PPT" in _sf_u or _sf_n.lower().endswith(".pptx")) else ("FAQ" if "FAQ" in _sf_u else ("MISCONCEPTION" if "MIS" in _sf_u else "DOCX"))
                        registry.setdefault(fname.strip().lower(), []).append(
                            {"template_url": f"https://drive.google.com/open?id={sf['id']}", "target_col": "", "template_name": _sf_n, "deliverable_type": _sf_dt}
                        )
            elif mime in allowed_mimes or fname.lower().endswith((".docx", ".pptx")):
                _rf_u = fname.upper()
                _rf_dt = "PPT" if ("PPT" in _rf_u or fname.lower().endswith(".pptx")) else ("FAQ" if "FAQ" in _rf_u else ("MISCONCEPTION" if "MIS" in _rf_u else "DOCX"))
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
    if _req_t == "SLM":
        return outputs
    if _req_t != "ALL":
        _filtered_tpls = []
        for _t_item in matched_templates:
            _t_hint = f"{_t_item.get('deliverable_type', '')} {_t_item.get('template_name', '')} {_t_item.get('target_col', '')}".upper()
            if _req_t == "PPT" and ("PPT" in _t_hint or _t_item.get("template_name", "").lower().endswith(".pptx")):
                _filtered_tpls.append(_t_item)
            elif _req_t == "FAQ" and "FAQ" in _t_hint:
                _filtered_tpls.append(_t_item)
            elif _req_t == "MISCONCEPTION" and ("MIS" in _t_hint or "MISCONCEPTION" in _t_hint):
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

        out_fname = f"{tag}_{safe_subj}_{safe_top}_v{cycle_num}_{ts_str}{out_ext}"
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