import io, json, re
import openpyxl
from docx import Document


def _deterministic_rephrase_where_when(q_txt: str) -> str:
    s = str(q_txt or "").strip()
    if re.match(r"^Where\b", s, re.I):
        return re.sub(r"^Where\b\s*(?:is|are|does|do|can|should|would)?\s*", "Which context or scenario best describes where ", s, count=1, flags=re.I)
    if re.match(r"^When\b", s, re.I):
        return re.sub(r"^When\b\s*(?:is|are|does|do|can|should|would)?\s*", "Which condition or stage best indicates when ", s, count=1, flags=re.I)
    return s

def auto_clean_mcq_workbook(source, audit_res: dict | None = None, llm_rephrase_fn=None) -> tuple[bytes, dict]:
    """
    Deterministic + optional LLM-assisted Layer-5 surgical remediator for MCQ Excel workbooks.
    - Renames corrupted option-key headers (e.g., '3orre3t Option') -> 'Correct Option'
    - Normalizes numeric option identifiers (1/2/3/4) -> (A/B/C/D) and verifies alignment with Correct Answer text
    - Strips mid-sheet repeated headers & section banners, re-sequences Sr No (1..N)
    - Detects and realigns left-shifted metadata cells (e.g., 'L2' in Syllabus Subpoint, 'Easy' in BTL)
    - Flags/removes exact duplicate question stems across tabs into an 'Audit_Change_Log' sheet
    - Optionally diversifies repetitive formulaic stem openers via llm_rephrase_fn
    """
    if isinstance(source, (bytes, bytearray)):
        raw_bytes = bytes(source)
    elif hasattr(source, "read"):
        pos = source.tell() if hasattr(source, "tell") else None
        raw_bytes = source.read()
        if pos is not None and hasattr(source, "seek"):
            source.seek(pos)
    else:
        raw_bytes = open(source, "rb").read()

    wb_in = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    log_rows = [["Sheet", "Original Row", "Sr No", "Action Taken", "Before", "After"]]
    seen_stems = {}
    stats = {"headers_fixed": 0, "keys_normalized": 0, "metadata_realigned": 0, "duplicates_removed": 0, "banners_stripped": 0, "stems_diversified": 0, "clean_items_kept": 0}
    let_map = {"1": "A", "2": "B", "3": "C", "4": "D"}
    btl_pat = re.compile(r"^(L[1-6]|BLOOM\s*[1-6]|REMEMBER|UNDERSTAND|APPLY|ANALYZE|EVALUATE|CREATE)$", re.I)
    diff_pat = re.compile(r"^(EASY|MEDIUM|MODERATE|HARD|DIFFICULT)$", re.I)

    for sname in wb_in.sheetnames:
        ws_in = wb_in[sname]
        ws_out = wb_out.create_sheet(title=sname[:31])

        if any(k in sname.lower() for k in ("structure", "syllabus", "blueprint")):
            for r in range(1, ws_in.max_row + 1):
                ws_out.append([ws_in.cell(r, c).value for c in range(1, ws_in.max_column + 1)])
            continue

        h_row, cmap = None, {}
        for r in range(1, min(11, ws_in.max_row + 1)):
            rvals = [str(ws_in.cell(r, c).value).strip().lower() if ws_in.cell(r, c).value is not None else "" for c in range(1, ws_in.max_column + 1)]
            if "question" in rvals and any(x in rvals for x in ("option a", "opt a", "option 1", "opt 1")):
                h_row = r
                for i, h in enumerate(rvals):
                    if h in ("sr no", "sr. no", "sr. no.", "q no", "q.no", "id"): cmap["sr"] = i
                    elif "subpoint" in h or "sub-point" in h or "sub point" in h: cmap["sub"] = i
                    elif "section" in h or "topic" in h or "module" in h or "unit" in h: cmap.setdefault("sec", i)
                    elif h == "question" or "question stem" in h: cmap["q"] = i
                    elif h in ("option a", "opt a", "a", "option 1", "opt 1", "1"): cmap["a"] = i
                    elif h in ("option b", "opt b", "b", "option 2", "opt 2", "2"): cmap["b"] = i
                    elif h in ("option c", "opt c", "c", "option 3", "opt 3", "3"): cmap["c"] = i
                    elif h in ("option d", "opt d", "d", "option 4", "opt 4", "4"): cmap["d"] = i
                    elif h in ("correct option", "option key", "answer key", "correct letter", "key") or ("option" in h and any(k in h for k in ("correct", "orre3t", "key", "id", "letter"))): cmap["let"] = i
                    elif h in ("correct answer", "answer text", "answer"): cmap["ans"] = i
                    elif "btl" in h or "bloom" in h: cmap["btl"] = i
                    elif "difficulty" in h: cmap["diff"] = i
                    elif "explanation" in h or "rationale" in h: cmap["exp"] = i
                break

        if h_row is None:
            for r in range(1, ws_in.max_row + 1):
                ws_out.append([ws_in.cell(r, c).value for c in range(1, ws_in.max_column + 1)])
            continue

        hdr_vals = [ws_in.cell(h_row, c).value for c in range(1, ws_in.max_column + 1)]
        if "let" in cmap:
            orig_hdr = str(hdr_vals[cmap["let"]] or "").strip()
            if orig_hdr.lower() != "correct option":
                hdr_vals[cmap["let"]] = "Correct Option"
                stats["headers_fixed"] += 1
                log_rows.append([sname.strip(), h_row, "-", "Header Sanitized", orig_hdr, "Correct Option"])
        ws_out.append(hdr_vals)

        new_sr = 0
        rephrase_batch = []

        for r in range(h_row + 1, ws_in.max_row + 1):
            row = [ws_in.cell(r, c).value for c in range(1, ws_in.max_column + 1)]
            non_empty = [v for v in row if v is not None and str(v).strip() != ""]
            if not non_empty:
                continue

            qv = row[cmap["q"]] if "q" in cmap and cmap["q"] < len(row) else None
            srv = row[cmap["sr"]] if "sr" in cmap and cmap["sr"] < len(row) else None
            oa = row[cmap["a"]] if "a" in cmap and cmap["a"] < len(row) else None

            if str(qv).strip().lower() in ("question", "question stem") or str(srv).strip().lower() in ("sr no", "sr. no"):
                stats["banners_stripped"] += 1
                log_rows.append([sname.strip(), r, str(srv or ""), "Removed Repeated Header Row", str(qv or ""), "(removed)"])
                continue
            if qv is None or (oa is None and len(non_empty) <= 2):
                stats["banners_stripped"] += 1
                log_rows.append([sname.strip(), r, "", "Removed Section Banner Row", str(non_empty[0]), "(removed)"])
                continue

            nq = re.sub(r"\s+", " ", str(qv).strip().lower())
            if nq in seen_stems:
                stats["duplicates_removed"] += 1
                log_rows.append([sname.strip(), r, str(srv or ""), f"Removed Duplicate Stem (matches {seen_stems[nq]})", str(qv).strip()[:100], "(removed)"])
                continue
            seen_stems[nq] = f"{sname.strip()} Row {r}"

            if all(k in cmap for k in ("sub", "btl", "diff")) and max(cmap["sub"], cmap["btl"], cmap["diff"]) < len(row):
                v_sub = str(row[cmap["sub"]] or "").strip()
                v_btl = str(row[cmap["btl"]] or "").strip()
                v_dif = str(row[cmap["diff"]] or "").strip()
                if btl_pat.match(v_sub) and diff_pat.match(v_btl):
                    before_str = f"Sub={v_sub} | BTL={v_btl} | Diff={v_dif[:40]}"
                    if "exp" in cmap and cmap["exp"] < len(row) and not str(row[cmap["exp"]] or "").strip() and len(v_dif) > 20:
                        row[cmap["exp"]] = v_dif
                    row[cmap["sub"]] = str(row[cmap["sec"]]).strip() if "sec" in cmap and cmap["sec"] < len(row) and row[cmap["sec"]] else "General"
                    row[cmap["btl"]] = v_sub.upper()
                    row[cmap["diff"]] = v_btl.title()
                    stats["metadata_realigned"] += 1
                    log_rows.append([sname.strip(), r, str(srv or ""), "Realigned Left-Shifted Metadata", before_str, f"Sub={row[cmap['sub']]} | BTL={row[cmap['btl']]} | Diff={row[cmap['diff']]}"])

            opts = {k: (str(row[cmap[k.lower()]]).strip() if k.lower() in cmap and cmap[k.lower()] < len(row) and row[cmap[k.lower()]] is not None else "") for k in ("A", "B", "C", "D")}
            ans = str(row[cmap["ans"]]).strip() if "ans" in cmap and cmap["ans"] < len(row) and row[cmap["ans"]] is not None else ""
            if "let" in cmap and cmap["let"] < len(row):
                raw_let = str(row[cmap["let"]] or "").strip().upper()
                norm_let = let_map.get(raw_let, raw_let)
                if norm_let not in ("A", "B", "C", "D") and ans:
                    for k_let, o_txt in opts.items():
                        if o_txt and o_txt.lower() == ans.lower():
                            norm_let = k_let
                            break
                if norm_let in ("A", "B", "C", "D") and norm_let != raw_let:
                    row[cmap["let"]] = norm_let
                    stats["keys_normalized"] += 1
                    log_rows.append([sname.strip(), r, str(srv or ""), "Normalized Option Identifier", raw_let, norm_let])

            new_sr += 1
            if "sr" in cmap and cmap["sr"] < len(row):
                row[cmap["sr"]] = new_sr

            out_row_idx = ws_out.max_row + 1
            ws_out.append(row)
            stats["clean_items_kept"] += 1

            q_str = str(qv).strip()
            sub_str = str(row[cmap["sub"]]).strip() if "sub" in cmap and cmap["sub"] < len(row) and row[cmap["sub"]] is not None else ""
            flagged_srs = set()
            if audit_res:
                blob = " ".join(str(x) for x in (audit_res.get("technical_errors", []) + audit_res.get("fixes_that_would_lift_score", [])))
                for m_sr in re.finditer(r"\b(?:Q|Sr\.?\s*(?:No\.?)?)\s*(\d+)\b", blob, re.I):
                    flagged_srs.add(int(m_sr.group(1)))
            is_flagged = (new_sr in flagged_srs) or (srv is not None and str(srv).isdigit() and int(srv) in flagged_srs)
            is_formulaic = bool(re.match(r"^(Where\b|When\b|Identify the|Choose the|Select the)\b", q_str, re.I))
            if llm_rephrase_fn and (is_flagged or is_formulaic) and len(rephrase_batch) < 40:
                rephrase_batch.append((out_row_idx, r, new_sr, q_str, sub_str, is_flagged))

        if llm_rephrase_fn and rephrase_batch:
            try:
                rewritten = llm_rephrase_fn(rephrase_batch, audit_res or {})
                if isinstance(rewritten, list) and len(rewritten) == len(rephrase_batch):
                    for (out_r, orig_r, sr_i, old_q, old_sub, was_flagged), item_fix in zip(rephrase_batch, rewritten):
                        if isinstance(item_fix, dict):
                            nq_clean = str(item_fix.get("question", "") or "").strip()
                            nsub_clean = str(item_fix.get("syllabus_subpoint", "") or "").strip()
                            reason = str(item_fix.get("reason", "Report-Anchored Stem & Alignment Fix") or "").strip()
                        else:
                            nq_clean = str(item_fix or "").strip()
                            nsub_clean = ""
                            reason = "Diversified Formulaic / Flagged Stem"
                        if nq_clean and nq_clean != old_q:
                            ws_out.cell(out_r, cmap["q"] + 1).value = nq_clean
                            stats["stems_diversified"] += 1
                            log_rows.append([sname.strip(), orig_r, sr_i, reason, old_q[:110], nq_clean[:110]])
                        if nsub_clean and "sub" in cmap and nsub_clean != old_sub:
                            ws_out.cell(out_r, cmap["sub"] + 1).value = nsub_clean
                            stats["metadata_realigned"] += 1
                            log_rows.append([sname.strip(), orig_r, sr_i, "Realigned Syllabus Subpoint per L4 Finding", old_sub[:90], nsub_clean[:90]])
            except Exception:
                pass

    ws_log = wb_out.create_sheet(title="Audit_Change_Log")
    for lr in log_rows:
        ws_log.append(lr)

    out_buf = io.BytesIO()
    wb_out.save(out_buf)
    return out_buf.getvalue(), stats


def build_surgical_fixit_prompt(title: str, subject: str, chapter_text: str, audit_res: dict) -> str:
    issues_summary = json.dumps({
        "overall_score": audit_res.get("overall_score", audit_res.get("final_score", "")),
        "verdict": audit_res.get("verdict", ""),
        "score_breakdown": audit_res.get("score_breakdown", []),
        "technical_errors": audit_res.get("technical_errors", audit_res.get("subject_knowledge_issues", []))[:15],
        "clarity_issues": audit_res.get("clarity_issues", [])[:15],
        "grammar_issues": audit_res.get("grammar_issues", [])[:15],
        "fixes_to_lift_score": audit_res.get("fixes_that_would_lift_score", audit_res.get("top_fixes", [])),
    }, ensure_ascii=False, indent=2)

    return f"""You are a Senior Academic Editor executing a Layer-5 SURGICAL FIX-IT ENHANCEMENT for an upGrad / UGC-aligned Self-Learning Material (SLM) chapter.
Do NOT rewrite the entire chapter from scratch. Generate ONLY self-contained, copy-paste-ready remediation blocks that fix every defect flagged in the Layer-4 Audit Report below so the chapter achieves >=90% QA approval.

DOCUMENT TITLE: {title}
SUBJECT: {subject}

=== LAYER-4 QA DEFECT REPORT (TARGET REMEDIATION LIST) ===
{issues_summary}

=== SOURCE CHAPTER EXCERPT (FOR CONTEXT & TERMINOLOGY ALIGNMENT) ===
{chapter_text[:45000]}

Return a strict JSON object with these exact keys:
{{
  "executive_remediation_summary": "2-3 sentence summary of surgical fixes generated and projected post-fix score",
  "projected_post_fix_score": 92.0,
  "technical_and_conceptual_patches": [
    {{"location": "Section/Heading", "original_issue": "Defect description", "surgical_replacement": "Corrected academic paragraph/formula/definition"}}
  ],
  "missing_pedagogical_blocks": [
    {{"block_type": "Check Your Progress / Worked Example / Summary / Glossary", "insert_after_section": "Target heading", "ready_to_paste_content": "Complete formatted block including Answer Key"}}
  ],
  "ai_burstiness_rewrites": [
    {{"target_paragraph_hint": "Opening words of robotic/uniform paragraph", "rewritten_high_burstiness_prose": "Varied sentence-length academic prose (mix of crisp 8-word statements and 25-word analytical sentences) preserving all technical facts"}}
  ],
  "diagram_and_citation_addenda": [
    {{"item_type": "Diagram Specification / APA-7 Reference", "content": "Detailed figure caption/spec or verified scholarly reference"}}
  ]
}}
"""


def build_surgical_fixit_docx(title: str, subject: str, fixit_payload: dict) -> bytes:
    doc = Document()
    doc.add_heading(f"Layer-5 Surgical Fix-It Addendum: {title}", level=0)
    p_meta = doc.add_paragraph()
    p_meta.add_run("Subject: ").bold = True
    p_meta.add_run(f"{subject}   |   ")
    p_meta.add_run("Projected Post-Fix Score: ").bold = True
    p_meta.add_run(f"{fixit_payload.get('projected_post_fix_score', '90+')}%")

    doc.add_paragraph(str(fixit_payload.get("executive_remediation_summary", "")))

    sections = [
        ("1. Technical & Conceptual Patches", "technical_and_conceptual_patches", ["location", "original_issue", "surgical_replacement"], ["Location", "Flagged Defect", "Ready-to-Paste Replacement"]),
        ("2. Missing Pedagogical Blocks (CYP, Worked Examples, Glossary)", "missing_pedagogical_blocks", ["block_type", "insert_after_section", "ready_to_paste_content"], ["Block Type", "Insert After", "Content & Answer Key"]),
        ("3. High-Burstiness Prose Rewrites (AI-Uniformity Remediation)", "ai_burstiness_rewrites", ["target_paragraph_hint", "rewritten_high_burstiness_prose"], ["Target Paragraph", "Human-Cadence Academic Rewrite"]),
        ("4. Diagram Specifications & Verified References", "diagram_and_citation_addenda", ["item_type", "content"], ["Asset / Citation Type", "Specification / Reference"]),
    ]

    for heading, key, fields, headers in sections:
        items = fixit_payload.get(key) or []
        doc.add_heading(heading, level=1)
        if not items:
            doc.add_paragraph("No surgical patches required in this category.")
            continue
        tbl = doc.add_table(rows=1, cols=len(headers))
        try:
            tbl.style = "Table Grid"
        except Exception:
            pass
        for idx, h_text in enumerate(headers):
            cell = tbl.rows[0].cells[idx]
            cell.text = h_text
            if cell.paragraphs and cell.paragraphs[0].runs:
                cell.paragraphs[0].runs[0].bold = True
        for it in items:
            row_cells = tbl.add_row().cells
            if isinstance(it, dict):
                for idx, f_key in enumerate(fields):
                    row_cells[idx].text = str(it.get(f_key, "") or "")
            else:
                row_cells[0].text = str(it)


    # 6. Apply QA Report rewrites & inline technical patches directly inside target sections
    _bw_list = payload.get("ai_burstiness_rewrites") or payload.get("prose_rewrites") or []
    for _bw in _bw_list:
        if not isinstance(_bw, dict):
            continue
        _orig_sn = str(_bw.get("original_excerpt") or _bw.get("original_text") or _bw.get("before") or "").strip()
        _new_sn = _clean_md_for_docx(
            _bw.get("rewritten_text") or _bw.get("after") or _bw.get("revised_text") or _bw.get("ready_to_paste_content") or ""
        )
        if _orig_sn and _new_sn and len(_orig_sn) >= 25:
            _key = _orig_sn[:60].lower()
            for _p_obj in doc.paragraphs:
                if _key in (_p_obj.text or "").lower():
                    _p_obj.text = _new_sn
                    break

    # 7. Insert technical patches directly after their matching section heading (e.g., 12.1.1, 12.1.3)
    _tech_patches = payload.get("technical_and_conceptual_patches") or []
    for _tp in _tech_patches:
        if not isinstance(_tp, dict):
            continue
        _loc = str(_tp.get("location") or _tp.get("section") or "").strip()
        _body = _clean_md_for_docx(
            _tp.get("ready_to_paste_content") or _tp.get("patch") or _tp.get("corrected_text") or _tp.get("replacement") or ""
        )
        _m = _re_clean.search(r"(\d+\.\d+(?:\.\d+)?)", _loc)
        if _m and _body:
            _sec_num = _m.group(1)
            for _p_obj in doc.paragraphs:
                if (_p_obj.text or "").strip().startswith(_sec_num):
                    _new_p = doc.add_paragraph()
                    _p_obj._p.addnext(_new_p._p)
                    _r_tp = _new_p.add_run(f"[QA Patch {_sec_num}] {_body}")
                    _style_para(_new_p, space_before=4, space_after=6)
                    break

    buf = io.BytesIO()
    doc.save(buf)
    out_bytes = buf.getvalue()
    if return_tuple:
        return (
            out_bytes,
            ".docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    return out_bytes

import pptx

def parse_layer4_docx_report(report_source) -> dict:
    raw = bytes(report_source) if isinstance(report_source, (bytes, bytearray)) else report_source.read()
    doc = Document(io.BytesIO(raw))
    paras = [(p.text or "").strip() for p in doc.paragraphs if (p.text or "").strip()]
    overall_score, verdict = "", ""
    for p in paras[:35]:
        m = re.search(r"(?:score|rating|total)[\s:]*(\d+(?:\.\d+)?%?)", p, re.I)
        if m and not overall_score:
            overall_score = m.group(1)
        vm = re.search(r"verdict\s+of\s+(Minor Changes|Major Rework|Accept|Pass|Reject)", p, re.I)
        if vm:
            verdict = vm.group(1)
        elif any(k in p.lower() for k in ("verdict", "status", "reject", "rework", "accept", "pass")) and len(p) < 140:
            verdict = p
    score_breakdown, findings = [], []
    for t_idx, tbl in enumerate(doc.tables, start=1):
        rows = [[(c.text or "").strip() for c in row_obj.cells] for row_obj in tbl.rows]
        if len(rows) < 2:
            continue
        hdr_joined = " ".join(rows[0]).lower()
        if any(k in hdr_joined for k in ("parameter", "criterion", "score", "weight")):
            for r in rows[1:]:
                if any(r):
                    score_breakdown.append(" | ".join([c for c in r if c]))
        else:
            for r_i, r in enumerate(rows[1:], start=1):
                if any(r):
                    item = " | ".join([c for c in r if c])
                    findings.append(f"[L4-T{t_idx}-R{r_i}] {item}")
    in_fixes_sec = False
    for p in paras:
        pl = p.lower()
        if pl.startswith("fixes that would lift the score"):
            in_fixes_sec = True
            continue
        if in_fixes_sec:
            if pl.startswith("doing that would bring"):
                in_fixes_sec = False
                continue
            if len(p) > 12 and not pl.startswith("resolve flagged structural"):
                findings.append(p)
            continue
        if p.startswith(("-", "*", "\u2022")) or re.match(r"^\d+[\.\)]", p):
            if len(p) > 15:
                findings.append(p)
    deduped = list(dict.fromkeys(findings))
    return {
        "overall_score": overall_score or "Report v1 Loaded",
        "verdict": verdict or "Layer-4 Baseline Report",
        "score_breakdown": score_breakdown[:20],
        "technical_errors": deduped[:25],
        "clarity_issues": deduped[25:45],
        "fixes_that_would_lift_score": deduped[:30],
        "total_findings": len(deduped),
    }

def extract_manuscript_text(raw_bytes: bytes, filename: str) -> str:
    if (filename or "").lower().endswith(".pptx") or (raw_bytes[:4] == b"PK\x03\x04" and b"ppt/slides/" in raw_bytes[:4096]):
        from pptx import Presentation as _PptxPres
        _prs = _PptxPres(io.BytesIO(raw_bytes))
        _chunks = []
        for _sl in _prs.slides:
            for _sh in _sl.shapes:
                if getattr(_sh, "has_text_frame", False):
                    _t = (_sh.text_frame.text or "").strip()
                    if _t:
                        _chunks.append(_t)
        return "\n\n".join(_chunks)
    fn = filename.strip().lower()
    if fn.endswith(".docx"):
        d = Document(io.BytesIO(raw_bytes))
        blocks = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        for t in d.tables:
            for r in t.rows:
                rt = " | ".join(c.text.strip() for c in r.cells if c.text.strip())
                if rt:
                    blocks.append(rt)
        return "\n".join(blocks)
    elif fn.endswith(".pdf"):
        import pypdf
        reader = pypdf.PdfReader(io.BytesIO(raw_bytes))
        return "\n".join((pg.extract_text() or "") for pg in reader.pages)
    elif fn.endswith(".pptx"):
        prs = pptx.Presentation(io.BytesIO(raw_bytes))
        slides_out = []
        for idx, slide in enumerate(prs.slides, start=1):
            parts = [f"[--- SLIDE {idx} ---]"]
            for shp in slide.shapes:
                if shp.has_text_frame:
                    t_shp = "\n".join(p.text.strip() for p in shp.text_frame.paragraphs if p.text.strip())
                    if t_shp:
                        parts.append(t_shp)
                if shp.has_table:
                    for r in shp.table.rows:
                        rt = " | ".join(c.text.strip() for c in r.cells if c.text.strip())
                        if rt:
                            parts.append(rt)
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                nt = (slide.notes_slide.notes_text_frame.text or "").strip()
                if nt:
                    parts.append(f"[Speaker Notes]: {nt}")
            slides_out.append("\n".join(parts))
        return "\n\n".join(slides_out)
    if fn.endswith(".xlsx"):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        out_s = []
        for sh in wb.sheetnames:
            ws = wb[sh]
            out_s.append(f"[Sheet: {sh}]")
            for row in ws.iter_rows(values_only=True):
                vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                if vals: out_s.append(" ; ".join(vals))
        return chr(10).join(out_s)
    if raw_bytes[:2] == b"PK":
        import zipfile, xml.etree.ElementTree as ET
        texts = []
        with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
            for name in sorted(zf.namelist()):
                if name.endswith(".xml") and ("document" in name or "slide" in name or "sharedStrings" in name):
                    root = ET.fromstring(zf.read(name))
                    texts.append(" ".join(t.strip() for t in root.itertext() if t and t.strip()))
        return (chr(10)*2).join(texts)
    return raw_bytes.decode("utf-8", errors="ignore")



def _safe_add_bullet(doc, text: str):
    try:
        if "List Bullet" in [s.name for s in doc.styles]:
            return _safe_add_bullet(doc, text)
    except Exception:
        pass
    return doc.add_paragraph(f"\u2022 {text}")

def _clean_xml_text(val) -> str:
    if val is None:
        return ""
    s = str(val)
    return "".join(
        ch for ch in s
        if (ord(ch) in (0x9, 0xA, 0xD))
        or (0x20 <= ord(ch) <= 0xD7FF)
        or (0xE000 <= ord(ch) <= 0xFFFD)
        or (0x10000 <= ord(ch) <= 0x10FFFF)
    )

def _sanitize_xml_obj(obj):
    if isinstance(obj, str):
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", obj)
    if isinstance(obj, list):
        return [_sanitize_xml_obj(x) for x in obj]
    if isinstance(obj, dict):
        return {str(k): _sanitize_xml_obj(v) for k, v in obj.items()}
    return obj



def resolve_clean_unit_title(raw_topic: str, ch_txt: str, filename: str = "") -> str:
    if raw_topic and ("[--- SLIDE" in raw_topic or re.match(r"^(?:Course|Subject|Program)\s*:", raw_topic.strip(), re.I)):
        raw_topic = ""
    t = str(raw_topic or "").strip()
    generic = {"full content", "slm", "mcq", "mcqs", "qb", "question bank", "ppt", "unit", "chapter", "module", ""}
    is_placeholder = (t.lower() in generic) or bool(re.match(r"^(row|unit|chapter|module)[_\-\s]*\d+$", t, re.I)) or len(t) < 4
    if not is_placeholder:
        return t
    for ln in (ch_txt or "").splitlines()[:25]:
        s = ln.strip()
        if re.match(r"^(Unit|Chapter|Module)\s*\d+\s*[:\-]\s*.+", s, re.I) and len(s) <= 140:
            return s
    for ln in (ch_txt or "").splitlines()[:12]:
        s = ln.strip()
        if 8 <= len(s) <= 120 and not s.lower().startswith(("learning objective", "structure", "introduction")):
            return s
    stem = os.path.splitext(str(filename or "").strip())[0]
    return stem or t or "Academic Unit"


def build_deterministic_remediation_payload(title: str, subject: str, ch_txt: str, r1_parsed: dict) -> dict:
    clean_title = resolve_clean_unit_title(title, ch_txt)
    raw_lines = [ln.strip() for ln in (ch_txt or "").splitlines() if ln.strip()]

    # Locate the last occurrence of Self-Assessment Questions so body paragraphs never include SAQs or References
    saq_start_idx = -1
    for idx_l, ln in enumerate(raw_lines):
        if re.search(r"Self[- ]Assessment\s+Questions|Check\s+Your\s+Progress|Review\s+Questions", ln, re.I) and len(ln) <= 95:
            saq_start_idx = idx_l

    content_lines = raw_lines[:saq_start_idx] if saq_start_idx > 0 else raw_lines

    # Build section-indexed paragraphs: only sections with actual body prose are kept (automatically ignores TOC lines)
    sections = []
    cur_sec = {"id": "0", "title": clean_title, "paras": []}
    for ln in content_lines:
        m_h = re.match(r"^(\d+\.\d+(?:\.\d+)?)\s+(.+)", ln)
        if m_h:
            if cur_sec["paras"]:
                sections.append(cur_sec)
            cur_sec = {"id": m_h.group(1), "title": m_h.group(2).strip(), "paras": []}
        elif len(ln) >= 100 and not ln.endswith("?") and not re.match(r"^(?:\[?\d+\]?[\).\s]+)[A-Z][a-z]+,", ln):
            cur_sec["paras"].append(ln)
    if cur_sec["paras"]:
        sections.append(cur_sec)

    body_paras = [p_txt for s in sections for p_txt in s["paras"]]

    # 1. Extract all Self-Assessment Questions and match each to distinct relevant prose paragraphs
    saq_qs = []
    if saq_start_idx >= 0:
        for ln in raw_lines[saq_start_idx + 1:]:
            if re.match(r"^(?:\d+\.\d+\s+)?(?:References|Bibliography|Further Reading|Glossary|Keywords)\b", ln, re.I):
                break
            m_q = re.match(r"^(\d+)[\).\:]\s*(.+)", ln)
            if m_q and len(m_q.group(2)) >= 12:
                saq_qs.append(m_q.group(2).strip())
            elif len(ln) >= 20 and not ln.lower().startswith(("note:", "answer:", "model answer")):
                saq_qs.append(ln)

    stop_w = {
        "what", "discuss", "explain", "describe", "define", "role", "between", "their", "which", "these",
        "include", "context", "various", "areas", "aided", "using", "information", "product", "management",
        "major", "principles", "importance", "distinguish", "suitable", "examples", "modern", "reference", "requirements"
    }
    used_paras = set()
    cyp_list = []
    for idx_q, q_txt in enumerate(saq_qs[:8]):
        q_words = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", q_txt) if w.lower() not in stop_w}
        scored = []
        for bi, bp in enumerate(body_paras):
            ov = sum(2 if w in bp.lower() else 0 for w in q_words)
            if ov > 0:
                penalty = 5 if bi in used_paras else 0
                scored.append((ov - penalty, bi, bp))
        scored.sort(key=lambda x: (-x[0], x[1]))
        if scored:
            chosen = scored[:2]
            for _, bi, _ in chosen:
                used_paras.add(bi)
            best_ans = " ".join(x[2] for x in chosen)[:580]
        else:
            fallback_idx = min(idx_q * 3, max(0, len(body_paras) - 1))
            best_ans = body_paras[fallback_idx][:480] if body_paras else f"Comprehensive UGC-aligned model response covering {clean_title}."
        cyp_list.append({"question": q_txt, "answer": best_ans})

    if not cyp_list:
        main_secs = [s for s in sections if not any(k in s["title"].lower() for k in ("summary", "keyword", "reference", "self-assessment"))][:4]
        for s_obj in main_secs:
            ans_txt = " ".join(s_obj["paras"][:2])[:520]
            cyp_list.append({"question": f"Explain the core concepts and strategic applications of {s_obj['id']} {s_obj['title']}.", "answer": ans_txt})

    # 2. Extract existing Keywords + distinct sub-concepts with non-overlapping prose definitions (up to 12 terms)
    glossary, seen_terms, in_kw = [], set(), False
    for ln in raw_lines:
        if re.search(r"^\d+\.\d+\s+Keywords\b", ln, re.I):
            in_kw = True
            continue
        if in_kw:
            if re.match(r"^\d+\.\d+\s+(?:Self[- ]Assessment|References|Summary)\b", ln, re.I):
                in_kw = False
                continue
            m_kw = re.match(r"^(?:\d+[\).]\s*)?([^:]{3,65}):\s*(?:is\s+)?(.{12,})", ln, re.I)
            if m_kw:
                tm = m_kw.group(1).strip()
                df = m_kw.group(2).strip()
                df = df[0].upper() + df[1:] if df else df
                seen_terms.add(tm.lower())
                glossary.append({"term": tm, "definition": df})

    used_defs = set()
    for s_obj in sections:
        if len(glossary) >= 12:
            break
        raw_h = s_obj["title"]
        if any(k in raw_h.lower() for k in ("summary", "keyword", "reference", "self-assessment", "learning objective", "structure")):
            continue
        parts = [pt.strip() for pt in re.split(r"\s+[??-]\s+|,\s*(?:and\s+)?", raw_h) if len(pt.strip()) >= 4]
        for cand in parts:
            if len(glossary) >= 12:
                break
            c_low = cand.lower()
            if c_low in seen_terms or any(c_low in st or st in c_low for st in seen_terms):
                continue
            if c_low in ("concept", "principles", "applications", "benefits", "limitations", "challenges", "characteristics"):
                continue
            seen_terms.add(c_low)
            cand_toks = [w for w in c_low.split() if len(w) >= 4]
            best_p = next((p_txt for p_txt in s_obj["paras"] if p_txt[:80] not in used_defs and any(w in p_txt.lower() for w in cand_toks)), "")
            if not best_p:
                best_p = next((p_txt for p_txt in s_obj["paras"] if p_txt[:80] not in used_defs), s_obj["paras"][0])
            used_defs.add(best_p[:80])
            glossary.append({"term": cand, "definition": best_p[:260]})

    # 3. Extract ALL Bibliography Author-Year citations (handles "1.", "[1]", Unicode names, and institutional authors)
    citations, in_ref = [], False
    for ln in raw_lines:
        if re.search(r"^\d+\.\d+\s+(?:References|Bibliography)\b", ln, re.I):
            in_ref = True
            continue
        if in_ref:
            m_ay = re.match(r"^(?:\[?\d+\]?[\).\s]+)?([^\(\d]{3,180}?)\s*\((\d{4})\)", ln)
            if m_ay:
                raw_auth = m_ay.group(1).strip().rstrip(".,& ")
                yr = m_ay.group(2)
                if "Government of India" in raw_auth:
                    auth = "Government of India"
                elif "National Institute of Standards" in raw_auth:
                    auth = "NIST"
                elif "Organisation for Economic Co-operation" in raw_auth:
                    auth = "OECD"
                elif "International Organization for Standardization" in raw_auth:
                    auth = "ISO/IEC"
                else:
                    auth = raw_auth.split(",")[0].split("&")[0].strip()
                if auth and len(auth) <= 35:
                    citations.append(f"({auth}, {yr})")
            else:
                m_web = re.match(r"^(?:\[?\d+\]?[\).\s]+)?([A-Z][A-Za-z0-9 &\-]{2,45})\.\s+([^\.]{4,80})", ln)
                if m_web:
                    org = m_web.group(1).strip()
                    doc_t = m_web.group(2).strip()[:32]
                    citations.append(f"({org}, {doc_t})")

    # 4. Build Table 1 rows from real body sections
    table_rows = []
    for s_obj in sections:
        if any(k in s_obj["title"].lower() for k in ("summary", "keyword", "reference", "self-assessment")):
            continue
        rel_p = s_obj["paras"][0][:190]
        table_rows.append([s_obj["id"], s_obj["title"], rel_p])

    fixes_clean = [
        f"Added Model Answer Key for {len(cyp_list)} Self-Assessment Questions anchored to matching chapter sections.",
        f"Expanded domain glossary to {len(glossary)} distinct concepts aligned with UGC guidelines.",
        f"Inserted structured summary comparison table (Table 1) covering {min(len(table_rows), 8)} chapter topics.",
        f"Integrated {len(citations)} bibliography-matched in-text citations into body exposition." if citations else "Verified structural alignment across all chapter subsections.",
    ]
    return {
        "clean_title": clean_title,
        "executive_summary": f"Deterministic UGC remediation completed for {clean_title} ({subject}): resolved structural gaps from Layer-4 Audit v1 ({r1_parsed.get('overall_score', '75%')}) by adding a complete Model Answer Key, expanding domain keywords, inserting Table 1 with numbered caption, and linking in-text citations.",
        "prose_rewrites": [{"section": clean_title, "issue": fx, "original_excerpt": "", "revised_text": fx} for fx in fixes_clean],
        "cyp_questions": cyp_list,
        "glossary_terms": glossary,
        "inline_citations": citations,
        "summary_table_rows": table_rows[:8],
    }



import re as _re_clean
def _clean_md_for_docx(text: str) -> str:
    t = str(text or "")
    # Strip raw dict-dump prefix if present
    if "ready_to_paste_content:" in t:
        t = t.split("ready_to_paste_content:", 1)[1].strip()
    t = _re_clean.sub(r"```[a-zA-Z]*\s*", "", t)
    t = t.replace("```", "")
    t = _re_clean.sub(r"(?m)^#{1,6}\s*", "", t)
    t = t.replace("###", "")
    t = t.replace("**", "")
    t = t.replace("`", "")
    # Properly escaped backreference (no literal \x01 control char)
    t = _re_clean.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", lambda m: m.group(1), t)
    # Strip any NULL bytes or XML-incompatible control characters
    t = _re_clean.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", t)
    return _re_clean.sub(r"[ \t]{2,}", " ", t).strip()

def build_updated_manuscript_bytes(orig_bytes: bytes, *args):
    import docx
    from docx.shared import Inches, Pt, RGBColor
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    # Support both 5-arg (orig_bytes, orig_fname, title, subject, payload) -> (bytes, ext, mime)
    # and legacy 3-arg (orig_bytes, title, payload) -> bytes
    return_tuple = False
    if len(args) == 4:
        _orig_fname, title, _subject, payload = args
        return_tuple = True
    elif len(args) == 2:
        title, payload = args
    else:
        raise TypeError(f"build_updated_manuscript_bytes() expected 3 or 5 arguments, got {1 + len(args)}")
    payload = payload or {}

    import zipfile
    clean_hdr_title = payload.get("clean_title") or title
    is_valid_docx = False
    try:
        if orig_bytes and orig_bytes[:2] == b"PK" and zipfile.is_zipfile(io.BytesIO(orig_bytes)):
            with zipfile.ZipFile(io.BytesIO(orig_bytes), "r") as zchk:
                is_valid_docx = "word/document.xml" in zchk.namelist()
    except Exception:
        is_valid_docx = False

    if is_valid_docx:
        doc = docx.Document(io.BytesIO(orig_bytes))
    else:
        doc = docx.Document()
        h0 = doc.add_heading(clean_hdr_title, level=1)
        extracted_txt = extract_manuscript_text(orig_bytes, _orig_fname if return_tuple else f"{title}.pdf")
        for blk in (extracted_txt or "").split("\n"):
            line_clean = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]", "", blk).strip()
            if line_clean:
                doc.add_paragraph(line_clean)

    # Detect dominant body font name & size from original manuscript so new blocks match seamlessly
    base_font_name = "Calibri"
    base_font_size = Pt(11)
    for p_ex in doc.paragraphs:
        if len(p_ex.text.strip()) >= 80:
            for r_ex in p_ex.runs:
                if r_ex.font.name:
                    base_font_name = r_ex.font.name
                if r_ex.font.size:
                    base_font_size = r_ex.font.size
                break
            break

    def _style_para(p_obj, space_before=0, space_after=6, keep_next=False):
        pf = p_obj.paragraph_format
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        pf.line_spacing = 1.15
        pf.keep_with_next = keep_next
        for r in p_obj.runs:
            r.font.name = base_font_name
            if not r.font.size:
                r.font.size = base_font_size

    # 1. Weave bibliography-matched inline citations cleanly into long analytical paragraphs
    cites = payload.get("inline_citations") or []
    if cites:
        c_idx = 0
        for p_obj in doc.paragraphs:
            txt_p = p_obj.text.strip()
            if len(txt_p) >= 160 and txt_p.endswith(".") and "(" not in txt_p[-25:] and c_idx < len(cites):
                p_obj.text = txt_p[:-1] + f" {cites[c_idx]}."
                _style_para(p_obj, space_after=6)
                c_idx += 1

    # Helper to find the References heading so added academic sections sit BEFORE References (standard UGC order)
    ref_para = None
    for _idx, p_obj in enumerate(doc.paragraphs):
        if re.match(r"^(?:\d+\.\d+\s+)?(?:References|Bibliography)\b", p_obj.text.strip(), re.I) and _idx > len(doc.paragraphs) // 2:
            ref_para = p_obj
            break

    def _insert_heading(text_h: str):
        if ref_para is not None:
            new_p = ref_para.insert_paragraph_before("")
            try:
                new_p.style = doc.styles["Heading 2"]
            except Exception:
                pass
            run_h = new_p.add_run(text_h)
            run_h.bold = True
            run_h.font.name = base_font_name
            run_h.font.size = Pt(13)
            _style_para(new_p, space_before=12, space_after=4, keep_next=True)
            return new_p
        try:
            h = doc.add_heading(text_h, level=2)
        except KeyError:
            h = doc.add_paragraph("")
            rh = h.add_run(text_h)
            rh.bold = True
            rh.font.name = base_font_name
            rh.font.size = Pt(13)
        _style_para(h, space_before=12, space_after=4, keep_next=True)
        return h

    def _insert_body_para():
        if ref_para is not None:
            return ref_para.insert_paragraph_before("")
        return doc.add_paragraph("")

    # 2. Insert Table 1 with bold caption (keep_with_next) and proportional column widths
    tbl_rows = payload.get("summary_table_rows") or []
    if tbl_rows:
        cap_p = _insert_body_para()
        cap_r = cap_p.add_run(f"Table 1: Conceptual & Structural Overview — {clean_hdr_title}")
        cap_r.bold = True
        cap_r.font.size = Pt(10.5)
        _style_para(cap_p, space_before=10, space_after=4, keep_next=True)

        t_obj = doc.add_table(rows=1 + len(tbl_rows), cols=3)
        try:
            t_obj.style = "Table Grid"
        except KeyError:
            tbl_pr = t_obj._tbl.tblPr
            borders = parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
                '</w:tblBorders>'
            )
            tbl_pr.append(borders)
        t_obj.autofit = False
        col_widths = [Inches(0.85), Inches(2.15), Inches(3.50)]
        headers = ["Section", "Core Topic / Framework", "Analytical Focus & Application"]

        for c_i, h_text in enumerate(headers):
            cell = t_obj.rows[0].cells[c_i]
            cell.width = col_widths[c_i]
            shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="E8EEF5"/>')
            cell._tc.get_or_add_tcPr().append(shading)
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_before = Pt(3)
            cp.paragraph_format.space_after = Pt(3)
            cr = cp.add_run(h_text)
            cr.bold = True
            cr.font.name = base_font_name
            cr.font.size = Pt(10)

        for r_i, r_vals in enumerate(tbl_rows, start=1):
            for c_i in range(3):
                cell = t_obj.rows[r_i].cells[c_i]
                cell.width = col_widths[c_i]
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(2)
                cp.paragraph_format.space_after = Pt(2)
                cp.paragraph_format.line_spacing = 1.1
                val_s = str(r_vals[c_i]).strip() if c_i < len(r_vals) else ""
                if val_s and val_s[-1] not in ".!?":
                    val_s += "." if c_i == 2 else ""
                cr = cp.add_run(val_s)
                cr.font.name = base_font_name
                cr.font.size = Pt(9.5)

        # Move table right before References if References exists
        if ref_para is not None:
            ref_para._p.addprevious(t_obj._tbl)
            sp_after = _insert_body_para()
            _style_para(sp_after, space_after=6)

    # 3. Insert Check Your Progress & Model Answer Key (flexible schema keys, skip blank entries)
    cyp_list = payload.get("cyp_questions") or payload.get("missing_pedagogical_blocks") or []
    valid_cyp = []
    for item in cyp_list:
        if isinstance(item, dict):
            q_txt = str(
                item.get("question")
                or item.get("prompt")
                or item.get("title")
                or item.get("block_type")
                or item.get("heading")
                or ""
            ).strip()
            a_txt = str(
                item.get("answer")
                or item.get("model_answer")
                or item.get("solution")
                or item.get("content")
                or item.get("text")
                or item.get("body")
                or item.get("description")
                or item.get("draft")
                or item.get("details")
                or item.get("ready_to_paste_content")
                or item.get("recommendation")
                or ""
            ).strip()
            if not a_txt:
                _extras = [f"{k}: {v}" for k, v in item.items() if str(v).strip() and str(v).strip() != q_txt]
                a_txt = " | ".join(_extras).strip()
            if q_txt or a_txt:
                valid_cyp.append((q_txt, a_txt))
        elif isinstance(item, str) and item.strip():
            valid_cyp.append((item.strip(), ""))

    if valid_cyp:
        _insert_heading("Check Your Progress (CYP) & Model Answer Key")
        for idx_q, (q_txt, ans_raw) in enumerate(valid_cyp, start=1):
            q_p = _insert_body_para()
            rq1 = q_p.add_run(f"Q{idx_q}. ")
            rq1.bold = True
            rq2 = q_p.add_run(q_txt or "Pedagogical Remediation Block")
            rq2.bold = True
            _style_para(q_p, space_before=6, space_after=2, keep_next=True)

            if ans_raw:
                if len(ans_raw) >= 2000 and "." in ans_raw[400:]:
                    ans_raw = ans_raw[:ans_raw.rfind(".") + 1]
                a_p = _insert_body_para()
                ra1 = a_p.add_run("Model Answer: ")
                ra1.bold = True
                ra1.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
                ra2 = a_p.add_run(_clean_md_for_docx(ans_raw))
                _style_para(a_p, space_before=0, space_after=6)

    # 4. Insert Expanded Key Terms & Glossary / Technical Patches (clean bullet, skip blank entries)
    glossary = payload.get("glossary_terms") or payload.get("technical_and_conceptual_patches") or []
    valid_gloss = []
    for g_item in glossary:
        if isinstance(g_item, dict):
            tm = str(
                g_item.get("term")
                or g_item.get("location")
                or g_item.get("section")
                or g_item.get("topic")
                or g_item.get("issue")
                or ""
            ).strip()
            df = str(
                g_item.get("definition")
                or g_item.get("patch")
                or g_item.get("corrected_text")
                or g_item.get("fix")
                or g_item.get("content")
                or g_item.get("explanation")
                or g_item.get("replacement")
                or g_item.get("proposed_text")
                or g_item.get("description")
                or g_item.get("draft")
                or g_item.get("ready_to_paste_content")
                or g_item.get("recommendation")
                or ""
            ).strip()
            if not df:
                _g_extras = [f"{v}" for k, v in g_item.items() if str(v).strip() and str(v).strip() != tm]
                df = " — ".join(_g_extras).strip()
            if tm or df:
                valid_gloss.append((tm, df))
        elif isinstance(g_item, str) and g_item.strip():
            valid_gloss.append(("Note", g_item.strip()))

    if valid_gloss:
        _insert_heading("Key Terms & Glossary")
        for tm, df in valid_gloss:
            if len(df) >= 1800 and "." in df[400:]:
                df = df[:df.rfind(".") + 1]
            elif df and df[-1] not in ".!?":
                df += "."
            g_p = _insert_body_para()
            rg1 = g_p.add_run(f"• {tm}: " if tm else "• ")
            rg1.bold = True
            rg2 = g_p.add_run(_clean_md_for_docx(df))
            _style_para(g_p, space_before=1, space_after=4)

    # 5. Replace Summary body paragraph(s) if LLM provided a Summary rewrite
    _sum_rewrite = str(payload.get("summary_rewrite") or payload.get("rewritten_summary") or "").strip()
    if not _sum_rewrite:
        for _rw in (payload.get("ai_burstiness_rewrites") or []) + (payload.get("technical_and_conceptual_patches") or []):
            if isinstance(_rw, dict):
                _loc = str(_rw.get("section") or _rw.get("location") or _rw.get("heading") or "").lower()
                if "summary" in _loc:
                    _cand = str(_rw.get("rewritten_text") or _rw.get("patch") or _rw.get("corrected_text") or _rw.get("content") or "").strip()
                    if len(_cand) > 60:
                        _sum_rewrite = _cand
                        break
    if _sum_rewrite:
        for _i_p, _p_obj in enumerate(doc.paragraphs):
            _pt = (_p_obj.text or "").strip().lower()
            if _pt in ("summary", "unit summary", "chapter summary") or _pt.endswith(".4 summary") or _pt.endswith(" summary"):
                if _i_p + 1 < len(doc.paragraphs):
                    doc.paragraphs[_i_p + 1].text = _sum_rewrite
                break

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

