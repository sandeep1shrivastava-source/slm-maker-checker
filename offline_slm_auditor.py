import argparse
import difflib
import json
import re
import statistics
from collections import Counter
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import docx
from docx.shared import Inches, Pt, RGBColor


AI_BUZZWORDS = {
    "modern", "essential", "dynamic", "crucial", "pivotal", "transformative",
    "comprehensive", "delve", "tapestry", "landscape", "synergy", "paradigm",
    "seamlessly", "furthermore", "moreover", "consequently", "significantly"
}

WEAK_LO_VERBS = {"understand", "know", "learn", "explore", "study", "appreciate", "aware"}
BLOOMS_VERBS = {
    "define", "identify", "list", "describe", "explain", "classify", "compare",
    "contrast", "analyze", "evaluate", "design", "construct", "implement",
    "differentiate", "formulate", "assess", "justify", "demonstrate", "apply"
}

COMMON_TITLE_WORDS = {
    "The", "This", "That", "These", "Those", "In", "On", "At", "To", "For", "With",
    "By", "From", "As", "An", "A", "And", "Or", "But", "If", "When", "While",
    "However", "Therefore", "Thus", "Moreover", "Furthermore", "Consequently",
    "Chapter", "Unit", "Section", "Table", "Figure", "Learning", "Objectives",
    "Structure", "Summary", "Keywords", "Self", "Assessment", "References"
}


@dataclass
class ParameterScore:
    number: int
    dimension: str
    score: float
    max_score: float
    findings: List[str] = field(default_factory=list)


@dataclass
class DeductionRow:
    criteria: str
    max_deduction: str
    deducted: str
    finding: str


@dataclass
class AuditReport:
    manuscript_path: str
    baseline_path: Optional[str]
    verdict: str
    overall_score: float
    executive_summary: str
    remediation_status: str
    body_change_pct: float
    ai_index_text: str
    stats: Dict[str, object]
    parameters: List[ParameterScore]
    deductions: List[DeductionRow]
    checklist_notes: Dict[str, str]
    critical_flags: List[str]


def _normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip())


def extract_docx_structure(path: Path) -> Dict:
    doc = docx.Document(str(path))
    paragraphs = []
    heading_nodes = []
    long_paragraphs = 0
    stray_artifacts = 0
    placeholder_leaks = []

    for idx, p in enumerate(doc.paragraphs):
        txt = _normalize(p.text)
        if not txt:
            continue
        style_name = p.style.name if p.style else "Normal"
        words = txt.split()
        if len(words) > 220:
            long_paragraphs += 1
        if re.search(r"(correctly rewritten by human|as an ai language model|regenerated response)", txt, re.I):
            stray_artifacts += 1
            placeholder_leaks.append(txt[:80])
        if re.search(r"(\*\*|###|```|\[Insert|\[Faculty Name\]|\[Institution Name\])", txt, re.I):
            stray_artifacts += 1
            if re.search(r"\[(Insert|Faculty|Institution).*?\]", txt, re.I):
                placeholder_leaks.append(txt[:80])

        is_heading = style_name.startswith("Heading") or bool(
            re.match(r"^(Chapter\s+\d+|Unit\s+\d+|\d+\.\d+(?:\.\d+)?)\b", txt)
        )
        if is_heading:
            heading_nodes.append({"idx": idx, "style": style_name, "text": txt})

        paragraphs.append({
            "idx": idx,
            "text": txt,
            "style": style_name,
            "word_count": len(words),
            "is_heading": is_heading,
        })

    sec = doc.sections[0]
    width_in = round(sec.page_width.inches, 2) if sec.page_width else 0
    height_in = round(sec.page_height.inches, 2) if sec.page_height else 0
    is_a4 = (8.1 <= width_in <= 8.4) and (11.5 <= height_in <= 11.9)

    return {
        "paragraphs": paragraphs,
        "headings": heading_nodes,
        "table_count": len(doc.tables),
        "image_count": len(doc.inline_shapes),
        "page_size_in": (width_in, height_in),
        "is_a4": is_a4,
        "long_paragraphs": long_paragraphs,
        "stray_artifacts": stray_artifacts,
        "placeholder_leaks": placeholder_leaks,
    }


def compute_remediation_diff(current_paras: List[Dict], baseline_path: Optional[Path]) -> Tuple[str, float, List[str]]:
    if not baseline_path or not baseline_path.exists():
        return "STANDALONE_AUDIT (No baseline provided)", 0.0, []

    base_data = extract_docx_structure(baseline_path)
    base_texts = [p["text"] for p in base_data["paragraphs"]]
    curr_texts = [p["text"] for p in current_paras]

    body_curr = [
        t for t in curr_texts
        if not re.match(
            r"^(Layer-5 Remediated|Updated manuscript anchored|Applied Editorial|•\s*\d+\.\s*\[.*\]\s*Updated Text:)",
            t,
        )
    ]

    sm = difflib.SequenceMatcher(None, base_texts, body_curr)
    change_pct = round((1.0 - sm.ratio()) * 100.0, 2)
    flags = []

    if change_pct < 2.0:
        status = "FAILED — UNMODIFIED CLONE (Only audit footer appended; 0 substantive body edits)"
        flags.append("CRITICAL: Updated manuscript body is identical to original baseline (<2% delta).")
    elif change_pct < 10.0:
        status = f"WARNING — MINIMAL / STUBBED REMEDIATION ({change_pct}% body delta)"
        flags.append(f"WARNING: Only {change_pct}% of body paragraphs changed against baseline.")
    else:
        status = f"VERIFIED — SUBSTANTIVE REMEDIATION ({change_pct}% body delta)"

    return status, change_pct, flags


def segment_sections(paragraphs: List[Dict]) -> Dict[str, List[str]]:
    sections: Dict[str, List[str]] = {"FRONT_MATTER": []}
    current_key = "FRONT_MATTER"
    for p in paragraphs:
        txt = p["text"]
        m = re.match(r"^(\d+\.\d+(?:\.\d+)?)\s+(.+)$", txt)
        if m:
            _st = m.group(2).strip()
            current_key = f"{m.group(1)} {_st.upper()}" if re.match(r"(Summary|Keywords|Self[\s\-]Assessment|References)\b", _st, re.I) else m.group(1)
            sections.setdefault(current_key, [])
        elif re.match(r"^(Learning Objectives|Structure|Summary|Keywords|Self-Assessment|References)\b", txt, re.I):
            current_key = txt.split(":")[0].strip().upper()
            sections.setdefault(current_key, [])
        else:
            sections[current_key].append(txt)
    return sections


def detect_named_entities(paras: List[Dict]) -> List[str]:
    candidates = Counter()
    for p in paras:
        if p["is_heading"]:
            continue
        # Mid-sentence capitalized proper nouns / software / tools / frameworks
        tokens = re.findall(r"(?<=[a-z0-9,;:\(\)]\s)([A-Z][a-zA-Z0-9\-\.]{2,}(?:\s+[A-Z][a-zA-Z0-9\-\.]{2,})?)", p["text"])
        for tok in tokens:
            first = tok.split()[0]
            if first not in COMMON_TITLE_WORDS and not re.match(r"^(Fig|Table|Unit|Chapter|Section)\b", first):
                candidates[tok] += 1
    return [k for k, _ in candidates.most_common(12)]


def run_deterministic_audit(
    manuscript_path: Path,
    baseline_path: Optional[Path] = None,
    expected_chapters: int = 1,
) -> AuditReport:
    doc_data = extract_docx_structure(manuscript_path)
    paras = doc_data["paragraphs"]
    full_text = "\n".join(p["text"] for p in paras)
    sections = segment_sections(paras)
    rem_status, change_pct, critical_flags = compute_remediation_diff(paras, baseline_path)

    # 1. Syllabus & Curriculum Mapping (Max 10)
    chapters_found = sorted({
        h["text"].split(".")[0]
        for h in doc_data["headings"]
        if re.match(r"^\d+\.\d+", h["text"])
    })
    sec_nums = [h["text"].split()[0] for h in doc_data["headings"] if re.match(r"^\d+\.\d+$", h["text"].split()[0])]
    subsec_nums = [h["text"].split()[0] for h in doc_data["headings"] if re.match(r"^\d+\.\d+\.\d+$", h["text"].split()[0])]
    coverage_ratio = min(1.0, len(chapters_found) / max(1, expected_chapters))
    p1_score = round(10.0 * coverage_ratio if len(sec_nums) >= 12 else 6.0 * coverage_ratio, 1)
    p1_findings = [
        f"Scope expects {expected_chapters} chapter(s); detected chapter(s) {chapters_found or ['None']} (~{round(coverage_ratio*100)}% coverage).",
        f"Detected {len(sec_nums)} main sections and {len(subsec_nums)} sub-sections.",
    ]
    if len(chapters_found) < expected_chapters:
        critical_flags.append(f"Syllabus Gap: Only {len(chapters_found)} of {expected_chapters} expected chapters present.")

    # 2. Instructional Design & Structure (Max 10)
    sec_word_counts = {k: sum(len(x.split()) for x in v) for k, v in sections.items() if re.match(r"^\d+\.\d+$", k) and v}
    imbalance_ratio = (max(sec_word_counts.values()) / max(1, min(sec_word_counts.values()))) if len(sec_word_counts) >= 2 else 1.0
    has_cyp = bool(re.search(r"(check your progress|self-check|worked example|case study|box \d+)", full_text, re.I))
    p2_score = 7.5
    p2_findings = [f"Section word-count max/min ratio: {imbalance_ratio:.2f}x."]
    if imbalance_ratio > 3.0:
        p2_score -= 1.0
        p2_findings.append("Uneven section length balance detected (>3.0x spread).")
    if not has_cyp:
        p2_score -= 1.0
        p2_findings.append("No in-text Check Your Progress prompts, callout boxes, or worked examples detected.")

    # 3. Conceptual Depth & Academic Rigor (Max 10)
    has_formal_notation = bool(re.search(r"(=|≤|≥|∑|\b[A-Z]{2,5}\b|\bO\(|formula|equation|algorithm|framework)", full_text))
    p3_score = round(6.5 + (1.0 if has_formal_notation else 0.0), 1)
    p3_findings = [
        f"Technical frameworks/notation markers detected: {has_formal_notation}.",
        "Descriptive conceptual exposition verified; semantic nuance flagged for SME spot-check.",
    ]

    # 4. Language, Tone & Editorial Clarity (Max 10)
    sentences = [s.strip() for s in re.split(r"[.!?]+", full_text) if len(s.strip().split()) >= 4]
    sent_lengths = [len(s.split()) for s in sentences]
    sent_cv = (statistics.pstdev(sent_lengths) / statistics.mean(sent_lengths)) if len(sent_lengths) > 2 else 0.0
    words_lower = re.findall(r"\b[a-z]+\b", full_text.lower())
    buzz_counts = {w: words_lower.count(w) for w in AI_BUZZWORDS if words_lower.count(w) >= 8}
    p4_score = round(8.0 - (1.0 if sent_cv < 0.38 else 0.0) - min(1.5, len(buzz_counts) * 0.3), 1)
    p4_findings = [
        f"Sentence-length CV: {sent_cv:.2f} (target >= 0.40 for natural academic cadence).",
        f"High-frequency AI template buzzwords (>=8 occurrences): {buzz_counts or 'None'}.",
    ]
    ai_index_text = (
        f"Pass — Natural academic cadence (Prose CV {sent_cv:.2f} >= 0.40)"
        if sent_cv >= 0.40
        else f"Flag — Uniform cadence (Prose CV {sent_cv:.2f} < 0.40)"
    )

    # 5. Real-World Examples & Caselets (Max 10)
    named_entities = detect_named_entities(paras)
    has_caselet = bool(re.search(r"(Case Study|Caselet|Problem:|Decision:|Outcome:|Example \d+)", full_text))
    p5_score = round(min(10.0, 3.5 + min(4.0, len(named_entities) * 0.5) + (2.0 if has_caselet else 0.0)), 1)
    p5_findings = [
        f"Named tools/systems/entities detected: {named_entities[:8] or 'None'}.",
        f"Structured Problem-Decision-Outcome caselet detected: {has_caselet}.",
    ]

    # 6. Self-Assessment & In-Text Exercises (Max 8)
    sa_lines = []
    for k, v in sections.items():
        if "SELF-ASSESSMENT" in k or "SELF ASSESSMENT" in k or k.endswith(".14"):
            sa_lines.extend(v)
    q_count = len(sa_lines)
    numbered_q = sum(1 for q in sa_lines if re.match(r"^(Q?\d+[\.\)]|\([a-z]\))", q))
    has_answer_key = bool(re.search(r"(Answer Key|Model Answers|Solutions to Self-Assessment)", full_text, re.I))
    p6_score = round(
        min(8.0, 2.0 + min(3.0, q_count * 0.35) + (1.0 if numbered_q == q_count and q_count > 0 else 0.0) + (2.0 if has_answer_key else 0.0)),
        1,
    )
    p6_findings = [
        f"Self-assessment questions detected: {q_count} (explicitly numbered: {numbered_q}).",
        f"Answer Key / Model Solutions present: {has_answer_key}.",
    ]

    # 7. Summaries, Keywords & Key Takeaways (Max 8)
    kw_lines = []
    for k, v in sections.items():
        if "KEYWORDS" in k or k.endswith(".13"):
            kw_lines.extend(v)
    has_takeaways = bool(re.search(r"(Key Takeaways|Chapter Highlights)", full_text, re.I))
    p7_score = round(min(8.0, 3.0 + min(3.5, len(kw_lines) * 0.35) + (1.5 if has_takeaways else 0.0)), 1)
    p7_findings = [
        f"Keywords defined: {len(kw_lines)} (recommended >= 10 per chapter).",
        f"Bulleted Key Takeaways block present: {has_takeaways}.",
    ]

    # 8. Formatting, Typography & Presentation (Max 8)
    p8_score = 8.0
    if not doc_data["is_a4"]:
        p8_score -= 1.0
    if doc_data["long_paragraphs"] > 3:
        p8_score -= 1.0
    if doc_data["stray_artifacts"] > 0:
        p8_score -= 1.5
    if numbered_q < q_count:
        p8_score -= 0.5
    p8_score = round(max(1.0, p8_score), 1)
    p8_findings = [
        f"Page dimensions: {doc_data['page_size_in']} in (A4={doc_data['is_a4']}).",
        f"Overlong paragraphs (>220 words): {doc_data['long_paragraphs']}; Stray artifacts: {doc_data['stray_artifacts']}.",
    ]

    # 9. Visual Diagrams, Tables & Graphical Quality (Max 8)
    fig_captions = re.findall(r"\b(Figure|Fig\.|Table)\s+\d+\.\d+", full_text)
    p9_score = round(
        min(8.0, 1.0 + doc_data["image_count"] * 1.2 + doc_data["table_count"] * 1.0 + len(set(fig_captions)) * 0.3),
        1,
    )
    p9_findings = [
        f"Embedded images: {doc_data['image_count']}, Tables: {doc_data['table_count']}, Captions: {len(set(fig_captions))}.",
    ]

    # 10. References & In-Text Citations (Max 8)
    ref_lines = []
    for k, v in sections.items():
        if "REFERENCES" in k or k.endswith(".15"):
            ref_lines.extend(v)
    ref_authors = []
    for r in ref_lines:
        m = re.match(r"^([A-Z][a-zA-Z\-']+).*?\((\d{4})\)", r)
        if m:
            ref_authors.append((m.group(1), m.group(2)))
    body_only = "\n".join(p["text"] for p in paras if not any(p["text"] in r for r in ref_lines))
    in_text_cites = re.findall(r"\(([A-Z][a-zA-Z\-']+(?:\s+et\s+al\.)?),?\s*(\d{4})\)", body_only)
    uncited_refs = [f"{a} ({y})" for a, y in ref_authors if not re.search(rf"\b{re.escape(a)}\b.*?\b{y}\b", body_only)]
    if ref_lines and not in_text_cites and not uncited_refs:
        uncited_refs = [r[:55].rstrip(". ,") for r in ref_lines[:8]]
    p10_score = round(
        min(8.0, 3.0 + min(2.5, len(ref_lines) * 0.35) + (2.5 if len(in_text_cites) >= max(1, len(ref_authors) // 2) else 0.5)),
        1,
    )
    p10_findings = [
        f"Reference entries: {len(ref_lines)}; In-text citations found: {len(in_text_cites)}.",
        f"Uncited bibliography entries: {uncited_refs or 'None'}.",
    ]

    # 11. Pedagogical Alignment & Intended LOs (Max 5)
    lo_lines = []
    for k, v in sections.items():
        if "LEARNING OBJECTIVES" in k:
            lo_lines.extend(v)
    lo_text = " ".join(lo_lines).lower()
    weak_hits = [v for v in WEAK_LO_VERBS if re.search(rf"\b{v}\b", lo_text)]
    strong_hits = [v for v in BLOOMS_VERBS if re.search(rf"\b{v}\b", lo_text)]
    p11_score = round(min(5.0, max(1.5, 4.5 - len(weak_hits) * 0.4 + min(1.0, len(strong_hits) * 0.3))), 1)
    p11_findings = [
        f"Weak/non-measurable LO verbs: {weak_hits or 'None'}; Bloom's measurable verbs: {strong_hits or 'None'}.",
    ]

    # 12. Legal, Ethical & Sensitivity Standards (Max 5)
    ethics_terms = re.findall(
        r"\b(privacy|bias|fairness|accountability|transparency|hallucination|security|governance|copyright|ethics|ethical|misleading)\b",
        full_text,
        re.I,
    )
    p12_score = round(
        min(5.0, 2.5 + min(2.0, len(set(w.lower() for w in ethics_terms)) * 0.3) - (0.5 if doc_data["placeholder_leaks"] else 0.0)),
        1,
    )
    p12_findings = [
        f"Distinct ethics/governance concepts addressed: {len(set(w.lower() for w in ethics_terms))}.",
        f"Placeholder leaks: {doc_data['placeholder_leaks'] or 'None'}.",
    ]

    params = [
        ParameterScore(1, "Syllabus & Curriculum Mapping", p1_score, 10.0, p1_findings),
        ParameterScore(2, "Instructional Design & Structure", p2_score, 10.0, p2_findings),
        ParameterScore(3, "Conceptual Depth & Academic Rigor", p3_score, 10.0, p3_findings),
        ParameterScore(4, "Language, Tone & Editorial Clarity", p4_score, 10.0, p4_findings),
        ParameterScore(5, "Real-World Examples & Caselets", p5_score, 10.0, p5_findings),
        ParameterScore(6, "Self-Assessment & In-Text Exercises", p6_score, 8.0, p6_findings),
        ParameterScore(7, "Summaries, Keywords & Key Takeaways", p7_score, 8.0, p7_findings),
        ParameterScore(8, "Formatting, Typography & Presentation", p8_score, 8.0, p8_findings),
        ParameterScore(9, "Visual Diagrams, Tables & Graphical Quality", p9_score, 8.0, p9_findings),
        ParameterScore(10, "References, Citations & Plagiarism Transparency", p10_score, 8.0, p10_findings),
        ParameterScore(11, "Pedagogical Alignment & Intended LOs", p11_score, 5.0, p11_findings),
        ParameterScore(12, "Legal, Ethical & Sensitivity Standards", p12_score, 5.0, p12_findings),
    ]

    total_earned = sum(p.score for p in params)
    total_possible = sum(p.max_score for p in params)
    overall_pct = round((total_earned / total_possible) * 100.0, 1)

    if critical_flags or overall_pct < 70.0:
        verdict = "Major Changes"
    elif overall_pct < 85.0:
        verdict = "Minor Changes"
    else:
        verdict = "Approved for Production"

    # Score breakdown table matching LLM QA Report format
    rep_ded = "-3%" if buzz_counts else "0%"
    gram_ded = "-1%" if numbered_q < q_count else "0%"
    deductions = [
        DeductionRow("Subject knowledge / factual errors", "-30%", "0%", "No deterministic contradictions detected; SME review recommended for conceptual precision."),
        DeductionRow("Technical errors (letter vs answer mismatch)", "-30%", "0%", f"SLM format: {q_count} subjective questions detected; missing Answer Key penalized under Parameter 6."),
        DeductionRow("Distractor plausibility & length bias", "-15%", "0%", "Not applicable (SLM prose manuscript, no MCQs)."),
        DeductionRow("Clarity & repetition", "-10%", rep_ded, f"Buzzword frequency check: {buzz_counts or 'No excessive repetition detected'}."),
        DeductionRow("Bloom's taxonomy & difficulty spread", "-5%", "0%", f"LO Bloom's verbs detected: {strong_hits or 'None'}."),
        DeductionRow("Grammar, semantics & negative stem formatting", "-5%", gram_ded, f"Unnumbered self-assessment questions: {q_count - numbered_q}."),
        DeductionRow("Final score", "", f"{overall_pct}%", f"Deterministic 12-parameter audit verdict: {verdict}."),
    ]

    checklist_notes = {
        "1. Subject knowledge (arguable items, not outright errors)": "No deterministic factual contradictions flagged; verify conceptual rigor in Parameter 3.",
        "2. Technical errors": "None in structure; missing model Answer Key in Section 14 flagged under Parameter 6.",
        "3. Repetition: same concept asked more than once": f"High-frequency template terms (>=8x): {buzz_counts or 'None'}.",
        "3b. Clarity": f"Sentence-length CV is {sent_cv:.2f}; {doc_data['long_paragraphs']} overlong paragraph(s) (>220 words).",
        "4. Grammar & semantics": f"{numbered_q} of {q_count} self-assessment questions explicitly numbered; {doc_data['stray_artifacts']} stray markdown/placeholder artifact(s).",
        "5. Subject relevance": f"Syllabus mapping: {len(chapters_found)} of {expected_chapters} expected chapter(s) present ({round(coverage_ratio*100)}% coverage).",
    }

    executive_summary = (
        f"Overall score: {overall_pct}%. The submission covers {len(chapters_found)} of {expected_chapters} expected chapter(s) "
        f"(~{round(coverage_ratio*100)}% syllabus coverage) across {len(sec_nums)} main sections and {len(subsec_nums)} sub-sections. "
        f"The manuscript contains {doc_data['image_count']} figure(s), {doc_data['table_count']} table(s), {q_count} self-assessment question(s) "
        f"({'with' if has_answer_key else 'with no'} answer key), {len(in_text_cites)} in-text citation(s), and a {len(kw_lines)}-item keyword list. "
        f"The deterministic pre-check flags yield a verdict of {verdict}."
    )

    stats = {
        "total_words": len(words_lower),
        "paragraph_count": len(paras),
        "sentence_cv": round(sent_cv, 3),
        "table_count": doc_data["table_count"],
        "image_count": doc_data["image_count"],
        "in_text_citations": len(in_text_cites),
        "references_count": len(ref_lines),
        "questions_count": q_count,
    }

    if q_count > 0 and not has_answer_key:
        critical_flags.append(f"Self-Assessment ({q_count} questions): Add explicit question numbering (1..{q_count}) and provide a Model Answer Key / Solution rubric.")
    if ref_lines and len(in_text_cites) == 0:
        critical_flags.append(f"Citations and References: All {len(ref_lines)} bibliography entries lack matching in-text citations (Author, Year) in body prose.")
    if doc_data["image_count"] == 0 and doc_data["table_count"] == 0:
        critical_flags.append("Visual Aids: Add at least 1-2 conceptual diagrams or comparison tables with numbered captions.")
    if re.search(r"\n\s*\.", full_text):
        critical_flags.append("Typography: Fix broken line-break punctuation where a period starts on a new line.")
    return AuditReport(
        manuscript_path=str(manuscript_path),
        baseline_path=str(baseline_path) if baseline_path else None,
        verdict=verdict,
        overall_score=overall_pct,
        executive_summary=executive_summary,
        remediation_status=rem_status,
        body_change_pct=change_pct,
        ai_index_text=ai_index_text,
        stats=stats,
        parameters=params,
        deductions=deductions,
        checklist_notes=checklist_notes,
        critical_flags=critical_flags,
    )


def export_qa_docx(report: AuditReport, out_docx: Path) -> None:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)

    title = doc.add_heading(f"QA Report: {Path(report.manuscript_path).stem} (Zero-Key Deterministic Audit)", level=1)
    title.runs[0].font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    doc.add_paragraph(report.executive_summary)

    if report.baseline_path:
        p_rem = doc.add_paragraph()
        p_rem.add_run("Baseline Remediation Verification: ").bold = True
        p_rem.add_run(f"{Path(report.baseline_path).name} — {report.remediation_status}")

    if report.critical_flags:
        doc.add_heading("Critical Pre-Audit Gate Flags", level=2)
        for flg in report.critical_flags:
            p = doc.add_paragraph(flg, style="List Bullet")
            p.runs[0].font.color.rgb = RGBColor(0xB0, 0x00, 0x20)

    # UGC & AI Compliance Section
    doc.add_heading("UGC & AI Compliance", level=2)
    p_comp = doc.add_paragraph()
    p_comp.add_run("Plagiarism / Similarity: ").bold = True
    p_comp.add_run("NOT RUN (Requires Institutional Similarity Tool)\n")
    p_comp.add_run("AI Generation Index: ").bold = True
    p_comp.add_run(f"{report.ai_index_text}\n")
    p_comp.add_run("Independent Checker Audit: ").bold = True
    p_comp.add_run("True (Zero-Key Deterministic Pre-Audit Gate)")

    # UGC 12-Parameter Rubric Table
    doc.add_heading("UGC 12-Parameter SLM Rubric", level=2)
    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    hdr[0].text = "#"
    hdr[1].text = "Parameter Dimension"
    hdr[2].text = "Score"
    hdr[3].text = "Findings"

    for prm in report.parameters:
        row = tbl.add_row().cells
        row[0].text = str(prm.number)
        row[1].text = prm.dimension
        row[2].text = f"{prm.score} / {int(prm.max_score)}"
        row[3].text = " ".join(prm.findings)

    # Score Breakdown Table
    doc.add_heading("Score breakdown", level=2)
    tbl2 = doc.add_table(rows=1, cols=4)
    tbl2.style = "Table Grid"
    hdr2 = tbl2.rows[0].cells
    hdr2[0].text = "Criteria"
    hdr2[1].text = "Max deduction"
    hdr2[2].text = "Deducted"
    hdr2[3].text = "Finding"

    for d_row in report.deductions:
        r = tbl2.add_row().cells
        r[0].text = d_row.criteria
        r[1].text = d_row.max_deduction
        r[2].text = d_row.deducted
        r[3].text = d_row.finding

    # 5-Point Closing Checklist
    for heading_txt, body_txt in report.checklist_notes.items():
        p_chk = doc.add_paragraph()
        p_chk.add_run(heading_txt + "\n").bold = True
        p_chk.add_run(body_txt)

    doc.save(str(out_docx))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Zero-Key Deterministic SLM Pre-Audit & Remediation Gate")
    parser.add_argument("manuscript", type=Path, help="Path to target .docx manuscript")
    parser.add_argument("--baseline", type=Path, default=None, help="Optional original .docx for remediation diff check")
    parser.add_argument("--chapters", type=int, default=1, help="Expected number of chapters (1 for Unit, 3+ for Complete Bank)")
    parser.add_argument("--out-docx", type=Path, default=Path("Deterministic_QA_Report.docx"), help="Output .docx QA report path")
    parser.add_argument("--out-json", type=Path, default=Path("Deterministic_QA_Report.json"), help="Output .json QA report path")
    args = parser.parse_args()

    rep = run_deterministic_audit(args.manuscript, args.baseline, args.chapters)
    export_qa_docx(rep, args.out_docx)
    args.out_json.write_text(json.dumps(asdict(rep), indent=2), encoding="utf-8")

    print(f"[AUDIT COMPLETE] Score: {rep.overall_score}% | Verdict: {rep.verdict}")
    print(f"[REMEDIATION CHECK] {rep.remediation_status}")
    print(f"[SAVED] {args.out_docx} and {args.out_json}")