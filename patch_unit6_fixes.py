import ast
import pathlib

p = pathlib.Path("layer1_script_maker.py")
s = p.read_text(encoding="utf-8")

old_sig = """    section_title: str,
    subtopics: List[str],
    prior_protagonists: List[str],
    model_name: str,
) -> str:"""

new_sig = """    section_title: str,
    subtopics: List[str],
    prior_protagonists: List[str],
    model_name: str,
    next_section_title: str = "",
) -> str:"""

assert old_sig in s, "old_sig not found"
s = s.replace(old_sig, new_sig, 1)

old_bridge = """        f"6. BRIDGE TO NEXT VIDEO: End with a bold inline **Coming up next —** previewing Video {video_num + 1}." """.rstrip()

new_bridge = """        f"6. BRIDGE TO NEXT VIDEO: End with a bold inline **Coming up next —** previewing Video {video_num + 1} ({next_section_title}). Use ONLY that exact section title." """.rstrip()

assert old_bridge in s, "old_bridge not found"
s = s.replace(old_bridge, new_bridge, 1)

old_ban = """NEVER use Coimbatore, Pune, or Bhubaneswar unless explicitly specified in MANDATORY SETTING FOR THIS VIDEO."""
new_ban = """NEVER use Coimbatore, Pune, Bhubaneswar, or Rajkot unless explicitly specified in MANDATORY SETTING FOR THIS VIDEO, and NEVER name any company starting with 'Apex' or 'Kovai'."""

assert old_ban in s, "old_ban not found"
s = s.replace(old_ban, new_ban, 1)

old_call = """                            tp_text = generate_ehcb_unit_video_tp(
                                client=client,
                                course_title=course_title,
                                semester_label=semester_label,
                                unit_num=unit_num,
                                unit_title=unit_title,
                                video_num=sec["video_num"],
                                total_videos=len(unit_sections),
                                section_title=sec["section_title"],
                                subtopics=sec["subtopics"],
                                prior_protagonists=protagonists,
                                model_name=model_choice,
                            )"""

new_call = """                            next_sec = unit_sections[s_idx + 1]["section_title"] if (s_idx + 1) < len(unit_sections) else ""
                            tp_text = generate_ehcb_unit_video_tp(
                                client=client,
                                course_title=course_title,
                                semester_label=semester_label,
                                unit_num=unit_num,
                                unit_title=unit_title,
                                video_num=sec["video_num"],
                                total_videos=len(unit_sections),
                                section_title=sec["section_title"],
                                subtopics=sec["subtopics"],
                                prior_protagonists=protagonists,
                                model_name=model_choice,
                                next_section_title=next_sec,
                            )"""

assert old_call in s, "old_call not found"
s = s.replace(old_call, new_call, 1)

p.write_text(s, encoding="utf-8")
ast.parse(p.read_text(encoding="utf-8"))
print("[OK] Patched next_section_title accuracy and banned Apex/Kovai company repetition!")