from fpdf import FPDF

class Layer1SOPPdf(FPDF):
    def header(self):
        self.set_font("Helvetica", "B", 8)
        self.set_text_color(100, 116, 139)
        self.cell(0, 6, "SOP-L1-MAKER-2026-V1 | Layer-1 Content & Video Script Maker Portal (Pre-Audit SOP & Prompts)", align="R")
        self.ln(8)

    def footer(self):
        self.set_y(-12)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(100, 116, 139)
        self.cell(0, 6, f"Confidential - Internal Content Creation & Academic Operations | Page {self.page_no()}/{{nb}}", align="C")

    def section_title(self, title):
        self.ln(4)
        self.set_font("Helvetica", "B", 11.5)
        self.set_text_color(15, 23, 42)
        self.set_fill_color(241, 245, 249)
        self.cell(0, 8, f"  {title}", fill=True, new_x="LMARGIN", new_y="NEXT")
        self.ln(2)

    def sub_title(self, title):
        self.ln(2)
        self.set_font("Helvetica", "B", 10)
        self.set_text_color(30, 58, 138)
        self.cell(0, 6, title, new_x="LMARGIN", new_y="NEXT")
        self.ln(1)

    def body_text(self, text):
        self.set_font("Helvetica", "", 9.5)
        self.set_text_color(30, 41, 59)
        self.multi_cell(0, 5, text)
        self.ln(1.5)

    def bullet(self, lead, text):
        self.set_font("Helvetica", "B", 9.5)
        self.set_text_color(15, 23, 42)
        self.write(5, f"  * {lead}: ")
        self.set_font("Helvetica", "", 9.5)
        self.set_text_color(30, 41, 59)
        self.multi_cell(0, 5, text)
        self.ln(1)

    def prompt_box(self, label, prompt_text):
        self.ln(1)
        self.set_font("Helvetica", "B", 9)
        self.set_text_color(30, 58, 138)
        self.cell(0, 5.5, label, new_x="LMARGIN", new_y="NEXT")
        self.set_font("Courier", "", 8)
        self.set_text_color(15, 23, 42)
        self.set_fill_color(248, 250, 252)
        self.set_draw_color(203, 213, 225)
        self.multi_cell(0, 4.3, prompt_text, border=1, fill=True)
        self.ln(2.5)

    def draw_table(self, headers, rows, col_widths):
        self.set_font("Helvetica", "B", 9)
        self.set_fill_color(30, 58, 138)
        self.set_text_color(255, 255, 255)
        for h, w in zip(headers, col_widths):
            self.cell(w, 7, f" {h}", border=1, fill=True)
        self.ln()
        self.set_font("Helvetica", "", 8.5)
        self.set_text_color(30, 41, 59)
        for idx, row in enumerate(rows):
            fill = idx % 2 == 1
            self.set_fill_color(248, 250, 252)
            max_lines = max(len(self.multi_cell(w - 2, 4.5, val, split_only=True)) for val, w in zip(row, col_widths))
            row_h = max(6.5, max_lines * 4.8)
            if self.get_y() + row_h > 275:
                self.add_page()
            x_start, y_start = self.get_x(), self.get_y()
            for i, (val, w) in enumerate(zip(row, col_widths)):
                self.set_xy(x_start + sum(col_widths[:i]), y_start)
                self.rect(x_start + sum(col_widths[:i]), y_start, w, row_h, style="DF" if fill else "D")
                self.set_xy(x_start + sum(col_widths[:i]) + 1, y_start + 1)
                self.multi_cell(w - 2, 4.5, val)
            self.set_y(y_start + row_h)
        self.ln(3)

pdf = Layer1SOPPdf(orientation="P", unit="mm", format="A4")
pdf.alias_nb_pages()
pdf.set_auto_page_break(auto=True, margin=15)
pdf.add_page()

# Header Banner
pdf.set_fill_color(15, 23, 42)
pdf.set_text_color(255, 255, 255)
pdf.set_font("Helvetica", "B", 14.5)
pdf.cell(0, 11, "  LAYER-1 MAKER PORTAL: STANDARD OPERATING PROCEDURE", fill=True, new_x="LMARGIN", new_y="NEXT")
pdf.set_font("Helvetica", "", 9.5)
pdf.cell(0, 7, "  Pre-Audit UGC-DEB / SWAYAM Video Script (TP + SR) Generation & Embedded Prompt Specification", fill=True, new_x="LMARGIN", new_y="NEXT")
pdf.ln(3)

pdf.draw_table(
    ["Document ID", "Portal Entrypoint", "Target Audience", "Compliance Standard"],
    [["SOP-L1-MAKER-2026-V1", "layer1_app.py (Layer-1 Portal)", "Content Creators & SMEs", "UGC-DEB & SWAYAM Guidelines"]],
    [44, 52, 46, 48],
)

pdf.section_title("1. Scope & Purpose")
pdf.body_text(
    "This Standard Operating Procedure (SOP) governs the pre-audit creation of UGC-DEB and SWAYAM compliant Video Scripts "
    "(Teleprompter [TP] + Screen Reference [SR]) using the standalone Layer-1 Maker Portal (layer1_app.py). "
    "All generated .docx files are automatically structured, formatted in plain text, uploaded to Google Drive, and linked back "
    "to the Master Tracker Google Sheet for downstream Layer-4 QA Audit."
)

pdf.section_title("2. Prerequisites & Portal Sign-In")
pdf.bullet("Authorized Credentials", "Approved institutional email (@upgrad.com) and active Team Workplace Passcode.")
pdf.bullet("Google Drive & Sheets Access", "Editor access to the Master Tracker Google Sheet and Target Root Google Drive Folder (Shared Drives supported).")
pdf.bullet("Step 1 - Workplace Sign-In", "Open the Layer-1 Maker Portal URL, verify the header 'Step 1: Layer-1 Content & Script Maker Sign-In', enter email and passcode, and click Sign In.")
pdf.bullet("Step 2 - Google OAuth Connection", "Click 'Sign In with Google (Drive & Sheets)' in the top banner and authorize permissions. Confirm the green banner: 'Google Drive & Master Tracker Connected - supportsAllDrives=True active'.")
pdf.bullet("Step 3 - Sidebar Configuration", "Select Gemini model (gemini-3-flash-preview recommended) and paste the Default Root Google Drive Folder URL.")

pdf.section_title("3. Step-by-Step Execution Workflow (Tab 1A: Video Scripts TP + SR)")
pdf.sub_title("3.1 Step 1: Load Master Tracker Sheet")
pdf.bullet("Action", "Paste the Master Tracker Google Sheet URL, verify the worksheet tab name, and click 'Load Master Tracker Sheet'.")
pdf.bullet("Verification", "Confirm row count and column headers load cleanly in the preview table.")

pdf.sub_title("3.2 Step 2: Map Columns & Preview Syllabus Plan")
pdf.bullet("Column Mapping", "Select the 'Course / Subject Name' column and the 'Syllabus Link' column from the dropdowns.")
pdf.bullet("Row & Count Selection", "Select target course row(s) and set Units, Topics per Unit, and Scripts per Unit. (Best Practice: Run a 1-row smoke test first before running a multi-row batch.)")
pdf.bullet("Syllabus Parsing", "Click 'Parse Syllabus & Preview Unit/Script Plan'. The system reads the Drive Syllabus file (.docx / .pdf / Google Doc) and displays the unit-by-unit script blueprint.")

pdf.sub_title("3.3 Step 3: Generate .docx Scripts, Upload to Drive & Sync Sheet")
pdf.bullet("Execution", "Confirm the Target Root Drive Folder URL and click 'Generate Video Scripts (.docx), Upload to Drive & Update Sheet'.")
pdf.bullet("Output Folder & Naming", "Creates '<Course Title> - Video Scripts/' on Google Drive containing individual files named 'U01_S01_<Topic_Title>.docx'.")
pdf.bullet("Sheet Write-Back", "Automatically populates the 'Video Script Link' column in the Master Tracker Sheet with the output Drive folder URL.")

pdf.section_title("4. Built-In UGC-DEB / SWAYAM Formatting & Structural Standards")
pdf.draw_table(
    ["Compliance Dimension", "Enforced Layer-1 Output Standard"],
    [
        ["Document Format", "Clean plain-text .docx (zero color-coded boxes, shaded tables, or decorative borders)."],
        ["Pagination & Metadata", "Running header and footer; explicit page break separating Teleprompter (TP) and Screen Reference (SR)."],
        ["TP Opening & Tone", "Mandatory 'Hello Learners!' greeting; conversational spoken-word style; Indian industry/policy hooks."],
        ["TP Inline Cues", "Bold inline cues only: **Pause and ask**, **Quick consolidation**, **In short**, **Coming up next**."],
        ["TP Heading Rule", "Strict zero numbered sub-headings inside spoken Teleprompter prose."],
        ["SR Structure", "Synchronized visual/slide cues featuring a dedicated ~2-minute Intro and ~2-minute Outro."],
    ],
    [48, 142],
)

pdf.section_title("5. Embedded AI Prompts Used in Layer-1 (Reference Specification)")
pdf.body_text(
    "For transparency and academic standardization, Layer-1 executes two deterministic prompt stages powered by Gemini:"
)

pdf.prompt_box(
    "Prompt 1: Syllabus-to-Unit & Script Blueprint Extractor (Structured JSON)",
    "Role: Senior UGC-DEB & SWAYAM Instructional Designer.\n"
    "Task: Analyze the uploaded course syllabus for '{course_title}' and structure it into exactly "
    "{num_units} Units, with {topics_per_unit} core topics per unit and {scripts_per_unit} video script(s) per unit.\n"
    "Rules:\n"
    "1. Preserve exact academic terminology and learning objectives from the syllabus.\n"
    "2. Ensure logical pedagogical progression from foundational concepts to Indian industry applications.\n"
    "3. Output strict JSON containing unit_number, unit_title, script_number, script_title, learning_objectives, "
    "and key_topics_covered."
)

pdf.prompt_box(
    "Prompt 2: UGC-DEB / SWAYAM Video Script Generator (Teleprompter + Screen Reference)",
    "Role: Expert Indian Higher-Education Faculty & SWAYAM Video Scriptwriter.\n"
    "Task: Write a complete, broadcast-ready Video Script for Unit {unit_no}: '{unit_title}' - "
    "Script {script_no}: '{script_title}' covering: {topics}.\n"
    "Mandatory Compliance Constraints:\n"
    "1. PART A - TELEPROMPTER (TP) SCRIPT:\n"
    "   - Open verbatim with: 'Hello Learners!'\n"
    "   - Anchor concepts with relatable Indian case studies, regulatory frameworks, or market examples.\n"
    "   - Embed bold inline pedagogical cues naturally in prose: **Pause and ask**, **Quick consolidation**, "
    "**In short**, and **Coming up next**.\n"
    "   - DO NOT use numbered sub-headings (e.g., 1.1, 1.2) inside Teleprompter prose.\n"
    "2. PART B - SCREEN REFERENCE (SR) CUE SHEET (Starts after explicit page break):\n"
    "   - Include a dedicated ~2-minute INTRO visual/graphics sequence and ~2-minute OUTRO recap/CTA sequence.\n"
    "   - Map timestamped on-screen text, diagrams, lower-thirds, and B-roll cues directly to TP segments.\n"
    "3. FORMATTING: Plain text only; no markdown tables, no decorative callout boxes, no emojis."
)

pdf.section_title("6. Troubleshooting Quick Reference")
pdf.draw_table(
    ["Symptom", "Root Cause", "Resolution"],
    [
        ["Error 400: redirect_uri_mismatch", "Portal URL not matching OAuth redirect URI", "Ensure you are opening the exact Layer-1 .streamlit.app URL; contact Tech Lead if changed."],
        ["Syllabus file unreadable", "Missing Google Drive file permission", "Share the Syllabus file (Viewer/Editor) with the signed-in Google account."],
        ["Missing 'Video Script Link' column", "Column not yet present in Sheet", "Layer-1 automatically creates 'Video Script Link' at the rightmost column upon completion."],
    ],
    [52, 56, 82],
)

out_file = "Layer1_Maker_SOP_and_Prompts_v1.pdf"
pdf.output(out_file)
print(f"[OK] Generated {out_file} successfully!")