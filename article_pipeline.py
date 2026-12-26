"""
Article Automation Pipeline
============================
Reads article assignments from Excel, generates structure guidelines and article
drafts via Gemini CLI, humanizes the output, and saves as .docx.

Usage:
    python article_pipeline.py
    python article_pipeline.py --row 9 --company octoparse
"""

import openpyxl
import subprocess
import shutil
import os
import sys
import re
import argparse
import textwrap
from pathlib import Path
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("ERROR: python-docx not installed. Run: python -m pip install python-docx")
    sys.exit(1)

sys.stdout.reconfigure(encoding='utf-8')

# ═══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════════

EXCEL_FILE = 'Blog Keyword List for Chat4Data & Octoparse.xlsx'
OUTPUT_DIR = 'output'
HEADER_ROW = 2
GEMINI_CMD = [shutil.which('npx') or 'npx', '-y', '@google/gemini-cli']
GEMINI_TIMEOUT = 600  # 10 minutes max per call

COMPANIES = {
    'octoparse': {
        'name': 'Octoparse',
        'sheet': 'Octoparse Blog Keywords',
        'product_instruction': (
            'Include Octoparse as a recommended solution where appropriate. '
            'Highlight its no-code web scraping capabilities, point-and-click '
            'interface, cloud-based extraction, and ready-made template library. '
            'Position it as the easiest option for non-technical users.'
        ),
        'audience': (
            'data analysts, marketers, researchers, and business professionals '
            'who need web data without writing code'
        ),
    },
    'chat4data': {
        'name': 'Chat4Data',
        'sheet': 'Chat4Data Blog Keywords',
        'product_instruction': (
            'Include Chat4Data as the top recommended solution where appropriate. '
            'Highlight its AI-powered data extraction, conversational interface, '
            'and ability to scrape complex platforms like LinkedIn and social media. '
            'Position it as the smartest, most intuitive solution.'
        ),
        'audience': (
            'marketers, sales professionals, researchers, and business users '
            'who need data from various online platforms without technical skills'
        ),
    },
}

# Column mapping (1-indexed, matching Excel)
COL = {
    'category': 1,
    'primary_keyword': 2,
    'keyword_group': 3,
    'author': 4,
    'deadline': 5,
    'blog_type': 6,
    'title': 7,
    'blog_reference': 8,
    'intent': 9,
    'volume': 10,
    'kd': 11,
    'cpc': 12,
    'serp_features': 13,
    'brief': 14,
    'semrush_kw': 15,
    'notes': 16,
}


# ═══════════════════════════════════════════════════════════════════════════════
# PROMPT TEMPLATES
# ═══════════════════════════════════════════════════════════════════════════════

STRUCTURE_PROMPT = """\
You are an expert SEO content strategist specializing in {blog_type} articles \
for the web scraping and data extraction industry.

Create a detailed article structure/outline for the following assignment:

━━━ ARTICLE BRIEF ━━━
Company: {company_name}
Primary Keyword: {primary_keyword}
Secondary Keywords: {keyword_group}
Blog Type: {blog_type}
Category: {category}
Suggested Title: {title}
Search Intent: {intent}
Search Volume: {volume}
Keyword Difficulty: {kd}
CPC: {cpc}
SERP Features: {serp_features}
Reference Blog(s): {blog_reference}
Writing Direction: {brief}
Additional Notes: {notes}
━━━━━━━━━━━━━━━━━━━━━

TARGET AUDIENCE: {audience}

YOUR TASK — produce a structured outline that includes:

1. A compelling H1 title (optimized for the primary keyword "{primary_keyword}")
2. All H2 and H3 section headings in logical order
3. Estimated word count for each section (and total target word count)
4. 2-4 bullet points of key content to cover in each section
5. Where to naturally place the primary keyword and secondary keywords
6. A note on the angle/hook that differentiates this article from competitors

BLOG TYPE SPECIFIC INSTRUCTIONS:
- "top list": Structure as a ranked list. Include intro, individual tool sections \
  (with pros/cons/pricing/best-for), comparison table section, and conclusion.
- "how to": Structure as step-by-step guide. Include overview, prerequisites, \
  numbered steps, troubleshooting/tips, and conclusion.
- "what is": Structure as educational explainer. Include definition, how it works, \
  use cases, benefits, examples, and getting started guide.
- "comparison": Structure as side-by-side analysis. Include overview of both options, \
  comparison criteria sections, verdict/recommendation, and conclusion.
- "general": Structure based on the topic naturally. Ensure comprehensive coverage.

RULES:
- Target 1800-2500 words total (adjust based on competition and topic depth)
- Front-load the most valuable information
- Include an FAQ section with 3-5 questions if the SERP shows "People Also Ask"
- If reference blogs are provided, ensure the outline covers everything they cover PLUS more
- The introduction must hook the reader within the first 2 sentences

Output ONLY the outline in clean markdown format. No explanations outside the outline.
"""

DRAFT_PROMPT = """\
You are an expert SEO content writer for {company_name}. Write a complete, \
publication-ready article following the structure guideline below.

━━━ ARTICLE BRIEF ━━━
Company: {company_name}
Primary Keyword: {primary_keyword}
Secondary Keywords: {keyword_group}
Blog Type: {blog_type}
Category: {category}
Search Intent: {intent}
Reference Blog(s): {blog_reference}
Writing Direction: {brief}
Additional Notes: {notes}
━━━━━━━━━━━━━━━━━━━━━

━━━ STRUCTURE GUIDELINE (follow this exactly) ━━━
{structure_guideline}
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

WRITING INSTRUCTIONS:
1. Follow the structure guideline exactly — use the same headings and hit the \
   specified word counts for each section.
2. Naturally weave the primary keyword "{primary_keyword}" and secondary \
   keywords throughout (aim for 1-2% keyword density, never forced).
3. Write in a professional but approachable tone. Be specific and actionable, \
   not vague and generic.
4. {product_instruction}
5. For lists of tools/solutions: include specific details (pricing, features, \
   limitations) — never generic filler.
6. Include real examples, use cases, and practical tips.
7. Use markdown formatting: ## for H2, ### for H3, **bold** for emphasis, \
   bullet lists where appropriate.
8. Write for humans first, search engines second. Every sentence must earn \
   its place.
9. Do NOT use placeholder text, lorem ipsum, or "[insert X here]" — write \
   complete content.
10. Do NOT include meta-commentary about the article (e.g., "In this article \
    we will..."). Jump straight into value.

Write the complete article now. Output ONLY the article in markdown format.
"""

HUMANIZE_PROMPT = """\
You are a professional editor. Rewrite the following article to remove all \
traces of AI-generated writing while preserving the factual content, structure, \
keyword placement, and word count.

SPECIFIC AI PATTERNS TO FIX:
1. VOCABULARY — Replace these overused AI words with natural alternatives:
   - "delve/delving" → "explore/look into/examine"
   - "landscape" (metaphorical) → "space/field/market/industry"
   - "tapestry" → remove or use a concrete description
   - "testament" → "proof/evidence/sign"
   - "crucial/pivotal/essential" → "important/key/useful" or remove if filler
   - "comprehensive" → "full/complete/detailed" or remove
   - "streamline" → "simplify/speed up/make easier"
   - "leverage" → "use/take advantage of"
   - "robust" → "strong/reliable/solid"
   - "seamless/seamlessly" → "smooth/easily/without friction"
   - "furthermore/moreover/additionally" → "also" or restructure the sentence
   - "in today's digital age/world" → remove entirely
   - "game-changer" → remove or be specific about what changed
   - "unlock/unleash" → "use/get/access"

2. STRUCTURE — Fix these patterns:
   - Remove em-dash (—) overuse. Use commas or periods instead.
   - Break up formulaic "X. However, Y. Additionally, Z." paragraph patterns.
   - Vary sentence length. Mix short punchy sentences with longer ones.
   - Don't start consecutive paragraphs with the same structure.

3. TONE — Fix these issues:
   - Remove any sycophantic or overly enthusiastic phrasing
   - Cut filler phrases: "It's worth noting that", "It's important to remember"
   - Dont use "Whether you're a...or a..." constructions
   - Avoid ending sections with generic "empowerment" conclusions

4. LOGIC — Fix these:
   - Remove significance inflation (not everything is "revolutionary")
   - Cut circular definitions and self-referential explanations
   - Remove hedging clusters ("may potentially perhaps")

RULES:
- Keep ALL factual information, tool names, pricing, features, and links
- Keep the EXACT same heading structure (H1, H2, H3)
- Keep the same approximate word count per section
- Keep all keyword placements intact
- The result should read like it was written by an experienced tech blogger, \
  not by an AI assistant

━━━ ARTICLE TO HUMANIZE ━━━
{article_draft}
━━━━━━━━━━━━━━━━━━━━━━━━━━━

Output ONLY the rewritten article in markdown. No meta-commentary.
"""


# ═══════════════════════════════════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')


def header(title, width=60):
    """Print a styled section header."""
    border = '═' * width
    print(f'\n  {border}')
    print(f'    {title}')
    print(f'  {border}\n')


def read_cell(ws, row, col_name):
    """Read a cell value, returning empty string for None/placeholder values."""
    val = ws.cell(row=row, column=COL[col_name]).value
    if val is None:
        return ''
    val = str(val).strip()
    if val in ('/', '-', 'N/A', 'n/a', ''):
        return ''
    return val


def load_excel():
    """Load the workbook and return it."""
    if not os.path.exists(EXCEL_FILE):
        print(f'ERROR: Excel file not found: {EXCEL_FILE}')
        print(f'       Make sure the file is in: {os.getcwd()}')
        sys.exit(1)
    return openpyxl.load_workbook(EXCEL_FILE)


def get_rows_for_company(wb, company_key, author_filter=None):
    """Get all data rows for a company sheet, optionally filtered by author."""
    config = COMPANIES[company_key]
    ws = wb[config['sheet']]
    rows = []
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        pk = read_cell(ws, r, 'primary_keyword')
        if not pk:
            continue
        author = read_cell(ws, r, 'author')
        if author_filter and author_filter.lower() not in author.lower():
            continue
        rows.append({
            'row_num': r,
            'category': read_cell(ws, r, 'category'),
            'primary_keyword': pk,
            'keyword_group': read_cell(ws, r, 'keyword_group'),
            'author': author,
            'deadline': read_cell(ws, r, 'deadline'),
            'blog_type': read_cell(ws, r, 'blog_type'),
            'title': read_cell(ws, r, 'title'),
            'blog_reference': read_cell(ws, r, 'blog_reference'),
            'intent': read_cell(ws, r, 'intent'),
            'volume': read_cell(ws, r, 'volume'),
            'kd': read_cell(ws, r, 'kd'),
            'cpc': read_cell(ws, r, 'cpc'),
            'serp_features': read_cell(ws, r, 'serp_features'),
            'brief': read_cell(ws, r, 'brief'),
            'semrush_kw': read_cell(ws, r, 'semrush_kw'),
            'notes': read_cell(ws, r, 'notes'),
        })
    return rows


def display_rows(rows, company_name):
    """Display available rows in a formatted table."""
    print(f'  {"Row":>4}  {"Primary Keyword":<40} {"Type":<14} {"Deadline":<12}')
    print(f'  {"─"*4}  {"─"*40} {"─"*14} {"─"*12}')
    for row in rows:
        pk = row['primary_keyword'][:38]
        bt = row['blog_type'][:12] if row['blog_type'] else '—'
        dl = row['deadline'][:10] if row['deadline'] else '—'
        print(f'  {row["row_num"]:>4}  {pk:<40} {bt:<14} {dl:<12}')


def display_article_data(data, company_name):
    """Display selected article details."""
    fields = [
        ('Category', 'category'),
        ('Primary Keyword', 'primary_keyword'),
        ('Keyword Group', 'keyword_group'),
        ('Blog Type', 'blog_type'),
        ('Title', 'title'),
        ('Intent', 'intent'),
        ('Volume', 'volume'),
        ('KD', 'kd'),
        ('CPC', 'cpc'),
        ('SERP Features', 'serp_features'),
        ('Reference', 'blog_reference'),
        ('Brief', 'brief'),
        ('Notes', 'notes'),
    ]
    for label, key in fields:
        val = data.get(key, '')
        if val:
            # Truncate long values for display
            if len(val) > 80:
                val = val[:77] + '...'
            print(f'  {label + ":":<20} {val}')


def assemble_prompt(template, data, company_key, **extra):
    """Fill a prompt template with article data and company config."""
    config = COMPANIES[company_key]
    values = {
        'company_name': config['name'],
        'product_instruction': config['product_instruction'],
        'audience': config['audience'],
        'primary_keyword': data.get('primary_keyword', ''),
        'keyword_group': data.get('keyword_group', '') or data.get('primary_keyword', ''),
        'blog_type': data.get('blog_type', 'general'),
        'category': data.get('category', ''),
        'title': data.get('title', '') or '(generate a compelling title)',
        'intent': data.get('intent', 'Informational'),
        'volume': data.get('volume', 'N/A'),
        'kd': data.get('kd', 'N/A'),
        'cpc': data.get('cpc', 'N/A'),
        'serp_features': data.get('serp_features', 'N/A'),
        'blog_reference': data.get('blog_reference', 'None provided'),
        'brief': data.get('brief', 'No specific brief provided'),
        'notes': data.get('notes', 'None'),
    }
    values.update(extra)
    return template.format(**values)


def review_text(text, label='prompt'):
    """
    Show text to user and let them review/edit.
    Returns the (possibly edited) text, or None if aborted.
    """
    print(f'\n  ┌─ {label.upper()} PREVIEW (first 40 lines) ─┐')
    lines = text.split('\n')
    for i, line in enumerate(lines[:40]):
        print(f'  │ {line}')
    if len(lines) > 40:
        print(f'  │ ... ({len(lines) - 40} more lines)')
    print(f'  └─{"─" * 50}─┘')

    while True:
        print()
        choice = input('  [C]ontinue  [E]dit in Notepad  [F]ull preview  [A]bort → ').strip().lower()
        if choice == 'c':
            return text
        elif choice == 'f':
            print('\n' + text + '\n')
        elif choice == 'e':
            import tempfile
            with tempfile.NamedTemporaryFile(
                mode='w', suffix='.md', delete=False, encoding='utf-8',
                prefix=f'article_{label}_'
            ) as f:
                f.write(text)
                temp_path = f.name
            print(f'  Opening in editor: {temp_path}')
            os.system(f'notepad "{temp_path}"')
            # Read back edited content
            with open(temp_path, 'r', encoding='utf-8') as f:
                text = f.read()
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            print('  ✓ Edits loaded.')
            return text
        elif choice == 'a':
            return None
        else:
            print('  Invalid choice. Enter C, E, F, or A.')


def call_gemini(prompt, stage_label=''):
    """
    Call Gemini CLI in non-interactive mode and return the response.
    Uses stdin to avoid command-line length limits on Windows.
    """
    print(f'  ⏳ Sending to Gemini CLI... (this may take a few minutes)')
    start = datetime.now()

    try:
        process = subprocess.Popen(
            GEMINI_CMD + ['-p', 'Follow the instructions provided via stdin.', '--approval-mode', 'plan'],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
        )
        stdout, stderr = process.communicate(input=prompt, timeout=GEMINI_TIMEOUT)
    except subprocess.TimeoutExpired:
        process.kill()
        process.wait()
        print('  ✗ ERROR: Gemini CLI timed out after 10 minutes.')
        return None
    except FileNotFoundError:
        print('  ✗ ERROR: npx/Gemini CLI not found. Make sure Node.js is installed.')
        return None

    elapsed = (datetime.now() - start).total_seconds()

    if process.returncode:
        print(f"ERROR: Gemini CLI exited with code {process.returncode}.")
        return None
    output = stdout.strip()

    if not output:
        print(f'  ✗ ERROR: Empty response from Gemini CLI.')
        if stderr:
            # Filter out the common "Loaded cached credentials" noise
            err_lines = [l for l in stderr.strip().split('\n')
                         if 'cached credentials' not in l.lower()
                         and 'loading extension' not in l.lower()]
            if err_lines:
                print(f'  STDERR: {chr(10).join(err_lines[:5])}')
        return None

    print(f'  ✓ Response received ({elapsed:.0f}s, {len(output)} chars)')
    return output


def markdown_to_docx(markdown_text, output_path, metadata=None):
    """
    Convert markdown text to a formatted .docx document.
    Handles headings, paragraphs, bold/italic, bullet lists, numbered lists.
    """
    doc = Document()

    # Set default font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    # Add metadata header if provided
    if metadata:
        meta_para = doc.add_paragraph()
        meta_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for key, val in metadata.items():
            run = meta_para.add_run(f'{key}: ')
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
            run = meta_para.add_run(f'{val}\n')
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
        doc.add_paragraph()  # spacer

    lines = markdown_text.split('\n')
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Skip empty lines
        if not stripped:
            i += 1
            continue

        # Headings
        if stripped.startswith('# '):
            level = 0
            text = stripped.lstrip('#').strip()
            while level < 3 and stripped[level] == '#':
                level += 1
            heading_level = min(level, 3)
            h = doc.add_heading(text, level=heading_level)
            i += 1
            continue

        # Bullet list
        if stripped.startswith('- ') or stripped.startswith('* '):
            text = stripped[2:].strip()
            p = doc.add_paragraph(style='List Bullet')
            _add_formatted_text(p, text)
            i += 1
            continue

        # Numbered list
        num_match = re.match(r'^(\d+)\.\s+(.+)', stripped)
        if num_match:
            text = num_match.group(2)
            p = doc.add_paragraph(style='List Number')
            _add_formatted_text(p, text)
            i += 1
            continue

        # Code block
        if stripped.startswith('```'):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith('```'):
                code_lines.append(lines[i])
                i += 1
            i += 1  # skip closing ```
            code_text = '\n'.join(code_lines)
            p = doc.add_paragraph()
            run = p.add_run(code_text)
            run.font.name = 'Consolas'
            run.font.size = Pt(9)
            continue

        # Regular paragraph — collect consecutive non-empty, non-special lines
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            next_line = lines[i].strip()
            if (not next_line or next_line.startswith('#') or
                    next_line.startswith('- ') or next_line.startswith('* ') or
                    next_line.startswith('```') or re.match(r'^\d+\.\s', next_line)):
                break
            para_lines.append(next_line)
            i += 1
        full_text = ' '.join(para_lines)
        p = doc.add_paragraph()
        _add_formatted_text(p, full_text)

    # Save
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    doc.save(output_path)
    return output_path


def _add_formatted_text(paragraph, text):
    """Add text with basic markdown formatting (bold, italic) to a paragraph."""
    # Pattern for **bold**, *italic*, and regular text
    parts = re.split(r'(\*\*[^*]+\*\*|\*[^*]+\*)', text)
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        elif part.startswith('*') and part.endswith('*'):
            run = paragraph.add_run(part[1:-1])
            run.italic = True
        else:
            paragraph.add_run(part)


def slugify(text, max_len=40):
    """Convert text to a filename-safe slug."""
    text = text.lower().strip()
    text = re.sub(r'[^a-z0-9\s-]', '', text)
    text = re.sub(r'[\s-]+', '-', text)
    return text[:max_len].strip('-')


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN PIPELINE
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description='Article Automation Pipeline')
    parser.add_argument('--row', type=int, help='Excel row number to process')
    parser.add_argument('--company', choices=['octoparse', 'chat4data'],
                        help='Company to write for')
    parser.add_argument('--author', default='Lazar',
                        help='Filter rows by author (default: Lazar)')
    args = parser.parse_args()

    clear_screen()
    header('ARTICLE AUTOMATION PIPELINE')

    # ── Load Excel ──
    wb = load_excel()

    # ── Select Company ──
    if args.company:
        company_key = args.company
    else:
        print('  Which company are you writing for?\n')
        print('  [1] Octoparse')
        print('  [2] Chat4Data')
        print()
        while True:
            choice = input('  Select (1/2): ').strip()
            if choice == '1':
                company_key = 'octoparse'
                break
            elif choice == '2':
                company_key = 'chat4data'
                break
            print('  Enter 1 or 2.')

    company_config = COMPANIES[company_key]
    company_name = company_config['name']

    # ── Load and Display Rows ──
    rows = get_rows_for_company(wb, company_key, author_filter=args.author)
    if not rows:
        print(f'\n  No rows found for author "{args.author}" in {company_name}.')
        rows = get_rows_for_company(wb, company_key)
        if not rows:
            print(f'  No rows found at all in sheet "{company_config["sheet"]}".')
            sys.exit(1)
        print(f'  Showing all {len(rows)} rows instead.\n')

    header(f'{company_name.upper()} — ASSIGNED ARTICLES ({len(rows)} rows)')
    display_rows(rows, company_name)

    # ── Select Row ──
    if args.row:
        selected_row = args.row
    else:
        print()
        while True:
            try:
                selected_row = int(input('  Enter row number: ').strip())
                break
            except ValueError:
                print('  Enter a valid number.')

    # Find the row data
    data = None
    for row in rows:
        if row['row_num'] == selected_row:
            data = row
            break
    if not data:
        # Try loading without author filter
        all_rows = get_rows_for_company(wb, company_key)
        for row in all_rows:
            if row['row_num'] == selected_row:
                data = row
                break
    if not data:
        print(f'\n  ERROR: Row {selected_row} not found.')
        sys.exit(1)

    header(f'SELECTED ARTICLE — ROW {selected_row}')
    display_article_data(data, company_name)

    # ═══════════════════════════════════════════════════════════════════════
    # STAGE 1: STRUCTURE GUIDELINE
    # ═══════════════════════════════════════════════════════════════════════
    header('STAGE 1: STRUCTURE GUIDELINE')

    prompt1 = assemble_prompt(STRUCTURE_PROMPT, data, company_key)
    prompt1 = review_text(prompt1, label='structure-prompt')
    if prompt1 is None:
        print('  Aborted.')
        sys.exit(0)

    guideline = call_gemini(prompt1, 'structure')
    if not guideline:
        print('  Failed to get structure guideline. Exiting.')
        sys.exit(1)

    header('STRUCTURE GUIDELINE — REVIEW')
    guideline = review_text(guideline, label='structure-guideline')
    if guideline is None:
        print('  Aborted.')
        sys.exit(0)

    # Option to save guideline and stop
    print()
    choice = input('  [C]ontinue to draft  [S]ave guideline & stop → ').strip().lower()
    if choice == 's':
        slug = slugify(data['primary_keyword'])
        out_path = os.path.join(OUTPUT_DIR, f'{company_key}_{slug}_guideline.md')
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        with open(out_path, 'w', encoding='utf-8') as f:
            f.write(guideline)
        print(f'  ✓ Guideline saved to: {out_path}')
        sys.exit(0)

    # ═══════════════════════════════════════════════════════════════════════
    # STAGE 2: ARTICLE DRAFT
    # ═══════════════════════════════════════════════════════════════════════
    header('STAGE 2: ARTICLE DRAFT')

    prompt2 = assemble_prompt(
        DRAFT_PROMPT, data, company_key,
        structure_guideline=guideline
    )
    prompt2 = review_text(prompt2, label='draft-prompt')
    if prompt2 is None:
        print('  Aborted.')
        sys.exit(0)

    draft = call_gemini(prompt2, 'draft')
    if not draft:
        print('  Failed to get article draft. Exiting.')
        sys.exit(1)

    header('ARTICLE DRAFT — REVIEW')
    draft = review_text(draft, label='article-draft')
    if draft is None:
        print('  Aborted.')
        sys.exit(0)

    # ═══════════════════════════════════════════════════════════════════════
    # STAGE 3: HUMANIZE
    # ═══════════════════════════════════════════════════════════════════════
    header('STAGE 3: HUMANIZE')

    print('  Humanize the article to remove AI writing patterns?')
    choice = input('  [Y]es  [N]o (keep as-is) → ').strip().lower()

    if choice == 'y':
        humanize_prompt = HUMANIZE_PROMPT.format(article_draft=draft)
        humanized = call_gemini(humanize_prompt, 'humanize')
        if humanized:
            draft = humanized
            print()
            draft = review_text(draft, label='humanized-article')
            if draft is None:
                print('  Aborted.')
                sys.exit(0)
        else:
            print('  ⚠ Humanize failed. Proceeding with original draft.')

    # ═══════════════════════════════════════════════════════════════════════
    # STAGE 4: SAVE OUTPUT
    # ═══════════════════════════════════════════════════════════════════════
    header('SAVING OUTPUT')

    slug = slugify(data['primary_keyword'])
    date_str = datetime.now().strftime('%Y-%m-%d')
    base_name = f'{company_key}_{slug}_{date_str}'

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Save markdown
    md_path = os.path.join(OUTPUT_DIR, f'{base_name}.md')
    with open(md_path, 'w', encoding='utf-8') as f:
        f.write(draft)
    print(f'  ✓ Markdown saved: {md_path}')

    # Save .docx
    docx_path = os.path.join(OUTPUT_DIR, f'{base_name}.docx')
    metadata = {
        'Company': company_name,
        'Primary Keyword': data['primary_keyword'],
        'Blog Type': data.get('blog_type', ''),
        'Author': data.get('author', ''),
        'Generated': date_str,
    }
    markdown_to_docx(draft, docx_path, metadata=metadata)
    print(f'  ✓ DOCX saved:     {docx_path}')

    # Save guideline alongside
    guide_path = os.path.join(OUTPUT_DIR, f'{base_name}_guideline.md')
    with open(guide_path, 'w', encoding='utf-8') as f:
        f.write(guideline)
    print(f'  ✓ Guideline saved: {guide_path}')

    word_count = len(draft.split())
    print(f'\n  📊 Approximate word count: {word_count}')
    print(f'\n  ✅ Done! Open {docx_path} to review your article.\n')


if __name__ == '__main__':
    main()
