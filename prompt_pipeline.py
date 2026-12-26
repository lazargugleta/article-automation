"""
Prompt Pipeline
===============
Reads article assignments from Excel and generates two prompts:
1) Gemini prompt to create an outline
2) Claude prompt to draft the article using the outline

Usage:
    python prompt_pipeline.py
    python prompt_pipeline.py --row 9 --company octoparse
    python prompt_pipeline.py --row 9 --company octoparse --guideline-file output/guideline.md
"""

import argparse
import os
import sys
from datetime import datetime
import subprocess
import shutil
import json
import urllib.request
import urllib.error
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

EXCEL_FILE = "Blog Keyword List for Chat4Data & Octoparse.xlsx"
OUTPUT_DIR = "output/prompts"
HEADER_ROW = 2
GEMINI_CMD = [shutil.which("npx") or "npx", "-y", "@google/gemini-cli"]
GEMINI_TIMEOUT = 600
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY", "")
OPENROUTER_API_URL = "https://openrouter.ai/api/v1/chat/completions"
OPENROUTER_DEFAULT_MODEL = "z-ai/glm-4.5-air:free"
OPENROUTER_TIMEOUT = 180
RAG_DOCS_DIR = "rag_articles"
RAG_TOP_K = 5
RAG_CHUNK_WORDS = 180
RAG_CHUNK_OVERLAP = 40
CLAUDE_PROJECT_INSTRUCTIONS_DIR = "claude_project_instructions"

STYLE_LINK_PRIMARY = (
    "https://pub.towardsai.net/polars-just-got-even-faster-7a91d7b5a26c"
    "?sk=2d69c40670cf28bbd866683cb8542bc6"
)

COMPANIES = {
    "octoparse": {
        "name": "Octoparse",
        "sheet": "Octoparse Blog Keywords",
        "style_link_secondary": "https://www.octoparse.com/blog/claude-can-scrape-websites",
        "product_info_block": """\
Product Information for Reference
Official website: https://www.octoparse.com/
Product features: About Octoparse
Tutorials: https://helpcenter.octoparse.com/en
Templates: https://www.octoparse.com/template
Blogs: https://www.octoparse.com/blog
""",
    },
    "chat4data": {
        "name": "Chat4Data",
        "sheet": "Chat4Data Blog Keywords",
        "style_link_secondary": "",
        "product_info_block": """\
Product Information for Reference
Official website: https://chat4data.ai/
Docs/help center: https://chat4data.notion.site/Chat4Data-Knowledge-Base-201f2a5316eb807b8b62f22b224ffb61
Blogs/templates: https://chat4data.ai/blog
""",
    },
}

# Column mapping (1-indexed, matching Excel)
COL = {
    "category": 1,
    "primary_keyword": 2,
    "keyword_group": 3,
    "author": 4,
    "deadline": 5,
    "blog_type": 6,
    "title": 7,
    "blog_reference": 8,
    "intent": 9,
    "volume": 10,
    "kd": 11,
    "cpc": 12,
    "serp_features": 13,
    "brief": 14,
    "semrush_kw": 15,
    "notes": 16,
}

QUALITY_CHECKLIST_TEMPLATE = """\
Quality Checklist (Guidance)
Content Quality:
- Each section adds new, specific information (no repetition)
- A beginner can follow without prior automation knowledge
- Examples are concrete and relevant (not generic)
- The conclusion ties back to the introduction
SEO & E-E-A-T:
- Primary keyword appears in title, intro, one H2, conclusion, meta description
- Use data-driven narratives where possible; reduce fluff
- Cite or reference credible sources when making claims
Brand Integration ({company_name}):
- Mention {company_name} 3-5 times naturally throughout
- Always include {company_name} alongside 2+ competitors when naming tools
- Focus on the problem solved, not a feature list
- The article should still be valuable if {company_name} is removed
"""

CLAUDE_GUIDELINE_EDITORIAL_RULES = """\
Editorial Guardrails (must shape the outline)
- BLUF in the introduction: the core recommendation/answer must be obvious in the first 2-3 sentences.
- Include all brief keywords in the outline. Every keyword must map to a section, heading, FAQ, or explicit mention plan.
- Do not introduce tools/brands/concepts in intro unless they are covered later in the body.
- Avoid repetitive section framing. Use varied section intents and heading patterns.
- Prioritize short, readable sentence style in planned section notes (no long chained sentence guidance).
- Use publication-date-correct tense. Do not frame the current publication year as the future.

Structure and SEO requirements for the outline
- Include a dedicated "Quick Answer" section near the top:
  Hook -> category breakdown with concrete tool names -> one recommended action.
- Plan 3-5 internal links to related articles with suggested anchor opportunities.
- Include a meta description requirement: primary keyword + brand names + specificity, <= 155 chars.
- Force primary keyword placement plan: H1, first 100 words, and Quick Answer section.
- If comparison content exists, include a comparison table with high-information columns (for example: Works With, Pricing Tier, Best For, Limits).
- Include FAQ section focused on installation/how-to intent, with complete standalone answers.

Pre-submit checks to include in the guideline output
- Broken sentence check (readability/grammar pass).
- Repeated phrase scan.
- Brand/tool mention consistency check (intro mention must be explained in body).
- AI-detection risk check and rewrite note.
- Internal link opportunity audit section by section.
- Readability check: short paragraphs, short sentences, explain jargon.
"""

CLAUDE_PROJECT_INSTRUCTIONS_BASE = """\
# Claude Project Instructions

You are writing technical SEO articles for {company_name}.

Global writing rules:
- Do not use middle line.
- Write naturally, precise, and practical.
- Keep sentences short and direct.
- Avoid filler and repetition.
- If you mention a tool/brand in intro, cover it in body.
- Use publication-date-correct tense.
- Prefer concrete comparisons over generic claims.

SEO/editorial requirements:
- BLUF in first 2-3 sentences.
- Keep primary keyword in H1, first 100 words, and Quick Answer.
- Include complete FAQ answers (self-contained).
- Add internal linking opportunities where relevant.
- Keep readability high: short paragraphs, no unexplained jargon.

Trust rules:
- Verify factual claims when uncertain.
- Do not fabricate product capabilities, pricing, or policy details.
- If brief conflicts with existing constraints, follow the brief and flag ambiguity.

When article-specific prompt is provided:
- Treat project instructions as baseline.
- Prioritize article-specific constraints, keyword list, and provided outline.
- Output only the requested deliverable format.
"""

CLAUDE_PROJECT_COMPANY_RULES = {
    "octoparse": """\
Company-specific rules (Octoparse):
- Keep Octoparse positioning grounded in real workflow value (no-code scraping, templates, practical setup).
- Mention competitors where comparison is requested, but keep Octoparse evaluation evidence-based.
- Do not promise unsupported product capabilities.
""",
    "chat4data": """\
Company-specific rules (Chat4Data):
- Keep Chat4Data positioning grounded in practical AI-assisted extraction use cases.
- Mention competitors where comparison is requested, but keep Chat4Data evaluation evidence-based.
- Do not promise unsupported product capabilities.
""",
}

ARTICLE_REVIEW_CHECKLIST = """\
BEFORE YOU WRITE
- BLUF (Bottom Line Up Front): Put the recommendation or answer in the first 2-3 sentences.
- Cover every keyword on the brief. Each keyword should map to a section, heading, or natural mention.
- Do not use middle line.

WHILE YOU WRITE
- Don't mention anything you don't cover.
- Vary framing across sections. Rewrite repeated sentence templates.
- Keep sentences short. Split long sentences.
- Match tense to publication date.
- Write complete sentences.

STRUCTURE & SEO
- Quick Answer section: Hook -> category breakdown with tool names -> single recommended action.
- Internal links: Add 3-5 related links on the blog.
- Meta description: Primary keyword + brand names + specificity, within 155 chars.
- Primary keyword placement: H1, first 100 words, and Quick Answer.
- Comparison tables: Add useful columns when data supports it.
- FAQs: Target "how to" and installation-type queries; make answers self-contained.

BEFORE YOU SUBMIT
- Proofread for broken sentences.
- Search for repeated phrases.
- Verify every tool/brand mention for coverage and factual accuracy.
- Check AI detection and rewrite where needed.
- Audit internal link opportunities section by section.
- Keep readability high: short paragraphs, short sentences, explain jargon.
"""

CLAUDE_STRUCTURE_PROMPT = """\
I am writing a technical article for the company {company_name}.
Use /humanize skill to make it sound more human.
Do not use middle line.
Adopt my writing style from my previous blogs: {style_link_primary}.
{style_link_secondary_line}.

Make a structure guideline (just titles and how many words per section) based on these directions (between {min_words}-{max_words} words):
Category: {category}
Blog Type: {blog_type}
Title: {title}
Author: {author}
Primary Keyword: {primary_keyword}
Secondary Keywords:
{secondary_keywords}
Search Intent(s):
{search_intents}
Keyword Metrics Across This Topic Block:
{keyword_metrics}
SEMrush KW Overview:
{semrush_kw_overview}
Brief writing guide:
{brief}
Reference(s):
{blog_reference}
Additional Notes / Constraints:
{notes}

Additionally for structure:
- Add meta description at the beginning (up 150 characters)
- Keep learning after conclusion (make user want to learn more and read other articles)
- 5 FAQs about the topic at the end (with question and short answer)

General Guidelines (apply when relevant):
- Use internal linking if provided in the brief/notes; otherwise suggest 2-3 relevant internal links.
- If the brief/notes list cannibalization risks (URLs/keywords), avoid overlap and keep the outline clearly differentiated.
- If a do-not-do list exists, respect it explicitly.

Editorial Guardrails:
{editorial_rules}

{quality_checklist}
{product_info_block}

Output as text.

"""

GEMINI_DRAFT_PROMPT = """\
Project context:
- Claude Project Instructions are already loaded separately.
- Use this prompt only for article-specific requirements.

Write the full article based on these directions (between {min_words}-{max_words} words):
Company: {company_name}
Category: {category}
Blog Type: {blog_type}
Title: {title}
Author: {author}
Primary Keyword: {primary_keyword}
Secondary Keywords:
{secondary_keywords}
Search Intent(s):
{search_intents}
Keyword Metrics Across This Topic Block:
{keyword_metrics}
SEMrush KW Overview:
{semrush_kw_overview}
Brief writing guide:
{brief}
Reference(s):
{blog_reference}
Additional Notes / Constraints:
{notes}
---------------------------------------------------------------------
Article structure guideline:
{structure_guideline}

Output:
- Full article in markdown only.
- Do not include meta commentary.

"""


def read_cell(ws, row, col_name):
    """Read a cell value, returning empty string for None/placeholder values."""
    val = ws.cell(row=row, column=COL[col_name]).value
    if val is None:
        return ""
    val = str(val).strip()
    if val in ("/", "-", "N/A", "n/a", "", "(see the guidelines)"):
        return ""
    return val


def load_excel():
    if not os.path.exists(EXCEL_FILE):
        print(f"ERROR: Excel file not found: {EXCEL_FILE}")
        print(f"       Make sure the file is in: {os.getcwd()}")
        sys.exit(1)
    return openpyxl.load_workbook(EXCEL_FILE)


def get_rows_for_company(wb, company_key, author_filter=None):
    config = COMPANIES[company_key]
    ws = wb[config["sheet"]]
    rows = []
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        pk = read_cell(ws, r, "primary_keyword")
        if not pk:
            continue
        author = read_cell(ws, r, "author")
        if author_filter and author_filter.lower() not in author.lower():
            continue
        rows.append(
            {
                "row_num": r,
                "category": read_cell(ws, r, "category"),
                "primary_keyword": pk,
                "keyword_group": read_cell(ws, r, "keyword_group"),
                "author": author,
                "deadline": read_cell(ws, r, "deadline"),
                "blog_type": read_cell(ws, r, "blog_type"),
                "title": read_cell(ws, r, "title"),
                "blog_reference": read_cell(ws, r, "blog_reference"),
                "intent": read_cell(ws, r, "intent"),
                "volume": read_cell(ws, r, "volume"),
                "kd": read_cell(ws, r, "kd"),
                "cpc": read_cell(ws, r, "cpc"),
                "serp_features": read_cell(ws, r, "serp_features"),
                "brief": read_cell(ws, r, "brief"),
                "semrush_kw": read_cell(ws, r, "semrush_kw"),
                "notes": read_cell(ws, r, "notes"),
            }
        )
    return rows


def get_row_data(ws, row_num):
    """Read all mapped columns for a single row."""
    return {
        "row_num": row_num,
        "category": read_cell(ws, row_num, "category"),
        "primary_keyword": read_cell(ws, row_num, "primary_keyword"),
        "keyword_group": read_cell(ws, row_num, "keyword_group"),
        "author": read_cell(ws, row_num, "author"),
        "deadline": read_cell(ws, row_num, "deadline"),
        "blog_type": read_cell(ws, row_num, "blog_type"),
        "title": read_cell(ws, row_num, "title"),
        "blog_reference": read_cell(ws, row_num, "blog_reference"),
        "intent": read_cell(ws, row_num, "intent"),
        "volume": read_cell(ws, row_num, "volume"),
        "kd": read_cell(ws, row_num, "kd"),
        "cpc": read_cell(ws, row_num, "cpc"),
        "serp_features": read_cell(ws, row_num, "serp_features"),
        "brief": read_cell(ws, row_num, "brief"),
        "semrush_kw": read_cell(ws, row_num, "semrush_kw"),
        "notes": read_cell(ws, row_num, "notes"),
    }


def display_rows(rows, company_name):
    print(f'  {"Row":>4}  {"Primary Keyword":<40} {"Type":<14} {"Deadline":<12}')
    print(f'  {"-"*4}  {"-"*40} {"-"*14} {"-"*12}')
    for row in rows:
        pk = row["primary_keyword"][:38]
        bt = row["blog_type"][:12] if row["blog_type"] else "-"
        dl = row["deadline"][:10] if row["deadline"] else "-"
        print(f'  {row["row_num"]:>4}  {pk:<40} {bt:<14} {dl:<12}')


def slugify(text, max_len=40):
    text = text.lower().strip()
    text = "".join(ch if ch.isalnum() or ch in (" ", "-") else "" for ch in text)
    text = "-".join(text.split())
    return text[:max_len].strip("-")


def _dedupe_preserve_order(items):
    seen = set()
    out = []
    for item in items:
        if not item:
            continue
        if item in seen:
            continue
        seen.add(item)
        out.append(item)
    return out


def _first_non_empty(rows, field_name, fallback=""):
    for row in rows:
        value = row.get(field_name, "")
        if value:
            return value
    return fallback


def _join_unique_blocks(values, fallback="None"):
    cleaned = _dedupe_preserve_order([value.strip() for value in values if value and value.strip()])
    return "\n\n".join(cleaned) if cleaned else fallback


def build_claude_project_instructions(company_key):
    config = COMPANIES[company_key]
    base = CLAUDE_PROJECT_INSTRUCTIONS_BASE.format(company_name=config["name"]).strip()
    company_rules = CLAUDE_PROJECT_COMPANY_RULES.get(company_key, "").strip()
    return f"{base}\n\n{company_rules}\n"


def ensure_claude_project_instructions_file(company_key, directory=CLAUDE_PROJECT_INSTRUCTIONS_DIR):
    """Create/update Claude project instructions file for a specific company."""
    instructions_dir = Path(directory)
    instructions_dir.mkdir(parents=True, exist_ok=True)
    file_name = f"{company_key}_project_instructions.md"
    instructions_path = instructions_dir / file_name
    instructions_text = build_claude_project_instructions(company_key)
    instructions_path.write_text(instructions_text, encoding="utf-8")
    return instructions_path


def ensure_all_claude_project_instruction_files():
    paths = {}
    for company_key in COMPANIES:
        paths[company_key] = ensure_claude_project_instructions_file(company_key)
    return paths


def ensure_rag_dir(path=RAG_DOCS_DIR):
    """Create local RAG folder if missing."""
    rag_path = Path(path)
    rag_path.mkdir(parents=True, exist_ok=True)
    readme_path = rag_path / "README.txt"
    if not readme_path.exists():
        readme_path.write_text(
            "Put your old .docx articles in this folder.\n"
            "The pipeline retrieves relevant excerpts and injects them into prompts.\n",
            encoding="utf-8",
        )
    return rag_path


def _tokenize(text):
    return re.findall(r"[a-z0-9]+", text.lower())


def _read_docx_text(docx_path):
    try:
        with zipfile.ZipFile(docx_path) as archive:
            xml_bytes = archive.read("word/document.xml")
    except Exception:  # noqa: BLE001
        return ""
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return ""

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    paragraphs = []
    for para in root.findall(".//w:p", ns):
        texts = [t.text for t in para.findall(".//w:t", ns) if t.text]
        if texts:
            paragraphs.append("".join(texts).strip())
    return "\n".join([p for p in paragraphs if p])


def _chunk_text(text, chunk_words=RAG_CHUNK_WORDS, overlap_words=RAG_CHUNK_OVERLAP):
    words = text.split()
    if not words:
        return []
    chunks = []
    step = max(1, chunk_words - overlap_words)
    for start in range(0, len(words), step):
        chunk = words[start : start + chunk_words]
        if not chunk:
            continue
        chunks.append(" ".join(chunk))
        if start + chunk_words >= len(words):
            break
    return chunks


def retrieve_rag_context(query_text, rag_dir=RAG_DOCS_DIR, top_k=RAG_TOP_K):
    rag_path = ensure_rag_dir(rag_dir)
    docx_files = sorted(rag_path.glob("*.docx"))
    if not docx_files:
        return "No local RAG articles found yet in rag_articles/."

    query_tokens = _tokenize(query_text)
    if not query_tokens:
        return "RAG query was empty."
    query_set = set(query_tokens)

    scored_chunks = []
    for docx_file in docx_files:
        text = _read_docx_text(docx_file)
        if not text:
            continue
        chunks = _chunk_text(text)
        for chunk in chunks:
            chunk_tokens = _tokenize(chunk)
            if not chunk_tokens:
                continue
            token_counts = {}
            for token in chunk_tokens:
                token_counts[token] = token_counts.get(token, 0) + 1
            score = sum(token_counts.get(token, 0) for token in query_set)
            if score <= 0:
                continue
            scored_chunks.append((score, docx_file.name, chunk))

    if not scored_chunks:
        return "No relevant RAG excerpts matched the current topic."

    scored_chunks.sort(key=lambda item: item[0], reverse=True)
    top_chunks = scored_chunks[:top_k]
    lines = []
    for idx, (score, source, chunk) in enumerate(top_chunks, start=1):
        lines.append(f"[{idx}] Source: {source} (score: {score})")
        lines.append(chunk)
        lines.append("")
    return "\n".join(lines).strip()


def get_topic_block_rows(ws, start_row):
    """Return the selected primary row and all continuation rows until the next primary."""
    rows = []
    for row_num in range(start_row, ws.max_row + 1):
        primary_keyword = read_cell(ws, row_num, "primary_keyword")
        if row_num != start_row and primary_keyword:
            break
        rows.append(get_row_data(ws, row_num))
    return rows


def _build_keyword_metrics_block(topic_rows):
    lines = []
    for index, row in enumerate(topic_rows):
        keyword_label = row.get("primary_keyword") if index == 0 else row.get("keyword_group")
        keyword_label = keyword_label or row.get("primary_keyword") or "(unlabeled keyword)"
        parts = [f"Keyword: {keyword_label}"]
        if row.get("intent"):
            parts.append(f"Intent: {row['intent']}")
        if row.get("volume"):
            parts.append(f"Volume: {row['volume']}")
        if row.get("kd"):
            parts.append(f"KD: {row['kd']}")
        if row.get("cpc"):
            parts.append(f"CPC: {row['cpc']}")
        if row.get("serp_features"):
            parts.append(f"SERP Features: {row['serp_features']}")
        lines.append(" | ".join(parts))
    return "\n".join(_dedupe_preserve_order(lines))


def build_topic_data(ws, start_row):
    """Merge the selected topic block into the prompt payload."""
    topic_rows = get_topic_block_rows(ws, start_row)
    primary_keyword = _first_non_empty(topic_rows, "primary_keyword")
    secondary_keywords = _dedupe_preserve_order(
        [row.get("keyword_group", "") for row in topic_rows if row.get("keyword_group")]
    )
    if not secondary_keywords:
        secondary_keywords = [primary_keyword]

    return {
        "row_num": start_row,
        "category": _first_non_empty(topic_rows, "category"),
        "primary_keyword": primary_keyword,
        "author": _first_non_empty(topic_rows, "author"),
        "deadline": _first_non_empty(topic_rows, "deadline"),
        "blog_type": _first_non_empty(topic_rows, "blog_type"),
        "title": _first_non_empty(topic_rows, "title"),
        "blog_reference": _join_unique_blocks(
            [row.get("blog_reference", "") for row in topic_rows], fallback="None provided"
        ),
        "brief": _join_unique_blocks(
            [row.get("brief", "") for row in topic_rows], fallback="None provided"
        ),
        "notes": _join_unique_blocks(
            [row.get("notes", "") for row in topic_rows], fallback="None"
        ),
        "secondary_keywords": "\n".join(secondary_keywords),
        "search_intents": "\n".join(
            _dedupe_preserve_order([row.get("intent", "") for row in topic_rows if row.get("intent")])
        )
        or "Not provided",
        "semrush_kw_overview": _join_unique_blocks(
            [row.get("semrush_kw", "") for row in topic_rows], fallback="None provided"
        ),
        "keyword_metrics": _build_keyword_metrics_block(topic_rows) or "Not provided",
    }


def build_prompt_values(
    data,
    company_key,
    min_words=1500,
    max_words=2800,
):
    config = COMPANIES[company_key]
    style_link_secondary = config.get("style_link_secondary", "")
    style_link_secondary_line = ""
    if style_link_secondary:
        style_link_secondary_line = (
            "Another article from before you can use to see the structure and style "
            f"{style_link_secondary}."
        )
    else:
        style_link_secondary_line = ""

    values = {
        "company_name": config["name"],
        "style_link_primary": STYLE_LINK_PRIMARY,
        "style_link_secondary_line": style_link_secondary_line,
        "category": data.get("category") or "Not provided",
        "blog_type": data.get("blog_type") or "general",
        "title": data.get("title") or "(use the provided title or create a strong one)",
        "author": data.get("author") or "Not provided",
        "deadline": data.get("deadline") or "Not provided",
        "primary_keyword": data.get("primary_keyword") or "",
        "secondary_keywords": data.get("secondary_keywords")
        or data.get("keyword_group")
        or data.get("primary_keyword")
        or "",
        "search_intents": data.get("search_intents") or data.get("intent") or "Informational",
        "keyword_metrics": data.get("keyword_metrics") or "Not provided",
        "semrush_kw_overview": data.get("semrush_kw_overview")
        or data.get("semrush_kw")
        or "None provided",
        "brief": data.get("brief") or "None provided",
        "blog_reference": data.get("blog_reference") or "None provided",
        "notes": data.get("notes") or "None",
        "min_words": min_words,
        "max_words": max_words,
        "quality_checklist": QUALITY_CHECKLIST_TEMPLATE.format(
            company_name=config["name"]
        ),
        "editorial_rules": CLAUDE_GUIDELINE_EDITORIAL_RULES,
        "product_info_block": config["product_info_block"],
    }
    return values


def read_guideline_from_file(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return f.read().strip()
    except (OSError, UnicodeError) as exc:
        print(f"ERROR: Could not read guideline file: {exc}")
        return ""


def read_guideline_from_stdin():
    print()
    print("Paste the Gemini outline below.")
    print("When finished, enter a single line with END.")
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    return "\n".join(lines).strip()


def save_text(path, text):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


def call_gemini(prompt):
    print("Sending to Gemini CLI (this can take a few minutes)...")
    try:
        process = subprocess.Popen(
            GEMINI_CMD + ["-p", "Follow the instructions provided via stdin.", "--approval-mode", "plan"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
        )
        stdout, stderr = process.communicate(input=prompt, timeout=GEMINI_TIMEOUT)
    except subprocess.TimeoutExpired:
        process.kill()
        process.wait()
        print("ERROR: Gemini CLI timed out.")
        return None
    except FileNotFoundError:
        print("ERROR: npx/Gemini CLI not found. Make sure Node.js is installed.")
        return None

    if process.returncode:
        print(f"ERROR: Gemini CLI exited with code {process.returncode}.")
        return None
    output = stdout.strip()
    if not output:
        print("ERROR: Empty response from Gemini CLI.")
        if stderr:
            print(stderr.strip()[:500])
        return None
    return output


def call_openrouter_review(
    article_text,
    api_key=OPENROUTER_API_KEY,
    model=OPENROUTER_DEFAULT_MODEL,
    checklist=ARTICLE_REVIEW_CHECKLIST,
    context_note="",
):
    """Send article text to OpenRouter and return revision guidance."""
    if not article_text.strip():
        return None, "Article text is empty."
    if not api_key.strip():
        return None, "OpenRouter API key is required."

    system_prompt = (
        "You are a strict technical editor. Analyze the article against the checklist and "
        "return concrete, actionable fixes."
    )
    user_prompt = f"""\
Do not use middle line.

Checklist:
{checklist}

Context:
{context_note or "No extra context provided."}

Article:
{article_text}

Output format:
1) Overall verdict (pass/fail and why in 2-4 lines)
2) Must-fix issues (highest impact first)
3) Recommended improvements
4) Section-by-section edits:
- Quote short problematic snippet
- Explain why it fails checklist
- Provide exact rewrite suggestion
5) Final pre-submit checklist with [x]/[ ] marks
"""
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "temperature": 0.2,
    }
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        OPENROUTER_API_URL,
        data=data,
        method="POST",
        headers={
            "Authorization": f"Bearer {api_key.strip()}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://local.prompt-pipeline",
            "X-Title": "Prompt Pipeline Reviewer",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=OPENROUTER_TIMEOUT) as resp:
            body = resp.read().decode("utf-8", errors="replace")
        parsed = json.loads(body)
        choices = parsed.get("choices", [])
        if not choices:
            return None, "OpenRouter returned no choices."
        message = choices[0].get("message", {})
        content = message.get("content", "")
        if isinstance(content, list):
            parts = [item.get("text", "") for item in content if isinstance(item, dict)]
            content = "\n".join(parts).strip()
        if not content:
            return None, "OpenRouter response content is empty."
        return content, None
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")
        return None, f"OpenRouter HTTP {exc.code}: {err_body[:500]}"
    except urllib.error.URLError as exc:
        return None, f"OpenRouter network error: {exc.reason}"
    except Exception as exc:  # noqa: BLE001
        return None, f"OpenRouter error: {exc}"


def main():
    parser = argparse.ArgumentParser(description="Prompt Pipeline")
    parser.add_argument("--row", type=int, help="Excel row number to process")
    parser.add_argument("--company", choices=["octoparse", "chat4data"])
    parser.add_argument("--author", default="Lazar", help="Filter rows by author")
    parser.add_argument("--guideline-file", help="Use this outline in the article prompt, even when also running Gemini")
    parser.add_argument("--min-words", type=int, default=1500)
    parser.add_argument("--max-words", type=int, default=3000)
    parser.add_argument(
        "--run-gemini",
        action="store_true",
        help="Generate and save the outline with Gemini CLI before building the Claude prompt",
    )
    args = parser.parse_args()

    wb = load_excel()

    if args.company:
        company_key = args.company
    else:
        print("Which company are you writing for?\n")
        print("  [1] Octoparse")
        print("  [2] Chat4Data")
        print()
        while True:
            choice = input("Select (1/2): ").strip()
            if choice == "1":
                company_key = "octoparse"
                break
            if choice == "2":
                company_key = "chat4data"
                break
            print("Enter 1 or 2.")

    company_name = COMPANIES[company_key]["name"]
    instructions_path = ensure_claude_project_instructions_file(company_key)
    print(f"Claude project instructions file ({company_name}): {instructions_path}")

    rows = get_rows_for_company(wb, company_key, author_filter=args.author)
    if not rows:
        print(f'No rows found for author "{args.author}" in {company_name}.')
        rows = get_rows_for_company(wb, company_key)
        if not rows:
            print(f'No rows found at all in sheet "{COMPANIES[company_key]["sheet"]}".')
            sys.exit(1)
        print(f"Showing all {len(rows)} rows instead.\n")

    print(f"{company_name.upper()} - ASSIGNED ARTICLES ({len(rows)} rows)")
    display_rows(rows, company_name)

    if args.row:
        selected_row = args.row
    else:
        print()
        while True:
            try:
                selected_row = int(input("Enter row number: ").strip())
                break
            except ValueError:
                print("Enter a valid number.")

    data = None
    for row in rows:
        if row["row_num"] == selected_row:
            data = row
            break
    if not data:
        all_rows = get_rows_for_company(wb, company_key)
        for row in all_rows:
            if row["row_num"] == selected_row:
                data = row
                break
    if not data:
        print(f"ERROR: Row {selected_row} not found.")
        sys.exit(1)

    ws = wb[COMPANIES[company_key]["sheet"]]
    topic_data = build_topic_data(ws, selected_row)

    values = build_prompt_values(
        topic_data,
        company_key,
        min_words=args.min_words,
        max_words=args.max_words,
    )

    gemini_outline_prompt = CLAUDE_STRUCTURE_PROMPT.format(**values)

    slug = slugify(topic_data["primary_keyword"])
    date_str = datetime.now().strftime("%Y-%m-%d")
    base_name = f"{company_key}_{slug}_{date_str}"

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    gemini_outline_path = os.path.join(OUTPUT_DIR, f"{base_name}_gemini_outline_prompt.txt")
    save_text(gemini_outline_path, gemini_outline_prompt)
    print(f"\nSaved Gemini outline prompt: {gemini_outline_path}")

    guideline_text = ""
    if args.guideline_file:
        guideline_text = read_guideline_from_file(args.guideline_file)
        if not guideline_text:
            parser.error("The supplied outline must be a readable, non-empty UTF-8 file.")

    if args.run_gemini:
        outline = call_gemini(gemini_outline_prompt)
        if not outline:
            sys.exit(1)
        outline_path = os.path.join(OUTPUT_DIR, f"{base_name}_gemini_outline.md")
        save_text(outline_path, outline)
        print(f"Saved Gemini outline: {outline_path}")
        guideline_text = guideline_text or outline

    if not guideline_text:
        guideline_text = read_guideline_from_stdin()

    if not guideline_text:
        guideline_text = "<<PASTE_GEMINI_OUTLINE_HERE>>"

    values["structure_guideline"] = guideline_text
    claude_article_prompt = GEMINI_DRAFT_PROMPT.format(**values)
    claude_prompt_path = os.path.join(OUTPUT_DIR, f"{base_name}_claude_article_prompt.txt")
    save_text(claude_prompt_path, claude_article_prompt)
    print(f"Saved Claude article prompt: {claude_prompt_path}")


if __name__ == "__main__":
    main()
