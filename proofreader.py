# -*- coding: utf-8 -*-
"""
My Press Engine - Multilingual Editorial Proofreader & Report Generator
Author: Ferencz Lazar-Mand
Year: 2026

Performs automated grammar, spelling, and style audits across multiple languages
(English, Romanian, Hungarian, German, French, Spanish, Italian, Portuguese).
Supports local `language_tool_python` with automatic fallback to the public
LanguageTool API, filters out editorial Markdown/Obsidian tags, applies
language-specific rule exclusions, and honors custom author exception lists.
"""

import re
import json
import urllib.request
import urllib.parse
from datetime import datetime

try:
    import language_tool_python
    HAS_LOCAL_LT = True
except ImportError:
    HAS_LOCAL_LT = False


SUPPORTED_LANGUAGES = {
    "None (Skip Proofreading)": None,
    "English (US)": "en-US",
    "English (UK)": "en-GB",
    "Romanian (ro)": "ro",
    "Hungarian (hu)": "hu",
    "German (de-DE)": "de-DE",
    "French (fr)": "fr",
    "Spanish (es)": "es",
    "Italian (it)": "it",
    "Portuguese (pt-PT)": "pt-PT"
}

# Language-specific false-positive rule exclusions (adapted for literary & journalistic prose)
DEFAULT_IGNORED_RULES = {
    "en": {
        "CAFE_DIACRITIC", "NOUN_AROUND_IT", "IN_THIS_MOMENT",
        "BEEN_PART_AGREEMENT", "OUTSIDE_OF", "ACCEPT_EXCEPT",
        "COMMA_COMPOUND_SENTENCE_2", "EN_WORD_COHERENCY",
        "UPPERCASE_SENTENCE_START",      # Avoid false alerts on dialogue lines
        "COMMA_PARENTHESIS_WHITESPACE",
        "A_TRIP_TO"
    },
    "ro": {
        "UPPERCASE_SENTENCE_START", "CACOFONIE__PUL_A",
        "CACOFONIE__CU_RU", "CACOFONIE__CO_CO", "CACOFONIE__CA",
        "COMMA_PARENTHESIS_WHITESPACE", "PLEONASM__MAI",
        "ANI_DE_ZILE", "TU_FACUI"
    }
}

LT_PUBLIC_API = "https://languagetool.org"


def _strip_editorial_markup(text):
    """
    Removes custom editorial tags, Obsidian links, footnote markers,
    and Markdown formatting symbols so LanguageTool audits only clean prose.
    """
    cleaned = re.sub(r'\[[A-Z0-9_]+\]', '', text)
    cleaned = re.sub(r'\[\[.*?#\^[a-zA-Z0-9_-]+(?:\|.*?)?\]+', '', cleaned)
    cleaned = re.sub(r'\[\^[a-zA-Z0-9_-]+\]', '', cleaned)
    cleaned = cleaned.replace('**', '').replace('*', '').lstrip('#').strip()
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    return cleaned


def _prepare_clean_text(lines):
    """
    Filters out structural separators and raw note definitions, returning
    clean narrative prose ready for linguistic analysis.
    """
    clean_paragraphs = []
    for raw_line in lines:
        stripped = raw_line.strip()
        if not stripped or stripped in ["---", "***", "* * *"]:
            continue
        # Skip raw Obsidian block note definitions (^nota1en) or [^1]: definitions
        if re.search(r'\^[a-zA-Z0-9_-]+\s*$', stripped) or re.match(r'^\[\^[a-zA-Z0-9_-]+\]:', stripped):
            continue

        clean_para = _strip_editorial_markup(stripped)
        if clean_para and len(clean_para) >= 3:
            clean_paragraphs.append(clean_para)

    return "\n\n".join(clean_paragraphs)


def _clean_flagged_token(raw_token):
    """
    Normalizes a flagged word by stripping punctuation, asterisks, and newlines.
    """
    token = raw_token.replace("*", "").replace("\n", "").strip().lower()
    for punct in [".", ",", "-", "!", "?", "—", "–", '"', "„", "”", "'", "’", "\\n", "\\"]:
        token = token.replace(punct, "")
    return token.strip()


def _check_with_public_api(text_block, language_code):
    """
    Fallback checker using the public LanguageTool HTTP API in chunks
    when local Java/language_tool_python is unavailable.
    """
    matches = []
    max_chunk = 4000
    paragraphs = text_block.split("\n\n")
    chunks = []
    curr = []
    curr_len = 0

    for p in paragraphs:
        if curr_len + len(p) + 2 > max_chunk and curr:
            chunks.append("\n\n".join(curr))
            curr = [p]
            curr_len = len(p)
        else:
            curr.append(p)
            curr_len += len(p) + 2
    if curr:
        chunks.append("\n\n".join(curr))

    for chunk in chunks:
        payload = urllib.parse.urlencode({
            "text": chunk,
            "language": language_code,
            "enabledOnly": "false"
        }).encode("utf-8")

        req = urllib.request.Request(
            LT_PUBLIC_API,
            data=payload,
            headers={
                "Content-Type": "application/x-www-form-urlencoded",
                "User-Agent": "MyPressEngine/2.1 (Editorial Proofreader)"
            }
        )

        with urllib.request.urlopen(req, timeout=30) as response:
            data = json.loads(response.read().decode("utf-8"))

        for m in data.get("matches", []):
            offset = m.get("offset", 0)
            length = m.get("length", 0)
            matches.append({
                "rule_id": m.get("rule", {}).get("id", "UNKNOWN_RULE"),
                "matched_text": chunk[offset:offset + length],
                "message": m.get("message", "Potential issue detected."),
                "context": m.get("context", {}).get("text", "").replace("\n", " "),
                "replacements": [r.get("value") for r in m.get("replacements", [])[:5]]
            })

    return matches


def run_editorial_proofread(
    unified_lines,
    language_code,
    output_report_path,
    ignore_words=None
):
    """
    Audits the assembled manuscript lines for grammar, spelling, and style issues,
    applies rule and exception filtering, and writes a structured Markdown report.

    Args:
        unified_lines (list[str]): Assembled lines from md_assembler.
        language_code (str): LanguageTool code (e.g., 'en-US', 'ro', 'hu', 'de-DE').
        output_report_path (str): File path for the generated report.
        ignore_words (list[str] | set[str]): Author-defined exception words.

    Returns:
        int: Count of filtered issues written to the report.
    """
    if not language_code:
        return 0

    clean_text = _prepare_clean_text(unified_lines)
    if not clean_text:
        return 0

    # Determine base language family ('en', 'ro', etc.) for rule exclusions
    lang_prefix = language_code.split("-")[0].lower()
    ignored_rules = DEFAULT_IGNORED_RULES.get(lang_prefix, {"UPPERCASE_SENTENCE_START"})
    allowed_set = {w.strip().lower() for w in (ignore_words or []) if w.strip()}

    raw_matches = []
    engine_used = "Local LanguageTool Engine"

    # 1. Try local language_tool_python first (fast, offline, unlimited length)
    if HAS_LOCAL_LT:
        try:
            tool = language_tool_python.LanguageTool(language_code)
            lt_results = tool.check(clean_text)
            for item in lt_results:
                raw_matches.append({
                    "rule_id": getattr(item, "rule_id", getattr(item, "ruleId", "UNKNOWN_RULE")),
                    "matched_text": getattr(item, "matched_text", getattr(item, "matchedText", "")),
                    "message": getattr(item, "message", ""),
                    "context": getattr(item, "context", "").replace("\n", " "),
                    "replacements": list(getattr(item, "replacements", []))[:5]
                })
        except Exception:
            engine_used = "Public LanguageTool API (Fallback)"
            raw_matches = _check_with_public_api(clean_text, language_code)
    else:
        engine_used = "Public LanguageTool API (Fallback)"
        raw_matches = _check_with_public_api(clean_text, language_code)

    # 2. Apply rule exclusions and author exception dictionary
    filtered_issues = []
    for match in raw_matches:
        if match["rule_id"] in ignored_rules:
            continue

        cleaned_token = _clean_flagged_token(match["matched_text"])
        if not cleaned_token or cleaned_token in allowed_set:
            continue

        # Partial match check for proper nouns in exception list
        if any(allowed in cleaned_token for allowed in allowed_set if len(allowed) >= 4):
            continue

        filtered_issues.append(match)

    # 3. Export structured editorial report
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    with open(output_report_path, "w", encoding="utf-8") as report:
        report.write("# My Press Engine — Editorial Proofreading Report\n\n")
        report.write(f"- **Generated:** {timestamp}\n")
        report.write(f"- **Language Profile:** `{language_code}`\n")
        report.write(f"- **Verification Engine:** {engine_used}\n")
        report.write(f"- **Ignored Terms:** {', '.join(sorted(allowed_set)) if allowed_set else 'None'}\n")
        report.write(f"- **Total Filtered Issues:** {len(filtered_issues)}\n\n")
        report.write("> *Note: This report is advisory only. The compiled Word (.docx) manuscript was not altered automatically.*\n\n")
        report.write("---\n\n")

        if not filtered_issues:
            report.write("No spelling, grammar, or style issues were detected.\n")
        else:
            for idx, issue in enumerate(filtered_issues, 1):
                suggestions = (
                    ", ".join(f"`{s}`" for s in issue["replacements"])
                    if issue["replacements"]
                    else "_No automatic suggestion_"
                )
                report.write(f"### {idx}. `{issue['matched_text'].strip()}` *(Rule: `{issue['rule_id']}`)*\n")
                report.write(f"- **Issue:** {issue['message']}\n")
                report.write(f"- **Context:** \"...{issue['context']}...\"\n")
                report.write(f"- **Recommendations:** {suggestions}\n\n")

    return len(filtered_issues)
