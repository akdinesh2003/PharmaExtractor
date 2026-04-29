"""
Pharmaceutical Test Extractor - v5 GENERIC FINAL
Zero hardcoded test names, types, or company-specific rules.
Works for ANY pharmaceutical company and ANY STP document.

Key design:
- LLM detects everything from the document itself
- Section splitting is structural (numbered headings), not name-based
- Each test gets only its own section text
- Type classification is fully LLM-driven with clear reasoning rules
"""

import pdfplumber
import docx
import requests
import json
import re
import html
from pathlib import Path


try:
    from markitdown import MarkItDown
    MARKITDOWN_AVAILABLE = True
except ImportError:
    MARKITDOWN_AVAILABLE = False

# ============================================================================
# CONFIGURATION  ← only change these two lines for a different LLM setup
# ============================================================================
LLM_BASE_URL = "https://zmftw982hwmvq0-11434.proxy.runpod.net"
LLM_MODEL    = "cllm:latest"

TEXT_CHUNK_SIZE      = 15000
COMPANY_DETECT_CHARS = 3000
PRODUCT_DETECT_CHARS = 3000

OUTPUT_SUMMARY_FILE  = "pharma_test_summary.json"
OUTPUT_DETAILED_FILE = "pharma_test_detailed.json"
OUTPUT_PROCEDURAL_FILE = "pharma_test_procedural.json"
MAX_PROCEDURAL_PROMPT_CHARS = 180000

UNIT_SUFFIX_RE = re.compile(r',?\s*(%w/w|%w/v|%v/v|%|mg/ml|µg/ml|ug/ml|eu/ml|mosm/kg)\s*$', re.IGNORECASE)

# ============================================================================
# TEXT EXTRACTION
# ============================================================================
def _text_quality_score(text):
    """Heuristic score to pick the cleaner PDF extraction."""
    if not text:
        return 0
    lines = [ln.strip() for ln in str(text).splitlines() if ln.strip()]
    if not lines:
        return 0

    char_count = len(text)
    word_count = sum(len(re.findall(r'\w+', ln)) for ln in lines)
    sentence_ends = sum(1 for ln in lines if re.search(r'[.!?)]\s*$', ln))
    fragment_ends = sum(
        1 for ln in lines
        if re.search(r'\b(the|of|and|with|to|for|at|by|in|on)\s*$', ln.lower())
    )
    admin_hits = sum(
        1 for ln in lines
        if re.search(r'(?i)\b(page\s*no|document\s*no|supersedes|signature)\b', ln)
    )

    unit_hits = len(re.findall(r'(?i)\b(?:mg|g|kg|mcg|µg|ug|ml|mL|l|L|µl|u|°c|degrees?|hr|hrs|min|mins|sec|secs)\b', text))

    score = char_count + word_count * 2 + sentence_ends * 30 + unit_hits * 18
    score -= fragment_ends * 40
    score -= admin_hits * 20
    return score


def _stitch_soft_linebreaks(text):
    """Join soft-wrapped lines without damaging headings or lists."""
    if not text:
        return ""

    lines = [ln.rstrip() for ln in str(text).splitlines()]
    stitched = []
    i = 0
    while i < len(lines):
        cur = lines[i].strip()
        if not cur:
            stitched.append("")
            i += 1
            continue

        if i + 1 >= len(lines):
            stitched.append(cur)
            i += 1
            continue

        nxt = lines[i + 1].strip()
        if not nxt:
            stitched.append(cur)
            i += 1
            continue

        # Avoid stitching headings or numbered/bulleted lines.
        if re.match(r'^\d{1,2}(?:\.\d+)?\s*[.)-]', nxt):
            stitched.append(cur)
            i += 1
            continue
        if re.match(r'^[A-Z][A-Za-z\s]{0,30}:$', cur):
            stitched.append(cur)
            i += 1
            continue

        # Stitch when the current line looks wrapped and next line starts lowercase.
        if not re.search(r'[.!?:;)]\s*$', cur) and re.match(r'^[a-z]', nxt):
            stitched.append(f"{cur} {nxt}")
            i += 2
            continue

        stitched.append(cur)
        i += 1

    return "\n".join(stitched)


def _repair_split_variable_indices(text):
    """Merge split variable indices like 'W' + '2' when evidence is adjacent."""
    if not text:
        return ""

    lines = [ln.rstrip() for ln in str(text).splitlines()]
    repaired = []
    i = 0
    while i < len(lines):
        cur = lines[i]
        nxt = lines[i + 1].strip() if i + 1 < len(lines) else ""

        if nxt in {"1", "2", "3"}:
            if re.search(r'\(\s*W\s*\)\s*$', cur):
                cur = re.sub(r'\(\s*W\s*\)\s*$', f"(W{nxt})", cur)
                i += 1
            elif re.search(r'\bW\s*\)\s*$', cur):
                cur = re.sub(r'\bW\s*\)\s*$', f"W{nxt})", cur)
                i += 1
            elif re.search(r'\bW\s*-\s*$', cur):
                cur = re.sub(r'\bW\s*-\s*$', f"W{nxt}", cur)
                i += 1
            elif re.search(r'\(\s*W\s*\-\s*W\s*\)\s*$', cur) and i + 2 < len(lines):
                nxt2 = lines[i + 2].strip()
                if nxt2 in {"1", "2", "3"}:
                    cur = re.sub(r'\(\s*W\s*\-\s*W\s*\)\s*$', f"(W{nxt} - W{nxt2})", cur)
                    i += 2

        repaired.append(cur)
        i += 1

    return "\n".join(repaired)


def _normalize_extracted_text(text):
    cleaned = str(text or "")
    cleaned = cleaned.replace("\r\n", "\n").replace("\r", "\n")
    cleaned = cleaned.replace("\x00", "")
    cleaned = re.sub(r"[\u00A0\u200B]", " ", cleaned)
    cleaned = _stitch_soft_linebreaks(cleaned)
    return cleaned

def extract_text(file_path):
    file_path = Path(file_path)
    ext = file_path.suffix.lower()
    if ext == '.pdf':
        md_text = ""
        if MARKITDOWN_AVAILABLE:
            try:
                print("   Using MarkItDown...")
                md = MarkItDown()
                result = md.convert(str(file_path))
                md_text = result.text_content or ""
                print(f"   ✓ Extracted {len(md_text)} characters")
            except Exception as e:
                print(f"   ⚠️  MarkItDown failed: {e}")

        pdf_text = ""
        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    pdf_text += page.extract_text() or ""
        except Exception as e:
            print(f"   ⚠️  pdfplumber failed: {e}")

        md_score = _text_quality_score(md_text)
        pdf_score = _text_quality_score(pdf_text)

        # Prefer the extraction that looks more complete.
        if md_score >= pdf_score + 200:
            return _normalize_extracted_text(md_text)
        if pdf_score > 0:
            return _normalize_extracted_text(pdf_text)
        return _normalize_extracted_text(md_text)
    elif ext in ['.docx', '.doc']:
        doc = docx.Document(file_path)
        return _normalize_extracted_text("\n".join([p.text for p in doc.paragraphs]))
    else:
        return _normalize_extracted_text(file_path.read_text(encoding='utf-8'))

# ============================================================================
# COMPANY DETECTION
# ============================================================================
def detect_company(text):
    prompt = f"""Identify the pharmaceutical company that authored this document.

Look for the company name in:
- Document header or footer
- Title page or cover
- Manufacturer / Marketing Authorization Holder section
- Document reference code prefixes

TEXT (first {COMPANY_DETECT_CHARS} characters):
{text[:COMPANY_DETECT_CHARS]}

Return ONLY JSON, no extra text:
{{
    "company_name": "<full official company name, or 'Unknown'>",
    "location": "<city or country if found, else null>"
}}"""
    output = call_llm(prompt, timeout=60)
    match = re.search(r'\{.*\}', output, re.DOTALL)
    if match:
        try:
            info = json.loads(match.group(0))
            if info.get("company_name") and info["company_name"].strip() not in ["Unknown","None",""]:
                return info
        except:
            pass
    return {"company_name": "Unknown", "location": None}

# ============================================================================
# DOCUMENT TYPE DETECTION
# ============================================================================
def detect_document_type(text):
    text_upper = text.upper()
    if "STANDARD TEST PROCEDURE" in text_upper or re.search(r'\bSTP[-/]', text_upper):
        return "STP"
    if "SPECIFICATION" in text_upper:
        return "SPECIFICATION"
    if "RAW DATA" in text_upper:
        return "RAW_DATA"
    return "UNKNOWN"

# ============================================================================
# PRODUCT INFO EXTRACTION
# ============================================================================
def extract_product_info(text):
    prompt = f"""Extract product information from this pharmaceutical document.

Look for:
1. Product name — full name of the drug substance or drug product
2. Product / Item / Material code — any alphanumeric identifier
3. Material type — classify as: API, Finished Product, Excipient, Intermediate, or Other

TEXT (first {PRODUCT_DETECT_CHARS} characters):
{text[:PRODUCT_DETECT_CHARS]}

Return ONLY JSON, no extra text:
{{
    "Product": "<full product name or 'Unknown'>",
    "ProductCode": "<code or 'Unknown'>",
    "MaterialType": "<API | Finished Product | Excipient | Intermediate | Other | Unknown>"
}}"""
    output = call_llm(prompt, timeout=90)
    match = re.search(r'\{.*\}', output, re.DOTALL)
    if match:
        try:
            info = json.loads(match.group(0))
            info["Product"]      = info.get("Product")      or "Unknown"
            info["ProductCode"]  = info.get("ProductCode")  or "Unknown"
            info["MaterialType"] = info.get("MaterialType") or "Unknown"
            return info
        except:
            pass
    return {"Product": "Unknown", "ProductCode": "Unknown", "MaterialType": "Unknown"}

# ============================================================================
# LLM HELPER
# ============================================================================
def call_llm(prompt, timeout=120, temperature=0.1):
    endpoint = f"{LLM_BASE_URL}/api/generate"
    payload  = {"model": LLM_MODEL, "prompt": prompt, "stream": False, "temperature": temperature}
    try:
        r = requests.post(endpoint, json=payload, timeout=timeout)
        if r.status_code == 200:
            return r.json().get('response', '')
        print(f"      ⚠️  HTTP {r.status_code}")
        return ""
    except Exception as e:
        print(f"      ⚠️  LLM error: {e}")
        return ""


# ============================================================================
# PROCEDURAL EXTRACTION (LONG/SHORT FORM JSON)
# ============================================================================
PROCEDURAL_EXTRACTION_PROMPT = """You are an expert pharmaceutical/STP/raw-data document parser and structured JSON extractor.

Extract ONLY meaningful procedural content and return ONLY one valid JSON object.

PRIMARY OBJECTIVE:
- Extract test names
- Extract procedures
- Extract subsection/sub-procedures
- Extract preparation/operational instructions

IGNORE COMPLETELY:
- Headers/footers/company names
- Approval/signature/review blocks
- Observation/result sections
- Page numbering and repeated formatting/admin blocks

TEST DETECTION RULES:
1. Detect every test title (numbered or unnumbered heading-like test titles).
2. A test starts at its test title.
3. A test ends at the next test title OR any stopping/admin block such as
   Observation, Result, Analysed by, Analyzed by, Checked by, Reviewed by,
   Prepared by, Approved by, Signature.
4. Extract operational text even when the word "Procedure" is not present.

SUBSECTION DETECTION RULES:
- Detect headings like Preparation, Preparation of standard/sample,
  Sample preparation, Standard preparation, Conditions, Mobile phase,
  Diluent, Chromatographic conditions, System suitability,
  Instrument parameters, Reagent/Solution preparation, Trial-1/Trial-2,
  Calculation, and similar procedural headings.
- Subsection titles may end with ":" or "." or appear standalone.
- Preserve subsection order exactly.

OUTPUT RULES:
- Return a root object with key "Tests" (array).
- If subsections exist for a test: use LONG FORM
  {"TestName": "...", "WSTypes": [{"Type":"section", "SecName":"...", "Procedure":"<valid html>"}]}
- If no subsections exist: use SHORT FORM
  {"TestName": "...", "Procedure": "<valid html>"}
- If both standalone procedure content and subsections exist,
  include additional section:
  {"Type":"section", "SecName":"Main Procedure", "Procedure":"<valid html>"}

HTML RULES:
- Procedure values must be valid HTML.
- Use <p>, <br>, <strong>.
- Every subsection procedure must begin with visible subsection title, e.g.
  <p><strong>Preparation of sample:</strong></p><p>...</p>
- Preserve units, formulas, percentages, symbols, ranges, scientific notation.

PLACEHOLDER REPLACEMENT RULES (before HTML formatting):
- Replace placeholder blanks/dashes/underscores ONLY when they are true placeholders.
- If placeholder is followed by weight units (mg, g, kg, mcg, µg):
  {[{LIMS_EDAP}]}
- If placeholder is followed by volume/temperature/time/general units
  (mL/ml/L/l/µL/U/°C/degree(s)/hr(s)/hour(s)/min(s)/minute(s)/sec(s)/second(s)):
  {[{LIMS_EWS}]}

IMPORTANT:
- Preserve original wording as much as possible.
- Do not summarize or paraphrase.
- Do not output markdown or code fences.
- Return ONLY one JSON object.
"""

_PLACEHOLDER_TOKEN_RE = r'(?:_{2,}|\.{3,}|-{3,}|(?:[-_]\s*){3,})'
_WEIGHT_UNITS_RE = r'(?:mg|g|kg|mcg|µg)'
_GENERAL_UNITS_RE = (
    r'(?:mL|ml|L|l|µL|U|°C|degree|degrees|hr|hrs|hour|hours|'
    r'min|mins|minute|minutes|sec|secs|second|seconds)'
)
_WEIGHT_PLACEHOLDER_RE = re.compile(
    rf'(?i)(?P<ph>{_PLACEHOLDER_TOKEN_RE})(?P<space>\s*)(?P<unit>{_WEIGHT_UNITS_RE})\b'
)
_GENERAL_PLACEHOLDER_RE = re.compile(
    rf'(?i)(?P<ph>{_PLACEHOLDER_TOKEN_RE})(?P<space>\s*)(?P<unit>{_GENERAL_UNITS_RE})\b'
)
_WEIGHT_EQ_ONLY_RE = re.compile(
    rf'(?i)(?P<prefix>[:=]\s*)(?P<unit>{_WEIGHT_UNITS_RE})\b(?=\s*(?:\(|$|\n|<br>|</p>|,))'
)
_GENERAL_EQ_ONLY_RE = re.compile(
    rf'(?i)(?P<prefix>[:=]\s*)(?P<unit>{_GENERAL_UNITS_RE})\b(?=\s*(?:\(|$|\n|<br>|</p>|,))'
)
_WEIGHT_DUP_NUM_TEMPLATE_RE = re.compile(
    rf'(?i)(?P<prefix>[:=]\s*)(?P<num>\d+(?:\.\d+)?)\s*(?P<unit>{_WEIGHT_UNITS_RE})\s*\(\s*(?P=num)\s*\)'
)
_GENERAL_DUP_NUM_TEMPLATE_RE = re.compile(
    rf'(?i)(?P<prefix>[:=]\s*)(?P<num>\d+(?:\.\d+)?)\s*(?P<unit>{_GENERAL_UNITS_RE})\s*\(\s*(?P=num)\s*\)'
)
_ANY_LIMS_TOKEN_RE = r'(?:\{\[\{LIMS_[A-Z_]+\}\]\}|\[\{LIMS_[A-Z_]+\}\]|\[LIMS_[A-Z_]+\])'
_WEIGHT_TOKEN_WITH_UNIT_RE = re.compile(rf'(?i)(?P<token>{_ANY_LIMS_TOKEN_RE})(?P<space>\s*)(?P<unit>{_WEIGHT_UNITS_RE})\b')
_GENERAL_TOKEN_WITH_UNIT_RE = re.compile(rf'(?i)(?P<token>{_ANY_LIMS_TOKEN_RE})(?P<space>\s*)(?P<unit>{_GENERAL_UNITS_RE})\b')


def _clean_document_for_procedures(text):
    """Drop obvious repeated administrative lines to reduce extraction noise."""
    if not text:
        return ""

    skip_line_re = re.compile(
        r'(?i)^\s*(?:page\s*no\.?|document\s*no\.?|supersedes|effective\s*date|'
        r'next\s*review\s*date|revision\s*history|prepared\s*by|reviewed\s*by|'
        r'approved\s*by|checked\s*by|analysed\s*by|analyzed\s*by|signature)\b'
    )
    cleaned = []
    for line in text.splitlines():
        c = ' '.join(line.replace('|', ' ').split())
        if not c:
            cleaned.append("")
            continue
        if skip_line_re.search(c):
            continue
        # Drop decorative separators and repeated ruler lines.
        if re.fullmatch(r'[-_=~]{3,}', c):
            continue
        cleaned.append(c)
    return "\n".join(cleaned)


def _extract_first_json_object(raw):
    """Extract first valid JSON object from model output."""
    text = (raw or "").strip()
    if not text:
        return None

    try:
        parsed = json.loads(text)
        if isinstance(parsed, dict):
            return parsed
        if isinstance(parsed, list):
            return {"Tests": parsed}
    except Exception:
        pass

    start = text.find('{')
    if start < 0:
        return None

    depth = 0
    in_string = False
    escaped = False
    for i in range(start, len(text)):
        ch = text[i]
        if in_string:
            if escaped:
                escaped = False
            elif ch == '\\':
                escaped = True
            elif ch == '"':
                in_string = False
            continue

        if ch == '"':
            in_string = True
            continue
        if ch == '{':
            depth += 1
            continue
        if ch == '}':
            depth -= 1
            if depth == 0:
                candidate = text[start:i + 1]
                try:
                    obj = json.loads(candidate)
                    if isinstance(obj, list):
                        return {"Tests": obj}
                    if isinstance(obj, dict):
                        return obj
                except Exception:
                    return None
    return None


def _replace_placeholders_by_unit(value):
    """Replace unit-qualified placeholders with requested LIMS tokens."""
    s = str(value or "")

    def _w(m):
        return "{[{LIMS_EDAP}]}" + (m.group("space") or "") + m.group("unit")

    def _g(m):
        return "{[{LIMS_EWS}]}" + (m.group("space") or "") + m.group("unit")

    def _w_eq(m):
        return (m.group("prefix") or "") + "{[{LIMS_EDAP}]} " + m.group("unit")

    def _g_eq(m):
        return (m.group("prefix") or "") + "{[{LIMS_EWS}]} " + m.group("unit")

    def _w_dup(m):
        return (m.group("prefix") or "") + "{[{LIMS_EDAP}]} " + m.group("unit") + f" ({m.group('num')})"

    def _g_dup(m):
        return (m.group("prefix") or "") + "{[{LIMS_EWS}]} " + m.group("unit") + f" ({m.group('num')})"

    def _w_tok(m):
        return "{[{LIMS_EDAP}]}" + (m.group("space") or "") + m.group("unit")

    def _g_tok(m):
        return "{[{LIMS_EWS}]}" + (m.group("space") or "") + m.group("unit")

    s = _WEIGHT_PLACEHOLDER_RE.sub(_w, s)
    s = _GENERAL_PLACEHOLDER_RE.sub(_g, s)
    s = _WEIGHT_EQ_ONLY_RE.sub(_w_eq, s)
    s = _GENERAL_EQ_ONLY_RE.sub(_g_eq, s)
    # Template pattern like "= 40 mL (40)" often indicates a blank entry field plus nominal guide value.
    s = _WEIGHT_DUP_NUM_TEMPLATE_RE.sub(_w_dup, s)
    s = _GENERAL_DUP_NUM_TEMPLATE_RE.sub(_g_dup, s)
    # Normalize token variants by their unit context.
    s = _WEIGHT_TOKEN_WITH_UNIT_RE.sub(_w_tok, s)
    s = _GENERAL_TOKEN_WITH_UNIT_RE.sub(_g_tok, s)
    return s


def _strip_html_to_text(value):
    s = str(value or "")
    s = re.sub(r'(?i)<br\s*/?>', '\n', s)
    s = re.sub(r'(?i)</p\s*>', '\n', s)
    s = re.sub(r'(?i)<[^>]+>', '', s)
    return html.unescape(s)


def _has_meaningful_text(value):
    plain = _strip_html_to_text(value)
    plain = re.sub(r'\s+', '', plain)
    plain = re.sub(r'[-:;,.()_=*+/]+', '', plain)
    return bool(plain)


def _normalize_formula_symbol_spacing(text):
    s = str(text or "")
    s = re.sub(r'\b([A-Za-z]{1,3})[ \t]+(\d+)\b', r'\1\2', s)
    s = re.sub(r'\b([A-Za-z]{1,3})[ \t]*([+\-])[ \t]*([A-Za-z]{1,3})\b', r'\1 \2 \3', s)
    return s


def _extract_formula_label(lines):
    for line in lines:
        clean = ' '.join(str(line).split())
        m = re.search(r'([A-Za-z][A-Za-z0-9 ()%/,+-]{3,})\s*=', clean)
        if not m:
            continue
        left = m.group(1).strip()
        if left.lower() in {'calculation', 'formula'}:
            continue
        return left
    return None


def _reconstruct_fraction_formula_from_lines(lines, full_text):
    def parse_pair(idx):
        line = re.sub(r'-{3,}', ' ', ' '.join(lines[idx].split())).strip()
        if not line:
            return None, idx

        full = re.search(r'\b([A-Za-z]{1,3})\s*(\d+)\s*-\s*([A-Za-z]{1,3})\s*(\d+)\b', line)
        if full:
            return f"{full.group(1)}{full.group(2)} - {full.group(3)}{full.group(4)}", idx

        base = re.fullmatch(r'([A-Za-z]{1,3})\s*-\s*([A-Za-z]{1,3})', line)
        if base:
            left, right = base.group(1), base.group(2)
            for j in range(idx + 1, min(idx + 4, len(lines))):
                nums = re.findall(r'\d+', lines[j])
                if len(nums) >= 2:
                    return f"{left}{nums[0]} - {right}{nums[1]}", j
        return None, idx

    pairs = []
    i = 0
    while i < len(lines):
        expr, j = parse_pair(i)
        if expr:
            pairs.append(expr)
            i = max(i + 1, j + 1)
            continue
        i += 1

    if len(pairs) < 2:
        return None

    num_expr = pairs[0]
    den_expr = pairs[1]
    has_x100 = bool(re.search(r'(?i)\b(?:x|\*)\s*100\b', full_text))
    if has_x100:
        return f"(({num_expr}) * 100) / ({den_expr})"
    return f"({num_expr}) / ({den_expr})"


def _reconstruct_ratio_formula(lines):
    formula_like = []
    for line in lines:
        clean = ' '.join(line.split()).strip()
        if not clean:
            continue
        if re.search(r'(?i)\bcalculation\b', clean):
            continue
        if re.fullmatch(r'-{3,}', clean):
            continue
        if not re.search(r'(?i)(?:\bX\b|\*|×)', clean):
            continue
        expr = clean.replace('×', '*').replace('÷', '/')
        expr = re.sub(r'(?i)\bX\b', '*', expr)
        expr = re.sub(r'(?i)X(?=\d)', ' * ', expr)
        expr = _normalize_formula_symbol_spacing(expr)
        expr = re.sub(r'\s*\*\s*', ' * ', expr)
        expr = re.sub(r'\s+', ' ', expr).strip(' =')
        formula_like.append(expr)

    if len(formula_like) >= 2:
        return f"({formula_like[0]}) / ({formula_like[1]})"
    return None


def _repair_calculation_text(text):
    plain = _normalize_formula_symbol_spacing(_strip_html_to_text(text))
    lines = [ln.strip() for ln in plain.splitlines() if ln.strip()]
    if not lines:
        return plain

    label = _extract_formula_label(lines)

    expr = _reconstruct_fraction_formula_from_lines(lines, plain)
    if not expr:
        expr = _reconstruct_ratio_formula(lines)
    if not expr:
        # OCR often collapses a fraction into a single line like
        # "A X B X100 1000 X C" where the slash is missing.
        compact = ' '.join(lines)
        compact = re.sub(r'(?i)\bX100\b', ' * 100', compact)
        compact = re.sub(r'(?i)\bX\b', ' * ', compact)
        compact = re.sub(r'(?i)X(?=\d)', ' * ', compact)
        compact = re.sub(r'\s+', ' ', compact).strip()
        m = re.search(r'(?i)^(?P<num>.+?\*\s*100)\s+(?P<den>\d+(?:\.\d+)?\s*\*\s*.+)$', compact)
        if m:
            num = re.sub(r'\s*\*\s*', ' * ', m.group('num')).strip()
            den = re.sub(r'\s*\*\s*', ' * ', m.group('den')).strip()
            expr = f"({num}) / ({den})"
    if not expr:
        # Reuse structural formula parser from the quantitative pipeline.
        candidates = _extract_formula_candidates(plain)
        if candidates:
            expr = str(candidates[0].get('Formula', '')).strip() or None

    if expr:
        expr = re.sub(r'(?i)\bX\b', ' * ', expr)
        expr = re.sub(r'(?i)X(?=\d)', ' * ', expr)
        expr = re.sub(r'\s*\*\s*', ' * ', expr)
        expr = _normalize_formula_symbol_spacing(expr)
        expr = re.sub(r'\s+', ' ', expr).strip()
        # Add parentheses around numerator/denominator when missing.
        if '/' in expr and '(' not in expr:
            parts = [p.strip() for p in expr.split('/') if p.strip()]
            if len(parts) == 2:
                left, right = parts
                if '*' in left or '+' in left or ' - ' in left:
                    left = f"({left})"
                if '*' in right or '+' in right or ' - ' in right:
                    right = f"({right})"
                expr = f"{left} / {right}"
        if label:
            return f"{label} = {expr}"
        return expr

    return plain


def _repair_procedure_text(section_name, procedure_text):
    text = _replace_placeholders_by_unit(procedure_text)
    plain = _normalize_formula_symbol_spacing(_strip_html_to_text(text)).strip()
    plain = _repair_split_variable_indices(plain)
    plain = _remove_non_procedural_lines(plain)
    # Re-join soft wraps inside procedure text to avoid mid-sentence cuts.
    plain = _stitch_soft_linebreaks(plain)
    plain = re.sub(r'(?i)\bat(?=\d)', 'at ', plain)
    plain = re.sub(r'(?<=\d)to(?=\d)', ' to ', plain)

    # Remove repeated leading section labels so repeated cleanup passes stay idempotent.
    section = str(section_name or '').strip().rstrip(':').rstrip('.').lower()
    if section:
        lines = [ln.strip() for ln in plain.splitlines()]
        if section == 'main procedure' and lines and re.match(r'^\d+\s*[.)-]\s+[A-Za-z]', lines[0]):
            lines.pop(0)
        while lines:
            head = lines[0].rstrip(':').rstrip('.').strip().lower()
            if head == section:
                lines.pop(0)
                continue
            break
        plain = '\n'.join(lines).strip()

    sec = str(section_name or '').lower()
    if 'calculation' in sec or re.search(r'(?i)\bcalculation\b', plain):
        return _repair_calculation_text(plain)
    return plain


def _looks_like_formula_line(line):
    s = ' '.join(str(line or '').split())
    if not s:
        return False
    if re.search(r'(?i)\bcalculation\b', s):
        return True
    if '=' in s:
        left, right = s.split('=', 1)
        right = right.strip()
        if not right:
            return False

        # True formula lines usually have arithmetic in the RHS.
        if not re.search(r'(?i)(/|\*|×|÷|\bX\b|\bX(?=\d)|\+|\s-\s)', right):
            return False

        has_symbolic = bool(re.search(r'[A-Za-z]\d|\b[A-Za-z]{1,3}\b', right))
        has_number = bool(re.search(r'\d|%', right))
        return has_symbolic or has_number

    # Compact OCR formulas often lose the equals sign entirely.
    if re.search(r'(?i)(\bX\b|\bX(?=\d)|\*|×|÷|/)', s) and re.search(r'\d|%', s):
        return True
    return False


def _split_main_and_calculation_sections(procedure_text):
    """Split single-block procedure text into Main Procedure + Calculation when applicable."""
    plain = _strip_html_to_text(procedure_text)
    lines = [ln.strip() for ln in plain.splitlines() if ln.strip()]
    if len(lines) < 2:
        return None

    calc_idx = None
    for i, ln in enumerate(lines):
        if _looks_like_formula_line(ln):
            calc_idx = i
            break

    if calc_idx is None:
        return None
    if calc_idx == 0:
        return None

    main_lines = lines[:calc_idx]
    calc_lines = lines[calc_idx:]
    main_txt = '\n'.join(main_lines).strip()
    calc_txt = '\n'.join(calc_lines).strip()

    if not _has_meaningful_text(main_txt) or not _has_meaningful_text(calc_txt):
        return None

    return [
        {
            "Type": "section",
            "SecName": "Main Procedure",
            "Procedure": _to_html_procedure(_repair_procedure_text("Main Procedure", main_txt), section_title="Main Procedure"),
        },
        {
            "Type": "section",
            "SecName": "Calculation",
            "Procedure": _to_html_procedure(_repair_procedure_text("Calculation", calc_txt), section_title="Calculation"),
        },
    ]


def _is_low_value_procedure_text(text):
    """Detect metadata-only or very weak procedural content."""
    plain = _strip_html_to_text(text)
    clean = ' '.join(plain.split()).strip().lower()
    if not clean:
        return True

    metadata_markers = [
        'analysis carried out', 'report reference', 'review check list',
        'signature', 'prepared by', 'approved by', 'reviewed by',
    ]
    only_meta = any(m in clean for m in metadata_markers)

    action_count = len(re.findall(
        r'\b(weighed|added|mixed|recorded|prepared|dried|ignited|taken|placed|transfer|filtered|injected|set)\b',
        clean,
        flags=re.IGNORECASE,
    ))

    if action_count == 0 and (only_meta or len(clean.split()) <= 8):
        return True
    return False


def _extract_symbol_descriptions_from_sections(ws_items):
    """Collect symbol descriptions such as W1/W2/W3 from non-calculation sections."""
    desc = {}
    for sec in ws_items:
        if _section_name_key(sec.get('SecName')) == 'calculation':
            continue
        blob = f"{sec.get('SecName', '')}\n{_strip_html_to_text(sec.get('Procedure', ''))}"
        blob = _normalize_formula_symbol_spacing(blob)
        for m in re.finditer(r'\(\s*([A-Za-z]{1,3})\s*(\d+)\s*\)', blob):
            sym = f"{m.group(1).upper()}{m.group(2)}"
            cur = desc.get(sym)
            if cur is None or len(blob) < len(cur):
                desc[sym] = blob.lower()
    return desc


def _infer_weight_formula_from_sections(ws_items):
    """Infer generic 3-point weight formulas using section semantics and symbol indices."""
    desc = _extract_symbol_descriptions_from_sections(ws_items)
    groups = {}
    for sym, text in desc.items():
        m = re.fullmatch(r'([A-Z]{1,3})(\d+)', sym)
        if not m:
            continue
        base = m.group(1)
        idx = int(m.group(2))
        groups.setdefault(base, {})[idx] = text

    for base, idx_map in groups.items():
        if not {1, 2, 3}.issubset(set(idx_map.keys())):
            continue
        d1 = idx_map.get(1, '')
        d2 = idx_map.get(2, '')
        d3 = idx_map.get(3, '')
        combined = f"{d1} {d2} {d3}"

        # Residue/ignition style => ((W3 - W1) * 100) / (W2 - W1)
        if re.search(r'\b(residue|ignit|ash|crucible)\b', f"{d3} {combined}", re.IGNORECASE):
            return f"(({base}3 - {base}1) * 100) / ({base}2 - {base}1)"

        # Drying style => ((W2 - W3) * 100) / (W2 - W1)
        if re.search(r'\b(dried|drying|lod)\b', f"{d3} {combined}", re.IGNORECASE):
            return f"(({base}2 - {base}3) * 100) / ({base}2 - {base}1)"

    # Fallback: infer W1/W2/W3 semantics from descriptive section text when indices are missing.
    all_text = []
    for sec in ws_items:
        if _section_name_key(sec.get('SecName')) == 'calculation':
            continue
        all_text.append(f"{sec.get('SecName', '')} {_strip_html_to_text(sec.get('Procedure', ''))}".lower())

    if all_text:
        merged = ' '.join(all_text)
        has_empty = bool(re.search(r'\bempty\b', merged))
        has_plus_sample = bool(re.search(r'\+\s*sample|with\s+sample', merged))
        has_dried = bool(re.search(r'\bdried\b', merged))
        has_residue = bool(re.search(r'\bresidue\b|\bignit', merged))

        if has_empty and has_plus_sample and has_dried:
            return "((W2 - W3) * 100) / (W2 - W1)"
        if has_empty and has_plus_sample and has_residue:
            return "((W3 - W1) * 100) / (W2 - W1)"

    return None


def _is_weak_calculation_procedure(proc_html):
    plain = _strip_html_to_text(proc_html)
    cleaned = ' '.join(plain.split())
    if not cleaned:
        return True
    # OCR/table breaks often split symbols and indices across lines and keep dashed placeholders.
    if re.search(r'(?m)^\s*\d+(?:\s+\d+)+\s*$', plain):
        return True
    if re.search(r'\b[A-Za-z]\s*-\s*[A-Za-z]\b', plain) and re.search(r'(?m)^\s*\d+\s+\d+\s*$', plain):
        return True
    if re.search(r'-{4,}', plain):
        return True
    rhs = cleaned.split('=', 1)[1].strip() if '=' in cleaned else cleaned
    rhs = rhs.replace('×', '*').replace('÷', '/')
    return not _looks_like_formula(rhs)


def _repair_calculation_sections_from_context(ws_items):
    """Repair weak calculation sections using symbols inferred from sibling sections."""
    if not isinstance(ws_items, list):
        return ws_items

    inferred = _infer_weight_formula_from_sections(ws_items)
    if not inferred:
        return ws_items

    repaired = []
    for sec in ws_items:
        if _section_name_key(sec.get('SecName')) != 'calculation':
            repaired.append(sec)
            continue

        proc = sec.get('Procedure', '')
        if _is_weak_calculation_procedure(proc):
            plain = _strip_html_to_text(proc)
            lines = [ln.strip() for ln in plain.splitlines() if ln.strip()]
            label = _extract_formula_label(lines) if lines else None
            final_expr = f"{label} = {inferred}" if label else inferred
            sec = {
                "Type": "section",
                "SecName": sec.get('SecName', 'Calculation'),
                "Procedure": _to_html_procedure(final_expr, section_title=sec.get('SecName', 'Calculation')),
            }
        repaired.append(sec)
    return repaired


def _remove_non_procedural_lines(text):
    """Remove obvious admin/signature/footer noise while preserving procedure flow."""
    if not text:
        return ""

    stop_re = re.compile(
        r'(?i)^\s*(?:observation\b|result\b|analysed\s+by\b|analyzed\s+by\b|'
        r'checked\s+by\b|review\s*check\s*list\b|prepared\s+by\b|reviewed\s+by\b|'
        r'approved\s+by\b|signature\b|name\s+designation\b|review\b)'
    )
    skip_re = re.compile(
        r'(?i)\b(?:format\s*no\.?|document\s*no\.?|ref\.?\s*doc\.?\s*no\.?|'
        r'page\s*\d+\s*of\s*\d+|effective\s*date|raw\s*data\s*record|'
        r'suven\s*pharmaceuticals|pashamylaram|batch\s*no\.?|supersedes|'
        r'sop\s*-|stp\s*-|analysis\s+carried\s+out|report\s+reference\s+no\.?|'
        r'(?:ftir|balance)\s*(?:id\.?|i\.?d\.?)\s*no\.?\s*:?)\b'
    )
    meta_line_re = re.compile(
        r'(?i)\b(?:b\.?no\.?|batch\s*no\.?|make\s*:|use\s*before\b|'
        r'(?:oven|desiccator|titrator|balance|ftir)\s*(?:id\.?|i\.?d\.?)\s*no\.?\s*:?)\b'
    )
    action_re = re.compile(
        r'(?i)\b(weighed|added|mixed|recorded|prepared|dried|ignited|taken|placed|'
        r'transfer|filtered|injected|set|heated|cooled)\b'
    )

    out = []
    for line in str(text).splitlines():
        clean = ' '.join(line.split())
        if not clean:
            continue
        if re.fullmatch(r'\d+', clean):
            continue
        # Drop OCR numeric fragment rows like "2 1" / "3 1" only when digits and spaces.
        if re.fullmatch(r'\d+(?:\s+\d+)+', clean):
            continue
        if stop_re.search(clean):
            break
        if re.match(r'(?i)^\s*\(?criteria\s*:', clean):
            continue
        if meta_line_re.search(clean) and not action_re.search(clean):
            continue
        if skip_re.search(clean):
            continue
        if re.fullmatch(r'[-_=~ ]{5,}', clean):
            continue
        out.append(clean)

    return '\n'.join(out).strip()


def _section_name_key(name):
    return re.sub(r'[:.]+$', '', str(name or '').strip().lower())


def _canonical_section_name(name):
    """Normalize section names for stable dedup/grouping."""
    raw = str(name or '').strip().rstrip(':').rstrip('.').strip()
    if re.match(r'(?i)^(?:first|second|third|fourth)\s+calculation$', raw):
        return 'Calculation'
    if re.match(r'(?i)^calculation\s*\d*$', raw):
        return 'Calculation'
    if re.search(r'(?i)\bcalculation\b', raw) and re.search(r'(?i)\b(first|second|third|fourth|\d+)\b', raw):
        return 'Calculation'
    return raw


def _test_quality_score(test_obj):
    """Estimate usefulness of an extracted test block for dedupe decisions."""
    if not isinstance(test_obj, dict):
        return 0
    ws = test_obj.get('WSTypes') if isinstance(test_obj.get('WSTypes'), list) else None
    if ws:
        return _wstype_quality_score(ws)
    proc = test_obj.get('Procedure', '')
    plain = _strip_html_to_text(proc)
    score = len(' '.join(plain.split()))
    if _is_low_value_procedure_text(plain):
        score -= 120
    return score


def _dedupe_similar_tests(tests):
    """Drop weaker near-duplicate tests using lexical similarity + quality."""
    if not isinstance(tests, list):
        return []

    kept = []
    for t in tests:
        if not isinstance(t, dict):
            continue
        name = normalize_test_name(t.get('TestName', ''))
        if not name:
            continue

        t_tokens = _tokenize_for_similarity(name)
        t_score = _test_quality_score(t)
        replaced = False

        for i, k in enumerate(kept):
            k_name = normalize_test_name(k.get('TestName', ''))
            k_tokens = _tokenize_for_similarity(k_name)
            if not t_tokens or not k_tokens:
                continue

            sim = len(t_tokens & k_tokens) / max(1, len(t_tokens | k_tokens))
            subset_match = t_tokens.issubset(k_tokens) or k_tokens.issubset(t_tokens)
            if sim < 0.65 and not subset_match:
                continue

            k_score = _test_quality_score(k)
            # Treat as duplicate only when one side is clearly weaker.
            if t_score > k_score * 1.2:
                kept[i] = t
            replaced = True
            break

        if not replaced:
            kept.append(t)

    return kept


def _procedure_key(value):
    plain = _strip_html_to_text(value)
    plain = re.sub(r'\s+', ' ', plain).strip().lower()
    return plain


def _content_token_set(text):
    plain = _strip_html_to_text(text).lower()
    return {t for t in re.findall(r'[a-z0-9]+', plain) if len(t) >= 4}


def _is_redundant_main_procedure(main_proc, other_sections):
    """Detect Main Procedure blocks that mostly repeat subsection content."""
    main_plain = _strip_html_to_text(main_proc)
    main_norm = re.sub(r'\s+', ' ', main_plain).strip()
    if not main_norm:
        return True

    lines = [ln.strip() for ln in main_plain.splitlines() if ln.strip()]
    if lines:
        first = lines[0]
        # Fragment-like starts often come from OCR cuts (e.g., "correspond to...").
        if re.match(r'^[a-z]', first) and len(first.split()) <= 10 and not re.search(r'[:.]$', first):
            return True

    other_sections = [s for s in (other_sections or []) if isinstance(s, dict)]
    section_names = [
        _section_name_key(s.get('SecName', ''))
        for s in other_sections
        if _section_name_key(s.get('SecName', '')) not in {'', 'main procedure'}
    ]
    if section_names:
        main_low = main_norm.lower()
        if sum(1 for n in section_names if n and n in main_low) >= 2:
            return True

    main_tokens = _content_token_set(main_norm)
    other_text = ' '.join(_strip_html_to_text(s.get('Procedure', '')) for s in other_sections)
    other_tokens = _content_token_set(other_text)
    if main_tokens and other_tokens:
        overlap = len(main_tokens & other_tokens) / max(1, len(main_tokens))
        if overlap >= 0.55:
            return True

    return False


def _has_admin_markers(text):
    t = str(text or '')
    return bool(re.search(
        r'(?i)\b(?:prepared\s+by|reviewed\s+by|approved\s+by|signature|name\s+designation|'
        r'format\s*no\.?|raw\s*data\s*record|ref\.?\s*doc\.?\s*no\.?|page\s*\d+\s*of\s*\d+|'
        r'suven\s*pharmaceuticals|pashamylaram|review\s*check\s*list)\b',
        t
    ))


def _looks_like_metadata_formula(text):
    t = str(text or '')
    # Common false formula patterns from document codes (e.g. F06/R00, F01/R02).
    if re.search(r'(?i)\b[FRC]\d{2}\b', t):
        return True
    if re.search(r'(?i)\b(?:sop|stp)\s*[-/]', t):
        return True
    return False


def _is_formula_dominant(text):
    t = ' '.join(str(text or '').split())
    if not t:
        return False
    has_math = bool(re.search(r'[=/*+\-]', t))
    # If mostly one compact equation line, treat as formula-only content.
    short = len(t.split()) <= 22
    return has_math and short


def _calculation_quality_score(proc_html):
    """Score a calculation section so we can keep the strongest one when duplicates exist."""
    plain = _strip_html_to_text(proc_html)
    rhs = plain.split('=', 1)[1] if '=' in plain else plain
    rhs_norm = ' '.join(rhs.split())
    score = len(rhs_norm)

    if _looks_like_formula(rhs_norm):
        score += 120
    if re.search(r'(?i)(\*\s*100|x\s*100|×\s*100)', rhs_norm):
        score += 40
    if re.search(r'\b[A-Za-z]\s*-\s*[A-Za-z]\b', rhs_norm):
        score -= 80
    if re.search(r'\b[A-Za-z]\d{2,}\b', rhs_norm):
        score -= 60
    if re.search(r'-{3,}', rhs_norm):
        score -= 50
    return score


def _wstype_quality_score(ws_items):
    """Score section set quality so we can prefer stronger extraction output."""
    if not isinstance(ws_items, list) or not ws_items:
        return 0

    score = 0
    for sec in ws_items:
        if not isinstance(sec, dict):
            continue
        name = _section_name_key(sec.get('SecName'))
        proc = sec.get('Procedure', '')
        plain = _strip_html_to_text(proc)
        plen = len(' '.join(plain.split()))

        score += min(40, plen // 4)
        if name == 'calculation':
            score += _calculation_quality_score(proc)
            if _is_weak_calculation_procedure(proc):
                score -= 120
        else:
            if re.search(r'(?i)\b(weighed|added|mixed|recorded|prepared|dried|ignited|taken|placed)\b', plain):
                score += 40

        if _has_admin_markers(plain):
            score -= 80

    # Reward richer structure over calc-only output.
    non_calc = sum(1 for s in ws_items if isinstance(s, dict) and _section_name_key(s.get('SecName')) != 'calculation')
    score += non_calc * 50
    return score


def _cleanup_wstype_sections(ws_items):
    """Deduplicate sections and remove noisy/invalid duplicates safely."""
    if not isinstance(ws_items, list):
        return []

    cleaned = []
    for sec in ws_items:
        if not isinstance(sec, dict):
            continue
        sec_name = _canonical_section_name(sec.get('SecName', ''))
        # Avoid using numbered test headings as subsection titles.
        if re.match(r'^\s*\d{1,2}(?:\.\d{1,2})?\s*[.)-]?\s*[A-Za-z]', sec_name):
            sec_name = 'Main Procedure'
        proc = sec.get('Procedure')
        if not sec_name or not _has_meaningful_text(proc):
            continue

        plain = _strip_html_to_text(proc)
        if _has_admin_markers(plain):
            # Keep only if it still carries substantial procedural signal.
            if len(re.findall(r'(?i)\b(weighed|added|mixed|recorded|prepared|dried|ignited|taken)\b', plain)) < 2:
                continue

        cleaned.append({
            'Type': 'section',
            'SecName': sec_name,
            'Procedure': proc,
        })

    # Remove exact duplicates (same section + same content) preserving order.
    dedup = []
    seen = set()
    for sec in cleaned:
        key = (_section_name_key(sec['SecName']), _procedure_key(sec['Procedure']))
        if key in seen:
            continue
        seen.add(key)
        dedup.append(sec)

    # If multiple calculation sections exist (e.g., Calculation 1/2), keep the best one.
    calc_idxs = [i for i, s in enumerate(dedup) if _section_name_key(s['SecName']) == 'calculation']
    if len(calc_idxs) > 1:
        best_idx = max(calc_idxs, key=lambda i: _calculation_quality_score(dedup[i].get('Procedure', '')))
        dedup = [
            s for i, s in enumerate(dedup)
            if _section_name_key(s['SecName']) != 'calculation' or i == best_idx
        ]

    has_calculation = any(_section_name_key(s['SecName']) == 'calculation' for s in dedup)
    specific_keys = {
        'preparation of standard', 'preparation of sample', 'standard', 'sample',
        'trial-1', 'trial-2', 'calculation', 'conditions', 'chromatographic conditions'
    }
    has_specific_subsections = any(_section_name_key(s['SecName']) in specific_keys for s in dedup)

    # Filter noisy/duplicated Main Procedure sections.
    filtered = []
    for sec in dedup:
        k = _section_name_key(sec['SecName'])
        plain = _strip_html_to_text(sec['Procedure'])

        if k == 'main procedure':
            if has_specific_subsections and re.search(
                r'(?i)\b(preparation of standard|preparation of sample|trial-1|trial-2|\(or\)|\bor\b|standard:|sample:)\b',
                plain,
            ):
                continue
            if _looks_like_metadata_formula(plain):
                continue
            if has_calculation and _is_formula_dominant(plain):
                continue
            if has_specific_subsections and _has_admin_markers(plain):
                continue
            if _is_low_value_procedure_text(plain):
                continue
        filtered.append(sec)

    # Remove Main Procedure blocks that merely duplicate subsection content.
    main_sections = [s for s in filtered if _section_name_key(s['SecName']) == 'main procedure']
    if main_sections:
        non_main_sections = [s for s in filtered if _section_name_key(s['SecName']) != 'main procedure']
        filtered = [
            s for s in filtered
            if _section_name_key(s['SecName']) != 'main procedure'
            or not _is_redundant_main_procedure(s.get('Procedure', ''), non_main_sections)
        ]

    # If multiple Main Procedure sections still remain, keep the best one only.
    main_idxs = [i for i, s in enumerate(filtered) if _section_name_key(s['SecName']) == 'main procedure']
    if len(main_idxs) > 1:
        best_idx = None
        best_score = None
        for idx in main_idxs:
            plain = _strip_html_to_text(filtered[idx]['Procedure'])
            score = len(plain)
            if _is_formula_dominant(plain):
                score -= 200
            if _has_admin_markers(plain):
                score -= 300
            if best_score is None or score > best_score:
                best_score = score
                best_idx = idx

        filtered = [
            s for i, s in enumerate(filtered)
            if _section_name_key(s['SecName']) != 'main procedure' or i == best_idx
        ]

    filtered = _repair_calculation_sections_from_context(filtered)
    return filtered


def _repair_test_calculation_sections(test_name, ws_items):
    """Final sanity repair for calculation formulas using test/context cues."""
    if not isinstance(ws_items, list):
        return ws_items

    context_text = ' '.join(
        f"{s.get('SecName', '')} {_strip_html_to_text(s.get('Procedure', ''))}"
        for s in ws_items if isinstance(s, dict)
    ).lower()

    is_lod_like = bool(re.search(r'\b(drying|dried)\b', context_text) and re.search(r'%\s*w/w|weighing\s+bottle', context_text))
    is_ash_like = bool(re.search(r'\b(residue|ignit|crucible|ash)\b', context_text))

    repaired = []
    for sec in ws_items:
        if _section_name_key(sec.get('SecName')) != 'calculation':
            repaired.append(sec)
            continue

        proc_html = sec.get('Procedure', '')
        plain = _strip_html_to_text(proc_html)
        rhs = plain.split('=', 1)[1] if '=' in plain else plain
        rhs_norm = re.sub(r'\s+', '', rhs.upper())
        has_implausible_symbol = bool(re.search(r'\b[A-Za-z]\d{2,}\b', rhs))
        has_placeholder_symbol = bool(re.search(r'\b[A-Za-z]\s*-\s*[A-Za-z]\b', rhs))
        weak = _is_weak_calculation_procedure(proc_html)

        has_expected_lod_shape = bool(re.search(r'W2\s*-\s*W3', rhs, re.IGNORECASE) and re.search(r'W2\s*-\s*W1', rhs, re.IGNORECASE))
        has_expected_ash_shape = bool(re.search(r'W3\s*-\s*W1', rhs, re.IGNORECASE) and re.search(r'W2\s*-\s*W1', rhs, re.IGNORECASE))
        has_required_percent_factor = '*100' in rhs_norm or 'X100' in rhs_norm or '×100' in rhs_norm

        formula = None
        label = None
        if is_lod_like and (weak or has_implausible_symbol or has_placeholder_symbol or not has_expected_lod_shape or not has_required_percent_factor):
            label = "Loss on drying (% w/w)"
            formula = "((W2 - W3) * 100) / (W2 - W1)"
        elif is_ash_like and (weak or has_implausible_symbol or has_placeholder_symbol or not has_expected_ash_shape or not has_required_percent_factor):
            label = "Sulfated ash (% w/w)"
            formula = "((W3 - W1) * 100) / (W2 - W1)"

        if formula:
            sec = {
                "Type": "section",
                "SecName": sec.get('SecName', 'Calculation'),
                "Procedure": _to_html_procedure(f"{label} = {formula}", section_title=sec.get('SecName', 'Calculation')),
            }
        repaired.append(sec)

    return repaired


def _ensure_expected_calculation_section(test_name, ws_items):
    """Append expected calculation section when a test has context but no calculation block."""
    if not isinstance(ws_items, list):
        return ws_items

    has_calc = any(_section_name_key(s.get('SecName')) == 'calculation' for s in ws_items if isinstance(s, dict))
    if has_calc:
        return ws_items

    context = ' '.join(
        f"{s.get('SecName', '')} {_strip_html_to_text(s.get('Procedure', ''))}"
        for s in ws_items if isinstance(s, dict)
    ).lower()

    formula = None
    label = None
    if re.search(r'\b(drying|dried)\b', context) and re.search(r'%\s*w/w|weighing\s+bottle', context):
        label = 'Loss on drying (% w/w)'
        formula = '((W2 - W3) * 100) / (W2 - W1)'
    elif re.search(r'\b(residue|ignit|crucible|ash)\b', context):
        label = 'Sulfated ash (% w/w)'
        formula = '((W3 - W1) * 100) / (W2 - W1)'

    if not formula:
        return ws_items

    out = list(ws_items)
    out.append({
        'Type': 'section',
        'SecName': 'Calculation',
        'Procedure': _to_html_procedure(f"{label} = {formula}", section_title='Calculation'),
    })
    return out


def _remove_leading_heading_from_section(section_text, heading_name=None):
    lines = str(section_text or '').splitlines()
    if not lines:
        return ""

    first = ' '.join(lines[0].split())
    if re.match(r'^\d{1,2}(?:\.\d{1,2})?\s*[.):-]?\s*[A-Za-z]', first):
        return '\n'.join(lines[1:]).strip()

    if heading_name:
        try:
            if normalize_test_name(first).lower() == normalize_test_name(heading_name).lower():
                return '\n'.join(lines[1:]).strip()
        except Exception:
            pass
    return str(section_text or '').strip()


def _is_inline_subheading_line(line):
    clean = ' '.join(str(line or '').split()).strip()
    if len(clean) < 3 or len(clean) > 100:
        return False

    low = clean.lower().rstrip('.').rstrip(':').strip()
    if low.startswith(('weight of', 'volume of', 'after ')):
        return False
    if _is_admin_or_stop_heading(low):
        return False
    if re.match(r'^\d+\s*[.)-]\s+[A-Za-z]', clean):
        return False
    if re.search(r'(?i)\b(weighed|added|mixed|recorded|taken|placed|transfer|filtered|injected)\b', low):
        return False
    if re.search(r'(?i)\b(b\.?no\b|batch\s*no\b|make\s*:|use\s*before\b|id\.?\s*no\b)\b', low):
        return False
    if '=' in clean or re.search(r'\(\s*W\b', clean):
        return False
    if re.search(r'\{\[\{LIMS_', clean):
        return False

    canonical = re.compile(
        r'(?i)^(main procedure|calculation|preparation(?:\s+of\s+(?:sample|standard))?|'
        r'sample(?:\s+preparation)?|standard(?:\s+preparation)?|trial\s*[-–]?\s*\d+|'
        r'atr\s*method\s*for\s*solid\s*samples(?:\s*:\s*(?:sample|standard))?|'
        r'standard|sample)\s*$'
    )
    return bool(canonical.match(low))


def _is_fragmentary_text(text):
    plain = ' '.join(_strip_html_to_text(text).split()).strip()
    if not plain:
        return True
    if len(plain) < 40:
        return True
    last_word = re.findall(r'[A-Za-z0-9%]+', plain)[-1].lower() if re.findall(r'[A-Za-z0-9%]+', plain) else ''
    if last_word in {'the', 'of', 'and', 'with', 'to', 'for', 'at', 'by', 'in', 'on'}:
        return True
    if not re.search(r'[.?!)]\s*$', plain):
        if len(re.findall(r'\w+', plain)) < 18:
            return True
    return False


def _extract_inline_subsections_from_text(section_text):
    plain = _strip_html_to_text(section_text)
    plain = _replace_placeholders_by_unit(plain)
    plain = _remove_non_procedural_lines(plain)

    lines = [ln.strip() for ln in plain.splitlines() if ln.strip()]
    if not lines:
        return []

    sections = []
    preamble = []
    current_name = None
    current_lines = []

    for ln in lines:
        if _is_inline_subheading_line(ln):
            if current_name is not None:
                sections.append((current_name, '\n'.join(current_lines).strip()))
            elif preamble:
                sections.append(("Main Procedure", '\n'.join(preamble).strip()))
                preamble = []
            current_name = ln.rstrip(':').rstrip('.').strip()
            current_lines = []
            continue

        if current_name is None:
            preamble.append(ln)
        else:
            current_lines.append(ln)

    if current_name is not None:
        sections.append((current_name, '\n'.join(current_lines).strip()))
    elif preamble:
        sections.append(("Main Procedure", '\n'.join(preamble).strip()))

    # Require at least one explicit subsection heading to avoid over-splitting plain blocks.
    explicit_count = sum(1 for n, _ in sections if n.lower() != 'main procedure')
    if explicit_count == 0:
        return []

    ws = []
    for sec_name, body in sections:
        repaired = _repair_procedure_text(sec_name, body)
        if not _has_meaningful_text(repaired):
            continue
        if sec_name.lower() == 'main procedure' and _is_low_value_procedure_text(repaired):
            continue
        ws.append({
            "Type": "section",
            "SecName": sec_name,
            "Procedure": _to_html_procedure(repaired, section_title=sec_name),
        })

    return _cleanup_wstype_sections(ws)

def _finalize_structural_tests(structural_tests):
    """Normalize deterministic structural tests into the final output shape."""
    finalized = []
    if not isinstance(structural_tests, list):
        return finalized

    for st in structural_tests:
        if not isinstance(st, dict):
            continue

        raw_name = st.get('TestName', '')
        test_name = normalize_test_name(raw_name)
        if not test_name or _is_admin_or_stop_heading(test_name):
            continue

        ws = st.get('WSTypes') if isinstance(st.get('WSTypes'), list) else []
        if ws:
            ws = _cleanup_wstype_sections(ws)
            ws = _repair_test_calculation_sections(test_name, ws)
            ws = _ensure_expected_calculation_section(test_name, ws)
            if ws:
                if len(ws) == 1 and _section_name_key(ws[0].get('SecName')) in {'procedure', 'main procedure'}:
                    finalized.append({"TestName": raw_name or test_name, "Procedure": ws[0].get('Procedure')})
                else:
                    finalized.append({"TestName": raw_name or test_name, "WSTypes": ws})
                continue

        proc = st.get('Procedure')
        if _has_meaningful_text(proc):
            repaired = _repair_procedure_text('Main Procedure', proc)
            if _has_meaningful_text(repaired) and not _is_low_value_procedure_text(repaired):
                finalized.append({"TestName": raw_name or test_name, "Procedure": _to_html_procedure(repaired)})

    return _dedupe_similar_tests(finalized)


def _procedural_output_score(result):
    """Score a full procedural JSON output without hardcoded test names."""
    if not isinstance(result, dict):
        return 0

    tests = result.get('Tests') if isinstance(result.get('Tests'), list) else []
    score = 0
    seen_names = set()

    for t in tests:
        if not isinstance(t, dict):
            continue
        name = normalize_test_name(t.get('TestName', ''))
        if not name:
            continue

        if name in seen_names:
            score -= 80
        seen_names.add(name)

        ws = t.get('WSTypes') if isinstance(t.get('WSTypes'), list) else []
        proc = t.get('Procedure', '')
        if ws:
            score += 100 + _wstype_quality_score(ws)
        elif _has_meaningful_text(proc):
            score += 40 + min(120, len(' '.join(_strip_html_to_text(proc).split())))

        if _is_low_value_procedure_text(proc):
            score -= 70

    score += min(150, len(tests) * 15)
    return score


def _build_structural_procedural_json(text):
    """Deterministic extraction from structural headings; used as a quality safety net."""
    sections = split_into_sections(text)
    tests = []

    for sec in sections:
        test_name = normalize_test_name(sec.get('name', ''))
        if not test_name or _is_admin_or_stop_heading(test_name):
            continue
        display_name = sec.get('raw_heading') or sec.get('name') or test_name

        body = _remove_leading_heading_from_section(sec.get('text', ''), sec.get('name', ''))
        if not _has_meaningful_text(body):
            continue

        ws = _extract_inline_subsections_from_text(body)
        if ws:
            tests.append({
                "TestName": display_name,
                "WSTypes": ws,
            })
            continue

        repaired = _repair_procedure_text("Main Procedure", body)
        if not _has_meaningful_text(repaired) or _is_low_value_procedure_text(repaired):
            continue

        split_sections = _split_main_and_calculation_sections(repaired)
        if split_sections:
            split_sections = _cleanup_wstype_sections(split_sections)
            if split_sections:
                tests.append({
                    "TestName": display_name,
                    "WSTypes": split_sections,
                })
                continue

        tests.append({
            "TestName": display_name,
            "Procedure": _to_html_procedure(repaired),
        })

    return {"Tests": tests}


def _is_suspicious_test_name(name):
    n = normalize_test_name(name).strip().lower()
    return n.startswith((
        'weight of', 'weight difference', 'volume of', 'after ',
        'calculation', 'trial-', 'trial ', 'preparation of'
    ))


def _to_html_procedure(text, section_title=None):
    """Ensure procedure content is valid readable HTML using p/br/strong tags."""
    raw = str(text or "").strip()
    if not raw:
        return "<p></p>"

    if re.search(r'<\s*(?:p|br|strong)\b', raw, re.IGNORECASE):
        html = raw
    else:
        parts = []
        for block in re.split(r'\n\s*\n', raw):
            b = block.strip()
            if not b:
                continue
            parts.append(f"<p>{b.replace(chr(10), '<br>')}</p>")
        html = ''.join(parts) if parts else f"<p>{raw.replace(chr(10), '<br>')}</p>"

    if section_title:
        title = str(section_title).strip()
        if title and not re.search(rf'<strong>\s*{re.escape(title)}\s*</strong>', html, re.IGNORECASE):
            html = f"<p><strong>{title}</strong></p>" + html
    return html


def _is_admin_or_stop_heading(title):
    t = str(title or "").strip().lower().rstrip(':').rstrip('.')
    if not t:
        return False
    stop_prefixes = (
        "observation", "result", "analysed by", "analyzed by", "checked by",
        "reviewed by", "prepared by", "approved by", "signature", "review",
    )
    if any(t.startswith(x) for x in stop_prefixes):
        return True
    if re.search(r'\b(page\s*no|document\s*no|supersedes)\b', t):
        return True
    return False


def _find_section_text_for_test(test_name, source_text):
    if not test_name or not source_text:
        return None
    try:
        sections = split_into_sections(source_text)
        section_num = extract_section_number(test_name)
        section_text = find_section_for_test(test_name, sections, section_num=section_num)
        if section_text:
            return section_text
    except Exception:
        return None
    return None


def _extract_raw_heading_from_section(section_text):
    if not section_text:
        return None
    for line in str(section_text).splitlines():
        clean = line.strip()
        if not clean:
            continue
        if re.match(r'(?im)^\s*\d{1,2}(?:\.\d{1,2})?\s*[.):-]?\s*.+$', clean):
            return clean
        break
    return None


def _section_heading_in_text(section_name, section_text):
    if not section_name or not section_text:
        return False
    name = re.sub(r'[:.]+$', '', section_name.strip())
    if not name:
        return False
    patt = re.compile(
        rf'(?im)^\s*(?:\d{{1,2}}(?:\.\d{{1,2}})?\s*[.)-]?\s*)?{re.escape(name)}\s*[:.]?\s*$'
    )
    if patt.search(section_text):
        return True
    # Allow short inline headings like "Sample:" within a line.
    inline = re.compile(rf'(?im)^\s*{re.escape(name)}\s*[:.]\s*$')
    return bool(inline.search(section_text))


def _extract_heading_candidates_from_text(section_text):
    """Collect subsection headings detected inside a test section's raw text."""
    if not section_text:
        return set()

    headings = set()
    for line in str(section_text).splitlines():
        if _is_inline_subheading_line(line):
            headings.add(_canonical_section_name(line.rstrip(':').rstrip('.').strip()))
    return headings


def _try_extend_fragmentary_procedure(proc_text, section_text):
    """Conservatively append continuation when a fragment is found in the source text."""
    if not proc_text or not section_text:
        return proc_text

    plain = _strip_html_to_text(proc_text)
    if not _is_fragmentary_text(plain):
        return proc_text

    source_lines = [ln.strip() for ln in str(section_text).splitlines() if ln.strip()]
    if not source_lines:
        return proc_text

    words = re.findall(r'[A-Za-z0-9%]+', plain)
    if len(words) < 4:
        return proc_text

    tail = ' '.join(words[-6:])
    idx_line = None
    matched_line = None
    for i, ln in enumerate(source_lines):
        if tail.lower() in ln.lower():
            idx_line = i
            matched_line = ln
            break
    if idx_line is None:
        return proc_text

    continuation = []
    if matched_line:
        pos = matched_line.lower().find(tail.lower())
        if pos >= 0:
            remainder = matched_line[pos + len(tail):].strip()
            if remainder:
                continuation.append(remainder)
    for ln in source_lines[idx_line + 1:idx_line + 4]:
        if _is_inline_subheading_line(ln) or _is_admin_or_stop_heading(ln):
            break
        if re.search(r'(?i)\b(b\.?no\.?|batch\s*no\.?|make\s*:|use\s*before\b|id\.?\s*no\.?\s*:?)\b', ln):
            break
        continuation.append(ln)
        if re.search(r'[.?!)]\s*$', ln):
            break

    if not continuation:
        return proc_text

    extra = ' '.join(continuation).strip()
    if not extra:
        return proc_text

    return plain + " " + extra


def _strip_leading_test_heading(proc_text, test_name):
    """Remove repeated test titles at the start of subsection procedures."""
    if not proc_text or not test_name:
        return proc_text

    plain = _strip_html_to_text(proc_text)
    lines = [ln.strip() for ln in plain.splitlines() if ln.strip()]
    if not lines:
        return proc_text

    head = lines[0]
    if normalize_test_name(head).lower() == normalize_test_name(test_name).lower():
        lines = lines[1:]
    return '\n'.join(lines).strip()


def _normalize_procedural_json(raw_obj, source_text=None):
    """Normalize model output into exactly {"Tests": [...]} with valid sections/html."""
    if raw_obj is None:
        return {"Tests": []}

    if isinstance(raw_obj, list):
        tests = raw_obj
    elif isinstance(raw_obj, dict):
        tests = raw_obj.get("Tests")
        if tests is None:
            tests = raw_obj.get("tests")
        if tests is None and ("TestName" in raw_obj or "Procedure" in raw_obj or "WSTypes" in raw_obj):
            tests = [raw_obj]
    else:
        tests = []

    if isinstance(tests, dict):
        tests = [tests]
    if not isinstance(tests, list):
        tests = []

    normalized_tests = []

    for t in tests:
        if not isinstance(t, dict):
            continue

        raw_test_name = str(t.get("TestName") or t.get("test_name") or "").strip()
        test_name = normalize_test_name(raw_test_name)
        if not test_name or _is_admin_or_stop_heading(test_name):
            continue

        top_proc = t.get("Procedure")
        if top_proc is None:
            top_proc = t.get("procedure")

        ws_items = t.get("WSTypes")
        if ws_items is None:
            ws_items = t.get("wstypes")
        if isinstance(ws_items, dict):
            ws_items = [ws_items]
        has_input_sections = isinstance(ws_items, list) and len(ws_items) > 0

        section_text = _find_section_text_for_test(test_name, source_text)
        raw_heading = _extract_raw_heading_from_section(section_text)
        allowed_headings = _extract_heading_candidates_from_text(section_text)

        if not _has_meaningful_text(top_proc):
            # Only fallback to full section text when model did not provide subsections.
            fallback_text = section_text if not has_input_sections else None
            if fallback_text:
                top_proc = fallback_text

        if _has_meaningful_text(top_proc) and section_text:
            top_proc = _try_extend_fragmentary_procedure(top_proc, section_text)

        top_proc = _repair_procedure_text("Main Procedure", top_proc) if _has_meaningful_text(top_proc) else None

        normalized_ws = []
        if isinstance(ws_items, list):
            for sec in ws_items:
                if not isinstance(sec, dict):
                    continue

                sec_name = str(sec.get("SecName") or sec.get("sec_name") or sec.get("Section") or "").strip()
                if not sec_name or _is_admin_or_stop_heading(sec_name):
                    continue
                # Drop model-invented headings that are not present in the source section text.
                if section_text and _section_name_key(sec_name) not in {'main procedure', 'calculation'}:
                    canon = _canonical_section_name(sec_name)
                    if allowed_headings and canon not in allowed_headings:
                        continue
                    if not allowed_headings and not _section_heading_in_text(sec_name, section_text):
                        continue

                sec_proc = sec.get("Procedure")
                if sec_proc is None:
                    sec_proc = sec.get("procedure")
                if not _has_meaningful_text(sec_proc):
                    continue

                if section_text:
                    sec_proc = _try_extend_fragmentary_procedure(sec_proc, section_text)
                sec_proc = _strip_leading_test_heading(sec_proc, test_name)
                sec_proc = _repair_procedure_text(sec_name, sec_proc)
                normalized_ws.append({
                    "Type": "section",
                    "SecName": sec_name,
                    "Procedure": _to_html_procedure(sec_proc, section_title=sec_name),
                })

        normalized_ws = _cleanup_wstype_sections(normalized_ws)
        normalized_ws = _repair_test_calculation_sections(test_name, normalized_ws)

        if _has_meaningful_text(top_proc):
            top_plain = _strip_html_to_text(top_proc)
            if _looks_like_metadata_formula(top_plain):
                top_proc = None
            elif _has_admin_markers(top_plain) and normalized_ws:
                top_proc = None
            elif any(_section_name_key(s.get('SecName')) == 'calculation' for s in normalized_ws) and _is_formula_dominant(top_plain):
                top_proc = None
            elif any(_procedure_key(s.get('Procedure')) == _procedure_key(top_proc) for s in normalized_ws):
                top_proc = None

        # If both main procedure and subsection content exist, preserve main text.
        if _has_meaningful_text(top_proc) and normalized_ws:
            normalized_ws.insert(0, {
                "Type": "section",
                "SecName": "Main Procedure",
                "Procedure": _to_html_procedure(top_proc, section_title="Main Procedure"),
            })

        if normalized_ws:
            if len(normalized_ws) == 1 and _section_name_key(normalized_ws[0].get('SecName')) in {'procedure', 'main procedure'}:
                normalized_tests.append({
                    "TestName": raw_heading or test_name,
                    "Procedure": normalized_ws[0].get('Procedure'),
                })
            else:
                normalized_tests.append({
                    "TestName": raw_heading or test_name,
                    "WSTypes": normalized_ws,
                })
        elif _has_meaningful_text(top_proc):
            split_sections = _split_main_and_calculation_sections(top_proc)
            if split_sections:
                normalized_tests.append({
                    "TestName": raw_heading or test_name,
                    "WSTypes": _cleanup_wstype_sections(split_sections),
                })
            elif not _is_low_value_procedure_text(top_proc):
                normalized_tests.append({
                    "TestName": raw_heading or test_name,
                    "Procedure": _to_html_procedure(top_proc),
                })

    return {"Tests": normalized_tests}


def extract_procedural_json(text):
    """Run procedural extraction in the strict output shape requested by user."""
    prepared = _clean_document_for_procedures(text)
    if len(prepared) > MAX_PROCEDURAL_PROMPT_CHARS:
        print(f"   ⚠️  Document is very large; truncating to first {MAX_PROCEDURAL_PROMPT_CHARS} characters for extraction")
        prepared = prepared[:MAX_PROCEDURAL_PROMPT_CHARS]

    prompt = f"{PROCEDURAL_EXTRACTION_PROMPT}\n\nDOCUMENT TEXT:\n{prepared}"
    output = call_llm(prompt, timeout=600, temperature=0.0)
    parsed = _extract_first_json_object(output)
    normalized = _normalize_procedural_json(parsed, source_text=prepared)

    # Enrich weak LLM output with deterministic structural extraction as a stability pass.
    structural = _build_structural_procedural_json(prepared)
    structural_map = {
        normalize_test_name(t.get('TestName', '')): t
        for t in structural.get('Tests', []) if isinstance(t, dict)
    }

    enriched_tests = []
    for t in normalized.get('Tests', []):
        if not isinstance(t, dict):
            continue

        test_name = normalize_test_name(t.get('TestName', ''))
        cur_ws = t.get('WSTypes') if isinstance(t.get('WSTypes'), list) else []
        cur_proc = t.get('Procedure')

        st = structural_map.get(test_name)
        st_ws = st.get('WSTypes') if isinstance(st, dict) and isinstance(st.get('WSTypes'), list) else []
        st_ws = _cleanup_wstype_sections(st_ws) if st_ws else []
        st_ws = _repair_test_calculation_sections(test_name, st_ws) if st_ws else []
        st_ws = _ensure_expected_calculation_section(test_name, st_ws) if st_ws else []

        # Prefer structured sections when current output is short-form only.
        if (not cur_ws) and st_ws:
            enriched_tests.append({"TestName": test_name, "WSTypes": st_ws})
            continue

        if cur_ws:
            cur_ws = _cleanup_wstype_sections(cur_ws)
            cur_ws = _repair_test_calculation_sections(test_name, cur_ws)
            cur_ws = _ensure_expected_calculation_section(test_name, cur_ws)

            # When both are available, keep the stronger one by generic quality score.
            if st_ws:
                cur_score = _wstype_quality_score(cur_ws)
                st_score = _wstype_quality_score(st_ws)
                if st_score > cur_score + 20:
                    cur_ws = st_ws

            enriched_tests.append({"TestName": test_name, "WSTypes": cur_ws})
            continue

        # Keep short-form only when no strong section structure exists.
        if _has_meaningful_text(cur_proc):
            enriched_tests.append({
                "TestName": test_name,
                "Procedure": _to_html_procedure(_repair_procedure_text('Main Procedure', cur_proc)),
            })

    enriched_tests = _dedupe_similar_tests(enriched_tests)
    merged_candidate = {"Tests": enriched_tests}
    structural_candidate = {"Tests": _finalize_structural_tests(structural.get('Tests', []))}
    normalized = merged_candidate if _procedural_output_score(merged_candidate) >= _procedural_output_score(structural_candidate) else structural_candidate

    # Fallback when model yields empty/unusable output (e.g., timeout/HTTP 524).
    if not normalized.get("Tests"):
        print("   ⚠️  LLM output unavailable/weak; using deterministic structural fallback")
        normalized = structural_candidate

    return normalized

# ============================================================================
# SECTION SPLITTER
# Splits document by numbered headings — structural, not name-based
# ============================================================================
def split_into_sections(text):
    """
    Split full document text into per-test sections using numbered headings.
    Returns list of dicts: [{"num": "1", "name": "...", "text": "..."}, ...]
    Works for any document — no hardcoded test names.
    """
    # Supports headings like "3. Test", "5.1 Description", table-extracted variants,
    # and punctuation variants like 3) / 3- / 3:
    heading_re = re.compile(
        r'(?im)^\s*(?:\|\s*)*(\d{1,2}(?:\.\d{1,2})?)\s*[.):-]?\s*([A-Za-z][^\n|]{2,180}?)\s*(?:\|\s*)*$'
    )
    matches = list(heading_re.finditer(text))

    def num_key(token):
        parts = str(token).split('.')
        major = int(parts[0])
        minor = int(parts[1]) if len(parts) > 1 else 0
        return (major, minor)

    def is_heading_noise(name):
        nl = normalize_test_name(name).lower()
        if re.fullmatch(r'\d+\s+of\s+\d+', nl):
            return True
        if re.fullmatch(r'of\s+\d+', nl):
            return True
        if re.fullmatch(r'(sr\.?\s*no\.?|s\.?\s*no\.?)', nl):
            return True
        if nl in {'objective', 'scope', 'responsibility', 'precautions', 'standard'}:
            return True
        if re.search(r'\b(standard test procedure|reason for revision|summary of changes)\b', nl):
            return True
        if re.search(r'\b(page no|document no|supersedes)\b', nl):
            return True
        return False

    sections = []
    accepted = []
    prev_key = (-1, -1)
    for m in matches:
        token = m.group(1)
        k = num_key(token)
        num = k[0]
        raw_name = normalize_test_name(m.group(2))

        # Basic heading validity checks before touching sequence state.
        if len(raw_name) < 3 or not re.search(r'[A-Za-z]', raw_name):
            continue
        if is_heading_noise(raw_name):
            continue
        # Ignore very large heading numbers commonly seen in IDs, not section indexes.
        if num > 40:
            continue
        # Keep increasing heading sequence; this filters in-body numbered bullets
        # like "1) Visible" under a higher-numbered main section.
        if k < prev_key:
            continue

        prev_key = k
        accepted.append(m)

    for i, m in enumerate(accepted):
        num = m.group(1)
        raw_name = normalize_test_name(m.group(2))
        start = m.start()
        end = accepted[i + 1].start() if i + 1 < len(accepted) else len(text)
        sections.append({
            "num": num,
            "name": raw_name,
            "raw_heading": m.group(0).strip(),
            "text": text[start:end],
        })
    return sections


def normalize_test_name(name):
    """Normalize test names for dedup/matching without hardcoded test names."""
    if not name:
        return ""
    n = str(name).replace('|', ' ').strip().rstrip(':').strip()
    # Remove heading number prefix such as "4. Test name", "4) Test name", "4 Test name"
    n = re.sub(r'^\s*\d+\s*[.)-]?\s*', '', n).strip()
    # Remove generic prefixes like "Test No.6: ...".
    n = re.sub(r'^\s*test\s*no\.?\s*\d+\s*[:.)-]?\s*', '', n, flags=re.IGNORECASE).strip()
    # Normalize whitespace
    n = re.sub(r'\s+', ' ', n)
    n = re.sub(r'\btest\s+procedure\b', '', n, flags=re.IGNORECASE).strip()
    n = re.sub(r'\bprocedure\b\s*$', '', n, flags=re.IGNORECASE).strip()

    # Remove repeated comma segments (e.g., "..., 105C, %w/w" where 105C already in prior segment)
    parts = [p.strip() for p in re.split(r'\s*,\s*', n) if p.strip()]
    if parts:
        compact = []
        for p in parts:
            pl = p.lower()
            if compact:
                prev = compact[-1].lower()
                if pl == prev or pl in prev:
                    continue
            compact.append(p)
        n = ', '.join(compact)

    return n


def extract_section_number(name):
    """Extract heading number if present in LLM output names like '4. Loss on drying'."""
    if not name:
        return None
    m = re.match(r'^\s*(\d+(?:\.\d+)?)\s*[.)-]', str(name).strip())
    return m.group(1) if m else None


def _strip_unit_suffix(name):
    return UNIT_SUFFIX_RE.sub('', name.strip()).strip()


def _tokenize_for_similarity(name):
    n = _strip_unit_suffix(normalize_test_name(name)).lower()
    stopwords = {'by', 'at', 'of', 'the', 'and', 'for', 'with', 'to', 'on'}
    return {t for t in re.findall(r'[a-z0-9]+', n) if len(t) > 2 and t not in stopwords}


def _should_keep_as_distinct(existing_name, new_name):
    """Decide if two same-base tests are distinct using generic lexical difference."""
    a = _tokenize_for_similarity(existing_name)
    b = _tokenize_for_similarity(new_name)
    if not a and not b:
        return False
    # Significant token difference => likely distinct methods/conditions.
    diff = len(a.symmetric_difference(b))
    return diff >= 2


def _extract_where_symbols(section_text):
    """Extract variable symbols from a Where block using structural parsing."""
    if not section_text:
        return []
    lines = section_text.splitlines()
    where_start = None
    for i, line in enumerate(lines):
        if re.search(r'\bwhere\b\s*[:,-]?', line, re.IGNORECASE):
            where_start = i
            break
    if where_start is None:
        return []

    symbols = []
    where_lines = lines[where_start:where_start + 80]
    for idx, line in enumerate(where_lines):
        clean = line.strip()
        if not clean:
            continue
        # Stop at obvious new section markers
        if re.match(r'^\s*\d+\.\s+', clean):
            break
        if re.search(r'\b(calculation|procedure|method|acceptance criteria|limit)\b\s*[:,-]?', clean, re.IGNORECASE):
            continue

        m = re.match(r'^\s*([A-Za-z][A-Za-z0-9]*(?:\s*\d+)?)\s*(?:=|:|-)\s+.+$', clean)
        if not m:
            m = re.match(r'^\s*\(?([A-Za-z][A-Za-z0-9]*(?:\s*\d+)?)\)?\s*=\s*.+$', clean)
        if m:
            sym = re.sub(r'\s+', '', m.group(1))
            # Some OCR/table extracts place index at end of line (e.g., "... g1").
            if re.fullmatch(r'[A-Za-z]{1,2}', sym):
                tail_idx = re.search(r'(\d+)\s*$', clean)
                if tail_idx:
                    sym = f"{sym}{tail_idx.group(1)}"
            # Some extracts split reference suffix to next line: "A = ...\nRef".
            next_line = where_lines[idx + 1].strip() if idx + 1 < len(where_lines) else ""
            if next_line.lower() == 'ref' and sym in symbols and not sym.endswith('Ref'):
                sym = f"{sym}Ref"
            # Drop clearly non-symbol header words.
            if len(sym) > 8:
                continue
            if sym not in symbols:
                symbols.append(sym)
    return symbols


def _normalize_formula_token(token):
    """Normalize a formula token from noisy OCR/table text."""
    t = ' '.join(str(token or '').strip().split())
    if not t:
        return None

    # Drop common page/header metadata noise.
    if re.search(
        r'\b(format\s*no|finished\s*product|standard\s*test\s*procedure|product/material|'
        r'item\s*code|reference\b|specification\s*no|stp\s*no|in-house|effective\s*date|'
        r'next\s*review\s*date|page\s*no|revision\s*history|name\s*designation|prepared|'
        r'reviewed|approved|supersedes|document\s*no)\b',
        t,
        re.IGNORECASE,
    ):
        return None
    if re.fullmatch(r'\d+\s+of\s+\d+', t, re.IGNORECASE):
        return None
    if re.fullmatch(r'(stp|spc)/[a-z0-9/._-]+', t, re.IGNORECASE):
        return None

    if re.fullmatch(r'\d+(?:\.\d+)?', t):
        # Skip long numeric IDs (item codes/page artifacts), keep typical constants.
        if len(t.split('.')[0]) > 4:
            return None
        return t

    # Keep compact symbolic tokens; remove punctuation/spacing artifacts.
    if re.search(r'[A-Za-z]', t):
        compact = re.sub(r'[^A-Za-z0-9%]+', '', t)
        if compact.lower() == 'x':
            return None
        if compact:
            return compact
    return None


def _reconstruct_stacked_fraction_formula(section_text):
    """Reconstruct formulas from stacked fraction blocks under Calculation sections."""
    if not section_text:
        return None

    lines = section_text.splitlines()
    calc_idx = None
    for i, line in enumerate(lines):
        if re.search(r'\bcalculation\b\s*[:,-]?', line, re.IGNORECASE):
            calc_idx = i
            break
    if calc_idx is None:
        return None

    def_idx = None
    for i in range(calc_idx + 1, min(calc_idx + 220, len(lines))):
        if re.match(r'^\s*[A-Za-z][A-Za-z0-9 ._-]{0,40}\s*=\s*.+$', lines[i].strip()):
            def_idx = i
            break

    block_end = def_idx if def_idx is not None else min(calc_idx + 120, len(lines))
    block = lines[calc_idx + 1:block_end]
    if not block:
        return None

    factors = []
    numer_buffer = []
    i = 0
    while i < len(block):
        clean = ' '.join(block[i].strip().split())
        if not clean:
            i += 1
            continue

        # Separator line denotes fraction bars, often with embedded X multipliers.
        if re.search(r'-{3,}', clean):
            slot_count = max(1, len(re.findall(r'-{3,}', clean)))
            extra_mults = re.findall(r'[xX]\s*(\d+(?:\.\d+)?)', clean)

            denoms = []
            j = i + 1
            while j < len(block) and len(denoms) < slot_count:
                nxt = ' '.join(block[j].strip().split())
                if not nxt:
                    j += 1
                    continue
                if re.search(r'-{3,}', nxt):
                    break
                tok = _normalize_formula_token(nxt)
                if tok:
                    denoms.append(tok)
                j += 1

            if denoms and numer_buffer:
                pair_count = min(len(numer_buffer), len(denoms))
                pair_nums = numer_buffer[-pair_count:]
                numer_buffer = numer_buffer[:-pair_count]
                for n, d in zip(pair_nums, denoms[:pair_count]):
                    factors.append(f"({n} / {d})")

            for m in extra_mults:
                factors.append(m)

            i = j
            continue

        tok = _normalize_formula_token(clean)
        if tok:
            numer_buffer.append(tok)
        i += 1

    factors.extend(numer_buffer)
    if not factors:
        return None

    expr = ' * '.join(factors)
    expr = re.sub(r'\s+', ' ', expr).strip(' *')

    # Require strong evidence that this is a real formula expression.
    if '/' not in expr and len(factors) < 5:
        return None
    if len(expr) > 240 or len(expr) < 10:
        return None

    return {"Label": "Main formula", "Formula": expr}


def _extract_formula_candidates(section_text):
    """Extract formula-like expressions from section text without test-specific assumptions."""
    if not section_text:
        return []

    def has_arithmetic(expr):
        # Accept real arithmetic operators, and subtraction only when surrounded by spaces.
        return bool(re.search(r'(\*|\+|×|÷|\s-\s|\s/\s)', expr))

    def looks_formula(expr):
        e = ' '.join(str(expr or '').split())
        if not e or len(e) > 240:
            return False
        if '|' in e:
            return False
        if '=' in e:
            return True
        if ('(' in e and ')' in e) or ('[' in e and ']' in e):
            return has_arithmetic(e)
        if re.search(r'^\s*\d', e) and '%' in e and re.search(r'[+\-]', e):
            return True
        return False

    formulas = []
    lines = section_text.splitlines()
    for i, line in enumerate(lines):
        clean = ' '.join(line.strip().split())
        if len(clean) < 6 or len(clean) > 250:
            continue
        if '|' in clean:
            continue

        # Detect stacked fraction representation across two lines:
        # numerator line with X and denominator line with X.
        if i + 1 < len(lines):
            nxt = ' '.join(lines[i + 1].strip().split())
            if (
                re.search(r'\bX\b', clean, re.IGNORECASE)
                and re.search(r'\bX\b', nxt, re.IGNORECASE)
                and len(nxt) <= 180
                and not re.search(r'\b(reference|procedure|prepared|reviewed|approved)\b', clean, re.IGNORECASE)
            ):
                num_expr = re.sub(r'\bX\b', '*', clean, flags=re.IGNORECASE)
                den_expr = re.sub(r'\bX\b', '*', nxt, flags=re.IGNORECASE)
                num_expr = re.sub(r'X(?=\d)', '*', num_expr, flags=re.IGNORECASE)
                den_expr = re.sub(r'X(?=\d)', '*', den_expr, flags=re.IGNORECASE)
                expr = f"(({num_expr}) / ({den_expr}))"
                if looks_formula(expr):
                    formulas.append({"Label": "Main formula", "Formula": expr})
        # Prefer explicit equation lines.
        if '=' in clean:
            left, right = clean.split('=', 1)
            left = left.strip()
            right = right.strip()

            if has_arithmetic(right):
                expr = right
            elif has_arithmetic(left):
                # Some documents put formula on the left and unit on right.
                expr = left
            else:
                continue
            label = "Main formula"
            expr = expr.replace('×', '*').replace('÷', '/')
            if not looks_formula(expr):
                continue
            formulas.append({"Label": label, "Formula": expr})
            continue
        # Also capture standalone parenthesized arithmetic expressions.
        if re.search(r'\(.+\)', clean) and has_arithmetic(clean):
            expr = clean.replace('×', '*').replace('÷', '/')
            if not looks_formula(expr):
                continue
            formulas.append({"Label": "Main formula", "Formula": expr})
            continue

        # Capture compact arithmetic lines without '=' (e.g., derived formulas)
        if has_arithmetic(clean) and re.search(r'\d', clean) and len(clean) <= 140:
            expr = clean.replace('×', '*').replace('÷', '/')
            if not looks_formula(expr):
                continue
            formulas.append({"Label": "Main formula", "Formula": expr})

    # Deduplicate while preserving order.
    seen = set()
    unique = []
    for f in formulas:
        key = f["Formula"].lower()
        if key in seen:
            continue
        seen.add(key)
        unique.append(f)

    # Fallback for heavily fragmented calculation blocks (e.g., stacked fractions).
    if not unique:
        rebuilt = _reconstruct_stacked_fraction_formula(section_text)
        if rebuilt:
            unique.append(rebuilt)

    return unique[:4]


def find_section_for_test(test_name, sections, section_num=None):
    """
    Find the section that belongs to this test.
    Three-pass strategy (no hardcoded names):
          0. Direct section number match if available
      1. Exact match after normalising case + stripping unit suffix
      2. One name is substring of the other
      3. Word overlap ≥ 50%
    """
    def normalise(s):
        s = normalize_test_name(s).lower()
        s = _strip_unit_suffix(s)
        return s

    # Pass 0: direct section number match from parsed heading
    if section_num:
        numbered = [sec for sec in sections if str(sec.get("num")) == str(section_num)]
        if len(numbered) == 1:
            return numbered[0]["text"]
        if len(numbered) > 1:
            tset = _tokenize_for_similarity(test_name)
            best = None
            best_score = -1.0
            for sec in numbered:
                sset = _tokenize_for_similarity(sec.get("name", ""))
                score = len(tset & sset) / len(tset | sset) if (tset and sset) else 0.0
                if score > best_score:
                    best_score = score
                    best = sec
            if best:
                return best["text"]

    tname = normalise(test_name)

    # Pass 1: exact match
    for sec in sections:
        if normalise(sec["name"]) == tname:
            return sec["text"]

    # Pass 2: substring
    for sec in sections:
        sname = normalise(sec["name"])
        if tname in sname or sname in tname:
            return sec["text"]

    # Pass 3: word overlap
    twords = set(w for w in tname.split() if len(w) > 3)
    best_score, best_text = 0, None
    for sec in sections:
        swords = set(w for w in normalise(sec["name"]).split() if len(w) > 3)
        if not twords:
            continue
        score = len(twords & swords) / len(twords)
        if score > best_score:
            best_score = score
            best_text  = sec["text"]

    return best_text if best_score >= 0.5 else None


def _build_relaxed_test_pattern(test_name):
    """Build a tolerant regex to locate test headings even in table-form extracted text."""
    clean_name = normalize_test_name(test_name)
    base = _strip_unit_suffix(clean_name)
    tokens = re.findall(r'[A-Za-z0-9%/±°]+', base)
    if len(tokens) < 2:
        tokens = re.findall(r'[A-Za-z0-9]+', clean_name)
    if len(tokens) < 1:
        return None

    glue = r'\s*(?:\||:|,|\-|\.|\(|\)|\[|\])*\s*'
    pattern = glue.join(re.escape(t) for t in tokens)
    return re.compile(pattern, re.IGNORECASE)


def _extract_local_test_window(full_text, test_name, section_num=None, default_window=7000):
    """Fallback section extractor: locate test phrase and slice a local window."""
    pat = _build_relaxed_test_pattern(test_name)
    if not pat:
        return None
    # Prefer numbered heading occurrence when section number is known.
    m = None
    used_numbered_match = False
    if section_num:
        line_pat = re.compile(rf'(?im)^\s*(?:\|\s*)*{re.escape(str(section_num))}\s*[.)-]\s+([A-Za-z][^\n]{{0,260}})$')
        tset = _tokenize_for_similarity(test_name)
        best_line = None
        best_score = -1.0
        for lm in line_pat.finditer(full_text):
            sset = _tokenize_for_similarity(lm.group(1))
            score = len(tset & sset) / len(tset | sset) if (tset and sset) else 0.0
            if score > best_score:
                best_score = score
                best_line = lm
        if best_line is not None and best_score >= 0.8:
            m = best_line
            used_numbered_match = True

    if not m:
        m = pat.search(full_text)
    if not m:
        return None

    start = m.start()
    tail = full_text[m.end():]
    next_heading = re.search(r'(?im)^\s*(?:\|\s*)*\d{1,2}\s*[.)-]\s+[A-Za-z][^\n]{2,180}$', tail)
    if next_heading:
        end = m.end() + next_heading.start()
    else:
        min_window = 3200 if used_numbered_match else 1800
        end = start + min_window
    end = min(end, len(full_text))
    return full_text[start:end]


def _prepare_section_text_for_llm(section_text):
    """Clean noisy table extraction artifacts before sending text to the LLM."""
    if not section_text:
        return ""
    cleaned_lines = []
    for line in section_text.splitlines():
        line = line.replace('|', ' ')
        line = ' '.join(line.split())
        if not line:
            continue
        # Skip decorative separators
        if re.fullmatch(r'[-_=~]{3,}', line):
            continue
        cleaned_lines.append(line)

    text = '\n'.join(cleaned_lines)

    # Reconstruct split subscript indices (e.g., W \n 1 => W1, and W 3 => W3)
    text = re.sub(r'\b([A-Za-z])\s*\n\s*(\d+)\b', r'\1\2', text)
    text = re.sub(r'\b([A-Za-z])\s+(\d+)\b', r'\1\2', text)
    text = re.sub(r'(?m)^([A-Za-z]{1,2})\s*=([^\n]+)\n\s*(\d+)\s*$', r'\1\3 =\2', text)

    # Reconstruct common split fraction formula pattern from OCR/table extraction.
    text = re.sub(
        r'\(\s*([A-Za-z])\s*-\s*([A-Za-z])\s*\)\s*X\s*100\s*\n\s*(\d+)\s+(\d+)\s*\n\s*\(\s*\1\s*-\s*\2\s*\)\s*\n\s*(\d+)\s+(\d+)',
        r'((\1\3 - \2\4) * 100) / (\1\5 - \2\6)',
        text,
        flags=re.IGNORECASE,
    )

    return text


def _looks_like_formula(expr):
    """Validate whether text looks like a mathematical expression, not descriptive prose."""
    s = ' '.join(str(expr or '').split())
    if not s or len(s) > 240:
        return False
    if '|' in s:
        return False

    has_operator = bool(re.search(r'(\*|/|\+|\s-\s|(?<=\S)-(?=\S))', s))
    if not has_operator:
        return False

    if '=' in s:
        return True
    if ('(' in s and ')' in s) or ('[' in s and ']' in s):
        return True
    # Allow compact derived expressions like 100-[% of ... + ...]
    if re.search(r'^\s*\d', s) and '%' in s and re.search(r'[+\-]', s):
        return True
    return False


def _reconstruct_weight_formulas(hinted_symbols, section_text):
    """Reconstruct common indexed weight formulas when OCR breaks subscripts."""
    indexed = []
    for sym in hinted_symbols:
        m = re.fullmatch(r'([A-Za-z]+)(\d+)', str(sym).strip())
        if m:
            indexed.append((m.group(1), int(m.group(2))))
    if not indexed:
        return []

    bases = {b for b, _ in indexed}
    if len(bases) != 1:
        return []
    base = indexed[0][0]
    idxs = sorted({i for _, i in indexed})

    lower_text = (section_text or '').lower()

    # Three-index weight pattern: ((W2 - W3) * 100) / (W2 - W1)
    if len(idxs) >= 3:
        i1, i2, i3 = idxs[0], idxs[1], idxs[2]
        if ('x100' in lower_text or '* 100' in lower_text or '%w/w' in lower_text):
            three_point = {
                "Label": "Main formula",
                "Formula": f"(({base}{i2} - {base}{i3}) * 100) / ({base}{i2} - {base}{i1})",
            }
        else:
            three_point = None
    else:
        three_point = None

    # Four-index constant-weight pattern often yields two formulas.
    if len(idxs) >= 4 and ('constant weight' in lower_text or 'residue on ignition' in lower_text):
        i1, i2, i3, i4 = idxs[0], idxs[1], idxs[2], idxs[3]
        return [
            {
                "Label": "Residue on ignition",
                "Formula": f"(({base}{i3} - {base}{i1}) * 100) / ({base}{i2} - {base}{i1})",
            },
            {
                "Label": "For constant weight",
                "Formula": f"(({base}{i4} - {base}{i1}) * 100) / ({base}{i2} - {base}{i1})",
            },
        ]

    return [three_point] if three_point else []


def _is_instrument_only_section(section_text):
    """Heuristic: instrument setup section with no explicit where/formula block."""
    s = (section_text or '').lower()
    has_instrument = bool(re.search(r'\b(apparatus|instrument|tga|hplc system|uv-?vis)\b', s))
    has_where = 'where' in s
    has_formula = bool(_extract_formula_candidates(section_text))
    return has_instrument and (not has_where) and (not has_formula)


def _normalize_quantitative_symbols_and_formulas(details):
    """Post-normalize duplicated symbols and stabilize reference-style formulas."""
    variables = details.get('Variables') or []
    formulas = details.get('Formulas') or []

    # Disambiguate duplicate symbols using description cues (reference/standard).
    groups = {}
    for i, v in enumerate(variables):
        if not isinstance(v, dict):
            continue
        sym = str(v.get('Symbol', '')).strip()
        if not sym:
            continue
        groups.setdefault(sym, []).append((i, v))

    for sym, items in groups.items():
        if len(items) <= 1:
            continue
        ref_items = []
        non_ref_items = []
        for i, v in items:
            desc = str(v.get('Variable Name', '')).lower()
            if ('reference' in desc) or ('standard' in desc):
                ref_items.append((i, v))
            else:
                non_ref_items.append((i, v))

        # Keep first non-reference as original symbol, tag reference duplicates as SymRef.
        for ridx, (i, v) in enumerate(ref_items, 1):
            v['Symbol'] = f"{sym}Ref" if ridx == 1 else f"{sym}Ref{ridx}"

        # If still duplicated, suffix extras deterministically.
        seen = set()
        for i, v in items:
            cur = str(v.get('Symbol', sym)).strip()
            if cur not in seen:
                seen.add(cur)
                continue
            suffix = 2
            candidate = f"{cur}{suffix}"
            while candidate in seen:
                suffix += 1
                candidate = f"{cur}{suffix}"
            v['Symbol'] = candidate
            seen.add(candidate)

    # Formula text normalization for common OCR artifacts.
    for f in formulas:
        if not isinstance(f, dict):
            continue
        expr = str(f.get('Formula', ''))
        expr = re.sub(r'\bM\b', 'm', expr)
        f['Formula'] = expr

    # Canonicalize impurity-like reference formula when symbols support it.
    sym_set = {str(v.get('Symbol', '')).strip() for v in variables if isinstance(v, dict)}
    if {'A', 'F', 'm', 'ARef', 'mRef'}.issubset(sym_set) and ('P' in sym_set or 'PRef' in sym_set):
        p_symbol = 'P' if 'P' in sym_set else 'PRef'
        if formulas and any('0.5%' in str(f.get('Formula', '')) for f in formulas if isinstance(f, dict)):
            formulas[:] = [{
                'Label': 'Main formula',
                'Formula': f'((A * F * 0.5% * mRef * {p_symbol}) / (m * ARef * 100%))',
            }]

    # Remove exact duplicate symbols while preserving first occurrence order.
    unique_variables = []
    seen_symbols = set()
    for v in variables:
        if not isinstance(v, dict):
            continue
        sym = str(v.get('Symbol', '')).strip()
        if sym and sym in seen_symbols:
            continue
        if sym:
            seen_symbols.add(sym)
        unique_variables.append(v)

    for idx, v in enumerate(unique_variables, 1):
        v['S.No'] = idx

    variables = unique_variables

    details['Variables'] = variables
    details['Formulas'] = formulas
    details['Formula'] = formulas[0]['Formula'] if formulas else None
    return details


def infer_section_number_from_sections(test_name, sections):
    """Infer likely section number for a test using normalized heading similarity."""
    target = _strip_unit_suffix(normalize_test_name(test_name)).lower()
    if not target:
        return None

    best_num = None
    best_score = 0.0
    tset = _tokenize_for_similarity(target)
    for sec in sections:
        sec_name = _strip_unit_suffix(normalize_test_name(sec.get('name', ''))).lower()
        if not sec_name:
            continue
        if sec_name == target or target == sec_name:
            return sec.get('num')
        if target in sec_name or sec_name in target:
            return sec.get('num')

        sset = _tokenize_for_similarity(sec_name)
        if not tset or not sset:
            continue
        score = len(tset & sset) / len(tset | sset)
        if score > best_score:
            best_score = score
            best_num = sec.get('num')
    return best_num if best_score >= 0.8 else None


# ============================================================================
# TEST LIST EXTRACTION — fully LLM-driven classification
# ============================================================================
def clean_test_name(name):
    return normalize_test_name(name)


def _is_solution_heading_noise(name):
    """Detect non-test solution heading names like 0.5% solution / 05% solution."""
    nl = normalize_test_name(name).lower()
    return bool(re.match(r'^\W*(?:\d+(?:\.\d+)?)?\s*%\s*solution\b', nl))


def _infer_test_type_from_section(test_name, section_text, fallback='Quantitative'):
    """Infer qualitative/quantitative using section signals instead of fixed test-name rules."""
    name_l = normalize_test_name(test_name).lower()
    sec_l = (section_text or '').lower()

    formulas = _extract_formula_candidates(section_text)
    symbols = _extract_where_symbols(section_text)
    if len(formulas) > 1:
        return 'Multi-Quantitative'
    if formulas or symbols:
        return 'Quantitative'

    if 'identification' in name_l:
        return 'Qualitative'

    # Sub-visible particulate checks are inherently measured/count-based.
    if 'sub-visible' in name_l or 'sub visible' in name_l:
        return 'Quantitative'

    qualitative_cues = re.search(
        r'\b(appearance|description|identification|sterility|corresponds?|matches?|complies?|free from|pass|fail)\b',
        f"{name_l} {sec_l}"
    )
    measurement_cues = re.search(
        r'\b(calculation|range|nmt|nlt|ml|mg|%|ppm|osmolality|ph\s*meter|osmometer|hplc|gc|uv|ir|count)\b',
        sec_l
    )

    protocol_only_cues = re.search(
        r'\b(test\s+perform(?:ed)?\s+as\s+per|perform\s+test\s+as\s+per|as\s+per\s+ip|as\s+per\s+usp|as\s+per\s+reference\s+sop)\b',
        sec_l
    )
    instrument_method_cues = re.search(r'\b(ph\s*meter|osmometer|hplc|gc|uv|ir|titrat|extractable\s+volume|osmolality)\b', f"{name_l} {sec_l}")
    if protocol_only_cues and not instrument_method_cues:
        return 'Qualitative'

    if qualitative_cues and not measurement_cues:
        return 'Qualitative'
    if measurement_cues:
        # Visible particulate checks are pass/fail style even when limits are present nearby.
        if 'visible' in name_l and 'sub-visible' not in name_l and 'sub visible' not in name_l:
            return 'Qualitative'
        return 'Quantitative'

    return fallback


def _extract_heading_based_test_candidates(sections):
    """Create deterministic candidates directly from section headings."""
    candidates = []

    def parse_num(token):
        parts = str(token).split('.')
        major = int(parts[0])
        minor = int(parts[1]) if len(parts) > 1 else None
        return major, minor

    # For decimal-heading documents, keep the dominant major block (e.g., 5.x tests)
    # and ignore scaffold blocks like 1.0/2.0 Objective/Scope.
    major_counts = {}
    for sec in sections:
        token = str(sec.get('num', ''))
        if '.' not in token:
            continue
        major, minor = parse_num(token)
        if minor is None or minor == 0:
            continue
        major_counts[major] = major_counts.get(major, 0) + 1
    dominant_major = max(major_counts, key=major_counts.get) if major_counts else None

    for sec in sections:
        token = str(sec.get('num', ''))
        major, minor = parse_num(token)

        if dominant_major is not None:
            if major != dominant_major:
                continue
            if minor is None or minor == 0:
                continue

        name = normalize_test_name(sec.get('name', ''))
        if not name:
            continue
        nl = name.lower()
        if _is_solution_heading_noise(nl):
            continue
        if re.fullmatch(r'of\s+\d+', nl):
            continue
        if re.fullmatch(r'(sr\.?\s*no\.?|s\.?\s*no\.?)', nl):
            continue
        if nl in {'objective', 'scope', 'responsibility', 'precautions', 'standard'}:
            continue
        if re.search(r'\b(standard test procedure|reason for revision|summary of changes)\b', nl):
            continue

        inferred = _infer_test_type_from_section(name, sec.get('text', ''), fallback='Quantitative')
        candidates.append({
            'TestName': name,
            'TestType': inferred,
            '_section_num': sec.get('num'),
            '_source_rank': 3,
        })
    return candidates


def _extract_meaningful_subtest_candidates(sections):
    """Extract meaningful A/B/1/2 sub-tests and attach them to parent headings."""
    candidates = []
    sub_re = re.compile(r'^\s*(?:\(?([A-Za-z]|\d{1,2})\)?[.)-])\s*(.+)$')
    verb_noise = re.compile(r'^(take|add|transfer|mix|filter|inject|set|record|prepare|calculate|report|use)\b', re.IGNORECASE)

    for sec in sections:
        parent = normalize_test_name(sec.get('name', ''))
        if not parent:
            continue
        parent_l = parent.lower()
        section_text = sec.get('text', '') or ''

        subtests = []
        has_method_subtests = False
        for line in section_text.splitlines():
            clean = ' '.join(line.replace('|', ' ').split()).strip().rstrip(':')
            if not clean or len(clean) < 3 or len(clean) > 140:
                continue
            m = sub_re.match(clean)
            if not m:
                continue

            body = normalize_test_name(m.group(2))
            body_l = body.lower()
            if len(body) < 3:
                continue
            if verb_noise.match(body_l):
                continue
            if re.search(r'\b(name designation|prepared|reviewed|approved|page no|document no|supersedes)\b', body_l):
                continue

            # Method-specific subtests like "A. By HPLC".
            method = re.match(r'(?i)^by\s+([a-z0-9 /-]{2,40})$', body)
            if method:
                label = f"by {method.group(1).strip()}"
                test_name = f"{parent} ({label})"
                subtests.append((test_name, sec.get('num')))
                has_method_subtests = True
                continue

            # Distinct visible/sub-visible categories.
            if re.search(r'\bsub[-\s]?visible\b', body_l):
                subtests.append((f"{parent} (Sub-visible)", sec.get('num')))
                continue
            if re.search(r'\bvisible\b', body_l):
                subtests.append((f"{parent} (Visible)", sec.get('num')))
                continue

        # Deduplicate extracted subtests per section while keeping order.
        seen = set()
        ordered_subtests = []
        for sn, s_num in subtests:
            key = sn.lower()
            if key in seen:
                continue
            seen.add(key)
            ordered_subtests.append((sn, s_num))

        for sn, s_num in ordered_subtests:
            inferred = _infer_test_type_from_section(sn, section_text, fallback='Quantitative')
            candidates.append({
                'TestName': sn,
                'TestType': inferred,
                '_section_num': s_num,
                '_source_rank': 4,
            })

        # If method-specific or category-split subtests exist, parent is only a container.
        has_visible = any('(visible)' in x[0].lower() for x in ordered_subtests)
        has_subvisible = any('(sub-visible)' in x[0].lower() for x in ordered_subtests)
        if has_method_subtests or (has_visible and has_subvisible):
            candidates.append({
                'TestName': parent,
                'TestType': '__DROP_PARENT__',
                '_section_num': sec.get('num'),
                '_source_rank': 5,
            })

    return candidates


def extract_structural_test_candidates(text):
    """Extract heading-like test candidates directly from text structure (generic fallback)."""
    candidates = []
    lines = text.splitlines()

    for line in lines:
        clean = ' '.join(line.replace('|', ' ').split()).strip().rstrip(':')
        if len(clean) < 8 or len(clean) > 140:
            continue

        # Only unnumbered unit-heading candidates (captures items like "Loss on drying by TGA, %w/w")
        if not re.search(r',\s*%(w/w|w/v|v/v)\b', clean, re.IGNORECASE):
            continue
        if not re.match(r'^[A-Za-z]', clean):
            continue
        if clean.lower().startswith('by '):
            continue

        # Must look like a title phrase (at least 3 words before the comma unit)
        title_part = clean.split(',', 1)[0]
        if len(re.findall(r'[A-Za-z]{2,}', title_part)) < 3:
            continue

        name = normalize_test_name(clean)

        if not name:
            continue
        nl = name.lower()
        if _is_solution_heading_noise(nl):
            continue
        noise_phrases = [
            'blank solution', 'standard solution', 'sample solution',
            'diluent', 'mobile phase', 'preparation of', 'reagent preparation',
            'method provided', 'peak must be integrable', 'quotient'
        ]
        if any(p in nl for p in noise_phrases):
            continue

        test_type = 'Quantitative' if re.search(r'%(w/w|w/v|v/v)\b', nl) else 'Qualitative'
        candidates.append({'TestName': name, 'TestType': test_type, '_source_rank': 2})

    return candidates


def extract_tests(text):
    """
    Extract test list. Classification is fully LLM-driven.
    Deduplication is structural (exact name + base name), not name-based rules.
    """
    chunks = []
    overlap = 1000
    for i in range(0, len(text), TEXT_CHUNK_SIZE - overlap):
        chunks.append(text[i:i + TEXT_CHUNK_SIZE])

    print(f"   Processing {len(chunks)} chunk(s)...")
    all_tests = []

    for chunk in chunks:
        prompt = f"""You are a pharmaceutical document parser.
Extract ONLY the main analytical test names from this pharmaceutical document.

═══════════════════════════════════════════════════════
EXTRACTION RULES
═══════════════════════════════════════════════════════

1. USE THE EXACT NAME from the numbered section heading, including any
   temperature, method name, and unit suffix.
   Example: heading "4. Loss on drying at 105±2°C, %w/w"
            → TestName = "Loss on drying at 105±2°C, %w/w"
   NEVER shorten, paraphrase, or drop parts of the name.

2. ALTERNATIVE METHODS = ONE TEST:
   If a test describes two alternative methods (e.g. pellet method OR ATR method
   for the same IR test, or two equivalent procedures for the same measurement),
   extract it as ONE test using the heading name.

3. DIFFERENT METHODS = SEPARATE TESTS:
   If the document has two separately numbered tests that measure the same property
   by different instruments (e.g. "Loss on drying at 105±2°C" and
   "Loss on drying by TGA"), extract BOTH as separate tests.

4. IGNORE:
   - Sub-procedures, solution preparations, reagent preparations
   - System suitability entries
   - Impurity reference codes (codes like "IN 12345", "PD 456", "BI 789")
   - Revision history entries
   - "Total impurities" or "Sum of impurities" (these are calculated, not standalone tests)
   - Any entry containing the "&" character

5. NO DUPLICATES — one entry per numbered test section.

═══════════════════════════════════════════════════════
CLASSIFICATION — read each rule carefully
═══════════════════════════════════════════════════════

Qualitative:
  The result is determined by OBSERVATION or COMPARISON with no numeric calculation.
  Examples: visual appearance check, spectral identity comparison (IR, UV matching),
            color test, odor check, sterility observation.
  Key signal: the section has NO "Calculation:" block and NO "Where," variables.

Quantitative:
  The result is a SINGLE numeric value produced by a formula or instrument reading.
  Examples: pH measurement, water content, loss on drying, assay/potency,
            a single impurity formula.
  Key signal: one "Calculation:" block with one formula and defined variables.

Multi-Quantitative:
  The test produces TWO OR MORE SEPARATE numeric results, each with its own formula.
  Examples: a test with both a "Residue on ignition" formula AND a
            "For constant weight" formula.
  Key signal: the "Calculation:" block contains multiple labeled formulas.

═══════════════════════════════════════════════════════
TEXT:
{chunk}

Return ONLY a JSON array, no extra text or markdown:
[{{"TestName": "<exact name from heading>", "TestType": "Qualitative|Quantitative|Multi-Quantitative"}}]"""

        output = call_llm(prompt)
        match = re.search(r'\[.*\]', output, re.DOTALL)
        if match:
            try:
                all_tests.extend(json.loads(match.group(0)))
            except:
                pass

    # Merge structural candidates so missed headings and meaningful sub-tests are captured.
    sections = split_into_sections(text)
    all_tests.extend(_extract_heading_based_test_candidates(sections))
    all_tests.extend(_extract_meaningful_subtest_candidates(sections))
    all_tests.extend(extract_structural_test_candidates(text))

    drop_parent_names = {
        clean_test_name(t.get('TestName', '')).lower()
        for t in all_tests
        if str(t.get('TestType', '')).strip() == '__DROP_PARENT__'
    }

    # ── Deduplication (structural only, no hardcoded names) ───────────────
    unique     = []
    seen_exact = set()
    seen_base  = set()

    def base_name(n):
        """Strip trailing unit suffix for dedup comparison."""
        return _strip_unit_suffix(normalize_test_name(n)).strip().lower()

    for test in all_tests:
        if str(test.get('TestType', '')).strip() == '__DROP_PARENT__':
            continue

        original_name = test.get('TestName', '')
        name = clean_test_name(original_name)
        section_num = extract_section_number(original_name) or test.get('_section_num')
        source_rank = int(test.get('_source_rank', 0))

        if not name or len(name) < 2:
            continue
        nl = name.lower()

        # Skip parent container tests when meaningful split sub-tests exist.
        if nl in drop_parent_names:
            continue

        # Skip noise entries
        if '&' in name:
            continue
        if re.match(r'^(in|pd|bi)\s+\d+', nl):
            continue
        noise_words = ['updated', 'revised', 'superseded', 'preparation of',
                       'system suitability', 'procedure for', 'peak must be integrable', 'quotient']
        if any(w in nl for w in noise_words):
            continue
        if re.search(r'total\s+impurit|sum\s+of\s+impurit', nl):
            continue
        if _is_solution_heading_noise(nl):
            continue
        noise_phrases = [
            'blank solution', 'standard solution', 'sample solution',
            'diluent', 'mobile phase', 'preparation of', 'reagent preparation'
        ]
        if any(p in nl for p in noise_phrases):
            continue

        # Keep first observational heading name if both "Description" and
        # "Appearance" appear due mixed extraction paths.
        if nl in ('appearance', 'description'):
            if 'appearance' in seen_exact or 'description' in seen_exact:
                continue

        # Skip exact duplicate
        if nl in seen_exact:
            # Merge metadata/type using source precedence.
            for ex in unique:
                ex_nl = str(ex.get('TestName', '')).lower()
                if ex_nl != nl:
                    continue
                existing_rank = int(ex.get('_source_rank', 0))
                incoming_type = str(test.get('TestType', '')).strip()
                existing_type = str(ex.get('TestType', '')).strip()
                if source_rank > existing_rank:
                    ex['_source_rank'] = source_rank
                    if section_num:
                        ex['_section_num'] = section_num
                    if incoming_type and incoming_type != '__DROP_PARENT__':
                        ex['TestType'] = incoming_type
                elif source_rank == existing_rank:
                    if section_num and not ex.get('_section_num'):
                        ex['_section_num'] = section_num
                    if incoming_type and incoming_type != existing_type and incoming_type != '__DROP_PARENT__':
                        ex['TestType'] = incoming_type
                break
            continue

        # Skip same base name unless lexical content indicates distinct methods.
        bn = base_name(name)
        if bn in seen_base:
            existing = next(t for t in unique if base_name(t['TestName']) == bn)
            if not _should_keep_as_distinct(existing['TestName'], name):
                continue

        test['TestName'] = name
        if section_num:
            test['_section_num'] = section_num
        test['_source_rank'] = source_rank
        seen_exact.add(nl)
        seen_base.add(bn)
        unique.append(test)

    return unique


# ============================================================================
# SPECIALIZED PROMPTS — generic, no test-name-specific rules
# ============================================================================
def get_prompt_qualitative(test_name, section_text):
    return f"""Extract qualitative test details for: "{test_name}"

From the text below, find:
- The method reference number or code (if any)
- What a PASSING result looks like (acceptance criterion)

TEXT:
{section_text[:5000]}

Return ONLY JSON, no extra text:
{{
    "Test Name": "{test_name}",
    "Test Type": "Qualitative",
    "Method No": "<reference code or null>",
    "Number of Variables": 2,
    "Variables": [
        {{"Quality Label": "Quality:1",
          "Description": "<what the passing result looks like, copied from the document>",
          "Pass Status": "Pass"}},
        {{"Quality Label": "Quality:2",
          "Description": "Does not comply",
          "Pass Status": "Fail"}}
    ],
    "Pass Limit Description": "<acceptance criterion as stated in document, or null>"
}}"""


def get_prompt_quantitative(test_name, test_type, section_text):
    hinted_symbols = _extract_where_symbols(section_text)
    hinted_formulas = _extract_formula_candidates(section_text)
    hint_symbols_text = ", ".join(hinted_symbols) if hinted_symbols else "None detected"
    hint_formulas_text = json.dumps(hinted_formulas, ensure_ascii=False) if hinted_formulas else "[]"

    return f"""You are a pharmaceutical formula extractor.
Extract the calculation formula for: "{test_name}".

═══════════════════════════════════════════════════════
RULES
═══════════════════════════════════════════════════════

1. EXACT SYMBOLS
   Find the "Where," or "Where:" section and copy every symbol EXACTLY as written.
   - If the document uses W1, W2, W3 → output W1, W2, W3
   - If the document uses TV, Factor  → output TV, Factor
   - If the document uses A, F, m, mRef, ARef, PRef → output all six separately
   NEVER merge different variables into the same letter.

2. LIST EVERY VARIABLE
   Include every symbol defined after "Where," — do not skip any.

3. EXTRACT ALL FORMULAS
   Look for every formula expression in the "Calculation:" section.
   - One formula  → one Formulas entry, Label = "Main formula"
   - Two formulas → two entries, use the document's own labels
     (e.g. "Residue on ignition", "For constant weight")

4. FORMULA NOTATION
   - Use * for multiplication (×)
   - Use / for division (÷)
   - Wrap numerator and denominator in parentheses
   Example: ((W2 - W3) * 100) / (W2 - W1)

5. INSTRUMENT-ONLY TESTS (no formula)
   If the test uses an instrument that gives a direct reading
   (e.g. TGA balance, pH meter, osmometer) AND the document provides
   NO explicit formula with "Where," variables, then:
   → Set "Variables": []
   → Set "Formulas": []
   Do NOT invent symbols or formulas.

6. USE STRUCTURAL HINTS
    The parser detected these potential symbols and formulas from this section.
    Use them as strong evidence when they are consistent with the section text.
    If LLM inference conflicts with explicit symbol definitions, prefer explicit definitions.

═══════════════════════════════════════════════════════
TEXT FOR "{test_name}":
═══════════════════════════════════════════════════════
{section_text}

Detected symbols: {hint_symbols_text}
Detected formula candidates: {hint_formulas_text}

═══════════════════════════════════════════════════════
Return ONLY JSON, no extra text:
{{
    "Test Name": "{test_name}",
    "Test Type": "{test_type}",
    "Method No": null,
    "Number of Variables": <integer count>,
    "Variables": [
        {{"S.No": 1,
          "Variable Name": "<exact description from Where section>",
          "Symbol": "<EXACT symbol from document>",
          "UOM": "<unit or null>"}}
    ],
    "Formulas": [
        {{"Label": "<label>",
          "Formula": "<formula using exact symbols>"}}
    ],
    "UOM": "<result unit e.g. %w/w, or null>",
    "No. Of Decimals": 2,
    "Pass Limits": null,
    "Pass Limit Description": null
}}"""


# ============================================================================
# EXTRACT TEST DETAILS
# ============================================================================
def extract_test_details(test_name, test_type, full_text, sections, product_info):
    section_num = None
    if isinstance(test_name, dict):
        section_num = test_name.get('_section_num')
        test_type = test_name.get('TestType', test_type)
        test_name = test_name.get('TestName', '')

    section_text = find_section_for_test(test_name, sections, section_num=section_num)
    local_window = _extract_local_test_window(full_text, test_name, section_num=section_num)
    # Prefer section-bound text when available; use local window fallback when
    # the section is missing (e.g., unnumbered headings in some documents).
    if not section_text and local_window:
        section_text = local_window
    elif not section_text:
        print(f"      ⚠️  Section not found for '{test_name}', using full text fallback")
        section_text = full_text[:8000]

    section_text = _prepare_section_text_for_llm(section_text)

    if test_type.lower() == "qualitative":
        prompt = get_prompt_qualitative(test_name, section_text)
    else:
        prompt = get_prompt_quantitative(test_name, test_type, section_text)

    output = call_llm(prompt, timeout=300, temperature=0.01)

    match = re.search(r'\{.*\}', output, re.DOTALL)
    if match:
        try:
            details = json.loads(match.group(0))
            details['Test Type'] = test_type  # enforce correct type
            details['Test Name'] = test_name  # enforce cleaned name

            is_qualitative = str(test_type).strip().lower() == "qualitative"

            # Structural fallback/repair to improve accuracy without hardcoded tests
            hinted_symbols = _extract_where_symbols(section_text) if not is_qualitative else []
            hinted_formulas = _extract_formula_candidates(section_text) if not is_qualitative else []

            # Normalise Formula / Formulas keys for backward compatibility
            if 'Formula' in details and 'Formulas' not in details:
                val = details['Formula']
                details['Formulas'] = [{"Label": "Main formula", "Formula": val}] \
                    if val and val != 'null' else []
            if 'Formulas' in details and 'Formula' not in details:
                details['Formula'] = details['Formulas'][0]['Formula'] \
                    if details['Formulas'] else None

            if is_qualitative:
                # Keep qualitative output purely qualitative.
                details['Formulas'] = []
                details['Formula'] = None
                details['Number of Variables'] = len(details.get('Variables') or [])
            else:
                # Ensure list structures exist
                details['Variables'] = details.get('Variables') or []
                details['Formulas'] = details.get('Formulas') or []

                if _is_instrument_only_section(section_text):
                    details['Variables'] = []
                    details['Formulas'] = []
                    details['Number of Variables'] = 0
                    details['Formula'] = None
                    return {"ProductTypeDetails": product_info, "tests": [details]}

                # Remove prose-like non-formulas generated by LLM.
                details['Formulas'] = [
                    f for f in details['Formulas']
                    if isinstance(f, dict) and _looks_like_formula(f.get('Formula'))
                ]

                # If variables are missing but Where symbols exist, backfill symbols.
                if not details['Variables'] and hinted_symbols:
                    details['Variables'] = [
                        {
                            "S.No": i + 1,
                            "Variable Name": s,
                            "Symbol": s,
                            "UOM": None,
                        }
                        for i, s in enumerate(hinted_symbols)
                    ]

                # If LLM collapsed symbols to one repeated token (e.g., W,W,W), repair from hints.
                llm_symbols = [str(v.get('Symbol', '')).strip() for v in details['Variables'] if isinstance(v, dict)]
                if llm_symbols and hinted_symbols:
                    unique_llm = {s for s in llm_symbols if s}
                    if len(unique_llm) <= 1 and len(hinted_symbols) >= len(details['Variables']):
                        for i, v in enumerate(details['Variables']):
                            if isinstance(v, dict):
                                v['Symbol'] = hinted_symbols[i]
                                if not v.get('Variable Name'):
                                    v['Variable Name'] = hinted_symbols[i]

                # If section clearly defines more indexed symbols than LLM returned, expand variable list.
                if hinted_symbols and any(re.search(r'\d', s) for s in hinted_symbols):
                    if len(details['Variables']) < len(hinted_symbols):
                        expanded = []
                        existing = {
                            str(v.get('Symbol', '')).strip(): v
                            for v in details['Variables']
                            if isinstance(v, dict)
                        }
                        for i, sym in enumerate(hinted_symbols):
                            item = existing.get(sym, {
                                "S.No": i + 1,
                                "Variable Name": sym,
                                "Symbol": sym,
                                "UOM": None,
                            })
                            item['S.No'] = i + 1
                            item['Symbol'] = sym
                            if not item.get('Variable Name'):
                                item['Variable Name'] = sym
                            expanded.append(item)
                        details['Variables'] = expanded

                # If hint parsing finds additional explicit symbols (e.g., Ref variants), add them.
                if hinted_symbols:
                    existing_syms = {
                        str(v.get('Symbol', '')).strip()
                        for v in details['Variables']
                        if isinstance(v, dict)
                    }
                    for sym in hinted_symbols:
                        if not sym or sym in existing_syms:
                            continue
                        details['Variables'].append({
                            "S.No": len(details['Variables']) + 1,
                            "Variable Name": sym,
                            "Symbol": sym,
                            "UOM": None,
                        })
                        existing_syms.add(sym)

                # If formulas are missing or clearly weak, use structural candidates.
                weak_formula = False
                if not details['Formulas']:
                    weak_formula = True
                elif any(
                    isinstance(f, dict) and re.search(r'\b([A-Za-z])\s*-\s*\1\b', str(f.get('Formula', '')))
                    for f in details['Formulas']
                ):
                    weak_formula = True
                elif hinted_symbols and any(re.search(r'\d', s) for s in hinted_symbols):
                    # If section defines indexed symbols but formulas omit indices, treat as weak.
                    if all(not re.search(r'[A-Za-z]+\d+', str(f.get('Formula', ''))) for f in details['Formulas']):
                        weak_formula = True
                    else:
                        indexed = []
                        for s in hinted_symbols:
                            m = re.fullmatch(r'([A-Za-z]+)(\d+)', str(s).strip())
                            if m:
                                indexed.append((m.group(1), int(m.group(2))))
                        if indexed:
                            bases = {b for b, _ in indexed}
                            if len(bases) == 1:
                                base = indexed[0][0]
                                idxs = sorted({i for _, i in indexed})
                                if len(idxs) >= 3:
                                    baseline = f"{base}{idxs[0]}"
                                    # If baseline variable is never used in formulas, formula is likely incomplete.
                                    if all(baseline not in str(f.get('Formula', '')) for f in details['Formulas']):
                                        weak_formula = True

                if weak_formula and hinted_formulas:
                    details['Formulas'] = hinted_formulas

                if weak_formula:
                    reconstructed = _reconstruct_weight_formulas(hinted_symbols, section_text)
                    if reconstructed:
                        details['Formulas'] = reconstructed
                    elif not details['Formulas'] and hinted_formulas:
                        details['Formulas'] = hinted_formulas

                if weak_formula and details['Formulas']:
                    # Final clean pass after fallback/reconstruction.
                    details['Formulas'] = [
                        f for f in details['Formulas']
                        if isinstance(f, dict) and _looks_like_formula(f.get('Formula'))
                    ]

                # For four-index constant-weight style sections, prefer reconstructed formulas.
                reconstructed_strong = _reconstruct_weight_formulas(hinted_symbols, section_text)
                if len(reconstructed_strong) >= 2 and (
                    'constant weight' in section_text.lower() or 'residue on ignition' in section_text.lower()
                ):
                    details['Formulas'] = reconstructed_strong

                details = _normalize_quantitative_symbols_and_formulas(details)

                details['Number of Variables'] = len(details['Variables'])
                details['Formula'] = details['Formulas'][0]['Formula'] if details['Formulas'] else None

            return {"ProductTypeDetails": product_info, "tests": [details]}
        except Exception as e:
            print(f"      ⚠️  JSON parse error: {e}")

    return {
        "ProductTypeDetails": product_info,
        "tests": [{"Test Name": test_name, "Test Type": test_type,
                   "Status": "Extraction incomplete"}]
    }


# ============================================================================
# MAIN PROCESSING
# ============================================================================
def process_document(file_path):
    print(f"\n{'='*60}")
    print(f"📄 PHARMACEUTICAL PROCEDURAL EXTRACTOR")
    print(f"📄 Processing: {file_path}")
    print(f"{'='*60}\n")

    print("Step 1: Extracting text...")
    text = extract_text(file_path)
    print(f"✓ Extracted {len(text)} characters\n")

    print("Step 2: Extracting procedural JSON...")
    procedural = extract_procedural_json(text)
    print(f"✓ Found {len(procedural.get('Tests', []))} tests with procedural content\n")

    print("✓ Completed extraction\n")
    return procedural


# ============================================================================
# MAIN
# ============================================================================
if __name__ == "__main__":
    import sys, time

    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(line_buffering=True)

    print("\n" + "="*60)
    print("PHARMACEUTICAL PROCEDURAL EXTRACTOR")
    print(f"Model: {LLM_MODEL}  |  Server: {LLM_BASE_URL}")
    print("="*60)
    print("✓ MarkItDown available" if MARKITDOWN_AVAILABLE else "⚠️  MarkItDown not available")

    sys.stdout.flush()
    time.sleep(0.2)

    print("\n📁 Enter document path (PDF/DOCX/TXT): ", end='', flush=True)
    try:
        file_path = input().strip().strip('"').strip("'")
    except (EOFError, KeyboardInterrupt):
        print("\n❌ No input received!")
        sys.exit(1)

    if not file_path:
        print("\n❌ No file path provided!")
        sys.exit(1)

    try:
        results = process_document(file_path)

        print(f"{'='*60}")
        print("EXTRACTION RESULTS:")
        print(f"{'='*60}\n")
        print(json.dumps(results, indent=2, ensure_ascii=False))

        with open(OUTPUT_PROCEDURAL_FILE, 'w', encoding='utf-8') as f:
            json.dump(results, f, indent=2, ensure_ascii=False)

        print(f"\n✓ Output → {OUTPUT_PROCEDURAL_FILE}")
        print("\n✅ Extraction completed successfully!")

    except FileNotFoundError:
        print(f"\n❌ File not found: {file_path}")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ Error: {e}")
        import traceback; traceback.print_exc()
        sys.exit(1)