import re
import json
import difflib
from collections import Counter
import pathlib
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.worksheet import Worksheet
from typing import Dict, List, Optional, Tuple
import openai
from dataclasses import dataclass
import logging
from io import BytesIO
from fuzzywuzzy import fuzz
import openpyxl.utils
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, MergedCell

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Category label used in parsed dictionaries -> template_mapping key
CATEGORY_KEYS = {
    'Upper': 'upper', 'Trim': 'trim', 'Lining': 'lining', 'Sock (topcover)': 'sock_topcover',
    'Sock Label': 'sock_label', 'Insole': 'insole', 'Midsole': 'midsole', 'Outsole': 'outsole',
    'Outsole Treatment': 'outsole_treatment', 'Detail Stitching': 'detail_stitching',
    'Reg Stitching': 'reg_stitching', 'Hardware': 'hardware', 'Other': 'other', 'Notes': 'notes',
}

# Vendor label -> (category, keep the vendor label in the value)
LABEL_ALIASES = {
    **{label.lower(): (label, False) for label in CATEGORY_KEYS},
    'sole': ('Outsole', False), 'note': ('Notes', False),
    'sock': ('Sock (topcover)', False), 'sock topcover': ('Sock (topcover)', False),
    'sock material': ('Sock (topcover)', False), 'topcover': ('Sock (topcover)', False),
    'upper lining': ('Lining', False), 'midsole/footbed foam': ('Midsole', False),
    'sock stamp': ('Sock Label', False), 'sock print': ('Sock Label', False),
    'stitching': ('Reg Stitching', False), 'regular stitching': ('Reg Stitching', False), 'assembly stitching': ('Reg Stitching', False),
    'small stitching': ('Reg Stitching', True), 'ball stitching': ('Detail Stitching', True),
    'ornament': ('Hardware', True), 'hardware/ornament': ('Hardware', False),
    'eyelet': ('Hardware', True), 'binding': ('Trim', True), 'laces': ('Trim', True), 'elastic': ('Trim', True),
}

# Labels describing the item above them rather than starting a new one
QUALIFIER_LABELS = {'color', 'colour', 'microfiber color', 'microfiber colour'}

# Part names that belong to whichever column they are written in -> keep the label
PART_LABELS = {'material': False, 'vamp': True, 'quarter': True, 'shaft': True}

COLOR_WORDS = set("""black white brown tan beige cream ivory natural grey navy blue red burgundy pink purple
green olive yellow orange cognac camel chestnut chocolate taupe sand gold silver brass copper bronze
nickel gunmetal rust charcoal ecru khaki turquoise teal light dark""".split())
FINISH_WORDS = {'light', 'dark', 'gold', 'silver', 'brass', 'copper', 'bronze', 'nickel', 'gunmetal'}
# Politeness and joining words a request may lose when it is reworded
REQUEST_WORDS = {'please', 'on', 'to', 'for'}
BLANK_MARKERS = {'n/a', 'na', 'none', 'nil', '-', '--'}
FILLER_WORDS = {'a', 'and', 'the', 'of', 'in', 'with', 'color', 'material'}
# Words that change what a material is; a match may not introduce them
CONTRARY_WORDS = {'faux', 'fake', 'synthetic', 'vegan', 'imitation', 'off', 'non', 'unlined',
                  'pu', 'pvc', 'bonded'}
# Words that make a match a different part, unless its code was given
COMPONENT_WORDS = {'lace', 'laces', 'tape', 'binding', 'cement', 'thread', 'label', 'elastic', 'eyelet', 'buckle'}

CODE_RE = re.compile(r'\b([A-Z]+-?\d+(?:-\d+)?)\b', re.IGNORECASE)
NOTE_RE = re.compile(r'\b(advise|measure|please|ensure|inform|confirm|provide)\b', re.IGNORECASE)
PLACEHOLDER_RE = re.compile(r'^\s*\(?\s*fill\b', re.IGNORECASE)
# "grey to match W9001" / "use on ref EVA9022" mention another item's code
CROSS_REF_RE = re.compile(r'\b(?:to match|use on|for ref)\b[^,;)]*', re.IGNORECASE)
UNITS = r'(?:mm|cm|oz|inch|in|gsm|g)\b'

BULLET_RE = re.compile(r'^\s*(?:[-*\u2022\u2013]|\d+[.)])\s+')
LABEL = r"[A-Za-z](?:[\w /()&.'#]|(?<=\w)-(?=\w)){0,40}?"
_KNOWN = '|'.join(re.escape(a).replace('/', r'\s*/\s*') for a in sorted(LABEL_ALIASES, key=len, reverse=True))
_KNOWN = rf'(?:{_KNOWN})(?:\s+materials?)?(?:\s*\([^)]*\))?'
_COMBINED = rf'{_KNOWN}(?:\s*[/+,]\s*{_KNOWN})+'  # "Lining + Sock"
# Within a line a known label starts an item after punctuation, or after a space unless the
# word before it makes it part of a phrase ("Main sole and upper:")
INLINE_LABEL_RE = re.compile(
    r'(?:[,;|/]|\.(?=\s)|\s[-\u2013]|'
    + ''.join(rf'(?<!\b{w})' for w in ('and', 'main', 'with', 'for', 'of', 'to', 'on', 'the', 'match', 'matching'))
    + rf'(?<!&)(?P<space>\s))\s*(?P<label>{_KNOWN}(?:\s*[/+]\s*{_KNOWN})*)\s*:', re.IGNORECASE)
FIRST_LABEL_RE = re.compile(rf'\s*(?P<label>(?i:{_COMBINED})|{LABEL})\s*:')
THREAD_RE = re.compile(r'\bm?\d+\b', re.IGNORECASE)  # thread numbers: "360", "M63"


def cell_text(value) -> str:
    """Text of a spreadsheet value; blank cells become '' and whole numbers lose no digits or gain '.0'."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if hasattr(value, 'strftime') and hasattr(value, 'hour') and hasattr(value, 'year'):
        return value.strftime('%Y-%m-%d' if (value.hour, value.minute, value.second) == (0, 0, 0)
                              else '%Y-%m-%d %H:%M:%S')
    # Worksheets carry control characters as _x000D_ escapes
    text = re.sub(r'_x00([01][0-9A-Fa-f])_', lambda m: chr(int(m.group(1), 16)), str(value))
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    return re.sub(rf' *(?:{ILLEGAL_CHARACTERS_RE.pattern}) *', ' ', text).strip()


def normalize_label(label) -> str:
    text = re.sub(r'\s+', ' ', cell_text(label).replace('_', ' ')).strip(' :').lower()
    text = re.sub(r'\s*/\s*', '/', text)
    return text if text in LABEL_ALIASES else text.replace('(', '').replace(')', '')


def resolve_label(label) -> Optional[Tuple[str, bool]]:
    """Map a vendor label to (category, keep the label in the value), or None if it names no single category."""
    name = normalize_label(label)
    if name in LABEL_ALIASES:
        return LABEL_ALIASES[name]
    short = re.sub(r'\s+materials?$', '', name)
    for candidate in (short, re.sub(r's$', '', short)):
        if candidate in LABEL_ALIASES:
            return LABEL_ALIASES[candidate]
    if 'stitch' in name:
        return None
    parts = [p.strip() for p in re.split(r'[/+,]', name)]
    if len(parts) > 1:  # "Lining/sock": file under the first part, keep the full label
        found = next(filter(None, map(resolve_label, parts)), None)
        return (found[0], True) if found else None
    words = re.findall(r'\b(outsole treatment|sock label|midsole|insole|outsole|sole|lining|upper|trim|hardware|sock)\b', name)
    found = {LABEL_ALIASES[w][0] for w in words}
    return (found.pop(), True) if len(found) == 1 else None


def add_text(existing: str, value: str) -> str:
    """Append value unless the text already lists it"""
    if value.lower() in existing.lower().split('; '):
        return existing
    return join_text(existing, value)


def join_text(*parts: str) -> str:
    return '; '.join(p for p in parts if p)


def material_words(text: str) -> List[str]:
    """Lower-case tokens in order, keeping decimals whole and units attached ('5 mm' == '5mm' == '5.0mm')."""
    text = text.lower().replace('colour', 'color').replace('gray', 'grey')
    text = re.sub(r'\bw/', 'with ', text)
    text = re.sub(r'(\d)\s*(?:["\u201d]|(?:inches|inch|in)\b)', r'\1inch ', text)
    text = re.sub(r'(?<![\d.])\.(?=\d)', '0.', text)
    text = re.sub(r'\d+\.\d+', lambda m: m.group().rstrip('0').rstrip('.'), text)
    text = re.sub(rf'(\d)\s*({UNITS}|%)', r'\1\2', text)
    # "1.2-1.4mm" gives its unit to both ends
    text = re.sub(rf'(?<![\w.])(\d+(?:\.\d+)?)\s*-\s*(?=\d+(?:\.\d+)?({UNITS}))', r'\1\2 ', text)
    return re.findall(r"\d+(?:\.\d+)?[a-z%]*|[a-z0-9']+", text)


def material_tokens(text: str) -> set:
    return set(material_words(text))


def joined_compounds(text: str) -> set:
    """"anti-slip" as "antislip", for comparing the two spellings"""
    return {a + b for a, b in re.findall(r'\b([a-z]+)-([a-z]+)\b', text.lower())}


def loses_detail(raw: str, candidate: str) -> bool:
    """True if a code, number, unit or color in raw is absent from candidate."""
    missing = material_tokens(raw) - material_tokens(CROSS_REF_RE.sub(' ', candidate))
    return any(t in COLOR_WORDS or re.search(r'\d', t) for t in missing)


def same_word(a: str, b: str) -> bool:
    """True for spelling variants of a word: one letter missing or letters swapped (fiber/fibre).
    
    Codes and sizes have no spelling variants."""
    if a[0] != b[0] or re.search(r'\d', a + b):
        return False
    short, long = sorted((a, b), key=len)
    if len(long) - len(short) == 1:
        return any(long[:i] + long[i + 1:] == short for i in range(len(long)))
    return len(a) >= 5 and sorted(a) == sorted(b)


def loses_words(raw: str, candidate: str) -> bool:
    """True if a word in raw has no counterpart (allowing typos) in candidate."""
    have = material_tokens(candidate)
    return any(not any(same_word(t, c) for c in have) for t in material_tokens(raw) - have - FILLER_WORDS)


def contradicts(context: str, candidate: str) -> bool:
    """True if candidate has a color or measurement where context, the rest of the cell, states another."""
    stated, offered = material_tokens(context), material_tokens(CROSS_REF_RE.sub(' ', candidate))
    colors = stated & COLOR_WORDS
    sizes = {t for t in stated if re.fullmatch(rf'[\d.]+{UNITS}', t)}
    return bool(colors and offered & COLOR_WORDS - colors) or bool(
        sizes and {t for t in offered if re.fullmatch(rf'[\d.]+{UNITS}', t)} - sizes)


def adds_conflict(raw: str, candidate: str, by_code: bool = False) -> bool:
    """True if candidate states a color or material change that raw does not.
    
    A matching code may supply the color when raw gives none."""
    raw_tokens = material_tokens(raw)
    added = material_tokens(CROSS_REF_RE.sub(' ', candidate)) - raw_tokens
    return bool(added & CONTRARY_WORDS) or bool(added & COMPONENT_WORDS and not by_code) or (
        bool(added & COLOR_WORDS) and not (by_code and not raw_tokens & COLOR_WORDS))


def is_thread(text: str) -> bool:
    """True for thread numbers with or without a color, such as "M63 - 360" or "black 360"."""
    words = re.findall(r'[a-z]+', THREAD_RE.sub(' ', text.lower()))
    return bool(THREAD_RE.search(text)) and all(w in COLOR_WORDS for w in words)


def names_material(text: str) -> bool:
    """False for values such as "Tan" or "5mm", which cannot identify a BOM material."""
    return any(re.match(r"[a-z]", t) for t in material_tokens(text) - COLOR_WORDS - FILLER_WORDS)


@dataclass
class MaterialMatch:
    original: str
    standardized: str
    confidence: float
    method: str  # 'exact', 'fuzzy', 'ai', 'no_match'
    reasoning: Optional[str] = None

@dataclass
class ProcessingResult:
    success: bool
    samples_processed: int
    total_samples: int
    matches_by_method: Dict[str, int]
    errors: List[str]
    output_file: Optional[bytes] = None

class AISpecProcessor:
    def __init__(self, api_key: str):
        """Initialize the AI-enhanced spec processor"""
        self.client = openai.OpenAI(api_key=api_key)
        self.ai_cache = {}  # Cache AI results to avoid repeated API calls
        self.materials = []
        self.exact_lookup = {}
        self.material_codes = {}  # Maps lower-case codes to the materials that carry them
        
        # Template field mappings based on analysis
        self.default_template_mapping = {
            'season_gender': ('B', 1),
            'sample_name': ('G', 3),
            'color_name': ('L', 3),
            'factory_ref': ('B', 5),
            'sample_number': ('B', 26),
            'upper': ('H', 6),
            'trim': ('H', 8),
            'lining': ('H', 9),
            'sock_topcover': ('H', 10),
            'sock_label': ('H', 11),
            'insole': ('H', 12),
            'midsole': ('H', 13),
            'outsole': ('H', 14),
            'outsole_treatment': ('H', 15),
            'detail_stitching': ('H', 16),
            'reg_stitching': ('H', 17),
            'hardware': ('H', 18),
            'other': ('H', 19),
            'notes': ('B', 27)  # default, may be overwritten by _refresh_template_mapping
        }
        self.template_mapping = dict(self.default_template_mapping)
        
    def load_bom(self, bom_file: BytesIO) -> bool:
        """Load and process the BOM file with proper material extraction"""
        try:
            logger.info("Loading BOM file...")
            sheets = pd.read_excel(bom_file, sheet_name=None, header=None, dtype=object, keep_default_na=False)
            
            materials = {}  # normalized text -> material, in workbook order
            for name, raw_bom in sheets.items():
                logger.info(f"BOM sheet '{name}' shape: {raw_bom.shape}")
                rows = raw_bom.values.tolist()
                # A CATEGORY / SPEC REF header row is optional; category names are not materials
                header = [cell_text(v).lower() for v in rows[0]] if rows else []
                has_header = 'spec ref' in header
                skip_cols = {i for i, h in enumerate(header) if has_header and h == 'category'}
                for row in rows[1:] if has_header else rows:
                    for i, value in enumerate(row):
                        if i in skip_cols or not isinstance(value, str):
                            continue
                        material = cell_text(value)
                        # "Part: Material" entries name the part, not the material
                        part, sep, rest = material.partition(':')
                        if sep and rest.strip() and normalize_label(part) in LABEL_ALIASES:
                            material = rest.strip()
                        if len(material) > 2:
                            materials.setdefault(' '.join(material.lower().split()), material)
            
            # Codes (patterns like W1063, MBA2, VP-052) can cover several materials
            material_codes = {}
            for material in materials.values():
                for code in dict.fromkeys(c.lower() for c in CODE_RE.findall(CROSS_REF_RE.sub(' ', material))):
                    material_codes.setdefault(code, []).append(material)
            
            self.materials = list(materials.values())
            self.exact_lookup = materials
            self.material_codes = material_codes
            self.ai_cache = {}  # Cached matches refer to the previous BOM
            
            logger.info(f"Loaded {len(self.materials)} materials from BOM")
            logger.info(f"Extracted {len(self.material_codes)} material codes")
            logger.info(f"Sample materials: {self.materials[:5]}")
            logger.info(f"Sample codes: {list(self.material_codes.keys())[:10]}")
            
            return True
            
        except Exception as e:
            logger.error(f"Error loading BOM: {e}")
            return False
    
    @staticmethod
    def _combined_text(upper_text: str, sole_text: str, lining_text: str) -> str:
        """Vendor text for a prompt; the lining line appears only when the log has a lining value"""
        lining = f"Lining materials: {lining_text}\n" if lining_text else ""
        return f"Upper materials: {upper_text}\n{lining}Sole materials: {sole_text}"
    
    def parse_vendor_materials(self, upper_text: str, sole_text: str, model: str = "gpt-4.1-mini",
                               lining_text: str = "") -> Dict[str, str]:
        """AI-enhanced parsing of vendor material descriptions with intelligent categorization"""
        if not isinstance(upper_text, str):
            upper_text = ""
        if not isinstance(sole_text, str):
            sole_text = ""
            
        logger.info(f"Parsing materials - Upper: '{upper_text}', Sole: '{sole_text}'")
            
        try:
            # Combine all material text for AI analysis
            combined_text = self._combined_text(upper_text, sole_text, lining_text)
            
            # Build category section dynamically from template keys
            cat_lines = []
            key_to_label = {
                'upper': 'Upper: Main upper materials',
                'trim': 'Trim: Decorative elements, laces, bindings',
                'lining': 'Lining: Interior lining',
                'sock_topcover': 'Sock (topcover): Footbed / sock liner',
                'sock_label': 'Sock Label: Sock labels or prints',
                'insole': 'Insole: Insole materials',
                'midsole': 'Midsole: Midsole materials',
                'outsole': 'Outsole: Outsole / bottom',
                'outsole_treatment': 'Outsole Treatment: Special outsole treatments',
                'detail_stitching': 'Detail Stitching: Decorative stitching',
                'reg_stitching': 'Reg Stitching: Regular stitching',
                'hardware': 'Hardware: Buckles, eyelets, metal components',
                'other': 'Other: Anything that does not fit above'
            }
            for k in self.template_mapping.keys():
                if k in key_to_label:
                    cat_lines.append(f"- {key_to_label[k]}")
            categories_block = "\n".join(cat_lines)

            prompt = f"""You are a footwear material categorization expert. Parse these vendor material descriptions and categorize them into the correct spec sheet fields.

VENDOR MATERIALS:\n{combined_text}

SPEC SHEET CATEGORIES:\n{categories_block}

VENDOR TERMINOLOGY VARIATIONS:
- "Ball stitching", "Small stitching" → Detail Stitching or Reg Stitching
- "Pile", "Faux fur" → Upper or Lining
- "TPR", "EVA", "Rubber" → Outsole
- "Microfiber", "Berber" → Lining
- Material codes like "VP-052", "W211" → Extract the material name

CRITICAL REQUIREMENTS:
1. NOTHING can be omitted - every piece of information must be categorized
2. Preserve ALL original details and descriptions exactly as written
3. If unsure about a category, put it in "Other" with the original label
4. Keep material codes, numbers, colors, and descriptions intact
5. Handle multi-part numbers like "M63 - 360" or "90 360-81343" as single units

RULES:
1. Parse colon-delimited entries (e.g., "Upper: Brown Suede")
2. Handle vendor-specific terminology intelligently
3. If unsure about category, put in "Other" with format "Label: Material"
4. Preserve complete descriptions: "HB2085 tan recycled faux fur" stays complete
5. Keep color information: "Color: Brown matching upper" stays complete
6. Maintain material codes: "VP-052, Natural, textile covered" stays complete
7. Never leave materials uncategorized

Return ONLY valid JSON with ALL information categorized:
{{
    "Upper": "complete material description or empty string",
    "Trim": "complete material description or empty string",
    "Lining": "complete material description or empty string",
    "Sock (topcover)": "complete material description or empty string",
    "Sock Label": "complete material description or empty string",
    "Insole": "complete material description or empty string",
    "Midsole": "complete material description or empty string",
    "Outsole": "complete material description or empty string",
    "Outsole Treatment": "complete material description or empty string",
    "Detail Stitching": "complete material description or empty string",
    "Reg Stitching": "complete material description or empty string",
    "Hardware": "complete material description or empty string",
    "Other": "Label: Complete description (for any unclear items)"
}}"""

            response = self.client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=800
            )
            
            result_text = response.choices[0].message.content.strip()
            if result_text.startswith('```json'):
                result_text = result_text.replace('```json', '').replace('```', '').strip()
            
            parsed_materials = json.loads(result_text)
            logger.info(f"AI parsed materials: {parsed_materials}")
            
            # Clean up empty values
            cleaned_materials = {k: v for k, v in parsed_materials.items() if v and v.strip()}
            logger.info(f"Cleaned materials: {cleaned_materials}")
            return cleaned_materials
            
        except Exception as e:
            logger.warning(f"AI parsing error: {e}")
            # Fallback to regex parsing
            fallback_result = self._regex_parse_materials(upper_text, sole_text, lining_text)
            logger.info(f"Fallback parsing result: {fallback_result}")
            return fallback_result
    
    def _regex_parse_materials(self, upper_text: str, sole_text: str, lining_text: str = "") -> Dict[str, str]:
        """Fallback regex parsing for vendor materials"""
        materials = {}
        
        logger.info(f"Using fallback regex parsing for Upper: '{upper_text}', Sole: '{sole_text}'")
        
        def add(category: str, value: str):
            materials[category] = add_text(materials.get(category, ''), value)
        
        for text, default, source in ((upper_text, 'Upper', 'Upper'), (lining_text, 'Lining', None),
                                      (sole_text, 'Outsole', 'Sole')):
            items = self._split_labels(text)
            
            # Text before any label: the first comma-separated part is the material, the rest go to Other
            lead_count = next((i for i, (label, _) in enumerate(items) if label), len(items))
            lead = '\n'.join(value for _, value in items[:lead_count])
            parts = [p.strip() for p in (re.split(r',(?!\d)', lead) if source else [lead]) if p.strip()]
            for i, part in enumerate(parts):
                add(default if i == 0 else 'Other', part if i == 0 else f"{source} material: {part}")
            
            # Unknown labels go to Other, unless the whole cell only uses unknown labels
            unknown = 'Other' if any(label and resolve_label(label) for label, _ in items) else default
            current = default
            group_open = False  # a known label with no value heads the labels below it
            pending = None  # label waiting for a value on the next line
            for label, value in items[lead_count:]:
                name = normalize_label(label) if label else None
                known = resolve_label(label) if label and name not in QUALIFIER_LABELS else None
                if label is None:
                    # Unlabelled lines continue the item above, except requests to the factory
                    if pending:
                        add(current, f"{pending}: {value}")
                    else:
                        add('Notes' if NOTE_RE.match(value) and not group_open else current, value)
                    pending = None
                    continue
                pending = None
                if known and known[0] == 'Upper' and default == 'Lining':
                    known = ('Lining', True)  # the upper part of the lining
                if group_open and 'Stitching' in current and is_thread(value):
                    keep_label = True  # thread numbers listed per component
                elif known:
                    current, keep_label = known
                    group_open = not value
                elif name in QUALIFIER_LABELS or group_open:
                    keep_label = True
                elif name in PART_LABELS:
                    current, keep_label = default, PART_LABELS[name]
                else:
                    current, keep_label = 'Other' if 'stitch' in name else unknown, True
                if value:
                    add(current, f"{label}: {value}" if keep_label else value)
                elif keep_label:
                    pending = label
        
        return materials
    
    @staticmethod
    def _split_labels(text: str) -> List[Tuple[Optional[str], str]]:
        """Split text into (label, value) pairs; label is None for unlabelled lines.
        
        Any "Label:" starts an item at the beginning of a line. Within a line only known
        category labels do, so "Microfiber, Color: Brown" stays together."""
        items = []
        for line in re.split(r'[\r\n]+', text):
            line = BULLET_RE.sub('', re.sub(r'\s+', ' ', line))
            starts = []  # (start of item, label, start of value)
            first = FIRST_LABEL_RE.match(line)
            if first:
                starts.append((0, first.group('label'), first.end()))
            for m in INLINE_LABEL_RE.finditer(line):
                if first and m.end() == first.end():
                    # "Brown Suede / Lining:" is a material then a label; "Sock / Lining:" is one label
                    if m.group('space') or resolve_label(line[:m.start()]):
                        continue
                    starts.clear()
                starts.append((m.start(), m.group('label'), m.end()))
            lead = (line[:starts[0][0]] if starts else line).strip(' ,;|/')
            if lead:
                items.append((None, lead))
            for i, (_, label, begin) in enumerate(starts):
                end = starts[i + 1][0] if i + 1 < len(starts) else len(line)
                items.append((label.strip(), line[begin:end].strip(' ,;|/')))
        return items
    
    def standardize_material(self, raw_material: str, model: str = "gpt-4.1-mini", context: str = "") -> MaterialMatch:
        """Enhanced material standardization with BOM cross-reference and 90% confidence threshold.
        
        context is the rest of the vendor's text for this material; a match may not contradict it."""
        if not isinstance(raw_material, str) or not raw_material.strip():
            return MaterialMatch(raw_material, raw_material, 0.0, 'no_match')
        
        clean_material = raw_material.strip()
        logger.info(f"Enhanced BOM matching for: '{clean_material}'")
        
        # 1. Try exact string match
        exact = self.exact_lookup.get(' '.join(clean_material.lower().split()))
        if exact:
            logger.info(f"Found exact string match: {exact}")
            return MaterialMatch(
                original=raw_material,
                standardized=exact,
                confidence=1.0,
                method='exact',
                reasoning="Exact string match"
            )
        
        # 2. Try material codes. The entry must agree on every code, number and color.
        codes = dict.fromkeys(c.lower() for c in CODE_RE.findall(clean_material))
        coded = dict.fromkeys(m for c in codes for m in self.material_codes.get(c, []))
        code_match, _ = self._best_candidate(clean_material, [
            m for m in coded if not loses_detail(clean_material, m) and not loses_words(clean_material, m)
            and not adds_conflict(clean_material, m, by_code=True) and not contradicts(context, m)])
        if code_match:
            logger.info(f"Found code match: {code_match}")
            return MaterialMatch(
                original=raw_material,
                standardized=code_match,
                confidence=1.0,
                method='exact',
                reasoning="Exact code match"
            )
        
        if not names_material(clean_material):
            return MaterialMatch(
                original=raw_material,
                standardized=raw_material,
                confidence=0.0,
                method='no_match',
                reasoning="Only a color or number, no material to match"
            )
        
        # 3. Try high-confidence fuzzy matching (90%+)
        best_match, best_ratio = self._best_candidate(
            clean_material,
            [m for m in self.materials if not loses_detail(clean_material, m) and not loses_words(clean_material, m)
             and not adds_conflict(clean_material, m) and not contradicts(context, m)])
        if best_match and best_ratio >= 0.90:
            logger.info(f"Found high-confidence fuzzy match ({best_ratio:.2f}): {best_match}")
            return MaterialMatch(
                original=raw_material,
                standardized=best_match,
                confidence=best_ratio,
                method='fuzzy',
                reasoning=f"High-confidence fuzzy match ({best_ratio:.2f})"
            )
        
        # 4. Try AI-enhanced matching for partial descriptions
        ai_result = self._ai_material_match(clean_material, model=model)
        if ai_result and ai_result.confidence >= 0.90 and not contradicts(context, ai_result.standardized):
            logger.info(f"Found AI match: {ai_result.standardized}")
            return ai_result
        
        # 5. Conservative approach - return original if not confident
        logger.info(f"No confident match found, returning original: {clean_material}")
        return MaterialMatch(
            original=raw_material,
            standardized=raw_material,
            confidence=0.0,
            method='no_match',
            reasoning="No confident match found in BOM"
        )
    
    @staticmethod
    def _best_candidate(material: str, candidates: List[str]) -> Tuple[Optional[str], float]:
        """Best-scoring candidate, or (None, 0.0) when different materials tie and picking one would be a guess."""
        def score(candidate):
            return (fuzz.token_set_ratio(material.lower(), candidate.lower()),
                    material_tokens(material) == material_tokens(candidate))
        
        ranked = sorted(((score(c), c) for c in candidates), key=lambda x: x[0], reverse=True)
        tied = {frozenset(material_tokens(c)) for points, c in ranked if points == ranked[0][0]}
        if len(tied) != 1:
            return None, 0.0
        return ranked[0][1], ranked[0][0][0] / 100.0
    
    def _ai_material_match(self, material: str, model: str = "gpt-4.1-mini") -> Optional[MaterialMatch]:
        """Use AI to find the best BOM material match for partial descriptions"""
        if material in self.ai_cache:
            return self.ai_cache[material]
        
        try:
            # Create prompt with BOM materials
            # The 50 closest entries (sort is stable, so ties keep BOM order)
            bom_sample = sorted(self.materials, reverse=True,
                                key=lambda m: fuzz.token_set_ratio(material.lower(), m.lower()))[:50]
            bom_list = "\n".join([f"- {mat}" for mat in bom_sample])
            
            prompt = f"""You are a footwear material matching expert. Find the best match for this vendor material description from the BOM.

VENDOR MATERIAL: "{material}"

BOM MATERIALS (closest 50):
{bom_list}

MATCHING RULES:
1. Look for exact code matches (e.g., "MBA2" should match "MBA2 color tan")
2. Look for partial matches (e.g., "Brown Suede" → "W1063 Minnetonka Brown Cow Suede")
3. Consider synonyms (e.g., "Pile" → "Faux Fur", "TPR" → "Rubber")
4. Match colors and material types
5. Preserve complete BOM descriptions including codes and full names
6. Only return matches with 90%+ confidence
7. If not 90%+ confident, return null

Return ONLY valid JSON:
{{
    "best_match": "exact BOM material name or null if confidence < 90%",
    "confidence": 0.0-1.0,
    "reasoning": "brief explanation of the match or why no match"
}}"""

            response = self.client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=300
            )
            
            result_text = response.choices[0].message.content.strip()
            if result_text.startswith('```json'):
                result_text = result_text.replace('```json', '').replace('```', '').strip()
            
            result = json.loads(result_text)
            
            if result.get('best_match') and result.get('confidence', 0) >= 0.90:
                # Accept only real BOM entries that share a token and keep codes, sizes and colors
                best = self.exact_lookup.get(' '.join(str(result['best_match']).lower().split()))
                if best and material_tokens(material) & material_tokens(best) \
                        and not loses_detail(material, best) and not adds_conflict(material, best):
                    match = MaterialMatch(
                        original=material,
                        standardized=best,
                        confidence=result['confidence'],
                        method='ai',
                        reasoning=result.get('reasoning')
                    )
                    self.ai_cache[material] = match
                    return match
                else:
                    logger.info(f"AI suggested match '{result['best_match']}' rejected for '{material}'")
            
        except Exception as e:
            logger.warning(f"AI BOM matching error for '{material}': {e}")
        
        return None
    
    def infer_color_name(self, materials_dict: Dict[str, str], model: str = "gpt-4.1-mini") -> str:
        """AI-powered color inference from material descriptions"""
        try:
            # Combine all materials for color analysis
            all_materials = " ".join([f"{k}: {v}" for k, v in materials_dict.items() if v])
            
            prompt = f"""Extract the primary color name from these footwear materials:

MATERIALS: {all_materials}

RULES:
- Return the main/primary color (e.g., "Brown", "Black", "Natural", "Cognac")
- Look in Upper materials first, then other materials
- For multi-color items, pick the dominant color
- Use standard color names (not codes)
- If no clear color, return "Natural"

Return ONLY the color name (one or two words max):"""

            response = self.client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=50
            )
            
            color = response.choices[0].message.content.strip().strip('"')
            return color if color else "Natural"
            
        except Exception as e:
            logger.warning(f"Color inference error: {e}")
            # Read the first color word of the Upper, expanding a bare code through the BOM. Another
            # component's color would be misleading, so it is used only when there is no Upper.
            upper = materials_dict.get('Upper', '')
            for text in [upper, self.standardize_material(upper).standardized] if upper else materials_dict.values():
                for word in re.findall(r'[a-z]+', text.lower().replace('gray', 'grey')):
                    if word in COLOR_WORDS - FINISH_WORDS:
                        return word.capitalize()
            return "Natural"
    
    def validate_materials(self, upper_text: str, sole_text: str, parsed_dict: Dict[str, str], model: str = "gpt-4.1-mini",
                           lining_text: str = "") -> Dict[str, str]:
        """Run an additional AI validation pass to ensure nothing is omitted and everything is categorized correctly.

        The validator compares the original vendor text with the initially-parsed dictionary and returns a corrected
        dictionary that:
        1. Preserves every piece of information found in the vendor text.
        2. Moves any uncategorized items into the appropriate category or into "Other".
        3. Never removes or alters existing information unless it is clearly duplicated.
        """
        try:
            combined_text = self._combined_text(upper_text, sole_text, lining_text)
            draft_json = json.dumps(parsed_dict, ensure_ascii=False)

            prompt = f"""You are validating a footwear materials parsing task. Below is the ORIGINAL vendor text followed by an INITIAL JSON categorization.  
If ANY detail from the vendor text is missing from the JSON or is in the wrong category, produce a corrected JSON with ALL details captured.  
If you are unsure where something belongs, put it in \"Other\" as \"Label: material description\".  
NEVER delete or shorten descriptions.  
Return ONLY valid JSON with the exact same keys that were provided.

ORIGINAL VENDOR TEXT:
{combined_text}

INITIAL JSON:
{draft_json}
"""
            response = self.client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=800
            )
            result_text = response.choices[0].message.content.strip()
            if result_text.startswith('```json'):
                result_text = result_text.replace('```json', '').replace('```', '').strip()
            corrected = json.loads(result_text)
            # Fallback to initial dict if something went wrong
            if isinstance(corrected, dict):
                corrected = self._canonical_materials(corrected)
                # Restore text the validator dropped or shortened
                draft = self._canonical_materials(parsed_dict)
                
                def tokens(value):
                    return material_tokens(re.sub(rf'^{LABEL}:', '', value))
                
                # Count categories per word, so "Tan" kept in Upper does not hide "Tan" lost from Lining
                before = Counter(t for v in draft.values() for t in tokens(v))
                after = Counter(t for v in corrected.values() for t in tokens(v))
                category_words = {t for k in corrected for t in material_tokens(k)}
                for k, v in draft.items():
                    now = corrected.get(k, '')
                    moved = any(tokens(v) <= material_tokens(new)
                                and not tokens(v) <= material_tokens(draft.get(other, ''))
                                for other, new in corrected.items() if other != k)
                    if not moved and any(after[t] < before[t] for t in tokens(v) - material_tokens(now) - category_words):
                        corrected[k] = v if material_tokens(now) <= material_tokens(v) else join_text(now, v)
                return corrected
        except Exception as e:
            logger.warning(f"Validation AI error: {e}")
        return parsed_dict
    
    @staticmethod
    def _canonical_materials(parsed: Dict) -> Dict[str, str]:
        """Use one spelling per category, text values only, and merge repeats instead of overwriting."""
        result = {}
        for key, value in parsed.items():
            if isinstance(value, dict):
                value = [f"{k}: {v}" for k, v in value.items() if cell_text(v)]
            text = join_text(*map(cell_text, value)) if isinstance(value, (list, tuple)) else cell_text(value)
            if not text:
                continue
            label, keep_label = resolve_label(key) or (str(key), False)
            result[label] = add_text(result.get(label, ''), f"{key}: {text}" if keep_label else text)
        return result
    
    def _post_process_materials(self, parsed: Dict[str, str]) -> Dict[str, str]:
        """Heuristic fixes after AI + validation parsing to catch stitching/notes issues.
        
        Text is moved between categories, never discarded."""
        adjusted = {}
        moved = []
        for key, val in self._canonical_materials(parsed).items():
            kept = []
            about = '' if key == 'Other' else f'{key}: '  # say which component a request is about
            for segment in map(str.strip, re.split(r'[;\n]', val)) if key != 'Notes' else [val]:
                low = segment.lower()
                note = NOTE_RE.search(segment) if key != 'Notes' else None
                if note:
                    # Keep the material ahead of a request: "Suede, please match swatch"
                    split = segment.rfind(',', 0, note.start())
                    if split > 0 and key != 'Other':
                        kept.append(segment[:split].strip())
                        moved.append(('Notes', about + segment[split + 1:].strip()))
                        continue
                    if key == 'Other' or note.start() == 0:
                        moved.append(('Notes', about + segment))
                        continue
                if key == 'Other' and 'stitch' in low:
                    detail = 'detail' in low or 'cross' in low or 'ball' in low
                    moved.append(('Detail Stitching' if detail else 'Reg Stitching', segment))
                    continue
                kept.append(segment)
            if join_text(*kept):
                adjusted[key] = join_text(*kept)
        for key, segment in moved:
            adjusted[key] = join_text(adjusted.get(key, ''), segment)
        # Other must not repeat a categorized value. Equal values in two real categories are
        # legitimate (e.g. the same lining and sock material).
        if adjusted.get('Other') in [v for k, v in adjusted.items() if k != 'Other']:
            del adjusted['Other']
        return adjusted
    
    def _restore_missing(self, parsed: Dict[str, str], upper_text: str, sole_text: str,
                         lining_text: str = "") -> Tuple[Dict[str, str], List[str]]:
        """Compare the vendor text with the parsed values, without a model, and put back what is absent.
        
        Returns the completed dictionary and the restored pieces. A piece returns to its own category
        if that is blank, otherwise to Other with its label."""
        result = dict(parsed)
        pieces = []  # (category or None, label, text)
        for text, default in ((upper_text, 'Upper'), (lining_text, 'Lining'), (sole_text, 'Outsole')):
            category, label = default, default
            for name, value in self._split_labels(text):
                if name:
                    known = resolve_label(name)
                    label = name
                    category = known[0] if known and not known[1] else None
                    if category == 'Upper' and default == 'Lining':
                        category = None  # the upper part of the lining
                pieces += [(category, label, p.strip()) for p in re.split(r'[;,](?!\d)', value)
                           if p.strip() and p.strip().lower() not in BLANK_MARKERS]
        
        pieces = list(dict.fromkeys(pieces))  # a repeated line needs to survive only once
        
        before = Counter(t for _, _, piece in pieces for t in material_words(piece))
        after = Counter(t for v in parsed.values() for t in material_words(v))
        parts = [material_tokens(part) for v in parsed.values() for part in v.split('; ')]
        present = set(after).union(*(material_tokens(k) | joined_compounds(v) for k, v in parsed.items()))
        restored = []
        for category, label, piece in pieces:
            tokens = material_tokens(piece) - FILLER_WORDS - REQUEST_WORDS
            compounds = {w for a, b in re.findall(r'\b([a-z]+)-([a-z]+)\b', piece.lower())
                         if a + b in present for w in (a, b)}
            absent = any(not any(same_word(t, p) for p in present) for t in tokens - present - compounds)
            # Words kept for one component can hide the loss of another that shares them
            fewer = {t for t in tokens if after[t] < before[t]}
            if category and category not in parsed:
                hidden = bool(fewer)
            else:
                intact = tokens <= material_tokens(parsed[category]) if category else any(tokens <= p for p in parts)
                hidden = not intact and any(t in COLOR_WORDS or re.search(r'\d', t) for t in fewer)
            if not (absent or hidden):
                continue
            restored.append(f"{label}: {piece}")
            if category and category not in parsed:
                result[category] = add_text(result.get(category, ''), piece)
            else:
                result['Other'] = add_text(result.get('Other', ''), f"{label}: {piece}")
        return result, restored
    
    def _qa_review(self, original_text: str, parsed_dict: Dict[str, str], model: str = "gpt-4.1-mini") -> Dict[str, str]:
        """Ask LLM to list any substrings missing from parsed_dict; append them to Other."""
        try:
            prompt = f"""Compare the ORIGINAL vendor text with the JSON below.  Return JSON with two arrays: missing (any phrase that does not appear in the JSON values) and ok if nothing is missing.

ORIGINAL:\n{original_text}
JSON:\n{json.dumps(parsed_dict, ensure_ascii=False)}"""
            resp = self.client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.0,
                max_tokens=200,
                response_format={"type": "json_object"}
            )
            data = json.loads(resp.choices[0].message.content)
            missing = data.get('missing', []) if isinstance(data, dict) else []
            if missing:
                other_val = parsed_dict.get('Other', '')
                for m in missing if isinstance(missing, list) else [missing]:
                    other_val = join_text(other_val, cell_text(m))
                parsed_dict['Other'] = other_val
            return parsed_dict
        except Exception as e:
            logger.warning(f"QA review failed: {e}")
            return parsed_dict
    
    def process_spec_sheets(self, dev_log_file: BytesIO, template_file: BytesIO, model: str = "gpt-4.1-mini") -> ProcessingResult:
        """Main processing function with comprehensive fixes based on user feedback"""
        try:
            logger.info("Starting enhanced spec sheet processing...")
            
            errors = []
            columns, rows = self._load_sample_log(dev_log_file, errors)
            logger.info(f"Loaded {len(rows)} samples from development log")
            if not rows:
                return ProcessingResult(success=False, samples_processed=0, total_samples=0, matches_by_method={},
                                        errors=errors + ["No samples found in the development log"])
            
            # Load template
            wb_master = load_workbook(template_file)
            base_sheet = wb_master.active
            
            self._refresh_template_mapping(base_sheet)
            
            stats = {
                'exact_matches': 0, 'fuzzy_matches': 0, 'ai_matches': 0, 'no_matches': 0
            }
            processed_count = 0
            
            # Fallback column tests, used after the exact names
            other_info = re.compile(r'\b(date|qty|quantity|colou?r|supplier|price|cost)\b')
            
            def is_factory_ref(c):
                return 'factory' in c and 'ref' in c and not other_info.search(c)
            
            def is_sample_number(c):
                return 'sample' in c and ('order' in c or 'number' in c) and not other_info.search(c)
            
            def is_upper(c):
                return re.match(r'uppers?\b(?!.*lining)', c) and not other_info.search(c)
            
            def is_sole(c):
                return re.match(r'(out)?soles?\b', c) and not other_info.search(c)
            
            for wanted, test in (('Upper', is_upper), ('Sole', is_sole)):
                if not any(test(c) for c in columns):
                    errors.append(f"No '{wanted}' column found in the development log")
            
            for idx, row in enumerate(rows):
                def field(*wanted) -> str:
                    """First non-blank value among the given column names or tests, in order"""
                    for want in wanted:
                        for col, value in zip(columns, row):
                            if value and (want(col) if callable(want) else col == want):
                                return value
                    return ''
                
                sheet = None
                sample_name = field('sample name')
                tab_name = sample_name or f'Sample_{idx + 1}'
                try:
                    logger.info(f"Processing sample: {tab_name}")
                    
                    sheet = wb_master.copy_worksheet(base_sheet)
                    sheet.title = self._unique_tab_name(tab_name, [n for n in wb_master.sheetnames if n != sheet.title])
                    
                    # Placeholder instructions must not survive as values when a field is blank
                    for cells in sheet.iter_rows():
                        for cell in cells:
                            if isinstance(cell.value, str) and PLACEHOLDER_RE.match(cell.value):
                                cell.value = None
                    written = set()
                    
                    # --- Fill Metadata ---
                    self._write_field(sheet, 'sample_name', sample_name, written)
                    self._write_field(sheet, 'season_gender',
                                      ', '.join(v for v in (field('season'), field('gender')) if v), written)
                    self._write_field(sheet, 'factory_ref', field('factory ref #', is_factory_ref), written)
                    self._write_field(sheet, 'sample_number', field('sample order no.', is_sample_number), written)
                        
                    # --- Comprehensive Material Parsing ---
                    upper_text = field('upper', is_upper)
                    sole_text = field('sole ref # only', 'sole', is_sole)
                    lining_text = field('lining')
                    
                    parsed_materials = self.parse_vendor_materials(upper_text, sole_text, model=model,
                                                                   lining_text=lining_text)
                    # NEW – run validation pass to ensure nothing omitted
                    parsed_materials = self.validate_materials(upper_text, sole_text, parsed_materials, model=model,
                                                               lining_text=lining_text)
                    # Heuristic post-processing
                    parsed_materials = self._post_process_materials(parsed_materials)
                    # QA completeness review
                    parsed_materials = self._qa_review(self._combined_text(upper_text, sole_text, lining_text), parsed_materials, model=model)
                    # Final completeness check that does not rely on the model
                    parsed_materials, restored = self._restore_missing(parsed_materials, upper_text, sole_text,
                                                                       lining_text)
                    if restored:
                        errors.append(f"Sample '{tab_name}': the model left out or changed {'; '.join(restored)}. "
                                      "The original text was added back; please check it")
                    logger.info(f"Parsed materials for {tab_name}: {parsed_materials}")
                    
                    # --- Infer Color ---
                    color_name = self.infer_color_name(parsed_materials, model=model)
                    self._write_field(sheet, 'color_name', color_name, written)
                    
                    # --- Process Materials (Upper First) ---
                    processed_materials = {}
                    
                    # Helper function to update stats correctly
                    def update_stats(method: str):
                        if method == 'no_match':
                            stats['no_matches'] += 1
                        else:
                            stats[f'{method}_matches'] += 1
                    
                    def standardize(text: str, column: str = '') -> str:
                        """Match each listed item on its own so one extra detail does not block the rest"""
                        whole = ' '.join(text.lower().split()) in self.exact_lookup
                        # Comma-separated leftovers of an unlabelled cell sit in Other
                        prefix = f'{column} material: '
                        rest = [t[len(prefix):] for t in parsed_materials.get('Other', '').split('; ')
                                if column and t.startswith(prefix)]
                        # Bare colors and sizes describe the item beside them; other materials do not
                        details = [t for t in text.split('; ') + rest if not names_material(t)
                                   or normalize_label(t.partition(':')[0]) in QUALIFIER_LABELS]
                        matches = [self.standardize_material(t, model=model, context=join_text(t, *details))
                                   for t in ([text] if whole else text.split('; '))]
                        for match in matches:
                            update_stats(match.method)
                        return '; '.join(match.standardized for match in matches)
                    
                    # Process Upper first to handle "matching upper" dependencies
                    upper_material_standardized = ""
                    if parsed_materials.get('Upper'):
                        upper_material_standardized = standardize(parsed_materials['Upper'], 'Upper')
                        processed_materials['upper'] = upper_material_standardized
                    
                    # Process remaining materials
                    for category, raw_material in parsed_materials.items():
                        category_key = CATEGORY_KEYS.get(category, category)
                        if category_key == 'upper':
                            continue

                        # Handle "matching upper" substitutions
                        if 'matching upper' in raw_material.lower() and upper_material_standardized:
                            final_material = re.sub('matching upper', lambda _: upper_material_standardized, raw_material, flags=re.IGNORECASE)
                            logger.info(f"Substituted 'matching upper' in {category}: {final_material}")
                        else:
                            final_material = standardize(raw_material, 'Sole' if category == 'Outsole' else '')
                        
                        processed_materials[category_key] = final_material

                    # --- Fill Spec Sheet ---
                    for category_key, material_value in processed_materials.items():
                        if category_key in self.template_mapping:
                            self._write_field(sheet, category_key, material_value, written)
                        else:
                            # Put uncategorized items in "Other"
                            self._write_field(sheet, 'other', f"{category_key}: {material_value}", written)

                    if not sample_name:
                        errors.append(f"Sample {idx + 1} has no sample name; its tab is '{sheet.title}'")
                    processed_count += 1
                    
                except Exception as e:
                    if sheet is not None:
                        wb_master.remove(sheet)  # never export a half-filled spec
                    error_msg = f"Error processing sample '{tab_name}': {str(e)}"
                    errors.append(error_msg)
                    logger.error(error_msg, exc_info=True)
            
            if not processed_count:
                return ProcessingResult(success=False, samples_processed=0, total_samples=len(rows),
                                        matches_by_method=stats, errors=errors)
            
            # Remove original template sheet
            if base_sheet.title in wb_master.sheetnames:
                 wb_master.remove(base_sheet)
            
            # Save to BytesIO
            output_buffer = BytesIO()
            wb_master.save(output_buffer)
            output_buffer.seek(0)
            
            return ProcessingResult(
                success=True,
                samples_processed=processed_count,
                total_samples=len(rows),
                matches_by_method=stats,
                errors=errors,
                output_file=output_buffer.getvalue()
            )
            
        except Exception as e:
            logger.error(f"Top-level processing failed: {e}", exc_info=True)
            return ProcessingResult(success=False, samples_processed=0, total_samples=0, matches_by_method={}, errors=[str(e)])

    @staticmethod
    def _load_sample_log(dev_log_file: BytesIO, errors: List[str]) -> Tuple[List[str], List[List[str]]]:
        """Return normalized column names and non-blank rows, as text, from the first sheet with a
        'Sample Name' header. Later sheets like it are not processed, so they are reported in errors."""
        # dtype=object and keep_default_na=False keep IDs as integers and text such as "N/A" intact
        sheets = pd.read_excel(dev_log_file, sheet_name=None, header=None, dtype=object, keep_default_na=False)
        
        def as_text(raw):
            return [[cell_text(v) for v in r] for r in raw.values.tolist()]
        
        def header_row(rows):
            return next((i for i, r in enumerate(rows[:10]) if 'sample name' in map(normalize_label, r)), None)
        
        found = []
        for name, raw in sheets.items():
            rows = as_text(raw)
            header = header_row(rows)
            if header is not None:
                found.append((name, rows, header))
        if not found:
            errors.append("No sheet in the development log has a 'Sample Name' column")
            return [], []
        for name, _, _ in found[1:]:
            errors.append(f"Sheet '{name}' also contains samples but was not processed; "
                          f"only '{found[0][0]}' was read")
        _, rows, header = found[0]
        columns = [normalize_label(c) for c in rows[header]]
        return columns, [r for r in rows[header + 1:] if any(r)]
    
    @staticmethod
    def _unique_tab_name(name: str, existing: List[str]) -> str:
        """Excel tab name: at most 31 characters, no reserved characters, unique ignoring case"""
        base = re.sub(r'[\\/*?[\]:]+', '_', ' '.join(name.split())).strip("' ") or 'Sample'
        if len(base) > 31:
            base = base[:28].rstrip("' ") + '...'
        taken = {n.lower() for n in existing}
        title, n = base, 1
        while title.lower() in taken:
            n += 1
            suffix = f' ({n})'
            title = base[:31 - len(suffix)].rstrip("' ") + suffix
        return title
    
    def _write_field(self, sheet: Worksheet, key: str, value: str, written: set):
        """Write a mapped field as literal text; append if this run already wrote to the same cell"""
        col, row = self.template_mapping[key]
        cell = sheet[f'{col}{row}']
        if isinstance(cell, MergedCell):
            merged = next(m for m in sheet.merged_cells.ranges if cell.coordinate in m)
            cell = sheet.cell(merged.min_row, merged.min_col)
        value = cell_text(value)
        if cell.coordinate in written:
            value = join_text(cell.value, value)
        cell.value = value or None
        if value:
            cell.data_type = 's'  # "=..." and "#N/A" from the log are text, not formulas or errors
            written.add(cell.coordinate)
            logger.info(f"Filled {cell.coordinate} ({key}) with: {value}")
    
    def _refresh_template_mapping(self, sheet: Worksheet):
        """Scan the template sheet at runtime and update self.template_mapping based on placeholder text.
        This makes the pipeline resilient to future template edits without needing code changes."""
        try:
            self.template_mapping = dict(self.default_template_mapping)
            # The label beside a cell is authoritative; placeholder text is the fallback
            field_labels = {'season created': 'season_gender', 'factory ref #': 'factory_ref', 'color': 'color_name'}
            dynamic_map = {}
            label_map = {}
            for row in range(1, 30):
                for col in [2, 8, 12]:  # B, H, L columns likely to contain placeholders
                    beside = [sheet.cell(row=row, column=c).value for c in range(col - 1, max(col - 3, 0), -1)]
                    label = normalize_label(next((v for v in beside if v), ''))
                    label_key = field_labels.get(label)
                    if not label_key and label in LABEL_ALIASES:
                        label_key = CATEGORY_KEYS[LABEL_ALIASES[label][0]]
                    if label_key:
                        label_map.setdefault(label_key, (openpyxl.utils.get_column_letter(col), row))
                    cell_val = str(sheet.cell(row=row, column=col).value or '').lower()
                    if not cell_val:
                        continue
                    # Simple keyword→category heuristics
                    key = None
                    if 'upper' in cell_val:
                        key = 'upper'
                    elif 'trim' in cell_val:
                        key = 'trim'
                    elif 'lining' in cell_val and 'sock' not in cell_val:
                        key = 'lining'
                    elif 'sock' in cell_val and 'label' in cell_val:
                        key = 'sock_label'
                    elif 'sock' in cell_val:
                        key = 'sock_topcover'
                    elif 'insole' in cell_val:
                        key = 'insole'
                    elif 'midsole' in cell_val:
                        key = 'midsole'
                    elif 'outsole' in cell_val and ('treatment' in cell_val or 'textile' in cell_val):
                        key = 'outsole_treatment'
                    elif 'outsole' in cell_val:
                        key = 'outsole'
                    elif 'detail stitch' in cell_val or 'detail_stitch' in cell_val:
                        key = 'detail_stitching'
                    elif 'reg stitch' in cell_val or 'regular stitch' in cell_val:
                        key = 'reg_stitching'
                    elif 'hardware' in cell_val:
                        key = 'hardware'
                    elif 'other' in cell_val:
                        key = 'other'
                    elif 'note' in cell_val:
                        key = 'notes'
                    # metadata fields
                    elif 'season' in cell_val and 'gender' in cell_val:
                        key = 'season_gender'
                    elif 'sample name' in cell_val:
                        key = 'sample_name'
                    elif 'factory ref' in cell_val:
                        key = 'factory_ref'
                    elif 'sample number' in cell_val or 'sample no' in cell_val:
                        key = 'sample_number'
                    elif 'color' in cell_val and 'name' in cell_val:
                        key = 'color_name'
                    if key:
                        dynamic_map[key] = (openpyxl.utils.get_column_letter(col), row)
            # Merge with existing map – fallback to defaults if not discovered
            self.template_mapping.update({**dynamic_map, **label_map})
            logger.info(f"Template mapping auto-refreshed: {self.template_mapping}")
        except Exception as e:
            logger.warning(f"Template mapping refresh failed, using defaults: {e}") 