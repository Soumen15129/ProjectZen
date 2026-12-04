"""
dm_strategy.py — the Data Migration Strategy deck agent (adhoc, node 'dm-strategy').

WHY THIS TEMPLATE HAS ITS OWN ENGINE
------------------------------------
The reference is a 39-slide fill-in template: 352 project-specific placeholders, each
marked by the template itself as a bold purple [BRACKETED] item (with a lilac fill in
tables) or a dashed purple box. The generic deck path — plan, then let Claude rewrite
the deck slide by slide — cannot build 39 slides inside its authoring budget, and it
re-writes the reusable baseline wording the template tells you to keep.

Two requirements shape everything here:
  * ACCURACY    — every project-specific value comes from the input files. Claude
                  reads the inputs ONCE into a fact sheet; each fact carries a verbatim
                  quote, and code checks every quote against the file before the fact
                  may be used. Filled values cite fact ids, and code rejects any
                  number or country that is not in the facts they cite.
  * CONSISTENCY — the same inputs give the same MEANING. The fact sheet is stored and
                  keyed by a fingerprint of the inputs, so a second run reuses it;
                  only the wording is written afresh. A Delta Update keeps the facts
                  locked and changes only what the user asked for.

Flow:  inventory (Python)  ->  facts (Claude + quote check)  ->  plan (Python: which
slides, which mock rows, deterministic values)  ->  fills (Claude, batched + checks)
->  deck (python-pptx on a copy of the template)  ->  final check  ->  stored record.

Nothing here is used by any other template or by cascade.
"""
from __future__ import annotations

import asyncio
import copy
import hashlib
import json
import os
import re
from dataclasses import dataclass, field, asdict
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

ENGINE_VERSION = "dm-1"
NODE_ID = "dm-strategy"
TEMPLATE_NAME = "Data Migration Strategy"

# One setting, so a model switch (e.g. after the Opus 5.5 trial) is one line or one
# environment variable — never a hunt through the file.
MODEL = os.environ.get("PROJECTZEN_DM_MODEL") or "claude-opus-4-8"

# Template colours (from the reference's own XML).
PURPLE, LILAC, BODY = "A100FF", "F3E8FF", "222222"
BAND_FILL, BAND_LINE = "F7F7F7", "D9D9D9"

FILL_BATCH_SLIDES = 3          # parallel fill calls; slides split contiguously
LONG_TEXT = 40                 # below this, a to-be-confirmed value is just "TBC"


class DmRefused(Exception):
    """A deliberate refusal with a reason for the user. Never a degraded file."""

    def __init__(self, status: int, message: str):
        super().__init__(message)
        self.status = status
        self.message = message


def applies(node_id: str, template: str, output_format: str) -> bool:
    """True for the Data Migration Strategy adhoc deck — and nothing else."""
    if (output_format or "").lower() != "pptx":
        return False
    return (node_id or "").strip() == NODE_ID or (template or "").strip() == TEMPLATE_NAME


# ═══════════════════════════════════════════════════════════════════════════════
# Vocabulary
# ═══════════════════════════════════════════════════════════════════════════════

# (key, agenda label, keywords matched in slide titles / overview-row labels)
MODULES: List[Tuple[str, str, Tuple[str, ...]]] = [
    ("EC", "EC", ("employee central",)),
    ("RCM", "RCM", ("recruiting",)),
    ("TIME_OFF", "Time Off", ("time off",)),
    ("PAYROLL", "Payroll", ("payroll",)),
    ("BENEFITS", "Benefits", ("benefits",)),
    ("COMPENSATION", "Compensation", ("compensation",)),
    ("PMGM", "PMGM", ("performance", "pmgm")),
    ("LMS", "LMS", ("learning", "lms")),
    ("ATTACHMENTS", "File Attachments", ("attachment",)),
]
# In SAP SuccessFactors scope often, but the template has no slide for them.
EXTRA_MODULES = {"ONBOARDING": "Onboarding", "SUCCESSION": "Succession & Development",
                 "TIME_TRACKING": "Time Tracking"}
MODULE_KEYS = [m[0] for m in MODULES] + list(EXTRA_MODULES)

TOPICS = (
    "client_name program_name target_platform platform_release prepared_by "
    "countries population entities languages source_system target_system "
    "mock_cycles mock_detail cutover data_depth environment start_date go_live "
    "timeline config_freeze deployment responsibility tool load_method "
    "transfer_channel accelerator kpi_target validation reconciliation "
    "data_protection assumption dependency exclusion risk open_decision other"
).split()


def _topic_rank(topic: str) -> Tuple[float, str]:
    """Fixed fact order (and so fixed fact ids): identity, then module scope, then
    the remaining topics in TOPICS order."""
    base = TOPICS.index("prepared_by")
    if topic.startswith("module:"):
        return (base + 0.1, topic)
    if topic.startswith("module_detail:"):
        return (base + 0.2, topic)
    return (float(TOPICS.index(topic)) if topic in TOPICS else float(len(TOPICS)), topic)


def _valid_topic(topic: str) -> str:
    t = (topic or "").strip().lower()
    for pre in ("module:", "module_detail:"):
        if t.startswith(pre):
            key = t[len(pre):].strip().upper().replace(" ", "_")
            return pre + key if key in MODULE_KEYS else "other"
    return t if t in TOPICS else "other"


# Countries, for the "no country that is not in the facts" check. Abbreviations are
# matched case-sensitively so that "us" in a sentence never reads as a country.
_COUNTRIES = (
    "Afghanistan|Albania|Algeria|Andorra|Angola|Argentina|Armenia|Australia|Austria|"
    "Azerbaijan|Bahamas|Bahrain|Bangladesh|Barbados|Belarus|Belgium|Belize|Benin|"
    "Bhutan|Bolivia|Bosnia|Botswana|Brazil|Brunei|Bulgaria|Burkina Faso|Burundi|"
    "Cambodia|Cameroon|Canada|Chad|Chile|China|Colombia|Congo|Costa Rica|Croatia|Cuba|"
    "Cyprus|Czechia|Czech Republic|Denmark|Djibouti|Dominican Republic|Ecuador|Egypt|"
    "El Salvador|Estonia|Eswatini|Ethiopia|Fiji|Finland|France|Gabon|Gambia|Georgia|"
    "Germany|Ghana|Greece|Guatemala|Guinea|Guyana|Haiti|Honduras|Hong Kong|Hungary|"
    "Iceland|India|Indonesia|Iran|Iraq|Ireland|Israel|Italy|Ivory Coast|Jamaica|Japan|"
    "Jordan|Kazakhstan|Kenya|Kosovo|Kuwait|Kyrgyzstan|Laos|Latvia|Lebanon|Lesotho|"
    "Liberia|Libya|Liechtenstein|Lithuania|Luxembourg|Macau|Madagascar|Malawi|Malaysia|"
    "Maldives|Mali|Malta|Mauritania|Mauritius|Mexico|Moldova|Monaco|Mongolia|Montenegro|"
    "Morocco|Mozambique|Myanmar|Namibia|Nepal|Netherlands|New Zealand|Nicaragua|Niger|"
    "Nigeria|North Macedonia|Norway|Oman|Pakistan|Panama|Papua New Guinea|Paraguay|Peru|"
    "Philippines|Poland|Portugal|Puerto Rico|Qatar|Romania|Russia|Rwanda|Saudi Arabia|"
    "Senegal|Serbia|Seychelles|Sierra Leone|Singapore|Slovakia|Slovenia|Somalia|"
    "South Africa|South Korea|Korea|South Sudan|Spain|Sri Lanka|Sri-Lanka|Sudan|"
    "Suriname|Sweden|Switzerland|Syria|Taiwan|Tajikistan|Tanzania|Thailand|Togo|"
    "Trinidad|Tunisia|Turkey|Turkiye|Turkmenistan|Uganda|Ukraine|United Arab Emirates|"
    "United Kingdom|United States|Uruguay|Uzbekistan|Venezuela|Vietnam|Yemen|Zambia|"
    "Zimbabwe"
)
_COUNTRY_RE = re.compile(r"\b(" + _COUNTRIES + r")\b", re.IGNORECASE)
_COUNTRY_ABBR_RE = re.compile(r"\b(UAE|USA|US|UK|KSA)\b")


# ═══════════════════════════════════════════════════════════════════════════════
# Text helpers
# ═══════════════════════════════════════════════════════════════════════════════

BRACKET_RE = re.compile(r"\[[^\[\]]{1,120}\]")
_NUM_RE = re.compile(r"\d+(?:[.,]\d+)*")


def _norm(s: str) -> str:
    """Letters and digits only, lower case, single spaces. Quotes are compared in this
    form, so curly quotes, dashes, table pipes and the extractor's replacement
    characters can never make a genuine quote look invented."""
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", (s or "").lower())).strip()


def _numbers(s: str) -> set:
    return {n.replace(",", "") for n in _NUM_RE.findall(s or "")}


def _countries(s: str) -> set:
    found = {m.group(1).lower() for m in _COUNTRY_RE.finditer(s or "")}
    found |= {m.group(1).lower() for m in _COUNTRY_ABBR_RE.finditer(s or "")}
    return found


def _clean_value(v: Any) -> str:
    s = re.sub(r"\s+", " ", str(v if v is not None else "")).strip()
    return s.strip('"').strip()


# Template options are written in capitals ([SAMPLE / FULL]); a chosen option is
# shown in sentence case, keeping real acronyms.
_KEEP_UPPER = {"API", "CSV", "DR", "EC", "ECP", "ETL", "HR", "IT", "KPI", "LMS",
               "MDF", "N", "PMGM", "QA", "RCM", "SF", "SFTP", "SIT", "TBC", "UAT", "Y", "YTD"}


def _sentence_case(value: str) -> str:
    if re.search(r"[a-z]", value) or not re.search(r"[A-Z]{2}", value):
        return value

    def part(text: str) -> str:
        first = [True]

        def word(m):
            w = m.group(0)
            if w not in _KEEP_UPPER:
                w = (w[0] + w[1:].lower()) if first[0] else w.lower()
            first[0] = False
            return w
        return re.sub(r"[A-Z][A-Z\-]*", word, text)
    return " / ".join(part(p) for p in value.split(" / "))


# A short value that itself says it is open is shown in purple.
_OPEN_WORDS = re.compile(r"\b(tbc|to be confirmed|to confirm)\b", re.I)


def _parse_json(raw: str) -> Dict[str, Any]:
    s = (raw or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*```\s*$", "", s)
    a, b = s.find("{"), s.rfind("}")
    if a == -1 or b <= a:
        raise ValueError("no JSON object in the reply")
    s = s[a:b + 1]
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        return json.loads(re.sub(r",(\s*[}\]])", r"\1", s))


def _hash_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()[:24]


# ═══════════════════════════════════════════════════════════════════════════════
# Template inventory
# ═══════════════════════════════════════════════════════════════════════════════

@dataclass
class Slot:
    id: str
    slide: int                 # 1-based index in the REFERENCE deck
    shape_id: int
    row: int                   # -1 for a text shape
    col: int
    para: int
    start: int                 # character span of the placeholder within the
    end: int                   # paragraph's run text
    placeholder: str
    where: str
    title: str
    max_chars: int
    options: List[str] = field(default_factory=list)
    whole: bool = False        # the placeholder is the paragraph's entire text
    font_pt: float = 12.0
    rule: str = ""             # deterministic fill rule, "" = written by Claude


def _walk(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk(sh.shapes)
        else:
            yield sh


def _para_text(para) -> str:
    return "".join(r.text for r in para.runs)


def _run_pt(para, default: float = 12.0) -> float:
    for r in para.runs:
        if r.font.size is not None:
            return r.font.size.pt
    return default


def _slide_text(slide) -> str:
    parts = []
    for sh in _walk(slide.shapes):
        if sh.has_text_frame:
            parts.append(sh.text_frame.text)
        if getattr(sh, "has_table", False) and sh.has_table:
            parts += [c.text for r in sh.table.rows for c in r.cells]
    return "\n".join(parts)


def _slide_title(slide) -> str:
    best, best_pt = "", 0.0
    for sh in _walk(slide.shapes):
        if not sh.has_text_frame or sh.top is None or sh.top > 1.4 * 914400:
            continue
        t = sh.text_frame.text.strip()
        if len(t) < 3:
            continue
        pt = max((_run_pt(p, 0) for p in sh.text_frame.paragraphs), default=0)
        if pt > best_pt:
            best, best_pt = t, pt
    return re.sub(r"\s+", " ", best)[:120]


def _options(ph: str) -> List[str]:
    inner = ph.strip("[] ")
    if ":" in inner or "|" in inner or "/" not in inner:
        return []
    opts = [o.strip() for o in inner.split("/") if o.strip()]
    if len(opts) < 2 or any(len(o.split()) > 4 or re.search(r"\bX\b", o) for o in opts):
        return []
    return opts


def _capacity(width_emu: int, height_emu: int, pt: float, lines_cap: int = 0) -> int:
    w_in, h_in = (width_emu or 0) / 914400.0, (height_emu or 0) / 914400.0
    cpl = max(6, int(w_in * 72 / (pt * 0.55)))
    lines = max(1, int(h_in * 72 / (pt * 1.2)))
    if lines_cap:
        lines = min(lines, lines_cap)
    return cpl * lines


def _heading_above(sh, shapes) -> str:
    """The nearest short label above a box — the card or column it belongs to."""
    if sh.top is None:
        return ""
    best, best_bottom = "", -1
    for o in shapes:
        if o is sh or not o.has_text_frame or o.top is None or o.width is None:
            continue
        t = o.text_frame.text.strip()
        if not t or len(t) > 70 or BRACKET_RE.search(t):
            continue
        bottom = o.top + (o.height or 0)
        if bottom > sh.top + 20000:
            continue
        overlap = min(sh.left + sh.width, o.left + o.width) - max(sh.left, o.left)
        if overlap <= 0.3 * min(sh.width, o.width):
            continue
        if bottom > best_bottom:
            best, best_bottom = t, bottom
    return re.sub(r"\s+", " ", best)


def inventory(prs) -> List[Slot]:
    """Every bracketed placeholder in the deck, in reading order."""
    slots: List[Slot] = []
    for si, slide in enumerate(prs.slides, 1):
        title = _slide_title(slide)
        shapes = list(_walk(slide.shapes))
        for sh in shapes:
            if getattr(sh, "has_table", False) and sh.has_table:
                tbl = sh.table
                headers = [c.text.strip() for c in tbl.rows[0].cells]
                n_rows = len(tbl.rows)
                for ri, row in enumerate(tbl.rows):
                    label = re.sub(r"\s+", " ", row.cells[0].text.strip())
                    for ci, cell in enumerate(row.cells):
                        for pi, para in enumerate(cell.text_frame.paragraphs):
                            text = _para_text(para)
                            for k, m in enumerate(BRACKET_RE.finditer(text)):
                                whole = m.group(0).strip() == text.strip()
                                pt = _run_pt(para, 11.5)
                                if whole:
                                    cap = _capacity(tbl.columns[ci].width - 128000, 10 ** 7,
                                                    pt, lines_cap=3 if n_rows <= 6 else 2)
                                else:
                                    cap = max(20, len(m.group(0)) + 12)
                                col = headers[ci] if ci < len(headers) else ""
                                sid = f"s{si}-{sh.shape_id}-r{ri}c{ci}" + \
                                      (f"-p{pi}" if pi else "") + (f"-{k}" if k else "")
                                where = f"table row '{label[:60]}', column '{col[:40]}'"
                                if not whole:
                                    where += f"; cell text '{text.strip()[:110]}'"
                                slots.append(Slot(
                                    id=sid, slide=si, shape_id=sh.shape_id, row=ri, col=ci,
                                    para=pi, start=m.start(), end=m.end(),
                                    placeholder=m.group(0), where=where, title=title,
                                    max_chars=max(8, min(cap, 400)),
                                    options=_options(m.group(0)),
                                    whole=whole, font_pt=pt))
            elif sh.has_text_frame:
                paras = sh.text_frame.paragraphs
                n_slot_paras = sum(1 for p in paras if BRACKET_RE.search(_para_text(p))) or 1
                heading = _heading_above(sh, shapes)
                for pi, para in enumerate(paras):
                    text = _para_text(para)
                    for k, m in enumerate(BRACKET_RE.finditer(text)):
                        whole = m.group(0).strip() == text.strip()
                        pt = _run_pt(para, 12.0)
                        if whole:
                            cap = _capacity(sh.width, sh.height, pt) // n_slot_paras
                        else:
                            cap = max(20, len(m.group(0)) + 12)
                        sid = f"s{si}-{sh.shape_id}" + (f"-p{pi}" if pi else "") + \
                              (f"-{k}" if k else "")
                        others = re.sub(r"\s+", " ", BRACKET_RE.sub("", sh.text_frame.text)).strip()
                        where = (f"box under '{heading[:70]}'" if heading else "box")
                        if others and not whole:
                            where += f"; sentence '{text.strip()[:110]}'"
                        elif others and len(paras) > 1:
                            where += f"; other lines in the box: '{others[:110]}'"
                        slots.append(Slot(
                            id=sid, slide=si, shape_id=sh.shape_id, row=-1, col=-1,
                            para=pi, start=m.start(), end=m.end(),
                            placeholder=m.group(0), where=where, title=title,
                            max_chars=max(8, min(cap, 600)),
                            options=_options(m.group(0)) if cap < 60 else [],
                            whole=whole, font_pt=pt))
    return slots


# ═══════════════════════════════════════════════════════════════════════════════
# Facts
# ═══════════════════════════════════════════════════════════════════════════════

FACTS_SYSTEM = (
    "You are a senior SAP SuccessFactors data migration lead at Accenture. You extract "
    "the facts a Data Migration Strategy needs from project source documents. You never "
    "invent, assume or paraphrase a quote."
)


def _inputs_block(inputs: List[Dict[str, str]]) -> str:
    out = []
    for p in inputs:
        out.append(f"===== FILE: {p['name']} =====\n{p['text']}\n===== END FILE: {p['name']} =====")
    return "\n\n".join(out)


def facts_prompt(inputs: List[Dict[str, str]], guidance: str, retry_note: str = "") -> str:
    files = "\n".join(f"- {p['name']}" for p in inputs)
    keys = ", ".join(MODULE_KEYS)
    return (
        "TASK\n"
        "Read the SOURCE DOCUMENTS and extract every fact a Data Migration Strategy deck "
        "for this SAP SuccessFactors program needs. Return ONLY one JSON object (schema "
        "at the end) — no prose, no markdown.\n\n"
        + (f"CORRECTION FROM THE PREVIOUS ATTEMPT\n{retry_note}\n\n" if retry_note else "")
        + "TOPICS — use exactly these topic keys\n"
        "- client_name, program_name, target_platform, platform_release, prepared_by\n"
        f"- module:<KEY> — data-migration scope per module, value exactly \"Y\" or \"N\". KEYS: {keys}\n"
        "- module_detail:<KEY> — countries, population, objects, history depth, load method, "
        "source system or owner for that module's data\n"
        "- countries, population (headcount, employee groups), entities, languages\n"
        "- source_system (one fact per legacy/source system), target_system\n"
        "- mock_cycles — number of rehearsal cycles before the production cutover: count a "
        "dress rehearsal as a cycle, never count the cutover itself; value is a number\n"
        "- mock_detail, cutover, data_depth (history vs top of stack, balances), environment\n"
        "- start_date, go_live, timeline, config_freeze, deployment (phases, waves, big bang)\n"
        "- responsibility — who extracts, transforms, cleanses, validates, loads, signs off\n"
        "- tool, load_method, transfer_channel, accelerator\n"
        "- kpi_target (quality targets per cycle), validation, reconciliation\n"
        "- data_protection (scrambling, masking, privacy, environments for unscrambled data)\n"
        "- assumption, dependency, exclusion, risk, open_decision\n"
        "- other — anything else a data migration lead would need from these documents\n\n"
        "RULES\n"
        "1. Every fact has \"file\" (one of the FILES, exactly as written) and \"quote\": "
        "text copied VERBATIM from that file, 5 to 220 characters, no ellipsis, no "
        "paraphrase, no added words. Code checks every quote against the file and "
        "discards any fact whose quote is not found.\n"
        "2. \"basis\": \"stated\" when the quote says it directly; \"derived\" when you "
        "inferred it from the quote. Every number in a stated value must appear in its "
        "quote.\n"
        "3. SOW vs SP51: the Statement of Work is contractual and wins on scope, "
        "deliverables, responsibilities and commitments; SP51 is the estimation basis. "
        "When two statements disagree — between documents or inside one document — record "
        "the governing fact AND add a \"conflicts\" entry. Never resolve a conflict "
        "silently.\n"
        "4. Module scope: \"Y\" when that module's data has to be migrated or loaded; "
        "\"N\" when it is out of scope, or when the documents list the in-scope modules "
        "and it is not among them (basis derived, quote the list). Omit a module only "
        "when no document says anything about module scope. ATTACHMENTS is \"Y\" only "
        "when a document mentions migrating documents or attachments.\n"
        "5. One fact per assumption, dependency, exclusion, risk, responsibility and "
        "source system. Keep values specific: names, numbers, countries, owners.\n"
        "6. Be complete. A strategy deck needs every data-migration detail in these "
        "documents: scope, populations, countries, responsibilities, cycles, tools, history "
        "depth, quality targets, data protection, dates, assumptions, exclusions.\n"
        "7. Only the SOURCE DOCUMENTS count. Template wording and general practice are not "
        "facts.\n\n"
        + (f"HOUSE GUIDANCE (admin)\n{guidance[:2000]}\n\n" if guidance.strip() else "")
        + f"FILES\n{files}\n\n"
        f"SOURCE DOCUMENTS\n{_inputs_block(inputs)}\n\n"
        "JSON SCHEMA\n"
        '{"sources":[{"file":"...","kind":"SOW|SP51|OTHER"}],'
        '"facts":[{"topic":"...","value":"...","file":"...","quote":"...","basis":"stated|derived"}],'
        '"conflicts":[{"topic":"...","detail":"...","file_a":"...","quote_a":"...",'
        '"file_b":"...","quote_b":"..."}]}'
    )


def _locate(text: str, quote_n: str) -> str:
    """Where a (normalised) quote sits in a file: 'slide N' for decks, else ''."""
    parts = re.split(r"(?m)^--- Slide (\d+) ---\s*$", text)
    if len(parts) > 1:
        for i in range(1, len(parts) - 1, 2):
            if quote_n in _norm(parts[i + 1]):
                return f"slide {parts[i]}"
    return ""


def _source_text(text: str, source: str) -> str:
    """The text of the slide a fact was found on; the whole file when it has no slides."""
    m = re.search(r"slide (\d+)$", source or "")
    if not m:
        return text
    parts = re.split(r"(?m)^--- Slide (\d+) ---\s*$", text)
    for i in range(1, len(parts) - 1, 2):
        if parts[i] == m.group(1):
            return parts[i + 1]
    return text


def validate_facts(raw: Dict[str, Any], inputs: List[Dict[str, str]]
                   ) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[str], Dict[str, str]]:
    """Keep only facts whose quote is really in an input file. Returns
    (facts with ids, conflicts, rejection notes, file kinds)."""
    by_name = {p["name"]: p["text"] for p in inputs}
    normed = {p["name"]: _norm(p["text"]) for p in inputs}
    kinds = {}
    for s in raw.get("sources") or []:
        if isinstance(s, dict) and s.get("file") in by_name:
            kinds[s["file"]] = str(s.get("kind") or "OTHER").upper()[:5]

    def find(file: str, quote: str) -> Tuple[str, str]:
        q = _norm(quote)
        if len(q) < 4:
            return "", ""
        order = ([file] if file in normed else []) + [n for n in normed if n != file]
        for name in order:
            if q in normed[name]:
                loc = _locate(by_name[name], q)
                return name, (f"{name}, {loc}" if loc else name)
        return "", ""

    kept, rejected, seen = [], [], set()
    for f in raw.get("facts") or []:
        if not isinstance(f, dict):
            continue
        topic = _valid_topic(f.get("topic", ""))
        value = _clean_value(f.get("value"))
        quote = _clean_value(f.get("quote"))[:300]
        basis = "derived" if str(f.get("basis", "")).lower().startswith("d") else "stated"
        if not value:
            continue
        if topic.startswith("module:"):
            v = value.upper()[:1]
            if v not in ("Y", "N"):
                rejected.append(f"{topic}: value must be Y or N, got '{value[:30]}'")
                continue
            value = v
        name, source = find(str(f.get("file") or ""), quote)
        if not name:
            rejected.append(f"{topic}: quote not found in the inputs — '{quote[:80]}'")
            continue
        # A number must be read from the inputs, never worked out: it has to be in the
        # quote, or at least on the same slide. The mock count shapes the deck, so it
        # must be in the quote itself.
        extra = _numbers(value) - _numbers(quote)
        if extra and (topic == "mock_cycles"
                      or extra - _numbers(_source_text(by_name[name], source))):
            rejected.append(f"{topic}: number(s) {', '.join(sorted(extra)[:4])} are not in "
                            f"the source — '{value[:60]}'")
            continue
        if basis == "stated" and not _numbers(value) <= _numbers(quote):
            basis = "derived"          # a number the quote does not show is inference
        key = (topic, _norm(value))
        if key in seen:
            continue
        seen.add(key)
        kept.append({"topic": topic, "value": value, "file": name, "source": source,
                     "quote": quote, "basis": basis})

    def loc_index(fact):
        m = re.search(r"slide (\d+)", fact["source"])
        return int(m.group(1)) if m else 0

    kept.sort(key=lambda f: (_topic_rank(f["topic"]), f["file"].lower(), loc_index(f),
                             _norm(f["value"])))
    width = 3 if len(kept) >= 100 else 2
    for i, f in enumerate(kept, 1):
        f["id"] = f"F{i:0{width}d}"

    conflicts = []
    for c in raw.get("conflicts") or []:
        if not isinstance(c, dict):
            continue
        na, sa = find(str(c.get("file_a") or ""), str(c.get("quote_a") or ""))
        nb, sb = find(str(c.get("file_b") or ""), str(c.get("quote_b") or ""))
        if not (na or nb):
            continue
        conflicts.append({"topic": _valid_topic(c.get("topic", "")),
                          "detail": _clean_value(c.get("detail"))[:300],
                          "sources": [s for s in (sa, sb) if s]})
    return kept, conflicts, rejected, kinds


# ═══════════════════════════════════════════════════════════════════════════════
# Plan: slides, mock rows, deterministic values
# ═══════════════════════════════════════════════════════════════════════════════

def _fact_values(facts: List[Dict[str, Any]], topic: str) -> List[str]:
    return [f["value"] for f in facts if f["topic"] == topic]


def module_scope(facts: List[Dict[str, Any]]) -> Dict[str, str]:
    """Y / N / TBC per module. A 'N' never overrides a 'Y' from another fact — two
    disagreeing facts are a conflict to show, and the module stays in the deck."""
    out = {}
    for key in MODULE_KEYS:
        vals = set(_fact_values(facts, f"module:{key}"))
        out[key] = "Y" if "Y" in vals else ("N" if "N" in vals else "TBC")
    return out


_MOCK_N = re.compile(r"\b(\d|one|two|three|four|five)[\s-]*mocks?\b", re.I)
_WORD_N = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5}


def mock_count(facts: List[Dict[str, Any]]) -> Optional[int]:
    """The agreed number of mock cycles, read from the verbatim quote first ('2 mock
    conversions (excluding cutover)'), then from the fact's value."""
    def from_quote(q: str) -> Optional[int]:
        m = _MOCK_N.search(q or "")
        if not m:
            return None
        w = m.group(1).lower()
        return int(w) if w.isdigit() else _WORD_N[w]
    cycles = [f for f in facts if f["topic"] == "mock_cycles"]
    for f in cycles:
        n = from_quote(f.get("quote", ""))
        if n:
            return n
    for f in cycles:
        m = re.search(r"\d+", f["value"])
        if m and 1 <= int(m.group(0)) <= 9:
            return int(m.group(0))
    for f in facts:
        if f["topic"] == "mock_detail" and f.get("basis") == "stated":
            n = from_quote(f.get("quote", ""))
            if n:
                return n
    return None


def _module_of(text: str) -> Optional[str]:
    t = (text or "").lower()
    for key, _label, kws in MODULES:
        if any(k in t for k in kws):
            return key
    return None


@dataclass
class DeckPlan:
    keep: List[int]
    removed: List[Tuple[int, str]]                 # (slide, reason)
    drop_rows: Dict[Tuple[int, int], List[int]]    # (slide, shape_id) -> row indexes
    review: Dict[int, List[str]]                   # slide -> review notes
    module_slides: Dict[int, str]                  # slide -> module key


def plan_deck(prs, facts: List[Dict[str, Any]]) -> DeckPlan:
    scope = module_scope(facts)
    mocks = mock_count(facts)
    keep, removed, review, module_slides = [], [], {}, {}
    drop_rows: Dict[Tuple[int, int], List[int]] = {}
    for si, slide in enumerate(prs.slides, 1):
        text = _slide_text(slide)
        title = _slide_title(slide)
        low = text.lower()
        if "template guide" in low and "how to use this template" in low:
            removed.append((si, "template guide (instructions for authors)"))
            continue
        if "agent guidance for using sp51" in low:
            removed.append((si, "agent guidance (instructions for the generator)"))
            continue
        tl = title.lower()
        if tl.startswith("data migration scope:") and "overview" not in tl:
            key = _module_of(tl)
            if key:
                module_slides[si] = key
                if scope.get(key) == "N":
                    removed.append((si, f"{dict((m[0], m[1]) for m in MODULES)[key]} is not in "
                                        f"data-migration scope"))
                    continue
        if mocks is not None:
            m = re.search(r"\bmock\s*(\d)\b", tl)
            if m and "outcome" in tl and int(m.group(1)) > mocks:
                removed.append((si, f"Mock {m.group(1)} is beyond the agreed {mocks} cycles"))
                continue
        keep.append(si)
        # rows for mock cycles beyond the agreed number
        if mocks is not None:
            for sh in _walk(slide.shapes):
                if getattr(sh, "has_table", False) and sh.has_table:
                    rows = [ri for ri, row in enumerate(sh.table.rows) if ri > 0 and
                            (mm := re.match(r"\s*mock\s*(\d)", row.cells[0].text, re.I))
                            and int(mm.group(1)) > mocks]
                    if rows:
                        drop_rows[(si, sh.shape_id)] = rows
            notes = []
            # Diagram text only: tables lose their extra rows, the glossary defines the
            # term, and the agenda line is rewritten by adjust_baseline().
            drawn = " ".join(sh.text_frame.text for sh in _walk(slide.shapes)
                             if sh.has_text_frame).lower()
            drawn = drawn.replace("mock 1, mock 2, mock 3 / dress rehearsal, cutover", "")
            if mocks < 3 and re.search(r"mock\s*3|dress rehearsal", drawn):
                has_rows = any(k[0] == si for k in drop_rows)
                if not has_rows:
                    notes.append(f"This slide's diagram still shows a third cycle (Mock 3 / dress "
                                 f"rehearsal); the agreed plan has {mocks} mock cycles. Adjust the "
                                 f"diagram before circulation.")
            if mocks > 3 and re.search(r"mock\s*3", drawn):
                notes.append(f"The agreed plan has {mocks} mock cycles; the template shows three. "
                             f"Add the extra cycle(s) before circulation.")
            if notes:
                review[si] = notes
    return DeckPlan(keep, removed, drop_rows, review, module_slides)


def deterministic_values(slots: List[Slot], prs, facts: List[Dict[str, Any]], plan: DeckPlan,
                         version: int, today: str) -> Dict[str, Dict[str, Any]]:
    """Values that code — not Claude — decides: module scope flags, cells of modules
    that are out of scope, future KPI actuals, and the cover's version line."""
    scope = module_scope(facts)
    yn_facts = {k: [f["id"] for f in facts if f["topic"] == f"module:{k}"] for k in MODULE_KEYS}
    prepared = (_fact_values(facts, "prepared_by") or ["Accenture"])[0]
    prepared_ids = [f["id"] for f in facts if f["topic"] == "prepared_by"][:1]
    overview_cols: Dict[Tuple[int, int], int] = {}
    row_module: Dict[Tuple[int, int, int], str] = {}
    for si in plan.keep:
        slide = prs.slides[si - 1]
        for sh in _walk(slide.shapes):
            if not (getattr(sh, "has_table", False) and sh.has_table):
                continue
            headers = [c.text.strip().lower() for c in sh.table.rows[0].cells]
            if "in scope?" in headers and "module" in headers[0]:
                overview_cols[(si, sh.shape_id)] = headers.index("in scope?")
                for ri, row in enumerate(sh.table.rows):
                    if ri:
                        key = _module_of(row.cells[0].text)
                        if key:
                            row_module[(si, sh.shape_id, ri)] = key
    out: Dict[str, Dict[str, Any]] = {}
    for s in slots:
        if s.slide not in plan.keep:
            continue
        ph = _norm(s.placeholder)
        if ph == "actual":
            out[s.id] = {"status": "filled", "value": "To be measured", "facts": [], "rule": "actual"}
            continue
        if "version" in ph and "date" in ph:
            out[s.id] = {"status": "filled", "facts": prepared_ids, "rule": "cover",
                         "value": f"Version {version}.0  |  {today}  |  {prepared}"}
            continue
        if s.row > 0:
            key = row_module.get((s.slide, s.shape_id, s.row))
            if key:
                if s.col == overview_cols.get((s.slide, s.shape_id)):
                    v = scope[key]
                    out[s.id] = {"status": "filled" if v != "TBC" else "tbc", "value": v,
                                 "facts": yn_facts[key], "rule": f"module:{key}"}
                elif scope[key] == "N":
                    out[s.id] = {"status": "filled", "value": "n/a", "facts": yn_facts[key],
                                 "rule": f"module-na:{key}"}
                continue
            if s.slide in plan.module_slides and ph == "y n":
                key = plan.module_slides[s.slide]
                v = scope[key]
                out[s.id] = {"status": "filled" if v != "TBC" else "tbc", "value": v,
                             "facts": yn_facts[key], "rule": f"module:{key}"}
    return out


# ═══════════════════════════════════════════════════════════════════════════════
# Fills
# ═══════════════════════════════════════════════════════════════════════════════

FILL_SYSTEM = (
    "You are a senior SAP SuccessFactors data migration lead at Accenture writing a "
    "client-ready Data Migration Strategy deck. You fill template placeholders using "
    "only the verified project facts you are given. You never invent."
)


def _facts_block(facts: List[Dict[str, Any]]) -> str:
    return "\n".join(f"{f['id']} [{f['topic']}] {f['value']}  ({f['basis']}; {f['source']}; "
                     f"quote: \"{f['quote'][:160]}\")" for f in facts)


def _conflicts_block(conflicts: List[Dict[str, Any]], numbered: bool = False) -> str:
    return "\n".join((f"- C{i}" if numbered else "-")
                     + f" {c['topic']}: {c['detail']} ({'; '.join(c['sources'])})"
                     for i, c in enumerate(conflicts, 1)) or "(none)"


def _slot_line(s: Slot, previous: Optional[Dict[str, Any]] = None) -> str:
    line = (f"{s.id} | slide '{s.title[:60]}' | {s.where} | {s.placeholder} | "
            f"max {s.max_chars}" + (f" | options: {' / '.join(s.options)}" if s.options else ""))
    if previous and previous.get("value"):
        line += f" | previous: \"{previous['value'][:160]}\""
    return line


FILL_RULES = (
    "HOW TO FILL\n"
    "- status \"filled\": write the content from the facts and list every fact id you "
    "used in \"facts\". Client-ready wording: specific, concise, no filler, no markdown, "
    "no square brackets. Carry the detail the facts give — names, numbers, countries, "
    "owners, systems — instead of generic statements.\n"
    "- Never add a number, date, name, country, system or tool that is not in the facts "
    "you cite. Code checks this and blanks any slot that breaks it.\n"
    "- max is a hard limit in characters.\n"
    "- status \"default\": only when the facts are silent AND the slot lists options; "
    "value must be one of those options (or two of them joined with ' / '). It is shown "
    "as an assumption for the client to confirm.\n"
    "- status \"tbc\": the facts are silent and no option fits. value is \"TBC\" when max "
    f"is under {LONG_TEXT}; otherwise \"To be confirmed: <the decision or input needed>\" "
    "within max.\n"
    "- Owner cells: a role or party named in the facts (e.g. who loads, who validates). "
    "Do not guess an owner.\n"
    "- Long boxes (max 120 or more): a complete statement that covers everything the "
    "placeholder asks for, using all the relevant facts.\n"
    "- Where facts conflict (see CONFLICTS), do not pick a side; say it is to be "
    "confirmed and name both positions if space allows.\n"
    "- Mapping example rows: real fields only when a fact names them; otherwise tbc.\n"
    "- Where a slot shows a previous value, keep it unless the facts or the request "
    "require a change.\n"
)


def fill_prompt(slots: List[Slot], facts, conflicts, guidance: str, user_prompt: str,
                previous: Optional[Dict[str, Dict[str, Any]]] = None, retry_note: str = "") -> str:
    previous = previous or {}
    return (
        "TASK\n"
        "Fill each SLOT of this project's Data Migration Strategy deck. Return ONLY one "
        "JSON object — no prose, no markdown.\n\n"
        + (f"CORRECTIONS — these slots broke a rule last time; fix them\n{retry_note}\n\n"
           if retry_note else "")
        + "PROJECT FACTS (each checked against the source documents — the ONLY source of "
        "project-specific content)\n" + _facts_block(facts) + "\n\n"
        "CONFLICTS (unresolved)\n" + _conflicts_block(conflicts) + "\n\n"
        + (f"HOUSE GUIDANCE (admin)\n{guidance[:2000]}\n\n" if guidance.strip() else "")
        + (f"USER REQUEST\n{user_prompt[:1500]}\n\n" if user_prompt.strip() else "")
        + FILL_RULES + "\n"
        "SLOTS (id | slide | where | placeholder | max | options | previous)\n"
        + "\n".join(_slot_line(s, previous.get(s.id)) for s in slots) + "\n\n"
        'JSON: {"fills":[{"slot":"<id>","status":"filled|default|tbc","value":"...",'
        '"facts":["F01"]}]}'
    )


def refine_prompt(slots: List[Slot], fills: Dict[str, Dict[str, Any]], facts, conflicts,
                  change_text: str, guidance: str, retry_note: str = "") -> str:
    current = "\n".join(
        _slot_line(s) + f" | current [{fills[s.id]['status']}]: \"{fills[s.id]['value']}\""
        + (f" | facts {','.join(fills[s.id].get('facts') or [])}" if fills[s.id].get("facts") else "")
        for s in slots if s.id in fills)
    return (
        "TASK\n"
        "This is a revision (Delta Update) of an existing Data Migration Strategy deck. "
        "Apply the CHANGE REQUEST. The project facts are locked: they are the meaning of "
        "the deck and must stay true. Return ONLY one JSON object.\n\n"
        + (f"CORRECTIONS — fix these\n{retry_note}\n\n" if retry_note else "")
        + f"CHANGE REQUEST (from the user)\n{change_text[:3000]}\n\n"
        "PROJECT FACTS (locked)\n" + _facts_block(facts) + "\n\n"
        "CONFLICTS (unresolved)\n" + _conflicts_block(conflicts, numbered=True) + "\n\n"
        + (f"HOUSE GUIDANCE (admin)\n{guidance[:2000]}\n\n" if guidance.strip() else "")
        + "RULES\n"
        "- Return ONLY the slots you change, each with its complete new value. Every slot "
        "you do not return stays exactly as it is.\n"
        "- When you reword a slot, keep every point it marks as to be confirmed, unless the "
        "change request settles that point.\n"
        "- Better wording or more detail: use only the locked facts, and cite them.\n"
        "- If the change request states a new or corrected fact, record it: \"fact_updates\" "
        "to correct an existing fact (give its id), \"new_facts\" for a new one — each with "
        "\"quote\" copied VERBATIM from the change request. Then update every slot that "
        "cites a fact you corrected.\n"
        "- If the change request settles a listed conflict, record the answer as a fact and "
        "put the conflict id in \"resolved_conflicts\".\n"
        "- Never change a fact the change request does not state.\n\n"
        + FILL_RULES + "\n"
        "CURRENT SLOTS (id | slide | where | placeholder | max | options | current value)\n"
        + current + "\n\n"
        'JSON: {"fact_updates":[{"id":"F07","value":"...","quote":"..."}],'
        '"new_facts":[{"topic":"...","value":"...","quote":"..."}],"resolved_conflicts":["C1"],'
        '"fills":[{"slot":"<id>","status":"filled|default|tbc","value":"...","facts":["F01"]}]}'
    )


def tbc_value(s: Slot) -> str:
    if s.max_chars < LONG_TEXT:
        return "TBC"
    what = re.sub(r"\s+", " ", s.placeholder.strip("[] ").lower())
    return f"To be confirmed: {what}"[:s.max_chars]


def check_fill(s: Slot, f: Dict[str, Any], facts_by_id: Dict[str, Dict[str, Any]],
               corpus_countries: set) -> Tuple[Optional[Dict[str, Any]], str, bool]:
    """(clean fill or None, problem, accuracy_problem)."""
    status = str(f.get("status") or "").lower().strip()
    value = _clean_value(f.get("value"))
    ids = [str(i).strip() for i in (f.get("facts") or []) if str(i).strip()]
    if status not in ("filled", "default", "tbc"):
        return None, f"status must be filled, default or tbc (got '{status}')", True
    if not value:
        return None, "empty value", True
    if "[" in value or "]" in value:
        return None, "value contains square brackets", True
    if status == "tbc":
        if not re.match(r"(tbc\b|to be confirmed)", value, re.I):
            return None, "a tbc value must start with 'TBC' or 'To be confirmed'", True
        return {"status": "tbc", "value": value[:max(s.max_chars, 3)], "facts": []}, "", False
    if status == "default":
        opts = {_norm(o) for o in s.options}
        parts = [_norm(p) for p in re.split(r"\s*/\s*", value) if p.strip()]
        if not opts or not parts or not all(p in opts for p in parts):
            return None, ("'default' needs one of this slot's options: "
                          + (" / ".join(s.options) or "(none — use tbc)")), True
        return {"status": "default", "value": _sentence_case(value), "facts": []}, "", False
    # filled
    unknown = [i for i in ids if i not in facts_by_id]
    if not ids or unknown:
        return None, ("cite the fact ids you used" if not ids
                      else f"unknown fact ids {', '.join(unknown[:4])}"), True
    if s.options and _norm(s.placeholder) == "y n" and value.upper() not in ("Y", "N"):
        return None, "value must be Y or N", True
    cited = " ".join(facts_by_id[i]["value"] + " " + facts_by_id[i]["quote"] for i in ids)
    allowed_nums = _numbers(cited) | _numbers(s.title) | _numbers(s.where) | _numbers(s.placeholder)
    extra = sorted(_numbers(value) - allowed_nums)
    if extra:
        return None, f"number(s) {', '.join(extra[:4])} are not in the cited facts", True
    extra_c = sorted(_countries(value) - _countries(cited) - corpus_countries)
    if extra_c:
        return None, f"country {', '.join(extra_c[:3])} is not in the facts", True
    clean = {"status": "filled", "value": value, "facts": ids}
    if len(value) <= LONG_TEXT and _OPEN_WORDS.search(value):
        clean["open"] = True
    if len(value) > int(s.max_chars * 1.15) + 2:
        return clean, f"too long ({len(value)} characters, max {s.max_chars})", False
    return clean, "", False


async def _call(prompt: str, system: str, stage: str, model: str) -> Dict[str, Any]:
    from llm_client import complete, usage_scope
    with usage_scope(f"dm-strategy/{stage}"):
        raw = await complete(prompt, system=system, model=model)
    try:
        return _parse_json(raw)
    except Exception:
        with usage_scope(f"dm-strategy/{stage}-json"):
            raw = await complete(prompt + "\n\nYour previous reply was not valid JSON. "
                                 "Return ONLY the JSON object.", system=system, model=model)
        return _parse_json(raw)


def _batches(slots: List[Slot], n: int) -> List[List[Slot]]:
    if len(slots) <= 60 or n <= 1:
        return [slots] if slots else []
    target = (len(slots) + n - 1) // n
    out, cur, cur_slide = [], [], None
    for s in slots:
        if len(cur) >= target and s.slide != cur_slide:
            out.append(cur)
            cur = []
        cur.append(s)
        cur_slide = s.slide
    if cur:
        out.append(cur)
    return out


def _corpus_countries(facts: List[Dict[str, Any]]) -> set:
    return _countries(" ".join(f["value"] + " " + f["quote"] for f in facts))


def validate_fills(slots: List[Slot], replies: Dict[str, Dict[str, Any]], facts
                   ) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, str], Dict[str, str]]:
    """Returns (good fills, accuracy problems, length warnings)."""
    by_id = {f["id"]: f for f in facts}
    cc = _corpus_countries(facts)
    good, problems, long_ = {}, {}, {}
    for s in slots:
        f = replies.get(s.id)
        if f is None:
            problems[s.id] = "missing — every slot must be returned"
            continue
        clean, why, accuracy = check_fill(s, f, by_id, cc)
        if clean is None:
            problems[s.id] = why
            continue
        good[s.id] = clean
        if why and not accuracy:
            long_[s.id] = why
    return good, problems, long_


def _replies(data: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    return {str(f.get("slot")): f for f in (data.get("fills") or [])
            if isinstance(f, dict) and f.get("slot")}


async def fill_slots(slots: List[Slot], facts, conflicts, guidance: str, user_prompt: str,
                     model: str, previous: Optional[Dict[str, Dict[str, Any]]] = None
                     ) -> Tuple[Dict[str, Dict[str, Any]], List[str]]:
    """Claude fills the slots in parallel batches; code checks every value; slots that
    break a rule get one corrected retry, then fall back to to-be-confirmed."""
    if not slots:
        return {}, []
    batches = _batches(slots, FILL_BATCH_SLIDES)
    results = await asyncio.gather(*[
        _call(fill_prompt(b, facts, conflicts, guidance, user_prompt, previous), FILL_SYSTEM,
              f"fill-{i + 1}", model) for i, b in enumerate(batches)])
    replies: Dict[str, Dict[str, Any]] = {}
    for r in results:
        replies.update(_replies(r))
    return await _check_and_retry(slots, replies, facts, conflicts, guidance, user_prompt, model,
                                  previous)


async def _check_and_retry(slots, replies, facts, conflicts, guidance, user_prompt, model,
                           previous=None):
    good, problems, long_ = validate_fills(slots, replies, facts)
    redo = {**problems, **long_}
    warnings: List[str] = []
    if redo:
        retry_slots = [s for s in slots if s.id in redo]
        note = "\n".join(f"- {sid}: {why}" for sid, why in redo.items())
        data = await _call(fill_prompt(retry_slots, facts, conflicts, guidance, user_prompt,
                                       previous, retry_note=note),
                           FILL_SYSTEM, "fill-retry", model)
        g2, p2, l2 = validate_fills(retry_slots, _replies(data), facts)
        for sid in redo:
            if sid in g2:
                good[sid] = g2[sid]
        for s in retry_slots:
            if s.id in p2 and s.id not in good:
                good[s.id] = {"status": "tbc", "value": tbc_value(s), "facts": [],
                              "unverified": p2[s.id]}
                warnings.append(f"{s.id}: set to be confirmed — {p2[s.id]}")
            elif s.id in l2:
                warnings.append(f"{s.id}: text may overflow its box — {l2[s.id]}")
    return good, warnings


# ═══════════════════════════════════════════════════════════════════════════════
# Deck building
# ═══════════════════════════════════════════════════════════════════════════════

def _rgb(run) -> Optional[str]:
    try:
        if run.font.color is not None and run.font.color.type is not None:
            return str(run.font.color.rgb)
    except Exception:
        return None
    return None


def _normal_colour(container_runs, slide) -> str:
    """The colour a confirmed value takes: the surrounding text's colour when the
    value sits among baseline wording; otherwise the template's body colour — white
    on its dark layout, never the title's colour."""
    from collections import Counter
    c = Counter(col for col in (_rgb(r) for r in container_runs if r.text.strip())
                if col and col.upper() != PURPLE)
    if c:
        return c.most_common(1)[0][0]
    if "DARK" in (slide.slide_layout.name or "").upper():
        return "FFFFFF"
    return BODY


def _replace_span(para, start: int, end: int, value: str):
    """Put `value` where the placeholder was, in its own run, so formatting changes
    touch only the value and never the baseline wording around it."""
    from pptx.text.text import _Run
    target, pos = None, 0
    for r in list(para.runs):
        t = r.text
        a, b = pos, pos + len(t)
        pos = b
        if b <= start or a >= end:
            continue
        s0, e0 = max(start, a) - a, min(end, b) - a
        if target is None:
            pre, post = t[:s0], t[e0:]
            v_el = r._r
            if pre:
                v_el = copy.deepcopy(r._r)
                r._r.addnext(v_el)
                r.text = pre
            target = _Run(v_el, para)
            target.text = value
            if post:
                p_el = copy.deepcopy(v_el)
                v_el.addnext(p_el)
                _Run(p_el, para).text = post
        else:
            rest = t[:s0] + t[e0:]
            if rest:
                r.text = rest
            else:
                r._r.getparent().remove(r._r)
    return target


def _shape_index(slide) -> Dict[int, Any]:
    return {sh.shape_id: sh for sh in _walk(slide.shapes)}


def _dashed_behind(sh, shapes) -> Optional[Any]:
    if sh.left is None:
        return None
    cx, cy = sh.left + sh.width // 2, sh.top + sh.height // 2
    for o in shapes:
        if o is sh or o.left is None:
            continue
        dash = o._element.xpath("./p:spPr/a:ln/a:prstDash/@val")
        col = o._element.xpath("./p:spPr/a:ln/a:solidFill/a:srgbClr/@val")
        if dash and dash[0] != "solid" and col and col[0].upper() == PURPLE:
            if o.left <= cx <= o.left + o.width and o.top <= cy <= o.top + o.height:
                return o
    return None


def _calm_band(o, dark: bool = False) -> None:
    """A confirmed box loses its 'replace me' styling: solid neutral band instead of
    the dashed purple one (a dark band on the dark cover, where the text is white)."""
    line, fill = ("595959", "1A1A1A") if dark else (BAND_LINE, BAND_FILL)
    for el in o._element.xpath("./p:spPr/a:ln/a:prstDash"):
        el.set("val", "solid")
    for el in o._element.xpath("./p:spPr/a:ln/a:solidFill/a:srgbClr"):
        el.set("val", line)
    for el in o._element.xpath("./p:spPr/a:solidFill/a:srgbClr"):
        el.set("val", fill)


def _cell_fill(cell) -> Optional[str]:
    v = cell._tc.xpath("./a:tcPr/a:solidFill/a:srgbClr/@val")
    return v[0].upper() if v else None


def apply_fills(prs, slots: List[Slot], fills: Dict[str, Dict[str, Any]]) -> None:
    from pptx.dml.color import RGBColor
    by_para: Dict[Tuple, List[Slot]] = {}
    for s in slots:
        if s.id in fills:
            by_para.setdefault((s.slide, s.shape_id, s.row, s.col, s.para), []).append(s)
    confirmed_by_shape: Dict[Tuple[int, int], List[bool]] = {}
    for (si, shape_id, row, col, pi), group in by_para.items():
        slide = prs.slides[si - 1]
        sh = _shape_index(slide).get(shape_id)
        if sh is None:
            continue
        if row >= 0:
            cell = sh.table.cell(row, col)
            para = cell.text_frame.paragraphs[pi]
            table_runs = [r for rr in list(sh.table.rows)[1:] for c in rr.cells
                          for p in c.text_frame.paragraphs for r in p.runs]
            colour = _normal_colour(table_runs, slide)
        else:
            cell = None
            para = sh.text_frame.paragraphs[pi]
            own = [r for p in sh.text_frame.paragraphs for r in p.runs]
            colour = _normal_colour(own, slide)
        all_confirmed = True
        for s in sorted(group, key=lambda x: -x.start):
            f = fills[s.id]
            run = _replace_span(para, s.start, s.end, f["value"])
            confirmed = f["status"] == "filled" and not f.get("open")
            all_confirmed &= confirmed
            if run is not None and confirmed:
                run.font.color.rgb = RGBColor.from_string(colour)
                if not (s.whole and s.font_pt >= 16):
                    run.font.bold = None
        if cell is not None and all_confirmed and _cell_fill(cell) == LILAC:
            row_obj = sh.table.rows[row]
            base = next((c for c in (_cell_fill(x) for x in row_obj.cells)
                         if c and c != LILAC), "FFFFFF")
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(base)
        if row < 0:
            confirmed_by_shape.setdefault((si, shape_id), []).append(all_confirmed)
    for (si, shape_id), flags in confirmed_by_shape.items():
        if all(flags):
            slide = prs.slides[si - 1]
            shapes = list(_walk(slide.shapes))
            sh = _shape_index(slide).get(shape_id)
            band = _dashed_behind(sh, shapes) if sh is not None else None
            if band is not None:
                _calm_band(band, dark="DARK" in (slide.slide_layout.name or "").upper())


def _replace_exact_text(slide, old_start: str, new: str) -> bool:
    for sh in _walk(slide.shapes):
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            if p.runs and _para_text(p).strip().lower().startswith(old_start.lower()):
                p.runs[0].text = new
                for r in p.runs[1:]:
                    r.text = ""
                return True
    return False


def adjust_baseline(prs, plan: DeckPlan, facts, open_items: int) -> None:
    """The few black-text lines that state scope rather than method: the agenda's
    module list and mock list, and the cover's 'template' wording."""
    mocks = mock_count(facts)
    kept_modules = [label for key, label, _ in MODULES
                    if any(plan.module_slides.get(si) == key for si in plan.keep)]
    # The content layout's footer calls the deck a generic template.
    who = (_fact_values(facts, "client_name") or _fact_values(facts, "program_name") or [""])[0]
    footer = "  |  ".join(x for x in ("Data Migration Strategy", who[:60],
                                       "Purple text = to be confirmed" if open_items else "") if x)
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            for sh in layout.shapes:
                if sh.has_text_frame and sh.text_frame.text.startswith(
                        "Generic Data Migration Strategy Template"):
                    p = sh.text_frame.paragraphs[0]
                    if p.runs:
                        p.runs[0].text = footer
                        for r in p.runs[1:]:
                            r.text = ""
    for si in plan.keep:
        slide = prs.slides[si - 1]
        if kept_modules:
            _replace_exact_text(slide, "EC, RCM, Time Off, Payroll", ", ".join(kept_modules))
        if mocks in (1, 2):
            seq = ", ".join([f"Mock {i}" for i in range(1, mocks + 1)] + ["cutover"])
            _replace_exact_text(slide, "Mock 1, Mock 2, Mock 3 / dress rehearsal, cutover", seq)
            # The cycle diagram and timeline name a third mock; keep the dress rehearsal.
            _replace_exact_text(slide, "Mock 3 / Dress rehearsal", "Dress rehearsal")
            _replace_exact_text(slide, "Mock 3 / DR", "Dress rehearsal")
        if si == 1:
            _replace_exact_text(slide, "Generic reusable template", "Draft for review")
            _replace_exact_text(
                slide, "Text highlighted in purple",
                (f"Items in purple are still to be confirmed or are assumptions "
                 f"({open_items})." if open_items else ""))


def drop_rows(prs, plan: DeckPlan) -> None:
    for (si, shape_id), rows in plan.drop_rows.items():
        sh = _shape_index(prs.slides[si - 1]).get(shape_id)
        if sh is None:
            continue
        tbl = sh.table._tbl
        trs = tbl.tr_lst
        for ri in sorted(rows, reverse=True):
            h = trs[ri].h
            tbl.remove(trs[ri])
            try:
                sh.height = max(0, sh.height - int(h))
            except Exception:
                pass


def drop_slides(prs, keep: List[int]) -> None:
    lst = prs.slides._sldIdLst
    ids = list(lst)
    for i in range(len(ids), 0, -1):
        if i not in keep:
            prs.part.drop_rel(ids[i - 1].rId)
            lst.remove(ids[i - 1])
    for n, slide in enumerate(prs.slides, 1):
        for sh in _walk(slide.shapes):
            if sh.has_text_frame:
                for t in sh._element.xpath('.//a:fld[@type="slidenum"]/a:t'):
                    t.text = str(n)


def slide_notes(si: int, slots: List[Slot], fills, facts_by_id, plan: DeckPlan, conflicts,
                extra_modules: List[str], footer: str) -> str:
    mine = [s for s in slots if s.slide == si and s.id in fills]
    cited = sorted({i for s in mine for i in fills[s.id].get("facts") or []
                    if i in facts_by_id})
    lines: List[str] = []
    if cited:
        lines.append("Sources for this slide")
        for i in cited:
            f = facts_by_id[i]
            lines.append(f"• {i}: {f['value'][:120]} ({f['source']}"
                         + (", derived" if f["basis"] == "derived" else "") + ")")
    assumed = [s for s in mine if fills[s.id]["status"] == "default"]
    if assumed:
        lines.append("Assumed from the template's options — confirm with the client")
        lines += [f"• {s.where[:90]}: {fills[s.id]['value']}" for s in assumed]
    partial = [s for s in mine if fills[s.id]["status"] == "filled" and fills[s.id].get("open")]
    if partial:
        lines.append("Stated in the inputs but still open — confirm")
        lines += [f"• {s.where[:90]}: {fills[s.id]['value']}" for s in partial]
    open_ = [s for s in mine if fills[s.id]["status"] == "tbc"]
    if open_:
        lines.append("To be confirmed — the inputs do not say")
        lines += [f"• {s.where[:90]} ({s.placeholder})" for s in open_[:25]]
    review = list(plan.review.get(si, []))
    if extra_modules:
        review.append("Also in data-migration scope, with no slide in this template: "
                      + ", ".join(extra_modules) + ".")
    if review:
        lines.append("Review before circulation")
        lines += [f"• {r}" for r in review]
    if conflicts:
        lines.append("Conflicts between the source documents (not resolved)")
        lines += [f"• {c['detail']} ({'; '.join(c['sources'])})" for c in conflicts]
    lines.append(footer)
    return "\n".join(lines)


def check_deck(path: str, expected_slides: int) -> List[str]:
    from pptx import Presentation
    prs = Presentation(path)
    problems = []
    if len(prs.slides) != expected_slides:
        problems.append(f"{len(prs.slides)} slides, expected {expected_slides}")
    for n, slide in enumerate(prs.slides, 1):
        left = BRACKET_RE.findall(_slide_text(slide))
        if left:
            problems.append(f"slide {n} still has placeholders: {', '.join(left[:3])}")
    return problems


# ═══════════════════════════════════════════════════════════════════════════════
# Records (facts by input fingerprint; one record per generated deck)
# ═══════════════════════════════════════════════════════════════════════════════

def _store() -> str:
    from paths import STORAGE
    d = os.path.join(str(STORAGE), "dm_strategy")
    for sub in ("facts", "docs"):
        os.makedirs(os.path.join(d, sub), exist_ok=True)
    return d


def fingerprint(inputs: List[Dict[str, str]]) -> str:
    h = hashlib.sha256(ENGINE_VERSION.encode())
    for p in sorted(inputs, key=lambda x: x["name"].lower()):
        h.update(b"\0" + p["name"].lower().encode("utf-8", "ignore") + b"\0")
        h.update(_norm(p["text"]).encode("utf-8", "ignore"))
    return h.hexdigest()[:32]


def _read_json(path: str) -> Optional[Dict[str, Any]]:
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return None


def _write_json(path: str, data: Dict[str, Any]) -> None:
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def load_facts(fp: str) -> Optional[Dict[str, Any]]:
    return _read_json(os.path.join(_store(), "facts", f"{fp}.json"))


def save_facts(fp: str, record: Dict[str, Any]) -> None:
    _write_json(os.path.join(_store(), "facts", f"{fp}.json"), record)


def load_doc_record(file_name: str) -> Optional[Dict[str, Any]]:
    return _read_json(os.path.join(_store(), "docs", f"{os.path.basename(file_name or '')}.json"))


def save_doc_record(file_name: str, record: Dict[str, Any]) -> None:
    _write_json(os.path.join(_store(), "docs", f"{os.path.basename(file_name)}.json"), record)


def facts_diff(old: List[Dict[str, Any]], new: List[Dict[str, Any]]) -> List[str]:
    def keyset(fs):
        return {(f["topic"], _norm(f["value"])): f for f in fs}
    a, b = keyset(old), keyset(new)
    out = [f"added: [{f['topic']}] {f['value'][:90]}" for k, f in b.items() if k not in a]
    out += [f"no longer stated: [{f['topic']}] {f['value'][:90]}" for k, f in a.items() if k not in b]
    return out


# ═══════════════════════════════════════════════════════════════════════════════
# Orchestration
# ═══════════════════════════════════════════════════════════════════════════════

def _emit(event: str, **kw) -> None:
    try:
        import runlog
        runlog.emit(event, **kw)
    except Exception:
        pass


async def extract_facts(inputs, guidance: str, model: str):
    data = await _call(facts_prompt(inputs, guidance), FACTS_SYSTEM, "facts", model)
    facts, conflicts, rejected, kinds = validate_facts(data, inputs)
    total = len(facts) + len(rejected)
    if rejected and (not facts or len(rejected) > 0.3 * total):
        note = ("Quotes must be copied character for character from the file. These were "
                "not found:\n" + "\n".join(f"- {r}" for r in rejected[:25]))
        data = await _call(facts_prompt(inputs, guidance, retry_note=note), FACTS_SYSTEM,
                           "facts-retry", model)
        facts, conflicts, rejected, kinds = validate_facts(data, inputs)
    return facts, conflicts, rejected, kinds


def _apply_fact_changes(facts, data, change_text: str, version: int
                        ) -> Tuple[List[Dict[str, Any]], List[str], set]:
    """Corrections and new facts from the user's change note. Each must quote the note
    verbatim — the note is the source, recorded as 'User note (vN)'."""
    note_n = _norm(change_text)
    by_id = {f["id"]: f for f in facts}
    changed, log = set(), []
    for u in data.get("fact_updates") or []:
        if not isinstance(u, dict):
            continue
        fid, value, quote = str(u.get("id") or ""), _clean_value(u.get("value")), _clean_value(u.get("quote"))
        if fid in by_id and value and quote and len(_norm(quote)) >= 4 and _norm(quote) in note_n:
            old = by_id[fid]["value"]
            by_id[fid].update(value=value, quote=quote, source=f"User note (v{version})",
                              basis="stated", file="user note")
            changed.add(fid)
            log.append(f"corrected {fid} [{by_id[fid]['topic']}]: '{old[:60]}' -> '{value[:60]}'")
    nums = [int(f["id"][1:]) for f in facts if f["id"][1:].isdigit()]
    nxt = (max(nums) if nums else 0) + 1
    for n in data.get("new_facts") or []:
        if not isinstance(n, dict):
            continue
        value, quote = _clean_value(n.get("value")), _clean_value(n.get("quote"))
        if value and quote and len(_norm(quote)) >= 4 and _norm(quote) in note_n:
            topic = _valid_topic(n.get("topic", ""))
            if topic.startswith("module:"):
                value = value.upper()[:1]
                if value not in ("Y", "N"):
                    continue
            fid = f"F{nxt:03d}"
            nxt += 1
            facts.append({"id": fid, "topic": topic, "value": value, "quote": quote,
                          "source": f"User note (v{version})", "basis": "stated",
                          "file": "user note"})
            changed.add(fid)
            log.append(f"added {fid} [{topic}]: {value[:80]}")
    return facts, log, changed


def _settle_conflicts(conflicts, data, note_recorded: bool):
    """A conflict leaves the list only when the change note itself was recorded as a fact."""
    ids = {str(x).strip().upper() for x in (data.get("resolved_conflicts") or [])}
    if not note_recorded or not ids:
        return conflicts, []
    keep, settled = [], []
    for i, c in enumerate(conflicts, 1):
        (settled if f"C{i}" in ids else keep).append(c)
    return keep, settled


async def generate(*, reference_path: str, inputs: List[Dict[str, str]], out_path: str,
                   admin_prompt: str = "", user_prompt: str = "", version: int = 1,
                   delta_file_name: Optional[str] = None, change_text: str = "",
                   model: Optional[str] = None) -> Dict[str, Any]:
    """Build the deck at out_path. Returns a summary; raises DmRefused with a reason."""
    from pptx import Presentation
    model = model or MODEL
    today = datetime.now().strftime("%d %b %Y")
    inputs = sorted([p for p in (inputs or []) if (p.get("text") or "").strip()],
                    key=lambda p: p["name"].lower())
    ref_hash = _hash_file(reference_path)
    prs = Presentation(reference_path)
    n_ref = len(prs.slides)
    slots = inventory(prs)
    if not slots:
        raise DmRefused(422, (
            "The reference attached for the Data Migration Strategy has no [BRACKETED] "
            "placeholders, so there is nothing to fill. Attach the Data Migration Strategy "
            "template under Admin — Template Config (Adhoc) → Data Migration Strategy."))

    prev = load_doc_record(delta_file_name) if delta_file_name else None
    if delta_file_name and prev is None and not inputs:
        raise DmRefused(422, (
            f"The selected version '{delta_file_name}' was not produced by the Data Migration "
            f"Strategy agent, so its facts are not on record and it cannot be revised.\n\n"
            f"Attach the SOW and SP51 under Adhoc Generate → 02 Input File, then run a New "
            f"Generation."))
    if not delta_file_name and not inputs:
        raise DmRefused(400, (
            "No input file is attached, so the Data Migration Strategy cannot be built. Its "
            "content — scope, modules, countries, responsibilities, mock cycles and "
            "assumptions — comes from the source documents, and a deck written without them "
            "would be invented.\n\nAttach the SOW and SP51 under Adhoc Generate → 02 Input "
            "File, then generate again."))

    fp = fingerprint(inputs) if inputs else (prev or {}).get("fingerprint", "")
    fact_log: List[str] = []
    rejected: List[str] = []
    kinds: Dict[str, str] = {}
    changed_facts: set = set()
    mode = "new"
    same_template = prev is not None and prev.get("ref_hash") == ref_hash
    if prev is not None and same_template and (not inputs or fp == prev.get("fingerprint")):
        facts, conflicts = prev["facts"], prev.get("conflicts", [])
        kinds = prev.get("kinds", {})
        facts_origin = f"locked from {delta_file_name}"
        mode = "refine"
    elif prev is not None and not inputs:
        # Same facts, but the reference template has changed since that version, so
        # its values cannot be carried slot for slot: the deck is re-filled from them.
        facts, conflicts = prev["facts"], prev.get("conflicts", [])
        kinds = prev.get("kinds", {})
        facts_origin = f"locked from {delta_file_name}"
        mode = "delta-new-template"
    else:
        stored = load_facts(fp) if fp else None
        if stored and stored.get("engine") == ENGINE_VERSION:
            facts, conflicts = stored["facts"], stored.get("conflicts", [])
            kinds = stored.get("kinds", {})
            facts_origin = "reused (same inputs as an earlier run)"
        else:
            facts, conflicts, rejected, kinds = await extract_facts(inputs, admin_prompt, model)
            if not facts:
                raise DmRefused(422, (
                    "No data-migration facts could be verified in the attached files, so the "
                    "deck was not built. Every fact must quote its source, and none of the "
                    "quotes could be found.\n\nCheck that the SOW and SP51 are attached and "
                    "readable (not scanned images), then generate again."))
            save_facts(fp, {"engine": ENGINE_VERSION, "fingerprint": fp, "facts": facts,
                            "conflicts": conflicts, "kinds": kinds, "model": model,
                            "files": [p["name"] for p in inputs],
                            "created": datetime.now().isoformat(timespec="seconds")})
            facts_origin = "extracted"
        if prev is not None:
            mode = "delta-new-inputs"
            fact_log = facts_diff(prev["facts"], facts)
    _emit("dm_facts", origin=facts_origin, facts=len(facts), conflicts=len(conflicts),
          rejected=len(rejected), mode=mode)

    # ── Fills ────────────────────────────────────────────────────────────────
    prev_fills = (prev or {}).get("fills", {}) if same_template else {}
    if mode not in ("new", "refine") and (change_text or "").strip():
        # New inputs or a new template: the change request travels with the request
        # to every fill call, since there is no slot-by-slot revision to make.
        user_prompt = (user_prompt + "\n\nCHANGE REQUESTED FOR THIS VERSION:\n"
                       + change_text.strip())
    fills: Dict[str, Dict[str, Any]] = {}
    warnings: List[str] = []
    reworded: List[str] = []

    if mode == "refine":
        plan = plan_deck(prs, facts)
        det = deterministic_values(slots, prs, facts, plan, version, today)
        model_slots = [s for s in slots if s.slide in plan.keep and s.id not in det]
        fills = {s.id: prev_fills[s.id] for s in model_slots if s.id in prev_fills}
        request = (change_text or "").strip() or (
            "Improve the wording and the level of detail throughout, using the locked facts. "
            "Keep every fact as it is.")
        data = await _call(refine_prompt([s for s in model_slots if s.id in fills], fills,
                                         facts, conflicts, request, admin_prompt),
                           FILL_SYSTEM, "refine", model)
        facts, fact_log, changed_facts = _apply_fact_changes(facts, data, request, version)
        conflicts, settled = _settle_conflicts(conflicts, data, bool(changed_facts))
        fact_log += [f"resolved conflict: {c['detail'][:90]}" for c in settled]
        replies = _replies(data)
        # slots citing a corrected fact must be revisited
        stale = [s for s in model_slots if s.id in fills and s.id not in replies
                 and set(fills[s.id].get("facts") or []) & changed_facts]
        if stale:
            note = "\n".join(f"- {s.id}: cites a fact you corrected; return it updated"
                             for s in stale)
            more = await _call(refine_prompt(stale, fills, facts, conflicts, request,
                                             admin_prompt, retry_note=note),
                               FILL_SYSTEM, "refine-stale", model)
            replies.update(_replies(more))
        touched = [s for s in model_slots if s.id in replies]
        good, w = await _check_and_retry(touched, replies, facts, conflicts, admin_prompt,
                                         user_prompt, model, previous=fills)
        warnings += w
        for sid, f in good.items():
            if fills.get(sid, {}).get("value") != f["value"]:
                reworded.append(sid)
            fills[sid] = f
        plan = plan_deck(prs, facts)              # a corrected fact can change the slides
        det = deterministic_values(slots, prs, facts, plan, version, today)
    else:
        plan = plan_deck(prs, facts)
        det = deterministic_values(slots, prs, facts, plan, version, today)
    model_slots = [s for s in slots if s.slide in plan.keep and s.id not in det]
    missing = [s for s in model_slots if s.id not in fills]
    if missing:
        baseline = {s.id: prev_fills[s.id] for s in missing if s.id in prev_fills}
        got, w = await fill_slots(missing, facts, conflicts, admin_prompt, user_prompt, model,
                                  previous=baseline or None)
        warnings += w
        fills.update(got)
    # A carried-forward value is re-checked against today's facts as well.
    by_id = {f["id"]: f for f in facts}
    cc = _corpus_countries(facts)
    for s in model_slots:
        f = fills.get(s.id)
        if f is None:
            fills[s.id] = {"status": "tbc", "value": tbc_value(s), "facts": []}
            warnings.append(f"{s.id}: no value returned; set to be confirmed")
            continue
        clean, why, accuracy = check_fill(s, f, by_id, cc)
        if clean is None:
            fills[s.id] = {"status": "tbc", "value": tbc_value(s), "facts": [], "unverified": why}
            warnings.append(f"{s.id}: set to be confirmed — {why}")
        else:
            fills[s.id] = {**f, **clean}
    all_fills = {**fills, **det}

    # ── Deck ─────────────────────────────────────────────────────────────────
    kept_slots = [s for s in slots if s.slide in plan.keep and not any(
        s.row in rows for (si, sid), rows in plan.drop_rows.items()
        if si == s.slide and sid == s.shape_id)]
    counts = {"filled": 0, "default": 0, "tbc": 0}
    for s in kept_slots:
        f = all_fills[s.id]
        counts["tbc" if f.get("open") else f["status"]] += 1
    open_items = counts["default"] + counts["tbc"]

    apply_fills(prs, kept_slots, all_fills)
    adjust_baseline(prs, plan, facts, open_items)
    scope = module_scope(facts)
    extra = [lbl for k, lbl in EXTRA_MODULES.items() if scope.get(k) == "Y"]
    facts_by_id = {f["id"]: f for f in facts}
    footer = (f"Generated by ProjectZen — Data Migration Strategy agent ({ENGINE_VERSION}, "
              f"{model}), version {version}, {today}. Facts: {len(facts)} "
              f"({facts_origin}). Inputs: {', '.join(p['name'] for p in inputs) or 'as v' + str(version - 1)}.")
    for si in plan.keep:
        slide = prs.slides[si - 1]
        title = _slide_title(slide).lower()
        overview = "scope confirmation: overview" in title
        show_conflicts = si == 1 or overview or "assumptions, dependencies" in title
        notes = slide_notes(si, kept_slots, all_fills, facts_by_id, plan,
                            conflicts if show_conflicts else [],
                            extra if overview else [], footer)
        slide.notes_slide.notes_text_frame.text = notes
    drop_rows(prs, plan)
    drop_slides(prs, plan.keep)
    prs.save(out_path)

    problems = check_deck(out_path, len(plan.keep))
    if problems:
        try:
            os.unlink(out_path)
        except OSError:
            pass
        raise DmRefused(500, (
            "The Data Migration Strategy deck failed its final check, so it was not saved.\n\n"
            "Problems: " + "; ".join(problems[:5]) + "\n\nGenerate again; if it repeats, "
            "the reference template may have changed — check it under Admin — Template "
            "Config (Adhoc)."))

    record = {
        "engine": ENGINE_VERSION, "model": model, "version": version, "mode": mode,
        "fingerprint": fp, "ref_hash": ref_hash, "facts": facts, "conflicts": conflicts,
        "kinds": kinds, "fills": {k: v for k, v in all_fills.items() if k in
                                  {s.id for s in kept_slots}},
        "keep": plan.keep, "removed": plan.removed, "files": [p["name"] for p in inputs],
        "based_on": delta_file_name, "change": change_text[:2000],
        "created": datetime.now().isoformat(timespec="seconds"),
    }
    summary = {
        "mode": mode, "facts": len(facts), "facts_origin": facts_origin,
        "fact_changes": fact_log, "rejected_facts": len(rejected),
        "conflicts": [c["detail"] for c in conflicts],
        "slides": len(plan.keep), "reference_slides": n_ref,
        "removed": [f"slide {si}: {why}" for si, why in plan.removed],
        "confirmed": counts["filled"], "assumed": counts["default"], "tbc": counts["tbc"],
        "reworded": len(reworded), "warnings": warnings[:20], "model": model,
        "version": version, "extra_modules": extra, "record": record,
    }
    _emit("dm_done", **{k: v for k, v in summary.items() if k != "record"})
    return summary


def finish_record(file_name: str, summary: Dict[str, Any]) -> None:
    """Called by the route once the file name is final."""
    save_doc_record(file_name, summary["record"])


def preview_lines(summary: Dict[str, Any]) -> str:
    s = summary
    lines = [
        f"Data Migration Strategy — version {s['version']} "
        f"({'revision' if s['mode'] != 'new' else 'new generation'})",
        f"Facts: {s['facts']} ({s['facts_origin']})"
        + (f"; {s['rejected_facts']} discarded because their quote was not in the inputs"
           if s["rejected_facts"] else ""),
        f"Slides: {s['slides']} — values confirmed from the inputs: {s['confirmed']}, "
        f"assumed (purple, confirm): {s['assumed']}, to be confirmed (purple): {s['tbc']}",
    ]
    if s["mode"] == "refine":
        lines.append(f"Revised slots: {s['reworded']}; every other value carried forward.")
    if s["fact_changes"]:
        lines.append("Fact changes: " + "; ".join(s["fact_changes"][:8]))
    if s["removed"]:
        lines.append("Removed: " + "; ".join(s["removed"]))
    if s["extra_modules"]:
        lines.append("In scope with no template slide (see notes): " + ", ".join(s["extra_modules"]))
    if s["conflicts"]:
        lines.append(f"Conflicts between the sources, listed in the notes: {len(s['conflicts'])}")
    if s["warnings"]:
        lines.append(f"Checks: {len(s['warnings'])} value(s) set to be confirmed or flagged "
                     f"for length — see the speaker notes.")
    lines.append("Speaker notes on every slide list the source of each value.")
    return "\n".join(lines)
