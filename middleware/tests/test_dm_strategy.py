"""
test_dm_strategy.py — the Data Migration Strategy deck agent, with no LLM calls and
without touching the real database.

    python tests/test_dm_strategy.py

Covers:
  1. Scope: the engine applies to node 'dm-strategy' as .pptx and to nothing else.
  2. Inventory: every [BRACKETED] placeholder is a slot, in cells and text boxes,
     with options read from the placeholder itself.
  3. Accuracy — facts: a fact whose quote is not in the inputs is discarded; module
     scope is Y/N; ids are assigned in a fixed order.
  4. Accuracy — fills: a number or country not in the cited facts, an option the
     slot does not offer, or an unmarked to-be-confirmed value is rejected.
  5. Deck: guide and out-of-scope slides removed, extra mock rows/slides removed, no
     placeholder left, confirmed cells lose the lilac fill, open items stay purple,
     confirmed dashed boxes calmed, sources in the speaker notes.
  6. Consistency: the same inputs (in any order) reuse the stored facts — no second
     facts call — so the meaning is identical; only wording is written again.
  7. Refinement (Delta Update): facts stay locked; only the slots the change touches
     change; a fact may change only by quoting the user's note.
  8. Route: refused with a reason without inputs; saved and versioned v1 -> v2.

The reference deck is synthetic (the real template lives in the gitignored REF FILE/).
"""
import os, sys, json, re, base64, tempfile, shutil, asyncio, types, contextlib, copy

HERE = os.path.dirname(os.path.abspath(__file__))
MIDDLEWARE = os.path.dirname(HERE)
ROOT = os.path.dirname(MIDDLEWARE)
REAL_DB = os.path.join(ROOT, "storage", "documents.db")

TMP = tempfile.mkdtemp(prefix="pz-dm-test-")
os.environ["PROJECTZEN_DATA_DIR"] = TMP            # must precede any import of paths
sys.path.insert(0, MIDDLEWARE)

FAILS = []


def check(label, cond, detail=""):
    print(f"  {'PASS' if cond else 'FAIL'}  {label}" + (f"   [{detail}]" if detail and not cond else ""))
    if not cond:
        FAILS.append(label)


# ── Synthetic inputs ─────────────────────────────────────────────────────────────
SOW = ("Statement of Work - Example Corp HR Platform Program\n"
       "1. Scope: SAP SuccessFactors Employee Central and EC Payroll for India and Kenya.\n"
       "Recruiting is out of scope for this engagement.\n"
       "2. Data migration: 2 mock conversions (excluding cutover) for employee master data.\n"
       "Client is responsible for data extraction and cleansing; the supplier loads the data.\n"
       "Population: 3,100 employees.\n")
SP51 = ("--- Slide 1 ---\nExample Corp proposal\n--- Slide 2 ---\n"
        "Estimate assumes 3,400 employees across India and Kenya.\n")

FACTS_REPLY = {
    "sources": [{"file": "sow.txt", "kind": "SOW"}, {"file": "sp51.txt", "kind": "SP51"}],
    "facts": [
        {"topic": "client_name", "value": "Example Corp", "file": "sow.txt",
         "quote": "Example Corp HR Platform Program", "basis": "stated"},
        {"topic": "module:EC", "value": "Y", "file": "sow.txt",
         "quote": "SAP SuccessFactors Employee Central and EC Payroll", "basis": "stated"},
        {"topic": "module:PAYROLL", "value": "yes", "file": "sow.txt",
         "quote": "EC Payroll for India and Kenya", "basis": "stated"},
        {"topic": "module:RCM", "value": "N", "file": "sow.txt",
         "quote": "Recruiting is out of scope for this engagement", "basis": "stated"},
        {"topic": "countries", "value": "India, Kenya", "file": "sow.txt",
         "quote": "EC Payroll for India and Kenya", "basis": "stated"},
        {"topic": "population", "value": "3,100 employees", "file": "sow.txt",
         "quote": "Population: 3,100 employees.", "basis": "stated"},
        {"topic": "mock_cycles", "value": "2", "file": "sow.txt",
         "quote": "2 mock conversions (excluding cutover)", "basis": "stated"},
        {"topic": "responsibility", "value": "Client extracts and cleanses; supplier loads",
         "file": "sow.txt", "quote": "Client is responsible for data extraction and cleansing",
         "basis": "stated"},
        {"topic": "risk", "value": "Invented risk", "file": "sow.txt",
         "quote": "this sentence appears in no input", "basis": "stated"},
        {"topic": "population", "value": "3,400 staff (estimate)", "file": "sp51.txt",
         "quote": "employees across India and Kenya", "basis": "stated"},
        {"topic": "population", "value": "about 5,000 staff", "file": "sp51.txt",
         "quote": "Estimate assumes 3,400 employees", "basis": "stated"},
        {"topic": "mock_cycles", "value": "3", "file": "sow.txt",
         "quote": "2 mock conversions (excluding cutover)", "basis": "derived"},
    ],
    "conflicts": [
        {"topic": "population", "detail": "SOW says 3,100 employees; SP51 assumes 3,400",
         "file_a": "sow.txt", "quote_a": "Population: 3,100 employees.",
         "file_b": "sp51.txt", "quote_b": "Estimate assumes 3,400 employees"},
        {"topic": "other", "detail": "made up", "file_a": "sow.txt", "quote_a": "nowhere at all",
         "file_b": "sp51.txt", "quote_b": "also nowhere"}],
}

# ── Capturing stub transport ─────────────────────────────────────────────────────
CALLS = []
MODE = {"refine_fact_quote": "Mock cycles are 3 per the steering committee decision"}
SLOT_LINE = re.compile(r"^(s\d+-\d+\S*) \| slide '.*?' \| .*? \| (\[[^\]]*\]) \| max (\d+)"
                       r"(?: \| options: ([^|]+?))?(?: \| (?:previous|current).*)?$")


def _fill_for(sid, ph, mx, opts, n):
    if opts:
        return {"slot": sid, "status": "default", "value": opts.split(" / ")[0].strip(), "facts": []}
    if "OWNER" in ph:
        return {"slot": sid, "status": "filled", "value": "Client HR"[:mx], "facts": ["F09"]}
    if "LIST" in ph:
        return {"slot": sid, "status": "filled", "value": "India, Kenya", "facts": ["F05"]}
    if n % 4 == 3:
        return {"slot": sid, "status": "tbc", "value": "TBC" if mx < 40 else "To be confirmed: x",
                "facts": []}
    return {"slot": sid, "status": "filled", "value": "Example Corp"[:mx], "facts": ["F01"]}


async def complete(prompt, system=None, model=None, on_chunk=None, **kw):
    if "SOURCE DOCUMENTS" in prompt:
        CALLS.append("facts")
        return json.dumps(FACTS_REPLY)
    if "CHANGE REQUEST (from the user)" in prompt:
        CALLS.append("refine")
        slots = [SLOT_LINE.match(l) for l in prompt.splitlines()]
        slots = [m for m in slots if m]
        first = slots[0].group(1) if slots else ""
        return json.dumps({
            "fact_updates": [{"id": "F08", "value": "3", "quote": MODE["refine_fact_quote"]},
                             {"id": "F01", "value": "Other Corp", "quote": "not in the note"}],
            "new_facts": [],
            "fills": ([{"slot": first, "status": "filled",
                        "value": "Example Corp, revised wording", "facts": ["F01"]}] if first else []),
        })
    CALLS.append("fill")
    fills = []
    for line in prompt.splitlines():
        m = SLOT_LINE.match(line)
        if m:
            fills.append(_fill_for(m.group(1), m.group(2), int(m.group(3)), m.group(4), len(fills)))
    return json.dumps({"fills": fills})


class Conversation:
    session_id = None
    model = None

    def __init__(self, model=None, **kw):
        self.model = model

    async def __aenter__(self):
        return self

    async def __aexit__(self, *a):
        return None

    async def turn(self, prompt, model=None, on_chunk=None):
        return await complete(prompt, model=model, on_chunk=on_chunk)


@contextlib.contextmanager
def usage_scope(*a, **k):
    yield


class LlmUnavailable(Exception):
    pass


async def _noop(*a, **k):
    return ""


stub = types.ModuleType("llm_client")
stub.complete, stub.Conversation, stub.usage_scope = complete, Conversation, usage_scope
stub.usage_summary = lambda *a, **k: {}
stub.LlmUnavailable = LlmUnavailable
stub.FALLBACK_MODEL = "claude-sonnet-4-6"
stub.ToolSpec = lambda *a, **k: None
stub.run_tool_agent = stub.author_file = stub.preflight = _noop
sys.modules["llm_client"] = stub

import dm_strategy as dm  # noqa: E402


# ── Synthetic reference deck ─────────────────────────────────────────────────────
def make_reference(path: str) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.dml import MSO_LINE_DASH_STYLE

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
    blank = prs.slide_layouts[6]

    def text(slide, x, y, w, h, s, size=12, purple=False):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.text_frame.word_wrap = True
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = s
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor.from_string("A100FF" if purple else "222222")
        r.font.bold = True if purple else None
        return tb

    def title(slide, s):
        text(slide, 0.5, 0.4, 12, 0.6, s, size=28)

    def table(slide, rows, y=1.4):
        shp = slide.shapes.add_table(len(rows), len(rows[0]), Inches(0.5), Inches(y),
                                     Inches(12), Inches(0.4 * len(rows)))
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                cell = shp.table.cell(ri, ci)
                ph = val.startswith("[")
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(
                    "460073" if ri == 0 else ("F3E8FF" if ph else "FFFFFF"))
                para = cell.text_frame.paragraphs[0]
                r = para.add_run()
                r.text = val
                r.font.size = Pt(11)
                r.font.color.rgb = RGBColor.from_string(
                    "FFFFFF" if ri == 0 else ("A100FF" if ph else "222222"))
                if ph:
                    r.font.bold = True
        return shp

    def band(slide, y, s):
        rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.9), Inches(y),
                                      Inches(5.9), Inches(0.65))
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor.from_string("F3E8FF")
        rect.line.color.rgb = RGBColor.from_string("A100FF")
        rect.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        return text(slide, 6.95, y, 5.8, 0.65, s, purple=True)

    s = prs.slides.add_slide(blank)                                       # 1 cover
    title(s, "DATA MIGRATION")
    text(s, 4.5, 3.0, 5, 0.6, "[CLIENT / PROGRAM NAME]", size=18, purple=True)
    text(s, 4.5, 4.0, 5, 0.6, "[VERSION  |  DATE  |  AUTHOR]", size=18, purple=True)
    s = prs.slides.add_slide(blank)                                       # 2 guide
    title(s, "TEMPLATE GUIDE")
    text(s, 0.5, 1.5, 8, 0.5, "How to use this template")
    s = prs.slides.add_slide(blank)                                       # 3 mocks
    title(s, "Mock conversions")
    table(s, [["Cycle", "Environment", "Duration", "Sign-off"],
              ["Mock 1", "[DEV / TEST]", "[X WEEKS]", "[OWNER]"],
              ["Mock 2", "[TEST / QA]", "[X WEEKS]", "[OWNER]"],
              ["Mock 3 / Dress rehearsal", "[PRE-PROD]", "[X WEEKS]", "[OWNER]"],
              ["Production cutover", "[PROD]", "[CUTOVER WINDOW]", "[OWNER]"]])
    band(s, 5.2, "[NUMBER OF MOCKS: 2 / 3 / MORE - AGREED WITH CLIENT]")
    s = prs.slides.add_slide(blank)                                       # 4 overview
    title(s, "Data migration scope confirmation: overview")
    table(s, [["Module", "Covers", "In scope?", "Owner"],
              ["Employee Central (EC)", "Core HR", "[Y / N]", "[OWNER]"],
              ["Recruiting (RCM)", "Requisitions", "[Y / N]", "[OWNER]"],
              ["Payroll", "Master data", "[Y / N]", "[OWNER]"]])
    s = prs.slides.add_slide(blank)                                       # 5 EC
    title(s, "Data migration scope: Employee Central (Core HR)")
    table(s, [["Item", "Confirmation"], ["In scope?", "[Y / N]"],
              ["Countries / entities", "[LIST]"]])
    s = prs.slides.add_slide(blank)                                       # 6 RCM
    title(s, "Data migration scope: Recruiting Management (RCM)")
    table(s, [["Item", "Confirmation"], ["In scope?", "[Y / N]"],
              ["Countries / entities", "[LIST]"]])
    s = prs.slides.add_slide(blank)                                       # 7 Mock 3 KPIs
    title(s, "Data migration: Mock 3 / dress rehearsal outcomes and KPIs")
    table(s, [["KPI", "Target", "Actual"], ["Load success", "[TARGET %]", "[ACTUAL]"]])
    s = prs.slides.add_slide(blank)                                       # 8 wrap-up
    title(s, "Assumptions, dependencies and decisions to close")
    text(s, 0.5, 1.5, 3.7, 0.3, "Decisions to close")
    text(s, 0.5, 1.9, 3.7, 2.0, "[SCOPE AND HISTORY DEPTH]", purple=True)
    prs.save(path)


INPUTS = [{"name": "sow.txt", "ext": "txt", "text": SOW},
          {"name": "sp51.txt", "ext": "txt", "text": SP51}]


# ── 1–4. Units ───────────────────────────────────────────────────────────────────
def run_units(ref):
    from pptx import Presentation
    print("\n1   scope")
    check("applies to dm-strategy .pptx", dm.applies("dm-strategy", "", "pptx"))
    check("...and by template name", dm.applies("", "Data Migration Strategy", "pptx"))
    check("not to .docx", not dm.applies("dm-strategy", "", "docx"))
    check("not to another deck", not dm.applies("gov-matrix", "Governance Matrix", "pptx"))

    print("\n2   inventory")
    slots = dm.inventory(Presentation(ref))
    ids = [s.id for s in slots]
    check("every bracket is a slot (28)", len(slots) == 28, len(slots))
    check("slot ids are unique", len(ids) == len(set(ids)))
    check("same deck -> same ids", ids == [s.id for s in dm.inventory(Presentation(ref))])
    yn = next(s for s in slots if s.placeholder == "[Y / N]")
    check("[Y / N] offers Y and N", yn.options == ["Y", "N"], yn.options)
    xw = next(s for s in slots if s.placeholder == "[X WEEKS]")
    check("[X WEEKS] offers no options", xw.options == [], xw.options)
    check("table slots know their row and column",
          "row 'Mock 1'" in xw.where and "column 'Duration'" in xw.where, xw.where)

    print("\n3   facts (accuracy)")
    facts, conflicts, rejected, _ = dm.validate_facts(copy.deepcopy(FACTS_REPLY), INPUTS)
    vals = {(f["topic"], f["value"]) for f in facts}
    check("a quote that is in no input -> fact discarded",
          ("risk", "Invented risk") not in vals and any("risk" in r for r in rejected), rejected)
    check("module scope normalised to Y", ("module:PAYROLL", "Y") in vals)
    sp = next(f for f in facts if f["value"] == "3,400 staff (estimate)")
    check("a number on the slide but not in the quote -> marked derived",
          sp["basis"] == "derived")
    check("a number in neither the quote nor its slide -> fact discarded",
          ("population", "about 5,000 staff") not in vals
          and any("5000" in r for r in rejected), rejected)
    check("a mock count its quote contradicts -> fact discarded",
          ("mock_cycles", "3") not in vals and dm.mock_count(facts) == 2, rejected)
    check("mock count read from the quote, not the model's reading",
          dm.mock_count([{"topic": "mock_cycles", "value": "3 (incl. cutover)", "basis": "derived",
                          "quote": "2 mock conversions (excluding cutover)"}]) == 2
          and dm.mock_count([{"topic": "mock_detail", "value": "x", "basis": "stated",
                              "quote": "built around 2-mock conversion cycles"}]) == 2)
    check("facts numbered in a fixed order: identity, module scope, then topics",
          [(f["id"], f["topic"]) for f in facts][:3] == [("F01", "client_name"), ("F02", "module:EC"),
                                                         ("F03", "module:PAYROLL")]
          and facts[4]["topic"] == "countries", [(f["id"], f["topic"]) for f in facts][:5])
    check("source location read from the slide marker",
          sp["source"] == "sp51.txt, slide 2", sp["source"])
    check("a conflict with real quotes is kept; an invented one dropped",
          len(conflicts) == 1 and "3,100" in conflicts[0]["detail"], conflicts)
    again, _, _, _ = dm.validate_facts(copy.deepcopy(FACTS_REPLY), list(reversed(INPUTS)))
    check("same reply, inputs in another order -> identical facts",
          [(f["id"], f["value"]) for f in again] == [(f["id"], f["value"]) for f in facts])

    print("\n4   fill checks (accuracy)")
    by_id = {f["id"]: f for f in facts}
    cc = dm._corpus_countries(facts)
    owner = next(s for s in slots if s.placeholder == "[OWNER]")
    ok, why, _ = dm.check_fill(owner, {"status": "filled", "value": "Client HR",
                                       "facts": ["F09"]}, by_id, cc)
    check("a cited value passes", ok is not None, why)
    _, why, acc = dm.check_fill(owner, {"status": "filled", "value": "Within 12 weeks",
                                        "facts": ["F01"]}, by_id, cc)
    check("a number in no cited fact -> rejected", acc and "12" in why, why)
    _, why, acc = dm.check_fill(owner, {"status": "filled", "value": "Team in Brazil",
                                        "facts": ["F01"]}, by_id, cc)
    check("a country in no fact -> rejected", acc and "brazil" in why, why)
    _, why, acc = dm.check_fill(owner, {"status": "filled", "value": "Client HR", "facts": []},
                                by_id, cc)
    check("a filled value without fact ids -> rejected", acc, why)
    env = next(s for s in slots if s.placeholder == "[DEV / TEST]")
    ok, _, _ = dm.check_fill(env, {"status": "default", "value": "Test"}, by_id, cc)
    check("an assumption from the slot's own options passes", ok is not None)
    _, why, acc = dm.check_fill(env, {"status": "default", "value": "UAT"}, by_id, cc)
    check("an assumption outside the options -> rejected", acc, why)
    _, why, acc = dm.check_fill(xw, {"status": "default", "value": "6 weeks"}, by_id, cc)
    check("no options -> no assumption allowed", acc, why)
    _, why, acc = dm.check_fill(xw, {"status": "tbc", "value": "Unknown"}, by_id, cc)
    check("an open item must say TBC / To be confirmed", acc, why)
    _, why, acc = dm.check_fill(owner, {"status": "filled", "value": "[OWNER]",
                                        "facts": ["F01"]}, by_id, cc)
    check("square brackets never survive", acc, why)
    ok, _, _ = dm.check_fill(env, {"status": "default", "value": "TEST"}, by_id, cc)
    check("a capitalised option is shown in sentence case", ok and ok["value"] == "Test",
          str(ok))
    check("sentence case keeps acronyms",
          [dm._sentence_case(v) for v in ("ALL IN-SCOPE OBJECTS", "DEV / QA", "YTD", "TBC")]
          == ["All in-scope objects", "Dev / QA", "YTD", "TBC"])
    ok, _, _ = dm.check_fill(owner, {"status": "filled", "value": "Client HR (to confirm)",
                                     "facts": ["F09"]}, by_id, cc)
    check("a short value that says 'to confirm' is shown in purple",
          ok is not None and ok.get("open") is True, str(ok))
    ok, _, _ = dm.check_fill(owner, {"status": "filled", "value": "Client HR",
                                     "facts": ["F09"]}, by_id, cc)
    check("a plain confirmed value stays black", ok is not None and not ok.get("open"))


# ── 5–7. Generation ──────────────────────────────────────────────────────────────
def _deck_facts(path):
    from pptx import Presentation
    prs = Presentation(path)
    lilac_purple, lilac_confirmed, dashed = 0, 0, 0
    for s in prs.slides:
        for sh in s.shapes:
            d = sh._element.xpath("./p:spPr/a:ln/a:prstDash/@val")
            dashed += bool(d and d[0] == "dash")
            if sh.has_table:
                for r in list(sh.table.rows)[1:]:
                    for c in r.cells:
                        f = c._tc.xpath("./a:tcPr/a:solidFill/a:srgbClr/@val")
                        runs = [x for p in c.text_frame.paragraphs for x in p.runs if x.text]
                        purple = any(str(x.font.color.rgb) == "A100FF" for x in runs
                                     if x.font.color and x.font.color.type is not None)
                        if f and f[0].upper() == "F3E8FF":
                            lilac_purple += purple
                            lilac_confirmed += not purple
    return prs, lilac_purple, lilac_confirmed, dashed


async def run_generation(ref):
    print("\n5   deck")
    CALLS.clear()
    out1 = os.path.join(TMP, "dm_v1.pptx")
    res = await dm.generate(reference_path=ref, inputs=INPUTS, out_path=out1,
                            user_prompt="Template: Data Migration Strategy")
    dm.finish_record("dm_v1.pptx", res)
    prs, lilac_purple, lilac_confirmed, dashed = _deck_facts(out1)
    titles = [dm._slide_title(s) for s in prs.slides]
    check("one facts call, then fills", CALLS[0] == "facts" and CALLS.count("facts") == 1, CALLS)
    check("template guide removed", not any("TEMPLATE GUIDE" in t for t in titles), titles)
    check("out-of-scope module (Recruiting) slide removed",
          not any("Recruiting" in t for t in titles), titles)
    check("Mock 3 slide removed (2 agreed)", not any("Mock 3" in t for t in titles), titles)
    check("5 of 8 slides kept", len(prs.slides) == 5 and res["slides"] == 5, len(prs.slides))
    mock_rows = [r.cells[0].text for sh in prs.slides[1].shapes if sh.has_table
                 for r in sh.table.rows]
    check("Mock 3 row removed from the mock table", not any("Mock 3" in r for r in mock_rows),
          mock_rows)
    check("no placeholder left", dm.check_deck(out1, 5) == [], dm.check_deck(out1, 5))
    check("open items keep the lilac fill and purple text", lilac_purple > 0)
    check("confirmed cells lose the lilac fill", lilac_confirmed == 0, lilac_confirmed)
    overview = prs.slides[2]
    cells = {r.cells[0].text: r.cells[2].text for sh in overview.shapes if sh.has_table
             for r in sh.table.rows}
    check("module scope written by code from the facts",
          cells.get("Employee Central (EC)") == "Y" and cells.get("Recruiting (RCM)") == "N"
          and cells.get("Payroll") == "Y", cells)
    rcm_owner = [r.cells[3].text for sh in overview.shapes if sh.has_table for r in sh.table.rows
                 if r.cells[0].text.startswith("Recruiting")]
    check("cells of an out-of-scope module read n/a", rcm_owner == ["n/a"], rcm_owner)
    cover = " ".join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
    check("cover version line from code", "Version 1.0" in cover, cover)
    notes = prs.slides[2].notes_slide.notes_text_frame.text
    check("speaker notes list the sources", "Sources for this slide" in notes
          and "F02" in notes and "sow.txt" in notes, notes[:200])
    check("conflict shown in the overview notes", "3,100" in notes and "3,400" in notes, notes[-300:])
    check("summary counts every kept slot",
          res["confirmed"] + res["assumed"] + res["tbc"] == 21,
          (res["confirmed"], res["assumed"], res["tbc"]))
    check("dashed box: confirmed -> calmed, so none left when all confirmed",
          dashed == 0 or res["tbc"] > 0, dashed)

    print("\n6   consistency (same inputs, same meaning)")
    CALLS.clear()
    out2 = os.path.join(TMP, "dm_v1b.pptx")
    res2 = await dm.generate(reference_path=ref, inputs=list(reversed(INPUTS)), out_path=out2,
                             user_prompt="Template: Data Migration Strategy")
    check("no second facts call", "facts" not in CALLS, CALLS)
    check("facts reused", res2["facts_origin"].startswith("reused"), res2["facts_origin"])
    r1, r2 = res["record"], res2["record"]
    check("identical facts", [(f["id"], f["value"]) for f in r1["facts"]] ==
          [(f["id"], f["value"]) for f in r2["facts"]])
    check("identical slide set", r1["keep"] == r2["keep"], (r1["keep"], r2["keep"]))
    det = {k: v["value"] for k, v in r1["fills"].items() if v.get("rule")}
    det2 = {k: v["value"] for k, v in r2["fills"].items() if v.get("rule")}
    check("identical code-decided values", det == det2 and det, (det, det2))

    print("\n7   refinement (Delta Update)")
    CALLS.clear()
    out3 = os.path.join(TMP, "dm_v2.pptx")
    MODE["refine_fact_quote"] = "Mock cycles are 3 per the steering committee decision"
    res3 = await dm.generate(reference_path=ref, inputs=[], out_path=out3, version=2,
                             delta_file_name="dm_v1.pptx",
                             change_text="Mock cycles are 3 per the steering committee decision. "
                                         "Improve the wording of the first box.")
    r3 = res3["record"]
    check("no facts call — facts locked", "facts" not in CALLS and CALLS[0] == "refine", CALLS)
    f3 = {f["id"]: f for f in r3["facts"]}
    check("fact corrected by quoting the note", f3["F08"]["value"] == "3"
          and f3["F08"]["source"] == "User note (v2)", f3["F08"])
    check("a 'correction' that does not quote the note is ignored",
          f3["F01"]["value"] == "Example Corp", f3["F01"])
    check("the corrected fact changes the deck: Mock 3 slide back",
          any("Mock 3" in t for t in (dm._slide_title(s) for s in
                                      __import__("pptx").Presentation(out3).slides)))
    carried = [k for k in r1["fills"] if k in r3["fills"] and not r1["fills"][k].get("rule")]
    changed = [k for k in carried if r1["fills"][k]["value"] != r3["fills"][k]["value"]]
    check("only the slot the change touched was reworded", len(changed) == 1, changed)
    check("version 2 on the cover", "Version 2.0" in " ".join(
        sh.text_frame.text for sh in __import__("pptx").Presentation(out3).slides[0].shapes
        if sh.has_text_frame))
    cs = [{"topic": "a", "detail": "one", "sources": []}, {"topic": "b", "detail": "two", "sources": []}]
    kept, gone = dm._settle_conflicts(cs, {"resolved_conflicts": ["C2"]}, True)
    check("a conflict the note settles leaves the list",
          [c["detail"] for c in kept] == ["one"] and [c["detail"] for c in gone] == ["two"])
    kept, gone = dm._settle_conflicts(cs, {"resolved_conflicts": ["C2"]}, False)
    check("a conflict stays when the note recorded no fact", len(kept) == 2 and not gone)

    print("\n    refusals")
    try:
        await dm.generate(reference_path=ref, inputs=[], out_path=os.path.join(TMP, "x.pptx"))
        check("no input -> refused", False)
    except dm.DmRefused as exc:
        check("no input -> refused with a reason", exc.status == 400 and "SOW" in exc.message)
    try:
        await dm.generate(reference_path=ref, inputs=[], out_path=os.path.join(TMP, "y.pptx"),
                          delta_file_name="not_made_here.pptx")
        check("revision of a deck with no record -> refused", False)
    except dm.DmRefused as exc:
        check("revision of a deck with no record -> refused with a reason",
              exc.status == 422 and "not produced by" in exc.message)


# ── 8. Route ─────────────────────────────────────────────────────────────────────
def run_route(ref):
    from fastapi.testclient import TestClient
    import app as appmod
    name = "Data Migration Strategy"

    def body(files=(), **extra):
        b = {"userPrompt": f"Template: {name}\n\nGenerate.", "outputFormat": "pptx",
             "username": "dm-test", "nodeId": "dm-strategy",
             "fileDataList": [{"type": "text", "ext": "txt", "name": n, "content": t}
                              for n, t in files]}
        b.update(extra)
        return b

    print("\n8   route")
    # a fresh fact store, so the route's first run extracts like a user's would
    shutil.rmtree(os.path.join(TMP, "storage", "dm_strategy"), ignore_errors=True)
    with TestClient(appmod.app) as c:
        with open(ref, "rb") as fh:
            r = c.post("/admin/adhoc-config", json={
                "template": name, "systemPrompt": "",
                "refData": base64.b64encode(fh.read()).decode(),
                "refFileName": "DM_Strategy_Template.pptx"})
        check("admin saves the DM reference", r.status_code == 200, r.text[:160])
        r = c.post("/generate", json=body())
        check("no input -> 400 with the reason", r.status_code == 400 and "SOW" in r.text,
              r.text[:200])
        r = c.post("/generate", json=body([("sow.txt", SOW), ("sp51.txt", SP51)]))
        ok = r.status_code == 200
        check("with inputs -> deck built", ok, r.text[:300])
        if not ok:
            return
        j = r.json()
        check("preview reports facts and open items",
              "Facts:" in j["preview"] and "to be confirmed" in j["preview"], j["preview"][:300])
        check("saved as .pptx in the library", j["outputFormat"] == "pptx" and j["fileId"])
        MODE["refine_fact_quote"] = "Mock cycles are 3"
        r = c.post("/generate", json=body(deltaSourceId=j["fileId"],
                                          deltaChangeText="Mock cycles are 3. Tighten wording."))
        check("Delta Update -> version 2", r.status_code == 200
              and (r.json().get("version") or {}).get("version") == 2, r.text[:300])
        docs = c.get("/documents", params={"template": name}).json().get("documents") or []
        check("both versions stored", len(docs) == 2, len(docs))


def main():
    real_before = (os.path.getmtime(REAL_DB), os.path.getsize(REAL_DB)) \
        if os.path.exists(REAL_DB) else None
    ref = os.path.join(TMP, "dm_reference.pptx")
    make_reference(ref)

    run_units(ref)
    asyncio.run(run_generation(ref))
    run_route(ref)

    real_after = (os.path.getmtime(REAL_DB), os.path.getsize(REAL_DB)) \
        if os.path.exists(REAL_DB) else None
    print()
    check("real storage/documents.db untouched", real_before == real_after)
    print("\nRESULT:", "PASS" if not FAILS else f"FAIL ({len(FAILS)}): {FAILS}")
    return 1 if FAILS else 0


if __name__ == "__main__":
    try:
        rc = main()
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
    sys.exit(rc)
