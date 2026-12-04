"""
test_raid_log.py — the RAID Log / Template adhoc document, with no LLM calls and
without touching the real database.

    python tests/test_raid_log.py

Covers:
  1. Frontend: the template sits after Governance Matrix in Adhoc Generate and in
     Admin -> Template Config, under the same name, mapped to node 'raid-log'.
  2. Pipeline: register mechanics (long cells, column skeleton), the RAID block in
     place of the delivery-workbook blocks, depth from the contract, no 'Out of
     Scope' repair, Opus.
  3. Depth floor: 5 rows per module, 20..60, enforced by the structure reviewer.
  4. Authoring brief: register rules (reference blue header, Accenture purple
     banding, RAID dropdowns) for raid-log only.
  5. Route: refused with a reason — never downgraded — when the contract or the
     reference is missing, or when the pipeline or the file builder fails; another
     xlsx template still falls back to the renderer as before.

The RAID reference is synthetic (the real one lives in the gitignored REF FILE/).
"""
import os, sys, json, re, base64, tempfile, shutil, asyncio, types, contextlib
from urllib.parse import quote

HERE = os.path.dirname(os.path.abspath(__file__))
MIDDLEWARE = os.path.dirname(HERE)
ROOT = os.path.dirname(MIDDLEWARE)
REAL_DB = os.path.join(ROOT, "storage", "documents.db")

TMP = tempfile.mkdtemp(prefix="pz-raid-test-")
os.environ["PROJECTZEN_DATA_DIR"] = TMP            # must precede any import of paths
sys.path.insert(0, MIDDLEWARE)

FAILS = []


def check(label, cond, detail=""):
    print(f"  {'PASS' if cond else 'FAIL'}  {label}" + (f"   [{detail}]" if detail and not cond else ""))
    if not cond:
        FAILS.append(label)


# ── Capturing stub transport, installed before anything imports llm_client ──────
CAPTURED = []
MODE = {"generate": "ok"}            # "ok" -> a RAID-shaped plan; "fail" -> raise

RAID_HEADERS = [
    "ID", "Status", "RAIDD Title", "RAIDD Description", "Workstream", "Sub Workstream",
    "Wave", "Facilitator", "Next Follow-up Date", "RAIDD Type", "Due Date", "Priority",
    "Created By", "Created", "Next Steps/Comments", "Proposed Recommendation or Impact",
    "Final Decision/Resolution", "Owner/Decision Maker", "Impact", "Subtopic",
    "Stakeholder involvement", "Discovery Point", "Decision Type (For Decision Only)",
    "Request", "Dependent Workstream (For Dependency only)",
    "Associated Milestone (For Dependency only)", "Closure Date", "Modified By",
    "Modified", "Readiness Critical Path Area", "Workplan Unique ID", "Market Deliverable",
    "Market Countries", "Market Response Required", "Feedback Provided from Market",
    "Feedback Validated by GP Mod"]
MODULES = ["Employee Central", "EC Payroll", "Recruiting", "Onboarding"]


def raid_plan(n_rows: int) -> dict:
    types_ = ["Risk", "Assumption", "Issue", "Decision", "Dependency"]
    rows = []
    for i in range(n_rows):
        r = [""] * len(RAID_HEADERS)
        r[0], r[1] = f"IT-{i + 1}", "Open"
        r[2], r[3] = f"Item {i + 1}", f"Description of item {i + 1} from the contract."
        r[4], r[5] = "7 - PMO & Governance", f"{i % 4 + 1} - {MODULES[i % 4]}"
        r[9], r[11], r[13] = types_[i % 5], "P2 Medium", "29/10/2026"
        rows.append(r)
    return {"title": "RAID Log", "sheets": [
        {"name": "RAIDD Log", "headers": RAID_HEADERS, "rows": rows},
        {"name": "Version History", "headers": ["Version", "Date", "Author", "Change"],
         "rows": [["v1", "29/10/2026", "AI / Accenture", "Initial generation"]]}]}


_CTX = json.dumps({"project_name": "Synthetic", "client_name": "Client",
                   "delivery_partner": "Accenture", "in_scope_modules": MODULES,
                   "out_of_scope": ["Shift Management", "Performance testing"]})


def _classify(p):
    if "Extract all project facts" in p:
        return "agent2"
    if "Return ONLY this JSON" in p:
        return "review"
    if "HARD RULES" in p:
        return "generate"
    if "You are planning a" in p:
        return "plan"
    return "text"


async def complete(prompt, system=None, model=None, on_chunk=None, **kw):
    kind = _classify(prompt)
    CAPTURED.append({"kind": kind, "model": model or "", "prompt": prompt})
    if kind == "generate":
        if MODE["generate"] == "fail":
            raise RuntimeError("stub generation failure")
        out = json.dumps(raid_plan(30))
    else:
        out = {"agent2": _CTX, "review": '{"findings": []}'}.get(kind, "## 1. FACTS\nx\n")
    if on_chunk:
        await on_chunk(out)
    return out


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
    return ""                 # author_file writes nothing -> authoring declines


stub = types.ModuleType("llm_client")
stub.complete, stub.Conversation, stub.usage_scope = complete, Conversation, usage_scope
stub.usage_summary = lambda *a, **k: {}
stub.LlmUnavailable = LlmUnavailable
stub.FALLBACK_MODEL = "claude-sonnet-4-6"
stub.ToolSpec = lambda *a, **k: None
stub.run_tool_agent = stub.author_file = stub.preflight = _noop
sys.modules["llm_client"] = stub


def make_reference(path: str) -> None:
    """Shaped like the real RAID template: one sheet, 36 columns, one example row."""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "RAIDD Log"
    ws.append(RAID_HEADERS)
    ex = [""] * len(RAID_HEADERS)
    ex[0], ex[1], ex[2] = "IT-1", "Deferred", "Will peer recommendations be enabled?"
    ex[4], ex[5], ex[9], ex[11] = "1 - Process", "4 - Learning", "Decision", "P3 Low"
    ex[21], ex[22], ex[23] = "Baseline", "Key Design Decision", "Decision"
    ws.append(ex)
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor="0F9ED5")
        c.font = Font(bold=True)
    for c in ws[2]:
        c.fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(path)


SOW = ("STATEMENT OF WORK\nModules in scope: Employee Central, EC Payroll, Recruiting, "
       "Onboarding.\nAssumptions:\n" + "\n".join(
           f"A{i}. Client will provide item {i} on time." for i in range(1, 30))
       + "\nOut of scope: Shift Management, Performance testing.\n")


# ── 1. Frontend ──────────────────────────────────────────────────────────────────
def run_frontend():
    print("\n1   frontend dropdowns")
    gov = open(os.path.join(ROOT, "frontend", "documentation_governance.html"),
               encoding="utf-8").read()
    m = re.search(r"governance:\s*\{.*?docs:\s*\[(.*?)\]", gov, re.S)
    docs = re.findall(r"name:\s*'([^']+)',\s*node:\s*'([^']+)'", m.group(1) if m else "")
    names = [d[0] for d in docs]
    check("Adhoc Generate lists RAID Log / Template -> raid-log",
          ("RAID Log / Template", "raid-log") in docs, docs)
    check("...directly after Governance Matrix",
          "Governance Matrix" in names and "RAID Log / Template" in names
          and names.index("RAID Log / Template") == names.index("Governance Matrix") + 1, names)
    check("existing entries unchanged",
          docs[:2] == [("Project Plan", "project-plan"), ("Governance Matrix", "gov-matrix")],
          docs[:2])

    adm = open(os.path.join(ROOT, "frontend", "Documentation_UserPage.html"),
               encoding="utf-8").read()
    m = re.search(r'id="adminTmplSelect".*?<optgroup label="Governance Documentation">(.*?)</optgroup>',
                  adm, re.S)
    opts = re.findall(r"<option>([^<]+)</option>", m.group(1) if m else "")
    check("Admin Template Config: Governance group opens Project Plan, Governance "
          "Matrix, RAID Log / Template", opts[:3] == ["Project Plan", "Governance Matrix",
                                                      "RAID Log / Template"], opts)


# ── 2-4. Pipeline, floor, brief ──────────────────────────────────────────────────
async def run_pipeline(ref_path):
    import adhoc_pipeline as ap
    import authoring
    from extractor import extract_text
    from quality.reviewers.structure import review_structure

    print("\n2   pipeline: RAID register")
    check("register workbook (long cells, skeleton)", ap.register_workbook("raid-log", "xlsx"))
    b = ap.long_cell_budget("raid-log", "xlsx")
    check("cells allowed 1000 chars", b is not None and b.cell_chars == 1000)
    check("strict only for raid-log",
          ap.strict_output("raid-log") and not ap.strict_output("test-script")
          and not ap.strict_output("project-plan") and not ap.strict_output(""))
    node = ap.synth_node("RAID Log / Template", "raid-log")
    check("label kept, tier T2 -> Opus",
          node["label"] == "RAID Log / Template" and node["tier"] == "T2"
          and ap.model_for(node) == "claude-opus-4-8", node)
    check("described as a register", node["type"] == "Register", node)

    blocks = ap._adhoc_quality_blocks("RAID Log / Template", "raid-log", "xlsx",
                                      json.loads(_CTX), sheet_shape="rows")
    check("RAID block present", "RAID LOG — HOW THIS REGISTER IS BUILT" in blocks)
    for gone in ("STATUS TRACKING", "AI-DRAFT FLAGGING", "CELL-LEVEL PRECISION",
                 "ROLLUP SHEETS", "OPEN ITEMS", "set Status = 'Out of Scope'"):
        check(f"no '{gone}' rule", gone not in blocks)
    check("exclusions become one Assumption row each",
          "exactly ONE row — an Assumption stating the exclusion" in blocks)
    check("programme-wide items stay in scope", "Programme-wide items" in blocks)
    check("scope checkpoint kept", "IN SCOPE (4 items)" in blocks)

    CAPTURED.clear()
    MODE["generate"] = "ok"
    res = await ap.run(template="RAID Log / Template", node_id="raid-log",
                       output_format="xlsx", user_prompt="Template: RAID Log / Template",
                       input_text=SOW, grounding_text=extract_text(ref_path),
                       grounding_path=ref_path,
                       input_parts=[{"name": "SOW.txt", "text": SOW}])
    check("pipeline returns a plan on Opus",
          res is not None and res[1] == "claude-opus-4-8", res and res[1])
    gens = [c for c in CAPTURED if c["kind"] == "generate"]
    plans = [c for c in CAPTURED if c["kind"] == "plan"]
    g = gens[0]["prompt"] if gens else ""
    check("one generation call: no 'Out of Scope' repair pass", len(gens) == 1, len(gens))
    check("generation reads the 36-column skeleton", "COLUMNS (36, use exactly)" in g)
    check("cells up to 1000 chars", "max 1000 chars" in g)
    check("detail: one 'RAIDD Log' register", "ONE register sheet named 'RAIDD Log'" in g)
    check("detail: floor from the contract (4 modules -> 20)", "at least 20 rows" in g)
    check("generic '6-10 sheets' detail replaced", "Generate 6-10 sheets" not in g)
    check("no delivery-workbook status rule", "STATUS TRACKING" not in g)
    p = plans[0]["prompt"] if plans else ""
    check("planner gets the RAID scope rule", "blank RAIDD template" in p)
    check("planner's 'one sheet per inventory item' rule replaced",
          "Produce one section/sheet for every item" not in p)
    check("planner's volume requirement is the RAID one", "ONE register sheet" in p)

    print("\n2b  pipeline failure is raised for RAID, still fails open elsewhere")
    MODE["generate"] = "fail"
    raised = ""
    try:
        await ap.run(template="RAID Log / Template", node_id="raid-log",
                     output_format="xlsx", user_prompt="x", input_text=SOW,
                     grounding_text="", grounding_path=ref_path)
    except Exception as e:
        raised = f"{type(e).__name__}: {e}"
    check("RAID: raises with the reason", "stub generation failure" in raised, raised)
    other = await ap.run(template="Project Plan", node_id="project-plan",
                         output_format="xlsx", user_prompt="x", input_text=SOW)
    check("Project Plan: still returns None (single-shot fallback)", other is None, other)
    MODE["generate"] = "ok"

    print("\n3   depth floor")
    for n, want in ((0, 20), (2, 20), (4, 20), (6, 30), (11, 55), (20, 60)):
        got = ap.raid_row_floor({"in_scope_modules": [f"M{i}" for i in range(n)]})
        check(f"{n} modules -> {want} rows", got == want, got)
    schema = '{"title":"string","sheets":[{"name":"string","headers":["string"],"rows":[["string"]]}]}'
    floors = {"min_items": 1, "min_rows": 1, "min_total_rows": 20}

    def volume_majors(rows):
        return [f for f in review_structure(json.dumps(raid_plan(rows)), schema, "xlsx", floors)
                if f["severity"] == "MAJOR" and f["section"] == "sheets"]
    check("30 rows on a 20 floor: no volume finding, no six-sheet demand",
          not volume_majors(30), volume_majors(30))
    check("10 rows on a 20 floor: sent back for more", any(
        "at least 20" in f["issue"] for f in volume_majors(10)), volume_majors(10))

    print("\n4   authoring brief")
    plan = raid_plan(30)
    exp = authoring._plan_expectations(plan, "xlsx")
    an = authoring.analyse_reference(ref_path)
    raid = authoring.build_brief(plan, "xlsx", "RAID Log / Template", "", exp, an,
                                 workdir=TMP, node_id="raid-log")
    dflt = authoring.build_brief(plan, "xlsx", "Doc", "", exp, an, workdir=TMP)
    check("RAID brief uses the register rules", "BUILD THE RAIDD LOG AS A WORKING REGISTER" in raid)
    check("reference blue header", "#0F9ED5" in raid)
    check("Accenture purple banding", "#F0DFFB" in raid and "MOD(ROW(),2)=0" in raid)
    check("no schedule rules (driver cell, WORKDAY, Confirmed/TBC list)",
          "A DRIVER CELL" not in raid and "WORKDAY" not in raid
          and "Confirmed,TBC,Out of Scope" not in raid)
    check("Workstream dropdown matches the generator's list",
          ",".join(ap.RAID_WORKSTREAMS) in raid)
    check("every other xlsx keeps the default rules",
          "A DRIVER CELL" in dflt and "BUILD THE RAIDD LOG" not in dflt)


# ── 5. Route ─────────────────────────────────────────────────────────────────────
def run_route(ref_path):
    from fastapi.testclient import TestClient
    import app as appmod

    def body(prompt, files=(), node="raid-log"):
        return {"userPrompt": prompt, "outputFormat": "xlsx", "username": "raid-test",
                "nodeId": node,
                "fileDataList": [{"type": "text", "ext": "txt", "name": n, "content": t}
                                 for n, t in files]}

    name = "RAID Log / Template"
    prompt = f"Template: {name}\n\nGenerate the RAID log."
    with TestClient(appmod.app) as c:
        print("\n5   route")
        with open(ref_path, "rb") as fh:
            r = c.post("/admin/adhoc-config", json={
                "template": name, "systemPrompt": "SAP SUCCESSFACTORS RAID LOG.",
                "refData": base64.b64encode(fh.read()).decode(),
                "refFileName": "RAID Log.xlsx"})
        check("admin saves the RAID reference", r.status_code == 200 and r.json().get("refStored"),
              r.text[:160])
        r = c.get("/admin/adhoc-config/" + quote(name, safe=""))
        check("...and reads it back by its slashed name",
              r.status_code == 200 and r.json().get("configured")
              and r.json().get("file_name") == "RAID Log.xlsx", r.text[:160])

        r = c.post("/generate", json=body(prompt))
        check("no contract -> 400 refusal", r.status_code == 400, r.status_code)
        check("...saying to attach the SOW or SP51", "SOW or SP51" in r.text, r.text[:160])

        r = c.post("/generate", json=body("Template: RAID Unconfigured\n\nx",
                                          [("sow.txt", SOW)]))
        check("no reference -> 400 refusal", r.status_code == 400, r.status_code)
        check("...naming where to attach one", "Template Config" in r.text, r.text[:160])

        MODE["generate"] = "fail"
        r = c.post("/generate", json=body(prompt, [("sow.txt", SOW)]))
        check("pipeline failure -> 503, no single-shot file", r.status_code == 503, r.status_code)
        check("...with the reason and a retry hint",
              "stub generation failure" in r.text and "Generate again" in r.text, r.text[:200])

        MODE["generate"] = "ok"
        r = c.post("/generate", json=body(prompt, [("sow.txt", SOW)]))
        check("file builder failure -> 503, no plain-renderer file",
              r.status_code == 503, r.status_code)
        check("...naming the file builder and why",
              "file builder" in r.text and "no output file was produced" in r.text, r.text[:200])

        r = c.post("/generate", json=body("Template: Route Control\n\nx",
                                          [("sow.txt", SOW)], node=""))
        check("another xlsx template, same failure -> 200 via the renderer, as before",
              r.status_code == 200, r.text[:200])

        everything = c.get("/documents").json().get("documents") or []
        raid_docs = c.get("/documents", params={"template": name}).json().get("documents")
        check("the library holds the control document (the filter is meaningful)",
              len(everything) >= 1, len(everything))
        check("no RAID document was stored by a refused run", raid_docs == [], raid_docs)


def main():
    real_before = (os.path.getmtime(REAL_DB), os.path.getsize(REAL_DB)) \
        if os.path.exists(REAL_DB) else None
    ref_path = os.path.join(TMP, "raid_reference.xlsx")
    make_reference(ref_path)

    run_frontend()
    asyncio.run(run_pipeline(ref_path))
    run_route(ref_path)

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
