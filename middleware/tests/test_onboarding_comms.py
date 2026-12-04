"""
test_onboarding_comms.py — the Onboarding & Communication adhoc deck, with no LLM
calls and without touching the real database.

    python tests/test_onboarding_comms.py

Covers:
  1. Frontend: the template sits after RAID Log / Template in Adhoc Generate and in
     Admin -> Template Config, under the same name, mapped to 'onboarding-comms'.
  2. Pipeline: the reference's slides kept in order, the onboarding block in place of
     the Governance Matrix deck rules (DENSE / consolidate / 120% row floor), a
     deck-shaped scope ceiling, Opus.
  3. Floor: the slide count is the only volume floor.
  4. Authoring brief: a fixed slide set and the onboarding rules for this node only;
     every other deck keeps its brief.
  5. Finisher: reference 'AGENT INSTRUCTIONS' notes are cleared and a deck still
     carrying reference placeholders is rejected; other nodes are never touched.
  6. Route: refused with a reason — never downgraded — when the contract is missing or
     the pipeline or file builder fails; another deck keeps its own refusal.

The reference deck is synthetic (the real one lives in the gitignored REF FILE/).
"""
import os, sys, json, re, html, base64, hashlib, shutil, tempfile, asyncio, types, contextlib
from urllib.parse import quote

HERE = os.path.dirname(os.path.abspath(__file__))
MIDDLEWARE = os.path.dirname(HERE)
ROOT = os.path.dirname(MIDDLEWARE)
REAL_DB = os.path.join(ROOT, "storage", "documents.db")

TMP = tempfile.mkdtemp(prefix="pz-onboarding-test-")
os.environ["PROJECTZEN_DATA_DIR"] = TMP            # must precede any import of paths
sys.path.insert(0, MIDDLEWARE)

FAILS = []
NAME = "Onboarding & Communication"
NODE = "onboarding-comms"


def check(label, cond, detail=""):
    print(f"  {'PASS' if cond else 'FAIL'}  {label}" + (f"   [{detail}]" if detail and not cond else ""))
    if not cond:
        FAILS.append(label)


# ── Capturing stub transport, installed before anything imports llm_client ──────
CAPTURED = []
MODE = {"generate": "ok"}

LABELS = ["WELCOME TO THE TEAM", "YOUR ONBOARDING AT A GLANCE", "MEET THE CLIENT",
          "WHAT WE ARE DELIVERING", "OUR METHODOLOGY", "WHO'S WHO",
          "WHAT WE NEED FROM YOU", "HOW WE RUN", "WHAT YOU NEED FROM DAY ONE",
          "OUR OPERATING RHYTHM", "A GUIDED CHECKLIST", "PEOPLE TO KNOW FROM DAY ONE",
          "Welcome aboard."]
MODULES = ["Employee Central", "EC Payroll", "Recruiting", "Onboarding"]


def deck_plan(n: int) -> dict:
    slides = [{"type": "bullets", "title": LABELS[i % len(LABELS)],
               "bullets": ["Fact from the contract.", "Another fact."]} for i in range(n)]
    return {"title": "Onboarding", "subtitle": "v1.0", "slides": slides}


_CTX = json.dumps({"project_name": "Synthetic", "client_name": "Client",
                   "delivery_partner": "Accenture", "in_scope_modules": MODULES,
                   "out_of_scope": ["Shift Management"]})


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
        out = json.dumps(deck_plan(13))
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


def make_deck(path: str, finished: bool = False) -> None:
    """13 slides shaped like the real reference: a kicker label, a line with bracketed
    placeholders, and 'AGENT INSTRUCTIONS' speaker notes. `finished` mimics a correct
    output: placeholders filled and presenter notes written."""
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
    for label in LABELS:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(0.5), Inches(0.6), Inches(10), Inches(0.3)).text_frame.text = label
        body = "Client: Synthetic  |  Lead: TBC" if finished else "Client: [Client Name]  |  Lead: [Name]"
        s.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(10), Inches(0.6)).text_frame.text = body
        s.notes_slide.notes_text_frame.text = ("Presenter: walk through this slide." if finished
                                               else "AGENT INSTRUCTIONS: Pull [Client Name] from the SOW.")
    prs.save(path)


SOW = ("STATEMENT OF WORK\nModules in scope: Employee Central, EC Payroll, Recruiting, "
       "Onboarding.\nDelivered remotely from the Accenture SuccessFactors CoE.\n"
       "Out of scope: Shift Management.\n")


# ── 1. Frontend ──────────────────────────────────────────────────────────────────
def run_frontend():
    print("\n1   frontend dropdowns")
    gov = open(os.path.join(ROOT, "frontend", "documentation_governance.html"),
               encoding="utf-8").read()
    m = re.search(r"governance:\s*\{.*?docs:\s*\[(.*?)\]", gov, re.S)
    docs = re.findall(r"name:\s*'([^']+)',\s*node:\s*'([^']+)'", m.group(1) if m else "")
    names = [d[0] for d in docs]
    check("Adhoc Generate lists Onboarding & Communication -> onboarding-comms",
          (NAME, NODE) in docs, docs)
    check("...directly after RAID Log / Template",
          NAME in names and "RAID Log / Template" in names
          and names.index(NAME) == names.index("RAID Log / Template") + 1, names)
    check("existing entries unchanged", docs[:3] == [
        ("Project Plan", "project-plan"), ("Governance Matrix", "gov-matrix"),
        ("RAID Log / Template", "raid-log")], docs[:3])

    adm = open(os.path.join(ROOT, "frontend", "Documentation_UserPage.html"),
               encoding="utf-8").read()
    m = re.search(r'id="adminTmplSelect".*?<optgroup label="Governance Documentation">(.*?)</optgroup>',
                  adm, re.S)
    opts = [html.unescape(o) for o in re.findall(r"<option>([^<]+)</option>",
                                                 m.group(1) if m else "")]
    check("Admin Template Config: Governance group ends with Onboarding & Communication",
          opts == ["Project Plan", "Governance Matrix", "RAID Log / Template", NAME], opts)


# ── 2-5. Pipeline, floor, brief, finisher ────────────────────────────────────────
async def run_pipeline(ref_path):
    import adhoc_pipeline as ap
    import authoring
    from extractor import extract_text
    from quality.reviewers.structure import review_structure

    print("\n2   pipeline: onboarding deck")
    check("onboarding rules for the deck only",
          ap.onboarding_deck(NODE, "pptx") and not ap.onboarding_deck(NODE, "docx")
          and not ap.onboarding_deck("onboarding-deck", "pptx"))
    check("strict: RAID and onboarding only",
          ap.strict_output(NODE) and ap.strict_output("raid-log")
          and not ap.strict_output("gov-matrix") and not ap.strict_output("onboarding-deck"))
    node = ap.synth_node(NAME, NODE)
    check("label kept, tier T2 -> Opus, described as a presentation",
          node["label"] == NAME and ap.model_for(node) == "claude-opus-4-8"
          and node["type"] == "Presentation", node)
    check("cascade's own onboarding-deck node unchanged (T4)",
          ap.synth_node("Onboarding Deck", "onboarding-deck")["tier"] == "T4")
    check("reference slides read in order", ap.reference_slide_labels(ref_path) == LABELS,
          ap.reference_slide_labels(ref_path))

    blocks = ap._adhoc_quality_blocks(NAME, NODE, "pptx", json.loads(_CTX))
    check("onboarding block present", "ONBOARDING PACK — HOW THIS DECK IS BUILT" in blocks)
    check("no 'Status = Out of Scope' ceiling on a deck", "set Status = 'Out of Scope'" not in blocks)
    check("exclusions named once on the overview", "Name the out-of-scope areas once" in blocks)
    check("people never invented", "Never create a plausible-looking name" in blocks)
    other = ap._adhoc_quality_blocks("Governance Matrix", "gov-matrix", "pptx", json.loads(_CTX))
    check("Governance Matrix keeps the original ceiling",
          "set Status = 'Out of Scope'" in other and "ONBOARDING PACK" not in other)

    CAPTURED.clear()
    MODE["generate"] = "ok"
    res = await ap.run(template=NAME, node_id=NODE, output_format="pptx",
                       user_prompt=f"Template: {NAME}", input_text=SOW,
                       grounding_text=extract_text(ref_path), grounding_path=ref_path,
                       input_parts=[{"name": "SOW.txt", "text": SOW}])
    check("pipeline returns a plan on Opus", res is not None and res[1] == "claude-opus-4-8",
          res and res[1])
    gens = [c for c in CAPTURED if c["kind"] == "generate"]
    plans = [c for c in CAPTURED if c["kind"] == "plan"]
    g = gens[0]["prompt"] if gens else ""
    check("13 slides on a 13-slide floor: one generation call, no rework", len(gens) == 1, len(gens))
    check("detail: exactly 13 slides, listed in order",
          "exactly 13 slides" in g and "12. PEOPLE TO KNOW FROM DAY ONE" in g)
    for gone in ("Every slide must be DENSE", "MEASURED REFERENCE DEPTH",
                 "CONSOLIDATE THE WAY IT DOES", "Generate 10-18 slides"):
        check(f"Governance Matrix rule replaced: '{gone}'", gone not in g)
    p = plans[0]["prompt"] if plans else ""
    check("planner keeps the reference's slides", "onboarding pack from a DIFFERENT project" in p)
    check("planner's 'one section per inventory item' rule replaced",
          "Produce one section/sheet for every item" not in p)

    print("\n2b  pipeline failure is raised, not downgraded")
    MODE["generate"] = "fail"
    raised = ""
    try:
        await ap.run(template=NAME, node_id=NODE, output_format="pptx", user_prompt="x",
                     input_text=SOW, grounding_text="", grounding_path=ref_path)
    except Exception as e:
        raised = f"{type(e).__name__}: {e}"
    check("raises with the reason", "stub generation failure" in raised, raised)
    MODE["generate"] = "ok"

    print("\n3   slide-count floor")
    schema = ('{"title":"string","subtitle":"string","slides":[{"type":"title","title":"string"},'
              '{"type":"bullets","title":"string","bullets":["string"]}]}')
    floors = {"min_items": 13}

    def slide_majors(n):
        return [f for f in review_structure(json.dumps(deck_plan(n)), schema, "pptx", floors)
                if f["severity"] == "MAJOR" and f["section"] == "slides"]
    check("13 slides, no table rows: no finding (no row floor)", not slide_majors(13), slide_majors(13))
    check("12 slides: sent back for the missing one",
          any("at least 13" in f["issue"] for f in slide_majors(12)), slide_majors(12))

    print("\n4   authoring brief")
    plan = deck_plan(13)
    exp = authoring._plan_expectations(plan, "pptx")
    onb = authoring.build_brief(plan, "pptx", NAME, "reference.pptx", exp, "", workdir=TMP,
                                node_id=NODE)
    gm = authoring.build_brief(plan, "pptx", "Governance Matrix", "reference.pptx", exp, "",
                               workdir=TMP, node_id="gov-matrix")
    check("onboarding brief: clone rules plus onboarding rules",
          "CLONE THE REFERENCE AND REPOPULATE IT" in onb and "ONBOARDING PACK — ADDITIONAL" in onb)
    check("onboarding brief: fixed slide set, exactly 13",
          "THE SLIDE SET IS FIXED" in onb and "- Exactly 13 slides" in onb)
    check("onboarding brief: no extra-page or panel-splitting advice",
          "SPLIT INTO SIDE-BY-SIDE PANELS" not in onb and "Between 13 and 15" not in onb)
    check("Governance Matrix brief unchanged in kind",
          "SPLIT INTO SIDE-BY-SIDE PANELS" in gm and "Between 13 and 15" in gm
          and "ONBOARDING PACK" not in gm)

    print("\n5   finisher")
    raw = os.path.join(TMP, "out_raw.pptx")
    shutil.copy2(ref_path, raw)
    ok, why = authoring._node_finish(NODE, raw, "pptx", ref_path)
    from pptx import Presentation
    left_notes = sum("AGENT INSTRUCTIONS" in s.notes_slide.notes_text_frame.text
                     for s in Presentation(raw).slides)
    check("reference placeholders left -> rejected, naming them",
          not ok and "[Client Name]" in why and "[Name]" in why, why)
    check("instruction notes cleared", left_notes == 0, left_notes)
    done = os.path.join(TMP, "out_done.pptx")
    make_deck(done, finished=True)
    check("finished deck passes", authoring._node_finish(NODE, done, "pptx", ref_path)[0])
    other = os.path.join(TMP, "out_other.pptx")
    shutil.copy2(ref_path, other)
    h = hashlib.sha256(open(other, "rb").read()).hexdigest()
    check("other decks untouched (file never opened or saved)",
          authoring._node_finish("gov-matrix", other, "pptx", ref_path) == (True, "")
          and h == hashlib.sha256(open(other, "rb").read()).hexdigest())


# ── 6. Route ─────────────────────────────────────────────────────────────────────
def run_route(ref_path):
    from fastapi.testclient import TestClient
    import app as appmod

    def body(prompt, files=(), node=NODE):
        return {"userPrompt": prompt, "outputFormat": "pptx", "username": "onb-test",
                "nodeId": node,
                "fileDataList": [{"type": "text", "ext": "txt", "name": n, "content": t}
                                 for n, t in files]}

    def save_ref(c, template):
        with open(ref_path, "rb") as fh:
            return c.post("/admin/adhoc-config", json={
                "template": template, "systemPrompt": "ONBOARDING PACK.",
                "refData": base64.b64encode(fh.read()).decode(),
                "refFileName": "Project_Team_Onboarding_Template.pptx"})

    prompt = f"Template: {NAME}\n\nGenerate the onboarding pack."
    with TestClient(appmod.app) as c:
        print("\n6   route")
        r = save_ref(c, NAME)
        check("admin saves the onboarding reference", r.status_code == 200
              and r.json().get("refStored"), r.text[:160])
        r = c.get("/admin/adhoc-config/" + quote(NAME, safe=""))
        check("...and reads it back by its '&' name",
              r.status_code == 200 and r.json().get("configured"), r.text[:160])

        r = c.post("/generate", json=body(prompt))
        check("no contract -> 400 refusal", r.status_code == 400, r.status_code)
        check("...saying to attach the SOW or SP51", "SOW or SP51" in r.text, r.text[:160])

        MODE["generate"] = "fail"
        r = c.post("/generate", json=body(prompt, [("sow.txt", SOW)]))
        check("pipeline failure -> 503 with the reason",
              r.status_code == 503 and "stub generation failure" in r.text, r.text[:200])

        MODE["generate"] = "ok"
        r = c.post("/generate", json=body(prompt, [("sow.txt", SOW)]))
        check("file builder failure -> 503 naming the file builder and why",
              r.status_code == 503 and "file builder" in r.text
              and "no output file was produced" in r.text, r.text[:200])

        save_ref(c, "Deck Control")
        r = c.post("/generate", json=body("Template: Deck Control\n\nx",
                                          [("sow.txt", SOW)], node=""))
        check("another deck, same failure -> its own existing refusal, unchanged",
              r.status_code == 503 and "could not be built from the reference deck" in r.text,
              r.text[:200])

        docs = c.get("/documents", params={"template": NAME}).json().get("documents")
        check("no onboarding deck stored by a refused run", docs == [], docs)


def main():
    real_before = (os.path.getmtime(REAL_DB), os.path.getsize(REAL_DB)) \
        if os.path.exists(REAL_DB) else None
    ref_path = os.path.join(TMP, "onboarding_reference.pptx")
    make_deck(ref_path)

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
