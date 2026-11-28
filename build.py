# -*- coding: utf-8 -*-
"""Parse the AMC8 curriculum .docx and generate a self-contained LAN teaching site."""
import json, re, os
import docx
from docx.oxml.ns import qn

SRC = os.environ.get("AMC8_SRC") or os.path.join(
    os.path.expanduser("~"), "Downloads", "AMC8_Complete_Curriculum_Expanded_8_Weeks.docx")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT_HTML = os.path.join(HERE, "index.html")
OUT_JSON = os.path.join(HERE, "data.json")


def build_data():
    d = docx.Document(SRC)
    paras = d.paragraphs
    rels = d.part.rels

    def plinks(p):
        out = []
        for h in p._p.findall(qn('w:hyperlink')):
            rid = h.get(qn('r:id'))
            txt = "".join(t.text or '' for t in h.findall('.//' + qn('w:t')))
            url = rels[rid].target_ref if rid in rels else None
            out.append((txt, url))
        return out

    def lead(p):
        runs = p.runs
        if runs and runs[0].bold:
            lbl = runs[0].text.strip()
            while lbl and lbl[-1] in ":|• ":
                lbl = lbl[:-1].rstrip()
            rest = "".join(r.text for r in runs[1:]).strip()
            return lbl, rest
        return None, p.text.strip()

    data = {
        "title": "AMC 8 Complete Teaching Curriculum",
        "subtitle": "10 units • 55 numbered lessons • 8-week accelerated plan",
        "tagline": ("Teaching explanations • Why tricks work • Worked examples • "
                    "Easy / Medium / Challenge practice • Teacher solutions • "
                    "Real historical exam assessments"),
        "edition": "Teacher edition — November 2026",
        "links": {
            "concepts": "https://live.poshenloh.com/past-contests/concepts",
            "pastContests": "https://live.poshenloh.com/past-contests",
            "maa": "https://maa.org/student-programs/amc/",
        },
        "overview": {"intro": "", "planningRule": "", "pacing": [], "weeks": [],
                     "timeAllocation": "", "formatNote": "", "formatFooter": ""},
        "units": [],
        "labs": [],
        "sourceNotes": [],
    }

    # ---- tables (pacing + weeks) ----
    if len(d.tables) >= 1:
        tb = d.tables[0]
        for r in tb.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            data["overview"]["pacing"].append({"step": cells[0], "timing": cells[1]})
    if len(d.tables) >= 2:
        tb = d.tables[1]
        for r in tb.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            data["overview"]["weeks"].append(
                {"week": cells[0], "lessons": cells[1], "objective": cells[2]})

    units = data["units"]
    labs = data["labs"]
    cur_unit = None
    cur_lesson = None
    cur_lab = None
    section = None
    cur_tier = None

    KEYMAP = {"Learning target": "learningTarget", "Why the method works": "why",
              "Recognition cue": "recognitionCue", "Common mistake / limit": "commonMistake"}

    i, n = 0, len(paras)
    while i < n:
        p = paras[i]
        s = p.style.name
        t = p.text.strip()

        if s == "Heading 1":
            cur_lesson = None; cur_lab = None; section = None
            if t.startswith("UNIT "):
                m = re.match(r'UNIT (\d+)\.\s*(.*)', t)
                cur_unit = {"number": int(m.group(1)), "title": m.group(2),
                            "subtitle": "", "lessons": [], "assessment": []}
                units.append(cur_unit)
            elif t.startswith("APPENDIX"):
                cur_unit = None
            elif t.startswith("HOW TO TEACH"):
                cur_unit = None
            elif t.startswith("SOURCE"):
                cur_unit = None
            else:
                cur_unit = None
            i += 1
            continue

        if s == "Heading 2":
            cur_lesson = None; cur_lab = None; section = None
            if t.startswith("Lesson "):
                m = re.match(r'Lesson (\d+\.\d+)\s*•\s*(.*)', t)
                lesson = {"id": m.group(1), "title": m.group(2), "coverage": "",
                          "learningTarget": "", "why": "", "recognitionCue": "",
                          "examples": [], "practice": {"easy": "", "medium": "", "challenge": ""},
                          "answers": {"easy": "", "medium": "", "challenge": ""},
                          "commonMistake": ""}
                if cur_unit is not None:
                    cur_unit["lessons"].append(lesson)
                cur_lesson = lesson
            elif re.match(r'^NT-\d\d', t):
                m = re.match(r'(NT-\d\d)\s+(.*)', t)
                lab = {"id": m.group(1), "title": m.group(2), "studentsWill": "",
                       "warmup": {"ask": "", "instruction": ""}, "methods": [],
                       "questions": [], "answerKey": [], "assessment": []}
                labs.append(lab)
                cur_lab = lab
            elif "HISTORICAL AMC 8 ASSESSMENT" in t:
                section = "assessment"
            elif t.startswith("EIGHT-WEEK"):
                cur_unit = None
            i += 1
            continue

        if s == "Heading 3":
            htxt = t.upper()
            if cur_lesson:
                if htxt.startswith("WORKED EXAMPLES"): section = "examples"
                elif htxt.startswith("THREE-TIER"): section = "practice"
                elif htxt.startswith("TEACHER ANSWERS"): section = "answers"
                else: section = None
            elif cur_lab:
                if htxt.startswith("WARM-UP"): section = "warmup"
                elif htxt.startswith("EXPLICIT TEACHING"): section = "methods"
                elif htxt.startswith("METHOD "):
                    section = "method"
                    cur_lab["methods"].append({"name": t, "teach": "", "why": "",
                                               "example": {"q": "", "sol": ""}, "mistake": ""})
                elif htxt.startswith("THREE TIERS") or htxt.startswith("NINE"): section = "questions"
                elif htxt.startswith("TEACHER ANSWER KEY"): section = "answerkey"
                elif htxt.startswith("REAL AMC"): section = "labassessment"
                else: section = None
            i += 1
            continue

        # ---- Micro style ----
        if s == "Micro":
            if cur_lesson and t.startswith("Original outline coverage:"):
                cur_lesson["coverage"] = t.split(":", 1)[1].strip()
            elif cur_unit is not None and not cur_unit["subtitle"] and "lessons" in t:
                cur_unit["subtitle"] = t
            i += 1
            continue

        # ---- Normal / Solution body ----
        if cur_lesson:
            label, content = lead(p)
            if label in KEYMAP:
                cur_lesson[KEYMAP[label]] = content
            elif section == "examples":
                if s == "Normal" and t.startswith("Example "):
                    cur_lesson["examples"].append({"q": t, "sol": ""})
                elif s == "Solution" and t.startswith("Solution:"):
                    if cur_lesson["examples"]:
                        cur_lesson["examples"][-1]["sol"] = t.split(":", 1)[1].strip()
            elif section == "practice":
                tier = (label or "").lower()
                if tier in cur_lesson["practice"]:
                    cur_lesson["practice"][tier] = content
            elif section == "answers":
                tier = (label or "").lower()
                if tier in cur_lesson["answers"]:
                    cur_lesson["answers"][tier] = content
            elif label in KEYMAP:
                cur_lesson[KEYMAP[label]] = content
        elif cur_lab:
            if section == "warmup":
                if t.startswith("Ask:"): cur_lab["warmup"]["ask"] = t.split(":", 1)[1].strip()
                elif t.startswith("Teacher instruction:"): cur_lab["warmup"]["instruction"] = t.split(":", 1)[1].strip()
            elif section == "method":
                m = cur_lab["methods"][-1]
                if t.startswith("Teach:"): m["teach"] = t.split(":", 1)[1].strip()
                elif t.startswith("Why this works:"): m["why"] = t.split(":", 1)[1].strip()
                elif t.startswith("Worked example:"): m["example"]["q"] = t.split(":", 1)[1].strip()
                elif s == "Solution" and t.startswith("Board solution:"): m["example"]["sol"] = t.split(":", 1)[1].strip()
                elif t.startswith("Common mistake:"): m["mistake"] = t.split(":", 1)[1].strip()
            elif section == "questions":
                if " — " in t and t.rstrip().endswith("questions"):
                    cur_tier = t.split(" — ")[0].strip()
                elif re.match(r'^\d\d\.\s', t):
                    cur_lab["questions"].append({"tier": cur_tier, "n": t[:2], "q": t[3:].strip()})
            elif section == "answerkey":
                if s == "Solution" and t.startswith("#"):
                    m = re.match(r'#(\d\d)\s*\([ABC]\)\s*(.*)', t)
                    if m:
                        cur_lab["answerKey"].append({"n": m.group(1), "a": m.group(2)})
            elif section == "labassessment":
                if re.match(r'^\d{4} AMC 8', t):
                    lk = plinks(p)
                    cur_lab["assessment"].append({"text": t, "url": lk[0][1] if lk else None})
            elif t.startswith("Students will:"):
                cur_lab["studentsWill"] = t.split(":", 1)[1].strip()
        elif section == "assessment" and cur_unit is not None:
            if re.match(r'^\d{4} AMC 8', t):
                lk = plinks(p)
                cur_unit["assessment"].append({"text": t, "url": lk[0][1] if lk else None})
            elif t.startswith("Do not pre-drill"):
                cur_unit["assessment"].append({"text": t, "url": None, "note": True})
        i += 1

    # ---- overview text (locate by heading) ----
    def find_heading(text):
        for idx, p in enumerate(paras):
            if p.style.name == "Heading 1" and p.text.strip() == text:
                return idx
        return None

    hi = find_heading("HOW TO TEACH THIS COURSE")
    if hi is not None:
        normals = []
        for j in range(hi + 1, len(paras)):
            if paras[j].style.name == "Heading 2":
                break
            if paras[j].text.strip():
                normals.append(paras[j].text.strip())
        if normals:
            data["overview"]["intro"] = normals[0]
        if len(normals) > 1:
            data["overview"]["planningRule"] = normals[1]

    wh = find_heading("SOURCE AND ASSESSMENT NOTES")
    if wh is not None:
        for j in range(wh + 1, len(paras)):
            t2 = paras[j].text.strip()
            if t2:
                data["sourceNotes"].append(t2)

    # time allocation / format notes (Micro paragraphs right after week-map heading)
    for idx, p in enumerate(paras):
        if p.style.name == "Heading 2" and p.text.strip().startswith("EIGHT-WEEK"):
            for j in range(idx + 1, len(paras)):
                pp = paras[j]
                tt = pp.text.strip()
                if pp.style.name == "Micro" and tt.startswith("Recommended time allocation"):
                    data["overview"]["timeAllocation"] = tt
                elif pp.style.name == "Micro" and tt.startswith("Official AMC 8 format"):
                    data["overview"]["formatNote"] = tt
                elif pp.style.name == "Normal" and tt.startswith("MAA AMC"):
                    data["overview"]["formatFooter"] = tt
                elif pp.style.name == "Heading 1" or pp.style.name == "Heading 2":
                    break
            break

    return data


TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>AMC 8 Complete Teaching Curriculum</title>
<style>
:root{
  --bg:#f6f7f9; --panel:#ffffff; --border:#e4e7ec; --ink:#1a2333; --muted:#5c6675;
  --accent:#2f5dbb; --accent2:#1d3f86; --accent-soft:#eaf1ff;
  --good:#1a7f4b; --good-soft:#e7f5ec; --warn:#b45b0a; --warn-soft:#fdf1e3;
  --danger:#b3261e; --danger-soft:#fdeceb; --side:#0f1b2d; --side-ink:#c9d4e4;
  --side-muted:#8a9bb5; --radius:14px; --shadow:0 1px 2px rgba(16,24,40,.06),0 4px 16px rgba(16,24,40,.06);
  --mono:ui-monospace,"SFMono-Regular","Cascadia Code","Consolas","Menlo",monospace;
}
[data-theme="dark"]{
  --bg:#0e1420; --panel:#151d2c; --border:#24304a; --ink:#e8edf5; --muted:#9aa7ba;
  --accent:#6f9bff; --accent2:#9db8ff; --accent-soft:#1b2742;
  --good:#4fc98a; --good-soft:#12321f; --warn:#f0a45c; --warn-soft:#3a2613;
  --danger:#ff7a70; --danger-soft:#3a1b18; --side:#0a1220; --side-ink:#c9d4e4; --side-muted:#7c8ca5;
  --shadow:0 1px 2px rgba(0,0,0,.4),0 4px 16px rgba(0,0,0,.4);
}
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",Roboto,Helvetica,Arial,sans-serif;font-size:16px;line-height:1.65;-webkit-font-smoothing:antialiased}
a{color:var(--accent);text-decoration:none}
a:hover{text-decoration:underline}
sup,sub{line-height:0;font-size:.78em}
.mono{font-family:var(--mono)}

/* ---- layout ---- */
.app{display:grid;grid-template-columns:300px 1fr;min-height:100vh}
.sidebar{background:var(--side);color:var(--side-ink);position:sticky;top:0;height:100vh;overflow-y:auto;display:flex;flex-direction:column;border-right:1px solid rgba(255,255,255,.06)}
.brand{padding:18px 18px 14px;border-bottom:1px solid rgba(255,255,255,.08)}
.brand h1{margin:0;font-size:18px;font-weight:700;color:#fff;letter-spacing:.2px}
.brand .sub{margin:4px 0 0;font-size:12px;color:var(--side-muted);line-height:1.4}
.search{padding:12px 14px;border-bottom:1px solid rgba(255,255,255,.08);position:relative}
.search input{width:100%;padding:9px 12px;border-radius:9px;border:1px solid rgba(255,255,255,.12);background:rgba(255,255,255,.06);color:#fff;font-size:14px;outline:none}
.search input::placeholder{color:var(--side-muted)}
.search input:focus{border-color:var(--accent)}
.search .hint{font-size:11px;color:var(--side-muted);margin-top:5px;padding-left:2px}
.nav{flex:1;padding:8px 0 20px;overflow-y:auto}
.nav-label{padding:14px 18px 6px;font-size:11px;text-transform:uppercase;letter-spacing:.12em;color:var(--side-muted);font-weight:600}
.nav-item{display:block;padding:7px 18px 7px 22px;color:var(--side-ink);font-size:14px;cursor:pointer;border-left:3px solid transparent;transition:background .12s}
.nav-item:hover{background:rgba(255,255,255,.07);text-decoration:none}
.nav-item.active{background:rgba(255,255,255,.1);border-left-color:var(--accent);color:#fff}
.nav-item .id{color:var(--side-muted);font-size:12px;margin-right:6px;font-family:var(--mono)}
.unit-head{display:flex;align-items:center;gap:8px;width:100%;padding:9px 16px;background:none;border:none;color:#fff;font-size:14px;font-weight:600;cursor:pointer;text-align:left;border-left:3px solid transparent}
.unit-head:hover{background:rgba(255,255,255,.06)}
.unit-head .caret{transition:transform .15s;font-size:10px;color:var(--side-muted)}
.unit-head.open .caret{transform:rotate(90deg)}
.unit-head .cnt{margin-left:auto;font-size:11px;color:var(--side-muted);background:rgba(255,255,255,.08);padding:1px 7px;border-radius:10px}
.unit-body{display:none}
.unit-body.open{display:block}

/* ---- main ---- */
.main{min-width:0;display:flex;flex-direction:column}
.topbar{position:sticky;top:0;z-index:20;display:flex;align-items:center;gap:12px;padding:12px 22px;background:var(--panel);border-bottom:1px solid var(--border);backdrop-filter:blur(8px)}
.topbar .crumb{font-size:14px;color:var(--muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.topbar .spacer{flex:1}
.tbtn{display:inline-flex;align-items:center;gap:7px;padding:8px 13px;border-radius:9px;border:1px solid var(--border);background:var(--panel);color:var(--ink);font-size:13.5px;font-weight:600;cursor:pointer;white-space:nowrap}
.tbtn:hover{border-color:var(--accent);color:var(--accent)}
.tbtn.on{background:var(--accent);border-color:var(--accent);color:#fff}
.content{flex:1;padding:28px 32px 80px;max-width:1000px;width:100%}
.hero{margin-bottom:26px}
.hero .kicker{font-size:12px;letter-spacing:.18em;text-transform:uppercase;color:var(--accent);font-weight:700;margin-bottom:6px}
.hero h2{margin:0 0 8px;font-size:30px;line-height:1.25;font-weight:800}
.hero .lede{color:var(--muted);font-size:15.5px;max-width:720px}
.stats{display:flex;flex-wrap:wrap;gap:12px;margin:20px 0 6px}
.stat{background:var(--panel);border:1px solid var(--border);border-radius:var(--radius);padding:14px 18px;min-width:120px;box-shadow:var(--shadow)}
.stat b{display:block;font-size:26px;line-height:1;color:var(--accent)}
.stat span{font-size:12.5px;color:var(--muted)}
.card{background:var(--panel);border:1px solid var(--border);border-radius:var(--radius);box-shadow:var(--shadow);padding:22px 24px;margin-bottom:18px}
.card h3{margin:0 0 10px;font-size:18px;font-weight:700}
.card h4{margin:0 0 8px;font-size:15px;font-weight:700;color:var(--accent2)}
.rule{border-left:4px solid var(--accent);background:var(--accent-soft);border-radius:8px;padding:12px 16px;margin:12px 0;font-size:14.5px}
.warn{border-left:4px solid var(--warn);background:var(--warn-soft);border-radius:8px;padding:12px 16px;margin:12px 0;font-size:14.5px}
table.tbl{width:100%;border-collapse:collapse;font-size:14.5px}
table.tbl th,table.tbl td{border:1px solid var(--border);padding:9px 12px;text-align:left;vertical-align:top}
table.tbl th{background:var(--accent-soft);font-weight:700;white-space:nowrap}
table.tbl tr:nth-child(even) td{background:rgba(127,140,160,.05)}

/* lesson blocks */
.ls-head{border-bottom:1px solid var(--border);padding-bottom:14px;margin-bottom:18px}
.ls-head .lid{font-family:var(--mono);font-size:13px;color:var(--accent);font-weight:700;letter-spacing:.06em}
.ls-head h2{margin:4px 0 6px;font-size:26px;font-weight:800}
.ls-head .cov{color:var(--muted);font-size:14px}
.chip{display:inline-block;background:var(--accent-soft);color:var(--accent2);font-size:12px;font-weight:700;padding:2px 9px;border-radius:20px;margin:0 6px 6px 0}
.block{margin:16px 0}
.block-label{font-size:12px;font-weight:800;letter-spacing:.1em;text-transform:uppercase;color:var(--accent);margin-bottom:8px}
.qa{background:var(--panel);border:1px solid var(--border);border-radius:12px;padding:14px 16px;margin-bottom:12px}
.qa .q{font-weight:600;margin-bottom:6px}
.tier{display:inline-block;font-size:11px;font-weight:800;letter-spacing:.04em;text-transform:uppercase;padding:2px 8px;border-radius:6px;margin-right:8px;vertical-align:2px}
.tier.easy{background:var(--good-soft);color:var(--good)}
.tier.medium{background:var(--warn-soft);color:var(--warn)}
.tier.challenge{background:var(--danger-soft);color:var(--danger)}
.practice{border-left:4px solid var(--accent);margin-bottom:14px}
.practice .pt{font-weight:700;margin-bottom:4px}
.practice .pq{color:var(--ink)}

/* answers */
.answer-wrap{position:relative}
.reveal{display:inline-flex;align-items:center;gap:6px;margin:6px 0 2px;padding:6px 12px;border-radius:8px;border:1px dashed var(--accent);background:transparent;color:var(--accent);font-size:13px;font-weight:600;cursor:pointer}
.reveal:hover{background:var(--accent-soft)}
.reveal.gone{display:none}
.answer{margin-top:8px;padding:12px 14px;border-radius:10px;background:var(--good-soft);border-left:3px solid var(--good);font-size:14.5px}
.answer .a-label{font-weight:800;color:var(--good);font-size:12px;letter-spacing:.05em;text-transform:uppercase;display:block;margin-bottom:4px}
.answer.hidden{display:none}
body.show-answers .answer{display:block}
body.show-answers .reveal{display:none}

.method{border:1px solid var(--border);border-radius:12px;padding:16px 18px;margin-bottom:14px;background:var(--panel)}
.method .mname{font-weight:800;font-size:15.5px;color:var(--accent2);margin-bottom:8px}
.method .fld{margin:8px 0}
.method .fld .k{font-weight:700;color:var(--muted);font-size:12.5px;letter-spacing:.03em;text-transform:uppercase}
.method .mistake{border-left:3px solid var(--warn);background:var(--warn-soft);padding:8px 12px;border-radius:7px;margin-top:10px;font-size:14px}
.qlist{list-style:none;padding:0;margin:0}
.qlist li{padding:9px 12px;border-bottom:1px solid var(--border);display:flex;gap:10px;font-size:14.5px}
.qlist li:last-child{border-bottom:none}
.qlist .qn{font-family:var(--mono);color:var(--accent);font-weight:700;flex:0 0 30px}
.tierhead{font-weight:800;font-size:13px;letter-spacing:.05em;text-transform:uppercase;color:var(--muted);margin:16px 0 6px}
.assess{display:block;padding:9px 12px;border:1px solid var(--border);border-radius:9px;margin-bottom:8px;color:var(--ink);font-size:14.5px;background:var(--panel)}
.assess:hover{border-color:var(--accent);text-decoration:none}
.assess .arr{float:right;color:var(--accent);opacity:.6}
.note{font-size:13px;color:var(--muted);font-style:italic}
.footer{margin-top:30px;padding-top:18px;border-top:1px solid var(--border);font-size:12.5px;color:var(--muted)}
.weeks-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:14px}
.week{background:var(--panel);border:1px solid var(--border);border-radius:12px;padding:16px;box-shadow:var(--shadow)}
.week .wk{font-size:13px;font-weight:800;color:var(--accent);text-transform:uppercase;letter-spacing:.06em}
.week .ls{margin:8px 0;font-size:14px}
.week .obj{font-size:13px;color:var(--muted)}
@media(max-width:820px){.app{grid-template-columns:1fr}.sidebar{position:static;height:auto;max-height:40vh}.main{min-width:0}}
.bridge-detail{margin:8px 0;border:1px solid var(--border);border-radius:8px;padding:8px 12px}
.bridge-detail summary{cursor:pointer;color:var(--accent);font-weight:600}
.bridge-detail>div{padding-top:9px;white-space:pre-line;overflow-wrap:anywhere}
.bridge-solution[open]{background:var(--good-soft)}
.bridge-section .q{overflow-wrap:anywhere}
</style>
</head>
<body>
<div class="app">
  <aside class="sidebar">
    <div class="brand">
      <h1>AMC 8</h1>
      <p class="sub">Complete Teaching Curriculum<br>10 units · 55 lessons · 8-week plan</p>
    </div>
    <div class="search">
      <input id="q" type="text" placeholder="Search lessons / topics…" autocomplete="off">
      <div class="hint" id="qhint">Type to filter lessons</div>
    </div>
    <nav class="nav" id="nav"></nav>
  </aside>
  <div class="main">
    <div class="topbar">
      <span class="crumb" id="crumb">Course Overview</span>
      <span class="spacer"></span>
      <button class="tbtn" id="themeBtn" onclick="toggleTheme()">🌓 Theme</button>
      <button class="tbtn" id="ansBtn" onclick="toggleAnswers()">👀 Show Answers</button>
    </div>
    <div class="content" id="main"></div>
  </div>
</div>
<script>
const DATA = __DATA__;

/* ---------- helpers ---------- */
function esc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}
function fmt(s){
  s = esc(s);
  s = s.replace(/\^\(([^)]+)\)/g,'<sup>$1</sup>');
  s = s.replace(/\^([0-9A-Za-z]+)/g,'<sup>$1</sup>');
  return s;
}
function linkifyLessons(s){
  return esc(s).replace(/(\d+\.\d+)/g, function(m){
    var id = m;
    if(lessonIndex[id]) return '<a href="#" onclick="goLesson(\''+id+'\');return false;">'+m+'</a>';
    return m;
  });
}
const lessonIndex = {};
const labIndex = {};
DATA.units.forEach(function(u,i){
  u.lessons.forEach(function(l){ lessonIndex[l.id] = {unit:i, lesson:l}; });
});
DATA.labs.forEach(function(l){ labIndex[l.id] = l; });

let state = {view:'overview'};
const ansBtn = document.getElementById('ansBtn');
const main = document.getElementById('main');
const crumb = document.getElementById('crumb');

function ans(content){
  return '<div class="answer-wrap">'
    + '<button class="reveal" onclick="reveal(this)">▶ Show Answer</button>'
    + '<div class="answer hidden"><span class="a-label">Answer</span>' + fmt(content) + '</div></div>';
}
function reveal(btn){ btn.classList.add('gone'); btn.nextElementSibling.classList.remove('hidden'); }
function toggleAnswers(){
  const on = document.body.classList.toggle('show-answers');
  ansBtn.textContent = on ? '🙈 Hide Answers' : '👀 Show Answers';
  ansBtn.classList.toggle('on', on);
}
function toggleTheme(){
  const dark = document.body.getAttribute('data-theme')==='dark';
  document.body.setAttribute('data-theme', dark?'':'dark');
  document.getElementById('themeBtn').textContent = dark?'🌓 Theme':'☀️ Theme';
}

/* ---------- navigation ---------- */
function buildNav(){
  const nav = document.getElementById('nav');
  let h = '';
  h += '<div class="nav-label">Overview</div>';
  h += '<a class="nav-item" data-search="overview teaching how to teach" onclick="goOverview()">📖 Course Overview</a>';
  h += '<a class="nav-item" data-search="week plan accelerated map" onclick="goWeeks()">🗓️ 8-Week Accelerated Plan</a>';
  h += '<div class="nav-label">Course Units</div>';
  DATA.units.forEach(function(u,i){
    h += '<button class="unit-head" onclick="toggleUnit(this)"><span class="caret">▶</span>Unit '+u.number+' · '+esc(u.title)+'<span class="cnt">'+u.lessons.length+'</span></button>';
    h += '<div class="unit-body">';
    u.lessons.forEach(function(l){
      h += '<a class="nav-item" data-search="'+esc((l.id+' '+l.title+' '+l.coverage+' '+l.learningTarget+' '+l.recognitionCue+' '+l.commonMistake).toLowerCase())+'" onclick="goLesson(\''+l.id+'\')"><span class="id">'+l.id+'</span>'+esc(l.title)+'</a>';
    });
    h += '</div>';
  });
  h += '<div class="nav-label">Appendix A · Number Theory Labs</div>';
  h += '<button class="unit-head" onclick="toggleUnit(this)"><span class="caret">▶</span>15 Extension Labs<span class="cnt">15</span></button>';
  h += '<div class="unit-body">';
  DATA.labs.forEach(function(l){
    h += '<a class="nav-item" data-search="'+esc((l.id+' '+l.title+' '+l.studentsWill).toLowerCase())+'" onclick="goLab(\''+l.id+'\')"><span class="id">'+l.id+'</span>'+esc(l.title)+'</a>';
  });
  h += '</div>';
  h += '<div class="nav-label">About</div>';
  h += '<a class="nav-item" data-search="about sources notes" onclick="goAbout()">ℹ️ Sources & Notes</a>';
  nav.innerHTML = h;
}
function toggleUnit(btn){
  btn.classList.toggle('open');
  btn.nextElementSibling.classList.toggle('open');
}
function setActive(sel){
  document.querySelectorAll('.nav-item.active').forEach(e=>e.classList.remove('active'));
  if(sel) document.querySelectorAll(sel).forEach(e=>e.classList.add('active'));
}

/* ---------- search ---------- */
const q = document.getElementById('q');
q.addEventListener('input', function(){
  const v = q.value.trim().toLowerCase();
  let visible = 0;
  document.querySelectorAll('.nav-item[data-search]').forEach(el=>{
    const ok = !v || el.dataset.search.indexOf(v) >= 0;
    el.style.display = ok ? '' : 'none';
    if(ok && v) visible++;
  });
  document.querySelectorAll('.unit-body').forEach(b=>{ b.classList.add('open'); });
  document.querySelectorAll('.unit-head').forEach(b=>{ b.classList.add('open'); });
  document.getElementById('qhint').textContent = v ? (visible+' matches') : 'Type to filter lessons';
});

/* ---------- views ---------- */
function goOverview(){ state={view:'overview'}; crumb.textContent='Course Overview'; setActive(null); renderOverview(); }
function goWeeks(){ state={view:'weeks'}; crumb.textContent='8-Week Accelerated Plan'; setActive(null); renderWeeks(); }
function goAbout(){ state={view:'about'}; crumb.textContent='Sources & Notes'; setActive(null); renderAbout(); }
function goUnit(i){ state={view:'unit',unit:i}; crumb.textContent='Unit '+DATA.units[i].number+' · '+DATA.units[i].title; renderUnit(i); }
function goLesson(id){
  const e = lessonIndex[id]; if(!e) return;
  state={view:'lesson', id:id};
  crumb.textContent = 'Unit '+DATA.units[e.unit].number+' › '+id+' · '+e.lesson.title;
  setActive('.nav-item[onclick*="\''+id+'\'"]');
  renderLesson(e.unit, e.lesson);
}
function goLab(id){
  const l = labIndex[id]; if(!l) return;
  state={view:'lab', id:id};
  crumb.textContent = 'Appendix A › '+id+' · '+l.title;
  setActive('.nav-item[onclick*="\''+id+'\'"]');
  renderLab(l);
}
window.addEventListener('hashchange', routeFromHash);
function routeFromHash(){
  const h = (location.hash||'').replace('#','');
  if(!h) return;
  if(h==='overview') goOverview();
  else if(h==='weeks') goWeeks();
  else if(h==='about') goAbout();
  else if(lessonIndex[h]) goLesson(h);
  else if(labIndex[h]) goLab(h);
}

function renderOverview(){
  const o = DATA.overview;
  let h = '<div class="hero">'
    + '<div class="kicker">Teacher Edition · ' + esc(DATA.edition) + '</div>'
    + '<h2>AMC 8 Complete Teaching Curriculum</h2>'
    + '<p class="lede">' + esc(DATA.tagline) + '</p>'
    + '<div class="stats">'
    + '<div class="stat"><b>10</b><span>Units</span></div>'
    + '<div class="stat"><b>55</b><span>Numbered lessons</span></div>'
    + '<div class="stat"><b>15</b><span>Number theory labs</span></div>'
    + '<div class="stat"><b>'+DATA.units.reduce((n,u)=>n+u.lessons.reduce((m,l)=>m+(l.bridge?l.bridge.examples.length+l.bridge.practice.length:0),0),0)+'</b><span>New bridge examples & exercises</span></div>'
    + '<div class="stat"><b>8</b><span>Weeks · accelerated plan</span></div>'
    + '</div></div>';

  h += '<div class="card"><h3>How to Teach This Course</h3>';
  if(o.intro) h += '<p style="margin:0 0 6px">' + esc(o.intro) + '</p>';
  if(o.planningRule) h += '<div class="rule">' + esc(o.planningRule) + '</div>';
  if(o.pacing.length){
    h += '<table class="tbl"><tr><th>Teaching stage</th><th>Suggested pacing per lesson</th></tr>';
    o.pacing.forEach(r=>{ h += '<tr><td><b>'+esc(r.step)+'</b></td><td>'+esc(r.timing)+'</td></tr>'; });
    h += '</table>';
  }
  h += '</div>';

  h += '<div class="card"><h3>8-Week Accelerated Plan</h3><p class="note" style="margin-top:0">Select a lesson number in a weekly card to open it.</p><div class="weeks-grid">';
  o.weeks.forEach(w=>{
    h += '<div class="week"><div class="wk">'+esc(w.week)+'</div><div class="ls">'+linkifyLessons(w.lessons)+'</div><div class="obj">'+esc(w.objective)+'</div></div>';
  });
  h += '</div>';
  if(o.timeAllocation) h += '<div class="rule">'+esc(o.timeAllocation)+'</div>';
  h += '</div>';

  if(o.formatNote) h += '<div class="card"><h3>Competition Format</h3><p style="margin:0">'+esc(o.formatNote)+'</p><p style="margin:8px 0 0" class="note">'+esc(o.formatFooter)+'</p></div>';

  main.innerHTML = h;
  window.scrollTo(0,0);
}

function renderWeeks(){
  const o = DATA.overview;
  let h = '<div class="hero"><div class="kicker">Planning</div><h2>8-Week Accelerated Learning Map</h2><p class="lede">Priority lessons by week. Select a lesson number to open the lesson.</p></div>';
  h += '<div class="card"><table class="tbl"><tr><th>Week</th><th>Priority lessons</th><th>Learning goal</th></tr>';
  o.weeks.forEach(w=>{
    h += '<tr><td style="white-space:nowrap"><b>'+esc(w.week)+'</b></td><td>'+linkifyLessons(w.lessons)+'</td><td>'+esc(w.objective)+'</td></tr>';
  });
  h += '</table>';
  if(o.timeAllocation) h += '<div class="rule">'+esc(o.timeAllocation)+'</div>';
  h += '</div>';
  main.innerHTML = h; window.scrollTo(0,0);
}

function renderUnit(i){
  const u = DATA.units[i];
  let h = '<div class="hero"><div class="kicker">Unit '+u.number+'</div><h2>'+esc(u.title)+'</h2>';
  if(u.subtitle) h += '<p class="lede">'+esc(u.subtitle)+'</p></div>';
  h += '<div class="card"><h3>Lessons</h3>';
  u.lessons.forEach(l=>{
    h += '<div class="assess" style="cursor:pointer" onclick="goLesson(\''+l.id+'\')"><b style="font-family:var(--mono);color:var(--accent)">'+l.id+'</b> · '+esc(l.title)+' <span class="arr">→</span><div style="font-size:12.5px;color:var(--muted);margin-top:2px">'+esc(l.coverage)+'</div></div>';
  });
  h += '</div>';
  if(u.assessment.length){
    h += '<div class="card"><h3>Past Contest Assessment</h3><p class="note" style="margin-top:0">Assign after completing this unit. Problems may combine several topics; keep solutions hidden during assessment. Select a link to open the original problem.</p>';
    u.assessment.forEach(a=>{
      if(a.note){ h += '<div class="note" style="margin:8px 0">'+esc(a.text)+'</div>'; }
      else {
        h += '<a class="assess" target="_blank" rel="noopener" href="'+(a.url||'#')+'">'+esc(a.text)+' <span class="arr">↗</span></a>';
      }
    });
    h += '</div>';
  }
  h += '<div class="card"><h3>Back</h3><button class="tbtn" onclick="goOverview()">← Back to Course Overview</button></div>';
  main.innerHTML = h; window.scrollTo(0,0);
}

function bridgeDetail(label, text, kind){
  return '<details class="bridge-detail '+(kind||'')+'"><summary>'+esc(label)+'</summary><div>'+fmt(text)+'</div></details>';
}
function renderBridge(b){
  if(!b) return '';
  let h='<section class="card bridge-section"><h3>Bridge · From Fundamentals to Contest Problems</h3>'
    +'<p>'+fmt(b.goal)+'</p><div class="rule">Try independently before opening hints. Level 1: One reasoning step → Level 2: Combine two steps → Level 3: Independent transfer. These levels describe the learning sequence, not official contest ratings.</div>';
  h+='<h4>Worked Bridge Examples · How to Find a Starting Point</h4>';
  b.examples.forEach((q,i)=>{
    h+='<article class="qa bridge-example"><div class="q">Example '+(i+1)+'. '+fmt(q.q)+'</div>'
      +bridgeDetail('Starting Hint',q.hint)+bridgeDetail('Reasoning & Full Solution',q.solution,'bridge-solution')
      +bridgeDetail('Common Sticking Point',q.trap)+'</article>';
  });
  h+='<h4>Progressive Practice · Try First, Then Use Hints</h4>';
  const names=['','One reasoning step','Combine two steps','Independent transfer'];
  b.practice.forEach((q,i)=>{
    h+='<article class="qa bridge-practice" data-level="'+q.level+'"><div class="q"><span class="chip">Level '+q.level+' · '+names[q.level]+'</span>Exercise '+(i+1)+'. '+fmt(q.q)+'</div>'
      +bridgeDetail('Hint 1 · Find a Direction',q.hint)+bridgeDetail('Hint 2 · Take the Next Step',q.bigHint)
      +bridgeDetail('Full Solution',q.solution,'bridge-solution')+bridgeDetail('Common Pitfall',q.trap)+'</article>';
  });
  if(b.references && b.references.length){
    h+='<h4>Past-Paper Connections</h4><p class="note">Try these after the bridge practice. These links open historical AMC 8 questions; the practice above is original.</p>';
    b.references.forEach(r=>{
      h+='<a class="assess" target="_blank" rel="noopener" href="'+esc(r.url)+'">'+esc(r.year)+' AMC 8 · Problem '+esc(r.problem)+' ↗</a>'
        +'<p style="margin:4px 0 12px">'+fmt(r.connection)+'<br><b>Prerequisites:</b> '+fmt(r.prerequisites)+'</p>';
    });
  }
  return h+'<p class="note">Bridge bank v2 · These are original transition problems. Before moving to the next level, solve all problems at the current level without hints and explain your first step. Return to the worked examples if you get stuck.</p></section>';
}

function renderLesson(ui, l){
  let h = '<div class="ls-head"><div class="lid">UNIT '+DATA.units[ui].number+' · LESSON '+l.id+'</div>'
    + '<h2>'+esc(l.title)+'</h2>';
  if(l.coverage) h += '<div class="cov">'+fmt(l.coverage)+'</div>';
  h += '</div>';

  h += '<div class="card"><div class="block"><div class="block-label">Learning Target</div><p style="margin:0">'+fmt(l.learningTarget)+'</p></div>';
  h += '<div class="block"><div class="block-label">Why It Works</div><p style="margin:0">'+fmt(l.why)+'</p></div>';
  if(l.recognitionCue) h += '<div class="block"><div class="block-label">Recognition Cues</div><p style="margin:0">'+fmt(l.recognitionCue)+'</p></div>';
  h += '</div>';
  if(ui===0) h+='<div class="rule"><b>Digits and multiplication:</b> A digit is one of 0,1,2,3,4,5,6,7,8,9. The numeral &quot;5d2&quot; means the three-digit number with digits 5, d, 2, equal to 500 + 10 × d + 2. In 84 × k, the × sign means multiplication; k is a number of the type stated in the question.</div>';

  if(l.examples.length){
    h += '<div class="card"><h3>Worked Examples <span class="note">(teach before assigning)</span></h3>';
    l.examples.forEach((e,idx)=>{
      h += '<div class="qa"><div class="q">'+(idx+1)+'. '+fmt(e.q)+'</div>';
      if(e.sol) h += ans(e.sol);
      h += '</div>';
    });
    h += '</div>';
  }

  const tiers = [['easy','Easy · Fundamentals'],['medium','Medium · Developing'],['challenge','Challenge · Transfer']];
  h += '<div class="card"><h3>Tiered Practice</h3>';
  tiers.forEach(t=>{
    const q = l.practice[t[0]], a = l.answers[t[0]];
    if(!q && !a) return;
    h += '<div class="practice"><div class="pt"><span class="tier '+t[0]+'">'+t[1]+'</span></div>';
    h += '<div class="pq">'+fmt(q)+'</div>';
    if(a) h += ans(a);
    h += '</div>';
  });
  h += '</div>';

  h += renderBridge(l.bridge);

  if(l.commonMistake) h += '<div class="card"><h3>Common Mistakes & Boundaries</h3><div class="warn" style="margin:0">'+fmt(l.commonMistake)+'</div></div>';

  h += '<div class="card"><h3>After Class: Real AMC 8 Problems</h3><p style="margin:0 0 6px">Browse by concept, choose the relevant tag, and filter to AMC 8. Assign 1–3 problems after practice.</p>'
    + '<a class="assess" target="_blank" rel="noopener" href="'+DATA.links.concepts+'">🔗 Browse Problems by Concept (LIVE) <span class="arr">↗</span></a></div>';

  h += '<div class="card"><button class="tbtn" onclick="goUnit('+ui+')">← Back to Unit '+DATA.units[ui].number+'</button></div>';
  main.innerHTML = h; window.scrollTo(0,0);
}

function renderLab(l){
  let h = '<div class="ls-head"><div class="lid">APPENDIX A · '+l.id+'</div><h2>'+esc(l.title)+'</h2>';
  if(l.studentsWill) h += '<div class="cov">'+fmt(l.studentsWill)+'</div>';
  h += '</div>';

  if(l.warmup.ask || l.warmup.instruction){
    h += '<div class="card"><h3>Warm-up / Diagnostic</h3>';
    if(l.warmup.ask) h += '<div class="qa"><div class="q">'+fmt(l.warmup.ask)+'</div></div>';
    if(l.warmup.instruction) h += '<p class="note" style="margin:0">'+fmt(l.warmup.instruction)+'</p>';
    h += '</div>';
  }

  if(l.methods.length){
    h += '<div class="card"><h3>Teaching & Demonstration</h3>';
    l.methods.forEach(m=>{
      h += '<div class="method"><div class="mname">'+esc(m.name)+'</div>';
      if(m.teach) h += '<div class="fld"><div class="k">Explanation</div>'+fmt(m.teach)+'</div>';
      if(m.why) h += '<div class="fld"><div class="k">Why It Works</div>'+fmt(m.why)+'</div>';
      if(m.example.q){ h += '<div class="fld"><div class="k">Example</div><div class="qa" style="margin-top:6px"><div class="q">'+fmt(m.example.q)+'</div>'; if(m.example.sol) h += ans(m.example.sol); h += '</div></div>'; }
      if(m.mistake) h += '<div class="mistake"><b>Common mistake: </b>'+fmt(m.mistake)+'</div>';
      h += '</div>';
    });
    h += '</div>';
  }

  if(l.questions.length){
    h += '<div class="card"><h3>Nine Original Exercises</h3>';
    const groups = {};
    l.questions.forEach(qq=>{ (groups[qq.tier]=groups[qq.tier]||[]).push(qq); });
    Object.keys(groups).forEach(tier=>{
      h += '<div class="tierhead">'+esc(tier)+'</div><ul class="qlist">';
      groups[tier].forEach(qq=>{ h += '<li><span class="qn">'+qq.n+'</span><span>'+fmt(qq.q)+'</span></li>'; });
      h += '</ul>';
    });
    h += '</div>';
  }

  if(l.answerKey.length){
    h += '<div class="card"><h3>Answer</h3>';
    l.answerKey.forEach(a=>{
      h += '<div class="qa"><div class="q" style="font-family:var(--mono);color:var(--accent)">#'+a.n+'</div>';
      h += ans(a.a);
      h += '</div>';
    });
    h += '</div>';
  }

  if(l.assessment.length){
    h += '<div class="card"><h3>Past Contest Assessment</h3>';
    l.assessment.forEach(a=>{
      h += '<a class="assess" target="_blank" rel="noopener" href="'+(a.url||'#')+'">'+esc(a.text)+' <span class="arr">↗</span></a>';
    });
    h += '</div>';
  }

  h += '<div class="card"><button class="tbtn" onclick="goOverview()">← Back to Course Overview</button></div>';
  main.innerHTML = h; window.scrollTo(0,0);
}

function renderAbout(){
  let h = '<div class="hero"><div class="kicker">About</div><h2>Sources & Notes</h2></div><div class="card">';
  DATA.sourceNotes.forEach(s=>{ h += '<p style="margin:0 0 12px;font-size:14.5px">'+esc(s)+'</p>'; });
  h += '<p>The original bridge problems develop the transition from basic skills to independent modeling. Selected historical problems are linked within the lessons, with prerequisites. References include the <a target="_blank" rel="noopener" href="https://live.poshenloh.com/past-contests/amc8/2016">2016</a>, <a target="_blank" rel="noopener" href="https://live.poshenloh.com/past-contests/amc8/2018">2018</a>, <a target="_blank" rel="noopener" href="https://live.poshenloh.com/past-contests/amc8/2019">2019</a>, <a target="_blank" rel="noopener" href="https://live.poshenloh.com/past-contests/amc8/2020">2020</a>, <a target="_blank" rel="noopener" href="https://live.poshenloh.com/past-contests/amc8/2022">2022</a>, and <a target="_blank" rel="noopener" href="https://maa.org/wp-content/uploads/2024/08/2023-Problems-AMC8-PDF.pdf">2023 AMC 8</a> informed the progression. Levels 1–3 describe the teaching sequence, not official ratings. Keep a paper unseen if you plan to use it as a full mock exam.</p>';
  h += '<div class="rule">Historical contest statements are accessed through links to the MAA-authorized LIVE problem bank by Po-Shen Loh. Real problems may require additional techniques from other units; use them to assess transfer after teaching the prerequisites.</div>';
  h += '<p><a target="_blank" rel="noopener" href="'+DATA.links.pastContests+'">🔗 Past AMC 8 Contests</a> · '
    + '<a target="_blank" rel="noopener" href="'+DATA.links.concepts+'">🔗 Browse by Concept</a> · '
    + '<a target="_blank" rel="noopener" href="'+DATA.links.maa+'">🔗 Official MAA AMC</a></p>';
  h += '</div>';
  main.innerHTML = h; window.scrollTo(0,0);
}

/* ---------- init ---------- */
buildNav();
routeFromHash();
if(!state.view || state.view==='overview') { renderOverview(); }
</script>
</body>
</html>
"""


def load_clarity_audit(data):
    lessons = {}
    labs = {}
    for name in ('clarity_u1_u3.json', 'clarity_u4_u5.json', 'clarity_u6_u10.json'):
        with open(os.path.join(HERE, name), encoding='utf-8') as f:
            audit = json.load(f)
        for key, combined in (('lessons', lessons), ('labs', labs)):
            if combined.keys() & audit[key].keys():
                raise ValueError('Duplicate wording-audit IDs: ' + name)
            combined.update(audit[key])
    expected_lessons = {l['id'] for u in data['units'] for l in u['lessons']}
    expected_labs = {l['id'] for l in data['labs']}
    if lessons.keys() != expected_lessons or labs.keys() != expected_labs:
        raise ValueError('Wording audit must cover every lesson and number-theory lab')
    for unit in data['units']:
        for i, original in enumerate(unit['lessons']):
            revised = lessons[original['id']]
            if revised.get('id') != original['id'] or revised.keys() != original.keys():
                raise ValueError('Wording audit changed lesson structure: ' + original['id'])
            unit['lessons'][i] = revised
    for i, original in enumerate(data['labs']):
        revised = labs[original['id']]
        if revised.get('id') != original['id'] or revised.keys() != original.keys():
            raise ValueError('Wording audit changed lab structure: ' + original['id'])
        data['labs'][i] = revised
    return data


def load_bridges(data):
    with open(os.path.join(HERE, 'past_connections.json'), encoding='utf-8') as f:
        connections = json.load(f)
    bridges = {}
    for name in ('bridge_u1_u3.json', 'bridge_u4_u5.json', 'bridge_u6_u10.json'):
        with open(os.path.join(HERE, name), encoding='utf-8') as f:
            part = json.load(f)
        if bridges.keys() & part.keys():
            raise ValueError('Duplicate bridge lesson IDs')
        bridges.update(part)
    ids = {l['id'] for u in data['units'] for l in u['lessons']}
    if ids != bridges.keys():
        raise ValueError('Bridge coverage mismatch: ' + str(ids ^ bridges.keys()))
    for u in data['units']:
        for lesson in u['lessons']:
            b = dict(bridges[lesson['id']])
            refs = b.get('references', []) + connections.get(lesson['id'], [])
            b['references'] = list({(r['year'], r['problem']): r for r in refs}.values())
            if not isinstance(b.get('goal'), str) or not b['goal'].strip():
                raise ValueError('Missing bridge goal: ' + lesson['id'])
            expected_levels = [1,1,2,2,3,3] if u['number'] == 10 else [1,1,1,2,2,2,3,3,3]
            if len(b['examples']) != 2 or [q['level'] for q in b['practice']] != expected_levels:
                raise ValueError('Invalid bridge progression: ' + lesson['id'])
            for q in b['examples'] + b['practice']:
                for key in ('q', 'hint', 'solution', 'trap'):
                    if not isinstance(q.get(key), str) or not q[key].strip():
                        raise ValueError('Missing bridge field: ' + lesson['id'] + '/' + key)
            for q in b['practice']:
                if not q.get('bigHint', '').strip():
                    raise ValueError('Missing big hint: ' + lesson['id'])
            for ref in b.get('references', []):
                expected_url = f"https://live.poshenloh.com/past-contests/amc8/{ref['year']}/problem/{ref['problem']}"
                if ref.get('url') != expected_url or not 1 <= ref['problem'] <= 25:
                    raise ValueError('Invalid past-paper reference: ' + lesson['id'])
                if not ref.get('connection', '').strip() or not ref.get('prerequisites', '').strip():
                    raise ValueError('Incomplete past-paper reference: ' + lesson['id'])
            lesson['bridge'] = b
    return data


def main():
    data = load_bridges(load_clarity_audit(build_data()))
    data['bridgeVersion'] = '2026-11-11-v2-clarity-en'
    if re.search(r'[\u4e00-\u9fff]', TEMPLATE + json.dumps(data, ensure_ascii=False)):
        raise ValueError('Translate all website content into English before publishing.')
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    json_str = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    html = TEMPLATE.replace("__DATA__", json_str)
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)

    # ---- verification stats ----
    nlessons = sum(len(u["lessons"]) for u in data["units"])
    nlabs = len(data["labs"])
    print("units:", len(data["units"]))
    print("lessons:", nlessons)
    print("labs:", nlabs)
    print("weeks:", len(data["overview"]["weeks"]))
    print("pacing rows:", len(data["overview"]["pacing"]))
    # field completeness
    missing = []
    for u in data["units"]:
        for l in u["lessons"]:
            for k in ("coverage", "learningTarget", "why", "commonMistake"):
                if not l[k].strip():
                    missing.append((l["id"], k))
            if not l["examples"]:
                missing.append((l["id"], "examples"))
            for t in ("easy", "medium", "challenge"):
                if not l["practice"][t].strip():
                    missing.append((l["id"], "practice." + t))
                if not l["answers"][t].strip():
                    missing.append((l["id"], "answers." + t))
    for lb in data["labs"]:
        if not lb["studentsWill"]: missing.append((lb["id"], "studentsWill"))
        if len(lb["methods"]) != 3: missing.append((lb["id"], "methods=" + str(len(lb["methods"]))))
        if len(lb["questions"]) != 9: missing.append((lb["id"], "questions=" + str(len(lb["questions"]))))
        if len(lb["answerKey"]) != 9: missing.append((lb["id"], "answerKey=" + str(len(lb["answerKey"]))))
    print("missing fields:", len(missing))
    for m in missing[:40]:
        print("   ", m)
    print("HTML written:", OUT_HTML, os.path.getsize(OUT_HTML), "bytes")
    print("JSON written:", OUT_JSON)


if __name__ == "__main__":
    main()
