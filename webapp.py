"""
Proof-check website - upload temple entries (PDF / Word) in the browser and get the
checklist report plus a marked copy to download.

Start:   python webapp.py            (on Render this is the start command)
Open:    http://localhost:8000        on this PC
         http://<this PC's IP>:8000   from other computers on the same network

The AI review uses GEMINI_API_KEY, with GROQ_API_KEY as backup, from the .env file (or the environment,
e.g. on Render).
Uploaded files and results are kept in the web_jobs folder next to this script.
"""
import json
import os
import queue
import re
import socket
import sys
import threading
import time
import traceback
import uuid
from pathlib import Path

from flask import Flask, abort, jsonify, request, send_from_directory

import proofcheck as pc

HERE = Path(__file__).resolve().parent
JOBS_DIR = HERE / "web_jobs"
PORT = int(os.environ.get("PORT", 8000))     # Render sets PORT
MAX_UPLOAD_MB = 200

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024

jobs = {}                       # job id -> state shown to the browser
work = queue.Queue()            # one job at a time: keeps within the Groq rate limit
ai_lock = threading.Lock()
edit_lock = threading.Lock()    # one save of edited suggestions at a time
_ai = None


_ai_error = None


def ai_ready():
    """True if the AI checker could be set up (credentials found, model reachable)."""
    global _ai_error
    if _ai is None and _ai_error is None:
        try:
            get_ai()
        except (SystemExit, ImportError) as e:      # AIChecker exits with a message when it cannot start
            _ai_error = str(e) or "AI not available"
    return _ai is not None


def get_ai():
    """One shared AI checker, so its cache is reused by every upload."""
    global _ai
    with ai_lock:
        if _ai is None:
            _ai = pc.AIChecker(HERE / ".proofcheck_ai_cache.json")
        return _ai


def save_ai_cache():
    if _ai is not None:
        with ai_lock:
            _ai.cache_path.write_text(json.dumps(_ai.cache, indent=1), encoding="utf-8")


def safe_name(name):
    name = Path(name.replace("\\", "/")).name
    name = re.sub(r'[<>:"|?*\x00-\x1f]', "_", name).strip(". ")
    return name or "upload"


LINE_RE = re.compile(r"^\s+\[(ERROR|WARN|OK|INFO)\]\s+(.*?)(?:\s{2}\[(.+)\])?$")


def parse_report(rep):
    """Turn the text report into sections of issues for the page."""
    sections, cur, lines = [], None, rep.text().split("\n")   # AI results are multi-line blocks
    for n, line in enumerate(lines):
        if n + 1 < len(lines) and lines[n + 1].startswith("---") and line.strip():
            cur = {"title": line.strip(), "items": []}
            sections.append(cur)
            continue
        m = LINE_RE.match(line)
        if m:
            if cur is None:
                cur = {"title": "General", "items": []}
                sections.append(cur)
            cur["items"].append({"level": m.group(1), "text": m.group(2), "where": m.group(3) or ""})
        elif line.startswith("  ") and line.strip() and cur is None:
            pass                                   # notes printed before the first heading
    return sections


def run_job(job_id):
    job = jobs[job_id]
    folder = JOBS_DIR / job_id
    ai = None
    if job["ai"]:
        try:
            ai = get_ai()
            usage_before = dict(ai.usage)
        except SystemExit as e:                    # no key: carry on without the AI
            job["note"] = f"AI review skipped: {e}"
    job["status"] = "running"
    job["started"] = time.time()
    for f in job["files"]:
        f["status"] = "running"
        src = folder / f["name"]
        word = src.suffix.lower() in pc.WORD_TYPES
        marked_name = f"{src.stem}_marked{'.docx' if word else '.pdf'}"
        try:
            rep = (pc.check_word if word else pc.check_pdf)(str(src), False, ai, str(folder / marked_name))
            report_name = f"{src.stem}_proofcheck.txt"
            (folder / report_name).write_text(rep.text(), encoding="utf-8")
            f.update(status="done", errors=rep.counts["ERROR"], warnings=rep.counts["WARN"],
                     sections=parse_report(rep), report=report_name,
                     marked=marked_name if (folder / marked_name).exists() else None)
        except Exception as e:                     # one bad file must not stop the others
            traceback.print_exc()
            f.update(status="failed", error=f"{type(e).__name__}: {e}")
        save_ai_cache()
    if ai:
        print(f"Job {job_id}: " + ai.usage_text(since=usage_before))
    job["status"] = "done"
    job["finished"] = time.time()


def worker():
    while True:
        job_id = work.get()
        try:
            run_job(job_id)
        except Exception as e:
            traceback.print_exc()
            jobs[job_id]["status"] = "done"
            jobs[job_id]["note"] = f"Unexpected error: {e}"


@app.get("/")
def index():
    return PAGE.replace("__AI_READY__", "true" if ai_ready() else "false") \
               .replace("__MAX_MB__", str(MAX_UPLOAD_MB))


@app.post("/api/check")
def check():
    uploads = [u for u in request.files.getlist("files") if u and u.filename]
    if not uploads:
        return jsonify(error="Choose at least one PDF or Word file."), 400
    job_id = uuid.uuid4().hex[:12]
    folder = JOBS_DIR / job_id
    folder.mkdir(parents=True)
    files, skipped, used = [], [], set()
    for u in uploads:
        name = safe_name(u.filename)
        if Path(name).suffix.lower() not in pc.INPUT_TYPES:
            skipped.append(name)
            continue
        base, k = name, 2
        while name.lower() in used:                # two uploads with the same name
            name = f"{Path(base).stem} ({k}){Path(base).suffix}"
            k += 1
        used.add(name.lower())
        u.save(folder / name)
        files.append({"name": name, "status": "waiting"})
    if not files:
        return jsonify(error="Only PDF, .docx and .doc files can be checked."), 400
    jobs[job_id] = {"id": job_id, "status": "queued", "ai": request.form.get("ai") == "1" and ai_ready(),
                    "files": files, "skipped": skipped, "created": time.time(), "note": ""}
    work.put(job_id)
    return jsonify(id=job_id)


@app.get("/api/job/<job_id>")
def job_status(job_id):
    job = jobs.get(job_id)
    if job is None:
        abort(404)
    ahead = sum(1 for j in jobs.values() if j["status"] == "queued" and j["created"] < job["created"])
    return jsonify(dict(job, ahead=ahead, now=time.time()))


LEVEL_TAGS = {"ERROR": "[ERROR]", "WARN": "[WARN] ", "OK": "[OK]   ", "INFO": "[INFO] "}


def clean_sections(data):
    """The edited issue list sent by the page, checked and trimmed; None if it is malformed."""
    if not isinstance(data, list) or len(data) > 500:
        return None
    out = []
    for s in data:
        if not isinstance(s, dict) or not isinstance(s.get("items"), list) or len(s["items"]) > 1000:
            return None
        items = []
        for it in s["items"]:
            if not isinstance(it, dict) or it.get("level") not in LEVEL_TAGS:
                return None
            text = " ".join(str(it.get("text", "")).split())[:2000]
            if text:
                items.append({"level": it["level"], "text": text, "where": str(it.get("where", ""))[:300]})
        out.append({"title": " ".join(str(s.get("title", "")).split())[:300], "items": items})
    return out


def write_report(folder, f):
    """Rewrite the downloadable report from the (edited) issue list."""
    errors = sum(it["level"] == "ERROR" for s in f["sections"] for it in s["items"])
    warnings = sum(it["level"] == "WARN" for s in f["sections"] for it in s["items"])
    lines = ["=" * 78, f"PROOF-CHECK: {f['name']}   (edited on the website)", "=" * 78]
    for s in f["sections"]:
        lines += ["", s["title"], "-" * len(s["title"])]
        lines += [f"  {LEVEL_TAGS[it['level']]} {it['text']}" + (f"  [{it['where']}]" if it["where"] else "")
                  for it in s["items"]]
    lines += ["", f"SUMMARY: {errors} error(s), {warnings} warning(s)"]
    (folder / f["report"]).write_text("\n".join(lines), encoding="utf-8")
    f.update(errors=errors, warnings=warnings, edited=True)


@app.post("/api/job/<job_id>/file/<int:n>")
def save_edits(job_id, n):
    """Save the suggestions as edited on the page (removed, changed or added ones)."""
    job = jobs.get(job_id)
    if job is None or not 0 <= n < len(job["files"]) or job["files"][n]["status"] != "done":
        abort(404)
    sections = clean_sections((request.get_json(silent=True) or {}).get("sections"))
    if sections is None:
        return jsonify(error="Could not read the edited list."), 400
    f = job["files"][n]
    with edit_lock:
        f["sections"] = sections
        write_report(JOBS_DIR / job_id, f)
    return jsonify(errors=f["errors"], warnings=f["warnings"])


@app.get("/download/<job_id>/<path:name>")
def download(job_id, name):
    if job_id not in jobs or not re.fullmatch(r"[0-9a-f]{12}", job_id):
        abort(404)
    return send_from_directory(JOBS_DIR / job_id, safe_name(name), as_attachment=True)


@app.errorhandler(413)
def too_big(_):
    return jsonify(error=f"Upload is larger than {MAX_UPLOAD_MB} MB."), 413


PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Temple entry proof-check</title>
<style>
  :root{--bg:#f6f5f2;--card:#fff;--ink:#1f2328;--muted:#656d76;--line:#e3e1dc;--accent:#9a3412;
        --err:#b42318;--errbg:#fdecea;--warn:#8a5a00;--warnbg:#fff6db;--ok:#1a7f37;--okbg:#e9f7ee;--info:#475467;--infobg:#f1f3f5}
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 "Segoe UI",system-ui,sans-serif}
  header{background:#fff;border-bottom:1px solid var(--line)}
  .wrap{max-width:1000px;margin:0 auto;padding:0 20px}
  header .wrap{display:flex;align-items:baseline;gap:14px;padding-top:18px;padding-bottom:16px}
  h1{font-size:20px;margin:0}
  header p{margin:0;color:var(--muted);font-size:14px}
  main{padding:24px 0 60px}
  .card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:20px;margin-bottom:18px}
  #drop{border:2px dashed #c9c5bd;border-radius:10px;padding:34px 20px;text-align:center;cursor:pointer;transition:.15s}
  #drop.over{border-color:var(--accent);background:#fff7f2}
  #drop strong{display:block;font-size:16px;margin-bottom:4px}
  #drop span{color:var(--muted);font-size:14px}
  #chosen{margin:12px 0 0;padding:0;list-style:none;font-size:14px}
  #chosen li{padding:4px 0;border-bottom:1px solid var(--line)}
  .row{display:flex;align-items:center;gap:16px;flex-wrap:wrap;margin-top:16px}
  label.ai{display:flex;gap:8px;align-items:flex-start;font-size:14px;max-width:620px}
  label.ai small{color:var(--muted);display:block}
  button{background:var(--accent);color:#fff;border:0;border-radius:8px;padding:10px 20px;font:inherit;font-weight:600;cursor:pointer}
  button:disabled{background:#c9c5bd;cursor:default}
  .msg{color:var(--err);font-size:14px;margin-top:10px}
  .file h2{font-size:17px;margin:0 0 4px;word-break:break-word}
  .meta{color:var(--muted);font-size:14px;display:flex;gap:14px;flex-wrap:wrap;align-items:center}
  .pill{border-radius:999px;padding:1px 10px;font-size:13px;font-weight:600}
  .pill.e{background:var(--errbg);color:var(--err)} .pill.w{background:var(--warnbg);color:var(--warn)}
  .dl{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0 4px}
  .dl a{border:1px solid var(--line);border-radius:8px;padding:7px 14px;color:var(--ink);text-decoration:none;font-size:14px;background:#fafaf8}
  .dl a:hover{border-color:var(--accent)}
  .filters{display:flex;gap:6px;margin:14px 0 4px}
  .filters button{background:#fff;color:var(--ink);border:1px solid var(--line);padding:5px 12px;font-weight:500;font-size:13px}
  .filters button.on{background:var(--ink);color:#fff;border-color:var(--ink)}
  details{border-top:1px solid var(--line);padding:10px 0}
  summary{cursor:pointer;font-weight:600;list-style:none;display:flex;justify-content:space-between;gap:10px}
  summary::-webkit-details-marker{display:none}
  summary .c{font-weight:500;font-size:13px;color:var(--muted);white-space:nowrap}
  ul.issues{list-style:none;margin:10px 0 0;padding:0}
  ul.issues li{display:grid;grid-template-columns:64px 1fr;gap:10px;padding:7px 0;border-bottom:1px dashed var(--line);font-size:14px}
  ul.issues li:last-child{border-bottom:0}
  .tag{font-size:11px;font-weight:700;text-transform:uppercase;border-radius:5px;padding:2px 0;text-align:center;height:fit-content}
  .ERROR .tag{background:var(--errbg);color:var(--err)} .WARN .tag{background:var(--warnbg);color:var(--warn)}
  .OK .tag{background:var(--okbg);color:var(--ok)} .INFO .tag{background:var(--infobg);color:var(--info)}
  .where{display:block;color:var(--muted);font-size:13px;margin-top:2px}
  .editable ul.issues li{grid-template-columns:64px 1fr 28px}
  .editable .t{outline:none;border-radius:4px;padding:1px 3px;margin:-1px -3px;display:inline-block;min-width:40px}
  .editable .t:hover{background:#f4f2ee} .editable .t:focus{background:#fff;box-shadow:0 0 0 2px var(--accent)}
  .editable .ERROR .tag,.editable .WARN .tag{cursor:pointer}
  .x{background:none;color:var(--muted);border:0;padding:0 4px;font-size:18px;line-height:1;font-weight:400;height:fit-content}
  .x:hover{color:var(--err);background:none}
  .addrow{display:flex;gap:8px;margin-top:8px;flex-wrap:wrap}
  .addrow select,.addrow input{font:inherit;font-size:14px;border:1px solid var(--line);border-radius:6px;padding:5px 8px;background:#fff}
  .addrow input{flex:1;min-width:200px}
  .addrow button{padding:5px 14px;font-size:14px}
  .saved{font-size:13px;color:var(--muted)} .saved.bad{color:var(--err)}
  .edithelp{font-size:13px;color:var(--muted);margin:6px 0 0}
  .hide-WARN .WARN,.hide-OK .OK,.hide-INFO .INFO{display:none}
  .status{display:flex;align-items:center;gap:10px;color:var(--muted);font-size:14px}
  .spin{width:16px;height:16px;border:2px solid var(--line);border-top-color:var(--accent);border-radius:50%;animation:s 1s linear infinite}
  @keyframes s{to{transform:rotate(360deg)}}
  .failed{color:var(--err)}
  .help{font-size:14px;color:var(--muted)}
  .help b{color:var(--ink)}
</style>
</head>
<body>
<header><div class="wrap"><h1>Temple entry proof-check</h1><p>Temples of Kerala &middot; data-entry checklist</p></div></header>
<main class="wrap">
  <section class="card">
    <div id="drop" tabindex="0">
      <strong>Drop PDF or Word files here</strong>
      <span>or click to choose &middot; .pdf, .docx, .doc &middot; several at once is fine</span>
      <input id="pick" type="file" multiple accept=".pdf,.docx,.doc" hidden>
    </div>
    <ul id="chosen"></ul>
    <div class="row">
      <button id="go" disabled>Check files</button>
      <label class="ai"><input type="checkbox" id="ai">
        <span>AI review (section order, history vs legend, unverified claims, wording)
          <small id="aiNote">Takes about a minute per temple.</small></span></label>
    </div>
    <div class="msg" id="msg"></div>
  </section>
  <div id="results"></div>
  <section class="card help">
    <b>How to read the results.</b> Red = must fix, yellow = should check. When the check is finished you can edit
    the list: click a suggestion to change it, &times; to remove it, or add your own under any temple; the
    downloaded report follows your edits. Download the <b>marked copy</b> to see each
    issue highlighted in the document itself: in Word every highlight has a comment in the margin; in the PDF click a
    highlight or note. PDF locations are viewer page numbers (p12); Word locations are paragraph numbers.
    Font sizes and colours are not checked.
  </section>
</main>
<script>
const AI_READY = __AI_READY__, MAX_MB = __MAX_MB__;
const $ = s => document.querySelector(s);
let chosen = [];
const ai = $("#ai");
if (!AI_READY) { ai.disabled = true; $("#aiNote").textContent = "Not available: no Gemini key on the server (add GEMINI_API_KEY to .env, then restart the website)."; }
else ai.checked = true;

function esc(s){return String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]))}
function showChosen(){
  $("#chosen").innerHTML = chosen.map(f=>`<li>${esc(f.name)} <span style="color:var(--muted)">(${(f.size/1048576).toFixed(1)} MB)</span></li>`).join("");
  $("#go").disabled = !chosen.length;
}
function add(list){
  for (const f of list) if (/\.(pdf|docx|doc)$/i.test(f.name) && !chosen.some(c=>c.name===f.name && c.size===f.size)) chosen.push(f);
  showChosen();
}
const drop = $("#drop"), pick = $("#pick");
drop.onclick = () => pick.click();
drop.onkeydown = e => { if (e.key==="Enter"||e.key===" ") pick.click(); };
pick.onchange = () => { add(pick.files); pick.value=""; };
["dragenter","dragover"].forEach(t=>drop.addEventListener(t,e=>{e.preventDefault();drop.classList.add("over")}));
["dragleave","drop"].forEach(t=>drop.addEventListener(t,e=>{e.preventDefault();drop.classList.remove("over")}));
drop.addEventListener("drop", e => add(e.dataTransfer.files));

$("#go").onclick = async () => {
  $("#msg").textContent = "";
  const total = chosen.reduce((a,f)=>a+f.size,0);
  if (total > MAX_MB*1048576) { $("#msg").textContent = `Too large: keep one upload under ${MAX_MB} MB.`; return; }
  const fd = new FormData();
  chosen.forEach(f=>fd.append("files", f));
  fd.append("ai", ai.checked ? "1" : "0");
  $("#go").disabled = true; $("#go").textContent = "Uploading...";
  try {
    const r = await fetch("/api/check", {method:"POST", body:fd});
    const d = await r.json();
    if (!r.ok) throw new Error(d.error || "Upload failed");
    chosen = []; showChosen();
    const box = document.createElement("div"); box.id = "job-"+d.id;
    $("#results").prepend(box);
    poll(d.id, box);
  } catch (e) { $("#msg").textContent = e.message; }
  $("#go").textContent = "Check files"; $("#go").disabled = !chosen.length;
};

async function poll(id, box){
  let job;
  try { job = await (await fetch("/api/job/"+id)).json(); }
  catch { setTimeout(()=>poll(id,box), 4000); return; }
  render(job, box);
  if (job.status !== "done") setTimeout(()=>poll(id, box), 3000);
}

function render(job, box){
  const mins = s => s<60 ? `${Math.round(s)} s` : `${Math.floor(s/60)} min ${Math.round(s%60)} s`;
  box.innerHTML = (job.note ? `<div class="card msg">${esc(job.note)}</div>` : "") +
    (job.skipped.length ? `<div class="card msg">Skipped (not PDF or Word): ${job.skipped.map(esc).join(", ")}</div>` : "") +
    job.files.map((f, n) => fileCard(job, f, n, mins)).join("");
  box.querySelectorAll(".filters button").forEach(b => b.onclick = () => {
    const card = b.closest(".file");
    card.querySelectorAll(".filters button").forEach(x=>x.classList.toggle("on", x===b));
    card.classList.toggle("hide-WARN", b.dataset.f==="e");
    card.classList.toggle("hide-OK", b.dataset.f!=="all");
    card.classList.toggle("hide-INFO", b.dataset.f!=="all");
  });
}

function fileCard(job, f, n, mins){
  const head = `<h2>${esc(f.name)}</h2>`;
  if (f.status === "waiting" || f.status === "running") {
    const ahead = job.status === "queued" && job.ahead ? ` &middot; ${job.ahead} upload(s) ahead in the queue` : "";
    const el = job.started && f.status==="running" ? ` &middot; ${mins(job.now - job.started)}` : "";
    const what = f.status==="running" ? (job.ai ? "Checking with AI review (about a minute per temple)" : "Checking") : "Waiting";
    return `<section class="card file">${head}<div class="status"><div class="spin"></div>${what}${el}${ahead}</div></section>`;
  }
  if (f.status === "failed") return `<section class="card file">${head}<div class="failed">Could not check this file: ${esc(f.error)}</div></section>`;
  const dl = `/download/${job.id}/`;
  const editable = job.status === "done";          // edit once every file of the upload is checked
  const secs = f.sections.map(s => {
    const e = s.items.filter(x=>x.level==="ERROR").length, w = s.items.filter(x=>x.level==="WARN").length;
    const items = s.items.map(x => itemHtml(x, editable)).join("");
    const add = editable ? `<div class="addrow"><select><option value="ERROR">Error</option><option value="WARN">Warn</option></select>
        <input placeholder="Add a suggestion for this section..." maxlength="2000"><button class="addbtn">Add</button></div>` : "";
    return `<details data-title="${esc(s.title)}" ${e||w||editable ? "open" : ""}><summary><span>${esc(s.title)}</span><span class="c">${e} error(s) &middot; ${w} warning(s)</span></summary><ul class="issues">${items}</ul>${add}</details>`;
  }).join("");
  return `<section class="card file hide-OK hide-INFO${editable?" editable":""}" data-job="${job.id}" data-n="${n}">${head}
    <div class="meta"><span class="pill e">${f.errors} error(s)</span><span class="pill w">${f.warnings} warning(s)</span>
      ${job.ai ? "<span>with AI review</span>" : "<span>without AI review</span>"}<span class="saved">${f.edited?"Edited":""}</span></div>
    <div class="dl">${f.marked?`<a href="${dl}${encodeURIComponent(f.marked)}">Download marked copy</a>`:""}
      <a href="${dl}${encodeURIComponent(f.report)}">Download report (.txt)</a></div>
    ${editable ? `<p class="edithelp">Click a suggestion to change its text, &times; to remove it, or Error/Warn to switch its level.
      Changes are saved straight away and go into the downloaded report (the marked copy is not changed).</p>` : ""}
    <div class="filters"><button data-f="ew" class="on">Errors &amp; warnings</button><button data-f="e">Errors only</button><button data-f="all">Everything</button></div>
    ${secs}</section>`;
}

function itemHtml(x, editable){
  const tag = x.level==="WARN" ? "Warn" : x.level==="ERROR" ? "Error" : x.level;
  return `<li class="${x.level}" data-level="${x.level}" data-where="${esc(x.where||"")}"><span class="tag">${tag}</span>
     <span><span class="t"${editable?' contenteditable="plaintext-only" spellcheck="true"':""}>${esc(x.text)}</span>${x.where?`<span class="where">${esc(x.where)}</span>`:""}</span>${editable?'<button class="x" title="Remove this suggestion">&times;</button>':""}</li>`;
}

// ---------------------------------------------------------------- editing
function collect(card){
  return [...card.querySelectorAll("details")].map(d => ({
    title: d.dataset.title,
    items: [...d.querySelectorAll("ul.issues li")].map(li => ({
      level: li.dataset.level, text: li.querySelector(".t").innerText.trim(), where: li.dataset.where}))
      .filter(it => it.text)}));
}
function recount(card){
  card.querySelectorAll("details").forEach(d => {
    const e = d.querySelectorAll("li.ERROR").length, w = d.querySelectorAll("li.WARN").length;
    d.querySelector("summary .c").innerHTML = `${e} error(s) &middot; ${w} warning(s)`;
  });
  card.querySelector(".pill.e").textContent = `${card.querySelectorAll("li.ERROR").length} error(s)`;
  card.querySelector(".pill.w").textContent = `${card.querySelectorAll("li.WARN").length} warning(s)`;
}
function save(card){
  recount(card);
  const st = card.querySelector(".saved"), body = JSON.stringify({sections: collect(card)});
  st.className = "saved"; st.textContent = "Saving...";
  card._chain = (card._chain || Promise.resolve()).then(async () => {
    try {
      const r = await fetch(`/api/job/${card.dataset.job}/file/${card.dataset.n}`,
                            {method:"POST", headers:{"Content-Type":"application/json"}, body});
      if (!r.ok) throw new Error((await r.json().catch(()=>({}))).error || "not saved");
      st.textContent = "All changes saved";
    } catch (e) { st.className = "saved bad"; st.textContent = "Could not save: " + e.message; }
  });
}
function addItem(row){
  const input = row.querySelector("input"), text = input.value.trim();
  if (!text) { input.focus(); return; }
  const ul = row.closest("details").querySelector("ul.issues");
  ul.insertAdjacentHTML("beforeend", itemHtml({level: row.querySelector("select").value, text, where: "Added by hand"}, true));
  input.value = "";
  save(row.closest(".file"));
}
const results = $("#results");
results.addEventListener("click", e => {
  const card = e.target.closest(".file.editable");
  if (!card) return;
  if (e.target.closest(".x")) { e.target.closest("li").remove(); save(card); }
  else if (e.target.closest(".addbtn")) addItem(e.target.closest(".addrow"));
  else if (e.target.classList.contains("tag")) {
    const li = e.target.closest("li");
    if (li.dataset.level !== "ERROR" && li.dataset.level !== "WARN") return;
    const lv = li.dataset.level === "ERROR" ? "WARN" : "ERROR";
    li.dataset.level = lv; li.className = lv; e.target.textContent = lv === "WARN" ? "Warn" : "Error";
    save(card);
  }
});
results.addEventListener("keydown", e => {
  if (e.key !== "Enter") return;
  if (e.target.classList.contains("t")) { e.preventDefault(); e.target.blur(); }
  else if (e.target.closest(".addrow") && e.target.tagName === "INPUT") { e.preventDefault(); addItem(e.target.closest(".addrow")); }
});
results.addEventListener("focusin", e => { if (e.target.classList.contains("t")) e.target._was = e.target.innerText; });
results.addEventListener("focusout", e => {
  const t = e.target;
  if (!t.classList.contains("t") || !t.closest(".file.editable")) return;
  const card = t.closest(".file");
  if (!t.innerText.trim()) { t.closest("li").remove(); save(card); }      // emptied: remove it
  else if (t.innerText !== t._was) save(card);
});
</script>
</body>
</html>
"""


def lan_address():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))           # no traffic is sent; finds this PC's network address
        ip = s.getsockname()[0]
        s.close()
        return ip
    except OSError:
        return None


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    JOBS_DIR.mkdir(exist_ok=True)
    threading.Thread(target=worker, daemon=True).start()
    ip = lan_address()
    print("Proof-check website is running.")
    print(f"  On this PC:            http://localhost:{PORT}")
    if ip:
        print(f"  From other computers:  http://{ip}:{PORT}   (same Wi-Fi / office network)")
    print("  AI review:", f"available ({_ai.model})" if ai_ready() else f"OFF - {_ai_error}")
    print("Keep this window open while people use it. Close it to stop the website.")
    from waitress import serve
    serve(app, host="0.0.0.0", port=PORT, threads=8)


if __name__ == "__main__":
    main()
