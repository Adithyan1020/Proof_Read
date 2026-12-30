"""
Proof-check website - upload temple entries (PDF / Word) in the browser and get the
checklist report plus a marked copy to download.

Start:   python webapp.py            (on Render this is the start command)
Open:    http://localhost:8000        on this PC
         http://<this PC's IP>:8000   from other computers on the same network

The AI review uses AICREDITS_API_KEY (Claude), with GROQ_API_KEY as free backup, from the .env file (or
the environment, e.g. on Render).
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
WRONG_FILE = HERE / "wrong_findings.jsonl"   # findings the editors marked as wrong, one per line
PORT = int(os.environ.get("PORT", 8000))     # Render sets PORT
MAX_UPLOAD_MB = 200

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024

jobs = {}                       # job id -> state shown to the browser
work = queue.Queue()            # one job at a time
ai_lock = threading.Lock()
edit_lock = threading.Lock()    # one save of edited suggestions at a time
wrong_lock = threading.Lock()   # one change to WRONG_FILE at a time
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
            _ai.save_cache()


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


def read_wrong():
    try:
        return [json.loads(line) for line in WRONG_FILE.read_text(encoding="utf-8").splitlines() if line.strip()]
    except FileNotFoundError:
        return []


@app.post("/api/job/<job_id>/file/<int:n>/wrong")
def mark_wrong(job_id, n):
    """Record a finding the editor says is wrong, so the checker can be corrected later."""
    job = jobs.get(job_id)
    if job is None or not 0 <= n < len(job["files"]) or job["files"][n]["status"] != "done":
        abort(404)
    data = request.get_json(silent=True)
    clean = clean_sections([data]) if isinstance(data, dict) else None
    if not clean or len(clean[0]["items"]) != 1:
        return jsonify(error="Could not read the finding."), 400
    entry = {"id": uuid.uuid4().hex[:12], "time": time.strftime("%Y-%m-%d %H:%M"), "document": job["files"][n]["name"],
             "temple": clean[0]["title"], "ai_review": job["ai"], **clean[0]["items"][0]}
    line = json.dumps(entry, ensure_ascii=False)
    with wrong_lock, WRONG_FILE.open("a", encoding="utf-8") as out:
        out.write(line + "\n")
    print("WRONG FINDING:", line, flush=True)        # also in the server log: Render's free plan loses files on restart
    return jsonify(id=entry["id"])


@app.delete("/api/wrong/<wrong_id>")
def undo_wrong(wrong_id):
    with wrong_lock:
        entries = read_wrong()
        kept = [e for e in entries if e["id"] != wrong_id]
        if len(kept) == len(entries):
            abort(404)
        WRONG_FILE.write_text("".join(json.dumps(e, ensure_ascii=False) + "\n" for e in kept), encoding="utf-8")
    print("WRONG FINDING UNDONE:", wrong_id, flush=True)
    return jsonify(ok=True)


@app.get("/wrong-findings")
def wrong_findings():
    """Download every finding marked as wrong."""
    with wrong_lock:
        text = json.dumps(read_wrong(), ensure_ascii=False, indent=1)
    return text, 200, {"Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store",
                       "Content-Disposition": "attachment; filename=wrong_findings.json"}


@app.get("/download/<job_id>/<path:name>")
def download(job_id, name):
    if job_id not in jobs or not re.fullmatch(r"[0-9a-f]{12}", job_id):
        abort(404)
    return send_from_directory(JOBS_DIR / job_id, safe_name(name), as_attachment=True)


@app.get("/cron")
def cron():
    """Small page for a cron service to open regularly, so Render's free plan does not put the site to sleep."""
    busy = sum(1 for j in list(jobs.values()) if j["status"] != "done")
    html = ('<!DOCTYPE html><html lang="en"><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width"><title>Proof-check status</title>'
            '<body style="font:16px/1.5 system-ui,sans-serif;margin:40px">'
            f'<h1 style="font-size:20px">OK</h1><p>Proof-check is running. Checks in progress: {busy}</p></body></html>')
    return html, 200, {"Cache-Control": "no-store"}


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
  :root{--bg:#f5f4f1;--card:#fff;--ink:#1f2328;--muted:#5f6670;--line:#e4e1db;--soft:#faf9f7;--accent:#9a3412;--accent2:#c2410c;
        --err:#b42318;--errbg:#fdecea;--warn:#8a5a00;--warnbg:#fff4d6;--ok:#1a7f37;--okbg:#e7f6ec;--info:#475467;--infobg:#eef1f4}
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.55 "Segoe UI",system-ui,-apple-system,sans-serif}
  button,input,select,textarea{font:inherit;color:inherit}
  .wrap{max-width:1040px;margin:0 auto;padding:0 20px}
  header{background:#fff;border-bottom:1px solid var(--line)}
  header .wrap{display:flex;align-items:center;justify-content:space-between;gap:16px;padding-top:16px;padding-bottom:14px;flex-wrap:wrap}
  h1{font-size:20px;margin:0}
  header p{margin:2px 0 0;color:var(--muted);font-size:14px}
  .linkbtn{background:none;border:0;color:var(--accent);cursor:pointer;padding:4px 2px;font-size:14px;text-decoration:underline;text-underline-offset:3px}
  .linkbtn:hover{color:var(--accent2)}
  main{padding:22px 0 60px}
  .card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:20px;margin-bottom:18px}
  .steps{display:flex;gap:18px;flex-wrap:wrap;margin:0 0 16px;padding:0;list-style:none;color:var(--muted);font-size:14px}
  .steps li{display:flex;align-items:center;gap:8px}
  .steps b{display:inline-grid;place-items:center;width:22px;height:22px;border-radius:50%;background:var(--ink);color:#fff;font-size:12px}
  #help{display:none;background:var(--soft);border:1px solid var(--line);border-radius:10px;padding:14px 18px;margin-bottom:16px;font-size:14px}
  #help.show{display:block}
  #help ul{margin:6px 0 0;padding-left:20px}
  #help li{margin:3px 0}
  /* upload */
  #drop{border:2px dashed #c9c4bb;border-radius:12px;padding:30px 20px;text-align:center;cursor:pointer;transition:.15s;background:var(--soft)}
  #drop:hover,#drop:focus{border-color:var(--accent);outline:none}
  #drop.over{border-color:var(--accent);background:#fff4ec}
  #drop svg{width:38px;height:38px;color:var(--accent);margin-bottom:6px}
  #drop strong{display:block;font-size:16px}
  #drop span{color:var(--muted);font-size:14px}
  .browse{color:var(--accent);text-decoration:underline;text-underline-offset:3px}
  #chosen{margin:14px 0 0;padding:0;list-style:none}
  #chosen li{display:flex;align-items:center;gap:10px;padding:8px 10px;border:1px solid var(--line);border-radius:8px;margin-bottom:6px;font-size:14px}
  #chosen .fn{flex:1;word-break:break-all}
  #chosen .sz{color:var(--muted);white-space:nowrap}
  .ext{font-size:11px;font-weight:700;border-radius:4px;padding:1px 6px;background:var(--infobg);color:var(--info);text-transform:uppercase}
  .ext.pdf{background:var(--errbg);color:var(--err)}
  .ext.doc,.ext.docx{background:#e6eefb;color:#1f4fa3}
  .iconbtn{background:none;border:0;border-radius:6px;color:var(--muted);cursor:pointer;padding:2px 7px;font-size:18px;line-height:1}
  .iconbtn:hover{background:#f0eee9;color:var(--err)}
  .options{display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:wrap;margin-top:16px}
  .switch{display:flex;gap:12px;align-items:flex-start;cursor:pointer;max-width:640px}
  .switch input{position:absolute;opacity:0}
  .track{flex:none;width:42px;height:24px;border-radius:12px;background:#cfcac1;position:relative;transition:.15s;margin-top:2px}
  .track::after{content:"";position:absolute;top:3px;left:3px;width:18px;height:18px;border-radius:50%;background:#fff;transition:.15s;box-shadow:0 1px 2px #0003}
  .switch input:checked+.track{background:var(--accent)}
  .switch input:checked+.track::after{left:21px}
  .switch input:focus-visible+.track{outline:2px solid var(--accent);outline-offset:2px}
  .switch input:disabled+.track{opacity:.5}
  .switch b{display:block;font-size:15px}
  .switch small{display:block;color:var(--muted);font-size:13px}
  .primary{background:var(--accent);color:#fff;border:0;border-radius:9px;padding:11px 24px;font-weight:600;cursor:pointer;font-size:15px}
  .primary:hover{background:var(--accent2)}
  .primary:disabled{background:#cfcac1;cursor:default}
  .msg{color:var(--err);font-size:14px;margin-top:10px}
  .msg:empty{display:none}
  .note{border-radius:10px;padding:10px 14px;font-size:14px;margin-bottom:14px;background:var(--warnbg);color:var(--warn)}
  /* file card */
  .file h2{font-size:18px;margin:0;word-break:break-word}
  .filehead{display:flex;justify-content:space-between;align-items:flex-start;gap:14px;flex-wrap:wrap}
  .sub{color:var(--muted);font-size:13px;margin-top:2px}
  .totals{display:flex;gap:8px;flex-wrap:wrap;margin-top:10px;align-items:center}
  .chip{border-radius:999px;padding:2px 11px;font-size:13px;font-weight:600;white-space:nowrap}
  .chip.e{background:var(--errbg);color:var(--err)} .chip.w{background:var(--warnbg);color:var(--warn)}
  .chip.ok{background:var(--okbg);color:var(--ok)} .chip.n{background:var(--infobg);color:var(--info);font-weight:500}
  .dl{display:flex;gap:8px;flex-wrap:wrap}
  .dl a{display:inline-flex;align-items:center;gap:6px;border:1px solid var(--line);border-radius:9px;padding:8px 14px;color:var(--ink);
        text-decoration:none;font-size:14px;background:#fff;font-weight:600}
  .dl a:hover{border-color:var(--accent);color:var(--accent)}
  .dl a.main{background:var(--ink);color:#fff;border-color:var(--ink)}
  .dl a.main:hover{background:#000;color:#fff}
  .dl svg{width:16px;height:16px}
  .toolbar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:16px 0 10px;padding-top:14px;border-top:1px solid var(--line)}
  .seg{display:inline-flex;border:1px solid var(--line);border-radius:9px;overflow:hidden}
  .seg button{background:#fff;border:0;border-right:1px solid var(--line);padding:6px 12px;cursor:pointer;font-size:13px}
  .seg button:last-child{border-right:0}
  .seg button.on{background:var(--ink);color:#fff}
  .search{flex:1;min-width:180px;border:1px solid var(--line);border-radius:9px;padding:6px 12px;font-size:14px}
  .search:focus,.addrow input:focus,textarea:focus{outline:2px solid var(--accent);outline-offset:-1px;border-color:transparent}
  .progress{display:flex;align-items:center;gap:10px;font-size:13px;color:var(--muted);margin:4px 0 8px}
  .bar{flex:1;max-width:240px;height:6px;background:var(--line);border-radius:3px;overflow:hidden}
  .bar i{display:block;height:100%;background:var(--ok);width:0;transition:.2s}
  .edithelp{font-size:13px;color:var(--muted);margin:0 0 8px}
  /* temple sections */
  details.sec{border:1px solid var(--line);border-left:5px solid var(--ok);border-radius:10px;margin-bottom:8px;background:#fff}
  details.sec.has-e{border-left-color:var(--err)} details.sec.has-w{border-left-color:#e0a800}
  details.sec>summary{cursor:pointer;list-style:none;display:flex;align-items:center;gap:12px;padding:10px 14px}
  details.sec>summary::-webkit-details-marker{display:none}
  .chev{flex:none;width:16px;height:16px;transition:.15s;color:var(--muted)}
  details.sec[open] .chev{transform:rotate(90deg)}
  .num{flex:none;font-weight:700;font-size:13px;background:var(--infobg);color:var(--info);border-radius:6px;padding:1px 8px}
  .tname{flex:1;font-weight:600;min-width:0}
  .tname small{display:block;font-weight:400;color:var(--muted);font-size:12px}
  .counts{display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end}
  .counts .chip{font-size:12px;padding:1px 9px}
  .secbody{padding:0 14px 12px 42px}
  ul.issues{list-style:none;margin:0;padding:0}
  ul.issues li{display:grid;grid-template-columns:22px 62px 1fr auto;gap:10px;align-items:start;padding:9px 0;border-top:1px solid #f0ede8;font-size:14px}
  ul.issues li:first-child{border-top:0}
  .fix{margin:3px 0 0;width:16px;height:16px;accent-color:var(--ok);cursor:pointer}
  .tag{font-size:11px;font-weight:700;text-transform:uppercase;border-radius:5px;padding:2px 0;text-align:center;letter-spacing:.02em;border:0}
  .ERROR .tag{background:var(--errbg);color:var(--err)} .WARN .tag{background:var(--warnbg);color:var(--warn)}
  .OK .tag{background:var(--okbg);color:var(--ok)} .INFO .tag{background:var(--infobg);color:var(--info)}
  .editable .ERROR .tag,.editable .WARN .tag{cursor:pointer}
  .editable .ERROR .tag:hover,.editable .WARN .tag:hover{outline:1px solid currentColor}
  .lbl{font-weight:600}
  .old{background:var(--errbg);color:var(--err);text-decoration:line-through;text-decoration-thickness:1px;border-radius:3px;padding:0 3px}
  .new{background:var(--okbg);color:var(--ok);border-radius:3px;padding:0 3px;font-weight:600}
  .arrow{color:var(--muted);margin:0 4px}
  .why{color:var(--muted)}
  .quote{font-style:italic;background:var(--soft);border-radius:3px;padding:0 3px}
  .where{display:inline-block;margin-top:3px;color:var(--muted);font-size:12px;background:var(--soft);border:1px solid var(--line);border-radius:5px;padding:0 6px}
  .acts{display:flex;gap:2px;opacity:.35;transition:.15s}
  li:hover .acts,li:focus-within .acts{opacity:1}
  .acts .iconbtn{font-size:15px;padding:3px 6px}
  .acts .iconbtn.ed:hover{color:var(--accent)}
  .acts .wrong{font-size:12px;font-weight:600;white-space:nowrap}
  li.fixed .txt{opacity:.5;text-decoration:line-through}
  li.fixed .tag{opacity:.5}
  textarea{width:100%;min-height:64px;border:1px solid var(--line);border-radius:7px;padding:6px 8px;font-size:14px;resize:vertical}
  .edhint{font-size:12px;color:var(--muted)}
  .addrow{display:none;gap:8px;margin-top:10px;flex-wrap:wrap}
  .addrow.show{display:flex}
  .addrow select,.addrow input{border:1px solid var(--line);border-radius:7px;padding:6px 8px;font-size:14px;background:#fff}
  .addrow input{flex:1;min-width:200px}
  .addrow .primary{padding:6px 16px;font-size:14px}
  .addlink{margin-top:6px}
  .empty{color:var(--muted);font-size:14px;padding:8px 0}
  .saved{font-size:13px;color:var(--muted)} .saved.bad{color:var(--err)}
  .hidden{display:none!important}
  .status{display:flex;align-items:center;gap:12px;color:var(--muted);font-size:14px;margin-top:12px}
  .status b{color:var(--ink);font-weight:600}
  .spin{flex:none;width:18px;height:18px;border:2px solid var(--line);border-top-color:var(--accent);border-radius:50%;animation:s 1s linear infinite}
  @keyframes s{to{transform:rotate(360deg)}}
  .failed{color:var(--err);margin-top:10px}
  #toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:var(--ink);color:#fff;border-radius:10px;padding:10px 16px;
         font-size:14px;display:flex;gap:14px;align-items:center;box-shadow:0 6px 20px #0003;z-index:9}
  #toast button{background:none;border:0;color:#ffb37a;font-weight:700;cursor:pointer}
  @media (max-width:640px){
    .secbody{padding:0 10px 10px}
    ul.issues li{grid-template-columns:20px 54px 1fr;}
    .acts{grid-column:3;opacity:1}
    .counts{display:none}
  }
</style>
</head>
<body>
<header><div class="wrap">
  <div><h1>Temple entry proof-check</h1><p>Temples of Kerala &middot; checks entries against the data-entry checklist</p></div>
  <button class="linkbtn" id="helpbtn" aria-expanded="false">How it works</button>
</div></header>
<main class="wrap">
  <div id="help">
    <b>How it works</b>
    <ul>
      <li><b>Red errors</b> are spelling mistakes, missing or misplaced full stops and commas, spacing mistakes, and words the book must not use (such as slave, demon, serpent god, monkey king or visitors), and the state named after the district (Kottayam district, Kerala): they must be fixed. <b>Yellow warnings</b> are everything else: check them, they may be fine for this temple.</li>
      <li>Download the <b>marked copy</b> to see every issue highlighted in the document itself. In a PDF, click a highlight to read its note; in Word, each highlight has a comment in the margin.</li>
      <li>Locations: <b>p12</b> is the page number shown in the PDF viewer; Word files show the paragraph number.</li>
      <li>Tick <b>&#10003;</b> next to an issue once you have fixed it, to keep track. Ticks are kept in this browser only.</li>
      <li>You can correct the list: <b>&#9998;</b> edits a suggestion, <b>&#128465;</b> removes it, clicking <b>Error/Warn</b> switches its level, and <b>+ Add a note</b> adds your own. The downloaded report follows your edits; the marked copy does not change.</li>
      <li>If the checker is mistaken, click <b>Wrong</b>: the finding leaves the list and is recorded, so the checker can be improved. Use <b>&#128465;</b> for a correct finding you simply do not need. <a href="/wrong-findings">Download the wrong findings</a>.</li>
      <li>Font sizes, colours and margins are not checked. Long sections are never flagged, only missing or too-short content.</li>
    </ul>
  </div>

  <section class="card">
    <ol class="steps"><li><b>1</b>Choose files</li><li><b>2</b>Check them</li><li><b>3</b>Fix the issues and download the marked copy</li></ol>
    <div id="drop" tabindex="0" role="button" aria-label="Choose PDF or Word files to check">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4m0 0-4 4m4-4 4 4"/><path d="M4 16v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>
      <strong>Drag PDF or Word files here</strong>
      <span>or <span class="browse">browse your computer</span> &middot; .pdf, .docx, .doc &middot; several at once is fine</span>
      <input id="pick" type="file" multiple accept=".pdf,.docx,.doc" hidden>
    </div>
    <ul id="chosen"></ul>
    <div class="options">
      <label class="switch"><input type="checkbox" id="ai"><span class="track"></span>
        <span><b>Thorough AI review</b><small id="aiNote">Recommended. Also checks section order, missing content, festivals, offerings, timings, history vs legend, contradictions, grammar and spelling. Takes about 15&ndash;30 seconds per temple.</small></span></label>
      <button class="primary" id="go" disabled>Check files</button>
    </div>
    <div class="msg" id="msg" role="alert"></div>
  </section>

  <div id="results" aria-live="polite"></div>
  <div class="hidden" id="clearwrap" style="text-align:center"><button class="linkbtn" id="clearall">Clear all results from this page</button></div>
</main>
<div id="toast" class="hidden" role="status"></div>

<script>
const AI_READY = __AI_READY__, MAX_MB = __MAX_MB__;
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const plural = (n, w) => `${n} ${w}${n === 1 ? "" : "s"}`;
const ICON = {
  chev: '<svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m9 6 6 6-6 6"/></svg>',
  down: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M12 4v12m0 0-4-4m4 4 4-4M5 20h14"/></svg>'
};

// ---------------------------------------------------------------- help
$("#helpbtn").onclick = () => {
  const open = $("#help").classList.toggle("show");
  $("#helpbtn").setAttribute("aria-expanded", open);
  $("#helpbtn").textContent = open ? "Hide help" : "How it works";
};

// ---------------------------------------------------------------- choosing files
let chosen = [];
const ai = $("#ai");
if (!AI_READY) {
  ai.disabled = true;
  $("#aiNote").textContent = "Not available on this server: no AI key is set. The basic checks still run.";
} else ai.checked = true;

function showChosen(){
  $("#chosen").innerHTML = chosen.map((f, i) => {
    const ext = f.name.split(".").pop().toLowerCase();
    return `<li><span class="ext ${ext}">${esc(ext)}</span><span class="fn">${esc(f.name)}</span>
      <span class="sz">${(f.size/1048576).toFixed(1)} MB</span>
      <button class="iconbtn" data-i="${i}" title="Remove this file" aria-label="Remove ${esc(f.name)}">&times;</button></li>`;
  }).join("");
  $("#go").disabled = !chosen.length;
  $("#go").textContent = chosen.length > 1 ? `Check ${chosen.length} files` : "Check file";
}
$("#chosen").onclick = e => {
  const b = e.target.closest("button[data-i]");
  if (b) { chosen.splice(+b.dataset.i, 1); showChosen(); }
};
function add(list){
  const bad = [];
  for (const f of list) {
    if (!/\.(pdf|docx|doc)$/i.test(f.name)) { bad.push(f.name); continue; }
    if (!chosen.some(c => c.name === f.name && c.size === f.size)) chosen.push(f);
  }
  $("#msg").textContent = bad.length ? `Not added (only PDF and Word files can be checked): ${bad.join(", ")}` : "";
  showChosen();
}
const drop = $("#drop"), pick = $("#pick");
drop.onclick = () => pick.click();
drop.onkeydown = e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); pick.click(); } };
pick.onchange = () => { add(pick.files); pick.value = ""; };
["dragenter","dragover"].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave","drop"].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", e => add(e.dataTransfer.files));

$("#go").onclick = async () => {
  $("#msg").textContent = "";
  const total = chosen.reduce((a, f) => a + f.size, 0);
  if (total > MAX_MB * 1048576) { $("#msg").textContent = `These files add up to more than ${MAX_MB} MB. Check them in smaller groups.`; return; }
  const fd = new FormData();
  chosen.forEach(f => fd.append("files", f));
  fd.append("ai", ai.checked ? "1" : "0");
  $("#go").disabled = true; $("#go").textContent = "Uploading...";
  try {
    const r = await fetch("/api/check", {method: "POST", body: fd});
    const d = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(d.error || "The upload did not work. Please try again.");
    chosen = []; showChosen();
    remember(d.id);
    startJob(d.id, true);
  } catch (e) {
    $("#msg").textContent = e.message === "Failed to fetch" ? "Could not reach the server. Is the website still running?" : e.message;
    showChosen();
  }
};

// ---------------------------------------------------------------- jobs (kept across page reloads)
const JOBS_KEY = "pc-jobs";
const saved = () => JSON.parse(localStorage.getItem(JOBS_KEY) || "[]");
function remember(id){ localStorage.setItem(JOBS_KEY, JSON.stringify([id, ...saved().filter(x => x !== id)].slice(0, 20))); }
function forget(id){ localStorage.setItem(JOBS_KEY, JSON.stringify(saved().filter(x => x !== id))); }
const running = new Set();

function startJob(id, isNew){
  let box = document.getElementById("job-" + id);
  if (!box) {
    box = document.createElement("div"); box.id = "job-" + id;
    isNew ? $("#results").prepend(box) : $("#results").append(box);
  }
  $("#clearwrap").classList.remove("hidden");
  poll(id, box);
}
async function poll(id, box){
  let r, job;
  try { r = await fetch("/api/job/" + id); }
  catch { setTimeout(() => poll(id, box), 4000); return; }
  if (r.status === 404) { forget(id); box.remove(); return; }      // the server no longer has it
  job = await r.json();
  if (job.status === "done") running.delete(id); else running.add(id);
  if (!box.dataset.final) render(job, box);
  if (job.status === "done") box.dataset.final = "1";
  else setTimeout(() => poll(id, box), 2500);
  tabTitle();
}
function tabTitle(){
  document.title = running.size ? "Checking... - Temple proof-check"
    : (document.hidden && $("#results").children.length ? "Done - Temple proof-check" : "Temple entry proof-check");
}
document.addEventListener("visibilitychange", () => { if (!document.hidden) tabTitle(); });
$("#clearall").onclick = () => {
  localStorage.setItem(JOBS_KEY, "[]"); $("#results").innerHTML = ""; $("#clearwrap").classList.add("hidden");
};
saved().forEach(id => startJob(id, false));

// ---------------------------------------------------------------- rendering
function render(job, box){
  const notes = (job.note ? `<div class="note">${esc(job.note)}</div>` : "") +
    (job.skipped.length ? `<div class="note">Not checked (not a PDF or Word file): ${job.skipped.map(esc).join(", ")}</div>` : "");
  box.innerHTML = notes + job.files.map((f, n) => fileCard(job, f, n)).join("");
  box.querySelectorAll(".file.done").forEach(applyView);
}
const mins = s => s < 60 ? `${Math.round(s)} s` : `${Math.floor(s/60)} min ${Math.round(s % 60)} s`;

function fileCard(job, f, n){
  const head = `<h2>${esc(f.name)}</h2>`;
  if (f.status === "waiting" || f.status === "running") {
    let what;
    if (f.status === "running") what = `<b>Checking${job.ai ? " with the AI review" : ""}...</b> ${job.started ? mins(job.now - job.started) + " so far" : ""}`
      + (job.ai ? " &middot; about 15&ndash;30 seconds per temple" : "");
    else what = job.status === "queued" && job.ahead ? `<b>Waiting</b> &middot; ${plural(job.ahead, "upload")} ahead of yours` : "<b>Waiting</b> for the file before it";
    return `<section class="card file">${head}<div class="status"><div class="spin"></div><span>${what}</span></div></section>`;
  }
  if (f.status === "failed")
    return `<section class="card file">${head}<div class="failed">This file could not be checked: ${esc(f.error)}</div></section>`;
  const dl = `/download/${job.id}/`, editable = job.status === "done";
  const marked = f.marked ? `<a class="main" href="${dl}${encodeURIComponent(f.marked)}">${ICON.down}Marked ${f.marked.endsWith(".docx") ? "Word file" : "PDF"}</a>` : "";
  const secs = f.sections.map((s, i) => sectionHtml(s, i, editable, job.id, n)).join("");
  return `<section class="card file done${editable ? " editable" : ""}" data-job="${job.id}" data-n="${n}" data-view="todo">
    <div class="filehead"><div>${head}
      <div class="sub">${job.ai ? "Checked with the AI review" : "Basic checks only (no AI review)"}${f.edited ? " &middot; edited" : ""} <span class="saved"></span></div>
      <div class="totals"></div></div>
      <div class="dl">${marked}<a href="${dl}${encodeURIComponent(f.report)}">${ICON.down}Report (.txt)</a></div></div>
    <div class="toolbar">
      <div class="seg" role="group" aria-label="Show">
        <button data-v="todo" class="on">To check</button><button data-v="ERROR">Errors</button><button data-v="WARN">Warnings</button><button data-v="all">Everything</button></div>
      <input class="search" type="search" placeholder="Search the issues..." aria-label="Search the issues">
      <button class="linkbtn" data-act="expand">Open all</button><button class="linkbtn" data-act="collapse">Close all</button>
    </div>
    <div class="progress"><span class="ptext"></span><div class="bar"><i></i></div></div>
    ${secs}</section>`;
}

function parseTitle(t){
  let m = t.match(/^Temple (\d+):\s*(.*?)\s*\((pages? [^)]*)\)\s*$/);
  if (m) return {num: m[1], name: m[2], sub: m[3]};
  m = t.match(/^Temple (\d+):\s*(.*)$/);
  if (m) return {num: m[1], name: m[2], sub: ""};
  return {num: "", name: t === "Document" ? "Whole document" : t, sub: t === "Document" ? "numbering, footer and other checks that are not about one temple" : ""};
}
function sectionHtml(s, i, editable, jobId, n){
  const t = parseTitle(s.title);
  const items = s.items.map(x => itemHtml(x, editable, jobId, n)).join("");
  const add = editable ? `<button class="linkbtn addlink">+ Add a note</button>
    <div class="addrow"><select aria-label="Level"><option value="ERROR">Error</option><option value="WARN">Warning</option></select>
      <input placeholder="Describe the issue..." maxlength="2000" aria-label="New note"><button class="primary addbtn">Add</button></div>` : "";
  return `<details class="sec" data-title="${esc(s.title)}"><summary>${ICON.chev}
      ${t.num ? `<span class="num">${esc(t.num)}</span>` : ""}<span class="tname">${esc(t.name)}${t.sub ? `<small>${esc(t.sub)}</small>` : ""}</span>
      <span class="counts"></span></summary>
    <div class="secbody"><ul class="issues">${items}</ul><div class="empty hidden">Nothing to show here.</div>${add}</div></details>`;
}

// "Label: "old" -> "new" (why)", "Content (x): "quote" - problem", or "Label: text"
function pretty(text){
  let m = text.match(/^([^:"]{2,60}):\s*"(.*)"\s*->\s*"(.*)"\s*(\((.*)\))?\s*$/s);
  if (m) return `<span class="lbl">${esc(m[1])}:</span> <span class="old">${esc(m[2])}</span><span class="arrow">&rarr;</span><span class="new">${esc(m[3])}</span>${m[5] ? ` <span class="why">${esc(m[5])}</span>` : ""}`;
  m = text.match(/^([^:"]{2,60}):\s*"(.*?)"\s+-\s+(.*)$/s);
  if (m) return `<span class="lbl">${esc(m[1])}:</span> <span class="quote">&ldquo;${esc(m[2])}&rdquo;</span> &ndash; ${esc(m[3])}`;
  m = text.match(/^([^:"]{2,60}):\s+(.*)$/s);
  if (m) return `<span class="lbl">${esc(m[1])}:</span> ${esc(m[2])}`;
  return esc(text);
}
const fixKey = (jobId, n, text) => `pc-fixed:${jobId}:${n}:${text}`;
function itemHtml(x, editable, jobId, n){
  const tag = {ERROR: "Error", WARN: "Warn", OK: "OK", INFO: "Info"}[x.level];
  const fixable = x.level === "ERROR" || x.level === "WARN";
  const fixed = fixable && localStorage.getItem(fixKey(jobId, n, x.text)) === "1";
  const tip = x.level === "ERROR" ? "Click to make this a warning" : "Click to make this an error";
  return `<li class="${x.level}${fixed ? " fixed" : ""}" data-level="${x.level}" data-where="${esc(x.where || "")}" data-text="${esc(x.text)}">
    ${fixable ? `<input type="checkbox" class="fix" title="Mark as fixed" aria-label="Mark as fixed"${fixed ? " checked" : ""}>` : "<span></span>"}
    ${editable && fixable ? `<button class="tag" title="${tip}">${tag}</button>` : `<span class="tag">${tag}</span>`}
    <div class="body"><div class="txt">${pretty(x.text)}</div>${x.where ? `<span class="where">${esc(x.where)}</span>` : ""}</div>
    ${editable ? `<div class="acts">${fixable && x.where !== "added by hand" ? '<button class="iconbtn wrong" title="The checker is mistaken: remove this and record it">Wrong</button>' : ""}
      <button class="iconbtn ed" title="Edit this suggestion" aria-label="Edit">&#9998;</button>
      <button class="iconbtn rm" title="Remove this suggestion" aria-label="Remove">&#128465;</button></div>` : "<span></span>"}</li>`;
}

// filter, search, counts and progress for one file card
function applyView(card){
  const view = card.dataset.view, q = (card.querySelector(".search").value || "").trim().toLowerCase();
  let E = 0, W = 0, done = 0, total = 0;
  card.querySelectorAll("details.sec").forEach(d => {
    const lis = [...d.querySelectorAll("ul.issues li")];
    let shown = 0;
    lis.forEach(li => {
      const lv = li.dataset.level, isIssue = lv === "ERROR" || lv === "WARN";
      const okView = view === "all" || (view === "todo" ? isIssue : lv === view);
      const okQ = !q || li.dataset.text.toLowerCase().includes(q) || (li.dataset.where || "").toLowerCase().includes(q);
      li.classList.toggle("hidden", !(okView && okQ));
      if (okView && okQ) shown++;
    });
    const e = d.querySelectorAll("li.ERROR").length, w = d.querySelectorAll("li.WARN").length;
    const f = d.querySelectorAll("li.fixed").length;
    E += e; W += w; total += e + w; done += f;
    d.classList.toggle("has-e", e > 0); d.classList.toggle("has-w", !e && w > 0);
    d.querySelector(".counts").innerHTML = (e ? `<span class="chip e">${plural(e, "error")}</span>` : "")
      + (w ? `<span class="chip w">${plural(w, "warning")}</span>` : "")
      + (!e && !w ? '<span class="chip ok">All good</span>' : "")
      + (f ? `<span class="chip n">${f} fixed</span>` : "");
    d.querySelector(".empty").classList.toggle("hidden", shown > 0);
    if (q) d.classList.toggle("hidden", shown === 0); else d.classList.remove("hidden");
    if (q && shown) d.open = true;
  });
  card.querySelector(".totals").innerHTML = `<span class="chip e">${plural(E, "error")}</span><span class="chip w">${plural(W, "warning")}</span>`;
  card.querySelector(".ptext").textContent = total ? `${done} of ${total} issues marked fixed` : "No issues found";
  card.querySelector(".bar i").style.width = total ? `${100 * done / total}%` : "100%";
  if (!card.dataset.opened) {                    // first view: open the first temple that needs work
    card.dataset.opened = "1";
    const first = [...card.querySelectorAll("details.sec")].find(d => d.querySelector("li.ERROR, li.WARN"));
    if (first) first.open = true;
  }
}

// ---------------------------------------------------------------- editing and saving
function collect(card){
  return [...card.querySelectorAll("details.sec")].map(d => ({
    title: d.dataset.title,
    items: [...d.querySelectorAll("ul.issues li")].map(li => ({level: li.dataset.level, text: li.dataset.text, where: li.dataset.where}))
  }));
}
function save(card){
  applyView(card);
  const st = card.querySelector(".saved"), body = JSON.stringify({sections: collect(card)});
  st.className = "saved"; st.textContent = "· saving...";
  card._chain = (card._chain || Promise.resolve()).then(async () => {
    try {
      const r = await fetch(`/api/job/${card.dataset.job}/file/${card.dataset.n}`,
                            {method: "POST", headers: {"Content-Type": "application/json"}, body});
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || "not saved");
      st.textContent = "· changes saved";
    } catch (e) { st.className = "saved bad"; st.textContent = "· could not save: " + e.message; }
  });
}
let toastTimer;
function toast(text, undo){
  const t = $("#toast");
  t.innerHTML = `<span>${esc(text)}</span>` + (undo ? '<button>Undo</button>' : "");
  t.classList.remove("hidden");
  if (undo) t.querySelector("button").onclick = () => { t.classList.add("hidden"); undo(); };
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.add("hidden"), 6000);
}
function removeItem(li, text, onUndo){
  const card = li.closest(".file"), ul = li.parentNode, next = li.nextSibling;
  li.remove(); save(card);
  toast(text, () => { ul.insertBefore(li, next && next.parentNode === ul ? next : null); save(card); if (onUndo) onUndo(); });
}
async function markWrong(li, btn){
  const card = li.closest(".file");
  btn.disabled = true;
  try {
    const r = await fetch(`/api/job/${card.dataset.job}/file/${card.dataset.n}/wrong`, {
      method: "POST", headers: {"Content-Type": "application/json"},
      body: JSON.stringify({title: li.closest("details.sec").dataset.title,
                            items: [{level: li.dataset.level, text: li.dataset.text, where: li.dataset.where}]})});
    const d = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(d.error || "please try again");
    removeItem(li, "Recorded as a wrong finding", async () => {
      const u = await fetch("/api/wrong/" + d.id, {method: "DELETE"}).catch(() => null);
      if (!u || !u.ok) toast("The finding is back in the list, but its record could not be deleted");
    });
  } catch (e) { toast("Could not record it: " + e.message); }
  btn.disabled = false;
}
function startEdit(li){
  if (li.querySelector("textarea")) return;
  const body = li.querySelector(".body"), old = body.innerHTML;
  body.innerHTML = `<textarea aria-label="Edit suggestion">${esc(li.dataset.text)}</textarea><div class="edhint">Enter to save &middot; Esc to cancel</div>`;
  const ta = body.querySelector("textarea");
  ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length);
  let done = false;
  const finish = keep => {
    if (done) return; done = true;
    const text = ta.value.replace(/\s+/g, " ").trim();
    const card = li.closest(".file");
    if (keep && text && text !== li.dataset.text) {
      li.dataset.text = text;
      body.innerHTML = `<div class="txt">${pretty(text)}</div>` + (li.dataset.where ? `<span class="where">${esc(li.dataset.where)}</span>` : "");
      save(card);
    } else body.innerHTML = old;
  };
  ta.addEventListener("keydown", e => {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); finish(true); }
    if (e.key === "Escape") { e.preventDefault(); finish(false); }
  });
  ta.addEventListener("blur", () => finish(true));
}
function addItem(row){
  const input = row.querySelector("input"), text = input.value.replace(/\s+/g, " ").trim();
  if (!text) { input.focus(); return; }
  const card = row.closest(".file");
  row.closest("details").querySelector("ul.issues").insertAdjacentHTML("beforeend",
    itemHtml({level: row.querySelector("select").value, text, where: "added by hand"}, true, card.dataset.job, card.dataset.n));
  input.value = "";
  save(card);
}

const results = $("#results");
results.addEventListener("click", e => {
  const card = e.target.closest(".file.done");
  if (!card) return;
  const seg = e.target.closest(".seg button");
  if (seg) {
    card.querySelectorAll(".seg button").forEach(b => b.classList.toggle("on", b === seg));
    card.dataset.view = seg.dataset.v; applyView(card); return;
  }
  const act = e.target.closest("[data-act]");
  if (act) { card.querySelectorAll("details.sec").forEach(d => d.open = act.dataset.act === "expand"); return; }
  if (e.target.classList.contains("fix")) {
    const li = e.target.closest("li"), on = e.target.checked;
    li.classList.toggle("fixed", on);
    const k = fixKey(card.dataset.job, card.dataset.n, li.dataset.text);
    on ? localStorage.setItem(k, "1") : localStorage.removeItem(k);
    applyView(card); return;
  }
  if (!card.classList.contains("editable")) return;
  if (e.target.closest(".addlink")) {
    const row = e.target.closest(".secbody").querySelector(".addrow");
    row.classList.add("show"); e.target.closest(".addlink").classList.add("hidden"); row.querySelector("input").focus(); return;
  }
  if (e.target.closest(".addbtn")) { addItem(e.target.closest(".addrow")); return; }
  if (e.target.closest(".ed")) { startEdit(e.target.closest("li")); return; }
  if (e.target.closest(".rm")) { removeItem(e.target.closest("li"), "Suggestion removed"); return; }
  if (e.target.closest(".wrong")) { markWrong(e.target.closest("li"), e.target.closest(".wrong")); return; }
  const tagBtn = e.target.closest("button.tag");
  if (tagBtn) {
    const li = tagBtn.closest("li"), lv = li.dataset.level === "ERROR" ? "WARN" : "ERROR";
    li.dataset.level = lv;
    li.className = lv + (li.classList.contains("fixed") ? " fixed" : "");
    tagBtn.textContent = lv === "WARN" ? "Warn" : "Error";
    tagBtn.title = lv === "ERROR" ? "Click to make this a warning" : "Click to make this an error";
    save(card);
  }
});
results.addEventListener("input", e => { if (e.target.classList.contains("search")) applyView(e.target.closest(".file")); });
results.addEventListener("keydown", e => {
  if (e.key === "Enter" && e.target.closest(".addrow") && e.target.tagName === "INPUT") { e.preventDefault(); addItem(e.target.closest(".addrow")); }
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
    print("  AI review:", f"available ({' then '.join(pc.AI_NAMES[n] for n in _ai.chain)})" if ai_ready()
          else f"OFF - {_ai_error}")
    print("Keep this window open while people use it. Close it to stop the website.")
    from waitress import serve
    serve(app, host="0.0.0.0", port=PORT, threads=8)


if __name__ == "__main__":
    main()
