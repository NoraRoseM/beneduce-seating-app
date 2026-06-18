"""
Beneduce Vineyards — Seating Chart Web App
==========================================
Drop in a reservations CSV → get the seating chart HTML back.

Run locally:
    pip install flask python-pptx lxml
    python app.py

Deploy to Render:
    See README / deploy instructions.
"""

import re
import os
import tempfile
from pathlib import Path
from flask import Flask, request, send_file, render_template_string

# Import the seating pipeline (seating_chart.py + build_map.py must be in same folder)
import sys
sys.path.insert(0, os.path.dirname(__file__))
from seating_chart import parse_csv, build_groups, assign_tables
from build_map import build_html

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024   # 5 MB upload limit

# ── Upload page ──────────────────────────────────────────────────────────────

UPLOAD_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Beneduce Vineyards — Seating Chart Generator</title>
<style>
:root{--df:#3B4443;--cm:#F0ECE6;--sage:#ABB39C;
  --fh:'Optima','Palatino Linotype',Georgia,serif}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
body{font-family:system-ui,sans-serif;background:var(--cm);
  color:var(--df);min-height:100vh;display:flex;flex-direction:column}
header{background:var(--df);color:var(--cm);padding:20px 32px;
  display:flex;align-items:baseline;gap:18px}
.brand{font-family:var(--fh);font-size:1.4rem;letter-spacing:.09em;
  text-transform:uppercase;font-weight:400}
.sub{font-size:.8rem;opacity:.55;letter-spacing:.06em}
main{flex:1;display:flex;align-items:center;justify-content:center;padding:40px 20px}
.card{background:#fff;border-radius:8px;box-shadow:0 4px 28px rgba(59,68,67,.14);
  padding:40px 48px;max-width:480px;width:100%;text-align:center}
h2{font-family:var(--fh);font-size:1.25rem;font-weight:400;
  letter-spacing:.06em;color:var(--df);margin-bottom:8px}
.hint{font-size:.83rem;color:#777;margin-bottom:28px;line-height:1.6}
.drop-area{border:2px dashed var(--sage);border-radius:6px;padding:32px 20px;
  cursor:pointer;transition:border-color .2s,background .2s;margin-bottom:20px;
  position:relative}
.drop-area:hover,.drop-area.over{border-color:var(--df);background:rgba(59,68,67,.04)}
.drop-area input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
.drop-icon{font-size:2.2rem;margin-bottom:8px}
.drop-label{font-size:.92rem;color:var(--df);opacity:.75}
.file-name{font-size:.82rem;color:var(--sage);margin-top:6px;min-height:1.2em}
.btn{display:block;width:100%;padding:12px;background:var(--df);color:var(--cm);
  border:none;border-radius:6px;font-family:var(--fh);font-size:1rem;
  letter-spacing:.08em;text-transform:uppercase;cursor:pointer;
  transition:opacity .15s;margin-top:4px}
.btn:hover{opacity:.88}
.btn:disabled{opacity:.4;cursor:not-allowed}
.spinner{display:none;margin:16px auto 0;width:28px;height:28px;
  border:3px solid var(--sage);border-top-color:var(--df);
  border-radius:50%;animation:spin .8s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.err{margin-top:14px;font-size:.83rem;color:#c0392b;display:none}
footer{text-align:center;padding:14px;font-size:.72rem;color:var(--sage);letter-spacing:.05em}
</style>
</head>
<body>
<header>
  <div class="brand">Beneduce Vineyards</div>
  <div class="sub">Group Therapy · Seating Chart Generator</div>
</header>
<main>
  <div class="card">
    <h2>Generate Seating Chart</h2>
    <p class="hint">Upload the weekly reservations CSV exported from the booking system.
      The chart will open as an HTML file you can save, print, or share with your team.</p>
    <form id="form" method="POST" action="/generate" enctype="multipart/form-data">
      <div class="drop-area" id="drop">
        <input type="file" name="csv" id="csv-input" accept=".csv" required>
        <div class="drop-icon">📋</div>
        <div class="drop-label">Drop CSV here or click to browse</div>
        <div class="file-name" id="fname"></div>
      </div>
      <button class="btn" id="submit-btn" type="submit" disabled>Generate Chart</button>
      <div class="spinner" id="spinner"></div>
      <div class="err" id="err-msg"></div>
    </form>
  </div>
</main>
<footer>Beneduce Vineyards &nbsp;·&nbsp; Internal Tool &nbsp;·&nbsp; Staff Use Only</footer>
<script>
const input = document.getElementById('csv-input');
const fname = document.getElementById('fname');
const btn   = document.getElementById('submit-btn');
const spin  = document.getElementById('spinner');
const err   = document.getElementById('err-msg');
const drop  = document.getElementById('drop');
const form  = document.getElementById('form');

input.addEventListener('change', () => {
  if (input.files.length) {
    fname.textContent = input.files[0].name;
    btn.disabled = false;
  }
});

['dragover','dragenter'].forEach(ev =>
  drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave','drop'].forEach(ev =>
  drop.addEventListener(ev, () => drop.classList.remove('over')));

form.addEventListener('submit', e => {
  e.preventDefault();
  if (!input.files.length) return;
  btn.disabled = true;
  spin.style.display = 'block';
  err.style.display  = 'none';

  const fd = new FormData(form);
  fetch('/generate', { method: 'POST', body: fd })
    .then(res => {
      if (!res.ok) return res.text().then(t => { throw new Error(t); });
      return res.blob();
    })
    .then(blob => {
      // Trigger download of the generated HTML
      const filename = input.files[0].name.replace(/\\.csv$/i, '_seating.html');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = filename;
      a.click();
    })
    .catch(e => {
      err.textContent = '⚠ ' + e.message;
      err.style.display = 'block';
    })
    .finally(() => {
      btn.disabled = false;
      spin.style.display = 'none';
    });
});
</script>
</body>
</html>"""


# ── Routes ───────────────────────────────────────────────────────────────────

@app.route("/", methods=["GET"])
def index():
    return render_template_string(UPLOAD_PAGE)


@app.route("/generate", methods=["POST"])
def generate():
    if "csv" not in request.files:
        return "No file uploaded", 400

    csv_file = request.files["csv"]
    if not csv_file.filename:
        return "Empty filename", 400
    if not csv_file.filename.lower().endswith(".csv"):
        return "Please upload a .csv file", 400

    # Extract event date from filename (e.g. 06-20-2026)
    date_match = re.search(r"(\d{2}-\d{2}-\d{4})", csv_file.filename)
    event_date = date_match.group(1) if date_match else ""

    # Save uploaded CSV to a temp file
    with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tmp:
        csv_file.save(tmp.name)
        tmp_path = tmp.name

    try:
        reservations = parse_csv(tmp_path)
        groups       = build_groups(reservations)
        assignments  = assign_tables(groups)
        html         = build_html(assignments, event_date=event_date)
    except Exception as e:
        return f"Error processing CSV: {e}", 500
    finally:
        os.unlink(tmp_path)

    # Return HTML as a downloadable file
    out_name = csv_file.filename.replace(".csv", "_seating.html")
    with tempfile.NamedTemporaryFile(suffix=".html", delete=False, mode="w",
                                     encoding="utf-8") as out:
        out.write(html)
        out_path = out.name

    return send_file(
        out_path,
        mimetype="text/html",
        as_attachment=True,
        download_name=out_name,
    )


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
