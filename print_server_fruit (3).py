"""
print_server_fruit.py
----------------------
Wireless print gateway for LAN devices -> Canon G2010 (or any Windows printer).

Features:
- Web UI on port 8800: any LAN device can upload a PDF/JPG/PNG/etc,
  choose print options, and print automatically (no manual click).
- Each device gets a stable "fruit name" instead of a raw IP.
- Auto-selects a printer that is actually online, out of everything
  installed, instead of relying on one hardcoded printer.
- Live printer status panel (online / offline / paused / out of paper
  / no toner / etc) for every installed printer.
- Print options exposed per-job: copies, color/mono, duplex,
  orientation, paper size - applied via the target printer's DEVMODE.
- Uploaded files are TEMPORARY: kept on disk for 2 minutes after the
  print job finishes so the user can hit "Reprint" (e.g. wrong
  printer, paper jam, wanted more copies), then auto-deleted.

Requirements (Windows, since printing uses win32api):
    pip install flask pywin32

Run:
    python print_server_fruit.py
Then from any device on the LAN:
    http://<printer-laptop-ip>:8800
"""

import os
import time
import uuid
import queue
import threading
import itertools
from datetime import datetime, timedelta
from pathlib import Path

from flask import Flask, request, redirect, url_for, jsonify
from werkzeug.utils import secure_filename
from werkzeug.exceptions import RequestEntityTooLarge

try:
    import win32api
    import win32print
except ImportError:
    win32api = None
    win32print = None

# ------------------------------------------------------------------
# Config
# ------------------------------------------------------------------
HOST = "0.0.0.0"
PORT = 8800
UPLOAD_DIR = Path(__file__).parent / "print_uploads"
UPLOAD_DIR.mkdir(exist_ok=True)
ALLOWED_EXT = {".pdf", ".jpg", ".jpeg", ".png", ".txt", ".docx", ".xlsx"}
FILE_LIFETIME_SECONDS = 120  # 2 minutes after last print attempt

FRUITS = [
    "Mango", "Papaya", "Lychee", "Guava", "Kiwi", "Fig", "Date", "Plum",
    "Peach", "Pear", "Cherry", "Grape", "Melon", "Lemon", "Lime", "Apple",
    "Banana", "Orange", "Berry", "Coconut", "Pineapple", "Apricot",
    "Nectarine", "Tangerine", "Persimmon", "Pomegranate", "Jackfruit",
    "Dragonfruit", "Starfruit", "Cranberry"
]

# ------------------------------------------------------------------
# Fruit-name registry (stable per device/IP)
# ------------------------------------------------------------------
_fruit_cycle = itertools.cycle(FRUITS)
_name_lock = threading.Lock()
_ip_names = {}

def get_fruit_name(ip: str) -> str:
    with _name_lock:
        if ip in _ip_names:
            return _ip_names[ip]
        used = set(_ip_names.values())
        name = None
        for _ in range(len(FRUITS)):
            candidate = next(_fruit_cycle)
            if candidate not in used:
                name = candidate
                break
        if name is None:
            base = next(_fruit_cycle)
            n = 2
            while f"{base}-{n}" in used:
                n += 1
            name = f"{base}-{n}"
        _ip_names[ip] = name
        return name

# ------------------------------------------------------------------
# Printer status detection
# ------------------------------------------------------------------
PRINTER_STATUS_PAUSED        = 0x00000001
PRINTER_STATUS_ERROR         = 0x00000002
PRINTER_STATUS_PAPER_JAM     = 0x00000008
PRINTER_STATUS_PAPER_OUT     = 0x00000010
PRINTER_STATUS_OFFLINE       = 0x00000080
PRINTER_STATUS_NOT_AVAILABLE = 0x00001000
PRINTER_STATUS_NO_TONER      = 0x00040000
PRINTER_STATUS_OUT_OF_MEMORY = 0x00200000
PRINTER_STATUS_DOOR_OPEN     = 0x00400000
BAD_STATUS_MASK = (
    PRINTER_STATUS_PAUSED | PRINTER_STATUS_ERROR | PRINTER_STATUS_PAPER_JAM
    | PRINTER_STATUS_PAPER_OUT | PRINTER_STATUS_OFFLINE | PRINTER_STATUS_NOT_AVAILABLE
    | PRINTER_STATUS_NO_TONER | PRINTER_STATUS_OUT_OF_MEMORY | PRINTER_STATUS_DOOR_OPEN
)

STATUS_LABELS = {
    PRINTER_STATUS_PAUSED: "Paused",
    PRINTER_STATUS_ERROR: "Error",
    PRINTER_STATUS_PAPER_JAM: "Paper jam",
    PRINTER_STATUS_PAPER_OUT: "Out of paper",
    PRINTER_STATUS_OFFLINE: "Offline",
    PRINTER_STATUS_NOT_AVAILABLE: "Not available",
    PRINTER_STATUS_NO_TONER: "No toner/ink",
    PRINTER_STATUS_OUT_OF_MEMORY: "Out of memory",
    PRINTER_STATUS_DOOR_OPEN: "Door open",
}

def describe_status(status: int):
    if status == 0:
        return ["Ready"]
    labels = [label for bit, label in STATUS_LABELS.items() if status & bit]
    return labels or [f"Unknown (0x{status:x})"]

def list_printers():
    if win32print is None:
        return []
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    results = []
    for _flags, _desc, name, _comment in win32print.EnumPrinters(flags):
        try:
            handle = win32print.OpenPrinter(name)
            try:
                info = win32print.GetPrinter(handle, 2)
                status = info.get("Status", 0)
            finally:
                win32print.ClosePrinter(handle)
            results.append((name, status))
        except Exception:
            continue
    return results

KNOWN_VIRTUAL_PRINTER_KEYWORDS = [
    "onenote", "microsoft print to pdf", "microsoft xps document writer",
    "fax", "adobe pdf", "cutepdf", "pdfcreator", "novapdf", "bullzip",
    "send to onenote",
]

def is_virtual_printer(name: str) -> bool:
    """True for software 'printers' that don't put ink on paper (PDF
    writers, OneNote, Fax, etc). These report a healthy status just
    like a real printer, so without this check auto-selection could
    happily pick one of them over your actual physical printer."""
    lname = name.lower()
    return any(kw in lname for kw in KNOWN_VIRTUAL_PRINTER_KEYWORDS)

def select_available_printer(preferred: str = None) -> str:
    printers = list_printers()

    def healthy(status):
        return not (status & BAD_STATUS_MASK)

    # 1. Explicit request (e.g. user picked one from the dropdown).
    if preferred:
        for name, status in printers:
            if name == preferred and healthy(status):
                return name

    # 2. Whatever Windows currently has set as the default printer -
    #    this is normally the physical printer the user actually wants,
    #    and should take priority over blindly scanning the full list.
    try:
        default_name = win32print.GetDefaultPrinter()
    except Exception:
        default_name = None
    if default_name:
        for name, status in printers:
            if name == default_name and healthy(status):
                return name

    # 3. Any other healthy *physical* printer (virtual ones excluded).
    physical = [(n, s) for n, s in printers if not is_virtual_printer(n)]
    clean_physical = [n for n, s in physical if s == 0]
    if clean_physical:
        return clean_physical[0]
    usable_physical = [n for n, s in physical if healthy(s)]
    if usable_physical:
        return usable_physical[0]

    # 4. Last resort: any healthy printer at all, including virtual ones.
    usable_any = [n for n, s in printers if healthy(s)]
    if usable_any:
        return usable_any[0]

    return None

# ------------------------------------------------------------------
# Print options (applied via DEVMODE on the target printer)
# ------------------------------------------------------------------
DM_ORIENTATION = 0x00000001
DM_PAPERSIZE   = 0x00000002
DM_COPIES      = 0x00000100
DM_COLOR       = 0x00000800
DM_DUPLEX      = 0x00001000

DMORIENT_PORTRAIT  = 1
DMORIENT_LANDSCAPE = 2
DMCOLOR_MONOCHROME = 1
DMCOLOR_COLOR      = 2
DMDUP_SIMPLEX    = 1
DMDUP_VERTICAL   = 2   # long-edge duplex
DMDUP_HORIZONTAL = 3   # short-edge duplex

PAPER_SIZES = {"letter": 1, "legal": 5, "a4": 9, "a5": 11}
DUPLEX_MODES = {"simplex": DMDUP_SIMPLEX, "long_edge": DMDUP_VERTICAL, "short_edge": DMDUP_HORIZONTAL}

DEFAULT_OPTIONS = {
    "copies": 1,
    "color": True,
    "duplex": "simplex",
    "orientation": "portrait",
    "paper_size": "a4",
}

def parse_options_from_form(form) -> dict:
    def to_int(v, default, lo, hi):
        try:
            v = int(v)
        except (TypeError, ValueError):
            return default
        return max(lo, min(v, hi))

    return {
        "copies": to_int(form.get("copies"), 1, 1, 50),
        "color": form.get("color", "color") == "color",
        "duplex": form.get("duplex", "simplex") if form.get("duplex") in DUPLEX_MODES else "simplex",
        "orientation": "landscape" if form.get("orientation") == "landscape" else "portrait",
        "paper_size": form.get("paper_size", "a4") if form.get("paper_size") in PAPER_SIZES else "a4",
    }

def apply_print_options(printer_name: str, options: dict):
    """Set copies/color/duplex/orientation/paper-size on the target
    printer's DEVMODE. Returns the original values so they can be
    restored afterward. Not every driver supports every field (e.g.
    an inkjet with no duplexer will just ignore the duplex setting) -
    unsupported combinations are silently ignored by the driver
    rather than raising an error."""
    if win32print is None:
        return None
    handle = win32print.OpenPrinter(printer_name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
    try:
        info = win32print.GetPrinter(handle, 2)
        devmode = info.get("pDevMode")
        if devmode is None:
            return None
        original = {
            "Copies": devmode.Copies, "Color": devmode.Color, "Duplex": devmode.Duplex,
            "Orientation": devmode.Orientation, "PaperSize": devmode.PaperSize, "Fields": devmode.Fields,
        }
        devmode.Copies = options["copies"]
        devmode.Color = DMCOLOR_COLOR if options["color"] else DMCOLOR_MONOCHROME
        devmode.Duplex = DUPLEX_MODES[options["duplex"]]
        devmode.Orientation = DMORIENT_LANDSCAPE if options["orientation"] == "landscape" else DMORIENT_PORTRAIT
        devmode.PaperSize = PAPER_SIZES[options["paper_size"]]
        devmode.Fields |= (DM_COPIES | DM_COLOR | DM_DUPLEX | DM_ORIENTATION | DM_PAPERSIZE)
        info["pDevMode"] = devmode
        win32print.SetPrinter(handle, 2, info, 0)
        return original
    except Exception:
        return None
    finally:
        win32print.ClosePrinter(handle)

def restore_print_options(printer_name: str, original: dict):
    if not original or win32print is None:
        return
    try:
        handle = win32print.OpenPrinter(printer_name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
        try:
            info = win32print.GetPrinter(handle, 2)
            devmode = info.get("pDevMode")
            if devmode is not None:
                devmode.Copies = original["Copies"]
                devmode.Color = original["Color"]
                devmode.Duplex = original["Duplex"]
                devmode.Orientation = original["Orientation"]
                devmode.PaperSize = original["PaperSize"]
                devmode.Fields = original["Fields"]
                info["pDevMode"] = devmode
                win32print.SetPrinter(handle, 2, info, 0)
        finally:
            win32print.ClosePrinter(handle)
    except Exception:
        pass  # best-effort; don't crash the worker over a restore failure

def print_file(filepath: str, options: dict, preferred_printer: str = None) -> str:
    if win32api is None or win32print is None:
        raise RuntimeError("pywin32 not installed - required for printing on Windows")

    target = select_available_printer(preferred_printer)
    if not target:
        raise RuntimeError("No available/online printer found on this system")

    original_options = apply_print_options(target, options)

    original_default = None
    try:
        original_default = win32print.GetDefaultPrinter()
    except Exception:
        pass
    switched = target != original_default
    if switched:
        win32print.SetDefaultPrinter(target)

    try:
        result = win32api.ShellExecute(0, "print", filepath, None, ".", 0)
        if isinstance(result, int) and result <= 32:
            raise RuntimeError(f"ShellExecute failed with code {result} for {filepath}")
        time.sleep(2)  # let the associated app grab the default printer/devmode
    finally:
        if switched and original_default:
            win32print.SetDefaultPrinter(original_default)
        restore_print_options(target, original_options)

    return target

# ------------------------------------------------------------------
# File records (temporary files + reprint window)
# ------------------------------------------------------------------
file_lock = threading.Lock()
file_records = {}  # file_id -> record

def create_file_record(filepath: Path, original_name: str, ip: str, fruit: str) -> str:
    file_id = uuid.uuid4().hex[:12]
    with file_lock:
        file_records[file_id] = {
            "id": file_id,
            "filepath": str(filepath),
            "original_name": original_name,
            "ip": ip,
            "fruit": fruit,
            "uploaded_at": datetime.now(),
            "expires_at": None,
            "deleted": False,
            "timer": None,
        }
    return file_id

def _delete_file_record(file_id: str):
    with file_lock:
        rec = file_records.get(file_id)
        if not rec or rec["deleted"]:
            return
        try:
            p = Path(rec["filepath"])
            if p.exists():
                p.unlink()
        except OSError:
            pass
        rec["deleted"] = True

def schedule_file_deletion(file_id: str):
    """(Re)start the 2-minute countdown for a file. Called after every
    print attempt (success or fail) so the user has a window to hit
    Reprint before the file disappears."""
    with file_lock:
        rec = file_records.get(file_id)
        if not rec or rec["deleted"]:
            return
        old_timer = rec.get("timer")
        if old_timer:
            old_timer.cancel()
        timer = threading.Timer(FILE_LIFETIME_SECONDS, _delete_file_record, args=(file_id,))
        timer.daemon = True
        rec["timer"] = timer
        rec["expires_at"] = datetime.now() + timedelta(seconds=FILE_LIFETIME_SECONDS)
    timer.start()

# ------------------------------------------------------------------
# Print jobs
# ------------------------------------------------------------------
job_lock = threading.Lock()
jobs = []
job_queue = queue.Queue()
_job_id_counter = itertools.count(1)

def new_job(file_id: str, options: dict, requested_printer: str = None):
    with file_lock:
        rec = file_records.get(file_id)
        if not rec or rec["deleted"]:
            return None
        snapshot = dict(rec)
    job = {
        "id": next(_job_id_counter),
        "file_id": file_id,
        "fruit": snapshot["fruit"],
        "ip": snapshot["ip"],
        "filename": snapshot["original_name"],
        "options": options,
        "requested_printer": requested_printer,  # None = auto
        "submitted_at": datetime.now(),
        "start_time": None,
        "end_time": None,
        "elapsed_seconds": None,
        "status": "queued",
        "error": None,
        "printer_used": None,
    }
    with job_lock:
        jobs.insert(0, job)
    job_queue.put(job)
    return job

def worker_loop():
    while True:
        job = job_queue.get()
        with job_lock:
            job["status"] = "printing"
            job["start_time"] = datetime.now()
        with file_lock:
            rec = file_records.get(job["file_id"])
        filepath = rec["filepath"] if rec else None

        try:
            if not filepath or not Path(filepath).exists():
                raise RuntimeError("File no longer available (expired or already deleted)")
            used_printer = print_file(filepath, job["options"], job.get("requested_printer"))
            with job_lock:
                job["printer_used"] = used_printer
                job["end_time"] = datetime.now()
                job["elapsed_seconds"] = round((job["end_time"] - job["start_time"]).total_seconds(), 2)
                job["status"] = "done"
        except Exception as e:
            with job_lock:
                job["end_time"] = datetime.now()
                job["elapsed_seconds"] = round((job["end_time"] - job["start_time"]).total_seconds(), 2)
                job["status"] = "failed"
                job["error"] = str(e)

        # Give the user a 2-minute reprint window from this attempt.
        schedule_file_deletion(job["file_id"])
        job_queue.task_done()

threading.Thread(target=worker_loop, daemon=True).start()

# ------------------------------------------------------------------
# Flask app
# ------------------------------------------------------------------
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB cap

PAGE_TEMPLATE = """
<!doctype html>
<html>
<head>
<title>LAN Print Gateway</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  body {{ font-family: system-ui, sans-serif; max-width: 820px; margin: 40px auto; padding: 0 16px; }}
  h1 {{ font-size: 1.4rem; }}
  h2 {{ font-size: 1.05rem; margin-top: 28px; }}
  .drop {{ border: 2px dashed #999; border-radius: 10px; padding: 24px; color: #444; }}
  .opts {{ display: flex; flex-wrap: wrap; gap: 12px; margin: 14px 0; }}
  .opts label {{ font-size: 0.85rem; display: flex; flex-direction: column; gap: 4px; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 0.85rem; }}
  th, td {{ text-align: left; padding: 6px 8px; border-bottom: 1px solid #eee; }}
  .status-done {{ color: #1a7f37; font-weight: 600; }}
  .status-printing {{ color: #b45309; font-weight: 600; }}
  .status-failed {{ color: #b91c1c; font-weight: 600; }}
  .status-queued {{ color: #555; }}
  .fruit {{ font-weight: 600; }}
  .online {{ color: #1a7f37; font-weight: 600; }}
  .offline {{ color: #b91c1c; font-weight: 600; }}
  .reprint-btn {{ font-size: 0.8rem; padding: 3px 8px; cursor: pointer; }}
  select, input[type=number] {{ padding: 4px; }}
</style>
</head>
<body>
  <h1>&#128424;&#65039; LAN Print Gateway</h1>
  <p>You are: <span class="fruit">{fruit}</span> ({ip})</p>

  <h2>Printers</h2>
  <table>
    <thead><tr><th>Printer</th><th>Status</th><th>Default</th></tr></thead>
    <tbody id="printer-rows">{printer_rows}</tbody>
  </table>

  <h2>Upload &amp; Print</h2>
  <form class="drop" method="post" action="/upload" enctype="multipart/form-data">
    <input type="file" name="file" multiple required>
    <p style="font-size:0.8rem;color:#777;margin:4px 0 0">You can select multiple files at once - they'll all use the options below.</p>
    <div class="opts">
      <label>Printer
        <select name="printer">
          <option value="auto">Auto (recommended)</option>
          {printer_options}
        </select>
      </label>
      <label>Copies
        <input type="number" name="copies" value="1" min="1" max="50">
      </label>
      <label>Color
        <select name="color">
          <option value="color">Color</option>
          <option value="mono">Black &amp; white</option>
        </select>
      </label>
      <label>Sides
        <select name="duplex">
          <option value="simplex">One-sided</option>
          <option value="long_edge">Double-sided (long edge)</option>
          <option value="short_edge">Double-sided (short edge)</option>
        </select>
      </label>
      <label>Orientation
        <select name="orientation">
          <option value="portrait">Portrait</option>
          <option value="landscape">Landscape</option>
        </select>
      </label>
      <label>Paper size
        <select name="paper_size">
          <option value="a4">A4</option>
          <option value="letter">Letter</option>
          <option value="legal">Legal</option>
          <option value="a5">A5</option>
        </select>
      </label>
    </div>
    <button type="submit">Upload &amp; Print</button>
  </form>
  <p style="font-size:0.8rem;color:#777">
    Note: "Auto" uses your current Windows default printer first, and skips
    software printers (OneNote, PDF writers, Fax) unless you pick one directly.
    Duplex only works if the selected printer physically supports it.
  </p>

  <h2>Job history</h2>
  <table>
    <thead><tr><th>Fruit</th><th>File</th><th>Printer</th><th>Options</th><th>Status</th><th>Time (s)</th><th>File</th></tr></thead>
    <tbody id="job-rows">{rows}</tbody>
  </table>

  <script>
    // Refresh only the printer/job tables in the background so an
    // in-progress file selection or unsubmitted form never gets wiped
    // out by a full page reload.
    async function refreshFragments() {{
      try {{
        const [pRes, jRes] = await Promise.all([
          fetch('/fragment/printers'),
          fetch('/fragment/jobs')
        ]);
        document.getElementById('printer-rows').innerHTML = await pRes.text();
        document.getElementById('job-rows').innerHTML = await jRes.text();
      }} catch (e) {{
        console.error('refresh failed', e);
      }}
    }}
    setInterval(refreshFragments, 4000);
  </script>
</body>
</html>
"""

def render_printer_options():
    try:
        default_name = win32print.GetDefaultPrinter() if win32print else None
    except Exception:
        default_name = None
    opts = []
    for name, status in list_printers():
        tag = " (virtual)" if is_virtual_printer(name) else ""
        default_tag = " - Windows default" if name == default_name else ""
        opts.append(f"<option value=\"{name}\">{name}{tag}{default_tag}</option>")
    return "\n".join(opts)

def render_printer_rows():
    try:
        default_name = win32print.GetDefaultPrinter() if win32print else None
    except Exception:
        default_name = None
    rows = []
    printers = list_printers()
    if not printers:
        return "<tr><td colspan='3'>No printers detected (or pywin32 not installed)</td></tr>"
    for name, status in printers:
        online = not (status & BAD_STATUS_MASK)
        css = "online" if online else "offline"
        label = ", ".join(describe_status(status))
        is_default = "Yes" if name == default_name else ""
        rows.append(f"<tr><td>{name}</td><td class='{css}'>{label}</td><td>{is_default}</td></tr>")
    return "\n".join(rows)

def format_options(opts: dict) -> str:
    parts = [
        f"{opts['copies']}x",
        "Color" if opts["color"] else "B&W",
        {"simplex": "1-sided", "long_edge": "2-sided (long)", "short_edge": "2-sided (short)"}[opts["duplex"]],
        opts["orientation"].capitalize(),
        opts["paper_size"].upper(),
    ]
    return ", ".join(parts)

def render_job_rows():
    with job_lock:
        snapshot = list(jobs)
    rows = []
    for j in snapshot[:30]:
        with file_lock:
            rec = file_records.get(j["file_id"])
        if rec and not rec["deleted"]:
            remaining = max(0, int((rec["expires_at"] - datetime.now()).total_seconds())) if rec["expires_at"] else "-"
            file_cell = (
                f"<form method='post' action='/reprint/{j['file_id']}' style='display:inline'>"
                f"<button class='reprint-btn' type='submit'>Reprint</button></form> "
                f"<span style='font-size:0.75rem;color:#777'>auto-delete in {remaining}s</span>"
            )
        else:
            file_cell = "<span style='font-size:0.75rem;color:#999'>expired</span>"

        rows.append(
            f"<tr>"
            f"<td class='fruit'>{j['fruit']}</td>"
            f"<td>{j['filename']}</td>"
            f"<td>{j['printer_used'] or '-'}</td>"
            f"<td>{format_options(j['options'])}</td>"
            f"<td class='status-{j['status']}'>{j['status']}{' - ' + j['error'] if j['error'] else ''}</td>"
            f"<td>{j['elapsed_seconds'] if j['elapsed_seconds'] is not None else '-'}</td>"
            f"<td>{file_cell}</td>"
            f"</tr>"
        )
    return "\n".join(rows)

@app.route("/")
def index():
    ip = request.remote_addr
    fruit = get_fruit_name(ip)
    return PAGE_TEMPLATE.format(
        fruit=fruit, ip=ip,
        printer_rows=render_printer_rows(),
        printer_options=render_printer_options(),
        rows=render_job_rows(),
    )

@app.route("/upload", methods=["POST"])
def upload():
    files = [f for f in request.files.getlist("file") if f and f.filename]
    if not files:
        return redirect(url_for("index"))

    ip = request.remote_addr
    fruit = get_fruit_name(ip)
    options = parse_options_from_form(request.form)
    printer_choice = request.form.get("printer", "auto")
    requested_printer = None if printer_choice == "auto" else printer_choice

    errors = []
    for f in files:
        original_name = secure_filename(f.filename)
        if not original_name:
            errors.append(f"{f.filename}: invalid filename")
            continue

        ext = Path(original_name).suffix.lower()
        if ext not in ALLOWED_EXT:
            errors.append(f"{original_name}: file type {ext} not allowed")
            continue

        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        safe_name = f"{ts}_{fruit}_{original_name}"
        dest = UPLOAD_DIR / safe_name

        try:
            f.save(dest)
        except OSError as e:
            errors.append(f"{original_name}: could not save ({e})")
            continue

        file_id = create_file_record(dest, original_name, ip, fruit)
        new_job(file_id, options, requested_printer)

    if errors:
        # Still redirect so successfully-queued files print, but surface
        # what went wrong with the rest.
        return (
            "Some files were skipped:<br>" + "<br>".join(errors) +
            "<br><br><a href='/'>Back</a>"
        ), 400

    return redirect(url_for("index"))

@app.route("/fragment/printers")
def printers_fragment():
    return render_printer_rows()

@app.route("/fragment/jobs")
def jobs_fragment():
    return render_job_rows()

@app.route("/reprint/<file_id>", methods=["POST"])
def reprint(file_id):
    with file_lock:
        rec = file_records.get(file_id)
        expired = not rec or rec["deleted"]
    if expired:
        return "This file has expired - please upload it again.", 410

    with job_lock:
        last_job = next((j for j in jobs if j["file_id"] == file_id), None)
        last_options = last_job["options"] if last_job else DEFAULT_OPTIONS
        last_printer = last_job.get("requested_printer") if last_job else None

    job = new_job(file_id, last_options, last_printer)
    if job is None:
        return "This file has expired - please upload it again.", 410
    return redirect(url_for("index"))

@app.errorhandler(RequestEntityTooLarge)
def handle_too_large(e):
    return "File too large (max 100 MB)", 413

@app.route("/jobs")
def jobs_json():
    with job_lock:
        snapshot = list(jobs)
    return jsonify([
        {
            "id": j["id"], "fruit": j["fruit"], "ip": j["ip"], "filename": j["filename"],
            "options": j["options"],
            "submitted_at": j["submitted_at"].isoformat(),
            "start_time": j["start_time"].isoformat() if j["start_time"] else None,
            "end_time": j["end_time"].isoformat() if j["end_time"] else None,
            "elapsed_seconds": j["elapsed_seconds"], "status": j["status"],
            "error": j["error"], "printer_used": j["printer_used"],
        }
        for j in snapshot
    ])

@app.route("/printers")
def printers_json():
    try:
        default_name = win32print.GetDefaultPrinter() if win32print else None
    except Exception:
        default_name = None
    out = []
    for name, status in list_printers():
        out.append({
            "name": name, "status_code": status,
            "status_labels": describe_status(status),
            "online": not (status & BAD_STATUS_MASK),
            "is_default": name == default_name,
        })
    return jsonify(out)

if __name__ == "__main__":
    if win32api is None:
        print("WARNING: pywin32 not found. Install with: pip install pywin32")
        print("The web UI will still run, but printing will fail until it's installed.\n")
    print(f"LAN Print Gateway running on http://{HOST}:{PORT}")
    print("Open this from any device on your network using this laptop's LAN IP.")
    app.run(host=HOST, port=PORT, threaded=True)
