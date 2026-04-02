"""
qar_report.py  -  QAR ACMS Data Status Report
===============================================
Each aircraft model has its own dedicated scanner that knows its exact
folder structure.  Currently supported: B737, B777.
When a new model is needed, add its scanner function and register it in
MODEL_SCANNERS at the bottom of Section 4.

Folder structures
-----------------
B737:  path > AIRCRAFT > YYYYMMDD > ACMS     > <QAR files>
B777:  path > AIRCRAFT > YYYYMMDD > ---FLDAT > <QAR files>

Date logic
----------
Files inside the data folder are grouped by their Windows
"Date Modified" date (os.path.getmtime).  All files sharing the same
date are summed.  If the total >= min_file_size_mb the date is AVAIL.
One aircraft folder can therefore produce AVAIL/NOT AVAIL results for
several different dates.

Usage
-----
    python qar_report.py              -> scan + PDF + email
    python qar_report.py --no-email   -> scan + PDF only
"""

import os, sys, re, json, configparser, smtplib, logging, threading
from datetime import date, datetime, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text      import MIMEText
from email.mime.base      import MIMEBase
from email                import encoders
from reportlab.pdfgen import canvas as pdf_canvas

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib           import colors
from reportlab.lib.styles    import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units     import cm
from reportlab.platypus      import (SimpleDocTemplate, Table, TableStyle,
                                     Paragraph, Spacer, HRFlowable,
                                     KeepTogether,Image as RLImage)
from reportlab.lib.enums     import TA_CENTER

from openpyxl                import Workbook
from openpyxl.styles         import Font, PatternFill, Alignment, numbers
from openpyxl.utils          import get_column_letter

# ── Logging ───────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR  = os.path.join(BASE_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOG_DIR, "qar_monitor.log")),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

STATE_FILE = os.path.join(BASE_DIR, "logs", "last_state.json")

# ── Colour palette ────────────────────────────────────────────────────────────
NAVY      = colors.HexColor("#003366")
DARK_BLUE = colors.HexColor("#004080")
MID_BLUE  = colors.HexColor("#0066CC")
LIGHT_BG  = colors.HexColor("#EEF2F7")
WHITE     = colors.white
GREEN     = colors.HexColor("#1a7a3c")
GREEN_BG  = colors.HexColor("#D4EFDF")
GREEN_NEW = colors.HexColor("#27AE60")
RED       = colors.HexColor("#c0392b")
RED_BG    = colors.HexColor("#FADBD8")
AMBER     = colors.HexColor("#d68910")
GREY_LINE = colors.HexColor("#cccccc")
GREY_TEXT = colors.HexColor("#555555")

# ── Aircraft registration pattern ─────────────────────────────────────────────
# Accepts:  ET-ALM  9S-AGA  ET-ANN  ET-BAA
# Rejects:  FORMATING FILE  20240921  ---FLDAT  ACMS
AIRCRAFT_RE = re.compile(r'^[A-Z0-9]{1,3}-[A-Z0-9]{2,}$', re.IGNORECASE)

# ── YYYYMMDD folder pattern ───────────────────────────────────────────────────
DATE_FOLDER_RE = re.compile(r'^\d{8}$')

# A350 filename: QAR00012000260316053338.20260322203535.ET-ATQ.pmf
# We ignore everything before the first dot.
# The second segment is: 20260322203535  →  YYYY=2026 MM=03 DD=22
A350_DATE_RE = re.compile(r'^QAR\d{8}(\d{2})(\d{2})(\d{2})', re.IGNORECASE)
# =============================================================================
# 1. CONFIG
# =============================================================================
def load_config():
    cfg_path = os.path.join(BASE_DIR, "config.ini")
    if not os.path.exists(cfg_path):
        log.error("config.ini not found next to qar_report.py")
        sys.exit(1)
    cfg = configparser.ConfigParser()
    cfg.read(cfg_path)
    return cfg


def get_paths(cfg):
    """
    Read path_1, path_2, … from [PATHS].
    Returns list of (model_label, unc_path) e.g. [("B737", "\\\\srv\\B737"), …]
    Model label = last folder name in the path, uppercased.
    """
    paths = []
    if "PATHS" not in cfg:
        log.error("[PATHS] section missing from config.ini"); sys.exit(1)
    i = 1
    while True:
        key = f"path_{i}"
        if key not in cfg["PATHS"]:
            break
        raw = cfg["PATHS"][key].strip()
        if raw and not raw.startswith("#"):
            model = raw.rstrip("\\").split("\\")[-1].upper()
            override = cfg["PATHS"].get(f"path_{i}_model", "").strip().upper()
            if override:
             model = override
            paths.append((model, raw))
        i += 1
    if not paths:
        log.error("No paths defined in [PATHS] section."); sys.exit(1)
    return paths


def get_exclusions(cfg, model):
    """
    Return set of UPPERCASE tail numbers to exclude for this model.
    Reads [EXCLUSIONS] section, key = model name in lowercase (configparser
    normalises keys to lowercase automatically).
    Example config:
        [EXCLUSIONS]
        b737 = ET-AQP, 9S-AGA
        b777 = ET-BAA
    """
    if "EXCLUSIONS" not in cfg:
        return set()
    raw = cfg["EXCLUSIONS"].get(model.lower(), "").strip()
    if not raw:
        return set()
    return {t.strip().upper() for t in raw.split(",") if t.strip()}


# =============================================================================
# 2. NETWORK  -  timeout-safe directory listing
# =============================================================================
LISTDIR_TIMEOUT = 30  # seconds

def listdir_with_timeout(path, timeout=LISTDIR_TIMEOUT):
    """
    Run os.listdir(path) in a thread.  Raises TimeoutError if no response
    within `timeout` seconds (avoids the 8-minute WinError 121 hang).
    """
    result = []
    error  = []

    def _worker():
        try:
            result.extend(os.listdir(path))
        except Exception as e:
            error.append(e)

    t = threading.Thread(target=_worker, daemon=True)
    t.start()
    t.join(timeout)

    if t.is_alive():
        raise TimeoutError(
            f"Network folder did not respond within {timeout}s.\n"
            f"Path: {path}\n"
            f"Check that the server is online and the path is correct."
        )
    if error:
        raise error[0]
    return result


# =============================================================================
# 3. FILE GROUPING BY DATE MODIFIED
# =============================================================================
def group_files_by_mtime(folder_path):
    """
    List all FILES (not subfolders) in folder_path and group them by their
    Windows "Date Modified" date (day only, time ignored).

    Returns { date_object: total_size_bytes }
    Empty dict if the folder is empty, unreadable, or contains no files.
    """
    totals = {}
    try:
        entries = listdir_with_timeout(folder_path)
    except Exception as e:
        log.warning("    Cannot list data folder %s: %s", folder_path, e)
        return totals

    for fname in entries:
        fpath = os.path.join(folder_path, fname)
        if os.path.isdir(fpath):
            continue                         # skip subfolders
        try:
            size  = os.path.getsize(fpath)
            mtime = os.path.getmtime(fpath)
            d     = date.fromtimestamp(mtime)
        except Exception:
            continue
        totals[d] = totals.get(d, 0) + size

    return totals


def build_day_results(combined_totals, date_range, min_size_bytes):
    """
    Convert { date: total_bytes } into the standard result dict used by
    the PDF generator and state tracker:
      { date: { "status": "AVAIL"|"NOT AVAIL", "size_mb": float|None } }

    Only dates inside date_range are included in the report.
    Dates in combined_totals that fall outside date_range are logged but skipped.
    Days in date_range with no files → NOT AVAIL, size_mb = None.
    """
    result = {}
    for d in date_range:
        total   = combined_totals.get(d, 0)
        size_mb = round(total / (1024 * 1024), 1) if total > 0 else None
        result[d] = {
            "status" : "AVAIL" if total >= min_size_bytes else "NOT AVAIL",
            "size_mb": size_mb,
        }
    return result
def group_files_by_filename_date(folder_path):
    """
    For A350: extract the data date from the filename's SECOND segment.
    Filename format: QAR00012000260316053338.20260322203535.ET-ATQ.pmf
                     ─────────────────────── ──────────────
                       ignored (before dot)   YYYYMMDDHHMMSS  ← date here
    Split on '.', take segment[1], read first 8 chars as YYYYMMDD.
    Returns { date_object: total_size_bytes }
    """
    totals = {}
    try:
        entries = listdir_with_timeout(folder_path)
    except Exception as e:
        log.warning("    Cannot list data folder %s: %s", folder_path, e)
        return totals

    for fname in entries:
        fpath = os.path.join(folder_path, fname)
        if os.path.isdir(fpath):
            continue

        # Split on dot — need at least 2 segments
        stem = fname.split('.')[0]          # works with or without dot
        m = A350_DATE_RE.match(stem)
        if not m:
            continue
        try:
            size = os.path.getsize(fpath)
            d    = date(2000 + int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception:
            continue

        totals[d] = totals.get(d, 0) + size

    return totals


def scan_a350(path, exclusions, min_size_bytes, cur_year, cur_month, date_range):
    
    try:
        data_root = os.path.join(path, "Aug&Sept2025")
        if not os.path.isdir(data_root):
           log.error("  A350 fixed subfolder 'Aug&Sept2025' not found inside %s", path)
           return {"_error": f"'Aug&Sept2025' subfolder not found in {path}"}
        aircraft_list = listdir_with_timeout(data_root)
    except TimeoutError as e:
        log.error("TIMEOUT listing A350 path:\n%s", e)
        return {"_error": f"Network timeout accessing {path}"}
    except Exception as e:
        log.error("Cannot list A350 path %s: %s", path, e)
        return {"_error": str(e)}

    model_results = {}

    for aircraft in sorted(aircraft_list):
        if not AIRCRAFT_RE.match(aircraft):
            log.debug("  Skipping non-aircraft folder: %s", aircraft)
            continue
        if aircraft.upper() in exclusions:
            log.info("  Excluded by config: %s", aircraft)
            continue

        aircraft_path = os.path.join(data_root, aircraft)
        if not os.path.isdir(aircraft_path):
            continue

        log.info("  [A350] %s", aircraft)
        combined_totals = {}    # date → total bytes across ALL YYYYMMDD folders

        try:
            date_folders = listdir_with_timeout(aircraft_path)
        except Exception as e:
            log.warning("  Cannot list %s: %s", aircraft_path, e)
            continue

        for df in sorted(date_folders):
            if not _is_current_month_folder(df, cur_year, cur_month):
                continue

            # A350 files sit directly inside the YYYYMMDD folder (no subfolder)
            data_path = os.path.join(aircraft_path, df)
            log.info("    Scanning %s", df)
            day_totals = group_files_by_filename_date(data_path)

            if not day_totals:
                log.info("      No A350 files matched in %s", df)
            else:
                for d, sz in day_totals.items():
                    if d.year != cur_year or d.month != cur_month:
                       continue   # ignore dates outside current month (e.g. 2015 artefacts)
                    log.info("      %s  ->  %.1f MB", d, sz / (1024*1024))
                    combined_totals[d] = combined_totals.get(d, 0) + sz
        model_results[aircraft] = build_day_results(
            combined_totals, date_range, min_size_bytes
        )

    return model_results

# =============================================================================
# 4. MODEL-SPECIFIC SCANNERS
# =============================================================================

def _is_current_month_folder(folder_name, cur_year, cur_month):
    """
    Return True if folder_name is YYYYMMDD and matches cur_year + cur_month.
    """
    if not DATE_FOLDER_RE.match(folder_name):
        return False
    try:
        return int(folder_name[0:4]) == cur_year and \
               int(folder_name[4:6]) == cur_month
    except ValueError:
        return False


def scan_b737(path, exclusions, min_size_bytes, cur_year, cur_month, date_range):
    """
    B737 folder structure:
      <path>
        <AIRCRAFT>          e.g. ET-ALM  (aircraft registration = folder name)
          <YYYYMMDD>        date folder  - filter current year+month only
            ACMS            enter this subfolder
              <QAR files>   grouped by Date Modified, sizes summed per date

    Across all YYYYMMDD folders for the same aircraft the date totals are
    merged, so if the same date appears in two different YYYYMMDD folders
    the sizes are added together before the 10 MB check.
    """
    try:
        aircraft_list = listdir_with_timeout(path)
    except TimeoutError as e:
        log.error("TIMEOUT listing B737 path:\n%s", e)
        return {"_error": f"Network timeout accessing {path}"}
    except Exception as e:
        log.error("Cannot list B737 path %s: %s", path, e)
        return {"_error": str(e)}

    model_results = {}

    for aircraft in sorted(aircraft_list):

        # Auto-reject non-aircraft folder names (e.g. "FORMATING FILE")
        if not AIRCRAFT_RE.match(aircraft):
            log.debug("  Skipping non-aircraft folder: %s", aircraft)
            continue

        # User-configured exclusions
        if aircraft.upper() in exclusions:
            log.info("  Excluded by config: %s", aircraft)
            continue

        aircraft_path = os.path.join(path, aircraft)
        if not os.path.isdir(aircraft_path):
            continue

        log.info("  [B737] %s", aircraft)
        combined_totals = {}   # date → total bytes across ALL date folders

        try:
            date_folders = listdir_with_timeout(aircraft_path)
        except Exception as e:
            log.warning("  Cannot list %s: %s", aircraft_path, e)
            continue

        for df in sorted(date_folders):
            if not _is_current_month_folder(df, cur_year, cur_month):
                continue

            acms_path = os.path.join(aircraft_path, df, "ACMS")
            if not os.path.isdir(acms_path):
                log.debug("    %s has no ACMS subfolder - skipping", df)
                continue

            log.info("    Scanning %s\\ACMS", df)
            day_totals = group_files_by_mtime(acms_path)

            if not day_totals:
                log.info("      No files found in ACMS")
            else:
                for d, sz in day_totals.items():
                    if d.year != cur_year or d.month != cur_month:
                       continue   # ignore dates outside current month (e.g. 2015 artefacts)
                    log.info("      %s  ->  %.1f MB", d, sz / (1024*1024))
                    combined_totals[d] = combined_totals.get(d, 0) + sz
        model_results[aircraft] = build_day_results(
            combined_totals, date_range, min_size_bytes
        )

    return model_results


def scan_b777(path, exclusions, min_size_bytes, cur_year, cur_month, date_range):
    """
    B777 folder structure:
      <path>
        <AIRCRAFT>          e.g. ET-ANN  (aircraft registration = folder name)
          <YYYYMMDD>        date folder  - filter current year+month only
            ---FLDAT        ALWAYS enter this specific subfolder
              <.FLD files>  grouped by Date Modified, sizes summed per date

    The ---AQDAT and ---RPDAT sibling folders are intentionally ignored.
    """
    try:
        aircraft_list = listdir_with_timeout(path)
    except TimeoutError as e:
        log.error("TIMEOUT listing B777 path:\n%s", e)
        return {"_error": f"Network timeout accessing {path}"}
    except Exception as e:
        log.error("Cannot list B777 path %s: %s", path, e)
        return {"_error": str(e)}

    model_results = {}

    for aircraft in sorted(aircraft_list):

        if not AIRCRAFT_RE.match(aircraft):
            log.debug("  Skipping non-aircraft folder: %s", aircraft)
            continue

        if aircraft.upper() in exclusions:
            log.info("  Excluded by config: %s", aircraft)
            continue

        aircraft_path = os.path.join(path, aircraft)
        if not os.path.isdir(aircraft_path):
            continue

        log.info("  [B777] %s", aircraft)
        combined_totals = {}

        try:
            date_folders = listdir_with_timeout(aircraft_path)
        except Exception as e:
            log.warning("  Cannot list %s: %s", aircraft_path, e)
            continue

        for df in sorted(date_folders):
            if not _is_current_month_folder(df, cur_year, cur_month):
                continue

            fldat_path = os.path.join(aircraft_path, df, "---FLDAT")
            if not os.path.isdir(fldat_path):
                log.debug("    %s has no ---FLDAT subfolder - skipping", df)
                continue

            log.info("    Scanning %s\\---FLDAT", df)
            day_totals = group_files_by_mtime(fldat_path)

            if not day_totals:
                log.info("      No files found in ---FLDAT")
            else:
                for d, sz in day_totals.items():
                    if d.year != cur_year or d.month != cur_month:
                       continue   # ignore dates outside current month (e.g. 2015 artefacts)
                    log.info("      %s  ->  %.1f MB", d, sz / (1024*1024))
                    combined_totals[d] = combined_totals.get(d, 0) + sz

        model_results[aircraft] = build_day_results(
            combined_totals, date_range, min_size_bytes
        )

    return model_results


# ── Dispatcher: maps model label → scanner function ───────────────────────────
# To add a new model: write its scanner function above, then add it here.
MODEL_SCANNERS = {
    "B737": scan_b737,
    "B777": scan_b777,
    "A350": scan_a350,
}


# =============================================================================
# 5. MAIN SCAN
# =============================================================================
def scan_all_paths(paths, cfg):
    """
    Run the appropriate scanner for each configured path.
    Returns (results_dict, date_range_list).

    results_dict structure:
      {
        "B737": {
          "ET-ALM": {
            date(2026,3,18): {"status":"AVAIL",     "size_mb":45.3},
            date(2026,3,19): {"status":"NOT AVAIL", "size_mb":None},
            ...
          },
          ...
        },
        "B777": { ... },
      }
    """
    today     = date.today()
    cur_year  = today.year
    cur_month = today.month
    first_day = date(cur_year, cur_month, 1)

    min_size = float(cfg["VALIDATION"].get("min_file_size_mb", "10")) * 1024 * 1024

    date_range = []
    d = first_day
    while d <= today:
        date_range.append(d)
        d += timedelta(days=1)

    results = {}

    for model, path in paths:
        log.info("=== Scanning model %s  |  %s ===", model, path)

        exclusions = get_exclusions(cfg, model)
        if exclusions:
            log.info("  Exclusion list: %s", ", ".join(sorted(exclusions)))

        scanner = MODEL_SCANNERS.get(model)
        if scanner is None:
            msg = (f"No scanner implemented for model '{model}'. "
                   f"Supported: {', '.join(MODEL_SCANNERS.keys())}")
            log.warning("  %s", msg)
            results[model] = {"_error": msg}
            continue

        model_results = scanner(
            path, exclusions, min_size, cur_year, cur_month, date_range
        )

        if "_error" in model_results:
            results[model] = model_results
        else:
            n = len(model_results)
            if n == 0:
                log.info("  %s: 0 aircraft found.  "
                         "Check the path and that aircraft folders "
                         "match the registration pattern XX-XXX.", model)
            else:
                log.info("  %s: %d aircraft found", model, n)
            results[model] = model_results

    return results, date_range


# =============================================================================
# 6. STATE  -  save / load for change-highlight between runs
# =============================================================================
def load_last_state():
    if not os.path.exists(STATE_FILE):
        return {}
    try:
        with open(STATE_FILE, "r") as f:
            raw = json.load(f)
        state = {}
        for model, tails in raw.items():
            state[model] = {}
            for tail, days in tails.items():
                state[model][tail] = {}
                for ds, info in days.items():
                    state[model][tail][ds] = info
        return state
    except Exception as e:
        log.warning("Could not load last state: %s", e)
        return {}


def save_state(results):
    try:
        serializable = {}
        for model, tails in results.items():
            if isinstance(tails, dict) and "_error" not in tails:
                serializable[model] = {}
                for tail, days in tails.items():
                    serializable[model][tail] = {
                        d.isoformat(): info for d, info in days.items()
                    }
        with open(STATE_FILE, "w") as f:
            json.dump(serializable, f, indent=2)
    except Exception as e:
        log.warning("Could not save state: %s", e)


def find_new_today(results, last_state):
    """
    Return set of (model, tail, date_iso) tuples newly AVAIL since last run.
    """
    new_today = set()
    for model, tails in results.items():
        if "_error" in tails:
            continue
        for tail, days in tails.items():
            for d, info in days.items():
                if info["status"] != "AVAIL":
                    continue
                d_iso = d.isoformat()
                prev = (last_state
                        .get(model, {})
                        .get(tail, {})
                        .get(d_iso, {})
                        .get("status", "NOT AVAIL"))
                if prev != "AVAIL":
                    new_today.add((model, tail, d_iso))
    return new_today



def calc_percentages(data):
    """
    Works on both:
      - scan results:  {model: {tail: {date: {"status": "AVAIL"}}}}
      - combined dict: {model: {tail: {date: "AVAIL(R)" / "AVAIL(Fops)" / ...}}}
    Any string containing 'AVAIL' counts as available.
    """
    percs = {}
    for model, tails in data.items():
        if not isinstance(tails, dict) or "_error" in tails:
            continue
        total = avail = 0
        for tail, days in tails.items():
            for d, val in days.items():
                total += 1
                status = val["status"] if isinstance(val, dict) else str(val)
                if "AVAIL" in status.upper():
                    avail += 1
        if total == 0:
            continue
        percs[model] = {
            "avail_pct":     round(avail / total * 100),
            "not_avail_pct": round((total - avail) / total * 100),
            "total":         total,
        }
    return percs
# =============================================================================
# 7. PDF GENERATION
# =============================================================================
def generate_pdf(percentages, output_path, period_label=""):
    if not period_label:
        today    = date.today()
        week_num = (today.day - 1) // 7 + 1
        ordinal  = {1: "1ST", 2: "2ND", 3: "3RD"}.get(week_num, f"{week_num}TH")
        period_label = f"{today.strftime('%b %Y').upper()} {ordinal} WEEK DATA"

    PAGE_W, PAGE_H = landscape(A4)
    MARGIN = 1.5 * cm

    c = pdf_canvas.Canvas(output_path, pagesize=landscape(A4))

    # ── Dark background ───────────────────────────────────────────────────────
    c.setFillColor(colors.HexColor("#1e1e1e"))
    c.rect(0, 0, PAGE_W, PAGE_H, fill=1, stroke=0)

    # ── Logos ─────────────────────────────────────────────────────────────────
    logo_et_path = os.path.join(BASE_DIR, "logo_et.png")
    logo_80_path = os.path.join(BASE_DIR, "logo_80years.png")
    if os.path.exists(logo_et_path):
        try:
            c.drawImage(logo_et_path, MARGIN, PAGE_H - MARGIN - 1.5*cm,
                        height=1.5*cm, preserveAspectRatio=True, mask="auto")
        except Exception:
            pass
    if os.path.exists(logo_80_path):
        try:
            c.drawImage(logo_80_path, PAGE_W - MARGIN - 3.5*cm,
                        PAGE_H - MARGIN - 1.0*cm,
                        height=1.0*cm, preserveAspectRatio=True, mask="auto")
        except Exception:
            pass

    # ── Title ─────────────────────────────────────────────────────────────────
    c.setFont("Helvetica-Bold", 18)
    c.setFillColor(colors.white)
    c.drawCentredString(PAGE_W / 2, PAGE_H - MARGIN - 1.1*cm, period_label)

    # ── Chart area layout ─────────────────────────────────────────────────────
    models       = list(percentages.keys())
    n            = len(models)
    CHART_TOP    = PAGE_H - MARGIN - 2.6*cm
    LEGEND_H     = 1.2 * cm
    CHART_BOTTOM = MARGIN + LEGEND_H + 0.8*cm
    CHART_H      = CHART_TOP - CHART_BOTTOM

    LABEL_W  = 4.5 * cm
    BAR_X0   = MARGIN + LABEL_W
    BAR_AREA = PAGE_W - 2*MARGIN - LABEL_W - 1.8*cm

    ROW_H  = CHART_H / n if n > 0 else 60
    BAR_H  = min(ROW_H * 0.33, 20)
    BAR_GAP = min(ROW_H * 0.08, 8)

    # ── Gridlines & X-axis labels ─────────────────────────────────────────────
    for pct_x in range(0, 101, 20):
        x = BAR_X0 + BAR_AREA * pct_x / 100
        c.setStrokeColor(colors.HexColor("#444444"))
        c.setLineWidth(0.5)
        c.line(x, CHART_BOTTOM, x, CHART_TOP)
        c.setFont("Helvetica", 8)
        c.setFillColor(colors.HexColor("#aaaaaa"))
        c.drawCentredString(x, CHART_BOTTOM - 14, f"{pct_x}%")

    # ── Bars ──────────────────────────────────────────────────────────────────
    for i, model in enumerate(reversed(models)):
        pct        = percentages[model]
        avail      = pct["avail_pct"]
        not_a      = pct["not_avail_pct"]
        row_centre = CHART_BOTTOM + (i + 0.5) * ROW_H
        y_not      = row_centre + BAR_GAP / 2           # NOT AVAIL (top)
        y_avail    = row_centre - BAR_H - BAR_GAP / 2   # AVAIL (bottom)

        # Model label
        c.setFont("Helvetica-Bold", 11)
        c.setFillColor(colors.white)
        c.drawRightString(BAR_X0 - 8, row_centre - 5, model)

        # NOT AVAIL bar
        na_w = BAR_AREA * not_a / 100
        if na_w > 0:
            c.setFillColor(colors.HexColor("#c0392b"))
            c.rect(BAR_X0, y_not, na_w, BAR_H, fill=1, stroke=0)
        c.setFont("Helvetica-Bold", 9)
        c.setFillColor(colors.white)
        c.drawString(BAR_X0 + na_w + 5, y_not + BAR_H / 2 - 4, f"{not_a}%")

        # AVAIL bar
        av_w = BAR_AREA * avail / 100
        if av_w > 0:
            c.setFillColor(colors.HexColor("#27ae60"))
            c.rect(BAR_X0, y_avail, av_w, BAR_H, fill=1, stroke=0)
        c.setFont("Helvetica-Bold", 9)
        c.setFillColor(colors.white)
        c.drawString(BAR_X0 + av_w + 5, y_avail + BAR_H / 2 - 4, f"{avail}%")

    # ── Legend ────────────────────────────────────────────────────────────────
    leg_y  = MARGIN + 0.25*cm
    leg_x  = PAGE_W / 2 - 3.5*cm
    BOX_SZ = 12

    c.setFillColor(colors.HexColor("#c0392b"))
    c.rect(leg_x, leg_y, BOX_SZ, BOX_SZ, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica", 9)
    c.drawString(leg_x + BOX_SZ + 5, leg_y + 2, "NOT AVAIL")

    c.setFillColor(colors.HexColor("#27ae60"))
    c.rect(leg_x + 110, leg_y, BOX_SZ, BOX_SZ, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.drawString(leg_x + 110 + BOX_SZ + 5, leg_y + 2, "AVAIL")

    # ── Footer ────────────────────────────────────────────────────────────────
    now = datetime.now()
    c.setFont("Helvetica", 7)
    c.setFillColor(colors.HexColor("#888888"))
    c.drawCentredString(PAGE_W / 2, MARGIN - 0.35*cm,
        f"Ethiopian Airlines  ·  Line Maintenance Planning  ·  "
        f"Generated: {now.strftime('%d %B %Y at %H:%M')}")

    c.save()
    log.info("PDF saved: %s", output_path)
    return output_path
# =============================================================================
# 7b. EXCEL GENERATION
# =============================================================================
def parse_excel_to_dict(path):
    from openpyxl import load_workbook
    from datetime import date as date_type, datetime as datetime_type
    result = {}
    wb = load_workbook(path, data_only=True)
    for sheet_name in wb.sheetnames:
        ws    = wb[sheet_name]
        model = sheet_name.upper()
        result[model] = {}

        # Row 1: read dates from col B onwards
        date_map = {}
        for col in range(2, ws.max_column + 1):
            val = ws.cell(row=1, column=col).value
            if isinstance(val, datetime_type):
                date_map[col] = val.date()
            elif isinstance(val, date_type):
                date_map[col] = val

        # Row 3+: tail in col A, statuses in date columns
        for row in range(3, ws.max_row + 1):
            tail = ws.cell(row=row, column=1).value
            if not tail or not isinstance(tail, str):
                continue
            tail = tail.strip().upper()
            if not AIRCRAFT_RE.match(tail):
                continue
            result[model][tail] = {}
            for col, d in date_map.items():
                val = ws.cell(row=row, column=col).value
                result[model][tail][d] = (
                    "AVAIL" if val and "AVAIL" in str(val).upper()
                    else "NOT AVAIL"
                )
    return result

def generate_combined_excel(report_xlsx, fops_xlsx, output_path):
    from datetime import datetime as dt_type

    report_data = parse_excel_to_dict(report_xlsx)
    fops_data   = parse_excel_to_dict(fops_xlsx)

    FILL_BOTH    = PatternFill("solid", fgColor="92D050")  # green  – both AVAIL
    FILL_R       = PatternFill("solid", fgColor="FFD700")  # gold   – AVAIL(R) only
    FILL_FOPS    = PatternFill("solid", fgColor="00B0F0")  # blue   – AVAIL(Fops) only
    FILL_NONE    = PatternFill("solid", fgColor="FF0000")  # red    – both NOT AVAIL
    FILL_HEADER  = PatternFill("solid", fgColor="003366")
    FONT_HDR     = Font(name="Arial", bold=True,  size=11, color="FFFFFF")
    FONT_DATE    = Font(name="Arial", bold=True,  size=11)
    FONT_CELL    = Font(name="Arial", bold=False, size=11)
    A_CENTER     = Alignment(horizontal="center", vertical="center", wrap_text=True)
    A_LEFT       = Alignment(horizontal="left",   vertical="center")

    all_models = sorted(set(list(report_data.keys()) + list(fops_data.keys())))
    wb = Workbook()
    wb.remove(wb.active)

    for model in all_models:
        ws       = wb.create_sheet(title=model)
        r_tails  = report_data.get(model, {})
        f_tails  = fops_data.get(model, {})

        all_dates = sorted(
            set(d for t in r_tails.values() for d in t)
            | set(d for t in f_tails.values() for d in t)
        )
        all_tails = sorted(set(r_tails) | set(f_tails))

        # Row 1 — dates
        for ci, d in enumerate(all_dates, start=2):
            cell               = ws.cell(row=1, column=ci,
                                         value=dt_type(d.year, d.month, d.day))
            cell.number_format = "d-mmm"
            cell.font          = FONT_DATE
            cell.alignment     = A_CENTER
            ws.column_dimensions[get_column_letter(ci)].width = 13

        # Row 2 — model label
        lbl           = ws.cell(row=2, column=1, value=model)
        lbl.font      = FONT_HDR
        lbl.fill      = FILL_HEADER
        lbl.alignment = A_CENTER
        ws.column_dimensions["A"].width = 14

        # Row 3+ — one row per aircraft
        for ri, tail in enumerate(all_tails, start=3):
            ws.cell(row=ri, column=1, value=tail).alignment = A_LEFT

            for ci, d in enumerate(all_dates, start=2):
                r_avail = r_tails.get(tail, {}).get(d, "NOT AVAIL") == "AVAIL"
                f_avail = f_tails.get(tail, {}).get(d, "NOT AVAIL") == "AVAIL"

                if   r_avail and f_avail:      value, fill = "AVAIL",        FILL_BOTH
                elif r_avail and not f_avail:  value, fill = "AVAIL(R)",     FILL_R
                elif not r_avail and f_avail:  value, fill = "AVAIL(Fops)",  FILL_FOPS
                else:                          value, fill = "NOT AVAIL",    FILL_NONE

                cell           = ws.cell(row=ri, column=ci, value=value)
                cell.fill      = fill
                cell.font      = FONT_CELL
                cell.alignment = A_CENTER

        ws.freeze_panes = "B3"

    wb.save(output_path)
    log.info("Combined Excel saved: %s", output_path)
    return output_path

def generate_excel(results, date_range, new_today, output_path):
    """
    Generate an Excel workbook matching the format of the reference template:
      - One sheet per aircraft model (named after the model)
      - Row 1  : dates as datetime objects, formatted "d-mmm", bold
      - Row 2  : model name label (col A), bold, centred
      - Rows 3+: tail number (col A), then AVAIL / NOT AVAIL per date column
      - AVAIL    -> green fill  (#92D050)  matching reference
      - NOT AVAIL-> red fill   (#FF0000)  matching reference
      - NEW (also AVAIL) -> bright green fill (#00B050)
    """
    FILL_AVAIL     = PatternFill("solid", fgColor="92D050")   # green  (reference exact)
    FILL_NEW       = PatternFill("solid", fgColor="00B050")   # bright green for new today
    FILL_NOT_AVAIL = PatternFill("solid", fgColor="FF0000")   # red    (reference exact)
    FILL_HEADER    = PatternFill("solid", fgColor="003366")   # navy for model label row
    FONT_DATE      = Font(name="Arial", bold=True,  size=11)
    FONT_MODEL     = Font(name="Arial", bold=True,  size=11, color="FFFFFF")
    FONT_TAIL      = Font(name="Arial", bold=False, size=11)
    FONT_STATUS    = Font(name="Arial", bold=False, size=11)
    ALIGN_CENTER   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ALIGN_LEFT     = Alignment(horizontal="left",   vertical="center")

    wb = Workbook()
    wb.remove(wb.active)   # remove default blank sheet

    for model in sorted(results.keys()):
        tails = results[model]
        ws    = wb.create_sheet(title=model)

        # ── Row 1: dates (column B onwards) ──────────────────────────────────
        for col_i, d in enumerate(date_range, start=2):   # B=2
            cell = ws.cell(row=1, column=col_i, value=d)
            cell.number_format = "d-mmm"
            cell.font          = FONT_DATE
            cell.alignment     = ALIGN_CENTER
            ws.column_dimensions[get_column_letter(col_i)].width = 10

        # ── Row 2: model label spanning column A ─────────────────────────────
        label_cell            = ws.cell(row=2, column=1, value=model)
        label_cell.font       = FONT_MODEL
        label_cell.fill       = FILL_HEADER
        label_cell.alignment  = ALIGN_CENTER

        # ── Column A width ────────────────────────────────────────────────────
        ws.column_dimensions["A"].width = 14

        # ── Rows 3+: one row per aircraft ─────────────────────────────────────
        if "_error" in tails:
            err_cell       = ws.cell(row=3, column=1, value=f"ERROR: {tails['_error']}")
            err_cell.font  = Font(name="Arial", bold=True, size=11, color="FF0000")
            continue

        for row_i, tail in enumerate(sorted(tails.keys()), start=3):
            days_data = tails[tail]

            # Tail number cell
            tail_cell           = ws.cell(row=row_i, column=1, value=tail)
            tail_cell.font      = FONT_TAIL
            tail_cell.alignment = ALIGN_LEFT

            # Status cells
            for col_i, d in enumerate(date_range, start=2):
                info    = days_data.get(d, {"status": "NOT AVAIL"})
                status  = info["status"]
                d_iso   = d.isoformat()
                is_new  = (model, tail, d_iso) in new_today

                if status == "AVAIL":
                    value = "AVAIL"
                    fill  = FILL_NEW if is_new else FILL_AVAIL
                else:
                    value = "NOT AVAIL"
                    fill  = FILL_NOT_AVAIL

                cell           = ws.cell(row=row_i, column=col_i, value=value)
                cell.fill      = fill
                cell.font      = FONT_STATUS
                cell.alignment = ALIGN_CENTER

        # ── Freeze panes: keep row 1 and col A visible while scrolling ────────
        ws.freeze_panes = "B3"

    wb.save(output_path)
    log.info("Excel saved: %s", output_path)
    return output_path
# =============================================================================
# 8. EMAIL
# =============================================================================
def send_email(cfg, pdf_path, results, new_today,xlsx_path=None):
    smtp_server = cfg["EMAIL"]["smtp_server"]
    smtp_port   = int(cfg["EMAIL"]["smtp_port"])
    sender      = cfg["EMAIL"]["sender_email"]
    password    = cfg["EMAIL"]["sender_password"]
    recipient   = cfg["EMAIL"]["recipient_email"]
    cc_raw      = cfg["EMAIL"].get("cc_emails", "").strip()

    today = date.today()

    total_avail = sum(
        1 for tails in results.values() if "_error" not in tails
        for days in tails.values()
        for info in days.values() if info["status"] == "AVAIL"
    )
    total_checked = sum(
        1 for tails in results.values() if "_error" not in tails
        for days in tails.values() for _ in days
    )

    subject = (
        f"ACMS QAR Status - {today.strftime('%d %b %Y')} - "
        f"{total_avail}/{total_checked} AVAIL"
        + (f" - {len(new_today)} NEW" if new_today else "")
    )

    body  = "Ethiopian Airlines - Line Maintenance Planning\n"
    body += "ACMS QAR Data Status Report\n"
    body += "=" * 50 + "\n"
    body += f"Date    : {today.strftime('%d %B %Y')}\n"
    body += f"Period  : 01 {today.strftime('%B %Y')} to {today.strftime('%d %B %Y')}\n"
    body += f"AVAIL   : {total_avail} / {total_checked}\n"
    body += f"New     : {len(new_today)}\n"
    body += "=" * 50 + "\n\n"

    if new_today:
        body += "DATA NEWLY RECEIVED TODAY:\n"
        for (model, tail, d_iso) in sorted(new_today):
            body += f"  * {model}  {tail}  {d_iso}\n"
        body += "\n"

    body += "Full report is attached as PDF.\n\n"
    body += "Automated message - please do not reply.\n"
    body += "Line Maintenance Planning - QAR Monitor System\n"

    msg            = MIMEMultipart()
    msg["From"]    = sender
    msg["To"]      = recipient
    msg["Subject"] = subject
    cc_list = [e.strip() for e in cc_raw.split(",") if e.strip()]
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    msg.attach(MIMEText(body, "plain"))

    with open(pdf_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition",
                    f'attachment; filename="{os.path.basename(pdf_path)}"')
    msg.attach(part)
    
    if xlsx_path and os.path.exists(xlsx_path):
        with open(xlsx_path, "rb") as f:
             xpart = MIMEBase("application", "octet-stream")
             xpart.set_payload(f.read())
        encoders.encode_base64(xpart)
        xpart.add_header("Content-Disposition",
                         f'attachment; filename="{os.path.basename(xlsx_path)}"')
        msg.attach(xpart)

    with smtplib.SMTP(smtp_server, smtp_port) as srv:
        srv.ehlo()
        srv.starttls()
        srv.login(sender, password)
        srv.sendmail(sender, [recipient] + cc_list, msg.as_string())
    log.info("Email sent to %s", recipient)


# =============================================================================
# 9. MAIN
# =============================================================================
def main():
    send_mail_flag = "--no-email" not in sys.argv

    cfg        = load_config()
    paths      = get_paths(cfg)
    output_dir = cfg["REPORT"]["output_folder"]
    prefix     = cfg["REPORT"]["report_prefix"]
    os.makedirs(output_dir, exist_ok=True)

    log.info("QAR ACMS scan starting - %d model path(s)", len(paths))
    for model, path in paths:
        log.info("  [%s] %s", model, path)

    # ── Month selection ───────────────────────────────────────────────────────
    today = date.today()
    print("\n  Which month do you want to report?")
    print("  [1] Current month  ({})".format(today.strftime("%B %Y")))
    from datetime import date as _d
    first_of_month = today.replace(day=1)
    prev_last      = first_of_month - timedelta(days=1)
    print("  [2] Previous month ({})".format(prev_last.strftime("%B %Y")))
    while True:
        choice = input("  Enter 1 or 2: ").strip()
        if choice in ("1", "2"):
            break
        print("  Please enter 1 or 2.")

    if choice == "2":
        report_year  = prev_last.year
        report_month = prev_last.month
    else:
        report_year  = today.year
        report_month = today.month

    log.info("Reporting period: %s %d", 
             date(report_year, report_month, 1).strftime("%B"), report_year)

    last_state            = load_last_state()
    results, date_range   = scan_all_paths(paths, cfg,
                                           report_year, report_month)
    new_today             = find_new_today(results, last_state)

    if new_today:
        log.info("%d new arrival(s) detected today", len(new_today))
    else:
        log.info("No new arrivals since last run")

    save_state(results)

    ts        = datetime.now().strftime("%Y%m%d_%H%M%S")
    pdf_path  = os.path.join(output_dir, f"{prefix}_{ts}.pdf")
    xlsx_path = os.path.join(output_dir, f"{prefix}_{ts}.xlsx")

    try:
        generate_excel(results, date_range, new_today, xlsx_path)
    except Exception as e:
        log.error("Excel generation failed: %s", e)
        xlsx_path = None

    # ── Optional Fops comparison ──────────────────────────────────────────────
    chart_data = results   # default: use scan results for PDF percentages
    if xlsx_path and os.path.exists(xlsx_path):
        fops_input = input(
            "\nEnter path to Fops Excel file to compare with report "
            "(or press Enter to skip): "
        ).strip().strip('"')
        if fops_input and os.path.exists(fops_input):
            combined_path = xlsx_path.replace(".xlsx", "_combined.xlsx")
            try:
                generate_combined_excel(xlsx_path, fops_input, combined_path)
                log.info("Combined report: %s", combined_path)
                chart_data = parse_excel_to_dict(combined_path)  # use combined for PDF
            except Exception as e:
                log.error("Combined Excel failed: %s", e)
        elif fops_input:
            log.warning("Fops file not found: %s", fops_input)

    # ── PDF: percentage bar chart ─────────────────────────────────────────────
    percentages = calc_percentages(chart_data)
    generate_pdf(percentages, pdf_path)

    # ── Optional Fops comparison ──────────────────────────────────────────
    if xlsx_path and os.path.exists(xlsx_path):
        fops_input = input(
            "\nEnter path to Fops Excel file to compare with report "
            "(or press Enter to skip): "
        ).strip().strip('"')
        if fops_input and os.path.exists(fops_input):
            combined_path = xlsx_path.replace(".xlsx", "_combined.xlsx")
            try:
                generate_combined_excel(xlsx_path, fops_input, combined_path)
                log.info("Combined report: %s", combined_path)
            except Exception as e:
                log.error("Combined Excel failed: %s", e)
        elif fops_input:
            log.warning("Fops file not found: %s", fops_input)

    if send_mail_flag:
        try:
            send_email(cfg, pdf_path, results, new_today, xlsx_path)
        except Exception as e:
            log.error("Email failed: %s", e)
    else:
        log.info("--no-email flag set, skipping email")

    log.info("Done. Report: %s", pdf_path)


if __name__ == "__main__":
    main()
