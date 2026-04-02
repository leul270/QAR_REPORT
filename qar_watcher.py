"""
qar_watcher.py
==============
Monitors all configured QAR server paths for newly uploaded files
and triggers qar_report.py when an upload batch is detected.

The server folder is accessed directly (no credentials required).
Runs silently via pythonw.exe (no console window).
"""

import os, sys, time, logging, subprocess, configparser
from watchdog.observers import Observer
from watchdog.events    import FileSystemEventHandler

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR  = os.path.join(BASE_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(os.path.join(LOG_DIR, "qar_watcher.log"))],
)
log = logging.getLogger(__name__)

BATCH_SETTLE_SECONDS = 60
COOLDOWN_SECONDS     = 300


def load_config():
    cfg_path = os.path.join(BASE_DIR, "config.ini")
    cfg = configparser.ConfigParser()
    cfg.read(cfg_path)
    return cfg


def get_paths(cfg):
    paths = []
    if "PATHS" not in cfg:
        return paths
    i = 1
    while True:
        key = f"path_{i}"
        if key not in cfg["PATHS"]:
            break
        raw = cfg["PATHS"][key].strip()
        if raw and not raw.startswith("#"):
            model = raw.rstrip("\\").split("\\")[-1].upper()
            paths.append((model, raw))
        i += 1
    return paths


class QARUploadHandler(FileSystemEventHandler):
    def __init__(self):
        super().__init__()
        self._last_event  = 0
        self._last_report = 0
        self._pending     = False

    def on_created(self, event):
        if event.is_directory: return
        self._last_event = time.time()
        if not self._pending:
            self._pending = True
            log.info("New file detected: %s – waiting %ds for batch to settle...",
                     os.path.basename(event.src_path), BATCH_SETTLE_SECONDS)

    def on_modified(self, event):
        if event.is_directory: return
        self._last_event = time.time()

    def check_and_trigger(self, report_script):
        if not self._pending: return
        now = time.time()
        if now - self._last_event  < BATCH_SETTLE_SECONDS: return
        if now - self._last_report < COOLDOWN_SECONDS:
            self._pending = False; return
        self._pending = False; self._last_report = now
        log.info("Batch settled – launching report...")
        subprocess.Popen(
            [sys.executable, report_script],
            creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
        )


def main():
    cfg           = load_config()
    paths         = get_paths(cfg)
    report_script = os.path.join(BASE_DIR, "qar_report.py")

    if not paths:
        log.error("No paths configured in [PATHS] section."); sys.exit(1)
    if not os.path.exists(report_script):
        log.error("qar_report.py not found."); sys.exit(1)

    handler  = QARUploadHandler()
    observer = Observer()

    for model, path in paths:
        try:
            observer.schedule(handler, path, recursive=True)
            log.info("Watching [%s] %s", model, path)
        except Exception as e:
            log.warning("Could not watch [%s] %s: %s", model, path, e)

    observer.start()
    log.info("Watcher active. Settle: %ds | Cooldown: %ds",
             BATCH_SETTLE_SECONDS, COOLDOWN_SECONDS)

    try:
        while True:
            time.sleep(1)
            handler.check_and_trigger(report_script)
    except KeyboardInterrupt:
        log.info("Watcher stopped.")
    finally:
        observer.stop()
        observer.join()


if __name__ == "__main__":
    main()
