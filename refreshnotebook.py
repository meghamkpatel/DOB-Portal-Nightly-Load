import os
import time
import datetime
import gc
import subprocess
import msvcrt

import pythoncom
import pywintypes
from win32com.client import DispatchEx


# -------------------------
# Config
# -------------------------
ONEDRIVE_ROOT = os.path.expandvars(r"<FILE PATH>")
FILE_MAIN = os.path.join(ONEDRIVE_ROOT, r"\NY Safety Inspections Coordination.xlsx")

LOCK_LEN = 2**31 - 1  # lock “entire file space” to avoid size-change deadlocks


# -------------------------
# Helpers: OneDrive
# -------------------------
def onedrive_pause():
    # Important: shell=True expects a STRING, not a list
    subprocess.run("onedrive.exe /pause", shell=True, check=False)

def onedrive_resume():
    subprocess.run("onedrive.exe /resume", shell=True, check=False)


# -------------------------
# Helpers: File stability & locking
# -------------------------
def wait_for_file_stable(path: str, stable_seconds: float = 2.0, timeout: float = 60.0) -> None:
    """
    Wait until the file exists and its size+mtime remain unchanged for stable_seconds.
    This helps when OneDrive is still syncing/rehydrating.
    """
    start = time.time()
    last = None
    stable_start = None

    while True:
        if time.time() - start > timeout:
            raise TimeoutError(f"File did not become stable in time: {path}")

        if not os.path.exists(path):
            time.sleep(0.5)
            continue

        try:
            st = os.stat(path)
            cur = (st.st_size, st.st_mtime)
        except OSError:
            time.sleep(0.5)
            continue

        if last is None or cur != last:
            last = cur
            stable_start = time.time()
        else:
            if stable_start and (time.time() - stable_start) >= stable_seconds:
                return

        time.sleep(0.25)


def lock_file(path: str):
    """
    Open and lock file to reduce chance of OneDrive/Excel overwrites/races.
    Note: This isn't a perfect “prevent Excel from touching it” lock in all cases,
    but it’s a practical guard against simultaneous writers.
    """
    fh = open(path, "r+b")
    msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, LOCK_LEN)
    return fh

def unlock_file(fh):
    if fh is None:
        return
    try:
        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, LOCK_LEN)
    finally:
        fh.close()

def disable_background_queries(wb):
    for conn in wb.Connections:
        try:
            conn.OLEDBConnection.BackgroundQuery = False
        except Exception:
            pass
        try:
            conn.ODBCConnection.BackgroundQuery = False
        except Exception:
            pass


# -------------------------
# Helpers: Retries
# -------------------------
def with_retries(fn, label: str, tries: int = 3, base_sleep: float = 2.0):
    """
    Retry wrapper for flaky COM operations (Open/Refresh/Save).
    """
    last_err = None
    for i in range(1, tries + 1):
        try:
            return fn()
        except (pywintypes.com_error, OSError, TimeoutError) as e:
            last_err = e
            sleep_s = base_sleep * i
            print(f"[WARN] {label} failed (attempt {i}/{tries}): {e}")
            if i < tries:
                time.sleep(sleep_s)
    raise last_err


# -------------------------
# Helpers: Excel orchestration
# -------------------------
def open_workbook(excel, path: str, update_links: int = 0):
    # You can set UpdateLinks=2 if you *need* link updates at open
    return excel.Workbooks.Open(
        path,
        UpdateLinks=update_links,
        ReadOnly=False,
        IgnoreReadOnlyRecommended=True
    )


def refresh_workbook(excel, wb, name: str, commit_model: bool = False):
    """
    Deterministic refresh:
      - RefreshAll
      - Wait for async queries
      - Optionally force PowerPivot model commit (critical for model-linked workbooks)
    """
    print(f"[INFO] Refreshing: {name}")
    wb.RefreshAll()
    excel.CalculateUntilAsyncQueriesDone()

    if commit_model:
        # This is the “missing piece” in your earlier script for model-linked workbooks.
        try:
            wb.Model.Refresh()
            excel.CalculateUntilAsyncQueriesDone()
        except Exception as e:
            # Some workbooks don’t have a model; don’t crash if absent
            print(f"[WARN] Model.Refresh skipped/failed for {name}: {e}")

    wb.Save()
    print(f"[INFO] Done: {name}")


# -------------------------
# Main
# -------------------------
def run_pipeline():
    pythoncom.CoInitialize()

    excel = None
    wb1 = None
    lock1 = None

    try:
        # 1) Pause OneDrive to avoid sync writes mid-refresh
        onedrive_pause()

        # 2) Ensure files are stable locally
        for f in (FILE_MAIN):
            with_retries(lambda p=f: wait_for_file_stable(p, stable_seconds=2, timeout=90),
                         f"wait_for_file_stable({os.path.basename(f)})",
                         tries=3)

        # 3) Lock files (best-effort)
        lock1 = with_retries(lambda: lock_file(FILE_MAIN), f"lock({os.path.basename(FILE_MAIN)})")

        # 4) Start Excel
        excel = DispatchEx("Excel.Application")
        excel.Visible = True
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False  # prevents surprise prompts

        # 5) Open workbooks (explicit order, explicit retries)
        wb1 = with_retries(lambda: open_workbook(excel, FILE_MAIN, update_links=2),
                           "open wb1")
        disable_background_queries(wb1)

        # 6) Refresh
        with_retries(lambda: refresh_workbook(excel, wb1, "NY Safety Inspections Coordination.xlsx", commit_model=True),
                     "refresh wb1", tries=3)

        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ws = wb1.Sheets("Raw Data (do not edit) -->")
        ws.Range("D12").Value = ts
        ws.Range("D13").Value = ts
        wb1.Save()

        print("[INFO] Pipeline completed successfully.")

    finally:
        # Close Workbooks
        try:
            if wb1 is not None:
                wb1.Close(SaveChanges=False)
        except Exception:
            pass

        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass

        # COM cleanup
        try:
            del wb1, excel
        except Exception:
            pass
        gc.collect()
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

        # Unlock files
        unlock_file(lock1)

        # Resume OneDrive
        onedrive_resume()


if __name__ == "__main__":
    run_pipeline()
