"""
Microsoft Word automation (Windows only) through a *private* Word instance.

Why not ``win32com.client.Dispatch`` / docx2pdf?  ``Dispatch`` attaches to the Word
the user already has open, and docx2pdf then calls ``Quit()`` on it - closing the
user's Word.  Here every job runs in its own ``DispatchEx`` instance:

* jobs are serialised with a lock (acquired with a timeout, never forever);
* the instance's PID is identified exactly (window caption, else a WMI query for a
  COM-launched WINWORD.EXE created after we started it); if it cannot be identified
  the job is refused, because a stuck Word could then not be stopped;
* a watchdog kills only that PID if the job overruns its timeout;
* COM proxies are released before ``CoUninitialize`` and we wait for the process to
  exit, so the next job never attaches to a half-closed instance;
* Word only ever opens a temporary copy from which "update fields" requests
  (settings ``w:updateFields`` and field ``w:dirty``) were removed: those make Word show a
  modal prompt that blocks automation (observed: ExportAsFixedFormat hangs).
"""
import csv
import datetime
import gc
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid
import zipfile
from typing import Callable, Optional, Set, Tuple, TypeVar

T = TypeVar("T")

_LOCK = threading.Lock()
_SYNCHRONIZE = 0x00100000
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


class WordAutomationError(RuntimeError):
    pass


class WordTimeout(WordAutomationError):
    pass


def word_com_available() -> Tuple[bool, str]:
    if sys.platform != "win32":
        return False, "Microsoft Word automation requires Windows with Microsoft Word installed."
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        return False, "pywin32 is not installed (pip install pywin32)."
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"))
    except OSError:
        return False, "Microsoft Word does not appear to be installed (Word.Application is not registered)."
    return True, ""


# --------------------------------------------------------------------------- process helpers

def _winword_pids() -> Set[int]:
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, timeout=15,
                             creationflags=_NO_WINDOW).stdout
    except Exception:
        return set()
    pids = set()
    for row in csv.reader(io.StringIO(out)):
        if len(row) > 1 and row[0].lower() == "winword.exe":
            try:
                pids.add(int(row[1]))
            except ValueError:
                pass
    return pids


def _pid_of(word) -> Optional[int]:
    """Exact PID of *this* Word instance: tag its main window caption, then look it up."""
    try:
        import win32gui
        import win32process
        tag = f"word-mcp-{uuid.uuid4().hex}"
        word.Caption = tag
        hwnd = win32gui.FindWindow("OpusApp", tag)
        if not hwnd:
            return None
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        return int(pid) or None
    except Exception:
        return None


def _pid_by_wmi(before: Set[int], started: datetime.datetime) -> Optional[int]:
    """Fallback: the single COM-launched WINWORD.EXE created after *started* and not in *before*.

    A Word the user opens normally has no "/Automation" switch, so it never matches.
    Returns None unless exactly one candidate exists.
    """
    try:
        import win32com.client
        wmi = win32com.client.GetObject("winmgmts:")
        rows = wmi.ExecQuery("SELECT ProcessId, CommandLine, CreationDate FROM Win32_Process "
                             "WHERE Name = 'WINWORD.EXE'")
        threshold = (started - datetime.timedelta(seconds=2)).strftime("%Y%m%d%H%M%S")
        candidates = []
        for row in rows:
            pid = int(row.ProcessId)
            cmd = row.CommandLine or ""
            created = (row.CreationDate or "")[:14]
            if pid not in before and "/automation" in cmd.lower() and created >= threshold:
                candidates.append(pid)
        return candidates[0] if len(candidates) == 1 else None
    except Exception:
        return None


def _wait_for_exit(pid: int, timeout_ms: int = 20000) -> None:
    try:
        import win32api
        import win32event
        handle = win32api.OpenProcess(_SYNCHRONIZE, False, pid)
    except Exception:
        return  # already gone or not accessible
    try:
        win32event.WaitForSingleObject(handle, timeout_ms)
    finally:
        win32api.CloseHandle(handle)


def _kill(pid: int, state: dict) -> None:
    """Watchdog: stop exactly our WINWORD.EXE; mark the job timed out only if that worked."""
    r = subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                       creationflags=_NO_WINDOW)
    if r.returncode == 0:
        state["timed_out"] = True


# --------------------------------------------------------------------------- job runner

def _run_job(job: Callable[[object], T], timeout: float) -> T:
    import win32com.client

    started = datetime.datetime.now()
    before = _winword_pids()
    state = {"timed_out": False}
    timer = None
    pid = None
    word = win32com.client.DispatchEx("Word.Application")
    try:
        pid = _pid_of(word) or _pid_by_wmi(before, started)
        if pid is None:
            raise WordAutomationError(
                "Could not identify the private Word process, so it could not be stopped if it "
                "got stuck; refusing to continue.")
        timer = threading.Timer(timeout, _kill, args=(pid, state))
        timer.daemon = True
        timer.start()
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        try:
            return job(word)
        except Exception as e:
            if state["timed_out"]:
                raise WordTimeout(f"Microsoft Word did not finish within {timeout:.0f}s and was stopped.") from None
            raise WordAutomationError(f"Word automation failed: {e}") from None
    finally:
        if timer is not None:
            timer.cancel()
        if not state["timed_out"]:
            try:
                for i in range(word.Documents.Count, 0, -1):
                    word.Documents(i).Close(0)
            except Exception:
                pass
            try:
                word.Quit(0)
            except Exception:
                pass
        word = None
        gc.collect()
        if pid:
            _wait_for_exit(pid)


def run_in_private_word(job: Callable[[object], T], timeout: float = 180,
                        lock_timeout: Optional[float] = None) -> T:
    """Run ``job(word)`` in a private hidden Word instance and return its result.

    Keep every COM object (documents, ranges) local to *job*: they are released when it
    returns, before COM is uninitialised.  Raises WordAutomationError / WordTimeout.
    """
    import pythoncom

    if not _LOCK.acquire(timeout=timeout if lock_timeout is None else lock_timeout):
        raise WordAutomationError("Another Microsoft Word job is still running; try again later.")
    try:
        pythoncom.CoInitialize()
        error = None
        result = None
        try:
            result = _run_job(job, timeout)
        except WordAutomationError as e:
            # drop traceback and the chained original exception: their frames would keep
            # COM proxies (doc, ranges) alive past CoUninitialize
            error = e
            error.__traceback__ = error.__context__ = error.__cause__ = None
        except Exception as e:  # DispatchEx itself failed, etc.
            error = WordAutomationError(f"Word automation failed: {e}")
        gc.collect()
        pythoncom.CoUninitialize()
        if error is not None:
            raise error
        return result
    finally:
        _LOCK.release()


# --------------------------------------------------------------------------- copies without "update fields" requests

_DIRTY_RE = re.compile(r'\s[A-Za-z_][\w.-]*:dirty="(?:true|1|on)"')
_UPDATE_FIELDS_RE = re.compile(
    r"<([A-Za-z_][\w.-]*):updateFields\b[^>]*?(?:/>|>\s*</\1:updateFields>)")


def prepare_copy_for_word(src: str, dst: str) -> bool:
    """Copy *src* to *dst* without w:updateFields / w:dirty. Returns True if any was present
    (i.e. the document wants its fields updated)."""
    wants_update = False
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                try:
                    text = data.decode("utf-8")
                except UnicodeDecodeError:
                    text = None
                if text is not None:
                    new = _DIRTY_RE.sub("", text)
                    if item.filename == "word/settings.xml":
                        new = _UPDATE_FIELDS_RE.sub("", new)
                    if new != text:
                        wants_update = True
                        data = new.encode("utf-8")
            zout.writestr(item, data)
    return wants_update


def _update_all(doc) -> Tuple[int, int]:
    tocs = doc.TablesOfContents.Count
    for i in range(1, tocs + 1):
        doc.TablesOfContents(i).Update()
    updated = 0
    for story in doc.StoryRanges:
        rng = story
        while rng is not None:
            updated += rng.Fields.Count
            rng.Fields.Update()
            rng = rng.NextStoryRange
    for i in range(1, tocs + 1):  # page numbers may shift after other fields update
        doc.TablesOfContents(i).UpdatePageNumbers()
    return tocs, updated


# --------------------------------------------------------------------------- public jobs

def update_fields(path: str, timeout: float = 180) -> Tuple[bool, str]:
    """Update all TOCs and fields (body, headers, footers, ...) of *path* in Word.

    Works on a temporary copy; the original is replaced only after Word succeeded, so a
    failure leaves the file (including its "update on open" request) untouched.
    """
    ok, msg = word_com_available()
    if not ok:
        return False, msg
    abspath = os.path.abspath(path)
    workdir = tempfile.mkdtemp(prefix="word_mcp_")
    try:
        copy_path = os.path.join(workdir, "update.docx")
        prepare_copy_for_word(abspath, copy_path)

        def job(word):
            doc = word.Documents.Open(copy_path, False, False, False)  # ConfirmConversions, ReadOnly, AddToRecentFiles
            tocs, updated = _update_all(doc)
            pages = doc.ComputeStatistics(2)  # wdStatisticPages
            doc.Save()
            doc.Close(0)
            return tocs, updated, pages

        try:
            tocs, updated, pages = run_in_private_word(job, timeout)
        except WordAutomationError as e:
            return False, str(e)
        shutil.copyfile(copy_path, abspath)
        return True, f"{tocs} table(s) of contents and {updated} field(s) updated; document has {pages} page(s)."
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


def export_pdf(path: str, pdf_path: str, timeout: float = 180) -> Tuple[bool, str]:
    """Export *path* to PDF with Word (heading bookmarks included).

    Works on a temporary copy, so the source is never modified or locked. If the document
    asks for fields to be updated (update-on-open flag or dirty fields), the copy's fields
    are updated before export, as Word would do when the user accepts its prompt.
    """
    ok, msg = word_com_available()
    if not ok:
        return False, msg
    pdf_path = os.path.abspath(pdf_path)
    workdir = tempfile.mkdtemp(prefix="word_mcp_")
    try:
        copy_path = os.path.join(workdir, "export.docx")
        wants_update = prepare_copy_for_word(os.path.abspath(path), copy_path)

        def job(word):
            doc = word.Documents.Open(copy_path, False, not wants_update, False)
            if wants_update:
                _update_all(doc)
            doc.ExportAsFixedFormat(
                OutputFileName=pdf_path, ExportFormat=17,  # wdExportFormatPDF
                OpenAfterExport=False, OptimizeFor=0, Range=0, Item=0,
                IncludeDocProps=True, KeepIRM=True, CreateBookmarks=1,  # wdExportCreateHeadingBookmarks
                DocStructureTags=True, BitmapMissingFonts=True, UseISO19005_1=False)
            doc.Close(0)

        try:
            run_in_private_word(job, timeout)
        except WordAutomationError as e:
            return False, str(e)
        if not os.path.exists(pdf_path) or os.path.getsize(pdf_path) == 0:
            return False, "Word reported success but no PDF was written."
        return True, "fields updated before export" if wants_update else "ok"
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
