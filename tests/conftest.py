import asyncio
import os
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from word_document_server.core.layout import _SECTPR_ORDER  # noqa: E402


def run(coro):
    """Run an async tool function synchronously."""
    return asyncio.run(coro)


@pytest.fixture
def make_doc(tmp_path):
    """Factory: make_doc(name, builder=None) -> path of a saved .docx."""

    def _make(name="doc.docx", builder=None):
        path = tmp_path / name
        doc = Document()
        if builder:
            builder(doc)
        doc.save(path)
        return str(path)

    return _make


def assert_sectpr_schema_order(doc):
    """Every w:sectPr child must follow the CT_SectPr sequence (Word rejects bad order)."""
    order = [qn(t) for t in _SECTPR_ORDER]
    for sectPr in doc.element.body.iter(qn("w:sectPr")):
        positions = [order.index(c.tag) for c in sectPr if c.tag in order]
        assert positions == sorted(positions), [c.tag for c in sectPr]


def word_available() -> bool:
    if sys.platform != "win32" or os.environ.get("WORD_MCP_SKIP_WORD"):
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except OSError:
        return False


requires_word = pytest.mark.skipif(not word_available(),
                                   reason="needs Windows + Microsoft Word (set WORD_MCP_SKIP_WORD=1 to skip)")


def _automation_word_pids():
    """{pid: command line} of COM-launched (/Automation) WINWORD.EXE processes."""
    try:
        import win32com.client
        wmi = win32com.client.GetObject("winmgmts:")
        rows = wmi.ExecQuery("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'WINWORD.EXE'")
        return {int(r.ProcessId): r.CommandLine or "" for r in rows
                if "/automation" in (r.CommandLine or "").lower()}
    except Exception:
        return {}


@pytest.fixture(autouse=True)
def no_leaked_word(request):
    """Word tests must not leave a COM-launched WINWORD.EXE behind."""
    if request.module.__name__ not in ("test_word_render", "test_convert_to_pdf") or not word_available():
        yield
        return
    import time
    before = set(_automation_word_pids())
    yield
    deadline = time.time() + 15
    leaked = set(_automation_word_pids()) - before
    while leaked and time.time() < deadline:
        time.sleep(0.5)
        leaked = set(_automation_word_pids()) - before
    if leaked:
        import subprocess
        for pid in leaked:  # started during this test, COM-launched: ours to clean up
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
        pytest.fail(f"{request.node.name} leaked WINWORD.EXE {sorted(leaked)}")
