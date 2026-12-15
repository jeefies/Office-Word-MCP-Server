"""Protocol-level tests: tool registration, calls through MCP, and a clean stdio stream."""
import asyncio
import json
import os
import subprocess
import sys

from docx import Document

from conftest import ROOT

NEW_TOOLS = {
    "get_page_setup", "set_page_setup", "add_section_break", "get_headers_footers",
    "set_header", "set_footer", "add_page_numbers", "add_hyperlink", "add_comment",
    "add_table_of_contents", "update_document_fields",
}


def _field(obj, snake, camel):
    """Read a protocol field under mcp v2 (snake_case) or v1 (camelCase) without warnings."""
    names = getattr(type(obj), "model_fields", {})
    return getattr(obj, snake if snake in names else camel)


def _server():
    from word_document_server import main
    if not getattr(main, "_test_registered", False):
        main.register_tools()
        main._test_registered = True
    return main.mcp


def _call_all(tmp_path):
    from fastmcp import Client

    path = str(tmp_path / "mcp.docx")

    async def go():
        async with Client(_server()) as c:
            tools = {t.name: t for t in await c.list_tools()}

            async def call(name, **args):
                r = await c.call_tool(name, args)
                return r.content[0].text

            out = {"tools": tools}
            out["create"] = await call("create_document", filename=path, title="T")
            await call("add_heading", filename=path, text="第一章", level=1)
            await call("add_paragraph", filename=path, text="正文 see the docs here.")
            out["setup"] = await call("set_page_setup", filename=path, paper_size="A4",
                                      margin_left=3.18, margin_right=3.18)
            out["header"] = await call("set_header", filename=path, text="报告\t\t{DATE}", border_line=True)
            out["footer"] = await call("add_page_numbers", filename=path, template="第 {PAGE} 页 共 {NUMPAGES} 页")
            out["break"] = await call("add_section_break", filename=path, orientation="landscape")
            out["link"] = await call("add_hyperlink", filename=path, url="https://example.com",
                                     paragraph_index=1, target_text="docs")
            out["comment"] = await call("add_comment", filename=path, paragraph_index=1,
                                        comment_text="批注", target_text="正文")
            out["toc"] = await call("add_table_of_contents", filename=path, title="目录")
            out["get_setup"] = json.loads(await call("get_page_setup", filename=path))
            out["get_hf"] = json.loads(await call("get_headers_footers", filename=path))
            return out

    return path, asyncio.run(go())


def test_new_tools_registered_with_annotations():
    from fastmcp import Client

    async def go():
        async with Client(_server()) as c:
            return {t.name: t for t in await c.list_tools()}

    tools = asyncio.run(go())
    assert NEW_TOOLS <= set(tools), NEW_TOOLS - set(tools)
    assert len(tools) == 65
    for name in ("get_page_setup", "get_headers_footers"):
        assert _field(tools[name].annotations, "read_only_hint", "readOnlyHint") is True
    schema = _field(tools["set_page_setup"], "input_schema", "inputSchema")["properties"]
    assert {"paper_size", "orientation", "margin_top", "unit", "page_number_format"} <= set(schema)
    assert "{PAGE}" in tools["set_footer"].description


def test_tools_end_to_end_over_mcp(tmp_path):
    path, out = _call_all(tmp_path)
    assert "updated" in out["setup"]
    assert "Header (default) set" in out["header"]
    assert out["footer"].startswith("Page numbers added")
    assert "New section index: 1" in out["break"]
    assert "Hyperlink" in out["link"] and "Comment 0" in out["comment"]
    assert "heading(s) pre-filled" in out["toc"]
    secs = out["get_setup"]["sections"]
    assert [s["orientation"] for s in secs] == ["portrait", "landscape"]
    assert all(s["paper_size"] == "A4" for s in secs)
    hf = out["get_hf"]["sections"]
    assert hf[0]["footer_default"]["text"] == "第 {PAGE} 页 共 {NUMPAGES} 页"
    assert hf[1]["footer_default"]["linked_to_previous"] is True
    doc = Document(path)
    assert doc.paragraphs[0].text == "目录"


def test_stdio_stdout_is_pure_jsonrpc():
    """Nothing but JSON-RPC may be written to stdout in stdio mode."""
    env = dict(os.environ, MCP_TRANSPORT="stdio", PYTHONPATH=str(ROOT), PYTHONIOENCODING="utf-8")
    msgs = [
        {"jsonrpc": "2.0", "id": 1, "method": "initialize",
         "params": {"protocolVersion": "2025-06-18", "capabilities": {},
                    "clientInfo": {"name": "pytest", "version": "0"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
    ]
    proc = subprocess.Popen([sys.executable, str(ROOT / "word_mcp_server.py")], cwd=str(ROOT), env=env,
                            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    try:
        lines = []
        proc.stdin.write((json.dumps(msgs[0]) + "\n").encode())
        proc.stdin.flush()
        lines.append(proc.stdout.readline())
        for m in msgs[1:]:
            proc.stdin.write((json.dumps(m) + "\n").encode())
        proc.stdin.flush()
        lines.append(proc.stdout.readline())
    finally:
        proc.stdin.close()
        try:
            proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()
        proc.stdout.close()
        proc.stderr.close()
    parsed = [json.loads(l) for l in lines]  # raises if any non-JSON line leaked to stdout
    assert parsed[0]["id"] == 1 and "serverInfo" in parsed[0]["result"]
    assert parsed[1]["id"] == 2
    assert NEW_TOOLS <= {t["name"] for t in parsed[1]["result"]["tools"]}


def test_new_tools_describe_every_parameter():
    """fastmcp only picks up "name: text" docstring lines one parameter at a time."""
    from fastmcp import Client

    async def go():
        async with Client(_server()) as c:
            return {t.name: t for t in await c.list_tools()}

    tools = asyncio.run(go())
    missing = {}
    for name in NEW_TOOLS:
        props = _field(tools[name], "input_schema", "inputSchema")["properties"]
        undocumented = [p for p, spec in props.items() if not spec.get("description")]
        if undocumented:
            missing[name] = undocumented
    assert not missing, missing
