"""``hwp2pdf mcp``: stdio MCP server over the CLI (Claude Desktop / Cowork)."""

import json
import os
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace

from hwp2pdf import mcp_server

ROOT = Path(__file__).resolve().parent.parent


def _session(*messages):
    """Start ``python -m hwp2pdf.cli mcp`` and feed it newline-delimited JSON-RPC."""
    env = dict(os.environ, PYTHONPATH=str(ROOT / "src"))
    payload = "".join(json.dumps(m, ensure_ascii=False) + "\n" for m in messages).encode("utf-8")
    proc = subprocess.run(
        [sys.executable, "-m", "hwp2pdf.cli", "mcp"],
        input=payload, capture_output=True, env=env, timeout=60,
    )
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")
    lines = proc.stdout.decode("ascii").splitlines()   # stdout stays pure ASCII JSON
    return [json.loads(line) for line in lines]


def test_initialize_list_and_call_over_stdio(tmp_path):
    folder = tmp_path / "한글 폴더"
    folder.mkdir()
    (folder / "보고서.hwp").write_bytes(b"x")
    (folder / "보고서.pdf").write_bytes(b"old")
    (folder / "메모.txt").write_bytes(b"x")

    replies = _session(
        {"jsonrpc": "2.0", "id": 1, "method": "initialize",
         "params": {"protocolVersion": "2025-03-26", "capabilities": {},
                    "clientInfo": {"name": "t", "version": "0"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call",
         "params": {"name": "hwp2pdf_list_files", "arguments": {"path": str(folder)}}},
        {"jsonrpc": "2.0", "id": 4, "method": "tools/call",
         "params": {"name": "hwp2pdf_check", "arguments": {}}},
        {"jsonrpc": "2.0", "id": 5, "method": "nope"},
    )
    by_id = {r["id"]: r for r in replies}
    assert set(by_id) == {1, 2, 3, 4, 5}          # the notification got no reply

    init = by_id[1]["result"]
    assert init["protocolVersion"] == "2025-03-26"
    assert init["serverInfo"]["name"] == "hwp2pdf"

    names = {t["name"] for t in by_id[2]["result"]["tools"]}
    assert names == {"hwp2pdf_convert", "hwp2pdf_list_files", "hwp2pdf_check"}

    listed = json.loads(by_id[3]["result"]["content"][0]["text"])
    assert listed["count"] == 1
    assert listed["files"][0]["path"].endswith("보고서.hwp")
    assert listed["files"][0]["outputs"] == [
        {"format": "pdf", "path": str(folder / "보고서.pdf"), "exists": True}]

    check = json.loads(by_id[4]["result"]["content"][0]["text"])
    assert "version" in check and "hancom_installed" in check

    assert by_id[5]["error"]["code"] == -32601


def test_unknown_protocol_falls_back_to_default():
    reply = mcp_server.handle({"jsonrpc": "2.0", "id": 1, "method": "initialize",
                               "params": {"protocolVersion": "1999-01-01"}})
    assert reply["result"]["protocolVersion"] == mcp_server.DEFAULT_PROTOCOL


def test_missing_path_is_a_tool_error_with_a_pc_path_hint(tmp_path):
    out = mcp_server.call_tool("hwp2pdf_list_files", {"path": "/sessions/vm/file.hwp"})
    assert out["isError"] is True
    assert "this PC" in out["content"][0]["text"]


def test_convert_is_local_keeps_existing_outputs_and_never_kills_hangul(tmp_path):
    src = tmp_path / "a.hwp"
    src.write_bytes(b"x")
    old = tmp_path / "a.docx"
    old.write_bytes(b"old")
    seen = {}

    def fake_run(cmd, **kwargs):
        seen["cmd"], seen["kwargs"] = cmd, kwargs
        (tmp_path / "a.pdf").write_bytes(b"new")
        return SimpleNamespace(returncode=0, stdout="변환 완료\n".encode("utf-8"))

    result = mcp_server.tool_convert({"path": str(src), "formats": ["pdf", "docx"]}, runner=fake_run)
    cmd = seen["cmd"]
    assert "--local" in cmd and "--no-overwrite" in cmd
    assert "--kill-hwp" not in cmd and "--allow-running-hwp" not in cmd and "--server" not in cmd
    assert "--pdf" in cmd and "--docx" in cmd
    assert seen["kwargs"]["stdin"] is subprocess.DEVNULL
    assert "HWP2PDF_SERVER_URL" not in seen["kwargs"]["env"]
    assert result["status"] == "ok"
    assert result["outputs"] == [{"format": "pdf", "path": str(tmp_path / "a.pdf")}]
    assert result["kept_existing"] == [{"format": "docx", "path": str(old)}]
    assert result["output_tail"] == ["변환 완료"]


def test_convert_failure_is_reported_as_error(tmp_path):
    src = tmp_path / "a.hwp"
    src.write_bytes(b"x")

    def fake_run(cmd, **kwargs):
        return SimpleNamespace(returncode=1, stdout=b"ERROR: HWP is already running.\n")

    mcp_server.HANDLERS["hwp2pdf_convert"] = lambda a: mcp_server.tool_convert(a, runner=fake_run)
    try:
        out = mcp_server.call_tool("hwp2pdf_convert", {"path": str(src)})
    finally:
        mcp_server.HANDLERS["hwp2pdf_convert"] = mcp_server.tool_convert
    assert out["isError"] is True
    assert "already running" in out["content"][0]["text"]


def test_plugin_registers_the_cli_subcommand():
    config = json.loads((ROOT / ".mcp.json").read_text(encoding="utf-8"))
    assert config["mcpServers"]["hwp2pdf"] == {"command": "hwp2pdf-cli", "args": ["mcp"]}


def test_specs_bundle_the_lazily_imported_server():
    for spec in ("hwp2pdf.spec", "hwp2pdf-macos.spec", "hwp2pdf-linux.spec"):
        assert '"hwp2pdf.mcp_server"' in (ROOT / spec).read_text(encoding="utf-8"), spec
