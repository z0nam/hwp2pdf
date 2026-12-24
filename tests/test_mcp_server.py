"""``hwp2pdf mcp``: stdio MCP server over the CLI (Claude Desktop / Cowork)."""

import json
import os
import subprocess
import sys
from pathlib import Path

from hwp2pdf import mcp_server

ROOT = Path(__file__).resolve().parent.parent


def _session(*messages):
    """Start ``python -m hwp2pdf.cli mcp`` and feed it newline-delimited JSON-RPC."""
    env = dict(os.environ, PYTHONPATH=str(ROOT / "src"))
    payload = "".join(json.dumps(m, ensure_ascii=False) + "\n" for m in messages).encode("utf-8")
    proc = subprocess.run(
        [sys.executable, "-m", "hwp2pdf.cli", "mcp"],
        input=payload, capture_output=True, env=env, timeout=60, check=False,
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

    def fake_run(cmd, on_line, **kwargs):
        seen["cmd"], seen["kwargs"] = cmd, kwargs
        (tmp_path / "a.pdf").write_bytes(b"new")
        on_line("변환 완료")
        return 0, ["변환 완료"]

    progress = []
    result = mcp_server.tool_convert({"path": str(src), "formats": ["pdf", "docx"]},
                                     runner=fake_run, progress=progress.append)
    assert progress == ["변환 완료"]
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

    def fake_run(cmd, on_line, **kwargs):
        return 1, ["ERROR: HWP is already running."]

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


def test_progress_is_streamed_and_ping_answers_during_a_call(tmp_path, monkeypatch):
    """A long tools/call runs on its own thread: progress notifications go out while it
    runs (when the client sends a progressToken) and ping is not blocked behind it."""
    import io
    import threading

    gate = threading.Event()

    def slow_convert(args, progress=None):
        progress("1/2 a.hwp")
        assert gate.wait(10)
        progress("2/2 b.hwp")
        return {"status": "ok"}

    monkeypatch.setitem(mcp_server.HANDLERS, "hwp2pdf_convert", slow_convert)
    written = []

    class Out:
        def write(self, data):
            written.append(json.loads(data))
            if written[-1].get("id") == 2:   # ping answered while the call is still waiting
                gate.set()

        def flush(self):
            pass

    lines = [
        {"jsonrpc": "2.0", "id": 1, "method": "tools/call",
         "params": {"name": "hwp2pdf_convert", "arguments": {}, "_meta": {"progressToken": "t"}}},
        {"jsonrpc": "2.0", "id": 2, "method": "ping"},
    ]
    stdin = io.BytesIO("".join(json.dumps(m) + "\n" for m in lines).encode())
    monkeypatch.setattr(sys, "stdout", sys.stdout)   # serve() reroutes sys.stdout; restore after
    mcp_server.serve(stdin=stdin, stdout=Out())

    kinds = [m.get("id", m.get("method")) for m in written]
    assert kinds.index(2) < kinds.index(1)            # ping first, call answer last
    notes = [m["params"] for m in written if m.get("method") == "notifications/progress"]
    assert [n["message"] for n in notes] == ["1/2 a.hwp", "2/2 b.hwp"]
    assert all(n["progressToken"] == "t" for n in notes)


def test_conversions_run_one_at_a_time(tmp_path):
    import threading
    import time

    src = tmp_path / "a.hwp"
    src.write_bytes(b"x")
    active, peak = [0], [0]
    guard = threading.Lock()

    def fake_run(cmd, on_line, **kwargs):
        with guard:
            active[0] += 1
            peak[0] = max(peak[0], active[0])
        time.sleep(0.05)
        with guard:
            active[0] -= 1
        return 0, []

    threads = [threading.Thread(target=mcp_server.tool_convert,
                                args=({"path": str(src)},), kwargs={"runner": fake_run})
               for _ in range(3)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert peak[0] == 1
