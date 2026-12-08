"""
JSON-RPC 2.0 MCP Handshake Verifier (initialize -> notifications/initialized -> tools/list).
"""
import json
import os
import subprocess
import sys
import threading


def test_mcp_server(label: str, cmd: list[str], env: dict | None = None, timeout: int = 90) -> tuple[bool, int]:
    full_env = os.environ.copy()
    if env:
        full_env.update(env)

    print(f"=== Testing {label}: {' '.join(cmd)} ===", flush=True)
    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=full_env,
    )

    stderr_lines: list[str] = []

    def read_stderr():
        assert proc.stderr is not None
        for line in proc.stderr:
            stderr_lines.append(line.rstrip())

    t_err = threading.Thread(target=read_stderr, daemon=True)
    t_err.start()

    req_init = json.dumps({
        "jsonrpc": "2.0",
        "id": 1,
        "method": "initialize",
        "params": {
            "protocolVersion": "2024-11-05",
            "capabilities": {},
            "clientInfo": {"name": "office-live-mcp-verifier", "version": "1.0.0"},
        },
    })
    notif_init = json.dumps({
        "jsonrpc": "2.0",
        "method": "notifications/initialized",
    })
    req_tools = json.dumps({
        "jsonrpc": "2.0",
        "id": 2,
        "method": "tools/list",
        "params": {},
    })

    result_info: dict = {"init": None, "tools_count": None, "sample_tools": []}

    def interact():
        try:
            assert proc.stdin is not None and proc.stdout is not None
            proc.stdin.write(req_init + "\n")
            proc.stdin.flush()
            while True:
                line = proc.stdout.readline()
                if not line:
                    break
                line_s = line.strip()
                if not line_s.startswith("{"):
                    continue
                msg = json.loads(line_s)
                if msg.get("id") == 1:
                    result_info["init"] = msg.get("result", {}).get("serverInfo")
                    proc.stdin.write(notif_init + "\n")
                    proc.stdin.write(req_tools + "\n")
                    proc.stdin.flush()
                elif msg.get("id") == 2:
                    tools = msg.get("result", {}).get("tools", [])
                    result_info["tools_count"] = len(tools)
                    result_info["sample_tools"] = [t.get("name") for t in tools[:10]]
                    break
        except Exception as exc:
            print(f"[{label}] Interaction error: {exc}", flush=True)

    t_io = threading.Thread(target=interact, daemon=True)
    t_io.start()
    t_io.join(timeout=timeout)

    try:
        proc.terminate()
        proc.wait(timeout=5)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass

    count = result_info["tools_count"] or 0
    print(f"[{label}] ServerInfo  : {result_info['init']}", flush=True)
    print(f"[{label}] Tools Count : {result_info['tools_count']}", flush=True)
    print(f"[{label}] Sample Tools: {result_info['sample_tools']}", flush=True)
    if result_info["tools_count"] is None and stderr_lines:
        print(f"[{label}] STDERR:\n" + "\n".join(stderr_lines[-20:]), flush=True)
    return (result_info["tools_count"] is not None and count > 0), count


if __name__ == "__main__":
    ok, _ = test_mcp_server(sys.argv[1], sys.argv[2:])
    sys.exit(0 if ok else 1)
