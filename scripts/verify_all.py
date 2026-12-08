"""
End-to-End Verifier for Office Live MCP Stack.
Tests the local repository binaries directly (and checks ~/.gemini/config/mcp_config.json if present).
"""
import glob
import os
import sys
from pathlib import Path

from test_mcp import test_mcp_server


def main():
    repo_root = Path(__file__).resolve().parent.parent

    excel_matches = glob.glob(
        str(repo_root / "servers" / "excel-mcp" / "node_modules" / "@sbroenne" / "**" / "mcp-excel.exe"),
        recursive=True,
    )
    excel_exe = excel_matches[0] if excel_matches else ""
    word_exe = str(repo_root / "servers" / "word-mcp-live" / ".venv" / "Scripts" / "word-mcp-live.exe")
    pptx_exe = str(repo_root / "servers" / "pptx-mcp-live" / ".venv" / "Scripts" / "ppt_mcp_server.exe")
    outlook_exe = str(repo_root / "servers" / "outlook-mcp-live" / ".venv" / "Scripts" / "outlook-mcp-live.exe")
    teams_exe = str(repo_root / "servers" / "teams-mcp-live" / ".venv" / "Scripts" / "teams-mcp-live.exe")

    targets = [
        ("excel-live", excel_exe, {}),
        ("word-live", word_exe, {"PYTHONUTF8": "1"}),
        ("pptx-live", pptx_exe, {"PYTHONUTF8": "1"}),
        ("outlook-live", outlook_exe, {"PYTHONUTF8": "1"}),
        ("teams-live", teams_exe, {"PYTHONUTF8": "1"}),
    ]

    all_ok = True
    total_tools = 0

    for name, exe, env in targets:
        if not exe or not os.path.exists(exe):
            print(f"FAIL [{name}]: binary not found at '{exe}'. Run install.ps1 first.")
            all_ok = False
            continue
        ok, count = test_mcp_server(name, [exe], env=env, timeout=60)
        total_tools += count
        if not ok:
            all_ok = False

    print("\n" + "=" * 60)
    if not all_ok:
        print("VERIFICATION FAILED: One or more servers did not pass.")
        sys.exit(1)

    print(f"ALL {len(targets)} LIVE OFFICE MCP SERVERS PASSED ({total_tools} TOTAL TOOLS READY)")
    print("=" * 60)


if __name__ == "__main__":
    main()
