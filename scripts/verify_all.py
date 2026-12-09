"""
End-to-End Verifier for Office Live MCP Stack.
Tests all five local repository binaries via JSON-RPC stdio handshake across
standard ("full") and MCP_LIVE_ONLY=1 ("live") profiles.
"""
import argparse
import glob
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_mcp import test_mcp_server


def _build_targets(repo_root: Path, profile: str) -> list[tuple[str, str, dict[str, str]]]:
    excel_matches = glob.glob(
        str(repo_root / "servers" / "excel-mcp" / "node_modules" / "@sbroenne" / "**" / "mcp-excel.exe"),
        recursive=True,
    )
    excel_exe = excel_matches[0] if excel_matches else ""
    word_exe = str(repo_root / "servers" / "word-mcp-live" / ".venv" / "Scripts" / "word-mcp-live.exe")
    pptx_exe = str(repo_root / "servers" / "pptx-mcp-live" / ".venv" / "Scripts" / "ppt_mcp_server.exe")
    outlook_exe = str(repo_root / "servers" / "outlook-mcp-live" / ".venv" / "Scripts" / "outlook-mcp-live.exe")
    teams_exe = str(repo_root / "servers" / "teams-mcp-live" / ".venv" / "Scripts" / "teams-mcp-live.exe")

    live_flag = "1" if profile == "live" else "0"
    return [
        ("excel-live", excel_exe, {}),
        ("word-live", word_exe, {"PYTHONUTF8": "1", "MCP_LIVE_ONLY": live_flag}),
        ("pptx-live", pptx_exe, {"PYTHONUTF8": "1", "MCP_LIVE_ONLY": live_flag}),
        ("outlook-live", outlook_exe, {"PYTHONUTF8": "1"}),
        ("teams-live", teams_exe, {"PYTHONUTF8": "1"}),
    ]


def _verify_profile(repo_root: Path, profile: str) -> tuple[bool, dict[str, int]]:
    print(f"\n--- Verifying profile: {profile} ---", flush=True)
    targets = _build_targets(repo_root, profile)
    all_ok = True
    counts: dict[str, int] = {}

    for name, exe, env in targets:
        if not exe or not os.path.exists(exe):
            print(f"FAIL [{name} ({profile})]: binary not found at '{exe}'. Run install.ps1 first.", flush=True)
            all_ok = False
            counts[name] = 0
            continue
        ok, count = test_mcp_server(f"{name}:{profile}", [exe], env=env, timeout=60)
        counts[name] = count
        if not ok:
            all_ok = False

    return all_ok, counts


def main():
    parser = argparse.ArgumentParser(description="Verify Office Live MCP servers.")
    parser.add_argument(
        "--profile",
        choices=["both", "full", "live"],
        default="both",
        help="Profile mode to verify (default: both).",
    )
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parent.parent
    profiles = ["full", "live"] if args.profile == "both" else [args.profile]

    overall_ok = True
    results: dict[str, dict[str, int]] = {}
    profile_ok: dict[str, bool] = {}

    for prof in profiles:
        ok, counts = _verify_profile(repo_root, prof)
        results[prof] = counts
        profile_ok[prof] = ok
        if not ok:
            overall_ok = False

    if "full" in results and "live" in results:
        for srv in ("word-live", "pptx-live"):
            if results["live"].get(srv, 0) >= results["full"].get(srv, 0):
                print(
                    f"FAIL [{srv}]: expected fewer tools in 'live' ({results['live'].get(srv, 0)}) "
                    f"than 'full' ({results['full'].get(srv, 0)}).",
                    flush=True,
                )
                profile_ok["live"] = False
                overall_ok = False

    print("\n" + "=" * 60)
    for prof in profiles:
        counts = results[prof]
        total = sum(counts.values())
        status = "PASSED" if profile_ok[prof] else "FAILED"
        print(f"PROFILE '{prof}': {status} ({len(counts)} servers, {total} TOTAL TOOLS)")
        for name, count in counts.items():
            print(f"  - {name:<13}: {count} tools")

    if not overall_ok:
        print("VERIFICATION FAILED: One or more servers/profiles did not pass.")
        print("=" * 60)
        sys.exit(1)

    if len(profiles) == 1:
        prof = profiles[0]
        total = sum(results[prof].values())
        print(f"ALL {len(results[prof])} LIVE OFFICE MCP SERVERS PASSED ({total} TOTAL TOOLS READY, profile={prof})")
    else:
        full_total = sum(results["full"].values())
        live_total = sum(results["live"].values())
        print(
            f"ALL {len(results['full'])} LIVE OFFICE MCP SERVERS PASSED "
            f"(full={full_total} tools, live={live_total} tools)"
        )
    print("=" * 60)


if __name__ == "__main__":
    main()
