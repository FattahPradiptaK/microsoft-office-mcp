"""
Microsoft Teams MCP Server — Zero-Admin-Consent Hybrid (Webhooks + Deep-Links + Local Cache).
Part of microsoft-office-mcp by Fattah Pradipta Kumara (MIT License).
"""
import argparse
import glob
import json
import os
import subprocess
import urllib.parse
from pathlib import Path
from typing import Any, Dict, Optional

import httpx
from mcp.server.fastmcp import FastMCP

app = FastMCP("teams-live")


def _find_teams_cache_dirs() -> list[str]:
    local_app = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        os.path.join(local_app, "Packages", "MSTeams_8wekyb3d8bbwe", "LocalCache", "Microsoft", "MSTeams", "EBWebView"),
        os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Teams"),
    ]
    return [p for p in candidates if p and os.path.exists(p)]


@app.tool()
def teams_check_environment() -> str:
    """Check Microsoft Teams desktop installation, local cache paths, and TEAMS_WEBHOOK_URL status."""
    caches = _find_teams_cache_dirs()
    webhook_set = bool(os.environ.get("TEAMS_WEBHOOK_URL", "").strip())
    return json.dumps({
        "teams_cache_found": len(caches) > 0,
        "cache_paths": caches,
        "default_webhook_configured": webhook_set,
    }, ensure_ascii=False)


@app.tool()
def teams_get_meeting_status() -> str:
    """[Windows only] Check if the user is currently in an active Microsoft Teams meeting by inspecting live desktop windows."""
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]

        def _process_image(hwnd) -> str:
            pid = wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            h = kernel32.OpenProcess(0x1000, False, pid.value)  # PROCESS_QUERY_LIMITED_INFORMATION
            if not h:
                return ""
            try:
                buf = ctypes.create_unicode_buffer(1024)
                size = wintypes.DWORD(1024)
                if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
                    return os.path.basename(buf.value).lower()
                return ""
            finally:
                kernel32.CloseHandle(h)

        # Main-app views of Teams (EN + ID). Any other Teams window title = meeting/call window.
        normal_views = {
            "activity", "chat", "teams", "calendar", "calls", "files", "onedrive", "copilot", "apps",
            "store", "settings", "notifications", "jabber", "sari", "viva engage", "viva insights", "people",
            "aktivitas", "obrolan", "tim", "kalender", "panggilan", "file", "berkas", "aplikasi", "pengaturan",
            "microsoft teams", "search", "pencarian", "loop", "whiteboard",
        }
        teams_images = {"ms-teams.exe", "teams.exe", "msteams.exe"}
        windows: list[Dict[str, Any]] = []

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _enum_cb(hwnd, lparam):
            if user32.IsWindowVisible(hwnd):
                length = user32.GetWindowTextLengthW(hwnd)
                if length > 0:
                    buf = ctypes.create_unicode_buffer(length + 1)
                    user32.GetWindowTextW(hwnd, buf, length + 1)
                    title = buf.value.strip()
                    if title and _process_image(hwnd) in teams_images:
                        page = title.split(" | ")[0].strip()
                        windows.append({
                            "title": title,
                            "page": page,
                            "is_meeting_window": page.lower() not in normal_views,
                        })
            return True

        user32.EnumWindows(_enum_cb, 0)
        meeting_windows = [w for w in windows if w["is_meeting_window"]]
        return json.dumps({
            "in_meeting_detected": len(meeting_windows) > 0,
            "meeting_title": meeting_windows[0]["page"] if meeting_windows else None,
            "meeting_windows": [w["title"] for w in meeting_windows],
            "all_teams_windows": windows,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def teams_post_webhook(
    title: str,
    message: str,
    webhook_url: Optional[str] = None,
    facts: Optional[Dict[str, str]] = None,
) -> str:
    """Post a formatted Adaptive Card message to a Microsoft Teams channel via Workflow/Incoming Webhook."""
    url = (webhook_url or os.environ.get("TEAMS_WEBHOOK_URL", "")).strip()
    if not url:
        return json.dumps({"error": "No webhook_url provided and TEAMS_WEBHOOK_URL env var is not set."})

    body_blocks: list[Dict[str, Any]] = [
        {"type": "TextBlock", "size": "Medium", "weight": "Bolder", "text": title, "wrap": True},
        {"type": "TextBlock", "text": message, "wrap": True},
    ]
    if facts:
        body_blocks.append({
            "type": "FactSet",
            "facts": [{"title": str(k), "value": str(v)} for k, v in facts.items()],
        })

    payload = {
        "type": "message",
        "attachments": [{
            "contentType": "application/vnd.microsoft.card.adaptive",
            "content": {
                "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                "type": "AdaptiveCard",
                "version": "1.4",
                "body": body_blocks,
            },
        }],
    }

    try:
        resp = httpx.post(url, json=payload, timeout=20.0)
        return json.dumps({
            "status_code": resp.status_code,
            "ok": 200 <= resp.status_code < 300,
            "response": resp.text[:300],
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def teams_open_chat(users: str, message: str = "") -> str:
    """Open a live 1-on-1 or group chat in Microsoft Teams Desktop (users: comma-separated emails)."""
    try:
        params = {"users": users.strip()}
        if message:
            params["message"] = message
        uri = "msteams:/l/chat/0/0?" + urllib.parse.urlencode(params)
        os.startfile(uri)  # type: ignore[attr-defined]
        return json.dumps({"opened": True, "uri": uri}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def teams_open_meeting(
    subject: str,
    start_time: str = "",
    end_time: str = "",
    attendees: str = "",
    content: str = "",
) -> str:
    """Open a pre-filled meeting invite in Microsoft Teams Desktop (times in ISO format e.g. 2026-12-09T09:00:00)."""
    try:
        params: Dict[str, str] = {"subject": subject}
        if start_time:
            params["startTime"] = start_time
        if end_time:
            params["endTime"] = end_time
        if attendees:
            params["attendees"] = attendees
        if content:
            params["content"] = content
        uri = "msteams:/l/meeting/new?" + urllib.parse.urlencode(params)
        os.startfile(uri)  # type: ignore[attr-defined]
        return json.dumps({"opened": True, "uri": uri}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def teams_read_local_cache(query: str = "", limit: int = 15) -> str:
    """Search readable chat/message snippets in local Microsoft Teams v2 IndexedDB LevelDB cache (read-only, no OAuth)."""
    caches = _find_teams_cache_dirs()
    if not caches:
        return json.dumps({"error": "No local Microsoft Teams cache directory found."})

    # Prefer WV2Profile_tfw (Teams for Work) IndexedDB LevelDB folders, sorted newest first
    idb_files: list[str] = []
    for base in caches:
        for pat in ("WV2Profile_tfw\\IndexedDB\\*teams*indexeddb.leveldb\\*", "Default\\IndexedDB\\*teams*indexeddb.leveldb\\*"):
            for fp in glob.glob(os.path.join(base, pat)):
                if fp.endswith((".ldb", ".log")) and os.path.isfile(fp):
                    idb_files.append(fp)

    idb_files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    if not idb_files:
        return json.dumps({"error": "No Teams IndexedDB LevelDB files found under EBWebView."})

    import re
    hits = []
    seen = set()
    q = query.strip().lower()
    noise_prefixes = ("IPH_", "OnDoneLoading", "http://", "https://", "chrome-", "edge-")

    for fp in idb_files[:12]:
        try:
            raw_bytes = Path(fp).read_bytes()
            # Extract printable ASCII/UTF-8 runs of length >= 24
            for m in re.finditer(rb"[\x20-\x7E\xC2-\xF4][\x20-\x7E\x80-\xBF]{23,400}", raw_bytes):
                txt = m.group(0).decode("utf-8", errors="ignore").strip()
                if any(txt.startswith(np) for np in noise_prefixes):
                    continue
                if " " not in txt:
                    continue
                if q and q not in txt.lower():
                    continue
                if txt in seen:
                    continue
                seen.add(txt)
                hits.append({"source": os.path.basename(fp), "snippet": txt[:240]})
                if len(hits) >= limit:
                    return json.dumps({"count": len(hits), "hits": hits}, ensure_ascii=False)
        except Exception:
            continue

    return json.dumps({"count": len(hits), "hits": hits}, ensure_ascii=False)


def main():
    parser = argparse.ArgumentParser(description="Microsoft Teams MCP Server")
    parser.add_argument("-t", "--transport", default="stdio", choices=["stdio", "http"])
    parser.add_argument("-p", "--port", type=int, default=8769)
    args = parser.parse_args()
    if args.transport == "http":
        app.settings.port = args.port
        app.run(transport="streamable-http")
    else:
        app.run(transport="stdio")


if __name__ == "__main__":
    main()
