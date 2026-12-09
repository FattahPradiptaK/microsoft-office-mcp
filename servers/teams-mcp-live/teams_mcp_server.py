"""
Microsoft Teams MCP Server — Zero-Admin-Consent Hybrid (Webhooks + Deep-Links + Local Cache).
Part of microsoft-office-mcp by Fattah Pradipta Kumara (MIT License).
"""
import argparse
import asyncio
import glob
import html
import json
import os
import re
import struct
import urllib.parse
from datetime import datetime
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
async def teams_post_webhook(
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
        async with httpx.AsyncClient(timeout=20.0) as client:
            resp = await client.post(url, json=payload)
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


_SSTABLE_MAGIC = bytes.fromhex("57fb808b247547db")

_UTF8_RUN_RE = re.compile(
    rb"(?:[\x20-\x7E]+|[\xC2-\xDF][\x80-\xBF]|[\xE0-\xEF][\x80-\xBF]{2}|[\xF0-\xF4][\x80-\xBF]{3})+"
)
_UTF16LE_RUN_RE = re.compile(
    rb"(?:(?:[\x20-\x7E\xA0-\xFF\t\r\n]\x00)+|[\x00-\x6F]\x20|[\x00-\xFF][\xD8-\xDB][\x00-\xFF][\xDC-\xDF])+"
)
_EPOCH_MS_STR_RE = re.compile(r"(?<![0-9])(17\d{11})(?![0-9])")
_EPOCH_MS_BYTES_RE = re.compile(rb"(?<![0-9])(17\d{11})(?![0-9])")
_EPOCH_MS_U16_RE = re.compile(rb"(?:1\x007\x00(?:\d\x00){11})")
_ISO_UTC_BYTES_RE = re.compile(rb"(202\d-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?Z)")
_HTML_TAG_RE = re.compile(r"<(?:/?[a-zA-Z!][a-zA-Z0-9:-]*\b[^>]{0,220})>")

_NOISE_PREFIXES = (
    "IPH_", "OnDoneLoading", "http://", "https://", "chrome-", "edge-",
    "about:", "blob:", "data:", "javascript:", "callerInfo", "ResolverPutConversation",
    "ServiceWorker", "ECSCanary", "onMessageComposeHandler", "onAppointmentComposeHandler",
    "validDomains", "statics.teams.cdn.office.net", "Teams:esp-state-manager",
    "ecs:", "worker/", "8:orgid:", "19:", "0-", "SPO@", "AAMk",
    "Storage Keys calculated", "ECS configuration", "Cache successfully loaded",
    "No need to queue configuration fetch", "Missing country code",
)
_NOISE_SUBSTRINGS = (
    "http://", "https://", "statics.teams.cdn.office.net", "react-web-client",
    "esp-state-manager", "updateResolveables", "consumptionHorizon",
    "fromAgentIdentityBlueprintId", "missingContentLengthCount",
    "isPlainTextConvertedToHtml", "prioritizeimdisplayname",
    "hosted.loop.cloud", "%2F", "%3D", "sw_info", "ECSCanary",
    "swecs:prod", "ECS configuration", "Storage Keys calculated",
    "Cache successfully loaded", "No need to queue configuration fetch",
    "Missing country code", "correlationId=", "status=Success_",
    "isThreadListSynced",
)
_V8_NOISE_KEY_RE = re.compile(r"^[^a-zA-Z0-9]*_[a-z][A-Za-z0-9]{10,}[TF_]?\"?$")
_V8_PREFIX_STRIP_RE = re.compile(
    r'^(?:content|preview|subject|topic|text|longTitle|shortTitle|threadTopic|title|displayName)"[\x20-\x7e]'
)
_BOILERPLATE_MARKERS = (
    "<!doctype", "<html", "<head>", "<meta http-equiv", "font-family:aptos",
    "<topicupdate>", "<addmember>", "<deletemember>", "<historydisclosedupdate>",
    "<callstatus>", "<endedcall>", "<mediacontent>",
)
_SYSTEM_TOPIC_NOISE = {"posttype", "description", "unknown", "false", "true", "null"}
_SYNTHETIC_EMAIL_DOMAINS = (
    ".spaces", ".skype", ".thread.v2", ".thread.tacv2", ".skype.net",
    "schema.skype.com", "resource.calendar.groups.microsoft.com",
)


def _find_leveldb_files() -> tuple[list[str], Optional[str]]:
    """Locate Teams IndexedDB LevelDB .ldb/.log files sorted newest mtime first."""
    caches = _find_teams_cache_dirs()
    if not caches:
        return [], "No local Microsoft Teams cache directory found."

    idb_files: list[str] = []
    seen_paths: set[str] = set()
    for base in caches:
        for pat in (
            "WV2Profile_tfw\\IndexedDB\\*teams*indexeddb.leveldb\\*",
            "Default\\IndexedDB\\*teams*indexeddb.leveldb\\*",
        ):
            for fp in glob.glob(os.path.join(base, pat)):
                if fp not in seen_paths and fp.endswith((".ldb", ".log")) and os.path.isfile(fp):
                    seen_paths.add(fp)
                    idb_files.append(fp)

    idb_files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    if not idb_files:
        return [], "No Teams IndexedDB LevelDB files found under EBWebView."
    return idb_files, None


def _read_varint(buf: bytes, pos: int) -> tuple[int, int]:
    res = 0
    shift = 0
    while pos < len(buf):
        b = buf[pos]
        pos += 1
        res |= (b & 0x7F) << shift
        if not (b & 0x80):
            return res, pos
        shift += 7
    raise ValueError("truncated varint")


def _snappy_decompress(src: bytes) -> bytes:
    """Minimal pure-Python Snappy block decompressor for LevelDB SSTable blocks."""
    out = bytearray()
    _, pos = _read_varint(src, 0)
    n = len(src)
    while pos < n:
        tag = src[pos]
        pos += 1
        kind = tag & 0x03
        if kind == 0:
            length = (tag >> 2) + 1
            if length > 60:
                extra = length - 60
                if pos + extra > n:
                    raise ValueError("truncated snappy literal length")
                length = int.from_bytes(src[pos:pos + extra], "little") + 1
                pos += extra
            if pos + length > n:
                raise ValueError("truncated snappy literal")
            out.extend(src[pos:pos + length])
            pos += length
        else:
            if kind == 1:
                if pos >= n:
                    raise ValueError("truncated snappy copy-1")
                length = ((tag >> 2) & 0x07) + 4
                offset = ((tag & 0xE0) << 3) | src[pos]
                pos += 1
            elif kind == 2:
                if pos + 2 > n:
                    raise ValueError("truncated snappy copy-2")
                length = (tag >> 2) + 1
                offset = int.from_bytes(src[pos:pos + 2], "little")
                pos += 2
            else:
                if pos + 4 > n:
                    raise ValueError("truncated snappy copy-4")
                length = (tag >> 2) + 1
                offset = int.from_bytes(src[pos:pos + 4], "little")
                pos += 4
            if offset <= 0 or offset > len(out):
                raise ValueError("invalid snappy offset")
            if offset >= length:
                start = len(out) - offset
                out.extend(out[start:start + length])
            else:
                for _ in range(length):
                    out.append(out[-offset])
    return bytes(out)


def _decode_sstable_blob(raw: bytes) -> bytes:
    """Decompress Snappy-encoded LevelDB SSTable data blocks; fall back to raw bytes on error."""
    if len(raw) < 48 or raw[-8:] != _SSTABLE_MAGIC:
        return raw
    try:
        footer = raw[-48:]
        pos = 0
        _, pos = _read_varint(footer, pos)
        _, pos = _read_varint(footer, pos)
        idx_off, pos = _read_varint(footer, pos)
        idx_size, _ = _read_varint(footer, pos)

        def _read_block(off: int, size: int) -> bytes:
            if off < 0 or size < 4 or off + size >= len(raw):
                raise ValueError("invalid SSTable block bounds")
            blk = raw[off:off + size]
            return _snappy_decompress(blk) if raw[off + size] == 1 else blk

        idx_blk = _read_block(idx_off, idx_size)
        num_restarts = struct.unpack_from("<I", idx_blk, len(idx_blk) - 4)[0]
        entries_end = len(idx_blk) - 4 - num_restarts * 4
        if entries_end < 0:
            return raw

        pos = 0
        chunks: list[bytes] = []
        while pos < entries_end:
            _, pos = _read_varint(idx_blk, pos)
            unshared, pos = _read_varint(idx_blk, pos)
            val_len, pos = _read_varint(idx_blk, pos)
            pos += unshared
            val = idx_blk[pos:pos + val_len]
            pos += val_len
            boff, vp = _read_varint(val, 0)
            bsize, _ = _read_varint(val, vp)
            dblk = _read_block(boff, bsize)
            d_restarts = struct.unpack_from("<I", dblk, len(dblk) - 4)[0]
            d_end = len(dblk) - 4 - d_restarts * 4
            if d_end < 0:
                chunks.append(dblk)
                continue
            dpos = 0
            prev_key = b""
            while dpos < d_end:
                sh, dpos = _read_varint(dblk, dpos)
                unsh, dpos = _read_varint(dblk, dpos)
                vlen, dpos = _read_varint(dblk, dpos)
                key = prev_key[:sh] + dblk[dpos:dpos + unsh]
                dpos += unsh
                dval = dblk[dpos:dpos + vlen]
                dpos += vlen
                prev_key = key
                chunks.append(key + b"\n" + dval)
        return b"\n".join(chunks)
    except Exception:
        return raw


def _read_leveldb_blob(fp: str) -> bytes:
    raw = Path(fp).read_bytes()
    return _decode_sstable_blob(raw) if fp.endswith(".ldb") else raw


def _epoch_ms_to_local_iso(ms_str: str) -> Optional[str]:
    try:
        ms = int(ms_str)
    except ValueError:
        return None
    if 1_700_000_000_000 <= ms <= 1_999_999_999_999:
        return datetime.fromtimestamp(ms / 1000.0).astimezone().isoformat(timespec="seconds")
    return None


def _convert_json_epoch_timestamps(text: str) -> str:
    """Replace 13-digit epoch ms timestamps (17xxxxxxxxxxx) in JSON-like fragments with local ISO strings."""
    if "17" not in text:
        return text
    if not any(ch in text for ch in ('{', '":', 'itemid=', 'itemId', 'updatedTime', 'timestamp', 'replyChainId')):
        return text

    def _repl(match: re.Match[str]) -> str:
        iso = _epoch_ms_to_local_iso(match.group(1))
        return iso if iso else match.group(1)

    return _EPOCH_MS_STR_RE.sub(_repl, text)


def _find_adjacent_timestamp(blob: bytes, start: int, end: int) -> Optional[str]:
    """Find nearest 13-digit epoch ms or UTC ISO timestamp adjacent to [start, end] in LevelDB record bytes."""
    win_start = max(0, start - 320)
    win_end = min(len(blob), end + 320)
    window = blob[win_start:win_end]
    rel_mid = ((start + end) // 2) - win_start
    candidates: list[tuple[int, str]] = []

    for m in _EPOCH_MS_BYTES_RE.finditer(window):
        iso = _epoch_ms_to_local_iso(m.group(1).decode("ascii", "ignore"))
        if iso:
            candidates.append((abs(m.start() - rel_mid), iso))
    for m in _EPOCH_MS_U16_RE.finditer(window):
        iso = _epoch_ms_to_local_iso(m.group(0).decode("utf-16-le", "ignore"))
        if iso:
            candidates.append((abs(m.start() - rel_mid), iso))
    for m in _ISO_UTC_BYTES_RE.finditer(window):
        try:
            dt = datetime.fromisoformat(m.group(1).decode("ascii").replace("Z", "+00:00"))
            candidates.append((abs(m.start() - rel_mid), dt.astimezone().isoformat(timespec="seconds")))
        except ValueError:
            pass

    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0])
    return candidates[0][1]


def _clean_snippet(raw_text: str, blob: bytes, start: int) -> Optional[str]:
    """Normalize extracted UTF-8/UTF-16LE text, strip HTML noise, convert JSON timestamps, and drop telemetry."""
    if not raw_text or "\ufffd" in raw_text:
        return None

    # Strip V8 kOneByteString header ('"' + 1-byte length) if the regex caught it right before a string.
    if (
        len(raw_text) >= 4
        and raw_text[0] == '"'
        and not raw_text.startswith(('"{', '"['))
        and start + 2 + ord(raw_text[1]) <= len(blob)
    ):
        ln = ord(raw_text[1])
        if 16 <= ln <= 126 and blob[start + 2 + ln:start + 3 + ln] in (b'"', b'{', b'I', b'N', b'T', b'F', b'_', b'o', b'a'):
            raw_text = raw_text[2:2 + ln]

    low = raw_text.lower()
    if any(marker in low for marker in _BOILERPLATE_MARKERS):
        return None
    if raw_text.startswith('message"') or _V8_NOISE_KEY_RE.match(raw_text):
        return None

    text = _V8_PREFIX_STRIP_RE.sub("", raw_text)
    if not text.startswith("{") and '{"' in text and '":' in text:
        j_start = text.index('{"')
        j_end = text.rfind("}")
        text = text[j_start : j_end + 1] if j_end > j_start else text[j_start:]
    text = _convert_json_epoch_timestamps(text)
    if "<" in text and ">" in text:
        text = _HTML_TAG_RE.sub(" ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    if not text.startswith("{"):
        text = re.sub(r"\{\d{1,2}$", "", text).strip()
        if text.endswith('"') and text.count('"') == 1:
            text = text[:-1].strip()

    is_json_frag = text.startswith("{") and '":' in text
    if len(text) < 20 or (not is_json_frag and " " not in text):
        return None
    if any(text.startswith(np) for np in _NOISE_PREFIXES):
        return None
    if any(ns in text for ns in _NOISE_SUBSTRINGS):
        return None
    if not any(c.isalpha() for c in text):
        return None

    words = text.split(" ")
    if not is_json_frag and max(len(w) for w in words) > 72:
        return None
    useful_chars = sum(1 for c in text if c.isalnum() or c in " .,!?:-+/()[]{}'\"")
    if useful_chars / len(text) < 0.72:
        return None
    return text[:260]


def _extract_blob_strings(blob: bytes, reverse_order: bool) -> list[tuple[int, str, str]]:
    """Extract (byte_offset, encoding, raw_decoded_text) runs in both UTF-8 and UTF-16LE."""
    matches: list[tuple[int, str, str]] = []
    for m in _UTF8_RUN_RE.finditer(blob):
        if m.end() - m.start() >= 20:
            txt = m.group(0)[:1200].decode("utf-8", errors="ignore").strip()
            if txt:
                matches.append((m.start(), "utf-8", txt))
    for m in _UTF16LE_RUN_RE.finditer(blob):
        if m.end() - m.start() >= 32:
            txt = m.group(0)[:2400].decode("utf-16-le", errors="ignore").strip()
            if txt:
                matches.append((m.start(), "utf-16-le", txt))
    matches.sort(key=lambda item: item[0], reverse=reverse_order)
    return matches


def _read_local_cache_sync(query: str = "", limit: int = 15) -> str:
    idb_files, err = _find_leveldb_files()
    if err:
        return json.dumps({"error": err})

    cap = max(1, min(limit, 100))
    q = query.strip().lower()
    is_date_query = bool(q and re.search(r"(?:17\d{3,}|202\d-)", q))
    hits: list[Dict[str, Any]] = []
    seen: set[str] = set()

    for fp in idb_files[:12]:
        try:
            blob = _read_leveldb_blob(fp)
            src_name = os.path.basename(fp)
            is_log = fp.endswith(".log")
            for pos, enc, raw_txt in _extract_blob_strings(blob, reverse_order=is_log):
                if q and not is_date_query and q not in raw_txt.lower():
                    continue
                cleaned = _clean_snippet(raw_txt, blob, pos)
                if not cleaned:
                    continue
                ts = _find_adjacent_timestamp(blob, pos, pos + len(raw_txt))
                if q and q not in cleaned.lower() and not (ts and q in ts.lower()):
                    continue
                dedup_key = cleaned.lower()
                if dedup_key in seen:
                    continue
                seen.add(dedup_key)
                hit: Dict[str, Any] = {
                    "source": src_name,
                    "encoding": enc,
                    "snippet": cleaned,
                }
                if ts:
                    hit["timestamp"] = ts
                hits.append(hit)
                if len(hits) >= cap:
                    return json.dumps({"count": len(hits), "hits": hits}, ensure_ascii=False)
        except Exception:
            continue

    return json.dumps({"count": len(hits), "hits": hits}, ensure_ascii=False)


def _decode_v8_value(blob: bytes, pos: int) -> Optional[str]:
    """Decode a V8 Blink SerializedScriptValue OneByte ('\"') or TwoByte ('c') string starting at pos."""
    if pos + 2 <= len(blob) and blob[pos : pos + 2] == b"\x00c":
        pos += 1
    if pos + 2 > len(blob):
        return None
    tag = blob[pos : pos + 1]
    if tag not in (b'"', b'c'):
        return None
    try:
        byte_len, str_pos = _read_varint(blob, pos + 1)
    except ValueError:
        return None
    if byte_len <= 0 or byte_len > 512 or str_pos + byte_len > len(blob):
        return None
    raw = blob[str_pos : str_pos + byte_len]
    if tag == b'"':
        if any(b < 0x20 for b in raw):
            return None
        return raw.decode("utf-8", errors="ignore").strip()
    if byte_len % 2 != 0:
        return None
    return raw.decode("utf-16-le", errors="ignore").strip()


_V8_TOPIC_KEY_RE = re.compile(rb'"(?:\x05topic|\x10topicThreadTopic)')
_JSON_TOPIC_RE = re.compile(rb'"(?:threadTopic|topicThreadTopic)"\s*:\s*"([^"\\]{2,120})"')
_XML_TOPIC_RE = re.compile(rb"<topicupdate>.*?<value>([^<]{2,120})</value>", re.S)
_V8_NAME_KEY_RE = re.compile(rb'"(?:\x0dimdisplayname|\x0dimDisplayName|\x16fromDisplayNameInToken)')
_JSON_NAME_RE = re.compile(rb'"(?:imdisplayname|imDisplayName|fromDisplayNameInToken)"\s*:\s*"([^"\\]{2,80})"')
_EMAIL_UTF8_RE = re.compile(rb"(?<![A-Za-z0-9._%+-])([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})(?![A-Za-z0-9._%+-])")
_EMAIL_U16_ANCHOR_RE = re.compile(rb"@\x00")
_EMAIL_U16_LOCAL_RE = re.compile(rb"(?:[A-Za-z0-9._%+-]\x00)+$")
_EMAIL_U16_DOMAIN_RE = re.compile(rb"^(?:[A-Za-z0-9.-]\x00)+\.\x00(?:[A-Za-z]\x00){2,}")
_V8_FILE_KEY_RE = re.compile(rb'"\x08(?:fileName|FileName)')
_JSON_FILE_RE = re.compile(rb'"(?:fileName|FileName)"\s*:\s*"([^"\\]{3,160}\.[A-Za-z0-9]{2,8})"')
_LOOP_EXT_RE = re.compile(rb"\.(?:loop|fluid)(?=[?\"'\\\x00-\x1f/]|$)", re.I)
_LOOP_EXT_U16_RE = re.compile(rb"\.\x00(?:l\x00o\x00o\x00p\x00|f\x00l\x00u\x00i\x00d\x00)", re.I)
_LOOP_PREFIX_RE = re.compile(rb"[A-Za-z0-9 _().%-]{2,160}$")
_LOOP_PREFIX_U16_RE = re.compile(rb"(?:[A-Za-z0-9 _().%-]\x00){2,140}$")


def _extract_anchored_emails_u16(blob: bytes) -> list[str]:
    found: list[str] = []
    if b"@\x00" not in blob:
        return found
    for m in _EMAIL_U16_ANCHOR_RE.finditer(blob):
        left = blob[max(0, m.start() - 128) : m.start()]
        right = blob[m.end() : min(len(blob), m.end() + 128)]
        lm = _EMAIL_U16_LOCAL_RE.search(left)
        rm = _EMAIL_U16_DOMAIN_RE.match(right)
        if lm and rm:
            em = (lm.group(0) + b"@\x00" + rm.group(0)).decode("utf-16-le", errors="ignore").lower()
            found.append(em)
    return found


def _extract_anchored_loop_refs(blob: bytes, reverse_order: bool) -> list[str]:
    refs: list[str] = []
    matches = list(_LOOP_EXT_RE.finditer(blob))
    if reverse_order:
        matches.reverse()
    for m in matches:
        left = blob[max(0, m.start() - 160) : m.start()]
        lm = _LOOP_PREFIX_RE.search(left)
        if lm:
            refs.append((lm.group(0) + m.group(0)).decode("utf-8", errors="ignore"))
    if b".\x00" in blob:
        u16_matches = list(_LOOP_EXT_U16_RE.finditer(blob))
        if reverse_order:
            u16_matches.reverse()
        for m in u16_matches:
            left = blob[max(0, m.start() - 280) : m.start()]
            lm = _LOOP_PREFIX_U16_RE.search(left)
            if lm:
                refs.append((lm.group(0) + m.group(0)).decode("utf-16-le", errors="ignore"))
    return refs


def _add_unique(items: list[str], seen: set[str], value: Optional[str], min_len: int = 2) -> None:
    if not value:
        return
    clean = re.sub(r"\s+", " ", value).strip()
    if len(clean) < min_len or any(ord(c) < 32 for c in clean):
        return
    key = clean.lower()
    if key not in seen:
        seen.add(key)
        items.append(clean)


def _is_valid_participant_email(email: str) -> bool:
    low = email.lower()
    if "@" not in low:
        return False
    local, domain = low.split("@", 1)
    if len(local) < 2 or local.startswith(("spo", "noreply", "no-reply", "postmaster", "mailer-daemon")):
        return False
    if re.fullmatch(r"[0-9a-f-]{20,}", local):
        return False
    if any(domain.endswith(suf) for suf in _SYNTHETIC_EMAIL_DOMAINS):
        return False
    return True


def _clean_loop_name(raw_ref: str) -> Optional[str]:
    unquoted = urllib.parse.unquote(raw_ref)
    name = unquoted.rsplit("/", 1)[-1].split("?", 1)[0].strip()
    low = name.lower()
    if not name or low == "loop_loopthread.loop" or "%" in name or len(name) < 6:
        return None
    return name


def _list_recent_chats_sync(limit: int = 15) -> str:
    idb_files, err = _find_leveldb_files()
    if err:
        return json.dumps({"error": err})

    cap = max(1, min(limit, 100))
    titles: list[str] = []
    names: list[str] = []
    emails: list[str] = []
    loop_pages: list[str] = []
    files: list[str] = []
    seen_titles: set[str] = set()
    seen_names: set[str] = set()
    seen_emails: set[str] = set()
    seen_loops: set[str] = set()
    seen_files: set[str] = set()
    sources_scanned: list[str] = []

    for fp in idb_files[:12]:
        try:
            blob = _read_leveldb_blob(fp)
            sources_scanned.append(os.path.basename(fp))
            is_log = fp.endswith(".log")

            topic_matches = list(_V8_TOPIC_KEY_RE.finditer(blob))
            name_matches = list(_V8_NAME_KEY_RE.finditer(blob))
            file_matches = list(_V8_FILE_KEY_RE.finditer(blob))
            if is_log:
                topic_matches.reverse()
                name_matches.reverse()
                file_matches.reverse()

            for m in topic_matches:
                if len(titles) >= cap:
                    break
                val = _decode_v8_value(blob, m.end())
                if val and val.lower() not in _SYSTEM_TOPIC_NOISE and "{" not in val:
                    _add_unique(titles, seen_titles, val)
            for m in _JSON_TOPIC_RE.finditer(blob):
                if len(titles) >= cap:
                    break
                val = m.group(1).decode("utf-8", errors="ignore")
                if val.lower() not in _SYSTEM_TOPIC_NOISE:
                    _add_unique(titles, seen_titles, val)
            for m in _XML_TOPIC_RE.finditer(blob):
                if len(titles) >= cap:
                    break
                val = html.unescape(m.group(1).decode("utf-8", errors="ignore"))
                _add_unique(titles, seen_titles, val)

            for m in name_matches:
                if len(names) >= cap:
                    break
                val = _decode_v8_value(blob, m.end())
                if val and not val.startswith("8:orgid:"):
                    _add_unique(names, seen_names, val)
            for m in _JSON_NAME_RE.finditer(blob):
                if len(names) >= cap:
                    break
                _add_unique(names, seen_names, m.group(1).decode("utf-8", errors="ignore"))

            for m in _EMAIL_UTF8_RE.finditer(blob):
                em = m.group(1).decode("ascii", errors="ignore").lower()
                if _is_valid_participant_email(em):
                    _add_unique(emails, seen_emails, em, min_len=6)
            for em in _extract_anchored_emails_u16(blob):
                if _is_valid_participant_email(em):
                    _add_unique(emails, seen_emails, em, min_len=6)

            for ref in _extract_anchored_loop_refs(blob, reverse_order=is_log):
                if len(loop_pages) >= cap:
                    break
                _add_unique(loop_pages, seen_loops, _clean_loop_name(ref))

            for m in file_matches:
                if len(files) >= cap:
                    break
                val = _decode_v8_value(blob, m.end())
                if val and "." in val and not val.lower().endswith((".loop", ".fluid")):
                    _add_unique(files, seen_files, val, min_len=4)
            for m in _JSON_FILE_RE.finditer(blob):
                if len(files) >= cap:
                    break
                val = m.group(1).decode("utf-8", errors="ignore")
                if not val.lower().endswith((".loop", ".fluid")):
                    _add_unique(files, seen_files, val, min_len=4)

            if all(len(lst) >= cap for lst in (titles, names, emails, loop_pages, files)):
                break
        except Exception:
            continue

    # Drop truncated suffix fragments when the full underscore-prefixed email is present (e.g. n.s@... vs amelia_n.s@...).
    filtered_emails = [
        em for em in emails
        if not any(other != em and other.endswith("_" + em) for other in emails)
    ][:cap]

    return json.dumps({
        "conversation_titles": titles[:cap],
        "participant_names": names[:cap],
        "participant_emails": filtered_emails,
        "recent_loop_pages": loop_pages[:cap],
        "recent_files": files[:cap],
        "sources_scanned": sources_scanned,
    }, ensure_ascii=False)


@app.tool()
async def teams_read_local_cache(query: str = "", limit: int = 15) -> str:
    """Search readable chat/message snippets (UTF-8 and UTF-16LE) in local Microsoft Teams v2 IndexedDB LevelDB cache (read-only, no OAuth)."""
    return await asyncio.to_thread(_read_local_cache_sync, query, limit)


@app.tool()
async def teams_list_recent_chats(limit: int = 15) -> str:
    """Extract recent conversation titles, participant names/emails, and recent Loop/file names from the local Microsoft Teams v2 cache (deduplicated, read-only)."""
    return await asyncio.to_thread(_list_recent_chats_sync, limit)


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
