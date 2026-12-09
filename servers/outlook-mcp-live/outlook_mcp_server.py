"""
Outlook Live MCP Server — Native Windows COM Automation (Outlook.Application).
Part of microsoft-office-mcp by Fattah Pradipta Kumara (MIT License).
"""
import argparse
import asyncio
from concurrent.futures import ThreadPoolExecutor
import datetime
import functools
import json
import os
import sys
import threading
from typing import List, Optional
import urllib.parse

from mcp.server.fastmcp import FastMCP

app = FastMCP("outlook-live")

# Outlook OlDefaultFolders constants
FOLDER_MAP = {
    "inbox": 6,
    "outbox": 4,
    "sent": 5,
    "deleted": 3,
    "drafts": 16,
    "calendar": 9,
    "tasks": 13,
    "contacts": 10,
}

_PROP_HAS_ATTACH = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"
_PROP_SENDER_NAME = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F"
_WIN_RESERVED_NAMES = (
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)

_com_initialized = threading.local()


def _com_thread_init():
    if sys.platform == "win32":
        try:
            import pythoncom
            pythoncom.CoInitialize()
            _com_initialized.done = True
        except Exception:
            pass


_COM_EXECUTOR = ThreadPoolExecutor(
    max_workers=1,
    thread_name_prefix="outlook-com",
    initializer=_com_thread_init,
)


async def _run_com(fn, *args, **kwargs):
    """Run synchronous Outlook COM work on the dedicated STA COM worker thread."""
    loop = asyncio.get_running_loop()
    if kwargs:
        return await loop.run_in_executor(_COM_EXECUTOR, functools.partial(fn, *args, **kwargs))
    return await loop.run_in_executor(_COM_EXECUTOR, fn, *args)


def _get_outlook_ns():
    """Connect to running Classic Outlook Desktop via Windows COM."""
    if sys.platform != "win32":
        raise RuntimeError("Outlook COM automation is only available on Windows")
    import pythoncom
    import win32com.client
    if not getattr(_com_initialized, "done", False):
        pythoncom.CoInitialize()
        _com_initialized.done = True
    try:
        ol = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        ol = win32com.client.Dispatch("Outlook.Application")
    return ol, ol.GetNamespace("MAPI")


def _find_child_folder(parent, name_lower: str):
    folders = getattr(parent, "Folders", None)
    if folders is None:
        return None
    for i in range(1, folders.Count + 1):
        sub = folders.Item(i)
        if str(getattr(sub, "Name", "")).lower() == name_lower:
            return sub
    return None


def _get_folder(ns, folder: str = "inbox"):
    raw = folder.strip()
    key = raw.lower()
    if key in FOLDER_MAP:
        return ns.GetDefaultFolder(FOLDER_MAP[key])

    inbox = ns.GetDefaultFolder(6)
    root = getattr(inbox, "Parent", None)

    if "/" in raw or "\\" in raw:
        parts = [p.strip() for p in raw.replace("\\", "/").split("/") if p.strip()]
        if parts:
            for start in [p for p in (root, inbox, ns) if p is not None]:
                cur = start
                for seg in parts:
                    cur = _find_child_folder(cur, seg.lower())
                    if cur is None:
                        break
                if cur is not None:
                    return cur

    sub = _find_child_folder(inbox, key)
    if sub is not None:
        return sub

    if root is not None:
        top = _find_child_folder(root, key)
        if top is not None:
            return top

    raise ValueError(f"Folder '{folder}' not found. Try: {list(FOLDER_MAP.keys())} or a folder/subfolder name.")


def _open_sorted_table(fld, filter_str: Optional[str] = None, extra_cols: tuple[str, ...] = ()):
    """Open an Outlook MAPI Table sorted by [ReceivedTime] descending."""
    table = fld.GetTable(filter_str) if filter_str else fld.GetTable()
    table.Columns.RemoveAll()
    for col in ("EntryID", "Subject", "SenderName", "ReceivedTime", "UnRead"):
        table.Columns.Add(col)
    added_extra = set()
    for col in extra_cols:
        try:
            table.Columns.Add(col)
            added_extra.add(col)
        except Exception:
            pass
    table.Sort("[ReceivedTime]", True)
    return table, added_extra


def _row_to_entry(row, added_extra: set[str], include_mail_meta: bool = False) -> dict:
    """Convert an Outlook Table Row into a normalized email metadata dict."""
    eid = row.Item("EntryID")
    if isinstance(eid, (bytes, bytearray, memoryview)):
        eid = row.BinaryToString("EntryID")
    raw_rt = row.Item("ReceivedTime")
    if raw_rt is not None:
        try:
            raw_rt = row.UTCToLocalTime("ReceivedTime")
        except Exception:
            pass
    entry = {
        "entry_id": str(eid or ""),
        "subject": str(row.Item("Subject") or ""),
        "sender": str(row.Item("SenderName") or ""),
        "received_time": str(raw_rt or ""),
        "unread": bool(row.Item("UnRead") or False),
    }
    if include_mail_meta:
        entry["sender_email"] = (
            str(row.Item("SenderEmailAddress") or "")
            if "SenderEmailAddress" in added_extra
            else ""
        )
        entry["has_attachments"] = (
            bool(row.Item(_PROP_HAS_ATTACH) or False)
            if _PROP_HAS_ATTACH in added_extra
            else False
        )
    return entry


def _item_to_entry(item, include_preview: bool = True, include_mail_meta: bool = True) -> dict:
    """Convert a full Outlook MailItem into a normalized email dict."""
    entry = {
        "entry_id": str(item.EntryID),
        "subject": str(getattr(item, "Subject", "") or ""),
        "sender": str(getattr(item, "SenderName", "") or ""),
        "received_time": str(getattr(item, "ReceivedTime", "") or ""),
        "unread": bool(getattr(item, "UnRead", False)),
    }
    if include_mail_meta:
        entry["sender_email"] = str(getattr(item, "SenderEmailAddress", "") or "")
        entry["has_attachments"] = (
            getattr(item, "Attachments", None).Count > 0
            if hasattr(item, "Attachments")
            else False
        )
    if include_preview:
        body = str(getattr(item, "Body", "") or "").strip()
        entry["preview"] = " ".join(body.split())[:200]
    return entry


def _enrich_from_item(
    ns,
    entry: dict,
    include_preview: bool = True,
    include_mail_meta: bool = False,
) -> str:
    """Fetch a single MailItem by EntryID to populate preview and optional metadata."""
    item = ns.GetItemFromID(entry["entry_id"])
    if include_mail_meta:
        if not entry.get("sender_email"):
            entry["sender_email"] = str(getattr(item, "SenderEmailAddress", "") or "")
        entry["has_attachments"] = (
            getattr(item, "Attachments", None).Count > 0
            if hasattr(item, "Attachments")
            else False
        )
    body = str(getattr(item, "Body", "") or "")
    if include_preview:
        entry["preview"] = " ".join(body.strip().split())[:200]
    return body


def _list_accounts_sync() -> str:
    try:
        _, ns = _get_outlook_ns()
        accounts = []
        for i in range(1, ns.Accounts.Count + 1):
            acc = ns.Accounts.Item(i)
            accounts.append({
                "index": i,
                "display_name": str(acc.DisplayName),
                "smtp_address": str(acc.SmtpAddress),
                "account_type": int(acc.AccountType),
            })
        return json.dumps({"count": len(accounts), "accounts": accounts}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_list_accounts() -> str:
    """[Windows only] List signed-in email accounts/profiles in Classic Outlook Desktop."""
    return await _run_com(_list_accounts_sync)


def _folder_info(fld, path: str, parent: str = "") -> dict:
    item_count = None
    unread_count = None
    try:
        item_count = int(fld.Items.Count)
    except Exception:
        pass
    try:
        unread_count = int(fld.UnReadItemCount)
    except Exception:
        pass
    return {
        "name": str(getattr(fld, "Name", "") or ""),
        "path": path,
        "parent": parent,
        "item_count": item_count,
        "unread_count": unread_count,
    }


def _list_folders_sync() -> str:
    try:
        _, ns = _get_outlook_ns()
        folders = []
        inbox = ns.GetDefaultFolder(6)
        root = getattr(inbox, "Parent", None)

        if root is not None and hasattr(root, "Folders"):
            root_folders = root.Folders
            for i in range(1, min(root_folders.Count, 100) + 1):
                try:
                    fld = root_folders.Item(i)
                    name = str(getattr(fld, "Name", "") or "")
                    folders.append(_folder_info(fld, path=name, parent="root"))
                except Exception:
                    continue

        inbox_name = str(getattr(inbox, "Name", "Inbox") or "Inbox")
        if hasattr(inbox, "Folders"):
            subfolders = inbox.Folders
            for i in range(1, min(subfolders.Count, 100) + 1):
                try:
                    sub = subfolders.Item(i)
                    sub_name = str(getattr(sub, "Name", "") or "")
                    folders.append(_folder_info(sub, path=f"{inbox_name}/{sub_name}", parent=inbox_name))
                except Exception:
                    continue

        root_eid = str(getattr(root, "EntryID", "") or "") if root is not None else ""
        for s_idx in range(1, min(ns.Folders.Count, 10) + 1):
            try:
                store = ns.Folders.Item(s_idx)
                store_eid = str(getattr(store, "EntryID", "") or "")
                store_name = str(getattr(store, "Name", "") or "")
                if (root_eid and store_eid == root_eid) or "public folders" in store_name.lower():
                    continue
                if hasattr(store, "Folders"):
                    for i in range(1, min(store.Folders.Count, 50) + 1):
                        try:
                            fld = store.Folders.Item(i)
                            name = str(getattr(fld, "Name", "") or "")
                            folders.append(_folder_info(fld, path=f"{store_name}/{name}", parent=store_name))
                        except Exception:
                            continue
            except Exception:
                continue

        return json.dumps({
            "count": len(folders),
            "default_aliases": list(FOLDER_MAP.keys()),
            "folders": folders,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_list_folders() -> str:
    """[Windows only] List top-level mailbox folders and Inbox subfolders with item counts."""
    return await _run_com(_list_folders_sync)


def _collect_recent_emails(
    ns,
    fld,
    target: int,
    unread_only: bool = False,
    include_preview: bool = True,
    include_mail_meta: bool = True,
) -> list[dict]:
    results = []
    try:
        extra = ("SenderEmailAddress", _PROP_HAS_ATTACH) if include_mail_meta else ()
        table, added_extra = _open_sorted_table(
            fld,
            "[UnRead] = True" if unread_only else None,
            extra_cols=extra,
        )
        while not table.EndOfTable and len(results) < target:
            try:
                row = table.GetNextRow()
                if row is None:
                    break
                results.append(_row_to_entry(row, added_extra, include_mail_meta=include_mail_meta))
            except Exception:
                continue

        if include_preview:
            for entry in results:
                try:
                    _enrich_from_item(ns, entry, include_preview=True, include_mail_meta=include_mail_meta)
                except Exception:
                    entry.setdefault("preview", "")
        return results
    except Exception:
        results = []

    # Graceful fallback to folder.Items if GetTable is unavailable or fails
    items = fld.Items
    items.Sort("[ReceivedTime]", True)
    if unread_only:
        items = items.Restrict("[UnRead] = True")

    for item in items:
        if len(results) >= target:
            break
        try:
            results.append(_item_to_entry(item, include_preview=include_preview, include_mail_meta=include_mail_meta))
        except Exception:
            continue
    return results


def _list_emails_sync(
    folder: str = "inbox",
    unread_only: bool = False,
    limit: int = 15,
    include_preview: bool = True,
) -> str:
    try:
        _, ns = _get_outlook_ns()
        fld = _get_folder(ns, folder)
        target = max(1, min(100, limit))
        results = _collect_recent_emails(
            ns,
            fld,
            target,
            unread_only=unread_only,
            include_preview=include_preview,
            include_mail_meta=True,
        )
        return json.dumps({"folder": folder, "count": len(results), "emails": results}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_list_emails(
    folder: str = "inbox",
    unread_only: bool = False,
    limit: int = 15,
    include_preview: bool = True,
) -> str:
    """[Windows only] List recent emails from an Outlook folder (inbox, sent, drafts, etc.)."""
    return await _run_com(_list_emails_sync, folder, unread_only, limit, include_preview)


def _search_emails_sync(
    query: str,
    folder: str = "inbox",
    limit: int = 15,
) -> str:
    try:
        _, ns = _get_outlook_ns()
        fld = _get_folder(ns, folder)
        target = max(1, min(50, limit))
        q = query.strip().lower()

        if not q:
            results = _collect_recent_emails(
                ns,
                fld,
                target,
                unread_only=False,
                include_preview=True,
                include_mail_meta=False,
            )
            return json.dumps({"query": query, "count": len(results), "emails": results}, ensure_ascii=False)

        # Tier 1: MAPI GetTable with DASL filter (searches subject, sender, and body store-side)
        esc = q.replace("'", "''")
        dasl = (
            f'@SQL=("urn:schemas:httpmail:subject" LIKE \'%{esc}%\' '
            f'OR "{_PROP_SENDER_NAME}" LIKE \'%{esc}%\' '
            f'OR "urn:schemas:httpmail:textdescription" LIKE \'%{esc}%\')'
        )
        has_wildcards = "%" in q or "_" in q
        dasl_ok = False
        results = []
        try:
            table, added_extra = _open_sorted_table(fld, dasl)
            dasl_ok = True
            scanned = 0
            scan_cap = max(target * 4, 200)
            while not table.EndOfTable and len(results) < target and scanned < scan_cap:
                scanned += 1
                try:
                    row = table.GetNextRow()
                    if row is None:
                        break
                    entry = _row_to_entry(row, added_extra, include_mail_meta=False)
                    header_match = q in entry["subject"].lower() or q in entry["sender"].lower()
                    body = ""
                    try:
                        body = _enrich_from_item(ns, entry, include_preview=True, include_mail_meta=False)
                    except Exception:
                        entry.setdefault("preview", "")
                    if has_wildcards and not (header_match or q in body.lower()):
                        continue
                    results.append(entry)
                except Exception:
                    continue
        except Exception:
            dasl_ok = False
            results = []

        if dasl_ok and results:
            return json.dumps({"query": query, "count": len(results), "emails": results}, ensure_ascii=False)

        # Tier 2: Unfiltered GetTable scan over Subject/SenderName (avoids opening 300 MailItem bodies)
        table_scan_ok = False
        try:
            table, added_extra = _open_sorted_table(fld)
            table_scan_ok = True
            scanned = 0
            while not table.EndOfTable and len(results) < target and scanned < 2000:
                scanned += 1
                try:
                    row = table.GetNextRow()
                    if row is None:
                        break
                    entry = _row_to_entry(row, added_extra, include_mail_meta=False)
                    if q in entry["subject"].lower() or q in entry["sender"].lower():
                        results.append(entry)
                except Exception:
                    continue
            for entry in results:
                try:
                    _enrich_from_item(ns, entry, include_preview=True, include_mail_meta=False)
                except Exception:
                    entry.setdefault("preview", "")
            if results or dasl_ok:
                return json.dumps({"query": query, "count": len(results), "emails": results}, ensure_ascii=False)
        except Exception:
            if not table_scan_ok:
                results = []

        # Tier 3: Graceful fallback to folder.Items (covers body-only matches when GetTable DASL fails)
        items = fld.Items
        items.Sort("[ReceivedTime]", True)
        checked = 0
        for item in items:
            if len(results) >= target or checked >= 300:
                break
            checked += 1
            try:
                subj = str(getattr(item, "Subject", "") or "")
                sender = str(getattr(item, "SenderName", "") or "")
                body = str(getattr(item, "Body", "") or "")
                if q in subj.lower() or q in sender.lower() or q in body.lower():
                    results.append({
                        "entry_id": str(item.EntryID),
                        "subject": subj,
                        "sender": sender,
                        "received_time": str(getattr(item, "ReceivedTime", "") or ""),
                        "unread": bool(getattr(item, "UnRead", False)),
                        "preview": " ".join(body.split())[:200],
                    })
            except Exception:
                continue
        return json.dumps({"query": query, "count": len(results), "emails": results}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_search_emails(
    query: str,
    folder: str = "inbox",
    limit: int = 15,
) -> str:
    """[Windows only] Search emails by subject, sender, or body text."""
    return await _run_com(_search_emails_sync, query, folder, limit)


def _read_email_sync(entry_id: str) -> str:
    try:
        _, ns = _get_outlook_ns()
        item = ns.GetItemFromID(entry_id)
        atts = []
        if hasattr(item, "Attachments"):
            for i in range(1, item.Attachments.Count + 1):
                atts.append(str(item.Attachments.Item(i).FileName))
        return json.dumps({
            "entry_id": str(item.EntryID),
            "subject": str(getattr(item, "Subject", "")),
            "sender": str(getattr(item, "SenderName", "")),
            "sender_email": str(getattr(item, "SenderEmailAddress", "")),
            "to": str(getattr(item, "To", "")),
            "cc": str(getattr(item, "CC", "")),
            "received_time": str(getattr(item, "ReceivedTime", "")),
            "attachments": atts,
            "body": str(getattr(item, "Body", "")),
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_read_email(entry_id: str) -> str:
    """[Windows only] Read full content, recipients, and attachment names of an email by entry_id."""
    return await _run_com(_read_email_sync, entry_id)


def _sanitize_filename(raw_name: str, index: int) -> str:
    name = (raw_name or "").replace("\x00", "").replace("\\", "/").split("/")[-1]
    name = "".join("_" if ord(ch) < 32 or ch in '<>:"/\\|?*' else ch for ch in name)
    name = name.strip(" .")
    if not name or name in {".", ".."}:
        return f"attachment_{index}"
    stem, ext = os.path.splitext(name)
    if stem.upper() in _WIN_RESERVED_NAMES:
        name = f"_{stem}{ext}"
    return name


def _save_attachments_sync(entry_id: str, output_dir: str) -> str:
    try:
        if not output_dir or not output_dir.strip():
            raise ValueError("output_dir must not be empty")
        out_root = os.path.abspath(output_dir)
        os.makedirs(out_root, exist_ok=True)

        _, ns = _get_outlook_ns()
        item = ns.GetItemFromID(entry_id)
        attachments = getattr(item, "Attachments", None)
        saved = []
        failed = []
        if attachments is not None:
            for i in range(1, attachments.Count + 1):
                att = attachments.Item(i)
                raw_name = str(
                    getattr(att, "FileName", "") or getattr(att, "DisplayName", "") or f"attachment_{i}"
                )
                safe_name = _sanitize_filename(raw_name, i)
                stem, ext = os.path.splitext(safe_name)
                candidate = safe_name
                suffix = 1
                while os.path.exists(os.path.join(out_root, candidate)):
                    candidate = f"{stem}_{suffix}{ext}"
                    suffix += 1
                dest_abs = os.path.abspath(os.path.join(out_root, candidate))
                if os.path.commonpath([out_root, dest_abs]) != out_root:
                    raise ValueError(f"Unsafe attachment destination path: {candidate}")
                try:
                    att.SaveAsFile(dest_abs)
                    size_bytes = os.path.getsize(dest_abs) if os.path.exists(dest_abs) else 0
                    saved.append({
                        "filename": candidate,
                        "original_filename": raw_name,
                        "path": dest_abs,
                        "size_bytes": size_bytes,
                    })
                except Exception as att_err:
                    failed.append({"original_filename": raw_name, "error": str(att_err)})

        payload = {
            "status": "attachments_saved",
            "entry_id": str(item.EntryID),
            "subject": str(getattr(item, "Subject", "") or ""),
            "output_dir": out_root,
            "saved_count": len(saved),
            "saved": saved,
        }
        if failed:
            payload["failed"] = failed
        return json.dumps(payload, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_save_attachments(entry_id: str, output_dir: str) -> str:
    """[Windows only] Save attachments from an email by entry_id to output_dir (sanitizes filenames)."""
    return await _run_com(_save_attachments_sync, entry_id, output_dir)


def _mark_read_sync(entry_id: str, read: bool = True) -> str:
    try:
        _, ns = _get_outlook_ns()
        item = ns.GetItemFromID(entry_id)
        item.UnRead = not bool(read)
        item.Save()
        return json.dumps({
            "status": "updated",
            "entry_id": str(item.EntryID),
            "subject": str(getattr(item, "Subject", "") or ""),
            "read": not bool(item.UnRead),
            "unread": bool(item.UnRead),
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_mark_read(entry_id: str, read: bool = True) -> str:
    """[Windows only] Mark an email read (read=True) or unread (read=False)."""
    return await _run_com(_mark_read_sync, entry_id, read)


def _move_email_sync(entry_id: str, target_folder: str) -> str:
    try:
        _, ns = _get_outlook_ns()
        item = ns.GetItemFromID(entry_id)
        dest = _get_folder(ns, target_folder)
        if getattr(dest, "DefaultItemType", 0) != 0:
            raise ValueError(f"Target folder '{target_folder}' is not a mail folder")
        subject = str(getattr(item, "Subject", "") or "")
        moved = item.Move(dest)
        return json.dumps({
            "status": "moved",
            "previous_entry_id": entry_id,
            "entry_id": str(getattr(moved, "EntryID", entry_id) or entry_id),
            "subject": str(getattr(moved, "Subject", subject) or subject),
            "target_folder": str(getattr(dest, "Name", target_folder) or target_folder),
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_move_email(entry_id: str, target_folder: str) -> str:
    """[Windows only] Move an email to another Outlook mail folder (e.g., 'deleted', 'inbox', subfolder)."""
    return await _run_com(_move_email_sync, entry_id, target_folder)


def _normalize_mailto_addrs(raw: str) -> str:
    return ",".join(part.strip() for part in raw.replace(";", ",").split(",") if part.strip())


def _open_mailto_draft(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    is_html: bool = False,
    attachments: Optional[List[str]] = None,
    com_error: Optional[Exception] = None,
) -> str:
    if sys.platform != "win32" or not hasattr(os, "startfile"):
        return json.dumps({"error": str(com_error or "Outlook COM unavailable")})

    to_clean = _normalize_mailto_addrs(to)
    params = []
    if cc:
        cc_clean = _normalize_mailto_addrs(cc)
        if cc_clean:
            params.append(f"cc={urllib.parse.quote(cc_clean, safe='@,')}")
    if subject:
        params.append(f"subject={urllib.parse.quote(subject, safe='')}")
    if body:
        params.append(f"body={urllib.parse.quote(body, safe='')}")

    mailto_url = f"mailto:{urllib.parse.quote(to_clean, safe='@,.')}"
    if params:
        mailto_url += "?" + "&".join(params)

    try:
        os.startfile(mailto_url)
    except Exception as mailto_err:
        return json.dumps({
            "error": f"Outlook COM unavailable ({com_error}); mailto fallback failed: {mailto_err}"
        }, ensure_ascii=False)

    payload = {
        "status": "mailto_opened",
        "fallback": "mailto",
        "to": to_clean or to,
        "subject": subject,
        "inspector_opened": True,
        "com_error": str(com_error) if com_error else "unavailable",
    }
    notes = []
    if is_html:
        notes.append("HTML formatting is not supported via mailto: fallback; body passed as text.")
    if attachments:
        notes.append("Attachments cannot be added via mailto: fallback; attach manually in compose window.")
    if notes:
        payload["note"] = " ".join(notes)
    return json.dumps(payload, ensure_ascii=False)


def _create_draft_sync(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    is_html: bool = False,
    attachments: Optional[List[str]] = None,
    open_inspector: bool = True,
) -> str:
    try:
        ol, _ = _get_outlook_ns()
    except Exception as com_err:
        return _open_mailto_draft(
            to,
            subject,
            body,
            cc=cc,
            is_html=is_html,
            attachments=attachments,
            com_error=com_err,
        )

    try:
        mail = ol.CreateItem(0)  # olMailItem
        mail.To = to
        if cc:
            mail.CC = cc
        mail.Subject = subject
        if is_html:
            mail.HTMLBody = body
        else:
            mail.Body = body
        if attachments:
            for p in attachments:
                if os.path.exists(p):
                    mail.Attachments.Add(os.path.abspath(p))
        mail.Save()
        if open_inspector:
            mail.Display(False)
        return json.dumps({
            "status": "draft_saved",
            "entry_id": str(mail.EntryID),
            "to": to,
            "subject": subject,
            "inspector_opened": open_inspector,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_create_draft(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    is_html: bool = False,
    attachments: Optional[List[str]] = None,
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create an email draft in Outlook (never auto-sends; opens window for review, with mailto: fallback)."""
    return await _run_com(_create_draft_sync, to, subject, body, cc, is_html, attachments, open_inspector)


def _reply_draft_sync(
    entry_id: str,
    body: str,
    reply_all: bool = False,
    open_inspector: bool = True,
) -> str:
    try:
        _, ns = _get_outlook_ns()
        orig = ns.GetItemFromID(entry_id)
        reply = orig.ReplyAll() if reply_all else orig.Reply()
        reply.Body = body + "\r\n\r\n" + str(reply.Body or "")
        reply.Save()
        if open_inspector:
            reply.Display(False)
        return json.dumps({
            "status": "reply_draft_saved",
            "entry_id": str(reply.EntryID),
            "subject": str(reply.Subject),
            "reply_all": reply_all,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_reply_draft(
    entry_id: str,
    body: str,
    reply_all: bool = False,
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create a reply/reply-all draft for an existing email (never auto-sends)."""
    return await _run_com(_reply_draft_sync, entry_id, body, reply_all, open_inspector)


def _list_calendar_sync(days_ahead: int = 7, days_back: int = 0) -> str:
    try:
        _, ns = _get_outlook_ns()
        cal = ns.GetDefaultFolder(9)  # olFolderCalendar
        items = cal.Items
        items.IncludeRecurrences = True
        items.Sort("[Start]")

        now = datetime.datetime.now()
        win_start = (now - datetime.timedelta(days=days_back)).replace(hour=0, minute=0, second=0, microsecond=0)
        win_end = (now + datetime.timedelta(days=days_ahead)).replace(hour=23, minute=59, second=59, microsecond=0)

        def _naive(dt):
            return dt.replace(tzinfo=None) if getattr(dt, "tzinfo", None) else dt

        def _collect(iterable, hard_limit):
            found, checked = [], 0
            for appt in iterable:
                checked += 1
                if checked > hard_limit or len(found) >= 50:
                    break
                try:
                    st, en = getattr(appt, "Start", None), getattr(appt, "End", None)
                    if st is None:
                        continue
                    st_dt = _naive(st)
                    en_dt = _naive(en) if en is not None else st_dt
                    if st_dt > win_end:
                        break  # sorted ascending: nothing later can match
                    if en_dt < win_start:
                        continue
                    found.append({
                        "subject": str(getattr(appt, "Subject", "")),
                        "start": str(st_dt),
                        "end": str(en_dt),
                        "location": str(getattr(appt, "Location", "")),
                        "organizer": str(getattr(appt, "Organizer", "")),
                        "happening_now": st_dt <= now <= en_dt,
                    })
                except Exception:
                    continue
            return found

        # Outlook's Restrict() parses dates using the OS locale (e.g. dd/MM/yyyy on Indonesian Windows),
        # so try several formats and validate results in Python (locale-proof).
        events = []
        formats = ("%d/%m/%Y %H:%M", "%m/%d/%Y %I:%M %p", "%Y-%m-%d %H:%M", "%d/%m/%Y %I:%M %p")
        for fmt in formats:
            try:
                flt = f"[End] >= '{win_start.strftime(fmt)}' AND [Start] <= '{win_end.strftime(fmt)}'"
                events = _collect(items.Restrict(flt), 500)
                if events:
                    break
            except Exception:
                continue
        if not events:  # last-resort scan of the sorted collection with early exit
            events = _collect(items, 20000)

        events.sort(key=lambda e: e["start"])
        return json.dumps({"count": len(events), "events": events}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_list_calendar(days_ahead: int = 7, days_back: int = 0) -> str:
    """[Windows only] List upcoming Outlook calendar events/meetings."""
    return await _run_com(_list_calendar_sync, days_ahead, days_back)


def _create_meeting_draft_sync(
    subject: str,
    start_time: str,
    duration_minutes: int = 30,
    attendees: str = "",
    location: str = "Microsoft Teams Meeting",
    body: str = "",
    open_inspector: bool = True,
) -> str:
    try:
        ol, _ = _get_outlook_ns()
        appt = ol.CreateItem(1)  # olAppointmentItem
        appt.MeetingStatus = 1   # olMeeting
        appt.Subject = subject
        appt.Start = datetime.datetime.strptime(start_time, "%Y-%m-%d %H:%M")
        appt.Duration = int(duration_minutes)
        appt.Location = location
        if body:
            appt.Body = body
        if attendees:
            for addr in [a.strip() for a in attendees.split(";") if a.strip()]:
                appt.Recipients.Add(addr)
        appt.Save()
        if open_inspector:
            appt.Display(False)
        return json.dumps({
            "status": "meeting_draft_saved",
            "subject": subject,
            "start_time": start_time,
            "duration_minutes": duration_minutes,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
async def outlook_create_meeting_draft(
    subject: str,
    start_time: str,
    duration_minutes: int = 30,
    attendees: str = "",
    location: str = "Microsoft Teams Meeting",
    body: str = "",
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create a meeting invite draft in Outlook (start_time: 'YYYY-MM-DD HH:MM')."""
    return await _run_com(
        _create_meeting_draft_sync,
        subject,
        start_time,
        duration_minutes,
        attendees,
        location,
        body,
        open_inspector,
    )


def main():
    parser = argparse.ArgumentParser(description="Outlook Live COM MCP Server")
    parser.add_argument("-t", "--transport", default="stdio", choices=["stdio", "http"])
    parser.add_argument("-p", "--port", type=int, default=8768)
    args = parser.parse_args()
    if args.transport == "http":
        app.settings.port = args.port
        app.run(transport="streamable-http")
    else:
        app.run(transport="stdio")


if __name__ == "__main__":
    main()
