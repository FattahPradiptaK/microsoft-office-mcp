"""
Outlook Live MCP Server — Native Windows COM Automation (Outlook.Application).
Part of microsoft-office-mcp by Fattah Pradipta Kumara (MIT License).
"""
import argparse
import datetime
import json
import os
import sys
from typing import List, Optional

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


def _get_outlook_ns():
    """Connect to running Classic Outlook Desktop via Windows COM."""
    if sys.platform != "win32":
        raise RuntimeError("Outlook COM automation is only available on Windows")
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        ol = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        ol = win32com.client.Dispatch("Outlook.Application")
    return ol, ol.GetNamespace("MAPI")


def _get_folder(ns, folder: str = "inbox"):
    key = folder.strip().lower()
    if key in FOLDER_MAP:
        return ns.GetDefaultFolder(FOLDER_MAP[key])
    inbox = ns.GetDefaultFolder(6)
    for i in range(1, inbox.Folders.Count + 1):
        sub = inbox.Folders.Item(i)
        if sub.Name.lower() == key:
            return sub
    raise ValueError(f"Folder '{folder}' not found. Try: {list(FOLDER_MAP.keys())}")


@app.tool()
def outlook_list_accounts() -> str:
    """[Windows only] List signed-in email accounts/profiles in Classic Outlook Desktop."""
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
def outlook_list_emails(
    folder: str = "inbox",
    unread_only: bool = False,
    limit: int = 15,
    include_preview: bool = True,
) -> str:
    """[Windows only] List recent emails from an Outlook folder (inbox, sent, drafts, etc.)."""
    try:
        _, ns = _get_outlook_ns()
        fld = _get_folder(ns, folder)
        items = fld.Items
        items.Sort("[ReceivedTime]", True)
        if unread_only:
            items = items.Restrict("[UnRead] = True")

        results = []
        for item in items:
            if len(results) >= max(1, min(100, limit)):
                break
            try:
                entry = {
                    "entry_id": str(item.EntryID),
                    "subject": str(getattr(item, "Subject", "")),
                    "sender": str(getattr(item, "SenderName", "")),
                    "sender_email": str(getattr(item, "SenderEmailAddress", "")),
                    "received_time": str(getattr(item, "ReceivedTime", "")),
                    "unread": bool(getattr(item, "UnRead", False)),
                    "has_attachments": getattr(item, "Attachments", None).Count > 0 if hasattr(item, "Attachments") else False,
                }
                if include_preview:
                    body = str(getattr(item, "Body", "") or "").strip()
                    entry["preview"] = " ".join(body.split())[:200]
                results.append(entry)
            except Exception:
                continue
        return json.dumps({"folder": folder, "count": len(results), "emails": results}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def outlook_search_emails(
    query: str,
    folder: str = "inbox",
    limit: int = 15,
) -> str:
    """[Windows only] Search emails by subject, sender, or body text."""
    try:
        _, ns = _get_outlook_ns()
        fld = _get_folder(ns, folder)
        items = fld.Items
        items.Sort("[ReceivedTime]", True)
        q = query.strip().lower()

        results = []
        checked = 0
        for item in items:
            if len(results) >= max(1, min(50, limit)) or checked >= 300:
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
                        "received_time": str(getattr(item, "ReceivedTime", "")),
                        "unread": bool(getattr(item, "UnRead", False)),
                        "preview": " ".join(body.split())[:200],
                    })
            except Exception:
                continue
        return json.dumps({"query": query, "count": len(results), "emails": results}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


@app.tool()
def outlook_read_email(entry_id: str) -> str:
    """[Windows only] Read full content, recipients, and attachment names of an email by entry_id."""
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
def outlook_create_draft(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    is_html: bool = False,
    attachments: Optional[List[str]] = None,
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create an email draft in Outlook (never auto-sends; opens window for review)."""
    try:
        ol, _ = _get_outlook_ns()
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
def outlook_reply_draft(
    entry_id: str,
    body: str,
    reply_all: bool = False,
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create a reply/reply-all draft for an existing email (never auto-sends)."""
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
def outlook_list_calendar(days_ahead: int = 7, days_back: int = 0) -> str:
    """[Windows only] List upcoming Outlook calendar events/meetings."""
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
def outlook_create_meeting_draft(
    subject: str,
    start_time: str,
    duration_minutes: int = 30,
    attendees: str = "",
    location: str = "Microsoft Teams Meeting",
    body: str = "",
    open_inspector: bool = True,
) -> str:
    """[Windows only] Create a meeting invite draft in Outlook (start_time: 'YYYY-MM-DD HH:MM')."""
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
