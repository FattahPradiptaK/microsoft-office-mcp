"""
PowerPoint COM automation core — Windows only.
Provides dedicated STA COM execution (run_com/offload_com), ROT-aware
get_ppt_app(), find_presentation(), and describe_error() for all ppt_live_* tools.
"""
import asyncio
import functools
import inspect
import os
import sys
import threading
import unicodedata
from concurrent.futures import ThreadPoolExecutor


def _com_thread_init() -> None:
    """Initialize COM as STA on the dedicated live worker thread."""
    if sys.platform == "win32":
        import pythoncom
        pythoncom.CoInitialize()


_LIVE_EXECUTOR = ThreadPoolExecutor(
    max_workers=1,
    thread_name_prefix="ppt-live",
    initializer=_com_thread_init,
)
_on_live_thread = threading.local()

_PPT_EXTENSIONS = (".pptx", ".pptm", ".ppt", ".ppsx", ".ppsm", ".potx", ".potm")

# HRESULTs for modal/busy state and terminated/disconnected PowerPoint instances
_BUSY_HRESULTS = {-2147418111, -2147417846}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
_GONE_HRESULTS = {-2147023174, -2147417848, -2147023170}  # RPC_S_SERVER_UNAVAILABLE, RPC_E_DISCONNECTED, RPC_S_CALL_FAILED
_BUSY_MSG = (
    "PowerPoint is not accepting commands right now, usually because a dialog box "
    "is open in PowerPoint. Close the dialog in PowerPoint and try again."
)


async def run_com(fn, *args, **kwargs):
    """Execute *fn* on the dedicated single-thread STA COM executor."""
    if getattr(_on_live_thread, "active", False):
        if inspect.iscoroutinefunction(fn):
            return await fn(*args, **kwargs)
        return fn(*args, **kwargs)

    def _call():
        _on_live_thread.active = True
        try:
            if inspect.iscoroutinefunction(fn):
                return asyncio.run(fn(*args, **kwargs))
            return fn(*args, **kwargs)
        finally:
            _on_live_thread.active = False

    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_LIVE_EXECUTOR, _call)


def offload_com(fn):
    """Decorator that runs a live COM handler via run_com on the STA thread."""
    @functools.wraps(fn)
    async def wrapper(*args, **kwargs):
        return await run_com(fn, *args, **kwargs)
    return wrapper


def _is_ppt_moniker(name: str) -> bool:
    """Return True if a ROT moniker display name points to a PowerPoint file."""
    if not name:
        return False
    clean = name.split("?", 1)[0].lower()
    return clean.endswith(_PPT_EXTENSIONS)


def _find_ppt_with_presentations():
    """Scan the Running Object Table (ROT) for a PowerPoint.Application with open decks.

    Handles SharePoint / OneDrive / Office 365 scenarios where GetActiveObject
    raises or returns an empty Application proxy, while presentations are
    registered in the ROT as file or HTTPS monikers.
    """
    try:
        import pythoncom
        import win32com.client

        rot = pythoncom.GetRunningObjectTable(0)
        enum = rot.EnumRunning()
        monikers_to_retry = []
        fallback_empty_app = None

        # Pass 1: inspect direct Application entries and collect PowerPoint file monikers
        while True:
            batch = enum.Next(1)
            if not batch:
                break
            moniker = batch[0]
            name = ""
            try:
                ctx = pythoncom.CreateBindCtx(0)
                name = moniker.GetDisplayName(ctx, None)
            except Exception:
                pass
            try:
                obj = rot.GetObject(moniker)
                dispatch = obj.QueryInterface(pythoncom.IID_IDispatch)
                com_obj = win32com.client.Dispatch(dispatch)
                if hasattr(com_obj, "Presentations") and hasattr(com_obj, "ActivePresentation"):
                    if com_obj.Presentations.Count > 0:
                        return com_obj
                    if fallback_empty_app is None:
                        fallback_empty_app = com_obj
                if _is_ppt_moniker(name):
                    monikers_to_retry.append((name, moniker))
            except Exception:
                if _is_ppt_moniker(name):
                    monikers_to_retry.append((name, moniker))
                continue

        # Pass 2: resolve file/URL monikers -> Presentation -> Application
        for _, moniker in monikers_to_retry:
            try:
                obj = rot.GetObject(moniker)
                dispatch = obj.QueryInterface(pythoncom.IID_IDispatch)
                pres = win32com.client.Dispatch(dispatch)
                app = pres.Application
                if hasattr(app, "Presentations") and app.Presentations.Count > 0:
                    return app
            except Exception:
                continue

        return fallback_empty_app
    except Exception:
        return None


def get_ppt_app():
    """Get a running PowerPoint.Application COM object.

    Falls back to ROT scanning when GetActiveObject raises or returns 0 open
    presentations (Office 365 / OneDrive / SharePoint scenarios).
    Raises RuntimeError if not on Windows or PowerPoint is not running.
    """
    if sys.platform != "win32":
        raise RuntimeError("PowerPoint COM automation is only available on Windows")
    import win32com.client
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
        if app.Presentations.Count > 0:
            return app
        app_with_pres = _find_ppt_with_presentations()
        if app_with_pres is not None:
            return app_with_pres
        return app
    except Exception:
        app_with_pres = _find_ppt_with_presentations()
        if app_with_pres is not None:
            return app_with_pres
        raise RuntimeError("PowerPoint is not running. Please open PowerPoint first.")


def find_presentation(ppt_app, filename=None):
    """Find an open presentation by filename (basename or full path match).

    If *filename* is None/empty, returns the ActivePresentation.
    Raises ValueError when no presentations are open or the target is not found.
    """
    if ppt_app.Presentations.Count == 0:
        raise ValueError("No presentations are open in PowerPoint")
    if not filename:
        return ppt_app.ActivePresentation

    presos = [ppt_app.Presentations(i) for i in range(1, ppt_app.Presentations.Count + 1)]
    if os.path.isabs(filename):
        target_full = unicodedata.normalize("NFC", os.path.normpath(filename)).lower()
        for pres in presos:
            if unicodedata.normalize("NFC", os.path.normpath(pres.FullName)).lower() == target_full:
                return pres

    target = unicodedata.normalize("NFC", os.path.basename(filename)).lower()
    same_name = [
        pres for pres in presos
        if unicodedata.normalize("NFC", pres.Name).lower() == target
    ]
    if len(same_name) == 1:
        return same_name[0]
    if len(same_name) > 1:
        raise ValueError(
            f"Two or more open presentations are named '{same_name[0].Name}': "
            f"{[p.FullName for p in same_name]}. Pass the full path as filename to choose one."
        )

    open_list = [p.Name for p in presos]
    raise ValueError(f"'{filename}' is not open in PowerPoint. Open files: {open_list}")


def describe_error(e: Exception) -> str:
    """Turn a COM / pywin32 exception into a concise, actionable error message."""
    raw = str(e)
    if isinstance(e, AttributeError) and raw.startswith("<unknown>."):
        return f"{_BUSY_MSG} (PowerPoint did not answer: {raw})"
    args = getattr(e, "args", ())
    if type(e).__name__ != "com_error" or not args:
        return raw
    hr = args[0]
    excepinfo = args[2] if len(args) > 2 and isinstance(args[2], tuple) else None
    scode = excepinfo[5] if excepinfo and len(excepinfo) > 5 else None
    desc = (excepinfo[2] or "").strip() if excepinfo and len(excepinfo) > 2 else ""
    if hr in _BUSY_HRESULTS or scode in _BUSY_HRESULTS:
        return _BUSY_MSG
    if hr in _GONE_HRESULTS or scode in _GONE_HRESULTS:
        return "PowerPoint closed or restarted during the call. Open the presentation in PowerPoint and try again."
    if desc:
        return f"PowerPoint error: {desc}"
    return raw
