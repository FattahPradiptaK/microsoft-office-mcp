"""
Portable Streamable-HTTP proxy for mcp-excel.exe (Stdio -> http://127.0.0.1:8765/mcp).
Auto-discovers mcp-excel.exe relative to the repository root (x64 or arm64).
"""
import glob
import os
from pathlib import Path

from fastmcp import FastMCP
from fastmcp.client.transports import StdioTransport

try:
    from fastmcp.server import create_proxy
except ImportError:
    create_proxy = FastMCP.as_proxy


def find_excel_exe() -> str:
    repo_root = Path(__file__).resolve().parent.parent
    matches = glob.glob(
        str(repo_root / "servers" / "excel-mcp" / "node_modules" / "@sbroenne" / "**" / "mcp-excel.exe"),
        recursive=True,
    )
    if not matches:
        raise FileNotFoundError(
            f"mcp-excel.exe not found under {repo_root / 'servers' / 'excel-mcp'}. Run install.ps1 first."
        )
    return matches[0]


if __name__ == "__main__":
    port = int(os.environ.get("EXCEL_MCP_PORT", "8765"))
    excel_exe = find_excel_exe()
    transport = StdioTransport(command=excel_exe, args=[])
    proxy = create_proxy(transport, name="excel-live-http-proxy")
    proxy.run(transport="streamable-http", host="127.0.0.1", port=port, path="/mcp")
