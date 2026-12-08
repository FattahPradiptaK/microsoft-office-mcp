"""
Tools package for PowerPoint MCP Server.
Organizes tools into logical modules for better maintainability.
"""

from .presentation_tools import register_presentation_tools
from .content_tools import register_content_tools
from .structural_tools import register_structural_tools
from .professional_tools import register_professional_tools
from .template_tools import register_template_tools
from .hyperlink_tools import register_hyperlink_tools
from .chart_tools import register_chart_tools
from .connector_tools import register_connector_tools
from .master_tools import register_master_tools
from .transition_tools import register_transition_tools
from .live_read_tools import register_live_read_tools
from .live_edit_tools import register_live_edit_tools
from .live_format_tools import register_live_format_tools
from .live_export_tools import register_live_export_tools
from .screen_capture_tools import register_screen_capture_tools
from .live_builder_tools import register_live_builder_tools

__all__ = [
    "register_presentation_tools",
    "register_content_tools",
    "register_structural_tools",
    "register_professional_tools",
    "register_template_tools",
    "register_hyperlink_tools",
    "register_chart_tools",
    "register_connector_tools",
    "register_master_tools",
    "register_transition_tools",
    "register_live_read_tools",
    "register_live_edit_tools",
    "register_live_format_tools",
    "register_live_export_tools",
    "register_screen_capture_tools",
    "register_live_builder_tools",
]