"""
SolidWorks MCP Server
---------------------
Main MCP server entry point with all tools.

Version: 4.0.0 (Fixed for SolidWorks 2025)
Author: Samsaam Ali Baig

Fixes v4.0.0:
- execute_python now captures stdout/stderr
- FeatureExtrusion2 with correct 23 params for SW 2025
- list_features: property access instead of method calls
- extrude_sketch: proper sketch close + select before extrude
- cut_extrude: proper sketch handling
- NEW: close_sketch tool
- NEW: get_sketch_status tool for diagnostics
"""

import base64
import io
import sys
import json
import logging
import traceback
from typing import Dict
from pathlib import Path

# MCP imports
from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import ImageContent, Tool, TextContent

# Local imports
from .automation import SolidWorksAutomation
from .automation.editing import VIEWS
from .constants import SwErrors
from .config import get_config, save_config
from .utils import get_solidworks_info, set_default_unit

# Configure logging
config = get_config()
LOG_FILE = Path(__file__).parent / config.log_file

logging.basicConfig(
    level=config.get_log_level_int(),
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler(LOG_FILE, encoding='utf-8')]
)
logger = logging.getLogger("SolidWorksMCP")

# ============================================================================
# Global Instances
# ============================================================================

sw_automation = SolidWorksAutomation()
server = Server("solidworks-mcp-server")


# ============================================================================
# Tool Definitions
# ============================================================================

# Tools that take an optional "document". Reading tools look at it where it is;
# editing tools make it the active document first.
READ_TOOLS = {
    "get_document_info", "list_features", "get_sketch_status", "find_edges",
    "find_faces", "get_dimensions", "list_components", "check_model",
    "save_document", "close_document", "measure", "export",
}
EDIT_TOOLS = {
    "create_sketch", "create_sketch_on_face", "draw_line", "draw_circle",
    "draw_rectangle", "draw_arc", "draw_polygon", "close_sketch",
    "extrude_sketch", "cut_extrude", "fillet_edges", "chamfer_edges",
    "set_dimensions", "undo", "screenshot", "rebuild",
}

UNIT = {"type": "string", "description": "Unit (mm, cm, m, inch); default from set_units"}
AT = {f"at_{a}": {"type": "number", "description": f"Lies entirely at this {a.upper()}"}
      for a in "xyz"}
FIND_COMMON = {
    "radius": {"type": "number"},
    "diameter": {"type": "number"},
    **AT,
    "near": {"type": "array", "items": {"type": "number"}, "minItems": 3, "maxItems": 3,
             "description": "[x, y, z]: sort nearest first"},
    "limit": {"type": "integer", "default": 50},
    "unit": UNIT,
}


@server.list_tools()
async def list_tools() -> list[Tool]:
    """List all available SolidWorks tools"""
    tools = _tool_definitions()
    for tool in tools:
        if tool.name in READ_TOOLS | EDIT_TOOLS:
            tool.inputSchema["properties"]["document"] = {
                "type": "string",
                "description": "Open document to work on, by file name or path, including "
                               "parts loaded by an assembly (default: the active document)"
                               + ("; it becomes the active document"
                                  if tool.name in EDIT_TOOLS else "")}
    return tools


def _tool_definitions() -> list[Tool]:
    return [
        # Connection Tools
        Tool(
            name="connect_solidworks",
            description="Connect to SolidWorks. Launches if not running.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="get_solidworks_info",
            description="Get SolidWorks installation information.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Document Tools
        Tool(
            name="create_new_part",
            description="Create a new part document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="create_new_assembly",
            description="Create a new assembly document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="open_document",
            description="Open an existing SolidWorks document.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Path to file"}
                },
                "required": ["filepath"]
            }
        ),
        Tool(
            name="save_document",
            description="Save a document.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Path to save (optional for Save As)"}
                },
                "required": []
            }
        ),
        Tool(
            name="close_document",
            description="Close a document. Refuses if changes would be lost, unless save or discard is set.",
            inputSchema={
                "type": "object",
                "properties": {
                    "save": {"type": "boolean", "default": False, "description": "Save before closing"},
                    "discard": {"type": "boolean", "default": False, "description": "Close and lose unsaved changes"}
                },
                "required": []
            }
        ),
        Tool(
            name="get_document_info",
            description="Get information about the active document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="list_open_documents",
            description="List all open documents.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Sketch Tools
        Tool(
            name="create_sketch",
            description="Create a new sketch on a plane.",
            inputSchema={
                "type": "object",
                "properties": {
                    "plane": {
                        "type": "string",
                        "enum": ["Front", "Top", "Right"],
                        "default": "Front",
                        "description": "Plane to sketch on"
                    }
                },
                "required": []
            }
        ),
        Tool(
            name="create_sketch_on_face",
            description="Create a new sketch on a flat body face, given by ID or by a point on it.",
            inputSchema={
                "type": "object",
                "properties": {
                    "face": {"type": "string", "description": "Face ID from find_faces (instead of x, y, z)"},
                    "x": {"type": "number", "default": 0, "description": "X coordinate on the face"},
                    "y": {"type": "number", "default": 0, "description": "Y coordinate on the face"},
                    "z": {"type": "number", "default": 0, "description": "Z coordinate on the face"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_line",
            description="Draw a line in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x1": {"type": "number", "default": 0, "description": "Start X"},
                    "y1": {"type": "number", "default": 0, "description": "Start Y"},
                    "x2": {"type": "number", "default": 100, "description": "End X"},
                    "y2": {"type": "number", "default": 0, "description": "End Y"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_circle",
            description="Draw a circle in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x": {"type": "number", "default": 0, "description": "Center X"},
                    "y": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_rectangle",
            description="Draw a rectangle in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x1": {"type": "number", "default": -50, "description": "First corner X"},
                    "y1": {"type": "number", "default": -25, "description": "First corner Y"},
                    "x2": {"type": "number", "default": 50, "description": "Second corner X"},
                    "y2": {"type": "number", "default": 25, "description": "Second corner Y"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_arc",
            description="Draw an arc by center and angles.",
            inputSchema={
                "type": "object",
                "properties": {
                    "cx": {"type": "number", "default": 0, "description": "Center X"},
                    "cy": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "start_angle": {"type": "number", "default": 0, "description": "Start angle (degrees)"},
                    "end_angle": {"type": "number", "default": 90, "description": "End angle (degrees)"},
                    "unit": {"type": "string", "description": "Unit for radius"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_polygon",
            description="Draw a regular polygon.",
            inputSchema={
                "type": "object",
                "properties": {
                    "cx": {"type": "number", "default": 0, "description": "Center X"},
                    "cy": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "sides": {"type": "integer", "default": 6, "description": "Number of sides (3-100)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        
        # Feature Tools
        Tool(
            name="extrude_sketch",
            description="Extrude a sketch (Boss-Extrude). Closes the sketch if open. Reports the new feature and the volume change.",
            inputSchema={
                "type": "object",
                "properties": {
                    "depth": {"type": "number", "default": 10, "description": "Extrusion depth"},
                    "both_directions": {"type": "boolean", "default": False, "description": "Extrude in both directions"},
                    "sketch": {"type": "string", "description": "Sketch to use, by name (default: the open sketch, else the last one if unused)"},
                    "reverse": {"type": "boolean", "default": False, "description": "Go the other way"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="cut_extrude",
            description="Cut material with a sketch. Closes the sketch if open. Reports the new feature and the volume change.",
            inputSchema={
                "type": "object",
                "properties": {
                    "depth": {"type": "number", "default": 10, "description": "Cut depth"},
                    "through_all": {"type": "boolean", "default": False, "description": "Cut through all"},
                    "both_directions": {"type": "boolean", "default": False, "description": "Cut both directions"},
                    "sketch": {"type": "string", "description": "Sketch to use, by name (default: the open sketch, else the last one if unused)"},
                    "reverse": {"type": "boolean", "default": False, "description": "Go the other way"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="fillet_edges",
            description="Fillet edges.",
            inputSchema={
                "type": "object",
                "properties": {
                    "edges": {"type": "array", "items": {"type": "string"}, "description": "IDs from find_edges, or face IDs for all edges of a face (default: what is selected in SolidWorks)"},
                    "radius": {"type": "number", "default": 2, "description": "Fillet radius"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="chamfer_edges",
            description="Chamfer edges.",
            inputSchema={
                "type": "object",
                "properties": {
                    "edges": {"type": "array", "items": {"type": "string"}, "description": "IDs from find_edges (default: what is selected in SolidWorks)"},
                    "distance": {"type": "number", "default": 2, "description": "Chamfer distance"},
                    "angle": {"type": "number", "default": 45, "description": "Chamfer angle (degrees)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="list_features",
            description="List all features in the model.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Inspection and Editing Tools
        Tool(
            name="find_edges",
            description="Find edges of a part by shape, direction, size and position. Returns IDs for "
                        "fillet_edges and chamfer_edges. IDs stay valid while the model is edited.",
            inputSchema={
                "type": "object",
                "properties": {
                    "type": {"type": "string", "enum": ["line", "circle", "other"], "description": "circle includes arcs"},
                    "direction": {"type": "string", "enum": ["x", "y", "z"], "description": "Lines parallel to this axis, or circles around it"},
                    "min_length": {"type": "number"},
                    "max_length": {"type": "number"},
                    "face": {"type": "string", "description": "Only edges of this face ID"},
                    **FIND_COMMON
                },
                "required": []
            }
        ),
        Tool(
            name="find_faces",
            description="Find faces of a part by shape, direction, size and position. Returns IDs for "
                        "create_sketch_on_face, find_edges and fillet_edges. A hole may be split into two faces.",
            inputSchema={
                "type": "object",
                "properties": {
                    "type": {"type": "string", "enum": ["plane", "hole", "cylinder", "other"], "description": "hole = inside of a cylinder, cylinder = outside"},
                    "facing": {"type": "string", "enum": ["x", "-x", "y", "-y", "z", "-z"], "description": "Planes whose outward normal points this way"},
                    "axis": {"type": "string", "enum": ["x", "y", "z"], "description": "Holes and cylinders along this axis"},
                    **FIND_COMMON
                },
                "required": []
            }
        ),
        Tool(
            name="get_dimensions",
            description="List a model's dimensions and current values, e.g. D1@Sketch1. In an assembly these are the mate dimensions.",
            inputSchema={
                "type": "object",
                "properties": {
                    "contains": {"type": "string", "description": "Only names containing this, e.g. a feature name"},
                    "unit": UNIT
                },
                "required": []
            }
        ),
        Tool(
            name="set_dimensions",
            description="Change one or more dimensions in the active configuration and rebuild once. "
                        "If anything fails, the old values are put back.",
            inputSchema={
                "type": "object",
                "properties": {
                    "changes": {
                        "type": "array",
                        "minItems": 1,
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string", "description": "From get_dimensions, e.g. D1@Boss-Extrude1"},
                                "value": {"type": "number", "description": "New value (angles in degrees)"}
                            },
                            "required": ["name", "value"]
                        }
                    },
                    "unit": UNIT,
                    "keep_on_error": {"type": "boolean", "default": False, "description": "Keep the new values even if the rebuild fails"}
                },
                "required": ["changes"]
            }
        ),
        Tool(
            name="screenshot",
            description="Picture of the model. The view in SolidWorks is put back afterwards.",
            inputSchema={
                "type": "object",
                "properties": {
                    "view": {"type": "string", "enum": ["current", *VIEWS], "default": "current", "description": "Any view but current is zoomed to fit"},
                    "width": {"type": "integer", "default": 1000},
                    "height": {"type": "integer", "default": 700}
                },
                "required": []
            }
        ),
        Tool(
            name="list_components",
            description="Assembly tree with quantities, file paths and suppressed state.",
            inputSchema={
                "type": "object",
                "properties": {
                    "contains": {"type": "string", "description": "Only component names containing this"}
                },
                "required": []
            }
        ),
        Tool(
            name="check_model",
            description="Rebuild errors, whether a rebuild is due, size, volume, mass, material and "
                        "unsaved changes. Changes nothing.",
            inputSchema={"type": "object", "properties": {"unit": UNIT}, "required": []}
        ),
        Tool(
            name="undo",
            description="Undo the last steps in SolidWorks and report what changed. The undo list is shared "
                        "with the user, so it can also undo their own edits.",
            inputSchema={
                "type": "object",
                "properties": {
                    "steps": {"type": "integer", "default": 1, "minimum": 1, "maximum": 20}
                },
                "required": []
            }
        ),
        
        Tool(
            name="rebuild",
            description="Rebuild a document and report errors and any change in size. Rebuild an assembly "
                        "after editing its parts, or its layout stays out of date.",
            inputSchema={
                "type": "object",
                "properties": {
                    "force": {"type": "boolean", "default": False, "description": "Rebuild every feature, even if up to date"},
                    "unit": UNIT
                },
                "required": []
            }
        ),
        Tool(
            name="set_material",
            description="Set the material of one or more open parts, or look up material names with search. "
                        "Sets the configurations in use. Nothing changes if any name is wrong. Does not save.",
            inputSchema={
                "type": "object",
                "properties": {
                    "assignments": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "material": {"type": "string", "description": "Exact material name, e.g. 6061 Alloy"},
                                "parts": {"type": "array", "minItems": 1, "items": {"type": "string"}, "description": "Open parts, by file name"}
                            },
                            "required": ["material", "parts"]
                        }
                    },
                    "search": {"type": "string", "description": "List materials matching these words, instead of setting any"},
                    "all_configurations": {"type": "boolean", "default": False},
                    "include_toolbox": {"type": "boolean", "default": False, "description": "Allow shared Toolbox library parts to be changed"}
                },
                "required": []
            }
        ),
        Tool(
            name="measure",
            description="Clearance between two components of an assembly, distance and angle between two faces "
                        "or edges, or the size of one face or edge.",
            inputSchema={
                "type": "object",
                "properties": {
                    "items": {
                        "type": "array", "minItems": 1, "maxItems": 2, "items": {"type": "string"},
                        "description": "In a part: IDs such as F1. In an assembly: a component such as "
                                       "Plate-1 or Sub-1/Plate-1, or a face or edge on one, such as Plate-1:F1"
                    },
                    "unit": UNIT
                },
                "required": ["items"]
            }
        ),
        Tool(
            name="export",
            description="Export a part or assembly as STEP or STL (mm), or a flat face of a part with its holes "
                        "as DXF, chosen by the file extension.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Full path ending in .step, .stp, .stl or .dxf"},
                    "face": {"type": "string", "description": "DXF: face ID from find_faces (default: the largest flat face)"},
                    "quality": {"type": "string", "enum": ["coarse", "fine"], "description": "STL (default: the user's setting)"},
                    "overwrite": {"type": "boolean", "default": False},
                    "unit": UNIT
                },
                "required": ["filepath"]
            }
        ),
        
        # Sketch Management Tools
        Tool(
            name="close_sketch",
            description="Close/exit the active sketch. Call this before extrude if sketch is still open.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="get_sketch_status",
            description="Get diagnostic info: active sketch state, sketch count, sketch names in feature tree.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Utility Tools
        Tool(
            name="set_units",
            description="Set default unit for dimensions.",
            inputSchema={
                "type": "object",
                "properties": {
                    "unit": {
                        "type": "string",
                        "enum": ["mm", "inch", "m", "cm"],
                        "description": "Default unit"
                    }
                },
                "required": ["unit"]
            }
        ),
        Tool(
            name="execute_python",
            description="Execute custom Python code with stdout capture. Access 'sw' (app), 'doc' (active document). Use print() for debug output.",
            inputSchema={
                "type": "object",
                "properties": {
                    "code": {"type": "string", "description": "Python code to execute"}
                },
                "required": ["code"]
            }
        ),
    ]


# ============================================================================
# Result Formatter
# ============================================================================

def _compact_json(data) -> str:
    """JSON with one line per field, and one line per item in a list of objects"""
    if not isinstance(data, dict):
        return json.dumps(data)
    fields = []
    for key, value in data.items():
        if isinstance(value, list) and value and isinstance(value[0], dict):
            text = "[\n    " + ",\n    ".join(json.dumps(v) for v in value) + "\n  ]"
        else:
            text = json.dumps(value)
        fields.append(f"  {json.dumps(key)}: {text}")
    return "{\n" + ",\n".join(fields) + "\n}"


def format_result(r: Dict) -> str:
    """Format result dictionary as readable text"""
    status = "SUCCESS" if r["success"] else "ERROR"
    lines = [f"[{status}] {r['message']}"]
    
    if not r["success"]:
        lines.append(f"Error Code: {r['error_code']} ({r['error_name']})")
    
    if r.get("data"):
        lines.append("Details: " + _compact_json(r["data"]))
    
    return "\n".join(lines)


# ============================================================================
# Tool Handlers
# ============================================================================

@server.call_tool()
async def call_tool(name: str, arguments: dict) -> list[TextContent | ImageContent]:
    """Handle MCP tool calls"""
    try:
        logger.info(f"Tool: {name}, Args: {arguments}")
        
        result = None
        document = arguments.get("document")
        if document and name in READ_TOOLS | EDIT_TOOLS:
            result = sw_automation.use_document(document, activate=name in EDIT_TOOLS)
        
        # Connection Tools
        if result is not None:
            pass  # the requested document is not available
        
        elif name == "connect_solidworks":
            result = sw_automation.connect()
        
        elif name == "get_solidworks_info":
            info = get_solidworks_info()
            result = {
                "success": info["found"],
                "message": f"SolidWorks {'found' if info['found'] else 'not found'}",
                "error_code": 0 if info["found"] else 105,
                "error_name": "swSuccess" if info["found"] else "swSolidWorksNotFound",
                "data": info
            }
        
        # Document Tools
        elif name == "create_new_part":
            result = sw_automation.create_new_part()
        
        elif name == "create_new_assembly":
            result = sw_automation.create_new_assembly()
        
        elif name == "open_document":
            result = sw_automation.open_document(arguments.get("filepath", ""))
        
        elif name == "save_document":
            result = sw_automation.save_document(arguments.get("filepath"))
        
        elif name == "close_document":
            result = sw_automation.close_document(
                arguments.get("save", False),
                arguments.get("discard", False)
            )
        
        elif name == "get_document_info":
            result = sw_automation.get_document_info()
        
        elif name == "list_open_documents":
            result = sw_automation.list_open_documents()
        
        # Sketch Tools
        elif name == "create_sketch":
            result = sw_automation.create_sketch(arguments.get("plane", "Front"))
        
        elif name == "create_sketch_on_face":
            result = sw_automation.create_sketch_on_face(
                arguments.get("x", 0),
                arguments.get("y", 0),
                arguments.get("z", 0),
                arguments.get("unit"),
                arguments.get("face")
            )
        
        elif name == "draw_line":
            result = sw_automation.draw_line(
                arguments.get("x1", 0),
                arguments.get("y1", 0),
                arguments.get("x2", 100),
                arguments.get("y2", 0),
                arguments.get("unit")
            )
        
        elif name == "draw_circle":
            result = sw_automation.draw_circle(
                arguments.get("x", 0),
                arguments.get("y", 0),
                arguments.get("radius", 25),
                arguments.get("unit")
            )
        
        elif name == "draw_rectangle":
            result = sw_automation.draw_rectangle(
                arguments.get("x1", -50),
                arguments.get("y1", -25),
                arguments.get("x2", 50),
                arguments.get("y2", 25),
                arguments.get("unit")
            )
        
        elif name == "draw_arc":
            result = sw_automation.draw_arc_center(
                arguments.get("cx", 0),
                arguments.get("cy", 0),
                arguments.get("radius", 25),
                arguments.get("start_angle", 0),
                arguments.get("end_angle", 90),
                arguments.get("unit")
            )
        
        elif name == "draw_polygon":
            result = sw_automation.draw_polygon(
                arguments.get("cx", 0),
                arguments.get("cy", 0),
                arguments.get("radius", 25),
                arguments.get("sides", 6),
                arguments.get("unit")
            )
        
        # Feature Tools
        elif name == "extrude_sketch":
            result = sw_automation.extrude_sketch(
                arguments.get("depth", 10),
                arguments.get("both_directions", False),
                arguments.get("unit"),
                arguments.get("sketch"),
                arguments.get("reverse", False)
            )
        
        elif name == "cut_extrude":
            result = sw_automation.cut_extrude(
                arguments.get("depth", 10),
                arguments.get("through_all", False),
                arguments.get("both_directions", False),
                arguments.get("unit"),
                arguments.get("sketch"),
                arguments.get("reverse", False)
            )
        
        elif name == "fillet_edges":
            result = sw_automation.fillet_edges(
                arguments.get("radius", 2),
                arguments.get("unit"),
                arguments.get("edges")
            )
        
        elif name == "chamfer_edges":
            result = sw_automation.chamfer_edges(
                arguments.get("distance", 2),
                arguments.get("angle", 45),
                arguments.get("unit"),
                arguments.get("edges")
            )
        
        elif name == "list_features":
            result = _list_features_fixed()
        
        # Inspection and Editing Tools
        elif name == "find_edges":
            result = sw_automation.find_edges(arguments)
        
        elif name == "find_faces":
            result = sw_automation.find_faces(arguments)
        
        elif name == "get_dimensions":
            result = sw_automation.get_dimensions(
                arguments.get("contains"), arguments.get("unit"))
        
        elif name == "set_dimensions":
            result = sw_automation.set_dimensions(
                arguments.get("changes") or [],
                arguments.get("unit"),
                arguments.get("keep_on_error", False)
            )
        
        elif name == "screenshot":
            result = sw_automation.screenshot(
                arguments.get("view", "current"),
                arguments.get("width", 1000),
                arguments.get("height", 700)
            )
        
        elif name == "list_components":
            result = sw_automation.list_components(arguments.get("contains"))
        
        elif name == "check_model":
            result = sw_automation.check_model(arguments.get("unit"))
        
        elif name == "undo":
            result = sw_automation.undo(arguments.get("steps", 1))
        
        elif name == "rebuild":
            result = sw_automation.rebuild(
                arguments.get("force", False), arguments.get("unit"))
        
        elif name == "set_material":
            result = sw_automation.set_material(
                arguments.get("assignments"),
                arguments.get("search"),
                arguments.get("all_configurations", False),
                arguments.get("include_toolbox", False)
            )
        
        elif name == "measure":
            result = sw_automation.measure(
                arguments.get("items") or [], arguments.get("unit"))
        
        elif name == "export":
            result = sw_automation.export(
                arguments.get("filepath", ""),
                arguments.get("face"),
                arguments.get("overwrite", False),
                arguments.get("quality"),
                arguments.get("unit")
            )
        
        # Sketch Management Tools
        elif name == "close_sketch":
            result = _close_sketch_handler()
        
        elif name == "get_sketch_status":
            result = _get_sketch_status_handler()
        
        # Utility Tools
        elif name == "set_units":
            unit = arguments.get("unit", "mm")
            set_default_unit(unit)
            sw_automation._units.default_unit = unit
            result = {
                "success": True,
                "message": f"Default unit set to: {unit}",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"unit": unit}
            }
        
        elif name == "execute_python":
            code = arguments.get("code", "")
            if not code:
                result = sw_automation._result(False, "Code is required", SwErrors.swInvalidInput)
            else:
                result = _execute_python_fixed(code)
        
        else:
            result = sw_automation._result(False, f"Unknown tool: {name}", SwErrors.swUnknownError)
        
        logger.info(f"Result: success={result['success']}")
        content = [TextContent(type="text", text=format_result(result))]
        if result.get("image_png"):
            content.append(ImageContent(
                type="image", mimeType="image/png",
                data=base64.b64encode(result["image_png"]).decode("ascii")))
        return content
        
    except Exception as e:
        logger.error(f"Tool error: {e}\n{traceback.format_exc()}")
        return [TextContent(type="text", text=f"[ERROR] {e}")]
    
    finally:
        sw_automation._target_doc = None


# ============================================================================
# FIXED: Execute Python with stdout capture
# ============================================================================

def _execute_python_fixed(code: str) -> Dict:
    """
    Execute custom Python code with access to SolidWorks.
    FIXED: Now captures stdout, stderr, and 'result' variable.
    """
    try:
        if not sw_automation.is_connected:
            r = sw_automation.connect()
            if not r["success"]:
                return r
        
        import win32com.client
        import pythoncom
        import math
        import os as os_module
        
        # Prepare execution context with many useful objects
        exec_globals = {
            # SolidWorks objects
            'sw': sw_automation.app,
            'doc': sw_automation.app.ActiveDoc if sw_automation.app else None,
            'automation': sw_automation,
            
            # COM libraries
            'win32com': win32com,
            'pythoncom': pythoncom,
            
            # Standard libraries
            'math': math,
            'os': os_module,
            'json': json,
            
            # Result placeholder
            'result': None,
        }
        
        # Capture stdout and stderr
        old_stdout = sys.stdout
        old_stderr = sys.stderr
        captured_stdout = io.StringIO()
        captured_stderr = io.StringIO()
        
        try:
            sys.stdout = captured_stdout
            sys.stderr = captured_stderr
            
            # Execute the code
            exec(code, exec_globals)
            
        finally:
            # Always restore stdout/stderr
            sys.stdout = old_stdout
            sys.stderr = old_stderr
        
        # Get captured output
        stdout_text = captured_stdout.getvalue()
        stderr_text = captured_stderr.getvalue()
        result_val = exec_globals.get('result')
        
        # Build response message
        message_parts = []
        
        if stdout_text:
            message_parts.append(f"=== Output ===\n{stdout_text.rstrip()}")
        
        if stderr_text:
            message_parts.append(f"=== Stderr ===\n{stderr_text.rstrip()}")
        
        if result_val is not None:
            message_parts.append(f"=== Result ===\n{result_val}")
        
        if not message_parts:
            message_parts.append("Code executed successfully (no output)")
        
        return {
            "success": True,
            "message": "\n\n".join(message_parts),
            "error_code": 0,
            "error_name": "swSuccess"
        }
        
    except SyntaxError as e:
        return {
            "success": False,
            "message": f"Syntax error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"error_type": "SyntaxError", "details": str(e)}
        }
        
    except Exception as e:
        tb = traceback.format_exc()
        return {
            "success": False,
            "message": f"Execution error: {e}\n\nTraceback:\n{tb}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {
                "error_type": type(e).__name__,
                "error_message": str(e),
                "traceback": tb
            }
        }


# ============================================================================
# FIXED: list_features
# ============================================================================

def _list_features_fixed() -> Dict:
    """
    List all features in the active document.
    FIXED v4.1: Property access for SW 2025 (FirstFeature, GetNextFeature, GetTypeName2).
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        features = []
        
        com_get = sw_automation._com_get
        feat = com_get(doc, "FirstFeature")
        
        while feat is not None:
            try:
                name = ""
                feat_type = ""
                suppressed = False
                
                try:
                    name = feat.Name
                except:
                    name = "<unknown>"
                
                # FIXED: GetTypeName2 is a property in SW 2025 COM
                try:
                    feat_type = com_get(feat, "GetTypeName2")
                except:
                    try:
                        feat_type = com_get(feat, "GetTypeName")
                    except:
                        feat_type = "<unknown>"
                
                try:
                    suppressed = com_get(feat, "IsSuppressed")
                except:
                    suppressed = False
                
                features.append({
                    "name": name,
                    "type": feat_type,
                    "suppressed": bool(suppressed)
                })
                
            except Exception as e:
                features.append({
                    "name": "<error>",
                    "type": str(e),
                    "suppressed": False
                })
            
            # FIXED: GetNextFeature is a property in SW 2025 COM
            try:
                feat = com_get(feat, "GetNextFeature")
            except:
                break
        
        return {
            "success": True,
            "message": f"{len(features)} features found",
            "error_code": 0,
            "error_name": "swSuccess",
            "data": {"features": features, "count": len(features)}
        }
        
    except Exception as e:
        logger.error(f"List features error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {}
        }

# ============================================================================
# NEW: close_sketch handler
# ============================================================================

def _close_sketch_handler() -> Dict:
    """
    Close the active sketch if one is open.
    Returns sketch status info.
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        # Check if sketch is active
        had_active = False
        try:
            active_sketch = doc.SketchManager.ActiveSketch
            had_active = active_sketch is not None
        except:
            pass
        
        if had_active:
            try:
                doc.SketchManager.InsertSketch(True)
            except:
                try:
                    doc.InsertSketch2(True)
                except:
                    pass
            
            return {
                "success": True,
                "message": "Sketch closed successfully",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"had_active_sketch": True, "action": "closed"}
            }
        else:
            return {
                "success": True,
                "message": "No active sketch to close",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"had_active_sketch": False, "action": "none"}
            }
        
    except Exception as e:
        logger.error(f"Close sketch error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"traceback": traceback.format_exc()}
        }


# ============================================================================
# NEW: get_sketch_status handler
# ============================================================================

def _get_sketch_status_handler() -> Dict:
    """
    Get diagnostic info about the current sketch state.
    Useful for debugging sketch/extrude issues.
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        info = {
            "has_active_sketch": False,
            "active_sketch_name": None,
            "sketch_count": 0,
            "sketch_names": [],
            "feature_count": 0,
            "extrusion_count": 0,
        }
        
        # Check active sketch
        try:
            active_sketch = doc.SketchManager.ActiveSketch
            if active_sketch is not None:
                info["has_active_sketch"] = True
                try:
                    info["active_sketch_name"] = active_sketch.Name
                except:
                    info["active_sketch_name"] = "<unknown>"
        except:
            pass
        
        # Walk feature tree (using PROPERTIES not methods)
        try:
            feat = doc.FirstFeature
            while feat is not None:
                try:
                    feat_type = feat.GetTypeName2
                    info["feature_count"] += 1
                    
                    if feat_type == "ProfileFeature":
                        info["sketch_count"] += 1
                        info["sketch_names"].append(feat.Name)
                    # GetTypeName2 can report "ICE" for both bosses and cuts
                    elif feat_type == "Extrusion" or (
                            feat_type == "ICE" and feat.GetTypeName == "Boss"):
                        info["extrusion_count"] += 1
                except:
                    pass
                try:
                    feat = feat.GetNextFeature
                except:
                    break
        except:
            pass
        
        # Build readable message
        status = "OPEN" if info["has_active_sketch"] else "CLOSED"
        msg = (f"Sketch status: {status}. "
               f"Sketches: {info['sketch_count']} {info['sketch_names']}. "
               f"Extrusions: {info['extrusion_count']}. "
               f"Total features: {info['feature_count']}")
        
        return {
            "success": True,
            "message": msg,
            "error_code": 0,
            "error_name": "swSuccess",
            "data": info
        }
        
    except Exception as e:
        logger.error(f"Sketch status error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"traceback": traceback.format_exc()}
        }


# ============================================================================
# Main Entry Point
# ============================================================================

async def main():
    """Main entry point for MCP server"""
    logger.info("Starting SolidWorks MCP Server v4.0.0 (Fixed)...")
    logger.info(f"Log file: {LOG_FILE}")
    
    async with stdio_server() as (read_stream, write_stream):
        await server.run(read_stream, write_stream, server.create_initialization_options())


def run():
    """Run the server"""
    import asyncio
    asyncio.run(main())


if __name__ == "__main__":
    run()
