#!/usr/bin/env python3
"""
AutoCAD MCP Server - Python MCP server for programmatic control of AutoCAD
via Windows COM automation (pywin32 / win32com.client).

Provides MCP tools to inspect drawings, create entities (lines, circles,
rectangles, arcs, text), manage layers, and delete/modify entities.

Designed for Claude Desktop (and other MCP clients) on Windows with AutoCAD
installed (any version 2000+ with COM support).

GitHub: https://github.com/<your-username>/autocad-mcp
"""

import asyncio
import json
import math
import time
from typing import Any, Dict, List, Tuple

import win32com.client
import pythoncom
from win32com.client import constants

import mcp.server.stdio
import mcp.types as types
from mcp.server import NotificationOptions, Server
from mcp.server.models import InitializationOptions


class AutoCADCOMServer:
    def __init__(self):
        self.server = Server("autocad-com-mcp")
        self.acad_app = None
        self.doc = None
        self.connected = False

        # AutoCAD Color Index (ACI) mappings
        self.color_map = {
            "red": 1,
            "yellow": 2,
            "green": 3,
            "cyan": 4,
            "blue": 5,
            "magenta": 6,
            "white": 7,
            "gray": 8,
            "light_gray": 9,
            "black": 250,
            "bylayer": 256,
            "byblock": 0,
        }

        # Layer definitions for different structure types
        self.layer_definitions = {
            "walls": {"name": "WALLS", "color": "white", "description": "Building walls and partitions"},
            "doors": {"name": "DOORS", "color": "green", "description": "Door openings and frames"},
            "windows": {"name": "WINDOWS", "color": "cyan", "description": "Window openings and frames"},
            "furniture": {"name": "FURNITURE", "color": "yellow", "description": "Furniture and fixtures"},
            "electrical": {"name": "ELECTRICAL", "color": "red", "description": "Electrical fixtures and outlets"},
            "plumbing": {"name": "PLUMBING", "color": "blue", "description": "Plumbing fixtures and pipes"},
            "hvac": {"name": "HVAC", "color": "magenta", "description": "HVAC ducts and equipment"},
            "structure": {"name": "STRUCTURE", "color": "gray", "description": "Structural elements"},
            "annotation": {"name": "ANNOTATION", "color": "white", "description": "Text and dimensions"},
            "site": {"name": "SITE", "color": "green", "description": "Site elements and landscaping"},
            "utilities": {"name": "UTILITIES", "color": "red", "description": "Utility lines and equipment"},
        }

    # ------------------------------------------------------------------
    # COM helpers
    # ------------------------------------------------------------------
    def create_variant_point(self, x: float, y: float, z: float = 0.0) -> object:
        """Create a VARIANT point for AutoCAD COM calls."""
        return win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x), float(y), float(z)]
        )

    def create_variant_array(self, flat_coords: List[float]) -> object:
        """Create a VARIANT array of doubles for AutoCAD COM calls."""
        return win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(c) for c in flat_coords]
        )

    def safe_operation(self, operation_func, delay: float = 1.0):
        """Execute a COM operation with a small delay to avoid timeouts."""
        try:
            result = operation_func()
            time.sleep(delay)
            return result
        except Exception:
            time.sleep(delay)
            return None

    def get_color_index(self, color: str) -> int:
        """Convert a color name to an AutoCAD Color Index (ACI) integer."""
        if isinstance(color, int):
            return color
        color_lower = str(color).lower()
        return self.color_map.get(color_lower, 7)  # default to white

    def set_entity_color(self, entity, color) -> None:
        """Best-effort set color on an AutoCAD entity."""
        try:
            entity.Color = self.get_color_index(color)
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Connection management
    # ------------------------------------------------------------------
    def connect_to_autocad(self) -> bool:
        """Connect to a running AutoCAD instance, or start a new one."""
        try:
            self.acad_app = win32com.client.GetActiveObject("AutoCAD.Application")
            self.acad_app.Visible = True
            self.doc = self.acad_app.ActiveDocument
            if self.doc:
                _ = str(self.doc.Name)  # quick liveness test
                self.connected = True
                self.ensure_structure_layers()
                return True
        except Exception:
            pass

        try:
            self.acad_app = win32com.client.Dispatch("AutoCAD.Application")
            self.acad_app.Visible = True
            time.sleep(2)
            self.doc = self.acad_app.Documents.Add()
            self.connected = True
            self.ensure_structure_layers()
            return True
        except Exception:
            return False

    def ensure_connection(self) -> bool:
        """Ensure we have a live connection to AutoCAD."""
        if not self.connected:
            return self.connect_to_autocad()
        try:
            _ = str(self.doc.Name)
            return True
        except Exception:
            self.connected = False
            return self.connect_to_autocad()

    # ------------------------------------------------------------------
    # Layers
    # ------------------------------------------------------------------
    def create_or_get_layer(self, layer_name: str, color: str = "white", description: str = "") -> bool:
        """Create a layer if it does not exist, otherwise return existing."""
        if not self.ensure_connection():
            return False
        try:
            layers = self.doc.Layers
            try:
                layers.Item(layer_name)
                return True
            except Exception:
                new_layer = layers.Add(layer_name)
                new_layer.Color = self.get_color_index(color)
                try:
                    new_layer.Description = description
                except Exception:
                    pass
                return True
        except Exception:
            return False

    def set_current_layer(self, layer_name: str) -> bool:
        """Set the active layer."""
        if not self.ensure_connection():
            return False
        try:
            layer = self.doc.Layers.Item(layer_name)
            self.doc.ActiveLayer = layer
            return True
        except Exception:
            return False

    def ensure_structure_layers(self) -> None:
        """Create all predefined structure layers."""
        for layer_info in self.layer_definitions.values():
            self.create_or_get_layer(
                layer_info["name"], layer_info["color"], layer_info["description"]
            )

    def get_layer_for_structure_type(self, structure_type: str) -> str:
        """Map a structure type string to a layer name."""
        structure_type_lower = structure_type.lower()
        type_mapping = {
            "wall": "walls",
            "partition": "walls",
            "door": "doors",
            "opening": "doors",
            "window": "windows",
            "furniture": "furniture",
            "chair": "furniture",
            "table": "furniture",
            "bed": "furniture",
            "electrical": "electrical",
            "outlet": "electrical",
            "switch": "electrical",
            "light": "electrical",
            "plumbing": "plumbing",
            "toilet": "plumbing",
            "sink": "plumbing",
            "hvac": "hvac",
            "vent": "hvac",
            "duct": "hvac",
            "structure": "structure",
            "beam": "structure",
            "column": "structure",
            "text": "annotation",
            "dimension": "annotation",
            "site": "site",
            "tree": "site",
            "utility": "utilities",
        }
        for key, layer_type in type_mapping.items():
            if key in structure_type_lower:
                return self.layer_definitions[layer_type]["name"]
        return "0"

    # ------------------------------------------------------------------
    # Drawing info / entities
    # ------------------------------------------------------------------
    def get_drawing_info(self) -> Dict[str, Any]:
        """Return metadata about the current drawing."""
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            info = {
                "filename": "Unknown",
                "path": "Unknown",
                "entity_count": 0,
                "saved": False,
                "current_layer": "Unknown",
                "total_layers": 0,
                "available_layers": [],
            }
            try:
                info["filename"] = str(self.doc.Name)
            except Exception:
                pass
            try:
                info["path"] = str(self.doc.Path) if self.doc.Path else "Not saved"
            except Exception:
                pass
            try:
                info["saved"] = bool(self.doc.Saved)
            except Exception:
                pass
            try:
                info["current_layer"] = str(self.doc.ActiveLayer.Name)
            except Exception:
                pass
            try:
                model_space = self.doc.ModelSpace
                info["entity_count"] = int(model_space.Count)
            except Exception:
                pass
            try:
                layers = self.doc.Layers
                info["total_layers"] = int(layers.Count)
                layer_list = []
                for i in range(layers.Count):
                    try:
                        layer = layers.Item(i)
                        layer_list.append({
                            "name": str(layer.Name),
                            "color": int(layer.Color),
                            "frozen": bool(layer.Freeze),
                            "locked": bool(layer.Lock),
                        })
                    except Exception:
                        continue
                info["available_layers"] = layer_list
            except Exception:
                pass
            return info
        except Exception as e:
            return {"error": f"Failed to get drawing info: {str(e)}"}

    def get_entities(self, max_entities: int = None) -> Dict[str, Any]:
        """List entities in model space, optionally capped at max_entities."""
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            model_space = self.doc.ModelSpace
            entities = []
            try:
                total_count = int(model_space.Count)
            except Exception:
                total_count = 0

            count = total_count if max_entities is None else min(total_count, max_entities)
            batch_size = 100
            processed = 0

            while processed < count:
                batch_end = min(processed + batch_size, count)
                for i in range(processed, batch_end):
                    try:
                        entity = model_space.Item(i)
                        entity_info = {
                            "index": i,
                            "type": str(entity.ObjectName),
                            "layer": str(entity.Layer),
                            "handle": str(entity.Handle),
                            "color": int(entity.Color),
                        }
                        try:
                            entity_info["visible"] = bool(entity.Visible)
                        except Exception:
                            pass
                        try:
                            if entity.ObjectName == "AcDbLine":
                                sp = entity.StartPoint
                                ep = entity.EndPoint
                                entity_info["start_point"] = [sp[0], sp[1], sp[2]]
                                entity_info["end_point"] = [ep[0], ep[1], ep[2]]
                            elif entity.ObjectName == "AcDbCircle":
                                c = entity.Center
                                entity_info["center"] = [c[0], c[1], c[2]]
                                entity_info["radius"] = float(entity.Radius)
                            elif entity.ObjectName == "AcDbText":
                                ip = entity.InsertionPoint
                                entity_info["position"] = [ip[0], ip[1], ip[2]]
                                entity_info["text_string"] = str(entity.TextString)
                                entity_info["height"] = float(entity.Height)
                        except Exception:
                            pass
                        entities.append(entity_info)
                    except Exception:
                        continue
                processed = batch_end
                if processed % 500 == 0 and processed < count:
                    time.sleep(0.1)

            entities_by_layer: Dict[str, List[Dict[str, Any]]] = {}
            for entity in entities:
                entities_by_layer.setdefault(entity["layer"], []).append(entity)

            return {
                "entities": entities,
                "entities_by_layer": entities_by_layer,
                "total_count": total_count,
                "returned_count": len(entities),
                "layer_summary": {k: len(v) for k, v in entities_by_layer.items()},
            }
        except Exception as e:
            return {"error": f"Failed to get entities: {str(e)}"}

    # ------------------------------------------------------------------
    # Creation primitives
    # ------------------------------------------------------------------
    def create_line(self, start: List[float], end: List[float], color: str = "white",
                    thickness: float = 0.0) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            handles: List[str] = []

            def op():
                sp = self.create_variant_point(start[0], start[1], start[2] if len(start) > 2 else 0.0)
                ep = self.create_variant_point(end[0], end[1], end[2] if len(end) > 2 else 0.0)
                line = self.doc.ModelSpace.AddLine(sp, ep)
                self.set_entity_color(line, color)
                self.doc.Regen(constants.acActiveViewport)
                return line

            line = self.safe_operation(op)
            if line:
                try:
                    handles.append(str(line.Handle))
                except Exception:
                    handles.append("line_main")

            if thickness > 0 and line:
                try:
                    ps, pe = self.calculate_parallel_points(start, end, thickness)

                    def pop():
                        p1 = self.create_variant_point(ps[0], ps[1], 0.0)
                        p2 = self.create_variant_point(pe[0], pe[1], 0.0)
                        pl = self.doc.ModelSpace.AddLine(p1, p2)
                        self.set_entity_color(pl, color)
                        self.doc.Regen(constants.acActiveViewport)
                        return pl

                    pl = self.safe_operation(pop)
                    if pl:
                        try:
                            handles.append(str(pl.Handle))
                        except Exception:
                            handles.append("line_parallel")
                except Exception:
                    pass

            return {
                "success": True,
                "handles": handles,
                "type": "AcDbLine" + (" with thickness" if thickness > 0 else ""),
                "color": color,
                "thickness": thickness,
                "message": f"Line created from {start} to {end}",
            }
        except Exception as e:
            return {"error": f"Failed to create line: {str(e)}"}

    def create_circle(self, center: List[float], radius: float, color: str = "white",
                      thickness: float = 0.0) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            handles: List[str] = []

            def op():
                cp = self.create_variant_point(center[0], center[1],
                                               center[2] if len(center) > 2 else 0.0)
                circle = self.doc.ModelSpace.AddCircle(cp, float(radius))
                self.set_entity_color(circle, color)
                self.doc.Regen(constants.acActiveViewport)
                return circle

            circle = self.safe_operation(op)
            if circle:
                try:
                    handles.append(str(circle.Handle))
                except Exception:
                    handles.append("circle_main")

            if thickness > 0:
                def outer_op():
                    cp = self.create_variant_point(center[0], center[1],
                                                   center[2] if len(center) > 2 else 0.0)
                    oc = self.doc.ModelSpace.AddCircle(cp, float(radius + thickness / 2))
                    self.set_entity_color(oc, color)
                    self.doc.Regen(constants.acActiveViewport)
                    return oc

                def inner_op():
                    cp = self.create_variant_point(center[0], center[1],
                                                   center[2] if len(center) > 2 else 0.0)
                    ir = max(0.1, radius - thickness / 2)
                    ic = self.doc.ModelSpace.AddCircle(cp, float(ir))
                    self.set_entity_color(ic, color)
                    self.doc.Regen(constants.acActiveViewport)
                    return ic

                oc = self.safe_operation(outer_op)
                ic = self.safe_operation(inner_op)
                if oc:
                    try:
                        handles.append(str(oc.Handle))
                    except Exception:
                        handles.append("circle_outer")
                if ic:
                    try:
                        handles.append(str(ic.Handle))
                    except Exception:
                        handles.append("circle_inner")

            return {
                "success": True,
                "handles": handles,
                "type": "AcDbCircle" + (" with thickness" if thickness > 0 else ""),
                "color": color,
                "thickness": thickness,
                "message": f"Circle at {center} radius {radius} color {color}",
            }
        except Exception as e:
            return {"error": f"Failed to create circle: {str(e)}"}

    def create_rectangle(self, corner1: List[float], corner2: List[float], color: str = "white",
                         thickness: float = 0.0) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            x1, y1 = float(corner1[0]), float(corner1[1])
            x2, y2 = float(corner2[0]), float(corner2[1])
            handles: List[str] = []
            lines = [
                ([x1, y1], [x2, y1]),
                ([x2, y1], [x2, y2]),
                ([x2, y2], [x1, y2]),
                ([x1, y2], [x1, y1]),
            ]
            for s, e in lines:
                result = self.create_line(s, e, color, thickness)
                if result.get("success"):
                    handles.extend(result.get("handles", []))
            return {
                "success": True,
                "handles": handles,
                "type": "Rectangle" + (" with thickness" if thickness > 0 else ""),
                "color": color,
                "thickness": thickness,
                "message": f"Rectangle ({x1},{y1}) to ({x2},{y2})",
            }
        except Exception as e:
            return {"error": f"Failed to create rectangle: {str(e)}"}

    def create_text(self, position: List[float], text: str, height: float = 1.0,
                    color: str = "white") -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:

            def op():
                tp = self.create_variant_point(position[0], position[1],
                                               position[2] if len(position) > 2 else 0.0)
                txt = self.doc.ModelSpace.AddText(str(text), tp, float(height))
                self.set_entity_color(txt, color)
                self.doc.Regen(constants.acActiveViewport)
                return txt

            txt = self.safe_operation(op)
            handle = "text_created"
            if txt:
                try:
                    handle = str(txt.Handle)
                except Exception:
                    pass
            return {
                "success": True,
                "handle": handle,
                "type": "AcDbText",
                "color": color,
                "message": f"Text '{text}' at {position}",
            }
        except Exception as e:
            return {"error": f"Failed to create text: {str(e)}"}

    def create_arc(self, center: List[float], radius: float, start_angle: float,
                   end_angle: float, color: str = "white", thickness: float = 0.0
                   ) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            handles: List[str] = []
            sr = math.radians(start_angle)
            er = math.radians(end_angle)

            def op():
                cp = self.create_variant_point(center[0], center[1],
                                               center[2] if len(center) > 2 else 0.0)
                arc = self.doc.ModelSpace.AddArc(cp, float(radius), sr, er)
                self.set_entity_color(arc, color)
                self.doc.Regen(constants.acActiveViewport)
                return arc

            arc = self.safe_operation(op)
            if arc:
                try:
                    handles.append(str(arc.Handle))
                except Exception:
                    handles.append("arc_main")

            if thickness > 0:
                ir = max(0.1, radius - thickness / 2)
                orr = radius + thickness / 2

                def iop():
                    cp = self.create_variant_point(center[0], center[1],
                                                   center[2] if len(center) > 2 else 0.0)
                    a = self.doc.ModelSpace.AddArc(cp, float(ir), sr, er)
                    self.set_entity_color(a, color)
                    self.doc.Regen(constants.acActiveViewport)
                    return a

                def oop():
                    cp = self.create_variant_point(center[0], center[1],
                                                   center[2] if len(center) > 2 else 0.0)
                    a = self.doc.ModelSpace.AddArc(cp, float(orr), sr, er)
                    self.set_entity_color(a, color)
                    self.doc.Regen(constants.acActiveViewport)
                    return a

                ia = self.safe_operation(iop)
                oa = self.safe_operation(oop)
                if ia:
                    try:
                        handles.append(str(ia.Handle))
                    except Exception:
                        handles.append("arc_inner")
                if oa:
                    try:
                        handles.append(str(oa.Handle))
                    except Exception:
                        handles.append("arc_outer")

            return {
                "success": True,
                "handles": handles,
                "type": "AcDbArc" + (" with thickness" if thickness > 0 else ""),
                "color": color,
                "start_angle": start_angle,
                "end_angle": end_angle,
                "message": f"Arc at {center} r={radius} {start_angle}°->{end_angle}°",
            }
        except Exception as e:
            return {"error": f"Failed to create arc: {str(e)}"}

    def calculate_parallel_points(self, start: List[float], end: List[float],
                                  thickness: float) -> Tuple[List[float], List[float]]:
        x1, y1 = start[0], start[1]
        x2, y2 = end[0], end[1]
        dx = x2 - x1
        dy = y2 - y1
        length = math.sqrt(dx * dx + dy * dy)
        if length == 0:
            return start, end
        offset = thickness / 2.0
        px = -dy / length * offset
        py = dx / length * offset
        return [x1 + px, y1 + py], [x2 + px, y2 + py]

    # ------------------------------------------------------------------
    # Structure creation (walls, doors, windows, rooms)
    # ------------------------------------------------------------------
    def create_structure(self, structure_type: str, geometry_data: Dict[str, Any],
                         color: str = None, thickness: float = 0.0,
                         custom_layer: str = None, label: str = None
                         ) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            if custom_layer:
                layer_name = custom_layer
                self.create_or_get_layer(layer_name, color or "white",
                                         f"Custom layer for {structure_type}")
            else:
                layer_name = self.get_layer_for_structure_type(structure_type)

            original_layer = None
            try:
                original_layer = str(self.doc.ActiveLayer.Name)
                self.set_current_layer(layer_name)
            except Exception:
                pass

            if color is None:
                for layer_type, layer_info in self.layer_definitions.items():
                    if layer_info["name"] == layer_name:
                        color = layer_info["color"]
                        break
                if color is None:
                    color = "bylayer"

            created_handles: List[str] = []

            st = structure_type.lower()
            if st in ("wall", "partition"):
                result = self.create_wall(geometry_data, color, thickness)
            elif st in ("door", "opening"):
                result = self.create_door(geometry_data, color, thickness)
            elif st == "window":
                result = self.create_window(geometry_data, color, thickness)
            elif st == "room":
                result = self.create_room(geometry_data, color, thickness)
            elif "start" in geometry_data and "end" in geometry_data:
                result = self.create_line(geometry_data["start"], geometry_data["end"], color, thickness)
            elif "center" in geometry_data and "radius" in geometry_data:
                result = self.create_circle(geometry_data["center"], geometry_data["radius"], color, thickness)
            elif "corner1" in geometry_data and "corner2" in geometry_data:
                result = self.create_rectangle(geometry_data["corner1"], geometry_data["corner2"], color, thickness)
            else:
                return {"error": f"Unsupported geometry data for structure type: {structure_type}"}

            if result.get("success"):
                created_handles.extend(result.get("handles", []))
                if label:
                    label_result = self.add_structure_label(geometry_data, label, layer_name)
                    if label_result.get("success"):
                        created_handles.extend(label_result.get("handles", []))

            if original_layer:
                try:
                    self.set_current_layer(original_layer)
                except Exception:
                    pass

            return {
                "success": True,
                "structure_type": structure_type,
                "layer": layer_name,
                "handles": created_handles,
                "color": color,
                "thickness": thickness,
                "label": label,
                "message": f"{structure_type} created on layer {layer_name}"
                           + (f" with label '{label}'" if label else ""),
            }
        except Exception as e:
            return {"error": f"Failed to create structure: {str(e)}"}

    def create_wall(self, geometry_data: Dict[str, Any], color: str = "white",
                    thickness: float = 0.1) -> Dict[str, Any]:
        if "start" not in geometry_data or "end" not in geometry_data:
            return {"error": "Wall requires start and end points"}
        return self.create_line(geometry_data["start"], geometry_data["end"],
                                color, thickness if thickness > 0 else 0.1)

    def create_door(self, geometry_data: Dict[str, Any], color: str = "green",
                    thickness: float = 0.0) -> Dict[str, Any]:
        if "start" not in geometry_data or "end" not in geometry_data:
            return {"error": "Door requires start and end points"}
        handles: List[str] = []
        result = self.create_line(geometry_data["start"], geometry_data["end"], color, thickness)
        if result.get("success"):
            handles.extend(result.get("handles", []))
        if "width" in geometry_data:
            start = geometry_data["start"]
            width = geometry_data["width"]
            arc_result = self.create_arc(start, width, 0, 90, color, 0)
            if arc_result.get("success"):
                handles.extend(arc_result.get("handles", []))
        return {
            "success": True,
            "handles": handles,
            "type": "Door",
            "color": color,
            "message": f"Door {geometry_data['start']} to {geometry_data['end']}",
        }

    def create_window(self, geometry_data: Dict[str, Any], color: str = "cyan",
                      thickness: float = 0.0) -> Dict[str, Any]:
        if "start" not in geometry_data or "end" not in geometry_data:
            return {"error": "Window requires start and end points"}
        handles: List[str] = []
        result = self.create_line(geometry_data["start"], geometry_data["end"], color, thickness)
        if result.get("success"):
            handles.extend(result.get("handles", []))
        try:
            start = geometry_data["start"]
            end = geometry_data["end"]
            dx = end[0] - start[0]
            dy = end[1] - start[1]
            length = math.sqrt(dx * dx + dy * dy)
            if length > 0:
                offset = 0.05
                px = -dy / length * offset
                py = dx / length * offset
                inner = self.create_line(
                    [start[0] + px, start[1] + py],
                    [end[0] + px, end[1] + py],
                    color, 0,
                )
                if inner.get("success"):
                    handles.extend(inner.get("handles", []))
        except Exception:
            pass
        return {
            "success": True,
            "handles": handles,
            "type": "Window",
            "color": color,
            "message": f"Window {geometry_data['start']} to {geometry_data['end']}",
        }

    def create_room(self, geometry_data: Dict[str, Any], color: str = "white",
                    thickness: float = 0.1) -> Dict[str, Any]:
        if "corner1" not in geometry_data or "corner2" not in geometry_data:
            return {"error": "Room requires corner1 and corner2 points"}
        return self.create_rectangle(geometry_data["corner1"], geometry_data["corner2"],
                                     color, thickness)

    def add_structure_label(self, geometry_data: Dict[str, Any], label: str,
                            layer_name: str) -> Dict[str, Any]:
        try:
            if "center" in geometry_data:
                label_pos = geometry_data["center"]
            elif "start" in geometry_data and "end" in geometry_data:
                s, e = geometry_data["start"], geometry_data["end"]
                label_pos = [(s[0] + e[0]) / 2, (s[1] + e[1]) / 2]
            elif "corner1" in geometry_data and "corner2" in geometry_data:
                c1, c2 = geometry_data["corner1"], geometry_data["corner2"]
                label_pos = [(c1[0] + c2[0]) / 2, (c1[1] + c2[1]) / 2]
            else:
                label_pos = [0, 0]

            original_layer = None
            try:
                original_layer = str(self.doc.ActiveLayer.Name)
                self.set_current_layer("ANNOTATION")
            except Exception:
                pass

            result = self.create_text(label_pos, label, 0.2, "white")

            if original_layer:
                try:
                    self.set_current_layer(original_layer)
                except Exception:
                    pass
            return result
        except Exception as e:
            return {"error": f"Failed to add label: {str(e)}"}

    # ------------------------------------------------------------------
    # Deletion / modification
    # ------------------------------------------------------------------
    def _find_entity_by_handle(self, handle: str):
        model_space = self.doc.ModelSpace
        for i in range(model_space.Count):
            try:
                obj = model_space.Item(i)
                if str(obj.Handle) == handle:
                    return obj
            except Exception:
                continue
        return None

    def delete_entity_by_handle(self, handle: str) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            entity = self._find_entity_by_handle(handle)
            if entity is None:
                return {"error": f"Entity {handle} not found"}

            def op():
                entity.Delete()
                self.doc.Regen(constants.acActiveViewport)
                return True

            self.safe_operation(op)
            return {"success": True, "handle": handle,
                    "message": f"Entity {handle} deleted"}
        except Exception as e:
            return {"error": f"Failed to delete entity: {str(e)}"}

    def delete_entities_by_handles(self, handles: List[str]) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        results = []
        for h in handles:
            results.append(self.delete_entity_by_handle(h))
        ok = sum(1 for r in results if r.get("success"))
        return {"success": True, "deleted": ok, "total": len(handles), "results": results}

    def delete_entities_by_type(self, entity_type: str) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            model_space = self.doc.ModelSpace
            deleted = 0
            for i in range(model_space.Count - 1, -1, -1):
                try:
                    obj = model_space.Item(i)
                    if str(obj.ObjectName) == entity_type:
                        obj.Delete()
                        deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "entity_type": entity_type, "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete by type: {str(e)}"}

    def delete_entities_by_layer(self, layer_name: str) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            model_space = self.doc.ModelSpace
            deleted = 0
            for i in range(model_space.Count - 1, -1, -1):
                try:
                    obj = model_space.Item(i)
                    if str(obj.Layer) == layer_name:
                        obj.Delete()
                        deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "layer": layer_name, "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete by layer: {str(e)}"}

    def delete_entities_by_color(self, color: str) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            ci = self.get_color_index(color)
            model_space = self.doc.ModelSpace
            deleted = 0
            for i in range(model_space.Count - 1, -1, -1):
                try:
                    obj = model_space.Item(i)
                    if int(obj.Color) == ci:
                        obj.Delete()
                        deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "color": color, "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete by color: {str(e)}"}

    def delete_entities_by_type_and_color(self, entity_type: str, color: str
                                          ) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            ci = self.get_color_index(color)
            model_space = self.doc.ModelSpace
            deleted = 0
            for i in range(model_space.Count - 1, -1, -1):
                try:
                    obj = model_space.Item(i)
                    if str(obj.ObjectName) == entity_type and int(obj.Color) == ci:
                        obj.Delete()
                        deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "entity_type": entity_type, "color": color,
                    "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete by type and color: {str(e)}"}

    def delete_last_entities(self, count: int = 1) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            model_space = self.doc.ModelSpace
            total = int(model_space.Count)
            deleted = 0
            start = max(0, total - int(count))
            for i in range(total - 1, start - 1, -1):
                try:
                    model_space.Item(i).Delete()
                    deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "requested": int(count), "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete last entities: {str(e)}"}

    def delete_all_entities(self, confirm: bool = False) -> Dict[str, Any]:
        if not confirm:
            return {"error": "Set confirm=true to delete all entities"}
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            model_space = self.doc.ModelSpace
            deleted = 0
            for i in range(model_space.Count - 1, -1, -1):
                try:
                    model_space.Item(i).Delete()
                    deleted += 1
                except Exception:
                    continue
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "deleted": deleted}
        except Exception as e:
            return {"error": f"Failed to delete all entities: {str(e)}"}

    def undo_last_operation(self) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            self.acad_app.Document.SendCommand("._UNDO\n1\n")
            return {"success": True, "message": "Undo executed"}
        except Exception as e:
            return {"error": f"Undo failed: {str(e)}"}

    def change_entity_color(self, handle: str, color: str) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            entity = self._find_entity_by_handle(handle)
            if entity is None:
                return {"error": f"Entity {handle} not found"}
            self.set_entity_color(entity, color)
            self.doc.Regen(constants.acActiveViewport)
            return {"success": True, "handle": handle, "color": color,
                    "message": f"Entity {handle} color changed to {color}"}
        except Exception as e:
            return {"error": f"Failed to change color: {str(e)}"}

    def zoom_extents(self) -> Dict[str, Any]:
        if not self.ensure_connection():
            return {"error": "Not connected to AutoCAD"}
        try:
            self.acad_app.ZoomExtents()
            return {"success": True, "message": "Zoom extents executed"}
        except Exception as e:
            return {"error": f"Zoom extents failed: {str(e)}"}

    # ------------------------------------------------------------------
    # MCP tool registration
    # ------------------------------------------------------------------
    def setup_tools(self) -> None:
        @self.server.list_tools()
        async def handle_list_tools() -> List[types.Tool]:
            return [
                types.Tool(
                    name="get_drawing_info",
                    description="Get information about the current AutoCAD drawing (layers, entities, file)",
                    inputSchema={"type": "object", "properties": {}, "required": []},
                ),
                types.Tool(
                    name="get_entities",
                    description="List entities in the current drawing with properties, grouped by layer",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "max_entities": {
                                "type": "integer",
                                "description": "Maximum number of entities to return (default: all)",
                                "minimum": 1,
                            }
                        },
                        "required": [],
                    },
                ),
                types.Tool(
                    name="create_structure",
                    description="Create a building structure (wall, door, window, room) with automatic layer assignment",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "structure_type": {
                                "type": "string",
                                "enum": ["wall", "door", "window", "room", "furniture",
                                         "electrical", "plumbing", "hvac"],
                                "description": "Type of structure to create",
                            },
                            "geometry_data": {
                                "type": "object",
                                "description": "Geometry: start/end (lines), center/radius (circles), corner1/corner2 (rectangles)",
                            },
                            "color": {"type": "string", "description": "Color name or ACI number", "default": "null"},
                            "thickness": {"type": "number", "description": "Thickness", "default": 0.0},
                            "custom_layer": {"type": "string", "description": "Custom layer name", "default": "null"},
                            "label": {"type": "string", "description": "Optional text label", "default": "null"},
                        },
                        "required": ["structure_type", "geometry_data"],
                    },
                ),
                types.Tool(
                    name="create_or_get_layer",
                    description="Create a layer or get an existing one",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "layer_name": {"type": "string", "description": "Layer name"},
                            "color": {"type": "string", "description": "Layer color", "default": "white"},
                            "description": {"type": "string", "description": "Layer description", "default": ""},
                        },
                        "required": ["layer_name"],
                    },
                ),
                types.Tool(
                    name="set_current_layer",
                    description="Set the active layer",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "layer_name": {"type": "string", "description": "Layer name to activate"},
                        },
                        "required": ["layer_name"],
                    },
                ),
                types.Tool(
                    name="create_line",
                    description="Create a line in AutoCAD",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "start": {"type": "array", "items": {"type": "number"},
                                      "description": "Start point [x, y] or [x, y, z]"},
                            "end": {"type": "array", "items": {"type": "number"},
                                    "description": "End point [x, y] or [x, y, z]"},
                            "color": {"type": "string", "description": "Color name or ACI", "default": "white"},
                            "thickness": {"type": "number", "description": "Thickness", "default": 0.0},
                        },
                        "required": ["start", "end"],
                    },
                ),
                types.Tool(
                    name="create_circle",
                    description="Create a circle in AutoCAD",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "center": {"type": "array", "items": {"type": "number"},
                                       "description": "Center point [x, y] or [x, y, z]"},
                            "radius": {"type": "number", "description": "Circle radius"},
                            "color": {"type": "string", "description": "Color name or ACI", "default": "white"},
                            "thickness": {"type": "number", "description": "Thickness", "default": 0.0},
                        },
                        "required": ["center", "radius"],
                    },
                ),
                types.Tool(
                    name="create_rectangle",
                    description="Create a rectangle in AutoCAD",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "corner1": {"type": "array", "items": {"type": "number"},
                                        "description": "First corner [x, y]"},
                            "corner2": {"type": "array", "items": {"type": "number"},
                                        "description": "Opposite corner [x, y]"},
                            "color": {"type": "string", "description": "Color name or ACI", "default": "white"},
                            "thickness": {"type": "number", "description": "Thickness", "default": 0.0},
                        },
                        "required": ["corner1", "corner2"],
                    },
                ),
                types.Tool(
                    name="create_text",
                    description="Create text in AutoCAD",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "position": {"type": "array", "items": {"type": "number"},
                                         "description": "Text position [x, y] or [x, y, z]"},
                            "text": {"type": "string", "description": "Text content"},
                            "height": {"type": "number", "description": "Text height", "default": 1.0},
                            "color": {"type": "string", "description": "Color name or ACI", "default": "white"},
                        },
                        "required": ["position", "text"],
                    },
                ),
                types.Tool(
                    name="create_arc",
                    description="Create an arc in AutoCAD",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "center": {"type": "array", "items": {"type": "number"},
                                       "description": "Center point [x, y] or [x, y, z]"},
                            "radius": {"type": "number", "description": "Arc radius"},
                            "start_angle": {"type": "number", "description": "Start angle in degrees"},
                            "end_angle": {"type": "number", "description": "End angle in degrees"},
                            "color": {"type": "string", "description": "Color name or ACI", "default": "white"},
                            "thickness": {"type": "number", "description": "Thickness", "default": 0.0},
                        },
                        "required": ["center", "radius", "start_angle", "end_angle"],
                    },
                ),
                types.Tool(
                    name="delete_entity_by_handle",
                    description="Delete an entity by its handle",
                    inputSchema={
                        "type": "object",
                        "properties": {"handle": {"type": "string", "description": "Entity handle"}},
                        "required": ["handle"],
                    },
                ),
                types.Tool(
                    name="delete_entities_by_handles",
                    description="Delete multiple entities by handles",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "handles": {"type": "array", "items": {"type": "string"},
                                        "description": "List of entity handles"},
                        },
                        "required": ["handles"],
                    },
                ),
                types.Tool(
                    name="delete_entities_by_type",
                    description="Delete all entities of a given type (e.g. AcDbLine)",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "entity_type": {"type": "string", "description": "AutoCAD entity type"},
                        },
                        "required": ["entity_type"],
                    },
                ),
                types.Tool(
                    name="delete_entities_by_layer",
                    description="Delete all entities on a layer",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "layer_name": {"type": "string", "description": "Layer name"},
                        },
                        "required": ["layer_name"],
                    },
                ),
                types.Tool(
                    name="delete_entities_by_color",
                    description="Delete all entities of a given color",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "color": {"type": "string", "description": "Color name or ACI number"},
                        },
                        "required": ["color"],
                    },
                ),
                types.Tool(
                    name="delete_entities_by_type_and_color",
                    description="Delete entities matching type AND color",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "entity_type": {"type": "string", "description": "AutoCAD entity type"},
                            "color": {"type": "string", "description": "Color name or ACI number"},
                        },
                        "required": ["entity_type", "color"],
                    },
                ),
                types.Tool(
                    name="delete_last_entities",
                    description="Delete the last N entities created",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "count": {"type": "integer", "description": "Number of recent entities", "default": 1,
                                      "minimum": 1},
                        },
                        "required": [],
                    },
                ),
                types.Tool(
                    name="delete_all_entities",
                    description="Delete ALL entities (requires confirm=true)",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "confirm": {"type": "boolean", "description": "Must be true", "default": False},
                        },
                        "required": ["confirm"],
                    },
                ),
                types.Tool(
                    name="undo_last_operation",
                    description="Undo the last AutoCAD operation",
                    inputSchema={"type": "object", "properties": {}, "required": []},
                ),
                types.Tool(
                    name="change_entity_color",
                    description="Change the color of an existing entity",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "handle": {"type": "string", "description": "Entity handle"},
                            "color": {"type": "string", "description": "New color name or ACI"},
                        },
                        "required": ["handle", "color"],
                    },
                ),
                types.Tool(
                    name="zoom_extents",
                    description="Zoom to show all objects",
                    inputSchema={"type": "object", "properties": {}, "required": []},
                ),
            ]

        @self.server.call_tool()
        async def handle_call_tool(name: str, arguments: Dict[str, Any]
                                   ) -> List[types.TextContent]:
            try:
                result = None
                if name == "get_drawing_info":
                    result = self.get_drawing_info()
                elif name == "get_entities":
                    result = self.get_entities(arguments.get("max_entities"))
                elif name == "create_structure":
                    result = self.create_structure(
                        arguments["structure_type"], arguments["geometry_data"],
                        arguments.get("color"), arguments.get("thickness", 0.0),
                        arguments.get("custom_layer"), arguments.get("label"),
                    )
                elif name == "create_or_get_layer":
                    ok = self.create_or_get_layer(
                        arguments["layer_name"], arguments.get("color", "white"),
                        arguments.get("description", ""),
                    )
                    result = {"success": ok, "layer_name": arguments["layer_name"]}
                elif name == "set_current_layer":
                    ok = self.set_current_layer(arguments["layer_name"])
                    result = {"success": ok, "layer_name": arguments["layer_name"]}
                elif name == "create_line":
                    result = self.create_line(
                        arguments["start"], arguments["end"],
                        arguments.get("color", "white"), arguments.get("thickness", 0.0),
                    )
                elif name == "create_circle":
                    result = self.create_circle(
                        arguments["center"], arguments["radius"],
                        arguments.get("color", "white"), arguments.get("thickness", 0.0),
                    )
                elif name == "create_rectangle":
                    result = self.create_rectangle(
                        arguments["corner1"], arguments["corner2"],
                        arguments.get("color", "white"), arguments.get("thickness", 0.0),
                    )
                elif name == "create_text":
                    result = self.create_text(
                        arguments["position"], arguments["text"],
                        arguments.get("height", 1.0), arguments.get("color", "white"),
                    )
                elif name == "create_arc":
                    result = self.create_arc(
                        arguments["center"], arguments["radius"],
                        arguments["start_angle"], arguments["end_angle"],
                        arguments.get("color", "white"), arguments.get("thickness", 0.0),
                    )
                elif name == "delete_entity_by_handle":
                    result = self.delete_entity_by_handle(arguments["handle"])
                elif name == "delete_entities_by_handles":
                    result = self.delete_entities_by_handles(arguments["handles"])
                elif name == "delete_entities_by_type":
                    result = self.delete_entities_by_type(arguments["entity_type"])
                elif name == "delete_entities_by_layer":
                    result = self.delete_entities_by_layer(arguments["layer_name"])
                elif name == "delete_entities_by_color":
                    result = self.delete_entities_by_color(arguments["color"])
                elif name == "delete_entities_by_type_and_color":
                    result = self.delete_entities_by_type_and_color(
                        arguments["entity_type"], arguments["color"],
                    )
                elif name == "delete_last_entities":
                    result = self.delete_last_entities(arguments.get("count", 1))
                elif name == "delete_all_entities":
                    result = self.delete_all_entities(arguments.get("confirm", False))
                elif name == "undo_last_operation":
                    result = self.undo_last_operation()
                elif name == "change_entity_color":
                    result = self.change_entity_color(arguments["handle"], arguments["color"])
                elif name == "zoom_extents":
                    result = self.zoom_extents()
                else:
                    result = {"error": f"Unknown tool: {name}"}

                return [types.TextContent(type="text", text=json.dumps(result, indent=2))]

            except Exception as e:
                return [
                    types.TextContent(
                        type="text",
                        text=json.dumps({"error": f"Error calling tool {name}: {str(e)}"}),
                    )
                ]

    # ------------------------------------------------------------------
    # Entry point
    # ------------------------------------------------------------------
    async def run(self):
        """Run the MCP stdio server."""
        self.setup_tools()
        async with mcp.server.stdio.stdio_server() as (read_stream, write_stream):
            await self.server.run(
                read_stream,
                write_stream,
                InitializationOptions(
                    server_name="autocad-com-mcp",
                    server_version="1.0.0",
                    capabilities=self.server.get_capabilities(
                        notification_options=NotificationOptions(),
                        experimental_capabilities={},
                    ),
                ),
            )


def main():
    autocad_server = AutoCADCOMServer()
    # Attempt connection early (non-fatal; tools will connect on demand)
    autocad_server.connect_to_autocad()
    asyncio.run(autocad_server.run())


if __name__ == "__main__":
    main()
