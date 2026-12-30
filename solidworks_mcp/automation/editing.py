"""
SolidWorks Inspection and Editing Operations
--------------------------------------------
Find geometry, read and change dimensions, look at the model, undo.

Edges and faces are handed out as short IDs ("E1", "F1"). Each ID stands for a
SolidWorks persistent reference, so it keeps working while the model is edited
and is reported as gone when the geometry no longer exists. IDs live in memory
and are lost when the server restarts.
"""

import logging
import math
import os
import re
import struct
import tempfile
import zlib
from typing import Dict, Iterator, List, Optional, Tuple

import win32com.client
import pythoncom

from ..constants import SwErrors

logger = logging.getLogger(__name__)

PART, ASSEMBLY = 1, 2
AXES = {"x": 0, "y": 1, "z": 2}
VIEWS = ["front", "back", "left", "right", "top", "bottom",
         "isometric", "trimetric", "dimetric"]


def _byref(kind, value):
    return win32com.client.VARIANT(pythoncom.VT_BYREF | kind, value)


def _bmp_to_png(data: bytes) -> bytes:
    """Convert an uncompressed 24 or 32 bit BMP to PNG (no imaging library)."""
    offset = struct.unpack_from("<I", data, 10)[0]
    width, height, _, bits, compression = struct.unpack_from("<iiHHI", data, 18)
    if bits not in (24, 32) or compression not in (0, 3):
        raise ValueError(f"unsupported BMP ({bits} bit, compression {compression})")
    step = bits // 8
    stride = (width * bits + 31) // 32 * 4
    rows = []
    for y in range(abs(height)):
        row = y if height < 0 else height - 1 - y
        line = data[offset + row * stride: offset + row * stride + width * step]
        rgb = bytearray(width * 3)
        rgb[0::3], rgb[1::3], rgb[2::3] = line[2::step], line[1::step], line[0::step]
        rows.append(b"\x00" + bytes(rgb))
    
    def chunk(tag, body):
        return (struct.pack(">I", len(body)) + tag + body
                + struct.pack(">I", zlib.crc32(tag + body)))
    
    header = struct.pack(">IIBBBBB", width, abs(height), 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
            + chunk(b"IDAT", zlib.compress(b"".join(rows), 6)) + chunk(b"IEND", b""))


class EditingOperations:
    """
    Mixin class for inspection and editing
    
    Requires parent class to have:
    - get_active_doc(), _result(), _com_get(), _units, _refs, _ref_ids
    """
    
    # ========================================================================
    # Helpers
    # ========================================================================
    
    def _features(self, doc) -> Iterator:
        """Every feature in the tree, including individual mates."""
        feat = self._com_get(doc, "FirstFeature")
        while feat is not None:
            yield feat
            if self._com_get(feat, "GetTypeName2") == "MateGroup":
                sub = self._com_get(feat, "GetFirstSubFeature")
                while sub is not None:
                    yield sub
                    sub = self._com_get(sub, "GetNextSubFeature")
            feat = self._com_get(feat, "GetNextFeature")
    
    def _bodies(self, doc) -> List:
        """Solid bodies of a part (empty for other documents)."""
        if self._com_get(doc, "GetType") != PART:
            return []
        return list(doc.GetBodies2(0, False) or [])
    
    def _volume(self, doc) -> Optional[float]:
        """Total solid volume in m^3, or None if the document is not a part."""
        if self._com_get(doc, "GetType") != PART:
            return None
        return sum(b.GetMassProperties(1.0)[3] for b in self._bodies(doc))
    
    def _unit_name(self, unit: str = None) -> str:
        return self._units._parse_unit(unit).value if unit else self._units.default_unit.value
    
    def _out(self, meters: float, unit: str = None) -> float:
        # + 0.0 turns -0.0 into 0.0
        return round(self._units.from_meters(meters, unit), 4) + 0.0
    
    def _volume_out(self, cubic_meters: float, unit: str = None) -> float:
        return round(cubic_meters * self._units.from_meters(1.0, unit) ** 3, 3) + 0.0
    
    def _volume_change(self, before: Optional[float], doc, unit: str = None) -> Dict:
        """Result fields describing what an edit did to the solid."""
        after = self._volume(doc)
        if before is None or after is None:
            return {}
        data = {"volume": self._volume_out(after, unit),
                "volume_change": self._volume_out(after - before, unit),
                "volume_unit": f"{self._unit_name(unit)}^3",
                "bodies": len(self._bodies(doc))}
        if abs(after - before) < 1e-15:
            data["warning"] = ("The feature was created but the volume did not "
                               "change - check the direction and position")
        return data
    
    def _rebuild_problems(self, doc) -> Dict[str, Dict]:
        """Features that SolidWorks currently flags, by name."""
        problems = {}
        for feat in self._features(doc):
            is_warning = _byref(pythoncom.VT_BOOL, False)
            try:
                code = feat.GetErrorCode2(is_warning)
            except Exception:
                continue
            if code:
                problems[feat.Name] = {
                    "feature": feat.Name, "code": code,
                    "severity": "warning" if is_warning.value else "error"}
        return problems
    
    # ========================================================================
    # Edge and face IDs
    # ========================================================================
    
    def _doc_key(self, doc) -> str:
        return (self._get_doc_path(doc) or self._get_doc_title(doc)).lower()
    
    def _forget_ids(self, key: str) -> None:
        """Drop the IDs of a document that has been closed."""
        for ref_id in [i for i, (k, _) in self._refs.items() if k == key]:
            self._ref_ids.pop(self._refs.pop(ref_id), None)
    
    def _move_ids(self, old: str, new: str) -> None:
        """Keep IDs valid when Save As gives a document a new path."""
        if old == new:
            return
        self._forget_ids(new)
        for ref_id, (key, data) in list(self._refs.items()):
            if key == old:
                self._ref_ids.pop((key, data), None)
                self._refs[ref_id] = (new, data)
                self._ref_ids[(new, data)] = ref_id
    
    def _make_id(self, doc, entity, prefix: str) -> str:
        ref = (self._doc_key(doc), bytes(doc.Extension.GetPersistReference3(entity)))
        if ref not in self._ref_ids:
            self._ref_counts[prefix] = self._ref_counts.get(prefix, 0) + 1
            ref_id = f"{prefix}{self._ref_counts[prefix]}"
            self._refs[ref_id], self._ref_ids[ref] = ref, ref_id
        return self._ref_ids[ref]
    
    def _entity(self, doc, ref_id: str):
        """Resolve an ID. Raises ValueError with a readable reason."""
        ref = self._refs.get(str(ref_id).upper())
        if ref is None:
            raise ValueError(f"Unknown ID '{ref_id}' - get IDs from find_edges or find_faces")
        if ref[0] != self._doc_key(doc):
            raise ValueError(f"{ref_id} belongs to {os.path.basename(ref[0])}, "
                             f"not {self._get_doc_title(doc)}")
        entity = doc.Extension.GetObjectByPersistReference3(
            memoryview(ref[1]), _byref(pythoncom.VT_I4, 0))
        if entity is None:
            raise ValueError(f"{ref_id} no longer exists in the model - find it again")
        return entity
    
    def _select_for_feature(self, doc, ids: Optional[List[str]]) -> int:
        """
        Select edges/faces with mark 1, as fillet and chamfer expect.
        
        With no IDs, uses the edges and faces the user has already selected.
        Raises ValueError with a readable reason.
        """
        if isinstance(ids, str):
            ids = [ids]
        if ids:
            entities = [self._entity(doc, i) for i in dict.fromkeys(ids)]
        else:
            manager = doc.SelectionManager
            count = manager.GetSelectedObjectCount2(-1)
            entities = [manager.GetSelectedObject6(i, -1) for i in range(1, count + 1)
                        if manager.GetSelectedObjectType3(i, -1) in (1, 2)]
            if not entities:
                raise ValueError("No edges given - pass IDs from find_edges, "
                                 "or select edges in SolidWorks first")
        doc.ClearSelection2(True)
        for n, entity in enumerate(entities):
            if not entity.Select2(True, 1):
                doc.ClearSelection2(True)
                raise ValueError(f"SolidWorks would not select item {n + 1}")
        return len(entities)
    
    # ========================================================================
    # Find geometry
    # ========================================================================
    
    def _require_part(self, doc) -> Optional[Dict]:
        if self._com_get(doc, "GetType") == PART:
            return None
        return self._result(False,
            f"{self._get_doc_title(doc)} is not a part. Pass document with the name "
            "of a part (list_components shows them)", SwErrors.swInvalidInput)
    
    def _position_filter(self, args: Dict, unit: str):
        """at_x / at_y / at_z as [(axis index, meters)]"""
        return [(i, self._units.to_meters(args[f"at_{a}"], unit))
                for a, i in AXES.items() if args.get(f"at_{a}") is not None]
    
    def _finish_find(self, doc, found: List[Tuple], prefix: str, args: Dict, unit: str) -> Dict:
        """Sort, limit and assign IDs. found holds (entity, center, data)."""
        near = args.get("near")
        if near:
            point = [self._units.to_meters(v, unit) for v in near]
            found.sort(key=lambda f: math.dist(f[1], point))
        limit = max(1, int(args.get("limit") or 50))
        items = [{"id": self._make_id(doc, entity, prefix), **data}
                 for entity, _, data in found[:limit]]
        noun = "edges" if prefix == "E" else "faces"
        message = f"{len(found)} matching {noun}"
        if len(found) > limit:
            message += f", first {limit} shown (raise limit or narrow the filter)"
        return self._result(True, message, SwErrors.swSuccess,
                            {"unit": self._unit_name(unit), "count": len(found), noun: items})
    
    def _radius_arg(self, args: Dict, unit: str) -> Optional[float]:
        if args.get("diameter") is not None:
            return self._units.to_meters(args["diameter"], unit) / 2
        if args.get("radius") is not None:
            return self._units.to_meters(args["radius"], unit)
        return None
    
    def find_edges(self, args: Dict) -> Dict:
        """Find edges of a part by shape, direction, size and position."""
        doc, err = self.get_active_doc()
        err = err or self._require_part(doc)
        if err:
            return err
        unit = args.get("unit")
        tol = 1e-6  # 1 micron
        kind, direction = args.get("type"), args.get("direction")
        radius, at = self._radius_arg(args, unit), self._position_filter(args, unit)
        low, high = (self._units.to_meters(args[k], unit) if args.get(k) is not None else None
                     for k in ("min_length", "max_length"))
        
        if args.get("face"):
            try:
                owners = [self._entity(doc, args["face"])]
            except ValueError as e:
                return self._result(False, str(e), SwErrors.swInvalidInput)
        else:
            owners = self._bodies(doc)
        
        found = []
        for owner in owners:
            for edge in self._com_get(owner, "GetEdges") or []:
                curve = self._com_get(edge, "GetCurve")
                params = self._com_get(edge, "GetCurveParams3")
                u0, u1 = params.UMinValue, params.UMaxValue
                is_line = bool(self._com_get(curve, "IsLine"))
                is_circle = not is_line and bool(self._com_get(curve, "IsCircle"))
                shape = "line" if is_line else "circle" if is_circle else "other"
                if kind and shape != kind:
                    continue
                if radius is not None and not is_circle:
                    continue
                length = curve.GetLength3(u0, u1)
                if (low is not None and length < low - tol) or \
                        (high is not None and length > high + tol):
                    continue
                
                samples = [curve.Evaluate2(u0 + (u1 - u0) * f, 0)[:3]
                           for f in ((0, 0.5, 1) if is_line else (0, 0.25, 0.5, 0.75, 1))]
                if any(abs(p[i] - v) > tol for i, v in at for p in samples):
                    continue
                
                data = {"type": shape, "length": self._out(length, unit)}
                center = samples[len(samples) // 2]
                if is_line:
                    axis = [(b - a) / length for a, b in zip(samples[0], samples[-1])]
                    data["start"] = [self._out(v, unit) for v in samples[0]]
                    data["end"] = [self._out(v, unit) for v in samples[-1]]
                elif is_circle:
                    circle = self._com_get(curve, "CircleParams")
                    center, axis = circle[0:3], circle[3:6]
                    if radius is not None and abs(circle[6] - radius) > 1e-5:
                        continue
                    data["radius"] = self._out(circle[6], unit)
                    data["center"] = [self._out(v, unit) for v in center]
                    data["axis"] = [round(v, 4) + 0.0 for v in axis]
                    data["full_circle"] = length > 2 * math.pi * circle[6] - tol
                else:
                    axis = None
                    data["midpoint"] = [self._out(v, unit) for v in center]
                if direction and (axis is None or abs(axis[AXES[direction]]) < 1 - 1e-6):
                    continue
                found.append((edge, center, data))
        return self._finish_find(doc, found, "E", args, unit)
    
    def find_faces(self, args: Dict) -> Dict:
        """Find faces of a part by shape, direction, size and position."""
        doc, err = self.get_active_doc()
        err = err or self._require_part(doc)
        if err:
            return err
        unit = args.get("unit")
        tol = 1e-6
        kind, facing, axis_name = args.get("type"), args.get("facing"), args.get("axis")
        radius, at = self._radius_arg(args, unit), self._position_filter(args, unit)
        
        found = []
        for body in self._bodies(doc):
            for face in self._com_get(body, "GetFaces") or []:
                surface = self._com_get(face, "GetSurface")
                if self._com_get(surface, "IsPlane"):
                    shape = "plane"
                elif self._com_get(surface, "IsCylinder"):
                    # The surface normal points away from the axis, so on a
                    # hole it opposes the outward face normal
                    shape = "hole" if self._com_get(face, "FaceInSurfaceSense") else "cylinder"
                else:
                    shape = "other"
                if kind and shape != kind:
                    continue
                if radius is not None and shape not in ("hole", "cylinder"):
                    continue
                box = self._com_get(face, "GetBox")
                if any(abs(box[i] - v) > tol or abs(box[i + 3] - v) > tol for i, v in at):
                    continue
                
                center = [(box[i] + box[i + 3]) / 2 for i in range(3)]
                area = self._com_get(face, "GetArea") * self._units.from_meters(1.0, unit) ** 2
                data = {"type": shape, "area": round(area, 3)}
                normal = axis = None
                if shape == "plane":
                    normal = self._com_get(face, "Normal")
                    data["normal"] = [round(v, 4) + 0.0 for v in normal]
                elif shape in ("hole", "cylinder"):
                    cylinder = self._com_get(surface, "CylinderParams")
                    axis = cylinder[3:6]
                    if radius is not None and abs(cylinder[6] - radius) > 1e-5:
                        continue
                    data["diameter"] = self._out(cylinder[6] * 2, unit)
                    data["axis"] = [round(v, 4) + 0.0 for v in axis]
                if facing:
                    sign = -1 if facing.startswith("-") else 1
                    if normal is None or normal[AXES[facing[-1]]] * sign < 1 - 1e-6:
                        continue
                if axis_name and (axis is None or abs(axis[AXES[axis_name]]) < 1 - 1e-6):
                    continue
                data["center"] = [self._out(v, unit) for v in center]
                found.append((face, center, data))
        return self._finish_find(doc, found, "F", args, unit)
    
    # ========================================================================
    # Dimensions
    # ========================================================================
    
    def _dimension_value(self, dim, unit: str) -> Tuple[float, str]:
        kind, value = self._com_get(dim, "GetType"), dim.SystemValue
        if kind == 1:
            return round(math.degrees(value), 4), "deg"
        if kind == 2:
            return value, "count"
        return self._out(value, unit), self._unit_name(unit)
    
    def get_dimensions(self, contains: str = None, unit: str = None) -> Dict:
        """List the model's dimensions with their current values."""
        doc, err = self.get_active_doc()
        if err:
            return err
        items, seen = [], set()
        for feat in self._features(doc):
            display = self._com_get(feat, "GetFirstDisplayDimension")
            while display is not None:
                dim = display.GetDimension2(0)
                name = dim.FullName.rsplit("@", 1)[0]  # drop the document part
                if name not in seen:
                    seen.add(name)
                    if not contains or contains.lower() in name.lower():
                        value, value_unit = self._dimension_value(dim, unit)
                        item = {"name": name, "value": value, "unit": value_unit}
                        if dim.DrivenState == 1:
                            item["driven"] = True
                        if dim.ReadOnly:
                            item["read_only"] = True
                        items.append(item)
                display = feat.GetNextDisplayDimension(display)
        return self._result(True, f"{len(items)} dimensions", SwErrors.swSuccess,
                            {"dimensions": items})
    
    def set_dimensions(self, changes: List[Dict], unit: str = None,
                       keep_on_error: bool = False) -> Dict:
        """
        Change dimensions in the active configuration, then rebuild once.
        
        Nothing is changed if any name is wrong. If the rebuild fails, the old
        values are put back unless keep_on_error is set.
        """
        doc, err = self.get_active_doc()
        if err:
            return err
        if not changes:
            return self._result(False, "No changes given", SwErrors.swInvalidInput)
        
        plan, problems = [], []
        for change in changes:
            name, value = change["name"], float(change["value"])
            dim = doc.Parameter(name)
            if dim is None:
                problems.append(f"'{name}' not found")
            elif dim.DrivenState == 1:
                problems.append(f"'{name}' is driven by other geometry")
            elif dim.ReadOnly:
                problems.append(f"'{name}' is read-only")
            else:
                kind = self._com_get(dim, "GetType")
                system = (math.radians(value) if kind == 1 else value if kind == 2
                          else self._units.to_meters(value, unit))
                plan.append((name, dim, dim.SystemValue, system))
        if problems:
            return self._result(False, "Nothing changed: " + "; ".join(problems)
                                + ". get_dimensions lists the names",
                                SwErrors.swInvalidInput)
        
        before_errors = self._rebuild_problems(doc)
        volume = self._volume(doc)
        old_text = {name: self._dimension_value(dim, unit) for name, dim, _, _ in plan}
        
        for name, dim, _, system in plan:
            # 1 = swSetValue_InThisConfiguration
            code = dim.SetSystemValue3(system, 1, pythoncom.Empty)
            if code:
                problems.append(f"'{name}' was refused (code {code})")
        self._com_get(doc, "EditRebuild3")
        for name, dim, _, system in plan:
            if abs(dim.SystemValue - system) > 1e-9:
                problems.append(f"'{name}' did not keep its new value "
                                "(it may be controlled by an equation or design table)")
        after_errors = self._rebuild_problems(doc)
        new_errors = [p for name, p in after_errors.items()
                      if p["severity"] == "error"
                      and before_errors.get(name, {}).get("severity") != "error"]
        problems += [f"feature '{p['feature']}' failed to rebuild (code {p['code']})"
                     for p in new_errors]
        
        if problems and not keep_on_error:
            for _, dim, old, _ in plan:
                dim.SetSystemValue3(old, 1, pythoncom.Empty)
            self._com_get(doc, "EditRebuild3")
            restored = all(abs(dim.SystemValue - old) < 1e-9 for _, dim, old, _ in plan)
            if restored and volume is not None:
                restored = abs(self._volume(doc) - volume) < 1e-12
            return self._result(False, "; ".join(problems) + (
                ". The old values were put back" if restored else
                ". WARNING: the old values could not be fully restored - check the model"),
                SwErrors.swFeatureError)
        
        data = {"changed": [{"name": name, "old": old_text[name][0],
                             "new": self._dimension_value(dim, unit)[0],
                             "unit": old_text[name][1]} for name, dim, _, _ in plan],
                "undo_steps": len(plan)}  # SolidWorks records each one separately
        change = self._volume_change(volume, doc, unit)
        change.pop("warning", None)
        data.update(change)
        stale = self._stale_assemblies(doc) if volume is not None else []
        if stale:
            data["assemblies_needing_rebuild"] = stale
        if after_errors:
            data["rebuild_problems"] = list(after_errors.values())
        if problems:
            return self._result(False, "Changes kept, with problems: " + "; ".join(problems),
                                SwErrors.swFeatureError, data)
        return self._result(True, f"Changed {len(plan)} dimension(s)", SwErrors.swSuccess, data)
    
    # ========================================================================
    # Look at the model
    # ========================================================================
    
    def screenshot(self, view: str = "current", width: int = 1000, height: int = 700) -> Dict:
        """Picture of the active document. Puts the user's view back afterwards."""
        doc, err = self.get_active_doc()
        if err:
            return err
        view = (view or "current").lower()
        if view != "current" and view not in VIEWS:
            return self._result(False, f"Unknown view '{view}'. Use current, "
                                + ", ".join(VIEWS), SwErrors.swInvalidInput)
        width, height = (max(200, min(2000, int(v))) for v in (width, height))
        
        window = doc.ActiveView
        saved = None
        handle, path = tempfile.mkstemp(suffix=".bmp")
        os.close(handle)
        try:
            if view != "current":
                saved = (window.Orientation3, window.Scale2, window.Translation3)
                doc.ShowNamedView2("*" + view.capitalize(), -1)
                self._com_get(doc, "ViewZoomtofit2")
            if not doc.SaveBMP(path, width, height):
                return self._result(False, "SolidWorks could not capture the view "
                                    "(is its window minimised?)", SwErrors.swExportError)
            with open(path, "rb") as f:
                png = _bmp_to_png(f.read())
        finally:
            if saved:
                window.Orientation3, window.Scale2, window.Translation3 = saved
                self._com_get(doc, "GraphicsRedraw2")
            os.remove(path)
        result = self._result(True, f"{self._get_doc_title(doc)}, {view} view",
                              SwErrors.swSuccess)
        result["image_png"] = png
        return result
    
    def list_components(self, contains: str = None) -> Dict:
        """Assembly tree with quantities, files and suppression."""
        doc, err = self.get_active_doc()
        if err:
            return err
        if self._com_get(doc, "GetType") != ASSEMBLY:
            return self._result(False, f"{self._get_doc_title(doc)} is not an assembly",
                                SwErrors.swInvalidInput)
        
        def describe(comp):
            # Name2 is the full instance path, e.g. "Sub-1/Plate-2"
            path = comp.Name2.split("/")
            return tuple(path), {
                "file": self._com_get(comp, "GetPathName"),
                "config": comp.ReferencedConfiguration,
                "suppressed": bool(self._com_get(comp, "IsSuppressed"))}
        
        nodes = dict(describe(c) for c in doc.GetComponents(False) or [])
        rows, total = [], len(nodes)
        
        children = {}
        for path in nodes:
            children.setdefault(path[:-1], []).append(path)
        
        def walk(parent, level):
            groups = {}
            for path in children.get(parent, []):
                info = nodes[path]
                name, _, instance = path[-1].rpartition("-")
                key = (name, info["file"], info["config"], info["suppressed"])
                groups.setdefault(key, []).append((instance, path))
            for (name, file, config, suppressed), members in sorted(groups.items()):
                row = {"level": level, "name": name, "qty": len(members),
                       "instances": ",".join(sorted((m[0] for m in members),
                                                    key=lambda s: (len(s), s))),
                       "file": file}
                if config and config.lower() != "default":
                    row["config"] = config
                if suppressed:
                    row["suppressed"] = True
                rows.append(row)
                walk(members[0][1], level + 1)
        
        walk((), 0)
        if contains:
            rows = [r for r in rows if contains.lower() in r["name"].lower()]
        return self._result(True,
            f"{total} components. qty is per parent assembly; identical instances are merged",
            SwErrors.swSuccess, {"components": rows})
    
    def check_model(self, unit: str = None) -> Dict:
        """Rebuild errors, mass, volume and size."""
        doc, err = self.get_active_doc()
        if err:
            return err
        kind = self._com_get(doc, "GetType")
        problems = list(self._rebuild_problems(doc).values())
        errors = sum(p["severity"] == "error" for p in problems)
        data = {"type": {PART: "part", ASSEMBLY: "assembly"}.get(kind, "drawing"),
                "unsaved_changes": bool(self._com_get(doc, "GetSaveFlag")),
                "needs_rebuild": self._needs_rebuild(doc),
                "rebuild_problems": problems}
        
        box = self._box(doc)
        if kind == PART:
            bodies = self._bodies(doc)
            data["bodies"] = len(bodies)
            # Not MaterialIdName: that can say "Steel" with no material applied
            config = self._com_get(doc, "GetActiveConfiguration").Name
            data["material"] = doc.GetMaterialPropertyName2(
                config, _byref(pythoncom.VT_BSTR, "")) or "none assigned"
        if box:
            data["size"] = [self._out(box[i + 3] - box[i], unit) for i in range(3)]
            data["box_min"] = [self._out(v, unit) for v in box[:3]]
            data["box_max"] = [self._out(v, unit) for v in box[3:6]]
            mass = doc.Extension.CreateMassProperty
            if mass is not None:
                data["mass_kg"] = round(mass.Mass, 6)
                if mass.Volume and abs(mass.Mass / mass.Volume - 1000) < 1e-3:
                    data["mass_note"] = ("Uses SolidWorks' default density of 1000 kg/m^3, "
                                         "so materials are probably not assigned")
                data["volume"] = self._volume_out(mass.Volume, unit)
                data["center_of_mass"] = [self._out(v, unit) for v in mass.CenterOfMass]
            data["unit"] = self._unit_name(unit)
        message = (f"{errors} errors, {len(problems) - errors} warnings"
                   if problems else "No rebuild errors")
        return self._result(True, message, SwErrors.swSuccess, data)
    
    # ========================================================================
    # Undo
    # ========================================================================
    
    def undo(self, steps: int = 1, unit: str = None) -> Dict:
        """Step back through SolidWorks' own undo list and report the effect."""
        doc, err = self.get_active_doc()
        if err:
            return err
        steps = max(1, min(20, int(steps)))
        
        def state():
            return ([f.Name for f in self._features(doc)], self._volume(doc),
                    self._segment_count(doc))
        
        names, volume, segments = state()
        doc.EditUndo2(steps)
        new_names, new_volume, new_segments = state()
        data = {"features_removed": [n for n in names if n not in new_names],
                "features_restored": [n for n in new_names if n not in names]}
        change = self._volume_change(volume, doc, unit)
        change.pop("warning", None)
        data.update(change)
        if segments != new_segments:
            data["sketch_segments"] = {"before": segments, "after": new_segments}
        if (names, volume, segments) == (new_names, new_volume, new_segments):
            data["note"] = ("No change to features, volume or the open sketch was seen - "
                            "there may be nothing left to undo")
        return self._result(True, f"Undid up to {steps} step(s)", SwErrors.swSuccess, data)
    
    def _segment_count(self, doc) -> Optional[int]:
        sketch = doc.SketchManager.ActiveSketch
        return None if sketch is None else len(self._com_get(sketch, "GetSketchSegments") or [])
