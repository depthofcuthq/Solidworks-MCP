"""
SolidWorks Rebuild, Material, Measure and Export Operations
-----------------------------------------------------------
"""

import difflib
import logging
import math
import os
import struct
import xml.etree.ElementTree as ElementTree
from contextlib import contextmanager
from typing import Dict, List, Optional, Tuple

import win32com.client
import pythoncom

from ..constants import SwErrors
from .editing import ASSEMBLY, PART, _byref

logger = logging.getLogger(__name__)

EXPORT_TYPES = (".step", ".stp", ".stl", ".dxf")

# swUserPreferenceToggle_e / swUserPreferenceIntegerValue_e
STL_BINARY, STL_SHOW_INFO, STL_KEEP_POSITION, STL_ONE_FILE = 69, 70, 71, 72
STL_QUALITY, STL_UNITS = 78, 211
STL_DEVIATION, STL_ANGLE = 2, 3  # swUserPreferenceDoubleValue_e
TOOLBOX_STANDARD = 1    # swToolBoxPartType_e, a shared library part


def _null():
    return win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)


class OutputOperations:
    """
    Mixin class for rebuilding, materials, measuring and exporting
    
    Requires the base class and EditingOperations.
    """
    
    @contextmanager
    def _visiting(self, doc):
        """
        Make doc active for a moment, then go back to where the user was.
        
        Needed even for reading: on an inactive document SolidWorks can refuse
        selections, and exports whatever is active in its place. Yields the
        document, or raises ValueError.
        """
        previous = self._sw_app.ActiveDoc
        same = previous is not None and \
            self._get_doc_title(previous) == self._get_doc_title(doc)
        had_window = bool(doc.Visible)
        if not same:
            err = self._activate(doc)
            if err:
                raise ValueError(err["message"])
        try:
            yield self._sw_app.ActiveDoc
        finally:
            if not same and previous is not None:
                self._activate(previous)
                if not had_window:
                    doc.Visible = False
    
    def _needs_rebuild(self, doc) -> bool:
        return self._com_get(doc.Extension, "NeedsRebuild2") != 0
    
    def _stale_assemblies(self, part) -> List[str]:
        """Open assemblies that use the part and are waiting for a rebuild"""
        path = self._get_doc_path(part).lower()
        return [self._get_doc_title(d) for d in self._open_documents()
                if d.Visible and self._com_get(d, "GetType") == ASSEMBLY
                and self._needs_rebuild(d)
                and any(self._com_get(c, "GetPathName").lower() == path
                        for c in d.GetComponents(False) or [])]
    
    # ========================================================================
    # Rebuild
    # ========================================================================
    
    def rebuild(self, force: bool = False, unit: str = None) -> Dict:
        """Rebuild the document and report errors and any change in size."""
        doc, err = self.get_active_doc()
        if err:
            return err
        kind = self._com_get(doc, "GetType")
        needed = self._needs_rebuild(doc)
        
        def size():
            box = self._box(doc)
            return [self._out(box[i + 3] - box[i], unit) for i in range(3)] if box else None
        
        before = size()
        ok = doc.ForceRebuild3(False) if force else self._com_get(doc, "EditRebuild3")
        after = size()
        problems = list(self._rebuild_problems(doc).values())
        errors = [p for p in problems if p["severity"] == "error"]
        
        data = {"was_needed": needed, "still_needed": self._needs_rebuild(doc),
                "rebuild_problems": problems}
        if after:
            data["size"], data["unit"] = after, self._unit_name(unit)
            if before != after:
                data["size_before"] = before
        if kind == PART:
            stale = self._stale_assemblies(doc)
            if stale:
                data["assemblies_needing_rebuild"] = stale
        if errors or not ok:
            return self._result(False, f"Rebuilt with {len(errors)} error(s)",
                                SwErrors.swFeatureError, data)
        return self._result(True, "Rebuilt" if needed or force
                            else "Rebuilt (it was already up to date)",
                            SwErrors.swSuccess, data)
    
    def _box(self, doc) -> Optional[List[float]]:
        """Bounding box in meters: [min x, y, z, max x, y, z]"""
        kind = self._com_get(doc, "GetType")
        if kind == ASSEMBLY:
            box = doc.GetBox(0)
            return list(box) if box else None
        boxes = [self._com_get(b, "GetBodyBox") for b in self._bodies(doc)]
        if not boxes:
            return None
        return [min(b[i] for b in boxes) for i in range(3)] + \
               [max(b[i] for b in boxes) for i in range(3, 6)]
    
    # ========================================================================
    # Materials
    # ========================================================================
    
    def _materials(self) -> Dict[str, List[Tuple[str, str, float]]]:
        """Installed materials: lower-case name -> [(name, database path, density)]"""
        paths = list(self._com_get(self._sw_app, "GetMaterialDatabases") or [])
        # The standard library wins when several define the same name
        paths.sort(key=lambda p: os.path.basename(p).lower() != "solidworks materials.sldmat")
        stamp = tuple((p, os.path.getmtime(p)) for p in paths if os.path.exists(p))
        if self._material_cache[0] != stamp:
            materials = {}
            for path, _ in stamp:
                try:
                    root = ElementTree.parse(path).getroot()
                except (ElementTree.ParseError, OSError, ValueError) as e:
                    logger.warning(f"Could not read materials in {path}: {e}")
                    continue
                for node in root.iter():
                    if node.tag.rsplit("}", 1)[-1] != "material" or not node.get("name"):
                        continue
                    density = next((float(n.get("value")) for n in node.iter()
                                    if n.tag == "DENS" and n.get("value")), None)
                    materials.setdefault(node.get("name").strip().lower(), []).append(
                        (node.get("name"), path, density))
            self._material_cache = (stamp, materials)
        return self._material_cache[1]
    
    def _similar_materials(self, text: str, limit: int) -> List[Dict]:
        materials, text = self._materials(), text.strip().lower()
        words = text.split()
        names = [n for n in materials if all(w in n for w in words)]
        names += [n for n in difflib.get_close_matches(text, materials, limit, 0.5)
                  if n not in names]
        return [{"name": materials[n][0][0], "density": materials[n][0][2]}
                for n in names[:limit]]
    
    def _configs_in_use(self, docs: List) -> Dict[str, List[str]]:
        """Configurations to set per document: the active one, and those the
        open assemblies use (their mass depends on these)"""
        used = {self._doc_key(d): [self._com_get(d, "GetActiveConfiguration").Name]
                for d in docs}
        for assembly in self._open_documents():
            if self._com_get(assembly, "GetType") != ASSEMBLY or not assembly.Visible:
                continue
            for comp in assembly.GetComponents(False) or []:
                names = used.get(self._com_get(comp, "GetPathName").lower())
                config = comp.ReferencedConfiguration
                if names is not None and config and config not in names:
                    names.append(config)
        return used
    
    def set_material(self, assignments: List[Dict] = None, search: str = None,
                     all_configurations: bool = False,
                     include_toolbox: bool = False) -> Dict:
        """
        Set the material of one or more open parts, or search the materials.
        
        Everything is checked first; nothing changes if any name is wrong.
        """
        if not self.is_connected:
            result = self.connect()
            if not result["success"]:
                return result
        if not assignments:
            if not search:
                return self._result(False, "Give assignments, or search to look up names",
                                    SwErrors.swInvalidInput)
            found = self._similar_materials(search, 40)
            return self._result(True, f"{len(found)} materials like '{search}'",
                                SwErrors.swSuccess, {"density_unit": "kg/m^3",
                                                     "materials": found})
        
        plan, problems, seen = [], [], set()
        for item in assignments:
            match = self._materials().get(item["material"].strip().lower())
            if not match:
                similar = [m["name"] for m in self._similar_materials(item["material"], 6)]
                problems.append(f"no material '{item['material']}'"
                                + (f" (similar: {', '.join(similar)})" if similar else ""))
                continue
            for name in item["parts"]:
                self._target_doc = None
                err = self.use_document(name, activate=False)
                doc, self._target_doc = self._target_doc, None
                if err:
                    problems.append(err["message"])
                elif self._com_get(doc, "GetType") != PART:
                    problems.append(f"{self._get_doc_title(doc)} is not a part")
                elif self._doc_key(doc) in seen:
                    problems.append(f"{self._get_doc_title(doc)} is listed twice")
                elif doc.Extension.ToolboxPartType == TOOLBOX_STANDARD and not include_toolbox:
                    problems.append(f"{self._get_doc_title(doc)} is a shared Toolbox part, used "
                                    "by other projects too (include_toolbox=true to allow)")
                else:
                    seen.add(self._doc_key(doc))
                    plan.append((doc, match[0]))
        if problems:
            return self._result(False, "Nothing changed: " + "; ".join(problems),
                                SwErrors.swInvalidInput)
        
        configs = {} if all_configurations else self._configs_in_use([d for d, _ in plan])
        rows, failed = [], []
        for doc, (material, database, _) in plan:
            names = list(self._com_get(doc, "GetConfigurationNames")) \
                if all_configurations else configs[self._doc_key(doc)]
            old = self._material_of(doc, names[0])
            for config in names:
                doc.SetMaterialPropertyName2(config, database, material)
            title = self._get_doc_title(doc)
            wrong = [c for c in names if (self._material_of(doc, c) or "").lower()
                     != material.lower()]
            if wrong:
                failed.append(f"{title} ({', '.join(wrong)})")
            row = {"part": title, "old": old, "new": self._material_of(doc, names[0]),
                   "configurations": names}
            mass = self._com_get(doc.Extension, "CreateMassProperty")
            if mass is not None:
                row["density"], row["mass_kg"] = round(mass.Density, 1), round(mass.Mass, 6)
            if self._com_get(doc, "IsOpenedReadOnly"):
                row["read_only"] = "cannot be saved"
            rows.append(row)
        data = {"parts": rows, "saved": False}
        if failed:
            return self._result(False, "Material did not take on: " + ", ".join(failed),
                                SwErrors.swUnknownError, data)
        return self._result(True, f"Material set on {len(rows)} part(s), not saved yet",
                            SwErrors.swSuccess, data)
    
    def _material_of(self, doc, config: str) -> Optional[str]:
        return doc.GetMaterialPropertyName2(config, _byref(pythoncom.VT_BSTR, "")) or None
    
    # ========================================================================
    # Measure
    # ========================================================================
    
    def _component(self, doc, name: str):
        """Find a component by instance name, e.g. Plate-1 or Sub-1/Plate-1"""
        wanted = name.strip().lower()
        components = {c.Name2: c for c in doc.GetComponents(False) or []}
        matches = [n for n in components if n.lower() == wanted] or \
                  [n for n in components if n.lower().endswith("/" + wanted)]
        if not matches:
            raise ValueError(f"No component '{name}' - list_components shows the names; "
                             "add the instance number, e.g. Plate-1")
        if len(matches) > 1:
            raise ValueError(f"'{name}' matches {', '.join(sorted(matches)[:6])}"
                             f"{' ...' if len(matches) > 6 else ''} - use the full path")
        return components[matches[0]]
    
    def _measurable(self, doc, item: str) -> Tuple:
        """Resolve "E1", "Plate-1" or "Plate-1:F2" to (entity, component or None)"""
        assembly = self._com_get(doc, "GetType") == ASSEMBLY
        if str(item).upper() in self._refs:
            if assembly:
                raise ValueError(f"Say which component {item} is on, e.g. 'Plate-1:{item}'")
            return self._entity(doc, item), None
        if not assembly:
            raise ValueError(f"Unknown ID '{item}' - get IDs from find_edges or find_faces")
        name, _, ref_id = item.partition(":")
        comp = self._component(doc, name)
        if not ref_id:
            return comp, comp
        part = self._com_get(comp, "GetModelDoc2")
        if part is None:
            raise ValueError(f"{name} is suppressed or not loaded")
        entity = comp.GetCorrespondingEntity(self._entity(part, ref_id))
        if entity is None:
            raise ValueError(f"{ref_id} was not found on {name}")
        return entity, None
    
    def _clearance(self, doc, components) -> Optional[Tuple[float, List, List[str]]]:
        """
        Smallest gap between two components: (meters, closest points, part names)
        
        SolidWorks only measures between parts, so sub-assemblies are compared
        part by part, nearest bounding boxes first.
        """
        sides = []
        for component in components:
            prefix = component.Name2 + "/"
            family = {c.Name2: c for c in doc.GetComponents(False) or []
                      if (c.Name2 + "/").startswith(prefix)}
            parents = {n.rpartition("/")[0] for n in family}
            boxed = [(c, c.GetBox(False, False)) for n, c in family.items()
                     if n not in parents and not self._com_get(c, "IsSuppressed")]
            sides.append([(c, b) for c, b in boxed if b])
        
        def box_gap(p, q):
            return math.hypot(*(max(0.0, p[i] - q[i + 3], q[i] - p[i + 3]) for i in range(3)))
        
        pairs = sorted(((box_gap(p, q), a, b) for a, p in sides[0] for b, q in sides[1]),
                       key=lambda pair: pair[0])
        best = None
        for gap, a, b in pairs:
            if best is not None and (gap >= best[0] or best[0] < 1e-9):
                break
            points = [_byref(pythoncom.VT_VARIANT, None) for _ in range(2)]
            distance = doc.ClosestDistance(a, b, *points)
            if distance is not None and distance >= 0 and (best is None or distance < best[0]):
                best = (distance, [p.value for p in points], [a.Name2, b.Name2])
        return best
    
    def _overlap(self, doc, components) -> Optional[float]:
        """Volume shared by two components in m^3, or None if unknown"""
        manager = None
        try:
            # Interference detection checks only the selected components
            doc.ClearSelection2(True)
            for component in components:
                if not component.Select2(True, 0):
                    return None
            manager = doc.InterferenceDetectionManager
            manager.TreatCoincidenceAsInterference = False
            # Setting this to True makes GetInterferences return nothing at all
            manager.TreatSubAssembliesAsComponents = False
            
            def side(part):
                """Which of the two components a part belongs to"""
                for n, component in enumerate(components):
                    if (part.Name2 + "/").startswith(component.Name2 + "/"):
                        return n
                return None
            
            # Leave out clashes inside one and the same sub-assembly
            return sum(i.Volume for i in self._com_get(manager, "GetInterferences") or []
                       if {side(p) for p in i.Components} == {0, 1})
        except Exception as e:
            logger.debug(f"Overlap check failed: {e}")
            return None
        finally:
            if manager is not None:
                self._com_get(manager, "Done")
            doc.ClearSelection2(True)
    
    def measure(self, items: List[str], unit: str = None) -> Dict:
        """Measure one item, or between two: edges, faces or components."""
        doc, err = self.get_active_doc()
        if err:
            return err
        if not 1 <= len(items) <= 2:
            return self._result(False, "Give one or two items", SwErrors.swInvalidInput)
        try:
            with self._visiting(doc) as doc:
                manager = doc.SelectionManager
                manager._FlagAsMethod("SuspendSelectionList", "ResumeSelectionList2")
                resolved = [self._measurable(doc, i) for i in items]
                manager.SuspendSelectionList()
                try:
                    return self._measure(doc, items, resolved, unit)
                finally:
                    doc.ClearSelection2(True)
                    manager.ResumeSelectionList2(False)
        except ValueError as e:
            return self._result(False, str(e), SwErrors.swInvalidInput)
    
    def _measure(self, doc, items, resolved, unit) -> Dict:
        entities = [e for e, _ in resolved]
        components = [c for _, c in resolved]
        data = {"unit": self._unit_name(unit)}
        
        if len(entities) == 2 and any(components):
            if not all(components):
                raise ValueError("Measure two components, or two faces/edges - not a mix")
            names = sorted(c.Name2 + "/" for c in components)
            if names[1].startswith(names[0]):
                raise ValueError("One of these is the other, or contains it")
            found = self._clearance(doc, components)
            if found is None:
                return self._result(False, "SolidWorks could not measure these components",
                                    SwErrors.swUnknownError)
            distance, points, parts = found
            data["clearance"] = self._out(distance, unit)
            if distance < 1e-9:
                overlap = self._overlap(doc, components)
                if overlap is None:
                    data["contact"] = "touching or overlapping"
                elif overlap > 1e-13:  # 0.0001 mm^3
                    data["contact"] = "overlapping"
                    data["overlap_volume"] = self._volume_out(overlap, unit)
                else:
                    data["contact"] = "touching"
            else:
                data["closest_points"] = [[self._out(v, unit) for v in p] for p in points]
                if parts != [c.Name2 for c in components]:
                    data["closest_parts"] = parts
            return self._result(True, f"Clearance {data['clearance']}{data['unit']}",
                                SwErrors.swSuccess, data)
        
        doc.ClearSelection2(True)
        for n, entity in enumerate(entities):
            if not entity.Select2(n > 0, 0):
                raise ValueError(f"SolidWorks would not select {items[n]}")
        tool = self._com_get(doc.Extension, "CreateMeasure")
        tool._FlagAsMethod("Calculate")
        if not tool.Calculate(_null()):
            return self._result(False, "SolidWorks could not measure these items",
                                SwErrors.swUnknownError)
        
        # The measure tool returns -1 for anything that does not apply
        if len(entities) == 1:
            if tool.Length >= 0:
                data["length"] = self._out(tool.Length, unit)
            if tool.Area >= 0:
                data["area"] = round(tool.Area * self._units.from_meters(1.0, unit) ** 2, 3)
            if tool.Diameter >= 0:
                data["diameter"] = self._out(tool.Diameter, unit)
            if len(data) == 1:
                raise ValueError("Nothing to measure on this item alone - give two items")
        else:
            if tool.CenterDistance >= 0:
                data["center_distance"] = self._out(tool.CenterDistance, unit)
                data["note"] = ("Round items are measured between their centers or axes. "
                                "For clearance, measure the two components")
            elif tool.Distance >= 0:
                data["distance"] = self._out(tool.Distance, unit)
            if tool.Angle >= 0:
                data["angle_deg"] = round(math.degrees(tool.Angle), 4)
            data["parallel"] = bool(tool.IsParallel)
            data["perpendicular"] = bool(tool.IsPerpendicular)
            if tool.IsIntersect:
                data["intersect"] = True
        return self._result(True, " to ".join(items), SwErrors.swSuccess, data)
    
    # ========================================================================
    # Export
    # ========================================================================
    
    def export(self, filepath: str, face: str = None, overwrite: bool = False,
               quality: str = None, unit: str = None) -> Dict:
        """Export the document as STEP or STL, or a flat face as DXF."""
        doc, err = self.get_active_doc()
        if err:
            return err
        extension = os.path.splitext(filepath)[1].lower()
        problem = None
        if extension not in EXPORT_TYPES:
            problem = f"Unsupported type '{extension}' - use {', '.join(EXPORT_TYPES)}"
        elif not os.path.isabs(filepath):
            problem = "Give a full path, including the folder"
        elif os.path.exists(filepath) and not overwrite:
            problem = f"{filepath} already exists - pass overwrite=true to replace it"
        elif self._com_get(doc, "GetType") not in (PART, ASSEMBLY):
            problem = "Only parts and assemblies can be exported"
        elif extension == ".dxf" and self._com_get(doc, "GetType") != PART:
            problem = "DXF export works on a face of a part - pass document with the part's name"
        elif extension == ".dxf" and not self._get_doc_path(doc):
            problem = "Save the part first - SolidWorks needs a saved part for DXF"
        elif face and extension != ".dxf":
            problem = "face only applies to DXF"
        if problem:
            return self._result(False, problem, SwErrors.swInvalidInput)
        
        filepath = os.path.normpath(filepath)
        os.makedirs(os.path.dirname(filepath), exist_ok=True)
        # Write beside the target and swap in, so a failed export cannot
        # destroy an existing file or pass off an old one as new
        base = os.path.splitext(filepath)[0]
        temporary = f"{base}.mcp-export{extension}"
        if os.path.exists(temporary):
            os.remove(temporary)
        try:
            with self._visiting(doc) as doc:
                data = {"path": filepath, "document": self._get_doc_title(doc)}
                if extension == ".dxf":
                    data.update(self._write_dxf(doc, temporary, face, unit))
                elif extension == ".stl":
                    data.update(self._write_stl(doc, temporary, quality, unit))
                else:
                    self._save_copy(doc, temporary)
                    box = self._box(doc)
                    if box:
                        data["size"] = [self._out(box[i + 3] - box[i], unit) for i in range(3)]
                        data["unit"] = self._unit_name(unit)
            os.replace(temporary, filepath)
        except ValueError as e:
            return self._result(False, f"Not exported: {e}", SwErrors.swExportError)
        finally:
            if os.path.exists(temporary):
                os.remove(temporary)
        data["bytes"] = os.path.getsize(filepath)
        return self._result(True, f"Exported {data['document']} to "
                            f"{os.path.basename(filepath)}", SwErrors.swSuccess, data)
    
    def _save_copy(self, doc, path: str) -> None:
        errors, warnings = (_byref(pythoncom.VT_I4, 0) for _ in range(2))
        # 0 = current version, 1 = silent
        ok = doc.Extension.SaveAs(path, 0, 1, _null(), errors, warnings)
        if not ok or errors.value:
            raise ValueError(f"SolidWorks reported error {errors.value}")
        if not os.path.exists(path) or not os.path.getsize(path):
            raise ValueError("SolidWorks reported success but wrote no file")
    
    def _write_stl(self, doc, path: str, quality: Optional[str], unit: str) -> Dict:
        app = self._sw_app
        toggles = {STL_BINARY: True, STL_SHOW_INFO: False,
                   STL_KEEP_POSITION: True, STL_ONE_FILE: True}
        numbers = {STL_UNITS: 0}  # mm
        # Choosing a quality overwrites the user's custom deviation and angle,
        # and "custom" cannot be set directly: it follows from those two values
        custom = {}
        if quality:
            custom = {k: app.GetUserPreferenceDoubleValue(k)
                      for k in (STL_DEVIATION, STL_ANGLE)}
            numbers[STL_QUALITY] = {"coarse": 1, "fine": 2}[quality]
        old_toggles = {k: app.GetUserPreferenceToggle(k) for k in toggles}
        old_numbers = {k: app.GetUserPreferenceIntegerValue(k) for k in numbers}
        try:
            for key, value in toggles.items():
                app.SetUserPreferenceToggle(key, value)
            for key, value in numbers.items():
                app.SetUserPreferenceIntegerValue(key, value)
            self._save_copy(doc, path)
        finally:
            for key, value in old_toggles.items():
                app.SetUserPreferenceToggle(key, value)
            for key, value in old_numbers.items():
                app.SetUserPreferenceIntegerValue(key, value)
            for key, value in custom.items():
                app.SetUserPreferenceDoubleValue(key, value)
        
        with open(path, "rb") as f:
            raw = f.read()
        count = struct.unpack_from("<I", raw, 80)[0]
        low, high = [math.inf] * 3, [-math.inf] * 3
        for offset in range(84, 84 + 50 * count, 50):
            values = struct.unpack_from("<9f", raw, offset + 12)
            for axis in range(3):
                low[axis] = min(low[axis], *values[axis::3])
                high[axis] = max(high[axis], *values[axis::3])
        size = [round(b - a, 3) for a, b in zip(low, high)] if count else None
        box = self._box(doc)
        if not count or (box and any(abs(s - (box[i + 3] - box[i]) * 1000) >
                                     max(0.5, 0.02 * s) for i, s in enumerate(size))):
            raise ValueError(f"the STL is the wrong size ({size} mm)")
        return {"triangles": count, "size": size, "unit": "mm"}
    
    def _write_dxf(self, doc, path: str, face_id: Optional[str], unit: str) -> Dict:
        if face_id:
            face = self._entity(doc, face_id)
            if not self._com_get(self._com_get(face, "GetSurface"), "IsPlane"):
                raise ValueError(f"{face_id} is not flat")
        else:
            flat = [f for b in self._bodies(doc) for f in self._com_get(b, "GetFaces") or []
                    if self._com_get(self._com_get(f, "GetSurface"), "IsPlane")]
            if not flat:
                raise ValueError("the part has no flat face")
            face = max(flat, key=lambda f: self._com_get(f, "GetArea"))
        
        # Drawing axes as seen looking straight at the face from outside
        normal = self._com_get(face, "Normal")
        if abs(normal[1]) > 0.999:
            up = (0.0, 0.0, -math.copysign(1.0, normal[1]))
        else:
            up = [(1.0 if i == 1 else 0.0) - normal[1] * normal[i] for i in range(3)]
        length = math.hypot(*up)
        up = [v / length for v in up]
        right = [up[1] * normal[2] - up[2] * normal[1],
                 up[2] * normal[0] - up[0] * normal[2],
                 up[0] * normal[1] - up[1] * normal[0]]
        box = self._com_get(face, "GetBox")
        alignment = win32com.client.VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_R8,
            [0.0, 0.0, 0.0, *right, *up, *normal])
        
        doc.ClearSelection2(True)
        if not face.Select2(False, 0):
            raise ValueError("SolidWorks would not select the face")
        try:
            # 2 = swExportToDWG_ExportSelectedFacesOrLoops
            ok = doc.ExportToDWG2(path, self._get_doc_path(doc), 2, True, alignment,
                                  False, False, 0, _null())
        finally:
            doc.ClearSelection2(True)
        if not ok or not os.path.exists(path):
            raise ValueError("SolidWorks could not write the DXF")
        
        entities, dxf_unit = self._dxf_summary(path)
        if not entities:
            raise ValueError("the DXF came out empty")
        axis = max(range(3), key=lambda i: abs(normal[i]))
        return {"face": self._make_id(doc, face, "F"),
                "face_normal": [round(v, 4) + 0.0 for v in normal],
                "face_size": [self._out(box[i + 3] - box[i], unit)
                              for i in range(3) if i != axis or abs(normal[axis]) < 0.999],
                "unit": self._unit_name(unit), "entities": entities, "dxf_unit": dxf_unit}
    
    @staticmethod
    def _dxf_summary(path: str) -> Tuple[Dict[str, int], str]:
        """Entity counts and unit of a DXF file"""
        with open(path, errors="replace") as f:
            lines = [line.strip() for line in f]
        pairs = list(zip(lines[::2], lines[1::2]))
        counts, inside, unit = {}, False, "unknown"
        for n, (code, value) in enumerate(pairs):
            if (code, value) == ("9", "$INSUNITS"):
                unit = {"1": "inch", "4": "mm", "5": "cm", "6": "m"}.get(
                    pairs[n + 1][1], "unknown")
            elif (code, value) == ("2", "ENTITIES"):
                inside = True
            elif inside and code == "0":
                if value == "ENDSEC":
                    break
                counts[value] = counts.get(value, 0) + 1
        return counts, unit
