"""
SolidWorks Feature Operations
-----------------------------
Create 3D features: extrude, cut, fillet, chamfer, etc.

Version: 4.0.0 (Fixed for SolidWorks 2025 - v33)
Author: Samsaam Ali Baig

Fixes v4.0.0:
- FeatureExtrusion2 now uses correct 23 parameters for SW 2025
- Proper sketch close + select before extrude (fixes multi-profile sketches)
- Property vs method fixes (FirstFeature, GetNextFeature, GetTypeName2)
- Added _find_last_sketch helper for reliable sketch selection
- Added _get_sketch_info helper for better error diagnostics
- Better error messages with sketch profile count
"""

import logging
import traceback
from typing import Optional, Dict

import win32com.client
import pythoncom

from ..constants import SwErrors, SwEndConditions

logger = logging.getLogger(__name__)


class FeatureOperations:
    """
    Mixin class for feature operations
    
    Requires parent class to have:
    - get_active_doc(): Document access method
    - _result(): Result factory method
    - _units: UnitConverter instance
    """
    
    # ========================================================================
    # Helper Methods
    # ========================================================================
    
    def _find_last_sketch(self, doc) -> Optional[str]:
        """
        Find the name of the last sketch in the feature tree.
        Uses properties (not method calls) for SW 2025 compatibility.
        
        Returns:
            Sketch name string or None
        """
        last_sketch = None
        try:
            feat = doc.FirstFeature
            while feat is not None:
                try:
                    feat_type = feat.GetTypeName2
                    if feat_type == "ProfileFeature":
                        last_sketch = feat.Name
                except:
                    pass
                try:
                    feat = feat.GetNextFeature
                except:
                    break
        except Exception as e:
            logger.debug(f"_find_last_sketch error: {e}")
        return last_sketch
    
    def _get_sketch_info(self, doc) -> Dict:
        """
        Get diagnostic info about sketches in the document.
        Useful for error messages.
        
        Returns:
            Dict with sketch_count, sketch_names, has_active_sketch
        """
        info = {
            "sketch_count": 0,
            "sketch_names": [],
            "has_active_sketch": False,
            "feature_count": 0
        }
        try:
            # Check if sketch is active
            try:
                active_sketch = doc.SketchManager.ActiveSketch
                info["has_active_sketch"] = active_sketch is not None
            except:
                pass
            
            # Count sketches and features
            feat = doc.FirstFeature
            while feat is not None:
                try:
                    feat_type = feat.GetTypeName2
                    info["feature_count"] += 1
                    if feat_type == "ProfileFeature":
                        info["sketch_count"] += 1
                        info["sketch_names"].append(feat.Name)
                except:
                    pass
                try:
                    feat = feat.GetNextFeature
                except:
                    break
        except Exception as e:
            logger.debug(f"_get_sketch_info error: {e}")
        return info
    
    def _close_and_select_sketch(self, doc, sketch: str = None) -> tuple:
        """
        Close the open sketch, if any, and select the one to use.
        
        Without a name that is the sketch being edited, else the last one in
        the tree, provided no feature uses it yet.
        
        Returns:
            Tuple of (success: bool, sketch_name: str, error_msg: str)
        """
        try:
            open_name = None
            active_sketch = doc.SketchManager.ActiveSketch
            if active_sketch is not None:
                open_name = active_sketch.Name
                doc.SketchManager.InsertSketch(True)
            
            doc.ClearSelection2(True)
            
            sketches = {f.Name: f for f in self._features(doc)
                        if self._com_get(f, "GetTypeName2") == "ProfileFeature"}
            if not sketches:
                return False, "", "No sketch found in feature tree"
            
            if sketch:
                name = next((n for n in sketches if n.lower() == sketch.strip().lower()), None)
                if name is None:
                    return False, sketch, f"No sketch named '{sketch}'"
            elif open_name:
                name = open_name
                if name not in sketches:
                    return False, name, f"Sketch '{name}' is empty"
            else:
                name = list(sketches)[-1]
                users = [c.Name for c in
                         self._com_get(sketches[name], "GetChildren") or []]
                if users:
                    return False, name, (
                        f"The last sketch, '{name}', is already used by "
                        f"{', '.join(users)}. Pass sketch='{name}' to use it again, "
                        "or name another sketch")
            
            if not sketches[name].Select2(False, 0):
                return False, name, f"Could not select sketch '{name}'"
            return True, name, ""
            
        except Exception as e:
            return False, "", f"Error in sketch selection: {e}"
    
    # ========================================================================
    # Extrude
    # ========================================================================
    
    def extrude_sketch(self, depth: float = 10, both_directions: bool = False,
                       unit: str = None, sketch: str = None,
                       reverse: bool = False) -> Dict:
        """
        Extrude the active sketch (Boss-Extrude)
        FIXED v4.0: Properly closes sketch, selects it, uses 23-param FeatureExtrusion2
        
        Args:
            depth: Extrusion depth
            both_directions: Extrude in both directions (mid-plane)
            unit: Unit for depth
            sketch: Name of the sketch to use (default: the open or last one)
            reverse: Extrude the other way
        
        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            # Convert depth to meters
            depth_m = self._units.to_meters(depth, unit)
            unit_str = unit or self._units.default_unit.value
            
            # Step 1: Close sketch and select it
            success, sketch_name, error_msg = self._close_and_select_sketch(doc, sketch)
            volume = self._volume(doc)
            if not success:
                sketch_info = self._get_sketch_info(doc)
                return self._result(False,
                    f"Extrusion failed: {error_msg}. "
                    f"Sketches: {sketch_info['sketch_names']}",
                    SwErrors.swFeatureError)
            
            # Step 2: Determine end condition
            end_cond = 6 if both_directions else 0  # 6=MidPlane, 0=Blind
            
            # Step 3: Try extrusion methods
            feat = None
            method_used = ""
            
            # Method 1: FeatureExtrusion2 with 23 params (SW 2025 / v33)
            try:
                feat = doc.FeatureManager.FeatureExtrusion2(
                    True,           # Sd - single direction
                    False,          # Flip
                    reverse,        # Dir - direction
                    end_cond,       # T1 - end condition (0=Blind, 6=MidPlane)
                    0,              # T2 - end condition 2
                    depth_m,        # D1 - depth
                    depth_m,        # D2 - depth 2
                    False,          # Dchk1 - draft on/off
                    False,          # Dchk2 - draft on/off 2
                    False,          # Ddir1 - draft outward
                    False,          # Ddir2 - draft outward 2
                    0.0,            # Dang1 - draft angle (radians)
                    0.0,            # Dang2 - draft angle 2
                    False,          # OffsetReverse1
                    False,          # OffsetReverse2
                    False,          # TranslateSurface1
                    False,          # TranslateSurface2
                    True,           # Merge - merge result
                    True,           # UseFeatScope
                    True,           # UseAutoSelect
                    0,              # T0 - start condition
                    0.0,            # StartOffset
                    False           # FlipStartOffset
                )
                if feat:
                    method_used = "FeatureExtrusion2_23p"
            except Exception as e:
                logger.debug(f"FeatureExtrusion2 (23p) failed: {e}")
            
            # Method 2: FeatureExtrusion2 with 20 params (older SW versions)
            if feat is None:
                try:
                    feat = doc.FeatureManager.FeatureExtrusion2(
                        True, False, reverse, end_cond, 0,
                        depth_m, depth_m,
                        False, False, False, False,
                        0.0, 0.0,
                        False, False, False,
                        True, True, True, True
                    )
                    if feat:
                        method_used = "FeatureExtrusion2_20p"
                except Exception as e:
                    logger.debug(f"FeatureExtrusion2 (20p) failed: {e}")
            
            # Method 3: FeatureExtrusion3 (some SW versions)
            if feat is None:
                try:
                    feat = doc.FeatureManager.FeatureExtrusion3(
                        True, False, reverse, end_cond, 0,
                        depth_m, 0,
                        False, False, False, False,
                        0.0, 0.0,
                        False, False, False,
                        True, True, True,
                        0, 0.0, False
                    )
                    if feat:
                        method_used = "FeatureExtrusion3"
                except Exception as e:
                    logger.debug(f"FeatureExtrusion3 failed: {e}")
            
            if feat is None:
                sketch_info = self._get_sketch_info(doc)
                return self._result(False,
                    f"Extrusion failed on sketch '{sketch_name}'. "
                    f"Ensure sketch has a closed profile (circle, rectangle, etc). "
                    f"Sketches in model: {sketch_info['sketch_names']}",
                    SwErrors.swFeatureError,
                    {"sketch_name": sketch_name, "diagnostics": sketch_info})
            
            direction = "both directions (mid-plane)" if both_directions else "one direction"
            
            return self._result(True,
                f"{feat.Name}: extruded {depth}{unit_str} ({direction})",
                SwErrors.swSuccess,
                {"feature": feat.Name, "sketch": sketch_name,
                 **self._volume_change(volume, doc, unit)})
            
        except Exception as e:
            logger.error(f"Extrude error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
    
    # ========================================================================
    # Cut Extrude
    # ========================================================================
    
    def cut_extrude(self, depth: float = 10, through_all: bool = False,
                    both_directions: bool = False, unit: str = None,
                    sketch: str = None, reverse: bool = False) -> Dict:
        """
        Cut extrude (remove material)
        FIXED v4.0: Proper sketch handling and parameter counts
        
        Args:
            depth: Cut depth (ignored if through_all=True)
            through_all: Cut through entire model
            both_directions: Cut in both directions
            unit: Unit for depth
            sketch: Name of the sketch to use (default: the open or last one)
            reverse: Cut the other way
        
        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            # Convert depth to meters
            depth_m = self._units.to_meters(depth, unit)
            unit_str = unit or self._units.default_unit.value
            
            # Step 1: Close sketch and select it
            success, sketch_name, error_msg = self._close_and_select_sketch(doc, sketch)
            volume = self._volume(doc)
            if not success:
                sketch_info = self._get_sketch_info(doc)
                return self._result(False,
                    f"Cut failed: {error_msg}. "
                    f"Sketches: {sketch_info['sketch_names']}",
                    SwErrors.swFeatureError)
            
            # Determine end condition
            single_direction = True
            end_cond_2 = 0
            if through_all:
                end_cond = 1  # swEndCondThroughAll
                if both_directions:
                    # Needs a second direction that is also through all
                    single_direction = False
                    end_cond_2 = 1
                cut_depth = 0
            else:
                if both_directions:
                    end_cond = 6  # swEndCondMidPlane
                else:
                    end_cond = 0  # swEndCondBlind
                cut_depth = depth_m
            
            feat = None
            method_used = ""
            
            # Method 1: FeatureCut3 (26 params - most reliable for SW 2025)
            # Verified working parameter signature from SolidWorks API testing
            try:
                feat = doc.FeatureManager.FeatureCut3(
                    single_direction,  # Sd - single direction
                    False,          # Flip
                    reverse,        # Dir
                    end_cond,       # T1 - end condition
                    end_cond_2,     # T2 - end condition 2
                    cut_depth,      # D1 - depth
                    0,              # D2 - depth 2
                    False, False,   # Dchk1, Dchk2 - draft on/off
                    False, False,   # Ddir1, Ddir2 - draft direction
                    0.0, 0.0,       # Dang1, Dang2 - draft angle
                    False, False,   # OffsetReverse1, OffsetReverse2
                    False, False,   # TranslateSurface1, TranslateSurface2
                    False, False, False,  # NormalCut, UseFeatScope, UseAutoSelect
                    False, False, False,  # AssemblyFeatureScope, AutoSelectComponents, PropagateFeatureToParts
                    0,              # T0 - start condition
                    0.0,            # StartOffset
                    False           # FlipStartOffset
                )
                if feat:
                    method_used = "FeatureCut3"
            except Exception as e:
                logger.debug(f"FeatureCut3 (26p) failed: {e}")
            
            # Method 2: FeatureCut4 (SW 2014+ - may need different param count)
            if feat is None:
                try:
                    feat = doc.FeatureManager.FeatureCut4(
                        single_direction,  # Sd
                        False,          # Flip
                        reverse,        # Dir
                        end_cond,       # T1
                        end_cond_2,     # T2
                        cut_depth,      # D1
                        0,              # D2
                        False, False,   # Dchk1, Dchk2
                        False, False,   # Ddir1, Ddir2
                        0.0, 0.0,       # Dang1, Dang2
                        False, False,   # OffsetReverse1, OffsetReverse2
                        False, False,   # TranslateSurface1, TranslateSurface2
                        False, False, False,  # NormalCut, UseFeatScope, UseAutoSelect
                        False, False, False,  # AssemblyFeatureScope, AutoSelectComponents, PropagateFeatureToParts
                        0,              # T0
                        0.0,            # StartOffset
                        False,          # FlipStartOffset
                        False           # OptimizeGeometry (extra param in Cut4)
                    )
                    if feat:
                        method_used = "FeatureCut4"
                except Exception as e:
                    logger.debug(f"FeatureCut4 failed: {e}")
            
            if feat is None:
                return self._result(False,
                    f"Cut failed on sketch '{sketch_name}'. "
                    f"It needs a closed profile that meets the solid in the cut "
                    f"direction - try reverse={str(not reverse).lower()}",
                    SwErrors.swFeatureError,
                    {"sketch_name": sketch_name})
            
            cut_type = "through all" if through_all else f"{depth}{unit_str}"
            
            return self._result(True, f"{feat.Name}: cut {cut_type}",
                              SwErrors.swSuccess,
                              {"feature": feat.Name, "sketch": sketch_name,
                               **self._volume_change(volume, doc, unit)})
            
        except Exception as e:
            logger.error(f"Cut extrude error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
    
    # ========================================================================
    # Fillet
    # ========================================================================
    
    def fillet_edges(self, radius: float = 2, unit: str = None,
                     edges: list = None) -> Dict:
        """
        Add fillet to edges
        
        Args:
            radius: Fillet radius
            unit: Unit for radius
            edges: IDs from find_edges (or find_faces, for all edges of a face).
                   Uses the current selection if omitted
        
        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            radius_m = self._units.to_meters(radius, unit)
            
            try:
                count = self._select_for_feature(doc, edges)
            except ValueError as e:
                return self._result(False, f"Fillet not created: {e}",
                                  SwErrors.swSelectionError)
            volume = self._volume(doc)
            
            feat = None
            method_used = ""
            
            # Method 1: FeatureFillet3
            try:
                feat = doc.FeatureManager.FeatureFillet3(
                    195, radius_m, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0  # 14 args
                )
                if feat:
                    method_used = "FeatureFillet3"
            except Exception as e:
                logger.debug(f"FeatureFillet3 failed: {e}")
            
            # Method 2: SimpleFillet
            if feat is None:
                try:
                    feat = doc.FeatureManager.SimpleFillet(radius_m, True, True, True)
                    if feat:
                        method_used = "SimpleFillet"
                except Exception as e:
                    logger.debug(f"SimpleFillet failed: {e}")
            
            if feat is None:
                return self._result(False,
                    f"SolidWorks could not fillet these {count} item(s) at this radius - "
                    "try a smaller radius or fewer edges",
                    SwErrors.swFeatureError)
            
            unit_str = unit or self._units.default_unit.value
            
            return self._result(True, f"{feat.Name}: r={radius}{unit_str} on {count} item(s)",
                              SwErrors.swSuccess,
                              {"feature": feat.Name,
                               **self._volume_change(volume, doc, unit)})
            
        except Exception as e:
            logger.error(f"Fillet error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
    
    # ========================================================================
    # Chamfer
    # ========================================================================
    
    def chamfer_edges(self, distance: float = 2, angle: float = 45,
                      unit: str = None, edges: list = None) -> Dict:
        """
        Add chamfer to edges
        
        Args:
            distance: Chamfer distance
            angle: Chamfer angle in degrees
            unit: Unit for distance
            edges: IDs from find_edges. Uses the current selection if omitted
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            import math
            dist_m = self._units.to_meters(distance, unit)
            angle_rad = math.radians(angle)
            
            try:
                count = self._select_for_feature(doc, edges)
            except ValueError as e:
                return self._result(False, f"Chamfer not created: {e}",
                                  SwErrors.swSelectionError)
            volume = self._volume(doc)
            
            feat = None
            
            try:
                feat = doc.FeatureManager.InsertFeatureChamfer(
                    4,          # Options - tangent propagation
                    1,          # ChamferType - angle/distance
                    dist_m, angle_rad,
                    0,          # OtherDist
                    0, 0, 0     # Vertex chamfer distances
                )
            except Exception as e:
                logger.debug(f"InsertFeatureChamfer failed: {e}")
            
            if feat is None:
                return self._result(False,
                    f"SolidWorks could not chamfer these {count} item(s) at this size",
                    SwErrors.swFeatureError)
            
            unit_str = unit or self._units.default_unit.value
            
            return self._result(True, f"{feat.Name}: {distance}{unit_str} x {angle}\u00b0 on {count} item(s)",
                              SwErrors.swSuccess,
                              {"feature": feat.Name,
                               **self._volume_change(volume, doc, unit)})
            
        except Exception as e:
            logger.error(f"Chamfer error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
    
    # ========================================================================
    # List Features (FIXED: properties not methods)
    # ========================================================================
    
    def list_features(self) -> Dict:
        """
        List all features in the active document
        FIXED v4.0: Uses properties (FirstFeature, GetNextFeature, GetTypeName2)
        instead of method calls for SW 2025 compatibility.
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            features = []
            
            # FIXED: Use property access, not method calls
            feat = doc.FirstFeature
            
            while feat is not None:
                try:
                    name = feat.Name
                    # FIXED: GetTypeName2 is a property in SW 2025
                    feat_type = feat.GetTypeName2
                    
                    features.append({
                        "name": name,
                        "type": feat_type,
                    })
                except:
                    pass
                
                # FIXED: GetNextFeature is a property in SW 2025
                try:
                    feat = feat.GetNextFeature
                except:
                    break
            
            return self._result(True, f"{len(features)} features found",
                              SwErrors.swSuccess,
                              {"features": features, "count": len(features)})
            
        except Exception as e:
            logger.error(f"List features error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)
    
    # ========================================================================
    # Edge Selection Helper
    # ========================================================================
    
    def select_edge(self, edge_index: int = 1) -> Dict:
        """
        Select an edge by index
        Note: Use execute_python for precise edge selection
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err
            
            doc.ClearSelection2(True)
            
            return self._result(True, "Use execute_python for edge selection",
                              SwErrors.swSuccess)
            
        except Exception as e:
            return self._result(False, f"Error: {e}", SwErrors.swSelectionError)
