"""
SolidWorks Automation Base
--------------------------
Core automation class with connection management and utility methods.
"""

import os
import time
import logging
import datetime
import traceback
from typing import Optional, Dict, Any, Tuple

# COM imports
import win32com.client
import pythoncom

from ..constants import SwErrors, SwPlanes, SwDocumentTypes, SwViews
from ..config import get_config
from ..utils import UnitConverter, find_solidworks, find_template

logger = logging.getLogger(__name__)


class SolidWorksAutomation:
    """
    Core SolidWorks automation class
    
    Handles connection management, document operations, and provides
    utility methods for all automation tasks.
    """
    
    def __init__(self):
        """Initialize automation instance"""
        self._sw_app = None
        self._connected = False
        self._config = get_config()
        self._units = UnitConverter(self._config.default_unit)
        self._sw_exe_path = None
        
        # Document the current tool call works on (None = the active one)
        self._target_doc = None
        
        # Edge and face IDs: id -> (document key, persistent reference)
        self._refs = {}
        self._ref_ids = {}
        self._ref_counts = {}
        
        # (database timestamps, materials by name)
        self._material_cache = (None, {})
        
        logger.info("SolidWorksAutomation initialized")
    
    # ========================================================================
    # Properties
    # ========================================================================
    
    @property
    def is_connected(self) -> bool:
        """Check if connected to SolidWorks"""
        if not self._connected or self._sw_app is None:
            return False
        
        try:
            # Test connection by accessing a property
            _ = self._sw_app.RevisionNumber
            return True
        except:
            try:
                # Some versions use method instead of property
                _ = self._sw_app.RevisionNumber()
                return True
            except:
                self._connected = False
                self._sw_app = None
                return False
    
    @property
    def units(self) -> UnitConverter:
        """Get unit converter"""
        return self._units
    
    @property
    def app(self):
        """Get SolidWorks application object"""
        return self._sw_app
    
    # ========================================================================
    # Result Helper
    # ========================================================================
    
    def _result(self, success: bool, message: str,
                error_code: SwErrors = SwErrors.swSuccess,
                data: Optional[Dict] = None) -> Dict:
        """
        Create standardized result dictionary
        
        Args:
            success: Operation success status
            message: Human-readable message
            error_code: Error code enum
            data: Optional additional data
        
        Returns:
            Standardized result dictionary
        """
        result = {
            "success": success,
            "message": message,
            "error_code": int(error_code),
            "error_name": error_code.name,
            "timestamp": datetime.datetime.now().isoformat()
        }
        if data:
            result["data"] = data
        return result
    
    # ========================================================================
    # Connection Methods
    # ========================================================================
    
    def _try_connect_com(self) -> bool:
        """
        Try multiple COM connection methods
        
        Returns:
            True if connection successful
        """
        methods = [
            # Method 1: GetObject (running instance)
            lambda: win32com.client.GetObject(Class="SldWorks.Application"),
            # Method 2: Dispatch (creates or gets existing)
            lambda: win32com.client.Dispatch("SldWorks.Application"),
            # Method 3: Dynamic Dispatch
            lambda: win32com.client.dynamic.Dispatch("SldWorks.Application"),
            # Method 4: GetActiveObject
            lambda: win32com.client.GetActiveObject("SldWorks.Application"),
        ]
        
        for i, method in enumerate(methods):
            try:
                logger.debug(f"Trying connection method {i+1}...")
                pythoncom.CoInitialize()
                self._sw_app = method()
                
                if self._sw_app is not None:
                    self._sw_app.Visible = True
                    
                    # Get version (property or method)
                    try:
                        version = self._sw_app.RevisionNumber
                    except:
                        version = self._sw_app.RevisionNumber()
                    
                    logger.info(f"Connected via method {i+1}: {version}")
                    self._connected = True
                    return True
                    
            except Exception as e:
                logger.debug(f"Method {i+1} failed: {e}")
                continue
        
        return False
    
    def connect(self) -> Dict:
        """
        Connect to SolidWorks - launches if not running
        
        Returns:
            Result dictionary with connection status
        """
        try:
            logger.info("=== Connecting to SolidWorks ===")
            
            # Step 1: Try connecting to running instance
            if self._try_connect_com():
                try:
                    version = self._sw_app.RevisionNumber
                except:
                    version = self._sw_app.RevisionNumber()
                
                return self._result(True, f"Connected to SolidWorks {version}",
                                  SwErrors.swSuccess,
                                  {"version": str(version), "launched": False})
            
            # Step 2: Find SolidWorks executable
            if self._sw_exe_path is None:
                if self._config.exe_path != "auto":
                    self._sw_exe_path = self._config.exe_path
                else:
                    self._sw_exe_path = find_solidworks()
            
            if not self._sw_exe_path or not os.path.exists(self._sw_exe_path):
                return self._result(False,
                    f"SolidWorks not found. Set exe_path in config or install SolidWorks.",
                    SwErrors.swSolidWorksNotFound)
            
            # Step 3: Launch SolidWorks
            logger.info(f"Launching SolidWorks: {self._sw_exe_path}")
            os.startfile(self._sw_exe_path)
            
            # Step 4: Wait for SolidWorks to start
            logger.info("Waiting for SolidWorks startup...")
            max_wait = self._config.startup_timeout
            retry_interval = self._config.connection_retry_interval
            start_time = time.time()
            
            while time.time() - start_time < max_wait:
                time.sleep(retry_interval)
                elapsed = int(time.time() - start_time)
                logger.debug(f"Connection attempt at {elapsed}s...")
                
                if self._try_connect_com():
                    try:
                        version = self._sw_app.RevisionNumber
                    except:
                        version = self._sw_app.RevisionNumber()
                    
                    logger.info(f"Connected after {elapsed}s")
                    return self._result(True,
                        f"Launched and connected to SolidWorks {version} (took {elapsed}s)",
                        SwErrors.swSuccess,
                        {"version": str(version), "launched": True, "startup_time": elapsed})
            
            return self._result(False,
                f"Timeout after {max_wait}s. Close any dialogs and try again.",
                SwErrors.swConnectionError)
            
        except Exception as e:
            logger.error(f"Connection error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Connection error: {e}",
                              SwErrors.swConnectionError)
    
    def disconnect(self) -> Dict:
        """
        Disconnect from SolidWorks (does not close SolidWorks)
        
        Returns:
            Result dictionary
        """
        self._sw_app = None
        self._connected = False
        logger.info("Disconnected from SolidWorks")
        return self._result(True, "Disconnected from SolidWorks")
    
    # ========================================================================
    # Document Methods
    # ========================================================================
    
    def get_active_doc(self) -> Tuple[Any, Optional[Dict]]:
        """
        Get active document with auto-connect
        
        Returns:
            Tuple of (document, error_result)
            - If successful: (document, None)
            - If failed: (None, error_dict)
        """
        if not self.is_connected:
            result = self.connect()
            if not result["success"]:
                return None, result
        
        if self._target_doc is not None:
            return self._target_doc, None
        
        doc = self._sw_app.ActiveDoc
        if doc is None:
            return None, self._result(False,
                "No document open. Use create_new_part first.",
                SwErrors.swNoActiveDocument)
        
        return doc, None
    
    def _open_documents(self):
        """Every loaded document, including parts loaded by an assembly"""
        doc = self._com_get(self._sw_app, "GetFirstDocument")
        while doc is not None:
            yield doc
            doc = self._com_get(doc, "GetNext")
    
    def use_document(self, name: str, activate: bool) -> Optional[Dict]:
        """
        Point the current tool call at a loaded document.
        
        Args:
            name: File name (with or without extension) or full path
            activate: Also make it the active document, as edits need
        
        Returns:
            None if successful, otherwise an error result
        """
        if not self.is_connected:
            result = self.connect()
            if not result["success"]:
                return result
        
        wanted = name.strip().lower()
        exact, stems = [], []
        for doc in self._open_documents():
            title = self._get_doc_title(doc).lower()
            path = self._get_doc_path(doc).lower()
            if wanted in (title, path, os.path.basename(path)):
                exact.append(doc)
            elif wanted in (os.path.splitext(title)[0],
                            os.path.splitext(os.path.basename(path))[0]):
                stems.append(doc)
        matches = exact or stems
        if len(matches) != 1:
            return self._result(False,
                f"Document '{name}' is not open - use open_document first" if not matches
                else f"'{name}' matches several open documents: "
                     + ", ".join(self._get_doc_title(d) for d in matches),
                SwErrors.swInvalidInput)
        doc = matches[0]
        
        if activate:
            err = self._activate(doc)
            if err:
                return err
            doc = self._sw_app.ActiveDoc
        self._target_doc = doc
        return None
    
    def _activate(self, doc) -> Optional[Dict]:
        """Make doc the active document. Returns None, or an error result."""
        title = self._get_doc_title(doc)
        active = self._sw_app.ActiveDoc
        if active is not None and self._get_doc_title(active) == title:
            return None
        
        errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        # 1 = swDontRebuildActiveDoc
        self._sw_app.ActivateDoc3(title, False, 1, errors)
        active = self._sw_app.ActiveDoc
        if active is None or self._get_doc_title(active) != title:
            return self._result(False,
                f"Could not make {title} the active document (error {errors.value})",
                SwErrors.swFileLoadError)
        return None
    
    @staticmethod
    def _com_get(obj, name: str):
        """
        Read a zero-argument COM member that pywin32 may expose either as a
        property (late binding) or as a method (early binding).
        
        COM objects are themselves callable, so callable() alone is not enough:
        calling one invokes its default member and raises "Member not found".
        """
        value = getattr(obj, name)
        if callable(value) and not hasattr(value, "_oleobj_"):
            value = value()
        return value
    
    def _get_doc_title(self, doc) -> str:
        """Get document title (handles property/method difference)"""
        try:
            title = doc.GetTitle
            if callable(title):
                return title()
            return title
        except:
            return "Unknown"
    
    def _get_doc_path(self, doc) -> str:
        """Get document path (handles property/method difference)"""
        try:
            path = doc.GetPathName
            if callable(path):
                return path()
            return path
        except:
            return ""
