"""
PDF Concatenation Tool - GUI Application
Version 2.1 (March 31, 2026)

A high-performance PDF concatenation tool with parallel processing capabilities.
Processes ZIP files containing PDFs and merges them into single output files.

================================================================================
                          ARCHITECTURE OVERVIEW
================================================================================

PARALLEL PROCESSING - 4-WORKER DUAL-LANE ARCHITECTURE:
    - 2 Primary Workers (Heavy): Handle large files (≥200 MB)
    - 2 Quick Workers (Light): Handle small files (<200 MB)
    - RAM Budget: 40% total for shared VMs (configurable)
    - Dynamic queue rebalancing for optimal throughput

SHARED VM MODE (v2.1):
    - Exclusive mode: Large files (≥200 MB) block other workers
    - Skip linearization: Huge files (≥800 MB) skip to avoid RAM spikes
    - Smart memory estimation: 5.5× for files ≥500 MB
    - Reduced RAM budget (40%) leaves headroom for other VM users

GUI COMPONENTS:
    - Two-tab interface: File Processing + Performance Monitor
    - Real-time progress tracking with elapsed timer
    - Smart Summary: completed files at top, processing at bottom
    - Auto-scroll pauses when user scrolls up manually
    - Collapsible Summary and Log sections
    - Live worker status display with file sizes

SECURITY FEATURES:
    - ZIP Slip prevention (path traversal protection)
    - Input validation (size, format, magic bytes)
    - Rotating file logger for audit trail
    - Config injection prevention

================================================================================
                            ZIP STRUCTURE EXPECTED
================================================================================

├── Main.pdf (with existing bookmarks)
├── Form Attachments/           (PDFs inserted under "Form Schedule" bookmark)
├── Rate-Rule Attachments/      (PDFs inserted under "Rate/Rule Schedule" bookmark)
├── Supporting Document Attachments/ (PDFs inserted under "Supporting Document Schedules" bookmark)
└── User Usage Agreement Attachments/ (SKIPPED)

================================================================================
                            PROCESSING RULES
================================================================================

- PDFs from attachment folders are inserted at specific positions based on bookmarks
- Sub-bookmarks are created under parent bookmark with PDF filenames
- All existing bookmarks from main PDF and inserted PDFs are retained
- ERROR if attachment folder exists but required parent bookmark is missing

================================================================================
                               FEATURES
================================================================================

- GUI with progress bar and file list
- Multiple input methods (file picker, folder selection)
- Smart timeout based on file size
- Excel report generation with folder name
- Failed ZIP files copied to failed folder
- Configurable via config.ini
- Robust error handling for remote machines
- Shared VM Mode for multi-user environments
"""

# ================================================================================
#                          STANDARD LIBRARY IMPORTS
# ================================================================================
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import tkinter.font as tkfont
import os
import sys
import zipfile
import tempfile
import shutil
import time
import threading
from datetime import datetime
from pathlib import Path
import queue
import configparser
import ctypes
import webbrowser
import logging
from logging.handlers import RotatingFileHandler
import re
from concurrent.futures import ThreadPoolExecutor, as_completed

# ================================================================================
#                          MEMORY MONITORING
# ================================================================================
# psutil is used for RAM monitoring in parallel processing
try:
    import psutil
    HAS_PSUTIL = True
except ImportError:
    HAS_PSUTIL = False

# ================================================================================
#                          SECURITY CONSTANTS
# ================================================================================
# These constants define security limits for file processing
MAX_ATTACHMENT_SIZE = 50 * 1024 * 1024  # 50 MB max attachment size
MAX_ZIP_SIZE = 3 * 1024 * 1024 * 1024  # 3 GB max ZIP size
ZIP_MAGIC_BYTES = b'PK'  # ZIP file magic number (PK signature)

# ================================================================================
#                          PERFORMANCE CONSTANTS
# ================================================================================
# Linearization threshold - skip for small files (faster save)
LINEARIZATION_THRESHOLD_MB = 50  # Skip linearization for files < 50 MB

# Skip linearization for huge files (configurable) - avoids 5GB+ RAM spike
# Linearization uses ~5x output size in RAM during the save phase
SKIP_LINEARIZE_ABOVE_MB = 800  # Will be overridden by config.ini

# ================================================================================
#                   PARALLEL PROCESSING CONSTANTS
# ================================================================================
# 4-Worker Dual-Lane Architecture:
# - 2 Primary Workers (Heavy): Files >= 200 MB
# - 2 Quick Workers (Light): Files < 200 MB
# - Total RAM budget: 40% for shared VMs (configurable)
LARGE_FILE_THRESHOLD_MB = 200  # Files >= 200 MB go to large lane
GLOBAL_RAM_USAGE_PERCENT = 0.40  # 40% of system RAM for shared VMs (configurable)
LARGE_LANE_WORKERS = 2  # 2 workers for large files
SMALL_LANE_WORKERS = 2  # 2 workers for small files
DYNAMIC_REBALANCE_THRESHOLD = 3  # Rebalance if small queue > this and large empty

# Files larger than this should only be processed by the primary (large lane) workers.
RESTRICT_TO_PRIMARY_WORKERS_MB = 100

# If a very large ZIP is being processed, starting additional work in other workers can
# significantly slow it down due to CPU/IO contention. When a ZIP >= this threshold starts,
# other workers will pause starting NEW files until it completes.
HUGE_FILE_THROTTLE_MB = 500

# Shared VM Mode: Exclusive processing for large files
# Files >= this size block ALL other workers while processing
# This ensures large files get maximum resources on shared VMs
EXCLUSIVE_MODE_THRESHOLD_MB = 200  # Will be overridden by config.ini

# ================================================================================
#                          PDF HANDLING
# ================================================================================
# pikepdf is used for PDF manipulation (merge, bookmarks, attachments)
import pikepdf
from pikepdf import Pdf, OutlineItem

# ================================================================================
#                          EXCEL REPORT GENERATION
# ================================================================================
# openpyxl is used for Excel report generation with multiple sheets
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ================================================================================
#                          OPTIONAL DEPENDENCIES
# ================================================================================
# These are optional features that enhance the application but are not required

# System tray (optional) - pystray for system tray icon support
try:
    import pystray
    from PIL import Image, ImageDraw
    HAS_SYSTRAY = True
except ImportError:
    HAS_SYSTRAY = False

# Drag and drop (optional) - tkinterdnd2 for drag-and-drop file support
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

# Windows COM Dialog (more robust for remote/network)
try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


# === SECURITY: Setup File Logging ===
def setup_file_logger():
    """Setup rotating file logger for audit trail"""
    app_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
    log_dir = app_dir / "logs"
    log_dir.mkdir(exist_ok=True)
    
    log_file = log_dir / "pdf_concatenator.log"
    
    logger = logging.getLogger("PDFConcatenator")
    logger.setLevel(logging.INFO)
    
    # Rotating file handler - 5 MB max, keep 3 backups
    handler = RotatingFileHandler(
        log_file, maxBytes=5*1024*1024, backupCount=3, encoding='utf-8'
    )
    handler.setFormatter(logging.Formatter(
        '%(asctime)s - %(levelname)s - %(message)s'
    ))
    logger.addHandler(handler)
    
    return logger

# Initialize file logger
FILE_LOGGER = setup_file_logger()


# === SECURITY: Validate ZIP File ===
def validate_zip_file(filepath):
    """Validate ZIP file before processing - checks magic bytes and size"""
    try:
        # Check file exists
        if not os.path.exists(filepath):
            return False, "File does not exist"
        
        # Check file size
        file_size = os.path.getsize(filepath)
        if file_size > MAX_ZIP_SIZE:
            return False, f"File too large (max {MAX_ZIP_SIZE // (1024*1024)} MB)"
        
        if file_size == 0:
            return False, "File is empty"
        
        # Check magic bytes (ZIP signature)
        with open(filepath, 'rb') as f:
            header = f.read(2)
            if header != ZIP_MAGIC_BYTES:
                return False, "Invalid ZIP file format"
        
        # Verify it's a valid ZIP
        if not zipfile.is_zipfile(filepath):
            return False, "Corrupted or invalid ZIP file"
        
        return True, "Valid"
    except Exception as e:
        return False, f"Validation error: {str(e)}"


# === SECURITY: Safe ZIP Extraction (Prevents ZIP Slip) ===
def safe_extract_zip(zip_path, dest_dir, stop_check=None):
    """Safely extract ZIP file, preventing path traversal attacks (ZIP Slip).

    stop_check: optional callable returning True if extraction should stop.
    """
    dest_path = Path(dest_dir).resolve()
    
    with zipfile.ZipFile(zip_path, 'r') as zf:
        for member in zf.namelist():
            if stop_check and stop_check():
                raise Exception("Stopped by user")
            # Normalize the path and check for path traversal
            member_path = Path(dest_path / member).resolve()
            
            # Security check: ensure extracted path is within destination
            try:
                member_path.relative_to(dest_path)
            except ValueError:
                # Path traversal attempt detected
                FILE_LOGGER.warning(f"ZIP Slip attempt blocked: {member} in {zip_path}")
                raise SecurityError(f"Security violation: Invalid path in ZIP - {member}")
            
            # Check for explicit path traversal patterns (.. at start of any path segment)
            path_parts = member.replace('\\', '/').split('/')
            for part in path_parts:
                if part == '..' or part.startswith('..'):
                    FILE_LOGGER.warning(f"Path traversal blocked: {member} in {zip_path}")
                    raise SecurityError(f"Security violation: Path traversal detected - {member}")
            
            # Extract the member
            zf.extract(member, dest_dir)
    
    FILE_LOGGER.info(f"Safely extracted: {zip_path}")


class SecurityError(Exception):
    """Custom exception for security violations"""
    pass


# === PARALLEL PROCESSING: Memory Monitor ===
class MemoryMonitor:
    """Monitor and control RAM usage for parallel processing"""
    
    def __init__(self):
        # Get system RAM
        if HAS_PSUTIL:
            self.total_ram = psutil.virtual_memory().total
        else:
            self.total_ram = 8 * 1024 * 1024 * 1024  # Default 8 GB
        # Use config value if available, otherwise use constant
        ram_percent = CONFIG.get('global_ram_percent', GLOBAL_RAM_USAGE_PERCENT * 100) / 100.0
        self.global_budget = int(self.total_ram * ram_percent)
        self.global_used = 0
        self._lock = threading.Lock()
        self._cv = threading.Condition(self._lock)
    
    def get_system_info(self):
        """Get current system memory info"""
        if HAS_PSUTIL:
            mem = psutil.virtual_memory()
            return {
                'total': mem.total,
                'available': mem.available,
                'percent_used': mem.percent,
                'process_used': psutil.Process().memory_info().rss
            }
        return {
            'total': self.total_ram,
            'available': self.total_ram // 2,
            'percent_used': 50.0,
            'process_used': 0
        }
    
    def get_budget_info(self):
        """Get global RAM budget info"""
        with self._lock:
            return {
                'global_budget': self.global_budget,
                'global_used': self.global_used,
                'global_percent': (self.global_used / self.global_budget * 100) if self.global_budget > 0 else 0
            }
    
    def can_start_task(self, estimated_size):
        """Check if there's enough global RAM budget to start a task"""
        with self._lock:
            return (self.global_used + estimated_size) <= self.global_budget

    def acquire(self, size, stop_check=None, poll_interval=0.2):
        """Block until there's enough RAM budget, then allocate.

        Returns True if allocated, False if stopped.
        """
        with self._cv:
            while (self.global_used + size) > self.global_budget:
                if stop_check and stop_check():
                    return False
                self._cv.wait(timeout=poll_interval)
            self.global_used += size
            return True
    
    def allocate(self, size):
        """Allocate RAM from the global pool for a task"""
        with self._lock:
            self.global_used += size
    
    def release(self, size):
        """Release RAM back to the global pool when task completes"""
        with self._cv:
            self.global_used = max(0, self.global_used - size)
            self._cv.notify_all()
    
    def reset(self):
        """Reset global RAM usage tracking to zero"""
        with self._lock:
            self.global_used = 0
    
    def get_cpu_usage(self):
        """Get current CPU usage percentage"""
        if HAS_PSUTIL:
            return psutil.cpu_percent(interval=0.1)
        return 0.0
    
    def format_size(self, size_bytes):
        """Format bytes to human-readable string"""
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        elif size_bytes < 1024 * 1024 * 1024:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
        else:
            return f"{size_bytes / (1024 * 1024 * 1024):.2f} GB"


# === PARALLEL PROCESSING: Dual Lane Queue ===
class DualLaneQueue:
    """Manage separate queues for large and small files"""
    
    def __init__(self):
        self.large_threshold = LARGE_FILE_THRESHOLD_MB * 1024 * 1024  # Convert to bytes
        self.large_queue = []  # (path, size) tuples, sorted by size DESC
        self.small_queue = []  # (path, size) tuples, FIFO order
        self._lock = threading.Lock()
        self.total_files = 0
        self.processed_count = 0
    
    def classify_and_add(self, files):
        """Classify files into large/small queues based on file size
        
        Uses fast size-based heuristic for classification:
        - Larger files assumed to have more PDFs = Heavy lane
        - Smaller files = Light lane
        """
        with self._lock:
            self.large_queue.clear()
            self.small_queue.clear()
            self.processed_count = 0
            
            for filepath, size, _ in files:
                # Scan ZIP for PDF count to estimate complexity
                estimated_complexity = self._estimate_complexity(filepath, size)
                
                if estimated_complexity >= self.large_threshold:
                    self.large_queue.append((filepath, size, estimated_complexity))
                else:
                    self.small_queue.append((filepath, size, estimated_complexity))
            
            # Sort large queue by complexity DESC (most complex first)
            self.large_queue.sort(key=lambda x: x[2], reverse=True)
            
            self.total_files = len(self.large_queue) + len(self.small_queue)
    
    def _estimate_complexity(self, filepath, size):
        """Estimate processing complexity using file size heuristic (fast)
        
        Uses file size only to avoid slow ZIP scanning during file loading.
        Larger ZIPs typically contain more PDFs and need more processing.
        """
        # Simple size-based estimation (no ZIP scanning for speed)
        # Larger files get higher expansion ratio assumption
        if size > 100 * 1024 * 1024:  # >100 MB
            return size * 3.5  # Very large = likely many PDFs
        elif size > 50 * 1024 * 1024:  # >50 MB
            return size * 2.5  # Large
        elif size > 20 * 1024 * 1024:  # >20 MB
            return size * 2.0  # Medium
        else:
            return size * 1.5  # Small
    
    def get_next_large(self):
        """Get next file from large queue, or None if empty"""
        with self._lock:
            if self.large_queue:
                item = self.large_queue.pop(0)
                return (item[0], item[1], item[2])  # (filepath, size, complexity)
            return None
    
    def get_next_small(self):
        """Get next file from small queue, or None if empty"""
        with self._lock:
            if self.small_queue:
                item = self.small_queue.pop(0)
                return (item[0], item[1], item[2])  # (filepath, size, complexity)
            return None
    
    def get_next_any(self):
        """Get next file from any queue (for worker reallocation)"""
        with self._lock:
            if self.large_queue:
                item = self.large_queue.pop(0)
                return (item[0], item[1], item[2]), 'large'
            if self.small_queue:
                item = self.small_queue.pop(0)
                return (item[0], item[1], item[2]), 'small'
            return None, None
    
    def mark_processed(self):
        """Increment processed count"""
        with self._lock:
            self.processed_count += 1
    
    def is_empty(self):
        """Check if both queues are empty"""
        with self._lock:
            return len(self.large_queue) == 0 and len(self.small_queue) == 0
    
    def get_stats(self):
        """Get queue statistics"""
        with self._lock:
            # Tuple format is now (filepath, size, complexity)
            large_size = sum(item[1] for item in self.large_queue)
            small_size = sum(item[1] for item in self.small_queue)
            return {
                'large_count': len(self.large_queue),
                'small_count': len(self.small_queue),
                'large_total_size': large_size,
                'small_total_size': small_size,
                'total_files': self.total_files,
                'processed': self.processed_count,
                'remaining': self.total_files - self.processed_count
            }
    
    def rebalance_if_needed(self):
        """Dynamic rebalancing: Move files from small to large queue if needed"""
        with self._lock:
            # If large queue is empty and small queue has more than threshold files
            if len(self.large_queue) == 0 and len(self.small_queue) > DYNAMIC_REBALANCE_THRESHOLD:
                # Move half of small queue (most complex files) to large queue
                files_to_move = len(self.small_queue) // 2
                if files_to_move > 0:
                    # Sort small queue by complexity DESC to pick most complex files
                    self.small_queue.sort(key=lambda x: x[2], reverse=True)
                    # Move most complex files to large queue
                    for _ in range(files_to_move):
                        file_info = self.small_queue.pop(0)
                        self.large_queue.append(file_info)
                    # Resort large queue by complexity DESC
                    self.large_queue.sort(key=lambda x: x[2], reverse=True)
                    return files_to_move
        return 0

    def requeue(self, filepath, size, lane):
        """Put a file back into a queue (used when a worker defers a task)."""
        with self._lock:
            estimated_complexity = self._estimate_complexity(filepath, size)
            if lane == 'large':
                self.large_queue.append((filepath, size, estimated_complexity))
                self.large_queue.sort(key=lambda x: x[2], reverse=True)
            else:
                self.small_queue.insert(0, (filepath, size, estimated_complexity))


# === PARALLEL PROCESSING: Worker Status ===
class WorkerStatus:
    """Track status of a single worker"""
    
    def __init__(self, worker_id, lane):
        self.worker_id = worker_id
        self.lane = lane  # 'large' or 'small'
        self.state = 'idle'  # 'idle', 'processing', 'complete'
        self.current_file = None
        self.current_size = 0
        self.progress = 0
        self.stage = ''  # 'Unzipping', 'Reading', 'Merging', 'Saving', etc.
        self.start_time = 0
        self.files_completed = 0
        self._lock = threading.Lock()
    
    def start_file(self, filepath, size):
        """Mark worker as starting a new file"""
        with self._lock:
            self.state = 'processing'
            self.current_file = os.path.basename(filepath)
            self.current_size = size
            self.progress = 0
            self.stage = 'Starting...'
            self.start_time = time.time()
    
    def update(self, progress, stage):
        """Update progress and stage"""
        with self._lock:
            self.progress = progress
            self.stage = stage
    
    def complete_file(self):
        """Mark current file as complete"""
        with self._lock:
            self.files_completed += 1
            self.state = 'idle'
            self.current_file = None
            self.current_size = 0
            self.progress = 100
            self.stage = 'Idle'
    
    def reset(self):
        """Reset worker to initial state (for clear function)"""
        with self._lock:
            self.state = 'idle'
            self.current_file = None
            self.current_size = 0
            self.progress = 0
            self.stage = ''
            self.start_time = 0
            self.files_completed = 0
    
    def get_status(self):
        """Get current status dict"""
        with self._lock:
            elapsed = time.time() - self.start_time if self.start_time > 0 and self.state == 'processing' else 0
            return {
                'worker_id': self.worker_id,
                'lane': self.lane,
                'state': self.state,
                'current_file': self.current_file,
                'current_size': self.current_size,
                'progress': self.progress,
                'stage': self.stage,
                'elapsed': elapsed,
                'files_completed': self.files_completed
            }


# === SECURITY: Sanitize File Path ===
def sanitize_path(filepath):
    """Sanitize and canonicalize file path"""
    try:
        # Convert to Path object and resolve to absolute
        path = Path(filepath).resolve()
        
        # Check for null bytes (path injection)
        if '\x00' in str(filepath):
            return None
        
        # Return canonical path string
        return str(path)
    except Exception:
        return None


# === SECURITY: Validate Config Values ===
def validate_config_value(key, value, value_type):
    """Validate configuration values to prevent injection"""
    try:
        if value_type == 'int':
            val = int(value)
            # Reasonable bounds for integers
            if key.startswith('window_'):
                return 100 <= val <= 4000
            if key.startswith('timeout_'):
                return 1 <= val <= 60
            return 0 <= val <= 10000
        
        elif value_type == 'color':
            # Validate hex color format
            return bool(re.match(r'^#[0-9A-Fa-f]{6}$', str(value)))
        
        elif value_type == 'string':
            # No null bytes, max length
            return '\x00' not in str(value) and len(str(value)) <= 500
        
        elif value_type == 'bool':
            return isinstance(value, bool) or str(value).lower() in ('true', 'false', '1', '0')
        
        return True
    except Exception:
        return False


def simplify_error(error_msg):
    """Convert technical errors to simple user-friendly messages"""
    error_str = str(error_msg)
    
    if "No such file or directory" in error_str:
        # Extract just the filename from long path
        if "\\" in error_str or "/" in error_str:
            parts = error_str.replace("'", "").split("\\")
            if not parts:
                parts = error_str.replace("'", "").split("/")
            filename = parts[-1] if parts else error_str
            if len(filename) > 60:
                filename = filename[:30] + "..." + filename[-20:]
            return f"File not found: {filename}"
        return "File not found"
    
    if "Permission denied" in error_str:
        return "Permission denied - file may be open or locked"
    
    if "password" in error_str.lower() or "encrypted" in error_str.lower():
        return "Password protected PDF - skipped"
    
    if "corrupt" in error_str.lower() or "invalid" in error_str.lower():
        return "Invalid or corrupted file"
    
    if "memory" in error_str.lower():
        return "Out of memory - file too large"
    
    if "network" in error_str.lower() or "connection" in error_str.lower():
        return "Network error - check connection"
    
    # Generic simplification - take first 80 chars
    if len(error_str) > 80:
        return error_str[:77] + "..."
    
    return error_str


def load_config():
    """Load configuration from config.ini with security validation
    
    Loads settings from config.ini if it exists, otherwise uses defaults.
    All values are validated before use to prevent injection attacks.
    
    Returns:
        dict: Configuration dictionary with validated settings
    """
    config = configparser.ConfigParser()
    app_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
    config_path = app_dir / "config.ini"
    
    # Default values - v2.1 with Shared VM Mode
    defaults = {
        'app_name': 'PDF Concatenation Tool v2.1',
        'window_width': 750,
        'window_height': 700,
        'auto_detect_on_startup': True,
        'input_folder_name': 'files',
        'output_folder_pattern': '{date}_IC',
        'skip_files': ['UsageAgreement.pdf'],
        'timeout_under_50mb': 3,
        'timeout_50_to_100mb': 5,
        'timeout_100_to_200mb': 7,
        'timeout_200_to_500mb': 15,
        'timeout_500mb_to_1gb': 25,
        'timeout_1gb_to_2gb': 45,
        'timeout_over_2gb': 90,
        'create_bookmarks': True,
        'embed_attachments': True,
        'generate_report': True,
        'report_filename_pattern': 'Report_{date}.xlsx',
        'enable_system_tray': True,
        'minimize_to_tray_default': False,
        'primary_color': '#0078D4',
        'success_color': '#107C10',
        'error_color': '#C42B1C',
        'warning_color': '#FFB900',
        'background_color': '#F3F3F3',
        # Parallel processing defaults
        'enable_parallel': True,
        'large_file_threshold_mb': 200,
        # If a heavy ZIP is >= this size, only ONE heavy worker should run it at a time
        # to avoid CPU/IO contention making it slower in batches.
        'huge_file_threshold_mb': 500,
        'large_lane_workers': 2,
        'small_lane_workers': 1,
        'large_lane_ram_percent': 40,
        'small_lane_ram_percent': 5,
        'use_temp_for_large': True,
    }
    
    if config_path.exists():
        try:
            config.read(config_path)
            
            # === SECURITY: Validate and load config values ===
            
            # General settings with validation
            if config.has_option('General', 'app_name'):
                val = config.get('General', 'app_name')
                if validate_config_value('app_name', val, 'string'):
                    defaults['app_name'] = val
            if config.has_option('General', 'window_width'):
                val = config.getint('General', 'window_width')
                if validate_config_value('window_width', val, 'int'):
                    defaults['window_width'] = val
            if config.has_option('General', 'window_height'):
                val = config.getint('General', 'window_height')
                if validate_config_value('window_height', val, 'int'):
                    defaults['window_height'] = val
            
            # Input settings
            if config.has_option('Input', 'auto_detect_on_startup'):
                defaults['auto_detect_on_startup'] = config.getboolean('Input', 'auto_detect_on_startup')
            if config.has_option('Input', 'input_folder_name'):
                val = config.get('Input', 'input_folder_name')
                if validate_config_value('input_folder_name', val, 'string'):
                    defaults['input_folder_name'] = val
            
            # Output settings
            if config.has_option('Output', 'output_folder_pattern'):
                val = config.get('Output', 'output_folder_pattern')
                if validate_config_value('output_folder_pattern', val, 'string'):
                    defaults['output_folder_pattern'] = val
            
            # Processing settings with validation
            if config.has_option('Processing', 'skip_files'):
                val = config.get('Processing', 'skip_files')
                if validate_config_value('skip_files', val, 'string'):
                    defaults['skip_files'] = [f.strip() for f in val.split(',')]
            if config.has_option('Processing', 'timeout_under_50mb'):
                val = config.getint('Processing', 'timeout_under_50mb')
                if validate_config_value('timeout_under_50mb', val, 'int'):
                    defaults['timeout_under_50mb'] = val
            if config.has_option('Processing', 'timeout_50_to_100mb'):
                val = config.getint('Processing', 'timeout_50_to_100mb')
                if validate_config_value('timeout_50_to_100mb', val, 'int'):
                    defaults['timeout_50_to_100mb'] = val
            if config.has_option('Processing', 'timeout_100_to_200mb'):
                val = config.getint('Processing', 'timeout_100_to_200mb')
                if validate_config_value('timeout_100_to_200mb', val, 'int'):
                    defaults['timeout_100_to_200mb'] = val
            if config.has_option('Processing', 'timeout_over_200mb'):
                val = config.getint('Processing', 'timeout_over_200mb')
                if validate_config_value('timeout_over_200mb', val, 'int'):
                    defaults['timeout_over_200mb'] = val
            
            # Feature toggles
            if config.has_option('Bookmarks', 'create_bookmarks'):
                defaults['create_bookmarks'] = config.getboolean('Bookmarks', 'create_bookmarks')
            if config.has_option('Attachments', 'embed_attachments'):
                defaults['embed_attachments'] = config.getboolean('Attachments', 'embed_attachments')
            if config.has_option('Report', 'generate_report'):
                defaults['generate_report'] = config.getboolean('Report', 'generate_report')
            if config.has_option('Report', 'report_filename_pattern'):
                val = config.get('Report', 'report_filename_pattern')
                if validate_config_value('report_filename_pattern', val, 'string'):
                    defaults['report_filename_pattern'] = val
            
            # System tray
            if config.has_option('SystemTray', 'enable_system_tray'):
                defaults['enable_system_tray'] = config.getboolean('SystemTray', 'enable_system_tray')
            if config.has_option('SystemTray', 'minimize_to_tray_default'):
                defaults['minimize_to_tray_default'] = config.getboolean('SystemTray', 'minimize_to_tray_default')
            
            # Appearance - validate color codes
            if config.has_option('Appearance', 'primary_color'):
                val = config.get('Appearance', 'primary_color')
                if validate_config_value('primary_color', val, 'color'):
                    defaults['primary_color'] = val
            if config.has_option('Appearance', 'success_color'):
                val = config.get('Appearance', 'success_color')
                if validate_config_value('success_color', val, 'color'):
                    defaults['success_color'] = val
            if config.has_option('Appearance', 'error_color'):
                val = config.get('Appearance', 'error_color')
                if validate_config_value('error_color', val, 'color'):
                    defaults['error_color'] = val
            if config.has_option('Appearance', 'warning_color'):
                val = config.get('Appearance', 'warning_color')
                if validate_config_value('warning_color', val, 'color'):
                    defaults['warning_color'] = val
            if config.has_option('Appearance', 'background_color'):
                val = config.get('Appearance', 'background_color')
                if validate_config_value('background_color', val, 'color'):
                    defaults['background_color'] = val
            
            # Parallel Processing settings
            if config.has_option('ParallelProcessing', 'enable_parallel'):
                defaults['enable_parallel'] = config.getboolean('ParallelProcessing', 'enable_parallel')
            if config.has_option('ParallelProcessing', 'large_file_threshold_mb'):
                val = config.getint('ParallelProcessing', 'large_file_threshold_mb')
                if 50 <= val <= 2000:  # Reasonable range: 50 MB to 2 GB
                    defaults['large_file_threshold_mb'] = val
            if config.has_option('ParallelProcessing', 'huge_file_threshold_mb'):
                val = config.getint('ParallelProcessing', 'huge_file_threshold_mb')
                if 200 <= val <= 5000:  # 200 MB to 5 GB
                    defaults['huge_file_threshold_mb'] = val
            if config.has_option('ParallelProcessing', 'large_lane_workers'):
                val = config.getint('ParallelProcessing', 'large_lane_workers')
                if 1 <= val <= 4:  # 1-4 workers for large lane
                    defaults['large_lane_workers'] = val
            if config.has_option('ParallelProcessing', 'small_lane_workers'):
                val = config.getint('ParallelProcessing', 'small_lane_workers')
                if 1 <= val <= 2:  # 1-2 workers for small lane
                    defaults['small_lane_workers'] = val
            if config.has_option('ParallelProcessing', 'large_lane_ram_percent'):
                val = config.getint('ParallelProcessing', 'large_lane_ram_percent')
                if 10 <= val <= 60:  # 10-60% RAM for large lane
                    defaults['large_lane_ram_percent'] = val
            if config.has_option('ParallelProcessing', 'small_lane_ram_percent'):
                val = config.getint('ParallelProcessing', 'small_lane_ram_percent')
                if 1 <= val <= 20:  # 1-20% RAM for small lane
                    defaults['small_lane_ram_percent'] = val
            if config.has_option('ParallelProcessing', 'use_temp_for_large'):
                defaults['use_temp_for_large'] = config.getboolean('ParallelProcessing', 'use_temp_for_large')
            
            # Shared VM Mode settings
            if config.has_option('ParallelProcessing', 'global_ram_percent'):
                val = config.getint('ParallelProcessing', 'global_ram_percent')
                if 20 <= val <= 70:  # 20-70% RAM budget
                    defaults['global_ram_percent'] = val
            if config.has_option('ParallelProcessing', 'exclusive_mode_threshold_mb'):
                val = config.getint('ParallelProcessing', 'exclusive_mode_threshold_mb')
                if 0 <= val <= 2000:  # 0 = disabled, up to 2 GB threshold
                    defaults['exclusive_mode_threshold_mb'] = val
            if config.has_option('ParallelProcessing', 'skip_linearize_above_mb'):
                val = config.getint('ParallelProcessing', 'skip_linearize_above_mb')
                if 0 <= val <= 5000:  # 0 = always linearize, up to 5 GB
                    defaults['skip_linearize_above_mb'] = val
                    
        except Exception as e:
            FILE_LOGGER.warning(f"Config load error: {e}")
            print(f"Warning: Could not load config.ini: {e}")
    
    FILE_LOGGER.info("Configuration loaded successfully")
    return defaults


# Load configuration
CONFIG = load_config()


class ProcessingStats:
    """Statistics for each processed file"""
    def __init__(self):
        self.source_file = ""
        self.output_file = ""
        self.output_size = 0
        self.time_seconds = 0.0
        # Stage timings (seconds)
        self.unzip_seconds = 0.0
        self.scan_seconds = 0.0
        self.merge_seconds = 0.0
        self.save_seconds = 0.0
        self.pdfs_appended = 0
        self.pdfs_list = []
        self.attachments_count = 0
        self.attachments_list = []
        self.pages_count = 0  # Total pages in output PDF
        self.status = ""


class PDFConcatenatorApp:
    """
    Main application class for PDF Concatenation Tool v2.1
    
    This class implements a GUI application for batch processing ZIP files
    containing PDFs and merging them into single output files.
    
    Key Features:
        - 4-Worker Dual-Lane parallel processing architecture
        - Real-time progress tracking with Performance Monitor tab
        - Shared VM Mode: exclusive processing for large files
        - Smart memory estimation (5.5× for ≥500 MB files)
        - Skip linearization for huge files (≥800 MB)
        - RAM budget management (40% for shared VMs)
        - Smart summary: completed at top, processing at bottom
        - Failed file recovery (copies to failed subfolder)
        - Excel report generation with folder name support
    
    Attributes:
        parallel_enabled (bool): Whether parallel processing is enabled
        memory_monitor (MemoryMonitor): RAM budget tracker
        dual_queue (DualLaneQueue): Queue manager for file classification
        worker_statuses (dict): Status tracker for all 4 workers
    """
    # Colors (loaded from config)
    PRIMARY_COLOR = CONFIG.get('primary_color', "#0078D4")
    SUCCESS_COLOR = CONFIG.get('success_color', "#107C10")
    ERROR_COLOR = CONFIG.get('error_color', "#C42B1C")
    WARNING_COLOR = CONFIG.get('warning_color', "#FFB900")
    BG_COLOR = CONFIG.get('background_color', "#F3F3F3")
    
    def __init__(self, root):
        """Initialize the PDF Concatenator application
        
        Args:
            root: tkinter root window
        """
        self.root = root
        self.root.title(CONFIG.get('app_name', "PDF Concatenation Tool v2.1"))
        self.root.geometry(f"{CONFIG.get('window_width', 750)}x{CONFIG.get('window_height', 700)}")
        self.root.minsize(650, 500)
        self.root.configure(bg=self.BG_COLOR)

        # Ensure Tk has sane, Windows-available default fonts.
        # This prevents Tk from falling back to Helvetica/Helvetica-Bold on machines
        # where those fonts are unavailable (which can cause warnings and missing glyphs).
        self._configure_tk_named_fonts()
        
        # Config
        self.config = CONFIG
        
        # State
        self.file_list = []  # List of (path, size, status)
        self.is_processing = False
        self.stop_requested = False
        self.closing = False  # Flag to stop scheduled tasks when closing
        self.output_folder = None
        self.all_stats = []
        self.log_queue = queue.Queue()
        self.log_entries = []  # Store all log entries for Excel report
        self.ram_monitoring_logs = []  # Store RAM snapshots for Excel report
        self.tray_icon = None
        self.minimized_to_tray = False
        self.selected_folder_name = None  # Track folder name for output naming
        self.input_folder_path = None  # Track input folder for output location
        
        # Timing
        self.processing_start_time = 0
        self.total_processing_time = 0
        self.elapsed_timer_id = None
        
        # Parallel Processing Components
        self.parallel_enabled = CONFIG.get('enable_parallel', True)
        self.memory_monitor = MemoryMonitor()
        self.dual_queue = DualLaneQueue()
        self.worker_statuses = {
            'large_1': WorkerStatus('large_1', 'large'),
            'large_2': WorkerStatus('large_2', 'large'),
            'small_1': WorkerStatus('small_1', 'small'),
            'small_2': WorkerStatus('small_2', 'small')
        }
        self.worker_threads = {}
        self.worker_update_timer_id = None

        self.live_memory_timer_id = None  # For live RAM monitoring when idle

        # (Huge-file throttle removed to avoid reducing batch throughput)

        # Adaptive heavy concurrency: if a very large ZIP is being processed in the heavy lane,
        # prevent the other heavy worker from starting another very large heavy job concurrently.
        self._huge_heavy_lock = threading.Lock()
        self._huge_heavy_owner = None
        self._huge_heavy_active = threading.Event()
        
        # Shared VM Mode: Exclusive processing for large files
        # When a large file (>= threshold) is processing, ALL other workers pause
        self._exclusive_lock = threading.Lock()
        self._exclusive_active = threading.Event()
        self._exclusive_owner = None
        
        # Get app directory
        self.app_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
        
        # Setup UI
        self.setup_ui()
        self.setup_bindings()
        
        # Start log processor
        self.process_log_queue()
        
        # Start live memory monitoring
        self.start_live_memory_refresh()
        
        # Handle window close
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def _configure_tk_named_fonts(self):
        """Configure Tk named fonts to avoid missing-font warnings.

        Some environments (notably Windows + certain Tk builds) will emit warnings like:
        "Cannot find or create the font 'Helvetica-Bold'" when a widget/font config
        triggers a fallback chain. Using named fonts with an explicit, available family
        makes rendering stable.
        """
        try:
            available = {f.lower(): f for f in tkfont.families(self.root)}

            def pick_family(candidates, default_family):
                for candidate in candidates:
                    resolved = available.get(candidate.lower())
                    if resolved:
                        return resolved
                return default_family

            default_ui_family = tkfont.nametofont("TkDefaultFont").cget("family")
            default_fixed_family = tkfont.nametofont("TkFixedFont").cget("family")

            ui_family = pick_family(
                ["Segoe UI", "Arial", "Tahoma", "Verdana", "MS Sans Serif"],
                default_ui_family,
            )
            fixed_family = pick_family(
                ["Consolas", "Cascadia Mono", "Courier New"],
                default_fixed_family,
            )

            for font_name in (
                "TkDefaultFont",
                "TkTextFont",
                "TkMenuFont",
                "TkHeadingFont",
                "TkCaptionFont",
                "TkSmallCaptionFont",
                "TkIconFont",
                "TkTooltipFont",
            ):
                try:
                    tkfont.nametofont(font_name).configure(family=ui_family)
                except Exception:
                    pass

            try:
                tkfont.nametofont("TkFixedFont").configure(family=fixed_family)
            except Exception:
                pass
        except Exception as e:
            try:
                FILE_LOGGER.debug(f"Tk font configuration skipped: {e}")
            except Exception:
                pass
    
    def setup_ui(self):
        """Setup the main UI with summary and logs at bottom"""
        # Main container
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Style
        style = ttk.Style()
        style.configure("Primary.TButton", font=('Segoe UI', 10))
        style.configure("TCheckbutton", background=self.BG_COLOR)
        
        # === Top Section: Title and Help buttons ===
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 5))
        
        title_label = ttk.Label(top_frame, text="PDF Concatenation Tool", font=('Segoe UI', 12, 'bold'))
        title_label.pack(side=tk.LEFT)
        
        help_frame = ttk.Frame(top_frame)
        help_frame.pack(side=tk.RIGHT)
        
        self.guide_btn = ttk.Button(help_frame, text="User Guide", command=self.show_user_guide, width=10)
        self.guide_btn.pack(side=tk.RIGHT)
        
        self.features_btn = ttk.Button(help_frame, text="Features", command=self.show_features, width=10)
        self.features_btn.pack(side=tk.RIGHT, padx=(0, 5))
        
        # === Button Section ===
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 5))
        
        self.start_btn = ttk.Button(btn_frame, text="Start", command=self.start_processing)
        self.start_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.stop_btn = ttk.Button(btn_frame, text="Stop", command=self.stop_processing, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        ttk.Separator(btn_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)
        
        self.add_files_btn = ttk.Button(btn_frame, text="Add Files", command=self.add_files)
        self.add_files_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.add_folder_btn = ttk.Button(btn_frame, text="Add Folder", command=self.add_folder)
        self.add_folder_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.clear_btn = ttk.Button(btn_frame, text="Clear", command=self.clear_files)
        self.clear_btn.pack(side=tk.LEFT)
        
        # === Files Added Status (prominent) ===
        self.files_status_label = ttk.Label(main_frame, text="No files selected", 
                                            foreground=self.PRIMARY_COLOR, font=('Segoe UI', 10, 'bold'))
        self.files_status_label.pack(anchor=tk.W, pady=(5, 5))
        
        # === File Table ===
        file_frame = ttk.LabelFrame(main_frame, text="Files", padding=5)
        file_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        
        table_frame = ttk.Frame(file_frame)
        table_frame.pack(fill=tk.BOTH, expand=True)
        
        columns = ("file", "size", "lane", "status")
        self.file_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=6)
        
        self.file_tree.heading("file", text="File Name")
        self.file_tree.heading("size", text="Size")
        self.file_tree.heading("lane", text="Lane")
        self.file_tree.heading("status", text="Status")
        
        self.file_tree.column("file", width=250, minwidth=150, anchor=tk.CENTER)
        self.file_tree.column("size", width=70, minwidth=50, anchor=tk.CENTER)
        self.file_tree.column("lane", width=70, minwidth=60, anchor=tk.CENTER)
        self.file_tree.column("status", width=100, minwidth=80, anchor=tk.CENTER)
        
        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=scrollbar.set)
        
        self.file_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # === Progress Section ===
        progress_frame = ttk.LabelFrame(main_frame, text="Progress", padding=5)
        progress_frame.pack(fill=tk.X, pady=(0, 5))
        
        progress_top = ttk.Frame(progress_frame)
        progress_top.pack(fill=tk.X)
        
        ttk.Label(progress_top, text="Overall:").pack(side=tk.LEFT)
        self.progress_counter_label = ttk.Label(progress_top, text="Processed: 0 | Remaining: 0", 
                                                foreground=self.PRIMARY_COLOR, font=('Segoe UI', 9, 'bold'))
        self.progress_counter_label.pack(side=tk.LEFT, padx=(10, 0))
        self.elapsed_label = ttk.Label(progress_top, text="Elapsed: 0s", foreground="gray")
        self.elapsed_label.pack(side=tk.RIGHT)
        
        self.overall_progress = ttk.Progressbar(progress_frame, mode='determinate')
        self.overall_progress.pack(fill=tk.X, pady=(2, 3))
        
        self.current_file_label = ttk.Label(progress_frame, text="Current: -", foreground="gray")
        self.current_file_label.pack(anchor=tk.W)
        self.current_progress = ttk.Progressbar(progress_frame, mode='determinate')
        self.current_progress.pack(fill=tk.X, pady=(2, 0))
        
        # === Summary Section (updates file by file) ===
        self.show_summary_var = tk.BooleanVar(value=True)
        self.show_logs_var = tk.BooleanVar(value=True)
        self.log_auto_scroll = True  # Track if we should auto-scroll
        
        # Store references to current processing rows for live updates (supports multiple workers)
        self.current_summary_row_id = None  # For sequential mode
        self.current_summary_rows = {}  # For parallel mode: worker_id -> row_id
        self.running_row_start_times = {}  # Track start times: worker_id or 'sequential' -> start_time
        
        # === Bottom Bar (pack FIRST with side=BOTTOM to ensure always visible) ===
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(5, 0))
        
        self.status_label = ttk.Label(bottom_frame, text="Ready", foreground="gray")
        self.status_label.pack(side=tk.LEFT)
        
        # Output folder path label (always visible, in the middle)
        self.output_path_label = ttk.Label(bottom_frame, text="Output: Not set", 
                                           foreground="gray", font=('Segoe UI', 9))
        self.output_path_label.pack(side=tk.LEFT, padx=(15, 0))
        
        self.open_folder_btn = ttk.Button(bottom_frame, text="📂 Open Output", 
                                          command=self.open_output_folder, state=tk.DISABLED, width=14)
        self.open_folder_btn.pack(side=tk.RIGHT, padx=(5, 0))
        
        # === Processing Status Header (above tabs) ===
        status_header_frame = ttk.Frame(main_frame)
        status_header_frame.pack(fill=tk.X, pady=(5, 2))
        
        self.summary_header = ttk.Label(status_header_frame, text="Ready to process files", 
                                        foreground="gray", font=('Segoe UI', 9))
        self.summary_header.pack(side=tk.LEFT)
        
        # Processing mode indicator (right side)
        self.parallel_mode_label = ttk.Label(status_header_frame, text="Mode: Multi-Task (4)" if self.parallel_enabled else "Mode: Sequential",
                                             foreground=self.PRIMARY_COLOR, font=('Segoe UI', 9, 'bold'))
        self.parallel_mode_label.pack(side=tk.RIGHT)
        
        # === NOTEBOOK WITH TABS ===
        self.main_notebook = ttk.Notebook(main_frame)
        self.main_notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        
        # === Tab 1: Progress Details ===
        self.tab1_frame = ttk.Frame(self.main_notebook)
        self.main_notebook.add(self.tab1_frame, text="📋 Progress Details")
        
        # Checkboxes frame (inside Progress Details tab)
        self.section_header_frame = ttk.Frame(self.tab1_frame)
        self.section_header_frame.pack(fill=tk.X, pady=(2, 2))
        
        self.summary_checkbox = ttk.Checkbutton(self.section_header_frame, text="Show Summary", 
                                                variable=self.show_summary_var, command=self.toggle_summary)
        self.summary_checkbox.pack(side=tk.LEFT)
        
        self.logs_checkbox = ttk.Checkbutton(self.section_header_frame, text="Show Logs", 
                                             variable=self.show_logs_var, command=self.toggle_logs)
        self.logs_checkbox.pack(side=tk.LEFT, padx=(15, 0))
        
        # Collapsed placeholder (shows when both summary and logs are hidden)
        self.collapsed_placeholder = ttk.Frame(self.tab1_frame)
        collapsed_label = ttk.Label(self.collapsed_placeholder, 
                                    text="✓ Check 'Show Summary' or 'Show Logs' to view details",
                                    foreground="gray", font=('Segoe UI', 9))
        collapsed_label.pack(pady=5)
        
        # Resizable paned window for Summary and Logs (inside Tab 1)
        self.paned_window = ttk.PanedWindow(self.tab1_frame, orient=tk.VERTICAL)
        self.paned_window.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
        
        self.summary_frame = ttk.LabelFrame(self.paned_window, text="Summary", padding=5)
        self.paned_window.add(self.summary_frame, weight=1)
        
        # Configure Treeview tags for colored status
        style.configure("Summary.Treeview", rowheight=22)
        
        summary_columns = ("file", "status", "size", "pages", "pdfs", "attachments", "time")
        self.summary_tree = ttk.Treeview(self.summary_frame, columns=summary_columns, show="headings", height=5)
        
        self.summary_tree.heading("file", text="Source File")
        self.summary_tree.heading("status", text="Status")
        self.summary_tree.heading("size", text="Size")
        self.summary_tree.heading("pages", text="Pages")
        self.summary_tree.heading("pdfs", text="PDFs")
        self.summary_tree.heading("attachments", text="Attachments")
        self.summary_tree.heading("time", text="Time")
        
        self.summary_tree.column("file", width=180, minwidth=120)
        self.summary_tree.column("status", width=90, minwidth=70, anchor=tk.CENTER)
        self.summary_tree.column("size", width=70, minwidth=50, anchor=tk.E)
        self.summary_tree.column("pages", width=55, anchor=tk.CENTER)
        self.summary_tree.column("pdfs", width=45, anchor=tk.CENTER)
        self.summary_tree.column("attachments", width=75, anchor=tk.CENTER)
        self.summary_tree.column("time", width=55, anchor=tk.CENTER)
        
        # Tags for colored status
        self.summary_tree.tag_configure("success", foreground="#228B22")  # Green
        self.summary_tree.tag_configure("failed", foreground="#DC143C")   # Red
        self.summary_tree.tag_configure("running", foreground="#0078D4")  # Blue
        
        summary_scroll = ttk.Scrollbar(self.summary_frame, orient=tk.VERTICAL, command=self.summary_tree.yview)
        self.summary_tree.configure(yscrollcommand=summary_scroll.set)
        
        self.summary_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        summary_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # === Log Section ===
        self.log_frame = ttk.LabelFrame(self.paned_window, text="Logs", padding=5)
        self.paned_window.add(self.log_frame, weight=1)
        
        self.log_text = tk.Text(self.log_frame, height=6, bg="#1E1E1E", fg="#D4D4D4", 
                                font=('Consolas', 9), state=tk.DISABLED)
        log_scrollbar = ttk.Scrollbar(self.log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scrollbar.set)
        
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Bind mouse wheel to pause auto-scroll
        self.log_text.bind("<MouseWheel>", self.on_log_scroll)
        self.log_text.bind("<Button-4>", self.on_log_scroll)  # Linux
        self.log_text.bind("<Button-5>", self.on_log_scroll)  # Linux
        
        self.log_text.tag_configure("info", foreground="#9CDCFE")
        self.log_text.tag_configure("success", foreground="#4EC9B0")
        self.log_text.tag_configure("error", foreground="#F14C4C")
        self.log_text.tag_configure("warning", foreground="#FFB900")
        
        # === Tab 2: Advanced Processing ===
        self.setup_advanced_processing_tab()
        
        # Bind tab change event
        self.main_notebook.bind("<<NotebookTabChanged>>", self.on_tab_changed)
        
        if HAS_DND:
            self.setup_drag_drop()
    
    def setup_advanced_processing_tab(self):
        """Setup the Advanced Processing tab with worker status and RAM monitoring"""
        tab2_frame = ttk.Frame(self.main_notebook)
        self.main_notebook.add(tab2_frame, text="⚡ Performance Monitor")
        
        # Create canvas with scrollbars for the Performance Monitor
        perf_canvas = tk.Canvas(tab2_frame, highlightthickness=0)
        perf_v_scrollbar = ttk.Scrollbar(tab2_frame, orient=tk.VERTICAL, command=perf_canvas.yview)
        perf_h_scrollbar = ttk.Scrollbar(tab2_frame, orient=tk.HORIZONTAL, command=perf_canvas.xview)
        
        self.perf_scrollable_frame = ttk.Frame(perf_canvas)
        
        # Configure canvas scrolling
        perf_canvas.configure(yscrollcommand=perf_v_scrollbar.set, xscrollcommand=perf_h_scrollbar.set)
        
        # Pack scrollbars and canvas
        perf_v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        perf_h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        perf_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # Create window in canvas
        canvas_window = perf_canvas.create_window((0, 0), window=self.perf_scrollable_frame, anchor="nw")
        
        # Configure scroll region when frame size changes
        def configure_scroll_region(event):
            perf_canvas.configure(scrollregion=perf_canvas.bbox("all"))
            # Update canvas window width to match canvas width
            perf_canvas.itemconfig(canvas_window, width=max(event.width, self.perf_scrollable_frame.winfo_reqwidth()))
        
        self.perf_scrollable_frame.bind("<Configure>", lambda e: perf_canvas.configure(scrollregion=perf_canvas.bbox("all")))
        perf_canvas.bind("<Configure>", configure_scroll_region)
        
        # Enable mouse wheel scrolling (only when mouse is over the canvas)
        def on_mousewheel_vertical(event):
            perf_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        
        def on_mousewheel_horizontal(event):
            # Shift+MouseWheel for horizontal scroll (trackpad two-finger horizontal)
            perf_canvas.xview_scroll(int(-1 * (event.delta / 120)), "units")
        
        def bind_wheel(event):
            perf_canvas.bind_all("<MouseWheel>", on_mousewheel_vertical)
            perf_canvas.bind_all("<Shift-MouseWheel>", on_mousewheel_horizontal)
        
        def unbind_wheel(event):
            perf_canvas.unbind_all("<MouseWheel>")
            perf_canvas.unbind_all("<Shift-MouseWheel>")
        
        perf_canvas.bind("<Enter>", bind_wheel)
        perf_canvas.bind("<Leave>", unbind_wheel)
        self.perf_scrollable_frame.bind("<Enter>", bind_wheel)
        self.perf_scrollable_frame.bind("<Leave>", unbind_wheel)
        
        # === Top Row: Active Tasks (Left) + Resource Usage (Right) ===
        top_container = ttk.Frame(self.perf_scrollable_frame)
        top_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Configure grid columns to expand equally
        top_container.columnconfigure(0, weight=1)
        top_container.columnconfigure(1, weight=1)
        
        # === LEFT: Active Tasks Section (Compact) ===
        worker_frame = ttk.LabelFrame(top_container, text="Active Tasks", padding=5)
        worker_frame.grid(row=0, column=0, sticky=tk.NSEW, padx=(0, 3), pady=0)
        
        # Primary Processing (Heavy Files) - 2 Workers
        primary_label = ttk.Label(worker_frame, text="🔷 Primary (Heavy)", 
                                  font=('Segoe UI', 9, 'bold'), foreground=self.PRIMARY_COLOR)
        primary_label.grid(row=0, column=0, sticky=tk.W, pady=(0, 3))
        
        # Task 1
        self.worker1_file_label = ttk.Label(worker_frame, text="T1: Waiting...", foreground="gray", width=35)
        self.worker1_file_label.grid(row=1, column=0, sticky=tk.W, padx=(10, 0))
        self.worker1_stage_label = ttk.Label(worker_frame, text="", foreground="gray", width=12)
        self.worker1_stage_label.grid(row=1, column=1, sticky=tk.W)
        # Hidden progress bar for compatibility
        self.worker1_progress = ttk.Progressbar(worker_frame, length=1, mode='determinate')
        
        # Task 2
        self.worker2_file_label = ttk.Label(worker_frame, text="T2: Waiting...", foreground="gray", width=35)
        self.worker2_file_label.grid(row=2, column=0, sticky=tk.W, padx=(10, 0), pady=(2, 0))
        self.worker2_stage_label = ttk.Label(worker_frame, text="", foreground="gray", width=12)
        self.worker2_stage_label.grid(row=2, column=1, sticky=tk.W, pady=(2, 0))
        self.worker2_progress = ttk.Progressbar(worker_frame, length=1, mode='determinate')
        
        # Quick Processing (Light Files) - 2 Workers
        quick_label = ttk.Label(worker_frame, text="🔶 Quick (Light)", 
                                font=('Segoe UI', 9, 'bold'), foreground=self.SUCCESS_COLOR)
        quick_label.grid(row=3, column=0, sticky=tk.W, pady=(8, 3))
        
        # Task 3 (small_1)
        self.worker3_file_label = ttk.Label(worker_frame, text="T3: Waiting...", foreground="gray", width=35)
        self.worker3_file_label.grid(row=4, column=0, sticky=tk.W, padx=(10, 0))
        self.worker3_stage_label = ttk.Label(worker_frame, text="", foreground="gray", width=12)
        self.worker3_stage_label.grid(row=4, column=1, sticky=tk.W)
        self.worker3_progress = ttk.Progressbar(worker_frame, length=1, mode='determinate')
        
        # Task 4 (small_2)
        self.worker4_file_label = ttk.Label(worker_frame, text="T4: Waiting...", foreground="gray", width=35)
        self.worker4_file_label.grid(row=5, column=0, sticky=tk.W, padx=(10, 0), pady=(2, 0))
        self.worker4_stage_label = ttk.Label(worker_frame, text="", foreground="gray", width=12)
        self.worker4_stage_label.grid(row=5, column=1, sticky=tk.W, pady=(2, 0))
        self.worker4_progress = ttk.Progressbar(worker_frame, length=1, mode='determinate')
        
        # === RIGHT: Resource Usage + Queue + Mode Section ===
        right_frame = ttk.Frame(top_container)
        right_frame.grid(row=0, column=1, sticky=tk.NSEW, padx=(3, 0), pady=0)
        
        # Resource Usage
        resource_frame = ttk.LabelFrame(right_frame, text="Resource Usage", padding=5)
        resource_frame.pack(fill=tk.X, pady=(0, 3))
        
        # System RAM info
        sys_info = self.memory_monitor.get_system_info()
        total_ram_str = self.memory_monitor.format_size(sys_info['total'])
        
        # System RAM row
        sys_row = ttk.Frame(resource_frame)
        sys_row.pack(fill=tk.X)
        ttk.Label(sys_row, text=f"💾 System ({total_ram_str}):", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.system_ram_label = ttk.Label(sys_row, text="0%", width=6, font=('Segoe UI', 9, 'bold'))
        self.system_ram_label.pack(side=tk.LEFT, padx=(5, 0))
        self.system_ram_status = ttk.Label(sys_row, text="●", foreground="green", font=('Segoe UI', 10))
        self.system_ram_status.pack(side=tk.LEFT, padx=(3, 10))
        ttk.Label(sys_row, text="App:", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.app_ram_label = ttk.Label(sys_row, text="0 MB", width=8, font=('Segoe UI', 9, 'bold'))
        self.app_ram_label.pack(side=tk.LEFT, padx=(5, 0))
        self.app_ram_status = ttk.Label(sys_row, text="●", foreground="green", font=('Segoe UI', 10))
        self.app_ram_status.pack(side=tk.LEFT, padx=(3, 0))
        # Hidden progress bars for compatibility
        self.system_ram_progress = ttk.Progressbar(resource_frame, length=1, mode='determinate', maximum=100)
        self.app_ram_progress = ttk.Progressbar(resource_frame, length=1, mode='determinate', maximum=100)
        self.system_ram_value = ttk.Label(resource_frame, text=f"{total_ram_str}")
        
        # Budget row (global RAM pool)
        budget_row = ttk.Frame(resource_frame)
        budget_row.pack(fill=tk.X, pady=(3, 0))
        ttk.Label(budget_row, text="📊 RAM Pool:", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.global_ram_label = ttk.Label(budget_row, text="0%/50%", width=10, font=('Segoe UI', 8, 'bold'))
        self.global_ram_label.pack(side=tk.LEFT, padx=(8, 0))
        self.global_ram_progress = ttk.Progressbar(resource_frame, length=1, mode='determinate', maximum=100)
        
        # Queue + Mode row (combined)
        queue_mode_frame = ttk.LabelFrame(right_frame, text="Queue & Mode", padding=5)
        queue_mode_frame.pack(fill=tk.X, pady=(3, 0))
        
        # Queue row
        queue_row = ttk.Frame(queue_mode_frame)
        queue_row.pack(fill=tk.X)
        ttk.Label(queue_row, text="Heavy:", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.large_queue_label = ttk.Label(queue_row, text="0", foreground=self.PRIMARY_COLOR, font=('Segoe UI', 9, 'bold'), width=3)
        self.large_queue_label.pack(side=tk.LEFT, padx=(3, 8))
        ttk.Label(queue_row, text="Light:", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.small_queue_label = ttk.Label(queue_row, text="0", foreground=self.SUCCESS_COLOR, font=('Segoe UI', 9, 'bold'), width=3)
        self.small_queue_label.pack(side=tk.LEFT, padx=(3, 8))
        ttk.Label(queue_row, text="Done:", font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.processed_count_label = ttk.Label(queue_row, text="0/0", font=('Segoe UI', 9, 'bold'), foreground=self.PRIMARY_COLOR, width=6)
        self.processed_count_label.pack(side=tk.LEFT, padx=(3, 0))
        
        # Mode row with checkbox
        mode_row = ttk.Frame(queue_mode_frame)
        mode_row.pack(fill=tk.X, pady=(3, 0))
        self.parallel_enabled_var = tk.BooleanVar(value=self.parallel_enabled)
        parallel_check = ttk.Checkbutton(mode_row, text="Multi-Task (4 workers: 2 heavy + 2 light)", 
                                         variable=self.parallel_enabled_var, command=self.toggle_parallel_mode)
        parallel_check.pack(side=tk.LEFT)
    
    def toggle_parallel_mode(self):
        """Toggle parallel processing mode"""
        self.parallel_enabled = self.parallel_enabled_var.get()
        mode_text = "Mode: Multi-Task (4)" if self.parallel_enabled else "Mode: Sequential"
        self.parallel_mode_label.configure(text=mode_text)
        self.log(f"Processing mode: {'Multi-Task' if self.parallel_enabled else 'Sequential'}", "info")
    
    def start_live_memory_refresh(self):
        """Start live memory monitoring that updates even when not processing"""
        if self.closing:
            return
        
        # Update System RAM
        sys_info = self.memory_monitor.get_system_info()
        
        system_percent = sys_info['percent_used']
        self.system_ram_progress['value'] = system_percent
        self.system_ram_label.configure(text=f"{system_percent:.0f}%")
        
        # Color indicator for system RAM
        if system_percent < 60:
            self.system_ram_status.configure(foreground="green")
        elif system_percent < 80:
            self.system_ram_status.configure(foreground="orange")
        else:
            self.system_ram_status.configure(foreground="red")
        
        # App memory usage
        app_mem = sys_info['process_used']
        app_mem_str = self.memory_monitor.format_size(app_mem)
        app_percent = (app_mem / sys_info['total'] * 100) if sys_info['total'] > 0 else 0
        self.app_ram_progress['value'] = min(100, app_percent)
        self.app_ram_label.configure(text=app_mem_str)
        
        # Color indicator for app RAM
        if app_percent < 30:
            self.app_ram_status.configure(foreground="green")
        elif app_percent < 45:
            self.app_ram_status.configure(foreground="orange")
        else:
            self.app_ram_status.configure(foreground="red")
        
        # Schedule next update (1 second interval when idle)
        if not self.is_processing and not self.closing:
            self.live_memory_timer_id = self.root.after(1000, self.start_live_memory_refresh)
    
    def update_worker_display(self):
        """Update worker status display on Performance Monitor tab"""
        if self.closing:
            return
        
        # Update Task 1 (Primary Processing)
        status1 = self.worker_statuses['large_1'].get_status()
        if status1['state'] == 'processing':
            file_name = status1['current_file'][:18] + '...' if len(status1['current_file'] or '') > 18 else status1['current_file']
            file_size = self.memory_monitor.format_size(status1['current_size']) if status1['current_size'] else ''
            display_text = f"T1: {file_name} ({file_size})" if file_size else f"T1: {file_name}"
            self.worker1_file_label.configure(text=display_text, foreground=self.PRIMARY_COLOR)
            self.worker1_stage_label.configure(text=status1['stage'], foreground=self.PRIMARY_COLOR)
        else:
            self.worker1_file_label.configure(text="T1: Waiting...", foreground="gray")
            self.worker1_stage_label.configure(text="", foreground="gray")
        
        # Update Task 2 (Primary Processing)
        status2 = self.worker_statuses['large_2'].get_status()
        if status2['state'] == 'processing':
            file_name = status2['current_file'][:18] + '...' if len(status2['current_file'] or '') > 18 else status2['current_file']
            file_size = self.memory_monitor.format_size(status2['current_size']) if status2['current_size'] else ''
            display_text = f"T2: {file_name} ({file_size})" if file_size else f"T2: {file_name}"
            self.worker2_file_label.configure(text=display_text, foreground=self.PRIMARY_COLOR)
            self.worker2_stage_label.configure(text=status2['stage'], foreground=self.PRIMARY_COLOR)
        else:
            self.worker2_file_label.configure(text="T2: Waiting...", foreground="gray")
            self.worker2_stage_label.configure(text="", foreground="gray")
        
        # Update Task 3 (Quick Processing - small_1)
        status3 = self.worker_statuses['small_1'].get_status()
        if status3['state'] == 'processing':
            file_name = status3['current_file'][:18] + '...' if len(status3['current_file'] or '') > 18 else status3['current_file']
            file_size = self.memory_monitor.format_size(status3['current_size']) if status3['current_size'] else ''
            display_text = f"T3: {file_name} ({file_size})" if file_size else f"T3: {file_name}"
            self.worker3_file_label.configure(text=display_text, foreground=self.SUCCESS_COLOR)
            self.worker3_stage_label.configure(text=status3['stage'], foreground=self.SUCCESS_COLOR)
        else:
            self.worker3_file_label.configure(text="T3: Waiting...", foreground="gray")
            self.worker3_stage_label.configure(text="", foreground="gray")
        
        # Update Task 4 (Quick Processing - small_2)
        status4 = self.worker_statuses['small_2'].get_status()
        if status4['state'] == 'processing':
            file_name = status4['current_file'][:18] + '...' if len(status4['current_file'] or '') > 18 else status4['current_file']
            file_size = self.memory_monitor.format_size(status4['current_size']) if status4['current_size'] else ''
            display_text = f"T4: {file_name} ({file_size})" if file_size else f"T4: {file_name}"
            self.worker4_file_label.configure(text=display_text, foreground=self.SUCCESS_COLOR)
            self.worker4_stage_label.configure(text=status4['stage'], foreground=self.SUCCESS_COLOR)
        else:
            self.worker4_file_label.configure(text="T4: Waiting...", foreground="gray")
            self.worker4_stage_label.configure(text="", foreground="gray")
        
        # === REAL-TIME SYSTEM MEMORY ===
        sys_info = self.memory_monitor.get_system_info()
        
        # System RAM usage
        system_percent = sys_info['percent_used']
        self.system_ram_progress['value'] = system_percent
        self.system_ram_label.configure(text=f"{system_percent:.0f}%")
        
        # Color indicator for system RAM
        if system_percent < 60:
            self.system_ram_status.configure(foreground="green")
        elif system_percent < 80:
            self.system_ram_status.configure(foreground="orange")
        else:
            self.system_ram_status.configure(foreground="red")
        
        # App memory usage
        app_mem = sys_info['process_used']
        app_mem_str = self.memory_monitor.format_size(app_mem)
        app_percent = (app_mem / sys_info['total'] * 100) if sys_info['total'] > 0 else 0
        self.app_ram_progress['value'] = min(100, app_percent)
        self.app_ram_label.configure(text=app_mem_str)
        
        # Color indicator for app RAM (based on budget usage)
        if app_percent < 30:
            self.app_ram_status.configure(foreground="green")
        elif app_percent < 45:
            self.app_ram_status.configure(foreground="orange")
        else:
            self.app_ram_status.configure(foreground="red")
        
        # === GLOBAL RAM POOL ===
        budget_info = self.memory_monitor.get_budget_info()
        self.global_ram_progress['value'] = min(100, budget_info['global_percent'])
        self.global_ram_label.configure(text=f"{budget_info['global_percent']:.0f}%/50%")
        
        # Update File Queue
        queue_stats = self.dual_queue.get_stats()
        
        self.large_queue_label.configure(text=f"{queue_stats['large_count']}")
        self.small_queue_label.configure(text=f"{queue_stats['small_count']}")
        self.processed_count_label.configure(text=f"{queue_stats['processed']}/{queue_stats['total_files']}")
        
        # Update summary header with currently processing files
        active_files = self._get_active_file_names()
        if active_files and queue_stats['total_files'] > 0:
            self.summary_header.configure(
                text=f"Processing: {queue_stats['processed']}/{queue_stats['total_files']} | Workers Active: {self._count_active_workers()}",
                foreground=self.PRIMARY_COLOR
            )
        
        # === CAPTURE RAM SNAPSHOT FOR EXCEL REPORT ===
        timestamp = datetime.now().strftime("%H:%M:%S")
        elapsed = time.time() - self.processing_start_time if self.processing_start_time > 0 else 0
        
        # Get active workers
        active_workers = []
        for wid in ['large_1', 'large_2', 'small_1', 'small_2']:
            status = self.worker_statuses[wid].get_status()
            if status['state'] == 'processing':
                active_workers.append(f"{wid}: {status['current_file'] or 'Unknown'}")
        
        ram_snapshot = {
            'timestamp': timestamp,
            'elapsed_sec': round(elapsed, 1),
            'system_ram_percent': sys_info['percent_used'],
            'app_ram_mb': round(sys_info['process_used'] / (1024 * 1024), 1),
            # Backward-compatible keys used by the Excel report
            'primary_budget_percent': 0,
            'total_budget_percent': round(budget_info['global_percent'], 1),
            'global_budget_percent': round(budget_info['global_percent'], 1),
            'heavy_queue': queue_stats['large_count'],
            'light_queue': queue_stats['small_count'],
            'processed': queue_stats['processed'],
            'active_workers': ', '.join(active_workers) if active_workers else 'None'
        }
        self.ram_monitoring_logs.append(ram_snapshot)
        
        # Schedule next update if still processing (1 second interval for better performance)
        if self.is_processing and not self.closing:
            self.worker_update_timer_id = self.root.after(1000, self.update_worker_display)
    
    def toggle_summary(self):
        """Toggle summary section visibility in PanedWindow"""
        if self.show_summary_var.get():
            # Add back to paned window at position 0 (top)
            if str(self.summary_frame) not in self.paned_window.panes():
                self.paned_window.insert(0, self.summary_frame, weight=1)
        else:
            # Remove from paned window
            if str(self.summary_frame) in self.paned_window.panes():
                self.paned_window.forget(self.summary_frame)
        self._update_paned_visibility()
    
    def toggle_logs(self):
        """Toggle logs section visibility in PanedWindow"""
        if self.show_logs_var.get():
            # Add back to paned window at end
            if str(self.log_frame) not in self.paned_window.panes():
                self.paned_window.add(self.log_frame, weight=1)
        else:
            # Remove from paned window
            if str(self.log_frame) in self.paned_window.panes():
                self.paned_window.forget(self.log_frame)
        self._update_paned_visibility()
    
    def _update_paned_visibility(self):
        """Hide paned window if both sections are hidden, show if at least one is visible"""
        if not self.show_summary_var.get() and not self.show_logs_var.get():
            # Both hidden - hide the paned window and show placeholder
            if self.paned_window.winfo_ismapped():
                self.paned_window.pack_forget()
                # Show the collapsed placeholder (minimal height)
                self.collapsed_placeholder.pack(fill=tk.X, pady=(5, 0))
                # Collapse notebook height - don't expand
                self.main_notebook.pack_forget()
                self.main_notebook.pack(fill=tk.X, expand=False, pady=(0, 5))
        else:
            # At least one visible - make sure paned window is shown
            if not self.paned_window.winfo_ismapped():
                # Hide the placeholder first
                self.collapsed_placeholder.pack_forget()
                self.paned_window.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
                # Expand notebook to fill space
                self.main_notebook.pack_forget()
                self.main_notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
    
    def on_tab_changed(self, event):
        """Handle tab change - expand notebook for Performance Monitor, collapse for Progress Details if both unchecked"""
        selected_tab = self.main_notebook.index(self.main_notebook.select())
        if selected_tab == 1:  # Performance Monitor tab
            # Always expand for Performance Monitor
            self.main_notebook.pack_forget()
            self.main_notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        elif selected_tab == 0:  # Progress Details tab
            # Collapse if both checkboxes are unchecked
            if not self.show_summary_var.get() and not self.show_logs_var.get():
                self.main_notebook.pack_forget()
                self.main_notebook.pack(fill=tk.X, expand=False, pady=(0, 5))
    
    def on_log_scroll(self, event):
        """Called when user scrolls in logs - pause auto-scroll"""
        self.log_auto_scroll = False
        # Re-enable auto-scroll after 3 seconds of no scrolling
        if hasattr(self, '_scroll_timer'):
            self.root.after_cancel(self._scroll_timer)
        self._scroll_timer = self.root.after(3000, self.enable_log_auto_scroll)
    
    def enable_log_auto_scroll(self):
        """Re-enable auto-scroll for logs"""
        self.log_auto_scroll = True
    
    def open_output_folder(self):
        """Open the output folder in file explorer"""
        if self.output_folder and self.output_folder.exists():
            os.startfile(str(self.output_folder))
    
    def update_summary_tab(self):
        """Update the Summary section header with final totals"""
        success_count = 0
        total_pages = 0
        for stats in self.all_stats:
            if "Success" in stats.status:
                success_count += 1
            total_pages += stats.pages_count
        
        total = len(self.all_stats)
        if total > 0:
            self.summary_header.configure(
                text=f"Results: {success_count}/{total} succeeded | Total Pages: {total_pages}",
                foreground=self.SUCCESS_COLOR if success_count == total else self.ERROR_COLOR
            )
    
    def add_summary_row(self, stats):
        """Add a single row to summary table (called after each file is processed)"""
        # Remove the running row if it exists for this file
        if hasattr(self, 'current_summary_row_id') and self.current_summary_row_id:
            try:
                self.summary_tree.delete(self.current_summary_row_id)
            except:
                pass
            self.current_summary_row_id = None
        
        if "Success" in stats.status:
            status_text = "Successful"
            tag = "success"
        else:
            status_text = "Failed"
            tag = "failed"
        
        # Format size nicely
        size_str = self.format_size(stats.output_size) if stats.output_size > 0 else "-"
        
        # Find insert position: before first running row (so completed stay at top)
        insert_pos = tk.END
        for item in self.summary_tree.get_children(""):
            if "running" in self.summary_tree.item(item, "tags"):
                insert_pos = self.summary_tree.index(item)
                break
        
        row_id = self.summary_tree.insert("", insert_pos, values=(
            stats.source_file,
            status_text,
            size_str,
            stats.pages_count,
            stats.pdfs_appended,
            stats.attachments_count,
            f"{stats.time_seconds:.1f}s"
        ), tags=(tag,))
        
        # Update header with running totals
        success_count = sum(1 for s in self.all_stats if "Success" in s.status)
        total_pages = sum(s.pages_count for s in self.all_stats)
        total = len(self.all_stats)
        self.summary_header.configure(
            text=f"Processing: {success_count}/{total} succeeded | Pages: {total_pages}"
        )
    
    def add_running_summary_row(self, filename, status_text="Processing...", pages="-", pdfs="-", attachments="-", worker_id=None):
        """Add or update a running status row for current file being processed
        
        Args:
            worker_id: If provided, manages row for that specific worker (parallel mode).
                       If None, uses single row mode (sequential mode).
        """
        import time
        current_time = time.time()
        
        if worker_id:
            # Parallel mode: manage row per worker
            if worker_id in self.current_summary_rows:
                try:
                    self.summary_tree.delete(self.current_summary_rows[worker_id])
                except:
                    pass
            
            # Track start time for this worker
            if worker_id not in self.running_row_start_times:
                self.running_row_start_times[worker_id] = current_time
            
            # Calculate elapsed time
            elapsed = current_time - self.running_row_start_times[worker_id]
            elapsed_str = f"{elapsed:.1f}s"
            
            # Insert new running row for this worker
            row_id = self.summary_tree.insert("", tk.END, values=(
                filename,
                f"🔄 {status_text} [{worker_id}]",
                "-",
                pages,
                pdfs,
                attachments,
                elapsed_str
            ), tags=("running",))
            self.current_summary_rows[worker_id] = row_id
            if self._is_summary_at_bottom():
                self.summary_tree.see(row_id)
        else:
            # Sequential mode: single row
            if hasattr(self, 'current_summary_row_id') and self.current_summary_row_id:
                try:
                    self.summary_tree.delete(self.current_summary_row_id)
                except:
                    pass
            
            # Track start time for sequential mode
            if 'sequential' not in self.running_row_start_times:
                self.running_row_start_times['sequential'] = current_time
            
            # Calculate elapsed time
            elapsed = current_time - self.running_row_start_times['sequential']
            elapsed_str = f"{elapsed:.1f}s"
            
            self.current_summary_row_id = self.summary_tree.insert("", tk.END, values=(
                filename,
                status_text,
                "-",
                pages,
                pdfs,
                attachments,
                elapsed_str
            ), tags=("running",))
            if self._is_summary_at_bottom():
                self.summary_tree.see(self.current_summary_row_id)
    
    def _clear_running_row(self, worker_id=None):
        """Clear the running status row(s)
        
        Args:
            worker_id: If provided, clears only that worker's row.
                       If None, clears all running rows.
        """
        if worker_id:
            # Clear specific worker's row
            if worker_id in self.current_summary_rows:
                try:
                    self.summary_tree.delete(self.current_summary_rows[worker_id])
                except:
                    pass
                del self.current_summary_rows[worker_id]
            # Clear start time for this worker
            if worker_id in self.running_row_start_times:
                del self.running_row_start_times[worker_id]
        else:
            # Clear all
            if hasattr(self, 'current_summary_row_id') and self.current_summary_row_id:
                try:
                    self.summary_tree.delete(self.current_summary_row_id)
                except:
                    pass
                self.current_summary_row_id = None
            
            for wid in list(self.current_summary_rows.keys()):
                try:
                    self.summary_tree.delete(self.current_summary_rows[wid])
                except:
                    pass
            self.current_summary_rows.clear()
            self.running_row_start_times.clear()
    
    def update_running_row_times(self):
        """Update the elapsed time display in running summary rows"""
        import time
        current_time = time.time()
        
        try:
            # Update parallel mode rows
            for worker_id, row_id in list(self.current_summary_rows.items()):
                if worker_id in self.running_row_start_times:
                    elapsed = current_time - self.running_row_start_times[worker_id]
                    elapsed_str = f"{elapsed:.1f}s"
                    try:
                        values = list(self.summary_tree.item(row_id, 'values'))
                        values[6] = elapsed_str  # Time column is index 6
                        self.summary_tree.item(row_id, values=values)
                    except:
                        pass
            
            # Update sequential mode row
            if self.current_summary_row_id and 'sequential' in self.running_row_start_times:
                elapsed = current_time - self.running_row_start_times['sequential']
                elapsed_str = f"{elapsed:.1f}s"
                try:
                    values = list(self.summary_tree.item(self.current_summary_row_id, 'values'))
                    values[6] = elapsed_str
                    self.summary_tree.item(self.current_summary_row_id, values=values)
                except:
                    pass
            
            # Schedule next update if still processing
            if self.is_processing and not self.closing:
                self.root.after(500, self.update_running_row_times)
        except Exception:
            pass  # Ignore errors during window close
    
    def setup_drag_drop(self):
        """Setup drag and drop support"""
        if HAS_DND and isinstance(self.root, TkinterDnD.Tk):
            self.file_tree.drop_target_register(DND_FILES)
            self.file_tree.dnd_bind('<<Drop>>', self.on_drop)
    
    def on_drop(self, event):
        """Handle drag and drop"""
        files = self.root.tk.splitlist(event.data)
        for f in files:
            if f.lower().endswith('.zip') and os.path.isfile(f):
                self.add_file_to_list(f)
    
    def setup_bindings(self):
        """Setup keyboard bindings"""
        self.root.bind('<Delete>', lambda e: self.remove_selected())
        self.root.bind('<Escape>', lambda e: self.stop_processing())
        self.root.bind('<Control-a>', lambda e: self.file_tree.selection_set(self.file_tree.get_children()))
    
    def log(self, message, level="info"):
        """Add message to log queue and file logger"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        full_message = f"[{timestamp}] {message}"
        self.log_queue.put((full_message, level))
        
        # Store log entry for Excel report
        self.log_entries.append((timestamp, level.upper(), message))
        
        # === SECURITY: Write to file logger for audit trail ===
        if level == "error":
            FILE_LOGGER.error(message)
        elif level == "warning":
            FILE_LOGGER.warning(message)
        elif level == "success":
            FILE_LOGGER.info(f"SUCCESS: {message}")
        else:
            FILE_LOGGER.info(message)
    
    def process_log_queue(self):
        """Process log messages from queue"""
        if self.closing:
            return
        try:
            while True:
                message, level = self.log_queue.get_nowait()
                self.log_text.configure(state=tk.NORMAL)
                self.log_text.insert(tk.END, message + "\n", level)
                # Only auto-scroll if enabled (user hasn't scrolled manually)
                if self.log_auto_scroll:
                    self.log_text.see(tk.END)
                self.log_text.configure(state=tk.DISABLED)
        except queue.Empty:
            pass
        if not self.closing:
            self.root.after(100, self.process_log_queue)
    
    def _is_summary_at_bottom(self):
        """Check if user is viewing bottom of summary tree (for smart auto-scroll)"""
        try:
            yview = self.summary_tree.yview()
            # yview returns (start, end) as fractions 0.0-1.0
            # If end >= 0.95, user is at or near bottom
            return yview[1] >= 0.95
        except:
            return True  # Default to auto-scroll if can't determine
    
    def format_size(self, size_bytes):
        """Format file size"""
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.2f} MB"
    
    def add_file_to_list(self, filepath):
        """Add a file to the list with security validation"""
        # === SECURITY: Sanitize file path ===
        safe_path = sanitize_path(filepath)
        if not safe_path:
            self.log(f"Invalid file path rejected", "warning")
            FILE_LOGGER.warning(f"Invalid path rejected: {filepath[:100]}")
            return
        
        filepath = safe_path
        
        # Check if already in list
        for item in self.file_tree.get_children():
            if self.file_tree.item(item)['values'][0] == os.path.basename(filepath):
                return
        
        # === SECURITY: Validate ZIP file before adding ===
        is_valid, validation_msg = validate_zip_file(filepath)
        if not is_valid:
            self.log(f"Invalid ZIP: {os.path.basename(filepath)} - {validation_msg}", "warning")
            FILE_LOGGER.warning(f"ZIP validation failed: {filepath} - {validation_msg}")
            return
        
        size = os.path.getsize(filepath)
        self.file_tree.insert("", tk.END, values=(
            os.path.basename(filepath),
            self.format_size(size),
            "—",  # Lane will be assigned during processing
            "⏳ Pending"
        ), tags=(filepath,))
        self.file_list.append((filepath, size, "Pending"))
        self.update_status()
        FILE_LOGGER.info(f"File added: {os.path.basename(filepath)}")
    
    def add_files(self):
        """Open enhanced file dialog to add ZIP files"""
        # Use last directory if available
        initial_dir = None
        if hasattr(self, 'last_file_dir') and self.last_file_dir and Path(self.last_file_dir).exists():
            initial_dir = self.last_file_dir
        elif self.input_folder_path and self.input_folder_path.exists():
            initial_dir = str(self.input_folder_path)
        
        files = filedialog.askopenfilenames(
            title="Select ZIP Files to Process",
            filetypes=[
                ("ZIP Archives", "*.zip"),
                ("All ZIP files", "*.ZIP"),
                ("All files", "*.*")
            ],
            initialdir=initial_dir
        )
        
        if files:
            # Remember directory for next time
            first_file = Path(files[0])
            self.last_file_dir = str(first_file.parent)
            
            # Track input folder from first file
            if self.input_folder_path is None:
                self.input_folder_path = first_file.parent
            
            added_count = 0
            total_size = 0
            for f in files:
                if f.lower().endswith('.zip'):
                    self.add_file_to_list(f)
                    added_count += 1
                    total_size += os.path.getsize(f)
            
            # Update files status label with total size
            if added_count > 0:
                total_files = len(self.file_list)
                size_str = self.format_size(total_size)
                self.files_status_label.configure(
                    text=f"{total_files} ZIP file(s) selected ({size_str} total) - Click 'Start' to process",
                    foreground=self.SUCCESS_COLOR
                )
                self.log(f"Added {added_count} ZIP file(s) ({size_str})", "success")
    
    def add_folder(self):
        """Select folder and automatically add all ZIP files from it"""
        # Use last directory if available
        initial_dir = None
        if hasattr(self, 'last_folder_dir') and self.last_folder_dir and Path(self.last_folder_dir).exists():
            initial_dir = self.last_folder_dir
        elif hasattr(self, 'last_file_dir') and self.last_file_dir and Path(self.last_file_dir).exists():
            initial_dir = self.last_file_dir
        
        folder = filedialog.askdirectory(
            title="Select Folder Containing ZIP Files",
            initialdir=initial_dir
        )
        
        if not folder:
            return
        
        # Remember directory for next time
        self.last_folder_dir = str(Path(folder).parent)
        
        # Clear existing files when selecting a new folder
        self.clear_files()
        
        folder_path = Path(folder)
        self.selected_folder_name = folder_path.name
        self.input_folder_path = folder_path
        
        # Find and add all ZIP files in folder (including subdirectories option)
        zip_files = list(folder_path.glob("*.zip"))
        
        if not zip_files:
            # Check subdirectories
            zip_files_subdir = list(folder_path.rglob("*.zip"))
            if zip_files_subdir:
                result = messagebox.askyesno(
                    "ZIP Files in Subdirectories",
                    f"No ZIP files found directly in:\n{folder}\n\n"
                    f"Found {len(zip_files_subdir)} ZIP file(s) in subdirectories.\n\n"
                    "Include files from subdirectories?"
                )
                if result:
                    zip_files = zip_files_subdir
            
            if not zip_files:
                messagebox.showinfo(
                    "No ZIP Files Found",
                    f"No ZIP files found in:\n{folder}\n\nPlease select a folder containing .zip files."
                )
                return
        
        # Add all ZIP files directly
        count = 0
        total_size = 0
        for zf in sorted(zip_files):
            self.add_file_to_list(str(zf))
            count += 1
            total_size += os.path.getsize(zf)
        
        if count > 0:
            size_str = self.format_size(total_size)
            self.log(f"Added {count} ZIP file(s) from '{self.selected_folder_name}' ({size_str})", "success")
            # Update files status label (above tabs)
            self.files_status_label.configure(
                text=f"{count} ZIP file(s) from '{self.selected_folder_name}' ({size_str}) - Click 'Start' to process",
                foreground=self.SUCCESS_COLOR
            )
    
    def clear_files(self):
        """Clear all files and reset app to fresh state"""
        # Clear file tree
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self.file_list.clear()
        self.selected_folder_name = None
        self.input_folder_path = None
        self.files_status_label.configure(text="No files selected", foreground=self.PRIMARY_COLOR)
        self.open_folder_btn.configure(state=tk.DISABLED)
        self.output_path_label.configure(text="Output: Not set", foreground="gray")
        
        # Reset processing state
        self.is_processing = False
        self.stop_requested = False
        self.output_folder = None
        
        # Clear stats and logs
        self.all_stats.clear()
        self.log_entries.clear()
        self.ram_monitoring_logs.clear()
        
        # Reset memory monitor
        self.memory_monitor.reset()
        
        # Reset worker statuses
        for worker in self.worker_statuses.values():
            worker.reset()
        
        # Reset worker UI displays
        for i in range(1, 5):
            getattr(self, f'worker{i}_file_label').configure(text="Waiting...", foreground="gray")
            getattr(self, f'worker{i}_progress')['value'] = 0
            getattr(self, f'worker{i}_stage_label').configure(text="", foreground="gray")
        
        # Reset progress counter
        self.progress_counter_label.configure(text="Processed: 0 | Remaining: 0")
        self.elapsed_label.configure(text="Elapsed: 0s")
        
        # Reset main progress bars
        self.overall_progress['value'] = 0
        try:
            self.current_progress.stop()  # Stop indeterminate animation if running
        except:
            pass
        self.current_progress.configure(mode='determinate')  # Reset to determinate mode
        self.current_progress['value'] = 0
        self.current_file_label.configure(text="Current: -", foreground="gray")
        
        # Reset RAM budget displays (global/app only)
        self.app_ram_progress['value'] = 0
        self.app_ram_label.configure(text="0 MB")
        # If you have a global RAM label/progress, reset here as well
        if hasattr(self, 'global_ram_label'):
            self.global_ram_label.configure(text="0%/50%")
        if hasattr(self, 'system_ram_progress'):
            self.system_ram_progress['value'] = 0
        
        # Clear summary tree
        for item in self.summary_tree.get_children():
            self.summary_tree.delete(item)
        
        # Clear running row trackers
        self.current_summary_row_id = None
        self.current_summary_rows.clear()
        self.running_row_start_times.clear()
        
        # Clear log text
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)
        
        # Clear log queue (pending messages)
        while not self.log_queue.empty():
            try:
                self.log_queue.get_nowait()
            except:
                break
        
        # Clear File Queue in Performance Monitor
        if hasattr(self, 'queue_listbox'):
            self.queue_listbox.delete(0, tk.END)
        
        # Reset queue labels
        self.large_queue_label.configure(text="0")
        self.small_queue_label.configure(text="0")
        self.processed_count_label.configure(text="0/0")
        
        # Reset summary header
        self.summary_header.configure(text="Ready to process files", foreground="gray")
        
        # Reset status label
        self.status_label.configure(text="Ready", foreground="gray")
        
        # Reset dual queue
        self.dual_queue = DualLaneQueue()
        
        # Update status
        self.update_status()
    
    def remove_selected(self):
        """Remove selected files from list"""
        selected = self.file_tree.selection()
        for item in selected:
            self.file_tree.delete(item)
        # Rebuild file_list
        self.file_list = [(self.file_tree.item(item, 'tags')[0], 
                          os.path.getsize(self.file_tree.item(item, 'tags')[0]), 
                          "Pending") 
                         for item in self.file_tree.get_children()]
        self.update_status()
    
    def update_status(self):
        """Update status bar"""
        count = len(self.file_tree.get_children())
        total_size = sum(f[1] for f in self.file_list) if self.file_list else 0
        self.status_label.configure(text=f"{count} file(s) | Total: {self.format_size(total_size)}")
    
    def calculate_timeout(self, total_size_mb):
        """Calculate timeout based on total file size (configurable) - supports up to 3GB"""
        if total_size_mb < 50:
            return CONFIG.get('timeout_under_50mb', 3) * 60
        elif total_size_mb < 100:
            return CONFIG.get('timeout_50_to_100mb', 5) * 60
        elif total_size_mb < 200:
            return CONFIG.get('timeout_100_to_200mb', 7) * 60
        elif total_size_mb < 500:
            return CONFIG.get('timeout_200_to_500mb', 15) * 60
        elif total_size_mb < 1024:
            return CONFIG.get('timeout_500mb_to_1gb', 25) * 60
        elif total_size_mb < 2048:
            return CONFIG.get('timeout_1gb_to_2gb', 45) * 60
        else:
            return CONFIG.get('timeout_over_2gb', 90) * 60  # 90 minutes for 2GB+
    
    def update_item_status(self, item_id, status):
        """Update status of an item in the tree"""
        values = list(self.file_tree.item(item_id)['values'])
        values[3] = status  # Status is now column 4 (index 3)
        self.file_tree.item(item_id, values=values)
    
    def update_item_lane(self, item_id, lane, worker_id):
        """Update lane and worker info for an item"""
        values = list(self.file_tree.item(item_id)['values'])
        # Show lane type with worker ID (e.g., "Heavy [1]" or "Light [3]")
        worker_num = worker_id.split('_')[1] if '_' in worker_id else '?'
        if lane == 'large':
            values[2] = f"Heavy [{worker_num}]"
        else:
            values[2] = f"Light [{worker_num}]"
        self.file_tree.item(item_id, values=values)
    
    def _count_active_workers(self):
        """Count how many workers are currently active"""
        count = 0
        for wid in ['large_1', 'large_2', 'small_1', 'small_2']:
            if self.worker_statuses[wid].state == 'processing':
                count += 1
        return count
    
    def _get_active_file_names(self):
        """Get comma-separated list of files currently being processed"""
        files = []
        for wid in ['large_1', 'large_2', 'small_1', 'small_2']:
            status = self.worker_statuses[wid].get_status()
            if status['state'] == 'processing' and status['current_file']:
                # Truncate filename for display
                fname = status['current_file']
                if len(fname) > 15:
                    fname = fname[:12] + '...'
                files.append(fname)
        return ', '.join(files) if files else ''
    
    def start_processing(self):
        """Start processing files"""
        if not self.file_tree.get_children():
            messagebox.showwarning("No Files", "Please add ZIP files to process.")
            return
        
        self.is_processing = True
        self.stop_requested = False
        self.all_stats.clear()
        self.log_entries.clear()  # Clear log entries for new processing run
        self.ram_monitoring_logs.clear()  # Clear RAM monitoring logs for new run
        
        # Clear summary table for new run
        for item in self.summary_tree.get_children():
            self.summary_tree.delete(item)
        self.running_row_start_times.clear()  # Clear running time trackers
        self.summary_header.configure(text="Processing: 0/{} | Workers Active: 0".format(len(self.file_tree.get_children())), foreground=self.PRIMARY_COLOR)
        
        # Start timing
        self.processing_start_time = time.time()
        self.start_elapsed_timer()
        
        # Start running time updates for summary rows
        self.root.after(500, self.update_running_row_times)
        
        # Disable buttons
        self.start_btn.configure(state=tk.DISABLED)
        self.stop_btn.configure(state=tk.NORMAL)
        self.add_files_btn.configure(state=tk.DISABLED)
        self.add_folder_btn.configure(state=tk.DISABLED)
        self.clear_btn.configure(state=tk.DISABLED)
        
        # Reset progress
        self.overall_progress['value'] = 0
        self.current_progress['value'] = 0
        total_files = len(self.file_tree.get_children())
        self.progress_counter_label.configure(text=f"Processed: 0 | Remaining: {total_files}")
        
        # Create output folder in the same location as input files
        # Use input_folder_path if set, otherwise use app directory
        if self.input_folder_path:
            output_base_dir = self.input_folder_path
        else:
            output_base_dir = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
        
        now = datetime.now()
        date_str = now.strftime("%m-%d-%Y")  # Format: 03-22-2026
        
        # Build folder name: Concatenate_files_Date_FolderName or Concatenate_files_Date
        if self.selected_folder_name:
            base_folder_name = f"Concatenate_files_{date_str}_{self.selected_folder_name}"
        else:
            base_folder_name = f"Concatenate_files_{date_str}"
        
        # First, try without counter
        folder_name = base_folder_name
        self.output_folder = output_base_dir / folder_name
        
        # Only add counter if folder already exists
        counter = 1
        while self.output_folder.exists():
            counter += 1
            folder_name = f"{base_folder_name}_{counter}"
            self.output_folder = output_base_dir / folder_name
        
        self.output_folder.mkdir(exist_ok=True)
        
        self.log(f"Output folder: {self.output_folder}", "info")
        
        # Update output path label and enable button
        self.output_path_label.configure(text=f"Output: {self.output_folder.name}", foreground=self.PRIMARY_COLOR)
        self.open_folder_btn.configure(state=tk.NORMAL)
        
        # Choose processing mode
        if self.parallel_enabled:
            # Stop idle memory refresh (worker display will handle it during processing)
            if self.live_memory_timer_id:
                try:
                    self.root.after_cancel(self.live_memory_timer_id)
                except:
                    pass
                self.live_memory_timer_id = None
            
            # Initialize dual queue
            self.dual_queue.classify_and_add(self.file_list)
            
            # Dynamic rebalancing if needed
            rebalanced = self.dual_queue.rebalance_if_needed()
            if rebalanced > 0:
                self.log(f"Rebalanced: Moved {rebalanced} file(s) to heavy queue for better distribution", "info")
            
            # Log queue stats
            queue_stats = self.dual_queue.get_stats()
            self.log(f"Multi-Task mode: {queue_stats['large_count']} heavy files, {queue_stats['small_count']} light files", "info")
            
            # Start worker update timer
            self.update_worker_display()
            
            # Start parallel processing
            thread = threading.Thread(target=self.process_files_parallel, daemon=True)
            thread.start()
        else:
            # Start sequential processing thread
            thread = threading.Thread(target=self.process_files, daemon=True)
            thread.start()
    
    def start_elapsed_timer(self):
        """Start the elapsed time display timer"""
        def update_elapsed():
            if self.closing:
                return
            if self.is_processing:
                elapsed = time.time() - self.processing_start_time
                if elapsed < 60:
                    time_str = f"{int(elapsed)}s"
                elif elapsed < 3600:
                    mins = int(elapsed // 60)
                    secs = int(elapsed % 60)
                    time_str = f"{mins}m {secs}s"
                else:
                    hours = int(elapsed // 3600)
                    mins = int((elapsed % 3600) // 60)
                    time_str = f"{hours}h {mins}m"
                
                self.elapsed_label.configure(text=f"⏱ Elapsed: {time_str}")
                if not self.closing:
                    self.elapsed_timer_id = self.root.after(1000, update_elapsed)
        
        update_elapsed()
    
    def stop_processing(self):
        """Stop processing"""
        self.stop_requested = True
        self.log("Stop requested...", "warning")
    
    def process_files(self):
        """Process all files (runs in thread)"""
        items = self.file_tree.get_children()
        total = len(items)
        start_time = time.time()
        
        # Calculate timeout
        total_size_mb = sum(f[1] for f in self.file_list) / (1024 * 1024)
        timeout_seconds = self.calculate_timeout(total_size_mb)
        
        self.log(f"Processing {total} file(s)...", "info")
        self.log(f"Timeout: {timeout_seconds // 60} minutes", "info")
        
        for i, item in enumerate(items):
            if self.stop_requested:
                self.log("Processing stopped by user.", "warning")
                break
            
            # Check timeout
            elapsed = time.time() - start_time
            if elapsed > timeout_seconds:
                # Ask for more time
                self.root.after(0, lambda: self.ask_extend_time())
            
            filepath = self.file_tree.item(item, 'tags')[0]
            filename = os.path.basename(filepath)
            
            self.root.after(0, lambda f=filename: self.current_file_label.configure(text=f"Current File: {f}"))
            self.root.after(0, lambda i=item: self.update_item_status(i, "🔄 Processing..."))
            self.root.after(0, lambda: self.current_progress.configure(value=0))
            
            stats = self.process_single_zip(filepath)
            self.all_stats.append(stats)
            
            # Update status
            if "Success" in stats.status:
                self.root.after(0, lambda i=item: self.update_item_status(i, "✅ Success"))
            else:
                self.root.after(0, lambda i=item: self.update_item_status(i, "❌ Failed"))
            
            # Update summary table in real-time
            self.root.after(0, lambda s=stats: self.add_summary_row(s))
            
            # Update overall progress and counter
            progress = ((i + 1) / total) * 100
            processed = i + 1
            remaining = total - processed
            self.root.after(0, lambda p=progress: self.overall_progress.configure(value=p))
            self.root.after(0, lambda proc=processed, rem=remaining: self.progress_counter_label.configure(
                text=f"Processed: {proc} | Remaining: {rem}"))
        
        # Calculate total time
        self.total_processing_time = time.time() - start_time
        
        # Generate report
        self.generate_excel_report()
        
        # Done
        success_count = sum(1 for s in self.all_stats if "Success" in s.status)
        
        # Format time
        if self.total_processing_time < 60:
            time_str = f"{self.total_processing_time:.1f}s"
        elif self.total_processing_time < 3600:
            mins = int(self.total_processing_time // 60)
            secs = int(self.total_processing_time % 60)
            time_str = f"{mins}m {secs}s"
        else:
            hours = int(self.total_processing_time // 3600)
            mins = int((self.total_processing_time % 3600) // 60)
            time_str = f"{hours}h {mins}m"
        
        self.log(f"Complete! {success_count}/{total} succeeded in {time_str}", "success")
        
        self.root.after(0, self.processing_complete)
    
    def process_files_parallel(self):
        """Process files using parallel workers (large lane: 2 workers, small lane: 2 workers)"""
        start_time = time.time()
        total = self.dual_queue.total_files
        
        # Calculate timeout
        total_size_mb = sum(f[1] for f in self.file_list) / (1024 * 1024)
        timeout_seconds = self.calculate_timeout(total_size_mb)
        
        self.log(f"Processing {total} file(s) with multi-task (4 workers)...", "info")
        self.log(f"Timeout: {timeout_seconds // 60} minutes", "info")
        
        # Lock for thread-safe stats updates
        stats_lock = threading.Lock()
        
        # Create task threads
        workers = []
        
        # Primary processing workers (2) - for large/heavy files
        for i in range(LARGE_LANE_WORKERS):
            worker_id = f'large_{i+1}'
            worker = threading.Thread(
                target=self._worker_loop,
                args=(worker_id, 'large', stats_lock),
                daemon=True
            )
            workers.append(worker)
            self.worker_threads[worker_id] = worker
        
        # Quick processing workers (2) - for small/light files
        for i in range(SMALL_LANE_WORKERS):
            worker_id = f'small_{i+1}'
            worker = threading.Thread(
                target=self._worker_loop,
                args=(worker_id, 'small', stats_lock),
                daemon=True
            )
            workers.append(worker)
            self.worker_threads[worker_id] = worker
        
        try:
            # Start all workers
            for worker in workers:
                worker.start()

            # Wait for workers, but stay responsive to Stop
            while True:
                alive = [w for w in workers if w.is_alive()]
                if not alive:
                    break
                if self.stop_requested:
                    # Don't block forever; allow UI to complete and partial report to generate
                    self.log("Stop requested: waiting briefly for workers to exit...", "warning")
                    for w in alive:
                        w.join(timeout=0.2)
                    still_alive = [w for w in workers if w.is_alive()]
                    if still_alive:
                        self.log(f"Warning: {len(still_alive)} worker(s) still busy; finishing UI without waiting.", "warning")
                    break
                time.sleep(0.1)

            # Calculate total time
            self.total_processing_time = time.time() - start_time

            # Generate report (partial if stopped)
            try:
                if not self.stop_requested:
                    self.generate_excel_report()
                else:
                    # Still generate a report for completed items
                    self.generate_excel_report()
            except Exception as e:
                self.log(f"Report generation failed: {simplify_error(e)}", "error")

            # Done
            success_count = sum(1 for s in self.all_stats if "Success" in s.status)

            # Format time
            if self.total_processing_time < 60:
                time_str = f"{self.total_processing_time:.1f}s"
            elif self.total_processing_time < 3600:
                mins = int(self.total_processing_time // 60)
                secs = int(self.total_processing_time % 60)
                time_str = f"{mins}m {secs}s"
            else:
                hours = int(self.total_processing_time // 3600)
                mins = int((self.total_processing_time % 3600) // 60)
                time_str = f"{hours}h {mins}m"

            if self.stop_requested:
                self.log(f"Stopped. {success_count}/{total} succeeded in {time_str}", "warning")
            else:
                self.log(f"Complete! {success_count}/{total} succeeded in {time_str}", "success")
        finally:
            self.root.after(0, self.processing_complete)
    
    def _worker_loop(self, worker_id, original_lane, stats_lock):
        """Worker loop that processes files from its assigned lane first, then helps other lane.
        
        Key: RAM budget stays with the WORKER, not the queue it's working from.
        - large workers: Use 40% RAM budget (20% each)
        - small workers: Use 10% RAM budget (5% each)
        """
        worker_status = self.worker_statuses[worker_id]
        huge_threshold_bytes = int(CONFIG.get('huge_file_threshold_mb', 500) * 1024 * 1024)
        
        # Get exclusive mode threshold from config
        exclusive_threshold_bytes = int(CONFIG.get('exclusive_mode_threshold_mb', 200) * 1024 * 1024)
        
        while not self.stop_requested:
            # === SHARED VM MODE: Wait if exclusive mode is active ===
            # If another worker has exclusive mode (processing a large file), wait
            if exclusive_threshold_bytes > 0:  # 0 = disabled
                while self._exclusive_active.is_set() and self._exclusive_owner != worker_id:
                    if self.stop_requested:
                        return
                    time.sleep(0.5)  # Wait for exclusive operation to finish
            
            # Try preferred queue first.
            if self.stop_requested:
                self.log(f"[{worker_id}] Stop requested, exiting worker loop.", "warning")
                break

            if original_lane == 'large':
                # If another heavy worker is already processing a huge file, avoid starting
                # another huge heavy job concurrently. Help the small queue instead.
                if self._huge_heavy_active.is_set() and self._huge_heavy_owner != worker_id:
                    file_info = self.dual_queue.get_next_small()
                    source_queue = 'small'
                else:
                    file_info = self.dual_queue.get_next_large()
                    source_queue = 'large'
                if file_info is None:
                    # Help with small queue if large is empty
                    file_info = self.dual_queue.get_next_small()
                    source_queue = 'small'
            else:
                # Do NOT steal from large lane: keeps large files on primary workers only
                file_info = self.dual_queue.get_next_small()
                source_queue = 'small'

            if self.stop_requested:
                self.log(f"[{worker_id}] Stop requested before processing file, exiting.", "warning")
                break

            if file_info is None:
                break

            filepath, size, complexity = file_info
            filename = os.path.basename(filepath)

            # === SHARED VM MODE: Acquire exclusive mode for large files ===
            exclusive_set = False
            if exclusive_threshold_bytes > 0 and size >= exclusive_threshold_bytes:
                with self._exclusive_lock:
                    # Wait for any current exclusive operation to finish
                    while self._exclusive_active.is_set() and self._exclusive_owner != worker_id:
                        if self.stop_requested:
                            return
                        self._exclusive_lock.release()
                        time.sleep(0.5)
                        self._exclusive_lock.acquire()
                    # Acquire exclusive mode
                    self._exclusive_active.set()
                    self._exclusive_owner = worker_id
                    exclusive_set = True
                    self.log(f"[{worker_id}] Exclusive mode: Processing large file ({size/(1024*1024):.0f} MB)", "info")

            # If this is a huge file on a heavy worker, mark heavy-exclusive active.
            huge_heavy_set = False
            if original_lane == 'large' and size >= huge_threshold_bytes:
                with self._huge_heavy_lock:
                    if not self._huge_heavy_active.is_set():
                        self._huge_heavy_owner = worker_id
                        self._huge_heavy_active.set()
                        huge_heavy_set = True
                    elif self._huge_heavy_owner != worker_id:
                        # Another worker owns huge-heavy; defer this heavy job.
                        # Also release exclusive mode if we set it
                        if exclusive_set:
                            with self._exclusive_lock:
                                self._exclusive_owner = None
                                self._exclusive_active.clear()
                        self.dual_queue.requeue(filepath, size, lane='large')
                        time.sleep(0.2)
                        continue

            # Enforce: files >100MB only on primary workers
            if original_lane == 'small' and size >= (RESTRICT_TO_PRIMARY_WORKERS_MB * 1024 * 1024):
                # Release exclusive mode if we set it
                if exclusive_set:
                    with self._exclusive_lock:
                        self._exclusive_owner = None
                        self._exclusive_active.clear()
                self.dual_queue.requeue(filepath, size, lane='large')
                time.sleep(0.1)
                continue

            # Estimate memory and acquire from global budget (waits instead of paging).
            # IMPORTANT: For huge files (>= 500 MB), linearization uses ~5.5× output size in RAM.
            # Using accurate estimates prevents oversubscription that slows large files.
            use_temp = size >= (LARGE_FILE_THRESHOLD_MB * 1024 * 1024)
            
            # Memory estimation based on observed actual usage:
            # - Huge files (>= 500 MB): Use 5.5× size (linearization spike)
            # - Large files: Use max(1.2× size, 0.4× complexity)
            if size >= huge_threshold_bytes:  # >= 500 MB
                base_estimate = size * 5.5  # Linearization uses ~5.5× output size
            else:
                base_estimate = max(size * 1.2, float(complexity) * 0.40)
            estimated_mem = base_estimate * (0.90 if use_temp else 1.0)
            # Floor to avoid tiny reservations
            estimated_mem = max(512 * 1024 * 1024, estimated_mem)

            acquired = self.memory_monitor.acquire(estimated_mem, stop_check=lambda: self.stop_requested)
            if not acquired:
                if huge_heavy_set:
                    with self._huge_heavy_lock:
                        if self._huge_heavy_owner == worker_id:
                            self._huge_heavy_owner = None
                            self._huge_heavy_active.clear()
                # Release exclusive mode if we set it
                if exclusive_set:
                    with self._exclusive_lock:
                        self._exclusive_owner = None
                        self._exclusive_active.clear()
                break

            try:
                if self.stop_requested:
                    self.log(f"[{worker_id}] Stop requested after RAM acquire, skipping file.", "warning")
                    break
                # Update worker status
                worker_status.start_file(filepath, size)
                # Update UI - find tree item for this file and update lane + status
                for item in self.file_tree.get_children():
                    if self.file_tree.item(item, 'tags')[0] == filepath:
                        self.root.after(0, lambda i=item, l=source_queue, w=worker_id: self.update_item_lane(i, l, w))
                        self.root.after(0, lambda i=item: self.update_item_status(i, f"🔄 Processing"))
                        break
                # Update summary header with active processing info (no file names)
                queue_stats = self.dual_queue.get_stats()
                active_text = f"Processing: {queue_stats['processed']}/{queue_stats['total_files']} | Workers Active: {self._count_active_workers()}"
                self.root.after(0, lambda t=active_text: self.summary_header.configure(text=t, foreground=self.PRIMARY_COLOR))
                # Add running row to summary tree for this worker
                self.root.after(0, lambda fn=filename, wid=worker_id: self.add_running_summary_row(fn, "Starting...", worker_id=wid))
                # Process the file, but check stop_requested before and after
                if self.stop_requested:
                    self.log(f"[{worker_id}] Stop requested before file processing, skipping.", "warning")
                    break
                stats = self.process_single_zip_with_worker(filepath, worker_status, use_temp)
                if self.stop_requested:
                    self.log(f"[{worker_id}] Stop requested after file processing, breaking.", "warning")
                    break
                # Update stats thread-safely
                with stats_lock:
                    self.all_stats.append(stats)
                # Mark as processed
                self.dual_queue.mark_processed()
                worker_status.complete_file()
                # Update UI
                if "Success" in stats.status:
                    for item in self.file_tree.get_children():
                        if self.file_tree.item(item, 'tags')[0] == filepath:
                            self.root.after(0, lambda i=item: self.update_item_status(i, "✅ Success"))
                            break
                else:
                    for item in self.file_tree.get_children():
                        if self.file_tree.item(item, 'tags')[0] == filepath:
                            self.root.after(0, lambda i=item: self.update_item_status(i, "❌ Failed"))
                            break
                # Add to summary (first clear the running row)
                self.root.after(0, lambda wid=worker_id: self._clear_running_row(wid))
                self.root.after(0, lambda s=stats: self.add_summary_row(s))
                # Update progress
                queue_stats = self.dual_queue.get_stats()
                progress = (queue_stats['processed'] / queue_stats['total_files']) * 100 if queue_stats['total_files'] > 0 else 0
                self.root.after(0, lambda p=progress: self.overall_progress.configure(value=p))
                self.root.after(0, lambda q=queue_stats: self.progress_counter_label.configure(
                    text=f"Processed: {q['processed']} | Remaining: {q['remaining']}"))
            finally:
                self.memory_monitor.release(estimated_mem)
                if huge_heavy_set:
                    with self._huge_heavy_lock:
                        if self._huge_heavy_owner == worker_id:
                            self._huge_heavy_owner = None
                            self._huge_heavy_active.clear()
                # Release exclusive mode if we set it
                if exclusive_set:
                    with self._exclusive_lock:
                        if self._exclusive_owner == worker_id:
                            self._exclusive_owner = None
                            self._exclusive_active.clear()
        # Mark worker as idle
        worker_status.state = 'idle'
    
    def process_single_zip_with_worker(self, zip_path, worker_status, use_temp):
        """Process a single ZIP file with worker status updates"""
        stats = ProcessingStats()
        stats.source_file = os.path.basename(zip_path)
        start_time = time.time()
        stage_timing = {}
        
        base_name = Path(zip_path).stem
        self.log(f"[{worker_status.worker_id}] Processing: {base_name}", "info")
        
        # Update worker stage
        worker_status.update(5, "Unzipping...")
        
        temp_dir = None
        try:
            # Verify file exists
            if not os.path.exists(zip_path):
                raise FileNotFoundError(f"ZIP file not found: {stats.source_file}")
            
            # Create temp directory
            temp_dir = tempfile.mkdtemp()
            
            # Safe ZIP extraction
            try:
                unzip_start = time.perf_counter()
                safe_extract_zip(zip_path, temp_dir, stop_check=lambda: self.stop_requested)
                unzip_end = time.perf_counter()
                stats.unzip_seconds = max(0.0, unzip_end - unzip_start)
                FILE_LOGGER.info(f"[{worker_status.worker_id}] Extracted: {stats.source_file}")
            except SecurityError as e:
                FILE_LOGGER.error(f"Security violation in {stats.source_file}: {e}")
                raise Exception(f"Security error: {simplify_error(e)}")
            except zipfile.BadZipFile:
                raise Exception("Invalid or corrupted ZIP file")
            
            worker_status.update(15, "Scanning...")
            
            # Call the existing concatenation logic
            # We reuse the same logic from process_single_zip but with worker status updates
            result = self._process_zip_contents(temp_dir, base_name, worker_status, use_temp, stage_timing=stage_timing)
            
            stats.output_file = result.get('output_file', f"{base_name}.pdf")
            stats.output_size = result.get('output_size', 0)
            stats.pdfs_appended = result.get('pdfs_appended', 0)
            stats.pdfs_list = result.get('pdfs_list', [])
            stats.attachments_count = result.get('attachments_count', 0)
            stats.attachments_list = result.get('attachments_list', [])
            stats.pages_count = result.get('pages_count', 0)
            stats.status = "Success"
            stats.time_seconds = time.time() - start_time

            # Stage timings
            stats.scan_seconds = float(stage_timing.get('scan_seconds', 0.0) or 0.0)
            stats.merge_seconds = float(stage_timing.get('merge_seconds', 0.0) or 0.0)
            stats.save_seconds = float(stage_timing.get('save_seconds', 0.0) or 0.0)
            
            self.log(f"  [{worker_status.worker_id}] ✓ Complete: {stats.output_file} ({self.format_size(stats.output_size)}, {stats.pages_count} pages)", "success")
            
        except Exception as e:
            error_msg = simplify_error(e)
            stats.status = f"Failed: {error_msg}"
            stats.time_seconds = time.time() - start_time
            self.log(f"  [{worker_status.worker_id}] ERROR: {error_msg}", "error")
            
            # Copy failed ZIP to failed folder
            self._copy_to_failed_folder(zip_path)
        
        finally:
            if temp_dir and os.path.exists(temp_dir):
                try:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                except Exception:
                    pass
        
        return stats
    
    def _process_zip_contents(self, temp_dir, base_name, worker_status, use_temp, stage_timing=None):
        """Process the contents of an extracted ZIP - called by both sequential and parallel modes"""
        # Find main PDF and other files
        main_pdf_name = f"{base_name}.pdf"
        main_pdf_path = None
        pdfs_to_append = []
        attachments = []
        seen_files = set()
        
        # Folders to skip
        skip_folders = {'user usage agreement attachments', 'usageagreement', 'additionalsupportingdocuments'}
        skip_files_config = CONFIG.get('skip_files', ['UsageAgreement.pdf'])
        skip_files_lower = {s.lower() for s in skip_files_config}
        
        scan_start = time.perf_counter()
        # Single walk to find all files
        for root, dirs, files in os.walk(temp_dir):
            dirs[:] = [d for d in dirs if d.lower() not in skip_folders]
            
            current_folder = os.path.basename(root).lower()
            if current_folder in skip_folders:
                continue
            
            for f in sorted(files):
                if f in seen_files:
                    continue
                seen_files.add(f)
                
                full_path = os.path.join(root, f)
                
                if not os.path.isfile(full_path):
                    continue
                
                if f == main_pdf_name and main_pdf_path is None:
                    main_pdf_path = full_path
                    continue
                
                f_lower = f.lower()
                if f_lower == "usageagreement.pdf":
                    continue
                
                if f_lower in skip_files_lower:
                    continue
                
                if f_lower.endswith('.pdf'):
                    try:
                        with Pdf.open(full_path) as test_pdf:
                            pdfs_to_append.append((f, full_path))
                    except pikepdf.PasswordError:
                        self.log(f"  Skipped (password protected): {f}", "warning")
                    except Exception:
                        self.log(f"  Skipped (cannot open): {f}", "warning")
                else:
                    attachments.append((f, full_path))

        scan_end = time.perf_counter()
        if stage_timing is not None:
            stage_timing['scan_seconds'] = max(0.0, scan_end - scan_start)
        
        if not main_pdf_path:
            raise Exception(f"Main PDF not found: {main_pdf_name}")
        
        worker_status.update(25, "Reading PDFs...")
        
        # Output path (temp + atomic move for reliability)
        output_path = self.output_folder / f"{base_name}.pdf"
        tmp_output = output_path.with_suffix(output_path.suffix + ".tmp")
        try:
            if tmp_output.exists():
                tmp_output.unlink(missing_ok=True)
        except Exception:
            pass

        # Use the existing concatenation function
        total_pages = self.concatenate_pdfs_with_bookmarks(
            main_pdf_path,
            pdfs_to_append,
            attachments,
            str(tmp_output),
            worker_status=worker_status,
            stage_timing=stage_timing
        )

        # Atomic replace into final location
        try:
            os.replace(str(tmp_output), str(output_path))
        finally:
            # Best-effort cleanup if replace failed
            if tmp_output.exists() and not output_path.exists():
                try:
                    tmp_output.unlink(missing_ok=True)
                except Exception:
                    pass
        
        return {
            'output_file': f"{base_name}.pdf",
            'output_size': os.path.getsize(output_path) if output_path.exists() else 0,
            'pdfs_appended': len(pdfs_to_append),
            'pdfs_list': [p[0] for p in pdfs_to_append],
            'attachments_count': len(attachments),
            'attachments_list': [a[0] for a in attachments],
            'pages_count': total_pages
        }

    def process_single_zip(self, zip_path):
        """Process a single ZIP file with robust error handling"""
        stats = ProcessingStats()
        stats.source_file = os.path.basename(zip_path)
        start_time = time.time()
        stage_timing = {}
        
        base_name = Path(zip_path).stem
        self.log(f"Processing: {base_name}", "info")
        
        # Add running row to summary
        self.root.after(0, lambda: self.add_running_summary_row(stats.source_file, "Unzipping..."))
        
        temp_dir = None
        try:
            # Verify file exists
            if not os.path.exists(zip_path):
                raise FileNotFoundError(f"ZIP file not found: {stats.source_file}")
            
            # Create temp directory with restricted permissions
            temp_dir = tempfile.mkdtemp()
            
            # === SECURITY: Safe ZIP extraction (prevents ZIP Slip) ===
            self.log(f"  Unzipping: {stats.source_file}", "info")
            try:
                unzip_start = time.perf_counter()
                safe_extract_zip(zip_path, temp_dir, stop_check=lambda: self.stop_requested)
                unzip_end = time.perf_counter()
                stats.unzip_seconds = max(0.0, unzip_end - unzip_start)
                FILE_LOGGER.info(f"Extracted: {stats.source_file}")
            except SecurityError as e:
                FILE_LOGGER.error(f"Security violation in {stats.source_file}: {e}")
                raise Exception(f"Security error: {simplify_error(e)}")
            except zipfile.BadZipFile:
                raise Exception("Invalid or corrupted ZIP file")
            except Exception as e:
                raise Exception(f"Cannot extract ZIP: {simplify_error(e)}")
            
            # Update progress to 10% after unzipping
            self.root.after(0, lambda: self.current_progress.configure(value=10))
            self.root.after(0, lambda: self.add_running_summary_row(stats.source_file, "Scanning..."))
            
            # === GENERAL MODE: Detect specific attachment folders ===
            scan_start = time.perf_counter()
            main_pdf_name = f"{base_name}.pdf"
            main_pdf_path = None
            
            # Attachment folder paths (case-insensitive detection)
            form_attachments_folder = None
            rate_rule_attachments_folder = None
            supporting_attachments_folder = None
            attachments = []  # Non-PDF attachments
            
            # Folders to skip completely
            skip_folders_lower = {'user usage agreement attachments', 'usageagreement'}
            
            # Folder name mappings (lowercase -> category)
            FOLDER_MAPPINGS = {
                'form attachments': 'form',
                'rate-rule attachments': 'rate_rule',
                'supporting document attachments': 'supporting'
            }
            
            # First pass: Find main PDF and identify folders
            for item in os.listdir(temp_dir):
                item_path = os.path.join(temp_dir, item)
                item_lower = item.lower()
                
                if os.path.isfile(item_path):
                    if item == main_pdf_name:
                        main_pdf_path = item_path
                elif os.path.isdir(item_path):
                    if item_lower in skip_folders_lower:
                        continue  # Skip this folder
                    elif item_lower == 'form attachments':
                        form_attachments_folder = item_path
                    elif item_lower == 'rate-rule attachments':
                        rate_rule_attachments_folder = item_path
                    elif item_lower == 'supporting document attachments':
                        supporting_attachments_folder = item_path
            
            if not main_pdf_path:
                raise Exception(f"Main PDF not found: {main_pdf_name}")
            
            self.log(f"  Found main PDF: {main_pdf_name}", "info")
            
            # Read PDFs from each attachment folder
            form_pdfs = self._read_pdfs_from_folder(form_attachments_folder)
            rate_rule_pdfs = self._read_pdfs_from_folder(rate_rule_attachments_folder)
            supporting_pdfs = self._read_pdfs_from_folder(supporting_attachments_folder)
            
            # Collect non-PDF attachments from all folders (except skipped ones)
            skip_files_config = CONFIG.get('skip_files', ['UsageAgreement.pdf'])
            skip_files_lower = {s.lower() for s in skip_files_config}
            
            for root, dirs, files in os.walk(temp_dir):
                # Skip specific folders
                dirs[:] = [d for d in dirs if d.lower() not in skip_folders_lower]
                
                current_folder = os.path.basename(root).lower()
                if current_folder in skip_folders_lower:
                    continue
                
                for f in sorted(files):
                    f_lower = f.lower()
                    
                    # Skip main PDF, UsageAgreement, and PDFs (PDFs handled separately)
                    if f == main_pdf_name:
                        continue
                    if f_lower == "usageagreement.pdf":
                        continue
                    if f_lower in skip_files_lower:
                        continue
                    if f_lower.endswith('.pdf'):
                        continue  # PDFs are handled by folder-specific logic
                    
                    full_path = os.path.join(root, f)
                    if os.path.isfile(full_path):
                        attachments.append((f, full_path))

            scan_end = time.perf_counter()
            stats.scan_seconds = max(0.0, scan_end - scan_start)
            
            self.log(f"  Form Attachments: {len(form_pdfs)} PDFs", "info")
            self.log(f"  Rate-Rule Attachments: {len(rate_rule_pdfs)} PDFs", "info")
            self.log(f"  Supporting Attachments: {len(supporting_pdfs)} PDFs", "info")
            self.log(f"  Non-PDF Attachments: {len(attachments)}", "info")
            
            # Update running row with found counts
            total_pdfs = len(form_pdfs) + len(rate_rule_pdfs) + len(supporting_pdfs)
            self.root.after(0, lambda pdfs=total_pdfs, att=len(attachments): 
                self.add_running_summary_row(stats.source_file, "Processing PDFs...", "-", str(pdfs), str(att)))
            
            # Update progress to 20% before concatenating
            self.root.after(0, lambda: self.current_progress.configure(value=20))
            
            # Process using General mode
            output_path = self.output_folder / f"{base_name}.pdf"
            tmp_output = output_path.with_suffix(output_path.suffix + ".tmp")
            try:
                if tmp_output.exists():
                    tmp_output.unlink(missing_ok=True)
            except Exception:
                pass

            total_pages = self.process_general_mode_pdfs(
                main_pdf_path, 
                form_pdfs, 
                rate_rule_pdfs, 
                supporting_pdfs, 
                attachments, 
                str(tmp_output),
                stage_timing=stage_timing
            )

            # Atomic replace into final location
            try:
                os.replace(str(tmp_output), str(output_path))
            finally:
                if tmp_output.exists() and not output_path.exists():
                    try:
                        tmp_output.unlink(missing_ok=True)
                    except Exception:
                        pass
            
            # Stats
            stats.output_file = f"{base_name}.pdf"
            stats.output_size = os.path.getsize(output_path)
            stats.pdfs_appended = total_pdfs
            stats.pdfs_list = [p[0] for p in form_pdfs] + [p[0] for p in rate_rule_pdfs] + [p[0] for p in supporting_pdfs]
            stats.attachments_count = len(attachments)
            stats.attachments_list = [a[0] for a in attachments]
            stats.pages_count = total_pages
            stats.status = "Success"
            stats.time_seconds = time.time() - start_time

            # Merge/Save timings
            stats.merge_seconds = float(stage_timing.get('merge_seconds', 0.0) or 0.0)
            stats.save_seconds = float(stage_timing.get('save_seconds', 0.0) or 0.0)
            
            # Clear running row (will be replaced by final row)
            self.root.after(0, lambda: self._clear_running_row())
            
            self.log(f"  ✓ Complete: {stats.output_file} ({self.format_size(stats.output_size)}, {total_pages} pages) in {stats.time_seconds:.2f}s", "success")
            
        except Exception as e:
            error_msg = simplify_error(e)
            stats.status = f"Failed: {error_msg}"
            stats.time_seconds = time.time() - start_time
            # Clear running row on error
            self.root.after(0, lambda: self._clear_running_row())
            self.log(f"  ERROR: {error_msg}", "error")
            
            # Copy failed ZIP to failed folder
            self._copy_to_failed_folder(zip_path)
        
        finally:
            if temp_dir and os.path.exists(temp_dir):
                try:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                except Exception:
                    pass  # Ignore cleanup errors
        
        return stats
    
    def _copy_to_failed_folder(self, zip_path):
        """Copy a failed ZIP file to the failed folder in output directory"""
        try:
            if not self.output_folder:
                return
            
            failed_folder = self.output_folder / "failed"
            failed_folder.mkdir(exist_ok=True)
            
            source_path = Path(zip_path)
            if source_path.exists():
                dest_path = failed_folder / source_path.name
                shutil.copy2(source_path, dest_path)
                self.log(f"  Copied failed ZIP to: {dest_path.name}", "warning")
                FILE_LOGGER.info(f"Failed ZIP copied to: {dest_path}")
        except Exception as e:
            self.log(f"  Could not copy failed ZIP: {simplify_error(e)}", "warning")
    
    def _copy_outline_items(self, src_outline_items, dest_outline_parent, page_offset, dest_pdf, src_pdf):
        """Recursively copy outline items (bookmarks) with sub-bookmarks"""
        for item in src_outline_items:
            try:
                # Get the destination page number
                if item.destination is not None:
                    try:
                        # Try to get page index from destination
                        if hasattr(item.destination, '__getitem__') and len(item.destination) > 0:
                            dest_page_obj = item.destination[0]
                            # Find page index in source PDF
                            page_num = None
                            for idx, page in enumerate(src_pdf.pages):
                                if page.obj == dest_page_obj:
                                    page_num = idx
                                    break
                            if page_num is not None:
                                new_page_num = page_offset + page_num
                            else:
                                new_page_num = page_offset
                        else:
                            new_page_num = page_offset
                    except Exception:
                        new_page_num = page_offset
                else:
                    new_page_num = page_offset
                
                # Create new outline item
                title = str(item.title) if item.title else "Untitled"
                new_item = OutlineItem(title, new_page_num)
                dest_outline_parent.append(new_item)
                
                # Recursively copy children (sub-bookmarks)
                if item.children:
                    self._copy_outline_items(item.children, new_item.children, page_offset, dest_pdf, src_pdf)
            except Exception as e:
                # Log but continue with other bookmarks
                self.log(f"    Warning: Could not copy bookmark '{getattr(item, 'title', 'unknown')}'", "warning")
                continue
    
    def _read_pdf_info(self, pdf_name, pdf_path):
        """Read a single PDF and return its info (for parallel processing)."""
        try:
            src_pdf = Pdf.open(pdf_path)
            
            # Check if source has outline (bookmarks)
            src_has_outline = False
            try:
                with src_pdf.open_outline() as src_outline:
                    if src_outline.root and len(src_outline.root) > 0:
                        src_has_outline = True
            except Exception:
                pass
            
            page_count = len(src_pdf.pages)
            bookmark_name = Path(pdf_name).stem
            
            return {
                'success': True,
                'pdf_name': pdf_name,
                'pdf_path': pdf_path,
                'pdf': src_pdf,
                'page_count': page_count,
                'name': bookmark_name,
                'has_outline': src_has_outline
            }
        except Exception as e:
            return {
                'success': False,
                'pdf_name': pdf_name,
                'error': str(e)
            }
    
    def _find_bookmark_page(self, pdf, bookmark_name):
        """Find the page number for a bookmark by name (case-insensitive).
        Returns (page_number, bookmark_item) or (None, None) if not found."""
        try:
            with pdf.open_outline() as outline:
                if not outline.root:
                    return None, None
                
                for item in outline.root:
                    if item.title and item.title.lower() == bookmark_name.lower():
                        # Get page number from destination
                        if item.destination is not None:
                            try:
                                if hasattr(item.destination, '__getitem__') and len(item.destination) > 0:
                                    dest_page_obj = item.destination[0]
                                    for idx, page in enumerate(pdf.pages):
                                        if page.obj == dest_page_obj:
                                            return idx, item
                            except Exception:
                                pass
                        return 0, item  # Default to page 0 if can't determine
                return None, None
        except Exception:
            return None, None
    
    def _get_bookmark_page(self, pdf, item):
        """Get page number for a bookmark item."""
        page_num = 0
        if item.destination is not None:
            try:
                if hasattr(item.destination, '__getitem__') and len(item.destination) > 0:
                    dest_page_obj = item.destination[0]
                    for idx, page in enumerate(pdf.pages):
                        if page.obj == dest_page_obj:
                            page_num = idx
                            break
            except Exception:
                pass
        return page_num
    
    def _find_all_bookmarks_recursive(self, pdf, items, bookmarks, depth=0):
        """Recursively find all bookmarks at any nesting level."""
        for item in items:
            if item.title:
                page_num = self._get_bookmark_page(pdf, item)
                bookmarks[item.title.lower()] = {
                    'title': item.title,
                    'page': page_num,
                    'item': item,
                    'depth': depth
                }
                # Recurse into children
                if item.children:
                    self._find_all_bookmarks_recursive(pdf, item.children, bookmarks, depth + 1)
    
    def _find_all_bookmarks_info(self, pdf):
        """Get a dictionary of ALL bookmarks (including nested) with their page numbers."""
        bookmarks = {}
        try:
            with pdf.open_outline() as outline:
                if not outline.root:
                    return bookmarks
                self._find_all_bookmarks_recursive(pdf, outline.root, bookmarks)
        except Exception:
            pass
        return bookmarks
    
    def _find_bookmark_by_pattern(self, bookmarks_info, patterns):
        """Find a bookmark that matches any of the given patterns (partial match).
        
        Args:
            bookmarks_info: Dictionary from _find_all_bookmarks_info
            patterns: List of patterns to search for (case-insensitive partial match)
            
        Returns:
            (bookmark_key, bookmark_info) or (None, None) if not found
        """
        for pattern in patterns:
            pattern_lower = pattern.lower()
            for key, info in bookmarks_info.items():
                # Check if pattern is contained in bookmark title
                if pattern_lower in key:
                    return key, info
        return None, None
    
    def _read_pdfs_from_folder(self, folder_path):
        """Read all PDFs from a folder and return list of (filename, filepath) tuples."""
        pdfs = []
        if not folder_path or not os.path.exists(folder_path):
            return pdfs
        
        for f in sorted(os.listdir(folder_path)):
            if f.lower().endswith('.pdf'):
                full_path = os.path.join(folder_path, f)
                if os.path.isfile(full_path):
                    # Check if password protected
                    try:
                        with Pdf.open(full_path) as test_pdf:
                            pdfs.append((f, full_path))
                    except pikepdf.PasswordError:
                        self.log(f"    Skipped (password protected): {f}", "warning")
                    except Exception:
                        self.log(f"    Skipped (cannot open): {f}", "warning")
        return pdfs
    
    def process_general_mode_pdfs(self, main_pdf_path, form_pdfs, rate_rule_pdfs, supporting_pdfs, attachments, output_path, stage_timing=None):
        """Process PDFs in General mode with position-based insertion.
        
        Args:
            main_pdf_path: Path to main PDF
            form_pdfs: List of (name, path) for Form Attachments folder PDFs
            rate_rule_pdfs: List of (name, path) for Rate-Rule Attachments folder PDFs
            supporting_pdfs: List of (name, path) for Supporting Document Attachments folder PDFs
            attachments: List of (name, path) for non-PDF attachments
            output_path: Output file path
            
        Returns:
            total_pages: Total page count of output PDF
        """
        total_pages = 0
        
        with Pdf.open(main_pdf_path) as main_pdf:
            main_page_count = len(main_pdf.pages)
            total_pages = main_page_count
            
            self.log(f"    Main PDF: {main_page_count} pages", "info")
            
            # Get all bookmarks from main PDF
            bookmarks_info = self._find_all_bookmarks_info(main_pdf)
            
            # Log found bookmarks
            if bookmarks_info:
                self.log(f"    Found bookmarks: {', '.join([b['title'] for b in bookmarks_info.values()])}", "info")
            else:
                self.log(f"    No bookmarks found in main PDF", "warning")
            
            # Define bookmark search patterns (flexible matching)
            # Each list contains patterns to search for (first match wins)
            FORM_PATTERNS = ['form schedule', 'form schedules', 'forms schedule']
            RATE_RULE_PATTERNS = ['rate/rule schedule', 'rate rule schedule', 'raterule schedule', 'rate/rule schedules']
            SUPPORTING_PATTERNS = ['supporting document schedule', 'supporting document schedules', 'supporting documents schedule']
            SUPERSEDED_PATTERNS = ['superseded schedule item', 'superseded schedule items', 'superseded items']
            
            # Find bookmarks using flexible matching
            form_bm_key, form_bm_info = self._find_bookmark_by_pattern(bookmarks_info, FORM_PATTERNS)
            rate_rule_bm_key, rate_rule_bm_info = self._find_bookmark_by_pattern(bookmarks_info, RATE_RULE_PATTERNS)
            supporting_bm_key, supporting_bm_info = self._find_bookmark_by_pattern(bookmarks_info, SUPPORTING_PATTERNS)
            superseded_bm_key, superseded_bm_info = self._find_bookmark_by_pattern(bookmarks_info, SUPERSEDED_PATTERNS)
            
            # Check which folders have PDFs and validate parent bookmarks exist
            has_form = len(form_pdfs) > 0
            has_rate_rule = len(rate_rule_pdfs) > 0
            has_supporting = len(supporting_pdfs) > 0
            
            # Validate: if folder has PDFs, parent bookmark MUST exist
            if has_form and form_bm_info is None:
                raise Exception(f"Form Attachments folder exists but 'Form Schedule' bookmark not found in main PDF. Available: {[b['title'] for b in bookmarks_info.values()]}")
            if has_rate_rule and rate_rule_bm_info is None:
                raise Exception(f"Rate-Rule Attachments folder exists but 'Rate/Rule Schedule' bookmark not found in main PDF. Available: {[b['title'] for b in bookmarks_info.values()]}")
            if has_supporting and supporting_bm_info is None:
                raise Exception(f"Supporting Document Attachments folder exists but 'Supporting Document Schedules' bookmark not found in main PDF. Available: {[b['title'] for b in bookmarks_info.values()]}")
            
            # Get bookmark page positions (None if bookmark not found)
            form_schedule_page = form_bm_info['page'] if form_bm_info else None
            rate_rule_schedule_page = rate_rule_bm_info['page'] if rate_rule_bm_info else None
            supporting_schedule_page = supporting_bm_info['page'] if supporting_bm_info else None
            superseded_page = superseded_bm_info['page'] if superseded_bm_info else None
            
            # Store actual bookmark titles for sub-bookmark creation
            form_bookmark_title = form_bm_info['title'] if form_bm_info else 'Form Schedule'
            rate_rule_bookmark_title = rate_rule_bm_info['title'] if rate_rule_bm_info else 'Rate/Rule Schedule'
            supporting_bookmark_title = supporting_bm_info['title'] if supporting_bm_info else 'Supporting Document Schedules'
            
            # Track source PDFs to keep open
            source_pdfs = []
            
            # === Calculate insertion order and positions ===
            # We need to insert in reverse order of target position to avoid shifting issues
            # OR calculate cumulative offsets
            
            # Determine insertion logic based on available folders
            self.log(f"    Form: {len(form_pdfs)}, Rate-Rule: {len(rate_rule_pdfs)}, Supporting: {len(supporting_pdfs)}", "info")
            
            if has_form and has_rate_rule and has_supporting:
                # All three available
                # Form -> above Rate/Rule Schedule
                # Rate-Rule -> above Supporting Document Schedules
                # Supporting -> above Superseded Schedule Items (or append)
                form_insert_at = rate_rule_schedule_page
                rate_rule_insert_at = supporting_schedule_page
                supporting_insert_at = superseded_page if superseded_page is not None else None  # None = append
                
            elif has_form and has_supporting and not has_rate_rule:
                # Form + Supporting
                # Form -> above Supporting Document Schedules
                # Supporting -> above Superseded Schedule Items (or append)
                form_insert_at = supporting_schedule_page
                rate_rule_insert_at = None
                supporting_insert_at = superseded_page if superseded_page is not None else None
                
            elif has_rate_rule and has_supporting and not has_form:
                # Rate-Rule + Supporting
                # Rate-Rule -> above Supporting Document Schedules
                # Supporting -> above Superseded Schedule Items (or append)
                form_insert_at = None
                rate_rule_insert_at = supporting_schedule_page
                supporting_insert_at = superseded_page if superseded_page is not None else None
                
            elif has_form and not has_rate_rule and not has_supporting:
                # Only Form - insert above Rate/Rule Schedule if exists, else above Supporting, else append
                form_insert_at = rate_rule_schedule_page or supporting_schedule_page or superseded_page
                rate_rule_insert_at = None
                supporting_insert_at = None
                
            elif has_rate_rule and not has_form and not has_supporting:
                # Only Rate-Rule - insert above Supporting Document Schedules if exists, else append
                form_insert_at = None
                rate_rule_insert_at = supporting_schedule_page or superseded_page
                supporting_insert_at = None
                
            elif has_supporting and not has_form and not has_rate_rule:
                # Only Supporting - insert above Superseded Schedule Items (or append)
                form_insert_at = None
                rate_rule_insert_at = None
                supporting_insert_at = superseded_page if superseded_page is not None else None
                
            else:
                # No attachment folders - nothing to insert
                form_insert_at = None
                rate_rule_insert_at = None
                supporting_insert_at = None
            
            # Build insertion plan (we insert from bottom to top to avoid offset issues)
            # Use actual bookmark titles found in the PDF
            insertion_plan = []  # [(category, pdfs, insert_at, parent_bookmark), ...]
            
            if has_supporting:
                insertion_plan.append(('supporting', supporting_pdfs, supporting_insert_at, supporting_bookmark_title))
            if has_rate_rule:
                insertion_plan.append(('rate_rule', rate_rule_pdfs, rate_rule_insert_at, rate_rule_bookmark_title))
            if has_form:
                insertion_plan.append(('form', form_pdfs, form_insert_at, form_bookmark_title))
            
            # Sort by insertion position (descending) - insert lowest position last
            # None (append) should be processed first
            def sort_key(item):
                pos = item[2]
                if pos is None:
                    return float('inf')  # Append goes last in reverse order
                return -pos  # Higher positions first
            
            insertion_plan.sort(key=sort_key)
            
            # Execute insertions
            pages_inserted_total = 0
            bookmark_updates = []  # [(parent_bookmark_name, sub_bookmarks), ...]
            
            self.root.after(0, lambda: self.current_progress.configure(value=35))
            
            merge_start = time.perf_counter()
            for idx, (category, pdfs, insert_at, parent_bookmark_name) in enumerate(insertion_plan):
                # Check stop request
                if self.stop_requested:
                    raise Exception("Stop requested by user")
                
                if not pdfs:
                    continue
                
                self.log(f"    Processing {parent_bookmark_name}: {len(pdfs)} PDF(s)", "info")
                
                # Calculate adjusted insertion position
                if insert_at is not None:
                    adjusted_insert_at = insert_at + pages_inserted_total
                else:
                    adjusted_insert_at = len(main_pdf.pages)  # Append at end
                
                # Read and insert PDFs
                category_page_offset = adjusted_insert_at
                sub_bookmarks = []  # [(name, relative_page_offset), ...]
                
                for pdf_name, pdf_path in pdfs:
                    # Check stop request during PDF processing
                    if self.stop_requested:
                        raise Exception("Stop requested by user")
                    
                    try:
                        src_pdf = Pdf.open(pdf_path)
                        source_pdfs.append(src_pdf)
                        
                        src_page_count = len(src_pdf.pages)
                        bookmark_name = Path(pdf_name).stem
                        
                        # Calculate page offset for this PDF's bookmark
                        page_offset_for_bookmark = len(main_pdf.pages) if insert_at is None else adjusted_insert_at
                        
                        # Insert pages at position
                        if insert_at is not None:
                            # Insert at specific position
                            for i, page in enumerate(src_pdf.pages):
                                main_pdf.pages.insert(adjusted_insert_at + i, page)
                            adjusted_insert_at += src_page_count
                        else:
                            # Append at end
                            page_offset_for_bookmark = len(main_pdf.pages)
                            main_pdf.pages.extend(src_pdf.pages)
                        
                        # Track sub-bookmark info
                        sub_bookmarks.append({
                            'name': bookmark_name,
                            'page': page_offset_for_bookmark,
                            'has_outline': False,
                            'pdf': src_pdf
                        })
                        
                        # Check if source has bookmarks
                        try:
                            with src_pdf.open_outline() as src_outline:
                                if src_outline.root and len(src_outline.root) > 0:
                                    sub_bookmarks[-1]['has_outline'] = True
                        except Exception:
                            pass
                        
                        total_pages += src_page_count
                        pages_inserted_total += src_page_count
                        
                        if insert_at is not None:
                            self.log(f"      Inserted: {pdf_name} ({src_page_count} pages)", "info")
                        else:
                            self.log(f"      Appended: {pdf_name} ({src_page_count} pages)", "info")
                        
                    except Exception as e:
                        self.log(f"      Error processing {pdf_name}: {simplify_error(e)}", "warning")
                
                bookmark_updates.append((parent_bookmark_name, sub_bookmarks, category_page_offset))
                
                # Progress update
                progress = 35 + (30 * (idx + 1) / len(insertion_plan))
                self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))

            merge_end = time.perf_counter()
            if stage_timing is not None:
                stage_timing['merge_seconds'] = max(0.0, merge_end - merge_start)
            
            # === ATTACHMENTS (65-70%) ===
            self.root.after(0, lambda: self.current_progress.configure(value=65))
            if attachments:
                self.log(f"    Adding {len(attachments)} attachment(s)...", "info")
                for att_idx, (att_name, att_path) in enumerate(attachments):
                    # Check stop request during attachments
                    if self.stop_requested:
                        raise Exception("Stop requested by user")
                    
                    try:
                        att_size = os.path.getsize(att_path)
                        if att_size > MAX_ATTACHMENT_SIZE:
                            self.log(f"      Skipped (too large): {att_name}", "warning")
                            continue
                        if att_size == 0:
                            self.log(f"      Skipped (empty): {att_name}", "warning")
                            continue
                        
                        # Check for dangerous extensions
                        dangerous_extensions = ['.exe', '.dll', '.bat', '.cmd', '.vbs', '.js', '.ps1', '.scr']
                        _, ext = os.path.splitext(att_name.lower())
                        if ext in dangerous_extensions:
                            self.log(f"      Skipped (security): {att_name}", "warning")
                            continue
                        
                        with open(att_path, 'rb') as f:
                            data = f.read()
                        main_pdf.attachments[att_name] = data
                        
                    except Exception as e:
                        self.log(f"      Skipped: {att_name} - {simplify_error(e)}", "warning")
            
            # === BOOKMARKS (70-85%) ===
            self.root.after(0, lambda: self.current_progress.configure(value=70))
            
            # Skip sub-bookmark creation - just keep existing bookmarks from main PDF
            # Pages are already inserted at correct positions
            self.log(f"    Preserving existing bookmarks (no sub-bookmarks added)", "info")
            
            self.root.after(0, lambda: self.current_progress.configure(value=85))
            
            # Close source PDFs
            for src_pdf in source_pdfs:
                try:
                    src_pdf.close()
                except Exception:
                    pass
            
            # === SAVE (85-100%) ===
            estimated_size_mb = (total_pages * 5) / 1024
            skip_linearize_threshold = CONFIG.get('skip_linearize_above_mb', 800)
            
            # Determine linearization: skip for huge files to avoid RAM spike
            if skip_linearize_threshold > 0 and estimated_size_mb >= skip_linearize_threshold:
                use_linearization = False  # Skip for huge files to avoid 5GB+ RAM spike
                self.log(f"    Saving PDF ({total_pages:,} pages) - skipping linearization (>{skip_linearize_threshold} MB)...", "info")
            elif estimated_size_mb >= LINEARIZATION_THRESHOLD_MB:
                use_linearization = True
                self.log(f"    Saving PDF ({total_pages:,} pages) with linearization...", "info")
            else:
                use_linearization = False
                self.log(f"    Saving PDF ({total_pages:,} pages) - fast save...", "info")
            
            self.root.after(0, lambda: self.current_progress.configure(mode='indeterminate'))
            self.root.after(0, lambda: self.current_progress.start(10))
            
            save_start = time.perf_counter()
            main_pdf.save(output_path, linearize=use_linearization)
            save_end = time.perf_counter()
            if stage_timing is not None:
                stage_timing['save_seconds'] = max(0.0, save_end - save_start)
            
            self.root.after(0, lambda: self.current_progress.stop())
            self.root.after(0, lambda: self.current_progress.configure(mode='determinate', value=100))
        
        return total_pages
    
    def concatenate_pdfs_with_bookmarks(self, main_pdf_path, pdfs_to_append, attachments, output_path, worker_status=None, stage_timing=None):
        """Concatenate PDFs with bookmarks and attachments. Returns total page count."""
        total_pages = 0
        
        def update_progress(progress, stage=None):
            """Update progress - supports both sequential and parallel modes"""
            if worker_status:
                worker_status.update(progress, stage or "Processing...")
            else:
                self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))
        
        with Pdf.open(main_pdf_path) as main_pdf:
            # Track source PDFs to keep them open for bookmark copying
            source_pdfs = []
            appended_pdf_info = []  # Info for appended PDFs only (not main)
            
            # Main PDF page count - DO NOT add bookmark for main PDF (it already has its own)
            main_page_count = len(main_pdf.pages)
            total_pages = main_page_count
            current_page = main_page_count
            
            self.log(f"    Main PDF: {main_page_count} pages", "info")
            
            # === PROGRESS WEIGHTS ===
            # Read PDFs: 20-35% (15% weight)
            # Merge pages: 35-70% (35% weight)
            # Attachments: 70-75% (5% weight)
            # Bookmarks: 75-80% (5% weight)
            # Save: 80-100% (20% weight, indeterminate)
            
            # === PARALLEL PDF READING (20-35%) ===
            pdf_results = {}
            cpu_cores = os.cpu_count() or 4
            max_workers = min(cpu_cores * 2, len(pdfs_to_append)) if pdfs_to_append else 1
            
            if pdfs_to_append:
                self.log(f"    Reading {len(pdfs_to_append)} PDFs in parallel...", "info")
                
                with ThreadPoolExecutor(max_workers=max_workers) as executor:
                    future_to_pdf = {
                        executor.submit(self._read_pdf_info, pdf_name, pdf_path): (pdf_name, pdf_path)
                        for pdf_name, pdf_path in pdfs_to_append
                    }
                    
                    completed = 0
                    for future in as_completed(future_to_pdf):
                        # Check stop request during reading
                        if self.stop_requested:
                            executor.shutdown(wait=False, cancel_futures=True)
                            raise Exception("Stop requested by user")
                        
                        pdf_name, pdf_path = future_to_pdf[future]
                        result = future.result()
                        pdf_results[pdf_path] = result
                        completed += 1
                        
                        # Progress: 20-35% (15% for read phase)
                        progress = 20 + (15 * completed / len(pdfs_to_append))
                        self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))
            
            # Calculate total pages to merge (for progress tracking)
            total_pages_to_merge = sum(
                r.get('page_count', 0) for r in pdf_results.values() if r.get('success')
            )
            if total_pages_to_merge > 0:
                self.log(f"    Read complete: {total_pages_to_merge:,} pages from {len([r for r in pdf_results.values() if r.get('success')])} PDFs", "info")
            
            self.root.after(0, lambda: self.current_progress.configure(value=35))
            
            # === MERGE PAGES (35-70%) ===
            merge_start = time.perf_counter()
            if pdfs_to_append:
                self.log(f"    Merging pages...", "info")
            
            pages_merged = 0
            last_logged_percent = 0
            
            for idx, (pdf_name, pdf_path) in enumerate(pdfs_to_append):
                # Check stop request during merging
                if self.stop_requested:
                    raise Exception("Stop requested by user")
                
                result = pdf_results.get(pdf_path)
                
                if not result or not result.get('success'):
                    error_msg = result.get('error', 'Unknown error') if result else 'Not read'
                    self.log(f"    Warning: Could not append {pdf_name}: {error_msg}", "warning")
                    continue
                
                src_pdf = result['pdf']
                source_pdfs.append(src_pdf)
                
                appended_pdf_info.append({
                    'name': result['name'],
                    'page_offset': current_page,
                    'has_outline': result['has_outline'],
                    'pdf': src_pdf
                })
                
                # Append pages
                src_page_count = result['page_count']
                main_pdf.pages.extend(src_pdf.pages)
                current_page += src_page_count
                total_pages += src_page_count
                pages_merged += src_page_count
                
                # Log every 10% of pages merged
                if total_pages_to_merge > 0:
                    current_percent = int((pages_merged / total_pages_to_merge) * 100)
                    if current_percent >= last_logged_percent + 10:
                        last_logged_percent = (current_percent // 10) * 10
                        self.log(f"    Merged: {pages_merged:,} / {total_pages_to_merge:,} pages ({last_logged_percent}%)", "info")
                
                # Progress: 35-70% (35% for merge phase)
                if total_pages_to_merge > 0:
                    progress = 35 + (35 * pages_merged / total_pages_to_merge)
                else:
                    progress = 35 + (35 * (idx + 1) / max(len(pdfs_to_append), 1))
                self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))
            
            # Final merge log
            if pages_merged > 0 and last_logged_percent < 100:
                self.log(f"    Merged: {pages_merged:,} pages complete", "info")

            merge_end = time.perf_counter()
            if stage_timing is not None:
                stage_timing['merge_seconds'] = max(0.0, merge_end - merge_start)
            
            # === ATTACHMENTS (70-75%) ===
            self.root.after(0, lambda: self.current_progress.configure(value=70))
            skipped_attachments = []
            added_attachments = []
            if attachments:
                self.log(f"  Adding {len(attachments)} attachment(s)...", "info")
                for att_idx, (att_name, att_path) in enumerate(attachments):
                    # Check stop request during attachments
                    if self.stop_requested:
                        raise Exception("Stop requested by user")
                    
                    try:
                        att_size = os.path.getsize(att_path)
                        if att_size > MAX_ATTACHMENT_SIZE:
                            self.log(f"    Skipped (too large): {att_name} ({self.format_size(att_size)})", "warning")
                            skipped_attachments.append((att_name, "too large"))
                            continue
                        if att_size == 0:
                            self.log(f"    Skipped (empty): {att_name}", "warning")
                            skipped_attachments.append((att_name, "empty"))
                            continue
                    except OSError:
                        self.log(f"    Skipped (cannot read): {att_name}", "warning")
                        skipped_attachments.append((att_name, "cannot read"))
                        continue
                    
                    # Check for dangerous extensions
                    dangerous_extensions = ['.exe', '.dll', '.bat', '.cmd', '.vbs', '.js', '.ps1', '.scr']
                    _, ext = os.path.splitext(att_name.lower())
                    if ext in dangerous_extensions:
                        self.log(f"    Skipped (security): {att_name}", "warning")
                        skipped_attachments.append((att_name, "security"))
                        continue
                    
                    try:
                        self.log(f"    Attaching: {att_name}", "info")
                        with open(att_path, 'rb') as f:
                            data = f.read()
                        main_pdf.attachments[att_name] = data
                        added_attachments.append(att_name)
                    except Exception as e:
                        self.log(f"    Skipped (error): {att_name}", "warning")
                        skipped_attachments.append((att_name, str(e)))
                        continue
                    
                    # Progress: 70-75% (5% for attachments)
                    progress = 70 + (5 * (att_idx + 1) / len(attachments))
                    self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))
            
            # === BOOKMARKS (75-80%) ===
            self.root.after(0, lambda: self.current_progress.configure(value=75))
            total_bookmarks = 0
            if appended_pdf_info:
                with main_pdf.open_outline() as outline:
                    # Count existing bookmarks from main PDF
                    existing_count = len(list(outline.root)) if outline.root else 0
                    
                    for bm_idx, bm_info in enumerate(appended_pdf_info):
                        # Create top-level bookmark for appended PDF
                        top_bookmark = OutlineItem(bm_info['name'], bm_info['page_offset'])
                        outline.root.append(top_bookmark)
                        total_bookmarks += 1
                        
                        # Copy sub-bookmarks if source PDF has them
                        if bm_info.get('has_outline') and 'pdf' in bm_info:
                            try:
                                src_pdf = bm_info['pdf']
                                with src_pdf.open_outline() as src_outline:
                                    if src_outline.root:
                                        self._copy_outline_items(
                                            src_outline.root,
                                            top_bookmark.children,
                                            bm_info['page_offset'],
                                            main_pdf,
                                            src_pdf
                                        )
                                        total_bookmarks += len(list(src_outline.root))
                            except Exception:
                                pass
                        
                        # Progress: 75-80% (5% for bookmarks)
                        progress = 75 + (5 * (bm_idx + 1) / len(appended_pdf_info))
                        self.root.after(0, lambda p=progress: self.current_progress.configure(value=p))
                    
                    self.log(f"  Bookmarks: {existing_count} original + {total_bookmarks} added", "info")
            
            self.root.after(0, lambda: self.current_progress.configure(value=80))
            
            # Close source PDFs before saving
            for src_pdf in source_pdfs:
                try:
                    src_pdf.close()
                except Exception:
                    pass
            
            # === ADAPTIVE LINEARIZATION ===
            # Estimate output size: ~5KB per page is a rough estimate
            estimated_size_mb = (total_pages * 5) / 1024  # Convert KB to MB
            skip_linearize_threshold = CONFIG.get('skip_linearize_above_mb', 800)
            
            # Determine linearization: skip for huge files to avoid RAM spike
            if skip_linearize_threshold > 0 and estimated_size_mb >= skip_linearize_threshold:
                use_linearization = False  # Skip for huge files to avoid 5GB+ RAM spike
                self.log(f"  Saving PDF ({total_pages:,} pages) - skipping linearization (>{skip_linearize_threshold} MB)...", "info")
            elif estimated_size_mb >= LINEARIZATION_THRESHOLD_MB:
                use_linearization = True
                self.log(f"  Saving PDF ({total_pages:,} pages) with linearization...", "info")
            else:
                use_linearization = False
                self.log(f"  Saving PDF ({total_pages:,} pages) - fast save...", "info")
            
            # Switch to indeterminate mode for saving (since it can't report progress)
            self.root.after(0, lambda: self.current_progress.configure(mode='indeterminate'))
            self.root.after(0, lambda: self.current_progress.start(10))  # Start animation
            
            save_start = time.perf_counter()
            main_pdf.save(output_path, linearize=use_linearization)
            save_end = time.perf_counter()
            if stage_timing is not None:
                stage_timing['save_seconds'] = max(0.0, save_end - save_start)
            
            # Stop animation and switch back to determinate mode
            self.root.after(0, lambda: self.current_progress.stop())
            self.root.after(0, lambda: self.current_progress.configure(mode='determinate', value=100))
            
            if skipped_attachments:
                self.log(f"  Note: {len(skipped_attachments)} attachment(s) skipped", "warning")
        
        return total_pages
    
    def generate_excel_report(self):
        """Generate Excel report with multiple sheets"""
        if not self.all_stats:
            return
        
        if not CONFIG.get('generate_report', True):
            return
        
        # Get report pattern from config
        report_pattern = CONFIG.get('report_filename_pattern', 'Report_{date}.xlsx')
        from datetime import datetime
        now = datetime.now()
        # Keep report date consistent with output folder naming shown to users
        # Format: MM-DD-YYYY (e.g., 03-23-2026)
        date_str = now.strftime("%m-%d-%Y")
        report_name = report_pattern.replace('{date}', date_str)
        report_name = report_name.replace('{year}', now.strftime('%Y'))
        report_name = report_name.replace('{month}', now.strftime('%m'))
        report_name = report_name.replace('{day}', now.strftime('%d'))

        # Add folder name to report if processing a folder
        if self.selected_folder_name:
            name_part = Path(report_name).stem
            ext_part = Path(report_name).suffix
            report_name = f"{name_part}_{self.selected_folder_name}{ext_part}"

        # Prefix with 00_ to ensure it sorts at top of folder
        report_name = f"00_{report_name}"

        report_path = self.output_folder / report_name

        self.log(f"Generating report: {report_path}", "info")

        wb = Workbook()

        # === Sheet 1: Report ===
        ws1 = wb.active
        ws1.title = "Report"

        # Header style
        header_fill = PatternFill(start_color="0078D4", end_color="0078D4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        title_font = Font(bold=True, size=14)
        label_font = Font(bold=True)

        # === SUMMARY SECTION (Rows 1-6) ===
        # Row 1: Report Title
        ws1['A1'] = "PDF Concatenation Report"
        ws1['A1'].font = title_font
        
        # Row 2: Date/Time
        ws1['A2'] = "Generated:"
        ws1['A2'].font = label_font
        ws1['B2'] = now.strftime("%Y-%m-%d %H:%M:%S")
        
        # Row 3: Files Processed
        ws1['A3'] = "Files Processed:"
        ws1['A3'].font = label_font
        success_count = sum(1 for s in self.all_stats if "Success" in s.status)
        ws1['B3'] = f"{success_count} of {len(self.all_stats)}"
        
        # Row 4: Total Pages
        ws1['A4'] = "Total Pages:"
        ws1['A4'].font = label_font
        total_pages = sum(s.pages_count for s in self.all_stats)
        ws1['B4'] = f"{total_pages:,}"
        
        # Row 5: Output Folder
        ws1['A5'] = "Output Folder:"
        ws1['A5'].font = label_font
        ws1['B5'] = str(self.output_folder) if self.output_folder else ""
        
        # Row 6: Total Processing Time
        ws1['A6'] = "Total Time:"
        ws1['A6'].font = label_font
        hours = int(self.total_processing_time // 3600)
        mins = int((self.total_processing_time % 3600) // 60)
        secs = int(self.total_processing_time % 60)
        if hours > 0:
            time_str = f"{hours} hr {mins} min {secs} sec"
        elif mins > 0:
            time_str = f"{mins} min {secs} sec"
        else:
            time_str = f"{secs} sec"
        ws1['B6'] = time_str
        
        # Data table (start from row 8 to account for summary rows)
        headers = [
            "Source File", "Output File", "Output Size", "Pages", "Time (sec)",
            "Unzip (sec)", "Scan (sec)", "Merge (sec)", "Save (sec)",
            "PDFs Appended", "Attachments", "Status"
        ]
        for col, header in enumerate(headers, 1):
            cell = ws1.cell(row=8, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
        
        for row, stats in enumerate(self.all_stats, 9):
            ws1.cell(row=row, column=1, value=stats.source_file)
            ws1.cell(row=row, column=2, value=stats.output_file)
            ws1.cell(row=row, column=3, value=self.format_size(stats.output_size) if stats.output_size else "")
            ws1.cell(row=row, column=4, value=stats.pages_count)
            ws1.cell(row=row, column=5, value=round(stats.time_seconds, 2))
            ws1.cell(row=row, column=6, value=round(getattr(stats, 'unzip_seconds', 0.0), 2))
            ws1.cell(row=row, column=7, value=round(getattr(stats, 'scan_seconds', 0.0), 2))
            ws1.cell(row=row, column=8, value=round(getattr(stats, 'merge_seconds', 0.0), 2))
            ws1.cell(row=row, column=9, value=round(getattr(stats, 'save_seconds', 0.0), 2))
            ws1.cell(row=row, column=10, value=stats.pdfs_appended)
            ws1.cell(row=row, column=11, value=stats.attachments_count)
            ws1.cell(row=row, column=12, value=stats.status)
        
        # Adjust column widths
        ws1.column_dimensions['A'].width = 25
        ws1.column_dimensions['B'].width = 25
        ws1.column_dimensions['C'].width = 12
        ws1.column_dimensions['D'].width = 10
        ws1.column_dimensions['E'].width = 12
        ws1.column_dimensions['F'].width = 12
        ws1.column_dimensions['G'].width = 12
        ws1.column_dimensions['H'].width = 12
        ws1.column_dimensions['I'].width = 12
        ws1.column_dimensions['L'].width = 40
        
        # === Sheet 2: PDFs List ===
        ws2 = wb.create_sheet("PDFs List")
        ws2.cell(row=1, column=1, value="Source File").fill = header_fill
        ws2.cell(row=1, column=1).font = header_font
        ws2.cell(row=1, column=2, value="PDF Files Appended").fill = header_fill
        ws2.cell(row=1, column=2).font = header_font
        
        row = 2
        for stats in self.all_stats:
            if stats.pdfs_list:
                for pdf in stats.pdfs_list:
                    ws2.cell(row=row, column=1, value=stats.source_file)
                    ws2.cell(row=row, column=2, value=pdf)
                    row += 1
            else:
                ws2.cell(row=row, column=1, value=stats.source_file)
                ws2.cell(row=row, column=2, value="(None)")
                row += 1
        
        ws2.column_dimensions['A'].width = 25
        ws2.column_dimensions['B'].width = 50
        
        # === Sheet 3: Attachments List ===
        ws3 = wb.create_sheet("Attachments List")
        ws3.cell(row=1, column=1, value="Source File").fill = header_fill
        ws3.cell(row=1, column=1).font = header_font
        ws3.cell(row=1, column=2, value="Attachment").fill = header_fill
        ws3.cell(row=1, column=2).font = header_font
        
        row = 2
        for stats in self.all_stats:
            if stats.attachments_list:
                for att in stats.attachments_list:
                    ws3.cell(row=row, column=1, value=stats.source_file)
                    ws3.cell(row=row, column=2, value=att)
                    row += 1
            else:
                ws3.cell(row=row, column=1, value=stats.source_file)
                ws3.cell(row=row, column=2, value="(None)")
                row += 1
        
        ws3.column_dimensions['A'].width = 25
        ws3.column_dimensions['B'].width = 50
        
        # === Sheet 4: Processing Logs ===
        ws4 = wb.create_sheet("Processing Logs")
        ws4.cell(row=1, column=1, value="Time").fill = header_fill
        ws4.cell(row=1, column=1).font = header_font
        ws4.cell(row=1, column=2, value="Level").fill = header_fill
        ws4.cell(row=1, column=2).font = header_font
        ws4.cell(row=1, column=3, value="Message").fill = header_fill
        ws4.cell(row=1, column=3).font = header_font
        
        # Color fills for different log levels
        error_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        warning_fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
        success_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        
        row = 2
        for timestamp, level, message in self.log_entries:
            ws4.cell(row=row, column=1, value=timestamp)
            level_cell = ws4.cell(row=row, column=2, value=level)
            msg_cell = ws4.cell(row=row, column=3, value=message)
            
            # Apply color based on level
            if level == "ERROR":
                level_cell.fill = error_fill
                msg_cell.fill = error_fill
            elif level == "WARNING":
                level_cell.fill = warning_fill
                msg_cell.fill = warning_fill
            elif level == "SUCCESS":
                level_cell.fill = success_fill
                msg_cell.fill = success_fill
            
            row += 1
        
        ws4.column_dimensions['A'].width = 12
        ws4.column_dimensions['B'].width = 10
        ws4.column_dimensions['C'].width = 80
        
        # === Sheet 5: RAM Monitoring ===
        ws5 = wb.create_sheet("RAM Monitoring")
        
        # Headers (removed deprecated "Primary Budget %" column)
        ram_headers = [
            "Timestamp", "Elapsed (s)", "System RAM %", "App RAM (MB)",
            "Budget Used %", "Heavy Queue", "Light Queue", "Processed", "Active Workers"
        ]
        for col, header in enumerate(ram_headers, 1):
            cell = ws5.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
        
        # Color fills for RAM levels
        low_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")  # Green
        medium_fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")  # Yellow
        high_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")  # Red
        
        row = 2
        for snapshot in self.ram_monitoring_logs:
            ws5.cell(row=row, column=1, value=snapshot.get('timestamp', ''))
            ws5.cell(row=row, column=2, value=snapshot.get('elapsed_sec', 0))
            
            # System RAM with color coding
            sys_percent = snapshot.get('system_ram_percent', 0)
            sys_cell = ws5.cell(row=row, column=3, value=sys_percent)
            if sys_percent < 60:
                sys_cell.fill = low_fill
            elif sys_percent < 80:
                sys_cell.fill = medium_fill
            else:
                sys_cell.fill = high_fill
            
            # App RAM
            app_ram_mb = snapshot.get('app_ram_mb', 0)
            app_cell = ws5.cell(row=row, column=4, value=app_ram_mb)
            app_percent = (app_ram_mb * 1024 * 1024 / self.memory_monitor.total_ram * 100) if getattr(self.memory_monitor, 'total_ram', 0) > 0 else 0
            if app_percent < 30:
                app_cell.fill = low_fill
            elif app_percent < 45:
                app_cell.fill = medium_fill
            else:
                app_cell.fill = high_fill
            
            # Budget Used % with color coding (column 5)
            total_budget = snapshot.get('total_budget_percent', 0)
            total_cell = ws5.cell(row=row, column=5, value=total_budget)
            if total_budget < 50:
                total_cell.fill = low_fill
            elif total_budget < 80:
                total_cell.fill = medium_fill
            else:
                total_cell.fill = high_fill
            
            # Queue and worker info (shifted columns)
            ws5.cell(row=row, column=6, value=snapshot.get('heavy_queue', 0))
            ws5.cell(row=row, column=7, value=snapshot.get('light_queue', 0))
            ws5.cell(row=row, column=8, value=snapshot.get('processed', 0))
            ws5.cell(row=row, column=9, value=snapshot.get('active_workers', ''))
            
            row += 1
        
        # Adjust column widths
        ws5.column_dimensions['A'].width = 12
        ws5.column_dimensions['B'].width = 12
        ws5.column_dimensions['C'].width = 14
        ws5.column_dimensions['D'].width = 14
        ws5.column_dimensions['E'].width = 14
        ws5.column_dimensions['F'].width = 12
        ws5.column_dimensions['G'].width = 12
        ws5.column_dimensions['H'].width = 12
        ws5.column_dimensions['I'].width = 50

        try:
            report_path.parent.mkdir(parents=True, exist_ok=True)
            wb.save(str(report_path))
            self.log(f"Report saved: {report_path.name}", "success")
        except Exception as e:
            self.log(f"Could not save report: {simplify_error(e)}", "error")
    
    def processing_complete(self):
        """Called when processing is complete"""
        self.is_processing = False
        
        # Stop elapsed timer
        if self.elapsed_timer_id:
            self.root.after_cancel(self.elapsed_timer_id)
            self.elapsed_timer_id = None
        
        # Stop worker display timer
        if self.worker_update_timer_id:
            try:
                self.root.after_cancel(self.worker_update_timer_id)
            except:
                pass
            self.worker_update_timer_id = None
        
        # Restart live memory monitoring (slower refresh for idle state)
        self.start_live_memory_refresh()
        
        # Format final time
        if self.total_processing_time < 60:
            time_str = f"{self.total_processing_time:.1f}s"
        elif self.total_processing_time < 3600:
            mins = int(self.total_processing_time // 60)
            secs = int(self.total_processing_time % 60)
            time_str = f"{mins}m {secs}s"
        else:
            hours = int(self.total_processing_time // 3600)
            mins = int((self.total_processing_time % 3600) // 60)
            time_str = f"{hours}h {mins}m"
        
        self.elapsed_label.configure(text=f"Total: {time_str}")
        
        # Re-enable buttons
        self.start_btn.configure(state=tk.NORMAL)
        self.stop_btn.configure(state=tk.DISABLED)
        self.add_files_btn.configure(state=tk.NORMAL)
        self.add_folder_btn.configure(state=tk.NORMAL)
        self.clear_btn.configure(state=tk.NORMAL)
        
        # Enable open folder button
        self.open_folder_btn.configure(state=tk.NORMAL)
        
        # Update current file label
        success_count = sum(1 for s in self.all_stats if "Success" in s.status)
        total_count = len(self.all_stats)
        self.current_file_label.configure(text=f"Done: {success_count}/{total_count} successful")
        
        # Update files status
        self.files_status_label.configure(
            text=f"Complete: {success_count}/{total_count} files processed in {time_str}",
            foreground=self.SUCCESS_COLOR if success_count == total_count else self.WARNING_COLOR
        )
        
        # Update Summary tab and switch to it
        self.update_summary_tab()
    
    def ask_extend_time(self):
        """Ask user if they want to extend processing time"""
        result = messagebox.askyesno(
            "Processing Taking Long",
            "Processing is taking longer than expected.\nDo you want to continue?"
        )
        if not result:
            self.stop_requested = True
    
    def on_closing(self):
        """Handle window close"""
        self.closing = True  # Stop all scheduled tasks
        
        # Cancel elapsed timer if running
        if self.elapsed_timer_id:
            try:
                self.root.after_cancel(self.elapsed_timer_id)
            except:
                pass
            self.elapsed_timer_id = None
        
        # Cancel live memory timer if running
        if self.live_memory_timer_id:
            try:
                self.root.after_cancel(self.live_memory_timer_id)
            except:
                pass
            self.live_memory_timer_id = None
        
        # Cancel worker display timer if running
        if self.worker_update_timer_id:
            try:
                self.root.after_cancel(self.worker_update_timer_id)
            except:
                pass
            self.worker_update_timer_id = None
        
        # Stop tray icon if exists
        if self.tray_icon:
            try:
                self.tray_icon.stop()
            except:
                pass
            self.tray_icon = None
        
        if self.is_processing:
            if messagebox.askyesno("Processing", "Processing is in progress. Are you sure you want to exit?"):
                self.stop_requested = True
                self.is_processing = False  # Force stop
                self.root.after(300, self._force_destroy)
            else:
                self.closing = False  # Resume if user cancels
        else:
            self._force_destroy()
    
    def _force_destroy(self):
        """Force destroy the window"""
        try:
            self.root.quit()
            self.root.destroy()
        except:
            pass
    
    def minimize_to_tray(self):
        """Minimize to system tray"""
        if not HAS_SYSTRAY:
            return
        
        self.root.withdraw()
        self.minimized_to_tray = True
        
        # Create tray icon if not exists
        if not self.tray_icon:
            # Create a simple icon
            icon_image = Image.new('RGB', (64, 64), self.PRIMARY_COLOR)
            draw = ImageDraw.Draw(icon_image)
            draw.rectangle([16, 16, 48, 48], fill='white')
            draw.text((22, 20), "PDF", fill=self.PRIMARY_COLOR)
            
            menu = pystray.Menu(
                pystray.MenuItem("Show", self.restore_from_tray),
                pystray.MenuItem("Exit", self.exit_app)
            )
            
            self.tray_icon = pystray.Icon("PDFConcatenator", icon_image, "PDF Concatenator", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()
    
    def restore_from_tray(self):
        """Restore window from system tray"""
        self.root.deiconify()
        self.minimized_to_tray = False
        if self.tray_icon:
            self.tray_icon.stop()
            self.tray_icon = None
    
    def exit_app(self):
        """Exit application from tray"""
        self.closing = True
        if self.tray_icon:
            try:
                self.tray_icon.stop()
            except:
                pass
            self.tray_icon = None
        self._force_destroy()
    
    def show_features(self):
        """Show features in an in-app popup window"""
        # Use HTML content if available, parse it for display
        html_path = self.app_dir / "Features.html"
        txt_path = self.app_dir / "FEATURES.txt"
        
        if html_path.exists():
            html_content = html_path.read_text(encoding='utf-8', errors='ignore')
            content = self._html_to_text(html_content)
        elif txt_path.exists():
            content = txt_path.read_text(encoding='utf-8', errors='ignore')
        else:
            content = self._get_default_features()
        
        self._show_document_popup("Features", content)
    
    def show_user_guide(self):
        """Show user guide in an in-app popup window"""
        # Use HTML content if available, parse it for display
        html_path = self.app_dir / "UserGuide.html"
        txt_path = self.app_dir / "USER_GUIDE.txt"
        
        if html_path.exists():
            html_content = html_path.read_text(encoding='utf-8', errors='ignore')
            content = self._html_to_text(html_content)
        elif txt_path.exists():
            content = txt_path.read_text(encoding='utf-8', errors='ignore')
        else:
            content = self._get_default_guide()
        
        self._show_document_popup("User Guide", content)
    
    def _html_to_text(self, html_content):
        """Convert HTML to readable plain text"""
        import re
        # Remove style and script blocks
        text = re.sub(r'<style[^>]*>.*?</style>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        text = re.sub(r'<script[^>]*>.*?</script>', '', text, flags=re.DOTALL | re.IGNORECASE)
        
        # Replace common HTML entities
        text = text.replace('&nbsp;', ' ')
        text = text.replace('&amp;', '&')
        text = text.replace('&lt;', '<')
        text = text.replace('&gt;', '>')
        text = text.replace('&mdash;', '—')
        text = text.replace('&ndash;', '–')
        text = text.replace('&times;', '×')
        
        # Convert headers to formatted text
        text = re.sub(r'<h1[^>]*>(.*?)</h1>', r'\n══════════════════════════════════════════════════════════════\n\1\n══════════════════════════════════════════════════════════════\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<h2[^>]*>(.*?)</h2>', r'\n────────────────────────────────────────\n\1\n────────────────────────────────────────\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<h3[^>]*>(.*?)</h3>', r'\n▸ \1\n', text, flags=re.IGNORECASE)
        
        # Convert list items
        text = re.sub(r'<li[^>]*>', '\n  • ', text, flags=re.IGNORECASE)
        text = re.sub(r'</li>', '', text, flags=re.IGNORECASE)
        
        # Convert table rows
        text = re.sub(r'<tr[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<th[^>]*>(.*?)</th>', r'  \1\t', text, flags=re.IGNORECASE)
        text = re.sub(r'<td[^>]*>(.*?)</td>', r'  \1\t', text, flags=re.IGNORECASE)
        
        # Convert paragraphs and divs to newlines
        text = re.sub(r'<p[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</p>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<div[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</div>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'<br\s*/?>', '\n', text, flags=re.IGNORECASE)
        
        # Keep strong/bold text markers
        text = re.sub(r'<strong[^>]*>(.*?)</strong>', r'**\1**', text, flags=re.IGNORECASE)
        text = re.sub(r'<b[^>]*>(.*?)</b>', r'**\1**', text, flags=re.IGNORECASE)
        
        # Remove all remaining HTML tags
        text = re.sub(r'<[^>]+>', '', text)
        
        # Clean up whitespace
        text = re.sub(r'\n\s*\n\s*\n+', '\n\n', text)
        text = re.sub(r'[ \t]+', ' ', text)
        text = text.strip()
        
        return text
    
    def _show_document_popup(self, title, content, source_path=None):
        """Show document in a visually styled popup with download option"""
        popup = tk.Toplevel(self.root)
        popup.title(f"PDF Concatenator - {title}")
        popup.geometry("700x600")
        popup.transient(self.root)
        popup.configure(bg=self.BG_COLOR)
        
        # Header frame with title and version
        header_frame = tk.Frame(popup, bg=self.PRIMARY_COLOR, height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)
        
        header_label = tk.Label(
            header_frame, 
            text=f"  {title}", 
            font=('Segoe UI', 16, 'bold'),
            fg='white',
            bg=self.PRIMARY_COLOR,
            anchor='w'
        )
        header_label.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        version_label = tk.Label(
            header_frame,
            text="Version 2.0  ",
            font=('Segoe UI', 10),
            fg='#CCCCCC',
            bg=self.PRIMARY_COLOR,
            anchor='e'
        )
        version_label.place(relx=1.0, rely=0.5, anchor='e', x=-10)
        
        # Content frame with scrollable text
        content_frame = ttk.Frame(popup)
        content_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        
        # Text widget with scrollbar
        text_scroll = ttk.Scrollbar(content_frame)
        text_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        text_widget = tk.Text(
            content_frame,
            wrap=tk.WORD,
            font=('Consolas', 10),
            bg='white',
            fg='#333333',
            padx=15,
            pady=15,
            relief=tk.FLAT,
            borderwidth=1,
            yscrollcommand=text_scroll.set
        )
        text_widget.pack(fill=tk.BOTH, expand=True)
        text_scroll.config(command=text_widget.yview)
        
        # Insert content with styling
        text_widget.insert(tk.END, content)
        text_widget.configure(state=tk.DISABLED)
        
        # Configure tags for visual styling
        text_widget.tag_configure("header", font=('Consolas', 10, 'bold'), foreground=self.PRIMARY_COLOR)
        
        # Button frame
        btn_frame = tk.Frame(popup, bg=self.BG_COLOR)
        btn_frame.pack(fill=tk.X, padx=15, pady=(0, 15))
        
        # Download button (save to user's choice)
        def save_document():
            save_path = filedialog.asksaveasfilename(
                title=f"Save {title}",
                defaultextension=".txt",
                filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
                initialfile=f"{title.replace(' ', '_')}.txt"
            )
            if save_path:
                try:
                    with open(save_path, 'w', encoding='utf-8') as f:
                        f.write(content)
                    messagebox.showinfo("Saved", f"Document saved to:\n{save_path}")
                except Exception as e:
                    messagebox.showerror("Error", f"Could not save file:\n{e}")
        
        download_btn = ttk.Button(
            btn_frame,
            text="💾 Download",
            command=save_document,
            width=15
        )
        download_btn.pack(side=tk.LEFT)
        
        close_btn = ttk.Button(
            btn_frame,
            text="Close",
            command=popup.destroy,
            width=12
        )
        close_btn.pack(side=tk.RIGHT)
    
    def _show_text_popup(self, title, text):
        """Show text in a popup window (fallback)"""
        self._show_document_popup(title, text)
    
    def _get_default_features(self):
        """Return built-in features list"""
        return """================================================================================
                    PDF CONCATENATOR - FEATURES LIST
================================================================================
Version 1.0
================================================================================

CORE FEATURES:
• Batch processing of multiple ZIP files
• PDF concatenation with automatic bookmarks
• Non-PDF files attached as embeddings
• Password-protected PDFs automatically skipped
• Excel report generation with statistics

FILE HANDLING:
• Add Files button for individual selection
• Add Folder to select all ZIPs from a folder
• Works on local and remote/network drives

PROCESSING:
• Real-time progress tracking
• Elapsed time display
• Smart timeout based on file size
• Stop/cancel processing anytime

OUTPUT:
• Merged PDF with bookmarks for each section
• PDF attachments embedded in final file
• Detailed Excel report

FOLDERS SKIPPED:
• User Usage Agreement Attachments
• UsageAgreement.pdf files

================================================================================
"""
    
    def _get_default_guide(self):
        """Return built-in user guide"""
        return """================================================================================
                    PDF CONCATENATOR - USER GUIDE
================================================================================
Version 1.0
================================================================================

QUICK START:
1. Click "Add Folder" to select folder with ZIP files
2. Click "Start" to process all files
3. Find output in the same folder as input files

ADDING FILES:
• Add Files: Click to select individual ZIP files  
• Add Folder: Select a folder containing ZIPs

PROCESSING:
• Click Start to begin processing
• Watch progress bar and elapsed time
• Click Stop to cancel anytime
• Check Status column for results

OUTPUT FILES:
• Each ZIP creates one merged PDF
• Output folder: Concatenate_files_YYYYMMDD_FolderName_1
• Excel report summarizes all processing

TROUBLESHOOTING:

"File not found" error:
  - Check if file path is too long
  - Ensure network connection is stable

"Permission denied" error:
  - Close the file if open elsewhere
  - Check write access to output folder

"Password protected" warning:
  - These PDFs are skipped automatically

================================================================================
"""


def main():
    # Use TkinterDnD if available for drag & drop support
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    
    app = PDFConcatenatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
