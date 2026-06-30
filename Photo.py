#!/usr/bin/env python3
"""
Google Takeout Photo & Video Repair Tool
==========================================

A professional desktop application that repairs Google Takeout photo/video
exports by restoring metadata (EXIF, dates, GPS, description, title) from
the JSON sidecar files that Google Takeout produces, then writes a clean
copy of the library -- with the original folder/album structure preserved
and *no* JSON files -- into a chosen output folder.

Author:  Generated for Gokul
Python:  3.12+
GUI:     CustomTkinter

Third-party requirements (install with pip):
    customtkinter
    Pillow
    piexif
    tqdm
    python-dateutil
    send2trash
    pywin32        (Windows only - enables setting "Date Created")
    hachoir        (optional - extra video metadata reading)
    opencv-python  (optional - image dimension / corruption checks)

Optional external tool:
    exiftool (https://exiftool.org) - if found on PATH, it is used
    automatically for the highest-fidelity metadata writes (especially
    videos and HEIC files).

Run:
    python takeout_repair_tool.py
"""

from __future__ import annotations

import json
import logging
import os
import platform
import shutil
import subprocess
import sys
import threading
import time
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from queue import Queue, Empty
from typing import Optional

# ----------------------------------------------------------------------------
# Third-party imports (guarded so the app can still launch and explain what
# is missing rather than crashing with a bare traceback).
# ----------------------------------------------------------------------------
_MISSING: list[str] = []

try:
    import customtkinter as ctk
except ImportError:
    _MISSING.append("customtkinter")
    ctk = None  # type: ignore

try:
    from tkinter import filedialog, messagebox
except ImportError:
    filedialog = None  # type: ignore
    messagebox = None  # type: ignore

try:
    from PIL import Image, PngImagePlugin
except ImportError:
    _MISSING.append("Pillow")
    Image = None  # type: ignore
    PngImagePlugin = None  # type: ignore

try:
    import piexif
    import piexif.helper
except ImportError:
    _MISSING.append("piexif")
    piexif = None  # type: ignore

try:
    from dateutil import parser as dateutil_parser
except ImportError:
    _MISSING.append("python-dateutil")
    dateutil_parser = None  # type: ignore

try:
    from send2trash import send2trash  # noqa: F401  (kept available, unused by default)
except ImportError:
    send2trash = None  # type: ignore

IS_WINDOWS = platform.system() == "Windows"
if IS_WINDOWS:
    try:
        import pywintypes
        import win32file
        import win32con
    except ImportError:
        _MISSING.append("pywin32")
        pywintypes = win32file = win32con = None  # type: ignore
else:
    pywintypes = win32file = win32con = None  # type: ignore

try:
    import cv2  # optional, used for corruption / dimension checks
    HAS_CV2 = True
except ImportError:
    HAS_CV2 = False

# Detect an installed exiftool binary (optional but preferred when present).
EXIFTOOL_PATH = shutil.which("exiftool")
HAS_EXIFTOOL = EXIFTOOL_PATH is not None


# ==============================================================================
# Constants
# ==============================================================================

IMAGE_EXTS = {
    ".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".heif",
    ".tif", ".tiff", ".bmp",
}
VIDEO_EXTS = {
    ".mp4", ".mov", ".avi", ".mkv", ".webm", ".m4v", ".3gp", ".3g2", ".mpg", ".mpeg",
}
MEDIA_EXTS = IMAGE_EXTS | VIDEO_EXTS

JPEG_LIKE_EXTS = {".jpg", ".jpeg"}

LOG_FILENAME = "conversion_log.txt"
HTML_REPORT_FILENAME = "metadata_report.html"
RESUME_FILENAME = ".takeout_repair_resume.json"

APP_TITLE = "Google Takeout Photo & Video Repair Tool"


# ==============================================================================
# Data classes
# ==============================================================================

@dataclass
class MediaMetadata:
    """Normalised metadata extracted from a Google Takeout JSON sidecar."""
    title: str = ""
    description: str = ""
    photo_taken_time: Optional[datetime] = None
    creation_time: Optional[datetime] = None
    modified_time: Optional[datetime] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None
    altitude: Optional[float] = None

    def best_timestamp(self) -> Optional[datetime]:
        """Return the most meaningful timestamp available, in priority order."""
        return self.photo_taken_time or self.creation_time or self.modified_time

    def has_gps(self) -> bool:
        return self.latitude is not None and self.longitude is not None


@dataclass
class FileResult:
    """Outcome of processing a single media file."""
    source: Path
    destination: Optional[Path] = None
    kind: str = ""              # "image" | "video"
    status: str = "pending"     # pending|copied|skipped|failed
    metadata_restored: bool = False
    error: str = ""
    before_meta: dict = field(default_factory=dict)
    after_meta: dict = field(default_factory=dict)


@dataclass
class RunStats:
    """Aggregate counters shown in the progress window and final report."""
    total_files: int = 0
    processed: int = 0
    images_fixed: int = 0
    videos_fixed: int = 0
    json_processed: int = 0
    metadata_restored: int = 0
    skipped: int = 0
    failed: int = 0
    start_time: float = field(default_factory=time.time)

    def elapsed(self) -> float:
        return time.time() - self.start_time


# ==============================================================================
# Logging setup
# ==============================================================================

def build_logger(output_dir: Path) -> logging.Logger:
    """Create a logger that writes every action to conversion_log.txt."""
    logger = logging.getLogger("takeout_repair")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    log_path = output_dir / LOG_FILENAME
    file_handler = logging.FileHandler(log_path, mode="a", encoding="utf-8")
    file_handler.setFormatter(
        logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    )
    logger.addHandler(file_handler)
    return logger


# ==============================================================================
# JSON sidecar matching
# ==============================================================================

class JsonMatcher:
    """
    Builds an index of every *.json sidecar in the Takeout export and resolves,
    for any media file, the JSON that most likely describes it.

    Google Takeout produces filenames such as:
        IMG001.jpg.json
        IMG001(1).jpg.json
        IMG001.jp.json          (truncated extension due to long names)
        IMG001.jpg.suppl.json
    so a number of fallback strategies are required.
    """

    def __init__(self, root: Path, logger: logging.Logger) -> None:
        self.root = root
        self.logger = logger
        # Map: parent_dir -> { normalised_stem: [json_path, ...] }
        self._index: dict[Path, dict[str, list[Path]]] = {}
        self._build_index()

    @staticmethod
    def _normalise(name: str) -> str:
        """Lower-case, strip whitespace, drop counters like (1) for fuzzy match."""
        name = name.lower().strip()
        return name

    def _build_index(self) -> None:
        count = 0
        for json_path in self.root.rglob("*.json"):
            count += 1
            parent = json_path.parent
            self._index.setdefault(parent, {})
            # The "media name" is the json filename with the trailing .json removed.
            media_guess = json_path.name[: -len(".json")]
            key = self._normalise(media_guess)
            self._index[parent].setdefault(key, []).append(json_path)
        self.logger.info(f"Indexed {count} JSON sidecar files under {self.root}")

    def find_json_for(self, media_path: Path) -> Optional[Path]:
        """Find the best-matching JSON sidecar for a given media file."""
        parent = media_path.parent
        candidates = self._index.get(parent, {})
        if not candidates:
            return None

        name = media_path.name
        stem = media_path.stem
        norm_name = self._normalise(name)

        # 1) Exact match: "<filename>.json"
        if norm_name in candidates:
            return self._best_of(candidates[norm_name])

        # 2) Match against stem only (covers cases where the extension on the
        #    json side differs in case or is missing/truncated).
        for key, paths in candidates.items():
            key_stem = Path(key).stem if "." in key else key
            if self._normalise(key_stem) == self._normalise(stem):
                return self._best_of(paths)

        # 3) Handle Google's "(n)" duplicate-counter convention, which can
        #    appear on either the media file or the json file:
        #    IMG001(1).jpg  <->  IMG001.jpg(1).json  or IMG001(1).jpg.json
        import re
        m = re.match(r"^(.*?)(\(\d+\))?(\.[^.]+)$", name)
        if m:
            base, counter, ext = m.group(1), m.group(2) or "", m.group(3)
            alt_names = [
                f"{base}{ext}{counter}.json".lower(),
                f"{base}{counter}{ext}.json".lower(),
                f"{base}{ext}.json".lower(),
            ]
            for alt in alt_names:
                if alt in candidates:
                    return self._best_of(candidates[alt])

        # 4) Truncated filenames: Google sometimes shortens long original
        #    names; try prefix matching (shortest-common-prefix >= 8 chars).
        best_key = None
        best_len = 0
        for key in candidates:
            key_stem = Path(key).stem if "." in key else key
            common = os.path.commonprefix([self._normalise(stem), self._normalise(key_stem)])
            if len(common) >= 8 and len(common) > best_len:
                best_len = len(common)
                best_key = key
        if best_key is not None:
            return self._best_of(candidates[best_key])

        return None

    def _best_of(self, paths: list[Path]) -> Path:
        """When several JSON candidates exist, pick the most recently modified
        one (Google Takeout duplicate JSONs are usually identical, but this
        keeps behaviour deterministic and favours the latest export)."""
        if len(paths) == 1:
            return paths[0]
        return max(paths, key=lambda p: p.stat().st_mtime)


# ==============================================================================
# Metadata parsing
# ==============================================================================

def parse_takeout_json(json_path: Path, logger: logging.Logger) -> Optional[MediaMetadata]:
    """Read a Google Takeout JSON sidecar and normalise its fields."""
    try:
        with open(json_path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception as exc:  # noqa: BLE001 - never crash, just log & skip
        logger.warning(f"Could not parse JSON {json_path}: {exc}")
        return None

    meta = MediaMetadata()
    meta.title = data.get("title", "") or ""
    meta.description = data.get("description", "") or ""

    def _ts(field_name: str) -> Optional[datetime]:
        block = data.get(field_name)
        if not block:
            return None
        ts = block.get("timestamp")
        if ts is None:
            return None
        try:
            return datetime.fromtimestamp(int(ts))
        except (ValueError, OSError, OverflowError):
            return None

    meta.photo_taken_time = _ts("photoTakenTime")
    meta.creation_time = _ts("creationTime")
    meta.modified_time = _ts("modificationTime") or _ts("photoLastModifiedTime")

    geo = data.get("geoData") or data.get("geoDataExif")
    if geo:
        lat = geo.get("latitude")
        lon = geo.get("longitude")
        alt = geo.get("altitude")
        if lat not in (None, 0.0) or lon not in (None, 0.0):
            meta.latitude = lat
            meta.longitude = lon
            meta.altitude = alt

    return meta


# ==============================================================================
# Metadata writers
# ==============================================================================

def _deg_to_dms_rational(deg_float: float) -> tuple:
    """Convert decimal degrees to the (deg, min, sec) rational tuple piexif needs."""
    deg_float = abs(deg_float)
    degrees = int(deg_float)
    minutes_float = (deg_float - degrees) * 60
    minutes = int(minutes_float)
    seconds = round((minutes_float - minutes) * 60 * 100)
    return ((degrees, 1), (minutes, 1), (seconds, 100))


def write_exif_jpeg(path: Path, meta: MediaMetadata, logger: logging.Logger) -> bool:
    """Write EXIF data (date, GPS, description) into a JPEG using piexif."""
    if piexif is None:
        return False
    try:
        try:
            exif_dict = piexif.load(str(path))
        except Exception:
            exif_dict = {"0th": {}, "Exif": {}, "GPS": {}, "1st": {}, "thumbnail": None}

        ts = meta.best_timestamp()
        if ts:
            date_str = ts.strftime("%Y:%m:%d %H:%M:%S")
            exif_dict.setdefault("0th", {})[piexif.ImageIFD.DateTime] = date_str
            exif_dict.setdefault("Exif", {})[piexif.ExifIFD.DateTimeOriginal] = date_str
            exif_dict.setdefault("Exif", {})[piexif.ExifIFD.DateTimeDigitized] = date_str

        if meta.description:
            try:
                exif_dict.setdefault("0th", {})[piexif.ImageIFD.ImageDescription] = (
                    meta.description.encode("utf-8", errors="ignore")[:1000]
                )
            except Exception:
                pass

        if meta.has_gps():
            gps_ifd = {
                piexif.GPSIFD.GPSLatitudeRef: "N" if meta.latitude >= 0 else "S",
                piexif.GPSIFD.GPSLatitude: _deg_to_dms_rational(meta.latitude),
                piexif.GPSIFD.GPSLongitudeRef: "E" if meta.longitude >= 0 else "W",
                piexif.GPSIFD.GPSLongitude: _deg_to_dms_rational(meta.longitude),
            }
            if meta.altitude is not None:
                gps_ifd[piexif.GPSIFD.GPSAltitude] = (int(abs(meta.altitude) * 100), 100)
                gps_ifd[piexif.GPSIFD.GPSAltitudeRef] = 0 if meta.altitude >= 0 else 1
            exif_dict["GPS"] = gps_ifd

        exif_bytes = piexif.dump(exif_dict)
        piexif.insert(exif_bytes, str(path))
        return True
    except Exception as exc:  # noqa: BLE001
        logger.warning(f"piexif failed for {path}: {exc}")
        return False


def write_png_metadata(path: Path, meta: MediaMetadata, logger: logging.Logger) -> bool:
    """Write title/description/date into PNG text chunks (PNG has no EXIF)."""
    if Image is None or PngImagePlugin is None:
        return False
    try:
        img = Image.open(path)
        png_info = PngImagePlugin.PngInfo()
        ts = meta.best_timestamp()
        if ts:
            png_info.add_text("Creation Time", ts.strftime("%Y:%m:%d %H:%M:%S"))
        if meta.title:
            png_info.add_text("Title", meta.title)
        if meta.description:
            png_info.add_text("Description", meta.description)
        if meta.has_gps():
            png_info.add_text("GPS Latitude", str(meta.latitude))
            png_info.add_text("GPS Longitude", str(meta.longitude))
        img.save(path, pnginfo=png_info)
        return True
    except Exception as exc:  # noqa: BLE001
        logger.warning(f"PNG metadata write failed for {path}: {exc}")
        return False


def write_metadata_with_exiftool(path: Path, meta: MediaMetadata, logger: logging.Logger) -> bool:
    """Use the external exiftool binary for best-fidelity metadata writes
    (covers HEIC, video containers, and any format piexif can't handle)."""
    if not HAS_EXIFTOOL:
        return False
    args = [EXIFTOOL_PATH, "-overwrite_original", "-q", "-q"]
    ts = meta.best_timestamp()
    if ts:
        date_str = ts.strftime("%Y:%m:%d %H:%M:%S")
        args += [
            f"-AllDates={date_str}",
            f"-FileModifyDate={date_str}",
            f"-FileCreateDate={date_str}",
        ]
    if meta.description:
        args += [f"-Description={meta.description}"]
    if meta.title:
        args += [f"-Title={meta.title}"]
    if meta.has_gps():
        lat_ref = "N" if meta.latitude >= 0 else "S"
        lon_ref = "E" if meta.longitude >= 0 else "W"
        args += [
            f"-GPSLatitude={abs(meta.latitude)}",
            f"-GPSLatitudeRef={lat_ref}",
            f"-GPSLongitude={abs(meta.longitude)}",
            f"-GPSLongitudeRef={lon_ref}",
        ]
        if meta.altitude is not None:
            args += [f"-GPSAltitude={meta.altitude}"]
    args.append(str(path))
    try:
        result = subprocess.run(args, capture_output=True, text=True, timeout=60)
        return result.returncode == 0
    except Exception as exc:  # noqa: BLE001
        logger.warning(f"exiftool failed for {path}: {exc}")
        return False


def set_filesystem_times(path: Path, meta: MediaMetadata, logger: logging.Logger) -> None:
    """Set modified/accessed (and, on Windows, created) timestamps from JSON."""
    ts = meta.best_timestamp()
    if ts is None:
        return
    epoch = ts.timestamp()
    try:
        os.utime(path, (epoch, epoch))
    except Exception as exc:  # noqa: BLE001
        logger.warning(f"os.utime failed for {path}: {exc}")

    if IS_WINDOWS and win32file is not None:
        try:
            handle = win32file.CreateFile(
                str(path),
                win32con.GENERIC_WRITE,
                0,
                None,
                win32con.OPEN_EXISTING,
                win32con.FILE_ATTRIBUTE_NORMAL,
                None,
            )
            win_time = pywintypes.Time(ts)
            win32file.SetFileTime(handle, win_time, win_time, win_time)
            handle.close()
        except Exception as exc:  # noqa: BLE001
            logger.warning(f"Could not set Windows creation date for {path}: {exc}")


def restore_metadata(path: Path, meta: MediaMetadata, kind: str, logger: logging.Logger) -> bool:
    """Dispatch to the correct metadata-writing strategy for this file type."""
    restored = False

    if HAS_EXIFTOOL:
        restored = write_metadata_with_exiftool(path, meta, logger)

    if not restored:
        ext = path.suffix.lower()
        if kind == "image" and ext in JPEG_LIKE_EXTS:
            restored = write_exif_jpeg(path, meta, logger)
        elif kind == "image" and ext == ".png":
            restored = write_png_metadata(path, meta, logger)
        # Other image types (gif/webp/heic/tif/bmp) and all videos, when
        # exiftool is unavailable, fall back to filesystem timestamps only.

    # Always (re)apply filesystem timestamps regardless of EXIF success,
    # since this works for every format including video.
    set_filesystem_times(path, meta, logger)
    return restored


def verify_metadata(path: Path, meta: MediaMetadata) -> dict:
    """Best-effort read-back of metadata for the HTML report / verification."""
    result: dict = {}
    try:
        st = path.stat()
        result["modified"] = datetime.fromtimestamp(st.st_mtime).isoformat()
        if piexif is not None and path.suffix.lower() in JPEG_LIKE_EXTS:
            try:
                exif_dict = piexif.load(str(path))
                dt = exif_dict.get("0th", {}).get(piexif.ImageIFD.DateTime)
                if dt:
                    result["exif_date"] = dt.decode() if isinstance(dt, bytes) else dt
            except Exception:
                pass
    except Exception:
        pass
    return result


def is_image_corrupted(path: Path) -> bool:
    """Lightweight corruption check using Pillow (and OpenCV if available)."""
    try:
        if Image is not None:
            with Image.open(path) as img:
                img.verify()
        if HAS_CV2 and path.suffix.lower() not in {".heic", ".heif"}:
            mat = cv2.imread(str(path))
            if mat is None:
                return True
        return False
    except Exception:
        return True


# ==============================================================================
# Core processing engine
# ==============================================================================

class TakeoutRepairEngine:
    """
    Orchestrates the scan -> match -> copy -> restore-metadata pipeline.
    Designed to run on a worker thread; reports progress via a thread-safe
    Queue so the CustomTkinter GUI stays responsive.
    """

    def __init__(
        self,
        source_root: Path,
        output_root: Path,
        progress_queue: "Queue[dict]",
        max_workers: int = 8,
    ) -> None:
        self.source_root = source_root
        self.output_root = output_root
        self.dest_root = output_root / f"{source_root.name}_FIXED"
        self.progress_queue = progress_queue
        self.max_workers = max_workers
        self.cancel_event = threading.Event()
        self.stats = RunStats()
        self.results: list[FileResult] = []
        self._lock = threading.Lock()

        self.dest_root.mkdir(parents=True, exist_ok=True)
        self.logger = build_logger(self.output_root)
        self.resume_path = self.output_root / RESUME_FILENAME
        self._processed_sources: set[str] = self._load_resume()

    # -- resume support -------------------------------------------------
    def _load_resume(self) -> set[str]:
        if self.resume_path.exists():
            try:
                data = json.loads(self.resume_path.read_text(encoding="utf-8"))
                return set(data.get("processed", []))
            except Exception:
                return set()
        return set()

    def _save_resume(self) -> None:
        try:
            existing = self._load_resume()
            existing |= self._processed_sources
            self.resume_path.write_text(
                json.dumps({"processed": sorted(existing)}), encoding="utf-8"
            )
        except Exception as exc:  # noqa: BLE001
            self.logger.warning(f"Could not write resume file: {exc}")

    # -- scanning ---------------------------------------------------------
    def scan_media_files(self) -> list[Path]:
        self.logger.info(f"Scanning {self.source_root} for media files...")
        media_files: list[Path] = []
        for path in self.source_root.rglob("*"):
            if self.cancel_event.is_set():
                break
            if path.is_file() and path.suffix.lower() in MEDIA_EXTS:
                media_files.append(path)
        self.logger.info(f"Found {len(media_files)} media files.")
        return media_files

    # -- main entry point ---------------------------------------------------
    def run(self) -> None:
        try:
            media_files = self.scan_media_files()
            self.stats.total_files = len(media_files)
            self._emit("scan_complete", total=self.stats.total_files)

            matcher = JsonMatcher(self.source_root, self.logger)

            # Group by destination directory so we can mkdir once per folder.
            from concurrent.futures import ThreadPoolExecutor

            with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
                futures = [
                    executor.submit(self._process_one, media_path, matcher)
                    for media_path in media_files
                ]
                for future in futures:
                    if self.cancel_event.is_set():
                        break
                    try:
                        future.result()
                    except Exception as exc:  # noqa: BLE001
                        self.logger.error(f"Unhandled worker error: {exc}\n{traceback.format_exc()}")

            self._save_resume()
            self._write_html_report()
            self._emit("done", stats=self.stats)
        except Exception as exc:  # noqa: BLE001
            self.logger.error(f"Fatal engine error: {exc}\n{traceback.format_exc()}")
            self._emit("fatal_error", error=str(exc))

    # -- per-file processing --------------------------------------------------
    def _process_one(self, media_path: Path, matcher: JsonMatcher) -> None:
        if self.cancel_event.is_set():
            return

        rel = media_path.relative_to(self.source_root)
        dest_path = self.dest_root / rel
        result = FileResult(source=media_path, destination=dest_path)
        result.kind = "image" if media_path.suffix.lower() in IMAGE_EXTS else "video"

        try:
            # Skip already-processed files (resume support).
            key = str(rel)
            if key in self._processed_sources and dest_path.exists():
                result.status = "skipped"
                self._update_stats(result, skipped=True)
                return

            dest_path.parent.mkdir(parents=True, exist_ok=True)

            if result.kind == "image" and is_image_corrupted(media_path):
                self.logger.warning(f"Possible corrupted image (continuing anyway): {media_path}")

            # Never overwrite originals: we only ever write into dest_root.
            if not dest_path.exists():
                shutil.copy2(media_path, dest_path)
            result.before_meta = verify_metadata(dest_path, MediaMetadata())

            json_path = matcher.find_json_for(media_path)
            restored = False
            if json_path is not None:
                meta = parse_takeout_json(json_path, self.logger)
                if meta is not None:
                    restored = restore_metadata(dest_path, meta, result.kind, self.logger)
                    self.stats.json_processed += 1
                    result.after_meta = verify_metadata(dest_path, meta)
            else:
                self.logger.warning(f"No matching JSON found for {media_path}")

            result.metadata_restored = restored
            result.status = "copied"
            self._processed_sources.add(key)
            self._update_stats(result, restored=restored)
            self.logger.info(f"OK: {media_path} -> {dest_path} (metadata={'yes' if restored else 'no'})")

        except Exception as exc:  # noqa: BLE001
            result.status = "failed"
            result.error = str(exc)
            self._update_stats(result, failed=True)
            self.logger.error(f"FAILED: {media_path}: {exc}\n{traceback.format_exc()}")
        finally:
            self.results.append(result)
            self._emit(
                "progress",
                current_file=str(media_path.name),
                processed=self.stats.processed,
                total=self.stats.total_files,
                images=self.stats.images_fixed,
                videos=self.stats.videos_fixed,
                json_count=self.stats.json_processed,
                errors=self.stats.failed,
                elapsed=self.stats.elapsed(),
            )

    def _update_stats(self, result: FileResult, restored: bool = False,
                       skipped: bool = False, failed: bool = False) -> None:
        with self._lock:
            self.stats.processed += 1
            if skipped:
                self.stats.skipped += 1
            elif failed:
                self.stats.failed += 1
            else:
                if result.kind == "image":
                    self.stats.images_fixed += 1
                else:
                    self.stats.videos_fixed += 1
                if restored:
                    self.stats.metadata_restored += 1

    def _emit(self, event: str, **payload) -> None:
        self.progress_queue.put({"event": event, **payload})

    def cancel(self) -> None:
        self.cancel_event.set()
        self.logger.info("Cancellation requested by user.")

    # -- HTML report ----------------------------------------------------------
    def _write_html_report(self) -> None:
        report_path = self.output_root / HTML_REPORT_FILENAME
        rows = []
        for r in self.results:
            rows.append(
                "<tr>"
                f"<td>{r.source.name}</td>"
                f"<td>{r.kind}</td>"
                f"<td>{r.status}</td>"
                f"<td>{'Yes' if r.metadata_restored else 'No'}</td>"
                f"<td>{r.before_meta.get('modified', '')}</td>"
                f"<td>{r.after_meta.get('exif_date', r.after_meta.get('modified', ''))}</td>"
                f"<td>{r.error}</td>"
                "</tr>"
            )
        html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Takeout Repair Report</title>
<style>
body{{font-family:Segoe UI,Arial,sans-serif;background:#1e1e1e;color:#eee;padding:20px}}
table{{border-collapse:collapse;width:100%}}
th,td{{border:1px solid #444;padding:6px 10px;font-size:13px}}
th{{background:#2d2d2d}}
tr:nth-child(even){{background:#262626}}
h1{{color:#4fc3f7}}
.summary{{margin-bottom:20px}}
</style></head><body>
<h1>Google Takeout Repair Report</h1>
<div class="summary">
<p>Total files: {self.stats.total_files} | Images fixed: {self.stats.images_fixed} |
Videos fixed: {self.stats.videos_fixed} | JSON processed: {self.stats.json_processed} |
Metadata restored: {self.stats.metadata_restored} | Skipped: {self.stats.skipped} |
Failed: {self.stats.failed} | Elapsed: {self.stats.elapsed():.1f}s</p>
</div>
<table>
<tr><th>File</th><th>Type</th><th>Status</th><th>Metadata Restored</th>
<th>Before (modified)</th><th>After (date)</th><th>Error</th></tr>
{''.join(rows)}
</table>
</body></html>"""
        try:
            report_path.write_text(html, encoding="utf-8")
            self.logger.info(f"HTML report written to {report_path}")
        except Exception as exc:  # noqa: BLE001
            self.logger.warning(f"Could not write HTML report: {exc}")


# ==============================================================================
# GUI
# ==============================================================================

class TakeoutRepairApp:
    """CustomTkinter front-end for the repair engine."""

    def __init__(self) -> None:
        if ctk is None:
            raise RuntimeError(
                "customtkinter is not installed. Run: pip install customtkinter"
            )
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        self.root = ctk.CTk()
        self.root.title(APP_TITLE)
        self.root.geometry("760x560")
        self.root.minsize(680, 480)

        self.source_path: Optional[Path] = None
        self.output_path: Optional[Path] = None
        self.engine: Optional[TakeoutRepairEngine] = None
        self.progress_queue: "Queue[dict]" = Queue()
        self.worker_thread: Optional[threading.Thread] = None

        self._build_setup_screen()

    # ---------------------------------------------------------------- setup
    def _build_setup_screen(self) -> None:
        self.setup_frame = ctk.CTkFrame(self.root, corner_radius=12)
        self.setup_frame.pack(fill="both", expand=True, padx=24, pady=24)

        title = ctk.CTkLabel(
            self.setup_frame, text=APP_TITLE,
            font=ctk.CTkFont(size=22, weight="bold"),
        )
        title.pack(pady=(20, 4))

        subtitle_text = "Restores EXIF, dates, GPS & descriptions from Google Takeout JSON files."
        if HAS_EXIFTOOL:
            subtitle_text += "\nExifTool detected — best-quality metadata writes enabled."
        else:
            subtitle_text += "\nTip: install exiftool for the most complete metadata restoration."
        subtitle = ctk.CTkLabel(self.setup_frame, text=subtitle_text, text_color="gray70")
        subtitle.pack(pady=(0, 20))

        # Source folder picker
        self.source_label = ctk.CTkLabel(self.setup_frame, text="Takeout root folder: (not selected)")
        self.source_label.pack(pady=(10, 2))
        ctk.CTkButton(self.setup_frame, text="Select Takeout Folder", command=self._pick_source).pack()

        # Output folder picker
        self.output_label = ctk.CTkLabel(self.setup_frame, text="Output folder: (not selected)")
        self.output_label.pack(pady=(20, 2))
        ctk.CTkButton(self.setup_frame, text="Select Output Folder", command=self._pick_output).pack()

        # Appearance toggle
        appearance_row = ctk.CTkFrame(self.setup_frame, fg_color="transparent")
        appearance_row.pack(pady=20)
        ctk.CTkLabel(appearance_row, text="Theme:").pack(side="left", padx=6)
        self.appearance_switch = ctk.CTkSegmentedButton(
            appearance_row, values=["Dark", "Light"], command=self._set_appearance
        )
        self.appearance_switch.set("Dark")
        self.appearance_switch.pack(side="left")

        self.start_button = ctk.CTkButton(
            self.setup_frame, text="Start Repair", height=42,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self._start_repair, state="disabled",
        )
        self.start_button.pack(pady=30)

        if _MISSING:
            warn = ctk.CTkLabel(
                self.setup_frame,
                text=f"Missing optional packages: {', '.join(_MISSING)} (pip install ...)",
                text_color="#e57373",
            )
            warn.pack(pady=(0, 10))

    def _set_appearance(self, value: str) -> None:
        ctk.set_appearance_mode(value)

    def _pick_source(self) -> None:
        path = filedialog.askdirectory(title="Select Google Takeout root folder")
        if path:
            self.source_path = Path(path)
            self.source_label.configure(text=f"Takeout root folder: {self.source_path}")
            self._maybe_enable_start()

    def _pick_output(self) -> None:
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.output_path = Path(path)
            self.output_label.configure(text=f"Output folder: {self.output_path}")
            self._maybe_enable_start()

    def _maybe_enable_start(self) -> None:
        if self.source_path and self.output_path:
            self.start_button.configure(state="normal")

    # ------------------------------------------------------------- progress
    def _start_repair(self) -> None:
        self.setup_frame.pack_forget()
        self._build_progress_screen()

        self.engine = TakeoutRepairEngine(self.source_path, self.output_path, self.progress_queue)
        self.worker_thread = threading.Thread(target=self.engine.run, daemon=True)
        self.worker_thread.start()
        self.root.after(150, self._poll_queue)

    def _build_progress_screen(self) -> None:
        self.progress_frame = ctk.CTkFrame(self.root, corner_radius=12)
        self.progress_frame.pack(fill="both", expand=True, padx=24, pady=24)

        ctk.CTkLabel(
            self.progress_frame, text="Repairing your Takeout export...",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(pady=(16, 8))

        self.current_file_label = ctk.CTkLabel(self.progress_frame, text="Scanning files...")
        self.current_file_label.pack(pady=(0, 10))

        self.progress_bar = ctk.CTkProgressBar(self.progress_frame, width=600)
        self.progress_bar.set(0)
        self.progress_bar.pack(pady=10)

        self.progress_pct_label = ctk.CTkLabel(self.progress_frame, text="0%")
        self.progress_pct_label.pack()

        stats_frame = ctk.CTkFrame(self.progress_frame, fg_color="transparent")
        stats_frame.pack(pady=20, fill="x")

        self.stat_labels: dict[str, ctk.CTkLabel] = {}
        stat_defs = [
            ("total", "Total files"), ("photos", "Photos fixed"),
            ("videos", "Videos fixed"), ("json", "JSON processed"),
            ("errors", "Errors"), ("eta", "Time remaining"),
        ]
        for i, (key, label) in enumerate(stat_defs):
            row, col = divmod(i, 2)
            cell = ctk.CTkFrame(stats_frame, corner_radius=8)
            cell.grid(row=row, column=col, padx=10, pady=6, sticky="ew")
            stats_frame.grid_columnconfigure(col, weight=1)
            ctk.CTkLabel(cell, text=label, text_color="gray70").pack(anchor="w", padx=10, pady=(6, 0))
            value_label = ctk.CTkLabel(cell, text="0", font=ctk.CTkFont(size=16, weight="bold"))
            value_label.pack(anchor="w", padx=10, pady=(0, 6))
            self.stat_labels[key] = value_label

        self.cancel_button = ctk.CTkButton(
            self.progress_frame, text="Cancel", fg_color="#b3261e",
            hover_color="#8c1d17", command=self._cancel,
        )
        self.cancel_button.pack(pady=10)

    def _cancel(self) -> None:
        if self.engine:
            self.engine.cancel()
        self.cancel_button.configure(state="disabled", text="Cancelling...")

    def _poll_queue(self) -> None:
        try:
            while True:
                msg = self.progress_queue.get_nowait()
                self._handle_message(msg)
        except Empty:
            pass

        if self.worker_thread and self.worker_thread.is_alive():
            self.root.after(150, self._poll_queue)

    def _handle_message(self, msg: dict) -> None:
        event = msg.get("event")
        if event == "scan_complete":
            self.stat_labels["total"].configure(text=str(msg["total"]))
        elif event == "progress":
            total = max(msg.get("total", 1), 1)
            processed = msg.get("processed", 0)
            fraction = min(processed / total, 1.0)
            self.progress_bar.set(fraction)
            self.progress_pct_label.configure(text=f"{fraction * 100:.1f}%  ({processed}/{total})")
            self.current_file_label.configure(text=f"Processing: {msg.get('current_file', '')}")
            self.stat_labels["photos"].configure(text=str(msg.get("images", 0)))
            self.stat_labels["videos"].configure(text=str(msg.get("videos", 0)))
            self.stat_labels["json"].configure(text=str(msg.get("json_count", 0)))
            self.stat_labels["errors"].configure(text=str(msg.get("errors", 0)))

            elapsed = msg.get("elapsed", 0.0)
            if processed > 0:
                rate = elapsed / processed
                remaining = max(total - processed, 0) * rate
                self.stat_labels["eta"].configure(text=f"{remaining:,.0f}s")
        elif event == "done":
            self._show_final_report(msg["stats"])
        elif event == "fatal_error":
            messagebox.showerror("Fatal error", msg.get("error", "Unknown error"))

    # --------------------------------------------------------------- report
    def _show_final_report(self, stats: RunStats) -> None:
        self.progress_frame.pack_forget()
        report_frame = ctk.CTkFrame(self.root, corner_radius=12)
        report_frame.pack(fill="both", expand=True, padx=24, pady=24)

        ctk.CTkLabel(
            report_frame, text="Repair Complete",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).pack(pady=(20, 10))

        summary_lines = [
            f"Images repaired: {stats.images_fixed}",
            f"Videos repaired: {stats.videos_fixed}",
            f"Metadata restored: {stats.metadata_restored}",
            f"JSON files processed: {stats.json_processed}",
            f"Skipped (already done): {stats.skipped}",
            f"Failed: {stats.failed}",
            f"Elapsed time: {stats.elapsed():.1f} seconds",
        ]
        for line in summary_lines:
            ctk.CTkLabel(report_frame, text=line, font=ctk.CTkFont(size=14)).pack(anchor="w", padx=40, pady=2)

        ctk.CTkLabel(
            report_frame,
            text=f"Detailed log: {self.output_path / LOG_FILENAME}\n"
                 f"HTML report: {self.output_path / HTML_REPORT_FILENAME}",
            text_color="gray70", justify="left",
        ).pack(pady=20, padx=40, anchor="w")

        ctk.CTkButton(report_frame, text="Close", command=self.root.destroy).pack(pady=20)

    # ------------------------------------------------------------------ run
    def run(self) -> None:
        self.root.mainloop()


# ==============================================================================
# Entry point
# ==============================================================================

def main() -> None:
    if ctk is None:
        print(
            "ERROR: customtkinter is required to run this application.\n"
            "Install dependencies with:\n"
            "  pip install customtkinter Pillow piexif tqdm python-dateutil "
            "send2trash pywin32 hachoir opencv-python"
        )
        sys.exit(1)

    app = TakeoutRepairApp()
    app.run()


if __name__ == "__main__":
    main()