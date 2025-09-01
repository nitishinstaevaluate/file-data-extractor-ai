"""
Cleanup utility for removing stale files and cached metadata.

Usage (CLI):
  python cleanup.py --all
  python cleanup.py --cache --cache-days 14
  python cleanup.py --uploads --uploads-hours 72
  python cleanup.py --debug --debug-days 7 --logs --logs-days 14
  python cleanup.py --outputs --outputs-days 90

Programmatic:
  from cleanup import run_cleanup
  run_cleanup(cache_days=14, uploads_hours=72, ...)

By default, it reads optional overrides from config.py if present:
  CACHE_RETENTION_DAYS = 14
  UPLOADS_RETENTION_HOURS = 72
  NORMALIZED_RETENTION_DAYS = 14
  DEBUG_RETENTION_DAYS = 7
  LOGS_RETENTION_DAYS = 14
  OUTPUT_RETENTION_DAYS = 90
"""

import argparse
import fnmatch
import os
import shutil
import sys
import time
from datetime import datetime, timedelta
from typing import Iterable, List, Optional, Tuple

from metadata_cache import MetadataCache


# Defaults (overridable via config.py if present)
CACHE_RETENTION_DAYS = 14
UPLOADS_RETENTION_HOURS = 72
NORMALIZED_RETENTION_DAYS = 14
DEBUG_RETENTION_DAYS = 7
LOGS_RETENTION_DAYS = 14
OUTPUT_RETENTION_DAYS = 90

# Project directories (relative to project root)
DIR_CACHE = "cache"
DIR_UPLOADS = "uploads"
DIR_UPLOADS_NORMALIZED = os.path.join("uploads", "normalized")
DIR_DEBUG = "debug"
DIR_LOGS = "logs"
DIR_OUTPUT = "output"


def _apply_config_overrides():
    """
    Read optional settings from config.py if they exist.
    """
    global CACHE_RETENTION_DAYS, UPLOADS_RETENTION_HOURS, NORMALIZED_RETENTION_DAYS
    global DEBUG_RETENTION_DAYS, LOGS_RETENTION_DAYS, OUTPUT_RETENTION_DAYS
    try:
        import config  # type: ignore

        CACHE_RETENTION_DAYS = getattr(config, "CACHE_RETENTION_DAYS", CACHE_RETENTION_DAYS)
        UPLOADS_RETENTION_HOURS = getattr(config, "UPLOADS_RETENTION_HOURS", UPLOADS_RETENTION_HOURS)
        NORMALIZED_RETENTION_DAYS = getattr(config, "NORMALIZED_RETENTION_DAYS", NORMALIZED_RETENTION_DAYS)
        DEBUG_RETENTION_DAYS = getattr(config, "DEBUG_RETENTION_DAYS", DEBUG_RETENTION_DAYS)
        LOGS_RETENTION_DAYS = getattr(config, "LOGS_RETENTION_DAYS", LOGS_RETENTION_DAYS)
        OUTPUT_RETENTION_DAYS = getattr(config, "OUTPUT_RETENTION_DAYS", OUTPUT_RETENTION_DAYS)
    except Exception:
        pass


def _is_older_than(path: str, seconds: float) -> bool:
    try:
        mtime = os.path.getmtime(path)
    except Exception:
        return True
    return (time.time() - mtime) > seconds


def _iter_files(root: str, patterns: Optional[List[str]] = None) -> Iterable[str]:
    if not os.path.exists(root):
        return []
    for base, _, files in os.walk(root):
        for name in files:
            full = os.path.join(base, name)
            if not patterns:
                yield full
                continue
            if any(fnmatch.fnmatch(name, p) for p in patterns):
                yield full


def delete_old_files(
    root: str,
    older_than_seconds: float,
    patterns: Optional[List[str]] = None,
    exclude_dirs: Optional[List[str]] = None,
) -> int:
    """
    Delete files in 'root' older than 'older_than_seconds'.
    Optionally filter by 'patterns' (e.g., ["*.xlsx", "*.json"]).
    Returns count of files removed.
    """
    removed = 0
    if not os.path.exists(root):
        return removed

    exclude_dirs = exclude_dirs or []

    for base, dirs, files in os.walk(root):
        # Exclude subdirs
        dirs[:] = [d for d in dirs if os.path.join(base, d) not in exclude_dirs]
        for name in files:
            if patterns and not any(fnmatch.fnmatch(name, p) for p in patterns):
                continue
            path = os.path.join(base, name)
            if _is_older_than(path, older_than_seconds):
                try:
                    os.remove(path)
                    removed += 1
                except Exception:
                    pass
    return removed


def delete_empty_dirs(root: str) -> int:
    """
    Recursively remove empty directories under root.
    """
    removed = 0
    if not os.path.exists(root):
        return removed
    for base, dirs, files in os.walk(root, topdown=False):
        for d in dirs:
            full = os.path.join(base, d)
            try:
                if not os.listdir(full):
                    os.rmdir(full)
                    removed += 1
            except Exception:
                pass
    return removed


def clean_cache(cache_days: int = CACHE_RETENTION_DAYS) -> int:
    """
    Prune JSON cache files older than N days and limit count per kind.
    """
    cache = MetadataCache(DIR_CACHE)
    removed_age = cache.prune_by_age(cache_days)
    # Additionally cap to a reasonable count per kind
    removed_count = cache.prune_by_count(max_per_kind=300)
    return int(removed_age + removed_count)


def clean_uploads(uploads_hours: int = UPLOADS_RETENTION_HOURS) -> int:
    """
    Remove raw uploads older than N hours.
    Keep normalized copies by their own retention policy.
    """
    seconds = uploads_hours * 3600.0
    removed = delete_old_files(DIR_UPLOADS, older_than_seconds=seconds)
    # Avoid removing normalized here; it has its own retention
    return removed


def clean_normalized(normalized_days: int = NORMALIZED_RETENTION_DAYS) -> int:
    seconds = normalized_days * 86400.0
    removed = delete_old_files(DIR_UPLOADS_NORMALIZED, older_than_seconds=seconds, patterns=["*.xlsx"])
    removed += delete_empty_dirs(DIR_UPLOADS_NORMALIZED)
    return removed


def clean_debug(debug_days: int = DEBUG_RETENTION_DAYS) -> int:
    seconds = debug_days * 86400.0
    removed = delete_old_files(DIR_DEBUG, older_than_seconds=seconds)
    removed += delete_empty_dirs(DIR_DEBUG)
    return removed


def clean_logs(logs_days: int = LOGS_RETENTION_DAYS) -> int:
    seconds = logs_days * 86400.0
    removed = delete_old_files(DIR_LOGS, older_than_seconds=seconds, patterns=["*.log", "*.txt"])
    return removed


def clean_outputs(outputs_days: int = OUTPUT_RETENTION_DAYS) -> int:
    seconds = outputs_days * 86400.0
    removed = delete_old_files(DIR_OUTPUT, older_than_seconds=seconds, patterns=["*.xlsx", "*.pdf", "*.docx"])
    removed += delete_empty_dirs(DIR_OUTPUT)
    return removed


def run_cleanup(
    cache_days: Optional[int] = None,
    uploads_hours: Optional[int] = None,
    normalized_days: Optional[int] = None,
    debug_days: Optional[int] = None,
    logs_days: Optional[int] = None,
    outputs_days: Optional[int] = None,
    which: Optional[List[str]] = None,
) -> dict:
    """
    Run cleanup programmatically. Returns a dict with counts.
    which: list of areas to clean. Options: cache, uploads, normalized, debug, logs, outputs, all
    """
    _apply_config_overrides()

    areas = set(which or ["all"])
    if "all" in areas:
        areas = {"cache", "uploads", "normalized", "debug", "logs", "outputs"}

    results = {}
    if "cache" in areas:
        results["cache_removed"] = clean_cache(cache_days or CACHE_RETENTION_DAYS)
    if "uploads" in areas:
        results["uploads_removed"] = clean_uploads(uploads_hours or UPLOADS_RETENTION_HOURS)
    if "normalized" in areas:
        results["normalized_removed"] = clean_normalized(normalized_days or NORMALIZED_RETENTION_DAYS)
    if "debug" in areas:
        results["debug_removed"] = clean_debug(debug_days or DEBUG_RETENTION_DAYS)
    if "logs" in areas:
        results["logs_removed"] = clean_logs(logs_days or LOGS_RETENTION_DAYS)
    if "outputs" in areas:
        results["outputs_removed"] = clean_outputs(outputs_days or OUTPUT_RETENTION_DAYS)
    return results


def _parse_args(argv: List[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Housekeeping: clean cache, uploads, debug, logs, outputs.")
    # Areas
    p.add_argument("--cache", action="store_true", help="Clean cache")
    p.add_argument("--uploads", action="store_true", help="Clean uploads")
    p.add_argument("--normalized", action="store_true", help="Clean normalized uploads")
    p.add_argument("--debug", action="store_true", help="Clean debug")
    p.add_argument("--logs", action="store_true", help="Clean logs")
    p.add_argument("--outputs", action="store_true", help="Clean outputs")
    p.add_argument("--all", action="store_true", help="Clean all areas (default)")

    # Retention overrides
    p.add_argument("--cache-days", type=int, help="Retention for cache (days)")
    p.add_argument("--uploads-hours", type=int, help="Retention for uploads (hours)")
    p.add_argument("--normalized-days", type=int, help="Retention for normalized files (days)")
    p.add_argument("--debug-days", type=int, help="Retention for debug (days)")
    p.add_argument("--logs-days", type=int, help="Retention for logs (days)")
    p.add_argument("--outputs-days", type=int, help="Retention for outputs (days)")
    return p.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    args = _parse_args(argv or sys.argv[1:])
    which = []
    if args.all or not any([args.cache, args.uploads, args.normalized, args.debug, args.logs, args.outputs]):
        which = ["all"]
    else:
        if args.cache: which.append("cache")
        if args.uploads: which.append("uploads")
        if args.normalized: which.append("normalized")
        if args.debug: which.append("debug")
        if args.logs: which.append("logs")
        if args.outputs: which.append("outputs")

    results = run_cleanup(
        cache_days=args.cache_days,
        uploads_hours=args.uploads_hours,
        normalized_days=args.normalized_days,
        debug_days=args.debug_days,
        logs_days=args.logs_days,
        outputs_days=args.outputs_days,
        which=which,
    )
    total_removed = sum(results.values()) if results else 0
    print(json.dumps({"removed": results, "total_removed": total_removed}, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())