"""Create a timestamped backup of the workbook before every run."""
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Optional

from src import config
from src.logger_setup import get_logger

log = get_logger(__name__)


def create_backup(source: Optional[Path] = None) -> Optional[Path]:
    """Copy the workbook into backups/. Returns the backup path, or None on failure.
    If no source is given, the main workbook from config is used."""
    config.ensure_folders()
    source = Path(source) if source else config.WORKBOOK_PATH

    if not source.exists():
        log.error("Cannot back up: workbook not found at %s", source)
        return None

    stamp = datetime.now().strftime(config.TIMESTAMP_FORMAT)
    destination = config.BACKUP_DIR / f"{source.stem}_{stamp}{source.suffix}"

    try:
        shutil.copy2(source, destination)
    except PermissionError:
        log.error("Backup failed: file is locked. Close Excel and try again.")
        return None
    except OSError as exc:
        log.error("Backup failed: %s", exc)
        return None

    log.info("Backup created: %s", destination.name)
    prune_old_backups(source)
    return destination


def prune_old_backups(source: Path, keep: Optional[int] = None) -> None:
    """Keep only the newest `keep` backups of this workbook (default: BACKUP_KEEP_COUNT)."""
    keep = config.BACKUP_KEEP_COUNT if keep is None else keep
    # Exact pattern, so backups of "stock_system_with_errors" are never mistaken for "stock_system"
    stamp_pattern = re.compile(rf"{re.escape(source.stem)}_\d{{8}}_\d{{6}}")
    files = sorted(f for f in config.BACKUP_DIR.glob(f"*{source.suffix}")
                   if stamp_pattern.fullmatch(f.stem))  # timestamp in name = oldest first
    excess = len(files) - keep
    for old_file in files[: max(excess, 0)]:
        old_file.unlink()
        log.info("Deleted old backup: %s", old_file.name)