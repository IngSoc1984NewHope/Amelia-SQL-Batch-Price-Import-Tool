# -*- coding: utf-8 -*-
"""本地备份：仅保留最近 14 天。"""

from __future__ import annotations

import shutil
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Optional, Tuple

BACKUP_RETENTION_DAYS = 14
EXTRAS_NAME = "adh_amelia_extras.sql"
SERVICES_NAME = "adh_amelia_services.sql"
LOG_NAME = "modification_log.txt"


def app_backup_root() -> Path:
    """持久化备份目录：源码运行于 APP/backups，打包 exe 运行于 exe 同目录/backups。"""
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).resolve().parent
    else:
        base = Path(__file__).resolve().parent.parent
    root = base / "backups"
    root.mkdir(parents=True, exist_ok=True)
    return root


def _timestamp_now() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _parse_timestamp(name: str) -> Optional[datetime]:
    try:
        return datetime.strptime(name, "%Y%m%d_%H%M%S")
    except ValueError:
        return None


def list_backup_timestamps() -> List[str]:
    root = app_backup_root()
    cutoff = datetime.now() - timedelta(days=BACKUP_RETENTION_DAYS)
    items: List[Tuple[datetime, str]] = []
    if not root.is_dir():
        return []
    for d in root.iterdir():
        if not d.is_dir():
            continue
        ts = _parse_timestamp(d.name)
        if ts is None:
            continue
        if ts >= cutoff and (d / EXTRAS_NAME).is_file() and (d / SERVICES_NAME).is_file():
            items.append((ts, d.name))
    items.sort(key=lambda x: x[0], reverse=True)
    return [name for _, name in items]


def prune_old_backups() -> None:
    root = app_backup_root()
    if not root.is_dir():
        return
    cutoff = datetime.now() - timedelta(days=BACKUP_RETENTION_DAYS)
    for d in root.iterdir():
        if not d.is_dir():
            continue
        ts = _parse_timestamp(d.name)
        if ts is None or ts < cutoff:
            shutil.rmtree(d, ignore_errors=True)


def save_backup(
    extras_sql: Path,
    services_sql: Path,
    log_path: Optional[Path] = None,
) -> str:
    prune_old_backups()
    ts = _timestamp_now()
    dest = app_backup_root() / ts
    dest.mkdir(parents=True, exist_ok=True)
    shutil.copy2(extras_sql, dest / EXTRAS_NAME)
    shutil.copy2(services_sql, dest / SERVICES_NAME)
    if log_path and log_path.is_file():
        shutil.copy2(log_path, dest / LOG_NAME)
    return ts


def restore_backup(timestamp: str, output_dir: Path) -> Tuple[Path, Path]:
    src = app_backup_root() / timestamp
    if not src.is_dir():
        raise FileNotFoundError(f"找不到备份: {timestamp}")
    ex = src / EXTRAS_NAME
    sv = src / SERVICES_NAME
    if not ex.is_file() or not sv.is_file():
        raise FileNotFoundError(f"备份 {timestamp} 不完整")
    output_dir.mkdir(parents=True, exist_ok=True)
    out_ex = output_dir / EXTRAS_NAME
    out_sv = output_dir / SERVICES_NAME
    shutil.copy2(ex, out_ex)
    shutil.copy2(sv, out_sv)
    return out_ex, out_sv
