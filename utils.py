from __future__ import annotations

import os
import shutil
import tempfile
from pathlib import Path
from typing import Optional


def ensure_dir(p: Path) -> Path:
    p.mkdir(parents=True, exist_ok=True)
    return p


def new_workdir(prefix: str = "thinkcell_") -> Path:
    return Path(tempfile.mkdtemp(prefix=prefix))


def safe_unlink(p: Path) -> None:
    try:
        if p.exists():
            p.unlink()
    except Exception:
        pass


def safe_rmtree(p: Path) -> None:
    try:
        if p.exists():
            shutil.rmtree(p, ignore_errors=True)
    except Exception:
        pass


def find_executable(candidates: list[str]) -> Optional[str]:
    for c in candidates:
        if not c:
            continue
        if os.path.isfile(c):
            return c
    return None