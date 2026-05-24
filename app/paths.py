from __future__ import annotations

import os
import sys
from pathlib import Path


APP_NAME = "EOffice"


def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


def runtime_root() -> Path:
    if sys.platform.startswith("win") or getattr(sys, "frozen", False):
        base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or str(Path.home())
        return Path(base) / APP_NAME
    return Path.cwd()


def runtime_subdir(name: str) -> Path:
    path = runtime_root() / name
    path.mkdir(parents=True, exist_ok=True)
    return path


def resource_path(name: str) -> Path:
    candidates: list[Path] = []
    if getattr(sys, "frozen", False):
        bundle_dir = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
        candidates.extend([bundle_dir / name, Path(sys.executable).resolve().parent / name])
    candidates.extend([Path.cwd() / name, project_root() / name])
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[-1]
