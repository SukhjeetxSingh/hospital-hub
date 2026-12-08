"""Shared helpers for running a notebook's code cells in memory."""
import json
import threading
from pathlib import Path

RUN_LOCK = threading.Lock()      # notebooks use global state and chdir -> one report builds at a time


def notebook_path(folder: Path) -> Path:
    files = sorted(Path(folder).glob("*.ipynb"))
    if not files:
        raise FileNotFoundError(f"Put the notebook (.ipynb) in {folder}")
    return files[-1]


def code_sources(folder: Path):
    """Every code cell's source (notebook magics like !pip and %matplotlib removed)."""
    nb = json.loads(notebook_path(folder).read_text(encoding="utf-8"))
    out = []
    for c in nb["cells"]:
        if c["cell_type"] != "code":
            continue
        src = "".join(c["source"])
        src = "\n".join(l for l in src.split("\n") if not l.lstrip().startswith(("!", "%")))
        if src.strip():
            out.append(src)
    return out
