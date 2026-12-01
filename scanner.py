"""Scans the single folder the user picks: indexes every file in every sub folder
(folder names differ per manufacturer, so nothing is hard coded) and finds CIL workbooks."""
import os
from collections import Counter, defaultdict
from pathlib import Path, PureWindowsPath

MODEL_EXT = {".dwg", ".dxf", ".3ds", ".skp", ".obj", ".fbx", ".sat", ".stp", ".step",
             ".igs", ".iges", ".3dm", ".dgn", ".rfa", ".ifc", ".gltf", ".glb", ".blend"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff"}
EXCEL_EXT = {".xlsx", ".xlsm"}
VALIDATED_SUFFIX = "_validated"


class FileIndex:
    def __init__(self, root):
        self.root = Path(root)
        self.by_name = defaultdict(list)    # "table.dwg" -> [Path]
        self.by_stem = defaultdict(list)    # "table"     -> [Path]
        self.sizes = {}
        self.folders = defaultdict(Counter)  # folder -> Counter(ext)
        self.excels = []
        self.unsupported = []      # .xls / .xlsb cannot be read
        self.total_files = 0

    def scan(self, progress=None):
        stack = [self.root]
        self.folders[self.root]
        while stack:
            d = stack.pop()
            try:
                it = os.scandir(d)
            except OSError:
                continue
            with it:
                for e in it:
                    if e.name.startswith((".", "~$", "$")):
                        continue
                    try:
                        if e.is_dir(follow_symlinks=False):
                            self.folders[Path(e.path)]
                            stack.append(Path(e.path))
                        elif e.is_file():
                            self._add(d, Path(e.path), e)
                    except OSError:
                        continue
            if progress:
                progress(f"Scanning {d.name or d}  ({self.total_files} files)")
        return self

    def _add(self, folder, p, entry):
        ext = p.suffix.lower()
        self.total_files += 1
        self.folders[folder][ext or "(none)"] += 1
        if ext in EXCEL_EXT:
            self.excels.append(p)
            return
        if ext in {".xls", ".xlsb"} and not p.name.startswith("~$"):
            self.unsupported.append(p)
        self.by_name[p.name.lower()].append(p)
        self.by_stem[p.stem.lower()].append(p)
        try:
            self.sizes[p] = entry.stat().st_size
        except OSError:
            self.sizes[p] = -1

    def lookup(self, raw, kind):
        """kind = 'model' or 'image'. Returns (state, [paths]) with state in
        ok | case | wrongext | missing."""
        exts = MODEL_EXT if kind == "model" else IMG_EXT
        name = PureWindowsPath(str(raw).strip()).name
        explicit = Path(name).suffix.lower() in (MODEL_EXT | IMG_EXT)
        cands = self.by_name.get(name.lower(), []) if explicit else self.by_stem.get(name.lower(), [])
        good = [p for p in cands if p.suffix.lower() in exts]
        if good:
            exact = [p for p in good if (p.name if explicit else p.stem) == name]
            return ("ok", exact) if exact else ("case", good)
        return ("wrongext", cands) if cands else ("missing", [])

    def rel(self, p):
        try:
            return str(Path(p).relative_to(self.root))
        except ValueError:
            return str(p)


def find_cil_candidates(index, header_probe):
    """Workbooks under the chosen folder that contain a catalog header (PN + PD).
    Root level files first, then by path depth."""
    out = []
    todo = [p for p in index.excels if not p.stem.lower().endswith((VALIDATED_SUFFIX, "_validator_report"))]
    if len(todo) == 1:          # nothing to choose from: skip the probe, parsing will explain any problem
        return todo
    for p in todo:
        try:
            if header_probe(p):
                out.append(p)
        except Exception:
            continue
    out.sort(key=lambda p: (len(p.relative_to(index.root).parts), str(p).lower()))
    return out
