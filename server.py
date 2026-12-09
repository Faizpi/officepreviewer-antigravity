import argparse
import asyncio
import base64
import csv
import datetime as dt
import hashlib
import json
import os
from pathlib import Path
import re
import string
import subprocess
import sys
import time
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

import fitz  # PyMuPDF
from docx import Document
import openpyxl
from pydantic import AnyUrl
import mcp.types as types
from mcp.server import Server
from mcp.server.lowlevel.helper_types import ReadResourceContents
from mcp.server.stdio import stdio_server

UI_URI = "ui://office-previewer/app.html"
PLUGIN_DIR = Path(__file__).resolve().parent
APP_HTML_PATH = PLUGIN_DIR / "dist" / "app.html"

WORD_EXTS = {".docx", ".doc", ".rtf"}
PDF_EXTS = {".pdf"}
SHEET_EXTS = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}
PPT_EXTS = {".pptx", ".ppt", ".ppsx", ".pps"}
SUPPORTED_EXTS = WORD_EXTS | PDF_EXTS | SHEET_EXTS | PPT_EXTS

SKIP_DIRS = {
    ".git",
    ".svn",
    ".hg",
    "node_modules",
    "vendor",
    "__pycache__",
    ".venv",
    "venv",
    ".idea",
    ".vscode",
    "storage",
    "appdata",
    "$recycle.bin",
    "system volume information",
    "windows",
    "program files",
    "program files (x86)",
    "programdata",
    ".cache",
    ".npm",
    ".cargo",
    ".rustup",
    ".gradle",
    ".m2",
    "dist",
    "build",
    "obj",
    "bin",
}

_WORD_LOCK = asyncio.Lock()
_PPT_LOCK = asyncio.Lock()
_EXCEL_LOCK = asyncio.Lock()

_PAGE_LABEL_RE = re.compile(r"^(\d{1,4}|[ivxlcdm]{1,7})$", re.IGNORECASE)
_TOC_DOTS_RE = re.compile(r"\.{4,}|\.\s\.\s\.")
_LAMPIRAN_HEAD_RE = re.compile(r"^Lampiran\s+\d+[\.\s]", re.IGNORECASE)

_PPTX_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

_RECENT_CACHE: dict[str, Any] = {"ts": 0.0, "items": []}
_RECENT_CACHE_TTL = 10.0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Office Previewer MCP Server")
    parser.add_argument("--data_dir", default="", help="Plugin persistent data directory")
    args, _ = parser.parse_known_args()
    return args


ARGS = parse_args()
DATA_DIR = (
    Path(ARGS.data_dir)
    if ARGS.data_dir and not ARGS.data_dir.startswith("${")
    else PLUGIN_DIR / ".cache_data"
)
PDF_CACHE_DIR = DATA_DIR / "pdf_cache"
SHEET_CACHE_DIR = DATA_DIR / "sheet_cache"
HISTORY_FILE = DATA_DIR / "recent_history.json"

PDF_CACHE_DIR.mkdir(parents=True, exist_ok=True)
SHEET_CACHE_DIR.mkdir(parents=True, exist_ok=True)


def classify_ext(ext: str) -> str:
    ext = ext.lower()
    if ext in WORD_EXTS:
        return "docx"
    if ext in PDF_EXTS:
        return "pdf"
    if ext in SHEET_EXTS:
        return "sheet"
    if ext in PPT_EXTS:
        return "ppt"
    return "unknown"


def iso_mtime(st_mtime: float) -> str:
    return dt.datetime.fromtimestamp(st_mtime).strftime("%Y-%m-%d %H:%M")


def norm_ws(text: str) -> str:
    return " ".join((text or "").split())


def _parse_extra_dirs() -> list[tuple[str, Path]]:
    raw = os.environ.get("OFFICE_PREVIEWER_EXTRA_DIRS", "").strip()
    if not raw:
        return []
    out: list[tuple[str, Path]] = []
    for part in raw.split(os.pathsep):
        cleaned = part.strip().strip('"').strip("'")
        if not cleaned:
            continue
        p = Path(cleaned)
        out.append((p.name or cleaned, p))
    return out


def get_quick_folders() -> list[dict[str, str]]:
    home = Path.home()
    candidates: list[tuple[str, Path]] = [
        ("Downloads", home / "Downloads"),
        ("Documents", home / "Documents"),
        ("Desktop", home / "Desktop"),
        ("OneDrive", home / "OneDrive"),
        *_parse_extra_dirs(),
        ("Scratch Antigravity", home / ".gemini" / "antigravity" / "scratch"),
        ("Home", home),
    ]
    seen: set[str] = set()
    out: list[dict[str, str]] = []
    for label, p in candidates:
        try:
            if p.exists() and p.is_dir():
                resolved = p.resolve()
                key = str(resolved).lower()
                if key in seen:
                    continue
                seen.add(key)
                out.append({"label": label, "path": str(resolved).replace("\\", "/")})
        except OSError:
            continue
    return out


def get_local_drives() -> list[dict[str, str]]:
    drives: list[dict[str, str]] = []
    if os.name == "nt":
        for letter in string.ascii_uppercase:
            root = Path(f"{letter}:\\")
            try:
                if root.exists():
                    drives.append({"label": f"Local Disk ({letter}:)", "path": f"{letter}:/"})
            except OSError:
                continue
    else:
        drives.append({"label": "Root (/)", "path": "/"})
    return drives


def get_scan_roots() -> list[tuple[str, Path, int]]:
    """Return (display_prefix, path, max_depth) tuples for fast PC local file discovery."""
    home = Path.home()
    specs: list[tuple[str, Path, int]] = [
        ("Downloads", home / "Downloads", 3),
        ("Desktop", home / "Desktop", 2),
        ("Documents", home / "Documents", 3),
        ("OneDrive", home / "OneDrive", 3),
        *[(label, p, 3) for label, p in _parse_extra_dirs()],
        ("Scratch", home / ".gemini" / "antigravity" / "scratch", 3),
    ]
    roots: list[tuple[str, Path, int]] = []
    seen: set[str] = set()
    for label, p, depth in specs:
        try:
            if p.exists() and p.is_dir():
                rp = p.resolve()
                key = str(rp).lower()
                if key not in seen:
                    seen.add(key)
                    roots.append((label, rp, depth))
        except OSError:
            continue
    return roots


def friendly_folder_label(file_path: Path) -> str:
    parent = file_path.parent
    home = Path.home()
    try:
        rel = parent.relative_to(home)
        rel_str = str(rel).replace("\\", "/")
        return "Home" if rel_str == "." else rel_str
    except ValueError:
        pass
    s = str(parent).replace("\\", "/")
    if len(s) > 54:
        parts = parent.parts
        if len(parts) >= 3:
            return f"{parts[0].rstrip(os.sep)}/.../{parts[-2]}/{parts[-1]}"
    return s


def resolve_user_path(raw_path: str) -> Path:
    cleaned = raw_path.strip().strip('"').strip("'")
    if cleaned.startswith("file:///"):
        cleaned = cleaned[len("file:///") :].replace("/", "\\")
    p = Path(cleaned)
    if p.is_absolute() and p.exists():
        return p.resolve()
    for _, root, _ in get_scan_roots():
        cand = (root / cleaned)
        try:
            if cand.exists():
                return cand.resolve()
        except OSError:
            continue
    return p.resolve()


def load_viewer_history() -> list[dict[str, Any]]:
    if not HISTORY_FILE.exists():
        return []
    try:
        data = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict) and x.get("path")]
    except Exception:
        pass
    return []


def record_viewer_history(target: Path) -> None:
    try:
        resolved = str(target.resolve()).replace("\\", "/")
        now_ts = time.time()
        hist = [h for h in load_viewer_history() if str(h.get("path", "")).lower() != resolved.lower()]
        hist.insert(0, {"path": resolved, "openedTs": now_ts})
        HISTORY_FILE.write_text(json.dumps(hist[:50], ensure_ascii=False, indent=2), encoding="utf-8")
        _RECENT_CACHE["ts"] = 0.0
    except Exception:
        pass


def _resolve_windows_recent_links(max_links: int = 240) -> list[tuple[Path, float]]:
    if os.name != "nt":
        return []
    appdata = os.environ.get("APPDATA", "")
    if not appdata:
        return []
    recent_dir = Path(appdata) / "Microsoft" / "Windows" / "Recent"
    if not recent_dir.exists():
        return []

    lnk_entries: list[tuple[float, Path]] = []
    try:
        with os.scandir(recent_dir) as it:
            for entry in it:
                if not entry.name.lower().endswith(".lnk"):
                    continue
                try:
                    lnk_entries.append((entry.stat().st_mtime, Path(entry.path)))
                except OSError:
                    continue
    except OSError:
        return []

    lnk_entries.sort(key=lambda x: x[0], reverse=True)
    lnk_entries = lnk_entries[:max_links]

    resolved: list[tuple[Path, float]] = []
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            shell = win32com.client.Dispatch("WScript.Shell")
            for lnk_mtime, lnk_path in lnk_entries:
                try:
                    sc = shell.CreateShortcut(str(lnk_path))
                    target_str = (sc.TargetPath or "").strip()
                    # Only local drive paths to avoid network UNC timeouts
                    if len(target_str) < 4 or target_str[1] != ":":
                        continue
                    tp = Path(target_str)
                    if tp.name.startswith("~$"):
                        continue
                    if tp.suffix.lower() not in SUPPORTED_EXTS:
                        continue
                    if tp.exists() and tp.is_file():
                        resolved.append((tp.resolve(), lnk_mtime))
                except Exception:
                    continue
        finally:
            pythoncom.CoUninitialize()
    except Exception:
        return []
    return resolved


def _collect_all_pc_candidates() -> list[dict[str, Any]]:
    now = time.time()
    if _RECENT_CACHE["items"] and (now - _RECENT_CACHE["ts"]) < _RECENT_CACHE_TTL:
        return _RECENT_CACHE["items"]

    by_path: dict[str, dict[str, Any]] = {}

    def register_file(fp: Path, source: str, activity_ts: float | None = None) -> None:
        if fp.name.startswith("~$"):
            return
        ext = fp.suffix.lower()
        if ext not in SUPPORTED_EXTS:
            return
        try:
            st = fp.stat()
        except OSError:
            return
        norm_path = str(fp).replace("\\", "/")
        key = norm_path.lower()
        is_qa_temp = any(part.lower().startswith("_qa") for part in fp.parts)
        sort_ts = max(st.st_mtime, activity_ts or 0.0)

        existing = by_path.get(key)
        if existing is not None:
            if sort_ts > existing["sortTs"]:
                existing["sortTs"] = sort_ts
            # Prefer more specific recency badge: history > recent > local
            rank = {"history": 3, "recent": 2, "local": 1}
            if rank.get(source, 0) > rank.get(existing["source"], 0):
                existing["source"] = source
            return

        by_path[key] = {
            "name": fp.name,
            "path": norm_path,
            "ext": ext.lstrip("."),
            "kind": classify_ext(ext),
            "sizeBytes": st.st_size,
            "modifiedIso": iso_mtime(st.st_mtime),
            "modifiedTs": st.st_mtime,
            "sortTs": sort_ts,
            "folderLabel": friendly_folder_label(fp),
            "source": source,
            "isQaTemp": is_qa_temp,
        }

    # 1. Viewer history (opened directly in Office Previewer)
    for item in load_viewer_history():
        try:
            hp = Path(str(item["path"]))
            if hp.exists() and hp.is_file():
                register_file(hp.resolve(), "history", float(item.get("openedTs") or 0.0))
        except OSError:
            continue

    # 2. Windows Recent Items (any Office/PDF opened recently anywhere on PC)
    for rp, lnk_ts in _resolve_windows_recent_links():
        register_file(rp, "recent", lnk_ts)

    # 3. Fast depth-bounded scan of local user & workspace folders
    max_files_scanned = 1200
    max_files_per_dir = 25
    scanned_count = 0
    for _, root, max_depth in get_scan_roots():
        root_depth = len(root.parts)
        try:
            for dirpath, dirnames, filenames in os.walk(root):
                dp = Path(dirpath)
                rel_depth = len(dp.parts) - root_depth
                if rel_depth >= max_depth:
                    dirnames[:] = []
                else:
                    dirnames[:] = [
                        d
                        for d in dirnames
                        if d.lower() not in SKIP_DIRS and not d.startswith(".")
                    ]
                dir_added = 0
                for fn in filenames:
                    if fn.startswith("~$") or fn.startswith("."):
                        continue
                    ext = Path(fn).suffix.lower()
                    if ext not in SUPPORTED_EXTS:
                        continue
                    register_file(dp / fn, "local")
                    scanned_count += 1
                    dir_added += 1
                    if dir_added >= max_files_per_dir or scanned_count >= max_files_scanned:
                        break
                if scanned_count >= max_files_scanned:
                    break
        except OSError:
            continue

    all_items = list(by_path.values())
    all_items.sort(key=lambda item: (1 if item["isQaTemp"] else 0, -item["sortTs"]))
    _RECENT_CACHE["ts"] = now
    _RECENT_CACHE["items"] = all_items
    return all_items


def scan_pc_recent_files(
    query: str = "",
    kind: str = "all",
    limit: int = 80,
    refresh: bool = False,
) -> dict[str, Any]:
    if refresh:
        _RECENT_CACHE["ts"] = 0.0

    all_items = _collect_all_pc_candidates()
    q = query.strip().lower()
    k = (kind or "all").strip().lower()

    if q:
        q_matched = [
            it
            for it in all_items
            if q in it["name"].lower() or q in it["folderLabel"].lower() or q in it["path"].lower()
        ]
    else:
        q_matched = all_items

    counts = {"all": len(q_matched), "docx": 0, "sheet": 0, "pdf": 0, "ppt": 0}
    for it in q_matched:
        if it["kind"] in counts:
            counts[it["kind"]] += 1

    if k and k != "all":
        filtered = [it for it in q_matched if it["kind"] == k]
    else:
        filtered = q_matched

    clean_files = [
        {
            "name": it["name"],
            "path": it["path"],
            "ext": it["ext"],
            "kind": it["kind"],
            "sizeBytes": it["sizeBytes"],
            "modifiedIso": it["modifiedIso"],
            "folderLabel": it["folderLabel"],
            "source": it["source"],
        }
        for it in filtered[: max(10, min(150, int(limit)))]
    ]

    return {
        "files": clean_files,
        "counts": counts,
        "totalFound": len(filtered),
    }


def browse_local_directory(dir_path: str = "", kind: str = "all", query: str = "") -> dict[str, Any]:
    raw = (dir_path or "").strip()
    quick_folders = get_quick_folders()
    drives = get_local_drives()

    if not raw:
        return {
            "mode": "roots",
            "currentPath": "",
            "parentPath": "",
            "breadcrumbs": [],
            "quickFolders": quick_folders,
            "drives": drives,
            "folders": [],
            "files": [],
            "totalFilesInDir": 0,
        }

    target = resolve_user_path(raw)
    if target.is_file():
        target = target.parent
    if not target.exists() or not target.is_dir():
        raise FileNotFoundError(f"Folder tidak ditemukan: {raw}")

    k = (kind or "all").strip().lower()
    q = (query or "").strip().lower()

    folders: list[dict[str, Any]] = []
    files: list[dict[str, Any]] = []
    total_supported = 0

    try:
        with os.scandir(target) as it:
            for entry in it:
                name = entry.name
                if name.startswith(".") or name.startswith("~$") or name.startswith("$"):
                    continue
                try:
                    if entry.is_dir(follow_symlinks=False):
                        if name.lower() in SKIP_DIRS:
                            continue
                        if q and q not in name.lower():
                            continue
                        folders.append(
                            {
                                "name": name,
                                "path": str(Path(entry.path)).replace("\\", "/"),
                            }
                        )
                    elif entry.is_file(follow_symlinks=False):
                        ext = Path(name).suffix.lower()
                        if ext not in SUPPORTED_EXTS:
                            continue
                        total_supported += 1
                        item_kind = classify_ext(ext)
                        if k and k != "all" and item_kind != k:
                            continue
                        if q and q not in name.lower():
                            continue
                        st = entry.stat()
                        files.append(
                            {
                                "name": name,
                                "path": str(Path(entry.path)).replace("\\", "/"),
                                "ext": ext.lstrip("."),
                                "kind": item_kind,
                                "sizeBytes": st.st_size,
                                "modifiedIso": iso_mtime(st.st_mtime),
                                "modifiedTs": st.st_mtime,
                                "folderLabel": friendly_folder_label(Path(entry.path)),
                                "source": "local",
                            }
                        )
                except OSError:
                    continue
    except PermissionError as exc:
        raise PermissionError(f"Akses ditolak ke folder: {target}") from exc

    folders.sort(key=lambda f: f["name"].lower())
    files.sort(key=lambda f: -f["modifiedTs"])
    for f in files:
        f.pop("modifiedTs", None)

    parent = target.parent
    parent_path = "" if parent == target else str(parent).replace("\\", "/")

    breadcrumbs: list[dict[str, str]] = []
    acc = Path(target.anchor) if target.anchor else Path("/")
    if target.anchor:
        breadcrumbs.append(
            {
                "label": target.anchor.rstrip("\\/"),
                "path": str(acc).replace("\\", "/"),
            }
        )
    for part in target.parts[1:] if target.anchor else target.parts:
        acc = acc / part
        breadcrumbs.append({"label": part, "path": str(acc).replace("\\", "/")})

    return {
        "mode": "directory",
        "currentPath": str(target).replace("\\", "/"),
        "parentPath": parent_path,
        "breadcrumbs": breadcrumbs,
        "quickFolders": quick_folders,
        "drives": drives,
        "folders": folders[:200],
        "files": files[:200],
        "totalFilesInDir": total_supported,
    }


def pick_local_file_dialog_sync(initial_dir: str = "") -> dict[str, Any]:
    init_path = ""
    if initial_dir.strip():
        cand = resolve_user_path(initial_dir)
        if cand.exists() and cand.is_dir():
            init_path = str(cand)
    if not init_path:
        dl = Path.home() / "Downloads"
        init_path = str(dl if dl.exists() else Path.home())

    script = (
        "import json, sys, tkinter as tk\n"
        "from tkinter import filedialog\n"
        "root = tk.Tk()\n"
        "root.withdraw()\n"
        "root.attributes('-topmost', True)\n"
        "root.update()\n"
        "path = filedialog.askopenfilename(\n"
        "    parent=root,\n"
        "    title='Pilih Berkas Office atau PDF',\n"
        "    initialdir=sys.argv[1],\n"
        "    filetypes=[\n"
        "        ('Semua Dokumen Office & PDF', '*.docx *.doc *.rtf *.xlsx *.xlsm *.xls *.csv *.tsv *.pdf *.pptx *.ppt *.ppsx *.pps'),\n"
        "        ('Microsoft Word', '*.docx *.doc *.rtf'),\n"
        "        ('Microsoft Excel & CSV', '*.xlsx *.xlsm *.xls *.csv *.tsv'),\n"
        "        ('Dokumen PDF', '*.pdf'),\n"
        "        ('Microsoft PowerPoint', '*.pptx *.ppt *.ppsx *.pps'),\n"
        "    ],\n"
        ")\n"
        "root.destroy()\n"
        "print(json.dumps({'path': path or ''}))\n"
    )
    proc = subprocess.run(
        [sys.executable, "-c", script, init_path],
        capture_output=True,
        text=True,
        timeout=300,
        check=False,
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"Dialog pemilih berkas gagal dibuka: {err}")
    lines = [ln.strip() for ln in (proc.stdout or "").splitlines() if ln.strip()]
    if not lines:
        return {"cancelled": True, "path": ""}
    data = json.loads(lines[-1])
    chosen = str(data.get("path") or "").strip()
    if not chosen:
        return {"cancelled": True, "path": ""}
    return {"cancelled": False, "path": chosen.replace("\\", "/")}


def extract_docx_structure(docx_path: Path) -> dict[str, Any]:
    doc = Document(str(docx_path))
    front_matter: list[dict[str, Any]] = []
    headings: list[dict[str, Any]] = []
    appendices: list[dict[str, Any]] = []
    blocks: list[dict[str, Any]] = []

    in_lampiran = False
    for p in doc.paragraphs:
        txt = norm_ws(p.text)
        if not txt:
            continue
        style_name = p.style.name if p.style else "Normal"
        lvl = 0
        if style_name == "Heading 1":
            lvl = 1
            if txt.upper() == "LAMPIRAN":
                in_lampiran = True
        elif style_name == "Heading 2":
            lvl = 2
        elif style_name == "Heading 3":
            lvl = 3
        elif style_name == "Front Matter Title":
            front_matter.append({"level": 1, "title": txt[:140]})

        if lvl > 0:
            headings.append({"level": lvl, "title": txt[:140]})
        elif in_lampiran and style_name == "Normal" and _LAMPIRAN_HEAD_RE.match(txt):
            appendices.append({"level": 2, "title": txt[:140]})

        if len(blocks) < 300:
            blocks.append({"type": "heading" if lvl > 0 else "paragraph", "level": lvl, "text": txt})

    return {
        "frontMatter": front_matter[:30],
        "headings": headings[:160],
        "appendices": appendices[:40],
        "blocks": blocks,
    }


def extract_pptx_structure(pptx_path: Path) -> dict[str, Any]:
    slides_outline: list[dict[str, Any]] = []
    blocks: list[dict[str, Any]] = []

    with zipfile.ZipFile(pptx_path) as zf:
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        rels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rel_map = {el.attrib["Id"]: el.attrib["Target"] for el in rels if "Id" in el.attrib and "Target" in el.attrib}
        sld_ids = pres.findall(".//p:sldIdLst/p:sldId", _PPTX_NS)

        for idx, sid in enumerate(sld_ids, start=1):
            rid = sid.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", "")
            raw_target = rel_map.get(rid, "")
            if not raw_target:
                continue
            target_zip_path = raw_target.lstrip("/")
            if not target_zip_path.startswith("ppt/"):
                target_zip_path = "ppt/" + target_zip_path
            try:
                sxml = ET.fromstring(zf.read(target_zip_path))
            except KeyError:
                continue

            title_text = ""
            body_lines: list[str] = []

            for sp in sxml.findall(".//p:sp", _PPTX_NS):
                ph = sp.find(".//p:nvPr/p:ph", _PPTX_NS)
                ph_type = ph.attrib.get("type", "") if ph is not None else ""
                paras = [norm_ws("".join(p.itertext())) for p in sp.findall(".//a:p", _PPTX_NS)]
                paras = [t for t in paras if t]
                if not paras:
                    continue
                if not title_text and ph_type in {"title", "ctrTitle", "subTitle"}:
                    title_text = paras[0]
                    body_lines.extend(paras[1:])
                else:
                    body_lines.extend(paras)

            # Fallback to any text on the slide (e.g. grouped shapes or tables)
            if not title_text and not body_lines:
                all_p = [norm_ws("".join(p.itertext())) for p in sxml.findall(".//a:p", _PPTX_NS)]
                all_p = [t for t in all_p if t]
                if all_p:
                    title_text = all_p[0]
                    body_lines = all_p[1:]
            elif not title_text and body_lines:
                title_text = body_lines[0]
                body_lines = body_lines[1:]

            clean_title = (title_text or f"Slide {idx}")[:110]
            slides_outline.append(
                {
                    "level": 1,
                    "title": clean_title,
                    "page": idx,
                    "pageLabel": str(idx),
                }
            )
            if len(blocks) < 400:
                blocks.append({"type": "heading", "level": 1, "text": f"Slide {idx}: {clean_title}"})
                for ln in body_lines[:24]:
                    if len(blocks) >= 400:
                        break
                    blocks.append({"type": "paragraph", "level": 0, "text": ln})

    return {
        "slideCount": len(slides_outline),
        "outline": slides_outline,
        "blocks": blocks,
    }


def convert_word_to_cached_pdf_sync(word_path: Path) -> Path:
    st = word_path.stat()
    fingerprint = f"v2_bm|{str(word_path).lower()}|{st.st_mtime_ns}|{st.st_size}"
    digest = hashlib.sha1(fingerprint.encode("utf-8")).hexdigest()[:20]
    cached_pdf = PDF_CACHE_DIR / f"{word_path.stem[:36]}_{digest}.pdf"
    if cached_pdf.exists() and cached_pdf.stat().st_size > 512:
        return cached_pdf

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    wdoc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        wdoc = word.Documents.Open(str(word_path.resolve()), False, True, False)
        wdoc.ExportAsFixedFormat(
            str(cached_pdf),
            17,     # wdExportFormatPDF
            False,  # OpenAfterExport
            0,      # wdExportOptimizeForPrint
            0,      # wdExportAllDocument
            1,
            1,
            0,      # wdExportDocumentContent
            True,   # IncludeDocProps
            True,   # KeepIRM
            1,      # wdExportCreateHeadingBookmarks
            True,   # DocStructureTags
            True,   # BitmapMissingFonts
            False,  # UseISO19005_1
        )
        return cached_pdf
    finally:
        if wdoc is not None:
            try:
                wdoc.Close(0)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit(0)
            except Exception:
                pass
        pythoncom.CoUninitialize()


def convert_ppt_to_cached_pdf_sync(ppt_path: Path) -> Path:
    st = ppt_path.stat()
    fingerprint = f"v2_ppt_all|{str(ppt_path).lower()}|{st.st_mtime_ns}|{st.st_size}"
    digest = hashlib.sha1(fingerprint.encode("utf-8")).hexdigest()[:20]
    cached_pdf = PDF_CACHE_DIR / f"ppt_{ppt_path.stem[:32]}_{digest}.pdf"
    if cached_pdf.exists() and cached_pdf.stat().st_size > 512:
        return cached_pdf

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    had_open = False
    try:
        try:
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
            had_open = ppt.Presentations.Count > 0
        except Exception:
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            had_open = ppt.Presentations.Count > 0
        pres = ppt.Presentations.Open(str(ppt_path.resolve()), True, False, False)
        # Ensure hidden/backup slides ("slide cadangan") are included in the PDF preview
        for i in range(1, pres.Slides.Count + 1):
            sl = pres.Slides(i)
            if sl.SlideShowTransition.Hidden:
                sl.SlideShowTransition.Hidden = 0
        pres.SaveAs(str(cached_pdf), 32)  # ppSaveAsPDF = 32
        return cached_pdf
    finally:
        if pres is not None:
            try:
                pres.Saved = True
                pres.Close()
            except Exception:
                pass
        if ppt is not None and not had_open:
            try:
                if ppt.Presentations.Count == 0:
                    ppt.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def convert_xls_to_cached_xlsx_sync(xls_path: Path) -> Path:
    st = xls_path.stat()
    fingerprint = f"v1_xls|{str(xls_path).lower()}|{st.st_mtime_ns}|{st.st_size}"
    digest = hashlib.sha1(fingerprint.encode("utf-8")).hexdigest()[:20]
    cached_xlsx = SHEET_CACHE_DIR / f"xls_{xls_path.stem[:32]}_{digest}.xlsx"
    if cached_xlsx.exists() and cached_xlsx.stat().st_size > 256:
        return cached_xlsx

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(xls_path.resolve()), ReadOnly=True)
        wb.SaveAs(str(cached_xlsx), FileFormat=51)  # xlOpenXMLWorkbook (.xlsx)
        return cached_xlsx
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def detect_pdf_page_labels(pdf_doc: fitz.Document) -> list[str]:
    labels: list[str] = []
    for idx in range(len(pdf_doc)):
        pg = pdf_doc[idx]
        lbl = ""
        try:
            native = pg.get_label()
            if native and native.strip():
                lbl = native.strip()
        except Exception:
            lbl = ""
        if not lbl:
            h = pg.rect.height
            words = pg.get_text("words")
            cands = [
                w[4]
                for w in words
                if _PAGE_LABEL_RE.match(w[4]) and (w[3] < 0.11 * h or w[1] > 0.89 * h)
            ]
            if cands:
                lbl = cands[0]
        labels.append(lbl or str(idx + 1))
    return labels


def _is_toc_like_page(lines: list[str]) -> bool:
    if not lines:
        return False
    dot_lines = sum(1 for ln in lines if _TOC_DOTS_RE.search(ln))
    return dot_lines >= 4


def _match_heading_line(lines: list[str], title: str) -> bool:
    needle = norm_ws(title).lower()
    if not needle:
        return False
    clean_lines = [norm_ws(ln) for ln in lines if norm_ws(ln)]
    for i, ln in enumerate(clean_lines):
        if _TOC_DOTS_RE.search(ln):
            continue
        low = ln.lower()
        if low == needle or low.startswith(needle + " ") or (len(needle) >= 14 and low.startswith(needle)):
            if not re.search(r"\s+\d{1,3}$", low):
                return True
        if i + 1 < len(clean_lines):
            joined = f"{low} {clean_lines[i + 1].lower()}"
            if joined == needle or joined.startswith(needle + " "):
                if not re.search(r"\s+\d{1,3}$", joined):
                    return True
    return False


def build_accurate_outline(
    pdf_doc: fitz.Document,
    page_labels: list[str],
    docx_struct: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    raw_toc = pdf_doc.get_toc()
    total_pages = len(pdf_doc)
    page_lines_cache: dict[int, list[str]] = {}

    def get_lines(pno: int) -> list[str]:
        if pno not in page_lines_cache:
            txt = pdf_doc[pno - 1].get_text("text") or ""
            page_lines_cache[pno] = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        return page_lines_cache[pno]

    def make_entry(level: int, title: str, page: int) -> dict[str, Any]:
        p_clamped = max(1, min(total_pages, int(page)))
        return {
            "level": max(1, min(3, int(level))),
            "title": norm_ws(title),
            "page": p_clamped,
            "pageLabel": page_labels[p_clamped - 1] if 1 <= p_clamped <= len(page_labels) else str(p_clamped),
        }

    if raw_toc:
        entries = [
            make_entry(lvl, title, pg)
            for lvl, title, pg in raw_toc[:220]
            if norm_ws(str(title)) and int(pg) >= 1
        ]
        if docx_struct:
            first_bm_page = min((e["page"] for e in entries), default=total_pages + 1)
            fm_entries: list[dict[str, Any]] = []
            fm_cursor = 1
            for fm in docx_struct.get("frontMatter", []):
                found = None
                for pno in range(fm_cursor, min(first_bm_page, total_pages + 1)):
                    lines = get_lines(pno)
                    if _match_heading_line(lines[:6], fm["title"]):
                        found = pno
                        fm_cursor = pno + 1
                        break
                if found is not None:
                    fm_entries.append(make_entry(1, fm["title"], found))

            lampiran_entry = next((e for e in entries if e["title"].upper() == "LAMPIRAN"), None)
            app_entries: list[dict[str, Any]] = []
            if lampiran_entry is not None:
                app_cursor = lampiran_entry["page"]
                for ap in docx_struct.get("appendices", []):
                    found = None
                    for pno in range(app_cursor, total_pages + 1):
                        lines = get_lines(pno)
                        if _match_heading_line(lines[:8], ap["title"]):
                            found = pno
                            app_cursor = pno
                            break
                    if found is not None:
                        app_entries.append(make_entry(2, ap["title"], found))

            entries = fm_entries + entries + app_entries
        return entries

    if docx_struct and docx_struct.get("headings"):
        toc_pages = {pno for pno in range(1, total_pages + 1) if _is_toc_like_page(get_lines(pno))}
        cursor = 1
        out: list[dict[str, Any]] = []
        for h in docx_struct["headings"]:
            found = None
            for pno in range(cursor, total_pages + 1):
                if pno in toc_pages:
                    continue
                if _match_heading_line(get_lines(pno), h["title"]):
                    found = pno
                    cursor = pno
                    break
            if found is not None:
                out.append(make_entry(h["level"], h["title"], found))
        return out

    return []


def build_ppt_outline_from_pdf(pdf_doc: fitz.Document) -> list[dict[str, Any]]:
    outline: list[dict[str, Any]] = []
    for idx in range(len(pdf_doc)):
        txt = pdf_doc[idx].get_text("text") or ""
        lines = [norm_ws(ln) for ln in txt.splitlines() if norm_ws(ln)]
        title = lines[0][:110] if lines else f"Slide {idx + 1}"
        outline.append(
            {
                "level": 1,
                "title": title,
                "page": idx + 1,
                "pageLabel": str(idx + 1),
            }
        )
    return outline


def _detect_csv_delimiter(sample: str, ext: str) -> str:
    if ext == ".tsv":
        return "\t"
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except Exception:
        semi = sample.count(";")
        comma = sample.count(",")
        return ";" if semi > comma else ","


async def load_document_metadata(target: Path) -> dict[str, Any]:
    if not target.exists() or not target.is_file():
        raise FileNotFoundError(f"Berkas tidak ditemukan: {target}")
    ext = target.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise ValueError(
            f"Format berkas {ext} belum didukung. Gunakan Word (.docx, .doc, .rtf), "
            "Excel (.xlsx, .xlsm, .xls, .csv, .tsv), PDF (.pdf), atau PowerPoint (.pptx, .ppt, .ppsx)."
        )

    record_viewer_history(target)

    st = target.stat()
    base_info = {
        "name": target.name,
        "path": str(target).replace("\\", "/"),
        "ext": ext.lstrip("."),
        "sizeBytes": st.st_size,
        "modifiedIso": iso_mtime(st.st_mtime),
    }

    if ext in PDF_EXTS:
        def _read_pdf_meta() -> dict[str, Any]:
            with fitz.open(str(target)) as pdoc:
                page_labels = detect_pdf_page_labels(pdoc)
                page_sizes = [[round(pg.rect.width, 2), round(pg.rect.height, 2)] for pg in pdoc]
                outline = build_accurate_outline(pdoc, page_labels, None)
                return {
                    **base_info,
                    "kind": "pdf",
                    "pageCount": len(pdoc),
                    "pageLabels": page_labels,
                    "pageSizes": page_sizes,
                    "outline": outline,
                }

        return await asyncio.to_thread(_read_pdf_meta)

    if ext in WORD_EXTS:
        docx_struct: dict[str, Any] | None = None
        if ext == ".docx":
            try:
                docx_struct = await asyncio.to_thread(extract_docx_structure, target)
            except Exception:
                docx_struct = None
        try:
            async with _WORD_LOCK:
                cached_pdf = await asyncio.to_thread(convert_word_to_cached_pdf_sync, target)

            def _read_cached_word_meta() -> dict[str, Any]:
                with fitz.open(str(cached_pdf)) as pdoc:
                    page_labels = detect_pdf_page_labels(pdoc)
                    page_sizes = [[round(pg.rect.width, 2), round(pg.rect.height, 2)] for pg in pdoc]
                    outline = build_accurate_outline(pdoc, page_labels, docx_struct)
                    return {
                        **base_info,
                        "kind": "docx",
                        "renderMode": "paged_pdf",
                        "pageCount": len(pdoc),
                        "pageLabels": page_labels,
                        "pageSizes": page_sizes,
                        "outline": outline,
                    }

            return await asyncio.to_thread(_read_cached_word_meta)
        except Exception as exc:
            if docx_struct is not None:
                fallback_outline = [
                    {"level": h["level"], "title": h["title"], "page": 1, "pageLabel": "1"}
                    for h in docx_struct.get("headings", [])
                ]
                return {
                    **base_info,
                    "kind": "docx",
                    "renderMode": "blocks_fallback",
                    "pageCount": 1,
                    "pageLabels": ["1"],
                    "outline": fallback_outline,
                    "blocks": docx_struct.get("blocks", []),
                    "fallbackReason": f"Pratinjau halaman presisi Word tidak tersedia ({exc}); menampilkan teks terstruktur.",
                }
            raise RuntimeError(f"Gagal membuka berkas Word ({ext}) melalui Microsoft Word: {exc}") from exc

    if ext in PPT_EXTS:
        pptx_struct: dict[str, Any] | None = None
        if ext in {".pptx", ".ppsx"}:
            try:
                pptx_struct = await asyncio.to_thread(extract_pptx_structure, target)
            except Exception:
                pptx_struct = None
        try:
            async with _PPT_LOCK:
                cached_pdf = await asyncio.to_thread(convert_ppt_to_cached_pdf_sync, target)

            def _read_cached_ppt_meta() -> dict[str, Any]:
                with fitz.open(str(cached_pdf)) as pdoc:
                    total = len(pdoc)
                    page_labels = [str(i + 1) for i in range(total)]
                    page_sizes = [[round(pg.rect.width, 2), round(pg.rect.height, 2)] for pg in pdoc]
                    if pptx_struct and len(pptx_struct.get("outline", [])) == total:
                        outline = pptx_struct["outline"]
                    else:
                        outline = build_ppt_outline_from_pdf(pdoc)
                    return {
                        **base_info,
                        "kind": "ppt",
                        "renderMode": "paged_pdf",
                        "pageCount": total,
                        "pageLabels": page_labels,
                        "pageSizes": page_sizes,
                        "outline": outline,
                    }

            return await asyncio.to_thread(_read_cached_ppt_meta)
        except Exception as exc:
            if pptx_struct is not None:
                return {
                    **base_info,
                    "kind": "ppt",
                    "renderMode": "blocks_fallback",
                    "pageCount": max(1, pptx_struct.get("slideCount", 1)),
                    "pageLabels": [str(i + 1) for i in range(max(1, pptx_struct.get("slideCount", 1)))],
                    "outline": pptx_struct.get("outline", []),
                    "blocks": pptx_struct.get("blocks", []),
                    "fallbackReason": f"Pratinjau slide presisi PowerPoint tidak tersedia ({exc}); menampilkan ringkasan teks slide.",
                }
            raise RuntimeError(f"Gagal membuka presentasi PowerPoint ({ext}): {exc}") from exc

    # Spreadsheet (.xlsx, .xlsm, .xls, .csv, .tsv)
    excel_source = target
    if ext == ".xls":
        async with _EXCEL_LOCK:
            excel_source = await asyncio.to_thread(convert_xls_to_cached_xlsx_sync, target)

    def _read_sheet_meta() -> dict[str, Any]:
        if ext in {".xlsx", ".xlsm", ".xls"}:
            wb = openpyxl.load_workbook(str(excel_source), data_only=True, read_only=True)
            try:
                sheets = []
                for name in wb.sheetnames:
                    ws = wb[name]
                    sheets.append(
                        {
                            "name": name,
                            "maxRow": ws.max_row or 0,
                            "maxCol": ws.max_column or 0,
                        }
                    )
                return {
                    **base_info,
                    "kind": "sheet",
                    "sheets": sheets,
                    "defaultSheet": sheets[0]["name"] if sheets else "",
                }
            finally:
                wb.close()
        else:
            rows_cnt = 0
            cols_cnt = 0
            for enc in ("utf-8-sig", "cp1252", "latin-1"):
                try:
                    with target.open("r", encoding=enc, newline="") as fh:
                        sample = fh.read(4096)
                        fh.seek(0)
                        delim = _detect_csv_delimiter(sample, ext)
                        reader = csv.reader(fh, delimiter=delim)
                        for row in reader:
                            rows_cnt += 1
                            if len(row) > cols_cnt:
                                cols_cnt = len(row)
                    break
                except UnicodeDecodeError:
                    rows_cnt = 0
                    cols_cnt = 0
            return {
                **base_info,
                "kind": "sheet",
                "sheets": [{"name": target.stem, "maxRow": rows_cnt, "maxCol": cols_cnt}],
                "defaultSheet": target.stem,
            }

    return await asyncio.to_thread(_read_sheet_meta)


async def _get_pdf_source(target: Path) -> Path:
    ext = target.suffix.lower()
    if ext in PDF_EXTS:
        return target
    if ext in WORD_EXTS:
        async with _WORD_LOCK:
            return await asyncio.to_thread(convert_word_to_cached_pdf_sync, target)
    if ext in PPT_EXTS:
        async with _PPT_LOCK:
            return await asyncio.to_thread(convert_ppt_to_cached_pdf_sync, target)
    raise ValueError("Hanya berkas Word, PDF, dan PowerPoint yang mendukung tampilan per halaman/slide.")


def _classify_font_family(font_name: str) -> str:
    low = (font_name or "").lower()
    if any(k in low for k in ("courier", "consolas", "mono", "menlo", "fira")):
        return "m"
    if any(k in low for k in ("times", "georgia", "cambria", "garamond", "serif")):
        return "r"
    return "s"


def _extract_text_lines(pg: fitz.Page) -> list[dict[str, Any]]:
    pw = pg.rect.width or 1.0
    ph = pg.rect.height or 1.0
    d = pg.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)
    lines_out: list[dict[str, Any]] = []
    for block in d.get("blocks", []):
        if block.get("type") != 0:
            continue
        for ln in block.get("lines", []):
            spans = ln.get("spans", [])
            txt = "".join(s.get("text", "") for s in spans)
            if not txt.strip():
                continue
            x0, y0, x1, y1 = ln.get("bbox", (0.0, 0.0, 0.0, 0.0))
            if x1 <= x0 or y1 <= y0:
                continue
            main_span = max(spans, key=lambda s: len(s.get("text", "")))
            sz = float(main_span.get("size") or 11.0)
            lines_out.append(
                {
                    "t": txt,
                    "x": round((x0 / pw) * 100.0, 3),
                    "y": round((y0 / ph) * 100.0, 3),
                    "w": round(((x1 - x0) / pw) * 100.0, 3),
                    "h": round(((y1 - y0) / ph) * 100.0, 3),
                    "fs": round((sz / pw) * 100.0, 4),
                    "f": _classify_font_family(str(main_span.get("font") or "")),
                }
            )
    return lines_out


async def render_document_page(target: Path, page: int, scale: float, query: str = "") -> dict[str, Any]:
    scale = max(0.75, min(2.6, float(scale)))
    pdf_source = await _get_pdf_source(target)
    q = query.strip()

    def _render_sync() -> dict[str, Any]:
        with fitz.open(str(pdf_source)) as pdoc:
            total = max(1, len(pdoc))
            clamped = max(1, min(total, int(page)))
            pg = pdoc[clamped - 1]
            # Keep widescreen slides and large PDF pages sharp without giant payloads
            eff_scale = scale
            longest = max(pg.rect.width, pg.rect.height, 1.0)
            if longest * eff_scale > 1650.0:
                eff_scale = max(0.75, 1650.0 / longest)
            pix = pg.get_pixmap(matrix=fitz.Matrix(eff_scale, eff_scale), alpha=False)
            png_bytes = pix.tobytes("png")
            if len(png_bytes) > 420_000:
                jpg_bytes = pix.tobytes("jpeg", jpg_quality=88)
                b64 = base64.b64encode(jpg_bytes).decode("ascii")
                mime_img = "image/jpeg"
            else:
                b64 = base64.b64encode(png_bytes).decode("ascii")
                mime_img = "image/png"

            highlights: list[dict[str, Any]] = []
            if q:
                pw = pg.rect.width or 1.0
                ph = pg.rect.height or 1.0
                rects = pg.search_for(q)
                for idx, r in enumerate(rects[:120]):
                    highlights.append(
                        {
                            "idx": idx,
                            "xPct": round((r.x0 / pw) * 100.0, 3),
                            "yPct": round((r.y0 / ph) * 100.0, 3),
                            "wPct": round(((r.x1 - r.x0) / pw) * 100.0, 3),
                            "hPct": round(((r.y1 - r.y0) / ph) * 100.0, 3),
                        }
                    )

            text_lines = _extract_text_lines(pg)

            return {
                "path": str(target).replace("\\", "/"),
                "page": clamped,
                "pageCount": total,
                "width": pix.width,
                "height": pix.height,
                "scale": eff_scale,
                "highlights": highlights,
                "textLines": text_lines,
                "imageDataUrl": f"data:{mime_img};base64,{b64}",
            }

    return await asyncio.to_thread(_render_sync)


async def search_document_text(target: Path, query: str, limit: int = 180) -> dict[str, Any]:
    q = query.strip()
    if not q:
        return {"query": "", "totalMatches": 0, "matchedPages": 0, "hits": [], "truncated": False}

    pdf_source = await _get_pdf_source(target)
    limit = max(20, min(300, int(limit)))
    is_ppt = target.suffix.lower() in PPT_EXTS

    def _search_sync() -> dict[str, Any]:
        with fitz.open(str(pdf_source)) as pdoc:
            page_labels = [str(i + 1) for i in range(len(pdoc))] if is_ppt else detect_pdf_page_labels(pdoc)
            hits: list[dict[str, Any]] = []
            total_matches = 0
            matched_pages = 0
            q_re = re.compile(re.escape(q), re.IGNORECASE)

            for p_idx in range(len(pdoc)):
                pg = pdoc[p_idx]
                rects = pg.search_for(q)
                if not rects:
                    continue
                matched_pages += 1
                total_matches += len(rects)

                if len(hits) >= limit:
                    continue

                flat = norm_ws(pg.get_text("text") or "")
                text_matches = list(q_re.finditer(flat))
                pno = p_idx + 1
                plabel = page_labels[p_idx] if p_idx < len(page_labels) else str(pno)

                for m_idx in range(len(rects)):
                    if len(hits) >= limit:
                        break
                    if m_idx < len(text_matches):
                        m = text_matches[m_idx]
                        s0 = max(0, m.start() - 48)
                        s1 = min(len(flat), m.end() + 64)
                        before = ("..." if s0 > 0 else "") + flat[s0 : m.start()]
                        matched = flat[m.start() : m.end()]
                        after = flat[m.end() : s1] + ("..." if s1 < len(flat) else "")
                    else:
                        before, matched, after = "", q, ""

                    hits.append(
                        {
                            "hitId": len(hits),
                            "page": pno,
                            "pageLabel": plabel,
                            "matchIndexOnPage": m_idx,
                            "before": before,
                            "match": matched,
                            "after": after,
                        }
                    )

            return {
                "path": str(target).replace("\\", "/"),
                "query": q,
                "totalMatches": total_matches,
                "matchedPages": matched_pages,
                "hits": hits,
                "truncated": total_matches > len(hits),
            }

    return await asyncio.to_thread(_search_sync)


async def render_page_thumbnails(target: Path, start_page: int = 1, count: int = 24) -> dict[str, Any]:
    pdf_source = await _get_pdf_source(target)
    start_page = max(1, int(start_page))
    count = max(6, min(40, int(count)))
    is_ppt = target.suffix.lower() in PPT_EXTS

    def _thumbs_sync() -> dict[str, Any]:
        with fitz.open(str(pdf_source)) as pdoc:
            total = len(pdoc)
            end_page = min(total, start_page + count - 1)
            page_labels = [str(i + 1) for i in range(total)] if is_ppt else detect_pdf_page_labels(pdoc)
            thumbs: list[dict[str, Any]] = []
            for pno in range(start_page, end_page + 1):
                pg = pdoc[pno - 1]
                thumb_scale = 0.28 if pg.rect.width > 800 else 0.32
                pix = pg.get_pixmap(matrix=fitz.Matrix(thumb_scale, thumb_scale), alpha=False)
                jpg = pix.tobytes("jpeg", jpg_quality=66)
                b64 = base64.b64encode(jpg).decode("ascii")
                thumbs.append(
                    {
                        "page": pno,
                        "pageLabel": page_labels[pno - 1] if pno - 1 < len(page_labels) else str(pno),
                        "imageDataUrl": f"data:image/jpeg;base64,{b64}",
                    }
                )
            return {
                "path": str(target).replace("\\", "/"),
                "startPage": start_page,
                "endPage": end_page,
                "pageCount": total,
                "thumbnails": thumbs,
            }

    return await asyncio.to_thread(_thumbs_sync)


def col_letter(idx_zero: int) -> str:
    res = ""
    n = idx_zero + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def format_cell_val(val: Any) -> tuple[str, bool]:
    if val is None:
        return ("", False)
    if isinstance(val, bool):
        return ("TRUE" if val else "FALSE", False)
    if isinstance(val, int):
        return (f"{val:,}".replace(",", "."), True)
    if isinstance(val, float):
        if val.is_integer():
            return (f"{int(val):,}".replace(",", "."), True)
        return (f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."), True)
    if isinstance(val, (dt.datetime, dt.date, dt.time)):
        return (val.isoformat(sep=" ") if isinstance(val, dt.datetime) else val.isoformat(), False)
    s = str(val).strip()
    return (s, False)


async def read_sheet_window(
    target: Path,
    sheet_name: str = "",
    offset: int = 0,
    limit: int = 200,
    search: str = "",
) -> dict[str, Any]:
    ext = target.suffix.lower()
    offset = max(0, int(offset))
    limit = max(20, min(400, int(limit)))
    q = search.strip().lower()

    excel_source = target
    if ext == ".xls":
        async with _EXCEL_LOCK:
            excel_source = await asyncio.to_thread(convert_xls_to_cached_xlsx_sync, target)

    def _read_sync() -> dict[str, Any]:
        raw_rows: list[list[tuple[str, bool]]] = []
        active_sheet = sheet_name
        sheet_tabs: list[str] = []

        if ext in {".xlsx", ".xlsm", ".xls"}:
            wb = openpyxl.load_workbook(str(excel_source), data_only=True, read_only=True)
            try:
                sheet_tabs = list(wb.sheetnames)
                if not active_sheet or active_sheet not in sheet_tabs:
                    active_sheet = sheet_tabs[0] if sheet_tabs else ""
                ws = wb[active_sheet]
                for row in ws.iter_rows(values_only=True):
                    formatted = [format_cell_val(v) for v in row]
                    if any(cell_txt != "" for cell_txt, _ in formatted):
                        raw_rows.append(formatted)
            finally:
                wb.close()
        elif ext in {".csv", ".tsv"}:
            active_sheet = target.stem
            sheet_tabs = [active_sheet]
            for enc in ("utf-8-sig", "cp1252", "latin-1"):
                try:
                    with target.open("r", encoding=enc, newline="") as fh:
                        sample = fh.read(4096)
                        fh.seek(0)
                        delim = _detect_csv_delimiter(sample, ext)
                        for row in csv.reader(fh, delimiter=delim):
                            formatted = [(c.strip(), False) for c in row]
                            if any(cell_txt != "" for cell_txt, _ in formatted):
                                raw_rows.append(formatted)
                    break
                except UnicodeDecodeError:
                    raw_rows = []
        else:
            raise ValueError("Berkas bukan lembar kerja (.xlsx, .xlsm, .xls, .csv, .tsv).")

        max_cols = min(40, max((len(r) for r in raw_rows), default=1))
        columns = [col_letter(i) for i in range(max_cols)]

        header_cells: list[str] = []
        data_rows_source = raw_rows
        if raw_rows:
            first_non_empty = sum(1 for c, _ in raw_rows[0][:max_cols] if c)
            if first_non_empty >= max(1, max_cols // 2):
                header_cells = [
                    raw_rows[0][i][0] if i < len(raw_rows[0]) and raw_rows[0][i][0] else columns[i]
                    for i in range(max_cols)
                ]
                data_rows_source = raw_rows[1:]

        indexed_rows: list[dict[str, Any]] = []
        start_row_num = 2 if header_cells else 1
        for idx, r in enumerate(data_rows_source, start=start_row_num):
            padded = [
                {"v": r[i][0], "n": r[i][1]} if i < len(r) else {"v": "", "n": False}
                for i in range(max_cols)
            ]
            if q and not any(q in cell["v"].lower() for cell in padded):
                continue
            indexed_rows.append({"rowNum": idx, "cells": padded})

        sliced = indexed_rows[offset : offset + limit]
        return {
            "path": str(target).replace("\\", "/"),
            "sheet": active_sheet,
            "sheets": sheet_tabs,
            "columns": columns,
            "headers": header_cells,
            "totalRows": len(data_rows_source),
            "filteredRows": len(indexed_rows),
            "offset": offset,
            "limit": limit,
            "rows": sliced,
        }

    return await asyncio.to_thread(_read_sync)


server = Server("office-previewer")


@server.list_resources()
async def handle_list_resources() -> list[types.Resource]:
    return [
        types.Resource(
            uri=AnyUrl(UI_URI),
            name="Office Document Previewer UI",
            description="Interactive sidepanel and full-page viewer for local Word, Excel, PDF, and PowerPoint files.",
            mimeType="text/html;profile=mcp-app",
            _meta={"ui": {"prefersBorder": False}},
        )
    ]


@server.read_resource()
async def handle_read_resource(uri: AnyUrl) -> list[ReadResourceContents]:
    if str(uri) != UI_URI:
        raise ValueError(f"Unknown resource URI: {uri}")
    html_text = APP_HTML_PATH.read_text(encoding="utf-8")
    return [
        ReadResourceContents(
            content=html_text,
            mime_type="text/html;profile=mcp-app",
            meta={"ui": {"prefersBorder": False}},
        )
    ]


@server.list_tools()
async def handle_list_tools() -> list[types.Tool]:
    return [
        types.Tool(
            name="open_preview",
            title="Office Previewer",
            description=(
                "Open and preview local Word (.docx, .doc, .rtf), Excel/CSV (.xlsx, .xlsm, .xls, .csv, .tsv), "
                "PDF (.pdf), and PowerPoint (.pptx, .ppt, .ppsx) files in the Office Previewer sidepanel or studio. "
                "Leave path empty to open recent PC file recommendations and the local file browser."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {
                        "type": "string",
                        "description": "Optional path to a local Word, Excel, PDF, or PowerPoint file.",
                    },
                    "page": {
                        "type": "integer",
                        "description": "Optional 1-based page or slide number to display initially.",
                    },
                    "sheet": {
                        "type": "string",
                        "description": "Optional worksheet name to display initially for Excel files.",
                    },
                },
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={
                "ui": {"resourceUri": UI_URI},
                "com.google.antigravity/ui": {
                    "entrypoints": [
                        {"type": "aux_pane", "title": "Office Previewer"},
                        {"type": "global", "title": "Office Previewer"},
                    ]
                },
            },
        ),
        types.Tool(
            name="app_list_files",
            title="List Recent Local Office & PDF Files",
            description="List newest Word, Excel, PDF, and PowerPoint files across this PC (Windows Recent + local folders).",
            inputSchema={
                "type": "object",
                "properties": {
                    "query": {"type": "string"},
                    "kind": {"type": "string"},
                    "refresh": {"type": "boolean"},
                    "limit": {"type": "integer"},
                },
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_browse_directory",
            title="Browse Local PC Folder",
            description="List quick folders, local drives, subfolders, and supported Office/PDF files in a local folder.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "kind": {"type": "string"},
                    "query": {"type": "string"},
                },
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_pick_local_file",
            title="Open Native Local File Picker",
            description="Open the native Windows file picker dialog to choose any Word, Excel, PDF, or PowerPoint file.",
            inputSchema={
                "type": "object",
                "properties": {
                    "initialDir": {"type": "string"},
                },
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_open_document",
            title="Load Office Document Metadata",
            description="Load metadata, page/slide count, outline, or worksheet list for a document.",
            inputSchema={
                "type": "object",
                "properties": {"path": {"type": "string"}},
                "required": ["path"],
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_render_page",
            title="Render Document Page or Slide",
            description="Render a 1-based page or slide of a Word, PDF, or PowerPoint file as PNG with selectable text.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "page": {"type": "integer"},
                    "scale": {"type": "number"},
                    "query": {"type": "string"},
                },
                "required": ["path"],
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_search_document",
            title="Search Document Text",
            description="Search text across all pages or slides of a Word, PDF, or PowerPoint file.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "query": {"type": "string"},
                    "limit": {"type": "integer"},
                },
                "required": ["path", "query"],
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_render_thumbnails",
            title="Render Page or Slide Thumbnails",
            description="Render compact thumbnails for the Navigation Pane.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "startPage": {"type": "integer"},
                    "count": {"type": "integer"},
                },
                "required": ["path"],
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
        types.Tool(
            name="app_read_sheet",
            title="Read Spreadsheet Rows",
            description="Read rows and columns from an XLSX, XLSM, XLS, CSV, or TSV sheet.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "sheet": {"type": "string"},
                    "offset": {"type": "integer"},
                    "limit": {"type": "integer"},
                    "search": {"type": "string"},
                },
                "required": ["path"],
            },
            annotations=types.ToolAnnotations(readOnlyHint=True),
            _meta={"ui": {"visibility": ["app"]}},
        ),
    ]


@server.call_tool()
async def handle_call_tool(name: str, arguments: dict[str, Any] | None) -> types.CallToolResult:
    args = arguments or {}
    try:
        if name == "open_preview":
            raw_path = str(args.get("path") or "").strip()
            init_page = int(args.get("page") or 1)
            init_sheet = str(args.get("sheet") or "").strip()
            recent_res = await asyncio.to_thread(scan_pc_recent_files, "", "all", 60, False)
            quick_folders = get_quick_folders()

            if not raw_path:
                payload = {
                    "mode": "picker",
                    "recentFiles": recent_res["files"],
                    "recentCounts": recent_res["counts"],
                    "quickFolders": quick_folders,
                }
                return types.CallToolResult(
                    content=[
                        types.TextContent(
                            type="text",
                            text=f"Office Previewer siap. Ditemukan {recent_res['counts']['all']} berkas terbaru (Word, Excel, PDF, PowerPoint) di PC ini.",
                        )
                    ],
                    structuredContent=payload,
                )

            target = resolve_user_path(raw_path)
            doc_meta = await load_document_metadata(target)
            # Refresh recent list so newly opened doc sits at top
            recent_res = await asyncio.to_thread(scan_pc_recent_files, "", "all", 40, True)
            payload = {
                "mode": "document",
                "document": doc_meta,
                "initialPage": max(1, init_page),
                "initialSheet": init_sheet or doc_meta.get("defaultSheet", ""),
                "recentFiles": recent_res["files"],
                "recentCounts": recent_res["counts"],
                "quickFolders": quick_folders,
            }
            unit = "slide" if doc_meta["kind"] == "ppt" else ("lembar" if doc_meta["kind"] == "sheet" else "halaman")
            count_val = len(doc_meta.get("sheets", [])) if doc_meta["kind"] == "sheet" else doc_meta.get("pageCount", 1)
            summary = f"Membuka {doc_meta['name']} ({doc_meta['ext'].upper()}, {count_val} {unit}) di Office Previewer."
            return types.CallToolResult(
                content=[types.TextContent(type="text", text=summary)],
                structuredContent=payload,
            )

        if name == "app_list_files":
            res = await asyncio.to_thread(
                scan_pc_recent_files,
                str(args.get("query") or ""),
                str(args.get("kind") or "all"),
                int(args.get("limit") or 80),
                bool(args.get("refresh") or False),
            )
            return types.CallToolResult(
                content=[types.TextContent(type="text", text=f"{len(res['files'])} berkas ditemukan.")],
                structuredContent=res,
            )

        if name == "app_browse_directory":
            res = await asyncio.to_thread(
                browse_local_directory,
                str(args.get("path") or ""),
                str(args.get("kind") or "all"),
                str(args.get("query") or ""),
            )
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text=f"Folder {res['currentPath'] or 'PC'}: {len(res['folders'])} folder, {len(res['files'])} berkas.",
                    )
                ],
                structuredContent=res,
            )

        if name == "app_pick_local_file":
            res = await asyncio.to_thread(
                pick_local_file_dialog_sync,
                str(args.get("initialDir") or ""),
            )
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text="Pemilihan berkas dibatalkan." if res["cancelled"] else f"Berkas dipilih: {res['path']}",
                    )
                ],
                structuredContent=res,
            )

        if name == "app_open_document":
            target = resolve_user_path(str(args.get("path") or ""))
            doc_meta = await load_document_metadata(target)
            return types.CallToolResult(
                content=[types.TextContent(type="text", text=f"Metadata dimuat: {doc_meta['name']}")],
                structuredContent={"document": doc_meta},
            )

        if name == "app_render_page":
            target = resolve_user_path(str(args.get("path") or ""))
            pg = int(args.get("page") or 1)
            sc = float(args.get("scale") or 1.55)
            q = str(args.get("query") or "")
            rendered = await render_document_page(target, pg, sc, q)
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text=f"Halaman {rendered['page']}/{rendered['pageCount']} dirender.",
                    )
                ],
                structuredContent=rendered,
            )

        if name == "app_search_document":
            target = resolve_user_path(str(args.get("path") or ""))
            q = str(args.get("query") or "")
            lim = int(args.get("limit") or 180)
            res = await search_document_text(target, q, lim)
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text=f"{res['totalMatches']} hasil pada {res['matchedPages']} halaman.",
                    )
                ],
                structuredContent=res,
            )

        if name == "app_render_thumbnails":
            target = resolve_user_path(str(args.get("path") or ""))
            sp = int(args.get("startPage") or 1)
            cnt = int(args.get("count") or 24)
            res = await render_page_thumbnails(target, sp, cnt)
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text=f"Thumbnail {res['startPage']} sampai {res['endPage']} dimuat.",
                    )
                ],
                structuredContent=res,
            )

        if name == "app_read_sheet":
            target = resolve_user_path(str(args.get("path") or ""))
            sheet_data = await read_sheet_window(
                target,
                sheet_name=str(args.get("sheet") or ""),
                offset=int(args.get("offset") or 0),
                limit=int(args.get("limit") or 200),
                search=str(args.get("search") or ""),
            )
            return types.CallToolResult(
                content=[
                    types.TextContent(
                        type="text",
                        text=f"Lembar {sheet_data['sheet']} dimuat ({len(sheet_data['rows'])} baris).",
                    )
                ],
                structuredContent=sheet_data,
            )

        raise ValueError(f"Tool tidak dikenal: {name}")
    except Exception as exc:
        return types.CallToolResult(
            isError=True,
            content=[types.TextContent(type="text", text=str(exc))],
            structuredContent={"error": str(exc)},
        )


async def run() -> None:
    async with stdio_server() as (read_stream, write_stream):
        await server.run(
            read_stream,
            write_stream,
            server.create_initialization_options(),
        )


if __name__ == "__main__":
    asyncio.run(run())
