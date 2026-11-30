#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unity Addressables Bundle Downloader / Export V7

正式整合版：
- CSV -> catalog -> 在线 catalog.bundle 自动准备。
- catalog 分析后同时生成 CSV（程序快速读取）和 XLSX（人工查看，带列宽/筛选/冻结首行）。
- 下载默认 20 线程；Export 默认 20 个隔离子进程 worker。
- 模糊筛选：sisters/highquality、ch_100021/highquality；/ 是 AND，逗号/分号是 OR。
- 下载前扫描已有 bundle 和历史 manifest，存在则完全跳过网络。
- 下载时每个线程独立实时进度条，不逐文件刷屏。
- 日志统一保存 logs/<session>/；下载目录只放 bundle，Export 目录只放资源。
- Export 支持角色特征 ID / 服饰 ID 分层、原 Assets 路径、按资源 ID 归档三种布局。
- Sprite 导出完整底层 Texture2D，不做 SpriteRect 裁切。
- .atlas.txt -> .atlas；.skel.bytes -> .skel。
- AudioClip/VideoClip/Font/Mesh/Shader/Texture2DArray 等专用导出；PPtr 自动 deref。
- Material / Shader / 无台词的 MonoBehaviour 设置块（*_SkeletonData.asset 等）一律跳过，
  归档只留 Spine 三件套 .skel + .atlas + .png（以及音频与剧本台词附表）。
- 结束后清理无用临时文件。
"""
from __future__ import annotations

import argparse
import atexit
import base64
import csv
import gzip
import hashlib
import importlib
import importlib.util
import io
import json
import lzma
import mmap
import os
import posixpath
import re
import shutil
import struct
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from array import array
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path, PurePosixPath
from typing import Iterable, Sequence
from xml.sax.saxutils import escape as xml_escape

VERSION = "7.11"
CATALOG_BUNDLE_URL = "https://d3mya90gbacu0m.cloudfront.net/prod/StreamingAssets/aa/catalog.bundle"
DEFAULT_BUNDLE_BASE_URL = "https://d3mya90gbacu0m.cloudfront.net/prod/StreamingAssets/aa/WebGL/"
# Audio-only Addressables catalog. It uses the very same WebGL player layout and
# the very same bundle base URL as the main catalog; only the catalog file
# differs. Rows from every catalog are merged into ONE mapping table and tagged
# by the ``catalog`` column so the GUI can keep a single filterable list.
SOUND_CATALOG_BUNDLE_URL = "https://d3mya90gbacu0m.cloudfront.net/prod/StreamingAssets/aa/catalog_sound.bundle"
CATALOG_DEFINITIONS = (
    {"key": "main", "label": "主 Catalog", "bundle_name": "catalog.bundle",
     "json_name": "catalog.json", "default_url": CATALOG_BUNDLE_URL},
    {"key": "sound", "label": "声音 Catalog", "bundle_name": "catalog_sound.bundle",
     "json_name": "catalog_sound.json", "default_url": SOUND_CATALOG_BUNDLE_URL},
)
USER_AGENT = f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AddressablesSmartDownloader/{VERSION}"
DEFAULT_DOWNLOAD_WORKERS = 20
DEFAULT_EXPORT_WORKERS = 20
PREVIEW_MAX = 50
ENTRY_SIZE = 28
ENTRY_STRUCT = struct.Struct("<7i")
CSV_FIELDS = [
    "bundle", "id", "version", "category", "asset_root", "asset_count",
    "confidence", "max_dependency_bundle_count", "dependency_bundles",
    "bundle_internal_id", "bundle_location_index", "catalog", "script",
]
XLSX_WIDTHS = [44, 20, 26, 20, 82, 13, 18, 22, 82, 76, 20, 12, 30]
EXPORT_PIP_REQUIREMENTS = ["UnityPy==1.25.3", "Pillow>=10"]
EXPORT_MANIFEST_FIELDS = ["bundle", "asset_path", "exported_path", "type", "path_id", "mode", "status"]
# The full resource table, plus the "only what this update added" table that is
# rewritten on every Catalog refresh. The added table is a diff against the
# previous full table, so it is regenerated - never archived.
MAPPING_BASENAME = "bundle_id_mapping"
MAPPING_SHEET_NAME = "Bundle Mapping"
ADDED_MAPPING_BASENAME = "bundle_id_mapping_new"
ADDED_MAPPING_SHEET_NAME = "新增资源"
SEARCH_FIELDS = ("id", "category", "version", "asset_root", "bundle_internal_id", "bundle")
ID_LIKE_RE = re.compile(r"(?i)^[a-z][a-z0-9]*[_-]\d+[a-z0-9_-]*$")


def _no_window_kwargs() -> dict:
    """Keep helper subprocesses out of a flashing console window on Windows.

    The GUI runs under ``pythonw.exe``, which owns no console. Any child started
    without ``CREATE_NO_WINDOW`` gets a fresh console allocated for it, so every
    export worker and every pip install pops a black cmd window over the window.
    """
    if os.name != "nt":
        return {}
    return {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0)}


class CatalogFormatError(RuntimeError):
    pass


class DownloadCancelled(Exception):
    """Cooperative cancellation raised by GUI-controlled downloads."""
    pass


class SessionLog:
    def __init__(self, root: Path):
        stamp = time.strftime("%Y%m%d_%H%M%S")
        self.root = root / stamp
        n = 1
        while self.root.exists():
            n += 1
            self.root = root / f"{stamp}_{n:02d}"
        self.root.mkdir(parents=True, exist_ok=True)
        self.app_log = self.root / "app.log"
        self.round_no = 0
        self.lock = threading.Lock()

    def log(self, text: str) -> None:
        with self.lock:
            with self.app_log.open("a", encoding="utf-8") as f:
                f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {text}\n")

    def next_round(self) -> int:
        self.round_no += 1
        return self.round_no

    def download_manifest(self, n: int) -> Path:
        return self.root / f"round_{n:03d}_download_manifest.csv"

    def export_manifest(self, n: int) -> Path:
        return self.root / f"round_{n:03d}_export_manifest.csv"

    def export_failures(self, n: int) -> Path:
        return self.root / f"round_{n:03d}_export_failures.log"

    def export_work(self, n: int) -> Path:
        return self.root / f".export_work_round_{n:03d}"


def clear_screen() -> None:
    if os.name == "nt":
        os.system("cls")
    else:
        print("\033[2J\033[H", end="", flush=True)


def terminal_width() -> int:
    try:
        return max(88, min(136, shutil.get_terminal_size((124, 44)).columns))
    except Exception:
        return 124


def ui_title(text: str, subtitle: str = "") -> None:
    w = terminal_width()
    print("=" * w)
    print(f" {text}")
    if subtitle:
        print(f" {subtitle}")
    print("=" * w)


def ui_section(text: str) -> None:
    print()
    print(f"[ {text} ]")
    print("-" * min(terminal_width(), 112))


def wait_enter(text: str = "按 Enter 继续...") -> None:
    try:
        input(text)
    except EOFError:
        pass


def ask_yes_no(prompt: str, default: bool = True) -> bool:
    suffix = " [Y/n]: " if default else " [y/N]: "
    while True:
        try:
            s = input(prompt + suffix).strip().lower()
        except EOFError:
            return default
        if not s:
            return default
        if s in {"y", "yes", "1", "是", "好", "需要"}:
            return True
        if s in {"n", "no", "0", "否", "不", "不要"}:
            return False
        print("请输入 Y 或 N。")


def human_size(n: int | None) -> str:
    if n is None:
        return "?"
    f = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if f < 1024 or unit == "TB":
            return f"{int(f)}B" if unit == "B" else f"{f:.1f}{unit}"
        f /= 1024
    return str(n)


def safe_piece(value: str, fallback: str) -> str:
    s = (value or "").strip().replace(" ", "_")
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", s)
    s = re.sub(r"_+", "_", s).strip(" ._")
    return s or fallback


def compact_text(value) -> str:
    return re.sub(r"[\s_\-]+", "", str(value or "").casefold())


def truncate(value, width: int) -> str:
    s = str(value or "")
    if len(s) <= width:
        return s
    return s[:max(1, width - 3)] + "..."

def bundle_display_label(row: dict | None, bundle: str = "") -> str:
    """Human readable progress label: the same id / category / version the table shows.

    Download and export both report per bundle; showing the catalog hash there made
    the task list unreadable and inconsistent with the resource table, so every
    progress row is labelled from its own row instead.
    """
    row = row or {}
    parts = [str(row.get(key) or "").strip() for key in ("id", "category", "version")]
    parts = [part for part in parts if part]
    if parts:
        return " · ".join(parts)
    return str(bundle or "").strip()


def unique_paths(paths: Iterable[Path]) -> list[Path]:
    out, seen = [], set()
    for p in paths:
        try:
            rp = p.resolve()
        except Exception:
            rp = p
        key = str(rp).casefold()
        if key not in seen:
            seen.add(key)
            out.append(rp)
    return out


def _unlink_retry(path: Path, attempts: int = 12) -> bool:
    for i in range(attempts):
        try:
            path.unlink(missing_ok=True)
            return True
        except (PermissionError, OSError):
            time.sleep(min(0.02 * (i + 1), 0.20))
    return not path.exists()


def _rmtree_retry(path: Path, attempts: int = 12) -> bool:
    if not path.exists():
        return True
    for i in range(attempts):
        try:
            shutil.rmtree(path)
            return True
        except (PermissionError, OSError):
            time.sleep(min(0.03 * (i + 1), 0.30))
    return not path.exists()


def cleanup_temp(output_dir: Path | None = None, work_dir: Path | None = None, extra_work: Sequence[Path] = ()) -> list[str]:
    removed = []
    for work in extra_work:
        if work and work.exists() and _rmtree_retry(work):
            removed.append(str(work))
    if output_dir and output_dir.exists():
        for part in output_dir.glob("*.part"):
            final = Path(str(part)[:-5])
            try:
                useless = final.exists() or part.stat().st_size == 0
            except OSError:
                useless = False
            # 非空、最终文件不存在的 part 是有效断点，保留。
            if useless and _unlink_retry(part):
                removed.append(str(part))
    if work_dir:
        for p in (work_dir / "catalog.json.tmp", work_dir / "catalog.txt.tmp", work_dir / "bundle_id_mapping.csv.tmp"):
            if p.exists() and _unlink_retry(p):
                removed.append(str(p))
        for p in work_dir.glob(".*.json.*.tmp"):
            if _unlink_retry(p):
                removed.append(str(p))
    return removed


# ---------------------------- Mapping CSV/XLSX ----------------------------

def write_mapping_csv(path: Path, rows: Sequence[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        w.writeheader()
        for row in rows:
            w.writerow({k: row.get(k, "") for k in CSV_FIELDS})
    os.replace(tmp, path)


def _xlsx_col_letter(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _xlsx_cell(ref: str, value) -> str:
    if value is None:
        value = ""
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}" t="n"><v>{value}</v></c>'
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{xml_escape(str(value))}</t></is></c>'


def write_mapping_xlsx(path: Path, rows: Sequence[dict], *, sheet_name: str = MAPPING_SHEET_NAME) -> None:
    """纯标准库写 XLSX：固定列宽、首行冻结、AutoFilter。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    row_count = len(rows) + 1
    last_col = _xlsx_col_letter(len(CSV_FIELDS))
    dimension = f"A1:{last_col}{row_count}"
    cols_xml = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(XLSX_WIDTHS, 1)
    )
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'<dimension ref="{dimension}"/>',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
        '<sheetFormatPr defaultRowHeight="15"/>',
        f'<cols>{cols_xml}</cols><sheetData>',
    ]
    headers = []
    for c, name in enumerate(CSV_FIELDS, 1):
        ref = f"{_xlsx_col_letter(c)}1"
        headers.append(f'<c r="{ref}" s="1" t="inlineStr"><is><t>{xml_escape(name)}</t></is></c>')
    parts.append('<row r="1" ht="22" customHeight="1">' + "".join(headers) + '</row>')
    for r_idx, row in enumerate(rows, 2):
        cells = []
        for c_idx, field in enumerate(CSV_FIELDS, 1):
            cells.append(_xlsx_cell(f"{_xlsx_col_letter(c_idx)}{r_idx}", row.get(field, "")))
        parts.append(f'<row r="{r_idx}">' + "".join(cells) + '</row>')
    parts.extend(['</sheetData>', f'<autoFilter ref="{dimension}"/>', '</worksheet>'])
    sheet_xml = "".join(parts)

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    workbook = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="{xml_escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="10"/><name val="Aptos"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="10"/><name val="Aptos"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    os.replace(tmp, path)


def write_mapping_files(work_dir: Path, rows: Sequence[dict], *, basename: str = MAPPING_BASENAME,
                        sheet_name: str = MAPPING_SHEET_NAME) -> tuple[Path, Path]:
    csv_path = work_dir / f"{basename}.csv"
    xlsx_path = work_dir / f"{basename}.xlsx"
    write_mapping_csv(csv_path, rows)
    write_mapping_xlsx(xlsx_path, rows, sheet_name=sheet_name)
    return csv_path, xlsx_path


def _row_bundle_key(row) -> str:
    """Bundle file name is the only stable identity: one row = one Addressables entry."""
    text = str((row or {}).get("bundle", "") or "").replace("\\", "/").strip()
    return text.rsplit("/", 1)[-1].casefold()


def select_added_rows(previous_rows: Sequence[dict], current_rows: Sequence[dict]) -> list[dict]:
    """Rows whose bundle never appeared in the previous table (this update's additions)."""
    known = {key for key in (_row_bundle_key(r) for r in (previous_rows or ())) if key}
    return [dict(row) for row in (current_rows or ()) if _row_bundle_key(row) not in known]


def summarize_added_rows(rows: Sequence[dict]) -> dict:
    """Counts the GUI reports after an update: bundles, resource ids, characters, categories."""
    bundles, ids, characters = set(), set(), set()
    categories: dict[str, int] = {}
    for row in rows or ():
        key = _row_bundle_key(row)
        if key:
            bundles.add(key)
        asset_id = str(row.get("id", "") or "").strip()
        if asset_id:
            ids.add(asset_id.casefold())
        for match in _SEVEN_DIGIT_RE.finditer(f"{row.get('id', '')} {row.get('asset_root', '')}"):
            characters.add(match.group(0))
        label = str(row.get("category", "") or "").strip() or "(无分类)"
        categories[label] = categories.get(label, 0) + 1
    return {
        "bundles": len(bundles),
        "ids": len(ids),
        "characters": len(characters),
        "categories": categories,
    }


def write_added_mapping_files(work_dir: Path, rows: Sequence[dict]) -> tuple[Path, Path]:
    """Rewrite the 'new in this update' table in place; no history is kept on purpose."""
    return write_mapping_files(
        work_dir, rows, basename=ADDED_MAPPING_BASENAME, sheet_name=ADDED_MAPPING_SHEET_NAME,
    )

# ---------------------------- Source scanning ----------------------------

def _scan_roots() -> list[Path]:
    core_dir = Path(__file__).resolve().parent
    # Also scan the GUI project root when the engine lives inside a core/ subdirectory.
    candidates = (Path.cwd(), core_dir, core_dir.parent, core_dir.parent / "data")
    return unique_paths([p for p in candidates if p.exists()])


def looks_like_mapping_csv(path: Path) -> bool:
    try:
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            header = next(csv.reader(f), [])
        cols = {x.strip().casefold() for x in header}
        return {"bundle", "id", "version", "category"}.issubset(cols)
    except Exception:
        return False


def find_csv_candidates() -> list[Path]:
    out = []
    for root in _scan_roots():
        for name in ("bundle_id_mapping.csv", "bundle_id_mapping_compact.csv"):
            p = root / name
            if p.is_file() and looks_like_mapping_csv(p):
                out.append(p)
        for p in root.glob("*.csv"):
            if p.is_file() and looks_like_mapping_csv(p):
                out.append(p)
    out = unique_paths(out)
    out.sort(key=lambda p: (
        3 if p.name.lower() == "bundle_id_mapping.csv" else 2 if p.name.lower() == "bundle_id_mapping_compact.csv" else 1,
        p.stat().st_mtime if p.exists() else 0,
    ), reverse=True)
    return out


def find_catalog_text_candidates() -> list[Path]:
    out = []
    for root in _scan_roots():
        for pat in ("catalog*.json", "catalog*.txt"):
            out.extend(p for p in root.glob(pat) if p.is_file())
    out = unique_paths(out)
    out.sort(key=lambda p: (
        2 if p.name.lower() == "catalog.json" else 1 if p.name.lower() == "catalog.txt" else 0,
        p.stat().st_mtime if p.exists() else 0,
    ), reverse=True)
    return out


def find_catalog_bundle_candidates() -> list[Path]:
    out = []
    for root in _scan_roots():
        for pat in ("catalog.bundle", "catalog_*.bundle", "catalog-*.bundle"):
            out.extend(p for p in root.glob(pat) if p.is_file())
    out = unique_paths(out)
    out.sort(key=lambda p: p.stat().st_mtime if p.exists() else 0, reverse=True)
    return out


# ---------------------------- HTTP / catalog bundle ----------------------------

def download_file_simple(url: str, dest: Path, *, timeout=60, retries=3, force=True) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and not force:
        return dest
    part = dest.with_name(dest.name + ".part")
    last_error = None
    for attempt in range(1, retries + 1):
        existing = part.stat().st_size if part.exists() else 0
        headers = {"User-Agent": USER_AGENT, "Accept-Encoding": "identity"}
        if existing:
            headers["Range"] = f"bytes={existing}-"
        req = urllib.request.Request(url, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                status = getattr(resp, "status", resp.getcode())
                clen = resp.headers.get("Content-Length")
                remain = int(clen) if clen and clen.isdigit() else None
                if existing and status == 206:
                    mode, done = "ab", existing
                    total = existing + remain if remain is not None else None
                else:
                    mode, done, total = "wb", 0, remain
                last = 0.0
                with part.open(mode) as f:
                    while True:
                        chunk = resp.read(1024 * 1024)
                        if not chunk:
                            break
                        f.write(chunk)
                        done += len(chunk)
                        now = time.monotonic()
                        if now - last > 0.15:
                            pct = f"{done * 100 / total:6.2f}%" if total else ""
                            if sys.stdout is not None:
                                print(f"\rcatalog.bundle {human_size(done)}/{human_size(total)} {pct}".ljust(90), end="", flush=True)
                            last = now
                if sys.stdout is not None:
                    print()
                os.replace(part, dest)
                return dest
        except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, OSError) as e:
            last_error = e
            if attempt < retries:
                time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"下载失败: {url}\n{last_error}")


def _read_cstring(data: bytes, off: int) -> tuple[str, int]:
    end = data.find(b"\x00", off)
    if end < 0:
        raise CatalogFormatError("UnityFS 字符串没有终止符")
    return data[off:end].decode("utf-8", errors="replace"), end + 1


def _align(off: int, alignment: int) -> int:
    return (off + alignment - 1) // alignment * alignment


def _lz4_block_decompress(src: bytes, expected_size: int | None = None) -> bytes:
    out = bytearray()
    i, n = 0, len(src)
    while i < n:
        token = src[i]
        i += 1
        literal_len = token >> 4
        if literal_len == 15:
            while True:
                if i >= n:
                    raise CatalogFormatError("LZ4 literal 长度损坏")
                b = src[i]
                i += 1
                literal_len += b
                if b != 255:
                    break
        if i + literal_len > n:
            raise CatalogFormatError("LZ4 literal 越界")
        out.extend(src[i:i + literal_len])
        i += literal_len
        if i >= n:
            break
        if i + 2 > n:
            raise CatalogFormatError("LZ4 offset 损坏")
        match_offset = src[i] | (src[i + 1] << 8)
        i += 2
        if match_offset <= 0 or match_offset > len(out):
            raise CatalogFormatError("LZ4 offset 非法")
        match_len = token & 0x0F
        if match_len == 15:
            while True:
                if i >= n:
                    raise CatalogFormatError("LZ4 match 长度损坏")
                b = src[i]
                i += 1
                match_len += b
                if b != 255:
                    break
        match_len += 4
        start = len(out) - match_offset
        for _ in range(match_len):
            out.append(out[start])
            start += 1
    if expected_size is not None and len(out) != expected_size:
        raise CatalogFormatError(f"LZ4 长度不符: expected={expected_size}, actual={len(out)}")
    return bytes(out)


def _decompress_unity_block(src: bytes, compression: int, expected_size: int) -> bytes:
    if compression == 0:
        out = src
    elif compression in (2, 3):
        out = _lz4_block_decompress(src, expected_size)
    elif compression == 1:
        errors = []
        for fmt in (lzma.FORMAT_AUTO, lzma.FORMAT_ALONE):
            try:
                out = lzma.decompress(src, format=fmt)
                break
            except Exception as e:
                errors.append(str(e))
        else:
            raise CatalogFormatError("UnityFS LZMA 解压失败: " + " | ".join(errors))
    else:
        raise CatalogFormatError(f"不支持 UnityFS 压缩类型: {compression}")
    if len(out) != expected_size:
        raise CatalogFormatError(f"UnityFS block 长度不符: expected={expected_size}, actual={len(out)}")
    return out


def unpack_unityfs_nodes(data: bytes) -> list[tuple[str, bytes]]:
    if not data.startswith(b"UnityFS\x00"):
        raise CatalogFormatError("不是 UnityFS")
    off = len(b"UnityFS\x00")
    version = struct.unpack_from(">I", data, off)[0]
    off += 4
    _unity_version, off = _read_cstring(data, off)
    _unity_revision, off = _read_cstring(data, off)
    if version < 6:
        raise CatalogFormatError(f"暂不支持 UnityFS version {version}")
    _file_size = struct.unpack_from(">Q", data, off)[0]
    off += 8
    c_info_size = struct.unpack_from(">I", data, off)[0]
    off += 4
    u_info_size = struct.unpack_from(">I", data, off)[0]
    off += 4
    flags = struct.unpack_from(">I", data, off)[0]
    off += 4
    if version >= 7:
        off = _align(off, 16)
    info_at_end = bool(flags & 0x80)
    need_padding = bool(flags & 0x200)
    info_comp = flags & 0x3F
    if info_at_end:
        info_pos, data_pos = len(data) - c_info_size, off
    else:
        info_pos, data_pos = off, off + c_info_size
        if need_padding:
            data_pos = _align(data_pos, 16)
    info = _decompress_unity_block(data[info_pos:info_pos + c_info_size], info_comp, u_info_size)
    p = 16
    block_count = struct.unpack_from(">I", info, p)[0]
    p += 4
    blocks = []
    for _ in range(block_count):
        u_size = struct.unpack_from(">I", info, p)[0]
        c_size = struct.unpack_from(">I", info, p + 4)[0]
        b_flags = struct.unpack_from(">H", info, p + 8)[0]
        p += 10
        blocks.append((u_size, c_size, b_flags & 0x3F))
    node_count = struct.unpack_from(">I", info, p)[0]
    p += 4
    nodes_meta = []
    for _ in range(node_count):
        node_off = struct.unpack_from(">Q", info, p)[0]
        node_size = struct.unpack_from(">Q", info, p + 8)[0]
        node_flags = struct.unpack_from(">I", info, p + 16)[0]
        p += 20
        name, p = _read_cstring(info, p)
        nodes_meta.append((name, node_off, node_size, node_flags))
    stream = bytearray()
    cur = data_pos
    for u_size, c_size, comp in blocks:
        stream.extend(_decompress_unity_block(data[cur:cur + c_size], comp, u_size))
        cur += c_size
    stream_b = bytes(stream)
    nodes = []
    for name, node_off, node_size, _flags in nodes_meta:
        if node_off + node_size <= len(stream_b):
            nodes.append((name, stream_b[node_off:node_off + node_size]))
    if not nodes:
        nodes.append(("unityfs_stream", stream_b))
    return nodes


def _extract_balanced_json(data: bytes, start: int) -> bytes | None:
    depth = 0
    in_string = False
    escaped = False
    for i in range(start, len(data)):
        c = data[i]
        if in_string:
            if escaped:
                escaped = False
            elif c == 0x5C:
                escaped = True
            elif c == 0x22:
                in_string = False
        else:
            if c == 0x22:
                in_string = True
            elif c == 0x7B:
                depth += 1
            elif c == 0x7D:
                depth -= 1
                if depth == 0:
                    return data[start:i + 1]
    return None


def find_catalog_json_blob(data: bytes) -> bytes | None:
    stripped = data.lstrip(b"\xef\xbb\xbf \t\r\n\x00")
    if stripped.startswith(b"{"):
        try:
            obj = json.loads(stripped.decode("utf-8"))
            if isinstance(obj, dict) and "m_InternalIds" in obj:
                return stripped
        except Exception:
            pass
    for pat in (
        re.compile(rb'\{\s*"m_LocatorId"\s*:'),
        re.compile(rb'\{\s*"m_BuildResultHash"\s*:'),
        re.compile(rb'\{\s*"m_InternalIdPrefixes"\s*:'),
    ):
        for m in pat.finditer(data):
            blob = _extract_balanced_json(data, m.start())
            if not blob:
                continue
            try:
                obj = json.loads(blob.decode("utf-8"))
                if isinstance(obj, dict) and "m_InternalIds" in obj:
                    return blob
            except Exception:
                pass
    return None


def extract_catalog_from_bundle(bundle_path: Path, output_path: Path) -> Path:
    data = bundle_path.read_bytes()
    blob = find_catalog_json_blob(data)
    if blob:
        output_path.write_bytes(blob)
        return output_path
    if data.startswith(b"\x1f\x8b"):
        try:
            blob = find_catalog_json_blob(gzip.decompress(data))
            if blob:
                output_path.write_bytes(blob)
                return output_path
        except Exception:
            pass
    if data.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                for name in zf.namelist():
                    blob = find_catalog_json_blob(zf.read(name))
                    if blob:
                        output_path.write_bytes(blob)
                        return output_path
        except Exception:
            pass
    if data.startswith(b"UnityFS\x00"):
        nodes = unpack_unityfs_nodes(data)
        for _name, raw in nodes:
            blob = find_catalog_json_blob(raw)
            if blob:
                output_path.write_bytes(blob)
                return output_path
        blob = find_catalog_json_blob(b"\n".join(raw for _, raw in nodes))
        if blob:
            output_path.write_bytes(blob)
            return output_path
    raise CatalogFormatError("未能从 catalog.bundle 找到 Addressables catalog JSON")


def download_and_extract_catalog(work_dir: Path, url: str, timeout: int, retries: int) -> Path:
    bundle_path = work_dir / "catalog.bundle"
    catalog_path = work_dir / "catalog.json"
    tmp = work_dir / "catalog.json.tmp"
    tmp.unlink(missing_ok=True)
    print(f"下载：{url}")
    download_file_simple(url, bundle_path, timeout=timeout, retries=retries, force=True)
    print("正在提取 catalog...")
    extract_catalog_from_bundle(bundle_path, tmp)
    with tmp.open("r", encoding="utf-8-sig") as f:
        obj = json.load(f)
    if not isinstance(obj, dict) or "m_InternalIds" not in obj:
        tmp.unlink(missing_ok=True)
        raise CatalogFormatError("提取出的 JSON 不是有效 Addressables catalog")
    os.replace(tmp, catalog_path)
    return catalog_path


# ---------------------------- Catalog analysis ----------------------------

def _find_json_value_span(mm: mmap.mmap, key: str) -> tuple[int, int]:
    needle = f'"{key}"'.encode()
    p = mm.find(needle)
    if p < 0:
        raise CatalogFormatError(f"catalog 缺少字段: {key}")
    p += len(needle)
    n = len(mm)
    while p < n and mm[p] in b" \t\r\n":
        p += 1
    if p >= n or mm[p] != ord(":"):
        raise CatalogFormatError(f"catalog 字段格式错误: {key}")
    p += 1
    while p < n and mm[p] in b" \t\r\n":
        p += 1
    start, first = p, mm[p]
    if first == ord('"'):
        p += 1
        escaped = False
        while p < n:
            c = mm[p]
            if escaped:
                escaped = False
            elif c == ord("\\"):
                escaped = True
            elif c == ord('"'):
                return start, p + 1
            p += 1
        raise CatalogFormatError(f"字符串未结束: {key}")
    if first in (ord("["), ord("{")):
        opener = first
        closer = ord("]") if opener == ord("[") else ord("}")
        depth = 0
        in_string = False
        escaped = False
        while p < n:
            c = mm[p]
            if in_string:
                if escaped:
                    escaped = False
                elif c == ord("\\"):
                    escaped = True
                elif c == ord('"'):
                    in_string = False
            else:
                if c == ord('"'):
                    in_string = True
                elif c == opener:
                    depth += 1
                elif c == closer:
                    depth -= 1
                    if depth == 0:
                        return start, p + 1
            p += 1
        raise CatalogFormatError(f"JSON 值未结束: {key}")
    while p < n and mm[p] not in b",}\r\n":
        p += 1
    return start, p


def load_required_catalog_fields(path: Path):
    with path.open("rb") as f:
        with mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as mm:
            vals = {}
            for key in ("m_InternalIdPrefixes", "m_InternalIds", "m_BucketDataString", "m_EntryDataString"):
                a, b = _find_json_value_span(mm, key)
                vals[key] = json.loads(mm[a:b].decode("utf-8"))
    return vals["m_InternalIdPrefixes"], vals["m_InternalIds"], vals["m_BucketDataString"], vals["m_EntryDataString"]


def resolve_internal_id(raw: str, prefixes: Sequence[str]) -> str:
    m = re.match(r"^(\d+)#(.*)$", str(raw), re.S)
    if not m:
        return str(raw).replace("\\", "/")
    idx, suffix = int(m.group(1)), m.group(2)
    if 0 <= idx < len(prefixes):
        return (prefixes[idx] + suffix).replace("\\", "/")
    return str(raw).replace("\\", "/")


def _bundle_filename(raw: str) -> str:
    s = str(raw).replace("\\", "/")
    if "#/" in s:
        s = s.split("#/", 1)[1]
    return s.rsplit("/", 1)[-1]


def _decode_entries(b64: str) -> tuple[bytes, int]:
    data = base64.b64decode(b64, validate=True)
    if len(data) < 4:
        raise CatalogFormatError("EntryData 太短")
    count = struct.unpack_from("<I", data, 0)[0]
    if len(data) != 4 + count * ENTRY_SIZE:
        raise CatalogFormatError("EntryData 大小与 count 不符")
    return data, count


def _decode_buckets(b64: str) -> tuple[bytes, int]:
    data = base64.b64decode(b64, validate=True)
    if len(data) < 4:
        raise CatalogFormatError("BucketData 太短")
    return data, struct.unpack_from("<I", data, 0)[0]


def infer_semantics(asset_paths: Sequence[str]):
    if not asset_paths:
        return "", "", "", "", "no-assets"
    paths = [p.replace("\\", "/") for p in asset_paths]
    dirs = [posixpath.dirname(p) for p in paths]
    try:
        common_dir = posixpath.commonpath(dirs)
    except ValueError:
        common_dir = ""
    base = None
    if common_dir == "Assets/AssetBundles" or common_dir.startswith("Assets/AssetBundles/"):
        base = "Assets/AssetBundles"
    elif common_dir == "Assets" or common_dir.startswith("Assets/"):
        base = "Assets"
    category = version = asset_id = ""
    confidence = "mixed"
    if base:
        rel = common_dir[len(base):].strip("/")
        parts = [x for x in rel.split("/") if x]
        if parts:
            category = parts[0]
        if len(parts) >= 2 and re.search(r"\d", parts[-1]):
            asset_id = parts[-1]
            version = " ".join(parts[1:-1])
            confidence = "folder-id"
        elif len(parts) >= 2:
            version = " ".join(parts[1:])
            confidence = "category-only"
    if not asset_id:
        token_re = re.compile(r"(?i)([a-z][a-z0-9]*[_-]\d{3,})")
        tokens = set()
        for p in paths:
            m = token_re.search(posixpath.basename(p))
            if m:
                tokens.add(m.group(1))
        if len(tokens) == 1:
            asset_id = next(iter(tokens))
            confidence = "filename-id"
    return asset_id, version, category, common_dir, confidence


def _catalog_index(path: Path) -> dict:
    """Decode one catalog into the raw bundle/asset index used by the analyzer."""
    prefixes, internal_ids, bucket_b64, entry_b64 = load_required_catalog_fields(path)
    entry_data, entry_count = _decode_entries(entry_b64)
    bucket_data, bucket_count = _decode_buckets(bucket_b64)
    bundle_loc_to_internal = {}
    for loc in range(entry_count):
        internal_idx = ENTRY_STRUCT.unpack_from(entry_data, 4 + loc * ENTRY_SIZE)[0]
        if 0 <= internal_idx < len(internal_ids):
            raw = internal_ids[internal_idx]
            if isinstance(raw, str) and raw.lower().endswith(".bundle"):
                bundle_loc_to_internal[loc] = internal_idx
    if not bundle_loc_to_internal:
        raise CatalogFormatError("catalog 中没有 .bundle location")
    bundle_set = set(bundle_loc_to_internal)
    owner_by_key = array("i", [-1]) * bucket_count
    dep_count_by_key = array("I", [0]) * bucket_count
    dep_bundle_locs_by_key = {}
    off = 4
    for bucket_idx in range(bucket_count):
        if off + 8 > len(bucket_data):
            raise CatalogFormatError(f"BucketData 在 {bucket_idx} 截断")
        _key_off, location_count = struct.unpack_from("<II", bucket_data, off)
        off += 8
        byte_count = location_count * 4
        if off + byte_count > len(bucket_data):
            raise CatalogFormatError(f"Bucket locations 在 {bucket_idx} 截断")
        owner = -1
        bundle_locs = []
        for j in range(location_count):
            loc = struct.unpack_from("<I", bucket_data, off + j * 4)[0]
            if loc in bundle_set:
                bundle_locs.append(loc)
                if owner < 0:
                    owner = loc
        owner_by_key[bucket_idx] = owner
        dep_count_by_key[bucket_idx] = len(bundle_locs)
        if bundle_locs:
            dep_bundle_locs_by_key[bucket_idx] = tuple(bundle_locs)
        off += byte_count
    assets_by_bundle = defaultdict(set)
    deps_by_bundle = defaultdict(set)
    max_dep_count = defaultdict(int)
    for loc in range(entry_count):
        internal_idx, _provider, dep_key, _dep_hash, _data_idx, _primary_key, _rtype = ENTRY_STRUCT.unpack_from(entry_data, 4 + loc * ENTRY_SIZE)
        if loc in bundle_set or not (0 <= internal_idx < len(internal_ids)) or not (0 <= dep_key < bucket_count):
            continue
        owner = owner_by_key[dep_key]
        if owner < 0:
            continue
        assets_by_bundle[owner].add(internal_idx)
        for dep_loc in dep_bundle_locs_by_key.get(dep_key, ()):
            if dep_loc != owner:
                deps_by_bundle[owner].add(dep_loc)
        max_dep_count[owner] = max(max_dep_count[owner], dep_count_by_key[dep_key])
    bundle_name_by_loc = {loc: _bundle_filename(internal_ids[idx]) for loc, idx in bundle_loc_to_internal.items()}
    return {
        "prefixes": prefixes,
        "internal_ids": internal_ids,
        "entry_data": entry_data,
        "entry_count": entry_count,
        "bundle_loc_to_internal": bundle_loc_to_internal,
        "assets_by_bundle": assets_by_bundle,
        "deps_by_bundle": deps_by_bundle,
        "max_dep_count": max_dep_count,
        "bundle_name_by_loc": bundle_name_by_loc,
    }


def catalog_asset_paths_by_bundle(path: Path) -> dict[str, list[str]]:
    """Map every bundle filename in ``path`` to the asset paths it contains."""
    index = _catalog_index(path)
    internal_ids = index["internal_ids"]
    prefixes = index["prefixes"]
    out = {}
    for bundle_loc, asset_indexes in index["assets_by_bundle"].items():
        name = index["bundle_name_by_loc"].get(bundle_loc)
        if not name:
            continue
        out[name] = [resolve_internal_id(internal_ids[i], prefixes) for i in sorted(asset_indexes)]
    return out


SCRIPT_ASSET_SUFFIXES = (".book.asset", ".chapter.asset")
SCRIPT_VOICE_MAP_FILE = "voice_script_map.csv"
SCRIPT_VOICE_MAP_FIELDS = (
    "voice",
    "book",
    "category",
    "character",
    "in_script",
    "script_voice_count",
    "speaker",
    "line",
    "bundle",
    "path",
)
SCRIPT_VOICE_LINE_FILE = "voice_lines.csv"
# Exported audio keeps its real container: ogg / m4a / wav / mp3 / .audio all occur.
SCRIPT_AUDIO_SUFFIXES = (".ogg", ".m4a", ".wav", ".mp3", ".audio")
SCRIPT_VOICE_LINE_FIELDS = ("voice", "file", "speaker", "line", "book", "note")
_SCRIPT_VOICE_TOKEN_RE = re.compile(r"(?<![0-9a-z])([a-z]{1,4}\d{3}_\d{3}_\d{3,6})(?![0-9])", re.IGNORECASE)
_SCRIPT_CHARA_RE = re.compile(r"(?i)^charascenario(\d{7})")


def catalog_script_bundles(catalog_paths: Sequence[Path]) -> dict[str, list[str]]:
    """Return ``bundle -> script asset paths`` for every catalog script bundle."""
    out: dict[str, list[str]] = {}
    for path in catalog_paths:
        try:
            assets_by_bundle = catalog_asset_paths_by_bundle(Path(path))
        except Exception:
            continue
        for bundle, assets in assets_by_bundle.items():
            hits = [a for a in assets if a.casefold().endswith(SCRIPT_ASSET_SUFFIXES)]
            if hits:
                out.setdefault(bundle, []).extend(hits)
    return out


def script_cache_stamp(catalog_paths: Sequence[Path]) -> str:
    """Return a cache version for script bundles derived from the catalogs themselves.

    Addressables bundle file names are path hashes: an updated build keeps the same
    name while the bytes change.  Keying the script cache by the catalog files
    (size + mtime) makes a refreshed catalog produce a new version and drop stale copies.
    """
    parts = []
    for path in sorted(Path(p) for p in catalog_paths):
        try:
            stat = path.stat()
        except OSError:
            parts.append(f"{path.name}:missing")
            continue
        parts.append(f"{path.name}:{stat.st_size}:{stat.st_mtime_ns}")
    if not parts:
        return "nocatalog"
    return hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()[:12]


def parse_script_bundle(bundle_path: Path) -> dict[str, dict]:
    """Read one script bundle and collect the voice tokens each book references.

    The books are serialized MonoBehaviour grids whose nested row type is not part
    of the bundle's type tree, so the decoded grid lists come back empty.  The raw
    object payload still holds the ordered voice tokens, which is what the audio
    mapping needs, so they are scanned straight from the bytes.
    """
    try:
        import UnityPy
    except Exception as exc:  # pragma: no cover - optional dependency
        raise RuntimeError("解析剧本需要 UnityPy：pip install UnityPy") from exc
    books: dict[str, dict] = {}
    env = UnityPy.load(str(bundle_path))
    for obj in env.objects:
        if obj.type.name != "MonoBehaviour":
            continue
        try:
            tree = obj.read_typetree()
        except Exception:
            continue
        name = str(tree.get("m_Name") or "").strip()
        lowered = name.casefold()
        if lowered.endswith(".book"):
            book = name[:-5]
        elif lowered.endswith(".chapter"):
            book = name[:-8]
        else:
            continue
        if not book:
            continue
        try:
            raw_bytes = bytes(obj.get_raw_data() or b"")
        except Exception:
            raw_bytes = b""
        raw = raw_bytes.decode("utf-8", "ignore")
        entry = books.setdefault(book, {"voices": [], "character": "", "kinds": [], "lines": {}})
        if lowered.endswith(".book"):
            entry["lines"].update(script_voice_lines(raw_bytes, book))
        kind = "book" if lowered.endswith(".book") else "chapter"
        if kind not in entry["kinds"]:
            entry["kinds"].append(kind)
        seen = set(entry["voices"])
        for match in _SCRIPT_VOICE_TOKEN_RE.finditer(raw):
            token = match.group(1).lower()
            if token not in seen:
                seen.add(token)
                entry["voices"].append(token)
        if not entry["character"]:
            chara = _SCRIPT_CHARA_RE.match(book)
            if chara:
                entry["character"] = chara.group(1)
    return books


_SCRIPT_CJK_RE = re.compile(r"[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff01-\uff60]")
_SCRIPT_SPEAKER_RE = re.compile(r"^[^\s\-]{1,24}-[^\s\-]{1,24}$")
_SCRIPT_STRING_LIMIT = 8192
_SCRIPT_TRANSCRIPT_SUFFIXES = (".book.asset", ".chapter.asset", ".book", ".chapter")


def _scan_script_strings(raw_bytes: bytes) -> list[str]:
    """Return the ordered printable strings found inside one script payload.

    The book grid's nested row type is missing from the bundle type tree, so the
    decoded grid lists come back empty.  The payload itself is still a run of
    length-prefixed UTF-8 strings, scanned here with 4-byte resynchronisation so
    one bad length cannot derail the rest of the book.
    """
    data = bytes(raw_bytes or b"")
    out: list[str] = []
    pos = 0
    size = len(data)
    while pos + 4 <= size:
        length = int.from_bytes(data[pos:pos + 4], "little")
        if 0 < length <= _SCRIPT_STRING_LIMIT and pos + 4 + length <= size:
            try:
                value = data[pos + 4:pos + 4 + length].decode("utf-8")
            except UnicodeDecodeError:
                value = None
            if value is not None and all(ord(ch) >= 32 for ch in value):
                out.append(value)
                pos += 4 + length
                pos += (-pos) % 4
                continue
        pos += 4
    return out


def _script_pairs(strings: Sequence[str]) -> list[tuple[str, str, str]]:
    """Pair every voice token with its dialogue line and speaker label.

    The serialized grid is row-major, so a voice token follows its own line and the
    speaker label (``フィオナ-制服``) sits a little earlier.  Looking backwards until
    the previous token keeps one row from bleeding into the next.
    """
    pairs: list[tuple[str, str, str]] = []
    for index, value in enumerate(strings):
        if not _SCRIPT_VOICE_TOKEN_RE.match(value):
            continue
        text = ""
        speaker = ""
        for back in range(index - 1, max(-1, index - 40), -1):
            candidate = strings[back]
            if _SCRIPT_VOICE_TOKEN_RE.match(candidate):
                break
            if not text and _SCRIPT_CJK_RE.search(candidate) and len(candidate) > 1:
                text = candidate
            elif not speaker and _SCRIPT_SPEAKER_RE.match(candidate):
                speaker = candidate
            if text and speaker:
                break
        pairs.append((value, speaker, text))
    return pairs


def script_voice_lines(raw_bytes: bytes, book: str = "") -> dict[str, tuple[str, str]]:
    """Return ``voice -> (speaker, line)`` for one book payload."""
    out: dict[str, tuple[str, str]] = {}
    for voice, speaker, text in _script_pairs(_scan_script_strings(raw_bytes)):
        token = str(voice).strip().lower()
        if token and token not in out:
            out[token] = (speaker, text)
    return out


def script_transcript_text(file_name: str, raw_bytes: bytes, source_name: str = "") -> str:
    """Render one ``.book``/``.chapter`` payload as readable text.

    Voice tokens sit immediately after their dialogue line in the serialized grid,
    so each token is paired with the nearest preceding text string, and with the
    speaker label (``フィオナ-制服``) that precedes it.
    """
    name = str(file_name or "")
    lowered = name.casefold()
    book = name
    for suffix in _SCRIPT_TRANSCRIPT_SUFFIXES:
        if lowered.endswith(suffix):
            book = name[: -len(suffix)]
            break
    strings = _scan_script_strings(raw_bytes)
    lines = [f"# {book}", f"# 来源：{source_name or name}"]
    pairs = _script_pairs(strings)
    lines.append(f"# 语音台词：{len(pairs)} 条 / 原始串 {len(strings)} 个")
    for seq, (voice, speaker, text) in enumerate(pairs, 1):
        lines.append("")
        lines.append(f"[{seq:04d}] {voice}")
        if speaker:
            lines.append(f"       说话人：{speaker}")
        if text:
            lines.append(f"       {text}")
    if not pairs:
        body = [value for value in strings if _SCRIPT_CJK_RE.search(value)]
        lines.append("")
        lines.append(f"# 无语音引用，正文串 {len(body)} 条")
        lines.extend(body[:200])
    lines.append("")
    return "\n".join(lines)


def _script_export_rel(file_name: str, asset_category: str = "") -> PurePosixPath:
    """Return the archive path for one exported script transcript.

    Character books (``CharaScenario<id>``) join that character's own folder so the
    script sits next to the voice clips it describes; every other book is grouped
    under ``Scripts`` by its own name.  No extra nesting is added.
    """
    name = str(file_name or "script")
    lowered = name.casefold()
    kind = "script"
    book = name
    for suffix in _SCRIPT_TRANSCRIPT_SUFFIXES:
        if lowered.endswith(suffix):
            book = name[: -len(suffix)]
            kind = "chapter" if ".chapter" in suffix else "book"
            break
    if not book:
        book = "script"
    chara = _SCRIPT_CHARA_RE.match(book)
    leaf = safe_piece(f"{book}.{kind}.txt", "script.txt")
    if chara:
        char_id = chara.group(1)
        return PurePosixPath(safe_piece(char_id[:-1], "unknown-feature"), safe_piece(char_id, "unknown-costume"), leaf)
    return PurePosixPath("Scripts", leaf)


def _script_object_text(obj, file_name: str, source_name: str = "") -> str:
    """Return the transcript for a ``.book``/``.chapter`` object, else ``""``."""
    lowered = str(file_name or "").casefold()
    if not lowered.endswith(_SCRIPT_TRANSCRIPT_SUFFIXES):
        return ""
    try:
        raw = obj.get_raw_data()
    except Exception:
        return ""
    if isinstance(raw, memoryview):
        raw = raw.tobytes()
    elif not isinstance(raw, (bytes, bytearray)):
        raw = bytes(raw)
    text = script_transcript_text(file_name, raw, source_name)
    return text if (_SCRIPT_VOICE_TOKEN_RE.search(text) or _SCRIPT_CJK_RE.search(text)) else ""


def collect_script_books(bundle_paths: Sequence[Path]) -> dict[str, dict]:
    """Merge the per-bundle script books into one ``book -> info`` mapping."""
    books: dict[str, dict] = {}
    for path in bundle_paths:
        try:
            parsed = parse_script_bundle(Path(path))
        except Exception:
            continue
        for book, info in parsed.items():
            entry = books.setdefault(book, {"voices": [], "character": "", "kinds": [], "lines": {}})
            seen = set(entry["voices"])
            for token in info.get("voices", []):
                if token not in seen:
                    seen.add(token)
                    entry["voices"].append(token)
            if not entry["character"]:
                entry["character"] = info.get("character", "")
            for kind in info.get("kinds", []):
                if kind not in entry["kinds"]:
                    entry["kinds"].append(kind)
            for voice, pair in (info.get("lines") or {}).items():
                entry["lines"].setdefault(voice, pair)
    return books


def voice_script_rows(voice_assets: dict[str, list[str]], script_books: dict[str, dict]) -> list[dict]:
    """Pair every audio clip of a scripted book with the book that references it."""
    rows: list[dict] = []
    for bundle, assets in voice_assets.items():
        for path in assets:
            posix = str(path).replace("\\", "/")
            parts = posix.split("/")
            if len(parts) < 6 or parts[2].casefold() != "sound" or parts[3].casefold() != "voice":
                continue
            if parts[4].casefold() == "importchara":
                char_id = parts[5]
                book = f"CharaScenario{char_id}"
                info = script_books.get(book)
                category = "ImportChara"
            else:
                book = parts[-2]
                info = script_books.get(book)
                category = parts[4]
            if not info or not info.get("voices"):
                continue
            voices = info.get("voices") or []
            token = parts[-1].rsplit(".", 1)[0].lower()
            speaker, line = (info.get("lines") or {}).get(token, ("", ""))
            rows.append({
                "voice": token,
                "book": book,
                "category": category,
                "character": info.get("character", ""),
                "in_script": "1" if token in voices else "0",
                "script_voice_count": len(voices),
                "speaker": speaker,
                "line": line,
                "bundle": bundle,
                "path": posix,
            })
    return rows


def write_voice_script_map(work_dir: Path, rows: Sequence[dict]) -> Path:
    """Write the audio <-> script cross reference next to the mapping table."""
    dest = Path(work_dir) / SCRIPT_VOICE_MAP_FILE
    with dest.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(SCRIPT_VOICE_MAP_FIELDS), extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in SCRIPT_VOICE_MAP_FIELDS})
    return dest


def write_voice_line_tables(export_root: Path, script_books: dict[str, dict], *, index_path: Path | None = None) -> dict[str, int]:
    """Write a dialogue table into every exported voice folder.

    Each folder holding ``.ogg`` clips gets its own ``voice_lines.csv`` listing the
    clips that live there.  Clips without a scripted line (battle / system voice)
    stay in the table with empty dialogue columns so the file never goes missing
    for a folder that plainly has voice in it.

    ``index_path`` additionally collects every folder into one global table with a
    leading ``dir`` column, so the whole mapping can be filtered in one sheet.
    """
    root = Path(export_root)
    if not root.is_dir():
        return {"folders": 0, "rows": 0, "clips": 0, "missing_books": 0}
    lines_by_voice: dict[str, tuple[str, str, str]] = {}
    for book, info in (script_books or {}).items():
        for voice, pair in (info.get("lines") or {}).items():
            speaker, text = pair if isinstance(pair, tuple) else ("", "")
            if voice and text:
                lines_by_voice.setdefault(str(voice).lower(), (speaker, text, book))
    chara_books = {name.casefold() for name in (script_books or {}) if name.casefold().startswith("charascenario")}
    folders = written = clips = missing_books = 0
    index_rows: list[dict] = []
    audio_files = [path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in SCRIPT_AUDIO_SUFFIXES]
    for folder in sorted({path.parent for path in audio_files}):
        rel_dir = folder.relative_to(root)
        char_id = next((part for part in reversed(rel_dir.parts) if part.isdigit() and len(part) == 7), "")
        book_missing = bool(char_id) and f"charascenario{char_id}" not in chara_books
        entries = []
        for clip in sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in SCRIPT_AUDIO_SUFFIXES):
            token = clip.stem.strip().lower()
            if token.endswith("_2"):
                token = token[:-2]
            hit = lines_by_voice.get(token)
            if hit:
                speaker, text, book = hit
                written += 1
                note = f"剧本 {book}"
            else:
                speaker, text, book = "", "", ""
                note = "该角色剧本书未收录" if book_missing else "剧本中无对应台词"
            entries.append({"voice": token, "file": clip.name, "speaker": speaker, "line": text, "book": book, "note": note})
        if not entries:
            continue
        if book_missing:
            missing_books += 1
        dest = folder / SCRIPT_VOICE_LINE_FILE
        with dest.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=list(SCRIPT_VOICE_LINE_FIELDS), extrasaction="ignore")
            writer.writeheader()
            for entry in entries:
                writer.writerow(entry)
        folders += 1
        clips += len(entries)
        rel_posix = folder.relative_to(root).as_posix()
        for entry in entries:
            index_rows.append({"dir": rel_posix, **entry})
    if index_path is not None and index_rows:
        target = Path(index_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        with target.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=["dir", *SCRIPT_VOICE_LINE_FIELDS], extrasaction="ignore")
            writer.writeheader()
            writer.writerows(index_rows)
    return {"folders": folders, "rows": written, "clips": clips, "missing_books": missing_books}


def script_summary_by_bundle(rows: Sequence[dict]) -> dict[str, str]:
    """Condense the cross reference into the ``script`` table column values."""
    stats: dict[str, list] = {}
    for row in rows:
        bundle = str(row.get("bundle") or "")
        book = str(row.get("book") or "")
        matched = 1 if str(row.get("in_script")) == "1" else 0
        entry = stats.setdefault(bundle, [book, 0, 0])
        entry[1] += 1
        entry[2] += matched
    return {bundle: f"{book} {matched}/{total}" for bundle, (book, total, matched) in stats.items()}


def analyze_catalog(path: Path) -> list[dict]:
    index = _catalog_index(path)
    prefixes = index["prefixes"]
    internal_ids = index["internal_ids"]
    entry_data = index["entry_data"]
    entry_count = index["entry_count"]
    bundle_loc_to_internal = index["bundle_loc_to_internal"]
    assets_by_bundle = index["assets_by_bundle"]
    deps_by_bundle = index["deps_by_bundle"]
    max_dep_count = index["max_dep_count"]
    bundle_name_by_loc = index["bundle_name_by_loc"]
    rows = []
    for bundle_loc in sorted(bundle_loc_to_internal):
        internal_idx = bundle_loc_to_internal[bundle_loc]
        raw = internal_ids[internal_idx]
        asset_indexes = sorted(assets_by_bundle.get(bundle_loc, ()))
        asset_paths = [resolve_internal_id(internal_ids[i], prefixes) for i in asset_indexes]
        asset_id, version, category, root, confidence = infer_semantics(asset_paths)
        rows.append({
            "bundle": _bundle_filename(raw),
            "id": asset_id,
            "version": version,
            "category": category,
            "asset_root": root,
            "asset_count": len(asset_paths),
            "confidence": confidence,
            "max_dependency_bundle_count": max_dep_count.get(bundle_loc, 0),
            "dependency_bundles": ";".join(bundle_name_by_loc[x] for x in sorted(deps_by_bundle.get(bundle_loc, ())) if x in bundle_name_by_loc),
            "bundle_internal_id": resolve_internal_id(raw, prefixes),
            "bundle_location_index": bundle_loc,
        })
    return rows


def load_catalog_rows(
    catalog_sources: Sequence[tuple[str, Path]],
    *,
    skip_import_chara: bool = True,
    skip_unmatched_voice: bool = False,
) -> list[dict]:
    """Analyze every catalog and merge the rows into ONE mapping table.

    ``catalog_sources`` is a sequence of ``(catalog_key, json_path)`` pairs, e.g.
    ``[("main", Path("catalog.json")), ("sound", Path("catalog_sound.json"))]``.
    Each row keeps its origin in the ``catalog`` column, so a single CSV stays
    enough to filter, download and export across the main and the audio catalog.
    Character matching runs on the merged rows, so the main catalog decides which
    voice directories count as character voice.
    """
    merged: list[dict] = []
    for key, path in catalog_sources:
        merged.extend(tag_catalog_rows(analyze_catalog(Path(path)), key))
    return filter_catalog_rows(
        merged,
        skip_import_chara=skip_import_chara,
        skip_unmatched_voice=skip_unmatched_voice,
        character_ids=character_id_set(merged),
    )


def read_mapping_csv(path: Path) -> list[dict]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing = {"bundle", "id", "version", "category"} - set(reader.fieldnames or [])
        if missing:
            raise ValueError("CSV 缺少字段: " + ", ".join(sorted(missing)))
        rows = []
        for r in reader:
            item = dict(r)
            for key in CSV_FIELDS:
                item.setdefault(key, "")
            rows.append(item)
        return rows


def maybe_generate_mapping_files(args, rows: Sequence[dict], work_dir: Path) -> None:
    if args.no_csv:
        return
    if args.make_csv:
        generate = True
    else:
        print()
        print("catalog 已分析完成。")
        print("CSV 本身没有列宽属性；本版会同时生成 CSV + XLSX 查看版。")
        print("XLSX 已设置列宽、筛选、冻结首行，便于人工检查。")
        generate = ask_yes_no("是否生成/更新映射表？", default=True)
    if generate:
        csv_path, xlsx_path = write_mapping_files(work_dir, rows)
        print(f"CSV : {csv_path}")
        print(f"XLSX: {xlsx_path}")
        print("下次启动可直接读取 CSV，加快筛选。")


def prepare_mapping(args, work_dir: Path, session: SessionLog):
    csvs = find_csv_candidates()
    catalogs = find_catalog_text_candidates()
    bundles = find_catalog_bundle_candidates()
    clear_screen()
    ui_title("前置准备", f"下载线程 {args.workers} | Export线程 {args.export_workers} | 日志 {session.root}")
    ui_section("本地检查")
    print(f"CSV     : {csvs[0] if csvs else '未找到'}")
    if catalogs:
        print(f"catalog : {catalogs[0]}")
    elif bundles:
        print(f"catalog : {bundles[0]} (bundle)")
    else:
        print("catalog : 未找到")
    if args.csv:
        p = Path(args.csv).expanduser().resolve()
        session.log(f"use explicit csv: {p}")
        return read_mapping_csv(p), f"CSV / {p.name}"
    if args.catalog:
        p = Path(args.catalog).expanduser().resolve()
        if p.suffix.lower() == ".bundle":
            out = work_dir / "catalog.json"
            extract_catalog_from_bundle(p, out)
            p = out
        print(f"\n分析指定 catalog: {p}")
        rows = analyze_catalog(p)
        maybe_generate_mapping_files(args, rows, work_dir)
        return rows, f"catalog / {p.name}"
    have_catalog = bool(catalogs or bundles)
    update = False
    if have_catalog:
        if args.update_catalog:
            update = True
        elif not args.no_update_prompt:
            print()
            update = ask_yes_no("检测到本地 catalog，是否先下载最新 catalog.bundle 更新？", default=False)
    if update:
        clear_screen()
        ui_title("更新 catalog")
        p = download_and_extract_catalog(work_dir, args.catalog_bundle_url, args.timeout, args.retries)
        print("分析更新后的 catalog...")
        rows = analyze_catalog(p)
        maybe_generate_mapping_files(args, rows, work_dir)
        return rows, "catalog / updated"
    if csvs:
        p = csvs[0]
        session.log(f"use csv: {p}")
        return read_mapping_csv(p), f"CSV / {p.name}"
    if catalogs:
        p = catalogs[0]
        print(f"\n没有 CSV，分析本地 catalog: {p}")
        rows = analyze_catalog(p)
        maybe_generate_mapping_files(args, rows, work_dir)
        return rows, f"catalog / {p.name}"
    if bundles:
        p = bundles[0]
        out = work_dir / "catalog.json"
        print(f"\n从本地 catalog.bundle 提取: {p}")
        extract_catalog_from_bundle(p, out)
        rows = analyze_catalog(out)
        maybe_generate_mapping_files(args, rows, work_dir)
        return rows, "catalog / local bundle"
    clear_screen()
    ui_title("获取 catalog", "本地没有 CSV / catalog，将自动下载")
    p = download_and_extract_catalog(work_dir, args.catalog_bundle_url, args.timeout, args.retries)
    rows = analyze_catalog(p)
    maybe_generate_mapping_files(args, rows, work_dir)
    return rows, "catalog / downloaded"

# ---------------------------- Fuzzy query / dependencies ----------------------------

def parse_query_groups(text: str) -> list[list[str]]:
    groups = []
    for group in re.split(r"[,;]+", str(text or "")):
        tokens = [x.strip() for x in group.split("/") if x.strip()]
        if tokens:
            groups.append(tokens)
    return groups


def token_matches_row(row: dict, token: str) -> bool:
    raw = token.strip()
    low = raw.casefold()
    if low.startswith("id:"):
        return compact_text(row.get("id", "")) == compact_text(raw.split(":", 1)[1])
    if raw.startswith("="):
        return compact_text(row.get("id", "")) == compact_text(raw[1:])
    if low.startswith(("key:", "path:", "type:")):
        raw = raw.split(":", 1)[1]
    needle = compact_text(raw)
    if not needle:
        return True
    return any(needle in compact_text(row.get(field, "")) for field in SEARCH_FIELDS)


def fuzzy_filter_rows(rows: Sequence[dict], query: str) -> list[dict]:
    groups = parse_query_groups(query)
    if not groups:
        return []
    out, seen = [], set()
    for row in rows:
        if not any(all(token_matches_row(row, t) for t in group) for group in groups):
            continue
        bundle = str(row.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
        if not bundle:
            continue
        key = bundle.casefold()
        if key in seen:
            continue
        seen.add(key)
        out.append(dict(row))
    out.sort(key=lambda r: (
        compact_text(r.get("category", "")), compact_text(r.get("id", "")),
        compact_text(r.get("version", "")), compact_text(r.get("bundle", "")),
    ))
    return out


def _parse_dependency_bundles(row: dict) -> list[str]:
    raw = str(row.get("dependency_bundles", "") or "")
    return [x.strip().replace("\\", "/").rsplit("/", 1)[-1] for x in raw.split(";") if x.strip()]


def expand_with_dependencies(direct: Sequence[dict], all_rows: Sequence[dict]):
    row_by_bundle = {
        str(r.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold(): dict(r)
        for r in all_rows if str(r.get("bundle", "")).strip()
    }
    selected, queue = {}, []
    for r in direct:
        item = dict(r)
        item["_selected_reason"] = "query"
        b = str(item.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
        if b:
            selected[b.casefold()] = item
            queue.append(item)
    unresolved, unresolved_seen = [], set()
    pos = 0
    while pos < len(queue):
        row = queue[pos]
        pos += 1
        for dep in _parse_dependency_bundles(row):
            key = dep.casefold()
            if key in selected:
                continue
            dep_row = row_by_bundle.get(key)
            if dep_row is None:
                if key not in unresolved_seen:
                    unresolved_seen.add(key)
                    unresolved.append(dep)
                continue
            dep_row["_selected_reason"] = "dependency"
            selected[key] = dep_row
            queue.append(dep_row)
    result = list(selected.values())
    result.sort(key=lambda r: (
        0 if r.get("_selected_reason") == "query" else 1,
        compact_text(r.get("category", "")), compact_text(r.get("id", "")),
        compact_text(r.get("version", "")), compact_text(r.get("bundle", "")),
    ))
    return result, unresolved


def build_local_names(rows: Sequence[dict]) -> list[str]:
    names, used = [], set()
    for r in rows:
        bundle = str(r.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
        if r.get("_selected_reason") == "dependency" or not str(r.get("id", "")).strip():
            name = f"dependency_{safe_piece(Path(bundle).stem, 'bundle')}.bundle"
        else:
            rid = safe_piece(str(r.get("id", "")), "unknown-id")
            cat = safe_piece(str(r.get("category", "")), "unknown-category")
            ver = safe_piece(str(r.get("version", "")), "unknown-version")
            name = f"{rid}_{cat}_{ver}.bundle"
        if name.casefold() in used:
            short = hashlib.sha1(bundle.encode("utf-8")).hexdigest()[:8]
            stem = name[:-7] if name.lower().endswith(".bundle") else name
            name = f"{stem}__{short}.bundle"
        used.add(name.casefold())
        names.append(name)
    return names


def print_query_help() -> None:
    print("示例：")
    print("  ch_100021                  编号相关全部 bundle")
    print("  ch_100021/highquality      该编号中只取 HighQuality")
    print("  sisters/highquality        Sisters 下所有 HighQuality")
    print("  still/highquality          Still 下所有 HighQuality")
    print("  sisters/highquality,still/highquality")
    print("                              两组结果取并集")
    print()
    print('规则： "/" = AND    "," / ";" = OR    id:xxx = 精确 ID')
    print("普通词为模糊包含，并忽略大小写、空格、下划线和连字符差异。")


def print_preview(query: str, direct: Sequence[dict], matches: Sequence[dict], unresolved: Sequence[str], already_count: int) -> None:
    clear_screen()
    ui_title("下载预览", f"筛选：{query}")
    print(f"直接命中       : {len(direct):,}")
    print(f"自动依赖       : {len(matches) - len(direct):,}")
    print(f"本地已存在     : {already_count:,}")
    print(f"预计网络下载   : {max(0, len(matches) - already_count):,}")
    if unresolved:
        print(f"未解析依赖     : {len(unresolved):,}")
    ui_section(f"关键清单（最多 {PREVIEW_MAX} 行，仅显示直接匹配资源）")
    shown = min(len(direct), PREVIEW_MAX)
    print(f"{'#':>3}  {'编号':<20}  {'完整路径':<70}  类型")
    print("-" * min(terminal_width(), 132))
    for i, row in enumerate(direct[:shown], 1):
        typ = " / ".join(x for x in (str(row.get("category", "")).strip(), str(row.get("version", "")).strip()) if x)
        print(f"{i:>3}  {truncate(row.get('id', ''), 20):<20}  {truncate(row.get('asset_root', ''), 70):<70}  {truncate(typ, 30)}")
    if len(direct) > shown:
        print(f"\n... 另有 {len(direct) - shown:,} 条直接匹配未显示。")


# ---------------------------- Existing bundle preflight ----------------------------

def load_historical_bundle_index(output_dir: Path, logs_root: Path) -> dict[str, Path]:
    index = {}
    if output_dir.exists():
        for p in output_dir.glob("*.bundle"):
            try:
                if p.is_file() and p.stat().st_size > 0:
                    index[p.name.casefold()] = p
            except OSError:
                pass
    manifests = []
    old = output_dir / "download_manifest.csv"
    if old.is_file():
        manifests.append(old)
    if logs_root.exists():
        manifests.extend(logs_root.rglob("*download_manifest*.csv"))
    for mf in manifests:
        try:
            with mf.open("r", encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    original = str(r.get("original_bundle", "") or "").replace("\\", "/").rsplit("/", 1)[-1]
                    local = str(r.get("local_file", "") or "")
                    if not original or not local:
                        continue
                    p = output_dir / local
                    if p.is_file() and p.stat().st_size > 0:
                        index[original.casefold()] = p
        except Exception:
            continue
    return index


def preflight_existing(rows: Sequence[dict], names: Sequence[str], output_dir: Path, logs_root: Path, base_url: str) -> tuple[list[dict], list[tuple[dict, str]]]:
    output_dir.mkdir(parents=True, exist_ok=True)
    index = load_historical_bundle_index(output_dir, logs_root)
    existing_records, need_network = [], []
    for row, desired_name in zip(rows, names):
        bundle = str(row.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
        dest = output_dir / desired_name
        found = None
        try:
            if dest.is_file() and dest.stat().st_size > 0:
                found = dest
        except OSError:
            pass
        if found is None:
            found = index.get(bundle.casefold())
        if found is None:
            hash_named = output_dir / bundle
            try:
                if hash_named.is_file() and hash_named.stat().st_size > 0:
                    found = hash_named
            except OSError:
                pass
        if found is not None:
            if found != dest and not dest.exists():
                try:
                    found.replace(dest)
                    found = dest
                except OSError:
                    pass
            existing_records.append({
                "id": row.get("id", ""), "category": row.get("category", ""), "version": row.get("version", ""),
                "selected_reason": row.get("_selected_reason", "query"), "original_bundle": bundle,
                "url": urllib.parse.urljoin(base_url.rstrip("/") + "/", urllib.parse.quote(bundle, safe="")),
                "local_file": found.name, "status": "exists",
            })
        else:
            need_network.append((dict(row), desired_name))
    return existing_records, need_network


# ---------------------------- Live download UI ----------------------------

class DownloadLiveUI:
    def __init__(self, total_network: int, skipped_local: int, workers: int):
        self.total = total_network
        self.skipped_local = skipped_local
        self.workers = workers
        self.lock = threading.Lock()
        self.states = {i: {"name": "", "done": 0, "total": None, "start_done": 0, "start_time": 0.0, "status": "idle"} for i in range(1, workers + 1)}
        self.completed = 0
        self.failed = 0
        self.stop_event = threading.Event()
        self.renderer = threading.Thread(target=self._render_loop, daemon=True)

    @staticmethod
    def slot() -> int:
        m = re.search(r"_(\d+)$", threading.current_thread().name)
        return (int(m.group(1)) + 1) if m else 1

    def start(self):
        self.renderer.start()

    def begin_file(self, slot: int, name: str, done=0, total=None, label: str = ""):
        with self.lock:
            self.states[slot] = {"name": label or name, "done": done, "total": total, "start_done": done, "start_time": time.monotonic(), "status": "active"}

    def update(self, slot: int, done: int, total):
        with self.lock:
            st = self.states[slot]
            st["done"] = done
            st["total"] = total

    def finish(self, slot: int, success: bool):
        with self.lock:
            self.states[slot]["status"] = "done" if success else "failed"
            if success:
                self.completed += 1
            else:
                self.failed += 1

    def stop(self):
        self.stop_event.set()
        self.renderer.join(timeout=2)
        self.render()
        print()

    def _render_loop(self):
        while not self.stop_event.is_set():
            self.render()
            self.stop_event.wait(0.12)

    def render(self):
        with self.lock:
            states = {k: dict(v) for k, v in self.states.items()}
            completed, failed = self.completed, self.failed
        clear_screen()
        ui_title("Bundle 下载", f"网络任务 {self.total:,} | 本地跳过 {self.skipped_local:,} | 下载线程 {self.workers}")
        print(f"完成 {completed:,}/{self.total:,}  | 失败 {failed:,}  | 本地已存在 {self.skipped_local:,}")
        print()
        bar_w = 22
        for slot in range(1, self.workers + 1):
            st = states[slot]
            name = truncate(st["name"] or "空闲", 42)
            done, total, status = int(st["done"] or 0), st["total"], st["status"]
            if total and total > 0:
                pct = max(0.0, min(100.0, done * 100.0 / total))
                filled = int(bar_w * pct / 100)
                bar = "█" * filled + "░" * (bar_w - filled)
                pct_text = f"{pct:6.2f}%"
                bytes_text = f"{human_size(done)}/{human_size(total)}"
            else:
                bar, pct_text, bytes_text = "░" * bar_w, "   --  ", human_size(done)
            if st["start_time"]:
                elapsed = max(0.001, time.monotonic() - st["start_time"])
                speed = max(0, done - int(st["start_done"] or 0)) / elapsed
            else:
                speed = 0
            label = {"idle": "空闲", "active": "下载", "done": "完成", "failed": "失败"}.get(status, status)
            print(f"T{slot:02d} {label:<4} [{bar}] {pct_text} {bytes_text:>17} {human_size(int(speed)):>8}/s  {name}")


def download_bundle_job(row: dict, local_name: str, output_dir: Path, base_url: str, ui: DownloadLiveUI, session: SessionLog, *, timeout: int, retries: int, force: bool) -> dict:
    bundle = str(row.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
    url = urllib.parse.urljoin(base_url.rstrip("/") + "/", urllib.parse.quote(bundle, safe=""))
    dest = output_dir / local_name
    part = dest.with_name(dest.name + ".part")
    slot = ui.slot()
    record = {
        "id": row.get("id", ""), "category": row.get("category", ""), "version": row.get("version", ""),
        "selected_reason": row.get("_selected_reason", "query"), "original_bundle": bundle,
        "url": url, "local_file": local_name, "status": "",
    }
    if force:
        dest.unlink(missing_ok=True)
    last_error = None
    label = bundle_display_label(row, bundle)
    for attempt in range(1, retries + 1):
        existing = part.stat().st_size if part.exists() else 0
        ui.begin_file(slot, local_name, existing, None, label=label)
        headers = {"User-Agent": USER_AGENT, "Accept-Encoding": "identity"}
        if existing:
            headers["Range"] = f"bytes={existing}-"
        try:
            if hasattr(ui, "check_cancel"):
                ui.check_cancel()
            with urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=timeout) as resp:
                status = getattr(resp, "status", resp.getcode())
                clen = resp.headers.get("Content-Length")
                remain = int(clen) if clen and clen.isdigit() else None
                if existing and status == 206:
                    mode, done = "ab", existing
                    total = existing + remain if remain is not None else None
                else:
                    mode, done, total = "wb", 0, remain
                ui.begin_file(slot, local_name, done, total)
                with part.open(mode) as f:
                    while True:
                        if hasattr(ui, "check_cancel"):
                            ui.check_cancel()
                        chunk = resp.read(1024 * 1024)
                        if not chunk:
                            break
                        f.write(chunk)
                        done += len(chunk)
                        ui.update(slot, done, total)
                os.replace(part, dest)
                size = dest.stat().st_size
                ui.update(slot, size, size)
                ui.finish(slot, True)
                record["status"] = "downloaded"
                session.log(f"download ok: {bundle} -> {local_name}")
                return record
        except DownloadCancelled:
            # If cancellation raced with the final read, promote a complete .part file.
            try:
                expected_size = locals().get("total")
                if expected_size and part.is_file() and part.stat().st_size >= int(expected_size):
                    os.replace(part, dest)
                    record["status"] = "downloaded"
                    ui.finish(slot, True)
                    session.log(f"download completed at cancellation boundary: {bundle} -> {local_name}")
                    return record
            except (OSError, TypeError, ValueError):
                pass
            ui.finish(slot, False)
            record["status"] = "cancelled"
            session.log(f"download cancelled: {bundle}; partial data retained when available")
            return record
        except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, OSError) as e:
            last_error = e
            session.log(f"download attempt {attempt} failed: {bundle}: {e}")
            if attempt < retries:
                time.sleep(min(2 ** attempt, 8))
    ui.finish(slot, False)
    record["status"] = f"failed: {last_error}"
    session.log(f"download failed: {bundle}: {last_error}")
    return record


def write_download_manifest(path: Path, records: Sequence[dict]) -> None:
    fields = ["id", "category", "version", "selected_reason", "original_bundle", "url", "local_file", "status"]
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(records)

# ---------------------------- Export dependencies / object helpers ----------------------------

def export_dependency_status():
    problems = []
    for module, display in (("UnityPy", "UnityPy"), ("PIL", "Pillow")):
        if importlib.util.find_spec(module) is None:
            problems.append(display + "(未安装)")
            continue
        try:
            importlib.import_module(module)
        except Exception as e:
            problems.append(f"{display}(导入失败: {type(e).__name__})")
    return not problems, problems


def ensure_export_dependencies(allow_install=True) -> bool:
    ok, problems = export_dependency_status()
    if ok:
        return True
    print("缺少 Export 依赖: " + ", ".join(problems))
    if not allow_install:
        return False
    if not ask_yes_no("是否自动安装 " + " ".join(EXPORT_PIP_REQUIREMENTS) + "？", default=True):
        return False
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", *EXPORT_PIP_REQUIREMENTS], **_no_window_kwargs())
    except Exception as e:
        print(f"安装失败: {e}")
        return False
    importlib.invalidate_caches()
    return export_dependency_status()[0]


def _safe_container_relative_path(path: str) -> PurePosixPath:
    raw = str(path).replace("\\", "/").strip()
    m = re.search(r"(?i)(?:^|/)(Assets/.*)$", raw)
    if m:
        # Container paths often prepend package/bundle labels before Assets/.
        # Preserve meaningful prefixed family folders (ch_/sd_/tf_/st_) or the
        # seven-digit costume ID while dropping arbitrary wrapper directories.
        prefix = raw[:m.start()].strip("/")
        prefix_parts = [x for x in prefix.split("/") if x]
        family = ""
        for candidate in reversed(prefix_parts):
            if (re.fullmatch(r"(?i)(?:ch|sd|tf|st)[_-].+", candidate)
                    or re.fullmatch(r"\d{7}", candidate)):
                family = candidate
                break
        raw = (family + "/" if family else "") + m.group(1)
    else:
        raw = raw.lstrip("/")
    parts = []
    for part in PurePosixPath(raw).parts:
        if part in ("", "."):
            continue
        if part == "..":
            raise ValueError("不安全路径")
        parts.append(re.sub(r'[<>:"|?*\x00-\x1f]', "_", part))
    if not parts:
        raise ValueError("空资源路径")
    return PurePosixPath(*parts)


def _image_output_relative_path(rel: PurePosixPath) -> PurePosixPath:
    stem, _ = posixpath.splitext(rel.name)
    return rel.with_name(stem + ".png")


def _replace_last_extension(rel: PurePosixPath, ext: str) -> PurePosixPath:
    stem, _ = posixpath.splitext(rel.name)
    if ext and not ext.startswith("."):
        ext = "." + ext
    return rel.with_name(stem + ext)


def _textasset_output_relative_path(rel: PurePosixPath) -> PurePosixPath:
    low = rel.name.lower()
    if low.endswith(".atlas.txt"):
        return rel.with_name(rel.name[:-4])
    if low.endswith(".skel.bytes"):
        return rel.with_name(rel.name[:-6])
    return rel


def _textasset_bytes(data) -> bytes:
    script = getattr(data, "m_Script", None)
    if script is None:
        script = getattr(data, "script", b"")
    if isinstance(script, str):
        return script.encode("utf-8", "surrogateescape")
    if isinstance(script, memoryview):
        return script.tobytes()
    if isinstance(script, bytearray):
        return bytes(script)
    if isinstance(script, bytes):
        return script
    try:
        return bytes(script)
    except Exception:
        return str(script).encode("utf-8", "surrogateescape")


def _resolve_object_reader(obj):
    if obj is None:
        raise ValueError("对象为空")
    if hasattr(obj, "get_raw_data") and hasattr(obj, "parse_as_object"):
        return obj
    deref = getattr(obj, "deref", None)
    if callable(deref):
        return deref()
    return obj


def _object_reader_key(obj):
    try:
        reader = _resolve_object_reader(obj)
        return (id(getattr(reader, "assets_file", None)), int(getattr(reader, "path_id", 0) or 0))
    except Exception:
        return (id(getattr(obj, "assets_file", None)), int(getattr(obj, "path_id", 0) or 0))


def _pptr_valid(ptr) -> bool:
    if ptr is None:
        return False
    try:
        return int(getattr(ptr, "path_id", getattr(ptr, "m_PathID", 0)) or 0) != 0
    except Exception:
        return False


def _sprite_render_data(sprite):
    try:
        atlas_ptr = getattr(sprite, "m_SpriteAtlas", None)
        if _pptr_valid(atlas_ptr):
            atlas = atlas_ptr.deref_parse_as_object() if hasattr(atlas_ptr, "deref_parse_as_object") else atlas_ptr.deref().parse_as_object()
            key = getattr(sprite, "m_RenderDataKey", None)
            for pair in getattr(atlas, "m_RenderDataMap", []) or []:
                try:
                    k, value = pair
                    if k == key:
                        return value
                except Exception:
                    pass
    except Exception:
        pass
    return getattr(sprite, "m_RD", None)


def _full_image_from_sprite(sprite):
    rd = _sprite_render_data(sprite)
    if rd is None:
        raise ValueError("Sprite 没有 RenderData")
    texture_ptr = getattr(rd, "texture", None)
    if not _pptr_valid(texture_ptr):
        raise ValueError("Sprite 没有 Texture2D")
    texture = texture_ptr.deref().parse_as_object()
    image = texture.image  # 完整 Texture2D；不要调用 sprite.image（会 crop）。
    alpha_ptr = getattr(rd, "alphaTexture", None)
    if _pptr_valid(alpha_ptr):
        try:
            alpha = alpha_ptr.deref().parse_as_object().image
            if alpha.size == image.size:
                rgba = image.convert("RGBA")
                rgba.putalpha(alpha.split()[0])
                image = rgba
        except Exception:
            pass
    return image


def _detect_payload_extension(data: bytes, *, audio=False, video=False) -> str:
    head = memoryview(data)[:16]
    if bytes(head[:4]) == b"OggS":
        return ".ogg" if audio else ".ogv"
    if bytes(head[:4]) == b"RIFF":
        if len(head) >= 12 and bytes(head[8:12]) == b"AVI ":
            return ".avi"
        return ".wav" if audio else ".riff"
    if len(head) >= 8 and bytes(head[4:8]) == b"ftyp":
        return ".m4a" if audio else ".mp4"
    if bytes(head[:4]) == b"\x1aE\xdf\xa3":
        return ".webm"
    if bytes(head[:3]) == b"ID3" or (len(head) >= 2 and head[0] == 0xFF and (head[1] & 0xE0) == 0xE0):
        return ".mp3"
    return ".audio" if audio else ".video" if video else ".bin"


def _resource_payload(data) -> bytes | None:
    # 先取内嵌数据。
    for attr in ("m_AudioData", "m_VideoData", "m_Data"):
        value = getattr(data, attr, None)
        if value:
            try:
                raw = bytes(value)
                if raw:
                    return raw
            except Exception:
                pass

    # 再处理 .resource/.resS 等外部数据，避免 AudioClip/VideoClip 漏导。
    resources = []
    for attr in ("m_Resource", "m_ExternalResource", "m_ExternalResources"):
        value = getattr(data, attr, None)
        if not value:
            continue
        if isinstance(value, (list, tuple)):
            resources.extend(value)
        else:
            resources.append(value)

    reader = getattr(data, "object_reader", None)
    assets_file = getattr(reader, "assets_file", None)
    if assets_file is None:
        return None

    try:
        from UnityPy.helpers.ResourceReader import get_resource_data
    except Exception:
        return None

    for resource in resources:
        source = getattr(resource, "m_Source", getattr(resource, "source", ""))
        offset = getattr(resource, "m_Offset", getattr(resource, "offset", 0))
        size = getattr(resource, "m_Size", getattr(resource, "size", 0))
        if not source or not size:
            continue
        try:
            raw = get_resource_data(source, assets_file, int(offset), int(size))
            if raw:
                return bytes(raw)
        except Exception:
            continue
    return None


def _safe_peek_name(obj, fallback: str) -> str:
    try:
        name = obj.peek_name()
        if name:
            return safe_piece(str(name), fallback)
    except Exception:
        pass
    return safe_piece(fallback, "unnamed")


def _synthetic_asset_path(obj, asset_root: str) -> str:
    typ = getattr(getattr(obj, "type", None), "name", "Unknown")
    path_id = int(getattr(obj, "path_id", 0) or 0)
    name = _safe_peek_name(obj, f"{typ}_{path_id}")
    ext = {
        "Texture2D": ".png", "Sprite": ".png", "TextAsset": ".txt",
        "AudioClip": ".audio", "VideoClip": ".video", "MovieTexture": ".video",
        "Font": ".font", "Mesh": ".mesh", "Shader": ".shader",
        "Texture2DArray": ".png", "Material": ".mat", "AnimationClip": ".anim",
        "AnimatorController": ".controller", "RuntimeAnimatorController": ".controller",
        "Avatar": ".avatar", "MonoBehaviour": ".asset", "SpriteAtlas": ".spriteatlas",
        "Cubemap": ".cubemap",
    }.get(typ, ".asset")
    if not posixpath.splitext(name)[1]:
        name += ext
    root = str(asset_root or "").replace("\\", "/").rstrip("/")
    return (root + "/" + name) if root else f"Assets/__uncontainered__/{typ}/{name}"


UNCONTAINERED_CONTENT_TYPES = {
    "Texture2D", "Sprite", "TextAsset", "AudioClip", "VideoClip", "MovieTexture",
    "Font", "Mesh", "Shader", "Texture2DArray", "Material", "AnimationClip",
    "AnimatorController", "RuntimeAnimatorController", "Avatar", "MonoBehaviour",
    "SpriteAtlas", "Cubemap", "ComputeShader", "AudioMixer", "AudioMixerGroup",
    "AudioMixerSnapshot", "RenderTexture", "TerrainData", "AssetBundleManifest",
}

# Unity-side plumbing that no Spine viewer ever opens. Materials and shaders are
# pure renderer setup for the Unity runtime; the MonoBehaviour blobs beside a
# skeleton (``*_SkeletonData.asset`` / ``*_Atlas.asset``) are ScriptableObject
# settings that a Spine viewer never reads either. A clean archive therefore
# keeps just the three Spine files: ``.skel`` + ``.atlas`` + ``.png``.
SKIPPED_EXPORT_TYPES = {"Material", "Shader", "ScriptableObject", "AnimatorController", "RuntimeAnimatorController", "ComputeShader"}
_CLEAN_SKIP_MODE = "skipped-not-spine"
_SMALL_THUMB_SKIP_MODE = "skipped-small-thumbnail"


_QUALITY_TOKEN_RE = re.compile(r"(?i)(?<![a-z0-9])(?P<label>high[\s_-]*quality|low[\s_-]*quality)(?![a-z0-9])")
_SPINE_PREFIX_RE = re.compile(r"(?i)^(?:sd|tf|st)[_-][a-z0-9][a-z0-9_-]*$")
_CH_SPINE_PREFIX_RE = re.compile(r"(?i)^ch[_-][a-z0-9][a-z0-9_-]*$")
_QUALITY_SUFFIX_RE = re.compile(r"(?i)(?:[_-]+(?:high[\s_-]*quality|low[\s_-]*quality|hq|lq)[_-]*)+$")
_SPINE_FILE_SUFFIXES = (".skel", ".skel.bytes", ".atlas", ".atlas.txt")


def _quality_from_text(text: str) -> str:
    matches = list(_QUALITY_TOKEN_RE.finditer(str(text or "")))
    if not matches:
        return ""
    # When a path contains more than one marker, the last component is usually
    # the most specific version (e.g. .../HighQuality_/LowQuality/asset).
    token = re.sub(r"[^a-z]", "", matches[-1].group("label").casefold())
    return "HighQuality" if token == "highquality" else "LowQuality"


def _quality_token(version: str, root: str) -> str:
    """Normalize quality markers, preferring explicit version metadata to paths.

    Bundle/catalog data is inconsistent: a quality marker may appear in the
    version column, asset_root, or bundle stem. Callers may pass those sources
    separately so an explicit LowQuality value is never overridden by a stale
    HighQuality substring elsewhere.
    """
    return _quality_from_text(version) or _quality_from_text(root)


def _is_spine_resource(category: str, asset_root: str, source_rel=None, bundle_name: str = "") -> bool:
    if "spine" in str(category or "").casefold():
        return True
    parts = [x.casefold() for x in str(asset_root or "").replace("\\", "/").split("/") if x]
    if any(x in {"spine", "skeleton", "skeletons", "skeletal"} for x in parts):
        return True
    if source_rel is not None:
        name = str(getattr(source_rel, "name", source_rel)).casefold()
        if name.endswith(_SPINE_FILE_SUFFIXES):
            return True
        source_parts = [str(x).casefold() for x in getattr(source_rel, "parts", ())]
        if any(x in {"spine", "skeleton", "skeletons", "skeletal"} for x in source_parts):
            return True
    bundle_stem = posixpath.splitext(str(bundle_name or "").replace("\\", "/").rsplit("/", 1)[-1])[0]
    # SD/TF/ST are explicit Spine bundle families in the source catalog, even
    # when catalog inference labels their category merely as "Res".
    return bool(_SPINE_PREFIX_RE.fullmatch(_normalise_spine_id_candidate(bundle_stem)))


def _normalise_spine_id_candidate(candidate: str) -> str:
    """Normalize a path/file/bundle token to a stable prefixed Spine ID."""
    candidate = str(candidate or "").strip().replace("\\", "/").rsplit("/", 1)[-1]
    # Unity containers often give names such as sd_x.skel.bytes or st_x.atlas.txt.
    for suffix in (".skel.bytes", ".atlas.txt", ".skel", ".atlas", ".bundle", ".bytes", ".txt", ".json"):
        if candidate.casefold().endswith(suffix):
            candidate = candidate[:-len(suffix)]
            break
    else:
        candidate = posixpath.splitext(candidate)[0]
    candidate = _QUALITY_SUFFIX_RE.sub("", candidate).rstrip("_- ")
    return candidate


def _prefixed_spine_id(
    asset_id: str, bundle_name: str = "", asset_root: str = "", category: str = "",
    source_rel=None, asset_type: str = "",
) -> str:
    """Identify SD/TF/ST Spine IDs without confusing CH filenames for IDs.

    SD/TF/ST prefixes are independent families and are detected per asset first,
    then from bundle/root/catalog metadata. A ``ch_<costume>`` file is normally a
    child asset within the numeric costume ID archive; it is treated as a root ID
    only when the catalog ID or bundle itself is explicitly named ``ch_*``.
    """
    spine_context = _is_spine_resource(category, asset_root, source_rel, bundle_name)
    if _SPINE_PREFIX_RE.fullmatch(_normalise_spine_id_candidate(asset_id)):
        spine_context = True
    source_parts = list(reversed(getattr(source_rel, "parts", ()))) if source_rel is not None else []
    root_parts = list(reversed([x for x in str(asset_root or "").replace("\\", "/").split("/") if x]))
    bundle_stem = posixpath.splitext(str(bundle_name or "").replace("\\", "/").rsplit("/", 1)[-1])[0]

    # Per-object name/path wins for SD/TF/ST, so several Spine IDs carried inside
    # one container do not inherit the same row-level ID.
    family_candidates = [(str(x), "asset-path") for x in source_parts]
    family_candidates.extend((str(x), "asset-root") for x in root_parts)
    if bundle_stem:
        family_candidates.append((bundle_stem, "bundle"))
    if asset_id:
        family_candidates.append((str(asset_id), "catalog-id"))
    for raw_candidate, origin in family_candidates:
        candidate = _normalise_spine_id_candidate(raw_candidate)
        if not candidate or not _SPINE_PREFIX_RE.fullmatch(candidate):
            continue
        if origin == "bundle" or spine_context:
            return candidate

    # CH is intentionally not inferred from a skeleton filename such as
    # ch_1077004.skel; that filename belongs under the numeric costume ID just
    # like the original V7 ID archive. A CH root is accepted only from metadata.
    metadata_candidates = []
    if asset_id:
        metadata_candidates.append((str(asset_id), "catalog-id"))
    if bundle_stem:
        metadata_candidates.append((bundle_stem, "bundle"))
    for raw_candidate, _origin in metadata_candidates:
        candidate = _normalise_spine_id_candidate(raw_candidate)
        if candidate and _CH_SPINE_PREFIX_RE.fullmatch(candidate) and spine_context:
            return candidate
    return ""

def _variant_group_key(row: dict) -> str:
    """Group version variants by the logical character ID, not SD/TF/ST filename.

    Prefixes such as ``sd_1043002_SkeletonData`` describe a resource family/file,
    not a new top-level character. When its seven-digit character ID is available,
    every related prefixed Spine bundle shares the same feature/costume archive.
    """
    asset_id = str(row.get("id", "") or "")
    bundle = str(row.get("bundle", "") or "")
    asset_root = str(row.get("asset_root", "") or "")
    source_hint = PurePosixPath(asset_root.replace("\\", "/")) if asset_root else PurePosixPath(".")
    _feature_id, costume_id = _character_id_parts(asset_id, bundle, source_hint)
    if costume_id:
        return "character:" + costume_id.casefold()

    # For genuinely non-character Spine families without a numeric character ID,
    # keep variants together by logical prefix ID; do not make a folder per object.
    spine_id = _prefixed_spine_id(
        asset_id, bundle, asset_root, str(row.get("category", "") or "")
    )
    if spine_id:
        return "spine:" + spine_id.casefold()
    return "id:" + asset_id.strip().casefold()


def _row_is_prefixed_spine(row: dict) -> bool:
    asset_id = str(row.get("id", "") or "")
    bundle = str(row.get("bundle", "") or "")
    asset_root = str(row.get("asset_root", "") or "")
    category = str(row.get("category", "") or "")
    return bool(_prefixed_spine_id(asset_id, bundle, asset_root, category)) or _is_spine_resource(
        category, asset_root, None, bundle
    ) and bool(_quality_token(str(row.get("version", "") or ""), asset_root) or _quality_token("", bundle))


def _row_quality(row: dict) -> str:
    """Get quality from explicit version first, then root, then bundle name."""
    quality = _quality_token(str(row.get("version", "") or ""), str(row.get("asset_root", "") or ""))
    if quality:
        return quality
    return _quality_token("", str(row.get("bundle", "") or ""))


def build_variant_subdirs(direct_rows: Sequence[dict], layout: str = "character") -> dict[str, str]:
    """Plan quality folders by logical archive ID, preserving V7 grouping.

    Prefixed SD/TF/ST Spine bundles for the same numeric costume ID are grouped
    together under that character archive. Quality is a subfolder inside that
    archive; the prefix and Unity object name never become directory names.
    """
    grouped = defaultdict(list)
    for row in direct_rows:
        if layout == "id":
            # Exact V7 behavior for the explicit ID layout: versions are grouped
            # by the Catalog ID, not by an inferred prefix or embedded filename ID.
            group_key = "id:" + str(row.get("id", "") or "").strip().casefold()
        else:
            group_key = _variant_group_key(row)
        grouped[group_key].append(row)

    out = {}
    for group_key, items in grouped.items():
        if layout == "id":
            versions = {
                str(x.get("version", "") or "").strip()
                for x in items
                if str(x.get("version", "") or "").strip()
            }
            if len(versions) <= 1:
                for item in items:
                    bundle_key = str(item.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold()
                    out[bundle_key] = ""
                continue
            quality_to_versions = defaultdict(set)
            for item in items:
                ver = str(item.get("version", "") or "").strip()
                quality = _quality_token(ver, str(item.get("asset_root", "") or ""))
                quality_to_versions[quality or "(other)"].add(ver)
            simple_quality = (
                all(q in {"HighQuality", "LowQuality"} for q in quality_to_versions)
                and all(len(vs) == 1 for vs in quality_to_versions.values())
            )
            for item in items:
                ver = str(item.get("version", "") or "").strip()
                quality = _quality_token(ver, str(item.get("asset_root", "") or ""))
                label = quality if simple_quality and quality else safe_piece(ver or quality or "version", "version")
                bundle_key = str(item.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold()
                out[bundle_key] = label
            continue

        # Quality never becomes a folder: HighQuality is the implicit default and
        # LowQuality is normally skipped, so a quality directory only adds depth.
        # Content variants (Adults/General) and semantic source labels are what
        # actually keep different versions of the same file apart. A semantic
        # version always wins over the asset root, because "Chara Thumb_005 L"
        # and "Chara Thumb_003 adult" both live under an "adult" root but hold
        # completely different pictures.
        descriptors = []
        for row in items:
            ver = str(row.get("version", "") or "").strip()
            content = _content_variant_label(ver)
            semantic = "" if (content or _quality_token(ver, "")) else ver
            if not content and not semantic:
                content = _content_variant_label(str(row.get("asset_root", "") or ""))
            signature = (
                ("content:" + content) if content
                else (("version:" + semantic.casefold()) if semantic else "")
            )
            descriptors.append((row, semantic, content, signature))
        signatures = {d[3] for d in descriptors if d[3]}
        multiple_versions = len(signatures) > 1

        for row, semantic, content, _signature in descriptors:
            if content:
                label = content
            elif multiple_versions and semantic:
                label = safe_piece(semantic, "version")
            else:
                label = ""
            bundle_key = str(row.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold()
            out[bundle_key] = label
    return out

# --------------------- Multi-catalog merge / audio routing ---------------------

_SCENARIO_CLIP_RE = re.compile(r"(?i)^a\d{3}_\d{3}_\d+(?:_\d+)?\.[a-z0-9]{1,6}$")
_SEVEN_DIGIT_RE = re.compile(r"(?<!\d)\d{7}(?!\d)")
_ST_FAMILY_RE = re.compile(r"(?i)(?:^|[/_\s])st_(\d{7})(?=$|[/_\s\.])")
_VOICE_CLIP_ID_RE = re.compile(r"(?i)^vo_[a-z]?(\d{7})[_\.]")


def catalog_row_path(row: dict) -> str:
    """Return one normalized, slash-separated search path for a mapping row."""
    text = "/".join(str(row.get(field, "") or "") for field in ("asset_root", "bundle_internal_id", "bundle"))
    return "/" + text.replace("\\", "/").strip("/")


def voice_path_tokens(path: str) -> tuple[str, str]:
    """Return ``(voice_directory, file_name)`` for a Sound/Voice path, else ("", "")."""
    parts = [part for part in str(path or "").replace("\\", "/").split("/") if part]
    folded = [part.casefold() for part in parts]
    for index in range(len(parts) - 2):
        if folded[index] == "sound" and folded[index + 1] == "voice":
            directory = parts[index + 2]
            name = parts[index + 3] if index + 3 < len(parts) else ""
            return directory, name
    return "", ""


def is_import_chara_row(row: dict) -> bool:
    """True for ``Sound/Voice/ImportChara`` rows (the bulk character voice copy)."""
    directory, _name = voice_path_tokens(catalog_row_path(row))
    return directory.casefold() == "importchara"


def is_voice_row(row: dict) -> bool:
    """True when the row points into the audio catalog's ``Sound/Voice`` tree."""
    path = catalog_row_path(row).replace("\\", "/").casefold()
    return "sound/voice/" in path or path.startswith("sound/voice/")


def is_unmatched_voice_row(row: dict, character_ids: set[str] | None = None) -> bool:
    """True when a character voice bundle has no matching character resource."""
    directory, _name = voice_path_tokens(row.get("asset_root") or "")
    token = str(directory or "")
    if not _SEVEN_DIGIT_RE.fullmatch(token):
        return False
    return token not in set(character_ids or ())


def character_id_set(rows: Sequence[dict]) -> set[str]:
    """Collect the seven-digit IDs that the non-audio catalogs know about."""
    known: set[str] = set()
    for row in rows:
        if not isinstance(row, dict):
            continue
        if str(row.get("catalog") or "main").strip().casefold() == "sound":
            continue
        text = f"{row.get('id', '')} {row.get('asset_root', '')} {row.get('bundle', '')}"
        for match in _SEVEN_DIGIT_RE.finditer(text):
            known.add(match.group(0))
    return known


def filter_catalog_rows(
    rows: Sequence[dict],
    *,
    skip_import_chara: bool = True,
    skip_unmatched_voice: bool = False,
    skip_voice: bool = False,
    character_ids: set[str] | None = None,
) -> list[dict]:
    """Drop audio bundles that must not be merged into the resource table."""
    known = set(character_ids or ())
    kept = []
    for row in rows:
        if skip_voice and is_voice_row(row):
            continue
        if skip_import_chara and is_import_chara_row(row):
            continue
        if skip_unmatched_voice and is_unmatched_voice_row(row, known):
            continue
        kept.append(row)
    return kept


def tag_catalog_rows(rows: Sequence[dict], catalog_key: str) -> list[dict]:
    tagged = []
    for row in rows:
        item = dict(row)
        item["catalog"] = catalog_key
        tagged.append(item)
    return tagged


def build_voice_plan(rows: Sequence[dict]) -> dict:
    """Map every numeric voice directory to its export routing decision.

    ``shared`` is true when one feature ID owns a single voice directory: that
    one set then serves every skin of the same illustration and therefore lives
    under the feature ID instead of a costume folder. ``has_st`` records that the
    catalog also ships a ``st_<id>`` skeleton, so personal-story voice clips can
    be stored next to it.
    """
    dirs_by_feature: dict[str, set[str]] = defaultdict(set)
    importchara_ids: set[str] = set()
    st_families: set[str] = set()
    for row in rows:
        path = catalog_row_path(row)
        directory, _name = voice_path_tokens(path)
        directory = str(directory or "")
        if directory.casefold() == "importchara":
            char_id = str(_name or "")
            if _SEVEN_DIGIT_RE.fullmatch(char_id):
                importchara_ids.add(char_id)
        elif directory and _SEVEN_DIGIT_RE.fullmatch(directory):
            dirs_by_feature[directory[:-1]].add(directory)
        for match in _ST_FAMILY_RE.finditer(path):
            st_families.add(match.group(1))
    plan = {}
    for feature, dirs in dirs_by_feature.items():
        ordered = sorted(dirs)
        for directory in ordered:
            plan[directory] = {
                "feature": feature,
                "shared": len(ordered) == 1,
                "has_st": directory in st_families,
            }
    # ImportChara holds the personal-story voice of one character; the script
    # books confirm the owner, so it is routed next to that character's st_ skeleton.
    for char_id in sorted(importchara_ids):
        plan[f"importchara:{char_id}"] = {
            "feature": char_id[:-1],
            "shared": True,
            "has_st": char_id in st_families,
            "character": char_id,
        }
    return plan


_VOICE_PLAN: dict = {}


def set_voice_plan(rows: Sequence[dict]) -> dict:
    """Cache the voice routing plan for in-process export and repair runs."""
    global _VOICE_PLAN
    _VOICE_PLAN = build_voice_plan(rows)
    return _VOICE_PLAN


def _voice_plan_entry(row: dict, voice_plan: dict) -> dict:
    """Return only the plan slice one export worker needs for its own bundle."""
    directory, name = voice_path_tokens(catalog_row_path(row))
    if str(directory or "").casefold() == "importchara" and name:
        key = f"importchara:{name}"
        if key in voice_plan:
            return {key: voice_plan[key]}
        return {}
    if directory and directory in voice_plan:
        return {directory: voice_plan[directory]}
    return {}


def _voice_export_rel(source_rel: PurePosixPath, voice_plan: dict | None = None, variant_subdir: str = "") -> PurePosixPath | None:
    """Return the character-archive path for one audio asset, else ``None``.

    Character voice follows the original numeric-ID archive: ``<feature>/audio``
    when one set serves every skin of the feature (or the clip is named after a
    sibling skin), ``<feature>/<costume>/audio`` when a skin owns its own set, and
    ``<feature>/<costume>/st_<id>/audio`` for personal-story clips that belong
    with the ``st_`` skeleton.
    """
    parts = [part for part in source_rel.as_posix().replace("\\", "/").split("/") if part]
    folded = [part.casefold() for part in parts]
    anchor = -1
    for index in range(len(parts) - 2):
        if folded[index] == "sound" and folded[index + 1] == "voice":
            anchor = index + 2
            break
    if anchor < 0 or len(parts) <= anchor:
        return None
    name = parts[-1]
    directory = parts[anchor]
    plan = voice_plan if voice_plan is not None else _VOICE_PLAN
    if directory.casefold() == "importchara":
        char_id = parts[anchor + 1] if len(parts) > anchor + 1 else ""
        if not _SEVEN_DIGIT_RE.fullmatch(char_id):
            return None
        info = plan.get(f"importchara:{char_id}") or {}
        feature = char_id[:-1]
        if info.get("has_st"):
            return PurePosixPath(safe_piece(feature, "unknown-feature"), safe_piece(char_id, "unknown-costume"), f"st_{char_id}", "audio", name)
        return PurePosixPath(safe_piece(feature, "unknown-feature"), safe_piece(char_id, "unknown-costume"), "importchara", name)
    if not _SEVEN_DIGIT_RE.fullmatch(directory):
        return None
    info = plan.get(directory) or {}
    feature = directory[:-1]
    parts_out = [safe_piece(feature, "unknown-feature")]
    clip_match = _VOICE_CLIP_ID_RE.match(name)
    clip_id = clip_match.group(1) if clip_match else ""
    sibling_clip = bool(clip_id) and clip_id != directory and clip_id[:-1] == feature
    if _SCENARIO_CLIP_RE.match(name):
        if info.get("has_st"):
            parts_out.extend([safe_piece(directory, "unknown-costume"), f"st_{directory}", "audio"])
        else:
            parts_out.extend([safe_piece(directory, "unknown-costume"), "audio"])
    elif info.get("shared") or sibling_clip:
        parts_out.append("audio")
    else:
        parts_out.extend([safe_piece(directory, "unknown-costume"), "audio"])
    variant_folder = _character_variant_folder(variant_subdir, "", "", source_rel.as_posix())
    if variant_folder:
        parts_out.append(variant_folder)
    parts_out.append(name)
    return PurePosixPath(*parts_out)


def _character_id_parts(asset_id: str, bundle_name: str, source_rel: PurePosixPath):
    """Return (feature_id, costume_id) using the original numeric-ID archive rule.

    Seven-digit IDs remain the authoritative grouping key. For SD/TF/ST names such
    as ``st_1043002_SkeletonData`` the embedded numeric ID is extracted and used
    exactly like ``1043002``; the prefix or ``SkeletonData`` suffix is never a
    separate archive directory. Prefer the actual asset path, then catalog ID,
    then Bundle name, matching the original script's resource-first behavior.
    """
    candidates = [source_rel.as_posix(), str(asset_id or ""), str(bundle_name or "")]
    prefixed_id_re = re.compile(r"(?i)(?:^|[/\\])(?:sd|tf|st|ch)[_-](?P<id>\d{7})(?=$|[_\\/. -])")
    numeric_id_re = re.compile(r"(?<!\d)(\d{7})(?!\d)")
    for candidate in candidates:
        candidate_text = str(candidate or "").replace("\\", "/")
        # Prefer a seven-digit ID immediately following a known family prefix.
        prefixed = prefixed_id_re.search(candidate_text)
        if prefixed:
            costume_id = prefixed.group("id")
            return costume_id[:-1], costume_id
        # Otherwise mirror the original script: any standalone seven-digit ID
        # in the resource path, catalog ID, or bundle name can anchor the archive.
        match = numeric_id_re.search(candidate_text)
        if match:
            costume_id = match.group(1)
            return costume_id[:-1], costume_id
    return "", ""


_EXPORT_BUCKET_RULES = (
    ("Spine", {"spine", "skeleton", "skeletons", "skeletal", "animation", "animations"}),
    ("Sprites", {"sprite", "sprites", "thumb", "thumbnail", "thumbnails"}),
    ("Textures", {"texture", "textures", "texture2d", "texture2darray"}),
    ("Audio", {"audio", "sound", "sounds", "voice", "voices", "bgm", "se"}),
    ("Video", {"video", "videos", "movie", "movies"}),
    ("Fonts", {"font", "fonts"}),
    ("Prefabs", {"prefab", "prefabs"}),
    ("Meshes", {"mesh", "meshes", "model", "models"}),
    ("Materials", {"material", "materials"}),
    ("Shaders", {"shader", "shaders", "computeshader"}),
    ("Scenes", {"scene", "scenes"}),
    ("Scripts", {"script", "scripts", "monoscript"}),
    ("ScriptableObjects", {"scriptableobject", "scriptableobjects"}),
    ("Data", {"data", "config", "configs", "database", "tables"}),
)


def _asset_bucket(source_rel: PurePosixPath, asset_type: str = "") -> str:
    """Return one semantic type folder, avoiding long Unity-internal path chains."""
    low_parts = [str(part).casefold() for part in source_rel.parts]
    leaf = source_rel.name.casefold()
    # Use content names/extensions first because many Spine exports are TextAssets.
    if leaf.endswith((".skel", ".skel.bytes", ".atlas", ".atlas.txt")):
        return "Spine"
    typ = str(asset_type or "").casefold()
    type_map = {
        "sprite": "Sprites", "texture2d": "Textures", "texture2darray": "Textures",
        "audioclip": "Audio", "videoclip": "Video", "movietexture": "Video",
        "font": "Fonts", "fontasset": "Fonts", "mesh": "Meshes", "meshfilter": "Meshes",
        "skinnedmeshrenderer": "Meshes", "material": "Materials", "shader": "Shaders",
        "computeshader": "Shaders", "gameobject": "Prefabs", "prefab": "Prefabs",
        "animationclip": "Spine", "animator": "Spine", "monobehaviour": "Data",
        "scriptableobject": "ScriptableObjects", "spriteatlas": "Sprites", "monoscript": "Scripts",
        "unknown": "Other",
    }
    # Classify by Unity object type first; path markers are a fallback for
    # TextAssets/unknowns whose extension or semantic resource folder is clearer.
    if typ in type_map:
        return type_map[typ]
    for bucket, markers in _EXPORT_BUCKET_RULES:
        if any(part in markers for part in low_parts):
            return bucket
    if typ == "textasset":
        for bucket, markers in _EXPORT_BUCKET_RULES:
            if any(part in markers for part in low_parts):
                return bucket
        return "TextAssets"
    return "Other"


_CONTENT_VARIANT_WORDS = {"adult", "adults", "general"}
# Container words carry no content meaning, so they never stop a label from
# being recognised as a pure Adults/General variant, and they never become a
# folder name themselves. ``chara`` / ``thumb`` are deliberately absent: they
# name a *specific* thumbnail set (``Chara Thumb_003 adult`` vs
# ``Chara Thumb_005 adult``), so treating them as noise would collapse three
# different pictures into one ``Adults`` folder.
_CONTENT_VARIANT_NOISE = {
    "high", "low", "quality", "highquality", "lowquality", "hq", "lq",
    "characters", "character", "cutin", "sprites", "sprite",
    "textures", "texture", "spine", "spines", "still", "stills",
    "asset", "assets", "assetbundles", "prefab", "prefabs", "audio", "sound",
    "ch", "bc", "ex", "sd", "tf", "st", "bg", "vo",
}


def _content_variant_label(*texts: str) -> str:
    """Return the content-version folder (``Adults`` / ``General``) for a row.

    Quality markers never create directories: HighQuality is the implicit
    default and LowQuality is normally skipped, so a quality folder would only
    add depth without separating anything the user cares about. Content
    variants such as Adults/General must stay separate because they hold
    different artwork under identical file names.

    Each path *segment* is judged on its own, so a wrapper chain such as
    ``Assets/AssetBundles/GachaCharaAnim/HighQuality/general/tf_1077002`` still
    yields ``General``. Only a *pure* content segment qualifies:
    ``Chara Thumb_004 a adult`` keeps its full physical folder instead of
    collapsing to ``Adults`` and colliding with the non-adult thumbnail bundle.
    """
    for text in texts:
        raw = str(text or "")
        for segment in re.split(r"[/\\]+", raw):
            words = [w for w in re.split(r"[\s_\-]+", segment.casefold()) if w]
            kept = [w for w in words if w not in _CONTENT_VARIANT_NOISE and not w.isdigit()]
            if kept and all(w in _CONTENT_VARIANT_WORDS for w in kept):
                return "Adults" if kept[-1].startswith("adult") else "General"
    return ""



_THUMB_SPRITE_ROOT = "sprites"


def _thumb_sprite_parts(source_rel: PurePosixPath) -> tuple[str, str, bool]:
    """Split a thumbnail sprite path into (feature folder, name label, is_small).

    The source tree gives every thumbnail set its own folder
    (``Sprites/Chara/Thumb_004/a/adult``, ``Sprites/Item/L``). Those folders are
    a *naming* dimension, not a structural one: a thumbnail belongs to its
    character, so the folder name is appended to the file name instead of
    becoming another directory level. ``Thumb_005/L`` therefore reads
    ``chara_x_2_1_Chara_Thumb_005_L.png``.

    ``S`` sets are the 64px twin of the 128px ``L`` set (same picture), so the
    third element is ``True`` and the caller drops the file entirely.
    """
    parts = list(source_rel.parts)
    folded = [part.casefold() for part in parts]
    if _THUMB_SPRITE_ROOT not in folded:
        return "", "", False
    tail = parts[folded.index(_THUMB_SPRITE_ROOT) + 1:]
    if len(tail) < 2:
        return "", "", False
    head = tail[0].casefold()
    if head == "item":
        size = tail[1].casefold()
        if size in {"l", "s"}:
            return "Item", f"Item_{size.upper()}", size == "s"
        return "Item", "", False
    if head == "chara" and tail[1].casefold().startswith("thumb_"):
        folders = tail[1:-1]
        if not folders:
            # ``Sprites/Chara/Thumb_004.png`` has no thumbnail-set folder: the
            # name already identifies the file, nothing to fold into it.
            return "", "", False
        label = safe_piece("_".join(["Chara", *folders]), "")
        small = any(part.casefold() == "s" for part in folders)
        return "Chara", label, small
    return "", "", False


def _character_variant_folder(variant_subdir: str, asset_root: str, bundle_name: str, source_path: str) -> str:
    """Return the only content/version folder that belongs in character layout.

    Quality is never a directory: HighQuality is the implicit default and
    LowQuality is usually not exported at all. Explicit content variants such
    as Adults/General are retained to prevent different variants from being
    mixed, and any other planned semantic label (``Chara_Thumb_005_L``,
    ``Thumb_004_a_adult``) keeps its own folder so equal file names from
    different source versions never need a ``__suffix`` rename.
    """
    planned = str(variant_subdir or "").strip()
    if planned and _quality_token(planned, ""):
        # Quality is not an identity: drop it and fall through to the real
        # content variant carried by the asset root / bundle / source path.
        planned = ""
    if planned:
        content = _content_variant_label(planned)
        if content:
            return content
        return safe_piece(planned, "")

    # No planned folder: infer only a real content variant, never quality.
    return _content_variant_label(asset_root, bundle_name, source_path)


def _character_inner_path(source_rel: PurePosixPath, costume_id: str, asset_type: str = "") -> PurePosixPath:
    """Keep the original ID-archive layout compact for numbered characters.

    Character resources are already grouped by ``feature_id/costume_id``. Do not
    add another semantic type directory (Sprites/Spine/Prefabs, etc.) under that
    tree: it creates redundant depth and differs from the legacy ID layout.
    Only preserve an explicit, meaningful family directory tied to the costume
    ID (``<costume_id>`` or ``ch_<costume_id>``); otherwise keep the filename
    directly under the ID folder. This strips wrapper chains such as
    ``Chara_Thumb_004_a/AssetBundles/Sprites/Chara/Thumb_004``.
    """
    parts = list(source_rel.parts)
    costume = str(costume_id or "").casefold()
    family_folder = ""
    for part in parts[:-1]:
        folded = part.casefold()
        if folded in {costume, f"ch_{costume}"}:
            family_folder = part
            break
    leaf = parts[-1] if parts else source_rel.name
    if family_folder:
        return PurePosixPath(family_folder, leaf)
    return PurePosixPath(leaf)


def _spine_family_folder(asset_id: str, bundle_name: str, asset_root: str, asset_category: str,
                         source_rel: PurePosixPath, asset_type: str = "") -> str:
    """Return canonical SD/TF/ST family folder (e.g. tf_1043001), not object name."""
    if not _is_spine_resource(asset_category, asset_root, source_rel, bundle_name) and not any(
        re.search(r"(?i)(?:^|[/\\])(?:sd|tf|st)[_-]\d{7}(?=$|[_\\/. -])", str(v or ""))
        for v in (asset_id, bundle_name, asset_root, source_rel.as_posix())
    ):
        return ""
    candidates = [source_rel.as_posix(), str(asset_id or ""), str(asset_root or ""), str(bundle_name or "")]
    pattern = re.compile(r"(?i)(?:^|[/\\])(?P<prefix>sd|tf|st)[_-](?P<id>\d{7})(?=$|[_\\/. -])")
    for value in candidates:
        match = pattern.search(str(value or "").replace("\\", "/"))
        if match:
            return f"{match.group('prefix').casefold()}_{match.group('id')}"
    return ""


def _spine_variant_labels(variant: str, asset_root: str, bundle_name: str, source_path: str) -> list[str]:
    """Return the folder that keeps SD/TF/ST versions apart, if one is needed.

    Content variants win: ``Adults`` / ``General`` hold different artwork under
    identical file names and must never mix. A quality marker is not an
    identity — HighQuality is the implicit default and LowQuality is normally
    skipped — so it contributes no folder. Any other planned label
    (``Chara_Thumb_005_L``, ``v2``) is kept, because dropping it would force two
    different files with the same name into one path and bring back the
    ``__suffix`` renaming.
    """
    texts = [str(variant or ""), str(asset_root or ""), str(bundle_name or ""), str(source_path or "")]
    content = _content_variant_label(*texts)
    if content:
        return [content]
    planned = str(variant or "").strip()
    if planned and not _quality_token(planned, ""):
        piece = safe_piece(planned, "")
        if piece:
            return [piece]
    return []


def _sound_family_rel(source_rel: PurePosixPath) -> PurePosixPath | None:
    """Public audio keeps the catalog's own family folder (Bgm/Se/BgVoice/...).

    Only assets under ``Assets/AssetBundles/Sound/`` are remapped; every other
    type keeps the original ``Audio`` bucket behaviour.
    """
    parts = [part for part in source_rel.as_posix().replace("\\", "/").split("/") if part]
    folded = [part.casefold() for part in parts]
    for index in range(1, len(parts) - 1):
        if folded[index] == "sound" and folded[index - 1] == "assetbundles":
            tail = [safe_piece(part, "audio") for part in parts[index + 1:]]
            return PurePosixPath(*tail) if tail else None
    return None


def _route_export_path(
    source_rel: PurePosixPath,
    layout: str,
    asset_id: str,
    variant_subdir: str,
    bundle_name: str = "",
    asset_type: str = "",
    asset_root: str = "",
    asset_category: str = "",
    voice_plan: dict | None = None,
) -> PurePosixPath:
    if layout == "original":
        return source_rel

    if layout == "character":
        voice_rel = _voice_export_rel(source_rel, voice_plan, variant_subdir)
        if voice_rel is not None:
            return voice_rel
        feature_id, costume_id = _character_id_parts(asset_id, bundle_name, source_rel)
        if feature_id and costume_id:
            parts = [safe_piece(feature_id, "unknown-feature"), safe_piece(costume_id, "unknown-costume")]
            thumb_kind, thumb_label, _thumb_small = _thumb_sprite_parts(source_rel)
            if thumb_kind:
                # A thumbnail belongs to its character, so the source folder is
                # folded into the file name instead of becoming a directory.
                family = _spine_family_folder(
                    asset_id, bundle_name, asset_root, asset_category, source_rel, asset_type
                )
                if family:
                    parts.append(family)
                stem = source_rel.stem
                labelled = f"{stem}_{thumb_label}" if thumb_label else stem
                parts.append(labelled + source_rel.suffix)
                return PurePosixPath(*parts)
            spine_family = _spine_family_folder(
                asset_id, bundle_name, asset_root, asset_category, source_rel, asset_type
            )
            if spine_family:
                # SD/TF/ST files remain grouped by their family ID inside the
                # original feature/costume archive. Never create a folder per
                # SkeletonData object or suffix such as _m0.
                parts.append(spine_family)
                labels = _spine_variant_labels(
                    variant_subdir, asset_root, bundle_name, source_rel.as_posix()
                )
                # HighQuality is the default and has no directory. LowQuality
                # is explicit only when selected. Adults/General stay separate
                # because those are content variants, not quality labels.
                parts.extend(labels)
                parts.append(source_rel.name)
                return PurePosixPath(*parts)

            # Keep the legacy character ID layout for non-SD/TF/ST resources,
            # but do not wrap default HighQuality content in a HighQuality dir.
            # When a meaningful child folder (e.g. ch_<id> or <id>) exists, keep
            # that folder directly under the costume ID and put version folders
            # inside it. This makes HQ and LQ layouts symmetrical without an
            # unnecessary top-level quality container.
            inner = _character_inner_path(source_rel, costume_id, asset_type)
            normalized_variant = _character_variant_folder(
                variant_subdir, asset_root, bundle_name, source_rel.as_posix()
            )
            if len(inner.parts) > 1:
                parts.extend(inner.parts[:-1])
                if normalized_variant:
                    parts.append(normalized_variant)
                parts.append(inner.parts[-1])
            else:
                if normalized_variant:
                    parts.append(normalized_variant)
                parts.extend(inner.parts)
            return PurePosixPath(*parts)

        # CH resources with their own legacy non-seven-digit catalog ID (e.g.
        # ch_100021) retain V7's ID folder. SD/TF/ST names without a real seven-
        # digit character ID are not treated as top-level character folders.
        ch_id = _prefixed_spine_id(
            asset_id, bundle_name, asset_root, asset_category,
            source_rel=source_rel, asset_type=asset_type,
        )
        if ch_id and _CH_SPINE_PREFIX_RE.fullmatch(ch_id):
            version = _character_variant_folder(
                variant_subdir, asset_root, bundle_name, source_rel.as_posix()
            )
            parts = [safe_piece(ch_id, "unknown-spine-id")]
            if version:
                parts.append(version)
            parts.append(source_rel.name)
            return PurePosixPath(*parts)

        # Unnumbered/shared resources keep a single type bucket; do not invent
        # an ID folder just because their filename starts with sd_/tf_/st_.
        sound_rel = _sound_family_rel(source_rel)
        if sound_rel is not None:
            # Public audio (Bgm/Se/BgVoice/...) keeps its own family folder so
            # shared tracks never land in the crowded Audio bucket.
            return sound_rel
        return PurePosixPath(_asset_bucket(source_rel, asset_type), source_rel.name)

    # The explicit legacy ID mode intentionally follows V7's exact layout:
    # <catalog resource ID>/[planned version]/filename. Do not substitute a
    # prefixed filename/bundle token for the catalog row ID here.
    rid = safe_piece(asset_id, "unknown-id")
    normalized_variant = safe_piece(variant_subdir, "") if variant_subdir else ""
    return PurePosixPath(rid, normalized_variant, source_rel.name) if normalized_variant else PurePosixPath(rid, source_rel.name)

def _claim_export_path(out_rel: PurePosixPath, claims_dir: Path, source_key: str, bundle_name: str, layout: str, variant_label: str = "") -> PurePosixPath:
    if layout == "original":
        return out_rel
    claims_dir.mkdir(parents=True, exist_ok=True)
    candidate = out_rel
    attempt = 0
    while True:
        digest = hashlib.sha1(candidate.as_posix().casefold().encode("utf-8", "surrogatepass")).hexdigest()
        claim = claims_dir / f"{digest}.claim"
        try:
            fd = os.open(str(claim), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            try:
                os.write(fd, source_key.encode("utf-8", "surrogateescape"))
            finally:
                os.close(fd)
            return candidate
        except FileExistsError:
            try:
                owner = claim.read_text(encoding="utf-8", errors="replace")
            except Exception:
                owner = ""
            if owner == source_key:
                return candidate
        attempt += 1
        stem, ext = posixpath.splitext(out_rel.name)
        # Prefer a semantic source-derived label (Thumb_005_L, LowQuality,
        # Adults ...) over an opaque bundle hash so equal names from different
        # source versions stay readable instead of looking like duplicates.
        label = safe_piece(variant_label, "") if variant_label else ""
        if label:
            suffix = label if attempt == 1 else f"{label}_{attempt}"
        else:
            bundle_short = re.sub(r"[^0-9a-fA-F]", "", Path(bundle_name).stem)[:8] or hashlib.sha1(bundle_name.encode()).hexdigest()[:8]
            suffix = bundle_short if attempt == 1 else f"{bundle_short}_{attempt}"
        candidate = out_rel.with_name(f"{stem}__{suffix}{ext}")


def _variant_label(source_rel: PurePosixPath) -> str:
    """Return the distinguishing source folders for a colliding file name.

    ``.../Sprites/Chara/Thumb_005/L/chara_1111001_1_1.png`` becomes
    ``Thumb_005_L`` so two different thumbnail versions of the same file never
    share one opaque ``__<bundle hash>`` suffix.

    Content variants win over everything else: once Adults/General are routed
    into their own folders a collision should not happen at all, but if one
    still does the suffix reads ``__Adults`` instead of the noisy
    ``__HighQuality_adult`` that used to leak the quality marker into the name.
    """
    content = _content_variant_label("/".join(source_rel.parts[:-1]), source_rel.name)
    if content:
        return content
    dropped = {
        "assets", "assetbundles", "sprites", "chara", "character", "characters",
        "prefab", "prefabs", "spine", "sound", "voice", "textures", "texture",
        "stills", "cutin", "textassets", "audio",
    }
    kept: list[str] = []
    for part in source_rel.parts[:-1]:
        folded = part.casefold()
        if not folded or folded in dropped:
            continue
        if re.fullmatch(r"(?:ch|st|tf|sd|bg|vo)?[_-]?\d{5,7}", folded):
            continue
        piece = safe_piece(part, "")
        if piece:
            kept.append(piece)
    return "_".join(kept[-2:])


def _png_bytes(image) -> bytes:
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def _claim_image_content(claims_dir: Path, payload: bytes, source_label: str) -> str | None:
    """Deduplicate identical exported images across bundles and object types.

    Unity Addressables often ship the same picture twice (Sprite + Texture2D, or
    the same sprite in several bundles). Only the first, most complete payload
    is written; later identical payloads are reported as skipped. Returns
    ``None`` when this payload should be written, otherwise the previous owner.
    """
    index = claims_dir / "image-content"
    index.mkdir(parents=True, exist_ok=True)
    digest = hashlib.md5(payload).hexdigest()
    claim = index / f"{digest}.claim"
    try:
        fd = os.open(str(claim), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        try:
            return claim.read_text(encoding="utf-8", errors="replace")
        except Exception:
            return ""
    try:
        os.write(fd, source_label.encode("utf-8", "surrogateescape"))
    finally:
        os.close(fd)
    return None


def _prepare_export_dest(source_rel: PurePosixPath, export_root: Path, *, layout: str, asset_id: str, variant_subdir: str, claims_dir: Path, source_key: str, bundle_name: str, asset_type: str = "", asset_root: str = "", asset_category: str = "", voice_plan: dict | None = None, force_overwrite: bool = False):
    out_rel = _route_export_path(source_rel, layout, asset_id, variant_subdir, bundle_name, asset_type, asset_root, asset_category, voice_plan)
    out_rel = _claim_export_path(out_rel, claims_dir, source_key, bundle_name, layout, _variant_label(source_rel))
    dest = export_root.joinpath(*out_rel.parts)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if force_overwrite and dest.is_file():
        try:
            dest.unlink()
        except OSError as exc:
            raise RuntimeError(f"无法覆盖已存在文件：{dest}：{exc}") from exc
    return dest, out_rel


def _record(bundle, asset_path, out_rel, typ, path_id, mode, status="ok"):
    return {"bundle": bundle, "asset_path": asset_path, "exported_path": out_rel.as_posix(), "type": typ, "path_id": path_id, "mode": mode, "status": status}


def export_one_object(obj, container_path: str, export_root: Path, bundle_name: str, *, layout: str, asset_id: str, variant_subdir: str, claims_dir: Path, asset_root: str = "", asset_category: str = "", voice_plan: dict | None = None, export_scripts: bool = True, force_overwrite: bool = False):
    rel = _safe_container_relative_path(container_path)
    path_id = getattr(obj, "path_id", getattr(obj, "m_PathID", ""))
    typ = type(obj).__name__
    source_key = f"{bundle_name}:{path_id}:{container_path}"
    try:
        obj = _resolve_object_reader(obj)
        typ = getattr(getattr(obj, "type", None), "name", str(getattr(obj, "type", "Unknown")))
        path_id = getattr(obj, "path_id", path_id)
        source_key = f"{bundle_name}:{path_id}:{container_path}"
        def prep(source_rel, extra=""):
            return _prepare_export_dest(
                source_rel, export_root, layout=layout, asset_id=asset_id,
                variant_subdir=variant_subdir, claims_dir=claims_dir,
                source_key=source_key + extra, bundle_name=bundle_name,
                asset_type=typ, asset_root=asset_root, asset_category=asset_category,
                voice_plan=voice_plan, force_overwrite=force_overwrite,
            )
        def routed(source_rel):
            """Where the file would go before collision claiming."""
            return export_root.joinpath(*_route_export_path(
                source_rel, layout, asset_id, variant_subdir, bundle_name,
                typ, asset_root, asset_category, voice_plan,
            ).parts)
        def already_written(source_rel, payload) -> bool:
            """True when this exact route already holds these exact bytes.

            One bundle often carries the same picture as both a Texture2D and a
            Sprite, so the second pass must not claim a ``__suffix`` name for a
            file that is already sitting at its correct path.
            """
            target = routed(source_rel)
            return target.is_file() and target.stat().st_size == len(payload) and target.read_bytes() == payload
        if typ in {"Texture2D", "Sprite"} and _thumb_sprite_parts(_image_output_relative_path(rel))[2]:
            # The S thumbnail set is the 64px twin of the 128px L set: the very
            # same picture at half the size. Keeping only L halves the archive
            # without ever losing artwork.
            return [_record(bundle_name, container_path,
                            _image_output_relative_path(rel), typ, path_id, _SMALL_THUMB_SKIP_MODE)]
        if typ in SKIPPED_EXPORT_TYPES:
            # Unity renderer/settings blobs: never part of a Spine archive.
            return [_record(bundle_name, container_path, _route_export_path(
                rel, layout, asset_id, variant_subdir, bundle_name,
                typ, asset_root, asset_category, voice_plan,
            ), typ, path_id, _CLEAN_SKIP_MODE)]
        if typ == "Texture2D":
            data = obj.parse_as_object()
            source_rel = _image_output_relative_path(rel)
            payload = _png_bytes(data.image)
            if already_written(source_rel, payload):
                out_rel = _route_export_path(
                    source_rel, layout, asset_id, variant_subdir, bundle_name,
                    typ, asset_root, asset_category, voice_plan,
                )
                return [_record(bundle_name, container_path, out_rel, typ, path_id, "duplicate-image-skipped")]
            _claim_image_content(claims_dir, payload, f"Texture2D:{container_path}")
            dest, out_rel = prep(source_rel)
            dest.write_bytes(payload)
            return [_record(bundle_name, container_path, out_rel, typ, path_id, "png-full-texture")]
        if typ == "Sprite":
            sprite = obj.parse_as_object()
            source_rel = _image_output_relative_path(rel)
            payload = _png_bytes(_full_image_from_sprite(sprite))
            if already_written(source_rel, payload):
                out_rel = _route_export_path(
                    source_rel, layout, asset_id, variant_subdir, bundle_name,
                    typ, asset_root, asset_category, voice_plan,
                )
                return [_record(bundle_name, container_path, out_rel, typ, path_id, "duplicate-image-skipped")]
            _claim_image_content(claims_dir, payload, f"Sprite:{container_path}")
            dest, out_rel = prep(source_rel)
            dest.write_bytes(payload)
            return [_record(bundle_name, container_path, out_rel, typ, path_id, "png-full-sprite-texture-no-crop")]
        if typ == "TextAsset":
            data = obj.parse_as_object()
            source_rel = _textasset_output_relative_path(rel)
            dest, out_rel = prep(source_rel)
            dest.write_bytes(_textasset_bytes(data))
            mode = "textasset-atlas" if rel.name.lower().endswith(".atlas.txt") else "textasset-skel" if rel.name.lower().endswith(".skel.bytes") else "textasset-exact"
            return [_record(bundle_name, container_path, out_rel, typ, path_id, mode)]
        if typ == "AudioClip":
            clip = obj.parse_as_object()
            try:
                samples = dict(clip.samples)
            except Exception:
                samples = {}
            if samples:
                records = []
                base_stem, _ = posixpath.splitext(rel.name)
                multi = len(samples) > 1
                for n, (sample_name, sample_data) in enumerate(samples.items(), 1):
                    sample_name = str(sample_name).replace("\\", "/").rsplit("/", 1)[-1]
                    sample_stem, sample_ext = posixpath.splitext(sample_name)
                    if not sample_ext:
                        sample_ext = _detect_payload_extension(bytes(sample_data), audio=True)
                    src_rel = rel.with_name(f"{base_stem}__{safe_piece(sample_stem, f'sample{n}')}{sample_ext}" if multi else f"{base_stem}{sample_ext}")
                    dest, out_rel = prep(src_rel, f":audio:{n}")
                    dest.write_bytes(bytes(sample_data))
                    records.append(_record(bundle_name, container_path, out_rel, typ, path_id, "audio-sample"))
                return records
            raw = _resource_payload(clip)
            if raw:
                ext = _detect_payload_extension(raw, audio=True)
                src_rel = _replace_last_extension(rel, ext)
                dest, out_rel = prep(src_rel, ":audio-raw")
                dest.write_bytes(raw)
                return [_record(bundle_name, container_path, out_rel, typ, path_id, "audio-resource-raw")]
            raise ValueError("AudioClip 无 samples/resource 数据")
        if typ in {"VideoClip", "MovieTexture"}:
            data = obj.parse_as_object()
            raw = _resource_payload(data)
            if not raw:
                raise ValueError("Video 无内嵌数据")
            src_rel = _replace_last_extension(rel, _detect_payload_extension(raw, video=True))
            dest, out_rel = prep(src_rel, ":video")
            dest.write_bytes(raw)
            return [_record(bundle_name, container_path, out_rel, typ, path_id, "video-resource")]
        if typ == "Font":
            data = obj.parse_as_object()
            raw = bytes(getattr(data, "m_FontData", b"") or b"")
            if raw:
                src_rel = _replace_last_extension(rel, ".otf" if raw[:4] == b"OTTO" else ".ttf")
                dest, out_rel = prep(src_rel)
                dest.write_bytes(raw)
                return [_record(bundle_name, container_path, out_rel, typ, path_id, "font")]
        if typ == "Mesh":
            data = obj.parse_as_object()
            src_rel = _replace_last_extension(rel, ".obj")
            dest, out_rel = prep(src_rel)
            dest.write_text(data.export(), encoding="utf-8")
            return [_record(bundle_name, container_path, out_rel, typ, path_id, "mesh-obj")]
        if typ == "Texture2DArray":
            data = obj.parse_as_object()
            images = list(getattr(data, "images", []) or [])
            records = []
            base_stem, _ = posixpath.splitext(rel.name)
            for idx, image in enumerate(images):
                src_rel = rel.with_name(f"{base_stem}_{idx}.png")
                dest, out_rel = prep(src_rel, f":array:{idx}")
                image.save(dest, format="PNG")
                records.append(_record(bundle_name, container_path, out_rel, typ, path_id, "png-texture-array"))
            if records:
                return records
        if typ == "MonoBehaviour":
            if not export_scripts and str(rel.name or "").casefold().endswith(_SCRIPT_TRANSCRIPT_SUFFIXES):
                return [_record(bundle_name, container_path, _script_export_rel(rel.name, asset_category), typ, path_id, "script-skipped")]
            script_text = _script_object_text(obj, rel.name, bundle_name)
            if script_text:
                payload = script_text.encode("utf-8")
                out_rel = _script_export_rel(rel.name, asset_category)
                variant_folder = _character_variant_folder(variant_subdir, asset_root, bundle_name, rel.as_posix())
                if variant_folder:
                    out_rel = out_rel.parent / variant_folder / out_rel.name
                dest = export_root / out_rel
                # Same rule as textures: a duplicate payload only counts as a
                # duplicate when it already sits at this exact destination.
                if dest.is_file() and dest.stat().st_size == len(payload) and dest.read_bytes() == payload:
                    return [_record(bundle_name, container_path, out_rel, typ, path_id, "duplicate-script-skipped")]
                _claim_image_content(claims_dir, payload, f"{bundle_name}:{container_path}")
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(payload)
                return [_record(bundle_name, container_path, out_rel, typ, path_id, "script-text")]
            # A MonoBehaviour that carries no readable transcript is a Unity
            # settings blob (``*_SkeletonData.asset`` / ``*_Atlas.asset``), not
            # part of the three-file Spine archive. Script books keep falling
            # through to the raw dump so no story text is ever lost.
            if not str(rel.name or "").casefold().endswith(_SCRIPT_TRANSCRIPT_SUFFIXES):
                return [_record(bundle_name, container_path, _route_export_path(
                    rel, layout, asset_id, variant_subdir, bundle_name,
                    typ, asset_root, asset_category, voice_plan,
                ), typ, path_id, _CLEAN_SKIP_MODE)]
        dest, out_rel = prep(rel)
        raw = obj.get_raw_data()
        if isinstance(raw, memoryview):
            raw = raw.tobytes()
        elif not isinstance(raw, (bytes, bytearray)):
            raw = bytes(raw)
        dest.write_bytes(bytes(raw))
        return [_record(bundle_name, container_path, out_rel, typ, path_id, "raw-exact")]
    except Exception as e:
        fail_rel = _route_export_path(rel, layout, asset_id, variant_subdir, bundle_name, typ, asset_root, asset_category)
        return [_record(bundle_name, container_path, fail_rel, typ, path_id, "failed", f"failed: {type(e).__name__}: {e}")]


def _write_status_json(path: Path, data: dict):
    payload = json.dumps(data, ensure_ascii=False)
    path.parent.mkdir(parents=True, exist_ok=True)
    last = None
    for attempt in range(8):
        try:
            with path.open("w", encoding="utf-8") as f:
                f.write(payload)
                f.flush()
            return
        except (PermissionError, OSError) as e:
            last = e
            time.sleep(0.01 * (attempt + 1))
    if last:
        raise last


def _read_json_tolerant(path: Path, default=None, retries=3):
    for i in range(max(1, retries)):
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except (FileNotFoundError, PermissionError, OSError, json.JSONDecodeError):
            if i + 1 < retries:
                time.sleep(0.008)
    return default


def _atomic_write_json(path: Path, data: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False)
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{time.time_ns()}.tmp")
    tmp.write_text(payload, encoding="utf-8")
    last = None
    for attempt in range(20):
        try:
            os.replace(tmp, path)
            return
        except (PermissionError, OSError) as e:
            last = e
            time.sleep(min(0.01 * (attempt + 1), 0.20))
    try:
        path.write_text(payload, encoding="utf-8")
        tmp.unlink(missing_ok=True)
    except Exception:
        tmp.unlink(missing_ok=True)
        if last:
            raise last


def export_worker_main(job_path: Path) -> int:
    job = json.loads(job_path.read_text(encoding="utf-8"))
    primary = Path(job["primary_path"])
    dependencies = [Path(x) for x in job.get("dependency_paths", []) if Path(x).is_file()]
    export_root = Path(job["export_root"])
    asset_root = str(job.get("asset_root", "") or "")
    asset_category = str(job.get("asset_category", "") or "")
    asset_id = str(job.get("asset_id", "") or "")
    variant_subdir = str(job.get("variant_subdir", "") or "")
    layout = str(job.get("layout", "original") or "original")
    voice_plan = job.get("voice_plan") or None
    export_scripts = bool(job.get("export_scripts", True))
    force_overwrite = bool(job.get("force_overwrite", False))
    claims_dir = Path(job["claims_dir"])
    bundle_name = str(job.get("bundle", primary.name))
    status_path = Path(job["status_path"])
    result_path = Path(job["result_path"])
    try:
        import UnityPy
        try:
            from UnityPy.helpers import TypeTreeHelper
            TypeTreeHelper.read_typetree_c = False
        except Exception:
            pass
        env = UnityPy.load(str(primary))
        try:
            env.path = str(primary.parent)
        except Exception:
            pass
        primary_items = list(env.container.items())
        primary_objects = list(env.objects)
        for dep in dependencies:
            try:
                try:
                    env.load_file(str(dep), is_dependency=True)
                except TypeError:
                    env.load_file(str(dep), True)
            except Exception:
                pass
        contained_keys = {_object_reader_key(o) for _, o in primary_items}
        extra_items = []
        for obj in primary_objects:
            if _object_reader_key(obj) in contained_keys:
                continue
            typ = getattr(getattr(obj, "type", None), "name", "Unknown")
            if typ in UNCONTAINERED_CONTENT_TYPES:
                extra_items.append((_synthetic_asset_path(obj, asset_root), obj))
        items = primary_items + extra_items
        total, ok, failed, records = len(items), 0, 0, []
        _write_status_json(status_path, {"current": 0, "total": total, "ok": 0, "failed": 0, "path": ""})
        print(f"{bundle_name} 开始：{total} 个对象", flush=True)
        for i, (asset_path, obj) in enumerate(items, 1):
            if i == 1 or i % 4 == 0:
                _write_status_json(status_path, {"current": i - 1, "total": total, "ok": ok, "failed": failed, "path": str(asset_path)})
            if i == 1 or i % 10 == 0 or i == total:
                print(f"{bundle_name} {i}/{total} {PurePosixPath(str(asset_path).replace(chr(92), '/')).name}", flush=True)
            recs = export_one_object(
                obj, asset_path, export_root, bundle_name, layout=layout,
                asset_id=asset_id, variant_subdir=variant_subdir, claims_dir=claims_dir,
                asset_root=asset_root, asset_category=asset_category, voice_plan=voice_plan,
                export_scripts=export_scripts, force_overwrite=force_overwrite,
            )
            records.extend(recs)
            if recs and all(r.get("status") == "ok" for r in recs):
                ok += 1
            else:
                failed += 1
        _atomic_write_json(result_path, {"status": "ok", "ok": ok, "failed": failed, "records": records})
        _write_status_json(status_path, {"current": total, "total": total, "ok": ok, "failed": failed, "path": "", "done": True})
        print(f"{bundle_name} 完成：ok={ok} failed={failed} 累计 {len(records)} 个文件", flush=True)
        return 0
    except BaseException as e:
        print(f"{bundle_name} 失败：{type(e).__name__}: {e}", flush=True)
        try:
            _atomic_write_json(result_path, {"status": "worker-error", "ok": 0, "failed": 1, "records": [], "error": f"{type(e).__name__}: {e}"})
        except Exception:
            pass
        return 70


def _collect_recursive_dependency_names(row: dict, all_rows: Sequence[dict]):
    row_by_bundle = {str(r.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold(): r for r in all_rows if str(r.get("bundle", "")).strip()}
    out, seen, queue = [], set(), list(_parse_dependency_bundles(row))
    pos = 0
    while pos < len(queue):
        dep = queue[pos]
        pos += 1
        key = dep.casefold()
        if key in seen:
            continue
        seen.add(key)
        out.append(dep)
        dep_row = row_by_bundle.get(key)
        if dep_row:
            queue.extend(_parse_dependency_bundles(dep_row))
    return out

# ---------------------------- Parallel Export UI ----------------------------

_export_thread_slot_lock = threading.Lock()
_export_thread_slot_map = {}
_export_next_slot = 1


def _export_slot() -> int:
    global _export_next_slot
    ident = threading.get_ident()
    with _export_thread_slot_lock:
        if ident not in _export_thread_slot_map:
            _export_thread_slot_map[ident] = _export_next_slot
            _export_next_slot += 1
        return _export_thread_slot_map[ident]


class ExportLiveUI:
    def __init__(self, total_jobs: int, workers: int):
        self.total = total_jobs
        self.workers = workers
        self.lock = threading.Lock()
        self.slots = {}
        self.status_paths = {}
        self.completed = 0
        self.failed_jobs = 0
        self.stop_event = threading.Event()
        self.renderer = threading.Thread(target=self._loop, daemon=True)

    def register(self, job_idx: int, slot: int, status_path: Path, bundle: str, label: str = ""):
        with self.lock:
            self.slots[slot] = {"job_idx": job_idx, "bundle": bundle, "label": label or bundle, "status": "active"}
            self.status_paths[job_idx] = status_path

    def finish(self, slot: int, success: bool):
        with self.lock:
            if slot in self.slots:
                self.slots[slot]["status"] = "done" if success else "failed"
            self.completed += 1
            if not success:
                self.failed_jobs += 1

    def log(self, message: str):
        """Live line for the surrounding console (renderer repaints over it)."""
        text = str(message or "").rstrip()
        if text:
            print(text)

    def start(self):
        self.renderer.start()

    def stop(self):
        self.stop_event.set()
        self.renderer.join(timeout=2)
        self.render()
        print()

    def _loop(self):
        while not self.stop_event.is_set():
            self.render()
            self.stop_event.wait(0.12)

    def render(self):
        with self.lock:
            slots = {k: dict(v) for k, v in self.slots.items()}
            status_paths = dict(self.status_paths)
            completed = self.completed
            failed_jobs = self.failed_jobs
        clear_screen()
        ui_title("Export", f"主 bundle {self.total:,} | 并发 worker {self.workers} | 每个 bundle 独立子进程")
        print(f"完成 {completed:,}/{self.total:,} | worker 失败 {failed_jobs:,}")
        print()
        for slot in range(1, self.workers + 1):
            info = slots.get(slot)
            if not info:
                print(f"E{slot:02d} 空闲")
                continue
            st = _read_json_tolerant(status_paths.get(info["job_idx"], Path("__missing__")), default={}, retries=1) or {}
            cur, tot = int(st.get("current", 0) or 0), int(st.get("total", 0) or 0)
            ok, fail = int(st.get("ok", 0) or 0), int(st.get("failed", 0) or 0)
            name = info.get("label") or PurePosixPath(str(st.get("path", "")).replace("\\", "/")).name or info["bundle"]
            pct = cur * 100 / tot if tot else 0.0
            bar_w = 20
            filled = int(bar_w * min(100, pct) / 100)
            bar = "█" * filled + "░" * (bar_w - filled)
            print(f"E{slot:02d} [{bar}] {pct:6.2f}% {cur:>5}/{tot:<5} OK {ok:<5} ERR {fail:<4} {truncate(name, 48)}")


def run_export_subprocess(info: dict, ui: ExportLiveUI):
    slot = _export_slot()
    label = info.get("label") or info["bundle"]
    ui.register(info["job_idx"], slot, Path(info["status_path"]), info["bundle"], info.get("label", ""))
    log_path = Path(info["log_path"])
    with log_path.open("wb") as logf:
        env = dict(os.environ)
        # The worker's progress lines must arrive as UTF-8 even on a GBK console.
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        proc = subprocess.Popen(
            [sys.executable, "-u", str(Path(__file__).resolve()), "--_export-worker", str(info["job_path"])],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, cwd=str(Path(__file__).resolve().parent), env=env,
            **_no_window_kwargs(),
        )
        def pump():
            # Stream worker output as it happens: a 15 MB bundle must not look frozen.
            assert proc.stdout is not None
            for raw in proc.stdout:
                logf.write(raw)
                logf.flush()
                text = raw.decode("utf-8", "replace").rstrip()
                if not text:
                    continue
                log = getattr(ui, "log", None)
                if callable(log):
                    try:
                        log(f"{label} | {text}")
                    except Exception:
                        pass
        reader = threading.Thread(target=pump, daemon=True)
        reader.start()
        code = proc.wait()
        reader.join(timeout=2)
    ui.finish(slot, code == 0)
    return code, info


def verify_downloaded_dependencies(rows: Sequence[dict], records: Sequence[dict]):
    available = {str(r.get("original_bundle", "")).casefold() for r in records if r.get("status") in {"downloaded", "exists"}}
    expected, uncertain = set(), 0
    for row in rows:
        deps = _parse_dependency_bundles(row)
        expected.update(x.casefold() for x in deps)
        try:
            count = int(str(row.get("max_dependency_bundle_count", "") or "0"))
        except ValueError:
            count = 0
        if count > 1 and not deps:
            uncertain += 1
    missing = sorted(x for x in expected if x not in available)
    return not missing, missing, uncertain



def _manifest_bundle_key(value: str) -> str:
    return str(value or "").replace("\\", "/").rsplit("/", 1)[-1].casefold()


def _safe_export_manifest_path(export_root: Path, value: str) -> Path | None:
    """Resolve a manifest output path only if it remains inside export_root."""
    value = str(value or "").strip().replace("\\", "/")
    if not value:
        return None
    rel = PurePosixPath(value)
    if rel.is_absolute() or any(part in {"", ".", ".."} for part in rel.parts):
        return None
    root = export_root.resolve()
    candidate = root.joinpath(*rel.parts).resolve()
    try:
        candidate.relative_to(root)
    except ValueError:
        return None
    return candidate



def _files_have_same_content(left: Path, right: Path) -> bool:
    try:
        if left.stat().st_size != right.stat().st_size:
            return False
        h1 = hashlib.sha256()
        h2 = hashlib.sha256()
        with left.open("rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                h1.update(chunk)
        with right.open("rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                h2.update(chunk)
        return h1.digest() == h2.digest()
    except OSError:
        return False


def repair_existing_exports(
    export_root: Path, manifest_root: Path, catalog_rows: Sequence[dict], layout: str,
    session: SessionLog | None = None,
) -> dict:
    """Re-route existing manifest-tracked exports using current classification rules.

    This one-time repair operation is intended for output created by earlier GUI
    versions. Only files listed as successful in an export manifest are touched;
    untracked files are preserved. Collisions never overwrite different content.
    """
    if layout not in {"character", "original", "id"}:
        raise ValueError(f"不支持的导出布局：{layout}")
    root = export_root.resolve()
    root.mkdir(parents=True, exist_ok=True)
    catalog_by_bundle = {}
    for row in catalog_rows:
        key = _manifest_bundle_key(row.get("bundle", ""))
        if key:
            catalog_by_bundle[key] = row
    variants = build_variant_subdirs(catalog_rows, layout)
    set_voice_plan(catalog_rows)

    manifest_paths = set()
    if manifest_root.exists():
        manifest_paths.update(path for path in manifest_root.rglob("*export_manifest.csv") if path.is_file())
    # If the user points a newer GUI at an older version's exported_assets,
    # also inspect the sibling logs/ directory from that older project. This
    # avoids requiring the user to guess and reconfigure both paths manually.
    adjacent_logs = root.parent / "logs"
    try:
        same_log_root = adjacent_logs.resolve() == manifest_root.resolve()
    except OSError:
        same_log_root = adjacent_logs == manifest_root
    if not same_log_root and adjacent_logs.is_dir():
        manifest_paths.update(path for path in adjacent_logs.rglob("*export_manifest.csv") if path.is_file())
    legacy_manifest = root / "export_manifest.csv"
    if legacy_manifest.is_file():
        manifest_paths.add(legacy_manifest)

    def read_rows(path: Path):
        try:
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                return list(csv.DictReader(f))
        except (OSError, UnicodeError, csv.Error):
            return []

    # De-duplicate repeated historical manifest entries by existing source path;
    # newest manifest entry wins. If multiple bundles claim the same physical
    # path, skip it as ambiguous instead of moving the wrong file.
    entries_by_source = defaultdict(list)
    ordered_manifests = sorted(manifest_paths, key=lambda p: (p.stat().st_mtime_ns if p.exists() else 0, str(p)))
    for manifest_path in ordered_manifests:
        try:
            mtime = manifest_path.stat().st_mtime_ns
        except OSError:
            mtime = 0
        for row in read_rows(manifest_path):
            if str(row.get("status", "")).casefold() != "ok":
                continue
            source = _safe_export_manifest_path(root, row.get("exported_path", ""))
            if not source or not source.is_file():
                continue
            entries_by_source[source].append((mtime, row))

    result = {"moved": 0, "duplicate_removed": 0, "unchanged": 0, "missing_metadata": 0, "ambiguous": 0, "skipped": 0, "pruned_dirs": 0}
    moved_from_dirs = set()
    repaired_manifest_rows = []
    root_resolved = root.resolve()
    for source, historical_entries in sorted(entries_by_source.items(), key=lambda item: (len(item[0].parts), str(item[0]))):
        bundle_keys = {_manifest_bundle_key(row.get("bundle", "")) for _, row in historical_entries}
        bundle_keys.discard("")
        if len(bundle_keys) > 1:
            result["ambiguous"] += 1
            continue
        _, record = max(historical_entries, key=lambda item: item[0])
        bundle = str(record.get("bundle", "") or "").replace("\\", "/").rsplit("/", 1)[-1]
        bundle_key = _manifest_bundle_key(bundle)
        row = catalog_by_bundle.get(bundle_key)
        if row is None:
            result["missing_metadata"] += 1
            row = {"bundle": bundle, "id": "", "version": "", "asset_root": "", "category": ""}
        asset_path = str(record.get("asset_path", "") or "")
        try:
            source_rel = _safe_container_relative_path(asset_path)
        except (ValueError, OSError):
            # Synthetic/legacy records can lack a valid source path. Use the
            # previously exported leaf while keeping classification conservative.
            source_rel = PurePosixPath(source.name)
        source_rel = source_rel.with_name(source.name)
        # Older exports sometimes stored ch_<costume> / <costume> folders in the
        # physical output path even though the manifest's Unity asset_path only
        # recorded the leaf object path. Preserve that meaningful folder while
        # flattening the obsolete HighQuality wrapper around it.
        if layout == "character":
            _feature_id, costume_id = _character_id_parts(
                str(row.get("id", "") or ""), bundle, source_rel
            )
            if costume_id:
                allowed = {costume_id.casefold(), f"ch_{costume_id}".casefold()}
                source_parts_folded = {part.casefold() for part in source_rel.parts[:-1]}
                if not (source_parts_folded & allowed):
                    try:
                        physical_parts = source.relative_to(root).parts[:-1]
                    except ValueError:
                        physical_parts = ()
                    # The first numeric costume occurrence is the archive root;
                    # a later occurrence indicates the intentional child folder.
                    costume_positions = [i for i, part in enumerate(physical_parts)
                                         if part.casefold() == costume_id.casefold()]
                    family = ""
                    if len(costume_positions) >= 2:
                        family = physical_parts[costume_positions[-1]]
                    else:
                        for part in reversed(physical_parts):
                            if part.casefold() == f"ch_{costume_id}".casefold():
                                family = part
                                break
                    if family:
                        source_rel = PurePosixPath(family, source_rel.name)
        # Quality is never part of the path any more: HighQuality is the default
        # and LowQuality is skipped at download time. Only a real content variant
        # (Adults / General) or a planned semantic version may become a folder.
        variant = variants.get(bundle_key, "")
        if variant and _quality_token(variant, ""):
            variant = ""
        target_rel = _route_export_path(
            source_rel, layout,
            str(row.get("id", "") or ""), variant,
            bundle_name=bundle,
            asset_type=str(record.get("type", "") or ""),
            asset_root=str(row.get("asset_root", "") or ""),
            asset_category=str(row.get("category", "") or ""),
        )
        target = root.joinpath(*target_rel.parts).resolve()
        try:
            target.relative_to(root_resolved)
        except ValueError:
            result["skipped"] += 1
            continue
        if source.resolve() == target:
            result["unchanged"] += 1
            repaired_row = dict(record)
            repaired_row["exported_path"] = target.relative_to(root_resolved).as_posix()
            repaired_row["status"] = "ok"
            repaired_manifest_rows.append(repaired_row)
            continue

        destination = target
        try:
            if destination.exists():
                if _files_have_same_content(source, destination):
                    source.unlink()
                    result["duplicate_removed"] += 1
                    moved_from_dirs.add(source.parent)
                    repaired_row = dict(record)
                    repaired_row["exported_path"] = destination.relative_to(root_resolved).as_posix()
                    repaired_row["status"] = "ok"
                    repaired_manifest_rows.append(repaired_row)
                    continue
                stem, ext = posixpath.splitext(target.name)
                digest = hashlib.sha1(bundle.casefold().encode("utf-8", "surrogatepass")).hexdigest()[:8]
                counter = 1
                while True:
                    suffix = digest if counter == 1 else f"{digest}_{counter}"
                    candidate = target.with_name(f"{stem}__{suffix}{ext}")
                    if not candidate.exists():
                        destination = candidate
                        break
                    if _files_have_same_content(source, candidate):
                        source.unlink()
                        result["duplicate_removed"] += 1
                        moved_from_dirs.add(source.parent)
                        repaired_row = dict(record)
                        repaired_row["exported_path"] = candidate.relative_to(root_resolved).as_posix()
                        repaired_row["status"] = "ok"
                        repaired_manifest_rows.append(repaired_row)
                        destination = None
                        break
                    counter += 1
                if destination is None:
                    continue
            destination.parent.mkdir(parents=True, exist_ok=True)
            source.replace(destination)
            result["moved"] += 1
            moved_from_dirs.add(source.parent)
            repaired_row = dict(record)
            repaired_row["exported_path"] = destination.relative_to(root_resolved).as_posix()
            repaired_row["status"] = "ok"
            repaired_manifest_rows.append(repaired_row)
            if session:
                session.log(f"repair export path: {source.relative_to(root)} -> {destination.relative_to(root)}")
        except OSError as exc:
            result["skipped"] += 1
            if session:
                session.log(f"repair export path skipped: {source}: {exc}")

    # Prune only directories affected by moved files and known empty quality typo
    # folders; arbitrary user-created empty directories are left untouched.
    dirs_to_prune = set()
    for directory in moved_from_dirs:
        parent = directory
        while parent != root_resolved:
            try:
                parent.relative_to(root_resolved)
            except ValueError:
                break
            dirs_to_prune.add(parent)
            parent = parent.parent
    for directory in root_resolved.rglob("*"):
        if directory.is_dir() and directory.name.casefold() in {"highquality_", "lowquality_"}:
            dirs_to_prune.add(directory)
            parent = directory.parent
            while parent != root_resolved:
                try:
                    parent.relative_to(root_resolved)
                except ValueError:
                    break
                dirs_to_prune.add(parent)
                parent = parent.parent
    for directory in sorted(dirs_to_prune, key=lambda p: len(p.parts), reverse=True):
        try:
            directory.rmdir()
            result["pruned_dirs"] += 1
        except OSError:
            pass

    if session and repaired_manifest_rows:
        # Keep repaired outputs traceable for future stale-path reconciliation.
        # The new manifest points only at the final, current paths, while older
        # manifests remain intact as an audit trail.
        repair_manifest = session.root / "repair_export_manifest.csv"
        try:
            with repair_manifest.open("w", encoding="utf-8-sig", newline="") as mf:
                writer = csv.DictWriter(mf, fieldnames=EXPORT_MANIFEST_FIELDS, extrasaction="ignore")
                writer.writeheader()
                writer.writerows(repaired_manifest_rows)
            session.log(f"repair manifest written: {repair_manifest} ({len(repaired_manifest_rows)} records)")
        except OSError as exc:
            session.log(f"repair manifest write failed: {repair_manifest}: {exc}")

    if session:
        session.log("existing export repair: " + ", ".join(f"{key}={value}" for key, value in result.items()))
    return result


def reconcile_stale_export_paths(
    export_root: Path, manifest_root: Path, current_manifest: Path,
    successfully_reexported_bundles: set[str], session: SessionLog | None = None,
) -> tuple[int, int]:
    """Remove stale paths tracked by older manifests for fully re-exported bundles.

    This is deliberately conservative: a bundle is reconciled only if every
    exported object succeeded in the current round. It only removes paths listed
    in an older export manifest and never touches output belonging to a bundle
    that was not completely re-exported. Empty legacy directories are pruned.
    """
    clean_bundles = {_manifest_bundle_key(x) for x in successfully_reexported_bundles if x}
    if not clean_bundles:
        return 0, 0
    current_manifest_resolved = current_manifest.resolve()
    current_paths_by_bundle = defaultdict(set)
    prior_rows = []
    unprocessed_references = set()
    manifests = set()
    if manifest_root.exists():
        manifests.update(p for p in manifest_root.rglob("*export_manifest.csv") if p.is_file())
    legacy_export_manifest = export_root / "export_manifest.csv"
    if legacy_export_manifest.is_file():
        manifests.add(legacy_export_manifest)

    def read_manifest(path: Path):
        try:
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                return list(csv.DictReader(f))
        except (OSError, UnicodeError, csv.Error):
            return []

    current_rows = read_manifest(current_manifest)
    for row in current_rows:
        if str(row.get("status", "")).casefold() != "ok":
            continue
        key = _manifest_bundle_key(row.get("bundle", ""))
        dest = _safe_export_manifest_path(export_root, row.get("exported_path", ""))
        if key and dest:
            current_paths_by_bundle[key].add(dest)

    for manifest_path in manifests:
        try:
            if manifest_path.resolve() == current_manifest_resolved:
                continue
        except OSError:
            continue
        for row in read_manifest(manifest_path):
            key = _manifest_bundle_key(row.get("bundle", ""))
            dest = _safe_export_manifest_path(export_root, row.get("exported_path", ""))
            if not key or not dest or str(row.get("status", "")).casefold() != "ok":
                continue
            if key in clean_bundles:
                prior_rows.append((key, dest))
            else:
                # Do not delete a path still used by an unprocessed bundle.
                unprocessed_references.add(dest)

    all_current_paths = set().union(*current_paths_by_bundle.values()) if current_paths_by_bundle else set()
    stale_paths = set()
    for key, dest in prior_rows:
        if (
            dest not in current_paths_by_bundle.get(key, set())
            and dest not in all_current_paths
            and dest not in unprocessed_references
        ):
            stale_paths.add(dest)

    removed_files = 0
    root = export_root.resolve()
    dirs_to_prune = set()
    for dest in sorted(stale_paths, key=lambda p: len(p.parts), reverse=True):
        try:
            if dest.is_file():
                dest.unlink()
                removed_files += 1
                parent = dest.parent
                while parent != root:
                    try:
                        parent.relative_to(root)
                    except ValueError:
                        break
                    dirs_to_prune.add(parent)
                    parent = parent.parent
                if session:
                    session.log(f"removed stale export path after re-export: {dest}")
        except OSError as exc:
            if session:
                session.log(f"stale export path cleanup failed: {dest}: {exc}")

    # Empty directories named HighQuality_ / LowQuality_ are a known artifact
    # from older classifier builds. Prune these only when empty; never delete
    # arbitrary empty folders that may be intentionally maintained by the user.
    for directory in root.rglob("*"):
        if directory.is_dir() and directory.name.casefold() in {"highquality_", "lowquality_"}:
            dirs_to_prune.add(directory)
            parent = directory.parent
            while parent != root:
                try:
                    parent.relative_to(root)
                except ValueError:
                    break
                dirs_to_prune.add(parent)
                parent = parent.parent

    removed_dirs = 0
    for directory in sorted(dirs_to_prune, key=lambda p: len(p.parts), reverse=True):
        try:
            directory.rmdir()
            removed_dirs += 1
        except OSError:
            pass
    if session and (removed_files or removed_dirs):
        session.log(f"stale export cleanup: removed {removed_files} obsolete files and {removed_dirs} empty directories")
    return removed_files, removed_dirs


def export_parallel(direct_rows: Sequence[dict], all_rows: Sequence[dict], download_records: Sequence[dict], output_dir: Path, export_root: Path, layout: str, workers: int, session: SessionLog, round_no: int, export_scripts: bool = True, force_overwrite: bool = False):
    local_by_bundle = {
        str(r.get("original_bundle", "")).replace("\\", "/").rsplit("/", 1)[-1].casefold(): output_dir / str(r.get("local_file", ""))
        for r in download_records if r.get("status") in {"downloaded", "exists"}
    }
    variant_subdirs = build_variant_subdirs(direct_rows, layout)
    voice_plan = set_voice_plan(all_rows)
    jobs = []
    for row in direct_rows:
        bundle = str(row.get("bundle", "")).replace("\\", "/").rsplit("/", 1)[-1]
        primary = local_by_bundle.get(bundle.casefold())
        if not primary or not primary.is_file():
            continue
        dep_paths, seen = [], set()
        for dep in _collect_recursive_dependency_names(row, all_rows):
            p = local_by_bundle.get(dep.casefold())
            if p and p.is_file() and str(p).casefold() not in seen:
                seen.add(str(p).casefold())
                dep_paths.append(p)
        jobs.append((row, bundle, primary, dep_paths))
    if not jobs:
        raise RuntimeError("没有可供 Export 的主 bundle")
    export_root.mkdir(parents=True, exist_ok=True)
    work = session.export_work(round_no)
    _rmtree_retry(work)
    work.mkdir(parents=True, exist_ok=True)
    claims_dir = work / "claims"
    claims_dir.mkdir(parents=True, exist_ok=True)
    manifest = session.export_manifest(round_no)
    fail_log = session.export_failures(round_no)
    fail_log.unlink(missing_ok=True)
    infos = []
    for idx, (row, bundle, primary, deps) in enumerate(jobs, 1):
        token = f"job_{idx:05d}"
        job_path = work / f"{token}.json"
        status_path = work / f"{token}.status.json"
        result_path = work / f"{token}.result.json"
        log_path = work / f"{token}.worker.log"
        spec = {
            "primary_path": str(primary), "dependency_paths": [str(x) for x in deps],
            "export_root": str(export_root), "asset_root": str(row.get("asset_root", "") or ""),
            "asset_category": str(row.get("category", "") or ""),
            "asset_id": str(row.get("id", "") or ""), "variant_subdir": variant_subdirs.get(bundle.casefold(), ""),
            "layout": layout, "claims_dir": str(claims_dir), "bundle": bundle,
            "voice_plan": _voice_plan_entry(row, voice_plan),
            "export_scripts": bool(export_scripts),
            "force_overwrite": bool(force_overwrite),
            "status_path": str(status_path), "result_path": str(result_path),
        }
        job_path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        infos.append({"job_idx": idx, "row": row, "bundle": bundle, "label": bundle_display_label(row, bundle), "job_path": str(job_path), "status_path": str(status_path), "result_path": str(result_path), "log_path": str(log_path)})
    max_workers = max(1, min(workers, len(infos)))
    global _export_thread_slot_map, _export_next_slot
    _export_thread_slot_map, _export_next_slot = {}, 1
    ui = ExportLiveUI(len(infos), max_workers)
    ui.start()
    total_ok = total_failed = 0
    cleanable_bundles = set()
    with manifest.open("w", encoding="utf-8-sig", newline="") as mf:
        writer = csv.DictWriter(mf, fieldnames=EXPORT_MANIFEST_FIELDS)
        writer.writeheader()
        with ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="EXP") as pool:
            futures = [pool.submit(run_export_subprocess, info, ui) for info in infos]
            for fut in as_completed(futures):
                code, info = fut.result()
                result = _read_json_tolerant(Path(info["result_path"]), default=None, retries=6)
                if code == 0 and result and result.get("status") == "ok":
                    result_records = result.get("records", [])
                    writer.writerows(result_records)
                    mf.flush()
                    object_failed = int(result.get("failed", 0) or 0)
                    total_ok += int(result.get("ok", 0) or 0)
                    total_failed += object_failed
                    if result_records and object_failed == 0 and all(str(rec.get("status", "")).casefold() == "ok" for rec in result_records):
                        cleanable_bundles.add(_manifest_bundle_key(info["bundle"]))
                    _unlink_retry(Path(info["log_path"]))
                else:
                    total_failed += 1
                    err = str(result.get("error", "")) if result else ""
                    try:
                        worker_log = Path(info["log_path"]).read_text(encoding="utf-8", errors="replace")[-10000:]
                    except Exception:
                        worker_log = ""
                    with fail_log.open("a", encoding="utf-8") as f:
                        f.write(f"\n===== {info['bundle']} | exit={code} =====\n{err}\n{worker_log}\n")
                    writer.writerow({
                        "bundle": info["bundle"], "asset_path": str(info["row"].get("asset_root", "") or ""),
                        "exported_path": "", "type": "BundleWorker", "path_id": "", "mode": "isolated-worker-parallel",
                        "status": f"worker-failed: exit={code}; see {fail_log.name}",
                    })
                    mf.flush()
    ui.stop()
    try:
        removed_files, removed_dirs = reconcile_stale_export_paths(
            export_root, session.root.parent, manifest, cleanable_bundles, session,
        )
        if removed_files or removed_dirs:
            print(f"\n已清理旧版分类残留：{removed_files} 个旧文件、{removed_dirs} 个空目录")
    except Exception as cleanup_error:
        session.log(f"stale export path reconciliation skipped: {type(cleanup_error).__name__}: {cleanup_error}")
    _rmtree_retry(work)
    try:
        if fail_log.exists() and fail_log.stat().st_size == 0:
            _unlink_retry(fail_log)
    except OSError:
        pass
    return total_ok, total_failed, manifest, fail_log


def choose_export_layout(value=None) -> str:
    if value in {"original", "id"}:
        return value
    clear_screen()
    ui_title("Export 存放方式")
    print()
    print("  1  按角色特征 ID / 服饰 ID 分层（推荐）")
    print("     107700/1077004/ch_1077004/... 或 107700/1077004/1077004/...")
    print()
    print("  2  原始 Assets 路径")
    print("     保留原始资源目录分类")
    print()
    print("  3  按资源 ID 归档")
    print("     单版本：<id>/文件；多版本：<id>/HighQuality/文件")
    print()
    while True:
        c = input("请选择 [1/2/3，默认 1]：").strip()
        if c in {"", "1"}:
            return "character"
        if c == "2":
            return "original"
        if c == "3":
            return "id"


# ---------------------------- Interactive round / main ----------------------------

def run_download_round(args, rows, source: str, work_dir: Path, output_dir: Path, export_root: Path, logs_root: Path, session: SessionLog):
    while True:
        clear_screen()
        ui_title("Bundle 筛选 / 下载", f"数据源 {source} | 记录 {len(rows):,} | 下载线程 {args.workers} | Export线程 {args.export_workers}")
        print_query_help()
        print()
        q = input("请输入筛选条件（R重新准备 / Q退出）：").strip()
        if q.casefold() in {"q", "quit", "exit"}:
            return "quit"
        if q.casefold() in {"r", "reload"}:
            return "reload"
        if not q:
            continue
        direct = fuzzy_filter_rows(rows, q)
        if not direct:
            print("\n没有匹配结果。")
            wait_enter()
            continue
        if args.no_bundle_deps:
            matches = [dict(x) for x in direct]
            for x in matches:
                x["_selected_reason"] = "query"
            unresolved = []
        else:
            matches, unresolved = expand_with_dependencies(direct, rows)
        names = build_local_names(matches)
        if args.force:
            existing_records, need_network = [], list(zip([dict(x) for x in matches], names))
        else:
            existing_records, need_network = preflight_existing(matches, names, output_dir, logs_root, args.base_url)
        print_preview(q, direct, matches, unresolved, len(existing_records))
        if args.dry_run:
            wait_enter()
            continue
        print()
        c = input("Enter=开始下载 | B=返回筛选 | Q=退出：").strip().casefold()
        if c in {"q", "quit"}:
            return "quit"
        if c in {"b", "back"}:
            continue
        if c:
            continue
        round_no = session.next_round()
        records = list(existing_records)
        if need_network:
            ui = DownloadLiveUI(len(need_network), len(existing_records), args.workers)
            ui.start()
            with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="DL") as pool:
                futures = [
                    pool.submit(download_bundle_job, row, name, output_dir, args.base_url, ui, session, timeout=args.timeout, retries=args.retries, force=args.force)
                    for row, name in need_network
                ]
                for fut in as_completed(futures):
                    try:
                        records.append(fut.result())
                    except Exception as e:
                        session.log(f"download worker exception: {type(e).__name__}: {e}")
            ui.stop()
        records.sort(key=lambda r: str(r.get("local_file", "")).casefold())
        dl_manifest = session.download_manifest(round_no)
        write_download_manifest(dl_manifest, records)
        ok = sum(1 for r in records if r.get("status") == "downloaded")
        skipped = sum(1 for r in records if r.get("status") == "exists")
        failed = sum(1 for r in records if str(r.get("status", "")).startswith("failed"))
        cleaned = cleanup_temp(output_dir=output_dir, work_dir=work_dir)
        clear_screen()
        ui_title("下载完成", f"筛选：{q}")
        print(f"新下载     : {ok:,}")
        print(f"本地已存在 : {skipped:,}")
        print(f"失败       : {failed:,}")
        print(f"下载目录   : {output_dir}")
        print(f"下载清单   : {dl_manifest}")
        print(f"统一日志   : {session.root}")
        if cleaned:
            print(f"临时清理   : {len(cleaned):,} 项")
        do_export = args.export_assets
        if not args.no_export and not args.export_assets:
            print()
            do_export = ask_yes_no("是否 Export 本轮直接匹配资源？", default=False)
        if do_export:
            _complete, missing, uncertain = verify_downloaded_dependencies(matches, records)
            if missing:
                print(f"\n缺少 {len(missing)} 个依赖 bundle。")
                if not ask_yes_no("仍继续 Export？", default=False):
                    do_export = False
            if uncertain:
                print(f"注意：有 {uncertain} 条旧 CSV 记录无法完整确认依赖。")
        if do_export:
            if not ensure_export_dependencies(allow_install=not args.no_install_export_deps):
                print("Export 依赖未满足，跳过。")
            else:
                layout = choose_export_layout(args.export_layout)
                clear_screen()
                ui_title("Export", f"{'原 Assets 路径' if layout == 'original' else '按编号/版本归档'} | worker {args.export_workers}")
                try:
                    ex_ok, ex_failed, ex_manifest, ex_fail_log = export_parallel(direct, rows, records, output_dir, export_root, layout, args.export_workers, session, round_no)
                    cleaned2 = cleanup_temp(output_dir=output_dir, work_dir=work_dir)
                    clear_screen()
                    ui_title("Export 完成")
                    print(f"成功对象/项 : {ex_ok:,}")
                    print(f"失败对象/任务: {ex_failed:,}")
                    print(f"Export目录   : {export_root}")
                    print(f"Export清单   : {ex_manifest}")
                    if ex_fail_log.exists():
                        print(f"失败日志     : {ex_fail_log}")
                    print(f"统一日志目录 : {session.root}")
                    if cleaned2:
                        print(f"临时清理     : {len(cleaned2):,} 项")
                except Exception as e:
                    session.log(f"export exception: {type(e).__name__}: {e}")
                    print(f"\nExport 失败: {type(e).__name__}: {e}")
        print()
        print("Enter 继续下载    R 重新检查 CSV/catalog    Q 退出")
        c = input("请选择：").strip().casefold()
        if c in {"q", "quit"}:
            return "quit"
        if c in {"r", "reload"}:
            return "reload"
        continue


def build_parser():
    ap = argparse.ArgumentParser(description="Unity Addressables V7：20线程下载 + 20线程Export + AND/OR模糊路径筛选")
    ap.add_argument("queries", nargs="*", help="可选命令行筛选；双击 BAT 时使用交互界面")
    ap.add_argument("--csv")
    ap.add_argument("--catalog")
    ap.add_argument("--catalog-bundle-url", default=CATALOG_BUNDLE_URL)
    ap.add_argument("--base-url", default=DEFAULT_BUNDLE_BASE_URL)
    ap.add_argument("-o", "--output-dir", default="downloaded_bundles")
    ap.add_argument("--export-dir", default="exported_assets")
    ap.add_argument("--logs-dir", default="logs")
    ap.add_argument("--workers", type=int, default=DEFAULT_DOWNLOAD_WORKERS)
    ap.add_argument("--export-workers", type=int, default=DEFAULT_EXPORT_WORKERS)
    ap.add_argument("--timeout", type=int, default=60)
    ap.add_argument("--retries", type=int, default=3)
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--make-csv", action="store_true")
    ap.add_argument("--no-csv", action="store_true")
    ap.add_argument("--update-catalog", action="store_true")
    ap.add_argument("--no-update-prompt", action="store_true")
    ap.add_argument("--export", dest="export_assets", action="store_true")
    ap.add_argument("--no-export", action="store_true")
    ap.add_argument("--export-layout", choices=["character", "original", "id"])
    ap.add_argument("--no-install-export-deps", action="store_true")
    ap.add_argument("--no-bundle-deps", action="store_true")
    return ap


def commandline_once(args, rows, source, work_dir, output_dir, export_root, logs_root, session):
    query = ",".join(args.queries)
    direct = fuzzy_filter_rows(rows, query)
    if not direct:
        print(f"没有匹配: {query}")
        return 1
    if args.no_bundle_deps:
        matches = [dict(x) for x in direct]
        for x in matches:
            x["_selected_reason"] = "query"
        unresolved = []
    else:
        matches, unresolved = expand_with_dependencies(direct, rows)
    names = build_local_names(matches)
    if args.force:
        existing, network = [], list(zip([dict(x) for x in matches], names))
    else:
        existing, network = preflight_existing(matches, names, output_dir, logs_root, args.base_url)
    print_preview(query, direct, matches, unresolved, len(existing))
    if args.dry_run:
        return 0
    if not ask_yes_no("开始下载？", default=True):
        return 0
    round_no = session.next_round()
    records = list(existing)
    if network:
        ui = DownloadLiveUI(len(network), len(existing), args.workers)
        ui.start()
        with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="DL") as pool:
            futs = [pool.submit(download_bundle_job, row, name, output_dir, args.base_url, ui, session, timeout=args.timeout, retries=args.retries, force=args.force) for row, name in network]
            for f in as_completed(futs):
                records.append(f.result())
        ui.stop()
    records.sort(key=lambda r: str(r.get("local_file", "")).casefold())
    write_download_manifest(session.download_manifest(round_no), records)
    if args.export_assets and ensure_export_dependencies(not args.no_install_export_deps):
        export_parallel(direct, rows, records, output_dir, export_root, args.export_layout or "character", args.export_workers, session, round_no)
    cleanup_temp(output_dir=output_dir, work_dir=work_dir)
    return 0


def migrate_legacy_logs(output_dir: Path, export_root: Path, session: SessionLog) -> None:
    """把旧版散落在下载/Export目录里的日志移到本次统一日志目录。"""
    candidates = [
        output_dir / "download_manifest.csv",
        export_root / "export_manifest.csv",
        export_root / "export_failures.log",
    ]
    for src in candidates:
        if not src.is_file():
            continue
        dest = session.root / f"legacy_{src.name}"
        n = 1
        while dest.exists():
            n += 1
            dest = session.root / f"legacy_{n:02d}_{src.name}"
        try:
            shutil.move(str(src), str(dest))
            session.log(f"migrated legacy log: {src} -> {dest}")
        except Exception as e:
            session.log(f"legacy log migrate failed: {src}: {e}")
    old_work = export_root / ".export_work"
    if old_work.exists():
        _rmtree_retry(old_work)


def main(argv=None):
    args = build_parser().parse_args(argv)
    args.workers = max(1, int(args.workers))
    args.export_workers = max(1, int(args.export_workers))
    work_dir = Path.cwd().resolve()
    output_dir = Path(args.output_dir).expanduser()
    export_root = Path(args.export_dir).expanduser()
    logs_root = Path(args.logs_dir).expanduser()
    if not output_dir.is_absolute(): output_dir = work_dir / output_dir
    if not export_root.is_absolute(): export_root = work_dir / export_root
    if not logs_root.is_absolute(): logs_root = work_dir / logs_root
    output_dir, export_root, logs_root = output_dir.resolve(), export_root.resolve(), logs_root.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    logs_root.mkdir(parents=True, exist_ok=True)
    session = SessionLog(logs_root)
    session.log(f"start V{VERSION}, python={sys.version}")
    migrate_legacy_logs(output_dir, export_root, session)
    def exit_cleanup():
        try:
            cleanup_temp(output_dir=output_dir, work_dir=work_dir)
        except Exception:
            pass
    atexit.register(exit_cleanup)
    try:
        rows, source = prepare_mapping(args, work_dir, session)
    except Exception as e:
        session.log(f"prepare mapping failed: {type(e).__name__}: {e}")
        clear_screen()
        ui_title("准备失败")
        print(f"{type(e).__name__}: {e}")
        return 2
    if args.queries:
        return commandline_once(args, rows, source, work_dir, output_dir, export_root, logs_root, session)
    while True:
        action = run_download_round(args, rows, source, work_dir, output_dir, export_root, logs_root, session)
        if action == "quit":
            clear_screen()
            ui_title("已退出")
            print(f"日志：{session.root}")
            return 0
        if action == "reload":
            try:
                rows, source = prepare_mapping(args, work_dir, session)
            except Exception as e:
                session.log(f"reload failed: {type(e).__name__}: {e}")
                print(f"\n重新准备失败: {e}")
                wait_enter()


if __name__ == "__main__":
    if "--_export-worker" in sys.argv:
        try:
            i = sys.argv.index("--_export-worker")
            raise SystemExit(export_worker_main(Path(sys.argv[i + 1])))
        except BaseException as e:
            if isinstance(e, SystemExit):
                raise
            raise SystemExit(71)
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\n用户中断。")
        raise SystemExit(130)
