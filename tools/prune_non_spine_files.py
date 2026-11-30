"""Delete Unity plumbing that a Spine archive never needs.

Materials (``.mat``), shaders (``.shader``) and the ScriptableObject blobs sitting
next to a skeleton (``*_SkeletonData.asset`` / ``*_Atlas.asset``) are renderer
settings for the Unity runtime only. A Spine viewer opens three files: ``.skel``,
``.atlas`` and the ``.png`` textures those atlases reference.

Script transcripts (``*.book.txt`` / ``*.chapter.txt``) and voice lines
(``voice_lines.csv``) are generated artefacts, not Unity objects, so they are
never touched here.

    python tools/prune_non_spine_files.py            # dry run
    python tools/prune_non_spine_files.py --apply    # delete
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_EXPORT_ROOT = PROJECT_ROOT / "exported_assets"

# Only these suffixes are considered Unity plumbing.
PLUMBING_SUFFIXES = {".mat", ".shader", ".asset"}
# Generated artefacts that must survive even though they use a listed suffix.
KEEP_NAME_SUFFIXES = (".book.asset", ".chapter.asset")


def is_plumbing(path: Path) -> bool:
    suffix = path.suffix.casefold()
    if suffix not in PLUMBING_SUFFIXES:
        return False
    lowered = path.name.casefold()
    return not lowered.endswith(KEEP_NAME_SUFFIXES)


def prune(export_root: Path, apply: bool) -> dict:
    removed = {"files": 0, "bytes": 0, "dirs": 0}
    by_suffix: dict[str, int] = {}
    for path in sorted(export_root.rglob("*")):
        if not path.is_file() or not is_plumbing(path):
            continue
        size = path.stat().st_size
        by_suffix[path.suffix.casefold()] = by_suffix.get(path.suffix.casefold(), 0) + 1
        removed["files"] += 1
        removed["bytes"] += size
        if apply:
            path.unlink()
    if apply:
        # Directories that only ever held plumbing are now empty; drop them.
        for directory in sorted((p for p in export_root.rglob("*") if p.is_dir()), key=lambda p: len(p.parts), reverse=True):
            try:
                next(directory.iterdir())
            except StopIteration:
                directory.rmdir()
                removed["dirs"] += 1
            except OSError:
                pass
    removed["by_suffix"] = by_suffix
    return removed


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Remove .mat/.shader/.asset plumbing from a Spine export.")
    parser.add_argument("export_root", nargs="?", default=str(DEFAULT_EXPORT_ROOT))
    parser.add_argument("--apply", action="store_true", help="actually delete (default is a dry run)")
    args = parser.parse_args()

    root = Path(args.export_root)
    if not root.is_dir():
        print(f"目录不存在：{root}")
        return 2

    result = prune(root, args.apply)
    verb = "已删除" if args.apply else "将删除"
    print(f"{verb} {result['files']} 个文件 / {result['bytes'] / 1048576:.2f} MB")
    for suffix, count in sorted(result["by_suffix"].items(), key=lambda kv: -kv[1]):
        print(f"  {count:6d}  {suffix}")
    if args.apply:
        print(f"顺带清理空目录 {result['dirs']} 个")
    else:
        print("（未改动任何文件；加 --apply 执行删除）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
