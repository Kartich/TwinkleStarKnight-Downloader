"""One-shot migration: move quality-collision exports into content folders.

Before this change a colliding file name was disambiguated with a
``__HighQuality_adult`` / ``__HighQuality_general`` suffix. Those files now
belong in a sibling ``Adults`` / ``General`` folder, so the names become clean
again. Only paths recorded in an export manifest are touched, and no file is
ever overwritten with different content.
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path
from pathlib import PurePosixPath

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
sys.path.insert(0, str(ROOT / "core"))

import smart_bundle_downloader_export_v7 as CORE  # noqa: E402

SUFFIX_RE = re.compile(r"^(?P<stem>.+)__(?P<suffix>[A-Za-z][A-Za-z0-9_]*)$")
HASH_SUFFIX_RE = re.compile(r"^(?P<stem>.+)__(?P<hash>[0-9a-fA-F]{8})(?:_(?P<n>\d+))?$")


def load_catalog():
    """Return ``{bundle hex prefix: catalog row}`` for every known bundle."""
    catalog = {}
    path = DATA_DIR / "bundle_id_mapping.csv"
    if not path.is_file():
        return catalog
    with path.open(encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            key = CORE._manifest_bundle_key(row.get("bundle", ""))
            if key:
                catalog[key] = row
    return catalog


def hash_suffix_plan(catalog, variants):
    """Re-route files whose name still carries an opaque ``__<bundle hash>``.

    These were written before the routing fix, when two different versions of
    one file name had nowhere to go. The hash is the bundle name's own hex
    prefix, so the catalog tells us which bundle produced each file and
    therefore which folder it belongs in now.
    """
    root = ROOT / "exported_assets"
    root_resolved = root.resolve()
    pairs = []
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        match = HASH_SUFFIX_RE.match(path.stem)
        if not match:
            continue
        digest = match.group("hash").casefold()
        row = None
        for key, candidate in catalog.items():
            if key.split(".")[0].startswith(digest):
                row = candidate
                break
        if row is None:
            continue
        bundle = str(row.get("bundle", "") or "").replace("\\", "/").rsplit("/", 1)[-1]
        bundle_key = CORE._manifest_bundle_key(bundle)
        leaf = match.group("stem") + path.suffix
        source_rel = PurePosixPath(
            str(row.get("asset_root", "") or "").replace("\\", "/"), leaf
        )
        target_rel = CORE._route_export_path(
            source_rel, "character", str(row.get("id", "") or ""),
            variants.get(bundle_key, ""),
            bundle_name=bundle,
            asset_type="Texture2D",
            asset_root=str(row.get("asset_root", "") or ""),
            asset_category=str(row.get("category", "") or ""),
        )
        target = root.joinpath(*target_rel.parts).resolve()
        try:
            target.relative_to(root_resolved)
        except ValueError:
            continue
        if target == path.resolve():
            continue
        pairs.append((path, target))
    return pairs


def plan_rows(manifest_paths):
    """Yield (source Path, target Path) pairs derived from manifest records."""
    root = ROOT / "exported_assets"
    root_resolved = root.resolve()
    catalog = {}
    for path in (DATA_DIR / "bundle_id_mapping.csv",):
        if not path.is_file():
            continue
        with path.open(encoding="utf-8-sig", newline="") as handle:
            for row in csv.DictReader(handle):
                key = CORE._manifest_bundle_key(row.get("bundle", ""))
                if key:
                    catalog[key] = row
    variants = CORE.build_variant_subdirs(list(catalog.values()), "character")

    seen = {}
    for manifest in manifest_paths:
        with manifest.open(encoding="utf-8-sig", newline="") as handle:
            for row in csv.DictReader(handle):
                if str(row.get("status", "")).casefold() != "ok":
                    continue
                exported = CORE._safe_export_manifest_path(root, row.get("exported_path", ""))
                if not exported or not exported.is_file():
                    continue
                seen[exported] = (manifest, row)

    for exported, (_manifest, row) in sorted(seen.items(), key=lambda item: str(item[0])):
        bundle = str(row.get("bundle", "") or "").replace("\\", "/").rsplit("/", 1)[-1]
        bundle_key = CORE._manifest_bundle_key(bundle)
        catalog_row = catalog.get(bundle_key) or {}
        try:
            source_rel = CORE._safe_container_relative_path(str(row.get("asset_path", "") or ""))
        except (ValueError, OSError):
            continue
        # The exported leaf may carry a collision suffix (``x__HighQuality_adult``
        # or ``x__deadbeef``). Strip it back to the real asset name so routing is
        # computed for the file the bundle actually contains.
        leaf_stem = exported.stem.split("__")[0]
        source_rel = source_rel.with_name(leaf_stem + exported.suffix)
        costume_id = str(catalog_row.get("id", "") or "")
        asset_root = str(catalog_row.get("asset_root", "") or "")
        variant = variants.get(bundle_key, "")
        target_rel = CORE._route_export_path(
            source_rel, "character", costume_id, variant,
            bundle_name=bundle,
            asset_type=str(row.get("type", "") or ""),
            asset_root=asset_root,
            asset_category=str(catalog_row.get("category", "") or ""),
        )
        target = root.joinpath(*target_rel.parts).resolve()
        try:
            target.relative_to(root_resolved)
        except ValueError:
            continue
        if target == exported:
            continue
        yield exported, target


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--apply", action="store_true", help="actually move files (default: dry run)")
    args = parser.parse_args(argv)

    catalog = load_catalog()
    variants = CORE.build_variant_subdirs(list(catalog.values()), "character")
    manifests = sorted((ROOT / "logs").glob("*/round_001_export_manifest.csv"))

    pairs = list(plan_rows(manifests)) if manifests else []
    hash_pairs = hash_suffix_plan(catalog, variants)
    # Manifest-driven moves come first; the hash pass only adds files that no
    # manifest ever recorded (older exports predate the manifest format).
    seen_sources = {source for source, _target in pairs}
    pairs.extend((source, target) for source, target in hash_pairs if source not in seen_sources)

    moved = collisions = 0
    planned_targets = set()
    for source, target in pairs:
        if target in planned_targets and target.exists() and not CORE._files_have_same_content(source, target):
            collisions += 1
            print(f"COLLIDE  {source.relative_to(ROOT)}  ->  {target.relative_to(ROOT)}")
            continue
        if target.exists() and not CORE._files_have_same_content(source, target):
            collisions += 1
            print(f"COLLIDE  {source.relative_to(ROOT)}  ->  {target.relative_to(ROOT)}")
            continue
        planned_targets.add(target)
        if args.apply:
            target.parent.mkdir(parents=True, exist_ok=True)
            if target.exists():
                source.unlink()
            else:
                source.replace(target)
            moved += 1
        else:
            print(f"MOVE     {source.relative_to(ROOT)}  ->  {target.relative_to(ROOT)}")
            moved += 1
    print(f"\n{'applied' if args.apply else 'dry-run'}: {moved} moved, {collisions} real collisions")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
