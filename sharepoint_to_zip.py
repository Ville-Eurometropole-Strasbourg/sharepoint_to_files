#!/usr/bin/env python3
"""
Pack one site (with its subsites) or one document library, as extracted on
disk by sharepoint_extractor, into a ZIP archive with a manifest.json.

Usage:
    python sharepoint_to_zip.py --root <root> --site <site> [options]
"""

import argparse
import csv
import hashlib
import io
import json
import os
import re
import sys
import time
import zipfile
from datetime import datetime, timezone

GENERATOR = {"name": "sharepoint_to_zip", "version": "0.1.0"}
MANIFEST_VERSION = 1

META = ".meta.json"
VERSIONS = ".versions.json"
HISTORY = ".history"
PART = ".spx-part"
EXCLUDED_SUFFIXES = (PART, ".tmp")
LIBRARY_ROOT_FILES = {"_schema_columns.json", ".state.json", "download_summary.json"}

CHUNK_SIZE = 1024 * 1024
ZIP_MIN_DATE = (1980, 1, 1, 0, 0, 0)
ZIP_MAX_DATE = (2107, 12, 31, 23, 59, 59)

EXIT_OK, EXIT_ERROR, EXIT_USAGE, EXIT_MISSING = 0, 1, 2, 3


class UsageError(Exception):
    pass


class LayoutError(Exception):
    pass


def read_json(path, error):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except ValueError:
        raise LayoutError(error) from None


def check_name(value, option):
    if value in ("", ".", "..") or any(c in value for c in ("/", os.sep, "\0")):
        raise UsageError(f"invalid {option}: '{value}'")


def url_key(server_relative_url):
    return server_relative_url.rstrip("/").lower()


def load_site(root_dir, slug):
    path = os.path.join(root_dir, slug, "site_metadata.json")
    if not os.path.isfile(path):
        raise LayoutError(f"site folder '{slug}' has no site_metadata.json")
    data = read_json(path, f"site folder '{slug}': unreadable site_metadata.json")
    if (
        not isinstance(data, dict)
        or not isinstance(data.get("ServerRelativeUrl"), str)
        or not data.get("Url")
    ):
        raise LayoutError(
            f"site folder '{slug}': site_metadata.json without ServerRelativeUrl or Url"
        )
    return {
        "slug": slug,
        "dir": os.path.join(root_dir, slug),
        "arc": f"sites/{slug}",
        "server_relative_url": data["ServerRelativeUrl"],
        "url": data["Url"],
        "title": data.get("Title"),
        "parent": None,
    }


def find_subsites(root_dir, top):
    """Subsites of top at any depth, sorted by URL, and the count of ignored folders."""
    prefix = url_key(top["server_relative_url"]) + "/"
    subsites, ignored = [], 0
    for name in sorted(os.listdir(root_dir)):
        if name == top["slug"] or not os.path.isdir(os.path.join(root_dir, name)):
            continue
        if not os.path.isfile(os.path.join(root_dir, name, "site_metadata.json")):
            ignored += 1
            continue
        site = load_site(root_dir, name)
        if url_key(site["server_relative_url"]).startswith(prefix):
            subsites.append(site)
    subsites.sort(key=lambda s: url_key(s["server_relative_url"]))
    for site in subsites:
        key = url_key(site["server_relative_url"])
        ancestors = [
            a
            for a in [top] + subsites
            if key.startswith(url_key(a["server_relative_url"]) + "/")
        ]
        closest = max(ancestors, key=lambda a: len(url_key(a["server_relative_url"])))
        site["parent"] = closest["slug"]
    return subsites, ignored


def list_tree(top):
    """Paths relative to top, with '/', of the regular files under it, sorted."""
    paths = []
    for dirpath, dirnames, filenames in os.walk(top):
        dirnames.sort()
        rel_dir = os.path.relpath(dirpath, top)
        for name in sorted(filenames):
            if not os.path.isfile(os.path.join(dirpath, name)):
                continue
            if rel_dir == ".":
                paths.append(name)
            else:
                paths.append(rel_dir.replace(os.sep, "/") + "/" + name)
    return paths


def label_key(entry):
    match = re.fullmatch(r"(\d+)\.(\d+)", entry["label"])
    return (0, int(match[1]), int(match[2])) if match else (1, 0, 0)


def missing_entry(site, kind, path, reason):
    return {"site": site["slug"], "kind": kind, "path": path, "reason": reason}


def load_versions(path, where):
    data = read_json(path, f"{where}: unreadable .versions.json")
    if (
        not isinstance(data, dict)
        or not isinstance(data.get("history"), list)
        or not all(
            isinstance(h, dict) and isinstance(h.get("label"), str)
            for h in data["history"]
        )
    ):
        raise LayoutError(f"{where}: .versions.json not in the expected layout")
    return data


def scan_container(site, kind, name, prefix, rels):
    """
    Add the files, versions, missing and undescribed entries of one library
    or one list's attachments to site. rels: paths inside the container.
    Returns the paths, relative to the site, described by the extraction.
    """
    where = f"site '{site['slug']}', " + (
        f"library '{name}'" if kind == "library_file" else f"list '{name}'"
    )

    def arc(rel):
        return f"{site['arc']}/{prefix}/{rel}"

    def src(rel):
        return os.path.join(site["dir"], *prefix.split("/"), *rel.split("/"))

    sidecars = set()
    for rel in sorted(rels, key=len, reverse=True):
        if rel.endswith(META) and rel + META not in sidecars:
            sidecars.add(rel)
    used = set(sidecars)

    for meta_rel in sorted(sidecars):
        target = meta_rel[: -len(META)]
        meta = read_json(src(meta_rel), f"{where}: unreadable .meta.json")
        expected = target if kind == "library_file" else f"attachments/{target}"
        if not isinstance(meta, dict) or meta.get("_relative_path") != expected:
            raise LayoutError(f"{where}: .meta.json not in the expected layout")
        if meta.get("FileSystemObjectType") == 1:
            continue

        versions = {}
        versions_rel = target + VERSIONS
        if (
            kind == "library_file"
            and versions_rel in rels
            and versions_rel + META not in sidecars
        ):
            versions = load_versions(src(versions_rel), where)
            used.add(versions_rel)
        current = versions.get("current")
        current_author = current.get("author") if isinstance(current, dict) else None

        entry = None
        if target in rels:
            used.add(target)
            entry = {
                "site": site["slug"],
                "kind": kind,
                "container": name,
                "path": arc(target),
                "relative_path": target,
                "meta": arc(meta_rel),
                "size": None,
                "sha256": None,
                "created": meta.get("Created"),
                "modified": meta.get("Modified"),
                "author": meta.get("Author"),
                "editor": meta.get("Editor") or current_author or None,
                "versions": [],
            }
            site["files"].append(entry)
            site["targets"][entry["path"]] = entry
        else:
            reason = (
                "incomplete_download" if target + PART in rels else "not_downloaded"
            )
            site["missing"].append(missing_entry(site, "file", arc(target), reason))

        ext = os.path.splitext(target)[1]
        for h in sorted(versions.get("history", []), key=label_key):
            history_rel = f"{target}{HISTORY}/{h['label']}{ext}"
            if history_rel not in rels:
                site["missing"].append(
                    missing_entry(site, "version", arc(history_rel), "not_downloaded")
                )
                continue
            used.add(history_rel)
            size = h.get("size")
            if isinstance(size, int) and os.path.getsize(src(history_rel)) != size:
                site["missing"].append(
                    missing_entry(
                        site, "version", arc(history_rel), "incomplete_download"
                    )
                )
                continue
            if entry is None:
                continue
            version = {
                "label": h["label"],
                "path": arc(history_rel),
                "created": h.get("created"),
                "author": h.get("author"),
                "comment": h.get("comment"),
                "size": None,
                "sha256": None,
            }
            entry["versions"].append(version)
            site["targets"][version["path"]] = version

    for rel in sorted(rels - used):
        if rel.endswith(EXCLUDED_SUFFIXES):
            continue
        if kind == "library_file" and rel in LIBRARY_ROOT_FILES:
            continue
        site["undescribed"].append({"site": site["slug"], "path": arc(rel)})
    return {f"{prefix}/{rel}" for rel in used}


def scan_lists(site, present):
    for path in sorted(present):
        parts = path.split("/")
        if len(parts) != 3 or parts[0] != "lists" or parts[2] != "items.json":
            continue
        where = f"site '{site['slug']}', list '{parts[1]}'"
        csv_rel = f"lists/{parts[1]}/items.csv"
        if csv_rel in present:
            raise LayoutError(
                f"{site['slug']}/{csv_rel} exists on disk and would clash with the"
                " generated CSV"
            )
        records = read_json(
            os.path.join(site["dir"], *parts), f"{where}: unreadable items.json"
        )
        if not isinstance(records, list) or not all(
            isinstance(r, dict) for r in records
        ):
            raise LayoutError(f"{where}: items.json not in the expected layout")
        site["csv"][path] = (f"{site['arc']}/{csv_rel}", records)
        site["lists"].append(
            {
                "site": site["slug"],
                "title": parts[1],
                "json": f"{site['arc']}/{path}",
                "csv": f"{site['arc']}/{csv_rel}",
                "rows": len(records),
            }
        )


def scan_site(site, library):
    if library is None:
        paths = list_tree(site["dir"])
    else:
        lib_dir = os.path.join(site["dir"], "documents", library)
        paths = ["site_metadata.json"] + [
            f"documents/{library}/{p}" for p in list_tree(lib_dir)
        ]
    present = set(paths)

    containers = {}
    for path in paths:
        parts = path.split("/")
        if len(parts) >= 3 and parts[0] == "documents":
            key = ("library_file", parts[1], f"documents/{parts[1]}")
            rel = "/".join(parts[2:])
        elif len(parts) >= 4 and parts[0] == "lists" and parts[2] == "attachments":
            key = ("list_attachment", parts[1], f"lists/{parts[1]}/attachments")
            rel = "/".join(parts[3:])
        else:
            continue
        containers.setdefault(key, set()).add(rel)

    site.update(files=[], missing=[], undescribed=[], lists=[], csv={}, targets={})
    described = set()
    for (kind, name, prefix), rels in sorted(containers.items()):
        described |= scan_container(site, kind, name, prefix, rels)
    if library is None:
        scan_lists(site, present)

    site["copied"] = [
        p
        for p in paths
        if not p.endswith(EXCLUDED_SUFFIXES) or p in described or p + META in present
    ]


def zip_date(mtime):
    return min(max(tuple(time.gmtime(mtime))[:6], ZIP_MIN_DATE), ZIP_MAX_DATE)


def new_info(arcname, mtime, compression):
    info = zipfile.ZipInfo(arcname, zip_date(mtime))
    info.compress_type = compression
    info.external_attr = 0o644 << 16
    return info


def add_file(zf, src, arcname, compression, with_hash):
    """Stream src into the archive. Returns its size and SHA-256 (or None)."""
    info = zipfile.ZipInfo.from_file(src, arcname, strict_timestamps=False)
    info.date_time = zip_date(os.stat(src).st_mtime)
    info.compress_type = compression
    digest = hashlib.sha256() if with_hash else None
    size = 0
    with open(src, "rb") as source, zf.open(info, "w", force_zip64=True) as target:
        while chunk := source.read(CHUNK_SIZE):
            target.write(chunk)
            size += len(chunk)
            if digest is not None:
                digest.update(chunk)
    return size, digest.hexdigest() if digest is not None else None


def csv_cell(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, str):
        return value
    if isinstance(value, list):
        return "; ".join(
            (
                json.dumps(v, ensure_ascii=False)
                if isinstance(v, (dict, list))
                else csv_cell(v)
            )
            for v in value
        )
    return json.dumps(value, ensure_ascii=False)


def add_csv(zf, arcname, records, mtime, compression):
    columns = list(dict.fromkeys(key for record in records for key in record))
    info = new_info(arcname, mtime, compression)
    with io.TextIOWrapper(
        zf.open(info, "w", force_zip64=True), encoding="utf-8-sig", newline=""
    ) as text:
        writer = csv.writer(text, delimiter=";")
        if columns:
            writer.writerow(columns)
        for record in records:
            writer.writerow([csv_cell(record.get(c)) for c in columns])


def build_manifest(source, sites):
    files = [f for s in sites for f in s["files"]]
    versions = [v for f in files for v in f["versions"]]
    manifest = {
        "manifest_version": MANIFEST_VERSION,
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "generator": GENERATOR,
        "source": source,
        "sites": [
            {
                "slug": s["slug"],
                "dir": s["arc"],
                "server_relative_url": s["server_relative_url"],
                "url": s["url"],
                "title": s["title"],
                "parent": s["parent"],
            }
            for s in sites
        ],
        "files": files,
        "lists": [entry for s in sites for entry in s["lists"]],
        "missing": [entry for s in sites for entry in s["missing"]],
        "undescribed": [entry for s in sites for entry in s["undescribed"]],
    }
    manifest["totals"] = {
        "sites": len(sites),
        "files": len(files),
        "versions": len(versions),
        "lists": len(manifest["lists"]),
        "missing": len(manifest["missing"]),
        "undescribed": len(manifest["undescribed"]),
        "bytes": sum(e["size"] for e in files + versions),
    }
    return manifest


def write_archive(zip_path, source, sites, store, with_hash):
    compression = zipfile.ZIP_STORED if store else zipfile.ZIP_DEFLATED
    part_path = zip_path + ".part"
    try:
        with zipfile.ZipFile(
            part_path, "w", compression, allowZip64=True, strict_timestamps=False
        ) as zf:
            for site in sites:
                for rel in site["copied"]:
                    src = os.path.join(site["dir"], *rel.split("/"))
                    arcname = f"{site['arc']}/{rel}"
                    entry = site["targets"].get(arcname)
                    size, digest = add_file(
                        zf, src, arcname, compression, with_hash and entry is not None
                    )
                    if entry is not None:
                        entry["size"], entry["sha256"] = size, digest
                    if rel in site["csv"]:
                        csv_arcname, records = site["csv"][rel]
                        mtime = os.stat(src).st_mtime
                        add_csv(zf, csv_arcname, records, mtime, compression)
            manifest = build_manifest(source, sites)
            data = json.dumps(manifest, ensure_ascii=False, indent=2).encode("utf-8")
            zf.writestr(new_info("manifest.json", time.time(), compression), data)
    except BaseException:
        if os.path.exists(part_path):
            os.remove(part_path)
        raise
    os.replace(part_path, zip_path)
    return data, manifest


def write_bytes_atomic(path, data):
    part_path = path + ".part"
    with open(part_path, "wb") as f:
        f.write(data)
    os.replace(part_path, path)


def parse_args(argv):
    parser = argparse.ArgumentParser(
        description="Pack an extracted SharePoint site or library into a ZIP archive."
    )
    parser.add_argument("--root", required=True, help="root name of the extraction")
    parser.add_argument("--site", required=True, help="site folder name")
    parser.add_argument("--library", help="pack only this document library")
    parser.add_argument("--no-subsites", action="store_true", help="skip subsites")
    parser.add_argument(
        "--input",
        default=os.environ.get("SPX_OUTPUT_DIR") or "./discovery_output",
        help="extractor output folder",
    )
    parser.add_argument("--output", default=".", help="folder for the archive")
    parser.add_argument(
        "--allow-missing", action="store_true", help="write even if files are missing"
    )
    parser.add_argument("--store", action="store_true", help="store, no compression")
    parser.add_argument("--no-hash", action="store_true", help="skip SHA-256")
    return parser.parse_args(argv)


def run(args):
    check_name(args.root, "--root")
    check_name(args.site, "--site")
    if args.library is not None:
        check_name(args.library, "--library")

    input_dir = os.path.realpath(args.input)
    output_dir = os.path.realpath(args.output)
    if not os.path.isdir(output_dir):
        raise UsageError("output folder not found")
    if os.path.commonpath([input_dir, output_dir]) == input_dir:
        raise UsageError("the output folder must not be inside the input folder")
    root_dir = os.path.join(input_dir, "extraction", args.root)
    if not os.path.isdir(root_dir):
        raise UsageError(f"root '{args.root}' not found in the input folder")
    if not os.path.isdir(os.path.join(root_dir, args.site)):
        raise UsageError(f"site folder '{args.site}' not found")
    if args.library is not None and not os.path.isdir(
        os.path.join(root_dir, args.site, "documents", args.library)
    ):
        raise UsageError(f"library '{args.library}' not found in site '{args.site}'")

    top = load_site(root_dir, args.site)
    sites, ignored = [top], 0
    if args.library is None and not args.no_subsites:
        subsites, ignored = find_subsites(root_dir, top)
        sites += subsites

    for site in sites:
        scan_site(site, args.library)
        name = (
            site["slug"] if args.library is None else f"{site['slug']}/{args.library}"
        )
        missing_files = sum(1 for m in site["missing"] if m["kind"] == "file")
        print(
            f"{name}: {len(site['files'])} files, "
            f"{sum(len(f['versions']) for f in site['files'])} versions, "
            f"{len(site['lists'])} lists, "
            f"{len(site['missing'])} missing ({missing_files} files, "
            f"{len(site['missing']) - missing_files} versions), "
            f"{len(site['undescribed'])} undescribed"
        )
    if ignored:
        print(f"{ignored} folder(s) without site_metadata.json ignored")

    missing = sum(len(s["missing"]) for s in sites)
    if missing and not args.allow_missing:
        print(
            f"refused: {missing} missing file(s) or version(s), "
            "use --allow-missing to write the archive anyway",
            file=sys.stderr,
        )
        return EXIT_MISSING

    base = f"{args.root}_{args.site}"
    if args.library is not None:
        base += f"_{args.library}"
    source = {
        "root": args.root,
        "site": args.site,
        "scope": "site" if args.library is None else "library",
        "library": args.library,
        "include_subsites": args.library is None and not args.no_subsites,
    }
    zip_path = os.path.join(output_dir, base + ".zip")
    data, manifest = write_archive(
        zip_path, source, sites, args.store, not args.no_hash
    )
    write_bytes_atomic(os.path.join(output_dir, base + ".manifest.json"), data)
    totals = manifest["totals"]
    print(
        f"written: {base}.zip ({totals['sites']} sites, {totals['files']} files, "
        f"{totals['versions']} versions, {totals['lists']} lists, "
        f"{totals['missing']} missing, {totals['bytes']} bytes)"
    )
    return EXIT_OK


def main(argv=None):
    args = parse_args(argv)
    try:
        return run(args)
    except UsageError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_USAGE
    except LayoutError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_ERROR
    except OSError as exc:
        print(f"error: {exc.strerror or type(exc).__name__}", file=sys.stderr)
        return EXIT_ERROR


if __name__ == "__main__":
    sys.exit(main())
