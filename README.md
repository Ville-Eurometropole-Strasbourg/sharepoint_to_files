# SharePoint to ZIP

Packs one site (with its subsites) or one document library, as extracted on disk by [sharepoint_extractor](https://github.com/Ville-Eurometropole-Strasbourg/sharepoint_extractor), into a single ZIP archive with a `manifest.json` that describes every file, version, list and site in it.

It reads the extractor's output only: no SharePoint call, no network, and nothing is written under the extraction folder.

The archive is meant to be read by other tools (e.g. an import into Nextcloud) through its manifest, without knowing the extractor's layout.

## Requirements

- Python 3.10 or later, standard library only.
- An extraction made by `sharepoint_extractor` (layout in [Input](#input)). For the authors and creation dates of the current files, run its `enrich_file_meta.py` on the site first; without it they are `null` in the manifest.

## Usage

```bash
python sharepoint_to_zip.py --root <root> --site <site> [options]
```

| Option | Default | Description |
|---|---|---|
| `--root` | required | Root name (`SPX_ROOT_NAME` of the extraction). |
| `--site` | required | Site folder name under `extraction/<root>/` (`_root` for the root site). |
| `--library` | none | Pack only this document library of the site (folder name under `documents/`). No subsites, lists, pages or permissions. |
| `--no-subsites` | off | Pack the site without its subsites. |
| `--input` | `$SPX_OUTPUT_DIR`, else `./discovery_output` | Extractor output folder. |
| `--output` | `.` | Folder where the archive is written. |
| `--allow-missing` | off | Write the archive even when files are missing (see [Missing files](#missing-files)). |
| `--store` | off | Store files without compression (faster; most office and media files are already compressed). |
| `--no-hash` | off | Skip SHA-256 (`sha256` is then `null`). |

Examples:

```bash
# A site and all its subsites
python sharepoint_to_zip.py --root wiescol --site sicoronavirus

# One library only
python sharepoint_to_zip.py --root wiescol --site sicoronavirus --library Documents
```

Output:

- `<root>_<site>.zip`, or `<root>_<site>_<library>.zip` with `--library`;
- a copy of its manifest next to it, `<root>_<site>.manifest.json` (or `<root>_<site>_<library>.manifest.json`), to check an archive without opening it.

The archive is written to `<name>.zip.part`, then renamed once complete: a file under its final name is always complete.

Exit codes: `0` archive written, `1` error (including an input refused, see [Input](#input)), `2` invalid arguments (including a root, site or library folder that does not exist, and an output folder inside the input folder), `3` refused because files are missing.

Console output is limited to names of sites and libraries and counts, never file contents or field values.

## Input

The layout written by `sharepoint_extractor`:

```
<input>/extraction/<root>/<site>/
├── site_metadata.json
├── permissions.json
├── documents/<library>/
│   ├── _schema_columns.json
│   ├── <folders>/<folder>.meta.json        folder (FileSystemObjectType = 1)
│   ├── <folders>/<file>                    binary
│   ├── <folders>/<file>.meta.json
│   ├── <folders>/<file>.versions.json
│   └── <folders>/<file>.history/<label><ext>
├── lists/<list>/
│   ├── items.json, _schema_columns.json, items_versions.json
│   └── attachments/<item id>/<file>        + <file>.meta.json
└── pages/
```

A site folder without `site_metadata.json`, or whose files do not follow this layout (output of an older extractor version), is refused with an error naming the folder.

### Subsites

Subsite folders sit next to their parent under `extraction/<root>/`, not inside it, and their folder name does not always contain the parent's. A site's subsites are found through `ServerRelativeUrl` in each `site_metadata.json`: every site whose URL starts with the site's URL followed by `/` (case-insensitive), at any depth. Each subsite's `parent` is the closest of these ancestors. For the root site (`ServerRelativeUrl` `/`), every other site of the root is a subsite.

Folders under `extraction/<root>/` without `site_metadata.json` (left by sites the extractor could not reach) are ignored while looking for subsites, and their number is printed.

## Archive layout

```
<root>_<site>.zip
├── manifest.json
└── sites/
    ├── <site>/            the site folder, as on disk
    └── <subsite>/         each subsite, flat, as on disk
```

- Each site folder is copied as it is, with two exceptions: incomplete downloads (`*.spx-part`) and temporary files (`*.tmp`) are left out. Such a file is still copied when the extraction describes it: a SharePoint file whose own name ends with `.spx-part` or `.tmp` (it has its own `.meta.json`), or a past version of such a file in its `.history/`.
- Each list gets an `items.csv` next to its `items.json`, written in the archive only. A site folder that already holds a `lists/<list>/items.csv` is refused (code `1`) with an error giving its path relative to `extraction/<root>/`.
- Sites stay flat, as on disk: nesting a subsite inside its parent could clash with the parent's own folders (a subsite named `documents`). The hierarchy is given by `parent` in the manifest.
- Each entry keeps the modification date of its file on disk (the extractor sets it to the server's `Modified`), written in UTC so that the archive is the same on any host. ZIP dates have no time zone and a 2-second precision: the reference dates are those of the manifest.
- Paths use `/` and UTF-8 names. Archives over 4 GB use ZIP64.

With `--library`, the archive holds `sites/<site>/site_metadata.json` and `sites/<site>/documents/<library>/` only.

### List CSV

- UTF-8 with BOM, `;` separator, every value quoted when needed (RFC 4180), so that it opens as is in Excel set to French.
- One row per item of `items.json`, one column per key, in order of first appearance.
- Multiple values (JSON arrays) are joined with `; `; objects, and objects or arrays inside an array, are written as JSON; `null` is an empty cell, as is a key missing from an item.
- Booleans are written `true` / `false`, numbers as in JSON (`1.5`, not `1,5`), strings as they are.

## Manifest

`manifest.json`, UTF-8, at the root of the archive.

```json
{
  "manifest_version": 1,
  "generated_at": "2026-12-14T10:00:00+00:00",
  "generator": {"name": "sharepoint_to_zip", "version": "0.1.0"},
  "source": {
    "root": "wiescol",
    "site": "sicoronavirus",
    "scope": "site",
    "library": null,
    "include_subsites": true
  },
  "sites": [
    {
      "slug": "sicoronavirus",
      "dir": "sites/sicoronavirus",
      "server_relative_url": "/.../sicoronavirus",
      "url": "https://.../sicoronavirus",
      "title": "...",
      "parent": null
    }
  ],
  "files": [
    {
      "site": "sicoronavirus",
      "kind": "library_file",
      "container": "Documents",
      "path": "sites/sicoronavirus/documents/Documents/Folder/report.docx",
      "relative_path": "Folder/report.docx",
      "meta": "sites/sicoronavirus/documents/Documents/Folder/report.docx.meta.json",
      "size": 48213,
      "sha256": "...",
      "created": "2020-06-15T08:12:00Z",
      "modified": "2020-06-18T14:03:00Z",
      "author": {"login_name": "...", "title": "..."},
      "editor": {"login_name": "...", "title": "..."},
      "versions": [
        {
          "label": "1.0",
          "path": "sites/sicoronavirus/documents/Documents/Folder/report.docx.history/1.0.docx",
          "created": "2020-06-15T08:12:00",
          "author": {"login_name": "...", "title": "..."},
          "comment": null,
          "size": 41002,
          "sha256": "..."
        }
      ]
    }
  ],
  "lists": [
    {
      "site": "sicoronavirus",
      "title": "Annonces",
      "json": "sites/sicoronavirus/lists/Annonces/items.json",
      "csv": "sites/sicoronavirus/lists/Annonces/items.csv",
      "rows": 1
    }
  ],
  "missing": [
    {
      "site": "sicoronavirus",
      "kind": "file",
      "path": "sites/sicoronavirus/documents/Documents/other.pdf",
      "reason": "not_downloaded"
    }
  ],
  "undescribed": [
    {
      "site": "sicoronavirus",
      "path": "sites/sicoronavirus/documents/Documents/notes.txt"
    }
  ],
  "totals": {
    "sites": 6,
    "files": 38,
    "versions": 22,
    "lists": 9,
    "missing": 0,
    "undescribed": 0,
    "bytes": 123456789
  }
}
```

### Fields

`sites[]`: one entry per site in the archive, the packed site first, then its subsites sorted by `server_relative_url` (case-insensitive), so a parent comes before its children.

| Field | Source |
|---|---|
| `slug` | Site folder name on disk. |
| `dir` | Folder in the archive. |
| `server_relative_url`, `url`, `title` | `ServerRelativeUrl`, `Url`, `Title` of `site_metadata.json`. |
| `parent` | `slug` of the closest ancestor in the archive, `null` for the packed site. |

`files[]`: one entry per current file on disk, library files and list attachments. Folders (`FileSystemObjectType` = 1) are not listed: their `.meta.json` are in the archive.

- A file whose binary is not on disk is not listed: it is in `missing[]`. Its past versions are still checked: the absent ones are in `missing[]`, those on disk are copied into the archive but listed neither in `files[]` nor in `undescribed[]`.
- A SharePoint file whose own name ends with `.meta.json` is listed like any other: a `.meta.json` is read as metadata unless it has its own `.meta.json`. Readers should find metadata through `meta`, not by file name.

| Field | Source |
|---|---|
| `kind` | `library_file` or `list_attachment`. |
| `container` | Library folder name, or list folder name for an attachment. |
| `path` | Binary in the archive. |
| `relative_path` | Path inside the library, or `<item id>/<file>` for an attachment. |
| `meta` | Its `.meta.json` in the archive. |
| `size` | Size of the file on disk (not `FileSizeDisplay`, which differs for some formats). |
| `sha256` | SHA-256 of the file, computed while it is written to the archive. `null` with `--no-hash`. |
| `created`, `author` | `Created`, `Author` of the `.meta.json` (added by `enrich_file_meta.py`), else `null`. |
| `modified` | `Modified` of the `.meta.json`. |
| `editor` | `Editor` of the `.meta.json`, else `current.author` of the `.versions.json`, else `null`. |
| `versions` | Past versions from `history` of the `.versions.json`, oldest first, whose binary is on disk with the expected size; `[]` without history. The current version is the file itself. |

`versions[]`: `label`, `created`, `author`, `comment` from the `.versions.json`; `path`, `size`, `sha256` of the binary in `<file>.history/`.

- Oldest first means sorted by label as `major.minor` numbers (`2.0` before `10.0`). Equal labels keep the order of the `.versions.json`; labels of another form come last, in that order.
- `author` objects (in `files[]` and `versions[]`) are copied as the extractor wrote them: `login_name`, `title`, and in `.versions.json` also `email`. Any of them may be `null`.

`lists[]`: one entry per `lists/<list>/items.json`. `rows` is the number of items.

`missing[]`: what the extraction describes but is not on disk.

| `kind` | `reason` | Meaning |
|---|---|---|
| `file` | `not_downloaded` | `.meta.json` without its binary. |
| `file` | `incomplete_download` | Only a `<file>.spx-part` exists. |
| `version` | `not_downloaded` | Version in `.versions.json` without its binary in `.history/`. |
| `version` | `incomplete_download` | Binary in `.history/` whose size differs from the version's `size` in `.versions.json` (download interrupted). |

`undescribed[]`: files of a library or of a list's attachments that are in the archive but described by no `.meta.json` (for example a file overwritten on disk by another one's metadata). Each entry has `site` and `path`; the console prints their count.

`totals`: number of entries of `sites`, `files`, `versions` (of all files), `lists`, `missing` and `undescribed`; `bytes` is the sum of `size` of `files[]` and of their `versions[]`, the volume of content (the size of the archive itself is read on disk).

Dates are kept as the extractor wrote them (strings), not converted.

### Missing files

The extractor writes metadata first and downloads binaries in a separate step, so an extracted site may have no binaries at all. By default, the archive is not written if `missing` is not empty: the script prints the counts per site and exits with code `3`. With `--allow-missing`, it is written and `missing` lists what is absent.

### Compatibility

`manifest_version` changes whenever a field is removed or changes meaning. Adding a field does not change it. A reader must refuse a `manifest_version` it does not know.

## Development

```bash
python3 -m unittest discover -s tests
black .
```

Tests build a fake extraction in a temporary folder and make no network call. One of them packs over 65,535 entries, so that the archive needs ZIP64. `SPX_ZIP_SLOW_TESTS=1` also runs the packing of a sparse file over 4 GB: it takes no disk space but reads and compresses 4 GB.