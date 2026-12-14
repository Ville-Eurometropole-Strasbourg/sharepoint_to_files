import contextlib
import csv
import hashlib
import io
import json
import os
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import sharepoint_to_zip  # noqa: E402

ROOT = "r"
OLD_MTIME = 315_000_000  # 1979-12-25 UTC
KNOWN_MTIME = 1_592_230_320  # 2020-06-15 14:12:00 UTC
PERSON_A = {"login_name": "i:0#.w|a", "title": "A", "email": "a@example.org"}
PERSON_B = {"login_name": "i:0#.w|b", "title": "B", "email": None}
SECRET = "CONFIDENTIAL-CONTENT"


def write(path, data, mtime=None):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if not isinstance(data, bytes):
        data = json.dumps(data, ensure_ascii=False).encode("utf-8")
    with open(path, "wb") as f:
        f.write(data)
    if mtime is not None:
        os.utime(path, (mtime, mtime))


def file_meta(rel, **extra):
    return {
        "ID": 1,
        "FileLeafRef": rel.rsplit("/", 1)[-1],
        "FileSystemObjectType": 0,
        "_relative_path": rel,
        **extra,
    }


class Extraction:
    """A fake extractor output under a temporary folder."""

    def __init__(self, base):
        self.input = os.path.join(base, "input")
        self.output = os.path.join(base, "output")
        self.root_dir = os.path.join(self.input, "extraction", ROOT)
        os.makedirs(self.output)

    def site(self, slug, url):
        write(
            os.path.join(self.root_dir, slug, "site_metadata.json"),
            {
                "ServerRelativeUrl": url,
                "Url": "https://host" + url,
                "Title": f"Title {slug}",
            },
        )
        return os.path.join(self.root_dir, slug)

    def library_file(self, site_dir, library, rel, content=None, **meta):
        lib = os.path.join(site_dir, "documents", library)
        write(os.path.join(lib, rel + ".meta.json"), file_meta(rel, **meta))
        if content is not None:
            write(os.path.join(lib, rel), content)
        return os.path.join(lib, rel)

    def snapshot(self):
        result = {}
        for dirpath, _, filenames in os.walk(self.input):
            for name in filenames:
                path = os.path.join(dirpath, name)
                st = os.stat(path)
                with open(path, "rb") as f:
                    result[path] = (st.st_mtime_ns, f.read())
        return result


def build_full(base):
    """
    Sites: a (/a/site), child (/A/Site/sub), grandchild (/a/site/sub/deep),
    site2 (/a/site2, a neighbour), empty (no site_metadata.json).
    """
    ex = Extraction(base)
    a = ex.site("a", "/a/site")
    child = ex.site("child", "/A/Site/sub")
    ex.site("grandchild", "/a/site/sub/deep")
    ex.site("site2", "/a/site2")
    os.makedirs(os.path.join(ex.root_dir, "empty"))
    write(os.path.join(a, "permissions.json"), {"x": 1})
    write(os.path.join(a, "pages", "Home.aspx"), b"<html></html>")

    lib = os.path.join(a, "documents", "Documents")
    write(os.path.join(lib, "_schema_columns.json"), [])
    write(os.path.join(lib, ".state.json"), {"format": 3})
    write(
        os.path.join(lib, "Folder.meta.json"),
        {
            "FileSystemObjectType": 1,
            "_relative_path": "Folder",
            "FileLeafRef": "Folder",
        },
    )
    report = ex.library_file(
        a,
        "Documents",
        "Folder/report.docx",
        SECRET.encode() + b" report",
        Created=None,
        Author=None,
        Modified="2020-06-18T14:03:00Z",
    )
    os.utime(report, (KNOWN_MTIME, KNOWN_MTIME))
    write(
        report + ".versions.json",
        {
            "current": {"label": "3.0", "author": PERSON_B},
            "history": [
                {"label": "2.0", "size": 4, "created": "c2", "author": PERSON_A},
                {"label": "10.0", "size": 5, "created": "c10", "author": PERSON_A},
                {"label": "1.0", "size": 3, "created": "c1", "author": PERSON_A},
                {"label": "1.5", "size": 3, "created": "c15", "author": PERSON_A},
            ],
        },
    )
    write(report + ".history/1.0.docx", b"one")
    write(report + ".history/2.0.docx", b"twoo")
    write(report + ".history/10.0.docx", b"tenxx")
    write(report + ".meta.json.tmp", b"partial meta")

    other = ex.library_file(
        a, "Documents", "other.txt", b"other", Author=PERSON_A, Editor=PERSON_A
    )
    write(other + ".versions.json", {"history": [{"label": "1.0", "size": 10}]})
    write(other + ".history/1.0.txt", b"short")

    ex.library_file(a, "Documents", "nobin.pdf")
    partial = ex.library_file(a, "Documents", "partial.pdf")
    write(partial + ".spx-part", b"half")
    ex.library_file(a, "Documents", "données é.txt", "contenu é".encode())
    ex.library_file(a, "Documents", "real.meta.json", b'{"user": "file"}')
    ex.library_file(a, "Documents", "keep.tmp", b"kept")
    old = ex.library_file(a, "Documents", "old.txt", b"old")
    os.utime(old, (OLD_MTIME, OLD_MTIME))
    write(os.path.join(lib, "orphan.bin"), b"orphan")

    list_dir = os.path.join(a, "lists", "Annonces")
    write(
        os.path.join(list_dir, "items.json"),
        [
            {
                "Id": 1,
                "Title": 'x; "y"',
                "Tags": ["a", "b"],
                "Lookup": {"k": "v"},
                "Empty": None,
                "Flag": True,
                "Ratio": 1.5,
            },
            {"Id": 2, "New": "n"},
        ],
    )
    write(os.path.join(list_dir, "_schema_columns.json"), [])
    att = os.path.join(list_dir, "attachments", "1")
    write(
        os.path.join(att, "pj.txt.meta.json"),
        {"FileName": "pj.txt", "ItemId": 1, "_relative_path": "attachments/1/pj.txt"},
    )
    write(os.path.join(att, "pj.txt"), b"attachment")

    ex.library_file(child, "Docs", "c.txt", b"child file")
    return ex


class Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.base = self._tmp.name

    def run_tool(self, ex, *args, site="a"):
        argv = ["--root", ROOT, "--site", site, "--input", ex.input]
        argv += ["--output", ex.output, *args]
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = sharepoint_to_zip.main(argv)
        return code, out.getvalue(), err.getvalue()

    def open_zip(self, ex, name):
        zf = zipfile.ZipFile(os.path.join(ex.output, name))
        self.addCleanup(zf.close)
        manifest = json.loads(zf.read("manifest.json"))
        names = set(zf.namelist())
        versions = [v for f in manifest["files"] for v in f["versions"]]
        for entry in manifest["files"]:
            self.assertIn(entry["path"], names)
            self.assertIn(entry["meta"], names)
        for version in versions:
            self.assertIn(version["path"], names)
        self.assertFalse(
            {v["path"] for v in versions} & {m["path"] for m in manifest["missing"]}
        )
        self.assertEqual(manifest["totals"]["versions"], len(versions))
        return zf, manifest

    def assert_hashes_match(self, zf, manifest):
        """Read every file and version back from the archive, in chunks."""
        entries = list(manifest["files"])
        entries += [v for f in manifest["files"] for v in f["versions"]]
        for entry in entries:
            digest, size = hashlib.sha256(), 0
            with zf.open(entry["path"]) as f:
                while chunk := f.read(1024 * 1024):
                    digest.update(chunk)
                    size += len(chunk)
            self.assertEqual(entry["size"], size, entry["path"])
            self.assertEqual(entry["sha256"], digest.hexdigest(), entry["path"])
        return entries


class FullSiteTest(Base):
    def setUp(self):
        super().setUp()
        self.ex = build_full(self.base)
        self.before = self.ex.snapshot()
        self.code, self.out, self.err = self.run_tool(self.ex, "--allow-missing")
        self.zf, self.manifest = self.open_zip(self.ex, "r_a.zip")
        self.names = set(self.zf.namelist())
        self.files = {f["path"]: f for f in self.manifest["files"]}

    def test_exit_code_and_input_untouched(self):
        self.assertEqual(self.code, 0)
        self.assertEqual(self.ex.snapshot(), self.before)
        self.assertFalse(os.path.exists(os.path.join(self.ex.output, "r_a.zip.part")))

    def test_sites_and_parents(self):
        sites = [(s["slug"], s["parent"]) for s in self.manifest["sites"]]
        self.assertEqual(sites, [("a", None), ("child", "a"), ("grandchild", "child")])
        self.assertEqual(self.manifest["sites"][1]["dir"], "sites/child")
        self.assertIn("sites/child/documents/Docs/c.txt", self.names)
        self.assertFalse(any(n.startswith("sites/site2/") for n in self.names))
        self.assertIn("1 folder(s) without site_metadata.json ignored", self.out)
        self.assertEqual(
            self.manifest["source"],
            {
                "root": "r",
                "site": "a",
                "scope": "site",
                "library": None,
                "include_subsites": True,
            },
        )

    def test_folder_not_in_files(self):
        self.assertIn("sites/a/documents/Documents/Folder.meta.json", self.names)
        self.assertNotIn("sites/a/documents/Documents/Folder", self.files)
        self.assertNotIn("Folder", [f["relative_path"] for f in self.manifest["files"]])

    def test_missing(self):
        lib = "sites/a/documents/Documents/"
        missing = {
            (m["kind"], m["path"], m["reason"]) for m in self.manifest["missing"]
        }
        self.assertEqual(
            missing,
            {
                ("file", lib + "nobin.pdf", "not_downloaded"),
                ("file", lib + "partial.pdf", "incomplete_download"),
                (
                    "version",
                    lib + "Folder/report.docx.history/1.5.docx",
                    "not_downloaded",
                ),
                ("version", lib + "other.txt.history/1.0.txt", "incomplete_download"),
            },
        )
        self.assertEqual(self.manifest["totals"]["missing"], 4)
        self.assertEqual(self.files[lib + "other.txt"]["versions"], [])

    def test_exclusions(self):
        lib = "sites/a/documents/Documents/"
        self.assertNotIn(lib + "partial.pdf.spx-part", self.names)
        self.assertNotIn(lib + "Folder/report.docx.meta.json.tmp", self.names)
        self.assertIn(lib + "keep.tmp", self.names)
        self.assertIn(lib + "keep.tmp", self.files)
        self.assertIn(lib + "other.txt.history/1.0.txt", self.names)

    def test_meta_without_author_and_editor_from_versions(self):
        report = self.files["sites/a/documents/Documents/Folder/report.docx"]
        self.assertIsNone(report["author"])
        self.assertIsNone(report["created"])
        self.assertEqual(report["modified"], "2020-06-18T14:03:00Z")
        self.assertEqual(report["editor"], PERSON_B)
        self.assertEqual(report["relative_path"], "Folder/report.docx")
        self.assertEqual(
            report["meta"],
            "sites/a/documents/Documents/Folder/report.docx.meta.json",
        )
        other = self.files["sites/a/documents/Documents/other.txt"]
        self.assertEqual(other["author"], PERSON_A)
        self.assertEqual(other["editor"], PERSON_A)

    def test_versions_oldest_first(self):
        report = self.files["sites/a/documents/Documents/Folder/report.docx"]
        self.assertEqual(
            [v["label"] for v in report["versions"]], ["1.0", "2.0", "10.0"]
        )
        first = report["versions"][0]
        self.assertEqual(first["author"], PERSON_A)
        self.assertEqual(first["created"], "c1")
        self.assertIsNone(first["comment"])
        self.assertEqual(
            first["path"],
            "sites/a/documents/Documents/Folder/report.docx.history/1.0.docx",
        )

    def test_hashes_and_sizes(self):
        entries = self.assert_hashes_match(self.zf, self.manifest)
        self.assertEqual(len(entries), 11)
        self.assertEqual(
            self.manifest["totals"]["bytes"], sum(e["size"] for e in entries)
        )
        self.assertEqual(self.manifest["totals"]["files"], len(self.manifest["files"]))
        self.assertEqual(self.manifest["totals"]["versions"], 3)

    def test_attachment(self):
        att = self.files["sites/a/lists/Annonces/attachments/1/pj.txt"]
        self.assertEqual(att["kind"], "list_attachment")
        self.assertEqual(att["container"], "Annonces")
        self.assertEqual(att["relative_path"], "1/pj.txt")
        self.assertIsNone(att["modified"])
        self.assertEqual(att["versions"], [])

    def test_non_ascii_name(self):
        name = "sites/a/documents/Documents/données é.txt"
        self.assertIn(name, self.files)
        info = self.zf.getinfo(name)
        self.assertTrue(info.flag_bits & 0x800)
        self.assertEqual(self.zf.read(name), "contenu é".encode())

    def test_real_meta_json_file(self):
        path = "sites/a/documents/Documents/real.meta.json"
        self.assertIn(path, self.files)
        self.assertEqual(self.files[path]["relative_path"], "real.meta.json")
        self.assertEqual(self.files[path]["meta"], path + ".meta.json")
        self.assertEqual(self.zf.read(path), b'{"user": "file"}')

    def test_undescribed(self):
        self.assertEqual(
            self.manifest["undescribed"],
            [{"site": "a", "path": "sites/a/documents/Documents/orphan.bin"}],
        )
        self.assertEqual(self.manifest["totals"]["undescribed"], 1)
        self.assertIn("sites/a/documents/Documents/orphan.bin", self.names)
        self.assertIn("1 undescribed", self.out)

    def test_lists_and_csv(self):
        self.assertEqual(
            self.manifest["lists"],
            [
                {
                    "site": "a",
                    "title": "Annonces",
                    "json": "sites/a/lists/Annonces/items.json",
                    "csv": "sites/a/lists/Annonces/items.csv",
                    "rows": 2,
                }
            ],
        )
        raw = self.zf.read("sites/a/lists/Annonces/items.csv")
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
        text = raw.decode("utf-8-sig")
        self.assertIn('"x; ""y"""', text)
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=";"))
        self.assertEqual(
            rows,
            [
                ["Id", "Title", "Tags", "Lookup", "Empty", "Flag", "Ratio", "New"],
                ["1", 'x; "y"', "a; b", '{"k": "v"}', "", "true", "1.5", ""],
                ["2", "", "", "", "", "", "", "n"],
            ],
        )

    def test_layout_copied(self):
        for name in (
            "sites/a/site_metadata.json",
            "sites/a/permissions.json",
            "sites/a/pages/Home.aspx",
            "sites/a/lists/Annonces/items.json",
            "sites/a/documents/Documents/Folder/report.docx.versions.json",
            "sites/grandchild/site_metadata.json",
        ):
            self.assertIn(name, self.names)

    def test_dates_in_utc(self):
        report = self.zf.getinfo("sites/a/documents/Documents/Folder/report.docx")
        self.assertEqual(report.date_time, (2020, 6, 15, 14, 12, 0))
        old = self.zf.getinfo("sites/a/documents/Documents/old.txt")
        self.assertEqual(old.date_time, (1980, 1, 1, 0, 0, 0))

    def test_manifest_copy(self):
        with open(os.path.join(self.ex.output, "r_a.manifest.json"), "rb") as f:
            self.assertEqual(f.read(), self.zf.read("manifest.json"))
        self.assertEqual(self.manifest["manifest_version"], 1)

    def test_console_has_no_content(self):
        for text in (self.out, self.err):
            self.assertNotIn(SECRET, text)
            self.assertNotIn("report", text)
            self.assertNotIn("données", text)


class OptionsTest(Base):
    def test_missing_refused(self):
        ex = build_full(self.base)
        code, out, err = self.run_tool(ex)
        self.assertEqual(code, 3)
        self.assertEqual(os.listdir(ex.output), [])
        self.assertIn("a: ", out)
        self.assertIn("4 missing (2 files, 2 versions)", out)

    def test_no_subsites(self):
        ex = build_full(self.base)
        code, out, _ = self.run_tool(ex, "--allow-missing", "--no-subsites")
        self.assertEqual(code, 0)
        _, manifest = self.open_zip(ex, "r_a.zip")
        self.assertEqual([s["slug"] for s in manifest["sites"]], ["a"])
        self.assertFalse(manifest["source"]["include_subsites"])
        self.assertNotIn("ignored", out)

    def test_library(self):
        ex = build_full(self.base)
        code, out, _ = self.run_tool(ex, "--allow-missing", "--library", "Documents")
        self.assertEqual(code, 0)
        zf, manifest = self.open_zip(ex, "r_a_Documents.zip")
        self.assertTrue(
            os.path.exists(os.path.join(ex.output, "r_a_Documents.manifest.json"))
        )
        for name in zf.namelist():
            self.assertTrue(
                name == "manifest.json"
                or name == "sites/a/site_metadata.json"
                or name.startswith("sites/a/documents/Documents/"),
                name,
            )
        self.assertEqual([s["slug"] for s in manifest["sites"]], ["a"])
        self.assertEqual(manifest["lists"], [])
        self.assertEqual(manifest["source"]["scope"], "library")
        self.assertEqual(manifest["source"]["library"], "Documents")
        self.assertFalse(manifest["source"]["include_subsites"])
        self.assertIn("a/Documents: ", out)

    def test_absent_version_only_in_missing(self):
        ex = Extraction(self.base)
        path = ex.library_file(ex.site("a", "/a"), "Docs", "f.txt", b"current")
        history = [{"label": f"{n}.0", "size": 2} for n in (1, 2, 3)]
        write(path + ".versions.json", {"history": history})
        write(path + ".history/1.0.txt", b"v1")
        write(path + ".history/3.0.txt", b"v3")
        code, _, _ = self.run_tool(ex, "--allow-missing")
        self.assertEqual(code, 0)
        zf, manifest = self.open_zip(ex, "r_a.zip")
        versions = manifest["files"][0]["versions"]
        self.assertEqual([v["label"] for v in versions], ["1.0", "3.0"])
        self.assertEqual(
            manifest["missing"],
            [
                {
                    "site": "a",
                    "kind": "version",
                    "path": "sites/a/documents/Docs/f.txt.history/2.0.txt",
                    "reason": "not_downloaded",
                }
            ],
        )
        self.assertEqual(manifest["totals"]["versions"], 2)
        self.assertEqual(manifest["totals"]["missing"], 1)
        self.assert_hashes_match(zf, manifest)

    def test_no_hash_and_store(self):
        ex = build_full(self.base)
        code, _, _ = self.run_tool(ex, "--allow-missing", "--no-hash", "--store")
        self.assertEqual(code, 0)
        zf, manifest = self.open_zip(ex, "r_a.zip")
        self.assertTrue(all(f["sha256"] is None for f in manifest["files"]))
        self.assertTrue(
            all(i.compress_type == zipfile.ZIP_STORED for i in zf.infolist())
        )

    def test_existing_archive_overwritten(self):
        ex = build_full(self.base)
        write(os.path.join(ex.output, "r_a.zip"), b"old")
        code, _, _ = self.run_tool(ex, "--allow-missing")
        self.assertEqual(code, 0)
        self.open_zip(ex, "r_a.zip")


class RefusalTest(Base):
    def test_site_without_site_metadata(self):
        ex = Extraction(self.base)
        os.makedirs(os.path.join(ex.root_dir, "broken", "documents"))
        code, _, err = self.run_tool(ex, site="broken")
        self.assertEqual(code, 1)
        self.assertIn("'broken'", err)
        self.assertEqual(os.listdir(ex.output), [])

    def test_meta_from_older_layout(self):
        ex = Extraction(self.base)
        site = ex.site("a", "/a")
        write(
            os.path.join(site, "documents", "Docs", "f.txt.meta.json"),
            {"FileLeafRef": "f.txt"},
        )
        code, _, err = self.run_tool(ex)
        self.assertEqual(code, 1)
        self.assertIn("site 'a', library 'Docs'", err)

    def test_existing_items_csv(self):
        ex = Extraction(self.base)
        site = ex.site("a", "/a")
        write(os.path.join(site, "lists", "Annonces", "items.json"), [])
        write(os.path.join(site, "lists", "Annonces", "items.csv"), b"x")
        code, _, err = self.run_tool(ex)
        self.assertEqual(code, 1)
        self.assertIn("a/lists/Annonces/items.csv", err)
        self.assertEqual(os.listdir(ex.output), [])

    def test_pages_meta_not_checked(self):
        ex = Extraction(self.base)
        site = ex.site("a", "/a")
        write(os.path.join(site, "pages", "Home.aspx.meta.json"), {"Title": "x"})
        code, _, _ = self.run_tool(ex)
        self.assertEqual(code, 0)

    def test_unknown_site_and_library(self):
        ex = Extraction(self.base)
        ex.site("a", "/a")
        self.assertEqual(self.run_tool(ex, site="nope")[0], 2)
        self.assertEqual(self.run_tool(ex, "--library", "nope")[0], 2)
        self.assertEqual(self.run_tool(ex, site="..")[0], 2)

    def test_output_inside_input(self):
        ex = Extraction(self.base)
        ex.site("a", "/a")
        ex.output = os.path.join(ex.input, "out")
        os.makedirs(ex.output)
        self.assertEqual(self.run_tool(ex)[0], 2)
        self.assertEqual(os.listdir(ex.output), [])

    def test_invalid_arguments(self):
        with contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit) as ctx:
                sharepoint_to_zip.main(["--root", ROOT])
        self.assertEqual(ctx.exception.code, 2)


class RootSiteTest(Base):
    def test_root_site_contains_every_site(self):
        ex = Extraction(self.base)
        ex.site("_root", "/")
        ex.site("x", "/x")
        ex.site("y", "/x/y")
        code, _, _ = self.run_tool(ex, site="_root")
        self.assertEqual(code, 0)
        _, manifest = self.open_zip(ex, "r__root.zip")
        self.assertEqual(
            [(s["slug"], s["parent"]) for s in manifest["sites"]],
            [("_root", None), ("x", "_root"), ("y", "x")],
        )


class Zip64Test(Base):
    def test_more_than_65535_entries(self):
        count = 32_768
        ex = Extraction(self.base)
        lib = os.path.join(ex.site("a", "/a"), "documents", "Docs")
        os.makedirs(lib)
        for i in range(count):
            name = f"f{i:05}.txt"
            with open(os.path.join(lib, name), "wb") as f:
                f.write(str(i).encode())
            with open(os.path.join(lib, name + ".meta.json"), "w") as f:
                json.dump(file_meta(name), f)
        code, _, _ = self.run_tool(ex)
        self.assertEqual(code, 0)
        zf, manifest = self.open_zip(ex, "r_a.zip")
        self.assertEqual(len(zf.infolist()), 2 * count + 2)
        with open(os.path.join(ex.output, "r_a.zip"), "rb") as f:
            f.seek(-200, os.SEEK_END)
            self.assertIn(b"PK\x06\x06", f.read())
        self.assertIsNone(zf.testzip())
        self.assertEqual(len(self.assert_hashes_match(zf, manifest)), count)

    @unittest.skipUnless(
        os.environ.get("SPX_ZIP_SLOW_TESTS") == "1", "set SPX_ZIP_SLOW_TESTS=1"
    )
    def test_file_over_4_gb(self):
        size = 4 * 1024**3 + 1
        ex = Extraction(self.base)
        path = ex.library_file(ex.site("a", "/a"), "Docs", "big.bin", b"")
        with open(path, "r+b") as f:
            f.truncate(size)
        code, _, _ = self.run_tool(ex)
        self.assertEqual(code, 0)
        zf, manifest = self.open_zip(ex, "r_a.zip")
        self.assertEqual(zf.getinfo("sites/a/documents/Docs/big.bin").file_size, size)
        self.assertEqual(manifest["totals"]["bytes"], size)
        self.assert_hashes_match(zf, manifest)


if __name__ == "__main__":
    unittest.main()
