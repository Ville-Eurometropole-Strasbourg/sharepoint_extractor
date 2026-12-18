import json
import os
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock

import requests
from office365.runtime.client_request import ClientRequest
from office365.sharepoint.client_context import ClientContext

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src" / "extraction"))


def _network_disabled(*args, **kwargs):
    raise RuntimeError("SharePoint access is disabled in tests")


def _stub(name, *attributes):
    module = types.ModuleType(name)
    for attribute in attributes:
        setattr(module, attribute, _network_disabled)
    return module


with mock.patch.dict(
    sys.modules,
    {
        "sharepoint_client": _stub("sharepoint_client", "get_config", "build_context"),
        "persistent_session": _stub("persistent_session", "enable_persistent_session"),
    },
):
    import download_files as df


CONTENT = b"binary"
LIBRARY_ROOT = "/sites/team/Shared Documents"


def _item(item_id, file_ref, folder=False):
    return types.SimpleNamespace(
        properties={
            "Id": item_id,
            "FileRef": file_ref,
            "FileLeafRef": file_ref.rsplit("/", 1)[1],
            "FileSystemObjectType": 1 if folder else 0,
            "FileSizeDisplay": None if folder else str(len(CONTENT)),
        }
    )


def _fake_content():
    result = mock.Mock(value=CONTENT)
    result.execute_query.return_value = result
    return result


class DownloadLibraryTest(unittest.TestCase):
    """
    One library downloaded on its own (`<site path> <library title>`): each
    binary must land where extract_metadata.py put its .meta.json, i.e. under
    the library folder, keeping the subfolders below the library root.
    """

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.lib_dir = os.path.join(tmp.name, "documents", "Documents")
        self.logger = mock.Mock()

    def download(self, file_refs, root_folder_error=None):
        items = [_item(1, LIBRARY_ROOT + "/2019", folder=True)] + [
            _item(item_id, ref) for item_id, ref in enumerate(file_refs, start=2)
        ]
        ctx = mock.MagicMock()
        sp_list = ctx.web.lists.get_by_title.return_value
        read_items = sp_list.items.select.return_value.get_all.return_value
        read_items.execute_query.return_value = items
        read_root = sp_list.root_folder.get.return_value.execute_query
        if root_folder_error:
            read_root.side_effect = root_folder_error
        else:
            read_root.return_value.properties = {"ServerRelativeUrl": LIBRARY_ROOT}
        sp_list.items.get_by_id.return_value.file.get_content.side_effect = (
            _fake_content
        )
        with mock.patch.object(df, "build_context", return_value=ctx):
            return df.download_library(
                "https://sp/sites/team",
                "user",
                "password",
                None,
                "Documents",
                self.lib_dir,
                self.logger,
                1,
            )

    def files_on_disk(self):
        return sorted(
            os.path.relpath(os.path.join(dirpath, name), self.lib_dir).replace(
                os.sep, "/"
            )
            for dirpath, _, names in os.walk(self.lib_dir)
            for name in names
        )

    def test_files_keep_their_folders_when_the_title_differs_from_the_url(self):
        results = self.download(
            [
                LIBRARY_ROOT + "/2019/report.docx",
                LIBRARY_ROOT + "/2020/report.docx",
                LIBRARY_ROOT + "/readme.txt",
            ]
        )

        self.assertEqual(
            self.files_on_disk(),
            ["2019/report.docx", "2020/report.docx", "readme.txt"],
        )
        self.assertEqual([r["status"] for r in results], ["ok", "ok", "ok"])

    def test_files_are_written_flat_when_the_root_folder_cannot_be_read(self):
        results = self.download(
            [LIBRARY_ROOT + "/2019/report.docx"], root_folder_error=RuntimeError("403")
        )

        self.assertEqual(self.files_on_disk(), ["report.docx"])
        self.assertEqual([r["status"] for r in results], ["ok"])
        self.logger.warning.assert_called()


class DiscoverAllDownloadableFilesTest(unittest.TestCase):
    """--site and --all: the files of every extracted site, from its folder."""

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.extraction_dir = tmp.name
        self.logger = mock.Mock()

    def extracted_site(self, slug, url, file_ref):
        site_dir = os.path.join(self.extraction_dir, "intranet", slug)
        lib_dir = os.path.join(site_dir, "documents", "Documents")
        os.makedirs(lib_dir)
        with open(os.path.join(site_dir, "site_metadata.json"), "w") as f:
            json.dump({"Url": url}, f)
        name = file_ref.rsplit("/", 1)[1]
        with open(os.path.join(lib_dir, name + ".meta.json"), "w") as f:
            json.dump({"FileLeafRef": name, "FileRef": file_ref, "Id": 1}, f)

    def test_the_files_of_a_host_root_site_are_found(self):
        # A host root's Url has no path: https://intranet.example.org
        self.extracted_site(
            "_root", "https://intranet.example.org", "/Documents/a.docx"
        )
        self.extracted_site(
            "team", "https://intranet.example.org/team", "/team/Documents/b.docx"
        )

        tasks = df.discover_all_downloadable_files(self.extraction_dir, self.logger)

        self.assertEqual(
            [(t["site_slug"], t["server_relative_url"], t["name"]) for t in tasks],
            [("_root", "/", "a.docx"), ("team", "/team", "b.docx")],
        )
        self.logger.warning.assert_not_called()

    def test_folders_are_not_downloaded_and_do_not_count_in_the_limit(self):
        self.extracted_site("team", "https://sp/team", "/team/Documents/b.docx")
        lib_dir = os.path.join(self.extraction_dir, "intranet", "team", "documents")
        with open(os.path.join(lib_dir, "Documents", "Archive.meta.json"), "w") as f:
            json.dump(
                {
                    "FileLeafRef": "Archive",
                    "FileRef": "/team/Documents/Archive",
                    "FileSystemObjectType": 1,
                    "Id": 2,
                },
                f,
            )
        os.makedirs(os.path.join(lib_dir, "Documents", "Archive"))

        tasks = df.discover_all_downloadable_files(
            self.extraction_dir, self.logger, limit=1
        )

        self.assertEqual([t["name"] for t in tasks], ["b.docx"])

    def test_the_server_modified_time_is_read_from_the_metadata(self):
        self.extracted_site("team", "https://sp/team", "/team/Documents/b.docx")
        meta_path = os.path.join(
            self.extraction_dir,
            "intranet",
            "team",
            "documents",
            "Documents",
            "b.docx.meta.json",
        )
        with open(meta_path) as f:
            meta = json.load(f)
        meta["Modified"] = "2024-05-02T08:15:00Z"
        with open(meta_path, "w") as f:
            json.dump(meta, f)

        tasks = df.discover_all_downloadable_files(self.extraction_dir, self.logger)

        self.assertEqual([t["server_modified"] for t in tasks], [1714637700.0])


class DownloadAgainWhenChangedTest(unittest.TestCase):
    """
    A file already on disk is downloaded again only when the server's
    Modified is later than its copy, and the old copy is kept until the new
    one is complete.
    """

    CHANGED_AT = "2024-05-02T08:15:00Z"
    CHANGED_AT_TS = 1714637700.0

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.lib_dir = tmp.name
        self.local_path = os.path.join(self.lib_dir, "report.docx")
        self.logger = mock.Mock()
        self.ctx = mock.MagicMock()
        self.file_download = (
            self.ctx.web.get_file_by_server_relative_url.return_value.get_content
        )
        self.file_download.side_effect = _fake_content

    def existing_copy(self, mtime):
        with open(self.local_path, "wb") as f:
            f.write(b"old")
        os.utime(self.local_path, (mtime, mtime))

    def download(self, modified):
        with mock.patch.object(df, "_get_thread_context", return_value=self.ctx):
            return df._download_one_file(
                "https://sp/sites/team",
                "user",
                "password",
                None,
                "Documents",
                self.lib_dir,
                "report.docx",
                "/sites/team/Documents/report.docx",
                1,
                self.logger,
                by_url=True,
                server_modified=df._parse_server_time(modified),
            )

    def content(self):
        with open(self.local_path, "rb") as f:
            return f.read()

    def test_a_new_file_gets_the_server_modified_time(self):
        result = self.download(self.CHANGED_AT)

        self.assertEqual(result["status"], "ok")
        self.assertEqual(os.path.getmtime(self.local_path), self.CHANGED_AT_TS)

    def test_a_file_changed_since_its_download_is_downloaded_again(self):
        self.existing_copy(self.CHANGED_AT_TS - 3600)

        result = self.download(self.CHANGED_AT)

        self.assertEqual(result["status"], "updated")
        self.assertEqual(self.content(), CONTENT)
        self.assertEqual(os.path.getmtime(self.local_path), self.CHANGED_AT_TS)

    def test_an_unchanged_file_is_skipped(self):
        self.existing_copy(self.CHANGED_AT_TS)

        result = self.download(self.CHANGED_AT)

        self.assertEqual(result["status"], "skipped")
        self.assertEqual(self.content(), b"old")
        self.file_download.assert_not_called()

    def test_a_file_downloaded_before_mtimes_were_set_is_skipped_if_unchanged(self):
        # Its mtime is when it was written, after the server's last change.
        self.existing_copy(self.CHANGED_AT_TS + 86400)

        self.assertEqual(self.download(self.CHANGED_AT)["status"], "skipped")

    def test_a_file_without_modified_in_its_metadata_is_skipped(self):
        self.existing_copy(self.CHANGED_AT_TS - 3600)

        self.assertEqual(self.download(None)["status"], "skipped")
        self.file_download.assert_not_called()

    def test_the_old_copy_is_kept_when_downloading_again_fails(self):
        self.existing_copy(self.CHANGED_AT_TS - 3600)
        self.file_download.side_effect = RuntimeError("503")

        result = self.download(self.CHANGED_AT)

        self.assertEqual(result["status"], "error")
        self.assertEqual(self.content(), b"old")
        self.assertEqual(os.listdir(self.lib_dir), ["report.docx"])

    def test_a_date_without_time_zone_is_read_as_utc(self):
        self.assertEqual(
            df._parse_server_time("2024-05-02T08:15:00"), self.CHANGED_AT_TS
        )


class OneCallPerFileTest(unittest.TestCase):
    """The real client library, with a simulated transport."""

    def download(self, by_url, status=200, content=CONTENT):
        self.urls = []

        def respond(_, request):
            self.urls.append(request.url)
            response = requests.Response()
            response.status_code = status
            response._content = content
            response.headers["Content-Type"] = "application/octet-stream"
            response.raise_for_status()
            return response

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        ctx = ClientContext("https://sp/sites/team")
        with mock.patch.object(
            df, "_get_thread_context", return_value=ctx
        ), mock.patch.object(ClientRequest, "execute_request_direct", respond):
            result = df._download_one_file(
                "https://sp/sites/team",
                "user",
                "password",
                None,
                "Documents",
                tmp.name,
                "report.docx",
                "/sites/team/Documents/report.docx",
                7,
                mock.Mock(),
                by_url=by_url,
            )
        written = {
            name: Path(tmp.name, name).read_bytes() for name in os.listdir(tmp.name)
        }
        return result, written

    def test_a_file_costs_one_call(self):
        for by_url, address in (
            (False, "/items/GetById(7)/File/$value"),
            (True, "/$value"),
        ):
            for content in (CONTENT, b""):
                with self.subTest(by_url=by_url, content=content):
                    result, written = self.download(by_url, content=content)

                    self.assertEqual(result["status"], "ok")
                    self.assertEqual(written, {"report.docx": content})
                    self.assertEqual(len(self.urls), 1)
                    self.assertTrue(self.urls[0].endswith(address), self.urls[0])

    def test_a_refused_file_is_an_error_and_leaves_nothing_on_disk(self):
        for status in (401, 404, 503):
            with self.subTest(status=status):
                result, written = self.download(False, status=status)

                self.assertEqual(result["status"], "error")
                self.assertEqual(written, {})


class LogCountsTest(unittest.TestCase):
    """The recap counts the files this run wrote, not those already there."""

    def test_only_downloaded_files_count_in_the_recap(self):
        results = [
            {"status": "ok", "size_bytes": 100},
            {"status": "updated", "size_bytes": 50},
            {"status": "skipped", "size_bytes": 1000},
            {"status": "error", "error": "503"},
        ]
        recap = mock.Mock()

        df._log_counts(results, mock.Mock(), recap)

        recap.log.assert_called_once_with({"files downloaded": 2}, size_bytes=150)


class WorkerCountTest(unittest.TestCase):
    def read(self, value):
        with mock.patch.dict(os.environ, {df.WORKERS_ENV: value}):
            return df.default_worker_count()

    def test_default_when_empty(self):
        self.assertEqual(self.read(""), df.DEFAULT_WORKER_COUNT)

    def test_value_in_range(self):
        self.assertEqual(self.read("1"), 1)
        self.assertEqual(self.read("20"), 20)

    def test_invalid_value_exits(self):
        for value in ("0", "21", "-1", "2.5", "many"):
            with self.subTest(value=value), mock.patch("builtins.print"):
                with self.assertRaises(SystemExit):
                    self.read(value)


if __name__ == "__main__":
    unittest.main()
