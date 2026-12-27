import json
import os
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock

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
    {"sharepoint_client": _stub("sharepoint_client", "get_config", "build_context")},
):
    import enrich_file_meta as efm


class _Query:
    """A chainable items query whose execute_query() returns `items`."""

    def __init__(self, items):
        self.items, self.selected = items, None

    def select(self, fields):
        self.selected = list(fields)
        return self

    def expand(self, names):
        return self

    def get_all(self, *args, **kwargs):
        return self

    def execute_query(self):
        return self.items


class FakeContext:
    def __init__(self, items):
        self.query = _Query(items)
        library = types.SimpleNamespace(items=self.query)
        self.web = types.SimpleNamespace(
            lists=types.SimpleNamespace(get_by_title=lambda title: library)
        )


def _item(item_id, title):
    return types.SimpleNamespace(
        properties={
            "Id": item_id,
            "Title": title,
            "Created": "2024-01-02T03:04:05Z",
            "Modified": "2024-02-03T04:05:06Z",
            "Author": {"Name": "i:0#.w|example\\alice", "Title": "Alice"},
            "Editor": {"Name": "i:0#.w|example\\bob", "Title": "Bob"},
        }
    )


class LibraryItemsTest(unittest.TestCase):
    """The title is read with the dates and the authors."""

    def setUp(self):
        self.ctx = FakeContext([_item(1, "Compte rendu du conseil"), _item(2, None)])
        self.by_id = efm.library_items(self.ctx, "Pages")

    def test_the_title_is_selected(self):
        self.assertIn("Title", self.ctx.query.selected)

    def test_a_filled_title_is_returned(self):
        self.assertEqual(self.by_id[1]["Title"], "Compte rendu du conseil")
        self.assertEqual(self.by_id[1]["Created"], "2024-01-02T03:04:05Z")

    def test_an_empty_title_stays_empty(self):
        self.assertIsNone(self.by_id[2]["Title"])


class MainTest(unittest.TestCase):
    """An existing .meta.json gets the title of its item, and keeps its keys."""

    def test_the_title_is_written_into_the_meta(self):
        with tempfile.TemporaryDirectory() as tmp:
            site_dir = Path(tmp, "extraction", "root", "team")
            library = site_dir / "documents" / "Pages"
            library.mkdir(parents=True)
            (site_dir / "site_metadata.json").write_text(
                json.dumps({"Url": "https://sharepoint.example/sites/team"}),
                encoding="utf-8",
            )
            meta_path = library / "compte-rendu.aspx.meta.json"
            meta_path.write_text(
                json.dumps({"ID": 1, "FileLeafRef": "compte-rendu.aspx"}),
                encoding="utf-8",
            )
            ctx = FakeContext([_item(1, "Compte rendu du conseil")])
            with mock.patch.object(
                efm, "get_config", return_value=(None, "user", "secret", None)
            ), mock.patch.object(
                efm, "build_context", return_value=ctx
            ), mock.patch.dict(
                os.environ, {"SPX_OUTPUT_DIR": tmp}
            ), mock.patch.object(
                sys, "argv", ["enrich_file_meta.py", "root", "team"]
            ), mock.patch(
                "builtins.print"
            ):
                efm.main()
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
        self.assertEqual(meta["Title"], "Compte rendu du conseil")
        self.assertEqual(meta["FileLeafRef"], "compte-rendu.aspx")
        self.assertEqual(
            meta["Author"], {"login_name": "i:0#.w|example\\alice", "title": "Alice"}
        )


if __name__ == "__main__":
    unittest.main()
