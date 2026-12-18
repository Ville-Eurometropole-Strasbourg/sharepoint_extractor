import io
import json
import os
import re
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock
from urllib.parse import parse_qs, urlparse

import requests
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
    import inventory_site_pages as isp


class _ServerItems:
    """
    A library's items as the client library reads them: one request returns
    a single page ($top items, 100 by default); get_all follows the pages.
    """

    def __init__(self, items):
        self._items = items
        self._limit = 100

    def select(self, fields):
        return self

    def top(self, count):
        self._limit = count
        return self

    def get(self):
        return self

    def get_all(self, page_size=None):
        self._limit = len(self._items)
        return self

    def execute_query(self):
        return self._items[: self._limit]


def _page(item_id):
    name = f"page-{item_id}.aspx"
    return types.SimpleNamespace(
        properties={
            "Id": item_id,
            "FileLeafRef": name,
            "FileRef": f"/sites/team/Pages/{name}",
            "FileSystemObjectType": 0,
        }
    )


SITE_URL = "https://sp.example/sites/team"
LIBRARY_ID = "aaaaaaaa-0000-0000-0000-000000000001"
V3_NAMESPACE = "http://schemas.microsoft.com/WebPart/v3"
CONTENT_EDITOR = (
    "Microsoft.SharePoint.WebPartPages.ContentEditorWebPart, Microsoft.SharePoint, "
    "Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
)
IMAGE_VIEWER = (
    "Microsoft.SharePoint.WebPartPages.ImageWebPart, Microsoft.SharePoint, "
    "Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
)

# Web parts as the farm holds them, keyed like the fields of a read.
LINKS = {
    "Id": "11111111-1111-1111-1111-111111111111",
    "ZoneId": "Header",
    "WebPart/Title": "Quick links",
    "WebPart/TitleUrl": "/sites/team/Lists/Links",
    "WebPart/ZoneIndex": 0,
    "WebPart/Hidden": False,
    "WebPart/IsClosed": False,
    "WebPart/Properties": {
        "ChromeType": "Default",
        "Description": "Links of the team",
        "Height": "",
    },
}
NOTES = {
    "Id": "22222222-2222-2222-2222-222222222222",
    "ZoneId": "Body",
    "WebPart/Title": "Team notes",
    "WebPart/TitleUrl": "",
    "WebPart/ZoneIndex": 2,
    "WebPart/Hidden": True,
    "WebPart/IsClosed": False,
    "WebPart/Properties": {},
}
# What the first read asks for, and what it asks to expand.
RICHEST_SELECT = {
    "Id",
    "ZoneId",
    "WebPart/Title",
    "WebPart/TitleUrl",
    "WebPart/ZoneIndex",
    "WebPart/Hidden",
    "WebPart/IsClosed",
    "WebPart/Properties",
}
RICHEST_EXPAND = ["WebPart", "WebPart/Properties"]
# What the inventory asked for before the position, state and properties.
IDENTITY_SELECT = {"Id", "WebPart/Title", "WebPart/TitleUrl"}


def _export(type_name, namespace=V3_NAMESPACE):
    """A web part exported in the .webpart format (version 3)."""
    xmlns = f' xmlns="{namespace}"' if namespace else ""
    return (
        '<?xml version="1.0" encoding="utf-8"?>'
        f"<webParts><webPart{xmlns}>"
        f'<metaData><type name="{type_name}" />'
        "<importErrorMessage>Cannot import this Web Part.</importErrorMessage>"
        "</metaData>"
        "<data><properties>"
        '<property name="Hidden" type="bool">False</property>'
        "</properties></data>"
        "</webPart></webParts>"
    )


def _export_v2(type_name, assembly):
    """
    A web part exported in the older .dwp format (version 2), as the farm
    sends it for some web parts: the XML declares UTF-16 and the type and
    its assembly are two elements of the root.
    """
    return (
        '<?xml version="1.0" encoding="utf-16"?>'
        '<WebPart xmlns="http://schemas.microsoft.com/WebPart/v2">'
        "<Title>Some title</Title>"
        + (f"<Assembly>{assembly}</Assembly>" if assembly is not None else "")
        + f"<TypeName>{type_name}</TypeName>"
        "<FrameType>Default</FrameType>"
        "</WebPart>"
    )


def _reply(url, payload, status=200):
    """A reply of the site (JSON, odata=verbose), or its HTTP error."""
    response = requests.Response()
    response.url = url
    response.status_code = status
    response.headers["Content-Type"] = "application/json;odata=verbose"
    response.raw = io.BytesIO(json.dumps(payload).encode("utf-8"))
    response.raise_for_status()
    return response


def _error(message):
    return {"error": {"code": "-1, TestFailure", "message": {"value": message}}}


class _Farm:
    """
    A site answered at its HTTP edge. The client library builds the requests
    and reads the replies as in production, only the transport is replaced.
    The replies of a web part read have the data keys, and the types of values,
    that a SharePoint 2019 farm returned (not the detail of __metadata). The
    exports hold, where the farm puts them, the elements that the code reads.
    The values are invented. The other replies follow what the library
    expects of odata=verbose.

    web_parts: the web parts of every page, as dicts keyed like the fields of a
        read ("Id", "ZoneId", "WebPart/Title"...). A read returns the fields
        it selects.
    exports: Id of a web part -> the XML its export returns, or the HTTP
        status it fails with.
    refused: fields that the farm answers 500 to.
    pages: file names of the pages library.
    """

    def __init__(self, web_parts, exports=None, refused=(), pages=("home.aspx",)):
        self.web_parts = web_parts
        self.exports = exports or {}
        self.refused = set(refused)
        self.pages = pages
        self.requested = []  # (method, url) of every request
        self.reads = []  # (select, expand) of every web part read
        self.exported = []  # Id of every web part exported
        self.unknown = []  # URLs the farm does not serve

    def execute_request_direct(self, request):
        self.requested.append((request.method, request.url))
        path = urlparse(request.url).path.lower()
        if path.endswith("/web/lists"):
            library = {
                "__metadata": {"type": "SP.List"},
                "Id": LIBRARY_ID,
                "BaseTemplate": 119,
                "Title": "Site Pages",
                "EntityTypeName": "SitePages",
                "ItemCount": len(self.pages),
                "EnableVersioning": True,
            }
            return _reply(request.url, {"d": {"results": [library]}})
        if path.endswith("/items"):
            items = [
                {
                    "__metadata": {"type": "SP.Data.SitePagesItem"},
                    "Id": number,
                    "FileLeafRef": name,
                    "FileRef": f"/sites/team/SitePages/{name}",
                    "FileSystemObjectType": 0,
                }
                for number, name in enumerate(self.pages, start=1)
            ]
            return _reply(request.url, {"d": {"results": items}})
        if "/getlimitedwebpartmanager(1)/webparts" in path:
            return self.read_web_parts(request.url)
        if "/exportwebpart(" in path:
            return self.export_web_part(request.url)
        if path.endswith("/navigation/quicklaunch"):
            return _reply(request.url, {"d": {"results": []}})
        self.unknown.append(request.url)
        return _reply(request.url, _error("not served by the test farm"), 404)

    def read_web_parts(self, url):
        query = parse_qs(urlparse(url).query)
        select = query["$select"][0].split(",")
        expand = query["$expand"][0].split(",")
        self.reads.append((select, expand))
        refused = [field for field in select if field in self.refused]
        if refused:
            return _reply(url, _error(f"{refused[0]} refused by the farm"), 500)
        results = []
        for model in self.web_parts:
            definition = {"__metadata": {"type": "SP.WebParts.WebPartDefinition"}}
            web_part = {"__metadata": {"type": "SP.WebParts.WebPart"}}
            for field in select:
                value = model.get(field)
                if isinstance(value, dict):  # the property bag
                    value = {"__metadata": {"type": "SP.PropertyValues"}, **value}
                if field.startswith("WebPart/"):
                    web_part[field[len("WebPart/") :]] = value
                else:
                    definition[field] = value
            if "WebPart" in expand:
                definition["WebPart"] = web_part
            results.append(definition)
        return _reply(url, {"d": {"results": results}})

    def export_web_part(self, url):
        web_part_id = re.search(r"webPartId='([^']+)'", url).group(1)
        self.exported.append(web_part_id)
        outcome = self.exports.get(web_part_id)
        if isinstance(outcome, str):
            return _reply(url, {"d": {"ExportWebPart": outcome}})
        return _reply(url, _error("this web part cannot be exported"), outcome or 500)


class InventorySitePagesTest(unittest.TestCase):
    def test_every_page_of_a_large_library_is_inventoried(self):
        pages = [_page(i) for i in range(1, 602)]
        library = types.SimpleNamespace(
            properties={"BaseTemplate": 850, "Title": "Pages", "ItemCount": 601},
            items=_ServerItems(pages),
        )
        ctx = mock.MagicMock()
        ctx.web.lists.get.return_value.execute_query.return_value = [library]

        with tempfile.TemporaryDirectory() as output_dir:
            site_dir = os.path.join(output_dir, "extraction", "root", "team")
            os.makedirs(site_dir)
            with open(
                os.path.join(site_dir, "site_metadata.json"), "w", encoding="utf-8"
            ) as f:
                json.dump({"Url": "https://sp/sites/team"}, f)

            with (
                mock.patch.dict(os.environ, {"SPX_OUTPUT_DIR": output_dir}),
                mock.patch.object(
                    sys, "argv", ["inventory_site_pages.py", "root", "team"]
                ),
                mock.patch.object(
                    isp, "get_config", return_value=("https://sp", "u", "p", None)
                ),
                mock.patch.object(isp, "build_context", return_value=ctx),
                mock.patch.object(isp, "fetch_versions", return_value={"history": []}),
                mock.patch("builtins.print"),
            ):
                isp.main()

            with open(
                os.path.join(site_dir, "pages", "pages_inventory.json"),
                encoding="utf-8",
            ) as f:
                inventory = json.load(f)

        self.assertEqual(len(inventory["pages"]), 601)
        self.assertEqual(inventory["errors"], [])


class WebPartTypeNameTest(unittest.TestCase):
    def test_the_type_is_the_name_of_the_metadata_type(self):
        self.assertEqual(
            isp.web_part_type_name(_export(CONTENT_EDITOR)), CONTENT_EDITOR
        )

    def test_the_spelling_of_the_namespace_does_not_matter(self):
        # Microsoft's documentation writes it with http and with https.
        for namespace in (V3_NAMESPACE, V3_NAMESPACE.replace("http:", "https:"), ""):
            with self.subTest(namespace=namespace):
                export = _export(IMAGE_VIEWER, namespace)
                self.assertEqual(isp.web_part_type_name(export), IMAGE_VIEWER)

    def test_bytes_are_read_as_utf_8(self):
        export = _export(CONTENT_EDITOR).encode("utf-8")
        self.assertEqual(isp.web_part_type_name(export), CONTENT_EDITOR)

    def test_the_name_wins_over_the_source_file(self):
        export = (
            f'<webParts><webPart xmlns="{V3_NAMESPACE}"><metaData>'
            '<type name="Some.Type" src="~/_controltemplates/some.ascx" />'
            "</metaData></webPart></webParts>"
        )
        self.assertEqual(isp.web_part_type_name(export), "Some.Type")

    def test_a_source_file_alone_is_not_a_type(self):
        export = (
            f'<webParts><webPart xmlns="{V3_NAMESPACE}"><metaData>'
            '<type src="~/_controltemplates/some.ascx" />'
            "</metaData></webPart></webParts>"
        )
        with self.assertRaisesRegex(ValueError, "no type name"):
            isp.web_part_type_name(export)

    def test_the_older_format_gives_the_type_and_its_assembly(self):
        # The same type, written by the two formats the farm exports in.
        type_name, assembly = IMAGE_VIEWER.split(", ", 1)
        export = _export_v2(type_name, assembly)
        self.assertEqual(isp.web_part_type_name(export), IMAGE_VIEWER)

    def test_the_older_format_without_assembly_gives_the_type_alone(self):
        self.assertEqual(
            isp.web_part_type_name(_export_v2("Some.Type", None)), "Some.Type"
        )

    def test_the_older_format_without_a_type_is_refused(self):
        for type_name in ("", "  "):
            with self.subTest(type_name=type_name):
                export = _export_v2(type_name, "Some.Assembly")
                with self.assertRaisesRegex(
                    ValueError, r"no type name .*root: WebPart"
                ):
                    isp.web_part_type_name(export)

    def test_a_format_it_does_not_know_names_the_element_it_found(self):
        export = '<Something xmlns="urn:other"><Name>Some.Type</Name></Something>'
        with self.assertRaisesRegex(ValueError, r"no type name .*root: Something"):
            isp.web_part_type_name(export)

    def test_what_is_not_xml_is_refused(self):
        with self.assertRaisesRegex(ValueError, "not valid XML"):
            isp.web_part_type_name("<webParts><webPart>")

    def test_a_document_type_declaration_is_not_read(self):
        export = '<!DOCTYPE webParts [<!ENTITY a "b">]>' + _export(CONTENT_EDITOR)
        with self.assertRaisesRegex(ValueError, "DTD"):
            isp.web_part_type_name(export)

    def test_an_empty_export_is_refused(self):
        for export in (None, "", "  \n", b""):
            with self.subTest(export=export):
                with self.assertRaisesRegex(ValueError, "empty export"):
                    isp.web_part_type_name(export)

    def test_a_web_part_without_id_is_not_exported(self):
        manager = mock.Mock()
        self.assertEqual(
            isp.fetch_web_part_type(manager, None), (None, "web part without Id")
        )
        manager.export_web_part.assert_not_called()


class InventoryWebPartsTest(unittest.TestCase):
    """main() on a site served by a _Farm: no request leaves the process."""

    def inventory(self, farm):
        """The inventory main() writes for the site of `farm`, and what it prints."""
        output_dir = tempfile.TemporaryDirectory()
        self.addCleanup(output_dir.cleanup)
        site_dir = os.path.join(output_dir.name, "extraction", "root", "team")
        os.makedirs(site_dir)
        with open(
            os.path.join(site_dir, "site_metadata.json"), "w", encoding="utf-8"
        ) as f:
            json.dump({"Url": SITE_URL}, f)

        ctx = ClientContext(SITE_URL)
        with (
            mock.patch.dict(os.environ, {"SPX_OUTPUT_DIR": output_dir.name}),
            mock.patch.object(sys, "argv", ["inventory_site_pages.py", "root", "team"]),
            mock.patch.object(
                isp, "get_config", return_value=("https://sp.example", "u", "p", None)
            ),
            mock.patch.object(isp, "build_context", return_value=ctx),
            mock.patch.object(isp, "fetch_versions", return_value={"history": []}),
            mock.patch.object(
                ctx.pending_request(),
                "execute_request_direct",
                side_effect=farm.execute_request_direct,
            ),
            mock.patch("requests.sessions.Session.request", _network_disabled),
            mock.patch("builtins.print") as console,
        ):
            isp.main()

        self.assertEqual(farm.unknown, [])
        with open(
            os.path.join(site_dir, "pages", "pages_inventory.json"), encoding="utf-8"
        ) as f:
            inventory = json.load(f)
        printed = [" ".join(map(str, call.args)) for call in console.call_args_list]
        return inventory, printed

    def test_a_web_part_is_inventoried_with_its_position_state_and_properties(self):
        farm = _Farm(
            [LINKS, NOTES],
            exports={
                LINKS["Id"]: _export(CONTENT_EDITOR),
                NOTES["Id"]: _export(IMAGE_VIEWER),
            },
        )
        inventory, _ = self.inventory(farm)

        page = inventory["pages"][0]
        links, notes = page["web_parts"]
        self.assertEqual(
            links,
            {
                "id": LINKS["Id"],
                "title": "Quick links",
                "webpart_type": "WebPart",
                "webpart_keys": [
                    "Hidden",
                    "IsClosed",
                    "Properties",
                    "Title",
                    "TitleUrl",
                    "ZoneIndex",
                ],
                "raw_keys": ["Id", "WebPart", "ZoneId"],
                "title_url": "/sites/team/Lists/Links",
                "zone_id": "Header",
                "zone_index": 0,
                "hidden": False,
                "is_closed": False,
                "properties": {
                    "ChromeType": "Default",
                    "Description": "Links of the team",
                    "Height": "",
                },
                "type_name": CONTENT_EDITOR,
            },
        )
        # A hidden web part, an empty title URL, an empty property bag.
        self.assertEqual(
            (notes["zone_id"], notes["zone_index"], notes["hidden"]), ("Body", 2, True)
        )
        self.assertEqual((notes["title_url"], notes["properties"]), ("", {}))
        self.assertEqual(notes["type_name"], IMAGE_VIEWER)
        self.assertNotIn("web_parts_error", page)
        self.assertNotIn("web_parts_details_errors", page)

    def test_one_read_and_one_export_per_web_part(self):
        farm = _Farm(
            [LINKS, NOTES],
            exports={LINKS["Id"]: _export(CONTENT_EDITOR), NOTES["Id"]: _export("T")},
        )
        self.inventory(farm)

        ((select, expand),) = farm.reads
        self.assertEqual((set(select), expand), (RICHEST_SELECT, RICHEST_EXPAND))
        self.assertEqual(farm.exported, [LINKS["Id"], NOTES["Id"]])
        reads = [method for method, url in farm.requested if "/WebParts?" in url]
        exports = [method for method, url in farm.requested if "/ExportWebPart(" in url]
        self.assertEqual((reads, exports), (["GET"], ["POST", "POST"]))

    def test_a_farm_refusing_the_properties_still_gives_the_position(self):
        farm = _Farm(
            [LINKS],
            refused={"WebPart/Properties"},
            exports={LINKS["Id"]: _export(CONTENT_EDITOR)},
        )
        inventory, printed = self.inventory(farm)

        page = inventory["pages"][0]
        (links,) = page["web_parts"]
        self.assertEqual(
            [len(select) for select, _ in farm.reads], [len(RICHEST_SELECT), 7]
        )
        self.assertEqual(len(page["web_parts_details_errors"]), 1)
        self.assertIn("WebPart/Properties refused", page["web_parts_details_errors"][0])
        self.assertEqual(
            (links["zone_id"], links["zone_index"], links["hidden"]),
            ("Header", 0, False),
        )
        # Not read: None, and no key of the bag among the names returned.
        self.assertIsNone(links["properties"])
        self.assertNotIn("Properties", links["webpart_keys"])
        self.assertIn(
            "[INFO] web parts: 1, typed: 1, type errors: 0, "
            "pages read with fewer details: 1",
            printed,
        )

    def test_a_farm_refusing_the_position_gives_what_the_inventory_gave_before(self):
        farm = _Farm(
            [LINKS],
            refused={"ZoneId"},
            exports={LINKS["Id"]: _export(CONTENT_EDITOR)},
        )
        inventory, _ = self.inventory(farm)

        page = inventory["pages"][0]
        (links,) = page["web_parts"]
        self.assertEqual(len(farm.reads), 3)
        self.assertEqual(set(farm.reads[-1][0]), IDENTITY_SELECT)
        self.assertEqual(farm.reads[-1][1], ["WebPart"])
        self.assertEqual(len(page["web_parts_details_errors"]), 2)
        # The keys the inventory has always written are the same.
        self.assertEqual(
            (links["id"], links["title"], links["webpart_type"]),
            (LINKS["Id"], "Quick links", "WebPart"),
        )
        self.assertEqual(links["webpart_keys"], ["Title", "TitleUrl"])
        self.assertEqual(links["raw_keys"], ["Id", "WebPart"])
        self.assertEqual(links["title_url"], "/sites/team/Lists/Links")
        for name in ("zone_id", "zone_index", "hidden", "is_closed", "properties"):
            self.assertIsNone(links[name], name)
        # The type does not depend on the read that worked.
        self.assertEqual(links["type_name"], CONTENT_EDITOR)

    def test_a_page_whose_reads_all_fail_is_reported_as_before(self):
        farm = _Farm([LINKS], refused={"Id"})
        inventory, printed = self.inventory(farm)

        (page,) = inventory["pages"]
        self.assertEqual(page["web_parts"], [])
        self.assertIn("Id refused by the farm", page["web_parts_error"])
        self.assertNotIn("web_parts_details_errors", page)
        self.assertEqual(len(farm.reads), 3)
        self.assertEqual(farm.exported, [])
        self.assertIn(
            "[INFO] web parts: 0, typed: 0, type errors: 0, "
            "pages read with fewer details: 0",
            printed,
        )

    def test_an_export_that_fails_leaves_one_web_part_without_type(self):
        farm = _Farm(
            [LINKS, NOTES],
            exports={LINKS["Id"]: _export(CONTENT_EDITOR), NOTES["Id"]: 500},
        )
        inventory, printed = self.inventory(farm)

        links, notes = inventory["pages"][0]["web_parts"]
        self.assertEqual(links["type_name"], CONTENT_EDITOR)
        self.assertNotIn("type_error", links)
        self.assertIsNone(notes["type_name"])
        self.assertIn("this web part cannot be exported", notes["type_error"])
        # The rest of the web part is there.
        self.assertEqual((notes["title"], notes["zone_id"]), ("Team notes", "Body"))
        self.assertIn(
            "[INFO] web parts: 2, typed: 1, type errors: 1, "
            "pages read with fewer details: 0",
            printed,
        )

    def test_a_web_part_exported_in_the_older_format_is_typed(self):
        type_name, assembly = IMAGE_VIEWER.split(", ", 1)
        farm = _Farm(
            [LINKS, NOTES],
            exports={
                LINKS["Id"]: _export(CONTENT_EDITOR),
                NOTES["Id"]: _export_v2(type_name, assembly),
            },
        )
        inventory, printed = self.inventory(farm)

        links, notes = inventory["pages"][0]["web_parts"]
        self.assertEqual(links["type_name"], CONTENT_EDITOR)
        self.assertEqual(notes["type_name"], IMAGE_VIEWER)
        self.assertNotIn("type_error", notes)
        self.assertIn(
            "[INFO] web parts: 2, typed: 2, type errors: 0, "
            "pages read with fewer details: 0",
            printed,
        )

    def test_an_export_without_type_says_what_it_is(self):
        export = '<WebPart xmlns="http://schemas.microsoft.com/WebPart/v2"/>'
        farm = _Farm([LINKS], exports={LINKS["Id"]: export})
        inventory, _ = self.inventory(farm)

        (links,) = inventory["pages"][0]["web_parts"]
        self.assertIsNone(links["type_name"])
        self.assertIn("root: WebPart", links["type_error"])

    def test_only_pages_are_read_for_web_parts(self):
        farm = _Farm([LINKS], pages=("home.aspx", "notes.txt"))
        inventory, _ = self.inventory(farm)

        home, notes = inventory["pages"]
        self.assertEqual(len(home["web_parts"]), 1)
        self.assertEqual(notes["web_parts"], [])
        self.assertEqual(len(farm.reads), 1)

    def test_the_console_shows_names_and_counts_only(self):
        farm = _Farm(
            [LINKS, NOTES],
            exports={
                LINKS["Id"]: _export(CONTENT_EDITOR),
                NOTES["Id"]: _export(IMAGE_VIEWER),
            },
        )
        _, printed = self.inventory(farm)

        shown = "\n".join(printed)
        for value in (
            "Quick links",
            "Team notes",
            "Links of the team",
            "/sites/team/Lists/Links",
            "ContentEditorWebPart",
            "ImageWebPart",
            LINKS["Id"],
        ):
            self.assertNotIn(value, shown)
        self.assertIn(
            "[INFO] web parts: 2, typed: 2, type errors: 0, "
            "pages read with fewer details: 0",
            printed,
        )


if __name__ == "__main__":
    unittest.main()
