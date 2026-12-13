"""
Read-only inventory of one site's wiki/publishing pages.

Usage:
    python src/extraction/inventory_site_pages.py <root_name> <site_slug>

Only the domain comes from SPX_SITE_URL; the site path comes from
site_metadata.json.

Writes under <SPX_OUTPUT_DIR>/extraction/<root>/<slug>/pages/:
    pages_inventory.json   fields, web parts (position, state, properties,
                           type), navigation, version labels
    content/<name>.html    raw page HTML (never printed)
"""

import json
import os
import sys
import xml.etree.ElementTree as ET
from urllib.parse import urlparse

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from sharepoint_client import build_context, get_config
from extract_versions import fetch_versions

# Fields holding page body HTML, depending on the page type.
CONTENT_FIELDS = ("WikiField", "PublishingPageContent", "CanvasContent1")
# Page libraries: 119 = Site Pages (wiki), 850 = Pages (publishing).
PAGE_LIBRARY_TEMPLATES = (119, 850)

# Fields of the web part read, as (select, expand) pairs, richest first (see
# read_web_parts). WEB_PART_IDENTITY is what the inventory always asked for.
WEB_PART_IDENTITY = ["Id", "WebPart/Title", "WebPart/TitleUrl"]
WEB_PART_POSITION_AND_STATE = [
    "ZoneId",
    "WebPart/ZoneIndex",
    "WebPart/Hidden",
    "WebPart/IsClosed",
]
WEB_PART_READS = (
    (
        WEB_PART_IDENTITY + WEB_PART_POSITION_AND_STATE + ["WebPart/Properties"],
        ["WebPart", "WebPart/Properties"],
    ),
    (WEB_PART_IDENTITY + WEB_PART_POSITION_AND_STATE, ["WebPart"]),
    (WEB_PART_IDENTITY, ["WebPart"]),
)


def safe_name(name):
    return "".join(c if c.isalnum() or c in "-_." else "_" for c in name)


def read_web_parts(manager):
    """
    Web part definitions of a page, and the errors of the reads the server
    refused before the one that worked. The reads of WEB_PART_READS are tried
    in order, so that a farm refusing one of the richer reads still returns
    the web parts. The error of the last read is raised when none works.
    """
    refused = []
    for index, (select, expand) in enumerate(WEB_PART_READS):
        try:
            parts = (
                manager.web_parts.select(select).expand(expand).get().execute_query()
            )
            return parts, refused
        except Exception as e:
            if index == len(WEB_PART_READS) - 1:
                raise
            refused.append(str(e)[:300])


def describe_web_part(part):
    """
    One web part definition as written to the inventory. The values are
    those of the definition (Id, ZoneId) and of its WebPart (Title, TitleUrl,
    ZoneIndex, Hidden, IsClosed, Properties); None for what the read did not
    return. webpart_type, webpart_keys and raw_keys are kept as they were.
    """
    web_part = part.properties.get("WebPart") or {}
    values = (
        web_part if isinstance(web_part, dict) else getattr(web_part, "properties", {})
    )
    return {
        "id": part.properties.get("Id"),
        "title": values.get("Title"),
        "webpart_type": type(web_part).__name__,
        "webpart_keys": sorted(values.keys()),
        "raw_keys": sorted(part.properties.keys()),
        "title_url": values.get("TitleUrl"),
        "zone_id": part.properties.get("ZoneId"),
        "zone_index": values.get("ZoneIndex"),
        "hidden": values.get("Hidden"),
        "is_closed": values.get("IsClosed"),
        "properties": values.get("Properties"),
    }


def _local_name(tag):
    return tag.rsplit("}", 1)[-1]


def web_part_type_name(export):
    """
    .NET type of a web part, from its XML export (ExportWebPart). SharePoint
    2019 exports in two formats, depending on the web part. In the .webpart
    format (version 3) the type is the name attribute of metaData/type: the
    type followed, when the export gives it, by its assembly. In the older
    .dwp format (version 2) the root has the two elements TypeName and
    Assembly, which are joined the same way. Raises ValueError when the
    export names no type.
    """
    if isinstance(export, bytes):
        export = export.decode("utf-8", errors="replace")
    if not isinstance(export, str) or not export.strip():
        raise ValueError("empty export")
    if "<!DOCTYPE" in export or "<!ENTITY" in export:
        raise ValueError("export with a DTD, not read")
    try:
        root = ET.fromstring(export)
    except ET.ParseError:
        raise ValueError("export is not valid XML") from None
    # Microsoft's documentation spells the .webpart namespace both with http
    # and with https: match the local names only.
    for element in root.iter():
        if _local_name(element.tag) != "metaData":
            continue
        for child in element:
            if _local_name(child.tag) == "type" and child.get("name"):
                return child.get("name")
    older = {_local_name(child.tag): (child.text or "").strip() for child in root}
    if older.get("TypeName"):
        return ", ".join(filter(None, (older["TypeName"], older.get("Assembly"))))
    raise ValueError(f"no type name in the export (root: {_local_name(root.tag)})")


def fetch_web_part_type(manager, web_part_id):
    """
    (type, error) of one web part: its .NET type read from the XML export of
    the web part, or the reason there is none. One call per web part: the
    client library sends ExportWebPart as a POST.
    """
    if not web_part_id:
        return None, "web part without Id"
    try:
        result = manager.export_web_part(web_part_id)
        result.execute_query()
        return web_part_type_name(result.value), None
    except Exception as e:
        return None, str(e)[:300]


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    root_name, site_slug = sys.argv[1], sys.argv[2]

    output_dir = os.environ.get("SPX_OUTPUT_DIR", "./discovery_output")
    site_dir = os.path.join(output_dir, "extraction", root_name, site_slug)
    with open(os.path.join(site_dir, "site_metadata.json"), encoding="utf-8") as f:
        site_url = json.load(f)["Url"]

    base_url, username, password, ca_bundle = get_config()
    parsed = urlparse(base_url)
    site_url = f"{parsed.scheme}://{parsed.netloc}{urlparse(site_url).path}"
    ctx = build_context(site_url, username, password, ca_bundle)

    out_dir = os.path.join(site_dir, "pages")
    content_dir = os.path.join(out_dir, "content")
    os.makedirs(content_dir, exist_ok=True)

    inventory = {"site_url": site_url, "errors": []}

    # Match by template.
    lists = ctx.web.lists.get().execute_query()
    page_libs = [
        lst
        for lst in lists
        if lst.properties.get("BaseTemplate") in PAGE_LIBRARY_TEMPLATES
    ]
    inventory["page_libraries"] = [
        {
            "title": lst.properties.get("Title"),
            "root_folder": lst.properties.get("EntityTypeName"),
            "item_count": lst.properties.get("ItemCount"),
            "versioning": lst.properties.get("EnableVersioning"),
            "base_template": lst.properties.get("BaseTemplate"),
        }
        for lst in page_libs
    ]
    print(f"[INFO] page libraries: {len(page_libs)}")

    inventory["pages"] = []
    for lib in page_libs:
        try:
            # Every page, through server-driven paging: a single .top(N) read
            # silently stopped at N pages.
            items = (
                lib.items.select(["*", "FileLeafRef", "FileRef"])
                .get_all(page_size=100)
                .execute_query()
            )
        except Exception as e:
            inventory["errors"].append({"step": "list_items", "error": str(e)[:300]})
            continue
        for item in items:
            props = item.properties
            name = props.get("FileLeafRef") or f"item_{props.get('Id')}"
            page = {
                "library": lib.properties.get("Title"),
                "name": name,
                "id": props.get("Id"),
                "content_type": props.get("ContentTypeId"),
                "version": props.get("OData__UIVersionString"),
                "created": props.get("Created"),
                "modified": props.get("Modified"),
                "author_id": props.get("AuthorId"),
                "editor_id": props.get("EditorId"),
                "moderation": props.get("OData__ModerationStatus"),
                "fs_object_type": props.get("FileSystemObjectType"),
                "layout": props.get("PublishingPageLayout"),
                "field_names": sorted(props.keys()),
                "content_fields": {},
                "web_parts": [],
            }
            for field in CONTENT_FIELDS:
                value = props.get(field)
                if value:
                    path = os.path.join(content_dir, f"{safe_name(name)}.{field}.html")
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(value)
                    page["content_fields"][field] = len(value.encode("utf-8"))

            file_url = props.get("FileRef")

            if file_url:
                try:
                    res = fetch_versions(ctx, file_url)
                    page["history_labels"] = [h["label"] for h in res["history"]]
                except Exception as e:
                    page["history_error"] = str(e)[:300]

            if not file_url:
                page["web_parts_error"] = "FileRef missing, web parts not queried"
            elif name.lower().endswith(".aspx"):
                try:
                    wpm = ctx.web.get_file_by_server_relative_url(
                        file_url
                    ).get_limited_webpart_manager(
                        1
                    )  # 1 = shared view
                    parts, refused = read_web_parts(wpm)
                    if refused:
                        page["web_parts_details_errors"] = refused
                    for part in parts:
                        web_part = describe_web_part(part)
                        type_name, type_error = fetch_web_part_type(wpm, web_part["id"])
                        web_part["type_name"] = type_name
                        if type_error:
                            web_part["type_error"] = type_error
                        page["web_parts"].append(web_part)
                except Exception as e:
                    page["web_parts_error"] = str(e)[:300]
            inventory["pages"].append(page)

    # Quick Launch (left navigation).
    try:
        nodes = ctx.web.navigation.quick_launch.get().execute_query()
        inventory["quick_launch"] = [
            {
                "title": n.properties.get("Title"),
                "url": n.properties.get("Url"),
                "id": n.properties.get("Id"),
                "is_external": n.properties.get("IsExternal"),
            }
            for n in nodes
        ]
    except Exception as e:
        inventory["errors"].append({"step": "quick_launch", "error": str(e)[:300]})

    with open(
        os.path.join(out_dir, "pages_inventory.json"), "w", encoding="utf-8"
    ) as f:
        json.dump(inventory, f, ensure_ascii=False, indent=2, default=str)

    with_content = sum(1 for p in inventory["pages"] if p["content_fields"])
    with_parts = sum(1 for p in inventory["pages"] if p["web_parts"])
    with_parts_errors = sum(1 for p in inventory["pages"] if p.get("web_parts_error"))
    with_history = sum(1 for p in inventory["pages"] if "history_labels" in p)
    with_history_errors = sum(1 for p in inventory["pages"] if p.get("history_error"))
    web_parts = [w for p in inventory["pages"] for w in p["web_parts"]]
    typed = sum(1 for w in web_parts if w.get("type_name"))
    type_errors = sum(1 for w in web_parts if w.get("type_error"))
    fewer_details = sum(
        1 for p in inventory["pages"] if p.get("web_parts_details_errors")
    )
    print(
        f"[INFO] pages: {len(inventory['pages'])}, with body: {with_content}, "
        f"with web parts: {with_parts}, web parts errors: {with_parts_errors}, "
        f"history queried: {with_history}, history errors: {with_history_errors}, "
        f"errors: {len(inventory['errors'])}"
    )
    print(
        f"[INFO] web parts: {len(web_parts)}, typed: {typed}, "
        f"type errors: {type_errors}, "
        f"pages read with fewer details: {fewer_details}"
    )
    print(f"[INFO] written to {out_dir}")


if __name__ == "__main__":
    main()
