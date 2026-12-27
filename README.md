# SharePoint On-Premises Extractor

Raw, exhaustive extraction of an on-premises SharePoint farm (built and used on SharePoint Server 2019), to prepare a migration to another platform.

It extracts, site by site:

- document libraries: one `.meta.json` per file and per folder (document sets included), then the binaries;
- the version history of each file, with the binaries of past versions;
- generic lists: items, schema, item attachments, and the version history of each item;
- permissions of each site, of lists with broken inheritance, and of folders, files and list items with their own permissions;
- wiki and publishing pages (inventory, body, page history);
- the user table of each site collection.

Nothing is transformed: files (OneNote notebooks included) are copied as they are, and every library or list schema is read from the server rather than assumed.

## How it works

- Python, run in Docker.
- NTLM authentication through `office365-rest-python-client` 2.6.2 and `requests_ntlm`. Version 3.0.0 of the client no longer supports NTLM.
- Classic SharePoint REST API (`_api/...`), not Microsoft Graph.
- All calls go through one persistent HTTP session with adaptive throttling: a base delay of 0.3 s between calls (`SPX_BASE_DELAY`), doubled when the server is under strain (up to 5 s), then eased back. Strain is a 429 or 5xx answer, a connection error, or an answer slower than 3 s plus 1 s per MB received.
- Every step can resume. Lists and libraries unchanged since the last success are skipped (`LastItemModifiedDate`), unless their `.state.json` predates the current format; file and list item versions are resumed per file and per item. A single-site run is merged into the root's `run_summary.json`; `--all-from-discovery` rewrites it at the end of the run.
- Downloads use several threads. Each file is written to `<file>.spx-part`, then renamed, so a file under its final name is always complete. It is given the server's modification date (`Modified`).
- Every HTTP call is logged to SQLite (`<SPX_OUTPUT_DIR>/monitoring.sqlite3`), which the bundled Grafana can read.

System lists are recognised by their internal name (`EntityTypeName`) and template (`BaseTemplate`), and roles by their type (`RoleTypeKind`), so the extraction does not depend on the site language.

## Requirements

- Docker with Docker Compose.
- Network access to the SharePoint farm.
- An account with read access to the sites to extract (NTLM, `DOMAIN\user`). To find every site collection under the root, it needs read access to the whole web application (e.g. a *Full Read* user policy); without it, only the root collection is crawled and the failure is listed in `discovery_errors_<root>.json`.
- If the farm's certificate comes from an internal CA: the CA bundle in PEM format (see [TLS](#tls)).

## Quick start

```bash
cp .env.example .env
# fill in .env (see Configuration)

docker compose build

# once: check that the server certificate is accepted
docker compose run --rm spx-extractor python src/tools/check_tls.py

# interactive menu
docker compose run --rm spx-extractor
```

The menu runs nothing without confirmation.

## Configuration

All settings are environment variables, read from `.env` by Docker Compose.

| Variable | Required | Description |
|---|---|---|
| `SPX_SITE_URL` | yes | URL of the site collection to extract (the *root*). Host-named (`https://intranet.example.org`) or path-based (`https://sp.example.org/sites/hr`). |
| `SPX_ROOT_NAME` | yes | Short label you choose for that root, e.g. `hr`. Not read from SharePoint. Letters, digits, `-` and `_` only. It is the `<root>` in output paths (see [Root name](#root-name)). |
| `SPX_USERNAME` | yes | NTLM account, e.g. `DOMAIN\user`. |
| `SPX_PASSWORD` | yes | Its password. |
| `SPX_CA_BUNDLE` | no | Path of a PEM CA bundle, as seen from the container (e.g. `/app/certs/ca_bundle.pem`). Empty: certifi's public CA list. |
| `SPX_OUTPUT_DIR` | no | Output folder, default `./discovery_output`. |
| `SPX_INSPECT_PATH` | no | Path inspected by the diagnostic `inspect_path.py`, default the root itself. |
| `SPX_INSPECT_LIST` | no | List whose fields `inspect_path.py` also prints. |
| `SPX_DOCKER_SUBNET` | no | Subnet of the extractor's Docker network, default `10.200.0.0/24` (see [Docker network](#docker-network)). |
| `SPX_MONITOR_DB` | no | SQLite file for the HTTP call log, default `<SPX_OUTPUT_DIR>/monitoring.sqlite3`. |
| `SPX_BASE_DELAY` | no | Seconds between two calls, default `0.3`, from `0.05` to `5`. It caps the request rate, whatever the number of workers: about 3 requests/s at `0.3`, 20 at `0.05`. Agree on a lower value with the farm's administrator first. |
| `SPX_WORKERS` | no | Parallel downloads of `download_files.py`, default `6`, up to `20`. |

### Root name

`SPX_ROOT_NAME` is a label of your own, not a SharePoint title or URL segment. The extractor uses it only to name what it writes, so you can tell several roots apart in the same output folder:

| `SPX_SITE_URL` | `SPX_ROOT_NAME` | Written to |
|---|---|---|
| `https://intranet.example.org` | `intranet` | `discovery_output/sites_index_intranet.json`, `discovery_output/extraction/intranet/` |
| `https://sp.example.org/sites/hr` | `hr` | `discovery_output/sites_index_hr.json`, `discovery_output/extraction/hr/` |

- Give each root its own name. Two roots under the same name overwrite each other's discovery index and mix their extractions.
- Keep the same name for a root from one run to the next. The extraction and download steps find the sites through `sites_index_<root>.json` and resume from the files under `extraction/<root>/`: with a new name, they no longer find the previous work and start from scratch in a new folder.

One root is one `SPX_SITE_URL` + `SPX_ROOT_NAME` pair, and every script works on that root only. To process another one without editing `.env`, override both:

```bash
docker compose run --rm \
  -e SPX_SITE_URL=https://sp.example.org/sites/finance \
  -e SPX_ROOT_NAME=finance \
  spx-extractor
```

## Workflow

For each root, in this order:

| Step | Menu entry | Command |
|---|---|---|
| 1. Find the sites | Site discovery > Recursive crawl | `python src/discovery/discover_sites.py` |
| 2. Metadata and permissions | Metadata and permissions extraction > All sites | `python src/extraction/extract_metadata.py --all-from-discovery discovery_output/sites_index_<root>.json` |
| 3. List attachments | List attachments extraction | `python src/extraction/extract_list_attachments.py --all` |
| 4. Version history | Version history extraction | `python src/extraction/extract_versions.py --all` |
| 5. List item history | List item history extraction | `python src/extraction/extract_list_versions.py --all` |
| 6. Check errors | Consolidate errors | `python src/extraction/consolidate_errors.py` |
| 7. Download files | File download | `python src/extraction/download_files.py --all [limit]` |
| 8. Download past versions | (command line only) | `python src/extraction/download_versions.py <site>` |
| 9. Statistics | Statistics | `python src/extraction/aggregate_stats.py --output stats_summary.json` |

Commands run in the container, from the project root: `docker compose run --rm spx-extractor python ...`.

- Step 1 lists the root's site collections through `SiteData.asmx` (for a root at `/`, every collection on its host; for `/sites/hr`, only those under that path), then crawls the subsites of each.
- Paths use the default `SPX_OUTPUT_DIR` (`discovery_output`).
- `<site>` is the site's folder name under `discovery_output/extraction/<root>/`: `_root` for the root site itself (`SPX_SITE_URL`), else the last segment of its URL, or the whole path joined with `-` when several sites of the root share that segment.
- A single site can be extracted with `extract_metadata.py /sites/hr/team`. Its result is merged into the root's `run_summary.json`.
- `extract_metadata.py --permissions-all` (menu: Permissions catch-up) extracts the permissions of every site already extracted without error whose `permissions.json` is missing or predates the current format (`format` 2, which adds folder, file and item permissions). Up-to-date files are skipped.
- Permissions are read for every list but the hidden ones the metadata extraction skips: system lists such as `SitePages` or `Style Library` are kept, as only their content is skipped. Folders, files and items are scanned for their own permissions: one paged read per non-empty list, then one role assignment read per item found. SharePoint group members are read once per site. Anything that could not be read is listed in `items_scan_errors`.
- `download_files.py` also works per site (`--site <site>`) or per library (`<site path> <library title>`), with `--workers N` (default `SPX_WORKERS`, else 6) and `--limit N`.
- A file already downloaded is skipped, unless its `Modified` in the `.meta.json` is later than the local copy's modification date: it is then downloaded again (`updated` in the summary), and the old copy stays until the new one is complete. Re-run step 2 before step 7 to pick up changes. Its size is not compared: SharePoint writes the document properties into some files (old Office formats, `.msg`) as they are downloaded, so they rarely match `FileSizeDisplay`. List attachments are only downloaded once.
- Each step ends with a `Recap:` line: its duration, what it read or downloaded in this run (skipped items not counted) with a rate per minute, and for downloads the volume with a rate per second.
- Do not run two scripts on the same root at the same time.

### Command line examples

The menu only runs the scripts above: everything can be run without it, from the project root. `-T` gives plain output that can be written to a log file, and `python -u` writes it line by line. Each block below works on the active root of `.env`; to run it on another one, add `-e SPX_SITE_URL=... -e SPX_ROOT_NAME=...` after `run` (see [Configuration](#configuration)).

One site, from metadata to past versions. The first script takes the site's path, the others its folder (`<site>`, see above). Here the site `/sites/hr/team`, in the folder `team`:

```bash
docker compose run --rm -T spx-extractor sh -c '
  python -u src/extraction/extract_metadata.py /sites/hr/team
  python -u src/extraction/extract_list_attachments.py team
  python -u src/extraction/extract_versions.py team
  python -u src/extraction/extract_list_versions.py team
  python -u src/extraction/download_files.py --site team
  python -u src/extraction/download_versions.py team
'
```

For the site at `SPX_SITE_URL` itself, give its path (`/sites/hr` for `https://sp.example.org/sites/hr`, `/` for `https://intranet.example.org`) and the folder `_root`.

A whole root, every step in order. It stops if the discovery does not reach the root; any other step that fails leaves its errors in its summary and the next steps still run. Errors are consolidated at the end of step 2.

```bash
docker compose run --rm -T spx-extractor sh -c '
  out="${SPX_OUTPUT_DIR:-./discovery_output}"
  python -u src/discovery/discover_sites.py || exit 1
  python -u src/extraction/extract_metadata.py --all-from-discovery "$out/sites_index_$SPX_ROOT_NAME.json"
  python -u src/extraction/extract_list_attachments.py --all
  python -u src/extraction/extract_versions.py --all
  python -u src/extraction/extract_list_versions.py --all
  python -u src/extraction/download_files.py --all
  for site in "$out/extraction/$SPX_ROOT_NAME"/*/; do
    if [ -f "$site/site_metadata.json" ]; then
      python -u src/extraction/download_versions.py "$(basename "$site")"
    fi
  done
  python -u src/extraction/aggregate_stats.py --output stats_summary.json
'
```

A long run in the background, its output in a log file, here the download of every file of the root:

```bash
nohup docker compose run --rm -T spx-extractor python -u src/extraction/download_files.py --all > download.log 2>&1 &
tail -f download.log
```

Every step can resume: if a run is interrupted, run the same command again.

## Output

```
discovery_output/
├── sites_index_<root>.json, sites_tree_<root>.json, discovery_errors_<root>.json
└── extraction/<root>/
    ├── run_summary.json, permissions_run_summary.json,
    │   versions_run_summary.json, attachments_run_summary.json,
    │   list_versions_run_summary.json
    └── <site>/
        ├── site_metadata.json
        ├── permissions.json                        site permissions, lists and items with broken inheritance
        ├── documents/<library>/
        │   ├── _schema_columns.json, .state.json
        │   ├── <folders>/<folder>/                 created even when empty
        │   ├── <folders>/<folder>.meta.json        folder or document set metadata
        │   └── <folders>/<file>                    binary
        │       <folders>/<file>.meta.json          metadata
        │       <folders>/<file>.versions.json      version history
        │       <folders>/<file>.history/<version><ext>
        ├── lists/<list>/
        │   ├── items.json, _schema_columns.json, .state.json
        │   ├── items_versions.json                 item history, + .versions_state.json
        │   └── attachments/<item id>/<file>        attachment + <file>.meta.json
        └── pages/                                  page inventory, bodies and history
```

`run_summary.json` lists, per site, the libraries and lists extracted, those skipped and why, and the errors.

## Scripts

Entry point: `src/main.py`, the interactive menu started by default in the container. Every script also runs on its own; run it without arguments to see its usage.

| Folder | Script | Purpose |
|---|---|---|
| `discovery/` | `discover_sites.py` | Every site collection under the root (`SiteData.asmx`), then every subsite of each (breadth-first over `_api/web/webs`) |
| | `discover_personal_sites.py` | Estimate of personal sites through the Search API (`SPX_SITE_URL` = My Site host) |
| | `inspect_path.py` | Lists, libraries and subsites under `SPX_INSPECT_PATH` |
| `extraction/` | `extract_metadata.py` | Schemas, file metadata, list items and permissions |
| | `extract_list_attachments.py` | Metadata of list item attachments |
| | `extract_versions.py` | `<file>.versions.json` for each versioned file |
| | `extract_list_versions.py` | `items_versions.json` for each list whose items have a history |
| | `download_files.py` | Binaries of files and attachments |
| | `download_versions.py` | Binaries of past versions, size checked to the byte |
| | `enrich_file_meta.py` | Adds the title, created / modified dates and authors to a site's `.meta.json` |
| | `extract_site_users.py` | User table of a site collection (`site_users.json`), to resolve the `<Column>Id` fields of list items |
| | `inventory_site_pages.py`, `extract_page_history.py` | Page inventory of a site (web parts included, see [Page inventory](#page-inventory)), version history of a page |
| | `aggregate_stats.py` | Counts and volumes from the files on disk, no SharePoint call |
| | `consolidate_errors.py` | All errors of all `run_summary.json` files, to `errors_consolidated.csv` |
| `reporting/` | `extract_full_control_members.py` | CSV of people with full control on each site (`--role` adds custom roles) |
| `tools/` | `check_tls.py` | TLS pre-flight check, and why a certificate is refused |
| | `probe_one_call.py` | One authenticated call, to check access to a host |
| | `check_broken_sites.py` | Unauthenticated HTTP check of the sites in error |
| | `check_hidden_list.py` | Analysis of the hidden lists that were skipped |
| | `check_broken_inheritance.py` | Broken permission inheritance per root |
| | `check_subweb_name_conflicts.py` | Subsite names that collide with another name |
| | `check_list_id_fields.py`, `probe_list_fields.py` | Checks of user / lookup id fields in extracted lists |
| | `inventory_site.py`, `inspect_lists_and_views.py` | Reference counts of an extracted site; lists and views on the server compared with the disk |
| `src/` | `sharepoint_client.py`, `persistent_session.py`, `site_urls.py`, `monitoring.py` | Configuration and connection, HTTP session and throttling, URLs, HTTP call log |

## Version history

- `extract_versions.py` writes `<file>.versions.json` for each file that can have a history: the current version, then each past one (label, size, date, author, comment, URL). `0.1` drafts are skipped, and so are `1.0` files in a library without minor versions. With minor versions, `1.0` is usually published from drafts `0.1`, `0.2`…, so these files are queried; the setting is read once per library.
- `extract_list_versions.py` writes `lists/<list>/items_versions.json`: for each item that can have a history, its current label and every version, the current one included, with the field values SharePoint returns for it (system fields included, names as the `/versions` endpoint spells them). Labels are read in every list, versioned or not, as a list whose versioning was turned off keeps its past versions: one paged read per non-empty list, then one call per item, with the same `0.1` / `1.0` rule as files. `--dry-run` reads the labels only and counts the items that would be queried. Unchanged lists are skipped (`.versions_state.json`), and items whose label is the one saved are not read again.
- `download_versions.py <site>` downloads past versions to `<file>.history/<label><ext>`. A file whose size differs from the server's is deleted and counted as an error.
- Each version is read from its `_vti_history` URL. SharePoint 2019 answers 404 there for pages (`.aspx`), so on a 404 the version is read through the REST API (`versions/getById(<id>)/$value`).

Known limits:

- Unpublished `0.1` drafts have no history and are skipped.
- Versions the library did not keep (versioning disabled, version limit reached) cannot be recovered through the API.
- Deleted AD accounts have no login any more, only their display name.

## Page inventory

`inventory_site_pages.py <root> <site>` reads the wiki and publishing page libraries of a site already extracted by step 2 (it reads its `site_metadata.json`). `<root>` is the root name and `<site>` the site's folder under `discovery_output/extraction/<root>/`. It writes `pages/pages_inventory.json` in that folder, and the body of each page under `pages/content/`:

```bash
docker compose run --rm spx-extractor python src/extraction/inventory_site_pages.py <root> <site>
```

`pages_inventory.json` holds the site URL (`site_url`), the page libraries (`page_libraries`), one entry per page (`pages`), the Quick Launch navigation (`quick_launch`) and the errors of the run (`errors`). A page entry lists its fields (`field_names`), the size of each body (`content_fields`), its version labels (`history_labels`) and its web parts (`web_parts`).

The web parts of a classic page (`.aspx`) are read in the shared view (`GetLimitedWebPartManager(1)`). Each entry of `web_parts` has:

| Key | Value |
|---|---|
| `id`, `title` | `WebPartDefinition.Id`, `WebPart.Title` |
| `title_url` | `WebPart.TitleUrl` |
| `zone_id` | `WebPartDefinition.ZoneId`: the zone identifier, as the server returns it (the API reference describes nothing more) |
| `zone_index` | `WebPart.ZoneIndex`: its index in the zone (0 for the first, according to the API reference) |
| `hidden`, `is_closed` | `WebPart.Hidden` and `WebPart.IsClosed`, as the server returns them |
| `properties` | `WebPart.Properties`: the name / value pairs of the web part (`{}` when it has none) |
| `type_name` | The .NET type, read from the XML export of the web part (`ExportWebPart`), as the type followed by its assembly when the export gives it. SharePoint 2019 exports in two formats, depending on the web part: the `name` of `metaData/type` in the `.webpart` format, `TypeName` and `Assembly` in the older `.dwp` format |
| `type_error` | Only when there is no `type_name`: why |
| `webpart_type`, `webpart_keys`, `raw_keys` | Unchanged. `webpart_type` is the Python class the client library gives the object (`WebPart`), not a SharePoint type. The two lists are the names of the values the read returned: they tell a value the server did not return from a `null` it did |

- The first read asks for everything above. A server that refuses it gets a poorer read: the position and state without `properties`, then `id`, `title` and `title_url` alone, which is what the inventory used to read. The errors of the refused reads are listed in `web_parts_details_errors` on the page, and a value the read did not ask for is `null`.
- If even the last read fails, the page has `web_parts_error` and no web part.
- The export is one more call per web part. If it fails, `type_name` is `null` and `type_error` gives the reason; the rest of the web part is kept. A web part whose export mode is none cannot be exported: the server answers 400.
- The console shows counts only: pages and web parts read, typed, and with errors.

## TLS

Without `SPX_CA_BUNDLE`, the server certificate is checked against certifi's public CA list. TLS verification is never disabled.

If the farm uses an internal CA:

1. Get the **root** certificate of that CA from your IT team, in PEM format. A root's `subject` and `issuer` are identical:
   ```bash
   openssl x509 -in root.pem -noout -subject -issuer -fingerprint -sha256
   ```
   Have the fingerprint confirmed by your IT team. Do not take it from the output of `openssl s_client -showcerts`, which shows what the server (or a proxy) sends.
2. Put it, with any other required root, in a bundle under `certs/`, e.g. `certs/ca_bundle.pem`. The project folder is mounted at `/app` in the container, and `certs/` is ignored by Git.
3. Set `SPX_CA_BUNDLE=/app/certs/ca_bundle.pem` in `.env`.
4. Check: `docker compose run --rm spx-extractor python src/tools/check_tls.py [host ...]`. It tells a missing CA from a network device that presents its own certificate (TLS inspection).

## Monitoring

`docker compose up -d grafana` starts Grafana on port 3000, with the SQLite plugin, reading `SPX_OUTPUT_DIR` (mounted at `/app/discovery_output`). Add a SQLite data source on `/app/discovery_output/monitoring.sqlite3` to follow calls, errors and delays during a long run. `python src/monitoring.py` prints a refreshing summary in the terminal.

## Docker network

`docker-compose.yml` gives the extractor network a fixed subnet, `10.200.0.0/24` by default. If that range overlaps your SharePoint servers, your LAN or another Docker network ("Pool overlaps with other one on this address space"), set another one with `SPX_DOCKER_SUBNET` in `.env`. A Docker bridge on the same range as a server captures its traffic, and connections fail with "No route to host".

## Security

- `.env` holds credentials. It is ignored by Git (as is any `.env*` copy, except `.env.example`): never commit it, and keep it private (`chmod 600 .env`).
- Outputs (the `SPX_OUTPUT_DIR` folder, CSV reports, `stats_summary.json`) hold site, list and people names, and the downloaded files themselves. `discovery_output*/`, `*.csv` and `stats_summary.json` are ignored by Git: if you change `SPX_OUTPUT_DIR`, keep a `discovery_output` prefix or a folder outside the repository.
- Console output is limited to names and counts, never file contents or field values.
- A full extraction reads everything the account can read. Use an account scoped to what you are allowed to extract.

## Development

See [CONTRIBUTING.md](CONTRIBUTING.md) for how to report bugs and propose changes.

```bash
pip install -r requirements.txt -r requirements-dev.txt
python3 -m unittest discover -s tests
black src tests
```

Tests make no network call.

## License

[MIT](LICENSE)

## Security

To report a vulnerability, see [SECURITY.md](SECURITY.md). Do not open a public issue for security problems.
