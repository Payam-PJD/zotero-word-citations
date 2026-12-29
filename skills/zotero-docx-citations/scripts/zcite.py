"""Compact front end to the zotero-word-citations package.

    zcite.py find  "search words" [-n 10]     search the Zotero library, print DOIs
    zcite.py check DOI [DOI ...] | FILE.docx  read-only: DOI -> title, flags bad ones
    zcite.py cite  FILE.docx [options]        replace DOIs with active Zotero fields

Output is deliberately short; the full audit goes to a report file.
Exit codes: 0 all good, 1 error, 2 finished but something needs attention.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from datetime import datetime
import json
import os
from pathlib import Path
import re
import shutil
import sys
from urllib.error import HTTPError
from urllib.parse import quote
from urllib.request import Request, urlopen
import xml.etree.ElementTree as ET
from zipfile import ZipFile

MIN_VERSION = (0, 4, 1)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ASSETS = Path(__file__).resolve().parent.parent / "assets"  # may hold a local wheel
REPOSITORY = "git+https://github.com/Payam-PJD/zotero-word-citations.git"


class Problem(Exception):
    """An expected failure whose message is all the caller needs."""


def load_package():
    source = next(iter(sorted(ASSETS.glob("*.whl"), reverse=True)), REPOSITORY)
    fix = f'Install it with: "{sys.executable}" -m pip install --upgrade "{source}"'
    try:
        import zotero_word_citations as package
    except ImportError:
        raise Problem(f"zotero-word-citations is not installed in this Python. {fix}")
    version = tuple(int(x) for x in re.findall(r"\d+", package.__version__)[:3])
    if version < MIN_VERSION:
        raise Problem(
            f"zotero-word-citations {package.__version__} is too old: 0.4.1 or later "
            f"is needed. {fix}"
        )
    return package


class _SharedWord:
    """Pass everything through to one Word instance, but ignore Quit()."""

    def __init__(self, app):
        object.__setattr__(self, "_app", app)

    def __getattr__(self, name):
        return getattr(self._app, name)

    def __setattr__(self, name, value):
        setattr(self._app, name, value)

    def Quit(self, *_args):
        pass


@contextmanager
def one_word():
    """Let every phase of the package reuse one hidden Word.

    The package starts Word separately to scan, convert and re-check, and each
    start costs 15-20 s. This is a private instance: the user's own Word windows
    are never touched. The package still closes and reopens each document.
    """

    import win32com.client

    original = win32com.client.DispatchEx
    app = original("Word.Application")
    win32com.client.DispatchEx = lambda *_args, **_kwargs: _SharedWord(app)
    try:
        yield
    finally:
        win32com.client.DispatchEx = original
        app.Quit(0)


def connect():
    from zotero_word_citations.zotero import ZoteroClient, ZoteroError

    client = ZoteroClient()
    try:
        client.wait_until_available(timeout=8.0)
    except ZoteroError:
        raise Problem(
            "Zotero is not answering on port 23119. Ask the user to open Zotero and "
            "enable Settings > Advanced > 'Allow other applications on this computer "
            "to communicate with Zotero'."
        )
    return client


def short(text: str, width: int = 110) -> str:
    text = " ".join(str(text).split())
    return text if len(text) <= width else text[: width - 3] + "..."


def describe(data: dict) -> str:
    """'Smith 2021 | Title' from a Zotero item's data block."""

    creators = data.get("creators") or [{}]
    author = creators[0].get("lastName") or creators[0].get("name") or "?"
    year = re.search(r"\b(?:1[6-9]|20)\d\d\b", str(data.get("date", "")))
    return f"{author} {year.group(0) if year else 'n.d.'} | {short(data.get('title', ''))}"


def crossref(doi: str) -> tuple[str, str]:
    """Return (state, description); state is 'ok', 'manual', 'bad' or 'unknown'.

    The package imports from Crossref only. arXiv, Zenodo and similar DOIs are
    real but registered elsewhere, so doi.org is asked before calling one bad.
    """

    agent = {"User-Agent": "zotero-word-citations (DOI check)"}
    state = "ok"
    try:
        try:
            request = Request(
                f"https://api.crossref.org/works/{quote(doi, safe='')}", headers=agent
            )
            with urlopen(request, timeout=20) as response:
                meta = json.load(response)["message"]
        except HTTPError as exc:
            if exc.code != 404:
                raise
            state = "manual"
            request = Request(
                f"https://doi.org/{quote(doi)}",
                headers={**agent, "Accept": "application/vnd.citationstyles.csl+json"},
            )
            with urlopen(request, timeout=20) as response:
                meta = json.load(response)
    except HTTPError as exc:
        if exc.code == 404:
            return "bad", "no such DOI"
        return "unknown", f"DOI lookup returned HTTP {exc.code}"
    except (OSError, ValueError, KeyError) as exc:
        return "unknown", f"DOI lookup failed: {exc}"
    if not meta.get("title"):
        return "bad", "registered, but has no title"
    people = meta.get("author") or [{}]
    author = people[0].get("family") or people[0].get("name") or "?"
    parts = (meta.get("issued", {}).get("date-parts") or [[None]])[0]
    year = parts[0] if parts and parts[0] else "n.d."
    title = meta["title"] if isinstance(meta["title"], str) else meta["title"][0]
    return state, f"{author} {year} | {short(title)}"


def docx_path(value: str) -> Path:
    path = Path(value).expanduser().resolve()
    if not path.is_file():
        raise Problem(f"File not found: {path}")
    if path.suffix.casefold() != ".docx":
        raise Problem("Only .docx files are supported.")
    return path


def is_open_in_word(path: Path) -> bool:
    # Word drops the first characters of long names in its lock-file name.
    return any(
        path.with_name("~$" + stem).exists()
        for stem in (path.name, path.name[1:], path.name[2:])
    )


def count_citation_fields(path: Path) -> int:
    """Count Zotero citation fields from the raw XML, independently of Word."""

    total = 0
    with ZipFile(path) as archive:
        for name in archive.namelist():
            if re.fullmatch(r"word/(document|footnotes|endnotes|header\d*|footer\d*)\.xml", name):
                root = ET.fromstring(archive.read(name))
                code = "".join(node.text or "" for node in root.iter(W + "instrText"))
                total += code.count("ADDIN ZOTERO_ITEM CSL_CITATION")
    return total


def document_style(path: Path) -> str:
    with ZipFile(path) as archive:
        if "docProps/custom.xml" not in archive.namelist():
            return ""
        root = ET.fromstring(archive.read("docProps/custom.xml"))
    prefs = "".join(
        "".join(prop.itertext())
        for prop in root
        if str(prop.get("name", "")).startswith("ZOTERO_PREF_")
    )
    found = re.search(r'<style id="([^"]+)"', prefs)
    return found.group(1).rsplit("/", 1)[-1] if found else ""


def cmd_find(args) -> int:
    client = connect()
    items, _ = client._request_json(
        "/api/users/0/items/top",
        {
            "q": args.query,
            "qmode": "everything" if args.everything else "titleCreatorYear",
            "itemType": "-attachment",
            "format": "json",
            "limit": args.n,
        },
    )
    lines = (
        f"{item['data'].get('DOI') or '(no DOI)'} | {describe(item['data'])}" for item in items
    )
    for line in dict.fromkeys(lines):  # libraries often hold duplicate records
        print(line)
    if not items:
        print("No matches. Try fewer words, or --everything to search abstracts and full text.")
    return 0


def cmd_check(args) -> int:
    from zotero_word_citations.doi import normalize_doi

    client = connect()
    if len(args.target) == 1 and args.target[0].casefold().endswith(".docx"):
        from zotero_word_citations.word import scan_word_document

        warnings: list[str] = []
        source = docx_path(args.target[0])
        with one_word():
            groups = scan_word_document(source, formats=args.format, warnings=warnings)
        dois = list(dict.fromkeys(doi for group in groups for doi in group.dois))
        print(f"{len(groups)} placeholders, {len(dois)} unique DOIs")
        for warning in warnings:
            print(f"WARNING {short(warning, 200)}")
    else:
        dois = list(dict.fromkeys(normalize_doi(value) for value in args.target))

    def look_up(doi: str) -> tuple[str, str]:
        matches = client.search_exact_doi(doi)
        if matches:
            return "LIBRARY", describe(matches[0].get("data", {}))
        state, text = crossref(doi)
        return {"ok": "NEW"}.get(state, state.upper()), text

    with ThreadPoolExecutor(4) as pool:
        results = list(pool.map(look_up, dois))
    for doi, (state, text) in zip(dois, results):
        print(f"{state:8}{doi} | {text}")
    states = [state for state, _ in results]
    if "NEW" in states:
        print(f"{states.count('NEW')} NEW item(s) would be added to Zotero by 'cite'.")
    if "MANUAL" in states:
        print("MANUAL: real, but the user must add it with Zotero's 'Add Item by Identifier'.")
    return 0 if set(states) <= {"LIBRARY", "NEW"} else 2


def cmd_cite(args) -> int:
    from zotero_word_citations import cite_document

    source = docx_path(args.file)
    if args.in_place:
        if args.output:
            raise Problem("Use either --in-place or -o, not both.")
        final = source
        work = source.with_name(f"{source.stem}.zcite-tmp.docx")
        if work.exists():
            raise Problem(f"Leftover working file, inspect it first: {work}")
    else:
        final = (
            Path(args.output).expanduser().resolve()
            if args.output
            else source.with_name(f"{source.stem}_zotero.docx")
        )
        work = final
        if final == source:
            raise Problem("Output equals input; use --in-place to update the file itself.")
        if final.exists() and not args.force:
            raise Problem(f"Output exists: {final}. Pass --force to replace it, or -o.")
    for path in {source, final}:
        if is_open_in_word(path):
            raise Problem(f"{path.name} is open in Word. Ask the user to save and close it.")

    connect()
    report = final.with_name(f"{final.stem}_doi_report.txt")
    style = args.style if args.style.startswith("http") else (
        f"http://www.zotero.org/styles/{args.style}"
    )
    with one_word():
        result = cite_document(
            source,
            work,
            report_path=report,
            formats=args.format,
            add_missing=not args.no_add_missing,
            force=args.force,
            style_id=style,
            verbose=False,
        )
    if not result.discovered_groups:
        report.unlink(missing_ok=True)
        for warning in result.warnings:
            print(f"WARNING {short(warning, 200)}")
        print("No DOI placeholders found; nothing was changed.")
        return 2 if result.warnings else 0

    inserted = len(result.inserted_citations)
    attention = False
    if result.output_path is not None:
        before, after = count_citation_fields(source), count_citation_fields(work)
        if after != before + inserted:
            raise Problem(
                f"Field count mismatch: {before} before + {inserted} new, but {after} in "
                f"{work}. The original is unchanged; do not use that output."
            )
        if args.in_place:
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
            backup = source.with_name(f"{source.stem}_before_zotero_{stamp}.docx")
            shutil.copy2(source, backup)
            os.replace(work, source)
            print(f"Backup: {backup}")
        print(f"Output: {final}")
        print(
            f"{inserted}/{len(result.discovered_groups)} placeholders are now active fields "
            f"({before} existing kept). Style: {document_style(final) or 'unknown'}"
        )
    else:
        attention = True
        print("No output created: no placeholder could be fully resolved.")

    for item in result.doi_outcomes:
        if item.status == "metadata-fetched-and-added":
            print(f"ADDED TO ZOTERO {item.doi} | {short(item.title)}")
        elif item.status != "already-present":
            attention = True
            print(f"UNRESOLVED {item.doi} | {short(item.message, 200)}")
    skipped = [x for x in result.placeholder_outcomes if x.status == "skipped"]
    for item in skipped:
        print(f"LEFT AS TEXT {short(item.group.source, 160)}")
    if result.left_in_prose:
        attention = True
        print(f"DOIs STILL IN TEXT {', '.join(result.left_in_prose)}")
    for warning in result.warnings:
        if "LEFT IN PROSE" not in warning:
            attention = True
            print(f"WARNING {short(warning, 200)}")
    print(f"Report: {report}")
    return 2 if attention else 0


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    commands = parser.add_subparsers(dest="command", required=True)

    find = commands.add_parser("find", help="search the Zotero library for DOIs")
    find.add_argument("query")
    find.add_argument("-n", type=int, default=10)
    find.add_argument("--everything", action="store_true", help="also search abstracts/full text")
    find.set_defaults(run=cmd_find)

    formats = ("bare", "url", "doi-prefix", "round", "square", "curly", "bibtex")
    check = commands.add_parser("check", help="read-only DOI check")
    check.add_argument("target", nargs="+", help="DOIs, or one .docx file")
    check.add_argument("--format", action="append", choices=formats)
    check.set_defaults(run=cmd_check)

    cite = commands.add_parser("cite", help="replace DOIs with active Zotero fields")
    cite.add_argument("file")
    cite.add_argument("-o", "--output")
    cite.add_argument("--in-place", action="store_true", help="update the file, keeping a backup")
    cite.add_argument("--force", action="store_true", help="replace an existing output file")
    cite.add_argument("--format", action="append", choices=formats, help="convert only this form")
    cite.add_argument("--no-add-missing", action="store_true", help="never add items to Zotero")
    cite.add_argument(
        "--style",
        default="american-medical-association",
        help="CSL style name, used only if the document has no Zotero preferences yet",
    )
    cite.set_defaults(run=cmd_cite)

    args = parser.parse_args()
    try:
        load_package()
        return args.run(args)
    except Problem as exc:
        print(f"ERROR {exc}", file=sys.stderr)
    except Exception as exc:  # WordError / ZoteroError / ValueError and COM failures
        print(f"ERROR {type(exc).__name__}: {exc}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
