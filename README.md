# Zotero Word Citations

Windows package and CLI that discovers DOI placeholders throughout a `.docx`,
writes a `dois.txt` audit beside the input, resolves each DOI against Zotero,
adds missing records through the running Zotero desktop app, and replaces resolvable
placeholders with genuine Word `ADDIN ZOTERO_ITEM CSL_CITATION` fields.

The source document is never overwritten. Existing active Zotero citations and
bibliographies are excluded in full: neither their hidden field-code JSON nor
their displayed results are scanned or edited.

> **Alpha software:** work on a copy of important documents and review the
> generated file before adopting it. This independent project is not affiliated
> with or endorsed by Zotero or Microsoft.

## Requirements

- Windows with desktop Microsoft Word installed
- Zotero running with its local HTTP API enabled (default port `23119`)
- Optional: a cloud-configured `zotero-cli` if you explicitly want it as a
  secondary import route
- Python 3.10+

## Installation

Install the latest version directly from GitHub:

```powershell
py -m pip install --upgrade "git+https://github.com/Payam-PJD/zotero-word-citations.git"
```

If `py` is unavailable, use `python` in the same command. To install from a
local clone instead:

```powershell
git clone https://github.com/Payam-PJD/zotero-word-citations.git
cd zotero-word-citations
py -m pip install .
```

Verify the installation:

```powershell
py -m zotero_word_citations --help
py -m zotero_word_citations --version
zotero-word-cite --help
```

The second form requires Python's Scripts folder to be on `PATH`; the first
form works without that extra entry.

## Use from a terminal

```powershell
zotero-word-cite "C:\research\my-document.docx"
```

The equivalent command that does not depend on the Scripts folder being on
`PATH` is:

```powershell
py -m zotero_word_citations "C:\research\my-document.docx"
```

The command prints four progress stages and creates:

- `my-document_zotero_cited.docx`
- `dois.txt`

Open the output in Word and select **Zotero > Refresh** to let Zotero/citeproc
finalize numbering, sorting, prefixes, and the selected citation style.

Use an explicit output or report path when needed:

```powershell
zotero-word-cite input.docx --output cited.docx --report input-dois.txt
```

An existing output is protected unless `--force` is supplied.

## DOI forms detected by default

With no `--format` option, the detector processes every supported form:

```text
10.1000/example
doi: 10.1000/example
https://doi.org/10.1000/example
(10.1000/example)
[10.1000/one, 10.1000/two]
{10.1000/one; 10.1000/two}
10.1000/one - 10.1000/two
\citep{10.1000/one,10.1000/two}
```

DOIs may touch adjacent prose without a space. Comma-, semicolon-, hyphen-, and
inline-space-separated DOI sequences become one merged
Zotero citation field. Parentheses, brackets, braces, a DOI URL/prefix, and a
recognized LaTeX citation command are removed as part of the placeholder.
Sentence punctuation outside the placeholder is retained. A placeholder group
never extends across a paragraph or manual line break.

To restrict processing, repeat `--format` with one or more of:

```text
bare  url  doi-prefix  round  square  curly  bibtex
```

For example:

```powershell
zotero-word-cite input.docx --format round --format bibtex
```

The detector uses the standard `10.<registrant>/<suffix>` DOI shape plus broad
legacy-suffix support. Syntactically DOI-like strings are reported even if no
metadata service recognizes them.

## Missing and duplicate records

- Existing DOI matches are case-insensitive and otherwise exact.
- Duplicate Zotero records are sorted alphabetically by their eight-character
  Zotero item key; the first key is cited.
- A missing DOI is fetched from Crossref and saved through the running Zotero
  desktop Connector API. This creates no attachment and requires no cloud API
  key.
- A cloud-configured CLI can be requested as a secondary fallback with
  `--zotero-cli zotero-cli`. The commonly installed local-mode CLI is read-only
  for this purpose and is therefore not used by default.
- After either import path, the package waits for the record to become visible
  in the desktop library before creating its field. Adjust this with
  `--sync-timeout SECONDS`.
- Use `--no-add-missing` when the library must remain read-only.
- If one DOI in a merged placeholder cannot be resolved, that entire placeholder
  is left unchanged so no source information is lost. Other complete
  placeholders are still converted.

The optional CLI path uses `linked_url` attachment mode, avoiding automatic PDF
downloads. The local Connector path adds metadata only.

## `dois.txt` audit

The report is initialized immediately after discovery and finalized at the end.
It records every unique DOI and occurrence, the source placeholder and location,
selected Zotero item key/title, duplicate candidates, and one of these outcomes:

- `ALREADY-PRESENT`
- `METADATA-FETCHED-AND-ADDED`
- `METADATA-NOT-FOUND`
- `FAILED`

Every placeholder is separately marked `CITED` or `SKIPPED`.
Warnings are recorded as well. After conversion, a `LEFT IN PROSE` section
lists any DOI-like text that unexpectedly remains outside protected Zotero
fields, after deliberately skipped placeholders are accounted for.

## Use from Jupyter/IPython

Install into the active notebook kernel if needed:

```python
%pip install --upgrade "git+https://github.com/Payam-PJD/zotero-word-citations.git"
```

Restart the kernel after **every installation or upgrade**. A running kernel
keeps the old modules (and any previously applied `zwc_fix` monkey patch) in
memory even after pip replaces the files. Version 0.4.0 and later include the
tracked-change and glued-DOI fixes; remove calls to `zwc_fix.apply()` from your
notebook and use the package directly in a fresh kernel.

Check the version and Python environment **inside that kernel**:

```python
import sys
import zotero_word_citations
print(zotero_word_citations.__version__)
print(sys.executable)
print(zotero_word_citations.__file__)
```

Then call the Python API:

```python
from zotero_word_citations import cite_document

result = cite_document(
    r"C:\research\draft.docx",
    output_path=r"C:\research\draft-cited.docx",
    report_path=r"C:\research\dois.txt",
    force=True,
)

print(result.output_path)
print(result.report_path)
for item in result.doi_outcomes:
    print(item.doi, item.status, item.selected_key)
```

Notebook progress messages are enabled by default. Set `verbose=False` for a
quiet run, or pass `progress=my_callback` to route messages to a widget/logger.

## Use with Claude

[`skills/zotero-docx-citations`](skills/zotero-docx-citations) is a skill for
Claude Code. Claude writes plain DOI placeholders while drafting a `.docx`, then
runs one script that converts them all with this package, instead of writing
field codes itself. The script can also search your Zotero library for DOIs and
check, without changing anything, which paper each DOI belongs to.

Install the package first, then copy the skill from a local clone:

```powershell
New-Item -ItemType Directory -Force "$HOME\.claude\skills" | Out-Null
Copy-Item -Recurse -Force skills\zotero-docx-citations "$HOME\.claude\skills\"
```

Claude uses it when you ask for citations in a Word document. The script also
works on its own:

```powershell
python skills\zotero-docx-citations\scripts\zcite.py --help
```

## Use from a Word VBA shortcut

The repository includes
[`vba/ZoteroWordCitations.bas`](vba/ZoteroWordCitations.bas). Its
`ZoteroCiteDOIsInActiveDocument` macro saves the active `.docx`, runs the same
Python package in a visible terminal, and opens the generated
`*_zotero_cited.docx`. It never overwrites the source document.

### Add the macro to Word

1. Install the Python package using the instructions above.
2. Download `ZoteroWordCitations.bas` from this repository.
3. In Word, press **Alt+F11** to open the Visual Basic Editor.
4. Select the **Normal** project so the macro is available to every document.
5. Choose **File > Import File**, select `ZoteroWordCitations.bas`, and save the
   Normal template when Word asks.
6. Open **File > Options > Quick Access Toolbar**.
7. Set **Choose commands from** to **Macros**, add
   `Normal.ZoteroWordCitations.ZoteroCiteDOIsInActiveDocument`, optionally
   rename it and choose an icon, then select **OK**.

Open and save a `.docx`, make it the active document, and select the new Quick
Access button. Keep Zotero running. The macro waits for conversion, opens the
new file when successful, and tells you to use **Zotero > Refresh**.

If the macro says that it cannot connect while Zotero is visibly open, open
**Zotero Settings > Advanced**, enable **Allow other applications on this
computer to communicate with Zotero**, restart Zotero, and try again. The
package retries the local connection briefly to accommodate a newly started
Zotero session.

The macro starts Python with the Windows launcher command `py`. If Word reports that Python
cannot be found, open the imported module in the Visual Basic Editor and change
this line to the full path of the Python installation where the package was
installed:

```vb
Private Const PYTHON_COMMAND As String = "C:\Users\your-name\AppData\Local\Programs\Python\Python312\python.exe"
```

The VBA module is plain source and is intentionally unsigned. Import macros
only from a source you trust. Organization-managed Word installations may
require an administrator-approved trusted location or a locally signed macro.

## Safety and field behavior

- The input path and output path must differ.
- Output is written through a temporary DOCX and committed only after Word is
  reopened and every inserted field is verified as type 81 (`ADDIN`).
- Zotero document preferences are preserved. If absent, valid field preferences
  are created using American Medical Association as the provisional style.
- Main text, footnotes, endnotes, text frames, and headers/footers are scanned.
- Every active Zotero citation or bibliography is treated as a protected
  envelope. This includes its hidden instruction/JSON, field markers, and
  displayed result.
- Other Word fields remain protected unless their entire displayed result is
  exactly one DOI placeholder. This narrow exception lets autoformatted DOI
  hyperlinks be replaced by a Zotero field while removing the complete old
  hyperlink field.
- Literal DOI placeholders before or after existing fields use Word's real
  character coordinates, so hidden Zotero JSON cannot shift a replacement onto
  the wrong text.
- Scanning and conversion are pinned to Word's Final revision view, so text in
  tracked deletions is not cited. Existing revisions and comments are retained.
- Citation replacements are inserted with revision tracking temporarily off,
  then the document's original `TrackRevisions` setting is restored. This keeps
  replacements from becoming pending tracked deletions/insertions.
- A mapped replacement is skipped with a warning if hidden/interleaved Word
  positions make its exact visible span unsafe to identify.
- A second overlap check runs immediately before insertion and aborts the
  conversion if a requested replacement touches any existing Zotero field.

## Development

Run the test suite on Windows:

```powershell
py -m pip install -e .
py -m unittest discover -s tests -v
```

GitHub Actions repeats the unit tests on Python 3.10 through 3.13. See
[`CONTRIBUTING.md`](CONTRIBUTING.md) for Word-field verification guidance.

For the desktop Word regression test, which creates disposable synthetic
documents with tracked deletions, comments, hyperlinks, existing citations,
Unicode text, and footer citations:

```powershell
$env:ZWC_TEST_WORD = "1"
python -m unittest discover -s tests -p test_word_integration.py -v
```

The desktop test needs Word installed and does not write to your Zotero library.

## If the offset error persists after upgrading

`Word text offsets changed before insertion` is a safety check that stops a
replacement from modifying unrelated text. Version 0.3.0 used text offsets that
were incorrect for documents with tracked changes. Upgrade with the **same
Python executable that runs the conversion**, then restart any notebook kernel.
The converter now prints its version and executable at startup; compare those
with `python -m zotero_word_citations --version`. The Windows `py` launcher,
Anaconda's `python`, and a notebook kernel can use different installations.

## License

MIT. See [`LICENSE`](LICENSE).
