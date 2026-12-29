---
name: zotero-docx-citations
description: Put active (live) Zotero citations into Word .docx files. Write plain DOI placeholders in the text, then run one script that turns them all into real Zotero fields. Use this whenever a .docx being created or edited contains literature citations or references (manuscripts, grant proposals, reviews, responses to reviewers), and whenever the user mentions Zotero, active/live citations, citation fields, DOIs in a Word file, converting DOIs to citations, or adding a reference to a document - even if they do not say "Zotero". Also use it to look up a paper's DOI in the user's Zotero library. Combine it with the docx skill, which handles the rest of the document.
---

# Active Zotero citations in .docx files

Never write Zotero field codes by hand. Each one is 1-3 KB of JSON, and small mistakes break it. Write a DOI in
the text instead, and let `scripts/zcite.py` convert every DOI in one run. It wraps the
[`zotero-word-citations`](https://github.com/Payam-PJD/zotero-word-citations) package, v0.4.1 or later.

Needs Windows, desktop Word and Zotero running. Below, `ZCITE` stands for
`python "<folder of this SKILL.md>/scripts/zcite.py"`, with the full path filled in.

## Workflow

**1. Get the DOIs.** Do not cite a DOI from memory without checking it: a wrong DOI often belongs to a real but
unrelated paper, and `cite` would add that paper to the user's library.

```
ZCITE find "array programming"               # search the Zotero library: DOI | author year | title
ZCITE check 10.1038/s41586-020-2649-2 10...  # read-only: DOI -> title
```

`find` matches title, creator and year; add `--everything` for abstracts and full text. It is much cheaper than
calling Zotero's API directly. `check` marks each DOI:

| Mark | Meaning |
|---|---|
| `LIBRARY` | already in Zotero |
| `NEW` | on Crossref only; `cite` will add it to Zotero |
| `MANUAL` | real, but not on Crossref (arXiv, Zenodo, datasets), so `cite` cannot add it. Ask the user to add it with Zotero's **Add Item by Identifier** (magic wand), then it converts normally |
| `BAD` | no such DOI: a typo or invented |
| `UNKNOWN` | the lookup failed; try again |

Compare every title with the paper you meant. The script cannot tell that a valid DOI is the wrong one.

**2. Write the document with placeholders** in square brackets, one bracket per citation, DOIs separated by commas:

```
Scientific Python is built on array libraries.[10.1038/s41586-020-2649-2, 10.1038/s41592-019-0686-2]
```

The whole bracket becomes one citation. Put it where the citation mark belongs: for superscript styles such as AMA,
after the punctuation with no space; for author-date or bracketed-number styles, before the full stop with a space.
Do not type citation numbers or a reference list, because Zotero generates both.

DOIs are fine as the working state while a draft is changing. Convert when the user asks for Zotero citations or
when delivering the finished file.

**3. Convert.**

```
ZCITE cite draft.docx                # writes draft_zotero.docx, leaves draft.docx alone
ZCITE cite paper.docx --in-place     # updates the file itself, keeps a timestamped backup
```

Use `--in-place` for a file that already has Zotero fields, so that there is one current version. A short document
takes about 10-30 s; a proposal with 160 citations and tracked changes takes about 5 minutes, so run
long ones in the background.

| Option | Use |
|---|---|
| `--format square` | Convert only `[...]` placeholders. **Use it when other DOIs must stay as text**, such as a typed reference list or a data-availability link. By default every DOI in the file is converted: bare, URL, `(...)`, `{...}`, `\cite{...}` |
| `--no-add-missing` | Do not add anything to Zotero; missing DOIs stay as text |
| `--style apa` | Style for a document with no Zotero settings yet (default `american-medical-association`). Ignored otherwise. Installed styles are the file names in `~/Zotero/styles` |
| `-o PATH`, `--force` | Choose the output; replace an existing one |

**4. Read the short output.** Exit code 0 means everything converted, 1 is an error, and 2 means something needs
attention. Fix the cause and run it again; fields already made are kept.

- `ADDED TO ZOTERO` - tell the user which papers were added.
- `UNRESOLVED` / `LEFT AS TEXT` - if one DOI in a bracket fails, the whole bracket stays as text so that no reference
  is lost silently. Correct that DOI.
- `DOIs STILL IN TEXT` - expected with `--format`, otherwise a missed placeholder.

Open the full `*_doi_report.txt` only if this summary is not enough; it can run to tens of KB.

**5. Tell the user to finish in Word:** open the file and click **Zotero > Refresh**. This is required, not
cosmetic: until then the numbers are provisional, and citations added to an existing document restart from 1. For the
reference list, they click **Zotero > Add/Edit Bibliography** where it should go, once per document.

## Editing a file that already has Zotero fields

The converted file is now the master copy. Add new `[DOI]` placeholders to it and run `cite --in-place`.

- Edit around the existing fields. Do not rebuild the file from extracted text or through pandoc or Markdown, and do
  not set `paragraph.text` in python-docx on a paragraph that has a citation: each of these destroys the fields.
- To move a sentence that has a citation, move its runs. If that is awkward, delete the field and write the
  DOI placeholder again.
- The user's own Word edits are in the file on disk only after they save. If the script says the file is open, ask
  them to save and close it; do not close Word yourself.

## Limits

- Page numbers, prefixes ("see ...") and suppressed authors are not supported. The user adds these with Zotero's
  Add/Edit Citation.
- A source with no DOI cannot be converted. Leave a visible note such as `[CITE: Smith 2019, no DOI]` and list these
  for the user to insert by hand.
- Word comments are not scanned. Main text, tables, footnotes, endnotes, text boxes, headers and footers are.
- If the library holds duplicates of a paper, the first by item key is cited, always the same one.
- New papers are saved to whatever library or collection is selected in Zotero. If one is `UNRESOLVED` because it "did
  not become visible", a group library is probably selected: ask the user to select My Library, then run again.

## If it does not run

- **Package missing or too old:** the error prints the exact `pip install` command to run, for the same Python that
  runs the script. Versions before 0.4.0 can silently drop references, so do not work around the version check.
- **Zotero not answering:** ask the user to open it and check Settings > Advanced > "Allow other applications on this
  computer to communicate with Zotero".
