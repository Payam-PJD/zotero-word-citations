"""Opt-in tests against desktop Word, using disposable synthetic documents.

Run with ZWC_TEST_WORD=1. No Zotero library writes or private fixtures are needed.
"""

import hashlib
import os
from pathlib import Path
import tempfile
import unittest

from zotero_word_citations.word import (
    _force_final_view,
    _iter_story_ranges,
    _restore_view,
    convert_word_document,
    scan_word_document,
)
from zotero_word_citations.zotero import ZoteroRecord


@unittest.skipUnless(os.environ.get("ZWC_TEST_WORD") == "1", "requires desktop Word; set ZWC_TEST_WORD=1")
class WordIntegrationTests(unittest.TestCase):
    def setUp(self):
        import win32com.client

        self.directory = tempfile.TemporaryDirectory(prefix="zwc-integration-")
        self.addCleanup(self.directory.cleanup)
        self.source = Path(self.directory.name) / "tracked.docx"
        self.output = Path(self.directory.name) / "cited.docx"
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0
        self.addCleanup(self.word.Quit)
        document = self.word.Documents.Add()
        try:
            document.Content.Text = (
                "Context \U0001f9e0 Removed (10.9000/deleted).\r"
                "Removed hyperlink https://doi.org/10.9000/deleted-link\r"
                "Evidence supportsword10.1000/one, 10.2000/two.\r"
                "Repeat (10.1000/one).\r"
                "Hyperlink https://doi.org/10.3000/three\r"
                "Existing [existing] after (10.4000/four).\r"
                "Internal (10.5000/fiCUTve).\r"
            )
            document.Hyperlinks.Add(
                self._find(document, "https://doi.org/10.3000/three"),
                "https://doi.org/10.3000/three",
            )
            document.Hyperlinks.Add(
                self._find(document, "https://doi.org/10.9000/deleted-link"),
                "https://doi.org/10.9000/deleted-link",
            )
            field = document.Fields.Add(self._find(document, "[existing]"), 35, "{Citation}", True)
            field.Code.Text = ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"existing","citationItems":[]} '
            field.Result.Text = "1"
            document.Sections(1).Footers(1).Range.Text = "Footer (10.6000/six)."
            document.Comments.Add(self._find(document, "Evidence"), "Retain this comment.")
            document.TrackRevisions = True
            self._find(document, "Removed (10.9000/deleted).").Delete()
            self._find(document, "Removed hyperlink https://doi.org/10.9000/deleted-link").Delete()
            self._find(document, "CUT").Delete()
            document.ActiveWindow.View.RevisionsFilter.Markup = 2
            document.SaveAs2(str(self.source), FileFormat=16)
        finally:
            document.Close(SaveChanges=0)

    @staticmethod
    def _find(document, text):
        target = document.Content.Duplicate
        if not target.Find.Execute(FindText=text, Forward=True, Wrap=0, MatchWildcards=False):
            raise AssertionError(f"Fixture text not found: {text!r}")
        return target

    def _inventory(self, path):
        document = self.word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False)
        view = None
        try:
            view = _force_final_view(document)
            fields = []
            for _, _, story in _iter_story_ranges(document):
                for index in range(1, int(story.Fields.Count) + 1):
                    field = story.Fields(index)
                    fields.append((int(field.Type), str(field.Code.Text), str(field.Result.Text)))
            return {
                "fields": fields,
                "comments": [str(document.Comments(i).Range.Text) for i in range(1, document.Comments.Count + 1)],
                "revisions": [str(document.Revisions(i).Range.Text) for i in range(1, document.Revisions.Count + 1)],
                "tracking": bool(document.TrackRevisions),
            }
        finally:
            _restore_view(view)
            document.Close(SaveChanges=0)

    def test_tracked_changes_hyperlinks_and_other_stories_round_trip(self):
        before_hash = hashlib.sha256(self.source.read_bytes()).hexdigest()
        before = self._inventory(self.source)
        warnings = []
        groups = scan_word_document(self.source, warnings=warnings)
        self.assertEqual(5, len(groups))
        self.assertEqual(
            {"10.1000/one", "10.2000/two", "10.3000/three", "10.4000/four", "10.6000/six"},
            {doi for group in groups for doi in group.dois},
        )
        self.assertEqual(1, len(warnings), warnings)
        self.assertIn("10.5000/five", warnings[0])

        records = {
            doi: ZoteroRecord(
                f"TEST{i:04d}", doi, "Synthetic test record",
                f"http://zotero.org/users/1/items/TEST{i:04d}",
                {"type": "article-journal", "title": "Synthetic test record"}, i,
            )
            for i, doi in enumerate(sorted({doi for group in groups for doi in group.dois}), 1)
        }
        inserted, _ = convert_word_document(self.source, self.output, groups, records, "9.0")
        self.assertEqual(5, len(inserted))
        after = self._inventory(self.output)
        self.assertEqual(before["tracking"], after["tracking"])
        self.assertEqual(before["comments"], after["comments"])
        self.assertEqual(before["revisions"], after["revisions"])
        old_field = next(field for field in before["fields"] if '"existing"' in field[1])
        self.assertIn(old_field, after["fields"])
        self.assertEqual(6, sum(kind == 81 for kind, code, _ in after["fields"] if "ZOTERO_ITEM" in code))
        self.assertEqual(before_hash, hashlib.sha256(self.source.read_bytes()).hexdigest())


if __name__ == "__main__":
    unittest.main()
