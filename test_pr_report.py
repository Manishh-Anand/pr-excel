import tempfile
import unittest
from io import StringIO
from pathlib import Path
from unittest.mock import Mock, patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from pr_report import GitHub, collect, main, repository


class ReportTest(unittest.TestCase):
    def test_enterprise_endpoints_and_repository_url(self):
        host, repo = repository("https://github-ct.int.automotive-wan.com/HBS-EPB/IntegrationStream")
        api = GitHub(host, repo, "secret")
        self.assertEqual(api.root, "https://github-ct.int.automotive-wan.com/api/v3/repos/HBS-EPB/IntegrationStream/")
        self.assertEqual(api.graphql, "https://github-ct.int.automotive-wan.com/api/graphql")
        for url in ["http://host/owner/repo", "https://host@evil.com/owner/repo",
                    "https://host/owner/repo?token=x", "https://host/owner/repo/extra"]:
            with self.assertRaises(ValueError):
                repository(url)

    def test_prompt_to_workbook(self):
        def batch(repo, branch, cursor=None):
            num = 1 if branch == "release/v2" else 3 if cursor else 2
            pr = {"number": num, "files": {"nodes": [{"path": "=file.py", "changeType": "MODIFIED"}]},
                    "labels": {"nodes": [{"name": "bug"}, {"name": "urgent"}],
                               "pageInfo": {"hasNextPage": False}},
                    "title": "=literal", "body": "a"*33000, "merged_at": None if num == 2 else "2025-01-02T00:00:00Z",
                    "created_at": "2025-01-01T00:00:00Z", "closed_at": "2025-01-02T00:00:00Z",
                    "changed_files": 2 if num == 2 else 1}
            return {"nodes": [pr], "totalCount": 1 if num == 1 else 2,
                    "pageInfo": {"hasNextPage": num == 2, "endCursor": "next"}}

        with tempfile.TemporaryDirectory() as tmp, patch.object(Path, "cwd", return_value=Path(tmp)), \
                patch("pr_report.getpass", return_value="fixture-secret"), \
                patch("builtins.input", side_effect=["https://github-ct.int.automotive-wan.com/example/repo.git", "release/v2", "main"]), \
                patch.object(GitHub, "batch", side_effect=batch), \
                patch.object(GitHub, "get", return_value=([{"filename": "=file.py", "status": "modified"}], False)) as get:
            main()
            get.assert_called_once_with("pulls/2/files", page=1, per_page=100)
            with ZipFile(next(Path(tmp).glob("*.xlsx"))) as book:
                ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
                for cell, expected in {"B6": 1, "C6": 2, "D9": -50, "C10": 1.5, "C11": 24,
                                       "C13": 1, "B20": 1, "C20": 2}.items():
                    value = sheet.find(f'.//s:c[@r="{cell}"]/s:v', ns)
                    self.assertEqual(float(value.text), expected)
                detail = ET.fromstring(book.read("xl/worksheets/sheet2.xml"))
                self.assertIsNone(detail.find('.//s:c[@r="B6"]/s:f', ns))
                self.assertIsNotNone(detail.find('.//s:c[@r="P6"]', ns))
                self.assertEqual(detail.find('.//s:autoFilter', ns).attrib["ref"], "A5:J6")
                strings = ET.fromstring(book.read("xl/sharedStrings.xml"))
                self.assertIn("bug, urgent", "".join(strings.itertext()))
                self.assertIn(b"https://github-ct.int.automotive-wan.com/example/repo/pull/1",
                              book.read("xl/worksheets/_rels/sheet2.xml.rels"))
                self.assertNotIn(b"fixture-secret", b"".join(book.read(p) for p in book.namelist()))

    def test_100_small_prs_in_four_requests(self):
        def batch(repo, branch, cursor=None):
            start = (50 if branch == "b" else 0) + (25 if cursor else 0)
            nodes = [{"number": n, "changed_files": 1, "closed_at": "2026-01-01",
                      "labels": {"nodes": [{"name": "review"}], "pageInfo": {"hasNextPage": False}},
                      "files": {"nodes": [{"path": "readme", "changeType": "DELETED"}]}}
                     for n in range(start+1, start+26)]
            return {"nodes": nodes, "totalCount": 50,
                    "pageInfo": {"hasNextPage": not cursor, "endCursor": "page2"}}

        api = Mock()
        api.batch.side_effect = batch
        console = StringIO()
        with patch("sys.stdout", console), patch.object(console, "isatty", return_value=True):
            result = collect(api, "owner/repo", ["a", "b"])
        self.assertEqual([len(branch) for branch in result], [50, 50])
        self.assertEqual(result[0][0][1], [("readme", "removed", "")])
        self.assertEqual(result[0][0][0]["label_names"], ["review"])
        self.assertEqual(api.batch.call_count, 4)
        api.pages.assert_not_called()
        self.assertIn("100/100 PRs | Fetch ETA", console.getvalue())
        self.assertLess(console.getvalue().count("\n"), 5)

    def test_label_overflow_uses_all_rest_pages(self):
        api = Mock()
        api.batch.side_effect = lambda repo, branch, cursor=None: {
            "nodes": [{"number": 7, "changed_files": 0, "closed_at": "2026-01-01",
                       "files": {"nodes": []},
                       "labels": {"nodes": [{"name": "first"}], "pageInfo": {"hasNextPage": True}}}],
            "totalCount": 1, "pageInfo": {"hasNextPage": False, "endCursor": None}}
        api.pages.side_effect = lambda path: iter([{"name": "first"}, {"name": "last"}])
        with patch("sys.stdout", StringIO()):
            groups = collect(api, "owner/repo", ["a", "b"])
        self.assertEqual(groups[0][0][0]["label_names"], ["first", "last"])
        api.pages.assert_called_with("issues/7/labels")


if __name__ == "__main__":
    unittest.main()
