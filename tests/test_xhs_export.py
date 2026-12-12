import csv
import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import xhs_comments_export as xhs


class _FakeResp:
    def __init__(self, payload: dict) -> None:
        self._bytes = json.dumps(payload, ensure_ascii=False).encode("utf-8")

    def read(self) -> bytes:
        return self._bytes

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


class TestXhsCommentsExport(unittest.TestCase):
    def test_extract_target_formats(self) -> None:
        t1 = xhs.extract_target("https://www.xiaohongshu.com/explore/69edd938000000001b0222be?xsec_token=abc")
        self.assertEqual(t1["id"], "69edd938000000001b0222be")
        self.assertEqual(xhs.target_query_param(t1), {"id": "69edd938000000001b0222be"})

        t2 = xhs.extract_target("这篇防晒太绝了 http://xhslink.com/a/DemoShort 复制打开小红书")
        self.assertIsNone(t2["id"])
        self.assertEqual(t2["url"], "http://xhslink.com/a/DemoShort")
        self.assertEqual(xhs.target_query_param(t2), {"url": "http://xhslink.com/a/DemoShort"})

        t3 = xhs.extract_target("69edd938000000001b0222be")
        self.assertEqual(t3["id"], "69edd938000000001b0222be")

    def test_dry_run_requires_no_key(self) -> None:
        rc = xhs.main(["export", "--url", "69edd938000000001b0222be", "--max-pages", "5", "--with-replies", "--dry-run"])
        self.assertEqual(rc, 0)
        rc2 = xhs.main(["search-export", "--keyword", "敏感肌防晒", "--notes", "3", "--dry-run"])
        self.assertEqual(rc2, 0)

    def test_export_with_replies_xlsx_and_for_ai(self) -> None:
        calls: list[tuple[str, dict[str, list[str]]]] = []

        def fake_opener(req, timeout=60):
            parsed = urlparse(req.full_url)
            q = parse_qs(parsed.query)
            calls.append((parsed.path, q))
            if parsed.path.endswith("/notes/get"):
                # Must pass strictly one of id or url
                self.assertEqual(int("id" in q) + int("url" in q), 1)
                return _FakeResp(
                    {
                        "code": "ok",
                        "data": {
                            "item": {
                                "id": "69edd938000000001b0222be",
                                "title": "敏感肌防晒真实测评",
                                "url": "https://www.xiaohongshu.com/explore/69edd938000000001b0222be",
                                "author": {"id": "u_auth", "name": "护肤课代表"},
                                "metrics": {"likes": 5200, "favorites": 3100, "comments": 420, "shares": 88},
                                "created_at": "2026-12-10T10:00:00Z",
                            }
                        },
                    }
                )
            if parsed.path.endswith("/comments/list"):
                self.assertEqual(int("id" in q) + int("url" in q), 1)
                return _FakeResp(
                    {
                        "code": "ok",
                        "data": {
                            "items": [
                                {
                                    "id": "c_top_1",
                                    "text": "油痘肌会闷痘吗？",
                                    "author": {"id": "u1", "name": "用户甲"},
                                    "likes": 66,
                                    "reply_count": 2,
                                    "created_at": "2026-12-10T11:00:00Z",
                                },
                                {
                                    "id": "c_top_2",
                                    "text": "已回购三支！",
                                    "author": {"id": "u2", "name": "用户乙"},
                                    "likes": 12,
                                    "reply_count": 0,
                                    "created_at": "2026-12-10T12:00:00Z",
                                },
                            ]
                        },
                        "page": {"next_cursor": None, "has_more": False},
                    }
                )
            if parsed.path.endswith("/comments/replies/list"):
                self.assertEqual(q["id"][0], "c_top_1")
                self.assertEqual(q["post_id"][0], "69edd938000000001b0222be")
                return _FakeResp(
                    {
                        "code": "ok",
                        "data": {
                            "items": [
                                {
                                    "id": "c_sub_1",
                                    "text": "混油用了一周完全不闷痘",
                                    "author": {"id": "u3", "name": "回复丙"},
                                    "likes": 9,
                                    "reply_count": 0,
                                    "created_at": "2026-12-10T11:30:00Z",
                                }
                            ]
                        },
                        "page": {"next_cursor": None, "has_more": False},
                    }
                )
            raise AssertionError(f"Unexpected path: {parsed.path}")

        client = xhs.FeedMCPHttpClient(api_key="fmk_test", opener=fake_opener)
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "sunscreen.xlsx"
            rc = xhs.main(
                [
                    "export",
                    "--url",
                    "http://xhslink.com/a/DemoShort",
                    "--with-note",
                    "--with-replies",
                    "--format",
                    "xlsx,csv,json",
                    "--out",
                    str(out_xlsx),
                ],
                client=client,
            )
            self.assertEqual(rc, 0)
            # Only 1 reply call (skipped c_top_2 with reply_count=0)
            reply_calls = [p for p, _ in calls if p.endswith("/replies/list")]
            self.assertEqual(len(reply_calls), 1)

            # Verify valid multi-sheet xlsx
            with zipfile.ZipFile(out_xlsx, "r") as zf:
                s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                s2 = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
                self.assertIn("油痘肌会闷痘吗？", s1)
                self.assertIn("混油用了一周完全不闷痘", s1)
                self.assertIn("二级回复", s1)
                self.assertIn("敏感肌防晒真实测评", s2)

            # Verify --for-ai strips author_name & author_id
            ai_csv = Path(tmp) / "ai_clean.csv"
            rc2 = xhs.main(
                ["export", "--url", "69edd938000000001b0222be", "--for-ai", "--format", "csv", "--out", str(ai_csv)],
                client=client,
            )
            self.assertEqual(rc2, 0)
            with ai_csv.open("r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                self.assertNotIn("author_name", reader.fieldnames)
                self.assertNotIn("author_id", reader.fieldnames)
                rows = list(reader)
                self.assertEqual(len(rows), 2)

    def test_search_export_pipeline(self) -> None:
        def fake_opener(req, timeout=60):
            parsed = urlparse(req.full_url)
            if parsed.path.endswith("/notes/search"):
                return _FakeResp(
                    {
                        "code": "ok",
                        "data": {
                            "items": [
                                {
                                    "id": "69edd938000000001b0222be",
                                    "title": "露营帐篷避坑指南",
                                    "url": "https://www.xiaohongshu.com/explore/69edd938000000001b0222be",
                                    "author": {"name": "户外玩家"},
                                    "metrics": {"likes": 800, "comments": 30},
                                }
                            ]
                        },
                        "page": {"next_cursor": None, "has_more": False},
                    }
                )
            return _FakeResp(
                {
                    "code": "ok",
                    "data": {"items": [{"id": "c1", "text": "防雨性能怎么样？", "author": {"name": "路人"}, "likes": 5, "reply_count": 0}]},
                    "page": {"next_cursor": None, "has_more": False},
                }
            )

        client = xhs.FeedMCPHttpClient(api_key="fmk_test", opener=fake_opener)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "camping.xlsx"
            rc = xhs.main(["search-export", "--keyword", "露营帐篷", "--notes", "1", "--out", str(out)], client=client)
            self.assertEqual(rc, 0)
            self.assertTrue(out.exists())
            self.assertTrue(out.with_suffix(".csv").exists())


if __name__ == "__main__":
    unittest.main()
