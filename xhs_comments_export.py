#!/usr/bin/env python3
"""
xhs_comments_export.py — 小红书笔记评论与楼中楼一键导出 Excel (.xlsx) / CSV / AI 分析语料工具（基于 FeedMCP）
免登录、免 Cookie、免滑块、免 xsec_token；零第三方依赖，直接生成多工作表 .xlsx Excel 文件。
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import ssl
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as xml_escape

DEFAULT_BASE_URL = "https://api.feedmcp.com"
VERSION = "0.1.0"
PRICES = {
    "xiaohongshu.notes.search": 0.04,
    "xiaohongshu.notes.get": 0.03,
    "xiaohongshu.notes.comments.list": 0.03,
    "xiaohongshu.notes.comments.replies.list": 0.03,
}

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]")
_HEX24_RE = re.compile(r"(?:^|/|[^0-9a-fA-F])([0-9a-fA-F]{24})(?:$|[/?#&]|[^0-9a-fA-F])")
_URL_RE = re.compile(r"https?://[^\s\u4e00-\u9fff\"'<>]+", re.IGNORECASE)


def _ssl_context() -> ssl.SSLContext:
    try:
        import certifi  # type: ignore

        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


def extract_target(raw: str) -> dict[str, str | None] | None:
    """Extract a 24-hex Xiaohongshu note ID and/or URL from raw ID, explore link, or app share text."""
    s = (raw or "").strip()
    if not s:
        return None
    url_match = _URL_RE.search(s)
    url = url_match.group(0).rstrip(".,;!?)]】）") if url_match else None

    note_id = None
    if url:
        m = re.search(r"/(?:explore|discovery/item|item)/([0-9a-fA-F]{24})", url)
        if m:
            note_id = m.group(1).lower()
    if not note_id:
        m = _HEX24_RE.search(s)
        if m:
            note_id = m.group(1).lower()

    if not note_id and not url:
        return None
    return {"id": note_id, "url": url, "label": note_id or url}


def target_query_param(target: dict[str, str | None]) -> dict[str, str]:
    """Return strictly one of `id` or `url` (FeedMCP one_of_group='target')."""
    if target.get("id"):
        return {"id": str(target["id"])}
    if target.get("url"):
        return {"url": str(target["url"])}
    raise ValueError("无效的小红书笔记 ID 或链接。")


def estimate_cost(calls: list[tuple[str, int]]) -> float:
    return round(sum(PRICES.get(ep, 0.03) * count for ep, count in calls), 4)


def _col_letter(idx: int) -> str:
    letters = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _clean_xml_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        text = json.dumps(value, ensure_ascii=False)
    else:
        text = str(value)
    return _ILLEGAL_XML_RE.sub("", text)


def _build_sheet_xml(headers: list[str], rows: list[dict[str, Any]]) -> str:
    col_widths = [max(10, min(60, len(h) * 2 + 4)) for h in headers]
    xml_rows: list[str] = []

    header_cells = []
    for c_idx, h in enumerate(headers):
        ref = f"{_col_letter(c_idx)}1"
        header_cells.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t>{xml_escape(_clean_xml_text(h))}</t></is></c>')
    xml_rows.append(f'<row r="1">{"".join(header_cells)}</row>')

    for r_idx, row in enumerate(rows, start=2):
        cells = []
        for c_idx, h in enumerate(headers):
            val = row.get(h)
            ref = f"{_col_letter(c_idx)}{r_idx}"
            if isinstance(val, bool):
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{"true" if val else "false"}</t></is></c>')
            elif isinstance(val, (int, float)):
                cells.append(f'<c r="{ref}"><v>{val}</v></c>')
                col_widths[c_idx] = max(col_widths[c_idx], min(60, len(str(val)) + 3))
            elif val is not None and val != "":
                s = _clean_xml_text(val)
                if len(s) > 32700:
                    s = s[:32700] + "…"
                col_widths[c_idx] = max(col_widths[c_idx], min(60, min(len(s), 45) + 4))
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{xml_escape(s)}</t></is></c>')
        xml_rows.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(col_widths)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols_xml}</cols>"
        f'<sheetData>{"".join(xml_rows)}</sheetData>'
        "</worksheet>"
    )


def write_xlsx(sheets: list[tuple[str, list[str], list[dict[str, Any]]]], out_path: Path) -> None:
    """Write a standard multi-sheet .xlsx Excel workbook using only Python's standard library."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    safe_sheets = []
    for idx, (title, headers, rows) in enumerate(sheets, start=1):
        clean_title = re.sub(r"[:\\/?*\[\]]+", "_", title).strip()[:31] or f"Sheet{idx}"
        safe_sheets.append((clean_title, headers, rows))

    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    workbook_sheets = []
    workbook_rels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    ]
    for i, (name, _, _) in enumerate(safe_sheets, start=1):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        workbook_sheets.append(f'<sheet name="{xml_escape(name)}" sheetId="{i}" r:id="rId{i}"/>')
        workbook_rels.append(
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
        )
    content_types.append("</Types>")
    workbook_rels.append("</Relationships>")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{"".join(workbook_sheets)}</sheets>'
        "</workbook>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", "".join(workbook_rels))
        zf.writestr("xl/styles.xml", styles_xml)
        for i, (_, headers, rows) in enumerate(safe_sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", _build_sheet_xml(headers, rows))


def write_csv(headers: list[str], rows: list[dict[str, Any]], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({k: json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v for k, v in row.items()})


class FeedMCPHttpClient:
    def __init__(
        self,
        api_key: str | None = None,
        base_url: str = DEFAULT_BASE_URL,
        max_price: str | None = None,
        opener: Any = None,
    ) -> None:
        self.api_key = (api_key if api_key is not None else os.environ.get("FEEDMCP_API_KEY", "")).strip()
        self.base_url = base_url.rstrip("/")
        self.max_price = max_price
        self._opener = opener

    def call(self, endpoint: str, params: dict[str, Any], *, max_price: str | None = None) -> dict[str, Any]:
        if not self.api_key:
            raise RuntimeError(
                "未设置 FEEDMCP_API_KEY。请先前往 https://feedmcp.com/zh/console/keys/?utm_source=github-xhs-comments "
                "获取 API Key（邮箱注册即送 $0.10 试用额度，无需绑卡）。"
            )
        clean_params = {k: str(v) for k, v in params.items() if v is not None and v != ""}
        path = "/v1/" + endpoint.replace(".", "/")
        query = urllib.parse.urlencode(clean_params)
        url = f"{self.base_url}{path}" + (f"?{query}" if query else "")
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Accept": "application/json",
            "User-Agent": f"feedmcp-xhs-comments-export/{VERSION}",
            "Idempotency-Key": str(uuid.uuid4()),
        }
        effective_max = max_price or self.max_price
        if effective_max:
            headers["X-Max-Price"] = str(effective_max)

        req = urllib.request.Request(url, headers=headers, method="GET")
        try:
            if self._opener is not None:
                resp_cm = self._opener(req, timeout=60)
            else:
                ctx = _ssl_context() if url.startswith("https://") else None
                resp_cm = urllib.request.urlopen(req, timeout=60, context=ctx)
            with resp_cm as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:300]
            raise RuntimeError(f"FeedMCP HTTP {exc.code}: {detail}") from exc


NOTE_HEADERS = [
    "note_id",
    "note_title",
    "note_url",
    "author_name",
    "likes",
    "favorites",
    "comments_count",
    "shares",
    "exported_top_comments",
    "exported_replies",
    "created_at",
]

COMMENT_HEADERS = [
    "level",
    "note_id",
    "note_title",
    "note_url",
    "comment_id",
    "parent_comment_id",
    "parent_text",
    "author_name",
    "author_id",
    "likes",
    "reply_count",
    "created_at",
    "text",
]

AI_COMMENT_HEADERS = [
    "platform",
    "level",
    "note_title",
    "note_url",
    "parent_text",
    "likes",
    "created_at",
    "text",
]


def _collect_note_comments(
    client: FeedMCPHttpClient,
    target: dict[str, str | None],
    *,
    preset_note: dict[str, Any] | None,
    with_note: bool,
    sort: str,
    max_pages: int,
    max_comments: int,
    with_replies: bool,
    reply_pages: int,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    note_info: dict[str, Any] = dict(preset_note or {})
    note_id = str(note_info.get("id") or target.get("id") or "")
    note_url = str(note_info.get("url") or target.get("url") or (f"https://www.xiaohongshu.com/explore/{note_id}" if note_id else ""))

    # When only a short share link (e.g. xhslink.com) is given and replies are requested,
    # fetch note detail first so we have the 24-hex post_id required by replies.list.
    if (with_note or (with_replies and not note_id)) and not preset_note:
        res = client.call("xiaohongshu.notes.get", target_query_param(target), max_price="0.04")
        item = (res.get("data") or {}).get("item") or {}
        if item:
            note_info = item
            note_id = str(item.get("id") or note_id)
            note_url = str(item.get("url") or note_url)

    note_title = str(note_info.get("title") or "")
    nm = note_info.get("metrics") or {}
    na = note_info.get("author") or {}

    query_target = {"id": note_id} if note_id else target_query_param(target)
    rows: list[dict[str, Any]] = []
    top_count = 0
    reply_count_total = 0
    cursor: str | None = None

    for _ in range(max_pages):
        if len(rows) >= max_comments:
            break
        params: dict[str, Any] = {**query_target, "sort": sort}
        if cursor:
            params["cursor"] = cursor
        res = client.call("xiaohongshu.notes.comments.list", params, max_price="0.04")
        items = (res.get("data") or {}).get("items") or []
        if not items:
            break

        for c in items:
            if len(rows) >= max_comments:
                break
            cid = str(c.get("id") or "")
            ca = c.get("author") or {}
            ctext = str(c.get("text") or "")
            c_replies = int(c.get("reply_count") or 0)
            rows.append({
                "platform": "xiaohongshu",
                "level": "一级评论",
                "note_id": note_id,
                "note_title": note_title,
                "note_url": note_url,
                "comment_id": cid,
                "parent_comment_id": "",
                "parent_text": "",
                "author_name": str(ca.get("name") or ""),
                "author_id": str(ca.get("id") or ""),
                "likes": c.get("likes"),
                "reply_count": c_replies,
                "created_at": str(c.get("created_at") or ""),
                "text": ctext,
            })
            top_count += 1

            # Only fetch sub-comments (楼中楼) when reply_count > 0 to avoid wasted calls
            if with_replies and c_replies > 0 and cid and note_id and len(rows) < max_comments:
                r_cursor: str | None = None
                for _ in range(reply_pages):
                    if len(rows) >= max_comments:
                        break
                    r_params: dict[str, Any] = {"id": cid, "post_id": note_id}
                    if r_cursor:
                        r_params["cursor"] = r_cursor
                    r_res = client.call("xiaohongshu.notes.comments.replies.list", r_params, max_price="0.04")
                    r_items = (r_res.get("data") or {}).get("items") or []
                    if not r_items:
                        break
                    for r in r_items:
                        if len(rows) >= max_comments:
                            break
                        ra = r.get("author") or {}
                        rows.append({
                            "platform": "xiaohongshu",
                            "level": "二级回复",
                            "note_id": note_id,
                            "note_title": note_title,
                            "note_url": note_url,
                            "comment_id": str(r.get("id") or ""),
                            "parent_comment_id": cid,
                            "parent_text": ctext[:120],
                            "author_name": str(ra.get("name") or ""),
                            "author_id": str(ra.get("id") or ""),
                            "likes": r.get("likes"),
                            "reply_count": int(r.get("reply_count") or 0),
                            "created_at": str(r.get("created_at") or ""),
                            "text": str(r.get("text") or ""),
                        })
                        reply_count_total += 1
                    r_page = r_res.get("page") or {}
                    r_cursor = r_page.get("next_cursor")
                    if not r_cursor or not r_page.get("has_more", True):
                        break

        page = res.get("page") or {}
        cursor = page.get("next_cursor")
        if not cursor or not page.get("has_more", True):
            break

    note_row = {
        "note_id": note_id,
        "note_title": note_title,
        "note_url": note_url,
        "author_name": str(na.get("name") or ""),
        "likes": nm.get("likes"),
        "favorites": nm.get("favorites"),
        "comments_count": nm.get("comments"),
        "shares": nm.get("shares"),
        "exported_top_comments": top_count,
        "exported_replies": reply_count_total,
        "created_at": str(note_info.get("created_at") or ""),
    }
    return note_row, rows


def _write_outputs(
    out_base: Path,
    formats: list[str],
    note_rows: list[dict[str, Any]],
    comment_rows: list[dict[str, Any]],
    *,
    for_ai: bool,
) -> list[Path]:
    written: list[Path] = []
    # Allow user to pass either a directory or a file stem/path like ./xhs.xlsx
    if out_base.suffix.lower() in (".xlsx", ".csv", ".json"):
        stem = out_base.with_suffix("")
        explicit_ext = out_base.suffix.lower().lstrip(".")
        if explicit_ext not in formats:
            formats = [explicit_ext] + [f for f in formats if f != explicit_ext]
    else:
        out_base.mkdir(parents=True, exist_ok=True)
        stem = out_base / "xiaohongshu_comments"

    headers = AI_COMMENT_HEADERS if for_ai else COMMENT_HEADERS

    if "xlsx" in formats:
        xlsx_path = stem.with_suffix(".xlsx")
        sheets = [("全部评论", headers, comment_rows), ("笔记概览", NOTE_HEADERS, note_rows)]
        write_xlsx(sheets, xlsx_path)
        written.append(xlsx_path)

    if "csv" in formats:
        csv_path = stem.with_suffix(".csv")
        write_csv(headers, comment_rows, csv_path)
        written.append(csv_path)

    if "json" in formats:
        json_path = stem.with_suffix(".json")
        json_path.parent.mkdir(parents=True, exist_ok=True)
        export_comments = [{k: r.get(k) for k in headers} for r in comment_rows]
        payload = {"notes": note_rows, "comments": export_comments}
        json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        written.append(json_path)

    return written


def _load_targets(urls: list[str], urls_file: str | None) -> list[dict[str, str | None]]:
    raw_items = list(urls)
    if urls_file:
        for line in Path(urls_file).read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#"):
                raw_items.append(line)
    targets: list[dict[str, str | None]] = []
    seen: set[str] = set()
    for raw in raw_items:
        t = extract_target(raw)
        if not t:
            continue
        key = str(t["id"] or t["url"])
        if key not in seen:
            seen.add(key)
            targets.append(t)
    return targets


def cmd_export(args: argparse.Namespace, client: FeedMCPHttpClient) -> int:
    targets = _load_targets(args.url, args.urls_file)
    if not targets:
        raise RuntimeError("请通过 --url 或 --urls-file 提供至少一个小红书笔记链接或 24 位笔记 ID。")

    n_notes = len(targets)
    calls: list[tuple[str, int]] = [("xiaohongshu.notes.comments.list", n_notes * args.max_pages)]
    if args.with_note:
        calls.append(("xiaohongshu.notes.get", n_notes))
    base_cost = estimate_cost(calls)
    if args.dry_run:
        note_str = f" + 笔记详情 {n_notes} 次" if args.with_note else ""
        reply_str = f"；开启 --with-replies 后，每条有回复的一级评论额外 $0.03/页（最多 {args.reply_pages} 页）" if args.with_replies else ""
        print(
            f"[DRY RUN] 计划导出 {n_notes} 篇笔记（每篇最多 {args.max_pages} 页一级评论{note_str}），"
            f"一级评论上限费用约 ${base_cost:.4f} USD{reply_str}（失败或空列表不扣费）。"
        )
        return 0

    all_notes: list[dict[str, Any]] = []
    all_comments: list[dict[str, Any]] = []
    for target in targets:
        note_row, rows = _collect_note_comments(
            client,
            target,
            preset_note=None,
            with_note=args.with_note,
            sort=args.sort,
            max_pages=args.max_pages,
            max_comments=args.max_comments,
            with_replies=args.with_replies,
            reply_pages=args.reply_pages,
        )
        all_notes.append(note_row)
        all_comments.extend(rows)

    formats = [x.strip().lower() for x in args.format.split(",") if x.strip()]
    files = _write_outputs(Path(args.out), formats, all_notes, all_comments, for_ai=args.for_ai)
    print(f"完成！共导出 {len(all_notes)} 篇笔记、{len(all_comments)} 条评论 -> {', '.join(str(p) for p in files)}")
    return 0


def cmd_search_export(args: argparse.Namespace, client: FeedMCPHttpClient) -> int:
    search_pages = max(1, (args.notes + 19) // 20)
    calls = [
        ("xiaohongshu.notes.search", search_pages),
        ("xiaohongshu.notes.comments.list", args.notes * args.max_pages),
    ]
    base_cost = estimate_cost(calls)
    if args.dry_run:
        reply_str = f"；开启 --with-replies 后按实际有回复评论数额外计费（$0.03/页）" if args.with_replies else ""
        print(
            f"[DRY RUN] 计划搜索关键词 {args.keyword!r} 取前 {args.notes} 篇笔记，"
            f"每篇最多拉 {args.max_pages} 页评论，基础上限费用约 ${base_cost:.4f} USD{reply_str}。"
        )
        return 0

    found_notes: list[dict[str, Any]] = []
    cursor: str | None = None
    while len(found_notes) < args.notes:
        params: dict[str, Any] = {"keyword": args.keyword, "sort": args.search_sort, "type": args.note_type, "time": args.time}
        if cursor:
            params["cursor"] = cursor
        res = client.call("xiaohongshu.notes.search", params, max_price="0.04")
        batch = (res.get("data") or {}).get("items") or []
        if not batch:
            break
        found_notes.extend(batch)
        page = res.get("page") or {}
        cursor = page.get("next_cursor")
        if not cursor or not page.get("has_more", True):
            break

    found_notes = found_notes[: args.notes]
    all_notes: list[dict[str, Any]] = []
    all_comments: list[dict[str, Any]] = []
    for item in found_notes:
        target = {"id": str(item.get("id") or ""), "url": item.get("url"), "label": str(item.get("id") or "")}
        note_row, rows = _collect_note_comments(
            client,
            target,
            preset_note=item,
            with_note=False,
            sort=args.sort,
            max_pages=args.max_pages,
            max_comments=args.max_comments,
            with_replies=args.with_replies,
            reply_pages=args.reply_pages,
        )
        all_notes.append(note_row)
        all_comments.extend(rows)

    formats = [x.strip().lower() for x in args.format.split(",") if x.strip()]
    files = _write_outputs(Path(args.out), formats, all_notes, all_comments, for_ai=args.for_ai)
    print(f"完成！关键词 {args.keyword!r} 共导出 {len(all_notes)} 篇笔记、{len(all_comments)} 条评论 -> {', '.join(str(p) for p in files)}")
    return 0


def _add_common_comment_args(subparser: argparse.ArgumentParser) -> None:
    subparser.add_argument("--sort", default="likes", choices=["likes", "latest", "default"], help="评论排序（默认 likes 最多点赞）")
    subparser.add_argument("--max-pages", type=int, default=5, help="每篇笔记最多翻页数（每页约 10-20 条，$0.03/页，默认 5）")
    subparser.add_argument("--max-comments", type=int, default=5000, help="单篇笔记导出评论条数上限（默认 5000）")
    subparser.add_argument("--with-replies", action="store_true", help="同时抓取楼中楼二级回复（自动跳过 0 回复评论）")
    subparser.add_argument("--reply-pages", type=int, default=1, help="每条一级评论最多抓取楼中楼页数（默认 1）")
    subparser.add_argument("--format", default="xlsx,csv", help="输出格式，逗号分隔：xlsx,csv,json（默认 xlsx,csv）")
    subparser.add_argument("--for-ai", action="store_true", help="AI 分析脱敏模式：去除昵称与用户 ID，只保留分析所需字段")
    subparser.add_argument("--out", default="./xhs_comments.xlsx", help="输出文件路径（如 comments.xlsx）或目录")
    subparser.add_argument("--dry-run", action="store_true", help="仅预估费用，不发起请求")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="xhs_comments_export.py",
        description="小红书笔记评论与楼中楼一键导出 Excel (.xlsx) / CSV 工具（免登录、零依赖，基于 FeedMCP API）",
    )
    p.add_argument("--base-url", default=DEFAULT_BASE_URL, help="FeedMCP API 地址")
    p.add_argument("--max-price", default=None, help="单次最高单价保护 (X-Max-Price, USD)")
    sub = p.add_subparsers(dest="command", required=True)

    p_exp = sub.add_parser("export", help="按小红书笔记链接 / 分享文案 / 笔记 ID 导出评论与楼中楼到 Excel")
    p_exp.add_argument("--url", action="append", default=[], help="小红书笔记链接、xhslink 分享文案或 24 位笔记 ID（可多次传入）")
    p_exp.add_argument("--urls-file", default=None, help="包含多个笔记链接/ID 的文本文件（每行一个）")
    p_exp.add_argument("--with-note", action="store_true", help="同时拉取笔记标题、作者与赞藏评数据填入「笔记概览」表")
    _add_common_comment_args(p_exp)

    p_search = sub.add_parser("search-export", help="按关键词搜索小红书热门笔记，再批量导出多篇笔记评论到同一个 Excel")
    p_search.add_argument("--keyword", required=True, help="搜索关键词（如「敏感肌防晒」「露营帐篷」）")
    p_search.add_argument("--notes", type=int, default=5, help="对前几篇笔记抓评论（默认 5）")
    p_search.add_argument("--search-sort", default="likes", choices=["general", "latest", "likes"], help="笔记搜索排序（默认 likes）")
    p_search.add_argument("--note-type", default="any", choices=["any", "video", "image"], help="笔记类型（默认 any）")
    p_search.add_argument("--time", default="any", choices=["any", "day", "week", "half_year"], help="发布时间范围（默认 any）")
    _add_common_comment_args(p_search)

    return p


def main(argv: list[str] | None = None, client: FeedMCPHttpClient | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    http_client = client or FeedMCPHttpClient(base_url=args.base_url, max_price=args.max_price)
    if args.command == "export":
        return cmd_export(args, http_client)
    return cmd_search_export(args, http_client)


if __name__ == "__main__":
    raise SystemExit(main())
