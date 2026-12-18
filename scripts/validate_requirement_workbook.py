#!/usr/bin/env python3
"""只读校验《功能需求条目表》工作簿，输出可核对的检查报告。

用法（建议用带 openpyxl 的 bundled Python 运行）：
    python validate_requirement_workbook.py <workbook.xlsx>
    python validate_requirement_workbook.py <workbook.xlsx> --template <模板.xlsx>
    python validate_requirement_workbook.py <workbook.xlsx> --template <模板.xlsx> --strict --json

退出码：0 = 无 error（非 strict 时 warning 不阻断）；1 = 有 error，或 strict 下有 warning；
2 = 参数/文件/读取错误。脚本不保存、不修改任何工作簿。
"""
from __future__ import annotations

import argparse
import collections
import difflib
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except Exception as exc:  # pragma: no cover - clear setup failure for the caller
    print("需要 openpyxl。请先调用 load_workspace_dependencies，并用返回的 Python 运行本脚本。", file=sys.stderr)
    print(f"导入失败：{exc}", file=sys.stderr)
    raise SystemExit(2)


EXPECTED_HEADERS = [
    "需求编号",
    "需求名称",
    "需求描述",
    "所属分系统",
    "优先级",
    "关联需求",
    "验收标准",
    "承接产品需求编号",
    "需求状态",
    "提案来源",
    "备注",
]
REQUIRED_FIELDS = [
    "需求编号",
    "需求名称",
    "需求描述",
    "所属分系统",
    "优先级",
    "验收标准",
    "需求状态",
    "提案来源",
]
PRIORITIES = {"Must", "Should", "Could", "Won't"}
PLACEHOLDERS = {"", "/", "—", "-", "–", "无", "不适用", "N/A", "NA", "n/a", "none", "None"}
ID_RE = re.compile(r"^[A-Z]{2,4}-[A-Z]{2,4}-\d{3,}$")
REF_RE = re.compile(r"\b[A-Z]{2,4}-[A-Z]{2,4}-\d{3,}\b")
# 交底提取稿的“第 N 行”不是稳定证据；应以章节/条款/表格定位。
LINE_LOCATOR_RE = re.compile(r"(?:第\s*\d+(?:\s*[-~–—至]\s*\d+)?\s*行|(?:line|lines)\s*\d+)", re.IGNORECASE)
PENDING_RE = re.compile(r"待确认|待定|待澄清|待客户|尚待|待评审|需确认|需与客户|需客户|建议确认|须与客户确认|建议在需求评审时|须在.{0,12}确认|待补|TBD", re.IGNORECASE)


def s(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def normalized(text: str) -> str:
    text = unicodedata.normalize("NFKC", s(text)).lower()
    return re.sub(r"[\W_]+", "", text, flags=re.UNICODE)


def is_placeholder(value: Any) -> bool:
    return s(value) in PLACEHOLDERS


def find_header(ws, scan_rows: int = 25) -> tuple[int | None, list[str]]:
    """Return (1-based header row, column headers)."""
    for row in range(1, min(ws.max_row, scan_rows) + 1):
        values = [s(ws.cell(row, col).value) for col in range(1, ws.max_column + 1)]
        if "需求编号" in values and "需求名称" in values:
            # 去掉表头最右侧的空尾列。
            while values and not values[-1]:
                values.pop()
            return row, values
    return None, []


def load_records(ws, header_row: int, headers: list[str]) -> tuple[list[dict[str, Any]], list[int]]:
    records: list[dict[str, Any]] = []
    row_numbers: list[int] = []
    for row in range(header_row + 1, ws.max_row + 1):
        raw = [ws.cell(row, col).value for col in range(1, len(headers) + 1)]
        if not any(s(v) for v in raw):
            continue
        rec: dict[str, Any] = {}
        for idx, key in enumerate(headers):
            if key:
                rec[key] = raw[idx] if idx < len(raw) else None
        rec["_row"] = row
        records.append(rec)
        row_numbers.append(row)
    return records, row_numbers


def add(messages: list[dict[str, Any]], level: str, code: str, message: str, sheet: str | None = None, row: int | None = None, req_id: str | None = None) -> None:
    item: dict[str, Any] = {"level": level, "code": code, "message": message}
    if sheet is not None:
        item["sheet"] = sheet
    if row is not None:
        item["row"] = row
    if req_id:
        item["id"] = req_id
    messages.append(item)


def parse_range(ref: str) -> tuple[int, int, int, int] | None:
    """Parse a simple A1-style cell range to min_col, min_row, max_col, max_row."""
    import re as _re
    match = _re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref.replace("$", "").upper())
    if not match:
        return None
    from openpyxl.utils import column_index_from_string
    c1, r1, c2, r2 = match.groups()
    return column_index_from_string(c1), int(r1), column_index_from_string(c2), int(r2)


def validate(path: Path, template: Path | None, no_format_check: bool) -> dict[str, Any]:
    report: dict[str, Any] = {
        "workbook": str(path.resolve()),
        "template": str(template.resolve()) if template else None,
        "ok": True,
        "document_properties": {},
        "sheets": [],
        "ignored_sheets": [],
        "messages": [],
    }
    messages = report["messages"]
    wb = load_workbook(path, read_only=False, data_only=False)
    props = wb.properties
    report["document_properties"] = {
        "title": props.title,
        "subject": props.subject,
        "description": props.description,
        "creator": props.creator,
        "keywords": props.keywords,
    }

    template_headers: list[str] | None = None
    if template:
        if not template.exists():
            raise FileNotFoundError(f"模板不存在：{template}")
        twb = load_workbook(template, read_only=False, data_only=False)
        for tws in twb.worksheets:
            tr, th = find_header(tws)
            if tr is not None:
                template_headers = th
                break
        if template_headers is None:
            raise ValueError(f"模板中未找到含“需求编号/需求名称”的表头：{template}")

    found_any = False
    all_records: list[tuple[str, dict[str, Any]]] = []
    # 先收集所有编号，允许表间前向引用（例如功能表注到网安条目）。
    known_ids: set[str] = set()
    for scan_ws in wb.worksheets:
        scan_header_row, scan_headers = find_header(scan_ws)
        if scan_header_row is None or "需求编号" not in scan_headers:
            continue
        id_col = scan_headers.index("需求编号") + 1
        for scan_row in range(scan_header_row + 1, scan_ws.max_row + 1):
            rid = s(scan_ws.cell(scan_row, id_col).value)
            if rid:
                known_ids.add(rid)
    for ws in wb.worksheets:
        header_row, headers = find_header(ws)
        if header_row is None:
            report["ignored_sheets"].append({"title": ws.title, "reason": "未找到需求表表头，按说明/辅助页忽略"})
            continue
        found_any = True
        records, row_numbers = load_records(ws, header_row, headers)
        title = ws.title
        add(messages, "info", "sheet_detected", f"检测到需求表表头：第 {header_row} 行，{len(headers)} 列，{len(records)} 条数据，数据止于第 {max(row_numbers) if row_numbers else header_row} 行。", title)

        # 1) 列名与顺序。模板是表头契约的直接证据。
        expected = template_headers if template_headers is not None else EXPECTED_HEADERS
        missing_cols = [h for h in expected if h not in headers]
        extra_cols = [h for h in headers if h and h not in expected]
        if headers != expected:
            add(messages, "error", "header_mismatch", "表头与模板不一致。期望=" + json.dumps(expected, ensure_ascii=False) + "；实际=" + json.dumps(headers, ensure_ascii=False), title, header_row)
        if missing_cols:
            add(messages, "error", "missing_columns", "缺少必要列：" + "、".join(missing_cols), title, header_row)
        if extra_cols:
            add(messages, "warning", "extra_columns", "出现模板之外的列：" + "、".join(extra_cols) + "。确认是否为项目约定。", title, header_row)

        rows: list[dict[str, str]] = []
        for rec in records:
            row = rec["_row"]
            req_id = s(rec.get("需求编号"))
            clean = {k: s(v) for k, v in rec.items() if k != "_row"}
            rows.append({"row": row, "id": req_id, "values": clean})
            all_records.append((title, {"row": row, "id": req_id, "values": clean}))
            for field in REQUIRED_FIELDS:
                if field in clean and not clean[field]:
                    add(messages, "error", "missing_required", f"必填字段为空：{field}", title, row, req_id or None)
            source = clean.get("提案来源", "")
            if source and source in PLACEHOLDERS:
                add(messages, "error", "empty_source", f"提案来源是占位符“{source}”，无法追溯。", title, row, req_id or None)
            if req_id and not ID_RE.fullmatch(req_id):
                add(messages, "warning", "id_format", f"编号格式异常“{req_id}”；惯例为 <类型>-<类别>-<三位序号>，例如 FR-SW-001。", title, row, req_id)
            priority = clean.get("优先级", "")
            if priority and priority not in PRIORITIES:
                add(messages, "warning", "priority_enum", f"优先级“{priority}”不在模板枚举 {sorted(PRIORITIES)} 内。", title, row, req_id or None)
            if "备注" in clean and is_placeholder(clean.get("备注", "")):
                add(messages, "warning", "empty_notes", "备注为空。建议保留原文摘录、配合角色、差异或待确认说明；若确不需，可忽略。", title, row, req_id or None)
            if source:
                loc = LINE_LOCATOR_RE.search(source)
                if loc:
                    add(messages, "warning", "unstable_line_locator", f"提案来源含提取稿行号“{loc.group(0)}”。行号随转换漂移，建议改为文档名·章节/条款/表格位置。", title, row, req_id or None)
            pending_fields = [k for k in ("需求名称", "需求描述", "验收标准", "备注") if PENDING_RE.search(clean.get(k, ""))]
            if pending_fields:
                add(messages, "info", "pending_markers", "含待确认/建议确认措辞：" + "、".join(pending_fields) + "。交付时纳入待确认清单。", title, row, req_id or None)

        # 2) 编号唯一性、连续性与顺序。
        id_owner: dict[str, list[tuple[str, int]]] = collections.defaultdict(list)
        for r in rows:
            id_owner[r["id"] or "(空编号)"].append((title, r["row"]))
        for req_id, owners in id_owner.items():
            if len(owners) > 1:
                add(messages, "error", "duplicate_id", f"编号重复 {len(owners)} 次：" + "；".join(f"{t}!{r}" for t, r in owners), title, owners[0][1], req_id)
        groups: dict[str, list[tuple[int, str, int]]] = collections.defaultdict(list)
        for r in rows:
            if ID_RE.fullmatch(r["id"]):
                prefix, number = r["id"].rsplit("-", 1)
                groups[prefix].append((int(number), r["id"], r["row"]))
        for prefix, members in groups.items():
            nums = [m[0] for m in members]
            if len(set(nums)) == len(nums):
                expected_nums = list(range(1, len(nums) + 1))
                if sorted(nums) != expected_nums:
                    add(messages, "warning", "id_sequence_gap", f"{prefix} 序号不是从 001 起的连续编号；实际={sorted(nums)}。删除/合并后需同步重排及更新关联。", title)
                elif nums != sorted(nums):
                    add(messages, "warning", "id_out_of_order", f"{prefix} 编号顺序与行顺序不一致。", title)

        # 3) 关联需求只可指向本工作簿存在的编号。
        for r in rows:
            link = r["values"].get("关联需求", "")
            if not link or is_placeholder(link):
                continue
            refs = REF_RE.findall(link)
            if not refs:
                add(messages, "warning", "unparsed_relation", f"关联需求“{link}”未包含可识别编号。", title, r["row"], r["id"] or None)
            for ref in refs:
                if ref == r["id"]:
                    add(messages, "warning", "self_relation", f"关联需求指向自身 {ref}。", title, r["row"], r["id"] or None)
                if ref not in known_ids:
                    add(messages, "error", "dangling_relation", f"关联需求 {ref} 在本工作簿全部需求表中不存在，属于悬空引用。", title, r["row"], r["id"] or None)

        # 4) 重复/近重复提示，避免同一原文反复立项。
        for i in range(len(rows)):
            for j in range(i + 1, len(rows)):
                a, b = rows[i], rows[j]
                na, nb = normalized(a["values"].get("需求名称", "")), normalized(b["values"].get("需求名称", ""))
                da, db = normalized(a["values"].get("需求描述", "")), normalized(b["values"].get("需求描述", ""))
                if na and na == nb:
                    add(messages, "warning", "duplicate_name", f"需求名称与 {b['id']}（行 {b['row']}）完全相同；确认是两条独立需求还是应合并。", title, a["row"], a["id"] or None)
                elif na and nb and min(len(na), len(nb)) >= 6:
                    ratio = difflib.SequenceMatcher(None, na, nb).ratio()
                    if ratio >= 0.92:
                        add(messages, "warning", "similar_name", f"需求名称与 {b['id']}（行 {b['row']}）相似度 {ratio:.0%}；确认是否重复。", title, a["row"], a["id"] or None)
                if da and da == db:
                    add(messages, "warning", "duplicate_description", f"需求描述与 {b['id']}（行 {b['row']}）完全相同；确认是否重复。", title, a["row"], a["id"] or None)
                elif da and db and min(len(da), len(db)) >= 50:
                    ratio = difflib.SequenceMatcher(None, da, db).ratio()
                    if ratio >= 0.985:
                        add(messages, "warning", "similar_description", f"需求描述与 {b['id']}（行 {b['row']}）高度相似（{ratio:.1%}）；确认是否为参数化/独立需求。", title, a["row"], a["id"] or None)

        # 5) 版式与可筛选性。模板默认第 4 行表头、第 5 行起数据。
        if not no_format_check:
            last_col = len(headers)
            expected_last_letter = get_column_letter(last_col)
            first_letter = "A"
            merged = [str(x) for x in ws.merged_cells.ranges]
            if f"{first_letter}1:{expected_last_letter}1" not in merged:
                add(messages, "warning", "title_merge", f"未发现标题行合并 {first_letter}1:{expected_last_letter}1；确认是否偏离模板。", title, 1)
            freeze_expected = f"A{header_row + 1}"
            if ws.freeze_panes != freeze_expected:
                add(messages, "warning", "freeze_pane", f"冻结窗格为 {ws.freeze_panes!r}，预期 {freeze_expected}（表头下一行）。用户改过表时尤其要复核。", title)
            af = ws.auto_filter.ref
            last_data = max(row_numbers) if row_numbers else header_row
            af_range = parse_range(af) if af else None
            expected_af = (1, header_row, last_col, last_data)
            if not af:
                add(messages, "warning", "autofilter_missing", "未设置自动筛选。", title)
            elif af_range != expected_af:
                add(messages, "warning", "autofilter_range", f"筛选范围 {af!r} 未覆盖表头行到末条数据行；预期 A{header_row}:{expected_last_letter}{last_data}（表头必须包含在筛选内）。", title)
            # 优先级应在整列有效；无校验不等于错误，但值得在交付前确认。
            e_col = headers.index("优先级") + 1 if "优先级" in headers else None
            if e_col and records:
                covered = False
                for dv in ws.data_validations.dataValidation:
                    for rng in str(dv.sqref).split():
                        parsed = parse_range(rng)
                        if parsed and parsed[0] <= e_col <= parsed[2] and parsed[1] <= header_row + 1 and parsed[3] >= max(row_numbers):
                            covered = True
                if not covered:
                    add(messages, "info", "priority_validation", "优先级列未见覆盖全部数据行的数据验证；若模板/项目不要求下拉枚举可忽略。", title)

        # 6) 分布统计与证据覆盖度，用于交付摘要。
        def distribution(field: str) -> dict[str, int]:
            return dict(collections.Counter(r["values"].get(field, "") or "(空)" for r in rows))

        evidence_with_quote = sum(1 for r in rows if re.search(r"原文|「|『", r["values"].get("备注", "")))
        info = {
            "title": title,
            "header_row": header_row,
            "last_data_row": max(row_numbers) if row_numbers else header_row,
            "columns": headers,
            "count": len(rows),
            "id_first": rows[0]["id"] if rows else None,
            "id_last": rows[-1]["id"] if rows else None,
            "by_subsystem": distribution("所属分系统"),
            "by_priority": distribution("优先级"),
            "by_status": distribution("需求状态"),
            "remarks_with_quote": evidence_with_quote,
            "remarks_without_quote": len(rows) - evidence_with_quote,
            "product_id_placeholder_count": sum(1 for r in rows if is_placeholder(r["values"].get("承接产品需求编号", ""))),
        }
        report["sheets"].append(info)

    if not found_any:
        add(messages, "error", "no_data_sheet", "未找到任何含“需求编号/需求名称”表头的数据表。")

    # 7) 跨表编号与重复。FR 与 SR 等不同类型通常不会重复；如复用编号必须有意为之。
    cross: dict[str, list[tuple[str, int]]] = collections.defaultdict(list)
    for sheet, row in all_records:
        rid = row["id"]
        if rid:
            cross[rid].append((sheet, row["row"]))
    for rid, owners in cross.items():
        sheets = {x[0] for x in owners}
        if len(sheets) > 1:
            add(messages, "warning", "cross_sheet_duplicate_id", f"编号 {rid} 同时出现在多个工作表：" + "、".join(sheets), None, None, rid)

    # 8) 文档属性/说明里的条数容易滞后于最后增补，做启发式回读提醒。
    #    仅当出现“功能需求…N条 / 网络安全需求…N条”等字样、且工作簿有对应表时提示，不把普通叙述硬判错。
    prop_text = "；".join(str(report["document_properties"].get(k) or "") for k in ("title", "subject", "description", "keywords"))
    for match in re.finditer(r"(功能需求|网络安全需求|安全需求|网安需求)[^0-9；;。.\n]{0,18}?(\d+)\s*条", prop_text):
        label, claimed = match.group(1), int(match.group(2))
        if "功能" in label:
            actual = [x["count"] for x in report["sheets"] if x["title"] == "功能需求条目" or (x["id_first"] or "").startswith("FR-")]
        else:
            actual = [x["count"] for x in report["sheets"] if "安全" in x["title"] or (x["id_first"] or "").startswith("SR-")]
        if actual and claimed not in actual:
            add(messages, "warning", "docprops_count_mismatch", f"文档属性/说明中写“{label}…{claimed}条”，对应工作表实际为 {actual} 条；可能仍保留旧缓存/旧描述，请同步（不要只改数据不改元数据）。")

    report["errors"] = sum(1 for m in messages if m["level"] == "error")
    report["warnings"] = sum(1 for m in messages if m["level"] == "warning")
    report["infos"] = sum(1 for m in messages if m["level"] == "info")
    report["ok"] = report["errors"] == 0
    return report


def print_human(report: dict[str, Any], strict: bool) -> None:
    print("=" * 78)
    print("需求条目表校验报告")
    print(f"文件：{report['workbook']}")
    if report.get("template"):
        print(f"模板：{report['template']}")
    props = report.get("document_properties") or {}
    prop_parts = [f"{key}={props.get(field)}" for key, field in (("标题", "title"), ("主题", "subject"), ("说明", "description")) if props.get(field)]
    if prop_parts:
        print("文档属性：" + "；".join(part[:240] + ("…" if len(part) > 240 else "") for part in prop_parts))
    if not report["sheets"]:
        print("未发现需求表。")
    for sh in report["sheets"]:
        print(f"\n【{sh['title']}】{sh['count']} 条，{sh['id_first'] or '—'} ～ {sh['id_last'] or '—'}，表头第 {sh['header_row']} 行，数据止于第 {sh['last_data_row']} 行")
        print("  所属分系统：" + "；".join(f"{k} {v}" for k, v in sh["by_subsystem"].items()))
        print("  优先级：" + "；".join(f"{k} {v}" for k, v in sh["by_priority"].items()))
        print("  需求状态：" + "；".join(f"{k} {v}" for k, v in sh["by_status"].items()))
        print(f"  备注含显式原文/引语标记：{sh['remarks_with_quote']}/{sh['count']}（条款式溯源也可；不等于无依据）；承接产品需求编号为占位/空：{sh['product_id_placeholder_count']}/{sh['count']}")
    if report["ignored_sheets"]:
        print("\n按辅助页忽略：" + "、".join(f"{x['title']}（{x['reason']}）" for x in report["ignored_sheets"]))
    for level, label in (("error", "错误"), ("warning", "警告"), ("info", "提示")):
        subset = [m for m in report["messages"] if m["level"] == level and m["code"] not in {"sheet_detected"}]
        if not subset:
            continue
        print(f"\n{label}（{len(subset)}）")
        if level == "info":
            pending = [m for m in subset if m["code"] == "pending_markers"]
            others = [m for m in subset if m["code"] != "pending_markers"]
            if pending:
                ids = "、".join(m.get("id") or f"行{m.get('row')}" for m in pending)
                print(f"  {len(pending)} 条含待确认/建议确认措辞，交付前复核是否已列入待确认清单：{ids}")
            subset = others
        for m in subset:
            loc = ""
            if m.get("sheet"):
                loc = f"[{m['sheet']}" + (f" 行{m['row']}" if m.get("row") else "") + "] "
            rid = f" {m['id']}" if m.get("id") else ""
            print(f"  {loc}{rid} {m['message']}")
    print("\n结论：" + ("通过（无错误）" if report["errors"] == 0 else f"未通过（{report['errors']} 个错误）") + f"；错误 {report['errors']}，警告 {report['warnings']}，提示 {report['infos']}。")
    if strict and report["warnings"]:
        print("strict 模式：警告也视为未通过。")


def main() -> int:
    parser = argparse.ArgumentParser(description="只读校验功能需求条目表 XLSX；不修改工作簿。")
    parser.add_argument("workbook", type=Path, help="待校验的 .xlsx 工作簿")
    parser.add_argument("--template", type=Path, default=None, help="原始/空白模板 .xlsx，用于比较表头与结构")
    parser.add_argument("--strict", action="store_true", help="有任何 warning 也返回退出码 1")
    parser.add_argument("--json", action="store_true", help="把完整报告作为 JSON 输出到 stdout")
    parser.add_argument("--no-format-check", action="store_true", help="跳过冻结/筛选/合并等版式警告")
    parser.add_argument("--output", type=Path, default=None, help="另存 JSON 报告到指定路径")
    args = parser.parse_args()
    if not args.workbook.exists():
        print(f"工作簿不存在：{args.workbook}", file=sys.stderr)
        return 2
    try:
        report = validate(args.workbook, args.template, args.no_format_check)
    except Exception as exc:
        print(f"读取或校验失败：{type(exc).__name__}: {exc}", file=sys.stderr)
        return 2
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print_human(report, args.strict)
    return 1 if (report["errors"] > 0 or (args.strict and report["warnings"] > 0)) else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
