#!/usr/bin/env python3
"""Convert a Markdown unordered list to a vertically merged XLSX tree."""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover - only reached without dependency
    raise SystemExit(
        "缺少依赖 openpyxl，请先执行：python -m pip install -r requirements.txt"
    ) from exc


LIST_ITEM_RE = re.compile(r"^([ \t]*)(?:[-+*])\s+(.+?)\s*$")
H1_RE = re.compile(r"^#\s+(.+?)\s*$")


@dataclass
class Node:
    text: str
    indent: int
    children: list["Node"] = field(default_factory=list)


@dataclass(frozen=True)
class MergeSpan:
    column: int
    start_row: int
    end_row: int


def visual_indent(raw_indent: str) -> int:
    """Return a comparable indentation width; tabs follow Markdown's 4-space rule."""
    return len(raw_indent.expandtabs(4))


def parse_markdown(path: Path) -> tuple[str | None, list[Node]]:
    """Read the first H1 as the root title and parse all unordered-list items."""
    text = path.read_text(encoding="utf-8-sig")
    title: str | None = None
    roots: list[Node] = []
    stack: list[Node] = []

    for line_number, line in enumerate(text.splitlines(), start=1):
        if title is None:
            heading = H1_RE.match(line)
            if heading:
                title = heading.group(1).strip()

        match = LIST_ITEM_RE.match(line)
        if not match:
            continue

        indent = visual_indent(match.group(1))
        item_text = match.group(2).strip()
        if not item_text:
            raise ValueError(f"第 {line_number} 行的列表项为空")

        node = Node(item_text, indent)
        while stack and indent <= stack[-1].indent:
            stack.pop()

        if stack:
            stack[-1].children.append(node)
        else:
            roots.append(node)
        stack.append(node)

    if not roots:
        raise ValueError("没有找到无序列表；支持的标记为 -、*、+")

    return title, roots


def flatten_tree(title: str | None, roots: list[Node]) -> tuple[list[list[str]], list[MergeSpan]]:
    """Expand each root-to-leaf path into a row and record node row spans."""
    rows: list[list[str]] = []
    spans: list[MergeSpan] = []

    def visit(node: Node, path: list[str]) -> None:
        column = len(path) + 1
        start_row = len(rows) + 1
        current_path = [*path, node.text]

        if node.children:
            for child in node.children:
                visit(child, current_path)
        else:
            rows.append(current_path)

        end_row = len(rows)
        if end_row > start_row:
            spans.append(MergeSpan(column, start_row, end_row))

    if title is not None:
        synthetic_root = Node(title, -1, roots)
        visit(synthetic_root, [])
    else:
        for root in roots:
            visit(root, [])

    return rows, spans


def write_xlsx(rows: list[list[str]], spans: list[MergeSpan], output_path: Path) -> None:
    """Write values and vertically merge every parent over its descendant leaves."""
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Map"

    for row_number, values in enumerate(rows, start=1):
        for column_number, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row_number, column=column_number, value=value)
            cell.data_type = "s"  # Treat Markdown content beginning with '=' as text.

    for span in spans:
        column = get_column_letter(span.column)
        worksheet.merge_cells(f"{column}{span.start_row}:{column}{span.end_row}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def convert(input_path: Path, output_path: Path) -> tuple[int, int, int]:
    title, roots = parse_markdown(input_path)
    rows, spans = flatten_tree(title, roots)
    write_xlsx(rows, spans, output_path)
    max_columns = max(len(row) for row in rows)
    return len(rows), max_columns, len(spans)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="将 Typora 无序列表按层级转换为带纵向合并单元格的 XLSX 文件。"
    )
    parser.add_argument("input", type=Path, help="输入 Markdown 文件")
    parser.add_argument("-o", "--output", type=Path, help="输出 XLSX 文件；默认与输入文件同名")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    input_path: Path = args.input.expanduser().resolve()
    output_path: Path = (
        args.output.expanduser().resolve()
        if args.output
        else input_path.with_suffix(".xlsx")
    )

    if not input_path.is_file():
        print(f"错误：输入文件不存在：{input_path}", file=sys.stderr)
        return 2
    if input_path.suffix.lower() not in {".md", ".markdown"}:
        print(f"错误：输入文件必须是 .md 或 .markdown：{input_path}", file=sys.stderr)
        return 2
    if output_path.suffix.lower() != ".xlsx":
        print(f"错误：输出文件必须使用 .xlsx 扩展名：{output_path}", file=sys.stderr)
        return 2

    try:
        row_count, column_count, merge_count = convert(input_path, output_path)
    except (OSError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1

    print(f"已生成：{output_path}")
    print(f"叶子行：{row_count}，层级列：{column_count}，合并区域：{merge_count}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
