#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
输入法测试用例导出为 Excel 工具
将 Markdown 格式的测试用例转换为 Excel 表格

使用方法：
    python export_to_excel.py <markdown_file> [output_file]

示例：
    python export_to_excel.py 测试用例_自定义工具栏_20260512.md
    python export_to_excel.py test_cases.md output.xlsx

列顺序：
    模块 | 测试类型 | 用例标题 | 用例编号 | 优先级 | 前置条件 | 测试步骤 | 预期结果 | 测试数据 | 备注 | 测试结果

优先级格式：level 0 / level 1 / level 2 / level 3 / level 4
"""

import re
import sys
from pathlib import Path
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("错误：需要安装 openpyxl 库")
    print("请运行：pip install openpyxl")
    sys.exit(1)


# ── 样式常量 ──────────────────────────────────────────────
COLOR_HEADER_BG   = "2F5496"
COLOR_HEADER_FONT = "FFFFFF"
COLOR_ROW_ODD     = "EEF3FB"
COLOR_ROW_EVEN    = "FFFFFF"
COLOR_SECTION_BG  = "D6E4F7"

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def cell_style(cell, bold=False, font_size=10, font_color="000000",
               bg_color=None, h_align="left", v_align="top", wrap=True):
    """设置单元格样式"""
    cell.font = Font(name="微软雅黑", size=font_size,
                     bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=h_align, vertical=v_align,
                               wrap_text=wrap)
    if bg_color:
        cell.fill = PatternFill("solid", fgColor=bg_color)
    cell.border = BORDER


def normalize_priority(p: str) -> str:
    """
    将各种优先级格式统一为 level X 格式。
    支持输入：P0, P1, level 0, level0, Level 1 等
    """
    p = p.strip().lower()
    # 已经是 level 格式
    m = re.match(r"level\s*(\d)", p)
    if m:
        return f"level {m.group(1)}"
    # P0~P4 格式转换
    m = re.match(r"p(\d)", p)
    if m:
        return f"level {m.group(1)}"
    return p


# ── 解析 Markdown ─────────────────────────────────────────
def parse_markdown(md_file: str) -> list:
    """
    解析 Markdown 文件中的测试用例。
    支持模块展示规则：
      ### 模块名          → 模块标题行（单独一行）
      #### 用例 InputMethod_XXX_001：标题 → 用例（模块列留空）
      - **字段名**：内容
    返回列表中包含 {"type": "module_header", "name": "..."} 和用例 dict。
    """
    with open(md_file, 'r', encoding='utf-8') as f:
        text = f.read()

    # 按 "### " 模块标题分割
    sections = re.split(r"\n(?=###\s+)", text)

    items = []

    for section in sections:
        # 提取模块名（### 后的内容，到换行为止）
        mod_match = re.match(r"###\s+(.+?)(?:\n|$)", section)
        module_name = mod_match.group(1).strip() if mod_match else ""

        # 如果有模块名，先插入模块标题行
        if module_name:
            items.append({"type": "module_header", "name": module_name})

        # 解析该模块下的所有用例
        blocks = re.split(r"(?=####\s+用例\s+InputMethod_)", section)
        for block in blocks:
            if not block.strip().startswith("####"):
                continue

            header = re.match(r"####\s+用例\s+(InputMethod_[\w]+_\d+)[：:]\s*(.+)", block)
            if not header:
                continue
            case_id = header.group(1).strip()
            case_title = header.group(2).strip()

            def get_field(label):
                """提取单行字段"""
                pat = rf"\*\*{label}\*\*[：:]\s*(.*?)(?=\n\s*[-\*]?\s*\*\*|\Z)"
                m = re.search(pat, block, re.DOTALL)
                if not m:
                    return ""
                raw = m.group(1).strip()
                return raw.split("\n")[0].strip()

            def get_list_field(label):
                """
                提取多行列表字段（前置条件、测试步骤、预期结果）。
                保留阿拉伯数字序号。
                """
                pat = rf"\*\*{label}\*\*[：:]\s*(.*?)(?=\n\s*[-\*]?\s*\*\*|\Z)"
                m = re.search(pat, block, re.DOTALL)
                if not m:
                    return ""
                raw = m.group(1).strip()
                lines = []
                seq = 1
                for line in raw.splitlines():
                    line = line.strip()
                    if not line:
                        continue
                    cleaned = re.sub(r"^\s*[-\*]\s*", "", line)
                    num_match = re.match(r"^(\d+)\.\s*(.*)", cleaned)
                    if num_match:
                        lines.append(f"{num_match.group(1)}. {num_match.group(2)}")
                        seq = int(num_match.group(1)) + 1
                    else:
                        if cleaned:
                            lines.append(f"{seq}. {cleaned}")
                            seq += 1
                return "\n".join(lines)

            # 模块列：遵循规则3，解析后的用例中模块列来自标题行，不取用例自身的模块字段
            items.append({
                "type": "case",
                "模块": module_name,
                "测试类型": get_field("测试类型"),
                "用例标题": case_title,
                "用例编号": case_id,
                "优先级": normalize_priority(get_field("优先级")),
                "前置条件": get_list_field("前置条件"),
                "测试步骤": get_list_field("测试步骤"),
                "预期结果": get_list_field("预期结果"),
                "测试数据": get_field("测试数据"),
                "备注": get_field("备注"),
            })

    return items


# ── 写 Excel ──────────────────────────────────────────────
def export_to_excel(cases: list, output_file: str):
    """导出为 Excel 文件"""
    wb = openpyxl.Workbook()

    # ── Sheet1：测试用例 ──────────────────────────────────
    ws = wb.active
    ws.title = "测试用例"

    # 列顺序：模块 | 测试类型 | 用例标题 | 用例编号 | 优先级 | 前置条件 | 测试步骤 | 预期结果 | 测试数据 | 备注 | ...
    headers = [
        "模块", "测试类型", "用例标题", "用例编号", "优先级",
        "前置条件", "测试步骤", "预期结果", "测试数据", "备注",
        "测试结果"
    ]
    col_widths = [14, 12, 32, 16, 10, 28, 42, 42, 20, 18, 12]

    # 写入表头
    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        c = ws.cell(row=1, column=ci, value=h)
        cell_style(c, bold=True, font_size=11,
                   font_color=COLOR_HEADER_FONT,
                   bg_color=COLOR_HEADER_BG,
                   h_align="center", v_align="center")
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 28

    # 写入数据行
    data_row = 2
    current_module = None
    case_idx = 0  # 用于交替行色

    for item in cases:
        if item.get("type") == "module_header":
            # 插入模块标题行
            c = ws.cell(row=data_row, column=1, value=item["name"])
            cell_style(c, bold=True, font_size=11, font_color="2F5496",
                       bg_color=COLOR_SECTION_BG, h_align="left", v_align="center")
            for ci2 in range(2, len(headers) + 1):
                c2 = ws.cell(row=data_row, column=ci2, value="")
                cell_style(c2, font_size=10, bg_color=COLOR_SECTION_BG)
            ws.merge_cells(start_row=data_row, start_column=1,
                           end_row=data_row, end_column=len(headers))
            ws.row_dimensions[data_row].height = 24
            data_row += 1
            current_module = item["name"]
            case_idx = 0
            continue

        # 普通用例行，模块列留空（模块名已在标题行展示）
        bg = COLOR_ROW_ODD if case_idx % 2 == 0 else COLOR_ROW_EVEN
        row_data = [
            "",  # 模块列留空
            item["测试类型"], item["用例标题"],
            item["用例编号"], item["优先级"], item["前置条件"],
            item["测试步骤"], item["预期结果"], item["测试数据"],
            item["备注"],
            ""
        ]
        for ci, val in enumerate(row_data, 1):
            c = ws.cell(row=data_row, column=ci, value=val)
            if ci == 11:
                cell_style(c, font_size=10, bg_color=bg,
                           h_align="center", v_align="center", wrap=False)
            else:
                cell_style(c, font_size=10, bg_color=bg)
        ws.row_dimensions[data_row].height = 72
        data_row += 1
        case_idx += 1

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    # ── Sheet2：统计概览 ──────────────────────────────────
    ws2 = wb.create_sheet("统计概览")

    def h2(cell, val):
        cell.value = val
        cell_style(cell, bold=True, font_size=11,
                   font_color=COLOR_HEADER_FONT,
                   bg_color=COLOR_HEADER_BG,
                   h_align="center", v_align="center")

    def d2(cell, val, bg=None):
        cell.value = val
        cell_style(cell, font_size=10, bg_color=bg or COLOR_ROW_EVEN,
                   h_align="center", v_align="center", wrap=False)

    # 优先级统计
    ws2.merge_cells("A1:C1")
    h2(ws2["A1"], "优先级分布")
    for ci, t in enumerate(["优先级", "数量", "占比"], 1):
        h2(ws2.cell(2, ci), t)

    # 仅统计用例（排除模块标题行）
    case_items = [c for c in cases if c.get("type") == "case"]
    total = len(case_items)
    p_count = {"level 0": 0, "level 1": 0, "level 2": 0, "level 3": 0, "level 4": 0}
    for c in case_items:
        p = c["优先级"]
        if p in p_count:
            p_count[p] += 1
    for ri, (p, cnt) in enumerate(p_count.items(), 3):
        d2(ws2.cell(ri, 1), p)
        d2(ws2.cell(ri, 2), cnt)
        d2(ws2.cell(ri, 3), f"{cnt/total*100:.1f}%" if total else "0%")
    d2(ws2.cell(8, 1), "合计", bg=COLOR_SECTION_BG)
    d2(ws2.cell(8, 2), total, bg=COLOR_SECTION_BG)
    d2(ws2.cell(8, 3), "100%", bg=COLOR_SECTION_BG)

    # 测试类型统计
    ws2.merge_cells("E1:G1")
    h2(ws2["E1"], "测试类型分布")
    for ci, t in enumerate(["测试类型", "数量", "占比"], 5):
        h2(ws2.cell(2, ci), t)

    type_count = {}
    for c in case_items:
        t = c["测试类型"] or "未分类"
        type_count[t] = type_count.get(t, 0) + 1
    for ri, (t, cnt) in enumerate(sorted(type_count.items()), 3):
        d2(ws2.cell(ri, 5), t, bg=COLOR_ROW_ODD)
        d2(ws2.cell(ri, 6), cnt)
        d2(ws2.cell(ri, 7), f"{cnt/total*100:.1f}%" if total else "0%")

    # 模块统计
    ws2.merge_cells("A11:C11")
    h2(ws2["A11"], "模块分布")
    for ci, t in enumerate(["模块", "数量", "占比"], 1):
        h2(ws2.cell(12, ci), t)

    mod_count = {}
    for c in case_items:
        m = c["模块"] or "未分类"
        mod_count[m] = mod_count.get(m, 0) + 1
    for ri, (m, cnt) in enumerate(mod_count.items(), 13):
        d2(ws2.cell(ri, 1), m, bg=COLOR_ROW_ODD)
        d2(ws2.cell(ri, 2), cnt)
        d2(ws2.cell(ri, 3), f"{cnt/total*100:.1f}%" if total else "0%")

    for col in ["A", "B", "C", "E", "F", "G"]:
        ws2.column_dimensions[col].width = 22

    # 保存
    wb.save(output_file)
    return total, p_count, type_count


# ── 主函数 ────────────────────────────────────────────────
def main():
    import io
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    else:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

    if len(sys.argv) < 2:
        print("使用方法：python export_to_excel.py <markdown_file> [output_file]")
        print("示例：python export_to_excel.py 测试用例_自定义工具栏_20260512.md")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None

    # 检查输入文件
    if not Path(input_file).exists():
        print(f"错误：文件不存在：{input_file}")
        sys.exit(1)

    # 生成输出文件名
    if not output_file:
        output_file = Path(input_file).stem + ".xlsx"

    # 解析并导出
    print(f"📖 正在解析文件：{input_file}")
    cases = parse_markdown(input_file)

    if not cases:
        print("⚠️ 未找到任何测试用例，请检查 Markdown 格式")
        sys.exit(0)

    print(f"   解析到 {sum(1 for c in cases if c.get('type') == 'case')} 个测试用例、{sum(1 for c in cases if c.get('type') == 'module_header')} 个模块分组")
    print(f"📊 正在生成 Excel...")

    total, p_count, type_count = export_to_excel(cases, output_file)

    print(f"\n✅ 导出成功：{output_file}")
    print(f"\n📊 统计摘要：")
    print(f"   总用例数：{total} 个")
    for p, cnt in p_count.items():
        if cnt > 0:
            print(f"   {p} 用例：{cnt} 个")
    print(f"\n   测试类型分布：")
    for t, cnt in sorted(type_count.items()):
        print(f"   {t}：{cnt} 个")


if __name__ == '__main__':
    main()
