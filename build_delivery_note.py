#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
钢结构标准送货单 / 发货单生成工具 (严格遵循 8 列无重量规范)

核心铁律：
  1. 默认严禁出现任何重量列或重量相关字样 ("kg"、"吨"、"单重"、"总重"、"理算"、"计重")
  2. 固定 8 列 (A-H): 序号 | 构件编号 | 构件名称 | 截面型材 | 长度(mm) | 材质 | 数量(件) | 备注
  3. 合计行仅使用动态公式 =SUM(G8:G{end}) 统计总件数
  4. 统一宋体 (标题16pt加粗，表头10pt加粗+#EDEDED底色，正文10pt)，A4纵向单页居中适配打印

用法：
  python build_delivery_note.py --init-template "sample_delivery.json"
  python build_delivery_note.py --config "delivery_data.json" --out "钢结构产品送货单.xlsx"
"""

import argparse
import json
import os
import re
import sys
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FORBIDDEN_WEIGHT_WORDS = ("单重", "总重", "理算", "计重", "吨", "KG", "千克", "公斤")


def check_no_weight_words(text: str, field_label: str, allow_weight: bool) -> None:
    if allow_weight or not text:
        return
    upper = str(text).upper()
    for w in FORBIDDEN_WEIGHT_WORDS:
        if w in upper:
            raise ValueError(
                f"违反送货单无重量规范：字段 [{field_label}] 含有重量相关字样 '{w}' -> {text}。"
                f"请删除重量字样，或确认用户明确要求显示重量后传入 --allow-weight。"
            )


def generate_sample_template(path: str) -> None:
    sample = {
        "supplier_name": "示例钢结构有限公司",
        "supplier_phone": "000-00000000",
        "customer_name": "示例建筑工程有限公司",
        "customer_phone": "000-00000000",
        "contract_no": "EXAMPLE-001",
        "delivery_address": "示例市示例路1号",
        "project_content": "钢结构构件加工及配送",
        "delivery_date": "2026年   月   日",
        "plate_number": "",
        "driver_info": "",
        "remark": "备注：1、本次送货构件均已完成车间底漆涂装；2、请收货方现场核对构件编号、规格、件数及外观质量并签字确认。",
        "items": [
            {"code": "GL-1", "name": "钢梁", "profile": "HN400*200*8*13", "length_mm": 5800, "material": "Q355B", "qty": 4, "note": ""},
            {"code": "GZ-1", "name": "钢柱", "profile": "HW250*250*9*14", "length_mm": 4500, "material": "Q355B", "qty": 4, "note": ""},
        ],
    }
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(sample, f, ensure_ascii=False, indent=2)
    print(f"已生成送货单配置模板: {path}")


def build_delivery_xlsx(cfg: dict, out_path: str, allow_weight: bool = False) -> str:
    supplier = cfg.get("supplier_name", "供货单位").strip()
    supplier_phone = cfg.get("supplier_phone", "").strip()
    customer = cfg.get("customer_name", "").strip()
    customer_phone = cfg.get("customer_phone", "").strip()
    contract_no = cfg.get("contract_no", "").strip()
    address = cfg.get("delivery_address", "").strip()
    content = cfg.get("project_content", "").strip()
    delivery_date = cfg.get("delivery_date", "2026年   月   日").strip()
    plate_no = cfg.get("plate_number", "").strip()
    driver_info = cfg.get("driver_info", "").strip()
    remark = cfg.get(
        "remark",
        "备注：请收货方现场核对构件编号、规格、件数及外观质量并签字确认。",
    ).strip()

    check_no_weight_words(content, "project_content", allow_weight)
    check_no_weight_words(remark, "remark", allow_weight)

    items = cfg.get("items", [])
    if not items:
        raise ValueError("明细项 items 不能为空！")

    for idx, it in enumerate(items, start=1):
        check_no_weight_words(it.get("note", ""), f"items[{idx}].note", allow_weight)
        check_no_weight_words(it.get("name", ""), f"items[{idx}].name", allow_weight)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "送货单"

    font_title = Font(name="宋体", size=16, bold=True)
    font_header = Font(name="宋体", size=10, bold=True)
    font_body = Font(name="宋体", size=10)
    font_body_bold = Font(name="宋体", size=10, bold=True)

    fill_header = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    thin_side = Side(style="thin", color="000000")
    border_thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center")

    # 1. 主标题 A1:H1
    ws.merge_cells("A1:H1")
    ws["A1"] = f"{supplier} 钢结构产品送货单"
    ws["A1"].font = font_title
    ws["A1"].alignment = align_center
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 8

    # 2. 基本信息区 (第 3~6 行，左右两栏 A:E 与 F:H)
    sup_display = f"{supplier}（电话：{supplier_phone}）" if supplier_phone else supplier
    info_rows = [
        (f"收货单位（甲方）：{customer}", f"合同编号：{contract_no}"),
        (f"送货地址：{address}", f"加工内容：{content}"),
        (f"供货单位（乙方）：{sup_display}", f"送货日期：{delivery_date}"),
        (f"承运车牌号：{plate_no}", f"驾驶员/电话：{driver_info}"),
    ]
    for idx, (left_text, right_text) in enumerate(info_rows, start=3):
        ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=5)
        ws.merge_cells(start_row=idx, start_column=6, end_row=idx, end_column=8)
        ws.cell(row=idx, column=1, value=left_text).font = font_body
        ws.cell(row=idx, column=1).alignment = align_left
        ws.cell(row=idx, column=6, value=right_text).font = font_body
        ws.cell(row=idx, column=6).alignment = align_left
        ws.row_dimensions[idx].height = 22

    # 3. 明细表头 (第 7 行，固定 8 列 A-H)
    headers = ["序号", "构件编号", "构件名称", "截面型材", "长度(mm)", "材质", "数量(件)", "备注"]
    ws.row_dimensions[7].height = 24
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=7, column=col_idx, value=text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_thin

    # 4. 明细数据行 (从第 8 行起)
    start_data_row = 8
    for offset, it in enumerate(items):
        r = start_data_row + offset
        ws.row_dimensions[r].height = 20
        seq = it.get("seq", offset + 1)
        row_vals = [
            seq,
            str(it.get("code", "")),
            str(it.get("name", "")),
            str(it.get("profile", "")),
            it.get("length_mm", ""),
            str(it.get("material", "")),
            it.get("qty", 0),
            str(it.get("note", "")),
        ]
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.font = font_body
            cell.border = border_thin
            if col_idx in (1, 2, 3, 4, 6):
                cell.alignment = align_center
            elif col_idx in (5, 7):
                cell.alignment = align_right
                if isinstance(val, (int, float)):
                    cell.number_format = "0"
            else:
                cell.alignment = align_left

    end_data_row = start_data_row + len(items) - 1
    total_row = end_data_row + 1

    # 5. 合计行 (仅统计总件数，备注列留空)
    ws.row_dimensions[total_row].height = 22
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=6)
    ws.cell(row=total_row, column=1, value="合计")
    for col_idx in range(1, 9):
        c = ws.cell(row=total_row, column=col_idx)
        c.font = font_body_bold
        c.border = border_thin
    ws.cell(row=total_row, column=1).alignment = align_center

    sum_cell = ws.cell(row=total_row, column=7, value=f"=SUM(G{start_data_row}:G{end_data_row})")
    sum_cell.alignment = align_right
    sum_cell.number_format = "0"
    ws.cell(row=total_row, column=8, value="").alignment = align_center

    # 6. 备注栏
    remark_row = total_row + 1
    ws.row_dimensions[remark_row].height = 26
    ws.merge_cells(start_row=remark_row, start_column=1, end_row=remark_row, end_column=8)
    c_rem = ws.cell(row=remark_row, column=1, value=remark if remark.startswith("备注") else f"备注：{remark}")
    c_rem.font = font_body
    c_rem.alignment = align_left

    spacer_row = remark_row + 1
    ws.row_dimensions[spacer_row].height = 10

    # 7. 供需双方签收栏
    sign_r1 = spacer_row + 1
    sign_r2 = spacer_row + 2
    ws.row_dimensions[sign_r1].height = 28
    ws.row_dimensions[sign_r2].height = 22

    sign_layout = [
        (
            sign_r1,
            [
                (1, 3, f"发货单位（乙方）：{supplier}"),
                (4, 4, "发货人签字："),
                (5, 7, f"收货单位（甲方）：{customer}"),
                (8, 8, "收货人签字："),
            ],
        ),
        (
            sign_r2,
            [
                (1, 3, f"联系电话：{supplier_phone}"),
                (4, 4, "发货日期："),
                (5, 7, f"联系电话：{customer_phone}"),
                (8, 8, "收货日期："),
            ],
        ),
    ]
    for r_num, spans in sign_layout:
        for c_start, c_end, txt in spans:
            if c_end > c_start:
                ws.merge_cells(start_row=r_num, start_column=c_start, end_row=r_num, end_column=c_end)
            cell = ws.cell(row=r_num, column=c_start, value=txt)
            cell.font = font_body
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    # 8. 动态安全列宽（保证余量防止 ### 或截断）
    base_widths = {1: 6.5, 2: 13.0, 3: 12.0, 4: 18.0, 5: 11.0, 6: 10.0, 7: 11.5, 8: 18.0}
    for it in items:
        base_widths[2] = max(base_widths[2], len(str(it.get("code", ""))) + 4)
        base_widths[4] = max(base_widths[4], len(str(it.get("profile", ""))) + 4)
    for col_idx, w in base_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(w, 32.0)

    # 9. 打印设置：A4 纵向，单页适配，左右对称居中
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


def main():
    parser = argparse.ArgumentParser(description="钢结构标准 8 列无重量送货单生成器")
    parser.add_argument("--init-template", help="输出一份标准 JSON 配置模板并退出")
    parser.add_argument("--config", help="送货单数据 JSON 文件路径")
    parser.add_argument("--out", help="输出 Excel (.xlsx) 路径")
    parser.add_argument("--allow-weight", action="store_true", help="仅当用户明确要求显示重量字样时开启")
    args = parser.parse_args()

    if args.init_template:
        generate_sample_template(args.init_template)
        return

    if not args.config or not args.out:
        parser.error("必须同时提供 --config 与 --out，或使用 --init-template 生成模板")

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    saved = build_delivery_xlsx(cfg, args.out, allow_weight=args.allow_weight)
    print(f"送货单已生成: {saved}")


if __name__ == "__main__":
    main()
