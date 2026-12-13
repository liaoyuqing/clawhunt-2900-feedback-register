#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 spec/feedback_spec.json 生成可直接导入的登记表模板与示例。

产物：
  templates/feedback-register.xlsx  4 个 sheet：字段说明 / 登记表 / 示例 / 状态说明
  templates/feedback-register.csv   与「登记表」同表头，UTF-8 带 BOM
  examples/sample-feedback.csv      5 条虚构示例，仅 13 个反馈字段

用法：python scripts/build_xlsx.py
"""
import csv
import json
import os
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SPEC_PATH = os.path.join(ROOT, "spec", "feedback_spec.json")
TPL_DIR = os.path.join(ROOT, "templates")
EX_DIR = os.path.join(ROOT, "examples")

# 表头底色：必填 / 条件必填 / 选填 / 系统自动 / 流程列
FILLS = {
    "required": PatternFill("solid", fgColor="FCE0C8"),
    "conditional": PatternFill("solid", fgColor="FFF2CC"),
    "optional": PatternFill("solid", fgColor="EDEDED"),
    "system": PatternFill("solid", fgColor="DDEBF7"),
    "process": PatternFill("solid", fgColor="E2EFDA"),
    "header": PatternFill("solid", fgColor="D9E1F2"),
    "legend": PatternFill("solid", fgColor="F2F2F2"),
}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
HEAD = Alignment(wrap_text=True, vertical="center", horizontal="center")

def fit_height(values, widths, base=15, pad=6, min_h=24):
    """按列宽估算换行后的行高，避免长文本被固定行高裁掉。"""
    lines = 1
    for value, width in zip(values, widths):
        if value is None:
            continue
        per_line = max(4, int(width / 2.15))
        for seg in str(value).split("\n"):
            lines = max(lines, -(-max(1, len(seg)) // per_line))
    return max(min_h, int(lines * 1.12) * base + pad)


FIELD_HEADERS = [
    ("序号", 6),
    ("字段名", 15),
    ("字段键", 17),
    ("是否必填", 12),
    ("字段类型", 10),
    ("取值范围", 30),
    ("校验规则", 54),
    ("校验失败提示", 44),
    ("示例值", 26),
]
REGISTER_WIDTHS = {
    "feedback_no": 20,
    "submitter_role": 10,
    "module": 16,
    "feedback_type": 10,
    "location": 34,
    "description": 46,
    "reproduce_steps": 40,
    "expected_result": 30,
    "attachments": 26,
    "occurred_at": 17,
    "device_env": 30,
    "urgency": 14,
    "allow_callback": 12,
}


def load_spec():
    with open(SPEC_PATH, "r", encoding="utf-8") as fh:
        return json.load(fh)


def build_field_sheet(ws, spec):
    ws.title = "字段说明"
    ws.sheet_view.showGridLines = False
    last_col = len(FIELD_HEADERS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    title = ws.cell(row=1, column=1)
    title.value = "试运行反馈表字段说明（13 项）｜配套：登记表 / 示例 / 状态说明"
    title.font = Font(size=14, bold=True)
    title.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    legend = ws.cell(row=2, column=1)
    legend.value = (
        "表头底色：橙＝必填，黄＝条件必填，灰＝选填，蓝＝系统自动，绿＝流程列（非反馈表字段）；"
        "「登记表」sheet 的枚举列已配置下拉数据校验，必填列的表头有批注提示。"
    )
    legend.font = Font(size=9, color="595959")
    legend.alignment = Alignment(wrap_text=True, vertical="center")

    header_row = 4
    for idx, (name, width) in enumerate(FIELD_HEADERS, start=1):
        cell = ws.cell(row=header_row, column=idx, value=name)
        cell.font = Font(bold=True)
        cell.fill = FILLS["header"]
        cell.alignment = HEAD
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[header_row].height = 22

    for offset, field in enumerate(spec["fields"], start=1):
        row = header_row + offset
        values = [
            field["no"],
            field["name"],
            field["key"],
            field["required"],
            field["type"],
            field["range"],
            field["rule"],
            field["message"],
            field["example"],
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.alignment = WRAP
            cell.border = BORDER
        mark = ws.cell(row=row, column=4)
        mark.fill = FILLS[field["required_flag"]]
        ws.row_dimensions[row].height = fit_height(values, [w for _, w in FIELD_HEADERS])

    note_row = header_row + len(spec["fields"]) + 2
    notes = [
        "收集渠道：小程序「意见反馈」入口、工作台右下角反馈按钮、试运行群内收集后由反馈专员代录；三渠道统一汇入「登记表」，以反馈编号为唯一键。",
        "附件规则：最多 5 个，单个不超过 20 MB（20 × 1024 × 1024 字节），仅允许 png/jpg/jpeg/gif/mp4/mov，命名「反馈编号_序号.扩展名」。",
        "时限：初筛 1 个工作日内完成；待补充 3 个工作日内回填；回访后 3 个工作日内确认；已关闭 7 个工作日内可因复发复开。",
    ]
    for i, text in enumerate(notes):
        ws.merge_cells(start_row=note_row + i, start_column=1, end_row=note_row + i, end_column=last_col)
        cell = ws.cell(row=note_row + i, column=1, value="· " + text)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.font = Font(size=9, color="404040")
        ws.row_dimensions[note_row + i].height = 28

    ws.freeze_panes = "A5"


def build_register_sheet(ws, spec, examples=None):
    ws.title = "登记表" if examples is None else "示例"
    fields = spec["fields"]
    process = spec["process_columns"]
    headers = [f["name"] for f in fields] + [p["name"] for p in process]

    for idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.font = Font(bold=True)
        cell.alignment = HEAD
        cell.border = BORDER
        if idx <= len(fields):
            field = fields[idx - 1]
            cell.fill = FILLS[field["required_flag"]]
            cell.comment = Comment(
                "必填：%s\n类型：%s\n校验：%s" % (field["required"], field["type"], field["rule"]),
                "反馈表规格",
                width=320,
                height=120,
            )
            width = REGISTER_WIDTHS.get(field["key"], 20)
        else:
            cell.fill = FILLS["process"]
            cell.comment = Comment(process[idx - len(fields) - 1]["note"], "反馈表规格", width=260, height=80)
            width = 20
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 30

    if examples:
        for r, item in enumerate(examples, start=2):
            for c, field in enumerate(fields, start=1):
                cell = ws.cell(row=r, column=c, value=item[field["key"]])
                cell.alignment = WRAP
                cell.border = BORDER
            ws.row_dimensions[r].height = fit_height(
                [item[f["key"]] for f in fields], [REGISTER_WIDTHS.get(f["key"], 20) for f in fields]
            )
    else:
        for r in range(2, 502):
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = BORDER
                cell.alignment = WRAP

    ws.freeze_panes = "B2" if examples is None else "A2"
    if examples is None:
        ws.auto_filter.ref = "A1:%s501" % get_column_letter(len(headers))
        add_validations(ws, spec)
    return headers


def add_validations(ws, spec):
    """枚举列挂下拉 + 错误提示；数值/日期列挂文本提示。"""
    fields = spec["fields"]
    process = spec["process_columns"]
    last_row = 501
    name_to_col = {}
    for idx, field in enumerate(fields, start=1):
        name_to_col[field["key"]] = get_column_letter(idx)
    status_col = get_column_letter(len(fields) + 1)
    severity_col = get_column_letter(len(fields) + 3)

    def add_list(col, options, title, prompt):
        dv = DataValidation(
            type="list",
            formula1='"' + ",".join(options) + '"',
            allow_blank=True,
            showErrorMessage=True,
            showInputMessage=True,
            errorTitle=title,
            error="只能从下拉列表中选择：" + " / ".join(options),
            promptTitle=title,
            prompt=prompt,
        )
        ws.add_data_validation(dv)
        dv.add("%s2:%s%d" % (col, col, last_row))

    for field in fields:
        col = name_to_col[field["key"]]
        if field["type"] == "枚举" or field["type"] == "布尔":
            options = [opt.strip() for opt in field["range"].split("/")]
            add_list(col, options, field["name"], field["rule"][:120])
        elif field["type"] == "日期时间":
            dv = DataValidation(
                type="custom",
                formula1='=OR(ISBLANK(%s2),AND(ISNUMBER(DATEVALUE(%s2)),%s2<=NOW()+10/1440))' % (col, col, col),
                allow_blank=True,
                showErrorMessage=True,
                showInputMessage=True,
                errorTitle=field["name"],
                error="格式 YYYY-MM-DD HH:mm，且不得晚于当前时间",
                promptTitle=field["name"],
                prompt="格式 YYYY-MM-DD HH:mm，缺陷与数据问题必填",
            )
            ws.add_data_validation(dv)
            dv.add("%s2:%s%d" % (col, col, last_row))
        elif field["key"] == "description":
            dv = DataValidation(
                type="custom",
                formula1='=OR(ISBLANK(%s2),LEN(TRIM(%s2))>=10)' % (col, col),
                allow_blank=True,
                showErrorMessage=True,
                showInputMessage=True,
                errorTitle=field["name"],
                error="问题描述至少 10 个字（去空白后），请补充操作时间、页面和现象",
                promptTitle=field["name"],
                prompt="必填，不少于 10 字，最多 2000 字",
            )
            ws.add_data_validation(dv)
            dv.add("%s2:%s%d" % (col, col, last_row))

    add_list(status_col, [s["name"] for s in spec["statuses"]], "反馈状态", "流程列：由反馈专员维护，8 个状态之一")
    add_list(severity_col, [s["level"] for s in spec["severity"]], "定级", "流程列：P1–P4")


def build_status_sheet(ws, spec):
    ws.title = "状态说明"
    ws.sheet_view.showGridLines = False
    headers = ["#", "状态", "状态键", "进入条件", "允许流转到的下一状态", "责任角色", "时限"]
    widths = [4, 14, 12, 62, 30, 24, 30]
    for idx, (name, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.font = Font(bold=True)
        cell.fill = FILLS["header"]
        cell.alignment = HEAD
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(idx)].width = width
    for r, status in enumerate(spec["statuses"], start=2):
        values = [
            r - 1,
            status["name"],
            status["key"],
            status["entry"],
            " / ".join(status["next"]),
            status["owner"],
            status["time_limit"],
        ]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = WRAP
            cell.border = BORDER
        ws.row_dimensions[r].height = fit_height(values, widths)

    start = len(spec["statuses"]) + 3
    ws.merge_cells(start_row=start, start_column=1, end_row=start, end_column=len(headers))
    cell = ws.cell(row=start, column=1, value="分级标准（专员定级依据，自评只作输入）")
    cell.font = Font(bold=True, size=11)
    cell.fill = FILLS["legend"]

    level_headers = ["级别", "名称", "判定标准", "响应要求", "责任角色"]
    for idx, name in enumerate(level_headers, start=1):
        hcell = ws.cell(row=start + 1, column=idx, value=name)
        hcell.font = Font(bold=True)
        hcell.border = BORDER
        hcell.fill = FILLS["header"]
        hcell.alignment = HEAD
    for r, level in enumerate(spec["severity"], start=start + 2):
        values = [level["level"], level["name"], level["criterion"], level["response"], level["owner"]]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = WRAP
            cell.border = BORDER
        ws.row_dimensions[r].height = fit_height(values, widths[:5])
    ws.freeze_panes = "A2"


def build_workbook(spec):
    wb = Workbook()
    ws1 = wb.active
    build_field_sheet(ws1, spec)
    ws2 = wb.create_sheet()
    headers = build_register_sheet(ws2, spec)
    ws3 = wb.create_sheet()
    build_register_sheet(ws3, spec, examples=spec["examples"])
    ws4 = wb.create_sheet()
    build_status_sheet(ws4, spec)
    return wb, headers


def write_csv(path, headers, rows):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        for row in rows:
            writer.writerow(row)


def main():
    spec = load_spec()
    if len(spec["fields"]) != 13:
        print("[FAIL] 字段数不是 13：%d" % len(spec["fields"]))
        return 1
    if len(spec["statuses"]) != 8:
        print("[FAIL] 状态数不是 8：%d" % len(spec["statuses"]))
        return 1

    wb, register_headers = build_workbook(spec)
    xlsx_path = os.path.join(TPL_DIR, "feedback-register.xlsx")
    os.makedirs(TPL_DIR, exist_ok=True)
    wb.save(xlsx_path)

    write_csv(os.path.join(TPL_DIR, "feedback-register.csv"), register_headers, [])

    field_keys = [f["key"] for f in spec["fields"]]
    example_rows = [[ex[key] for key in field_keys] for ex in spec["examples"]]
    write_csv(os.path.join(EX_DIR, "sample-feedback.csv"), [f["name"] for f in spec["fields"]], example_rows)

    print("[OK] templates/feedback-register.xlsx  %d bytes" % os.path.getsize(xlsx_path))
    print("[OK] templates/feedback-register.csv   %d 列 x 0 行数据（表头模板）" % len(register_headers))
    print("[OK] examples/sample-feedback.csv      %d 列 x %d 行" % (len(field_keys), len(example_rows)))
    print("     字段 %d 个 / 状态 %d 个 / 示例 %d 条" % (len(spec["fields"]), len(spec["statuses"]), len(example_rows)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
