#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""交付物自检：逐条断言 4 条验收标准与卫生项，任何一条失败即退出 1。

检查对象全部是真实产物，不读生成脚本的自报：
  docs/feedback-form-spec.md   13 字段表（必填 / 类型 / 校验规则）
  docs/feedback-status.md      8 状态表（进入条件 / 允许流转）+ 流转矩阵
  docs/flow.mmd + flow.png     流程图（初筛 1 个工作日 + 反馈专员）
  templates/*.xlsx / .csv      可导入模板（表头、下拉校验、必填标记）
  examples/sample-feedback.csv 5 条虚构示例（覆盖反馈类型、无个人信息）
  spec/feedback_spec.json      机器可读规格（与上面各处交叉比对）

用法：python scripts/verify.py [--repo <仓库根>]
退出码：0 全部通过；1 存在失败项
"""
import argparse
import csv
import json
import os
import re
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

FIELDS = [
    "反馈编号", "提交人角色", "所属模块", "反馈类型", "页面路径或功能位置",
    "问题描述", "复现步骤", "期望结果", "截图或录屏附件", "发生时间",
    "设备与系统版本", "紧急程度自评", "是否允许回访",
]
STATUSES = ["新提交", "待补充", "已受理", "已转问题单", "已转需求", "已解决待确认", "已关闭", "不予处理"]
ROLES = ["员工", "会员"]
MODULES = ["会员CRM", "知识库与SOP", "资源对接", "业务员工作台", "小程序", "官网", "驾驶舱", "AI工具", "其他"]
TYPES = ["缺陷", "体验问题", "需求建议", "数据问题", "咨询"]
URGENCY = ["不影响", "影响效率", "无法继续工作"]
REQUIRED_FLAGS = ["必填", "选填", "条件必填", "必填（系统自动）"]
BROWSER_ROLES = "反馈专员"
MIN_TYPE_COVERAGE = 4
EXAMPLES = 5

HYGIENE = [
    ("平台密钥", "cph" + r"_[A-Za-z0-9]{8,}"),
    ("GitHub token", r"ghp" + r"_[A-Za-z0-9]{20,}"),
    ("Authorization 头", r"Authoriz" + r"ation\s*:\s*Bearer"),
    ("本机地址", r"local" + r"host|127\.0\.0\.1|0\.0\.0\.0"),
    ("Windows 绝对路径", r"[A-Za-z]:" + r"\\[^\s\"'<>|]+"),
    ("40 位 sha", r"\b[0-9a-f]{40}\b"),
    ("未完成标记", "占" + "位|place" + r"holder|TO" + "DO|xx" + "x"),
    ("手机号", r"(?<![0-9A-Fa-f])1[3-9]\d{9}(?![0-9A-Fa-f])"),
    ("邮箱", r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
]
TEXT_EXT = {".md", ".py", ".json", ".csv", ".mmd", ".txt", ".log", ".cfg", ".yml", ".yaml"}
SKIP_DIRS = {".git", "__pycache__", ".idea", ".vscode"}


class Checker:
    def __init__(self):
        self.passed = 0
        self.failed = []
        self.section = ""

    def section_header(self, title):
        self.section = title
        print("\n== %s ==" % title)

    def ok(self, msg):
        self.passed += 1
        print("  [PASS] %s" % msg)

    def fail(self, msg, detail=""):
        self.failed.append((self.section, msg, detail))
        print("  [FAIL] %s%s" % (msg, ("  ← " + detail) if detail else ""))

    def expect(self, cond, msg, detail=""):
        if cond:
            self.ok(msg)
        else:
            self.fail(msg, detail)
        return bool(cond)


def read_text(path):
    with open(path, "r", encoding="utf-8-sig") as fh:
        return fh.read()


def split_md_row(line):
    cells = line.strip().strip("|").split("|")
    return [c.strip() for c in cells]


def md_tables(text):
    """把 markdown 表格切成 [ [header..., rows...], ... ]。"""
    tables = []
    lines = text.split("\n")
    i = 0
    while i < len(lines):
        if lines[i].lstrip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|[\s:|-]+\|\s*$", lines[i + 1]):
            header = split_md_row(lines[i])
            rows = []
            j = i + 2
            while j < len(lines) and lines[j].lstrip().startswith("|"):
                rows.append(split_md_row(lines[j]))
                j += 1
            tables.append({"header": header, "rows": rows})
            i = j
        else:
            i += 1
    return tables


def png_dims(path):
    with open(path, "rb") as fh:
        head = fh.read(33)
    if head[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    return int.from_bytes(head[16:20], "big"), int.from_bytes(head[20:24], "big")


def parse_yes_no(value):
    return str(value).strip() in ("是", "否")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=ROOT)
    args = ap.parse_args()
    root = os.path.abspath(args.repo)

    spec_path = os.path.join(root, "spec", "feedback_spec.json")
    spec_md_path = os.path.join(root, "docs", "feedback-form-spec.md")
    status_md_path = os.path.join(root, "docs", "feedback-status.md")
    mmd_path = os.path.join(root, "docs", "flow.mmd")
    png_path = os.path.join(root, "docs", "flow.png")
    xlsx_path = os.path.join(root, "templates", "feedback-register.xlsx")
    tpl_csv_path = os.path.join(root, "templates", "feedback-register.csv")
    sample_csv_path = os.path.join(root, "examples", "sample-feedback.csv")
    examples_readme_path = os.path.join(root, "examples", "README.md")

    c = Checker()
    print("仓库根目录: %s" % os.path.basename(root))
    print("Python: %s" % sys.version.split()[0])

    for path, label in [
        (spec_path, "spec/feedback_spec.json"),
        (spec_md_path, "docs/feedback-form-spec.md"),
        (status_md_path, "docs/feedback-status.md"),
        (mmd_path, "docs/flow.mmd"),
        (png_path, "docs/flow.png"),
        (xlsx_path, "templates/feedback-register.xlsx"),
        (tpl_csv_path, "templates/feedback-register.csv"),
        (sample_csv_path, "examples/sample-feedback.csv"),
        (examples_readme_path, "examples/README.md"),
    ]:
        if not os.path.isfile(path):
            c.section_header("交付物存在性")
            c.fail("缺少交付物 %s" % label)
            print("\n共 %d 项断言通过，%d 项失败；缺失交付物，终止。" % (c.passed, len(c.failed)))
            return 1
    c.section_header("交付物清单")
    for path, label in [
        (spec_path, "spec/feedback_spec.json"),
        (spec_md_path, "docs/feedback-form-spec.md"),
        (status_md_path, "docs/feedback-status.md"),
        (mmd_path, "docs/flow.mmd"),
        (png_path, "docs/flow.png"),
        (xlsx_path, "templates/feedback-register.xlsx"),
        (tpl_csv_path, "templates/feedback-register.csv"),
        (sample_csv_path, "examples/sample-feedback.csv"),
    ]:
        c.ok("%s 存在（%d bytes）" % (label, os.path.getsize(path)))

    spec = json.loads(read_text(spec_path))
    spec_fields = spec["fields"]
    spec_statuses = spec["statuses"]
    expected_keys = ["feedback_no", "submitter_role", "module", "feedback_type", "location",
                     "description", "reproduce_steps", "expected_result", "attachments",
                     "occurred_at", "device_env", "urgency", "allow_callback"]

    # ---------------- AC1 字段说明 ----------------
    c.section_header("AC1 13 个字段：必填 / 类型 / 校验规则")
    c.expect(len(spec_fields) == 13, "规格 JSON 含 13 个字段", "实际 %d" % len(spec_fields))
    names = [f["name"] for f in spec_fields]
    c.expect(names == FIELDS, "字段名与验收口径一致（顺序同名）", "实际 %s" % names)
    c.expect([f["key"] for f in spec_fields] == expected_keys, "字段键与英文键一一对应")
    c.expect(all(f.get("required") in REQUIRED_FLAGS for f in spec_fields), "每个字段都有必填等级且取值合法",
             ",".join("" if f.get("required") in REQUIRED_FLAGS else f["name"] for f in spec_fields))
    c.expect(all(str(f.get("type", "")).strip() for f in spec_fields), "每个字段都有字段类型")
    c.expect(all(len(str(f.get("rule", "")).strip()) >= 20 for f in spec_fields), "每个字段都有实质校验规则（≥20 字）")
    c.expect(all(str(f.get("message", "")).strip() for f in spec_fields), "每个字段都有校验失败提示")
    flag_count = {}
    for f in spec_fields:
        flag_count[f["required"]] = flag_count.get(f["required"], 0) + 1
    c.expect(flag_count.get("必填") == 7 and flag_count.get("条件必填") == 3
             and flag_count.get("选填") == 2 and flag_count.get("必填（系统自动）") == 1,
             "必填分布 7 / 条件必填 3 / 选填 2 / 系统自动 1", str(flag_count))
    by_key = {f["key"]: f for f in spec_fields}
    c.expect(by_key["description"]["required"] == "必填" and "10" in by_key["description"]["rule"],
             "问题描述为必填且规则含「不少于 10 字」")
    c.expect(by_key["attachments"]["type"] == "文件列表" and "5" in by_key["attachments"]["rule"]
             and "20" in by_key["attachments"]["rule"], "附件规则含「最多 5 个 / 单个 20 MB」")
    c.expect(by_key["feedback_no"]["required"] == "必填（系统自动）", "反馈编号标注为系统自动生成")

    spec_md = read_text(spec_md_path)
    tables = md_tables(spec_md)
    field_tables = [t for t in tables if t["header"][:3] == ["#", "字段名", "字段键"]]
    c.expect(len(field_tables) == 1, "字段说明 md 含唯一的 13 字段总表", "找到 %d 个" % len(field_tables))
    if field_tables:
        t = field_tables[0]
        c.expect(t["header"] == ["#", "字段名", "字段键", "是否必填", "字段类型", "取值范围", "校验规则"],
                 "字段总表列头含 是否必填 / 字段类型 / 校验规则")
        c.expect(len(t["rows"]) == 13, "字段总表 13 行", "实际 %d" % len(t["rows"]))
        md_names = [r[1] for r in t["rows"]]
        c.expect(md_names == FIELDS, "字段总表字段名与验收口径一致", str(md_names))
        c.expect(all(r[3] in REQUIRED_FLAGS for r in t["rows"]), "每行都标明是否必填")
        c.expect(all(r[4] for r in t["rows"]), "每行都有字段类型")
        c.expect(all(len(r[6]) >= 20 for r in t["rows"]), "每行校验规则不少于 20 字")
        c.expect([r[3] for r in t["rows"]] == [f["required"] for f in spec_fields], "md 必填等级与规格 JSON 一致")
        c.expect([r[6] for r in t["rows"]] == [f["rule"] for f in spec_fields], "md 校验规则与规格 JSON 逐字一致")
    c.expect("三个收集渠道" in spec_md or "收集渠道" in spec_md, "字段说明包含三渠道汇入说明")

    # ---------------- AC2 状态表 ----------------
    c.section_header("AC2 8 个状态：进入条件 + 允许流转")
    c.expect(len(spec_statuses) == 8, "规格 JSON 含 8 个状态", "实际 %d" % len(spec_statuses))
    s_names = [s["name"] for s in spec_statuses]
    c.expect(s_names == STATUSES, "状态名与验收口径一致", str(s_names))
    c.expect(all(len(s["entry"]) >= 25 for s in spec_statuses), "每个状态都有实质进入条件（≥25 字）")
    c.expect(all(s["next"] for s in spec_statuses), "每个状态都写明允许流转到的下一状态")
    invalid_targets = [n for s in spec_statuses for n in s["next"] if n not in STATUSES]
    c.expect(not invalid_targets, "流转目标全部是 8 个状态之一", str(invalid_targets))
    self_loops = [s["name"] for s in spec_statuses if s["name"] in s["next"]]
    c.expect(not self_loops, "没有自身流转（状态不得流转到自己）", str(self_loops))
    c.expect(all(s["owner"] and s["time_limit"] for s in spec_statuses), "每个状态都写明责任角色与时限")

    graph = {s["name"]: set(s["next"]) for s in spec_statuses}
    seen = {"新提交"}
    stack = ["新提交"]
    while stack:
        cur = stack.pop()
        for nxt in graph.get(cur, ()):
            if nxt not in seen:
                seen.add(nxt)
                stack.append(nxt)
    c.expect(seen == set(STATUSES), "8 个状态都能从「新提交」到达", "未到达 %s" % (set(STATUSES) - seen))
    c.expect("已转问题单" in graph["已受理"] and "已转需求" in graph["已受理"],
             "「已受理」可转问题单与需求池")
    c.expect("已关闭" in graph["已解决待确认"], "「已解决待确认」可关闭")
    c.expect("已转问题单" in graph["已关闭"], "「已关闭」支持复发复开为「已转问题单」")
    c.expect({"待补充", "已受理", "不予处理"} <= graph["新提交"], "「新提交」可转待补充 / 已受理 / 不予处理")
    c.expect("1 个工作日" in [s for s in [spec_statuses[0]["entry"]]][0] or "初筛" in spec_statuses[0]["entry"],
             "「新提交」进入条件描述进入初筛队列")
    accepted = [s for s in spec_statuses if s["name"] == "已受理"][0]
    c.expect("1 个工作日" in accepted["entry"], "「已受理」进入条件含初筛 ≤1 个工作日")

    status_md = read_text(status_md_path)
    st_tables = [t for t in md_tables(status_md) if t["header"][:3] == ["#", "状态", "状态键"]]
    c.expect(len(st_tables) == 1, "状态说明 md 含唯一的状态总表", "找到 %d 个" % len(st_tables))
    if st_tables:
        t = st_tables[0]
        c.expect(t["header"] == ["#", "状态", "状态键", "进入条件", "允许流转到的下一状态", "责任角色", "时限"],
                 "状态总表列头含 进入条件 / 允许流转 / 责任角色 / 时限")
        c.expect(len(t["rows"]) == 8, "状态总表 8 行", "实际 %d" % len(t["rows"]))
        c.expect([r[1] for r in t["rows"]] == STATUSES, "状态总表状态名与验收口径一致")
        c.expect(all(len(r[3]) >= 25 for r in t["rows"]), "每行进入条件不少于 25 字")
        md_next = {r[1]: [x.strip() for x in r[4].split("/") if x.strip()] for r in t["rows"]}
        c.expect(md_next == {s["name"]: s["next"] for s in spec_statuses}, "md 允许流转与规格 JSON 一致",
                 str({k: (v, graph[k]) for k, v in md_next.items() if set(v) != graph[k]}))

    matrix_tables = [t for t in md_tables(status_md) if t["header"] and t["header"][0].startswith("当前")]
    c.expect(len(matrix_tables) == 1, "状态说明 md 含流转矩阵", "找到 %d 个" % len(matrix_tables))
    if matrix_tables:
        t = matrix_tables[0]
        cols = t["header"][1:]
        c.expect(cols == [s for s in STATUSES if s != "新提交"], "流转矩阵列覆盖除「新提交」外的 7 个状态", str(cols))
        mismatches = []
        for row in t["rows"]:
            src = row[0]
            marked = {cols[i] for i, cell in enumerate(row[1:]) if cell.strip() in ("✓", "是", "Y")}
            if src in graph and marked != graph[src]:
                mismatches.append("%s: 矩阵 %s / 规格 %s" % (src, sorted(marked), sorted(graph[src])))
        c.expect(len(t["rows"]) == 8, "流转矩阵 8 行", "实际 %d" % len(t["rows"]))
        c.expect(not mismatches, "流转矩阵与规格 JSON 完全一致", "; ".join(mismatches))

    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path)
    c.expect(wb.sheetnames == ["字段说明", "登记表", "示例", "状态说明"], "模板含 4 个 sheet", str(wb.sheetnames))
    ws_status = wb["状态说明"]
    xl_status = [ws_status.cell(row=r, column=2).value for r in range(2, 10)]
    c.expect(xl_status == STATUSES, "xlsx「状态说明」8 个状态齐全", str(xl_status))
    xl_next = {}
    for r in range(2, 10):
        xl_next[ws_status.cell(row=r, column=2).value] = [x.strip() for x in str(ws_status.cell(row=r, column=5).value).split("/")]
    c.expect(xl_next == {s["name"]: s["next"] for s in spec_statuses}, "xlsx 允许流转与规格 JSON 一致")
    c.expect(all(len(str(ws_status.cell(row=r, column=4).value or "")) >= 25 for r in range(2, 10)),
             "xlsx 每行进入条件不少于 25 字")

    # ---------------- AC3 流程图 ----------------
    c.section_header("AC3 流程图：初筛时限 + 负责角色")
    mmd = read_text(mmd_path)
    c.expect("1 个工作日" in mmd, "流程图源文件标明初筛「1 个工作日」时限")
    c.expect("反馈专员" in mmd, "流程图源文件标明初筛负责角色「反馈专员」")
    missing_nodes = [s for s in STATUSES if s not in mmd]
    c.expect(not missing_nodes, "流程图覆盖全部 8 个状态节点", "缺失 %s" % missing_nodes)
    edge_count = len(re.findall(r"-->", mmd))
    c.expect(edge_count >= 18, "流程图含完整流转边（≥18 条）", "实际 %d 条" % edge_count)
    c.expect("收集渠道" in mmd and mmd.count("-->") >= 3, "流程图含三渠道汇入")
    dims = png_dims(png_path)
    c.expect(dims is not None, "flow.png 是合法 PNG")
    if dims:
        c.expect(dims[0] >= 1200 and dims[1] >= 1200, "flow.png 分辨率足够阅读", "%dx%d" % dims)
        c.expect(os.path.getsize(png_path) > 100000, "flow.png 非空白图（体积大于 100 KB）", "%d bytes" % os.path.getsize(png_path))
        print("  [info] flow.png 尺寸 %dx%d，%d bytes" % (dims[0], dims[1], os.path.getsize(png_path)))
    c.expect("1 个工作日" in status_md and "反馈专员" in status_md, "状态说明 md 同样写明初筛时限与角色")

    # ---------------- AC4 示例 ----------------
    c.section_header("AC4 5 条虚构示例：覆盖类型 + 无个人信息")
    with open(sample_csv_path, "r", encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    header, data = rows[0], rows[1:]
    c.expect(header == FIELDS, "示例 CSV 表头为 13 个字段", str(header))
    c.expect(len(data) == EXAMPLES, "示例恰好 5 条", "实际 %d" % len(data))
    c.expect(all(len(r) == 13 for r in data), "每条示例 13 个字段齐全")
    recs = [dict(zip(FIELDS, r)) for r in data]

    type_cover = sorted({r["反馈类型"] for r in recs})
    c.expect(len(type_cover) >= MIN_TYPE_COVERAGE, "示例覆盖至少 4 种反馈类型", "实际 %d 种: %s" % (len(type_cover), "、".join(type_cover)))

    bad = []
    for r in recs:
        no = r["反馈编号"]
        if not re.match(r"^FB-\d{8}-\d{4}$", no):
            bad.append(no + " 编号格式")
        if r["提交人角色"] not in ROLES:
            bad.append(no + " 角色")
        if r["所属模块"] not in MODULES:
            bad.append(no + " 模块")
        if r["反馈类型"] not in TYPES:
            bad.append(no + " 类型")
        if r["紧急程度自评"] not in URGENCY:
            bad.append(no + " 紧急程度")
        if not parse_yes_no(r["是否允许回访"]):
            bad.append(no + " 回访意愿")
        if len(r["问题描述"].strip()) < 10:
            bad.append(no + " 描述不足 10 字")
        if not re.match(r"^2\d{3}-\d{2}-\d{2} \d{2}:\d{2}$", r["发生时间"]):
            bad.append(no + " 发生时间格式")
        if r["反馈类型"] in ("缺陷", "数据问题") and not r["复现步骤"].strip():
            bad.append(no + " 缺陷/数据问题缺复现步骤")
        if r["反馈类型"] in ("缺陷", "数据问题") and not r["发生时间"].strip():
            bad.append(no + " 缺陷/数据问题缺发生时间")
        if r["截图或录屏附件"].strip():
            files = [x.strip() for x in r["截图或录屏附件"].split(";") if x.strip()]
            if len(files) > 5:
                bad.append(no + " 附件超过 5 个")
            for name in files:
                if not name.startswith(no + "_"):
                    bad.append(no + " 附件命名未带反馈编号")
                if name.rsplit(".", 1)[-1].lower() not in ("png", "jpg", "jpeg", "gif", "mp4", "mov"):
                    bad.append(no + " 附件扩展名不在白名单")
        if len(r["设备与系统版本"]) > 200:
            bad.append(no + " 设备版本超长")
    c.expect(not bad, "示例逐字段满足 13 字段校验规则", "; ".join(bad))
    c.expect(len({r["反馈编号"] for r in recs}) == EXAMPLES, "示例反馈编号互不重复")

    pii = []
    for r in recs:
        joined = " ".join(r.values())
        if re.search(r"(?<![0-9A-Fa-f])1[3-9]\d{9}(?![0-9A-Fa-f])", joined):
            pii.append(r["反馈编号"] + " 手机号")
        if re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", joined):
            pii.append(r["反馈编号"] + " 邮箱")
        if "身份证" in joined or "营业执照" in joined:
            pii.append(r["反馈编号"] + " 证件信息")
    c.expect(not pii, "示例不含手机号 / 邮箱 / 证件号", "; ".join(pii))
    ex_readme = read_text(examples_readme_path)
    c.expect("虚构" in ex_readme, "示例说明页声明数据全部虚构")
    c.expect(all(r["反馈编号"] in ex_readme for r in recs), "示例说明页逐条登记 5 个反馈编号")
    c.expect(all(ex["feedback_no"] in {r["反馈编号"] for r in recs} for ex in spec["examples"]),
             "规格 JSON 示例与 CSV 编号一致")
    c.expect(len(spec["examples"]) == EXAMPLES, "规格 JSON 含 5 条示例")

    # ---------------- 模板表头与下拉 ----------------
    c.section_header("模板：表头、必填标记与下拉校验")
    ws_reg = wb["登记表"]
    xl_headers = [ws_reg.cell(row=1, column=i).value for i in range(1, ws_reg.max_column + 1)]
    c.expect(xl_headers[:13] == FIELDS, "登记表前 13 列即 13 个反馈字段", str(xl_headers[:13]))
    c.expect([h for h in xl_headers[13:]] == [p["name"] for p in spec["process_columns"]],
             "登记表另有 5 个流程列且命名一致", str(xl_headers[13:]))
    dv_list = list(ws_reg.data_validations.dataValidation)
    c.expect(len(dv_list) >= 9, "登记表配置 ≥9 组数据校验（枚举下拉 + 规则）", "实际 %d 组" % len(dv_list))
    dv_text = " ".join((dv.formula1 or "") for dv in dv_list)
    dv_cols = {str(dv.sqref).split(":")[0].rstrip("0123456789") for dv in dv_list}
    for idx, field in enumerate(spec_fields, start=1):
        if field["type"] in ("枚举", "布尔"):
            opts = [x.strip() for x in field["range"].split("/")]
            c.expect(all(o in dv_text for o in opts), "「%s」下拉包含全部取值" % field["name"], ",".join(o for o in opts if o not in dv_text))
    from openpyxl.utils import get_column_letter
    status_col = get_column_letter(14)
    c.expect(status_col in dv_cols, "「反馈状态」流程列挂 8 状态下拉")
    c.expect(all(s["name"] in dv_text for s in spec_statuses), "状态下拉包含 8 个状态")
    ws_field = wb["字段说明"]
    xl_field_names = [ws_field.cell(row=r, column=2).value for r in range(5, 18)]
    c.expect(xl_field_names == FIELDS, "xlsx「字段说明」13 个字段齐全", str(xl_field_names))
    c.expect(all(ws_field.cell(row=r, column=4).value for r in range(5, 18)), "xlsx 每行标明是否必填")
    c.expect(all(len(str(ws_field.cell(row=r, column=7).value or "")) >= 20 for r in range(5, 18)), "xlsx 每行校验规则 ≥20 字")
    ws_ex = wb["示例"]
    c.expect([ws_ex.cell(row=r, column=1).value for r in range(2, 7)] == [r["反馈编号"] for r in recs],
             "xlsx「示例」sheet 与示例 CSV 5 条一致")
    with open(tpl_csv_path, "r", encoding="utf-8-sig", newline="") as fh:
        tpl_rows = list(csv.reader(fh))
    c.expect(tpl_rows[0][:13] == FIELDS and len(tpl_rows) == 1, "模板 CSV 为 18 列空表头（可导入）", "%d 列 %d 行" % (len(tpl_rows[0]), len(tpl_rows)))

    # ---------------- 卫生 ----------------
    c.section_header("卫生：密钥 / 本机地址 / 个人信息 / 未完成标记")
    hits = []
    scanned = 0
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        for name in filenames:
            ext = os.path.splitext(name)[1].lower()
            if ext not in TEXT_EXT:
                continue
            path = os.path.join(dirpath, name)
            scanned += 1
            try:
                content = read_text(path)
            except UnicodeDecodeError:
                continue
            rel = os.path.relpath(path, root).replace("\\", "/")
            for label, pattern in HYGIENE:
                for m in re.finditer(pattern, content, re.IGNORECASE):
                    line_no = content[:m.start()].count("\n") + 1
                    hits.append("%s:%d [%s] %s" % (rel, line_no, label, m.group(0)[:40]))
    c.ok("扫描 %d 个文本文件" % scanned)
    c.expect(not hits, "仓库无密钥 / 本机绝对路径 / 个人信息 / 未完成标记", "; ".join(hits[:8]))

    # ---------------- 汇总 ----------------
    total = c.passed + len(c.failed)
    print("\n== 汇总 ==")
    print("  断言 %d 项：通过 %d，失败 %d" % (total, c.passed, len(c.failed)))
    for section, msg, detail in c.failed:
        print("  [FAIL] %s / %s %s" % (section, msg, detail))
    if c.failed:
        print("\n结果：FAIL（%d 项未通过）" % len(c.failed))
        return 1
    print("\n结果：PASS（AC1–AC4 全覆盖，卫生项 0 命中）")
    print("产物指纹：")
    import hashlib
    for label in ["docs/feedback-form-spec.md", "docs/feedback-status.md", "docs/flow.mmd", "docs/flow.png",
                  "templates/feedback-register.xlsx", "templates/feedback-register.csv",
                  "examples/sample-feedback.csv", "spec/feedback_spec.json"]:
        path = os.path.join(root, label.replace("/", os.sep))
        with open(path, "rb") as fh:
            digest = hashlib.sha256(fh.read()).hexdigest()
        print("  %-38s sha256=%s  %d bytes" % (label, digest, os.path.getsize(path)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
