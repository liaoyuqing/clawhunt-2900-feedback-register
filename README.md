# 试运行反馈表：字段规格、可导入模板与回收流程

会员空间平台试运行期的反馈收集方案：13 个反馈字段的字段说明（含必填与校验规则）、可直接导入的登记表模板、回收流程图、8 个状态的进入条件与流转表，以及 5 条虚构示例反馈。

本单交付物是**规格、模板与流程文档**，不含后端服务：反馈表单、登记表与流程都在真实系统里落地，这里给出可直接导入与直接照着实现的定义。规格与模板同源——字段、枚举、校验规则只写一份 `spec/feedback_spec.json`，模板与文档由脚本生成并交叉校验。

## 交付物

| 交付物 | 文件 | 说明 |
| --- | --- | --- |
| 字段说明（13 字段） | `docs/feedback-form-spec.md` | 必填等级、字段类型、取值范围、校验规则、失败提示、三渠道 |
| 状态枚举与进入条件表 | `docs/feedback-status.md` | 8 状态 × 进入条件 × 允许流转 × 责任角色 × 时限，附流转矩阵与分级标准 |
| 回收流程图（源文件） | `docs/flow.mmd` | Mermaid 源文件，含初筛「1 个工作日」与「反馈专员」 |
| 回收流程图（渲染图） | `docs/flow.png` | mermaid-cli 渲染，1944 × 3568 |
| 可导入模板（Excel） | `templates/feedback-register.xlsx` | 4 个 sheet：字段说明 / 登记表 / 示例 / 状态说明；枚举列带下拉校验 |
| 可导入模板（CSV） | `templates/feedback-register.csv` | 与登记表同表头的空白模板，UTF-8 带 BOM |
| 5 条虚构示例 | `examples/sample-feedback.csv` | 覆盖 5 种反馈类型，无任何个人信息 |
| 示例说明 | `examples/README.md` | 逐条清单与虚构性说明 |
| 机器可读规格 | `spec/feedback_spec.json` | 字段、状态、分级、示例的唯一数据源 |

## 依赖与环境

| 依赖 | 版本 | 用途 | 是否必需 |
| --- | --- | --- | --- |
| Python | 3.11+（实测 3.11.9） | 跑生成与校验脚本 | 是 |
| openpyxl | 3.1.5 | 生成并读取 xlsx | 是 |
| Node.js | 18+（实测 26.13.1） | 跑 mermaid-cli | 仅重渲染流程图时 |
| @mermaid-js/mermaid-cli | 11.x（命令 `mmdc`） | mmd 渲染 PNG | 仅重渲染流程图时 |
| 无头浏览器 | Chrome / Edge / chrome-headless-shell | mermaid-cli 渲染依赖 | 仅重渲染流程图时 |

不依赖数据库、不依赖平台接口、不引入任何向境外发送数据的第三方 SDK；仓库里已提交渲染好的 `docs/flow.png`，只是查看交付物时不需要安装 Node 与浏览器。

安装：

```
python -m pip install openpyxl
npm install -g @mermaid-js/mermaid-cli
```

## 运行与重新生成

在当前目录执行，三条命令互不依赖顺序（校验需要先有产物）：

```
python scripts/build_xlsx.py    # 生成 templates/*.xlsx、templates/*.csv、examples/sample-feedback.csv
python scripts/build_flow.py    # 由 docs/flow.mmd 渲染 docs/flow.png
python scripts/verify.py        # 逐条断言 AC1–AC4 与卫生项
```

预期输出（真实运行结果，完整日志见 `evidence/`）：

```
[OK] templates/feedback-register.xlsx  43379 bytes
[OK] templates/feedback-register.csv   18 列 x 0 行数据（表头模板）
[OK] examples/sample-feedback.csv      13 列 x 5 行
     字段 13 个 / 状态 8 个 / 示例 5 条
```

xlsx 内嵌文档创建时间，重建后字节数可能相差几十字节，属正常。

```
[OK] docs/flow.png  377046 bytes  1944x3568  (PUPPETEER_EXECUTABLE_PATH 注入=True)
```

```
== 汇总 ==
  断言 94 项：通过 94，失败 0
结果：PASS（AC1–AC4 全覆盖，卫生项 0 命中）
```

`scripts/verify.py` 的退出码：0 全绿，1 有失败项（会逐条列出失败断言）。渲染流程图时若 mermaid-cli 找不到浏览器，先设 `PUPPETEER_EXECUTABLE_PATH` 指向本机 Chrome / Edge，或运行 `npx puppeteer browsers install chrome-headless-shell`。

## 逐条验收对照

| AC | 入口 | 命令 / 动作 | 预期 | 实测证据 |
| --- | --- | --- | --- | --- |
| AC1 13 字段全覆盖 + 必填 / 类型 / 校验规则 | `docs/feedback-form-spec.md` §3 字段总表；`templates/feedback-register.xlsx` 的「字段说明」sheet | `python scripts/verify.py` 的 AC1 段 | 13 行字段表，每行有必填等级、类型、校验规则；md 与 JSON 逐字一致 | `evidence/03-verify.log` 中 AC1 段 21 项 PASS |
| AC2 8 状态进入条件 + 允许流转 | `docs/feedback-status.md` §1 状态总表、§2 流转矩阵 | `python scripts/verify.py` 的 AC2 段 | 8 行状态表，每行有进入条件与允许流转；矩阵与规格完全一致 | `evidence/03-verify.log` 中 AC2 段 28 项 PASS |
| AC3 流程图标注初筛 1 个工作日 + 负责角色 | `docs/flow.png`、`docs/flow.mmd` | `python scripts/build_flow.py`；`python scripts/verify.py` | 初筛节点写「初筛 · 反馈专员 / ≤1 个工作日完成」，8 个状态齐全 | `evidence/02-render-flow.log`、`evidence/03-verify.log` AC3 段 |
| AC4 5 条虚构示例覆盖 ≥4 种类型 | `examples/sample-feedback.csv` | 同上 verify | 5 行、13 列，覆盖 5 种类型，无手机号 / 邮箱 / 证件号 | `evidence/03-verify.log` AC4 段 |

## 目录结构

```
.
├─ docs/
│  ├─ feedback-form-spec.md   字段说明（13 字段）
│  ├─ feedback-status.md      状态枚举、进入条件、流转矩阵、分级标准
│  ├─ flow.mmd                Mermaid 流程图源文件
│  └─ flow.png                渲染后的流程图
├─ templates/
│  ├─ feedback-register.xlsx  可导入模板（4 sheet，带下拉校验）
│  └─ feedback-register.csv   同表头 CSV 模板
├─ examples/
│  ├─ sample-feedback.csv     5 条虚构示例
│  └─ README.md               示例清单与虚构性说明
├─ spec/
│  └─ feedback_spec.json      机器可读规格（唯一数据源）
├─ scripts/
│  ├─ build_xlsx.py           生成 xlsx 与两个 CSV
│  ├─ build_flow.py           渲染流程图
│  └─ verify.py               逐条断言 AC 与卫生项
└─ evidence/
   ├─ 00-env.log              运行环境与依赖版本
   ├─ 01-build-templates.log  生成模板的实测输出
   ├─ 02-render-flow.log      渲染流程图的实测输出
   ├─ 03-verify.log           94 项断言的完整输出与产物指纹
   ├─ 04-negative-control.log 反向对照：注入缺陷后 verify 是否报错
   ├─ 05..08-sheet-*.png      各 sheet 的渲染截图（排版目视检查）
   ├─ 09-render-check.log     渲染检查记录
   ├─ 10-deps-pool.log        依赖池调用（本单无包管理文件，未做任何事）
   └─ 11-clean-verify.log     在干净副本（排除 .git 与 __pycache__）重跑 verify 的结果
```

## 模板用法

1. 打开 `templates/feedback-register.xlsx`，在「登记表」sheet 第 2 行起录入；枚举列（提交人角色、所属模块、反馈类型、紧急程度自评、是否允许回访、反馈状态、定级）已配下拉，输入列表外的值会被拒绝。
2. 导入到自有系统时用 `templates/feedback-register.csv`：18 列表头（13 个反馈字段 + 5 个流程列），UTF-8 带 BOM，Excel 与常见 ETL 直接识别。
3. 想先看数据长什么样，用 `examples/sample-feedback.csv` 导入「示例」sheet 或自己的系统，5 条数据逐字段符合校验规则。
4. 流程列（反馈状态、初筛完成时间、定级、关联单号、回访结果）由反馈专员维护，不属于 13 个反馈字段，导入时留空。

## 数据与保密

示例数据全部虚构：机构名统一为「示例甲」，不含手机号、邮箱、证件号、客户名称与真实企业信息；示例时间为 2026-12-01 至 2026-12-05 的构造值。登记表不收集提交人姓名，只记角色，回访通过渠道侧登录态或群内会话定位。

## 已知限制

- xlsx 的下拉与自定义校验只在 Excel / LibreOffice 等表格软件内生效；程序化导入（CSV / API）时必须由导入方复用 `spec/feedback_spec.json` 的规则二次校验，模板本身不执行校验。
- 流程图是渲染产物，改流程要先改 `docs/flow.mmd` 再重渲染；只改 PNG 会导致源文件与图片不一致，`scripts/verify.py` 会以源文件为准校验。
- 本单不含后端表单、附件上传与通知服务，字段与状态定义可直接映射到实现；附件体积与扩展名限制需在前端与服务端各实现一次。