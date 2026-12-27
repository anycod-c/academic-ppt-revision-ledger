# academic-ppt-revision-ledger（候选 V3）

纯文本、可安装的学术 PPT Skill：**Revision-ledger + Honest degradation**。  
入口在 [`SKILL.md`](SKILL.md)，先读它再运行脚本。这里的相对链接在文本包中均指向包内资源。

## 这是什么

- **从真实模板新建可编辑整稿**：按 layout/占位符填标题/正文/图注、原生可编辑图表与表格、图片与讲稿；模板母版/布局/主题保持原字节。不是只改已有稿。
- **对已有起始稿做受控局部修订**：原子事务；按 base 页号 + 对象 + 段落/表格单元精确定位；支持重写段落、跨 run 短语替换、改备注、替换图片、改表格单元、插图/删页；不可变只读版本；回滚为追加新版本，不重写历史。
- **双账本可审计**：`change_ledger.json` 记录每笔 ops→实际结果/实际逐页 diff/包级成员/边界/哈希；证据变化账本记录 claims 增删改、证据变化、不确定性新增/解决；`diff.json` 始终由实际新旧字节计算。
- **诚实降级**：缺图、仅位图无原始数据、来源冲突、模板槽位不足、精确页数/上限受限、缺字体、缺渲染器都有明确状态、uncertainty、处置与下一步；有可打开稿但仍有缺口为 `partial`，不伪装成功。

## 快速调用

```bash
export PYTHONDONTWRITEBYTECODE=1
SKILL=/path/to/this/candidate        # 动态替换；不要把个人路径写进计划
WS=/path/to/new-output-workspace
python "$SKILL/scripts/academic_ppt.py" doctor
python "$SKILL/scripts/academic_ppt.py" inspect --case /input/case.json --out "$WS/inspection"
# Agent 阅读真实材料与 inspection.json 后写 plan.json；先检查计划
python "$SKILL/scripts/academic_ppt.py" validate-plan --plan /work/plan.json --command build
python "$SKILL/scripts/academic_ppt.py" build --case /input/case.json --plan /work/plan.json --out "$WS"
# 新建或 adopt 已有稿 → edit → rollback；具体按 SKILL.md 工作流
python "$SKILL/scripts/academic_ppt.py" edit --workspace "$WS" --plan /work/edit-plan.json
python "$SKILL/scripts/academic_ppt.py" rollback --workspace "$WS" --to v0001 --reason "..."
# 真实导出：本地 export，或 Harness document_convert 导出后 ingest-export
python "$SKILL/scripts/academic_ppt.py" export --workspace "$WS"
python "$SKILL/scripts/academic_ppt.py" ingest-export --workspace "$WS" --pdf /real/export/deck.pdf --tool document_convert
# 逐页看 exports/previews 后写真实 review.json，再记录、审计
python "$SKILL/scripts/academic_ppt.py" record-review --workspace "$WS" --review /work/review.json
python "$SKILL/scripts/academic_ppt.py" audit --workspace "$WS"
```

完整命令、参数、计划 JSON 与状态码见 [`SKILL.md`](SKILL.md)、[`references/plan-schema.md`](references/plan-schema.md)。

## 退出码 / 状态

| 退出码 | `result.json.status` | 含义 |
|---|---|---|
| 0 | `success` | 当前可编辑稿+证据/讲稿覆盖+当前真实 PDF/逐页预览/逐页视觉记录+审计均通过，且 case 输出契约所需顶层字段齐全 |
| 3 | `partial` | 已有真实可打开稿，但缺材料/证据/讲稿/槽位/页数降级/导出/预览/视觉记录/字体核验/契约字段等 |
| 2 | `blocked` / `failed` | 无合格新稿（前置条件/约束/能力不足，或执行异常）；edit/rollback 失败保持旧当前版本与账本 `last_attempt/failed_attempts` |

在自动化流程中请检查 `result.json.status` 与 `status_reasons[].code`；状态 3 不是“脚本崩了”，也不是完整成功。

## 依赖与版本

- 仅需通用 Python 与文本文件，无网络/账号/个人路径依赖。目标 Linux/Windows Python 3.11 左右；本包实测环境 Python 3.12.14、python-pptx 1.0.2、lxml 6.1.3、Pillow 12.3.0、pypdf 6.21.4（详见 [`references/design-and-limits.md`](references/design-and-limits.md)）。
- 必需：`python-pptx`、`lxml`；强烈建议：`Pillow`、`pypdf`；读 docx/xlsx 材料可选 `python-docx`、`openpyxl`。见 [`requirements.txt`](requirements.txt)。
- 本地 `soffice`/`libreoffice` 用于 `export` 尝试（可缺，缺则诚实 partial）；`pdftoppm` 或 PyMuPDF 用于 PDF→每页 PNG（可缺，可由 Agent 用 `--previews` 提供真实预览）。也可由 Harness `document_convert`/`document_render` 实际导出/查看后，把真实文件交回 `ingest-export`/`record-review`。

## 最小示例（示意，不是正式答案）

[`examples/README.md`](examples/README.md) + [`examples/minimal-plan.json`](examples/minimal-plan.json) 给出字段形状、调用方式与**明确标为示意**的预期输出形状；不是官方固定案例，不是本地实测输出，不保证原样可运行（需要读者自己的真实模板与材料）。实际冒烟结果在 builder 的私有目录，不在候选包。

## 资源与边界

- 仅文本文件，无模板/二进制/缓存/凭证/预生成正式答案/真实测试输出。运行产物（PPTX/PDF/PNG、版本快照、日志、result.json）写入 `<WS>`，绝不写回 Skill 目录。
- 脚本不会自动替 Agent 理解论文或做科学判断；不会从位图反推数值、伪造曲线/图/引用；不会自动安装软件或伪称渲染成功。
- 已知局限（只支持顶层普通 run 文本编辑、位图替换、部分图表类型、不自动克隆模板示例页装饰、视觉审查为真实 reviewer 记录而非自动视觉模型、PDF 来源由 Agent 交回并记录等）详见 [`references/design-and-limits.md`](references/design-and-limits.md) 与 [`SKILL.md`](SKILL.md)。

## 设计文档

- [`references/plan-schema.md`](references/plan-schema.md)：新建/adopt/edit 计划完整 schema、每类 op 行为、错误/降级/证据规则。
- [`references/design-and-limits.md`](references/design-and-limits.md)：模块表、审计判定、事务边界、冒烟记录摘要与透明局限。
