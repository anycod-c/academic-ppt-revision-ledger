---
name: academic-ppt-revision-ledger
description: Evidence-traceable academic PPTX generation and controlled local revision. Use when asked to build an editable presentation from a real template and a paper/research materials, revise an existing deck only on specified pages/objects/paragraphs with version retention and rollback, or deliver an honest partial result when figures, underlying data, fonts, template slots or a renderer are missing. Produces deck.pptx, evidence_map.json, change_ledger.json, diff.json, result.json, version snapshots and audited real exports.
---

# Academic PPT｜Revision ledger + Honest degradation（v3.0.0）

统一主目标：**证据可追溯、模板约束下可编辑的学术汇报生成与受控局部修订**。  
本 Skill 不是提示词合集：`scripts/academic_ppt.py` 是实际运行的新建/编辑/回滚/导出审计工具；Agent 的职责是读真实材料、写带证据的 `plan.json`、真实渲染并逐页查看。

## 1. 适用与边界

适用：
- 按真实 `.pptx` 模板的母版/布局/占位符**新建整稿**（正文、原生图表、表格、图片、讲稿）。
- 对已有 `.pptx` 做**受控局部修订**：定位到具体页、对象（名称/id/占位符 idx）、段落下标；重写段落、精确替换短语、改表格单元、替换图片、改备注、插入/删除页；保留不可变快照并可回滚。
- 对缺图、仅位图无原始数据、来源冲突、模板槽位不足、页数受限、字体缺失、渲染器不可用等给出**真实部分交付或阻塞**。

不适用／不承诺：论文精读与综述、科研绘图算法、文字润色；脚本不会自动理解论文或替 Agent 做科学判断；技术通过不等于科学正确或审美合格；不安装软件、不联网、不发送邮件、不正式提交。

## 2. 必守原则

1. **只把真实文件当事实**：`case.json` 字段、材料、模板、起始稿以实际内容为准；不用错误领域标签补数据。
2. **先计划，后写盘**：Agent 读 `inspection/material_index.json` 与原始材料后写 `plan.json`。脚本不编造主张、数字、曲线或图注；没有来源/数据就标 `uncertain`、`missing`、`conflicting` 或写入 `uncertainties`。
3. **编辑是原子的**：一个 `edit` 计划的所有 op 全部成功才生成新版本；任何 op 校验/执行失败则整笔回滚，当前版本与快照不变。`edit` 的页号/段号/行号均指该笔事务的**不可变 base 版本**（从 1 开始），不是本笔中途变化后的编号。
4. **模板/母版不许被顺手改掉**：新建时母版、布局、主题 XML 从模板字节还原；编辑时未触达页、未触达备注及母版/布局/主题与 base 字节相同，并写入 diff 与账本。
5. **真实导出、真实查看**：只有实际存在且与当前版本/哈希绑定的 PDF、逐页预览和逐页视觉记录才算渲染核验；不要用文件存在或自述代替。编辑/回滚后旧 PDF 自动移到 `exports/history/` 并变为过期，必须重新导出再检查。
6. **诚实状态**：`success` 只在交付物存在且无阻塞项时；有可打开稿但仍有缺口/未核验项就是 `partial`。不要为了让退出码为 0 而删掉不确定性。

## 3. 运行前提

工作目录可为任意位置；下面 `<SKILL>` 指本 Skill 根目录，`<WS>` 指一次运行的输出工作区（自行创建，不要把运行产物放入 Skill 目录）。

- 推荐 Linux / Windows，Python 3.9+（目标 3.11 左右）。必装：`python-pptx`、`lxml`。本包在 Python 3.12.14、python-pptx 1.0.2、lxml 6.1.3 上冒烟。
- 建议同时有 `Pillow`（替换图片解码）、`pypdf`（PDF 页数/字体审计）；`python-docx`、`openpyxl` 仅在读取相应材料时需要。缺失的可选依赖只降低能力并写入警告，不伪称可用。
- 本地 PDF 导出尝试 `soffice`/`libreoffice`（环境变量 `SOFFICE`/`LIBREOFFICE_BIN`、PATH、系统常见安装位置）；预览位图尝试 `pdftoppm` 或 PyMuPDF。都没有时见第 6 节用 Harness 工具补足。
- 运行时始终设置 `PYTHONDONTWRITEBYTECODE=1`；入口脚本也会禁止写字节码，不依赖任何个人绝对路径。

自检：

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py doctor --out <WS>/doctor.json
```

缺必装库时按提示 `python -m pip install python-pptx lxml Pillow pypdf`（由运行环境决定是否可装；脚本绝不自行安装或假装安装成功）。

## 4. 标准工作流

### 0) 识别输入（只读）

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py inspect \
  --case <INPUT>/case.json --out <WS>/inspection
```

`inspect` 会实际打开模板/起始稿，输出 `inspection.json`（布局、占位符 idx/name/type、可克隆性、几何、已有页/文本/备注、主题字体、渲染器发现）和 `material_index.json`（M1… 源与按页/行/表行定位的文本块、位图警告）。

- 官方 `case.json` 字段未知：脚本会保守扫描路径型字符串，按字段键名猜 `template`/`deck`/材料；不确定时显式传 `--template`、`--deck`、`--material`。出现多个候选会拒绝猜测。
- 扫描 PDF/扫描页无文本、加密失败、缺 pypdf、CSV/图片等限制会写入 warnings；图片只当位图，绝不从像素反推数据。
- `inspect` 不写输入文件；`<WS>` 可先用独立目录，随后 build/adopt 使用**新的**最终输出目录。

### 1) 新建整稿：`build`

先按 `references/plan-schema.md` 写 `plan.json`（`mode:"new_from_template"`），再运行：

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py build \
  --case <INPUT>/case.json --plan <WORK>/plan.json --out <WS> [--template <PATH>] \
  [--label "..."] [--reason "..."]
```

实际行为：
- 打开真实模板，清空模板示例页，只按 `slides[].layout`（名称或 `layout_index`）调用其真实 layout 新建；通过 `fills` 填 `title/body/caption/subtitle/picture/chart/table/notes` 等占位符；会用 `placeholder_idx`/`placeholder_name`/语义 `slot` 解析，具体见 schema。
- 文本/标题/图注写进真实占位符，继承模板样式；空占位符从新页移除（layout 不动）。图片：优先 PicturePlaceholder；无对应占位符时有显式 `region`（英寸）可放在自由区域，否则记 `slot_not_found`。图表/表格用原生可编辑对象（`set_chart`/`set_table`），不贴图冒充。
- 每页应有 `notes`（或 `set_notes` fill）+ `claim_ids`，或显式 `evidence_exempt:true` 且给出 `exemption_reason`；缺讲稿/缺证据会阻塞成功。
- `constraints` 示例：`{"exact_slides":6,"max_slides":8,"min_slides":1,"required_roles":["title","method","result"],"on_overflow":"block"}`。`priority:"optional"` 的页可在超上限时被省略并记 `page_budget_omitted`；必需页超限默认 `block`（无交付）；只有显式 `"on_overflow":"degrade"` 才可截掉必需页并标 partial。精确页数不足默认 block；`"on_underflow":"degrade"` 才可少页交付并标 partial。绝不静默超页或补假页。
- 保存后脚本逐项写 `deck.pptx`、`versions/v0001/`（只读 deck + snapshot + diff + evidence map）、`evidence_map.json`、`diff.json`、`change_ledger.json`、`result.json`、`versions/index.json`、`logs/run.jsonl`。
- 运行期缺陷（缺图、槽位不存在、某页 layout 不存在、讲稿写失败）记入 `uncertainties[]` 与 `status_reasons[]`，状态为 `partial`；若一页都没建成为 `blocked`。参数/输入结构错误同样 `blocked` 并不生成假稿。

### 2) 已有起始稿：先 `adopt`，再 `edit`

**adopt**（把起始稿原字节保存为 `v0001`，不修改输入）：

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py adopt \
  --case <INPUT>/case.json --plan <WORK>/adopt_plan.json --out <WS> [--deck <START.pptx>]
```

`adopt_plan.json` 用 `mode:"adopt_existing"`，`slides` 必须与起始稿页数一致，只需要每页 `id/role/claim_ids/evidence_exempt/exemption_reason` 等元数据；`base_deck` 可写相对/绝对路径或由 `--deck`/case 扫描提供。已有稿缺备注、主张无证据等会如实 partial。

**edit**（对当前版本提交一笔原子修订）：

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py edit \
  --workspace <WS> --plan <WORK>/edit_plan.json [--label "..."] [--reason "..."]
```

`edit_plan.json`：`mode:"edit_existing"`，`edits` 为 op 列表；可用 op 与字段见 `references/plan-schema.md`。要点：
- `target` 用 `{"placeholder_idx": 0}`, `{"name":"Body 2"}`, `{"shape_id": 5}` 等（可组合且必须同时匹配）。`paragraph`/`cell.row`/`cell.col` 都是 1 起的下标。不确定对象名先用 `inspect` 或读旧版 `evidence_map.json`/解包查看。不要猜名称。
- `rewrite_paragraphs` 克隆原段落的 pPr/run 属性，保留段落层级/字体格式；`replace_text` 跨 run 精确替换第 N 次出现并保留各 run 样式；`set_notes` 改备注；`update_table_cell` 改原生表格单元；`replace_image` 保持图片框几何、按 `crop_mode`（默认 `cover`，可 `stretch`/`keep`）调整 `srcRect` 并替换真实媒体字节；`insert_slide_after`/`delete_slide` 做真实结构操作。
- **页寻址以 base 为准**：例：对 5 页 base 执行“第 3 页后插入一页 + 改第 4 页”，计划仍是 `insert_slide_after.after:3` 和 `slide:4`；成功后新页在第 4 位，被改的旧第 4 页在第 5 位。同一笔内不要写中间编号。
- 编辑页的证据/讲稿缺口通过 `claims`（新增或按 id 覆盖）、`claims_remove`、op 的 `claim_ids`（与原 claim 取并集）管理；要整体替换某页 claim 列表用顶层 `slide_claims:{"4":["C1","C3"]}`。新增/覆盖的 `sources` 可写相对本计划目录的路径。非 `supported` 状态自动生成对应不确定性；resolve 既有不确定性用 `uncertainties_resolve:["U1"]`，但必须真实补足依据，不能只删告警。
- 失败语义：例如第二个 op 的替换图不存在 → 第一个 op 也不落盘；`result.json` 仍是当前旧版交付，`last_attempt`、`logs/run.jsonl` 与 `change_ledger.json.failed_attempts` 记录失败种类/消息/`rolled_back:true`，CLI 退出 2，版本数不变。
- 成功时生成新 `vNNNN` 快照，旧快照只读保留；`diff.json` 由实际新旧字节计算（不是按计划自述）；编辑账本含每 op 结果、实际 changed pages、允许范围、未触达页、包级新增/删除/改动成员与 `style_parts_intact`。旧版导出被移到 `exports/history/`，必须重新导出核验。

### 3) 回滚 `rollback`

```bash
PYTHONDONTWRITEBYTECODE=1 python <SKILL>/scripts/academic_ppt.py rollback \
  --workspace <WS> --to v0001 --reason "用户要求退回..."
```

回滚不会删除或重写历史：它新建 `vNNNN`，其 `deck.pptx` 字节必须等于目标只读快照的哈希，并在账本写 `restored_from`、与旧当前版本的逐页 diff、证据变化。回滚后渲染证据按新版本失效，需要重新导出/复核。`--to` 未找到、快照哈希不符会拒绝并保持当前版本不变。

### 4) 真实导出与核验（关键，不能跳）

**路线 A（本地有 LibreOffice）**：

```bash
python <SKILL>/scripts/academic_ppt.py export --workspace <WS>
```

脚本真实调用 `soffice --headless --convert-to pdf`，成功才把 PDF 写入 `exports/deck.pdf` 并审计/栅格化；没有 renderer 时返回 `renderer_missing`、不创建 PDF、状态至多 partial。

**路线 B（Harness 提供 `document_convert` / `document_render` 或等价工具）**：脚本无法直接调用 Agent 工具，Agent 必须补足真实渲染再交回：
1. 取当前 `<WS>/deck.pptx`，用 `document_convert`（format=`pdf`）得到**真实** PDF 文件路径；把它（或可读取的副本）交给脚本：
   ```bash
   python <SKILL>/scripts/academic_ppt.py ingest-export --workspace <WS> \
     --pdf <REAL_EXPORTED.pdf> --tool document_convert --note "Harness office export"
   ```
   `ingest-export` 复制为 `exports/deck.pdf`、记录 SHA-256 与当前版本、用 pypdf 查页数/字体嵌入、用 `pdftoppm`（或 PyMuPDF）把**每一页**栅格到 `exports/previews/slide-NNN.png`。若环境没有栅格器，可用 `document_render` 逐页查看后自行保存真实 PNG/JPEG，再用 `--previews <DIR>` 导入（按文件名里最后一个数字排序）；不给预览且无法栅格化 → 如实 partial（`previews_missing_or_incomplete`）。
2. **逐页打开真实预览检查**：文字溢出、重叠、裁切、图注/编号、字体替换、占位符残留、页面是否可读。发现问题就回 `edit`/重建重新导出，不要口头说“已检查”。`document_render` 查看后如未保存图片文件，仍需要把真实预览文件放入 `--previews`，否则不能算完整渲染核验。
3. 写真实逐页记录 `<WORK>/review.json`（不要伪造）：
   ```json
   {"version_id":"v0001","pdf_sha256":"<取自 result.json render.pdf.sha256>","reviewer":"实际查看者","reviewed_at":"2026-12-27T22:03:00Z","pages":[{"page":1,"verdict":"ok","notes":"实际看到了什么，例如标题/正文无裁切"},{"page":2,"verdict":"ok","notes":"..."}]}
   ```
   使用 `record-review --workspace <WS> --review <WORK>/review.json`。页数/版本/PDF 哈希必须匹配当前 `render`，每页必须如实写 `notes`。任何页 `verdict:"issue"` 会保留为阻塞直到修复后重导。记录的证据只是审查者观察，不是自动视觉判定。
4. 最后 `audit --workspace <WS>`。重开并复算：当前 deck 哈希、所有历史版本哈希、证据顺序、讲稿存在、账本/版本/证据变更条数、历史编辑样式完整性、渲染/预览/审查绑定。审计文件 `audit.json` 与更新后的 `result.json` 才是最终交付依据。

其他导出注意：PDF 页数必须等于当前页数；pypdf 检出的未嵌入字体、疑似字体替换（声明的主题/显式字体在 PDF 字体名中均未出现）、解析错误都会阻塞 success。字体检测是尽力而为：只有当本机 `fc-list`/Windows 字体注册表可用且明确缺少声明字体时才记 `missing_font`；无法枚举只写 `probe_available:false` 的 advisory，不武断说缺。实际溢出/美学仍需逐页看预览。

### 5) 交付前检查

```bash
python <SKILL>/scripts/academic_ppt.py audit --workspace <WS>
```

把 `<WS>/result.json` 作为主结果。若真实 `case.json` 有 `output_contract`：
- 顶层 `case_id` 已从 case 的 `case_id`/`caseId`/`id` 带入（没有则 `null`，不编造）。
- `contract.requested` 保留原契约；脚本通用识别列表或 `required`/`required_fields`/`fields`/JSON-Schema 风格 `properties.*.required:true` 的字段名，对照 `result.json` 顶层键；缺的写 `contract.missing_fields` 并成为阻塞（partial）直到补齐。
- 缺字段由 Agent 按真实契约补到 `result.json` **顶层**；脚本重新 `audit` 时会保留这些未知附加字段。不要删掉脚本管理的字段或伪造值；契约形状无法解释时，由 Agent 人工映射并在回复中说明。

## 5. 状态机与退出码

| `result.json.status` | 含义 | CLI 退出码 |
|---|---|---|
| `success` | 有可打开的当前 `deck.pptx`；所有计划/运行期阻塞项为空；证据/讲稿覆盖通过；当前版本的**真实 PDF、逐页预览、逐页视觉记录**齐备且哈希绑定；PDF 页数一致、无审计错误/字体阻塞；`output_contract` 所需顶层字段齐全 | 0 |
| `partial` | 有可打开的真实稿，但至少一个阻塞项：材料/数据缺口、声明不确定/遗漏、页数降级、运行期缺图/槽位、claims 非 supported、缺/过期导出、缺预览、缺视觉记录或审查有 issue、PDF 审计/字体告警、缺契约字段、审计发现等。`next_actions` 给可操作处置 | 3 |
| `blocked` | 无法产生合格新稿或操作前置条件不满足：模板/起始稿缺失或不可读、计划结构错、必需页数超限/不足且未允许降级、无 layout 可建页等。不写假稿；首次失败时 `result.json` 仍写出并说明原因 | 2 |
| `failed` | 执行错误/构建异常等；无新交付，或（在 edit/rollback 中）当前旧版本保持不变，失败写入 `last_attempt`/日志/账本 `failed_attempts`，并标 `rolled_back:true` | 2 |

`blocked` 与 `failed` 都退出 2，但性质不同：前者是已知输入/约束/能力缺口，后者是执行/后置条件失败。`result.json.status_reasons[].code` 给出机器可读原因。`audit --workspace` 会按当前真实文件重算并更新状态；手动在 `result.json` 顶层补契约字段不会丢，但不要手改状态/撤销告警来冒充通过。

## 6. 异常与诚实降级分类（必须识别并说明）

- **缺图/缺材料**：`missing_figure` / `missing_material`。新建时该 fill 记 blocked、不插占位图/不画替代曲线，其余内容仍可 partial；编辑时为整笔失败回滚，旧稿保持完整。
- **仅位图无数据**：`bitmap_only_no_data`。可以原样插图或说明趋势，但不得从像素反推精确数值/伪造曲线；在计划 `uncertainties` 显式写 `kind`、`message`、`disposition`、`blocks_success:true`，图注/讲稿也要声明。脚本对图片只记录尺寸/像素哈希、`inspectable:false`。
- **来源冲突**：claim `status:"conflicting"` + 并列各来源证据（可带各自 locator/quote）；自动生成 `claim_conflicting` 阻塞，文字写“不裁决/待一手来源”，不要挑一个当确定事实。`uncertain`/`missing` 同理，分别 `claim_uncertain`/`claim_missing`。
- **模板槽位不足/布局缺失**：`slot_not_found`/`slot_not_text`/`slot_ambiguous`/`layout_not_found`。读 `inspection.json` 换可用 `placeholder_idx`；图/表/图可以在计划中给显式 `region`（单位英寸，写入账本 `inserted_by`），或标 partial；不得覆盖母版/随手改 layout。
- **页数上限/精确页数**：`page_budget_omitted`/`page_budget_underflow`/`required_role_missing`。可选页可省（记 omissions + partial）；必需页超限/不足默认 blocked；只有显式 `degrade` 允许缺口交付并保持 partial。
- **缺字体**：本机可证实缺失 → `missing_font` 阻塞；字体枚举不可用 → advisory；真实 PDF 字体未嵌入/疑似替换 → `font_not_embedded`/`font_substitution_suspected` 阻塞。不要改字体配置冒充保留模板。
- **渲染器/栅格器缺失**：`renderer_missing` 时 `export` 不写假 PDF，状态 partial；提示走 Harness 工具桥或请用户提供真实 PDF/预览。没有真实导出的完整稿仍是 partial。
- **证据缺口**：`claim_without_evidence`、`direct_quote_unverified`、`evidence_locator_missing`、`evidence_exemption_missing/reason_missing`、`claim_reference_missing`。引语核验是对本地索引文本做空白归一后的精确子串匹配；PDF 抽取/可选解析限制可致 `quote_not_found`，此时核对原文/改为有定位的转述或标不确定，不能删掉告警当通过。
- **输出契约/审计失败**：`output_contract_gap`、`audit_*`、`export_*` 等；按 `next_actions` 修正后重跑 `audit`。

## 7. 关键交付字段（`result.json`）

`schema`、`skill{name,version}`、`generated_at`、`case_id`、`status`、`status_reasons[]`、`request`、`inputs[]`（路径/角色/大小/SHA-256）、`outputs{deck{path,version_id,sha256,bytes,editable,slide_count}, evidence_map, change_ledger, diff, audit, versions_index, exports{pdf,previews_dir,visual_review,status}}`、`slide_plan[]`（页号/uid/id/role/title/layout/claims/notes_present/uncertainty_ids）、`evidence_map{slides,claims,sources}`、`claims`、`sources`、`change_ledger` 摘要、`uncertainties[]`、`omissions[]`、`advisories[]`、`render{pdf,pdf_audit,previews,visual_review,last_attempt,verified,status}`、`versions[]`、`checks`、`contract`、`next_actions[]`、`limitations[]`、`last_attempt`。  
`evidence_map.json` 每页给出 `claim_ids`、每条主张的 `text/status/evidence[]`（`source/locator/quote/kind/note/source_path/source_sha256/verification`）；有文件定位、来源哈希与核实结果。`change_ledger.json` 含 `revisions[]`（版本、父版本、kind、原因、ops 真实结果、实际 diff 摘要、哈希、样式完整性）、`evidence_changes[]`（新增/删除/修改主张、证据变化、新增/解决不确定性）、`failed_attempts[]`。`diff.json` 来自实际包字节：added/modified/removed/unchanged/moved 页、每页 title/text paragraphs（1 起段号）/notes/image hash+crop/table cells/chart hash 变化、包级 changed/added/removed 成员与样式完整性。  
所有路径在 `result.json` 里是相对工作区或记录时的输入路径；不要把本机临时绝对路径写进 Skill。版本快照与工作区属于运行产物，**不要**放入候选 Skill 文本包。

## 8. 参考文件与示例

- `references/plan-schema.md` — 新建/adopt/edit 计划全字段、fill/edit op 明细、约束与证据语义；写计划前必读。
- `references/design-and-limits.md` — 架构/模块、事务边界、审计判定、已知局限与移植注意。
- `examples/minimal-plan.json`、`examples/README.md` — **示意示例，不是正式案例/实测输出**：展示最小输入与调用形状，输出仅作字段说明。

遇到重大歧义时采取保守假设并记录在计划的 `reason`/`uncertainties` 与回复中：没有材料不补事实；不能验证的字号/字体/视觉问题保持 partial；不覆盖已有工作区（build/adopt 拒绝已有 `workspace.json` 的目录，请新建工作区）。
