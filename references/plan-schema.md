# plan.json 契约（academic-ppt.plan/1）

所有计划都是 UTF-8 JSON；脚本运行 `validate-plan` 做静态检查，运行时再验证真实 layout/占位符/对象/文件。任何 ID 为字符串。没有说明的额外字段不会被当作事实依据；请在 `reason`/`uncertainties` 记录决策。

## 1. 新建：`mode:"new_from_template"`

```json
{
  "schema": "academic-ppt.plan/1", "mode": "new_from_template",
  "plan_id": "...", "title": "...", "template": "相对本计划目录/template.pptx",
  "label": "账本显示名", "reason": "为什么这样规划",
  "constraints": {"exact_slides": 6, "max_slides": 8, "min_slides": 1,
                  "required_roles": ["title","question","method","result","limitation"],
                  "on_overflow": "block", "on_underflow": "block"},
  "sources": [{"id":"S1","path":"相对本计划/材料目录/paper.pdf","kind":"paper","locator":"可选的源总体说明"}],
  "claims": [{"id":"C1","status":"supported","text":"该页主张",
              "evidence":[{"source":"S1","locator":"p.3 §2.1 / Table 1 / L12-L18","quote":"可核验原文","kind":"direct","note":"可选"}]}],
  "uncertainties": [{"id":"U1","kind":"bitmap_only_no_data","severity":"blocking","blocks_success":true,
                     "message":"...","disposition":"...","slide_uid":"s4","evidence":[{"source":"S2","locator":"整幅位图"}]}],
  "omissions": [{"what":"主动省略的内容","reason":"为何省略，不得静默"}],
  "slides": [ /* 见下，按页序 */ ]
}
```

- `template` 可被 `build --template` 或 case 资产发现覆盖；相对路径依次相对 plan 目录、case 目录、输出工作区、当前目录和已记录 bases 解析；找不到不算成功。
- `slides[].id` 可省略（自动 `s1`…），但编辑后要跨版本追踪时建议显式。每页：`id, role, layout`（layout 名，精确不区分大小写）或 `layout_index`（0 起，来自 `inspection.template.layouts[].index`）；`priority` 可为 `"optional"`（默认必需）；`title` 仅用于账本可读名（实际页面标题来自 title 占位符文本），`claim_ids:[]`，`evidence_exempt:true` 时必须带非空 `exemption_reason`；`notes`（讲稿字符串）；`fills[]`。`role` 必须非空，`required_roles` 按它匹配（不分大小写）。
- `constraints.exact_slides/max_slides/min_slides` 为非负整数。`cap = min(exact_slides,max_slides)`（若给出）。页数超 cap：先丢 `priority:"optional"` 页并记 `page_budget_omitted` + omission（状态 partial）；若必需页仍超 cap，`on_overflow:"block"`（默认）→ blocked 无交付；仅 `"degrade"` 才从后往前丢必需页并记 partial。最终页数不足 min 或 ≠ exact：默认 blocked；`on_underflow:"degrade"` 才少页交付记 `page_budget_underflow` + partial。不得静默改约束或补造页。`required_roles` 缺失 → `required_role_missing` 阻塞（有稿时 partial）。
- `claims[].status`：`supported`（必须有≥1条带 locator 的 evidence）、`uncertain`、`missing`、`conflicting`。后三者自动产生 `claim_<status>` 阻塞性 uncertainty（`auto_claim` 标记），文本中要保留不确定性，不能当作确定事实。`evidence[]`：`source`（必须在 sources 中）、`locator`（具体到页/节/段/图/表/行/时间码，非空）、`quote`（可选；直接引语应逐字摘录）、`kind`：`direct`（直接引语/直接事实，默认 `paraphrase`）、`paraphrase`、`derived`、`note`。`direct` 且有 quote 但无法在本地材料索引中定位 → `direct_quote_unverified`；有 locator 无 quote 的 direct 可接受但引用前请核对原文；无 locator → `evidence_locator_missing`。没有 evidence 的 supported → `claim_without_evidence`。`uncertainty` 可写说明。
- `sources[].path` 会在 build/adopt 时纳入材料索引（存在且非 .pptx 时），即使它不在 case 素材扫描里。材料索引来源 id 为 `M1…`，与计划 `S*` 独立；`evidence.source` 用计划的源 id，构建后的 evidence map 会附解析后的 `source_path/source_sha256/material_id`。若路径不存在 `input_exists:false`，引语不能核验。
- `uncertainties[]`：`id` 必需且唯一；`kind` 建议用：`missing_figure, missing_material, bitmap_only_no_data, source_conflict, template_capacity, page_budget, missing_font, missing_renderer, missing_source, claim_conflict, other`。`severity`: `info|warning|blocking`（默认 warning）；`blocks_success:true` 或 severity 为 blocking/error/fatal → `declared_uncertainty` 阻塞；`slide_uid`（新页 id）或 `slide_uids` 关联页；`message`、`disposition` 说明影响与可操作处置。仅 warning/info 仍保留在 result，但不阻塞 success。
- `omissions[]`：声明省略即写 `declared_omission` 阻塞（partial）；每项 `what/reason`（可选 `source`/`slide_id`）。不要用省略掩盖材料缺口。
- 缺讲稿（无 `notes`/空 notes）→ `notes_missing` 阻塞并自动生成 uncertainty。建议每页写讲稿。
- 验证整稿：无 blocking issue 且渲染核验通过才 success；缺图/槽位失败是真实部分交付，不会伪造。

### fills 通用寻址

- `placeholder_idx`：整数，来自 `inspection.template.layouts[].placeholders[].idx`；或 `placeholder_name`：与 layout 克隆到 slide 的占位符同名（精确）；或 `slot`：语义别名/占位符名。别名：`title`→TITLE/CENTER_TITLE；`subtitle`→SUBTITLE；`body|content|text|bullets`→未用的 BODY/OBJECT/TEXT 中第一个；`caption`→未用 BODY 中带 caption/图注/说明者优先、否则最后一个；`picture|image|figure`→可 `insert_picture` 的 PICTURE；`chart`→CHART 占位符；`table`→TABLE 占位符。也可写实际占位符名精确匹配；中文别名 标题/副标题/正文/要点/图注/图片/图像/图/表格/图表。显式给定 idx/name 但不存在 → 报错（不会落到别的对象）；语义 alias 无匹配时，图/表/图仍可用显式 region。
- `set_text` 可用 `text`（含 `\n` 分段）或 `paragraphs:[...]`；不能用同一占位符重复填两次（`slot_already_filled` 类错误由占位符解析失败呈现）。新占位符文本从空开始，使用 layout 样式继承；**未填的 cloneable 占位符移出该页**（不会删除 layout/master）。
- `region`（仅 set_picture/set_chart/set_table）：`{"left":0.65,"top":1.55,"width":5.5,"height":4.5}` 或 `[l,t,w,h]`，单位英寸，相对幻灯片左上；显式自由区域不算模板槽位，但真实可编辑并在 op 记录 `inserted_by:"explicit_region"`。图文类 fill 命中非原生可插入的占位符时，可用其几何作为落位并移除该占位符（`placeholder_geometry_fallback`），账本可见。
- `set_picture`：`path`（相对 plan/case/输出/current 等动态解析）、可选 `alt_text`。缺文件 → `missing_figure`；解码/插入失败 → `invalid_image`；不存在槽位且无 region → `slot_not_found`。不生成占位图。
- `set_table`：`rows:[[...],...]`（矩形自动补齐空串）、`col_widths`（英寸数组，可选）、`row_heights`、`font_size_pt`（可选，点数，应用于所有 run）。插入原生可编辑表格（模板 TABLE 占位符原生插入，否则 region 或占位符几何 fallback）。值保持计划给的字符串；不从位图取数。
- `set_chart`：`chart_type` ∈ `column, column_clustered, column_stacked, bar, bar_clustered, bar_stacked, line(=line_markers), line_markers, line_plain, pie, doughnut, area, area_stacked`；`categories:[...]`；`series:[{"name":"...","values":[数字...]},...]`，每列长度=类别数、有限数值（bool/NaN/Inf 拒绝），pie/doughnut 只允许一列；可选 `title`、`legend`（默认多列 true 单列 false）、`data_labels:true`。生成原生可编辑图表，可原生于 CHART 占位符，否则需 region 或几何 fallback；不存在时 `slot_not_found`。所有 series 原值保存在 op 记录/账本。
- `set_notes`：fill 内 `text` 设定该页讲稿；同页同时有顶层 `notes` 时顶层最终生效。
- 不支持 op 名 → 静态校验错误；其他填充失败在 build 中记录 blocked op + runtime uncertainty，状态 partial。

## 2. 采纳既有稿：`mode:"adopt_existing"`

```json
{"schema":"academic-ppt.plan/1","mode":"adopt_existing","base_deck":"base_deck.pptx",
 "label":"...", "reason":"...", "sources":[...], "claims":[...], "uncertainties":[...], "omissions":[...],
 "slides":[{"id":"s1","role":"title","evidence_exempt":true,"exemption_reason":"..."},
           {"id":"s2","role":"method","claim_ids":["C2"]}]}
```

`base_deck` 可被 `adopt --deck` 或 case 发现覆盖；`slides` 条数必须与实际起始稿页数一致，按顺序映射为 uid `s1…`。只采纳为不可变 v0001，不会改起始稿或其字节。原稿缺 notes → `notes_missing` uncertainty/issue；证据/claims 规则同新建。没有 template 也可 adopt。

## 3. 局部编辑：`mode:"edit_existing"`

```json
{"schema":"academic-ppt.plan/1","mode":"edit_existing","label":"...","reason":"...",
 "claims":[ /* 新增或按 id 覆盖 */ ], "claims_remove":["C?"],
 "sources":[ /* 新增或按 id 覆盖，路径相对本计划目录 */ ],
 "uncertainties":[ /* 新增，id 不得与现存重复 */ ], "uncertainties_resolve":["RV001"],
 "omissions":[ /* 新增声明省略 */ ],
 "slide_claims":{"4":["C1","C3"]},
 "edits":[
   {"id":"E1","op":"rewrite_paragraphs","slide":4,"target":{"placeholder_idx":0},"paragraphs":["..."],"claim_ids":["C1"],"reason":"..."},
   {"id":"E2","op":"rewrite_paragraphs","slide":4,"target":{"placeholder_idx":2,"paragraph":2},"paragraphs":["仅一段"]},
   {"id":"E3","op":"replace_text","slide":5,"target":{"placeholder_idx":1,"paragraph":3},"find":"旧短语","replace":"新短语","occurrence":1},
   {"id":"E4","op":"update_table_cell","slide":6,"target":{"name":"Table 4"},"cell":{"row":2,"col":2},"text":"新值"},
   {"id":"E5","op":"set_notes","slide":4,"text":"新讲稿（或 paragraphs:[]）"},
   {"id":"E6","op":"replace_image","slide":4,"target":{"placeholder_idx":1},"path":"materials/new_figure.png","crop_mode":"cover","alt_text":"..."},
   {"id":"E7","op":"insert_slide_after","after":3,"slide":{ /* 与新建 slide 相同：id,layout,role,claim_ids,fills,notes,evidence_exempt... */ }},
   {"id":"E8","op":"delete_slide","slide":7}
 ]}
```

- 全部 `edits` 的 `slide` / `after` 与 `slide_claims` 键均指**本笔 base 版本**页号（1 起）。`insert_slide_after.after`: 0=插到最前，N=末尾；同一 anchor 多页按计划顺序。不得同时编辑/在已删除 anchor 后插入已删除页：静态校验拒绝。`slide_claims` 键是 base 页号的字符串，不能指向被删页；设置即整体替换该页 claim 列表。op 的 `claim_ids` 若非空则与旧 claim ids 取并集。插页的 claim ids 来自 `slide.claim_ids`；其 `id` 是版本内稳定 UID，不可与 base uid 或另一个插页重复（省略时生成 `ins:<op id>`）。编辑后最终所有引用 claim 必须在注册表中（`claims_remove` 后仍被引用 → 编辑被拒，无版本）。
- `target`：`name`（或 `shape`）、`shape_id`（或 `id`）、`placeholder_idx` 任意组合，全部匹配且只能匹配一个顶层对象（sp/pic/graphicFrame/grpSp/cxnSp）；找不到 `shape_not_found`，多个 `shape_ambiguous`。`paragraph` 是对应目标的 1 起段落下标；仅在目标段重写时必须给 `paragraphs` 长度 1；给整个 shape 可给多段（超出旧段数时克隆最后一段的 pPr/run 属性，保留列表/字体；超链接点击属性被移除以免陈旧链接）。`replace_text` 对选定段落（或整个 shape 的所有段落按文档顺序）的 `a:r/a:t` 拼接文本精确查找（区分大小写/全半角/空格），只替换第 occurrence 次；跨 run 时新文本写入首次覆盖的 run，其他 run 样式保留。找不到 `text_not_found`。只作用于普通 run，不含图形 SmartArt/域文本/OLE 等。
- `update_table_cell`：目标必须是 graphicFrame 表格；`cell.row/col` 1 起；`text` 可含 `\n` 多段；保留 cell 的段落/run 属性；拒绝合并延续格 `cell_merged`、越界 `cell_out_of_range`、非表格 `target_not_table`。整张表的增删行列没有封装，请改用新建/其他对象操作（不要手改母版）。
- `replace_image`：目标是 `p:pic`；输入必须可解码为 PNG/JPEG/GIF/BMP/TIFF/WEBP（Pillow）；缺文件 `missing_figure`，坏图 `invalid_image`；**形状框几何不变**，默认 `crop_mode:"cover"` 以 `a:srcRect` 居中裁剪避免拉伸；`stretch` 去掉裁剪，`keep` 保留原裁剪（换比例图可能变形/裁切，由 Agent 看真实预览决定）。新建媒体 part `ppt/media/ledger_<sha12>.<ext>`，更新该图片 r:embed 关系及必要 Content_Types；旧媒体可能不再被引用，由包保存移除。`alt_text` 可更新 cNvPr descr。只支持位图，不支持 SVG/EMF 替换。
- `insert_slide_after.slide` 必须给 `layout`/`layout_index` 与 `fills`；填法同新建（相同 slot/picture/chart/table/notes/cleanup 规则）。缺图/槽位/布局等任何填充失败 → 整个事务 `EditFailure`，无新版本。新页无讲稿不会回滚，但生成阻塞性问题 `notes_missing` → partial。新增页的 `evidence_exempt/reason`、`claim_ids` 由该 slide 给出。`delete_slide` 实际从 sldIdLst 和关系中移除页；保留其余页顺序、原页身份/UID。
- 样式保护：`ppt/slideMasters/*, ppt/slideLayouts/*, ppt/theme/*, ppt/notesMasters/*` 既有 XML 字节从 base 强制还原；所有未被本笔触及的 base 页及其 rels/notes 原始字节从 base 还原；新增/删除只允许修改 `presentation.xml(.rels)`、`[Content_Types].xml`、新增 notes master/theme 等必要簿记。保存后用 python-pptx 重开验证页数；diff 再校验实际修改页 ⊆ 本笔触及页/插入页、删除页 ∈ 删除集合、样式完整，否则拒绝提交（rolled back）。`notes` 内容：已有 notes 直接改 notes body TXT 保留格式；缺失 notes 时用 python-pptx 创建 notesMaster/notes slide（其新 part 留用；旧母版仍字节保留）。
- 事务失败：任何 op/保护/后置失败整笔不落盘；`result.json` 仍描述当前版本（旧版），最新失败在 `workspace.json.last_attempt`、`logs/run.jsonl`、`change_ledger.json.failed_attempts[]`；CLI 退出 2。需要独立改动请分成独立 plan，不要依赖半成功。
- 成功后自动：版本+1，旧 `render` 记录/ PDF / 预览/ visual review 移到 `exports/history/<oldversion>-*` 并清空当前 render（`export_missing_or_stale` → partial），写新快照、diff、账本/证据变化、result。必须重新 render → review → audit。

## 4. 证据变化如何记账

`change_ledger.json.evidence_changes[]` 与每个修订 1:1：`claims_added`、`claims_removed`、`claims_changed[]`（文本/状态/证据或证据定位变化）、`evidence_changed_claims[]`、`uncertainties_added[]`、`uncertainties_resolved_or_removed[]`、`slide_claim_links[]`（各页最终 claim ids）。`claims` 文本/状态变化即使页面未改也记入；`claim_ids` union 或 `slide_claims` override 的结果以实际 evidence_map 为准。回滚也记录“恢复的证据 vs 被回滚版本的证据”变化，同时保留旧版本快照可复核。
