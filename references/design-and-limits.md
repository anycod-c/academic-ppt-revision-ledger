# 设计、运行记录与已知局限（v3.0.0）

## 1. 独特假设与实现

**Revision-ledger + Honest degradation**：把学术幻灯片任务统一为“带证据的主张 → 模板槽位 → 可编辑原生对象 → 真实导出/视觉审查 → 审计交付”。  
- **新建整稿**不是改现有稿：`builder.py` 用模板真实 layouts/placeholders 真实建页；文本继承 layout 样式，图片/图表/表格为原生或真实媒体；模板 master/layout/theme XML 在保存后从模板字节还原并做 diff/哈希。
- **受控局部修订**不是重排/重写全稿：`editor.py` 对 OOXML 段落/run/表格单元/备注/图片/SlideIdLst 做最小修改；未被本笔触及的 base 页、其备注、母版/布局/主题原始字节强制保留；提交前用实际新旧包重开、diff、边界断言验证，再落不可变快照。
- **版本可回退**：版本为只读 `versions/vNNNN/deck.pptx`（写入后 chmod 0o444），每个有 snapshot/metadata/diff/evidence_map。回滚只追加新版本，复制目标字节并核对 SHA-256，不删除历史。
- **双账本**：revision ledger 记录每次 build/adopt/edit/rollback 的 ops 输入→实际结果、实际 changed/untouched/added/removed 页、包成员变化、样式完整性、哈希/路径/时间；evidence ledger 记录 claims/证据/uncertainty/逐页 claim 链接变化。`diff.json` 与账本分离，diff 从实际字节算，不信计划自述。
- **诚实状态机**：`success / partial / blocked / failed`，exit `0 / 3 / 2 / 2`；首次失败也写 result，但编辑/回滚失败保持旧当前版本；`next_actions` 可操作。渲染核验需要当前版本的 real PDF + 每页预览 + 每页 reviewer 记录，缺一即 partial。回滚/编辑后旧 PDF 变 history，不允许过期导出冒充当前。
- **可移植发现**：不写死本机路径。Python/模板/来源/替换图按 CLI/plan/case 目录/工作区/当前目录动态解析；soffice、pdftoppm、字体枚举按 env、PATH、系统常见位置发现；缺可选依赖/渲染器只降能力并披露，不自动安装。

## 2. 文本资源清单（全部为 UTF-8 文本）

| 相对路径 | 作用 |
|---|---|
| `SKILL.md` | 可安装触发入口：适用场景、硬原则、操作/渲染/审计流程、状态机、异常分类、结果字段 |
| `README.md` | 提交者/维护者快速索引、版本依赖、复跑提示与局限摘要 |
| `references/plan-schema.md` | plan/build/adopt/edit 全字段、槽位/fills/ops、约束、claim/evidence/uncertainty/事务语义 |
| `references/design-and-limits.md` | 本文件：设计、模块、审计规则、已知局限 |
| `examples/README.md`, `examples/minimal-plan.json` | 明确标为**示意**的最小输入/调用/输出说明，不是正式案例/预生成答案 |
| `scripts/academic_ppt.py` | 唯一入口；设 `PYTHONDONTWRITEBYTECODE`，不写 `__pycache__` |
| `scripts/ppt_skill/common.py` | SHA-256/原子写/JSONL/ZIP 防穿越/关系与 XML 导航 |
| `scripts/ppt_skill/inspect_materials.py` | doctor、case 资产保守发现、真实 PPTX/layout/placeholder/shape 巡检、MD/CSV/PDF/DOCX/XLSX/JSON/图片材料索引 |
| `scripts/ppt_skill/builder.py` | 模板真实 layout 新建、占位符语义解析、原生图表/表格/图片/备注、模板样式还原 |
| `scripts/ppt_skill/editor.py` | 原子 OOXML 局部编辑、run/段落样式克隆、跨 run 精确替换、原生表单元、图片媒体+srcRect、插入/删除页、边界保护 |
| `scripts/ppt_skill/diffing.py` | 实际包字节的逐页（title/text/notes/image/crop/table/chart）+ 包级（成员/样式）diff |
| `scripts/ppt_skill/rendering.py` | soffice 本地真实导出尝试（不安装）、pdftoppm/PyMuPDF 栅格化、pypdf 页数/字体嵌入审计、字体枚举探测 |
| `scripts/ppt_skill/workflow.py` | 状态/版本/双账本、build/adopt/edit/rollback、外部导出接入、review/audit、result 与契约/退出码 |
| `scripts/ppt_skill/cli.py` | argparse 子命令与摘要输出/退出码 |
| `requirements.txt` | 版本/依赖提示（不执行安装） |

没有随包二进制模板、PPTX/PDF/PNG 产物、凭证、API Key、正式案例答案或本地实测输出；冒烟均在 Skill 目录外私有工作区。

## 3. 审计/状态判定（`audit` 与 `persist_result`）

`success` 需同时：
1. 当前版本存在且 `deck.pptx` SHA-256 == 当前版本快照记录；所有历史版本 deck 与 snapshot 哈希仍匹配；全部版本快照仍在；当前包可用 python-pptx 重开且页数/UID 顺序与注册表一致；历史 edit diff 的样式完整性都为 true。
2. `delivery_issues` 与自动不确定性的 blocking 项为空：计划声明 blocking uncertainty/omission、claim 非 supported、supported 无证据/无 locator、direct quote 未在索引中定位、缺讲稿、运行期 fill/layout 失败、页数降级等。
3. 证据图一致：每页要么 `claim_ids` 指向已定义 claims，要么显式 `evidence_exempt` + `exemption_reason`；evidence_map 的 UID 顺序、notes_present 与实际重开一致；无 coverage gap；supported claims 有 evidence。
4. 账本 `revisions` 数 == 版本数；证据变化条数与修订数一致（若存在）；最后修订版本 == 当前；当前检查到渲染证据绑定。
5. 当前 render：PDF 文件存在且 SHA == 记录；pypdf 审计无 errors；页数 == 当前页数；无 `fonts_all_embedded:false`、无 `font_substitution_suspected`；每页真实预览文件存在且哈希匹配；visual review 的 version_id/pdf_sha256 匹配当前、覆盖每页 1..N、每页 `verdict:"ok"`；`output_contract` 通用识别的必需顶层字段都在 result 中。

仅技术+声明+审查记录通过，不证明科学正确或设计优秀。本机字体探针若不可用只 advisory（unknown），不会伪称缺字体或已检查；本机确定缺失声明字体会生成 `missing_font` 阻塞。PDF 字体名对比为启发式：声明字体集合与 PDF BaseFont 去子集前缀/非字母数字后互相包含即视为看到。

## 4. 工作区布局（运行产物，不在候选包内）

```
<WS>/
  deck.pptx  result.json  evidence_map.json  change_ledger.json  diff.json  audit.json
  workspace.json  versions/index.json
  inspection/{inspection.json,material_index.json}  doctor.json?(若指定)
  versions/v0001/{deck.pptx,snapshot.json,evidence_map.json,diff.json} ...
  exports/deck.pdf  exports/pdf_audit.json  exports/visual_review.json
  exports/previews/slide-001.png ...   exports/history/<oldversion>-*
  logs/run.jsonl
```

`workspace.json` 只存相对/路径/hash/状态，不存大材料正文；运行时内存里的材料索引/证据缓存不写入 state。`versions/*/deck.pptx` 只读；回滚读目标复制到新版本，不覆盖旧快照。`change_ledger.json.failed_attempts[]` 保留被回滚/被拒绝的尝试。

## 5. 本地真实冒烟（私有无产物进入候选包）

环境：Windows，Python 3.12.14；python-pptx 1.0.2；lxml 6.1.3；Pillow 12.3.0；pypdf 6.21.4；本机 PATH `pdftoppm` 可用；PATH/常见位置无 `soffice`（`doctor` 真实报 soffice unavailable）。有 `document_convert` 时由 Agent 真实转换当前 `deck.pptx` 为 PDF，6 页、161340 bytes，然后 `ingest-export` 复制/绑定/栅格化 6 张预览并审计字体（pypdf 报告页数 6 匹配、字体均嵌入、无替换嫌疑）。逐页看过 6 张真实 1100×825 PNG 后用 `record-review` 记录逐页所见，`audit` 得到 success/exit 0。

其他实际冒烟：
- 真模板新建 6 页（Title/Title and Content/Picture with Caption/Title Only）：build exit 3（仅 export_missing）；证据定位 quote 命中；原生可编辑图表/表格存在；模板母版/布局/主题 intact；导入真实导出→缺视觉审查 exit 3→record-review/audit→success exit 0。
- 起始稿 adopt exit 3（无导出）；一笔 edit（改结果标题/图注/备注、替换图片、方法后插结果页、局限页短语替换）exit 3；diff 实际 added=1（新第 4 页），modified=2（旧第 4→新第 5、旧第 5→新第 6），unchanged=3（第 1–3 页），`style_parts_intact:true`；证据变化账本记录 C3 新增/绑定新页、C4 局限页仍保留、新页 notes_present。rollback 到 v0001：新版本 SHA 精确等于 v0001，exit 3（无当前导出）。故意缺失替换图的 edit：exit 2，`last_attempt.kind=missing_figure`，账本 `rolled_back:true`，当前版本/hash 未变。
- 降级 build：页数上限 4 丢弃 optional 附录页（`page_budget_omitted`）；缺原始图（`missing_figure`）不插假图；位图 synthetic 原图可用但声明 `bitmap_only_no_data`；冲突来源 claim `conflicting` 自动阻塞；build exit 3 + 4 页真实稿；`export` exit 3 且 `renderer_last_attempt.kind=renderer_missing`，无假 PDF。
（以上为 builder-v3 本地合成冒烟，不是官方固定案例结果/评分；未提交正式平台。候选包内没有这些产物。）

## 6. 已知局限（请对评审透明）

1. **内容理解在 Agent**：脚本从不自动从 PDF 提取结论写页；需要 Agent 阅读原文、取舍、写证据/主张。错误的理解/编造会被证据审计部分抓到，但语义正确性需人/评审。
2. **文本编辑范围**：只支持顶层 `p:sp` 的普通 `a:r/a:t` 文本；不支持组合内嵌套 shape、SmartArt/OLE/图表内部文字/域自动编号的深改；`rewrite_paragraphs` 对整段重写只保留原第一 run 样式，段内多 run 的混合强调不会保留（`replace_text` 保留各 run 样式）；超链接点击从克隆 run 移除。改 SmartArt/复杂图建议新建页或手动。
3. **表格**：支持填新表与改单元文字；不支持插入/删除行列、合并/拆分、复杂公式/图表底层工作簿编辑（原生图表数据表可通过 PowerPoint 编辑）。
4. **图表**：分类图表（列/条/线/饼/环/面积）与系列验证；不支持散点/气泡/股票/雷达、组合图、误差条、次坐标轴、数据表等；数据仅来自计划，不从位图或 PDF 图反推。
5. **图片**：替换仅位图；EMF/SVG 只可能可插不可替换；`replace_image` 保持框几何，`cover` 会裁剪（真实预览确认）；PNG/JPEG 等代码保留原始字节。默认模板占位符的裁剪行为由模板/渲染器决定；新建用 `PicturePlaceholder.insert_picture` 可能按占位符区域裁剪（冒烟中可见合成图左右被裁剪），图注/alt 声明必要；要完整显示可改用显式 region 与适当宽高比。
6. **模板适配**：只按真实 layout 的 cloneable placeholders 建页，不克隆模板示例页的自定义非占位符形状（layout/master 自带装饰正确显示；示例页上的自由绘制装饰不会被复制）。无占位符但需自由排版时，仅图/表/图支持显式 region；文本不自动造 textbox（避免绕过模板样式）。默认主题字体可能含风格字体/东亚字体未安装，PDF 字体名启发式与字体枚举可能漏报/误报；最终以目标和实际导出人工核对。`python-pptx` 生成的 notes master 在模板没有 notes master 时会新增，属于必要新建，不计为改旧母版。
7. **渲染依赖**：脚本只能调用本地 soffice/pdftoppm/fitz；Harness `document_convert`/`document_render` 只能由 Agent 在外部调用并把真实文件交回（`ingest-export`/`--previews`），脚本不能直接调用这些工具；`ingest-export` 信任 Agent 提供的确为真实导出（记录声称工具/时间/哈希，不能密码学证明来源）。没有本地/外部渲染器时最多 partial，不应声称导出已核验。
8. **视觉审查自述**：`record-review` 校验结构/哈希/版本一致性，不能自动验证 notes 描述真实性；溢出/重叠/裁切/字体替换等仍需实际查看/人审。没有基于图像识别的自动版式检测，只有 PDF 文本/字体/页数和预览文件完整性。
9. **引语验证**：精确子串、仅空白归一；PDF 抽取连字/断行/标点/OCR 噪声、扫描 PDF、缺 pypdf/docx/openpyxl 时可能未命中或无法核验，标为 uncertainty/blocking，不当作已证实。数学符号/Unicode 归一有限，需人工核对。
10. **性能/规模**：纯 Python OOXML 处理、证据文本索引/哈希每次重算，未针对数百页/大 PDF 优化；大文件 PYTHON 内存/时间需在真实环境测。本包只在 Windows/Python 3.12.14 做合成冒烟，Linux/3.11 与真实官方 case 未测试。
11. **契约未知**：官方 `output_contract` 结构/字段真实形状未知；`contract` 仅通用识别并要求 Agent 补缺，不保证自动映射所有可能的官方 schema；`case.json` 资产发现是保守启发式，必要时显式参数。
12. **版本工作区一次运行**：`build`/`adopt` 不覆盖已有工作区；所有历史/渲染/预览保存其中，未内建垃圾回收/压缩；失败重试请新建输出目录；没有跨工作区合并/共享版本库。负向探针覆盖了缺替换图/无渲染器/页数降级，未系统覆盖加密/损坏 PPTX 全矩阵；代码尽力抛清晰错误并保持旧版，但以真实运行日志为准。
