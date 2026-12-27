# 最小调用示例（示意，不是正式案例/实测输出）

`minimal-plan.json` 只展示 `new_from_template` 计划的最小字段形状。它引用的是虚构路径、虚构引语和示例 layout 名，**不是任何官方固定案例，不是预写答案，也没有声称运行通过**。请先用真实 `inspect` 结果替换：模板路径、layout 名、材料路径、locator、quote、主张文本和讲稿。

## 输入示意

- 真实输入：`case.json` + 一个带母版/layout 的真实 `.pptx` 模板 + 一份可读研究材料。
- 工作区：任意新的输出目录 `<WS>`；不要把输出写进 Skill 目录。
- 计划：`examples/minimal-plan.json` 的字段形状（自己复制到 `plan.json` 后改为真实内容）。

## 调用示意

```bash
export PYTHONDONTWRITEBYTECODE=1
SKILL=/path/to/academic-ppt-revision-ledger
WS=/tmp/academic-ppt-example-run

python "$SKILL/scripts/academic_ppt.py" inspect --case /path/to/input/case.json --out "$WS/inspection"
# 读 inspection/inspection.json → 确认 layout 名、占位符 idx/name；读 material_index.json → 写真实 locator/quote
python "$SKILL/scripts/academic_ppt.py" validate-plan --plan /path/to/plan.json --command build
python "$SKILL/scripts/academic_ppt.py" build --case /path/to/input/case.json --plan /path/to/plan.json --out "$WS/run"
# 之后按 SKILL.md：真实 export 或 ingest-export → 逐页查看 → record-review → audit
```

## 示意输出（仅说明字段形状；以下数字/状态是示意，不是实测成绩）

```json
{
  "schema": "academic-ppt.result/1",
  "status": "partial",
  "status_reasons": [{"code": "export_missing", "message": "示意：当前版本还没有接入真实 PDF 导出"}],
  "case_id": "<从真实 case.json 读取，示例未提供>",
  "outputs": {"deck": {"path": "deck.pptx", "editable": true, "slide_count": 2}},
  "evidence_map": {"slides": [{"index": 2, "claim_ids": ["C1"], "evidence": [{"source": "S1", "locator": "示意定位", "verification": "示意，非实测"}]}]},
  "uncertainties": [],
  "next_actions": ["真实导出→预览→record-review→audit"]
}
```

如果真实运行缺图、位图无原始数据、来源冲突、槽位不足、页数受限、缺字体或渲染器不可用，状态不会是上面的示意，而应是对应的 `partial`/`blocked` 并用 `status_reasons`、`uncertainties` 说明。字段完整说明见 `SKILL.md` 第 7 节。
