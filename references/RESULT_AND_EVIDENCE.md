# 结果与证据：从报告到平台 `result.json`

## 1. 先服从平台契约

官方运行契约要求 `/app/output/result.json` **含 `case_id` 和原 `output_contract` 的全部字段**。不同案例的字段、文件名、页数、语言、输出路径可能不同；先读 `/input/task.md` 和 `/input/case.json`，以实际契约为准。下面是便于复用的组织方式，不是覆盖原契约的固定 schema。

推荐做法：

1. 保留原始 `case_id`（不改写、不截断、不从文件名猜）；保留原 `output_contract` 对象全部键原值，必要时只把其中约定的占位路径替换成实际产出路径并保持一致。
2. 在顶层加结构化结果字段（`status`、`artifacts`、`slide_evidence`、`template_evidence`、`checks`、`uncertainty`、`limitations`、`version_record` 等）。如果原 `output_contract` 已经定义了同名字段，就按它的结构填，不重复造冲突字段。
3. `/app/output` 放实际 `.pptx`、真实 PDF/逐页 PNG、`adapt_report.json`、`verify_report.json`；可把工作 spec 也复制到输出作为证据（如契约允许），但别放缓存/前版垃圾。
4. 最终保存后检查所有路径实际存在、哈希一致、`status` 与事实一致。绝不在 JSON 放入密码、API Key、TOTP secret、cookie 等凭证。

## 2. 可复用骨架（示例字段，按任务调整）

```json
{
  "case_id": "<原样保留实际 case_id>",
  "status": "completed",
  "status_detail": {
    "pptx_editable": true,
    "pdf_exported_by_real_renderer": true,
    "png_previews_exported": true,
    "visual_review_done": true,
    "unresolved_errors": [],
    "unresolved_warnings": []
  },
  "artifacts": {
    "pptx": {"path": "/app/output/<实际名>.pptx", "sha256": "<实际>", "slides": 8},
    "pdf": {"path": "/app/output/<实际名>.pdf", "sha256": "<实际>", "pages": 8,
            "producer": "<由真实导出工具/报告读取，不编造>"},
    "previews": {"dir": "/app/output/previews", "files": ["page-1.png", "…"], "count": 8},
    "adapt_report": "/app/output/adapt_report.json",
    "verify_report": "/app/output/verify_report.json",
    "spec": "/app/work/deck_spec.json"
  },
  "output_contract": { "…": "复制实际 case 的全部原字段到顶层相应位置" },
  "template_evidence": {
    "target_template_sha256": "<实际>",
    "master_count": 1,
    "layout_count": 11,
    "theme_colors": {"accent1": "<实际读取>", "…": "…"},
    "theme_fonts": {"major_latin": "<实际读取>", "minor_latin": "<实际读取>", "…": "…"},
    "slides": [
      {"slide": 1, "layout": "<目标 layout 实际名>", "layout_path": "ppt/slideLayouts/slideLayoutN.xml",
       "layout_fingerprint": "<audit>", "master_fingerprint": "<audit>",
       "theme_fingerprint": "<audit>", "fingerprint_match": true}
    ]
  },
  "slide_evidence": [
    {
      "slide": 1,
      "id": "s01",
      "claim": "本页的核心主张（忠于原始材料）",
      "sources": [
        {"file": "<原文件名>", "locator": "<实际页码/章节/图号/表号>",
         "support": "<具体数据/结论怎样支持主张>", "quote": "<短引文，保持原意>"}
      ],
      "uncertainty": ["<来源没有说明/只来自摘要/显著性边界等>"],
      "template": {"layout": "<实际选择>", "native_roles": ["title", "body"],
                   "fallback_roles": [{"role": "page_number", "reason": "<报告原文>"}]}
    }
  ],
  "checks": {
    "adapt_status": "<ok/ok_with_warnings/partial>",
    "adapt_errors": ["<报告 errors codes>"],
    "adapt_warnings": ["<报告 warnings codes>"],
    "verify_status": "<passed/passed_with_warnings/failed>",
    "verify_checks_passed": 87,
    "verify_checks_total": 87,
    "rendered_checked": true,
    "pdf_pages": 8,
    "png_count": 8,
    "visual_review": ["<逐页看到的问题/确认：无溢出、图轴图例保留、…>"],
    "not_machine_verified": ["来源忠实性由作者核对", "官方得分/基线增益未由本地自测证明"]
  },
  "limitations": ["<缺图/字体替换/未能渲染/原始材料不清晰/版式替代等实际限制>"],
  "version_record": {
    "tool": "TemplateLine 1.0.0",
    "inputs": {"case_sha256": "<实际>", "template_sha256": "<实际>", "spec_sha256": "<实际>"},
    "output_sha256": "<实际>",
    "run_at_utc": "<实际记录>",
    "changes": ["<相对旧起始稿/上一版改了什么；或首次构建>"],
    "rerun": {"byte_identical": true, "note": "<同运行时重复运行> 或 null"}
  }
}
```

所有 `<…>` 都是占位说明，不是可照抄的假数据。字段名可按原题 `output_contract` 调整；**任何哈希、页数、检查数必须来自实际文件/报告**。若原契约要求另一个结构，以契约为准并保证上述证据信息不丢失。

## 3. 逐页证据地图怎样写

`slide_evidence` 每页一条，不是把整篇论文粘进去。建议每页包含：

- `slide` / `id`：与 `adapt_report.slides[]` 和实际 deck 页对应。
- `claim`：该页要听众带走的一个中心主张；背景/方法/数值/限制/结论页可不同，但不要多个互不相关主张堆一页。
- `sources[]`：**真实** `file` + `locator`（如 `Figure 2`, `Table 1`, `§3.2 p.7`, `data.csv rows 12–18`）+ `support` + 必要短引文。来源定位必须能回到实际提供的材料；做不到就标不确定性，不造页码。
- `uncertainty[]`：样本/摘要限制、相关性 vs 因果、统计学显著/不显著、图读数近似、材料缺口。不要补造原文没有的限定。
- `template`：来自 `adapt_report` 的实际 layout、原生角色、fallback 角色；fallback 的原因短语用报告原意（如 “Figure with Caption has no body placeholder; free textbox fallback at safe content rect”），不要写“原生继承”。
- 数字/单位/图号/表号：Agent 应逐项对照原文/CSV/图核对；`verify` 只确认 deck 与 spec 一致，不能替你确认 spec 抄对了。可把逐页核对说明写进 `checks.visual_review` 或额外 `content_audit`。

### 示例（合成，非正式）

```json
{
  "slide": 3,
  "id": "s03-figure",
  "claim": "示例图保留坐标轴与图例，仅用于接口自测，不是研究结论。",
  "sources": [{"file": "synthetic_fixture.png", "locator": "fixture:fig1-synthetic",
               "support": "合成图中轴、图例和标签可见", "quote": "engineering self-test only"}],
  "uncertainty": ["所有数据为合成占位，不能用于任何科学判断。"],
  "template": {"layout": "TL_CaptionGrid_Target", "native_roles": ["title", "image", "caption"],
               "fallback_roles": [{"role": "page_number", "reason": "aux placeholders are not cloned; editable field textbox"}]}
}
```

明确标为合成示例；正式材料中必须替换为真实文件与定位。

## 4. 状态如何判定（诚实完成度）

- **`completed`**：所有题面硬要求（页数、格式、可编辑 PPTX、真实 PDF/PNG、指定字段）达成；真实 `verify` 无失败 error/warning（或已记录且不影响要求的少量 warning 有说明）；实际渲染已目审；证据/限制/版本记录齐全。机器检查通过是必要条件，不是科学正确性的充分条件。
- **`partial`**：有可打开/可编辑的部分产物，但缺图/缺字体/渲染失败/页数不足/某版式或证据不能落实/`verify` 有失败；必须列出哪些完成、哪些没有、如何恢复。`adapt` 的 `status=partial` 或 `verify=failed` 时不应写 `completed`。
- **`failed`**：连主要产物都没有或无法读取；保留实际错误、不伪造工件。

`adapt` 默认正常退出不表示完整成功：读 `status`（`ok`/`ok_with_warnings`/`partial`）和 `errors[]`。`verify --pdf/--previews-dir --require-render` 的 `rendered_checked=true` 才说明真地检查了出口文件；没给这些参数时报告 `rendered_checked=false`，不能写成已检查渲染。缺字体替换告警或渲染器注意到的 ghost/裁切必须在 `limitations`/`visual_review` 中出现。

## 5. 版本记录与复跑

至少保留：

- 工具版本、Python/库版本（可用 `version` 输出）、运行日期时间（UTC）、运行命令（路径用相对/平台路径，不写作者个人路径）。
- 输入：实际 case 文件、模板、起始稿（如有）、spec 的 SHA-256；输出：deck、PDF/验证报告的 SHA-256/字节数；关键变化（首版/重排/改文案/改图/重新渲染）。
- 相同条件下（同运行时、同模板/素材/spec）重复 `adapt` 的 `.pptx` 字节可一致（ZIP 归一化，见 OOXML_LINEAGE）；不同库版本/字体/渲染器不承诺字节一致。重跑后要重新渲染并重跑 verify，不沿用旧 PDF 冒充新输出。
- 失败/重试也要记录原因与新版本，不覆盖删除证据；版本文件放运行期 `/app/work`/`/app/output`（提交包不包含这些二进制产物）。

## 6. 真实性红线

- 不声称本地合成自测是官方三案/官方评分/基线增益；不要自填分数。
- 不把 `textbox_fallback`/`free_picture`/`missing_image_notice_textbox` 写成原生继承；不把未渲染/未检查写成通过。
- 不编造 source/locator、引文、数字、pHash/SHA、渲染器名称、页数或检查计数。实际命令失败则记录失败并降级。
- 不把其他作者/版本/测试目录或历史赛题作品内容读入、拼入或借鉴到本包；本包的输入仅为指定 task 文档、平台运行时能力探测和本版本自构合成自测。
