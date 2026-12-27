---
name: templateline
description: >-
  使用真实目标 .pptx 的原生 OOXML 母版、版式、占位符、主题字体与主题色，将论文或研究材料适配为可编辑学术汇报，并给出模板血统、字号间距、占位符缺失替代、图表保真与导出核验证据。适用于模板迁移、起始稿重排、逐页来源定位和可复跑验证的学术 PPT 任务；不用于编造研究数据或替代作者审阅。
---

# TemplateLine — 原生 OOXML 模板血统与确定性版式适配

版本：**1.0.0**。本 Skill 是一个可监督使用的工具与工作流程，不是“任意论文输入即自动出完美 PPT”的黑箱。研究内容、数字、图表含义、引文与不确定性由 Agent 从实际文件读取并对齐；TemplateLine 负责以目标模板为原生底座，确定性套用版式/占位符，留下逐页证据与版本记录，并把失败显式暴露。

## 何时使用

- 给定 `.pptx` 目标模板，要求交付可继续编辑的学术汇报，且必须真实继承目标母版、版式、主题字体/色。
- 有旧起始稿需要迁到目标模板；有固定页数、受众、时长、格式或 `output_contract`。
- 需要逐页解释用了哪个版式/占位符、字号为何是这个值、占位符缺失时替代到了哪里、图是否被拉伸或裁切。
- 需要把真实导出的 PDF/PNG 与 `.pptx` 做页面数、尺寸、标题文本和可读性核对。

**不适用/不自动完成**：联网找论文；从 PDF 自动抽科研主张；自动改写数据或结论；原生图表数据表、SmartArt、动画重建；保证每个渲染器逐像素一致。材料缺失、内容过长或字体缺失时应如实报告并给部分交付，不能把技术检查通过写成“科学正确”或“官方得分”。

## 运行契约与安装调用

平台把本目录安装为 **`/skills/weekly-skill`**（以下称 `SKILL`）。运行时可写工作目录是 `/app/work`，最终工件写到 `/app/output`；原始输入按题面位于 `/input/case.json`、`/input/task.md` 及同案材料。不得依赖作者个人路径。

| 角色 | 位置 |
|---|---|
| Skill 根 | `/skills/weekly-skill`（`SKILL.md`、`scripts/`、`references/`、`examples/`） |
| 原始输入（只读） | `/input/...`；名称和输出契约以实际 `task.md` / `case.json` 为准 |
| 中间工作区 | `/app/work/...`（审计、草稿 spec、提取资产、临时报告） |
| 最终输出 | `/app/output/...`（实际 `.pptx`、PDF/PNG、报告、`result.json`） |
| 运行时入口 | `python3 /skills/weekly-skill/scripts/templateline.py <audit|bootstrap|adapt|verify|version>` |

先用运行环境实际可用的 Python（下文记 `PY`）；不要假定包管理器一定能联网。运行 `"$PY" -B "$SKILL/scripts/templateline.py" version` 探测：

- `audit`、`bootstrap` 只用 Python 标准库。
- `adapt` 需要 `python-pptx` 与随之安装的 `lxml`；缺失时给出 `capability_missing`，不会假装生成。
- `verify` 的 PDF 检查可选使用 `pypdf`，PNG 非空启发式可选使用 `Pillow`；缺失会在报告中降级为警告，不冒充已检查。
- 渲染不在 CLI 内。用环境真实提供的 PowerPoint / LibreOffice / DSH 文档渲染工具产生 PDF 与逐页 PNG，并实际查看。

## 工作流（按顺序，先保存可用部分再迭代）

### 1. 先读真实任务，锁定动态输出

读取 `/input/task.md`、`/input/case.json` 和材料；识别固定受众、页数、时长、格式、必须保留的 `output_contract` 字段、实际模板与可选起始稿。**不要从 `case_id` 或文件名猜内容**。输出文件名用任务要求的名字；本工具所有 `--spec`、`--out`、`--report` 都由调用者给出，不硬编码案例编号或文件名。

### 2. 探测模板并生成工作底稿

```bash
SKILL=/skills/weekly-skill
PY=python3   # 替换为实际带 python-pptx 的解释器；先跑 version 确认
TL="$SKILL/scripts/templateline.py"
mkdir -p /app/work /app/output

"$PY" -B "$TL" version
"$PY" -B "$TL" audit --input /input/template.pptx --out /app/work/target.audit.json
"$PY" -B "$TL" bootstrap \
  --template /input/template.pptx \
  --starter /input/starter.pptx \
  --case /input/case.json \
  --out /app/work/tl
```

`--starter` 可省略。`bootstrap` 只做三件事：审计目标母版/版式/占位符/主题并落盘；若给起始稿，则提取可编辑文字、图片、备注到**明确标记 `draft: true` / `needs_review: true`** 的 `deck_spec.draft.json`；记录无法自动迁移的对象（例如表格、图表、组合）为警告。**草稿不是交付物**，必须按原始材料核对、补证据、改写为页级主张。

### 3. 由实际材料编写 curated spec

按 [SPEC 参考](references/SPEC.md) 写一个 JSON：每页有 `id`、`kind`、标题、适量要点或图片、讲解备注 `notes`，以及逐页 `evidence`（源文件/章节/图号/表号/引文定位）。只写真实材料支持的内容；数字、单位、图号、显著性与限制直接从来源核对。图用可用的原始或忠实导出图片路径，别用整页截图冒充可编辑页面。

常用简写：`title`、`subtitle`、`bullets`（字符串或 `{text,level}`）、`image` / `images`、`caption`、`notes`、`evidence`；复杂页用 `elements` 列表显式给 `role` 和可选 `box`（英寸）/`placeholder`。`layout` 可写目标版式名；不写则按 `kind` 与元素自动、确定性选择，选版式理由会写入报告。

### 4. 适配并尽早检查报告

```bash
"$PY" -B "$TL" adapt \
  --template /input/template.pptx \
  --spec /app/work/deck_spec.json \
  --out /app/output/deck.pptx \
  --report /app/output/adapt_report.json \
  --assets-root /input
```

先看 stdout 的 `status` 和完整报告：`ok` 可继续；`ok_with_warnings` 需逐条处理/保留说明；`partial` 表示工件已写出但仍有错误（例如 `text_overflow_risk`、`image_not_placed`、`missing_evidence`）。失败后优先改 spec 或素材，再跑同一命令；不要修改输入模板。需要门禁退出码时加 `--strict`（仍有 warning/error 时退出 3）。

### 5. 真实渲染并逐页看

用环境可用的渲染器从**实际产出的 `.pptx`**导出 PDF，再把 PDF 栅格化为每页 PNG；或直接用演示渲染工具输出逐页 PNG。例如仅在 `soffice` 可用时：

```bash
# 示例，先确认 renderer 存在；不存在时改用实际提供的 PowerPoint/LibreOffice/文档渲染工具
soffice --headless --convert-to pdf --outdir /app/output /app/output/deck.pptx
# PDF -> 逐页 PNG 的可用方法之一（如 pdftoppm 可用）；任何真实逐页 PNG 皆可
pdftoppm -png -r 110 /app/output/deck.pdf /app/output/previews/page
```

人工/Agent **逐页查看**至少：标题是否溢出或只剩孤字；正文是否压到不可读；图/表是否完整保留轴、图例、单位；字号层级、页脚/页码是否统一；颜色对比是否可读；字体替换告警、缺字、丢图、错位是否发生。工具只提供尺寸/字号估计与结构检查，不能替代这一步。若渲染器不可用，记录 `render_unavailable` 与未验证范围；不要伪造 PDF/PNG。

### 6. 独立核验（结构 + 真实导出）

```bash
"$PY" -B "$TL" verify \
  --template /input/template.pptx \
  --spec /app/work/deck_spec.json \
  --deck /app/output/deck.pptx \
  --adapt-report /app/output/adapt_report.json \
  --assets-root /input \
  --pdf /app/output/deck.pdf \
  --previews-dir /app/output/previews \
  --require-render \
  --report /app/output/verify_report.json
```

`verify` 重新读取模板、spec、实际 deck，独立比对：模板母版/版式/主题的规范化 XML 指纹；slide→layout→master→theme 关系；每页选版式与元素原生/替代位置；可编辑文本与备注；图片源哈希、无裁切与长宽比误差 ≤1%；字号不低于设计下限、盒式文字溢出估计；边界与重叠；主题字体/色彩 token；PDF 页数/页面比例/标题文本提取；PNG 数量/签名/非纯色启发式。通过后也保留报告与限制；`--strict` 会把 warning 也作为非零退出。**本地自测/渲染通过不等于官方评测通过。**

### 7. 写平台 `result.json`

最终把实际工件与证据写到 `/app/output`，其中 `result.json` 必须含原始 `case_id` 和原 `output_contract` 的**全部字段**。将 `adapt_report.json` / `verify_report.json` 作为逐页证据和版本记录来源，不要直接把工具报告当平台结果。可按 [结果与证据约定](references/RESULT_AND_EVIDENCE.md) 组织 `artifacts`、`slide_evidence`、`uncertainty`、`limitations`、`version_record`、`checks`。保持 `status` 诚实：完成写 `completed`，有错误/缺项写 `partial` 并列出限制；不要用未发生的导出或官方分数填空。

## 最小调用示例（合成示例，非正式结果）

`examples/minimal_spec.json` 是一个两页的纯合成示例（封面 + 一条边界说明），用于确认安装和接口，不是正式案例答案。假设已有任一含标题/内容版式的目标模板 `/input/template.pptx`：

```bash
"$PY" -B "$TL" adapt \
  --template /input/template.pptx \
  --spec "$SKILL/examples/minimal_spec.json" \
  --out /app/work/example_only.pptx \
  --report /app/work/example_only.adapt.json
```

示意输出（字段节选，非官方分数）：

```json
{
  "ok": true,
  "status": "ok",
  "output": {"slide_count": 2, "sha256": "<实际运行哈希>", "format": "pptx"},
  "summary": {"native_elements": 4, "fallback_elements": 0, "errors": 0}
}
```

实际值由模板与运行结果决定。示例证据字段写的是 `synthetic:example`，正式使用必须替换成真实来源定位。

## 失败与降级速查

| 现象/代码 | 工具行为 | Agent 应做什么 |
|---|---|---|
| `capability_missing` | 退出 2，无假输出 | 选择带 `python-pptx` 的实际运行时；不要用空壳输出冒充 |
| `layout_not_found` | warning；按 `kind` 隐式选目标版式并记录分数 | 查目标版式目录；必要时改 spec 或明确用替代版式 |
| 占位符无匹配 | 目标版式原生占位符用尽/没有该类型时插入可编辑文本框；报告 `placement=textbox_fallback` 与原因 | 核对是否接受；可换版式、补显式 `box`、或精炼内容 |
| `text_overflow_risk` | 保留可编辑内容，不降到下限以下；`status=partial`，`verify` 失败 | 缩短/拆页、减少要点、改版式或扩大 `box`；不要改字号下限来掩藏溢出 |
| `image_not_placed` | 在页面放可编辑的缺图提示框，报告错误 | 修正路径/格式；检查实际渲染；不要声称图已放入 |
| `missing_evidence` / `missing_notes` | 前者 error，后者 warning；`verify` 同样检查 | 回原文补准确页级定位/讲稿；不能用虚构定位 |
| `picture_placeholder_layout_renderer_risk` / `placeholder_candidate` / `picture_placeholder_unused_for_renderer_compat` | 只要选中的版式含 `PICTURE` 型占位符就发版式风险 warning；优先用通用 `OBJECT/BODY` 内容占位符放图；若只能用 `PICTURE` 型则移除该候选并放自由图片，保留 warning（LibreOffice 可能在 `PICTURE` 占位符留 ghost prompt） | 看真实渲染；若模板版式含 `PICTURE` 位，优先改选含通用内容占位符的版式；若只有图片版式，由作者在真实 Office/渲染器中确认或人工处理，不要声称 `PICTURE` 原生占位 |
| `render_unavailable` / 未检查 | 不产生假 PDF/PNG；报告 `rendered_checked=false` | 记录环境限制和未验证范围；有真实渲染工具后重跑，或交付诚实的部分结果 |
| 文件损坏/非 OOXML | `audit`/`adapt`/`verify` 给出结构化错误并退出 2 | 查文件来源；保留原文与实际错误，不要吞掉 |

报告中的 `native_placeholder=false` 或 `textbox_fallback` / `picture_fallback` / `missing_image_notice_textbox` 都是真实替代，**不得在最终文档改写成原生继承**。`PICTURE` 型占位符在 LibreOffice 有 ghost prompt 风险，所以图像优先分配到通用内容占位符；如版式选择不合理，用 `layout` / `kind` 或显式 `elements` 调整。

## 版本 1 的边界

- 面向真实 `.pptx` 目标（含母版/版式/主题）。`.potx`、损坏包、加密/旧 `.ppt` 需先由环境转换；本工具不提供 Office 渲染器或安装器。
- 输入是**结构化 spec**，不是任意 PDF 自动成稿。论文抽取、来源定位、科学论证与讲稿事实由 Agent 阅读真实材料完成。
- 支持可编辑文本、图片、备注、幻灯片编号字段、页脚/页眉/日期文本、每页有限个元素；不生成原生图表数据对象、公式、SmartArt、动画/转场；表格不自动重排（起始稿表格会被点名，不会悄悄消失）。
- 文本适配是确定性的字符宽度/盒式高度估计，不是字体栅格测量；异常字体、复杂连字、极端字体度量仍需实际渲染复核。正文默认下限 16pt、标题 24pt、图注 10.5pt（可在 `design` 里调整，但不得静默低于你设定的下限）。
- 自动样式保留主题字体/色引用和原生占位符继承；对文本框替代使用主题 token（`+mn-*`/`+mj-*`、`tx1`），不会把主题替换成绝对字体。主题字体在渲染机上的可用性仍需实际渲染检查。
- 多母版：读取全部母版/版式并做确定性选版；`-assets-root`/相对路径都相对实际调用解释，不依赖作者路径目录。
- 版本记录含输入/输出现场哈希；同一运行时下相同输入的 ZIP 元数据归一化，因此重复运行的 `.pptx` 字节可相同；不同库版本、模板、字体环境不承诺字节相同。
- 更详细的字段、算法、验证证据和已知限制见 [SPEC](references/SPEC.md)、[OOXML 血统与适配规则](references/OOXML_LINEAGE.md)、[运行、验证与结果](references/RUNTIME_AND_VERIFY.md)、[结果与证据](references/RESULT_AND_EVIDENCE.md)。

> 提交包中的 `GITHUB_URL.txt` 是用户稍后提供真实链接的占位（第一行 `PENDING_USER_GITHUB_URL`），**正式提交前必须替换**；占位链接不是有效 GitHub 加分证据。
