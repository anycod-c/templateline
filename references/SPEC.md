# TemplateLine deck spec（`schema_version: "1.0"`）

`adapt --spec` 读取的是一个 JSON 对象。它是 Agent 从真实材料整理出的“页级主张 + 元素 + 备注 + 证据”约定，不是从论文自动抽出的答案。**输出 `.pptx` 名称、报告名、案例编号均为动态输入，不假定固定值。**

## 1. 最小骨架

```json
{
  "schema_version": "1.0",
  "case_id": "若任务提供则保留原值",
  "metadata": {"audience": "…", "language": "zh-CN", "duration_min": 5},
  "design": {},
  "slides": [
    {
      "id": "s01",
      "kind": "cover",
      "title": "页标题",
      "subtitle": "副标题（可选）",
      "notes": "给讲者的简短备注",
      "evidence": [{"source": "paper.pdf", "locator": "p.3 §2", "quote": "短引文/核对点"}],
      "claims": ["本页只讲一个中心主张"],
      "uncertainty": ["这里来自摘要，未经全文确认"]
    }
  ]
}
```

- `case_id` 可省略；`adaptation` 报告只透传它，不据此猜内容。平台要求的 `result.json` 由 Agent 另行保留 `case_id` 与全部原始 `output_contract`。
- 至少一页、每页至少一个内容元素；每页应有 `id`（缺省生成 `s01` 等，重复会报错）。`id` 只用于报告/版本定位，不写入页面可见文字。
- `evidence` 必须是非空列表才通过默认门禁；可为字符串或对象。对象建议至少含 `source`、`locator`；`ref/quote/location/note` 等会保留。工具无法证明引文真伪，**不得编造定位**。
- `notes` 是真实讲稿/备注，写进每页 notes；默认缺失是 warning。`claims`、`uncertainty`、`metadata` 仅进入报告，供 Agent 写 `result.json`，不自动显示在幻灯片。
- `origin`、`needs_review` 用于记录来源/草稿状态；`draft: true` 或 `needs_review: true` 会产生 review warning，不能当已审核结果。

## 2. 两种写法：简写或显式元素

### 简写字段（由工具展开为元素）

| 字段 | 角色 | 值 |
|---|---|---|
| `title` | `title` | 字符串/可转文本；可含换行形成多段 |
| `subtitle` | `subtitle` | 字符串 |
| `bullets`、`body`、`paragraphs` | `body` / `body_2`… | 字符串、字符串列表，或 `{text, level}` 列表；`level` 为 0 起的整数（默认 0） |
| `image`、`images` | `image` / `image_2`… | 路径字符串，或 `{path, alt, box, placeholder}`；`images` 是列表 |
| `caption` | `caption` | 字符串；默认主图注 |
| `footer`、`header`、`date` | `footer`/`header`/`date` | 字符串 |
| `page_number` | `page_number` | `true`/`"auto"` 写可更新的幻灯片编号字段；也可显式给数字文本 |
| `elements` | 显式 | 追加对象列表，每项必须含 `role`；见下 |

`design.auto_page_numbers: true` 会为未显式指定编号的每页自动追加 `page_number: "auto"`。编号实际写成 OOXML `a:fld type="slidenum"`，不是手打静态数字。

### 元素对象

```json
{"role": "body", "bullets": [{"text": "一级要点", "level": 0}, {"text": "二级说明", "level": 1}],
 "placeholder": 1, "box": [0.8, 1.8, 8.4, 4.7]}
```

- `role`：`title`、`subtitle`、`body`（或 `body_2`…）、`image`（或 `image_2`…）、`caption`、`textbox`（或 `textbox_2`…）、`footer`、`page_number`、`date`、`header`。别名 `picture`→`image`、`bullets`/`paragraphs`→`body`、`text`→`textbox`。
- 文本类元素使用 `text`；`body` 可用 `bullets` / `paragraphs` / `items` / `text` 表示同一组段落。
- `image` 元素用 `path`（或 `file`）、`alt`（可选）、`box`（可选）、`placeholder`（可选）。
- `placeholder` 是**受监督的覆盖提示**：可以写版式占位符的 `idx`（如 `1`）、名字（如 `"Content Placeholder 2"`）或类型名（`"OBJECT"`）。只会在当前所选版式的未使用占位符里尝试；对 `textbox` 角色始终使用自由文本框。
- `box: [x, y, w, h]` 是相对于幻灯片左上角的**英寸**；也可写 `{x,y,w,h}`。`w/h` 必须为正。元素给定 `box` 会覆盖几何：原生文本占位符会移动/改尺寸并写明 `box_origin=explicit_box_inches`；图片在此容器内 contain；替代文本框直接使用该盒。
- `align`: `"left" | "center" | "right"`，仅用于给段落设置显式对齐；不写则继承模板（或自由文本框用引擎默认）。

## 3. 版式选择：`kind` + `layout`

`kind` 默认 `content`。同义/常用值：`cover`、`section`、`content`、`figure`、`closing`、`blank`；未知值按 content 意图评分。`kind` 既影响选版式，也影响占位符分配优先级。`figure` 并不是“只能用图片页”，也可有图注/正文。

`layout` 优先级：

1. 对象 `{"name": "版式名", "master": 可选主序号或名}` 或 `{"index": 可选}`。
2. 字符串或整数：字符串按目标版式名做大小写不敏感**精确匹配**；整数按目标审计 `layouts[].order`（从 0 起）取。`"auto"`/空值按隐式。
3. `master` 顶层字段可限制搜索到某个母版（序号/名字）。
4. 显式不存在或该 master 中不存在：报告 `layout_not_found` / `master_hint_not_found` warning，随后在同一母版过滤结果内按 `kind` 隐式选；不会声称用了请求的版式。

隐式选择是纯确定性评分：对目标审计的全部版式（或 master 过滤后）按占位符类型、版式名中英文关键词、是否匹配图注/双内容需求累加，最高分优先，同分取审计 `order` 较小者。报告里有 `score`、`score_evidence`、`runner_up`，便于复核。核心意图：

- `cover`：偏 `CENTER_TITLE`+`SUBTITLE` 与名称 title slide/封面/标题幻灯片。
- `section`：偏 section/章节/分节/过渡，允许标题+正文（subtitle 在 section 可映射到 BODY）。
- `content`：优先一标题+一个以上 OBJECT/BODY 内容位；如果同页既有正文又有多图，优先 “Two Content/两栏/两列” 或不少于两个内容位，避免正文与图片抢同一占位符。
- `figure`：优先有 `OBJECT`/`BODY` 通用内容位的版式（如 “Content with Caption/内容与题注”）；**对 `PICTURE` 型占位符重罚**，因为本地 LibreOffice 真渲染会在已插入图片的 `PICTURE` 占位符上留下 ghost prompt。无合适通用版式时才可能落到其他版式并触发图片/占位符警告。
- `closing`：偏结束/致谢/谢谢/问答或封面式收束。
- `blank`：偏 “Blank/空白/少占位符”；空白版式下所有元素都用替代文本框并写明原因。

决定版式后仍可显式改 `layout`。不要为了让脚本“通过”而修改目标模板的 layout；如需专用版式，应由组织方模板提供或作为素材说明。

## 4. 占位符分配（原生继承 vs 替代）

所有 idx 均来自目标 `.pptx` 的 OOXML 审计，不是猜测。一个占位符元素只被分配一次；分配顺序：先标题/副标题，再正文、图片、图注、自由文本框、页脚/页码等；`kind=figure` 时图片先于正文/图注。实际角色候选：

| 角色 | 原生占位符类型（按优先顺序） | 说明 |
|---|---|---|
| `title` | `TITLE`, `CENTER_TITLE` | 封面常用 `CENTER_TITLE` |
| `subtitle` | `SUBTITLE`；`section` 时追加 `BODY` | 副标题若无位置则替代 |
| `body` | `OBJECT`, `BODY` | 通用内容占位符优先 `OBJECT` |
| `image` | `OBJECT`, `BODY`, `PICTURE` | 通用内容位优先；若版式有 `PICTURE` 而没有 `OBJECT`（如 Picture with Caption），则 `PICTURE` 先作主图位（随后降级为自由图），`BODY` 留给图注；有渲染器兼容/版式风险 warning |
| `caption` | `BODY` | 仅使用未占用的 BODY；否则替代文本框 |
| `footer` / `page_number` / `date` / `header` | 对应类型 | python-pptx 不会把版式的这类辅助位克隆到新页；V1 统一作为有主题引用的可编辑文本框/字段 |
| `textbox` | 无（可写提示覆盖，但默认自由文本框） | 显式文本容器 |

没有候选或克隆失败时：生成**可编辑文本框**，记录 `placement: "textbox_fallback"`、`native_placeholder: false`、`allocation_reason`。这不算原生占位符继承；报告/最终说明必须照实写。

## 5. 几何、字号与间距规则

### 几何

- 原生占位符：默认直接沿用 slide 克隆后的几何（源自 layout/master 的 `a:xfrm`）；有 `box` 或图注预留时显式写位置/尺寸并记录 `box_origin`。
- 自由元素：由所选版式安全区、标题底部和内容占位符并集推导。`design.safe_margin_ratio` 默认 `0.055`。当版式没有内容占位符（如 Title Only），正文替代区从标题底 + gap 延伸到**幻灯片底部安全边界**，不会缩在标题下。
- `design.caption_gap_pt` 默认 4。首选图注若没有原生位置，会在锚点（同页最后一张图；没有图则最后一个有正文的 body）容器底部预留图注带并缩小锚点区；该页报告 `box_origin` 含 `caption_band_reserved_from_<uid>`。若容器太小或同一页多个 free caption，会 warning 并可能重叠；请显式给 `box` 或分页。`caption_max_fraction` 默认 `0.35`。
- 所有元素在写入前检查正尺寸与是否越出幻灯片；`verify` 会再次实测盒越界、可见元素重叠，并失败。

### 默认字号阶梯

| 家族 | 角色 | 默认下限 | 起始首选（无继承时） | 行距倍数 | 段后（字号的倍数） |
|---|---|---:|---:|---:|---:|
| title | title | 24pt | 34pt | 1.00 | 0 |
| subtitle | subtitle | 14pt | 20pt | 1.05 | 0 |
| body | body* | 16pt | 24pt | 1.10 | 0.35 |
| caption | caption | 10.5pt | 13pt | 1.05 | 0 |
| textbox | textbox* | 14pt | 18pt | 1.10 | 0.25 |
| aux | footer/page_number/date/header | 9pt | 10.5pt | 1.00 | 0 |

`*` 的 `body_2` 等共享 `body` 配置；`image` 不套字体。`design` 可覆盖层，例如只设 `{"body": {"min_pt": 16, "preferred_pt": 24, "max_pt": 28}}`；未写的键取默认。`max_pt: null` 表示不设绝对上限（保留模板继承值）。`preferred_pt` 不能低于 `min_pt`。

### 继承与选号

1. 原生占位符起始字号优先读取 layout 占位符 `lstStyle/lvl1pPr/defRPr@sz` 或 master 的 `titleStyle/bodyStyle/otherStyle`（经 python-pptx 对象模型读取 XML）；无继承才用 `preferred_pt`。
2. 如果设了 `max_pt`，先截到上限；不低于 `min_pt`。
3. 对起点生成**半磅精度的阶梯**（通常每次降 1pt，到下限）。每级用确定性字符宽度/行数估计计算各段高度：`行数 × 字号 × 1.20 × line_spacing + 段后`，内盒 = 盒宽高 - 文本内边距（原生默认左右 0.1in、上下 0.05in；自由文本框用 `fallback_inset_x_in=0.04`、`fallback_inset_y_in=0.02`）。
4. 取**最大且 fits**的一级；若到 `min_pt` 仍不 fits，保持下限、在页面保留可编辑内容，报告 `text_overflow_risk`、`status=partial`，`verify` 失败。不自动截断、不删改事实、不降到下限以下。
5. 正文 `level` 0..`design.max_level`（默认 3，可设到 8）缩放因子 `1.0, .88, .80, .74, .70, .66, .62, .60, .58`，再夹在 `min_pt`。每段字号写入 run 的 `a:rPr@sz`；报告记录 `font_origin`（`template_inherited_size`、`template_inherited_size_shrunk`、`native_placeholder_fallback`、`free_textbox_preferred`）、`inherited_font_pt`、`font_pt`、`level_font_pt`、每次候选 `font_size_candidates` 与 `text_fit`。
6. 间距写入段落：`line_spacing` 倍数、`space_before=0`、段后按 `font_pt × space_after_ratio` 取到 0.1pt（最后一段段后 0）；字距/其他样式继承。文本 `wrap=True`、`noAutofit`，不依赖渲染器自动缩字。

**醒目说明**：选中的字号会在 run 上显式写出，即使它等于继承值；这样报告和实际渲染一致。原生占位符不改字体名/主题色，主题继承仍然成立；自由文本框的 run 使用主题引用 `+mj-lt/+mj-ea/+mj-cs`（title）或 `+mn-*`（其他），颜色用 `schemeClr tx1`，不写绝对字体。

## 6. 图片与图注

- 相对路径解析顺序：`--assets-root`（如给）下的同一相对路径 → spec 所在目录下的相对路径；绝对路径直接使用。引导/验证应传一致的 `--assets-root`。
- 支持 python-pptx 能读取的常见栅格（PNG/JPEG/GIF/BMP/TIFF 等）；先独立读像素尺寸，再以容器中心做 **contain**：缩放因子 `min(容器宽/像素宽, 容器高/像素高)`，显式清空 crop 四边为 0，写入 `left/top/width/height`。不拉伸、不裁轴/图例；容器有空余时就留白。
- 有 `OBJECT`/`BODY` 原生内容位时，在该位置生成带 `p:ph` 的原生图片形状（仍是可编辑的图片对象，不是整页截图）；报告 `placement: native_picture_placeholder`、`native_placeholder: true`。图注使用另一个占位符或底部预留带。
- `PICTURE` 型版式位：会优先避免选用；无 `OBJECT` 的 `PICTURE+BODY` 版式（例如 Picture with Caption）中，图片分配器会把 `PICTURE` 当主图容器、把 `BODY` 留给图注，因为此时 BODY 是题注区而不是主内容区。若最终确实分配了 `PICTURE`，移除该候选占位符并写自由图片，保留 `picture_placeholder_unused_for_renderer_compat` warning，报告 `native_placeholder:false`。此外只要所选版式含任何 `PICTURE` 型占位符，就发 `picture_placeholder_layout_renderer_risk` warning（即使删除了 slide 上的候选，LibreOffice 仍可能显示布局 ghost prompt）。**不要把它写成原生图片占位符**，并务必实际渲染目审；必要时改选含通用内容位的版式或由作者人工处理。
- 缺失/不可读/插入失败：在预期位置放**可编辑的缺图提示框**（包含 `[Missing image — replace before delivery: …]`），报告 `image_not_placed` error、`placement=missing_image_notice_textbox`；不省略该页，不宣称图片已放入。
- 不修改源图，不做自动 OCR/数据抽取/配色修改；如果原图文字太小，Agent 应换用更简洁的忠实图、分页或调整 `box`，并实际看渲染。

## 7. 报告字段（`adapt_report.json`）

顶层：`tool`、`schema=templateline.adapt_report.v1`、`status`（`ok`/`ok_with_warnings`/`partial`）、`generated_at`、`inputs`（模板/spec/`assets_root` 的路径与 SHA-256）、`output`（`.pptx` 绝对路径、SHA-256、字节数、页数、`deterministic_zip`）、`spec_summary`、`design_effective`、`template_summary`（母版数、版式数、主题颜色/字体、移除的样例页数）、`layout_catalog`、`slides`、`warnings`、`errors`、`version_record`。

每页 `slides[]`：`index`、`id`、`kind`、`layout_selection`（requested/chosen_name/order/master/reason/score/score_evidence/runner_up/fingerprint）、`layout_geometry`（safe/content/title rect 英寸与 gap）、`elements`、`evidence`、`claims`、`uncertainty`、`origin`、`notes`（provided/written/characters/text）、`native_element_count`、`fallback_element_count`、`warnings`、`errors`。

文本元素：`uid`、`role`/`role_base`、`text`/`paragraphs`、`box_emu`/`box_in`/`box_origin`、`placement`、`native_placeholder`、`placeholder`（原生时 idx/type/name）、`allocation_reason`、`font_pt`/`level_font_pt`、`inherited_font_pt`、`font_origin`、`font_family_mode`、`line_spacing`、`space_after`、`font_size_candidates`、`text_fit`、`write`（段落/run 数）、`shape_id`/`shape_name`、`warnings`/`errors`。

图片元素：`asset_input`/`asset_resolved`、`asset_sha256`、`asset_bytes`、`image_px`、`container_box_emu`、`box_emu`（实际可见图）、`image_fit=contain_centered_no_crop`、`scale_emu_per_px`、`cropped=false`、`aspect_distortion_pct`、`crop`、`placement`、`native_placeholder`、`placeholder` 或 `placeholder_candidate`、warnings/errors。缺图时记录 `missing_notice` 与 notice 文本框 shape_id。

报告中的 SHA/哈希只是本次运行的事实记录；不要在报告或 `result.json` 编造不存在的哈希。

## 8. 常见输入错误

- spec 非对象、`slides` 为空/非列表、未知元素 role、`box` 非四数或宽高非正、重复 slide id → 结构化输入错误退出 2。
- `design` 未知键、角色 typography 未知子键、preferred<min、非法 `safe_margin_ratio`/`caption_max_fraction` → 退出 2；不要靠乱填配置猜。
- 输出不是 `.pptx`、模板不存在、输出与模板/spec 同一路径、报告与输出同路径 → 退出 2，绝不覆盖输入。
- 报告的 warning/error 应逐条处理；`adapt` 默认在仍产出部分工件时退出 0，`--strict` 在有任何 warning/error 时退出 3。`verify` 有 error 退出 1。
