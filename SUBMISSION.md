# TemplateLine — 原生 OOXML 模板血统与确定性版式适配

> V1 参赛作品说明｜纯文本 Skill 包｜不是官方评测报告。`GITHUB_URL.txt` 当前为待用户提供真实链接的占位，**正式提交前必须替换**。

## 好任务：为什么值得做

学术汇报的“套模板”常退化成新建白底稿、换几张配色，或把论文整段塞进文本框再压小字号。评审真正要核验的是：母版/版式/占位符继承是否真的发生；源内容的数字、图号、限定语是否忠实；页内是否可读；整册能否由别人按记录复跑并逐页检查；导出后字体/图片/版式是否仍对得上。这个任务把“看起来像 PPT”推进到**可编辑、可追溯、可验证的学术传播工件**，对科研人员、研究生和需要把研究讲清楚的团队有直接价值。

## 好作品：方案怎么用、关键流程、输入输出与适用条件

**TemplateLine V1** 是面向运行中 Agent 的监督式工具与流程，不改写科研事实、不联网、不捆绑渲染器、不提供预制正式答案。它只有一个明确 thesis：**以真实目标 `.pptx` 的原生 OOXML 部件为底座，做确定性的版式适配，并把每次继承或替代写成证据。**

### 入口与运行位置

- 平台安装到 `/skills/weekly-skill`；入口是 `scripts/templateline.py`（同目录保留 `scripts/tl_ooxml.py`）。
- 原始输入从 `/input` 实际读取；中间物写 `/app/work`；最终 `.pptx`、真实 PDF/PNG、报告与 `result.json` 写 `/app/output`。不依赖作者个人目录或固定案例 ID/输出名。
- 运行命令与失败处置见 [SKILL.md](SKILL.md) 和 [RUNTIME_AND_VERIFY.md](references/RUNTIME_AND_VERIFY.md)；spec 规则见 [SPEC.md](references/SPEC.md)。

### 四个真实可执行的环节

1. **`audit` — 深度只读审计（仅标准库）**：解析 ZIP/OOXML 关系，列出每张母版、全部版式、每个占位符的 idx/type/名字/几何继承来源；读取 `theme` 的颜色与 major/minor 字体；对每页解析 layout/master/theme 关系、可编辑段落/run、备注、图片媒体关系/显示盒/crop/像素比；检查内部关系完整性，给出 canonical-XML 部件指纹。可单独用于模板准备或起始稿诊断。
2. **`bootstrap` — 审计 + 可审阅草稿**：把目标审计、可选起始稿审计和提取资源放进 `/app/work`。给起始稿时，自动提取可编辑标题/副标题/正文/备注/嵌入栅格图片，保存为 `draft:true`、`needs_review:true`、`evidence:[]` 的 spec 草稿；**表格/图表/组合等不会自动迁入，明确报告 warning**，不会悄悄丢掉或假称已迁移。草稿必须由 Agent 按真实论文材料校正后才可适配。
3. **`adapt` — 真实模板适配（python-pptx/lxml）**：
   - 打开目标模板本身作为 base，移除模板自带的示例页但保留 masters/layouts/themes/notesMaster，再对每页 `add_slide(目标layout)`。不是默认新建后改色。
   - 按 `kind`/显式版式和元素确定性选 layout（记录分数、候选、缺失时替代）；按占位符类型/idx 分配，每个占位符只用一次，区分 `native_placeholder` 与自由文本框 `textbox_fallback`；重复运行按规则不漂移。
   - 字体从 layout/master 继承值起算，按半磅/1pt 的显式阶梯选最大能容纳的字号；正文层级按比例缩小，行距/段前段后显式写入，低于设计最小字号仍放不下就报告 `text_overflow_risk`，不静默溢出或删改内容。每个候选、行数、估计高度、可用高度都在报告里。
   - 原生占位符中的文本保留目标占位符/母版关系与主题字体色彩继承；替代文本框使用合法 DrawingML 主题 token（`+mj-lt`/`+mn-lt` 等）与 `schemeClr tx1`，不写绝对字体。页码写 `a:fld type="slidenum"` 而非静态假页码。
   - 图片优先放进 `OBJECT/BODY` 原生内容占位符；等比 **contain**、居中于容器、清除四边 crop，绝不拉伸或裁掉坐标轴/图例。若只剩 `PICTURE` 型版式位，因实测 LibreOffice 会留 ghost prompt，V1 去优先并降级为自由图片 + warning，不称其原生；缺图时插入可见可编辑缺图提示框并报 error。
   - 备注写入真实 notes；逐页保留证据/主张/不确定性；输出 ZIP 元数据归一化，使同运行时同输入的重复适配字节一致。报告记录输入/输出 SHA-256、模板主题、逐页布局/元素/几何/字号/图适应与错误告警。
4. **`verify` — 独立重读的验收**：重新读模板、spec 与实际 deck（不信任内存状态或报告自述），核对 canonical fingerprint 关系链、主题色/字体是否仍来自目标；逐元素复核原生/替代位置、文本/备注、图片源 SHA/crop/长宽比/边界、字号下限与盒式 fit、主题 token、可见元素重叠；可对真实 PDF（页数、页面宽高比、提取标题）和逐页 PNG（数量/签名/非空启发式）做导出核验。通过/失败/警告与限制写明；`--require-render` 缺导出即失败。PDF/PNG 的最终视觉效果仍需 Agent 逐页目审。

输出是动态的：`--out`、`--report`、`--spec`、`--assets-root` 由调用者给；报告用 `schema`/`fields` 明确结构，不硬编码案例名/页数/语言/文件名。平台 `result.json` 由 Agent 保留原始 `case_id` 与 `output_contract` 全部字段，再从报告映射证据、限制和版本，见 [RESULT_AND_EVIDENCE.md](references/RESULT_AND_EVIDENCE.md)。

### 适用条件与明确不做

适用于真实 `.pptx` 模板、有可读材料且 Agent 能整理页级内容的任务；也适用于从旧稿提取初稿再迁入目标母版。V1 不自动读论文/抽数据/证明科学论证，不生成原生图表数据对象、公式、SmartArt、动画/转场，不自动迁移旧稿表格/图表/组合，不提供 Office 渲染器；`.potx`、损坏/加密/旧 `.ppt` 需先由环境转换。版式选择/字号适配是确定性规则，不是审美自动评分；实际可读性、字体替换和图表小标签必须靠实际渲染目审。全量字段/边界见 [SPEC.md](references/SPEC.md) 第 8 节与 [OOXML_LINEAGE.md](references/OOXML_LINEAGE.md)。

## 好效果：真实证据、没有伪造对照

### 目前能证明的（全部来自 V1 自构合成工程自测）

- 提交包外的 `_dev/selftest.py` 在本机使用 bundled Python 3.12.14 / python-pptx 1.0.2 / lxml 6.1.3 / Pillow 12.3.0 / pypdf 6.21.4 运行。目标是脚本自构的 10in×7.5in 模板：1 个母版、11 个目标版式（全部重命名，如 `TL_Evidence_Target`）、自定义主题色 `accent1=0B6E4F`、`dk1=14213D`、`lt1=FAF7F0` 和 major/minor 字体 Georgia/Verdana，并带一张 “SAMPLE RESIDUE” 示例页。**不是组织方三案。**
- 自测 `ok=true`，20 组断言均通过：`audit_stdlib`、`bootstrap_extract_with_table_warning`、`curated_adapt_clean`、`deterministic_bytes`、`curated_structural_verify_passed`、`require_render_requires_successful_inspection`、`python_pptx_reopen_editable`、`output_theme_fingerprint_equals_target`、`all_slides_use_renamed_target_layouts`、`independent_image_aspect_and_crop`、`starter_draft_to_target_migration`、`missing_layout_reported_and_deterministic_fallback`、`picture_placeholder_not_overclaimed`、`missing_image_visible_notice_and_failed_verify`、`changed_source_image_detected_after_adapt`、`deleted_source_image_detected_after_adapt`、`overflow_exposed_not_silently_shrunk`、`refuses_to_overwrite_template`、`corrupt_input_structured_error`、`pdf_and_png_verified`。
- 主合成例 8 页成功适配（`status=ok`，0 warning/0 error），输出 `.pptx` SHA-256 为 `9cef32b9f4b8f4e90da0138a06e01b204e0edbb7ff5c4da0cce8f10a64de708b`，两次重复适配字节完全相同。8 页分别命中目标版式：`TL_Cover_Target`、`TL_Evidence_Target`、`TL_CaptionGrid_Target`、`TL_TwoContent_Target`、`TL_Section_Target`、`TL_Evidence_Target`、`TL_TitleOnly_Target`、`TL_Cover_Target`。主题 fingerprint 与目标相等；起始模板示例页已移除。
- 元素结果：原生占位符承载标题/副标题/正文/图注/两页图片；第 7 页显式要求 `TL_TitleOnly_Target`，标题仍原生、正文报告为自由文本框 fallback；自动页码是主题引用的可编辑编号字段。独立 audit 复核两张图均来自 1600×900 源图，显示宽高比畸变 `0.0%`、四边 crop 均为 0。`python-pptx` 重新打开可读到 8 页、目标 layout、逐页备注；重开后第 3、4 页各读到 1 张图片，其余页没有图。
- 不含渲染的结构核验：82/82 检查通过（0 error/0 warning 失败项）。加入真实导出后：87/87 通过，`rendered_checked=true`。PDF 由 LibreOfficeDev 26.8.0.3 实际合成，8 页、可提取文本 8/8 页、标题匹配 8/8；逐页 PNG 8 张（1100×825），数量/PNG 签名/非空启发式全过。已目审 8 页预览：继承的米色主题背景、深蓝文字、图形配色可见，未见 ghost prompt、明显截断或重叠；图轴与图例完整可见。**限制示例**：第 4 页双栏中的合成图刻度标签仍偏小（工具保持原比例但不改图内字，也不保证小标签可读）；真实任务应据实际渲染换更简洁的忠实图、分页或调整盒，属于作者目审责任，而非 `verify` 已证明的视觉质量。导出/预览仅保存在 `_dev`，不进入提交包。
- 起始稿迁移链：`bootstrap --starter` 从自构旧稿提取 4 页草稿与 1 张嵌入图片，并明确警告 `starter_table_not_migrated`（表格不自动重绘）；经最小人工补证据/去旧静态页码后适配目标版式，`status=ok`、verify 43/43 通过。这是“草稿 + Agent 审阅”的路径证据，不是全自动任意旧稿迁移。
- 异常演练确实产生报告且失败门禁：显式不存在的版式 → warning `layout_not_found` + 确定性替代；显式只含 `PICTURE` 的版式 → 两个渲染器风险/降级 warning、图片为 `picture_fallback` 且不称原生；缺图 → `status=partial`、`image_not_placed`、可编辑缺图提示，verify 失败；`--require-render` 给不存在的 PDF → verify 退出 1、`rendered_checked=false`（不能只因提供了参数就算检查）；适配后改动或删除源图 → 重新 verify 读取当前源证据并失败，即使历史报告哈希与嵌入图片仍相符；超长标题 → `status=partial`、`text_overflow_risk`（停在下限 24pt、不静默缩小）、verify 失败；适配输出指向模板 → 退出 2 且模板 SHA 不变；坏 ZIP → audit 结构化错误退出 2。

### 尚不能证明的（不要把工程自测当效果对照）

- **没有官方三案运行、没有官方分数、没有官方白板/对照或重复试验统计，也没有自报官方增益数字。**本 V1 由独立作者构建，不能读其他作者/版本/测试运行目录；作者阶段的上述工程自测不是基线对照。主进程在作者冻结后另做了独立本地合成对照，见下方追加记录；它不是官方评测，最终是否提升及提升多少应由组织方固定案例和独立评测给出。
- 没有真实用户论文材料的泛化证据；没有跨 PowerPoint/WPS/LibreOffice 版本或跨字体环境的视觉等价证据。已知的 LibreOffice `PICTURE` 占位符 ghost 是本地实渲染发现并据此降级，不代表所有渲染器行为。
- 未证明科研内容正确性或产生学术新知识；工具能核对 spec↔deck，但 spec↔原文必须由 Agent 逐项复核。正式成绩、GitHub 加分与任何相对优势不作自报。

### 主进程独立本地合成对照（作者冻结后追加，非官方）

主进程用三套自建合成夹具，以未参与设计/构建的新测试者分别运行“无 Skill 基线”和本 V1，并独立重开实际产物。三案两边均完成 7/7/8 页，母版/版式/主题均继承目标模板，源图哈希一致、比例误差0、无裁剪；T3 两边均诚实披露缺失原图与合成数据的内部不一致。粗略 V1 的实际效果代理分 38.33/40、基线 38.67/40，差异很小，**不宣称 V1 质量显著超过强基线**；已观察增益是三案稳定交付、较少流程绕行、约16%总耗时节省（近似 active time，基线合计1417.5s、V1合计1196.6s）与可审计复用的确定性报告。详见 [独立本地对照记录](references/LOCAL_INDEPENDENT_VALIDATION.md)。该记录不进入官方自报分或 GitHub 加分。

> 复现自测的命令、文件/哈希、最终渲染版本与未验证项记录在版本根 `BUILD_NOTES.md`（不在提交目录内）。`GITHUB_URL.txt` 当前第一行为 `PENDING_USER_GITHUB_URL`，**正式提交前须由用户替换为真实公开仓库/目录链接，并确认未登录可访问**；占位不加分、不是有效链接。
