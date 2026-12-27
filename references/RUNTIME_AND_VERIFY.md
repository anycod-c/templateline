# 运行、验证与排错

## 1. 运行时与安装

本 Skill 无服务端、无网络调用、无个人绝对路径。提交包全部是 UTF-8 文本；平台把提交目录安装到 `/skills/weekly-skill`。调用入口是 `scripts/templateline.py`，同目录 `tl_ooxml.py` 必须随包保留（同目录导入）。

| 能力 | 依赖 | 缺依赖时 |
|---|---|---|
| `audit`、`bootstrap` | Python 3.10+ 标准库（本机自测 3.12） | 不可用才退出 2 |
| `adapt` | `python-pptx`（自测 1.0.2）+ `lxml` | 退出 2 `capability_missing`；不产生空壳 deck |
| `verify` 结构检查 | 标准库；独立重读 | 同上，不依赖 `adapt` 在内存中的状态 |
| `verify --pdf` | 可选 `pypdf`（自测 6.21.4） | warning；不把没读的 PDF 说成已验证 |
| `verify --previews-dir` 非空 | 可选 `Pillow`（自测 12.3） | 仍检查 PNG 数量/签名；内容非空降级 warning |
| PDF/PNG 产生 | 不捆绑渲染器；用运行时真实可用的 PowerPoint/LibreOffice/DSH 文档工具 | 不伪造；报告渲染未验证或限制 |

安装只需放置目录并保持结构：

```
/skills/weekly-skill/
  SKILL.md
  SUBMISSION.md
  GITHUB_URL.txt
  scripts/templateline.py
  scripts/tl_ooxml.py
  references/…（说明）
  examples/minimal_spec.json
```

若环境有多个 Python，先逐个运行 `-B <entry> version`，选择 `dependencies.python_pptx` 非 `null` 的那个给 `adapt`/`verify`。不要假定 `python`、`python3`、pip、网络或 root 权限都存在。`-B` 防止运行期 `__pycache__`，但不影响功能。

## 2. 标准调用顺序（以实际输入名为准）

```bash
SKILL=/skills/weekly-skill
PY=/实际可用解释器/python
TL="$SKILL/scripts/templateline.py"
mkdir -p /app/work/tl /app/output

"$PY" -B "$TL" version
"$PY" -B "$TL" audit --input /input/target.pptx --out /app/work/tl/target.audit.json

# 可选起始稿迁移：先抽取为明确 draft，绝不把草稿直接交付
"$PY" -B "$TL" bootstrap \
  --template /input/target.pptx \
  --starter /input/starter.pptx \
  --case /input/case.json \
  --out /app/work/tl/bootstrap

# 按实际材料编写 /app/work/deck_spec.json（见 SPEC.md）
"$PY" -B "$TL" adapt \
  --template /input/target.pptx \
  --spec /app/work/deck_spec.json \
  --out /app/output/deck.pptx \
  --report /app/output/adapt_report.json \
  --assets-root /input

# 真实渲染到 /app/output/deck.pdf 与每页 PNG（按实际工具），并逐页目审
# …

"$PY" -B "$TL" verify \
  --template /input/target.pptx \
  --spec /app/work/deck_spec.json \
  --deck /app/output/deck.pptx \
  --adapt-report /app/output/adapt_report.json \
  --assets-root /input \
  --pdf /app/output/deck.pdf \
  --previews-dir /app/output/previews \
  --require-render \
  --report /app/output/verify_report.json
```

上述文件名是占位示例。**没有固定要求必须叫 `deck.pptx`、`target.pptx`、`/app/work/tl`。** 以 `task.md` 的 `output_contract`/`case.json` 为准；把报告、PDF/PNG、`result.json` 用任务约定的名字写到 `/app/output`，中间物放 `/app/work`。工具不读取或假设任何隐藏 case。

### 起始稿迁移

`bootstrap --starter` 会把旧页标题/副标题/正文段落/备注/嵌入栅格图片提取到 `deck_spec.draft.json` 与 `assets/`；非占位的旧文本框保留为显式 `textbox`（带原盒英寸）；表格、图表、组合、无法映射的辅助位记 `warnings` 不悄悄忽略。草稿中 `draft:true`、每页 `needs_review:true`、`evidence:[]`，所以直接适配会得到 evidence error/review warning。正确流程是：**读旧稿 → 核对原始论文材料 → 在 draft 上补/改 title、要点、证据、讲稿与限制 → 保存 curated spec → adapt 到目标模板**。旧稿的 layout 名/主题不会直接沿用，目标版式按 curated 的 kind/显式 layout 重新选，所以是“迁入目标版式”，不是复制旧页或换色。

## 3. 命令与退出码

| 命令 | 输出（stdout） | 退出码/关键参数 |
|---|---|---|
| `version` | 工具版本、Python/pptx/lxml/Pillow/pypdf 能力探测 | 0 |
| `audit --input F [--out A.json]` | 有 `--out`：full 审计写文件 + compact 摘要 stdout；无 `--out`：full JSON stdout | 0；坏包/缺失 2 |
| `bootstrap --template T --out WORK [--starter S] [--case C] [--force]` | 生成 template audit、starter audit（可选）、`deck_spec.draft.json`、`assets/`（如有）、bootstrap summary；stdout 同 summary | 0；已有输出且未 `--force` 时 2（防误覆盖） |
| `adapt --template T --spec J --out O.pptx [--report R.json] [--assets-root D] [--strict]` | 写出 O；stdout 为摘要，完整报告在 R 或 stdout 不含 full | 正常 0；输入/依赖错误 2；`--strict` 且仍 warning/error → 3；**即使 `status=partial`，写出部分工件时默认仍为 0**，必须看 `ok/status` 和报告 |
| `verify --template T --spec J --deck O.pptx [--report R.json] [--adapt-report A.json] [--assets-root D] [--pdf P] [--previews-dir X] [--require-render] [--strict]` | stdout 摘要 + 失败检查节选；full 报告写 R | 0 = 无 error 且没有 strict 不符；1 = 检查失败或 strict 下 warning；输入/依赖缺失 2 |
| `--force`（仅 bootstrap） | 只覆盖同目录的生成草稿/审计（同名资产也需 --force） | 不用于输入目录/模板；不要滥用 |

**默认 adapt 即使 `partial` 也不返回非零**，这样 Agent 能拿到部分工件和报告继续修。要自动门禁，读 JSON 的 `status == "ok"`，或使用 `--strict` 并在失败后修复重跑。任何 `--report` 都不应与模板/spec/deck 等输入同一路径；`adapt` 绝不以输出路径覆盖模板/spec，`verify` 也不覆盖输入报告。

## 4. 真实渲染与目审

CLI 不调用 Office，也不伪造预览。可用途径取决于平台实际提供的工具（不能假定 `soffice` 一定在 PATH）：

- DSH 环境提供文档转换/渲染工具时（例如 `document_convert` 转 PDF、`document_render` 出逐页 PNG，或 `pdftoppm -png` 把真实 PDF 转图），把生成的 PDF/PNG 复制/保存到 `/app/output`。文档工具返回的临时路径可能过期；及时复制到最终输出。
- 平台本地 PowerPoint COM（Windows）或 LibreOffice 无头转换（若二进制可用）均可，条件是实际操作成功、页数一致且图可看。
- 若没有渲染器/导出失败：记录**实际错误/不可用**，可保留可编辑 `.pptx` 作为部分交付，把 `rendered_checked=false`、限制与未验证项写入 `result.json`；不得写“PDF 已生成”或把未验证说成通过。

**目审清单（每页都看）**：

1. 页数、顺序、16:9/4:3 或模板原始宽高比正确；标题/副标题是目标版式样式与位置。
2. 标题不溢出、不只剩一个孤字；正文无截断/压扁/相互遮挡；字号下限可读；层级/行距一致。
3. 图的长宽比正确，坐标轴、图例、单位、小标签能读；没有拉伸或裁掉轴/图例；图注与图号对应并靠近图。
4. 字体告警/替换（例如报表 `Fonts not installed and substituted`）要记录并评估；缺字/方框/乱码不可接受，应换可用字体或标部分交付。
5. 页码/页脚是否统一；封面/收尾/章节页与内容页的风格连续。
6. 渲染文本/页数与 `.pptx` 对得上；备注虽不在页面上，`verify` 会比较真实 notes 与 spec。

`verify` 的 PDF 文本提取依赖渲染器（CJK/连字/转曲可能提取不到）；所以“提取不到标题”是 warning、要目审，不直接判 PDF 内容错。PNG 非空只是标准差/极值启发式；真正可读性/重叠视觉效果仍由目审判定。

## 5. `verify` 检查项（`templateline.verify_report.v1`）

`checks[]` 每项有 `id`、`ok`、`status`、`severity`、`message`、`evidence`（有则）与可选 `slide_index`。`status` 为 `passed` / `passed_with_warnings` / `failed`；`summary.exit_code` 给出按 strict 计算的退出码；`limits[]` 固定声明方法边界。

全局：

- `deck_opens_as_pptx`、`deck_relationship_integrity`（无 broken internal rel）、`target_has_native_structure`、`slide_count`、`no_template_sample_slides`。
- `adapt_report_consistency`（若给 `--adapt-report`：schema、模板/spec/deck 三个 SHA 必须全对）。
- `theme_token_integrity`：slides 显式字体只能是 `+mj-lt/+mj-ea/+mj-cs/+mn-lt/+mn-ea/+mn-cs`，显式颜色只能是 `scheme:`（不出现绝对字体/颜色）。
- `render_artifacts_not_checked` / `render_required_but_missing` / `render_required_but_not_verified`：未给 PDF/PNG 时明确声明未检查；`--require-render` 下既不能缺参数，也不能只“提供了参数”却没有成功检查（如 PDF 路径不存在/不可读或缺少 pypdf），后者会因 `rendered_checked=false` 报 error。

每页：

- `slide_NN_layout_lineage`：重算期望 layout，比对 layout/master/theme 三种 canonical fingerprint。
- `slide_NN_theme_data`：主题色与 major/minor font scheme 与目标主题相等。
- `slide_NN_element_<uid>`：期望文本/位置（原生 idx/type 或自由文本框）实际存在；显式字号均 ≥ 角色下限；盒式 fit 为真；在 slide 边界内；run 字体/色均为主题 token；原生/fallback 身份与规则一致。
- `slide_NN_image_<uid>`：以当前源图文件 SHA 为主（相对 spec/`assets-root` 解析）匹配实际图片；给 `--adapt-report` 时还把报告记录的历史源 SHA 与当前源文件比对，若适配后源图被改动/删除会增加 `slide_NN_image_source_evidence_<uid>` error（历史报告哈希不能掩盖当前源证据变化）；无 crop、长宽比误差 ≤1%、在边界内；期望为原生内容占位符时实际含对应 ph idx，自由图时实际无 ph。
- `slide_NN_no_unexpected_content`：没有残余模板/旧稿/缺图通知等未匹配可见 text/picture。
- `slide_NN_no_visible_overlap`：匹配的可见元素（排除 footer/page_number/date/header）盒交叠面积不超过较小盒的 3.5%；启发式，实际重叠仍需目审。
- `slide_NN_notes_match`：真实 notes 与 spec 文本规范化一致；`notes_present` warning 若空且有要求。
- `slide_NN_evidence_present`：默认非空；否则 error；dict 证据缺 source/locator/ref/quote/location 给 warning。草稿/needs_review → warning。

导出：

- `pdf_page_count`：PDF 页数 = spec 页数；`pdf_page_aspect`：每页 MediaBox 与 slide 宽高比的相对误差 ≤1.5%；`pdf_text_extraction` / `pdf_title_text_parity`：对每页提取文本，匹配标题（去除所有空白后包含）；提取不到/部分匹配是 warning，提示实际查看；依赖缺失为 warning。
- `previews_count`、`previews_png_structure`（PNG 签名/尺寸/非小文件）、`previews_nonblank`（真实解码后灰度标准差≥0.8 且非纯色；Pillow 不可用降级为 warning）。

无法在机器检查中证明的内容（证据是否忠实原文、科学结论、论证强度、可读性美学、官方三案表现）在报告 `limits` 中明确，不应被误读。

## 6. 常见问题修复

| 报告/现象 | 修复 |
|---|---|
| `layout_not_found`，但工件完成 | 读 `layout_catalog` 或 `target.audit.json` 的 `layouts[].name`，给有效版式名/序号；或明确接受工具按 kind 选的替代并保留 warning 说明。不要伪造版式名 |
| `text_overflow_risk` | 精炼文字（保持数字/单位/限定语不变）、拆成两页、换双栏/更大内容位，或给 `box` 用剩余空间；不要降 `min_pt` 来把失败藏掉。工具会保留内容并失败，所以安全 |
| `image_not_placed` | 检查 `asset_input/asset_resolved`；绝对/相对路径与 `--assets-root` 解析一致；PNG/JPEG 是否真实可读；旧稿 EMF/WMF/SVG 可能需转忠实 PNG。确保没有用 HTML 存成 .png |
| `font_origin=free_textbox_preferred` 或 fallback 不贴合模板 | 明确是替代，不能称原生；可换有相应占位符的版式/补 `box`；显式 `layout` 和 `elements` 更可控 |
| 警告 `PICTURE` ghost | 重新选含通用内容占位符的版式（如 “Title and Content/Content with Caption/Two Content” 的 `OBJECT/BODY` 位）；目标模板只有 `PICTURE` 时需人工/目标改由组织方提供；不要把 ghost 裁出视图掩盖 |
| `assert`/渲染字体被替换 | 先看实际渲染器告警；确认主题字体在环境可用，或调整目标提供的主题/明确说明替换；本工具不静默写绝对字体来“修复” |
| 同一 spec 第二次运行 `\\.tmp` 冲突/旧文件 | 工具用同目录 `mkstemp` + `os.replace` 原子替换；输出可重复覆盖（非输入），报告每次更新哈希；不用手工删除输入/模板 |
| `--pdf` 文本提取 warning | 提取是辅助；看实际 PDF/PNG 页面，确认文字显示；若 CJK 文本完全提取不到但视觉正常，在 result 中记录“PDF 文本提取不可用/失败但页面可见”，保持 `pdf_page_count/aspect` 通过 |

## 7. 版本信息

- 工具名/版本：`TemplateLine 1.0.0`；报告 schema：`templateline.audit.v1`、`templateline.adapt_report.v1`、`templateline.verify_report.v1`、`templateline.bootstrap.v1`、spec `schema_version: "1.0"`。
- 本地开发自测环境：Python 3.12.14、python-pptx 1.0.2、lxml 6.1.3、Pillow 12.3.0、pypdf 6.21.4；LibreOfficeDev 26.8.0.3 通过 DSH 文档工具转 PDF，pdftoppm 把 PDF 转成 1100×825 PNG。**这些是本机自测环境，不是官方平台环境保证。**
