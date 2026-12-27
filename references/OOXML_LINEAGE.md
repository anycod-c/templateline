# 原生 OOXML 血统与适配规则

## 1. 为什么不是“换个颜色”

“看起来像模板”不是血统证明。TemplateLine 把目标 `.pptx` 的 ZIP/OOXML 当只读证据源，审计实际关系链：

```
presentation.xml
  └─ sldMasterId@r:id → slideMasterN.xml
       ├─ theme relationship → themeN.xml（colors / majorFont / minorFont）
       └─ sldLayoutId@r:id → slideLayoutM.xml
            └─ slide.xml → slideLayout relationship
```

`tl_ooxml.py` 只用 Python 标准库（`zipfile`、`xml.etree.ElementTree`、`hashlib` 等）解析这些部件；不依赖 `python-pptx`，因此可用于先读模板/起始稿、能力探测和独立复核。

## 2. `audit` 实际读什么

对每个 `.pptx`，`audit` 输出 `templateline.audit.v1`，包括：

- **输入身份**：路径、字节数、SHA-256；ZIP 完整性/可读性。非 OOXML/损坏包给结构化错误，不猜测内容。
- **包级关系完整性**：遍历每个 `.rels`，解析内部关系的 `Target`（含相对 `../slideLayouts/...`、`/ppt/...`），断言目标部件存在；外部关系不要求本地存在。缺失会进入 `diagnostics`。
- **母版**：每张 master 的 `path`、`name`、`master_fingerprint`、`theme_path`、`theme_fingerprint`、母版占位符（类型/idx/名称/几何）与 `txStyles` 是否存在；按 presentation 的 `sldMasterId` 顺序记录。
- **版式**：每张 layout 的 `order`、所属 `master_order/name/path`、`layout_index`、`name`、`type`、`path`、`preserve`、`fingerprint`、`theme_path`、`master_fingerprint`、`theme_fingerprint`、占位符列表与 `placeholder_counts`。占位符几何先读 layout 自身 `a:xfrm`；自身缺几何时按 idx（其次类型）继承 master 占位符，并记录 `geometry_source`（`shape`/`layout`/`master`/空）。不会把默认模板几何冒充目标值。
- **主题**：从 master 的 theme relationship 读取主题名、`clrScheme` 12 个槽位（含 `sysClr.lastClr`/`srgbClr`/`schemeClr` 等的解析结果）、`fontScheme` 的 major/minor `latin`/`ea`/`cs` 与脚本字体列表；`theme fingerprint` 用于比对。
- **幻灯片**：按 `sldIdLst` 顺序记录 `slide path`、`layout_path/name/order/fingerprint`、`master_path/name/fingerprint`、`theme_path/fingerprint`、`showMasterSp`，以及每页 shapes。`shapes[]` 包含 shape_id/name/kind、占位符（idx/type/name）、几何（原生/继承布局或母版，并记录 source）、旋转、段落（text/level/bullet/显式字号/行距/段后）、显式字体 typeface 与主题/绝对色彩标记。不是整页图片抽取：真实 `a:p`/`a:r`/`a:t` 文本被单独读出。
- **图片**：对每个 `p:pic`，沿 slide rels 找 `a:blip@r:embed`，读媒体路径/存在性/SHA-256；用 PNG/JPEG/GIF/BMP 头解析（可选 Pillow 兜底）像素尺寸；记录 `a:srcRect` 四边 crop、显示盒、`aspect_distortion_pct`：

  ```
  visible_aspect = (px_w × (1-left-right)) / (px_h × (1-top-bottom))
  displayed_aspect = ext_cx / ext_cy
  distortion_pct = (displayed_aspect / visible_aspect − 1) × 100
  ```

- **备注**：沿 slide rels 找 notesSlide，只提取 notes body 的段落文本（保留段落边界），记录 notes part fingerprint；notes 不混进幻灯片正文。
- **其他对象**：graphicFrame 识别 table（行/列）、chart、diagram；group 记录子项数。V1 不会自动把这些复杂对象变成原生对象；`bootstrap` 会显式点名未迁入。
- **显式样式观测**：当前 slides 上显式声明的字体 typeface 与颜色（`scheme:`/`#HEX`）。主题本身另在 `themes` 里。
- **启发式文本适配估计**：对带非空文本、可解析几何的 shape，如果 run 无显式字号，用占位符角色默认字号估计。输出明确标记 `confidence=heuristic_explicit_sizes_only`；它不是渲染结果。`adapt`/`verify` 的受控页会写显式字号，估计更可复算。

`bootstrap` 另将目标审计和可选起始稿审计落盘；`verify` 从零重读模板与输出，不信任适配报告的自述。

## 3. 指纹是什么，能/不能证明什么

`fingerprint_part(pkg, part)` = SHA-256(规范化 XML 的 UTF-8 字节)。规范化用 ElementTree C14N，`strip_text=True`；目标是消除无意义的缩进/前缀/属性顺序差异，让 `python-pptx` 重存未修改的部件仍可比。

`verify` 对每页：

- 由 `spec` + 目标审计确定性重算应当选的 layout；
- 用**模板 layout 的 fingerprint** 对输出 slide 的 `layout_fingerprint`；
- 用期望 layout 的 `master_fingerprint`、`theme_fingerprint` 对输出对应值；
- 另比较主题颜色和字体数据；
- 用元素分配规则重算每角色应落在哪个原生占位符 idx/type，或应使用替代文本/图片；再到实际输出重读形状、文本、备注、图片 SHA、crop、aspect。

这些证明的是**本输出文件中的 OOXML 关系与部件身份**（以及元素实际所在 shape/占位符）。它不证明：
- 视觉效果一定好看、字体在渲染机安装了、无文字重叠/截断（这些靠实际渲染与人工/Agent 目审；`verify` 只给盒式估计/启发式）；
- 论文数字/引用正确、论证充分（`verify` 只核对 spec 到 deck 的一致性；spec 本身到来源的忠实性需 Agent 对照原文）；
- 平台官方评测得分或相对基线的增益（本地合成自测没有这些结论）。

## 4. 适配怎样落入原生继承

`adapt` 用 `python-pptx.Presentation(target)` 打开**目标模板本身**，在内存副本中通过 presentation 的 slide id 关系移除模板自带的示例幻灯片，保留 masters/layouts/themes/notesMaster。然后 `slides.add_slide(chosen_layout_obj)`，把目标布局克隆到每页。输出包不重新生成默认母版，也不把整页转成图片。存盘前在 `io.BytesIO` 完成，再重写 ZIP 元数据：

- 所有 ZIP 条目时间固定 1980-01-01，权限/系统字段归一，条目顺序沿用原包；压缩级别固定；
- 若主内容类型是 `.potx` 的 `template.main+xml`，替换为 `presentation.main+xml`；
- 其他 OOXML 载荷字节不改（除了 python-pptx 写入的 slide/notes/rels/core 等正常变更）。

因此在同一 Python/库运行时与相同输入下，重复 `adapt` 的 `.pptx` 字节可一致；报告时间戳/路径除外。报告保存实际 SHA-256，不用它推断跨运行时字节相等。

## 5. 文本、主题与占位符的精确边界

- 对标题/副标题/正文/图注等原生占位符：保留 slide clone 的 `p:sp`、`p:ph`（idx/type/name）、布局/母版关系；`tf.clear()` 后写入可编辑 run/段落。几何未指定时不变；`box` 或图注预留时才写显式 xfrm。
- 写入 run 的字号是显式 `sz`（选自阶梯），行距/段前段后也是显式值；不写 `<a:latin>`/`<a:ea>`/`<a:cs>` 到原生 run，不写绝对颜色。因此字体家族、色彩、部分 inherited paragraph/list properties 仍由目标 layout/master/theme 决定。字号/段距的调整是有意的“格式适配”，逐条记录在报告里。
- 自由文本框是新建的 `p:sp`（`txBox=1`，没有 `p:ph`），不冒充继承占位符。其 run 用 DrawingML 主题引用：`latin` 槽必须叫 `+mj-lt` / `+mn-lt`（不是 `+mn-latin`）；`ea`/`cs` 为 `+mj-ea/+mn-ea`、`+mj-cs/+mn-cs`。颜色写 `a:schemeClr val="tx1"`，由目标 master 的色映射决定。`verify` 只接受这六种主题字体 token 与 `scheme:` 颜色，能拦住此前 `+mn-latin` 这类看似主题、实际会被渲染器当成字体名替换的错误。
- 自由正文段落显式写 `a:buFont` + `a:buChar`（一级 `•`，二级及以下 `–`）和 `marL/indent`，不会因没有 placeholder list style 而变回无项目符号的散段。原生正文依赖目标 layout/master 的 bullet 继承。
- 页码是 `a:fld type="slidenum"`；field id 用 `uuid5("…/"+元素 uid)` 生成，稳定可复现。默认无页码；`design.auto_page_numbers=true` 或每页 `page_number` 开启。因为 python-pptx 不克隆布局辅助占位符，V1 的页码/页脚/页眉/日期文字使用自由文本框（字体/色仍引用主题）。

## 6. 图片占位符与 LibreOffice 真渲染的经验结论

本地真实渲染暴露了两个重要事实（已据此定策略）：

1. `python-pptx` 的 `PicturePlaceholder.insert_picture`（以及其低层 `CT_Picture.new_ph_pic`）可生成 `p:pic/p:ph type="pic"`，但当 `PICTURE` 型版式位不是实际正常覆盖时，LibreOffice 26.8 的 PDF 渲染会在原布局位置留下 “Double-click to add an Image” ghost prompt 和虚线框。公版 API 也有同样现象。因此 V1 **不优先使用 PICTURE 型占位符**：版式评分对它重罚，分配顺序先 `OBJECT`/`BODY`。
2. 把图片插入 `OBJECT` 通用占位符（`p:pic` 带对应 `p:ph idx`，由 `python-pptx` 的 `CT_Picture.new_ph_pic` 辅助构造并替换原 `p:sp`）时，LibreOffice 26.8 的真实渲染没有 ghost prompt；图片仍可编辑且保留目标占位符关系。V1 在候选类型为 `OBJECT`/`BODY` 时走这条原生路径。若分配结果仍是 `PICTURE`（例如版式只有 `PICTURE+BODY` 而没有 `OBJECT`，此时编码会把 `PICTURE` 当主图位、`BODY` 留给图注；或用户显式指定 PICTURE），则移除该候选占位符并用自由图片 + warning，且报告不把它写成原生。另只要所选版式含任何 `PICTURE` 型占位符，就发 `picture_placeholder_layout_renderer_risk` warning，即使占位符已被移除，渲染器 ghost 风险仍可能残留（本地试验里移除 slide 占位符后布局 prompt 仍被 LibreOffice 显示）。需要作者换版式或在真实 PowerPoint/渲染器中人工确认。

这条策略来自本机合成样例的渲染证据，不保证所有 PowerPoint/LibreOffice/WPS 版本行为完全一致。每次正式运行仍须以实际渲染器目审为准，并在 `result.json` 的检查/限制中保留渲染器与警告。

## 7. 为何本地 synthetic 自测不是官方评测

- 目标模板为脚本自构：基于 `python-pptx` 默认包改造主题色/字体并重命名 layout，特地加入一张“SAMPLE RESIDUE”起始页测试移除；并非组织方隐藏模板。
- 输入完全合成，图是 Pillow 画的假“剂量—反应”占位图，明确写 `engineering self-test only`；不含真实科研内容。
- 已测的是工程性质：模板继承、关系链、确定性字节、字号阶梯、原生/替代诚实性、图长宽比、缺图/溢出/缺版式处理、兼容 `python-pptx` 重开、真实 LibreOffice 导出 8 页及 PNG。未宣称官方三案覆盖、科学正确性、相对基线增益或任何分数。
