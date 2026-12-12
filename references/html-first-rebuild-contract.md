# HTML-first 视觉重构引擎：实现契约

## 1. 两条管线的职责

- **分析管线（确定性）**：读取 PPTX，提取文本、图片、表格、形状、连接线、尺寸、颜色、字体、对象顺序、组关系和 z-order。
- **设计管线（模型辅助）**：只读取压缩后的结构化 Manifest，对页面语义和信息关系进行判断，选择布局 archetype，产出 `slide_model.json`。
- **HTML renderer（确定性）**：从 slide_model + style profile + layout catalog 生成浏览器预览。
- **PPTX renderer（确定性）**：从同一 slide_model 生成原生 PowerPoint 文本框、形状、线条、表格和图片。
- **QA 管线（确定性+真实渲染）**：验证文字/页序/页幅/对象保存；浏览器检查 HTML；Office 引擎渲染最终 PPTX。

## 2. 不能再采用的旧流程

禁止：`source PPTX → 批量改色/放大字体/加图标 → final PPTX → 从 final PPTX 镜像 HTML`。

新流程：`source PPTX → source_manifest.json → semantic analysis → slide_model.json → HTML preview → browser QA → final PPTX → Office render QA`。

HTML 和 PPTX 必须共享同一个 `slide_model.json`。HTML 不得只是对原始 shape 坐标的 post-hoc 镜像。

## 3. Slide Model 的最小结构

每页至少保存：
- `source_slide_index`、`source_size`、`target_size`、`layout_id`、`section_label`；
- `title`、`takeaway`、`content_blocks`、`semantic_roles`；
- `elements`：类型、内容、坐标（归一化+实际单位）、字体、颜色、图标语义、图片资源ID、裁切、旋转、透明度、z-index；
- `tables`：完整 cell matrix、合并关系、cell styling；
- `connectors`：起点/终点、箭头方向、连接的 element id；
- `preservation`：source id、source text hash、image sha256、不可重建标记。

## 4. 页面规划逻辑

1. 提取标题、段落、表格、数字、来源、时间、比较关系、因果/流程关系。
2. 判别页面主意图：说明、比较、分组、步骤、时间变化、矩阵、模型、结果、参考文献、封面/结束。
3. 根据内容关系选 layout archetype；不要只根据关键词选择。
4. 决定视觉锚点：大数字、图标、流程节点、时间条、风险标记、表格列头。
5. 进行布局装配，确保内容先完整落位，再处理字号与间距。
6. 生成 HTML 预览。

## 5. 表格、图片、连接线和页面尺寸

- 表格必须保存 cell-level text/fill/font/line/alignment/merge/margin。
- 图片必须保留二进制内容、裁切、比例、rotation、transparency、z-order；HTML 显示真实原图。
- 连接线必须保留端点和箭头；不能只保留线条的外接矩形。
- 图表应保留系列/类别/数值或明确标注“不可编辑原生图表，采用可编辑形状重建”。
- 页面尺寸是 presentation-level 属性；同一 PPTX 不能混合多个页幅。每个输入 deck 单独输出，不能把 A/B/C 不同页幅的 deck 拼接成一个输出。
- C 类测试必须保留 29.72×18.03 cm，不可强制改为 16:9。

## 6. HTML 实际渲染

- 使用 Playwright 或本机 Edge/Chrome，对 `preview.html` 进行真实截图。
- 页面 CSS 使用 `aspect-ratio: sourceWidth/sourceHeight` 或按实际宽高计算；禁止固定 1280×720。
- 所有图片走真实文件路径或 data URL，不允许用占位符替换。
- 用 DOM `getBoundingClientRect()` 检查元素是否溢出容器、文本是否实际发生碰撞。
- 文字颜色、字体、字号、行高、文本对齐必须与 Slide Model 一致。
- HTML 页面截图只用于检查，绝不能整页截图回填为 PPT。

## 7. PowerPoint 输出

优先输出可编辑对象：TextBox、AutoShape、Connector、Table、Image。
- 不要把一个页面的所有组件扁平化成一张图片。
- 表格可选择原生 Table 或 shape-based grid，但必须保留 cell 内容和可编辑性。
- 图标可作为独立 SVG/PNG 图片对象。
- 不支持安全重建的 SmartArt/OLE/media/chart 先保护性原样保留并报告，不可静默删除。

## 8. 三层验收

### 内容层
页数、页序、文字块顺序、表格 cell 顺序、图片 hash、单位/公式、参考文献均与输入一致。

### 结构层
页幅一致、形状可编辑、主题色及表格 cell 色彩受控、连接线存在、图像数量/哈希保存。

### 视觉层
HTML 浏览器截图和最终 PPTX 渲染均检查；页标题结构、卡片布局、视觉锚点、留白、字号层级、布局多样性与 Golden Sample 一致。

视觉层不能由几何估算自动 PASS。视觉评估报告必须列出页码、问题和图像证据。

## 9. 运行效率与 Token 控制

- 大模型只读取 `manifest_summary.json` 和有疑问的页面结构，不输出全部 42 页原始 XML。
- 每页 HTML 设计确定后记录 `layout_id` 和 `design_hash`。未变化页面跳过。
- 页面修改只重渲染变更页；最终交付再整套渲染一次。
- 模型仅检查异常页面；没有异常时不把全部渲染图重新送入上下文。
- 图标先查本地语义缓存；缺失才生成。
