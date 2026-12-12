# 根因诊断：为什么当前 Skill 的跨 PPT 迁移效果差

审计日期：2026-12-11。检查对象包括 GitHub `main` 分支、当前提交的 `style-profile.json` / `icon-map.json`、脚本、A/B/C 测试输入、用户上传的测试输出，以及 42 页 Golden Sample。

## 0. 本轮先更新一个事实

之前报告的两个配置文件缺失问题已经被用户修复：当前 GitHub main 中能够找到 `assets/theme/style-profile.json` 和 `assets/theme/icon-map.json`。因此，缺失配置不再是当前版本的主要阻断原因。

但仓库仍然没有真正的 `assets/layouts/` 页面布局库、参考页面图库、HTML 版式组件库；`style-profile.json` 仍然只描述颜色、字体、卡片和图标等设计令牌，无法指导跨页面重构。

## 1. 测试输出的客观证据

### B 测试文件

- 用户提供的 `B_复杂表格流程与多层级文本(1).pptx` 与测试包原始输入 `B_复杂表格流程与多层级文本.pptx` 的 SHA-256 完全一致：`64e62a1a282e508ec5e45ea9325b6ef58735fe662753dc8978c52fd13651c052`。
- 两者均为 9 页、12191695 × 6858000 EMU（16:9），文件字节完全相同。
- 因此，如果该附件被当作 B 的“转换结果”，它实际上就是原始输入，未发生任何处理。不能将该文件报告为已成功套用模板。
- 渲染页中表格表头仍为紫色，流程图仍有紫/绿/黄色，卡片继续沿用输入文件的灰紫色系统，与 Golden Sample 的红蓝系统不一致。

### 15 页 `final.pptx`（A+C 合并结果）

- 文件共 15 页，尺寸为 29.718 × 18.034 cm，即 C 的非标准尺寸。
- 前 7 页是 C 测试内容，逐页文字与 C 原输入一致；后 8 页是 A 测试内容，但顺序为 A 的第 2–8 页在前、A 的封面放在最后。A 的封面从第 1 页移动到第 15 页。
- 因此文件页序不符合“原页序不变”，且 A 原始 16:9 与 C 非标准比例被合并到一个全局尺寸中；这会导致 A 页面尺寸和比例语义失真。
- C 页的标题和布局缺少 Golden Sample 的完整标题系统与统一总结条，多个页面保留简单蓝色标题/浅色说明条/空白大区域，缺少具有内容语义的视觉锚点。

## 2. 仓库代码的结构性问题

### 2.1 HTML-first 只是文档声明，不是执行事实

`SKILL.md` 和 README 声称 HTML preview first，但 `scripts/run_pipeline.py` 实际顺序为：inspect → manifest → classify → theme → layout → icons → validate PPTX → build HTML preview → validate HTML → optional render。也就是说先修改 PPTX，最后才生成 HTML。

**修复：** 新架构必须先得到语义化 Slide Model 与布局规划，再生成 HTML 预览；设计确认后，PPTX renderer 从同一份 Slide Model 生成原生可编辑对象。

### 2.2 页面分类没有驱动布局

`classify_slides.py` 只依据标题和关键词写入 `slide.type`。当前 `apply_theme.py`、`fix_layout.py`、`add_icons.py` 并没有根据页面类型选择不同的构图。分类结果基本没有参与实际排版决策。

**修复：** 必须有 `layout_catalog` + `layout_planner`；页面类型必须被 HTML renderer 和 PPTX renderer 消费。

### 2.3 现有 apply_theme 只会在原几何结构上换色/改形

`apply_theme.py` 大量按原始 shape 的 fill、height、width 判定 capsule/card，并全局加粗/放大 run。它没有理解页面上的“问题—证据—结论”“分支—汇聚”“时间轴”“矩阵”等语义。原来是条框的页面仍然是条框，只是换了红蓝色、圆角和阴影。

**修复：** 建立页面级布局重构，不把“改变 shape 样式”等同于“模板迁移”。

### 2.4 表格单元格没有得到完整样式审计

`build_manifest.py` 对表格主要提取 cell text；HTML renderer 只用一个简单 CSS table 重画，不保留源表格各单元格的填充/字体/边框/合并信息。`validate_pptx.py` 主要检查普通 shape fill/run color，没有逐 cell 检查 table style。

**修复：** 表格必须提取行列、cell text、merge state、fill、line、font、alignment、margins；输出和验证都逐单元格处理。

### 2.5 图片/连接线/图表/非标准尺寸的信息不完整

Manifest 对 picture 只记录坐标，HTML 用图片占位块替代；对 chart 只记录 bbox；连接线和连接端点没有完整进入模型；HTML 固定 1280×720 与固定 `PX_PER_CM`，不是按每个源 deck 的实际比例生成。

**修复：** 保存图片 blob/hash/crop/rotation/transparency/z-order；连接线保存端点和箭头；图表保留 chart data 或以可编辑 SVG/shape 受控重建；画布按 slide width/height 动态计算。

### 2.6 视觉检查不是真实浏览器渲染检查

`validate_html.py` 只根据 PPT 坐标和字符长度估算文字框范围，没有调用浏览器排版引擎；`build_html_preview.py` 存在默认色值可能输出 `##263443` 的 CSS bug。

**修复：** Playwright/Edge/Chrome 对 HTML 做真实截图和 DOM bounding-box 检查；只有异常页交给模型看；最终 PPTX 再用 WPS/PowerPoint/LibreOffice 渲染。

### 2.7 自动添加图标依赖“形状几何”，不依赖页面语义

`add_icons.py` 的主要触发条件是“深色胶囊标题”“浅色卡片左侧短标签”。它不是先根据页面内容分析眼底/肾脏/AI/模型评价的语义，再规划视觉主体。图标数量可能增加，但布局依然不合理。

**修复：** 先从文本/标题/上下文得到 semantic roles，再匹配 icon-map；图片是布局的一部分，不是最后在原坐标上贴徽章。

### 2.8 自动布局修复会单独移动文字框

`fix_layout.py` 只估算文本框矩形并向下移动文字框，不同步移动背景卡片、连接线、同组元素或表格行；估算文本高度也不是真实字体排版。

**修复：** 先在 Slide Model 中对组件组整体布局，禁止对已成组的标题/卡片/连接线单独推挤；碰撞用真实 HTML DOM 结果识别。

## 3. 为什么 Compaction 不是主因

Compaction 可能丢失未写入文件的审美讨论，但本次失败在当前代码中有直接证据：HTML 是后置、分类未驱动布局、图片被占位、表格 cell 未重绘、验证器不查 cell fill。即使不发生上下文压缩，按现有执行逻辑也不会稳定实现 Golden Sample 级的页面重构。

## 4. 根本整改方向

把 Skill 从“PPTX 原地套色脚本”升级为“语义分析 + 页面布局规划 + HTML-first 预览 + 原生 PPTX 渲染”。保留现有安全工具，但不把当前 pipeline 当成可迁移版式引擎。详见 `references/html-first-rebuild-contract.md` 和 `prompts/CLAUDE_CODE_REBUILD_PROMPT.md`。
