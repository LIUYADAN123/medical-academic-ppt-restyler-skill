---
name: medical-academic-ppt-restyler
description: This skill should be used when a user provides an existing PowerPoint presentation and asks to restyle, polish, reformat, template-match, or convert it into a consistent medical academic presentation. It preserves the original slide count, slide order and text, rebuilds each page semantically from the 42-page Golden Sample layout system, generates an HTML preview first with real browser QA, and produces a native editable PowerPoint with automated content, structure, palette and rendered-visual validation.
---

# Medical Academic PPT Restyler (v2 — HTML-first 语义重建)

医学学术汇报 PPT 语义重建工具。输入一份普通 PPTX,输出:
**逐页语义重排 + Golden Sample 红蓝视觉系统 + 原生可编辑 PPTX + HTML 预览 +
浏览器与 PowerPoint 双重渲染 QA 报告**。

## 与 v1 的根本区别

v1 是"读取 PPT → 关键词分类 → 原形状换色 → 调坐标 → 导出"。
v2 是完整重建管线:

```
源 PPTX → source_manifest.json(全量提取:文本/图片sha/表格单元格/连接线/页幅)
        → slide_model.json(语义理解 + 版式原型规划 + 统一页面模型)
        → HTML 预览(真实 cm 坐标,浏览器渲染)
        → Edge headless QA(DOM 溢出/碰撞/越界检查 + 逐页截图)
        → final.pptx(原生文本框/形状/连接线/表格/图片,绝不整页贴图)
        → 内容/结构/调色板/页幅 QA + compare_decks 结构对比
        → PowerPoint COM 真实渲染 → 逐页 PNG + contact sheet
```

HTML 与 PPTX 渲染自**同一份 slide_model.json**,不会出现两套布局。

## 铁律(每次都要遵守)

1. **不修改任何文字内容**——数字、单位、公式、参考文献一字不动。
   验证用 `qa_content.py`(逐页文本包含性检查)。
2. **不增删页面、不改变页面顺序、不重排研究逻辑**。
3. **不将整页 HTML 截图塞回 PPT**——产出必须是原生可编辑对象。
4. **只用红蓝调色板**(assets/theme/style-profile.v2.json 的 allowed 列表),
   禁止引入绿/紫/黄/橙等新色相;所有源颜色经 `remap()` 归入红蓝体系。
5. **源文件永不改动**;输出全部写入独立输出目录。
6. **每份输入 deck 单独处理、单独输出**,禁止把不同页幅的 deck 合并;
   页面尺寸严格保留源值(EMU 级精确,含 C 类 29.718×18.034 非标准尺寸)。
7. 不为每段文字强行加图标;同组同级图标全有或全无。
8. 不逐页询问用户设计意见——视觉规范冻结在 style-profile.v2.json。

## 工作流:一条命令

```bash
python scripts/run_pipeline.py INPUT.pptx --outdir OUT_DIR [--skip-render] [--no-html]
```

| 阶段 | 模块(scripts/v2/) | 作用 |
|---|---|---|
| 1 extract | `extract.py` | 全量提取:文本段落/run、图片 blob+sha256+裁切、表格逐单元格(填充/字体/合并/列宽)、连接线真实端点与箭头、组变换、页幅 EMU → source_manifest.json + media/ |
| 2 plan | `semantics.py` + `layouts.py` | 页面 chrome 分离(标题/分节标签/分隔线/页码/结论条)→ 内容结构识别(容器卡/流程图/原生表格/对齐网格/时间轴/图形展示/多级文本)→ 版式原型(L01–L31 决策表)→ 统一设计原语 |
| 3 html | `render_html.py` | slide_model → 逐页 slide_NN.html(精确页幅)+ preview.html 总览;图片走真实文件 |
| 4 qa_html | `qa_html.py` | Edge headless:逐页截图(html_render/*.png)+ dump-dom 内嵌 QA 脚本真实测量 DOM(越界/文字溢出/文本碰撞)→ html_qa_report.json |
| 5 pptx | `render_pptx.py` | slide_model → final.pptx:文本框/圆角卡/胶囊/圆形徽章/预设形状/连接线(三角箭头)/原生表格(单元格级样式+合并)/原生图片(裁切保留) |
| 6 qa_content | `qa_content.py` | 内容完整性(逐页文本、表格单元格)、页幅、越界对象、图片 sha256、无整页贴图、非 noop、调色板 → qa_content_report.json |
| 7 compare | `compare_decks.py`(修复包) | 源/输出结构对比报告 comparison-report.json |
| 8 qa_office | `qa_office.py` | PowerPoint COM 逐页导出 PNG + contact_sheet.png(只读打开,不保存) |

退出码 1 = 强制门 FAIL(此时必须修复重跑,不得交付)。

## 输出目录结构

```
OUT_DIR/
  source_manifest.json     # 阶段1 提取清单(含 source_sha256)
  slide_model.json         # 阶段2 统一页面模型(layout_id + 设计原语)
  media/                   # 源图片资源
  html/                    # 阶段3/4:slide_NN.html + preview.html
  html/html_render/*.png   # 浏览器逐页截图
  html_qa_report.json      # 浏览器 QA(溢出/碰撞/越界)
  final.pptx               # 最终可编辑 PPTX
  qa_content_report.json   # 内容/结构/调色板门
  comparison-report.json   # 结构对比
  render/slide_NN.png      # PowerPoint 真实渲染
  render/contact_sheet.png # 全 deck 缩略总览
  pipeline_summary.json    # 各门状态汇总
```

## 异常处理(只有异常页面才需要模型介入)

1. `qa_content_report.json` FAIL → 查 `missing_text_blocks` / `out_of_bounds_objects`,
   属内容缺失必须立即修复(通常是布局构建器丢失元素),不得交付。
2. `html_qa_report.json` 有 text_overflow / collision / out_of_bounds →
   只看涉及页,调整对应版式构建器参数(字号 fit / 行高 / 间距)后重跑阶段 3-4。
3. `comparison-report.json` 的 slide_dimensions FAIL → 页幅 EMU 不一致,检查
   `width_emu` 是否传入渲染器;ordered_text FAIL 可忽略(v2 允许文本重分组,
   内容完整性由 qa_content 把关)。
4. SmartArt/OLE/图表 → 保护性保留并报告,绝不静默删除。
5. 结构性 PASS ≠ 视觉 PASS。交付前必须人工查看
   `render/contact_sheet.png` 与重点页全尺寸 PNG。

## 版式原型(assets/layouts/layout-catalog-v2.json)

语义决策表在 `semantics.py: choose_archetype`,按内容关系选择:
封面/结束(L01)、三卡概览(L02)、双栏对照(L04)、四象限(L05/L11)、
原生表格矩阵(L06/L13/L14)、大问题+支柱(L07/L09/L19)、编号步骤(L10)、
漏斗/分支/系统流程(L03/L12/L16/L21,保留连接线拓扑)、时间轴(L18)、
甘特/进度网格(L25)、风险-应对矩阵(L27)、图形展示页(几何保形)、
参考文献双列(L31,8–8.6pt 例外字号)、多级文本(L10 变体)。
新增版式时:在 `layouts.py` 加原语构建器 + `semantics.py` 注册映射。

## 关键参考(按需加载)

- `references/golden-sample-42p-analysis.md` — 42 页 Golden Sample 逐页审计。
- `references/layout-catalog.md` / `assets/layouts/layout-catalog-v2.json` — 版式语法。
- `references/html-first-rebuild-contract.md` — 架构契约(两条管线职责)。
- `diagnosis/root-cause-report.md` — v1 失败根因(避免回归)。
- `assets/theme/style-profile.v2.json` — 视觉参数(实测字号/颜色/几何)。
- `tests/quality-gates-v2.json` — 验收标准与阈值。
- `references/pitfalls.md` — python-pptx/OOXML 已知坑。

## 环境依赖

- 必须:Python 3.10+,python-pptx,Pillow。
- 浏览器 QA:本机 Microsoft Edge(headless 模式,无需安装任何 Python 包)。
- Office 渲染 QA:本机 PowerPoint(COM 自动化;无 PowerPoint 时该阶段跳过,
  交付前必须改用 WPS/LibreOffice 人工渲染检查)。
- 不依赖 Node.js/playwright/pip 网络。

## 私有参考材料

`medical_academic_ppt_repair_pack*/private_reference_pages/` 是 Golden Sample
私有截图,仅本地视觉对照用,**严禁提交到任何公开仓库**(.gitignore 已配置)。
