# medical-academic-ppt-restyler (v2)

医学学术汇报 PPT **语义重建**工具(Claude Code Skill)。

给它一份普通 PPTX,它先理解每页的内容组织方式,从 42 页 Golden Sample
(`项目汇报.pptx`)提炼的版式目录中选择匹配的版式原型,重建整页布局,输出
**原生可编辑**的红蓝视觉规范 PPTX + HTML 预览 + 浏览器与 PowerPoint 双重 QA 报告。
文字内容、页数、页面顺序、页面尺寸默认一律不动。

## v2 架构(HTML-first,与 v1 的"原地换色"完全不同)

```
源 PPTX ──extract──▶ source_manifest.json     全量提取(文本/图片sha/表格单元格/连接线端点/页幅EMU)
        ──plan───▶   slide_model.json        语义理解 + 版式原型(L01–L31) + 统一页面模型
        ──html───▶   slide_NN.html            真实 cm 坐标预览(动态页幅,非固定16:9)
        ──qa_html──▶ html_qa_report.json     Edge headless 真实布局引擎:溢出/碰撞/越界 + 逐页截图
        ──pptx───▶   final.pptx               原生文本框/形状/连接线/表格/图片(绝不整页贴图)
        ──qa_*───▶   qa_content_report.json   内容完整性/页幅/越界/图片sha/调色板/非noop
                     comparison-report.json   compare_decks 结构对比
        ──office──▶  render/*.png             PowerPoint COM 真实渲染 + contact sheet
```

HTML 与 PPTX 由**同一份 slide_model.json** 驱动,布局不会分叉。

## 版式系统(来自 42 页 Golden Sample 实测)

- 页面母版:红色 28pt 标题 + 红灰双色分隔线 + 灰色页脚 + 深蓝结论条(按语义出现)。
- 颜色语义:红=问题/风险/强调,蓝=研究主线/模块,深蓝=深层/终端,灰=次级。
- 版式原型按页面语义选择,不套同一模板:封面、三卡概览、双栏对照、四象限、
  原生表格矩阵、编号步骤、漏斗/分支流程(连接线拓扑保留)、时间轴、甘特网格、
  风险-应对矩阵、图形展示页(几何保形)、参考文献双列(8.1–8.6pt 例外字号)等。
- 所有源颜色经确定性 `remap()` 归入红蓝体系,杜绝紫/绿/黄残留。

## 使用

```bash
python scripts/run_pipeline.py 输入.pptx --outdir 输出目录 [--skip-render] [--no-html]
```

对 Claude Code 说:

> 按照我的医学学术汇报模板重建这份 PPT:`D:\xx\汇报.pptx`

输出目录:`slide_model.json`、`html/`(逐页 + preview.html)、
`html_qa_report.json`、`final.pptx`、`qa_content_report.json`、
`comparison-report.json`、`render/contact_sheet.png`、`pipeline_summary.json`。
源文件永不修改。

## 验收

- 强制门:qa_content(内容/页幅/图片/可编辑性/调色板),FAIL 即退出码 1。
- 浏览器门:html_qa(文字溢出/文本碰撞/越界 = 0)。
- 渲染门:PowerPoint 逐页 PNG + contact sheet 人工复核(结构性 PASS ≠ 视觉 PASS)。
- 标准:`tests/quality-gates-v2.json`。

## 目录结构

```
SKILL.md                  工作流入口(Claude Code 读取)
README.md                 本文件
scripts/run_pipeline.py   一条命令编排器
scripts/v2/               extract / semantics / layouts / render_html / qa_html
                          / render_pptx / qa_content / qa_office / compare_decks
scripts/audit_golden_sample.py  Golden Sample 只读审计(修复包)
assets/theme/             style-profile.v2.json + icon-map.v2.json(v1 配置保留)
assets/layouts/           layout-catalog-v2.json + golden-sample-page-map.json
assets/html/              medical-academic-base.v2.css
references/               42页审计 / 版式语法 / 架构契约 / 已知坑
diagnosis/                v1 根因报告与旧输出审计
tests/                    quality-gates-v2.json + 评估报告
THIRD_PARTY_NOTICES.md    第三方组件来源与许可证
```

## 隐私

不携带任何真实项目内容;示例与测试均为脱敏/虚构数据。原文件永不修改。
Golden Sample 私有截图(`private_reference_pages/`)仅本地对照,已加入 .gitignore,
严禁提交到公开仓库。
