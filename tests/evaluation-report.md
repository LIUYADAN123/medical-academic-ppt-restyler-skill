# 评估报告 — medical-academic-ppt-restyler

测试日期：2026-12-11。Golden Sample：`D:\大创\项目汇报.pptx`（42 页，只读校准）。
测试输出位置：`D:\大创\测试ppt\测试结果_A|B|C\`（含各阶段备份、报告与 preview.html）。

## Golden Sample 校准

对终版直接跑 `validate_pptx.py`（单文件自检模式，不修改）：

- INTEGRITY PASS；STYLE 0 error / 1 warning（s40 页脚文本框出界 0.3cm 级，系原稿固有）；
- min_font 8.1pt（参考文献页页脚，合法小字，仅 warning 不阻断）。

结论：验证规则对已验收成品零误伤（无 error 级误报）。

## 测试 A — 常规医学学术汇报（8 页，16:9）

| 项 | 结果 |
|---|---|
| 识别输入 | PASS（8 页 / 40 自动形状 / 1 表格）|
| 套用 Style Profile | PASS（重着色 132 处，胶囊渐变 4，圆角卡片 13，对勾徽章 6）|
| HTML 预览 | PASS（preview.html 生成，缩略图+单页视图）|
| PPTX 生成 | PASS |
| 页数一致 | PASS（8→8）|
| 文字一致（顺序比对）| PASS（零差异）|
| 越界/碰撞 | PASS（0 error / 0 warning）|
| 可编辑性 | PASS（原生文字+形状，无栅格化）|
| 图标 | 4 胶囊白图标 + 4 标签徽章 + 3 兄弟标题徽章（成组一致）|
| 渲染 | PASS（WPS COM，8 页 PNG）|

**PASS（全项）**

## 测试 B — 复杂表格/流程/多层级文本（9 页）

| 项 | 结果 |
|---|---|
| 识别/套规范/生成 | PASS（碰撞修复 1 处；4 胶囊图标）|
| 页数/文字/可编辑性/渲染 | 全部 PASS（顺序比对零差异，表格原样保留）|
| validate_html | 2 error（s6/s7 标签堆叠疑似）+ 2 warning（s6/s8 无视觉锚点）|

**PASS（核心项），遗留：** s6/s7 被堆叠标签启发式标记——该页为刻意的密集
矩阵布局，属于启发式保守误报，按流程标记为"需人工/模型复核页"交付，
未做破坏性自动修复。

## 测试 C — 图片/混合形状/非标准尺寸（7 页，29.72×18.03cm）

| 项 | 结果 |
|---|---|
| 非 16:9 检测 | PASS（inspect 阶段明确告警，全流程按实际页幅计算）|
| 套规范/生成 | PASS（重着色+缩放按实际尺寸；6 张原图保留，13 个新图标）|
| 页数/文字/渲染 | PASS（WPS COM 导出 7 页）|
| validate_html | 1 error（s5 标签堆叠疑似）+ 2 warning |

**PASS（核心项），遗留：** s5 同上，标记复核。

## 回归检查

- 空 `<a:ln><a:solidFill/>`（WPS 黑描边）：三份输出均为 0。
- 调色板外颜色：三份输出均为 0。
- 源文件未修改：管线全程只读源文件并自动备份 `_backup_original.pptx`。

## 已知局限

1. validate_html 的堆叠标签启发式对刻意密集布局偏保守（报 error 而非
   review 级），需按 SKILL.md 异常流程人工裁决。
2. 新图标联网渲染依赖 Edge + Iconify；离线时仅能用预置缓存（93 个 PNG），
   缺失图标计入 skipped_render 并跳过，不阻断交付。
3. 渲染在本机验证了 WPS COM（含 Export→SaveAs 回退）；PowerPoint COM
   （本机无 pywin32）与 LibreOffice 路径已实现但未实测。
4. 图标徽章的自适应尺寸针对"卡片左标签列"版式调优，异构版式可能少放
   （宁缺勿压字），不影响文字与可编辑性。
