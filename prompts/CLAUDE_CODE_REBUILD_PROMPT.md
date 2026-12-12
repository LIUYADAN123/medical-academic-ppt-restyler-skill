# 给 Claude Code 的下一步任务：基于本修复包完成 Skill 架构重构

你现在开始处理 `medical-academic-ppt-restyler-skill`。这轮不允许只做局部美化，不允许继续用“批量换色+圆角+放大字体”代替模板迁移。

## 一、先读取我放入仓库的文件

完整读取以下文件：
- `diagnosis/root-cause-report.md`
- `references/golden-sample-42p-analysis.md`
- `references/layout-catalog.md`
- `references/html-first-rebuild-contract.md`
- `assets/theme/style-profile.v2.json`
- `assets/layouts/layout-catalog-v2.json`
- `assets/layouts/golden-sample-page-map.json`
- `tests/quality-gates-v2.json`
- `assets/html/medical-academic-base.v2.css`

参考图片在 `private_reference_pages/`，它们是从本地 42 页 Golden Sample 导出的私有视觉参考；不要将这批截图提交到公开仓库，先检查 `.gitignore`。

## 二、先修复当前客观问题

1. 当前 GitHub 的 `style-profile.json` 和 `icon-map.json` 已经存在，保留并核对；不要再把“缺失配置”当作当前主问题。
2. `run_pipeline.py` 当前先改 PPTX，最后才生成 HTML；重构成 HTML-first。
3. `classify_slides.py` 的分类必须真正驱动 layout planning、HTML renderer 和 PPTX renderer。
4. 图片在 HTML 中不能用占位符替代，必须加载原图。
5. 表格必须 cell-level 解析、渲染和验证。
6. 连接线、箭头端点、分支关系必须进入 Slide Model。
7. 非标准尺寸必须按源文件实际尺寸渲染，不得强制 16:9。
8. `validate_html.py` 不能再以字符串长度估算充当浏览器视觉检查；必须使用 Playwright/Edge/Chrome DOM 测量。
9. `validate_pptx.py` 必须逐单元格检查表格色彩、检查主题色/渐变、检查图像 hash 和页幅。
10. `fix_layout.py` 不得在不知道背景容器/组关系的情况下单独移动文字框。

## 三、用 Golden Sample 重建版式库

`项目汇报.pptx` 为 42 页 Golden Sample。使用 `golden-sample-page-map.json` 对照页码与布局，不要只按标题关键词分类。

至少实现 layout-catalog-v2.json 中的全部 archetypes。第一版先实现 8 个重点布局并完成回归：
- L01 封面/结束页
- L05 四象限研究现状
- L06 矩阵/交叉表
- L13 变量矩阵+时间窗口
- L14 四轴五列终点矩阵
- L16 四模型递进
- L18 时间轴/Gantt
- L12 漏斗/分支/系统流程

其余布局至少实现 HTML 组件和 PPTX 原生组件映射。页面类型选择依据内容语义和关系，而非形状宽高。

## 四、建立共同 Slide Model

原始 PPTX 先解析为 `source_manifest.json`；语义分析后得到 `slide_model.json`。HTML 和 PPTX 必须使用同一份 Slide Model。

Slide Model 必须保留文本块顺序、表格 cell 顺序、图片 SHA256、图片 crop/rotation/透明度、连接线端点、对象 z-order、页面尺寸和 source element id。

HTML Preview 是重新设计后的页面，不是原始坐标镜像。PPTX renderer 必须生成原生文本/形状/表格/连接线，不能把 HTML 截图塞进 PPT。

## 五、必须通过以下事实测试

### 测试证据 A：15 页 final.pptx

`final.pptx` 是 15 页混合结果：C 的 7 页在前，A 的 8 页在后；A 的封面被移至最后；整个 deck 尺寸是 29.718×18.034cm。必须将 A 和 C 分开测试、分开输出；不得合并不同页幅的 deck。

### 测试证据 B：B 输出

用户上传的 B 文件 SHA256 与原始输入完全相同。若它被标记为 output，说明没有执行转换。不得将其写入 PASS。

### 测试证据 C：42 页 Golden Sample

使用本地只读 `项目汇报.pptx`，不得写回或覆盖。运行 audit 脚本后输出页数、页幅、标题、对象类型、图片哈希、文本顺序与样式分布。

## 六、执行顺序

1. 备份当前 Skill，建立独立分支或工作副本。
2. 先运行本包中的 `scripts/audit_golden_sample.py` 检查 42 页样本。
3. 再运行 `scripts/compare_decks.py` 对 A/B/C 输入和旧输出执行结构核查。
4. 建立真正的语义布局引擎和 HTML-first preview。
5. 先实现并渲染 A、B、C 各 2–3 个代表页面，形成视觉候选；不要直接整套运行后才看结果。
6. 每组页面必须分别输出，不要把 A/B/C 合并为一个 PPTX。
7. 根据浏览器截图和 WPS/PowerPoint 渲染修改版式。
8. 代表页面视觉确认后，再扩展到全部页。
9. 运行内容、尺寸、对象保存、表格 cell、图片 hash、颜色和视觉验收。
10. 更新真实 evaluation-report.md，失败必须保留 FAIL/REVIEW，不得为了报告好看改成 PASS。

## 七、交付要求

- 新 pipeline：inspect → manifest → semantic layout plan → slide_model → HTML → browser QA → PPTX native render → Office render QA。
- 8 个以上已实现 layout archetypes。
- A/B/C 分别输出 final.pptx、preview.html、contact sheet、comparison report。
- Golden Sample 42 页回归报告。
- 更新 SKILL.md/README/测试报告/第三方许可证。
- 不提交真实 Golden Sample PPTX 或 private_reference_pages 截图到公开仓库。

## 八、执行纪律

- 不修改 42 页 Golden Sample 源文件。
- 不覆盖用户原始测试输入。
- 不重新安装一堆第三方 Skill。
- 不引入新强调色。
- 不把 9pt/12pt 当成全局统一字号；参考文献 8.1–8.6pt 是 Golden Sample 的密集页例外。
- 任何文字差异、页序变化、页幅变化、图片丢失都必须停止交付。
- 不能仅凭代码退出码或 JSON 几何报告宣布视觉通过。
