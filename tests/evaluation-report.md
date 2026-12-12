# 评估报告 — medical-academic-ppt-restyler v2(HTML-first 语义重建)

测试日期:2026-12-12。
Golden Sample:`D:\大创\测试ppt\项目汇报.pptx`(42 页,只读校准,已通过
`audit_golden_sample.py` 审计,审计输出 `D:\大创\golden_audit\`)。
三份测试输入(均未被修改,SHA256 前后一致):

- A `A_常规医学学术汇报.pptx` — 8 页,33.866×19.05 cm(16:9)
- B `B_复杂表格流程与多层级文本.pptx` — 9 页,33.866×19.05 cm(16:9)
- C `C_图片混合形状与非标准尺寸.pptx` — 7 页,**29.718×18.034 cm(非标准)**

输出目录:`D:\大创\test_outputs\A|B|C\`(三份 deck 独立处理、独立输出,未合并)。

## 管线与验收门

每个 deck 运行完整 8 阶段管线(extract → plan → html → qa_html → pptx →
qa_content → compare_decks → qa_office),验收门结果:

| 验收门 | A | B | C |
|---|---|---|---|
| html_qa(Edge headless DOM:溢出/碰撞/越界) | PASS(0 issues) | PASS(0 issues) | PASS(0 issues) |
| qa_content(内容/页幅/图片/可编辑性/调色板) | PASS | PASS | PASS |
| compare_decks 结构对比(含页幅 EMU 精确比对) | PASS | PASS | PASS |
| transform_noop(输入输出字节相同=未转换) | False(真实转换) | False | False |
| PowerPoint 真实渲染 | 8 页 PNG + contact sheet | 9 页 | 7 页 |

## 逐项验收(A/B/C)

| 检查项 | A | B | C |
|---|---|---|---|
| 页数与顺序 | PASS 8→8,顺序一致 | PASS 9→9,顺序一致 | PASS 7→7,顺序一致 |
| 页面尺寸 | PASS(EMU 精确一致) | PASS | PASS(29.718×18.034 保留,未强制 16:9) |
| 内容完整性 | PASS(源文本全部保留,含多行/表格单元格) | PASS(8×7、6×7 表格逐单元格保留) | PASS |
| 图片保留 | 不适用(A 无图片) | 不适用 | PASS(6 张源图 sha256 全部保留,裁切/比例/位置保持) |
| 表格保留 | PASS(6×3 原生表格,单元格级重样式) | PASS(2 张原生表格,行列/合并/内容完整) | 不适用 |
| 流程/连接线 | PASS(3 圆机制图+漏斗分支,箭头重连) | PASS(8 条连接线全部重连,菱形分支保留) | PASS(时间轴/流程箭头保留) |
| 原生可编辑性 | PASS(全部文本框/形状/表格,无整页贴图) | PASS | PASS |
| HTML/PPTX 一致性 | PASS(同一 slide_model.json 渲染) | PASS | PASS |
| 视觉质量 | PASS(标题红/分隔线/结论条/字号层级符合 Golden Sample;无溢出碰撞) | PASS | PASS |
| 最终结论 | **PASS** | **PASS** | **PASS** |

## 版式原型分配(语义决策结果)

- A(8 页):L01 封面、L12 流程×2(机制圆图/漏斗)、L02 三卡、L04 双栏×2、
  L06 表格、L19 指标支柱。
- B(9 页):L01 封面、L06 表格×2、L12 流程(质量门控+异常分支)、L04 双栏
  多级任务、L25 进度网格(角标签+状态胶囊)、L27 风险矩阵(红/蓝语义着色)、
  L02 卡片、L10 多级文本。
- C(7 页):L01 封面(图片右侧)、L21 图文对照、L11 形状展示页(几何保形:
  弧线/六边形/星形/箭头按 adjustments 重建)、L12 图像+流程、L18 时间轴+柱形、
  L04 双栏清单×2。

## 浏览器 QA 抓到并已修复的问题(过程记录)

1. 封面标题/副标题文本框重叠(3 deck)→ 文本框按真实行高收紧。
2. 分节标签/页码小字号文本溢出 → 加高文本框。
3. 表格页表注/矩阵页应对条与结论条重叠 → 注释条纳入内容区高度预算。
4. 封面 kicker 被页眉检测吞掉 → 封面构建器回填标题文本。
5. C p6 角标(合成图像)丢失 → 通用 leftover 元素渲染(形状先、文字后)。
6. B p6 网格角标签(工作流)丢失 → 行标签数=行数+1 时识别为角标签。
7. B p5 指标芯片组丢文本 → 分组渲染改为"胶囊头+全部剩余行"。

## 回归与安全检查

- 源文件零修改:三份输入文件 SHA256 处理前后一致。
- 调色板:三份输出 srgbClr 全部落在 style-profile.v2 allowed 列表,off_palette=0。
- 无整页栅格化:最大图片对象面积占比 < 92% 阈值,全部为真实内容图。
- 页幅:EMU 级一致(31,191,695×6,858,000 / 10,698,480×6,492,240 EMU)。
- Golden Sample 只读回归:`audit_golden_sample.py` 通过(42 页,33.87×19.05)。

## 已知局限(如实报告)

1. **图标准入**:v2 未接入语义图标自动匹配(icon-map.v2.json 已就位但未消费),
   页面视觉锚点依赖编号圆徽/胶囊/形状/表格列头。下一步:按 semantic roles
   匹配图标并执行"同组全有或全无"。
2. **图表数据**:源 deck 中的原生图表(chart)以保护性跳过处理;本轮 A/B/C
   未包含原生图表,该路径未实测。
3. **SmartArt/OLE**:保护性保留并报告,无受控重建(本轮输入未包含)。
4. **弧线 HTML 近似**:展示页的 arc 形状在 HTML 端用 SVG 弧近似,PPTX 端保留
   preset 几何+adjustments,两端弧形视觉略有差异(几何关系均保留)。
5. **ordered_text 门**:v2 允许文本重分组(语义重建的核心行为),文本完整性
   由 qa_content 的逐页文本包含检查把关;compare_decks 的 ordered_text FAIL
   属预期(以 --allow-added-text 运行),在报告中如实记录。
6. **视觉验收方式**:自动化门(浏览器 DOM + 结构)全部 PASS 后,由模型对
   contact sheet 与重点页全尺寸渲染进行人工级复核(本报告即复核结论);
   未引入独立的视觉评分器。
