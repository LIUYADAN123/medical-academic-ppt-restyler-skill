# 语义图标映射与使用规则

机器可读版本：`assets/theme/icon-map.json`（自上而下正则匹配，先专用后泛化）。

## 选择原则

1. **按语义，不按装饰**。每类内容固定一个 lucide 图形，全文档复用同一映射，
   避免每次重新搜索和"所有图标长一个样"。
2. 匹配不到就用 `circle-dot` 兜底，不要临场发明映射。
3. 一张卡片的行标签列：全部加徽章（all-or-none）；跨卡片的兄弟标题同样适用。
4. 胶囊标题内加白色粗体图形（0.6–0.7cm），左侧 0.30cm 处起放。
5. 徽章颜色跟随标签文字色系：含红 run → 红徽章，否则蓝徽章。

## 常用映射速查

| 语义 | lucide | 语义 | lucide |
|---|---|---|---|
| 数据字典/目标1 | database | 横断面/当前识别 | scan-search |
| 纵向/预测 | trending-up | 分层/三层 | layers |
| LLM/RAG/辅助诊断 | bot | 代谢 | activity |
| 血脂/肾脏 | droplets | 心脏/高血压 | heart-pulse |
| 眼底 | eye | 临床 | stethoscope |
| 科学问题 | circle-help | 方法学/校准 | sliders-horizontal |
| 证据/安全 | shield-check | 验证/复核 | circle-check |
| 区分度 | gauge | 伦理/净获益 | scale |
| 对象/分工/协同 | users | 样本量 | calculator |
| 统计 | sigma | 技术路线 | route |
| 创新/假设 | lightbulb / flask-conical | 事件 | zap |
| 计划情景/随访 | calendar-clock | 进度/时间窗 | clock / calendar-days |
| 成果 | award | 风险 | triangle-alert |
| 经费/预算 | coins | 目的/总体 | target |
| 报告/参考 | file-text | 原则 | compass |
| 输入/产出 | log-in / log-out | 生成式 | sparkles |
| 分组 | git-fork | 对照 | git-compare |

## 缓存与渲染

- 预置缓存 `assets/icons/`：`名字-颜色.png`（彩色平图）、
  `名字-FFFFFF-bold.png`（白色粗体，胶囊用）、`badge-名字-基色.png`（软3D徽章）。
- 命中缓存零网络；未命中才走 Iconify API + Edge headless 渲染，失败则跳过该图标
  （stats.skipped_render），不影响交付。
- 扩充映射后无需改代码：只往 icon-map.json 的 rules 里加一行 `["正则", "lucide名"]`。
