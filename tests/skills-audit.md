# 已安装 Skill 依赖审计表（2026-12-11）

对新 Skill `medical-academic-ppt-restyler` 的候选依赖逐项审计结论。
"实际使用情况"指在本次大创 PPT 制作管线中是否真实产生作用。

| Skill | 来源仓库 | 本机路径 | 许可证 | 大小 | 实际使用情况 | 对最终 PPT 的贡献 | 可复用内容 | 是否纳入 |
|---|---|---|---|---|---|---|---|---|
| ppt-template-extractor | SongYouAI/ppt-template-extractor | ~/.claude/skills/ppt-template-extractor | 未声明 | 228 KB | 已使用（第一阶段模板提取方法论） | 模板结构/主题色提取思路 | 方法论（提示词流程） | 否 — 仅方法论，目标不同（批量生成 vs 就地重样式），无许可不宜复制 |
| deck-craft (mckinsey-deck-craft) | kylez0101/mckinsey-deck-craft | ~/.claude/skills/deck-craft | 未声明 | 153 MB | 已安装未使用 | 无 | 麦肯锡叙事框架 | 否 — 叙事/咨询场景，与视觉重样式无关；153MB 不宜捆绑 |
| slide-design-mastery | proterg/slide-design-mastery | ~/.claude/skills/slide-design-mastery | 未声明 | 905 KB | 已阅读，仅参考设计理念 | 通用排版原则 | 纯文档指南 | 否 — 理念已吸收进冻结规范，无脚本价值 |
| ppt-master | hugohe3/ppt-master | ~/.claude/skills/ppt-master | MIT | 153 MB | 已阅读，仅参考（enhance/redesign 思路） | 无直接贡献 | 完整多技能仓库 | 否 — 功能与本 Skill 重复，且管线自研脚本已验证 |
| pptx-visual-assets (presentation-studio) | kwhi6693-web/presentation-studio | ~/.claude/skills/pptx-visual-assets | **AGPL-3.0** | 237 MB | 已安装未使用 | 无 | 编辑/QA 引擎 | 否 — 未使用 + AGPL 传染性使再分发不可取 |
| keyword-icons | ruthless-coder-ai/keyword-icons | ~/.claude/skills/keyword-icons | MIT | 224 KB | 已安装未使用 | 无（图标走 lucide） | 手写 SVG 图标渲染 | 否 — 风格与图标家族（lucide）不一致，功能重复 |
| transparent-icons (image-to-icon) | glkn562/image-to-icon-skill | ~/.claude/skills/transparent-icons | 未声明 | 100 KB | 已安装未使用 | 无 | 雪碧图切分脚本 | 否 — 与 keyword-icons 功能重复，场景不符 |
| theme-seminar | orientpine/honeypot（plugins/visual-generator 内复制，无 .git） | ~/.claude/skills/theme-seminar | 未声明 | 36 KB | 已阅读，仅参考调色思路 | 无直接贡献 | 9 组情绪色板 | 否 — 红蓝色板已冻结，无需外部色板 |
| soft-3d-clay-ppt-skill (clay-style-ppt) | Nic186186/clay-style-ppt-skill（替代不存在的 lijiandao/lightest-skills） | ~/.claude/skills/soft-3d-clay-ppt-skill | MIT | 34 MB | 已阅读，其软3D视觉不变量被实现 | 软3D徽章设计理念（渐变球面+高光+内影+描边） | 视觉不变量 | 否 — 仅为理念致谢；徽章 SVG 为本 Skill 自研代码，见 THIRD_PARTY_NOTICES.md |
| paper-search-pro | O0000-code/paper-search-pro | ~/.claude/skills/paper-search-pro | Apache-2.0 | 38 MB | 已安装未使用 | 无 | 文献检索管线 | 否 — 与 PPT 重样式完全无关 |

## 纳入结论

新 Skill 实际捆绑内容只有两类：

1. **自研脚本与规范**（`_scripts` 验证管线移植 + style-profile/icon-map JSON）— 原创成果；
2. **lucide 图标缓存**（ISC 许可，THIRD_PARTY_NOTICES.md 已声明）— 唯一第三方素材。

其余 Skill 均为"已安装但未进入管线"或"仅阅读理念"，一律不复制代码/素材，
只在 THIRD_PARTY_NOTICES.md 中致谢。无许可证的仓库（deck-craft、
ppt-template-extractor、slide-design-mastery、theme-seminar、transparent-icons）
不做任何再分发。
