---
name: medical-academic-ppt-restyler
description: This skill should be used when a user provides an existing PowerPoint presentation and asks to restyle, polish, reformat, template-match, or convert it into a consistent medical academic presentation. It preserves the original slide count, slide order and text by default, uses the bundled red-blue medical academic style profile, generates an HTML preview first, and produces an editable PowerPoint with automated visual and content validation.
---

# Medical Academic PPT Restyler

医学学术汇报 PPT 自动模板复刻与美化工具。输入一份普通 PPTX，输出统一为
红蓝医学学术视觉规范的可编辑 PPTX + HTML 预览 + 检查报告。

## 铁律（每次都要遵守）

1. **不修改任何文字内容**——数字、单位、公式、参考文献一个字都不能动。
   验证用 `validate_pptx.py --against`（顺序比对，不是排序集合）。
2. **不增删页面、不改变页面顺序、不重排研究逻辑**。
3. **保留原机构标识**，除非用户明确要求删除（`--remove-institution`）。
4. **不将整页 HTML 截图塞回 PPT**——HTML 只是预览，产出必须是原生可编辑形状/文字。
5. **只用红蓝调色板**（assets/theme/style-profile.json），禁止引入绿/紫/黄等新色相。
6. **源文件永不改动**；所有阶段输出写入独立输出目录，原文件自动备份为
   `_backup_original.pptx`。
7. 不为每段文字强行加图标；同组同级图标必须全有或全无。
8. 不必逐页询问用户设计意见——规范已冻结在本 Skill 中。

## 工作流

### 标准路径：一条命令

```bash
python scripts/run_pipeline.py INPUT.pptx --outdir OUT_DIR [--render] [--remove-institution "机构A,机构B"]
```

阶段依次执行（每个阶段可独立调用，均可 `--from-stage` 跳过）：

| 阶段 | 脚本 | 作用 |
|---|---|---|
| inspect | `inspect_pptx.py` | 页数/页幅/形状统计/SmartArt·OLE·非16:9 警告 → inspect.json |
| manifest | `build_manifest.py` | 结构化 slide model（几何+样式+文字角色）→ manifest.json |
| classify | `classify_slides.py` | 页面类型（封面/目录/背景/目标/表格/路线/风险…）|
| theme | `apply_theme.py` | 红蓝重着色、字级加大加粗、胶囊渐变+阴影、底部结论条+对勾徽章 |
| layout | `fix_layout.py` | 文本碰撞修复（大字先落位、小字让位）|
| icons | `add_icons.py` | lucide 白色胶囊图标 + 软3D渐变徽章 + 成组一致性补齐 |
| validate | `validate_pptx.py` | 顺序文字完整性 + 调色板/越界/空solidFill回归 → PASS/REVIEW |
| preview | `build_html_preview.py` + `validate_html.py` | preview.html + 布局规则报告 |
| render | `render_final.py`（`--render` 时）| WPS COM → PowerPoint COM → LibreOffice 导出 PNG |

### 异常处理（只有异常页面才需要模型介入）

1. 读 `validate-report.json` / `validation.json`，只看被标记的页。
2. `INTEGRITY: FAIL` → 立即停止，回滚到上一阶段输出，不得交付。
   文字差异必须原样报告用户，不得自行判定通过。
3. 布局类 error（堆叠标签/出框）→ 用 `fix_layout.py` 重跑该页所在阶段；
   若脚本无法解决且不能在不改文字的前提下修复 → 标记该页为异常页交付，
   **不得删文字**。
4. 图标渲染失败（无网络/无 Edge）→ 图标阶段自动跳过缺失项
   （`skipped_render`），其余照常交付；预置缓存见 assets/icons/。
5. SmartArt/OLE/媒体对象 → 保护性跳过，绝不重建。

### 增量迭代

- 只重渲染变化的页面：`render_final.py FINAL.pptx --out DIR --slides 3,7,11`
- 版式确定后只跑一次完整最终渲染。
- 修改图标语义映射后无需重新生成全部图标：assets/icons/ 内是按
  `名字-颜色.png` 缓存的，缺失项才会联网渲染（Iconify/lucide）。

## 关键参考（按需加载，不要每次全读）

- `references/style-system.md` — 冻结视觉规范全文（配色/字级/标题体系/卡片/结论条）。
  需要手工调样式或用户质疑某条规范时读。
- `references/icon-semantics.md` — 语义图标映射与成组一致性规则。选图标前读。
- `references/pitfalls.md` — python-pptx/OOXML 已知坑（空 solidFill 黑描边等）。
  写或改任何 XML 操作代码前必读。

## 环境依赖

- 必须：Python 3.10+，python-pptx，lxml（见 requirements.txt）。
- 可选：本机 WPS 或 PowerPoint（PNG 渲染）、LibreOffice、Edge（图标联网渲染）。
- 不依赖 Node.js/npx。
