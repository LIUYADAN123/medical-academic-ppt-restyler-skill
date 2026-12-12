# medical-academic-ppt-restyler

医学学术汇报 PPT 自动模板复刻与美化工具（Claude Code Skill）。

给它一份普通 PPTX，它按冻结的红蓝医学学术视觉规范输出一份**可编辑**的
美化版 PPTX + HTML 预览 + 检查报告。文字内容、页数、页面顺序默认一律不动。

## 功能

- 结构审计：页数/页幅/形状统计，SmartArt、OLE、非 16:9 等风险自动识别并保护。
- 视觉统一：红蓝双色体系（主红 #C92535 / 主蓝 #1663B4 及明暗层次）、
  胶囊渐变标题、圆角卡片、底部深蓝结论条 + 白色对勾徽章。
- 字体：微软雅黑全加粗、分级加大（页标题 28pt 起）、数字红字强调，下限 9pt。
- 图标：lucide 语义图标 + 软 3D 渐变徽章（高光/内影/描边/落影），
  预置离线缓存，同组图标强制"全有或全无"。
- HTML-first：先按统一 slide model 生成 16:9 HTML 预览（缩略图 + 单页查看），
  规则检查通过后再产出 PPTX；HTML 永远不会被打包成图片塞回 PPT。
- 自动校验：顺序文字完整性比对（防漏字/改字/重排）、调色板外颜色、
  文本出框/碰撞、空 solidFill 黑描边回归、字号下限、渲染抽检。
- 增量友好：`--from-stage` 跳过已验证阶段；渲染可只出指定页。

## 依赖

- 必须：Python 3.10+、`pip install -r requirements.txt`（python-pptx、lxml）。
- 可选：WPS Office 或 PowerPoint 或 LibreOffice（最终 PNG 渲染）、
  Microsoft Edge（缓存未命中时联网渲染新图标；无网络则跳过缺失图标）。
- 明确不依赖 Node.js / npx。

## 一句话使用（对 Claude Code 说）

> 按照我的医学学术汇报模板统一美化这份 PPT：`D:\xx\汇报.pptx`

或直接跑管线：

```bash
python ~/.claude/skills/medical-academic-ppt-restyler/scripts/run_pipeline.py \
    输入.pptx --outdir 输出目录 [--render] [--remove-institution "机构A,机构B"]
```

输出目录内容：`_backup_original.pptx`（原文件备份）、`final.pptx`（交付）、
`preview.html`（预览）、`inspect.json` / `validate-report.json` / `validation.json`（报告）、
`render/`（PNG 抽检，加 --render 时）。

## 目录结构

```
SKILL.md                 工作流入口（Claude Code 读取）
README.md                本文件
references/              冻结规范全文 / 图标语义 / 已知坑
scripts/                 inspect → manifest → classify → theme → layout
                         → icons → validate → preview → render → run_pipeline
assets/theme/            style-profile.json（冻结设计令牌）+ icon-map.json
assets/icons/            lucide 图标离线缓存（PNG/SVG）
tests/                   评估报告
THIRD_PARTY_NOTICES.md   第三方组件来源与许可证
install.sh / install.ps1 跨平台安装
```

## 隐私

不携带任何真实项目内容；示例与测试均为脱敏/虚构数据。原文件永不修改，
所有输出写入独立目录并自动备份。
