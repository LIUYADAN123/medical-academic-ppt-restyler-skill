# 已知坑与回归规则（改代码前必读）

> v2 注意:本文部分条目引用 `scripts/common.py` 等旧版工具,现已移至
> `scripts/legacy_v1/`。v2 管线中对应的防御实现:
> 空 solidFill 黑描边 → `render_pptx.py` 从不写空 `<a:ln>`(只用显式
> `line.fill.background()`);文字完整性 → `qa_content.py` 逐页文本包含检查。
> 每一条坑本身仍然有效。

本目录脚本是经过 42 页真实文档 + 三份异构测试文档验证的版本。
修改任何 XML 操作前先读这里，每一条都真实踩过。

## 1. python-pptx 空 solidFill 黑描边（回归 #1）

读取 `shape.line.color` 会在 XML 中创建空的 `<a:ln><a:solidFill/></a:ln>`，
WPS 将其渲染为黑色描边。规则：

- 永远不要直接读写 `sh.line.color`；
- 只在 XML 中已存在 `<a:ln><a:solidFill><a:srgbClr val=…>` 时，
  用 `common.get_ln_srgb()` 读、`common.set_ln_srgb()` 改；
- `common.check_empty_ln_solidfill(prs)` 是回归检查，validate 阶段必跑，
  结果非零即 FAIL。

## 2. 文字完整性必须顺序比对

排序后的文本集合会掩盖块顺序变化。`common.collect_text()` 按文档顺序逐页
收集文本块，`validate_pptx.text_diff()` 用 SequenceMatcher 报
MISSING/ADDED/CHANGED。新增的 '✓' 徽章文字在收集时跳过。

## 3. 碰撞修复的横向重叠阈值

列边缘 0.02cm 级别的接触是正常布局，阈值用 `hov > 0.3`（cm），
否则会级联推挤、把多个小标签挤到同一位置（"堆叠标签"事故的根源）。
大字先落位（按字号降序处理），小字让位时必须避开同列所有已占位区域。

## 4. WPS COM 渲染

- `Export()` 在部分 WPS 版本抛 E_FAIL，必须回退 `SaveAs(outdir, 18)`。
- Windows COM 对非 ASCII 路径不可靠：渲染输出目录用 ASCII 路径。
- PowerPoint COM 在部分环境直接不可用，所以顺序是 KWPP → PowerPoint → soffice，
  且两种 COM 引擎都要 try/except 包裹后逐个尝试。

## 5. 图标替换靠哈希不靠名字

已有图标用 PNG 二进制 SHA-256 对照缓存识别（`common.build_icon_hashmap()`），
因此重跑时能原位放大替换而不产生重复图标。新增图标前先查
`has_icon_near()`（0.55cm 容差），避免叠放。

## 6. 控制台编码

Windows GBK 控制台打印中文/替换字符会 UnicodeEncodeError。
common.py 在导入时已对 stdout/stderr 做 `reconfigure(errors='backslashreplace')`，
新脚本不要绕过 common 直接裸 print 二进制/替换字符。

## 7. 不要触碰的东西

- SmartArt/OLE/媒体对象：识别后原样保留，不重建不栅格化。
- 表格内容：只改样式不改文字。
- 页面顺序与页数：任何阶段都不增删 slide。
- golden sample：项目汇报.pptx（用户目录）只读，用于校准验证规则。
