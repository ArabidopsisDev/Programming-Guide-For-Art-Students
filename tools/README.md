# 电子书更新工具

本目录保存从 Word 稿件重复生成 HTML 电子书所需的脚本与进度状态。

## 日常更新

在 Windows 上更新 `文科生如何学好编程.docx` 后运行：

```powershell
python tools/build_ebook.py "文科生如何学好编程.docx" .
python tools/validate_site.py .
```

生成器会更新章节 HTML、媒体资源、`book-meta.json`、`tools/source-state.json` 和 `tools/listing-audit.json`。`source-state.json` 保存源文件与生成器的 SHA-256、最近一次成功更新时间、已登记公式和生成页面列表，可用于判断工作进度；`listing-audit.json` 逐项记录代码块与“清单”题注的绑定关系，验证脚本会据此阻止题注再次脱离代码块。

代码练习中的填空位以 Word 原稿的下划线格式为准：生成器只给这些位置添加网页下划线，普通的数组索引（如 `counts[i]`、`param[1]`）保持标准代码样式。不要通过搜索 `[数字]` 猜测填空位。

章节的基础区和核心区在 `build_ebook.py` 的 `StudyZone` 配置中维护，并以正文段落开头作为稳定锚点。扩展区不按正文难度猜测：只有章节包含“接下来的内容非常困难”的注意图片时，才从该图片之后开始红色扩展区；没有该图片的章节保持绿、蓝两区。Word 更新导致锚点或提示图片失效时，构建会主动失败，避免分区标签静默跑到错误位置；章末练习始终位于学习区之外。

英文正文保存在 `translations/en.json`，以原文摘要为键。Word 新增或改写段落后，先运行：

```powershell
python tools/translate_with_deepseek.py "文科生如何学好编程.docx" "translations/en.json"
```

脚本会隐藏输入 API Key，逐批保存进度，只翻译新增或变化的内容；Key 不会写入文件。构建器会拒绝发布缺少英文译文的新段落，避免英文模式悄悄混入未翻译的中文。

## Word 浮动标注与整图截取

Word 中的箭头、文字框和结构图可能位于绘图层，无法通过解压 `.docx` 的媒体文件完整取得。当前这类插图以 Word 导出的 PDF 为视觉基准，整图保存在 `assets/images/figure-word-*.png`，生成器按原位置插入，并让题注只出现一次。

纯算法框图和黑白结构线稿登记在 `build_ebook.py` 的 `LINE_ART_IMAGE_PATHS` 中，构建时会移除纸张白底，并在夜间模式自动反色。截图、照片、梗图、提示图和带有独立视觉背景的普通图片不要加入该列表。

需要更新这些图时：

1. 用 Microsoft Word 将最新文稿导出为 PDF；
2. 按 `extract_annotated_figures.py` 中 `CROPS_120_DPI` 与 `COMPOSITES_120_DPI` 登记的页码，用 Poppler 渲染为 240 DPI PNG，文件名格式为 `page-05-05.png`；
3. 运行 `python tools/extract_annotated_figures.py <页面目录> assets/images`；
4. 对照 PDF 检查裁切边界，再重建并验证网站。

如果 Word 增删内容导致页码变化，应先更新 `extract_annotated_figures.py` 中的页码和坐标，不能沿用旧裁切结果。

## 公式规则

Word 中的旧版公式可能以 WMF/EMF 保存。直接转成 PNG 容易出现字形重叠、基线错乱或缩放失真，因此生成器对已知公式使用原生 MathML。

发现新的 WMF/EMF 时，构建会主动失败，并输出对象摘要。处理步骤：

1. 在 Word 或导出的 PDF 中核对公式原貌；
2. 在 `FORMULAS` 映射中登记对应摘要与 MathML；
3. 重新生成并运行验证；
4. 在桌面和移动端浏览器检查公式基线、分数与上下标。

不要用截图或普通 PNG 替代正文公式，除非公式无法以 MathML 准确表达且已经人工复核。

## 自动更新

`.github/workflows/weekly-sync.yml` 每周一运行一次，也会在 Word 稿件或生成工具变化时运行。它会重建、验证，并在有确定性变化时提交生成结果。新增的复杂公式或无法转换的媒体会让工作流失败，从而阻止损坏页面被静默发布。
