# 电子书更新工具

本目录保存从 Word 稿件重复生成 HTML 电子书所需的脚本与进度状态。

## 日常更新

在 Windows 上更新 `文科生如何学好编程.docx` 后运行：

```powershell
python tools/build_ebook.py "文科生如何学好编程.docx" .
python tools/validate_site.py .
```

生成器会更新章节 HTML、媒体资源、`book-meta.json` 和 `tools/source-state.json`。`source-state.json` 保存源文件与生成器的 SHA-256、最近一次成功更新时间、已登记公式和生成页面列表，可用于判断工作进度。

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
