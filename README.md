# 文科生如何学好编程

一本面向文科背景与零基础读者的 C# 编程入门书。全书从输入与输出讲起，用贴近日常经验的例子解释变量、运算、流程控制、线性表与搜索思维，并通过循序渐进的练习把概念落实到程序中。

本仓库是本书的在线阅读版本，可直接部署到 GitHub Pages。

## 特性

- 以 C# 与 .NET 为学习载体，从零开始建立程序设计的基本概念
- 章节按知识路径展开，兼顾概念讲解、代码清单、图示、例题与章末练习
- 使用“三区学习法”区分基础与核心内容；仅当原稿出现高难度提示图片时加入扩展区，练习题保持独立
- 每章标注学习难度、预计阅读时间和预计习题完成时间
- 多页面纸书风阅读界面，适配桌面端、移动端、夜间模式与打印
- 中英双语导航、章节标题、正文、表格与图注；代码和插图保持原稿内容
- 插图、表格与公式保留在正文语义位置；公式使用 Times New Roman 风格的 MathML
- C# 代码使用跨平台等宽字体与离线语法着色
- 目录搜索、阅读进度、代码复制与本地已读标记
- 零构建依赖：纯 HTML、CSS 和 JavaScript

## 内容状态

本书目前发布 4 章。`项目实战一` 正在合并；第四章已更新至双向链表，并开始进入特殊线性表的搜索问题。后续内容将随写作进度持续更新。

阅读时间按零基础读者估算：中文正文按约 260 字/分钟计算，并额外预留 20% 的理解和思考时间；代码清单、表格和插图另行追加停留时间。习题时间根据题目数量与综合程度给出区间，仅供参考。

## 本地预览

直接打开 `index.html` 即可。也可以在项目目录启动任意静态服务器，例如：

```bash
python -m http.server 8000
```

然后访问 `http://localhost:8000/`。

## 部署到 GitHub Pages

仓库已包含 `.github/workflows/pages.yml`。创建 GitHub 远程仓库后：

```bash
git add .
git commit -m "Publish HTML ebook"
git remote add origin https://github.com/YOUR_NAME/YOUR_REPO.git
git push -u origin main
```

在 GitHub 仓库的 **Settings → Pages → Build and deployment → Source** 中选择 **GitHub Actions**。推送到 `main` 后，工作流会部署仓库根目录。

## 每周同步与工作进度

`tools/build_ebook.py` 是可重复执行的 Word → HTML 生成器，`tools/validate_site.py` 会检查本地链接、图片文件与 MathML 公式。`tools/source-state.json` 保存源稿 SHA-256、生成器 SHA-256、最近一次成功更新时间和已登记公式，可用于确认同步进度。

`.github/workflows/weekly-sync.yml` 每周一（北京时间 09:00）自动重建一次，也会在 Word 稿件或工具脚本变化时运行。有确定性变化时，工作流会提交更新并触发 Pages 部署；新增未登记的 WMF/EMF 公式会让校验失败，等待人工核对后再发布。

## 文件结构

```text
.
├─ index.html                  # 封面与章节目录
├─ preface.html               # 前言
├─ part-1.html                # 第一部分导读
├─ chapter-1.html ...         # 各章正文
├─ project-1.html             # 项目实战占位页
├─ assets/
│  ├─ styles.css
│  ├─ app.js
│  └─ images/
├─ .github/workflows/pages.yml
├─ .github/workflows/weekly-sync.yml
├─ tools/                       # 可重复生成、校验与同步状态
├─ translations/en.json         # 英文正文翻译缓存（按源文哈希保存）
├─ requirements.txt
├─ LICENSE
└─ 文科生如何学好编程.docx      # 原始稿件
```

## 许可证

本仓库采用 [GNU Affero General Public License v3.0](LICENSE)。
