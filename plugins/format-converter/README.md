# 万能格式转换工具（format-converter）

WorkBuddy 插件：把文档、表格、演示、图片、音频、视频互相转换，并内置 **25 个本地 PDF 工具**。转换/处理全部在本机离线完成，不上传任何文件。

- 仓库主页与安装说明：[github.com/liukiaji/format-converter](https://github.com/liukiaji/format-converter)
- 本插件自带完整程序（`app/`）与技能，**安装插件后请先在仓库根目录运行 `install.bat`** 安装 Python 依赖（`fc.py` 会自动使用仓库里的 `.venv` 或本机已装好依赖的 Python）。

## 组件

- 技能 `skills/format-convert`：在对话里让助手直接转换文件或执行 PDF 工具（调用本机引擎，无需连接器、无需授权、全程离线）。
- 本插件不含连接器，安装即用。

## 安装

在 WorkBuddy Code CLI 中：

```
/plugin marketplace add liukiaji/format-converter
/plugin install format-converter@liukiaji-tools
/reload-plugins
```

如果提示找不到市场或插件，先 `/plugin marketplace list` 查看市场注册名（可能是 `liukiaji-tools` 或仓库名），再 `/plugin install format-converter@<市场名>`。

然后在仓库根目录运行一次 `install.bat`（Windows），或在已装好依赖的 Python 环境下设置 `FC_PYTHON` 指向该 `python.exe`。

## 图形界面（推荐）

桌面版：运行仓库根目录的 `install.bat` 后，双击桌面上的「格式转换工具」快捷方式，浏览器打开本地界面 `http://127.0.0.1:8765`（PDF 工具箱直达：`http://127.0.0.1:8765/#tools`）。顶部两个页签：

**格式转换**：拖入/选择文件（可混合批量、Ctrl+V 粘贴），自动列出全部目标格式；结果带缩略图翻页预览、保真校验、下载/打开文件/打开位置。

**PDF 工具箱**（25 个工具，5 大分类）：

| 分类 | 工具 |
|---|---|
| 页面整理 | 合并 PDF、拆分 PDF（每页/页码范围/每 N 页）、提取页面、删除页面、整理重排、旋转、裁剪（百分比/毫米/自动去白边）、调整尺寸（A4/A3/Letter/自定义） |
| 优化与修复 | 压缩（无损/均衡/强力）、修复损坏 PDF、PDF/A 归档、删除元数据、转黑白/灰度、栅格化、压平（批注表单/整体） |
| 安全与水印 | 添加水印（平铺/居中）、移除水印（按文字/重复图片/批注）、加密（AES-256，可限制打印复制修改）、解密、贝茨编号 |
| PDF 转换 | PDF 转 PPT（文字可编辑）、PDF 转 Excel（自动识别表格）、PDF 转 EPUB、OCR 文字识别（扫描件可搜索） |
| 图片转 PDF | 多图合并 PDF（排序、纸张、页边距、透明底处理） |

## 在对话里使用

- 「把桌面上的报告.docx 转成 PDF」→ `fc.py "…报告.docx" -t pdf --json`
- 「把这个 PDF 转成 PPT / Excel / EPUB」→ `-t pptx / xlsx / epub`
- 「把两份 PDF 合并」→ `fc.py tool merge a.pdf b.pdf -o 合并.pdf --json`
- 「给 PDF 每页右下角加 ABC-000001 编号」→ `fc.py tool bates 文件.pdf --opt prefix=ABC- --opt digits=6 --json`
- 「给这个 PDF 加上『内部资料』平铺水印」→ `fc.py tool watermark 文件.pdf --opt text=内部资料 --opt layout=tile --json`
- 「这个扫描件帮我 OCR」→ `fc.py tool ocr 文件.pdf --json`
- 全部工具与参数：`fc.py tools`

## 依赖的本机程序

| 路径（相对本插件） | 说明 |
|---|---|
| `app/engine.py` | 格式转换引擎（`python engine.py 输入 -t 目标 --json`） |
| `app/pdftools.py` | PDF 工具箱（`python pdftools.py <工具ID> 输入… --opt k=v --json`） |
| `app/server.py` + `app/web/index.html` | 图形界面服务（`http://127.0.0.1:8765`） |
| 程序目录下 `workspace/results` | 转换结果默认保存目录 |

依赖：本机 Microsoft Office（可选，Word/Excel/PPT 原生导出 PDF 时需要）、PyMuPDF、Pillow、pandoc、FFmpeg、openpyxl、python-docx、python-pptx、rapidocr_onnxruntime（离线 OCR），全部在 `requirements.txt` 中，由 `install.bat` 安装到 `.venv`。

## 保真是怎么保证的

- Word / PPT / Excel 转 PDF 使用本机 Office 原生导出，分页、字体、表格、手写签名等浮动图片位置原样保留。
- 转换后自动核对页数、正文文字、图片数量、字体嵌入；PDF 工具执行后同样自动复核（水印数量、加密生效、去水印无残留、压缩前后体积等）。
- 保真星级：★★★ 原生导出/像素级渲染/无损操作；★★☆ 版面重建（PDF 转 Word/PPT/Excel/EPUB、去水印、有损压缩）；★☆☆ 仅内容参考的兜底链路。
