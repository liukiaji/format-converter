# 万能格式转换工具 + PDF 工具箱

> **本地离线、排版保真**：文档 / 表格 / 演示 / 图片 / 音频 / 视频 互转 + 25 个 PDF 工具，全部在本机完成，**不上传任何文件**。
> 既是双击即用的桌面小工具（本地网页界面），也是可直接安装的 **WorkBuddy 插件**。

![PDF 工具箱](docs/preview-tools.png)

![格式转换](docs/preview-convert.png)

---

## 目录

- [功能亮点](#功能亮点)
- [快速开始（Windows 图形界面）](#快速开始windows-图形界面)
- [作为 WorkBuddy 插件使用](#作为-workbuddy-插件使用)
- [PDF 工具箱（25 个工具）](#pdf-工具箱25-个工具)
- [格式互转范围](#格式互转范围)
- [保真与自动校验](#保真与自动校验)
- [命令行用法](#命令行用法)
- [常见问题](#常见问题)
- [已知限制](#已知限制)
- [目录结构](#目录结构)
- [许可证](#许可证)

---

## 功能亮点

- **格式互转**：Word、PDF、PPT、Excel、TXT、Markdown、HTML、EPUB、图片、音频、视频等 **50+ 种源格式**互转（51 种源格式，详见下方矩阵）。
- **排版保真**：Word / PPT / Excel → PDF 直接调用本机 **Microsoft Office 原生导出**，分页、字体、表格、手写签名等浮动图片位置原样保留，不是第三方重排；PDF → 图片逐页像素级渲染。
- **转换后自动校验**：每个结果核对页数、文字完整性、图片数量、字体嵌入，给出保真星级与逐项检查结果；不达标会明确标出。
- **25 个 PDF 工具**：合并、拆分、压缩、旋转、删页、提取、整理重排、裁剪、改尺寸、水印（加/去）、加密/解密、贝茨编号、压缩、修复、PDF/A、去元数据、黑白、栅格化、压平、PDF→PPT/Excel/EPUB、OCR 文字识别、多图合 PDF。
- **结果可视化**：界面内缩略图翻页预览、下载、打开文件、打开所在文件夹。
- **纯本地、零上传**：不依赖任何在线服务；扫描件 OCR 也是离线模型（RapidOCR）。
- **双形态**：桌面网页界面（`http://127.0.0.1:8765`）+ WorkBuddy 插件（对话里直接下指令）。

---

## 快速开始（Windows 图形界面）

### 环境要求

| 项目 | 要求 |
|---|---|
| 系统 | Windows 10 / 11（64 位） |
| Python | 3.10–3.13（推荐 3.12；安装时勾选 **Add python.exe to PATH**）。如果电脑装过 WorkBuddy，安装脚本会自动复用它自带的 Python |
| Microsoft Office | **可选**。装了 Word/Excel/PowerPoint 才能走「原生导出」把 Office 文档转 PDF；没装 Office 时其余功能（PDF 工具箱、图片/音视频/文本互转等）照常可用 |
| 网络 | 仅安装依赖时需要；日常使用完全离线 |

### 安装步骤

1. 下载本仓库（二选一）：
   - 点页面右上角 **Code → Download ZIP** 并解压；
   - 或 `git clone https://github.com/liukiaji/format-converter.git`
2. 进入解压/克隆后的目录，**双击 `install.bat`**。
   脚本会自动：寻找 Python → 创建独立虚拟环境 `.venv` → 安装依赖（首次需下载约 150–250MB）→ 在桌面创建「**格式转换工具**」快捷方式。
   - 国内网络慢或默认源失败时，脚本会自动改用清华镜像重试；也可手动指定：`install.bat -IndexUrl https://pypi.tuna.tsinghua.edu.cn/simple`
3. 双击桌面「**格式转换工具**」，浏览器自动打开 `http://127.0.0.1:8765`。
   - 直达 PDF 工具箱：`http://127.0.0.1:8765/#tools`
4. 不想用了：删除整个文件夹和桌面快捷方式即可，虚拟环境都在文件夹内，不污染系统。

> 安装脚本只管“装依赖 + 建快捷方式”，**不会修改系统注册表、不会开机自启、不会上传任何数据**。

<details>
<summary>手动安装（不用 install.bat）</summary>

```powershell
# 在仓库根目录执行
py -3.12 -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python plugins\format-converter\app\server.py --open
```

启动后浏览器访问 `http://127.0.0.1:8765`。也可以运行根目录的 `启动转换器（显示日志）.cmd` 查看运行日志。
</details>

---

## 作为 WorkBuddy 插件使用

本仓库同时是一个 **WorkBuddy 插件市场**（`.codebuddy-plugin/marketplace.json`），插件本体在 `plugins/format-converter/`，自带程序与技能。

1. 先按上一节运行过 `install.bat`（让本机有装好依赖的 `.venv`）。
2. 在 WorkBuddy Code CLI 中添加市场并安装插件：

   ```
   /plugin marketplace add liukiaji/format-converter
   /plugin install format-converter@liukiaji-tools
   /reload-plugins
   ```

   > 如果提示找不到市场或插件，先运行 `/plugin marketplace list` 查看市场实际注册名（可能是 `liukiaji-tools` 或仓库名 `format-converter`），再执行 `/plugin install format-converter@<市场名>`。
   > 如果 WorkBuddy 桌面端插件管理支持“添加自定义市场”，填 `liukiaji/format-converter` 或仓库地址即可。
3. 之后在对话里直接说人话：

   - 「把桌面上的报告.docx 转成 PDF」
   - 「把这个 PDF 转成 PPT / Excel / EPUB」
   - 「把这两份 PDF 合并」
   - 「给这个 PDF 每页加『内部资料』平铺水印」
   - 「给这个 PDF 每页右下角加 ABC-000001 编号」
   - 「这个扫描件帮我 OCR，要能搜索」

插件通过 `skills/format-convert/scripts/fc.py` 调用本机引擎；`fc.py` 会自动定位插件自带的 `app/` 目录和带依赖的 Python（`.venv`、WorkBuddy 自带 Python 或 `FC_PYTHON` 环境变量）。

---

## PDF 工具箱（25 个工具）

在界面顶部切到「**PDF 工具箱**」页签，或访问 `http://127.0.0.1:8765/#tools`。

| 分类 | 工具 | 说明 |
|---|---|---|
| **页面整理**（8） | 合并 PDF | 多个 PDF 按顺序无损合成一个 |
| | 拆分 PDF | 每页一个 / 按页码范围 / 每 N 页拆一份 |
| | 提取页面 | 把指定页面提取成新 PDF（如 `1,3,5-8`） |
| | 删除页面 | 删除不需要的页，其余原样保留 |
| | 整理 PDF | 自定义页面顺序重排，可同时旋转 |
| | 旋转 PDF | 90° / 180° / 270°，可按页选择 |
| | 裁剪 PDF | 按百分比、毫米，或自动去白边 |
| | 调整 PDF 大小 | 统一改为 A4 / A3 / A5 / B5 / Letter / Legal / 自定义，可横竖排、等比或拉伸 |
| **优化与修复**（7） | 压缩 PDF | 无损 / 均衡 / 强力三档，显示压缩前后体积与减少比例 |
| | 修复 PDF | 逐页重建文档结构，抢救损坏打不开的 PDF |
| | PDF 转 PDF/A | 归档版：无加密、字体子集、写入 PDF/A-1b 标识 |
| | 删除元数据 | 清除作者、标题、软件、创建时间等隐藏信息 |
| | PDF 转黑白 | 灰度或纯黑白，适合打印、缩小体积 |
| | 栅格化 PDF | 每页转成图片，彻底不可编辑（防修改） |
| | 压平 PDF | 把批注 / 表单域 / 印章固化为页面内容（或整体栅格化） |
| **安全与水印**（5） | 添加水印 | 自定义文字：平铺或居中、角度、字号、颜色、不透明度、作用页码 |
| | 移除水印 | 按文字内容（倾斜平铺也可识别）、跨页重复图片、或批注型水印移除 |
| | 加密 PDF | AES-256，可限制打印 / 复制 / 修改 |
| | 解密 PDF | 输入正确密码后移除保护 |
| | 贝茨编号 | 每页自动编号：前缀 + 定长递增数字，四角/底部居中可选 |
| **PDF 转换**（4） | PDF 转 PPT | 每页一张幻灯片，文字可编辑、图片按原位插入、保留表格线；也可整页图片模式 |
| | PDF 转 Excel | 自动识别表格线/文字行列，还原成可编辑单元格；无表格页按行还原文字 |
| | PDF 转 EPUB | 提取标题、段落与表格，生成带目录的电子书 |
| | OCR 文字识别 | 扫描件加隐藏文字层，可搜索、可复制（离线 RapidOCR） |
| **图片转 PDF**（1） | 图片转 PDF | 多张图片合成 PDF：排序、纸张、方向、页边距、透明底自动转白 |

每个工具执行后都会自动复核，例如：水印是否落在每一页、加密后是否无密码打不开、去水印后是否还有残留、压缩前后体积对比等，结果卡上以校验标签展示。

---

## 格式互转范围

> 实际可转目标会自动按本机组件情况显示（缺少某组件时对应格式会隐藏）。在界面拖入文件即可看到全部目标格式；命令行可用 `--list` 查看。

| 类别 | 支持格式（源） | 常见目标 |
|---|---|---|
| 文字文档 | `docx` `doc` `docm` `rtf` `odt` | PDF、HTML、TXT、Markdown、EPUB、ODT、RST、LaTeX、图片（经 PDF 渲染） |
| PDF | `pdf` | Word、**PPT、Excel、EPUB**、TXT、Markdown、HTML、SVG、PNG/JPG/WebP/BMP/TIFF 等（逐页） |
| 演示文稿 | `pptx` `ppt` | PDF、PPT/PPTX、逐页图片、TXT、Markdown、HTML |
| 电子表格 | `xlsx` `xls` `xlsm` `csv` `tsv` | PDF、XLSX/XLS、CSV/TSV、HTML、图片 |
| 文本 / 网页 / 电子书 | `txt` `md` `html` `htm` `rst` `tex` `epub` | Word、PDF、HTML、Markdown、TXT、EPUB、ODT、RST、LaTeX |
| 图片 | `png` `jpg` `jpeg` `webp` `bmp` `gif` `tif` `tiff` `ico` `avif` `ppm` `tga` | 相互转换、PDF |
| 音频 | `mp3` `wav` `flac` `aac` `m4a` `ogg` `opus` `wma` `aiff`（另支持 `amr` `ape` 作源） | 相互转码（FFmpeg） |
| 视频 | `mp4` `mkv` `mov` `avi` `webm` `flv` `wmv` `m4v` `mpg` `mpeg` `ts` `3gp` | 相互转码、提取音频、GIF |

---

## 保真与自动校验

| 保真度 | 场景 |
|---|---|
| ★★★ | Word/PPT/Excel → PDF（本机 Office 原生导出）；PDF → 图片/SVG（逐页渲染）；图片互转；音视频转码；PDF 页面整理（合并/拆分/旋转/删页/提取/重排/水印/编号/加密/无损压缩） |
| ★★☆ | PDF → Word/PPT/Excel/EPUB；Markdown/HTML → PDF/Word；去水印、有损压缩、修复、OCR、压平栅格化、转黑白 —— 按版面重建或重采样，可能有细微差异 |
| ★☆☆ | 仅作内容参考的兜底链路 |

每次转换/工具处理后引擎都会复核（如 PDF 核对页数、正文字符覆盖率、图片数量、字体嵌入），在界面上以校验标签展示，命令行以 `verify` 字段返回。

---

## 命令行用法

安装完成后，根目录的 `fc.cmd` 已自动使用 `.venv` 中的 Python：

```bat
:: 查看某文件能转成哪些格式
fc.cmd "D:\资料\报告.docx" --list

:: 格式互转（加 --json 方便程序读取）
fc.cmd "D:\资料\报告.docx" -t pdf --json
fc.cmd "D:\资料\报告.pdf" -t pptx --json
fc.cmd "D:\音乐\a.wav" -t mp3 --quality high --json

:: 列出全部 PDF 工具及参数
fc.cmd tools

:: 执行 PDF 工具（--opt key=value 传参数）
fc.cmd tool merge a.pdf b.pdf -o 合并.pdf --json
fc.cmd tool watermark 文件.pdf --opt text=内部资料 --opt layout=tile --json
fc.cmd tool bates 文件.pdf --opt prefix=ABC- --opt digits=6 --json
fc.cmd tool ocr 扫描件.pdf --json
```

也可以直接调用引擎脚本：

```bat
.venv\Scripts\python plugins\format-converter\app\engine.py  输入文件 -t 目标格式 --json
.venv\Scripts\python plugins\format-converter\app\pdftools.py merge a.pdf b.pdf -o 合并.pdf --json
```

---

## 常见问题

**Q：双击桌面快捷方式没反应 / 浏览器没打开？**
先确认已完成 `install.bat` 且没有报错；再运行根目录的 `启动转换器（显示日志）.cmd` 看日志。若 8765 端口被占用，可手动指定端口：`.venv\Scripts\python plugins\format-converter\app\server.py --port 8770 --open`。

**Q：Word 转 PDF 提示没有 Microsoft Word？**
「原生导出」依赖本机安装 Microsoft Office。没装的话可以改用 LibreOffice 链路（不在默认支持内），或者先用其他工具把 Word 存成 PDF 再用本工具的 PDF 工具箱处理。

**Q：提取出来的 PDF 文字或水印有偏差？**
去文字水印是按文字对象精确删除（含倾斜平铺文字），如果水印和正文重叠可能连带影响正文；建议处理后用界面缩略图检查一下。栅格化 / 黑白 / 压平后的 PDF 文字不可编辑，这是正常现象。

**Q：OCR 支持哪些语言？**
默认离线模型以中文为主，同时可识别常用英文与数字；首次调用 OCR 时加载模型需要几秒。

**Q：为什么 README 截图里有 `D:\格式转换工具`？**
截图取自作者本机环境，程序位置随你安装的位置而定，界面底部会显示实际的输出目录。

**Q：会收集我的文件吗？**
不会。程序只监听本机 `127.0.0.1`，所有处理都在本机内存/临时目录中完成，没有任何联网上传逻辑；唯一会联网的是安装依赖时的 pip。

---

## 已知限制

- 仅针对 **Windows 10/11** 测试与打包（依赖 Windows COM 调用 Office；快捷方式脚本为 PowerShell）。
- **不支持“直接编辑 PDF 已有文字”**：本地重排已有文字极易错位，建议用「PDF → Word」编辑后再导出。
- **不支持 CAJ 转 PDF**：需要 CAJ 专有组件，本机无法离线完成。
- PDF → Word/PPT/Excel/EPUB 属于版面重建，复杂版式、图表、多栏排版可能有细微偏差；扫描件需先 OCR 再转。
- 视频转码速度取决于本机 CPU 与源视频长度。

---

## 目录结构

```
format-converter/
├─ install.bat / install.ps1          一键安装：虚拟环境 + 依赖 + 桌面快捷方式
├─ fc.cmd                             命令行入口（格式转换 / PDF 工具）
├─ 启动转换器（显示日志）.cmd          带日志窗口启动
├─ requirements.txt                   Python 依赖
├─ docs/                              README 预览图
├─ .codebuddy-plugin/marketplace.json  WorkBuddy 插件市场清单
└─ plugins/format-converter/          WorkBuddy 插件本体
   ├─ .codebuddy-plugin/plugin.json   插件清单
   ├─ skills/format-convert/
   │  ├─ SKILL.md                     技能说明（25 个 PDF 工具表 + 格式矩阵）
   │  └─ scripts/fc.py                技能调用的包装脚本
   ├─ ai.workbuddy/assets/icon.svg    插件图标
   └─ app/                            转换程序（自包含）
      ├─ engine.py                    格式转换引擎（路由 + 各格式转换器 + 保真校验）
      ├─ pdftools.py                  PDF 工具箱（25 个工具 + 命令行）
      ├─ server.py                    本地 HTTP 服务（127.0.0.1:8765）
      ├─ web/index.html               单页界面（无外部 CDN，纯离线）
      └─ icon.ico / icon.png
```

技术栈：Python 3 · PyMuPDF（PDF 解析/编辑/渲染/OCR 版面）· Pillow · FFmpeg（经 imageio-ffmpeg）· Pandoc（经 pypandoc_binary）· python-docx / python-pptx / openpyxl · RapidOCR + ONNX Runtime（离线 OCR）· pywin32（Office 原生导出）· 原生 HTML/CSS/JS 单页界面。

---

## 许可证

[MIT](LICENSE) © 2026 刘开吉 (liukiaji)。欢迎提 Issue / PR 一起完善。
