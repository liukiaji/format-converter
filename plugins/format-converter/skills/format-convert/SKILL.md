---
name: format-convert
description: 万能格式转换 + PDF 工具箱：文档（Word/PDF/PPT/Excel/TXT/Markdown/HTML/EPUB）、图片（PNG/JPG/WebP/BMP/GIF/TIFF/ICO/AVIF）、音频（MP3/WAV/FLAC/AAC/M4A/OGG/OPUS/WMA）、视频（MP4/MKV/MOV/AVI/WebM/FLV/WMV/TS 等）格式互转；以及 PDF 合并、拆分、压缩、旋转、删页、提取、整理、裁剪、改尺寸、加水印、去水印、加密、解密、栅格化、压平、删元数据、贝茨编号、黑白转换、修复、PDF/A 归档、OCR 识别、PDF 转 PPT/Excel/EPUB、多图合 PDF。当用户说“把 xx 转成 pdf/word/图片/mp3/mp4”“转换文件格式”“转码”“docx 转 pdf”“pdf 转 word/ppt/excel/epub”“ppt 转图片”“视频提取音频”“mp4 转 gif”“png 转 jpg”“图片转 pdf”“批量转格式”“合并/拆分/压缩 pdf”“给 pdf 加水印/去水印”“pdf 加密/解密”“pdf 旋转/删页面/裁剪/改尺寸”“pdf 加页码/贝茨编号”“扫描件 ocr 文字识别”“pdf 转黑白/栅格化/压平/去元数据/修复”“pdf 转 pdf/a”时使用本技能。
---

# 万能格式转换 + PDF 工具箱（本地引擎）

本技能把用户的文件交给插件自带的转换引擎 `app/engine.py`（格式互转）与 `app/pdftools.py`（PDF 工具箱）完成，`scripts/fc.py` 会自动定位程序目录（插件目录内自带 `app/`；也支持环境变量 `FC_ROOT` 指向程序目录，或本机常见安装位置如 `D:\格式转换工具`）。
**全部在本机离线完成，不需要任何连接器或授权**；转换质量优先保证排版不变：
Word / PPT / Excel 转 PDF 调用本机 Microsoft Office 原生导出；PDF 转图片逐页像素级渲染；图片用 Pillow；音视频用 FFmpeg；PDF 工具用 PyMuPDF；OCR 用 rapidocr（离线）。

## 调用方式

通过本技能目录下的包装脚本 `scripts/fc.py` 调用（自动找到带依赖的 Python 和引擎）：

```bash
# A. 格式互转（引擎参数一致）
python "<本技能目录>/skills/format-convert/scripts/fc.py" "<输入文件绝对路径>" -t <目标格式> [选项] --json

# B. PDF 工具箱：先看有哪些工具 / 每个工具的选项
python ".../scripts/fc.py" tools
python ".../scripts/fc.py" tool            # 同上，带参数说明

# C. 执行一个 PDF 工具
python ".../scripts/fc.py" tool <工具ID> <输入1> [输入2...] [--opt key=value ...] [-o 输出名] [--out-dir 目录] --json
```

- 查看某文件**能转成哪些格式**：把 `-t <目标格式>` 换成 `--list`。
- 格式互转常用选项：`-o "<输出路径>"`；`--out-dir "<目录>"`（默认保存到源文件同目录，重名自动加序号）；`--quality high|medium|low`；`--dpi 200`（PDF 转图片清晰度）。
- PDF 工具用 `--opt key=value` 传参数（如 `--opt pages=1-3,5`、`--opt mode=every`、`--opt pages="1-3;4-6"` 注意分号在 bash 里要加引号）；`-o` 等价于 `--opt out_name=...`；`--out-dir` 指定输出目录（默认是程序目录下的 `workspace\results\cli`），未指定时也可用 `--out-dir` 传用户桌面路径。
- 若本机还没装依赖：请先在程序目录运行 `install.bat`（或 `pip install -r requirements.txt`），或设置 `FC_PYTHON` 指向装有依赖的 python.exe。
- 始终加 `--json`，便于准确读取结果。认真阅读命令输出，不要把失败当成功。
- 若 `python` 不可用，改用 `py -3`；Windows 下路径用双引号包住。

## PDF 工具清单（工具ID · 参数 --opt）

| 分组 | 工具ID | 说明 · 关键参数 |
|---|---|---|
| 页面整理 | `merge` | 合并多个 PDF（至少 2 个输入，按传入顺序）；`out_name` |
| | `split` | 拆分：`mode=every`（每页一个）/ `mode=ranges` + `ranges=1-3;4-6` / `mode=chunks` + `chunk=2` |
| | `extract` | 提取页面：`pages=1,3,5-8` |
| | `remove_pages` | 删除页面：`pages=2,5-7` |
| | `organize` | 重排页面：`order=3,1,2,4-6`；可加 `rotate=90` |
| | `rotate` | 旋转：`angle=90`（或 180/270/-90），`pages=全部` 或 `1-2` |
| | `crop` | 裁剪：`mode=percent`（`top/bottom/left/right` 百分比）/ `mode=mm`（毫米）/ `mode=auto`（自动去白边）；`pages` |
| | `resize` | 改页面尺寸：`size=A4/A3/A5/B5/Letter/Legal/custom`，custom 配 `width`/`height`(mm)，`orient=auto/portrait/landscape`，`fit=contain/stretch` |
| 优化与修复 | `compress` | 压缩：`level=lossless/balanced/strong` |
| | `repair` | 修复损坏/打不开的 PDF |
| | `pdfa` | 转归档版 PDF/A（无加密、字体子集、写入 PDF/A-1b 标识） |
| | `remove_metadata` | 清除作者/标题/软件/时间等元数据 |
| | `blackwhite` | 转黑白：`mode=gray/bw`，`dpi=150/200/300`，`threshold=160`（bw 用） |
| | `rasterize` | 栅格化（整页转图片，不可编辑）：`dpi=150` |
| | `flatten` | 压平：`mode=annot`（固化批注/表单，保留文字）/ `mode=full` + `dpi`（整体栅格化） |
| 安全与水印 | `watermark` | 加水印：`text=...`，`layout=tile/center`，`size=40`，`opacity=0.25`，`angle=35`，`color=#808080`，`pages` |
| | `remove_watermark` | 去水印：`mode=text` + `text=水印文字` / `mode=image`（自动识别跨页重复图片水印）/ `mode=annot`（删批注型水印） |
| | `protect` | 加密：`user_pw=密码`（必填），`owner_pw`，`allow_print=true/false`，`allow_copy`，`allow_modify` |
| | `unlock` | 解密：`password=当前密码` |
| | `bates` | 贝茨编号：`prefix=DOC-`，`start=1`，`digits=6`，`pos=bottom-right/bottom-center/bottom-left/top-right/top-left`，`size=9`，`margin=24` |
| PDF 转换 | `to_ppt` | PDF→PPT：`editable=true`（文字可编辑）/`false`（整页图片） |
| | `to_excel` | PDF→Excel（自动识别表格与文字行列） |
| | `to_epub` | PDF→EPUB（带目录） |
| | `ocr` | OCR 文字识别（扫描件加隐藏文字层，可搜索复制）：`dpi=180` |
| 图片转 PDF | `images_to_pdf` | 多张图片按顺序合成 PDF：`page_size=auto/A4/A3/A5/B5/Letter/Legal`，`orient=auto/portrait/landscape`，`margin=10`(mm)，`order=as-is/name/reverse`，`white_bg=true` |

> 参数名也以 `fc.py tools` 的实际输出为准。`pages` 统一支持 `全部`/留空=全部，`1,3,5-8` 这种写法。

## 操作步骤

1. **判断任务类型**：用户要“转格式/转码”用 A；要“对 PDF 做操作（合并、拆分、压缩、水印、加密、旋转、删页、提取页码、裁剪、转 PPT/Excel、OCR…）”用 C。
2. **确认输入与输出**：确认输入文件的绝对路径、目标格式/工具、以及用户是否指定保存位置（未指定就保存到源文件同目录；PDF 工具未指定 `--out-dir` 时默认在程序目录下的 `workspace\results\cli`，向用户汇报实际路径，或主动用 `--out-dir` 放到用户桌面/指定目录）。
3. **（可选）确认可行性**：格式互转可先 `--list --json` 看目标格式；PDF 工具可先 `fc.py tools --json` 看参数。
4. **执行并读取结果**：
   - `ok`：是否成功；失败时看 `error`（中文原因，例如“未检测到本机 Microsoft Word”“PDF 密码不正确”“页码超出范围”）。
   - `outputs`：输出文件绝对路径列表（拆分、PDF 转图片、多工作表 CSV 会有多个）。
   - `fidelity`：排版保真度，`3`=★★★ 高，`2`=★★☆ 中（结构保留、可能轻微重排，如 PDF 转 Word/PPT），`1`=★☆☆ 低。
   - `route`：实际转换链路（如 `["md","html","pdf"]`）；`note` 为说明；`elapsed` 为耗时秒数。
   - `verify`：自动校验，含 `level`（`pass`/`warn`/`fail`）、`pages`、`summary`、`checks[]`（每项 `{k, v, ok, level}`）。PDF 工具会核对页数、水印数量、加密后无密码打不开、去水印后无残留等。
   - 向用户汇报：输出路径、结果摘要（`summary`）、保真星级和必要的提醒（例如去文字水印可能连带清除重叠正文、栅格化/黑白后文字不可编辑、PDF 转 PPT 复杂版式可能有偏差）。
5. **批量转换**：格式互转对每个文件分别调用；`merge` / `images_to_pdf` 一次把所有文件按顺序传给同一个命令（顺序即合并顺序）。
6. **用户想要图形界面时**：双击桌面「格式转换工具」快捷方式（运行 `install.bat` 后自动创建），或手动运行程序目录下的 `启动（显示日志）.cmd`，打开 `http://127.0.0.1:8765`（也可直接访问 `http://127.0.0.1:8765/#tools` 进入 PDF 工具箱）。PDF 工具箱里点任意工具卡片即可添加文件、填写选项并处理，结果带预览、校验、下载和打开位置。

## 格式互转范围（速查）

| 源类型 | 常见目标 |
|---|---|
| Word：docx / doc / docm / rtf | pdf、html、txt、md、doc/docx/rtf、epub、odt、rst、tex、png/jpg 等图片（经 PDF 渲染） |
| PDF | docx、**pptx、xlsx、epub**、txt、md、html、svg、png/jpg/webp/bmp/tiff/gif/ppm/tga（逐页） |
| 演示：pptx / ppt | pdf、pptx/ppt、png/jpg/webp/bmp/tiff/gif（逐页）、txt、md、html |
| 表格：xlsx / xls / xlsm / csv / tsv | pdf、xlsx/xls、csv/tsv、html、png/jpg |
| 文本：txt / md / html / htm / rst / tex / epub | docx、pdf、html、md、txt、epub、odt、rst、tex |
| 图片：png / jpg / webp / bmp / gif / tif / tiff / ico / avif / ppm / tga | 相互转换、pdf |
| 音频：mp3 / wav / flac / aac / m4a / ogg / opus / wma / aiff（源还可含 amr / ape） | 相互转码 |
| 视频：mp4 / mkv / mov / avi / webm / flv / wmv / m4v / mpg / mpeg / ts / 3gp | 相互转码、gif、提取音频 |

不同源类型的可转目标以 `--list` 的实际返回为准（缺少某组件时，对应格式会自动隐藏）。

## 保真度约定

- **★★★（3）**：Word/PPT/Excel → PDF（本机 Office 原生导出）；PDF → 图片/SVG（逐页渲染）；图片互转；音视频转码；PDF 页面整理（合并/拆分/旋转/删页/提取/重排/水印/编号/加密/压缩无损）——原页面内容原样保留。
- **★★☆（2）**：PDF → Word/PPT/Excel/EPUB；Markdown/HTML → PDF/Word；去水印、压缩（有损）、修复、OCR、压平栅格化、转黑白——按版面重建或像素重采样，可能有细微差异。
- **★☆☆（1）**：仅作内容参考的兜底链路。汇报时要向用户说明。

## 出错处理

- 返回 `ok:false` 或退出码非 0：把 `error` 原文转告用户并给出建议（如密码错误、页码范围超出、扫描件需先 OCR、去水印未匹配到文字等）。
- 若提示“未找到转换引擎”：说明程序目录被移动/删除，或插件还没完成依赖与程序安装（请先运行 `install.bat`）。请用户确认安装位置，**不要**伪造成功结果，也不要自行在其他位置重建整套程序。
- 若提示某个依赖缺失（如 pypandoc / imageio_ffmpeg / OCR 组件）：如实告知缺失组件与受影响的工具，其余功能仍可正常使用。
- 不要修改程序目录下的程序文件；只做转换/工具处理与读取输出。
