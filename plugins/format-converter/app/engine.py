# -*- coding: utf-8 -*-
"""
万能格式转换引擎
================
文档（Word / PDF / PPT / Excel / TXT / Markdown / HTML）· 图片 · 音频 · 视频 互转。

设计要点：
- 文档类优先调用本机 Microsoft Office（Word / Excel / PowerPoint）的原生导出引擎，
  最大程度保持原排版（分页、字体、表格、图片位置、页眉页脚）。
- PDF 渲染 / 生成使用 PyMuPDF，图片使用 Pillow，音视频使用 ffmpeg。
- 没有直接转换器时，自动寻找“中转格式”链路（例如 md -> HTML -> Word -> PDF）。
- 每个转换结果都带有“排版保真度”评级（3 高 / 2 中 / 1 低），方便用户判断。

命令行：
    python engine.py 输入文件 -t 目标格式 [-o 输出文件] [--out-dir 目录]
                    [--quality high|medium|low] [--dpi 200] [--json]
    python engine.py --list 文件        列出该文件可转换的目标格式
"""

from __future__ import annotations

import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent
WORK_DIR = ROOT_DIR / "workspace"


class ConvertError(Exception):
    """转换失败时抛出的业务异常（带中文原因）。"""


# --------------------------------------------------------------------------
# 1. 格式注册表
# --------------------------------------------------------------------------

# 规范名 -> 中文说明
EXT_LABEL = {
    # 文档
    "pdf": "PDF 文档",
    "docx": "Word 文档 (.docx)",
    "doc": "Word 97-2003 (.doc)",
    "docm": "Word 宏文档 (.docm)",
    "rtf": "RTF 富文本",
    "txt": "纯文本 TXT",
    "md": "Markdown",
    "html": "网页 HTML",
    "htm": "网页 HTML",
    "epub": "电子书 EPUB",
    "rst": "reStructuredText",
    "tex": "LaTeX",
    "odt": "OpenDocument 文本",
    # 表格
    "xlsx": "Excel 工作簿 (.xlsx)",
    "xls": "Excel 97-2003 (.xls)",
    "xlsm": "Excel 宏工作簿 (.xlsm)",
    "csv": "CSV 表格",
    "tsv": "TSV 表格",
    "json": "JSON 数据",
    # 演示
    "pptx": "PowerPoint 演示 (.pptx)",
    "ppt": "PowerPoint 97-2003 (.ppt)",
    # 图片
    "png": "PNG 图片",
    "jpg": "JPG 图片",
    "jpeg": "JPG 图片",
    "webp": "WebP 图片",
    "bmp": "BMP 图片",
    "gif": "GIF 动图",
    "tif": "TIFF 图片",
    "tiff": "TIFF 图片",
    "ico": "ICO 图标",
    "avif": "AVIF 图片",
    "ppm": "PPM 图片",
    "tga": "TGA 图片",
    # 音频
    "mp3": "MP3 音频",
    "wav": "WAV 无损音频",
    "flac": "FLAC 无损音频",
    "aac": "AAC 音频",
    "m4a": "M4A 音频",
    "ogg": "OGG 音频",
    "opus": "Opus 音频",
    "wma": "WMA 音频",
    "aiff": "AIFF 音频",
    "amr": "AMR 录音",
    "ape": "APE 无损音频",
    # 视频
    "mp4": "MP4 视频",
    "mkv": "MKV 视频",
    "mov": "MOV 视频",
    "avi": "AVI 视频",
    "webm": "WebM 视频",
    "flv": "FLV 视频",
    "wmv": "WMV 视频",
    "m4v": "M4V 视频",
    "mpg": "MPG 视频",
    "mpeg": "MPEG 视频",
    "ts": "TS 视频流",
    "3gp": "3GP 手机视频",
}

FAMILY_OF = {}
for _e in ["pdf"]:
    FAMILY_OF[_e] = "pdf"
for _e in ["docx", "doc", "docm", "rtf", "odt"]:
    FAMILY_OF[_e] = "word"
for _e in ["txt", "md", "html", "htm", "rst", "tex", "epub"]:
    FAMILY_OF[_e] = "text"
for _e in ["xlsx", "xls", "xlsm", "csv", "tsv"]:
    FAMILY_OF[_e] = "sheet"
for _e in ["pptx", "ppt"]:
    FAMILY_OF[_e] = "slide"
for _e in ["png", "jpg", "jpeg", "webp", "bmp", "gif", "tif", "tiff", "ico", "avif", "ppm", "tga"]:
    FAMILY_OF[_e] = "image"
for _e in ["mp3", "wav", "flac", "aac", "m4a", "ogg", "opus", "wma", "aiff", "amr", "ape"]:
    FAMILY_OF[_e] = "audio"
for _e in ["mp4", "mkv", "mov", "avi", "webm", "flv", "wmv", "m4v", "mpg", "mpeg", "ts", "3gp"]:
    FAMILY_OF[_e] = "video"

FAMILY_LABEL = {
    "pdf": "PDF 文档",
    "word": "文字文档",
    "text": "文本 / 网页 / 电子书",
    "sheet": "电子表格",
    "slide": "演示文稿",
    "image": "图片",
    "audio": "音频",
    "video": "视频",
}

# 同义扩展名归一，避免出现 jpg -> jpeg 这种无意义转换
_CANON = {"jpeg": "jpg", "tif": "tiff", "htm": "html", "markdown": "md", "oga": "ogg", "aif": "aiff"}
_CANON_BACK = {"jpg": ["jpg"], "tiff": ["tiff"], "html": ["html"], "md": ["md"], "ogg": ["ogg"], "aiff": ["aiff"]}


def canon(ext: str) -> str:
    ext = ext.lower().lstrip(".")
    return _CANON.get(ext, ext)


# --------------------------------------------------------------------------
# 2. 运行环境探测
# --------------------------------------------------------------------------

_CAPS = None


def _check_pandoc():
    try:
        import pypandoc

        ver = pypandoc.get_pandoc_version()
        return bool(ver), str(ver)
    except Exception:
        return False, None


def _check_ffmpeg():
    try:
        import imageio_ffmpeg

        exe = imageio_ffmpeg.get_ffmpeg_exe()
        if exe and Path(exe).exists():
            return exe
    except Exception:
        pass
    env = os.environ.get("FC_FFMPEG")
    if env and Path(env).exists():
        return env
    # 兜底：剪映自带的 ffmpeg（编码器不全，仅能应急）
    cands = list(Path(os.environ.get("LOCALAPPDATA", "")).glob("JianyingPro/Apps/*/ffmpeg.exe"))
    if cands:
        return str(cands[-1])
    return None


def _check_office():
    """检测本机 Office COM 是否可用（Word / Excel / PowerPoint 分别判断）。"""
    res = {"word": False, "excel": False, "powerpoint": False}
    try:
        import win32com.client  # noqa: F401
    except Exception:
        return res
    try:
        import winreg

        def has_progid(pid):
            try:
                winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, pid + "\\CLSID")
                return True
            except OSError:
                return False

        res["word"] = has_progid("Word.Application")
        res["excel"] = has_progid("Excel.Application")
        res["powerpoint"] = has_progid("PowerPoint.Application")
    except Exception:
        pass
    return res


def caps(refresh: bool = False) -> dict:
    global _CAPS
    if _CAPS is None or refresh:
        pandoc_ok, pandoc_ver = _check_pandoc()
        ffmpeg = _check_ffmpeg()
        office = _check_office()
        try:
            import pymupdf  # noqa: F401
            pymupdf_ok = True
        except Exception:
            pymupdf_ok = False
        try:
            import PIL  # noqa: F401
            pillow_ok = True
        except Exception:
            pillow_ok = False
        _CAPS = {
            "pandoc": pandoc_ok,
            "pandoc_version": pandoc_ver,
            "ffmpeg": ffmpeg,
            "office": office,
            "pymupdf": pymupdf_ok,
            "pillow": pillow_ok,
        }
    return _CAPS


# --------------------------------------------------------------------------
# 3. 通用工具
# --------------------------------------------------------------------------

def unique_path(p: Path) -> Path:
    p = Path(p)
    if not p.exists():
        return p
    stem, suffix = p.stem, p.suffix
    for i in range(1, 2000):
        q = p.with_name(f"{stem} ({i}){suffix}")
        if not q.exists():
            return q
    return p.with_name(f"{stem}_{int(time.time())}{suffix}")


def quality_rank(opts: dict) -> str:
    q = (opts or {}).get("quality", "high")
    return q if q in ("high", "medium", "low") else "high"


def quality_value(opts: dict) -> int:
    return {"high": 95, "medium": 85, "low": 72}[quality_rank(opts)]


def audio_bitrate(opts: dict) -> str:
    return {"high": "320k", "medium": "192k", "low": "128k"}[quality_rank(opts)]


def video_crf(opts: dict) -> str:
    return {"high": "20", "medium": "24", "low": "28"}[quality_rank(opts)]


class _Com:
    """COM 初始化上下文（每个工作线程都需要）。"""

    def __enter__(self):
        import pythoncom

        pythoncom.CoInitialize()
        return self

    def __exit__(self, *exc):
        import pythoncom

        pythoncom.CoUninitialize()
        return False


def _abs(p) -> str:
    return os.path.abspath(str(p))


# --------------------------------------------------------------------------
# 4. Office COM 转换（排版保真的核心）
# --------------------------------------------------------------------------

def _word_app():
    import win32com.client

    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    try:
        app.AutomationSecurity = 3  # 禁止文档内宏，避免转换时被宏干扰
    except Exception:
        pass
    try:
        app.Options.CheckGrammarAsYouType = False
        app.Options.CheckSpellingAsYouType = False
    except Exception:
        pass
    return app


WORD_SAVE_FORMAT = {
    "doc": 0,
    "docx": 16,
    "docm": 13,
    "rtf": 6,
    "txt": 7,      # wdFormatUnicodeText
    "html": 10,    # wdFormatFilteredHTML
    "htm": 10,
    "pdf": 17,
}


def word_convert(src, target, out, opts):
    """用本机 Word 打开任意支持的文档并另存为目标格式。"""
    if not caps()["office"]["word"]:
        raise ConvertError("未检测到本机 Microsoft Word，无法使用高保真文档转换")
    target = canon(target)
    out = Path(out)
    with _Com():
        app = _word_app()
        doc = None
        try:
            doc = app.Documents.Open(
                _abs(src),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
            if target == "pdf":
                try:
                    doc.ExportAsFixedFormat(
                        OutputFileName=_abs(out),
                        ExportFormat=17,
                        OpenAfterExport=False,
                        OptimizeFor=0,
                        Range=0,
                        Item=0,
                        IncludeDocProps=True,
                        KeepIRM=True,
                        CreateBookmarks=1,
                        DocStructureTags=True,
                        BitmapMissingFonts=True,
                        UseISO19005_1=False,
                    )
                except Exception:
                    # 兜底：与 Word 界面「另存为 PDF」完全等价的导出路径
                    if out.exists():
                        try:
                            out.unlink()
                        except OSError:
                            pass
                    doc.SaveAs2(FileName=_abs(out), FileFormat=17)
            else:
                fmt = WORD_SAVE_FORMAT.get(target)
                if fmt is None:
                    raise ConvertError(f"Word 不支持导出为 {target}")
                doc.SaveAs2(FileName=_abs(out), FileFormat=fmt)
            if not out.exists():
                raise ConvertError("Word 未生成输出文件")
        finally:
            try:
                if doc is not None:
                    doc.Close(False)
            except Exception:
                pass
            try:
                app.Quit(False)
            except Exception:
                pass
    return [out]


def _excel_app():
    import win32com.client

    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        app.ScreenUpdating = False
    except Exception:
        pass
    return app


def excel_convert(src, target, out, opts):
    """Excel COM：导出 PDF（保留打印排版）或另存 xlsx/xls。"""
    if not caps()["office"]["excel"]:
        raise ConvertError("未检测到本机 Microsoft Excel，无法转换表格")
    target = canon(target)
    out = Path(out)
    with _Com():
        app = _excel_app()
        wb = None
        try:
            wb = app.Workbooks.Open(_abs(src), ReadOnly=True, UpdateLinks=0)
            if target == "pdf":
                wb.ExportAsFixedFormat(0, _abs(out))
            elif target == "xlsx":
                wb.SaveAs(_abs(out), FileFormat=51)
            elif target == "xls":
                wb.SaveAs(_abs(out), FileFormat=56)
            else:
                raise ConvertError(f"Excel 不支持导出为 {target}")
            if not out.exists():
                raise ConvertError("Excel 未生成输出文件")
        finally:
            try:
                if wb is not None:
                    wb.Close(False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass
    return [out]


def ppt_convert(src, target, out, opts):
    """PowerPoint COM：导出 PDF 或另存 pptx/ppt。"""
    if not caps()["office"]["powerpoint"]:
        raise ConvertError("未检测到本机 Microsoft PowerPoint，无法转换演示文稿")
    target = canon(target)
    out = Path(out)
    save_map = {"pdf": 32, "pptx": 24, "ppt": 1}
    if target not in save_map:
        raise ConvertError(f"PowerPoint 不支持导出为 {target}")
    with _Com():
        import win32com.client

        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = None
        try:
            pres = app.Presentations.Open(_abs(src), ReadOnly=True, Untitled=False, WithWindow=False)
            pres.SaveAs(_abs(out), save_map[target])
            if not out.exists():
                raise ConvertError("PowerPoint 未生成输出文件")
        finally:
            try:
                if pres is not None:
                    pres.Close()
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass
    return [out]


# --------------------------------------------------------------------------
# 5. PDF 处理（PyMuPDF）
# --------------------------------------------------------------------------

def _pymupdf():
    try:
        import pymupdf

        return pymupdf
    except Exception as e:  # pragma: no cover
        raise ConvertError(f"缺少 PyMuPDF 组件：{e}")


def pdf_to_docx(src, target, out, opts):
    """PDF -> Word：优先 pdf2docx（按版面重建），否则用 Word 的 PDF 重排。"""
    out = Path(out)
    try:
        from pdf2docx import Converter  # type: ignore

        cv = Converter(str(src))
        try:
            cv.convert(str(out))
        finally:
            cv.close()
        if out.exists() and out.stat().st_size > 0:
            return [out]
    except Exception:
        pass
    # 回退：Word 打开 PDF 后另存 docx
    if caps()["office"]["word"]:
        if out.exists():
            out.unlink()
        return word_convert(src, "docx", out, opts)
    raise ConvertError("PDF 转 Word 需要 pdf2docx 组件或本机 Microsoft Word")


def pdf_render(src, target, out, opts):
    """PDF -> 图片（按页渲染，保留原始版面）。多页会输出多个文件。"""
    pymupdf = _pymupdf()
    target = canon(target)
    if target in ("jpeg",):
        target = "jpg"
    dpi = int(float((opts or {}).get("dpi") or 200))
    dpi = max(36, min(dpi, 600))
    q = quality_value(opts)
    out = Path(out)
    doc = pymupdf.open(str(src))
    outs = []
    n = doc.page_count
    try:
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            p = out if n == 1 else out.with_name(f"{out.stem}_第{i + 1}页{out.suffix}")
            if target == "png":
                pix.save(str(p))
            elif target in ("jpg",):
                pix.pil_save(str(p), format="JPEG", quality=q, optimize=True)
            elif target == "webp":
                pix.pil_save(str(p), format="WEBP", quality=q)
            elif target in ("tiff",):
                pix.pil_save(str(p), format="TIFF", compression="tiff_lzw")
            elif target == "bmp":
                pix.pil_save(str(p), format="BMP")
            elif target == "gif":
                pix.pil_save(str(p), format="GIF")
            elif target == "ppm":
                pix.save(str(p))
            elif target == "tga":
                pix.pil_save(str(p), format="TGA")
            else:
                pix.save(str(p))
            outs.append(p)
    finally:
        doc.close()
    return outs


def pdf_to_svg(src, target, out, opts):
    pymupdf = _pymupdf()
    out = Path(out)
    doc = pymupdf.open(str(src))
    outs = []
    n = doc.page_count
    try:
        for i, page in enumerate(doc):
            p = out if n == 1 else out.with_name(f"{out.stem}_第{i + 1}页{out.suffix}")
            p.write_text(page.get_svg_image(text_as_path=False), encoding="utf-8")
            outs.append(p)
    finally:
        doc.close()
    return outs


def pdf_to_txt(src, target, out, opts):
    pymupdf = _pymupdf()
    out = Path(out)
    doc = pymupdf.open(str(src))
    try:
        parts = []
        for i, page in enumerate(doc):
            parts.append(page.get_text("text"))
        text = "\n\f\n".join(parts)
    finally:
        doc.close()
    out.write_text(text, encoding="utf-8")
    return [out]


def pdf_to_html(src, target, out, opts):
    pymupdf = _pymupdf()
    out = Path(out)
    doc = pymupdf.open(str(src))
    body = []
    try:
        for i, page in enumerate(doc):
            frag = page.get_text("xhtml")
            # 去掉 xhtml 外层 div，保留内部结构
            frag = re.sub(r"^<div[^>]*>", "", frag.strip())
            frag = re.sub(r"</div>$", "", frag)
            body.append(f'<section class="pdf-page" data-page="{i + 1}">{frag}</section>')
    finally:
        doc.close()
    html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>{Path(src).stem}</title>
<style>
body{{margin:0;background:#f0f2f5;font-family:"Microsoft YaHei","SimSun",sans-serif;color:#1f2329}}
.pdf-page{{background:#fff;max-width:820px;margin:24px auto;padding:48px 56px;box-shadow:0 2px 12px rgba(0,0,0,.12);min-height:600px;line-height:1.75}}
.pdf-page p{{margin:.5em 0}}
</style></head><body>
{''.join(body)}
</body></html>"""
    out.write_text(html, encoding="utf-8")
    return [out]


def pdf_to_md(src, target, out, opts):
    """PDF -> Markdown：按字号识别标题、保留列表与表格结构。"""
    pymupdf = _pymupdf()
    out = Path(out)
    doc = pymupdf.open(str(src))
    lines_out = []
    try:
        for pi, page in enumerate(doc):
            tables = []
            try:
                tf = page.find_tables()
                for t in tf.tables:
                    rows = [[re.sub(r"\s+", " ", (c or "")).replace("|", "\\|").strip() for c in r] for r in t.extract()]
                    rows = [r for r in rows if any(x for x in r)]
                    if rows:
                        tables.append((pymupdf.Rect(t.bbox), rows))
            except Exception:
                pass
            d = page.get_text("dict")
            blocks = []
            for b in d.get("blocks", []):
                if b.get("type") != 0:
                    continue
                bbox = pymupdf.Rect(b["bbox"])
                spans = [sp for ln in b.get("lines", []) for sp in ln.get("spans", []) if sp.get("text", "").strip()]
                if not spans:
                    continue
                text = "".join(sp["text"] for sp in spans).strip()
                if not text:
                    continue
                size = max(sp["size"] for sp in spans)
                bold = all(("bold" in sp.get("font", "").lower() or (sp.get("flags", 0) & 16)) for sp in spans)
                blocks.append({"bbox": bbox, "text": text, "size": size, "bold": bold})
            if not blocks and not tables:
                continue

            from collections import Counter

            cnt = Counter()
            for b in blocks:
                cnt[round(b["size"], 1)] += len(b["text"])
            body = cnt.most_common(1)[0][0] if cnt else 11.0

            def in_table(bb):
                c = pymupdf.Point((bb.x0 + bb.x1) / 2, (bb.y0 + bb.y1) / 2)
                return any(c in tb[0] for tb in tables)

            items = [(b["bbox"].y0, "text", b) for b in blocks if not in_table(b["bbox"])]
            items += [(bb.y0, "table", rows) for bb, rows in tables]
            items.sort(key=lambda x: x[0])

            if pi > 0:
                lines_out.append("\n---\n")
            for _, kind, payload in items:
                if kind == "table":
                    rows = payload
                    ncol = max(len(r) for r in rows)
                    rows = [r + [""] * (ncol - len(r)) for r in rows]
                    lines_out.append("| " + " | ".join(rows[0]) + " |")
                    lines_out.append("| " + " | ".join(["---"] * ncol) + " |")
                    for r in rows[1:]:
                        lines_out.append("| " + " | ".join(r) + " |")
                    lines_out.append("")
                else:
                    b = payload
                    t = re.sub(r"\s+", " ", b["text"]).strip()
                    ratio = (b["size"] / body) if body else 1.0
                    if re.match(r"^[•·●○◦▪■◆▶►✓✔\-–—]\s*", t) and ratio < 1.3:
                        t = re.sub(r"^[•·●○◦▪■◆▶►✓✔\-–—]\s*", "", t)
                        lines_out.append(f"- {t}")
                    elif ratio >= 1.75:
                        lines_out.append(f"# {t}")
                    elif ratio >= 1.32:
                        lines_out.append(f"## {t}")
                    elif ratio >= 1.12:
                        lines_out.append(f"### {t}")
                    elif b["bold"] and len(t) < 40 and not t.endswith(("。", "，", ".", ",", "；", ";")):
                        lines_out.append(f"**{t}**")
                    else:
                        lines_out.append(t)
                    lines_out.append("")
    finally:
        doc.close()
    text = re.sub(r"\n{3,}", "\n\n", "\n".join(lines_out)).strip() + "\n"
    out.write_text(text, encoding="utf-8")
    return [out]


def _pdf_tool_to(tool_id, src, out, opts):
    """调用 pdftools 中的一个工具完成「PDF → 其它格式」转换。"""
    import pdftools

    tmp = Path(tempfile.mkdtemp(prefix="fc_pdf_", dir=str(WORK_DIR / "tmp") if (WORK_DIR / "tmp").exists() else None))
    try:
        res = pdftools.run(tool_id, [src], opts or {}, tmp)
        first = Path(res["outputs"][0])
        out = Path(out)
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(first), str(out))
        return [out]
    except pdftools.ToolError as e:
        raise ConvertError(str(e))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def pdf_to_ppt(src, target, out, opts):
    return _pdf_tool_to("to_ppt", src, out, opts)


def pdf_to_excel(src, target, out, opts):
    return _pdf_tool_to("to_excel", src, out, opts)


def pdf_to_epub(src, target, out, opts):
    return _pdf_tool_to("to_epub", src, out, opts)


# --------------------------------------------------------------------------
# 6. 文本 / Markdown / HTML
# --------------------------------------------------------------------------

_MD_CSS = """
body{margin:0;background:#eef0f4;font-family:"Segoe UI","Microsoft YaHei","PingFang SC",sans-serif;color:#24292f}
.page{max-width:860px;margin:32px auto;background:#fff;padding:56px 68px;border-radius:6px;box-shadow:0 2px 16px rgba(0,0,0,.10);line-height:1.8;font-size:15.5px}
h1,h2,h3,h4{line-height:1.35;margin:1.4em 0 .6em;font-weight:700}
h1{font-size:2em;border-bottom:1px solid #e5e7eb;padding-bottom:.3em}
h2{font-size:1.5em;border-bottom:1px solid #eef0f3;padding-bottom:.25em}
h3{font-size:1.2em}
p{margin:.7em 0}
a{color:#2563eb;text-decoration:none}
code{background:#f3f4f6;padding:.15em .4em;border-radius:4px;font-family:Consolas,"Courier New",monospace;font-size:90%}
pre{background:#f6f8fa;padding:14px 16px;border-radius:8px;overflow:auto}
pre code{background:none;padding:0}
table{border-collapse:collapse;margin:1em 0;width:100%}
th,td{border:1px solid #d0d7de;padding:8px 12px;text-align:left}
th{background:#f3f4f6;font-weight:600}
blockquote{margin:1em 0;padding:.4em 1em;border-left:4px solid #d0d7de;color:#57606a;background:#f9fafb}
img{max-width:100%}
hr{border:none;border-top:1px solid #e5e7eb;margin:1.6em 0}
"""


def _read_text(path) -> str:
    data = Path(path).read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
        try:
            return data.decode(enc)
        except Exception:
            continue
    return data.decode("utf-8", errors="replace")


def _embed_md_images(md_text: str, base_dir: Path) -> str:
    """把 Markdown 中的本地相对图片内嵌为 base64，避免经过 Word/HTML 中转时丢图。"""
    import base64
    import mimetypes
    from urllib.parse import unquote

    def repl(m):
        alt, src = m.group(1), m.group(2)
        if re.match(r"^(https?:|data:|//|file:)", src, re.I):
            return m.group(0)
        p = (base_dir / unquote(src).lstrip("/")).resolve()
        try:
            if not p.is_file():
                return m.group(0)
            data = p.read_bytes()
            mime = mimetypes.guess_type(str(p))[0] or "image/png"
            return f"![{alt}](data:{mime};base64,{base64.b64encode(data).decode()})"
        except Exception:
            return m.group(0)

    return re.sub(r"!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)", repl, md_text)


def md_to_html(src, target, out, opts):
    try:
        import markdown
    except Exception as e:
        raise ConvertError(f"缺少 markdown 组件：{e}")
    text = _embed_md_images(_read_text(src), Path(src).parent)
    html_body = markdown.markdown(
        text,
        extensions=["tables", "fenced_code", "codehilite", "toc", "sane_lists", "nl2br"],
        output_format="html5",
    )
    title = Path(src).stem
    html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title><style>{_MD_CSS}</style></head>
<body><article class="page">{html_body}</article></body></html>"""
    Path(out).write_text(html, encoding="utf-8")
    return [out]


def txt_to_html(src, target, out, opts):
    text = _read_text(src)
    esc = (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
    paras = "".join(f"<p>{line}</p>\n" for line in esc.splitlines())
    title = Path(src).stem
    html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>{title}</title>
<style>{_MD_CSS}</style></head>
<body><article class="page">{paras}</article></body></html>"""
    Path(out).write_text(html, encoding="utf-8")
    return [out]


def txt_to_docx(src, target, out, opts):
    from docx import Document
    from docx.shared import Pt

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Microsoft YaHei"
    style.font.size = Pt(11)
    # 设置东亚字体
    try:
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.get_or_add_rFonts()
        from docx.oxml.ns import qn

        rfonts.set(qn("w:eastAsia"), "微软雅黑")
    except Exception:
        pass
    for line in _read_text(src).splitlines():
        doc.add_paragraph(line)
    doc.save(str(out))
    return [out]


def docx_to_md(src, target, out, opts):
    """不依赖 pandoc 的 docx -> Markdown（标题 / 加粗斜体 / 列表 / 表格 / 图片占位）。"""
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(src))
    lines = []
    img_no = [0]
    out_p = Path(out)

    def iter_block_items(parent):
        body = parent.element.body
        for child in body.iterchildren():
            if child.tag == qn("w:p"):
                yield Paragraph(child, parent)
            elif child.tag == qn("w:tbl"):
                yield Table(child, parent)

    def esc(s):
        return s.replace("|", "\\|").replace("\n", " ")

    def runs_md(par):
        buf = []
        for r in par.runs:
            t = r.text
            if not t:
                continue
            if r.bold and r.italic:
                t = f"***{t}***"
            elif r.bold:
                t = f"**{t}**"
            elif r.italic:
                t = f"*{t}*"
            buf.append(t)
        txt = "".join(buf)
        # 超链接
        for h in par.hyperlinks:
            if h.text and h.text not in txt:
                txt += f"[{h.text}]({h.url})"
        return txt

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            text = runs_md(block).strip()
            if text:
                style = (block.style.name or "").lower()
                m = re.match(r"(heading|标题)\s*(\d+)", style)
                if m:
                    lvl = min(int(m.group(2)), 6)
                    lines.append("#" * lvl + " " + text)
                elif "title" in style or style == "标题":
                    lines.append("# " + text)
                elif "list" in style or "列表" in style:
                    indent = "  " * max(0, (block.paragraph_format.left_indent or 0) // 400000)
                    if "number" in style:
                        lines.append(f"{indent}1. {text}")
                    else:
                        lines.append(f"{indent}- {text}")
                else:
                    lines.append(text)
                lines.append("")
            # 图片（独立一行或混排在段落中）
            for blip in block._p.findall(".//" + qn("a:blip")):
                rid = blip.get(qn("r:embed"))
                if rid:
                    try:
                        img_part = doc.part.related_parts[rid]
                        ext = Path(str(img_part.partname)).suffix or ".png"
                        img_no[0] += 1
                        img_name = f"{out_p.stem}_image{img_no[0]}{ext}"
                        img_path = out_p.with_name(img_name)
                        img_path.write_bytes(img_part.blob)
                        lines.append(f"![图片]({img_name})")
                        lines.append("")
                    except Exception:
                        pass
        else:  # table
            rows = block.rows
            if not rows:
                continue
            data = [[esc(c.text.strip()) for c in r.cells] for r in rows]
            ncol = max(len(r) for r in data)
            data = [r + [""] * (ncol - len(r)) for r in data]
            lines.append("| " + " | ".join(data[0]) + " |")
            lines.append("| " + " | ".join(["---"] * ncol) + " |")
            for r in data[1:]:
                lines.append("| " + " | ".join(r) + " |")
            lines.append("")
    text = "\n".join(lines)
    text = re.sub(r"\n{3,}", "\n\n", text).strip() + "\n"
    Path(out).write_text(text, encoding="utf-8")
    return [out]


def pandoc_convert(src, target, out, opts):
    """调用 pandoc 完成格式互转（docx/md/html/epub/rst/tex/odt...）。"""
    if not caps()["pandoc"]:
        raise ConvertError("未安装 pandoc 组件")
    import pypandoc

    target = canon(target)
    fmt = {
        "md": "gfm",
        "txt": "plain",
        "html": "html",
        "docx": "docx",
        "epub": "epub",
        "rst": "rst",
        "tex": "latex",
        "odt": "odt",
    }.get(target, target)
    args = []
    if fmt == "html":
        args += ["--standalone", "--embed-resources", "--metadata", "title=document", "--wrap=none"]
    if fmt == "gfm":
        args += ["--wrap=none"]
    pypandoc.convert_file(str(src), fmt, outputfile=str(out), extra_args=args)
    if not Path(out).exists():
        raise ConvertError("pandoc 未生成输出文件")
    return [out]


# --------------------------------------------------------------------------
# 7. 表格
# --------------------------------------------------------------------------

def _detect_encoding(data: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            data.decode(enc)
            return enc
        except Exception:
            continue
    return "utf-8"


def _coerce(val):
    v = val.strip()
    if v == "":
        return None
    if re.fullmatch(r"[+-]?\d+", v):
        try:
            return int(v)
        except Exception:
            return v
    if re.fullmatch(r"[+-]?(\d+\.\d*|\.\d+)([eE][+-]?\d+)?", v):
        try:
            return float(v)
        except Exception:
            return v
    return val


def table_to_xlsx(src, target, out, opts):
    """CSV / TSV -> XLSX（自动识别编码、数字类型，按内容设定列宽）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    p = Path(src)
    data = p.read_bytes()
    enc = _detect_encoding(data)
    text = data.decode(enc, errors="replace")
    delim = "\t" if p.suffix.lower() == ".tsv" else ","
    rows = list(csv.reader(text.splitlines(), delimiter=delim))
    wb = Workbook()
    ws = wb.active
    ws.title = p.stem[:31] or "Sheet1"
    widths = {}
    for ri, row in enumerate(rows, start=1):
        for ci, val in enumerate(row, start=1):
            v = _coerce(val)
            cell = ws.cell(row=ri, column=ci, value=v)
            if ri == 1:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="2F5597")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            s = str(val)
            # 中文按 2 个字符宽度估算
            w = sum(2 if ord(ch) > 127 else 1 for ch in s)
            widths[ci] = max(widths.get(ci, 8), min(w + 2, 60))
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A2"
    wb.save(str(out))
    return [out]


def xlsx_to_csv(src, target, out, opts, delim=","):
    """XLSX -> CSV / TSV。单工作表输出一个文件，多工作表则逐表输出。"""
    from openpyxl import load_workbook

    out = Path(out)
    wb = load_workbook(str(src), read_only=True, data_only=True)
    try:
        sheets = wb.worksheets
        outs = []
        for idx, ws in enumerate(sheets):
            if len(sheets) == 1:
                p = out
            else:
                safe = re.sub(r'[\\/:*?"<>|]', "_", ws.title)
                p = out.with_name(f"{out.stem}_{safe}{out.suffix}")
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=delim)
                for row in ws.iter_rows(values_only=True):
                    w.writerow(["" if v is None else v for v in row])
            outs.append(p)
        return outs
    finally:
        wb.close()


def xlsx_to_html(src, target, out, opts):
    """XLSX -> 独立 HTML 表格（保留合并单元格、加粗、填充色）。"""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    out = Path(out)
    wb = load_workbook(str(src), data_only=True)
    parts = []
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows())
            if not rows:
                continue
            merged = {}
            for mr in ws.merged_cells.ranges:
                merged[(mr.min_row, mr.min_col)] = (mr.max_row - mr.min_row + 1, mr.max_col - mr.min_col + 1)
            skip = set()
            for mr in ws.merged_cells.ranges:
                for r in range(mr.min_row, mr.max_row + 1):
                    for c in range(mr.min_col, mr.max_col + 1):
                        if (r, c) != (mr.min_row, mr.min_col):
                            skip.add((r, c))
            trs = []
            for row in rows:
                tds = []
                for cell in row:
                    key = (cell.row, cell.column)
                    if key in skip:
                        continue
                    val = "" if cell.value is None else str(cell.value)
                    esc = val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>")
                    attrs = ""
                    if key in merged:
                        rs, cs = merged[key]
                        if rs > 1:
                            attrs += f' rowspan="{rs}"'
                        if cs > 1:
                            attrs += f' colspan="{cs}"'
                    style = []
                    if cell.font and cell.font.bold:
                        style.append("font-weight:700")
                    if cell.font and cell.font.color and cell.font.color.rgb and isinstance(cell.font.color.rgb, str) and len(cell.font.color.rgb) == 8 and cell.font.color.rgb[:2] != "00":
                        style.append(f"color:#{cell.font.color.rgb[2:]}")
                    if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb and isinstance(cell.fill.fgColor.rgb, str) and len(cell.fill.fgColor.rgb) == 8 and cell.fill.fgColor.rgb not in ("00000000",):
                        style.append(f"background:#{cell.fill.fgColor.rgb[2:]}")
                    if cell.alignment:
                        if cell.alignment.horizontal:
                            style.append(f"text-align:{cell.alignment.horizontal}")
                        if cell.alignment.vertical:
                            style.append(f"vertical-align:{cell.alignment.vertical}")
                    if cell.number_format and cell.number_format not in ("General", "@"):
                        style.append(f"mso-number-format:'{cell.number_format}'")
                    if style:
                        attrs += f' style="{";".join(style)}"'
                    tds.append(f"<td{attrs}>{esc}</td>")
                trs.append("<tr>" + "".join(tds) + "</tr>")
            title = ws.title.replace("&", "&amp;").replace("<", "&lt;")
            parts.append(f'<h2>{title}</h2><div class="tbl-wrap"><table>{"".join(trs)}</table></div>')
        html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>{Path(src).stem}</title>
<style>
body{{margin:0;padding:28px 32px;font-family:"Microsoft YaHei","Segoe UI",sans-serif;background:#f5f6f8;color:#1f2329}}
h2{{font-size:16px;margin:22px 0 10px;color:#2f5597}}
.tbl-wrap{{overflow:auto;background:#fff;border-radius:8px;box-shadow:0 1px 6px rgba(0,0,0,.08);padding:4px}}
table{{border-collapse:collapse;font-size:13.5px}}
td{{border:1px solid #d9dde3;padding:5px 10px;white-space:nowrap}}
tr:first-child td{{background:#2f5597;color:#fff;font-weight:600;text-align:center}}
</style></head><body>
{''.join(parts)}
</body></html>"""
        out.write_text(html, encoding="utf-8")
    finally:
        wb.close()
    return [out]


def csv_tsv_convert(src, target, out, opts):
    data = Path(src).read_bytes()
    text = data.decode(_detect_encoding(data), errors="replace")
    src_d = "\t" if Path(src).suffix.lower() == ".tsv" else ","
    dst_d = "\t" if target in ("tsv",) else ","
    rows = list(csv.reader(text.splitlines(), delimiter=src_d))
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f, delimiter=dst_d).writerows(rows)
    return [out]


# --------------------------------------------------------------------------
# 8. 图片（Pillow + PyMuPDF）
# --------------------------------------------------------------------------

def _pillow():
    try:
        from PIL import Image, ImageOps, ImageSequence

        return Image, ImageOps, ImageSequence
    except Exception as e:
        raise ConvertError(f"缺少 Pillow 组件：{e}")


def _flatten(im):
    """把带透明通道的图压到白底上，便于保存为 JPG/BMP 等不支持透明的格式。"""
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = _pillow()[0].new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        return bg
    if im.mode not in ("RGB", "L"):
        return im.convert("RGB")
    return im


def image_convert(src, target, out, opts):
    Image, ImageOps, ImageSequence = _pillow()
    target = canon(target)
    if target == "jpeg":
        target = "jpg"
    out = Path(out)
    q = quality_value(opts)
    im = Image.open(str(src))
    try:
        n_frames = getattr(im, "n_frames", 1)
        animated = bool(getattr(im, "is_animated", False)) and n_frames > 1
        if animated and target in ("gif", "webp", "png"):
            frames = []
            durations = []
            for fr in ImageSequence.Iterator(im):
                durations.append(fr.info.get("duration", 100))
                frames.append(fr.convert("RGBA") if target == "webp" else fr.convert("P", palette=Image.ADAPTIVE) if target == "gif" else fr.convert("RGBA"))
            if target == "gif":
                frames[0].save(str(out), save_all=True, append_images=frames[1:], duration=durations, loop=0, optimize=True)
            elif target == "webp":
                frames[0].save(str(out), save_all=True, append_images=frames[1:], duration=durations, loop=0, quality=q)
            else:
                frames[0].save(str(out), save_all=True, append_images=frames[1:], duration=durations, loop=0)
            return [out]

        # 静态图：根据 EXIF 方向摆正
        try:
            im = ImageOps.exif_transpose(im)
        except Exception:
            pass

        if target == "jpg":
            _flatten(im).save(str(out), "JPEG", quality=q, optimize=True, progressive=True)
        elif target == "png":
            im.save(str(out), "PNG", optimize=True)
        elif target == "webp":
            im.save(str(out), "WEBP", quality=q, method=4)
        elif target == "bmp":
            _flatten(im).save(str(out), "BMP")
        elif target == "gif":
            im.convert("P", palette=Image.ADAPTIVE, colors=256).save(str(out), "GIF", optimize=True)
        elif target in ("tiff", "tif"):
            im.save(str(out), "TIFF", compression="tiff_lzw")
        elif target == "ico":
            ico = im.convert("RGBA")
            ico.save(str(out), "ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
        elif target == "avif":
            try:
                im.save(str(out), "AVIF", quality=q)
            except Exception as e:
                raise ConvertError(f"当前图片库不支持导出 AVIF：{e}")
        elif target == "ppm":
            _flatten(im).save(str(out), "PPM")
        elif target == "tga":
            im.save(str(out), "TGA")
        else:
            raise ConvertError(f"不支持的图片目标格式：{target}")
    finally:
        try:
            im.close()
        except Exception:
            pass
    return [out]


def image_to_pdf(src, target, out, opts):
    """图片 -> PDF：页面尺寸按图片 DPI 计算，原位保留清晰度。"""
    out = Path(out)
    pymupdf = _pymupdf()
    try:
        d = pymupdf.open(str(src))
        try:
            pdfbytes = d.convert_to_pdf()
        finally:
            d.close()
        out.write_bytes(pdfbytes)
        return [out]
    except Exception:
        pass
    Image, ImageOps, _ = _pillow()
    im = Image.open(str(src))
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA"):
        rgb = _flatten(im)
    else:
        rgb = im.convert("RGB")
    rgb.save(str(out), "PDF", resolution=float(im.info.get("dpi", (96, 96))[0] or 96))
    return [out]


# --------------------------------------------------------------------------
# 9. 音视频（ffmpeg）
# --------------------------------------------------------------------------

def ffmpeg_convert(src, target, out, opts):
    exe = caps()["ffmpeg"]
    if not exe:
        raise ConvertError("未找到 ffmpeg 组件，无法转换音视频")
    target = canon(target)
    out = Path(out)
    abr = audio_bitrate(opts)
    crf = video_crf(opts)
    q = quality_rank(opts)

    AUDIO = {
        "mp3": ["-c:a", "libmp3lame", "-b:a", abr],
        "wav": ["-c:a", "pcm_s16le"],
        "flac": ["-c:a", "flac", "-compression_level", "5"],
        "aac": ["-c:a", "aac", "-b:a", abr],
        "m4a": ["-c:a", "aac", "-b:a", abr],
        "ogg": ["-c:a", "libvorbis", "-q:a", {"high": "7", "medium": "5", "low": "3"}[q]],
        "opus": ["-c:a", "libopus", "-b:a", {"high": "192k", "medium": "128k", "low": "96k"}[q]],
        "wma": ["-c:a", "wmav2", "-b:a", abr],
        "aiff": ["-c:a", "pcm_s16be"],
        "mp3": ["-c:a", "libmp3lame", "-b:a", abr],
        "ape": None,
    }
    VIDEO = {
        "mp4": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", abr, "-movflags", "+faststart"],
        "m4v": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", abr, "-movflags", "+faststart"],
        "mov": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", abr, "-movflags", "+faststart"],
        "mkv": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-c:a", "aac", "-b:a", abr],
        "webm": ["-c:v", "libvpx-vp9", "-crf", str(int(crf) + 8), "-b:v", "0", "-row-mt", "1", "-c:a", "libopus", "-b:a", "128k"],
        "avi": ["-c:v", "mpeg4", "-q:v", "4", "-c:a", "libmp3lame", "-b:a", "192k"],
        "flv": ["-c:v", "libx264", "-preset", "fast", "-crf", crf, "-c:a", "aac", "-b:a", "128k", "-ar", "44100"],
        "wmv": ["-c:v", "wmv2", "-q:v", "4", "-c:a", "wmav2", "-b:a", "192k"],
        "mpg": ["-c:v", "mpeg2video", "-q:v", "4", "-c:a", "mp2", "-b:a", "192k"],
        "mpeg": ["-c:v", "mpeg2video", "-q:v", "4", "-c:a", "mp2", "-b:a", "192k"],
        "ts": ["-c:v", "libx264", "-preset", "fast", "-crf", crf, "-c:a", "aac", "-b:a", "128k"],
        "3gp": ["-c:v", "libx264", "-preset", "fast", "-crf", "30", "-s", "352x288", "-c:a", "aac", "-b:a", "96k", "-ar", "44100"],
    }

    base = [exe, "-hide_banner", "-loglevel", "error", "-y", "-i", str(src)]
    if target == "gif":
        vf = "fps=12,scale=480:-1:flags=lanczos,split[s0][s1];[s0]palettegen=max_colors=256[p];[s1][p]paletteuse=dither=bayer"
        cmd = base + ["-vf", vf, "-loop", "0", str(out)]
    elif target in AUDIO:
        args = AUDIO[target]
        if args is None:
            raise ConvertError(f"暂不支持导出 {target}")
        cmd = base + ["-vn"] + args + [str(out)]
    elif target in VIDEO:
        cmd = base + VIDEO[target] + [str(out)]
    else:
        raise ConvertError(f"不支持的目标格式：{target}")

    try:
        r = subprocess.run(cmd, capture_output=True, timeout=3600)
    except subprocess.TimeoutExpired:
        raise ConvertError("音视频转换超时（超过 60 分钟）")
    if r.returncode != 0 or not out.exists() or out.stat().st_size == 0:
        err = (r.stderr or b"").decode("utf-8", errors="replace").strip().splitlines()
        msg = err[-1] if err else "未知错误"
        raise ConvertError(f"ffmpeg 转换失败：{msg[:200]}")
    return [out]


# --------------------------------------------------------------------------
# 10. 转换图（边）与路径搜索
# --------------------------------------------------------------------------
# 每条边：src 扩展名集合 -> dst 扩展名，fn 为处理函数名，fid 为排版保真度(3 高/2 中/1 低)
# 说明：文档类尽量走原生引擎；多步转换由路径搜索自动拼接。

def _edges():
    c = caps()
    E = []

    def add(srcs, dsts, fn, fid=3, note=""):
        for s in srcs:
            for d in dsts:
                E.append({"src": s, "dst": d, "fn": fn, "fid": fid, "note": note})

    # ---------- Word 文档 ----------
    word_src = ["docx", "doc", "docm", "rtf"]
    add(word_src, ["pdf"], "word_convert", 3, "本机 Word 原生导出，分页/字体/表格原样保留")
    add(word_src, ["docx", "doc", "rtf"], "word_convert", 3, "本机 Word 原生另存")
    add(word_src, ["html"], "word_convert", 2, "Word 另存为筛选过的网页")
    add(word_src, ["txt"], "word_convert", 3, "Word 导出 Unicode 纯文本")
    add(["docx"], ["md"], "docx_to_md", 2, "标题/加粗/列表/表格转为 Markdown 语法")
    if c["pandoc"]:
        add(["docx"], ["md"], "pandoc_convert", 2, "pandoc 转换（保留图片与表格）")
        add(["docx"], ["epub", "rst", "tex", "odt"], "pandoc_convert", 2, "pandoc 转换")
        add(["doc", "rtf"], ["epub", "odt", "rst", "tex"], "pandoc_convert", 1, "先转 docx 再经 pandoc")

    # ---------- 文本 / 网页 / 电子书 ----------
    add(["md"], ["html"], "md_to_html", 3, "Markdown 渲染为带样式网页")
    add(["txt"], ["html"], "txt_to_html", 3, "纯文本排版为网页")
    add(["txt"], ["docx"], "txt_to_docx", 3, "按行生成 Word 段落")
    add(["html"], ["pdf"], "word_convert", 2, "Word 打开网页后导出 PDF")
    add(["html"], ["docx"], "word_convert", 2, "Word 打开网页后另存 Word")
    if c["pandoc"]:
        add(["md"], ["docx"], "pandoc_convert", 1, "pandoc 将 Markdown 转为 Word（样式较朴素）")
        add(["md"], ["epub", "rst", "tex", "odt"], "pandoc_convert", 2, "pandoc 转换")
        add(["html"], ["md", "txt", "docx", "epub", "rst", "odt"], "pandoc_convert", 2, "pandoc 转换")
        add(["rst", "tex", "epub"], ["docx", "html", "md", "txt", "epub", "rst", "odt"], "pandoc_convert", 2, "pandoc 转换")
        add(["txt"], ["docx", "md", "epub", "rst", "odt"], "pandoc_convert", 2, "pandoc 转换")

    # ---------- 表格 ----------
    add(["xlsx", "xls", "xlsm"], ["pdf"], "excel_convert", 3, "Excel 原生导出，打印区域/列宽/格式保留")
    add(["xlsx", "xls", "xlsm"], ["xlsx", "xls"], "excel_convert", 3, "Excel 原生另存")
    add(["xlsx", "xls", "xlsm"], ["csv"], "xlsx_to_csv", 2, "按工作表导出为 CSV")
    add(["xlsx", "xls", "xlsm"], ["html"], "xlsx_to_html", 2, "还原表格样式为网页表格")
    add(["csv", "tsv"], ["xlsx"], "table_to_xlsx", 3, "CSV 写入 Excel（自动识别数字/编码/列宽）")
    add(["csv", "tsv"], ["csv", "tsv"], "csv_tsv_convert", 3, "分隔符互换")
    if c["pandoc"]:
        add(["csv"], ["html", "md"], "pandoc_convert", 1, "pandoc 转换")

    # ---------- 演示文稿 ----------
    add(["pptx", "ppt"], ["pdf"], "ppt_convert", 3, "PowerPoint 原生导出，版式/动画页完全保留")
    add(["pptx", "ppt"], ["pptx", "ppt"], "ppt_convert", 3, "PowerPoint 原生另存")

    # ---------- PDF ----------
    add(["pdf"], ["docx"], "pdf_to_docx", 2, "按版面重建可编辑 Word（复杂排版可能有偏差）")
    add(["pdf"], ["png", "jpg", "webp", "tiff", "bmp", "gif", "ppm", "tga"], "pdf_render", 3, "按指定 DPI 逐页渲染，版面完全一致")
    add(["pdf"], ["svg"], "pdf_to_svg", 3, "逐页导出矢量图")
    add(["pdf"], ["txt"], "pdf_to_txt", 3, "提取页面文字")
    add(["pdf"], ["html"], "pdf_to_html", 1, "提取文字结构（非像素级还原）")
    add(["pdf"], ["md"], "pdf_to_md", 2, "提取文字与表格结构为 Markdown")
    add(["pdf"], ["pptx"], "pdf_to_ppt", 2, "每页生成一张幻灯片：文字可编辑、图片按原位插入")
    add(["pdf"], ["xlsx"], "pdf_to_excel", 2, "识别表格线与文字行列，还原为可编辑表格")
    add(["pdf"], ["epub"], "pdf_to_epub", 2, "提取目录与段落，生成带目录的 EPUB 电子书")

    # ---------- 图片 ----------
    img_all = ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "avif", "ppm", "tga"]
    for s in img_all:
        for d in img_all:
            if _CANON.get(s, s) == _CANON.get(d, d):
                continue
            fid = 2 if d in ("gif", "bmp") and s not in ("gif",) else 3
            add([s], [d], "image_convert", fid, "Pillow 无损/高质量重编码")
    add(img_all, ["pdf"], "image_to_pdf", 3, "按原图尺寸与 DPI 嵌入 PDF")

    # ---------- 音频 / 视频 ----------
    if c["ffmpeg"]:
        audio = ["mp3", "wav", "flac", "aac", "m4a", "ogg", "opus", "wma", "aiff", "amr", "ape"]
        video = ["mp4", "mkv", "mov", "avi", "webm", "flv", "wmv", "m4v", "mpg", "mpeg", "ts", "3gp"]
        for s in audio:
            for d in audio:
                if s == d:
                    continue
                add([s], [d], "ffmpeg_convert", 3, "ffmpeg 转码")
        for s in video:
            for d in video:
                if s != d:
                    add([s], [d], "ffmpeg_convert", 3, "ffmpeg 视频转码")
            add([s], audio, "ffmpeg_convert", 3, "从视频中提取音轨并转码")
            add([s], ["gif"], "ffmpeg_convert", 2, "截取整段视频生成 GIF 动图")
    return E


def _build_graph():
    """返回 adj: src_ext -> {dst_ext: edge}，同一对格式只保留保真度最高的一条。"""
    adj = {}
    for e in _edges():
        s, d = canon(e["src"]), canon(e["dst"])
        if s == d:
            continue
        bucket = adj.setdefault(s, {})
        old = bucket.get(d)
        if old is None or e["fid"] > old["fid"]:
            bucket[d] = e
    return adj


# 允许中转的“枢纽格式”（最多两步，避免混乱链路）
HUBS = {"pdf", "docx", "html", "xlsx"}

# 每类源文件允许转换到的目标格式（白名单，防止出现 mp4→pdf 之类的怪链路）
ALLOWED = {
    "word": {"docx", "doc", "docm", "rtf", "md", "html", "txt", "epub", "rst", "tex", "odt", "pdf",
             "png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "avif", "svg", "ppm", "tga"},
    "text": {"md", "html", "txt", "epub", "rst", "tex", "odt", "docx", "doc", "rtf", "pdf"},
    "pdf": {"docx", "doc", "pptx", "xlsx", "epub", "png", "jpg", "webp", "bmp", "tiff", "gif", "ppm", "tga", "svg", "txt", "html", "md"},
    "sheet": {"xlsx", "xls", "csv", "tsv", "pdf", "html", "png", "jpg"},
    "slide": {"pptx", "ppt", "pdf", "png", "jpg", "webp", "bmp", "tiff", "gif", "txt", "md", "html"},
    "image": {"png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "avif", "ppm", "tga", "pdf"},
    "audio": {"mp3", "wav", "flac", "aac", "m4a", "ogg", "opus", "wma", "aiff"},
    "video": {"mp4", "mkv", "mov", "avi", "webm", "flv", "wmv", "m4v", "mpg", "mpeg", "ts", "3gp",
              "gif", "mp3", "wav", "flac", "aac", "m4a", "ogg", "opus", "wma", "aiff"},
}


def _allowed_targets(src_ext):
    fam = FAMILY_OF.get(src_ext)
    if fam not in ALLOWED:
        return set()
    allow = set(ALLOWED[fam]) - {src_ext}
    # 去掉运行时不可用的目标（如 pandoc/ffmpeg 不可用时相关格式自动隐藏）
    c = caps()
    bad = set()
    if not c["pandoc"]:
        bad |= {"epub", "rst", "tex", "odt"}
    return allow - bad


def _find_route(src_ext, target):
    """返回边列表（1 步直达或经枢纽 2 步），综合保真度优先、步数最少。"""
    if target not in _allowed_targets(src_ext):
        return None
    adj = graph()
    cands = []
    e = adj.get(src_ext, {}).get(target)
    if e:
        cands.append([e])
    for hub in HUBS:
        if hub == target:
            continue
        e1 = adj.get(src_ext, {}).get(hub)
        if not e1:
            continue
        e2 = adj.get(hub, {}).get(target)
        if e2:
            cands.append([e1, e2])
    if not cands:
        return None

    def key(edges):
        return (min(x["fid"] for x in edges), -len(edges), sum(x["fid"] for x in edges))

    return max(cands, key=key)


_GRAPH_CACHE = {}


def graph():
    if "g" not in _GRAPH_CACHE:
        _GRAPH_CACHE["g"] = _build_graph()
    return _GRAPH_CACHE["g"]


def reset_cache():
    global _CAPS
    _CAPS = None
    _GRAPH_CACHE.clear()


def supported_source_exts():
    return sorted(set(_CANON.get(k, k) for k in graph().keys()))


def targets_for(ext: str):
    """列出某扩展名可以转换到的所有目标格式（含保真度与推荐链路）。"""
    ext = canon(ext)
    if ext not in graph():
        return []
    order = {"pdf": 0, "docx": 1, "xlsx": 1, "pptx": 1, "png": 2, "jpg": 2, "webp": 2, "mp3": 2, "mp4": 2, "wav": 2}
    items = []
    for dst in sorted(_allowed_targets(ext)):
        edges = _find_route(ext, dst)
        if not edges:
            continue
        fid = min(e["fid"] for e in edges)
        items.append(
            {
                "ext": dst,
                "label": EXT_LABEL.get(dst, dst.upper()),
                "family": FAMILY_OF.get(dst, "other"),
                "fidelity": fid,
                "route": [ext] + [e["dst"] for e in edges],
                "note": edges[-1]["note"],
                "steps": len(edges),
            }
        )
    items.sort(key=lambda x: (order.get(x["ext"], 5), -x["fidelity"], x["ext"]))
    return items


# --------------------------------------------------------------------------
# 11. 转换主流程
# --------------------------------------------------------------------------

# --------------------------------------------------------------------------
# 10.5 转换结果自检（保真校验）
# --------------------------------------------------------------------------
# 转换完成后自动核对：页数 / 文字是否完整 / 图片是否保留 / 字体是否嵌入。
# 只做报告，不改变转换结果；校验不通过时如实告知用户，不假装成功。

_FONT_ZH = {
    "FangSong": "仿宋", "SimFang": "仿宋", "STFangsong": "华文仿宋",
    "SimSun": "宋体", "NSimSun": "新宋体", "STSong": "华文宋体", "Songti": "宋体",
    "SimHei": "黑体", "STHeiti": "华文黑体", "Heiti": "黑体",
    "KaiTi": "楷体", "STKaiti": "华文楷体", "Kaiti": "楷体",
    "MicrosoftYaHei": "微软雅黑", "MicrosoftYaHeiUI": "微软雅黑 UI", "YaHei": "微软雅黑",
    "DengXian": "等线", "DengXianLight": "等线 Light",
    "TimesNewRomanPSMT": "Times New Roman", "TimesNewRoman": "Times New Roman",
    "ArialMT": "Arial", "Arial": "Arial", "Calibri": "Calibri", "CalibriLight": "Calibri Light",
    "Cambria": "Cambria", "Symbol": "Symbol", "Wingdings": "Wingdings",
}

_WS_RE = re.compile(r"[\s\u3000\u00a0]+")


def _fmt_font_name(raw: str) -> str:
    name = (raw or "").split("+")[-1]
    key = name.split("-")[0]
    return _FONT_ZH.get(key, name)


def _verify_src_text(src: Path, ext: str):
    """尽力提取源文件正文（用于与 PDF 文字层比对）。失败返回 None。"""
    try:
        if ext == "docx":
            import html as _html
            import zipfile

            with zipfile.ZipFile(src) as z:
                xml = z.read("word/document.xml").decode("utf-8", "ignore")
            parts = re.findall(r"<w:t(?:\s[^>]*)?>([^<]*)</w:t>", xml)
            return _html.unescape("".join(parts))
        if ext in ("txt", "md", "html", "htm", "rst", "tex", "csv", "tsv"):
            raw = _read_text(src)
            if ext in ("html", "htm"):
                raw = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", raw)
                raw = re.sub(r"(?s)<[^>]+>", " ", raw)
            elif ext == "md":
                raw = re.sub(r"[`*_#>\!\-\|\[\]\(\)]+", " ", raw)
            return raw
        if ext in ("xlsx", "xlsm"):
            from openpyxl import load_workbook

            wb = load_workbook(str(src), read_only=True, data_only=True)
            try:
                out = []
                for ws in wb.worksheets:
                    for row in ws.iter_rows(values_only=True):
                        for v in row:
                            if v is not None:
                                out.append(str(v))
                return "".join(out)
            finally:
                wb.close()
        if ext == "pptx":
            from pptx import Presentation

            prs = Presentation(str(src))
            out = []
            for slide in prs.slides:
                for shp in slide.shapes:
                    if getattr(shp, "has_text_frame", False):
                        out.append(shp.text_frame.text)
            return "".join(out)
    except Exception:
        return None
    return None


def _verify_src_images(src: Path, ext: str):
    """统计源文件中实际引用的图片数量（用于与 PDF 内图片数量核对）。"""
    try:
        if ext == "docx":
            import zipfile

            with zipfile.ZipFile(src) as z:
                xml = z.read("word/document.xml").decode("utf-8", "ignore")
                try:
                    rels = z.read("word/_rels/document.xml.rels").decode("utf-8", "ignore")
                except KeyError:
                    rels = ""
            img_ids = set()
            for m in re.finditer(r"<Relationship\b[^>]*>", rels):
                tag = m.group(0)
                rid = re.search(r'Id="([^"]+)"', tag)
                tgt = re.search(r'Target="([^"]+)"', tag)
                if rid and tgt and "image" in tag.lower():
                    img_ids.add(rid.group(1))
            rids = set(re.findall(r'r:embed="([^"]+)"', xml))
            if img_ids:
                return len(rids & img_ids)
            return len(rids)
        if ext == "pptx":
            import zipfile

            with zipfile.ZipFile(src) as z:
                return len({n for n in z.namelist() if n.startswith("ppt/media/")})
        if ext in ("xlsx", "xlsm"):
            import zipfile

            with zipfile.ZipFile(src) as z:
                return len({n for n in z.namelist() if n.startswith("xl/media/")})
    except Exception:
        return None
    return None


_VERIFY_TEXT_EXTS = {"docx", "txt", "md", "html", "htm", "rst", "tex", "csv", "tsv", "xlsx", "xlsm", "pptx"}


def verify_output(src, target, outputs, route=None):
    """对转换为 PDF 的结果做保真自检，返回 {level, ok, pages, summary, checks}；不适用时返回 None。"""
    if not outputs:
        return None
    final_ext = canon(Path(outputs[0]).suffix)
    if final_ext != "pdf":
        return None
    try:
        import pymupdf
    except Exception:
        return None
    src = Path(src)
    src_ext = canon(src.suffix)
    try:
        doc = pymupdf.open(str(outputs[0]))
        pages = doc.page_count
        fonts, font_ok = [], True
        text_parts, img_xrefs = [], set()
        for pg in doc:
            for f in pg.get_fonts(full=True):
                ext_f, ftype, base = (f[1] or ""), (f[2] or ""), (f[3] or f[4] or "?")
                font_name = _fmt_font_name(base)
                if font_name not in fonts:
                    fonts.append(font_name)
                if ext_f.lower() in ("n/a", "", "none") and ftype != "Type3":
                    font_ok = False
            text_parts.append(pg.get_text("text"))
            for im in pg.get_images(full=True):
                img_xrefs.add(im[0])
        doc.close()
    except Exception:
        return None

    checks = []

    def add(k, v, ok=True, level="pass"):
        checks.append({"k": k, "v": v, "ok": bool(ok), "level": level})

    # 1) 页数
    add("页数", f"{pages} 页")

    # 2) 文字完整性
    pdf_text = _WS_RE.sub("", "".join(text_parts))
    if src_ext in _VERIFY_TEXT_EXTS:
        src_text = _verify_src_text(src, src_ext)
        if src_text:
            src_norm = _WS_RE.sub("", src_text)
            if len(src_norm) >= 5:
                from collections import Counter

                cs, cp = Counter(src_norm), Counter(pdf_text)
                hit = sum(min(n, cp.get(ch, 0)) for ch, n in cs.items())
                cov = hit / max(1, len(src_norm))
                if cov >= 0.995:
                    add("文字", f"完整保留（{len(src_norm)} 字）")
                elif cov >= 0.85:
                    add("文字", f"保留 {cov * 100:.0f}%（少量字符差异）", False, "warn")
                else:
                    add("文字", f"仅保留 {cov * 100:.0f}%，可能有内容缺失", False, "fail")

    # 3) 图片
    src_imgs = _verify_src_images(src, src_ext)
    if src_imgs:
        pdf_imgs = len(img_xrefs)
        if pdf_imgs == 0:
            add("图片", f"源文件有 {src_imgs} 张图片，但 PDF 中未找到", False, "fail")
        elif pdf_imgs < src_imgs:
            add("图片", f"{pdf_imgs}/{src_imgs} 张（相同图片可能被合并）", False, "warn")
        else:
            add("图片", f"{pdf_imgs} 张全部保留")

    # 4) 字体嵌入
    shown = "、".join(fonts[:4]) + ("…" if len(fonts) > 4 else "")
    if font_ok:
        add("字体", f"已嵌入（{shown}）" if shown else "已嵌入")
    else:
        add("字体", "存在未嵌入字体，在其他电脑上可能显示不一致", False, "warn")

    levels = [c["level"] for c in checks]
    if "fail" in levels:
        level = "fail"
        summary = "校验发现异常：" + "；".join(c["k"] + " " + c["v"] for c in checks if c["level"] == "fail")
    elif "warn" in levels:
        level = "warn"
        summary = "已完成，但有需要留意的地方：" + "；".join(c["k"] + " " + c["v"] for c in checks if c["level"] == "warn")
    else:
        level = "pass"
        src_label = {"docx": "Word", "doc": "Word", "pptx": "PowerPoint", "ppt": "PowerPoint",
                     "xlsx": "Excel", "xls": "Excel"}.get(src_ext, src_ext.upper())
        summary = f"已逐项核对，与 {src_label} 原生导出一致" if src_ext in ("docx", "doc", "pptx", "ppt", "xlsx", "xls") else "已逐项核对，内容完整"
    return {"level": level, "ok": level != "fail", "pages": pages, "summary": summary, "checks": checks}


_FN_MAP = {
    "word_convert": word_convert,
    "excel_convert": excel_convert,
    "ppt_convert": ppt_convert,
    "pdf_to_docx": pdf_to_docx,
    "pdf_render": pdf_render,
    "pdf_to_svg": pdf_to_svg,
    "pdf_to_txt": pdf_to_txt,
    "pdf_to_html": pdf_to_html,
    "pdf_to_md": pdf_to_md,
    "pdf_to_ppt": pdf_to_ppt,
    "pdf_to_excel": pdf_to_excel,
    "pdf_to_epub": pdf_to_epub,
    "md_to_html": md_to_html,
    "txt_to_html": txt_to_html,
    "txt_to_docx": txt_to_docx,
    "docx_to_md": docx_to_md,
    "pandoc_convert": pandoc_convert,
    "table_to_xlsx": table_to_xlsx,
    "xlsx_to_csv": xlsx_to_csv,
    "xlsx_to_html": xlsx_to_html,
    "csv_tsv_convert": csv_tsv_convert,
    "image_convert": image_convert,
    "image_to_pdf": image_to_pdf,
    "ffmpeg_convert": ffmpeg_convert,
}


def _target_ext_aliases(ext: str):
    ext = ext.lower().lstrip(".")
    exts = _CANON_BACK.get(ext, [ext])
    if ext == "jpg":
        exts = ["jpg"]
    if ext == "html":
        exts = ["html"]
    return exts


def convert(src, target, out_path=None, out_dir=None, opts=None, overwrite=False):
    """
    转换单个文件。
    src       源文件路径
    target    目标扩展名，如 'pdf' / 'mp3' / 'png'
    out_path  指定输出文件完整路径（可选）
    out_dir   输出目录（默认与源文件同目录）
    返回 dict: {ok, src, target, outputs, route, fidelity, elapsed, note}
    """
    src = Path(src)
    if not src.exists():
        raise ConvertError(f"源文件不存在：{src}")
    target = canon(target)
    src_ext = canon(src.suffix)
    if src_ext == target:
        raise ConvertError(f"源文件已经是 {target} 格式")

    path_edges = _find_route(src_ext, target)
    if not path_edges:
        raise ConvertError(f"暂不支持 .{src_ext} → .{target} 的转换")
    opts = dict(opts or {})

    # 最终输出路径
    if out_path:
        final_out = Path(out_path)
        final_out.parent.mkdir(parents=True, exist_ok=True)
        if final_out.exists() and not overwrite:
            final_out = unique_path(final_out)
    else:
        base_dir = Path(out_dir) if out_dir else src.parent
        base_dir.mkdir(parents=True, exist_ok=True)
        final_out = base_dir / f"{src.stem}.{target}"
        if final_out.exists() and not overwrite:
            final_out = unique_path(final_out)

    t0 = time.time()
    tmpdir = Path(tempfile.mkdtemp(prefix="fc_", dir=str(WORK_DIR / "tmp") if (WORK_DIR / "tmp").exists() else None))
    outputs = []
    try:
        cur = src
        n = len(path_edges)
        for i, e in enumerate(path_edges):
            fn = _FN_MAP.get(e["fn"])
            if fn is None:
                raise ConvertError(f"内部错误：缺少转换器 {e['fn']}")
            last = i == n - 1
            dst_ext = e["dst"]
            if last:
                out = final_out
            else:
                out = tmpdir / f"step{i + 1}_{src.stem}.{dst_ext}"
            res = fn(cur, dst_ext, out, opts)
            if not res:
                raise ConvertError("转换器没有产生输出文件")
            cur = Path(res[-1]) if len(res) == 1 else Path(res[0])
            if last:
                outputs = [Path(p) for p in res]
        elapsed = round(time.time() - t0, 2)
        full_route = [src_ext] + [e["dst"] for e in path_edges]
        try:
            vf = verify_output(src, target, outputs, full_route)
        except Exception:
            vf = None
        return {
            "ok": True,
            "src": str(src),
            "target": target,
            "outputs": [str(p) for p in outputs],
            "route": full_route,
            "fidelity": min(e["fid"] for e in path_edges),
            "elapsed": elapsed,
            "note": path_edges[-1]["note"],
            "verify": vf,
        }
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# --------------------------------------------------------------------------
# 12. 命令行入口
# --------------------------------------------------------------------------

def _print_json(obj):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False, indent=2) + "\n")


def main(argv=None):
    import argparse

    ap = argparse.ArgumentParser(description="万能格式转换引擎（命令行）")
    ap.add_argument("input", nargs="?", help="输入文件路径")
    ap.add_argument("-t", "--target", help="目标格式扩展名，如 pdf / docx / png / mp3")
    ap.add_argument("-o", "--output", help="输出文件路径")
    ap.add_argument("--out-dir", help="输出目录（默认与源文件同目录）")
    ap.add_argument("--quality", default="high", choices=["high", "medium", "low"])
    ap.add_argument("--dpi", type=int, default=200, help="PDF 转图片时的 DPI，默认 200")
    ap.add_argument("--list", action="store_true", help="列出该文件可转换的目标格式")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出结果")
    args = ap.parse_args(argv)

    if not args.input:
        ap.print_help()
        return 2
    src = Path(args.input)
    if not src.exists():
        if args.json:
            _print_json({"ok": False, "error": f"文件不存在：{src}"})
        else:
            print(f"文件不存在：{src}")
        return 2

    ext = canon(src.suffix)
    targets = targets_for(ext)

    if args.list or not args.target:
        if args.json:
            _print_json({"file": str(src), "ext": ext, "family": FAMILY_OF.get(ext, "unknown"), "targets": targets})
        else:
            fam = FAMILY_OF.get(ext, "未知")
            print(f"文件：{src.name}    类型：{EXT_LABEL.get(ext, ext)}（{FAMILY_LABEL.get(fam, fam)}）")
            if not targets:
                print("暂不支持转换该类型文件。")
            else:
                print(f"可转换为（共 {len(targets)} 种）：")
                star = {3: "★★★", 2: "★★☆", 1: "★☆☆"}
                for t in targets:
                    route = " → ".join(x.upper() for x in t["route"]) if len(t["route"]) > 2 else ""
                    print(f"  .{t['ext']:<6} {t['label']:<24} 排版保真 {star[t['fidelity']]}  {route}")
        return 0 if targets else 1

    try:
        res = convert(src, args.target, out_path=args.output, out_dir=args.out_dir, opts={"quality": args.quality, "dpi": args.dpi})
        if args.json:
            _print_json(res)
        else:
            star = {3: "★★★", 2: "★★☆", 1: "★☆☆"}[res["fidelity"]]
            print(f"转换成功（{res['elapsed']}s，排版保真 {star}）")
            for p in res["outputs"]:
                print("  输出：", p)
    except ConvertError as e:
        if args.json:
            _print_json({"ok": False, "error": str(e)})
        else:
            print("转换失败：", e)
        return 1
    except Exception as e:  # pragma: no cover
        if args.json:
            _print_json({"ok": False, "error": f"{type(e).__name__}: {e}"})
        else:
            print("转换失败：", type(e).__name__, e)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
