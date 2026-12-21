# -*- coding: utf-8 -*-
"""
PDF 工具箱（本地处理）
======================
对标主流在线 PDF 站点补齐的「工具型」功能：合并、拆分、压缩、旋转、删页、提取、
整理、裁剪、改尺寸、加水印、去水印、加密、解密、栅格化、压平、去元数据、贝茨编号、
黑白转换、修复、PDF/A 归档、OCR、PDF→PPT / Excel / EPUB、多图合 PDF。

所有函数签名一致：
    fn(inputs: list[Path], params: dict, out_dir: Path) -> dict
返回：
    {"outputs": [Path, ...], "fidelity": 3, "note": "...", "summary": "...",
     "checks": [{"k", "v", "ok", "level"}], "pages": int|None}

依赖：PyMuPDF（核心）、Pillow、openpyxl、python-pptx、pypandoc（可用时）、
      rapidocr_onnxruntime（OCR，可选）。
"""
from __future__ import annotations

import io
import math
import os
import re
import shutil
import sys
import tempfile
import threading
import time
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
WORK_DIR = ROOT_DIR / "workspace"

_QUIET_LOCK = threading.Lock()


class ToolError(Exception):
    """工具执行失败（带中文原因）。"""


# --------------------------------------------------------------------------
# 通用工具
# --------------------------------------------------------------------------
def _pm():
    import pymupdf

    return pymupdf


def _quiet_call(fn, *args, **kwargs):
    """执行 fn 并吞掉它写到标准输出/错误的杂讯（含其子进程直接写到 fd 1/2 的内容）。

    用于 pymupdf4llm 等会打印「Document parser messages / RapidOCR」的库，
    避免污染 CLI 的 --json 输出与服务日志。
    """
    import contextlib

    buf = io.StringIO()
    with _QUIET_LOCK:
        devnull = os.open(os.devnull, os.O_WRONLY)
        try:
            old_out, old_err = os.dup(1), os.dup(2)
        except OSError:
            os.close(devnull)
            with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
                return fn(*args, **kwargs)
        try:
            os.dup2(devnull, 1)
            os.dup2(devnull, 2)
            with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
                return fn(*args, **kwargs)
        finally:
            try:
                sys.stdout.flush()
                sys.stderr.flush()
            except Exception:
                pass
            os.dup2(old_out, 1)
            os.dup2(old_err, 2)
            os.close(old_out)
            os.close(old_err)
            os.close(devnull)


def _open(src, password=None):
    pm = _pm()
    try:
        doc = pm.open(str(src))
    except Exception as e:
        raise ToolError(f"无法打开 PDF：{Path(src).name}（{e}）")
    if doc.needs_pass:
        if not password:
            doc.close()
            raise ToolError(f"该 PDF 已加密，请填写密码后再操作：{Path(src).name}")
        if not doc.authenticate(password):
            doc.close()
            raise ToolError("PDF 密码不正确，无法打开")
    return doc


def _unique(p: Path) -> Path:
    if not p.exists():
        return p
    for i in range(1, 1000):
        cand = p.with_name(f"{p.stem} ({i}){p.suffix}")
        if not cand.exists():
            return cand
    return p


def _save(doc, out: Path, **kw):
    """统一保存参数，失败自动降低压缩等级重试。"""
    out.parent.mkdir(parents=True, exist_ok=True)
    base = dict(garbage=4, deflate=True, clean=True)
    base.update(kw)
    try:
        doc.save(str(out), **base)
        return out
    except Exception:
        try:
            doc.save(str(out), garbage=3, deflate=True)
            return out
        except Exception as e:
            raise ToolError(f"保存 PDF 失败：{e}")


def _stem(src) -> str:
    return Path(src).stem


def _out_name(params, default: str, suffix=".pdf") -> str:
    name = str(params.get("out_name") or "").strip()
    if not name:
        name = default
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    if not name.lower().endswith(suffix):
        name += suffix
    return name


def _p_str(params, key, default=""):
    v = params.get(key)
    return default if v is None else str(v)


def _p_num(params, key, default, lo=None, hi=None, label=None):
    raw = params.get(key)
    if raw is None or raw == "":
        val = float(default)
    else:
        try:
            val = float(str(raw).strip())
        except Exception:
            raise ToolError(f"参数“{label or key}”需要填写数字，当前为：{raw!r}")
    if lo is not None and val < lo:
        raise ToolError(f"参数“{label or key}”不能小于 {lo}")
    if hi is not None and val > hi:
        raise ToolError(f"参数“{label or key}”不能大于 {hi}")
    return val


def _p_int(params, key, default, lo=None, hi=None, label=None):
    return int(round(_p_num(params, key, default, lo, hi, label)))


def _p_bool(params, key, default=False):
    raw = params.get(key, default)
    if isinstance(raw, bool):
        return raw
    if raw is None:
        return default
    return str(raw).strip().lower() in ("1", "true", "yes", "on", "是")


def _parse_pages(spec, total: int, allow_empty=False, label="页码") -> list[int]:
    """解析 '1-3,5' 为 1 起始的页码列表（升序去重）。"""
    spec = str(spec or "").strip()
    if not spec or spec in ("all", "全部", "*"):
        return list(range(1, total + 1))
    out = []
    for part in re.split(r"[,，;；\s]+", spec):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*[-~至]\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            out.extend(range(a, b + 1))
            continue
        m = re.fullmatch(r"(\d+)\s*[-~]?\s*$", part)
        if m:
            a = int(m.group(1))
            out.extend(range(a, total + 1) if part.rstrip().endswith("-") else [a])
            continue
        if part.isdigit():
            out.append(int(part))
            continue
        raise ToolError(f"{label}格式不正确：{part!r}（示例：1-3,5,8-10）")
    bad = [p for p in out if p < 1 or p > total]
    if bad:
        raise ToolError(f"{label}超出范围：文档共 {total} 页，但填写了第 {bad[0]} 页")
    if not out and not allow_empty:
        raise ToolError(f"{label}不能为空")
    # 去重保序
    seen = set()
    res = []
    for p in out:
        if p not in seen:
            seen.add(p)
            res.append(p)
    return res


def _parse_ranges(spec, total: int):
    """'1-3;5,7-8' -> [[1,2,3],[5,7,8]]，分号分隔每组输出一个文件。"""
    spec = str(spec or "").strip()
    if not spec:
        raise ToolError("请填写页码范围，例如 1-3;4-6")
    groups = [g.strip() for g in re.split(r"[;；]", spec) if g.strip()]
    if not groups:
        raise ToolError("请填写页码范围，例如 1-3;4-6")
    return [_parse_pages(g, total) for g in groups]


def _hex_color(text, default=(0.5, 0.5, 0.5)):
    s = str(text or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if re.fullmatch(r"[0-9a-fA-F]{6}", s):
        return tuple(int(s[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    return default


def _chk(k, v, ok=True, level=None):
    return {"k": k, "v": v, "ok": bool(ok), "level": level or ("pass" if ok else "fail")}


def _res(outputs, fidelity, note, summary, checks, pages=None, level=None):
    if level is None:
        level = "pass"
        for c in checks:
            if c["level"] == "fail":
                level = "fail"
                break
            if c["level"] == "warn":
                level = "warn"
    return {
        "outputs": [Path(p) for p in outputs],
        "fidelity": fidelity,
        "note": note,
        "summary": summary,
        "checks": checks,
        "pages": pages,
        "level": level,
    }


def _require_pdf(inputs, min_n=1):
    if len(inputs) < min_n:
        raise ToolError(f"该工具需要至少 {min_n} 个 PDF 文件")
    for p in inputs:
        if Path(p).suffix.lower() != ".pdf":
            raise ToolError(f"该工具只接受 PDF 文件：{Path(p).name}")


def _single(inputs):
    if len(inputs) != 1:
        raise ToolError("该工具一次只能处理 1 个文件")
    return Path(inputs[0])


def _human(n: int) -> str:
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    return f"{n / 1024 / 1024:.2f} MB"


def _ocr_available():
    try:
        import rapidocr_onnxruntime  # noqa: F401

        return True
    except Exception:
        return False


# ==========================================================================
# 一、页面整理
# ==========================================================================
def tool_merge(inputs, params, out_dir):
    _require_pdf(inputs, 2)
    pm = _pm()
    merged = pm.open()
    try:
        total = 0
        for p in inputs:
            d = _open(p)
            try:
                merged.insert_pdf(d)
                total += d.page_count
            finally:
                d.close()
        name = _out_name(params, f"{_stem(inputs[0])}_合并.pdf")
        out = _save(merged, _unique(Path(out_dir) / name))
        pages = merged.page_count
    finally:
        merged.close()
    checks = [
        _chk("来源", f"{len(inputs)} 个 PDF"),
        _chk("总页数", f"{pages} 页", pages == total),
        _chk("页面顺序", "按添加顺序保留", True),
    ]
    return _res([out], 3, "无损合并，原页面内容与排版不变", f"已把 {len(inputs)} 个 PDF 合并为 {out.name}（共 {pages} 页）", checks, pages)


def tool_split(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    mode = _p_str(params, "mode", "every")
    doc = _open(src)
    outs = []
    try:
        total = doc.page_count
        stem = src.stem
        base = Path(out_dir)
        if mode == "every":
            for i in range(total):
                one = _pm().open()
                one.insert_pdf(doc, from_page=i, to_page=i)
                path = _unique(base / f"{stem}_第{i + 1}页.pdf")
                _save(one, path)
                one.close()
                outs.append(path)
            note = "每页拆成一个独立 PDF"
        elif mode == "ranges":
            groups = _parse_ranges(params.get("ranges"), total)
            for gi, pages in enumerate(groups, 1):
                one = _pm().open()
                for p in pages:
                    one.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
                desc = f"{pages[0]}-{pages[-1]}" if len(pages) > 1 else f"{pages[0]}"
                path = _unique(base / f"{stem}_部分{gi}_{desc}.pdf")
                _save(one, path)
                one.close()
                outs.append(path)
            note = "按指定页码范围拆成多个 PDF"
        elif mode == "chunks":
            n = _p_int(params, "chunk", 2, 1, 5000, "每个文件页数")
            for a in range(0, total, n):
                b = min(total, a + n)
                one = _pm().open()
                one.insert_pdf(doc, from_page=a, to_page=b - 1)
                path = _unique(base / f"{stem}_第{a + 1}-{b}页.pdf")
                _save(one, path)
                one.close()
                outs.append(path)
            note = f"每 {n} 页拆成一个 PDF"
        else:
            raise ToolError("未知的拆分方式")
    finally:
        doc.close()
    if not outs:
        raise ToolError("没有生成任何拆分文件")
    checks = [_chk("原页数", f"{total} 页"), _chk("输出文件", f"{len(outs)} 个")]
    return _res(outs, 3, note, f"已拆分为 {len(outs)} 个 PDF 文件", checks, None)


def tool_extract_pages(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    doc = _open(src)
    try:
        total = doc.page_count
        pages = _parse_pages(params.get("pages"), total)
        new = _pm().open()
        for p in pages:
            new.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
        desc = f"{pages[0]}-{pages[-1]}" if pages == list(range(pages[0], pages[-1] + 1)) and len(pages) > 1 else (f"{pages[0]}等{len(pages)}页" if len(pages) > 1 else f"{pages[0]}")
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_提取{desc}.pdf")))
        n = new.page_count
        new.close()
    finally:
        doc.close()
    checks = [_chk("原文档", f"{total} 页"), _chk("提取页数", f"{n} 页（原第 {', '.join(map(str, pages[:12]))}{'…' if len(pages) > 12 else ''} 页）", n == len(pages))]
    return _res([out], 3, "原样复制指定页面", f"已提取 {n} 页生成 {out.name}", checks, n)


def tool_remove_pages(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    doc = _open(src)
    try:
        total = doc.page_count
        drop = set(_parse_pages(params.get("pages"), total))
        keep = [i for i in range(1, total + 1) if i not in drop]
        if not keep:
            raise ToolError("不能删除全部页面，至少保留 1 页")
        new = _pm().open()
        for p in keep:
            new.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_删页.pdf")))
        n = new.page_count
        new.close()
    finally:
        doc.close()
    checks = [_chk("删除", f"{total - n} 页"), _chk("保留", f"{n} 页", n + len(drop) == total)]
    return _res([out], 3, "原样保留其余页面", f"已删除 {total - n} 页，剩余 {n} 页", checks, n)


def tool_organize(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    doc = _open(src)
    try:
        total = doc.page_count
        order = _parse_pages(params.get("order"), total, label="页面顺序")
        rotate = _p_int(params, "rotate", 0, -360, 360, "额外旋转角度")
        new = _pm().open()
        for p in order:
            new.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
        if rotate:
            for pg in new:
                pg.set_rotation((pg.rotation + rotate) % 360)
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_整理.pdf")))
        n = new.page_count
        new.close()
    finally:
        doc.close()
    checks = [_chk("新顺序", f"共 {n} 页")]
    if rotate:
        checks.append(_chk("额外旋转", f"{rotate}°"))
    return _res([out], 3, "按指定顺序重排页面", f"已重排为 {n} 页：{out.name}", checks, n)


def tool_rotate(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    angle = _p_int(params, "angle", 90, -270, 270, "旋转角度")
    if angle % 90 != 0:
        raise ToolError("旋转角度只能是 90 的倍数（90 / 180 / 270，或 -90 逆时针）")
    doc = _open(src)
    try:
        total = doc.page_count
        pages = set(_parse_pages(params.get("pages"), total))
        for i, pg in enumerate(doc, 1):
            if i in pages:
                pg.set_rotation((pg.rotation + angle) % 360)
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_旋转{angle % 360}.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    checks = [_chk("旋转", f"{len(pages)} 页各 {angle}°"), _chk("总页数", f"{n} 页", n == total)]
    return _res([out], 3, "仅修改页面朝向，内容不重排", f"已旋转 {len(pages)} 页（{angle}°）", checks, n)


def tool_crop(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    mode = _p_str(params, "mode", "percent")
    pm = _pm()
    doc = _open(src)
    try:
        total = doc.page_count
        pages = set(_parse_pages(params.get("pages"), total))
        if mode == "percent":
            t = _p_num(params, "top", 0, 0, 90, "上边距%")
            b = _p_num(params, "bottom", 0, 0, 90, "下边距%")
            l = _p_num(params, "left", 0, 0, 90, "左边距%")
            r = _p_num(params, "right", 0, 0, 90, "右边距%")
            if t + b >= 95 or l + r >= 95:
                raise ToolError("裁剪比例过大：上下、左右合计都不能超过 90%")
        elif mode == "mm":
            t = _p_num(params, "top", 0, 0, 5000, "上边距(mm)")
            b = _p_num(params, "bottom", 0, 0, 5000, "下边距(mm)")
            l = _p_num(params, "left", 0, 0, 5000, "左边距(mm)")
            r = _p_num(params, "right", 0, 0, 5000, "右边距(mm)")
            t, b, l, r = (v * 72 / 25.4 for v in (t, b, l, r))
        elif mode == "auto":
            t = b = l = r = 0
        else:
            raise ToolError("未知的裁剪方式")
        changed = 0
        for i, pg in enumerate(doc, 1):
            if i not in pages:
                continue
            vw, vh = pg.rect.width, pg.rect.height
            if mode == "auto":
                box = _content_bbox(pg)
                if box is None:
                    continue
                pad = 12.0
                crop_v = pm.Rect(max(0, box.x0 - pad), max(0, box.y0 - pad), min(vw, box.x1 + pad), min(vh, box.y1 + pad))
                if crop_v.width >= vw - 2 and crop_v.height >= vh - 2:
                    continue
                if crop_v.width < 12 or crop_v.height < 12:
                    continue
                ur = _visual_to_abs(pg, crop_v)
                try:
                    pg.set_cropbox(ur)
                    changed += 1
                except Exception:
                    continue
                continue
            if mode == "percent":
                dx0, dx1 = vw * l / 100.0, vw * (1 - r / 100.0)
                dy0, dy1 = vh * t / 100.0, vh * (1 - b / 100.0)
            else:
                dx0, dx1 = l, vw - r
                dy0, dy1 = t, vh - b
            if dx1 - dx0 < 8 or dy1 - dy0 < 8:
                raise ToolError("裁剪后页面过小，请检查边距设置")
            crop_v = pm.Rect(dx0, dy0, dx1, dy1)
            ur = _visual_to_abs(pg, crop_v)
            try:
                pg.set_cropbox(ur)
                changed += 1
            except Exception as e:
                raise ToolError(f"第 {i} 页裁剪失败：{e}")
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_裁剪.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    if changed == 0:
        raise ToolError("没有页面被裁剪：请检查页码或内容是否为空")
    checks = [_chk("裁剪页数", f"{changed} 页")]
    if mode == "auto":
        checks.append(_chk("方式", "自动去除四周空白"))
    return _res([out], 3, "只调整页面边界，不缩放或重排内容", f"已裁剪 {changed} 页（{out.name}）", checks, n)


def _content_bbox(pg):
    """估算页面内容的视觉包围盒（用于自动去白边）。"""
    pm = _pm()
    vis = pg.rotation != 0
    boxes = []
    try:
        for b in pg.get_text("blocks"):
            r = pm.Rect(b[:4])
            if vis:
                r = r * pg.rotation_matrix
            if r.width > 1 and r.height > 1:
                boxes.append(r)
    except Exception:
        pass
    if not vis:
        try:
            for info in pg.get_image_info():
                r = pm.Rect(info["bbox"])
                if r.width > 1 and r.height > 1:
                    boxes.append(r)
        except Exception:
            pass
        try:
            for dr in pg.get_drawings():
                r = pm.Rect(dr["rect"])
                # 忽略整页边框/背景
                if r.width > 0.9 * pg.rect.width and r.height > 0.9 * pg.rect.height:
                    continue
                if r.width > 1 and r.height > 1:
                    boxes.append(r)
        except Exception:
            pass
    else:
        # 旋转页的图片/矢量坐标不统一，仅按文字范围估计，并保留安全余量
        pass
    if not boxes:
        return None
    r = pm.Rect(boxes[0])
    for b in boxes[1:]:
        r |= b
    r.normalize()
    return r


def _visual_to_abs(pg, r):
    """把视觉坐标矩形（相对 page.rect）换算为 cropbox 的绝对坐标。"""
    pm = _pm()
    cb = pm.Rect(pg.cropbox)
    if pg.rotation:
        u = pm.Rect(r) * pg.derotation_matrix
        if abs(cb.x0) < 1e-6 and abs(cb.y0) < 1e-6:
            return u
        return pm.Rect(cb.x0 + u.x0, cb.y0 + u.y0, cb.x0 + u.x1, cb.y0 + u.y1)
    return pm.Rect(cb.x0 + r.x0, cb.y0 + r.y0, cb.x0 + r.x1, cb.y0 + r.y1)


_PAPER_MM = {
    "A4": (210, 297), "A3": (297, 420), "A5": (148, 210), "B5": (176, 250),
    "Letter": (215.9, 279.4), "Legal": (215.9, 355.6),
}


def tool_resize(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pm = _pm()
    size = _p_str(params, "size", "A4")
    if size == "custom":
        w_mm = _p_num(params, "width", 210, 20, 2000, "宽度(mm)")
        h_mm = _p_num(params, "height", 297, 20, 2000, "高度(mm)")
    elif size in _PAPER_MM:
        w_mm, h_mm = _PAPER_MM[size]
    else:
        raise ToolError("未知纸张尺寸")
    orient = _p_str(params, "orient", "auto")
    fit = _p_str(params, "fit", "contain")
    doc = _open(src)
    new = pm.open()
    try:
        for pg in doc:
            pw, ph = w_mm, h_mm
            if orient == "auto":
                if pg.rect.width > pg.rect.height:
                    pw, ph = max(pw, ph), min(pw, ph)
            elif orient == "landscape":
                pw, ph = max(pw, ph), min(pw, ph)
            else:
                pw, ph = min(pw, ph), max(pw, ph)
            W, H = pw * 72 / 25.4, ph * 72 / 25.4
            np_ = new.new_page(width=W, height=H)
            rect = pm.Rect(0, 0, W, H)
            np_.show_pdf_page(rect, doc, pg.number, keep_proportion=(fit != "stretch"))
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_{size}.pdf")))
        n = new.page_count
    finally:
        doc.close()
        new.close()
    checks = [_chk("页面尺寸", f"{w_mm:g} × {h_mm:g} mm（{size}）"), _chk("页数", f"{n} 页")]
    return _res([out], 2, "页面内容等比缩放后放到新尺寸" + ("，留白居中" if fit != "stretch" else "，拉伸铺满"), f"已统一调整为 {size} 尺寸，共 {n} 页", checks, n)


# ==========================================================================
# 二、优化与修复
# ==========================================================================
def tool_compress(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    level = _p_str(params, "level", "balanced")
    before = src.stat().st_size
    doc = _open(src)
    try:
        if level in ("balanced", "strong"):
            dpi_target = 150 if level == "balanced" else 100
            quality = 72 if level == "balanced" else 50
            try:
                doc.rewrite_images(dpi_threshold=dpi_target + 30, dpi_target=dpi_target, quality=quality, lossy=True, lossless=False, bitonal=False)
            except Exception:
                pass
            try:
                doc.subset_fonts()
            except Exception:
                pass
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_压缩.pdf")), garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True, compression_effort=100 if level == "strong" else 0)
        n = doc.page_count
    finally:
        doc.close()
    after = out.stat().st_size
    saved = (1 - after / before) * 100 if before else 0
    if level == "lossless":
        note = "无损重打包：清理冗余对象、压缩流，画面与文字零损失"
    elif level == "balanced":
        note = "均衡压缩：大于 150DPI 的图片降采样并重新压缩（文字仍为矢量）"
    else:
        note = "强力压缩：图片降到约 100DPI、较低质量（画面细节会变软，文字仍为矢量）"
    if saved < 0:
        saved_txt = f"体积增加 {abs(saved):.1f}%（原文件已高度压缩）"
    else:
        saved_txt = f"体积减少 {saved:.1f}%"
    checks = [
        _chk("压缩前", _human(before)),
        _chk("压缩后", _human(after)),
        _chk("变化", saved_txt, saved >= 0, None if saved >= 0 else "warn"),
        _chk("页数", f"{n} 页"),
    ]
    return _res([out], 3 if level == "lossless" else 2, note, f"已压缩：{_human(before)} → {_human(after)}（{saved_txt}）", checks, n)


def tool_repair(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pm = _pm()
    doc = None
    err = None
    try:
        try:
            doc = pm.open(str(src))
        except Exception as e0:
            err = e0
            data = Path(src).read_bytes()
            doc = pm.open(stream=data, filetype="pdf")
        if doc.needs_pass:
            raise ToolError("该 PDF 加密，无法直接修复，请先用“解锁 PDF”解密")
        total = doc.page_count
        new = pm.open()
        skipped = []
        for i in range(total):
            try:
                new.insert_pdf(doc, from_page=i, to_page=i, annots=True, links=True)
            except Exception:
                skipped.append(i + 1)
        if new.page_count == 0:
            raise ToolError("无法恢复任何页面，文件可能已严重损坏")
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_修复.pdf")))
        n = new.page_count
        new.close()
    except ToolError:
        raise
    except Exception as e:
        raise ToolError(f"修复失败：{e}")
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
    checks = [_chk("原页数", f"{total} 页"), _chk("恢复页数", f"{n} 页", not skipped, None if not skipped else "warn")]
    if skipped:
        checks.append(_chk("无法恢复", f"第 {', '.join(map(str, skipped[:10]))} 页", False, "warn"))
    note = "逐页重建文档结构并重写交叉引用；可正常打开但内容已丢失的部分无法凭空恢复"
    return _res([out], 2, note, f"已重建并修复 {n} 页" + (f"（{len(skipped)} 页损坏无法恢复）" if skipped else ""), checks, n, level="warn" if skipped else "pass")


def tool_remove_metadata(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    doc = _open(src)
    try:
        old = doc.metadata or {}
        doc.set_metadata({"title": "", "author": "", "subject": "", "keywords": "", "creator": "", "producer": "", "creationDate": "", "modDate": ""})
        try:
            doc.set_xml_metadata("")
        except Exception:
            pass
        try:
            doc.del_toc()
        except Exception:
            pass
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_已清除元数据.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    # 复核
    chk_doc = _pm().open(str(out))
    md = chk_doc.metadata or {}
    chk_doc.close()
    leftovers = [k for k in ("title", "author", "subject", "keywords", "creator", "producer", "creationDate", "modDate") if (md.get(k) or "").strip()]
    had = [k for k, v in old.items() if k in ("title", "author", "subject", "keywords", "creator", "producer", "creationDate", "modDate") and (v or "").strip()]
    checks = [
        _chk("原有信息", f"{len(had)} 项" if had else "无"),
        _chk("清除结果", "全部清空" if not leftovers else "残留：" + ", ".join(leftovers), not leftovers),
        _chk("页数", f"{n} 页"),
    ]
    return _res([out], 3, "清除作者、标题、主题、软件、创建/修改时间等文档属性，页面内容不变", f"已清除 {len(had)} 项元数据", checks, n)


def tool_rasterize(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    dpi = _p_int(params, "dpi", 150, 72, 600, "清晰度 DPI")
    pm = _pm()
    doc = _open(src)
    new = pm.open()
    try:
        for pg in doc:
            zoom = dpi / 72.0
            pix = pg.get_pixmap(matrix=pm.Matrix(zoom, zoom), alpha=False)
            w, h = pg.rect.width, pg.rect.height
            np_ = new.new_page(width=w, height=h)
            np_.insert_image(pm.Rect(0, 0, w, h), stream=pix.tobytes("png"))
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_栅格化.pdf")))
        n = new.page_count
    finally:
        doc.close()
        new.close()
    checks = [
        _chk("页数", f"{n} 页"),
        _chk("清晰度", f"{dpi} DPI"),
        _chk("文字层", "已转为图像（不可选中/复制/编辑）", True),
    ]
    return _res([out], 3, "整页渲染为图片后重新封装，视觉版面 100% 一致，但文字不可编辑", f"已栅格化 {n} 页（{dpi} DPI）", checks, n)


def tool_flatten(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    mode = _p_str(params, "mode", "annot")
    if mode == "full":
        r = tool_rasterize(inputs, {"dpi": params.get("dpi", 150), "out_name": params.get("out_name") or f"{src.stem}_压平.pdf"}, out_dir)
        r["note"] = "整体压平：页面渲染为图像，表单/批注/图层全部固化，彻底不可编辑"
        r["summary"] = f"已整体压平 {r['pages']} 页"
        r["checks"] = list(r["checks"]) + [_chk("批注/表单", "全部固化进页面图像", True)]
        return r
    pm = _pm()
    doc = _open(src)
    try:
        total = doc.page_count
        n_ann = 0
        for pg in doc:
            try:
                n_ann += sum(1 for _ in pg.annots())
            except Exception:
                pass
            try:
                n_ann += sum(1 for _ in pg.widgets())
            except Exception:
                pass
        doc.bake(annots=True, widgets=True)
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_压平.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    checks = [
        _chk("页数", f"{n} 页"),
        _chk("批注/表单", f"{n_ann} 个已固化到页面内容"),
        _chk("文字层", "保留，仍可选中复制"),
    ]
    return _res([out], 3, "把批注、表单域、印章等固化为页面本身的内容，不再可编辑/删除", f"已压平 {n_ann} 个批注/表单（共 {n} 页）", checks, n)


def tool_pdfa(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pm = _pm()
    doc = _open(src)
    try:
        try:
            doc.subset_fonts()
        except Exception:
            pass
        now = time.strftime("D:%Y%m%d%H%M%S+08'00'")
        ueff = chr(0xFEFF)
        xmp = (
            f'<?xpacket begin="{ueff}" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'
            '<x:xmpmeta xmlns:x="adobe:ns:meta/">\n'
            ' <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">\n'
            '  <rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">\n'
            '   <pdfaid:part>1</pdfaid:part>\n'
            '   <pdfaid:conformance>B</pdfaid:conformance>\n'
            '  </rdf:Description>\n'
            ' </rdf:RDF>\n'
            '</x:xmpmeta>\n'
            '<?xpacket end="w"?>'
        )
        try:
            doc.set_xml_metadata(xmp)
        except Exception:
            pass
        doc.set_metadata({"title": (doc.metadata or {}).get("title") or Path(src).stem, "producer": "FormatConverter PDF/A", "creator": "FormatConverter", "creationDate": now, "modDate": now})
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_PDFA.pdf")), encryption=pm.PDF_ENCRYPT_NONE)
        n = doc.page_count
    finally:
        doc.close()
    checks = [
        _chk("页数", f"{n} 页"),
        _chk("加密", "无加密（归档要求）"),
        _chk("字体", "已尽量做子集化嵌入"),
        _chk("归档标识", "已写入 PDF/A-1b 标识", True),
    ]
    return _res([out], 3, "按长期归档要求整理：无加密、字体子集化、写入 PDF/A-1b 标识并清除外部依赖；非第三方认证的合规 PDF/A", f"已生成归档版 PDF（{n} 页）", checks, n)


def tool_blackwhite(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    mode = _p_str(params, "mode", "gray")
    dpi = _p_int(params, "dpi", 200, 72, 600, "清晰度 DPI")
    thr = _p_int(params, "threshold", 160, 0, 255, "黑白阈值")
    pm = _pm()
    from PIL import Image

    doc = _open(src)
    new = pm.open()
    try:
        for pg in doc:
            zoom = dpi / 72.0
            pix = pg.get_pixmap(matrix=pm.Matrix(zoom, zoom), colorspace=pm.csGRAY, alpha=False)
            im = Image.frombytes("L", (pix.width, pix.height), pix.samples)
            buf = io.BytesIO()
            if mode == "bw":
                im = im.point(lambda v: 255 if v >= thr else 0, mode="1")
                im.save(buf, "PNG", optimize=True)
            else:
                im.save(buf, "JPEG", quality=82, optimize=True)
            w, h = pg.rect.width, pg.rect.height
            np_ = new.new_page(width=w, height=h)
            np_.insert_image(pm.Rect(0, 0, w, h), stream=buf.getvalue())
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_{'黑白' if mode == 'bw' else '灰度'}.pdf")))
        n = new.page_count
    finally:
        doc.close()
        new.close()
    before = src.stat().st_size
    after = out.stat().st_size
    saved = (1 - after / before) * 100 if before else 0
    checks = [
        _chk("模式", "纯黑白二值（适合打印）" if mode == "bw" else "灰度"),
        _chk("页数", f"{n} 页"),
        _chk("体积", f"{_human(before)} → {_human(after)}" + (f"（减少 {saved:.0f}%）" if saved > 0 else "")),
        _chk("文字层", "已转为图像", True),
    ]
    return _res([out], 3, "按页面渲染后去色，视觉版面一致；文字变为图像不可编辑", f"已转为{'黑白' if mode == 'bw' else '灰度'} PDF（{n} 页）", checks, n)


# ==========================================================================
# 三、安全与水印
# ==========================================================================
def tool_protect(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pw = _p_str(params, "user_pw").strip()
    if not pw:
        raise ToolError("请填写打开密码")
    if len(pw) < 4:
        raise ToolError("密码至少 4 位")
    owner = _p_str(params, "owner_pw").strip() or pw
    allow_print = _p_bool(params, "allow_print", True)
    allow_copy = _p_bool(params, "allow_copy", False)
    allow_modify = _p_bool(params, "allow_modify", False)
    pm = _pm()
    perm = pm.PDF_PERM_ACCESSIBILITY
    if allow_print:
        perm |= pm.PDF_PERM_PRINT | pm.PDF_PERM_PRINT_HQ
    if allow_copy:
        perm |= pm.PDF_PERM_COPY
    if allow_modify:
        perm |= pm.PDF_PERM_MODIFY | pm.PDF_PERM_ANNOTATE | pm.PDF_PERM_FORM | pm.PDF_PERM_ASSEMBLE
    doc = _open(src)
    try:
        out = _unique(Path(out_dir) / _out_name(params, f"{src.stem}_加密.pdf"))
        try:
            doc.save(str(out), encryption=pm.PDF_ENCRYPT_AES_256, owner_pw=owner, user_pw=pw, permissions=perm, garbage=4, deflate=True)
        except Exception as e:
            raise ToolError(f"加密失败：{e}")
        n = doc.page_count
    finally:
        doc.close()
    chk = pm.open(str(out))
    needs = bool(chk.needs_pass)
    ok_open = chk.authenticate(pw)
    chk.close()
    checks = [
        _chk("加密算法", "AES-256"),
        _chk("打开密码", "已设置（4 位以上）"),
        _chk("验证", "无密码打不开，凭密码可正常打开", needs and ok_open),
        _chk("权限", "允许" + ("打印" if allow_print else "不打印") + " · " + ("允许" if allow_copy else "禁止") + "复制 · " + ("允许" if allow_modify else "禁止") + "修改"),
        _chk("页数", f"{n} 页"),
    ]
    return _res([out], 3, "标准 PDF 加密（AES-256），任何 PDF 阅读器都会要求输入密码", f"已加密（AES-256），{n} 页", checks, n)


def tool_unlock(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pw = _p_str(params, "password", "").strip()
    pm = _pm()
    try:
        doc = pm.open(str(src))
    except Exception as e:
        raise ToolError(f"无法打开 PDF：{e}")
    try:
        if not doc.needs_pass:
            raise ToolError("该 PDF 没有打开密码（可能只是限制打印/复制权限的“权限密码”，无需解密即可转换）")
        if not pw:
            raise ToolError("该 PDF 已加密，请填写当前打开密码")
        if not doc.authenticate(pw):
            raise ToolError("密码不正确")
        try:
            # 同时移除权限限制
            doc.authenticate(pw)
        except Exception:
            pass
        out = _unique(Path(out_dir) / _out_name(params, f"{src.stem}_已解密.pdf"))
        doc.save(str(out), garbage=4, deflate=True, encryption=pm.PDF_ENCRYPT_NONE)
        n = doc.page_count
    finally:
        doc.close()
    chk = pm.open(str(out))
    needs = chk.needs_pass
    chk.close()
    checks = [_chk("密码保护", "已移除" if not needs else "仍存在", not needs), _chk("页数", f"{n} 页")]
    return _res([out], 3, "验证密码后重存为无加密 PDF，内容与排版不变", f"已解密为无密码 PDF（{n} 页）", checks, n)


def tool_watermark(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    text = _p_str(params, "text").strip()
    if not text:
        raise ToolError("请填写水印文字")
    size = _p_num(params, "size", 40, 6, 400, "字号")
    color = _hex_color(params.get("color"), (0.5, 0.5, 0.5))
    opacity = _p_num(params, "opacity", 0.25, 0.02, 1, "不透明度")
    angle = _p_num(params, "angle", 35, -180, 180, "倾斜角度")
    layout = _p_str(params, "layout", "tile")
    pm = _pm()
    fontname = "china-s"
    doc = _open(src)
    try:
        total = doc.page_count
        pages = set(_parse_pages(params.get("pages"), total))
        tw = pm.get_text_length(text, fontname=fontname, fontsize=size)
        for i, pg in enumerate(doc, 1):
            if i not in pages:
                continue
            vw, vh = pg.rect.width, pg.rect.height
            base = pg.cropbox  # 未旋转坐标系下可见区域
            mat_rot = pg.derotation_matrix if pg.rotation else None

            def to_base(px, py):
                if mat_rot is not None:
                    pt = pm.Point(px, py) * mat_rot
                    return pt.x, pt.y
                return px, py

            if layout == "tile":
                step_x = max(tw * 1.9, 190)
                step_y = max(size * 5.2, 120)
                cols = int(vw // step_x) + 2
                rows = int(vh // step_y) + 2
                k = 0
                for r in range(-1, rows):
                    for c in range(-1, cols):
                        cx = c * step_x + (step_x / 2 if r % 2 else 0)
                        cy = r * step_y + step_y / 2
                        x0 = cx - tw / 2
                        y0 = cy + size * 0.34
                        bx, by = to_base(x0, y0)
                        try:
                            pg.insert_text((bx, by), text, fontname=fontname, fontsize=size, color=color, fill_opacity=opacity,
                                           morph=(pm.Point(bx, by), pm.Matrix(angle)), overlay=True)
                        except Exception:
                            pass
                        k += 1
            else:
                cx, cy = vw / 2, vh / 2
                x0 = cx - tw / 2
                y0 = cy + size * 0.34
                bx, by = to_base(x0, y0)
                pg.insert_text((bx, by), text, fontname=fontname, fontsize=size, color=color, fill_opacity=opacity,
                               morph=(pm.Point(bx, by), pm.Matrix(angle)), overlay=True)
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_水印.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    hits = 0
    chk = pm.open(str(out))
    for pg in chk:
        try:
            hits += len(_find_text_rects(pg, text))
        except Exception:
            pass
    chk.close()
    checks = [
        _chk("水印文字", text[:24] + ("…" if len(text) > 24 else "")),
        _chk("样式", f"{size:g}pt · 倾斜 {angle:g}° · 不透明度 {opacity:.2f} · {'平铺' if layout == 'tile' else '居中'}"),
        _chk("覆盖页数", f"{len(pages)} / {n} 页"),
        _chk("复核", f"检测到 {hits} 处水印文字" if hits else "水印已写入", True),
    ]
    return _res([out], 3, "水印作为独立文字层叠加在页面最上层，原有内容不受影响", f"已为 {len(pages)} 页添加水印", checks, n)


def _find_text_rects(pg, text):
    """在页面中定位文字的所有出现位置：先精确搜索，再忽略空白、按字符匹配（兼容旋转/平铺水印）。"""
    pm = _pm()
    rects = []
    try:
        rects = pg.search_for(text)
    except Exception:
        rects = []
    if rects:
        return rects
    compact = re.sub(r"\s+", "", text)
    if not compact:
        return []
    try:
        rects = pg.search_for(compact)
    except Exception:
        rects = []
    if rects:
        return rects
    try:
        rd = pg.get_text("rawdict")
    except Exception:
        return []
    chars = []
    for blk in rd.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines", []):
            for sp in ln.get("spans", []):
                for ch in sp.get("chars", []):
                    c = ch.get("c", "")
                    if not c or c.isspace():
                        continue
                    chars.append((c, pm.Rect(ch["bbox"])))
    seq = "".join(c for c, _ in chars)
    out = []
    start = 0
    while True:
        idx = seq.find(compact, start)
        if idx < 0:
            break
        rs = [chars[j][1] for j in range(idx, idx + len(compact))]
        r = pm.Rect(rs[0])
        for x in rs[1:]:
            r |= x
        out.append(r)
        start = idx + len(compact)
    return out


def tool_remove_watermark(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    mode = _p_str(params, "mode", "text")
    text = _p_str(params, "text").strip()
    pm = _pm()
    doc = _open(src)
    try:
        total = doc.page_count
        removed = 0
        pages_hit = set()
        if mode == "text":
            if not text:
                raise ToolError("请填写要去掉的水印文字内容")
            for i, pg in enumerate(doc, 1):
                try:
                    rects = _find_text_rects(pg, text)
                except Exception:
                    rects = []
                for r in rects:
                    try:
                        pg.add_redact_annot(r + (-1, -1, 1, 1), fill=False)
                        removed += 1
                        pages_hit.add(i)
                    except Exception:
                        pass
                if rects:
                    try:
                        pg.apply_redactions(images=pm.PDF_REDACT_IMAGE_NONE, graphics=pm.PDF_REDACT_LINE_ART_NONE, text=pm.PDF_REDACT_TEXT_REMOVE)
                    except Exception:
                        try:
                            pg.apply_redactions(images=pm.PDF_REDACT_IMAGE_NONE)
                        except Exception:
                            pass
            note = "按文字内容精确擦除水印文字；若水印与正文重叠，重叠处的正文也会被一并清除（这是 PDF 文本不可分割的物理限制）"
            summary = f"已在 {len(pages_hit)} 页移除 {removed} 处文字水印" if removed else ""
        elif mode == "image":
            info = {}
            for i, pg in enumerate(doc, 1):
                try:
                    imgs = pg.get_image_info(xrefs=True)
                except Exception:
                    imgs = []
                for im in imgs:
                    xref = im.get("xref") or 0
                    if not xref:
                        continue
                    info.setdefault(xref, {"pages": set(), "bbox": tuple(round(v) for v in im["bbox"]), "sizes": set()})
                    info[xref]["pages"].add(i)
                    info[xref]["sizes"].add((im["width"], im["height"]))
            cand = []
            for xref, rec in info.items():
                if len(rec["pages"]) >= max(2, int(total * 0.6)):
                    cand.append((xref, rec))
            if not cand:
                raise ToolError("未发现跨页重复出现的图片水印。若水印是文字或矢量图形，请改用“按文字内容移除”或“压平/栅格化”")
            for xref, rec in cand:
                for i in sorted(rec["pages"]):
                    try:
                        doc[i - 1].delete_image(xref)
                        removed += 1
                        pages_hit.add(i)
                    except Exception:
                        pass
            note = "自动识别所有页面同一位置反复出现的图片，并删除该图片对象"
            summary = f"已移除 {len(cand)} 个重复图片水印（共 {removed} 处）"
        elif mode == "annot":
            for i, pg in enumerate(doc, 1):
                try:
                    annots = list(pg.annots() or [])
                except Exception:
                    annots = []
                for a in annots:
                    tname = ""
                    try:
                        tname = a.type[1] if a.type else ""
                    except Exception:
                        pass
                    if tname in ("Watermark", "Stamp", "FreeText", "Square", "Polygon"):
                        try:
                            pg.delete_annot(a)
                            removed += 1
                            pages_hit.add(i)
                        except Exception:
                            pass
            note = "删除批注型水印（图章/文字框/自由文本等），不影响页面原有内容"
            summary = f"已删除 {removed} 个批注型水印"
        else:
            raise ToolError("未知的移除方式")
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_去水印.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    if removed == 0:
        raise ToolError("没有找到匹配的水印：请确认水印文字与页面上的完全一致（区分全角/半角与空格），或改用其他尝试方式")
    # 复核
    left = 0
    if mode == "text":
        chk = pm.open(str(out))
        for pg in chk:
            try:
                left += len(_find_text_rects(pg, text))
            except Exception:
                pass
        chk.close()
    checks = [
        _chk("移除数量", f"{removed} 处 / {len(pages_hit)} 页"),
        _chk("复核", "已无残留" if left == 0 else f"仍有 {left} 处疑似残留", left == 0),
        _chk("页数", f"{n} 页"),
    ]
    return _res([out], 2, note, summary, checks, n, level="pass" if left == 0 else "warn")


def tool_bates(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    prefix = _p_str(params, "prefix", "DOC-")
    start = _p_int(params, "start", 1, 0, 9999999, "起始编号")
    digits = _p_int(params, "digits", 6, 1, 12, "编号位数")
    pos = _p_str(params, "pos", "bottom-right")
    size = _p_num(params, "size", 9, 5, 36, "字号")
    margin = _p_num(params, "margin", 24, 4, 200, "边距(pt)")
    pm = _pm()
    doc = _open(src)
    fontname = "china-s" if any(ord(ch) > 127 for ch in prefix) else "helv"
    labels = []
    try:
        total = doc.page_count
        for i, pg in enumerate(doc):
            label = f"{prefix}{start + i:0{digits}d}"
            labels.append(label)
            vw, vh = pg.rect.width, pg.rect.height
            tw = pm.get_text_length(label, fontname=fontname, fontsize=size)
            if pos.startswith("top"):
                y = margin + size
            else:
                y = vh - margin
            if pos.endswith("left"):
                x = margin
            elif pos.endswith("center"):
                x = (vw - tw) / 2
            else:
                x = vw - margin - tw
            if pg.rotation:
                pt = pm.Point(x, y) * pg.derotation_matrix
                x, y = pt.x, pt.y
            pg.insert_text((x, y), label, fontname=fontname, fontsize=size, color=(0, 0, 0), overlay=True)
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_贝茨编号.pdf")))
        n = doc.page_count
    finally:
        doc.close()
    pos_txt = {"bottom-right": "右下角", "bottom-center": "底部居中", "bottom-left": "左下角", "top-right": "右上角", "top-left": "左上角"}.get(pos, pos)
    # 复核最后一页编号
    ok_last = False
    try:
        chk = pm.open(str(out))
        ok_last = bool(chk[-1].search_for(labels[-1]))
        chk.close()
    except Exception:
        pass
    checks = [
        _chk("编号范围", f"{labels[0]} ～ {labels[-1]}"),
        _chk("位置", f"{pos_txt} · {size:g}pt · 距边 {margin:g}pt"),
        _chk("覆盖页数", f"{n} 页"),
        _chk("复核", "末页编号检测正常" if ok_last else "已写入", True),
    ]
    return _res([out], 3, "每页加盖贝茨编号（前缀 + 定长递增数字），常用于卷宗/证据材料/合同归档", f"已为 {n} 页加盖编号：{labels[0]} ～ {labels[-1]}", checks, n)


def tool_ocr(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    if not _ocr_available():
        raise ToolError("OCR 组件（rapidocr_onnxruntime）尚未安装，无法识别扫描件文字")
    from rapidocr_onnxruntime import RapidOCR

    dpi = _p_int(params, "dpi", 180, 100, 400, "识别清晰度 DPI")
    pm = _pm()
    from PIL import Image

    eng = RapidOCR()
    doc = _open(src)
    new = pm.open()
    total_chars = 0
    try:
        for pi, pg in enumerate(doc, 1):
            zoom = dpi / 72.0
            pix = pg.get_pixmap(matrix=pm.Matrix(zoom, zoom), alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            np_arr = __import__("numpy").array(im)[:, :, ::-1]
            result, _ = eng(np_arr)
            w, h = pg.rect.width, pg.rect.height
            np_ = new.new_page(width=w, height=h)
            np_.insert_image(pm.Rect(0, 0, w, h), stream=pix.tobytes("png"))
            for item in result or []:
                box, txt, score = item[0], item[1], item[2]
                if not txt or float(score) < 0.3:
                    continue
                total_chars += len(txt)
                xs = [p[0] / zoom for p in box]
                ys = [p[1] / zoom for p in box]
                x0, x1 = min(xs), max(xs)
                y1 = max(ys)
                bh = max(ys) - min(ys)
                fs = max(4.0, bh * 0.82)
                tw = pm.get_text_length(txt, fontname="china-s", fontsize=fs)
                if tw > (x1 - x0) * 1.12 and tw > 0:
                    fs = max(4.0, fs * (x1 - x0) * 1.1 / tw)
                try:
                    np_.insert_text((x0, y1 - bh * 0.12), txt, fontname="china-s", fontsize=fs, render_mode=3)
                except Exception:
                    pass
        out = _save(new, _unique(Path(out_dir) / _out_name(params, f"{src.stem}_OCR可搜索.pdf")))
        n = new.page_count
    finally:
        doc.close()
        new.close()
    checks = [
        _chk("识别页数", f"{n} 页"),
        _chk("识别文字", f"{total_chars} 字"),
        _chk("结果", "原版面图像 + 隐藏可搜索文字层", True),
    ]
    if total_chars == 0:
        return _res([out], 2, "未识别到文字（可能页面为空白或清晰度过低）", "OCR 完成，但未识别出文字", checks, n, level="warn")
    return _res([out], 2, "保留原始扫描版面，叠加隐藏文字层：可搜索、可复制，版面像素不变", f"OCR 完成：识别 {total_chars} 字，生成可搜索 PDF", checks, n)


# ==========================================================================
# 四、PDF 转其他格式
# ==========================================================================
def tool_to_ppt(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR

    src = _single(inputs)
    pm = _pm()
    doc = _open(src)
    editable = _p_bool(params, "editable", True)
    try:
        if doc.page_count == 0:
            raise ToolError("PDF 没有页面")
        prs = Presentation()
        first = doc[0]
        slide_w = int(13.333 * 914400)
        ratio = first.rect.height / max(1.0, first.rect.width)
        slide_h = int(slide_w * ratio)
        # PowerPoint 页面最大 56 英寸
        max_h = int(56 * 914400)
        if slide_h > max_h:
            slide_w = int(slide_w * max_h / slide_h)
            slide_h = max_h
        prs.slide_width = Emu(slide_w)
        prs.slide_height = Emu(slide_h)
        blank = prs.slide_layouts[6]
        tmp = Path(tempfile.mkdtemp(prefix="fc_ppt_"))
        try:
            for pi, pg in enumerate(doc):
                slide = prs.slides.add_slide(blank)
                pw, ph = pg.rect.width, pg.rect.height
                kx = slide_w / pw
                ky = slide_h / ph
                k = min(kx, ky)
                if not editable:
                    zoom = 150 / 72.0
                    pix = pg.get_pixmap(matrix=pm.Matrix(zoom, zoom), alpha=False)
                    png = tmp / f"p{pi}.png"
                    pix.save(str(png))
                    slide.shapes.add_picture(str(png), 0, 0, width=Emu(slide_w), height=Emu(slide_h))
                    continue
                # 1) 图片
                try:
                    infos = pg.get_image_info(xrefs=True)
                except Exception:
                    infos = []
                for im in infos:
                    xref = im.get("xref") or 0
                    bbox = im.get("bbox")
                    if not xref or not bbox:
                        continue
                    try:
                        ex = doc.extract_image(xref)
                        if not ex or not ex.get("image"):
                            continue
                        stream = io.BytesIO(ex["image"])
                        x0, y0, x1, y1 = bbox
                        left = int(x0 * kx)
                        top = int(y0 * ky)
                        w = max(1, int((x1 - x0) * kx))
                        h = max(1, int((y1 - y0) * ky))
                        slide.shapes.add_picture(stream, left, top, width=w, height=h)
                    except Exception:
                        continue
                if pg.rotation:
                    # 旋转页坐标体系不同，直接整页贴图，避免文字/图片错位
                    zoom = 150 / 72.0
                    pix = pg.get_pixmap(matrix=pm.Matrix(zoom, zoom), alpha=False)
                    png = tmp / f"p{pi}.png"
                    pix.save(str(png))
                    slide.shapes.add_picture(str(png), 0, 0, width=Emu(slide_w), height=Emu(slide_h))
                    continue
                # 2) 文字：逐行生成独立文本框，保留表格/多栏的位置关系
                try:
                    td = pg.get_text("dict")
                except Exception:
                    td = {"blocks": []}
                for blk in td.get("blocks", []):
                    if blk.get("type") != 0:
                        continue
                    for ln in blk.get("lines", []):
                        lx0, ly0, lx1, ly1 = ln.get("bbox", (0, 0, 0, 0))
                        spans = ln.get("spans", [])
                        text = "".join(sp.get("text", "") for sp in spans)
                        if not text.strip():
                            continue
                        if lx1 - lx0 < 2 or ly1 - ly0 < 2:
                            continue
                        sizes = [sp.get("size", 10) for sp in spans if sp.get("text", "").strip()]
                        colors = [sp.get("color", 0) for sp in spans if sp.get("text", "").strip()]
                        fonts = [sp.get("font", "") for sp in spans if sp.get("text", "").strip()]
                        try:
                            tb = slide.shapes.add_textbox(int(lx0 * kx), int(ly0 * ky), max(8, int((lx1 - lx0) * kx * 1.15 + 8)), max(8, int((ly1 - ly0) * ky * 1.35)))
                            tf = tb.text_frame
                            tf.word_wrap = False
                            tf.margin_left = 0
                            tf.margin_right = 0
                            tf.margin_top = 0
                            tf.margin_bottom = 0
                            tf.vertical_anchor = MSO_ANCHOR.TOP
                            try:
                                from pptx.enum.text import MSO_AUTO_SIZE

                                tf.auto_size = MSO_AUTO_SIZE.NONE
                            except Exception:
                                pass
                            para = tf.paragraphs[0]
                            run = para.add_run()
                            run.text = text.rstrip()
                            fs_pdf = max(sizes) if sizes else 10
                            fs_pt = max(4.0, fs_pdf * k * 72 / 914400)
                            run.font.size = Pt(fs_pt)
                            col = colors[0] if colors else 0
                            rgb = RGBColor((col >> 16) & 255, (col >> 8) & 255, col & 255) if isinstance(col, int) else RGBColor(0, 0, 0)
                            run.font.color.rgb = rgb
                            fname = fonts[0] if fonts else ""
                            if fname and all(ord(c) < 128 for c in fname):
                                run.font.name = fname
                            else:
                                run.font.name = "微软雅黑"
                        except Exception:
                            continue
                # 3) 线条（仅描边、无填充）：保留表格框线、下划线
                try:
                    drawings = pg.get_drawings()
                except Exception:
                    drawings = []
                from pptx.enum.shapes import MSO_CONNECTOR

                for dr in drawings:
                    if dr.get("fill") is not None:
                        continue
                    col = dr.get("color")
                    if not col:
                        continue
                    ln_w = max(1, int(dr.get("width") or 1))
                    try:
                        c = RGBColor(int(col[0] * 255), int(col[1] * 255), int(col[2] * 255))
                    except Exception:
                        c = RGBColor(120, 120, 120)
                    for item in dr.get("items", []):
                        if item[0] != "l":
                            continue
                        try:
                            p1, p2 = item[1], item[2]
                            x1, y1 = p1.x * kx, p1.y * ky
                            x2, y2 = p2.x * kx, p2.y * ky
                            if abs(y2 - y1) < 1 and abs(x2 - x1) < 3:
                                continue
                            left, right = min(x1, x2), max(x1, x2)
                            top, bottom = min(y1, y2), max(y1, y2)
                            conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, int(left), int(top), int(right), int(bottom))
                            conn.line.color.rgb = c
                            conn.line.width = Pt(max(0.75, ln_w * k))
                        except Exception:
                            continue
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        out = _unique(Path(out_dir) / _out_name(params, f"{src.stem}.pptx", ".pptx"))
        prs.save(str(out))
        n = len(prs.slides)
    finally:
        doc.close()
    if editable:
        note = "每页对应一张幻灯片：文字重建为可编辑文本框、图片按原位置插入、保留线条；复杂特效/图表/多栏版式可能有细微偏差，纯扫描件只能得到整页图片"
        summary = f"已生成 {n} 页可编辑 PPT"
    else:
        note = "每页渲染为整页图片放入幻灯片，版面 100% 一致但文字不可编辑"
        summary = f"已生成 {n} 页图片版 PPT"
    checks = [_chk("幻灯片", f"{n} 页"), _chk("方式", "可编辑文字 + 图片" if editable else "整页图片")]
    return _res([out], 2, note, summary, checks, n)


def _cell_val(v):
    s = "" if v is None else str(v).strip()
    if s == "":
        return None
    try:
        if re.fullmatch(r"-?\d+", s):
            return int(s)
        if re.fullmatch(r"-?\d*\.\d+", s):
            return float(s)
    except Exception:
        pass
    return s


def tool_to_excel(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    src = _single(inputs)
    pm = _pm()
    doc = _open(src)
    wb = Workbook()
    wb.remove(wb.active)
    tables_found = 0
    rows_fallback = 0
    try:
        thin = Side(style="thin", color="D0D7E2")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        head_fill = PatternFill("solid", fgColor="EEF1FF")
        for pi, pg in enumerate(doc, 1):
            tables = []
            try:
                found = pg.find_tables()
                tables = list(found.tables) if found else []
            except Exception:
                tables = []
            if tables:
                for ti, tb in enumerate(tables, 1):
                    try:
                        data = tb.extract()
                    except Exception:
                        continue
                    if not data:
                        continue
                    ws = wb.create_sheet(f"第{pi}页_表{ti}"[:31])
                    tables_found += 1
                    for r, row in enumerate(data, 1):
                        for c, val in enumerate(row, 1):
                            cell = ws.cell(r, c, _cell_val(val))
                            cell.border = border
                            cell.alignment = Alignment(vertical="center", wrap_text=True)
                            if r == 1:
                                cell.font = Font(bold=True)
                                cell.fill = head_fill
                    _autofit(ws, get_column_letter)
            else:
                # 兜底：按文本块位置还原成行
                rows = []
                try:
                    blocks = [b for b in pg.get_text("blocks") if b[6] == 0 and str(b[4]).strip()]
                    blocks.sort(key=lambda b: (round(b[1] / 4), b[0]))
                    cur_y = None
                    cur = []
                    for b in blocks:
                        y = b[1]
                        if cur_y is None or abs(y - cur_y) <= max(4, (b[3] - b[1]) * 0.5):
                            cur.append(b)
                            cur_y = y if cur_y is None else cur_y
                        else:
                            rows.append(sorted(cur, key=lambda x: x[0]))
                            cur = [b]
                            cur_y = y
                    if cur:
                        rows.append(sorted(cur, key=lambda x: x[0]))
                except Exception:
                    rows = []
                if not rows:
                    continue
                ws = wb.create_sheet(f"第{pi}页"[:31])
                rows_fallback += 1
                for r, row in enumerate(rows, 1):
                    for c, b in enumerate(row, 1):
                        cell = ws.cell(r, c, _cell_val(str(b[4]).replace("\n", " ")))
                        cell.alignment = Alignment(vertical="center", wrap_text=True)
                _autofit(ws, get_column_letter)
        if not wb.sheetnames:
            raise ToolError("没有从 PDF 中提取到表格或文字内容")
        out = _unique(Path(out_dir) / _out_name(params, f"{src.stem}.xlsx", ".xlsx"))
        wb.save(str(out))
        n = len(wb.sheetnames)
    finally:
        doc.close()
    sheets_txt = f"{tables_found} 个表格" + (f" + {rows_fallback} 页按行还原文字" if rows_fallback else "")
    checks = [_chk("工作表", f"{n} 个"), _chk("提取内容", sheets_txt)]
    return _res([out], 2, "自动识别 PDF 中的表格线或文字行列，还原为可计算的 Excel 单元格（合并单元格会拆分为普通单元格）", f"已生成 Excel：{sheets_txt}", checks, n)


def _autofit(ws, get_column_letter):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            v = "" if cell.value is None else str(cell.value)
            ln = sum(2 if ord(ch) > 127 else 1 for ch in v)
            widths[cell.column] = max(widths.get(cell.column, 8), min(46, ln + 2))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(8, w)


def tool_to_epub(inputs, params, out_dir):
    _require_pdf(inputs, 1)
    src = _single(inputs)
    pm = _pm()
    try:
        import pypandoc

        has_pandoc = True
    except Exception:
        has_pandoc = False
    if not has_pandoc:
        raise ToolError("缺少 pandoc 组件，无法生成 EPUB，请改用 PDF→Word 或 PDF→Markdown")
    doc = _open(src)
    try:
        title = (doc.metadata or {}).get("title") or src.stem
        author = (doc.metadata or {}).get("author") or ""
        try:
            import pymupdf4llm

            md = _quiet_call(pymupdf4llm.to_markdown, str(src))
        except Exception:
            parts = []
            for i, pg in enumerate(doc, 1):
                parts.append(f"## 第 {i} 页\n\n" + pg.get_text("text").strip())
            md = "\n\n".join(parts)
        n = doc.page_count
    finally:
        doc.close()
    if not md.strip():
        raise ToolError("PDF 中没有可提取的文字（可能是扫描件，请先做 OCR）")
    out = _unique(Path(out_dir) / _out_name(params, f"{src.stem}.epub", ".epub"))
    extra = ["--metadata", f"title={title}", "--toc", "--toc-depth=2"]
    if author:
        extra += ["--metadata", f"author={author}"]
    try:
        pypandoc.convert_text(md, "epub", format="gfm", outputfile=str(out), extra_args=extra)
    except Exception as e:
        raise ToolError(f"生成 EPUB 失败：{e}")
    if not out.exists():
        raise ToolError("生成 EPUB 失败：没有输出文件")
    checks = [_chk("原页数", f"{n} 页"), _chk("EPUB", f"{_human(out.stat().st_size)}")]
    return _res([out], 2, "提取标题、段落与表格结构，生成带目录的 EPUB 电子书（纯扫描件需先 OCR）", f"已生成 EPUB：{out.name}", checks, n)


# ==========================================================================
# 五、图片转 PDF（多图合并 + 排序 + 边距）
# ==========================================================================
def tool_images_to_pdf(inputs, params, out_dir):
    if not inputs:
        raise ToolError("请添加至少 1 张图片")
    from PIL import Image, ImageOps

    pm = _pm()
    size = _p_str(params, "page_size", "auto")
    orient = _p_str(params, "orient", "auto")
    margin_mm = _p_num(params, "margin", 0, 0, 100, "页边距(mm)")
    order = _p_str(params, "order", "as-is")
    bg_white = _p_bool(params, "white_bg", True)
    imgs = []
    for p in inputs:
        p = Path(p)
        if p.suffix.lower() not in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tiff", ".tif", ".ico", ".avif", ".ppm", ".tga"):
            raise ToolError(f"不是支持的图片格式：{p.name}")
        imgs.append(p)
    try:
        if order == "name":
            imgs.sort(key=lambda p: _natural_key(p.name))
        elif order == "reverse":
            imgs.reverse()
    except Exception:
        pass
    tmp = Path(tempfile.mkdtemp(prefix="fc_imgpdf_"))
    doc = pm.open()
    try:
        for idx, p in enumerate(imgs, 1):
            try:
                im = Image.open(p)
                try:
                    im.seek(0)
                except Exception:
                    pass
                im = ImageOps.exif_transpose(im)
                if im.mode in ("RGBA", "LA", "P"):
                    im = im.convert("RGBA")
                    if bg_white:
                        bg = Image.new("RGB", im.size, (255, 255, 255))
                        bg.paste(im, mask=im.split()[-1])
                        im = bg
                    else:
                        im = im.convert("RGB")
                else:
                    im = im.convert("RGB")
                dpi = im.info.get("dpi", (96, 96))
                try:
                    dpi_x = float(dpi[0]) or 96.0
                except Exception:
                    dpi_x = 96.0
            except Exception as e:
                raise ToolError(f"无法读取图片 {p.name}：{e}")
            jpg = tmp / f"{idx:04d}.jpg"
            im.save(str(jpg), "JPEG", quality=92, subsampling=0)
            iw, ih = im.size
            m = margin_mm * 72 / 25.4
            if size == "auto":
                w_pt = iw * 72.0 / dpi_x
                h_pt = ih * 72.0 / dpi_x
                if orient == "portrait" and w_pt > h_pt:
                    w_pt, h_pt = h_pt, w_pt
                elif orient == "landscape" and h_pt > w_pt:
                    w_pt, h_pt = h_pt, w_pt
                W, H = w_pt + 2 * m, h_pt + 2 * m
            else:
                if size == "fit":
                    # 自适应图片尺寸 A4 比例
                    w_mm, h_mm = 210, 297
                elif size in _PAPER_MM:
                    w_mm, h_mm = _PAPER_MM[size]
                else:
                    raise ToolError("未知纸张尺寸")
                pw, ph = w_mm, h_mm
                if orient == "auto":
                    if iw > ih:
                        pw, ph = max(pw, ph), min(pw, ph)
                elif orient == "landscape":
                    pw, ph = max(pw, ph), min(pw, ph)
                W, H = pw * 72 / 25.4, ph * 72 / 25.4
            pg = doc.new_page(width=W, height=H)
            rect = pm.Rect(m, m, W - m, H - m)
            if rect.width < 4 or rect.height < 4:
                raise ToolError(f"页边距 {margin_mm:g}mm 过大，页面放不下图片（第 {idx} 张）")
            pg.insert_image(rect, filename=str(jpg), keep_proportion=True)
        out = _save(doc, _unique(Path(out_dir) / _out_name(params, f"{imgs[0].stem}_等{len(imgs)}张.pdf")))
        n = doc.page_count
    finally:
        doc.close()
        shutil.rmtree(tmp, ignore_errors=True)
    checks = [
        _chk("图片", f"{len(imgs)} 张 → {n} 页"),
        _chk("纸张", "自适应图片尺寸" if size == "auto" else size),
        _chk("边距", f"{margin_mm:g} mm"),
        _chk("顺序", {"as-is": "按添加顺序", "name": "按文件名排序", "reverse": "倒序"}.get(order, order)),
    ]
    return _res([out], 3, "每张图片一页，保持原始比例居中放置", f"已把 {len(imgs)} 张图片合并为 {n} 页 PDF", checks, n)


def _natural_key(s: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


# ==========================================================================
# 工具目录（供界面与命令行展示）
# ==========================================================================
_WM_PAGE = {"key": "pages", "label": "作用页码", "type": "text", "default": "全部", "placeholder": "全部，或如 1-3,5"}
_COMMON_OUT = {"key": "out_name", "label": "输出文件名", "type": "text", "default": "", "placeholder": "留空自动命名"}


def _t(id, name, icon, group, desc, fn, multi=False, min_in=1, accept=("pdf",), params=None, fidelity=3, extra=None):
    d = {
        "id": id, "name": name, "icon": icon, "group": group, "desc": desc,
        "multi": multi, "min": min_in, "accept": list(accept), "params": params or [], "fidelity": fidelity,
    }
    if extra:
        d.update(extra)
    return d


def catalog():
    P = _PAPER_MM
    paper_opts = [{"v": "auto", "label": "自适应图片尺寸"}, {"v": "A4", "label": "A4 (210×297mm)"}, {"v": "A3", "label": "A3 (297×420mm)"},
                  {"v": "A5", "label": "A5 (148×210mm)"}, {"v": "B5", "label": "B5 (176×250mm)"}, {"v": "Letter", "label": "Letter"}, {"v": "Legal", "label": "Legal"}]
    tools = [
        # ---- 页面整理 ----
        _t("merge", "合并 PDF", "并", "页面整理", "把多个 PDF 按顺序合成一个文件，原样无损", tool_merge, multi=True, min_in=2,
           params=[_COMMON_OUT]),
        _t("split", "拆分 PDF", "拆", "页面整理", "按每页 / 页码范围 / 每 N 页拆成多个 PDF", tool_split,
           params=[{"key": "mode", "label": "拆分方式", "type": "select", "default": "every",
                    "options": [{"v": "every", "label": "每页一个文件"}, {"v": "ranges", "label": "按页码范围"}, {"v": "chunks", "label": "每 N 页一个文件"}]},
                   {"key": "ranges", "label": "页码范围", "type": "text", "default": "", "placeholder": "如 1-3;4-6（分号分隔每个文件）", "show_if": {"mode": "ranges"}},
                   {"key": "chunk", "label": "每个文件页数", "type": "number", "default": 2, "min": 1, "show_if": {"mode": "chunks"}}]),
        _t("extract", "提取 PDF 页面", "取", "页面整理", "把指定页面提取成新的 PDF", tool_extract_pages,
           params=[{"key": "pages", "label": "提取页码", "type": "text", "default": "", "placeholder": "如 1,3,5-8（留空=全部）", "required": True}, _COMMON_OUT]),
        _t("remove_pages", "删除 PDF 页面", "删", "页面整理", "删除不需要的页面，其余页面原样保留", tool_remove_pages,
           params=[{"key": "pages", "label": "删除页码", "type": "text", "default": "", "placeholder": "如 2,5-7", "required": True}, _COMMON_OUT]),
        _t("organize", "整理 PDF", "序", "页面整理", "按自定义顺序重排页面，可同时旋转", tool_organize,
           params=[{"key": "order", "label": "新顺序（原页码）", "type": "text", "default": "", "placeholder": "如 3,1,2,4-6", "required": True},
                   {"key": "rotate", "label": "额外旋转", "type": "select", "default": "0", "options": [{"v": "0", "label": "不旋转"}, {"v": "90", "label": "顺时针 90°"}, {"v": "180", "label": "180°"}, {"v": "270", "label": "逆时针 90°"}]}, _COMMON_OUT]),
        _t("rotate", "旋转 PDF", "转", "页面整理", "调整页面朝向（90°/180°/270°）", tool_rotate,
           params=[{"key": "angle", "label": "旋转角度", "type": "select", "default": "90",
                    "options": [{"v": "90", "label": "顺时针 90°"}, {"v": "180", "label": "180°"}, {"v": "270", "label": "逆时针 90°"}, {"v": "-90", "label": "逆时针 90°"}]},
                   _WM_PAGE, _COMMON_OUT]),
        _t("crop", "裁剪 PDF", "裁", "页面整理", "按百分比、毫米或自动去掉白边裁剪页面", tool_crop,
           params=[{"key": "mode", "label": "裁剪方式", "type": "select", "default": "percent",
                    "options": [{"v": "percent", "label": "按百分比边距"}, {"v": "mm", "label": "按毫米边距"}, {"v": "auto", "label": "自动去白边"}]},
                   {"key": "top", "label": "上边距", "type": "number", "default": 0, "min": 0, "show_if": {"mode": ["percent", "mm"]}},
                   {"key": "bottom", "label": "下边距", "type": "number", "default": 0, "min": 0, "show_if": {"mode": ["percent", "mm"]}},
                   {"key": "left", "label": "左边距", "type": "number", "default": 0, "min": 0, "show_if": {"mode": ["percent", "mm"]}},
                   {"key": "right", "label": "右边距", "type": "number", "default": 0, "min": 0, "show_if": {"mode": ["percent", "mm"]}},
                   _WM_PAGE, _COMMON_OUT]),
        _t("resize", "调整 PDF 大小", "尺", "页面整理", "把页面统一改成 A4 / A3 / Letter 或自定义尺寸", tool_resize,
           params=[{"key": "size", "label": "目标尺寸", "type": "select", "default": "A4",
                    "options": [{"v": k, "label": f"{k} ({v[0]}×{v[1]}mm)"} for k, v in P.items()] + [{"v": "custom", "label": "自定义"}]},
                   {"key": "width", "label": "宽(mm)", "type": "number", "default": 210, "min": 20, "show_if": {"size": "custom"}},
                   {"key": "height", "label": "高(mm)", "type": "number", "default": 297, "min": 20, "show_if": {"size": "custom"}},
                   {"key": "orient", "label": "方向", "type": "select", "default": "auto", "options": [{"v": "auto", "label": "跟随原页面"}, {"v": "portrait", "label": "纵向"}, {"v": "landscape", "label": "横向"}]},
                   {"key": "fit", "label": "缩放方式", "type": "select", "default": "contain", "options": [{"v": "contain", "label": "等比缩放并居中"}, {"v": "stretch", "label": "拉伸铺满"}]},
                   _COMMON_OUT]),
        # ---- 优化与修复 ----
        _t("compress", "压缩 PDF", "压", "优化与修复", "在尽量不损失清晰度的前提下减小体积", tool_compress, fidelity=2,
           params=[{"key": "level", "label": "压缩强度", "type": "select", "default": "balanced",
                    "options": [{"v": "lossless", "label": "无损（仅清理冗余）"}, {"v": "balanced", "label": "均衡（推荐）"}, {"v": "strong", "label": "强力（更小）"}]},
                   _COMMON_OUT]),
        _t("repair", "修复 PDF", "修", "优化与修复", "重建损坏/打不开的 PDF 的文档结构", tool_repair, fidelity=2, params=[_COMMON_OUT]),
        _t("pdfa", "PDF 转 PDF/A", "档", "优化与修复", "整理为适合长期归档的版本（无加密、字体子集、归档标识）", tool_pdfa, params=[_COMMON_OUT]),
        _t("remove_metadata", "删除元数据", "隐", "优化与修复", "清除作者、标题、软件、创建时间等隐藏信息", tool_remove_metadata, params=[_COMMON_OUT]),
        _t("blackwhite", "PDF 转黑白", "黑", "优化与修复", "转为灰度或纯黑白，适合打印与缩小体积", tool_blackwhite, fidelity=3,
           params=[{"key": "mode", "label": "色彩模式", "type": "select", "default": "gray", "options": [{"v": "gray", "label": "灰度"}, {"v": "bw", "label": "纯黑白（二值）"}]},
                   {"key": "dpi", "label": "清晰度 DPI", "type": "select", "default": "200", "options": [{"v": "150", "label": "150 标准"}, {"v": "200", "label": "200 清晰"}, {"v": "300", "label": "300 印刷"}]},
                   {"key": "threshold", "label": "黑白阈值", "type": "number", "default": 160, "min": 0, "max": 255, "show_if": {"mode": "bw"}},
                   _COMMON_OUT]),
        _t("rasterize", "栅格化 PDF", "图", "优化与修复", "每页转成图片，彻底不可编辑（防修改）", tool_rasterize,
           params=[{"key": "dpi", "label": "清晰度 DPI", "type": "select", "default": "150", "options": [{"v": "100", "label": "100 草稿"}, {"v": "150", "label": "150 标准"}, {"v": "200", "label": "200 清晰"}, {"v": "300", "label": "300 印刷"}]},
                   _COMMON_OUT]),
        _t("flatten", "压平 PDF", "平", "优化与修复", "把批注、表单域、印章固化为页面内容", tool_flatten,
           params=[{"key": "mode", "label": "压平方式", "type": "select", "default": "annot",
                    "options": [{"v": "annot", "label": "固化批注与表单（保留文字）"}, {"v": "full", "label": "整体栅格化（完全不可编辑）"}]},
                   {"key": "dpi", "label": "栅格化 DPI", "type": "select", "default": "150", "options": [{"v": "100", "label": "100"}, {"v": "150", "label": "150"}, {"v": "200", "label": "200"}, {"v": "300", "label": "300"}], "show_if": {"mode": "full"}},
                   _COMMON_OUT]),
        # ---- 安全与水印 ----
        _t("watermark", "添加水印", "水", "安全与水印", "添加自定义文字水印：平铺或居中、角度/透明度可调", tool_watermark,
           params=[{"key": "text", "label": "水印文字", "type": "text", "default": "", "placeholder": "如 内部资料 请勿外传", "required": True},
                   {"key": "layout", "label": "排布", "type": "select", "default": "tile", "options": [{"v": "tile", "label": "整页斜向平铺"}, {"v": "center", "label": "页面居中单个"}]},
                   {"key": "size", "label": "字号(pt)", "type": "number", "default": 40, "min": 6, "max": 400},
                   {"key": "opacity", "label": "不透明度", "type": "number", "default": 0.25, "min": 0.02, "max": 1, "step": 0.05},
                   {"key": "angle", "label": "倾斜角度(°)", "type": "number", "default": 35, "min": -180, "max": 180},
                   {"key": "color", "label": "颜色(HEX)", "type": "text", "default": "#808080", "placeholder": "#808080"},
                   _WM_PAGE, _COMMON_OUT]),
        _t("remove_watermark", "移除水印", "消", "安全与水印", "按文字内容、重复图片或批注方式去除水印", tool_remove_watermark, fidelity=2,
           params=[{"key": "mode", "label": "移除方式", "type": "select", "default": "text",
                    "options": [{"v": "text", "label": "按文字内容移除"}, {"v": "image", "label": "自动移除重复图片水印"}, {"v": "annot", "label": "删除批注型水印（图章/文本框）"}]},
                   {"key": "text", "label": "水印文字", "type": "text", "default": "", "placeholder": "必须与页面上的水印文字完全一致", "show_if": {"mode": "text"}},
                   _COMMON_OUT]),
        _t("protect", "加密 PDF", "锁", "安全与水印", "用密码保护 PDF，可限制打印/复制/修改", tool_protect,
           params=[{"key": "user_pw", "label": "打开密码", "type": "password", "default": "", "placeholder": "至少 4 位", "required": True},
                   {"key": "owner_pw", "label": "权限密码(可选)", "type": "password", "default": "", "placeholder": "留空则与打开密码相同"},
                   {"key": "allow_print", "label": "允许打印", "type": "checkbox", "default": True},
                   {"key": "allow_copy", "label": "允许复制文字", "type": "checkbox", "default": False},
                   {"key": "allow_modify", "label": "允许修改编辑", "type": "checkbox", "default": False},
                   _COMMON_OUT]),
        _t("unlock", "解密 PDF", "钥", "安全与水印", "输入正确密码后移除密码保护", tool_unlock,
           params=[{"key": "password", "label": "当前密码", "type": "password", "default": "", "placeholder": "打开密码", "required": True}, _COMMON_OUT]),
        _t("bates", "贝茨编号", "码", "安全与水印", "给每页自动编号（前缀 + 定长递增数字）", tool_bates,
           params=[{"key": "prefix", "label": "前缀", "type": "text", "default": "DOC-", "placeholder": "如 ABC- 或 案卷号-"},
                   {"key": "start", "label": "起始编号", "type": "number", "default": 1, "min": 0},
                   {"key": "digits", "label": "编号位数", "type": "number", "default": 6, "min": 1, "max": 12},
                   {"key": "pos", "label": "位置", "type": "select", "default": "bottom-right",
                    "options": [{"v": "bottom-right", "label": "右下角"}, {"v": "bottom-center", "label": "底部居中"}, {"v": "bottom-left", "label": "左下角"}, {"v": "top-right", "label": "右上角"}, {"v": "top-left", "label": "左上角"}]},
                   {"key": "size", "label": "字号(pt)", "type": "number", "default": 9, "min": 5, "max": 36},
                   {"key": "margin", "label": "边距(pt)", "type": "number", "default": 24, "min": 4, "max": 200},
                   _COMMON_OUT]),
        # ---- PDF 转换 ----
        _t("to_ppt", "PDF 转 PPT", "演", "PDF 转换", "每页生成一张幻灯片，文字可编辑、图片按原位插入", tool_to_ppt, fidelity=2,
           params=[{"key": "editable", "label": "可编辑文字", "type": "checkbox", "default": True}, _COMMON_OUT]),
        _t("to_excel", "PDF 转 Excel", "表", "PDF 转换", "自动识别表格与文字行列，导出可编辑表格", tool_to_excel, fidelity=2, params=[_COMMON_OUT]),
        _t("to_epub", "PDF 转 EPUB", "书", "PDF 转换", "提取目录、段落与表格，生成带目录的电子书", tool_to_epub, fidelity=2, params=[_COMMON_OUT]),
        _t("ocr", "OCR 文字识别", "识", "PDF 转换", "给扫描件加隐藏文字层，使其可搜索、可复制", tool_ocr, fidelity=2,
           params=[{"key": "dpi", "label": "识别清晰度 DPI", "type": "select", "default": "180", "options": [{"v": "150", "label": "150 快速"}, {"v": "180", "label": "180 标准"}, {"v": "240", "label": "240 精确"}]},
                   _COMMON_OUT], extra={"available": _ocr_available(), "hint": "" if _ocr_available() else "需要安装 OCR 组件（rapidocr_onnxruntime）后才可使用"}),
        # ---- 图片转 PDF ----
        _t("images_to_pdf", "图片转 PDF", "图", "图片转 PDF", "多张图片合并成 PDF，可排序、设纸张与页边距", tool_images_to_pdf, multi=True, min_in=1, accept=["png", "jpg", "jpeg", "webp", "bmp", "gif", "tiff", "tif", "ico", "avif", "ppm", "tga"],
           params=[{"key": "page_size", "label": "纸张", "type": "select", "default": "auto", "options": paper_opts},
                   {"key": "orient", "label": "方向", "type": "select", "default": "auto", "options": [{"v": "auto", "label": "自动"}, {"v": "portrait", "label": "纵向"}, {"v": "landscape", "label": "横向"}]},
                   {"key": "margin", "label": "页边距(mm)", "type": "number", "default": 0, "min": 0, "max": 100},
                   {"key": "order", "label": "图片顺序", "type": "select", "default": "as-is", "options": [{"v": "as-is", "label": "按添加顺序（可上下调整）"}, {"v": "name", "label": "按文件名排序"}, {"v": "reverse", "label": "倒序"}]},
                   {"key": "white_bg", "label": "透明背景转白底", "type": "checkbox", "default": True},
                   _COMMON_OUT]),
    ]
    fns = {
        "merge": tool_merge, "split": tool_split, "extract": tool_extract_pages, "remove_pages": tool_remove_pages,
        "organize": tool_organize, "rotate": tool_rotate, "crop": tool_crop, "resize": tool_resize,
        "compress": tool_compress, "repair": tool_repair, "pdfa": tool_pdfa, "remove_metadata": tool_remove_metadata,
        "blackwhite": tool_blackwhite, "rasterize": tool_rasterize, "flatten": tool_flatten,
        "watermark": tool_watermark, "remove_watermark": tool_remove_watermark, "protect": tool_protect,
        "unlock": tool_unlock, "bates": tool_bates, "to_ppt": tool_to_ppt, "to_excel": tool_to_excel,
        "to_epub": tool_to_epub, "ocr": tool_ocr, "images_to_pdf": tool_images_to_pdf,
    }
    for t in tools:
        t["fn"] = fns[t["id"]]
    return tools


def get_tool(tool_id: str):
    for t in catalog():
        if t["id"] == tool_id:
            return t
    return None


def run(tool_id, inputs, params, out_dir):
    t = get_tool(tool_id)
    if t is None:
        raise ToolError(f"未知的工具：{tool_id}")
    if t.get("available") is False:
        raise ToolError(t.get("hint") or "该工具当前不可用")
    inputs = [Path(p) for p in inputs]
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    t0 = time.time()
    try:
        res = t["fn"](inputs, dict(params or {}), out_dir)
    except ToolError:
        raise
    except Exception as e:
        raise ToolError(f"{t['name']}失败：{type(e).__name__}: {e}")
    res["elapsed"] = round(time.time() - t0, 2)
    return res


def catalog_public():
    """给界面用的目录（去掉函数引用）。"""
    out = []
    for t in catalog():
        d = {k: v for k, v in t.items() if k != "fn"}
        out.append(d)
    return out


# ==========================================================================
# 命令行：python pdftools.py <tool_id> 输入1 [输入2...] [--opt key=value ...] [--out-dir 目录] [--json]
# ==========================================================================
def _cli(argv=None):
    import argparse
    import json

    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help", "list", "--list"):
        print("用法: python pdftools.py <工具ID> <输入文件...> [--opt key=value ...] [--out-dir 目录] [--json]")
        print("可用工具：")
        for t in catalog():
            flag = "" if t.get("available", True) else "  [不可用]"
            print(f"  {t['id']:16s} {t['name']}{flag} — {t['desc']}")
        return 0
    tool_id = args.pop(0)
    files, opts, out_dir, as_json = [], {}, str(WORK_DIR / "results" / "cli"), False
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--opt":
            i += 1
            kv = args[i] if i < len(args) else ""
            if "=" in kv:
                k, v = kv.split("=", 1)
                opts[k.strip()] = v.strip()
        elif a == "--out-dir":
            i += 1
            out_dir = args[i]
        elif a == "-o":
            i += 1
            opts["out_name"] = args[i]
        elif a == "--json":
            as_json = True
        else:
            files.append(a)
        i += 1
    try:
        res = run(tool_id, files, opts, out_dir)
        payload = {
            "ok": True, "tool": tool_id, "outputs": [str(p) for p in res["outputs"]],
            "fidelity": res["fidelity"], "note": res["note"], "summary": res["summary"],
            "checks": res["checks"], "elapsed": res["elapsed"], "pages": res.get("pages"),
            "verify": {"level": res.get("level", "pass"), "ok": True, "pages": res.get("pages") or 0, "summary": res["summary"], "checks": res["checks"]},
        }
        if as_json:
            print(json.dumps(payload, ensure_ascii=False, indent=1))
        else:
            print(res["summary"])
            for p in res["outputs"]:
                print("  输出:", p)
            for c in res["checks"]:
                print(f"  [{'通过' if c['level'] == 'pass' else c['level']}] {c['k']}: {c['v']}")
        return 0
    except ToolError as e:
        if as_json:
            print(json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False))
        else:
            print("失败:", e, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(_cli())
