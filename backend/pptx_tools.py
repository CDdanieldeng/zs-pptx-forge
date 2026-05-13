"""PPTX unpack/edit/repack helpers and preview rendering.

Semantic editing functions use lxml to directly manipulate slide XML,
avoiding fragile string-matching on raw XML.
"""

from __future__ import annotations

import copy
import io
import json
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import defusedxml.ElementTree as _safe_ET
from lxml import etree

# ---------------------------------------------------------------------------
# XML namespace constants
# ---------------------------------------------------------------------------
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_A = f"{{{NS_A}}}"
_P = f"{{{NS_P}}}"

# ---------------------------------------------------------------------------
# Session registry
# ---------------------------------------------------------------------------
_sessions: dict[str, dict[str, str]] = {}


def register_session(session_id: str, work_dir: str, preview_dir: str) -> None:
    _sessions[session_id] = {"work_dir": work_dir, "preview_dir": preview_dir}


def unregister_session(session_id: str) -> None:
    _sessions.pop(session_id, None)


def _session_paths(session_id: str) -> tuple[str, str]:
    data = _sessions.get(session_id)
    if not data:
        raise ValueError(f"未知会话: {session_id}")
    return data["work_dir"], data["preview_dir"]


def _slides_dir(work_dir: str) -> Path:
    return Path(work_dir) / "ppt" / "slides"


_SLIDE_NAME_RE = re.compile(r"^slide\d+\.xml$", re.IGNORECASE)


def _valid_slide_name(slide_name: str) -> bool:
    return bool(_SLIDE_NAME_RE.match(slide_name))


def _slide_path(session_id: str, slide_name: str) -> Path:
    if not _valid_slide_name(slide_name):
        raise ValueError(f"非法的 slide 文件名: {slide_name}")
    work_dir, _ = _session_paths(session_id)
    path = _slides_dir(work_dir) / slide_name
    if not path.is_file():
        raise FileNotFoundError(f"找不到 {slide_name}")
    return path


# ---------------------------------------------------------------------------
# Low-level XML helpers
# ---------------------------------------------------------------------------

def _parse(path: Path) -> etree._ElementTree:
    return etree.parse(str(path))


def _write(tree: etree._ElementTree, path: Path) -> None:
    etree.cleanup_namespaces(tree.getroot())
    xml_bytes = etree.tostring(
        tree.getroot(),
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )
    path.write_bytes(xml_bytes)


def _hex(color: str) -> str:
    """Normalize hex color string: strip # and upper-case."""
    return color.upper().lstrip("#")


def _apply_solid_fill(rpr: etree._Element, color_hex: str) -> None:
    """Set solidFill on an rPr/tcPr element, removing existing fill children."""
    for child in list(rpr):
        local = etree.QName(child).localname
        if local in ("solidFill", "gradFill", "noFill", "pattFill", "blipFill"):
            rpr.remove(child)
    solid = etree.SubElement(rpr, f"{_A}solidFill")
    srgb = etree.SubElement(solid, f"{_A}srgbClr")
    srgb.set("val", color_hex)


def _get_or_create_rpr(r_elem: etree._Element) -> etree._Element:
    rpr = r_elem.find(f"{_A}rPr")
    if rpr is None:
        rpr = etree.Element(f"{_A}rPr")
        r_elem.insert(0, rpr)
    return rpr


def _is_title_shape(sp: etree._Element) -> bool:
    ph = sp.find(f".//{_P}ph")
    return ph is not None and ph.get("type", "") in ("title", "ctrTitle")


def _is_body_shape(sp: etree._Element) -> bool:
    ph = sp.find(f".//{_P}ph")
    if ph is None:
        return True  # no placeholder → treat as body
    return ph.get("type", "") not in ("title", "ctrTitle")


def _all_run_elements(root: etree._Element) -> list[etree._Element]:
    """Return all <a:r> and <a:endParaRPr> elements in the tree."""
    runs = root.findall(f".//{_A}r")
    end_rprs = root.findall(f".//{_A}endParaRPr")
    return runs, end_rprs


# ---------------------------------------------------------------------------
# Slide listing (existing, kept as-is)
# ---------------------------------------------------------------------------

def list_slides(session_id: str) -> list[str]:
    """列出幻灯片 XML 文件名列表。"""
    work_dir, _ = _session_paths(session_id)
    sdir = _slides_dir(work_dir)
    if not sdir.is_dir():
        return []
    names = [p.name for p in sdir.iterdir() if p.is_file() and _valid_slide_name(p.name)]

    def slide_key(n: str) -> int:
        return int(re.search(r"\d+", n).group())

    return sorted(names, key=slide_key)


# ---------------------------------------------------------------------------
# Layer 0: raw read/edit (kept as internal fallback, not exposed as agent tools)
# ---------------------------------------------------------------------------

def read_slide(session_id: str, slide_name: str) -> str:
    path = _slide_path(session_id, slide_name)
    return path.read_text(encoding="utf-8")


def edit_slide(session_id: str, slide_name: str, old_str: str, new_str: str) -> str:
    if not old_str:
        return "失败：old_str 不能为空"
    path = _slide_path(session_id, slide_name)
    original = path.read_text(encoding="utf-8")
    if old_str not in original:
        return "失败：未找到匹配的 old_str"
    updated = original.replace(old_str, new_str)
    try:
        _safe_ET.parse(io.StringIO(updated))
    except Exception as e:
        return f"失败：替换后 XML 无效（已回滚）：{e}"
    path.write_text(updated, encoding="utf-8")
    return "成功：已写入修改"


# ---------------------------------------------------------------------------
# Layer 1: get_slide_info
# ---------------------------------------------------------------------------

def get_slide_info(session_id: str, slide_name: str) -> str:
    """返回幻灯片结构摘要（形状、表格、背景色），JSON 字符串。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    spTree = root.find(f".//{_P}spTree")
    if spTree is None:
        return json.dumps({"error": "找不到 spTree"}, ensure_ascii=False)

    shapes: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    table_idx = 0

    for elem in spTree:
        tag = etree.QName(elem).localname

        if tag == "sp":
            cNvPr = elem.find(f".//{_P}cNvPr")
            name = cNvPr.get("name", "") if cNvPr is not None else ""
            ph = elem.find(f".//{_P}ph")
            ph_type = ph.get("type", "body") if ph is not None else "body"

            texts = [t.text for t in elem.findall(f".//{_A}t") if t.text]
            text = "".join(texts)[:300]

            xfrm = elem.find(f".//{_A}xfrm")
            pos: dict[str, Any] = {}
            if xfrm is not None:
                off = xfrm.find(f"{_A}off")
                ext = xfrm.find(f"{_A}ext")
                if off is not None:
                    pos["x_cm"] = round(int(off.get("x", 0)) / 360000, 1)
                    pos["y_cm"] = round(int(off.get("y", 0)) / 360000, 1)
                if ext is not None:
                    pos["w_cm"] = round(int(ext.get("cx", 0)) / 360000, 1)
                    pos["h_cm"] = round(int(ext.get("cy", 0)) / 360000, 1)

            shapes.append({"name": name, "placeholder": ph_type, "text": text, "pos": pos})

        elif tag == "graphicFrame":
            cNvPr = elem.find(f".//{_P}cNvPr")
            name = cNvPr.get("name", "") if cNvPr is not None else ""
            tbl = elem.find(f".//{_A}tbl")
            if tbl is not None:
                rows_data: list[list[str]] = []
                for tr in tbl.findall(f"{_A}tr"):
                    row_data = []
                    for tc in tr.findall(f"{_A}tc"):
                        texts = [t.text for t in tc.findall(f".//{_A}t") if t.text]
                        row_data.append("".join(texts))
                    rows_data.append(row_data)
                tables.append({
                    "index": table_idx,
                    "name": name,
                    "rows": len(rows_data),
                    "cols": len(rows_data[0]) if rows_data else 0,
                    "data": rows_data,
                })
                table_idx += 1

    bg_color = "inherited"
    bg_pr = root.find(f".//{_P}bgPr")
    if bg_pr is not None:
        srgb = bg_pr.find(f".//{_A}srgbClr")
        if srgb is not None:
            bg_color = srgb.get("val", "unknown")

    result = {
        "slide": slide_name,
        "background": bg_color,
        "shapes": shapes,
        "tables": tables,
    }
    return json.dumps(result, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Layer 1: set_font_color
# ---------------------------------------------------------------------------

def set_font_color(session_id: str, slide_name: str, target: str, color_hex: str) -> str:
    """修改字体颜色。
    target: "title" | "body" | "all" | 某段具体文字内容
    color_hex: 如 "FF0000"（红色），可带 # 前缀
    """
    color_hex = _hex(color_hex)
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    count = 0

    if target in ("all", "title", "body"):
        for sp in root.findall(f".//{_P}sp"):
            if target == "title" and not _is_title_shape(sp):
                continue
            if target == "body" and not _is_body_shape(sp):
                continue
            for r in sp.findall(f".//{_A}r"):
                rpr = _get_or_create_rpr(r)
                _apply_solid_fill(rpr, color_hex)
                count += 1
            for end_rpr in sp.findall(f".//{_A}endParaRPr"):
                _apply_solid_fill(end_rpr, color_hex)
    else:
        # Find runs containing the target text
        for t_el in root.findall(f".//{_A}t"):
            if t_el.text and target in t_el.text:
                r = t_el.getparent()
                if r is not None and etree.QName(r).localname == "r":
                    rpr = _get_or_create_rpr(r)
                    _apply_solid_fill(rpr, color_hex)
                    count += 1

    if count == 0:
        return f"未找到目标（target='{target}'）"

    _write(tree, path)
    return f"成功：修改了 {count} 个文字段的颜色为 #{color_hex}"


# ---------------------------------------------------------------------------
# Layer 1: set_background_color
# ---------------------------------------------------------------------------

def set_background_color(session_id: str, slide_name: str, color_hex: str) -> str:
    """设置幻灯片背景色。color_hex 如 'ADD8E6'。"""
    color_hex = _hex(color_hex)
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    cSld = root.find(f"{_P}cSld")
    if cSld is None:
        return "失败：找不到 cSld 元素"

    # Remove existing background
    existing_bg = cSld.find(f"{_P}bg")
    if existing_bg is not None:
        cSld.remove(existing_bg)

    # Build new background
    bg = etree.Element(f"{_P}bg")
    bgPr = etree.SubElement(bg, f"{_P}bgPr")
    solidFill = etree.SubElement(bgPr, f"{_A}solidFill")
    srgbClr = etree.SubElement(solidFill, f"{_A}srgbClr")
    srgbClr.set("val", color_hex)
    etree.SubElement(bgPr, f"{_A}effectLst")

    # Insert before spTree
    spTree = cSld.find(f"{_P}spTree")
    if spTree is not None:
        idx = list(cSld).index(spTree)
        cSld.insert(idx, bg)
    else:
        cSld.insert(0, bg)

    _write(tree, path)
    return f"成功：背景颜色已设置为 #{color_hex}"


# ---------------------------------------------------------------------------
# Layer 1: replace_text
# ---------------------------------------------------------------------------

def replace_text(session_id: str, slide_name: str, old_text: str, new_text: str) -> str:
    """将幻灯片中所有匹配 old_text 的 <a:t> 内容替换为 new_text。"""
    if not old_text:
        return "失败：old_text 不能为空"
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    count = 0
    for t_el in root.findall(f".//{_A}t"):
        if t_el.text and old_text in t_el.text:
            t_el.text = t_el.text.replace(old_text, new_text)
            count += 1

    if count == 0:
        return f"未找到文字 '{old_text}'"

    _write(tree, path)
    return f"成功：替换了 {count} 处文字"


# ---------------------------------------------------------------------------
# Layer 2 helpers: table lookup
# ---------------------------------------------------------------------------

def _get_table(root: etree._Element, table_index: int) -> tuple[etree._Element | None, str]:
    tables = root.findall(f".//{_A}tbl")
    if table_index < 0 or table_index >= len(tables):
        return None, f"失败：找不到表格 index={table_index}（共 {len(tables)} 个表格）"
    return tables[table_index], ""


def _get_cell(tbl: etree._Element, row: int, col: int) -> tuple[etree._Element | None, str]:
    rows = tbl.findall(f"{_A}tr")
    if row < 0 or row >= len(rows):
        return None, f"失败：行索引 {row} 超出范围（共 {len(rows)} 行）"
    cols = rows[row].findall(f"{_A}tc")
    if col < 0 or col >= len(cols):
        return None, f"失败：列索引 {col} 超出范围（共 {len(cols)} 列）"
    return cols[col], ""


# ---------------------------------------------------------------------------
# Layer 2: set_table_cell_text
# ---------------------------------------------------------------------------

def set_table_cell_text(
    session_id: str, slide_name: str, table_index: int, row: int, col: int, text: str
) -> str:
    """修改表格单元格文字内容。table_index/row/col 均从 0 开始。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err
    tc, err = _get_cell(tbl, row, col)
    if err:
        return err

    t_els = tc.findall(f".//{_A}t")
    if t_els:
        t_els[0].text = text
        for t in t_els[1:]:
            t.text = ""
    else:
        # Build minimal run
        p = tc.find(f".//{_A}p")
        if p is None:
            txBody = tc.find(f".//{_A}txBody")
            if txBody is None:
                return "失败：单元格结构异常，找不到段落"
            p = etree.SubElement(txBody, f"{_A}p")
        r = etree.SubElement(p, f"{_A}r")
        t_el = etree.SubElement(r, f"{_A}t")
        t_el.text = text

    _write(tree, path)
    return f"成功：设置表格[{table_index}][{row},{col}] = '{text}'"


# ---------------------------------------------------------------------------
# Layer 2: set_table_cell_bg_color
# ---------------------------------------------------------------------------

def set_table_cell_bg_color(
    session_id: str, slide_name: str, table_index: int, row: int, col: int, color_hex: str
) -> str:
    """修改表格单元格背景色。color_hex 如 'FF0000'。"""
    color_hex = _hex(color_hex)
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err
    tc, err = _get_cell(tbl, row, col)
    if err:
        return err

    tcPr = tc.find(f"{_A}tcPr")
    if tcPr is None:
        tcPr = etree.SubElement(tc, f"{_A}tcPr")

    _apply_solid_fill(tcPr, color_hex)

    _write(tree, path)
    return f"成功：表格[{table_index}][{row},{col}] 背景色设为 #{color_hex}"


# ---------------------------------------------------------------------------
# Layer 2: add_table_row / delete_table_row
# ---------------------------------------------------------------------------

def add_table_row(session_id: str, slide_name: str, table_index: int) -> str:
    """在表格末尾添加一行（复制最后一行格式，清空内容）。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err

    rows = tbl.findall(f"{_A}tr")
    if not rows:
        return "失败：表格没有行"

    new_row = copy.deepcopy(rows[-1])
    for t in new_row.findall(f".//{_A}t"):
        t.text = ""

    tbl.append(new_row)
    _write(tree, path)
    return f"成功：表格[{table_index}] 已添加新行（现共 {len(rows)+1} 行）"


def delete_table_row(session_id: str, slide_name: str, table_index: int, row_index: int) -> str:
    """删除表格中指定行（0-indexed）。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err

    rows = tbl.findall(f"{_A}tr")
    if len(rows) <= 1:
        return "失败：表格只剩 1 行，无法删除"
    if row_index < 0 or row_index >= len(rows):
        return f"失败：行索引 {row_index} 超出范围（共 {len(rows)} 行）"

    tbl.remove(rows[row_index])
    _write(tree, path)
    return f"成功：表格[{table_index}] 已删除第 {row_index} 行（剩余 {len(rows)-1} 行）"


# ---------------------------------------------------------------------------
# Layer 2: add_table_col / delete_table_col
# ---------------------------------------------------------------------------

def add_table_col(session_id: str, slide_name: str, table_index: int) -> str:
    """在表格末尾添加一列（复制最后一列格式，清空内容）。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err

    tblGrid = tbl.find(f"{_A}tblGrid")
    if tblGrid is None:
        return "失败：找不到 tblGrid"
    gridCols = tblGrid.findall(f"{_A}gridCol")
    if not gridCols:
        return "失败：tblGrid 中没有列定义"

    new_grid_col = copy.deepcopy(gridCols[-1])
    tblGrid.append(new_grid_col)

    rows = tbl.findall(f"{_A}tr")
    for tr in rows:
        tcs = tr.findall(f"{_A}tc")
        if tcs:
            new_tc = copy.deepcopy(tcs[-1])
            for t in new_tc.findall(f".//{_A}t"):
                t.text = ""
            tr.append(new_tc)

    num_cols = len(gridCols) + 1
    _write(tree, path)
    return f"成功：表格[{table_index}] 已添加新列（现共 {num_cols} 列）"


def delete_table_col(session_id: str, slide_name: str, table_index: int, col_index: int) -> str:
    """删除表格中指定列（0-indexed）。"""
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    tbl, err = _get_table(root, table_index)
    if err:
        return err

    tblGrid = tbl.find(f"{_A}tblGrid")
    if tblGrid is None:
        return "失败：找不到 tblGrid"
    gridCols = tblGrid.findall(f"{_A}gridCol")
    if len(gridCols) <= 1:
        return "失败：表格只剩 1 列，无法删除"
    if col_index < 0 or col_index >= len(gridCols):
        return f"失败：列索引 {col_index} 超出范围（共 {len(gridCols)} 列）"

    tblGrid.remove(gridCols[col_index])

    rows = tbl.findall(f"{_A}tr")
    for tr in rows:
        tcs = tr.findall(f"{_A}tc")
        if col_index < len(tcs):
            tr.remove(tcs[col_index])

    _write(tree, path)
    return f"成功：表格[{table_index}] 已删除第 {col_index} 列（剩余 {len(gridCols)-1} 列）"


# ---------------------------------------------------------------------------
# Layer 2: move_shape
# ---------------------------------------------------------------------------

def _find_shape_elem(root: etree._Element, shape_name: str) -> etree._Element | None:
    """按名称查找形状（sp 或 graphicFrame）。也支持 placeholder type 如 'title'。"""
    # By cNvPr name
    for sp in root.findall(f".//{_P}sp"):
        cNvPr = sp.find(f".//{_P}cNvPr")
        if cNvPr is not None and cNvPr.get("name", "") == shape_name:
            return sp
        ph = sp.find(f".//{_P}ph")
        if ph is not None and ph.get("type", "") == shape_name:
            return sp
    for gf in root.findall(f".//{_P}graphicFrame"):
        cNvPr = gf.find(f".//{_P}cNvPr")
        if cNvPr is not None and cNvPr.get("name", "") == shape_name:
            return gf
    return None


def move_shape(
    session_id: str, slide_name: str, shape_name: str, dx_cm: float, dy_cm: float
) -> str:
    """将形状相对移动 dx_cm/dy_cm（单位：厘米，正值向右/向下）。
    shape_name 可以是形状名称（见 get_slide_info）或占位符类型如 'title'。
    """
    EMU_PER_CM = 360000
    path = _slide_path(session_id, slide_name)
    tree = _parse(path)
    root = tree.getroot()

    elem = _find_shape_elem(root, shape_name)
    if elem is None:
        return f"失败：找不到形状 '{shape_name}'，请先用 get_slide_info 查看形状名称"

    # sp uses <a:xfrm> inside spPr; graphicFrame uses <p:xfrm>
    xfrm = elem.find(f".//{_A}xfrm")
    if xfrm is None:
        xfrm = elem.find(f".//{_P}xfrm")
    if xfrm is None:
        return "失败：找不到位置元素 xfrm"

    off_tag = f"{_A}off"
    off = xfrm.find(off_tag)
    if off is None:
        return "失败：找不到偏移元素 off"

    x = int(off.get("x", 0)) + int(dx_cm * EMU_PER_CM)
    y = int(off.get("y", 0)) + int(dy_cm * EMU_PER_CM)
    off.set("x", str(max(0, x)))
    off.set("y", str(max(0, y)))

    _write(tree, path)
    return f"成功：形状 '{shape_name}' 移动了 (Δx={dx_cm}cm, Δy={dy_cm}cm)"


# ---------------------------------------------------------------------------
# Preview rendering & archive (unchanged)
# ---------------------------------------------------------------------------

def _zip_pptx(work_dir: str, dest_pptx: str) -> None:
    root = Path(work_dir)
    with zipfile.ZipFile(dest_pptx, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in root.rglob("*"):
            if path.is_dir():
                continue
            rel = path.relative_to(root).as_posix()
            if rel.startswith("_preview_output/"):
                continue
            zf.write(path, arcname=rel)


def render_preview(session_id: str) -> list[str]:
    """重新打包 PPTX，经 LibreOffice→PDF→pdftoppm 生成预览 JPEG，返回文件名列表。"""
    work_dir, preview_dir = _session_paths(session_id)
    soffice = os.getenv("SOFFICE_PATH", "soffice")
    pdftoppm = os.getenv("PDFTOPPM_PATH", "pdftoppm")

    out_dir = Path(preview_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob("slide*.jpg"):
        old.unlink()

    with tempfile.TemporaryDirectory() as td:
        pptx_path = Path(td) / "deck.pptx"
        pdf_path = Path(td) / "deck.pdf"
        _zip_pptx(work_dir, str(pptx_path))

        conv = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", td, str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if conv.returncode != 0:
            raise RuntimeError(
                f"LibreOffice 转换失败: {conv.stderr or conv.stdout or conv.returncode}"
            )
        if not pdf_path.is_file():
            candidates = list(Path(td).glob("*.pdf"))
            if not candidates:
                raise RuntimeError("未生成 PDF")
            pdf_path = candidates[0]

        prefix = Path(td) / "slide"
        try:
            ppm = subprocess.run(
                [pdftoppm, "-jpeg", "-r", "120", str(pdf_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=120,
            )
        except FileNotFoundError as e:
            raise RuntimeError(
                f"未找到 pdftoppm（{pdftoppm!r}）。macOS: brew install poppler；"
                "Ubuntu/Debian: sudo apt install poppler-utils"
            ) from e
        if ppm.returncode != 0:
            raise RuntimeError(f"pdftoppm 失败: {ppm.stderr or ppm.stdout}")

        jpgs = sorted(Path(td).glob("slide-*.jpg"))
        if not jpgs:
            jpgs = sorted(Path(td).glob("slide*.jpg"))

        result_names: list[str] = []
        for idx, src in enumerate(jpgs, start=1):
            dest_name = f"slide{idx}.jpg"
            shutil.copy2(src, out_dir / dest_name)
            result_names.append(dest_name)

        return result_names


def build_pptx_archive(session_id: str, dest_path: str) -> None:
    work_dir, _ = _session_paths(session_id)
    _zip_pptx(work_dir, dest_path)
