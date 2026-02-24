"""
WPS/Excel 表格读取模块
使用 win32com.client 读取当前打开的工作簿的所有信息：
- 单元格数据
- 边框样式
- 背景颜色
- 合并单元格等
"""
import json
import win32com.client as win32


def _color_to_hex(color_value: int) -> str:
    """
    将 Excel/WPS 的 Color 值转换为十六进制字符串
    Excel 使用 BGR 格式: B*256^2 + G*256 + R
    """
    if color_value is None or color_value in (-4142, 16777215, -16777216, -16777215):
        return "#FFFFFF"  # 无色/白色
    r = color_value & 0xFF
    g = (color_value >> 8) & 0xFF
    b = (color_value >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _get_border_info(border) -> dict:
    """获取单边边框信息"""
    if border is None:
        return {"style": "none", "color": None}
    try:
        line_style = getattr(border, "LineStyle", None)
        weight = getattr(border, "Weight", None)
        color = getattr(border, "Color", None)
        style_map = {
            -4142: "none",  # xlLineStyleNone
            1: "thin",     # xlContinuous
            2: "medium",
            3: "dashed",
            4: "dotted",
        }
        return {
            "style": style_map.get(line_style, str(line_style)),
            "weight": weight,
            "color": _color_to_hex(color) if color and color != -4142 else None,
        }
    except Exception:
        return {"style": "unknown", "color": None}


def get_excel_app(prefer_wps: bool = True):
    """
    获取 Excel/WPS 应用程序对象
    优先使用当前已打开的实例
    """
    app = None
    progs = ["Ket.Application", "wps.Application", "Excel.Application"] if prefer_wps else ["Excel.Application", "Ket.Application", "wps.Application"]
    for prog in progs:
        try:
            app = win32.GetActiveObject(prog)
            break
        except Exception:
            try:
                app = win32.Dispatch(prog)
                break
            except Exception:
                continue
    return app


def get_active_workbook(app=None):
    """获取当前活动工作簿"""
    if app is None:
        app = get_excel_app()
    if app is None:
        raise RuntimeError("无法连接 WPS 或 Excel，请确保已打开 WPS 表格或 Excel")
    wb = getattr(app, "ActiveWorkbook", None)
    if wb is None:
        raise RuntimeError("已连接到 WPS/Excel，但未检测到活动工作簿，请先打开目标 .xlsx 文件并置于当前窗口")
    return wb


def read_cell_detail(cell, row: int, col: int) -> dict:
    """
    读取单个单元格的完整信息
    """
    def col_letter(c):
        return "" if c <= 0 else col_letter((c - 1) // 26) + chr((c - 1) % 26 + 65)

    address = f"{col_letter(col)}{row}"

    # 值
    value = cell.Value
    if value is not None and hasattr(value, "strftime"):
        value = value.strftime("%Y-%m-%d %H:%M:%S")

    # 背景色
    try:
        interior = cell.Interior
        fill_color = _color_to_hex(interior.Color) if interior else "#FFFFFF"
    except Exception:
        fill_color = "#FFFFFF"

    # 边框
    borders = {}
    border_names = ["xlEdgeLeft", "xlEdgeTop", "xlEdgeBottom", "xlEdgeRight", "xlInsideVertical", "xlInsideHorizontal"]
    border_keys = ["left", "top", "bottom", "right", "inside_vertical", "inside_horizontal"]
    try:
        for name, key in zip(border_names, border_keys):
            border_obj = getattr(cell.Borders, name, None)
            if border_obj:
                borders[key] = _get_border_info(border_obj)
    except Exception:
        borders = {}

    # 合并区域
    merge_area = None
    is_merge_child = False # 新增标记
    try:
        if cell.MergeCells:
            ma_range = cell.MergeArea
            merge_area = ma_range.Address.replace("$", "")
            # 计算 TopLeft
            top_row = ma_range.Row
            top_col = ma_range.Column
            
            # 如果当前行列不是 TopLeft，标记为 child
            if row != top_row or col != top_col:
                is_merge_child = True
    except Exception:
        pass

    # 如果是合并区域的子单元格（被遮挡的部分），值通常为空，
    # 但我们显式标记它是 "merged_ghost"，提示模型跳过
    cell_type = "normal"
    if is_merge_child:
        cell_type = "merged_ghost" 

    return {
        "address": address,
        "row": row,
        "col": col,
        "value": value,
        "type": cell_type, # 新增字段告诉模型这是个幽灵格
        "fill_color": fill_color,
        "borders": borders,
        "merge_area": merge_area,
    }


def _merge_area_top_left(addr: str) -> str:
    """从合并区域地址提取左上角单元格，如 $B$1:$E$1 -> B1"""
    if not addr or "$" not in addr:
        return addr
    # 取第一个区域 $B$1:$E$1 中的 $B$1
    part = addr.split(":")[0].replace("$", "")
    return part


def get_workbook_sheet_meta(wb) -> dict:
    """读取工作簿中工作表数量与名称"""
    sheet_names = []
    for sheet in wb.Sheets:
        try:
            sheet_names.append(sheet.Name)
        except Exception:
            continue
    return {
        "workbook_name": wb.Name,
        "sheet_count": len(sheet_names),
        "sheet_names": sheet_names,
    }


def read_sheet_full(wb, sheet_name: str, max_rows: int = 1000, max_cols: int = 50) -> dict:
    """
    读取指定工作表的完整信息
    """
    result = {
        "workbook_name": wb.Name,
        "sheet": {},
    }
    sheet = wb.Sheets(sheet_name)
    used_range = sheet.UsedRange
    if used_range is None:
        result["sheet"] = {"name": sheet.Name, "cells": [], "used_range": None, "merged_ranges": []}
        return result

    last_row = min(used_range.Row + used_range.Rows.Count - 1, max_rows)
    last_col = min(used_range.Column + used_range.Columns.Count - 1, max_cols)
    start_row = used_range.Row
    start_col = used_range.Column

    cells = []
    seen_merge_topleft = set()
    merged_ranges = []
    for row in range(start_row, last_row + 1):
        row_data = []
        for col in range(start_col, last_col + 1):
            cell = sheet.Cells(row, col)
            cell_info = read_cell_detail(cell, row, col)
            ma = cell_info.get("merge_area")
            if ma:
                top_left = _merge_area_top_left(ma)
                cell_info["merge_area_top_left"] = top_left
                if top_left and top_left not in seen_merge_topleft:
                    seen_merge_topleft.add(top_left)
                    merged_ranges.append({"range": ma.replace("$", ""), "top_left": top_left})
            row_data.append(cell_info)
        cells.append(row_data)

    result["sheet"] = {
        "name": sheet.Name,
        "used_range": f"{start_row}:{last_row}, {start_col}:{last_col}",
        "cells": cells,
        "merged_ranges": merged_ranges,
    }
    return result


def read_active_workbook_meta_json() -> str:
    """
    读取当前活动工作簿，并返回工作簿名称、sheet 数量、sheet 名称列表
    """
    try:
        app = get_excel_app()
        wb = get_active_workbook(app)
        data = get_workbook_sheet_meta(wb)
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception as e:
        fallback = {
            "error": str(e),
            "source": "excel_workbook_meta",
        }
        return json.dumps(fallback, ensure_ascii=False, indent=2)


def read_active_sheet_json(sheet_name: str, max_rows: int = 500, max_cols: int = 30) -> str:
    """
    读取当前活动工作簿的指定 sheet，并返回单元格详情
    """
    try:
        app = get_excel_app()
        wb = get_active_workbook(app)
        data = read_sheet_full(wb, sheet_name=sheet_name, max_rows=max_rows, max_cols=max_cols)
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception as e:
        fallback = {
            "error": str(e),
            "requested_sheet": sheet_name,
            "source": "excel_sheet_detail",
        }
        try:
            fallback["available_sheets"] = get_workbook_sheet_meta(wb).get("sheet_names", [])
        except Exception:
            fallback["available_sheets"] = []
        return json.dumps(fallback, ensure_ascii=False, indent=2)


def _hex_to_word_color(hex_str: str) -> int:
    """十六进制颜色转 Word BGR 整型"""
    hex_str = hex_str.lstrip("#")
    r = int(hex_str[0:2], 16)
    g = int(hex_str[2:4], 16)
    b = int(hex_str[4:6], 16)
    return r + (g << 8) + (b << 16)


def _clean_word_cell_text(text: str) -> str:
    if text is None:
        return ""
    # Word 单元格通常以 "\r\x07" 结尾；保留正文换行，去除结束标记
    cleaned = str(text).replace("\r\x07", "").replace("\x07", "")
    cleaned = cleaned.replace("\r", "\n")
    return cleaned


def _normalize_word_write_text(text: str) -> str:
    """统一写入文本换行：外部用 \n，写入 Word 用 \r"""
    if text is None:
        return ""
    return str(text).replace("\r\n", "\n").replace("\n", "\r")


def _write_word_cell_text_preserve_layout(cell, value: str):
    """
    写入单元格正文但保留单元格结束标记，避免破坏表格结构。
    """
    rng = cell.Range.Duplicate
    raw = str(cell.Range.Text or "")
    trim = 2 if raw.endswith("\r\x07") else 1
    if rng.End - rng.Start >= trim:
        rng.End = rng.End - trim
    rng.Text = _normalize_word_write_text(value)


def _write_word_paragraph_text_preserve_layout(paragraph, value: str):
    """
    写入段落正文但保留段落结束符，尽量不影响段落格式。
    """
    rng = paragraph.Range.Duplicate
    raw = str(paragraph.Range.Text or "")
    if raw.endswith("\r") and rng.End > rng.Start:
        rng.End = rng.End - 1
    rng.Text = _normalize_word_write_text(value)


def get_word_app():
    """
    获取 Word/WPS 文字应用对象
    优先连接已打开实例，不存在时尝试启动
    """
    app = None
    for prog in ["Word.Application", "kwps.Application"]:
        try:
            app = win32.GetActiveObject(prog)
            break
        except Exception:
            try:
                app = win32.Dispatch(prog)
                break
            except Exception:
                continue
    return app


def get_active_document(app=None):
    """获取当前活动 Word 文档"""
    if app is None:
        app = get_word_app()
    if app is None:
        raise RuntimeError("无法连接 Word/WPS 文字，请确保已打开 Word 文档")
    doc = getattr(app, "ActiveDocument", None)
    if doc is None:
        raise RuntimeError("已连接 Word/WPS 文字，但未检测到活动文档，请先打开目标 Word 文件并置于当前窗口")
    return doc


def _ensure_valid_table_index(doc, table_index: int):
    table_count = doc.Tables.Count
    if table_count <= 0:
        raise RuntimeError("当前文档中没有可读取的表格")
    if table_index < 1 or table_index > table_count:
        raise RuntimeError(f"table_index 越界: {table_index}，可用范围 1~{table_count}")


def read_document_meta(doc) -> dict:
    """读取 Word 文档表格概览"""
    tables = []
    for idx in range(1, doc.Tables.Count + 1):
        try:
            table = doc.Tables(idx)
            tables.append({
                "table_index": idx,
                "rows": table.Rows.Count,
                "cols": table.Columns.Count,
            })
        except Exception as e:
            tables.append({"table_index": idx, "error": str(e)})
    return {
        "document_name": doc.Name,
        "table_count": doc.Tables.Count,
        "tables": tables,
    }


def read_table_detail(doc, table_index: int, max_rows: int = 500, max_cols: int = 30) -> dict:
    """读取指定 Word 表格详情"""
    _ensure_valid_table_index(doc, table_index)
    table = doc.Tables(table_index)
    row_count = min(table.Rows.Count, max_rows)
    col_count = min(table.Columns.Count, max_cols)

    cells = []
    for row in range(1, row_count + 1):
        row_data = []
        for col in range(1, col_count + 1):
            try:
                cell = table.Cell(row, col)
                value = _clean_word_cell_text(cell.Range.Text)
                try:
                    fg = getattr(cell.Shading, "ForegroundPatternColor", None)
                    bg = getattr(cell.Shading, "BackgroundPatternColor", None)
                    color_raw = fg if fg not in (None, 0, -4142, -16777216, -16777215) else bg
                    fill_color = _color_to_hex(color_raw)
                except Exception:
                    fill_color = "#FFFFFF"
                row_data.append({
                    "row": row,
                    "col": col,
                    "value": value,
                    "fill_color": fill_color,
                })
            except Exception as e:
                # 合并单元格可能导致部分坐标不可直接访问
                row_data.append({
                    "row": row,
                    "col": col,
                    "error": str(e),
                })
        cells.append(row_data)

    return {
        "document_name": doc.Name,
        "table": {
            "table_index": table_index,
            "rows": row_count,
            "cols": col_count,
            "cells": cells,
        },
    }


def read_active_document_meta_json() -> str:
    """读取当前活动 Word 文档概览并返回 JSON"""
    app = get_word_app()
    doc = get_active_document(app)
    data = read_document_meta(doc)
    return json.dumps(data, ensure_ascii=False, indent=2)


def read_active_table_json(table_index: int, max_rows: int = 500, max_cols: int = 30) -> str:
    """读取当前活动文档指定表格并返回 JSON"""
    app = get_word_app()
    doc = get_active_document(app)
    try:
        data = read_table_detail(doc, table_index=table_index, max_rows=max_rows, max_cols=max_cols)
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception as e:
        fallback = {
            "error": str(e),
            "requested_table_index": table_index,
            "available_table_count": doc.Tables.Count,
        }
        return json.dumps(fallback, ensure_ascii=False, indent=2)


def read_non_table_paragraphs(doc, max_paragraphs: int = 500) -> dict:
    """读取 Word 文档中不在表格内的段落"""
    items = []
    count = 0
    # wdWithInTable = 12
    wd_with_in_table = 12
    for idx in range(1, doc.Paragraphs.Count + 1):
        para = doc.Paragraphs(idx)
        try:
            in_table = bool(para.Range.Information(wd_with_in_table))
        except Exception:
            in_table = False
        if in_table:
            continue

        text = _clean_word_cell_text(para.Range.Text).strip()
        if not text:
            continue

        items.append({
            "paragraph_index": idx,
            "text": text,
        })
        count += 1
        if count >= max_paragraphs:
            break

    return {
        "document_name": doc.Name,
        "paragraph_count": len(items),
        "paragraphs": items,
    }


def read_active_non_table_json(max_paragraphs: int = 500) -> str:
    """读取当前活动 Word 文档中表格外段落并返回 JSON"""
    app = get_word_app()
    doc = get_active_document(app)
    try:
        data = read_non_table_paragraphs(doc, max_paragraphs=max_paragraphs)
        return json.dumps(data, ensure_ascii=False, indent=2)
    except Exception as e:
        fallback = {
            "error": str(e),
            "source": "word_non_table",
        }
        return json.dumps(fallback, ensure_ascii=False, indent=2)


def batch_write_word_cells(table_index: int, updates: list) -> str:
    """批量写入 Word 表格单元格值与颜色"""
    app = get_word_app()
    doc = get_active_document(app)
    try:
        _ensure_valid_table_index(doc, table_index)
    except Exception as e:
        return f"Word 批量写入失败: {str(e)}"

    table = doc.Tables(table_index)
    ok, err = 0, 0
    for item in updates or []:
        if not isinstance(item, dict):
            err += 1
            continue

        row = item.get("row")
        col = item.get("col")
        if not row or not col:
            err += 1
            continue

        try:
            cell = table.Cell(int(row), int(col))
            if "value" in item and item["value"] is not None:
                _write_word_cell_text_preserve_layout(cell, item["value"])

            color_hex = item.get("color_hex")
            if color_hex:
                word_color = _hex_to_word_color(color_hex)
                # 同时设置前景/背景并使用纯色纹理，兼容 Word/WPS 对表格底纹的差异
                cell.Shading.Texture = 0
                cell.Shading.BackgroundPatternColor = word_color
                try:
                    cell.Shading.ForegroundPatternColor = word_color
                except Exception:
                    pass
            ok += 1
        except Exception:
            err += 1

    return f"已批量写入表格 {table_index}：成功 {ok} 个，失败 {err} 个"


def batch_write_word_non_table(updates: list) -> str:
    """批量写入 Word 表格外段落文本"""
    app = get_word_app()
    doc = get_active_document(app)
    ok, err = 0, 0
    for item in updates or []:
        if not isinstance(item, dict):
            err += 1
            continue

        paragraph_index = item.get("paragraph_index")
        value = item.get("value")
        if not paragraph_index or value is None:
            err += 1
            continue

        try:
            para = doc.Paragraphs(int(paragraph_index))
            _write_word_paragraph_text_preserve_layout(para, value)
            ok += 1
        except Exception:
            err += 1

    return f"已批量写入表格外段落：成功 {ok} 个，失败 {err} 个"
