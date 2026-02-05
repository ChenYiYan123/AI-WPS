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
    if color_value is None or color_value == -4142 or color_value == 16777215:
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
    return app.ActiveWorkbook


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


def read_workbook_full(wb, max_rows: int = 1000, max_cols: int = 50) -> dict:
    """
    读取整个工作簿的所有工作表信息
    支持流式分批：按工作表、按行读取
    """
    result = {
        "workbook_name": wb.Name,
        "sheets": [],
    }
    for sheet in wb.Sheets:
        try:
            used_range = sheet.UsedRange
            if used_range is None:
                result["sheets"].append({"name": sheet.Name, "cells": [], "used_range": None, "merged_ranges": []})
                continue
            last_row = min(used_range.Row + used_range.Rows.Count - 1, max_rows)
            last_col = min(used_range.Column + used_range.Columns.Count - 1, max_cols)
            start_row = used_range.Row
            start_col = used_range.Column

            cells = []
            seen_merge_topleft = set()  # 已出现的合并区域左上角
            merged_ranges = []  # 合并区域汇总：[{range: "B1:E1", top_left: "B1"}, ...]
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

            result["sheets"].append({
                "name": sheet.Name,
                "used_range": f"{start_row}:{last_row}, {start_col}:{last_col}",
                "cells": cells,
                "merged_ranges": merged_ranges,
            })
        except Exception as e:
            result["sheets"].append({
                "name": sheet.Name,
                "error": str(e),
                "cells": [],
            })
    return result


def read_active_workbook_json(max_rows: int = 500, max_cols: int = 30) -> str:
    """
    读取当前活动工作簿并以 JSON 字符串返回
    供大模型分析使用
    """
    app = get_excel_app()
    wb = get_active_workbook(app)
    data = read_workbook_full(wb, max_rows=max_rows, max_cols=max_cols)
    return json.dumps(data, ensure_ascii=False, indent=2)
