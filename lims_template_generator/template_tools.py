"""
LIMS 模板制作 - Function Calling 工具定义
供大模型调用的读取和写入方法（仅两个接口）
"""
# 延迟导入，避免在非 Windows 环境报错
_wps_reader = None


def _get_wps_reader():
    global _wps_reader
    if _wps_reader is None:
        from . import wps_reader as wr
        _wps_reader = wr
    return _wps_reader


# LIMS 颜色映射：style_type -> 十六进制
STYLE_COLORS = {
    "title": "#00B0F0",    # 固定标题/说明
    "editable": "#FFFF00", # 可编辑数据区
    "detail": "#0000FF",   # 明细行
    "hidden": "#CECECE",   # 隐藏/计算区
}


def _hex_to_excel_color(hex_str: str) -> int:
    """十六进制颜色转 Excel BGR 整型"""
    hex_str = hex_str.lstrip("#")
    r = int(hex_str[0:2], 16)
    g = int(hex_str[2:4], 16)
    b = int(hex_str[4:6], 16)
    return r + (g << 8) + (b << 16)


def read_excel(max_rows: int = 500, max_cols: int = 30) -> str:
    """
    读取当前电脑打开的 WPS/Excel 工作簿中所有工作表的完整信息。

    返回内容包括：
    - 单元格数据（值、地址）
    - 单元格背景颜色（fill_color 十六进制）
    - 边框样式
    - 合并单元格信息

    参数:
        max_rows: 每个工作表最多读取的行数，默认 500
        max_cols: 每个工作表最多读取的列数，默认 30

    返回:
        JSON 格式的表格完整信息
    """
    wr = _get_wps_reader()
    # print(wr.read_active_workbook_json(max_rows=max_rows, max_cols=max_cols))
    return wr.read_active_workbook_json(max_rows=max_rows, max_cols=max_cols)


def batch_write_cells(sheet_name: str = "Sheet1", updates: list = None) -> str:
    """
    批量写入单元格信息，包括数值和颜色。

    每个 update 项格式：{"address": "A1", "value": "内容", "style_type": "editable"}
    - address: 必填，单元格地址
    - value: 选填，要写入的值（占位符、文本等）；不传则只改颜色
    - style_type: 选填，title/editable/detail/hidden，对应 LIMS 规范色
    - color_hex: 选填，直接指定颜色如 #FFFF00；与 style_type 二选一

    sheet_name 默认为 Sheet1。
    """
    if updates is None:
        updates = []
    try:
        app = _get_wps_reader().get_excel_app()
        wb = _get_wps_reader().get_active_workbook(app)
        sheet = wb.Sheets(sheet_name)
        ok, err = 0, 0
        for item in updates:
            if not isinstance(item, dict) or "address" not in item:
                err += 1
                continue
            addr = item["address"]
            rng = sheet.Range(addr)
            if "value" in item and item["value"] is not None:
                rng.Value = item["value"]
            hex_color = None
            if item.get("style_type") and item["style_type"] in STYLE_COLORS:
                hex_color = STYLE_COLORS[item["style_type"]]
            elif item.get("color_hex"):
                hex_color = item["color_hex"]
            if hex_color:
                rng.Interior.Color = _hex_to_excel_color(hex_color)
            ok += 1
        return f"已批量写入 {sheet_name}：成功 {ok} 个，失败 {err} 个"
    except Exception as e:
        return f"批量写入失败: {str(e)}"


# Function Calling 工具 schema
TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "read_excel",
            "description": "读取工作簿完整信息，含单元格值、地址、fill_color、merge_area、merge_area_top_left、merged_ranges。有 merge_area 时只能向 merge_area_top_left 写入。",
            "parameters": {
                "type": "object",
                "properties": {
                    "max_rows": {"type": "integer", "description": "每表最大行数", "default": 500},
                    "max_cols": {"type": "integer", "description": "每表最大列数", "default": 30},
                },
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "batch_write_cells",
            "description": "批量写入单元格数值和颜色。updates 为数组，每项含 address(必填)、value(选填)、style_type(选填: title/editable/detail/hidden) 或 color_hex(选填如#FFFF00)。sheet_name 默认为 Sheet1。",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet_name": {"type": "string", "description": "工作表名", "default": "Sheet1"},
                    "updates": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "address": {"type": "string", "description": "单元格地址如 A1"},
                                "value": {"type": "string", "description": "要写入的值"},
                                "style_type": {"type": "string", "enum": ["title", "editable", "detail", "hidden"], "description": "LIMS 规范色"},
                                "color_hex": {"type": "string", "description": "颜色如 #FFFF00"},
                            },
                            "required": ["address"],
                        },
                        "description": "要更新的单元格列表",
                    },
                },
                "required": ["updates"],
            },
        },
    },
]

TOOLS_MAP = {
    "read_excel": read_excel,
    "batch_write_cells": batch_write_cells,
}
