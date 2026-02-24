"""
LIMS 模板制作 - Function Calling 工具定义
供大模型调用的读取和写入方法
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


def read_excel_workbook_meta() -> str:
    """
    读取当前工作簿的概览信息：
    - 工作簿名称
    - sheet 数量
    - sheet 名称列表
    """
    wr = _get_wps_reader()
    return wr.read_active_workbook_meta_json()


def read_excel_sheet(sheet_name: str, max_rows: int = 500, max_cols: int = 30) -> str:
    """
    读取指定工作表的完整信息：
    - 单元格数据（值、地址）
    - 背景颜色（fill_color）
    - 边框样式
    - 合并单元格信息
    """
    wr = _get_wps_reader()
    return wr.read_active_sheet_json(sheet_name=sheet_name, max_rows=max_rows, max_cols=max_cols)


def read_word_document_meta() -> str:
    """
    读取当前 Word 文档概览信息：
    - 文档名称
    - 表格数量
    - 每个表格的行列信息
    """
    wr = _get_wps_reader()
    return wr.read_active_document_meta_json()


def read_word_table(table_index: int, max_rows: int = 500, max_cols: int = 30) -> str:
    """
    读取指定 Word 表格信息：
    - 单元格坐标（row/col）
    - 单元格文本
    - 背景颜色（fill_color）
    """
    wr = _get_wps_reader()
    return wr.read_active_table_json(table_index=table_index, max_rows=max_rows, max_cols=max_cols)


def read_word_non_table(max_paragraphs: int = 500) -> str:
    """
    读取 Word 文档中表格外内容：
    - paragraph_index
    - text
    """
    wr = _get_wps_reader()
    return wr.read_active_non_table_json(max_paragraphs=max_paragraphs)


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


def batch_write_word_cells(table_index: int, updates: list = None) -> str:
    """
    批量写入 Word 表格单元格。

    每个 update 项格式：
    {"row": 1, "col": 1, "value": "内容", "style_type": "editable"}
    或
    {"row": 1, "col": 1, "value": "内容", "color_hex": "#FFFF00"}
    """
    if updates is None:
        updates = []
    try:
        normalized_updates = []
        for item in updates:
            if not isinstance(item, dict):
                normalized_updates.append(item)
                continue

            normalized = dict(item)
            if not normalized.get("color_hex"):
                style_type = normalized.get("style_type")
                if style_type in STYLE_COLORS:
                    normalized["color_hex"] = STYLE_COLORS[style_type]
            normalized_updates.append(normalized)

        return _get_wps_reader().batch_write_word_cells(table_index=table_index, updates=normalized_updates)
    except Exception as e:
        return f"Word 批量写入失败: {str(e)}"


def batch_write_word_non_table(updates: list = None) -> str:
    """
    批量写入 Word 表格外段落文本。

    每个 update 项格式：
    {"paragraph_index": 12, "value": "检测日期：${检测日期|date}"}
    """
    if updates is None:
        updates = []
    try:
        return _get_wps_reader().batch_write_word_non_table(updates=updates)
    except Exception as e:
        return f"Word 表格外写入失败: {str(e)}"


# Function Calling 工具 schema
TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "read_excel_workbook_meta",
            "description": "读取当前工作簿概览信息：workbook_name、sheet_count、sheet_names。",
            "parameters": {
                "type": "object",
                "properties": {},
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_excel_sheet",
            "description": "读取指定 sheet 的完整信息，含单元格值、地址、fill_color、merge_area、merge_area_top_left、merged_ranges。",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet_name": {"type": "string", "description": "要读取的工作表名"},
                    "max_rows": {"type": "integer", "description": "每表最大行数", "default": 500},
                    "max_cols": {"type": "integer", "description": "每表最大列数", "default": 30},
                },
                "required": ["sheet_name"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_word_document_meta",
            "description": "读取当前 Word 文档概览信息：document_name、table_count、tables（含 table_index/rows/cols）。",
            "parameters": {
                "type": "object",
                "properties": {},
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_word_table",
            "description": "读取指定 Word 表格的完整信息，含 row、col、value、fill_color。",
            "parameters": {
                "type": "object",
                "properties": {
                    "table_index": {"type": "integer", "description": "要读取的表格索引（从 1 开始）"},
                    "max_rows": {"type": "integer", "description": "最大读取行数", "default": 500},
                    "max_cols": {"type": "integer", "description": "最大读取列数", "default": 30},
                },
                "required": ["table_index"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_word_non_table",
            "description": "读取 Word 文档中表格外段落，返回 paragraph_index 与 text。",
            "parameters": {
                "type": "object",
                "properties": {
                    "max_paragraphs": {"type": "integer", "description": "最大读取段落数", "default": 500},
                },
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "batch_write_word_cells",
            "description": "批量写入 Word 表格单元格。updates 为数组，每项含 row(必填)、col(必填)、value(选填)、style_type(选填: title/editable/detail/hidden) 或 color_hex(选填)。",
            "parameters": {
                "type": "object",
                "properties": {
                    "table_index": {"type": "integer", "description": "表格索引（从 1 开始）"},
                    "updates": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "row": {"type": "integer", "description": "单元格行号（从 1 开始）"},
                                "col": {"type": "integer", "description": "单元格列号（从 1 开始）"},
                                "value": {"type": "string", "description": "要写入的值"},
                                "style_type": {"type": "string", "enum": ["title", "editable", "detail", "hidden"], "description": "LIMS 规范色"},
                                "color_hex": {"type": "string", "description": "颜色如 #FFFF00"},
                            },
                            "required": ["row", "col"],
                        },
                        "description": "要更新的单元格列表",
                    },
                },
                "required": ["table_index", "updates"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "batch_write_word_non_table",
            "description": "批量写入 Word 表格外段落。updates 为数组，每项含 paragraph_index(必填)、value(必填)。",
            "parameters": {
                "type": "object",
                "properties": {
                    "updates": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "paragraph_index": {"type": "integer", "description": "段落索引（从 1 开始）"},
                                "value": {"type": "string", "description": "要写入的文本"},
                            },
                            "required": ["paragraph_index", "value"],
                        },
                        "description": "要更新的段落列表",
                    },
                },
                "required": ["updates"],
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
    "read_excel_workbook_meta": read_excel_workbook_meta,
    "read_excel_sheet": read_excel_sheet,
    "read_word_document_meta": read_word_document_meta,
    "read_word_table": read_word_table,
    "read_word_non_table": read_word_non_table,
    "batch_write_cells": batch_write_cells,
    "batch_write_word_cells": batch_write_word_cells,
    "batch_write_word_non_table": batch_write_word_non_table,
}
