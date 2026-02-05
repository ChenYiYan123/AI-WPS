"""测试 WPS/Excel 读取功能（无需 API Key）
运行前请先打开 WPS 表格或 Excel，并打开任意工作簿
"""
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from lims_template_generator.wps_reader import read_active_workbook_json, get_excel_app, get_active_workbook


def main():
    print("正在连接 WPS/Excel...")
    try:
        app = get_excel_app()
        wb = get_active_workbook(app)
        print(f"已连接工作簿: {wb.Name}")
        print("-" * 40)
        data = read_active_workbook_json(max_rows=20, max_cols=10)
        print(data[:2000] + "..." if len(data) > 2000 else data)
    except Exception as e:
        print(f"错误: {e}")
        print("请确保已打开 WPS 表格或 Excel，并打开了目标工作簿。")


if __name__ == "__main__":
    main()
