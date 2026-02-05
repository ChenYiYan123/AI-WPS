"""
LIMS 模板智能生成器 - 主入口

使用前请：
1. 打开 WPS 表格或 Excel，打开空白模板文件（如 模板原版.xlsx）
   或通过参数指定文件路径，程序将自动打开
2. 设置环境变量 DASHSCOPE_API_KEY（或创建 .env 文件）
3. 运行: python main.py
   或: python main.py 模板原版.xlsx
"""
import os
import sys

# 确保项目根目录在路径中
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from dotenv import load_dotenv

load_dotenv()


def main():
    from lims_template_generator.lims_generator import LimsGenerator

    if not os.getenv("DASHSCOPE_API_KEY"):
        print("错误: 请设置 DASHSCOPE_API_KEY 环境变量")
        print("  方式1: 在项目根目录创建 .env 文件，写入: DASHSCOPE_API_KEY=your_key")
        print("  方式2: 命令行执行 set DASHSCOPE_API_KEY=your_key")
        return 1

    print("=" * 50)
    print("LIMS 模板智能生成器")
    print("=" * 50)

    # 若传入文件路径，尝试打开
    if len(sys.argv) > 1:
        file_path = os.path.abspath(sys.argv[1])
        if os.path.exists(file_path):
            try:
                from lims_template_generator.wps_reader import get_excel_app, get_active_workbook
                app = get_excel_app()
                app.Workbooks.Open(file_path)
                print(f"已打开文件: {file_path}")
            except Exception as e:
                print(f"打开文件失败: {e}，请手动打开后重试")
        else:
            print(f"文件不存在: {file_path}")
    else:
        print("请确保已打开 WPS 表格或 Excel，并打开目标工作簿。")
    print()

    gen = LimsGenerator()

    # 流式输出
    print("正在连接大模型并读取表格...")
    print("-" * 50)
    full_text = []
    for chunk in gen.generate_stream(on_token=lambda t: print(t, end="", flush=True)):
        full_text.append(chunk)
    print()
    print("-" * 50)
    print("处理完成。")

    return 0


if __name__ == "__main__":
    sys.exit(main() or 0)
