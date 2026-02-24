import json
from typing import Optional, Callable

from .bailian_client import LimsChatSession
from . import prompts as prompt_module
from . import template_tools

class LimsGenerator:
    def __init__(self, api_key: str = None, model: str = None):
        self.session = LimsChatSession(api_key=api_key, model=model)

    def generate_stream(
        self,
        prompt: str = None,
        on_token: Optional[Callable[[str], None]] = None,
    ):
        try:
            print("正在检测当前文档状态...")
            document_type = None

            excel_meta_raw = template_tools.read_excel_workbook_meta()
            try:
                excel_meta = json.loads(excel_meta_raw)
            except Exception:
                excel_meta = {"error": "excel_meta_parse_failed"}

            if not excel_meta.get("error"):
                document_type = "excel"
                print("[DEBUG] 当前文档类型: Excel")
            else:
                word_meta_raw = template_tools.read_word_document_meta()
                try:
                    word_meta = json.loads(word_meta_raw)
                except Exception:
                    word_meta = {"error": "word_meta_parse_failed"}

                if not word_meta.get("error"):
                    document_type = "word"
                    print("[DEBUG] 当前文档类型: Word")
                else:
                    raise RuntimeError(f"Excel 检测失败: {excel_meta.get('error')}; Word 检测失败: {word_meta.get('error')}")
        except Exception as e:
            error_msg = f"[Error] 读取文档失败，请确保已打开 Excel 或 Word 文档: {e}"
            if on_token:
                on_token(error_msg)
            yield error_msg
            return

        first_prompt = prompt or prompt_module.DEFAULT_USER_PROMPT
        if document_type == "excel":
            first_prompt = (
                "当前已确认文档类型为 Excel。必须只使用 Excel 工具链："
                "`read_excel_workbook_meta` -> `read_excel_sheet` -> `batch_write_cells`。"
                "禁止调用任何 Word 工具。\n\n"
                + first_prompt
            )
        elif document_type == "word":
            first_prompt = (
                "当前已确认文档类型为 Word。必须只使用 Word 工具链："
                "`read_word_document_meta` -> `read_word_table` -> `batch_write_word_cells`。"
                "禁止调用任何 Excel 工具。\n\n"
                + first_prompt
            )

        print(f"[DEBUG] 使用提示词: {first_prompt[:100]}...")
        print("[DEBUG] 开始调用大模型...")
        for chunk in self.session.chat(first_prompt, on_token=on_token, document_type=document_type):
            yield chunk
        print("[DEBUG] 大模型调用结束")