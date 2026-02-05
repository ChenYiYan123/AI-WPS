"""
LIMS 模板智能生成主逻辑
结合 WPS 读取 + 百炼 Function Calling，流式处理表格并生成模板。

新增逻辑：
- 第 1 轮：让模型根据 prompts 修改模板（调用 read_excel / batch_write_cells）
- 第 2 轮：再次把修改前/后的表格结构发给模型，请其自检并二次修正（自我纠错）
"""
from typing import Optional, Callable

from dashscope import Threads

from .bailian_client import create_lims_assistant, run_with_streaming
from . import prompts as prompt_module
from . import template_tools

# 默认用户提示：在打开的模板基础上修改（引用 prompts.md 逻辑）
SYSTEM_PROMPT = prompt_module.DEFAULT_USER_PROMPT


class LimsGenerator:
    """LIMS 模板生成器（带二轮自检逻辑）"""

    def __init__(self, api_key: str = None, model: str = None):
        self.assistant = create_lims_assistant(api_key=api_key, model=model)
        self.thread = None

    def create_thread(self):
        """创建新对话线程"""
        self.thread = Threads.create()
        return self.thread.id

    def _audit_colors(self, json_data: str) -> str:
        """
        程序化审计：扫描 JSON，找出所有是占位符但颜色未设置（白色/无色）的单元格
        返回警告文本
        """
        warnings = []
        try:
            data = json.loads(json_data)
            for sheet in data.get("sheets", []):
                for row_data in sheet.get("cells", []):
                    for cell in row_data:
                        val = str(cell.get("value", ""))
                        color = cell.get("fill_color", "#FFFFFF").upper()
                        addr = cell.get("address", "??")
                        
                        # 审计逻辑：包含 ${ 且颜色是白色 (#FFFFFF)
                        if "${" in val and color == "#FFFFFF":
                            warnings.append(f"- {addr}: 内容为 '{val}'，但背景色丢失 (当前为白色)")
        except Exception as e:
            return f"(自动审计失败: {e})"

        if warnings:
            return "**[系统自动检测警告]** 发现以下单元格已填入变量，但未标记颜色（应为黄色 #FFFF00 或 深蓝 #0000FF）：\n" + "\n".join(warnings)
        return ""

    def _build_review_prompt(self, original_json: str, updated_json: str) -> str:
        """构造第二轮自检提示词，加入程序化审计结果"""
        
        # 运行自动审计
        audit_report = self._audit_colors(updated_json)
        
        prompt = (
            "你已经完成了第一轮修改。现在进行**强制合规检查**。\n\n"
        )
        
        if audit_report:
            prompt += (
                f"⚠️ **检测到严重遗漏** ⚠️\n"
                f"{audit_report}\n\n"
                f"**请立即调用 `batch_write_cells` 修复上述所有单元格的颜色！**\n"
                f"规则：普通变量设为 `style_type='editable'`，列表明细设为 `style_type='detail'`。\n"
            )
        else:
            prompt += "自动审计通过：所有占位符均已着色。\n"

        prompt += (
            "此外，请人工复核：\n"
            "1. 变量命名是否语义化（中文）？\n"
            "2. 复杂的嵌套表头逻辑是否正确？\n\n"
            "如果修正完毕或无需修正，请回复“已完成”。"
        )
        
        return prompt
    

    def generate_stream(
        self,
        prompt: str = None,
        on_token: Optional[Callable[[str], None]] = None,
    ):
        """
        流式生成 LIMS 模板（带二轮自检）：
        - 第 1 轮：按用户/系统提示完成初次修改
        - 第 2 轮：模型看到修改前后 JSON，自我检查并二次修正
        """
        if self.thread is None:
            self.create_thread()

        # 记录原始表格结构，用于第二轮自检
        original_json = template_tools.read_excel(max_rows=500, max_cols=50)

        # 第一轮：正常修改
        user_message = prompt or SYSTEM_PROMPT
        for chunk in run_with_streaming(
            thread_id=self.thread.id,
            assistant_id=self.assistant.id,
            user_message=user_message,
            on_token=on_token,
        ):
            yield chunk

        # 读取修改后的表格结构
        updated_json = template_tools.read_excel(max_rows=500, max_cols=50)
        review_prompt = self._build_review_prompt(original_json, updated_json)

        # 第二轮：自检 + 可能的二次修正
        for chunk in run_with_streaming(
            thread_id=self.thread.id,
            assistant_id=self.assistant.id,
            user_message=review_prompt,
            on_token=on_token,
        ):
            yield chunk

    def generate(self, prompt: str = None) -> str:
        """
        非流式生成，返回完整结果。
        同样执行两轮：
        - 第 1 轮：初次修改
        - 第 2 轮：基于修改前/后的 JSON 进行自检和二次修正
        """
        from .bailian_client import run_without_streaming

        if self.thread is None:
            self.create_thread()

        # 记录原始表格结构
        original_json = template_tools.read_excel(max_rows=500, max_cols=50)

        # 第一轮：初次修改
        user_message = prompt or SYSTEM_PROMPT
        first_reply = run_without_streaming(
            thread_id=self.thread.id,
            assistant_id=self.assistant.id,
            user_message=user_message,
        )

        # 第二轮：自检
        updated_json = template_tools.read_excel(max_rows=500, max_cols=50)
        review_prompt = self._build_review_prompt(original_json, updated_json)
        second_reply = run_without_streaming(
            thread_id=self.thread.id,
            assistant_id=self.assistant.id,
            user_message=review_prompt,
        )

        # 返回两轮回复拼接，便于查看全过程总结
        return f"【第一轮修改结果】\\n{first_reply}\\n\\n【第二轮自检/修正结果】\\n{second_reply}\\n"
