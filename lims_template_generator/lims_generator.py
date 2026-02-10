"""
LIMS 模板生成业务逻辑
职责：协调 Excel 读取、Prompt 构建、调用 ChatSession
"""
from typing import Optional, Callable

# 直接导入类，不再导入那些乱七八糟的函数
from .bailian_client import LimsChatSession
from . import prompts as prompt_module
from . import template_tools

class LimsGenerator:
    """LIMS 模板生成器"""

    def __init__(self, api_key: str = None, model: str = None):
        # 直接持有一个 Session 对象
        self.session = LimsChatSession(api_key=api_key, model=model)

    def generate_stream(
        self,
        prompt: str = None,
        on_token: Optional[Callable[[str], None]] = None,
    ):
        """
        核心流程：执行修改
        """
        # 1. 记录初始状态
        try:
            print("正在读取当前 Excel 状态...")
            template_tools.read_excel(max_rows=500, max_cols=50)
            print("[DEBUG] Excel 读取成功")
        except Exception as e:
            yield f"[Error] 读取 Excel 失败，请确保文件已打开: {e}"
            return

        # 2. 执行修改
        first_prompt = prompt or prompt_module.DEFAULT_USER_PROMPT
        print(f"[DEBUG] 使用提示词: {first_prompt[:100]}...")
        
        # 调用 session.chat
        print("[DEBUG] 开始调用大模型...")
        for chunk in self.session.chat(first_prompt, on_token=on_token):
            yield chunk
        print("[DEBUG] 大模型调用结束")