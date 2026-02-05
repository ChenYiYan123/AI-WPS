"""
阿里云百炼平台客户端
支持 Function Calling 和流式输出
"""
import json
from typing import Generator, Optional, Callable

from .config import get_api_key, get_model
from . import template_tools
from . import prompts as prompt_module


def create_lims_assistant(api_key: str = None, model: str = None):
    """创建 LIMS 模板制作助手（带 Function Calling 工具）
    在用户已打开的模板基础上调用接口进行修改
    """
    import dashscope
    from dashscope import Assistants

    api_key = api_key or get_api_key()
    model = model or get_model()
    if not api_key:
        raise ValueError("请设置 DASHSCOPE_API_KEY 环境变量或在 .env 中配置")
    dashscope.api_key = api_key

    instructions = f"""你是 LIMS 模板制作专家。用户已打开一个 WPS/Excel 模板，你要**在此基础上调用接口修改**，不是从零创建。

{prompt_module.SYSTEM_INSTRUCTION}

## 可用工具（仅两个）
1. read_excel：读取当前工作簿完整信息（含 fill_color）
2. batch_write_cells：批量写入单元格，每项含 address、value、style_type。sheet_name 默认为 Sheet1

按流程：read_excel 读取 -> 分析颜色与标签 -> 用 batch_write_cells 批量写入占位符。"""

    assistant = Assistants.create(
        model=model,
        name="LIMS 模板制作助手",
        description="将表格修改为「标签 ${标签}」形式，使平台能在占位符处写入数据。变量名用中文，占位符根据实际版式填在标签周围。",
        instructions=instructions,
        tools=template_tools.TOOLS,
    )
    return assistant


def run_with_streaming(
    thread_id: str,
    assistant_id: str,
    user_message: str,
    api_key: str = None,
    on_token: Optional[Callable[[str], None]] = None,
) -> Generator[str, None, None]:
    """
    流式运行对话，处理 Function Calling
    迭代产生文本 token 或工具调用结果
    """
    from dashscope import Messages, Runs

    api_key = api_key or get_api_key()
    if not api_key:
        raise ValueError("请设置 DASHSCOPE_API_KEY")

    # 添加用户消息
    Messages.create(thread_id=thread_id, role="user", content=user_message)

    # 创建流式 Run
    run = Runs.create(
        thread_id=thread_id,
        assistant_id=assistant_id,
        stream=True,
    )

    while True:
        for event, data in run:
            if event == "thread.run.completed":
                # 获取最终回复
                msgs = Messages.list(thread_id=thread_id)
                for m in reversed(msgs.data):
                    if m.role == "assistant" and m.content:
                        for c in m.content:
                            if hasattr(c, "text") and c.text and hasattr(c.text, "value"):
                                yield c.text.value
                return

            if event == "thread.message.delta":
                # 流式文本（data.delta.content 是单个 MessageContentText 对象，非列表）
                if hasattr(data, "delta") and data.delta and hasattr(data.delta, "content"):
                    content = data.delta.content
                    if content and hasattr(content, "text") and content.text:
                        text_val = getattr(content.text, "value", None)
                        if text_val:
                            if on_token:
                                on_token(text_val)
                            yield text_val

            if event == "thread.run.requires_action":
                # 需要调用工具
                tool_outputs = []
                for tool in data.required_action.submit_tool_outputs.tool_calls:
                    name = tool.function.name
                    args = json.loads(tool.function.arguments or "{}")
                    fn = template_tools.TOOLS_MAP.get(name)
                    if fn:
                        try:
                            output = str(fn(**args))
                        except Exception as e:
                            output = f"调用失败: {e}"
                    else:
                        output = "未知工具"
                    tool_outputs.append({"tool_call_id": tool.id, "output": output})
                    if on_token:
                        on_token(f"\n[工具调用: {name}]\n")

                run = Runs.submit_tool_outputs(
                    thread_id=thread_id,
                    run_id=data.id,
                    tool_outputs=tool_outputs,
                    stream=True,
                )
                break
        else:
            break


def run_without_streaming(
    thread_id: str,
    assistant_id: str,
    user_message: str,
    api_key: str = None,
) -> str:
    """非流式运行，等待完成并返回完整回复"""
    from dashscope import Messages, Runs

    api_key = api_key or get_api_key()
    Messages.create(thread_id=thread_id, role="user", content=user_message)

    run = Runs.create(thread_id=thread_id, assistant_id=assistant_id)
    run = Runs.wait(thread_id=thread_id, run_id=run.id)

    # 处理函数调用
    while getattr(run, "required_action", None):
        tool_outputs = []
        for tool in run.required_action.submit_tool_outputs.tool_calls:
            name = tool.function.name
            args = json.loads(tool.function.arguments or "{}")
            fn = template_tools.TOOLS_MAP.get(name)
            output = str(fn(**args)) if fn else "未知工具"
            tool_outputs.append({"tool_call_id": tool.id, "output": output})
        run = Runs.submit_tool_outputs(
            thread_id=thread_id,
            run_id=run.id,
            tool_outputs=tool_outputs,
        )
        run = Runs.wait(thread_id=thread_id, run_id=run.id)

    msgs = Messages.list(thread_id=thread_id)
    for m in reversed(msgs.data):
        if m.role == "assistant" and m.content:
            for c in m.content:
                if hasattr(c, "text") and c.text and hasattr(c.text, "value"):
                    return c.text.value or ""
    return ""
