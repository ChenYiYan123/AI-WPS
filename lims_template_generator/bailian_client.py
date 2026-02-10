"""
阿里云百炼平台客户端 (OpenAI 兼容模式)
核心职责：管理对话上下文 (Messages)、处理流式输出、自动执行 Function Calling
"""
import json
from typing import Generator, Optional, Callable, List, Dict

from openai import OpenAI
from .config import get_api_key, get_model, get_base_url
from . import template_tools
from . import prompts as prompt_module

class LimsChatSession:
    """LIMS 对话会话控制器"""
    
    def __init__(self, api_key: str = None, model: str = None, base_url: str = None):
        self.api_key = api_key or get_api_key()
        self.model = model or get_model()
        self.base_url = base_url or get_base_url()
        
        if not self.api_key:
            raise ValueError("未配置 DASHSCOPE_API_KEY")

        # 初始化 OpenAI 客户端
        self.client = OpenAI(
            api_key=self.api_key,
            base_url=self.base_url
        )

        # 初始化对话历史，加载 System Prompt
        self.messages: List[Dict] = [
            {"role": "system", "content": f"""你是 LIMS 模板制作专家。
{prompt_module.SYSTEM_INSTRUCTION}

## 核心规则
1. **工具使用**: 必须使用 `read_excel` 读取数据，使用 `batch_write_cells` 修改数据。
2. **流程**: 读取 -> 分析 -> 写入。
3. **样式**: 写入时必须指定 `style_type` (editable/detail/title)。
4. **一次性完成**: 分析完成后，一次性调用 batch_write_cells 完成所有修改，不要重复调用。
"""}
        ]

    def chat(
        self, 
        user_input: str, 
        on_token: Optional[Callable[[str], None]] = None
    ) -> Generator[str, None, None]:
        """
        发起对话（流式），自动处理多轮工具调用。
        
        Yields:
            str: 模型生成的文本片段
        """
        # 1. 记录用户消息
        self.messages.append({"role": "user", "content": user_input})

        # 2. 进入"生成-执行-再生成"的循环（添加最大轮数限制防止死循环）
        tool_round = 0
        max_tool_rounds = 5  # 最多允许 5 轮工具调用
        
        while True:
            tool_round += 1
            
            # 防止死循环：超过最大轮数强制退出
            if tool_round > max_tool_rounds:
                print(f"\n[警告] 已达到最大工具调用轮数 ({max_tool_rounds})，强制停止")
                yield f"\n\n[系统提示] 已完成 {max_tool_rounds} 轮工具调用，处理结束。"
                break
            
            print(f"[DEBUG] 开始第 {tool_round} 轮处理...")
            
            try:
                # 使用 OpenAI 客户端进行流式调用
                stream = self.client.chat.completions.create(
                    model=self.model,
                    messages=self.messages,
                    stream=True,
                    tools=template_tools.TOOLS
                )
            except Exception as e:
                yield f"[API Error] 无法连接服务: {e}"
                return

            full_content = ""
            tool_calls_map = {}
            finish_reason = None
            
            # 处理流式响应
            for chunk in stream:
                if not chunk.choices:
                    continue
                    
                choice = chunk.choices[0]
                
                # 记录结束原因
                if choice.finish_reason:
                    finish_reason = choice.finish_reason
                
                # A. 文本生成
                if choice.delta.content:
                    delta = choice.delta.content
                    full_content += delta
                    if on_token:
                        on_token(delta)
                    yield delta
                
                # B. 工具调用增量处理
                if choice.delta.tool_calls:
                    for tool_call in choice.delta.tool_calls:
                        index = tool_call.index
                        
                        if index not in tool_calls_map:
                            tool_calls_map[index] = {
                                'index': index,
                                'id': tool_call.id or '',
                                'type': 'function',
                                'function': {'name': '', 'arguments': ''}
                            }
                        
                        if tool_call.function:
                            if tool_call.function.name:
                                tool_calls_map[index]['function']['name'] = tool_call.function.name
                            if tool_call.function.arguments:
                                tool_calls_map[index]['function']['arguments'] += tool_call.function.arguments
            
            tool_calls_buffer = list(tool_calls_map.values())
            
            # 3. 响应结束，判断是否需要调用工具
            print(f"[DEBUG] 停止原因: {finish_reason}")
            print(f"[DEBUG] 完整内容: '{full_content}'")
            print(f"[DEBUG] 工具调用数量: {len(tool_calls_buffer)}")

            # 如果模型想要调用工具
            if finish_reason == "tool_calls" or tool_calls_buffer:
                print(f"[DEBUG] 进入工具调用流程")
                # 将 Assistant 的意图（包含 tool_calls）存入历史
                self.messages.append({
                    "role": "assistant",
                    "content": full_content or None,
                    "tool_calls": tool_calls_buffer
                })

                # 执行所有工具
                for tool in tool_calls_buffer:
                    print(tool)
                    
                    function_data = tool.get("function", {})
                    name = function_data.get("name")
                    args_str = function_data.get("arguments", "")
                    tool_id = tool.get("id")
                    
                    if not name:
                        print(f"\n[跳过工具] name 为空，跳过此调用")
                        continue
                    
                    print(f"\n[调用工具] {name}...")
                    
                    try:
                        args = json.loads(args_str) if args_str else {}
                    except json.JSONDecodeError:
                        args = {}

                    func = template_tools.TOOLS_MAP.get(name)
                    result_str = str(func(**args)) if func else f"Error: Tool {name} not found"

                    self.messages.append({
                        "role": "tool",
                        "content": result_str,
                        "tool_call_id": tool_id
                    })
                
                continue
            
            else:
                # 只是普通文本回复，对话结束，退出循环
                self.messages.append({"role": "assistant", "content": full_content})
                break
