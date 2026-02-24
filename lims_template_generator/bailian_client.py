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

        self.client = OpenAI(
            api_key=self.api_key,
            base_url=self.base_url
        )

        self.messages: List[Dict] = [
            {"role": "system", "content": f"""你是 LIMS 模板制作专家。
            {prompt_module.SYSTEM_INSTRUCTION}

            ## 核心规则
            1. **工具使用**: 你可以调用 `read_excel_workbook_meta` 与 `read_excel_sheet` 读取 Excel；也可以调用 `read_word_document_meta`、`read_word_table`、`read_word_non_table` 读取 Word；写入时调用 `batch_write_cells`、`batch_write_word_cells`、`batch_write_word_non_table`。
            2. **流程**: 先判断当前是 Excel 还是 Word，再走对应工具链；禁止混用 Excel/Word 的写入工具。
            3. **样式**: Excel 写入时必须指定 `style_type` (editable/detail/title)；Word 写入时按 row/col 精确写入。
            4. **逐步处理**: Word 文档必须分两阶段处理：先处理所有表格，再处理表格外段落。
            """}
        ]

    def chat(
        self, 
        user_input: str, 
        on_token: Optional[Callable[[str], None]] = None,
        document_type: Optional[str] = None,
    ) -> Generator[str, None, None]:
        """
        发起对话（流式），自动处理多轮工具调用。
        
        Yields:
            str: 模型生成的文本片段
        """
        if document_type == "excel":
            self.messages.append({
                "role": "system",
                "content": "运行时已确认当前文档为 Excel。后续仅允许调用 Excel 工具：read_excel_workbook_meta/read_excel_sheet/batch_write_cells。禁止调用 Word 工具。"
            })
        elif document_type == "word":
            self.messages.append({
                "role": "system",
                "content": "运行时已确认当前文档为 Word。后续仅允许调用 Word 工具：read_word_document_meta/read_word_table/batch_write_word_cells。禁止调用 Excel 工具。"
            })

        self.messages.append({"role": "user", "content": user_input})

        tool_round = 0
        max_tool_rounds = 10
        
        while True:
            tool_round += 1
            
            if tool_round > max_tool_rounds:
                print(f"\n[警告] 已达到最大工具调用轮数 ({max_tool_rounds})，强制停止")
                yield f"\n\n[系统提示] 已完成 {max_tool_rounds} 轮工具调用，处理结束。"
                break
            
            print(f"[DEBUG] 开始第 {tool_round} 轮处理...")
            
            try:
                stream = self.client.chat.completions.create(
                    model=self.model,
                    messages=self.messages,
                    stream=True,
                    tools=template_tools.TOOLS,
                    extra_body={"enable_thinking": True} 
                )
            except Exception as e:
                error_msg = f"[API Error] 无法连接服务: {e}"
                print(error_msg)
                yield error_msg
                return

            full_content = ""
            tool_calls_map = {}
            finish_reason = None
            
            is_thinking = False
            has_printed_answer_header = False

            for chunk in stream:
                if not chunk.choices:
                    continue
                    
                choice = chunk.choices[0]
                delta = choice.delta
                
                if choice.finish_reason:
                    finish_reason = choice.finish_reason
                
                if hasattr(delta, "reasoning_content") and delta.reasoning_content:
                    if not is_thinking:
                        print("\n" + "=" * 20 + " 思考过程 " + "=" * 20 + "\n")
                        is_thinking = True
                    
                    print(delta.reasoning_content, end="", flush=True)
                    continue

                if delta.content:
                    if is_thinking and not has_printed_answer_header:
                        print("\n\n" + "=" * 20 + " 完整回复 " + "=" * 20 + "\n")
                        has_printed_answer_header = True
                        is_thinking = False
                    
                    full_content += delta.content
                    if on_token:
                        on_token(delta.content)
                    yield delta.content
                
                if delta.tool_calls:
                    if is_thinking and not has_printed_answer_header:
                        print("\n\n" + "=" * 20 + " 调用工具 " + "=" * 20 + "\n")
                        has_printed_answer_header = True
                        is_thinking = False

                    for tool_call in delta.tool_calls:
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
            
            print(f"\n[DEBUG] 停止原因: {finish_reason}")
            print(f"[DEBUG] 工具调用数量: {len(tool_calls_buffer)}")

            if finish_reason == "tool_calls" or tool_calls_buffer:
                print(f"[DEBUG] 进入工具调用流程")
                assistant_msg = {
                    "role": "assistant",
                    "content": full_content or None,
                    "tool_calls": tool_calls_buffer
                }
                self.messages.append(assistant_msg)

                for tool in tool_calls_buffer:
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
                    if not func:
                        result_str = f'{{"error": "tool_not_found", "tool": "{name}"}}'
                    else:
                        try:
                            result_str = str(func(**args))
                        except Exception as e:
                            # 工具异常不应中断会话，让模型自行决定回退策略（例如切换到 Word 工具链）
                            result_str = json.dumps(
                                {"error": str(e), "tool": name, "args": args},
                                ensure_ascii=False
                            )

                    self.messages.append({
                        "role": "tool",
                        "content": result_str,
                        "tool_call_id": tool_id
                    })
                
                continue
            
            else:
                self.messages.append({"role": "assistant", "content": full_content})
                break