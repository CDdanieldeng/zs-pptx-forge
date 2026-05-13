"""LangGraph ReAct agent with semantic PPTX editing tools."""

from __future__ import annotations

import json
import os
from pathlib import Path

from dotenv import load_dotenv
from langchain_core.messages import AIMessage
from langchain_core.tools import StructuredTool
from langchain_openai import ChatOpenAI
from langgraph.prebuilt import create_react_agent

import pptx_tools

_BACKEND_DIR = Path(__file__).resolve().parent
load_dotenv(_BACKEND_DIR / ".env")

# ---------------------------------------------------------------------------
# System prompt
# ---------------------------------------------------------------------------
SYSTEM_PROMPT = """你是 PowerPoint 编辑助手，只处理 PPTX 修改请求。

【工具调用规则 - 必须遵守】
1. 调用工具时，消息 content 字段必须为空字符串，禁止同时输出任何解释文字
2. 完成所有操作后，输出一句简洁中文说明做了什么

【操作流程】
1. 先用 get_slide_info 了解目标幻灯片的结构（形状名称、表格结构、文字内容）
2. 根据需求调用对应修改工具
3. 调用 render_preview 渲染预览
4. 输出简洁总结

【工具说明】
- list_slides: 列出所有页的文件名
- get_slide_info(slide_name): 获取幻灯片结构摘要，返回形状列表、表格数据、背景色
- set_font_color(slide_name, target, color_hex): 设置字体颜色
  · target = "title" 标题 / "body" 正文 / "all" 全部 / 某段具体文字内容
  · color_hex 格式如 "FF0000"（红色），可带 # 前缀
- set_background_color(slide_name, color_hex): 设置幻灯片背景色
- replace_text(slide_name, old_text, new_text): 替换文字内容
- set_table_cell_text(slide_name, table_index, row, col, text): 修改表格单元格文字（0-indexed）
- set_table_cell_bg_color(slide_name, table_index, row, col, color_hex): 修改单元格背景色
- add_table_row(slide_name, table_index): 在表格末尾添加一行
- delete_table_row(slide_name, table_index, row_index): 删除指定行（0-indexed）
- add_table_col(slide_name, table_index): 在表格末尾添加一列
- delete_table_col(slide_name, table_index, col_index): 删除指定列（0-indexed）
- move_shape(slide_name, shape_name, dx_cm, dy_cm): 移动形状，dx/dy 为 cm 偏移量（正值=右/下）
- render_preview(): 渲染所有幻灯片预览图

【约束】
- 单次任务工具调用不超过 15 次
- 不处理动画、图表数据、母版/主题修改等复杂请求"""


# ---------------------------------------------------------------------------
# Tool factory
# ---------------------------------------------------------------------------

def _build_tools(session_id: str) -> list[StructuredTool]:

    def list_slides_fn() -> str:
        return json.dumps(pptx_tools.list_slides(session_id), ensure_ascii=False)

    def get_slide_info_fn(slide_name: str) -> str:
        try:
            return pptx_tools.get_slide_info(session_id, slide_name)
        except Exception as e:
            return f"失败: {e}"

    def set_font_color_fn(slide_name: str, target: str, color_hex: str) -> str:
        try:
            return pptx_tools.set_font_color(session_id, slide_name, target, color_hex)
        except Exception as e:
            return f"失败: {e}"

    def set_background_color_fn(slide_name: str, color_hex: str) -> str:
        try:
            return pptx_tools.set_background_color(session_id, slide_name, color_hex)
        except Exception as e:
            return f"失败: {e}"

    def replace_text_fn(slide_name: str, old_text: str, new_text: str) -> str:
        try:
            return pptx_tools.replace_text(session_id, slide_name, old_text, new_text)
        except Exception as e:
            return f"失败: {e}"

    def set_table_cell_text_fn(
        slide_name: str, table_index: int, row: int, col: int, text: str
    ) -> str:
        try:
            return pptx_tools.set_table_cell_text(session_id, slide_name, table_index, row, col, text)
        except Exception as e:
            return f"失败: {e}"

    def set_table_cell_bg_color_fn(
        slide_name: str, table_index: int, row: int, col: int, color_hex: str
    ) -> str:
        try:
            return pptx_tools.set_table_cell_bg_color(session_id, slide_name, table_index, row, col, color_hex)
        except Exception as e:
            return f"失败: {e}"

    def add_table_row_fn(slide_name: str, table_index: int) -> str:
        try:
            return pptx_tools.add_table_row(session_id, slide_name, table_index)
        except Exception as e:
            return f"失败: {e}"

    def delete_table_row_fn(slide_name: str, table_index: int, row_index: int) -> str:
        try:
            return pptx_tools.delete_table_row(session_id, slide_name, table_index, row_index)
        except Exception as e:
            return f"失败: {e}"

    def add_table_col_fn(slide_name: str, table_index: int) -> str:
        try:
            return pptx_tools.add_table_col(session_id, slide_name, table_index)
        except Exception as e:
            return f"失败: {e}"

    def delete_table_col_fn(slide_name: str, table_index: int, col_index: int) -> str:
        try:
            return pptx_tools.delete_table_col(session_id, slide_name, table_index, col_index)
        except Exception as e:
            return f"失败: {e}"

    def move_shape_fn(slide_name: str, shape_name: str, dx_cm: float, dy_cm: float) -> str:
        try:
            return pptx_tools.move_shape(session_id, slide_name, shape_name, dx_cm, dy_cm)
        except Exception as e:
            return f"失败: {e}"

    def render_preview_fn() -> str:
        try:
            names = pptx_tools.render_preview(session_id)
            return json.dumps(names, ensure_ascii=False)
        except Exception as e:
            return f"渲染失败: {e}"

    return [
        StructuredTool.from_function(
            name="list_slides",
            description="列出当前 PPT 所有幻灯片文件名（如 slide1.xml）。无参数。",
            func=list_slides_fn,
        ),
        StructuredTool.from_function(
            name="get_slide_info",
            description=(
                "获取指定幻灯片的结构摘要，包括：形状列表（名称、占位符类型、文字、坐标）、"
                "表格数据（行列数、单元格内容）、背景色。"
                "参数：slide_name（如 slide3.xml）。"
                "修改前必须先调用此工具了解结构。"
            ),
            func=get_slide_info_fn,
        ),
        StructuredTool.from_function(
            name="set_font_color",
            description=(
                "修改幻灯片字体颜色。"
                "参数：slide_name, target（'title'=标题/'body'=正文/'all'=全部/某段具体文字）, color_hex（如'FF0000'）。"
            ),
            func=set_font_color_fn,
        ),
        StructuredTool.from_function(
            name="set_background_color",
            description="设置幻灯片背景颜色。参数：slide_name, color_hex（如'ADD8E6'）。",
            func=set_background_color_fn,
        ),
        StructuredTool.from_function(
            name="replace_text",
            description="将幻灯片中的 old_text 替换为 new_text。参数：slide_name, old_text, new_text。",
            func=replace_text_fn,
        ),
        StructuredTool.from_function(
            name="set_table_cell_text",
            description=(
                "修改表格单元格文字。参数：slide_name, table_index（从0开始）, row（行，从0开始）, col（列，从0开始）, text。"
                "先用 get_slide_info 确认表格结构。"
            ),
            func=set_table_cell_text_fn,
        ),
        StructuredTool.from_function(
            name="set_table_cell_bg_color",
            description="修改表格单元格背景色。参数：slide_name, table_index, row, col, color_hex。",
            func=set_table_cell_bg_color_fn,
        ),
        StructuredTool.from_function(
            name="add_table_row",
            description="在表格末尾添加一行（复制最后一行格式）。参数：slide_name, table_index。",
            func=add_table_row_fn,
        ),
        StructuredTool.from_function(
            name="delete_table_row",
            description="删除表格中指定行。参数：slide_name, table_index, row_index（从0开始）。",
            func=delete_table_row_fn,
        ),
        StructuredTool.from_function(
            name="add_table_col",
            description="在表格末尾添加一列（复制最后一列格式）。参数：slide_name, table_index。",
            func=add_table_col_fn,
        ),
        StructuredTool.from_function(
            name="delete_table_col",
            description="删除表格中指定列。参数：slide_name, table_index, col_index（从0开始）。",
            func=delete_table_col_fn,
        ),
        StructuredTool.from_function(
            name="move_shape",
            description=(
                "移动幻灯片中的形状。参数：slide_name, shape_name（来自 get_slide_info 的 name 字段，"
                "或占位符类型如 'title'）, dx_cm（水平偏移，正=右）, dy_cm（垂直偏移，正=下）。"
            ),
            func=move_shape_fn,
        ),
        StructuredTool.from_function(
            name="render_preview",
            description="将当前修改渲染为预览图，返回图片文件名列表。无参数。每次修改结束后调用。",
            func=render_preview_fn,
        ),
    ]


# ---------------------------------------------------------------------------
# Graph builder & runner
# ---------------------------------------------------------------------------

def build_graph(session_id: str):
    api_key = os.getenv("QWEN_API_KEY")
    base_url = os.getenv("QWEN_BASE_URL")
    model = os.getenv("QWEN_MODEL", "qwen-plus")
    if not api_key:
        raise RuntimeError("缺少环境变量 QWEN_API_KEY")

    llm = ChatOpenAI(
        model=model,
        api_key=api_key,
        base_url=base_url,
        temperature=0,
        use_responses_api=False,
    )
    tools = _build_tools(session_id)
    return create_react_agent(model=llm, tools=tools, prompt=SYSTEM_PROMPT)


def _final_text_from_messages(messages: list) -> str:
    for m in reversed(messages):
        if isinstance(m, AIMessage):
            if getattr(m, "tool_calls", None):
                continue
            content = m.content
            if isinstance(content, str) and content.strip():
                return content.strip()
    return "（操作完成）"


def run_agent(session_id: str, message: str) -> str:
    graph = build_graph(session_id)
    result = graph.invoke(
        {"messages": [{"role": "user", "content": message}]},
        config={"recursion_limit": 50},
    )
    msgs = result.get("messages") or []
    return _final_text_from_messages(msgs)
