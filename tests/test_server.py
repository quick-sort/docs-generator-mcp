import asyncio
import json
import os

import pytest

# Ensure test environment uses local paths
os.environ.setdefault("EXCEL_TEMPLATE_DIR", os.path.join(os.path.dirname(__file__), "..", "templates", "excel"))
os.environ.setdefault("WORD_TEMPLATE_DIR", os.path.join(os.path.dirname(__file__), "..", "templates", "word"))
os.environ.setdefault("OUTPUT_DIR", os.path.join(os.path.dirname(__file__), "..", "output"))
os.environ.setdefault("SCHEMA_DIR", os.path.join(os.path.dirname(__file__), "..", "schemas"))


@pytest.fixture(scope="module")
def mcp_server():
    from server import mcp
    return mcp


def test_tools_registered(mcp_server):
    """10 个工具全部注册"""
    tools = asyncio.run(mcp_server.list_tools())
    names = sorted(t.name for t in tools)
    expected = sorted([
        "batch_fill_cells",
        "generate_doc",
        "get_all_tasks_context",
        "get_placeholders",
        "get_template_schema",
        "list_templates",
        "load_and_parse_with_schema",
        "prepare_field_data",
        "preview_excel_structure",
        "save_template_schema",
    ])
    assert names == expected
    assert len(tools) == 10


def test_download_route_exists(mcp_server):
    """下载路由已注册"""
    app = mcp_server.http_app()
    paths = [r.path for r in app.routes if hasattr(r, "path")]
    assert "/download/{file_id:path}" in paths


def test_mcp_route_exists(mcp_server):
    """MCP 协议路由已注册"""
    app = mcp_server.http_app()
    paths = [r.path for r in app.routes if hasattr(r, "path")]
    assert "/mcp" in paths


def test_excel_tools_importable():
    """Excel 工具模块可正常导入"""
    from tools.excel_tools import register_excel_tools
    assert callable(register_excel_tools)


def test_word_tools_importable():
    """Word 工具模块可正常导入"""
    from tools.word_tools import register_word_tools
    assert callable(register_word_tools)


def test_list_templates(mcp_server):
    """list_templates 返回 Word 模板列表"""
    result = asyncio.run(mcp_server.call_tool("list_templates", {}))
    # ToolResult.content 是 content block 列表
    text = result.content[0].text
    templates = json.loads(text)
    assert isinstance(templates, list)
    assert any("8D" in t for t in templates)
