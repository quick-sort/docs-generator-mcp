import os

from fastmcp import FastMCP
from starlette.requests import Request
from starlette.responses import FileResponse, JSONResponse

from tools.excel_tools import register_excel_tools
from tools.word_tools import register_word_tools

# ── 路径配置 ──────────────────────────────────────────────────────────────────
DOWNLOAD_BASE_URL = os.environ.get("DOWNLOAD_BASE_URL", "http://localhost:8000")
EXCEL_TEMPLATE_DIR = os.environ.get("EXCEL_TEMPLATE_DIR", os.path.join(os.path.dirname(__file__), "templates", "excel"))
WORD_TEMPLATE_DIR = os.environ.get("WORD_TEMPLATE_DIR", os.path.join(os.path.dirname(__file__), "templates", "word"))
OUTPUT_DIR = os.environ.get("OUTPUT_DIR", os.path.join(os.path.dirname(__file__), "output"))
SCHEMA_DIR = os.environ.get("SCHEMA_DIR", os.path.join(os.path.dirname(__file__), "schemas"))

os.makedirs(OUTPUT_DIR, exist_ok=True)

mcp = FastMCP(
    name="docs-generator",
    instructions="""
你是一个文档生成助手，支持 Excel 表格自动填写和 Word 模板文档生成两种能力。

═══════════════════════════════════════════════════════════
第一部分：Excel 表格处理
═══════════════════════════════════════════════════════════

### 场景 A：分析未知 Excel 表格结构、生成 Schema

1. 调用 preview_excel_structure(file_path) 预览文件
   - 仔细阅读【系统全局雷达提示】！如有多个区块，多次调整 start_row 参数扫描
2. 深度分析：有几个表？表头在哪行？是否有横向多级表头？
3. 调用 save_template_schema(template_name, schema_json_str) 保存配置
   - 必须使用 tables 数组格式
   - 必须将 "C" 列加入 y_context_columns

### 场景 B：根据参考资料批量填写 Excel

1. 调用 load_and_parse_with_schema(file_path, schema_name) 初始化
2. 调用 get_all_tasks_context() 获取所有待填任务
3. 将参考资料与任务列表精准匹配
4. 调用 batch_fill_cells(fill_json_str) 批量写入
   - 没提到的特性直接跳过，禁止输出"未提及"
   - 格式：[{"r": 行号, "c": 列号, "v": "值"}]

═══════════════════════════════════════════════════════════
第二部分：Word 模板文档生成
═══════════════════════════════════════════════════════════

第一步：调用 list_templates()，获取可用模板列表展示给用户
第二步：调用 get_template_schema(template_name)，获取字段结构和填写说明
第三步：调用 prepare_field_data(user_input, schema)，自动提取字段值
        - 若 ready=true，直接进入第四步
        - 若 ready=false，提示用户补充缺失字段
第四步：调用 generate_doc(template_name, data)，生成文件，将 download_url 返回用户

注意事项：
- data 的 key 必须与 get_template_schema 返回的字段名完全一致，不要加花括号
- 若用户未提供某字段的值，用空字符串 "" 占位
""",
)

# 注册所有工具
register_excel_tools(mcp, DOWNLOAD_BASE_URL, SCHEMA_DIR, OUTPUT_DIR)
register_word_tools(mcp, DOWNLOAD_BASE_URL, WORD_TEMPLATE_DIR, OUTPUT_DIR)


# ── 统一下载接口 ─────────────────────────────────────────────────────────────
@mcp.custom_route("/download/{file_id:path}", methods=["GET"])
async def download_file(request: Request) -> FileResponse:
    """
    统一下载接口（与 MCP 服务共用 8000 端口）。

    Excel 文件：file_id 为完整文件名（如 CTQ-P000212_output.xlsx）→ 精确匹配
    Word 文件：file_id 为不带扩展名的 ID（如 8D-test_ab3x）→ 追加 .docx 匹配
    """
    file_id = request.path_params["file_id"]

    # 先尝试精确匹配（覆盖 .xlsx 及其他带扩展名的文件）
    exact_path = os.path.join(OUTPUT_DIR, file_id)
    if os.path.exists(exact_path):
        return FileResponse(path=exact_path, filename=file_id)

    # 回退：追加 .docx 扩展名（Word generate_doc 返回的 file_id 不含扩展名）
    docx_path = os.path.join(OUTPUT_DIR, f"{file_id}.docx")
    if os.path.exists(docx_path):
        return FileResponse(path=docx_path, filename=f"{file_id}.docx")

    return JSONResponse({"detail": "File not found"}, status_code=404)


if __name__ == "__main__":
    mcp.run(transport="streamable-http", host="0.0.0.0", port=8000)
