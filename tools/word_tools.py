import json
import os
import random
import re
import string

from docxtpl import DocxTemplate


def _normalize_data_keys(data: dict) -> dict:
    """剥掉 Agent 可能误带的花括号，如 '{字段名}' → '字段名'"""
    cleaned = {}
    for k, v in data.items():
        k = re.sub(r"^\{\{(.+)\}\}$", r"\1", k.strip())
        k = re.sub(r"^\{(.+)\}$", r"\1", k.strip())
        cleaned[k] = v
    return cleaned


def _get_anthropic_client():
    """创建 Anthropic 客户端，支持环境变量配置"""
    import anthropic
    kwargs = {}
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    api_base = os.environ.get("ANTHROPIC_API_BASE")
    if api_key:
        kwargs["api_key"] = api_key
    if api_base:
        kwargs["base_url"] = api_base
    return anthropic.Anthropic(**kwargs)


def register_word_tools(mcp, download_base_url: str, template_dir: str, output_dir: str):
    """注册所有 Word 相关的 MCP 工具"""

    @mcp.tool()
    def list_templates() -> list[str]:
        """
        【第一步】获取所有可用的报告模板文件名列表。

        调用时机：用户想生成报告时，首先调用此工具，
                  将结果展示给用户，让用户选择要使用的模板。

        返回：模板文件名列表，例如 ["8D-report-v1.2.docx", "8D-report-v2.docx"]
        """
        if not os.path.exists(template_dir):
            return []
        return sorted(f for f in os.listdir(template_dir) if f.endswith(".docx"))

    @mcp.tool()
    def get_placeholders(template_name: str) -> list[str]:
        """
        【第二步】获取指定模板需要填写的所有字段名。

        调用时机：用户选定模板后，调用此工具获取字段列表，
                  然后逐一向用户收集每个字段的值。

        参数：
            template_name - 模板文件名，必须是 list_templates 返回的值之一
                            例如: "8D-report-v1.2.docx"

        返回：字段名列表，例如 ["小组负责人", "部门", "问题描述"]
              这些字段名就是 generate_doc 中 data 字典的 key。
        """
        path = os.path.join(template_dir, template_name)
        if not os.path.exists(path):
            return [f"错误: 找不到模板 '{template_name}'，请先调用 list_templates 确认文件名"]
        try:
            doc = DocxTemplate(path)
            return sorted(list(doc.get_undeclared_template_variables()))
        except Exception as e:
            return [f"错误: 读取模板失败 - {str(e)}"]

    @mcp.tool()
    def generate_doc(template_name: str, data: dict) -> dict:
        """
        【第三步】根据模板和填写数据生成 Word 报告文件。

        调用时机：已通过 get_placeholders 获取字段名，并向用户收集完所有值后调用。

        参数：
            template_name - 模板文件名，与第一步、第二步保持一致
                            例如: "8D-report-v1.2.docx"
            data          - 字段名到值的字典，key 必须与 get_placeholders 返回的字段名完全一致
                            例如: {"小组负责人": "张三", "部门": "生产部", "问题描述": "..."}
                            未知值用空字符串: {"备注": ""}

        返回：
            成功时: {
                "status": "success",
                "file_id": "8D-report-v1.2_ab3x",
                "download_url": "http://localhost:8081/download/8D-report-v1.2_ab3x",
                "unfilled": ["字段A"],      <- 未填写的字段，空列表表示全部填写完毕
                "message": "文件生成成功，请通过 download_url 下载"
            }
            失败时: {"status": "error", "message": "失败原因"}
        """
        template_path = os.path.join(template_dir, template_name)
        if not os.path.exists(template_path):
            return {
                "status": "error",
                "message": f"模板不存在: {template_name}，请先调用 list_templates 确认文件名",
            }

        data = _normalize_data_keys(data)

        try:
            doc = DocxTemplate(template_path)
            needed = doc.get_undeclared_template_variables()
            unfilled = sorted(needed - set(data.keys()))

            doc.render(data)

            base_name = os.path.splitext(template_name)[0]
            random_str = "".join(random.choices(string.ascii_lowercase + string.digits, k=4))
            file_id = f"{base_name}_{random_str}"
            output_path = os.path.join(output_dir, f"{file_id}.docx")
            doc.save(output_path)

            return {
                "status": "success",
                "file_id": file_id,
                "download_url": f"{download_base_url}/download/{file_id}",
                "unfilled": unfilled,
                "message": "文件生成成功，请通过 download_url 下载"
                if not unfilled else
                f"文件已生成，但以下字段未填写: {unfilled}，请通过 download_url 下载",
            }

        except Exception as e:
            return {"status": "error", "message": f"文档渲染失败: {str(e)}"}

    @mcp.tool()
    def get_template_schema(template_name: str) -> dict:
        """
        获取指定模板的字段结构和填写说明。
        若 .json 说明文件不存在，自动调用 LLM 根据占位符生成并保存。

        返回：
          {
              "填写说明": "模板整体用途描述",
              "待填内容": {
                  "字段名": "该字段的填写说明",
                  ...
              }
          }
        """
        template_path = os.path.join(template_dir, template_name)
        if not os.path.exists(template_path):
            return {"error": f"找不到模板 '{template_name}'，请先调用 list_templates 确认文件名"}

        schema_name = os.path.splitext(template_name)[0] + ".json"
        schema_path = os.path.join(template_dir, schema_name)

        # 有 .json 直接返回
        if os.path.exists(schema_path):
            with open(schema_path, "r", encoding="utf-8") as f:
                return json.load(f)

        # 没有 .json，从 docx 提取占位符，调用 LLM 生成说明
        try:
            doc = DocxTemplate(template_path)
            variables = sorted(doc.get_undeclared_template_variables())
        except Exception as e:
            return {"error": f"读取模板失败: {str(e)}"}

        if not variables:
            return {"error": f"模板 {template_name} 中未找到任何占位符"}

        fields_text = "\n".join(f"- {v}" for v in variables)
        prompt = f"""你是一个文档分析助手。以下是一个Word模版文件的占位符列表，模版文件名为 {template_name}。

占位符列表：
{fields_text}

请根据占位符名称推断每个字段的含义，生成一份字段说明。
只返回 JSON，不要有任何解释文字，格式如下：
{{
  "填写说明": "对整个模版用途的简短描述",
  "待填内容": {{
    "占位符名": "该字段代表什么，应该填写什么内容",
    ...
  }}
}}"""

        try:
            client = _get_anthropic_client()
            response = client.messages.create(
                model="claude-sonnet-4-20250514",
                max_tokens=2000,
                messages=[{"role": "user", "content": prompt}]
            )
            raw = next((block.text for block in response.content if hasattr(block, 'text')), "")
            raw = raw.strip()
            raw = re.sub(r"^```json|^```|```$", "", raw, flags=re.MULTILINE).strip()
            schema = json.loads(raw)
        except Exception as e:
            return {"error": f"LLM 生成字段说明失败: {str(e)}"}

        # 保存到 .json 文件，下次直接读取
        try:
            with open(schema_path, "w", encoding="utf-8") as f:
                json.dump(schema, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

        return schema

    @mcp.tool()
    def prepare_field_data(user_input: str, schema: dict) -> dict:
        """
        根据用户输入内容和模板字段描述，自动提取并生成字段字典。

        输入：
          user_input (str) — 用户描述的问题内容原文
          schema (dict) — get_template_schema 返回的完整结构

        输出：
          {
            "filled": {"字段名": "值", ...},
            "missing": {"字段名": "字段说明", ...},
            "ready": true/false
          }
        """
        field_descriptions = schema.get("待填内容", {})
        if not field_descriptions:
            return {"error": "schema 格式错误，缺少 '待填内容' 字段"}

        fields_text = "\n".join(
            f'- "{k}": {v}' for k, v in field_descriptions.items()
        )

        prompt = f"""你是一个信息提取助手。根据以下用户输入内容，提取出对应字段的值。

用户输入：
{user_input}

需要提取的字段及说明：
{fields_text}

要求：
1. 只提取用户输入中明确提到的信息，不要猜测或编造
2. 提取不到的字段，值设为 null
3. 只返回 JSON，不要有任何解释文字，格式：
{{
  "字段名": "提取到的值或null",
  ...
}}"""

        try:
            client = _get_anthropic_client()
            response = client.messages.create(
                model="claude-sonnet-4-20250514",
                max_tokens=1000,
                messages=[{"role": "user", "content": prompt}]
            )
            raw = next((block.text for block in response.content if hasattr(block, 'text')), "")
            raw = raw.strip()
            raw = re.sub(r"^```json|^```|```$", "", raw, flags=re.MULTILINE).strip()
            extracted = json.loads(raw)
        except json.JSONDecodeError:
            return {"error": f"LLM 返回内容解析失败: {raw}"}
        except Exception as e:
            return {"error": f"LLM 调用失败: {str(e)}"}

        filled = {}
        missing = {}

        for field, description in field_descriptions.items():
            value = extracted.get(field)
            if value and value != "null":
                filled[field] = value
            else:
                missing[field] = description

        return {
            "filled": filled,
            "missing": missing,
            "ready": len(missing) == 0
        }
