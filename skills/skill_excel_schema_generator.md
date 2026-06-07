---
name: Excel结构分析与Schema生成
description: 当用户要求“分析未知 Excel 表格结构、提取表头、全局雷达扫描、生成并保存 JSON Schema 配置文件”时，必须加载此技能。
---

# 🛠️ 技能：模板分析与 Schema 生成工作流

## 1. 扫描与全局探测
用户会提供文件路径。你必须首先调用 `preview_excel_structure` 工具预览文件。（如有指定 sheet_name 请传入）。
**极其重要**：仔细阅读返回结果顶部的【系统全局雷达提示】！如果提示有多个区块，你必须多次修改 `start_row` 参数调用预览，把所有区块看一遍。

## 2. 深度思考 (Chain of Thought)
分析有几个表？表头在哪行？是否有横向多级表头？

## 3. 保存 Schema
必须调用 `save_template_schema` 工具保存配置。
**强制要求**：使用 `tables` 数组格式，并且强制将 "C" 列加入 `y_context_columns`（如 `["B", "C", "D"]`），格式严格如下：

```json
{
  "sheet_name": "Sheet名字",
  "tables": [
    {
      "table_name": "子表名字",
      "header_row_index": 9,
      "data_start_row": 11,
      "y_context_columns": ["B", "C", "D"],
      "x_header_rows": [8, 9] 
    }
  ]
}