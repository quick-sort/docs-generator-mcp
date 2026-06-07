import json
import os

import openpyxl
import pandas as pd
from openpyxl.cell.cell import MergedCell

from .excel_state import FormState


def col_letter_to_index(letter: str) -> int:
    """辅助函数：将 'A', 'D' 转换为 pandas iloc 的索引 0, 3"""
    num = 0
    for c in letter:
        num = num * 26 + (ord(c.upper()) - ord('A')) + 1
    return num - 1


def register_excel_tools(mcp, download_base_url: str, schema_dir: str, output_dir: str):
    """注册所有 Excel 相关的 MCP 工具"""

    state = FormState()

    @mcp.tool()
    def preview_excel_structure(file_path: str, sheet_name: str = None, start_row: int = 0, max_rows: int = 50) -> str:
        """带全局雷达扫描的预览工具"""
        if not os.path.exists(file_path):
            return f"错误：找不到文件 {file_path}"

        try:
            target_sheet = sheet_name if sheet_name else 0
            df_full = pd.read_excel(file_path, sheet_name=target_sheet, header=None)
            total_rows = len(df_full)

            # 全局扫描：寻找疑似的表头区块
            potential_tables = []
            for r_idx, row in df_full.iterrows():
                non_empty_count = row.count()
                if non_empty_count > 3:
                    potential_tables.append(r_idx + 1)

            # 将连续的行号合并，只保留每个区块的起始行
            islands = []
            if potential_tables:
                islands.append(potential_tables[0])
                for i in range(1, len(potential_tables)):
                    if potential_tables[i] > potential_tables[i - 1] + 5:
                        islands.append(potential_tables[i])

            radar_report = f"【系统全局雷达提示】：该 Sheet 共有 {total_rows} 行。系统探测到疑似存在 {len(islands)} 个数据区块，它们大约分别在第 {islands} 行附近。请确保你的 Schema 包含所有这些表！\n\n"

            df = df_full.iloc[start_row:start_row + max_rows]

            def get_col_name(n):
                res = ""
                while n > 0:
                    n, remainder = divmod(n - 1, 26)
                    res = chr(65 + remainder) + res
                return res

            col_names = [get_col_name(i + 1) for i in range(len(df.columns))]
            output = [radar_report + f"--- 以下是第 {start_row + 1} 到 {start_row + len(df)} 行的详细视图 ---"]
            output.append("| Row | " + " | ".join(col_names) + " |")
            output.append("|---|" + "|".join(["---"] * len(col_names)) + "|")

            for r_idx, row in df.iterrows():
                row_vals = [" " if pd.isna(val) else str(val).replace("\n", " ") for val in row]
                actual_row = start_row + r_idx + 1
                output.append(f"| {actual_row} | " + " | ".join(row_vals) + " |")

            return "\n".join(output)
        except Exception as e:
            return f"读取预览失败: {str(e)}"

    @mcp.tool()
    def save_template_schema(template_name: str, schema_json_str: str) -> str:
        """保存大模型生成的模板 Schema 到本地 JSON 文件"""
        try:
            os.makedirs(schema_dir, exist_ok=True)
            schema_data = json.loads(schema_json_str)
            file_path = os.path.join(schema_dir, f"{template_name}_schema.json")

            with open(file_path, "w", encoding="utf-8") as f:
                json.dump(schema_data, f, ensure_ascii=False, indent=2)

            return f"Schema 已成功保存至 {file_path}"
        except json.JSONDecodeError:
            return "错误：提供的 schema_json_str 不是有效的 JSON 格式，请检查。"
        except Exception as e:
            return f"保存失败: {str(e)}"

    @mcp.tool()
    def load_and_parse_with_schema(file_path: str, schema_name: str) -> str:
        if not os.path.exists(file_path):
            return f"错误：文件 {file_path} 不存在"

        schema_path = os.path.join(schema_dir, f"{schema_name}_schema.json")
        if not os.path.exists(schema_path):
            return f"错误：找不到 Schema 文件 {schema_path}"

        try:
            with open(schema_path, 'r', encoding='utf-8') as f:
                schema = json.load(f)

            file_name, ext = os.path.splitext(file_path)
            state.output_path = f"{file_name}_output{ext}"
            wb = openpyxl.load_workbook(file_path)
            wb.save(state.output_path)

            target_sheet = schema.get("sheet_name")
            if not target_sheet or target_sheet not in wb.sheetnames:
                return f"错误：找不到指定的 Sheet '{target_sheet}'"

            state.current_sheet = target_sheet
            df = pd.read_excel(file_path, sheet_name=target_sheet, header=None)
            df_filled = df.ffill(axis=0)

            state.tasks = []

            tables_config = schema.get("tables", [schema])

            for tbl_idx, table_cfg in enumerate(tables_config):
                header_idx = table_cfg.get("header_row_index")
                start_idx = table_cfg.get("data_start_row")
                if not header_idx or not start_idx:
                    continue

                y_cols = [col_letter_to_index(c) for c in table_cfg.get("y_context_columns", [])]
                y_names = table_cfg.get("y_context_names", [])
                x_header_rows = table_cfg.get("x_header_rows", [header_idx])

                x_header_indices = [r - 1 for r in x_header_rows]
                start_row_idx = start_idx - 1

                # 确定当前表的扫描下限
                end_row_idx = len(df)
                if tbl_idx + 1 < len(tables_config):
                    end_row_idx = tables_config[tbl_idx + 1].get("header_row_index", len(df)) - 1

                # 处理多级横向表头
                last_col_idx = df.iloc[header_idx - 1].last_valid_index()
                if last_col_idx is None:
                    continue

                combined_headers = []
                for c_idx in range(last_col_idx + 1):
                    col_header_parts = []
                    for r_idx in x_header_indices:
                        val = df.iloc[r_idx, c_idx]
                        if pd.isna(val) or str(val).strip() == "":
                            for left_idx in range(c_idx - 1, -1, -1):
                                left_val = df.iloc[r_idx, left_idx]
                                if not pd.isna(left_val) and str(left_val).strip() != "":
                                    val = left_val
                                    break
                        if not pd.isna(val) and str(val).strip() != "" and "Unnamed" not in str(val):
                            col_header_parts.append(str(val).replace('\n', ''))
                    combined_headers.append(" - ".join(col_header_parts))

                # 物理真空防线
                empty_streak = 0
                for r_idx in range(start_row_idx, end_row_idx):
                    row_data = df.iloc[r_idx, :last_col_idx + 1]
                    if row_data.dropna().astype(str).str.strip().eq("").all() or row_data.isna().all():
                        empty_streak += 1
                        if empty_streak >= 4:
                            break
                        continue
                    else:
                        empty_streak = 0

                    for c_idx in range(last_col_idx + 1):
                        x_header = combined_headers[c_idx]
                        if not x_header:
                            continue

                        raw_val = df.iloc[r_idx, c_idx]
                        if pd.isna(raw_val) or str(raw_val).strip() == "":
                            y_context_parts = []
                            for i, col_idx in enumerate(y_cols):
                                val = str(df_filled.iloc[r_idx, col_idx]).replace('\n', ' ')
                                name = y_names[i] if i < len(y_names) else f"列{col_idx}"
                                y_context_parts.append(f"{name}: {val}")

                            state.tasks.append({
                                "row": r_idx + 1,
                                "col": c_idx + 1,
                                "x_header": x_header,
                                "y_context": " | ".join(y_context_parts)
                            })

            state.total_tasks = len(state.tasks)
            return f"✅ 解析成功！共遍历了 {len(tables_config)} 个子表。已启动空行防御机制，共识别出 {state.total_tasks} 个有效待填项。"

        except Exception as e:
            return f"解析失败: {str(e)}"

    @mcp.tool()
    def get_all_tasks_context() -> str:
        """一次性获取所有待填任务的完整列表"""
        if not state.tasks:
            return "任务队列为空"

        compact_tasks = []
        for t in state.tasks:
            compact_tasks.append({
                "r": t["row"],
                "c": t["col"],
                "y": t["y_context"],
                "x": t["x_header"]
            })
        return json.dumps(compact_tasks, ensure_ascii=False)

    @mcp.tool()
    def batch_fill_cells(fill_json_str: str) -> str:
        """接收大模型匹配好的 JSON 数组，一次性批量写入 Excel"""
        try:
            fills = json.loads(fill_json_str)
            wb = openpyxl.load_workbook(state.output_path)
            ws = wb[state.current_sheet] if state.current_sheet else wb.active

            count = 0
            for item in fills:
                r, c, v = item.get("r"), item.get("c"), item.get("v")
                if not r or not c or not v:
                    continue

                cell = ws.cell(row=r, column=c)
                if isinstance(cell, MergedCell):
                    for merged_range in ws.merged_cells.ranges:
                        if cell.coordinate in merged_range:
                            cell = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
                            break
                cell.value = str(v)
                count += 1

            wb.save(state.output_path)
            state.tasks = []
            filename = os.path.basename(state.output_path)
            download_url = f"{download_base_url}/download/{filename}"
            return f"✅ 批量写入成功！精准命中并填入了 {count} 条数据。下载地址：{download_url}（其余未匹配的格子已自动跳过并保留空白）"

        except json.JSONDecodeError:
            return "错误：传入的格式不是合法的 JSON，请检查。"
        except Exception as e:
            return f"批量写入失败: {str(e)}"
