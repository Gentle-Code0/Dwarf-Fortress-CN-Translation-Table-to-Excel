import re
import os
import argparse
import pandas as pd
from docx import Document


def read_docx_text(path):
    """读取 docx 中的全部文本"""
    doc = Document(path)
    return "\n".join(p.text for p in doc.paragraphs)


def parse_wiki_tables(text):
    """
    解析灰机 wiki 格式
    返回结构：
    {
      "世界": {
          "时间": {
              "rows": [(en, zh, comment), ...],
              "notes": ["注释1", "注释2", ...]
          },
          "环境": {...}
      },
      "人物": {
          "劳动": {...}
      }
    }
    """
    data = {}

    current_main = None
    current_sub = None
    current_notes = []  # 收集当前分类下的注释

    lines = text.splitlines()
    i = 0

    while i < len(lines):
        line = lines[i].strip()

        # 一级标题：形如 `== 世界 ==`（两端各两个等号）
        if (
            line.startswith("==")
            and line.endswith("==")
            and not line.startswith("===")
            and not line.endswith("===")
        ):
            current_main = line.strip("=").strip()
            current_sub = None  # 重置子标题，避免跨主类别引用
            current_notes = []  # 重置注释列表
            data.setdefault(current_main, {})
            i += 1
            continue

        # 二级标题：形如 `=== 时间 ===`（两端各三个等号）
        if line.startswith("===") and line.endswith("===") and current_main:
            current_sub = line.strip("=").strip()
            current_notes = []  # 重置注释列表
            data[current_main].setdefault(current_sub, {"rows": [], "notes": []})
            i += 1
            continue

        # 收集注释行：以 * 开头的行
        if line.startswith("*") and current_main:
            note_text = line[1:].strip()  # 去掉开头的 *
            current_notes.append(note_text)
            i += 1
            continue

        # 表格开始
        if line.startswith("{|"):
            i += 1
            table_comment = ""  # 当前表格行的注释
            while i < len(lines) and not lines[i].strip().startswith("|}"): 
                row = lines[i].strip()

                # 表格内的注释行（以 * 开头）
                if row.startswith("*"):
                    table_comment = row[1:].strip()
                    i += 1
                    continue

                # 匹配 | 英文 || 中文
                m_row = re.match(r"\|\s*(.*?)\s*\|\|\s*(.*?)\s*$", row)
                if m_row and current_main:
                    # 如果没有子类别，使用主类别名作为子类别名
                    effective_sub = current_sub if current_sub else current_main
                    if effective_sub not in data[current_main]:
                        data[current_main][effective_sub] = {"rows": [], "notes": []}
                    
                    en = m_row.group(1).strip()
                    zh = m_row.group(2).strip()
                    data[current_main][effective_sub]["rows"].append((en, zh, table_comment))
                    table_comment = ""  # 重置行注释
                
                i += 1  # 必须在循环内递增，避免死循环
            i += 1  # 跳过 |} 行
            
            # 表格结束后，收集紧跟的注释行（以 * 开头）
            while i < len(lines):
                next_line = lines[i].strip()
                if next_line.startswith("*") and current_main:
                    note_text = next_line[1:].strip()
                    effective_sub = current_sub if current_sub else current_main
                    if effective_sub in data[current_main]:
                        data[current_main][effective_sub]["notes"].append(note_text)
                    i += 1
                elif next_line == "" or next_line.startswith("|-"):
                    # 跳过空行和表格分隔线
                    i += 1
                else:
                    # 遇到其他内容，停止收集注释
                    break
            continue
        i += 1

    return data


def export_to_excel(data, output_dir="output_excels"):
    os.makedirs(output_dir, exist_ok=True)

    for main_cat, subcats in data.items():
        excel_path = os.path.join(output_dir, f"{main_cat}.xlsx")

        # 先筛选出有数据的子类，避免生成没有工作表的空工作簿
        non_empty_subcats = {k: v for k, v in subcats.items() if v.get("rows")}
        if not non_empty_subcats:
            print(f"跳过：{excel_path}（无可导出的数据）")
            continue

        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            for sub_cat, content in non_empty_subcats.items():
                rows = content["rows"]
                notes = content["notes"]
                
                # 创建主数据表
                df = pd.DataFrame(rows, columns=["英文名", "译名", "注释"])
                df.to_excel(writer, sheet_name=sub_cat[:31], index=False)
                
                # 如果有类别级别的注释，添加到工作表底部
                if notes:
                    wb = writer.book
                    ws = wb[sub_cat[:31]]
                    start_row = len(rows) + 3  # 空一行后开始写注释
                    ws.cell(row=start_row, column=1, value="注释说明：")
                    for idx, note in enumerate(notes, start=1):
                        ws.cell(row=start_row + idx, column=1, value=f"• {note}")

        print(f"已生成：{excel_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="将灰机 wiki 表格从 docx 转换为多工作表的 Excel")
    parser.add_argument(
        "docx_path",
        nargs="?",
        default="译名表.docx",
        help="要解析的 docx 文件路径（默认：译名表.docx）",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="output_excels",
        help="输出目录（默认：output_excels）",
    )

    args = parser.parse_args()

    text = read_docx_text(args.docx_path)
    parsed = parse_wiki_tables(text)
    export_to_excel(parsed, output_dir=args.output_dir)
