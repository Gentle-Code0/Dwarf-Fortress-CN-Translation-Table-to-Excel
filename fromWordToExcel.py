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
          "时间": [(en, zh), ...],
          "环境": [...]
      },
      "人物": {
          "劳动": [...]
      }
    }
    """
    data = {}

    current_main = None
    current_sub = None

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
            data.setdefault(current_main, {})
            i += 1
            continue

        # 二级标题：形如 `=== 时间 ===`（两端各三个等号）
        if line.startswith("===") and line.endswith("===") and current_main:
            current_sub = line.strip("=").strip()
            data[current_main].setdefault(current_sub, [])
            i += 1
            continue

        # 表格开始
        if line.startswith("{|"):
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("|}"):
                row = lines[i].strip()

                # 匹配 | 英文 || 中文
                m_row = re.match(r"\|\s*(.*?)\s*\|\|\s*(.*?)\s*$", row)
                if m_row and current_main:
                    # 如果没有子类别，使用主类别名作为子类别名
                    effective_sub = current_sub if current_sub else current_main
                    if effective_sub not in data[current_main]:
                        data[current_main][effective_sub] = []
                    
                    en = m_row.group(1).strip()
                    zh = m_row.group(2).strip()
                    data[current_main][effective_sub].append((en, zh))
                i += 1
        i += 1

    return data


def export_to_excel(data, output_dir="output_excels"):
    os.makedirs(output_dir, exist_ok=True)

    for main_cat, subcats in data.items():
        excel_path = os.path.join(output_dir, f"{main_cat}.xlsx")

        # 先筛选出有数据的子类，避免生成没有工作表的空工作簿
        non_empty_subcats = {k: v for k, v in subcats.items() if v}
        if not non_empty_subcats:
            print(f"跳过：{excel_path}（无可导出的数据）")
            continue

        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            for sub_cat, rows in non_empty_subcats.items():
                df = pd.DataFrame(rows, columns=["英文名", "译名"])
                df.to_excel(writer, sheet_name=sub_cat[:31], index=False)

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
