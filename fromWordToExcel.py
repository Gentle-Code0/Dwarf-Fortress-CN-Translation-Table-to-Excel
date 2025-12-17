import re
import os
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

        # 一级标题 == 世界 ==
        m1 = re.match(r"==\s*(.+?)\s*==", line)
        if m1:
            current_main = m1.group(1)
            data[current_main] = {}
            i += 1
            continue

        # 二级标题 === 时间 ===
        m2 = re.match(r"===\s*(.+?)\s*===", line)
        if m2 and current_main:
            current_sub = m2.group(1)
            data[current_main][current_sub] = []
            i += 1
            continue

        # 表格开始
        if line.startswith("{|"):
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("|}"):
                row = lines[i].strip()

                # 匹配 | 英文 || 中文
                m_row = re.match(r"\|\s*(.*?)\s*\|\|\s*(.*?)\s*$", row)
                if m_row and current_main and current_sub:
                    en = m_row.group(1).strip()
                    zh = m_row.group(2).strip()
                    data[current_main][current_sub].append((en, zh))
                i += 1
        i += 1

    return data


def export_to_excel(data, output_dir="output_excels"):
    os.makedirs(output_dir, exist_ok=True)

    for main_cat, subcats in data.items():
        excel_path = os.path.join(output_dir, f"{main_cat}.xlsx")
        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            for sub_cat, rows in subcats.items():
                if not rows:
                    continue
                df = pd.DataFrame(rows, columns=["英文名", "译名"])
                df.to_excel(writer, sheet_name=sub_cat[:31], index=False)

        print(f"已生成：{excel_path}")


if __name__ == "__main__":
    docx_path = "译名表.docx"   # ← 改成你的文件名
    text = read_docx_text(docx_path)
    parsed = parse_wiki_tables(text)
    export_to_excel(parsed)
