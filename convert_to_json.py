#!/usr/bin/env python3
"""将 questions.xlsx 转换为 questions.json"""

import zipfile
import xml.etree.ElementTree as ET
import json
import re

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XLSX_PATH = "/home/zxx/project/Quiz/questions.xlsx"
OUTPUT_PATH = "/home/zxx/project/Quiz/questions.json"


def get_shared_strings(z: zipfile.ZipFile) -> list[str]:
    ss_xml = z.read("xl/sharedStrings.xml").decode("utf-8")
    root = ET.fromstring(ss_xml)
    strings = []
    for si in root.findall(f"{{{NS}}}si"):
        t = si.find(f"{{{NS}}}t")
        if t is not None:
            strings.append(t.text or "")
        else:
            parts = [c.text for c in si.iter(f"{{{NS}}}t") if c.text]
            strings.append("".join(parts))
    return strings


def read_sheet(z: zipfile.ZipFile, sheet_file: str, shared_strings: list[str]) -> list[list[str]]:
    xml_data = z.read(sheet_file).decode("utf-8")
    root = ET.fromstring(xml_data)
    rows = []
    for row in root.findall(f".//{{{NS}}}row"):
        row_data = []
        for cell in row.findall(f"{{{NS}}}c"):
            cell_type = cell.get("t", "")
            v = cell.find(f"{{{NS}}}v")
            if v is not None and v.text is not None:
                row_data.append(shared_strings[int(v.text)] if cell_type == "s" else v.text)
            else:
                row_data.append("")
        rows.append(row_data)
    return rows


def get_sheet_names(z: zipfile.ZipFile) -> list[str]:
    """获取所有 sheet 文件名"""
    sheets = []
    for name in z.namelist():
        if re.match(r'xl/worksheets/sheet\d+\.xml', name):
            sheets.append(name)
    return sorted(sheets)


def parse_option_letter(opt_text: str) -> str:
    """从选项文本中提取字母，如 'A. xxx' -> 'A'"""
    match = re.match(r'^([A-Z])[.、\s]', opt_text.strip())
    if match:
        return match.group(1)
    return opt_text[0] if opt_text else ''


def convert_excel_to_json():
    questions = []

    with zipfile.ZipFile(XLSX_PATH) as z:
        ss = get_shared_strings(z)
        sheet_files = get_sheet_names(z)

        for sheet_file in sheet_files:
            # 根据 sheet 名称判断题型
            is_multi = "sheet2" in sheet_file or "多选" in sheet_file
            q_type = "多选题" if is_multi else "单选题"

            rows = read_sheet(z, sheet_file, ss)
            # 跳过表头行
            for row in rows[1:]:
                if not row or not row[0].strip():
                    continue

                q_id = row[0].strip()
                answer = row[1].strip().upper() if len(row) > 1 else ""
                text = row[2].strip() if len(row) > 2 else ""

                # 选项从列3开始，取非空值
                raw_options = [row[i].strip() for i in range(3, len(row))
                               if i < len(row) and row[i].strip()]

                # 构建 options 字典，按选项字母为 key
                options = {}
                for opt in raw_options:
                    letter = parse_option_letter(opt)
                    if letter:
                        # 去掉选项字母，只保留内容
                        content = re.sub(r'^[A-Z][.、\s]+', '', opt).strip()
                        options[letter] = content

                if text:
                    questions.append({
                        "type": q_type,
                        "question": text,
                        "options": options,
                        "answer": answer,
                        "knowledge": ""
                    })

    result = {"questions": questions}

    with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=4)

    print(f"转换完成，共 {len(questions)} 道题目，输出到 {OUTPUT_PATH}")


if __name__ == "__main__":
    convert_excel_to_json()
