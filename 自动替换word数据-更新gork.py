import openpyxl
from docx import Document
from docx.shared import RGBColor
import os


# ========================================
#               配置路径（请修改为实际路径）
# ========================================
EXCEL_FILE = r"E:\能投物流\1合并报表\2025\11月\预算执行分析\预算执行分析样表\预算执行分析样表-11月.xlsx"
TEMPLATE_FILE = r"E:\能投物流\1合并报表\2025\11月\预算执行分析\预算执行分析样表\物流公司快报分析模版.docx"
OUTPUT_FILE = r"E:\能投物流\1合并报表\2025\11月\预算执行分析\预算执行分析样表\物流公司快报分析11月.docx"


# ========================================
#           读取 Excel 替换字典（带千分位）
# ========================================
def load_replace_dict(excel_file):
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    ws = wb["自动化数据"]

    replace_dict = {}
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or len(row) < 2:
            continue
        key = row[0]
        value = row[1]
        if not key or value is None:
            continue

        cell = ws.cell(row=i, column=2)
        fmt = str(cell.number_format or "")
        if isinstance(value, (int, float)) and "%" in fmt:
            value = f"{value * 100:.2f}%"
        elif isinstance(value, (int, float)):
            value = f"{value:,.2f}"  # 千分位 + 两位小数

        replace_dict[str(key).strip()] = str(value).strip()

    return wb, replace_dict


# ========================================
#          占位符替换（标红）
# ========================================
def replace_in_paragraph(paragraph, replace_dict):
    if not paragraph.runs:
        return

    full_text = "".join(run.text for run in paragraph.runs)
    if "{{" not in full_text:
        return

    for key, value in replace_dict.items():
        placeholder = f"{{{{{key}}}}}"
        while placeholder in full_text:
            idx = full_text.index(placeholder)
            end_idx = idx + len(placeholder)

            run_positions = []
            current_pos = 0
            for r_i, run in enumerate(paragraph.runs):
                run_len = len(run.text)
                if current_pos + run_len > idx and current_pos < end_idx:
                    run_positions.append(r_i)
                current_pos += run_len

            if not run_positions:
                break

            first_run = paragraph.runs[run_positions[0]]
            last_run = paragraph.runs[run_positions[-1]]

            start_in_first = idx - sum(len(paragraph.runs[i].text) for i in range(run_positions[0]))
            end_in_last = end_idx - sum(len(paragraph.runs[i].text) for i in range(run_positions[-1]))

            before = first_run.text[:start_in_first]
            after = last_run.text[end_in_last:]

            for i in run_positions:
                paragraph.runs[i].text = ""

            first_run.text = before + value + after
            first_run.font.color.rgb = RGBColor(255, 0, 0)

            full_text = full_text.replace(placeholder, value, 1)


# ========================================
#           工具函数：表格操作
# ========================================
def find_keyword_row(table, keyword):
    for i, row in enumerate(table.rows):
        for cell in row.cells:
            if keyword in cell.text:
                return i
    return None


def find_table_by_keywords(doc, start_kw, end_kw):
    for table in doc.tables:
        if find_keyword_row(table, start_kw) is not None and find_keyword_row(table, end_kw) is not None:
            return table
    raise ValueError(f"未找到含关键词：{start_kw} 和 {end_kw} 的表格")


def get_row_range_inclusive(table, start_kw, end_kw):
    """
    包含起始行和结束行（例如：资产总额 → 五项重点费用 都包含）
    """
    s = find_keyword_row(table, start_kw)
    e = find_keyword_row(table, end_kw)
    if s is None or e is None or s > e:
        raise ValueError(f"无法确定行范围：{start_kw} → {end_kw}")
    return list(range(s, e + 1))  # 包含 e


def get_excel_range(ws, min_row, max_row, min_col, max_col):
    data = []
    for r in ws.iter_rows(min_row=min_row, max_row=max_row,
                          min_col=min_col, max_col=max_col, values_only=False):
        row_vals = []
        for cell in r:
            value = cell.value
            fmt = str(cell.number_format or "")
            row_vals.append((value, fmt))
        data.append(row_vals)
    return data


def format_value_with_comma(value, number_format):
    """
    统一格式：数字 → 千分位 + 两位小数
              百分比 → xx.xx%
    """
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        if "%" in number_format:
            return f"{value * 100:.2f}%"  # 百分比不加千分位
        else:
            return f"{value:,.2f}"  # 千分位 + 两位小数
    return str(value)


# ========================================
#     写入 Word（从第2列开始，带千分位）
# ========================================
def write_excel_to_word(table, row_range, excel_data, start_col=1):
    if len(row_range) != len(excel_data):
        print(f"行数不匹配: Word {len(row_range)} 行, Excel {len(excel_data)} 行")
    for w_r, ex_r in zip(row_range, excel_data):
        cells = table.rows[w_r].cells
        for col_idx, (value, fmt) in enumerate(ex_r):
            word_col = col_idx + start_col
            if word_col < len(cells):
                para = cells[word_col].paragraphs[0]
                run = para.runs[0] if para.runs else para.add_run()
                run.text = format_value_with_comma(value, fmt)


# ========================================
#                  主流程
# ========================================
def main():
    print("开始处理预算执行分析报表...")

    # 1. 加载 Excel
    if not os.path.exists(EXCEL_FILE):
        print(f"Excel 文件不存在: {EXCEL_FILE}")
        return
    wb, replace_dict = load_replace_dict(EXCEL_FILE)

    # 2. 打开 Word 模板
    if not os.path.exists(TEMPLATE_FILE):
        print(f"Word 模板不存在: {TEMPLATE_FILE}")
        return
    doc = Document(TEMPLATE_FILE)

    # 3. 占位符替换（标红 + 千分位）
    print("替换占位符（带千分位）...")
    for para in doc.paragraphs:
        replace_in_paragraph(para, replace_dict)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_paragraph(para, replace_dict)

    # 4. 填充表格（包含首尾行 + 千分位）
    try:
        ws1 = wb["主要指标"]
        ws2 = wb["运营指标"]

        # ==================== 表1：包含“资产总额”到“五项重点费用” ====================
        excel1 = get_excel_range(ws1, 5, 15, 3, 10)  # C5:J15 → 11行
        table1 = find_table_by_keywords(doc, "资产总额", "五项重点费用")
        rows1 = get_row_range_inclusive(table1, "资产总额", "五项重点费用")  # 包含两端
        write_excel_to_word(table1, rows1, excel1, start_col=1)
        print(f"表1 填充完成（{len(rows1)} 行，包含首尾，千分位）")

        # ==================== 表2：包含“贸易业务”到“国际业务” ====================
        excel2 = get_excel_range(ws2, 36, 38, 2, 7)  # B36:G38
        table2 = find_table_by_keywords(doc, "贸易业务", "国际业务")
        rows2 = get_row_range_inclusive(table2, "贸易业务", "国际业务")
        write_excel_to_word(table2, rows2, excel2, start_col=1)
        print(f"表2 填充完成（{len(rows2)} 行，包含首尾，千分位）")

        # ==================== 表3：包含“贸易业务1”到“国际业务1” ====================
        excel3 = get_excel_range(ws2, 43, 45, 2, 7)  # B43:G45
        table3 = find_table_by_keywords(doc, "贸易业务1", "国际业务1")
        rows3 = get_row_range_inclusive(table3, "贸易业务1", "国际业务1")
        write_excel_to_word(table3, rows3, excel3, start_col=1)
        print(f"表3 填充完成（{len(rows3)} 行，包含首尾，千分位）")

    except Exception as e:
        print(f"表格填充出错: {e}")

    # 5. 保存
    try:
        doc.save(OUTPUT_FILE)
        print(f"完成！文件已保存（所有数字带千分位）：\n   {OUTPUT_FILE}")
    except Exception as e:
        print(f"保存失败: {e}")


if __name__ == "__main__":
    main()