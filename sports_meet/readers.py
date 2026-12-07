"""读取 Excel、Word、PDF 和 CSV 素材，保留来源位置。

学生任务：补全本文件中标注 TODO 的函数，其余代码已提供。
"""

import csv

import pdfplumber
from docx import Document
from openpyxl import load_workbook
from pypdf import PdfReader

from .models import Issue
from .parsers import parse_announcement, parse_rules


def read_roster(path):
    """读取报名表的「报名」工作表，返回带 source 的字典列表。

    source 的格式为“报名表.xlsx 工作表 报名 第 N 行”，N 是 Excel 中的行号。

    提示：openpyxl 用 load_workbook(path, read_only=True, data_only=True) 打开，
    用 workbook["报名"] 取工作表，iter_rows(values_only=True) 逐行读取。
    第一行是表头；数据行用 dict(zip(表头, 值)) 组成字典并加上 source。
    跳过全空行；结束时用 workbook.close() 关闭。
    """
    # TODO 13
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook["报名"].iter_rows(values_only=True)
        headers = next(rows)

        records = []
        for row_no, row in enumerate(rows, start=2):
            # 全空行：所有单元格都是 None 或纯空白
            if all(v is None or str(v).strip() == "" for v in row):
                continue

            # 非空行：保留其中的 None 单元格，不做过滤
            record = dict(zip(headers, row))
            record["source"] = f"{path.name} 工作表 报名 第 {row_no} 行"
            records.append(record)

        return records
    finally:
        workbook.close()

    # raise NotImplementedError("TODO 13：read_roster 尚未实现")


def read_events(path):
    """读取秩序册，返回 (项目设置行列表, 正文规则字典)。

    source 的格式为“秩序册.docx 表 N 第 M 行”。

    提示：python-docx 用 Document(path) 打开，document.paragraphs 是段落，
    document.tables 是表格。先把全部段落文字拼起来交给 parse_rules()。
    再逐个表格找首个非空行作表头，只有表头含「项目编号」的表格才读取，
    其余表格跳过。数据行同样组成带 source 的字典。
    没有读到任何项目行时抛出 ValueError。
    """
    # TODO 14
    document = Document(path)
    # 全部段落文字拼接后交给parse_rules()
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    rules = parse_rules(text)
    rows = []
    for table_no, table in enumerate(document.tables, start=1):
        headers = None
        for row_no, row in enumerate(table.rows, start=1):
            cells = [cell.text.strip() for cell in row.cells]

            # 全空行跳过，既可能是表头前的空行，也可能是数据中的空行
            if all(cell == "" for cell in cells):
                continue
            # 还没有表头：首个非空行就是表头
            if headers is None:
                headers = cells
                if "项目编号" not in headers:
                    # 不含项目编号 → 整张表不是项目设置表，跳出内层循环
                    break
                # 含项目编号 → 表头已确定，继续读数据行
                continue

            # 数据行：保留 None/空单元格，按表头组成字典
            record = dict(zip(headers, cells))
            record["source"] = f"{path.name} 表 {table_no} 第 {row_no} 行"
            rows.append(record)

    if not rows:
        raise ValueError("没有读到任何项目行")

    return rows, rules

    # raise NotImplementedError("TODO 14：read_events 尚未实现")


def read_pdf_text(path):
    """读取文本型 PDF 成绩公告，返回带 source 的字典列表。

    每条记录包含学号、项目、成绩和 source。
    source 的格式为“成绩公告.pdf 第 P 页 第 N 行”。

    提示：pypdf 用 PdfReader(stream) 逐页读取，page.extract_text() 取正文。
    每页正文交给 parse_announcement()，再把每条成绩行换成统一的中文字段。
    """
    # TODO 15
    records = []
    with path.open('rb') as stream:
        reader = PdfReader(stream)
        for page_no, page in enumerate(reader.pages, start=1):
            text = page.extract_text() or ""

            report = parse_announcement(text)
            for item in report["results"]:
                records.append(
                    {
                        "学号": item["student_id"],
                        "项目": report["event"],
                        "成绩": item["result"],
                        "source": f"{path.name} 第 {page_no} 页 第 {item['line']} 行",
                    }
                )
    return records

    # raise NotImplementedError("TODO 15：read_pdf_text 尚未实现")


def read_pdf_table(path):
    """读取带边框表格的 PDF 成绩表，返回带 source 的字典列表。

    source 的格式为“成绩表.pdf 第 P 页 表 T 第 N 行”。

    提示：pdfplumber.open(path) 打开，page.extract_tables() 返回本页识别到的表格，
    每个表格是单元格列表的列表。首个非空行作表头，其余行组成带 source 的字典。
    """
    # TODO 16
    records = []
    with pdfplumber.open(path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):
            for table_no, table in enumerate(page.extract_tables() or [], start=1):
                headers = None
                for row_no, row in enumerate(table, start=1):
                    # PDF 表格空单元格可能是 None，统一转成去空白的字符串
                    cells = [
                        "" if cell is None else str(cell).strip()
                        for cell in row
                    ]
                    if not any(cells):
                        continue
                    # 首个非空行作表头，跳过不计入数据行
                    if headers is None:
                        headers = cells
                        continue
                    record = dict(zip(headers, cells))
                    record["source"] = (
                        f"{path.name} 第 {page_no} 页 表 {table_no} 第 {row_no} 行"
                    )
                    records.append(record)
    return records

    # raise NotImplementedError("TODO 16：read_pdf_table 尚未实现")


def read_csv(path):
    """读取 UTF-8 CSV 成绩文件，返回带 source 的字典列表。"""
    records = []
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        for row in reader:
            record = dict(row)
            record["source"] = f"{path.name} 第 {reader.line_num} 行"
            records.append(record)
    return records


RESULT_READERS = (
    ("成绩公告.pdf", read_pdf_text),
    ("成绩表.pdf", read_pdf_table),
    ("终点记录.csv", read_csv),
)


def read_all_results(folder):
    """依次读取三类成绩来源，返回 (原始记录列表, 文件级异常列表)。

    某个文件读取失败时记录异常，并继续处理后面的文件。
    """
    records, issues = [], []
    for filename, reader in RESULT_READERS:
        try:
            records.extend(reader(folder / filename))
        except Exception as error:
            issues.append(
                Issue("文件失败", filename, f"{type(error).__name__}：{error}")
            )
    return records, issues
