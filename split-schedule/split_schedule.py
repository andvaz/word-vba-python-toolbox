# -*- coding: utf-8 -*-
import os
import re
import sys
import docx
from docx.shared import Mm, Pt
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

FONT_NAME = "Aptos"
FONT_SIZE_DATE = Pt(11)
FONT_SIZE_OR_TITLE = Pt(10)
FONT_SIZE_HEADER = Pt(9.5)
FONT_SIZE_BODY = Pt(9.5)
FONT_SIZE_SIGN = Pt(9.5)

HEADERS = [
    "№",
    "Ф.И.О. пациента, возраст, HbsAg, RW, HCV, ВИЧ (указывается пол. результат теста)",
    "Оплата",
    "Диагноз",
    "Операция",
    "Анестезия",
    "Оперирующая бригада",
    ""
]

COL_WIDTHS_MM = [10, 50, 18, 75, 55, 22, 27, 20]


def get_unique_output_path(out_dir, base_title, ext=".docx"):
    candidate = os.path.join(out_dir, f"{base_title}{ext}")
    if not os.path.exists(candidate):
        return candidate
    counter = 1
    while True:
        candidate = os.path.join(out_dir, f"{base_title} ({counter}){ext}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1


def set_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def set_fixed_table_layout(table, widths_mm):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    tblGrid = tbl.tblGrid
    for gridCol in list(tblGrid):
        tblGrid.remove(gridCol)
    for w_mm in widths_mm:
        gridCol = OxmlElement('w:gridCol')
        gridCol.set(qn('w:w'), str(int(round(w_mm * 56.6929))))
        tblGrid.append(gridCol)


def format_cell(cell, width_mm, top_dxa=20, bottom_dxa=20, left_dxa=50, right_dxa=50):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn('w:tcW')):
        tcPr.remove(existing)
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(int(round(width_mm * 56.6929))))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)

    for existing in tcPr.findall(qn('w:tcMar')):
        tcPr.remove(existing)
    tcMar = parse_xml(f'''
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top_dxa}" w:type="dxa"/>
            <w:bottom w:w="{bottom_dxa}" w:type="dxa"/>
            <w:left w:w="{left_dxa}" w:type="dxa"/>
            <w:right w:w="{right_dxa}" w:type="dxa"/>
        </w:tcMar>
    ''')
    tcPr.append(tcMar)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:cantSplit'))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))


def get_row_unique_cells(row):
    unique = []
    seen_tcs = set()
    for cell in row.cells:
        if cell._tc not in seen_tcs:
            seen_tcs.add(cell._tc)
            unique.append(cell.text.strip())
    return unique


def is_or_header(unique_cells):
    """
    Разделитель листов — только объединённая строка-заголовок
    (не больше 2 уникальных ячеек), начинающаяся с названия корпуса / операционной / ЦАХ.
    """
    if not unique_cells or len(unique_cells) > 2:
        return False
    joined = " ".join(c for c in unique_cells if c).strip()
    if not joined:
        return False
    return bool(re.match(
        r'^(Хирургический\s+корпус|Поликлинический\s+корпус|Операционная|ЦАХ)',
        joined,
        re.IGNORECASE
    ))


def is_excluded_or_title(title):
    cleaned = re.sub(r'\s+', ' ', (title or '')).strip()
    return bool(re.search(r'Поликлинический\s+корпус\s+ЦАХ', cleaned, re.IGNORECASE))


def normalize_or_title(raw_title):
    text = re.sub(r'[\r\n\t]+', ' ', raw_title)
    text = text.replace('Операционная№', 'Операционная №')
    text = re.sub(r'\s{2,}', ' ', text).strip()
    return text


def extract_date(doc, filename):
    m = re.search(r'\b(\d{2}\.\d{2}\.\d{4})\b', os.path.basename(filename))
    if m:
        return m.group(1)
    for p in doc.paragraphs:
        m = re.search(r'\b(\d{2}\.\d{2}\.\d{4})\b', p.text)
        if m:
            return m.group(1)
    return "ДД.ММ.ГГГГ"


def parse_schedule(src_doc):
    if not src_doc.tables:
        raise ValueError("В исходном документе не найдены таблицы.")
    src_table = max(src_doc.tables, key=lambda t: len(t.rows))

    blocks = []
    current_or = None
    current_rows = []

    for row in src_table.rows:
        u_cells = get_row_unique_cells(row)
        if not any(u_cells):
            continue

        first_col = u_cells[0] if u_cells else ""
        full_text = " ".join(u_cells)

        if first_col == "№" or "Ф.И.О. пациента" in full_text:
            continue

        if is_or_header(u_cells):
            if current_or is not None and not is_excluded_or_title(current_or):
                blocks.append((current_or, current_rows))
            current_or = normalize_or_title(full_text)
            current_rows = []
            continue

        if current_or is not None:
            raw_cells = [re.sub(r'\s+', ' ', c.text).strip() for c in row.cells]
            if not any(raw_cells[:7]):
                continue
            row_8 = (raw_cells + [""] * 7)[:7] + [""]
            current_rows.append(row_8)

    if current_or is not None and not is_excluded_or_title(current_or):
        blocks.append((current_or, current_rows))

    return blocks


def build_output_doc(date_str, blocks, output_path):
    doc = docx.Document()

    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Mm(297)
    section.page_height = Mm(210)
    section.top_margin = Mm(10)
    section.bottom_margin = Mm(10)
    section.left_margin = Mm(10)
    section.right_margin = Mm(10)

    style = doc.styles['Normal']
    style.font.name = FONT_NAME
    style.font.size = FONT_SIZE_BODY
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.line_spacing = 1.0

    for idx, (or_title, rows) in enumerate(blocks):
        if idx > 0:
            doc.add_page_break()

        p_date = doc.add_paragraph()
        p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_date.paragraph_format.space_after = Pt(2)
        p_date.paragraph_format.keep_with_next = True
        r_date = p_date.add_run(f"График операций на {date_str}")
        r_date.bold = True
        r_date.font.name = FONT_NAME
        r_date.font.size = FONT_SIZE_DATE

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_after = Pt(4)
        p_title.paragraph_format.keep_with_next = True
        r_title = p_title.add_run(or_title)
        r_title.bold = True
        r_title.font.name = FONT_NAME
        r_title.font.size = FONT_SIZE_OR_TITLE

        table = doc.add_table(rows=1, cols=len(HEADERS))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_borders(table)
        set_fixed_table_layout(table, COL_WIDTHS_MM)

        hdr_row = table.rows[0]
        prevent_row_split(hdr_row)
        set_repeat_header(hdr_row)

        for col_idx, text in enumerate(HEADERS):
            cell = hdr_row.cells[col_idx]
            format_cell(cell, COL_WIDTHS_MM[col_idx], top_dxa=25, bottom_dxa=25)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(text)
            run.bold = True
            run.font.name = FONT_NAME
            run.font.size = FONT_SIZE_HEADER

        for r_data in rows:
            row = table.add_row()
            prevent_row_split(row)
            for col_idx, val in enumerate(r_data):
                cell = row.cells[col_idx]
                format_cell(cell, COL_WIDTHS_MM[col_idx], top_dxa=20, bottom_dxa=20)
                p = cell.paragraphs[0]
                p.paragraph_format.line_spacing = 1.0
                if col_idx in (0, 2, 5):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(val)
                run.font.name = FONT_NAME
                run.font.size = FONT_SIZE_BODY

        p_sig = doc.add_paragraph()
        p_sig.paragraph_format.space_before = Pt(6)
        p_sig.paragraph_format.keep_together = True
        r_sig = p_sig.add_run("Зав. операционным блоком\t\t\t\t\t\t\tВазанов А.А.")
        r_sig.font.name = FONT_NAME
        r_sig.font.size = FONT_SIZE_SIGN

    doc.save(output_path)


def main():
    if len(sys.argv) < 2:
        print("Использование: python split_schedule.py <путь_к_файлу_графика.docx>")
        sys.exit(1)

    input_path = os.path.abspath(sys.argv[1])
    if not os.path.exists(input_path):
        print(f"Файл не найден: {input_path}")
        sys.exit(1)

    src_doc = docx.Document(input_path)
    date_str = extract_date(src_doc, input_path)
    blocks = parse_schedule(src_doc)

    if not blocks:
        print("Не удалось распознать блоки операционных в таблице.")
        sys.exit(1)

    out_dir = os.path.dirname(input_path)
    base_title = f"График операций на {date_str} (по операционным)"
    output_path = get_unique_output_path(out_dir, base_title, ".docx")

    build_output_doc(date_str, blocks, output_path)
    print(f"Успешно создан файл: {output_path} (операционных блоков: {len(blocks)})")


if __name__ == "__main__":
    main()