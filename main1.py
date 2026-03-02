from docx import Document
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_cell_background_color(cell, fill):
    """셀의 배경색을 지정하는 헬퍼 함수"""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def set_table_border(table):
    """테이블 전체 테두리를 검정색으로 설정"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
        
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '8') # 1pt
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tblBorders.append(border)
    tblPr.append(tblBorders)

def set_cell_text(cell, text):
    """셀에 텍스트를 기입하고 중앙 정렬하는 헬퍼 함수"""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(str(text))
    run.bold = True
    run.font.size = Pt(12)

def create_wave_docx():
    doc = Document()

    # 1. 용지 설정 (A4, 좁은 여백 15mm)
    section = doc.sections[0]
    section.page_height, section.page_width = Mm(297), Mm(210)
    section.left_margin = section.right_margin = Mm(15)
    section.top_margin = section.bottom_margin = Mm(15)
    TOTAL_WIDTH = 180

    count = 1

    # Section A
    t1 = doc.add_table(rows=1, cols=1)
    t1.autofit = False
    t1.rows[0].height = Mm(10)
    t1.columns[0].width = Mm(TOTAL_WIDTH)
    set_cell_background_color(t1.cell(0, 0), "E3F2FD")
    set_cell_text(t1.cell(0, 0), count); count += 1
    set_table_border(t1)
    
    doc.add_paragraph()

    t2 = doc.add_table(rows=1, cols=4)
    t2.autofit = False
    t2.rows[0].height = Mm(10)
    for i in range(4):
        cell = t2.cell(0, i)
        cell.width = Mm(TOTAL_WIDTH / 4)
        set_cell_background_color(cell, "FCE4EC")
        set_cell_text(cell, count); count += 1
    set_table_border(t2)

    doc.add_paragraph()

    # Section B
    t3 = doc.add_table(rows=2, cols=2)
    t3.autofit = False
    t3.rows[0].height = Mm(10)
    t3.rows[1].height = Mm(10)
    t3.columns[0].width = Mm(TOTAL_WIDTH * 0.25)
    t3.columns[1].width = Mm(TOTAL_WIDTH * 0.75)
    for r in range(2):
        for c in range(2):
            cell = t3.cell(r, c)
            if c == 0: set_cell_background_color(cell, "FFEBEE")
            set_cell_text(cell, count); count += 1
    set_table_border(t3)

    doc.add_paragraph()

    # Section C
    t4 = doc.add_table(rows=4, cols=6)
    t4.autofit = False
    for r in [0, 2]:
        t4.rows[r].height = Mm(10)
        for c in range(6):
            cell = t4.cell(r, c)
            set_cell_background_color(cell, "FFFDE7")
            set_cell_text(cell, count); count += 1
    for r in [1, 3]:
        t4.rows[r].height = Mm(75)
        cell_l = t4.cell(r, 0).merge(t4.cell(r, 2))
        set_cell_text(cell_l, count); count += 1
        cell_r = t4.cell(r, 3).merge(t4.cell(r, 5))
        set_cell_text(cell_r, count); count += 1
    widths = [Mm(TOTAL_WIDTH * 0.08), Mm(TOTAL_WIDTH * 0.27), Mm(TOTAL_WIDTH * 0.15)] * 2
    for i, w in enumerate(widths):
        for row in t4.rows:
            row.cells[i].width = w
    set_table_border(t4)

    doc.add_paragraph()

    # Section D
    t5 = doc.add_table(rows=1, cols=4)
    t5.autofit = False
    t5.rows[0].height = Mm(10)
    col_widths = [0.2, 0.3, 0.2, 0.3]
    for i, w_pct in enumerate(col_widths):
        cell = t5.cell(0, i)
        cell.width = Mm(TOTAL_WIDTH * w_pct)
        set_cell_background_color(cell, "F3E5F5")
        set_cell_text(cell, count); count += 1
    set_table_border(t5)

    doc.save('image1_wave_layout.docx')
    print(f"✅ 생성 완료: image1_wave_layout.docx")

if __name__ == "__main__":
    create_wave_docx()
