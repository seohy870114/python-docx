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
        border.set(qn('w:sz'), '8') 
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

def create_bada_docx():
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
    t1.rows[0].height = Mm(12)
    t1.columns[0].width = Mm(TOTAL_WIDTH)
    set_cell_background_color(t1.cell(0, 0), "EEEEEE")
    set_cell_text(t1.cell(0, 0), count); count += 1
    set_table_border(t1)

    t2 = doc.add_table(rows=1, cols=2)
    t2.autofit = False
    t2.rows[0].height = Mm(12)
    t2.cell(0, 0).width = Mm(TOTAL_WIDTH * 0.25)
    t2.cell(0, 1).width = Mm(TOTAL_WIDTH * 0.75)
    set_cell_background_color(t2.cell(0, 0), "F2F2F2")
    set_cell_text(t2.cell(0, 0), count); count += 1
    set_cell_text(t2.cell(0, 1), count); count += 1
    set_table_border(t2)

    doc.add_paragraph()

    # Section B
    colors = [
        ["F2F2F2", "F8BBD0", "FFF9C4", "BBDEFB", "C8E6C9"], 
        ["F2F2F2", "F8BBD0", "FFF9C4", "BBDEFB", "C8E6C9"], 
        ["F2F2F2", "FCE4EC", "FFFDE7", "E3F2FD", "E8F5E9"], 
        ["F2F2F2", "FCE4EC", "FFFDE7", "E3F2FD", "E8F5E9"], 
        ["F2F2F2", "FFFFFF", "FFFFFF", "FFFFFF", "FFFFFF"]
    ]
    for i in range(5):
        table = doc.add_table(rows=1, cols=5)
        table.autofit = False
        table.rows[0].height = Mm(12)
        table.columns[0].width = Mm(TOTAL_WIDTH * 0.2)
        for c in range(5):
            cell = table.cell(0, c)
            set_cell_background_color(cell, colors[i][c])
            set_cell_text(cell, count); count += 1
        set_table_border(table)
        doc.add_paragraph()

    # Section C
    t8 = doc.add_table(rows=1, cols=1)
    t8.autofit = False
    t8.rows[0].height = Mm(12)
    t8.columns[0].width = Mm(TOTAL_WIDTH)
    set_cell_background_color(t8.cell(0, 0), "EEEEEE")
    set_cell_text(t8.cell(0, 0), count); count += 1
    set_table_border(t8)

    t9 = doc.add_table(rows=4, cols=2)
    t9.autofit = False
    c_colors = ["FCE4EC", "FFFDE7", "E3F2FD", "E8F5E9"]
    for i in range(4):
        t9.rows[i].height = Mm(12)
        cell_l = t9.cell(i, 0)
        cell_l.width = Mm(TOTAL_WIDTH * 0.3)
        set_cell_background_color(cell_l, c_colors[i])
        set_cell_text(cell_l, count); count += 1
        set_cell_text(t9.cell(i, 1), count); count += 1
    set_table_border(t9)

    doc.save('image2_custom_layout.docx')
    print(f"✅ 생성 완료: image2_custom_layout.docx")

if __name__ == "__main__":
    create_bada_docx()
