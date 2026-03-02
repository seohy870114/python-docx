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

def create_subdivided_layout():
    doc = Document()

    # 1. 용지 설정 (A4, 좁은 여백 15mm)
    section = doc.sections[0]
    section.page_height, section.page_width = Mm(297), Mm(210)
    section.left_margin = section.right_margin = Mm(15)
    section.top_margin = section.bottom_margin = Mm(15)
    
    TOTAL_WIDTH = 180 

    # --- [A] 최상단 영역 세분화 (제목 + 정보바) ---
    header_table = doc.add_table(rows=2, cols=4)
    header_table.style = 'Table Grid'
    header_table.autofit = False
    
    # 제목 영역 병합 (A1)
    a1_cell = header_table.cell(0, 0).merge(header_table.cell(0, 3))
    a1_cell.text = "A1 (활동 제목)"
    a1_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_cell_background_color(a1_cell, "D9D9D9")
    header_table.rows[0].height = Mm(15)
    
    # 정보 영역 (A2 - 학년, 반, 번호, 이름)
    info_labels = ["A2-1 (학년)", "A2-2 (반)", "A2-3 (번호)", "A2-4 (이름)"]
    for i in range(4):
        cell = header_table.cell(1, i)
        cell.text = info_labels[i]
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(cell, "F2F2F2")
        cell.width = Mm(TOTAL_WIDTH / 4)
    header_table.rows[1].height = Mm(10)

    doc.add_paragraph("\n")

    # --- [B~E] 중간 2x2 영역 세분화 (라벨바 + 활동칸) ---
    # 4행 2열로 구성하여 각 2x2 칸의 상단을 라벨바(Label Bar)로 사용
    main_table = doc.add_table(rows=4, cols=2)
    main_table.style = 'Table Grid'
    main_table.autofit = False
    
    # 설정 데이터: (라벨명, 콘텐츠명, 메인색상)
    grid_configs = [
        ("B1", "B2", "E6F3FF"), # 연파랑
        ("C1", "C2", "FDEDEC"), # 연분홍
        ("D1", "D2", "EAFAF1"), # 연초록
        ("E1", "E2", "FEF9E7")  # 연노랑
    ]
    
    # B, C 영역 (상단 2개)
    for i in range(2):
        # 라벨 바 (B1, C1)
        label_cell = main_table.cell(0, i)
        label_cell.text = grid_configs[i][0]
        label_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(label_cell, grid_configs[i][2])
        main_table.rows[0].height = Mm(10)
        
        # 콘텐츠 칸 (B2, C2)
        content_cell = main_table.cell(1, i)
        content_cell.text = grid_configs[i][1]
        content_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(content_cell, "FFFFFF") # 내용은 흰색으로 깔끔하게
        main_table.rows[1].height = Mm(75)

    # D, E 영역 (하단 2개)
    for i in range(2):
        # 라벨 바 (D1, E1)
        label_cell = main_table.cell(2, i)
        label_cell.text = grid_configs[i+2][0]
        label_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(label_cell, grid_configs[i+2][2])
        main_table.rows[2].height = Mm(10)
        
        # 콘텐츠 칸 (D2, E2)
        content_cell = main_table.cell(3, i)
        content_cell.text = grid_configs[i+2][1]
        content_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(content_cell, "FFFFFF")
        main_table.rows[3].height = Mm(75)

    doc.add_paragraph("\n")

    # --- [F, G] 최하단 영역 세분화 (라벨 + 기록란) ---
    footer_table = doc.add_table(rows=2, cols=2)
    footer_table.style = 'Table Grid'
    footer_table.autofit = False
    
    footer_labels = ["F1 (학생 성찰)", "G1 (교사 피드백)"]
    for i in range(2):
        # 라벨 영역 (F1, G1)
        label_cell = footer_table.cell(0, i)
        label_cell.text = footer_labels[i]
        label_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background_color(label_cell, "F4F6F7")
        footer_table.rows[0].height = Mm(10)
        
        # 기록 영역 (F2, G2)
        content_cell = footer_table.cell(1, i)
        content_cell.text = f"{['F2', 'G2'][i]} (내용 입력)"
        content_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer_table.rows[1].height = Mm(30)

    # 파일 저장
    file_name = 'subdivided_layout_v1.docx'
    doc.save(file_name)
    
    print("-" * 50)
    print(f"✅ 세분화된 레이아웃 생성 완료: {file_name}")
    print("-" * 50)
    print("📍 세분화 매핑:")
    print("  - A1(제목), A2(학생정보)")
    print("  - B1, C1, D1, E1 (메인 라벨바)")
    print("  - B2, C2, D2, E2 (메인 콘텐츠 영역)")
    print("  - F1, G1 (하단 라벨), F2, G2 (하단 기록란)")
    print("-" * 50)

if __name__ == "__main__":
    create_subdivided_layout()
