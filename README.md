분석하신 **WAVE/BADA 교육 프레임워크**의 복잡한 그리드 구조와, 한글(HWP) 환경에서의 레이아웃 안정성을 극대화한 **`python-docx` 최적화 설정**을 통합하여 최종 `README.md`를 작성했습니다.

Mac 환경에서 Gemini CLI를 통해 프로젝트를 관리하시기에 최적화된 구성입니다.

---

# 📑 HWP-Compatible Activity Layout Generator

이 프로젝트는 Mac 환경에서 **python-docx**를 이용해 교육용 활동지(WAVE/BADA 프레임워크)의 복잡한 레이아웃을 자동 생성합니다. 특히 생성된 `.docx` 파일을 **아래아한글(HWP)에서 불러올 때 레이아웃 뒤틀림을 최소화**하도록 설계되었습니다.

## 🎯 Project Goals

* **Complex Grid Logic**: 이미지 분석 기반의 2x2 및 4단 그리드 시스템 구현.
* **HWP Optimization**: 한글 프로그램의 용지 규격과 표 속성을 고려한 코드 강제 지정.
* **Hybrid Workflow**: Mac에서 구조 설계(Python) → Windows 한글에서 세부 편집(HWP).

## 🏗 Layout Architecture (Analysis-Based)

분석된 이미지의 시각적 위계를 반영한 설계 원칙입니다.

1. **Section 1 (Header)**: '나를 알아봐요' 등 활동 주제를 담은 상단 타이틀 영역.
2. **Section 2 (Main Grid)**: 2x2 또는 4열 구조의 표를 사용하여 활동 영역 분할.
3. **Section 3 (Reflection)**: 하단 '학생/교사 성찰 기록'을 위한 별도 하단 표 구성.

## 🛠️ Installation

```bash
pip install python-docx

```

## 💻 Core Logic: `main.py`

한글 호환성을 위해 **Mm(밀리미터)** 단위로 여백과 표 크기를 정밀 제어합니다.

```python
from docx import Document
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_hwp_layout():
    doc = Document()

    # 1. 한글 호환 용지 설정 (A4 기준, 좁은 여백 15mm)
    section = doc.sections[0]
    section.page_height, section.page_width = Mm(297), Mm(210)
    section.left_margin = section.right_margin = Mm(15)
    section.top_margin = section.bottom_margin = Mm(15)

    # 2. 메인 타이틀 (Heading)
    title = doc.add_heading('배움과 실천의 물결(WAVE) 활동지', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 3. 메인 그리드 (2x2 구성)
    table = doc.add_table(rows=2, cols=2)
    table.style = 'Table Grid'
    table.autofit = False # 한글에서 표가 튀어나가는 현상 방지

    labels = [["B. 나는 어떤 사람일까?", "A. 나를 살펴봐요"], 
              ["D. 나를 표현해요", "A. 나를 바로잡아요"]]

    for r in range(2):
        row = table.rows[r]
        row.height = Mm(100) # 셀 높이 강제 확보
        for c in range(2):
            cell = row.cells[c]
            cell.text = labels[r][c] + "\n\n(여기에 그림이나 내용을 입력하세요)"

    # 4. 하단 성찰 기록란 (1x2 구성)
    doc.add_paragraph("\n")
    footer = doc.add_table(rows=1, cols=2)
    footer.style = 'Table Grid'
    footer.cell(0, 0).text = "학생 성찰 기록"
    footer.cell(0, 1).text = "교사 성찰 기록"

    doc.save('wave_layout_v1.docx')
    print("✅ 한글 호환용 워드 파일 생성 완료.")

if __name__ == "__main__":
    create_hwp_layout()

```

## 📖 How to Use with Gemini CLI

1. **코드 생성 및 분석**:
```bash
gemini "현재 표 레이아웃에 '인성 역량' 구역을 4칸 추가하고 연한 노란색 배경을 넣어줘"

```


2. **파일 실행**:
```bash
python3 main.py

```


3. **GitHub 업데이트**:
```bash
git add . && git commit -m "Update: HWP compatible grid layout" && git push origin main

```



## 🔄 Finalization (한글 작업 가이드)

1. **불러오기**: 한글에서 **[파일] > [불러오기]** 클릭 후 파일 형식을 **'워드 문서(*.docx)'**로 선택.
2. **정렬**: 표가 작게 보일 경우, 표 선택 후 **`P`** 키 -> **'너비를 종이에 맞춤'** 설정.
3. **저장**: 작업 완료 후 **`.hwp`** 또는 **`.hwpx`**로 저장하여 최종 배포.

---

**이 내용을 기반으로 프로젝트 폴더에 `README.md`를 생성해 드릴까요? 아니면 이미지 분석 내용 중 '인성 역량' 컬러 바(Bar)를 구현하는 코드를 추가해 드릴까요?**