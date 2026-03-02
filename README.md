# 📑 HWP-Compatible Activity Layout Generator (WAVE/BADA Framework)

이 프로젝트는 Mac 환경에서 **python-docx**를 활용하여 교육용 활동지의 복잡한 레이아웃을 자동 생성합니다. 특히 **한글(HWP) 호환성**과 **시각적 완성도**를 극대화하는 데 초점이 맞춰져 있습니다.

## 🎯 Key Achievements

* **Multi-Layout Support**: 
    * `main1.py`: 이미지 1 기반의 활동지(WAVE) 생성.
    * `main2.py`: 이미지 2 기반의 프로그램 개요(BADA) 생성.
* **HTML Prototyping**: 워드 생성 전 브라우저에서 구조와 색상을 즉시 확인하는 워크플로우 도입.
* **Advanced Grid Control**: 
    * 4x6 그리드 내 셀 병합(Merge) 및 1x5 복합 행 구조 구현.
    * Mm(밀리미터) 단위의 정밀한 높이/너비 제어.
* **Visual Optimization**: 
    * 파스텔 톤(HEX 코드) 배경색 적용.
    * 시각적 구분을 위한 진한 검정색(1pt) 테두리 강제 지정.
    * 레이아웃 확인용 좌표(번호) 기입 시스템.

## 🏗 Project Architecture

### 1. WAVE 활동지 (`main1.py`)
* **A-Header**: 제목(1x1) 및 학생 정보(1x4)
* **B-Goals**: 활동 목표 및 의도(2x2)
* **C-Main**: 4x6 그리드 (상단/하단 라벨 + 3칸 병합 콘텐츠 영역)
* **D-Footer**: 성장 기록 바(1x4)

### 2. BADA 프로그램 개요 (`main2.py`)
* **A-Intro**: 연구 개요(1x1, 1x2)
* **B-Series**: 인성역량/덕목/과제/내용/과정(1x5 시리즈 5개 행)
* **C-Summary**: 연구 결론 및 철자 매핑(1x1, 1x2 x 4행)

## 🛠️ Development Setup (Mac)

```bash
# 가상 환경 구축
python3 -m venv .venv
source .venv/bin/activate

# 라이브러리 설치
pip install python-docx
```

## 💻 Core Features Implementation

### 🎨 Color & Border Control
XML 조작(OxmlElement)을 통해 워드 기본 기능을 넘어서는 세밀한 스타일링을 구현합니다.

```python
# 배경색 지정 (HEX 코드 사용)
def set_cell_background_color(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

# 검정색 테두리 강제 지정
def set_table_border(table):
    tbl = table._tbl
    # ... w:tblBorders 및 w:color('000000') 설정 로직
```

## 📖 How to Use

1. **레이아웃 설계 (HTML)**: `image1_wave_layout.html` 또는 `image2_custom_layout.html`을 브라우저에서 열어 구조 확인.
2. **워드 파일 생성**:
   ```bash
   python3 main1.py  # image1_wave_layout.docx 생성
   python3 main2.py  # image2_custom_layout.docx 생성
   ```
3. **한글(HWP) 작업**: 워드에서 저장된 파일을 한글에서 '불러오기' 하여 최종 편집.

## 🔄 Finalization Tips (HWP)

1. **불러오기**: 한글에서 파일 형식 '워드 문서(*.docx)' 선택 필수.
2. **테두리**: 표 선택 후 `L` 키를 눌러 선 굵기 및 종류를 최종 확인.
3. **용지**: 한글의 '쪽 설정(F7)'에서 여백이 워드 설정(15mm)과 일치하는지 확인.

---
**Project Managed by Gemini CLI**
