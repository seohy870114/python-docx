# 📑 바이브코딩 스터디 기록 - python-docx

### 1. 이번 주 활동 한 줄 요약
Mac 환경에서 python-docx를 활용한 HWP 호환 교육용 활동지(WAVE/BADA) 자동 생성 도구 개발.

### 2. 프로젝트 핵심 내용
- **정밀 레이아웃 제어:** XML manipulation(OxmlElement)을 통해 표의 배경색, 테두리 굵기, 셀 병합 등을 mm 단위로 정밀하게 조정.
- **HWP 호환성 최적화:** 한글(HWP)에서 불러왔을 때 레이아웃이 깨지지 않도록 표준 워드 XML 구조 준수.

### 3. 재현 가능 가이드
- **실행 단계:**
  1. `python3 -m venv .venv` 및 `source .venv/bin/activate`.
  2. `pip install python-docx`.
  3. `python3 main1.py` (WAVE 레이아웃) 또는 `python3 main2.py` (BADA 레이아웃) 실행.
- **핵심 코드:** `set_cell_background_color` 및 `set_table_border` 등의 XML 스타일링 함수.

### 4. 다음 주 목표 (Action Item)
- [ ] 복잡한 그리드 구조를 쉽게 정의할 수 있는 JSON 기반 레이아웃 설정 기능 추가.
- [ ] 활동지 내 이미지 자동 삽입 및 크기 조정 기능 구현.
