# Free Office 3.1 (FreeO) - 상용 통합 AI 오피스 스위트

> **한컴(HWP 5.0 · HWPX) · MS 오피스(Word · Excel · PowerPoint) · Adobe Acrobat(PDF) · AI Copilot 통합 완성판**

---

## 1. Free Office 3.1 핵심 업그레이드 내역

### 1.1 실제 다중 페이지(Multi-Page) 위지윅 편집 · 정밀 편집 용지 · 1:1 눈금자
- **실시간 다중 페이지 분할 엔진 (`app/ui/page_canvas.py`)**: 지정한 용지 규격(A4, A3, B5, Letter × 세로/가로)과 4면·머리말·꼬리말·제본 여백(mm)에 맞추어 본문이 용지를 초과하면 자동으로 2쪽·3쪽…으로 분할되며, 시트 간격(Gap)·한컴 스타일 여백 조판 부호(`┘ └ ┐ ┌`)·쪽 번호(`- 1 / N -`)를 실시간 렌더링합니다.
- **강제 쪽 나누기 (`Ctrl+Enter` / 메뉴 `쪽 → 쪽 나누기`)**: 한컴/MS Word 표준 방식의 수동 쪽 나누기 및 HWPX/DOCX 양방향 저장·복원.
- **1:1 픽셀 정렬 눈금자 (`app/ui/ruler_widget.py`) & 실시간 용지 미리보기 (`F7`)**: 세로/가로 전환 및 비대칭 좌/우/제본 여백을 눈금자·본문·인쇄·PDF 내보내기·파일 저장(HWPX `secPr/pagePr`, DOCX `sections[0]`)에 100% 일관 반영.
- **인쇄/PDF 색상 정규화**: 다크모드 편집 중 인쇄하거나 PDF로 내보내도 밝은 텍스트를 인쇄용 진한 잉크색으로 자동 정규화하여 선명하게 출력.

### 1.2 한컴(HWP 5.0 / HWPX) & MS Word(.docx) 무손실 엔진
- **HWP 5.0 바이너리 형식 열기 (`app/core/hwp5_parser.py`)**: 순수 Python OLE2(CFB) + `zlib` 파서로 `.hwp` 문서를 안전 `.bak` 백업 후 GUI에서 직접 열어 편집 및 `.hwpx` 저장.
- **이미지 · AI 차트 무손실 왕복 저장**: 본문에 삽입된 그림과 고해상도 차트(`<img>`)를 HWPX `BinData/` + `content.hpf` manifest + `<hp:pic>`, DOCX `run.add_picture()`로 영구 임베딩 및 재로드 100% 복원.
- **서식 지우기 · 다크/라이트 완벽 대비**: 리본 서식 툴바, 표 속성 동적 폭 맞춤, 라이트/다크 테마 전환 시 텍스트·툴바·상태표시줄 가시성 자동 보정.

### 1.3 MS Excel(.xlsx) 실시간 수식 계산 엔진 & 편집 고도화
- **AST 기반 안전 실시간 수식 엔진 (`app/core/formula_engine.py`)**: `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `IF`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `MEDIAN`, `ROUND`, `ABS`, `POWER`, `SQRT` 실시간 계산 및 `[🧮 계산값 보기]` 토글.
- **행/열 삽입·삭제 수식 좌표 동기화 + Undo/Redo**: 행/열 조작 및 붙여넣기 시 수식 좌표 자동 재정렬 및 `Ctrl+Z`/`Ctrl+Y` 완전 지원, 빠른 합계/평균(`Quick Calc`)에서 수식 셀 계산값 합산, A4 가로 선명한 HTML 표 인쇄/PDF 출력.

### 1.4 MS PowerPoint(.pptx) 16:9 비주얼 캔버스 & 테마 프리셋
- **실시간 16:9 와이드스크린 슬라이드 캔버스 (`SlideCanvasPreview`) & F5 슬라이드 쇼**: 4종 디자인 테마 프리셋, 내장 이미지 자동 추출·미리보기·슬라이드 이동/삭제 시 이미지 매핑 동기화, 테마·이미지 반영 유인물 인쇄/PDF 내보내기.

### 1.5 Adobe Acrobat 수준 PDF 뷰어 · 주석 · 병합/분할
- **좌측 썸네일 사이드바 자동 동기화**: 페이지 회전·삭제·병합 시 썸네일 즉시 갱신, 실제 페이지 크기 기반 너비/전체 맞춤 줌.
- **프로 편집 툴바**: 검색어 실시간 형광 하이라이트, 메모 주석, 영구 형광펜, PDF 병합/분할, 동일 파일 원자적 안전 덮어쓰기 저장.

### 1.6 AI Copilot & 크로스-오피스 자동화
- **초고속 AI 라우팅**: Gemini Desktop Headless 브리지(Hydrogen/Neon) 및 오프라인 GGUF 듀얼 엔진, `@파일명`/`@전체` 다중 탭 교차 참조, `HWPX/DOCX ➔ PPTX`, `XLSX ➔ HWPX(+차트)` 원클릭 변환.

---

## 2. 초슬림 배포 빌드

- 격리 빌드 환경(`uv` + `installer/build_setup.py`)으로 불필요한 거대 패키지를 배제해 경량화했습니다.
- **원클릭 설치 파일**: `setup.exe` (바탕화면·시작 메뉴·Windows 제어판 정식 등록 및 `uninstall.exe` 포함)
- **무설치 실행 폴더**: `dist/FreeO/FreeO.exe`
