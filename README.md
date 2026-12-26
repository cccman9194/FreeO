# Free Office 3.0 (FreeO) - 상용 통합 AI 오피스 스위트
> **한컴(HWP 5.0 · HWPX) · MS 오피스(Word · Excel · PowerPoint) · Adobe Acrobat(PDF) · AI Copilot 3.0 완성판**
>
> 개발 및 배포 경로: `D:\앱 개발\Free Office`  
> 배포용 원클릭 설치 파일: `D:\앱 개발\Free Office\setup.exe` (**188.15 MB**, 기존 983 MB 대비 80% 초슬림 경량화)

---

## 1. Free Office 3.0 정식 업그레이드 핵심 내역

### 1.1 한컴(HWP 5.0 / HWPX) & MS Word(.docx) 무손실 엔진
- **HWP 5.0 바이너리 정식 열기 (`app/core/hwp5_parser.py`)**: 순수 Python OLE2(CFB) + `zlib` 파서로 `.hwp` 문서를 안전 `.bak` 백업 후 GUI에서 직접 열어 편집 및 `.hwpx` 저장.
- **이미지 · AI 차트 무손실 왕복 저장**: 본문에 삽입한 그림과 고해상도 차트(`<img>`)를 HWPX `BinData/` + `Contents/content.hpf` manifest + `<hp:pic>` XML, DOCX `run.add_picture()`로 영구 임베딩 및 재로드 시 100% 복원.
- **서식 보존 & 테마 분리**: 문단 정렬, 글자 굵기/기울임/밑줄/크기/색상, 다중 문단 표 셀, 한컴 호환 표 속성(`<hp:sz>`, `<hp:cellAddr>`, `<hp:cellSpan>`, `<hp:cellSz>`) 완벽 직렬화. 다크/라이트 테마 전환 시 원본 인쇄 색상 훼손 차단.

### 1.2 MS Excel(.xlsx) 실시간 수식 계산 엔진 & 편집 고도화
- **AST 기반 안전 실시간 수식 엔진 (`app/core/formula_engine.py`)**: `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `IF`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `MEDIAN`, `ROUND`, `ABS`, `POWER`, `SQRT`, 사칙연산 및 셀/범위 참조 실시간 계산.
- **수식 원문 ↔ 계산값 보기 전환**: 수식 입력줄(`fx`) 옆 실시간 결과 표시(`➔ 결과값`) 및 `[🧮 계산값 보기]` 토글 버튼.
- **서식·병합 양방향 저장 + Undo/Redo**: 셀 굵게/기울임/밑줄/배경색/정렬 및 병합 범위를 `openpyxl`로 완전 양방향 저장, `Ctrl+Z` / `Ctrl+Y` 스냅샷 Undo/Redo, 선택 영역 원클릭 `[📈 차트 생성]` 탑재.

### 1.3 MS PowerPoint(.pptx) 16:9 비주얼 캔버스 & 테마 프리셋
- **실시간 16:9 와이드스크린 슬라이드 캔버스 (`SlideCanvasPreview`)**: 제목·본문·이미지 레이아웃 실시간 렌더링.
- **4종 디자인 테마 프리셋**: 모던 다크 네이비 / 학술 클래식 화이트 / 공공기관 보고서 블루 / 에메랄드 비즈니스(16:9 미리보기 및 F5 슬라이드 쇼 연동).
- **슬라이드 이미지/차트 직접 삽입 (`🖼️ 그림 삽입`)** 및 PPTX 파일 저장.

### 1.4 Adobe Acrobat 수준 PDF 뷰어 · 주석 · 병합/분할
- **좌측 페이지 썸네일 사이드바**: 썸네일 클릭으로 페이지 즉시 이동.
- **검색어 실시간 형광 하이라이트**: `Ctrl+F` 검색 시 해당 페이지의 일치 영역에 반투명 노란색 하이라이트 직접 렌더링.
- **프로 편집 툴바 통합**: 메모 주석(`📝 주석`), 영구 형광펜(`🖍️ 형광펜`), PDF 병합(`📑 병합`), 페이지 범위 분할(`✂️ 분할`), 90° 회전 및 쪽 삭제.

### 1.5 AI Copilot 3.0 & 크로스-오피스 자동화 · 상용 UX
- **초고속 AI 라우팅**: Gemini Desktop Headless 브리지(`gemini_app_client`) 우선 호출 + IPC 데몬 활성 여부 빠른 헬스체크로 불필요한 타임아웃 제거.
- **다중 탭 교차 참조 (`@파일명` / `@전체`)**: 열어 둔 다른 탭의 PDF·HWPX·XLSX 문서를 `@`로 멘션해 근거 기반 기안 및 요약.
- **반영 모드 선택**: `⚡ 즉시 본문 반영` / `👁️ 미리보기 후 수동 적용` 체크박스 지원.
- **다중 계열 고급 차트 (`app/core/chart_generator.py`)**: 다중 계열 막대/꺾은선, 영역(Area), 산점도+추세선(Scatter), 가로막대, 원형 차트 지원.
- **크로스-오피스 원클릭 변환**: `HWPX ➔ PPTX`, `DOCX ➔ PPTX` 발표자료 자동 생성 및 `XLSX ➔ HWPX` 분석 보고서(+차트) 자동 생성.
- **상용 데스크톱 UX**: 미저장 탭 `*` 표시 및 닫기 확인, 2분 간격 자동 저장 백업, 최근 열린 문서 목록, 드래그 앤 드롭 파일 열기, 명령줄 파일 직접 실행.

---

## 2. 초슬림 배포 빌드 (188.15 MB)

- 격리 빌드 환경(`uv` + `installer/build_setup.py`)으로 오피스와 무관한 거대 패키지(`torch`, `polars`, `playwright`, `ffmpeg`, `bitsandbytes`, `llvmlite`, `pyarrow`)를 완전 제거하여 **기존 983 MB → 188.15 MB**로 경량화했습니다.
- 타 PC 배포 시 `D:\앱 개발\Free Office\setup.exe` 단일 파일만 전달하면 바탕화면·시작 메뉴·Windows 제어판 정식 등록과 함께 즉시 설치 및 실행됩니다.
