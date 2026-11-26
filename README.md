# Hangul (.hwp) <-> Microsoft Word 양방향 확장 프로그램

이 확장 프로그램은 한글과컴퓨터 한글 문서(`*.hwp`)를 **Microsoft Word로 가져와 오류 없이 편집**하고, 편집을 마친 후 **다시 정식 `.hwp` 파일로 저장**하여, 나중에 다른 사용자가 **한컴오피스(아래아한글)에서 열었을 때 어떤 오류나 깨짐(glitch) 없이 100% 완벽하게 열리도록** 지원합니다.

---

## 🌟 사용 방법 (Word 내부 리본 메뉴)

### 1단계: Word에서 HWP 파일 가져오기 및 편집
1. **Microsoft Word를 실행**합니다.
2. 상단 리본 메뉴에서 **`[한글 문서 (HWP)]`** 탭을 클릭합니다.
3. **`[HWP 가져오기 & 편집]`** 버튼을 클릭하고 원하는 `.hwp` 파일을 선택합니다.
4. 문서가 Microsoft Word에 오류 없이 열리며, Word의 강력한 편집 기능을 사용해 텍스트, 서식, 표 등을 자유롭게 수정할 수 있습니다.

### 2단계: 편집한 문서를 HWP 파일로 저장하기
1. Word에서 편집을 마친 후, 상단 **`[한글 문서 (HWP)]`** 탭으로 이동합니다.
2. **`[HWP로 저장 (Save as HWP)]`** 버튼을 클릭합니다.
3. 저장할 파일명과 위치를 지정하면 즉시 정식 `.hwp` 바이너리 파일로 저장됩니다.
4. **한컴 검증**: 이렇게 저장된 HWP 파일은 한컴 공식 엔진을 통해 생성되므로, **한컴오피스(한글) 소프트웨어에서 열었을 때 경고창이나 서식 글리치 없이 100% 정상 작동**합니다.

---

## 🖥️ 추가 제공 도구

### 1. 양방향 데스크톱 GUI 프로그램 (`hangul2ms_gui.bat`)
- `hangul2ms_gui.bat`을 실행하면 시각적인 창이 열립니다.
  - **1번 버튼 [Word로 열기 및 편집]**: HWP 파일을 선택하여 Word에서 즉시 실행
  - **2번 버튼 [HWP 파일로 저장]**: Word에서 작업한 문서를 선택하여 한글 HWP로 변환 저장
  - **3번 버튼 [폴더 일괄 변환]**: 폴더 전체 일괄 처리

### 2. 윈도우 탐색기 우클릭 (Context Menu)
- 파일 탐색기에서 임의의 `.hwp` 파일을 마우스 우클릭한 뒤 **`Edit in Microsoft Word (한글 HWP 편집)`**을 누르면 바로 Word에서 열립니다.

### 3. 명령줄 도구 (`hangul2ms.bat`)
- Word로 가져와 열기: `hangul2ms.bat "club.hwp"`
- HWP로 저장: `hangul2ms.bat --to-hwp "club.docx" "club_saved.hwp"`

---

## 📁 주요 구성 파일

| 파일 | 역할 |
| :--- | :--- |
| **`HangulWordAddIn.dotm`** | MS Word 상단 리본 메뉴 확장 (STARTUP 폴더에 배포됨) |
| **`docx_to_hwp.py`** | Word 문서를 한컴 공식 규격의 무오류 HWP 파일로 컴파일 |
| **`hwp_to_docx.py`** | HWP 5.x 문서를 Word로 가져오는 파서 엔진 |
| **`FilePathCheckerModule.dll`** | 한컴 오토메이션의 보안 경고창을 차단하는 공식 보안 모듈 |
| **`hangul2ms_gui.py` / `.bat`** | 양방향 가져오기/저장 GUI 관리자 |
| **`register_context_menu.reg`** | 윈도우 우클릭 메뉴 등록 레지스트리 |
