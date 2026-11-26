# Microsoft Word 확장 프로그램 배포 및 스토어 등록 가이드 (Publishing Guide)

이 문서는 완성된 **한글(HWP) Microsoft Word 확장 프로그램(Office Web Add-in)**을 **Microsoft AppSource(공식 Office 스토어)**에 등록하거나, **조직/학교/기업에 중앙 배포(Centralized Deployment)**하는 전체 절차를 안내합니다.

---

## 📌 배포 옵션 개요

| 배포 방식 | 대상 | 특징 |
| :--- | :--- | :--- |
| **1. Microsoft AppSource (공식 스토어)** | 전 세계 모든 Word 사용자 | Microsoft 공식 검수 후 전 세계 누구나 Word 내 [추가 기능] 검색을 통해 1클릭 설치 가능 |
| **2. Microsoft 365 관리 센터 (조직 중앙 배포)** | 학교, 기업, 기관 구성원 | 관리자가 테넌트 전체에 일괄 배포하여 구성원들의 Word에 자동 표시 |
| **3. 로컬 사이드로딩 (테스트 및 내부 사용)** | 개발자 및 로컬 PC | 스토어 검수 없이 로컬에서 즉시 실행 및 테스트 |

---

## 🚀 옵션 1: Microsoft AppSource (공식 Office 스토어) 등록 절차

### 1단계: 웹 호스팅 배포 (웹 서버 등록)
Office Add-in은 보안 HTTPS 프로토콜로 호스팅되어야 합니다.
1. `word_addin_publishable/public` 폴더의 정적 파일과 `server.py` 백엔드를 클라우드에 배포합니다.
   - 추천 호스팅: **Azure App Service**, **Render**, **AWS**, **Vercel**, **Cloudflare**
2. 배포 후 공개 도메인 주소(예: `https://hangulword.yourdomain.com`)를 확보합니다.

### 2단계: 프로덕션 매니페스트(Manifest) 패키징
터미널에서 실제 도메인을 인자로 전달하여 스토어 제출용 패키지를 생성합니다:
```cmd
cd D:\hangul2ms\word_addin_publishable
python package_for_store.py "https://hangulword.yourdomain.com"
```
- 실행 결과로 **`HangulWordAddIn_AppSource_Package.zip`**과 검증된 **`manifest.xml`**이 자동 생성됩니다.

### 3단계: Microsoft 파트너 센터(Partner Center) 가입 및 등록
1. **[Microsoft Partner Center](https://partner.microsoft.com/)**에 접속하여 개발자 계정으로 로그인합니다.
2. 좌측 메뉴에서 **`상업용 마켓플레이스 (Commercial Marketplace)`** ➔ **`Office 추가 기능 (Office Add-ins)`**을 선택합니다.
3. **`새 추가 기능 만들기 (New Offer)`** ➔ **`Word 추가 기능`**을 클릭합니다.

### 4단계: 매니페스트 및 제품 정보 입력
1. **매니페스트 업로드**:
   - `package_for_store.py`가 생성한 `manifest.xml` 파일을 업로드합니다.
2. **제품 세부 정보 (Store Listing)**:
   - **이름**: `한글(HWP) 편집기 & 변환기 (Hangul HWP Editor)`
   - **간략한 설명**: Word에서 한글(.hwp) 문서를 오류 없이 직접 열어 편집하고 정식 HWP 파일로 저장합니다.
   - **자세한 설명**: 
     - 한글 5.0 OLE 복합 바이너리 포맷 완벽 분석
     - 복합 표(Table), 다중 행/열 병합, 한국어 폰트(맑은 고딕, 바탕), 서식 보존
     - 한컴오피스 공식 엔진 호환 저장으로 다른 사용자가 한글 프로그램에서 열 때 100% 오류/깨짐 없음
   - **카테고리**: 생산성(Productivity) / 문서 관리(Document Management)
   - **아이콘**: `public/assets/icon-300.png` 및 `icon-128.png` 업로드
3. **개인정보처리방침 및 지원 링크**:
   - 개인정보처리방침(Privacy Policy) URL 및 지원(Support) URL 입력

### 5단계: 검토 및 게시 (Review & Publish)
1. **`게시 (Publish)`** 버튼을 클릭하여 Microsoft 인증 팀에 제출합니다.
2. Microsoft의 기능 및 보안 검수(보통 영업일 기준 3~5일 소요)를 거친 후 승인되면, **전 세계 Microsoft Word 앱 내 [추가 기능] 스토어에 공식 등록**됩니다!

---

## 🏢 옵션 2: Microsoft 365 관리 센터 중앙 배포 (대학/기업/기관)

스토어 심사 없이 조직 내 구성원들에게 즉시 배포할 수 있는 방법입니다:
1. **[Microsoft 365 관리 센터](https://admin.microsoft.com)**에 관리자 계정으로 접속합니다.
2. 좌측 메뉴에서 **`설정 (Settings)`** ➔ **`통합 앱 (Integrated apps)`** ➔ **`사용자 지정 앱 업로드 (Upload custom apps)`**를 클릭합니다.
3. 앱 유형에서 **`Office 추가 기능 (Office Add-in)`** 선택 후, `manifest.xml`을 업로드합니다.
4. 배포 대상(전체 사용자 또는 특정 부서/학과)을 지정하고 완료합니다.
5. 구성원들이 Word를 실행하면 리본 메뉴에 **`[한글 문서 (HWP)]`** 탭이 자동으로 나타납니다.

---

## 💻 옵션 3: 로컬 테스트 및 사이드로딩 (즉시 실행)

내 컴퓨터에서 즉시 테스트하는 방법:

1. **로컬 백엔드 서버 실행**:
   - `D:\hangul2ms\word_addin_publishable\run_server.bat` 더블 클릭
   - `https://localhost:3000`에서 보안 HTTPS 서버가 구동됩니다.

2. **사이드로딩 등록**:
   - PowerShell에서 1클릭 실행:
     ```powershell
     powershell -ExecutionPolicy Bypass -File "D:\hangul2ms\word_addin_publishable\sideload.ps1"
     ```

3. **Word에서 확인**:
   - Microsoft Word 실행 ➔ **[삽입]** ➔ **[내 추가 기능]** ➔ **[공유 폴더]**
   - **`Hangul (HWP) Editor & Converter`**를 클릭하고 [추가]를 누르면 패널이 열립니다!
