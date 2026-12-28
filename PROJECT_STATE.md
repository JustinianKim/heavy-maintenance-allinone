# 제주항공 중정비 All in One Portal — 프로젝트 인수인계 및 작업 상태 가이드

> **최종 갱신일**: 2026-12-07  
> **저장소**: [JustinianKim/heavy-maintenance-allinone](https://github.com/JustinianKim/heavy-maintenance-allinone.git) (`main` 브랜치)  
> **라이브 웹사이트**: [https://justiniankim.github.io/heavy-maintenance-allinone/](https://justiniankim.github.io/heavy-maintenance-allinone/)  
> **작업 디렉터리**: `c:\Users\user\Documents\Jeju_Air\Programming\WP_분석기`

---

## 1. 프로젝트 개요 및 아키텍처

- **목적**: Python 데스크톱 앱에서 단일 웹 포털로 전환된 제주항공 중정비(Heavy Maintenance) 종합 관리 시스템.
- **구동 환경**: 
  - 100% 클라이언트 사이드 (순수 HTML/JS/CSS).
  - 외부 CDN 및 Google Fonts 의존성 완전 제거 (중국 출장지 및 인터넷 미연결 폐쇄망에서 `실행하기.bat` 더블클릭으로 즉시 구동).
  - 로컬 벤더 스크립트: `vendor/xlsx.full.min.js` (SheetJS), `vendor/tailwind.min.js` (Tailwind CSS v3).
  - 오프라인 배포 파일: `heavy_maintenance_allinone_offline.zip` (코드 변경 시 자동 재압축 및 Git 커밋/푸시).
  - SAP 연동: IW21 통지/오더 생성 VBS 스크립트(UTF-16LE with BOM)를 브라우저에서 동적 생성 및 원클릭 실행. ZMENU/ZINV 등 어떤 화면에서도 100% 안전하게 동작하도록 `session.startTransaction "IW21"` 적용 및 레거시 AUTOTEXT 버튼 의존성 완전 제거, 릴리즈/저장 시 모달 팝업(`wnd[1]`) 안전 자동 승인 탑재. 세부 단계별(Step) 오류 추적, SAP StatusBar 시스템 에러 메시지 캡처, 오류 발생 시 다운로드 폴더(`Downloads`) 트러블슈팅 로그 파일(`*.log`) 자동 생성 기능 완비.

---

## 2. 모듈 구성 및 기능 현황

| 모듈 | 화면명 | 상태 | 주요 기능 |
| :--- | :--- | :---: | :--- |
| **모듈 1** | **GMP/ICN 야간 Ground 조회** | 완료 | • 운항스케줄(flightSkd), **JFOS 운항스케줄(`KSTDATE`+`STD/STA` 분리 형식)** 및 GRD 현황(LAYOVER 시트) 엑셀 자동 분석<br>• 김포/인천 야간 주기 기번 및 심야 도착편(Red-eye) 추출 (마우스 드래그 및 복사 최적화)<br>• 업로드 영역 우측 `워드파일 다운로드` 및 `JFOS 가져오기`(`https://jfos.jejuair.net/index.do`) 버튼 배치 |
| **모듈 2** | **각종 오더** | 완료 / 확장 중 | • **객실 소독/청소**: SAP AR 오더(10630/13870 Disinfection & CABIN CLEANING CHK DUE) 일괄 생성, 대기열 포함/미포함 명시, 단계별 에러 추적 및 StatusBar 메시지 캡처, 오류 시 다운로드 폴더 로그 파일(`*.log`) 생성, ZIW28 자동 조회 VBS 스크립트 출력<br>• **ROLL SHADE**: 전용 서브탭 및 화면 구성 완료 (VBS 연동 준비)<br>• **CARTRIDGE VALVE**: 전용 서브탭 및 화면 구성 완료 (VBS 연동 준비)<br>• **LAP BELT**: 전용 UI 및 대기열(Queue) 관리, 시리즈(SERIES)별 `KN` 유형 / Activity Type `REP` / Task List `10898` / Dummy EQ `1151072` 기반 SAP IW21 오더 일괄 생성, 오류 시 다운로드 폴더 로그 파일 생성, 완료 후 ZIW28 자동 조회 VBS 스크립트 출력 구현 완료<br>• **DOOR LATCH**: 전용 서브탭 및 화면 구성 완료 (VBS 연동 준비)<br>• **OXYGEN BOTTLE**: 전용 서브탭 및 화면 구성 완료 (VBS 연동 준비)<br>• **ALL CARPET REPLACEMENT**: 전용 UI 및 대기열(Queue) 관리, Activity Type `RPL` 기반 SAP IW21 오더 일괄 생성, 오류 시 다운로드 폴더 로그 파일 생성, 완료 후 ZIW28 자동 조회 VBS 스크립트 출력 구현 완료 |
| **모듈 3** | **Work Package 분석기** | 완료 | • 복수 WP 엑셀 드래그&드롭 일괄 분석<br>• **실무 10대 가중치(주1~주10)** 및 예상 TAT 자동 산출<br>• 제주항공 45대 내장 플릿 DB 기반 기령(`mfg`) 및 도입경과(`deliv`) 자동 판별<br>• **종합 분석 테이블 헤더 클릭 시 오름/내림차순 동적 정렬**<br>• 실시간 분석 터미널 로그 및 분석 결과 엑셀 저장<br>• 내부 `산출 기준` 가이드 팝업 모달 탑재 |
| **모듈 4** | **중정비 업무 체크리스트** | 완료 | • 162개 전 점검 항목 수록 (입고전 36건, 입고중 115건, 완료후 11건)<br>• 기번별 독립 저장소(`localStorage`), 항목별 완료 체크 및 일시 자동 기록<br>• 인쇄/PDF 최적화 A4 양식 및 엑셀 내보내기<br>• 부서별 필터, 진행상태 필터, 실시간 키워드 검색<br>• 상단 4개 진척도 카드 클릭 시 해당 단계 즉시 필터링<br>• 상단 슬림 접이식 **공수비행(Ferry Flight, 7C*M)** 실시간 레이더 추적 내장 |

---

### ※ Work Package 분석기 10대 산출 기준 (주1 ~ 주10)
1. **주1) 제작 후 14년 이상 노후기**: `+50 M/H` (제작일자 기준 `mfgAge >= 14년`, 부식/크랙 등 구조 결함 다수 발생)
2. **주2) 4C 이상 CHK 또는 도입 후 7년 경과**: `+50 M/H` (`cLevel >= 4` 또는 `delivAge >= 7년`, 결함 빈발)
3. **주3) GLY & LAV 장탈 점검 (WET AREA)**: `+200 M/H` 및 **중정비 TAT 최소 12일** 보정 (`53-380`, `53-350`, `53-400`, `53-410` 계열 카드 포함 시)
4. **주4) Bear Strap & Frame NDI**: `+40 M/H` (`53-990-00-30J/49J/50J`, R/H FWD GLY 장탈 필요. **단, 주3과 중복 시 0 M/H 적용**)
5. **주5) Wing 전체 Fuel Tank Access Panel Remove**: `+40 M/H` (`57-020`, `57-170`, `57-180`, `57-190` 계열 등)
6. **주6) 행가 외부 작업**: `+50 M/H` (`737-AWS-72-096` ENG cleaning 및 H/E water cleaning 타 작업 stop 손실 보정)
7. **주7) STAB' Trim ACT' 교환**: `+50 M/H` (`27-108-00-01` 제주항공 실적 90 M/H 소요 반영)
8. **주8) NGS HEAT EXCHANGER 장탈**: `+10 M/H` (`47-310-00-01` 실제 장탈 공수 보정)
9. **주9) LIVERY PAINT 후 10년 경과 (도입일자 기준)**: `+50 M/H` (`delivAge >= 10년`, Paint condition 및 Composite erosion 보정)
10. **주10) Landing Gear 교환**: ALL L/G `+400 M/H`, ONLY NLG `+200 M/H` (랜딩기어 교환 및 Rigging/점검 공수)
- **최종 공식**: `TAT = ceil((MPD M/H + AD/SB/EO M/H + 가중치) / 100)` (단, 주3 해당 시 `tatDays >= 12`)

---

## 3. 사용자 전용 필수 개발 규칙 (Strict Guidelines)

새로운 대화 또는 기능 추가 시 아래 원칙을 반드시 100% 준수해야 합니다.

### ① 극미니멀리즘 및 중복 요소 전면 배제 (Zero Redundancy)
- **중복 동선 금지**: 상단 [메뉴] 드롭다운에서 모든 모듈로 즉시 전환할 수 있으므로, '초기화면으로 이동', '홈' 같은 중복 버튼은 절대 추가하지 않습니다.
- **기본 화면 완전 공백**: 웹 페이지 접속 시 어떠한 카드나 장식, 안내 문구도 없는 100% 깨끗한 빈 공백 상태로 시작합니다.
- **불필요한 배지/순번 상자 금지**: 메뉴나 카드에 1, 2, 3, 4 등의 불필요한 번호 박스나 꼬리표를 붙이지 않습니다.
- **잡다한 요소 및 이모티콘 일절 배제**: 버튼, 타이틀, 상태 배지, 푸터 등에 불필요한 이모지(✈, 📦, 📊, 🔍, ⏳, ✅ 등)를 절대 넣지 않습니다.
- **부연 설명 극도 지양**: 시스템 기능 설명, 튜토리얼 텍스트, 당연한 안내성 문구(예: '운항 스케줄을 업로드하면...', '폴더를 복사하여...')를 전면 배제합니다.
- **특수문자 지양**: `·`, `『 』` 같은 비표준 특수문자는 피하고 키보드 표준 기호(`-`, `[ ]`, `,`)만 사용합니다.

### ② 부서 명칭 표준
- **생산계획팀** ➔ **`생산계획파트`**
- **구매팀** ➔ **`항공기재팀(구매팀)`**
- **정비지원팀** ➔ **`정비기획팀`**
- **정비팀 출장자** ➔ **`정비팀`**
- **유관 MRO 제거**: C-Check는 MRO에서 전담 수행하므로 유관부서 목록에서 `MRO` 문구는 모두 배제합니다.
- **부서 배지 수직 정렬**: 주관/유관 부서가 여러 개일 경우, `flex-col`로 줄바꿈하여 왼쪽 시작선을 일치시킵니다.

### ③ 체크리스트 하위 업무 불릿 표기
- 하위 세부 점검 항목은 **단일 불릿(`• `)** 하나로만 표기합니다.
- 엑셀 원문에 있던 `-`와 겹쳐서 `• -` 형태로 중복 표기되지 않도록 `cleanText = s.replace(/^[-•·*]\s*/, '').trim()` 처리합니다.

### ④ 대상 항공기 선택기 (Combobox) 동작 규칙
- **45대 실제 운항 기번**: `HL7213` ~ `HL8766` (공통/표준 체크리스트 가상 옵션 없음).
- **표시 포맷**:
  - 일반 리스기: `HL7213 (기령 17.2년, 반납까지 2.8년)` — 현재 날짜(`new Date()`) 기준 실시간 계산.
  - 구매기(HL8331 등) 또는 반납일 N/A 기번: `HL8331 (기령 15.1년)` — **구매기/자가보유 등 추가 꼬리표 일절 표시 안 함**.
- **선택 해제(토글 및 백스페이스) 규칙**:
  - 기번 입력창에서 백스페이스/Delete로 글자를 모두 지우면 **기존 기번으로 강제 복귀되지 않고 빈칸 유지**.
  - 드롭다운 목록에서 **이미 선택된 기번을 한 번 더 누르면 선택 해제(토글 오프)**.
  - 기번 미선택 상태에서는 체크박스 클릭이나 엑셀 저장 시 기번을 먼저 선택하도록 안전 안내 팝업 출력.

### ⑤ 공수비행 (Ferry Flight, 7C*M) 모니터링 규칙
- **편명 표준**: `7C*M` (예: `7C8305M`, `7C7213M`, `7C8032M` 등).
- **레이더 맵 필터링**: 좌측 실시간 레이더(`globe.adsb.lol`, iOS 제3자 쿠키 차단 환경 호환)는 `filterCallSign=(7C.*M|JJA.*M)` 정규식 필터 및 `hideSideBar&hideButtons`를 적용하여 **사이드바 및 부가 버튼이 없는 순수 풀스크린 지도에 오직 제주항공 7C*M 공수편만 선별 표시**하며, 우측 하단 `ADS-B Live ↗` 배지를 눌러 새 창에서 전체화면 조회도 지원.
- **초미니멀 UI**: 레이더 및 추적 목록 하단의 불필요한 설명 안내문, 장황한 빈 상태 튜토리얼, 중복 배지 및 미사용 버튼을 일괄 정리하여 완전한 비즈니스 미니멀 화면 구현.
- **실시간 추적 목록 및 자동 누적 (가짜 데이터 완전 배제)**: 더미/가짜 스케줄 데이터를 모두 제거하고, GitHub Actions(`.github/workflows/track-ferry-flights.yml`, 15분 주기)가 무료 공개 `api.adsb.lol`로 제주항공 전 기번의 `7C*M`/`JJA*M` 공수편을 자동 감지하여 `ferry_history.json`에 누적(비행중 -> 착륙 20분 후 자동 `종료` 전환)하며, 웹 UI가 이를 수동 등록 기록과 통합 표시.
- **Flightradar24 연동**: 상단 및 각 항목별 `FR24 ↗` 다이렉트 링크를 제공하여 새 창에서 상세 이착륙 이력 조회 지원.
- **체크리스트 상호 연동**: 공수편 클릭 또는 조회 시 대상 항공기(`HL****`) 체크리스트가 즉시 자동 선택되어 업무 연속성 보장.
- **아코디언 UI**: 기본적으로 펼쳐져 있으며, 필요 시 언제든 한 줄 요약 바로 접기(`▲/▼`) 가능.

### ⑥ SAP 오더 자동 생성기 규칙 (객실 소독/청소, ALL CARPET REPLACE, LAP BELT)
- **VBScript 생성**: UTF-16LE BOM 인코딩을 적용하여 한글 깨짐 없이 Windows 기본 스크립트 호스트에서 100% 실행되도록 보장.
- **실행 결과 및 로그 정책**:
  - 정상 성공 시(실패 0건): 로그 파일을 생성하지 않고 완료 팝업에 성공 건수만 간결 표시.
  - 오류/실패 발생 시(`failCnt > 0`): 사용자의 `Downloads(다운로드)` 폴더에 단계별 오류 및 SAP 상태바 에러 메시지를 기록한 `SAP_*오더_실행결과_YYYYMMDD_HHMMSS.log` 파일 자동 생성 후 팝업에 경로 및 원인 안내.
- **대기열 테이블 표기**: 포함/미포함 등 상태를 직관적인 한글(`포함`, `미포함`)로 명확히 표시하며, 하이픈(`-`) 등의 모호한 기호는 배제.

---

## 4. GitHub 저장소 동기화 및 배포 규칙 (GitHub Sync & Deployment)

### ① GitHub에 업로드(Tracked)되는 핵심 파일 목록
- **`index.html`**: 모든 기능(WP 분석기, 체크리스트, 객실오더)이 집약된 단일 메인 웹 애플리케이션
- **`heavy_maintenance_allinone_offline.zip`**: 최신 `index.html`, `실행하기.bat`, `app_icon.png`, `vendor/` 자산이 포함된 오프라인 패키지
- **`PROJECT_STATE.md`**: 본 인수인계 및 개발 스타일 가이드 문서
- **`README.md`**: 저장소 안내 문서
- **`실행하기.bat`**: Windows 로컬 브라우저 자동 실행 배치 파일
- **`app_icon.png`**: 앱 아이콘 및 파비콘
- **`vendor/`**: 자체 호스팅된 SheetJS (`xlsx.full.min.js`) 및 Tailwind CSS (`tailwind.min.js`)

*(※ 사내 기밀 및 원본 참조 파일인 `자료/` 폴더와 `*.pptx` 파일은 `.gitignore`에 의해 GitHub에 올라가지 않고 로컬에만 안전하게 보관됩니다.)*

### ② 코드 수정 시 필수 배포 절차
코드를 수정할 때마다 AI는 항상 아래 3단계를 자동으로 일괄 수행해야 합니다:
1. `index.html` 기능 수정 및 검증
2. 최신 `index.html`을 포함하여 `heavy_maintenance_allinone_offline.zip` 압축 파일 재생성
3. `git add`, `git commit`, `git push origin main` 실행 ➔ **GitHub Pages 자동 배포 완료** (약 30초 내 라이브 반영)

---

## 5. 파일 구성

```text
WP_분석기/
├── index.html                           # 포털 단일 메인 웹 애플리케이션
├── heavy_maintenance_allinone_offline.zip # 오프라인 배포용 통합 패키지 (Git 추적)
├── 실행하기.bat                          # 오프라인 실행용 배치 파일
├── app_icon.png                         # 파비콘 및 앱 아이콘
├── PROJECT_STATE.md                     # [본 파일] 프로젝트 인수인계 및 가이드
├── README.md                            # GitHub 저장소 안내 문서
└── vendor/                              # 완전 오프라인 구동용 로컬 라이브러리
    ├── tailwind.min.js                  # Tailwind CSS
    ├── xlsx.full.min.js                 # SheetJS 엑셀 파서/빌더
    └── README_오프라인_사용방법.txt
```

---

## 6. 다음 작업 시 빠른 시작 팁

새로운 채팅창을 시작하실 때 아래 한 줄만 입력하시면 즉시 이어서 작업이 가능합니다:

```text
이 프로젝트는 제주항공 중정비 All in One 웹 포털이야. PROJECT_STATE.md 확인하고 이어서 진행하자.
```
