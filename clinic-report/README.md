# 의원 경영 리포트 프로토타입

의원의 EMR 집계 데이터(테스트 DB)와 외부 공개 데이터(구글 뉴스, 심평원, 위키미디어)를 합쳐 월간 리포트 형태로 보여주는 목업입니다.
**샘플 · 개발 테스트 DB 기준이며 실제 병원 수치가 아닙니다.**

## 구성
- `live.html` : 화면(단일 페이지). 계절별 테마, 내원 추이·진료 Top·요일×시간 표(마우스 올림 요약), 주변 의원 지도, 접종/비급여 시나리오, 뉴스·블로그 글 초안
- `server.ps1` : 로컬 서버(PowerShell 5.1, 포트 8765). DB는 읽기 전용 세션으로 집계 쿼리만 실행
- `strengthen.sql` : 접종·주사 항목 집계 쿼리

## 실행
```powershell
$env:DATA_GO_KR_KEY = '<공공데이터포털 인증키(인코딩된 값)>'   # 주변 의원 조회용
$env:KAKAO_JS_KEY   = '<카카오 JavaScript 키>'                 # 선택: 없으면 OpenStreetMap
powershell -NoProfile -ExecutionPolicy Bypass -File server.ps1
# 브라우저에서 http://localhost:8765/
```
- DB 접속 정보는 이지스 PC 레지스트리(`HKLM\SOFTWARE\WOW6432Node\MccClinic\Setting`)에서 읽으며 저장소에는 포함되지 않습니다.
- `Npgsql.dll`은 eGhis 빌드 폴더(`eGhisSolution\bin`)의 것을 사용합니다.

## 주의
- 개인 식별 정보는 조회·표시하지 않습니다. 집계만 사용하며 진단별 10건 미만은 숨깁니다.
- 비급여 구분(`edi_gb='01'`)과 항목 분류는 테스트 DB 기준 가정이라 운영 DB 확인이 필요합니다.
- "다른 의원 비급여 단가"는 예시 데이터(AAA~HHH 병원)입니다.
- 블로그 글 초안은 미리 작성한 문안이며 게시 전 검토와 의료광고 관련 법령 확인이 필요합니다. 사진은 위키미디어 공용(자유 이용 라이선스)입니다.
