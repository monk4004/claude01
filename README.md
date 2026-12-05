# claude01
클로드코드 성능 체감을 위한 프로젝트

## 엑셀 개인정보 가리기 (xlsxmasker)

엑셀(xlsx·xlsm)과 한글(hwpx) 파일 속 개인정보를 **내 PC 안에서만** 찾아 마스킹하거나 가명처리합니다. 원본 서식은 그대로 유지됩니다.
웹 화면 왼쪽의 **[엑셀] / [한글]** 으로 문서 종류를 고릅니다 (엑셀은 초록, 한글은 파랑).
계획서: [docs/엑셀_개인정보_가리기_계획서.md](docs/엑셀_개인정보_가리기_계획서.md)

### 실행
```bash
pip install -r requirements.txt
python -m xlsxmasker            # 웹 화면 (브라우저가 열림, 마지막 탭을 닫으면 종료)
```

### 명령줄
```bash
python -m xlsxmasker analyze 명단.xlsx                      # 열마다 추천 보기
python -m xlsxmasker mask 명단.xlsx                         # 추천대로 마스킹 → 명단_가림.xlsx
python -m xlsxmasker mask 명단.xlsx --pseudo --map-password 암호   # 확실한 열은 가명 + 대응표
python -m xlsxmasker restore 명단_가림.xlsx 명단_대응표.xlsx --map-password 암호
python -m xlsxmasker mask 상담기록.hwpx --pseudo --map-password 암호   # 한글 문서도 같은 명령
```

### 하는 일 (엑셀)
- 열 제목과 값 모양으로 개인정보 열 추천: 성명, 전화, 주민·외국인등록번호, 주소, 이메일, 카드, 계좌, 차량, 생년월일, 나이, 여권, 운전면허, 비고란 문장 속 개인정보
- 열마다 마스킹 / 가명(성명001…) / 문장 속만 가리기 / 비우기 / 그대로
- 동명이인 구분(선택): 성명을 가명으로 바꿀 때 같은 행의 기준 열(생년월일·전화·주소 등) 값이 다르면 다른 가명. 대응표에 "구분 값" 열이 붙음
- 숨긴 시트·행·열, 메모와 작성자, 문서 속성, 수식 계산값, 피벗 캐시, 차트·도형 글자, mailto 링크까지 정리
- xlsx 내부 XML을 직접 고쳐 셀 값만 바꿈 (서식·차트·도형 유지)
- 저장 후 결과 파일을 다시 열어 남은 개인정보 재검사
- 암호 걸린 원본 열기. 가릴 때마다 되돌리기용 대응표(가명 + 마스킹·비우기 기록)를 암호(AES) 걸린 xlsx로 저장
- 가린 파일을 LLM 등이 고쳐도(열 이동·추가, 수식·매크로 추가, 문장 속 가명) 대응표로 되돌리기
- xlsm(매크로 포함) 원본은 결과도 xlsm으로, 매크로 보존

- 같은 형식의 엑셀 여러 개를 한꺼번에: 첫 파일에서 고른 열·처리 방법을 나머지에 적용(열 위치가 아니라 시트 이름·열 제목으로 찾음).
  같은 사람은 모든 파일에서 같은 가명, 결과는 zip 하나, 대응표는 하나

### 하는 일 (한글 hwpx)
- hwpx만 지원 (HWP 바이너리는 한글에서 ‘한글 표준 문서(*.hwpx)’로 다시 저장해서 사용)
- 모양(주민번호·전화·이메일·카드·차량 등), 표의 제목 칸(성명 | 홍길동), 제목 줄 아래 칸, ‘성명: 홍길동’ 같은 글로 찾고,
  찾은 이름이 본문 다른 곳에 또 나오면 함께 가림. 빠진 낱말은 화면에서 직접 추가
- 본문, 표 안, 머리말·꼬리말, 각주·미주, 메모, 글상자, 숨은 설명, 변경 추적으로 지운 글자까지 검사
- 글자 모양이 바뀌어 여러 묶음(run)으로 나뉜 번호도 이어서 찾고, 서식은 그대로 둔 채 글자만 바꿈
- 메모(삭제 또는 작성자·개인정보만 가림), 문서 정보의 지은이·마지막 저장한 사람, 미리보기 그림·글자, 변경 추적 작성자, 하이퍼링크 주소 정리
- 그림 속 글자와 문서에 넣은 개체(OLE)는 검사하지 못해 화면에서 알려 줌
- 같은 대응표 방식으로 되돌리기: 가명은 글자로 찾아(문장을 고쳐도 됨), 마스킹은 문서에 나온 순서대로 맞춤. 지운 글자·메모는 되돌릴 수 없음
- 가린 엑셀을 보고 LLM이 새로 쓴 한글 문서도 그 엑셀의 대응표로 되돌리기 (가명은 문장 속에서도 찾음,
  *로 가린 값은 하나의 원래 값에만 대응할 때만 되돌림 → LLM에 넘길 파일은 가명 권장)
- 결과 파일 열기 암호는 한글에서 직접 설정 (암호 걸린 hwpx 원본은 암호를 풀고 올려야 함)

### 테스트
```bash
pip install -r requirements-dev.txt
python -m pytest tests
```
LibreOffice가 설치되어 있으면 결과 파일을 실제로 열어 보는 테스트도 함께 실행됩니다.

### Windows 실행 파일 (exe)
GitHub에 올리면 **Actions → Windows build**가 Windows 서버에서 테스트, exe 빌드, 실제 실행 점검까지 하고
`XlsxMasker-windows` 아티팩트로 `XlsxMasker.exe`를 올립니다. `v1.0.0`처럼 `v`로 시작하는 태그를 올리면 릴리스에도 붙습니다.

직접 빌드하려면 (Windows에서 빌드해야 Windows용 exe가 나옵니다):
```bash
pip install -r requirements-dev.txt pyinstaller
pyinstaller --noconfirm --clean packaging/xlsxmasker.spec   # → dist/XlsxMasker.exe
python packaging/smoke_test.py dist/XlsxMasker.exe          # 실행 점검
```
exe를 더블클릭하면 웹 화면이 열리고, 명령줄 기능도 `XlsxMasker.exe mask 명단.xlsx`처럼 그대로 쓸 수 있습니다.
맥에서 올린 파일처럼 한글 파일명이 자모로 분리되어 들어와도 결과 파일명은 Windows 방식(NFC)으로 맞춥니다.

### 디자인 참고
화면 배치는 아래 Figma Community 시안을 참고해 코드로 새로 만들었습니다 (에셋 직접 사용 없음).
- Design based on "Rorty: Wizard/Stepper Form" by NOGNOG (CC BY 4.0): 왼쪽 세로 단계 표시
- Design based on "OWA: Wizard/Stepper + Table + Sidebar" by NOGNOG (CC BY 4.0): 사이드바, 필터·상태 배지가 있는 표
- Design based on "PrivacyOS" (Figma Community, CC BY 4.0): 요약 카드, 위험도순 목록
