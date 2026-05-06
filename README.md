# Evidence Capture

쇼핑몰 상품 상세페이지를 증거자료용 A4 가로 PDF로 만드는 캡쳐 도구입니다.

## 다른 PC에서 사용하는 방법

이 폴더 전체를 USB, 압축파일, OneDrive 등으로 다른 PC에 복사한 뒤 `start.bat`을 실행하세요.

처음 실행하는 PC에서는 아래 프로그램이 필요합니다.

- Google Chrome
- Python 3.10 이상
- 인터넷 연결: 첫 실행 때 필요한 Python 구성요소를 설치합니다.

Python을 설치할 때는 설치 화면의 `Add python.exe to PATH` 항목을 체크하세요.

Python이 이미 설치되어 있는데도 찾지 못한다면:

```text
1. python-path.txt.example 파일을 복사해서 python-path.txt 이름으로 바꿉니다.
2. python-path.txt 안에 이 PC의 python.exe 전체 경로를 적습니다.
3. start.bat 또는 run.bat을 다시 실행합니다.
```

예:

```text
C:\Users\사용자\AppData\Local\Programs\Python\Python312\python.exe
```

## 실행 순서

가장 쉬운 방법:

```text
start.bat
```

직접 나눠서 실행하려면:

```text
1. run-chrome.bat 실행
2. 열린 Chrome에서 필요한 사이트 로그인
3. run.bat 실행
4. 브라우저가 자동으로 열리면 엑셀 업로드 후 캡쳐 시작
```

브라우저가 자동으로 열리지 않으면 실행 창에 표시되는 `http://localhost:포트번호` 주소로 접속하세요.

## 저장 위치

결과물은 기본적으로 아래 폴더에 저장됩니다.

```text
%USERPROFILE%\Downloads\EvidenceCapture
```

## 엑셀 형식

첫 행에 아래 둘 중 하나를 사용합니다.

```text
filename | URL
```

또는

```text
파일명 | URL
```

`filename`은 비워도 됩니다. 비어 있으면 URL에서 자동으로 파일명을 만듭니다.

## 현재 기능

- 엑셀 업로드: `filename`, `URL` 두 열 사용
- Chrome 주소 표시줄부터 화면 하단까지 캡쳐
- UTCk 시간창 캡쳐 시도, 실패 시 우측 하단 시간 박스로 대체
- URL별 통합 PDF 생성
- URL별 크롬 페이지 인쇄 PDF 별도 저장
- PDF 구성:
  - 표지
  - 상품 첫 화면
  - 판매자정보
  - 상세페이지 스크롤 캡쳐
- 원본 PNG와 작업 로그 보관
- 네이버 판매자정보 팝업 수동 대기

## 문제가 생길 때

- `Python 3.10 이상을 찾지 못했습니다.`: Python을 설치한 뒤 다시 실행하세요.
- `Chrome을 찾지 못했습니다.`: Google Chrome을 설치한 뒤 다시 실행하세요.
- 구성요소 설치 실패: 인터넷 연결 또는 회사/기관 보안 프로그램 차단 여부를 확인하세요.
- Chrome 연결 필요: `run-chrome.bat`으로 열린 Chrome 창을 닫지 않은 상태에서 `run.bat`을 실행하세요.
