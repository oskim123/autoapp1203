# 제조기업 생산실적 분석 및 업무 보고서 자동화

엑셀 생산실적 파일을 통합·검증하고, 동일한 분석 조건으로 대시보드와 Word/Excel 결과물을 생성하는 Python 3.13 기반 앱입니다. 외부 데이터베이스, 유료 API, API 키, OCR을 사용하지 않습니다.

## 프로젝트 구성

```text
manufacturing_ax/
├── app.py                         # 한국어 Streamlit 대시보드
├── report_engine.py               # 입력 검증, 분석, 보고서 엔진
├── batch.py                       # 폴더 단위 일괄 처리
├── requirements.txt
├── README.md
├── run_local.bat                  # Windows 로컬 웹앱
├── run_batch.bat                  # Windows 일괄 처리
├── input/                          # 일괄 처리 입력 엑셀
├── templates/report_template.docx # 편집 가능한 기본 보고서 양식
├── output/                         # 생성 결과물
└── examples/                       # 샘플 입력 및 실행 결과 예제
```

## 엑셀 입력 규칙

필수 열은 `일자`, `생산라인`, `품목`, `계획수량`, `생산수량`, `불량수량`, `정지시간(분)`입니다. 열 순서는 달라도 되며 `날짜`, `생산일자`, `라인`, `제품`, `실적수량`, `정지시간` 등 일반적인 한글/영문 별칭도 인식합니다. 통합문서의 필수 열이 있는 모든 시트를 읽습니다.

- 날짜는 엑셀 날짜 또는 날짜로 해석할 수 있는 문자열이어야 합니다.
- 수량과 정지시간은 숫자여야 하며 음수 값은 제외됩니다.
- 필수 값/숫자/날짜 오류, 필수 열 누락, 불량수량이 생산수량보다 큰 행은 분석에서 제외하고 검증 결과에 기록합니다.
- 중복 레코드는 최초 1건만 분석하고 이후 중복은 검증 결과에 표시합니다.
- 임시 엑셀 파일(`~$`로 시작)과 하위 폴더는 자동 탐색하지 않습니다.
- 수량 기준 달성률과 불량률을 계산합니다. 분모가 0이면 비율은 0%입니다. 합계 비율은 개별 비율의 평균을 사용하지 않습니다.

## Windows에서 로컬 실행

1. Python 3.13을 설치하고, 이 폴더를 압축 해제합니다.
2. `run_local.bat`을 더블클릭합니다. 최초 실행 시 `.venv` 가상환경을 만들고 필요한 패키지를 설치합니다.
3. 브라우저에서 표시되는 Streamlit 주소를 엽니다.
4. 엑셀을 업로드하거나 `input` 폴더에 엑셀 파일을 복사합니다. 로컬 모드에서는 분석 대상 폴더 경로를 직접 입력할 수도 있습니다.
5. 사이드바에서 기간, 라인, 제품, 달성률 목표, 허용 불량률을 선택한 후 보고서를 생성합니다.
6. 결과물은 웹 화면에서 다운로드되며 로컬 실행 시 `output` 폴더에도 저장됩니다.

### GitHub 실습자료 화면에 표시하기

대시보드의 **GitHub 저장소 파일** 표에서 공개 저장소의 파일 목록과 다운로드 링크를 확인할 수 있습니다. **파일 목록 새로고침** 버튼을 누르면 최신 목록을 다시 가져옵니다. **GitHub 실습 엑셀 불러오기**를 누르면 `main/sample_production.xlsx`를 검증한 뒤 분석 화면에 표시합니다. 이 기능은 합성 실습자료 전용이며 사내 생산자료를 공개 저장소에 올리지 마세요.

명령 프롬프트에서 직접 실행하려면:

```bat
py -3.13 -m venv .venv
call .venv\Scripts\activate.bat
python -m pip install -r requirements.txt
set MANUFACTURING_LOCAL_MODE=1
python -m streamlit run app.py
```

## 폴더 일괄 처리

엑셀 파일을 `input` 폴더에 넣고 `run_batch.bat`을 더블클릭합니다. 완료 시 Word 및 Excel 결과가 `output` 폴더에 저장됩니다. 각 실행은 날짜·시간 및 중복 번호가 붙은 새 파일명을 사용하므로 이전 결과를 덮어쓰지 않습니다.

직접 실행 및 사용자 지정 경로:

```bat
python batch.py
python batch.py --input "D:\생산데이터" --output "D:\분석결과"
python batch.py --attainment-target 98 --defect-limit 1.5
```

폴더에 처리 가능한 파일이 없거나 유효한 데이터가 없을 때는 오류와 종료 상태를 출력합니다. 잘못된 파일은 파일별 오류를 기록하고, 다른 파일에서 정상 데이터가 있으면 처리를 계속합니다.

## Streamlit Community Cloud 배포

1. 프로젝트를 GitHub 저장소에 올립니다. `.venv`, `input`의 사내 파일, `output` 결과물, 비밀 설정은 커밋하지 마세요.
2. Streamlit Community Cloud에서 저장소와 브랜치를 선택하고 앱 파일을 `app.py`로 지정합니다.
3. Cloud가 `requirements.txt`를 기준으로 패키지를 설치합니다.
4. 클라우드 앱은 파일 업로드 및 브라우저 다운로드를 사용합니다. 사용자 PC의 폴더 경로를 열거나 서버 임의 경로를 선택하는 기능은 제공하지 않습니다.

커뮤니티 클라우드 인스턴스의 파일시스템은 영구 저장소로 보장되지 않습니다. 클라우드에서 생성한 결과물은 다운로드해 보관하세요. 입력 엑셀은 민감한 생산정보가 포함될 수 있으므로 사내 배포 정책에 따라 업로드 여부를 판단해야 합니다.

## GitHub에 업로드

```bat
git init
git add app.py report_engine.py batch.py requirements.txt README.md run_local.bat run_batch.bat .gitignore templates examples
git commit -m "Add manufacturing production analysis app"
git branch -M main
git remote add origin https://github.com/<계정>/<저장소>.git
git push -u origin main
```

회사 원본 엑셀이나 생성 보고서에 개인정보·영업비밀이 포함될 수 있습니다. GitHub에 올리기 전에 포함 파일을 확인하고, `.gitignore` 설정을 유지하세요.

## Word 양식 수정

`templates/report_template.docx`는 기본 회사 양식 예제입니다. 레이아웃을 편집할 때 `[[REPORT_TITLE]]`, `[[PERIOD]]`, `[[OVERVIEW]]`, `[[KPI_TABLE]]`, `[[LINE_TABLE]]`, `[[PRODUCT_TABLE]]`, `[[ISSUES]]`, `[[OPINION]]`, `[[ACTIONS]]`, `[[CHART]]` 자리표시자를 유지하면 해당 위치에 결과가 삽입됩니다. 양식 파일이 없으면 기본 양식을 자동으로 생성합니다.

## 분석 기준 및 주의사항

- 생산 달성률 = 생산수량 합계 / 계획수량 합계 × 100
- 불량률 = 불량수량 합계 / 생산수량 합계 × 100
- 양품수량 = 생산수량 - 불량수량
- 라인/제품/일자 분석표의 목표 미달 및 불량률 초과 표시와 보고서 의견은 필터된 데이터, 설정한 임계값을 사용합니다.
- 규칙 기반 분석은 관측되지 않은 불량·정지 원인을 추정하지 않습니다. 원인 규명을 위해 설비 로그, 품질 기록, 작업 내역을 추가 확인하도록 안내합니다.

## 테스트

```bat
python -m unittest discover -s tests -v
```

`examples`에는 실습용으로 합성한 생산실적 샘플 및 실행 결과 예제가 포함됩니다. 사용자가 제공한 원본 엑셀은 이 프로젝트 생성 시 작업공간에서 확인되지 않았으므로, 예제 파일의 열 구조와 처리 결과를 검증했습니다.
