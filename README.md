# Semes_txt — Parts Collector

여러 PDF 도면의 Part List에서 부품 DB에 필요한 세 항목만 추출하는 전용 프로그램입니다. 원본 SEMES의 표 검출 알고리즘을 재사용하며, 번호 일치 검사·체결 판정·부품 DB 조회·Digi-Key API는 실행하지 않습니다.

## 실행 방법

Windows: Releases → latest → PartsCollector-windows.zip을 내려받아 압축을 풀고 PartsCollector.exe를 실행합니다. 또는 아래 방법으로 직접 실행/빌드합니다.

Python 3.10 이상:

    python -m pip install -r requirements.txt
    python parts_collect.py

1. PDF 대량 선택으로 폴더를 고른 뒤 목록에서 Ctrl/Shift 또는 전체 선택으로 원하는 PDF를 추가합니다. 폴더 전체 추가는 하위 폴더까지 모두 읽습니다. 파일/폴더 드래그 및 여러 번 추가도 가능합니다. 프로그램에서 정한 PDF 개수 상한은 없습니다.
2. 기본은 동일 부품을 한 행으로 통합하고 등장한 PDF 개수가 많은 순서로 정렬합니다. 원본 행을 모두 보존하려면 중복 제거 체크를 해제합니다.
3. Part List 추출 및 Excel 저장을 눌러 결과 파일 위치를 선택합니다.

## 대표 PDF로 Part List 기준 좌표 설정 / 미리보기

- 메인 화면에서 대표 PDF를 선택한 다음 **Part List 좌표 설정 / 미리보기**를 누릅니다. 목록이 비어 있어도 창에서 대표 PDF를 열 수 있습니다.
- 현재 설정된 좌표로 실제 표를 검출합니다. 맞지 않으면 확대하여 Part List 맨 아래 제목 줄(No., Type, Specification, Maker, Q'ty, Remark) 전체를 드래그합니다. 자동 검출 버튼도 사용할 수 있습니다.
- 초록색은 제목 줄, 빨간색은 전체 표, 파란색은 행·열 경계, 회색 점선은 지정 기준 영역입니다. 오른쪽에는 실제 TYPE / SPECIFICATION / MAKER 추출값이 표시되며 행을 선택하면 도면에서 해당 행이 강조됩니다.
- **기준 좌표 저장** 버튼으로 검출이 확인된 제목 줄 좌표를 coordinates.py에 저장합니다. EXE로 실행하면 EXE 옆에 만들어집니다. 소스로 실행하면 소스 폴더에 저장됩니다.
- 이후 모든 PDF에서 저장된 좌표를 기준으로 추출합니다. 양식이 같다면 한 번만 설정하면 됩니다. 검출 실패 시 저장하지 않고 기존 좌표를 유지합니다.

## 결과 Excel

PART_LIST 시트에는 TYPE, SPECIFICATION, MAKER, PDF_COUNT 네 열을 저장합니다. PDF_COUNT는 세 값이 모두 동일한 품목이 등장한 서로 다른 PDF 파일 개수입니다. 한 PDF 안에서 같은 품목이 여러 행 또는 페이지에 나오더라도 1로 계산합니다. 같은 경로의 PDF를 여러 번 추가해도 한 파일로 처리하며, 경로가 다른 파일은 별개로 계산합니다. 추출에 실패한 페이지의 품목은 집계할 수 없습니다.
품번의 앞자리 0과 문자 표기를 그대로 유지합니다. 세 열이 전부 빈 행은 제외합니다.
중복 제거 옵션은 세 열의 문자열이 모두 같은 행만 제거하며, 같은 품번이라도 제조사 또는 유형이 다르면 남깁니다.

ERRORS 시트에는 읽지 못한 PDF 파일명, 페이지 번호, 오류 이유가 기록됩니다. 한 파일이나 페이지가 실패해도 나머지는 계속 처리합니다. 원본 PDF는 변경하지 않습니다. 모든 페이지를 대상으로 추출하며, Part List가 없는 페이지도 확인 대상으로 기록합니다.

기존 coordinates.py의 part list 기준 좌표를 사용하며, 용지 크기에 맞게 환산합니다. 위치가 다른 벡터 표는 세 제목을 찾아 다시 시도합니다. 텍스트가 없는 스캔 PDF는 OCR이 필요하므로 오류로 표시됩니다. 실제 도면 양식이 다른 경우 좌표 또는 검출 규칙의 추가 조정이 필요할 수 있습니다.

## 명령줄 / 테스트 / Windows exe

    python parts_collect.py "도면폴더" -o "부품목록.xlsx"
    python parts_collect.py "도면1.pdf" "도면2.pdf" -o "부품목록.xlsx" --keep-duplicates
    python -m unittest discover -s tests -p "test_parts_collect.py"

Windows에서 build_exe.bat을 실행하면 dist/PartsCollector.exe가 생성됩니다.

새 진입점은 parts_collect.py입니다. 이전 SEMES의 검도 코드 및 내장 DB 파일은 참조용으로 보존했지만 새로운 수집 프로그램에서 사용하지 않습니다. 기존 SEMES 저장소는 변경하지 않습니다.
