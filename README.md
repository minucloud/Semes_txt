# Semes_txt — Parts Collector

여러 PDF 도면의 Part List에서 부품 DB에 필요한 세 항목만 추출하는 전용 프로그램입니다. 원본 SEMES의 표 검출 알고리즘을 재사용하며, 번호 일치 검사·체결 판정·부품 DB 조회·Digi-Key API는 실행하지 않습니다.

## 실행 방법

Windows: Releases → latest → PartsCollector-windows.zip을 내려받아 압축을 풀고 PartsCollector.exe를 실행합니다. 또는 아래 방법으로 직접 실행/빌드합니다.

Python 3.10 이상:

    python -m pip install -r requirements.txt
    python parts_collect.py

1. PDF 추가로 여러 PDF를 선택하거나 폴더 추가로 하위 폴더까지 한꺼번에 불러옵니다. 파일/폴더를 목록에 드래그해도 됩니다.
2. 필요하면 동일 부품 행 중복 제거 옵션을 선택합니다. 기본은 모든 행 유지입니다.
3. Part List 추출 및 Excel 저장을 눌러 결과 파일 위치를 선택합니다.

## 결과 Excel

PART_LIST 시트에는 TYPE, SPECIFICATION, MAKER 세 열만 저장됩니다.
품번의 앞자리 0과 문자 표기를 그대로 유지합니다. 세 열이 전부 빈 행은 제외합니다.
중복 제거 옵션은 세 열의 문자열이 모두 같은 행만 제거하며, 같은 품번이라도 제조사 또는 유형이 다르면 남깁니다.

ERRORS 시트에는 읽지 못한 PDF 파일명, 페이지 번호, 오류 이유가 기록됩니다. 한 파일이나 페이지가 실패해도 나머지는 계속 처리합니다. 원본 PDF는 변경하지 않습니다. 모든 페이지를 대상으로 추출하며, Part List가 없는 페이지도 확인 대상으로 기록합니다.

기존 coordinates.py의 part list 기준 좌표를 사용하며, 용지 크기에 맞게 환산합니다. 위치가 다른 벡터 표는 세 제목을 찾아 다시 시도합니다. 텍스트가 없는 스캔 PDF는 OCR이 필요하므로 오류로 표시됩니다. 실제 도면 양식이 다른 경우 좌표 또는 검출 규칙의 추가 조정이 필요할 수 있습니다.

## 명령줄 / 테스트 / Windows exe

    python parts_collect.py "도면폴더" -o "부품목록.xlsx"
    python parts_collect.py "도면1.pdf" "도면2.pdf" -o "부품목록.xlsx" --deduplicate
    python -m unittest discover -s tests -p "test_parts_collect.py"

Windows에서 build_exe.bat을 실행하면 dist/PartsCollector.exe가 생성됩니다.

새 진입점은 parts_collect.py입니다. 이전 SEMES의 검도 코드 및 내장 DB 파일은 참조용으로 보존했지만 새로운 수집 프로그램에서 사용하지 않습니다. 기존 SEMES 저장소는 변경하지 않습니다.
