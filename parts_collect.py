"""PDF Part List -> Excel. 번호 검도나 외부 DB/API를 실행하지 않는다."""
from __future__ import annotations

import argparse
import os
import re
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from coordio import load_coordinates
from partlist import PartListNotFound, find_part_list, vector_segments, _merge

COLUMNS = ("TYPE", "SPECIFICATION", "MAKER")
EXCEL_COLUMNS = (*COLUMNS, "PDF_COUNT")
ALIASES = {
    "TYPE": {"type"},
    "SPECIFICATION": {"specification", "spec"},
    "MAKER": {"maker", "manufacturer", "mfr"},
}


def label(text):
    return re.sub(r"[^a-z]", "", unicodedata.normalize("NFKC", text).lower())


def reference_rect(page, reference):
    """기존 좌표를 실제 PDF 용지 크기에 맞춘다."""
    bounds = (page.rect * page.derotation_matrix).normalize()
    w, h = bounds.width, bounds.height
    sw, sh = reference["page_size"]
    if abs(w - sw) < 1 and abs(h - sh) < 1:
        return pymupdf.Rect(reference["rect"])
    x0, y0, x1, y1 = reference["norm"]
    return pymupdf.Rect(x0 * w, y0 * h, x1 * w, y1 * h)


def named_headers(page, words):
    """기준 위치가 바뀐 도면: 세 제목이 같은 줄에 있는 벡터 표를 찾는다."""
    groups = {
        key: [w for w in words if label(w[4]) in ALIASES[key]]
        for key in COLUMNS
    }
    if not all(groups.values()):
        return
    horizontal, _ = vector_segments(page)
    lines = _merge(horizontal)

    def cy(w):
        return (w[1] + w[3]) / 2

    for t in groups["TYPE"]:
        tol = max(2.5, (t[3] - t[1]) * 0.65)
        specs = [s for s in groups["SPECIFICATION"]
                 if s[0] > t[0] and abs(cy(s) - cy(t)) <= tol]
        for s in specs:
            makers = [m for m in groups["MAKER"]
                      if m[0] > s[0] and abs(cy(m) - cy(t)) <= tol]
            for m in makers:
                left, right = t[0], m[2]
                center = (cy(t) + cy(s) + cy(m)) / 3
                limit = max(18.0, 2.5 * (t[3] - t[1]))
                covering = [(y, a, b) for y, intervals in lines
                            if abs(y - center) <= limit
                            for a, b in intervals if a <= left + 1 and b >= right - 1]
                above = [item for item in covering if item[0] < center]
                below = [item for item in covering if item[0] > center]
                if above and below:
                    top = max(above, key=lambda item: item[0])
                    bottom = min(below, key=lambda item: item[0])
                    x0, x1 = max(top[1], bottom[1]), min(top[2], bottom[2])
                    if x1 > x0:
                        yield pymupdf.Rect(x0, top[0], x1, bottom[0])


def table_rows(table):
    """열 위치가 아니라 실제 헤더 이름을 기준으로 세 칸만 읽는다."""
    keys = []
    for column in COLUMNS:
        matches = [h for h in table.header if label(h) in ALIASES[column]]
        if len(matches) != 1:
            raise PartListNotFound(f"{column} 제목을 하나로 특정할 수 없습니다: {table.header}")
        keys.append(matches[0])
    rows = []
    for row in table.rows:
        values = tuple(str(row.get(key, "")).strip() for key in keys)
        if any(values):
            rows.append(values)
    if not rows:
        raise PartListNotFound("Part List에 읽을 수 있는 품목이 없습니다.")
    return rows


def make_part_list_reference(page, rect, source=""):
    """좌표 수집기의 coordinates.py 형식과 호환되는 Part List 제목 줄 좌표."""
    rect = pymupdf.Rect(rect).normalize()
    bounds = (page.rect * page.derotation_matrix).normalize()
    if rect.is_empty or rect.width < 5 or rect.height < 2 or not bounds.contains(rect):
        raise ValueError("PDF 안에서 Part List 제목 줄 전체를 사각형으로 지정하세요.")
    w, h = bounds.width, bounds.height
    return {
        "type": "rect", "page": page.number + 1,
        "rect": tuple(rect),
        "norm": (rect.x0 / w, rect.y0 / h, rect.x1 / w, rect.y1 / h),
        "page_size": (w, h), "page_rotation": page.rotation,
        "source": Path(source).name, "memo": "Part List 제목 줄 (TYPE / SPECIFICATION / MAKER)",
    }


def detect_table(page, reference, *, allow_auto=True):
    """배치 추출과 좌표 미리보기가 동일한 검출/헤더 검증 함수를 사용한다."""
    words = page.get_text("words")
    if not words:
        raise PartListNotFound("텍스트가 없습니다. 이미지/스캔 PDF는 OCR이 필요합니다.")
    fixed = reference_rect(page, reference)
    errors = []

    def attempt(candidate, raster):
        table = find_part_list(page, candidate, allow_raster=raster)
        rows = table_rows(table)
        return table, rows

    try:
        return attempt(fixed, False)
    except PartListNotFound as exc:
        errors.append(str(exc))
    if allow_auto:
        for candidate in named_headers(page, words):
            if all(abs(a - b) < 0.5 for a, b in zip(candidate, fixed)):
                continue
            try:
                return attempt(candidate, False)
            except PartListNotFound as exc:
                errors.append(str(exc))
    try:
        return attempt(fixed, True)
    except PartListNotFound as exc:
        errors.append(str(exc))
    raise PartListNotFound(errors[-1])


def extract_page(page, reference):
    return detect_table(page, reference)[1]


def pdf_paths(inputs):
    """개별 PDF 및 폴더(하위 폴더 포함)를 한 목록으로 합친다."""
    paths = {}
    for item in inputs:
        path = Path(item).expanduser()
        if path.is_dir():
            found = sorted((p for p in path.rglob("*") if p.is_file()
                            and p.suffix.lower() == ".pdf"), key=lambda p: str(p).casefold())
        elif path.suffix.lower() == ".pdf":
            found = [path]
        else:
            raise ValueError(f"PDF 파일 또는 폴더가 아닙니다: {path}")
        for p in found:
            resolved = p.resolve()
            paths.setdefault(os.path.normcase(str(resolved)), resolved)
    return list(paths.values())


@dataclass
class BatchResult:
    files: int
    rows: list[tuple[str, str, str]] = field(default_factory=list)
    issues: list[tuple[str, int | None, str]] = field(default_factory=list)
    successful_files: int = 0
    duplicates: int = 0
    pdf_counts: dict[tuple[str, str, str], int] = field(default_factory=dict)


def collect(inputs, *, deduplicate=True, progress=None, reference=None):
    paths = pdf_paths(inputs)
    if not paths:
        raise ValueError("선택된 PDF가 없습니다.")
    if reference is None:
        reference = load_coordinates().get("part list")
    if not reference:
        raise ValueError("coordinates.py에서 'part list' 기준 좌표를 찾을 수 없습니다.")
    result = BatchResult(files=len(paths))
    seen = set()
    for index, path in enumerate(paths, 1):
        if progress:
            progress(index, len(paths), str(path))
        success = False
        file_rows = set()  # 같은 PDF의 여러 행/페이지는 한 번만 집계한다.
        try:
            with pymupdf.open(str(path)) as doc:
                if doc.needs_pass:
                    raise ValueError("암호가 설정된 PDF입니다.")
                if not doc.page_count:
                    raise ValueError("빈 PDF입니다.")
                for page_number in range(doc.page_count):
                    try:
                        rows = extract_page(doc[page_number], reference)
                    except Exception as exc:
                        result.issues.append((str(path), page_number + 1, str(exc)))
                        continue
                    success = True
                    for row in rows:
                        file_rows.add(row)
                        if deduplicate and row in seen:
                            result.duplicates += 1
                            continue
                        if deduplicate:
                            seen.add(row)
                        result.rows.append(row)
        except Exception as exc:
            result.issues.append((str(path), None, str(exc)))
        for row in file_rows:
            result.pdf_counts[row] = result.pdf_counts.get(row, 0) + 1
        if success:
            result.successful_files += 1
    if deduplicate:
        # 등장한 PDF가 많은 품목부터. 동률은 최초 발견 순서를 유지한다.
        result.rows.sort(key=lambda row: -result.pdf_counts[row])
    return result


def write_text(cell, value):
    # 품번 앞자리 0을 유지하고 '='로 시작하는 도면 텍스트도 수식으로 실행하지 않는다.
    cell.value = str(value)
    cell.data_type = "s"
    cell.number_format = "@"


def setup_sheet(sheet, headers, widths):
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="24476B")
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A2"


def save_excel(result, output):
    output = Path(output)
    if output.suffix.lower() != ".xlsx":
        raise ValueError("저장 파일의 확장자는 .xlsx여야 합니다.")
    if len(result.rows) > 1_048_575 or len(result.issues) > 1_048_575:
        raise ValueError("Excel의 최대 행 수를 초과했습니다. PDF를 나누어 실행하세요.")
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "PART_LIST"
    setup_sheet(sheet, EXCEL_COLUMNS, (28, 70, 35, 16))
    for index, row in enumerate(result.rows, 2):
        for col, value in enumerate(row, 1):
            write_text(sheet.cell(index, col), value)
        sheet.cell(index, 4, result.pdf_counts[row]).number_format = "0"
    sheet.auto_filter.ref = sheet.dimensions

    if result.issues:
        failed = workbook.create_sheet("ERRORS")
        setup_sheet(failed, ("PDF", "PAGE", "REASON"), (75, 12, 100))
        for index, (filename, page, reason) in enumerate(result.issues, 2):
            write_text(failed.cell(index, 1), filename)
            if page is not None:
                failed.cell(index, 2, page)
            write_text(failed.cell(index, 3), reason[:32767])
        failed.auto_filter.ref = failed.dimensions

    # 완전히 저장한 뒤 교체: 도중에 실패해도 기존 Excel을 훼손하지 않는다.
    fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=output.parent)
    os.close(fd)
    try:
        workbook.save(temporary)
        os.replace(temporary, output)
    finally:
        workbook.close()
        if os.path.exists(temporary):
            os.unlink(temporary)
    return output


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="*", help="PDF 또는 폴더")
    parser.add_argument("-o", "--output", help="결과 .xlsx 경로")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--deduplicate", dest="deduplicate", action="store_true", help="같은 품목을 한 줄로 통합 (기본)")
    mode.add_argument("--keep-duplicates", dest="deduplicate", action="store_false", help="모든 원본 행 유지")
    parser.set_defaults(deduplicate=True)
    args = parser.parse_args(argv)
    if not args.output:
        from parts_collect_app import launch
        launch(args.inputs, args.deduplicate)
        return 0
    if not args.inputs:
        parser.error("PDF 파일 또는 폴더를 지정하세요.")
    try:
        result = collect(args.inputs, deduplicate=args.deduplicate,
                         progress=lambda i, n, p: print(f"[{i}/{n}] {p}"))
        output = save_excel(result, args.output)
    except Exception as exc:
        parser.exit(2, f"오류: {exc}\n")
    print(f"{output}: {len(result.rows)}행, PDF 성공 {result.successful_files}/{result.files}, "
          f"중복 제거 {result.duplicates}행, 오류 {len(result.issues)}건")
    return 1 if result.issues else 0


if __name__ == "__main__":
    raise SystemExit(main())
