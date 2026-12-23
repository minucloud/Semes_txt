"""대표 PDF의 Part List 좌표 설정 및 실제 추출 결과 미리보기."""
from dataclasses import dataclass
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pymupdf

from coordio import COORD_FILE, load_coordinates, save_coordinates
from parts_collect import COLUMNS, detect_table, make_part_list_reference, reference_rect
from pdf_viewer import PdfViewer


@dataclass
class Overlay:
    page: int
    rect: pymupdf.Rect
    color: str
    width: int = 1
    label: str = ""


class ReferenceWindow(tk.Toplevel):
    """기존 PDF 뷰어와 표 검출 코드를 사용하며, 명시적으로 저장할 때만 좌표를 변경한다."""
    def __init__(self, parent, path=None, on_saved=None):
        super().__init__(parent)
        self.title("Part List 기준 좌표 설정 및 미리보기")
        self.geometry("1260x780")
        self.minsize(760, 500)
        self.transient(parent)
        self.on_saved = on_saved
        self.doc = None
        self.path = None
        self.pending = None
        self.table = None
        self.drag = None
        self.drag_id = None
        self.preview_page = None
        self.coords = {}
        try:
            self.coords = load_coordinates()
        except Exception as exc:
            messagebox.showwarning("좌표 읽기 실패", str(exc), parent=self)
        self.reference = self.coords.get("part list")
        self.protocol("WM_DELETE_WINDOW", self.close)

        bar = ttk.Frame(self, padding=6)
        bar.pack(fill="x")
        for name, command in (
            ("대표 PDF 열기", self.ask_open),
            ("◀", lambda: self.goto(-1)),
            ("▶", lambda: self.goto(1)),
            ("－", lambda: self.viewer.set_zoom(self.viewer.zoom / 1.25)),
            ("＋", lambda: self.viewer.set_zoom(self.viewer.zoom * 1.25)),
            ("화면 맞춤", lambda: self.viewer.fit_page()),
            ("현재 좌표 검사", lambda: self.preview(False)),
            ("자동 검출", lambda: self.preview(True)),
        ):
            ttk.Button(bar, text=name, command=command).pack(side="left", padx=2)
        self.page_text = tk.StringVar(value="- / -")
        ttk.Label(bar, textvariable=self.page_text).pack(side="left", padx=8)
        self.save_btn = ttk.Button(bar, text="기준 좌표 저장", command=self.save, state="disabled")
        self.save_btn.pack(side="right")
        ttk.Label(self, padding=(8, 3),
                  text="Part List의 맨 아래 제목 줄(No. / Type / Specification / Maker / Q'ty / Remark) 전체를 드래그하세요.").pack(anchor="w")
        ttk.Label(self, padding=(8, 3),
                  text="초록: 제목 줄  |  빨강: 표 전체  |  파랑: 행·열 경계  |  회색 점선: 지정 좌표  |  우측: 실제 추출값").pack(anchor="w")
        split = ttk.PanedWindow(self, orient="horizontal")
        split.pack(fill="both", expand=True, padx=6, pady=5)
        self.viewer = PdfViewer(split, on_page_change=self.page_changed)
        self.viewer.canvas.configure(cursor="crosshair")
        split.add(self.viewer, weight=3)
        side = ttk.Frame(split, padding=5)
        split.add(side, weight=2)
        ttk.Label(side, text="실제 추출 결과", font=("", 11, "bold")).pack(anchor="w", pady=(0, 5))
        table_box = ttk.Frame(side)
        table_box.pack(fill="both", expand=True)
        self.grid = ttk.Treeview(table_box, columns=COLUMNS, show="headings", selectmode="browse")
        for name, width in zip(COLUMNS, (115, 235, 115)):
            self.grid.heading(name, text=name)
            self.grid.column(name, width=width, minwidth=65)
        scroll_y = ttk.Scrollbar(table_box, command=self.grid.yview)
        scroll_x = ttk.Scrollbar(table_box, orient="horizontal", command=self.grid.xview)
        self.grid.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.grid.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        table_box.rowconfigure(0, weight=1)
        table_box.columnconfigure(0, weight=1)
        self.status = tk.StringVar(value="대표 PDF를 열어주세요.")
        ttk.Label(side, textvariable=self.status, wraplength=460, justify="left").pack(anchor="w", pady=8)
        ttk.Label(side, text=f"저장 위치: {COORD_FILE}", wraplength=460).pack(anchor="w")
        self.viewer.canvas.bind("<ButtonPress-1>", self.press)
        self.viewer.canvas.bind("<B1-Motion>", self.motion)
        self.viewer.canvas.bind("<ButtonRelease-1>", self.release)
        self.grid.bind("<<TreeviewSelect>>", self.highlight_row)
        if path:
            self.open(path)
        self.grab_set()

    def ask_open(self):
        path = filedialog.askopenfilename(parent=self, title="대표 PDF 선택",
                                          filetypes=[("PDF", "*.pdf *.PDF")])
        if path:
            self.open(path)

    def open(self, path):
        doc = None
        try:
            doc = pymupdf.open(str(path))
            if doc.needs_pass or not doc.page_count:
                raise ValueError("암호가 설정되어 있거나 페이지가 없는 PDF입니다.")
        except Exception as exc:
            if doc is not None:
                doc.close()
            messagebox.showerror("PDF 열기 실패", str(exc), parent=self)
            return
        old = self.doc
        self.doc, self.path = doc, str(path)
        self.viewer.set_document(doc)
        if old is not None:
            old.close()
        if self.reference:
            self.viewer.page_index = max(0, min(doc.page_count - 1, self.reference.get("page", 1) - 1))
        self.viewer.fit_page()
        self.preview(False)

    def goto(self, offset):
        if self.doc is None:
            return
        previous = self.viewer.page_index
        self.viewer.goto_page(previous + offset)
        if previous != self.viewer.page_index:
            self.preview(False)

    def page_changed(self, index, count, zoom):
        self.page_text.set(f"{index + 1} / {count}  ·  {zoom:.0%}")

    def clear_preview(self):
        self.pending = self.table = self.preview_page = None
        self.row_rects = {}
        self.save_btn.configure(state="disabled")
        for item in self.grid.get_children():
            self.grid.delete(item)
        self.viewer.set_highlights([], scroll=False)
        self.viewer.set_overlays([], [])

    def preview(self, auto=False, reference=None):
        if self.doc is None:
            return
        self.clear_preview()
        ref = reference or self.reference
        if not ref:
            self.status.set("기준 좌표가 없습니다. 제목 줄을 드래그하세요.")
            return
        page = self.viewer.page
        try:
            rect = reference_rect(page, ref)
            self.viewer.set_overlays(references=[Overlay(page.number, rect, "#777777", 2)])
            table, rows = detect_table(page, ref, allow_auto=auto)
            # 저장할 실제 제목 줄 좌표 자체로도 검출되는지 다시 확인한다.
            pending = make_part_list_reference(page, table.header_rect, self.path)
            table, rows = detect_table(page, pending, allow_auto=False)
        except Exception as exc:
            self.status.set(f"검출 실패: {exc}\n제목 줄 전체를 다시 드래그하거나 자동 검출을 눌러보세요.")
            return

        self.pending = pending
        self.table = table
        self.preview_page = page.number
        overlays = []
        for y in table.row_ys:
            overlays.append(Overlay(page.number, pymupdf.Rect(table.rect.x0, y, table.rect.x1, y), "#1971c2"))
        for x in table.col_xs:
            overlays.append(Overlay(page.number, pymupdf.Rect(x, table.rect.y0, x, table.rect.y1), "#1971c2"))
        overlays.extend([Overlay(page.number, table.rect, "#e03131", 2),
                         Overlay(page.number, table.header_rect, "#2f9e44", 2)])
        self.viewer.set_overlays(overlays)
        self.viewer.scroll_to(table.rect)

        # 빈 행은 추출 결과에서 제외된다. 표시 행도 동일한 조건을 사용한다.
        from parts_collect import ALIASES, label
        keys = [next(h for h in table.header if label(h) in ALIASES[column]) for column in COLUMNS]
        for index, (row, rect) in enumerate(zip(table.rows, table.row_rects)):
            values = tuple(str(row.get(k, "")).strip() for k in keys)
            if any(values):
                iid = str(index)
                self.grid.insert("", tk.END, iid=iid, values=values)
                self.row_rects[iid] = rect
        self.save_btn.configure(state="normal")
        self.status.set(f"검출 성공: {len(rows)}개 품목 ({table.method})\n"
                        "색상 표시와 우측 추출값을 눈으로 확인한 뒤 기준 좌표 저장을 누르세요.")

    def event_point(self, event):
        c = self.viewer.canvas
        p = pymupdf.Point(c.canvasx(event.x) / self.viewer.zoom,
                          c.canvasy(event.y) / self.viewer.zoom)
        bounds = self.viewer.page.rect
        p.x = min(max(p.x, bounds.x0), bounds.x1)
        p.y = min(max(p.y, bounds.y0), bounds.y1)
        return p * self.viewer.page.derotation_matrix

    def press(self, event):
        if self.doc is None:
            return
        c = self.viewer.canvas
        self.drag = (self.event_point(event), c.canvasx(event.x), c.canvasy(event.y))
        self.drag_id = c.create_rectangle(self.drag[1], self.drag[2], self.drag[1], self.drag[2],
                                          outline="#f08c00", width=2, dash=(4, 2))

    def motion(self, event):
        if self.drag is None:
            return
        c = self.viewer.canvas
        c.coords(self.drag_id, self.drag[1], self.drag[2], c.canvasx(event.x), c.canvasy(event.y))

    def release(self, event):
        if self.drag is None:
            return
        start = self.drag[0]
        self.drag = None
        self.viewer.canvas.delete(self.drag_id)
        self.drag_id = None
        try:
            rect = pymupdf.Rect(start, self.event_point(event)).normalize()
            ref = make_part_list_reference(self.viewer.page, rect, self.path)
        except Exception as exc:
            self.status.set(str(exc))
            return
        self.preview(False, ref)

    def highlight_row(self, event=None):
        selection = self.grid.selection()
        if selection and selection[0] in getattr(self, "row_rects", {}):
            self.viewer.set_highlights([Overlay(self.preview_page, self.row_rects[selection[0]], "#f08c00", 2)])

    def save(self):
        if self.pending is None:
            return
        try:
            coords = load_coordinates()
            coords["part list"] = self.pending
            save_coordinates(coords)
        except Exception as exc:
            messagebox.showerror("좌표 저장 실패", str(exc), parent=self)
            return
        self.reference = dict(self.pending)
        if self.on_saved:
            self.on_saved()
        self.status.set(f"저장 완료: {COORD_FILE}\n이 좌표가 이후 PDF 일괄 추출에 적용됩니다.")
        messagebox.showinfo("기준 좌표 저장 완료", f"{COORD_FILE}\n이제 창을 닫고 일괄 추출하세요.", parent=self)

    def close(self):
        self.viewer.doc = None
        if self.doc is not None:
            self.doc.close()
        self.destroy()
