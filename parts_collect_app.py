"""여러 PDF 선택 / 폴더 선택 / Excel 저장용 화면."""
import queue
from pathlib import Path
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from parts_collect import collect, pdf_paths, save_excel


def select_many_pdfs(parent, folder):
    """운영체제 다중 파일 선택 대화상자의 반환 길이 제한을 피한다."""
    paths = sorted((p for p in Path(folder).iterdir()
                    if p.is_file() and p.suffix.lower() == ".pdf"),
                   key=lambda p: p.name.casefold())
    if not paths:
        messagebox.showinfo("PDF 없음", "이 폴더에 PDF가 없습니다. 하위 폴더까지 추가하려면 폴더 추가를 사용하세요.", parent=parent)
        return []
    dialog = tk.Toplevel(parent)
    dialog.title("PDF 대량 선택 - 개수 제한 없음")
    dialog.geometry("760x500")
    dialog.transient(parent)
    frame = ttk.Frame(dialog, padding=12)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text=str(folder), wraplength=720).pack(anchor="w")
    ttk.Label(frame, text=f"총 {len(paths)}개 PDF · Ctrl/Shift로 선택하거나 전체 선택을 누르세요.").pack(anchor="w", pady=(4, 8))
    area = ttk.Frame(frame)
    area.pack(fill="both", expand=True)
    listing = tk.Listbox(area, selectmode="extended", exportselection=False)
    listing.pack(side="left", fill="both", expand=True)
    scroll = ttk.Scrollbar(area, command=listing.yview)
    scroll.pack(side="right", fill="y")
    listing.configure(yscrollcommand=scroll.set)
    for start in range(0, len(paths), 500):
        listing.insert(tk.END, *(p.name for p in paths[start:start + 500]))
    chosen = []
    buttons = ttk.Frame(frame)
    buttons.pack(fill="x", pady=(10, 0))
    count = tk.StringVar(value="선택 0개")

    def refresh_count(event=None):
        count.set(f"선택 {len(listing.curselection())}개 / {len(paths)}개")

    def select_all(event=None):
        listing.selection_set(0, tk.END)
        refresh_count()
        return "break"

    def accept():
        chosen.extend(paths[i] for i in listing.curselection())
        if not chosen:
            messagebox.showwarning("선택 없음", "추가할 PDF를 선택하세요.", parent=dialog)
            return
        dialog.destroy()

    listing.bind("<<ListboxSelect>>", refresh_count)
    listing.bind("<Control-a>", select_all)
    ttk.Button(buttons, text="전체 선택", command=select_all).pack(side="left")
    ttk.Label(buttons, textvariable=count).pack(side="left", padx=10)
    ttk.Button(buttons, text="취소", command=dialog.destroy).pack(side="right")
    ttk.Button(buttons, text="선택 PDF 추가", command=accept).pack(side="right", padx=6)
    dialog.grab_set()
    listing.focus_set()
    parent.wait_window(dialog)
    return chosen

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None


class CollectorApp:
    def __init__(self, root, initial=(), deduplicate=True):
        self.root = root
        self.paths = []
        self.events = queue.Queue()
        self.busy = False
        root.title("Parts Collector - PDF 부품 DB 수집")
        root.geometry("790x510")
        root.minsize(560, 350)

        panel = ttk.Frame(root, padding=14)
        panel.pack(fill="both", expand=True)
        ttk.Label(panel, text="PDF Part List → Excel", font=("", 16, "bold")).pack(anchor="w")
        ttk.Label(panel, text="TYPE / SPECIFICATION / MAKER 및 등장 PDF 개수를 수집합니다.").pack(anchor="w", pady=(2, 12))

        bar = ttk.Frame(panel)
        bar.pack(fill="x")
        self.buttons = []
        for text, command in [
            ("PDF 대량 선택", self.choose_files),
            ("폴더 전체 추가", self.choose_folder),
            ("선택 삭제", self.remove_selected),
            ("전체 삭제", self.clear),
        ]:
            button = ttk.Button(bar, text=text, command=command)
            button.pack(side="left", padx=(0, 6))
            self.buttons.append(button)

        area = ttk.Frame(panel)
        area.pack(fill="both", expand=True, pady=10)
        self.listbox = tk.Listbox(area, selectmode="extended", exportselection=False)
        self.listbox.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(area, command=self.listbox.yview)
        scroll.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=scroll.set)
        if DND_FILES:
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind("<<Drop>>", self.on_drop)
        self.count = tk.StringVar(value="PDF 0개")
        ttk.Label(panel, textvariable=self.count).pack(anchor="w")
        setup = ttk.Button(panel, text="Part List 좌표 설정 / 미리보기", command=self.setup_reference)
        setup.pack(anchor="w", pady=(6, 2))
        self.buttons.append(setup)
        self.reference_status = tk.StringVar()
        ttk.Label(panel, textvariable=self.reference_status, wraplength=720).pack(anchor="w")
        self.refresh_reference()
        self.dedup = tk.BooleanVar(value=deduplicate)
        self.check = ttk.Checkbutton(panel, text="같은 품목은 한 줄로 통합하고 PDF_COUNT 내림차순으로 정렬 (권장)",
                                     variable=self.dedup)
        self.check.pack(anchor="w", pady=8)
        self.progress = ttk.Progressbar(panel, mode="determinate")
        self.progress.pack(fill="x")
        self.status = tk.StringVar(value="PDF 대량 선택 또는 폴더 전체 추가(하위 폴더 포함)를 사용하세요. 개수 제한 없음.")
        ttk.Label(panel, textvariable=self.status, wraplength=720).pack(anchor="w", pady=5)
        self.save = ttk.Button(panel, text="Part List 추출 및 Excel 저장", command=self.start)
        self.save.pack(anchor="e")
        self.add(initial)

    def refresh_reference(self):
        from coordio import COORD_FILE, load_coordinates
        try:
            reference = load_coordinates().get("part list")
            if reference:
                origin = "사용자 설정" if Path(COORD_FILE).exists() else "내장 기본 좌표"
                self.reference_status.set(f"{origin}: {reference.get('source', 'Part List')} / {reference.get('page', 1)}쪽")
            else:
                self.reference_status.set("Part List 기준 좌표 없음 — 대표 PDF로 설정하세요.")
        except Exception as exc:
            self.reference_status.set(f"좌표 읽기 실패: {exc}")

    def setup_reference(self):
        from parts_reference_app import ReferenceWindow
        selected = self.listbox.curselection()
        path = self.paths[selected[0]] if selected else (self.paths[0] if self.paths else None)
        window = ReferenceWindow(self.root, path, on_saved=self.refresh_reference)
        self.root.wait_window(window)

    def add(self, inputs):
        if self.busy:
            return
        try:
            self.paths = pdf_paths([*self.paths, *inputs])
        except Exception as exc:
            messagebox.showerror("PDF 추가 실패", str(exc), parent=self.root)
            return
        self.refresh()

    def refresh(self):
        self.listbox.delete(0, tk.END)
        for start in range(0, len(self.paths), 500):
            self.listbox.insert(tk.END, *(str(p) for p in self.paths[start:start + 500]))
        self.count.set(f"PDF {len(self.paths)}개")

    def choose_files(self):
        folder = filedialog.askdirectory(parent=self.root, title="PDF가 있는 폴더 선택")
        if folder:
            try:
                self.add(select_many_pdfs(self.root, folder))
            except OSError as exc:
                messagebox.showerror("폴더 읽기 실패", str(exc), parent=self.root)

    def choose_folder(self):
        path = filedialog.askdirectory(parent=self.root)
        if path:
            self.add([path])

    def on_drop(self, event):
        self.add(self.root.tk.splitlist(event.data))

    def remove_selected(self):
        for index in reversed(self.listbox.curselection()):
            del self.paths[index]
        self.refresh()

    def clear(self):
        self.paths.clear()
        self.refresh()

    def set_busy(self, busy):
        self.busy = busy
        for widget in self.buttons + [self.check, self.save]:
            widget.configure(state="disabled" if busy else "normal")

    def start(self):
        if not self.paths:
            messagebox.showwarning("PDF 없음", "PDF 파일 또는 폴더를 먼저 추가하세요.", parent=self.root)
            return
        output = filedialog.asksaveasfilename(parent=self.root, initialfile="part_list.xlsx",
                                              defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not output:
            return
        inputs, dedup = list(self.paths), self.dedup.get()
        self.progress.configure(maximum=len(inputs), value=0)
        self.status.set("추출을 시작합니다.")
        self.set_busy(True)

        def work():
            try:
                result = collect(inputs, deduplicate=dedup,
                                 progress=lambda i, n, p: self.events.put(("progress", i, n, p)))
                save_excel(result, output)
                self.events.put(("done", result, output))
            except Exception as exc:
                self.events.put(("error", str(exc)))

        threading.Thread(target=work, daemon=True).start()
        self.root.after(100, self.poll)

    def poll(self):
        try:
            while True:
                event = self.events.get_nowait()
                if event[0] == "progress":
                    _, index, total, path = event
                    self.progress.configure(value=index - 1)
                    self.status.set(f"[{index}/{total}] {path}")
                elif event[0] == "done":
                    _, result, output = event
                    self.set_busy(False)
                    self.progress.configure(value=result.files)
                    summary = (f"PDF 성공 {result.successful_files}/{result.files}개 · "
                               f"저장 {len(result.rows)}행 · 중복 제거 {result.duplicates}행 · "
                               f"오류 {len(result.issues)}건")
                    self.status.set(summary)
                    msg = summary + "\n\n" + output
                    if result.issues:
                        messagebox.showwarning("저장 완료 / 확인 필요", msg + "\nERRORS 시트를 확인하세요.",
                                               parent=self.root)
                    else:
                        messagebox.showinfo("저장 완료", msg, parent=self.root)
                    return
                else:
                    self.set_busy(False)
                    self.status.set("저장 실패")
                    messagebox.showerror("오류", event[1], parent=self.root)
                    return
        except queue.Empty:
            pass
        self.root.after(100, self.poll)


def launch(initial=(), deduplicate=True):
    global DND_FILES
    try:
        root = TkinterDnD.Tk() if TkinterDnD else tk.Tk()
    except tk.TclError:
        DND_FILES = None
        root = tk.Tk()
    CollectorApp(root, initial, deduplicate)
    root.mainloop()


if __name__ == "__main__":
    launch()
