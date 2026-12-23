"""여러 PDF 선택 / 폴더 선택 / Excel 저장용 화면."""
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from parts_collect import collect, pdf_paths, save_excel

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None


class CollectorApp:
    def __init__(self, root, initial=(), deduplicate=False):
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
        ttk.Label(panel, text="TYPE / SPECIFICATION / MAKER 세 항목만 수집합니다.").pack(anchor="w", pady=(2, 12))

        bar = ttk.Frame(panel)
        bar.pack(fill="x")
        self.buttons = []
        for text, command in [
            ("PDF 추가", self.choose_files),
            ("폴더 추가", self.choose_folder),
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
        self.dedup = tk.BooleanVar(value=deduplicate)
        self.check = ttk.Checkbutton(panel, text="TYPE / SPECIFICATION / MAKER가 모두 같은 행은 한 번만 저장",
                                     variable=self.dedup)
        self.check.pack(anchor="w", pady=8)
        self.progress = ttk.Progressbar(panel, mode="determinate")
        self.progress.pack(fill="x")
        self.status = tk.StringVar(value="PDF를 추가한 뒤 Excel 저장을 누르세요.")
        ttk.Label(panel, textvariable=self.status, wraplength=720).pack(anchor="w", pady=5)
        self.save = ttk.Button(panel, text="Part List 추출 및 Excel 저장", command=self.start)
        self.save.pack(anchor="e")
        self.add(initial)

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
        for path in self.paths:
            self.listbox.insert(tk.END, str(path))
        self.count.set(f"PDF {len(self.paths)}개")

    def choose_files(self):
        self.add(filedialog.askopenfilenames(parent=self.root, filetypes=[("PDF", "*.pdf *.PDF")]))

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


def launch(initial=(), deduplicate=False):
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
