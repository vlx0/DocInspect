"""Окно локальной проверки документов перед отправкой."""

import os
import sys
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from queue import Empty, Queue
from threading import Thread
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from inspector import Finding, inspect_docx


@dataclass
class Result:
    path: Path
    findings: list[Finding]
    error: str = ""

    @property
    def status(self):
        if self.error:
            return "Ошибка проверки"
        if self.findings:
            return "Есть находки"
        return "Без находок"


def run_batch(paths, events):
    for path in paths:
        events.put(("start", path))
        try:
            result = Result(path, inspect_docx(path))
        except (OSError, ValueError) as exc:
            result = Result(path, [], str(exc) or type(exc).__name__)
        except Exception as exc:
            # Неожиданная ошибка одного документа не прерывает всю партию.
            result = Result(path, [], f"Ошибка обработки ({type(exc).__name__}): {exc}")
        events.put(("result", result))
    events.put(("done", None))


class Window:
    def __init__(self, root):
        self.root = root
        root.title("DocInspect — проверка DOCX перед отправкой")
        root.geometry("880x650")
        root.minsize(650, 450)

        self.paths = {}
        self.results = {}
        self.events = Queue()
        self.running = False
        self.completed = 0
        self.total = 0

        main = ttk.Frame(root, padding=16)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)
        main.rowconfigure(4, weight=2)

        toolbar = ttk.Frame(main)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        self.add_button = ttk.Button(toolbar, text="Добавить DOCX…", command=self.choose)
        self.add_button.pack(side="left")
        self.retry = ttk.Button(toolbar, text="Проверить ещё раз", command=self.recheck, state="disabled")
        self.retry.pack(side="left", padx=6)
        self.folder = ttk.Button(toolbar, text="Открыть папку", command=self.open_folder, state="disabled")
        self.folder.pack(side="left")

        self.summary = tk.StringVar(value="Выберите один или несколько файлов для проверки.")
        ttk.Label(main, textvariable=self.summary).grid(row=1, column=0, sticky="w", pady=(0, 6))
        pane = ttk.Frame(main)
        pane.grid(row=2, column=0, sticky="nsew")
        pane.rowconfigure(0, weight=1)
        pane.columnconfigure(0, weight=1)
        self.files = ttk.Treeview(pane, show="headings", columns=("name", "status"), height=6, selectmode="browse")
        self.files.heading("name", text="Файл", anchor="w")
        self.files.heading("status", text="Результат", anchor="w")
        self.files.column("name", width=350, minwidth=150)
        self.files.column("status", width=180, minwidth=145, stretch=False)
        self.files.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(pane, orient="vertical", command=self.files.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.files.configure(yscrollcommand=scrollbar.set)
        self.files.bind("<<TreeviewSelect>>", lambda _: self.show_selection())

        ttk.Label(main, text="Подробности проверки").grid(row=3, column=0, sticky="w", pady=(12, 5))
        self.detail = ScrolledText(main, wrap="word", font="TkDefaultFont", padx=10, pady=8, height=8, state="disabled")
        self.detail.grid(row=4, column=0, sticky="nsew")
        self.detail.tag_configure("title", font="TkHeadingFont", spacing1=6)
        self.detail.tag_configure("part", foreground="#475569", spacing3=5)
        self.show_selection()

    def choose(self):
        paths = filedialog.askopenfilenames(parent=self.root, title="Выберите документы для проверки",
                                           filetypes=[("Документы Word", "*.docx")])
        if paths:
            self.start([Path(p) for p in paths])

    def recheck(self):
        self.start(list(self.paths.values()))

    def start(self, paths):
        if self.running or not paths:
            return
        ids = {path: item for item, path in self.paths.items()}
        batch = list(dict.fromkeys(Path(path).absolute() for path in paths))
        for path in batch:
            item = ids.get(path)
            if item is None:
                item = self.files.insert("", "end", values=(path.name, "В очереди"))
                self.paths[item] = path
                ids[path] = item
            else:
                self.files.set(item, "status", "В очереди")
            self.results.pop(path, None)
        self.item_ids = ids
        self.total = len(batch)
        self.completed = 0
        self.running = True
        self.add_button.configure(state="disabled")
        self.retry.configure(state="disabled")
        first = ids[batch[0]]
        self.files.selection_set(first)
        self.files.see(first)
        self.summary.set(f"Проверено 0 из {self.total}")
        self.show_selection()
        Thread(target=run_batch, args=(batch, self.events), daemon=True).start()
        self.root.after(30, self.poll)

    def poll(self):
        # Ограничиваем пачку событий, чтобы длинный список не задерживал перерисовку.
        for _ in range(60):
            try:
                kind, value = self.events.get_nowait()
            except Empty:
                break
            if kind == "done":
                self.running = False
                self.add_button.configure(state="normal")
                self.retry.configure(state="normal")
                errors = sum(bool(r.error) for r in self.results.values())
                flagged = sum(bool(r.findings) for r in self.results.values())
                self.summary.set(f"Всего в списке: {len(self.results)}. С находками: {flagged}. Ошибок: {errors}.")
                break
            if kind == "start":
                path = value
                self.files.set(self.item_ids[path], "status", "Проверяется")
            else:
                path = value.path
                self.results[path] = value
                self.files.set(self.item_ids[path], "status", value.status)
                self.completed += 1
                self.summary.set(f"Проверено {self.completed} из {self.total}")
            if self.files.selection() == (self.item_ids[path],):
                self.show_selection()
        if self.running:
            self.root.after(45, self.poll)

    def show_selection(self):
        self.detail.configure(state="normal")
        self.detail.delete("1.0", "end")
        selected = self.files.selection()
        self.folder.configure(state="normal" if selected and os.name == "nt" else "disabled")
        if not selected:
            self.detail.insert("end", "Здесь появятся найденные сведения и места, где они хранятся в DOCX.")
        else:
            item = selected[0]
            path = self.paths[item]
            self.detail.insert("end", f"{path}\n\n", "part")
            result = self.results.get(path)
            if result is None:
                self.detail.insert("end", self.files.set(item, "status"))
            elif result.error:
                self.detail.insert("end", f"Не удалось завершить проверку.\n{result.error}\n\n")
                self.detail.insert("end", "Проверьте доступ к файлу и формат DOCX. Затем нажмите «Проверить ещё раз».")
            elif not result.findings:
                self.detail.insert("end", "Проверяемые признаки не обнаружены. Перед отправкой отдельно просмотрите текст и изображения.")
            else:
                self.detail.insert("end", "Просмотрите находки перед отправкой. В Word можно проверить копию через «Файл → Сведения → Поиск проблем → Инспектор документов».\n")
                for finding in result.findings:
                    self.detail.insert("end", f"\n{finding.category}\n", "title")
                    self.detail.insert("end", f"{finding.detail}\n")
                    self.detail.insert("end", f"{finding.part}\n", "part")
        self.detail.configure(state="disabled")

    def open_folder(self):
        selected = self.files.selection()
        if selected and os.name == "nt":
            try:
                os.startfile(str(self.paths[selected[0]].parent))
            except OSError as exc:
                messagebox.showerror("Не удалось открыть папку", str(exc), parent=self.root)


def main():
    root = tk.Tk()
    app = Window(root)
    if len(sys.argv) > 1:
        root.after_idle(app.start, [Path(arg) for arg in sys.argv[1:]])
    root.mainloop()
