"""Local, bilingual desktop interface for SheetKeyPilot (no network access)."""

from __future__ import annotations

import json
import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .core import validate_profile
from .io import list_sheets, load_table
from .workflow import load_profile as read_profile, run_reconciliation


TABLE_TYPES = [("Excel / CSV", "*.xlsx *.csv"), ("Excel", "*.xlsx"), ("CSV", "*.csv")]
DEFAULTS = {
    "date_formats": ["%Y-%m-%d", "%d.%m.%Y"],
    "shift_aliases": {"day": ["day", "день", "дневная"], "night": ["night", "ночь", "ночная"]},
    "actual_present": ["present", "worked", "выход", "работал"],
    "actual_no_show": ["no-show", "невыход", "не вышел"],
}
SUMMARY_LABELS = {
    "plan_rows": "Строк плана / Plan rows",
    "actual_rows": "Строк факта / Actual rows",
    "findings": "Результатов / Findings",
    "confirmed": "Подтверждено / Confirmed",
    "explicit_no_show": "Явный невыход / Explicit no-show",
    "missing_actual": "Факт отсутствует / Missing actual",
    "extra_actual": "Вне плана / Extra actual",
    "duplicate": "Дубли / Duplicates",
    "invalid": "Неверные данные / Invalid data",
    "unconfirmed": "Не подтверждено / Unconfirmed",
    "conflict": "Конфликт / Conflict",
}


class SheetKeyPilotApp:
    """Tkinter controller; widgets never edit a source spreadsheet."""

    def __init__(self, root: tk.Tk, profile=None, plan=None, actual=None):
        self.root = root
        root.title("SheetKeyPilot | Сверка план-факт / Plan vs actual")
        root.minsize(720, 490)
        root.geometry(f"{min(1040, root.winfo_screenwidth() - 40)}x{min(820, root.winfo_screenheight() - 80)}")
        self.tables = {}
        self.loaded_specs = {}
        self.explicit_sheet_required = set()
        self.rows = []
        self.inputs = {}
        self.output = tk.StringVar()
        self.busy = False
        self.results = queue.Queue()
        root.protocol("WM_DELETE_WINDOW", self.close)

        outer = ttk.Frame(root, padding=12)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="SheetKeyPilot", font=("TkDefaultFont", 18, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Локальная сверка таблиц • Offline spreadsheet reconciliation").pack(anchor="w", pady=(0, 8))
        toolbar = ttk.Frame(outer)
        toolbar.pack(fill="x", pady=(0, 8))
        ttk.Button(toolbar, text="Открыть профиль / Load profile", command=self.load_profile).pack(side="left", padx=(0, 6))
        ttk.Button(toolbar, text="Сохранить профиль / Save profile", command=self.save_profile).pack(side="left")

        # A scrollable form remains usable on small displays and as mappings grow.
        viewport = ttk.Frame(outer)
        viewport.pack(fill="both", expand=True)
        canvas = tk.Canvas(viewport, highlightthickness=0, borderwidth=0)
        scroll = ttk.Scrollbar(viewport, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.form = ttk.Frame(canvas, padding=(2, 0, 6, 8))
        canvas_window = canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.form.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(canvas_window, width=e.width))
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-int(e.delta / 120), "units"))
        canvas.bind("<Button-4>", lambda _e: canvas.yview_scroll(-1, "units"))
        canvas.bind("<Button-5>", lambda _e: canvas.yview_scroll(1, "units"))

        files = ttk.LabelFrame(self.form, text="1. Файлы и листы / Files and sheets", padding=8)
        files.pack(fill="x", pady=(0, 8))
        files.columnconfigure(1, weight=1)
        for i, (side, label) in enumerate((("plan", "План / Plan"), ("actual", "Факт / Actual"))):
            path, sheet, header, night = tk.StringVar(), tk.StringVar(), tk.StringVar(value="1"), tk.StringVar(value="start")
            n = i * 2
            ttk.Label(files, text=label).grid(row=n, column=0, sticky="w", padx=4, pady=4)
            ttk.Entry(files, textvariable=path).grid(row=n, column=1, columnspan=4, sticky="ew", padx=4, pady=4)
            ttk.Button(files, text="Выбрать / Browse", command=lambda s=side: self.choose_input(s)).grid(row=n, column=5, sticky="ew", padx=4)
            ttk.Label(files, text="Лист / Sheet").grid(row=n + 1, column=0, sticky="w", padx=4)
            box = ttk.Combobox(files, textvariable=sheet, state="readonly", width=20)
            box.grid(row=n + 1, column=1, sticky="ew", padx=4, pady=4)
            box.bind("<<ComboboxSelected>>", lambda _e, s=side: self.refresh(s))
            ttk.Label(files, text="Заголовок / Header row").grid(row=n + 1, column=2, sticky="w", padx=4)
            ttk.Spinbox(files, textvariable=header, from_=1, to=500, width=5).grid(row=n + 1, column=3, sticky="w")
            ttk.Button(files, text="Читать / Read", command=lambda s=side: self.refresh(s)).grid(row=n + 1, column=4, sticky="ew", padx=4)
            self.inputs[side] = {"path": path, "sheet": sheet, "header": header, "night": night, "box": box}
        ttk.Label(files, text="Если файл или строка заголовка изменены, нажмите «Читать». / Click Read after changing a file or header row.", wraplength=800).grid(row=4, column=0, columnspan=6, sticky="w", padx=4, pady=(4, 0))

        mapping = ttk.LabelFrame(self.form, text="2. Сопоставление / Column mapping", padding=8)
        mapping.pack(fill="x", pady=8)
        ttk.Label(mapping, text="Выберите ключи и соответствующие поля обеих таблиц. / Select the match keys and the corresponding columns in both tables.", wraplength=850).pack(anchor="w")
        self.mapping = ttk.Frame(mapping)
        self.mapping.pack(fill="x", pady=6)
        for col, title in enumerate(("Поле / Field", "Роль / Role", "Тип / Type", "План / Plan", "Факт / Actual", "")):
            ttk.Label(self.mapping, text=title).grid(row=0, column=col, sticky="w", padx=3)
        for col in (3, 4):
            self.mapping.columnconfigure(col, weight=1)
        actions = ttk.Frame(mapping)
        actions.pack(fill="x")
        ttk.Button(actions, text="+ Ключ / Key", command=lambda: self.add_row("key", self.unique_name("key"), "id")).pack(side="left", padx=(0, 5))
        ttk.Button(actions, text="+ Сравнить / Compare", command=lambda: self.add_row("compare", self.unique_name("field"), "id")).pack(side="left")
        self.status = tk.StringVar()
        self.status_field = "status"
        status_frame = ttk.Frame(mapping)
        status_frame.pack(fill="x", pady=(9, 0))
        ttk.Label(status_frame, text="Столбец статуса факта / Actual status column").pack(side="left", padx=(0, 8))
        self.status_box = ttk.Combobox(status_frame, textvariable=self.status, state="readonly", width=30)
        self.status_box.pack(side="left", fill="x", expand=True)

        rules = ttk.LabelFrame(self.form, text="3. Правила / Rules", padding=8)
        rules.pack(fill="x", pady=8)
        rules.columnconfigure(1, weight=1)
        self.rules = {}
        for i, (name, label, values) in enumerate((
            ("actual_present", "Выход / Present", DEFAULTS["actual_present"]),
            ("actual_no_show", "Невыход / No-show", DEFAULTS["actual_no_show"]),
            ("date_formats", "Форматы дат / Date formats", DEFAULTS["date_formats"]),
            ("day_aliases", "Дневная смена / Day aliases", DEFAULTS["shift_aliases"]["day"]),
            ("night_aliases", "Ночная смена / Night aliases", DEFAULTS["shift_aliases"]["night"]),
        )):
            variable = tk.StringVar(value=", ".join(values))
            self.rules[name] = variable
            ttk.Label(rules, text=label).grid(row=i, column=0, sticky="w", padx=4, pady=3)
            ttk.Entry(rules, textvariable=variable).grid(row=i, column=1, sticky="ew", padx=4, pady=3)
        for i, (side, label) in enumerate((("plan", "Дата ночной смены (план) / Plan night date"), ("actual", "Дата ночной смены (факт) / Actual night date")), 5):
            ttk.Label(rules, text=label).grid(row=i, column=0, sticky="w", padx=4, pady=3)
            ttk.Combobox(rules, state="readonly", values=("start", "end"), textvariable=self.inputs[side]["night"], width=12).grid(row=i, column=1, sticky="w", padx=4)
        ttk.Label(rules, text="Значения через запятую. start = дата начала / end = дата окончания ночной смены.\nComma-separated values. Missing data ≠ no-show.", wraplength=850).grid(row=7, column=0, columnspan=2, sticky="w", padx=4, pady=5)

        bottom = ttk.LabelFrame(outer, text="4. Отчёт / Report", padding=8)
        bottom.pack(fill="x", pady=(10, 0))
        bottom.columnconfigure(0, weight=1)
        ttk.Entry(bottom, textvariable=self.output).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 4))
        ttk.Button(bottom, text="Путь / Save as…", command=self.choose_output).grid(row=0, column=1, pady=(0, 4))
        self.run_button = ttk.Button(bottom, text="Сверить и создать отчёт / Run reconciliation", command=self.run)
        self.run_button.grid(row=1, column=0, columnspan=2, sticky="ew", pady=4)
        self.feedback = tk.StringVar(value="Готово к настройке / Ready to configure")
        ttk.Label(bottom, textvariable=self.feedback, wraplength=900).grid(row=2, column=0, columnspan=2, sticky="w")
        for field, kind in (("id", "id"), ("date", "date"), ("shift", "shift")):
            self.add_row("key", field, kind)
        if profile:
            self.apply_profile(profile)
        for side, path in (("plan", plan), ("actual", actual)):
            if path:
                self.inputs[side]["path"].set(str(path))
                self.refresh(side)

    def unique_name(self, prefix):
        existing = {r["field"].get() for r in self.rows}
        i = 1
        while f"{prefix}{i}" in existing:
            i += 1
        return f"{prefix}{i}"

    def add_row(self, role, field, kind, plan_column="", actual_column=""):
        row = {"field": tk.StringVar(value=field), "role": role, "type": tk.StringVar(value=kind),
               "plan": tk.StringVar(value=plan_column), "actual": tk.StringVar(value=actual_column)}
        widgets = [ttk.Entry(self.mapping, textvariable=row["field"], width=12),
                   ttk.Label(self.mapping, text="Key / Ключ" if role == "key" else "Compare / Сверка"),
                   ttk.Combobox(self.mapping, textvariable=row["type"], values=("id", "date", "shift", "text"), state="readonly", width=7) if role == "key" else ttk.Label(self.mapping, text="—"),
                   ttk.Combobox(self.mapping, textvariable=row["plan"], values=self.headers("plan"), state="readonly", width=18),
                   ttk.Combobox(self.mapping, textvariable=row["actual"], values=self.headers("actual"), state="readonly", width=18),
                   ttk.Button(self.mapping, text="×", width=3, command=lambda: self.remove_row(row))]
        row["widgets"] = widgets
        self.rows.append(row)
        self.layout_rows()

    def remove_row(self, row):
        if row in self.rows:
            self.rows.remove(row)
            for widget in row["widgets"]:
                widget.destroy()
            self.layout_rows()

    def layout_rows(self):
        for i, row in enumerate(self.rows, 1):
            for col, widget in enumerate(row["widgets"]):
                widget.grid(row=i, column=col, sticky="ew", padx=3, pady=3)

    def headers(self, side):
        table = self.tables.get(side)
        return table.headers if table else ()

    def choose_input(self, side):
        path = filedialog.askopenfilename(parent=self.root, filetypes=TABLE_TYPES)
        if path:
            self.inputs[side]["path"].set(path)
            self.refresh(side)

    def refresh(self, side):
        entry = self.inputs[side]
        self.invalidate(side)
        entry["box"].configure(values=())
        try:
            path = Path(entry["path"].get()).expanduser()
            sheets = list_sheets(path)
            entry["box"].configure(values=sheets)
            requested = entry["sheet"].get()
            if requested and requested not in sheets:
                entry["sheet"].set("")
                self.explicit_sheet_required.add(side)
                raise ValueError(f"Лист не найден / Sheet not found: {requested}. Выберите лист явно / Choose a sheet explicitly.")
            if not requested:
                if side in self.explicit_sheet_required:
                    raise ValueError("Выберите лист явно / Choose a sheet explicitly.")
                entry["sheet"].set(sheets[0])
            self.explicit_sheet_required.discard(side)
            spec = self.input_spec(side)
            self.tables[side] = load_table(path, spec[1], spec[2])
            self.loaded_specs[side] = spec
            cols = self.headers(side)
            for row in self.rows:
                row["widgets"][3 if side == "plan" else 4].configure(values=cols)
                if row[side].get() not in cols:
                    row[side].set("")
            if side == "actual":
                self.status_box.configure(values=cols)
                if self.status.get() not in cols:
                    self.status.set("")
            self.feedback.set(f"{side}: {len(self.tables[side].rows)} строк / rows · {len(cols)} столбцов / columns")
        except Exception as exc:
            self.invalidate(side)
            self.feedback.set(f"{side}: данные не загружены / data not loaded")
            self.error(exc)

    def input_spec(self, side):
        entry = self.inputs[side]
        return (Path(entry["path"].get()).expanduser().resolve(), entry["sheet"].get(), int(entry["header"].get()))

    def invalidate(self, side):
        """Clear dropdown choices from a previous table; retain profile hints until a new table is loaded."""
        self.tables.pop(side, None)
        self.loaded_specs.pop(side, None)
        for row in self.rows:
            row["widgets"][3 if side == "plan" else 4].configure(values=())
        if side == "actual":
            self.status_box.configure(values=())

    def profile(self):
        profile = {"version": 1, "keys": [], "compare_fields": [], "status_field": self.status_field}
        for side in ("plan", "actual"):
            entry = self.inputs[side]
            profile[side] = {"header_row": int(entry["header"].get()), "sheet": entry["sheet"].get() or None, "columns": {}}
            profile[f"{side}_night_date"] = entry["night"].get()
        fields = set()
        for row in self.rows:
            field = row["field"].get().strip()
            if not field or field in fields or field == self.status_field:
                raise ValueError(f"Укажите уникальные имена полей (кроме {self.status_field}). / Use unique nonempty field names other than {self.status_field}.")
            fields.add(field)
            if row["role"] == "key":
                profile["keys"].append({"field": field, "type": row["type"].get()})
            else:
                profile["compare_fields"].append(field)
            for side in ("plan", "actual"):
                profile[side]["columns"][field] = row[side].get()
        profile["actual"]["columns"][self.status_field] = self.status.get()
        for key in ("actual_present", "actual_no_show", "date_formats"):
            profile[key] = self.split_rule(key)
        profile["shift_aliases"] = {"day": self.split_rule("day_aliases"), "night": self.split_rule("night_aliases")}
        return validate_profile(profile)

    def split_rule(self, key):
        return [s.strip() for s in self.rules[key].get().split(",") if s.strip()]

    def apply_profile(self, payload):
        profile = validate_profile(payload)
        columns = {s: profile[s]["columns"] for s in ("plan", "actual")}
        for side in columns:
            self.inputs[side]["sheet"].set(profile[side]["sheet"] or "")
            self.explicit_sheet_required.discard(side)
            self.inputs[side]["header"].set(str(profile[side]["header_row"]))
            self.inputs[side]["night"].set(profile[f"{side}_night_date"])
        for row in self.rows[:]:
            self.remove_row(row)
        for key in profile["keys"]:
            field = key["field"]
            self.add_row("key", field, key["type"], columns["plan"][field], columns["actual"][field])
        for field in profile["compare_fields"]:
            self.add_row("compare", field, "id", columns["plan"][field], columns["actual"][field])
        self.status_field = profile["status_field"]
        self.status.set(columns["actual"][self.status_field])
        for key in ("actual_present", "actual_no_show", "date_formats"):
            self.rules[key].set(", ".join(profile[key]))
        for shift in ("day", "night"):
            self.rules[f"{shift}_aliases"].set(", ".join(profile["shift_aliases"][shift]))
        for side in columns:
            if self.inputs[side]["path"].get():
                self.refresh(side)

    def load_profile(self):
        filename = filedialog.askopenfilename(parent=self.root, filetypes=[("JSON", "*.json")])
        if filename:
            try:
                self.apply_profile(read_profile(filename))
                self.feedback.set("Профиль загружен / Profile loaded")
            except Exception as exc:
                self.error(exc)

    def save_profile(self):
        try:
            profile = self.profile()
            filename = filedialog.asksaveasfilename(parent=self.root, defaultextension=".json", filetypes=[("JSON", "*.json")], confirmoverwrite=False, title="Новый профиль / New profile")
            if filename:
                path = Path(filename)
                if path.suffix.lower() != ".json":
                    raise ValueError("Choose a .json file")
                with path.open("x", encoding="utf-8") as fp:
                    json.dump(profile, fp, ensure_ascii=False, indent=2)
                    fp.write("\n")
                self.feedback.set("Профиль сохранён / Profile saved")
        except FileExistsError:
            self.error("Файл уже существует. Выберите новое имя. / File exists; choose a new name.")
        except Exception as exc:
            self.error(exc)

    def choose_output(self):
        filename = filedialog.asksaveasfilename(parent=self.root, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], confirmoverwrite=False, title="Новый отчёт / New report")
        if filename:
            path = Path(filename)
            if path.exists() or path.is_symlink():
                self.error("Файл существует. Выберите новое имя. / File exists; choose a new name.")
            else:
                self.output.set(filename)

    def run(self):
        if self.busy:
            return
        try:
            for side in ("plan", "actual"):
                if side not in self.tables or self.loaded_specs.get(side) != self.input_spec(side):
                    raise ValueError(f"{side}: сначала загрузите текущий файл, лист и заголовок кнопкой «Читать». / Click Read to load the current file, sheet, and header row first.")
            profile = self.profile()
            plan = self.loaded_specs["plan"][0]
            actual = self.loaded_specs["actual"][0]
            if not self.output.get().strip():
                raise ValueError("Укажите путь отчёта. / Choose an output path.")
            output = Path(self.output.get())
            if output.resolve() in (plan.resolve(), actual.resolve()) or output.exists():
                raise ValueError("Выберите новый файл отчёта. Существующие файлы не перезаписываются. / Choose a new output file; existing files are not overwritten.")
            if output.suffix.lower() != ".xlsx":
                raise ValueError("Report must be a .xlsx file")
        except Exception as exc:
            self.error(exc)
            return
        self.busy = True
        self.run_button.state(["disabled"])
        self.feedback.set("Выполняется сверка… / Reconciling…")
        def worker():
            try:
                result = run_reconciliation(plan, actual, profile, output)
                self.results.put((True, result.summary(), output))
            except Exception as exc:
                self.results.put((False, str(exc), output))
        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self.poll)

    def poll(self):
        try:
            ok, value, output = self.results.get_nowait()
        except queue.Empty:
            self.root.after(100, self.poll)
            return
        self.busy = False
        self.run_button.state(["!disabled"])
        if ok:
            pretty = "\n".join(f"{SUMMARY_LABELS.get(key, key)}: {val}" for key, val in value.items())
            self.feedback.set(f"Готово / Saved: {output.name}")
            messagebox.showinfo("Готово / Success", f"Сохранён новый отчёт / New report saved:\n{output}\n\n{pretty}", parent=self.root)
        else:
            self.feedback.set("Ошибка / Error")
            self.error(value)

    def error(self, exc):
        messagebox.showerror("Ошибка / Error", str(exc), parent=self.root)

    def close(self):
        if self.busy:
            messagebox.showinfo("Сверка / Reconciliation", "Дождитесь сохранения отчёта. / Please wait for the report to finish saving.", parent=self.root)
        else:
            self.root.destroy()


def launch_gui(profile=None, plan=None, actual=None):
    """Launch the desktop UI with optional initial profile and input paths."""
    root = tk.Tk()
    SheetKeyPilotApp(root, profile, plan, actual)
    root.mainloop()


def main():
    launch_gui()


if __name__ == "__main__":
    main()
