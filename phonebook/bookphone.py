import re
import os
import ctypes
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import openpyxl


ICON_B64 = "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"


def apply_dark_title_bar(window):
    try:
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        if not hwnd:
            hwnd = window.winfo_id()
        value = ctypes.c_int(1)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(value), ctypes.sizeof(value))
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(value), ctypes.sizeof(value))
        color = ctypes.c_int(0x002A170F)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(color), ctypes.sizeof(color))
    except Exception:
        pass


def normalize_phone(raw_phone):
    if raw_phone is None or str(raw_phone).strip() == "":
        return None, "Пустой номер"
    digits = re.sub(r'\D', '', str(raw_phone))
    if len(digits) == 11 and digits.startswith(('7', '8')):
        return '7' + digits[1:], "OK"
    elif len(digits) == 10:
        return '7' + digits, "OK"
    else:
        return digits, f"Некорректная длина ({len(digits)} цифр)"


def analyze_person(fio, raw_gender):
    if not fio or not str(fio).strip():
        return "Не указано", "Нет ФИО"

    fio_clean = str(fio).strip()
    parts = fio_clean.split()

    if " и " in fio_clean.lower() or len(parts) >= 5:
        return "Семейный аккаунт", "Определено по структуре ФИО"

    if len(parts) == 1:
        g = str(raw_gender).strip().upper() if raw_gender else ""
        if g in ['М', 'Ж']:
            return g, "Только фамилия (пол из файла)"
        return "Не определен", "Недостаточно данных"

    patronymic = parts[-1].lower()
    detected_gender = None

    if patronymic.endswith(('вич', 'ьич', 'тич', 'мич')):
        detected_gender = 'М'
    elif patronymic.endswith(('вна', 'чна', 'шна', 'инична')):
        detected_gender = 'Ж'
    else:
        name = parts[1].lower() if len(parts) > 1 else ""
        if name.endswith(('а', 'я')) and name not in ['никита', 'илья', 'данила', 'кузьма', 'лука', 'фома', 'савва']:
            detected_gender = 'Ж'
        else:
            detected_gender = 'М'

    raw_g = str(raw_gender).strip().upper() if raw_gender else ""
    if raw_g and raw_g != detected_gender:
        status = f"Исправлено (было: {raw_g})"
    elif not raw_g:
        status = "Восстановлено"
    else:
        status = "Подтверждено"

    return detected_gender, status


def parse_dob_and_age(dob_val):
    if dob_val is None or str(dob_val).strip() == "":
        return "—", None
    try:
        if isinstance(dob_val, datetime):
            dob = dob_val
        else:
            s = str(dob_val).strip().split()[0]
            dob = datetime.strptime(s, "%Y-%m-%d")
        today = datetime.now()
        age = today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))
        return dob.strftime("%Y-%m-%d"), age
    except Exception:
        return str(dob_val).strip(), None


def get_age_group(age):
    if age is None:
        return "Возраст не указан"
    if age < 18:
        return "До 18 лет"
    elif 18 <= age <= 30:
        return "18–30 лет"
    elif 31 <= age <= 45:
        return "31–45 лет"
    elif 46 <= age <= 60:
        return "46–60 лет"
    else:
        return "Старше 60 лет"


class PhoneBookApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Bookphone — Телефонный справочник клиентов")
        self.root.geometry("1280x720")
        self.root.minsize(1050, 600)

        self.colors = {
            "bg": "#0F172A",
            "card": "#1E293B",
            "card_hover": "#334155",
            "accent": "#3B82F6",
            "accent_hover": "#2563EB",
            "success": "#10B981",
            "text": "#F8FAFC",
            "text_muted": "#94A3B8",
            "border": "#334155",
            "row_even": "#1E293B",
            "row_odd": "#172033",
            "tag_error": "#451A1A",
            "tag_fixed": "#422D13",
            "tag_family": "#2E1A47",
            "tag_msg": "#163347"
        }

        self.root.configure(bg=self.colors["bg"])
        apply_dark_title_bar(self.root)

        self.phone_icon = self.create_phone_icon()
        if self.phone_icon:
            self.root.iconphoto(True, self.phone_icon)

        self.records = []
        self.messages_map = {}

        self.setup_styles()
        self.setup_ui()

    def create_phone_icon(self):
        try:
            return tk.PhotoImage(data=ICON_B64)
        except Exception:
            return None

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=self.colors["bg"])
        style.configure("Card.TFrame", background=self.colors["card"])

        style.configure(
            "Treeview",
            background=self.colors["row_even"],
            foreground=self.colors["text"],
            fieldbackground=self.colors["row_even"],
            borderwidth=0,
            rowheight=32,
            font=("Segoe UI", 10)
        )
        style.configure(
            "Treeview.Heading",
            background=self.colors["card_hover"],
            foreground=self.colors["text"],
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            padding=(8, 8)
        )
        style.map(
            "Treeview.Heading",
            background=[("active", self.colors["accent"])]
        )
        style.map(
            "Treeview",
            background=[("selected", self.colors["accent"])],
            foreground=[("selected", "#FFFFFF")]
        )

        style.configure(
            "TCombobox",
            fieldbackground=self.colors["bg"],
            background=self.colors["card_hover"],
            foreground=self.colors["text"],
            arrowcolor=self.colors["text"],
            borderwidth=1,
            padding=6
        )
        style.map("TCombobox", fieldbackground=[("readonly", self.colors["bg"])])

        style.configure(
            "Dark.Vertical.TScrollbar",
            gripcount=0,
            background=self.colors["card_hover"],
            darkcolor=self.colors["card_hover"],
            lightcolor=self.colors["card_hover"],
            troughcolor=self.colors["bg"],
            bordercolor=self.colors["bg"],
            arrowcolor=self.colors["text_muted"],
            relief="flat",
            width=12
        )
        style.map(
            "Dark.Vertical.TScrollbar",
            background=[("active", self.colors["accent"]), ("pressed", self.colors["accent_hover"])],
            arrowcolor=[("active", self.colors["text"])]
        )

        style.configure(
            "Dark.Horizontal.TScrollbar",
            gripcount=0,
            background=self.colors["card_hover"],
            darkcolor=self.colors["card_hover"],
            lightcolor=self.colors["card_hover"],
            troughcolor=self.colors["bg"],
            bordercolor=self.colors["bg"],
            arrowcolor=self.colors["text_muted"],
            relief="flat",
            width=12
        )
        style.map(
            "Dark.Horizontal.TScrollbar",
            background=[("active", self.colors["accent"]), ("pressed", self.colors["accent_hover"])],
            arrowcolor=[("active", self.colors["text"])]
        )

    def make_button(self, parent, text, command, bg_color, hover_color):
        btn = tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg_color,
            fg="#FFFFFF",
            activebackground=hover_color,
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=16,
            pady=8,
            font=("Segoe UI", 10, "bold"),
            cursor="hand2"
        )
        btn.bind("<Enter>", lambda e: btn.config(bg=hover_color))
        btn.bind("<Leave>", lambda e: btn.config(bg=bg_color))
        return btn

    def setup_ui(self):
        header_frame = tk.Frame(self.root, bg=self.colors["bg"], padx=20, pady=15)
        header_frame.pack(fill=tk.X)

        title_left = tk.Frame(header_frame, bg=self.colors["bg"])
        title_left.pack(side=tk.LEFT)

        if self.phone_icon:
            icon_lbl = tk.Label(title_left, image=self.phone_icon, bg=self.colors["bg"])
            icon_lbl.pack(side=tk.LEFT, padx=(0, 12))

        text_box = tk.Frame(title_left, bg=self.colors["bg"])
        text_box.pack(side=tk.LEFT)

        tk.Label(
            text_box,
            text="Bookphone",
            font=("Segoe UI", 18, "bold"),
            fg=self.colors["text"],
            bg=self.colors["bg"]
        ).pack(anchor=tk.W)

        tk.Label(
            text_box,
            text="Интеллектуальный телефонный справочник и аналитика клиентской базы (.xlsx)",
            font=("Segoe UI", 10),
            fg=self.colors["text_muted"],
            bg=self.colors["bg"]
        ).pack(anchor=tk.W)

        legend_frame = tk.Frame(header_frame, bg=self.colors["bg"])
        legend_frame.pack(side=tk.RIGHT, anchor=tk.S)

        legends = [
            ("Ошибка / пропуск", self.colors["tag_error"]),
            ("Пол исправлен", self.colors["tag_fixed"]),
            ("Семейный аккаунт", self.colors["tag_family"]),
            ("Есть обращение", self.colors["tag_msg"])
        ]
        for lbl_text, color in legends:
            item = tk.Frame(legend_frame, bg=self.colors["bg"])
            item.pack(side=tk.LEFT, padx=8)
            tk.Label(item, bg=color, width=2, height=1).pack(side=tk.LEFT, padx=(0, 5))
            tk.Label(item, text=lbl_text, font=("Segoe UI", 9), fg=self.colors["text_muted"], bg=self.colors["bg"]).pack(side=tk.LEFT)

        toolbar = tk.Frame(self.root, bg=self.colors["card"], padx=16, pady=14)
        toolbar.pack(fill=tk.X, padx=20, pady=(0, 15))

        btn_load = self.make_button(toolbar, "Загрузить Excel (.xlsx)", self.load_all_data, self.colors["accent"], self.colors["accent_hover"])
        btn_load.pack(side=tk.LEFT, padx=(0, 10))

        btn_stat = self.make_button(toolbar, "Статистика", self.show_statistics, "#6366F1", "#4F46E5")
        btn_stat.pack(side=tk.LEFT, padx=(0, 10))

        btn_exp = self.make_button(toolbar, "Экспорт Excel", self.export_xlsx, self.colors["success"], "#059669")
        btn_exp.pack(side=tk.LEFT)

        right_controls = tk.Frame(toolbar, bg=self.colors["card"])
        right_controls.pack(side=tk.RIGHT)

        tk.Label(right_controls, text="Поиск:", font=("Segoe UI", 10), fg=self.colors["text_muted"], bg=self.colors["card"]).pack(side=tk.LEFT, padx=(0, 8))

        self.search_var = tk.StringVar()
        self.search_var.trace("w", lambda *args: self.filter_table())
        search_entry = tk.Entry(
            right_controls,
            textvariable=self.search_var,
            width=26,
            bg=self.colors["bg"],
            fg=self.colors["text"],
            insertbackground=self.colors["text"],
            relief="flat",
            font=("Segoe UI", 10),
            highlightthickness=1,
            highlightbackground=self.colors["border"],
            highlightcolor=self.colors["accent"]
        )
        search_entry.pack(side=tk.LEFT, ipady=6, padx=(0, 18))

        tk.Label(right_controls, text="Фильтр:", font=("Segoe UI", 10), fg=self.colors["text_muted"], bg=self.colors["card"]).pack(side=tk.LEFT, padx=(0, 8))

        self.filter_var = tk.StringVar(value="Все")
        filter_cb = ttk.Combobox(right_controls, textvariable=self.filter_var, state="readonly", width=22, font=("Segoe UI", 10))
        filter_cb['values'] = ("Все", "Мужчины (М)", "Женщины (Ж)", "Семейные аккаунты", "С ошибками/пропусками", "Есть сообщения")
        filter_cb.pack(side=tk.LEFT)
        filter_cb.bind("<<ComboboxSelected>>", lambda e: self.filter_table())

        table_wrapper = tk.Frame(self.root, bg=self.colors["card"], padx=2, pady=2)
        table_wrapper.pack(fill=tk.BOTH, expand=True, padx=20, pady=(0, 15))

        table_wrapper.grid_rowconfigure(0, weight=1)
        table_wrapper.grid_columnconfigure(0, weight=1)

        columns = ("id", "fio", "gender", "gender_status", "dob", "age", "phone", "phone_status", "comment")
        self.tree = ttk.Treeview(table_wrapper, columns=columns, show="headings")

        headers = {
            "id": ("ID", 65),
            "fio": ("ФИО клиента", 240),
            "gender": ("Пол / Тип", 130),
            "gender_status": ("Проверка пола", 160),
            "dob": ("Дата рожд.", 95),
            "age": ("Возраст", 70),
            "phone": ("Телефон", 115),
            "phone_status": ("Статус номера", 140),
            "comment": ("Сообщение из поддержки", 260)
        }

        for col, (text, width) in headers.items():
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor=tk.W)

        self.tree.tag_configure("even", background=self.colors["row_even"])
        self.tree.tag_configure("odd", background=self.colors["row_odd"])
        self.tree.tag_configure("error", background=self.colors["tag_error"], foreground="#FCA5A5")
        self.tree.tag_configure("fixed", background=self.colors["tag_fixed"], foreground="#FCD34D")
        self.tree.tag_configure("family", background=self.colors["tag_family"], foreground="#D8B4FE")
        self.tree.tag_configure("msg", background=self.colors["tag_msg"], foreground="#7DD3FC")

        scrollbar_y = ttk.Scrollbar(table_wrapper, orient=tk.VERTICAL, command=self.tree.yview, style="Dark.Vertical.TScrollbar")
        scrollbar_x = ttk.Scrollbar(table_wrapper, orient=tk.HORIZONTAL, command=self.tree.xview, style="Dark.Horizontal.TScrollbar")
        self.tree.configure(yscroll=scrollbar_y.set, xscroll=scrollbar_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")

        corner_box = tk.Frame(table_wrapper, bg=self.colors["bg"])
        corner_box.grid(row=1, column=1, sticky="nsew")

        status_frame = tk.Frame(self.root, bg=self.colors["card"], padx=20, pady=8)
        status_frame.pack(fill=tk.X, side=tk.BOTTOM)

        self.status_bar = tk.Label(
            status_frame,
            text="Готово к работе. Нажмите «Загрузить Excel (.xlsx)» для объединения трех файлов.",
            font=("Segoe UI", 9),
            fg=self.colors["text_muted"],
            bg=self.colors["card"],
            anchor=tk.W
        )
        self.status_bar.pack(fill=tk.X)

    def find_file_by_keyword(self, keywords):
        for fname in os.listdir("."):
            if fname.lower().endswith(".xlsx") and not fname.startswith("~$"):
                for kw in keywords:
                    if kw in fname.lower():
                        return fname
        return None

    def parse_messages_xlsx(self, filepath):
        self.messages_map.clear()
        if not filepath or not os.path.exists(filepath):
            return
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                if cell is None:
                    continue
                line = str(cell).strip()
                if not line:
                    continue
                found_phones = re.findall(r'(?:\+7|7|8)[\s\-\(\)]*\d{3}[\s\-\(\)]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2,3}', line)
                for p in found_phones:
                    norm_p, _ = normalize_phone(p)
                    if norm_p:
                        clean_msg = re.sub(r'Нравится\d+:\d+', '', line).strip(' "')
                        if norm_p in self.messages_map:
                            if clean_msg not in self.messages_map[norm_p]:
                                self.messages_map[norm_p] += " | " + clean_msg
                        else:
                            self.messages_map[norm_p] = clean_msg

    def load_all_data(self):
        fio_file = self.find_file_by_keyword(["фио", "fio"])
        phones_file = self.find_file_by_keyword(["phone", "телефон"])
        msg_file = self.find_file_by_keyword(["сообщен", "текст", "msg", "message"])

        if not fio_file:
            fio_file = filedialog.askopenfilename(title="Выберите файл с ФИО (.xlsx)", filetypes=[("Excel files", "*.xlsx")])
        if not phones_file and fio_file:
            phones_file = filedialog.askopenfilename(title="Выберите файл с номерами телефонов (.xlsx)", filetypes=[("Excel files", "*.xlsx")])
        if not msg_file and fio_file and phones_file:
            msg_file = filedialog.askopenfilename(title="Выберите файл с текстовыми сообщениями (.xlsx)", filetypes=[("Excel files", "*.xlsx")])

        if not (fio_file and phones_file):
            messagebox.showwarning("Отмена", "Не выбраны обязательные файлы (ФИО и телефоны).")
            return

        self.parse_messages_xlsx(msg_file)

        users_fio = {}
        wb_fio = openpyxl.load_workbook(fio_file, data_only=True)
        ws_fio = wb_fio.active
        for idx, row in enumerate(ws_fio.iter_rows(values_only=True)):
            if not row or row[0] is None:
                continue
            uid = str(row[0]).strip()
            if idx == 0 and not uid.isdigit():
                continue
            fio_val = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            gender_val = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
            dob_val = row[3] if len(row) > 3 else None

            if uid not in users_fio or not users_fio[uid]['fio']:
                users_fio[uid] = {
                    'fio': fio_val,
                    'gender': gender_val,
                    'dob': dob_val
                }

        users_phones = {}
        wb_ph = openpyxl.load_workbook(phones_file, data_only=True)
        ws_ph = wb_ph.active
        for idx, row in enumerate(ws_ph.iter_rows(values_only=True)):
            if not row or row[0] is None:
                continue
            uid = str(row[0]).strip()
            if idx == 0 and not uid.isdigit():
                continue
            raw_p = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            if uid not in users_phones:
                users_phones[uid] = []
            if raw_p:
                users_phones[uid].append(raw_p)

        all_ids = sorted(set(list(users_fio.keys()) + list(users_phones.keys())))
        self.records.clear()

        for uid in all_ids:
            info = users_fio.get(uid, {'fio': '', 'gender': '', 'dob': None})
            raw_p_list = users_phones.get(uid, [])

            gender, g_status = analyze_person(info['fio'], info['gender'])
            dob_str, age = parse_dob_and_age(info['dob'])
            age_str = str(age) if age is not None else "—"

            if not raw_p_list:
                self.records.append({
                    "id": uid,
                    "fio": info['fio'] or "— (Пропуск ФИО)",
                    "gender": gender,
                    "gender_status": g_status,
                    "dob": dob_str,
                    "age": age_str,
                    "age_num": age,
                    "phone": "—",
                    "phone_status": "Отсутствует номер",
                    "comment": ""
                })
            else:
                for raw_p in raw_p_list:
                    norm_p, p_status = normalize_phone(raw_p)
                    comment = self.messages_map.get(norm_p, "")
                    self.records.append({
                        "id": uid,
                        "fio": info['fio'] or "— (Пропуск ФИО)",
                        "gender": gender,
                        "gender_status": g_status,
                        "dob": dob_str,
                        "age": age_str,
                        "age_num": age,
                        "phone": norm_p or raw_p,
                        "phone_status": p_status,
                        "comment": comment
                    })

        self.filter_table()
        self.status_bar.config(text=f"Успешно загружено записей: {len(self.records)}  |  Уникальных клиентов (ID): {len(all_ids)}")

    def filter_table(self):
        for row in self.tree.get_children():
            self.tree.delete(row)

        query = self.search_var.get().lower().strip()
        f_mode = self.filter_var.get()

        shown = 0
        for r in self.records:
            if query:
                if query not in r['id'].lower() and query not in r['fio'].lower() and query not in r['phone'].lower():
                    continue

            if f_mode == "Мужчины (М)" and r['gender'] != 'М':
                continue
            elif f_mode == "Женщины (Ж)" and r['gender'] != 'Ж':
                continue
            elif f_mode == "Семейные аккаунты" and r['gender'] != 'Семейный аккаунт':
                continue
            elif f_mode == "С ошибками/пропусками":
                if r['phone_status'] == "OK" and "Пропуск" not in r['fio'] and r['dob'] != "—":
                    continue
            elif f_mode == "Есть сообщения" and not r['comment']:
                continue

            if r['phone_status'] != "OK" or "Пропуск" in r['fio']:
                row_tag = "error"
            elif "Исправлено" in r['gender_status']:
                row_tag = "fixed"
            elif r['gender'] == "Семейный аккаунт":
                row_tag = "family"
            elif r['comment']:
                row_tag = "msg"
            else:
                row_tag = "even" if shown % 2 == 0 else "odd"

            self.tree.insert("", tk.END, values=(
                r['id'], r['fio'], r['gender'], r['gender_status'],
                r['dob'], r['age'], r['phone'], r['phone_status'], r['comment']
            ), tags=(row_tag,))
            shown += 1

        self.status_bar.config(text=f"Отображено записей: {shown} из {len(self.records)}")

    def show_statistics(self):
        if not self.records:
            messagebox.showinfo("Нет данных", "Сначала загрузите данные.")
            return

        unique_users = {}
        for r in self.records:
            if r['id'] not in unique_users:
                unique_users[r['id']] = r

        gender_stats = {"М": 0, "Ж": 0, "Семейный аккаунт": 0, "Не указано / Не определен": 0}
        age_stats = {"До 18 лет": 0, "18–30 лет": 0, "31–45 лет": 0, "46–60 лет": 0, "Старше 60 лет": 0, "Возраст не указан": 0}

        for u in unique_users.values():
            g = u['gender']
            if g in gender_stats:
                gender_stats[g] += 1
            else:
                gender_stats["Не указано / Не определен"] += 1

            grp = get_age_group(u['age_num'])
            age_stats[grp] += 1

        stat_win = tk.Toplevel(self.root)
        stat_win.title("Аналитика и статистика базы")
        stat_win.geometry("500x540")
        stat_win.configure(bg=self.colors["bg"])
        stat_win.resizable(False, False)
        apply_dark_title_bar(stat_win)

        tk.Label(
            stat_win,
            text="Сводная статистика базы",
            font=("Segoe UI", 15, "bold"),
            fg=self.colors["text"],
            bg=self.colors["bg"]
        ).pack(anchor=tk.W, padx=20, pady=(18, 4))

        tk.Label(
            stat_win,
            text=f"Уникальных ID: {len(unique_users)}   •   Всего телефонных записей: {len(self.records)}",
            font=("Segoe UI", 10),
            fg=self.colors["accent"],
            bg=self.colors["bg"]
        ).pack(anchor=tk.W, padx=20, pady=(0, 15))

        card1 = tk.Frame(stat_win, bg=self.colors["card"], padx=16, pady=12)
        card1.pack(fill=tk.X, padx=20, pady=(0, 14))

        tk.Label(card1, text="Классификация клиентов", font=("Segoe UI", 11, "bold"), fg=self.colors["text"], bg=self.colors["card"]).pack(anchor=tk.W, pady=(0, 8))

        for k, v in gender_stats.items():
            row = tk.Frame(card1, bg=self.colors["card"])
            row.pack(fill=tk.X, pady=3)
            tk.Label(row, text=k, font=("Segoe UI", 10), fg=self.colors["text_muted"], bg=self.colors["card"]).pack(side=tk.LEFT)
            tk.Label(row, text=str(v), font=("Segoe UI", 10, "bold"), fg=self.colors["text"], bg=self.colors["card"]).pack(side=tk.RIGHT)

        card2 = tk.Frame(stat_win, bg=self.colors["card"], padx=16, pady=12)
        card2.pack(fill=tk.X, padx=20, pady=(0, 15))

        tk.Label(card2, text="Возрастные группы", font=("Segoe UI", 11, "bold"), fg=self.colors["text"], bg=self.colors["card"]).pack(anchor=tk.W, pady=(0, 8))

        total_u = max(len(unique_users), 1)
        for k, v in age_stats.items():
            row = tk.Frame(card2, bg=self.colors["card"])
            row.pack(fill=tk.X, pady=4)
            tk.Label(row, text=k, width=18, anchor=tk.W, font=("Segoe UI", 10), fg=self.colors["text_muted"], bg=self.colors["card"]).pack(side=tk.LEFT)

            bar_bg = tk.Frame(row, bg=self.colors["bg"], height=10, width=180)
            bar_bg.pack(side=tk.LEFT, padx=10)
            bar_bg.pack_propagate(False)

            fill_w = int((v / total_u) * 180)
            if fill_w > 0:
                tk.Frame(bar_bg, bg=self.colors["accent"], height=10, width=fill_w).pack(side=tk.LEFT)

            tk.Label(row, text=str(v), font=("Segoe UI", 10, "bold"), fg=self.colors["text"], bg=self.colors["card"]).pack(side=tk.RIGHT)

    def export_xlsx(self):
        if not self.records:
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Справочник"
        ws.append(["ID", "ФИО", "Пол / Тип", "Проверка пола", "Дата рождения", "Возраст", "Телефон", "Статус номера", "Комментарий"])
        for r in self.records:
            ws.append([r['id'], r['fio'], r['gender'], r['gender_status'], r['dob'], r['age'], r['phone'], r['phone_status'], r['comment']])
        wb.save(path)
        messagebox.showinfo("Успех", "Справочник успешно экспортирован в Excel.")


if __name__ == "__main__":
    root = tk.Tk()
    app = PhoneBookApp(root)
    root.mainloop()
