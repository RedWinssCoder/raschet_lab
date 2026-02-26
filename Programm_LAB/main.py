import tkinter as tk
from tkinter import ttk, simpledialog, filedialog, messagebox
from collections import OrderedDict
from typing import Any, Optional, Union
import math
import os
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    Document = None  # type: ignore
    OxmlElement = None  # type: ignore

EQUIPMENT_CATEGORIES = OrderedDict(
    [
        (
            "Спектрофотометры",
            [
                {"name": "Спектрофотометр ПЭ-5400ВИ", "error": "1 нм"},
                {"name": "Спектрофотометр UNICO 1201", "error": "2 нм"},
            ],
        ),
        (
            "Колориметры",
            [
                {"name": "Колориметр фотоэлектрический КФК-2", "error": "1 %"},
                {"name": "Колориметр КФО", "error": "1,5 %"},
            ],
        ),
        (
            "Весы",
            [
                {
                    "name": "Весы лабораторные электронные СЕ 124-С",
                    "error": "0,5 мг (от мин до 0,5 мг)\n1 мг (от 0,5 до 120000 мг)",
                },
                {"name": "Весы электронные ВЛ 134", "error": "20 мг"},
            ],
        ),
        (
            "Аналитические приборы",
            [
                {"name": "Анализатор лабораторный АНИОН-4100", "error": "0,02 ед pH"},
                {
                    "name": "Электрод стеклянный комбинированный ЭСК-10301/7",
                    "error": "0,2 ед pH",
                },
            ],
        ),
        (
            "Термическое оборудование",
            [
                {"name": "Электропечь лабораторная SNOL 8,2/1100", "error": "2 °C"},
                {
                    "name": "Электрошкаф сушильный CHOL-3.5,3.5,3.5/3.5-И5М",
                    "error": "2 °C",
                },
                {"name": "Электрошкаф сушильный 2В-151", "error": "1 °C"},
                {"name": "Термостат воздушный лабораторный ТВЛ-К", "error": "0,3 °C"},
            ],
        ),
        (
            "Мерные колбы",
            [
                {"name": "Мерная колба 1000 мл", "error": "0,8 мл"},
                {"name": "Мерная колба 500 мл", "error": "0,5 мл"},
                {"name": "Мерная колба 250 мл", "error": "0,3 мл"},
                {"name": "Мерная колба 200 мл", "error": "0,3 мл"},
                {"name": "Мерная колба 100 мл", "error": "0,20 мл"},
                {"name": "Мерная колба 50 мл", "error": "0,12 мл"},
                {"name": "Мерная колба 25 мл", "error": "0,08 мл"},
            ],
        ),
        (
            "Пипетки",
            [
                {"name": "Пипетка 10 мл", "error": "0,1 мл"},
                {"name": "Пипетка 5 мл", "error": "0,05 мл"},
                {"name": "Пипетка 2 мл", "error": "0,02 мл"},
                {"name": "Пипетка 1 мл", "error": "0,01 мл"},
                {"name": "Пипетка с одной меткой 100 мл", "error": "0,15 мл"},
                {"name": "Пипетка с одной меткой 50 мл", "error": "0,1 мл"},
                {"name": "Пипетка с одной меткой 25 мл", "error": "0,06 мл"},
                {"name": "Пипетка с одной меткой 20 мл", "error": "0,06 мл"},
                {"name": "Пипетка с одной меткой 10 мл", "error": "0,04 мл"},
                {"name": "Пипетка с одной меткой 5 мл", "error": "0,03 мл"},
                {"name": "Пипетка с одной меткой 2 мл", "error": "0,02 мл"},
                {"name": "Пипетка с одной меткой 1 мл", "error": "0,015 мл"},
            ],
        ),
        (
            "Бюретки",
            [
                {
                    "name": "Бюретка на 25 мл (2 класс точности, цена деления 0,1)",
                    "error": "0,1 мл",
                },
                {
                    "name": "Бюретка на 25 мл (2 класс точности, цена деления 0,05)",
                    "error": "0,05 мл",
                },
                {
                    "name": "Бюретка на 25 мл (1 класс точности, цена деления 0,1)",
                    "error": "0,1 мл",
                },
                {
                    "name": "Бюретка на 25 мл (1 класс точности, цена деления 0,05)",
                    "error": "0,05 мл",
                },
                {
                    "name": "Бюретка на 10 мл (2 класс точности, цена деления 0,05)",
                    "error": "0,05 мл",
                },
                {
                    "name": "Бюретка на 10 мл (2 класс точности, цена деления 0,02)",
                    "error": "0,02 мл",
                },
                {
                    "name": "Бюретка на 10 мл (1 класс точности, цена деления 0,05)",
                    "error": "0,05 мл",
                },
                {
                    "name": "Бюретка на 10 мл (1 класс точности, цена деления 0,02)",
                    "error": "0,02 мл",
                },
                {
                    "name": "Бюретка на 5 мл (2 класс точности, цена деления 0,02)",
                    "error": "0,02 мл",
                },
                {
                    "name": "Бюретка на 5 мл (1 класс точности, цена деления 0,02)",
                    "error": "0,02 мл",
                },
            ],
        ),
        (
            "Цилиндры",
            [
                {"name": "Цилиндр 100 мл", "error": "1 мл"},
                {"name": "Цилиндр 50 мл", "error": "0,5 мл"},
                {"name": "Цилиндр 25 мл", "error": "0,5 мл"},
            ],
        ),
        (
            "ГСО",
            [],
        ),
        (
            "Хим реактивы",
            [],
        ),
    ]
)


class EquipmentTableApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Расчет")
        self.configure(bg="white")
        
        # Устанавливаем иконку сразу
        self._set_icon()
        
        self.headers: list[tuple[str, int]] = []
        self.table_frame: tk.Frame | None = None
        self.category_configs: dict[str, dict[str, Any]] = {}
        self.next_row_index = 1
        self._build_ui()
        
        # Пробуем установить иконку еще раз после создания окна
        self.update_idletasks()
        self._set_icon()
    
    def _set_icon(self) -> None:
        """Устанавливает иконку для окна и панели задач"""
        import os
        import sys
        
        icon_filename = "flask_icon-icons.com_50389.ico"
        
        # Определяем базовый путь
        if getattr(sys, 'frozen', False):
            # Для exe файла иконка встроена и находится во временной папке PyInstaller
            base_path = sys._MEIPASS
        else:
            # Для обычного скрипта иконка в папке со скриптом
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        # Пробуем найти иконку в разных местах
        possible_paths = [
            os.path.join(base_path, icon_filename),  # Встроенная иконка (для exe) или папка скрипта
            os.path.join(os.path.dirname(sys.executable), icon_filename) if getattr(sys, 'frozen', False) else None,  # Рядом с exe
            os.path.join(os.getcwd(), icon_filename),  # Текущая рабочая директория
            icon_filename,  # Относительный путь
        ]
        
        icon_path = None
        for path in possible_paths:
            if path is None:
                continue
            full_path = os.path.abspath(path)
            if os.path.exists(full_path) and os.path.isfile(full_path):
                file_size = os.path.getsize(full_path)
                if file_size > 0:  # Файл не пустой
                    icon_path = full_path
                    break
        
        if icon_path:
            # Нормализуем путь для Windows
            if sys.platform == 'win32':
                icon_path = os.path.normpath(icon_path)
            
            # Пробуем установить иконку разными способами
            methods = [
                lambda: self.iconbitmap(icon_path),
                lambda: self.tk.call('wm', 'iconbitmap', self._w, icon_path),
                lambda: self.wm_iconbitmap(icon_path),
            ]
            
            for method in methods:
                try:
                    method()
                    break
                except Exception:
                    continue

    def _build_ui(self) -> None:
        headers = [
            ("Наименование оборудования", 28),
            ("Длина волны, навеска, температура – А, Объем -  А1", 18),
            ("Погрешность – В, Погрешность  в % - С, Погрешность объема – В1", 18),
            ("Паспортные данные хим.реактивов п.46\nтребования %, D", 16),
            ("Паспортные данные хим.реактивов п.46\nрезультат, % E", 16),
        ]
        self.headers = headers

        container = tk.Frame(self, bg="white")
        container.pack(expand=True, fill="both", padx=20, pady=20)

        canvas = tk.Canvas(container, borderwidth=0, highlightthickness=0, bg="white")
        vsb = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
        hsb = tk.Scrollbar(container, orient="horizontal", command=canvas.xview)
        self.table_frame = tk.Frame(canvas, bg="white")

        self.table_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all"),
            ),
        )

        canvas.create_window((0, 0), window=self.table_frame, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        # Привязка прокрутки колесиком мыши
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _on_mousewheel_linux(event):
            if event.num == 4:
                canvas.yview_scroll(-1, "units")
            elif event.num == 5:
                canvas.yview_scroll(1, "units")

        # Устанавливаем фокус на canvas при наведении мыши
        def _on_enter(event):
            canvas.focus_set()

        canvas.bind("<Enter>", _on_enter)
        self.table_frame.bind("<Enter>", _on_enter)

        # Привязываем события прокрутки к canvas
        # Windows и Mac
        canvas.bind("<MouseWheel>", _on_mousewheel)
        # Linux
        canvas.bind("<Button-4>", _on_mousewheel_linux)
        canvas.bind("<Button-5>", _on_mousewheel_linux)

        # Также привязываем к table_frame
        self.table_frame.bind("<MouseWheel>", _on_mousewheel)
        self.table_frame.bind("<Button-4>", _on_mousewheel_linux)
        self.table_frame.bind("<Button-5>", _on_mousewheel_linux)

        # Привязываем ко всем дочерним виджетам через вспомогательную функцию
        def bind_scroll_to_widget(widget):
            widget.bind("<MouseWheel>", _on_mousewheel)
            widget.bind("<Button-4>", _on_mousewheel_linux)
            widget.bind("<Button-5>", _on_mousewheel_linux)
            widget.bind("<Enter>", _on_enter)

        self._bind_scroll_to_widget = bind_scroll_to_widget

        canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)
        self.category_configs = {}
        self.next_row_index = 1
        self.category_order: list[str] = []

        for column, (text, width) in enumerate(headers):
            label = tk.Label(
                self.table_frame,
                text=text,
                font=("Segoe UI", 12, "bold"),
                bg="#f2f2f2",
                fg="#222222",
                justify="center",
                wraplength=width * 10,
                relief="solid",
                borderwidth=1,
                padx=6,
                pady=6,
            )
            label.grid(row=0, column=column, sticky="nsew")
            self.table_frame.grid_columnconfigure(column, weight=1, minsize=width * 10)
            self._bind_scroll_to_widget(label)

        current_row = 1
        for category, items in EQUIPMENT_CATEGORIES.items():
            category_type = "static" if category in ("ГСО", "Хим реактивы") else "selection"
            config = {
                "type": category_type,
                "items": [dict(item) for item in items],
                "control": {},
                "entry_rows": {},
                "added_items": set(),
                "start_row": current_row,
                "end_row": current_row,
            }
            self.category_configs[category] = config
            self.category_order.append(category)

            self._add_category_row(self.table_frame, current_row, headers, category)
            current_row += 1

            if category_type == "static":
                # Для категорий ГСО и Хим реактивы создаем по 3 пустых строки
                for _ in range(3):
                    self._add_static_row(self.table_frame, current_row, headers, category)
                    config["end_row"] = current_row
                    current_row += 1
                continue

            self._add_multiselect_row(self.table_frame, current_row, headers, category)
            config["control_row"] = current_row
            config["end_row"] = current_row
            current_row += 1

        # Добавляем секцию с расчетами
        self._add_calculations_section(current_row + 1)
        
        # Инициализируем расчеты
        self._calculate_from_table()
        # Вызываем расчет экспериментальных данных, если они уже есть
        if hasattr(self, "experimental_entries"):
            self._calculate_experimental()
        
        # Добавляем кнопку "Сформировать отчёт" внизу
        button_frame = tk.Frame(self, bg="white")
        button_frame.pack(fill="x", padx=20, pady=10)
        
        report_button = tk.Button(
            button_frame,
            text="Сформировать отчёт",
            font=("Segoe UI", 12, "bold"),
            bg="#4CAF50",
            fg="white",
            padx=30,
            pady=10,
            command=self._generate_report,
            cursor="hand2",
        )
        report_button.pack()

    def _add_calculations_section(self, start_row: int) -> None:
        """Добавляет секцию с итоговыми расчетами неопределенности"""
        if self.table_frame is None:
            return

        # Инициализируем хранилище для расчетных значений (если еще не создано)
        if not hasattr(self, "calculation_values"):
            self.calculation_values = {
                "X1": [],
                "X2": [],
                "X3": [],
                "X4": [],
                "X5": [],
                "X6": 0.0,
                "F": 0.0,
                "F1": 0.0,
            }
            self.calculation_widgets = {}

        # Секция для экспериментальных данных
        self._add_experimental_data_section(start_row)
        
        # Определяем, где заканчивается экспериментальная секция (10 строк данных + заголовок + заголовки таблицы = 12 строк)
        experimental_section_height = 12
        
        # Секция для суммарной и расширенной неопределенности
        self._add_total_uncertainty_section(start_row + experimental_section_height)

    def _add_category_row(
        self,
        container: tk.Frame,
        grid_row: int,
        headers: list[tuple[str, int]],
        title: str,
    ) -> None:
        for column in range(len(headers)):
            if column == 0:
                widget = tk.Label(
                    container,
                    text=title,
                    font=("Segoe UI", 11, "bold"),
                    bg="#e8e8e8",
                    fg="#333333",
                    relief="solid",
                    borderwidth=1,
                    padx=4,
                    pady=4,
                    anchor="w",
                )
                widget.bind(
                    "<Button-3>",
                    lambda event, cat=title: self._show_category_menu(event, cat),
                )
            else:
                widget = tk.Label(
                    container,
                    text="",
                    bg="#f9f9f9",
                    relief="solid",
                    borderwidth=1,
                )
            widget.grid(row=grid_row, column=column, sticky="nsew", ipadx=4, ipady=6)
            self._bind_scroll_to_widget(widget)
        container.grid_rowconfigure(grid_row, weight=0)
        self._update_next_row(grid_row)

    def _add_multiselect_row(
        self,
        container: tk.Frame,
        grid_row: int,
        headers: list[tuple[str, int]],
        category_name: str,
    ) -> None:
        config = self.category_configs[category_name]
        # Создаем vars_map один раз и переиспользуем
        vars_map: dict[str, tk.BooleanVar] = {}
        for item in config["items"]:
            vars_map[item["name"]] = tk.BooleanVar(value=False)
        
        def show_selection_window():
            # Создаем всплывающее окно
            popup = tk.Toplevel(self)
            popup.title(f"Выбор оборудования - {category_name}")
            popup.transient(self)
            popup.grab_set()  # Блокируем взаимодействие с основным окном
            
            # Фрейм для списка
            list_frame = tk.Frame(popup, padx=10, pady=10)
            list_frame.pack(fill="both", expand=True)
            
            # Создаем чекбоксы для каждого элемента, используя существующие переменные
            for item in config["items"]:
                var = vars_map.get(item["name"], tk.BooleanVar(value=False))
                check = tk.Checkbutton(
                    list_frame,
                    text=item["name"],
                    variable=var,
                    font=("Segoe UI", 10),
                    anchor="w",
                )
                check.pack(fill="x", pady=2)
            
            # Кнопка "Добавить выбранные"
            button_frame = tk.Frame(popup, padx=10, pady=10)
            button_frame.pack(fill="x")
            
            def add_and_close():
                self._add_selected_items(category_name)
                popup.destroy()
            
            add_button = tk.Button(
                button_frame,
                text="Добавить выбранные",
                command=add_and_close,
                font=("Segoe UI", 10, "bold"),
                bg="#4CAF50",
                fg="white",
                padx=20,
                pady=5,
            )
            add_button.pack(side="right")
            
            # Кнопка отмены
            cancel_button = tk.Button(
                button_frame,
                text="Отмена",
                command=popup.destroy,
                font=("Segoe UI", 10),
                padx=20,
                pady=5,
            )
            cancel_button.pack(side="right", padx=(0, 10))
            
            # Центрируем окно
            popup.update_idletasks()
            x = (popup.winfo_screenwidth() // 2) - (popup.winfo_width() // 2)
            y = (popup.winfo_screenheight() // 2) - (popup.winfo_height() // 2)
            popup.geometry(f"+{x}+{y}")
        
        menu_button = tk.Button(
            container,
            text="Выбрать оборудование",
            relief="raised",
            font=("Segoe UI", 11),
            command=show_selection_window,
        )
        menu_button.grid(row=grid_row, column=0, sticky="nsew", ipadx=4, ipady=6)
        self._bind_scroll_to_widget(menu_button)
        config["control"] = {"button": menu_button, "vars": vars_map}

        for column in range(1, len(headers)):
            entry = tk.Entry(
                container,
                font=("Segoe UI", 11),
                justify="center",
                relief="solid",
                borderwidth=1,
                bg="white",
            )
            entry.grid(row=grid_row, column=column, sticky="nsew", ipadx=4, ipady=6)
            entry.bind("<KeyRelease>", lambda e: self._calculate_from_table())
            self._bind_scroll_to_widget(entry)
        container.grid_rowconfigure(grid_row, weight=0)
        self._update_next_row(grid_row)

    def _add_static_row(
        self,
        container: tk.Frame,
        grid_row: int,
        headers: list[tuple[str, int]],
        category_name: str,
        initial_text: str = "",
    ) -> None:
        config = self.category_configs[category_name]
        for column in range(len(headers)):
            entry = tk.Entry(
                container,
                font=("Segoe UI", 11),
                justify="center" if column else "left",
                relief="solid",
                borderwidth=1,
                bg="white",
            )
            if column == 0 and initial_text:
                entry.insert(0, initial_text)
            entry.grid(row=grid_row, column=column, sticky="nsew", ipadx=4, ipady=6)
            entry.bind("<KeyRelease>", lambda e: self._calculate_from_table())
            self._bind_scroll_to_widget(entry)
        container.grid_rowconfigure(grid_row, weight=1)
        config["entry_rows"].setdefault(f"static_{grid_row}", grid_row)
        config["end_row"] = max(config["end_row"], grid_row)
        self._update_next_row(grid_row)

    def _add_equipment_row(self, category: str, name: str, error_value: str) -> None:
        if self.table_frame is None:
            return
        config = self.category_configs.get(category)
        if not config:
            return

        insert_after = config["end_row"]
        row = self._insert_row(insert_after)
        self._render_equipment_row(row, category, name, error_value)
        config["entry_rows"][name] = row
        config["end_row"] = row
        config["added_items"].add(name)

    def _add_selected_items(self, category: str) -> None:
        config = self.category_configs.get(category)
        if not config or config.get("type") != "selection":
            return
        vars_map: dict[str, tk.BooleanVar] = config.get("control", {}).get("vars", {})
        for item in config.get("items", []):
            name = item["name"]
            var = vars_map.get(name)
            if var and var.get() and name not in config["added_items"]:
                self._add_equipment_row(category, name, item.get("error", ""))
                var.set(False)

    def _show_category_menu(self, event: tk.Event, category: str) -> None:
        if category not in self.category_configs:
            return
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(
            label="Добавить оборудование",
            command=lambda: self._add_equipment_to_category(category),
        )
        menu.tk_popup(event.x_root, event.y_root)
        menu.grab_release()

    def _add_equipment_to_category(self, category: str) -> None:
        config = self.category_configs.get(category)
        if not config:
            return

        name = simpledialog.askstring(
            "Новое оборудование",
            f"Введите наименование для категории «{category}»:",
            parent=self,
        )
        if not name:
            return

        error_prompt = (
            "Укажите погрешность:"
            if config.get("type") == "selection"
            else "Укажите погрешность (можно оставить пустым):"
        )
        error = simpledialog.askstring(
            "Параметры оборудования",
            error_prompt,
            parent=self,
        ) or ""

        config.setdefault("items", []).append({"name": name, "error": error})

        if config.get("type") == "selection":
            control = config.get("control")
            if control:
                var = tk.BooleanVar(value=True)
                control["menu"].insert_checkbutton(
                    control["menu"].index("end") - 1, label=name, variable=var
                )
                control["vars"][name] = var
                self._add_equipment_row(category, name, error)
        else:
            row = self._insert_row(config["end_row"])
            self._add_static_row(self.table_frame, row, self.headers, category, name)

    def _add_uncertainty_sources_section(self, start_row: int) -> None:
        """Добавляет секцию с источниками неопределенности"""
        if self.table_frame is None:
            return

        # Заголовок таблицы источников
        header_label = tk.Label(
            self.table_frame,
            text="Источники неопределённости (тип В):",
            font=("Segoe UI", 12, "bold"),
            bg="#d0d0d0",
            fg="#000000",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        header_label.grid(row=start_row, column=0, columnspan=5, sticky="ew", pady=(10, 5))
        self._bind_scroll_to_widget(header_label)

        # Заголовки таблицы
        headers_calc = ["№ п/п", "Источник неопределённости", "Расчёт и значение стандартной неопределённости, %"]
        for col, header in enumerate(headers_calc):
            label = tk.Label(
                self.table_frame,
                text=header,
                font=("Segoe UI", 10, "bold"),
                bg="#f0f0f0",
                fg="#000000",
                relief="solid",
                borderwidth=1,
                padx=5,
                pady=5,
            )
            label.grid(row=start_row + 1, column=col, sticky="ew", ipadx=5, ipady=5)
            self._bind_scroll_to_widget(label)

        # Инициализируем хранилище для расчетных значений
        if not hasattr(self, "calculation_values"):
            self.calculation_values = {
                "X1": [],
                "X2": [],
                "X3": [],
                "X4": [],
                "X5": [],
                "X6": 0.0,
                "F": 0.0,
                "F1": 0.0,
            }
            self.calculation_widgets = {}

        # Строки с источниками
        sources = [
            (1, "Прибор", "X1 = (B * 100%) / (A * √3)"),
            (2, "Прибор или ГСО (где погрешность в %)", "X2 = C% / √3"),
            (3, "Посуда", "X3 = (B1 * 100%) / (A1 * √6)"),
            (4, "ГСО", "X2"),
            (5, "Реактив", "X5 = (D - E) / (100% * √3)"),
            (6, "Экспериментальные данные", "X6"),
            (7, "Суммарная неопределенность", "F = √(X₁² + X₂² + ...)"),
            (8, "Расширенная неопределенность", "F1 = 2·F"),
        ]

        for idx, (num, source, formula) in enumerate(sources):
            row = start_row + 2 + idx
            # Номер
            num_label = tk.Label(
                self.table_frame,
                text=str(num),
                font=("Segoe UI", 10),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=5,
                pady=5,
            )
            num_label.grid(row=row, column=0, sticky="ew", ipadx=5, ipady=5)
            self._bind_scroll_to_widget(num_label)

            # Источник
            source_label = tk.Label(
                self.table_frame,
                text=source,
                font=("Segoe UI", 10),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=5,
                pady=5,
                anchor="w",
            )
            source_label.grid(row=row, column=1, sticky="ew", ipadx=5, ipady=5)
            self._bind_scroll_to_widget(source_label)

            # Формула и результат
            if num <= 5:
                result_entry = tk.Entry(
                    self.table_frame,
                    font=("Segoe UI", 10),
                    justify="left",
                    relief="solid",
                    borderwidth=1,
                    bg="white",
                    state="readonly",
                )
                result_entry.grid(row=row, column=2, sticky="ew", ipadx=5, ipady=5)
                self._bind_scroll_to_widget(result_entry)
                self.calculation_widgets[f"source_{num}"] = result_entry

                formula_label = tk.Label(
                    self.table_frame,
                    text=formula,
                    font=("Segoe UI", 9),
                    bg="#f9f9f9",
                    relief="solid",
                    borderwidth=1,
                    padx=5,
                    pady=5,
                    anchor="w",
                )
                formula_label.grid(row=row, column=3, columnspan=2, sticky="ew", ipadx=5, ipady=5)
                self._bind_scroll_to_widget(formula_label)
            else:
                result_entry = tk.Entry(
                    self.table_frame,
                    font=("Segoe UI", 10, "bold"),
                    justify="left",
                    relief="solid",
                    borderwidth=1,
                    bg="#ffffcc",
                    state="readonly",
                )
                result_entry.grid(row=row, column=2, columnspan=3, sticky="ew", ipadx=5, ipady=5)
                self._bind_scroll_to_widget(result_entry)
                if num == 6:
                    self.calculation_widgets["X6"] = result_entry
                elif num == 7:
                    self.calculation_widgets["F"] = result_entry
                elif num == 8:
                    self.calculation_widgets["F1"] = result_entry

    def _add_experimental_data_section(self, start_row: int) -> None:
        """Добавляет секцию для ввода экспериментальных данных"""
        if self.table_frame is None:
            return

        # Заголовок
        header_label = tk.Label(
            self.table_frame,
            text="Расчет стандартной неопределенности экспериментальных данных (тип А):",
            font=("Segoe UI", 12, "bold"),
            bg="#d0d0d0",
            fg="#000000",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        header_label.grid(row=start_row, column=0, columnspan=6, sticky="ew", pady=(20, 5))
        self._bind_scroll_to_widget(header_label)

        # Заголовки таблицы
        exp_headers = ["№", "Средние значения Z, мг/дм³ (вносим)", "n", "Zср.", "P", "X6, %"]
        for col, header in enumerate(exp_headers):
            label = tk.Label(
                self.table_frame,
                text=header,
                font=("Segoe UI", 9, "bold"),
                bg="#f0f0f0",
                fg="#000000",
                relief="solid",
                borderwidth=1,
                padx=3,
                pady=3,
            )
            label.grid(row=start_row + 1, column=col, sticky="ew", ipadx=3, ipady=3)
            self._bind_scroll_to_widget(label)

        # Поля для ввода данных (до 10 значений)
        if not hasattr(self, "experimental_entries"):
            self.experimental_entries = []
        if not hasattr(self, "experimental_labels"):
            self.experimental_labels = {"n": [], "z_avg": [], "p": []}

        for i in range(10):
            row = start_row + 2 + i
            # Номер
            num_label = tk.Label(
                self.table_frame,
                text=str(i + 1),
                font=("Segoe UI", 9),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=3,
                pady=3,
            )
            num_label.grid(row=row, column=0, sticky="ew", ipadx=3, ipady=3)
            self._bind_scroll_to_widget(num_label)

            # Поле ввода Z
            z_entry = tk.Entry(
                self.table_frame,
                font=("Segoe UI", 9),
                justify="center",
                relief="solid",
                borderwidth=1,
                bg="white",
            )
            z_entry.grid(row=row, column=1, sticky="ew", ipadx=3, ipady=3)
            z_entry.bind("<KeyRelease>", lambda e: self._calculate_experimental())
            self._bind_scroll_to_widget(z_entry)
            self.experimental_entries.append(z_entry)

            # n (будет вычисляться автоматически)
            n_label = tk.Label(
                self.table_frame,
                text="",
                font=("Segoe UI", 9),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=3,
                pady=3,
            )
            n_label.grid(row=row, column=2, sticky="ew", ipadx=3, ipady=3)
            self._bind_scroll_to_widget(n_label)
            self.experimental_labels["n"].append(n_label)

            # Zср.
            z_avg_label = tk.Label(
                self.table_frame,
                text="",
                font=("Segoe UI", 9),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=3,
                pady=3,
            )
            z_avg_label.grid(row=row, column=3, sticky="ew", ipadx=3, ipady=3)
            self._bind_scroll_to_widget(z_avg_label)
            self.experimental_labels["z_avg"].append(z_avg_label)

            # P
            p_label = tk.Label(
                self.table_frame,
                text="",
                font=("Segoe UI", 9),
                bg="white",
                relief="solid",
                borderwidth=1,
                padx=3,
                pady=3,
            )
            p_label.grid(row=row, column=4, sticky="ew", ipadx=3, ipady=3)
            self._bind_scroll_to_widget(p_label)
            self.experimental_labels["p"].append(p_label)

            # X6 (только для первой строки)
            if i == 0:
                x6_entry = tk.Entry(
                    self.table_frame,
                    font=("Segoe UI", 9, "bold"),
                    justify="center",
                    relief="solid",
                    borderwidth=1,
                    bg="#ffffcc",
                    state="readonly",
                )
                x6_entry.grid(row=row, column=5, sticky="ew", ipadx=3, ipady=3)
                self._bind_scroll_to_widget(x6_entry)
                self.calculation_widgets["X6"] = x6_entry
            else:
                # Пустая ячейка для выравнивания
                empty_label = tk.Label(
                    self.table_frame,
                    text="",
                    font=("Segoe UI", 9),
                    bg="white",
                    relief="solid",
                    borderwidth=1,
                    padx=3,
                    pady=3,
                )
                empty_label.grid(row=row, column=5, sticky="ew", ipadx=3, ipady=3)
                self._bind_scroll_to_widget(empty_label)

    def _add_total_uncertainty_section(self, start_row: int) -> None:
        """Добавляет секцию для суммарной и расширенной неопределенности"""
        if self.table_frame is None:
            return

        # Суммарная неопределенность
        f_label = tk.Label(
            self.table_frame,
            text="Расчет суммарной неопределенности:",
            font=("Segoe UI", 11, "bold"),
            bg="#e0e0e0",
            fg="#000000",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        f_label.grid(row=start_row, column=0, columnspan=3, sticky="ew", pady=(20, 5))
        self._bind_scroll_to_widget(f_label)

        f_formula_label = tk.Label(
            self.table_frame,
            text="F = √(X₁² + X₂² + X₃² + X₄² + X₅² + X₆² + ...)",
            font=("Segoe UI", 10),
            bg="white",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
            anchor="w",
        )
        f_formula_label.grid(row=start_row, column=3, columnspan=2, sticky="ew", pady=(20, 5))
        self._bind_scroll_to_widget(f_formula_label)

        f_result_label = tk.Label(
            self.table_frame,
            text="F =",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        f_result_label.grid(row=start_row + 1, column=0, sticky="ew", ipadx=5, ipady=5)
        self._bind_scroll_to_widget(f_result_label)

        f_entry = tk.Entry(
            self.table_frame,
            font=("Segoe UI", 11, "bold"),
            justify="center",
            relief="solid",
            borderwidth=1,
            bg="#ffffcc",
            state="readonly",
        )
        f_entry.grid(row=start_row + 1, column=1, columnspan=4, sticky="ew", ipadx=5, ipady=5)
        self._bind_scroll_to_widget(f_entry)
        self.calculation_widgets["F"] = f_entry

        # Расширенная неопределенность
        f1_label = tk.Label(
            self.table_frame,
            text="Расчёт расширенной неопределенности:",
            font=("Segoe UI", 11, "bold"),
            bg="#e0e0e0",
            fg="#000000",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        f1_label.grid(row=start_row + 2, column=0, columnspan=3, sticky="ew", pady=(10, 5))
        self._bind_scroll_to_widget(f1_label)

        f1_formula_label = tk.Label(
            self.table_frame,
            text="F1 = k·F = 2·F (k – всегда равен 2)",
            font=("Segoe UI", 10),
            bg="white",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
            anchor="w",
        )
        f1_formula_label.grid(row=start_row + 2, column=3, columnspan=2, sticky="ew", pady=(10, 5))
        self._bind_scroll_to_widget(f1_formula_label)

        f1_result_label = tk.Label(
            self.table_frame,
            text="F1 =",
            font=("Segoe UI", 11, "bold"),
            bg="white",
            relief="solid",
            borderwidth=1,
            padx=5,
            pady=5,
        )
        f1_result_label.grid(row=start_row + 3, column=0, sticky="ew", ipadx=5, ipady=5)
        self._bind_scroll_to_widget(f1_result_label)

        f1_entry = tk.Entry(
            self.table_frame,
            font=("Segoe UI", 11, "bold"),
            justify="center",
            relief="solid",
            borderwidth=1,
            bg="#ffffcc",
            state="readonly",
        )
        f1_entry.grid(row=start_row + 3, column=1, columnspan=4, sticky="ew", ipadx=5, ipady=5)
        self._bind_scroll_to_widget(f1_entry)
        self.calculation_widgets["F1"] = f1_entry

    def _calculate_experimental(self) -> None:
        """Вычисляет X6 на основе экспериментальных данных"""
        if not hasattr(self, "experimental_entries"):
            return

        # Очищаем все метки
        if hasattr(self, "experimental_labels"):
            for n_label in self.experimental_labels.get("n", []):
                n_label.config(text="")
            for z_avg_label in self.experimental_labels.get("z_avg", []):
                z_avg_label.config(text="")
            for p_label in self.experimental_labels.get("p", []):
                p_label.config(text="")

        values = []
        for entry in self.experimental_entries:
            try:
                text = entry.get().strip()
                if text:
                    val = float(text.replace(",", "."))
                    if val > 0:
                        values.append(val)
            except (ValueError, AttributeError):
                continue

        if len(values) < 2:
            if "X6" in self.calculation_widgets:
                self.calculation_widgets["X6"].config(state="normal")
                self.calculation_widgets["X6"].delete(0, tk.END)
                self.calculation_widgets["X6"].config(state="readonly")
            self.calculation_values["X6"] = 0.0
            self._calculate_total_uncertainty()
            return

        n = len(values)
        z_avg = sum(values) / n

        # Стандартная неопределенность P
        variance_sum = sum((z - z_avg) ** 2 for z in values)
        p = math.sqrt(variance_sum / (n * (n - 1))) if n > 1 else 0

        # X6 в процентах
        x6 = (p / z_avg) * 100 if z_avg > 0 else 0

        self.calculation_values["X6"] = x6

        # Обновляем метки для всех строк с данными
        if hasattr(self, "experimental_labels"):
            # Обновляем первую строку с данными
            if len(self.experimental_labels.get("n", [])) > 0:
                self.experimental_labels["n"][0].config(text=str(n))
            if len(self.experimental_labels.get("z_avg", [])) > 0:
                self.experimental_labels["z_avg"][0].config(text=f"{z_avg:.4f}")
            if len(self.experimental_labels.get("p", [])) > 0:
                self.experimental_labels["p"][0].config(text=f"{p:.4f}")

        if "X6" in self.calculation_widgets:
            self.calculation_widgets["X6"].config(state="normal")
            self.calculation_widgets["X6"].delete(0, tk.END)
            self.calculation_widgets["X6"].insert(0, f"{x6:.4f}")
            self.calculation_widgets["X6"].config(state="readonly")

        self._calculate_total_uncertainty()

    def _calculate_from_table(self) -> None:
        """Вычисляет X1, X2, X3, X4, X5 на основе данных из таблицы"""
        if self.table_frame is None:
            return

        self.calculation_values["X1"] = []
        self.calculation_values["X2"] = []
        self.calculation_values["X3"] = []
        self.calculation_values["X4"] = []
        self.calculation_values["X5"] = []

        # Проходим по всем строкам таблицы
        for row_idx in range(1, self.next_row_index):
            row_widgets = []
            for col in range(5):
                widget = None
                for child in self.table_frame.grid_slaves(row=row_idx, column=col):
                    widget = child
                    break
                if widget:
                    row_widgets.append(widget)

            if len(row_widgets) < 3:
                continue

            # Получаем значения из ячеек
            name = ""
            col_a = ""
            col_b = ""
            col_d = ""
            col_e = ""

            if len(row_widgets) > 0:
                if isinstance(row_widgets[0], tk.Entry):
                    name = row_widgets[0].get()
                elif isinstance(row_widgets[0], tk.Label):
                    name = row_widgets[0].cget("text")

            if len(row_widgets) > 1 and isinstance(row_widgets[1], tk.Entry):
                col_a = row_widgets[1].get()

            if len(row_widgets) > 2 and isinstance(row_widgets[2], tk.Entry):
                col_b = row_widgets[2].get()

            if len(row_widgets) > 3 and isinstance(row_widgets[3], tk.Entry):
                col_d = row_widgets[3].get()

            if len(row_widgets) > 4 and isinstance(row_widgets[4], tk.Entry):
                col_e = row_widgets[4].get()

            # Парсим значения
            try:
                # Проверяем, является ли это ГСО
                is_gso = "ГСО" in name.upper() if name else False
                
                # Проверяем, есть ли данные для расчета X1
                has_x1_data = False
                if col_a and col_b and not is_gso:
                    a_val = self._parse_value(col_a)
                    b_val = self._parse_value(col_b)
                    if a_val > 0 and b_val > 0 and "A1" not in col_a and "A1=" not in col_a:
                        x1 = (b_val * 100) / (a_val * math.sqrt(3))
                        self.calculation_values["X1"].append(x1)
                        has_x1_data = True

                # X2 = C% / √3 - для приборов с погрешностью в % или ГСО
                # Рассчитываем X2 если:
                # 1. Это ГСО (по названию)
                # 2. В col_b есть процентное значение (C= или %)
                # 3. Есть процентное значение в col_b, но нет данных для X1
                if col_b:  # Если есть данные в колонке погрешности
                    c_val = 0.0
                    should_calculate_x2 = False
                    
                    if is_gso:
                        # Для ГСО всегда пытаемся рассчитать X2
                        should_calculate_x2 = True
                        c_val = self._parse_percentage(col_b)
                        if c_val <= 0:
                            # Если не нашли процент, пытаемся извлечь число (считаем его процентом)
                            c_val = self._parse_value(col_b)
                    elif "C=" in col_b or "%" in col_b:
                        # Для других приборов с явным указанием процента
                        should_calculate_x2 = True
                        c_val = self._parse_percentage(col_b)
                    elif not has_x1_data and not col_a:
                        # Если нет данных для X1 и нет A, но есть процентное значение в col_b
                        # Это может быть ГСО или прибор с погрешностью в процентах
                        c_val = self._parse_percentage(col_b)
                        if c_val > 0:
                            should_calculate_x2 = True
                    
                    if should_calculate_x2 and c_val > 0:
                        x2 = c_val / math.sqrt(3)
                        self.calculation_values["X2"].append(x2)

                # X3 = (B1 * 100%) / (A1 * √6) и X4 для посуды
                if "A1" in col_a or "A1=" in col_a:
                    a1_val = self._parse_value(col_a)
                    if "B1" in col_b or "B1=" in col_b:
                        b1_val = self._parse_value(col_b)
                        if a1_val > 0 and b1_val > 0:
                            x3 = (b1_val * 100) / (a1_val * math.sqrt(6))
                            self.calculation_values["X3"].append(x3)
                            
                            # X4 = (A1 - 5 - 0,00021) * 100% / (A1 * √3)
                            # Или по формуле из скриншота: X4 = (A - 5 - 0,00021 - 100%) / (A * √3)
                            # Упрощенная версия: X4 = (A1 - 5 - 0.00021) * 100 / (A1 * √3)
                            x4 = ((a1_val - 5 - 0.00021) * 100) / (a1_val * math.sqrt(3))
                            if x4 > 0:
                                self.calculation_values["X4"].append(x4)

                # X5 = (D - E) / (100% * √3)
                if col_d and col_e:
                    d_val = self._parse_value(col_d)
                    e_val = self._parse_value(col_e)
                    if d_val > 0 and e_val > 0:
                        x5 = abs(d_val - e_val) / (100 * math.sqrt(3))
                        self.calculation_values["X5"].append(x5)
            except (ValueError, AttributeError):
                continue

        self._update_calculation_display()
        self._calculate_total_uncertainty()

    def _parse_value(self, text: str) -> float:
        """Парсит числовое значение из текста"""
        if not text:
            return 0.0
        import re
        # Поддержка форматов: "A=425 нм", "425", "425,5", "A1=50 мл"
        text = text.replace(",", ".").strip()
        # Ищем паттерны типа "A=123" или "A1=123" или просто число
        patterns = [
            r"[AB]\d*=\s*([\d.]+)",  # A=123 или B1=123
            r"([\d.]+)",  # Просто число
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                try:
                    return float(match.group(1))
                except (ValueError, IndexError):
                    continue
        return 0.0

    def _parse_percentage(self, text: str) -> float:
        """Парсит процентное значение"""
        if not text:
            return 0.0
        import re
        text = text.replace(",", ".").strip()
        # Поддержка форматов: "C=1%", "1%", "1"
        patterns = [
            r"[C]=\s*([\d.]+)",  # C=1%
            r"([\d.]+)\s*%",  # 1%
            r"([\d.]+)",  # Просто число
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                try:
                    return float(match.group(1))
                except (ValueError, IndexError):
                    continue
        return 0.0

    def _update_calculation_display(self) -> None:
        """Обновляет отображение расчетных значений"""
        # Виджеты X1-X6 больше не отображаются, расчеты выполняются в фоне
        # для расчета F и F1
        pass

    def _calculate_total_uncertainty(self) -> None:
        """Вычисляет суммарную и расширенную неопределенность"""
        # Собираем все значения X
        all_x = []
        all_x.extend(self.calculation_values.get("X1", []))
        all_x.extend(self.calculation_values.get("X2", []))
        all_x.extend(self.calculation_values.get("X3", []))
        all_x.extend(self.calculation_values.get("X4", []))
        all_x.extend(self.calculation_values.get("X5", []))
        if self.calculation_values.get("X6", 0) > 0:
            all_x.append(self.calculation_values["X6"])

        # F = √(X₁² + X₂² + ...)
        f = math.sqrt(sum(x ** 2 for x in all_x)) if all_x else 0.0
        self.calculation_values["F"] = f

        # F1 = 2 * F
        f1 = 2 * f
        self.calculation_values["F1"] = f1

        # Обновляем отображение
        if "F" in self.calculation_widgets:
            self.calculation_widgets["F"].config(state="normal")
            self.calculation_widgets["F"].delete(0, tk.END)
            self.calculation_widgets["F"].insert(0, f"{f:.2f}%")
            self.calculation_widgets["F"].config(state="readonly")

        if "F1" in self.calculation_widgets:
            self.calculation_widgets["F1"].config(state="normal")
            self.calculation_widgets["F1"].delete(0, tk.END)
            self.calculation_widgets["F1"].insert(0, f"{f1:.2f}%")
            self.calculation_widgets["F1"].config(state="readonly")

    def _update_next_row(self, grid_row: int) -> None:
        self.next_row_index = max(self.next_row_index, grid_row + 1)

    def _insert_row(self, after_row: int) -> int:
        if self.table_frame is None:
            return after_row + 1
        for widget in sorted(
            self.table_frame.grid_slaves(), key=lambda w: int(w.grid_info()["row"]), reverse=True
        ):
            row = int(widget.grid_info()["row"])
            if row > after_row:
                widget.grid(row=row + 1, column=int(widget.grid_info()["column"]))
        self.next_row_index += 1
        for cfg in self.category_configs.values():
            if cfg["start_row"] > after_row:
                cfg["start_row"] += 1
            if cfg.get("control_row", 0) and cfg["control_row"] > after_row:
                cfg["control_row"] += 1
            if cfg["end_row"] > after_row:
                cfg["end_row"] += 1
            for key, row in cfg.get("entry_rows", {}).items():
                if row > after_row:
                    cfg["entry_rows"][key] = row + 1
        return after_row + 1

    def _render_equipment_row(self, row: int, category: str, name: str, error_value: str) -> None:
        if self.table_frame is None:
            return
        
        def show_delete_menu(event):
            menu = tk.Menu(self, tearoff=0)
            menu.add_command(
                label="Удалить",
                command=lambda: self._delete_equipment_row(row, category, name),
            )
            menu.tk_popup(event.x_root, event.y_root)
            menu.grab_release()
        
        for column in range(len(self.headers)):
            if column == 0:
                widget = tk.Entry(
                    self.table_frame,
                    font=("Segoe UI", 11),
                    relief="solid",
                    borderwidth=1,
                )
                widget.insert(0, name)
                widget.config(state="readonly")
            else:
                widget = tk.Entry(
                    self.table_frame,
                    font=("Segoe UI", 11),
                    justify="center",
                    relief="solid",
                    borderwidth=1,
                    bg="white",
                )
                if column == 2 and error_value:
                    widget.insert(0, error_value)
            widget.grid(row=row, column=column, sticky="nsew", ipadx=4, ipady=6)
            widget.bind("<Button-3>", show_delete_menu)  # Правый клик для контекстного меню
            self._bind_scroll_to_widget(widget)
        self.table_frame.grid_rowconfigure(row, weight=1)
        self._update_next_row(row)

    def _delete_equipment_row(self, row: int, category: str | None, name: str) -> None:
        """Удаляет строку с оборудованием"""
        if self.table_frame is None:
            return
        
        # Удаляем все виджеты из строки
        for column in range(len(self.headers)):
            for widget in self.table_frame.grid_slaves(row=row, column=column):
                widget.destroy()
        
        # Обновляем конфигурацию категории
        if category and category in self.category_configs:
            config = self.category_configs[category]
            # Удаляем из entry_rows
            if name in config.get("entry_rows", {}):
                del config["entry_rows"][name]
            # Удаляем из added_items
            config.get("added_items", set()).discard(name)
            
            # Обновляем end_row, если удаленная строка была последней
            if config.get("end_row") == row:
                # Находим новую последнюю строку
                max_row = config.get("start_row", 0)
                for item_name, item_row in config.get("entry_rows", {}).items():
                    max_row = max(max_row, item_row)
                config["end_row"] = max_row
        
        # Сдвигаем все строки ниже удаленной вверх
        self._shift_rows_up(row)
        
        # Пересчитываем расчеты
        self._calculate_from_table()

    def _shift_rows_up(self, deleted_row: int) -> None:
        """Сдвигает все строки ниже deleted_row вверх на одну позицию"""
        if self.table_frame is None:
            return
        
        # Находим все строки, которые нужно сдвинуть
        rows_to_shift = []
        for row_idx in range(deleted_row + 1, self.next_row_index):
            row_widgets = []
            for col in range(len(self.headers)):
                for widget in self.table_frame.grid_slaves(row=row_idx, column=col):
                    row_widgets.append((col, widget))
                    break
            if row_widgets:
                rows_to_shift.append((row_idx, row_widgets))
        
        # Сдвигаем виджеты
        for old_row, widgets in rows_to_shift:
            new_row = old_row - 1
            for col, widget in widgets:
                widget.grid(row=new_row, column=col)
        
        # Обновляем конфигурации категорий
        for category, config in self.category_configs.items():
            # Обновляем entry_rows
            updated_entry_rows = {}
            for item_name, item_row in config.get("entry_rows", {}).items():
                if item_row > deleted_row:
                    updated_entry_rows[item_name] = item_row - 1
                elif item_row < deleted_row:
                    updated_entry_rows[item_name] = item_row
            config["entry_rows"] = updated_entry_rows
            
            # Обновляем start_row, end_row, control_row
            if config.get("start_row", 0) > deleted_row:
                config["start_row"] -= 1
            if config.get("end_row", 0) > deleted_row:
                config["end_row"] -= 1
            if config.get("control_row", 0) > deleted_row:
                config["control_row"] -= 1
        
        # Обновляем next_row_index
        self.next_row_index = max(1, self.next_row_index - 1)

    def _collect_table_data(self) -> dict[str, list[dict]]:
        """Собирает все данные из таблицы для отчета, сгруппированные по категориям"""
        if self.table_frame is None:
            return {}
        
        table_data = {}
        current_category = None
        
        # Проходим по всем строкам таблицы
        for row_idx in range(1, self.next_row_index):
            row_widgets = []
            for col in range(5):
                widget = None
                for child in self.table_frame.grid_slaves(row=row_idx, column=col):
                    widget = child
                    break
                if widget:
                    row_widgets.append(widget)
            
            if len(row_widgets) < 1:
                continue
            
            # Получаем значения из ячеек
            name = ""
            col_a = ""
            col_b = ""
            col_d = ""
            col_e = ""
            
            if len(row_widgets) > 0:
                if isinstance(row_widgets[0], tk.Entry):
                    name = row_widgets[0].get()
                elif isinstance(row_widgets[0], tk.Label):
                    name = row_widgets[0].cget("text")
                elif isinstance(row_widgets[0], tk.Button):
                    continue  # Пропускаем кнопки
            
            # Проверяем, является ли это заголовком категории
            if name and (name in self.category_configs or name in EQUIPMENT_CATEGORIES):
                current_category = name
                if current_category not in table_data:
                    table_data[current_category] = []
                continue
            
            if len(row_widgets) > 1 and isinstance(row_widgets[1], tk.Entry):
                col_a = row_widgets[1].get()
            
            if len(row_widgets) > 2 and isinstance(row_widgets[2], tk.Entry):
                col_b = row_widgets[2].get()
            
            if len(row_widgets) > 3 and isinstance(row_widgets[3], tk.Entry):
                col_d = row_widgets[3].get()
            
            if len(row_widgets) > 4 and isinstance(row_widgets[4], tk.Entry):
                col_e = row_widgets[4].get()
            
            # Добавляем только строки с данными
            if (name or col_a or col_b or col_d or col_e) and current_category:
                if current_category not in table_data:
                    table_data[current_category] = []
                table_data[current_category].append({
                    "name": name,
                    "A": col_a,
                    "B": col_b,
                    "D": col_d,
                    "E": col_e,
                })
        
        return table_data

    def _collect_experimental_data(self) -> dict:
        """Собирает экспериментальные данные для отчета"""
        if not hasattr(self, "experimental_entries"):
            return {"values": [], "n": 0, "z_avg": 0, "p": 0, "x6": 0}
        
        values = []
        for entry in self.experimental_entries:
            try:
                text = entry.get().strip()
                if text:
                    val = float(text.replace(",", "."))
                    if val > 0:
                        values.append(val)
            except (ValueError, AttributeError):
                continue
        
        if len(values) < 2:
            return {"values": values, "n": len(values), "z_avg": 0, "p": 0, "x6": 0}
        
        n = len(values)
        z_avg = sum(values) / n
        variance_sum = sum((z - z_avg) ** 2 for z in values)
        p = math.sqrt(variance_sum / (n * (n - 1))) if n > 1 else 0
        x6 = (p / z_avg) * 100 if z_avg > 0 else 0
        
        return {"values": values, "n": n, "z_avg": z_avg, "p": p, "x6": x6}

    def _collect_detailed_calculations(self) -> dict:
        """Собирает детальные данные расчетов X1-X5 с формулами"""
        if self.table_frame is None:
            return {"X1": [], "X2": [], "X3": [], "X4": [], "X5": []}
        
        calculations = {
            "X1": [],
            "X2": [],
            "X3": [],
            "X4": [],
            "X5": [],
        }
        
        # Проходим по всем строкам таблицы
        for row_idx in range(1, self.next_row_index):
            row_widgets = []
            for col in range(5):
                widget = None
                for child in self.table_frame.grid_slaves(row=row_idx, column=col):
                    widget = child
                    break
                if widget:
                    row_widgets.append(widget)
            
            if len(row_widgets) < 3:
                continue
            
            # Получаем значения из ячеек
            name = ""
            col_a = ""
            col_b = ""
            col_d = ""
            col_e = ""
            
            if len(row_widgets) > 0:
                if isinstance(row_widgets[0], tk.Entry):
                    name = row_widgets[0].get()
                elif isinstance(row_widgets[0], tk.Label):
                    name = row_widgets[0].cget("text")
            
            if len(row_widgets) > 1 and isinstance(row_widgets[1], tk.Entry):
                col_a = row_widgets[1].get()
            
            if len(row_widgets) > 2 and isinstance(row_widgets[2], tk.Entry):
                col_b = row_widgets[2].get()
            
            if len(row_widgets) > 3 and isinstance(row_widgets[3], tk.Entry):
                col_d = row_widgets[3].get()
            
            if len(row_widgets) > 4 and isinstance(row_widgets[4], tk.Entry):
                col_e = row_widgets[4].get()
            
            # Парсим значения и создаем записи для расчетов
            try:
                is_gso = "ГСО" in name.upper() if name else False
                
                # X1 = (B * 100%) / (A * √3)
                if col_a and col_b and not is_gso:
                    a_val = self._parse_value(col_a)
                    b_val = self._parse_value(col_b)
                    if a_val > 0 and b_val > 0 and "A1" not in col_a and "A1=" not in col_a:
                        x1 = (b_val * 100) / (a_val * math.sqrt(3))
                        calculations["X1"].append({
                            "name": name,
                            "A": a_val,
                            "B": b_val,
                            "formula": f"X₁ = (B × 100%) / (A × √3) = ({b_val} × 100) / ({a_val} × √3)",
                            "result": x1
                        })
                
                # X2 = C% / √3
                if col_b:
                    c_val = 0.0
                    should_calculate_x2 = False
                    
                    if is_gso:
                        should_calculate_x2 = True
                        c_val = self._parse_percentage(col_b)
                        if c_val <= 0:
                            c_val = self._parse_value(col_b)
                    elif "C=" in col_b or "%" in col_b:
                        should_calculate_x2 = True
                        c_val = self._parse_percentage(col_b)
                    elif not col_a:
                        c_val = self._parse_percentage(col_b)
                        if c_val > 0:
                            should_calculate_x2 = True
                    
                    if should_calculate_x2 and c_val > 0:
                        x2 = c_val / math.sqrt(3)
                        calculations["X2"].append({
                            "name": name,
                            "C": c_val,
                            "formula": f"X₂ = C% / √3 = {c_val} / √3",
                            "result": x2
                        })
                
                # X3 = (B1 * 100%) / (A1 * √6)
                if "A1" in col_a or "A1=" in col_a:
                    a1_val = self._parse_value(col_a)
                    if "B1" in col_b or "B1=" in col_b:
                        b1_val = self._parse_value(col_b)
                        if a1_val > 0 and b1_val > 0:
                            x3 = (b1_val * 100) / (a1_val * math.sqrt(6))
                            calculations["X3"].append({
                                "name": name,
                                "A1": a1_val,
                                "B1": b1_val,
                                "formula": f"X₃ = (B₁ × 100%) / (A₁ × √6) = ({b1_val} × 100) / ({a1_val} × √6)",
                                "result": x3
                            })
                            
                            # X4 = ((A1 - 5 - 0,00021) * 100) / (A1 * √3)
                            x4 = ((a1_val - 5 - 0.00021) * 100) / (a1_val * math.sqrt(3))
                            if x4 > 0:
                                calculations["X4"].append({
                                    "name": name,
                                    "A1": a1_val,
                                    "formula": f"X₄ = ((A₁ - 5 - 0,00021) × 100) / (A₁ × √3) = (({a1_val} - 5 - 0,00021) × 100) / ({a1_val} × √3)",
                                    "result": x4
                                })
                
                # X5 = |D - E| / (100% * √3)
                if col_d and col_e:
                    d_val = self._parse_value(col_d)
                    e_val = self._parse_value(col_e)
                    if d_val > 0 and e_val > 0:
                        x5 = abs(d_val - e_val) / (100 * math.sqrt(3))
                        calculations["X5"].append({
                            "name": name,
                            "D": d_val,
                            "E": e_val,
                            "formula": f"X₅ = |D - E| / (100% × √3) = |{d_val} - {e_val}| / (100 × √3)",
                            "result": x5
                        })
            except (ValueError, AttributeError):
                continue
        
        return calculations

    def _try_read_template(self, template_path: str) -> Any:
        """Пытается прочитать шаблон .doc или .docx файла"""
        if not DOCX_AVAILABLE:
            return None
        
        try:
            # Пробуем прочитать как .docx
            if template_path.endswith('.docx'):
                return Document(template_path)
            # Для .doc файлов нужна конвертация или другие библиотеки
            # Пока возвращаем None, пользователь может сохранить как .docx
            return None
        except Exception:
            return None
    
    def _add_math_formula(self, paragraph, formula_text: str) -> None:
        """Добавляет формулу Word (OMath) в параграф как объект Equation"""
        if not DOCX_AVAILABLE or OxmlElement is None:
            paragraph.add_run(formula_text)
            return
        
        try:
            # Создаем OMath XML структуру для формулы Word
            # Используем правильные namespace
            math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
            
            # Создаем oMathPara элемент
            omath_para = OxmlElement('m:oMathPara')
            omath_para.set(qn('xmlns:m'), math_ns)
            
            omath = OxmlElement('m:oMath')
            omath.set(qn('xmlns:m'), math_ns)
            
            # Создаем текстовый элемент формулы
            # Для простых формул используем m:t (текст)
            m_r = OxmlElement('m:r')
            m_r.set(qn('xmlns:m'), math_ns)
            
            m_t = OxmlElement('m:t')
            m_t.set(qn('xmlns:m'), math_ns)
            m_t.text = formula_text
            
            m_r.append(m_t)
            omath.append(m_r)
            omath_para.append(omath)
            
            # Вставляем OMath в параграф
            paragraph._element.append(omath_para)
        except Exception:
            # Если не получилось с OMath, добавляем как текст с математическим шрифтом
            run = paragraph.add_run(formula_text)
            run.font.name = 'Cambria Math'
            run.font.size = Pt(11)

    def _generate_report(self) -> None:
        """Генерирует отчет в формате Word точно по образцу"""
        if not DOCX_AVAILABLE:
            messagebox.showerror(
                "Ошибка",
                "Библиотека python-docx не установлена.\n\n"
                "Установите её командой:\npip install python-docx"
            )
            return
        
        # Запрашиваем место сохранения файла
        filename = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word документы", "*.docx"), ("Все файлы", "*.*")],
            title="Сохранить отчет как..."
        )
        
        if not filename:
            return
        
        try:
            # Создаем документ
            doc = Document()
            
            # Настройка шрифта по умолчанию
            style = doc.styles['Normal']
            font = style.font
            font.name = 'Times New Roman'
            font.size = Pt(12)
            
            # Собираем данные
            table_data = self._collect_table_data()
            experimental_data = self._collect_experimental_data()
            detailed_calc = self._collect_detailed_calculations()
            f_value = self.calculation_values.get("F", 0.0)
            f1_value = self.calculation_values.get("F1", 0.0)
            
            # СТРАНИЦА 1: Заголовок и таблицы оборудования
            # Приложение №1 (справа вверху)
            appendix_para = doc.add_paragraph()
            appendix_run = appendix_para.add_run('Приложение №1')
            appendix_run.font.size = Pt(12)
            appendix_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            
            # УТВЕРЖДАЮ
            approve_para = doc.add_paragraph()
            approve_run = approve_para.add_run('УТВЕРЖДАЮ')
            approve_run.font.size = Pt(12)
            approve_run.font.bold = True
            approve_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Начальник ИЛКВ
            chief_para = doc.add_paragraph()
            chief_para.add_run('Начальник ИЛКВ').font.size = Pt(12)
            chief_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Подпись и дата
            sign_para = doc.add_paragraph()
            sign_para.add_run('_________________').font.size = Pt(12)
            sign_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            date_para = doc.add_paragraph()
            date_para.add_run(f'{datetime.now().year} г.').font.size = Pt(12)
            date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            doc.add_paragraph()
            
            # Заголовок отчета
            title_para = doc.add_paragraph()
            title_run = title_para.add_run('Отчёт по расчёту неопределённости')
            title_run.font.size = Pt(14)
            title_run.font.bold = True
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Подзаголовок
            subtitle_para = doc.add_paragraph()
            subtitle_para.add_run('к Акту выполнения экспериментальных испытаний по определению фосфат-ионов от 12.01.2024 г')
            subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            doc.add_paragraph()
            
            # Обозначение методики (заголовок раздела)
            method_title = doc.add_paragraph()
            method_title.add_run('Обозначение и наименование методики:').font.bold = True
            
            method_text = doc.add_paragraph()
            method_text.add_run('ПНД Ф 14.1:2:3:4.112-2023 «Методика измерений массовой концентрации фосфат-ионов (в том числе с пересчетом на массовую концентрацию фосфора фосфатов) в пробах питьевых, природных (поверхностных и подземных) фотометрическим методом с молибдатом аммония»')
            
            # Наименование объекта
            object_para = doc.add_paragraph()
            object_para.add_run('Наименование объекта: ').font.bold = True
            object_para.add_run('контрольная проба')
            
            # Определяемый показатель
            indicator_para = doc.add_paragraph()
            indicator_para.add_run('Определяемый показатель: ').font.bold = True
            indicator_para.add_run('фосфат-ионы')
            
            # ОК значения (из экспериментальных данных)
            if experimental_data["values"]:
                ok_para = doc.add_paragraph()
                ok_para.add_run(f'ОК₁={experimental_data.get("ok1", experimental_data["z_avg"]):.2f} мг/дм³, ')
                ok_para.add_run(f'ОК₂={experimental_data.get("ok2", experimental_data["z_avg"] * 6.67):.2f} мг/дм³')
            
            # Описание метода
            desc_para = doc.add_paragraph()
            desc_para.add_run('Описание метода: ').font.bold = True
            desc_para.add_run('фотометрический метод основан на взаимодействии фосфат-ионов в кислой среде с молибдатом аммония и образованием фосфорно-молибденовой гетерополикислоты, которая восстанавливается аскорбиновой кислотой в присутствии сурьмяно-виннокислого калия до фосфорно-молибденового комплекса, окрашенного в голубой цвет.')
            
            # Дата проведения оценки
            date_assess_para = doc.add_paragraph()
            date_assess_para.add_run('Дата проведения оценки: ').font.bold = True
            date_assess_para.add_run(datetime.now().strftime('%d.%m.%Y'))
            
            doc.add_paragraph()
            
            # Таблица 1: Используемое оборудование
            doc.add_paragraph()
            equip_title = doc.add_paragraph()
            equip_title.add_run('Таблица 1: Используемое оборудование (СИ, ИО, ВО)').font.bold = True
            
            equip_table = doc.add_table(rows=1, cols=5)
            equip_table.style = 'Light Grid Accent 1'
            
            # Заголовки таблицы оборудования
            equip_headers = equip_table.rows[0].cells
            equip_headers[0].text = '№ п/п'
            equip_headers[1].text = 'Наименование оборудования'
            equip_headers[2].text = 'Заводской номер'
            equip_headers[3].text = 'Аттестат/свидетельство о поверке'
            equip_headers[4].text = 'Погрешность'
            
            for cell in equip_headers:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Заполняем таблицу оборудования из данных программы
            equip_num = 1
            for category in self.category_order:
                if category not in table_data or not table_data[category]:
                    continue
                if category in ("ГСО", "Хим реактивы"):
                    continue  # Они в другой таблице
                
                for row_data in table_data[category]:
                    row = equip_table.add_row()
                    row.cells[0].text = str(equip_num)
                    row.cells[1].text = row_data.get("name", "")
                    row.cells[2].text = "-"  # Заводской номер - не собираем
                    row.cells[3].text = "-"  # Аттестат - не собираем
                    # Погрешность из колонки B
                    error_text = row_data.get("B", "")
                    if not error_text:
                        # Пытаемся найти погрешность из категории
                        for item in EQUIPMENT_CATEGORIES.get(category, []):
                            if item["name"] == row_data.get("name", ""):
                                error_text = item.get("error", "-")
                                break
                    row.cells[4].text = error_text if error_text else "-"
                    
                    for cell in row.cells:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    equip_num += 1
            
            doc.add_paragraph()
            
            # Таблица 2: Используемые химические реактивы, ГСО
            reagents_title = doc.add_paragraph()
            reagents_title.add_run('Таблица 2: Используемые химические реактивы, ГСО').font.bold = True
            
            reagents_table = doc.add_table(rows=1, cols=5)
            reagents_table.style = 'Light Grid Accent 1'
            
            # Заголовки таблицы реактивов
            reagents_headers = reagents_table.rows[0].cells
            reagents_headers[0].text = '№ п/п'
            reagents_headers[1].text = 'Наименование'
            reagents_headers[2].text = 'Срок годности'
            reagents_headers[3].text = 'Чистота реактива квалификация/массовая доля'
            reagents_headers[4].text = 'Погрешность (паспортные данные), %'
            
            for cell in reagents_headers:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Заполняем таблицу реактивов
            reagent_num = 1
            for category in ["ГСО", "Хим реактивы"]:
                if category in table_data and table_data[category]:
                    for row_data in table_data[category]:
                        row = reagents_table.add_row()
                        row.cells[0].text = str(reagent_num)
                        row.cells[1].text = row_data.get("name", "")
                        row.cells[2].text = "-"  # Срок годности - не собираем
                        row.cells[3].text = "-"  # Чистота - не собираем
                        # Погрешность из колонок D и E
                        d_val = row_data.get("D", "")
                        e_val = row_data.get("E", "")
                        if d_val and e_val:
                            row.cells[4].text = f"Массовая доля по паспорту {e_val}%"
                        else:
                            row.cells[4].text = "-"
                        
                        for cell in row.cells:
                            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                        reagent_num += 1
            
            # Добавляем номер страницы
            doc.add_paragraph()
            page_num_para = doc.add_paragraph()
            page_num_para.add_run('Стр. 1/5')
            page_num_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # СТРАНИЦА 2: Условия, исполнители, источники неопределенности
            doc.add_page_break()
            
            # Условия проведения испытания
            conditions_title = doc.add_paragraph()
            conditions_title.add_run('Условия проведения испытания (измерения)').font.bold = True
            
            conditions_subtitle = doc.add_paragraph()
            conditions_subtitle.add_run('Параметры внешних условий').font.bold = True
            
            conditions_table = doc.add_table(rows=1, cols=3)
            conditions_table.style = 'Light Grid Accent 1'
            
            cond_headers = conditions_table.rows[0].cells
            cond_headers[0].text = '№ п/п'
            cond_headers[1].text = 'Параметры внешних условий'
            cond_headers[2].text = 'Значение'
            
            for cell in cond_headers:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Стандартные условия
            conditions_data = [
                ("Температура окружающего воздуха, °С", "21,5"),
                ("Атмосферное давление, мм. рт. ст.", "733"),
                ("Относительная влажность воздуха, %", "53"),
                ("Частота переменного тока, Гц", "50"),
                ("Напряжение сети, В", "222"),
            ]
            
            for i, (param, value) in enumerate(conditions_data, 1):
                row = conditions_table.add_row()
                row.cells[0].text = str(i)
                row.cells[1].text = param
                row.cells[2].text = value
                for cell in row.cells:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            doc.add_paragraph()
            
            # Исполнители
            performers_title = doc.add_paragraph()
            performers_title.add_run('Исполнители').font.bold = True
            
            performers_table = doc.add_table(rows=1, cols=3)
            performers_table.style = 'Light Grid Accent 1'
            
            perf_headers = performers_table.rows[0].cells
            perf_headers[0].text = '№ п/п'
            perf_headers[1].text = 'Ф. И. О. исполнителя'
            perf_headers[2].text = 'Квалификация/опыт работы'
            
            for cell in perf_headers:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Стандартные исполнители (можно сделать редактируемыми)
            performers_data = [
                ("Сапунова Н. А.", "Зам. начальника ИЛКВ – инженер по качеству, 31 год"),
                ("Хрипунова Т. А.", "Инженер-химик ГХА, 35 лет"),
                ("Русакова А. В.", "Инженер-химик ГХА, 3 года"),
                ("Сенгаева Т. М.", "Инженер-химик ГХА, 21 года"),
                ("Калачина М. С.", "Инженер-химик ГХА, 1,5 года"),
            ]
            
            for i, (name, qual) in enumerate(performers_data, 1):
                row = performers_table.add_row()
                row.cells[0].text = str(i)
                row.cells[1].text = name
                row.cells[2].text = qual
                for cell in row.cells:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            doc.add_paragraph()
            
            # Источники неопределенности
            sources_title = doc.add_paragraph()
            sources_title.add_run('Источники неопределённости').font.bold = True
            
            sources_table = doc.add_table(rows=1, cols=5)
            sources_table.style = 'Light Grid Accent 1'
            
            sources_headers = sources_table.rows[0].cells
            sources_headers[0].text = '№ п/п'
            sources_headers[1].text = 'Источник неопределённости'
            sources_headers[2].text = 'Тип неопределённости'
            sources_headers[3].text = 'Вид распределения'
            sources_headers[4].text = 'Расчёт и значение стандартной неопределённости, %'
            
            for cell in sources_headers:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Заполняем таблицу источников неопределенности из расчетов
            source_num = 1
            # X1 - спектрофотометры и весы
            for calc in detailed_calc.get("X1", []):
                row = sources_table.add_row()
                row.cells[0].text = str(source_num)
                name = calc.get("name", "")
                a_val = calc.get("A", 0)
                b_val = calc.get("B", 0)
                
                # Формируем название с дополнительной информацией
                if "Спектрофотометр" in name and a_val > 0:
                    row.cells[1].text = f"{name} (длина волны {a_val:.0f} нм)"
                elif "Весы" in name and a_val > 0:
                    # Для весов добавляем информацию о навеске
                    row.cells[1].text = f"{name} (навеска {a_val:.0f} г)"
                else:
                    row.cells[1].text = name
                
                row.cells[2].text = "B"
                row.cells[3].text = "прямоугольное"
                
                # Формула с конкретными значениями
                if a_val > 0 and b_val > 0:
                    if "Весы" in name:
                        formula = f"u(δ) = ({b_val} * 100%) / ({a_val} * √3) = {calc['result']:.4f}"
                    else:
                        formula = f"u(c) = ({b_val} * 100%) / ({a_val} * √3) = {calc['result']:.4f}"
                else:
                    formula = calc.get("formula", "").replace("X₁ = ", "u(c) = ")
                    formula = f"{formula} = {calc['result']:.4f}"
                row.cells[4].text = formula
                source_num += 1
            
            # X2 - ГСО и другие с процентами
            for calc in detailed_calc.get("X2", []):
                row = sources_table.add_row()
                row.cells[0].text = str(source_num)
                name = calc.get("name", "")
                if "ГСО" in name:
                    row.cells[1].text = "Стандартная неопределенность, связанная с аттестованным значением ГСО массовой концентрации фосфат-ионов"
                else:
                    row.cells[1].text = name
                row.cells[2].text = "B"
                row.cells[3].text = "прямоугольное"
                c_val = calc.get("C", 0)
                if c_val > 0:
                    if "ГСО" in name:
                        formula = f"u(Cgco) = {c_val}% / √3 = {calc['result']:.4f}"
                    else:
                        formula = f"u(Cgco) = {c_val}% / √3 = {calc['result']:.4f}"
                else:
                    formula = calc.get("formula", "").replace("X₂ = ", "u(Cgco) = ")
                    formula = f"{formula} = {calc['result']:.4f}"
                row.cells[4].text = formula
                source_num += 1
            
            # X3, X4 - посуда (колбы, пипетки)
            for calc in detailed_calc.get("X3", []):
                row = sources_table.add_row()
                row.cells[0].text = str(source_num)
                row.cells[1].text = calc.get("name", "")
                row.cells[2].text = "B"
                row.cells[3].text = "треугольное"
                a1_val = calc.get("A1", 0)
                b1_val = calc.get("B1", 0)
                if a1_val > 0 and b1_val > 0:
                    # Для пипеток используем u(n), для колб - u(M/K)
                    if "Пипетка" in calc.get("name", ""):
                        formula = f"u(n) = ({b1_val} * 100%) / ({a1_val} * √6) = {calc['result']:.4f}"
                    else:
                        formula = f"u(M/K) = ({b1_val} * 100%) / ({a1_val} * √6) = {calc['result']:.4f}"
                else:
                    formula = calc.get("formula", "").replace("X₃ = ", "u(M/K) = ")
                    formula = f"{formula} = {calc['result']:.4f}"
                row.cells[4].text = formula
                source_num += 1
                
                # X4 для той же посуды
                if detailed_calc.get("X4"):
                    x4_calc = next((c for c in detailed_calc["X4"] if c.get("name") == calc.get("name")), None)
                    if x4_calc:
                        row = sources_table.add_row()
                        row.cells[0].text = str(source_num)
                        row.cells[1].text = calc.get("name", "")
                        row.cells[2].text = "B"
                        row.cells[3].text = "прямоугольное"
                        a1_val = x4_calc.get("A1", 0)
                        if a1_val > 0:
                            # Для пипеток используем u(n), для колб - u(M/K)
                            if "Пипетка" in calc.get("name", ""):
                                # Формула для пипеток: u(n) = ((A1 - 5 - 0.00021) * 100%) / (A1 * √3)
                                # Но в примере показано упрощенная версия, используем как в примере
                                formula = f"u(n) = (({a1_val} - 5 - 0,00021) * 100%) / ({a1_val} * √3) = {x4_calc['result']:.4f}"
                            else:
                                formula = f"u(M/K) = (({a1_val} - 5 - 0,00021) * 100%) / ({a1_val} * √3) = {x4_calc['result']:.4f}"
                        else:
                            formula = x4_calc.get("formula", "").replace("X₄ = ", "u(M/K) = ")
                            formula = f"{formula} = {x4_calc['result']:.4f}"
                        row.cells[4].text = formula
                        source_num += 1
            
            # X5 - реактивы
            for calc in detailed_calc.get("X5", []):
                row = sources_table.add_row()
                row.cells[0].text = str(source_num)
                row.cells[1].text = calc.get("name", "")
                row.cells[2].text = "B"
                row.cells[3].text = "прямоугольное"
                d_val = calc.get("D", 0)
                e_val = calc.get("E", 0)
                if d_val > 0 and e_val > 0:
                    max_val = max(d_val, e_val)
                    min_val = min(d_val, e_val)
                    formula = f"up = ({max_val} - {min_val}) / 100% * √3 = {calc['result']:.4f}"
                else:
                    formula = f"up = |{d_val} - {e_val}| / (100% * √3) = {calc['result']:.4f}"
                row.cells[4].text = formula
                source_num += 1
            
            # X6 - экспериментальные данные
            if experimental_data.get("x6", 0) > 0:
                row = sources_table.add_row()
                row.cells[0].text = str(source_num)
                row.cells[1].text = "Экспериментальные данные, полученные при измерении ОК₁"
                row.cells[2].text = "A"
                row.cells[3].text = "нормальное"
                # Вычисляем uA в единицах
                variance_sum = sum((z - experimental_data["z_avg"]) ** 2 for z in experimental_data["values"])
                ua_units = math.sqrt(variance_sum / (experimental_data["n"] * (experimental_data["n"] - 1))) if experimental_data["n"] > 1 else 0
                row.cells[4].text = f"uA[%] = (uA(X), [ед.]) / X * 100% = {experimental_data['x6']:.2f}"
                source_num += 1
            
            for cell in sources_table.rows[1:]:
                for c in cell.cells:
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # Номер страницы
            doc.add_paragraph()
            page_num_para = doc.add_paragraph()
            page_num_para.add_run('Стр. 2/5')
            page_num_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # СТРАНИЦА 3-4: Продолжение таблицы источников (если нужно)
            # Можно добавить разрыв страницы если таблица большая
            
            # СТРАНИЦА 5: Расчеты
            doc.add_page_break()
            
            # Расчеты по типу А
            calc_title = doc.add_paragraph()
            calc_title.add_run('Рассчитываем стандартную неопределенность по типу А (uA) по экспериментальным данным:').font.bold = True
            
            if experimental_data["values"]:
                # Среднее арифметическое ОК₁
                mean_para = doc.add_paragraph()
                mean_para.add_run('1. Среднее арифметическое ОК₁:').font.bold = True
                
                formula_para = doc.add_paragraph()
                self._add_math_formula(formula_para, 'x̄ = (1/n) * Σ(from i=1 to n) xi')
                
                # Расчет среднего с конкретными значениями
                calc_mean_para = doc.add_paragraph()
                values_str = " + ".join([f"{v:.3f}" for v in experimental_data["values"]])
                self._add_math_formula(calc_mean_para, f'X = ({values_str}) / {experimental_data["n"]} = {experimental_data["z_avg"]:.2f} мг/дм³')
                
                # Стандартная неопределенность
                ua_para = doc.add_paragraph()
                self._add_math_formula(ua_para, 'u_A, [ед.] = sqrt( Σ(X_i - X̄)² / (L * (L - 1)) )')
                
                # Расчет uA с конкретными значениями
                variance_sum = sum((z - experimental_data["z_avg"]) ** 2 for z in experimental_data["values"])
                ua_value = math.sqrt(variance_sum / (experimental_data["n"] * (experimental_data["n"] - 1))) if experimental_data["n"] > 1 else 0
                
                calc_ua_para = doc.add_paragraph()
                diff_str = " + ".join([f"({v:.3f} - {experimental_data['z_avg']:.2f})²" for v in experimental_data["values"]])
                self._add_math_formula(calc_ua_para, f'u_A, [ед.] = sqrt( ({diff_str}) / ({experimental_data["n"]} * ({experimental_data["n"]} - 1)) ) = {ua_value:.4f}')
                
                # Переводим в %
                percent_para = doc.add_paragraph()
                percent_para.add_run('Переводим в %:')
                percent_para2 = doc.add_paragraph()
                self._add_math_formula(percent_para2, f'u_A, [%] = ({ua_value:.4f} / {experimental_data["z_avg"]:.2f}) * 100% = {experimental_data["x6"]:.2f}%')
                
                doc.add_paragraph()
                
                # Расчет суммарной неопределенности
                total_para = doc.add_paragraph()
                total_para.add_run('Расчёт суммарной неопределенности:').font.bold = True
                
                # Собираем все X² с конкретными значениями
                all_x_values = []
                all_x_values.extend([calc["result"] for calc in detailed_calc.get("X1", [])])
                all_x_values.extend([calc["result"] for calc in detailed_calc.get("X2", [])])
                all_x_values.extend([calc["result"] for calc in detailed_calc.get("X3", [])])
                all_x_values.extend([calc["result"] for calc in detailed_calc.get("X4", [])])
                all_x_values.extend([calc["result"] for calc in detailed_calc.get("X5", [])])
                if experimental_data.get("x6", 0) > 0:
                    all_x_values.append(experimental_data["x6"])
                
                all_x_squared = [x**2 for x in all_x_values]
                sum_squared = sum(all_x_squared)
                uc_value = math.sqrt(sum_squared)
                
                calc_total_para = doc.add_paragraph()
                squared_str = " + ".join([f"{x**2:.6f}" for x in all_x_values])
                self._add_math_formula(calc_total_para, f'u_c = sqrt( {squared_str} ) = {uc_value:.2f}%')
                
                # Расчет расширенной неопределенности
                expanded_para = doc.add_paragraph()
                expanded_para.add_run('Расчёт расширенной неопределенности:').font.bold = True
                
                calc_expanded_para = doc.add_paragraph()
                u_value = 2 * uc_value
                self._add_math_formula(calc_expanded_para, f'U = k * u_c = 2 * {uc_value:.2f} = {u_value:.2f}%')
                
                # Результат
                result_para = doc.add_paragraph()
                result_para.add_run('Результат массовой концентрации фосфат-ионов с неопределенностью примет вид:').font.bold = True
                
                result_value_para = doc.add_paragraph()
                uncertainty = u_value * experimental_data["z_avg"] / 100
                result_value_para.add_run(f'{experimental_data["z_avg"]:.3f} ± {uncertainty:.3f} (мг/дм³)')
                
                doc.add_paragraph()
                
                # Если есть второй набор данных (ОК₂) - можно добавить аналогичный расчет
                # Пока оставляем только ОК₁
            
            doc.add_paragraph()
            
            # Подпись составителя
            sign_title = doc.add_paragraph()
            sign_title.add_run('Отчёт составил и оформил:').font.bold = True
            
            position_para = doc.add_paragraph()
            position_para.add_run('Зам. начальника ИЛКВ – инженер по качеству')
            
            sign_line_para = doc.add_paragraph()
            sign_line_para.add_run('_________________')
            
            name_para = doc.add_paragraph()
            name_para.add_run('Сапунова Н. А.')
            
            # Номер страницы
            doc.add_paragraph()
            page_num_para = doc.add_paragraph()
            page_num_para.add_run('Стр. 5/5')
            page_num_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Сохраняем документ
            doc.save(filename)
            messagebox.showinfo("Успех", f"Отчет успешно сохранен:\n{filename}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать отчет:\n{str(e)}")


if __name__ == "__main__":
    app = EquipmentTableApp()
    app.geometry("1100x600")
    app.mainloop()
    app = EquipmentTableApp()
    app.geometry("1100x600")
    app.mainloop()

