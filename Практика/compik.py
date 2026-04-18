import customtkinter as ctk
from tkinter import messagebox, filedialog
import sqlite3
import json
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from datetime import datetime
import os
from PIL import Image
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


# ==================== БАЗА ДАННЫХ ====================
def init_db():
    if os.path.exists('compik.db'):
        os.remove('compik.db')

    conn = sqlite3.connect('compik.db')
    c = conn.cursor()

    c.execute('''CREATE TABLE IF NOT EXISTS parts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type TEXT,
        name TEXT,
        socket TEXT,
        ddr TEXT,
        watts INTEGER,
        price INTEGER,
        power_connector TEXT,
        cores INTEGER,
        freq REAL,
        slots TEXT,
        img_path TEXT,
        form_factor TEXT,
        pcie_version TEXT
    )''')

    c.execute('''CREATE TABLE IF NOT EXISTS builds (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        notes TEXT,
        parts_json TEXT,
        total_price INTEGER,
        total_watts INTEGER,
        date TEXT
    )''')

    conn.commit()
    conn.close()


# ==================== ДЕМО-ДАННЫЕ ====================
def setup_demo_data():
    os.makedirs("images", exist_ok=True)

    colors = {"CPU": "#E74C3C", "MB": "#2ECC71", "RAM": "#3498DB", "GPU": "#9B59B6", "PSU": "#F39C12", "SSD": "#1ABC9C"}
    for part_type, color in colors.items():
        img_path = f"images/{part_type}_demo.png"
        if not os.path.exists(img_path):
            img = Image.new('RGB', (100, 100), color=color)
            img.save(img_path)

    conn = sqlite3.connect('compik.db')
    c = conn.cursor()

    c.execute("DELETE FROM parts")

    demo = [
        ('CPU', 'AMD Ryzen 5 7500F', 'AM5', 'DDR5', 65, 15500, '', 6, 3.7, '', 'images/orig.png', 'AM5',
         'PCIe 5.0'),
        ('CPU', 'AMD Ryzen 5 7600', 'AM5', 'DDR5', 65, 18500, '', 6, 3.8, '', 'images/orig1.png', 'AM5', 'PCIe 5.0'),
        ('CPU', 'AMD Ryzen 5 7600X', 'AM5', 'DDR5', 105, 20500, '', 6, 4.7, '', 'images/orig2.png', 'AM5',
         'PCIe 5.0'),
        ('CPU', 'AMD Ryzen 7 7800X3D', 'AM5', 'DDR5', 120, 38500, '', 8, 4.2, '', 'images/orig3.png', 'AM5',
         'PCIe 5.0'),
        ('CPU', 'Intel Core i5-13400', 'LGA 1700', 'DDR5', 65, 21000, '', 10, 2.5, '', 'images/orig4.png', 'LGA1700',
         'PCIe 5.0'),
        ('CPU', 'Intel Core i7-13700K', 'LGA 1700', 'DDR5', 125, 37500, '', 16, 3.4, '', 'images/orig5.png',
         'LGA1700', 'PCIe 5.0'),

        ('MB', 'ASUS Prime B650M-A', 'AM5', 'DDR5', 50, 12500, '', 0, 0, '', 'images/orig6.png', 'mATX', 'PCIe 4.0'),
        ('MB', 'Gigabyte B650M DS3H', 'AM5', 'DDR5', 50, 10500, '', 0, 0, '', 'images/orig7.png', 'mATX', 'PCIe 4.0'),
        ('MB', 'ASUS TUF Gaming B650-Plus', 'AM5', 'DDR5', 60, 16500, '', 0, 0, '', 'images/orig8.png', 'ATX',
         'PCIe 5.0'),
        ('MB', 'ASUS Prime B760M-A', 'LGA 1700', 'DDR5', 50, 11500, '', 0, 0, '', 'images/orig9.png', 'mATX',
         'PCIe 4.0'),

        ('RAM', 'Kingston Fury DDR5 16GB', '', 'DDR5', 5, 6500, '', 0, 0, '', 'images/orig10.png', 'DIMM', ''),
        ('RAM', 'Kingston Fury DDR5 32GB', '', 'DDR5', 10, 11500, '', 0, 0, '', 'images/orig11.png', 'DIMM', ''),
        ('RAM', 'Corsair Vengeance DDR5 32GB', '', 'DDR5', 10, 12500, '', 0, 0, '', 'images/orig12.png', 'DIMM', ''),

        ('GPU', 'RTX 3060 12GB', '', '', 170, 27500, '8-pin', 0, 0, '', 'images/orig13.png', '', 'PCIe 4.0'),
        ('GPU', 'RTX 4060 8GB', '', '', 115, 32000, '8-pin', 0, 0, '', 'images/orig14.png', '', 'PCIe 4.0'),
        ('GPU', 'RTX 4060 Ti 8GB', '', '', 160, 39500, '8-pin', 0, 0, '', 'images/orig15.png', '', 'PCIe 4.0'),
        ('GPU', 'RTX 4070 Ti 12GB', '', '', 285, 78500, '16-pin', 0, 0, '', 'images/orig16.png', '', 'PCIe 4.0'),

        ('PSU', 'Chieftec 500W', '', '', 500, 3500, '2x8-pin', 0, 0, '', 'images/orig17.png', 'ATX', ''),
        ('PSU', 'Corsair RM750e 750W', '', '', 750, 10500, '2x8-pin, 1x16-pin', 0, 0, '', 'images/orig18.png', 'ATX',
         ''),
        ('PSU', 'Seasonic 850W', '', '', 850, 13500, '3x8-pin, 1x16-pin', 0, 0, '', 'images/orig19.png', 'ATX', ''),

        ('SSD', 'Kingston NV2 500GB', '', '', 3, 3500, '', 0, 0, '', 'images/orig20.png', 'M.2', 'PCIe 4.0'),
        ('SSD', 'Samsung 980 Pro 1TB', '', '', 7, 9500, '', 0, 0, '', 'images/orig21.png', 'M.2', 'PCIe 4.0'),
        ('SSD', 'Samsung 990 Pro 2TB', '', '', 8, 19500, '', 0, 0, '', 'images/orig22.png', 'M.2', 'PCIe 5.0'),
    ]

    for item in demo:
        c.execute(
            "INSERT INTO parts (type, name, socket, ddr, watts, price, power_connector, cores, freq, slots, img_path, form_factor, pcie_version) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            item)

    conn.commit()
    conn.close()


# ==================== ОСНОВНОЕ ПРИЛОЖЕНИЕ ====================
class CompikApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("КОМПИК - Профессиональный конфигуратор ПК")
        self.geometry("1400x900")

        init_db()
        setup_demo_data()

        self.current_build = {'parts': {}, 'notes': ''}

        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=10)

        self.tab_constructor = self.tabview.add("🖥️ Конструктор")
        self.tab_compare = self.tabview.add("⚖️ Сравнение сборок")
        self.tab_budget = self.tabview.add("💰 До 70 000 ₽")
        self.tab_examples = self.tabview.add("🎮 Готовые сборки")

        self.setup_constructor_tab()
        self.setup_compare_tab()
        self.setup_budget_tab()
        self.setup_examples_tab()

        self.load_parts_to_ui()

    def setup_constructor_tab(self):
        self.tab_constructor.grid_columnconfigure(0, weight=2)
        self.tab_constructor.grid_columnconfigure(1, weight=1)
        self.tab_constructor.grid_rowconfigure(0, weight=1)
        self.tab_constructor.grid_rowconfigure(1, weight=0)

        left = ctk.CTkFrame(self.tab_constructor)
        left.grid(row=0, column=0, padx=5, pady=5, sticky="nsew")

        ctk.CTkLabel(left, text="📦 КАТАЛОГ КОМПЛЕКТУЮЩИХ", font=("Arial", 18, "bold")).pack(pady=5)

        filter_frame = ctk.CTkFrame(left)
        filter_frame.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(filter_frame, text="Тип:").pack(side="left", padx=5)
        self.type_filter = ctk.CTkComboBox(filter_frame, values=["Все", "CPU", "MB", "RAM", "GPU", "PSU", "SSD"],
                                           command=self.filter_parts, width=120)
        self.type_filter.pack(side="left", padx=5)
        self.type_filter.set("Все")

        ctk.CTkLabel(filter_frame, text="Сокет:").pack(side="left", padx=5)
        self.socket_filter = ctk.CTkComboBox(filter_frame, values=["Все", "AM5", "LGA 1700"], command=self.filter_parts,
                                             width=100)
        self.socket_filter.pack(side="left", padx=5)
        self.socket_filter.set("Все")

        self.card_frame = ctk.CTkScrollableFrame(left, label_text="Комплектующие")
        self.card_frame.pack(fill="both", expand=True, padx=5, pady=5)

        right = ctk.CTkFrame(self.tab_constructor)
        right.grid(row=0, column=1, padx=5, pady=5, sticky="nsew")

        ctk.CTkLabel(right, text="🔧 ТЕКУЩАЯ СБОРКА", font=("Arial", 18, "bold")).pack(pady=5)

        self.build_frame = ctk.CTkScrollableFrame(right, height=400)
        self.build_frame.pack(fill="both", expand=True, padx=5, pady=5)

        info_frame = ctk.CTkFrame(right)
        info_frame.pack(fill="x", padx=5, pady=5)

        self.lbl_total = ctk.CTkLabel(info_frame, text="💰 0 ₽", font=("Arial", 20, "bold"), fg_color="green",
                                      corner_radius=8)
        self.lbl_total.pack(pady=5, fill="x")

        self.lbl_watts = ctk.CTkLabel(info_frame, text="🔋 Потребление: 0 Вт", font=("Arial", 14))
        self.lbl_watts.pack(pady=2)

        self.lbl_warning = ctk.CTkLabel(info_frame, text="✅ Ошибок нет", text_color="green", font=("Arial", 12))
        self.lbl_warning.pack(pady=2)

        btn_frame = ctk.CTkFrame(right)
        btn_frame.pack(fill="x", padx=5, pady=5)

        ctk.CTkButton(btn_frame, text="💾 Сохранить", command=self.save_build, width=100).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="📊 График", command=self.show_price_chart, width=100).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="📄 Экспорт", command=self.export_build, width=100).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="📝 Заметки", command=self.add_note, width=100).pack(side="left", padx=2)
        ctk.CTkButton(btn_frame, text="🔄 Очистить", command=self.clear_build, width=100, fg_color="red").pack(
            side="left", padx=2)

        self.status = ctk.CTkLabel(self.tab_constructor, text="✅ Готов | Только AM5 и LGA 1700", height=25,
                                   fg_color="#2c3e50", corner_radius=5)
        self.status.grid(row=1, column=0, columnspan=2, sticky="ew", padx=5, pady=(0, 5))

    def create_part_card(self, part):
        card = ctk.CTkFrame(self.card_frame, corner_radius=10, border_width=1)
        card.pack(pady=5, padx=5, fill="x")

        img_frame = ctk.CTkFrame(card, width=70, height=70, fg_color="transparent")
        img_frame.pack(side="left", padx=5, pady=5)

        try:
            img_path = part[11] if len(part) > 11 else ""
            if img_path and os.path.exists(img_path):
                img = Image.open(img_path)
                img = img.resize((60, 60), Image.Resampling.LANCZOS)
                photo = ctk.CTkImage(img, size=(60, 60))
                img_label = ctk.CTkLabel(img_frame, image=photo, text="")
                img_label.image = photo
            else:
                img_label = ctk.CTkLabel(img_frame, text="🖼️", font=("Arial", 30))
            img_label.pack()
        except:
            img_label = ctk.CTkLabel(img_frame, text="🖼️", font=("Arial", 30))
            img_label.pack()

        info_frame = ctk.CTkFrame(card, fg_color="transparent")
        info_frame.pack(side="left", fill="both", expand=True, padx=5)

        name = ctk.CTkLabel(info_frame, text=f"{part[2]}", font=("Arial", 14, "bold"), anchor="w")
        name.pack(anchor="w")

        specs = []
        if part[3]: specs.append(f"🔌 {part[3]}")
        if part[4]: specs.append(f"💾 {part[4]}")
        if part[6]: specs.append(f"⚡ {part[6]} Вт")
        if part[8]: specs.append(f"🎮 {part[8]} ядер")

        spec_text = " | ".join(specs) if specs else "Характеристики"
        spec_label = ctk.CTkLabel(info_frame, text=spec_text, font=("Arial", 10), text_color="gray")
        spec_label.pack(anchor="w")

        price_label = ctk.CTkLabel(info_frame, text=f"💰 {part[7]} ₽", font=("Arial", 12, "bold"), text_color="green")
        price_label.pack(anchor="w")

        btn = ctk.CTkButton(card, text="➕ Добавить", width=90, command=lambda p=part: self.add_to_build(p))
        btn.pack(side="right", padx=10)

    def load_parts_to_ui(self, *args):
        for widget in self.card_frame.winfo_children():
            widget.destroy()

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        query = "SELECT * FROM parts WHERE 1=1"
        params = []

        type_val = self.type_filter.get()
        if type_val != "Все":
            query += " AND type = ?"
            params.append(type_val)

        socket_val = self.socket_filter.get()
        if socket_val != "Все":
            query += " AND socket = ?"
            params.append(socket_val)

        c.execute(query, params)
        parts = c.fetchall()
        conn.close()

        for part in parts:
            self.create_part_card(part)

        self.status.configure(text=f"✅ Загружено {len(parts)} комплектующих | Только AM5 и LGA 1700")

    def filter_parts(self, *args):
        self.load_parts_to_ui()

    def add_to_build(self, part):
        p_type = part[1]
        p_id = part[0]

        # Проверка на актуальные сокеты
        if p_type in ["CPU", "MB"]:
            socket = part[3]
            if socket not in ["AM5", "LGA 1700"]:
                messagebox.showwarning("❌ Устаревшее железо",
                                       f"Сокет {socket} не поддерживается!\nТолько AM5 и LGA 1700.")
                return

        if p_type in ["CPU", "MB"] and p_type in self.current_build['parts']:
            messagebox.showerror("Ошибка", f"Нельзя добавить два {self.get_rus_name(p_type)}!")
            return

        # Проверка сокетов
        if p_type == "CPU":
            if "MB" in self.current_build['parts']:
                mb_id = self.current_build['parts']["MB"]
                conn = sqlite3.connect('compik.db')
                c = conn.cursor()
                c.execute("SELECT socket FROM parts WHERE id=?", (mb_id,))
                mb_socket = c.fetchone()[0]
                conn.close()
                if part[3] != mb_socket:
                    messagebox.showerror("Несовместимо",
                                         f"Сокет CPU ({part[3]}) не подходит к материнской плате ({mb_socket})!")
                    return

        if p_type == "MB":
            if "CPU" in self.current_build['parts']:
                cpu_id = self.current_build['parts']["CPU"]
                conn = sqlite3.connect('compik.db')
                c = conn.cursor()
                c.execute("SELECT socket FROM parts WHERE id=?", (cpu_id,))
                cpu_socket = c.fetchone()[0]
                conn.close()
                if cpu_socket != part[3]:
                    messagebox.showerror("Несовместимо", "Сокет процессора не совпадает с сокетом материнки!")
                    return

        # Проверка типа памяти
        if p_type == "RAM" and "MB" in self.current_build['parts']:
            mb_id = self.current_build['parts']["MB"]
            conn = sqlite3.connect('compik.db')
            c = conn.cursor()
            c.execute("SELECT ddr FROM parts WHERE id=?", (mb_id,))
            mb_ddr = c.fetchone()[0]
            conn.close()
            if part[4] != mb_ddr:
                messagebox.showerror("Несовместимо", f"Оперативка {part[4]} не подходит к плате с {mb_ddr}!")
                return

        self.current_build['parts'][p_type] = p_id
        self.refresh_build_ui()
        self.check_full_compatibility()

    def refresh_build_ui(self):
        for widget in self.build_frame.winfo_children():
            widget.destroy()

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        total_watts = 0
        total_price = 0

        for p_type, p_id in self.current_build['parts'].items():
            c.execute("SELECT name, price, watts FROM parts WHERE id=?", (p_id,))
            part = c.fetchone()
            if part:
                total_price += part[1]
                total_watts += part[2] or 0

                frame = ctk.CTkFrame(self.build_frame)
                frame.pack(fill="x", pady=2, padx=5)

                ctk.CTkLabel(frame, text=f"{self.get_rus_name(p_type)}:", width=80, anchor="w").pack(side="left",
                                                                                                     padx=5)
                ctk.CTkLabel(frame, text=part[0], anchor="w").pack(side="left", fill="x", expand=True)
                ctk.CTkLabel(frame, text=f"{part[1]} ₽", width=80, anchor="e").pack(side="right", padx=5)

                btn_del = ctk.CTkButton(frame, text="✖", width=30, fg_color="red", hover_color="darkred",
                                        command=lambda t=p_type: self.remove_from_build(t))
                btn_del.pack(side="right", padx=2)

        conn.close()

        self.lbl_total.configure(text=f"💰 {total_price} ₽")
        self.lbl_watts.configure(text=f"🔋 Потребление: {total_watts} Вт")

    def remove_from_build(self, part_type):
        if part_type in self.current_build['parts']:
            del self.current_build['parts'][part_type]
            self.refresh_build_ui()
            self.check_full_compatibility()

    def get_rus_name(self, eng_type):
        names = {"CPU": "Процессор", "MB": "Материнская плата", "RAM": "Оперативная память",
                 "GPU": "Видеокарта", "PSU": "Блок питания", "SSD": "Накопитель"}
        return names.get(eng_type, eng_type)

    def check_full_compatibility(self):
        warnings = []
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        required = {"CPU": "Процессор", "MB": "Материнская плата", "RAM": "Оперативная память"}
        for req, name in required.items():
            if req not in self.current_build['parts']:
                warnings.append(f"❌ Отсутствует: {name}")

        if "SSD" not in self.current_build['parts']:
            warnings.append("⚠️ Рекомендуется добавить SSD/HDD")

        if "PSU" not in self.current_build['parts']:
            warnings.append("❌ Отсутствует блок питания")
        else:
            psu_id = self.current_build['parts']["PSU"]
            c.execute("SELECT watts, power_connector FROM parts WHERE id=?", (psu_id,))
            psu = c.fetchone()
            psu_watts = psu[0]
            psu_connectors = psu[1] or ""

            total_consumption = 0
            gpu_connector_needed = ""

            for p_type, p_id in self.current_build['parts'].items():
                if p_type != "PSU":
                    c.execute("SELECT watts, power_connector FROM parts WHERE id=?", (p_id,))
                    part = c.fetchone()
                    if part and part[0]:
                        total_consumption += part[0]
                    if p_type == "GPU" and part and part[1]:
                        gpu_connector_needed = part[1]

            if psu_watts < total_consumption:
                warnings.append(f"⚠️ БП {psu_watts} Вт слишком слабый (нужно ~{total_consumption + 50} Вт)")

            if gpu_connector_needed and gpu_connector_needed not in psu_connectors:
                warnings.append(
                    f"⚠️ Видеокарте нужен {gpu_connector_needed}, но у БП есть: {psu_connectors or 'не указано'}")

        conn.close()

        if warnings:
            self.lbl_warning.configure(text="\n".join(warnings[:3]), text_color="orange")
        else:
            self.lbl_warning.configure(text="✅ Все компоненты совместимы!", text_color="green")

    def save_build(self):
        if not self.current_build['parts']:
            messagebox.showerror("Ошибка", "Нет компонентов для сохранения")
            return

        name = f"Сборка {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        total_price = int(self.lbl_total.cget("text").replace("💰", "").replace("₽", "").strip())
        total_watts = int(self.lbl_watts.cget("text").replace("🔋 Потребление:", "").replace("Вт", "").strip())

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        c.execute("INSERT INTO builds (name, notes, parts_json, total_price, total_watts, date) VALUES (?,?,?,?,?,?)",
                  (name, self.current_build['notes'], json.dumps(self.current_build['parts']), total_price, total_watts,
                   datetime.now().isoformat()))
        conn.commit()
        conn.close()

        messagebox.showinfo("Успех", f"Сборка '{name}' сохранена!\nСтоимость: {total_price} ₽")
        self.update_compare_list()
        self.update_budget_list()

    def clear_build(self):
        self.current_build = {'parts': {}, 'notes': ''}
        self.refresh_build_ui()
        self.lbl_warning.configure(text="✅ Очищено", text_color="green")

    # ========== НОВЫЙ ЭКСПОРТ В HTML И WORD (DOCX) ==========
    def export_build(self):
        if not self.current_build['parts']:
            messagebox.showerror("Ошибка", "Нет сборки для экспорта")
            return

        # ШАГ 1: Подтверждение действия
        confirm = messagebox.askyesno(
            "Подтверждение экспорта",
            "Вы действительно хотите экспортировать текущую сборку?\n\n"
            "Будет создан файл с конфигурацией ПК.",
            icon='question'
        )

        if not confirm:
            return

        # ШАГ 2: Выбор папки, имени файла и формата
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[
                ("Excel files", "*.xlsx"),
                ("HTML files", "*.html"),
                ("All files", "*.*")
            ],
            title="Сохранить конфигурацию как..."
        )

        if not file_path:
            return

        # ШАГ 3: Экспорт в зависимости от выбранного формата
        if file_path.endswith('.xlsx'):
            self.export_to_excel(file_path)
        elif file_path.endswith('.html'):
            self.export_to_html(file_path)
        else:
            messagebox.showerror("Ошибка", "Неподдерживаемый формат файла.\nИспользуйте .xlsx или .html")

    def export_to_excel(self, file_path):
        """Экспорт в Microsoft Excel (XLSX)"""
        import openpyxl
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        # Создаём книгу Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Конфигурация ПК"

        # Стили
        header_font = Font(bold=True, size=12, color="FFFFFF")
        header_fill = PatternFill(start_color="2c3e50", end_color="2c3e50", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")

        title_font = Font(bold=True, size=16, color="00ff88")
        total_font = Font(bold=True, size=14, color="00aa00")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        # Заголовок
        ws.merge_cells('A1:D1')
        cell = ws['A1']
        cell.value = "🖥️ КОНФИГУРАЦИЯ ПК"
        cell.font = title_font
        cell.alignment = Alignment(horizontal="center")

        # Подзаголовок
        ws.merge_cells('A2:D2')
        cell = ws['A2']
        cell.value = "Сервисный центр «КОМПИК»"
        cell.alignment = Alignment(horizontal="center")

        # Дата
        ws.merge_cells('A3:D3')
        cell = ws['A3']
        cell.value = f"Дата формирования: {datetime.now().strftime('%d.%m.%Y в %H:%M')}"
        cell.alignment = Alignment(horizontal="center")

        # Пустая строка
        ws.row_dimensions[4].height = 10

        # Заголовки таблицы
        headers = ['№', 'Компонент', 'Наименование', 'Цена (₽)']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=5, column=col)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = border

        # Данные таблицы
        total_price = 0
        row = 6
        i = 1
        for p_type, p_id in self.current_build['parts'].items():
            c.execute("SELECT name, price FROM parts WHERE id=?", (p_id,))
            part = c.fetchone()
            if part:
                total_price += part[1]
                ws.cell(row=row, column=1, value=i).border = border
                ws.cell(row=row, column=2, value=self.get_rus_name(p_type)).border = border
                ws.cell(row=row, column=3, value=part[0]).border = border
                ws.cell(row=row, column=4, value=f"{part[1]:,} ₽").border = border
                row += 1
                i += 1

        conn.close()

        # Итоговая стоимость
        row += 1
        ws.merge_cells(f'A{row}:C{row}')
        cell = ws.cell(row=row, column=1)
        cell.value = "💰 ИТОГО:"
        cell.font = total_font
        cell.alignment = Alignment(horizontal="right")
        cell.border = border

        cell = ws.cell(row=row, column=4)
        cell.value = f"{total_price:,} ₽"
        cell.font = total_font
        cell.alignment = Alignment(horizontal="right")
        cell.border = border

        # Энергопотребление
        row += 1
        ws.merge_cells(f'A{row}:C{row}')
        cell = ws.cell(row=row, column=1)
        cell.value = "🔋 Потребление:"
        cell.font = Font(bold=True, size=12, color="ffaa00")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border

        cell = ws.cell(row=row, column=4)
        cell.value = self.lbl_watts.cget("text").replace("🔋 Потребление:", "").strip()
        cell.font = Font(bold=True, size=12, color="ffaa00")
        cell.alignment = Alignment(horizontal="right")
        cell.border = border

        # Заметки (если есть)
        if self.current_build.get('notes'):
            row += 2
            ws.merge_cells(f'A{row}:D{row}')
            cell = ws.cell(row=row, column=1)
            cell.value = f"📝 ЗАМЕТКИ: {self.current_build['notes']}"
            cell.alignment = Alignment(horizontal="left", wrap_text=True)
            cell.border = border
            ws.row_dimensions[row].height = 40

        # Автоширина колонок
        for col in range(1, 5):
            column_letter = get_column_letter(col)
            max_length = 0
            for row in range(1, ws.max_row + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    max_length = max(max_length, len(str(cell_value)))
            ws.column_dimensions[column_letter].width = min(max_length + 2, 50)

        # Сохраняем файл
        wb.save(file_path)

        messagebox.showinfo("Экспорт", f"Excel-файл сохранён:\n{file_path}")

    def export_to_html(self, file_path):
        """Экспорт в HTML"""
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        html_content = '''<!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <title>Конфигурация ПК - КОМПИК</title>
            <style>
                body {
                    font-family: 'Segoe UI', Arial, sans-serif;
                    margin: 40px;
                    background: #1e1e2e;
                    color: #e0e0e0;
                }
                h1 {
                    color: #00ff88;
                    border-bottom: 2px solid #00ff88;
                    padding-bottom: 10px;
                }
                .header {
                    text-align: center;
                    margin-bottom: 30px;
                }
                .company {
                    font-size: 12px;
                    color: #888;
                }
                table {
                    border-collapse: collapse;
                    width: 100%;
                    margin-top: 20px;
                    background: #2a2a3a;
                    border-radius: 10px;
                    overflow: hidden;
                }
                th, td {
                    border: 1px solid #444;
                    padding: 12px;
                    text-align: left;
                }
                th {
                    background-color: #2c3e50;
                    color: #00ff88;
                    font-weight: bold;
                }
                tr:nth-child(even) {
                    background-color: #252535;
                }
                .total {
                    font-size: 24px;
                    font-weight: bold;
                    color: #00ff88;
                    margin-top: 20px;
                    text-align: right;
                    padding: 15px;
                    background: #2a2a3a;
                    border-radius: 10px;
                }
                .watts {
                    font-size: 18px;
                    color: #ffaa00;
                    margin-top: 10px;
                    text-align: right;
                }
                .notes {
                    margin-top: 20px;
                    padding: 15px;
                    background: #2a2a3a;
                    border-radius: 10px;
                    border-left: 4px solid #00ff88;
                }
                .footer {
                    margin-top: 30px;
                    text-align: center;
                    font-size: 10px;
                    color: #666;
                }
            </style>
        </head>
        <body>
            <div class="header">
                <h1>🖥️ КОНФИГУРАЦИЯ ПК</h1>
                <div class="company">Сервисный центр «КОМПИК»</div>
            </div>
            <table>
                <tr>
                    <th>№</th>
                    <th>Компонент</th>
                    <th>Наименование</th>
                    <th>Цена (₽)</th>
                </tr>
        '''

        total_price = 0
        i = 1
        for p_type, p_id in self.current_build['parts'].items():
            c.execute("SELECT name, price FROM parts WHERE id=?", (p_id,))
            part = c.fetchone()
            if part:
                total_price += part[1]
                html_content += f"""
                <tr>
                    <td>{i}</td>
                    <td>{self.get_rus_name(p_type)}</td>
                    <td>{part[0]}</td>
                    <td style="text-align:right">{part[1]:,} ₽</td>
                </tr>"""
                i += 1

        html_content += f"""
            </table>
            <div class="total">
                💰 ИТОГО: {total_price:,} ₽
            </div>
            <div class="watts">
                🔋 Потребление: {self.lbl_watts.cget("text").replace("🔋 Потребление:", "").strip()}
            </div>
        """

        if self.current_build.get('notes'):
            html_content += f"""
            <div class="notes">
                <strong>📝 ЗАМЕТКИ:</strong><br>
                {self.current_build['notes']}
            </div>
            """

        html_content += f"""
            <div class="footer">
                Сформировано в программе «КОМПИК» {datetime.now().strftime('%d.%m.%Y в %H:%M')}
            </div>
        </body>
        </html>
        """

        conn.close()

        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(html_content)

        messagebox.showinfo("Экспорт", f"HTML-файл сохранён:\n{file_path}")

    def export_to_word(self, file_path):
        """Экспорт в Microsoft Word (DOCX)"""
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        # Создаём документ
        doc = Document()

        # Заголовок
        title = doc.add_heading('КОНФИГУРАЦИЯ ПК', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Подзаголовок
        subtitle = doc.add_paragraph('Сервисный центр «КОМПИК»')
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph(f'Дата формирования: {datetime.now().strftime("%d.%m.%Y в %H:%M")}')
        doc.add_paragraph('')

        # Таблица
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'

        # Заголовки таблицы
        headers = ['№', 'Компонент', 'Наименование', 'Цена (₽)']
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = header
            # Жирный шрифт для заголовков
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
                    run.font.size = Pt(12)

        total_price = 0
        i = 1
        for p_type, p_id in self.current_build['parts'].items():
            c.execute("SELECT name, price FROM parts WHERE id=?", (p_id,))
            part = c.fetchone()
            if part:
                total_price += part[1]
                row = table.add_row()
                row.cells[0].text = str(i)
                row.cells[1].text = self.get_rus_name(p_type)
                row.cells[2].text = part[0]
                row.cells[3].text = f"{part[1]:,} ₽"
                i += 1

        conn.close()

        doc.add_paragraph('')

        # Итоговая стоимость
        total_para = doc.add_paragraph()
        total_para.add_run(f'ИТОГО: {total_price:,} ₽').bold = True
        total_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Энергопотребление
        watts_para = doc.add_paragraph()
        watts_para.add_run(
            f'Потребление: {self.lbl_watts.cget("text").replace("🔋 Потребление:", "").strip()}').italic = True
        watts_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        doc.add_paragraph('')

        # Заметки
        if self.current_build.get('notes'):
            notes_para = doc.add_paragraph()
            notes_para.add_run('Заметки: ').bold = True
            notes_para.add_run(self.current_build['notes'])

        # Сохраняем документ
        doc.save(file_path)

        messagebox.showinfo("Экспорт", f"Word-документ сохранён:\n{file_path}")

    def add_note(self):
        dialog = ctk.CTkInputDialog(text="Введите заметку для сборки:", title="Заметка")
        note = dialog.get_input()
        if note:
            self.current_build['notes'] = note
            self.status.configure(text=f"📝 {note[:50]}")

    def show_price_chart(self):
        if not self.current_build['parts']:
            messagebox.showwarning("Нет данных", "Сначала добавьте комплектующие")
            return

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        names = []
        prices = []

        for p_type, p_id in self.current_build['parts'].items():
            c.execute("SELECT name, price FROM parts WHERE id=?", (p_id,))
            part = c.fetchone()
            if part:
                names.append(self.get_rus_name(p_type))
                prices.append(part[1])
        conn.close()

        win = ctk.CTkToplevel(self)
        win.title("График цен сборки")
        win.geometry("600x500")

        fig, ax = plt.subplots(figsize=(6, 4))
        bars = ax.bar(names, prices, color=['#3498db', '#2ecc71', '#e74c3c', '#f39c12', '#9b59b6', '#1abc9c'])
        ax.set_ylabel('Цена (₽)', fontsize=12)
        ax.set_title('Стоимость комплектующих', fontsize=14, fontweight='bold')
        ax.grid(axis='y', alpha=0.3)

        for bar, price in zip(bars, prices):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 100, f'{price}₽', ha='center', fontsize=10)

        canvas = FigureCanvasTkAgg(fig, master=win)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=10, pady=10)

    def setup_compare_tab(self):
        top_frame = ctk.CTkFrame(self.tab_compare)
        top_frame.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(top_frame, text="Выберите сборки для сравнения (до 3-х):", font=("Arial", 14)).pack(side="left",
                                                                                                         padx=10)

        self.compare_combobox1 = ctk.CTkComboBox(top_frame, values=[], width=200)
        self.compare_combobox1.pack(side="left", padx=5)
        self.compare_combobox2 = ctk.CTkComboBox(top_frame, values=[], width=200)
        self.compare_combobox2.pack(side="left", padx=5)
        self.compare_combobox3 = ctk.CTkComboBox(top_frame, values=[], width=200)
        self.compare_combobox3.pack(side="left", padx=5)

        ctk.CTkButton(top_frame, text="🔍 Сравнить", command=self.compare_builds, fg_color="green").pack(side="left",
                                                                                                        padx=10)

        self.compare_table = ctk.CTkScrollableFrame(self.tab_compare, label_text="Результат сравнения")
        self.compare_table.pack(fill="both", expand=True, padx=10, pady=10)

        self.update_compare_list()

    def update_compare_list(self):
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        c.execute("SELECT id, name, total_price, date FROM builds ORDER BY date DESC")
        builds = c.fetchall()
        conn.close()

        values = [f"{b[1]} (ID:{b[0]})" for b in builds]
        self.compare_combobox1.configure(values=values)
        self.compare_combobox2.configure(values=values)
        self.compare_combobox3.configure(values=values)

        if values:
            self.compare_combobox1.set(values[0] if values else "")
            self.compare_combobox2.set(values[1] if len(values) > 1 else "")
            self.compare_combobox3.set(values[2] if len(values) > 2 else "")

    def compare_builds(self):
        for widget in self.compare_table.winfo_children():
            widget.destroy()

        selected = []
        selected_ids = []

        for cb in [self.compare_combobox1, self.compare_combobox2, self.compare_combobox3]:
            if cb.get():
                try:
                    build_id = int(cb.get().split("ID:")[1].replace(")", ""))
                    if build_id not in selected_ids:
                        selected_ids.append(build_id)
                        selected.append(build_id)
                except:
                    pass

        if not selected:
            messagebox.showwarning("Нет данных", "Выберите хотя бы одну сборку")
            return

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        builds_data = []
        for build_id in selected:
            c.execute("SELECT id, name, notes, parts_json, total_price, total_watts, date FROM builds WHERE id=?",
                      (build_id,))
            build = c.fetchone()
            if build:
                parts = json.loads(build[3])
                builds_data.append({
                    'id': build[0], 'name': build[1], 'notes': build[2],
                    'parts': parts, 'price': build[4], 'watts': build[5], 'date': build[6]
                })
        conn.close()

        headers = ["Компонент"] + [b['name'][:25] for b in builds_data]
        for i, header in enumerate(headers):
            label = ctk.CTkLabel(self.compare_table, text=header, font=("Arial", 14, "bold"), fg_color="#2c3e50",
                                 corner_radius=5)
            label.grid(row=0, column=i, padx=5, pady=5, sticky="ew")

        component_types = ["CPU", "MB", "RAM", "GPU", "PSU", "SSD"]
        comp_names = {"CPU": "Процессор", "MB": "Материнская плата", "RAM": "Память", "GPU": "Видеокарта",
                      "PSU": "Блок питания", "SSD": "Накопитель"}

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        for row_idx, comp_type in enumerate(component_types, 1):
            ctk.CTkLabel(self.compare_table, text=comp_names[comp_type], font=("Arial", 12, "bold")).grid(row=row_idx,
                                                                                                          column=0,
                                                                                                          padx=5,
                                                                                                          pady=5,
                                                                                                          sticky="w")

            for col_idx, build in enumerate(builds_data, 1):
                part_id = build['parts'].get(comp_type)
                if part_id:
                    c.execute("SELECT name, price FROM parts WHERE id=?", (part_id,))
                    part = c.fetchone()
                    text = f"{part[0]}\n{part[1]}₽" if part else "—"
                else:
                    text = "❌ Нет"
                label = ctk.CTkLabel(self.compare_table, text=text, wraplength=200, justify="left")
                label.grid(row=row_idx, column=col_idx, padx=5, pady=5, sticky="w")

        row_idx += 1
        ctk.CTkLabel(self.compare_table, text="💰 ИТОГО", font=("Arial", 12, "bold")).grid(row=row_idx, column=0, padx=5,
                                                                                          pady=5)
        for col_idx, build in enumerate(builds_data, 1):
            ctk.CTkLabel(self.compare_table, text=f"{build['price']} ₽", font=("Arial", 12, "bold"),
                         text_color="green").grid(row=row_idx, column=col_idx, padx=5, pady=5)

        row_idx += 1
        ctk.CTkLabel(self.compare_table, text="🔋 ПОТРЕБЛЕНИЕ", font=("Arial", 12, "bold")).grid(row=row_idx, column=0,
                                                                                                padx=5, pady=5)
        for col_idx, build in enumerate(builds_data, 1):
            ctk.CTkLabel(self.compare_table, text=f"{build['watts']} Вт", font=("Arial", 12, "bold"),
                         text_color="orange").grid(row=row_idx, column=col_idx, padx=5, pady=5)

        conn.close()

    def setup_budget_tab(self):
        search_frame = ctk.CTkFrame(self.tab_budget)
        search_frame.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(search_frame, text="💰 Готовые сборки до 70 000 ₽", font=("Arial", 16, "bold")).pack(side="left",
                                                                                                         padx=10)
        ctk.CTkButton(search_frame, text="🔄 Обновить", command=self.update_budget_list, fg_color="orange").pack(
            side="right", padx=10)

        self.budget_list = ctk.CTkScrollableFrame(self.tab_budget, label_text="Сборки в бюджете")
        self.budget_list.pack(fill="both", expand=True, padx=10, pady=10)
        self.update_budget_list()

    def update_budget_list(self):
        for widget in self.budget_list.winfo_children():
            widget.destroy()

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        c.execute(
            "SELECT id, name, total_price, notes, date FROM builds WHERE total_price <= 70000 ORDER BY total_price DESC")
        builds = c.fetchall()
        conn.close()

        if not builds:
            ctk.CTkLabel(self.budget_list, text="Нет сборок до 70 000 ₽. Создайте новую в конструкторе!",
                         font=("Arial", 14), text_color="gray").pack(pady=50)
            return

        for build in builds:
            card = ctk.CTkFrame(self.budget_list, corner_radius=10, border_width=1)
            card.pack(fill="x", pady=5, padx=5)

            header = ctk.CTkFrame(card, fg_color="transparent")
            header.pack(fill="x", padx=10, pady=5)

            ctk.CTkLabel(header, text=f"📌 {build[1]}", font=("Arial", 14, "bold")).pack(side="left")
            ctk.CTkLabel(header, text=f"💰 {build[2]} ₽", font=("Arial", 16, "bold"), text_color="green").pack(
                side="right")

            if build[3]:
                ctk.CTkLabel(card, text=f"📝 {build[3]}", font=("Arial", 10), text_color="orange").pack(anchor="w",
                                                                                                       padx=10, pady=2)

            btn_frame = ctk.CTkFrame(card, fg_color="transparent")
            btn_frame.pack(fill="x", padx=10, pady=5)

            ctk.CTkButton(btn_frame, text="📋 Загрузить", width=120,
                          command=lambda b=build: self.load_build_to_constructor(b[0])).pack(side="left", padx=5)
            ctk.CTkButton(btn_frame, text="📄 Экспорт", width=100,
                          command=lambda b=build: self.export_saved_build(b[0])).pack(side="left", padx=5)

    def setup_examples_tab(self):
        examples_frame = ctk.CTkScrollableFrame(self.tab_examples, label_text="🎮 Примеры готовых сборок")
        examples_frame.pack(fill="both", expand=True, padx=10, pady=10)

        conn = sqlite3.connect('compik.db')
        c = conn.cursor()

        # Бюджетная сборка
        build1_frame = ctk.CTkFrame(examples_frame, corner_radius=10, border_width=2, border_color="#00ff88")
        build1_frame.pack(fill="x", pady=10, padx=10)

        ctk.CTkLabel(build1_frame, text="🎮 БЮДЖЕТНАЯ ИГРОВАЯ (~67 000 ₽)", font=("Arial", 18, "bold"),
                     text_color="#00ff88").pack(anchor="w", padx=15, pady=10)

        components1 = [
            ("Процессор", "AMD Ryzen 5 7500F", "15 500 ₽"),
            ("Материнская плата", "Gigabyte B650M DS3H", "10 500 ₽"),
            ("Оперативная память", "Kingston Fury DDR5 16GB", "6 500 ₽"),
            ("Видеокарта", "RTX 3060 12GB", "27 500 ₽"),
            ("Блок питания", "Chieftec 500W", "3 500 ₽"),
            ("SSD", "Kingston NV2 500GB", "3 500 ₽"),
        ]

        for comp, name, price in components1:
            frame = ctk.CTkFrame(build1_frame, fg_color="transparent")
            frame.pack(fill="x", padx=15, pady=2)
            ctk.CTkLabel(frame, text=f"{comp}:", width=120, anchor="w").pack(side="left")
            ctk.CTkLabel(frame, text=name, anchor="w").pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(frame, text=price, text_color="green").pack(side="right")

        btn1 = ctk.CTkButton(build1_frame, text="📋 СОБРАТЬ ЭТОТ ПК", command=lambda: self.load_example_build("budget"),
                             fg_color="#00ff88", text_color="black", width=200, height=35)
        btn1.pack(pady=10)

        # Средняя сборка
        build2_frame = ctk.CTkFrame(examples_frame, corner_radius=10, border_width=2, border_color="#ff8800")
        build2_frame.pack(fill="x", pady=10, padx=10)

        ctk.CTkLabel(build2_frame, text="⚡ СРЕДНЯЯ ИГРОВАЯ (~108 000 ₽)", font=("Arial", 18, "bold"),
                     text_color="#ff8800").pack(anchor="w", padx=15, pady=10)

        components2 = [
            ("Процессор", "AMD Ryzen 5 7600X", "20 500 ₽"),
            ("Материнская плата", "ASUS TUF Gaming B650-Plus", "16 500 ₽"),
            ("Оперативная память", "Kingston Fury DDR5 32GB", "11 500 ₽"),
            ("Видеокарта", "RTX 4060 Ti 8GB", "39 500 ₽"),
            ("Блок питания", "Corsair RM750e 750W", "10 500 ₽"),
            ("SSD", "Samsung 980 Pro 1TB", "9 500 ₽"),
        ]

        for comp, name, price in components2:
            frame = ctk.CTkFrame(build2_frame, fg_color="transparent")
            frame.pack(fill="x", padx=15, pady=2)
            ctk.CTkLabel(frame, text=f"{comp}:", width=120, anchor="w").pack(side="left")
            ctk.CTkLabel(frame, text=name, anchor="w").pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(frame, text=price, text_color="green").pack(side="right")

        btn2 = ctk.CTkButton(build2_frame, text="📋 СОБРАТЬ ЭТОТ ПК", command=lambda: self.load_example_build("medium"),
                             fg_color="#ff8800", width=200, height=35)
        btn2.pack(pady=10)

        # Топовая сборка
        build3_frame = ctk.CTkFrame(examples_frame, corner_radius=10, border_width=2, border_color="#ff3366")
        build3_frame.pack(fill="x", pady=10, padx=10)

        ctk.CTkLabel(build3_frame, text="🔥 ТОПОВАЯ ИГРОВАЯ (~186 000 ₽)", font=("Arial", 18, "bold"),
                     text_color="#ff3366").pack(anchor="w", padx=15, pady=10)

        components3 = [
            ("Процессор", "AMD Ryzen 7 7800X3D", "38 500 ₽"),
            ("Материнская плата", "ASUS ROG Strix B650E-F", "22 500 ₽"),
            ("Оперативная память", "Kingston Fury DDR5 32GB", "11 500 ₽"),
            ("Видеокарта", "RTX 4070 Ti 12GB", "78 500 ₽"),
            ("Блок питания", "Seasonic 850W", "13 500 ₽"),
            ("SSD", "Samsung 990 Pro 2TB", "19 500 ₽"),
        ]

        for comp, name, price in components3:
            frame = ctk.CTkFrame(build3_frame, fg_color="transparent")
            frame.pack(fill="x", padx=15, pady=2)
            ctk.CTkLabel(frame, text=f"{comp}:", width=120, anchor="w").pack(side="left")
            ctk.CTkLabel(frame, text=name, anchor="w").pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(frame, text=price, text_color="green").pack(side="right")

        btn3 = ctk.CTkButton(build3_frame, text="📋 СОБРАТЬ ЭТОТ ПК", command=lambda: self.load_example_build("top"),
                             fg_color="#ff3366", width=200, height=35)
        btn3.pack(pady=10)

        conn.close()

    def load_example_build(self, build_type):
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        parts = {}

        if build_type == "budget":
            c.execute("SELECT id FROM parts WHERE name LIKE '%7500F%' LIMIT 1")
            cpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%B650M DS3H%' LIMIT 1")
            mb = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%DDR5 16GB%' AND type='RAM' LIMIT 1")
            ram = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%RTX 3060%' AND type='GPU' LIMIT 1")
            gpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%Chieftec 500W%' LIMIT 1")
            psu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%NV2 500GB%' LIMIT 1")
            ssd = c.fetchone()

            if cpu: parts["CPU"] = cpu[0]
            if mb: parts["MB"] = mb[0]
            if ram: parts["RAM"] = ram[0]
            if gpu: parts["GPU"] = gpu[0]
            if psu: parts["PSU"] = psu[0]
            if ssd: parts["SSD"] = ssd[0]
            self.current_build['notes'] = "Бюджетная игровая сборка для 1080p"

        elif build_type == "medium":
            c.execute("SELECT id FROM parts WHERE name LIKE '%7600X%' LIMIT 1")
            cpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%TUF Gaming B650%' LIMIT 1")
            mb = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%DDR5 32GB%' AND type='RAM' LIMIT 1")
            ram = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%RTX 4060 Ti%' LIMIT 1")
            gpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%RM750e%' LIMIT 1")
            psu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%980 Pro 1TB%' LIMIT 1")
            ssd = c.fetchone()

            if cpu: parts["CPU"] = cpu[0]
            if mb: parts["MB"] = mb[0]
            if ram: parts["RAM"] = ram[0]
            if gpu: parts["GPU"] = gpu[0]
            if psu: parts["PSU"] = psu[0]
            if ssd: parts["SSD"] = ssd[0]
            self.current_build['notes'] = "Средняя игровая сборка для 1440p"

        elif build_type == "top":
            c.execute("SELECT id FROM parts WHERE name LIKE '%7800X3D%' LIMIT 1")
            cpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%ROG Strix B650E%' LIMIT 1")
            mb = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%DDR5 32GB%' AND type='RAM' LIMIT 1")
            ram = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%RTX 4070 Ti%' LIMIT 1")
            gpu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%Seasonic 850W%' LIMIT 1")
            psu = c.fetchone()
            c.execute("SELECT id FROM parts WHERE name LIKE '%990 Pro 2TB%' LIMIT 1")
            ssd = c.fetchone()

            if cpu: parts["CPU"] = cpu[0]
            if mb: parts["MB"] = mb[0]
            if ram: parts["RAM"] = ram[0]
            if gpu: parts["GPU"] = gpu[0]
            if psu: parts["PSU"] = psu[0]
            if ssd: parts["SSD"] = ssd[0]
            self.current_build['notes'] = "Топовая игровая сборка для 4K"

        conn.close()

        if parts:
            self.current_build['parts'] = parts
            self.refresh_build_ui()
            self.check_full_compatibility()
            self.tabview.set("🖥️ Конструктор")
            messagebox.showinfo("Сборка загружена", "Сборка загружена в конструктор!")

    def load_build_to_constructor(self, build_id):
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        c.execute("SELECT parts_json FROM builds WHERE id=?", (build_id,))
        result = c.fetchone()
        conn.close()

        if result:
            self.current_build['parts'] = json.loads(result[0])
            self.current_build['notes'] = ""
            self.refresh_build_ui()
            self.check_full_compatibility()
            self.tabview.set("🖥️ Конструктор")
            messagebox.showinfo("Загружено", "Сборка загружена в конструктор!")

    def export_saved_build(self, build_id):
        conn = sqlite3.connect('compik.db')
        c = conn.cursor()
        c.execute("SELECT name, parts_json, total_price, notes FROM builds WHERE id=?", (build_id,))
        build = c.fetchone()
        conn.close()

        if not build:
            return

        parts = json.loads(build[1])

        # Временно сохраняем в current_build для экспорта
        old_build = self.current_build.copy()
        self.current_build['parts'] = parts
        self.current_build['notes'] = build[3] or ""

        # Обновляем отображение для получения корректной цены и потребления
        self.refresh_build_ui()

        # Экспортируем
        self.export_build()

        # Восстанавливаем старую сборку
        self.current_build = old_build
        self.refresh_build_ui()
        self.check_full_compatibility()


if __name__ == "__main__":
    app = CompikApp()
    app.mainloop()