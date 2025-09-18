import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
import pandas as pd
from datetime import datetime
from collections import defaultdict
from database import DatabaseManager
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

class FilterableHeader:
    def __init__(self, parent, column_name, tree, column_index, data_source, root):
        self.column_name = column_name
        self.tree = tree
        self.column_index = column_index
        self.data_source = data_source
        self.root = root
        self.filter_values = set()
        self.current_filter = None
        
        # Создаем фрейм для заголовка с кнопкой фильтра
        self.header_frame = tk.Frame(parent, bg='white', relief='raised', bd=1)
        
        # Название колонки
        self.label = tk.Label(self.header_frame, text=column_name, bg='white', font=('Arial', 9, 'bold'))
        self.label.pack(side=tk.LEFT, padx=2, pady=2)
        
        # Кнопка фильтра
        self.filter_btn = tk.Button(self.header_frame, text="▼", width=2, height=1, 
                                   command=self.show_filter_menu, bg='lightgray', font=('Arial', 8))
        self.filter_btn.pack(side=tk.RIGHT, padx=2, pady=2)
        
        # Выпадающее меню
        self.filter_menu = None
        
    def show_filter_menu(self):
        if self.filter_menu:
            self.filter_menu.destroy()
            
        self.filter_menu = tk.Toplevel(self.root)
        self.filter_menu.title(f"Фильтр: {self.column_name}")
        self.filter_menu.geometry("300x400")
        self.filter_menu.transient(self.root)
        self.filter_menu.grab_set()
        
        # Получаем уникальные значения из данных
        unique_values = set()
        for item in self.data_source:
            if len(item) > self.column_index:
                value = str(item[self.column_index]).strip()
                if value:
                    unique_values.add(value)
        
        # Список значений с чекбоксами
        self.checkboxes = {}
        main_frame = tk.Frame(self.filter_menu)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Прокручиваемый фрейм
        canvas = tk.Canvas(main_frame)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Добавляем чекбоксы для каждого значения
        for value in sorted(unique_values):
            var = tk.BooleanVar()
            if self.current_filter is None or value in self.current_filter:
                var.set(True)
            cb = tk.Checkbutton(scrollable_frame, text=value, variable=var, 
                               command=lambda v=value, var=var: self.toggle_filter(v, var.get()))
            cb.pack(anchor='w', padx=5, pady=2)
            self.checkboxes[value] = var
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Кнопки управления
        btn_frame = tk.Frame(self.filter_menu)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
        tk.Button(btn_frame, text="Выбрать все", command=self.select_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Снять все", command=self.deselect_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Применить", command=self.apply_filter).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="Сбросить", command=self.reset_filter).pack(side=tk.RIGHT, padx=5)
    
    def toggle_filter(self, value, selected):
        if selected:
            self.filter_values.add(value)
        else:
            self.filter_values.discard(value)
    
    def select_all(self):
        for var in self.checkboxes.values():
            var.set(True)
        self.filter_values = set(self.checkboxes.keys())
    
    def deselect_all(self):
        for var in self.checkboxes.values():
            var.set(False)
        self.filter_values.clear()
    
    def apply_filter(self):
        self.current_filter = self.filter_values.copy()
        self.filter_menu.destroy()
        self.filter_menu = None
        
        # Обновляем цвет кнопки фильтра
        if self.current_filter:
            self.filter_btn.config(bg='lightblue', text='●')
        else:
            self.filter_btn.config(bg='lightgray', text='▼')
        
        # Применяем фильтр к таблице
        self.apply_filter_to_tree()
    
    def reset_filter(self):
        self.current_filter = None
        self.filter_values.clear()
        for var in self.checkboxes.values():
            var.set(True)
        self.filter_btn.config(bg='lightgray', text='▼')
        self.apply_filter_to_tree()
    
    def apply_filter_to_tree(self):
        # Очищаем таблицу
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Добавляем отфильтрованные данные
        for item in self.data_source:
            if len(item) > self.column_index:
                value = str(item[self.column_index]).strip()
                if self.current_filter is None or value in self.current_filter:
                    self.tree.insert('', tk.END, values=item)

class GeoMetalApp:
    def __init__(self, root):
        self.root = root
        # Настройка уже выполнена в main()
        
        # Инициализация базы данных
        self.db = DatabaseManager()
        
        # Текущие выбранные элементы
        self.selected_organization_id = None
        self.selected_object_id = None
        self.selected_site_id = None
        
        # Инициализируем пустые данные
        self.objects_data = []
        self.sites_data = []
        self.site_data = []
        self.organizations_data = {}
        
        # Настраиваем горячие клавиши для копирования и вставки
        self.setup_keyboard_shortcuts()
        
        # Создаем основной контейнер
        self.create_main_layout()
        
        # Создаем левую панель
        self.create_left_panel()
        
        # Создаем основную область контента
        self.create_main_content()
        
        # Загружаем данные из БД
        self.load_data()
    
    def format_date(self, date_value):
        """Форматирование даты - убираем время, оставляем только дату в формате DD.MM.YYYY"""
        if not date_value:
            return ""

        try:
            from datetime import datetime
            
            # Если это строка с датой и временем
            if isinstance(date_value, str):
                # Убираем время, если оно есть
                if ' ' in date_value:
                    date_part = date_value.split(' ')[0]
                else:
                    date_part = date_value
                
                # Парсим дату в формате YYYY-MM-DD
                if '-' in date_part and len(date_part.split('-')) == 3:
                    year, month, day = date_part.split('-')
                    return f"{day.zfill(2)}.{month.zfill(2)}.{year}"
                # Если уже в формате DD.MM.YYYY, возвращаем как есть
                elif '.' in date_part and len(date_part.split('.')) == 3:
                    return date_part
                else:
                    return date_part
            else:
                # Если это объект datetime
                if hasattr(date_value, 'date'):
                    date_obj = date_value.date()
                    return f"{date_obj.day:02d}.{date_obj.month:02d}.{date_obj.year}"
                else:
                    return str(date_value)
        except:
            # Если не удалось распарсить, возвращаем как есть
            return str(date_value)

    def validate_date_format(self, date_string):
        """Валидация формата даты ДД.ММ.ГГГГ"""
        if not date_string:
            return True  # Пустая дата допустима
        
        try:
            # Проверяем формат ДД.ММ.ГГГГ
            if len(date_string.split('.')) != 3:
                return False
            
            day, month, year = date_string.split('.')
            
            # Проверяем, что все части - числа
            if not (day.isdigit() and month.isdigit() and year.isdigit()):
                return False
            
            # Проверяем диапазоны
            day_int = int(day)
            month_int = int(month)
            year_int = int(year)
            
            if not (1 <= day_int <= 31):
                return False
            if not (1 <= month_int <= 12):
                return False
            if not (1900 <= year_int <= 2100):
                return False
            
            # Проверяем корректность даты
            from datetime import datetime
            datetime(year_int, month_int, day_int)
            return True
            
        except (ValueError, TypeError):
            return False

    def load_data(self):
        """Загрузка данных из базы данных"""
        # Загружаем организации
        self.load_organizations()
        
        # Загружаем все объекты
        self.load_objects()
        
        # Загружаем все площадки
        self.load_sites()
        
        # Загружаем все данные площадок
        self.load_site_data()
    
    def setup_keyboard_shortcuts(self):
        """Настройка горячих клавиш для копирования и вставки"""
        # Привязываем Ctrl+C и Ctrl+V ко всем Entry виджетам (английская раскладка)
        self.root.bind_all('<Control-c>', self.copy_text)
        self.root.bind_all('<Control-v>', self.paste_text)
        self.root.bind_all('<Control-x>', self.cut_text)
        
        # Универсальный обработчик для всех раскладок
        self.root.bind_all('<Control-KeyPress>', self.on_key_press)
    
    def copy_text(self, event):
        """Копирование текста"""
        try:
            widget = event.widget
            if isinstance(widget, (tk.Entry, ttk.Entry)):
                if widget.selection_present():
                    widget.clipboard_clear()
                    widget.clipboard_append(widget.selection_get())
            elif isinstance(widget, tk.Listbox):
                selection = widget.curselection()
                if selection:
                    widget.clipboard_clear()
                    widget.clipboard_append(widget.get(selection[0]))
            elif isinstance(widget, ttk.Treeview):
                selection = widget.selection()
                if selection:
                    item = widget.item(selection[0])
                    values = item['values']
                    if values:
                        # Копируем все значения строки, разделенные табуляцией
                        text_to_copy = '\t'.join(str(v) for v in values)
                        widget.clipboard_clear()
                        widget.clipboard_append(text_to_copy)
        except:
            pass
    
    def paste_text(self, event):
        """Вставка текста"""
        try:
            widget = event.widget
            if isinstance(widget, (tk.Entry, ttk.Entry)):
                widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
                widget.insert(tk.INSERT, widget.clipboard_get())
        except:
            pass
    
    def cut_text(self, event):
        """Вырезание текста"""
        try:
            widget = event.widget
            if isinstance(widget, (tk.Entry, ttk.Entry)):
                if widget.selection_present():
                    widget.clipboard_clear()
                    widget.clipboard_append(widget.selection_get())
                    widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
        except:
            pass
    
    def on_key_press(self, event):
        """Обработка нажатий клавиш для разных раскладок"""
        try:
            # Получаем символ клавиши
            char = event.char.lower()
            
            # Проверяем, что нажат Ctrl
            if event.state & 0x4:  # Ctrl нажат
                if char == 'c' or char == 'с':  # C или С (русская)
                    self.copy_text(event)
                elif char == 'v' or char == 'в':  # V или В (русская)
                    self.paste_text(event)
                elif char == 'x' or char == 'х':  # X или Х (русская)
                    self.cut_text(event)
        except:
            pass
    
    def load_organizations(self):
        """Загрузка организаций в список"""
        self.org_listbox.delete(0, tk.END)
        organizations = self.db.get_organizations()
        self.organizations_data = {}
        
        for org_id, name, description in organizations:
            self.org_listbox.insert(tk.END, name)
            self.organizations_data[name] = org_id
    
    def load_objects(self):
        """Загрузка объектов в таблицу"""
        # Очищаем таблицу
        for item in self.object_tree.get_children():
            self.object_tree.delete(item)
        
        # Проверяем, выбрана ли организация
        if not self.selected_organization_id:
            # Если организация не выбрана, оставляем таблицу пустой
            self.objects_data = []
            return
        
        # Загружаем объекты для выбранной организации
        objects = self.db.get_objects(self.selected_organization_id)
        self.objects_data = []
        
        for obj_id, name, address, sites_count in objects:
            self.object_tree.insert('', tk.END, values=(name, str(sites_count), address))
            self.objects_data.append((name, str(sites_count), address))
    
    def load_sites(self):
        """Загрузка площадок в таблицу с агрегированными данными"""
        # Очищаем таблицу
        for item in self.site_tree.get_children():
            self.site_tree.delete(item)
        
        # Проверяем, выбраны ли организация и объект
        if not self.selected_organization_id or not self.selected_object_id:
            # Если не выбраны организация или объект, оставляем таблицу пустой
            self.sites_data = []
            self.site_items_to_ids = {}
            self.original_sites_data = []
            return
        
        # Загружаем площадки с агрегированными данными
        sites = self.db.get_sites_with_aggregated_data(self.selected_object_id)
        
        
        self.sites_data = []
        self.site_items_to_ids = {}  # Словарь для соответствия элементов таблицы и ID площадок
        self.original_sites_data = []  # Оригинальные данные с ID для фильтрации
        
        for site_id, object_id, name, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract, total_linear_meters, work_types, material in sites:
            # Преобразуем None в пустые строки для отображения
            work_date = self.format_date(work_date) if work_date else ""
            joints_count = joints_count or 0
            conclusion = conclusion or ""
            conclusion_date = self.format_date(conclusion_date) if conclusion_date else ""
            invoice_number = invoice_number or ""
            invoice_date = self.format_date(invoice_date) if invoice_date else ""
            folder = folder or ""
            contract = contract or ""
            total_linear_meters = total_linear_meters or 0
            work_types = work_types or ""
            
            # Отображаем агрегированные данные
            item = self.site_tree.insert('', tk.END, values=(
                name, work_date, joints_count, conclusion, conclusion_date, 
                invoice_number, invoice_date, folder, contract, work_types, material, total_linear_meters
            ))
            
            
            # Сохраняем соответствие между элементом таблицы и ID площадки
            self.site_items_to_ids[item] = site_id
            
            # Сохраняем данные для отображения
            display_data = (
                name, work_date, joints_count, conclusion, conclusion_date,
                invoice_number, invoice_date, folder, contract, work_types, material, total_linear_meters
            )
            self.sites_data.append(display_data)

            # Сохраняем оригинальные данные с ID для фильтрации
            self.original_sites_data.append((
                site_id, object_id, name, work_date, joints_count, conclusion, conclusion_date,
                invoice_number, invoice_date, folder, contract, total_linear_meters, work_types, material
            ))
    
    def load_site_data(self):
        """Загрузка данных площадок в таблицу"""
        # Очищаем таблицу
        for item in self.site_data_tree.get_children():
            self.site_data_tree.delete(item)
        
        # Проверяем, выбраны ли организация, объект и площадка
        if not self.selected_organization_id or not self.selected_object_id or not self.selected_site_id:
            # Если не выбраны организация, объект или площадка, оставляем таблицу пустой
            self.site_data = []
            return
        
        # Загружаем данные площадок для выбранной площадки
        site_data = self.db.get_site_data(self.selected_site_id)
        # Получаем актуальные номер счета и дату счета из таблицы sites
        site_info = self.db.get_site_by_id(self.selected_site_id)
        site_invoice_number = site_info[7] if site_info and len(site_info) > 7 else None  # invoice_number
        site_invoice_date = site_info[8] if site_info and len(site_info) > 8 else None   # invoice_date
        
        self.site_data = []
        
        for data_id, name, conclusion, conclusion_date, application, application_date, work_date, material, pipe_joint, joints_count, linear_meters, weld_number, connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, attachment, device, work_type, invoice_number, invoice_date, folder, contract in site_data:
            # Преобразуем None в пустые строки для отображения и форматируем даты
            values = []
            # Используем данные из site_data для номера счета и даты счета
            # Форматируем дату счета, убирая время
            formatted_invoice_date = self.format_date(invoice_date) if invoice_date else ""
            # Форматируем все остальные даты тоже
            formatted_conclusion_date = self.format_date(conclusion_date) if conclusion_date else ""
            formatted_application_date = self.format_date(application_date) if application_date else ""
            formatted_work_date = self.format_date(work_date) if work_date else ""
            
            data_values = [name, conclusion, formatted_conclusion_date, application, formatted_application_date, formatted_work_date, material, pipe_joint, linear_meters, joints_count, weld_number, connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, attachment, device, work_type, invoice_number, formatted_invoice_date, folder, contract]
            
            # Даты уже отформатированы заранее, просто добавляем все значения
            for i, value in enumerate(data_values):
                if value is not None:
                    values.append(str(value))
                else:
                    values.append("")
            
            self.site_data_tree.insert('', tk.END, values=values)
            self.site_data.append(tuple(values))
    
    def on_organization_select(self, event):
        """Обработчик выбора организации"""
        selection = self.org_listbox.curselection()
        if selection:
            org_name = self.org_listbox.get(selection[0])
            self.selected_organization_id = self.organizations_data[org_name]
            
            # Загружаем объекты для выбранной организации
            self.load_objects()
            
            # Очищаем площадки и данные при смене организации
            self.selected_object_id = None
            self.selected_site_id = None
            self.load_sites()
            self.load_site_data()
    
    def load_objects_for_organization(self, organization_id):
        """Загрузка объектов для конкретной организации"""
        # Очищаем таблицу
        for item in self.object_tree.get_children():
            self.object_tree.delete(item)
        
        # Проверяем, выбрана ли организация
        if not organization_id:
            # Если организация не выбрана, оставляем таблицу пустой
            self.objects_data = []
            return
        
        # Загружаем объекты для организации
        objects = self.db.get_objects(organization_id)
        self.objects_data = []
        
        for obj_id, name, address, sites_count in objects:
            self.object_tree.insert('', tk.END, values=(name, str(sites_count), address))
            self.objects_data.append((name, str(sites_count), address))
    
    def on_object_select(self, event):
        """Обработчик выбора объекта"""
        selection = self.object_tree.selection()
        if selection:
            item = self.object_tree.item(selection[0])
            obj_name = item['values'][0]
            
            # Находим ID объекта по имени
            objects = self.db.get_objects(self.selected_organization_id)
            for obj_id, name, address, sites_count in objects:
                if name == obj_name:
                    self.selected_object_id = obj_id
                    break
            
            # Загружаем площадки для выбранного объекта
            self.selected_site_id = None  # Очищаем выбранную площадку
            self.load_sites()
            self.load_site_data()  # Очищаем данные площадки
    
    def on_site_select(self, event):
        """Обработчик выбора площадки"""
        selection = self.site_tree.selection()
        if selection:
            item = self.site_tree.item(selection[0])
            site_name = item['values'][0]  # Название в первой колонке
            
            # Находим ID площадки по имени
            sites = self.db.get_sites_with_aggregated_data(self.selected_object_id)
            for site_id, object_id, name, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract, total_linear_meters, work_types, material in sites:
                if name == site_name:
                    self.selected_site_id = site_id
                    break
            
            # Загружаем данные площадки для выбранной площадки
            self.load_site_data()
    
    def create_main_layout(self):
        # Основной фрейм с современным дизайном
        self.main_frame = ttk.Frame(self.root, padding=10)
        self.main_frame.pack(fill=BOTH, expand=True)
        
    def create_left_panel(self):
        # Левая панель с современным дизайном
        self.left_panel = ttk.Frame(self.main_frame, width=200)
        self.left_panel.pack(side=LEFT, fill=Y, padx=(0, 10))
        self.left_panel.pack_propagate(False)
        
        # Организации (перемещено наверх)
        org_frame = ttk.LabelFrame(self.left_panel, text="Организации", padding=5)
        org_frame.pack(fill=X, padx=5, pady=3)
        
        # Список организаций
        self.org_listbox = tk.Listbox(org_frame, font=('Arial', 9), height=4)
        self.org_listbox.pack(fill=X, padx=5, pady=5)
        
        # Привязываем обработчик выбора организации
        self.org_listbox.bind('<<ListboxSelect>>', self.on_organization_select)
        
        # Действия
        actions_frame = ttk.LabelFrame(self.left_panel, text="Действия", padding=5)
        actions_frame.pack(fill=X, padx=5, pady=3)
        
        # Кнопки действий для организаций
        ttk.Button(actions_frame, text="+ Организацию", command=self.add_organization, 
                  bootstyle="outline-success", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="- Организацию", command=self.remove_organization, 
                  bootstyle="outline-danger", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="Ред. Организацию", command=self.edit_organization, 
                  bootstyle="outline-primary", width=20).pack(fill=X, pady=1)
        
        # Кнопки действий для объектов
        ttk.Button(actions_frame, text="+ Объект", command=self.add_object, 
                  bootstyle="outline-success", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="- Объект", command=self.remove_object, 
                  bootstyle="outline-danger", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="Ред. Объект", command=self.edit_object, 
                  bootstyle="outline-primary", width=20).pack(fill=X, pady=1)
        
        # Кнопки действий для площадок
        ttk.Button(actions_frame, text="+ Площадка", command=self.add_site_or_data, 
                  bootstyle="outline-success", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="- Площадка", command=self.remove_site, 
                  bootstyle="outline-danger", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="Ред. Площадка", command=self.edit_site, 
                  bootstyle="outline-primary", width=20).pack(fill=X, pady=1)
        ttk.Button(actions_frame, text="Импорт данных", command=self.import_data_from_excel, 
                  bootstyle="outline-info", width=20).pack(fill=X, pady=1)
        
        # Площадка
        site_frame = ttk.LabelFrame(self.left_panel, text="Площадка", padding=5)
        site_frame.pack(fill=X, padx=5, pady=3)
        
        ttk.Button(site_frame, text="Фильтр площадок", command=self.show_site_filter_menu, 
                  bootstyle="outline-info", width=20).pack(fill=X, pady=1)
        ttk.Button(site_frame, text="Сбросить фильтр", command=self.reset_site_filters, 
                  bootstyle="outline-secondary", width=20).pack(fill=X, pady=1)
        ttk.Button(site_frame, text="Установить № счета", command=self.set_invoice_number, 
                  bootstyle="outline-warning", width=20).pack(fill=X, pady=1)
        ttk.Button(site_frame, text="Экспорт площадок", command=self.export_sites_to_excel, 
                  bootstyle="outline-success", width=20).pack(fill=X, pady=1)
        
        # Данные
        data_frame = ttk.LabelFrame(self.left_panel, text="Данные", padding=5)
        data_frame.pack(fill=X, padx=5, pady=3)
        
        ttk.Button(data_frame, text="Экспорт", command=self.export_data_to_excel, 
                  bootstyle="outline-info", width=20).pack(fill=X, pady=1)
        ttk.Button(data_frame, text="Экспорт в Word", command=self.export_data_to_word, 
                  bootstyle="outline-warning", width=20).pack(fill=X, pady=1)
        ttk.Button(data_frame, text="Экспорт Word 2", command=self.export_data_to_word2, 
                  bootstyle="outline-info", width=20).pack(fill=X, pady=1)
        ttk.Button(data_frame, text="Создать заявку", command=self.create_application, 
                  bootstyle="outline-success", width=20).pack(fill=X, pady=1)
        ttk.Button(data_frame, text="Фильтр данных", command=self.show_data_filter_menu, 
                  bootstyle="outline-info", width=20).pack(fill=X, pady=1)
        ttk.Button(data_frame, text="Сбросить фильтр", command=self.reset_data_filters, 
                  bootstyle="outline-secondary", width=20).pack(fill=X, pady=1)
    
    def create_main_content(self):
        # Основная область контента
        self.content_frame = ttk.Frame(self.main_frame)
        self.content_frame.pack(side=RIGHT, fill=BOTH, expand=True)
        
        # Создаем таблицы
        self.create_object_table()
        self.create_site_table()
        self.create_site_data_table()
    
    def create_object_table(self):
        # Таблица объектов
        obj_frame = ttk.LabelFrame(self.content_frame, text="Объект", padding=10)
        obj_frame.pack(fill=X, padx=5, pady=5)
        
        # Создаем Treeview для таблицы объектов
        columns = ('название', 'кол-во площадок', 'адрес')
        self.object_tree = ttk.Treeview(obj_frame, columns=columns, show='headings', height=2, bootstyle="light")
        
        # Настройка заголовков
        for col in columns:
            self.object_tree.heading(col, text=col, anchor=CENTER)
            self.object_tree.column(col, width=150, anchor=CENTER)
        
        # Скроллбар для таблицы объектов
        obj_scrollbar = ttk.Scrollbar(obj_frame, orient=VERTICAL, command=self.object_tree.yview, bootstyle="light")
        self.object_tree.configure(yscrollcommand=obj_scrollbar.set)
        
        self.object_tree.pack(side=LEFT, fill=BOTH, expand=True)
        obj_scrollbar.pack(side=RIGHT, fill=Y)
        
        # Привязываем обработчик выбора объекта
        self.object_tree.bind('<<TreeviewSelect>>', self.on_object_select)
        
        # Добавляем данные
        for obj in self.objects_data:
            self.object_tree.insert('', tk.END, values=obj)
    
    def create_site_table(self):
        # Таблица площадок
        site_frame = ttk.LabelFrame(self.content_frame, text="Площадка", padding=10)
        site_frame.pack(fill=X, padx=5, pady=5)
        
        # Создаем контейнер для таблицы и скроллбаров
        table_container = ttk.Frame(site_frame)
        table_container.pack(fill=BOTH, expand=True, padx=5, pady=5)
        
        # Создаем Treeview для таблицы площадок
        columns = ('название', 'дата работ', 'стыков', 'заключение', 
                  'дата заключения', 'счёт', 'дата счёта', 'папка', 'договор', 
                  'вид работ', 'материал', 'погонных метров')
        self.site_tree = ttk.Treeview(table_container, columns=columns, show='headings', height=10, bootstyle="light", selectmode='extended')
        
        # Настройка заголовков и размеров колонок
        column_widths = {
            'название': 300,
            'дата работ': 80,
            'стыков': 60,
            'заключение': 120,
            'дата заключения': 100,
            'счёт': 60,
            'дата счёта': 80,
            'папка': 80,
            'договор': 60,
            'вид работ': 70,
            'материал': 120,
            'погонных метров': 100
        }
        
        for col in columns:
            self.site_tree.heading(col, text=col, anchor=CENTER)
            width = column_widths.get(col, 100)  # По умолчанию 100px если колонка не найдена
            self.site_tree.column(col, width=width, anchor=CENTER)
        
        # Вертикальный скроллбар для таблицы площадок
        site_v_scrollbar = ttk.Scrollbar(table_container, orient=VERTICAL, command=self.site_tree.yview, bootstyle="light")
        self.site_tree.configure(yscrollcommand=site_v_scrollbar.set)
        
        # Горизонтальный скроллбар для таблицы площадок
        site_h_scrollbar = ttk.Scrollbar(table_container, orient=HORIZONTAL, command=self.site_tree.xview, bootstyle="light")
        self.site_tree.configure(xscrollcommand=site_h_scrollbar.set)
        
        # Размещаем элементы
        self.site_tree.grid(row=0, column=0, sticky='nsew')
        site_v_scrollbar.grid(row=0, column=1, sticky='ns')
        site_h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        # Настройка весов для растягивания
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)
        
        # Привязываем обработчик выбора площадки
        self.site_tree.bind('<<TreeviewSelect>>', self.on_site_select)
        
        # Добавляем горячие клавиши для фильтрации площадок (Ctrl+F для фильтрации, Ctrl+R для сброса)
        def on_key_press_sites(event):
            if event.state & 0x4:  # Ctrl нажат
                if event.keysym == 'f':
                    self.show_site_filter_menu()
                elif event.keysym == 'r':
                    self.reset_site_filters()
        
        self.site_tree.bind("<KeyPress>", on_key_press_sites)
        self.site_tree.focus_set()
    
    
    def create_site_data_table(self):
        # Таблица данных площадки
        data_frame = ttk.LabelFrame(self.content_frame, text="Данные площадки", padding=10)
        data_frame.pack(fill=BOTH, expand=True, padx=5, pady=5)
        
        # Создаем фрейм для таблицы и скроллбаров
        table_container = ttk.Frame(data_frame)
        table_container.pack(fill=BOTH, expand=True, padx=5, pady=5)
        
        # Создаем Treeview для таблицы данных площадки
        columns = ('название', 'заключение', 'дата заключения', 'заявка', 'дата заявка', 'дата работ', 
                  'материал', 'труба, стык', 'пог. метры', 'поряд. номер', '№ шва', 'тип соединения',
                  'обнаруженные дефекты', 'объем оценка', 'сварщик 1', 'сварщик 2', 'сварщик 3',
                  'приложение', 'прибор', 'вид работ', 'счёт', 'дата счёта', 'папка', 'договор')
        self.site_data_tree = ttk.Treeview(table_container, columns=columns, show='headings', height=10, bootstyle="light")
        
        # Настройка заголовков
        for col in columns:
            self.site_data_tree.heading(col, text=col, anchor=CENTER)
            self.site_data_tree.column(col, width=100, anchor=CENTER)
        
        # Вертикальный скроллбар
        data_scrollbar_y = ttk.Scrollbar(table_container, orient=VERTICAL, command=self.site_data_tree.yview, bootstyle="light")
        self.site_data_tree.configure(yscrollcommand=data_scrollbar_y.set)
        
        # Горизонтальный скроллбар
        data_scrollbar_x = ttk.Scrollbar(table_container, orient=HORIZONTAL, command=self.site_data_tree.xview, bootstyle="light")
        self.site_data_tree.configure(xscrollcommand=data_scrollbar_x.set)
        
        # Размещение элементов с правильной структурой
        self.site_data_tree.grid(row=0, column=0, sticky='nsew')
        data_scrollbar_y.grid(row=0, column=1, sticky='ns')
        data_scrollbar_x.grid(row=1, column=0, sticky='ew')
        
        # Настройка весов для правильного растягивания
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)
        
        # Добавляем данные
        for data in self.site_data:
            self.site_data_tree.insert('', tk.END, values=data)
        
        # Создаем контекстное меню для фильтрации
        self.create_context_menu_for_site_data()
        
        # Добавляем inline-редактирование
        self.setup_inline_editing()
        
        # Добавляем подсказку
        hint_label = tk.Label(data_frame, text="💡 Импорт: Выберите объект → Импорт (создаст площадку автоматически) | Фильтрация: Ctrl+F | Сброс: Ctrl+R", 
                             bg='#f0f0f0', font=('Arial', 8), fg='#666666')
        hint_label.pack(pady=2)
    
    def create_context_menu_for_site_data(self):
        # Добавляем обработчик для клавиатуры (Ctrl+F для фильтрации, Ctrl+R для сброса)
        def on_key_press(event):
            if event.state & 0x4:  # Ctrl нажат
                if event.keysym == 'f':
                    self.show_data_filter_menu()
                elif event.keysym == 'r':
                    self.reset_data_filters()
        
        self.site_data_tree.bind("<KeyPress>", on_key_press)
        self.site_data_tree.focus_set()  # Устанавливаем фокус для обработки клавиш
    
    def setup_inline_editing(self):
        """Настройка inline-редактирования для таблицы данных площадки"""
        # Переменные для редактирования
        self.editing_item = None
        self.editing_column = None
        self.edit_entry = None
        
        # Привязываем события
        self.site_data_tree.bind("<Double-1>", self.start_edit)  # Двойной клик для начала редактирования
        self.site_data_tree.bind("<Button-1>", self.on_click)    # Одинарный клик для выбора
        self.site_data_tree.bind("<Return>", self.start_edit)    # Enter для начала редактирования
        self.site_data_tree.bind("<Escape>", self.cancel_edit)   # Escape для отмены редактирования
    
    def on_click(self, event):
        """Обработка клика по таблице"""
        # Отменяем редактирование при клике в другое место
        if self.editing_item:
            self.finish_edit()
    
    def start_edit(self, event=None):
        """Начало редактирования ячейки"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для редактирования данных")
            return
        
        # Получаем выбранный элемент
        selection = self.site_data_tree.selection()
        if not selection:
            return
        
        item = selection[0]
        
        # Получаем колонку для редактирования
        if event and hasattr(event, 'x'):
            # Определяем колонку по координатам клика
            column = self.site_data_tree.identify_column(event.x)
            if column:
                column_index = int(column.replace('#', '')) - 1
            else:
                column_index = 0
        else:
            column_index = 0  # По умолчанию первая колонка
        
        # Проверяем, что колонка существует
        columns = ('название', 'заключение', 'дата заключения', 'заявка', 'дата заявка', 'дата работ', 
                  'материал', 'труба, стык', 'пог. метры', 'поряд. номер', '№ шва', 'тип соединения',
                  'обнаруженные дефекты', 'объем оценка', 'сварщик 1', 'сварщик 2', 'сварщик 3',
                  'приложение', 'прибор', 'вид работ', 'счёт', 'дата счёта', 'папка', 'договор')
        
        if column_index >= len(columns):
            return
        
        # Завершаем предыдущее редактирование, если оно было
        if self.editing_item:
            self.finish_edit()
        
        # Начинаем новое редактирование
        self.editing_item = item
        self.editing_column = column_index
        
        # Получаем текущее значение
        values = self.site_data_tree.item(item, 'values')
        current_value = values[column_index] if column_index < len(values) else ''
        
        # Получаем координаты ячейки
        bbox = self.site_data_tree.bbox(item, column_index)
        if not bbox:
            return
        
        # Создаем поле ввода
        self.edit_entry = tk.Entry(self.site_data_tree, font=('Arial', 9))
        self.edit_entry.insert(0, str(current_value))
        self.edit_entry.select_range(0, tk.END)
        self.edit_entry.focus()
        
        # Размещаем поле ввода
        self.edit_entry.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
        
        # Привязываем события для поля ввода
        self.edit_entry.bind("<Return>", self.finish_edit)
        self.edit_entry.bind("<Escape>", self.cancel_edit)
        self.edit_entry.bind("<FocusOut>", self.finish_edit)
    
    def finish_edit(self, event=None):
        """Завершение редактирования ячейки"""
        if not self.editing_item or not self.edit_entry:
            return
        
        try:
            # Получаем новое значение
            new_value = self.edit_entry.get()
            
            # Получаем ID записи из данных
            values = self.site_data_tree.item(self.editing_item, 'values')
            if not values:
                return
            
            # Находим ID записи в данных площадки
            data_id = None
            site_data_records = self.db.get_site_data(self.selected_site_id)
            
            # Получаем индекс строки в таблице
            item_index = self.site_data_tree.index(self.editing_item)
            
            # Используем индекс для поиска соответствующей записи в базе данных
            if 0 <= item_index < len(site_data_records):
                data_id = site_data_records[item_index][0]  # ID записи
            
            if not data_id:
                messagebox.showerror("Ошибка", "Не удалось найти запись для редактирования")
                return
            
            # Обновляем значение в базе данных
            self.update_site_data_field(data_id, self.editing_column, new_value)
            
            # Обновляем значение в таблице
            current_values = list(values)
            current_values[self.editing_column] = new_value
            self.site_data_tree.item(self.editing_item, values=current_values)
            
            # Обновляем агрегированные данные площадки
            self.load_sites()
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при сохранении: {str(e)}")
        finally:
            # Очищаем состояние редактирования
            self.cancel_edit()
    
    def cancel_edit(self, event=None):
        """Отмена редактирования"""
        if self.edit_entry:
            self.edit_entry.destroy()
            self.edit_entry = None
        self.editing_item = None
        self.editing_column = None
    
    def update_site_data_field(self, data_id, column_index, new_value):
        """Обновление поля в базе данных"""
        # Маппинг индексов колонок на поля базы данных
        field_mapping = {
            0: 'name', 1: 'conclusion', 2: 'conclusion_date', 3: 'application', 4: 'application_date',
            5: 'work_date', 6: 'material', 7: 'pipe_joint', 8: 'linear_meters', 9: 'joints_count',
            10: 'weld_number', 11: 'connection_type', 12: 'detected_defects', 13: 'volume_assessment',
            14: 'welder1', 15: 'welder2', 16: 'welder3', 17: 'attachment', 18: 'device', 19: 'work_type',
            20: 'invoice_number', 21: 'invoice_date', 22: 'folder', 23: 'contract'
        }
        
        if column_index not in field_mapping:
            raise ValueError(f"Неизвестный индекс колонки: {column_index}")
        
        field_name = field_mapping[column_index]
        
        # Обновляем в базе данных
        self.db.update_site_data_field(data_id, field_name, new_value)
    
    def show_filter_menu_for_column(self, column_index):
        columns = ('название', 'заключение', 'дата заключения', 'заявка', 'дата заявка', 'дата работ', 
                  'материал', 'труба, стык', 'пог. метры', 'поряд. номер', '№ шва', 'тип соединения',
                  'обнаруженные дефекты', 'объем оценка', 'сварщик 1', 'сварщик 2', 'сварщик 3',
                  'приложение', 'прибор', 'вид работ', 'счёт', 'дата счёта', 'папка', 'договор')
        
        if column_index >= len(columns):
            return
            
        column_name = columns[column_index]
        
        # Создаем окно фильтра
        filter_window = tk.Toplevel(self.root)
        filter_window.title(f"Фильтр: {column_name}")
        filter_window.geometry("400x600")
        filter_window.transient(self.root)
        filter_window.grab_set()
        
        # Получаем уникальные значения из данных
        unique_values = set()
        for item in self.site_data:
            if len(item) > column_index:
                value = str(item[column_index]).strip()
                if value:
                    unique_values.add(value)
        
        # Создаем прокручиваемый фрейм
        main_frame = tk.Frame(filter_window)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Canvas для прокрутки
        canvas = tk.Canvas(main_frame)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Добавляем чекбоксы для каждого значения
        checkboxes = {}
        for value in sorted(unique_values):
            var = tk.BooleanVar(value=True)  # По умолчанию все выбраны
            cb = tk.Checkbutton(scrollable_frame, text=value, variable=var, 
                               font=('Arial', 9), anchor='w')
            cb.pack(fill=tk.X, padx=5, pady=2)
            checkboxes[value] = var
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Кнопки управления
        btn_frame = tk.Frame(filter_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
        def select_all():
            for var in checkboxes.values():
                var.set(True)
        
        def deselect_all():
            for var in checkboxes.values():
                var.set(False)
        
        def apply_filter():
            selected_values = set()
            for value, var in checkboxes.items():
                if var.get():
                    selected_values.add(value)
            
            # Применяем фильтр
            self.apply_column_filter(column_index, selected_values)
            filter_window.destroy()
        
        def reset_filter():
            self.reset_column_filter(column_index)
            filter_window.destroy()
        
        tk.Button(btn_frame, text="Выбрать все", command=select_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Снять все", command=deselect_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Применить", command=apply_filter, 
                 bg='#4CAF50', fg='white').pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="Сбросить", command=reset_filter, 
                 bg='#f44336', fg='white').pack(side=tk.RIGHT, padx=5)
    
    def apply_column_filter(self, column_index, selected_values):
        # Очищаем таблицу
        for item in self.site_data_tree.get_children():
            self.site_data_tree.delete(item)
        
        # Добавляем отфильтрованные данные
        for item in self.site_data:
            if len(item) > column_index:
                value = str(item[column_index]).strip()
                if value in selected_values:
                    self.site_data_tree.insert('', tk.END, values=item)
    
    def reset_column_filter(self, column_index):
        # Очищаем таблицу
        for item in self.site_data_tree.get_children():
            self.site_data_tree.delete(item)
        
        # Добавляем все данные
        for item in self.site_data:
            self.site_data_tree.insert('', tk.END, values=item)
    
    # Методы для обработки событий
    def add_organization(self):
        """Добавить организацию"""
        dialog = OrganizationDialog(self.root, "Добавить организацию")
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            name, description = dialog.result
            try:
                self.db.add_organization(name, description)
                self.load_organizations()
                messagebox.showinfo("Успех", "Организация добавлена успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при добавлении организации: {str(e)}")
    
    def remove_organization(self):
        """Удалить организацию"""
        selection = self.org_listbox.curselection()
        if not selection:
            messagebox.showwarning("Предупреждение", "Выберите организацию для удаления")
            return
        
        org_name = self.org_listbox.get(selection[0])
        org_id = self.organizations_data[org_name]
        
        if messagebox.askyesno("Подтверждение", f"Удалить организацию '{org_name}' и ВСЕ связанные данные?\n\nЭто действие удалит:\n- Все объекты организации\n- Все площадки объектов\n- Все данные площадок\n\nДействие необратимо!"):
            try:
                self.db.delete_organization(org_id)
                
                # Сбрасываем выбранные элементы
                self.selected_organization_id = None
                self.selected_object_id = None
                self.selected_site_id = None
                
                # Перезагружаем все данные
                self.load_organizations()
                self.load_objects()
                self.load_sites()
                self.load_site_data()
                
                messagebox.showinfo("Успех", "Организация и все связанные данные удалены успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при удалении организации: {str(e)}")
    
    def edit_organization(self):
        messagebox.showinfo("Редактирование", "Редактирование организации будет добавлено позже")
    
    def add_object(self):
        """Добавить объект"""
        if not self.selected_organization_id:
            messagebox.showwarning("Предупреждение", "Выберите организацию для добавления объекта")
            return
        
        dialog = ObjectDialog(self.root, "Добавить объект")
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            name, address, description = dialog.result
            try:
                self.db.add_object(self.selected_organization_id, name, address, description)
                self.load_objects_for_organization(self.selected_organization_id)
                messagebox.showinfo("Успех", "Объект добавлен успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при добавлении объекта: {str(e)}")
    
    def remove_object(self):
        messagebox.showinfo("Удаление", "Удаление объекта будет добавлено позже")
    
    def edit_object(self):
        messagebox.showinfo("Редактирование", "Редактирование объекта будет добавлено позже")
    
    def add_site(self):
        """Добавить площадку"""
        if not self.selected_object_id:
            messagebox.showwarning("Предупреждение", "Выберите объект для добавления площадки")
            return
        
        dialog = SiteDialog(self.root, "Добавить площадку")
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            name, material, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract = dialog.result
            try:
                self.db.add_site(
                    self.selected_object_id, name, material, work_date, 
                    joints_count, conclusion, conclusion_date, invoice_number, 
                    invoice_date, folder, contract
                )
                self.load_sites()
                messagebox.showinfo("Успех", "Площадка добавлена успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при добавлении площадки: {str(e)}")
    
    def add_site_or_data(self):
        """Добавить площадку с автоматическим созданием данных"""
        if not self.selected_object_id:
            messagebox.showwarning("Предупреждение", "Выберите объект для добавления площадки")
            return
        
        # Получаем данные организации для автозаполнения
        org_data = self.db.get_organization_by_object_id(self.selected_object_id)
        
        # Получаем данные из предыдущих площадок для выпадающих списков
        previous_data = self.db.get_previous_site_data(self.selected_object_id)
        
        # Создаем универсальное окно добавления площадки
        dialog = UniversalSiteDialog(self.root, "Добавить площадку", org_data, previous_data)
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            try:
                # Создаем площадку
                site_id = self.db.add_site(
                    self.selected_object_id, 
                    dialog.result['name'],
                    dialog.result['material'],
                    dialog.result['work_date'],
                    dialog.result['joints_count'],
                    dialog.result['conclusion'],
                    dialog.result['conclusion_date'],
                    dialog.result['invoice_number'],
                    dialog.result['invoice_date'],
                    dialog.result['folder'],
                    dialog.result['contract']
                )
                
                # Создаем данные площадки на основе количества стыков
                joints_count = int(dialog.result['joints_count']) if dialog.result['joints_count'] else 0
                
                for i in range(1, joints_count + 1):
                    self.db.add_site_data(
                        site_id,
                        name=f"{dialog.result['name']} - Стык {i}",
                        conclusion=dialog.result['conclusion'],
                        conclusion_date=dialog.result['conclusion_date'],
                        application=dialog.result.get('application', ''),
                        application_date=dialog.result.get('application_date', ''),
                        work_date=dialog.result['work_date'],
                        material=dialog.result['material'],
                        pipe_joint=dialog.result['pipe_joint'],
                        linear_meters=dialog.result.get('linear_meters', ''),
                        joints_count=1,
                        weld_number=dialog.result['weld_number'],
                        connection_type=dialog.result.get('connection_type', ''),
                        detected_defects=dialog.result.get('detected_defects', ''),
                        volume_assessment=dialog.result.get('volume_assessment', ''),
                        welder1=dialog.result.get('welder1', ''),
                        welder2=dialog.result.get('welder2', ''),
                        welder3=dialog.result.get('welder3', ''),
                        attachment=dialog.result.get('attachment', ''),
                        device=dialog.result.get('device', ''),
                        work_type=dialog.result.get('work_type', ''),
                        invoice_number=dialog.result['invoice_number'],
                        invoice_date=dialog.result['invoice_date'],
                        folder=dialog.result['folder'],
                        contract=dialog.result['contract']
                    )
                
                # Обновляем данные
                self.load_sites()
                self.load_site_data()
                
                messagebox.showinfo("Успех", f"Площадка и {joints_count} записей данных добавлены успешно!")
                
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при добавлении площадки: {str(e)}")
    
    def remove_site(self):
        """Удалить площадку"""
        selection = self.site_tree.selection()
        if not selection:
            messagebox.showwarning("Предупреждение", "Выберите площадку для удаления")
            return
        
        item = self.site_tree.item(selection[0])
        site_name = item['values'][0]
        
        if messagebox.askyesno("Подтверждение", f"Удалить площадку '{site_name}' и ВСЕ связанные данные?\n\nЭто действие удалит:\n- Все данные площадки\n\nДействие необратимо!"):
            try:
                # Находим ID площадки по имени
                sites = self.db.get_sites_with_aggregated_data(self.selected_object_id)
                site_id = None
                for s_id, obj_id, name, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract, total_linear_meters, work_types, material in sites:
                    if name == site_name:
                        site_id = s_id
                        break
                
                if site_id:
                    self.db.delete_site(site_id)
                    
                    # Сбрасываем выбранную площадку
                    self.selected_site_id = None
                    
                    # Перезагружаем данные
                    self.load_sites()
                    self.load_site_data()
                    
                    messagebox.showinfo("Успех", "Площадка и все связанные данные удалены успешно!")
                else:
                    messagebox.showerror("Ошибка", "Не удалось найти площадку для удаления")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при удалении площадки: {str(e)}")
    
    def edit_site(self):
        """Редактировать площадку"""
        selection = self.site_tree.selection()
        if not selection:
            messagebox.showwarning("Предупреждение", "Выберите площадку для редактирования")
            return
        
        item = self.site_tree.item(selection[0])
        site_name = item['values'][0]
        
        # Находим ID площадки по имени
        sites = self.db.get_sites_with_aggregated_data(self.selected_object_id)
        site_id = None
        site_data = None
        for s_id, obj_id, name, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract, total_linear_meters, work_types, material in sites:
            if name == site_name:
                site_id = s_id
                site_data = (name, material, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract)
                break
        
        if not site_id:
            messagebox.showerror("Ошибка", "Не удалось найти площадку для редактирования")
            return
        
        # Получаем данные организации и предыдущие данные для выпадающих списков
        org_data = self.db.get_organization_by_object_id(self.selected_object_id)
        previous_data = self.db.get_previous_site_data(self.selected_object_id)
        
        dialog = UniversalSiteDialog(self.root, "Редактировать площадку", org_data, previous_data)
        
        # Заполняем поля текущими данными площадки
        if site_data:
            # Для выпадающих списков используем set(), для обычных полей - insert()
            if isinstance(dialog.entries['name'], ttk.Combobox):
                dialog.entries['name'].set(site_data[0] or "")
            else:
                dialog.entries['name'].insert(0, site_data[0] or "")
                
            if isinstance(dialog.entries['conclusion'], ttk.Combobox):
                dialog.entries['conclusion'].set(site_data[4] or "")
            else:
                dialog.entries['conclusion'].insert(0, site_data[4] or "")
                
            dialog.entries['conclusion_date'].insert(0, site_data[5] or "")
            dialog.entries['work_date'].insert(0, site_data[2] or "")
            
            if isinstance(dialog.entries['material'], ttk.Combobox):
                dialog.entries['material'].set(site_data[1] or "")
            else:
                dialog.entries['material'].insert(0, site_data[1] or "")
                
            dialog.entries['joints_count'].insert(0, str(site_data[3]) if site_data[3] else "")
            
            if isinstance(dialog.entries['invoice_number'], ttk.Combobox):
                dialog.entries['invoice_number'].set(site_data[6] or "")
            else:
                dialog.entries['invoice_number'].insert(0, site_data[6] or "")
                
            dialog.entries['invoice_date'].insert(0, site_data[7] or "")
            
            if isinstance(dialog.entries['folder'], ttk.Combobox):
                dialog.entries['folder'].set(site_data[8] or "")
            else:
                dialog.entries['folder'].insert(0, site_data[8] or "")
                
            if isinstance(dialog.entries['contract'], ttk.Combobox):
                dialog.entries['contract'].set(site_data[9] or "")
            else:
                dialog.entries['contract'].insert(0, site_data[9] or "")
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            try:
                # Обновляем площадку в базе данных
                self.db.update_site(
                    site_id,
                    dialog.result['name'],
                    dialog.result['material'],
                    dialog.result['work_date'],
                    dialog.result['joints_count'],
                    dialog.result['conclusion'],
                    dialog.result['conclusion_date'],
                    dialog.result['invoice_number'],
                    dialog.result['invoice_date'],
                    dialog.result['folder'],
                    dialog.result['contract']
                )
                
                self.load_sites()
                self.load_site_data()
                messagebox.showinfo("Успех", "Площадка обновлена успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при обновлении площадки: {str(e)}")
    
    def add_site_data(self):
        """Добавить данные площадки"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для добавления данных")
            return
        
        dialog = SiteDataDialog(self.root, "Добавить данные площадки")
        
        # Ждем, пока диалог закроется
        self.root.wait_window(dialog.dialog)
        
        if dialog.result:
            try:
                self.db.add_site_data(self.selected_site_id, **dialog.result)
                self.load_site_data()
                self.load_sites()  # Обновляем агрегированные данные
                messagebox.showinfo("Успех", "Данные площадки добавлены успешно!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при добавлении данных площадки: {str(e)}")
    
    def remove_site_data(self):
        """Удалить данные площадки"""
        selection = self.site_data_tree.selection()
        if not selection:
            messagebox.showwarning("Предупреждение", "Выберите данные площадки для удаления")
            return
        
        item = self.site_data_tree.item(selection[0])
        data_name = item['values'][0]
        
        if messagebox.askyesno("Подтверждение", f"Удалить данные площадки '{data_name}'?"):
            try:
                # Находим ID данных площадки по имени
                site_data = self.db.get_site_data(self.selected_site_id)
                data_id = None
                for d_id, name, conclusion, conclusion_date, application, application_date, work_date, material, pipe_joint, joints_count, linear_meters, weld_number, connection_type, detected_defects, volume_assessment, welder1, welder2, welder3, attachment, device, work_type, invoice_number, invoice_date, folder, contract in site_data:
                    if name == data_name:
                        data_id = d_id
                        break
                
                if data_id:
                    self.db.delete_site_data(data_id)
                    self.load_site_data()
                    self.load_sites()  # Обновляем агрегированные данные
                    messagebox.showinfo("Успех", "Данные площадки удалены успешно!")
                else:
                    messagebox.showerror("Ошибка", "Не удалось найти данные площадки для удаления")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при удалении данных площадки: {str(e)}")
    
    def export_data_to_excel(self):
        """Экспорт данных площадки в Excel файл"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для экспорта данных")
            return
        
        # Выбираем файл для сохранения
        file_path = filedialog.asksaveasfilename(
            title="Сохранить данные в Excel файл",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            # Получаем данные площадки
            site_data = self.db.get_site_data(self.selected_site_id)
            
            if not site_data:
                messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
                return
            
            # Создаем DataFrame
            columns = [
                'name', 'conclusion', 'conclusion_date', 'application', 'application_date',
                'work_date', 'material', 'pipe_joint', 'linear_meters', 'joints_count',
                'weld_number', 'connection_type', 'detected_defects', 'volume_assessment',
                'welder1', 'welder2', 'welder3', 'attachment', 'device', 'work_type',
                'invoice_number', 'invoice_date', 'folder', 'contract'
            ]
            
            # Преобразуем данные в список списков
            data_rows = []
            for record in site_data:
                # Пропускаем ID (первый элемент)
                row = list(record[1:])  # Берем все элементы кроме ID
                
                # Форматируем даты (индексы: conclusion_date(2), application_date(4), work_date(6), invoice_date(22))
                date_indices = [2, 4, 6, 22]
                for i in date_indices:
                    if i < len(row) and row[i] is not None:
                        row[i] = self.format_date(row[i])
                
                data_rows.append(row)
            
            # Создаем DataFrame
            df = pd.DataFrame(data_rows, columns=columns)
            
            # Сохраняем в Excel
            df.to_excel(file_path, index=False)
            
            messagebox.showinfo("Успех", f"Данные экспортированы в файл: {file_path}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при экспорте файла: {str(e)}")
    
    def export_sites_to_excel(self):
        """Экспорт данных панели 'Площадки' в Excel файл (с учетом фильтров)"""
        if not self.selected_object_id:
            messagebox.showwarning("Предупреждение", "Выберите объект для экспорта площадок")
            return
        
        # Выбираем файл для сохранения
        file_path = filedialog.asksaveasfilename(
            title="Сохранить площадки в Excel файл",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            # Получаем отфильтрованные данные из таблицы (учитывает активные фильтры)
            filtered_data = []
            for item in self.site_tree.get_children():
                values = self.site_tree.item(item)['values']
                if values:  # Проверяем, что строка не пустая
                    filtered_data.append(values)
            
            if not filtered_data:
                messagebox.showwarning("Предупреждение", "Нет отфильтрованных площадок для экспорта")
                return
            
            # Создаем DataFrame с колонками как в панели "Площадки"
            columns = [
                'название', 'дата работ', 'стыков', 'заключение', 
                'дата заключения', 'счёт', 'дата счёта', 'папка', 'договор', 
                'вид работ', 'материал', 'погонных метров'
            ]
            
            # Создаем DataFrame из отфильтрованных данных
            df = pd.DataFrame(filtered_data, columns=columns)
            
            # Сохраняем в Excel
            df.to_excel(file_path, index=False)
            
            # Показываем количество экспортированных записей
            count = len(filtered_data)
            messagebox.showinfo("Успех", f"Экспортировано {count} площадок в файл: {file_path}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при экспорте файла: {str(e)}")
    
    def import_data_from_excel(self):
        """Умный импорт данных площадки из Excel файла с разделением по названию и виду работ"""
        if not self.selected_object_id:
            messagebox.showwarning("Предупреждение", "Выберите объект для импорта данных")
            return
        
        # Выбираем файл Excel
        file_path = filedialog.askopenfilename(
            title="Выберите Excel файл для импорта",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            # Читаем Excel файл без заголовков
            df = pd.read_excel(file_path, header=None)
            
            # Ожидаемое количество столбцов (24 поля данных)
            expected_columns = 24
            
            # Проверяем количество столбцов
            if len(df.columns) < expected_columns:
                messagebox.showwarning(
                    "Предупреждение", 
                    f"В файле недостаточно столбцов. Ожидается {expected_columns}, найдено {len(df.columns)}"
                )
                return
            
            # Создаем площадки для каждой уникальной комбинации названия и вида работ
            sites_created = {}  # Словарь для отслеживания созданных площадок
            imported_count = 0
            
            for index, row in df.iterrows():
                # Пропускаем первую строку (заголовки)
                if index == 0:
                    continue
                
                try:
                    # Получаем название площадки и вид работ
                    site_name = str(row[0]) if pd.notna(row[0]) else f"Площадка {index}"
                    work_type = str(row[19]) if pd.notna(row[19]) else ""
                    
                    # Создаем уникальный ключ для площадки: название + вид работ
                    site_key = f"{site_name} ({work_type})" if work_type else site_name
                    
                    # Проверяем, создана ли уже площадка с таким ключом
                    if site_key not in sites_created:
                        # Создаем новую площадку
                        material = str(row[6]) if pd.notna(row[6]) else ""
                        work_date = row[5] if pd.notna(row[5]) else ""
                        
                        site_id = self.db.add_site(
                            object_id=self.selected_object_id,
                            name=site_key,  # Используем уникальный ключ как название
                            material=material,
                            work_date=work_date,
                            joints_count=0,  # Будет обновлено после импорта данных
                            conclusion="",   # Будет обновлено после импорта данных
                            conclusion_date="",
                            invoice_number="",
                            invoice_date="",
                            folder="",
                            contract=""
                        )
                        
                        sites_created[site_key] = site_id
                        print(f"Создана площадка: {site_key} (ID: {site_id})")
                    
                    # Получаем ID площадки
                    site_id = sites_created[site_key]
                    
                    # Создаем запись данных площадки
                    self.db.add_site_data(
                        site_id=site_id,
                        name=str(row[0]) if pd.notna(row[0]) else '',
                        conclusion=str(row[1]) if pd.notna(row[1]) else '',
                        conclusion_date=row[2] if pd.notna(row[2]) else '',
                        application=str(row[3]) if pd.notna(row[3]) else '',
                        application_date=row[4] if pd.notna(row[4]) else '',
                        work_date=row[5] if pd.notna(row[5]) else '',
                        material=str(row[6]) if pd.notna(row[6]) else '',
                        pipe_joint=str(row[7]) if pd.notna(row[7]) else '',
                        linear_meters=row[8] if pd.notna(row[8]) else '',
                        joints_count=row[9] if pd.notna(row[9]) else '',
                        weld_number=str(row[10]) if pd.notna(row[10]) else '',
                        connection_type=str(row[11]) if pd.notna(row[11]) else '',
                        detected_defects=str(row[12]) if pd.notna(row[12]) else '',
                        volume_assessment=str(row[13]) if pd.notna(row[13]) else '',
                        welder1=str(row[14]) if pd.notna(row[14]) else '',
                        welder2=str(row[15]) if pd.notna(row[15]) else '',
                        welder3=str(row[16]) if pd.notna(row[16]) else '',
                        attachment=str(row[17]) if pd.notna(row[17]) else '',
                        device=str(row[18]) if pd.notna(row[18]) else '',
                        work_type=str(row[19]) if pd.notna(row[19]) else '',
                        invoice_number=str(row[20]) if pd.notna(row[20]) else '',  # Исправляем: столбец 20 = номер счета
                        invoice_date=row[21] if pd.notna(row[21]) else '',        # Исправляем: столбец 21 = дата счета
                        folder=str(row[22]) if pd.notna(row[22]) else '',
                        contract=str(row[23]) if pd.notna(row[23]) else ''
                    )
                    imported_count += 1
                except Exception as e:
                    print(f"Ошибка при импорте строки {index + 1}: {str(e)}")
                    continue
            
            # Обновляем отображение
            self.load_sites()  # Обновляем агрегированные данные
            
            # Автоматически выбираем последнюю созданную площадку
            if sites_created:
                last_site_key = list(sites_created.keys())[-1]
                self.selected_site_id = sites_created[last_site_key]
                self.load_site_data()
            
            sites_count = len(sites_created)
            messagebox.showinfo("Успех", f"Создано площадок: {sites_count}\nИмпортировано записей: {imported_count}\nИз {len(df) - 1} строк данных\n\nПлощадки разделены по названию и виду работ")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при импорте файла: {str(e)}")
    
    def export_data_to_word(self):
        """Экспорт данных площадки в Word шаблон"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для экспорта данных")
            return
        
        try:
            # Получаем данные для экспорта
            export_data = self.db.get_site_data_for_word_export(self.selected_site_id)
            
            if not export_data:
                messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
                return
            
            site_info = export_data['site_info']
            welds_data = export_data['welds_data']

            # Формируем имя файла по умолчанию: "<Название> (<Заключение> от <Дата>)"
            site_name = site_info[1] or "Отчет"
            conclusion_no = site_info[5] or ""
            conclusion_date = self.format_date(site_info[6]) if site_info[6] else ""
            parts = [site_name]
            bracket = []
            if conclusion_no:
                bracket.append(conclusion_no)
            if conclusion_date:
                # если уже есть номер, добавим "от <дата>", иначе только дату
                bracket.append(f"от {conclusion_date}" if conclusion_no else conclusion_date)
            if bracket:
                parts.append(f"({' '.join(bracket)})")
            default_filename = self._make_safe_filename(" ".join(parts) + ".docx")

            # Выбираем файл для сохранения с предложенным именем
            file_path = filedialog.asksaveasfilename(
                title="Сохранить данные в Word файл",
                defaultextension=".docx",
                initialfile=default_filename,
                filetypes=[("Word files", "*.docx"), ("All files", "*.*")]
            )
            
            if not file_path:
                return
            
            # Открываем шаблон
            template_path = "shablon_metal.docx"
            try:
                doc = Document(template_path)
            except FileNotFoundError:
                messagebox.showerror("Ошибка", f"Шаблон {template_path} не найден!")
                return
            
            # Заполняем таблицы в документе
            tables = doc.tables
            
            if len(tables) >= 2:
                # Заполняем вторую таблицу (общая информация)
                table2 = tables[1]
                self._fill_general_info_table(table2, site_info, welds_data)
            
            if len(tables) >= 3:
                # Заполняем третью таблицу (данные швов)
                table3 = tables[2]
                self._fill_welds_table(table3, welds_data)
            
            # Заполняем теги в параграфах документа
            self._fill_document_paragraphs(doc, site_info, welds_data)
            
            # Сохраняем документ (без изменения форматирования)
            doc.save(file_path)
            
            messagebox.showinfo("Успех", f"Данные экспортированы в файл: {file_path}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при экспорте в Word: {str(e)}")

    def export_data_to_word2(self):
        """Экспорт данных площадки в Word шаблон 2 (shablon_metal_2.docx)"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для экспорта данных")
            return
        
        try:
            # Получаем данные для экспорта
            export_data = self.db.get_site_data_for_word_export(self.selected_site_id)
            
            if not export_data:
                messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
                return
            
            site_info = export_data['site_info']
            welds_data = export_data['welds_data']

            # Формируем имя файла по умолчанию: "<Название> (<Заключение> от <Дата>)"
            site_name = site_info[1] or "Отчет"
            conclusion_no = site_info[5] or ""
            conclusion_date = self.format_date(site_info[6]) if site_info[6] else ""
            parts = [site_name]
            bracket = []
            if conclusion_no:
                bracket.append(conclusion_no)
            if conclusion_date:
                # если уже есть номер, добавим "от <дата>", иначе только дату
                bracket.append(f"от {conclusion_date}" if conclusion_no else conclusion_date)
            if bracket:
                parts.append(f"({' '.join(bracket)})")
            default_filename = self._make_safe_filename(" ".join(parts) + "_2.docx")

            # Выбираем файл для сохранения с предложенным именем
            file_path = filedialog.asksaveasfilename(
                title="Сохранить данные в Word файл 2",
                defaultextension=".docx",
                initialfile=default_filename,
                filetypes=[("Word files", "*.docx"), ("All files", "*.*")]
            )
            
            if not file_path:
                return
            
            # Открываем шаблон 2
            template_path = "shablon_metal_2.docx"
            try:
                doc = Document(template_path)
            except FileNotFoundError:
                messagebox.showerror("Ошибка", f"Шаблон {template_path} не найден!")
                return
            
            # Заполняем теги в параграфах документа
            self._fill_document_paragraphs2(doc, site_info, welds_data)
            
            # Заполняем таблицы в документе
            tables = doc.tables
            
            if len(tables) >= 1:
                # Заполняем первую таблицу (общая информация)
                table1 = tables[0]
                self._fill_general_info_table2(table1, site_info, welds_data)
            
            if len(tables) >= 2:
                # Заполняем вторую таблицу (данные швов)
                table2 = tables[1]
                self._fill_general_info_table2(table2, site_info, welds_data)  # Теги находятся во второй таблице
                self._fill_welds_table2(table2, welds_data)
            
            # Сохраняем документ (без изменения форматирования)
            doc.save(file_path)
            
            messagebox.showinfo("Успех", f"Данные экспортированы в файл: {file_path}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при экспорте в Word 2: {str(e)}")

    def create_application(self):
        """Создание заявки на основе шаблона ZayvkaVikYzk.docx"""
        if not self.selected_site_id:
            messagebox.showwarning("Предупреждение", "Выберите площадку для создания заявки")
            return
        
        try:
            # Получаем данные для заявки
            export_data = self.db.get_site_data_for_word_export(self.selected_site_id)
            
            if not export_data:
                messagebox.showwarning("Предупреждение", "Нет данных для создания заявки")
                return
            
            site_info = export_data['site_info']
            welds_data = export_data['welds_data']

            # Формируем имя файла по умолчанию
            site_name = site_info[1] or "Заявка"
            
            # Получаем application и application_date из welds_data
            application_no = ""
            application_date = ""
            if welds_data and len(welds_data) > 0:
                first_weld = welds_data[0]
                if len(first_weld) >= 11:
                    application_no = first_weld[7] or ""  # application
                    application_date = self.format_date(first_weld[8]) if first_weld[8] else ""  # application_date
            
            parts = [site_name]
            if application_no or application_date:
                bracket = []
                if application_no:
                    bracket.append(f"№{application_no}")
                if application_date:
                    bracket.append(f"от {application_date}")
                parts.append(f"({' '.join(bracket)})")
            
            default_filename = self._make_safe_filename(" ".join(parts) + ".docx")

            # Выбираем файл для сохранения
            file_path = filedialog.asksaveasfilename(
                title="Сохранить заявку",
                defaultextension=".docx",
                initialfile=default_filename,
                filetypes=[("Word files", "*.docx"), ("All files", "*.*")]
            )
            
            if not file_path:
                return
            
            # Открываем шаблон заявки
            template_path = "ZayvkaVikYzk.docx"
            try:
                doc = Document(template_path)
            except FileNotFoundError:
                messagebox.showerror("Ошибка", f"Шаблон {template_path} не найден!")
                return
            
            # Заполняем теги в параграфах
            self._fill_application_paragraphs(doc, site_info, welds_data)
            
            # Заполняем таблицу в документе
            if doc.tables:
                self._fill_application_table(doc.tables[0], site_info, welds_data)
            
            # Сохраняем документ (без изменения форматирования)
            doc.save(file_path)
            
            messagebox.showinfo("Успех", f"Заявка создана: {file_path}")
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при создании заявки: {str(e)}")

    def _make_safe_filename(self, name: str) -> str:
        """Заменяет недопустимые для имени файла символы и лишние пробелы."""
        invalid = '\\/:*?"<>|'
        safe = ''.join(('_' if ch in invalid else ch) for ch in name)
        # Уберем повторяющиеся пробелы и подправим края
        safe = ' '.join(safe.split())
        return safe.strip()

    def _apply_times_new_roman(self, doc):
        """Принудительно применяет шрифт Times New Roman ко всем параграфам и ячейкам таблиц."""
        try:
            # Параграфы
            for paragraph in doc.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Times New Roman'
                    # Для восточноазиатских языков
                    if run._element.rPr is not None:
                        rFonts = run._element.rPr.rFonts
                        if rFonts is not None:
                            rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                            rFonts.set(qn('w:ascii'), 'Times New Roman')
                            rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                            rFonts.set(qn('w:cs'), 'Times New Roman')

            # Таблицы
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.font.name = 'Times New Roman'
                                if run._element.rPr is not None:
                                    rFonts = run._element.rPr.rFonts
                                    if rFonts is not None:
                                        rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                                        rFonts.set(qn('w:ascii'), 'Times New Roman')
                                        rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                                        rFonts.set(qn('w:cs'), 'Times New Roman')
        except Exception:
            # Не препятствуем экспорту, если смена шрифта где-то не удалась
            pass

    def _fill_application_paragraphs(self, doc, site_info, welds_data):
        """Заполнение тегов в параграфах заявки"""
        try:
            # Получаем данные из welds_data (application и application_date)
            application = ''
            application_date = ''
            if welds_data and len(welds_data) > 0:
                first_weld = welds_data[0]
                if len(first_weld) >= 11:
                    application = first_weld[7] or ''  # application
                    application_date = first_weld[8] or ''  # application_date
            
            # Теги для замены в параграфах
            replacements = {
                '{application}': application,
                '{application_date}': self.format_date(application_date) if application_date else '',
            }
            
            # Заменяем теги в параграфах
            for paragraph in doc.paragraphs:
                full_text = paragraph.text
                for tag, value in replacements.items():
                    if tag in full_text:
                        full_text = full_text.replace(tag, str(value))
                
                if full_text != paragraph.text:
                    # Сохраняем форматирование первого run'а
                    if paragraph.runs:
                        first_run = paragraph.runs[0]
                        # Очищаем все run'ы кроме первого
                        for i in range(len(paragraph.runs) - 1, 0, -1):
                            paragraph._element.remove(paragraph.runs[i]._element)
                        # Заменяем текст в первом run'е
                        first_run.text = full_text
                    else:
                        # Если нет run'ов, создаем новый
                        paragraph.text = full_text
                    
        except Exception as e:
            print(f"Ошибка при заполнении параграфов заявки: {e}")

    def _fill_application_table(self, table, site_info, welds_data):
        """Заполнение таблицы в заявке"""
        try:
            # Получаем данные для заполнения из site_info
            # site_info структура: (id, name, material, work_date, joints_count, conclusion, conclusion_date, invoice_number, invoice_date, folder, contract, object_name, object_address, organization_name, organization_description)
            organization_name = site_info[13] or ''  # organization_name
            object_name = site_info[11] or ''  # object_name
            site_name = site_info[1] or ''  # site name
            material = site_info[2] or ''  # material
            contract = site_info[10] or ''  # contract
            
            # Получаем сварщиков из данных швов
            welders = []
            if welds_data:
                first_weld = welds_data[0]
                if len(first_weld) >= 11:
                    welder1 = first_weld[4] if len(first_weld) > 4 else ''  # welder1
                    welder2 = first_weld[5] if len(first_weld) > 5 else ''  # welder2
                    welder3 = first_weld[6] if len(first_weld) > 6 else ''  # welder3
                    
                    welders = [w for w in [welder1, welder2, welder3] if w and w.strip()]
            
            welders_text = ' '.join(welders) if welders else ''
            
            # Заполняем таблицу
            for row in table.rows:
                for cell in row.cells:
                    full_text = cell.text
                    
                    # Заменяем теги
                    if '{ORGANIZATION_NAME}' in full_text:
                        full_text = full_text.replace('{ORGANIZATION_NAME}', organization_name)
                    if '{OBJECT_NAME}' in full_text:
                        full_text = full_text.replace('{OBJECT_NAME}', object_name)
                    if '{name}' in full_text:
                        full_text = full_text.replace('{name}', site_name)
                    if '{material}' in full_text:
                        full_text = full_text.replace('{material}', material)
                    if '{welder1} {welder2} {welder3}' in full_text:
                        full_text = full_text.replace('{welder1} {welder2} {welder3}', welders_text)
                    if '{contract}' in full_text:
                        full_text = full_text.replace('{contract}', contract)
                    
                    if full_text != cell.text:
                        # Сохраняем форматирование первого run'а в первом параграфе
                        if cell.paragraphs and cell.paragraphs[0].runs:
                            first_run = cell.paragraphs[0].runs[0]
                            # Очищаем все run'ы кроме первого
                            for i in range(len(cell.paragraphs[0].runs) - 1, 0, -1):
                                cell.paragraphs[0]._element.remove(cell.paragraphs[0].runs[i]._element)
                            # Заменяем текст в первом run'е
                            first_run.text = full_text
                        else:
                            # Если нет run'ов, создаем новый
                            cell.text = full_text
                        
        except Exception as e:
            print(f"Ошибка при заполнении таблицы заявки: {e}")

    def set_invoice_number(self):
        """Установить номер счета для выбранных площадок"""
        # Получаем выбранные строки
        selected_items = self.site_tree.selection()
        if not selected_items:
            messagebox.showwarning("Предупреждение", "Выберите площадки для установки номера счета")
            return
        
        # Создаем окно для ввода номера счета
        invoice_window = tk.Toplevel(self.root)
        invoice_window.title("Установить номер счета")
        invoice_window.geometry("700x500")
        invoice_window.transient(self.root)
        invoice_window.grab_set()
        
        # Центрируем окно
        invoice_window.update_idletasks()
        x = (invoice_window.winfo_screenwidth() // 2) - (400 // 2)
        y = (invoice_window.winfo_screenheight() // 2) - (280 // 2)
        invoice_window.geometry(f"700x500+{x}+{y}")
        
        # Заголовок
        tk.Label(invoice_window, text=f"Установить номер счета для {len(selected_items)} площадок", 
                font=('Arial', 12, 'bold')).pack(pady=10)
        
        # Список выбранных площадок
        sites_frame = tk.Frame(invoice_window)
        sites_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        tk.Label(sites_frame, text="Выбранные площадки:", font=('Arial', 10, 'bold')).pack(anchor='w')
        
        # Создаем список с прокруткой для отображения выбранных площадок
        list_frame = tk.Frame(sites_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        sites_listbox = tk.Listbox(list_frame, height=4, font=('Arial', 9))
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=sites_listbox.yview)
        sites_listbox.configure(yscrollcommand=scrollbar.set)
        
        sites_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Заполняем список выбранными площадками
        for item in selected_items:
            site_name = self.site_tree.item(item, 'values')[0]  # Первая колонка - название
            sites_listbox.insert(tk.END, site_name)
        
        # Поля ввода номера счета и даты
        input_frame = tk.Frame(invoice_window)
        input_frame.pack(fill=tk.X, padx=10, pady=10)
        
        # Номер счета
        tk.Label(input_frame, text="Номер счета:", font=('Arial', 10, 'bold')).pack(anchor='w')
        invoice_entry = ttk.Entry(input_frame, font=('Arial', 10))
        invoice_entry.pack(fill=tk.X, pady=(0, 10))
        invoice_entry.focus()
        
        # Дата счета
        tk.Label(input_frame, text="Дата счета (ДД.ММ.ГГГГ):", font=('Arial', 10, 'bold')).pack(anchor='w')
        invoice_date_entry = ttk.Entry(input_frame, font=('Arial', 10))
        invoice_date_entry.pack(fill=tk.X, pady=(0, 5))
        
        # Подсказка для формата даты
        tk.Label(input_frame, text="Формат: ДД.ММ.ГГГГ (например: 15.03.2024)", 
                font=('Arial', 8), fg='gray').pack(anchor='w')
        
        # Кнопки
        button_frame = tk.Frame(invoice_window)
        button_frame.pack(fill=tk.X, padx=10, pady=10)
        
        def apply_invoice():
            invoice_number = invoice_entry.get().strip()
            invoice_date = invoice_date_entry.get().strip()
            
            if not invoice_number:
                messagebox.showwarning("Предупреждение", "Введите номер счета")
                return
            
            # Валидация даты, если она введена
            if invoice_date:
                if not self.validate_date_format(invoice_date):
                    messagebox.showwarning("Предупреждение", "Неверный формат даты. Используйте формат ДД.ММ.ГГГГ")
                    return
                # Преобразуем дату в формат YYYY-MM-DD для базы данных
                try:
                    day, month, year = invoice_date.split('.')
                    invoice_date = f"{year}-{month.zfill(2)}-{day.zfill(2)}"
                except ValueError:
                    messagebox.showwarning("Предупреждение", "Неверный формат даты. Используйте формат ДД.ММ.ГГГГ")
                    return
            
            try:
                # Получаем ID выбранных площадок
                site_ids = []
                for item in selected_items:
                    if item in self.site_items_to_ids:
                        site_ids.append(self.site_items_to_ids[item])
                
                if not site_ids:
                    messagebox.showerror("Ошибка", "Не удалось получить ID площадок")
                    return
                
                # Обновляем номера счетов и даты в базе данных
                self.db.update_sites_invoice_number(site_ids, invoice_number, invoice_date if invoice_date else None)
                
                # Обновляем отображение
                self.load_sites()
                
                # Обновляем данные площадки, если выбрана площадка
                if self.selected_site_id:
                    self.load_site_data()
                
                # Принудительно обновляем интерфейс
                self.root.update_idletasks()
                
                date_info = f" и дата '{invoice_date_entry.get()}'" if invoice_date else ""
                messagebox.showinfo("Успех", f"Номер счета '{invoice_number}'{date_info} установлен для {len(site_ids)} площадок")
                invoice_window.destroy()
                
            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при установке номера счета: {str(e)}")
        
        def cancel_invoice():
            invoice_window.destroy()
        
        ttk.Button(button_frame, text="Применить", command=apply_invoice, 
                  bootstyle="success").pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_frame, text="Отмена", command=cancel_invoice, 
                  bootstyle="secondary").pack(side=tk.LEFT)
        
        # Обработка Enter для применения
        invoice_entry.bind('<Return>', lambda e: apply_invoice())
    
    def _fill_general_info_table(self, table, site_info, welds_data):
        """Заполняет вторую таблицу общими данными площадки"""
        # site_info содержит: id, name, material, work_date, joints_count, 
        # conclusion, conclusion_date, invoice_number, invoice_date, 
        # folder, contract, object_name, object_address, 
        # organization_name, organization_description
        
        # Получаем данные о сварщиках и заявке из первого шва
        welder1 = welder2 = welder3 = application = application_date = attachment = ''
        if welds_data and len(welds_data) > 0:
            first_weld = welds_data[0]
            if len(first_weld) >= 11:  # с учетом material и attachment
                welder1 = first_weld[4] or ''
                welder2 = first_weld[5] or ''
                welder3 = first_weld[6] or ''
                application = first_weld[7] or ''
                application_date = first_weld[8] or ''
                attachment = first_weld[10] or ''
        
        # Проходим по всем ячейкам таблицы и заменяем теги
        for row in table.rows:
            for cell in row.cells:
                # Получаем весь текст ячейки
                full_text = cell.text
                
                # Заменяем теги на данные (используем теги из шаблона)
                full_text = full_text.replace('{ORGANIZATION_NAME}', site_info[13] or '')
                full_text = full_text.replace('{OBJECT_NAME}', site_info[11] or '')
                full_text = full_text.replace('{name}', site_info[1] or '')
                full_text = full_text.replace('{application}', application)
                full_text = full_text.replace('{application_date}', self.format_date(application_date) if application_date else '')
                full_text = full_text.replace('{work_date}', self.format_date(site_info[3]) if site_info[3] else '')
                full_text = full_text.replace('{material}', site_info[2] or '')
                full_text = full_text.replace('{welder1}', welder1)
                full_text = full_text.replace('{welder2}', welder2)
                full_text = full_text.replace('{welder3}', welder3)
                full_text = full_text.replace('{attachment}', attachment)
                
                # Обновляем текст с сохранением форматирования
                if full_text != cell.text:
                    # Сохраняем форматирование первого run'а в первом параграфе
                    if cell.paragraphs and cell.paragraphs[0].runs:
                        first_run = cell.paragraphs[0].runs[0]
                        # Очищаем все run'ы кроме первого
                        for i in range(len(cell.paragraphs[0].runs) - 1, 0, -1):
                            cell.paragraphs[0]._element.remove(cell.paragraphs[0].runs[i]._element)
                        # Заменяем текст в первом run'е
                        first_run.text = full_text
                    else:
                        # Если нет run'ов, создаем новый
                        cell.text = full_text
    
    def _fill_welds_table(self, table, welds_data):
        """Заполняет третью таблицу данными швов"""
        if not welds_data:
            return
        
        # Добавляем строки для каждого шва
        for i, weld in enumerate(welds_data):
            # Создаем новую строку
            new_row = table.add_row()
            
            # Заполняем данные шва
            # weld содержит: weld_number, connection_type, detected_defects, volume_assessment
            cells = new_row.cells
            
            if len(cells) >= 1:
                cells[0].text = str(weld[0]) if weld[0] else ''  # № шва
            if len(cells) >= 2:
                cells[1].text = str(weld[1]) if weld[1] else ''  # Тип соединения
            if len(cells) >= 3:
                cells[2].text = str(weld[2]) if weld[2] else ''  # Обнаруженные дефекты
            if len(cells) >= 4:
                cells[3].text = str(weld[3]) if weld[3] else ''  # Оценка качества
            
            # Центрируем текст и применяем форматирование во всех ячейках добавленной строки
            for cell in cells:
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    # Применяем Times New Roman 10 к вставленным данным
                    for run in paragraph.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(10)
    
    def _fill_document_paragraphs2(self, doc, site_info, welds_data):
        """Заполняет теги в параграфах документа для шаблона 2"""
        # Проходим по всем параграфам документа
        for paragraph in doc.paragraphs:
            # Получаем весь текст параграфа
            full_text = paragraph.text
            
            # Заменяем только те теги, которые есть в параграфах шаблона 2
            if '{conclusion}' in full_text or '{conclusion_date}' in full_text:
                full_text = full_text.replace('{conclusion}', site_info[5] or '')  # Номер заключения
                full_text = full_text.replace('{conclusion_date}', self.format_date(site_info[6]) if site_info[6] else '')  # Дата заключения
                
                # Если текст изменился, обновляем параграф с сохранением форматирования
                if full_text != paragraph.text:
                    # Сохраняем форматирование первого run'а
                    if paragraph.runs:
                        first_run = paragraph.runs[0]
                        # Очищаем все run'ы кроме первого
                        for i in range(len(paragraph.runs) - 1, 0, -1):
                            paragraph._element.remove(paragraph.runs[i]._element)
                        # Заменяем текст в первом run'е
                        first_run.text = full_text
                    else:
                        # Если нет run'ов, создаем новый
                        paragraph.text = full_text

    def _fill_general_info_table2(self, table, site_info, welds_data):
        """Заполняет первую таблицу общими данными площадки для шаблона 2"""
        # Получаем данные о сварщиках и заявке из первого шва
        welder1 = welder2 = welder3 = application = application_date = attachment = ''
        if welds_data and len(welds_data) > 0:
            first_weld = welds_data[0]
            if len(first_weld) >= 11:
                welder1 = first_weld[4] or ''  # welder1
                welder2 = first_weld[5] or ''  # welder2
                welder3 = first_weld[6] or ''  # welder3
                application = first_weld[7] or ''  # application
                application_date = first_weld[8] or ''  # application_date
                attachment = first_weld[9] or ''  # attachment
        
        # Проходим по всем ячейкам таблицы и заменяем теги
        for row in table.rows:
            for cell in row.cells:
                # Получаем весь текст ячейки
                full_text = cell.text
                
                # Проверяем, есть ли теги в ячейке
                if '{' in full_text and '}' in full_text:
                    # Заменяем только те теги, которые есть в шаблоне 2
                    full_text = full_text.replace('{ORGANIZATION_NAME}', site_info[13] or '')
                    full_text = full_text.replace('{OBJECT_NAME}', site_info[11] or '')
                    full_text = full_text.replace('{name}', site_info[1] or '')
                    full_text = full_text.replace('{material}', site_info[2] or '')
                    full_text = full_text.replace('{work_date}', self.format_date(site_info[3]) if site_info[3] else '')
                    full_text = full_text.replace('{conclusion}', site_info[5] or '')
                    full_text = full_text.replace('{conclusion_date}', self.format_date(site_info[6]) if site_info[6] else '')
                    full_text = full_text.replace('{application}', application)
                    full_text = full_text.replace('{application_date}', self.format_date(application_date) if application_date else '')
                    full_text = full_text.replace('{attachment}', attachment)
                    full_text = full_text.replace('{welder1}', welder1)
                    full_text = full_text.replace('{welder2}', welder2)
                    full_text = full_text.replace('{welder3}', welder3)
                    full_text = full_text.replace('{volume_assessment}', welds_data[0][3] if welds_data and len(welds_data[0]) > 3 else '')
                    
                    # Обновляем текст с сохранением форматирования
                    if full_text != cell.text:
                        # Сохраняем форматирование первого run'а в первом параграфе
                        if cell.paragraphs and cell.paragraphs[0].runs:
                            first_run = cell.paragraphs[0].runs[0]
                            # Очищаем все run'ы кроме первого
                            for i in range(len(cell.paragraphs[0].runs) - 1, 0, -1):
                                cell.paragraphs[0]._element.remove(cell.paragraphs[0].runs[i]._element)
                            # Заменяем текст в первом run'е
                            first_run.text = full_text
                        else:
                            # Если нет run'ов, создаем новый
                            cell.text = full_text

    def _fill_welds_table2(self, table, welds_data):
        """Заполняет вторую таблицу данными швов для шаблона 2 (только замена тегов, без добавления строк)"""
        if not welds_data:
            return
        
        # Заменяем теги в существующих ячейках таблицы
        for row in table.rows:
            for cell in row.cells:
                full_text = cell.text
                
                # Заменяем тег volume_assessment в существующих ячейках
                if '{volume_assessment}' in full_text:
                    # Берем данные из первого шва для общего объема
                    first_weld = welds_data[0] if welds_data else None
                    volume_text = str(first_weld[3]) if first_weld and len(first_weld) > 3 and first_weld[3] else ''
                    full_text = full_text.replace('{volume_assessment}', volume_text)
                    
                    # Обновляем текст с сохранением форматирования
                    if full_text != cell.text:
                        if cell.paragraphs and cell.paragraphs[0].runs:
                            first_run = cell.paragraphs[0].runs[0]
                            for i in range(len(cell.paragraphs[0].runs) - 1, 0, -1):
                                cell.paragraphs[0]._element.remove(cell.paragraphs[0].runs[i]._element)
                            first_run.text = full_text
                        else:
                            cell.text = full_text
    
    def _fill_document_paragraphs(self, doc, site_info, welds_data):
        """Заполняет теги в параграфах документа"""
        # Получаем данные о сварщиках и заявке из первого шва
        welder1 = welder2 = welder3 = application = application_date = attachment = ''
        if welds_data and len(welds_data) > 0:
            first_weld = welds_data[0]
            if len(first_weld) >= 11:
                welder1 = first_weld[4] or ''
                welder2 = first_weld[5] or ''
                welder3 = first_weld[6] or ''
                application = first_weld[7] or ''
                application_date = first_weld[8] or ''
                attachment = first_weld[10] or ''
        
        # Проходим по всем параграфам документа
        for paragraph in doc.paragraphs:
            # Получаем весь текст параграфа
            full_text = paragraph.text
            
            # Заменяем теги на данные
            full_text = full_text.replace('{ORGANIZATION_NAME}', site_info[13] or '')
            full_text = full_text.replace('{OBJECT_NAME}', site_info[11] or '')
            full_text = full_text.replace('{name}', site_info[1] or '')
            full_text = full_text.replace('{application}', application)
            full_text = full_text.replace('{application_date}', self.format_date(application_date) if application_date else '')
            full_text = full_text.replace('{work_date}', self.format_date(site_info[3]) if site_info[3] else '')
            full_text = full_text.replace('{material}', site_info[2] or '')
            full_text = full_text.replace('{welder1}', welder1)
            full_text = full_text.replace('{welder2}', welder2)
            full_text = full_text.replace('{welder3}', welder3)
            full_text = full_text.replace('{attachment}', attachment)
            full_text = full_text.replace('{conclusion}', site_info[5] or '')  # Номер заключения
            full_text = full_text.replace('{conclusion_date}', self.format_date(site_info[6]) if site_info[6] else '')  # Дата заключения
            
            # Если текст изменился, обновляем параграф с сохранением форматирования
            if full_text != paragraph.text:
                # Сохраняем форматирование первого run'а
                if paragraph.runs:
                    first_run = paragraph.runs[0]
                    # Очищаем все run'ы кроме первого
                    for i in range(len(paragraph.runs) - 1, 0, -1):
                        paragraph._element.remove(paragraph.runs[i]._element)
                    # Заменяем текст в первом run'е
                    first_run.text = full_text
                else:
                    # Если нет run'ов, создаем новый
                    paragraph.text = full_text
    
    def show_site_filter_menu(self):
        # Создаем окно выбора столбца для фильтрации площадок
        filter_window = tk.Toplevel(self.root)
        filter_window.title("Выбор столбца для фильтрации площадок")
        filter_window.geometry("500x600")
        filter_window.transient(self.root)
        filter_window.grab_set()
        
        # Список столбцов для площадок
        columns = ('название', 'дата работ', 'стыков', 'заключение', 
                  'дата заключения', 'счёт', 'дата счёта', 'папка', 'договор', 
                  'вид работ', 'материал', 'погонных метров')
        
        tk.Label(filter_window, text="Выберите столбец для фильтрации:", 
                font=('Arial', 10, 'bold')).pack(pady=10)
        
        # Создаем список столбцов
        listbox = tk.Listbox(filter_window, font=('Arial', 9))
        listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        for i, col in enumerate(columns):
            listbox.insert(tk.END, f"{i+1}. {col}")
        
        def on_select():
            selection = listbox.curselection()
            if selection:
                column_index = selection[0]
                filter_window.destroy()
                self.show_site_filter_menu_for_column(column_index)
        
        # Кнопки
        btn_frame = tk.Frame(filter_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
        tk.Button(btn_frame, text="Отмена", command=filter_window.destroy).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="Выбрать", command=on_select, 
                 bg='#4CAF50', fg='white').pack(side=tk.RIGHT, padx=5)
        
        # Двойной клик для быстрого выбора
        listbox.bind("<Double-1>", lambda e: on_select())
    
    def show_data_filter_menu(self):
        # Создаем окно выбора столбца для фильтрации
        filter_window = tk.Toplevel(self.root)
        filter_window.title("Выбор столбца для фильтрации данных")
        filter_window.geometry("500x600")
        filter_window.transient(self.root)
        filter_window.grab_set()
        
        # Список столбцов
        columns = ('название', 'заключение', 'дата заключения', 'заявка', 'дата заявка', 'дата работ', 
                  'материал', 'труба, стык', 'пог. метры', 'поряд. номер', '№ шва', 'тип соединения',
                  'обнаруженные дефекты', 'объем оценка', 'сварщик 1', 'сварщик 2', 'сварщик 3',
                  'приложение', 'прибор', 'вид работ', 'счёт', 'дата счёта', 'папка', 'договор')
        
        tk.Label(filter_window, text="Выберите столбец для фильтрации:", 
                font=('Arial', 10, 'bold')).pack(pady=10)
        
        # Создаем список столбцов
        listbox = tk.Listbox(filter_window, font=('Arial', 9))
        listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        for i, col in enumerate(columns):
            listbox.insert(tk.END, f"{i+1}. {col}")
        
        def on_select():
            selection = listbox.curselection()
            if selection:
                column_index = selection[0]
                filter_window.destroy()
                self.show_filter_menu_for_column(column_index)
        
        # Кнопки
        btn_frame = tk.Frame(filter_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
        tk.Button(btn_frame, text="Отмена", command=filter_window.destroy).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="Выбрать", command=on_select, 
                 bg='#4CAF50', fg='white').pack(side=tk.RIGHT, padx=5)
        
        # Двойной клик для быстрого выбора
        listbox.bind("<Double-1>", lambda e: on_select())
    
    def show_site_filter_menu_for_column(self, column_index):
        columns = ('название', 'дата работ', 'стыков', 'заключение', 
                  'дата заключения', 'счёт', 'дата счёта', 'папка', 'договор', 
                  'вид работ', 'материал', 'погонных метров')
        
        if column_index >= len(columns):
            return
            
        column_name = columns[column_index]
        
        # Создаем окно фильтра
        filter_window = tk.Toplevel(self.root)
        filter_window.title(f"Фильтр: {column_name}")
        filter_window.geometry("500x600")
        filter_window.transient(self.root)
        filter_window.grab_set()
        
        # Получаем уникальные значения из данных
        unique_values = set()
        for item in self.sites_data:
            if len(item) > column_index:
                value = str(item[column_index]).strip()
                if value:
                    unique_values.add(value)
        
        # Создаем прокручиваемый фрейм
        main_frame = tk.Frame(filter_window)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Canvas для прокрутки
        canvas = tk.Canvas(main_frame)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Добавляем чекбоксы для каждого значения
        checkboxes = {}
        for value in sorted(unique_values):
            var = tk.BooleanVar(value=True)  # По умолчанию все выбраны
            cb = tk.Checkbutton(scrollable_frame, text=value, variable=var, 
                               font=('Arial', 9), anchor='w')
            cb.pack(fill=tk.X, padx=5, pady=2)
            checkboxes[value] = var
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Кнопки управления
        btn_frame = tk.Frame(filter_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        
        def select_all():
            for var in checkboxes.values():
                var.set(True)
        
        def deselect_all():
            for var in checkboxes.values():
                var.set(False)
        
        def apply_filter():
            selected_values = set()
            for value, var in checkboxes.items():
                if var.get():
                    selected_values.add(value)
            
            # Применяем фильтр
            self.apply_site_column_filter(column_index, selected_values)
            filter_window.destroy()
        
        def reset_filter():
            self.reset_site_column_filter(column_index)
            filter_window.destroy()
        
        tk.Button(btn_frame, text="Выбрать все", command=select_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Снять все", command=deselect_all).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Применить", command=apply_filter, 
                 bg='#4CAF50', fg='white').pack(side=tk.RIGHT, padx=5)
        tk.Button(btn_frame, text="Сбросить", command=reset_filter, 
                 bg='#f44336', fg='white').pack(side=tk.RIGHT, padx=5)
    
    def apply_site_column_filter(self, column_index, selected_values):
        # Очищаем таблицу
        for item in self.site_tree.get_children():
            self.site_tree.delete(item)
        
        # Очищаем словарь соответствий
        self.site_items_to_ids.clear()
        
        # Добавляем отфильтрованные данные
        for i, item in enumerate(self.sites_data):
            if len(item) > column_index:
                value = str(item[column_index]).strip()
                if value in selected_values:
                    # Получаем соответствующий site_id из оригинальных данных
                    if hasattr(self, 'original_sites_data') and i < len(self.original_sites_data):
                        site_id = self.original_sites_data[i][0]  # ID в первой позиции
                        new_item = self.site_tree.insert('', tk.END, values=item)
                        self.site_items_to_ids[new_item] = site_id
                    else:
                        self.site_tree.insert('', tk.END, values=item)
    
    def reset_site_column_filter(self, column_index):
        # Очищаем таблицу
        for item in self.site_tree.get_children():
            self.site_tree.delete(item)
        
        # Очищаем словарь соответствий
        self.site_items_to_ids.clear()
        
        # Добавляем все данные
        for i, item in enumerate(self.sites_data):
            if hasattr(self, 'original_sites_data') and i < len(self.original_sites_data):
                site_id = self.original_sites_data[i][0]  # ID в первой позиции
                new_item = self.site_tree.insert('', tk.END, values=item)
                self.site_items_to_ids[new_item] = site_id
            else:
                self.site_tree.insert('', tk.END, values=item)
    
    def reset_data_filters(self):
        # Сбрасываем все фильтры для таблицы данных площадки
        for item in self.site_data_tree.get_children():
            self.site_data_tree.delete(item)
        
        # Добавляем все данные
        for item in self.site_data:
            self.site_data_tree.insert('', tk.END, values=item)
        
        messagebox.showinfo("Фильтр", "Все фильтры для таблицы 'Данные площадки' сброшены")
    
    def reset_site_filters(self):
        # Сбрасываем все фильтры для таблицы площадок
        for item in self.site_tree.get_children():
            self.site_tree.delete(item)
        
        # Очищаем словарь соответствий
        self.site_items_to_ids.clear()
        
        # Добавляем все данные
        for i, item in enumerate(self.sites_data):
            if hasattr(self, 'original_sites_data') and i < len(self.original_sites_data):
                site_id = self.original_sites_data[i][0]  # ID в первой позиции
                new_item = self.site_tree.insert('', tk.END, values=item)
                self.site_items_to_ids[new_item] = site_id
            else:
                self.site_tree.insert('', tk.END, values=item)
        
        messagebox.showinfo("Фильтр", "Все фильтры для таблицы 'Площадка' сброшены")


class OrganizationDialog:
    def __init__(self, parent, title):
        self.result = None
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("400x250")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Поля ввода
        tk.Label(self.dialog, text="Название организации:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.name_entry = tk.Entry(self.dialog, width=40, font=('Arial', 10))
        self.name_entry.pack(pady=5)
        
        tk.Label(self.dialog, text="Описание:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.description_entry = tk.Entry(self.dialog, width=40, font=('Arial', 10))
        self.description_entry.pack(pady=5)
        
        # Кнопки
        btn_frame = tk.Frame(self.dialog)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Отмена", command=self.cancel, 
                 bg='#f44336', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="Добавить", command=self.ok, 
                 bg='#4CAF50', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        
        # Фокус на поле ввода
        self.name_entry.focus_set()
        
        # Обработка Enter
        self.dialog.bind('<Return>', lambda e: self.ok())
        self.dialog.bind('<Escape>', lambda e: self.cancel())
    
    def ok(self):
        name = self.name_entry.get().strip()
        if not name:
            messagebox.showwarning("Предупреждение", "Введите название организации")
            return
        
        description = self.description_entry.get().strip()
        self.result = (name, description)
        self.dialog.destroy()
    
    def cancel(self):
        self.dialog.destroy()

class ObjectDialog:
    def __init__(self, parent, title):
        self.result = None
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("400x300")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Поля ввода
        tk.Label(self.dialog, text="Название объекта:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.name_entry = tk.Entry(self.dialog, width=40, font=('Arial', 10))
        self.name_entry.pack(pady=5)
        
        tk.Label(self.dialog, text="Адрес:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.address_entry = tk.Entry(self.dialog, width=40, font=('Arial', 10))
        self.address_entry.pack(pady=5)
        
        tk.Label(self.dialog, text="Описание:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.description_entry = tk.Entry(self.dialog, width=40, font=('Arial', 10))
        self.description_entry.pack(pady=5)
        
        # Кнопки
        btn_frame = tk.Frame(self.dialog)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Отмена", command=self.cancel, 
                 bg='#f44336', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="Добавить", command=self.ok, 
                 bg='#4CAF50', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        
        # Фокус на поле ввода
        self.name_entry.focus_set()
        
        # Обработка Enter
        self.dialog.bind('<Return>', lambda e: self.ok())
        self.dialog.bind('<Escape>', lambda e: self.cancel())
    
    def ok(self):
        name = self.name_entry.get().strip()
        if not name:
            messagebox.showwarning("Предупреждение", "Введите название объекта")
            return
        
        address = self.address_entry.get().strip()
        description = self.description_entry.get().strip()
        self.result = (name, address, description)
        self.dialog.destroy()
    
    def cancel(self):
        self.dialog.destroy()

class SiteDialog:
    def __init__(self, parent, title):
        self.result = None
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("900x1000")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Создаем фрейм с прокруткой
        canvas = tk.Canvas(self.dialog)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Поля ввода
        tk.Label(scrollable_frame, text="Название площадки:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.name_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.name_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Материал:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.material_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.material_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Дата работ (YYYY-MM-DD):", font=('Arial', 10, 'bold')).pack(pady=5)
        self.work_date_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.work_date_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Количество стыков:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.joints_count_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.joints_count_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Заключение:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.conclusion_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.conclusion_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Дата заключения (YYYY-MM-DD):", font=('Arial', 10, 'bold')).pack(pady=5)
        self.conclusion_date_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.conclusion_date_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Номер счета:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.invoice_number_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.invoice_number_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Дата счета (YYYY-MM-DD):", font=('Arial', 10, 'bold')).pack(pady=5)
        self.invoice_date_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.invoice_date_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Папка:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.folder_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.folder_entry.pack(pady=5)
        
        tk.Label(scrollable_frame, text="Договор:", font=('Arial', 10, 'bold')).pack(pady=5)
        self.contract_entry = tk.Entry(scrollable_frame, width=50, font=('Arial', 10))
        self.contract_entry.pack(pady=5)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Кнопки
        btn_frame = tk.Frame(self.dialog)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Отмена", command=self.cancel, 
                 bg='#f44336', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="Добавить", command=self.ok, 
                 bg='#4CAF50', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        
        # Фокус на поле ввода
        self.name_entry.focus_set()
        
        # Обработка Enter
        self.dialog.bind('<Return>', lambda e: self.ok())
        self.dialog.bind('<Escape>', lambda e: self.cancel())
    
    def ok(self):
        name = self.name_entry.get().strip()
        if not name:
            messagebox.showwarning("Предупреждение", "Введите название площадки")
            return
        
        material = self.material_entry.get().strip()
        work_date = self.work_date_entry.get().strip()
        
        # Проверяем количество стыков
        joints_count = None
        joints_text = self.joints_count_entry.get().strip()
        if joints_text:
            try:
                joints_count = int(joints_text)
            except ValueError:
                messagebox.showwarning("Предупреждение", "Количество стыков должно быть числом")
                return
        
        conclusion = self.conclusion_entry.get().strip()
        conclusion_date = self.conclusion_date_entry.get().strip()
        invoice_number = self.invoice_number_entry.get().strip()
        invoice_date = self.invoice_date_entry.get().strip()
        folder = self.folder_entry.get().strip()
        contract = self.contract_entry.get().strip()
        
        self.result = (name, material, work_date, joints_count, conclusion, conclusion_date, 
                      invoice_number, invoice_date, folder, contract)
        self.dialog.destroy()
    
    def cancel(self):
        self.dialog.destroy()

class SiteDataDialog:
    def __init__(self, parent, title):
        self.result = None
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("950x800")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Создаем фрейм с прокруткой
        canvas = tk.Canvas(self.dialog)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Поля ввода
        fields = [
            ("name", "Название:"),
            ("conclusion", "Заключение:"),
            ("conclusion_date", "Дата заключения (YYYY-MM-DD):"),
            ("application", "Заявка:"),
            ("application_date", "Дата заявки (YYYY-MM-DD):"),
            ("work_date", "Дата работ (YYYY-MM-DD):"),
            ("material", "Материал:"),
            ("pipe_joint", "Стык трубы:"),
            ("joints_count", "Количество стыков:"),
            ("linear_meters", "Погонные метры:"),
            ("weld_number", "Номер сварки:"),
            ("connection_type", "Тип соединения:"),
            ("detected_defects", "Обнаруженные дефекты:"),
            ("volume_assessment", "Оценка объема:"),
            ("welder1", "Сварщик 1:"),
            ("welder2", "Сварщик 2:"),
            ("welder3", "Сварщик 3:"),
            ("attachment", "Приложение:"),
            ("device", "Прибор:"),
            ("work_type", "Тип работ:"),
            ("invoice_number", "Номер счета:"),
            ("invoice_date", "Дата счета (YYYY-MM-DD):"),
            ("folder", "Папка:"),
            ("contract", "Договор:")
        ]
        
        self.entries = {}
        
        for field, label in fields:
            tk.Label(scrollable_frame, text=label, font=('Arial', 10, 'bold')).pack(pady=2)
            entry = tk.Entry(scrollable_frame, width=60, font=('Arial', 10))
            entry.pack(pady=2)
            self.entries[field] = entry
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Кнопки
        btn_frame = tk.Frame(self.dialog)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Отмена", command=self.cancel, 
                 bg='#f44336', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Button(btn_frame, text="Добавить", command=self.ok, 
                 bg='#4CAF50', fg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        
        # Фокус на первое поле
        self.entries['name'].focus_set()
        
        # Обработка Enter
        self.dialog.bind('<Return>', lambda e: self.ok())
        self.dialog.bind('<Escape>', lambda e: self.cancel())
    
    def ok(self):
        name = self.entries['name'].get().strip()
        if not name:
            messagebox.showwarning("Предупреждение", "Введите название")
            return
        
        # Собираем данные
        data = {}
        for field, entry in self.entries.items():
            value = entry.get().strip()
            if value:
                # Проверяем числовые поля
                if field in ['joints_count', 'linear_meters']:
                    try:
                        data[field] = float(value) if '.' in value else int(value)
                    except ValueError:
                        messagebox.showwarning("Предупреждение", f"Поле '{field}' должно быть числом")
                        return
                else:
                    data[field] = value
            else:
                data[field] = ""
        
        self.result = data
        self.dialog.destroy()
    
    def cancel(self):
        self.dialog.destroy()


class UniversalSiteDialog:
    def __init__(self, parent, title, org_data=None, previous_data=None):
        self.result = None
        self.org_data = org_data or {}
        self.previous_data = previous_data or {}
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("1000x750")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Создаем фрейм с прокруткой
        canvas = tk.Canvas(self.dialog)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Заголовок
        tk.Label(scrollable_frame, text="Площадка с данными", 
                font=('Arial', 14, 'bold')).pack(pady=10)
        
        # Информация об организации
        if self.org_data:
            info_frame = tk.LabelFrame(scrollable_frame, text="Информация об организации", 
                                     font=('Arial', 10, 'bold'))
            info_frame.pack(fill=tk.X, padx=10, pady=5)
            
            tk.Label(info_frame, text=f"Организация: {self.org_data.get('organization_name', '')}", 
                    font=('Arial', 9)).pack(anchor='w', padx=5, pady=2)
            tk.Label(info_frame, text=f"Объект: {self.org_data.get('object_name', '')}", 
                    font=('Arial', 9)).pack(anchor='w', padx=5, pady=2)
            tk.Label(info_frame, text=f"Адрес: {self.org_data.get('object_address', '')}", 
                    font=('Arial', 9)).pack(anchor='w', padx=5, pady=2)
        
        # Создаем основной контейнер с двумя колонками
        main_container = tk.Frame(scrollable_frame)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Левая колонка - основные поля площадки
        left_frame = tk.LabelFrame(main_container, text="Основные данные площадки", 
                                 font=('Arial', 10, 'bold'))
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        
        # Правая колонка - дополнительные поля
        right_frame = tk.LabelFrame(main_container, text="Дополнительные данные (будут применены ко всем стыкам)", 
                                  font=('Arial', 10, 'bold'))
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        
        self.entries = {}
        
        # Поля площадки (левая колонка) - структура как в панели "Данные площадки"
        site_fields = [
            ("name", "Название:", True),
            ("conclusion", "Заключение:", False),
            ("conclusion_date", "Дата заключения (YYYY-MM-DD):", False),
            ("application", "Заявка:", False),
            ("application_date", "Дата заявки (YYYY-MM-DD):", False),
            ("work_date", "Дата работ (YYYY-MM-DD):", False),
            ("material", "Материал:", False),
            ("pipe_joint", "Труба, стык:", False),
            ("linear_meters", "Погонные метры:", False),
            ("joints_count", "Поряд. номер:", True),
            ("weld_number", "№ шва:", False),
            ("connection_type", "Тип соединения:", False)
        ]
        
        for field, label, required in site_fields:
            frame = tk.Frame(left_frame)
            frame.pack(fill=tk.X, padx=5, pady=2)
            
            tk.Label(frame, text=label, width=20, anchor='w').pack(side=tk.LEFT)
            
            # Создаем выпадающий список или поле ввода в зависимости от поля
            if field in ['name', 'conclusion', 'application', 'material', 'pipe_joint', 'connection_type']:
                # Выпадающий список для полей с историей
                combo = ttk.Combobox(frame, width=23, state='normal')
                combo.pack(side=tk.LEFT, padx=(5, 0))
                
                # Заполняем данными из предыдущих площадок
                if field == 'name' and 'names' in self.previous_data:
                    combo['values'] = self.previous_data['names']
                elif field == 'conclusion' and 'conclusions' in self.previous_data:
                    combo['values'] = self.previous_data['conclusions']
                elif field == 'application' and 'applications' in self.previous_data:
                    combo['values'] = self.previous_data['applications']
                elif field == 'material' and 'materials' in self.previous_data:
                    combo['values'] = self.previous_data['materials']
                elif field == 'pipe_joint' and 'pipe_joints' in self.previous_data:
                    combo['values'] = self.previous_data['pipe_joints']
                elif field == 'connection_type' and 'connection_types' in self.previous_data:
                    combo['values'] = self.previous_data['connection_types']
                
                self.entries[field] = combo
            else:
                # Обычное поле ввода
                entry = tk.Entry(frame, width=25)
                entry.pack(side=tk.LEFT, padx=(5, 0))
                self.entries[field] = entry
            
            if required:
                tk.Label(frame, text="*", fg='red').pack(side=tk.LEFT, padx=(2, 0))
        
        # Дополнительные поля (правая колонка) - оставшиеся поля из панели "Данные площадки"
        data_fields = [
            ("detected_defects", "Обнаруженные дефекты:"),
            ("volume_assessment", "Объем оценка:"),
            ("welder1", "Сварщик 1:"),
            ("welder2", "Сварщик 2:"),
            ("welder3", "Сварщик 3:"),
            ("attachment", "Приложение:"),
            ("device", "Прибор:"),
            ("work_type", "Вид работ:"),
            ("invoice_number", "Счёт:"),
            ("invoice_date", "Дата счёта (YYYY-MM-DD):"),
            ("folder", "Папка:"),
            ("contract", "Договор:")
        ]
        
        for field, label in data_fields:
            frame = tk.Frame(right_frame)
            frame.pack(fill=tk.X, padx=5, pady=2)
            
            tk.Label(frame, text=label, width=20, anchor='w').pack(side=tk.LEFT)
            
            # Создаем выпадающий список или поле ввода в зависимости от поля
            if field in ['detected_defects', 'volume_assessment', 'welder1', 'welder2', 'welder3', 
                        'attachment', 'device', 'work_type', 'invoice_number', 'folder', 'contract']:
                # Выпадающий список для полей с историей
                combo = ttk.Combobox(frame, width=23, state='normal')
                combo.pack(side=tk.LEFT, padx=(5, 0))
                
                # Заполняем данными из предыдущих площадок
                if field == 'detected_defects' and 'detected_defects' in self.previous_data:
                    combo['values'] = self.previous_data['detected_defects']
                elif field == 'volume_assessment' and 'volume_assessments' in self.previous_data:
                    combo['values'] = self.previous_data['volume_assessments']
                elif field == 'welder1' and 'welders1' in self.previous_data:
                    combo['values'] = self.previous_data['welders1']
                elif field == 'welder2' and 'welders2' in self.previous_data:
                    combo['values'] = self.previous_data['welders2']
                elif field == 'welder3' and 'welders3' in self.previous_data:
                    combo['values'] = self.previous_data['welders3']
                elif field == 'attachment' and 'attachments' in self.previous_data:
                    combo['values'] = self.previous_data['attachments']
                elif field == 'device' and 'devices' in self.previous_data:
                    combo['values'] = self.previous_data['devices']
                elif field == 'work_type' and 'work_types' in self.previous_data:
                    combo['values'] = self.previous_data['work_types']
                elif field == 'invoice_number' and 'invoice_numbers' in self.previous_data:
                    combo['values'] = self.previous_data['invoice_numbers']
                elif field == 'folder' and 'folders' in self.previous_data:
                    combo['values'] = self.previous_data['folders']
                elif field == 'contract' and 'contracts' in self.previous_data:
                    combo['values'] = self.previous_data['contracts']
                
                self.entries[field] = combo
            else:
                # Обычное поле ввода
                entry = tk.Entry(frame, width=25)
                entry.pack(side=tk.LEFT, padx=(5, 0))
                self.entries[field] = entry
        
        # Автозаполнение на основе данных организации
        if self.org_data:
            self.entries['name'].insert(0, f"Площадка {self.org_data.get('object_name', '')}")
            
            # Автозаполнение для выпадающих списков
            if 'material' in self.entries and isinstance(self.entries['material'], ttk.Combobox):
                self.entries['material'].set("труба ст.")
            elif 'material' in self.entries:
                self.entries['material'].insert(0, "труба ст.")
                
            if 'work_type' in self.entries and isinstance(self.entries['work_type'], ttk.Combobox):
                self.entries['work_type'].set("ВИК")
            elif 'work_type' in self.entries:
                self.entries['work_type'].insert(0, "ВИК")
                
            if 'device' in self.entries and isinstance(self.entries['device'], ttk.Combobox):
                self.entries['device'].set("УЗК-прибор")
            elif 'device' in self.entries:
                self.entries['device'].insert(0, "УЗК-прибор")
        
        # Кнопки
        button_frame = tk.Frame(scrollable_frame)
        button_frame.pack(pady=20)
        
        tk.Button(button_frame, text="Сохранить", command=self.save, 
                 bg='#4CAF50', fg='white', font=('Arial', 10), width=15).pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="Отмена", command=self.cancel, 
                 bg='#f44336', fg='white', font=('Arial', 10), width=15).pack(side=tk.LEFT, padx=5)
        
        # Размещаем canvas и scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
    
    def save(self):
        # Проверяем обязательные поля
        if not self.entries['name'].get().strip():
            messagebox.showwarning("Предупреждение", "Введите название")
            return
        
        if not self.entries['joints_count'].get().strip():
            messagebox.showwarning("Предупреждение", "Введите порядковый номер")
            return
        
        # Проверяем количество стыков
        try:
            joints_count = int(self.entries['joints_count'].get())
            if joints_count <= 0:
                messagebox.showwarning("Предупреждение", "Количество стыков должно быть больше 0")
                return
        except ValueError:
            messagebox.showwarning("Предупреждение", "Количество стыков должно быть числом")
            return
        
        # Собираем данные
        data = {}
        for field, widget in self.entries.items():
            # Получаем значение в зависимости от типа виджета
            if isinstance(widget, ttk.Combobox):
                value = widget.get().strip()
            else:
                value = widget.get().strip()
                
            if value:
                # Проверяем числовые поля
                if field in ['joints_count', 'linear_meters']:
                    try:
                        data[field] = float(value) if '.' in value else int(value)
                    except ValueError:
                        messagebox.showwarning("Предупреждение", f"Поле '{field}' должно быть числом")
                        return
                else:
                    data[field] = value
            else:
                data[field] = ""
        
        self.result = data
        self.dialog.destroy()
    
    def cancel(self):
        self.dialog.destroy()


def main():
    # Создаем главное окно с современным дизайном
    root = ttk.Window(themename="cosmo")  # Спокойная светлая тема
    root.title("GeoMetal - База Данных по контролю сварных соединений")
    root.geometry("1400x900")
    root.minsize(1200, 700)
    
    app = GeoMetalApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
