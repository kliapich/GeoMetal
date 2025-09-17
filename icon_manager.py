import tkinter as tk
from PIL import Image, ImageTk
import os

class IconManager:
    def __init__(self):
        self.icons = {}
        self.icon_size = (32, 32)  # Увеличенный размер иконок
    
    def load_png_icon(self, png_path, size=None):
        """Загружает PNG иконку и конвертирует в PhotoImage"""
        if size is None:
            size = self.icon_size
        
        try:
            # Загружаем PNG изображение
            image = Image.open(png_path)
            
            # Изменяем размер иконки
            image = image.resize(size, Image.Resampling.LANCZOS)
            
            # Конвертируем в PhotoImage для tkinter
            photo = ImageTk.PhotoImage(image)
            
            return photo
        except Exception as e:
            print(f"Ошибка загрузки иконки {png_path}: {e}")
            return None
    
    def get_icon(self, icon_name, size=None):
        """Получает иконку по имени"""
        if icon_name not in self.icons:
            png_path = f"{icon_name}.png"
            if os.path.exists(png_path):
                self.icons[icon_name] = self.load_png_icon(png_path, size)
            else:
                print(f"Файл иконки {png_path} не найден")
                return None
        
        return self.icons[icon_name]
    
    def create_icon_button(self, parent, icon_name, command=None, tooltip="", **kwargs):
        """Создает компактную кнопку с символом"""
        # Маппинг иконок на символы
        icon_map = {
            "sticky-note-add-line": "+",
            "delete-bin-line": "🗑",
            "file-edit-line": "✏",
            "search-2-line": "🔍",
            "close-large-line": "✕",
            "import-line": "↓",
            "file-excel-2-line": "📊",
            "add-organization": "+",
            "remove-organization": "🗑",
            "edit-organization": "✏",
            "add-object": "+",
            "remove-object": "🗑",
            "edit-object": "✏",
            "add-site": "+",
            "remove-site": "🗑",
            "edit-site": "✏",
            "filter": "🔍",
            "reset": "↺",
            "apply": "✓",
            "cancel": "✕",
            "save": "💾",
            "export": "📤",
            "import": "📥",
            "remove-data": "🗑",
            "export-sites": "📊",
            "filter-data": "🔍",
            "reset-filter": "↺",
            "filter-sites": "🔍",
            "select-all": "☑",
            "deselect-all": "☐",
            "select": "✓"
        }
        
        symbol = icon_map.get(icon_name, "?")
        
        # Настройки для компактных кнопок
        button_kwargs = {
            'text': symbol,
            'width': 3  # Компактная ширина
        }
        button_kwargs.update(kwargs)
        
        # Создаем кнопку
        try:
            import ttkbootstrap as ttk
            # Убираем параметры, которые не поддерживает ttk.Button
            ttk_kwargs = {k: v for k, v in button_kwargs.items() if k not in ['height', 'bootstyle']}
            button = ttk.Button(parent, command=command, **ttk_kwargs)
        except:
            button = tk.Button(parent, command=command, **button_kwargs)
        
        # Добавляем подсказку если указана
        if tooltip:
            self.create_tooltip(button, tooltip)
        
        return button
    
    def create_tooltip(self, widget, text):
        """Создает подсказку для виджета"""
        def on_enter(event):
            tooltip = tk.Toplevel()
            tooltip.wm_overrideredirect(True)
            tooltip.wm_geometry(f"+{event.x_root+10}+{event.y_root+10}")
            
            label = tk.Label(tooltip, text=text, background="lightyellow", 
                           relief="solid", borderwidth=1, font=("Arial", 9))
            label.pack()
            
            widget.tooltip = tooltip
        
        def on_leave(event):
            if hasattr(widget, 'tooltip'):
                widget.tooltip.destroy()
                del widget.tooltip
        
        widget.bind("<Enter>", on_enter)
        widget.bind("<Leave>", on_leave)

# Создаем глобальный экземпляр менеджера иконок
icon_manager = IconManager()
