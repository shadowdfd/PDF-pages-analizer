"""Редактор устройств, материалов и конфигурации расчёта."""
import copy
import os
import sys
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox
import yaml
from modules.print_calculation import DEFAULT_PARAMETERS, validate_config, number

DEVICE_TYPES = {'laser': 'Лазерный принтер', 'plotter': 'Плоттер'}
DEVICE_COLORS = {'bw': 'Чёрно-белый', 'color': 'Цветной'}
MATERIAL_TYPES = {'sheet': 'Пачка листов', 'roll': 'Рулон'}
MATERIAL_FORMATS = {'sheet': ('A3', 'A4'), 'roll': ('297', '420', '594', '841', '1189')}

DEFAULT_PRINT_CONFIG = {
    'devices': [
        {'name': 'Kyocera 8124', 'type': 'laser', 'color': 'color', 'default': True,
         'modes': {'обычный': {'A5': 24.0, 'A4': 24.0, 'A3': 12.0}}},
        {'name': 'Canon T200', 'type': 'plotter', 'color': 'color', 'default': True,
         'modes': {
             'эконом': {'297': 3000.0, '420': 2974.0, '594': 2103.0, '841': 1485.0, '1189': 1050.0},
             'высокое': {'297': 2000.0, '420': 1699.0, '594': 1051.0, '841': 849.0, '1189': 600.0},
         }},
    ],
    'materials': [
        {'type': 'sheet', 'format': 'A4', 'quantity': 500, 'price': 200.0},
        {'type': 'sheet', 'format': 'A3', 'quantity': 500, 'price': 400.0},
        {'type': 'roll', 'format': '297', 'quantity': 175.0, 'price': 900.0},
        {'type': 'roll', 'format': '420', 'quantity': 175.0, 'price': 1200.0},
        {'type': 'roll', 'format': '594', 'quantity': 150.0, 'price': 1864.0},
        {'type': 'roll', 'format': '841', 'quantity': 150.0, 'price': 2640.0},
        {'type': 'roll', 'format': '1189', 'quantity': 150.0, 'price': 5000.0},
    ],
    'parameters': dict(DEFAULT_PARAMETERS),
}


def config_path():
    base = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent.parent
    return base / 'print_calculation.yaml'


def load_config():
    path = config_path()
    if not path.exists():
        defaults = copy.deepcopy(DEFAULT_PRINT_CONFIG)
        validate_config(defaults)
        try:
            # Исключительное создание не перезапишет файл, созданный другим процессом.
            with path.open('x', encoding='utf-8', newline='\n') as f:
                yaml.safe_dump(defaults, f, allow_unicode=True, sort_keys=False)
        except FileExistsError:
            pass
    with path.open(encoding='utf-8') as f:
        result = yaml.safe_load(f)
    if not isinstance(result, dict):
        raise ValueError('Файл настроек расчёта должен содержать YAML-словарь')
    result.setdefault('devices', [])
    result.setdefault('materials', [])
    result.setdefault('parameters', {})
    validate_config(result)
    return result


def save_config(config):
    validate_config(config)
    path = config_path()
    temp = path.with_suffix('.yaml.tmp')
    try:
        with temp.open('w', encoding='utf-8', newline='\n') as f:
            yaml.safe_dump(config, f, allow_unicode=True, sort_keys=False)
        os.replace(temp, path)
    finally:
        if temp.exists():
            temp.unlink()


def remembered_directory(key):
    """Возвращает существующий сохранённый каталог или None."""
    value = load_config().get(key)
    if isinstance(value, str) and value and Path(value).is_dir():
        return value
    return None


def remember_directory(key, directory):
    """Обновляет только каталог, сохраняя устройства и прочие настройки."""
    config = load_config()
    config[key] = str(Path(directory).resolve())
    save_config(config)
    return config


class ItemDialog(tk.Toplevel):
    def __init__(self, parent, kind, item=None):
        super().__init__(parent)
        self.title('Устройство' if kind == 'devices' else 'Материал')
        self.withdraw()
        owner = parent.winfo_toplevel()
        self.transient(owner)
        self.result = None; self.kind = kind
        item = item or {}
        self.vars = {}
        frame = ttk.Frame(self, padding=12); frame.pack(fill='both', expand=True)
        if kind == 'devices':
            fields = [('name', 'Наименование', item.get('name', '')), ('type', 'Тип', item.get('type', 'laser')), ('color', 'Цветность', item.get('color', 'bw'))]
        else:
            fields = [('type', 'Тип', item.get('type', 'sheet')), ('format', 'Формат (A4 / A3 / ширина мм)', item.get('format', 'A4')), ('quantity', 'Листов в пачке / длина рулона, м', item.get('quantity', '')), ('price', 'Цена', item.get('price', ''))]
        for index, (key, label, value) in enumerate(fields):
            ttk.Label(frame, text=label).grid(row=index, column=0, sticky='w', pady=3)
            aliases = ({'type': DEVICE_TYPES, 'color': DEVICE_COLORS}.get(key)
                       if kind == 'devices' else {'type': MATERIAL_TYPES}.get(key))
            var = self.vars[key] = tk.StringVar(value=aliases.get(value, str(value)) if aliases else str(value))
            options = tuple(aliases.values()) if aliases else None
            if kind == 'materials' and key == 'format':
                self.format_combo = ttk.Combobox(frame, textvariable=var, state='readonly', width=30)
                widget = self.format_combo
            else:
                widget = ttk.Combobox(frame, textvariable=var, values=options, state='readonly', width=30) if options else ttk.Entry(frame, textvariable=var, width=33)
            widget.grid(row=index, column=1, sticky='ew', padx=5)
        if kind == 'materials':
            self._update_material_formats(preserve=True)
            self.vars['type'].trace_add('write', self._update_material_formats)
        if kind == 'devices':
            row = len(fields)
            self.default_var = tk.BooleanVar(value=item.get('default', False))
            ttk.Checkbutton(frame, text='Использовать по умолчанию',
                            variable=self.default_var).grid(row=row, column=0, columnspan=2, sticky='w', pady=(8, 0))
            ttk.Label(frame, text='Режим; формат; скорость — по одной строке\nДля лазера (A5, A4, A3): обычный; A5; 30\nДля плоттера: высокое; 594; 1500\nПо умолчанию используется первый подходящий режим.').grid(row=row+1, column=0, columnspan=2, sticky='w', pady=(8, 2))
            self.speeds = tk.Text(frame, height=7, width=48)
            self.speeds.grid(row=row+2, column=0, columnspan=2, sticky='nsew')
            for mode, formats in item.get('modes', {}).items():
                for fmt, speed in formats.items():
                    self.speeds.insert('end', f'{mode}; {fmt}; {speed}\n')
        ttk.Button(frame, text='Сохранить', command=self.accept).grid(row=20, column=0, columnspan=2, pady=(10, 0))
        frame.columnconfigure(1, weight=1)
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        owner.update_idletasks()
        self.update_idletasks()
        x = owner.winfo_rootx() + (owner.winfo_width() - self.winfo_reqwidth()) // 2
        y = owner.winfo_rooty() + (owner.winfo_height() - self.winfo_reqheight()) // 2
        self.geometry(f'{x:+d}{y:+d}')
        self.deiconify()
        self.update_idletasks()
        # Координаты geometry относятся к рамке окна, а rootx/rooty — к
        # клиентской области; учитываем заголовок и рамку оконного менеджера.
        dx = round(owner.winfo_rootx() + owner.winfo_width() / 2
                   - self.winfo_rootx() - self.winfo_width() / 2)
        dy = round(owner.winfo_rooty() + owner.winfo_height() / 2
                   - self.winfo_rooty() - self.winfo_height() / 2)
        self.geometry(f'{x + dx:+d}{y + dy:+d}')
        self.grab_set()

    def _update_material_formats(self, *args, preserve=False):
        reverse = {label: code for code, label in MATERIAL_TYPES.items()}
        kind = reverse.get(self.vars['type'].get())
        formats = MATERIAL_FORMATS.get(kind, ())
        current = self.vars['format'].get()
        # Старые конфигурации могли содержать другую ширину рулона:
        # оставляем её видимой, пока пользователь не выберет новый формат.
        values = formats + ((current,) if preserve and current and current not in formats else ())
        self.format_combo.configure(values=values)
        if current not in values:
            self.vars['format'].set('A4' if kind == 'sheet' else (formats[0] if formats else ''))

    def accept(self):
        try:
            obj = {k: v.get().strip() for k, v in self.vars.items()}
            if self.kind == 'devices':
                for field, aliases in (('type', DEVICE_TYPES), ('color', DEVICE_COLORS)):
                    reverse = {label: code for code, label in aliases.items()}
                    if obj[field] not in reverse:
                        raise ValueError(f'Выберите корректное значение поля «{field}»')
                    obj[field] = reverse[obj[field]]
                obj['default'] = self.default_var.get()
                modes = {}
                for line in self.speeds.get('1.0', 'end').splitlines():
                    if not line.strip(): continue
                    parts = [x.strip() for x in line.split(';')]
                    if len(parts) != 3: raise ValueError('Каждая скорость: режим; формат; скорость')
                    mode, fmt, speed = parts
                    if fmt in modes.setdefault(mode, {}): raise ValueError(f'Повторяется {mode}; {fmt}')
                    modes[mode][fmt] = number(speed, 'Скорость')
                obj['modes'] = modes
            else:
                reverse = {label: code for code, label in MATERIAL_TYPES.items()}
                if obj['type'] not in reverse:
                    raise ValueError('Выберите корректный тип материала')
                obj['type'] = reverse[obj['type']]
                obj['quantity'] = number(obj['quantity'], 'Количество', integer=obj['type'] == 'sheet')
                obj['price'] = number(obj['price'], 'Цена', zero=True)
                if obj['type'] == 'roll': obj['format'] = str(number(obj['format'], 'Ширина', integer=True))
            validate_config({'devices': [obj] if self.kind == 'devices' else [], 'materials': [obj] if self.kind == 'materials' else []})
            self.result = obj; self.destroy()
        except ValueError as e:
            messagebox.showerror('Ошибка', str(e), parent=self)


class PrintSettings(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=8)
        tree_frame = ttk.Frame(self); tree_frame.pack(fill='both', expand=True, pady=8)
        self.tree = ttk.Treeview(tree_frame, show='tree', selectmode='browse', height=12)
        scroll = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y'); self.tree.pack(side='left', fill='both', expand=True)
        self.tree.bind('<Double-Button-1>', self._edit_double_click)
        self.entries = {}
        ttk.Label(self, text='Для добавления выберите раздел или запись.').pack(anchor='w')
        buttons = ttk.Frame(self); buttons.pack(fill='x')
        for text, command in [('Добавить', self.add), ('Изменить', self.edit), ('Удалить', self.delete), ('Обновить', self.refresh)]:
            ttk.Button(buttons, text=text, command=command).pack(side='left', padx=2)
        self.refresh()

    def refresh(self):
        try:
            self.config_data = load_config()
            previous = self.tree.selection()
            previous = previous[0] if previous else None
            opened = {node: self.tree.item(node, 'open') for node in ('devices', 'materials')
                      if self.tree.exists(node)}
            self.tree.delete(*self.tree.get_children())
            self.entries = {}
            for kind, title in (('devices', 'Принтеры'), ('materials', 'Материалы')):
                self.tree.insert('', 'end', iid=kind, text=title, open=opened.get(kind, True))
                self.entries[kind] = (kind, None)
                for index, item in enumerate(self.config_data[kind]):
                    if kind == 'devices':
                        label = item.get('name', '') + (' (по умолчанию)' if item.get('default', False) else '')
                    elif item['type'] == 'sheet':
                        label = f"Бумага {item['format']}, {number(item['quantity'], 'Количество'):g}листов (цена: {number(item['price'], 'Цена', zero=True):.2f})"
                    else:
                        label = f"Рулон {item['format']}мм намотка {number(item['quantity'], 'Длина'):g}м (цена: {number(item['price'], 'Цена', zero=True):.2f})"
                    node = f'{kind}:{index}'
                    self.tree.insert(kind, 'end', iid=node, text=label)
                    self.entries[node] = (kind, index)
            if previous and self.tree.exists(previous):
                self.tree.selection_set(previous)
        except (ValueError, OSError, yaml.YAMLError) as e:
            self.config_data = None
            self.tree.delete(*self.tree.get_children())
            self.entries = {}
            messagebox.showerror('Настройки расчёта', str(e), parent=self)

    def save_item(self, kind, index=None):
        if self.config_data is None: return
        data = self.config_data[kind]
        dialog = ItemDialog(self, kind, data[index] if index is not None else None)
        self.wait_window(dialog)
        if dialog.result is None: return
        try:
            current = load_config()
            data = current[kind]
            if index is None: data.append(dialog.result)
            else: data[index] = dialog.result
            validate_config(current); save_config(current); self.refresh()
        except (ValueError, OSError, IndexError, yaml.YAMLError) as e:
            messagebox.showerror('Настройки расчёта', str(e), parent=self)

    def selected_entry(self):
        selected = self.tree.selection()
        return self.entries.get(selected[0]) if selected else None

    def add(self):
        entry = self.selected_entry()
        if entry is None:
            messagebox.showinfo('Добавление', 'Выберите раздел «Принтеры» или «Материалы».', parent=self)
            return
        self.save_item(entry[0])

    def _edit_double_click(self, event):
        node = self.tree.identify_row(event.y)
        entry = self.entries.get(node)
        if entry and entry[1] is not None:
            self.save_item(*entry)
            return 'break'

    def edit(self):
        entry = self.selected_entry()
        if entry and entry[1] is not None:
            self.save_item(*entry)

    def delete(self):
        entry = self.selected_entry()
        if not entry or entry[1] is None or self.config_data is None: return
        if not messagebox.askyesno('Удаление', 'Удалить выбранную запись?', parent=self): return
        try:
            kind, index = entry
            current = load_config(); del current[kind][index]
            save_config(current); self.refresh()
        except (ValueError, OSError, IndexError, yaml.YAMLError) as e:
            messagebox.showerror('Настройки расчёта', str(e), parent=self)
