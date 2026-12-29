"""Вкладка приблизительной оценки печати."""
import math
import re
from collections import defaultdict
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import yaml
from modules.print_calculation import DEFAULT_PARAMETERS, calculate, classify, number, parameters
from modules.print_settings import load_config, save_config, remembered_directory, remember_directory
from modules.print_report_pdf import write_pdf


class PrintCalculationTab:
    def __init__(self, parent, analyzer, icons):
        self.analyzer = analyzer
        self.icons = icons
        self.frame = ttk.Frame(parent, padding=6)
        self.pages, self.assignments, self.copies, self.nodes = [], {}, {}, {}
        self.manual_assignments = set()
        self.config = {'devices': [], 'materials': [], 'parameters': {}}
        self.result = None
        self._apply_after_id = None
        self._updating_selection = False
        self._assignment_error = None
        self.report_text = ''
        self._parameter_after_id = None
        self._selection_anchor = None
        self._build()
        self.reload()

    def _build(self):
        main = ttk.Panedwindow(self.frame, orient='vertical'); main.pack(fill='both', expand=True)
        upper = ttk.Frame(main); main.add(upper, weight=3)
        lower = ttk.Frame(main); main.add(lower, weight=2)
        treeframe = ttk.Frame(upper); treeframe.pack(side='left', fill='both', expand=True)
        tree_buttons = ttk.Frame(treeframe); tree_buttons.pack(fill='x', pady=(0, 4))
        ttk.Button(tree_buttons, text='Развернуть', command=lambda: self.set_tree_open(True)).pack(side='left')
        ttk.Button(tree_buttons, text='Свернуть', command=lambda: self.set_tree_open(False)).pack(side='left', padx=(4, 0))
        tree_container = ttk.Frame(treeframe); tree_container.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(tree_container, columns=('count', 'printer', 'copies'), show='tree headings', height=8, selectmode='extended')
        self.tree.heading('#0', text='Файл / материал / формат'); self.tree.column('#0', width=250)
        for col, title, width in [('count', 'Страниц', 75), ('printer', 'Устройство - режим', 200), ('copies', 'Экземпляры', 90)]:
            self.tree.heading(col, text=title); self.tree.column(col, width=width, anchor='center')
        self.tree.tag_configure('stripe_even', background='#ffffff')
        self.tree.tag_configure('stripe_odd', background='#f0f4f8')
        sb = ttk.Scrollbar(tree_container, orient='vertical', command=self.tree.yview); self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side='left', fill='both', expand=True); sb.pack(side='left', fill='y')
        self.tree.bind('<<TreeviewSelect>>', self.on_select)
        self.tree.bind('<Button-1>', self._remember_selection_anchor, add='+')
        self.tree.bind('<Shift-Button-1>', self._select_visible_range)
        self.tree.bind('<Control-Shift-Button-1>', self._select_visible_range)
        self.tree.bind('<Shift-Up>', self._select_visible_keyboard_range)
        self.tree.bind('<Shift-Down>', self._select_visible_keyboard_range)
        self.tree.bind('<Control-Shift-Up>', self._select_visible_keyboard_range)
        self.tree.bind('<Control-Shift-Down>', self._select_visible_keyboard_range)
        self.tree.bind('<<TreeviewOpen>>', self._schedule_stripes)
        self.tree.bind('<<TreeviewClose>>', self._schedule_stripes)
        
        panel = ttk.LabelFrame(upper, text='Настройка выбранной строки', padding=8)
        panel.pack(side='left', fill='y', padx=(8, 0))
        
        self.selected_label = ttk.Label(panel, text='Выберите строку или', wraplength=230)
        self.selected_label.pack(anchor='w')
        ttk.Label(panel, text='Несколько строк: Ctrl или Shift', wraplength=230).pack(anchor='w')
        ttk.Label(panel, text='Принтер:', wraplength=230).pack(anchor='w')
        self.choice = ttk.Combobox(panel, state='readonly', width=31); self.choice.pack(fill='x', pady=5)

        copy_frame = ttk.Frame(panel); copy_frame.pack(fill='x', pady=(0, 0))

        self.copy_var = tk.StringVar(value='1')
        self.copy_entry = ttk.Entry(copy_frame, textvariable=self.copy_var, width=6) 
        self.copy_entry.pack(pady=5, side='left', padx=(0, 4))
        ttk.Label(copy_frame, text='экземпляров').pack(anchor='w', side='left')        

        self.choice.bind('<<ComboboxSelected>>', self._schedule_apply)
        self.copy_var.trace_add('write', self._schedule_apply)
        
        # ttk.Label(panel, text='Применяется автоматически через 1 сек.', wraplength=230).pack(anchor='w')
        
        ttk.Button(panel, text='Обновить настройки', image=self.icons['refresh16'],
                   compound='left', command=self.reload).pack(fill='x', pady=5)

        # self.warning = ttk.Label(panel, text='Оценка приблизительная. Не является коммерческим документом.', wraplength=220); self.warning.pack(anchor='w', pady=10)
        
        buttons = ttk.Frame(lower); buttons.pack(fill='x', pady=3)
        ttk.Button(buttons, text='Рассчитать', image=self.icons['calculating'],
                   compound='left', command=self.update_report).pack(side='left')
        ttk.Button(buttons, text='Отчёт TXT', image=self.icons['text-file'],
                   compound='left', command=lambda: self.export('txt')).pack(side='left', padx=4)
        ttk.Button(buttons, text='Отчёт PDF', image=self.icons['pdf_file'],
                   compound='left', command=lambda: self.export('pdf')).pack(side='left')
        self.status_var = tk.StringVar(value='Сначала выполните анализ PDF')
        ttk.Label(buttons, textvariable=self.status_var).pack(side='left', padx=12)
        self.param_vars = {key: tk.StringVar(value=str(value)) for key, value in DEFAULT_PARAMETERS.items()}
        notebook = ttk.Notebook(lower); notebook.pack(fill='both', expand=True)
        self.result_tabs = {}
        for key, title in [('print','Печать'), ('trim','Подрезка и сортировка'),
                           ('sort','Проверка и сортировка'), ('bind','Сшивка'),
                           ('total','ИТОГО'), ('materials','Материалы')]:
            frame = ttk.Frame(notebook, padding=6); notebook.add(frame, text=title)
            self.result_tabs[key] = frame
        notebook.select(self.result_tabs['total'])
        self.result_titles = {}
        self.tables = {}
        def title(key):
            var = self.result_titles[key] = tk.StringVar(value='—')
            ttk.Label(self.result_tabs[key], textvariable=var, font=('TkDefaultFont', 10, 'bold')).pack(anchor='w')
        def fields(key, specs):
            frame = ttk.Frame(self.result_tabs[key]); frame.pack(fill='x', pady=4)
            for param, label in specs:
                ttk.Label(frame, text=label).pack(side='left', padx=(0,3))
                entry = ttk.Entry(frame, textvariable=self.param_vars[param], width=7)
                entry.pack(side='left', padx=(0,12))
                entry.bind('<FocusOut>', self.update_report)
                entry.bind('<Return>', self.update_report)
        def table(key, columns):
            frame = ttk.Frame(self.result_tabs[key]); frame.pack(fill='both', expand=True, pady=4)
            tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show='headings', height=4)
            for name, label, width in columns:
                tree.heading(name, text=label); tree.column(name, width=width, minwidth=55, anchor='center')
            bar = ttk.Scrollbar(frame, orient='vertical', command=tree.yview); tree.configure(yscrollcommand=bar.set)
            bar.pack(side='right', fill='y'); tree.pack(fill='both', expand=True)
            self.tables[key] = tree
        title('print')
        table('print', [('n','№',40),('name','Печатающее устройство',250),('time','Время, мин',100)])
        title('trim'); fields('trim', [('F2','Число работников:'),('G','Процент времени от печати, %:')])
        title('sort'); fields('sort', [('VA4','A4/A5, л/мин:'),('VA3','A3, л/мин:'),('F3','Число работников:')])
        table('sort', [('format','Формат',90),('speed','л/мин',100),('count','Количество',100),('time','Время, мин*',110)])
        ttk.Label(self.result_tabs['sort'], text='* До деления между работниками. A5: бумага A4, скорость A4.').pack(anchor='w')
        title('bind'); fields('bind', [('Nmax','Листов в книге:'),('t4','Минут на книгу:'),('F4','Число работников:')])
        table('bind', [('count','Количество книг',140),('time','Время, мин',140)])
        title('total')
        table('total', [('t1','Печать',70),('t2','Подрезка',80),('t3','Проверка',80),('t4','Сшивка',70),('min','Всего, мин',90),('hour','Часы',70),('days','Дни',60)])
        title('materials')
        table('materials', [('n','№',40),('name','Материал',210),('qty','Кол-во',75),('price','Цена',90),('sum','Сумма',95)])
        for var in self.param_vars.values():
            var.trace_add('write', self._schedule_parameter_update)

    def _schedule_parameter_update(self, *args):
        if self._parameter_after_id is not None:
            self.frame.after_cancel(self._parameter_after_id)
        self.result = None
        self.show_text('Ожидание пересчёта параметров…')
        self._parameter_after_id = self.frame.after(1000, self._run_parameter_update)

    def _run_parameter_update(self):
        self._parameter_after_id = None
        self.update_report()

    def reload(self):
        try:
            self.config = load_config()
            for key, var in self.param_vars.items():
                var.set(str(self.config.get('parameters', {}).get(key, DEFAULT_PARAMETERS[key])))
            self.apply_defaults()
            self.update_tree_values()
            self.on_select(); self.update_report()
        except (OSError, ValueError, yaml.YAMLError) as e:
            self.config = {'devices': [], 'materials': [], 'parameters': {}}
            self.result = None; self.show_text(f'Ошибка настроек расчёта: {e}')

    def update_data(self, df, preserve=False):
        self._cancel_scheduled_apply()
        self._assignment_error = None
        old_assignments = self.assignments if preserve else {}
        old_manual = self.manual_assignments if preserve else set()
        old_copies = self.copies if preserve else {}
        self.pages, self.assignments, self.copies = [], {}, {}
        self.manual_assignments = set()
        try:
            if df is not None and not df.empty:
                for _, row in df.iterrows():
                    typ, fmt = classify(row, self.analyzer)
                    file, color, name = str(row['Файл']), str(row['Цветность']), str(row['Стандартный формат'])
                    w, h = float(row['Ширина (мм)']), float(row['Высота (мм)'])
                    if typ == 'plotter' and min(w, h) > int(fmt) + self.analyzer.tolerance:
                        raise ValueError(f'{file}: страница {row["Страница"]} не помещается на рулон {fmt} мм')
                    if not name.lower().startswith('custom'):
                        dims = re.findall(r'\d+(?:[.,]\d+)?', str(row['Размер стандарта']))
                        if len(dims) >= 2: w_area, h_area = (float(x.replace(',', '.')) for x in dims[:2])
                        else: raise ValueError(f'{file}: не определены стандартные размеры {name}')
                    else: w_area, h_area = w, h
                    key = (file, typ, fmt, name, color) if typ == 'plotter' else (file, typ, fmt, color)
                    self.pages.append(dict(file=file, type=typ, format=fmt, name=name, color=color, key=key, length=max(w,h), area_width=w_area, area_height=h_area))
                    self.copies[file] = old_copies.get(file, 1)
                    if key in old_manual and key in old_assignments:
                        self.assignments[key] = old_assignments[key]
                        self.manual_assignments.add(key)
            self.apply_defaults()
            self.populate(); self.update_report()
        except (ValueError, KeyError, TypeError) as e:
            self.pages = []; self.populate(); self.result = None
            self.show_text(f'Невозможно подготовить расчёт: {e}')

    def populate(self):
        self._selection_anchor = None
        self.tree.delete(*self.tree.get_children()); self.nodes = {}
        files = sorted({p['file'] for p in self.pages})
        for f in files:
            fp = [p for p in self.pages if p['file'] == f]
            root = self.tree.insert('', 'end', text=f, image=self.icons['pdf_file16'], values=(len(fp), '', self.copies[f]), open=True)
            self.nodes[root] = ('file', f, [p['key'] for p in fp])
            groups = defaultdict(list)
            for p in fp: groups[(p['type'], p['format'])].append(p)
            laser = None
            if any(k[0] == 'laser' for k in groups):
                lp = [p for p in fp if p['type'] == 'laser']
                laser = self.tree.insert(root, 'end', text='Лазерная печать', image=self.icons['laser16'], values=(len(lp), '', ''), open=True)
                self.nodes[laser] = ('group', None, [p['key'] for p in lp])
            for (typ, fmt), group in sorted(groups.items()):
                parent = laser if typ == 'laser' else root
                name = fmt if typ == 'laser' else f'Рулон {fmt} мм'
                icon = self.icons['sheet16' if typ == 'laser' else 'roll16']
                node = self.tree.insert(parent, 'end', text=name, image=icon, values=(len(group), '', ''), open=True)
                self.nodes[node] = ('group', None, [p['key'] for p in group])
                subgroups = defaultdict(list)
                for p in group: subgroups[(p['color'],) if typ == 'laser' else (p['name'], p['color'])].append(p)
                for key, sub in sorted(subgroups.items()):
                    icon = self.icons['color16' if sub[0]['color'] == 'Цветная' else 'bw16']
                    child = self.tree.insert(node, 'end', text=' / '.join(key), image=icon, values=(len(sub), '', ''))
                    self.nodes[child] = ('group', None, [p['key'] for p in sub])
        self.update_tree_values()
        self.update_stripes()

    def _schedule_stripes(self, event=None):
        # У Tk событие раскрытия приходит до изменения состояния узла.
        self.tree.after_idle(self.update_stripes)

    def set_tree_open(self, opened):
        pending = list(self.tree.get_children(''))
        while pending:
            node = pending.pop()
            pending.extend(self.tree.get_children(node))
            self.tree.item(node, open=opened)
        self.update_stripes()

    def update_stripes(self):
        """Чередует фон по порядку видимых строк, сохраняя остальные теги."""
        pending = list(reversed(self.tree.get_children('')))
        index = 0
        while pending:
            node = pending.pop()
            tags = [tag for tag in self.tree.item(node, 'tags')
                    if tag not in ('stripe_even', 'stripe_odd')]
            tags.append('stripe_odd' if index % 2 else 'stripe_even')
            self.tree.item(node, tags=tags)
            index += 1
            if self.tree.item(node, 'open'):
                pending.extend(reversed(self.tree.get_children(node)))

    def _visible_tree_items(self):
        """Строки раскрытых веток, включая находящиеся за областью прокрутки."""
        pending = list(reversed(self.tree.get_children('')))
        while pending:
            node = pending.pop()
            yield node
            if self.tree.item(node, 'open'):
                pending.extend(reversed(self.tree.get_children(node)))

    def _remember_selection_anchor(self, event):
        if event.state & 0x0001:  # Shift
            return
        if self.tree.identify('element', event.x, event.y) == 'Treeitem.indicator':
            return
        node = self.tree.identify_row(event.y)
        if node:
            self._selection_anchor = node

    def _set_visible_range(self, target, additive=False):
        visible = list(self._visible_tree_items())
        if target not in visible:
            return
        anchor = self._selection_anchor
        if anchor not in visible:
            anchor = self.tree.focus()
        if anchor not in visible:
            anchor = target
        self._selection_anchor = anchor
        start, end = sorted((visible.index(anchor), visible.index(target)))
        selected = visible[start:end + 1]
        if additive:
            previous = set(self.tree.selection())
            selected = [node for node in visible if node in previous or node in selected]
        self.tree.selection_set(selected)
        self.tree.focus(target)
        self.tree.see(target)

    def _select_visible_range(self, event):
        if self.tree.identify('region', event.x, event.y) not in ('tree', 'cell'):
            return
        if self.tree.identify('element', event.x, event.y) == 'Treeitem.indicator':
            return
        target = self.tree.identify_row(event.y)
        if not target:
            return
        self._set_visible_range(target, additive=bool(event.state & 0x0004))
        return 'break'

    def _select_visible_keyboard_range(self, event):
        visible = list(self._visible_tree_items())
        if not visible:
            return 'break'
        focus = self.tree.focus()
        index = visible.index(focus) if focus in visible else 0
        index = max(0, min(len(visible) - 1, index + (-1 if event.keysym == 'Up' else 1)))
        self._set_visible_range(visible[index], additive=bool(event.state & 0x0004))
        return 'break'

    def update_tree_values(self):
        for node, (typ, name, keys) in self.nodes.items():
            current = [self.assignments.get(k) for k in set(keys)]
            assigned = set(x for x in current if x)
            label = '' if not assigned else ('Разные' if len(assigned) > 1 or any(x is None for x in current) else ' — '.join(next(iter(assigned))))
            self.tree.set(node, 'printer', label if typ != 'file' else '')
            if typ == 'file': self.tree.set(node, 'copies', self.copies[name])

    def compatible(self, keys):
        key_set = set(keys)
        relevant = [p for p in self.pages if p['key'] in key_set]
        choices = []
        for d in self.config.get('devices', []):
            for mode, speeds in d['modes'].items():
                if relevant and all(d['type'] == p['type'] and p['format'] in speeds and (p['type'] != 'laser' or p['color'] != 'Цветная' or d['color'] == 'color') for p in relevant):
                    choices.append((d['name'], mode))
        return choices

    def apply_defaults(self):
        """Назначает первое подходящее устройство по умолчанию без замены ручного выбора."""
        for key in set(self.assignments) - self.manual_assignments:
            del self.assignments[key]
        keys = {page['key'] for page in self.pages}
        self.manual_assignments.intersection_update(keys)
        for key in keys - self.manual_assignments:
            choices = set(self.compatible([key]))
            for device in self.config.get('devices', []):
                if not device.get('default', False):
                    continue
                choice = next(((device['name'], mode) for mode in device['modes']
                               if (device['name'], mode) in choices), None)
                if choice is not None:
                    self.assignments[key] = choice
                    break

    def _cancel_scheduled_apply(self):
        if self._apply_after_id is not None:
            self.frame.after_cancel(self._apply_after_id)
            self._apply_after_id = None

    def _schedule_apply(self, *args):
        if self._updating_selection:
            return
        self._cancel_scheduled_apply()
        selected = tuple(self.tree.selection())
        if not selected:
            return
        self._assignment_error = 'Ожидание применения параметров…'
        self.result = None
        self.show_text(self._assignment_error)
        self._apply_after_id = self.frame.after(1000, lambda: self._apply_scheduled(selected))

    def _apply_scheduled(self, selected):
        self._apply_after_id = None
        if tuple(self.tree.selection()) == selected:
            self.apply(interactive=False)

    def on_select(self, event=None):
        was_pending = self._apply_after_id is not None or self._assignment_error is not None
        self._cancel_scheduled_apply()
        self._assignment_error = None
        self._updating_selection = True
        try:
            self._show_selection()
        finally:
            self._updating_selection = False
        if was_pending:
            self.update_report()

    def _show_selection(self):
        selected = [node for node in self.tree.selection() if node in self.nodes]
        self.choice_values = []
        self.choice.set('')
        self.choice['values'] = []
        self.choice.configure(state='disabled')
        self.copy_entry.configure(state='disabled')
        self.copy_var.set('')
        if not selected:
            self.selected_label.config(text='Выберите строку')
            return
        entries = [self.nodes[node] for node in selected]
        files = [entry for entry in entries if entry[0] == 'file']
        if files and len(files) != len(entries):
            self.selected_label.config(text='Выберите только файлы или только форматы')
            return
        self.selected_label.config(text=self.tree.item(selected[0], 'text') if len(selected) == 1
                                   else f'Выбрано строк: {len(selected)}')
        if files:
            counts = {self.copies[name] for _, name, _ in files}
            self.copy_var.set(str(next(iter(counts))) if len(counts) == 1 else '')
            self.copy_entry.configure(state='normal')
            return
        keys = {key for _, _, node_keys in entries for key in node_keys}
        self.choice_values = self.compatible(keys)
        self.choice['values'] = [f'{d} — {m}' for d, m in self.choice_values]
        assigned = {self.assignments.get(key) for key in keys}
        if len(assigned) == 1:
            value = next(iter(assigned))
            if value in self.choice_values:
                self.choice.current(self.choice_values.index(value))
        self.choice.configure(state='readonly')

    def apply(self, interactive=True):
        selected = [node for node in self.tree.selection() if node in self.nodes]
        if not selected: return
        entries = [self.nodes[node] for node in selected]
        files = [entry for entry in entries if entry[0] == 'file']
        try:
            if files and len(files) != len(entries):
                raise ValueError('Выберите только файлы или только форматы')
            if files:
                count = number(self.copy_var.get(), 'Количество экземпляров', integer=True)
                for _, name, _ in files:
                    self.copies[name] = count
            else:
                index = self.choice.current()
                keys = {key for _, _, node_keys in entries for key in node_keys}
                if index < 0 or index >= len(self.choice_values):
                    raise ValueError('Выберите совместимое устройство и режим')
                choice = self.choice_values[index]
                if choice not in self.compatible(keys):
                    raise ValueError('Устройство несовместимо с выбранными строками')
                for key in keys:
                    self.assignments[key] = choice
                    self.manual_assignments.add(key)
            self._assignment_error = None
            self.update_tree_values(); self.update_report()
        except ValueError as e:
            if interactive:
                messagebox.showerror('Расчёт', str(e), parent=self.frame)
            else:
                self._assignment_error = str(e)
                self.result = None
                self.show_text(f'Расчёт не выполнен: {e}')

    def show_text(self, text):
        self.report_text = text
        if self.result is None:
            self.status_var.set(text.replace('\n', ' '))
            for title in self.result_titles.values():
                title.set('—')
            for table in self.tables.values():
                table.delete(*table.get_children())

    def display_result(self, r):
        p = r['parameters']
        self.status_var.set('Расчёт выполнен')
        for key, value in [('print',r['t1']), ('trim',r['t2']), ('sort',r['t3']),
                           ('bind',r['t4']), ('total',r['total'])]:
            self.result_titles[key].set(f'Время: {value} мин')
        self.result_titles['materials'].set(f"Итого: {r['cost']:.2f}")
        for table in self.tables.values():
            table.delete(*table.get_children())
        for i, (name, time) in enumerate(sorted(r['times'].items()), 1):
            self.tables['print'].insert('', 'end', values=(i, name, f'{time:.2f}'))
        for fmt in ('A5', 'A4', 'A3'):
            speed = p['VA4' if fmt != 'A3' else 'VA3']
            count = r['sheet_counts'].get(fmt, 0)
            self.tables['sort'].insert('', 'end', values=(fmt, f'{speed:g}', count, f'{count/speed:.2f}'))
        self.tables['bind'].insert('', 'end', values=(r['books'], r['t4']))
        self.tables['total'].insert('', 'end', values=(r['t1'],r['t2'],r['t3'],r['t4'],r['total'],f"{r['total']/60:.2f}",r['days']))
        for i, material in enumerate(r['materials'], 1):
            name = (f"{'Пачка' if material['type'] == 'sheet' else 'Рулон'} "
                    f"{material['format']}, {material['pack']} "
                    f"{'л.' if material['type'] == 'sheet' else 'м'}")
            self.tables['materials'].insert('', 'end', values=(i, name, material['quantity'],
                                                   f"{material['price']:.2f}", f"{material['total']:.2f}"))
        self.tables['materials'].insert('', 'end', values=('', 'ИТОГО', '', '', f"{r['cost']:.2f}"))

    def update_report(self, event=None):
        self.result = None
        if self._assignment_error is not None:
            self.show_text(self._assignment_error)
            return
        try:
            vals = parameters({k: v.get() for k, v in self.param_vars.items()})
            # Preserve equipment edits made in the settings dialog.
            current = load_config(); current['parameters'] = vals
            if current != self.config:
                save_config(current)
            self.config = current
            r = calculate(self.pages, current['devices'], current['materials'], self.copies, self.assignments, vals)
            self.result = r
            self.display_result(r)
            lines = ['РАСЧЁТ ВРЕМЕНИ ПЕЧАТИ', 'Приблизительная оценка; не является коммерческим документом.', '', 'Исходные файлы:']
            lines += [f'   {name}: {count} экз.' for name, count in sorted(self.copies.items())]
            lines += ['', f"1. Печать: {r['t1']} мин", '   Устройство                         Время, мин']
            lines += [f'   {name}: {minutes:.2f} мин' for name, minutes in sorted(r['times'].items())]
            lines += ['', f"2. Подрезка и сортировка: {r['t2']} мин (работников: {vals['F2']}, {vals['G']:g}%)", f"3. Проверка и сортировка A5/A4/A3: {r['t3']} мин (работников: {vals['F3']})"]
            lines += [f"   {fmt}: {r['sheet_counts'].get(fmt,0)} листов, {vals['VA4' if fmt == 'A5' else 'V'+fmt]:g} л/мин" for fmt in ('A5', 'A4', 'A3')]
            if r['sheet_counts'].get('A5', 0):
                lines.append('   A5: расходуется бумага A4, скорость сортировки как для A4.')
            lines += [f"4. Сшивка: {r['t4']} мин; книг: {r['books']}, минут на книгу: {vals['t4']:g}, работников: {vals['F4']}", f"   Максимум листов в книге: {vals['Nmax']}", f"5. ИТОГО: {r['total']} мин; {r['total']/60:.2f} ч; {r['days']} рабочих дней", '', '6. Материалы:']
            for m in r['materials']:
                unit = 'пачка' if m['type'] == 'sheet' else 'рулон'
                lines.append(f"   {unit} {m['format']}: расход {m['used']:.2f}, упаковка {m['pack']}, кол-во {m['quantity']}, цена {m['price']:.2f}, сумма {m['total']:.2f}")
            lines.append(f"Итого материалов: {r['cost']:.2f}")
            self.show_text('\n'.join(lines))
        except (ValueError, OSError, yaml.YAMLError) as e:
            self.show_text(f'Расчёт не выполнен: {e}')

    def export(self, kind):
        self.update_report()
        if self.result is None:
            messagebox.showwarning('Отчёт', 'Расчёт не выполнен. Проверьте параметры и назначения.', parent=self.frame); return
        options = dict(parent=self.frame, defaultextension='.'+kind,
                       filetypes=[(kind.upper(), '*.'+kind)],
                       initialfile=f"Расчет времени печати_{date.today():%d.%m.%Y}.{kind}")
        try:
            saved_dir = remembered_directory('report_directory')
        except (OSError, ValueError, yaml.YAMLError) as e:
            messagebox.showerror('Отчёт', f'Не удалось прочитать настройки папки:\n{e}', parent=self.frame)
            return
        if saved_dir:
            options['initialdir'] = saved_dir
        path = filedialog.asksaveasfilename(**options)
        if not path: return
        try:
            if kind == 'txt': Path(path).write_text(self.report_text, encoding='utf-8')
            else: write_pdf(path, self.result, self.copies)
        except (OSError, ValueError, RuntimeError) as e:
            messagebox.showerror('Отчёт', str(e), parent=self.frame)
            return
        try:
            self.config = remember_directory('report_directory', Path(path).resolve().parent)
        except (OSError, ValueError, yaml.YAMLError) as e:
            messagebox.showwarning('Отчёт', f'Отчёт сохранён, но не удалось запомнить папку:\n{e}', parent=self.frame)
