"""Расчёт времени печати и проверка конфигурации, независимо от интерфейса."""
import math
import re
from collections import defaultdict

DEFAULT_PARAMETERS = dict(Nmax=200, F2=1, G=20, VA4=30, VA3=10, F3=1, t4=7, F4=1)


def number(value, label, *, zero=False, integer=False):
    try:
        x = float(str(value).replace(',', '.'))
        if not math.isfinite(x) or x < 0 or (not zero and x == 0) or (integer and not x.is_integer()):
            raise ValueError
        return int(x) if integer else x
    except (TypeError, ValueError):
        raise ValueError(f'{label}: необходимо корректное {"неотрицательное" if zero else "положительное"} {"целое " if integer else ""}число')


def validate_config(config):
    devices = config.get('devices', [])
    materials = config.get('materials', [])
    if not isinstance(devices, list) or not isinstance(materials, list):
        raise ValueError('Списки устройств и материалов имеют неверный формат')
    names, keys = set(), set()
    for device in devices:
        name = str(device.get('name', '')).strip()
        typ = device.get('type')
        if not isinstance(device.get('default', False), bool):
            raise ValueError(f'{name}: признак устройства по умолчанию должен быть логическим')
        if not name or name in names or typ not in ('laser', 'plotter'):
            raise ValueError('У устройств должны быть уникальные названия и корректный тип')
        names.add(name)
        modes = device.get('modes', {})
        if not isinstance(modes, dict) or not modes:
            raise ValueError(f'{name}: задайте хотя бы один режим')
        if typ == 'laser' and device.get('color') not in ('bw', 'color'):
            raise ValueError(f'{name}: укажите цветность')
        for mode, speeds in modes.items():
            if not str(mode).strip() or not isinstance(speeds, dict) or not speeds:
                raise ValueError(f'{name}: укажите режим и скорости')
            for fmt, speed in speeds.items():
                if typ == 'laser' and str(fmt) not in ('A5', 'A4', 'A3'):
                    raise ValueError(f'{name}: допустимы только A5, A4 и A3')
                if typ == 'plotter':
                    number(fmt, 'Ширина рулона')
                number(speed, f'{name}, {mode}, {fmt}')
    for material in materials:
        typ, fmt = material.get('type'), str(material.get('format', '')).strip()
        if typ not in ('sheet', 'roll') or not fmt:
            raise ValueError('Неверный тип или формат материала')
        if typ == 'sheet' and fmt not in ('A4', 'A3'):
            raise ValueError('Для листового материала допустимы только A4 и A3')
        if typ == 'roll':
            fmt = str(number(fmt, 'Ширина рулона', integer=True))
        if (typ, fmt) in keys:
            raise ValueError(f'Материал {fmt} уже существует')
        keys.add((typ, fmt))
        number(material.get('quantity'), f'{fmt}: количество в пачке / длина рулона', integer=typ == 'sheet')
        number(material.get('price'), f'{fmt}: цена', zero=True)
    return config


def parameters(values):
    p = {}
    for key in DEFAULT_PARAMETERS:
        p[key] = number(values.get(key), key, zero=key in ('G', 't4'), integer=key in ('Nmax', 'F2', 'F3', 'F4'))
    return p


def classify(row, analyzer):
    name = str(row['Стандартный формат']).upper()
    if name in ('A5', 'A4', 'A3'):
        return 'laser', name
    roll = analyzer.classify_by_roll_format(float(row['Ширина (мм)']), float(row['Высота (мм)']), name)
    if roll == 'Отдельный лист':
        raise ValueError(f'Формат {name} не A5/A4/A3 и не распределён на рулон; для расчёта он не поддерживается')
    match = re.search(r'\d+', roll)
    if not match:
        raise ValueError(f'Не определён рулон для {name}')
    return 'plotter', match.group()


def calculate(pages, devices, materials, copies, assignments, values):
    p = parameters(values)
    validate_config(dict(devices=devices, materials=materials))
    if not pages:
        raise ValueError('Сначала проанализируйте PDF')
    devs = {d['name']: d for d in devices}
    mats = {(m['type'], str(m['format'])): m for m in materials}
    times, usage, thickness, sheet_counts = defaultdict(float), defaultdict(float), defaultdict(float), defaultdict(int)
    for page in pages:
        file, typ, fmt, color = page['file'], page['type'], page['format'], page['color']
        count = number(copies.get(file, 1), f'{file}: экземпляры', integer=True)
        chosen = assignments.get(page['key'])
        if not chosen or chosen[0] not in devs:
            raise ValueError(f'{file}: не выбран принтер для {fmt}, {color}')
        device = devs[chosen[0]]
        speeds = device.get('modes', {}).get(chosen[1], {})
        speed = speeds.get(fmt)
        if device['type'] != typ or speed is None or (typ == 'laser' and color == 'Цветная' and device['color'] != 'color'):
            raise ValueError(f'{file}: устройство несовместимо с {fmt}, {color}')
        speed = number(speed, 'Скорость')
        if typ == 'laser':
            times[device['name']] += count / speed
            # A5 печатается на листах A4: отдельного материала A5 нет.
            usage[('sheet', 'A4' if fmt == 'A5' else fmt)] += count
            sheet_counts[fmt] += count
        else:
            times[device['name']] += page['length'] * count / speed
            usage[('roll', fmt)] += page['length'] * count / 1000
        n1 = math.ceil(page['area_width'] * page['area_height'] / (210 * 297))
        thickness[file] += n1 * (n1 * (1 - 46 / 47) + 46 / 47)
    books = sum(math.ceil(v / p['Nmax']) * int(copies.get(f, 1)) for f, v in thickness.items())
    rows, cost = [], 0
    for key, used in sorted(usage.items()):
        if key not in mats:
            raise ValueError(f'Не задан материал: {key[1]} ({"пачка" if key[0] == "sheet" else "рулон"})')
        mat = mats[key]
        qty = math.ceil(used / number(mat['quantity'], 'Количество материала'))
        price = number(mat['price'], 'Цена', zero=True)
        cost += qty * price
        rows.append(dict(type=key[0], format=key[1], used=used, quantity=qty, price=price, total=qty * price, pack=mat['quantity']))
    t1 = math.ceil(max(times.values(), default=0))
    t2 = math.ceil(sum(times.values()) * p['G'] / 100 / p['F2'])
    t3 = math.ceil(((sheet_counts['A4'] + sheet_counts['A5'])/p['VA4'] + sheet_counts['A3']/p['VA3']) / p['F3'])
    t4 = math.ceil(books * p['t4'] / p['F4'])
    total = t1 + t2 + t3 + t4
    return dict(times=dict(times), materials=rows, cost=cost, books=books, sheet_counts=dict(sheet_counts), t1=t1, t2=t2, t3=t3, t4=t4, total=total, days=math.ceil(total / 480), parameters=p)
