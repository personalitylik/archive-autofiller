from datetime import datetime
import os
import xlrd
import xlwt
from xlutils.copy import copy as xl_copy
import ast

# ===================== ФУНКЦИИ =====================

roman = {'I':1,'II':2,'III':3,'IV':4,'V':5,'VI':6,'VII':7,'VIII':8,'IX':9,'X':10,'XI':11,'XII':12}

def normalize_roman_to_arabic(text):
    if not text:
        return text
    replacements = [
        ('/XII.', '/12.'), ('/XI.', '/11.'), ('/X.', '/10.'),
        ('/IX.', '/9.'),   ('/VIII.', '/8.'),('/VII.', '/7.'),
        ('/VI.', '/6.'),   ('/V.', '/5.'),   ('/IV.', '/4.'),
        ('/III.', '/3.'),  ('/II.', '/2.'),  ('/I.', '/1.'),
    ]
    for old, new in replacements:
        text = text.replace(old, new)
    return text

def parse_date(s):
    if not s or s.strip() == '':
        return None
    s = s.strip().replace(' ', '')
    try:
        parts = s.split('/')
        if len(parts) != 2:
            return None
        day = int(parts[0])
        rest = parts[1]
        dot = rest.find('.')
        if dot == -1:
            return None
        mon_str = rest[:dot]
        yr_str  = rest[dot+1:]
        try:
            mon = int(mon_str)
        except:
            mon = roman.get(mon_str.upper())
        if mon is None or not (1 <= mon <= 12):
            return None
        yr = int(yr_str)
        if yr < 100:
            yr = 1900 + yr
        return datetime(yr, mon, day)
    except:
        return None

def normalize_inv(inventory):
    normalized = []
    for rec in inventory:
        if not isinstance(rec, (tuple, list)) or len(rec) != 5:
            print(f"⚠️ Пропущена запись: {rec}")
            continue
        num, name, d_start, d_end, sheets = rec
        d_start = normalize_roman_to_arabic(d_start)
        d_end   = normalize_roman_to_arabic(d_end)
        normalized.append((num, name, d_start, d_end, sheets))
    return normalized

def format_name(name):
    """АВДЕЕВ К.Е. -> Авдеев К.Е."""
    result = []
    for word in name.split():
        formatted = ''
        make_upper = True
        for char in word:
            if make_upper and char.isalpha():
                formatted += char.upper()
                make_upper = False
            elif char == '.':
                formatted += char
                make_upper = True
            else:
                formatted += char.lower()
        result.append(formatted)
    return ' '.join(result)

def load_inv_from_txt(filename):
    for enc in ('utf-8-sig', 'utf-8', 'cp1251', 'latin-1'):
        try:
            with open(filename, 'r', encoding=enc) as f:
                lines = f.readlines()
            data = []
            for line in lines:
                line = line.strip()
                line = line.rstrip(',')  # <-- вот сюда
                if not line:
                    continue
                try:
                    rec = ast.literal_eval(line)
                    if isinstance(rec, (tuple, list)) and len(rec) == 5:
                        data.append(rec)
                    else:
                        print(f"⚠️ {line[:60]}")
                except Exception as e:
                    print(f"❌ {line[:60]} => {e}")
            if data:
                print(f"📄 Загружено {len(data)} записей из {filename} (кодировка: {enc})")
                return data
        except Exception as e:
            continue
    print(f"❌ Не удалось прочитать {filename}")
    return []

# ===================== ЗАГРУЗКА ДАННЫХ =====================

inventories = []
for i in range(1, 21):
    filename = f'info{i}.txt'
    if os.path.exists(filename):
        inventories.append(normalize_inv(load_inv_from_txt(filename)))

print(f"📂 Найдено файлов: {len(inventories)}")

# ===================== ЗАГРУЗКА ШАБЛОНА =====================

template = 'shablon.xls'

if not os.path.exists(template):
    print(f"❌ Файл '{template}' не найден в {os.path.abspath('.')}")
    exit(1)

print(f"📂 Используем файл: {template}")

wb_read  = xlrd.open_workbook(template, formatting_info=True)
ws_read  = wb_read.sheets()[0]
wb_write = xl_copy(wb_read)
ws_write = wb_write.get_sheet(0)

# ===================== НАСТРОЙКА КОЛОНОК =====================

column_mapping = {
    'номер':      0,   # A
    'литера':     1,   # B
    'листы':      4,   # E
    'заголовок':  5,   # F
    'дата_нач':   11,  # L
    'дата_конц':  12,  # M
    'дата':       13,  # N
    'примечание': 14,  # O
}

# ===================== ЗАПИСЬ =====================

row = ws_read.nrows - 1

def write_records(inventory):
    global row
    for rec in inventory:
        num, name, d_start, d_end, sheets = rec
        dt_start = parse_date(d_start)
        dt_end   = parse_date(d_end)

        ws_write.write(row, column_mapping['номер'],     row - ws_read.nrows + 2)
        ws_write.write(row, column_mapping['литера'],    '')
        ws_write.write(row, column_mapping['листы'],     sheets)
        ws_write.write(row, column_mapping['заголовок'], f"{format_name(name)} (Личное дело)")

        if dt_start:
            ws_write.write(row, column_mapping['дата_нач'], dt_start.year)
        if dt_end:
            ws_write.write(row, column_mapping['дата_конц'], dt_end.year)

        if dt_start and dt_end:
            ws_write.write(row, column_mapping['дата'],
                f"{dt_start.day:02d}.{dt_start.month:02d}.{dt_start.year}"
                f"-{dt_end.day:02d}.{dt_end.month:02d}.{dt_end.year}")
        elif dt_start:
            ws_write.write(row, column_mapping['дата'],
                f"{dt_start.day:02d}.{dt_start.month:02d}.{dt_start.year}")

        ws_write.write(row, column_mapping['примечание'], '')
        row += 1

for inv in inventories:
    write_records(inv)

# ===================== СОХРАНЕНИЕ =====================

wb_write.save(template)
print(f"✅ Сохранено в {template}, строк записано: {row - ws_read.nrows + 1}")