import os
import sys
import json
import math
import datetime
import tempfile
import urllib.request
import urllib.parse
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import openpyxl
except Exception:
    openpyxl = None

try:
    from fpdf import FPDF
except Exception:
    FPDF = None

APP_NAME = "ОГНЕБОР"
APP_DIR_NAME = "ognebor"
MIN_W, MIN_H = 1280, 720

def appdata_dir():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    p = os.path.join(base, APP_DIR_NAME)
    os.makedirs(p, exist_ok=True)
    return p

CACHE_XLSX = lambda: os.path.join(appdata_dir(), 'price.xlsx')
CACHE_META = lambda: os.path.join(appdata_dir(), 'meta.json')
HISTORY_JSON = lambda: os.path.join(appdata_dir(), 'history.json')
SETTINGS_JSON = lambda: os.path.join(appdata_dir(), 'settings.json')

def load_json(path, default):
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return default

def save_json(path, data):
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def is_hidden_val(v):
    if v is None:
        return True
    s = str(v).strip().lower()
    return s == '' or 'скрыт' in s

def to_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).strip().replace('\xa0', '').replace(' ', '').replace(',', '.')
    if s.endswith('%'):
        try:
            return float(s[:-1])
        except Exception:
            return None
    try:
        return float(s)
    except Exception:
        return None

def fmt_rub(n):
    if n is None or (isinstance(n, float) and (math.isnan(n) or math.isinf(n))):
        return '—'
    v = int(round(float(n)))
    return f"{v:,}".replace(',', ' ') + ' ₽'

def fmt_dt(ts):
    if not ts:
        return '—'
    try:
        return datetime.datetime.fromtimestamp(ts).strftime('%d.%m.%Y %H:%M')
    except Exception:
        return '—'

# -------------------- Data parsing --------------------
class PriceData:
    def __init__(self):
        self.fire_classes = []  # {name, value}
        self.door_types = []
        self.paints = []
        self.glazings = []
        self.hardware = []      # {name, price}
        self.regions = []       # {name, zone, base, extra, mount_pct}
        self.examples = []
        self.instruction = ''
        self.size_note = ''

def parse_workbook(path):
    if openpyxl is None:
        raise RuntimeError('Библиотека openpyxl не установлена')
    wb = openpyxl.load_workbook(path, data_only=True)
    names = wb.sheetnames
    required = ['Прайс', 'Фурнитура', 'Доставка', 'Примеры_расчёта', 'Инструкция']
    for r in required:
        if r not in names:
            raise RuntimeError(f'В файле нет листа «{r}»')

    def rows(ws):
        return list(ws.iter_rows(values_only=True))

    d = PriceData()
    p = rows(wb['Прайс'])
    # blocks: row 4-6 idx 3-5
    for i in range(3, 6):
        r = p[i] if i < len(p) else ()
        if len(r) > 0 and r[0]:
            d.fire_classes.append({'name': str(r[0]).strip(), 'value': r[1] if len(r)>1 else None})
        if len(r) > 2 and r[2]:
            d.door_types.append({'name': str(r[2]).strip(), 'value': r[3] if len(r)>3 else None})
        if len(r) > 4 and r[4]:
            d.paints.append({'name': str(r[4]).strip(), 'value': r[5] if len(r)>5 else None})
    if len(p) > 6:
        r7 = p[6]
        if len(r7) > 4 and r7[4]:
            d.paints.append({'name': str(r7[4]).strip(), 'value': r7[5] if len(r7)>5 else None})
    # glazing 10-12 idx 9-11
    for i in range(9, 12):
        r = p[i] if i < len(p) else ()
        if len(r) > 0 and r[0]:
            d.glazings.append({'name': str(r[0]).strip(), 'value': r[1] if len(r)>1 else None})
    if len(p) > 9 and len(p[9]) > 4 and p[9][4]:
        d.size_note = str(p[9][4])

    h = rows(wb['Фурнитура'])
    for i in range(3, len(h)):
        r = h[i]
        if not r or len(r) == 0 or not r[0]:
            continue
        name = str(r[0]).strip()
        if not name or name.lower() == 'позиция':
            continue
        d.hardware.append({'name': name, 'price': r[1] if len(r)>1 else None})

    dl = rows(wb['Доставка'])
    for i in range(3, len(dl)):
        r = dl[i]
        if not r or len(r) == 0 or not r[0]:
            continue
        name = str(r[0]).strip()
        if name.lower() == 'регион':
            continue
        if name.startswith('Логика'):
            break
        d.regions.append({
            'name': name,
            'zone': str(r[1]) if len(r)>1 and r[1] is not None else '',
            'base': r[2] if len(r)>2 else None,
            'extra': r[3] if len(r)>3 else None,
            'mount_pct': r[4] if len(r)>4 else None,
        })

    ex = rows(wb['Примеры_расчёта'])
    for i in range(3, len(ex)):
        r = ex[i]
        if not r or len(r) == 0 or not r[0]:
            continue
        name = str(r[0]).strip()
        if name.lower() == 'пример' or name.startswith('Монтаж'):
            continue
        d.examples.append({
            'name': name,
            'params': r[1] if len(r)>1 else None,
            'door_hw': r[2] if len(r)>2 else None,
            'delivery': r[3] if len(r)>3 else None,
            'total_no_mount': r[4] if len(r)>4 else None,
            'total_with_mount': r[5] if len(r)>5 else None,
        })

    ins = rows(wb['Инструкция'])
    lines = []
    for r in ins:
        if r and len(r)>0 and r[0] is not None and str(r[0]).strip() != '':
            lines.append(str(r[0]))
    d.instruction = '\n'.join(lines)
    return d

# -------------------- Sync --------------------
def yandex_resolve_url(public_url):
    # If looks like yandex public share, resolve via API
    if 'disk.yandex' in public_url or 'yadi.sk' in public_url:
        api = 'https://cloud-api.yandex.net/v1/disk/public/resources/download?public_key=' + urllib.parse.quote(public_url, safe='')
        req = urllib.request.Request(api, headers={'User-Agent': 'OgneborApp/1.0'})
        with urllib.request.urlopen(req, timeout=20) as resp:
            j = json.loads(resp.read().decode('utf-8'))
            href = j.get('href')
            if not href:
                raise RuntimeError('Яндекс Диск не вернул ссылку на файл')
            return href
    return public_url

def download_to_cache(public_url):
    dl = yandex_resolve_url(public_url)
    req = urllib.request.Request(dl, headers={'User-Agent': 'OgneborApp/1.0'})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read()
    tmp = CACHE_XLSX() + '.tmp'
    with open(tmp, 'wb') as f:
        f.write(data)
    os.replace(tmp, CACHE_XLSX())
    meta = {'syncedAt': datetime.datetime.now().timestamp(), 'url': public_url}
    save_json(CACHE_META(), meta)
    return meta

# -------------------- Calculation --------------------
def normalize_mount_pct(v):
    n = to_number(v)
    if n is None:
        return None
    return n/100.0 if n > 1 else n

def calculate(data: PriceData, params: dict):
    # params: door_type_i, fire_i, paint_i, glazing_i, region_i, qty, width, height, size_mode, hw_indices(set), mounting(bool)
    fc = data.fire_classes[params['fire_i']]
    dt = data.door_types[params['door_type_i']]
    pt = data.paints[params['paint_i']]
    gl = data.glazings[params['glazing_i']]
    rg = data.regions[params['region_i']]
    qty = int(params['qty'])
    width = float(params['width'])
    height = float(params['height'])

    if not (600 <= width <= 1200):
        raise ValueError('Ширина должна быть от 600 до 1200 мм.')
    if not (1900 <= height <= 2300):
        raise ValueError('Высота должна быть от 1900 до 2300 мм.')
    if not (1 <= qty <= 20):
        raise ValueError('Количество дверей должно быть от 1 до 20.')

    # hidden check
    vals = [fc['value'], dt['value'], pt['value'], gl['value'], rg['base'], rg['extra'], rg['mount_pct']]
    if any(is_hidden_val(v) for v in vals) or any(to_number(v) is None for v in vals):
        raise ValueError('В таблице отсутствуют рабочие значения (указано «скрыт(а)»). Подставьте рабочий прайс и обновите данные.')

    leaf_w = width - 35.0 if params['size_mode'] == 'opening' else width
    leaf_h = height
    area = (leaf_w / 1000.0) * (leaf_h / 1000.0)
    if area <= 0:
        raise ValueError('Некорректная площадь полотна.')

    base = to_number(fc['value'])
    k_type = to_number(dt['value'])
    k_paint = to_number(pt['value'])
    k_gl = to_number(gl['value'])
    door_only_per = base * area * k_type * k_paint * k_gl
    door_only_total = door_only_per * qty

    hw_sel = [data.hardware[i] for i in sorted(params['hw_indices'])]
    for h in hw_sel:
        if is_hidden_val(h['price']) or to_number(h['price']) is None:
            raise ValueError(f"Цена фурнитуры «{h['name']}» не задана в таблице.")
    hw_per = sum(to_number(h['price']) for h in hw_sel)
    hw_total = hw_per * qty

    door_hw = door_only_total + hw_total
    base_del = to_number(rg['base'])
    extra_del = to_number(rg['extra'])
    delivery = base_del + extra_del * (qty - 1)

    mount_enabled = bool(params.get('mounting'))
    m_pct = normalize_mount_pct(rg['mount_pct'])
    if m_pct is None:
        raise ValueError('Процент монтажа не задан в таблице.')
    mounting_cost = door_hw * m_pct if mount_enabled else 0.0
    total = door_hw + delivery + mounting_cost

    rnd = lambda x: int(round(x))
    res = {
        'params': {
            'doorType': dt['name'], 'fireClass': fc['name'], 'paint': pt['name'], 'glazing': gl['name'],
            'region': rg['name'], 'qty': qty, 'width': width, 'height': height,
            'sizeMode': params['size_mode'],
            'hardware': [h['name'] for h in hw_sel],
            'mounting': mount_enabled,
        },
        'doorOnlyTotal': rnd(door_only_total),
        'hwTotal': rnd(hw_total),
        'doorAndHw': rnd(door_hw),
        'delivery': rnd(delivery),
        'mountingCost': rnd(mounting_cost),
        'total': rnd(total),
        'createdAt': datetime.datetime.now().timestamp(),
    }
    return res

# -------------------- UI --------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME + ' — Калькулятор противопожарных дверей')
        self.geometry('1280x820')
        self.minsize(MIN_W, 800)
        self.configure(bg='#EEF1F4')
        self.data = None
        self.meta = None
        self.last_calc = None
        self.size_mode = tk.StringVar(value='leaf')
        self.mounting_var = tk.BooleanVar(value=False)
        self.hw_vars = []  # (idx, var)
        self._build_style()
        self._build_ui()
        self.after(100, self.initial_load)

    def _build_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use('clam')
        except Exception:
            pass
        style.configure('TFrame', background='#EEF1F4')
        style.configure('Card.TFrame', background='#FFFFFF')
        style.configure('TLabel', background='#EEF1F4', foreground='#24292E', font=('Segoe UI', 10))
        style.configure('Card.TLabel', background='#FFFFFF', foreground='#24292E', font=('Segoe UI', 10))
        style.configure('Header.TLabel', background='#24292E', foreground='#FFFFFF', font=('Segoe UI', 16, 'bold'))
        style.configure('SubHeader.TLabel', background='#24292E', foreground='#C7CED6', font=('Segoe UI', 9))
        style.configure('TNotebook', background='#EEF1F4', borderwidth=0, tabmargins=[0, 0, 0, 0])
        style.configure('TNotebook.Tab', padding=(16, 8), font=('Segoe UI', 10, 'bold'))
        style.map('TNotebook.Tab',
                  padding=[('selected', (16, 8)), ('!selected', (16, 8))],
                  font=[('selected', ('Segoe UI', 10, 'bold')), ('!selected', ('Segoe UI', 10, 'bold'))])
        style.configure('Accent.TButton', font=('Segoe UI', 11, 'bold'))

    def _build_ui(self):
        header = tk.Frame(self, bg='#24292E', height=64)
        header.pack(fill='x', side='top')
        header.pack_propagate(False)
        header_inner = tk.Frame(header, bg='#24292E')
        header_inner.place(relx=0, rely=0.5, anchor='w', x=20)
        tk.Label(header_inner, text='ОГНЕБОР', bg='#24292E', fg='#FFFFFF', font=('Segoe UI', 18, 'bold')).pack(anchor='w')
        tk.Label(header_inner, text='Калькулятор стоимости противопожарных дверей', bg='#24292E', fg='#C7CED6', font=('Segoe UI', 10)).pack(anchor='w')

        self.banner_frame = tk.Frame(self, bg='#EEF1F4')
        self.banner_frame.pack(fill='x', padx=12, pady=(8, 0))
        self.banner_date = tk.Label(self.banner_frame, text='', bg='#EEF1F4', fg='#6A4B00', font=('Segoe UI', 9), padx=6, pady=2)
        self.banner_date.pack(side='right')
        self.banner_prefix = tk.Label(self.banner_frame, text='', bg='#EEF1F4', fg='#6A4B00', font=('Segoe UI', 9), padx=0, pady=2)
        self.banner_prefix.pack(side='right')
        self.banner = self.banner_prefix  # compatibility if referenced elsewhere

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill='both', expand=True, padx=12, pady=12)

        self.tab_calc = ttk.Frame(self.nb)
        self.tab_hist = ttk.Frame(self.nb)
        self.tab_help = ttk.Frame(self.nb)
        self.tab_set = ttk.Frame(self.nb)
        self.nb.add(self.tab_calc, text='Калькулятор')
        self.nb.add(self.tab_hist, text='История')
        self.nb.add(self.tab_help, text='Справка')
        self.nb.add(self.tab_set, text='Настройки')

        self._build_calc_tab()
        self._build_hist_tab()
        self._build_help_tab()
        self._build_settings_tab()

    def _build_calc_tab(self):
        container = ttk.Frame(self.tab_calc)
        container.pack(fill='both', expand=True)
        # left form, right result
        left = tk.Frame(container, bg='#FFFFFF', bd=0, highlightthickness=0)
        left.pack(side='left', fill='both', expand=True, padx=(0,8), pady=0)
        right = tk.Frame(container, bg='#FFFFFF', width=420)
        right.pack(side='right', fill='y', padx=(8,0))
        right.pack_propagate(False)

        # left: form content + fixed bottom button (no scroll)
        left_footer = tk.Frame(left, bg='#FFFFFF', padx=16, pady=12)
        left_footer.pack(side='bottom', fill='x')
        form = tk.Frame(left, bg='#FFFFFF', padx=16, pady=16)
        form.pack(side='top', fill='both', expand=True)

        def mkcombo(parent, label, r, c):
            tk.Label(parent, text=label, bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10)).grid(row=r*2, column=c, sticky='w', pady=(6,2))
            cb = ttk.Combobox(parent, state='readonly', font=('Segoe UI', 10))
            cb.grid(row=r*2+1, column=c, sticky='ew', padx=(0,12 if c==0 else 0), pady=(0,6))
            return cb
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)

        self.cb_door = mkcombo(form, 'Тип полотна', 0, 0)
        self.cb_fire = mkcombo(form, 'Класс огнестойкости', 0, 1)
        self.cb_paint = mkcombo(form, 'Окраска', 1, 0)
        self.cb_glaze = mkcombo(form, 'Остекление', 1, 1)
        self.cb_region = mkcombo(form, 'Регион доставки', 2, 0)

        tk.Label(form, text='Количество дверей', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10)).grid(row=4, column=1, sticky='w', pady=(6,2))
        self.sp_qty = tk.Spinbox(form, from_=1, to=20, width=8, font=('Segoe UI', 10))
        self.sp_qty.delete(0,'end'); self.sp_qty.insert(0,'1')
        self.sp_qty.grid(row=5, column=1, sticky='w', pady=(0,6))

        # size mode
        sm = tk.Frame(form, bg='#FFFFFF')
        sm.grid(row=6, column=0, columnspan=2, sticky='ew', pady=(10,2))
        tk.Label(sm, text='Размеры (мм)', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10, 'bold')).pack(side='left')
        rb1 = tk.Radiobutton(sm, text='Указан проём', variable=self.size_mode, value='opening', bg='#FFFFFF', command=self.update_size_hint)
        rb2 = tk.Radiobutton(sm, text='Указано полотно', variable=self.size_mode, value='leaf', bg='#FFFFFF', command=self.update_size_hint)
        rb2.pack(side='right')
        rb1.pack(side='right', padx=(0,8))

        sz = tk.Frame(form, bg='#FFFFFF')
        sz.grid(row=7, column=0, columnspan=2, sticky='ew')
        sz.columnconfigure(0, weight=1); sz.columnconfigure(1, weight=1)
        tk.Label(sz, text='Ширина', bg='#FFFFFF').grid(row=0,column=0,sticky='w')
        tk.Label(sz, text='Высота', bg='#FFFFFF').grid(row=0,column=1,sticky='w', padx=(12,0))
        self.en_w = tk.Entry(sz, font=('Segoe UI', 10))
        self.en_h = tk.Entry(sz, font=('Segoe UI', 10))
        self.en_w.insert(0,'900'); self.en_h.insert(0,'2100')
        self.en_w.grid(row=1,column=0,sticky='ew', pady=(2,4))
        self.en_h.grid(row=1,column=1,sticky='ew', padx=(12,0), pady=(2,4))
        self.size_hint = tk.Label(form, text='', bg='#FFFFFF', fg='#6E7F8D', font=('Segoe UI', 9), wraplength=520, justify='left')
        self.size_hint.grid(row=8, column=0, columnspan=2, sticky='w', pady=(0,8))

        # hardware
        tk.Label(form, text='Фурнитура', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10, 'bold')).grid(row=9, column=0, columnspan=2, sticky='w', pady=(4,2))
        self.hw_frame = tk.Frame(form, bg='#FFFFFF')
        self.hw_frame.grid(row=10, column=0, columnspan=2, sticky='ew')

        self.chk_mount = tk.Checkbutton(form, text='Включить монтаж', variable=self.mounting_var, bg='#FFFFFF', font=('Segoe UI', 10))
        self.chk_mount.grid(row=11, column=0, columnspan=2, sticky='w', pady=(10,4))

        self.warn_label = tk.Label(form, text='', bg='#FFF3E8', fg='#8A3D00', font=('Segoe UI', 9), wraplength=520, justify='left', padx=8, pady=6)
        self.err_label = tk.Label(form, text='', bg='#FDECEA', fg='#C62828', font=('Segoe UI', 9), wraplength=520, justify='left', padx=8, pady=6)

        btn = tk.Button(left_footer, text='Рассчитать', command=self.on_calculate, bg='#F25C05', fg='#FFFFFF', activebackground='#d94f00', activeforeground='#FFFFFF', font=('Segoe UI', 12, 'bold'), relief='flat', padx=16, pady=10, cursor='hand2')
        btn.pack(fill='x')

        # right result panel
        resf = tk.Frame(right, bg='#FFFFFF', padx=16, pady=16)
        resf.pack(fill='both', expand=True)
        tk.Label(resf, text='Результат расчёта', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 14, 'bold')).pack(anchor='w', pady=(0,12))
        self.res_rows = {}
        for key, label in [('door','Дверь'),('hw','Фурнитура'),('delivery','Доставка'),('mount','Монтаж'),('total','Итого')]:
            row = tk.Frame(resf, bg='#FFFFFF')
            row.pack(fill='x', pady=6)
            tk.Label(row, text=label, bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 11)).pack(side='left')
            val = tk.Label(row, text='—', bg='#FFFFFF', fg=('#F25C05' if key=='total' else '#24292E'), font=('Consolas', 13 if key!='total' else 16, 'bold'))
            val.pack(side='right')
            self.res_rows[key] = (row, val)
        self.res_rows['mount'][0].pack_forget()
        self.res_hint = tk.Label(resf, text='Заполните параметры и нажмите «Рассчитать».', bg='#FFFFFF', fg='#6E7F8D', font=('Segoe UI', 9), wraplength=360, justify='left')
        self.res_hint.pack(anchor='w', pady=(8,12))
        act = tk.Frame(resf, bg='#FFFFFF')
        act.pack(fill='x', side='bottom', pady=(12,0))
        tk.Button(act, text='Экспорт в PDF', command=self.on_export_pdf, bg='#EEF1F4', fg='#24292E', relief='flat', font=('Segoe UI', 10, 'bold'), padx=10, pady=8).pack(side='left', expand=True, fill='x', padx=(0,6))
        tk.Button(act, text='Открыть папку', command=self.on_open_folder, bg='#EEF1F4', fg='#24292E', relief='flat', font=('Segoe UI', 10, 'bold'), padx=10, pady=8).pack(side='left', expand=True, fill='x', padx=(6,0))
        self.last_pdf_dir = None

        # traces for warning
        self.cb_door.bind('<<ComboboxSelected>>', lambda e: self.update_warning())
        self.update_size_hint()

    def _build_hist_tab(self):
        top = tk.Frame(self.tab_hist, bg='#EEF1F4')
        top.pack(fill='x', padx=8, pady=8)
        tk.Label(top, text='История расчётов', bg='#EEF1F4', fg='#24292E', font=('Segoe UI', 14, 'bold')).pack(side='left')
        tk.Button(top, text='Очистить', command=self.clear_history, bg='#EEF1F4', fg='#6E7F8D', relief='flat').pack(side='right')
        canvas_frame = tk.Frame(self.tab_hist, bg='#EEF1F4')
        canvas_frame.pack(fill='both', expand=True, padx=8, pady=(0,8))
        self.hist_canvas = tk.Canvas(canvas_frame, bg='#EEF1F4', highlightthickness=0)
        sb = ttk.Scrollbar(canvas_frame, orient='vertical', command=self.hist_canvas.yview)
        self.hist_inner = tk.Frame(self.hist_canvas, bg='#EEF1F4')
        self.hist_inner.bind('<Configure>', lambda e: self.hist_canvas.configure(scrollregion=self.hist_canvas.bbox('all')))
        self.hist_canvas.create_window((0,0), window=self.hist_inner, anchor='nw')
        self.hist_canvas.configure(yscrollcommand=sb.set)
        self.hist_canvas.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        self.nb.bind('<<NotebookTabChanged>>', lambda e: self.refresh_history_if_needed())

    def _build_help_tab(self):
        f = tk.Frame(self.tab_help, bg='#FFFFFF')
        f.pack(fill='both', expand=True, padx=8, pady=8)
        tk.Label(f, text='Справка', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 14, 'bold')).pack(anchor='w', padx=16, pady=(16,8))
        self.help_text = tk.Text(f, wrap='word', font=('Segoe UI', 11), bg='#FFFFFF', fg='#24292E', relief='flat', padx=16, pady=8)
        self.help_text.pack(fill='both', expand=True)
        self.help_text.configure(state='disabled')

    def _build_settings_tab(self):
        f = tk.Frame(self.tab_set, bg='#FFFFFF')
        f.pack(fill='both', expand=True, padx=8, pady=8)
        inner = tk.Frame(f, bg='#FFFFFF', padx=16, pady=16)
        inner.pack(fill='x')
        tk.Label(inner, text='Настройки', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 14, 'bold')).pack(anchor='w', pady=(0,12))
        tk.Label(inner, text='Ссылка на таблицу (прямой URL Яндекс Диска)', bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10)).pack(anchor='w')
        self.en_url = tk.Entry(inner, font=('Segoe UI', 10))
        self.en_url.pack(fill='x', pady=(4,10))
        tk.Button(inner, text='Обновить сейчас', command=self.on_sync, bg='#F25C05', fg='#FFFFFF', relief='flat', font=('Segoe UI', 10, 'bold'), padx=12, pady=8).pack(anchor='w')
        self.sync_status = tk.Label(inner, text='', bg='#FFFFFF', fg='#6E7F8D', font=('Segoe UI', 9), wraplength=800, justify='left')
        self.sync_status.pack(anchor='w', pady=(10,0))
        tk.Label(inner, text='Кэш: ' + appdata_dir(), bg='#FFFFFF', fg='#6E7F8D', font=('Segoe UI', 9)).pack(anchor='w', pady=(8,0))

    # ---------- data/ui apply ----------
    def initial_load(self):
        settings = load_json(SETTINGS_JSON(), {})
        self.en_url.insert(0, settings.get('sheetUrl',''))
        self.meta = load_json(CACHE_META(), None)
        if os.path.exists(CACHE_XLSX()):
            try:
                self.data = parse_workbook(CACHE_XLSX())
                self.apply_data()
                self.update_banner()
            except Exception as e:
                self.update_banner(error=str(e))
        else:
            self.update_banner()
        # auto sync
        url = settings.get('sheetUrl','').strip()
        if url:
            self.after(200, lambda: self.sync_async(url, quiet=True))

    def update_banner(self, error=None):
        if error:
            self.banner_prefix.config(text=f'Ошибка чтения данных: {error}', bg='#EEF1F4')
            self.banner_date.config(text='', bg='#EEF1F4')
            return
        if self.meta and self.meta.get('syncedAt'):
            self.banner_prefix.config(text='Цены от последней синхронизации: ', bg='#EEF1F4')
            self.banner_date.config(text=fmt_dt(self.meta['syncedAt']), bg='#FFF3CD')
            self.sync_status.config(text='Последняя синхронизация: ' + fmt_dt(self.meta['syncedAt']))
        else:
            self.banner_prefix.config(text='Нет сохранённых данных. Укажите ссылку на таблицу в настройках и нажмите «Обновить сейчас».', bg='#EEF1F4')
            self.banner_date.config(text='', bg='#EEF1F4')
            self.sync_status.config(text='Синхронизация ещё не выполнялась.')

    def apply_data(self):
        d = self.data
        if not d: return
        self.cb_door['values'] = [x['name'] for x in d.door_types]
        self.cb_fire['values'] = [x['name'] for x in d.fire_classes]
        self.cb_paint['values'] = [x['name'] for x in d.paints]
        self.cb_glaze['values'] = [x['name'] for x in d.glazings]
        self.cb_region['values'] = [x['name'] for x in d.regions]
        for cb in (self.cb_door,self.cb_fire,self.cb_paint,self.cb_glaze,self.cb_region):
            if cb['values']:
                cb.current(0)
        # hardware checkboxes
        for w in self.hw_frame.winfo_children():
            w.destroy()
        self.hw_vars = []
        for i, h in enumerate(d.hardware):
            v = tk.BooleanVar(value=False)
            cb = tk.Checkbutton(self.hw_frame, text=h['name'], variable=v, bg='#FFFFFF', font=('Segoe UI', 10), command=self.update_warning)
            cb.grid(row=i//2, column=i%2, sticky='w', padx=(0,16), pady=2)
            self.hw_vars.append((i, v))
        # help
        self.help_text.configure(state='normal')
        self.help_text.delete('1.0','end')
        self.help_text.insert('1.0', d.instruction or 'Нет данных.')
        self.help_text.configure(state='disabled')
        self.update_size_hint()

    def update_size_hint(self):
        base = 'При указании проёма ширина полотна = ширина проёма − 35 мм (для расчёта площади).' if self.size_mode.get()=='opening' else 'Указаны размеры полотна — площадь считается по ним напрямую.'
        extra = (' ' + self.data.size_note) if self.data and self.data.size_note else ''
        self.size_hint.config(text=base + extra)

    def update_warning(self):
        self.warn_label.grid_forget()
        if not self.data: return
        try:
            di = self.cb_door.current()
            if di < 0: return
            door = self.data.door_types[di]['name']
            has_antipanic = False
            for i,v in self.hw_vars:
                if v.get() and 'антипаник' in self.data.hardware[i]['name'].lower():
                    has_antipanic = True
            if 'однополь' in door.lower() and has_antipanic:
                self.warn_label.config(text='Предупреждение: «Антипаника» предназначена для путей эвакуации и, как правило, для двупольных дверей (см. Справку, п. 8).')
                self.warn_label.grid(row=12, column=0, columnspan=2, sticky='ew', pady=(4,4))
        except Exception:
            pass

    # ---------- actions ----------
    def on_sync(self):
        url = self.en_url.get().strip()
        if not url:
            messagebox.showwarning(APP_NAME, 'Укажите ссылку на таблицу.')
            return
        save_json(SETTINGS_JSON(), {'sheetUrl': url})
        self.sync_async(url, quiet=False)

    def sync_async(self, url, quiet=False):
        self.sync_status.config(text='Синхронизация...')
        self.update_idletasks()
        def work():
            try:
                meta = download_to_cache(url)
                data = parse_workbook(CACHE_XLSX())
                return ('ok', meta, data)
            except Exception as e:
                return ('err', str(e), None)
        # run in thread-like via after? urllib blocks; but simple: do inline (quick) or use threading.
        import threading
        def run():
            res = work()
            self.after(0, lambda: self.sync_done(res, quiet))
        threading.Thread(target=run, daemon=True).start()

    def sync_done(self, res, quiet):
        kind = res[0]
        if kind == 'ok':
            _, meta, data = res
            self.meta = meta
            self.data = data
            self.apply_data()
            self.update_banner()
            if not quiet:
                messagebox.showinfo(APP_NAME, 'Данные обновлены.')
        else:
            _, err, _ = res
            self.sync_status.config(text='Ошибка синхронизации: ' + err)
            if self.meta and self.meta.get('syncedAt'):
                self.banner_prefix.config(text='Цены от последней синхронизации (ошибка обновления): ', bg='#EEF1F4')
                self.banner_date.config(text=fmt_dt(self.meta['syncedAt']), bg='#FFF3CD')
            if not quiet:
                messagebox.showerror(APP_NAME, 'Не удалось обновить данные:\n' + err)

    def on_calculate(self):
        self.err_label.grid_forget()
        if not self.data:
            self.err_label.config(text='Данные прайса не загружены. Выполните синхронизацию в настройках.')
            self.err_label.grid(row=13, column=0, columnspan=2, sticky='ew', pady=(4,4))
            return
        try:
            if self.cb_door.current() < 0 or self.cb_fire.current() < 0 or self.cb_paint.current() < 0 or self.cb_glaze.current() < 0 or self.cb_region.current() < 0:
                raise ValueError('Выберите все параметры.')
            hw_indices = {i for i,v in self.hw_vars if v.get()}
            params = {
                'door_type_i': self.cb_door.current(),
                'fire_i': self.cb_fire.current(),
                'paint_i': self.cb_paint.current(),
                'glazing_i': self.cb_glaze.current(),
                'region_i': self.cb_region.current(),
                'qty': int(self.sp_qty.get()),
                'width': float(self.en_w.get()),
                'height': float(self.en_h.get()),
                'size_mode': self.size_mode.get(),
                'hw_indices': hw_indices,
                'mounting': self.mounting_var.get(),
            }
            self.update_warning()
            res = calculate(self.data, params)
            self.last_calc = res
            self.show_result(res)
            self.save_history(res)
        except Exception as e:
            self.err_label.config(text=str(e))
            self.err_label.grid(row=13, column=0, columnspan=2, sticky='ew', pady=(4,4))

    def show_result(self, res):
        self.res_rows['door'][1].config(text=fmt_rub(res['doorOnlyTotal']))
        self.res_rows['hw'][1].config(text=fmt_rub(res['hwTotal']))
        self.res_rows['delivery'][1].config(text=fmt_rub(res['delivery']))
        self.res_rows['mount'][1].config(text=fmt_rub(res['mountingCost']))
        self.res_rows['total'][1].config(text=fmt_rub(res['total']))
        if res['params'].get('mounting'):
            self.res_rows['mount'][0].pack(fill='x', pady=6, after=self.res_rows['delivery'][0])
        else:
            self.res_rows['mount'][0].pack_forget()
        self.res_hint.config(text='Рассчитано: ' + fmt_dt(res['createdAt']))

    # ---------- history ----------
    def load_history(self):
        return load_json(HISTORY_JSON(), [])

    def save_history(self, res):
        items = self.load_history()
        item = dict(res)
        item['id'] = datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')
        items.insert(0, item)
        items = items[:200]
        save_json(HISTORY_JSON(), items)

    def refresh_history_if_needed(self):
        try:
            idx = self.nb.index(self.nb.select())
            if self.nb.tab(idx, 'text') == 'История':
                self.render_history()
        except Exception:
            pass

    def render_history(self):
        for w in self.hist_inner.winfo_children():
            w.destroy()
        items = self.load_history()
        if not items:
            tk.Label(self.hist_inner, text='История пуста.', bg='#EEF1F4', fg='#6E7F8D', font=('Segoe UI', 10)).pack(anchor='w', padx=8, pady=8)
            return
        for it in items:
            p = it.get('params', {})
            params = ', '.join(filter(None, [p.get('fireClass'), p.get('doorType'), f"{p.get('width','')}×{p.get('height','')} мм", p.get('paint'), p.get('glazing'), p.get('region'), f"{p.get('qty',1)} шт."]))
            card = tk.Frame(self.hist_inner, bg='#FFFFFF', padx=12, pady=10, highlightbackground='#D7DDE3', highlightthickness=1)
            card.pack(fill='x', pady=6)
            tk.Label(card, text=fmt_dt(it.get('createdAt')), bg='#FFFFFF', fg='#6E7F8D', font=('Segoe UI', 9)).pack(anchor='w')
            tk.Label(card, text=params, bg='#FFFFFF', fg='#24292E', font=('Segoe UI', 10), wraplength=900, justify='left').pack(anchor='w', pady=(2,2))
            tk.Label(card, text=fmt_rub(it.get('total')), bg='#FFFFFF', fg='#F25C05', font=('Consolas', 13, 'bold')).pack(anchor='w')
            acts = tk.Frame(card, bg='#FFFFFF')
            acts.pack(anchor='w', pady=(6,0))
            tk.Button(acts, text='Открыть', command=lambda x=it: self.open_history(x), bg='#24292E', fg='#FFFFFF', relief='flat', padx=10, pady=4).pack(side='left', padx=(0,8))
            tk.Button(acts, text='Удалить', command=lambda x=it: self.delete_history(x), bg='#FDECEA', fg='#C62828', relief='flat', padx=10, pady=4).pack(side='left')

    def open_history(self, item):
        if not self.data:
            messagebox.showwarning(APP_NAME, 'Данные прайса не загружены.')
            return
        p = item.get('params', {})
        def set_by_name(cb, arr, name):
            for i,x in enumerate(arr):
                if x['name'] == name:
                    cb.current(i); return
        set_by_name(self.cb_door, self.data.door_types, p.get('doorType'))
        set_by_name(self.cb_fire, self.data.fire_classes, p.get('fireClass'))
        set_by_name(self.cb_paint, self.data.paints, p.get('paint'))
        set_by_name(self.cb_glaze, self.data.glazings, p.get('glazing'))
        set_by_name(self.cb_region, self.data.regions, p.get('region'))
        self.sp_qty.delete(0,'end'); self.sp_qty.insert(0, str(p.get('qty',1)))
        self.en_w.delete(0,'end'); self.en_w.insert(0, str(p.get('width',900)))
        self.en_h.delete(0,'end'); self.en_h.insert(0, str(p.get('height',2100)))
        self.size_mode.set(p.get('sizeMode','opening'))
        self.mounting_var.set(bool(p.get('mounting')))
        hnames = set(p.get('hardware') or [])
        for i,v in self.hw_vars:
            v.set(self.data.hardware[i]['name'] in hnames)
        self.update_size_hint(); self.update_warning()
        self.last_calc = item
        self.show_result(item)
        self.nb.select(self.tab_calc)

    def delete_history(self, item):
        items = [x for x in self.load_history() if x.get('id') != item.get('id')]
        save_json(HISTORY_JSON(), items)
        self.render_history()

    def clear_history(self):
        if not messagebox.askyesno(APP_NAME, 'Очистить всю историю расчётов?'):
            return
        save_json(HISTORY_JSON(), [])
        self.render_history()

    # ---------- PDF ----------
    def on_export_pdf(self):
        if not self.last_calc:
            messagebox.showwarning(APP_NAME, 'Сначала выполните расчёт.')
            return
        if FPDF is None:
            messagebox.showerror(APP_NAME, 'Библиотека fpdf2 не установлена, экспорт в PDF недоступен.')
            return
        res = self.last_calc
        date_str = datetime.datetime.fromtimestamp(res['createdAt']).strftime('%Y-%m-%d')
        default_name = f'Расчёт_дверей_{date_str}.pdf'
        path = filedialog.asksaveasfilename(title='Сохранить PDF', defaultextension='.pdf', initialfile=default_name, filetypes=[('PDF', '*.pdf')])
        if not path:
            return
        try:
            self.generate_pdf(res, path)
            self.last_pdf_dir = os.path.dirname(path)
            if messagebox.askyesno(APP_NAME, f'PDF сохранён:\n{path}\n\nОткрыть папку?'):
                self.open_folder(self.last_pdf_dir)
        except Exception as e:
            messagebox.showerror(APP_NAME, 'Ошибка сохранения PDF:\n' + str(e))

    def generate_pdf(self, res, path):
        pdf = FPDF()
        pdf.set_auto_page_break(auto=True, margin=15)
        pdf.add_page()
        # Try to find a system Unicode font for Cyrillic text (Windows has Arial).
        font_path = None
        bold_path = None
        for cand in [r'C:\Windows\Fonts\arial.ttf', r'C:\Windows\Fonts\DejaVuSans.ttf']:
            if os.path.exists(cand):
                font_path = cand
                break
        for cand in [r'C:\Windows\Fonts\arialbd.ttf', r'C:\Windows\Fonts\DejaVuSans-Bold.ttf']:
            if os.path.exists(cand):
                bold_path = cand
                break
        fn = 'Helvetica'
        if font_path:
            try:
                pdf.add_font('Uni', '', font_path)
                try:
                    pdf.add_font('Uni', 'B', bold_path or font_path)
                except Exception:
                    pass
                fn = 'Uni'
            except Exception:
                fn = 'Helvetica'

        def txt(s):
            return str(s)

        def safe_multi(text, h=7):
            pdf.set_x(pdf.l_margin)
            try:
                pdf.multi_cell(w=0, h=h, text=txt(text))
            except Exception:
                try:
                    pdf.set_font('Helvetica', '', pdf.font_size_pt or 11)
                    pdf.multi_cell(w=0, h=h, text=txt(text).encode('latin-1', 'replace').decode('latin-1'))
                    if fn == 'Uni':
                        pdf.set_font(fn, '', 11)
                except Exception:
                    pass

        pdf.set_font(fn, 'B', 20)
        pdf.set_text_color(36, 41, 46)
        pdf.cell(0, 12, txt('ОГНЕБОР'), ln=True)
        pdf.set_font(fn, '', 11)
        pdf.set_text_color(110, 127, 141)
        pdf.cell(0, 8, txt('Расчёт стоимости противопожарной двери'), ln=True)
        pdf.set_text_color(36, 41, 46)
        pdf.cell(0, 8, txt('Дата: ' + fmt_dt(res['createdAt'])), ln=True)
        pdf.ln(4)
        pdf.set_draw_color(215, 221, 227)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(6)

        p = res['params']
        pdf.set_font(fn, 'B', 12)
        pdf.cell(0, 8, txt('Параметры'), ln=True)
        pdf.set_font(fn, '', 11)
        lines = [
            f"Тип полотна: {p.get('doorType', '')}",
            f"Класс огнестойкости: {p.get('fireClass', '')}",
            f"Окраска: {p.get('paint', '')}",
            f"Остекление: {p.get('glazing', '')}",
            f"Размер: {p.get('width', '')} × {p.get('height', '')} мм ({'указан проём' if p.get('sizeMode') == 'opening' else 'указано полотно'})",
            f"Количество: {p.get('qty', '')}",
            f"Регион: {p.get('region', '')}",
            f"Фурнитура: {', '.join(p.get('hardware') or []) or 'нет'}",
            f"Монтаж: {'да' if p.get('mounting') else 'нет'}",
        ]
        for line in lines:
            safe_multi(line, 7)
        pdf.ln(2)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(6)

        pdf.set_font(fn, 'B', 12)
        pdf.cell(0, 8, txt('Разбивка сумм'), ln=True)
        pdf.ln(2)
        rows = [
            ('Дверь', fmt_rub(res['doorOnlyTotal'])),
            ('Фурнитура', fmt_rub(res['hwTotal'])),
            ('Доставка', fmt_rub(res['delivery'])),
        ]
        if p.get('mounting'):
            rows.append(('Монтаж', fmt_rub(res['mountingCost'])))
        rows.append(('Итого', fmt_rub(res['total'])))
        for i, (label, val) in enumerate(rows):
            if i == len(rows) - 1:
                pdf.set_font(fn, 'B', 14)
                pdf.set_text_color(242, 92, 5)
            else:
                pdf.set_font(fn, '', 11)
                pdf.set_text_color(36, 41, 46)
            pdf.cell(95, 8, txt(label), ln=0)
            pdf.cell(95, 8, txt(val), ln=1, align='R')
        pdf.output(path)

    def on_open_folder(self):
        d = self.last_pdf_dir
        if not d or not os.path.isdir(d):
            messagebox.showinfo(APP_NAME, 'Сначала сохраните PDF.')
            return
        self.open_folder(d)

    def open_folder(self, path):
        try:
            os.startfile(path)
        except Exception as e:
            messagebox.showerror(APP_NAME, str(e))

if __name__ == '__main__':
    app = App()
    app.mainloop()
