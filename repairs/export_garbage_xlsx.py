"""
Экспорт отчёта «Погрузка грязи» в Excel — генерация из кода без шаблона,
структура идентична оригинальному загруженное.xlsx с расширенными столбцами.
"""
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MONTHS_RU = {
    1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля',
    5: 'мая', 6: 'июня', 7: 'июля', 8: 'августа',
    9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря',
}

COL_ORDER = [
    ('street',       'Ул.'),
    ('workers',      'Чел.'),
    ('a_dorog',      'а-дорог'),
    ('trot',         'тр-ров'),
    ('oot_wash',     'ООТ'),
    ('karmany',      'К+Парк'),
    ('ostr',         'О/б'),
    ('znak',         'ДЗ'),
    ('pesh_ogr',     'пеш/огр'),
    ('volna',        'волна'),
    ('jersey',       'Джерси'),
    ('dorog_och',    'дорог'),
    ('trot_och',     'тр-ров'),
    ('oot',          'ООТ'),
    ('parkings',     'Парк'),
    ('ostr_b',       'О/б'),
    ('pesh_ogr_och', 'пеш/огр'),
    ('vetki_m3',     'м3'),
]

COL_GROUPS = [
    ('ПОГРУЗКА ГРЯЗИ', ['street']),
    ('Мойка',          ['workers', 'a_dorog', 'trot', 'oot_wash', 'karmany',
                        'ostr', 'znak', 'pesh_ogr', 'volna', 'jersey']),
    ('Очищено:',       ['dorog_och', 'trot_och', 'oot', 'parkings', 'ostr_b', 'pesh_ogr_och']),
    ('Ветки',          ['vetki_m3']),
]

NUMERIC_KEYS = [k for k, _ in COL_ORDER if k != 'street']
N_COLS   = len(COL_ORDER)
KEY_IDX  = {k: i for i, (k, _) in enumerate(COL_ORDER)}

S1_START = 3               # данные 1 смены начинаются с колонки C
S2_START = S1_START + N_COLS

# ── Стороны границ ─────────────────────────────────────────────────────────
THIN   = Side(style='thin')
MEDIUM = Side(style='medium')

B_THIN  = Border(top=THIN,   bottom=THIN,   left=THIN,   right=THIN)
B_MED   = Border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)

# ── Шрифты / выравнивание ──────────────────────────────────────────────────
FNT_TITLE = Font(name='Times New Roman', bold=True,  size=10)
FNT_GROUP = Font(name='Times New Roman', bold=True,  size=12)
FNT_LABEL = Font(name='Times New Roman', bold=False, size=8)
FNT_ORG   = Font(name='Times New Roman', bold=True,  size=10)
FNT_DATA  = Font(name='Times New Roman', bold=False, size=8)
FNT_TOTAL = Font(name='Times New Roman', bold=True,  size=10)
FNT_SUM   = Font(name='Times New Roman', size=8)

A_CENTER = Alignment(horizontal='center', vertical='center')
A_WRAP   = Alignment(horizontal='center', vertical='center', wrap_text=True)
A_LEFT   = Alignment(horizontal='left',   vertical='center', wrap_text=True)


def _c(ws, row, col, value=None, font=None, align=None, border=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font   is not None: cell.font      = font
    if align  is not None: cell.alignment = align
    if border is not None: cell.border    = border
    return cell


def _apply_box_border(ws, r1, c1, r2, c2, side=THIN):
    """Нарисовать рамку вокруг диапазона ячеек (в т.ч. для merged-диапазонов)."""
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            top    = side if r == r1 else Side(style=None)
            bottom = side if r == r2 else Side(style=None)
            left   = side if c == c1 else Side(style=None)
            right  = side if c == c2 else Side(style=None)
            cell = ws.cell(r, c)
            old = cell.border
            cell.border = Border(
                top    = top    if top.border_style    else old.top,
                bottom = bottom if bottom.border_style else old.bottom,
                left   = left   if left.border_style   else old.left,
                right  = right  if right.border_style  else old.right,
            )


def _merge_box(ws, r1, c1, r2, c2, value=None, font=None, align=None, side=THIN):
    """Слить ячейки, написать значение и нарисовать рамку вокруг."""
    if r1 != r2 or c1 != c2:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(r1, c1, value)
    if font  is not None: cell.font      = font
    if align is not None: cell.alignment = align
    _apply_box_border(ws, r1, c1, r2, c2, side)
    return cell


def export_garbage_to_excel(report, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Погрузка грязи"

    d = report.date
    end_col = S2_START + N_COLS - 1

    # ── Строки 1-2: Заголовок ─────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=end_col)
    _c(ws, 1, 1,
       f'ПОГРУЗКА ГРЯЗИ  {d.day:02d} {MONTHS_RU[d.month]} {d.year} года',
       FNT_TITLE, A_CENTER)

    # ── Строки 3-5: шапка ─────────────────────────────────────────────────
    # A3:B5 — «Организация»
    _merge_box(ws, 3, 1, 5, 2, font=FNT_LABEL, align=A_CENTER, side=MEDIUM)

    # 1 смена / 2 смена
    _merge_box(ws, 3, S1_START, 3, S1_START + N_COLS - 1,
               value='1 смена', font=FNT_TITLE, align=A_CENTER, side=MEDIUM)
    _merge_box(ws, 3, S2_START, 3, S2_START + N_COLS - 1,
               value='2 смена', font=FNT_TITLE, align=A_CENTER, side=MEDIUM)

    # Группы (строка 4, одиночные — строки 4-5)
    single_keys = {grp_keys[0] for _, grp_keys in COL_GROUPS if len(grp_keys) == 1}

    for grp_name, grp_keys in COL_GROUPS:
        idxs = [KEY_IDX[k] for k in grp_keys if k in KEY_IDX]
        mn, mx = min(idxs), max(idxs)
        for base in (S1_START, S2_START):
            gs, ge = base + mn, base + mx
            if mn == mx:
                _merge_box(ws, 4, gs, 5, gs, value=grp_name,
                           font=FNT_GROUP, align=A_WRAP, side=MEDIUM)
            else:
                _merge_box(ws, 4, gs, 4, ge, value=grp_name,
                           font=FNT_GROUP, align=A_WRAP, side=MEDIUM)

    # Метки столбцов (строка 5)
    for i, (k, label) in enumerate(COL_ORDER):
        if k in single_keys:
            continue
        _merge_box(ws, 5, S1_START + i, 5, S1_START + i,
                   value=label, font=FNT_LABEL, align=A_WRAP, side=MEDIUM)
        _merge_box(ws, 5, S2_START + i, 5, S2_START + i,
                   value=label, font=FNT_LABEL, align=A_WRAP, side=MEDIUM)

    # ── Ширины / высоты ───────────────────────────────────────────────────
    ws.column_dimensions[get_column_letter(1)].width = 30
    ws.column_dimensions[get_column_letter(2)].width = 4
    for i, (k, _) in enumerate(COL_ORDER):
        if k == 'street':
            w = 15
        elif k in ('pesh_ogr', 'pesh_ogr_och', 'a_dorog', 'trot', 'dorog_och', 'trot_och'):
            w = 7
        else:
            w = 6
        ws.column_dimensions[get_column_letter(S1_START + i)].width = w
        ws.column_dimensions[get_column_letter(S2_START + i)].width = w

    ws.row_dimensions[1].height = 12.75
    ws.row_dimensions[2].height = 12.8
    ws.row_dimensions[3].height = 12.75
    ws.row_dimensions[4].height = 18.9
    ws.row_dimensions[5].height = 39.15

    # ── Данные ────────────────────────────────────────────────────────────
    DATA_FIRST = 6
    cur_row    = DATA_FIRST
    totals     = {k: {'s1': 0.0, 's2': 0.0} for k in NUMERIC_KEYS}

    # Группируем строки по организации, чтобы правильно выставить rowspan col A
    # row_data содержит список dict с ключами: org, district, entries
    # Сначала вычислим spans

    # Собираем блоки: список (org, [(district, entries), ...])
    org_blocks = {}   # org_id -> {'org': org, 'districts': [(district, entries)]}
    org_order  = []
    for rd in rows:
        oid = rd['organization'].id
        if oid not in org_blocks:
            org_blocks[oid] = {'org': rd['organization'], 'districts': []}
            org_order.append(oid)
        org_blocks[oid]['districts'].append((rd['district'], rd['entries']))

    for oid in org_order:
        blk = org_blocks[oid]
        org = blk['org']
        districts = blk['districts']  # list of (district, entries)

        # Считаем полный rowspan для col A
        total_rows = sum(max(len(entries), 1) for _, entries in districts)

        org_start_row = cur_row
        first_dist = True

        for district, entries in districts:
            # Если записей нет — выводим 1 пустую строку
            if not entries:
                entries_to_show = [None]
            else:
                entries_to_show = entries

            row_span = len(entries_to_show)
            dist_start = cur_row

            for ei, entry in enumerate(entries_to_show):
                ws.row_dimensions[cur_row].height = 11.25

                # Колонка A: имя организации (только на первой строке первого района)
                if first_dist and ei == 0:
                    if org.has_sub_rows:
                        # A: только имя, span на все строки всех районов
                        _merge_box(ws, cur_row, 1, cur_row + total_rows - 1, 1,
                                   value=org.name, font=FNT_ORG, align=A_WRAP)
                    else:
                        # A:B объединены, span на все строки
                        _merge_box(ws, cur_row, 1, cur_row + total_rows - 1, 2,
                                   value=org.name, font=FNT_ORG, align=A_WRAP)

                # Колонка B: район (только для has_sub_rows, span на строки этого района)
                if org.has_sub_rows and ei == 0:
                    _merge_box(ws, cur_row, 2, cur_row + row_span - 1, 2,
                               value=district, font=FNT_ORG, align=A_CENTER)

                # Данные
                for i, (k, _) in enumerate(COL_ORDER):
                    v1 = getattr(entry, f'{k}_1', None) if entry else None
                    v2 = getattr(entry, f'{k}_2', None) if entry else None

                    c1 = _c(ws, cur_row, S1_START + i, font=FNT_DATA,
                            align=A_LEFT if k == 'street' else A_CENTER, border=B_THIN)
                    c2 = _c(ws, cur_row, S2_START + i, font=FNT_DATA,
                            align=A_LEFT if k == 'street' else A_CENTER, border=B_THIN)

                    if k == 'street':
                        c1.value = v1 or ''
                        c2.value = v2 or ''
                    else:
                        # Карманы и парковки объединены в одно значение
                        if k == 'karmany':
                            p1 = getattr(entry, 'parkovok_1', None) if entry else None
                            p2 = getattr(entry, 'parkovok_2', None) if entry else None
                            val1 = (float(v1) if v1 is not None else 0.0) + (float(p1) if p1 is not None else 0.0)
                            val2 = (float(v2) if v2 is not None else 0.0) + (float(p2) if p2 is not None else 0.0)
                            val1 = val1 if val1 != 0 else None
                            val2 = val2 if val2 != 0 else None
                        else:
                            val1 = float(v1) if v1 is not None else None
                            val2 = float(v2) if v2 is not None else None
                        c1.value = val1
                        c2.value = val2
                        if val1: totals[k]['s1'] += val1
                        if val2: totals[k]['s2'] += val2

                cur_row += 1
            first_dist = False

    DATA_LAST = max(cur_row - 1, DATA_FIRST)

    # ── ИТОГО ─────────────────────────────────────────────────────────────
    итого = cur_row
    ws.row_dimensions[итого].height = 13

    _merge_box(ws, итого, 1, итого, 2, value='ИТОГО',
               font=FNT_TOTAL, align=A_CENTER)

    for i, (k, _) in enumerate(COL_ORDER):
        l1 = get_column_letter(S1_START + i)
        l2 = get_column_letter(S2_START + i)

        c1 = _c(ws, итого, S1_START + i,
                font=FNT_TOTAL, align=A_CENTER, border=B_THIN)
        c2 = _c(ws, итого, S2_START + i,
                font=FNT_TOTAL, align=A_CENTER, border=B_THIN)

        if k != 'street':
            c1.value = f'=SUM({l1}{DATA_FIRST}:{l1}{DATA_LAST})'
            c2.value = f'=SUM({l2}{DATA_FIRST}:{l2}{DATA_LAST})'

    # ── Сводная мини-таблица ───────────────────────────────────────────────
    sum_start = итого + 3

    def ref2(key):
        if key == 'karmany_parkovok':
            l1a = get_column_letter(S1_START + KEY_IDX['karmany'])
            l2a = get_column_letter(S2_START + KEY_IDX['karmany'])
            return f'={l1a}{итого}+{l2a}{итого}'
        idx = KEY_IDX.get(key)
        if idx is None:
            return None
        l1 = get_column_letter(S1_START + idx)
        l2 = get_column_letter(S2_START + idx)
        return f'={l1}{итого}+{l2}{итого}'

    left_summary = [
        ('Мойка а/дорог',          'км',    'a_dorog'),
        ('Мойка тротуаров',         'км',    'trot'),
        ('Мойка ООТ',               'шт',    'oot_wash'),
        ('Мойка карманов и парковок', 'шт', 'karmany_parkovok'),
        ('Мойка ДЗ',                'шт',    'znak'),
        ('Мойка остр/б-ти',         'шт',    'ostr'),
        ('Мойка пеш. Огр-й 2 гр.', 'м.п.',  'pesh_ogr'),
        ('Мойка волны',             'пог.м', 'volna'),
        ('Мойка джерси',            'пог.м', 'jersey'),
    ]
    right_summary = [
        ('Очищено дорог',           'км',    'dorog_och'),
        ('Очищено тротуаров',       'км',    'trot_och'),
        ('Очищено ООТ',             'шт',    'oot'),
        ('Очищено парковок',        'шт.',   'parkings'),
        ('Очищено остр/б-ти',       'шт',    'ostr_b'),
        ('Очищено пеш. переходов',  'м.п.',  'pesh_ogr_och'),
        ('Ветки',                   'м3',    'vetki_m3'),
    ]

    for i, (lbl, unit, key) in enumerate(left_summary):
        r = sum_start + i
        _c(ws, r, 1, lbl,  FNT_SUM)
        _c(ws, r, 2, unit, FNT_SUM)
        f = ref2(key)
        if f:
            _c(ws, r, 3, f, FNT_SUM)

    rc = 10
    for i, (lbl, unit, key) in enumerate(right_summary):
        r = sum_start + i
        _c(ws, r, rc,     lbl,  FNT_SUM)
        _c(ws, r, rc + 1, unit, FNT_SUM)
        f = ref2(key)
        if f:
            _c(ws, r, rc + 2, f, FNT_SUM)

    ws.freeze_panes = ws.cell(row=6, column=3)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output
