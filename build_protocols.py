"""
build_protocols.py

Один файл на КОД дивизиона (FT.xlsx, SP.xlsx, FJR.xlsx, SK.xlsx, ...),
внутри — лист на каждый номерной дивизион (FT-1, FT-2, SP-11a, ...)
плюс пустой лист-шаблон с именем "FT-", "SP-", "FJR-", "SK-", ...

Правила записи (данные с 8-й строки):
  - группа A (FJR, FC, FT, FCW, FTW, FI):
        B=ФИО, K=Кю/Гып/Дан, L=Пояс, M=Возраст, N=Студия, O=Город
  - группа B (SP, SC):
        B=ФИО, D=Кю/Гып/Дан, E=Пояс, F=Возраст, G=Вес, H=Студия, I=Город
  - SK:
        B=ФИО, C=Студия, D=Возраст
  - на каждом листе в объединённой A3:B4 — название дивизиона
    (для FJR — с названием в скобках, как в таблице участников)
  - листы сортируются по номеру (FT-, FT-1, FT-2, ..., FT-10, FT-11a, ...)

Установка:
    pip install openpyxl

Пример запуска без дополнительных параметров:
    python3 build_protocols.py

Основные настройки задаются переменными DEFAULT_* в разделе КОНФИГ.
Флаги командной строки остаются необязательными и переопределяют эти значения.
"""

import argparse
import re
from pathlib import Path
from copy import copy

import openpyxl
from openpyxl.utils import range_boundaries, column_index_from_string


# ---------------------------------------------------------------------------
# КОНФИГ
# ---------------------------------------------------------------------------

# Пути запуска по умолчанию (относительные пути считаются от папки скрипта)
BASE_DIR = Path(__file__).parent

DEFAULT_PARTICIPANTS = BASE_DIR / "data" / "Таблица участников.xlsx"
DEFAULT_TEMPLATES = BASE_DIR / "templates" / "protocols"
DEFAULT_OUT = BASE_DIR / "output" / "protocols"
DEFAULT_TEMPLATE_SHEET = None

PARTICIPANTS_SHEET = "Общая"

COL_NAME   = "ФИО"
COL_STUDIO = "Студия"
COL_BELT   = "Пояс"
COL_KYU    = "Кю/Гып/Дан"
COL_BIRTH  = "Дата рождения"
COL_AGE    = "Возраст"
COL_WEIGHT = "Вес"
COL_PAY    = "Оплата"
COL_SUM    = "Сумма"
COL_BRAC   = "Браслет"
COL_COMM   = "Комментарий"
COL_CITY   = "Город"

COL_FC_MUSIC  = "FC Музыка"
COL_FCW_MUSIC = "FCW Музыка"
COL_FT_KATA   = "FT Ката"
COL_FTW_KATA  = "FTW Ката"
COL_FI_KATA   = "FI Ката"

DIVISION_COLUMNS = [
    "FJR", "FC", "FT", "FCW", "FTW",
    "FI", "SP", "SC", "SK", "ST", "SD", "BP",
]

# "FT-3", "SC-11a", "FJR-23 (Jungyee)"
DIVISION_RE = re.compile(r"^\s*([A-Z]{2,3})\s*-\s*([0-9]+[a-zA-Z]?)\s*(\(.*\))?\s*$")

DATA_START_ROW = 8

FIELD_MAP_GROUP_A = {   # FJR, FC, FT, FCW, FTW, FI
    "name":   "B",
    "kyu":    "K",
    "belt":   "L",
    "age":    "M",
    "studio": "N",
    "city":   "O",
}

FIELD_MAP_GROUP_B = {   # SP, SC
    "name":   "B",
    "kyu":    "D",
    "belt":   "E",
    "age":    "F",
    "weight": "G",
    "studio": "H",
    "city":   "I",
}

FIELD_MAP_SK = {        # SK
    "name":   "B",
    "studio": "C",
    "age":    "D",
}

FIELD_MAP_FC_FCW = {    # FC, FCW
    "name":   "B",
    "kyu":    "L",
    "belt":   "M",
    "age":    "N",
    "studio": "O",
    "city":   "P",
}

# Переопределения по коду (приоритет выше групп)
FIELD_MAP_BY_CODE = {
    "SK": FIELD_MAP_SK,
    "BP": FIELD_MAP_SK,
    "FC": FIELD_MAP_FC_FCW,
    "FCW": FIELD_MAP_FC_FCW,
}

GROUPS = {
    "A": {"FJR", "FC", "FT", "FCW", "FTW", "FI"},
    "B": {"SP", "SC"},
}

SKIP_DIVISIONS = set()

TITLE_CELL = "A3:B4"


# ---------------------------------------------------------------------------
# УЧАСТНИКИ
# ---------------------------------------------------------------------------

def load_participants(path: Path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[PARTICIPANTS_SHEET]
    headers = [c.value for c in ws[1]]
    header_map = {str(h).strip(): i for i, h in enumerate(headers, start=1) if h}
    return ws, header_map


def get_by_header(ws, row, header_map, col_name):
    idx = header_map.get(col_name)
    if idx is None:
        normalized_name = str(col_name).strip().casefold()
        normalized_map = {
            str(header).strip().casefold(): index
            for header, index in header_map.items()
        }
        idx = normalized_map.get(normalized_name)
    return ws.cell(row=row, column=idx).value if idx else None


def is_true(value):
    if value is True:
        return True
    if isinstance(value, (int, float)):
        return value == 1
    if isinstance(value, str):
        return value.strip().casefold() in {"true", "yes", "да", "1", "истина"}
    return False


def row_to_participant(ws, row, header_map):
    name = get_by_header(ws, row, header_map, COL_NAME)
    if not name or not isinstance(name, str) or not name.strip() or name.strip().startswith("="):
        return None

    # {sheet_name: display_title}
    divisions = {}
    for div in DIVISION_COLUMNS:
        val = get_by_header(ws, row, header_map, div)
        if val is None or str(val).strip() == "":
            continue
        m = DIVISION_RE.match(str(val))
        if not m:
            continue
        code, number, bracket = m.group(1), m.group(2), m.group(3) or ""
        sheet_name = f"{code}-{number}"
        display = f"{code}-{number}{(' ' + bracket.strip()) if bracket else ''}"
        divisions.setdefault(sheet_name, display)

    if not divisions:
        return None

    return {
        "name":     name.strip(),
        "studio":   get_by_header(ws, row, header_map, COL_STUDIO),
        "belt":     get_by_header(ws, row, header_map, COL_BELT),
        "kyu":      get_by_header(ws, row, header_map, COL_KYU),
        "birth":    get_by_header(ws, row, header_map, COL_BIRTH),
        "age":      get_by_header(ws, row, header_map, COL_AGE),
        "weight":   get_by_header(ws, row, header_map, COL_WEIGHT),
        "pay":      get_by_header(ws, row, header_map, COL_PAY),
        "sum":      get_by_header(ws, row, header_map, COL_SUM),
        "bracelet": get_by_header(ws, row, header_map, COL_BRAC),
        "comment":  get_by_header(ws, row, header_map, COL_COMM),
        "city":     get_by_header(ws, row, header_map, COL_CITY),
        "fc_music": get_by_header(ws, row, header_map, COL_FC_MUSIC),
        "fcw_music": get_by_header(ws, row, header_map, COL_FCW_MUSIC),
        "ft_kata": get_by_header(ws, row, header_map, COL_FT_KATA),
        "ftw_kata": get_by_header(ws, row, header_map, COL_FTW_KATA),
        "fi_kata": get_by_header(ws, row, header_map, COL_FI_KATA),
        "divisions": divisions,
    }


def collect_participants(ws, header_map):
    out = []
    for r in range(2, ws.max_row + 1):
        p = row_to_participant(ws, r, header_map)
        if p:
            out.append(p)
    return out


# ---------------------------------------------------------------------------
# MERGED-ЯЧЕЙКИ / ЗАГОЛОВОК
# ---------------------------------------------------------------------------

def service_block_range(ws):
    """Возвращает диапазон служебных строк: подписи и нижние линии."""
    code_match = re.match(r"^([A-Z]{2,3})-", ws.title)
    code = code_match.group(1) if code_match else ""
    if code == "SK":
        return 35, 38
    return 33, 38


def unmerge_data_area(ws, data_start_row: int):
    service_start, service_end = service_block_range(ws)
    to_unmerge = []
    for mr in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = range_boundaries(str(mr))
        overlaps_service_block = not (max_row < service_start or min_row > service_end)
        if max_row >= data_start_row and not overlaps_service_block:
            to_unmerge.append((str(mr), min_row, min_col))

    for rng_str, top_row, top_col in to_unmerge:
        top_cell = ws.cell(row=top_row, column=top_col)
        saved_value = top_cell.value
        saved_style = {
            "font": copy(top_cell.font),
            "border": copy(top_cell.border),
            "fill": copy(top_cell.fill),
            "alignment": copy(top_cell.alignment),
            "number_format": top_cell.number_format,
            "protection": copy(top_cell.protection),
        }
        ws.unmerge_cells(rng_str)
        tl = ws.cell(row=top_row, column=top_col, value=saved_value)
        tl.font = saved_style["font"]
        tl.border = saved_style["border"]
        tl.fill = saved_style["fill"]
        tl.alignment = saved_style["alignment"]
        tl.number_format = saved_style["number_format"]
        tl.protection = saved_style["protection"]


def set_title(ws, title: str):
    """Пишет название в объединённую A3:B4 (объединяет, если ещё нет)."""
    has_merge = any(str(mr) == TITLE_CELL for mr in ws.merged_cells.ranges)
    if not has_merge:
        for mr in list(ws.merged_cells.ranges):
            if str(mr) == TITLE_CELL:
                continue
            min_col, min_row, max_col, max_row = range_boundaries(str(mr))
            if not (max_row < 3 or min_row > 4 or max_col < 1 or min_col > 2):
                ws.unmerge_cells(str(mr))
        try:
            ws.merge_cells(TITLE_CELL)
        except Exception:
            pass

    ws["A3"].value = title


def clear_data_area(ws, data_start_row: int):
    """Очищает данные участников, сохраняя номера, формулы и служебный блок."""
    service_start, service_end = service_block_range(ws)
    for r in range(data_start_row, ws.max_row + 1):
        if service_start <= r <= service_end:
            continue
        for c in range(2, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell, openpyxl.cell.cell.MergedCell):
                continue
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = None


# ---------------------------------------------------------------------------
# ЗАПИСЬ
# ---------------------------------------------------------------------------

def group_of(code: str) -> str:
    for g, codes in GROUPS.items():
        if code in codes:
            return g
    return "A"


def field_map_for(code: str) -> dict:
    if code in FIELD_MAP_BY_CODE:
        return FIELD_MAP_BY_CODE[code]
    return FIELD_MAP_GROUP_A if group_of(code) == "A" else FIELD_MAP_GROUP_B


def write_participant(ws, row_idx, p, code: str):
    fmap = field_map_for(code)
    values = {
        "name":   p["name"],
        "kyu":    p["kyu"],
        "belt":   p["belt"],
        "age":    p["age"],
        "weight": p["weight"],
        "studio": p["studio"],
        "city":   p["city"],
    }
    for field, col_letter in fmap.items():
        col_idx = column_index_from_string(col_letter)
        ws.cell(row=row_idx, column=col_idx, value=values.get(field))

    if code == "FC" and is_true(p.get("fc_music")):
        ws["C" + str(row_idx)] = "+"
    elif code == "FCW" and is_true(p.get("fcw_music")):
        ws["C" + str(row_idx)] = "+"

    kata_field = {
        "FT": "ft_kata",
        "FTW": "ftw_kata",
        "FI": "fi_kata",
    }.get(code)
    if kata_field:
        ws["P" + str(row_idx)] = p.get(kata_field)


# ---------------------------------------------------------------------------
# КОПИРОВАНИЕ ЛИСТА (внутри одной книги)
# ---------------------------------------------------------------------------

def copy_sheet_within(wb, src_ws, title):
    if title in wb.sheetnames:
        return wb[title]

    dst = wb.copy_worksheet(src_ws)
    dst.title = title

    for col, dim in src_ws.column_dimensions.items():
        dst.column_dimensions[col] = copy(dim)
    for r, dim in src_ws.row_dimensions.items():
        dst.row_dimensions[r] = copy(dim)

    return dst


def pick_template_sheet(wb, code: str, preferred):
    if preferred and preferred in wb.sheetnames:
        return wb[preferred]
    if code in wb.sheetnames:
        return wb[code]
    if len(wb.sheetnames) == 1:
        return wb[wb.sheetnames[0]]
    return wb.active


# ---------------------------------------------------------------------------
# СОРТИРОВКА ЛИСТОВ
# ---------------------------------------------------------------------------

def division_sort_key(sheet_name: str):
    """
    'FT-'    -> (0, 'FT', 0, '')
    'FT-1'   -> (1, 'FT', 1, '')
    'FT-10'  -> (1, 'FT', 10, '')
    'FT-11a' -> (1, 'FT', 11, 'a')
    """
    if sheet_name.endswith("-"):
        return (0, sheet_name.rstrip("-"), 0, "")

    m = re.match(r"^([A-Z]{2,3})-(\d+)([a-zA-Z]?)$", sheet_name)
    if m:
        code, num, suffix = m.group(1), int(m.group(2)), (m.group(3) or "").lower()
        return (1, code, num, suffix)

    return (2, sheet_name, 0, "")


# ---------------------------------------------------------------------------
# ГРУППИРОВКА
# ---------------------------------------------------------------------------

def group_by_code(participants):
    """
    by_code[code][sheet_name] = {"title": display_title, "rows": [p, ...]}
    """
    by_code = {}
    for p in participants:
        for sheet_name, display in p["divisions"].items():
            if sheet_name in SKIP_DIVISIONS:
                continue
            code = sheet_name.split("-")[0]
            slot = by_code.setdefault(code, {}).setdefault(
                sheet_name, {"title": display, "rows": []}
            )
            if not slot["title"]:
                slot["title"] = display
            slot["rows"].append(p)
    return by_code


# ---------------------------------------------------------------------------
# ОСНОВНОЙ СБОР
# ---------------------------------------------------------------------------

def build(participants, templates_dir: Path, out_dir: Path, template_sheet_name):
    out_dir.mkdir(parents=True, exist_ok=True)
    by_code = group_by_code(participants)

    for code, divisions in sorted(by_code.items()):
        tpl_path = templates_dir / f"{code}.xlsx"
        if not tpl_path.exists():
            print(f"!! Нет шаблона для {code}: {tpl_path} — пропускаю {list(divisions)}")
            continue

        wb = openpyxl.load_workbook(tpl_path)
        tpl_ws = pick_template_sheet(wb, code, template_sheet_name)
        template_sheet_title = tpl_ws.title

        # Удаляем служебные листы шаблона (например, «Разбиение на дивизионы»).
        for sheet in list(wb.worksheets):
            if sheet.title != template_sheet_title:
                del wb[sheet.title]

        # 1) Пустой лист-шаблон "FT-" / "SP-" / ...
        blank_name = f"{code}-"
        blank_ws = copy_sheet_within(wb, tpl_ws, blank_name)
        clear_data_area(blank_ws, DATA_START_ROW)
        unmerge_data_area(blank_ws, DATA_START_ROW)
        set_title(blank_ws, blank_name)

        # 2) Листы на каждый номерной дивизион
        for sheet_name, info in sorted(divisions.items()):
            items = info["rows"]
            ws = copy_sheet_within(wb, tpl_ws, sheet_name)
            clear_data_area(ws, DATA_START_ROW)
            unmerge_data_area(ws, DATA_START_ROW)

            row = DATA_START_ROW
            for p in items:
                write_participant(ws, row, p, code)
                row += 1

            set_title(ws, info["title"])
            print(f"{sheet_name}: {len(items)} участн. (title: {info['title']})")

        # 3) Удаляем исходный лист-шаблон
        if template_sheet_title in wb.sheetnames and template_sheet_title != blank_name:
            try:
                del wb[template_sheet_title]
            except Exception:
                pass

        # 4) Сортируем листы по номеру дивизиона
        wb._sheets = sorted(wb._sheets, key=lambda ws: division_sort_key(ws.title))

        if not wb.sheetnames:
            print(f"!! {code}: нет листов — пропускаю")
            continue

        wb.active = 0   # пустой "FT-"

        dst = out_dir / f"{code}.xlsx"
        wb.save(dst)
        print(f"-> {dst} (листов: {len(wb.sheetnames)})")


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--participants", default=DEFAULT_PARTICIPANTS, type=Path)
    ap.add_argument("--templates", default=DEFAULT_TEMPLATES, type=Path)
    ap.add_argument("--out", default=DEFAULT_OUT, type=Path)
    ap.add_argument("--template-sheet", default=DEFAULT_TEMPLATE_SHEET)
    args = ap.parse_args()

    script_dir = Path(__file__).resolve().parent

    participants_path = args.participants
    templates_path = args.templates
    out_path = args.out

    if not participants_path.is_absolute():
        participants_path = script_dir / participants_path
    if not templates_path.is_absolute():
        templates_path = script_dir / templates_path
    if not out_path.is_absolute():
        out_path = script_dir / out_path

    ws_part, header_map = load_participants(participants_path)
    participants = collect_participants(ws_part, header_map)
    print(f"Участников с дивизионами: {len(participants)}")

    build(participants, templates_path, out_path, args.template_sheet)


if __name__ == "__main__":
    main()
    