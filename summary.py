import sys

import json
from pathlib import Path

import pandas as pd

from openpyxl import load_workbook
from openpyxl.styles import Border, Side

# Конфиг
# =========================
BASE_DIR = Path(__file__).parent

SOURCE_FILE = BASE_DIR / "data" / "Общая заявка.xlsx"
DIVISIONS_FILE = BASE_DIR / "templates" / "divisions.json"

OUTPUT_FILE = BASE_DIR / "data" / "Таблица участников.xlsx"
SD_FILE = BASE_DIR / "data" / "SD.xlsx"
ST_FILE = BASE_DIR / "data" / "ST.xlsx"

DIV_ERRORS_FILE = BASE_DIR / "errors" / "div_errors.txt"
SD_DIV_ERRORS_FILE = BASE_DIR / "errors" / "sd_errors.txt"

# Колонки таблиц и дивизионов
# =========================
INPUT = {
    "NAME": "ФИО",
    "SEX": "Пол",
    "STUDIO": "Студия",
    "CITY": "Город",
    "BELT": "Пояс",
    "GRADE": "Кю/Гып/Дан",
    "BIRTH_DATE": "Дата рождения",
    "AGE": "Возраст",
    "WEIGHT": "Вес",
    "COMMENT": "Комментарий",
    "CONSENT": "Согласие",
    "PAYMENT": "Оплата",
    "AMOUNT": "Сумма"
}


DIVISION_COLUMNS = [
    "FJR",
    "FC",
    "FT",
    "FCW",
    "FTW",
    "FI",
    "SP",
    "SC",
    "SK",
    "ST",
    "BP",
    "SD"
]


OUTPUT_COLUMNS = [
    "ФИО",
    "Браслет",
    "Согласие",
    "Оплата",
    "Сумма",
    "Список дивизионов",
    "Студия",
    "Пол",
    "Пояс",
    "Возраст",
    "Вес",
    "Город",
    "Кю/Гып/Дан",
    "Дата рождения",
    "Комментарий",
    "FJR",
    "FC",
    "FT",
    "FCW",
    "FTW",
    "FI",
    "SP",
    "SC",
    "SK",
    "ST",
    "SD",
    "BP",
    "FC Музыка",
    "FCW Музыка",
    "FT Ката",
    "FTW Ката",
    "FI Ката"
]


# Загрузка данных
# =========================
def check_structure():
    """Проверяет наличие необходимых файлов и папок"""
    for directory in (
        BASE_DIR / "data",
        BASE_DIR / "errors",
        BASE_DIR / "output",
        BASE_DIR / "output" / "protocols"
    ):
        if not directory.exists():
            directory.mkdir(parents=True)
            print(
                f"Создана папка: {BASE_DIR / directory}"
            )

    required_files = (
        SOURCE_FILE,
        DIVISIONS_FILE
    )

    for file in required_files:
        if not file.exists():
            print(
                f"Ошибка: не найден файл "
                f"{clean_path(file)}."
            )
            sys.exit(1)


def load_rules():
    """Загружает правила дивизионов из divisions.json"""
    with DIVISIONS_FILE.open(encoding="utf-8") as f:
        return json.load(f)


def load_source():
    """Загружает входную таблицу и удаляет пустые строки"""
    df = pd.read_excel(SOURCE_FILE)

    df.columns = df.columns.str.strip()

    # Фильтрация строк с пустым именем, но значениями в дивизионах 
    df = df[df[INPUT["NAME"]].notna()]

    return df


# Вспомогательные функции
# =========================
def clean_path(path):
    """Возвращает частичный путь (папка/файл)"""
    return path.relative_to(BASE_DIR).as_posix()


def clean(value):
    """Преобразует значение ячейки в строку без лишних пробелов"""
    if pd.isna(value):
        return ""
    return str(value).strip()


def cell_has_participation(value):
    """Определяет, выбран ли конкретный дивизион"""
    if pd.isna(value):
        return False

    if isinstance(value, bool):
        return value

    text = clean(value).lower()

    return text not in {
        "",
        "false",
        "0",
        "нет",
    }


def in_range(value, limits):
    """Проверяет попадание значения в диапазон"""
    if limits is None:
        return True

    if value == "" or value is None:
        return False

    if type(value) == float:
        value = int(value)

    minimum = limits.get("min")
    maximum = limits.get("max")

    if minimum is not None and value < minimum:
        return False

    if maximum is not None and value > maximum:
        return False

    return True


def extract_div_form(value):
    """Извлекает название ката из ячейки заявочной таблицы"""
    text = clean(value)

    if text.lower() in {"true", "false"}:
        return ""

    return text


def extract_div_name(division):
    """Извлекает название формы FJR из имени дивизиона в правилах divisions.json"""
    if "(" not in division:
        return ""

    return division.split("(")[1].replace(")", "").strip()


def extract_music(value):
    """Возвращает признак наличия музыки для FC/FCW"""
    text = clean(value).lower()

    if text == "а - музыка":
        return True

    if text == "б - без музыки":
        return False

    return ""


def build_division_list(participant):
    """Формирует строку со списком дивизионов через пробел."""
    result = []

    for value in participant["divisions"].values():
        if value:
            result.append(
                value.split()[0]
                if "FJR" in value
                else value
            )

    return " ".join(result)


# Создание сущности участника
# =========================
def build_participant(row):
    """Создает объект участника из строки таблицы"""
    return {
        "fio": clean(row[INPUT["NAME"]]),

        "gender": clean(row[INPUT["SEX"]]),
        "studio": clean(row[INPUT["STUDIO"]]),
        "city": clean(row[INPUT["CITY"]]),

        "belt": clean(row[INPUT["BELT"]]),
        "grade": clean(row[INPUT["GRADE"]]),

        "age": int(row[INPUT["AGE"]]),
        "birth_date": row[INPUT["BIRTH_DATE"]].strftime("%d.%m.%Y"),
        "weight": (
            float(row[INPUT["WEIGHT"]])
            if not pd.isna(row[INPUT["WEIGHT"]])
            else None
        ),

        #"bracelet": "",
        "consent": clean(row[INPUT["CONSENT"]]),
        "payment": clean(row[INPUT["PAYMENT"]]),
        "amount": float(clean(row[INPUT["AMOUNT"]])),
        
        "comment": clean(row[INPUT["COMMENT"]]),

        "divisions": {column: "" for column in DIVISION_COLUMNS}, 

        "fc_music": extract_music(row["FC"]),
        "fcw_music": extract_music(row["FCW"]),

        "ft_form": clean(row["FT"]),
        "ftw_form": clean(row["FTW"]),
        "fi_form": clean(row["FI"]),

        "sd_partner": clean(row["SD"])
    }


# Поиск нужных дивизионов
# =========================
def matches_rule(rule, participant, fjr_form=None):
    """Проверяет соответствие участника правилу дивизиона"""
    if not in_range(participant["age"], rule.get("age")):
        return False

    level = rule.get("level")
    if level is not None and participant["grade"] not in level:
        return False

    gender = rule.get("gender")
    if gender is not None and participant["gender"] != gender:
        return False

    weight = rule.get("weight")
    if not in_range(participant["weight"], weight):
        return False

    if fjr_form is not None:
        if extract_div_name(rule["division"]) != fjr_form:
            return False

    return True


def find_division(discipline, participant, value, rules):
    """Подбирает дивизион для участника в выбранной дисциплине"""
    discipline_rules = rules.get(discipline, [])

    # Для FJR нужно достать имя формы из заявочной таблицы
    fjr_form = None
    if discipline == "FJR":
        fjr_form = extract_div_form(value)

    # SD назначается только по факту заполненного поля
    if discipline == "SD":
        if cell_has_participation(value):
            return discipline_rules[0]["division"]

        return None

    for rule in discipline_rules:
        if matches_rule(rule, participant, fjr_form):
            return rule["division"]

    return None


# Присвоение дивизионов
# =========================
def assign_divisions(participant, row, rules, errors):
    """Назначает участнику дивизионы по всем выбранным дисциплинам"""
    for discipline in DIVISION_COLUMNS:

        value = row[discipline]

        if not cell_has_participation(value):
            continue

        division = find_division(
            discipline,
            participant,
            value,
            rules
        )

        if division is None:
            errors.append({
                "participant": participant,
                "discipline": discipline,
                "value": value
            })
            continue

        participant["divisions"][discipline] = division


# Итоговая таблица
# =========================
def participant_to_row(participant):
    """Преобразует участника в строку выходной таблицы"""
    row = {
        "ФИО": participant["fio"],

        "Браслет": "",
        "Согласие": participant["consent"],
        "Оплата": participant["payment"],
        "Сумма": participant["amount"],
        
        "Список дивизионов": build_division_list(participant),

        "Студия": participant["studio"],
        "Пол": participant["gender"],
        "Пояс": participant["belt"],

        "Возраст": participant["age"],
        "Вес": participant["weight"],

        "Город": participant["city"],
        "Кю/Гып/Дан": participant["grade"],
        "Дата рождения": participant["birth_date"],
        "Комментарий": participant["comment"],
    }

    for discipline in DIVISION_COLUMNS:
        row[discipline] = participant["divisions"][discipline]

    row["FC Музыка"] = participant["fc_music"]
    row["FCW Музыка"] = participant["fcw_music"]

    row["FC Музыка"] = participant["fc_music"]
    row["FCW Музыка"] = participant["fcw_music"]

    row["FT Ката"] = participant["ft_form"]
    row["FTW Ката"] = participant["ftw_form"]
    row["FI Ката"] = participant["fi_form"]

    return row


def build_output_table(participants):
    """Формирует итоговую таблицу участников"""
    rows = [
        participant_to_row(participant)
        for participant in participants
    ]

    return pd.DataFrame(
        rows,
        columns=OUTPUT_COLUMNS
    )


# Обработка участников
# =========================
def process_participants(df, rules):
    """Обрабатывает всех участников входной таблицы"""
    participants = []
    errors = []

    for _, row in df.iterrows():

        participant = build_participant(row)

        assign_divisions(
            participant,
            row,
            rules,
            errors
        )

        participants.append(participant)

    return participants, errors


# Обработка пар дивизиона SD
# =========================
def parse_sd_partners(value):
    """Возвращает список партнеров, указанных в поле SD"""
    if not value:
        return []

    return [
        partner.strip()
        for partner in str(value).split(",")
        if partner.strip()
    ]


def build_sd_pairs(participants):
    """Формирует список SD-пар и список ошибок"""
    pairs = []
    errors = []

    participants_by_name = {
        participant["fio"]: participant
        for participant in participants
    }

    created_pairs = set()

    # Сохраняем разобранные SD-поля, чтобы не парсить одно и то же много раз
    sd_partners = {
        participant["fio"]: parse_sd_partners(
            participant.get("sd_partner", "")
        )
        for participant in participants
    }

    for participant in participants:

        participant_name = participant["fio"]

        partners = sd_partners.get(
            participant_name,
            []
        )

        for partner_name in partners:

            # Проверка существования партнера
            partner = participants_by_name.get(partner_name)

            if not partner:
                errors.append({
                    "participant": participant_name,
                    "error": "партнер не найден",
                    "value": partner_name
                })
                continue


            # Проверка обратного указания
            partner_partners = sd_partners.get(
                partner_name,
                []
            )

            if participant_name not in partner_partners:
                errors.append({
                    "participant": participant_name,
                    "error": (
                        f"партнер не указал его в своем поле SD"
                    ),
                    "value": partner_name
                })
                continue


            # Защита от дубликатов
            pair_key = tuple(
                sorted(
                    [
                        participant_name,
                        partner_name
                    ]
                )
            )

            if pair_key in created_pairs:
                continue

            created_pairs.add(pair_key)

            pairs.append(
                (participant,partner)
            )


    return pairs, errors


# Сохранение результата
# =========================
def save_result(participants):
    """Сохраняет итоговую таблицу участников"""
    result = build_output_table(participants)

    if OUTPUT_FILE.exists():
        while True:
            print(
                "Файл data/Таблица участников.xlsx уже существует. "
                "Перезаписать его (Y) или остановить скрипт (n)?"
            )

            answer = input().strip().lower()

            if answer == "y":
                break
            elif answer == "n":
                print(
                    "Скрипт остановлен. Файл не изменен."
                )
                sys.exit(0)
            else:
                print(
                    f'Ответ "{answer}" не обработан. '
                    "Введите Y или N."
                )

    try:
        result.to_excel(
            OUTPUT_FILE,
            sheet_name="Общая",
            index=False
        )

    except PermissionError:
        print(
            "Ошибка: невозможно сохранить файл "
            "Таблица участников.xlsx."
        )
        print(
            "Проверьте, что файл не открыт в Excel."
        )
        sys.exit(1)


def save_sd_pairs(pairs):
    """Сохраняет список SD-пар в SD.xlsx"""
    rows = []

    for participant_1, participant_2 in pairs:
        for participant in (participant_1, participant_2):
            rows.append({
                "ФИО": participant["fio"],
                "Студия": participant["studio"],
                "Пояс": participant["belt"],
                "Кю/Гып/Дан": participant["grade"],
                "Возраст": participant["age"]
            })

    df = pd.DataFrame(rows)

    df.to_excel(
        SD_FILE,
        index=False
    )

    workbook = load_workbook(SD_FILE)
    worksheet = workbook.active

    thick_border = Border(
        bottom=Side(style="thick")
    )

    for row in range(1, worksheet.max_row + 2, 2):
        for cell in worksheet[row]:
            cell.border = thick_border

    workbook.save(SD_FILE)


def save_st_participants(participants):
    """Сохраняет участников дисциплины ST в ST.xlsx"""
    rows = []

    for participant in participants:
        if participant["divisions"]["ST"]:
            rows.append({
                "ФИО": participant["fio"],
                "Капитан": "",
                "Студия": participant["studio"],
                "Команда": "",
                "Пояс": participant["belt"],
                "Возраст": participant["age"]
            })

    df = pd.DataFrame(
        rows,
        columns=[
            "ФИО",
            "Капитан",
            "Студия",
            "Команда",
            "Пояс",
            "Возраст"
        ]
    )

    df.to_excel(
        ST_FILE,
        index=False
    )


def save_errors(errors):
    """Сохраняет ошибки определения дивизионов"""
    with DIV_ERRORS_FILE.open(
        "w",
        encoding="utf-8"
    ) as file:

        for error in errors:
            participant = error["participant"]

            file.write(
                f"{participant['fio']} | "
                f"пояс: {participant['belt']} | "
                f"кю/гып/дан: {participant['grade']} | "
                f"возраст: {participant['age']} | "
                f"вес: {participant['weight']} | "
                f"пол: {participant['gender']} | "
                f"категория: {error['discipline']} | "
                f"значение: {error['value']}\n"
            )


def save_sd_errors(errors):
    """Сохраняет ошибки формирования SD-пар"""
    with SD_DIV_ERRORS_FILE.open(
        "w",
        encoding="utf-8"
    ) as file:

        for error in errors:

            file.write(
                f"{error['participant']} | "
                f"{error['error']}: "
                f"{error['value']}\n"
            )


# Main
# =========================
def main():
    check_structure()

    rules = load_rules()

    source = load_source()

    participants, errors = process_participants(
        source,
        rules
    )

    save_result(participants)

    print(
        f"Обработано участников: {len(participants)}\n  Результаты записаны в {clean_path(OUTPUT_FILE)}"
    )

    sd_pairs, sd_errors = build_sd_pairs(participants)
    save_sd_pairs(sd_pairs)
    print(f"  {clean_path(SD_FILE)}")

    save_st_participants(participants)
    print(f"  {clean_path(ST_FILE)}")

    if errors:
        save_errors(errors)

        print(
            f"\nНе удалось автоматически определить дивизионов: {len(errors)}"
        )

        for error in errors[:20]:
            participant = error["participant"]

            print(
                f"  {participant['fio']} | "
                f"пояс: {participant['belt']} | "
                f"кю/гып/дан: {participant['grade']} | "
                f"возраст: {participant['age']} | "
                f"вес: {participant['weight']} | "
                f"пол: {participant['gender']} | "
                f"категория: {error['discipline']} | "
                f"значение: {error['value']}"
            )

        print(
            f"Файл с ошибками записан: {clean_path(DIV_ERRORS_FILE)}"
        )
    else:
        print("Все дивизионы автоматически определены, ошибок нет.")

    if sd_errors:
        save_sd_errors(sd_errors)

        print(
            f"\nОшибок SD: {len(sd_errors)}\n   Файл ошибок SD записан: {clean_path(SD_DIV_ERRORS_FILE)}")
        


if __name__ == "__main__":
    main()
