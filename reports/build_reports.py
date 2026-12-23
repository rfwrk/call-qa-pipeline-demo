# -*- coding: utf-8 -*-
"""
build_reports.py — приёмка результатов из листов, меры и 4 отчёта.

Приёмка: листы книги заданий по шаблону имени, отсортированные по дате в имени;
колонки сопоставляются ПОЗИЦИОННО (A..O), как в табличной выгрузке; строки с
датой аудита внутри недели. Пустой «Триггер выявлен» -> «Нет» с предупреждением.
«Дата заказа» подтягивается из склада (вторая таблица orders).

Дефекты, которые нельзя повторять: подсчёт звонков по строкам категорий,
двойной счёт триггеров, пустой «Триггер выявлен» как известный, ключ,
зависящий от типа данных колонки.
"""

import os
import io
import re

import pandas as pd

from reports.week import MONTHS_GEN
from reports.ledger import LEDGER_COLUMNS, is_blank, norm_id

# канонические столбцы недели (позиционный контракт листа A..O)
POSITIONS = {
    0: "№", 1: "Дата аудита", 2: "Логин аудитора", 3: "ID звонка",
    4: "Категория нарушения", 5: "Триггер выявлен", 6: "Вид присутствия",
    7: "Триггер", 8: "Контекст триггера", 9: "Комментарий",
    10: "Техническое срабатывание", 11: "Слово, созвучное с триггером",
    12: "Тайм-код триггера", 13: "Сторона триггера",
    14: "Наличие транскрипции",
}

STRIP_COLUMNS = ["Логин аудитора", "Категория нарушения", "Триггер выявлен",
                 "Вид присутствия", "Контекст триггера", "Техническое срабатывание",
                 "Сторона триггера"]

CATEGORIES = [
    "Приветствие не по стандарту", "Сотрудник не представился", "Не названа компания",
    "Уточнение потребности пропущено", "Некорректное удержание (hold)",
    "Обещание, которого нет в регламенте", "Не зафиксирован итог звонка",
    "Грубая интонация", "Персональные данные озвучены лишний раз",
    "Завершение звонка без решения вопроса",
]

NOT_FOUND = "Триггеры в записи не найдены"

DYN_LABELS = ["Всего звонков (датасет)", "С нарушениями (датасет)",
              "Проверено аудитом (звонков)", "Строк проверок", "Плохая запись",
              "Триггер не выявлен", "Подтверждено", "На стороне оператора",
              "В контексте", "Вне контекста"]
DYN_LABELS += CATEGORIES


class Warnings:
    """Предупреждения: печать + накопление; STRICT останавливает прогон."""

    def __init__(self, strict=False):
        self.items = []
        self.strict = strict

    def __call__(self, msg):
        self.items.append(msg)
        print(f"! {msg}")
        if self.strict:
            raise RuntimeError("STRICT: " + msg)


# ---------------------------------------------------------------- приёмка
def pick_sheets(available: list, pattern: str) -> list:
    """Листы-задания по шаблону имени, отсортированные по дате в имени."""
    found = [s for s in available if re.match(pattern, str(s))]
    if not found:
        raise RuntimeError(f"по шаблону {pattern} ничего не найдено. Листы книги: {available}")
    found.sort(key=lambda s: pd.to_datetime(s.split("от")[-1].strip(), dayfirst=True))
    print(f"   листов с заданиями найдено: {len(found)} из {len(available)}")
    return found


def _by_position(df: pd.DataFrame) -> pd.DataFrame:
    """Заголовки в листе длинные и с особенностями — берём столбцы по позиции."""
    df = df.rename(columns={c: POSITIONS[i] for i, c in enumerate(df.columns) if i in POSITIONS})
    return df[[c for c in POSITIONS.values() if c in df.columns]]


def fetch_order_dates(cfg, ids: list) -> pd.DataFrame:
    """«Дата заказа» по ID звонка из второй таблицы склада (orders)."""
    import sqlite3
    from demo.config_default import resolve_path
    db_path = resolve_path(cfg["warehouse"]["db_path"])
    table = cfg["warehouse"].get("orders_table", "orders")
    if not ids:
        return pd.DataFrame(columns=["ID звонка", "Дата заказа"])
    conn = sqlite3.connect(f"file:{db_path.replace(chr(92), '/')}?mode=ro", uri=True)
    try:
        q = f"SELECT call_id, order_date FROM {table} WHERE call_id IN ({','.join('?' * len(ids))})"
        df = pd.read_sql_query(q, conn, params=[int(i) for i in ids])
    finally:
        conn.close()
    df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce").dt.normalize()
    return df.rename(columns={"call_id": "ID звонка", "order_date": "Дата заказа"}).drop_duplicates("ID звонка")


def add_branches(cfg, ledger, warn):
    """Дополняет проверки отчётными филиалами по справочнику и ID звонка."""
    import sqlite3
    from demo.config_default import resolve_path
    from demo.dictionary import load_dictionary

    db = resolve_path(cfg["warehouse"]["db_path"])
    with sqlite3.connect(f"file:{db.replace(chr(92), '/')}?mode=ro", uri=True) as conn:
        calls = pd.read_sql_query(
            f"SELECT call_id, branch FROM {cfg['warehouse'].get('table', 'calls')}", conn)
    dictionary = load_dictionary(cfg)
    branches = calls.merge(dictionary[["branch", "branch_report"]], on="branch", how="left")
    branches["Филиал"] = branches["branch_report"].fillna(branches["branch"])
    result = ledger.merge(branches[["call_id", "Филиал"]],
                          left_on="ID звонка", right_on="call_id", how="left", validate="many_to_one")
    if result["Филиал"].isna().any():
        warn("Для части проверок не найден филиал по ID звонка")
        result["Филиал"] = result["Филиал"].fillna("Не определён")
    return result.drop(columns="call_id")


def build_week_table(cfg, sheets_backend, week_from: str, week_to: str,
                     warn: Warnings) -> pd.DataFrame:
    """Приёмка: все листы-задания -> строки недели с датой заказа."""
    g = cfg["sheets"]
    from openpyxl import load_workbook
    from demo.config_default import resolve_path
    wb = load_workbook(resolve_path(g["workbook"]), read_only=True)
    names = wb.sheetnames
    wb.close()

    chosen = pick_sheets(names, g.get("sheet_pattern", r"^Задание от \d{2}\.\d{2}\.\d{4}$"))
    frames = []
    for name in chosen:
        df = _by_position(sheets_backend.read_sheet(name))
        df["_лист"] = name
        frames.append(df)
    raw_all = pd.concat(frames, ignore_index=True)

    df = raw_all.copy()
    df["Дата аудита"] = pd.to_datetime(df["Дата аудита"], errors="coerce", dayfirst=True).dt.normalize()
    df["ID звонка"] = norm_id(df["ID звонка"])

    total_raw = len(df)
    df = df[(df["Дата аудита"] >= pd.Timestamp(week_from)) &
            (df["Дата аудита"] <= pd.Timestamp(week_to))].copy()
    print(f"   строк всего {total_raw}, попало в неделю {len(df)}:")
    for name, n in df.groupby("_лист").size().sort_values(ascending=False).items():
        print(f"      {name}: {n}")
    if len(df) == 0:
        print("   ! ни одна строка не попала в отчётную неделю")

    for c in STRIP_COLUMNS:
        if c in df.columns:
            df[c] = df[c].where(df[c].isna(), df[c].astype(str).str.strip())
    df = df.replace("", pd.NA)

    # Пустой «Триггер выявлен» станет «Нет»; недозаполненная строка
    # молча посчиталась бы «триггер не выявлен» — предупреждаем.
    empty = df["Триггер выявлен"].isna()
    if empty.any():
        by_login = df[empty].groupby("Логин аудитора", dropna=False).size()
        ids = ", ".join(str(i) for i in df.loc[empty, "ID звонка"].head(5))
        warn(f"{int(empty.sum())} строк без отметки «Триггер выявлен» — посчитаются как «Нет». "
             f"По логинам: " + ", ".join(f"{k} {v}" for k, v in by_login.items())
             + f". ID: {ids}{' …' if empty.sum() > 5 else ''}")

    no_id = df["ID звонка"].isna()
    if no_id.any():
        warn(f"{int(no_id.sum())} строк с датой аудита, но без ID звонка")

    keys = df["ID звонка"].astype(str) + "|" + df["Категория нарушения"].astype(str).str.strip()
    dup = keys.duplicated(keep=False) & ~no_id
    if dup.any():
        warn(f"{int(dup.sum())} строк с повторяющимся ключом ID звонка + Категория: "
             + ", ".join(sorted(set(keys[dup].head(6)))))

    df["Контекст триггера"] = df["Контекст триггера"].fillna("Нет")
    df["Триггер выявлен"] = df["Триггер выявлен"].fillna("Нет")

    if len(df):
        dates = fetch_order_dates(cfg, df["ID звонка"].dropna().unique().tolist())
        df = df.merge(dates, on="ID звонка", how="left")
        no_date = df["Дата заказа"].isna() & df["ID звонка"].notna()
        if no_date.any():
            warn(f"{int(no_date.sum())} строк без даты заказа на складе — "
                 f"в «Динамику» они не попадут. ID: "
                 + ", ".join(str(i) for i in df.loc[no_date, "ID звонка"].head(5)))
    else:
        df["Дата заказа"] = pd.NaT

    df = df.sort_values(["Дата аудита", "Логин аудитора", "Категория нарушения"],
                        key=lambda c: c.map(lambda s: str(s).lower()) if c.dtype == object else c,
                        kind="stable").reset_index(drop=True)
    return df[[c for c in LEDGER_COLUMNS if c in df.columns]]


# ---------------------------------------------------------------- меры
def load_ledger(df: pd.DataFrame) -> pd.DataFrame:
    """Типы дат + вычислимый столбец «Подтверждение».

    «Полный» = вид присутствия «Полный» И техническое срабатывание «верно»
    И триггер выявлен (не «Нет»).
    """
    df = df.copy(deep=False)
    df["Дата аудита"] = pd.to_datetime(df["Дата аудита"], errors="coerce")
    df["Дата заказа"] = pd.to_datetime(df["Дата заказа"], errors="coerce")
    vid = df["Вид присутствия"]
    tech = df["Техническое срабатывание"]
    vyv = df["Триггер выявлен"]
    df["Подтверждение"] = ((vid == "Полный") & (tech == "верно") & (vyv != "Нет")).map(
        {True: "Полный", False: "НЕ Полный"})
    return df


def slice_period(df, col, d_from, d_to):
    return df.loc[(df[col] >= d_from) & (df[col] <= d_to)].copy()


def div(a, b):
    """Деление с подавлением нулевого знаменателя."""
    return (a / b) if b else 0.0


def measures(d: pd.DataFrame, excluded_triggers=()) -> dict:
    """Меры по срезу. «Звонков проверено» — по УНИКАЛЬНЫМ ID, не по строкам.

    Срабатывания по исключаемым триггерам (служебные фразы) нарушениями
    не считаются: они вынимаются из подсчёта категорий, но остаются в строках.
    """
    poln = d["Подтверждение"] == "Полный"
    opr = poln & (d["Сторона триггера"] == "оператор")
    da = opr & (d["Контекст триггера"] == "Да")
    net = opr & (d["Контекст триггера"] == "Нет")
    excl = d["Триггер"].isin(list(excluded_triggers))

    rows = len(d)
    calls = int(d["ID звонка"].nunique())
    probl = int((d["Триггер выявлен"] == "Проблема со звуком").sum())
    nevyav = int((d["Триггер выявлен"] == "Нет").sum())
    poln_n = int(poln.sum())

    r = {
        "строк": rows,
        "звонков": calls,
        "плохая запись": probl,
        "строк без плохой": rows - probl,
        "не выявлен": nevyav,
        "строк без невыявл": rows - nevyav - poln_n - probl,
        "подтверждено": poln_n,
        "сторона оператора": int(opr.sum()),
        "в контексте": int(da.sum()),
        "вне контекста": int(net.sum()),
    }
    for c in CATEGORIES:
        r["категория|" + c] = int((da & ~excl & (d["Категория нарушения"] == c)).sum())
        r["категория нет|" + c] = int((net & ~excl & (d["Категория нарушения"] == c)).sum())
    return r


def shares(r: dict, total_calls=None, total_errors=None) -> dict:
    """Доли к мерам; деление с подавлением нулевого знаменателя."""
    s = {}
    if total_calls is not None:
        s["всего звонков, доля"] = 1.0
        s["с нарушениями, доля"] = div(total_errors or 0, total_calls)
    s["доля плохой записи"] = div(r["плохая запись"], r["строк"])
    s["доля строк без плохой"] = div(r["строк без плохой"], r["строк"])
    s["доля не выявлен"] = div(r["не выявлен"], r["строк без плохой"])
    s["доля подтверждено"] = div(r["подтверждено"], r["строк без плохой"])
    s["доля стороны оператора"] = div(r["сторона оператора"], r["подтверждено"])
    s["доля в контексте"] = div(r["в контексте"], r["сторона оператора"])
    s["доля вне контекста"] = div(r["вне контекста"], r["сторона оператора"])
    for c in CATEGORIES:
        s["доля|" + c] = div(r["категория|" + c], r["в контексте"])
        s["доля нет|" + c] = div(r["категория нет|" + c], r["вне контекста"])
    return s


# ---------------------------------------------------------------- статистика датасета
def all_data_path(bi_dir: str, month: str):
    """Файл датасета месяца «ГГГГ-ММ»: сначала .parquet, затем .csv."""
    m = pd.Timestamp(month + "-01")
    base = os.path.join(bi_dir, f"dataset_{m.month:02d}_{m.year}")
    for ext in (".parquet", ".csv"):
        if os.path.exists(base + ext):
            return base + ext
    return None


def all_data_stats(path: str, date_from: str, date_to: str, excluded_triggers=(),
                   *, include_pairs=False) -> tuple:
    """(всего звонков, с нарушениями, последняя дата с данными) — средствами pandas."""
    if path.endswith(".parquet"):
        df = pd.read_parquet(path)
    else:
        df = pd.read_csv(path, dtype=str)

    ids = norm_id(df["ID звонка"])
    d = pd.to_datetime(df["Дата/время звонка"], errors="coerce").dt.normalize()
    profile = df["Должность оператора"].fillna("").str.contains("стажёр")
    branch_empty = df["Филиал_Отчёт"].fillna("").str.strip() == ""
    mask = (ids.notna()
            & (d >= pd.Timestamp(date_from))
            & (d <= pd.Timestamp(date_to))
            & ~profile
            & ~branch_empty)
    base = df[mask].copy()
    base["_id"] = ids[mask]
    base["_d"] = d[mask]

    total = int(base["_id"].nunique())
    last = base["_d"].max()

    # пары «звонок + тип нарушения» по разложенным слотам, без пустых,
    # без «Триггеры в записи не найдены» и без исключаемых триггеров
    slot_cols = []
    for i in range(1, 11):
        tp = "Тип нарушения" + (f" {i-1}" if i > 1 else "")
        tr = "Триггер нарушения" + (f" {i-1}" if i > 1 else "")
        if tp in base.columns and tr in base.columns:
            slot_cols.append((tp, tr))

    slot_pairs = set()
    for _, row in base.iterrows():
        rid = row["_id"]
        for tp, tr in slot_cols:
            cat = row[tp]
            trg = row[tr]
            if is_blank(cat) or str(cat).strip() == NOT_FOUND:
                continue
            if not is_blank(trg) and str(trg).strip() in excluded_triggers:
                continue
            slot_pairs.add((rid, str(cat).strip()))
    result = total, len({rid for rid, _ in slot_pairs}), last
    return (*result, slot_pairs) if include_pairs else result


# ---------------------------------------------------------------- запись отчётов
def _atomic_save(wb, out_path):
    from demo.stable_io import atomic_write_bytes, stabilize_xlsx_bytes
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    buf = io.BytesIO()
    wb.save(buf)
    atomic_write_bytes(out_path, stabilize_xlsx_bytes(buf.getvalue()))


def _new_wb():
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def latest_output(dir_reports: str, prefix: str, before=None):
    """Ищет вид отчёта по имени после даты, исключая текущий и будущие выпуски."""
    found = []
    if dir_reports and os.path.isdir(dir_reports):
        for root, _dirs, files in os.walk(dir_reports):
            for name in files:
                if re.match(r"\d{2}_\d{2}_\d{2}_", name) and (
                        name[9:].startswith(prefix) or name.startswith(prefix)):
                    dd, mm, yy = name[:2], name[3:5], name[6:8]
                    stamp = pd.Timestamp(f"20{yy}-{mm}-{dd}")
                    if before is None or stamp < pd.Timestamp(before):
                        found.append((stamp, os.path.join(root, name)))
    if not found:
        return None
    return max(found)[1]


def write_throughput_report(cfg, ledger_week, week_from, week_to, out_path, past_path=None):
    """Отчет по выработке аудиторов. Накопительный: новый блок дописывается
    к прошлому выпуску; блок за тот же период не дублируется."""
    from openpyxl import load_workbook
    a, b = pd.Timestamp(week_from), pd.Timestamp(week_to)
    auditors = cfg["reports"].get("auditors", {})
    period_label = f"{a:%d.%m.%Y} - {b:%d.%m.%Y}"

    def block_rows(sub_all):
        rows = []
        for login in auditors:
            sub = sub_all[sub_all["Логин аудитора"] == login]
            days = max(len(pd.bdate_range(a, b)), 1)
            poln = sub["Подтверждение"] == "Полный"
            opr = poln & (sub["Сторона триггера"] == "оператор")
            da = opr & (sub["Контекст триггера"] == "Да")
            rows.append([login, len(sub), int(sub["ID звонка"].nunique()),
                         round(div(len(sub), days), 1),
                         int(opr.sum()), round(div(int(opr.sum()), len(sub)), 3) if len(sub) else 0,
                         int(da.sum()), round(div(int(da.sum()), len(sub)), 3) if len(sub) else 0])
        opr_total = int(((sub_all["Подтверждение"] == "Полный") &
                         (sub_all["Сторона триггера"] == "оператор")).sum())
        da_total = int(((sub_all["Подтверждение"] == "Полный") &
                        (sub_all["Сторона триггера"] == "оператор") &
                        (sub_all["Контекст триггера"] == "Да")).sum())
        rows.append(["Итого", len(sub_all), int(sub_all["ID звонка"].nunique()),
                     round(div(len(sub_all), max(len(pd.bdate_range(a, b)), 1)), 1),
                     opr_total, round(div(opr_total, len(sub_all)), 3) if len(sub_all) else 0,
                     da_total, round(div(da_total, len(sub_all)), 3) if len(sub_all) else 0])
        return rows

    header_cols = ["Логин", "Строк проверок", "Уникальных звонков", "В день",
                   "На стороне оператора", "%", "В контексте", "%"]

    # прошлый выпуск -> исходник (копируем его блоки); блок за тот же период не дублируем
    past_blocks = []
    if past_path and os.path.exists(past_path):
        past_wb = load_workbook(past_path)
        pws = past_wb["По аудиторам"]
        cur_block = None
        for row in pws.iter_rows(values_only=True):
            vals = list(row)
            if vals and isinstance(vals[0], str) and vals[0].startswith("Период "):
                label = vals[0]
                cur_block = [label, [], None]
                past_blocks.append(cur_block)
                continue
            if cur_block is not None and any(v is not None and str(v).strip()
                                             for v in vals):
                if vals[0] == "Логин":
                    cur_block[2] = vals
                else:
                    cur_block[1].append(vals)
        past_wb.close()
        # Один период занимает один блок, даже при повторном выпуске.
        past_blocks = [bl for bl in past_blocks if period_label not in bl[0]]
        print(f"   прошлый выпуск подхвачен: блоков {len(past_blocks)}")

    wb = _new_wb()
    ws = wb.create_sheet("По аудиторам")
    for label, rows, hdr in past_blocks:
        ws.append([])
        ws.append([label])
        ws.append(hdr)
        for r in rows:
            ws.append(r)
    ws.append([])
    ws.append([f"Период {period_label}"])
    ws.append([f"Всего за период с {a:%d.%m.%Y} по {b:%d.%m.%Y} обработано "
               f"{int(ledger_week['ID звонка'].nunique())} звонков"])
    ws.append(header_cols)
    for r in block_rows(ledger_week):
        ws.append(r)

    ws2 = wb.create_sheet("По филиалам")
    ws2.append([f"Период {period_label}"])
    ws2.append(["Филиал", "Строк проверок", "Подтверждено"])
    for br, sub in ledger_week.groupby("Филиал"):
        ws2.append([br, len(sub), int((sub["Подтверждение"] == "Полный").sum())])

    _atomic_save(wb, out_path)
    print(f"сохранено: «Отчет по выработке» -> {os.path.basename(out_path)}")


def write_check_report(ledger_week, week_from, week_to, out_path):
    """Проверка аудита: отобранные строки недели с датой аудита и статусом по звонку."""
    d = ledger_week[(ledger_week["Триггер выявлен"] == "Да")
                    & (ledger_week["Вид присутствия"] == "Полный")
                    & (ledger_week["Контекст триггера"] == "Да")
                    & (ledger_week["Техническое срабатывание"] == "верно")
                    & (ledger_week["Сторона триггера"] == "оператор")].reset_index(drop=True)
    cols = [c for c in LEDGER_COLUMNS if c in d.columns]
    wb = _new_wb()
    ws = wb.create_sheet("Проверка")
    a, b = pd.Timestamp(week_from), pd.Timestamp(week_to)
    ws.append([f"Период: {a:%d.%m.%Y} - {b:%d.%m.%Y}"])
    ws.append(cols)
    for _, rec in d[cols].iterrows():
        ws.append([None if is_blank(v) else v for v in rec])
    _atomic_save(wb, out_path)
    print(f"сохранено: «Проверка аудита» ({len(d)} строк) -> {os.path.basename(out_path)}")


def write_result_report(ledger_week, week_from, week_to, out_path):
    """Результат аудита по нарушениям: 5 листов."""
    poln = ledger_week["Подтверждение"] == "Полный"
    opr = poln & (ledger_week["Сторона триггера"] == "оператор")
    da = opr & (ledger_week["Контекст триггера"] == "Да")
    net = opr & (ledger_week["Контекст триггера"] == "Нет")

    wb = _new_wb()
    a, b = pd.Timestamp(week_from), pd.Timestamp(week_to)

    ws = wb.create_sheet("Свод")
    ws.append(["Показатель", "Значение"])
    ws.append(["Период", f"{a:%d.%m.%Y} - {b:%d.%m.%Y}"])
    ws.append(["Строк проверок", len(ledger_week)])
    ws.append(["Звонков проверено (уникальные ID)", int(ledger_week["ID звонка"].nunique())])
    ws.append(["Плохая запись", int((ledger_week["Триггер выявлен"] == "Проблема со звуком").sum())])
    ws.append(["Триггер не выявлен", int((ledger_week["Триггер выявлен"] == "Нет").sum())])
    ws.append(["Подтверждено", int(poln.sum())])
    ws.append(["На стороне оператора", int(opr.sum())])
    ws.append(["В контексте", int(da.sum())])
    ws.append(["Вне контекста", int(net.sum())])

    ws = wb.create_sheet("По категориям")
    ws.append(["Категория", "Подтверждено", "Доля", "Вне контекста"])
    for c in CATEGORIES:
        n_da = int((da & (ledger_week["Категория нарушения"] == c)).sum())
        n_net = int((net & (ledger_week["Категория нарушения"] == c)).sum())
        ws.append([c, n_da, round(div(n_da, int(da.sum())), 3) if int(da.sum()) else 0, n_net])

    ws = wb.create_sheet("По филиалам")
    ws.append(["Филиал", "Строк", "Подтверждено", "Доля"])
    for br, sub in ledger_week.groupby("Филиал"):
        p = sub["Подтверждение"] == "Полный"
        ws.append([br, len(sub), int(p.sum()), round(div(int(p.sum()), len(sub)), 3)])

    ws = wb.create_sheet("По аудиторам")
    ws.append(["Логин", "Строк", "Подтверждено", "Доля"])
    for login, sub in ledger_week.groupby("Логин аудитора"):
        p = sub["Подтверждение"] == "Полный"
        ws.append([login, len(sub), int(p.sum()), round(div(int(p.sum()), len(sub)), 3)])

    ws = wb.create_sheet("Доля подтверждённых")
    ws.append(["Разрез", "Полный", "НЕ Полный", "Доля полных"])
    ws.append(["Всего", int(poln.sum()), int((~poln).sum()),
               round(div(int(poln.sum()), len(ledger_week)), 3) if len(ledger_week) else 0])
    for side in ("оператор", "клиент"):
        sub = ledger_week[poln & (ledger_week["Сторона триггера"] == side)]
        ws.append([f"Сторона: {side}", len(sub), "", ""])

    _atomic_save(wb, out_path)
    print(f"сохранено: «Результат аудита» -> {os.path.basename(out_path)}")


def write_dynamics_report(ledger_all, month, bi_stats, out_path, past_path=None,
                          excluded_triggers=()):
    """Обновляет пару месяца по дате заказа и недельные итоги по дате аудита."""
    from openpyxl import load_workbook
    from demo.dates import RU_MONTHS

    total, errors = bi_stats[:2]
    allowed = bi_stats[2] if len(bi_stats) == 3 else None
    start = pd.Timestamp(month + "-01")
    end = start + pd.offsets.MonthEnd(0)
    header = f"{RU_MONTHS[start.month].capitalize()} {start.year}"
    current = slice_period(ledger_all, "Дата заказа", start, end)
    r = measures(current, excluded_triggers)
    # Объём работы включает все проверки. Охват считается только по парам из BI.
    if allowed is not None:
        checked = set(zip(norm_id(current["ID звонка"]),
                          current["Категория нарушения"].str.strip()))
        covered = len(checked & allowed)
        coverage = div(covered, len(allowed))
    else:
        coverage = None  # без ключей BI охват неизвестен
    counts = [total, errors, r["звонков"], r["строк"], r["плохая запись"],
              r["не выявлен"], r["подтверждено"], r["сторона оператора"],
              r["в контексте"], r["вне контекста"]]
    counts += [r["категория|" + category] for category in CATEGORIES]
    ss = shares(r, total, errors)
    ratios = [ss["всего звонков, доля"], ss["с нарушениями, доля"],
              div(r["звонков"], total), coverage,
              ss["доля плохой записи"], ss["доля не выявлен"],
              ss["доля подтверждено"], ss["доля стороны оператора"],
              ss["доля в контексте"], ss["доля вне контекста"]]
    ratios += [ss["доля|" + category] for category in CATEGORIES]

    if past_path and os.path.exists(past_path):
        wb = load_workbook(past_path)
        ws = wb["Динамика"]
        print("   прошлый выпуск подхвачен: Динамика")
    else:
        wb = _new_wb()
        ws = wb.create_sheet("Динамика")
        ws.cell(1, 1, "Отчётный месяц")
        ws.cell(2, 1, "Мера")
        wb.create_sheet("По неделям")

    target = next((c for c in range(2, ws.max_column + 1, 2)
                   if ws.cell(1, c).value == header), None)
    if target is None:
        target = ws.max_column + 1
        print(f"   добавлена пара колонок «{header}»")
    else:
        print(f"   пара колонок «{header}» перезаписана на месте")
    ws.cell(1, target, header)
    ws.cell(2, target, "Количество")
    ws.cell(2, target + 1, "Доля")
    for row, (label, count, ratio) in enumerate(zip(DYN_LABELS, counts, ratios), start=3):
        ws.cell(row, 1, label)
        ws.cell(row, target, count)
        cell = ws.cell(row, target + 1)
        cell.value = ratio
        cell.number_format = "0.0%"
        if label == "Строк проверок":
            cell.comment = None
        if label == "Строк проверок" and allowed is not None:
            from openpyxl.comments import Comment
            cell.comment = Comment(
                f"Охват пар звонок + категория: {covered} из {len(allowed)}. "
                "Количество слева включает все проверки.", "ordersmith")

    weekly = wb["По неделям"]
    weekly.delete_rows(1, weekly.max_row)
    weekly.append(["Неделя (пн)", "Строк", "Звонков", "Подтверждено", "Доля"])
    _fill_weekly(weekly, ledger_all)
    _atomic_save(wb, out_path)
    print(f"сохранено: «Динамика» -> {os.path.basename(out_path)}")


def _fill_weekly(ws, ledger_all):
    d = ledger_all.dropna(subset=["Дата аудита"]).copy()
    if not len(d):
        return
    week = d["Дата аудита"] - pd.to_timedelta(d["Дата аудита"].dt.day_of_week, unit="D")
    for wk, sub in d.groupby(week):
        p = sub["Подтверждение"] == "Полный"
        ws.append([f"{wk:%d.%m.%Y}", len(sub), int(sub["ID звонка"].nunique()),
                   int(p.sum()), round(div(int(p.sum()), len(sub)), 3)])
