# -*- coding: utf-8 -*-
"""История проверок по парам звонок–категория.

Новые ключи получают продолжение нумерации. Резерв CSV в ZIP создаётся
до замены книги. Повтор недели не меняет файл; несовпадение всех ключей
уже загруженной недели блокирует дозапись."""

import os
import glob
import datetime as dt

import pandas as pd
from openpyxl import Workbook

from demo.stable_io import write_zip, save_workbook

LEDGER_COLUMNS = [
    "№", "Дата аудита", "Логин аудитора", "ID звонка", "Категория нарушения",
    "Триггер выявлен", "Вид присутствия", "Триггер", "Контекст триггера",
    "Комментарий", "Техническое срабатывание", "Слово, созвучное с триггером",
    "Тайм-код триггера", "Сторона триггера", "Дата заказа",
]

LEDGER_SHEET = "ledger"


def norm_id(s):
    """Приводит числовые ID к nullable-целым для одинакового сравнения Excel и склада."""
    return pd.to_numeric(s, errors="coerce").astype("Int64")


def row_keys(df: pd.DataFrame) -> pd.Series:
    """Строит составные ключи истории с нормализованными ID и категориями."""
    return (norm_id(df["ID звонка"]).astype(str) + "|"
            + df["Категория нарушения"].astype(str).str.strip())


def is_blank(v) -> bool:
    """Распознаёт отсутствующее скалярное значение, не относя текст к пропускам."""
    if v is None:
        return True
    if isinstance(v, (str, bytes)):
        return False
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def ensure_writable(path: str):
    """Проверяет доступ к книге перед резервированием и заменой."""
    if not os.path.exists(path):
        return
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise RuntimeError(f"Файл открыт в другой программе (скорее всего в Excel). "
                           f"Закройте его и запустите снова: {path}") from None


def read_ledger(path: str) -> pd.DataFrame:
    """Читает канонические поля истории либо возвращает пустую таблицу."""
    if not os.path.exists(path):
        return pd.DataFrame(columns=LEDGER_COLUMNS)
    df = pd.read_excel(path, sheet_name=LEDGER_SHEET)
    return df[[c for c in LEDGER_COLUMNS if c in df.columns]]


def make_backup(cur: pd.DataFrame, path_src: str, dir_backup: str, keep: int = 30,
                stamp: str = "") -> str:
    """Сохраняет снимок истории как CSV с BOM и разделителем ; внутри ZIP."""
    stem = os.path.splitext(os.path.basename(path_src))[0]
    name = f"{stem}_резерв_от_{stamp or dt.datetime.now().strftime('%d_%m_%y')}"
    target = os.path.join(dir_backup, name + ".zip")
    os.makedirs(dir_backup, exist_ok=True)

    csv_text = cur.to_csv(index=False, sep=";", lineterminator="\n")

    base = name
    suffix = 1
    while True:
        try:
            with open(target, "xb"):
                pass
            break
        except FileExistsError:
            suffix += 1
            name = f"{base}_{suffix:03d}"
            target = os.path.join(dir_backup, name + ".zip")
    try:
        write_zip(target, [(name + ".csv", csv_text.encode("utf-8-sig"))])
    except Exception:
        os.remove(target)
        raise
    size = os.path.getsize(target) / 1024
    print(f"резерв создан: {os.path.basename(target)}  ({size:.0f} КБ, {len(cur)} строк)")


    made = sorted(glob.glob(os.path.join(dir_backup, f"{stem}_резерв_от_*")),
                  key=os.path.getmtime)
    for old in made[:-keep]:
        os.remove(old)
        print(f"   удалён старый резерв: {os.path.basename(old)}")
    return target


class InvalidLedger(RuntimeError):
    """Проверка общей таблицы не пройдена до записи."""


def append_to_ledger(zad: pd.DataFrame, path: str, week_from: str, week_to: str,
                     dir_backup: str, backup_keep: int = 30, today=None,
                     dry=False, validate=None) -> tuple:
    """Дописывает отсутствующие ключи, проверяя совпадение недели и создавая резерв.

    Возвращает общую таблицу и счётчики; dry вычисляет результат без записи."""
    cur = read_ledger(path)
    print(f"накопительная таблица прочитана: {len(cur)} строк")

    for source, frame in (("задания", zad), ("история", cur)):
        keys = row_keys(frame)
        if (norm_id(frame["ID звонка"]).isna().any()
                or frame["Категория нарушения"].astype("string").fillna("").str.strip().eq("").any()):
            raise RuntimeError(f"{source}: пустой ID звонка или категория")
        if keys.duplicated().any():
            raise RuntimeError(f"{source}: повтор ключа ID звонка + категория, запись отменена")
    is_new = ~row_keys(zad).isin(row_keys(cur)).values
    fresh = zad[is_new].copy()
    info = {"в файле": len(cur), "в заданиях": len(zad),
            "уже есть": int(len(zad) - len(fresh)), "новых": int(len(fresh))}


    cur_dates = pd.to_datetime(cur["Дата аудита"], errors="coerce")
    in_file = int(((cur_dates >= pd.Timestamp(week_from)) &
                   (cur_dates <= pd.Timestamp(week_to))).sum())
    if in_file and len(zad) and len(fresh) == len(zad):
        raise RuntimeError(
            f"в таблице уже {in_file} строк за неделю {week_from} — {week_to}, но ни один "
            f"ключ ID звонка + Категория не совпал с заданиями. Похоже, сломалась сверка. "
            f"Дозапись остановлена, файл не тронут.")
    if 0 < info["уже есть"] < len(zad):
        print(f"часть строк недели уже в файле ({info['уже есть']}) — дописываются только новые")

    start_no = pd.to_numeric(cur["№"], errors="coerce").max()
    start_no = 0 if pd.isna(start_no) else int(start_no)
    fresh["№"] = range(start_no + 1, start_no + 1 + len(fresh))
    fresh = fresh[LEDGER_COLUMNS]
    combined = pd.concat([cur, fresh], ignore_index=True)

    if validate is not None and not validate(combined):
        raise InvalidLedger("самопроверка мер не прошла")
    if len(fresh) == 0:
        print("Все строки уже есть в audit_ledger — ничего не дописываем, резерв не создаём.")
        return cur, info
    if dry:
        print(f"[DRY_RUN] создал бы резерв и дописал {len(fresh)} строк в {path}")
        return combined, info

    stamp = pd.Timestamp(today).strftime("%d_%m_%y") if today else dt.datetime.now().strftime("%d_%m_%y")
    ensure_writable(path)
    make_backup(cur, path, dir_backup, backup_keep, stamp)

    wb = Workbook()
    ws = wb.active
    ws.title = LEDGER_SHEET
    ws.append(LEDGER_COLUMNS)
    for _, rec in combined[LEDGER_COLUMNS].iterrows():
        ws.append([None if is_blank(v) else v for v in rec])
    save_workbook(wb, path)
    print(f"дописано строк: {len(fresh)}")
    return combined, info
