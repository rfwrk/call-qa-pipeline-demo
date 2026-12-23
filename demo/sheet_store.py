# -*- coding: utf-8 -*-
"""Хранение заданий аудиторов в локальной книге Excel.

Запись привязана к последней занятой ячейке аудитора. Заголовки сравниваются
без различий регистра и пробелов; повторный хвост и повреждённая шапка
завершают операцию без перезаписи книги."""

import os
from typing import Protocol

import pandas as pd
from openpyxl import Workbook, load_workbook

from demo.config_default import resolve_path
from demo.stable_io import save_workbook


FIELDS = ["employee", "call_id", "Тип нарушения"]


BOARD_HEADERS = [
    "№", "Дата", "Логин аудитора", "ID звонка", "Категория нарушения",
    "Триггер выявлен", "Вид присутствия", "Триггер", "Контекст триггера",
    "Комментарий", "Техническое срабатывание", "Слово, созвучное с триггером",
    "Тайм-код триггера", "Сторона триггера", "Наличие транскрипции",
]


class SheetBackend(Protocol):
    """Интерфейс чтения, пакетной записи и создания листа заданий."""

    def read_all(self, sheet_name: str) -> list: ...
    def batch_write(self, sheet_name: str, ranges: list) -> None: ...
    def ensure_sheet(self, sheet_name: str) -> None: ...


def _norm(s: str) -> str:
    """Готовит заголовок к сравнению: единые пробелы, регистр и буква е."""
    return " ".join(str(s).replace("\n", " ").split()).strip().lower().replace("ё", "е")


def col_letter(idx0: int) -> str:
    """Преобразует индекс столбца от нуля в обозначение Excel."""
    idx = idx0 + 1
    s = ""
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


class XlsxBackend:
    """Реализует операции листов через openpyxl и стабильное сохранение."""

    def __init__(self, cfg):
        self.cfg = cfg
        self.path = resolve_path(cfg["sheets"]["workbook"])
        if not os.path.exists(self.path):
            wb = Workbook()
            os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
            wb.active.title = cfg["sheets"]["current_sheet"]
            wb.active.append(BOARD_HEADERS)
            save_workbook(wb, self.path)

    def _load(self):
        return load_workbook(self.path)

    def read_all(self, sheet_name: str) -> list:
        wb = self._load()
        if sheet_name not in wb.sheetnames:
            return []
        ws = wb[sheet_name]
        return [[("" if c is None else c) for c in row] for row in ws.iter_rows(values_only=True)]

    def batch_write(self, sheet_name: str, ranges: list) -> None:
        wb = self._load()
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)
        for rng in ranges:
            rng_name = rng["range"]
            start, end = rng_name.split(":")
            c0, r0 = _parse_ref(start)
            _c1, r1 = _parse_ref(end)
            for i, values in enumerate(rng["values"]):
                ws.cell(row=r0 + i, column=c0 + 1, value=values[0])
        save_workbook(wb, self.path)

    def ensure_sheet(self, sheet_name: str) -> None:
        wb = self._load()
        if sheet_name in wb.sheetnames:
            return
        ws = wb.create_sheet(sheet_name)
        for j, h in enumerate(BOARD_HEADERS, 1):
            ws.cell(row=1, column=j, value=h)
        save_workbook(wb, self.path)


def _parse_ref(ref: str):
    """Разбирает ссылку Excel на индекс столбца и номер строки."""
    letters = "".join(ch for ch in ref if ch.isalpha())
    digits = "".join(ch for ch in ref if ch.isdigit())
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    return col - 1, int(digits)


def plan_append(values, targets: dict, new_rows: list, anchor_field: str = "employee") -> dict:
    """Вычисляет диапазоны без записи: проверяет шапку, якорь и совпадение хвоста."""
    header = values[0] if values else []
    norm_header = [_norm(h) for h in header]
    col_index, missing = {}, []
    for field in FIELDS:
        want = _norm(targets[field])
        if want in norm_header:
            col_index[field] = norm_header.index(want)
        else:
            missing.append(targets[field])
    if missing:
        return {"ok": False, "reason": "missing_headers", "missing": missing}

    anchor = col_index[anchor_field]
    filled = [i for i, row in enumerate(values)
              if anchor < len(row) and str(row[anchor]).strip()]
    last_filled = (max(filled) + 1) if filled else 1
    start_row = last_filled + 1

    new_triples = [tuple(str(x) for x in r) for r in new_rows]

    def triple(row):
        return tuple(str(row[col_index[f]] if col_index[f] < len(row) else "") for f in FIELDS)

    n = len(new_rows)
    tail = [triple(r) for r in values[max(1, len(values) - n):]] if n else []
    if n and tail == new_triples:
        return {"ok": False, "reason": "already_present",
                "start_row": start_row, "col_index": col_index, "last_filled": last_filled}

    end_row = start_row + n - 1
    ranges = []
    for f in FIELDS:
        letter = col_letter(col_index[f])
        pos = FIELDS.index(f)
        col_values = [[str(r[pos])] for r in new_rows]
        ranges.append({"range": f"{letter}{start_row}:{letter}{end_row}", "values": col_values})

    return {"ok": True, "col_index": col_index, "last_filled": last_filled,
            "start_row": start_row, "end_row": end_row, "ranges": ranges}


def read_sheet(cfg, sheet_name: str) -> pd.DataFrame:
    """Возвращает строки листа в DataFrame с текстовыми значениями и шапкой книги."""
    values = XlsxBackend(cfg).read_all(sheet_name)
    if not values:
        return pd.DataFrame()
    header = [str(h) for h in values[0]]
    data = [[("" if v is None else str(v)) for v in row] for row in values[1:]]
    width = len(header)
    data = [row + [""] * (width - len(row)) if len(row) < width else row[:width] for row in data]
    return pd.DataFrame(data, columns=header)


def append_task(cfg, result_df, pr) -> bool:
    """Добавляет задание при корректной шапке; True означает состоявшуюся запись."""
    g = cfg["sheets"]
    colmap = g["column_map"]
    targets = {f: colmap[f] for f in FIELDS}
    backend = XlsxBackend(cfg)

    sheet_name = g["current_sheet"]

    wb_all = backend.read_all(sheet_name)
    if not wb_all:
        backend.ensure_sheet(sheet_name)
    values = backend.read_all(sheet_name)

    new_rows = result_df[FIELDS].astype(str).values.tolist()
    if not new_rows:
        pr.info("Задание пустое — в лист писать нечего.")
        return False

    plan = plan_append(values, targets, new_rows)

    if not plan["ok"] and plan["reason"] == "missing_headers":
        pr.err("Таблица СЛОМАНА: в листе «%s» не найдены столбцы: %s"
               % (sheet_name, ", ".join(plan["missing"])))
        pr.info("Проверь заголовки в первой строке листа. Запись отменена.")
        return False

    if not plan["ok"] and plan["reason"] == "already_present":
        pr.warn("Похоже, это задание уже выгружено (хвост листа совпадает с тем, что пишем). "
                "Повторная запись пропущена.")
        return False


    letters = {f: col_letter(i) for f, i in plan["col_index"].items()}
    anchor_letter = letters["employee"]
    pr.info("Столбцы найдены: Логин=%s, ID=%s, Категория=%s"
            % (anchor_letter, letters["call_id"], letters["Тип нарушения"]))
    if anchor_letter != "C":
        pr.warn(f"Столбец-якорь оказался {anchor_letter}, а не C — пишу по заголовку, проверь лист.")
    pr.info("Последняя занятая строка в «%s»: %d; дописываю строки %d..%d (%d шт.)"
            % (colmap["employee"], plan["last_filled"], plan["start_row"], plan["end_row"], len(new_rows)))


    ci = plan["col_index"]
    for row in values[max(1, len(values) - 2):]:
        vals = [(row[ci[f]] if ci[f] < len(row) else "") for f in FIELDS]
        if any(str(v).strip() for v in vals):
            pr.info("   ...в конце листа сейчас: " + " | ".join(str(v) for v in vals))

    backend.batch_write(sheet_name, plan["ranges"])
    pr.ok("Записано %d строк в «%s» (строки %d..%d)"
          % (len(new_rows), sheet_name, plan["start_row"], plan["end_row"]))
    return True
