# -*- coding: utf-8 -*-
"""
run_reports.py — оркестратор недельного прогона отчётов.

Поток: неделя -> приёмка результатов из листов -> дозапись в накопительную
таблицу (с резервом и гейтами) -> вычислимый столбец -> самопроверка мер ->
4 отчёта в подпапку выпуска.

CLI:
    python -m reports.run_reports --week-from ГГГГ-ММ-ДД --week-to ГГГГ-ММ-ДД
        [--today ГГГГ-ММ-ДД] [--dry-run] [--strict]
"""

import os
import sys
import argparse
import datetime as dt

import pandas as pd

import demo.progress as pr
import reports.week
from demo import config_default
from reports.week import resolve_week, release_date, out_names, release_dir, months_in_week
from reports.build_reports import (
    Warnings, build_week_table, load_ledger, all_data_path, all_data_stats,
    write_throughput_report, write_check_report, write_result_report,
    write_dynamics_report, latest_output, add_branches,
)
from reports.ledger import InvalidLedger, append_to_ledger
from reports.selftest import selftest

ROOT = config_default.ROOT


def run_reports(cfg, week_from=None, week_to=None, today=None,
                dry_run=False, strict=False, dyn_month=None) -> dict:
    warn = Warnings(strict)
    week_from, week_to = resolve_week(week_from, week_to, today)
    a, b = dt.date.fromisoformat(week_from), dt.date.fromisoformat(week_to)
    rel = release_date(week_to)
    print(f"отчётная неделя: {a:%d.%m.%Y} — {b:%d.%m.%Y}")
    print(f"дата выпуска: {rel:%d.%m.%Y} ({reports.week.WEEKDAYS_RU[rel.weekday()]})")

    names = out_names(week_from, week_to)
    reports_dir = config_default.resolve_path(cfg["paths"]["reports_dir"])
    backup_dir = config_default.resolve_path(cfg["paths"]["backup_dir"])
    out_dir = release_dir(reports_dir, week_to)
    print(f"папка выпуска: {os.path.relpath(out_dir, ROOT)}")
    for k, v in names.items():
        print(f"   {k:<10} {v}")
    if dry_run:
        print("DRY_RUN: файлы писаться не будут")

    # приёмка из листов
    backend = _SheetReader(cfg)
    zad = build_week_table(cfg, backend, week_from, week_to, warn)
    print(f"заданий за неделю: {len(zad)}")

    ledger_path = os.path.join(ROOT, "output", "audit_ledger.xlsx")
    if zad.empty:
        warn("Нет результатов за отчётную неделю — выпуск остановлен.")
        return {"ok": False, "week": (week_from, week_to), "info": {}, "reports": []}

    selected_month = dyn_month or cfg["reports"].get("dyn_month")
    months = [selected_month] if selected_month else months_in_week(week_from, week_to)

    def validate(candidate):
        checked = load_ledger(candidate)
        return all(selftest(checked, month=month,
                            excluded_triggers=cfg["reports"].get("excluded_triggers", []))
                   for month in months)

    try:
        combined, info = append_to_ledger(
            zad, ledger_path, week_from, week_to, backup_dir,
            cfg["reports"].get("backup_keep", 30), today=today, dry=dry_run,
            validate=validate)
    except InvalidLedger:
        if strict:
            raise
        return {"ok": False, "week": (week_from, week_to), "info": {}, "reports": []}

    print("  " + " | ".join(f"{k}: {v}" for k, v in info.items()))
    gs = load_ledger(combined)

    if dry_run:
        print("DRY_RUN: отчёты не записаны")
        return {"ok": True, "week": (week_from, week_to), "info": info, "reports": []}

    stats = {}
    for month in months:
        start = pd.Timestamp(month + "-01")
        end = min(start + pd.offsets.MonthEnd(0), pd.Timestamp(week_to))
        path = all_data_path(config_default.resolve_path(cfg["paths"]["bi_dir"]), month)
        if not path:
            warn(f"датасет за {month} не найден — выпуск остановлен")
            return {"ok": False, "week": (week_from, week_to), "info": info, "reports": []}
        total, errors, _, pairs = all_data_stats(
            path, str(start.date()), str(end.date()),
            cfg["reports"].get("excluded_triggers", []), include_pairs=True)
        print(f"   датасет {month}: всего {total}, с нарушениями {errors}")
        stats[month] = (total, errors, pairs)

    report_ledger = add_branches(cfg, gs, warn)
    week = slice_week(report_ledger, week_from, week_to)

    os.makedirs(out_dir, exist_ok=True)

    # 1. Отчет по выработке (накопительный)
    past = latest_output(reports_dir, "Отчет_по_выработке_аудиторов_за_период_", before=rel)
    write_throughput_report(cfg, week,
                            week_from, week_to,
                            os.path.join(out_dir, names["throughput"]), past_path=past)

    # 2. Проверка аудита
    write_check_report(week,
                       week_from, week_to, os.path.join(out_dir, names["check"]))

    # 3. Результат аудита
    write_result_report(week,
                        week_from, week_to, os.path.join(out_dir, names["result"]))

    past_dyn = latest_output(reports_dir, "Динамика_результатов_аудита", before=rel)
    as_of = gs[gs["Дата аудита"] <= pd.Timestamp(week_to)]
    dyn_path = os.path.join(out_dir, names["dyn"])
    for month in months:
        write_dynamics_report(as_of, month, stats[month], dyn_path, past_path=past_dyn,
                              excluded_triggers=cfg["reports"].get("excluded_triggers", []))
        past_dyn = dyn_path

    files = [os.path.join(out_dir, names[k]) for k in ("throughput", "check", "result", "dyn")]
    print(f"итог: 4 отчёта в {os.path.relpath(out_dir, ROOT)}")
    return {"ok": True, "week": (week_from, week_to), "info": info, "reports": files}


class _SheetReader:
    """Адаптер: чтение листа как DataFrame для приёмки результатов."""

    def __init__(self, cfg):
        from demo.sheet_store import read_sheet
        self._read = read_sheet
        self._cfg = cfg

    def read_sheet(self, name):
        return self._read(self._cfg, name)


def slice_week(gs, week_from, week_to):
    from reports.build_reports import slice_period
    return slice_period(gs, "Дата аудита", pd.Timestamp(week_from), pd.Timestamp(week_to))


def main():
    parser = argparse.ArgumentParser(description="Недельный прогон отчётов аудита")
    parser.add_argument("--week-from", default=None)
    parser.add_argument("--week-to", default=None)
    parser.add_argument("--today", default=None, help="дата для автоопределения недели")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--strict", action="store_true")
    parser.add_argument("--dyn-month", default=None, help="месяц динамики ГГГГ-ММ; иначе настройка или месяцы недели")
    args = parser.parse_args()

    pr.banner("НЕДЕЛЬНЫЕ ОТЧЁТЫ ПО АУДИТУ")
    cfg = config_default.load_config()
    today = dt.date.fromisoformat(args.today) if args.today else None
    try:
        result = run_reports(cfg, args.week_from, args.week_to, today=today,
                             dry_run=args.dry_run, strict=args.strict, dyn_month=args.dyn_month)
    except RuntimeError as exc:
        pr.err(str(exc))
        return 1
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
