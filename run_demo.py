# -*- coding: utf-8 -*-
"""
run_demo.py — сценарий демо-конвейера одним входом.

Хронология мира: отчётный месяц — ноябрь 2026.
    01.12.2026 (вт) — месячный прогон 1 (до 2-го рабочего дня -> активен ноябрь);
    01.12–04.12     — аудиторы работают по заданию 1;
    07.12.2026 (пн) — выпуск отчётов за неделю 1 и прогон 2
                      (дозадание по ноябрю: оверрайд месяца, отпуск аудитора);
    07.12–11.12     — аудиторы работают по заданию 2;
    14.12.2026 (пн) — выпуск отчётов за неделю 2 и повторный недельный прогон
                      (гейт: неделя уже в накопительной таблице).

CLI:
    python run_demo.py --all        (по умолчанию)
    python run_demo.py --stage <имя>   — до указанного этапа включительно
    python run_demo.py --list
Код выхода: 0, если самопроверка сценария прошла; иначе 1.
"""

import os
import sys
import shutil
import argparse
import datetime as dt

import pandas as pd

import demo.progress as pr
from demo import config_default
from demo import dates
from demo import dictionary as dict_mod
from demo import sheet_store
from demo import monthly_run
from demo.monthly_run import reset_working_state
from datagen import simulate_auditors
from reports.run_reports import run_reports

ROOT = config_default.ROOT

HERE = os.path.dirname(os.path.abspath(__file__))
TOTAL_STAGES = 12


# ---------------------------------------------------------------- этапы сценария
class Scenario:
    """Состояние сценария и накопленные факты для самопроверки."""

    def __init__(self):
        self.cfg = config_default.load_config()
        self.facts = {}
        self.checks = []          # (текст, bool)

    def check(self, label, ok):
        self.checks.append((label, bool(ok)))


def stage_init(sc: Scenario):
    pr.rule("Этап 1/12: init — подготовка данных и эталонное состояние")
    assets = os.path.join(ROOT, "datagen", "warehouse.db")
    need = [assets, os.path.join(ROOT, "datagen", "assets", "qa_board.xlsx")]
    if all(os.path.exists(p) for p in need):
        pr.ok("Активы на месте — подготовка данных пропущена.")
    else:
        pr.info("Активов нет — собираю мир данных.")
        from datagen.generate import generate
        generate()
        pr.ok("Мир данных собран: datagen/warehouse.db, datagen/assets/.")
    reset_working_state(sc.cfg)
    pr.ok("Рабочее состояние приведено к исходному (sheets/, output/).")


def stage_period(sc: Scenario):
    pr.rule("Этап 2/12: period — правило «2-й рабочий день» на датах прогонов")
    for label, today, override in [
        ("прогон 1", dt.date(2026, 12, 1), None),
        ("прогон 2", dt.date(2026, 12, 7), "2026-11"),
    ]:
        p = dates.resolve_period(today, override)
        if p.from_override:
            pr.kv(f"{label} {today:%d.%m.%Y}:",
                  f"{p.month_ru} {p.year}  [ЗАДАН ВРУЧНУЮ (оверрайд)]; "
                  f"по правилу был бы {dates.resolve_period(today).month_ru} {dates.resolve_period(today).year}")
        else:
            swd = dates.switch_working_day(today.year, today.month)
            pr.kv(f"{label} {today:%d.%m.%Y}:",
                  f"активен {p.month_ru} {p.year}; переключение {swd:%d.%m.%Y} "
                  f"(ещё НЕ наступило — активен предыдущий месяц)")
    sc.facts["period1"] = dates.resolve_period(dt.date(2026, 12, 1))
    sc.facts["period2"] = dates.resolve_period(dt.date(2026, 12, 7), "2026-11")



def _operator_fills_dictionary(sc):
    """«Оператор» заполняет справочник: копия эталона + заполненная строка нового филиала."""
    src = config_default.resolve_path(sc.cfg["paths"]["dictionary_path"])
    out_dir = config_default.resolve_path(sc.cfg["paths"]["dictionary_work_dir"])
    os.makedirs(out_dir, exist_ok=True)
    filled = os.path.join(out_dir, "dictionary_branches_filled.xlsx")
    shutil.copyfile(src, filled)
    from openpyxl import load_workbook
    wb = load_workbook(filled)
    ws = wb["branches"]
    # какой филиал отсутствует — берём из отчёта остановки
    new_pairs = sc.facts["dictionary_report"]["new_pairs"]
    new_branch = str(new_pairs.iloc[0]["branch"])
    # оператор ввёл своё отчётное имя (не подсказку) и тип — по подсказке
    hint_type = str(new_pairs.iloc[0]["подсказка_branch_type"]) or "стандарт"
    ws.append([new_branch, f"{new_branch}-Нефтекаменка", hint_type])
    from demo.stable_io import save_workbook
    save_workbook(wb, filled)
    pr.ok(f"Оператор заполнил справочник: {new_branch} -> {os.path.relpath(filled, ROOT)}")
    sc.facts["filled_dictionary"] = filled
    sc.facts["new_branch"] = new_branch


def stage_warehouse(sc: Scenario, steps, stop=False):
    """Прогон 1: этап B1 (выгрузка)."""
    pr.rule("Этап 3/12: warehouse — выгрузка звонков за период (прогон 1)")
    today = dt.date.fromisoformat(sc.cfg["demo"]["first_run"])
    period = dates.resolve_period(today)
    sc.facts["raw_df"] = monthly_run.fetch_calls(sc.cfg, period, steps)
    sc.facts["today1"] = today
    sc.facts["period1_run"] = period


def stage_dictionary(sc: Scenario, steps):
    pr.rule("Этап 4/12: dictionary — сцена остановки на новом филиале")
    try:
        merged = monthly_run.check_dictionary(
            sc.cfg, sc.facts["period1_run"], sc.facts["raw_df"], steps)
    except monthly_run.DictionaryIncomplete as exc:
        sc.facts["dictionary_stopped"] = True
        sc.facts["dictionary_report"] = exc.report
        merged = None
    if merged is None:
        _operator_fills_dictionary(sc)
        # проверка: с заполненной копией справочника пропусков нет
        cfg2 = dict(sc.cfg)
        cfg2["paths"] = dict(sc.cfg["paths"], dictionary_path=sc.facts["filled_dictionary"])
        merged = monthly_run.check_dictionary(
            cfg2, sc.facts["period1_run"], sc.facts["raw_df"], steps)
        sc.facts["cfg_filled"] = cfg2
    sc.facts["merged_df"] = merged
    sc.facts["dictionary_ok_after_fill"] = True



def stage_dataset(sc: Scenario, steps):
    pr.rule("Этап 5/12: dataset — датасет для BI")
    cfg = sc.facts.get("cfg_filled", sc.cfg)
    period = sc.facts["period1_run"]
    filtered = monthly_run.write_dataset(cfg, period, sc.facts["merged_df"], steps)
    sc.facts["dataset_path"] = os.path.join(
        config_default.resolve_path(cfg["paths"]["bi_dir"]), period.dataset_filename)
    sc.facts["dataset_rows"] = len(filtered)
    sc.facts["filtered_df"] = filtered



def stage_task(sc: Scenario, steps):
    pr.rule("Этап 6/12: task — сборка задания 1")
    cfg = sc.facts.get("cfg_filled", sc.cfg)
    period = sc.facts["period1_run"]
    today = sc.facts["today1"]
    result, path = monthly_run.stage_C(
        cfg, period, sc.facts["filtered_df"], today, steps, details=sc.facts)
    sc.facts["task1"] = result
    sc.facts["task1_path"] = path



def stage_housekeeping(sc: Scenario, steps):
    pr.rule("Этап 7/12: housekeeping — архив заданий и перепаковка датасетов")

    def lay_fixtures(cfg):
        """Перед этапом D: фикстуры хозяйства раскладываются на рабочее место."""
        src = os.path.join(ROOT, "datagen", "assets", "housekeeping")
        tasks_dir = config_default.resolve_path(cfg["paths"]["tasks_dir"])
        bi_dir = config_default.resolve_path(cfg["paths"]["bi_dir"])
        os.makedirs(tasks_dir, exist_ok=True)
        os.makedirs(bi_dir, exist_ok=True)
        shutil.copyfile(os.path.join(src, "qa_task_15_06_2026.xlsx"),
                        os.path.join(tasks_dir, "qa_task_15_06_2026.xlsx"))
        shutil.copyfile(os.path.join(src, "dataset_05_2026.csv"),
                        os.path.join(bi_dir, "dataset_05_2026.csv"))
        pr.info("Фикстуры хозяйства разложены: задание за июнь 2026, датасет за май 2026.")

    monthly_run.stage_D(sc.cfg, sc.facts["period1_run"], sc.facts["today1"], steps,
                        hooks={"before_housekeeping": lay_fixtures})
    tasks_archive = config_default.resolve_path(sc.cfg["paths"]["tasks_archive_dir"])
    sc.facts["archive_zip"] = os.path.join(tasks_archive, "tasks_2026-06.zip")
    sc.facts["parquet"] = os.path.join(config_default.resolve_path(sc.cfg["paths"]["bi_dir"]),
                                       "dataset_05_2026.parquet")


def stage_publish(sc: Scenario, steps):
    pr.rule("Этап 8/12: publish — запись задания 1 в лист")
    cfg = sc.cfg
    task1 = sc.facts["task1"]
    board = config_default.resolve_path(cfg["sheets"]["workbook"])
    with steps.stage("Запись задания в лист"):
        written = sheet_store.append_task(cfg, task1, pr)
        sc.facts["publish1_written"] = written
        # повторная запись того же задания — идемпотентный пропуск
        written2 = sheet_store.append_task(cfg, task1, pr)
        sc.facts["publish1_repeat"] = written2
        # попытка в ломаный лист — отмена, файл не изменён
        before = open(board, "rb").read()
        cfg_broken = dict(cfg)
        cfg_broken["sheets"] = dict(cfg["sheets"],
                                    current_sheet="Задание от 09.12.2026_broken")
        written3 = sheet_store.append_task(cfg_broken, task1, pr)
        after = open(board, "rb").read()
        sc.facts["publish1_broken"] = written3
        sc.facts["board_unchanged_after_broken"] = (before == after)


def stage_second_run(sc: Scenario, steps):
    pr.rule("Этап 9/12: second_run — дозадание по ноябрю с оверрайдом месяца")
    demo = sc.cfg["demo"]["second_run"]
    today = dt.date.fromisoformat(demo["today"])
    cfg = dict(sc.cfg)
    cfg["date_logic"] = dict(sc.cfg["date_logic"], month_override=demo["month_override"])
    cfg["sheets"] = dict(sc.cfg["sheets"], last_sheet=demo["last_sheet"],
                         current_sheet=demo["current_sheet"])
    # справочник — заполненная копия
    if "filled_dictionary" in sc.facts:
        cfg["paths"] = dict(cfg["paths"], dictionary_path=sc.facts["filled_dictionary"])

    result = monthly_run.run_monthly(cfg, today)
    if result.get("errors") or result["task"] is None:
        raise RuntimeError("Второй месячный прогон остановлен")
    active, absent = config_default.active_roster(cfg, today)
    sc.facts.update(today2=today, period2_run=result["period"], roster2=active,
                    out_today2=absent, task2=result["task"], task2_path=result["task_path"],
                    publish2_written=result["publish"] == "written",
                    new_sheet=demo["current_sheet"])



def stage_simulate_auditors(sc: Scenario):
    pr.rule("Этап 10/12: simulate_auditors — две рабочие недели")
    week1 = simulate_auditors.simulate_week(sc.cfg, "Задание от 09.12.2026",
                                            "2026-12-01", "2026-12-04", share=0.85)
    week2 = simulate_auditors.simulate_week(sc.cfg, "Задание от 07.12.2026",
                                            "2026-12-07", "2026-12-11", share=0.85)
    sc.facts["sim_week1"] = week1
    sc.facts["sim_week2"] = week2


def stage_reports(sc: Scenario):
    pr.rule("Этап 11/12: reports — два недельных выпуска и повторный прогон")
    demo = sc.cfg["demo"]["reports_today"]
    report_cfg = sc.facts.get("cfg_filled", sc.cfg)
    backup_dir = config_default.resolve_path(sc.cfg["paths"]["backup_dir"])

    def count_backups():
        return len([f for f in os.listdir(backup_dir)
                    if f.startswith("audit_ledger_резерв")]) if os.path.isdir(backup_dir) else 0

    # неделя 1: явные даты
    res1 = run_reports(report_cfg, "2026-11-30", "2026-12-04",
                       today=dt.date.fromisoformat(demo["week1"]), strict=True)
    sc.facts["res1"] = res1
    sc.facts["backups_after_week1"] = count_backups()

    # неделя 2: авто по today
    res2 = run_reports(report_cfg, None, None, today=dt.date.fromisoformat(demo["week2"]), strict=True)
    sc.facts["res2"] = res2
    sc.facts["backups_after_week2"] = count_backups()

    # повторный прогон недели 2: гейт «неделя уже в таблице»
    res3 = run_reports(report_cfg, None, None, today=dt.date.fromisoformat(demo["week2"]), strict=True)
    sc.facts["res3"] = res3
    sc.facts["backups_after_repeat"] = count_backups()

    reports_dir = config_default.resolve_path(sc.cfg["paths"]["reports_dir"])
    n_files = sum(len([f for f in files if f.endswith(".xlsx")])
                  for _r, _d, files in os.walk(reports_dir))
    sc.facts["report_files"] = n_files


def stage_summary(sc: Scenario):
    pr.rule("Этап 12/12: summary — самопроверка сценария")
    f = sc.facts

    # 1-2. периоды
    p1, p2 = f["period1"], f["period2"]
    sc.check("прогон 1: активен ноябрь 2026 по правилу, переключение 02.12.2026",
             (p1.year, p1.month) == (2026, 11) and not p1.from_override
             and p1.switch_day == dt.date(2026, 11, 3)
             and dates.switch_working_day(2026, 12) == dt.date(2026, 12, 2))
    sc.check("прогон 2: ноябрь по оверрайду; без оверрайда был бы декабрь",
             p2.from_override and (p2.year, p2.month) == (2026, 11)
             and dates.resolve_period(dt.date(2026, 12, 7)).month == 12)

    # 3. справочник
    sc.check("справочник: остановка на новом филиале, xlsx создан, после заполнения пропусков нет",
             f.get("dictionary_stopped")
             and os.path.exists(config_default.resolve_path(
                 os.path.join(sc.cfg["paths"]["dictionary_work_dir"],
                              "новые_записи_справочника_2026-11.xlsx")))
             and f.get("dictionary_ok_after_fill"))

    # 4. датасет
    sc.check("dataset_11_2026.csv записан, строк больше 0",
             os.path.exists(f["dataset_path"]) and f["dataset_rows"] > 0)

    # 5. задание 1
    t1 = f["task1"]
    cands = f["candidates1"]
    excl = f["exclusion1"]
    from datagen.generate import build_world
    world = build_world()
    w5_key = f"{world['w5_key'][0]}{world['w5_key'][1]}"
    w6_key = f"{world['w6_key'][0]}{world['w6_key'][1]}"
    keys1 = set(t1["call_id"].astype(str) + t1["Тип нарушения"])
    w7 = cands[~cands["key"].isin(excl)].groupby(["branch", "Тип нарушения"]).size()
    t1_group = t1.assign(branch=t1["call_id"].map(
        cands.drop_duplicates("call_id").set_index("call_id")["branch"]))
    w7_in_task = t1_group.groupby(["branch", "Тип нарушения"]).size().max()
    sc.check("задание 1: ключи W-5 и W-6 исключены",
             w5_key not in keys1 and w6_key not in keys1)
    sc.check("задание 1: лимит W-7 — в задании не более 20 строк группы",
             int(w7.max()) > 20 and int(w7_in_task) <= 20)
    w2_id = world["bookmarks"]["W-2"]
    w3_id = world["bookmarks"]["W-3"]
    w4_id = world["bookmarks"]["W-4"]
    w1_id = world["bookmarks"]["W-1"]
    sc.check("задание 1: W-2 один раз, W-3/W-4 нет, W-1 дал 3 строки",
             int((t1["call_id"] == w2_id).sum()) == 1
             and w3_id not in set(t1["call_id"])
             and w4_id not in set(t1["call_id"])
             and int((t1["call_id"] == w1_id).sum()) == 3)
    sc.check("задание 1: ростер из 5", len(f["roster1"]) == 5)

    # 6. публикация
    sc.check("публикация 1: запись состоялась, повторная — пропуск",
             f["publish1_written"] and not f["publish1_repeat"])
    sc.check("ломаный лист: запись отменена, файл не изменён",
             not f["publish1_broken"] and f["board_unchanged_after_broken"])

    # 7. хозяйство
    from demo.stable_io import zip_contains
    sc.check("хозяйство: tasks_2026-06.zip содержит задание, исходника нет",
             os.path.exists(f["archive_zip"])
             and zip_contains(f["archive_zip"], "qa_task_15_06_2026.xlsx")
             and not os.path.exists(os.path.join(
                 config_default.resolve_path(sc.cfg["paths"]["tasks_dir"]),
                 "qa_task_15_06_2026.xlsx")))
    sc.check("хозяйство: dataset_05_2026.parquet есть, CSV нет",
             os.path.exists(f["parquet"])
             and not os.path.exists(f["parquet"].replace(".parquet", ".csv")))

    # 8. задание 2
    t2 = f["task2"]
    sc.check("задание 2: у OrlovDN 0 строк; ростер из 4",
             "OrlovDN" not in set(t2["employee"]) and len(f["roster2"]) == 4)
    sc.check("задание 2: пересечение ключей заданий 1 и 2 пусто",
             not (keys1 & set(t2["call_id"].astype(str) + t2["Тип нарушения"])))
    sc.check("задание 2: строк >= 40", len(t2) >= 40)
    df_sheet = sheet_store.read_sheet(sc.cfg, f["new_sheet"])
    colmap = sc.cfg["sheets"]["column_map"]
    from demo.task_builder import _find_col
    id_col2 = _find_col(df_sheet, colmap["call_id"])
    sheet_ids = set(df_sheet[id_col2].map(lambda v: str(int(float(v))) if v else ""))
    sc.check("задание 2: лист «%s» содержит все строки задания 2" % f["new_sheet"],
             set(t2["call_id"].astype(str)) <= sheet_ids)

    # 9. аудиторы
    from demo.task_builder import _find_col

    def _fill_share(sheet_name):
        df = sheet_store.read_sheet(sc.cfg, sheet_name)
        id_col = _find_col(df, colmap["call_id"])
        vyv_col = _find_col(df, "Триггер выявлен")
        filled = df[df[vyv_col].astype(str).str.strip() != ""]
        task_rows = df[df[id_col].astype(str).str.strip() != ""]
        return len(filled), len(task_rows)

    filled1, total1 = _fill_share("Задание от 09.12.2026")
    filled2, total2 = _fill_share("Задание от 07.12.2026")
    sc.check("аудиторы: ~85% строк каждого задания заполнено",
             abs(filled1 - round(total1 * 0.85)) <= 1 and abs(filled2 - round(total2 * 0.85)) <= 1)
    sc.check("аудиторы: даты аудита в пределах своих недель",
             _dates_in_range(sheet_store.read_sheet(sc.cfg, "Задание от 09.12.2026"),
                             "2026-12-01", "2026-12-04")
             and _dates_in_range(sheet_store.read_sheet(sc.cfg, "Задание от 07.12.2026"),
                                 "2026-12-07", "2026-12-11"))

    # 10. отчёты
    sc.check("отчёты: два резерва создано, повторно резервов не добавилось",
             f["backups_after_week1"] >= 1 and f["backups_after_week2"] > f["backups_after_week1"]
             and f["backups_after_repeat"] == f["backups_after_week2"])
    sc.check("отчёты: повторный прогон — 0 записей",
             f["res3"]["info"]["новых"] == 0)
    sc.check("отчёты: selftest пройден в обоих выпусках",
             f["res1"]["ok"] and f["res2"]["ok"] and f["res3"]["ok"])
    sc.check("отчёты: 8 файлов отчётов", f["report_files"] == 8)

    from openpyxl import load_workbook
    from reports.build_reports import all_data_stats
    from reports.week import out_names
    report_root = config_default.resolve_path(sc.cfg["paths"]["reports_dir"])
    expected_stats = all_data_stats(f["dataset_path"], "2026-11-01", "2026-11-30",
                                   sc.cfg["reports"]["excluded_triggers"])[:2]
    dynamics_ok = branches_ok = True
    expected_periods = []
    accumulation_ok = True
    for folder, start, end in [("07.12.2026", "2026-11-30", "2026-12-04"),
                               ("14.12.2026", "2026-12-07", "2026-12-11")]:
        names = out_names(start, end)
        def report_path(kind):
            return os.path.join(report_root, folder, names[kind])
        wb = load_workbook(report_path("dyn"), read_only=True, data_only=True)
        rows = list(wb["Динамика"].values)
        dynamics_ok &= (rows[0][1] == "Ноябрь 2026"
                        and tuple(row[1] for row in rows[2:4]) == expected_stats == (7871, 1717)
                        and abs(rows[3][2] - 1717 / 7871) < 1e-10
                        and abs(rows[5][2] - (971 if folder == "07.12.2026" else 1082) / 2015) < 1e-10
                        and all(isinstance(row[2], (int, float)) for row in rows[2:]))
        wb.close()
        expected_periods.append(f"Период {pd.Timestamp(start):%d.%m.%Y} - {pd.Timestamp(end):%d.%m.%Y}")
        for kind, first_row in [("throughput", 3), ("result", 2)]:
            wb = load_workbook(report_path(kind), read_only=True, data_only=True)
            branch_rows = list(wb["По филиалам"].values)[first_row - 1:]
            branches_ok &= bool(branch_rows) and all(isinstance(row[1], int) for row in branch_rows)
            if kind == "throughput":
                labels = [row[0] for row in wb["По аудиторам"].values]
                accumulation_ok &= all(labels.count(label) == 1 for label in expected_periods)
            wb.close()
    sc.check("Динамика: ноябрь, строки датасета совпали, доли заполнены", dynamics_ok)
    sc.check("выработка: оба блока периода сохранены без дублей", accumulation_ok)
    sc.check("филиалы: оба вида отчётов содержат числовую детализацию", branches_ok)

    print()
    total = len(sc.checks)
    passed = sum(1 for _label, ok in sc.checks if ok)
    for label, ok in sc.checks:
        mark = "[OK]" if ok else "[FAIL]"
        print(f"  {mark}  {label}")
    print()
    if passed == total:
        pr.ok(f"Самопроверка сценария: {passed}/{total}")
    else:
        pr.err(f"Самопроверка сценария: {passed}/{total}")
    return passed == total


def _dates_in_range(df, d_from, d_to):
    dates_col = pd.to_datetime(df["Дата"], format="%d.%m.%Y", errors="coerce").dropna()
    if len(dates_col) == 0:
        return False
    return (dates_col >= pd.Timestamp(d_from)).all() and (dates_col <= pd.Timestamp(d_to)).all()


# ---------------------------------------------------------------- CLI
STAGES = [
    ("init", lambda sc: stage_init(sc)),
    ("period", lambda sc: stage_period(sc)),
    ("warehouse", lambda sc: stage_warehouse(sc, pr.Stages(TOTAL_STAGES))),
    ("dictionary", lambda sc: stage_dictionary(sc, pr.Stages(TOTAL_STAGES))),
    ("dataset", lambda sc: stage_dataset(sc, pr.Stages(TOTAL_STAGES))),
    ("task", lambda sc: stage_task(sc, pr.Stages(TOTAL_STAGES))),
    ("housekeeping", lambda sc: stage_housekeeping(sc, pr.Stages(TOTAL_STAGES))),
    ("publish", lambda sc: stage_publish(sc, pr.Stages(TOTAL_STAGES))),
    ("second_run", lambda sc: stage_second_run(sc, pr.Stages(TOTAL_STAGES))),
    ("simulate_auditors", lambda sc: stage_simulate_auditors(sc)),
    ("reports", lambda sc: stage_reports(sc)),
    ("summary", lambda sc: stage_summary(sc)),
]


def main():
    parser = argparse.ArgumentParser(description="Сценарий демо-конвейера аудита звонков")
    parser.add_argument("--all", action="store_true", default=True,
                        help="полный прогон всех этапов (по умолчанию)")
    parser.add_argument("--stage", metavar="ИМЯ", default=None,
                        help="пройти этапы до указанного включительно")
    parser.add_argument("--list", action="store_true", help="показать этапы и выйти")
    args = parser.parse_args()

    if args.list:
        pr.banner("ЭТАПЫ СЦЕНАРИЯ")
        for i, (name, _fn) in enumerate(STAGES, 1):
            print(f"  {i:>2}. {name}")
        return 0

    names = [n for n, _ in STAGES]
    if args.stage:
        if args.stage not in names:
            pr.err(f"Неизвестный этап: {args.stage}. Доступны: --list")
            return 2
        upto = names.index(args.stage) + 1
    else:
        upto = len(STAGES)

    pr.banner("КОНВЕЙЕР АУДИТА ЗВОНКОВ КОНТАКТ-ЦЕНТРА")
    sc = Scenario()
    # этап summary выполняется отдельно: он нужен только при полном прогоне
    for name, fn in STAGES[:upto if args.stage else len(STAGES) - 1]:
        fn(sc)
        print()

    if args.stage:
        return 1 if args.stage == "summary" and not all(ok for _, ok in sc.checks) else 0
    return 0 if stage_summary(sc) else 1


if __name__ == "__main__":
    sys.exit(main())
