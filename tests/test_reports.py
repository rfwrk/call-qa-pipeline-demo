# -*- coding: utf-8 -*-
"""Отчёты: меры, недели, имена файлов, DRY_RUN, STRICT."""
import os
import datetime as dt

import pandas as pd
import pytest

from reports.week import resolve_week, release_date, out_names
from reports.build_reports import (
    Warnings, load_ledger, measures, slice_period, all_data_stats,
    latest_output, NOT_FOUND,
)
from reports.ledger import LEDGER_COLUMNS


def _week_df():
    df = pd.DataFrame({
        "Дата аудита": ["2026-12-01", "2026-12-01", "2026-12-02", "2026-12-03"],
        "Логин аудитора": ["PetrovaIM", "PetrovaIM", "SidorovPK", "OrlovDN"],
        "ID звонка": [400001, 400001, 400002, 400003],   # один звонок — две категории
        "Категория нарушения": ["Грубая интонация", "Не названа компания", "Грубая интонация", "Грубая интонация"],
        "Триггер выявлен": ["Да", "Да", "Нет", "Проблема со звуком"],
        "Вид присутствия": ["Полный", "Полный", "Полный", "Полный"],
        "Триггер": ["слушайте", "компания", "автоинформатор", "автоинформатор"],
        "Контекст триггера": ["Да", "Нет", "Да", "Да"],
        "Комментарий": ["", "", "", ""],
        "Техническое срабатывание": ["верно", "верно", "верно", "верно"],
        "Слово, созвучное с триггером": ["", "", "", ""],
        "Тайм-код триггера": ["", "", "", ""],
        "Сторона триггера": ["оператор", "оператор", "оператор", "оператор"],
        "Дата заказа": ["2026-11-28", "2026-11-28", "2026-11-29", "2026-11-30"],
        "№": [1, 2, 3, 4],
    })
    return load_ledger(df)


def test_unique_calls_not_rows():
    """Звонок с двумя категориями — ОДИН уникальный звонок."""
    r = measures(_week_df())
    assert r["строк"] == 4
    assert r["звонков"] == 3


def test_excluded_trigger_not_counted():
    """Исключаемый триггер («автоинформатор») не считается нарушением."""
    r = measures(_week_df(), excluded_triggers=["автоинформатор", "голосовое меню"])
    assert r["категория|Грубая интонация"] == 1
    r2 = measures(_week_df(), excluded_triggers=[])
    assert r2["категория|Грубая интонация"] == 2


def test_measures_basic():
    r = measures(_week_df())
    assert r["подтверждено"] == 3
    assert r["не выявлен"] == 1
    assert r["плохая запись"] == 1
    assert r["сторона оператора"] == 3
    assert r["в контексте"] == 2
    assert r["вне контекста"] == 1


def test_resolve_week_explicit_and_auto():
    assert resolve_week("2026-11-30", "2026-12-04") == ("2026-11-30", "2026-12-04")
    # среда -> прошлая неделя пн-пт
    wf, wt = resolve_week(None, None, today=dt.date(2026, 12, 9))
    assert wf == "2026-11-30" and wt == "2026-12-04"
    # суббота -> текущая неделя
    wf, wt = resolve_week(None, None, today=dt.date(2026, 12, 12))
    assert wf == "2026-12-07" and wt == "2026-12-11"
    with pytest.raises(ValueError):
        resolve_week("2026-11-30", None)


def test_release_date_is_monday():
    assert release_date("2026-12-04") == dt.date(2026, 12, 7)
    assert release_date("2026-12-06") == dt.date(2026, 12, 7)   # вс -> тоже пн
    assert release_date("2026-12-07") == dt.date(2026, 12, 14)  # пн недели -> следующий пн


def test_out_names():
    names = out_names("2026-11-30", "2026-12-04")
    assert names["throughput"].startswith("07_12_26_Отчет_по_выработке_аудиторов_за_период_30_11-04_12_")
    assert "Проверка_аудита_за_период_с_30_ноября_по_4_декабря_2026_года" in names["check"]
    assert names["result"].startswith("07_12_26_Результат_аудита_по_нарушениям__аудит_за_период_30_11_2026-04_12_2026_")
    assert names["dyn"] == "07_12_26_Динамика_результатов_аудита.xlsx"


def test_all_data_stats():
    from demo.config_default import ROOT
    path = os.path.join(ROOT, "datagen", "assets", "housekeeping", "dataset_05_2026.csv")
    total, errors, last = all_data_stats(path, "2026-05-01", "2026-05-31",
                                         excluded_triggers=["автоинформатор", "голосовое меню"])
    assert total > 0
    assert errors > 0
    assert str(last)[:10].startswith("2026-05")


def test_latest_output(tmp_path):
    d1 = tmp_path / "01.12.2026"; d1.mkdir()
    d2 = tmp_path / "08.12.2026"; d2.mkdir()
    (d1 / "01_12_26_Динамика_результатов_аудита.xlsx").write_bytes(b"x")
    (d2 / "08_12_26_Динамика_результатов_аудита.xlsx").write_bytes(b"x")
    found = latest_output(str(tmp_path), "07_12_26_Динамика")
    assert found is None
    # ищет по любому префиксу вида отчёта, дата — из имени
    (d2 / "07_12_26_Динамика_результатов_аудита.xlsx").write_bytes(b"y")
    found = latest_output(str(tmp_path), "07_12_26_Динамика")
    assert found and "08.12.2026" in found


def test_strict_warning_stops():
    w = Warnings(strict=True)
    with pytest.raises(RuntimeError):
        w("что-то не так")


def test_warning_collected():
    w = Warnings(strict=False)
    w("предупреждение раз")
    assert w.items == ["предупреждение раз"]


@pytest.fixture
def isolated_reports(tmp_repo, monkeypatch):
    from demo import config_default
    import reports.run_reports as runner
    monkeypatch.setattr(config_default, "ROOT", tmp_repo)
    monkeypatch.setattr(config_default, "CONFIG_PATH", os.path.join(tmp_repo, "config.json"))
    monkeypatch.setattr(runner, "ROOT", tmp_repo)
    cfg = config_default.load_config()
    cfg["paths"]["dictionary_path"] = "output/dictionary/dictionary_branches_filled.xlsx"
    return tmp_repo, cfg


def _state_bytes(root):
    from pathlib import Path
    root = Path(root)
    return {str(p.relative_to(root)): p.read_bytes()
            for parent in (root / "output", root / "sheets")
            for p in parent.rglob("*") if p.is_file()} | {"config.json": (root / "config.json").read_bytes()}


def test_dry_run_changes_no_files(isolated_reports):
    root, cfg = isolated_reports
    from reports.run_reports import run_reports
    before = _state_bytes(root)
    result = run_reports(cfg, "2026-11-30", "2026-12-04",
                         today=dt.date(2026, 12, 7), dry_run=True, strict=True)
    assert result["ok"] and result["reports"] == []
    assert _state_bytes(root) == before


@pytest.mark.parametrize("strict", [False, True])
def test_corrupt_live_anchor_blocks_reports(isolated_reports, strict):
    root, cfg = isolated_reports
    from pathlib import Path
    from openpyxl import load_workbook
    from demo.stable_io import save_workbook
    from reports.run_reports import run_reports
    path = Path(root) / "output/audit_ledger.xlsx"
    wb = load_workbook(path)
    ws = wb["ledger"]
    headers = [c.value for c in ws[1]]
    changed = 0
    for row in ws.iter_rows(min_row=2):
        date = pd.Timestamp(row[headers.index("Дата аудита")].value)
        if pd.Timestamp("2026-11-16") <= date <= pd.Timestamp("2026-11-20"):
            row[headers.index("Триггер выявлен")].value = "Нет"
            changed += 1
    assert changed == 100
    save_workbook(wb, path)
    before = _state_bytes(root)
    if strict:
        with pytest.raises(RuntimeError, match="самопроверка"):
            run_reports(cfg, "2026-11-30", "2026-12-04", strict=True)
        import subprocess
        import sys
        process = subprocess.run(
            [sys.executable, "-m", "reports.run_reports", "--week-from", "2026-11-30",
             "--week-to", "2026-12-04", "--today", "2026-12-07", "--strict"],
            cwd=root, capture_output=True, text=True, encoding="utf-8")
        assert process.returncode == 1
        assert "FAIL" in process.stdout and "отчёты не собираются" in process.stdout
    else:
        result = run_reports(cfg, "2026-11-30", "2026-12-04")
        assert not result["ok"] and not result["reports"]
    assert _state_bytes(root) == before


def test_empty_week_stops_without_writes(isolated_reports):
    root, cfg = isolated_reports
    from reports.run_reports import run_reports
    before = _state_bytes(root)
    result = run_reports(cfg, "2026-11-23", "2026-11-27")
    assert not result["ok"] and not result["reports"]
    assert _state_bytes(root) == before


def test_previous_report_uses_kind_and_calendar_order(tmp_path):
    # Декабрь лексикографически раньше ноября; будущий выпуск не годится.
    for stamp in ("30_11_26", "07_12_26", "14_12_26", "21_12_26"):
        folder = tmp_path / stamp
        folder.mkdir()
        (folder / f"{stamp}_Отчет_по_выработке_аудиторов_за_период_x.xlsx").touch()
    result = latest_output(str(tmp_path), "Отчет_по_выработке_аудиторов_за_период_",
                           before=dt.date(2026, 12, 14))
    assert os.path.basename(result).startswith("07_12_26_")


def test_months_in_boundary_week():
    from reports.week import months_in_week
    assert months_in_week("2026-11-30", "2026-12-04") == ["2026-11", "2026-12"]
    assert months_in_week("2026-12-28", "2027-01-01") == ["2026-12", "2027-01"]
    with pytest.raises(ValueError):
        months_in_week("2026-12-04", "2026-11-30")


def test_dynamics_uses_order_month_and_has_shares(tmp_path):
    from openpyxl import load_workbook
    from reports.build_reports import write_dynamics_report, DYN_LABELS, CATEGORIES
    path = tmp_path / "dyn.xlsx"
    # Аудит в декабре, заказ в ноябре: проверка входит в ноябрь.
    pairs = {(400001, "Грубая интонация"), (400001, "Не названа компания"),
             (400004, "Грубая интонация")}
    write_dynamics_report(_week_df(), "2026-11", (100, 20, pairs), str(path),
                          excluded_triggers=["автоинформатор"])
    wb = load_workbook(path, data_only=True)
    ws = wb["Динамика"]
    rows = {r[0]: r[1:] for r in list(ws.values)[2:]}
    assert ws.cell(1, 2).value == "Ноябрь 2026"
    assert rows["Всего звонков (датасет)"] == (100, 1)
    assert rows["С нарушениями (датасет)"] == (20, 0.2)
    assert rows["Проверено аудитом (звонков)"] == (3, 0.03)
    assert rows["Строк проверок"] == (4, pytest.approx(2 / 3))
    assert rows["Грубая интонация"][0] == 1
    assert len(rows) == len(DYN_LABELS) == 10 + len(CATEGORIES)
    assert all(isinstance(row[1], (int, float)) for row in rows.values())
    wb.close()


def test_dynamics_replaces_month_pair_without_shifting_rows(tmp_path):
    from openpyxl import load_workbook
    from reports.build_reports import write_dynamics_report
    first, second = tmp_path / "first.xlsx", tmp_path / "second.xlsx"
    write_dynamics_report(_week_df(), "2026-11", (100, 20), str(first))
    write_dynamics_report(_week_df().iloc[:1], "2026-11", (120, 25), str(second), past_path=str(first))
    wb = load_workbook(second, data_only=True)
    ws = wb["Динамика"]
    assert ws.max_column == 3
    assert ws.cell(2, 1).value == "Мера"
    rows = {row[0]: row[1:] for row in list(ws.values)[2:]}
    assert rows["Всего звонков (датасет)"] == (120, 1)
    assert rows["Строк проверок"][0] == 1
    wb.close()
    # Другой месяц добавляет вторую пару, сохраняя ноябрь.
    write_dynamics_report(_week_df(), "2026-12", (80, 10), str(second), past_path=str(second))
    wb = load_workbook(second, data_only=True)
    assert wb["Динамика"].max_column == 5
    assert wb["Динамика"].cell(3, 2).value == 120
    assert wb["Динамика"].cell(3, 4).value == 80
    wb.close()


def test_release_keeps_both_periods_and_fills_branches(isolated_reports):
    from openpyxl import load_workbook
    from reports.run_reports import run_reports
    from pathlib import Path
    root, cfg = isolated_reports
    # Удаляем выпуски: тест обязан воспроизвести подхват сам.
    import shutil
    shutil.rmtree(Path(root) / "output/reports")
    first = run_reports(cfg, "2026-11-30", "2026-12-04", today=dt.date(2026, 12, 7), strict=True)
    second = run_reports(cfg, "2026-12-07", "2026-12-11", today=dt.date(2026, 12, 14), strict=True)
    assert first["ok"] and second["ok"]
    for release in (first, second):
        for path in (release["reports"][0], release["reports"][2]):
            wb = load_workbook(path, data_only=True)
            offset = 2 if "Отчет_по_выработке" in path else 1
            branches = list(wb["По филиалам"].values)[offset:]
            assert len(branches) > 1
            assert all(isinstance(row[1], int) and row[1] > 0 for row in branches)
            expected_rows = 963 if release is first else 145
            assert sum(row[1] for row in branches) == expected_rows
            wb.close()
    path = second["reports"][0]
    wb = load_workbook(path, data_only=True)
    labels = [r[0] for r in wb["По аудиторам"].values]
    for label in ("Период 30.11.2026 - 04.12.2026", "Период 07.12.2026 - 11.12.2026"):
        assert labels.count(label) == 1
    wb.close()
    before = {p: Path(p).read_bytes() for p in second["reports"]}
    run_reports(cfg, "2026-12-07", "2026-12-11", today=dt.date(2026, 12, 14), strict=True)
    assert {p: Path(p).read_bytes() for p in before} == before
