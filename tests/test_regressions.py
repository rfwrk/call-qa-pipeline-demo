"""Проверки единиц учёта, защиты истории, книги и резервных копий."""
import datetime as dt
from pathlib import Path
import shutil
import zipfile

from openpyxl import load_workbook
import pandas as pd
import pytest

from demo.config_default import load_config, ROOT
from demo.housekeeping import archive_old_tasks
from demo.sheet_store import XlsxBackend, BOARD_HEADERS
from reports.build_reports import all_data_stats
from reports.ledger import append_to_ledger, make_backup, read_ledger, InvalidLedger


def test_three_categories_one_call(tmp_path):
    path = tmp_path / "calls.csv"
    row = {"ID звонка": 1, "Дата/время звонка": "2026-11-12",
           "Должность оператора": "оператор", "Филиал_Отчёт": "А"}
    for suffix, cat in zip(["", " 1", " 2", " 3", " 4"], "ABCAD"):
        row["Тип нарушения" + suffix] = cat
        row["Триггер нарушения" + suffix] = "голосовое меню" if cat == "D" else "слово"
    pd.DataFrame([row]).to_csv(path, index=False)
    total, errors, _, pairs = all_data_stats(
        str(path), "2026-11-01", "2026-11-30", ["голосовое меню"], include_pairs=True)
    assert total == errors == 1
    assert pairs == {(1, "A"), (1, "B"), (1, "C")}


@pytest.mark.parametrize("release,rows,covered", [
    ("07.12.2026", 1013, 971), ("14.12.2026", 1128, 1082)])
def test_published_ratios(release, rows, covered):
    path = next((Path(ROOT) / "output" / "reports" / release).glob("*Динамика*.xlsx"))
    book = load_workbook(path, data_only=True)
    try:
        sheet = book["Динамика"]
        assert sheet["B4"].value == 1717
        assert sheet["C4"].value == pytest.approx(1717 / 7871)
        assert sheet["B6"].value == rows
        assert sheet["C6"].value == pytest.approx(covered / 2015)
    finally:
        book.close()


def test_archive_conflict_preserves_both(tmp_path):
    cfg = load_config()
    dest = tmp_path / "archive"
    cfg["paths"].update(tasks_dir=str(tmp_path), tasks_archive_dir=str(dest))
    task = tmp_path / "qa_task_15_06_2026.xlsx"
    for payload in (b"first", b"second"):
        task.write_bytes(payload)
        archive_old_tasks(cfg, dt.date(2026, 12, 1))
    with zipfile.ZipFile(dest / "tasks_2026-06.zip") as archive:
        assert archive.read(task.name) == b"first"
    assert task.read_bytes() == b"second"


@pytest.mark.parametrize("duplicate", [True, False])
def test_preflight_leaves_history_intact(tmp_path, duplicate):
    file = tmp_path / "ledger.xlsx"
    shutil.copyfile(Path(ROOT) / "datagen/assets/audit_ledger_seed.xlsx", file)
    original = file.read_bytes()
    row = read_ledger(file).iloc[:1].copy()
    row["ID звонка"] = 88888888
    row["Дата аудита"] = pd.Timestamp("2026-12-01")
    batch = pd.concat([row, row]) if duplicate else row
    with pytest.raises(RuntimeError if duplicate else InvalidLedger,
                       match="повтор ключа" if duplicate else "самопроверка"):
        append_to_ledger(batch, str(file), "2026-11-30", "2026-12-04",
                         str(tmp_path / "backup"), validate=lambda _: False)
    assert file.read_bytes() == original
    assert not (tmp_path / "backup").exists()


def test_new_board(tmp_path):
    cfg = load_config()
    cfg["sheets"]["workbook"] = str(tmp_path / "nested" / "board.xlsx")
    board = XlsxBackend(cfg)
    assert board.read_all(cfg["sheets"]["current_sheet"]) == [BOARD_HEADERS]


def test_three_backups_same_stamp(tmp_path):
    paths = [make_backup(pd.DataFrame({"n": [n]}), "ledger.xlsx", str(tmp_path),
                         stamp="01_12_26") for n in range(3)]
    assert len(set(paths)) == 3
    for i, path in enumerate(paths):
        with zipfile.ZipFile(path) as archive:
            assert archive.read(archive.namelist()[0]).decode("utf-8-sig").splitlines() == ["n", str(i)]


def test_missing_call_id_rejected(tmp_path):
    path = tmp_path / "ledger.xlsx"
    row = read_ledger(Path(ROOT) / "datagen/assets/audit_ledger_seed.xlsx").iloc[:1].copy()
    row["ID звонка"] = None
    with pytest.raises(RuntimeError, match="пустой ID"):
        append_to_ledger(row, str(path), "2026-11-30", "2026-12-04", str(tmp_path))
    assert not path.exists()
