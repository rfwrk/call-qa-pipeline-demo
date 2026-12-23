# -*- coding: utf-8 -*-
"""Хранение заданий и BI-выгрузок: помесячные архивы и проверяемое сжатие CSV.

Задание удаляется после проверки архива. Для CSV требуется совпадение SHA-256
до упаковки и после обратной сборки; при расхождении CSV сохраняется."""

import os
import io
import csv
import time
import codecs
import hashlib
import datetime as dt

import demo.progress as pr
from demo.stable_io import write_zip, read_zip_entries


def months_between(ref_y, ref_m, y, m) -> int:
    """Разница календарных месяцев без учёта числа внутри месяца."""
    return (ref_y - y) * 12 + (ref_m - m)


def parse_dataset_name(fname: str):
    """Извлекает год и месяц BI-файла; чужое имя даёт None."""
    base = os.path.basename(fname)
    if not (base.startswith("dataset_") and base.endswith(".csv")):
        return None
    stem = base[len("dataset_"):-len(".csv")]
    try:
        mm, year = stem.split("_")
        return int(year), int(mm)
    except (ValueError, KeyError):
        return None


def parse_task_name(fname: str):
    """Распознаёт дату выпуска задания по имени qa_task."""
    base = os.path.basename(fname)
    if not (base.startswith("qa_task_") and base.endswith(".xlsx")):
        return None
    stem = base[len("qa_task_"):-len(".xlsx")]
    try:
        d, m, y = stem.split("_")
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def parse_archive_zip_name(fname: str):
    """Читает месяц помесячного архива заданий."""
    base = os.path.basename(fname)
    if not (base.startswith("tasks_") and base.endswith(".zip")):
        return None
    stem = base[len("tasks_"):-len(".zip")]
    try:
        y, m = stem.split("-")
        return int(y), int(m)
    except ValueError:
        return None


def _detect_csv(path):
    """Определяет BOM и переводы строк для точного восстановления CSV."""
    with open(path, "rb") as f:
        sample = f.read(65536)
    enc = "utf-8-sig" if sample.startswith(codecs.BOM_UTF8) else "utf-8"
    term = "\r\n" if b"\r\n" in sample else "\n"
    return enc, term


def _open_stream(path, encoding):
    """Открывает байты CSV, пропуская только ожидаемый UTF-8 BOM."""
    f = open(path, "rb")
    if encoding == "utf-8-sig":
        if f.read(3) != codecs.BOM_UTF8:
            f.seek(0)
    return f


def _file_sha256(path, on_bytes=None) -> str:
    h = hashlib.sha256()
    total = 0
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(4 << 20), b""):
            h.update(chunk)
            total += len(chunk)
            if on_bytes:
                on_bytes(total)
    return h.hexdigest()


def csv_to_parquet(src: str, dst: str, on_progress=None) -> int:
    """Пишет текстовые поля CSV пакетами в Zstandard Parquet; возвращает объём строк."""
    import pyarrow as pa
    import pyarrow.csv as pv
    import pyarrow.parquet as pq

    _BLOCK_MB = 64
    _ROW_GROUP_MB = 128
    _COMPRESSION = "zstd"

    enc, _term = _detect_csv(src)
    parse_opts = pv.ParseOptions(delimiter=",")


    with _open_stream(src, enc) as f:
        head = pv.open_csv(f, read_options=pv.ReadOptions(block_size=1024**2),
                           parse_options=parse_opts)
        cols = head.schema.names

    ctypes = {n: pa.string() for n in cols}
    schema = pa.schema([(n, ctypes[n]) for n in cols])
    convert_opts = pv.ConvertOptions(column_types=ctypes)

    rows = 0
    target_rows = None
    read_opts = pv.ReadOptions(block_size=_BLOCK_MB * 1024**2)
    with _open_stream(src, enc) as f:
        reader = pv.open_csv(f, read_options=read_opts, parse_options=parse_opts,
                             convert_options=convert_opts)
        writer = pq.ParquetWriter(dst, schema, compression=_COMPRESSION)
        try:
            for batch in reader:
                tbl = pa.Table.from_batches([batch], schema=schema)
                if target_rows is None:
                    mb = tbl.nbytes / 1024**2
                    target_rows = max(50_000, int(tbl.num_rows * _ROW_GROUP_MB / max(mb, 0.1)))
                writer.write_table(tbl, row_group_size=target_rows)
                rows += tbl.num_rows
                if on_progress:
                    on_progress(rows)
        finally:
            writer.close()
    return rows


def _roundtrip_sha256(parquet_path: str, enc: str, term: str, on_rows=None) -> str:
    """Вычисляет SHA-256 восстановленного CSV потоково, сохраняя BOM и окончания строк."""
    import pyarrow.parquet as pq
    pf = pq.ParquetFile(parquet_path)
    cols = pf.schema_arrow.names

    h = hashlib.sha256()
    if enc == "utf-8-sig":
        h.update(codecs.BOM_UTF8)

    def emit(rows):
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=",", quotechar='"',
                       quoting=csv.QUOTE_MINIMAL, lineterminator=term)
        w.writerows(rows)
        h.update(buf.getvalue().encode("utf-8"))

    emit([cols])
    done = 0
    for batch in pf.iter_batches(batch_size=200_000):
        d = batch.to_pydict()
        colvals = [d[c] for c in cols]
        emit([["" if v is None else v for v in row] for row in zip(*colvals)])
        done += batch.num_rows
        if on_rows:
            on_rows(done)
    return h.hexdigest()


def verify_parquet_matches_csv(parquet_path: str, csv_path: str,
                               on_bytes=None, on_rows=None) -> bool:
    """Сопоставляет контрольные суммы CSV и его восстановления из Parquet."""
    enc, term = _detect_csv(csv_path)
    try:
        src = _file_sha256(csv_path, on_bytes=on_bytes)
        rt = _roundtrip_sha256(parquet_path, enc, term, on_rows=on_rows)
        return src == rt
    except Exception:
        return False


def _verify_with_progress(pq_path, csv_path):
    ok = verify_parquet_matches_csv(pq_path, csv_path)
    pr.counter_done()
    return ok


def repack_old_datasets(cfg, ref_y, ref_m):
    """Упаковывает месяцы вне окна хранения CSV; удаление разрешено только после сверки."""
    from demo.config_default import resolve_path
    d = resolve_path(cfg["paths"]["bi_dir"])
    keep = cfg["housekeeping"].get("dataset_keep_months", 2)
    if not os.path.isdir(d):
        pr.info("Папка датасетов отсутствует — пропуск.")
        return

    todo = []
    kept_current = 0
    for fname in sorted(os.listdir(d)):
        parsed = parse_dataset_name(fname)
        if not parsed:
            continue
        y, m = parsed
        if months_between(ref_y, ref_m, y, m) < keep:
            kept_current += 1
            continue
        todo.append(fname)

    if not todo:
        pr.info(f"Датасеты: перепаковывать нечего (свежих оставлено {kept_current}).")
        return

    packed = failed = already = 0
    for idx, fname in enumerate(todo, 1):
        csv_path = os.path.join(d, fname)
        pq_path = os.path.splitext(csv_path)[0] + ".parquet"
        sz = os.path.getsize(csv_path) / 1024**2
        pr.info(f"[{idx}/{len(todo)}] {fname}  ({sz:.2f} МБ)")


        if os.path.exists(pq_path):
            pr.info("        parquet уже существует — проверяю сверкой…")
            if _verify_with_progress(pq_path, csv_path):
                os.remove(csv_path)
                pr.ok(f"{fname}: сверка ок — CSV удалён")
                already += 1
                continue
            else:
                os.remove(pq_path)
                pr.warn(f"{fname}: старый parquet не сошёлся — переупаковываю")

        try:
            t0 = time.time()
            n = csv_to_parquet(csv_path, pq_path)
            pr.counter_done()

            ok = _verify_with_progress(pq_path, csv_path)
            if ok:
                os.remove(csv_path)
                pr.ok(f"{fname}: {pr.num(n)} строк, сверка байт-в-байт ок — CSV удалён "
                      f"(всего {time.time()-t0:.0f} c)")
                packed += 1
            else:
                os.remove(pq_path)
                pr.warn(f"{fname}: сверка НЕ прошла — parquet удалён, CSV оставлен (данные целы)")
                failed += 1
        except Exception as e:
            if os.path.exists(pq_path):
                try: os.remove(pq_path)
                except Exception: pass
            pr.warn(f"{fname}: ошибка упаковки ({e}) — CSV оставлен")
            failed += 1

    pr.info(f"Датасеты: упаковано {packed}, уже было {already}, "
            f"оставлено свежих {kept_current}, с проблемами {failed}")


def archive_old_tasks(cfg, today: dt.date):
    """Складывает давние задания по месяцам и удаляет архивы за пределами срока хранения."""
    from demo.config_default import resolve_path
    tasks_dir = resolve_path(cfg["paths"]["tasks_dir"])
    archive_dir = resolve_path(cfg["paths"]["tasks_archive_dir"])
    after = cfg["housekeeping"].get("task_archive_after_months", 2)
    retention = cfg["housekeeping"].get("task_archive_retention_months", 6)

    if not os.path.isdir(tasks_dir):
        pr.info("Папка заданий отсутствует — пропуск.")
        return
    os.makedirs(archive_dir, exist_ok=True)


    archived = skipped = 0
    for fname in sorted(os.listdir(tasks_dir)):
        d = parse_task_name(fname)
        if not d:
            continue
        age = months_between(today.year, today.month, d.year, d.month)
        if age < after:
            skipped += 1
            continue

        src = os.path.join(tasks_dir, fname)
        zip_path = os.path.join(archive_dir, f"tasks_{d.year}-{d.month:02d}.zip")
        try:
            with open(src, "rb") as f:
                raw = f.read()

            entries = []
            if os.path.exists(zip_path):
                entries = read_zip_entries(zip_path)
            previous = [data for name, data in entries if name == fname]
            if previous and previous != [raw]:
                pr.warn(f"{fname}: в архиве другая версия, исходник сохранён")
                skipped += 1
                continue
            if not previous:
                write_zip(zip_path, entries + [(fname, raw)])

            saved = [data for name, data in read_zip_entries(zip_path) if name == fname]
            with open(src, "rb") as current:
                unchanged = current.read() == raw
            if saved == [raw] and unchanged:
                os.remove(src)
                archived += 1
            else:
                pr.warn(f"{fname}: не удалось подтвердить в архиве — исходник оставлен")
        except Exception as e:
            pr.warn(f"{fname}: ошибка архивации ({e}) — исходник оставлен")


    deleted = 0
    for fname in sorted(os.listdir(archive_dir)):
        parsed = parse_archive_zip_name(fname)
        if not parsed:
            continue
        y, m = parsed
        age = months_between(today.year, today.month, y, m)
        if age > retention:
            try:
                os.remove(os.path.join(archive_dir, fname))
                deleted += 1
            except Exception as e:
                pr.warn(f"{fname}: не удалось удалить ({e})")

    pr.info(f"Задания: заархивировано {archived}, оставлено свежих {skipped}, "
            f"удалено архивов старше {retention} мес.: {deleted}")
