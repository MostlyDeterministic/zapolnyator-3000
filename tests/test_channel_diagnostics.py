"""Полностью синтетические ТБ и ИО; производственные файлы не входят в тесты."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path

from odf.opendocument import OpenDocumentSpreadsheet
from odf.table import Table, TableCell, TableRow, CoveredTableCell
from odf.text import P, Span
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import fill_signals_ods as z


CAB = "TEST.УСО"
DIO = tuple((kind, str(n)) for kind in ("DI", "DO") for n in range(1, 17))
AIO = (("AI", "1"), ("AI", "3"), ("AI", "5"), ("AO", "1"), ("AO", "2"))


def cell(value):
    if value is None:
        return CoveredTableCell()
    c = TableCell(valuetype="string")
    if value != "":
        c.addElement(P(text=str(value)))
    return c


def row(table, values):
    r = TableRow()
    for v in values:
        r.addElement(cell(v))
    table.addElement(r)


def simple_table(doc, name, markers):
    t = Table(name=name)
    doc.spreadsheet.addElement(t)
    row(t, [""])
    row(t, [""])
    row(t, markers)
    row(t, [""])
    return t


def make_fixture(path, *, dio_generated=DIO, unknown=True, network=True,
                 with_modules=True, conflict=False):
    """Схема соответствует маркерам ИО; номера заданы явным списком в шаблоне."""
    doc = OpenDocumentSpreadsheet()
    sig = simple_table(doc, "Сигналы", ["%uso%", "%rack%", "%mobPos%", "%modName%",
        "%chanel%", "%!LinkType?%", "%XT%", "%ID%", "%caption%"])
    for kind, n in dio_generated:
        row(sig, [CAB, "A1", "11", "DIO-34A", n, "id" + kind, "", "", ""])
    for kind, n in AIO:
        # AI 3 физически допустим, но намеренно отсутствует в сгенерированном листе.
        if (kind, n) != ("AI", "3"):
            row(sig, [CAB, "A1", "12", "SYNTH-AIO", n, "id" + kind, "", "", ""])
    row(sig, [CAB, "A1", "13", "SYNTH-RS", "", "", "", "", ""])
    if unknown:
        row(sig, [CAB, "A1", "14", "UNKNOWN", "1", "idDI", "", "", ""])
    row(sig, [CAB, "A1", "11", "DIO-34A", "", "idDiag", "", "KEEP_DIAG", ""])

    if with_modules:
        mods = simple_table(doc, "Модули", ["%uso%", "%rack%", "%modN%", "%mobPos%",
            "%modName%", "%!Template?%", "%modName%"])
        templ = simple_table(doc, "Сигналы-шэ", ["%chanel%", "%!LinkType?%", "%!Template?%"])
        cat = Table(name="Модули-шэ")
        doc.spreadsheet.addElement(cat)
        for _ in range(3):
            row(cat, [""])
        row(cat, ["Модуль", "Тип", "Шаблон генерации", "DI", "DO"])
        row(cat, [""])
        row(cat, [""])
        cur = 5
        for model, typ, channels, slot in (
            ("DIO-34A", "DIO", DIO, 11),
            ("SYNTH-AIO", "AIO", AIO, 12),
            ("SYNTH-RS", "RS", (), 13),
        ):
            nrows = len(channels) or 1
            ref = f"$'Сигналы-шэ'.$A${cur}:$C${cur + nrows - 1}"
            row(cat, [model, typ, ref, "2", "2"])  # не количество физических каналов!
            row(mods, [CAB if slot == 11 else None, "A1" if slot == 11 else None,
                       "999", str(slot), model, ref if not (conflict and slot == 11) else "bad", model])
            if channels:
                for kind, n in channels:
                    if kind == "DI" and n == "16":
                        # Номер в стилизованном span: диапазон нельзя терять.
                        r = TableRow()
                        c = TableCell(valuetype="string")
                        para = P()
                        para.addElement(Span(text=n))
                        c.addElement(para)
                        r.addElement(c)
                        r.addElement(cell("id" + kind))
                        r.addElement(cell(""))
                        templ.addElement(r)
                    else:
                        row(templ, [n, "id" + kind, ""])
            else:
                row(templ, ["", "", "$'Сети-шэ'.$A$5:$B$6" if network else ""])
            cur += nrows
        if unknown:
            row(mods, [None, None, "999", "14", "UNKNOWN", "", "UNKNOWN"])
        if network:
            nets = simple_table(doc, "Сети-шэ", ["%chanel%", "%!LinkType?%"])
            row(nets, ["1", "idDiagNet"])
            row(nets, ["3", "idDiagNet"])
    doc.save(str(path))


def make_xlsx(path, records):
    w = Workbook()
    sheet = w.active
    sheet.title = "Печать"
    for lineno, slot, kind, ch, identifier in records:
        sheet.cell(lineno, 3, identifier)
        sheet.cell(lineno, 4, "Описание " + str(lineno))
        sheet.cell(lineno, 5, kind)
        sheet.cell(lineno, 6, "А1")  # Cyrillic A
        sheet.cell(lineno, 7, slot)
        sheet.cell(lineno, 8, ch)
        sheet.cell(lineno, 13, "XT1")
    w.save(path)
    w.close()


def read_ids(path):
    d = z.load(str(path))
    t = next(t for t in d.spreadsheet.getElementsByType(Table) if t.getAttribute("name") == "Сигналы")
    return {(r[2], r[5], r[4]): r[7] for f, _, r in z.logical_table_rows(t, 9) if f >= 5}


class ChannelDiagnosticsTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.ods = self.root / "IO.ods"
        self.xlsx = self.root / ("8. Шкаф " + CAB + " - ТБ.xlsx")

    def execute(self, records, **kwargs):
        make_fixture(self.ods, **kwargs)
        make_xlsx(self.xlsx, records)
        before_ods = self.ods.read_bytes()
        before_xlsx = self.xlsx.read_bytes()
        stats = z.fill_ods(self.ods, legacy=True)
        self.assertEqual(self.xlsx.read_bytes(), before_xlsx)
        self.assertEqual(Path(stats["backup_path"]).read_bytes(), before_ods)
        return stats

    def test_dio_boundaries_two_directions_and_exact_excel_rows(self):
        records = [
            (5, 11, "DM01-3", "IN1", "CАT"),       # normalization and first-wins
            (6, 11, "DM01-3", "OUT1", "OUT_TAG"),
            (7, 11, "DM01-3", "IN16", "IN16"),
            (8, 11, "DM01-3", "OUT16", "OUT16"),
            (10, 11, "DM", "IN0", "BAD"),
            (12, 11, "DM", "IN17", "BAD"),
            (270, 11, "DM01-3", "IN112", "BAD"),
            (271, 11, "DM01-3", "IN19", "BAD"),
            (300, 11, "DI", "IN1", "DUP"),
            (301, 11, "DI", None, None),           # служебная строка
            (302, 11, "DI", "IN2", None),          # резерв без ID
        ]
        stats = self.execute(records)
        self.assertEqual(stats["channel_counts"]["out_of_range"], 4)
        self.assertEqual(stats["channel_counts"]["invalid_format"], 0)
        self.assertEqual(stats["duplicate_keys"], 1)
        self.assertEqual(stats["rows_filled"], 5)
        self.assertEqual(stats["channel_blocked_keys"], 4)
        self.assertEqual(stats["index_rows"] - stats["usable_index_rows"], 4)
        self.assertEqual([x["row"] for x in stats["channel_issues"]], [10, 12, 270, 271])
        self.assertEqual(stats["channel_issues"][-1]["allowed"], "IN1–IN16")
        self.assertEqual(stats["channel_issues"][-1]["module_type"], "DIO-34A")
        self.assertEqual(stats["channel_issues"][-1]["raw_type"], "DM01-3")
        ids = read_ids(self.ods)
        self.assertEqual(ids["11", "idDI", "1"], "CAT")
        self.assertEqual(ids["11", "idDO", "1"], "OUT_TAG")
        self.assertEqual(ids["11", "idDiag", ""], "KEEP_DIAG")

    def test_malformed_direction_missing_and_sparse(self):
        records = [
            (10, 11, "DI", "IN-1", "BAD_FIRST"),  # старый парсер -> DI1
            (11, 11, "DI", "IN1", "DUP_VALID"),   # не продвигаем дубликат
            (12, 11, "DI", "IN+2", "BAD"),
            (13, 11, "DI", "IN3.2", "BAD"),
            (14, 11, "DI", "junk4", "BAD"),
            (15, 11, "DM", "IN", "BAD_NO_DIGITS"),
            (16, 11, "DI", "OUT5", "WRONG_DIR"),
            (17, 11, "AI", "IN1", "WRONG_KIND"),
            (18, 12, "AI", "IN2", "HOLE"),
            (19, 12, "AI", "IN3", "MISSING"),
            (20, 12, "AI", "IN5", "OK"),
            (21, 12, "AO", "OUT2", "OK2"),
            (22, 99, "DI", "IN1", "MISSING_MOD"),
            (23, 14, "DI", "1", "UNKNOWN_MATCH"),
            (24, 14, "DI", "99", "UNKNOWN_MISS"),
            (25, 12, "AO", "IN1", "WRONG_DIR"),
        ]
        stats = self.execute(records)
        self.assertEqual(stats["channel_counts"], {"out_of_range": 1, "invalid_format": 5,
            "incompatible_kind": 3, "missing_signal": 1, "unconfirmed": 2})
        self.assertEqual(stats["duplicate_keys"], 1)
        self.assertEqual(stats["missing_modules"], [(CAB.casefold(), "A1", "99")])
        self.assertEqual(stats["rows_filled"], 3)
        issues = {x["row"]: x for x in stats["channel_issues"]}
        self.assertEqual(issues[18]["allowed"], "IN1, IN3, IN5")
        self.assertEqual(issues[19]["category"], "missing_signal")
        self.assertEqual(read_ids(self.ods)["11", "idDI", "1"], "")
        self.assertEqual(read_ids(self.ods)["14", "idDI", "1"], "UNKNOWN_MATCH")

    def test_valid_first_survives_invalid_duplicate(self):
        stats = self.execute([(5, 11, "DI", "IN1", "FIRST"),
                              (7, 11, "DI", "IN-1", "BAD_SECOND"),
                              (9, 11, "DM", "ОUТ 16", "OUT_OK")])
        self.assertEqual(stats["duplicate_keys"], 1)
        self.assertEqual(stats["channel_counts"]["invalid_format"], 1)
        self.assertEqual(stats["channel_blocked_keys"], 0)
        self.assertEqual(stats["rows_filled"], 2)
        self.assertEqual(read_ids(self.ods)["11", "idDI", "1"], "FIRST")
        self.assertEqual(read_ids(self.ods)["11", "idDO", "16"], "OUT_OK")

    def test_source_paths_sort_and_raw_display(self):
        make_fixture(self.ods)
        (self.root / "a").mkdir()
        (self.root / "b").mkdir()
        make_xlsx(self.root / "b" / self.xlsx.name, [(270, 11, "DI", " IN19 ", "BAD")])
        make_xlsx(self.root / "a" / self.xlsx.name, [(271, 11, "DI", "IN19", "BAD")])
        stats = z.fill_ods(self.ods, create_backup=False, legacy=True)
        issues = stats["channel_issues"]
        self.assertEqual([x["file"].split("/")[0] for x in issues], ["a", "b"])
        self.assertEqual([x["row"] for x in issues], [271, 270])
        self.assertEqual(issues[1]["raw_channel"], " IN19 ")
        self.assertEqual(stats["duplicate_keys"], 1)
        self.assertEqual(stats["channel_blocked_keys"], 1)

    def test_rs_separate_scope_exact_set_no_false_missing_signal(self):
        stats = self.execute([(5, 13, "RS-485", "1", None),
                              (7, 13, "RS-485", "3", "RS3"),
                              (9, 13, "RS-485", "2", "BAD"),
                              (11, 13, "RS-485", "-1", "BAD")])
        self.assertEqual(stats["rs_channels_total"], 4)
        self.assertEqual(stats["rs_channels_valid"], 2)
        self.assertEqual(stats["channel_counts"]["out_of_range"], 1)
        self.assertEqual(stats["channel_counts"]["invalid_format"], 1)
        self.assertEqual(stats["channel_counts"]["missing_signal"], 0)
        self.assertEqual(stats["channel_issues"][0]["allowed"], "1, 3")

    def test_rs_without_template_is_only_unconfirmed(self):
        stats = self.execute([(5, 13, "RS-485", "3", "RS3")], network=False)
        self.assertEqual(stats["channel_counts"]["unconfirmed"], 1)
        self.assertEqual(stats["channel_counts"]["out_of_range"], 0)
        self.assertEqual(stats["rs_channels_valid"], 0)

    def test_no_inventory_retains_legacy_matching_but_not_false_range(self):
        stats = self.execute([(5, 11, "DM", "1", "OK"),
                              (9, 11, "DM", "IN112", "UNKNOWN")], with_modules=False)
        self.assertEqual(stats["channel_counts"]["unconfirmed"], 2)
        self.assertEqual(stats["rows_filled"], 1)
        self.assertEqual(stats["channel_counts"]["out_of_range"], 0)

    def test_conflicting_template_is_not_proof(self):
        stats = self.execute([(5, 11, "DI", "IN1", "OK"),
                              (9, 11, "DI", "IN112", "UNKNOWN")], conflict=True)
        self.assertEqual(stats["channel_counts"]["unconfirmed"], 2)
        self.assertEqual(stats["rows_filled"], 1)

    def test_proven_bad_channel_is_not_filled_even_if_generated(self):
        stats = self.execute([(5, 11, "DI", "IN19", "BAD")],
                             dio_generated=DIO + (("DI", "19"),))
        self.assertEqual(stats["channel_counts"]["out_of_range"], 1)
        self.assertEqual(stats["rows_filled"], 0)
        self.assertEqual(read_ids(self.ods)["11", "idDI", "19"], "")

    def test_structured_output_is_additive_and_sorted(self):
        make_fixture(self.ods)
        make_xlsx(self.xlsx, [(271, 11, "DM", "IN19", "BAD"),
                             (270, 11, "DM", "IN112", "BAD"),
                             (6, 11, "DI", "IN1", "FIRST"),
                             (7, 11, "DI", "IN1", "DUP")])
        proc = subprocess.run([sys.executable, str(Path(z.__file__)), str(self.ods), "--legacy-signals",
                               "--structured-output", "--no-backup"],
                              capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("DUPLICATE_KEYS_COUNT: 1", proc.stdout)
        self.assertIn("NEW_MODULES_COUNT: 0", proc.stdout)
        counts = [json.loads(x.split(": ", 1)[1]) for x in proc.stdout.splitlines()
                  if x.startswith("CHANNEL_COUNT: ")]
        issues = [json.loads(x.split(": ", 1)[1]) for x in proc.stdout.splitlines()
                  if x.startswith("CHANNEL_ISSUE: ")]
        self.assertEqual(len(counts), 5)
        self.assertEqual(counts[-1]["category"], "out_of_range")
        self.assertEqual(counts[-1]["count"], 2)
        lines = proc.stdout.splitlines()
        heading = lines.index("Список замечаний по каналам XLSX:")
        self.assertTrue(lines[heading - 1].startswith("CHANNEL_COUNT: "))
        self.assertEqual(json.loads(lines[heading - 1].split(": ", 1)[1])["count"], 2)
        self.assertEqual([x["row"] for x in issues], [270, 271])
        self.assertEqual(issues[0]["file"], self.xlsx.name)
        self.assertEqual(issues[0]["sheet"], "Печать")
        self.assertEqual(issues[0]["display_file"], self.xlsx.stem)
        self.assertEqual(issues[0]["display_module"], "A1.11")
        self.assertEqual(issues[0]["display_channel"], "IN112")
        self.assertEqual(issues[0]["label"], "Канал вне диапазона")
        self.assertIn("лист «Печать»", issues[0]["message"])
        self.assertFalse(list(self.root.glob("*.backup_before_fill_*.ods")))
        self.assertNotIn("Резервная копия:", proc.stdout)

    def test_compact_console_and_backup_order(self):
        make_fixture(self.ods)
        make_xlsx(self.xlsx, [(270, 11, "DM", "IN112", "BAD")])
        original = self.ods.read_bytes()
        proc = subprocess.run([sys.executable, str(Path(z.__file__)), str(self.ods), "--legacy-signals"],
                              capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        lines = proc.stdout.splitlines()
        self.assertIn("LEGACY", lines[0])
        lines=lines[1:]
        self.assertTrue(lines[0].startswith("Резервная копия: "))
        self.assertEqual(lines[1], "Готово.")
        self.assertEqual(Path(lines[0].split(": ", 1)[1]).read_bytes(), original)
        heading = lines.index("Список замечаний по каналам XLSX:")
        self.assertEqual(lines[heading - 1], "Канал вне диапазона (XLSX): 1")
        self.assertEqual(lines[heading + 1],
                         f"  - {self.xlsx.stem}: A1.11, канал IN112, DIO-34A, "
                         "строка XLSX: 270, Канал вне диапазона")
        skipped = [line for line in lines if line.startswith("Пропущено")]
        self.assertEqual(len(skipped), 1)
        for label in ("idDiag", "без типа", "без файла", "без модуля", "без канала"):
            self.assertIn(label, skipped[0])


if __name__ == "__main__":
    unittest.main()
