"""Локальные тесты пакетного режима. Имитируют COM, не запускают Access."""
from contextlib import redirect_stdout
from dataclasses import replace
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as NS
from unittest.mock import patch
import json
import unittest

import build_test_copy as batch
from compare_sources import Change


class VBA:
    def __init__(self, text):
        self.lines = text.splitlines()

    @property
    def CountOfLines(self):
        return len(self.lines)

    def Lines(self, i, n):
        return "\r\n".join(self.lines[i-1:i-1+n])

    def ReplaceLine(self, i, s):
        self.lines[i-1] = s

    def InsertLines(self, i, s):
        self.lines[i-1:i-1] = s.split("\r\n")

    def DeleteLines(self, i, n):
        del self.lines[i-1:i-1+n]


class Query:
    Connect = ""
    Type = 0

    def __init__(self, app, name, sql):
        self.app, self.Name, self.text = app, name, sql

    @property
    def SQL(self):
        return self.text

    @SQL.setter
    def SQL(self, new):
        self.app.writes.append(("Queries", self.Name))
        self.text = new.rstrip(";\r\n ") + ";\r\n"


class AccessMock:
    def __init__(self, changes):
        self.writes = []
        self.queries, self.vba = {}, {}
        self.openings = 0
        self.IsCompiled = False
        self.compile_calls = []
        self.modules = [c.name for c in changes if c.kind == "Modules"]
        self.on_reopen = None
        self.reject = None
        self.closed = False
        for c in changes:
            if c.kind == "Queries":
                self.queries[c.name] = Query(self, c.name, c.old)
            else:
                self.vba[c.kind, c.name] = c.old
        self.Modules = NS(Item=lambda name: self.module)
        self.Forms = NS(Item=lambda name: NS(HasModule=True, Module=self.module))
        self.DoCmd = NS(OpenModule=lambda n: self.open("Modules", n),
                        OpenForm=lambda n, view: self.open("Forms", n, view),
                        RunCommand=self.compile,
                        Close=self.close)

    def compile(self, cmd):
        assert cmd == 126 and self.openings == 1
        self.compile_calls.append(list(self.writes))
        self.IsCompiled = True

    def open(self, kind, name, view=1):
        assert view == 1
        self.key = (kind, name)
        self.module = VBA(self.vba[self.key])

    def close(self, kind, name, save):
        assert self.key == ("Forms" if kind == 2 else "Modules", name)
        if save == 1:
            if self.reject == self.key:
                raise ValueError("Имитированная ошибка записи")
            self.writes.append(self.key)
            self.IsCompiled = False
            self.vba[self.key] = batch.read_module(self.module)

    def CurrentDb(self):
        return NS(QueryDefs=NS(Item=self.queries.__getitem__))

    def OpenCurrentDatabase(self, path, exclusive):
        assert exclusive and Path(path).name == "UNVERIFIED.accdb"
        modules = NS(Count=len(self.modules), Item=lambda i: NS(Name=self.modules[i]))
        self.CurrentProject = NS(FullName=path, AllModules=modules)
        self.openings += 1
        if self.openings == 2 and self.on_reopen:
            self.on_reopen()

    def CloseCurrentDatabase(self):
        self.CurrentProject = None

    def Quit(self, mode):
        self.closed = True


class BatchTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "Base_GSO.accdb"
        self.source.write_bytes(b"simulation only")
        self.out = self.root / "test_copies"
        self.items = [
            Change("Forms/А.cls", "А", "Option Explicit\n' OLD", "Option Explicit\n' NEW"),
            Change("Modules/B.bas", "B", "Option Explicit", "Option Explicit\n' TEST"),
            Change("Queries/А.sql", "А", "SELECT 1 AS X;", "SELECT 2 AS X;"),
            Change("Queries/Б.sql", "Б", "SELECT 'A  B' AS X;", "SELECT 'А Б' AS X;"),
            Change("Modules/C.bas", "C", "Option Explicit\n' OLD", "Option Explicit"),
            Change("Forms/D.cls", "D", "Option Explicit", "Option Explicit\n' TEST"),
        ]
        self.app = AccessMock(self.items)

    def build(self, items=None):
        with redirect_stdout(StringIO()):
            return batch.build(self.source, self.out, self.items if items is None else items,
                               lambda _: self.app, snapshot="mock")

    def report(self):
        return json.loads(next(self.out.glob("*/batch_report.json")).read_text(encoding="utf-8"))

    def failed(self):
        with self.assertRaises(RuntimeError):
            self.build()
        self.assertFalse(list(self.out.glob("*/*_TEST.accdb")))
        self.assertEqual(self.report()["status"], "failed")
        self.assertTrue(self.app.closed)

    def test_selection(self):
        self.assertEqual(batch.parse_selection("3, 1,3", 5), [2, 0])
        self.assertEqual(batch.parse_selection("1", 1), [0])
        self.assertEqual(batch.parse_selection("all", 2), [0, 1])
        self.assertEqual(batch.parse_selection("ВСЕ", 2), [0, 1])
        self.assertEqual(batch.parse_selection("", 2), [])
        for s in ("0", "1,0", "9", "ALL,1", "1,,2", "1-3", "-1"):
            with self.assertRaises(ValueError):
                batch.parse_selection(s, 3)

    def test_mixed_package(self):
        self.assertTrue(self.build().is_file())
        self.assertEqual(self.app.openings, 2)
        self.assertEqual(self.app.writes, [(c.kind, c.name) for c in batch.checked(self.items)])
        self.assertEqual(len(list(self.out.glob("*/*.accdb"))), 1)
        self.assertEqual(self.source.read_bytes(), b"simulation only")
        self.assertEqual(self.report()["status"], "ok")
        self.assertTrue(all(o["verify"] == "ok" for o in self.report()["objects"]))
        self.assertEqual(self.app.compile_calls, [self.app.writes])
        info = self.report()["vba"]
        self.assertEqual(info["status"], "ok")
        self.assertTrue(info["command_requested"])
        self.assertTrue(info["before_close"] and info["after_reopen"])

    def test_sql_already_compiled(self):
        self.app.IsCompiled = True
        self.assertTrue(self.build(self.items[2:4]).exists())
        self.assertFalse(self.app.compile_calls)
        self.assertFalse(self.report()["vba"]["command_requested"])
        self.assertTrue(self.report()["vba"]["after_reopen"])

    def test_sql_compiles_if_needed(self):
        self.assertTrue(self.build(self.items[2:4]).exists())
        self.assertEqual(self.app.compile_calls, [self.app.writes])

    def test_only_form_no_standard_module(self):
        self.app.modules = []
        self.assertTrue(self.build(self.items[0]).exists())
        self.assertEqual(self.app.compile_calls, [self.app.writes])

    def test_no_success_if_command_returns_without_compiling(self):
        self.app.DoCmd.RunCommand = lambda cmd: None
        self.failed()
        self.assertEqual(self.app.openings, 1)
        self.assertEqual(self.report()["phase"], "compile")
        self.assertEqual(self.report()["vba"]["step"], "after_command")
        self.assertFalse(self.report()["vba"]["after_command"])

    def test_unavailable_command(self):
        def fail(cmd):
            exc = RuntimeError("2046: command unavailable")
            exc.hresult = -2147352567
            raise exc
        self.app.DoCmd.RunCommand = fail
        self.failed()
        info = self.report()["vba"]
        self.assertEqual(info["step"], "run_command")
        self.assertEqual(info["hresult"], "0x80020009")
        self.assertEqual(info["status"], "failed")
        self.assertTrue(all(o["verify"] == "pending" for o in self.report()["objects"]))

    def test_lost_compile_after_reopen(self):
        self.app.on_reopen = lambda: setattr(self.app, "IsCompiled", False)
        self.failed()
        self.assertEqual(self.report()["phase"], "verify_compile")
        self.assertIs(self.report()["vba"]["after_reopen"], False)
        self.assertEqual(len(self.app.compile_calls), 1)

    def test_no_false_positive_for_missing_state(self):
        self.app.on_reopen = lambda: delattr(self.app, "IsCompiled")
        self.failed()
        self.assertEqual(self.report()["vba"]["error_type"], "AttributeError")

    def test_strict_boolean(self):
        for val in ("False", None, 2, object()):
            with self.assertRaises(ValueError):
                batch.compiled_state(NS(IsCompiled=val))
        for val in (-1, True, 1):
            self.assertIs(batch.compiled_state(NS(IsCompiled=val)), True)

    def test_already_compiled_invalidated_by_changes(self):
        self.app.IsCompiled = True
        self.build()
        self.assertEqual(self.app.compile_calls, [self.app.writes])
        self.assertFalse(self.report()["vba"]["before"])

    def test_previous_single_api(self):
        self.assertTrue(self.build(self.items[1]).is_file())
        self.assertEqual(self.app.writes, [("Modules", "B")])

    def test_no_write_if_stale_form(self):
        self.app.vba["Forms", "D"] = "newer"
        self.failed()
        self.assertEqual(self.app.writes, [])
        self.assertEqual(self.report()["phase"], "before")

    def test_no_write_if_stale_sql(self):
        self.app.queries["Б"].text = "SELECT 'A B' AS X;"
        self.failed()
        self.assertFalse(self.app.writes)

    def test_rejected_write(self):
        self.app.reject = ("Forms", "А")
        self.failed()
        self.assertGreater(len(self.app.writes), 0)
        self.assertEqual(self.report()["phase"], "write")
        self.assertFalse(self.app.compile_calls)
        self.assertEqual(self.report()["vba"]["status"], "pending")

    def test_readback_mismatch(self):
        self.app.on_reopen = lambda: setattr(self.app.queries["А"], "text", "SELECT 3 AS X;")
        self.failed()
        self.assertEqual(self.report()["phase"], "verify")

    def test_source_change(self):
        self.app.on_reopen = lambda: self.source.write_bytes(b"some other writer")
        self.failed()
        self.assertEqual(self.report()["phase"], "source_check")

    def test_passthrough_blocked(self):
        self.app.queries["А"].Connect = "ODBC;"
        self.failed()
        self.assertFalse(self.app.writes)

    def test_locked(self):
        self.source.with_suffix(".laccdb").touch()
        with self.assertRaises(ValueError):
            self.build()
        self.assertFalse(self.out.exists())

    def test_bad_inputs(self):
        c = self.items[0]
        for edits in ([], [c, c], [replace(c, old=None)], [replace(c, new=None)],
                      [replace(c, new=" ")], [replace(c, relative="Reports/А.cls")]):
            with self.assertRaises(ValueError):
                self.build(edits)
        self.assertFalse(self.out.exists())

    def test_sql_preserves_literals(self):
        key = batch.sql_key
        self.assertEqual(key("SELECT \r\n [A B]   FROM X;"), key("SELECT [A B] FROM X"))
        for a, b in (("'A  B'", "'A B'"), ("[A  B]", "[A B]"),
                     ('"a"', '"A"'), ("'don''t  go'", "'don''t go'")):
            self.assertNotEqual(key(a), key(b))

    def test_cancel(self):
        with patch("builtins.input", return_value=""), redirect_stdout(StringIO()):
            self.assertIsNone(batch.select_changes(self.items))
            self.assertFalse(batch.approve(self.source, self.out, self.items))
        self.assertFalse(self.out.exists())


if __name__ == "__main__":
    unittest.main()
