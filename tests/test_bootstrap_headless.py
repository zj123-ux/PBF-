"""无窗口 Excel 僵尸实例处理（不碰真实 Excel）。

现场（2026-12-14 17:30 干跑）：上一轮留下的 Excel PID 23316 没有可见主窗口
（XLMAIN 隐藏），Excel 单实例机制把新开的导航表交给它，AO 登录框根本弹不出来
→ 所有 SAP* 宏报「无法运行 SAPSetRefreshBehaviour 宏」，用户看到"AO 又没了"。
修复：
- 绑定到导航表实例后发现无可见窗口：能确认是我们自己的（归属 pbf 或只开着
  导航表）就 Quit 并强制结束验证，再重新启动；否则明确报错不乱杀。
- 启动前探测到无窗口实例同样处理，绝不把导航表打开进僵尸实例。
"""
from __future__ import annotations

import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _stubs  # noqa: F401

import engine.bootstrap as bs
from engine.excel import ExcelError

PATTERN = "PBF Pro - 全面预算系统流程导航*"


class _FakeEngine:
    def __init__(self, pid=500, nav_open=True, names=None):
        self.pid = pid
        self._nav_open = nav_open
        if names is None:
            names = ["PBF Pro - 全面预算系统流程导航.xlsb"] if nav_open else []
        self._names = list(names)
        self.ensure_visible_calls = 0

    def find_workbook(self, pattern):
        if not self._nav_open:
            raise ExcelError("not found")
        return types.SimpleNamespace(Name="PBF Pro - 全面预算系统流程导航.xlsb")

    def workbook_count(self):
        return len(self._names)

    def workbook_names(self):
        return list(self._names)

    def ensure_visible(self):
        self.ensure_visible_calls += 1
        raise ExcelError("不可见")


def _flow_cfg(launch_file: str) -> dict:
    return {
        "navigator": {
            "workbook_pattern": PATTERN,
            "source": "file",
            "launch_file": launch_file,
        },
    }


def _engine_cls(engine):
    """替身 ExcelEngine 类：构造返回 engine，_real_excel_path 返回 None 让流程停在启动前。"""
    class _C:
        _real_excel_path = staticmethod(lambda: None)
        is_workbook_open = staticmethod(lambda p: False)

        def __new__(cls, *a, **k):
            return engine

    return _C


class SafeToCleanTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.owner_path = Path(self._tmp.name) / "excel_owner.json"
        p = mock.patch.object(bs, "owner_file", new=lambda: self.owner_path)
        p.start()
        self.addCleanup(p.stop)
        p2 = mock.patch.object(bs, "_process_created", return_value=1000)
        p2.start()
        self.addCleanup(p2.stop)

    def _owner(self, pid=500, source="pbf"):
        bs.write_excel_owner(pid, "nav", source=source)
        return mock.patch.object(bs, "excel_pids", return_value=[pid])

    def test_owner_pbf_is_safe(self):
        eng = _FakeEngine(pid=500, nav_open=False, names=[])
        with self._owner(500, "pbf"):
            self.assertTrue(bs._safe_to_clean_headless(eng, PATTERN))

    def test_owner_reused_empty_is_not_safe(self):
        eng = _FakeEngine(pid=500, nav_open=False, names=[])
        with self._owner(500, "reused"):
            self.assertFalse(bs._safe_to_clean_headless(eng, PATTERN))

    def test_only_nav_workbook_is_safe_even_without_owner(self):
        eng = _FakeEngine(pid=500, names=["PBF Pro - 全面预算系统流程导航 (1-2).xlsb"])
        self.assertTrue(bs._safe_to_clean_headless(eng, PATTERN))

    def test_nav_plus_user_workbook_is_not_safe(self):
        eng = _FakeEngine(pid=500, names=[
            "PBF Pro - 全面预算系统流程导航.xlsb", "用户的报表.xlsx"])
        self.assertFalse(bs._safe_to_clean_headless(eng, PATTERN))


class EnsureHeadlessTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.nav = Path(self._tmp.name) / "PBF Pro - 全面预算系统流程导航.xlsb"
        self.nav.write_bytes(b"x")
        p = mock.patch.object(bs, "owner_file",
                              new=lambda: Path(self._tmp.name) / "owner.json")
        p.start()
        self.addCleanup(p.stop)

    def _raise_run(self, engine, pids_seq, safe, quits):
        def fake_quit(eng, why=""):
            quits.append((eng.pid, why))
            return True

        return [
            mock.patch.object(bs, "excel_pids",
                              side_effect=lambda: pids_seq.pop(0) if pids_seq else []),
            mock.patch.object(bs, "ExcelEngine", new=_engine_cls(engine)),
            mock.patch.object(bs, "_has_visible_window", new=lambda pid: False),
            mock.patch.object(bs, "_safe_to_clean_headless", new=lambda e, p: safe),
            mock.patch.object(bs, "quit_excel_verified", side_effect=fake_quit),
            mock.patch.object(bs, "write_excel_owner"),
        ]

    def _run_ready(self, engine, pids_seq, safe, quits):
        from contextlib import ExitStack

        stack = ExitStack()
        for p in self._raise_run(engine, pids_seq, safe, quits):
            stack.enter_context(p)
        return stack

    def test_headless_with_nav_cleaned_then_relaunches(self):
        engine = _FakeEngine(pid=500, nav_open=True)
        quits: list = []
        with self._run_ready(engine, [[500], []], True, quits):
            with self.assertRaises(ExcelError) as ctx:
                bs.ensure_excel_ready(_flow_cfg(str(self.nav)))
        self.assertIn("找不到真实 Excel", str(ctx.exception))
        self.assertEqual(len(quits), 1)
        self.assertIn("无窗口", quits[0][1])

    def test_headless_with_nav_not_owned_raises_without_killing(self):
        engine = _FakeEngine(pid=500, nav_open=True)
        quits: list = []
        with self._run_ready(engine, [[500], [500]], False, quits):
            with self.assertRaises(ExcelError) as ctx:
                bs.ensure_excel_ready(_flow_cfg(str(self.nav)))
        self.assertIn("无窗口", str(ctx.exception))
        self.assertIn("500", str(ctx.exception))
        self.assertEqual(quits, [])

    def test_headless_empty_owned_before_launch_is_cleaned(self):
        engine = _FakeEngine(pid=500, nav_open=False, names=[])
        quits: list = []
        with self._run_ready(engine, [[500], [500]], True, quits):
            with self.assertRaises(ExcelError) as ctx:
                bs.ensure_excel_ready(_flow_cfg(str(self.nav)))
        self.assertIn("找不到真实 Excel", str(ctx.exception))
        self.assertEqual(len(quits), 1)

    def test_headless_empty_unowned_raises_without_killing(self):
        engine = _FakeEngine(pid=500, nav_open=False, names=[])
        quits: list = []
        with self._run_ready(engine, [[500], [500]], False, quits):
            with self.assertRaises(ExcelError) as ctx:
                bs.ensure_excel_ready(_flow_cfg(str(self.nav)))
        self.assertIn("无窗口", str(ctx.exception))
        self.assertEqual(quits, [])


class BackgroundStartupTest(unittest.TestCase):
    def test_excel_launches_minimized_without_activation(self):
        import subprocess
        si = bs._background_startupinfo()
        self.assertTrue(si.dwFlags & subprocess.STARTF_USESHOWWINDOW)
        self.assertEqual(si.wShowWindow, 7)   # SW_SHOWMINNOACTIVE

    def test_all_frames_of_our_pid_are_minimized(self):
        # 同一 Excel 进程有多个 XLMAIN 框架；只最小化第一个时，加载过程中
        # 另一个框架会闪到桌面并抢前台（18:05 干跑实测 3s）。
        import sys
        import types

        shown = []
        fake_gui = types.SimpleNamespace(
            EnumWindows=lambda cb, _: [cb(h, None) for h in (11, 12, 13)],
            GetClassName=lambda h: "XLMAIN",
            ShowWindow=lambda h, cmd: shown.append((h, cmd)),
        )
        fake_proc = types.SimpleNamespace(
            GetWindowThreadProcessId=lambda h: (0, 500))
        with mock.patch.dict(sys.modules, {"win32gui": fake_gui,
                                           "win32process": fake_proc}):
            self.assertTrue(bs._minimize_excel_window(500))
        self.assertEqual(sorted(shown), [(11, 6), (12, 6), (13, 6)])


class RefreshFailFastTest(unittest.TestCase):
    def test_session_expired_is_not_retried(self):
        from test_navigator_panel import make_flow
        from engine.orchestrator import SessionExpiredError

        flow, engine, _ = make_flow()

        def dead_retry():
            raise SessionExpiredError(
                "macro 'x'!Refresh_Status: (-2147352567, '发生意外。', "
                "(0, None, None, None, 0, -2146788248), None)")

        flow.refresh_flow = dead_retry
        with mock.patch("engine.orchestrator.time.sleep") as sleep:
            with self.assertRaises(SessionExpiredError):
                flow.refresh_flow_retry(attempts=3, delay=5)
        sleep.assert_not_called()


if __name__ == "__main__":
    unittest.main()
