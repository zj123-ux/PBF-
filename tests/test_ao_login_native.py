"""AO 登录框「非侵入式」填写测试（不碰真实 UIA/窗口）。

真实缺陷：旧实现移动物理鼠标 + 全局 SendKeys 往登录框敲账号密码，
会抢焦点、影响用户正常使用电脑。现在只通过 Win32 消息
（WM_SETTEXT / WM_GETTEXT / BM_CLICK）操作登录框，全程不动物理鼠标、
不发全局键盘。这里用替身 user32 验证协议与失败保护。
"""
from __future__ import annotations

import ctypes
import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _stubs  # noqa: F401

import engine.ao_login as ao
from engine.ao_login import AoLogin


class _FakeCtrl:
    def __init__(self, hwnd: int, exists: bool = True) -> None:
        self.NativeWindowHandle = hwnd
        self._exists = exists

    def Exists(self, timeout: float = 0) -> bool:
        return self._exists


class _FakeDlg:
    def __init__(self, ctrls: dict[str, _FakeCtrl]) -> None:
        self.ctrls = ctrls
        self.ok = ctrls.get(ao.BTN_OK)

    def Exists(self, timeout: float = 0) -> bool:
        return True

    def EditControl(self, AutomationId: str = "", searchDepth: int = 0):
        return self.ctrls.get(AutomationId, _FakeCtrl(0, exists=False))

    def ButtonControl(self, AutomationId: str = "", searchDepth: int = 0):
        return self.ctrls.get(AutomationId, _FakeCtrl(0, exists=False))


def _fake_messaging(store: dict[int, str], max_len: int | None = None):
    """模拟跨进程 WM_SETTEXT / WM_GETTEXT，返回 (send_text_msg, post_message, posted)。"""
    posted: list[tuple[int, int]] = []

    def send_text_msg(hwnd: int, msg: int, wparam: int, addr: int) -> bool:
        if msg == ao.WM_SETTEXT:
            val = ctypes.wstring_at(addr)
            if max_len is not None:
                val = val[:max_len]
            store[hwnd] = val
            return True
        if msg == ao.WM_GETTEXT:
            val = store.get(hwnd, "")
            raw = val.encode("utf-16-le") + b"\0\0"
            ctypes.memmove(addr, raw, min(len(raw), wparam * 2))
            return True
        return False

    def post_message(hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> bool:
        posted.append((hwnd, msg))
        return True

    return send_text_msg, post_message, posted


def _forbid_physical_input():
    """物理鼠标/全局键盘一旦被调用就报错。"""
    return (
        mock.patch.object(ao.auto, "SendKeys", side_effect=AssertionError("不得发全局按键")),
        mock.patch.object(ao.auto, "SetCursorPos", side_effect=AssertionError("不得移动鼠标")),
        mock.patch.object(ao.auto, "Click", side_effect=AssertionError("不得物理点击")),
    )


class NativeInputTests(unittest.TestCase):
    def test_type_into_uses_wm_settext_and_never_touches_keyboard(self) -> None:
        store: dict[int, str] = {}
        send, post, posted = _fake_messaging(store)
        ctrl = _FakeCtrl(101)
        p1, p2, p3 = _forbid_physical_input()
        with p1, p2, p3, \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post):
            ok = AoLogin._type_into(ctrl, "p@ss+1{2}")
        self.assertTrue(ok)
        self.assertEqual(store[101], "p@ss+1{2}")
        self.assertEqual(posted, [])

    def test_type_into_detects_truncated_write(self) -> None:
        # 控件只接受了前 3 个字符 → 回读不一致，必须判失败
        store: dict[int, str] = {}
        send, post, posted = _fake_messaging(store, max_len=3)
        ctrl = _FakeCtrl(102)
        with mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post), \
             self.assertLogs("engine.ao_login", level="WARNING"):
            ok = AoLogin._type_into(ctrl, "abcdef")
        self.assertFalse(ok)

    def test_click_posts_bm_click_without_mouse(self) -> None:
        store: dict[int, str] = {}
        send, post, posted = _fake_messaging(store)
        ctrl = _FakeCtrl(201)
        p1, p2, p3 = _forbid_physical_input()
        with p1, p2, p3, \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post):
            self.assertTrue(AoLogin._click(ctrl))
        self.assertEqual(posted, [(201, ao.BM_CLICK)])

    def test_click_without_hwnd_fails_softly(self) -> None:
        ctrl = _FakeCtrl(0)
        with mock.patch.object(ao, "_post_message") as post, \
             self.assertLogs("engine.ao_login", level="WARNING"):
            self.assertFalse(AoLogin._click(ctrl))
        post.assert_not_called()

    def test_wpf_button_without_hwnd_uses_invoke_pattern(self) -> None:
        # 「不安全连接」警告是 WPF 窗口，按钮没有原生 HWND → 用 UIA InvokePattern
        invoked = []

        class _Pattern:
            def Invoke(self):
                invoked.append(1)

        class _WpfCtrl(_FakeCtrl):
            def __init__(self):
                super().__init__(0)
                self._pattern = _Pattern()

            def GetInvokePattern(self):
                return self._pattern

        ctrl = _WpfCtrl()
        p1, p2, p3 = _forbid_physical_input()
        with p1, p2, p3, mock.patch.object(ao, "_post_message") as post:
            self.assertTrue(AoLogin._click(ctrl))
        self.assertEqual(invoked, [1])
        post.assert_not_called()

    def test_bm_click_failure_falls_back_to_invoke(self) -> None:
        invoked = []

        class _Pattern:
            def Invoke(self):
                invoked.append(1)

        class _Ctrl(_FakeCtrl):
            def GetInvokePattern(self):
                return _Pattern()

        ctrl = _Ctrl(301)
        store: dict[int, str] = {}
        send, _post, _posted = _fake_messaging(store)
        with mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", return_value=False):
            self.assertTrue(AoLogin._click(ctrl))
        self.assertEqual(invoked, [1])

    def test_hwnd_missing_attribute_returns_zero(self) -> None:
        class _NoHwnd:
            @property
            def NativeWindowHandle(self):
                raise RuntimeError("gone")

        self.assertEqual(ao._hwnd_of(_NoHwnd()), 0)


class WindowDetectionTests(unittest.TestCase):
    def test_find_login_uses_win32_even_when_uia_misses(self) -> None:
        # 最小化 Excel 时 UIA 顶层搜索会漏掉登录框；Win32 枚举必须兜住
        uia = mock.Mock()
        uia.Exists.return_value = False
        with mock.patch.object(ao, "_find_window_by_title", return_value=777), \
             mock.patch.object(ao.auto, "WindowControl", return_value=uia):
            self.assertTrue(AoLogin._find_login(0))
        uia.Exists.assert_not_called()

    def test_find_login_false_when_no_window(self) -> None:
        uia = mock.Mock()
        uia.Exists.return_value = False
        with mock.patch.object(ao, "_find_window_by_title", return_value=0), \
             mock.patch.object(ao.auto, "WindowControl", return_value=uia):
            self.assertFalse(AoLogin._find_login(0))


class FillAndSubmitTests(unittest.TestCase):
    def _dlg(self, fail_ok: bool = False) -> tuple[_FakeDlg, dict[int, str]]:
        ctrls = {
            ao.EDIT_CLIENT: _FakeCtrl(11),
            ao.EDIT_USER: _FakeCtrl(12),
            ao.EDIT_LANG: _FakeCtrl(13),
            ao.EDIT_PASS: _FakeCtrl(14),
            ao.BTN_OK: _FakeCtrl(21, exists=not fail_ok),
        }
        return _FakeDlg(ctrls), {}

    def test_fills_four_fields_and_posts_ok_click(self) -> None:
        dlg, store = self._dlg()
        send, post, posted = _fake_messaging(store)
        login = AoLogin("user1", "p@ss+1")
        p1, p2, p3 = _forbid_physical_input()
        with p1, p2, p3, \
             mock.patch.object(ao.auto, "WindowControl", return_value=dlg), \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post):
            self.assertTrue(login._fill_and_submit_inner())
        self.assertEqual(store[11], "333")
        self.assertEqual(store[12], "user1")
        self.assertEqual(store[13], "zh")
        self.assertEqual(store[14], "p@ss+1")
        self.assertEqual(posted, [(21, ao.BM_CLICK)])

    def test_uses_win32_handle_when_uia_cannot_see_dialog(self) -> None:
        # UIA 全局搜索找不到（窗口最小化/被遮挡）→ 从 Win32 句柄建控件树再填写
        dlg, store = self._dlg()
        dlg.Exists = lambda timeout=0: False     # UIA 顶层搜索失败
        send, post, posted = _fake_messaging(store)
        login = AoLogin("user1", "p@ss+1")
        with mock.patch.object(ao, "_find_window_by_title", return_value=888), \
             mock.patch.object(ao, "_control_from_hwnd", return_value=dlg), \
             mock.patch.object(ao.auto, "WindowControl", return_value=dlg), \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post):
            self.assertTrue(login._fill_and_submit_inner())
        self.assertEqual(store[12], "user1")
        self.assertEqual(posted, [(21, ao.BM_CLICK)])

    def test_does_not_submit_when_write_fails(self) -> None:
        # 任一字段没写进去就不点确定，避免用残缺凭据提交触发账号锁定
        dlg, store = self._dlg()
        send, post, posted = _fake_messaging(store)

        def broken_send(hwnd: int, msg: int, wparam: int, addr: int) -> bool:
            if hwnd == 14:
                return False
            return send(hwnd, msg, wparam, addr)

        login = AoLogin("user1", "p@ss+1")
        with mock.patch.object(ao, "_find_window_by_title", return_value=1), \
             mock.patch.object(ao.auto, "WindowControl", return_value=dlg), \
             mock.patch.object(ao, "_send_text_msg", side_effect=broken_send), \
             mock.patch.object(ao, "_post_message", side_effect=post), \
             self.assertLogs("engine.ao_login", level="ERROR"):
            self.assertFalse(login._fill_and_submit_inner())
        self.assertEqual(posted, [])

    def test_does_not_submit_when_field_missing(self) -> None:
        ctrls = {
            ao.EDIT_CLIENT: _FakeCtrl(11),
            ao.BTN_OK: _FakeCtrl(21),
        }
        dlg = _FakeDlg(ctrls)
        store: dict[int, str] = {}
        send, post, posted = _fake_messaging(store)
        login = AoLogin("user1", "p@ss+1")
        with mock.patch.object(ao, "_find_window_by_title", return_value=1), \
             mock.patch.object(ao.auto, "WindowControl", return_value=dlg), \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post), \
             self.assertLogs("engine.ao_login", level="ERROR"):
            self.assertFalse(login._fill_and_submit_inner())
        self.assertEqual(posted, [])

    def test_accept_insecure_clicks_continue_via_message(self) -> None:
        btn = _FakeCtrl(31)
        btn.Exists = lambda timeout=0: True
        store: dict[int, str] = {}
        send, post, posted = _fake_messaging(store)
        login = AoLogin("user1", "p@ss+1")
        p1, p2, p3 = _forbid_physical_input()
        with p1, p2, p3, \
             mock.patch.object(ao, "_find_window_by_title", return_value=0), \
             mock.patch.object(ao.auto, "ButtonControl", return_value=btn), \
             mock.patch.object(ao, "_send_text_msg", side_effect=send), \
             mock.patch.object(ao, "_post_message", side_effect=post):
            self.assertTrue(login._accept_insecure())
        self.assertEqual(posted, [(31, ao.BM_CLICK)])

    def test_accept_insecure_finds_button_from_win32_window(self) -> None:
        # 最小化/遮挡时全局 UIA 搜索可能找不到警告窗口；从 Win32 句柄进
        btn = _FakeCtrl(32)
        btn.Exists = lambda timeout=0: True

        class _Root:
            def ButtonControl(self, Name="", searchDepth=0):
                self.searched = (Name, searchDepth)
                return btn

        root = _Root()
        login = AoLogin("user1", "p@ss+1")
        with mock.patch.object(ao, "_find_window_by_title",
                               side_effect=lambda s: 32 if ao.INSECURE_TITLE_PART in s else 0), \
             mock.patch.object(ao, "_control_from_hwnd", return_value=root), \
             mock.patch.object(ao, "_post_message", return_value=True) as post:
            self.assertTrue(login._accept_insecure())
        self.assertEqual(root.searched[0], "继续")
        post.assert_called_once_with(32, ao.BM_CLICK)


if __name__ == "__main__":
    unittest.main()
