"""AO 登录辅助 — 检测 SAP Analysis 登录框，自动填账号密码并处理安全警告。

现场实测的元素定位（TCL BPC PRD 登录框，WinForms）：
- 窗口标题：登录到系统 TCL BPC PRD
- 客户端 Edit  AutomationId=1969556
- 用户   Edit  AutomationId=1510560
- 密码   Edit  AutomationId=2821500
- 语言   Edit  AutomationId=2230944
- 确定   Button AutomationId=1641710
- 连接不安全时会二次弹窗，标题"不安全连接"，按钮文本"继续"

非侵入式填写（2026-12-14）：
该登录框不支持 ValuePattern / InvokePattern；旧实现先移动鼠标点击再全局
SendKeys，会抢焦点、把账号密码敲进用户当前窗口，干扰正常使用。现在改为
UIA 只读定位控件 → 取 NativeWindowHandle → 跨进程 Win32 消息：
- 输入框：SendMessageTimeoutW(WM_SETTEXT) 写入，再 WM_GETTEXT 回读校验
- 按钮：PostMessageW(BM_CLICK)，失败则向按钮客户区投递 WM_LBUTTONDOWN/UP
全程不移动物理鼠标、不发全局键盘输入、不抢前台焦点。
"""
from __future__ import annotations

import logging
import time

import uiautomation as auto

log = logging.getLogger(__name__)

LOGIN_TITLE = "登录到系统 TCL BPC PRD"
INSECURE_TITLE = "不安全连接"
INSECURE_TITLE_PART = "连接不安全"      # 完整标题：与此系统的连接不安全：TCL BPC PRD

EDIT_CLIENT = "_clientTextBox"
EDIT_USER = "_userTextBox"
EDIT_PASS = "_passwordTextBox"
EDIT_LANG = "_languageTextBox"
BTN_OK = "_okButton"
BTN_CANCEL = "_cancelButton"

# Win32 消息常量
WM_SETTEXT = 0x000C
WM_GETTEXT = 0x000D
BM_CLICK = 0x00F5
WM_LBUTTONDOWN = 0x0201
WM_LBUTTONUP = 0x0202
MK_LBUTTON = 0x0001
SMTO_ABORTIFHUNG = 0x0002
_MSG_TIMEOUT_MS = 2000

_USER32 = None


def _user32():
    """延迟初始化 user32 并设好 64 位安全的参数类型。"""
    global _USER32
    if _USER32 is not None:
        return _USER32
    import ctypes
    from ctypes import wintypes

    u = ctypes.WinDLL("user32", use_last_error=True)
    u.SendMessageTimeoutW.argtypes = [
        wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
        wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t),
    ]
    u.SendMessageTimeoutW.restype = ctypes.c_ssize_t
    u.PostMessageW.argtypes = [
        wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
    ]
    u.PostMessageW.restype = wintypes.BOOL
    u.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    u.GetClientRect.restype = wintypes.BOOL
    _USER32 = u
    return u


def _hwnd_of(ctrl) -> int:
    """取 UIA 控件的原生窗口句柄，取不到返回 0。"""
    try:
        h = ctrl.NativeWindowHandle
        return int(h) if h else 0
    except Exception:
        return 0


def _find_window_by_title(substr: str) -> int:
    """用 Win32 枚举顶层窗口，按标题子串找可见窗口；找不到返回 0。

    UIA 的顶层搜索偶尔看不到挂在最小化 Excel 上的登录框（实测会漏），
    而 EnumWindows 始终能拿到它。检测一律走这里，UIA 只在真正填写时使用。
    """
    try:
        import win32gui
    except Exception:
        return 0
    found: list[int] = []

    def _cb(hwnd, _):
        try:
            if win32gui.IsWindowVisible(hwnd) and \
                    substr in win32gui.GetWindowText(hwnd):
                found.append(hwnd)
                return False
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(_cb, None)
    except Exception:
        return 0
    return found[0] if found else 0


def _control_from_hwnd(hwnd: int):
    """把原生窗口句柄转成 UIA 控件（不依赖全局窗口树搜索）。"""
    if not hwnd:
        return None
    try:
        fn = getattr(auto, "ControlFromHandle", None)
        if fn is None:
            return None
        return fn(hwnd)
    except Exception:
        return None


def _post_message(hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> bool:
    return bool(_user32().PostMessageW(hwnd, msg, wparam, lparam))


def _send_text_msg(hwnd: int, msg: int, wparam: int, addr: int) -> bool:
    import ctypes

    result = ctypes.c_size_t(0)
    ok = _user32().SendMessageTimeoutW(
        hwnd, msg, wparam, addr, SMTO_ABORTIFHUNG, _MSG_TIMEOUT_MS,
        ctypes.byref(result),
    )
    return bool(ok)


def _get_edit_text(hwnd: int, size: int = 512) -> str:
    import ctypes

    buf = ctypes.create_unicode_buffer(size)
    if not _send_text_msg(hwnd, WM_GETTEXT, size, ctypes.addressof(buf)):
        return ""
    return buf.value


def _set_edit_text(ctrl, text: str) -> tuple[bool, str]:
    """用 WM_SETTEXT 写入输入框并回读校验。返回 (是否成功, 说明)。"""
    import ctypes

    hwnd = _hwnd_of(ctrl)
    if not hwnd:
        return False, "控件无窗口句柄"
    src = ctypes.create_unicode_buffer(text)
    if not _send_text_msg(hwnd, WM_SETTEXT, 0, ctypes.addressof(src)):
        return False, "WM_SETTEXT 发送失败"
    got = _get_edit_text(hwnd, max(len(text) + 1, 512))
    if got != text:
        # 只报长度，不把凭据写进日志
        return False, f"回读不一致（写入 {len(text)} 字，读回 {len(got)} 字）"
    return True, ""


def _invoke_uia(ctrl) -> bool:
    """用 UIA InvokePattern 触发控件（WPF 按钮没有原生 HWND，只能走这个）。

    只调 UIA 的 Invoke，不移动鼠标、不发键盘、不依赖前台焦点。
    """
    try:
        pattern = ctrl.GetInvokePattern()
        if pattern is not None:
            pattern.Invoke()
            return True
    except Exception:
        pass
    try:
        legacy = ctrl.GetLegacyIAccessiblePattern()
        if legacy is not None:
            legacy.DoDefaultAction()
            return True
    except Exception:
        pass
    return False


def _click_native(ctrl) -> bool:
    """向控件投递点击消息（无 HWND 的 WPF 控件退回 UIA InvokePattern）。

    不移动鼠标、不发全局键盘、不抢前台焦点。
    """
    hwnd = _hwnd_of(ctrl)
    if hwnd:
        if _post_message(hwnd, BM_CLICK):
            return True
        # 兜底：向按钮客户区中心投递 WM_LBUTTONDOWN/UP
        try:
            import ctypes
            from ctypes import wintypes

            rect = wintypes.RECT()
            if _user32().GetClientRect(hwnd, ctypes.byref(rect)):
                x = (rect.left + rect.right) // 2
                y = (rect.top + rect.bottom) // 2
                lparam = ((y & 0xFFFF) << 16) | (x & 0xFFFF)
                _post_message(hwnd, WM_LBUTTONDOWN, MK_LBUTTON, lparam)
                _post_message(hwnd, WM_LBUTTONUP, 0, lparam)
                return True
        except Exception:
            pass
    return _invoke_uia(ctrl)


class AoLogin:
    def __init__(self, username: str, password: str, client: str = "333", lang: str = "zh") -> None:
        self.username = username
        self.password = password
        self.client = client
        self.lang = lang
        # ensure() 期间是否见过登录框：区分"密码错误/登录框卡住"与"从未弹框"
        self.saw_login_box = False

    # ---------- 元素查找 ----------

    @staticmethod
    def _find_login(timeout: float = 0.5):
        """检测登录框：Win32 标题枚举为主，UIA 只作兜底。

        最小化 Excel 时 UIA 偶尔漏掉该 WinForms 登录框；Win32 枚举不受影响。
        timeout 内重复检查，命中立即返回。
        """
        deadline = time.time() + max(timeout, 0)
        while True:
            if _find_window_by_title(LOGIN_TITLE):
                return True
            try:
                if auto.WindowControl(Name=LOGIN_TITLE, searchDepth=2).Exists(0):
                    return True
            except Exception:             # UIA 偶发 COMError（窗口正在销毁等）
                pass
            if time.time() >= deadline:
                return False
            time.sleep(0.1)

    @staticmethod
    def _find_insecure(timeout: float = 0.5):
        deadline = time.time() + max(timeout, 0)
        while True:
            if _find_window_by_title(INSECURE_TITLE_PART) \
                    or _find_window_by_title(INSECURE_TITLE):
                return True
            try:
                if auto.WindowControl(Name=INSECURE_TITLE, searchDepth=2).Exists(0):
                    return True
            except Exception:
                pass
            if time.time() >= deadline:
                return False
            time.sleep(0.1)

    @staticmethod
    def _click(ctrl) -> bool:
        """点击控件 — 只投递 Win32 消息，不动鼠标/键盘。"""
        ok = _click_native(ctrl)
        if not ok:
            log.warning("控件缺少窗口句柄或点击消息发送失败")
        return ok

    @classmethod
    def _type_into(cls, ctrl, text: str) -> bool:
        """写入输入框 — WM_SETTEXT + 回读校验，不发全局按键。"""
        ok, detail = _set_edit_text(ctrl, text)
        if not ok:
            log.warning(f"输入框写入失败: {detail}")
        return ok

    @staticmethod
    def _by_id(dlg, auto_id: str):
        """按 AutomationId 查找输入框。

        uiautomation 读到的 AutomationId 是语义名（如 _passwordTextBox），
        与 PowerShell UIAutomation 显示的纯数字 ID 不同。
        """
        return dlg.EditControl(AutomationId=auto_id, searchDepth=10)

    @staticmethod
    def _btn_by_id(dlg, auto_id: str):
        return dlg.ButtonControl(AutomationId=auto_id, searchDepth=10)

    # ---------- 具体动作 ----------

    def _fill_and_submit(self) -> bool:
        try:
            return self._fill_and_submit_inner()
        except Exception as exc:
            log.warning(f"填写登录框时出错（稍后重试）: {exc}")
            return False

    def _fill_and_submit_inner(self) -> bool:
        dlg = auto.WindowControl(Name=LOGIN_TITLE, searchDepth=2)
        if not dlg.Exists(1):
            # UIA 全局搜索漏掉最小化 Excel 上的登录框时，用 Win32 句柄定位
            dlg = _control_from_hwnd(_find_window_by_title(LOGIN_TITLE))
            if dlg is None:
                return False

        filled = 0
        for auto_id, value, label in (
            (EDIT_CLIENT, self.client, "客户端"),
            (EDIT_USER, self.username, "用户"),
            (EDIT_LANG, self.lang, "语言"),
            (EDIT_PASS, self.password, "密码"),
        ):
            ctrl = self._by_id(dlg, auto_id)
            if not ctrl.Exists(1):
                if not _find_window_by_title(LOGIN_TITLE):
                    # 登录框已自行关闭（缓存凭据自动登录时一闪而过）：正常现象
                    return False
                log.error(f"登录框缺少[{label}]输入框，放弃提交以免触发账号锁定")
                return False
            if not self._type_into(ctrl, value):
                if not _find_window_by_title(LOGIN_TITLE):
                    return False
                log.error(f"填写[{label}]失败，放弃提交以免触发账号锁定")
                return False
            filled += 1
            log.info(f"已填写[{label}]")

        ok = self._btn_by_id(dlg, BTN_OK)
        if not ok.Exists(1):
            if not _find_window_by_title(LOGIN_TITLE):
                return False
            log.error(f"登录框未找到[确定]按钮（已填 {filled}/4 项）")
            return False
        if not self._click(ok):
            log.error(f"无法点击登录[确定]（已填 {filled}/4 项）")
            return False
        log.info(f"已点击登录[确定]（已填 {filled}/4 项）")
        return True

    def _accept_insecure(self) -> bool:
        """处理"不安全连接"警告。

        先在 Win32 顶层窗口里确认警告存在（便宜且不受最小化影响），
        找到后再定位"继续"按钮：优先从该窗口句柄找（WPF 无原生按钮 HWND，
        用 UIA InvokePattern），找不到再退回全局搜索。
        UIA 在窗口刚消失时可能抛 COMError，这里统一当"没有该弹窗"处理。
        """
        try:
            hwnd = (_find_window_by_title(INSECURE_TITLE_PART)
                    or _find_window_by_title(INSECURE_TITLE))
            btn = None
            dlg = _control_from_hwnd(hwnd)
            if dlg is not None:
                btn = dlg.ButtonControl(Name="继续", searchDepth=10)
                if not btn.Exists(0.3):
                    btn = None
            if btn is None:
                # 兜底：标题可能被改写；全局找"继续"按钮（旧实现就是这样成功的）
                btn = auto.ButtonControl(Name="继续", searchDepth=8)
                if not btn.Exists(0.3):
                    return False
            if not self._click(btn):
                return False
            log.info("已确认[不安全连接]警告")
            return True
        except Exception as exc:
            log.debug(f"检测[不安全连接]时跳过: {exc}")
            return False

    # ---------- 主流程 ----------

    def ensure(self, timeout: float = 60.0, expect_login: bool = False,
               no_box_ok_after: float | None = None, max_attempts: int = 1,
               poll_interval: float = 0.2) -> bool:
        """确保已登录。返回 True=已登录/无需登录，False=超时仍停留在登录框。

        - expect_login=False（默认）：若整个轮询期间从未出现登录框，判定已用缓存凭据
          登录并尽快返回 True（避免已登录时白等）。
        - expect_login=True：打开导航表后 AO 要加载 ~10s 才弹框，必须等它出现并填掉。
          但如果 `no_box_ok_after` 秒后仍没有框，按"已用缓存凭据登录"继续——
          空等满 60s 再报"AO 自动登录失败"是把正常缓存会话当成故障。
        - max_attempts：自动填账号密码的最多次数（默认 1）。登录框反复不消失时
          不再自动重试：凭据被拒时反复提交有账号锁定风险，应交用户手动登录。
        """
        started = time.time()
        deadline = started + timeout
        saw_login = False
        attempts = 0

        while time.time() < deadline:
            try:
                # 任何时刻出现"不安全连接"都先处理掉
                if self._accept_insecure():
                    time.sleep(3)
                    continue

                if self._find_login(0.2):
                    saw_login = True
                    self.saw_login_box = True
                    if attempts >= max_attempts:
                        log.error(
                            "AO 登录框仍在（已自动尝试 %d 次）：为避免账号锁定，"
                            "不再自动重试。请在 Excel 中手动登录后重试", attempts)
                        return False
                    attempts += 1
                    log.info(f"检测到 AO 登录框，开始自动登录（第 {attempts} 次）")
                    self._fill_and_submit()
                    time.sleep(5)

                    # 点确定后通常立刻弹"不安全连接"
                    if self._accept_insecure():
                        time.sleep(5)

                    if not self._find_login(0.2):
                        log.info("登录成功")
                        return True
                    log.warning("登录框仍在（第 %d 次尝试未成功）", attempts)
                    continue

                # 没检测到登录框
                if saw_login:
                    # 登录框曾经出现但现在消失 → 登录成功
                    log.info("登录框已消失，登录成功")
                    return True

                # 从未出现过登录框
                if not expect_login:
                    time.sleep(2)
                    if not self._find_login(0.2):
                        log.info("未出现登录框，判定已登录")
                        return True
                elif no_box_ok_after is not None \
                        and time.time() - started >= no_box_ok_after:
                    log.warning(
                        "启动后 %.0fs 内未检测到 AO 登录框，按已用缓存凭据登录继续；"
                        "若后续操作卡在登录框，请在 Excel 中手动登录后重试",
                        no_box_ok_after)
                    return True
            except Exception as exc:      # UIA 偶发 COMError，忽略后继续轮询
                log.debug(f"登录轮询异常（忽略并重试）: {exc}")

            time.sleep(poll_interval)

        log.error(f"等待登录超时（{timeout}s）")
        return False
