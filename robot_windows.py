"""Spot Robot message boxes left open (they take the foreground and make every screen
capture fail). Only reads windows; never clicks them -- the user decides the answer."""
import time

ROBOT_MAIN_CLASS = "RoboBATRobot97"
ALLOWED_DIALOGS = ("Printout Composition", "Screen Capture")


def blocking_dialogs(windows: list, robot_pid: int) -> list:
    """windows: [{"hwnd", "cls", "title", "pid", "visible"}] -> Robot's own visible
    dialog boxes (#32770) other than the ones the scripts open on purpose."""
    return [x for x in windows
            if x["visible"] and x["cls"] == "#32770" and x["pid"] == robot_pid
            and not x["title"].startswith(ALLOWED_DIALOGS)]


def _top_windows() -> list:
    import win32gui
    import win32process
    out = []

    def add(h, _):
        out.append({"hwnd": h, "cls": win32gui.GetClassName(h), "title": win32gui.GetWindowText(h),
                    "pid": win32process.GetWindowThreadProcessId(h)[1],
                    "visible": bool(win32gui.IsWindowVisible(h))})
    win32gui.EnumWindows(add, None)
    return out


def _dialog_text(hwnd) -> str:
    import win32gui
    parts = []
    win32gui.EnumChildWindows(hwnd, lambda c, _: parts.append(win32gui.GetWindowText(c)), None)
    return " | ".join(p.strip() for p in parts if p.strip())


def wait_until_no_robot_dialogs(timeout: float = 300, poll: float = 2, log=print) -> bool:
    """True when no Robot message box is open (waits up to `timeout` for the user to
    close it, showing its text once)."""
    windows = _top_windows()
    robot = [x for x in windows if x["cls"] == ROBOT_MAIN_CLASS]
    if not robot:
        return True
    pid = robot[0]["pid"]
    shown = False
    deadline = time.time() + timeout
    while True:
        boxes = blocking_dialogs(_top_windows(), pid)
        if not boxes:
            return True
        if not shown:
            for b in boxes:
                log(f"⚠ Robot มีกล่องข้อความค้างอยู่: '{b['title']}' — {_dialog_text(b['hwnd'])}")
            log("  กรุณาตอบ/ปิดกล่องข้อความนี้ใน Robot ก่อน สคริปต์จะรอแล้วทำต่อเอง")
            shown = True
        if time.time() > deadline:
            log("WARNING: กล่องข้อความยังไม่ถูกปิด — จับภาพต่อ อาจไม่สำเร็จ")
            return False
        time.sleep(poll)
