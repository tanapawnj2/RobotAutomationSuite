import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from robot_windows import blocking_dialogs


def w(title, cls="#32770", pid=10, visible=True, hwnd=1):
    return {"hwnd": hwnd, "cls": cls, "title": title, "pid": pid, "visible": visible}


def test_only_visible_message_boxes_of_robot_block():
    windows = [w("Robot Structural Analysis", hwnd=1),                       # Robot message box
               w("Printout Composition - Wizard", hwnd=2),                   # opened on purpose
               w("Robot Structural Analysis", pid=99, hwnd=3),               # other program
               w("Robot Structural Analysis", visible=False, hwnd=4),
               w("Robot Structural Analysis Professional 2024 - [View]", cls="RoboBATRobot97", hwnd=5)]
    assert [x["hwnd"] for x in blocking_dialogs(windows, robot_pid=10)] == [1]
