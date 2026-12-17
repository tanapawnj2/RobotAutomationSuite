import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def test_launcher_prompt_matches_script():
    import ROBOT_LAUNCHER
    import report_ratio
    assert ROBOT_LAUNCHER.REPORT_PROMPT == report_ratio.REPORT_PROMPT


def test_printout_composition_prompt_matches_script():
    import ROBOT_LAUNCHER
    import report_ratio
    assert report_ratio.PC_OPEN_PROMPT == "กรุณากดเปิด Printout Composition หากกดเปิดแล้ว กด ตกลง"
    assert ROBOT_LAUNCHER.PC_OPEN_PROMPT == report_ratio.PC_OPEN_PROMPT
    assert not ROBOT_LAUNCHER.YES_NO_RE.search(report_ratio.PC_OPEN_PROMPT)   # its own popup, not yes/no
