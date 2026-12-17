import os
import sys
from types import SimpleNamespace as NS

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gencache_repair import keep_robot_open


def test_keep_robot_open_hands_robot_to_the_user():
    app = NS(UserControl=False, Interactive=0)
    keep_robot_open(app)
    assert app.UserControl is True and app.Interactive == 1


def test_keep_robot_open_ignores_objects_without_the_flags():
    keep_robot_open(object())          # e.g. another prog id: no error
