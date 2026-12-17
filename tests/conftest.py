import tkinter as tk

import pytest


@pytest.fixture(scope="session")
def tk_root():
    """One Tk for the whole test run: creating Tk again in one process is flaky on 3.14."""
    r = tk.Tk()
    yield r
    r.destroy()
