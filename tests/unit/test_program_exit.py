"""Closing the program must neither hang on a slow NAS scan nor cut off a job that is writing a file."""

import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]

PROGRAM = """
import sys, time, pathlib
import src.gui.app as app
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QWidget
from src.gui.async_scan import GenerationalScanController

class Window(QWidget):
    def __init__(self):
        super().__init__()
        self.scan, self.save = GenerationalScanController(self), GenerationalScanController(self)
        QTimer.singleShot(0, self.begin)
    def begin(self):
        self.scan.submit_cancellable(lambda cancelled: time.sleep(60), on_result=print)
        self.save.submit(self.write, on_result=lambda _r: None)
        QTimer.singleShot(300, self.leave)
    def write(self):
        time.sleep(4)
        pathlib.Path(sys.argv[1]).write_text("saved")
    def leave(self):
        self.scan.dispose()
        self.save.dispose()
        self.close()

app.SSBOMMainWindow = Window
app.main()
"""


def test_exit_waits_for_writes_but_not_for_scans(tmp_path) -> None:
    out = tmp_path / "result.txt"
    env = {**os.environ, "QT_QPA_PLATFORM": "offscreen", "PYTHONPATH": str(ROOT), "SSBOM_BASE_DIR": str(tmp_path)}
    env.pop("PYTEST_CURRENT_TEST", None)
    start = time.monotonic()
    done = subprocess.run([sys.executable, "-c", PROGRAM, str(out)], env=env, cwd=ROOT, capture_output=True, timeout=55)
    assert done.returncode == 0, done.stderr[-2000:]
    assert out.read_text() == "saved"
    assert time.monotonic() - start < 50
