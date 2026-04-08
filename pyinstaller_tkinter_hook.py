import os
import sys


def _configure_tkinter_paths():
    if not hasattr(sys, "_MEIPASS"):
        return

    tcl_dir = os.path.join(sys._MEIPASS, "_tcl_data")
    tk_dir = os.path.join(sys._MEIPASS, "_tk_data")

    if os.path.isdir(tcl_dir):
        os.environ["TCL_LIBRARY"] = tcl_dir

    if os.path.isdir(tk_dir):
        os.environ["TK_LIBRARY"] = tk_dir


_configure_tkinter_paths()
