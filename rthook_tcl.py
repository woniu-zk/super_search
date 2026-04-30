import os, sys

# 修正 Tcl/Tk 路径，避免版本冲突
if getattr(sys, 'frozen', False):
    base = sys._MEIPASS
    tcl_dir = os.path.join(base, 'tcl8.6')
    tk_dir = os.path.join(base, 'tk8.6')
    if os.path.isdir(tcl_dir):
        os.environ['TCL_LIBRARY'] = tcl_dir
    if os.path.isdir(tk_dir):
        os.environ['TK_LIBRARY'] = tk_dir
