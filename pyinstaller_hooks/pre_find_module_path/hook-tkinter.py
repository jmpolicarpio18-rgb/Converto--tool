def pre_find_module_path(hook_api):
    # Keep the default module search path so tkinter is still collected even if
    # PyInstaller's stock hook misdetects Tcl/Tk availability in the build env.
    return
