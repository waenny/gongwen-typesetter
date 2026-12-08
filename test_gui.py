# -*- coding: utf-8 -*-
"""GUI 冒烟测试（v2）：窗口能建起来、底部按钮存在、配置键齐全、粘贴输入可用。"""
import sys, os, traceback
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gui_trace.txt")
try:
    import tkinter as tk
    import gwps_gui as G
    r = tk.Tk(); r.withdraw()
    app = G.App(r)
    r.update_idletasks(); r.update()
    assert app.btn_run.winfo_exists()
    # 底部操作栏必须在窗口内可见（y 坐标不超出窗口高度）
    r.update_idletasks()
    bar_y = app.btn_run.winfo_rooty()
    win_bottom = r.winfo_rooty() + r.winfo_height()
    assert bar_y < win_bottom, "底部按钮超出窗口：%s >= %s" % (bar_y, win_bottom)
    cfg = app.build_config()
    assert "header_style" in cfg and "cc" in cfg
    assert "fixed_line_spacing_all" in cfg and "title_body_blank" in cfg
    app.load_sample()
    assert "关于开展冬季消防安全检查" in app.text_in.get("1.0", "end")
    app.clear_text()
    assert app.text_in.get("1.0", "end-1c") == ""
    r.destroy()
    open(out, "w", encoding="utf-8").write(
        "GUI_OK edition=%s keys=%d" % (G.EDITION_TAG, len(cfg)))
except Exception:
    open(out, "w", encoding="utf-8").write(traceback.format_exc())
