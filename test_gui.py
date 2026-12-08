# -*- coding: utf-8 -*-
"""GUI 冒烟测试（v2）：窗口能建、底部按钮在窗口内、整体缩放生效、粘贴输入可用。"""
import sys, os, traceback
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gui_trace.txt")
try:
    import tkinter as tk
    import gwps_gui as G
    r = tk.Tk()
    app = G.App(r)
    r.update_idletasks(); r.update()
    assert app.btn_run.winfo_exists()
    # 底部操作栏必须在窗口内可见（y 坐标不超出窗口高度）
    bar_y = app.btn_run.winfo_rooty()
    win_bottom = r.winfo_rooty() + r.winfo_height()
    assert bar_y < win_bottom, "底部按钮超出窗口：%s >= %s" % (bar_y, win_bottom)
    cfg = app.build_config()
    assert "header_style" in cfg and "cc" in cfg
    assert "fixed_line_spacing_all" in cfg and "title_body_blank" in cfg
    # 已移除「载入示例」，输入区只接受粘贴
    assert not hasattr(app, "load_sample"), "load_sample 应已删除"
    app.text_in.insert("1.0", "关于开展消防安全检查的通知\n各有关单位：\n请认真落实。\n")
    assert "关于开展消防安全检查的通知" in app.text_in.get("1.0", "end")
    app.clear_text()
    assert app.text_in.get("1.0", "end-1c") == ""

    # ★整体缩放★ 缩小窗口 → 缩放系数下降、tk scaling 变小、底部按钮仍在窗口内
    zoom0 = app._zoom
    sc0 = float(r.tk.call("tk", "scaling"))
    r.geometry("900x640")
    r.update_idletasks(); r.update()
    app._apply_zoom()
    r.update_idletasks(); r.update()
    assert app._zoom < zoom0, (zoom0, app._zoom)
    assert float(r.tk.call("tk", "scaling")) < sc0, (sc0, float(r.tk.call("tk", "scaling")))
    assert app.btn_run.winfo_rooty() < r.winfo_rooty() + r.winfo_height(), "缩小后底部按钮出界"
    # 放大窗口 → 缩放系数回升
    r.geometry("1500x1000")
    r.update_idletasks(); r.update()
    app._apply_zoom()
    assert app._zoom > 1.0, app._zoom
    r.destroy()
    open(out, "w", encoding="utf-8").write(
        "GUI_OK edition=%s keys=%d zoom=%.2f" % (G.EDITION_TAG, len(cfg), app._zoom))
except Exception:
    open(out, "w", encoding="utf-8").write(traceback.format_exc())
