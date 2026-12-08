# -*- coding: utf-8 -*-
"""图形界面 v2 —— 政务红主题 / 横幅徽标 / 菜单 / 联系开发者 / 自绘勾选框。

v2.0 相对公开版 v1.0.8 的改动：
  1) **窗口自适应**：初始尺寸按屏幕可用高度收缩；底部「开始排版导出」独立成固定操作栏，
     右侧参数区可滚动 —— 小屏幕（1366×768 / 1024×768）不再出现按钮被裁掉、显示不全。
  2) **只粘贴文字**：去掉"导入文件/文件夹/拖拽"，避免"上传文档排版排不好"；
     引擎直接用文字生成公文（format_text），不再依赖 Word/WPS 转换。
  3) **字体**：检测 / 一键准备（随包→系统等价→手动）/ 手动选择字体文件安装，
     并可让排版自动改写为本机已装的等价字体名。
  4) **双版本**：单机离线版（纯规则）/ 联网增强版（AI 只做结构识别与要素抽取，版式仍由规则引擎决定）；
     联网失败自动降级，绝不阻塞排版。
  5) 排版后全文固定行距、标题与正文之间保证空一行（引擎侧完成，界面只是开关）。
"""
import os
import sys
import queue
import tempfile
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import gwps_engine as E
import gwps_fonts as F
import gwps_settings as ST
from gwps_config import (
    APP_NAME, APP_VERSION, HEADER_STYLE_OPTIONS, HEADER_STYLE_NONE, DEFAULT_CONFIG,
    IS_ONLINE_EDITION, MODE_OFFLINE_LABEL, MODE_ONLINE_LABEL,
)

# 政务配色（界面用深红 #7A0F22，非红头那个亮红 #D21F2B）
ACCENT = "#7A0F22"
ACCENT_DARK = "#5E0E16"
GOLD = "#D4AF37"
BG = "#FAF6EF"
PANEL = "#F0E6D0"
BORDER = "#E3D5B8"
TEXT = "#333333"
SUBTLE = "#666666"
HINT = "#8A8272"
CHECK_EMPTY = "#B8AFA0"
CHECK_GREEN = "#2E8B57"
FONT = "Microsoft YaHei UI"

EDITION_TAG = "联网版" if IS_ONLINE_EDITION else "单机版"

_BOOL_KEYS = [
    ("remove_spaces", "去除多余空格"),
    ("normalize_punctuation", "统一标点(含引号)"),
    ("normalize_western", "数字英文用 Times New Roman"),
    ("remove_blank_lines", "删除段落空行"),
    ("set_outline", "写入标题大纲级别"),
    ("enable_attachment_formatting", "识别附件说明"),
    ("enable_table_formatting", "格式化表格"),
    ("table_body_center", "表格内容上下左右居中"),
    ("enable_image_formatting", "图片居中/缩回版心/不裁切"),
    ("first_para_as_title", "首段兜底当大标题"),
    ("enable_footer_notes", "插入版记(抄送/印发)"),
    ("h3_bold", "三级标题加粗"),
    ("fixed_line_spacing_all", "全文统一固定行距"),
    ("title_body_blank", "标题与正文之间空一行"),
    ("font_fallback", "缺字体时改写为本机等价字体"),
]
_DONE = object()

KEY_GUIDE_TEXT = """怎么免费拿到 API Key（不用花钱，但要注册 + 实名）

下面四家都能免费用，接口都是标准 OpenAI 协议，三格填好就能用。
推荐从「智谱」开始：模型长期免费、不限总量、注册最省事。

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
① 智谱 GLM（推荐，长期免费）
网址：https://open.bigmodel.cn/
步骤：
  1) 打开网址，右上角注册 / 登录（手机号即可）
  2) 完成实名认证（免费，不绑卡、不充值）
  3) 进控制台 → 左侧「API Keys」→ 新建一个 Key，复制下来
  4) 回到本程序，在「联网 AI 设置」里填：
       接口地址：https://open.bigmodel.cn/api/paas/v4
       API Key ：粘贴刚才复制的
       模型名  ：glm-4-flash
  5) 点「测试连接」，显示"可用"就成功了

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
② 硅基流动（9B 以下小模型长期免费）
网址：https://cloud.siliconflow.cn/account/ak
步骤：注册 → 实名（支付宝人脸）→ 页面里创建 API Key
填写：接口地址 https://api.siliconflow.cn/v1
      模型名   Qwen/Qwen2.5-7B-Instruct   （或 THUDM/GLM-4-9B-0414）
注意：免费模型有速率限制，一次排一篇公文没问题。

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
③ 百度千帆（ERNIE-Speed / ERNIE-Lite 永久免费）
网址：https://console.bce.baidu.com/qianfan/overview
步骤：登录百度云 → 实名 → 创建应用，拿到 API Key
填写：接口地址 https://qianfan.baidubce.com/v2
      模型名   ERNIE-Speed

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
④ 本地 Ollama（完全免费，连 Key 都不用，文字不出本机）
网址：https://ollama.com/download
步骤：
  1) 下载安装 Ollama
  2) 打开命令行执行：ollama pull qwen2.5:7b
  3) 本程序里填：接口地址 http://127.0.0.1:11434/v1
                  模型名   qwen2.5:7b
                  API Key  留空即可
缺点：要占几 GB 硬盘和内存，速度比云端慢。

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
常见问题
· 一定要花钱吗？不需要。上面四家都不用充值；免费档限的是并发/速率，不限总量。
· Key 存在哪？只写在你这台电脑的注册表里（HKCU\\SOFTWARE\\公文一键排版助手），不会上传别处。
· 会不会泄密？上传前默认脱敏（身份证 / 银行卡 / 手机号 / 邮箱 / 金额会换成占位符），
  机关名称和文号会保留以便识别结构。涉密材料请用单机版，不要开联网增强。
· AI 会不会乱改我的公文？不会。AI 只判断"哪段是标题/主送/落款"并给校对建议，
  字体、字号、行距、缩进、页边距全部由本程序的规则引擎决定；AI 不可用时自动降级为单机规则。
"""

HELP_TEXT = """公文一键排版助手 v{ver}（{edition}）

【软件简介】
本软件严格遵循 GB/T 9704—2012《党政机关公文格式》，提供版头样式、智能增强等公文排版功能。

【操作流程】
1. 把公文文字**粘贴**到左侧输入框（第一行自动作为标题，每行一个段落；
   "附件：1. xxx / 2. yyy" 分成多行也会自动合并并对齐序号）。
2. 在右侧选择"版头样式"（无红色版头 / 正式发文大红头 / 简化文头小红头），
   填写发文机关、发文字号、签发人（可选）。
3. 可选填写落款署名、成文日期、抄送、印发机关（留空时联网版可由 AI 抽取后自动填补）。
4. 勾选所需的"智能增强"项（默认全部开启）。
5. 点底部「开始排版导出」（或 Ctrl+Enter），结果另存到导出目录。

【两种版本】
· 单机版：纯规则引擎，全程不联网，段落结构由序数/长度/句读规则判定。
· 联网版：可选"联网增强"。AI 只负责**段落角色识别、要素抽取、校对建议**，
  字体字号、行距缩进、页边距等版式几何 100% 由规则引擎决定；AI 不可用时自动降级为单机规则，
  排版照常完成。上传前默认做脱敏（身份证/手机号/邮箱/银行卡/金额），机关名称与文号保留。
  API Key 只保存在本机注册表（HKCU），不上传任何第三方。

【版头样式说明】
· 正式发文（大红头）：发文机关标志红色大字，下空一行排发文字号，其下红色分隔线，分隔线下空一行排标题。
· 简化文头（小红头）：发文机关标志为红色较小字号。
· 无红色版头：不插入红头，仅排版正文。

【排版规则】
· 页面：A4，上 3.7cm / 下 3.5cm / 左 2.8cm / 右 2.6cm。
· 标题：二号方正小标宋，居中；标题与正文之间空一行。
· 一级标题（一、）：三号黑体；二级标题（（一））：三号楷体；三级（1.）/四级（（1））：三号仿宋。
· 正文：三号仿宋，首行缩进 2 字符，**固定行距 28 磅**，两端对齐。
· 全文（含空段、表格单元格、页眉页脚）统一为固定行距；图片段按图片高度取固定值，不会裁图。
· 页码：一字线"— 1 —"，单页靠右、双页靠左。
· 落款：正文下空一行起排；成文日期右空 4 字，发文署名与成文日期右端对齐。
· 附件说明：左对齐 + 悬挂缩进，序号自动逐项对齐（无需手工换行）。

【字体】
本程序用到 4 种公文字体（仿宋_GB2312、楷体_GB2312、方正小标宋简体、黑体）。
· 「检测字体」：看本机装没装；没装时会给出会用到的等价字体。
· 「一键准备字体」：随包 fonts/ 有字体文件就安装（用户级、免管理员）；
  没有则自动改用本机等价字体（仿宋/楷体/黑体 Win7 起系统自带）。
· 「选择字体文件安装…」：手动指定 .ttf/.ttc/.otf 安装（例如方正小标宋简体）。
· 勾选"缺字体时改写为本机等价字体"后，导出的文档在没装公文字体的电脑上也能正常显示。

【安全说明】
· 本工具不会修改您的任何原始文件；所有结果都另存为新文件。
· 单机版全程在本机离线运行，不连接任何网络、不向任何服务器发送数据。

【使用须知与免责声明】
· 本软件为免费工具，供个人及单位内部日常办公使用，可自由复制分发，
  但不得以任何形式出售、转售或用于商业牟利（包括捆绑销售、代装收费、付费提供下载等）。
· 本软件仅用于对非涉密、可公开的公文材料进行格式排版。
  严禁使用本软件处理涉及国家秘密、工作秘密、商业秘密或个人隐私的涉密文件。
  使用者应自行确认所处理材料不属于涉密信息；因违规使用产生的一切后果由使用者自行承担。
· 联网版会把（脱敏后的）文字发送给您自己配置的 AI 服务商，请勿用于涉密或敏感材料。
· 排版结果由使用者自行审核把关，确保内容与格式符合发文单位要求及国家有关法规。
  开发者不对排版结果的正确性、完整性、适用性作出任何承诺。
· 本软件按"现状"提供，不构成任何明示或默示的担保；
  因使用或无法使用本软件产生的任何直接或间接损失，开发者不承担法律责任。
· 使用本软件即表示您已阅读、理解并接受上述全部条款；如不同意，请立即停止使用并删除本软件。
"""


class Section(ttk.Frame):
    """可折叠分区：点标题栏或右侧 ▶/▼ 收起/展开，收起后只留标题栏。"""

    def __init__(self, master, title, expanded=True):
        super().__init__(master, style="TFrame")
        self._expanded = bool(expanded)
        self.head = tk.Frame(self, bg=PANEL, highlightbackground=BORDER,
                             highlightthickness=1, cursor="hand2")
        self.head.pack(fill="x")
        self.title = tk.Label(self.head, text=title, bg=PANEL, fg=ACCENT_DARK,
                              font=(FONT, 10, "bold"), anchor="w", cursor="hand2")
        self.title.pack(side="left", fill="x", expand=True, padx=(9, 0), pady=5)
        self.arrow = tk.Label(self.head, text="", bg=PANEL, fg=ACCENT_DARK,
                              font=(FONT, 9, "bold"), width=3, cursor="hand2")
        self.arrow.pack(side="right", padx=(0, 2))
        self.body = tk.Frame(self, bg=BG, highlightbackground=BORDER, highlightthickness=1)
        self.body.pack(fill="x", expand=False)
        for w in (self.head, self.title, self.arrow):
            w.bind("<Button-1>", lambda e: self.toggle())
        self._apply()

    def toggle(self):
        self._expanded = not self._expanded
        self._apply()

    def expand(self, yes=True):
        self._expanded = bool(yes)
        self._apply()

    def is_expanded(self):
        return self._expanded

    def _apply(self):
        self.arrow.configure(text="▼" if self._expanded else "▶")
        if self._expanded:
            self.body.pack(fill="x", expand=False)
        else:
            self.body.pack_forget()


class ScrollFrame(ttk.Frame):
    """可纵向滚动的容器：小屏幕下右侧参数区放不下时可以滚动，底部按钮始终可见。"""

    def __init__(self, master, width=400, **kw):
        super().__init__(master, style="TFrame", **kw)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0, width=width,
                                borderwidth=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas, style="TFrame")
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")
        self.inner.bind("<Configure>", self._on_inner)
        self.canvas.bind("<Configure>", self._on_canvas)
        self._hover = False
        self.canvas.bind("<Enter>", lambda e: self._set_hover(True))
        self.canvas.bind("<Leave>", lambda e: self._set_hover(False))
        self.inner.bind("<Enter>", lambda e: self._set_hover(True))
        self.inner.bind("<Leave>", lambda e: self._set_hover(False))
        self.bind_all("<MouseWheel>", self._on_wheel, add="+")

    def _set_hover(self, v):
        self._hover = v

    def _on_inner(self, _e=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas(self, e):
        try:
            self.canvas.itemconfigure(self._win, width=e.width)
        except Exception:
            pass

    def _on_wheel(self, e):
        # 不用 hover 标志（指针进入子控件会触发父窗口 Leave 导致滚轮失效）：
        # 直接判断指针是否落在本滚动容器矩形内
        try:
            px, py = self.winfo_pointerxy()
            x0, y0 = self.canvas.winfo_rootx(), self.canvas.winfo_rooty()
            x1 = x0 + self.canvas.winfo_width()
            y1 = y0 + self.canvas.winfo_height()
            if not (x0 <= px < x1 and y0 <= py < y1):
                return
            delta = -1 if e.delta > 0 else 1
            self.canvas.yview_scroll(delta, "units")
            return "break"
        except Exception:
            pass


def _res(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "assets", name)


class CheckRow(ttk.Frame):
    """自绘勾选框：未勾选灰□，勾选绿√（避开 clam 把勾显示成×）。"""

    def __init__(self, master, text, var, command=None):
        super().__init__(master, style="TFrame")
        self.var = var
        self.command = command
        self.lbl = tk.Label(self, text="□ " + text, bg=BG, fg=TEXT,
                            font=(FONT, 9), anchor="w", cursor="hand2")
        self.lbl.pack(fill="x")
        self.lbl.bind("<Button-1>", self._toggle)
        self._refresh()

    def _toggle(self, _e=None):
        self.var.set(not self.var.get())
        self._refresh()
        if self.command:
            self.command()

    def _refresh(self):
        on = self.var.get()
        self.lbl.configure(text=("√ " if on else "□ ") + self._text(),
                           fg=(CHECK_GREEN if on else CHECK_EMPTY))

    def _text(self):
        return self.lbl.cget("text")[2:]


class App:
    # ★整体缩放★ 以 1180×880 为设计基准，窗口变小/变大时界面整体等比缩放
    BASE_W = 1180
    BASE_H = 880
    ZOOM_MIN = 0.70
    ZOOM_MAX = 1.60

    def __init__(self, root):
        self.root = root
        self.busy = False
        self._q = queue.Queue()
        self.vars = {}
        self.checks = {}
        self.ai_vars = {}
        self.var_header = tk.StringVar(value=HEADER_STYLE_NONE)
        self.var_outdir = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Desktop"))
        self.var_mode = tk.StringVar(value=MODE_ONLINE_LABEL if IS_ONLINE_EDITION else MODE_OFFLINE_LABEL)
        self._zoom = 1.0
        self._zoom_job = None
        self._wrap_labels = []
        self._seal_label = None
        try:
            self._base_scaling = float(root.tk.call("tk", "scaling"))
        except Exception:
            self._base_scaling = 1.3333
        self._init_style()
        self._build_menu()
        self._build()
        self.root.after(120, self._drain)

    # ---------- 主题 ----------
    def _init_style(self):
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            return
        self._apply_style(1.0)

    def _apply_style(self, s):
        """按缩放系数重配 ttk 样式（字号由 tk scaling 自动缩放，这里只缩放像素内边距）。"""
        st = ttk.Style()
        px = lambda v: int(round(v * s))
        st.configure(".", background=BG, foreground=TEXT, font=(FONT, 9))
        st.configure("TFrame", background=BG)
        st.configure("Banner.TFrame", background=ACCENT)
        st.configure("Bar.TFrame", background=PANEL)
        st.configure("TLabel", background=BG, foreground=TEXT)
        st.configure("Title.TLabel", background=ACCENT, foreground="#FFFFFF", font=(FONT, 15, "bold"))
        st.configure("Sub.TLabel", background=ACCENT, foreground=GOLD, font=(FONT, 9))
        st.configure("Section.TLabel", background=BG, foreground=ACCENT_DARK, font=(FONT, 10, "bold"))
        st.configure("Hint.TLabel", background=BG, foreground=HINT, font=(FONT, 8))
        st.configure("Bar.TLabel", background=PANEL, foreground=SUBTLE, font=(FONT, 9))
        st.configure("TLabelframe", background=BG, bordercolor=BORDER, relief="flat")
        st.configure("TLabelframe.Label", background=BG, foreground=ACCENT_DARK, font=(FONT, 10, "bold"))
        st.configure("TButton", background=PANEL, foreground=TEXT, bordercolor=BORDER,
                     focuscolor=PANEL, padding=(px(8), px(5)), font=(FONT, 9))
        st.map("TButton", background=[("active", "#E8DCC0"), ("disabled", "#DDD6C8")])
        st.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF",
                     bordercolor=ACCENT_DARK, focuscolor=ACCENT,
                     padding=(px(14), px(9)), font=(FONT, 12, "bold"))
        st.map("Accent.TButton", background=[("active", ACCENT_DARK)])
        st.configure("TNotebook", background=BG, bordercolor=BORDER)
        st.configure("TNotebook.Tab", background=PANEL, foreground=SUBTLE, font=(FONT, 10),
                     padding=(px(12), px(5)))
        st.map("TNotebook.Tab", background=[("selected", BG)], foreground=[("selected", ACCENT_DARK)])
        st.configure("TEntry", fieldbackground="#FFFFFF", bordercolor=BORDER, insetcolor="#FFFFFF")
        st.map("TEntry", bordercolor=[("focus", ACCENT)])
        st.configure("TCombobox", fieldbackground="#FFFFFF", background=PANEL, arrowcolor=ACCENT_DARK)
        st.configure("TCheckbutton", background=BG)
        st.configure("Horizontal.TSeparator", background=BORDER)
        st.configure("TProgressbar", background=ACCENT, troughcolor=PANEL,
                     bordercolor=BORDER, lightcolor=ACCENT, darkcolor=ACCENT)

    # ---------- ★整体缩放★ ----------
    def _on_resize(self, _e=None):
        if self._zoom_job is not None:
            try:
                self.root.after_cancel(self._zoom_job)
            except Exception:
                pass
        self._zoom_job = self.root.after(90, self._apply_zoom)

    def _apply_zoom(self):
        """窗口尺寸变化 → 界面整体等比缩放（字号、控件内边距、右侧栏宽、徽标一起变）。"""
        self._zoom_job = None
        r = self.root
        w, h = r.winfo_width(), r.winfo_height()
        if w <= 10 or h <= 10:
            return
        s = min(float(w) / self.BASE_W, float(h) / self.BASE_H)
        s = max(self.ZOOM_MIN, min(self.ZOOM_MAX, s))
        s = round(s * 25) / 25.0          # 4% 步进，避免拖动时抖动
        if abs(s - self._zoom) < 0.001:
            return
        self._zoom = s
        try:
            r.tk.call("tk", "scaling", self._base_scaling * s)
        except Exception:
            pass
        try:
            self._apply_style(s)
        except Exception:
            pass
        try:
            self.scroll.canvas.configure(width=int(getattr(self, "_right_w", 330) * s))
        except Exception:
            pass
        try:
            self.progress.configure(length=int(180 * s))
        except Exception:
            pass
        try:
            self.text_in.configure(padx=int(8 * s), pady=int(6 * s))
        except Exception:
            pass
        for lab in self._wrap_labels:
            try:
                lab.configure(wraplength=int(340 * s))
            except Exception:
                pass
        if self._seal_label is not None:
            photo = self._make_seal(int(44 * s))
            if photo is not None:
                try:
                    self._seal_label.configure(image=photo)
                except Exception:
                    pass

    def _build_menu(self):
        mbar = tk.Menu(self.root)
        helpm = tk.Menu(mbar, tearoff=0)
        helpm.add_command(label="使用说明（含免责声明）", command=self.show_help_window)
        helpm.add_separator()
        helpm.add_command(label="联系开发者", command=self.show_contact)
        helpm.add_command(label="关于", command=self.show_about)
        mbar.add_cascade(label="操作", menu=helpm)
        self.root.config(menu=mbar)

    # ---------- 横幅徽标 ----------
    _SEAL_FONTS = (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhl.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\simkai.ttf",
        r"C:\Windows\Fonts\simfang.ttf",
    )

    @staticmethod
    def _seal_font(ImageFont, px):
        for path in App._SEAL_FONTS:
            try:
                f = ImageFont.truetype(path, px)
            except Exception:
                continue
            if hasattr(f, "getmask2"):
                return f
        return None

    def _make_seal(self, size=40):
        try:
            from PIL import Image, ImageDraw, ImageFont, ImageTk
        except Exception:
            return None
        try:
            img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            d = ImageDraw.Draw(img)
            d.rounded_rectangle([0, 0, size - 1, size - 1], radius=8,
                                fill=ACCENT_DARK, outline=GOLD, width=2)
            fnt = self._seal_font(ImageFont, int(size * 0.62))
            if fnt is not None:
                d.text((size // 2, size // 2), "\u516c", font=fnt, fill="#FFE9A8", anchor="mm")
            photo = ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS))
            self._seal_photo = photo
            return photo
        except Exception:
            try:
                self._seal_photo = None
            except Exception:
                pass
            return None

    # ---------- 布局 ----------
    def _build(self):
        r = self.root
        r.title("%s v%s（%s）" % (APP_NAME, APP_VERSION, EDITION_TAG))
        # ★v2★ 初始尺寸按屏幕收缩：避免小屏幕上按钮被裁掉
        sw = r.winfo_screenwidth()
        sh = r.winfo_screenheight()
        w = max(820, min(1180, sw - 60))
        h = max(540, min(900, sh - 100))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 3)
        r.geometry("%dx%d+%d+%d" % (w, h, x, y))
        r.minsize(760, 520)
        try:
            ico = _res("app.ico")
            if os.path.isfile(ico):
                r.iconbitmap(ico)
        except Exception:
            pass
        r.protocol("WM_DELETE_WINDOW", self._on_close)
        r.bind("<Control-Return>", lambda e: self.run())

        # 顶部横幅
        banner = ttk.Frame(r, style="Banner.TFrame")
        banner.pack(side="top", fill="x")
        seal = self._make_seal(44)
        if seal is not None:
            self._seal_label = tk.Label(banner, image=seal, bg=ACCENT)
            self._seal_label.pack(side="left", padx=(14, 8), pady=8)
        ttk.Label(banner, text=APP_NAME, style="Title.TLabel").pack(side="left")
        tk.Button(banner, text="联系开发者", command=self.show_contact, bg=GOLD,
                  fg=ACCENT_DARK, activebackground="#E6C55A", relief="flat", bd=0,
                  font=(FONT, 9, "bold"), cursor="hand2",
                  padx=12, pady=4).pack(side="right", padx=(6, 14))

        # ★v2★ 底部固定操作栏（先 pack，保证任何屏幕高度下都可见）
        bar = ttk.Frame(r, style="Bar.TFrame")
        bar.pack(side="bottom", fill="x")
        self.btn_run = ttk.Button(bar, text="开 始 排 版 导 出", style="Accent.TButton",
                                  command=self.run)
        self.btn_run.pack(side="right", padx=(10, 14), pady=8)
        ttk.Button(bar, text="打开输出目录", command=self.open_outdir).pack(
            side="right", padx=(0, 4), pady=8)
        self.progress = ttk.Progressbar(bar, mode="determinate", length=180)
        self.progress.pack(side="left", padx=(14, 10), pady=12)

        body = ttk.Frame(r)
        body.pack(side="top", fill="both", expand=True, padx=10, pady=8)

        # 左：模式切换（最左）+ 粘贴输入 + 导出目录 + 日志
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)

        # ★排版模式放到最左边★：自绘分段按钮（选中=深红底白字，未选中=米白底深字）
        modebar = ttk.Frame(left, style="Bar.TFrame")
        modebar.pack(fill="x", pady=(0, 6))
        self.btn_mode_off = tk.Button(modebar, text="单机排版", relief="flat", bd=0,
                                      cursor="hand2", padx=18, pady=7, font=(FONT, 10, "bold"),
                                      command=lambda: self._set_mode(MODE_OFFLINE_LABEL))
        self.btn_mode_off.pack(side="left", padx=(10, 0), pady=6)
        self.btn_mode_on = tk.Button(modebar, text="联网增强", relief="flat", bd=0,
                                     cursor="hand2", padx=18, pady=7, font=(FONT, 10, "bold"),
                                     command=lambda: self._set_mode(MODE_ONLINE_LABEL))
        self.btn_mode_on.pack(side="left", padx=(2, 10), pady=6)

        # ★小窗口保可见★：日志/导出目录先以 side=bottom 占位，输入框吃剩余空间，
        # 任何窗口高度下导出目录与日志都不被裁掉；Text/ScrolledText 请求尺寸设为最小，
        # 避免默认 80 字符宽把右栏挤出窗口。
        logf = ttk.LabelFrame(left, text="处理日志 / 自检报告")
        logf.pack(side="bottom", fill="x", expand=False, pady=(0, 4))
        self.console = scrolledtext.ScrolledText(logf, height=6, width=1, font=(FONT, 9),
                                                 state="disabled",
                                                 wrap="word", background="#FFFFFF", foreground=TEXT)
        self.console.pack(fill="both", expand=True, padx=4, pady=4)

        ofr = ttk.Frame(left)
        ofr.pack(side="bottom", fill="x", pady=4)
        self.ofr = ofr
        ttk.Label(ofr, text="导出目录：").pack(side="left")
        ttk.Entry(ofr, textvariable=self.var_outdir).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(ofr, text="浏览…", command=self.pick_outdir).pack(side="left")

        inframe = ttk.LabelFrame(left, text="粘贴公文文字（第一行作为标题，每行一个段落）")
        inframe.pack(side="top", fill="both", expand=True)
        tb = ttk.Frame(inframe)
        tb.pack(fill="x", padx=4, pady=(4, 2))
        ttk.Button(tb, text="粘贴剪贴板", command=self.paste_clipboard).pack(side="left")
        ttk.Button(tb, text="清空", command=self.clear_text).pack(side="left", padx=6)
        self.lbl_count = ttk.Label(tb, text="0 字", style="Hint.TLabel")
        self.lbl_count.pack(side="right", padx=4)
        self.text_in = tk.Text(inframe, wrap="word", font=(FONT, 11), undo=True,
                               width=1, height=1,
                               background="#FFFFFF", foreground=TEXT,
                               insertbackground=ACCENT_DARK, padx=8, pady=6)
        self.text_in.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.text_in.bind("<KeyRelease>", lambda e: self._update_count())

        # 右：参数（可滚动）。右栏收窄到 330，联网 AI 设置放最上面（教程按钮一眼可见）
        self.scroll = ScrollFrame(body, width=330)
        self.scroll.pack(side="right", fill="y", padx=(12, 0))
        right = self.scroll.inner
        self._right_w = 330

        self.sec_ai = None
        if IS_ONLINE_EDITION:
            self.sec_ai = Section(right, "联网 AI 设置", expanded=True)
            self.sec_ai.pack(fill="x", pady=(0, 6))
            af = self.sec_ai.body
            self.btn_key_guide = ttk.Button(af, text="怎么免费拿到 API Key？（教程）",
                                            command=self.show_key_guide)
            self.btn_key_guide.pack(fill="x", padx=9, pady=(6, 3))
            # ★grid 与 pack 不能混用同一容器★：表单行放子容器（grid），勾选项/按钮放外层（pack）
            af_form = ttk.Frame(af, style="TFrame")
            af_form.pack(fill="x")
            for i, (k, lab, is_pwd) in enumerate([("ai_base_url", "接口地址", False),
                                                 ("ai_api_key", "API Key", True),
                                                 ("ai_model", "模型名", False)]):
                ttk.Label(af_form, text=lab + "：").grid(row=i, column=0, sticky="w", padx=9, pady=1)
                v = tk.StringVar(value=str(DEFAULT_CONFIG.get(k, "")))
                self.ai_vars[k] = v
                ttk.Entry(af_form, textvariable=v, show=("*" if is_pwd else "")).grid(
                    row=i, column=1, sticky="ew", padx=(0, 9))
            ttk.Label(af_form, text="超时(秒)：").grid(row=3, column=0, sticky="w", padx=9, pady=1)
            vt = tk.StringVar(value=str(DEFAULT_CONFIG.get("ai_timeout", 30)))
            self.ai_vars["ai_timeout"] = vt
            ttk.Entry(af_form, textvariable=vt, width=8).grid(
                row=3, column=1, sticky="w", padx=(0, 9))
            af_form.columnconfigure(1, weight=1)
            for k, lab in (("ai_desensitize", "上传前脱敏"),
                           ("ai_fill_fields", "AI 补填空缺的版头/落款"),
                           ("ai_proofread", "排版后给校对建议")):
                var = tk.BooleanVar(value=bool(DEFAULT_CONFIG.get(k, True)))
                self.checks[k] = var
                CheckRow(af, lab, var).pack(fill="x", padx=9, pady=1)
            ttk.Button(af, text="测试连接", command=lambda: self._spawn(self.test_ai)).pack(
                fill="x", padx=9, pady=(4, 6))

        sec_head = Section(right, "版头 / 要素", expanded=True)
        sec_head.pack(fill="x", pady=6)
        pf = sec_head.body
        ttk.Label(pf, text="版头样式：").grid(row=0, column=0, sticky="w", padx=7, pady=2)
        self.combo_header = ttk.Combobox(pf, textvariable=self.var_header,
                                         values=HEADER_STYLE_OPTIONS, state="readonly")
        self.combo_header.grid(row=0, column=1, sticky="ew", padx=(0, 7))
        for i, (k, lab) in enumerate([("org_name", "发文机关"), ("doc_number", "发文字号"),
                                      ("signer", "签发人"), ("issuer", "落款署名"),
                                      ("date_text", "成文日期"), ("cc", "抄送"),
                                      ("print_org", "印发机关"), ("print_date", "印发日期")]):
            ttk.Label(pf, text=lab + "：").grid(row=1 + i, column=0, sticky="w", padx=7, pady=1)
            v = tk.StringVar(value=DEFAULT_CONFIG.get(k, ""))
            self.vars[k] = v
            ttk.Entry(pf, textvariable=v).grid(row=1 + i, column=1, sticky="ew", padx=(0, 7))
        pf.columnconfigure(1, weight=1)

        sec_opt = Section(right, "选项（点这里展开/收起）", expanded=False)
        sec_opt.pack(fill="x", pady=6)
        sf = sec_opt.body
        for k, lab in _BOOL_KEYS:
            var = tk.BooleanVar(value=bool(DEFAULT_CONFIG.get(k, True)))
            self.checks[k] = var
            CheckRow(sf, lab, var).pack(fill="x", padx=9, pady=1)
        self.sec_opt = sec_opt

        sec_font = Section(right, "字体", expanded=False)
        sec_font.pack(fill="x", pady=6)
        bf = sec_font.body
        ttk.Button(bf, text="检测字体", command=self.check_fonts).pack(fill="x", padx=9, pady=3)
        ttk.Button(bf, text="一键准备字体（免管理员）",
                   command=lambda: self._spawn(self.install_fonts)).pack(fill="x", padx=9, pady=3)
        ttk.Button(bf, text="选择字体文件安装…", command=self.install_font_files).pack(
            fill="x", padx=9, pady=3)

        self._on_mode()
        # ★整体缩放★ 窗口尺寸变化时重算缩放系数
        r.bind("<Configure>", self._on_resize)
        self.root.after(120, self._apply_zoom)

    def _set_mode(self, mode):
        if mode == MODE_ONLINE_LABEL and not IS_ONLINE_EDITION:
            messagebox.showinfo("提示", "当前是单机版，不能联网增强。\n"
                                        "请使用「公文一键排版助手(联网版)」。", parent=self.root)
            return
        self.var_mode.set(mode)
        self._on_mode()

    def _on_mode(self):
        """刷新两个模式按钮的选中样式，并在联网版里展开 AI 设置。"""
        online = (self.var_mode.get() == MODE_ONLINE_LABEL)
        try:
            for btn, on in ((self.btn_mode_off, not online), (self.btn_mode_on, online)):
                if on:
                    btn.configure(bg=ACCENT, fg="#FFFFFF", activebackground=ACCENT_DARK,
                                  activeforeground="#FFFFFF", font=(FONT, 10, "bold"))
                else:
                    btn.configure(bg="#FFFFFF", fg=TEXT, activebackground="#E8DCC0",
                                  activeforeground=TEXT, font=(FONT, 10))
            if not IS_ONLINE_EDITION:
                self.btn_mode_on.configure(bg="#EFE8DA", fg="#A8A092",
                                           activebackground="#EFE8DA", activeforeground="#A8A092")
        except Exception:
            pass
        if not IS_ONLINE_EDITION:
            return
        if self.sec_ai is not None:
            self.sec_ai.expand(online)

    # ---------- 线程安全日志 ----------
    def log(self, msg):
        self._q.put(str(msg))

    def _drain(self):
        try:
            while True:
                item = self._q.get_nowait()
                if item is _DONE:
                    self.busy = False
                    self.btn_run.configure(state="normal")
                    continue
                self.console.configure(state="normal")
                self.console.insert("end", item + "\n")
                self.console.see("end")
                self.console.configure(state="disabled")
        except queue.Empty:
            pass
        self.root.after(120, self._drain)

    def _spawn(self, fn, *a):
        if self.busy:
            return
        self.busy = True
        self.btn_run.configure(state="disabled")

        def w():
            try:
                fn(*a)
            except Exception as e:
                self.log("出错：%s" % e)
            finally:
                self._q.put(_DONE)
        threading.Thread(target=w, daemon=True).start()

    # ---------- 菜单对话框 ----------
    def show_key_guide(self):
        """免费拿 API Key 的教程（联网版内置）：网址 + 步骤 + 一键填入。"""
        win = tk.Toplevel(self.root)
        win.title("怎么免费拿到 API Key")
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("860x640")
        txt = scrolledtext.ScrolledText(win, wrap="word", font=(FONT, 10),
                                        bg="#FFFFFF", fg=TEXT, relief="flat",
                                        padx=14, pady=12, spacing1=1, spacing3=3)
        txt.pack(fill="both", expand=True, padx=10, pady=(10, 6))
        txt.insert("1.0", KEY_GUIDE_TEXT)
        txt.configure(state="disabled")

        def open_url(url):
            try:
                import webbrowser
                webbrowser.open(url)
            except Exception as e:
                messagebox.showinfo("提示", "打不开浏览器，请手动复制网址：\n%s\n（%s）" % (url, e),
                                    parent=win)

        row = ttk.Frame(win)
        row.pack(fill="x", padx=10, pady=(0, 4))
        for label, url in (("打开智谱", "https://open.bigmodel.cn/"),
                           ("打开硅基流动", "https://cloud.siliconflow.cn/account/ak"),
                           ("打开百度千帆", "https://console.bce.baidu.com/qianfan/overview"),
                           ("打开 Ollama", "https://ollama.com/download")):
            ttk.Button(row, text=label, command=lambda u=url: open_url(u)).pack(
                side="left", padx=(0, 6))
        row2 = ttk.Frame(win)
        row2.pack(fill="x", padx=10, pady=(0, 10))
        for label, base, model in (
                ("填入智谱（免费）", "https://open.bigmodel.cn/api/paas/v4", "glm-4-flash"),
                ("填入硅基流动（免费）", "https://api.siliconflow.cn/v1", "Qwen/Qwen2.5-7B-Instruct"),
                ("填入百度千帆（免费）", "https://qianfan.baidubce.com/v2", "ERNIE-Speed"),
                ("填入本地 Ollama（免 Key）", "http://127.0.0.1:11434/v1", "qwen2.5:7b")):
            ttk.Button(row2, text=label,
                       command=lambda b=base, m=model: self._fill_ai(b, m)).pack(
                side="left", padx=(0, 6))
        ttk.Button(win, text="关闭", command=win.destroy).pack(pady=(0, 10))
        win.update_idletasks()
        win.geometry("+%d+%d" % (self.root.winfo_rootx() + 50, self.root.winfo_rooty() + 40))

    def _fill_ai(self, base, model):
        """把教程里选的服务商参数填进 AI 设置（Key 仍需自己粘贴）。"""
        if not self.ai_vars:
            return
        self.ai_vars["ai_base_url"].set(base)
        self.ai_vars["ai_model"].set(model)
        self.log("  · 已填入接口地址与模型名：%s / %s（API Key 请自己粘贴）" % (base, model))

    def show_help_window(self):
        win = tk.Toplevel(self.root)
        win.title("使用说明　·　%s v%s（%s）" % (APP_NAME, APP_VERSION, EDITION_TAG))
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("820x680")
        txt = scrolledtext.ScrolledText(win, wrap="word", font=(FONT, 10),
                                        bg="#FFFFFF", fg=TEXT, relief="flat",
                                        padx=14, pady=12, spacing1=1, spacing3=3)
        txt.pack(fill="both", expand=True, padx=10, pady=(10, 6))
        txt.insert("1.0", HELP_TEXT.format(ver=APP_VERSION, edition=EDITION_TAG))
        txt.configure(state="disabled")
        ttk.Button(win, text="关闭", command=win.destroy).pack(pady=(0, 10))
        win.update_idletasks()
        win.geometry("+%d+%d" % (self.root.winfo_rootx() + 60, self.root.winfo_rooty() + 40))

    def show_about(self):
        self._info("关于", "%s v%s（%s）\n遵循 GB/T 9704-2012《党政机关公文格式》。\n"
                          "排版为确定性引擎；联网版的 AI 仅做结构识别与要素抽取，"
                          "不改动版式与原文表述。" % (APP_NAME, APP_VERSION, EDITION_TAG))

    def show_contact(self):
        win = tk.Toplevel(self.root)
        win.title("联系开发者")
        win.configure(bg=BG)
        ttk.Label(win, text="扫码加微信联系开发者", style="Section.TLabel").pack(pady=(10, 4))
        png = _res("contact.png")
        photo = None
        if os.path.isfile(png):
            try:
                from PIL import Image, ImageTk
                im = Image.open(png)
                ratio = min(1.0, 280.0 / max(im.size))
                im = im.resize((int(im.size[0] * ratio), int(im.size[1] * ratio)))
                photo = ImageTk.PhotoImage(im)
                tk.Label(win, image=photo, bg=BG).pack(padx=16, pady=(0, 12))
            except Exception:
                photo = None
        if photo is None:
            ttk.Label(win, text="(未能加载微信二维码图片)", style="Hint.TLabel").pack(pady=20)
        win.image_ref = photo  # 防 GC

    def _info(self, title, msg):
        messagebox.showinfo(title, msg, parent=self.root)

    # ---------- 输入区 ----------
    def _update_count(self):
        try:
            n = len(self.text_in.get("1.0", "end-1c"))
        except Exception:
            n = 0
        self.lbl_count.configure(text="%d 字" % n)

    def paste_clipboard(self):
        try:
            txt = self.root.clipboard_get()
        except Exception:
            messagebox.showinfo("提示", "剪贴板里没有文字。", parent=self.root)
            return
        if not txt:
            return
        try:
            self.text_in.delete("sel.first", "sel.last")
        except Exception:
            pass
        self.text_in.insert("insert", txt)
        self._update_count()

    def clear_text(self):
        self.text_in.delete("1.0", "end")
        self._update_count()

    def pick_outdir(self):
        d = filedialog.askdirectory(initialdir=self.var_outdir.get())
        if d:
            self.var_outdir.set(d)

    def open_outdir(self):
        d = self.var_outdir.get()
        if not os.path.isdir(d):
            messagebox.showinfo("提示", "目录还不存在：%s" % d, parent=self.root)
            return
        try:
            os.startfile(d)
        except Exception as e:
            messagebox.showinfo("提示", "打不开目录：%s" % e, parent=self.root)

    def build_config(self):
        cfg = {"header_style": self.var_header.get()}
        for k, v in self.vars.items():
            cfg[k] = v.get()
        for k, var in self.checks.items():
            cfg[k] = var.get()
        for k, v in self.ai_vars.items():
            if k == "ai_timeout":
                try:
                    cfg[k] = float(v.get())
                except (TypeError, ValueError):
                    cfg[k] = 30.0
            else:
                cfg[k] = v.get().strip()
        online = IS_ONLINE_EDITION and (self.var_mode.get() == MODE_ONLINE_LABEL)
        cfg["ai_enabled"] = bool(online)
        return cfg

    # ---------- 字体 ----------
    def check_fonts(self):
        self.log("— 字体检测 —")
        for name, ok, note in F.check_status_detail():
            self.log("  %s ： %s" % (name, note))

    def install_fonts(self):
        self.log("— 一键准备字体 —")
        F.install(force=False, log=self.log)

    def install_font_files(self):
        paths = filedialog.askopenfilenames(
            title="选择字体文件（可多选）",
            filetypes=[("字体文件", "*.ttf *.ttc *.otf *.TTF *.TTC *.OTF"), ("所有文件", "*.*")])
        if not paths:
            return
        self.log("— 手动安装字体 —")
        self._spawn(self._do_install_font_files, list(paths))

    def _do_install_font_files(self, paths):
        F.install_files(paths, log=self.log)

    # ---------- AI ----------
    def test_ai(self):
        cfg = self.build_config()
        try:
            import gwps_ai as AI
            ok, msg = AI.available(cfg)
        except Exception as e:
            ok, msg = False, "异常：%s" % e
        self.log("— AI 连接测试 — %s（%s）" % ("可用" if ok else "不可用", msg))

    # ---------- 主流程 ----------
    def run(self):
        if self.busy:
            return
        text = self.text_in.get("1.0", "end-1c").strip()
        if not text:
            messagebox.showinfo("提示", "请先粘贴公文文字。", parent=self.root)
            return
        cfg = self.build_config()
        outdir = self.var_outdir.get()
        if not os.path.isdir(outdir):
            try:
                os.makedirs(outdir)
            except OSError as e:
                messagebox.showinfo("提示", "导出目录不可用：%s" % e, parent=self.root)
                return
        if cfg.get("ai_enabled"):
            if not (cfg.get("ai_base_url") or "").strip():
                if messagebox.askyesno("联网增强", "还没配置 AI 接口地址。\n"
                                                  "是否本次先用单机规则排版？", parent=self.root):
                    cfg["ai_enabled"] = False
                else:
                    return
            else:
                self.log("  · 联网增强已开启（失败会自动降级为单机规则）。")
        self.log("\n==================== 开始排版 ====================")
        self._spawn(self._do_work, text, cfg, outdir)

    def _do_work(self, text, cfg, outdir):
        import re as _re
        if _re.search(r"(?m)^\s*#{1,6}\s|\*\*|^\s*>\s|<[A-Za-z][^>]*>", text or ""):
            self.log("  > 提示：粘贴文字含 Markdown/HTML 标记（#、**、>、标签等），"
                     "本次按原样排版；建议粘贴前清理。")
        proc = E.WordProcessor(config=cfg, log=self.log)
        fd, tmp = tempfile.mkstemp(suffix=".docx", prefix="gwps_out_")
        os.close(fd)
        try:
            report = proc.format_text(text, tmp)
            name = E.build_filename(proc.last_title)
            final = self._unique(os.path.join(outdir, name))
            os.replace(tmp, final)
            self.log("  ✓ 输出：%s" % final)
            self.log("  — 自检 —")
            for rname, ok, detail in report:
                self.log("    [%s] %s %s" % ("通过" if ok else "需核", rname,
                                             ("| " + detail) if detail else ""))
        except Exception as e:
            self.log("  处理失败：%s" % e)
            self.log(traceback.format_exc())
            try:
                if os.path.isfile(tmp):
                    os.remove(tmp)
            except OSError:
                pass

    @staticmethod
    def _unique(path):
        if not os.path.exists(path):
            return path
        base, ext = os.path.splitext(path)
        i = 1
        while os.path.exists("%s(%d)%s" % (base, i, ext)):
            i += 1
        return "%s(%d)%s" % (base, i, ext)

    def _on_close(self):
        try:
            self._save_default()
        except Exception:
            pass
        # 等排版线程收尾再销毁窗口：线程存活时 destroy 会触发 Tcl 跨线程 async 崩溃
        import time as _time
        for _ in range(400):
            if not self.busy:
                break
            try:
                self.root.update()
            except Exception:
                break
            _time.sleep(0.05)
        self.root.destroy()

    def _save_default(self):
        # 存注册表：exe 旁边不留任何文件
        try:
            d = self.build_config()
            d["outdir"] = self.var_outdir.get()
            ST.save(d)
        except Exception:
            pass

    def load_initial(self):
        try:
            ST.migrate_legacy(self.log)
            d = ST.load()
            if d.get("header_style"):
                self.var_header.set(d["header_style"])
            for k, v in self.vars.items():
                if k in d:
                    v.set(d[k])
            for k, var in self.checks.items():
                if k in d:
                    var.set(bool(d[k]))
            for k, v in self.ai_vars.items():
                if k in d and d[k] is not None:
                    v.set(str(d[k]))
            if d.get("outdir"):
                self.var_outdir.set(d["outdir"])
        except Exception:
            pass


def main():
    root = tk.Tk()
    app = App(root)
    app.load_initial()
    root.mainloop()


if __name__ == "__main__":
    main()
