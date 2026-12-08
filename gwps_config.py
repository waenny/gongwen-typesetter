# -*- coding: utf-8 -*-
"""公文一键排版助手 —— 常量与默认配置

行为对齐原版逆向结果，字体/正则/扩展名与原始 exe 一致；
默认值按 GB/T 9704—2012 校准。所有键沿用原版 DEFAULT_CONFIG 命名，
便于与 GUI 参数面板一一对应。

v2.0 变更：
  - 仅「粘贴文字」输入（GUI 不再上传文档）；引擎新增 format_text()。
  - 全文固定行距后置统一（fixed_line_spacing_all）。
  - 标题与正文之间保证恰好一个空段（title_body_blank）。
  - 缺公文字体时写入系统等价字体名（font_fallback）。
  - 双版本：单机离线 / 联网增强（AI 只做结构识别与要素抽取，不碰版式几何）。
"""
import os

APP_NAME = "公文一键排版助手"
APP_VERSION = "2.0.0"

# ---------- 版本（单机 / 联网）----------
# 构建时由 build.ps1 写入 gwps_edition.py；运行环境变量 GWPS_EDITION 可覆盖。
EDITION_OFFLINE = "offline"
EDITION_ONLINE = "online"
MODE_OFFLINE_LABEL = "单机离线（规则引擎）"
MODE_ONLINE_LABEL = "联网增强（AI 识别 + 规则版式）"


def _edition():
    env = (os.environ.get("GWPS_EDITION") or "").strip().lower()
    if env in (EDITION_OFFLINE, EDITION_ONLINE):
        return env
    try:
        import gwps_edition as _ed
        v = (getattr(_ed, "EDITION", "") or "").strip().lower()
        if v in (EDITION_OFFLINE, EDITION_ONLINE):
            return v
    except Exception:
        pass
    return EDITION_OFFLINE


EDITION = _edition()
IS_ONLINE_EDITION = (EDITION == EDITION_ONLINE)

# ---------- 版头样式 ----------
HEADER_STYLE_NONE = "无红色版头"
HEADER_STYLE_BIG = "正式发文（大红头）"
HEADER_STYLE_SMALL = "简化文头（小红头）"
HEADER_STYLE_OPTIONS = [HEADER_STYLE_NONE, HEADER_STYLE_BIG, HEADER_STYLE_SMALL]

# ---------- 字体常量（与原版一致）----------
BODY_FONT = "仿宋_GB2312"
TITLE_FONT = "方正小标宋简体"
H1_FONT = "黑体"
H2_FONT = "楷体_GB2312"
WESTERN_FONT = "Times New Roman"
PAGE_NUMBER_FONT = "宋体"

MAST_RED_RGB = (210, 31, 43)
MAST_RED_HEX = "D21F2B"

# ---------- 字体回退链（缺字体时写入的等价字体名，按顺序取第一个已安装的）----------
FONT_FALLBACK = {
    "仿宋_GB2312": ["仿宋_GB2312", "仿宋", "FangSong", "华文仿宋", "STFangsong"],
    "楷体_GB2312": ["楷体_GB2312", "楷体", "KaiTi", "华文楷体", "STKaiti"],
    "方正小标宋简体": ["方正小标宋简体", "方正简体小标宋体", "华文中宋", "STZhongsong",
                  "中易小标宋", "宋体", "SimSun"],
    "黑体": ["黑体", "SimHei", "微软雅黑", "Microsoft YaHei"],
    "宋体": ["宋体", "SimSun"],
    "Times New Roman": ["Times New Roman"],
}

# ---------- 支持的文件扩展名（仅引擎/CLI 兼容用；GUI v2 只接受粘贴文字）----------
SUPPORTED_EXTENSIONS = (".docx", ".doc", ".wps", ".txt", ".md")

# ---------- 序数正则（与原版逐字一致）----------
CHINESE_NUM = r"[一二三四五六七八九十百千万零]+"
RE_HAS_CHINESE = r"[一-\u9fff]"
# 第一层：一、二、……        RE_H1
# 第二层：（一）（二）……     RE_H2
# 第三层：1. 2. ……（半/全角点）RE_H3
# 第四层：（1）（2）……       RE_H4
RE_H1_PATTERN = r"^" + CHINESE_NUM + r"\s*、"
RE_H2_PATTERN = r"^[（(]" + CHINESE_NUM + r"[）)]"
RE_H3_PATTERN = r"^\d+\s*[.．]"
RE_H4_PATTERN = r"^[（(]\d+[）)]"

# ---------- 默认配置（GB/T 9704 校准）----------
# 版面：天头37 订口28 版心156×225 → 下≈35 右≈26（mm）；页码距版心下缘7mm
# 字号：二号=22pt 三号=16pt 四号=14pt；行距固定≈28磅（22行/28字网格）
DEFAULT_CONFIG = {
    # 页面
    "margin_top_cm": 3.7,
    "margin_bottom_cm": 3.5,
    "margin_left_cm": 2.8,
    "margin_right_cm": 2.6,
    "footer_distance_cm": 2.8,
    "page_number_font": PAGE_NUMBER_FONT,
    "page_number_size": 14,
    # 标题
    "title_font": TITLE_FONT,
    "title_size": 22,
    "subtitle_font": TITLE_FONT,
    "subtitle_size": 16,
    "h1_font": H1_FONT,
    "h1_size": 16,
    "h2_font": H2_FONT,
    "h2_size": 16,
    # 正文
    "body_font": BODY_FONT,
    "body_size": 16,
    "western_font": WESTERN_FONT,
    "line_spacing": 28,
    "title_line_spacing": 33,
    "indent_chars": 2,
    "title_before_blank": 0,
    "title_after_blank": 0,
    # v2：全文固定行距 + 标题与正文间空一行
    "fixed_line_spacing_all": True,
    "title_body_blank": True,
    "image_line_spacing_pad": 2,
    # v2：缺字体时写入等价字体名（保证对方电脑打开即正常显示）
    "font_fallback": True,
    # 落款
    "sign_blank": 1,
    "sign_right_chars": 4,
    "first_para_as_title": True,
    # 版头
    "header_style": HEADER_STYLE_NONE,
    "mast_font": TITLE_FONT,
    "mast_size_big": 26,
    "mast_size_small": 22,
    "mast_top_blank_lines": 2,
    "mast_top_gap_mm": 35,
    "grid_line_pitch": 580,
    "grid_char_space": 0,
    "org_name": "",
    "doc_number": "",
    "signer": "",
    "issuer": "",
    "date_text": "",
    # 智能开关
    "remove_spaces": True,
    "normalize_punctuation": True,
    "normalize_western": True,
    "remove_blank_lines": True,
    "set_outline": True,
    "enable_attachment_formatting": True,
    "enable_table_formatting": True,
    "table_body_center": True,
    "enable_image_formatting": True,
    "figcaption_size": 12,
    "enable_footer_notes": True,
    "h1_bold": False,
    "h2_bold": False,
    "h3_bold": True,     # ★v2.1★ 三级标题（1.）默认加粗
    "h4_bold": False,
    "cc": "",
    "print_org": "",
    "print_date": "",
    # 表格
    "table_header_font": H1_FONT,
    "table_font": BODY_FONT,
    "table_size": 14,
    "table_line_spacing": 22,
    "table_row_height_cm": 0.8,
    "table_width_percent": 100,
    "table_header_bold": True,
    "table_auto_col_width": True,
    "table_unified_borders": True,
    "table_smart_align": True,
    "table_border_size_pt": 0.5,
    # ---------- 联网增强（AI）----------
    # 仅联网版可用；AI 只做「结构识别 / 要素抽取 / 校对建议」，版式几何一律由规则引擎决定。
    "ai_enabled": False,
    "ai_base_url": "https://api.deepseek.com/v1",
    "ai_api_key": "",
    "ai_model": "deepseek-chat",
    "ai_timeout": 30,
    "ai_desensitize": True,      # 上传前脱敏（身份证/手机号/邮箱/银行卡/金额）
    "ai_fill_fields": True,      # 用 AI 抽取结果填补界面留空的版头/落款要素
    "ai_proofread": False,       # 排完版后给校对建议（只提示，不改原文）
}
