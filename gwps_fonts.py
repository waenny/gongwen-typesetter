# -*- coding: utf-8 -*-
"""公文常用字体：检测 / 一键准备 / 手动安装 / 等价字体回退

v2.0 修复与增强（原「一键安装字体」永远装不进去的三个根因）：

1) **注册表键不存在就抛异常**：原实现用 winreg.OpenKey(HKCU\\...\\Fonts, KEY_SET_VALUE)，
   全新用户配置下 HKCU\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts **经常不存在**，
   OpenKey 直接 FileNotFoundError → 每个字体都进 failed。改为 CreateKeyEx（不存在则创建）。
2) **随包 fonts/ 目录是空的**：商业字体不可再分发，仓库只留 README.txt，
   于是永远走到「内嵌字体缺失」。v2 增加两级来源：
   系统等价字体（仿宋/楷体/黑体 Win7+ 自带；标题字体可用华文中宋/宋体）+ 手动选择字体文件。
3) **装了也不显示**：文档里写「仿宋_GB2312」但本机只有「仿宋」时，Word 会静默回退成宋体。
   v2 提供 resolve()：排版时按回退链写入**本机已安装**的等价字体名（可在选项里关闭）。

安装仍然是用户级、免管理员：字体文件复制到 %LOCALAPPDATA%\\Microsoft\\Windows\\Fonts，
HKCU\\...\\Fonts 写绝对路径，再 gdi32.AddFontResourceW + 广播 WM_FONTCHANGE。
"""
import os
import sys

from gwps_config import FONT_FALLBACK

# 展示名 -> (注册表匹配字干, 随包候选文件名)
COMMON_FONTS = [
    ("仿宋_GB2312", "仿宋", ("仿宋_GB2312.ttf", "仿宋_GB2312.TTF")),
    ("楷体_GB2312", "楷体", ("楷体_GB2312.ttf", "楷体_GB2312.TTF")),
    ("方正小标宋简体", "方正小标宋", ("方正小标宋简体.ttf", "方正简体小标宋体.TTF",
                                     "方正简体小标宋体.ttf", "方正小标宋简体.TTF")),
    ("黑体", "黑体", ("黑体.ttf", "simhei.ttf", "SimHei.ttf")),
]

# 系统自带字体的英文族名：注册表里常常只写 SimHei/SimSun，中文名匹配不上会误报"缺失"
_ALIASES = {
    "黑体": ("SimHei",),
    "仿宋": ("FangSong",),
    "楷体": ("KaiTi",),
    "宋体": ("SimSun",),
    "仿宋_GB2312": ("FangSong_GB2312",),
    "楷体_GB2312": ("KaiTi_GB2312",),
    "方正小标宋简体": ("FZXiaoBiaoSong-B05S",),
}

# 系统字体目录里的"文件名 → 族名"（注册表值名常只有英文名，中文族名要靠文件反推）
_FILE_FAMILIES = {
    "simhei.ttf": ("黑体", "SimHei"),
    "simfang.ttf": ("仿宋", "FangSong"),
    "simkai.ttf": ("楷体", "KaiTi"),
    "simsun.ttc": ("宋体", "SimSun"),
    "msyh.ttc": ("微软雅黑", "Microsoft YaHei"),
    "msyh.ttf": ("微软雅黑", "Microsoft YaHei"),
    "msyhl.ttc": ("微软雅黑 Light",),
    "stzhongs.ttf": ("华文中宋", "STZhongsong"),
    "stfangso.ttf": ("华文仿宋", "STFangsong"),
    "stkaiti.ttf": ("华文楷体", "STKaiti"),
    "times.ttf": ("Times New Roman",),
    "timesbd.ttf": ("Times New Roman",),
}

_FONT_EXT = (".ttf", ".ttc", ".otf", ".TTF", ".TTC", ".OTF")

REG_FONTS_KEY = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"

_cache = {"families": None}


# ---------------------------------------------------------------- 目录
def _user_font_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
    return os.path.join(base, "Microsoft", "Windows", "Fonts")


def _sys_font_dir():
    return os.path.join(os.environ.get("WINDIR", r"C:\\Windows"), "Fonts")


def _bundled_fonts_dir():
    meipass = getattr(sys, "_MEIPASS", None)
    root = meipass or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(root, "fonts")


# ---------------------------------------------------------------- 检测
def _registry_font_names():
    names = set()
    try:
        import winreg
    except ImportError:
        return names
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            key = winreg.OpenKey(hive, REG_FONTS_KEY)
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    names.add(winreg.EnumValue(key, i)[0])
                    i += 1
                except OSError:
                    break
        finally:
            winreg.CloseKey(key)
    return names


def _dir_families():
    """字体目录里能确认的族名：已知文件名映射 + 任意字体文件的文件名主干。"""
    fams = set()
    for d in (_sys_font_dir(), _user_font_dir()):
        try:
            entries = os.listdir(d)
        except OSError:
            continue
        for name in entries:
            low = name.lower()
            if low in _FILE_FAMILIES:
                fams.update(_FILE_FAMILIES[low])
            stem, ext = os.path.splitext(name)
            if ext in _FONT_EXT and stem:
                fams.add(stem)
    return fams


def installed_families(refresh=False):
    """本机已安装字体族名集合（注册表值名 + 字体目录反推）。"""
    if _cache["families"] is not None and not refresh:
        return _cache["families"]
    heads = set()
    for r in _registry_font_names():
        for part in r.split(" (")[0].split("&"):
            part = part.strip()
            if part:
                heads.add(part)
    heads.update(_dir_families())
    _cache["families"] = heads
    return heads


def _family_installed(disp, families):
    """按族名精确匹配：'仿宋_GB2312' 命中；系统自带字体用英文别名兜底。"""
    if disp in families:
        return True
    return any(a in families for a in _ALIASES.get(disp, ()))


def check_status(refresh=True):
    """返回 [(展示名, 是否已安装)]（保持旧接口，test_fonts.py 依赖）。"""
    return [(d, ok) for d, ok, _ in check_status_detail(refresh=refresh)]


def check_status_detail(refresh=True):
    """返回 [(展示名, 是否已安装, 说明)]；说明里给出等价字体或安装建议。"""
    fams = installed_families(refresh=refresh)
    out = []
    for disp, _stem, _fnames in COMMON_FONTS:
        ok = _family_installed(disp, fams)
        if ok:
            note = "已安装"
        else:
            eq = resolve(disp, families=fams)
            if eq and eq != disp:
                note = "未安装；本机可用等价字体「%s」，排版时自动改写" % eq
            else:
                note = "未安装，且本机无等价字体；请点「选择字体文件安装…」"
        out.append((disp, ok, note))
    return out


def resolve(name, families=None):
    """按回退链返回本机已安装的字体名；一个都没有则返回 None。"""
    if not name:
        return None
    fams = families if families is not None else installed_families()
    chain = FONT_FALLBACK.get(name) or [name]
    for cand in chain:
        if cand in fams or _family_installed(cand, fams):
            return cand
    return None


# ---------------------------------------------------------------- 安装底层
def _add_font_resource(abs_path):
    try:
        import ctypes
        ctypes.windll.gdi32.AddFontResourceW(abs_path)
    except Exception:
        pass


def _broadcast_font_change():
    try:
        import ctypes
        HWND_BROADCAST = 0xFFFF
        WM_FONTCHANGE = 0x001D
        ctypes.windll.user32.SendMessageTimeoutW(
            HWND_BROADCAST, WM_FONTCHANGE, 0, 0, 0x0002, 1000, ctypes.byref(ctypes.c_void_p()))
    except Exception:
        pass


def _register_user_font(src_file, reg_name, dst_name=None):
    """复制到用户字体目录 + 写 HKCU 注册表（CreateKeyEx，不存在则建）+ 立即生效。

    返回 (目标绝对路径, 错误信息或 None)
    """
    try:
        import winreg
    except ImportError:
        return None, "非 Windows 环境"
    dst = _user_font_dir()
    try:
        os.makedirs(dst, exist_ok=True)
    except OSError as e:
        return None, "创建用户字体目录失败：%s" % e
    out_name = dst_name or os.path.basename(src_file)
    tgt = os.path.abspath(os.path.join(dst, out_name))
    try:
        if os.path.abspath(src_file).lower() != tgt.lower():
            _copy(src_file, tgt)
    except Exception as e:
        return None, "复制字体失败：%s" % e
    try:
        # ★关键修复★：CreateKeyEx 而不是 OpenKey —— 全新用户配置下 HKCU\Fonts 常不存在
        key = winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REG_FONTS_KEY, 0,
                                 winreg.KEY_SET_VALUE)
        try:
            winreg.SetValueEx(key, "%s (TrueType)" % reg_name, 0, winreg.REG_SZ, tgt)
        finally:
            winreg.CloseKey(key)
    except Exception as e:
        return tgt, "写注册表失败：%s" % e
    _add_font_resource(tgt)
    return tgt, None


def _copy(a, b):
    import shutil
    if os.path.isfile(b):
        try:
            os.remove(b)
        except OSError:
            pass
    shutil.copy2(a, b)


# ---------------------------------------------------------------- 一键准备
def install(force=False, log=None):
    """一键准备 4 种公文字体（用户级、免管理员）。

    顺序：已装 → 跳过；随包 fonts/ 有 ttf → 安装；本机有系统等价字体 → 记为"等价可用"；
    都没有 → 失败并提示手动选择字体文件。

    返回 dict：{"installed":[], "skipped":[], "equivalent":[(名, 等价名)], "failed":[(名, 原因)]}
    """
    def note(m):
        if log:
            try:
                log(m)
            except Exception:
                pass

    src = _bundled_fonts_dir()
    fams = installed_families(refresh=True)
    res = {"installed": [], "skipped": [], "equivalent": [], "failed": []}
    for disp, _stem, fnames in COMMON_FONTS:
        if (not force) and _family_installed(disp, fams):
            res["skipped"].append(disp)
            note("  · %s：已安装，跳过" % disp)
            continue
        srcf = None
        if os.path.isdir(src):
            for fn in fnames:
                cand = os.path.join(src, fn)
                if os.path.isfile(cand):
                    srcf = cand
                    break
        if srcf is not None:
            tgt, err = _register_user_font(srcf, disp)
            if err:
                res["failed"].append((disp, err))
                note("  · %s：安装失败（%s）" % (disp, err))
            else:
                res["installed"].append(disp)
                note("  · %s：已安装到 %s" % (disp, tgt))
            continue
        eq = resolve(disp, families=fams)
        if eq and eq != disp:
            res["equivalent"].append((disp, eq))
            note("  · %s：随包无字体文件，本机等价字体「%s」可用（排版自动改写，无需安装）" % (disp, eq))
            continue
        if eq and _family_installed(disp, fams):
            # force 重装时别名命中已装字体：视为已安装跳过，不误报失败
            res["skipped"].append(disp)
            note("  · %s：已安装（别名命中），跳过" % disp)
            continue
        res["failed"].append((disp, "随包 fonts/ 无该字体文件，且本机无等价字体"))
        note("  · %s：装不了 —— 请点「选择字体文件安装…」手动指定 ttf/ttc" % disp)
    if res["installed"]:
        _broadcast_font_change()
        _cache["families"] = None
    note("  > 字体准备结果：已装 %d；跳过 %d；等价可用 %d；需手动 %d" % (
        len(res["installed"]), len(res["skipped"]), len(res["equivalent"]), len(res["failed"])))
    return res


def install_files(paths, log=None):
    """手动安装用户选定的字体文件（.ttf/.ttc/.otf）。返回 [(文件名, 族名, 错误或 None)]。"""
    def note(m):
        if log:
            try:
                log(m)
            except Exception:
                pass

    out = []
    ok_any = False
    for p in paths or []:
        if not os.path.isfile(p):
            out.append((os.path.basename(p), "", "文件不存在"))
            continue
        stem, ext = os.path.splitext(os.path.basename(p))
        if ext not in _FONT_EXT:
            out.append((os.path.basename(p), "", "不是字体文件（需 .ttf/.ttc/.otf）"))
            continue
        fam = stem.strip()
        # 文件名与展示名一致时按展示名注册，避免"仿宋_GB2312.ttf"注册成别的名字
        for disp, _stem2, _fn in COMMON_FONTS:
            if fam.lower() == disp.lower():
                fam = disp
                break
        tgt, err = _register_user_font(p, fam)
        if err:
            out.append((os.path.basename(p), fam, err))
            note("  · %s：失败（%s）" % (os.path.basename(p), err))
        else:
            ok_any = True
            out.append((os.path.basename(p), fam, None))
            note("  · %s：已安装为「%s」→ %s" % (os.path.basename(p), fam, tgt))
    if ok_any:
        _broadcast_font_change()
        _cache["families"] = None
    return out
