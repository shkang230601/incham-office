# -*- coding: utf-8 -*-
"""인천상의 오피스 (시험판 3)"""
import os
import re
import sys
import json
import traceback
import datetime

APP = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(APP, "vendor"))   # 함께 넣은 부품 (엑셀 읽기·쓰기: openpyxl)
PY = os.path.dirname(sys.executable)
LOG = os.path.join(APP, "log.txt")


def log(msg):
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write("[{}] {}\n".format(datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


def fatal(msg):
    log("FATAL " + msg)
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, msg + "\n\n자세한 내용: " + LOG, "인천상의 오피스", 0x10)
    except Exception:
        pass
    sys.exit(1)


_lib = os.path.join(PY, "Library", "lib")
os.environ.setdefault("TCL_LIBRARY", os.path.join(_lib, "tcl8.6"))
os.environ.setdefault("TK_LIBRARY", os.path.join(_lib, "tk8.6"))
_DLL = []
for d in (os.path.join(PY, "Library", "bin"), PY):
    if os.path.isdir(d):
        try:
            _DLL.append(os.add_dll_directory(d))
        except Exception:
            pass
        os.environ["PATH"] = d + os.pathsep + os.environ.get("PATH", "")
sys.path.insert(0, APP)

try:
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog
except Exception:
    fatal("화면 구성 요소를 불러오지 못했습니다.\n" + traceback.format_exc())

try:
    import ui                    # 둥근 화면 부품 (없으면 예전 모양)
except Exception:
    ui = None
UI_OK = bool(ui and ui.OK)

try:
    import hwpctl
    import logic
    import styles
    hwpctl.TRACE = log
except Exception:
    fatal("한글 연결 구성 요소를 불러오지 못했습니다.\n" + traceback.format_exc())

try:
    import updater
    VERSION = updater.current_version()
except Exception:
    updater = None
    VERSION = "?"
TITLE = "인천상의 오피스 " + VERSION
# 색: 인천상의 남색을 포인트로, 바탕·테두리·보조 글자색은 대한상의 소플(sople.me) 계열
NAVY = "#2b2a7a"        # 포인트 (고른 탭, 주요 버튼, 제목)
NAVY_HOVER = "#3d3c99"
BG = "#ffffff"          # 카드 바탕
SHELL = "#f1f5fb"       # 창 바깥 바탕
LINE = "#dfe6f1"        # 얇은 테두리
HOVER = "#e3eaf6"       # 마우스 올렸을 때
BTN_BG = "#f7f9fc"      # 버튼 바탕 (흰 카드 위에서 칸이 보이게)
BTN_LINE = "#c3cfe2"    # 버튼 테두리 (칸 구분선)
TEXT = "#222222"
MUTED = "#8694b6"       # 보조 글자
OK_GREEN = "#1e9e6a"

# 화면 테마 — [설정]에서 고름 (다시 켜면 적용). 키: 이름 → 색 묶음
THEMES = {      # 기본 + Color Hunt 인기 팔레트에서 고른 색 (계열이 겹치지 않게)
    "남색": dict(NAVY="#2b2a7a", NAVY_HOVER="#3d3c99", BG="#ffffff", SHELL="#f1f5fb", LINE="#dfe6f1",
                HOVER="#e3eaf6", BTN_BG="#f7f9fc", BTN_LINE="#c3cfe2", TEXT="#222222", MUTED="#8694b6",
                HDR_TOP="#f5f7fe", HDR_BOT="#e2e7fa", TILE="#d6dcf3"),
    "하늘": dict(NAVY="#1b365d", NAVY_HOVER="#005a9c", BG="#ffffff", SHELL="#eef6fa", LINE="#d3e9f1",
                HOVER="#dff1f7", BTN_BG="#f7fbfd", BTN_LINE="#b5d9e6", TEXT="#1b2533", MUTED="#6f8ea3",
                HDR_TOP="#f4fafd", HDR_BOT="#dcf0f7", TILE="#c4e3ee"),
    "청록": dict(NAVY="#167d8d", NAVY_HOVER="#1f95a8", BG="#ffffff", SHELL="#f0f5f5", LINE="#d9e9ea",
                HOVER="#e3f3f4", BTN_BG="#f8fbfb", BTN_LINE="#b9e4e8", TEXT="#071b2b", MUTED="#6d8a90",
                HDR_TOP="#f5fafa", HDR_BOT="#ddeff1", TILE="#c9e6e9"),
    "숲": dict(NAVY="#1e3b2f", NAVY_HOVER="#2f5646", BG="#fffdf9", SHELL="#f5f0e6", LINE="#e6dccb",
              HOVER="#efe6d6", BTN_BG="#fbf8f2", BTN_LINE="#d9cbb0", TEXT="#1e2a24", MUTED="#7f8c6a",
              HDR_TOP="#fbf8f1", HDR_BOT="#ece3d2", TILE="#e0d3bb"),
    "올리브": dict(NAVY="#587529", NAVY_HOVER="#71951e", BG="#ffffff", SHELL="#fbf8e8", LINE="#ece3b4",
                 HOVER="#f6eec6", BTN_BG="#fdfcf3", BTN_LINE="#e2d48a", TEXT="#2a2f1c", MUTED="#8f8a5a",
                 HDR_TOP="#fefcf0", HDR_BOT="#f5ecc0", TILE="#eee0a0"),
    "오렌지": dict(NAVY="#e0531c", NAVY_HOVER="#ff6a2b", BG="#ffffff", SHELL="#f5f1ea", LINE="#e7dfd3",
                 HOVER="#fbe6da", BTN_BG="#fbf9f6", BTN_LINE="#d9cfc0", TEXT="#303841", MUTED="#76abae",
                 HDR_TOP="#fbf8f3", HDR_BOT="#efe8dd", TILE="#e4d9c9"),
    "코랄": dict(NAVY="#194350", NAVY_HOVER="#2a6274", BG="#ffffff", SHELL="#fff4f1", LINE="#fbd9d0",
                HOVER="#ffe4dc", BTN_BG="#fffaf8", BTN_LINE="#ffc2b4", TEXT="#16313a", MUTED="#e07a6e",
                HDR_TOP="#fff8f5", HDR_BOT="#ffe1d8", TILE="#ffcfc2"),
    "로즈": dict(NAVY="#b0506d", NAVY_HOVER="#cb7087", BG="#ffffff", SHELL="#fff4ec", LINE="#f6d9de",
                HOVER="#fde6ea", BTN_BG="#fffaf6", BTN_LINE="#edbeca", TEXT="#3a2530", MUTED="#c08a98",
                HDR_TOP="#fff9f3", HDR_BOT="#fde3e7", TILE="#f6cfd8"),
    "와인": dict(NAVY="#8e1523", NAVY_HOVER="#ae2b34", BG="#ffffff", SHELL="#fbf3f1", LINE="#f1d9d6",
                HOVER="#f9e3e0", BTN_BG="#fdf9f8", BTN_LINE="#e7b9b3", TEXT="#2e1a1c", MUTED="#c07a62",
                HDR_TOP="#fdf7f6", HDR_BOT="#f6dedb", TILE="#f0cbc6"),
    "보라": dict(NAVY="#52366f", NAVY_HOVER="#86396e", BG="#ffffff", SHELL="#f6f2f8", LINE="#e4dbea",
                HOVER="#eee5f4", BTN_BG="#fbf9fc", BTN_LINE="#d2c2de", TEXT="#25203a", MUTED="#9a7fae",
                HDR_TOP="#faf7fc", HDR_BOT="#ebe1f1", TILE="#dfd0ea"),
    "먹색": dict(NAVY="#2b2f36", NAVY_HOVER="#454b55", BG="#ffffff", SHELL="#f2f3f5", LINE="#e1e3e7",
                HOVER="#e8eaee", BTN_BG="#f8f9fa", BTN_LINE="#cdd1d7", TEXT="#1e2126", MUTED="#8a9099",
                HDR_TOP="#f7f8f9", HDR_BOT="#e6e8eb", TILE="#d9dce1"),
    "크리스마스": dict(NAVY="#8b181d", NAVY_HOVER="#a3262b", BG="#fffdf9", SHELL="#f4efe6", LINE="#eadcc8",
                  HOVER="#f6e6dc", BTN_BG="#fffaf4", BTN_LINE="#e6be9a", TEXT="#22301f", MUTED="#7a8a6e",
                  HDR_TOP="#fbf5ec", HDR_BOT="#f1e3d1", TILE="#e6be9a", TITLE="#325632", XMAS=True),
}
THEME_NAMES = {"크리스마스": "크리스마스", "남색": "기본 (흰색·남색)", "하늘": "하늘", "청록": "청록", "숲": "숲", "올리브": "올리브",
               "오렌지": "오렌지", "코랄": "코랄", "로즈": "로즈", "와인": "와인", "보라": "보라", "먹색": "먹색"}
UI_BIG = 0          # 글자 크기: 0 보통, 1 크게
HEAD_FG = NAVY      # 묶음 제목 색
XMAS = False        # 크리스마스 테마 (위쪽 장식 띠)
S = 1.0             # 화면 배율 (125% → 1.25). 켤 때 정함 — 그만큼 크게 그려서 또렷하게


def px(n):
    """화면 배율에 맞춘 화소 수"""
    return int(round(n * S))


def set_dpi_aware():
    """윈도우가 프로그램 그림을 늘리지 않게(흐려지지 않게) — 대신 배율만큼 직접 크게 그림. 돌려줌: 배율"""
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)      # 시스템 배율 기준
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
        try:
            return max(1.0, ctypes.windll.user32.GetDpiForSystem() / 96.0)
        except Exception:
            dc = ctypes.windll.user32.GetDC(0)
            v = ctypes.windll.gdi32.GetDeviceCaps(dc, 88) / 96.0     # 88 = LOGPIXELSX
            ctypes.windll.user32.ReleaseDC(0, dc)
            return max(1.0, v)
    except Exception:
        return 1.0


def _darker(col, k):
    c = [int(col[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(max(0, int(v * (1 - k))) for v in c)


def apply_theme(name):
    """THEMES 색을 화면 색으로 (창을 만들기 전에 부름). 구분선(카드·버튼 테두리)은 조금 진하게."""
    th = THEMES.get(name) or THEMES["남색"]
    g = globals()
    for k, v in th.items():
        if k not in ("HDR_TOP", "HDR_BOT", "TILE", "TITLE", "XMAS"):
            g[k] = v
    g["HEAD_FG"] = th.get("TITLE", th["NAVY"])        # 묶음 제목 색 (크리스마스는 초록)
    g["XMAS"] = bool(th.get("XMAS"))
    g["LINE"] = _darker(th["LINE"], 0.10)
    g["BTN_LINE"] = _darker(th["BTN_LINE"], 0.28)          # 버튼 윤곽선이 흐려 보이지 않게
    return th
FONT = ("맑은 고딕", 9)

# 화면 글꼴: 프리텐다드 (load_ui_fonts 가 FONT·FONT_S·FONT_B·FONT_T 를 바꿔 줌)
UI_FAMILY = {"r": "맑은 고딕", "s": "맑은 고딕", "b": "맑은 고딕"}


def load_ui_fonts(root):
    """화면 글꼴: 프리텐다드(OFL) — 설치하지 않고 이 프로그램 안에서만 불러 씀.
    assets\\uifonts 의 정식 프리텐다드 → 없으면 예전 InchamSans(줄인 프리텐다드) → 없으면 맑은 고딕."""
    global FONT, FONT_S, FONT_B, FONT_T
    try:
        import ctypes
        import tkinter.font as tkfont
        for sub, files in (("uifonts", ("Pretendard-Regular.otf", "Pretendard-Medium.otf", "Pretendard-SemiBold.otf",
                                         "Pretendard-Bold.otf")),
                           ("fonts", ("InchamSans-Regular.ttf", "InchamSans-SemiBold.ttf", "InchamSans-Bold.ttf"))):
            for f in files:
                p = os.path.join(APP, "assets", sub, f)
                if os.path.exists(p):
                    ctypes.windll.gdi32.AddFontResourceExW(p, 0x10, 0)     # 0x10 = 이 프로그램에서만
        fams = set(tkfont.families(root))
        for fam in ("Pretendard", "InchamSans"):
            if fam in fams:
                semi = fam + " SemiBold"
                UI_FAMILY.update({"r": fam, "b": fam, "s": semi if semi in fams else fam})
                break
    except Exception:
        pass
    fam = UI_FAMILY["r"]
    try:   # 기본 글자는 한 단계 굵게(Medium) — 보통(Regular)은 화면에서 희미해 보임
        med = fam + " Medium" if (fam + " Medium") in fams else fam
    except Exception:
        med = fam
    d = UI_BIG
    FONT, FONT_S, FONT_B, FONT_T = (med, 9 + d), (med, 8 + d), (fam, 9 + d, "bold"), (fam, 10 + d, "bold")


def uf(size, w="r", underline=False):
    """업데이트·안내 창 글꼴. w: r 보통 · s 중간 굵기 · b 굵게"""
    f = [UI_FAMILY[w], size]
    if w == "b":
        f.append("bold")
    if underline:
        f.append("underline")
    return tuple(f)
FONT_S = ("맑은 고딕", 8)
FONT_B = ("맑은 고딕", 9, "bold")
FONT_T = ("맑은 고딕", 10, "bold")
FORMS = os.path.join(APP, "forms")
DOCFONTS = os.path.join(APP, "assets", "docfonts")   # 문서용 글꼴 (나눔바른고딕·나눔스퀘어·조선일보명조) — [글꼴 설치] 버튼


def install_doc_fonts():
    """assets\\docfonts 의 글꼴 중 이 PC에 없는 것만 이 사용자 계정에 설치 (관리자 권한 필요 없음).
    돌려줌: (새로 설치한 파일들, 이미 있던 파일들)"""
    import shutil
    import winreg
    import ctypes
    win = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    user = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")
    reg = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"
    have = set()
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            k = winreg.OpenKey(root, reg)
        except OSError:
            continue
        i = 0
        while True:
            try:
                _, data, _ = winreg.EnumValue(k, i)
            except OSError:
                break
            i += 1
            have.add(os.path.basename(str(data)).lower())
    for d in (win, user):
        try:
            have.update(f.lower() for f in os.listdir(d))
        except OSError:
            pass
    files = sorted(f for f in os.listdir(DOCFONTS) if f.lower().endswith((".ttf", ".otf"))) if os.path.isdir(DOCFONTS) else []
    if not files:
        raise RuntimeError("프로그램 안에 글꼴 파일이 없습니다.")
    new, old = [], []
    for f in files:
        if f.lower() in have:
            old.append(f)
            continue
        os.makedirs(user, exist_ok=True)
        dst = os.path.join(user, f)
        shutil.copy2(os.path.join(DOCFONTS, f), dst)
        k = winreg.CreateKey(winreg.HKEY_CURRENT_USER, reg)
        kind = "OpenType" if f.lower().endswith(".otf") else "TrueType"
        winreg.SetValueEx(k, "{} ({})".format(os.path.splitext(f)[0], kind), 0, winreg.REG_SZ, dst)
        try:
            ctypes.windll.gdi32.AddFontResourceW(dst)
        except Exception:
            pass
        new.append(f)
    if new:
        try:  # 열려 있는 프로그램들에 글꼴이 바뀌었다고 알림
            ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001D, 0, 0, 0x0002, 1000, None)
        except Exception:
            pass
    return new, old

PRIMARY_BG = "#e8edf8"  # 예전 '주요 버튼' 표시 색 → 남색 버튼으로 그림


class _Button(tk.Button):
    """평평한 버튼: 얇은 테두리, 마우스를 올리면 연한 파랑. bg=PRIMARY_BG면 남색 주요 버튼."""
    def __init__(self, master=None, **kw):
        primary = kw.get("bg") == PRIMARY_BG
        kw.pop("relief", None)
        base = kw.get("bg", "white")
        base = NAVY if primary else (BTN_BG if base in ("white", "#ffffff") else base)
        kw.update(relief="flat", bd=0, highlightthickness=1, highlightbackground=NAVY if primary else BTN_LINE,
                  highlightcolor=NAVY, bg=base, cursor="hand2")
        kw.setdefault("fg", TEXT)
        if primary:
            kw["fg"] = "white"
        kw.setdefault("activebackground", NAVY_HOVER if primary else HOVER)
        kw.setdefault("activeforeground", "white" if primary else NAVY)
        kw.setdefault("pady", 2)
        super().__init__(master, **kw)
        hov = NAVY_HOVER if primary else HOVER
        self.bind("<Enter>", lambda e: self.config(bg=hov), add="+")
        self.bind("<Leave>", lambda e: self.config(bg=base), add="+")


class _Entry(tk.Entry):
    def __init__(self, master=None, **kw):
        kw.pop("relief", None)
        kw.pop("bd", None)
        kw.update(relief="flat", bd=0, highlightthickness=1, highlightbackground=LINE, highlightcolor=NAVY,
                  bg="white", fg=TEXT, insertwidth=1)
        super().__init__(master, **kw)


class _LabelFrame(tk.LabelFrame):
    """묶음 상자 → 흰 카드 (얇은 테두리, 남색 제목)."""
    def __init__(self, master=None, **kw):
        kw.update(relief="flat", bd=0, highlightthickness=1, highlightbackground=LINE, highlightcolor=LINE)
        kw.setdefault("fg", NAVY)
        kw["padx"] = max(kw.get("padx", 0), 5)
        kw["pady"] = max(kw.get("pady", 0), 2)
        super().__init__(master, **kw)


class _Checkbutton(tk.Checkbutton):
    def __init__(self, master=None, **kw):
        kw.setdefault("activebackground", kw.get("bg", BG))
        kw.setdefault("fg", TEXT)
        kw.update(highlightthickness=0, bd=0, selectcolor="white", cursor="hand2")
        super().__init__(master, **kw)


tk.Button, tk.Entry, tk.LabelFrame, tk.Checkbutton = _Button, _Entry, _LabelFrame, _Checkbutton


def greeting(me=None):
    now = datetime.datetime.now()
    hr = now.hour
    hi = "좋은 아침이에요" if hr < 12 else ("좋은 오후예요" if hr < 18 else "좋은 저녁이에요")
    if now.month == 12 and now.day in (24, 25):
        hi = "메리 크리스마스"
    me = me or {}
    who = " ".join(x for x in (me.get("name", ""), me.get("title", "")) if x)
    return "{}, {}님".format(hi, who) if who else hi + "."

SPECIAL = list("ⅠⅡⅢⅣⅤⅥⅦⅧ①②③④⑤⑥⑦⑧❶❷❸❹❺❻❼❽") + \
    [chr(c) for c in range(0xF02B1, 0xF02B9)] + \
    list("←→↑↓") + ["", "", "", ""] + list("⇒⇨➪➜▶▸☞▷○") + [""] + \
    list("∘∙·․･□") + [""] + list("▣☑▪∎△㎡℃✓☎★…※'×∼▲▼")
WRAPS = [("《", "》"), ("“", "”"), ("‘", "’"), ("【", "】"), ("「", "」"), ("『", "』"), ("〈", "〉"), ("［", "］")]
SHADES = [((255, 255, 255), (0, 0, 0), "흰색"), ((242, 242, 242), (0, 0, 0), "연회색"),
          ((255, 255, 229), (0, 0, 0), "연노랑"), ((255, 245, 211), (0, 0, 0), "연주황"),
          ((255, 231, 216), (0, 0, 0), "살구"), ((249, 237, 237), (0, 0, 0), "연분홍"),
          ((236, 248, 212), (0, 0, 0), "연두"), ((205, 242, 228), (0, 0, 0), "연녹"),
          ((231, 244, 246), (0, 0, 0), "연하늘"), ((32, 58, 123), (255, 255, 255), "진남색"),
          ((48, 87, 185), (255, 255, 255), "파랑"), ((223, 230, 247), (0, 0, 0), "연파랑"),
          ((230, 238, 247), (0, 0, 0), "인천상의")]

MARKDOWN_HELP = """마크다운 → 한글 사용법

ChatGPT·Claude가 쓴 글을 한글에 붙여 넣고, 그 글을 선택한 뒤 [마크다운→한글]을 누르면
아래처럼 개조식 기호와 보고서 서식으로 바뀝니다.

  # 제목, ## 제목      →  □ (HY헤드라인M 16pt 굵게)
  - 항목, 1. 항목      →  ○ (휴먼명조 15pt)
    - 들여 쓴 항목     →  -
      - 더 들여 쓴 항목 →  ·
  > 인용               →  ※ (중고딕 12pt)
  **굵게**             →  굵게 표시 기호만 지움
  그 밖의 줄           →  본문 (휴먼명조 15pt)
"""


def make_shortcut(lnk=None):
    root_dir = os.path.dirname(APP)
    lnk = lnk or os.path.join(root_dir, "인천상의 오피스.lnk")
    target = os.path.join(PY, "pythonw.exe")
    icon = os.path.join(APP, "assets", "icon_kcci.ico")  # 아이콘을 바꾸면 파일 이름도 바꿔야 윈도우가 새 그림을 씀
    if not os.path.exists(icon):
        icon = os.path.join(APP, "assets", "icon.ico")
    try:
        import win32com.client
        sh = win32com.client.Dispatch("WScript.Shell")
        s = sh.CreateShortcut(lnk)  # 있으면 그 바로가기를 읽음
        same_target = os.path.normcase(s.TargetPath or "") == os.path.normcase(target)
        same_icon = os.path.normcase((s.IconLocation or "").split(",")[0]) == os.path.normcase(icon)
        if os.path.exists(lnk) and same_target and same_icon:
            return  # 지금 위치·아이콘이 맞으면 그대로
        # 없거나, 폴더를 옮겼거나, 아이콘이 바뀌었으면 새로 씀
        s.TargetPath = target
        s.Arguments = '"{}"'.format(os.path.join(APP, "main.py"))
        s.WorkingDirectory = root_dir
        s.IconLocation = icon + ",0"
        s.Description = "인천상의 오피스"
        s.Save()
    except Exception:
        log("바로가기 생성 실패\n" + traceback.format_exc())



class XmasBand(tk.Canvas):
    """크리스마스 장식 띠 (색종이 그림체): 진녹색 바탕 · 왼쪽 트리 · 오른쪽 눈사람 · 위쪽 전구 줄(엇갈려 반짝임)
    · 가운데 아이보리 'Merry Christmas' · 천천히 내리는 눈."""
    BG = "#174a32"
    COLORS = ("red", "gold", "teal")

    def __init__(self, master, snow=True):
        super().__init__(master, height=px(60), bg=self.BG, highlightthickness=0, bd=0)
        self._img = {}
        suf = "@2" if S >= 1.4 else ""
        names = ["tree2", "snowman2"] + ["bulb_%s_%s" % (c, st) for c in self.COLORS for st in ("on", "off")]
        for n in names:
            p = os.path.join(APP, "assets", "xmas", n + suf + ".png")
            if os.path.exists(p):
                self._img[n] = tk.PhotoImage(file=p)
        self._snow_on = snow
        self._flakes, self._bulbs = [], []
        self._job = self._bjob = None
        self.bind("<Configure>", lambda e: self._draw())

    def _draw(self):
        import random
        w, h = self.winfo_width(), self.winfo_height()
        if w < 120:
            return
        self.delete("all")
        # 눈 (그림 뒤)
        self._flakes = []
        for _ in range(28):
            rr = random.choice((1, 1.2, 1.6, 2.2)) * S
            x, y = random.uniform(0, w), random.uniform(0, h)
            it = self.create_oval(x - rr, y - rr, x + rr, y + rr, fill="#fbf5e6", outline="",
                                  state="normal" if self._snow_on else "hidden")
            self._flakes.append([it, random.uniform(0.25, 0.7) * S, random.uniform(0, 6.28)])
        # 글씨
        self.create_text(w // 2, int(h * 0.66), text="Merry Christmas", fill="#fbf5e6",
                         font=(UI_FAMILY["b"], 15, "bold"))
        # 전구 줄: 트리 오른쪽부터 눈사람 왼쪽까지 살짝 늘어진 줄
        x0, x1 = px(70), w - px(70)
        import math
        n = max(4, int((x1 - x0) // px(30)))
        swags = max(2, round((x1 - x0) / px(140)))       # 줄이 크게 몇 번 늘어짐
        pts = []
        for i in range(n * 4 + 1):
            t = i / (n * 4)
            x = x0 + (x1 - x0) * t
            pts += [x, px(2) + abs(math.sin(math.pi * t * swags)) * px(7)]
        self.create_line(*pts, fill="#efe6d2", width=max(1, px(1)), smooth=True)
        self._bulbs = []
        for i in range(n):
            t = (i + 0.5) / n
            k = int(round(t * n * 4))
            bx, by = pts[2 * k], pts[2 * k + 1]
            c = self.COLORS[i % 3]
            on = self._img.get("bulb_%s_on" % c)
            if on is None:
                continue
            it = self.create_image(bx, by - px(1), image=on, anchor="n")
            self._bulbs.append([it, c, True])
        # 트리·눈사람 (아래쪽에 붙임)
        if "tree2" in self._img:
            self.create_image(px(34), h + px(2), image=self._img["tree2"], anchor="s")
        if "snowman2" in self._img:
            self.create_image(w - px(36), h + px(4), image=self._img["snowman2"], anchor="s")
        self._start()

    def _start(self):
        if self._bjob is None:
            self._bjob = self.after(450, self._tick_blink)
        if self._snow_on and self._job is None:
            self._job = self.after(60, self._tick_snow)

    def _tick_blink(self):
        import random
        for b in self._bulbs:                          # 전구마다 조금씩 엇갈려 반짝임
            if random.random() < 0.3:
                b[2] = not b[2]
                img = self._img.get("bulb_%s_%s" % (b[1], "on" if b[2] else "off"))
                if img is not None:
                    self.itemconfig(b[0], image=img)
        self._bjob = self.after(450, self._tick_blink)

    def _tick_snow(self):
        import math
        w, h = self.winfo_width(), self.winfo_height()
        for f in self._flakes:
            it, sp, ph = f
            f[2] = ph + 0.07
            self.move(it, math.sin(f[2]) * 0.35 * S, sp)
            x0, y0, x1, y1 = self.coords(it)
            if y0 > h:
                self.move(it, 0, -(h + (y1 - y0) + 2))
            if x0 > w:
                self.move(it, -w, 0)
            elif x1 < 0:
                self.move(it, w, 0)
        self._job = self.after(60, self._tick_snow)

    def set_snow(self, on):
        self._snow_on = on
        for f in self._flakes:
            self.itemconfig(f[0], state="normal" if on else "hidden")
        if on:
            self._start()
        elif self._job:
            self.after_cancel(self._job)
            self._job = None


class RoundButton(ui.CTkCanvas if UI_OK else tk.Canvas):
    """모서리가 둥근 넓은 버튼. config(text=, bg=, cursor=) 로 상태(받는 중·완료·다시 시도)를 바꿈."""

    def __init__(self, parent, text, cmd, bg=None, fg="white", height=46, radius=16):
        height, radius = px(height), px(radius)
        super().__init__(parent, height=height, highlightthickness=0, bd=0, bg=parent.cget("bg"), cursor="hand2")
        self._text, self._bg, self._fg, self._r, self._cmd = text, bg or NAVY, fg, radius, cmd
        self._hover = False
        self.enabled = True
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<Button-1>", lambda e: self.enabled and self._cmd())
        self.bind("<Enter>", lambda e: self._set_hover(True))
        self.bind("<Leave>", lambda e: self._set_hover(False))

    def _set_hover(self, on):
        self._hover = on
        self._draw()

    @staticmethod
    def _lighter(col, k=0.14):
        c = [int(col[i:i + 2], 16) for i in (1, 3, 5)]
        return "#%02x%02x%02x" % tuple(int(v + (255 - v) * k) for v in c)

    def _draw(self):
        self.delete("all")
        w, h, r = self.winfo_width(), int(self.cget("height")), self._r
        if w < 4:
            return
        col = self._lighter(self._bg) if (self._hover and self.enabled) else self._bg
        if not (UI_OK and ui.round_canvas(self, w, h, r, col)):
            App._round_rect(self, 0, 0, w - 1, h - 1, r, fill=col, outline="")
        self.create_text(w // 2, h // 2, text=self._text, fill=self._fg, font=uf(11, "b"))

    def config(self, **kw):
        if "text" in kw:
            self._text = kw.pop("text")
        if "bg" in kw:
            self._bg = kw.pop("bg")
        if kw:
            super().config(**kw)
        self._draw()
    configure = config


class RoundBox(ui.CTkCanvas if UI_OK else tk.Canvas):
    """모서리가 둥근 상자. 안에 넣을 것은 .inner 프레임에."""

    def __init__(self, parent, height, fill, outline, radius=12, pad=8):
        height, radius, pad = px(height), px(radius), px(pad)
        super().__init__(parent, height=height, highlightthickness=0, bd=0, bg=parent.cget("bg"))
        self._fill, self._outline, self._r, self._pad = fill, outline, radius, pad
        self.inner = tk.Frame(self, bg=fill)
        self._win = self.create_window(pad, pad, window=self.inner, anchor="nw")
        self.bind("<Configure>", lambda e: self._draw())

    def _draw(self):
        w, h, p = self.winfo_width(), int(self.cget("height")), self._pad
        self.delete("box")
        if w < 4:
            return
        if UI_OK:
            for t in ("inner_parts", "border_parts"):
                self.delete(t)
            ui.round_canvas(self, w, h, self._r, self._fill, self._outline, 1)
            self.addtag_withtag("box", "inner_parts")
            self.addtag_withtag("box", "border_parts")
        else:
            App._round_rect(self, 1, 1, w - 2, h - 2, self._r, fill=self._fill, outline=self._outline, tags="box")
        self.tag_lower("box")
        self.itemconfig(self._win, width=w - 2 * p, height=h - 2 * p)


class App:
    def __init__(self, root):
        self.root = root
        self._imgs = []
        self.hwp = hwpctl.Hwp()
        self.store = styles.load()
        cur = self.store.get("current")
        mine = [e for e in self.store.get("myforms", []) if e.get("name") == cur]
        self.hwp.active = dict(mine[0].get("styles") or {}) if mine else {}
        root.title(TITLE)
        root.configure(bg=SHELL)
        root.option_add("*Foreground", TEXT)
        root.option_add("*Font", FONT)
        root.resizable(False, False)
        try:
            root.iconbitmap(os.path.join(APP, "assets", "icon_kcci.ico"))
        except Exception:
            pass

        self.me = styles.load_profile()
        top = tk.Frame(root, bg="white")
        top.pack(fill="x")
        try:
            self.logo = tk.PhotoImage(file=os.path.join(APP, "assets", "logo.png"))
            if S > 1.05:                          # 배율만큼 (가까운 분수로) 키움
                from fractions import Fraction
                fr = Fraction(S).limit_denominator(4)
                self.logo = self.logo.zoom(fr.numerator).subsample(fr.denominator)
            tk.Label(top, image=self.logo, bg="white").pack(side="left", padx=(8, 4), pady=5)
        except Exception:
            tk.Label(top, text="인천상공회의소", font=FONT_B, bg="white").pack(side="left", padx=(10, 8), pady=8)
        sb = self.rbtn(top, "⚙ 설정", lambda: self.dlg_settings(), font=FONT_S, fg=NAVY, radius=12) if UI_OK else \
            tk.Button(top, text="⚙ 설정", font=FONT_S, bg="white", fg=NAVY, padx=6, command=lambda: self.dlg_settings())
        sb.pack(side="right", padx=(2, 8))
        sb.bind("<Enter>", lambda e: self.tip.config(text="설정 : 내 정보·테마·글자 크기·처음 열 탭·탭과 묶음 숨기기·업데이트 알림"), add="+")
        sb.bind("<Leave>", self._tip_reset, add="+")
        self.pin = tk.BooleanVar(value=self.store.get("topmost", True))
        root.attributes("-topmost", self.pin.get())
        tk.Checkbutton(top, text="항상 위", variable=self.pin, bg="white", font=FONT_S, fg=MUTED,
                       command=lambda: self.set_topmost(self.pin.get())).pack(side="right", padx=6)
        self.hello = tk.Label(top, text=greeting(self.me), font=FONT_B, fg=TEXT, bg="white")
        self.hello.pack(side="left", padx=(4, 0))
        tk.Frame(root, bg=LINE, height=1).pack(fill="x")
        self.xmas = None
        if XMAS:
            try:
                self.xmas = XmasBand(root, snow=self.store.get("xmas_snow", True))
                self.xmas.pack(fill="x")
            except Exception:
                log("크리스마스 장식 실패\n" + traceback.format_exc())

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TNotebook", background=SHELL, borderwidth=0, bordercolor=SHELL, lightcolor=SHELL,
                        darkcolor=SHELL, tabmargins=(0, 0, 0, 0))
        # 탭: 알약 모양 칩 — 고른 탭만 남색, 나머지는 회색 글씨
        style.configure("TNotebook.Tab", font=FONT, padding=(8, 3), background=SHELL, foreground=MUTED,
                        borderwidth=0, bordercolor=SHELL, lightcolor=SHELL, focuscolor=SHELL)
        style.map("TNotebook.Tab",
                  background=[("selected", NAVY), ("active", HOVER)],
                  foreground=[("selected", "white"), ("active", NAVY)],
                  lightcolor=[("selected", NAVY)], bordercolor=[("selected", NAVY)],
                  font=[("selected", FONT_B)], expand=[("selected", (0, 0, 0, 0))])
        style.configure("TCombobox", fieldbackground="white", background="white", bordercolor=LINE,
                        lightcolor="white", darkcolor="white", arrowcolor=NAVY, foreground=TEXT, padding=2)
        style.map("TCombobox", fieldbackground=[("readonly", "white")], bordercolor=[("focus", NAVY)],
                  selectbackground=[("readonly", "white")], selectforeground=[("readonly", TEXT)])
        style.configure("Treeview", background="white", fieldbackground="white", bordercolor=LINE, rowheight=22)
        style.configure("Treeview.Heading", background=SHELL, foreground=NAVY, font=FONT_B, bordercolor=LINE,
                        lightcolor=SHELL, darkcolor=SHELL)
        style.configure("Vertical.TScrollbar", background=SHELL, troughcolor="white", bordercolor=LINE,
                        lightcolor=SHELL, darkcolor=SHELL, arrowcolor=MUTED)
        self._pills = {}
        if UI_OK:            # 탭 머리는 둥근 알약 버튼으로 따로 그리고, 탭 묶음의 원래 머리는 숨김
            style.configure("Main.TNotebook", background=SHELL, borderwidth=0, bordercolor=SHELL, lightcolor=SHELL,
                            darkcolor=SHELL, tabmargins=(0, 0, 0, 0))
            style.layout("Main.TNotebook.Tab", [])
            self.tabbar = tk.Frame(root, bg=SHELL)
            self.tabbar.pack(fill="x", padx=8, pady=(8, 0))
            self.nb = ttk.Notebook(root, style="Main.TNotebook")
        else:
            self.nb = ttk.Notebook(root)
        self.nb.pack(fill="both", padx=8, pady=(6, 0))
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.root.after_idle(self.on_tab), add="+")

        self.tab_frames, self.group_reg, self._cur_tab, self.btn_reg = {}, {}, None, {}
        self.tab_inner = {}
        self.group_spec, self._menu_gkey = {}, None
        root.bind_all("<MouseWheel>", self._wheel, add="+")
        root.bind("<Configure>", self._on_root_move, add="+")
        self.build_tabs()
        self.apply_view()

        bottom = tk.Frame(root, bg=SHELL)
        bottom.pack(fill="x", padx=8, pady=(6, 2))
        self.rbtn(bottom, "한글 다시 연결", self.reconnect, font=FONT_S).pack(side="left")
        self.status = tk.Label(bottom, text="", font=FONT_S, bg=SHELL, fg=MUTED, anchor="w")
        self.status.pack(side="left", padx=8)
        self.tip = tk.Label(root, text="버튼에 마우스를 올리면 설명이 나옵니다", font=FONT_S, bg=SHELL, fg=MUTED,
                            anchor="w", wraplength=px(400), justify="left")
        self.tip.pack(fill="x", padx=8, pady=(0, 6))
        if not self.store.get("show_tips", True):
            self.tip.pack_forget()
        hwpctl.DOCS_DIR = self.store.get("doc_dir") or None
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(300, self.startup)

    # ---------------- 공통 ----------------
    def cur_tab_name(self):
        try:
            cur = str(self.nb.select())
            return next((n for n, f in self.tab_frames.items() if str(f) == cur), None)
        except Exception:
            return None

    def fit_tab(self, move=True):
        """탭 높이를 지금 보이는 탭에 맞춤. 창이 있는 모니터(작업 표시줄 제외)보다 길면
        화면 끝까지만 늘리고 탭 안을 스크롤(마우스 휠)로 봄. move=True 면 아래가 잘릴 때 창을 위로 올림."""
        name = self.cur_tab_name()
        if not name or name not in self.tab_inner:
            return
        inner, cv, sb = self.tab_inner[name]
        try:
            root = self.root
            root.update_idletasks()
            H, W = inner.winfo_reqheight(), inner.winfo_reqwidth()
            cv.configure(width=W)
            L, T, R, B = self.work_area()
            title_h = max(0, root.winfo_rooty() - root.winfo_y())
            chrome = root.winfo_reqheight() - self.nb.winfo_reqheight() + 4     # 탭 말고 위·아래 부분
            room = (B - T) - title_h - chrome - 10              # 창을 맨 위로 올렸을 때 탭에 쓸 수 있는 높이
            if not move:                                          # 창을 옮기지 않을 때는 지금 자리 기준
                room = B - root.winfo_rooty() - chrome - 10
            room = max(px(180), room)
            h = min(H, room)
            if H > room:
                if not sb.winfo_ismapped():
                    sb.pack(side="right", fill="y", before=cv)
            else:
                if sb.winfo_ismapped():
                    sb.pack_forget()
                cv.yview_moveto(0)
            cv.configure(height=h)
            self.nb.configure(height=h)
            if move:
                root.update_idletasks()
                x, y = root.winfo_x(), root.winfo_y()
                ww, wh = root.winfo_width(), root.winfo_reqheight() + title_h + 8
                ny = min(y, B - wh) if y + wh > B else y
                ny = max(T, ny)
                nx = max(L, min(x, R - ww)) if ww < (R - L) else L
                if (nx, ny) != (x, y) and root.winfo_ismapped():
                    root.geometry("+{}+{}".format(nx, ny))
        except Exception:
            log("탭 높이 맞추기 실패\n" + traceback.format_exc())

    def _wheel(self, e):
        """마우스 휠: 지금 탭 안이면 탭을 스크롤 (스크롤이 생긴 탭만)."""
        name = self.cur_tab_name()
        if not name or name not in self.tab_inner:
            return
        inner, cv, sb = self.tab_inner[name]
        if not sb.winfo_ismapped():
            return
        try:
            w = str(e.widget)
        except Exception:
            return
        if w == str(cv) or w.startswith(str(cv) + "."):
            cv.yview_scroll(-1 if e.delta > 0 else 1, "units")

    def _on_root_move(self, e):
        if e.widget is not self.root:
            return
        pos = (self.root.winfo_x(), self.root.winfo_y())
        if pos == getattr(self, "_last_pos", None):
            return
        self._last_pos = pos
        if getattr(self, "_move_job", None):
            self.root.after_cancel(self._move_job)
        self._move_job = self.root.after(500, lambda: self.fit_tab(move=False))   # 다른 모니터로 옮기면 높이만 다시

    def tab(self, name):
        """탭 하나 = (탭 묶음 쪽 틀) 안에 스크롤되는 캔버스 + 안쪽 틀. 버튼은 안쪽 틀(돌려주는 것)에."""
        f = tk.Frame(self.nb, bg=SHELL, padx=0, pady=0)
        self.nb.add(f, text=name)
        cv = tk.Canvas(f, bg=SHELL, highlightthickness=0, bd=0, yscrollincrement=24)
        sb = ttk.Scrollbar(f, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        inner = tk.Frame(cv, bg=SHELL, padx=0, pady=4)
        win = cv.create_window(0, 0, window=inner, anchor="nw")
        cv.pack(side="left", fill="both", expand=True)
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=(0, 0, e.width, e.height)))
        cv.bind("<Configure>", lambda e: cv.itemconfig(win, width=e.width))
        self.tab_frames[name] = f
        self.tab_inner[name] = (inner, cv, sb)
        return inner

    @staticmethod
    def group_name(key):
        """묶음 제목 → 설정에 보일 짧은 이름 (괄호 설명은 뺌)"""
        return re.sub(r"\s*\([^()]*\)\s*$", "", key).strip()

    def place_box(self, box, title, **pack):
        """묶음 상자를 탭에 놓음 — [설정]에서 숨긴 묶음이면 놓지 않음."""
        key = title.split(" · ")[0].strip()
        if self._cur_tab and self._cur_tab != self.FAV:
            reg = self.group_reg.setdefault(self._cur_tab, [])
            if key not in reg:
                reg.append(key)
        if key in self.store.get("hidden_groups", {}).get(self._cur_tab or "", []):
            return
        box.pack(**pack)

    def apply_view(self):
        """[설정]의 숨긴 탭·처음 열 탭을 적용"""
        hidden = set(self.store.get("hidden_tabs", []))
        names = list(self.tab_frames)
        shown = [n for n in names if n not in hidden] or names
        for n in names:
            if n not in shown:
                self.nb.hide(self.tab_frames[n])
        start = self.store.get("start_tab") or self.TAB_NAMES[0]
        if start not in shown:
            start = shown[0]
        if UI_OK:
            for n in shown:
                b = ui.RBtn(self.tabbar, text="★" if n == self.FAV else n,
                            command=lambda n=n: self.nb.select(self.tab_frames[n]), font=FONT_B,
                            bg=SHELL, fg=MUTED, line=SHELL, hover=HOVER, radius=14, border=0, pad=11)
                b.pack(side="left", padx=(0, 2))
                self._pills[n] = b
        self.nb.select(self.tab_frames[start])

    def on_tab(self):
        """탭을 바꿨을 때: 아직 안 만든 탭이면 만들고, 알약 색을 바꾸고, 높이를 맞춤."""
        name = self.cur_tab_name()
        if name and getattr(self, "_builders", None) and name not in self._built:
            self.build_tab(name)
        for n, b in self._pills.items():
            on = n == name
            b.config(bg=NAVY if on else SHELL, fg="white" if on else MUTED, line=NAVY if on else SHELL,
                     hover=NAVY_HOVER if on else HOVER)
        self.fit_tab()

    def fold_box(self, parent, title, title_button=None, padx=3, pady=1):
        """접을 수 있는 묶음 상자 → (상자, 안쪽 틀). 제목(▾/▸)을 누르면 접고 펴고, 접은 상태는 기억함.
        title_button: (글, 함수, 설명) — 제목 바로 옆에 작은 버튼."""
        key = title.split(" · ")[0].strip()
        self._cur_group = key
        state = {"open": key not in self.store.get("folded", {})}
        if UI_OK:                                       # 둥근 흰 카드
            card = ui.Card(parent, fill=BG, line=LINE, radius=10, pad=7)
            f, outer = card.inner, card
        else:
            f = tk.Frame(parent, bg=BG, highlightthickness=1, highlightbackground=LINE, highlightcolor=LINE,
                         padx=max(padx, 5), pady=max(pady, 2))     # 흰 카드 (접어도 제목 줄은 남음)
            outer = f
        lw = tk.Frame(f, bg=BG)
        lw.pack(fill="x")
        arrow = tk.Label(lw, text="▾" if state["open"] else "▸", font=FONT_B, fg=HEAD_FG, bg=BG, cursor="hand2")
        arrow.pack(side="left")
        lab = tk.Label(lw, text=title + " ", font=FONT_B, fg=HEAD_FG, bg=BG, cursor="hand2")
        lab.pack(side="left")
        if title_button:
            tb = tk.Button(lw, text=title_button[0], font=FONT, bg="#e8edf8", fg=NAVY, padx=4, pady=0, bd=1,
                           command=title_button[1])
            tb.pack(side="left")
            tb.bind("<Enter>", lambda e, t=title_button[2], l=title_button[0]: self.tip.config(text="{} : {}".format(l, t)), add="+")
            tb.bind("<Leave>", self._tip_reset, add="+")
        body = tk.Frame(f, bg=BG)
        if state["open"]:
            body.pack(fill="x")

        def toggle(event=None):
            fd = self.store.setdefault("folded", {})
            state["open"] = not state["open"]
            if state["open"]:
                body.pack(fill="x")
                fd.pop(key, None)
            else:
                body.pack_forget()
                fd[key] = True
            arrow.config(text="▾" if state["open"] else "▸")
            self.root.after_idle(self.fit_tab)
            try:
                styles.save(self.store)
            except Exception:
                pass

        gkey = getattr(self, "_menu_gkey", None)
        for wdg in (arrow, lab):
            if gkey:
                wdg.bind("<Button-3>", lambda e, k=gkey: self.group_menu(e, k), add="+")
            wdg.bind("<Button-1>", toggle)
            wdg.bind("<Enter>", lambda e, t=title: self.tip.config(text="{} : 제목을 누르면 접고 펼칩니다".format(t)), add="+")
            wdg.bind("<Leave>", self._tip_reset, add="+")
        return outer, body

    def group(self, parent, title, buttons, cols=4, height=None, title_button=None):
        """height: 버튼 높이(글줄 수). 주면 그 칸 버튼을 모두 같은 높이로.
        title_button: (글, 함수, 설명) — 묶음 제목 바로 옆에 작은 버튼. 제목을 누르면 접힘."""
        if self._cur_tab and self._cur_tab != self.FAV:           # 묶음째 즐겨찾기에 넣을 수 있게 기록
            gk = "{}|{}".format(self._cur_tab, title.split(" · ")[0].strip())
            self.group_spec[gk] = (title, buttons, cols, height)
            self._menu_gkey = gk
        box, f = self.fold_box(parent, title, title_button)
        self._menu_gkey = None
        self.place_box(box, title, fill="x", pady=(0, 4 if UI_OK else 3))
        if buttons and isinstance(buttons[0], list):    # 줄마다 따로: [[줄1 버튼들], [줄2 버튼들]]
            for row in buttons:
                rf = tk.Frame(f, bg=BG)
                rf.pack(fill="x")
                self._buttons(rf, row, len(row), height)
            return f
        self._buttons(f, buttons, cols, height)
        return f

    def _buttons(self, f, buttons, cols, height):
        for i, item in enumerate(buttons):
            label, fn, tip = item[:3]
            opts = item[3] if len(item) > 3 else {}
            dot = None
            if opts.get("dot") and not UI_OK:            # 양식 버튼 앞 종류별 작은 색 표시
                dot = tk.PhotoImage(width=8, height=8)
                dot.put(opts["dot"], to=(0, 0, 8, 8))
                self._imgs.append(dot)
            hh = height
            if dot and height:                          # 그림이 붙은 버튼은 높이를 픽셀로 받음
                import tkinter.font as tkfont
                hh = tkfont.Font(font=opts.get("font", FONT)).metrics("linespace") * height + 6
            cmd = fn if opts.get("raw") else (lambda fn=fn, label=label: self.call(fn, label.replace("\n", " ")))
            if UI_OK:
                b = self.rbtn(f, label, cmd, primary=opts.get("bg") == PRIMARY_BG, font=opts.get("font"),
                              fg=opts.get("fg"), lines=height, dot=opts.get("dot"), pad=6)
            else:
                b = tk.Button(f, text=label, font=opts.get("font", FONT), height=hh,
                              bg=opts.get("bg", "white"), fg=opts.get("fg", TEXT), padx=1, pady=1,
                              image=dot or "", compound="left" if dot else "none", command=cmd)
            b.grid(row=i // cols, column=i % cols, padx=2 if UI_OK else 1, pady=2 if UI_OK else 1, sticky="ew")
            b.bind("<Enter>", lambda e, t=tip, l=label.replace("\n", " "): self.tip.config(text="{} : {}".format(l, t)),
                   add="+")
            if self._cur_tab and self._cur_tab != self.FAV:          # 즐겨찾기에 넣을 수 있게 등록
                fk = "{}|{}|{}".format(self._cur_tab, getattr(self, "_cur_group", ""), label)
                self.btn_reg[fk] = (label, fn, tip, opts)
                b.bind("<Button-3>", lambda e, k=fk: self.fav_menu(e, k), add="+")
            elif self._cur_tab == self.FAV and getattr(self, "_fav_key", None):
                b.bind("<Button-3>", lambda e, k=self._fav_key[i]: self.fav_menu(e, k), add="+")
            b.bind("<Leave>", self._tip_reset, add="+")
        for c in range(cols):
            f.grid_columnconfigure(c, weight=1, uniform="g")

    def rbtn(self, master, text, command, primary=False, tip=None, font=None, fg=None, **kw):
        """둥근 버튼 (부품 묶음이 없으면 예전 납작한 버튼). 테두리는 2칸 — 화면 배율에서도 옅어지지 않게."""
        if UI_OK:
            kw.setdefault("border", 1)
            if primary:
                b = ui.RBtn(master, text=text, command=command, font=font or FONT_B, bg=NAVY, fg="white", line=NAVY,
                            hover=NAVY_HOVER, **kw)
            else:
                b = ui.RBtn(master, text=text, command=command, font=font or FONT, bg=BTN_BG, fg=fg or TEXT,
                            line=BTN_LINE, hover=HOVER, **kw)
        else:
            for k_ in ("lines", "dot", "radius", "minw", "pad", "border"):
                kw.pop(k_, None)
            b = tk.Button(master, text=text, command=command, font=font or (FONT_B if primary else FONT),
                          bg=PRIMARY_BG if primary else "white", fg=fg or TEXT)
        if tip:
            b.bind("<Enter>", lambda e: self.tip.config(text=tip), add="+")
            b.bind("<Leave>", self._tip_reset, add="+")
        return b

    TIP_DEFAULT = "버튼에 마우스를 올리면 설명이 나옵니다"

    def phone_tidy(self):
        n = self.hwp.do_phone_tidy()
        self.root.after(20, lambda: self.set_status("완료: 전화번호 {}개에 하이픈을 넣었습니다".format(n)))

    def _tip_reset(self, event=None):
        self.tip.config(text=self.TIP_DEFAULT)

    def set_status(self, text, ok=True):
        self.status.config(text=text, fg=OK_GREEN if ok else "#e5484d")

    def startup(self, new_doc=True):
        """한글 연결을 화면과 따로 돌림 — 한글이 바쁘거나 늦게 켜져도 창은 멈추지 않음.
        new_doc: 켤 때는 새 문서로 시작, [한글 다시 연결]은 연결만."""
        import threading
        import time
        if getattr(self, "_connecting", False):
            return
        self._connecting = True
        self._conn = {"state": None, "t0": time.time(), "hinted": False, "new_doc": new_doc}
        self.set_status("한글 준비 중…")

        launch_ok = (not new_doc) or self.store.get("launch_hwp", True)

        def worker():
            st = hwpctl.probe(4)
            if st == "none" and not launch_ok:        # [설정] 켤 때 한글은 켜지 않음
                self._conn["state"] = "none"
                return
            if st == "none":
                self._conn["launched"] = hwpctl.launch()
            t0 = time.time()
            while st in ("none", "busy") and time.time() - t0 < 60:   # 켜지는 중이거나 확인 창이 닫히길 기다림
                time.sleep(1)
                st = hwpctl.probe(3)
            self._conn["state"] = st
        threading.Thread(target=worker, daemon=True).start()
        self.root.after(300, self._startup_poll)

    def _startup_poll(self):
        import time
        c = self._conn
        sec = int(time.time() - c["t0"])
        if c["state"] is None:
            self.set_status("한글 준비 중… {}초".format(sec))
            if sec >= 15 and not c["hinted"]:   # 오래 걸리면 확인 창 안내
                c["hinted"] = True
                self.tip.config(text="한글이 답하지 않습니다 — 한글에 확인 창(저장·복구·업데이트)이 떠 있으면 닫아 주세요.")
            self.root.after(500, self._startup_poll)
            return
        self._connecting = False
        self._tip_reset()
        st = c["state"]
        try:
            if st == "ok":
                if c["new_doc"]:
                    msg = self.hwp.start_new(launched=c.get("launched", False))
                else:
                    self.hwp.connect(create=False)
                    msg = "다시 연결했습니다"
                self.set_status("● 한글 연결됨 · " + msg)
                return
            if st == "busy":
                self.set_status("한글이 응답하지 않음 — 확인 창을 닫고 [한글 다시 연결]", ok=False)
                messagebox.showinfo(TITLE, hwpctl.BUSY_MSG, parent=self.root)
            elif st == "denied":
                self.set_status("한글 연결 거부됨 — 한글을 껐다 켜 주세요", ok=False)
                messagebox.showinfo(TITLE, hwpctl.DENIED_MSG, parent=self.root)
            else:
                self.set_status("한글 연결 안 됨 — 한글을 켠 뒤 [한글 다시 연결]", ok=False)
        except hwpctl.UserError as e:
            self.set_status("한글 연결 안 됨", ok=False)
            log(str(e))
        except Exception:
            self.set_status("한글 연결 안 됨", ok=False)
            log("시작 연결 오류\n" + traceback.format_exc())

    # ---------------- 업데이트 ----------------
    def check_update(self, manual=False):
        """새 버전 확인은 화면과 따로 돌림 (인터넷이 느려도 창이 멈추지 않게)."""
        if updater is None:
            return
        import threading
        box = {}

        def work():
            try:
                box["info"] = updater.latest(timeout=5)
            except Exception as e:
                box["err"] = e

        th = threading.Thread(target=work, daemon=True)
        th.start()

        def poll():
            if th.is_alive():
                self.root.after(200, poll)
                return
            info = box.get("info")
            if box.get("err") is not None:
                log("업데이트 확인 실패: {}".format(box["err"]))
                if manual:
                    self.notice("확인하지 못했습니다", "새 버전을 확인하지 못했습니다.\n인터넷 연결을 확인해 주세요.", ok=False)
                return
            if not updater.newer(info):
                if manual:
                    self.notice("최신 버전입니다", "지금 쓰는 버전({})이 최신입니다.".format(VERSION))
                return
            self.ask_update(info)
        self.root.after(200, poll)

    # --- 업데이트 창 (이음오피스 느낌: 남색 머리 + 로고 + 버전 알약 + 내용 + 큰 버튼) ---
    UPD_W = 380
    HDR_TOP = "#f5f7fe"          # 머리 바탕: 아주 연한 남색 (위 → 아래로 살짝 진하게)
    HDR_BOT = "#e2e7fa"
    TILE = "#d6dcf3"

    def _upd_icon(self, size):
        """로고 아이콘을 size 픽셀 근처로 줄인 그림 (창마다 따로 보관)."""
        try:
            img = tk.PhotoImage(file=os.path.join(APP, "assets", "icon.png"))
            k = max(1, img.width() // size)
            img = img.subsample(k, k)
            self._imgs.append(img)
            return img
        except Exception:
            return None

    @staticmethod
    def _round_rect(cv, x1, y1, x2, y2, r, fill="", outline="", tags=None, **kw):
        """정확한 둥근 사각형 (네 모서리 원호 + 가운데 사각형). outline 이 있으면 테두리도 원호로."""
        r = max(1, min(r, (x2 - x1) // 2, (y2 - y1) // 2))
        t = {"tags": tags} if tags else {}
        if fill:
            for ax, ay, st in ((x1, y1, 90), (x2 - 2 * r, y1, 0), (x1, y2 - 2 * r, 180), (x2 - 2 * r, y2 - 2 * r, 270)):
                cv.create_arc(ax, ay, ax + 2 * r, ay + 2 * r, start=st, extent=90, fill=fill, outline=fill, **t)
            cv.create_rectangle(x1 + r, y1, x2 - r, y2, fill=fill, outline=fill, **t)
            cv.create_rectangle(x1, y1 + r, x2, y2 - r, fill=fill, outline=fill, **t)
        if outline:
            for ax, ay, st in ((x1, y1, 90), (x2 - 2 * r, y1, 0), (x1, y2 - 2 * r, 180), (x2 - 2 * r, y2 - 2 * r, 270)):
                cv.create_arc(ax, ay, ax + 2 * r, ay + 2 * r, start=st, extent=90, style="arc", outline=outline, **t)
            cv.create_line(x1 + r, y1, x2 - r, y1, fill=outline, **t)
            cv.create_line(x1 + r, y2, x2 - r, y2, fill=outline, **t)
            cv.create_line(x1, y1 + r, x1, y2 - r, fill=outline, **t)
            cv.create_line(x2, y1 + r, x2, y2 - r, fill=outline, **t)

    def _upd_window(self, title, parent=None):
        w = tk.Toplevel(self.root)
        w.withdraw()                     # 자리를 잡은 뒤 보여 줌 (듀얼 모니터에서 다른 화면에 잠깐 뜨지 않게)
        w.title(title)
        w.configure(bg="white")
        w.resizable(False, False)
        w.attributes("-topmost", True)
        try:
            w.iconbitmap(os.path.join(APP, "assets", "icon_kcci.ico"))
        except Exception:
            pass
        try:
            w.transient(parent or self.root)
        except Exception:
            w.transient(self.root)
        return w

    def _upd_header(self, w, height, title, sub=None, icon=56, W=None):
        """연한 바탕 머리: 흰 둥근 칸 안 로고 + 남색 제목 (+ 버전 알약)."""
        W = W or self.UPD_W
        height = px(height)
        icon = px(icon) if icon else icon
        cv = tk.Canvas(w, width=W, height=height, highlightthickness=0, bd=0, bg=self.HDR_BOT)
        cv.pack(fill="x")
        c1 = tuple(int(self.HDR_TOP[i:i + 2], 16) for i in (1, 3, 5))
        c2 = tuple(int(self.HDR_BOT[i:i + 2], 16) for i in (1, 3, 5))
        for y in range(height):
            t = y / max(1, height - 1)
            col = "#%02x%02x%02x" % tuple(int(c1[k] + (c2[k] - c1[k]) * t) for k in range(3))
            cv.create_line(0, y, W, y, fill=col)
        cv.create_line(0, height - 1, W, height - 1, fill=LINE)
        top = px(18)
        if icon:
            tile = icon + px(14)
            x0 = (W - tile) // 2
            self._round_rect(cv, x0 + 1, top + 2, x0 + tile + 1, top + tile + 2, px(16), fill=self.TILE, outline="")   # 옅은 그림자
            self._round_rect(cv, x0, top, x0 + tile, top + tile, px(16), fill="white", outline="")
            img = self._upd_icon(icon)
            if img:
                cv.create_image(W // 2, top + tile // 2, image=img)
            top += tile + px(12)
        cv.create_text(W // 2, top + px(10), text=title, fill=NAVY, font=uf(15, "b"))
        if sub:                                     # (지금 버전, 새 버전) 알약
            y = top + px(40)
            old, new = "v" + sub[0], "v" + sub[1]
            fo = uf(9, "s")
            fb = uf(9, "b")
            import tkinter.font as tkfont
            wo = tkfont.Font(font=fo).measure(old) + px(24)
            wn = tkfont.Font(font=fb).measure(new) + px(24)
            gap = px(30)
            x = (W - (wo + gap + wn)) // 2
            self._round_rect(cv, x, y - px(11), x + wo, y + px(11), px(11), fill="white", outline="")
            cv.create_text(x + wo // 2, y, text=old, fill=MUTED, font=fo)
            cv.create_text(x + wo + gap // 2, y, text="→", fill=NAVY, font=fb)
            x2 = x + wo + gap
            self._round_rect(cv, x2, y - px(11), x2 + wn, y + px(11), px(11), fill=NAVY, outline="")
            cv.create_text(x2 + wn // 2, y, text=new, fill="white", font=fb)
        return cv

    def _upd_button(self, parent, text, cmd, primary=True):
        """주요 버튼은 모서리가 둥근 남색 버튼(캔버스로 그림), 보조 버튼은 밑줄 글자."""
        if not primary:
            b = tk.Label(parent, text=text, bg="white", fg=MUTED, cursor="hand2", font=uf(9, "r", True), pady=2)
            b.enabled = True
            b.bind("<Button-1>", lambda e: b.enabled and cmd())
            return b
        return RoundButton(parent, text, cmd)

    def _upd_center(self, w, W=None, parent=None):
        w.update_idletasks()
        W, H = W or self.UPD_W, w.winfo_reqheight()     # 너비는 머리 그림과 같게 고정 (내용은 그 안에서 줄바꿈)
        base = parent if (parent is not None and parent.winfo_exists() and parent.winfo_viewable()) else self.root
        x = base.winfo_rootx() + (base.winfo_width() - W) // 2
        y = base.winfo_rooty() + (80 if base is self.root else max(20, (base.winfo_height() - H) // 3))
        w.geometry("{}x{}+{}+{}".format(W, H, max(0, x), max(0, y)))
        w.deiconify()
        w.lift()
        w.focus_force()

    def do_install_fonts(self):
        try:
            new, old = install_doc_fonts()
        except Exception as e:
            self.notice("글꼴을 설치하지 못했습니다", str(e), ok=False)
            return
        if new:
            self.notice("글꼴을 설치했습니다",
                        "새로 설치: {}개 (이미 있던 글꼴 {}개)\n한글이 켜져 있으면 한글을 껐다 켜야 새 글꼴이 보입니다.".format(len(new), len(old)))
        else:
            self.notice("이미 설치되어 있습니다", "사업보고서 글꼴이 이 PC에 모두 있습니다.")

    def notice(self, title, msg, ok=True, parent=None, wait=False):
        """작은 안내 창 — 업데이트 창과 같은 모양 (연한 머리 + 로고 + 내용 + 확인).
        wait=True 이면 닫을 때까지 기다림 (예전 메시지 상자처럼)."""
        msg = str(msg or "")
        lines = msg.splitlines() or [""]
        long_text = len(lines) > 3 or len(msg) > 90
        W = self.UPD_W
        if long_text:                                   # 긴 글은 왼쪽 맞춤 + 필요하면 창을 넓힘
            import tkinter.font as tkfont
            fnt = tkfont.Font(font=uf(10))
            W = max(W, min(px(640), max(fnt.measure(l) for l in lines) + px(90)))
        w = self._upd_window(TITLE, parent)
        self._upd_header(w, 112, title, icon=40, W=W)
        body = tk.Frame(w, bg="white", padx=24, pady=16)
        body.pack(fill="both")
        tk.Label(body, text=msg, bg="white", fg=TEXT if ok else "#d93636", font=uf(10),
                 justify="left" if long_text else "center", anchor="w" if long_text else "center",
                 wraplength=W - px(48)).pack(fill="x", pady=(0, 14))
        btn = self._upd_button(body, "확인", w.destroy)
        btn.pack(fill="x")
        w.bind("<Return>", lambda e: w.destroy())
        w.bind("<Escape>", lambda e: w.destroy())
        self._upd_center(w, W, parent)
        if wait:
            try:
                w.grab_set()
            except Exception:
                pass
            w.wait_window()
        return w

    def ask(self, title, msg, parent=None, yes="예", no="아니요"):
        """예/아니요 확인 창 (같은 모양). 예 → True"""
        res = {"v": False}
        w = self._upd_window(TITLE, parent)
        self._upd_header(w, 112, title, icon=40)
        body = tk.Frame(w, bg="white", padx=24, pady=16)
        body.pack(fill="both")
        tk.Label(body, text=str(msg or ""), bg="white", fg=TEXT, font=uf(10), justify="center",
                 wraplength=self.UPD_W - px(48)).pack(pady=(0, 14))

        def done(v):
            res["v"] = v
            w.destroy()
        self._upd_button(body, yes, lambda: done(True)).pack(fill="x")
        self._upd_button(body, no, lambda: done(False), primary=False).pack(pady=(8, 0))
        w.bind("<Return>", lambda e: done(True))
        w.bind("<Escape>", lambda e: done(False))
        self._upd_center(w, None, parent)
        try:
            w.grab_set()
        except Exception:
            pass
        w.wait_window()
        return res["v"]

    def use_styled_messages(self):
        """프로그램의 모든 메시지 상자(안내·오류·예/아니요)를 같은 모양의 창으로 바꿈."""
        def head(title, default):
            t = (title or "").strip()
            return default if (not t or t == TITLE) else t

        def info(title=None, message=None, **kw):
            self.notice(head(title, "안내"), message, parent=kw.get("parent"), wait=True)
            return "ok"

        def error(title=None, message=None, **kw):
            self.notice(head(title, "확인해 주세요"), message, ok=False, parent=kw.get("parent"), wait=True)
            return "ok"

        def yesno(title=None, message=None, **kw):
            return self.ask(head(title, "확인"), message, parent=kw.get("parent"))

        messagebox.showinfo = info
        messagebox.showwarning = info
        messagebox.showerror = error
        messagebox.askyesno = yesno

    def ask_update(self, info):
        """새 버전 안내 창. [지금 업데이트] → 받는 중 → 바꿈 → 다시 켜기 (모두 이 창 안에서)."""
        w = self._upd_window("업데이트")
        self._upd_header(w, 184, "새 버전이 있습니다", sub=(VERSION, info["version"]))
        body = tk.Frame(w, bg="white", padx=20, pady=14)
        body.pack(fill="both", expand=True)
        tk.Label(body, text="업데이트 내용", bg="white", fg=MUTED, font=uf(9, "s")).pack(anchor="w", pady=(0, 6))
        box = RoundBox(body, height=196, fill="#f7f9fc", outline=LINE, radius=16, pad=10)
        box.pack(fill="x")
        txt = tk.Text(box.inner, height=9, width=30, wrap="word", bd=0, highlightthickness=0, relief="flat", bg="#f7f9fc", fg=TEXT,
                      font=uf(10), padx=12, pady=10, spacing1=2, spacing3=3, cursor="arrow")
        sb = ttk.Scrollbar(box.inner, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y", pady=4)
        txt.tag_configure("b", font=uf(10, "b"), spacing1=6)
        txt.tag_configure("li", lmargin1=6, lmargin2=20)
        notes = (info.get("notes") or "").strip() or "자잘한 부분을 고쳤습니다."
        for line in notes.splitlines():
            ln = line.rstrip()
            if not ln.strip():
                txt.insert("end", "\n")
            elif ln.lstrip().startswith(("- ", "· ", "* ")):
                txt.insert("end", "•  " + ln.lstrip()[2:] + "\n", "li")
            elif ln.endswith(":") or ln.startswith("#"):
                txt.insert("end", ln.lstrip("# ").rstrip(":") + "\n", "b")
            else:
                txt.insert("end", ln + "\n")
        txt.configure(state="disabled")
        rp = updater.repo() if updater else ""
        if rp:
            link = tk.Label(body, text="GitHub에서 전체 보기", bg="white", fg="#3b5bdb", cursor="hand2",
                            font=uf(9, "r", True))
            link.pack(anchor="w", pady=(6, 0))

            def open_link(e=None):
                import webbrowser
                webbrowser.open("https://github.com/{}/commits/main".format(rp))
            link.bind("<Button-1>", open_link)
        status = tk.Label(body, text="", bg="white", fg=MUTED, font=uf(9), wraplength=self.UPD_W - px(40))
        status.pack(fill="x", pady=(8, 0))
        main_btn = None

        def do_update():
            main_btn.enabled = False
            main_btn.config(text="받는 중…", bg="#9a99c9", cursor="watch")
            later.pack_forget()
            status.config(text="새 버전을 받고 있습니다. 잠깐만 기다려 주세요.", fg=MUTED)
            w.update()
            import threading
            res = {}

            def work():
                try:
                    res["n"] = updater.install(info)
                except Exception as e:
                    res["err"] = e
                    res["tb"] = traceback.format_exc()
            th = threading.Thread(target=work, daemon=True)
            th.start()

            def poll():
                if th.is_alive():
                    w.after(200, poll)
                    return
                if "err" in res:
                    log("업데이트 실패\n" + res.get("tb", ""))
                    status.config(text="업데이트하지 못했습니다: {}\n지금 버전은 그대로 쓸 수 있습니다.".format(res["err"]),
                                  fg="#d93636")
                    main_btn.enabled = True
                    main_btn.config(text="다시 시도", bg=NAVY, cursor="hand2")
                    later.config(text="닫기")
                    later.pack(pady=(8, 0))
                    return
                log("업데이트 {} → {} (파일 {}개)".format(VERSION, info["version"], res["n"]))
                main_btn.config(text="완료", bg=OK_GREEN, cursor="arrow")
                status.config(text="{} 버전으로 바꿨습니다. 프로그램을 다시 켭니다…".format(info["version"]), fg=OK_GREEN)
                w.after(1500, restart)
            w.after(200, poll)

        def restart():
            try:
                import subprocess
                subprocess.Popen([sys.executable, os.path.join(APP, "main.py")], cwd=os.path.dirname(APP))
            except Exception:
                log("다시 켜기 실패\n" + traceback.format_exc())
                self.notice("다시 켜 주세요", "프로그램을 닫았다가 다시 켜 주세요.")
                return
            self.root.destroy()

        main_btn = self._upd_button(body, "지금 업데이트", do_update)
        main_btn.pack(fill="x", pady=(8, 0))
        later = self._upd_button(body, "나중에", w.destroy, primary=False)
        later.pack(pady=(8, 0))
        w.bind("<Escape>", lambda e: main_btn.enabled and w.destroy())
        self._upd_center(w)
        return w

    def reconnect(self, create=False):
        self.startup(new_doc=False)

    def hwp_ready(self, parent):
        """버튼을 누를 때 한글이 답하는지 먼저 확인 (답이 없으면 안내만 하고 멈추지 않음)."""
        st = hwpctl.probe(3)
        if st == "ok":
            return True
        if st == "busy":
            self.set_status("한글이 응답하지 않음", ok=False)
            messagebox.showinfo(TITLE, hwpctl.BUSY_MSG, parent=parent)
        elif st == "denied":
            self.set_status("한글 연결 거부됨", ok=False)
            messagebox.showinfo(TITLE, hwpctl.DENIED_MSG, parent=parent)
        elif st == "none":
            self.startup(new_doc=True)
            messagebox.showinfo(TITLE, "한글이 꺼져 있어서 켜는 중입니다.\n한글 창이 뜨고 아래에 '한글 연결됨'이 나오면 다시 눌러 주세요.",
                                parent=parent)
        else:
            self.set_status("한글 확인 오류", ok=False)
        return False

    def call(self, fn, label, parent=None):
        parent = parent or self.root
        if not self.hwp_ready(parent):
            return None
        try:
            self.hwp.ensure()
            self.hwp.me = self.profile_values()
            r = fn()
            self.set_status("완료: " + label)
            self.warn_fonts(parent)
            return r
        except hwpctl.UserError as e:
            self.set_status("안내: " + label, ok=False)
            messagebox.showinfo(TITLE, str(e), parent=parent)
        except Exception:
            log("오류 [{}]\n{}".format(label, traceback.format_exc()))
            self.set_status("오류: " + label, ok=False)
            messagebox.showerror(TITLE, "'{}' 실행 중 오류가 났습니다.\n\napp 폴더의 log.txt 파일을 보내주시면 고치겠습니다.".format(label),
                                 parent=parent)

    def warn_fonts(self, parent=None):
        """사업보고서 글꼴이 한글에 없어 다른 글꼴로 들어갔으면 한 번 알림."""
        warn = getattr(self.hwp, "font_warn", None)
        if not warn:
            return
        self.hwp.font_warn = []
        lines = "\n".join("· {} → {}".format(f, g) for f, g in warn)
        messagebox.showinfo(TITLE, "한글에 사업보고서 글꼴이 없어 다른 글꼴로 들어갔습니다.\n{}\n\n"
                            "사업보고서 Part 1 옆 [글꼴 설치]를 누른 뒤, 한글을 모두 닫았다가 다시 켜 주세요.\n"
                            "(이미 설치했다면 한글만 다시 켜면 됩니다)".format(lines), parent=parent or self.root)

    def popup(self, title, width=None):
        w = tk.Toplevel(self.root)
        w.title(title)
        w.configure(bg="white", padx=10, pady=8)
        w.attributes("-topmost", True)
        w.resizable(False, False)
        try:
            w.iconbitmap(os.path.join(APP, "assets", "icon_kcci.ico"))
        except Exception:
            pass
        w.withdraw()                                    # 크기를 안 다음 자리를 잡아 보여 줌
        w.after(10, lambda: self.place_popup(w))
        return w

    def work_area(self):
        """본창이 있는 모니터의 작업 영역 (작업 표시줄 제외) — (left, top, right, bottom)"""
        try:
            import ctypes
            import ctypes.wintypes as wt

            class MI(ctypes.Structure):
                _fields_ = [("cbSize", wt.DWORD), ("rcMonitor", wt.RECT), ("rcWork", wt.RECT), ("dwFlags", wt.DWORD)]
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()
            mon = ctypes.windll.user32.MonitorFromWindow(hwnd, 2)
            mi = MI()
            mi.cbSize = ctypes.sizeof(MI)
            if ctypes.windll.user32.GetMonitorInfoW(mon, ctypes.byref(mi)):
                r = mi.rcWork
                return r.left, r.top, r.right, r.bottom
        except Exception:
            pass
        return 0, 0, self.root.winfo_screenwidth(), self.root.winfo_screenheight()

    def place_popup(self, w):
        """팝업을 화면 안에: 본창 오른쪽 → 안 되면 왼쪽 → 안 되면 본창 위에 겹쳐서."""
        try:
            w.update_idletasks()
            pw, ph = w.winfo_reqwidth() + 20, w.winfo_reqheight() + 40     # 창 테두리·제목줄 몫
            L, T, R, B = self.work_area()
            rx, ry, rw = self.root.winfo_rootx(), self.root.winfo_rooty(), self.root.winfo_width()
            if rx + rw + 6 + pw <= R:
                x = rx + rw + 6
            elif rx - 6 - pw >= L:
                x = rx - 6 - pw
            else:
                x = rx + max(0, (rw - pw) // 2)
            x = max(L, min(x, R - pw))
            y = max(T, min(ry, B - ph))
            w.geometry("+{}+{}".format(x, y))
        except Exception:
            pass
        w.deiconify()

    def pop_buttons(self, w, items, cols=4, title=None, row=0):
        """items: (label, fn) — fn은 한글 동작"""
        if title:
            tk.Label(w, text=title, font=FONT_B, fg=NAVY, bg="white").grid(row=row, column=0, columnspan=cols, sticky="w", pady=(4, 2))
            row += 1
        for i, it in enumerate(items):
            label, fn = it[:2]
            opts = it[2] if len(it) > 2 else {}
            b = tk.Button(w, text=label, font=opts.get("font", FONT), relief="groove", bg=opts.get("bg", "white"),
                          fg=opts.get("fg", "black"), width=opts.get("width", 9),
                          command=lambda fn=fn, label=label: self.call(fn, label, parent=w))
            b.grid(row=row + i // cols, column=i % cols, padx=1, pady=1, sticky="ew")
        return row + (len(items) + cols - 1) // cols

    def entry(self, w, label, row, default="", width=30):
        tk.Label(w, text=label, font=FONT, bg="white", anchor="w").grid(row=row, column=0, sticky="w", pady=2)
        e = tk.Entry(w, font=FONT, width=width, relief="solid", bd=1)
        e.insert(0, default)
        e.grid(row=row, column=1, columnspan=3, sticky="w", pady=2)
        return e

    def close_btn(self, w, row, cols=4):
        tk.Button(w, text="닫기", font=FONT, relief="groove", bg="white", width=8,
                  command=w.destroy).grid(row=row, column=cols - 1, sticky="e", pady=(8, 0))

    # ---------------- 탭 구성 ----------------
    TAB_NAMES = ['사업보고서', '문서', '글자', '표', '정리', '이동', '편리', '인천광역시']

    def build_tabs(self):
        """탭 틀은 한 번에, 안의 버튼은 처음 보일 탭(+문서)만 바로 만들고 나머지는 창이 뜬 뒤 차례로."""
        self._builders = {self.FAV: self._tab_fav}
        self.tab(self.FAV)
        for i, name in enumerate(self.TAB_NAMES):
            self.tab(name)
            self._builders[name] = getattr(self, "_tab%d" % i)
        self._built = set()
        hidden = set(self.store.get("hidden_tabs", []))
        start = self.store.get("start_tab")
        if start not in self.TAB_NAMES or start in hidden:
            start = next((n for n in self.TAB_NAMES if n not in hidden), self.TAB_NAMES[0])
        if start != self.FAV:                    # 처음 보일 탭만 바로 (나머지는 처음 열 때 만듦)
            self.build_tab(start)

    def build_tab(self, name):
        if name in self._built:
            return
        import time as _t
        t0 = _t.time()
        self._built.add(name)
        self._cur_tab = name
        try:
            self._builders[name](self.tab_inner[name][0])
        finally:
            self._cur_tab = None
        if name == "문서":                     # 문서 탭의 불러온 서식·내 서식 목록
            self.refresh_sets()
            self.refresh_myforms()
        log("탭 만들기 {} {:.2f}초".format(name, _t.time() - t0))

    def _build_rest(self):
        for name in self.TAB_NAMES:
            if name not in self._built:
                self.build_tab(name)
                self.root.after(30, self._build_rest)      # 한 탭씩 — 그 사이에도 화면은 움직임
                return
        self.refresh_favs()

    def build_all(self):
        for name in self.TAB_NAMES:
            self.build_tab(name)
        self.build_tab(self.FAV)

    def _tab0(self, t):          # 사업보고서
        h = self.hwp
        if UI_OK:
            fcard = ui.Card(t, fill=BG, line=LINE, radius=10, pad=7)
            fcard.pack(fill="x", pady=(0, 4))
            fbar = fcard.inner
        else:
            fbar = tk.Frame(t, bg=BG, highlightthickness=1, highlightbackground=LINE, padx=6, pady=3)
            fbar.pack(fill="x", pady=(0, 3))
        tk.Label(fbar, text="사업보고서 글꼴(나눔바른고딕·나눔스퀘어·조선일보명조)이 없으면 먼저 설치하세요",
                 font=FONT_S, bg=BG, fg=MUTED).pack(side="left")
        fb = self.rbtn(fbar, "글꼴 설치", self.do_install_fonts, primary=True)
        fb.pack(side="right")
        fb.bind("<Enter>", lambda e: self.tip.config(text="글꼴 설치 : 사업보고서 글꼴 중 이 PC에 없는 것만 설치 (관리자 권한 필요 없음)"), add="+")
        fb.bind("<Leave>", self._tip_reset, add="+")
        self.group(t, "Part 1. 주요 활동과 성과", [[
            ("Ⅰ 대분류", h.p1_class, "대분류 줄 — Ⅰ. Ⅱ. 번호 자동 · 나눔바른고딕 24pt"),
            ("사업 제목", h.p1_title, "사업 제목 줄 — 나눔바른고딕 15pt 굵게"),
            ("서술 본문", h.p1_body, "서술 본문 줄 — 나눔바른고딕 10pt, 첫 줄 들여쓰기"),
            ("요약 상자", h.p1_summary, "왼쪽 회색 제목 칸 + 오른쪽 • 목록 (나눔바른고딕 9.5pt)"),
        ], [
            ("보도 상자", h.p1_press_box, "점선 상자 — 제목 조선일보명조 12pt 굵게 / 본문 조선일보명조 9.5pt"),
            ("사진", h.p1_photo, "사진 3칸 표(사진1·2·3) + 아래 '관련사진 : 설명' 줄을 한 번에 — 줄에 설명을 써 두고 누르면 그 글이 설명으로 (나눔바른고딕 10pt)"),
        ]])
        self.group(t, "Part 2. 부문별 사업실적", [[
            ("일반 사업", lambda: h.do_biz_block("일반 사업"), "한 묶음: ① / ■ 사업개요(○ 기간·장소·대상) / ■ 주요 추진내용(○ 3줄) / ■ 주요 추진실적(○ 3줄 + 실적 표)", {"bg": PRIMARY_BG, "font": FONT_B}),
            ("행사", lambda: h.do_biz_block("행사"), "한 묶음: ① / ■ 행사개요(○ 일시·장소·참석) / ■ 주요 추진내용(○ 3줄)", {"bg": PRIMARY_BG, "font": FONT_B}),
            ("조사", lambda: h.do_biz_block("조사"), "한 묶음: ① / ■ 조사개요(○ 조사기간·대상·방법) / ■ 주요 조사결과(○ 3줄 + 실적 표) / ※ 부록", {"bg": PRIMARY_BG, "font": FONT_B}),
            ("건의", lambda: h.do_biz_block("건의"), "한 묶음: ① / ■ 건의 개요(○ 건의일·건의처) / ■ 현황 및 문제점 / ■ 건의내용 / ■ 건의결과 및 후속경과 / ※ 부록", {"bg": PRIMARY_BG, "font": FONT_B}),
        ], [
            ("① 사업명", lambda: h.do_biz("①"), "사업명 줄 — ① ② ③ 번호 자동 (위에 ①이 있으면 ②) · 나눔바른고딕 14pt 굵게, 문단 위 40pt, 둘째 줄부터 내어쓰기"),
            ("■ 항목", lambda: h.do_biz("■"), "항목 줄 — ■ 나눔바른고딕 12pt 굵게"),
            ("▣ 소제목", lambda: h.do_biz("▣"), "소제목 줄 — ▣ 나눔바른고딕 11pt 굵게 (○ 내용과 같은 자리, 둘째 줄부터 내어쓰기)"),
            ("○ 내용", lambda: h.do_biz("○"), "내용 줄 — ○ 나눔바른고딕 11pt, 둘째 줄부터 내어쓰기"),
            ("- 세부", lambda: h.do_biz("-"), "세부 줄 — ○ 아래에 쓰는 - 나눔바른고딕 10.5pt, ○ 글자보다 조금 안쪽, 둘째 줄부터 내어쓰기"),
        ], [
            ("※ 부록", lambda: h.do_biz("※"), "부록 안내 줄 — ※ 부록 : (조선일보명조 10pt, 짙은 회색). 자료명을 써 두고 눌러도 됨"),
            ("실적 표", h.biz_table, "구분 | 올해 실적 표 (머리줄 회색, 나눔바른고딕 10pt, 원본과 같은 폭 166mm) — 줄은 [표] 탭에서 더하기·빼기"),
        ]])
        self.group(t, "Part 3. 부록", [[
            ("부록 머리", h.appendix_head, "빈 부록 머리 상자: 번호 | 중분류 | 사업명 + 자료 제목(연보라) — 한글에서 바로 입력"),
            ("부록 표", h.appendix_table, "빈 부록 표: 회색 머리줄 + 빈 줄 3개, 5칸 (나눔바른고딕 10pt) — 칸·줄은 [표] 탭에서 더하기·빼기"),
            ("내용", h.fulltext_box, "부록 내용 상자: 1칸 상자 + 서식 안내 예시 (나눔바른고딕 10pt) — 예시를 지우고 덮어 쓰기"),
        ]])

    def _tab1(self, t):          # 문서
        h = self.hwp
        self.group(t, "양식 열기", [   # 4·4·3 — 보고·대외 / 정산·근무 / 행사
            [
                ("업무보고", lambda: self.open_form("report"), "빈 업무보고 양식 + 오늘 날짜", {"dot": "#2b2a7a"}),
                ("공문 ▸", self.dlg_letter, "국문·영문·일문 중 골라 열기 (직인 포함, 시행일 오늘 날짜)", {"raw": True, "dot": "#2361ff"}),
                ("보도자료", lambda: self.open_form("press"), "빈 보도자료 양식 (칸마다 서식이 들어 있음)", {"dot": "#7c4dff"}),
                ("보도자료\n배포계획", lambda: self.open_form("weekly"), "주간 주요 일정 및 보도자료 배포 계획 — 다가오는 일~토 기간, 담당자 칸 자동", {"dot": "#a68bff"}),
            ],
            [
                ("여비계산서 ▸", self.dlg_travel, "기간 년·월, 청구일·영수일, 청구인·영수인, 예산과목·코드 자동 — 함께 간 사람을 넣으면 <붙임> 표까지", {"raw": True, "dot": "#1e9e6a"}),
                ("법인카드\n사용내역", lambda: self.open_form("card"), "법인카드 사용 내역 — 사용일시 오늘, 사용자 부서·직위·성명 자동", {"dot": "#4d9193"}),
                ("시간외근로 ▸", self.dlg_overtime, "시간외 근로 현황 — 하루·여러 날 모두, 사람별 시간을 넣으면 표를 채우고 하루짜리는 합계(1h) 계산", {"raw": True, "dot": "#e5484d"}),
                ("수료증 ▸", self.dlg_cert, "명단을 넣으면 사람 수만큼 수료증을 채워 한 파일로", {"raw": True, "dot": "#e8833a"}),
            ],
            [
                ("인사말씀", lambda: self.open_form("greeting"), "인사말씀 원고 양식 — 머리(행사명·일시·장소) + 제목, 본문 맑은 고딕 18 굵게 155%", {"dot": "#c9a227"}),
                ("시나리오", lambda: self.open_form("scenario"), "행사 시나리오 양식 — 표지·진행 순서표·사회자 멘트, 일시는 오늘 날짜", {"dot": "#b8860b"}),
                ("업무분장", lambda: self.open_form("duty"), "행사 식순 + 업무분장 양식 — 행사명·일시·장소, 식순표, 업무분장표 (날짜는 직접)", {"dot": "#8d6e63"}),
            ],
        ], height=2)
        self.group(t, "보고서", [
            ("보고서 만들기 ▸", self.dlg_report, "양식 1(본문) 또는 양식 2(표지 + 요약 + 본문) — 제목·큰 제목만 적으면 보고서 틀을 한 번에", {"raw": True, "bg": "#e8edf8", "font": FONT_B}),
            ("제목 상자", h.title_box, "줄에 제목을 써 두고 누르면 그 글로 제목 상자 (HY헤드라인M 24pt)"),
            ("요지", h.summary_line, "줄에 요지를 써 두고 누르면 둥근 남색 상자 안에 ❖ 요지로 (휴먼명조 14pt 굵게)"),
            ("큰 제목", h.big_title, "줄에 제목을 써 두고 누르면 남색 칸 Ⅰ·Ⅱ·Ⅲ 큰 제목으로 (번호 자동)"),
            ("시간표", h.schedule_table, "행사 시간표 틀: 시 간(소요) | 내 용(❍) | 비 고 — 6줄, 맑은 고딕 머리 14·본문 12pt (줄은 [표] 탭에서 더하기·빼기)"),
            ("예산표", h.budget_table, "예산 표 틀: 항목 | 예산액(원) | 세부 내역 | 비고 + 합계(자동 계산) — 맑은 고딕 머리 14·본문 12pt (줄은 [표] 탭에서 더하기·빼기)"),
        ], cols=3)
        self.group(t, "개조식 기호 (보고서 공통 서식)", [
            ("□", lambda: h.do_bullet("□"), "HY헤드라인M 16pt 굵게, 180%"),
            ("○", lambda: h.do_bullet("○"), "휴먼명조 15pt, 160%, 1칸 들여"),
            ("-", lambda: h.do_bullet("-"), "휴먼명조 15pt, 160%, 2칸 들여"),
            ("·", lambda: h.do_bullet("·"), "휴먼명조 15pt, 160%, 3칸 들여"),
            ("※", lambda: h.do_bullet("※"), "중고딕 12pt, 130%"),
            ("*", lambda: h.do_bullet("*"), "중고딕 12pt, 130%"),
        ], cols=6)
        self.set_extra = tk.Frame(t, bg=SHELL)
        self.set_extra.pack(fill="x")
        self.group(t, "항목 번호 (선택하면 다시 매기기)", [
            (lab, (lambda lv=lv: h.do_level(lv)), "{}단계 · {} (기호 앞 {}칸)".format(
                lv + 1, "HY헤드라인M 16pt 굵게, 180%" if lv == 0 else "휴먼명조 15pt, 160%", lv))
            for lv, lab in enumerate(["1.", "가.", "1)", "가)", "(1)", "(가)", "①", "㉮"])
        ], cols=8)
        self.group(t, "간부회의 자료", [
            ("[ 구분 ]", lambda: h.do_meeting("sec"), "줄에 사업계획·사업실적 등을 써 두고 누르면 [ 사업계획 ] 초록 제목 (맑은 고딕 16 굵게)", {"fg": "#008000"}),
            ("□ 사업", lambda: h.do_meeting("□"), "사업명 줄 — 검정 □ (맑은 고딕 16 굵게)"),
            ("○ 항목", lambda: h.do_meeting("○"), "항목 줄 — 파란 ○, 줄 전체 파랑 (맑은 고딕 15 굵게)", {"fg": "#0000ff"}),
            ("보도", h.do_press_tag, "누르면 커서 자리에 보라색 '보도' 글상자가 들어감", {"fg": "#7030a0", "font": FONT_B}),
            ("- 세부", lambda: h.do_meeting("-"), "세부 줄 — 검정 - (맑은 고딕 15)"),
            ("· 내용", lambda: h.do_meeting("·"), "내용 줄 — 검정 · (맑은 고딕 15)"),
            ("▶ 추진사항", lambda: h.do_meeting("▶"), "추진사항 줄 — 빨간 ▶ 추진사항 : (맑은 고딕 14). 내용만 써 두고 눌러도 됨", {"fg": "#ff0000"}),
        ], cols=4)
        self.group(t, "예산", [
            ("예산코드 찾기 ▸", self.dlg_budget, "예산과목·코드 찾기 (과목명·코드·부서로 검색, 커서 자리에 넣기·복사)", {"raw": True}),
        ], cols=4)
        mbox, mf = self.fold_box(t, "내 서식 (부서 양식 등록 → 다음부터 바로 열기)", padx=4, pady=2)
        self.place_box(mbox, "내 서식 (부서 양식 등록 → 다음부터 바로 열기)", fill="x", pady=2)
        bar = tk.Frame(mf, bg=BG)
        bar.pack(fill="x")
        for lab, cmd, tip, opt in (
                ("서식 불러오기 ▸", self.dlg_register, "내 PC의 부서 양식(.hwp)을 골라 등록 — 이름·날짜 자리를 한 번 정해 두면 다음부터 자동 입력", {"bg": "#e8edf8", "font": FONT_B}),
                ("정리 ▸", self.dlg_myforms, "등록한 서식 이름 바꾸기·자리 다시 정하기·지우기", {}),
                ("기본 서식으로", self.reset_format, "기호 버튼을 보고서 공통 서식으로 되돌림", {})):
            b = self.rbtn(bar, lab, cmd, primary=opt.get("bg") == "#e8edf8")
            b.pack(side="left", padx=2, pady=2)
            b.bind("<Enter>", lambda e, t_=tip, l=lab: self.tip.config(text="{} : {}".format(l, t_)), add="+")
            b.bind("<Leave>", self._tip_reset, add="+")
        self.mf_list = tk.Frame(mf, bg=BG)
        self.mf_list.pack(fill="x")
        self.fmt_hint = tk.Label(mf, text="", font=FONT_S, bg=BG, fg=MUTED, anchor="w", justify="left", wraplength=px(400))
        self.fmt_hint.pack(fill="x", padx=2)

    def _tab2(self, t):          # 글자
        h = self.hwp
        self.group(t, "되돌리기·화면", [
            ("↶↶ 5번", lambda: h.do_undo(5), "다섯 번 되돌리기"),
            ("↶ 되돌리기", lambda: h.do_undo(1), "한 번 되돌리기"),
            ("↷ 다시", lambda: h.do_redo(1), "한 번 다시 실행"),
            ("↷↷ 5번", lambda: h.do_redo(5), "다섯 번 다시 실행"),
            ("화면 분할", lambda: h.do_split_view(True), "화면을 좌우로 나눠 같은 문서 두 곳 보기"),
            ("화면 기본", lambda: h.do_split_view(False), "화면 나누기 풀기"),
        ], cols=6)
        self.group(t, "기본", [
            ("기본 정리", h.do_base, "선택한 부분을 휴먼명조 15pt, 줄간격 160%, 자간 0, 꾸밈 없음으로"),
            ("모양 복사", h.do_shape_copy, "커서 위치 글자·문단 모양을 복사 → 다른 곳에서 다시 누르면 붙임"),
            ("고급 붙임", lambda: h.run("PasteSpecial"), "골라 붙이기 (서식 없이 붙이기 등)"),
            ("특수문자 ▸", self.dlg_special, "특수문자 80개와 괄호 감싸기", {"raw": True}),
        ])
        self.group(t, "항목 자동 입력", [
            ("다음 항목", lambda: h.do_item("next"), "위쪽 기호를 보고 같은 단계 다음 번호"),
            ("한 단계 아래", lambda: h.do_item("down"), "하위 단계 첫 번호"),
            ("한 단계 위", lambda: h.do_item("up"), "상위 단계 다음 번호"),
        ], cols=3)
        self.group(t, "기호 다루기", [
            ("기호 복사", lambda: h.do_lead("copy"), "선택한 줄들의 맨 앞 기호를 기억"),
            ("기호 붙임", lambda: h.do_lead("paste"), "기억한 기호를 선택한 줄들에 붙임"),
            ("기호 삭제", lambda: h.do_lead("del"), "선택한 줄들의 맨 앞 기호 지우기"),
            ("①② 번호", h.do_circled, "선택한 줄 앞에 ①②③ 차례로"),
        ])
        self.group(t, "들여쓰기·자간", [
            ("기본쓰기", lambda: h.do_jagan("base"), "내어쓰기 해제"),
            ("내어쓰기", lambda: h.run("ParagraphShapeIndentAtCaret"), "커서 위치 기준 둘째 줄부터 맞춤 (Shift+Tab)"),
            ("자간헌터", lambda: h.do_jagan("hunter"), "줄 끝 한두 글자가 넘어가지 않게"),
            ("더블헌터", lambda: h.do_jagan("double"), "자간헌터 + 자간 -10%"),
            ("자간+", lambda: h.run("CharShapeSpacingIncrease"), "자간 넓게"),
            ("자간−", lambda: h.run("CharShapeSpacingDecrease"), "자간 좁게"),
        ], cols=6)
        self.group(t, "크기·색", [
            ("글자−", lambda: h.run("CharShapeHeightDecrease"), "1pt 작게"),
            ("글자+", lambda: h.run("CharShapeHeightIncrease"), "1pt 크게"),
            ("검정", lambda: h.char_shape(color=(0, 0, 0)), "글자색"),
            ("빨강", lambda: h.char_shape(color=(255, 0, 0)), "글자색", {"fg": "#d00000"}),
            ("파랑", lambda: h.char_shape(color=(0, 0, 255)), "글자색", {"fg": "#0000d0"}),
            ("초록", lambda: h.char_shape(color=(0, 150, 0)), "글자색", {"fg": "#009600"}),
            ("하양", lambda: h.char_shape(color=(255, 255, 255)), "글자색", {"bg": "#666", "fg": "white"}),
            ("위첨자 *", lambda: h.do_super("*"), "각주용 * 위첨자"),
            ("위첨자 **", lambda: h.do_super("**"), "각주용 ** 위첨자"),
        ], cols=5)
        self.group(t, "글꼴·크기", [
            [   # 글꼴: 큰 글씨용부터
                ("HY헤드라인M", lambda: h.char_shape(face="HY헤드라인M"), "글꼴 · 제목 (24·18pt), □ 16pt", {"font": FONT_S}),
                ("휴먼명조", lambda: h.char_shape(face="휴먼명조"), "글꼴 · 본문, ○ - · 15pt"),
                ("맑은 고딕", lambda: h.char_shape(face="맑은 고딕"), "글꼴 · 표(머리 14·본문 12pt), 간부회의 자료"),
                ("중고딕", lambda: h.char_shape(face="중고딕"), "글꼴 · ※ * 주석 12pt"),
            ],
            [("{}pt".format(s), (lambda s=s: h.char_shape(size=s)), "글자 크기 · " + use)   # 크기: 큰 것부터
             for s, use in ((24, "큰 제목"), (18, "제목"), (16, "□ 줄"), (15, "본문 · ○ - · 줄"),
                            (13, "작은 본문"), (12, "표 · ※ 주석"))],
        ])

    def _tab3(self, t):          # 표
        h = self.hwp
        self.group(t, "인천상의 표", [
            ("표 만들기 ▸", self.dlg_table, "인천상의 / 일반 / 선 없음 중 골라 만들기 · 맑은 고딕 머리 14·본문 12pt, 160% (표 안에서 누르면 칸 안에)", {"raw": True}),
            ("표 색 입히기", h.style_incham_table, "커서가 있는 표를 인천상의 표 모양으로"),
            ("테두리 ▸", self.dlg_border, "위·아래·왼쪽·오른쪽 선 하나씩", {"raw": True}),
            ("배경색 ▸", self.dlg_shade, "선택한 셀 배경색 + 글자색", {"raw": True}),
        ])
        self.group(t, "표 모양 (표 전체)", [
            ("얇은 선", lambda: h.table_look("thin"), "모든 선 얇은 검정"),
            ("겉 굵게", lambda: h.table_look("outer_thick"), "바깥선 굵게, 안쪽 얇게"),
            ("투명", lambda: h.table_look("none"), "선 모두 없애기"),
            ("위아래만", lambda: h.table_look("topbottom"), "위·아래 굵은 선만"),
            ("점선", lambda: h.table_look("dot"), "바깥선 점선"),
            ("엑셀표 정리", lambda: h.table_look("excel"), "엑셀에서 붙인 표의 꾸밈 지우고 기본 선"),
            ("3D", lambda: h.table_look("3d"), "위·아래 얇게, 좌우 굵게"),
            ("겉 검정", lambda: h.table_look("black"), "바깥선 굵은 검정"),
            ("겉 파랑", lambda: h.table_look("blue"), "바깥선 굵은 파랑"),
            ("겉 빨강", lambda: h.table_look("red"), "바깥선 굵은 빨강"),
        ], cols=5)
        self.group(t, "행·열", [
            ("아래 행+", lambda: h.run("TableInsertLowerRow"), "아래에 행 추가"),
            ("행 삭제", lambda: h.run("TableDeleteRow"), "행 삭제"),
            ("왼쪽 열+", lambda: h.run("TableInsertLeftColumn"), "왼쪽에 열 추가"),
            ("오른쪽 열+", lambda: h.run("TableInsertRightColumn"), "오른쪽에 열 추가"),
            ("열 삭제", lambda: h.run("TableDeleteColumn"), "열 삭제"),
        ], cols=5)
        self.group(t, "셀", [
            ("나누기", h.split_cell, "선택한 셀을 둘로"),
            ("합치기", lambda: h.run("TableMergeCell"), "선택한 셀 합치기"),
            ("굵게 합치기", h.merge_thick, "합치고 바깥선 굵게"),
            ("너비 같게", lambda: h.run("TableDistributeCellWidth"), "선택한 셀 너비 똑같이"),
            ("높이 같게", lambda: h.run("TableDistributeCellHeight"), "선택한 셀 높이 똑같이"),
            ("크기 복사", h.cell_size_copy, "커서 셀의 높이·너비 기억"),
            ("높이 붙이기", lambda: h.cell_size_paste("height"), "기억한 높이를 선택한 셀에"),
            ("너비 붙이기", lambda: h.cell_size_paste("width"), "기억한 너비를 선택한 셀에"),
            ("여백 0", h.cell_margin_zero, "셀 안쪽 여백 없애기"),
            ("보호 해제", h.cell_unprotect, "표 전체 셀 보호 풀기"),
        ], cols=5)
        self.group(t, "셀 정렬", [
            ("위", lambda: h.cell_valign("top"), "세로 위"),
            ("가운데", lambda: h.cell_valign("mid"), "세로 가운데"),
            ("아래", lambda: h.cell_valign("bot"), "세로 아래"),
            ("한 줄로", lambda: h.cell_one_line(True), "글이 길어도 한 줄로"),
            ("한 줄 해제", lambda: h.cell_one_line(False), "한 줄로 풀기"),
        ], cols=5)
        self.group(t, "계산·단위", [
            ("합계", lambda: h.run("TableFormulaSumAuto"), "자동 합계 계산식"),
            ("곱", lambda: h.run("TableFormulaProAuto"), "자동 곱 계산식"),
            ("평균", lambda: h.run("TableFormulaAvgAuto"), "자동 평균 계산식"),
            ("자동 채우기", lambda: h.run("TableAutoFill"), "1, 2, 3… 규칙대로 채우기"),
            ("가로 합", lambda: h.run("TableFormulaSumHor"), "가로 합계"),
            ("세로 합", lambda: h.run("TableFormulaSumVer"), "세로 합계"),
            ("퍼센트", h.cells_percent, "선택한 셀 값마다 비율 (25%) 덧붙이기"),
            ("번호 매기기", h.cells_number, "선택한 셀에 1, 2, 3…"),
            ("대량 계산 ▸", self.dlg_mass, "선택한 셀에 같은 값을 한꺼번에 + − × ÷", {"raw": True}),
            ("원", lambda: h.transform(lambda s: logic.unit_convert(s, "원"), per_line=False), "콤마 붙인 원 단위로"),
            ("천원", lambda: h.transform(lambda s: logic.unit_convert(s, "천원"), per_line=False), "÷1,000"),
            ("백만원", lambda: h.transform(lambda s: logic.unit_convert(s, "백만원"), per_line=False), "÷1,000,000"),
            ("억원", lambda: h.transform(lambda s: logic.unit_convert(s, "억원"), per_line=False), "÷100,000,000"),
            ("(단위:원)", lambda: h.caption("(단위:원)"), "표 위 오른쪽에 단위 표시"),
            ("기준일", lambda: h.caption("({} 기준)".format(logic.today_text())), "표 위 오른쪽에 기준일"),
            ("표시 지우기", lambda: h.run("ShapeObjDetachCaption"), "표 위 표시 지우기"),
        ], cols=5)
        self.group(t, "내용·변환", [
            ("괄호 지우기", lambda: h.transform(logic.remove_paren), "괄호와 괄호 속 글 지우기"),
            ("괄호 안만", lambda: h.transform(logic.paren_inside), "괄호 속 글만 남기기"),
            ("숫자만", lambda: h.transform(logic.numbers_only), "숫자 말고 다 지우기"),
            ("섞기", h.cells_shuffle, "선택한 셀 순서 무작위로"),
            ("정렬 ▸", self.dlg_sort, "선택한 셀 가나다순·숫자순", {"raw": True}),
            ("표→글", h.table_to_text, "표를 '항목 : 내용' 글로"),
            ("글→표", h.text_to_table, "탭으로 나뉜 글을 표로"),
            ("행·열 뒤집기", h.table_swap, "가로줄과 세로칸 맞바꿈"),
            ("글자처럼", h.table_as_char, "표를 글자처럼 취급 (위치 고정)"),
            ("사진(배경)", lambda: self.pick_pictures(True), "셀 배경으로 사진", {"raw": True}),
            ("사진(비율)", lambda: self.pick_pictures(False), "셀에 비율 맞춰 사진", {"raw": True}),
        ], cols=5)

    def _tab4(self, t):          # 정리
        h = self.hwp
        self.group(t, "줄 정리 (글이나 셀을 선택한 뒤)", [
            ("빈 줄 지우기", lambda: h.transform(logic.clean_enters, per_line=False), "빈 줄 모두 지우기"),
            ("띄어쓰기 정리", lambda: h.transform(logic.clean_spaces, per_line=False), "겹친 띄어쓰기를 한 칸으로"),
            ("맨앞 글자", lambda: h.transform(logic.cut_first_char), "줄마다 맨 앞 한 글자 지우기"),
            ("맨앞 단어", lambda: h.transform(logic.cut_first_word), "줄마다 첫 단어 지우기"),
            ("맨뒤 글자", lambda: h.transform(logic.cut_last_char), "줄마다 맨 뒤 한 글자 지우기"),
            ("맨뒤 단어", lambda: h.transform(logic.cut_last_word), "줄마다 마지막 단어 지우기"),
            ("앞뒤 붙이기 ▸", self.dlg_around, "줄(셀)마다 앞·뒤에 글자 붙이기·지우기", {"raw": True}),
            ("바꾸기 ▸", self.dlg_replace, "선택 범위 안에서만 3쌍까지 바꾸기", {"raw": True}),
        ])
        self.group(t, "정렬", [
            ("가나다순", lambda: h.do_sort_lines("asc"), "선택한 줄 가나다순"),
            ("역순", lambda: h.do_sort_lines("desc"), "선택한 줄 역순"),
            ("짧은 순", lambda: h.do_sort_lines("short"), "글자 수 짧은 순"),
        ], cols=3)
        self.group(t, "숫자·금액", [
            ("금액 한글화", lambda: h.transform(logic.amount_text, per_line=False), "1000000 → 금1,000,000원(금일백만원)"),
            ("콤마 넣기", lambda: h.transform(logic.add_commas, per_line=False), "천 단위 콤마"),
            ("콤마 빼기", lambda: h.transform(logic.remove_commas, per_line=False), "콤마 없애기"),
            ("계산", h.do_calc, "선택한 식을 계산 (더하기·곱하기 한글도 됨)"),
            ("금액 비율 ▸", self.dlg_ratio, "금액 여러 개의 비율(%)", {"raw": True}),
        ], cols=5)
        self.group(t, "주민번호·전화·나이·기간", [
            ("주민→생년월일", lambda: h.transform(logic.rrn_to_birth, per_line=False), "970929-1… → 1997. 9. 29.", {"font": FONT_S}),
            ("주민 가리기", lambda: h.transform(logic.rrn_mask, per_line=False), "970929-1******"),
            ("전화번호 정리", self.phone_tidy, "01012345678 → 010-1234-5678 (블록을 잡으면 그 안, 없으면 문서 전체 · 표 안 포함)"),
            ("나이", lambda: h.transform(lambda s: "{} ({})".format(s.strip(), logic.age_of(s)), per_line=False), "만 나이 덧붙이기"),
            ("개월", lambda: h.transform(lambda s: "{} ({})".format(s.strip(), logic.months_between(s)), per_line=False), "기간의 개월 수 덧붙이기"),
        ], cols=5)
        self.group(t, "형광펜", [
            ("노랑", lambda: h.do_markpen((255, 215, 0)), "형광펜", {"bg": "#ffe680"}),
            ("주황", lambda: h.do_markpen((255, 132, 58)), "형광펜", {"bg": "#ffc29a"}),
            ("초록", lambda: h.do_markpen((105, 216, 173)), "형광펜", {"bg": "#b4ecd6"}),
            ("지우기", lambda: h.do_markpen(None), "형광펜 지우기"),
        ])
        self.group(t, "변환", [
            ("마크다운→한글", h.do_markdown, "ChatGPT·Claude 글을 보고서 서식으로"),
            ("마크다운 설명", lambda: messagebox.showinfo("마크다운 → 한글", MARKDOWN_HELP, parent=self.root), "사용법", {"raw": True}),
            ("빈 줄 좁히기", h.do_small_line, "선택한 빈 줄을 3pt로"),
        ], cols=3)
        self.group(t, "날짜", [
            ("오늘 날짜", lambda: h.do_insert_text(logic.today_text()), "2026. 10. 30."),
            ("오늘(요일)", lambda: h.do_insert_text(logic.date_fmt(datetime.date.today(), "dotw")), "2026. 10. 30.(금)"),
            ("날짜 넣기 ▸", self.dlg_date_insert, "오늘·내일·어제·기간·지금 시각", {"raw": True}),
            ("날짜 바꾸기 ▸", self.dlg_date_convert, "선택한 날짜 형식 바꾸기 (글·셀)", {"raw": True}),
            ("날짜 계산기 ▸", self.dlg_date_calc, "두 날짜 사이 일수, ○일 뒤 날짜", {"raw": True}),
        ], cols=5)

    def _tab5(self, t):          # 이동
        h = self.hwp
        self.group(t, "페이지", [
            ("처음", lambda: h.go("top"), "문서 처음"),
            ("끝", lambda: h.go("end"), "문서 끝"),
            ("위", lambda: h.go("up"), "한 쪽 위"),
            ("아래", lambda: h.go("down"), "한 쪽 아래"),
            ("위 5쪽", lambda: h.go("up5"), "다섯 쪽 위"),
            ("아래 5쪽", lambda: h.go("down5"), "다섯 쪽 아래"),
        ], cols=6)
        self.group(t, "찾아가기", [
            ("빨간 글자 ↓", lambda: h.find_color((255, 0, 0), True), "다음 빨간 글자", {"fg": "#d00000"}),
            ("빨간 글자 ↑", lambda: h.find_color((255, 0, 0), False), "이전 빨간 글자", {"fg": "#d00000"}),
            ("파란 글자 ↓", lambda: h.find_color((0, 0, 255), True), "다음 파란 글자", {"fg": "#0000d0"}),
            ("파란 글자 ↑", lambda: h.find_color((0, 0, 255), False), "이전 파란 글자", {"fg": "#0000d0"}),
            ("검정 글자 ↑", lambda: h.find_color((0, 0, 0), False), "이전 검정 글자"),
            ("→ 빨강", lambda: h.char_shape(color=(255, 0, 0)), "찾은 글자를 빨강으로", {"fg": "#d00000"}),
            ("→ 파랑", lambda: h.char_shape(color=(0, 0, 255)), "찾은 글자를 파랑으로", {"fg": "#0000d0"}),
            ("→ 검정", lambda: h.char_shape(color=(0, 0, 0)), "찾은 글자를 검정으로"),
            ("숫자 ↓", lambda: h.find_regex("[0-9]+", True), "다음 숫자"),
            ("숫자 ↑", lambda: h.find_regex("[0-9]+", False), "이전 숫자"),
            ("날짜 ↓", lambda: h.find_regex(r"[0-9]+\.\s*[0-9]+\.\s*[0-9]+\.", True), "다음 날짜"),
            ("날짜 ↑", lambda: h.find_regex(r"[0-9]+\.\s*[0-9]+\.\s*[0-9]+\.", False), "이전 날짜"),
        ])
        self.group(t, "쪽번호", [
            ("쪽번호 넣기", h.page_number, "아래 가운데 (문서규칙 제18조)"),
            ("쪽번호 지우기", h.page_number_clear, "넣은 쪽번호 모두 지우기"),
            ("이 쪽 숨기기", lambda: h.page_hide(True), "이 쪽만 쪽번호 감추기 (표지 등)"),
            ("이 쪽 보이기", lambda: h.page_hide(False), "다시 보이기"),
            ("1부터 새로", lambda: h.page_new_number(1), "이 쪽부터 1로 (별첨 따로 매길 때)"),
            ("이어서 ▸", self.dlg_page_number, "정한 번호부터 이어서", {"raw": True}),
        ], cols=3)

    def _tab6(self, t):          # 편리
        h = self.hwp
        self.group(t, "문서 만들기", [
            ("메일머지 ▸", self.dlg_mailmerge, "필드1~20 자리를 심어 명단으로 여러 장 만들기", {"raw": True}),
            ("목차 만들기 ▸", self.dlg_toc, "정한 크기 이상인 제목 줄로 목차", {"raw": True}),
            ("참석자 명단", h.do_roster_table, "연번·소속·직위·성명·비고 표 (인천상의 표 모양)"),
        ], cols=3)
        self.group(t, "다듬기", [
            ("공문 언어 순화 ▸", self.dlg_purify, "행정 용어를 찾아 쉬운 말로 바꾸기", {"raw": True}),
            ("문단 스타일 지우기", h.clear_para_styles, "문서 전체 문단 스타일을 바탕글로", {"font": FONT_S}),
            ("메모 ▸", self.dlg_memo, "메모 넣기·보기·지우기", {"raw": True}),
        ], cols=3)
        self.group(t, "저장·기타", [
            ("용량 줄여 저장", h.save_small, "그림 용량 줄여서 저장 (메일 첨부용)"),
            ("맨 위에 쪽 추가", h.add_page_top, "문서 맨 앞에 빈 쪽 추가"),
            ("업데이트 확인", lambda: self.check_update(manual=True), "새 버전이 있는지 확인하고 받기 (지금 버전 {})".format(VERSION), {"raw": True}),
        ], cols=3)

    def _tab7(self, t):          # 인천광역시
        h = self.hwp
        tk.Label(t, text="인천광역시 보고서 품질향상 매뉴얼 양식 그대로 (인천시에 내는 문서용)", font=FONT_S,
                 bg=SHELL, fg=MUTED).pack(anchor="w", padx=2, pady=(0, 4))
        self.group(t, "보고서 틀", [
            ("표준", lambda: h.icn_frame("standard"), "표지 + 1. 추진배경 ~ 5. 행정사항 + 참고자료"),
            ("정책", lambda: h.icn_frame("policy"), "사업개요 / 쟁점 / 문제점 분석 / 대책 및 추진계획"),
            ("상황", lambda: h.icn_frame("status"), "사업개요 / 현황(추진경과)"),
            ("검토", lambda: h.icn_frame("review"), "사업개요 / 추진배경 / 검토내용(1안·2안) / 향후계획"),
            ("회의개최", lambda: h.icn_frame("meet_plan"), "회의개요 / 안건 / 진행순서 표 / 행정사항 / 붙임"),
            ("회의결과", lambda: h.icn_frame("meet_result"), "회의개요 / 회의결과 / 향후계획 / 붙임 회의록"),
            ("행사", lambda: h.icn_frame("event"), "행사목적 / 행사개요 / 행사내용 / 진행순서 표"),
        ])
        self.group(t, "양식 열기", [
            ("업무보고", lambda: self.open_icn("icn_report.hwp", "인천시_업무보고"), "인천시 업무보고 양식"),
            ("업무보고2", lambda: self.open_icn("icn_report2.hwp", "인천시_업무보고2"), "인천시 업무보고 양식 2"),
            ("업무보고 제목", lambda: self.open_icn("icn_report_title.hwp", "인천시_업무보고제목"), "업무보고 제목 양식", {"font": FONT_S}),
            ("종합보고", lambda: self.open_icn("icn_total.hwp", "인천시_종합보고"), "종합보고 양식"),
            ("참석명단", lambda: self.open_icn("icn_roster.hwp", "인천시_참석명단"), "참석명단 양식"),
        ])
        self.group(t, "부품", [
            ("보고서 제목", h.icn_title, "연한 바다색 제목 상자, HY헤드라인M 24pt"),
            ("대제목", h.icn_big_title, "표지용 큰 제목 (HY헤드라인M 32pt)"),
            ("요지", h.icn_summary, "◇ 요지 상자"),
            ("점선 박스", h.icn_dot_box, "보고 목적 점선 상자 (중고딕 15pt)"),
            ("참고", h.icn_ref, "참고 1 + 참고자료"),
            ("진행순서 표", h.icn_order_table, "시간 · 내용 · 비고"),
        ])
        self.group(t, "기호", [
            ("□ 업무보고", lambda: h.icn_bullet("box"), "HY헤드라인M 16pt, 180%"),
            ("요지 □", lambda: h.icn_bullet("y_box"), "요지용 □"),
            ("요지 ○", lambda: h.icn_bullet("y_circle"), "요지용 ○"),
            ("요지 -", lambda: h.icn_bullet("y_bar"), "요지용 -"),
            ("18pt 점", lambda: h.icn_bullet("dot18"), "휴먼명조 18pt 굵게 '. '"),
        ], cols=5)

    # ---------------- 내 정보 (사용자 등록 · 설정) ----------------
    PHONE_HEAD = "032-810-"
    MAIL_TAIL = "@incham.net"

    def profile_values(self):
        return dict(self.me or {})

    def save_me(self, d):
        self.me = dict(d)
        styles.save_profile(self.me)
        try:
            self.hello.config(text=greeting(self.me))
        except Exception:
            pass

    def _me_form(self, parent, data, bg="white", on_change=None, on_layout=None):
        if UI_OK:
            return self._me_form_ctk(parent, data, bg, on_change, on_layout)
        return self._me_form_tk(parent, data, bg, on_change, on_layout)

    def _me_form_tk(self, parent, data, bg="white", on_change=None, on_layout=None):
        """소속·직위(고르기) · 이름 · 전화(내선 4자리) · 이메일(아이디) 칸.
        돌려줌: (값 읽기 함수, 이름 칸, 이름 아래 안내 글)"""
        data = data or {}
        lab = dict(bg=bg, fg=MUTED, font=FONT)
        rows = tk.Frame(parent, bg=bg)
        rows.grid_columnconfigure(1, weight=1)

        def label(r, text):
            tk.Label(rows, text=text, anchor="w", **lab).grid(row=r, column=0, sticky="w", padx=(0, 12), pady=4)

        label(0, "소속")
        org = ttk.Combobox(rows, values=logic.ORGS, state="readonly", font=FONT)
        org.set(logic.org_of(data))
        org.grid(row=0, column=1, sticky="ew", pady=4, ipady=2)

        dlab = tk.Label(rows, text="부서", anchor="w", **lab)
        dlab.grid(row=1, column=0, sticky="w", padx=(0, 12), pady=4)
        dept = ttk.Combobox(rows, values=logic.DEPTS, state="readonly", font=FONT)
        if data.get("dept") in logic.DEPTS:
            dept.set(data["dept"])
        dept.grid(row=1, column=1, sticky="ew", pady=4, ipady=2)

        label(6, "직위")
        own = "직접 입력"
        title = ttk.Combobox(rows, state="readonly", font=FONT)
        t0 = (data.get("title") or "").strip()

        def positions():
            return logic.POSITIONS_BY_ORG.get(org.get(), logic.POSITIONS)

        def pick_title(e=None):
            if title.get() == own:
                title.configure(state="normal")
                title.set("")
                title.focus_set()
            elif title.get() in positions():
                title.configure(state="readonly")
        title.bind("<<ComboboxSelected>>", pick_title)
        title.grid(row=6, column=1, sticky="ew", pady=4, ipady=2)

        def pick_org(e=None, first=False):
            kcci = org.get() == logic.ORG_KCCI
            for wdg in (dlab, dept):          # 부서는 인천상공회의소만
                if kcci:
                    wdg.grid()
                else:
                    wdg.grid_remove()
            pos = positions()
            title.configure(values=pos + [own])
            cur = t0 if first else title.get().strip()
            if cur in pos:
                title.configure(state="readonly")
                title.set(cur)
            elif first and cur:
                title.configure(state="normal")
                title.set(cur)
            else:
                title.configure(state="readonly")
                title.set("")
        org.bind("<<ComboboxSelected>>", lambda e: (pick_org(), on_layout and on_layout()))
        pick_org(first=True)

        label(7, "이름")
        name_var = tk.StringVar(value=data.get("name", ""))
        name = tk.Entry(rows, font=FONT, textvariable=name_var)
        name._var = name_var
        name.grid(row=7, column=1, sticky="ew", pady=(4, 0), ipady=3)
        err = tk.Label(rows, text="", bg=bg, fg="#d93636", font=FONT_S, anchor="w")
        err.grid(row=8, column=1, sticky="w")

        label(9, "전화")
        pf = tk.Frame(rows, bg=bg)
        pf.grid(row=9, column=1, sticky="ew", pady=4)
        tk.Label(pf, text=self.PHONE_HEAD, bg=bg, fg=TEXT, font=FONT).pack(side="left")
        phone = tk.Entry(pf, font=FONT, width=8)
        p0 = (data.get("phone") or "").strip()
        phone.insert(0, p0[len(self.PHONE_HEAD):] if p0.startswith(self.PHONE_HEAD) else p0)
        phone.pack(side="left", ipady=3)
        tk.Label(pf, text="내선 4자리", bg=bg, fg=MUTED, font=FONT_S).pack(side="left", padx=6)

        label(10, "이메일")
        mf = tk.Frame(rows, bg=bg)
        mf.grid(row=10, column=1, sticky="ew", pady=4)
        mail = tk.Entry(mf, font=FONT, width=14)
        m0 = (data.get("email") or "").strip()
        mail.insert(0, m0[:-len(self.MAIL_TAIL)] if m0.endswith(self.MAIL_TAIL) else m0)
        mail.pack(side="left", fill="x", expand=True, ipady=3)
        tk.Label(mf, text=self.MAIL_TAIL, bg=bg, fg=TEXT, font=FONT).pack(side="left", padx=(2, 0))

        def values():
            p = re.sub(r"\D", "", phone.get())
            if len(p) == 4:
                p = self.PHONE_HEAD + p
            elif p:
                p = logic.fmt_phone(p)
            m = mail.get().strip()
            if m and "@" not in m:
                m += self.MAIL_TAIL
            t = title.get().strip()
            o_ = org.get().strip()
            d = dept.get().strip() if o_ == logic.ORG_KCCI else o_     # 양식 소속 칸: 상의는 부서, 그 밖은 기관 이름
            return {"org": o_, "dept": d, "title": "" if t == own else t, "name": name.get().strip(),
                    "phone": p, "email": m}

        if on_change:                      # 한글 입력기로 쳐도 바로 반영되게 글자 변화로 확인
            name_var.trace_add("write", lambda *a: on_change())
        return rows, values, name, err

    def toast(self, text, parent=None):
        """아래쪽에 잠깐 떴다 사라지는 알림"""
        base = parent or self.root
        try:
            w = tk.Toplevel(base)
            w.overrideredirect(True)
            w.attributes("-topmost", True)
            tk.Label(w, text="  ✓  " + text + "  ", bg="#2f3237", fg="white", font=FONT_B, padx=10, pady=7).pack()
            w.update_idletasks()
            x = base.winfo_rootx() + (base.winfo_width() - w.winfo_reqwidth()) // 2
            y = base.winfo_rooty() + base.winfo_height() - w.winfo_reqheight() - 40
            w.geometry("+{}+{}".format(max(0, x), max(0, y)))
            w.after(1800, w.destroy)
        except Exception:
            pass

    def maybe_signup(self):
        """처음 켰을 때(이름이 없을 때) 사용자 등록 창"""
        if not (self.me or {}).get("name"):
            self.dlg_signup()

    def dlg_signup(self):
        W = px(380)
        w = self._upd_window("사용자 등록")
        self._upd_header(w, 150, "사용자 등록", icon=48, W=W)
        body = tk.Frame(w, bg="white", padx=28, pady=14)
        body.pack(fill="both")
        tk.Label(body, text="인천상의 오피스를 쓰기 전에 한 번만 등록해 주세요.\n양식의 담당자·연락처 칸에 자동으로 들어갑니다.",
                 bg="white", fg=MUTED, font=uf(9), justify="center").pack(pady=(0, 10))
        def relayout():
            w.update_idletasks()
            w.geometry("{}x{}".format(W, w.winfo_reqheight()))
        form, values, name, err = self._me_form(body, self.me, on_change=lambda: check(), on_layout=relayout)
        form.pack(fill="x")

        def check():
            ok = bool(name.get().strip())
            btn.enabled = ok
            btn.config(bg=NAVY if ok else "#c9ced8", cursor="hand2" if ok else "arrow")
            if ok:
                err.config(text="")
            return ok

        def done():
            if not check():
                err.config(text="이름을 입력해 주세요")
                name.focus_set()
                return
            self.save_me(values())
            w.destroy()
            self.toast("등록되었습니다. {}님, 반갑습니다".format(self.me.get("name", "")))

        tk.Frame(body, bg="white", height=10).pack()
        btn = RoundButton(body, "등록하고 시작", lambda: done())
        btn.pack(fill="x")
        later = self._upd_button(body, "나중에 하기", w.destroy, primary=False)
        later.pack(pady=(8, 0))
        tk.Label(body, text="등록한 정보는 [⚙ 설정] → 내 정보에서 바꿀 수 있습니다", bg="white", fg=MUTED,
                 font=uf(8)).pack(pady=(6, 0))
        w.bind("<Return>", lambda e: done())
        self._upd_center(w, W)
        check()
        name.focus_set()
        try:
            w.grab_set()
        except Exception:
            pass

    def ask_xmas(self):
        if not (self.me or {}).get("name"):          # 사용자 등록 먼저
            return
        st = self.store
        st["xmas_asked"] = datetime.date.today().year
        styles.save(st)
        if self.ask("크리스마스 테마로 바꿀까요?", "12월 한정 크리스마스 테마입니다. 트리·눈사람 장식과 내리는 눈이 함께 나옵니다.\n"
                    "12월 26일이 되면 원래 테마로 돌아갑니다. (설정 → 화면에서 언제든 바꿀 수 있음)",
                    yes="바꿔 볼게요", no="괜찮아요"):
            st["xmas_prev"] = st.get("theme") if st.get("theme") in THEMES else "남색"
            st["xmas_auto"] = True
            st["theme"] = "크리스마스"
            styles.save(st)
            self.restart_app()

    def restart_app(self):
        self.save_pos()
        try:
            import subprocess
            subprocess.Popen([sys.executable, os.path.join(APP, "main.py")], cwd=os.path.dirname(APP))
        except Exception:
            log("다시 켜기 실패\n" + traceback.format_exc())
            self.notice("다시 켜 주세요", "프로그램을 닫았다가 다시 켜 주세요.")
            return
        self.root.destroy()

    VIEW_KEYS = ("theme", "big_font", "start_tab", "hidden_tabs", "hidden_groups", "auto_update", "topmost",
                 "show_tips", "remember_pos", "win_pos", "launch_hwp", "edge")

    def dlg_settings(self):
        if getattr(self, "_set_win", None) is not None and self._set_win.winfo_exists():
            self._set_win.lift()
            return
        if UI_OK:
            return self._dlg_settings_ctk()
        self.build_all()
        st = self.store
        w = tk.Toplevel(self.root)
        self._set_win = w
        w.title("설정")
        w.configure(bg=SHELL)
        w.resizable(False, False)
        w.attributes("-topmost", True)
        w.transient(self.root)
        try:
            w.iconbitmap(os.path.join(APP, "assets", "icon_kcci.ico"))
        except Exception:
            pass
        nb = ttk.Notebook(w)
        nb.pack(fill="both", expand=True, padx=10, pady=(10, 0))

        def page(title):
            f = tk.Frame(nb, bg=BG, padx=16, pady=12)
            nb.add(f, text=title)
            return f

        # --- 내 정보 ---
        p = page("내 정보")
        tk.Label(p, text="양식의 담당자·연락처 칸에 자동으로 들어갑니다", bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(0, 6))
        form, values, name, err = self._me_form(p, self.me, bg=BG)
        form.pack(fill="x")

        def save_profile():
            v = values()
            if not v["name"]:
                err.config(text="이름을 입력해 주세요")
                name.focus_set()
                return
            err.config(text="")
            self.save_me(v)
            self.toast("내 정보를 저장했습니다", parent=w)
        tk.Button(p, text="저장", font=FONT_B, bg=PRIMARY_BG, padx=14, command=save_profile).pack(anchor="e", pady=(10, 0))

        # --- 화면 ---
        p = page("화면")
        theme = tk.StringVar(value=st.get("theme") if st.get("theme") in THEMES else "남색")
        tk.Label(p, text="테마", bg=BG, fg=NAVY, font=FONT_B).pack(anchor="w")
        tf = tk.Frame(p, bg=BG)
        tf.pack(fill="x", pady=(2, 10))
        for i, (key, th) in enumerate(THEMES.items()):
            cell = tk.Frame(tf, bg=BG)
            cell.grid(row=i // 3, column=i % 3, sticky="w", padx=(0, 14), pady=3)
            cv = tk.Canvas(cell, width=46, height=18, highlightthickness=1, highlightbackground=th["LINE"], bd=0, bg=th["SHELL"])
            cv.create_rectangle(4, 4, 22, 14, fill=th["NAVY"], outline="")
            cv.create_rectangle(26, 4, 42, 14, fill=th["BG"], outline=th["BTN_LINE"])
            cv.pack(side="left", padx=(0, 6))
            rb = tk.Radiobutton(cell, text=THEME_NAMES[key], value=key, variable=theme, bg=BG, fg=TEXT, font=FONT,
                                activebackground=BG, selectcolor="white", highlightthickness=0, cursor="hand2")
            rb.pack(side="left")
            cv.bind("<Button-1>", lambda e, k=key: theme.set(k))
        tk.Label(p, text="글자 크기", bg=BG, fg=NAVY, font=FONT_B).pack(anchor="w")
        big = tk.IntVar(value=1 if st.get("big_font") else 0)
        ff = tk.Frame(p, bg=BG)
        ff.pack(fill="x", pady=(2, 10))
        for v, t_ in ((0, "보통"), (1, "크게")):
            tk.Radiobutton(ff, text=t_, value=v, variable=big, bg=BG, fg=TEXT, font=FONT, activebackground=BG,
                           selectcolor="white", highlightthickness=0, cursor="hand2").pack(side="left", padx=(0, 16))
        tk.Label(p, text="처음 열 탭", bg=BG, fg=NAVY, font=FONT_B).pack(anchor="w")
        names = list(self.tab_frames)
        start = ttk.Combobox(p, values=names, state="readonly", font=FONT, width=16)
        start.set(st.get("start_tab") if st.get("start_tab") in names else self.TAB_NAMES[0])
        start.pack(anchor="w", pady=(2, 4), ipady=2)
        tk.Label(p, text="화면 설정은 [적용하고 다시 켜기]를 누르면 바뀝니다", bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(6, 0))

        # --- 탭·묶음 ---
        p = page("탭·묶음")
        tk.Label(p, text="체크를 끄면 그 탭·묶음이 화면에서 숨겨집니다 (언제든 다시 켤 수 있음)", bg=BG, fg=MUTED,
                 font=FONT_S).pack(anchor="w", pady=(0, 4))
        outer = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=LINE)
        outer.pack(fill="both", expand=True)
        cv = tk.Canvas(outer, bg=BG, highlightthickness=0, bd=0, height=300, width=330)
        sbar = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
        inner = tk.Frame(cv, bg=BG)
        cv.create_window(0, 0, window=inner, anchor="nw")
        cv.configure(yscrollcommand=sbar.set)
        cv.pack(side="left", fill="both", expand=True)
        sbar.pack(side="left", fill="y")
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", lambda ev: cv.yview_scroll(-1 if ev.delta > 0 else 1, "units")))
        cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))
        hid_t = set(st.get("hidden_tabs", []))
        hid_g = st.get("hidden_groups", {})
        tvars, gvars = {}, {}
        for n in names:
            tv = tk.BooleanVar(value=n not in hid_t)
            tvars[n] = tv
            tk.Checkbutton(inner, text=n + " 탭", variable=tv, bg=BG, font=FONT_B, fg=NAVY).pack(anchor="w", padx=6, pady=(6, 0))
            for g in self.group_reg.get(n, []):
                gv = tk.BooleanVar(value=g not in hid_g.get(n, []))
                gvars[(n, g)] = gv
                tk.Checkbutton(inner, text=self.group_name(g), variable=gv, bg=BG, font=FONT).pack(anchor="w", padx=(28, 6))

        # --- 기타 ---
        p = page("기타")
        auto = tk.BooleanVar(value=st.get("auto_update", True))
        tk.Checkbutton(p, text="켤 때 새 버전 자동 확인 (업데이트 알림)", variable=auto, bg=BG, font=FONT).pack(anchor="w")
        tk.Button(p, text="지금 업데이트 확인", font=FONT, bg="white", padx=8,
                  command=lambda: self.check_update(manual=True)).pack(anchor="w", pady=(6, 16))
        tk.Label(p, text="처음 상태로", bg=BG, fg=NAVY, font=FONT_B).pack(anchor="w")
        tk.Label(p, text="테마·글자 크기·처음 열 탭·숨긴 탭과 묶음·접은 묶음을 처음 상태로 되돌립니다.\n내 정보와 내 서식은 지우지 않습니다.",
                 bg=BG, fg=MUTED, font=FONT_S, justify="left").pack(anchor="w", pady=(2, 6))

        def reset():
            if not self.ask("처음 상태로 되돌릴까요?", "화면 설정을 처음 상태로 되돌리고 프로그램을 다시 켭니다.\n내 정보·내 서식은 그대로 둡니다.", parent=w):
                return
            for k in self.VIEW_KEYS + ("folded",):
                st.pop(k, None)
            styles.save(st)
            self.restart_app()
        tk.Button(p, text="처음 상태로", font=FONT, bg="white", padx=8, command=reset).pack(anchor="w")
        tk.Label(p, text="인천상의 오피스 " + VERSION, bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(18, 0))

        # --- 아래 버튼 ---
        def collect():
            ht = [n for n, v in tvars.items() if not v.get()]
            if len(ht) == len(names):
                return None
            hg = {}
            for (n, g), v in gvars.items():
                if not v.get():
                    hg.setdefault(n, []).append(g)
            return {"theme": theme.get(), "big_font": bool(big.get()), "start_tab": start.get(),
                    "hidden_tabs": ht, "hidden_groups": hg, "auto_update": bool(auto.get())}

        def current():
            return {"theme": st.get("theme") if st.get("theme") in THEMES else "남색", "big_font": bool(st.get("big_font")),
                    "start_tab": st.get("start_tab") if st.get("start_tab") in names else self.TAB_NAMES[0],
                    "hidden_tabs": list(st.get("hidden_tabs", [])),
                    "hidden_groups": {k: v for k, v in st.get("hidden_groups", {}).items() if v},
                    "auto_update": st.get("auto_update", True)}

        def apply():
            new = collect()
            if new is None:
                self.notice("탭을 하나 이상 켜 주세요", "모든 탭을 숨길 수는 없습니다.", ok=False, parent=w)
                return
            old = current()
            if new == old:
                w.destroy()
                return
            need_restart = any(new[k] != old[k] for k in new if k != "auto_update")
            st.update(new)
            styles.save(st)
            if need_restart:
                self.restart_app()
            else:
                w.destroy()
                self.toast("설정을 저장했습니다")

        bar = tk.Frame(w, bg=SHELL)
        bar.pack(fill="x", padx=10, pady=10)
        tk.Button(bar, text="적용하고 다시 켜기", font=FONT_B, bg=PRIMARY_BG, padx=12, command=apply).pack(side="right")
        tk.Button(bar, text="닫기", font=FONT, bg="white", padx=12, command=w.destroy).pack(side="right", padx=6)
        w.update_idletasks()
        x = self.root.winfo_rootx() + 20
        y = self.root.winfo_rooty() + 60
        w.geometry("+{}+{}".format(max(0, x), max(0, y)))

    # ---- 둥근 입력 부품 (부품 묶음이 있을 때) ----
    @staticmethod
    def cf(font):
        """둥근 부품용 글꼴: 그 부품은 크기를 화소로 받으므로 pt → 화소(×4/3)로 바꿔 줌."""
        f = list(font)
        f[1] = int(round(f[1] * 4 / 3))
        return tuple(f)

    def _field_kw(self):
        return dict(fg_color=SHELL, border_width=0, corner_radius=9, text_color=TEXT, font=self.cf(FONT), height=34)

    def c_select(self, parent, values, command=None, width=200):
        """둥근 셀렉트 (누르면 목록)."""
        return ui.ctk.CTkOptionMenu(parent, values=values or [""], command=command, width=width, height=34,
                                    corner_radius=9, fg_color=SHELL, button_color=SHELL, button_hover_color=HOVER,
                                    text_color=TEXT, font=self.cf(FONT), dropdown_font=self.cf(FONT), dropdown_fg_color="white",
                                    dropdown_hover_color=HOVER, dropdown_text_color=TEXT, anchor="w",
                                    dynamic_resizing=False)

    def c_entry(self, parent, width=200, **kw):
        k = self._field_kw()
        k.update(kw)
        e = ui.ctk.CTkEntry(parent, width=width, placeholder_text_color=MUTED, **k)
        try:
            e._entry.configure(highlightthickness=0)       # 이 프로그램의 입력칸 테두리 설정이 안쪽에 끼지 않게
        except Exception:
            pass
        return e

    SW_OFF = "#cfd5de"

    def c_switch(self, parent, text, var, font=None, on_toggle=None):
        """켜고 끄기 스위치 (흰 손잡이 — 켜면 테두리도 테마색). on_toggle: 바로 적용할 일."""
        sw = None

        def paint():
            if on_toggle:
                on_toggle()
            sw.configure(border_color=NAVY if var.get() else self.SW_OFF)
        sw = ui.ctk.CTkSwitch(parent, text=text, variable=var, onvalue=True, offvalue=False, font=self.cf(font or FONT),
                              text_color=TEXT, progress_color=NAVY, fg_color=self.SW_OFF, button_color="white",
                              button_hover_color="white", border_width=3,
                              border_color=NAVY if var.get() else self.SW_OFF, command=paint)
        return sw

    def _me_form_ctk(self, parent, data, bg="white", on_change=None, on_layout=None):
        data = data or {}
        rows = tk.Frame(parent, bg=bg)
        rows.grid_columnconfigure(1, weight=1)
        lab = dict(bg=bg, fg=MUTED, font=FONT, anchor="w")
        tk.Label(rows, text="소속", **lab).grid(row=0, column=0, sticky="w", padx=(0, 12), pady=4)
        org = self.c_select(rows, logic.ORGS, command=lambda v: (pick_org(), on_layout and on_layout()))
        org.set(logic.org_of(data))
        org.grid(row=0, column=1, sticky="ew", pady=4)
        dlab = tk.Label(rows, text="부서", **lab)
        dlab.grid(row=1, column=0, sticky="w", padx=(0, 12), pady=4)
        dept = self.c_select(rows, logic.DEPTS)
        dept.set(data.get("dept") if data.get("dept") in logic.DEPTS else "부서를 고르세요")
        dept.grid(row=1, column=1, sticky="ew", pady=4)

        own = "직접 입력"
        tk.Label(rows, text="직위", **lab).grid(row=2, column=0, sticky="w", padx=(0, 12), pady=4)
        title = self.c_select(rows, [own], command=lambda v: pick_title())
        title.grid(row=2, column=1, sticky="ew", pady=4)
        title_own = self.c_entry(rows, placeholder_text="직위를 직접 입력")
        title_own.grid(row=3, column=1, sticky="ew", pady=(0, 4))
        t0 = (data.get("title") or "").strip()

        def positions():
            return logic.POSITIONS_BY_ORG.get(org.get(), logic.POSITIONS)

        def pick_title():
            if title.get() == own:
                title_own.grid()
                title_own.focus_set()
            else:
                title_own.grid_remove()
            on_layout and on_layout()

        def pick_org(first=False):
            kcci = org.get() == logic.ORG_KCCI
            for wdg in (dlab, dept):
                wdg.grid() if kcci else wdg.grid_remove()
            pos = positions()
            title.configure(values=pos + [own])
            cur = t0 if first else (title_own.get().strip() if title.get() == own else title.get())
            if cur in pos:
                title.set(cur)
                title_own.grid_remove()
            elif first and cur:
                title.set(own)
                title_own.delete(0, "end")
                title_own.insert(0, cur)
                title_own.grid()
            else:
                title.set("직위를 고르세요")
                title_own.grid_remove()
        pick_org(first=True)

        tk.Label(rows, text="이름", **lab).grid(row=4, column=0, sticky="w", padx=(0, 12), pady=(4, 0))
        name_var = tk.StringVar(value=data.get("name", ""))
        name = self.c_entry(rows, textvariable=name_var)
        name.grid(row=4, column=1, sticky="ew", pady=(4, 0))
        err = tk.Label(rows, text="", bg=bg, fg="#d93636", font=FONT_S, anchor="w")
        err.grid(row=5, column=1, sticky="w")

        tk.Label(rows, text="전화", **lab).grid(row=6, column=0, sticky="w", padx=(0, 12), pady=4)
        pf = tk.Frame(rows, bg=bg)
        pf.grid(row=6, column=1, sticky="ew", pady=4)
        tk.Label(pf, text=self.PHONE_HEAD, bg=bg, fg=TEXT, font=FONT).pack(side="left", padx=(2, 4))
        phone = self.c_entry(pf, width=80, placeholder_text="0000")
        p0 = (data.get("phone") or "").strip()
        v0 = p0[len(self.PHONE_HEAD):] if p0.startswith(self.PHONE_HEAD) else p0
        if v0:
            phone.insert(0, v0)
        phone.pack(side="left")
        tk.Label(pf, text="내선 4자리", bg=bg, fg=MUTED, font=FONT_S).pack(side="left", padx=8)

        tk.Label(rows, text="이메일", **lab).grid(row=7, column=0, sticky="w", padx=(0, 12), pady=4)
        mf = tk.Frame(rows, bg=bg)
        mf.grid(row=7, column=1, sticky="ew", pady=4)
        mail = self.c_entry(mf, width=120, placeholder_text="아이디")
        m0 = (data.get("email") or "").strip()
        m0 = m0[:-len(self.MAIL_TAIL)] if m0.endswith(self.MAIL_TAIL) else m0
        if m0:
            mail.insert(0, m0)
        mail.pack(side="left", fill="x", expand=True)
        tk.Label(mf, text=self.MAIL_TAIL, bg=bg, fg=TEXT, font=FONT).pack(side="left", padx=(4, 0))

        def values():
            p = re.sub(r"\D", "", phone.get())
            if len(p) == 4:
                p = self.PHONE_HEAD + p
            elif p:
                p = logic.fmt_phone(p)
            m = mail.get().strip()
            if m and "@" not in m:
                m += self.MAIL_TAIL
            t = title_own.get().strip() if title.get() == own else title.get().strip()
            if t not in positions() and title.get() != own:
                t = ""
            o_ = org.get().strip()
            dv = dept.get().strip()
            d = (dv if dv in logic.DEPTS else "") if o_ == logic.ORG_KCCI else o_
            return {"org": o_, "dept": d, "title": t, "name": name.get().strip(), "phone": p, "email": m}

        if on_change:
            name_var.trace_add("write", lambda *a: on_change())
        return rows, values, name, err

    def _dlg_settings_ctk(self):
        st = self.store
        w = tk.Toplevel(self.root)
        w.withdraw()                     # 다 만든 뒤 프로그램 옆에 보여 줌
        self._set_win = w
        w.title("설정")
        w.configure(bg=SHELL)
        w.resizable(False, False)
        w.attributes("-topmost", True)
        w.transient(self.root)
        try:
            w.iconbitmap(os.path.join(APP, "assets", "icon_kcci.ico"))
        except Exception:
            pass
        names = list(self.tab_frames)
        theme = tk.StringVar(value=st.get("theme") if st.get("theme") in THEMES else "남색")
        bigv = tk.StringVar(value="크게" if st.get("big_font") else "보통")
        startv = tk.StringVar(value=st.get("start_tab") if st.get("start_tab") in names else self.TAB_NAMES[0])
        auto = tk.BooleanVar(value=st.get("auto_update", True))
        tvars, gvars = {}, {}
        built = set()
        C = ui.ctk
        tv = C.CTkTabview(w, width=460, height=470, corner_radius=14, fg_color=BG, bg_color=SHELL, border_width=1,
                          border_color=LINE, segmented_button_fg_color=LINE, segmented_button_selected_color="white",
                          segmented_button_selected_hover_color="white", segmented_button_unselected_color=LINE,
                          segmented_button_unselected_hover_color=HOVER, text_color=NAVY)
        tv.pack(padx=12, pady=(8, 0))
        for t_ in ("내 정보", "화면", "탭·묶음", "작업", "기타"):
            tv.add(t_)
        try:
            tv._segmented_button.configure(font=self.cf(FONT_B))
        except Exception:
            pass

        def page(name, scroll=False):
            if scroll:
                f = C.CTkScrollableFrame(tv.tab(name), fg_color=BG, bg_color=BG, corner_radius=0,
                                         scrollbar_button_color=LINE, scrollbar_button_hover_color=BTN_LINE)
                f.pack(fill="both", expand=True, padx=4, pady=0)
                return f
            f = tk.Frame(tv.tab(name), bg=BG)
            f.pack(fill="both", expand=True, padx=10, pady=4)
            return f

        def note(p, text):
            tk.Label(p, text=text, bg=BG, fg=MUTED, font=FONT_S, justify="left").pack(anchor="w", padx=(46, 0), pady=(0, 4))

        def head(p, text):
            tk.Label(p, text=text, bg=BG, fg=NAVY, font=FONT_B).pack(anchor="w", pady=(6, 4))

        # 내 정보
        p = page("내 정보")
        tk.Label(p, text="양식의 담당자·연락처 칸에 자동으로 들어갑니다", bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(0, 6))
        form, values, name, err = self._me_form_ctk(p, self.me, bg=BG)
        form.pack(fill="x")

        def save_profile():
            v = values()
            if not v["name"]:
                err.config(text="이름을 입력해 주세요")
                name.focus_set()
                return
            err.config(text="")
            self.save_me(v)
            self.toast("내 정보를 저장했습니다", parent=w)
        self.rbtn(p, "저장", save_profile, primary=True, pad=18).pack(anchor="e", pady=(10, 0))

        def _pg_view():
            # 화면
            p = page("화면")
            head(p, "테마")
            tf = tk.Frame(p, bg=BG)
            tf.pack(fill="x")
            cards = {}

            def pick_theme(k):
                theme.set(k)
                for kk, b in cards.items():
                    on = kk == k
                    b.config(line=NAVY if on else LINE, bg=HOVER if on else BG, hover=HOVER)
            for i, (key, th) in enumerate(THEMES.items()):
                b = ui.RBtn(tf, text=THEME_NAMES[key].replace(" (흰색·남색)", ""), command=lambda k=key: pick_theme(k),
                            font=FONT, bg=BG, fg=TEXT, line=LINE, hover=HOVER, radius=10, border=2, dot=th["NAVY"], pad=8)
                b.grid(row=i // 4, column=i % 4, padx=2, pady=2, sticky="ew")
                cards[key] = b
            for c in range(4):
                tf.grid_columnconfigure(c, weight=1, uniform="t")
            pick_theme(theme.get())
            head(p, "글자 크기")
            big = C.CTkSegmentedButton(p, values=["보통", "크게"], variable=bigv, font=self.cf(FONT_B), height=32, corner_radius=9,
                                       fg_color=LINE, selected_color="white", selected_hover_color="white",
                                       unselected_color=LINE, unselected_hover_color=HOVER, text_color=NAVY, bg_color=BG)
            big.pack(anchor="w")
            try:
                big._buttons_dict["보통"].configure(width=90)
                big._buttons_dict["크게"].configure(width=90)
            except Exception:
                pass
            head(p, "처음 열 탭")
            start = self.c_select(p, names, width=180)
            start.configure(variable=startv)
            start.pack(anchor="w")
            head(p, "버튼 테두리")
            crv = tk.StringVar(value="매끈하게" if st.get("edge") == "smooth" else "또렷하게")

            def set_edge(v=None):
                st["edge"] = "smooth" if crv.get() == "매끈하게" else "crisp"
                styles.save(st)
                ui.CRISP = st["edge"] == "crisp"
                ui.redraw_all(self.root)
                ui.redraw_all(w)
            eg = C.CTkSegmentedButton(p, values=["또렷하게", "매끈하게"], variable=crv, command=set_edge,
                                      font=self.cf(FONT_B), height=32, corner_radius=9, fg_color=LINE,
                                      selected_color="white", selected_hover_color="white", unselected_color=LINE,
                                      unselected_hover_color=HOVER, text_color=NAVY, bg_color=BG)
            eg.pack(anchor="w")
            head(p, "크리스마스 테마")
            snv = tk.BooleanVar(value=st.get("xmas_snow", True))

            def set_snow():
                st["xmas_snow"] = snv.get()
                styles.save(st)
                if self.xmas:
                    self.xmas.set_snow(snv.get())
            self.c_switch(p, "눈 내리기 (크리스마스 테마일 때)", snv, on_toggle=set_snow).pack(anchor="w")
            head(p, "버튼 설명")
            tips = tk.BooleanVar(value=self.store.get("show_tips", True))
            self.c_switch(p, "마우스를 올리면 아래쪽에 설명 보이기", tips, on_toggle=lambda: self.set_tips(tips.get())).pack(anchor="w")
            tk.Label(p, text="테마·글자 크기·처음 열 탭은 [적용하고 다시 켜기]를 누르면 바뀝니다", bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", pady=(12, 0))

        def _pg_tabs():
            # 탭·묶음
            self.build_all()                     # 숨길 묶음 목록이 다 보이게
            p = page("탭·묶음")
            tk.Label(p, text="끄면 그 탭·묶음이 화면에서 숨겨집니다 (언제든 다시 켤 수 있음)", bg=BG, fg=MUTED,
                     font=FONT_S).pack(anchor="w", pady=(0, 4))
            sf = C.CTkScrollableFrame(p, fg_color=BG, bg_color=BG, height=330, corner_radius=0,
                                      scrollbar_button_color=LINE, scrollbar_button_hover_color=BTN_LINE)
            sf.pack(fill="both", expand=True)
            hid_t = set(st.get("hidden_tabs", []))
            hid_g = st.get("hidden_groups", {})
            for n in names:
                v = tk.BooleanVar(value=n not in hid_t)
                tvars[n] = v
                self.c_switch(sf, n + " 탭", v, font=FONT_B).pack(anchor="w", padx=4, pady=(8, 2))
                for g in self.group_reg.get(n, []):
                    gv = tk.BooleanVar(value=g not in hid_g.get(n, []))
                    gvars[(n, g)] = gv
                    self.c_switch(sf, self.group_name(g), gv).pack(anchor="w", padx=(30, 4), pady=1)

        def _pg_work():
            # 작업
            p = page("작업", scroll=True)
            head(p, "켤 때")
            hv = tk.BooleanVar(value=st.get("launch_hwp", True))
            self.c_switch(p, "한글이 꺼져 있으면 같이 켜기", hv,
                          on_toggle=lambda: (st.__setitem__("launch_hwp", hv.get()), styles.save(st))).pack(anchor="w")
            note(p, "끄면 프로그램만 켜지고, 한글은 직접 켠 뒤 [한글 다시 연결]")
            av = tk.BooleanVar(value=self.autostart_on())
            self.c_switch(p, "윈도우를 켜면 인천상의 오피스도 켜기", av,
                          on_toggle=lambda: av.set(self.set_autostart(av.get()))).pack(anchor="w", pady=(4, 0))
            head(p, "창")
            pv = tk.BooleanVar(value=self.pin.get())
            self.c_switch(p, "항상 위 (다른 창보다 위에)", pv, on_toggle=lambda: self.set_topmost(pv.get())).pack(anchor="w")
            rv = tk.BooleanVar(value=st.get("remember_pos", True))

            def set_rem():
                st["remember_pos"] = rv.get()
                if not rv.get():
                    st.pop("win_pos", None)
                styles.save(st)
            self.c_switch(p, "창 위치 기억 (마지막에 둔 모니터·자리에서 열기)", rv, on_toggle=set_rem).pack(anchor="w", pady=(4, 0))
            head(p, "문서 저장 폴더")
            dl = tk.Label(p, text=self.docs_dir(), bg=SHELL, fg=TEXT, font=FONT_S, anchor="w", justify="left",
                          wraplength=px(360), padx=8, pady=6)
            dl.pack(fill="x", padx=(4, 8))
            db = tk.Frame(p, bg=BG)
            db.pack(anchor="w", pady=(6, 0), padx=4)

            def change_dir():
                d = filedialog.askdirectory(parent=w, title="양식을 저장할 폴더", initialdir=self.docs_dir())
                if d:
                    self.set_docs_dir(os.path.normpath(d))
                    dl.config(text=self.docs_dir())

            def default_dir():
                self.set_docs_dir("")
                dl.config(text=self.docs_dir())
            self.rbtn(db, "바꾸기", change_dir).pack(side="left", padx=(0, 4))
            self.rbtn(db, "폴더 열기", lambda: os.startfile(self.docs_dir())).pack(side="left", padx=(0, 4))
            self.rbtn(db, "처음 폴더로", default_dir).pack(side="left")
            head(p, "즐겨찾기")
            tk.Label(p, text="버튼이나 묶음 제목을 오른쪽 클릭 → [★ 즐겨찾기에 추가] — 맨 앞 ★ 탭에 모입니다.\n지금 버튼 {}개 · 묶음 {}개".format(len(self.favs()), len(self.fav_groups())),
                     bg=BG, fg=MUTED, font=FONT_S, justify="left").pack(anchor="w", padx=4)

            def clear_favs():
                if (self.favs() or self.fav_groups()) and self.ask("즐겨찾기를 모두 뺄까요?", "★ 탭에 모아 둔 버튼과 묶음을 모두 뺍니다.", parent=w):
                    self.favs().clear()
                    self.fav_groups().clear()
                    styles.save(st)
                    self.refresh_favs()
                    self.toast("즐겨찾기를 비웠습니다", parent=w)
            self.rbtn(p, "즐겨찾기 모두 빼기", clear_favs).pack(anchor="w", padx=4, pady=(6, 4))

        def _pg_etc():
            # 기타
            p = page("기타", scroll=True)
            head(p, "업데이트")
            self.c_switch(p, "켤 때 새 버전 자동 확인", auto).pack(anchor="w")
            ub = tk.Frame(p, bg=BG)
            ub.pack(anchor="w", pady=(8, 0), padx=4)
            self.rbtn(ub, "지금 업데이트 확인", lambda: self.check_update(manual=True)).pack(side="left", padx=(0, 4))
            self.rbtn(ub, "이번 버전에서 바뀐 것", lambda: self.show_notes(parent=w)).pack(side="left")
            head(p, "설정 백업 · 옮기기")
            tk.Label(p, text="내 정보·내 서식·설정을 파일 하나로 저장했다가 새 PC에서 불러옵니다.", bg=BG, fg=MUTED,
                     font=FONT_S).pack(anchor="w", padx=4)
            bb = tk.Frame(p, bg=BG)
            bb.pack(anchor="w", pady=(6, 0), padx=4)
            self.rbtn(bb, "백업 저장", lambda: self.export_settings(parent=w)).pack(side="left", padx=(0, 4))
            self.rbtn(bb, "백업 불러오기", lambda: self.import_settings(parent=w)).pack(side="left")
            head(p, "문제 보고")
            tk.Label(p, text="오류가 나면 [문제 보고 파일 만들기] → 바탕화면 파일을 담당자에게 보내 주세요.", bg=BG,
                     fg=MUTED, font=FONT_S).pack(anchor="w", padx=4)
            rb = tk.Frame(p, bg=BG)
            rb.pack(anchor="w", pady=(6, 0), padx=4)
            self.rbtn(rb, "문제 보고 파일 만들기", lambda: self.make_report(parent=w)).pack(side="left", padx=(0, 4))
            self.rbtn(rb, "기록 파일 열기", self.open_log).pack(side="left")
            head(p, "처음 상태로")
            tk.Label(p, text="화면·작업 설정(테마·글자 크기·숨긴 탭과 묶음·창 위치 등)을 처음 상태로 되돌립니다.\n내 정보·내 서식·즐겨찾기는 지우지 않습니다.",
                     bg=BG, fg=MUTED, font=FONT_S, justify="left").pack(anchor="w", padx=4, pady=(0, 6))

            def reset():
                if not self.ask("처음 상태로 되돌릴까요?", "화면 설정을 처음 상태로 되돌리고 프로그램을 다시 켭니다.\n내 정보·내 서식은 그대로 둡니다.", parent=w):
                    return
                for k in self.VIEW_KEYS + ("folded",):
                    st.pop(k, None)
                styles.save(st)
                self.restart_app()
            self.rbtn(p, "처음 상태로", reset).pack(anchor="w", padx=4)
            tk.Label(p, text="인천상의 오피스 " + VERSION, bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w", padx=4, pady=(16, 4))

        builders = {"화면": _pg_view, "탭·묶음": _pg_tabs, "작업": _pg_work, "기타": _pg_etc}

        def on_page(name=None):
            name = name or tv.get()
            if name in builders and name not in built:
                built.add(name)
                builders[name]()
        tv.configure(command=on_page)

        def collect():
            if "탭·묶음" in built:
                ht = [n for n, v in tvars.items() if not v.get()]
            else:
                ht = list(st.get("hidden_tabs", []))
            if len(ht) == len(names):
                return None
            if "탭·묶음" in built:
                hg = {}
                for (n, g), v in gvars.items():
                    if not v.get():
                        hg.setdefault(n, []).append(g)
            else:
                hg = {k: v for k, v in st.get("hidden_groups", {}).items() if v}
            return {"theme": theme.get(), "big_font": bigv.get() == "크게", "start_tab": startv.get(),
                    "hidden_tabs": ht, "hidden_groups": hg, "auto_update": bool(auto.get())}
        self._settings_apply(w, collect, names)

        bar = tk.Frame(w, bg=SHELL)
        bar.pack(fill="x", padx=12, pady=10)
        self.rbtn(bar, "적용하고 다시 켜기", lambda: self._settings_apply(w, collect, names, go=True), primary=True,
                  pad=16).pack(side="right")
        self.rbtn(bar, "닫기", w.destroy, pad=16).pack(side="right", padx=6)
        self.place_popup(w)          # 프로그램 오른쪽 → 왼쪽 → 위 (같은 모니터 안에서) 후 보여 줌

    def _settings_apply(self, w, collect, names, go=False):
        if not go:
            return
        st = self.store
        new = collect()
        if new is None:
            self.notice("탭을 하나 이상 켜 주세요", "모든 탭을 숨길 수는 없습니다.", ok=False, parent=w)
            return
        old = {"theme": st.get("theme") if st.get("theme") in THEMES else "남색", "big_font": bool(st.get("big_font")),
               "start_tab": st.get("start_tab") if st.get("start_tab") in names else self.TAB_NAMES[0],
               "hidden_tabs": list(st.get("hidden_tabs", [])),
               "hidden_groups": {k: v for k, v in st.get("hidden_groups", {}).items() if v},
               "auto_update": st.get("auto_update", True)}
        if new == old:
            w.destroy()
            return
        need_restart = any(new[k] != old[k] for k in new if k != "auto_update")
        if new["theme"] != old["theme"]:          # 직접 테마를 고르면 크리스마스 자동 되돌리기는 끔
            st.pop("xmas_auto", None)
        st.update(new)
        styles.save(st)
        if need_restart:
            self.restart_app()
        else:
            w.destroy()
            self.toast("설정을 저장했습니다")

    # ---------------- 즐겨찾기 ----------------
    FAV = "★ 즐겨찾기"

    def _tab_fav(self, t):
        self.build_all()                                  # 버튼 목록이 다 있어야 즐겨찾기를 그림
        self.fav_body = tk.Frame(t, bg=SHELL)
        self.fav_body.pack(fill="x")
        self.refresh_favs()

    def favs(self):
        return self.store.setdefault("favorites", [])

    def fav_groups(self):
        return self.store.setdefault("fav_groups", [])

    def refresh_favs(self):
        body = getattr(self, "fav_body", None)
        if body is None:
            return
        for wdg in body.winfo_children():
            wdg.destroy()
        keys = [k for k in self.favs() if k in self.btn_reg]
        gkeys = [g for g in self.fav_groups() if g in self.group_spec]
        if not keys and not gkeys:
            box, inner = self.fold_box(body, "즐겨찾기")
            box.pack(fill="x", pady=(0, 4))
            tk.Label(inner, text="버튼이나 묶음 제목을 마우스 오른쪽으로 누르고 [★ 즐겨찾기에 추가]를 고르면\n"
                                 "여기에 모아 둡니다. 빼려면 여기서 다시 오른쪽 클릭.",
                     bg=BG, fg=MUTED, font=FONT_S, justify="left").pack(anchor="w", padx=4, pady=6)
            self.root.after_idle(self.fit_tab)
            return
        cur = self._cur_tab
        try:
            self._cur_tab = self.FAV
            if keys:
                items = []
                for k in keys:
                    label, fn, tip, opts = self.btn_reg[k]
                    o = dict(opts)
                    o.pop("dot", None)
                    items.append((label, fn, "{} (★ {} 탭에서)".format(tip, k.split("|")[0]), o))
                self._fav_key = keys
                self.group(body, "즐겨찾기", items, cols=4)
                self._fav_key = None
            for g in gkeys:                                   # 묶음째 넣은 것: 원래 모양 그대로
                title, buttons, cols, height = self.group_spec[g]
                self._menu_gkey = g
                box, f = self.fold_box(body, title)
                self._menu_gkey = None
                box.pack(fill="x", pady=(0, 4 if UI_OK else 3))
                if buttons and isinstance(buttons[0], list):
                    for row in buttons:
                        rf = tk.Frame(f, bg=BG)
                        rf.pack(fill="x")
                        self._buttons(rf, row, len(row), height)
                else:
                    self._buttons(f, buttons, cols, height)
        finally:
            self._cur_tab, self._fav_key, self._menu_gkey = cur, None, None
        self.root.after_idle(self.fit_tab)

    def group_menu(self, e, gkey):
        m = tk.Menu(self.root, tearoff=0, font=FONT)
        if gkey in self.fav_groups():
            m.add_command(label="묶음을 즐겨찾기에서 빼기", command=lambda: self.toggle_fav_group(gkey))
        else:
            m.add_command(label="★ 묶음을 즐겨찾기에 추가", command=lambda: self.toggle_fav_group(gkey))
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def toggle_fav_group(self, gkey):
        g = self.fav_groups()
        if gkey in g:
            g.remove(gkey)
            msg = "묶음을 즐겨찾기에서 뺐습니다"
        else:
            g.append(gkey)
            msg = "★ 묶음을 즐겨찾기에 넣었습니다"
        styles.save(self.store)
        if getattr(self, "fav_body", None) is not None:
            self.refresh_favs()
        self.toast(msg)

    def fav_menu(self, e, key):
        m = tk.Menu(self.root, tearoff=0, font=FONT)
        if key in self.favs():
            m.add_command(label="즐겨찾기에서 빼기", command=lambda: self.toggle_fav(key))
        else:
            m.add_command(label="★ 즐겨찾기에 추가", command=lambda: self.toggle_fav(key))
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def toggle_fav(self, key):
        f = self.favs()
        if key in f:
            f.remove(key)
            msg = "즐겨찾기에서 뺐습니다"
        else:
            f.append(key)
            msg = "★ 즐겨찾기에 넣었습니다"
        styles.save(self.store)
        if getattr(self, "fav_body", None) is not None:
            self.refresh_favs()
        self.toast(msg)

    # ---------------- 창 · 시작 ----------------
    def set_topmost(self, on):
        self.root.attributes("-topmost", bool(on))
        self.pin.set(bool(on))
        self.store["topmost"] = bool(on)
        styles.save(self.store)

    def set_tips(self, on):
        self.store["show_tips"] = bool(on)
        styles.save(self.store)
        if on:
            self.tip.pack(fill="x", padx=8, pady=(0, 6))
        else:
            self.tip.pack_forget()

    def save_pos(self):
        try:
            if self.store.get("remember_pos", True):
                self.store["win_pos"] = [self.root.winfo_rootx(), self.root.winfo_rooty()]
                styles.save(self.store)
        except Exception:
            pass

    def on_close(self):
        self.save_pos()
        self.root.destroy()

    def place_main(self):
        """[창 위치 기억] — 지난번 자리가 지금 연결된 모니터 안이면 그 자리에."""
        pos = self.store.get("win_pos")
        if not (self.store.get("remember_pos", True) and pos):
            return
        try:
            import ctypes
            import ctypes.wintypes as wt
            x, y = int(pos[0]), int(pos[1])
            if not ctypes.windll.user32.MonitorFromPoint(wt.POINT(x + 40, y + 10), 0):   # 0 = 그 자리에 모니터 없음
                return
            self.root.geometry("+{}+{}".format(x, y))
        except Exception:
            pass

    STARTUP_LNK = os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs",
                               "Startup", "인천상의 오피스.lnk")

    def autostart_on(self):
        return os.path.exists(self.STARTUP_LNK)

    def set_autostart(self, on):
        try:
            if on:
                make_shortcut(self.STARTUP_LNK)
            elif os.path.exists(self.STARTUP_LNK):
                os.remove(self.STARTUP_LNK)
            self.toast("윈도우를 켜면 같이 켜집니다" if on else "자동 실행을 껐습니다")
        except Exception as e:
            log("자동 실행 설정 실패\n" + traceback.format_exc())
            self.notice("바꾸지 못했습니다", str(e), ok=False)
        return self.autostart_on()

    # ---------------- 문서 저장 폴더 ----------------
    def docs_dir(self):
        return hwpctl.Hwp._docs_dir()

    def set_docs_dir(self, path):
        self.store["doc_dir"] = path or ""
        styles.save(self.store)
        hwpctl.DOCS_DIR = path or None

    # ---------------- 설정 백업 · 옮기기 ----------------
    def export_settings(self, parent=None):
        import zipfile
        name = "인천상의오피스_설정백업_{}.zip".format(datetime.date.today().strftime("%y%m%d"))
        path = filedialog.asksaveasfilename(parent=parent or self.root, title="설정 백업 저장", initialfile=name,
                                            defaultextension=".zip", filetypes=[("압축 파일", "*.zip")])
        if not path:
            return
        base = os.path.dirname(styles.store_path())
        styles.save(self.store)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for root_, _, files in os.walk(base):
                for f in files:
                    full = os.path.join(root_, f)
                    z.write(full, os.path.relpath(full, base))
        self.notice("저장했습니다", "내 정보·내 서식·설정을 파일 하나로 저장했습니다.\n새 PC에서 [설정] → 기타 → [백업 불러오기]로 불러오면 됩니다.\n\n" + path, parent=parent)

    def import_settings(self, parent=None):
        import zipfile
        path = filedialog.askopenfilename(parent=parent or self.root, title="설정 백업 불러오기",
                                          filetypes=[("압축 파일", "*.zip")])
        if not path:
            return
        try:
            z = zipfile.ZipFile(path)
            names = z.namelist()
            if "styles.json" not in names:
                raise ValueError("인천상의 오피스 설정 백업 파일이 아닙니다.")
        except Exception as e:
            self.notice("불러오지 못했습니다", str(e), ok=False, parent=parent)
            return
        if not self.ask("백업을 불러올까요?", "지금 PC의 내 정보·내 서식·설정이 백업 파일 내용으로 바뀌고\n프로그램을 다시 켭니다.", parent=parent):
            return
        base = os.path.dirname(styles.store_path())
        for n in names:
            if n.endswith("/") or ".." in n.replace("\\", "/").split("/"):
                continue
            dst = os.path.join(base, *n.replace("\\", "/").split("/"))
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with open(dst, "wb") as f:
                f.write(z.read(n))
        self.store = styles.load()
        self.restart_app()

    # ---------------- 문제 보고 ----------------
    def open_log(self):
        try:
            os.startfile(LOG)
        except Exception as e:
            self.notice("열지 못했습니다", str(e), ok=False)

    def make_report(self, parent=None):
        """문제 보고 파일: 기록(log)·버전·설정(내 정보 제외)·PC 정보를 바탕화면에 zip 으로."""
        import zipfile
        import platform
        try:
            desk = os.path.join(os.path.expanduser("~"), "Desktop")
            if not os.path.isdir(desk):
                desk = os.path.expanduser("~")
            path = os.path.join(desk, "인천상의오피스_문제보고_{}.zip".format(datetime.datetime.now().strftime("%y%m%d_%H%M")))
            info = "버전 {}\n파이썬 {}\n윈도우 {}\n둥근 화면 부품 {}\n".format(VERSION, sys.version, platform.platform(), UI_OK)
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("정보.txt", info)
                if os.path.exists(LOG):
                    z.write(LOG, "log.txt")
                sp = styles.store_path()
                if os.path.exists(sp):
                    z.write(sp, "styles.json")
            try:
                import subprocess
                subprocess.Popen(["explorer", "/select,", path])
            except Exception:
                pass
            self.notice("문제 보고 파일을 만들었습니다", "바탕화면에 저장했습니다. 이 파일을 담당자에게 보내 주세요.\n(내 정보는 넣지 않았습니다)\n\n" + os.path.basename(path), parent=parent)
        except Exception as e:
            log("문제 보고 파일 실패\n" + traceback.format_exc())
            self.notice("만들지 못했습니다", str(e), ok=False, parent=parent)

    # ---------------- 업데이트 내용 다시 보기 ----------------
    def show_notes(self, parent=None):
        if updater is None:
            return
        import threading
        box = {}

        def work():
            try:
                box["info"] = updater.latest(timeout=5)
            except Exception as e:
                box["err"] = e
        th = threading.Thread(target=work, daemon=True)
        th.start()

        def poll():
            if th.is_alive():
                self.root.after(200, poll)
                return
            info = box.get("info")
            if not info:
                self.notice("확인하지 못했습니다", "업데이트 내용을 받지 못했습니다.\n인터넷 연결을 확인해 주세요.", ok=False, parent=parent)
                return
            if updater.newer(info):
                self.ask_update(info)
                return
            notes = (info.get("notes") or "").strip() or "자잘한 부분을 고쳤습니다."
            w = self._upd_window("업데이트 내용")
            self._upd_header(w, 112, "{} 버전에서 바뀐 것".format(VERSION), icon=40)
            body = tk.Frame(w, bg="white", padx=20, pady=14)
            body.pack(fill="both", expand=True)
            txt = tk.Text(body, height=12, width=36, wrap="word", bd=0, highlightthickness=0, relief="flat",
                          bg="#f7f9fc", fg=TEXT, font=uf(10), padx=12, pady=10, spacing1=2, spacing3=3, cursor="arrow")
            txt.pack(fill="both", expand=True)
            txt.tag_configure("b", font=uf(10, "b"), spacing1=6)
            txt.tag_configure("li", lmargin1=6, lmargin2=20)
            for line in notes.splitlines():
                ln = line.rstrip()
                if not ln.strip():
                    txt.insert("end", "\n")
                elif ln.lstrip().startswith(("- ", "· ", "* ")):
                    txt.insert("end", "•  " + ln.lstrip()[2:] + "\n", "li")
                elif ln.endswith(":") or ln.startswith("#"):
                    txt.insert("end", ln.lstrip("# ").rstrip(":") + "\n", "b")
                else:
                    txt.insert("end", ln + "\n")
            txt.configure(state="disabled")
            tk.Frame(body, bg="white", height=10).pack()
            self._upd_button(body, "닫기", w.destroy).pack(fill="x")
            w.bind("<Escape>", lambda e: w.destroy())
            self._upd_center(w)
        self.root.after(200, poll)

    # ---------------- 서식 불러오기 ----------------
    def refresh_sets(self):
        """불러온 서식 안내 + 그 서식의 기호 버튼 칸 (문서 탭). 기본 개조식 버튼은 항상 보고서 공통 서식."""
        if not hasattr(self, "fmt_hint"):          # 문서 탭을 아직 안 만들었으면 열 때 그림
            return
        cur = self.store.get("current")
        keys = [k for k in styles.KEY_ORDER if k in self.hwp.active]
        if keys:                                   # 등록한 서식을 열었을 때만 한 줄 안내
            self.fmt_hint.config(text="'{}' 서식 기호는 위 [불러온 서식 기호] 칸에 있습니다: {}".format(cur, " ".join(keys)),
                                 fg="#1a5fb4")
            self.fmt_hint.pack(fill="x", padx=2)
        else:
            self.fmt_hint.pack_forget()
        for w in self.set_extra.winfo_children():
            w.destroy()
        if keys:
            items = [(k, (lambda k=k: self.hwp.set_bullet(k)),
                      "'{}' 서식: {}".format(cur, styles.describe(self.hwp.active[k]))) for k in keys]
            self.group(self.set_extra, "불러온 서식 기호 · {}".format(cur), items, cols=min(8, max(4, len(items))))

    # ---------------- 내 서식 ----------------
    def myforms(self):
        return self.store.setdefault("myforms", [])

    def refresh_myforms(self):
        if not hasattr(self, "mf_list"):
            return
        for w in self.mf_list.winfo_children():
            w.destroy()
        items = self.myforms()
        if not items:
            tk.Label(self.mf_list, text="등록한 서식이 없습니다 — [서식 불러오기 ▸]로 부서 양식을 등록",
                     font=FONT_S, bg=BG, fg=MUTED).pack(anchor="w", padx=2)
            return
        fr = tk.Frame(self.mf_list, bg=BG)
        fr.pack(fill="x")
        for i, e in enumerate(items):
            tip = "새 파일로 열고 자리 {}곳 자동 입력 · 기호 버튼도 이 서식으로".format(len(e.get("fields", [])))
            b = self.rbtn(fr, e["name"], lambda e=e: self.open_myform(e))
            b.grid(row=i // 3, column=i % 3, padx=2, pady=2, sticky="ew")
            b.bind("<Enter>", lambda ev, t_=tip, l=e["name"]: self.tip.config(text="{} : {}".format(l, t_)), add="+")
            b.bind("<Leave>", self._tip_reset, add="+")
        for c in range(3):
            fr.grid_columnconfigure(c, weight=1, uniform="m")

    def open_myform(self, entry):
        res = self.call(lambda: self.hwp.open_myform(entry, styles.myform_path(entry)), entry["name"])
        if not res:
            return
        dst, done, skipped = res
        self.store["current"] = entry["name"]
        styles.save(self.store)  # 자리를 다시 찾았으면 그 결과도 저장됨
        self.refresh_sets()
        msg = "열었습니다: " + os.path.basename(dst)
        if done:
            msg += " · 자동 입력: " + ", ".join(done)
        if skipped:
            msg += " · 내 정보가 비어 건너뜀: " + ", ".join(skipped)
        self.set_status(msg, ok=not skipped)
        log("내 서식 열기: " + dst)

    def dlg_register(self, entry=None):
        """서식 불러오기(새 등록) 또는 자리 다시 정하기(entry 있음)"""
        import shutil
        import uuid
        new = entry is None
        if new:
            path = filedialog.askopenfilename(parent=self.root, title="등록할 부서 양식 고르기",
                                              filetypes=[("한글 문서", "*.hwp *.hwpx"), ("모든 파일", "*.*")])
            if not path:
                return
            ext = os.path.splitext(path)[1].lower() or ".hwp"
            entry = {"id": uuid.uuid4().hex[:10], "name": os.path.splitext(os.path.basename(path))[0],
                     "fields": [], "styles": {}}
            entry["file"] = entry["id"] + ext
            stored = styles.myform_path(entry)
            shutil.copyfile(path, stored)
        else:
            stored = styles.myform_path(entry)
        found = self.call(lambda: self.hwp.myform_preview(stored), "양식 열기")
        if found is None:
            if new and os.path.exists(stored):
                os.remove(stored)
            return
        fields = [dict(f) for f in entry.get("fields", [])]
        if new:
            fields = [{"find": t, "kind": k} for t, k in found]

        w = self.popup("서식 불러오기" if new else "자리 다시 정하기: " + entry["name"])
        nm = self.entry(w, "서식 이름", 0, entry["name"], 30)
        tk.Label(w, text="다음부터 열 때 자동으로 바꿀 자리 (한글에 열린 양식을 보면서 정하세요)", font=FONT_B, fg=NAVY,
                 bg="white").grid(row=1, column=0, columnspan=4, sticky="w", pady=(8, 2))
        tv = ttk.Treeview(w, columns=("find", "kind"), show="headings", height=7)
        tv.heading("find", text="양식의 글자")
        tv.heading("kind", text="바꿔 넣을 정보")
        tv.column("find", width=210)
        tv.column("kind", width=170)
        tv.grid(row=2, column=0, columnspan=4, sticky="ew")

        def fill():
            tv.delete(*tv.get_children())
            for i, f in enumerate(fields):
                tv.insert("", "end", iid=str(i), values=(f["find"], logic.FIELD_LABEL.get(f["kind"], f["kind"])))
        fill()

        tk.Label(w, text="빠진 자리는 한글에서 그 글자를 블록으로 잡고 아래 버튼을 누르세요:", font=FONT_S, fg=MUTED,
                 bg="white").grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 0))
        kb = tk.Frame(w, bg="white")
        kb.grid(row=4, column=0, columnspan=4, sticky="w")

        def add(kind):
            t = self.call(self.hwp.selection_for_field, "자리 추가", parent=w)
            if not t:
                return
            for f in fields:
                if f["find"] == t:
                    f["kind"] = kind
                    break
            else:
                fields.append({"find": t, "kind": kind})
            fill()

        for i, (kind, lab) in enumerate(logic.FIELD_KINDS):
            short = {"date_kor": "날짜(년월일)", "head_full": "부서장(○○실장)", "head": "부서장(실장)"}.get(kind, lab.split(" (")[0])
            tk.Button(kb, text=short, font=FONT_S,
                      relief="groove", bg="white", command=lambda k=kind: add(k)).grid(row=i // 4, column=i % 4, padx=1, pady=1, sticky="ew")

        def remove():
            for iid in sorted(tv.selection(), key=int, reverse=True):
                fields.pop(int(iid))
            fill()
        tk.Button(w, text="고른 줄 빼기", font=FONT_S, relief="groove", bg="white", command=remove).grid(
            row=5, column=0, sticky="w", pady=(4, 0))

        def save():
            name = nm.get().strip()
            if not name:
                messagebox.showinfo(TITLE, "서식 이름을 넣어 주세요. 예: 경영지원실 업무보고", parent=w)
                return
            others = [e for e in self.myforms() if e is not entry and e["id"] != entry["id"]]
            if any(e["name"] == name for e in others):
                messagebox.showinfo(TITLE, "같은 이름의 서식이 이미 있습니다. 다른 이름을 넣어 주세요.", parent=w)
                return
            w.config(cursor="watch")
            self.set_status("양식의 기호 서식 읽는 중… (긴 문서는 30초~1분)")
            w.update()
            st = self.call(lambda: self.hwp.read_styles("doc"), "기호 서식 읽기", parent=w) if new or not entry.get("styles") else entry["styles"]
            w.config(cursor="")
            entry["name"] = name
            entry["fields"] = fields
            entry["rules"] = logic.FIELD_RULES
            entry["styles"] = {k: styles.clean_spec(v) for k, v in (st or {}).items()}
            if new:
                self.myforms().append(entry)
            styles.save(self.store)
            self.refresh_myforms()
            self.set_status("'{}' 저장 · 자리 {}곳 · 기호 서식 {}가지".format(name, len(fields), len(entry["styles"])))
            w.destroy()

        def cancel():
            if new and os.path.exists(stored):
                try:
                    os.remove(stored)
                except Exception:
                    pass
            w.destroy()

        bb = tk.Frame(w, bg="white")
        bb.grid(row=6, column=0, columnspan=4, sticky="e", pady=(10, 0))
        tk.Button(bb, text="취소", font=FONT, relief="groove", bg="white", width=8, command=cancel).pack(side="left", padx=4)
        tk.Button(bb, text="저장", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=10, command=save).pack(side="left")
        w.protocol("WM_DELETE_WINDOW", cancel)
        return w

    def dlg_myforms(self):
        w = self.popup("내 서식 정리")
        lb = tk.Listbox(w, font=FONT, width=34, height=8, relief="solid", bd=1)
        lb.grid(row=0, column=0, rowspan=4, sticky="ns")

        def fill():
            lb.delete(0, "end")
            for e in self.myforms():
                lb.insert("end", "{}  (자리 {}곳)".format(e["name"], len(e.get("fields", []))))
        fill()

        def cur():
            sel = lb.curselection()
            if not sel:
                messagebox.showinfo(TITLE, "목록에서 서식을 먼저 고르세요.", parent=w)
                return None
            return self.myforms()[sel[0]]

        def rename():
            from tkinter import simpledialog
            e = cur()
            if not e:
                return
            n = simpledialog.askstring(TITLE, "새 이름", initialvalue=e["name"], parent=w)
            if n and n.strip():
                e["name"] = n.strip()
                styles.save(self.store)
                fill()
                self.refresh_myforms()

        def refields():
            e = cur()
            if e:
                w.destroy()
                self.dlg_register(e)

        def delete():
            e = cur()
            if e and messagebox.askyesno(TITLE, "'{}' 서식을 지울까요?".format(e["name"]), parent=w):
                self.myforms().remove(e)
                try:
                    os.remove(styles.myform_path(e))
                except Exception:
                    pass
                if self.store.get("current") == e["name"]:
                    self.reset_format()
                styles.save(self.store)
                fill()
                self.refresh_myforms()

        for i, (lab, fn) in enumerate((("이름 바꾸기", rename), ("자리 다시 정하기", refields), ("지우기", delete))):
            tk.Button(w, text=lab, font=FONT, relief="groove", bg="white", width=14, command=fn).grid(row=i, column=1, padx=(6, 0), pady=1, sticky="n")
        self.close_btn(w, 4, cols=2)

    def reset_format(self):
        self.store["current"] = "기본"
        self.hwp.active = {}
        styles.save(self.store)
        self.refresh_sets()
        self.set_status("보고서 공통 서식으로 돌아왔습니다")

    def dlg_report(self):
        w = self.popup("보고서 만들기")
        form = tk.IntVar(value=1)
        top = tk.Frame(w, bg="white")
        top.grid(row=0, column=0, columnspan=4, sticky="w")
        tk.Label(top, text="양식", font=FONT_B, fg=NAVY, bg="white").pack(side="left", padx=(0, 6))
        tk.Radiobutton(top, text="양식 1 (본문)", variable=form, value=1, bg="white", font=FONT,
                       command=lambda: show2()).pack(side="left")
        tk.Radiobutton(top, text="양식 2 (표지 + 요약 + 본문)", variable=form, value=2, bg="white", font=FONT,
                       command=lambda: show2()).pack(side="left")
        tk.Label(w, text="적은 칸만 들어갑니다. 비워 두면 그 부분은 빠집니다.", font=FONT_S, fg=MUTED, bg="white").grid(
            row=1, column=0, columnspan=4, sticky="w")
        et = self.entry(w, "제목", 2, "", 40)

        # 양식 2 칸 (표지·요약)
        f2 = tk.LabelFrame(w, text=" 표지 · 요약 ", font=FONT_S, fg=NAVY, bg="white", padx=4, pady=2)
        tk.Label(f2, text="사업기간", font=FONT, bg="white").grid(row=0, column=0, sticky="w")
        ep = tk.Entry(f2, font=FONT, width=18, relief="solid", bd=1)
        ep.grid(row=0, column=1, sticky="w", pady=1)
        tk.Label(f2, text="예: 25. 3. ~ 26. 3.", font=FONT_S, fg=MUTED, bg="white").grid(row=0, column=2, sticky="w", padx=4)
        tk.Label(f2, text="보고서 종류", font=FONT, bg="white").grid(row=1, column=0, sticky="w")
        ek = ttk.Combobox(f2, values=["결과보고서", "계획서", "보고서"], font=FONT, width=16)
        ek.set("결과보고서")
        ek.grid(row=1, column=1, sticky="w", pady=1)
        tk.Label(f2, text="요약 소제목\n(한 줄에 하나)", font=FONT, bg="white", justify="left").grid(row=2, column=0, sticky="nw")
        th = tk.Text(f2, font=FONT, width=30, height=3, relief="solid", bd=1)
        th.grid(row=2, column=1, columnspan=2, sticky="w", pady=1)
        th.insert("1.0", "사업내용\n사업추진결과\n집행금액")

        def show2():
            if form.get() == 2:
                f2.grid(row=3, column=0, columnspan=4, sticky="ew", pady=4)
            else:
                f2.grid_remove()

        es = self.entry(w, "요지", 4, "", 40)
        tk.Label(w, text="큰 제목\n(한 줄에 하나)", font=FONT, bg="white", anchor="w", justify="left").grid(row=5, column=0, sticky="nw", pady=2)
        tx = tk.Text(w, font=FONT, width=40, height=6, relief="solid", bd=1)
        tx.grid(row=5, column=1, columnspan=3, sticky="w", pady=2)
        tx.insert("1.0", "추진 배경\n추진 내용\n향후 계획")
        presets = [("기본", "추진 배경\n추진 내용\n향후 계획"), ("사업계획", "사업개요\n세부 추진계획\n소요예산(안)"),
                   ("결과보고", "사업개요\n사업실적\n세부사업실적 및 추진결과"), ("회의", "회의 개요\n논의 내용\n향후 조치")]
        pf = tk.Frame(w, bg="white")
        pf.grid(row=6, column=1, columnspan=3, sticky="w")
        tk.Label(pf, text="예시:", font=FONT_S, bg="white", fg=MUTED).pack(side="left")
        for lab, val in presets:
            tk.Button(pf, text=lab, font=FONT_S, relief="groove", bg="white",
                      command=lambda v=val: (tx.delete("1.0", "end"), tx.insert("1.0", v))).pack(side="left", padx=1)
        bv = tk.BooleanVar(value=True)
        tk.Checkbutton(w, text="큰 제목마다 □ ○ - · 자리 넣기", variable=bv, bg="white", font=FONT).grid(row=7, column=1, columnspan=3, sticky="w")
        nv = tk.BooleanVar(value=True)
        tk.Checkbutton(w, text="새 문서로 만들기 (끄면 지금 커서 자리에)", variable=nv, bg="white", font=FONT).grid(row=8, column=1, columnspan=3, sticky="w")

        def lines(widget):
            return [l.strip() for l in widget.get("1.0", "end").splitlines() if l.strip()]

        def go():
            title = et.get().strip() or "보고서 제목"
            if form.get() == 2:
                job = lambda: self.hwp.report_build2(title, ek.get().strip(), ep.get().strip(), lines(th),
                                                     es.get().strip(), lines(tx), bullets=bv.get(), new_doc=nv.get()) or True
            else:
                job = lambda: self.hwp.report_build(title, es.get().strip(), lines(tx),
                                                    bullets=bv.get(), new_doc=nv.get()) or True
            r = self.call(job, "보고서 만들기", parent=w)
            if r:
                w.destroy()
                self.set_status("보고서 틀 완성 · 본문 첫 □ 줄에 바로 쓰시면 됩니다")

        tk.Button(w, text="만들기", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=10,
                  command=go).grid(row=9, column=1, sticky="w", pady=(8, 0))
        self.close_btn(w, 9)
        w.form_var = form  # 점검용
        w.show2 = show2
        et.focus_set()
        return w

    # ---------------- 양식 ----------------
    def open_form(self, kind):
        if kind == "report":
            dst = self.hwp.do_open_report(os.path.join(FORMS, "report.hwp"))
        elif kind == "press":
            dst = self.hwp.do_open_press(os.path.join(FORMS, "press.hwp"))
        elif kind == "travel":
            dst = self.hwp.do_open_travel(os.path.join(FORMS, "travel.hwp"))
        elif kind == "weekly":
            dst = self.hwp.do_open_weekly(os.path.join(FORMS, "weekly.hwp"))
        elif kind == "card":
            dst = self.hwp.do_open_card(os.path.join(FORMS, "card.hwp"))
        elif kind == "greeting":
            dst = self.hwp.do_open_greeting(os.path.join(FORMS, "greeting.hwp"))
        elif kind == "scenario":
            dst = self.hwp.do_open_scenario(os.path.join(FORMS, "scenario.hwp"))
        elif kind == "duty":
            dst = self.hwp.do_open_duty(os.path.join(FORMS, "duty.hwp"))
        else:
            return
        self.set_status("저장 위치: " + os.path.basename(dst))
        log("양식 열기: " + dst)

    def open_icn(self, fname, name):
        dst = self.hwp.do_open_plain(os.path.join(FORMS, fname), name)
        log("양식 열기: " + dst)

    def dlg_overtime(self, rows=6):
        """시간외 근로 현황: 일자(시작·끝)·장소·내용은 함께, 사람마다 이름·직위·시작·끝 시간·합계."""
        w = self.popup("시간외 근로")
        me = self.profile_values() or {}
        today = datetime.date.today()
        tk.Label(w, text="근로 내용 (모두 같음)", font=FONT_B, fg=NAVY, bg="white").grid(
            row=0, column=0, columnspan=6, sticky="w")
        common = {}
        tk.Label(w, text="일자", font=FONT_S, fg=MUTED, bg="white").grid(row=1, column=0, sticky="e", padx=(0, 4))
        common["d1"] = tk.Entry(w, font=FONT, width=13)
        common["d1"].insert(0, "{}. {}. {}.".format(today.year, today.month, today.day))
        common["d1"].grid(row=1, column=1, columnspan=2, sticky="w", pady=2, ipady=2)
        tk.Label(w, text="~ 끝일", font=FONT_S, fg=MUTED, bg="white").grid(row=1, column=3, sticky="e", padx=(4, 4))
        common["d2"] = tk.Entry(w, font=FONT, width=13)
        common["d2"].grid(row=1, column=4, columnspan=2, sticky="w", pady=2, ipady=2)
        tk.Label(w, text="하루면 끝일은 비워 두세요 · 11. 3. / 11/3 / 2026-11-03 모두 됨", font=FONT_S, fg=MUTED,
                 bg="white").grid(row=2, column=1, columnspan=5, sticky="w")
        for r, (key, lab) in enumerate([("place", "장소"), ("what", "내용")], start=3):
            tk.Label(w, text=lab, font=FONT_S, fg=MUTED, bg="white").grid(row=r, column=0, sticky="e", padx=(0, 4))
            e = tk.Entry(w, font=FONT, width=40)
            e.grid(row=r, column=1, columnspan=5, sticky="we", pady=2, ipady=2)
            common[key] = e
        tk.Label(w, text="대상자 (적은 사람만 적은 차례대로) · 시간은 07:00, 7, 0730 모두 됨", font=FONT_B, fg=NAVY,
                 bg="white").grid(row=5, column=0, columnspan=6, sticky="w", pady=(8, 0))
        for c, lab in enumerate(["", "이름", "직위", "시작", "끝", "합계"]):
            tk.Label(w, text=lab, font=FONT_S, fg=MUTED, bg="white").grid(row=6, column=c, sticky="w")
        w.rows = []
        for i in range(rows):
            r = 7 + i
            tk.Label(w, text="{}.".format(i + 1), font=FONT_S, fg=MUTED, bg="white").grid(row=r, column=0, sticky="e")
            ents = [tk.Entry(w, font=FONT, width=w_) for w_ in (10, 9, 7, 7, 6)]
            for c, e in enumerate(ents, start=1):
                e.grid(row=r, column=c, padx=2, pady=1, ipady=2, sticky="w")
            if i == 0:
                ents[0].insert(0, me.get("name", ""))
                ents[1].insert(0, me.get("title", ""))
            w.rows.append(ents)
        tk.Label(w, text="합계: 비우면 하루짜리는 시간에서 계산(1h·2.5h), 여러 날은 직접 적어 주세요(6 → 6h)",
                 font=FONT_S, fg=MUTED, bg="white").grid(row=7 + rows, column=1, columnspan=5, sticky="w")

        def go():
            d1 = logic.parse_day(common["d1"].get())
            d2 = logic.parse_day(common["d2"].get()) if common["d2"].get().strip() else None
            if d1 is None or (common["d2"].get().strip() and d2 is None):
                messagebox.showinfo(TITLE, "일자를 읽지 못했습니다. 예) 2026. 11. 1. 또는 11/1", parent=w)
                return
            if d2 and d2 < d1:
                messagebox.showinfo(TITLE, "끝일이 시작일보다 앞입니다.", parent=w)
                return
            people = [{"name": n.get().strip(), "title": t.get().strip(), "start": a.get().strip(),
                       "end": b.get().strip(), "total": tt.get().strip()}
                      for n, t, a, b, tt in w.rows if n.get().strip()]
            if not people:
                messagebox.showinfo(TITLE, "대상자를 한 명 이상 적어 주세요.", parent=w)
                return
            args = (d1, d2, common["place"].get().strip(), common["what"].get().strip(), people)

            def job():
                dst = self.hwp.do_open_overtime(os.path.join(FORMS, "overtime.hwp"), *args)
                self.set_status("저장 위치: " + os.path.basename(dst))
                log("양식 열기: " + dst)
            w.destroy()
            self.call(job, "시간외근로")
        w.go = go  # 점검용
        w.common = common
        r = 8 + rows
        tk.Button(w, text="열기", font=FONT_B, bg=PRIMARY_BG, width=8, command=go).grid(row=r, column=4, sticky="e", pady=(8, 0))
        tk.Button(w, text="닫기", font=FONT, width=8, command=w.destroy).grid(row=r, column=5, sticky="e", pady=(8, 0))
        common["place"].focus_set()
        return w

    def dlg_travel(self, rows=5):
        """여비계산서: 혼자면 그냥 열기, 함께 간 사람이 있으면 이름·직위를 적고 열기."""
        w = self.popup("여비계산서")
        tk.Label(w, text="출장 간 사람 (혼자면 첫 줄 나만 두고 [열기])", font=FONT_B, fg=NAVY, bg="white").grid(
            row=0, column=0, columnspan=4, sticky="w")
        tk.Label(w, text="적은 사람만, 적은 차례대로 영수인 줄과 <붙임> 표에 들어갑니다. 활동비는 직위로 자동(실장 50,000 … 주임 35,000).",
                 font=FONT_S, fg=MUTED, bg="white").grid(row=1, column=0, columnspan=4, sticky="w", pady=(0, 4))
        for c, lab in enumerate(["", "이름", "직위", "부서"]):
            tk.Label(w, text=lab, font=FONT_S, bg="white").grid(row=2, column=c, sticky="w")
        me = self.profile_values() or {}
        mydept = me.get("dept", "")
        w.rows = []
        for i in range(rows):
            tk.Label(w, text="{}.".format(i + 1), font=FONT_S, fg=MUTED, bg="white").grid(row=3 + i, column=0, sticky="e")
            en = tk.Entry(w, font=FONT, width=10, relief="solid", bd=1)
            et = tk.Entry(w, font=FONT, width=8, relief="solid", bd=1)
            ed = ttk.Combobox(w, values=logic.DEPTS, font=FONT, width=16)
            ed.set(mydept)
            en.grid(row=3 + i, column=1, padx=2, pady=1)
            et.grid(row=3 + i, column=2, padx=2, pady=1)
            ed.grid(row=3 + i, column=3, padx=2, pady=1)
            if i == 0:                                 # 첫 줄은 나 (지우거나 순서를 바꿔도 됨)
                en.insert(0, me.get("name", ""))
                et.insert(0, me.get("title", ""))
            w.rows.append((en, et, ed))

        def go():
            comp = [{"name": en.get().strip(), "title": et.get().strip(), "dept": ed.get().strip()}
                    for en, et, ed in w.rows if en.get().strip()]

            try:
                days = max(1, int(w.days.get().strip() or "1"))
            except ValueError:
                messagebox.showinfo(TITLE, "출장 일수는 숫자로 적어 주세요.", parent=w)
                return

            def job():
                dst = self.hwp.do_open_travel(os.path.join(FORMS, "travel.hwp"), comp, days)
                self.set_status("저장 위치: " + os.path.basename(dst))
                log("양식 열기: " + dst)
            w.destroy()
            self.call(job, "여비계산서")
        w.go = go  # 점검용
        r = 3 + rows
        dayf = tk.Frame(w, bg="white")
        dayf.grid(row=r, column=1, columnspan=2, sticky="w", pady=(8, 0))
        tk.Label(dayf, text="출장 일수", font=FONT_S, fg=MUTED, bg="white").pack(side="left")
        w.days = tk.Entry(dayf, font=FONT, width=4)
        w.days.insert(0, "1")
        w.days.pack(side="left", padx=4, ipady=2)
        tk.Label(dayf, text="일", font=FONT_S, fg=MUTED, bg="white").pack(side="left")
        r += 1
        tk.Button(w, text="열기", font=FONT_B, relief="groove", bg="#e8edf8", width=8, command=go).grid(
            row=r, column=2, sticky="e", pady=(8, 0))
        self.close_btn(w, r)
        w.rows[0][0].focus_set()
        return w

    def dlg_letter(self):
        w = self.popup("공문 양식 선택")
        tk.Label(w, text="어느 공문 양식을 열까요?", font=FONT_B, fg=NAVY, bg="white").grid(row=0, column=0, columnspan=3, pady=(0, 6))

        def go(lang, fname):
            def job():
                dst = self.hwp.do_open_letter(os.path.join(FORMS, fname), lang)
                log("공문 열기: " + dst)
            self.call(job, "공문 열기", parent=w)
            w.destroy()

        for i, (lab, lang, fn) in enumerate([("국문", "ko", "letter_ko.hwp"), ("영문", "en", "letter_en.hwp"),
                                             ("일문", "ja", "letter_ja.hwp")]):
            tk.Button(w, text=lab, font=("맑은 고딕", 11), width=8, relief="groove", bg="white",
                      command=lambda l=lang, f=fn: go(l, f)).grid(row=1, column=i, padx=3, pady=3, ipady=6)
        self.close_btn(w, 2, cols=3)

    # ---------------- 글자 ----------------
    SYMBOL_GROUPS = [
        ("번호", ["ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ", "①②③④⑤⑥⑦⑧⑨⑩", "❶❷❸❹❺❻❼❽❾❿", "⑴⑵⑶⑷⑸⑹⑺⑻⑼⑽", "㉠㉡㉢㉣㉤㉥㉮㉯㉰㉱㉲㉳"]),
        ("개조식", list("□■▣☑○●◎◇◆❖◈▪∘∙·※＊☞★☆✓✔")),
        ("화살표", list("→←↑↓↔↕↗↘⇒⇐⇔⇨➜➪▶▷▸◀◁▲▼△▽")),
        ("단위", list("㈜㈔’₩%㎞㎏㎥㎖㎡℃㎜㎝")),
        ("비교", list("≒±≥≤×÷∼…●◐○△✕☎")),
    ]

    def dlg_special(self):
        w = self.popup("특수문자")
        h = self.hwp
        cols = 12
        big = ("맑은 고딕", 11)

        def put(c):
            h.insert(c)
            rec = [x for x in self.store.get("recent_symbols", []) if x != c]
            self.store["recent_symbols"] = ([c] + rec)[:cols]
            try:
                styles.save(self.store)
            except Exception:
                pass
            draw_recent()

        def buttons(parent, chars):
            # chars: 글자 목록, 또는 줄마다 한 묶음인 글자열 목록 (번호는 종류별로 한 줄씩)
            rows = chars if chars and len(chars[0]) > 1 else [chars[i:i + cols] for i in range(0, len(chars), cols)]
            for r, line in enumerate(rows):
                for c_i, c in enumerate(line):
                    tk.Button(parent, text=c, font=big, width=3,
                              command=lambda c=c: self.call(lambda: put(c), "기호 " + c, parent=w)).grid(
                        row=r, column=c_i, padx=1, pady=1, sticky="ew")

        head = tk.LabelFrame(w, text=" 최근 쓴 기호 ", font=FONT_B, bg="white")
        head.pack(fill="x", pady=(0, 6))
        recent_box = tk.Frame(head, bg="white")
        recent_box.pack(fill="x")

        def draw_recent():
            for x in recent_box.winfo_children():
                x.destroy()
            rec = self.store.get("recent_symbols", [])
            if rec:
                buttons(recent_box, rec)
            else:
                tk.Label(recent_box, text="기호를 누르면 여기에 모입니다", font=FONT_S, fg=MUTED,
                         bg="white").grid(row=0, column=0, sticky="w", pady=4)
        draw_recent()

        nb = ttk.Notebook(w)                 # 묶음은 탭으로 나눠 한 번에 하나만
        nb.pack(fill="x", pady=(0, 6))
        for title, chars in self.SYMBOL_GROUPS:
            f = tk.Frame(nb, bg="white", padx=4, pady=6)
            buttons(f, chars)
            nb.add(f, text=title)

        def wrap(a, b):
            t = h.selected_text()
            h.insert(a + t + b)
        f = tk.LabelFrame(w, text=" 괄호로 감싸기 (선택한 글 앞뒤) ", font=FONT_B, bg="white")
        f.pack(fill="x", pady=(0, 6))
        for i, (a, b) in enumerate(WRAPS):
            tk.Button(f, text="{}…{}".format(a, b), font=FONT, width=5,
                      command=lambda a=a, b=b: self.call(lambda: wrap(a, b), "괄호 감싸기", parent=w)).grid(
                row=i // 8, column=i % 8, padx=1, pady=1, sticky="ew")
        tk.Button(w, text="닫기", font=FONT, width=8, command=w.destroy).pack(anchor="e")
        return w

    # ---------------- 예산코드 ----------------
    BUDGET_FILE = os.path.join(FORMS, "budget_codes.json")

    def _budget_rows(self):
        if getattr(self, "_budget_cache", None) is None:
            try:
                with open(self.BUDGET_FILE, encoding="utf-8") as f:
                    self._budget_cache = json.load(f)
            except Exception as e:
                messagebox.showinfo(TITLE, "예산코드 파일을 읽지 못했습니다.\n{}".format(e), parent=self.root)
                return None
        return self._budget_cache

    def dlg_budget(self):
        data = self._budget_rows()
        if not data:
            return
        rows = data.get("rows", [])
        w = self.popup("예산코드 ({}년)".format(data.get("year", "")))
        mydept = (self.profile_values() or {}).get("dept", "").strip()

        top = tk.Frame(w, bg="white")
        top.pack(fill="x")
        tk.Label(top, text="찾기", font=FONT_B, bg="white").pack(side="left")
        q = tk.StringVar()
        ent = tk.Entry(top, textvariable=q, font=FONT, width=24)
        ent.pack(side="left", padx=(4, 8))
        tk.Label(top, text="출장 · 373 · 경제진흥실 처럼", font=FONT_S, fg=MUTED, bg="white").pack(side="left")

        flt = tk.Frame(w, bg="white")
        flt.pack(fill="x", pady=(6, 4))
        kind = tk.StringVar(value="지출")
        for v in ("지출", "수입", "전체"):
            tk.Radiobutton(flt, text=v, value=v, variable=kind, font=FONT_S, bg="white",
                           command=lambda: fill()).pack(side="left")
        tk.Label(flt, text="  회계", font=FONT_S, bg="white").pack(side="left")
        acct = ttk.Combobox(flt, values=["전체", "일반회계", "검정회계", "수익회계"], width=8, state="readonly", font=FONT_S)
        acct.set("전체")
        acct.pack(side="left", padx=(2, 8))
        acct.bind("<<ComboboxSelected>>", lambda e: fill())
        mine = tk.BooleanVar(value=bool(mydept))
        tk.Checkbutton(flt, text="우리 부서만" + (" ({})".format(mydept) if mydept else ""), variable=mine,
                       font=FONT_S, bg="white", command=lambda: fill(),
                       state="normal" if mydept else "disabled").pack(side="left")

        cols = (("code", "코드", 48, "center"), ("name", "세부예산단위명", 250, "w"),
                ("mok", "항 · 목", 330, "w"), ("dept", "소관부서", 150, "w"), ("acct", "회계", 46, "center"))
        box = tk.Frame(w, bg="white")
        box.pack(fill="both", expand=True)
        tv = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings", height=16, selectmode="browse")
        for key, lab, wd, an in cols:
            tv.heading(key, text=lab)
            tv.column(key, width=wd, anchor=an, stretch=(key == "name"))
        sb = ttk.Scrollbar(box, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        count = tk.Label(w, text="", font=FONT_S, fg=MUTED, bg="white", anchor="w")
        count.pack(fill="x", pady=(4, 0))

        shown = {}

        def norm(x):
            return re.sub(r"\s+", "", x or "").lower()

        def fill(*_):
            tv.delete(*tv.get_children())
            shown.clear()
            words = [norm(x) for x in q.get().split() if x.strip()]
            k, a = kind.get(), acct.get()
            for i, r in enumerate(rows):
                if k != "전체" and r["kind"] != k:
                    continue
                if a != "전체" and r["acct"] != a:
                    continue
                if mine.get() and mydept and not r["dept"].startswith(mydept):
                    continue
                hay = norm(" ".join([r["code"], r["name"], r["hang"], r["mok"], r.get("sec", ""), r["dept"], r["acct"], r["kind"]]))
                if any(wd not in hay for wd in words):
                    continue
                iid = tv.insert("", "end", values=(r["code"], r["name"], " · ".join(x for x in (r["hang"], r["mok"], r.get("sec")) if x),
                                                    r["dept"], r["acct"].replace("회계", "")))
                shown[iid] = r
            kids = tv.get_children()
            if kids:
                tv.selection_set(kids[0])
                tv.focus(kids[0])
            count.config(text="{}개".format(len(kids)) + ("" if kids else " — 찾는 말을 줄이거나 '우리 부서만'을 풀어 보세요"))

        def current():
            sel = tv.selection()
            return shown.get(sel[0]) if sel else None

        def put(fmt):
            r = current()
            if not r:
                return
            text = fmt.format(**r)
            res = self.call(lambda: (self.hwp.do_insert_text(text), True)[1], "예산코드 넣기", parent=w)
            if res:
                self.set_status("넣음: " + text)

        def copy():
            r = current()
            if not r:
                return
            w.clipboard_clear()
            w.clipboard_append(r["code"])
            self.set_status("복사함: {} ({})".format(r["code"], r["name"]))

        q.trace_add("write", fill)
        tv.bind("<Double-1>", lambda e: put("{kind}예산_{acct}_{mok}_{name}(Code No. {code})"))
        ent.bind("<Return>", lambda e: put("{kind}예산_{acct}_{mok}_{name}(Code No. {code})"))

        btn = tk.Frame(w, bg="white")
        btn.pack(fill="x", pady=(6, 0))
        tk.Button(btn, text="넣기", font=FONT_B, bg=NAVY, fg="white", relief="flat",
                  command=lambda: put("{kind}예산_{acct}_{mok}_{name}(Code No. {code})")).pack(side="left")
        tk.Button(btn, text="코드만 넣기", font=FONT, command=lambda: put("{code}")).pack(side="left", padx=4)
        tk.Button(btn, text="코드 복사", font=FONT, command=copy).pack(side="left")
        tk.Button(btn, text="닫기", font=FONT, width=8, command=w.destroy).pack(side="right")
        tk.Label(w, text="두 번 누르거나 Enter = 넣기 · 한글 커서 자리에 「지출예산_일반회계_회원지원사업비_공공조달 지원사업(Code No. 021)」처럼 들어갑니다",
                 font=FONT_S, fg=MUTED, bg="white").pack(anchor="w", pady=(4, 0))
        fill()
        ent.focus_set()
        return w

    # ---------------- 표 ----------------
    TABLE_KINDS = [("incham", "인천상의", "머리줄 연파랑 · 위·제목줄 아래·맨 아래 굵게 · 좌우 바깥선 없음"),
                   ("plain", "일반", "모든 선 얇은 검정 · 색 없음 · 제목줄 굵게"),
                   ("none", "선 없음", "선 없이 글자 배치용")]

    def dlg_table(self):
        w = self.popup("표 만들기")
        kind = tk.StringVar(value=self.store.get("table_kind", "incham"))
        tk.Label(w, text="표 모양", font=FONT_B, fg=NAVY, bg="white").grid(row=0, column=0, sticky="w")
        for i, (k, lab, desc) in enumerate(self.TABLE_KINDS):
            tk.Radiobutton(w, text=lab, variable=kind, value=k, bg="white", font=FONT,
                           activebackground="white").grid(row=1 + i, column=0, sticky="w")
            tk.Label(w, text=desc, font=FONT_S, fg=MUTED, bg="white").grid(row=1 + i, column=1, columnspan=3, sticky="w")
        tk.Label(w, text="글자는 맑은 고딕 — 머리줄 14pt 굵게 · 본문 12pt · 줄간격 160% · 가운데 / 표 안에서 누르면 그 칸 안에 표를 넣음",
                 font=FONT_S, fg=MUTED, bg="white").grid(row=4, column=0, columnspan=4, sticky="w", pady=(2, 6))
        er = self.entry(w, "줄(행) 수", 5, "4", 8)
        ec = self.entry(w, "칸(열) 수", 6, "3", 8)

        def make():
            try:
                r, c = int(er.get()), int(ec.get())
            except ValueError:
                messagebox.showinfo(TITLE, "숫자로 넣어 주세요.", parent=w)
                return
            k = kind.get()
            self.store["table_kind"] = k                # 다음에 열 때 같은 모양이 골라져 있게
            try:
                styles.save(self.store)
            except Exception:
                pass
            self.call(lambda: self.hwp.do_incham_table(r, c, k), "표 만들기", parent=w)
            w.destroy()

        tk.Button(w, text="만들기", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=10,
                  command=make).grid(row=7, column=1, sticky="w", pady=(8, 0))
        self.close_btn(w, 7)

    def dlg_border(self):
        w = self.popup("테두리 (선택한 셀)")
        h = self.hwp
        r = 0
        for side, lab in (("top", "위"), ("bottom", "아래"), ("left", "왼쪽"), ("right", "오른쪽")):
            items = [("{} {}".format(lab, sl), (lambda s=side, st=st: h.border_side(s, st)))
                     for st, sl in (("thin", "얇게"), ("thick", "굵게"), ("none", "없애기"), ("dot", "점선"))]
            r = self.pop_buttons(w, items, cols=4, row=r)
        r = self.pop_buttons(w, [("아래 이중선", lambda: h.border_side("bottom", "double")),
                                 ("상좌우 굵게", h.border_top_lr_thick)], cols=4, row=r, title="그 밖에")
        self.close_btn(w, r)

    def dlg_shade(self):
        w = self.popup("배경색 (선택한 셀)")
        h = self.hwp
        items = []
        for bg, fg, name in SHADES:
            hexbg = "#%02x%02x%02x" % bg
            hexfg = "#%02x%02x%02x" % fg
            items.append((name, (lambda bg=bg, fg=fg: h.fill_with_text(bg, fg)), {"bg": hexbg, "fg": hexfg, "width": 7}))
        items.append(("배경 지우기", lambda: h.cell_fill(None), {"width": 7}))
        r = self.pop_buttons(w, items, cols=5)
        self.close_btn(w, r, cols=5)

    def dlg_mass(self):
        w = self.popup("대량 계산 (선택한 셀)")
        e = self.entry(w, "값", 0, "100", 10)
        h = self.hwp

        def op(o):
            try:
                v = float(e.get().replace(",", ""))
            except ValueError:
                v = 0
            return lambda: h.cells_math(o, v)

        r = self.pop_buttons(w, [("더하기", op("+")), ("빼기", op("-")), ("곱하기", op("*")), ("나누기", op("/")),
                                 ("반올림", lambda: h.cells_math("round", 0))], cols=5, row=1)
        self.close_btn(w, r, cols=5)

    def dlg_sort(self):
        w = self.popup("셀 정렬 (선택한 셀)")
        h = self.hwp
        r = self.pop_buttons(w, [("가나다순", lambda: h.cells_sort("asc")), ("가나다 역순", lambda: h.cells_sort("desc")),
                                 ("숫자 작은 순", lambda: h.cells_sort("num_asc")), ("숫자 큰 순", lambda: h.cells_sort("num_desc"))],
                             cols=2)
        self.close_btn(w, r, cols=2)

    def pick_pictures(self, background):
        paths = filedialog.askopenfilenames(parent=self.root, title="사진 고르기",
                                            filetypes=[("사진", "*.png *.jpg *.jpeg *.bmp *.gif")])
        if paths:
            self.call(lambda: self.hwp.pictures(list(paths), background), "사진 넣기")

    # ---------------- 정리 ----------------
    def dlg_around(self):
        w = self.popup("앞뒤 붙이기 (선택한 줄·셀마다)")
        e = self.entry(w, "글자", 0, "", 24)
        h = self.hwp
        r = self.pop_buttons(w, [
            ("앞에 붙이기", lambda: h.transform(lambda l: logic.add_around(l, front=e.get()))),
            ("뒤에 붙이기", lambda: h.transform(lambda l: logic.add_around(l, back=e.get()))),
            ("이 글자 지우기", lambda: h.transform(lambda l: logic.remove_text(l, e.get()))),
        ], cols=3, row=1)
        self.close_btn(w, r, cols=3)

    def dlg_replace(self):
        w = self.popup("바꾸기 (선택 범위 안에서만)")
        tk.Label(w, text="찾을 말", font=FONT_B, bg="white").grid(row=0, column=0)
        tk.Label(w, text="바꿀 말", font=FONT_B, bg="white").grid(row=0, column=1)
        pairs = []
        for i in range(3):
            a = tk.Entry(w, font=FONT, width=16, relief="solid", bd=1)
            b = tk.Entry(w, font=FONT, width=16, relief="solid", bd=1)
            a.grid(row=i + 1, column=0, padx=2, pady=2)
            b.grid(row=i + 1, column=1, padx=2, pady=2)
            pairs.append((a, b))
        h = self.hwp

        def go():
            ps = [(a.get(), b.get()) for a, b in pairs]
            self.call(lambda: h.transform(lambda t: logic.replace_pairs(t, ps), per_line=False), "바꾸기", parent=w)

        tk.Button(w, text="바꾸기", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=10,
                  command=go).grid(row=4, column=0, sticky="w", pady=(8, 0))
        tk.Button(w, text="닫기", font=FONT, relief="groove", bg="white", width=8,
                  command=w.destroy).grid(row=4, column=1, sticky="e", pady=(8, 0))

    def dlg_ratio(self):
        w = self.popup("금액 비율")
        tk.Label(w, text="이름(선택)", font=FONT_B, bg="white").grid(row=0, column=0)
        tk.Label(w, text="금액", font=FONT_B, bg="white").grid(row=0, column=1)
        rows = []
        for i in range(6):
            a = tk.Entry(w, font=FONT, width=12, relief="solid", bd=1)
            b = tk.Entry(w, font=FONT, width=14, relief="solid", bd=1)
            a.grid(row=i + 1, column=0, padx=2, pady=1)
            b.grid(row=i + 1, column=1, padx=2, pady=1)
            rows.append((a, b))
        rows[0][0].insert(0, "국비")
        rows[1][0].insert(0, "시비")

        def go():
            data = [(a.get().strip(), logic.to_number(b.get())) for a, b in rows if b.get().strip()]
            data = [(n, v) for n, v in data if v is not None]
            if not data:
                messagebox.showinfo(TITLE, "금액을 넣어 주세요.", parent=w)
                return
            try:
                ps = logic.percents([v for _, v in data])
            except ValueError as e:
                messagebox.showinfo(TITLE, str(e), parent=w)
                return
            if all(n for n, _ in data):
                text = ", ".join("{} {}".format(n, logic.pct_text(p)) for (n, _), p in zip(data, ps))
            else:
                text = ", ".join(logic.pct_text(p) for p in ps)
            self.call(lambda: self.hwp.insert("({})".format(text)), "금액 비율", parent=w)

        tk.Button(w, text="커서 자리에 넣기", font=FONT_B, bg=NAVY, fg="white", relief="flat",
                  command=go).grid(row=7, column=0, sticky="w", pady=(8, 0))
        tk.Button(w, text="닫기", font=FONT, relief="groove", bg="white", width=8,
                  command=w.destroy).grid(row=7, column=1, sticky="e", pady=(8, 0))

    def dlg_date_insert(self):
        w = self.popup("날짜 넣기")
        h = self.hwp
        today = datetime.date.today()
        days = [("오늘", today), ("내일", today + datetime.timedelta(1)), ("어제", today - datetime.timedelta(1))]
        r = 0
        for name, d in days:
            items = [(logic.date_fmt(d, st), (lambda d=d, st=st: h.insert(logic.date_fmt(d, st))), {"width": 22, "font": FONT_S})
                     for st, _ in logic.DATE_STYLES]
            r = self.pop_buttons(w, items, cols=4, title=name, row=r)
        periods = ["이번 주", "다음 주", "지난주", "이번 달", "다음 달", "지난달", "올해", "내년", "작년"]
        tk.Label(w, text="기간", font=FONT_B, fg=NAVY, bg="white").grid(row=r, column=0, sticky="w", pady=(6, 2))
        r += 1
        for p in periods:
            a, b = logic.named_period(p)
            tk.Label(w, text=p, font=FONT, bg="white").grid(row=r, column=0, sticky="w")
            for j, st in enumerate(("dotw", "dot", "full")):
                txt = logic.period_text(a, b, st)
                tk.Button(w, text=txt, font=FONT_S, relief="groove", bg="white", width=27,
                          command=lambda t=txt: self.call(lambda: h.insert(t), "날짜 넣기", parent=w)
                          ).grid(row=r, column=j + 1, padx=1, pady=1, sticky="ew")
            r += 1
        r = self.pop_buttons(w, [("지금 시각 (분)", lambda: h.insert(logic.now_text())),
                                 ("지금 시각 (초)", lambda: h.insert(logic.now_text(True)))],
                             cols=4, title="지금 시각", row=r)
        self.close_btn(w, r)

    def dlg_date_convert(self):
        w = self.popup("날짜 바꾸기 (선택한 글·셀 속 날짜를 모두)")
        h = self.hwp
        items = [(ex, (lambda st=st: h.do_convert_dates(st)), {"width": 20}) for st, ex in logic.CONVERT_STYLES]
        r = self.pop_buttons(w, items, cols=2)
        self.close_btn(w, r, cols=2)

    def dlg_date_calc(self):
        w = self.popup("날짜 계산기")
        ea = self.entry(w, "시작일", 0, logic.today_text(), 18)
        eb = self.entry(w, "종료일", 1, logic.today_text(), 18)
        out = tk.Label(w, text="", font=FONT_B, fg="#1a7f37", bg="white", justify="left")
        out.grid(row=2, column=0, columnspan=4, sticky="w", pady=4)

        def diff():
            try:
                a, b = logic.parse_date_input(ea.get()), logic.parse_date_input(eb.get())
            except ValueError as e:
                out.config(text=str(e), fg="#c0392b")
                return
            n = (b - a).days
            out.config(text="{} ~ {}\n{}일 차이 (시작일 포함 {}일)".format(logic.date_fmt(a, "dotw"), logic.date_fmt(b, "dotw"),
                                                                    n, n + 1), fg="#1a7f37")

        en = self.entry(w, "며칠 뒤", 3, "30", 8)

        def after():
            try:
                a = logic.parse_date_input(ea.get())
                n = int(en.get())
            except ValueError as e:
                out.config(text=str(e), fg="#c0392b")
                return
            d = a + datetime.timedelta(days=n)
            out.config(text="시작일로부터 {}일 뒤: {}".format(n, logic.date_fmt(d, "dotw")), fg="#1a7f37")

        tk.Button(w, text="일수 계산", font=FONT, relief="groove", bg="white", command=diff).grid(row=4, column=0, sticky="w", pady=4)
        tk.Button(w, text="○일 뒤 날짜", font=FONT, relief="groove", bg="white", command=after).grid(row=4, column=1, sticky="w", pady=4)
        self.close_btn(w, 5)

    # ---------------- 이동 ----------------
    def dlg_page_number(self):
        w = self.popup("쪽번호 이어서")
        e = self.entry(w, "시작 번호", 0, "2", 8)

        def go():
            try:
                n = int(e.get())
            except ValueError:
                return
            self.call(lambda: self.hwp.page_new_number(n), "쪽번호", parent=w)
            w.destroy()

        tk.Button(w, text="적용", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=8,
                  command=go).grid(row=1, column=1, sticky="w", pady=(8, 0))
        self.close_btn(w, 1)

    # ---------------- 편리 ----------------
    def dlg_mailmerge(self):
        w = self.popup("메일머지 필드 넣기")
        tk.Label(w, text="커서 자리에 '필드' 칸을 심습니다. 다 심은 뒤 한글 [도구] → [메일 머지]로 명단을 연결하세요.",
                 font=FONT_S, fg=MUTED, bg="white", wraplength=px(360), justify="left").grid(row=0, column=0, columnspan=5, sticky="w")
        items = [("필드{}".format(i), (lambda i=i: self.hwp.mailmerge_field(i)), {"width": 6}) for i in range(1, 21)]
        r = self.pop_buttons(w, items, cols=5, row=1)
        self.close_btn(w, r, cols=5)

    def dlg_toc(self):
        w = self.popup("목차 만들기")
        tk.Label(w, text="커서를 목차 넣을 자리에 두고, 기준 크기 이상인 제목 줄을 모읍니다.", font=FONT_S, fg=MUTED,
                 bg="white").grid(row=0, column=0, columnspan=4, sticky="w")
        e = self.entry(w, "기준 크기(pt)", 1, "16", 8)

        def go():
            try:
                s = float(e.get())
            except ValueError:
                s = 16
            n = self.call(lambda: self.hwp.make_toc(s), "목차 만들기", parent=w)
            if n:
                messagebox.showinfo(TITLE, "제목 {}개로 목차를 만들었습니다.".format(n), parent=w)
                w.destroy()

        tk.Button(w, text="만들기", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=8,
                  command=go).grid(row=2, column=1, sticky="w", pady=(8, 0))
        self.close_btn(w, 2)

    def dlg_memo(self):
        w = self.popup("메모")
        h = self.hwp
        r = self.pop_buttons(w, [("메모 넣기", lambda: h.memo("add")), ("선택 글을 메모로", lambda: h.memo("from_sel")),
                                 ("메모 보기/숨기기", lambda: h.memo("view")), ("메모 지우기", lambda: h.memo("del"))],
                             cols=2)
        self.close_btn(w, r, cols=2)

    def dlg_purify(self):
        found = self.call(self.hwp.purify_scan, "공문 언어 순화")
        if found is None:
            return
        if not found:
            messagebox.showinfo(TITLE, "바꿀 만한 행정 용어를 찾지 못했습니다.")
            return
        w = self.popup("공문 언어 순화")
        tk.Label(w, text="문서에서 찾은 행정 용어 {}개 (체크한 것만 바꿉니다)".format(len(found)), font=FONT_B, fg=NAVY,
                 bg="white").grid(row=0, column=0, columnspan=3, sticky="w")
        vars_ = []
        for i, (a, b, c) in enumerate(found):
            v = tk.BooleanVar(value=True)
            tk.Checkbutton(w, variable=v, bg="white").grid(row=i + 1, column=0)
            tk.Label(w, text="{} → {}".format(a, b), font=FONT, bg="white", anchor="w", width=26).grid(row=i + 1, column=1, sticky="w")
            tk.Label(w, text="{}곳".format(c), font=FONT_S, fg=MUTED, bg="white").grid(row=i + 1, column=2)
            vars_.append((v, a, b))

        def go():
            def job():
                for v, a, b in vars_:
                    if v.get():
                        self.hwp.replace_all(a, b)
            self.call(job, "순화어 바꾸기", parent=w)
            w.destroy()

        r = len(found) + 1
        tk.Button(w, text="바꾸기", font=FONT_B, bg=NAVY, fg="white", relief="flat", width=10,
                  command=go).grid(row=r, column=1, sticky="w", pady=(8, 0))
        self.close_btn(w, r, cols=3)

    # ---------------- 수료증 ----------------
    def dlg_cert(self):
        win = self.popup("수료증 만들기")
        pad = {"padx": 2, "pady": 3}
        tk.Label(win, text="① 수강생 명단", font=FONT_B, fg=NAVY, bg="white").grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        tk.Label(win, text="칸에 직접 쓰거나, 엑셀에서 세 칸을 복사해 첫 칸에 붙여 넣거나, [엑셀 불러오기]를 누르세요",
                 font=FONT_S, fg=MUTED, bg="white").grid(row=1, column=0, columnspan=2, sticky="w")

        # 명단 표 (소속 · 직급 · 성명) — 스크롤
        box = tk.Frame(win, bg="white", relief="solid", bd=1)
        box.grid(row=2, column=0, columnspan=2, sticky="we", pady=4)
        COLS = (("소속", 30), ("직급", 12), ("성명", 12))
        head = tk.Frame(box, bg="#eef1fa")
        head.pack(fill="x")
        for j, (label, _w) in enumerate(COLS):
            tk.Label(head, text=label, bg="#eef1fa", font=FONT_B, anchor="w").grid(row=0, column=j + 1, sticky="w", padx=1, pady=2)
        body = tk.Frame(box, bg="white")
        body.pack(fill="both")
        cv = tk.Canvas(body, bg="white", height=px(230), highlightthickness=0, width=10)
        sb = tk.Scrollbar(body, orient="vertical", command=cv.yview)
        inner = tk.Frame(cv, bg="white")
        inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=inner, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        def wheel(ev):
            cv.yview_scroll(-1 if ev.delta > 0 else 1, "units")
        cv.bind("<MouseWheel>", wheel)
        inner.bind("<MouseWheel>", wheel)

        rows = []                                   # [[소속 Entry, 직급 Entry, 성명 Entry], ...]
        bar = tk.Frame(win, bg="white")
        bar.grid(row=3, column=0, columnspan=2, sticky="we")
        count = tk.Label(bar, text="인원: 0명", font=FONT_B, bg="white", fg="#1a7f37")
        count.pack(side="left")
        state = {"people": []}

        def refresh(_e=None):
            people = []
            for r in rows:
                org, rank, name = (c.get().strip() for c in r)
                if name:
                    people.append([org, rank, name])
            state["people"] = people
            count.config(text="인원: {}명".format(len(people)))

        def add_row():
            i = len(rows)
            tk.Label(inner, text=str(i + 1), width=3, bg="white", fg=MUTED, font=FONT_S).grid(row=i, column=0)
            cells = []
            for j, (_label, wdt) in enumerate(COLS):
                en = tk.Entry(inner, font=FONT, width=wdt + 2, relief="solid", bd=1)
                en.grid(row=i, column=j + 1, padx=1, pady=1, sticky="w")
                en.bind("<KeyRelease>", refresh)
                en.bind("<Return>", lambda _e, i=i, j=j: go(i + 1, j))
                en.bind("<Down>", lambda _e, i=i, j=j: go(i + 1, j))
                en.bind("<Up>", lambda _e, i=i, j=j: go(i - 1, j))
                en.bind("<FocusIn>", lambda _e, i=i: (len(rows) - 1 == i) and add_row())   # 마지막 줄이면 한 줄 늘림
                en.bind("<<Paste>>", lambda _e, i=i, j=j: paste(i, j))
                en.bind("<MouseWheel>", wheel)
                cells.append(en)
            rows.append(cells)
            return cells

        def go(i, j):
            if i < 0:
                return "break"
            while i >= len(rows):
                add_row()
            rows[i][j].focus_set()
            inner.update_idletasks()
            # 보이게 스크롤
            y = rows[i][j].winfo_y()
            h = max(inner.winfo_height(), 1)
            cv.yview_moveto(max(0, (y - 100) / h))
            return "break"

        def fill(start_i, start_j, data):
            """data: [[...], ...] 를 (start_i, start_j)부터 채움"""
            for di, vals in enumerate(data):
                i = start_i + di
                while i >= len(rows):
                    add_row()
                for dj, v in enumerate(vals):
                    j = start_j + dj
                    if j > 2:
                        break
                    rows[i][j].delete(0, "end")
                    rows[i][j].insert(0, v)
            if len(rows) <= start_i + len(data):
                add_row()
            refresh()

        def paste(i, j):
            try:
                clip = win.clipboard_get()
            except Exception:
                return None
            if "\t" not in clip and "\n" not in clip.strip("\r\n"):
                return None                           # 한 칸짜리는 보통 붙여 넣기
            data = []
            for line in clip.replace("\r\n", "\n").rstrip("\n").split("\n"):
                cells = [c.strip() for c in line.split("\t")]
                if any(c in logic._HEADER_WORDS for c in cells):
                    continue                          # 머리줄 건너뜀
                if not any(cells):
                    continue
                data.append(cells)
            fill(i, j, data)
            return "break"

        def clear_all():
            for r in rows:
                for c in r:
                    c.delete(0, "end")
            cv.yview_moveto(0)
            refresh()

        for _ in range(10):
            add_row()
        # 머리줄 칸 너비를 입력 칸에 맞추고, 표가 다 보이게 너비 지정
        inner.update_idletasks()
        num_w = inner.grid_bbox(0, 0)[2]
        head.grid_columnconfigure(0, minsize=num_w)
        for j in range(3):
            head.grid_columnconfigure(j + 1, minsize=rows[0][j].winfo_reqwidth() + 2)
        cv.configure(width=inner.winfo_reqwidth())

        def pick_excel():
            path = filedialog.askopenfilename(parent=win, title="명단 엑셀 불러오기", filetypes=[("엑셀 파일", "*.xlsx *.xlsm")])
            if not path:
                return
            try:
                import openpyxl
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                data = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
                wb.close()
                people = logic.parse_roster_rows(data)
                clear_all()
                fill(0, 0, people)
            except Exception:
                log("엑셀 읽기 오류\n" + traceback.format_exc())
                messagebox.showerror("수료증 만들기", "엑셀 파일을 읽지 못했습니다. (.xls는 .xlsx로 저장해서 골라주세요)", parent=win)

        def get_template():
            try:
                folder = hwpctl.Hwp._docs_dir()
                path = os.path.join(folder, "수료증_명단양식.xlsx")
                if not os.path.exists(path):
                    logic.cert_excel_template(path)
                os.startfile(path)
            except Exception:
                log("명단 양식 오류\n" + traceback.format_exc())
                messagebox.showerror("수료증 만들기", "엑셀 양식을 만들지 못했습니다.", parent=win)

        for label, fn in (("모두 지우기", clear_all), ("엑셀 불러오기", pick_excel), ("엑셀 양식 받기", get_template)):
            tk.Button(bar, text=label, font=FONT, relief="groove", bg="white", command=fn).pack(side="right", padx=2)

        # ② 교육 정보
        tk.Label(win, text="② 교육 정보 (모두 같은 값)", font=FONT_B, fg=NAVY, bg="white").grid(row=4, column=0, columnspan=2, sticky="w", pady=(10, 3))
        today = datetime.date.today()

        def lab(r, text):
            tk.Label(win, text=text, font=FONT, bg="white", width=9, anchor="w").grid(row=r, column=0, sticky="w", pady=2)

        def ent(parent, default, width):
            e = tk.Entry(parent, font=FONT, width=width, relief="solid", bd=1)
            e.insert(0, default)
            return e

        lab(5, "과정명")
        e_course = ent(win, "", 48)
        e_course.grid(row=5, column=1, sticky="w", pady=2)

        lab(6, "교육일 · 시간")
        tline = tk.Frame(win, bg="white")
        tline.grid(row=6, column=1, sticky="w", pady=2)
        e_day = ent(tline, logic.date_fmt(today, "dot"), 14)
        e_day.pack(side="left")
        e_from = ent(tline, "14:00", 6)
        e_from.pack(side="left", padx=(8, 0))
        tk.Label(tline, text="~", font=FONT, bg="white").pack(side="left", padx=2)
        e_to = ent(tline, "17:00", 6)
        e_to.pack(side="left")
        tk.Label(tline, text="  점심(12~13시)은 빼고 계산", font=FONT_S, fg=MUTED, bg="white").pack(side="left")

        lab(7, "수강기간")
        e_period = ent(win, "", 48)
        e_period.grid(row=7, column=1, sticky="w", pady=2)

        def period_update(_e=None):
            txt = logic.cert_period_text(e_day.get(), e_from.get(), e_to.get())
            if txt:
                e_period.delete(0, "end")
                e_period.insert(0, txt)
        for e in (e_day, e_from, e_to):
            e.bind("<KeyRelease>", period_update)
        period_update()

        lab(8, "교육구분")
        e_kind = ent(win, "오프라인 교육", 48)
        e_kind.grid(row=8, column=1, sticky="w", pady=2)
        lab(9, "발급일")
        e_issue = ent(win, logic.date_fmt(today, "dot"), 48)
        e_issue.grid(row=9, column=1, sticky="w", pady=2)
        lab(10, "시작 번호")
        e_no = ent(win, "{}-001".format(today.year), 48)
        e_no.grid(row=10, column=1, sticky="w", pady=2)
        tk.Label(win, text="시작 번호 예: 2026-303 → 다음 사람부터 2026-304, 2026-305 …  (숫자만 쓰면 올해 연도)", font=FONT_S, fg=MUTED,
                 bg="white").grid(row=11, column=0, columnspan=2, sticky="w")

        def make():
            refresh()
            people = state["people"]
            if not people:
                messagebox.showinfo("수료증 만들기", "명단을 먼저 넣어 주세요. (성명 칸이 빈 줄은 빠집니다)", parent=win)
                return
            course = e_course.get().strip()
            if not course:
                messagebox.showinfo("수료증 만들기", "과정명을 입력해 주세요.", parent=win)
                return
            try:
                numbers = logic.cert_numbers(e_no.get(), len(people))
            except ValueError as err:
                messagebox.showinfo("수료증 만들기", str(err), parent=win)
                return
            common = {"과정명": course, "수강기간": e_period.get().strip(), "교육구분": e_kind.get().strip(),
                      "발급일": logic.cert_date_norm(e_issue.get())}
            res = self.call(lambda: self.hwp.do_make_certs(os.path.join(FORMS, "cert.hwp"), people, common, numbers),
                            "수료증 만들기", parent=win)
            if res:
                dst, missing = res
                log("수료증: {}명 → {}".format(len(people), dst))
                msg = "{}명의 수료증을 만들었습니다.\n고칠 곳이 있으면 바꿔서 다시 만드세요.".format(len(people))
                if missing:
                    msg += "\n\n※ 양식에서 찾지 못해 채우지 않은 칸: " + ", ".join(missing)
                self.notice("수료증을 만들었습니다", msg, parent=win)

        btns = tk.Frame(win, bg="white")
        btns.grid(row=12, column=0, columnspan=2, sticky="e", pady=10)
        tk.Button(btns, text="닫기", font=FONT, relief="groove", bg="white", width=8, command=win.destroy).pack(side="left", padx=4)
        tk.Button(btns, text="만들기", font=FONT_B, relief="flat", bg=NAVY, fg="white", width=10, command=make).pack(side="left", padx=4)


def main():
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Incham.Office.Trial")
    except Exception:
        pass
    log("시작 (버전 {})".format(VERSION))
    make_shortcut()
    global UI_BIG, S
    S = set_dpi_aware()                       # 창을 만들기 전에
    App.UPD_W = px(380)
    if UI_OK:
        ui.S = S
        try:
            ui.CRISP = styles.load().get("edge", "crisp") != "smooth"
        except Exception:
            pass
        try:
            ui.ctk.set_widget_scaling(S)
        except Exception:
            pass
    try:
        st = styles.load()
    except Exception:
        st = {}
    today = datetime.date.today()
    season = today.month == 12 and today.day <= 25
    if st.get("theme") == "크리스마스" and st.get("xmas_auto") and not season:   # 12월 26일 → 원래 테마로
        st["theme"] = st.pop("xmas_prev", "남색")
        st.pop("xmas_auto", None)
        styles.save(st)
    th = apply_theme(st.get("theme"))         # [설정] 테마·글자 크기는 창을 만들기 전에
    App.HDR_TOP, App.HDR_BOT, App.TILE = th["HDR_TOP"], th["HDR_BOT"], th["TILE"]
    UI_BIG = 1 if st.get("big_font") else 0
    import time as _t
    t0 = _t.time()
    root = tk.Tk()
    root.withdraw()                          # 다 만든 뒤 (지난번 자리에) 보여 줌
    load_ui_fonts(root)
    app = App(root)
    app.place_main()
    root.deiconify()
    root.update_idletasks()
    log("화면 준비 {:.2f}초 (둥근 부품 {}, 배율 {:.0f}%)".format(_t.time() - t0, "사용" if UI_OK else "없음", S * 100))
    app.use_styled_messages()                # 안내·오류 창을 모두 같은 모양으로
    root.after(500, app.maybe_signup)        # 처음 켰을 때 사용자 등록
    if season and st.get("theme") != "크리스마스" and st.get("xmas_asked") != today.year:
        root.after(2500, app.ask_xmas)       # 12월 1~25일: 크리스마스 테마로 바꿀지 한 번 물음
    if app.store.get("auto_update", True):
        root.after(3000, app.check_update)   # 켜고 3초 뒤 조용히 새 버전 확인
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        fatal("프로그램을 시작하지 못했습니다.\n" + traceback.format_exc())
