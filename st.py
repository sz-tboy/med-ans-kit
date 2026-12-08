# -*- coding: utf-8 -*-
"""
医学生电脑刷题台  MedStudent Quiz Desk
桌面端医学题库练习软件  Python + Tkinter + Pillow

功能概览
  首页    ：中央入口宫格 1-10（题库管理 / 开始刷题 / 7 个预留 / 设置），底部统计条
  题库管理：导入 Markdown / Word(.docx) 题库，列表展示、删除、查看题目
  刷题页  ：题干+选项单题展示 / 右侧答题卡 / 底部上一题·下一题 / 顶部样式设置
  判分    ：提交后自动判对错，显示正确答案（不提供解析）
  答题卡  ：正确浅绿、错误浅红、未答浅灰，点击跳题
  快捷键  ：Enter 下一题，← → 切题
"""

import os
import re
import sys
import json
import time
import random
import shutil
import subprocess
import platform
import zipfile
import socket
import threading
import urllib.request
import urllib.error
import datetime
import hashlib
import webbrowser
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox

try:
    from PIL import Image, ImageDraw, ImageFont, ImageTk
    PIL_OK = True
except Exception:
    PIL_OK = False

APP_NAME = "医学生电脑刷题平台"
APP_VERSION = "1.0.0"

# ---------------------------------------------------------------- 使用说明文本
INTRO_TEXT = (
    "本程序用于医学题库的导入与刷题练习，特色功能：\n\n"
    "  1. 题库导入：目前支持Word(.docx)，\n"
    "     按答案自动判断题型——单个字母为单选题，多个字母为多选题，\n"
    "     无选项或答案为「无」则按主观题处理。\n"
    "     务必保证答案附在每题后，格式一定要是“答案：X”\n\n"
    "  2. 题目字体：在「设置」中可为题干与选项单独指定 .ttf 字体，\n"
    "     首页入口文字字体随之改变。\n\n"
    "  3. 快捷键：Enter 下一题，左右方向键切题。\n\n"
    "  4. 整理题库：点下方「复制AI提示词」，把提示词粘到任意 AI 里，\n"
    "     再附上你的题库文档，AI 会整理成可直接导入的题库格式。\n\n"
    "本程序解决了主流刷题平台的痛点：\n\n"
    "  1. “PC用户与狗不得入内”\n"
    "  2. 刷题时不能直接配合AI解析\n"
    "  3. 不能调整刷题背景颜色和字体类型\n\n"
    "说明随时可在「设置」页点「查看使用说明」重新打开。\n\n"
    "                                               by 奇世俗人"
)
AI_IMPORT_PROMPT = "帮我整理题库，不论是单选、多选还是主观题，均按顺序排列，若为B型题也改为普通单选题，即每道题都分别单独给出所有选项，答案附在每题后（“答案：X”），主观题也直接把答案放进X里，输出Word文档，任何其他内容都不要输出"
APP_INST = None        # App 单例引用，供 PIL 渲染层读取当前字体设置
APP_DIR = os.path.join(os.path.expanduser("~"), ".medquiz")
BANK_DIR = os.path.join(APP_DIR, "banks")
STAT_FILE = os.path.join(APP_DIR, "stats.json")
CONF_FILE = os.path.join(APP_DIR, "config.json")
FONT_DIR = os.path.join(APP_DIR, "fonts")
CACHE_DIR = os.path.join(APP_DIR, "cache")
STATE_DIR = os.path.join(APP_DIR, "state")   # 答题状态持久化（按题库分文件）
DATA_DIR = APP_DIR
XLFD_DIR = "/usr/share/fonts/X11"          # X11 位图字体目录（tk 能直接加载的只有 pcf）
USER_FONT_DIR = os.path.expanduser(
    "~/.local/share/fonts" if os.name != "nt"
    else os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "Fonts"))

# ---------------------------------------------------------------- 主题定义
THEMES = {
    "light": {"name": "浅色", "bg": "#FFFFFF", "panel": "#F5F6F8", "card": "#FFFFFF",
              "fg": "#1F2329", "sub": "#6B7280", "border": "#DCDFE4", "accent": "#2F6FB0",
              "right": "#DFF2E4", "wrong": "#FADCDF", "blank": "#EDEEF0", "answered": "#C7E7CF", "k_s": "#DCE7F3", "k_m": "#E8DEF3", "k_x": "#F0E6D2"},
    "dark": {"name": "深色", "bg": "#1E1F22", "panel": "#26282D", "card": "#2B2E34",
             "fg": "#E6E8EB", "sub": "#9AA0A8", "border": "#3C4046", "accent": "#5B9BD5",
             "right": "#2C4A38", "wrong": "#4E2F33", "blank": "#3A3D43", "answered": "#3E6B4C", "k_s": "#2E4A66", "k_m": "#4A3B63", "k_x": "#5A4A2E"},
    "green": {"name": "浅绿色", "bg": "#F0F6EE", "panel": "#E3EEE0", "card": "#FBFEFA",
              "fg": "#1F2A22", "sub": "#5E7065", "border": "#C6D8C0", "accent": "#3F7D55",
              "right": "#D6ECD9", "wrong": "#F3DCDC", "blank": "#E7EDE4", "answered": "#C4E4C9", "k_s": "#D8E4EE", "k_m": "#E6DBF0", "k_x": "#EFE3CE"},
    "paper": {"name": "纸黄色", "bg": "#F7F1E3", "panel": "#EFE6D2", "card": "#FFFDF7",
              "fg": "#2B2620", "sub": "#7C6F5A", "border": "#DFD2B8", "accent": "#9A6B2F",
              "right": "#DCEBCE", "wrong": "#F0D6D0", "blank": "#EDE4D1", "answered": "#CFE3BE", "k_s": "#DCE7F3", "k_m": "#E8DEF3", "k_x": "#E8DCC0"},
}
THEME_KEYS = ["light", "dark", "green", "paper"]

# 字体列表在运行时读取系统真实字体（见 _list_fonts），这里仅作兜底
CN_FONTS = ["系统默认"]
EN_FONTS = ["系统默认"]

SLOT_TITLE = {2: "错题本", 3: "收藏夹", 4: "模拟考试", 5: "知识点速记",
              6: "学习统计", 7: "笔记", 8: "背诵卡", 9: "笔记导出"}

# ---------------------------------------------------------------- AI 解答
DEFAULT_AI = {
    "ai_base_url": "https://api.deepseek.com/v1",
    "ai_api_key": "",
    "ai_model": "deepseek-chat",
    "ai_prompt": (
        "你是医学考试辅导老师。下面这道医学题目没有提供参考答案，请你自行判断："
        "先给出你认为正确的选项，再逐条解析各个选项为什么对或错，"
        "最后给出一句话的考点小结。要求表述严谨、用词符合医学规范，篇幅简洁。"
    ),
    "ai_temperature": 0.3,
    "ai_timeout": 60,
}
AI_PLACEHOLDER = "{question}"      # 提示词中可用该占位符插入题目全文


# ---------------------------------------------------------------- 工具函数
def ensure_dirs():
    os.makedirs(BANK_DIR, exist_ok=True)
    os.makedirs(STATE_DIR, exist_ok=True)


def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------------------------------------------------------- 题库缓存层
# 千题级题库每次启动都重跑一遍正则解析太慢：按「路径 + 大小 + 修改时间」做键，
# 把解析结果落成 json 缓存，源文件没变就直接读缓存，跳过整轮正则。
CACHE_DIRNAME = "cache"
CACHE_VERSION = 1
SHEET_COLS = 10           # 答题卡每行固定题数（用户指定）
SHEET_CELL = 30           # 答题卡格子边长（px）
SHEET_PADX = 8            # 答题卡左右留白（px），与第一格起点保持一致
SHEET_GAP = 4             # 格子间距（px），横向与纵向通用
SHEET_COL_W = SHEET_CELL + SHEET_GAP   # 列宽 = 格宽 + 间距，画格子和算总宽共用这一套数


SHEET_MIN_W = 2 * SHEET_PADX + SHEET_COLS * SHEET_COL_W + 20   # 栏最小宽度，窗口过窄时也挤不掉第 10 列
SHEET_HEAD_H = 24         # 分组标题行高（px）
SHEET_MIN_H = 120         # 答题卡最小高度（px），题少时撑住版面


def cache_key_for(path):
    try:
        st = os.stat(path)
        raw = "%s|%d|%d|%d" % (os.path.abspath(path), st.st_size,
                               int(st.st_mtime), CACHE_VERSION)
        return hashlib.md5(raw.encode("utf-8")).hexdigest()
    except Exception:
        return ""


def cache_path_for(path):
    d = os.path.join(os.path.dirname(path), CACHE_DIRNAME)
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    base = re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(path)) or "bank"
    return os.path.join(d, "%s.%s.json" % (base, cache_key_for(path)[:12]))


def load_bank_cache(path):
    """命中返回 Question 列表；未命中或损坏返回 None"""
    key = cache_key_for(path)
    if not key:
        return None
    cp = cache_path_for(path)
    if not os.path.exists(cp):
        return None
    try:
        with open(cp, "r", encoding="utf-8") as f:
            d = json.load(f)
        if d.get("key") != key:
            return None
        return [Question.from_dict(x) for x in d.get("questions", [])]
    except Exception:
        return None


def save_bank_cache(path, questions):
    key = cache_key_for(path)
    if not key:
        return
    try:
        with open(cache_path_for(path), "w", encoding="utf-8") as f:
            json.dump({"key": key,
                       "questions": [q.to_dict() for q in questions]},
                      f, ensure_ascii=False)
        prune_bank_cache(path)
    except Exception:
        pass


def prune_bank_cache(path, keep=6):
    """同一源文件只保留最近几份缓存，换一版题库不会留下僵尸缓存文件"""
    try:
        d = os.path.join(os.path.dirname(path), CACHE_DIRNAME)
        base = re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(path)) or "bank"
        pref = base + "."
        files = [os.path.join(d, n) for n in os.listdir(d)
                 if n.startswith(pref) and n.endswith(".json")]
        files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        for old in files[keep:]:
            try:
                os.remove(old)
            except Exception:
                pass
    except Exception:
        pass


def _do_import_one(src):
    """后台线程执行单个题库导入：拷贝 -> 解析(走缓存) -> 回填。
    返回 (ok_item_or_None, fail_item_or_None, bank_or_None)"""
    ext = os.path.splitext(src)[1].lower()
    if ext == ".doc":
        return None, (os.path.basename(src), "旧版 .doc 不支持，请另存为 .docx"), None
    dst = os.path.join(BANK_DIR, sanitize_name(
        os.path.splitext(os.path.basename(src))[0], ext))
    shutil.copyfile(src, dst)
    b = Bank(dst, lazy=True)
    if not b.questions:                     # lazy 后为空说明需要真解析
        b.ensure_loaded()
        if b.questions:
            save_bank_cache(dst, b.questions)
    if b.count == 0:
        try:
            os.remove(dst)
        except Exception:
            pass
        return None, (os.path.basename(src), "未解析到任何题目，请检查格式"), None
    return (b.name, b.count), None, b


# ---------------------------------------------------------------- AI 解答
def question_full_text(q):
    """把题干、选项拼成一段完整题目文本，用于发给 AI（不附带参考答案）"""
    if q is None:
        return ""
    lines = [q.stem or ""]
    for ch, val in (q.options or []):
        lines.append("%s. %s" % (ch, val))
    return "\n".join(lines)


def build_ai_messages(q, conf):
    sys_prompt = (conf.get("ai_prompt") or "").strip() or DEFAULT_AI["ai_prompt"]
    body = question_full_text(q)
    if AI_PLACEHOLDER in sys_prompt:
        user_text = sys_prompt.replace(AI_PLACEHOLDER, body)
        system_text = "你是医学考试辅导老师。"
    else:
        system_text = sys_prompt
        user_text = "请解答下面这道题目：\n\n" + body
    return [
        {"role": "system", "content": system_text},
        {"role": "user", "content": user_text},
    ]


def normalize_base_url(url):
    """拼出 chat/completions 端点；用户填了 /v1 或完整路径都能正确识别"""
    u = (url or "").strip().rstrip("/")
    if not u:
        u = DEFAULT_AI["ai_base_url"]
    if u.endswith("/chat/completions"):
        return u
    if u.endswith("/v1") or re.search(r"/v\d+$", u):
        return u + "/chat/completions"
    return u + "/v1/chat/completions"


def extract_ai_content(data):
    """从响应 JSON 中取正文，兼容 OpenAI / 部分国产接口的字段差异"""
    try:
        ch = data.get("choices") or []
        if ch:
            msg = ch[0].get("message") or {}
            txt = msg.get("content")
            if txt:
                return txt.strip()
            if ch[0].get("text"):
                return str(ch[0]["text"]).strip()
        if data.get("content"):
            return str(data["content"]).strip()
    except Exception:
        pass
    return ""


def ai_http_error(err):
    """把 urllib 的异常翻译成人话"""
    body = ""
    try:
        body = err.read().decode("utf-8", "ignore")
    except Exception:
        pass
    code = getattr(err, "code", None)
    msg = ""
    if body:
        try:
            j = json.loads(body)
            msg = (j.get("error") or {}).get("message") or j.get("message") or ""
        except Exception:
            msg = body[:300]
    if code == 401:
        return "API Key 无效或未授权（401）。%s" % (msg or "请检查设置里的密钥。")
    if code == 404:
        return "接口地址不存在（404）。请检查 Base URL，一般填到 /v1 即可。%s" % msg
    if code == 429:
        return "请求过于频繁或额度不足（429）。%s" % msg
    if code in (502, 503, 504):
        return "服务暂时不可用（%s），稍后重试。%s" % (code, msg)
    if code == 403:
        return "访问被拒绝（403）。可能是密钥缺少权限，或网络需走代理。%s" % msg
    return "HTTP %s：%s" % (code, (msg or "未知错误").strip())


def request_ai(conf, q, on_done, on_error):
    """后台线程调用 AI，结果通过主线程回调返回，不阻塞界面"""
    def worker():
        url = normalize_base_url(conf.get("ai_base_url", ""))
        payload = {
            "model": (conf.get("ai_model") or "").strip() or DEFAULT_AI["ai_model"],
            "messages": build_ai_messages(q, conf),
            "stream": False,
        }
        try:
            payload["temperature"] = float(conf.get("ai_temperature", 0.3))
        except Exception:
            payload["temperature"] = 0.3
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers = {
            "Content-Type": "application/json",
            "Accept": "application/json",
        }
        key = (conf.get("ai_api_key") or "").strip()
        if key:
            headers["Authorization"] = "Bearer " + key
        req = urllib.request.Request(url, data=data, headers=headers, method="POST")
        try:
            timeout = int(conf.get("ai_timeout", 60) or 60)
        except Exception:
            timeout = 60
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8", "ignore")
            text = extract_ai_content(json.loads(raw))
            if not text:
                on_error("接口返回为空，未能解析到回答内容。原始返回：%s" % raw[:200])
            else:
                on_done(text)
        except urllib.error.HTTPError as e:
            on_error(ai_http_error(e))
        except urllib.error.URLError as e:
            on_error("网络连接失败：%s。请检查网络，或设置里填的 Base URL 是否正确。" % e.reason)
        except socket.timeout:
            on_error("请求超时（超过 %d 秒）。可在设置里调大超时时间，或换更快的模型。" % timeout)
        except json.JSONDecodeError:
            on_error("返回的不是合法 JSON，接口地址可能填错了。")
        except Exception as e:
            on_error("调用失败：%s" % e)

    threading.Thread(target=worker, daemon=True).start()


def norm_text(s):
    if s is None:
        return ""
    s = str(s).replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def sanitize_name(name, ext=""):
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", norm_text(name))
    name = name.strip("._") or "未命名"
    return name[:60] + ext


# ---------------------------------------------------------------- 题库解析
NO_ANSWER_WORDS = ("\u65e0", "\u7565", "-", "\u2014", ".", "", "—")


class Question:
    def __init__(self, kind="S", stem="", options=None, answer=""):
        self.kind = (kind or "S").strip().upper()[:1]
        self.stem = norm_text(stem)
        self.options = options or []          # [("A","..."), ...]
        # 主观题答案要保留换行与分点序号，不能走 norm_text（它会把换行压成一行）
        if isinstance(answer, str) and re.sub(r"[^A-Ha-h]", "", answer) == "" \
                and norm_text(answer) not in NO_ANSWER_WORDS:
            self.answer = re.sub(r"[ \t\u3000\xa0]+", " ", answer).strip(" \t\u3000\xa0\n\r")
        elif norm_text(answer) in NO_ANSWER_WORDS:
            # 「无/略/-/.」等占位统一成「无」，且不做大写转换，避免主观题答案丢失
            self.answer = "无"
        else:
            self.answer = norm_text(answer).upper()

    @property
    def is_subjective(self):
        return kind_of(self) == "X"

    @property
    def is_multi(self):
        return kind_of(self) == "M"

    def to_dict(self):
        return {"kind": self.kind, "stem": self.stem, "options": self.options,
                "answer": self.answer}

    @staticmethod
    def from_dict(d):
        return Question(d.get("kind", "S"), d.get("stem", ""),
                        d.get("options", []), d.get("answer", ""))


OPT_RE = re.compile(r"(?:^|[\s　;；])([A-H])\s*[．.、）\):：]\s*")
TAIL_RE = re.compile(
    r"[ \t]*(?:正确答案|参考答案|答案|解析|答案解析|考点|说明)[ \t]*[：:][\s\S]*$", re.S)
HEAD_TITLE_RE = re.compile(
    r"^\s*(?:#{1,6}\s*)?(?:第?\s*\d+\s*题\s*[：:．.、）)]?\s*$|第?\s*\d+\s*题[^\d\s]|"
    r"[Qq]\s*\d+|题号|题型|【[^】]{0,20}】)")
TYPE_MARK_RE = re.compile(r"[（(\[]\s*([ABMXabmx])\s*型\s*[)）\]]")
NUM_PREFIX_RE = re.compile(r"^\s*\d{1,4}\s*[．.、）\),，:：]\s*")

# ── 题型分节标题：A型题 / A型题：/ 一、A型题 / ## A 型题 ────────────────────
SECTION_RE = re.compile(r"^\s*(?:#{1,6}\s*)?(?:[一二三四五六七八九十]+\s*[、．.]\s*)?([ABMX])\s*型\s*题\s*[：:]?.*$")
# 主观题分节（X 型即主观题，不强制要求有选项）
SUBJ_SECTION_RE = re.compile(r"^\s*(?:#{1,6}\s*)?(?:[一二三四五六七八九十]+\s*[、．.]\s*)?(主观题|论述题|简答题|问答题|病例分析题|名词解释)\s*[：:]?.*$")
# 题号起始：123．/ 123、/ 123) / 123. （允许行首带 # 或空格）
QNUM_START_RE = re.compile(r"^\s*(?:#{1,6}\s*)?(\d{1,4})\s*[．.、）\)]\s*")
# 答案行：答案：ABC
ANSWER_LINE_RE = re.compile(
    r"^\s*(?:正确答案|参考答案|答案)\s*[：:]\s*([A-Ha-h]{1,8}|\u65e0)\s*$")
SUBJ_KIND_WORDS = ("主观题", "论述题", "简答题", "问答题", "病例分析题", "名词解释")


def strip_tail(text):
    """截掉选项区末尾的 答案/解析 段落"""
    m = TAIL_RE.search(text)
    return text[:m.start()].strip() if m else text.strip()


def split_options(text):
    """按 A．B．C． 切分选项，返回 [(字母, 内容)] 与选项区之前的题干"""
    text = norm_text(text).replace("\n", " ")
    pad = " " + text                      # 让行首选项也能被 (^|\s) 命中
    # 注意：pad 在原文前补了一个空格，finditer 取得的下标整体 +1
    # 字母起点还原为 mm.start(1) - 1；内容起点（分隔符之后）须为 mm.end() - 1
    marks = [(mm.group(1), mm.start(1) - 1, mm.end() - 1) for mm in OPT_RE.finditer(pad)]
    picked, expect = [], "A"
    for ch, s, e in marks:
        if ch == expect:
            picked.append((ch, s, e))
            expect = chr(ord(expect) + 1)
    if len(picked) < 2:
        return [], text
    opts = []
    for i, (ch, s, e) in enumerate(picked):
        end = picked[i + 1][1] if i + 1 < len(picked) else len(text)
        val = re.sub(r"\s+", " ", text[e:end]).strip().strip("　.．、）)：: ,，;；")
        if val:
            opts.append((ch, val))
    stem = re.sub(r"\s+", " ", text[:picked[0][1]]).strip().strip("　")
    return opts, stem


def find_field(text, names):
    """取「名称：内容」中的内容，内容截止到下一个字段名或结尾"""
    pat = r"(?:%s)\s*[：:]\s*([\s\S]*?)(?=\s*(?:正确答案|参考答案|答案|解析|答案解析|考点|说明)\s*[：:]|$)" \
          % "|".join(names)
    m = re.search(pat, text)
    return norm_text(m.group(1)) if m else ""


def guess_type(stem, opts, declared=None):
    if declared:
        return declared.upper()
    if not opts:
        return "X"
    return "A"


def build_question(stem, opts, ans, an, declared_type=None):
    stem = norm_text(stem)
    stem = re.sub(r"^\s*#{1,6}\s*", "", stem)
    stem = NUM_PREFIX_RE.sub("", stem)
    stem = HEAD_TITLE_RE.sub("", stem).strip()
    stem = TYPE_MARK_RE.sub("", stem).strip()
    stem = re.sub(r"\s*[（(]\s*[ABMXabmx]\s*型\s*[)）]\s*$", "", stem).strip()
    kind = guess_type(stem, opts, declared_type)
    if not opts:
        kind = "X"
    return Question(kind, stem, opts, ans)


def _strip_structural_lines(lines):
    """去掉题库标题、章节标题、题型分节标题等结构行，返回 (正文行, 题型标记)"""
    body, declared = [], None
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        m = SECTION_RE.match(s)
        if m:
            declared = m.group(1).upper()
            continue
        if SUBJ_SECTION_RE.match(s):
            declared = "X"
            body.append(ln)
            continue
        # 整卷/章节标题（如「# 示例题库」「第一章 总论」）直接丢弃
        if re.match(r"^#*\s*[^\n]{0,40}(题库|练习册|试卷|第[一二三四五六七八九十\d]+[章节篇])", s) \
                and not TYPE_MARK_RE.search(s) and not re.search(r"第?\s*\d+\s*题", s):
            continue
        body.append(ln)
    return body, declared


def blocks_from_lines(lines, split_on_qnum=False):
    """
    把行序列切成「一题一块」。
    split_on_qnum=True 时，「123．」形式的题号行作为分题边界（题型分节格式）。
    """
    raw_blocks, cur = [], []
    for ln in lines:
        if split_on_qnum and QNUM_START_RE.match(ln):
            if cur:
                raw_blocks.append(cur)
            cur = [QNUM_START_RE.sub("", ln, count=1)]
        elif SECTION_RE.match(ln.strip()) or SUBJ_SECTION_RE.match(ln.strip()):
            if cur:
                raw_blocks.append(cur)
            raw_blocks.append([ln])         # 分节行单独成块，避免粘到下一题
            cur = []
        elif HEAD_TITLE_RE.match(ln):
            if cur:
                raw_blocks.append(cur)
            cur = []
        else:
            if cur is not None:
                cur.append(ln)
    if cur:
        raw_blocks.append(cur)

    if not raw_blocks:                       # 没切出块，退化为按空行分题
        text = "\n".join(lines)
        return [b.strip() for b in re.split(r"\n\s*\n", text) if b.strip()]

    out = []
    for blk in raw_blocks:
        t = "\n".join(blk).strip()
        if t:
            out.append(t)
    return out


def parse_question_block(b, declared=None):
    """把单个题目块解析成 Question；b 为字符串或行列表"""
    if isinstance(b, (list, tuple)):
        b = "\n".join(b)
    b = re.sub(r"^#{1,6}\s*", "", b).strip()
    if not b:
        return None

    # 行首的「（A型）」标记优先级高于分节题型
    head_mark = TYPE_MARK_RE.search(b.split("\n")[0])
    if head_mark:
        declared = head_mark.group(1).upper()

    stem = find_field(b, ["题干", "题目"])

    opts = []
    if stem:
        ob = find_field(b, ["选项", "备选答案", "备选"])
        if ob:
            opts, _ = split_options(strip_tail(ob))
    body = TYPE_MARK_RE.sub(" ", b) if declared else b
    if not opts:
        opts, s2 = split_options(strip_tail(body))
        if not stem:
            stem = s2
    if not stem:
        stem = strip_tail(body)

    q = build_question(stem, opts, "", declared)

    # 答案：取行内「答案：x」；主观题允许「答案：无」
    m = re.search(r"(?:正确答案|参考答案|答案)[ \t]*[：:]\s*([A-Ha-h]{1,8}|\u65e0)(?![\s\S]*?(?:正确答案|参考答案|答案)[ \t]*[：:])", b)
    if m:
        v = m.group(1).upper()
        q.answer = "" if v == "\u65e0" else v

    # 题型一律按答案判定：多个字母->多选，单个字母->单选，无答案/「无」->主观
    a = re.sub(r"[^A-H]", "", q.answer or "")
    if len(a) >= 2:
        q.kind = "M"
    elif a:
        q.kind = "S"
        # 单选也保留全部选项，供作答时点选
    else:
        q.kind = "X"
        # 主观题答案允许跨行、分点，只截到「解析/考点/说明」字段或本块结尾
        m2 = re.search(r"(?:正确答案|参考答案|答案)[ \t]*[：:][\s\S]*?(?=\s*(?:解析|答案解析|考点|说明)[ \t]*[：:]|$)", b)
        raw_ans = m2.group(0) if m2 else ""
        txt = re.sub(r"^\s*(?:正确答案|参考答案|答案)[ \t]*[：:][ \t]*", "", raw_ans)
        txt = re.sub(r"[ \t\u3000\xa0]+\n", "\n", txt)
        txt = re.sub(r"[ \t\u3000\xa0]+", " ", txt).strip()
        q.answer = "" if txt in ("\u65e0", "\u7565", "-", "\u2014", ".") else txt
        q.options = []

    if not q.stem and not q.options and not q.answer:
        return None
    return q


def parse_md_questions(raw):
    """
    Markdown / 纯文本题库解析。
    首选格式：A型题： / B型题： / X型题： / 主观题： 分节，节内「123．题干」分题，
              「答案：x」附在每题末尾。
    兼容格式：## 第N题（A型）标题分块、题干：/选项：/答案： 字段式写法。
    """
    raw = raw.replace("\r\n", "\n").replace("\r", "\n")
    lines, declared = _strip_structural_lines(raw.split("\n"))
    if not lines:
        return []

    use_qnum = any(QNUM_START_RE.match(x.strip()) for x in lines)
    blocks = blocks_from_lines(lines, split_on_qnum=use_qnum)

    qs, cur_type = [], declared
    for b in blocks:
        body, sec = _strip_structural_lines(b.split("\n"))
        for ln in b.split("\n"):        # 分节标题优先于文件开头声明的题型
            t = ln.strip()
            if SUBJ_SECTION_RE.match(t):
                cur_type = "X"
            elif SECTION_RE.match(t):
                cur_type = SECTION_RE.match(t).group(1).upper()
        if not body:
            continue
        if len(body) == 1 and (SECTION_RE.match(body[0].strip()) or SUBJ_SECTION_RE.match(body[0].strip())):
            cur_type = "X" if SUBJ_SECTION_RE.match(body[0].strip()) else SECTION_RE.match(body[0].strip()).group(1).upper()
            continue
        q = parse_question_block(body, cur_type or declared)
        if q is not None:
            qs.append(q)
    return qs


def read_docx_paragraphs(path):
    """用标准库读 docx 段落文本（含表格单元格）"""
    out = []
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"</w:tc>", " ", xml)
    xml = re.sub(r"<[^>]+>", "", xml)
    for seg in xml.split("\n"):
        seg = seg.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
        seg = norm_text(seg)
        if seg:
            out.append(seg)
    return out


def parse_docx_questions(path):
    """
    Word 题库：段落文本走与 Markdown 完全相同的解析规则
    （题型分节 A型题：/ B型题：/ X型题：/ 主观题： + 题号分题 + 答案：x）。
    """
    lines = [norm_text(x) for x in read_docx_paragraphs(path)]
    lines = [x for x in lines if x]
    body, declared = _strip_structural_lines(lines)
    if not body:
        return []

    use_qnum = any(QNUM_START_RE.match(x.strip()) for x in body)
    blocks = blocks_from_lines(body, split_on_qnum=use_qnum)

    qs, cur_type = [], declared
    for b in blocks:
        sub, sec = _strip_structural_lines(b if isinstance(b, list) else b.split("\n"))
        if sec:
            cur_type = sec
        if not sub:
            continue
        q = parse_question_block(sub, cur_type or declared)
        if q is not None:
            qs.append(q)
    return qs


SECTION_TITLE = {"S": "单选题：", "M": "多选题：", "X": "主观题："}
KIND_LABEL = {"S": "单选题", "M": "多选题", "X": "主观题"}
MAX_OPTION_ZONES = 5   # 固定选项区数量（A-E）


def kind_of(q):
    """统一题型：S 单选 / M 多选 / X 主观（有选项且单答案=单选，多答案=多选，无选项=主观）"""
    k = (getattr(q, "kind", "S") or "S").upper()
    if not getattr(q, "options", None):
        return "X"
    if len(norm_text(getattr(q, "answer", "")).replace(" ", "")) > 1:
        return "M"
    return "S"


def questions_to_md(questions, title="题库", numbered=True):
    """
    把题目列表还原成 Markdown 文本，供 Bank.save() 写回磁盘。
    输出即本程序首选格式：题型分节 + 题号 + 答案附在题后（不输出解析）。
    numbered=False 时不写题号（用于模板）。
    """
    def opt_letter(i):
        return chr(ord("A") + i)

    out = ["# %s" % title, ""]
    cur_sec = None
    for i, q in enumerate(questions, 1):
        sec = SECTION_TITLE.get(q.kind, "A型题：")
        if sec != cur_sec:                      # 换题型就开一个新分节
            out += ["", sec]
            cur_sec = sec
        stem = q.stem
        if q.options:
            # 容错解析会把选项文本留在题干里，写盘前剥掉，否则选项会被重复输出
            _, stem_from_split = split_options(stem)
            if stem_from_split.strip():
                stem = stem_from_split
        head = "%d．%s" % (i, stem) if numbered else "%s" % stem
        out.append(head)
        if q.options:
            for j, (letter, val) in enumerate(q.options):
                out.append("%s．%s" % (letter or opt_letter(j), val))
        if q.answer and q.answer.upper() != "无":
            out.append("答案：%s" % q.answer)
        out.append("")
    return "\n".join(out)


# ---------------------------------------------------------------- 答题状态持久化
def state_path_for(path):
    """状态文件与题库源文件一一对应。
    用「文件名 + 大小 + mtime + 缓存版本」的 md5 作身份：源文件一旦被替换或编辑，
    身份变化会自动落到新文件，旧状态自然作废，不会串行。"""
    try:
        os.makedirs(STATE_DIR, exist_ok=True)
    except Exception:
        pass
    base = re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.basename(path)) or "bank"
    return os.path.join(STATE_DIR, "%s.%s.json" % (base, cache_key_for(path)[:12]))


def load_answers(path):
    """读取某题库的作答状态。返回 {int_序号: {...}}；任何异常都退回空表，
    持久化绝不能把刷题页搞崩。"""
    data = load_json(state_path_for(path), {})
    if not isinstance(data, dict):
        return {}
    out = {}
    for k, v in data.items():
        try:
            kk = int(k)
        except (TypeError, ValueError):
            continue
        if not isinstance(v, dict):
            continue
        try:
            pick = [str(x) for x in (v.get("pick") or []) if str(x)]
        except TypeError:
            pick = []
        out[kk] = {
            "pick": pick,
            "submitted": bool(v.get("submitted")),
            "ok": (None if v.get("ok") is None else bool(v.get("ok"))),
            "ai": str(v.get("ai") or ""),
        }
    return out


def save_answers(path, answers):
    """落盘。AI 解答文本可能很长，仍整体写入：单份题库千题量级也就几百 KB。"""
    if not path:
        return
    data = {}
    for k, v in (answers or {}).items():
        try:
            kk = int(k)
        except (TypeError, ValueError):
            continue
        if not isinstance(v, dict):
            continue
        if not (v.get("submitted") or v.get("ai")):
            continue                      # 没作答也没 AI 记录的不写，保持文件干净
        data[str(kk)] = {
            "pick": v.get("pick") or [],
            "submitted": bool(v.get("submitted")),
            "ok": v.get("ok"),
            "ai": v.get("ai") or "",
        }
    save_json(state_path_for(path), data)


class Bank:
    def __init__(self, path, lazy=False):
        self.path = path
        self.name = os.path.splitext(os.path.basename(path))[0]
        self.questions = []
        self._loaded = False
        if not lazy:
            self.load()

    def ensure_loaded(self):
        """懒加载入口：题库列表只需要名字和题数时不必解析整份文件。
        命中缓存直接喂给 Question 对象，跳过整轮正则。"""
        if self._loaded:
            return self
        cached = load_bank_cache(self.path)
        if cached is not None:
            self.questions = cached
        else:
            self.load()
            if self.questions:
                save_bank_cache(self.path, self.questions)
        self._loaded = True
        return self

    def invalidate(self):
        """源文件变了（重新导入/编辑）之后丢弃缓存"""
        self._loaded = False
        try:
            cp = cache_path_for(self.path)
            if os.path.exists(cp):
                os.remove(cp)
        except Exception:
            pass
        return self

    def save(self):
        """写回源文件：.json 走结构化存储，其余还原为 Markdown；docx 另存 .md"""
        ext = os.path.splitext(self.path)[1].lower()
        if ext == ".json":
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump([q.to_dict() for q in self.questions], f,
                          ensure_ascii=False, indent=2)
            return
        enc = getattr(self, "_encoding", None) or "utf-8"
        if ext == ".docx":
            self.path = os.path.splitext(self.path)[0] + ".md"
            enc = "utf-8"
        with open(self.path, "w", encoding=enc) as f:
            f.write(questions_to_md(self.questions, self.name))

    def load(self):
        ext = os.path.splitext(self.path)[1].lower()
        self._encoding = "utf-8"
        with open(self.path, "rb") as f:
            head = f.read(4)
        text = None
        if head[:2] == b"PK":                       # docx / zip
            self.questions = parse_docx_questions(self.path)
            return
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
            try:
                with open(self.path, "r", encoding=enc) as f:
                    text = f.read()
                self._encoding = enc   # 记住原始编码，回写时保持一致
                break
            except Exception:
                continue
        if text is None:
            self.questions = []
            return
        if ext == ".json":
            try:
                data = json.loads(text)
                self.questions = [Question.from_dict(d) for d in data]
            except Exception:
                self.questions = []
            return
        self.questions = parse_md_questions(text)

    @property
    def count(self):
        # 访问题数即视为需要真实数据（写盘、删除、导入校验都依赖它）
        if not self._loaded:
            return len(self.ensure_loaded().questions)
        return len(self.questions)



# ============================================================
#  PIL 富文本渲染层
#  本机 Tk 未启用 fontconfig：font create -file 不支持，按族名建字体
#  也只解析到 fixed，任何外部字体都无法在 Tk 控件上生效。
#  因此「题目字体」不经 Tk，改用 Pillow 离屏排版成位图贴到 Canvas，
#  字体由 ImageFont.truetype(路径) 直接加载，必定生效。
#  配色随主题，按系统缩放渲染，清晰度与系统文字一致。
# ============================================================

_RICH_PX_PER_PT = 1.35
_RICH_MIN_WIDTH = 320


def _rich_font_path():
    """题目字体路径；未设置或文件不存在返回 None（回落 Tk 标签）"""
    try:
        p = (APP_INST.conf.get("q_font_path") or "") if APP_INST is not None else ""
    except Exception:
        p = ""
    return p if p and os.path.exists(p) else None


def _px(size):
    """Tk 字号 -> 渲染像素，跟随系统缩放保证清晰"""
    try:
        scale = float(APP_INST.tk.call("tk", "scaling")) / 1.333 if APP_INST else 1.0
    except Exception:
        scale = 1.0
    return max(8, int(round(size * _RICH_PX_PER_PT * max(scale, 1.0))))


def _font_obj(path, px, bold=False):
    if path:
        try:
            f = ImageFont.truetype(path, px)
            if bold:
                try:
                    f.set_variation_by_axes([900])
                except Exception:
                    pass
            return f
        except Exception:
            pass
    try:
        return ImageFont.load_default()
    except Exception:
        return None


def _text_w(draw, txt, fnt):
    if not txt:
        return 0
    try:
        bb = draw.textbbox((0, 0), txt, font=fnt)
        return bb[2] - bb[0]
    except Exception:
        try:
            return int(draw.textlength(txt, font=fnt))
        except Exception:
            return len(txt) * 8


def _text_h(fnt):
    try:
        a, d = fnt.getmetrics()
        return a + d
    except Exception:
        return 16


def wrap_text_px(text, fnt, max_w, draw):
    """按像素宽度折行：先切显式换行，再对超宽行逐字断行（中文习惯）"""
    out = []
    for para in (text or "").split("\n"):
        line = ""
        for ch in para:
            if line and _text_w(draw, line + ch, fnt) > max_w:
                out.append(line)
                line = ch
            else:
                line += ch
        out.append(line)
    return out or [""]


def make_rich_label(parent, text, bg, fg, size_px, wrap_px, bold=False,
                    font_path=None, line_gap=1.35, pad_y=6, cursor=None,
                    on_click=None):
    """在 parent 内贴一张自绘文字图，返回 (容器Frame, 重绘函数)。
    容器宽度变化时自动重排，缩放窗口不会串行。"""
    box = tk.Frame(parent, bg=bg, highlightthickness=0)
    box.pack(fill="x", pady=3, anchor="w")
    canvas = tk.Canvas(box, bg=bg, height=40, highlightthickness=0, bd=0,
                       cursor=cursor or ("hand2" if on_click else ""))
    canvas.pack(fill="x", expand=True)
    holder = {"img": None}

    def redraw():
        try:
            w = int(box.winfo_width() or 0)
        except Exception:
            w = 0
        w = max(w, _RICH_MIN_WIDTH)
        max_w = max(16, min(w, wrap_px) - 8)
        fnt = _font_obj(font_path, size_px, bold)
        if fnt is None:
            return
        probe = ImageDraw.Draw(Image.new("RGB", (10, 10)))
        lines = wrap_text_px(text, fnt, max_w, probe)
        lh = max(8, int(round(_text_h(fnt) * line_gap)))
        height = max(12, len(lines) * lh + pad_y * 2)
        img = Image.new("RGB", (max(max_w + 8, 16), height), bg)
        d = ImageDraw.Draw(img)
        y = pad_y
        for ln in lines:
            d.text((4, y), ln, font=fnt, fill=fg)
            y += lh
        canvas.configure(height=height, width=max_w + 8)
        tk_img = ImageTk.PhotoImage(img)
        canvas.delete("all")
        canvas.create_image(0, 0, image=tk_img, anchor="nw")
        holder["img"] = tk_img          # 持引用，防 GC 后白屏
        if on_click:
            canvas.bind("<Button-1>", on_click)

    box.bind("<Configure>", lambda e: redraw())
    redraw()
    return box, redraw


def make_centered_label(parent, text, bg, fg, size_px, wrap_px, bold=False,
                        font_path=None, line_gap=1.35, pad_y=4, pady=0):
    """首页入口标题专用：与 make_rich_label 同样的自绘逻辑，但严格水平居中。

    不复用 make_rich_label 的原因：它内部固定 box.pack(anchor="w")，
    在首页的 place 容器里会贴到左上，与默认字体的居中标签对不上。
    """
    box = tk.Frame(parent, bg=bg, highlightthickness=0)
    box.pack(fill="x", pady=pady)
    canvas = tk.Canvas(box, bg=bg, height=40, highlightthickness=0, bd=0)
    canvas.pack(anchor="center")
    holder = {"img": None}

    def redraw():
        try:
            w = int(box.winfo_width() or 0)
        except Exception:
            w = 0
        # 兜底用卡片实际宽度，不能用固定的 _RICH_MIN_WIDTH 逻辑像素：
        # 125%/150% 缩放下 320 会大于卡片宽，折行宽度就算错了
        if w <= 1:
            w = _RICH_MIN_WIDTH
        max_w = max(16, min(w, wrap_px) - 8)
        fnt = _font_obj(font_path, size_px, bold)
        if fnt is None:
            return
        probe = ImageDraw.Draw(Image.new("RGB", (10, 10)))
        lines = wrap_text_px(text, fnt, max_w, probe)
        lh = max(8, int(round(_text_h(fnt) * line_gap)))
        height = max(12, len(lines) * lh + pad_y * 2)
        # 画布只取内容宽度，再按容器宽度 pack(anchor="center") 居中放置。
        # 不能画满容器宽：自绘图片是屏幕像素，高分屏缩放下 Tk 按逻辑像素
        # 摆放会与容器宽度产生舍入差，文字整体会偏右几个像素。
        # textlength() 返回 float，必须取整，否则 Image.new 抛 TypeError
        cw = max(16, int(round(max(probe.textlength(ln, font=fnt)
                                   for ln in lines))) + 8)
        img = Image.new("RGB", (cw, height), bg)
        d = ImageDraw.Draw(img)
        y = pad_y
        for ln in lines:
            tw = d.textlength(ln, font=fnt)
            # 注意：坐标必须打包成元组，否则 ln 会被当成 fill 的第二个位置参数
            d.text((max(2, int((cw - tw) / 2)), y), ln, font=fnt, fill=fg)
            y += lh
        canvas.configure(height=height, width=cw)
        tk_img = ImageTk.PhotoImage(img)
        canvas.delete("all")
        canvas.create_image(0, 0, image=tk_img, anchor="nw")
        holder["img"] = tk_img

    box.bind("<Configure>", lambda e: redraw())
    redraw()
    return box


# ---------------------------------------------------------------- 主程序
_OPT_KEYS = set("ABCDE")


def _safe_handler(fn):
    """把回调包一层，吞掉所有异常。

    Tk 一旦发现回调抛异常，会把这个 bind_all 绑定直接注销，
    之后同样的按键就永远没反应。宁可打印，也不能让它冒出去。
    """
    def wrapper(e=None):
        try:
            return fn(e)
        except Exception as ex:
            print("[key] 处理异常(已忽略，绑定保持有效):", ex)
            return None
    return wrapper


class App(tk.Tk):
    def __init__(self):
        global APP_INST
        APP_INST = self          # 供 PIL 渲染层读取当前字体/缩放设置
        super().__init__()
        ensure_dirs()
        self.title(APP_NAME)
        # 默认最大化打开：Windows 上用 state 直接最大化，其它平台退化为铺满屏幕
        self.geometry("1180x760")
        self.minsize(940, 600)
        try:
            if sys.platform.startswith("win"):
                self.state("zoomed")
            else:
                sw = self.winfo_screenwidth() - 80
                sh = self.winfo_screenheight() - 90
                self.geometry("%dx%d+40+40" % (sw, sh))
        except Exception:
            pass

        self.lock_answer = False   # 提交判分后锁定选项，防重复作答
        self._font_cache = {}      # 字体路径 -> Tk 可用字体名
        self._file_font_ok = None  # 当前 Tk 是否支持 font create -file
        self._tk_fams = None       # Tk 可用字体族名集合
        self._bitmap_ok = None     # Tk 能否加载位图字体（能力探测）
        self._last_font_reason = ""  # 上一次字体加载失败的原因
        self.conf = load_json(CONF_FILE, {
            "theme": "light", "font_size": 15, "bank": "", "mode": "order",
            "q_font_path": "", "hide_intro": False})
        # 补齐 AI 相关配置项，老配置文件缺键时用默认值
        for _k, _v in DEFAULT_AI.items():
            self.conf.setdefault(_k, _v)
        self.stats = load_json(STAT_FILE, {"date": "", "total": 0, "right": 0, "wrong": 0,
                                           "records": {}})
        self._roll_stats_date()

        self.banks = []
        self.cur_bank = None
        self.qs = []
        self.idx = 0
        self.mode = "order"
        self.answers = {}      # idx -> {"pick":[...], "ok":bool, "submitted":bool}
        self.order = []        # 随机练习的题目下标序列

        self._build_style()
        self._build_shell()
        self.refresh_banks()
        self.show_home()
        self.after(120, self.maybe_show_intro)   # 首次启动的说明窗

        # 系统缩放变化时（跨屏拖动）重排自绘文字，避免位图模糊
        self._last_scaling = self._cur_scaling()
        self.bind("<Configure>", self._on_scale_maybe)
        self.bind("<Left>", lambda e: self._on_left())
        self.bind("<Right>", lambda e: self._on_right())
        self.bind("<Return>", lambda e: self._on_enter())
        # 键盘导航（Enter / 方向键）在答题页建立。
        # opt_vars 还不存在，一按键就异常，Tk 会顺手把绑定注销掉。

    # ------------------------------------------------------------ 缩放感知
    def _cur_scaling(self):
        try:
            return float(self.tk.call("tk", "scaling"))
        except Exception:
            return 1.0

    def _on_scale_maybe(self, event=None):
        """窗口跨屏导致 DPI 缩放变化时，按新字号重绘自绘文字"""
        if event is not None and event.widget is not self:
            return
        cur = self._cur_scaling()
        if abs(cur - getattr(self, "_last_scaling", cur)) < 0.01:
            return
        self._last_scaling = cur
        if self.page == "quiz":
            self.render_question()
            self.render_sheet(ensure_visible=True)


    # ------------------------------------------------------------ 启动说明
    def maybe_show_intro(self):
        """首次启动弹说明窗；勾选「不再显示」后写入配置，下次直接跳过。"""
        if self.conf.get("hide_intro"):
            return
        self.show_intro()

    def show_intro(self):
        t = self.theme()
        win = tk.Toplevel(self)
        win.title("使用说明 — %s" % APP_NAME)
        win.configure(bg=t["panel"])
        win.resizable(False, False)
        win.transient(self)
        win.grab_set()

        f = self.font_family()
        head = tk.Frame(win, bg=t["panel"])
        head.pack(fill="x", padx=20, pady=(18, 6))
        tk.Label(head, text="欢迎使用%s" % APP_NAME, bg=t["panel"], fg=t["fg"],
                 font=(f, 16, "bold")).pack(side="left")

        body = tk.Label(win, text=INTRO_TEXT, bg=t["panel"], fg=t["fg"],
                        font=(f, 10), justify="left", anchor="w",
                        wraplength=560)
        body.pack(fill="x", padx=20, pady=(4, 10))

        hide_var = tk.BooleanVar(value=False)
        opts = tk.Frame(win, bg=t["panel"])
        opts.pack(fill="x", padx=20, pady=(0, 6))
        tk.Checkbutton(opts, text="不再显示此说明", variable=hide_var,
                       bg=t["panel"], fg=t["sub"], selectcolor=t["card"],
                       activebackground=t["panel"], activeforeground=t["sub"],
                       bd=0, highlightthickness=0, font=(f, 9))            .pack(side="left")

        btns = tk.Frame(win, bg=t["panel"])
        btns.pack(fill="x", padx=20, pady=(0, 16))
        ttk.Button(btns, text="开始使用", style="Accent.TButton",
                   command=lambda: self._close_intro(win, hide_var.get()))            .pack(side="right")
        ttk.Button(btns, text="复制AI提示词",
                   command=lambda: self._copy_intro_prompt(win))                      .pack(side="right", padx=(0, 8))
        tip = tk.Label(win, text=AI_IMPORT_PROMPT, bg=t["panel"], fg=t["sub"],
                       font=(f, 8), justify="left", anchor="w",
                       wraplength=520)
        tip.pack(fill="x", padx=20, pady=(0, 6))
        win.bind("<Return>", lambda e: self._close_intro(win, hide_var.get()))
        win.bind("<Escape>", lambda e: self._close_intro(win, hide_var.get()))
        win.protocol("WM_DELETE_WINDOW",
                     lambda: self._close_intro(win, hide_var.get()))
        win.update_idletasks()
        try:
            x = self.winfo_x() + (self.winfo_width() - win.winfo_width()) // 2
            y = self.winfo_y() + 60
            win.geometry("+%d+%d" % (max(x, 0), max(y, 0)))
        except Exception:
            pass
        win.focus_set()

    def _copy_intro_prompt(self, win=None):
        """把题库整理提示词放进剪贴板，并给出反馈。"""
        ok = False
        try:
            self.clipboard_clear()
            self.clipboard_append(AI_IMPORT_PROMPT)
            self.update()          # 剪贴板需要消息循环跑一下才真正生效
            ok = True
        except Exception as e:
            messagebox.showerror("复制失败", "无法写入剪贴板：%s" % e, parent=win or self)
        if ok:
            try:
                self.status_var.set("已复制 AI 提示词，去 AI 里粘贴后接上你的题目即可")
            except Exception:
                pass
            messagebox.showinfo("已复制",
                                "提示词已复制到剪贴板：\n\n%s\n\n"
                                "打开任意 AI 对话粘贴，再接上你的题目内容即可。"
                                % AI_IMPORT_PROMPT,
                                parent=win or self)

    def _close_intro(self, win, hide):
        """关闭说明窗；勾选后落盘，下次启动不再弹出。"""
        if hide:
            self.conf["hide_intro"] = True
            try:
                save_json(CONF_FILE, self.conf)
            except Exception:
                pass
        try:
            win.grab_release()
        except Exception:
            pass
        win.destroy()

    # ------------------------------------------------------------ 样式
    def _roll_stats_date(self):
        today = datetime.date.today().isoformat()
        if self.stats.get("date") != today:
            self.stats["date"] = today
            self.stats["total"] = 0
            self.stats["right"] = 0
            self.stats["wrong"] = 0
            save_json(STAT_FILE, self.stats)

    def theme(self):
        return THEMES.get(self.conf["theme"], THEMES["light"])

    def font_family(self):
        """界面字体：固定系统默认（全局字体设置已移除）。"""
        return "TkDefaultFont"

    def q_font_family(self):
        """题目字体（题干/选项）：未单独设置时沿用全局字体。"""
        p = self.conf.get("q_font_path")
        if p and os.path.exists(p):
            return self._ensure_named_font(p)
        return self.font_family()

    def cn_font_spec(self, size, weight="normal"):
        """题干/选项用字体，优先取题目字体设置。"""
        return (self.q_font_family(), size, weight)

    # ------------------------------------------------------------ 字体
    def _font_record_key(self, path):
        """路径 + mtime + size 做缓存键，同名文件被替换会自动重新解析。"""
        try:
            stt = os.stat(path)
            return "%s|%d|%d" % (os.path.abspath(path), stt.st_mtime, stt.st_size)
        except Exception:
            return os.path.abspath(path)

    def _tk_font_families(self):
        """当前 Tk 真正可用的字体族名集合（缓存）。"""
        if self._tk_fams is None:
            try:
                self._tk_fams = set(str(x) for x in self.tk.call("font", "families"))
            except Exception:
                self._tk_fams = set()
        return self._tk_fams

    def _probe_font_family(self, path):
        """读 sfnt / ttc 的 name 表取族名；不依赖第三方库。"""
        try:
            with open(path, "rb") as fh:
                data = fh.read()
        except Exception:
            return None
        if len(data) < 12:
            return None

        def u16(off):
            return int.from_bytes(data[off:off + 2], "big")

        try:
            heads = []
            sig = data[:4]
            if sig == b"ttcf":
                num = int.from_bytes(data[8:12], "big")
                for i in range(min(num, 32)):
                    o = 12 + 4 * i
                    if o + 4 > len(data):
                        break
                    heads.append(int.from_bytes(data[o:o + 4], "big"))
            elif sig in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"typ1"):
                heads.append(0)
            else:
                return None

            best = None
            for base in heads:
                if base + 12 > len(data):
                    continue
                num = u16(base + 4)
                name_off = None
                for i in range(min(num, 64)):
                    rec = base + 12 + 16 * i
                    if rec + 16 > len(data):
                        break
                    if data[rec:rec + 4] == b"name":
                        name_off = base + int.from_bytes(data[rec + 8:rec + 12], "big")
                        break
                if name_off is None or name_off + 6 > len(data):
                    continue
                cnt = u16(name_off + 2)
                str_base = name_off + u16(name_off + 4)

                enc = "utf-16-be"
                for i in range(min(cnt, 128)):
                    r = name_off + 6 + 12 * i
                    if r + 12 > len(data):
                        break
                    if u16(r + 6) == 1:
                        pid = u16(r)
                        enc = "mac" if pid == 1 else "utf-16-be"
                        break

                fam = full = None
                for i in range(min(cnt, 128)):
                    r = name_off + 6 + 12 * i
                    if r + 12 > len(data):
                        break
                    pid = u16(r)
                    if pid == 1 and enc != "mac":
                        continue
                    nid = u16(r + 6)
                    ln = u16(r + 8)
                    ofs = u16(r + 10)
                    if nid not in (1, 4) or ln == 0:
                        continue
                    raw = data[str_base + ofs: str_base + ofs + ln]
                    if len(raw) < ln:
                        continue
                    try:
                        txt = (raw.decode("mac_roman", "ignore") if enc == "mac"
                               else raw.decode("utf-16-be", "ignore"))
                    except Exception:
                        continue
                    txt = txt.replace("\x00", "").strip()
                    if not txt:
                        continue
                    if nid == 1 and fam is None:
                        fam = txt
                    elif nid == 4 and full is None:
                        full = txt
                cand = fam or full
                if cand:
                    if best is None:
                        best = cand
                    if "regular" in cand.lower():
                        best = cand
                        break
            return best
        except Exception:
            return None

    def _font_takes_effect(self, fam):
        """校验字体是否真的会作用于控件：拿它和默认字体量同一串文字，
        宽度不同才说明渲染真的换了字形。Tk 在认不出字体名时会静默
        回落到默认字体，光看 font names / families 判断不出来。"""
        if not fam or fam == "TkDefaultFont":
            return True
        try:
            base = tkfont.Font(self, family="TkDefaultFont", size=23)
            test = tkfont.Font(self, family=fam, size=23)
            probe = "中文题干测试Abc123【】（）"
            return test.measure(probe) != base.measure(probe)
        except Exception:
            return False

    def _supports_font_file(self):
        """当前 Tk 是否支持 font create -file（需 tk 编入 fontconfig）。"""
        if self._file_font_ok is None:
            target = None
            for d in (FONT_DIR, "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/truetype"):
                if not os.path.isdir(d):
                    continue
                for f in sorted(os.listdir(d)):
                    if f.lower().endswith((".ttf", ".ttc", ".otf")):
                        target = os.path.join(d, f)
                        break
                if target:
                    break
            self._file_font_ok = False
            if target:
                try:
                    self.tk.call("font", "create", "MedQuizCap", "-file", target)
                    self.tk.call("font", "delete", "MedQuizCap")
                    self._file_font_ok = True
                except Exception:
                    self._file_font_ok = False
        return self._file_font_ok

    def _bitmap_font_usable(self):
        """探测当前 Tk 能否加载位图字体。实测部分 Tk 构建对任何字体名
        （含系统自带 pcf）都返回 fixed，这类环境只能靠系统级字体替换。"""
        if self._bitmap_ok is not None:
            return self._bitmap_ok
        self._bitmap_ok = False
        try:
            for root, _d, files in os.walk(XLFD_DIR):
                for f in files:
                    if f.lower().endswith((".pcf.gz", ".pcf")):
                        xlfd = f[:-3] if f.lower().endswith(".gz") else f
                        if self._font_takes_effect(xlfd):
                            self._bitmap_ok = True
                            return True
                break           # 只看第一层，够判断了
        except Exception:
            pass
        return False

    def _ensure_named_font(self, path):
        """把字体文件变成 Tk 控件真正能用的字体名。按可靠性依次尝试：
        1) 文件族名已在 Tk 可用列表里 → 直接用；
        2) Tk 支持 font create -file → 注册后再按族名取；
        3) 把文件装到用户字体目录并刷新缓存 → 再用族名；
        4) 以上都无效且是 X11 环境 → 找同族 pcf 位图字体用 xlfd；
        全部失败返回 TkDefaultFont，并记下原因供界面提示。
        """
        if not path or not os.path.exists(path):
            return "TkDefaultFont"
        key = self._font_record_key(path)
        if key in self._font_cache:
            return self._font_cache[key]

        fam = self._probe_font_family(path)
        reason = ""

        if fam:
            # 先确保文件对系统可见（装到用户字体目录）
            if fam not in self._tk_font_families():
                self._install_font_for_system(path, fam)
                self._tk_fams = None      # 让 Tk 重新列字体
            if fam in self._tk_font_families() and self._font_takes_effect(fam):
                self._font_cache[key] = fam
                self._last_font_reason = ""
                return fam
            # Tk 支持 -file 的话，注册一份试试
            if self._supports_font_file():
                alias = "MedQuizFont_%s" % os.path.basename(path)
                try:
                    self.tk.call("font", "delete", alias)
                except Exception:
                    pass
                try:
                    self.tk.call("font", "create", alias, "-file", path)
                    if self._font_takes_effect(alias):
                        self._font_cache[key] = alias
                        self._last_font_reason = ""
                        return alias
                except Exception:
                    pass

        # 该 Tk 连系统位图字体都加载不了 → 应用层无解，只能靠系统级替换
        if fam and not self._bitmap_font_usable():
            self._last_font_reason = (
                "当前运行环境的图形库（Tk）未启用字体渲染能力，"
                "任何外部字体都无法生效。\n\n"
                "可行办法二选一：\n"
                "1）用系统字体配置把默认字体替换成该字体（fontconfig 的 "
                "fonts.conf 里把 sans-serif 指向「%s」），程序随后即可显示；\n"
                "2）换用带 fontconfig 支持的 Python/Tk 运行环境启动本程序。" % fam)
            self._font_cache[key] = "TkDefaultFont"
            return "TkDefaultFont"

        self._last_font_reason = (
            "已识别字体「%s」，但 Tk 未能加载该文件。" % fam if fam
            else "读取字体文件失败，可能是文件损坏或格式不受支持")
        self._font_cache[key] = "TkDefaultFont"
        return "TkDefaultFont"

    def _is_x11(self):
        try:
            return str(self.tk.call("tk", "windowingsystem")).lower() == "x11"
        except Exception:
            return False

    def _install_font_for_system(self, path, fam):
        """把字体文件复制到用户字体目录并刷新 fc-cache，让 Tk 有机会按族名找到。"""
        if not fam:
            return False
        try:
            base = os.path.basename(path)
            if os.path.dirname(os.path.abspath(path)).lower() == USER_FONT_DIR.lower():
                return False
            target = os.path.join(USER_FONT_DIR, base)
            ensure_dirs()
            if os.path.abspath(path) != os.path.abspath(target) and not os.path.exists(target):
                os.makedirs(USER_FONT_DIR, exist_ok=True)
                shutil.copyfile(path, target)
            if shutil.which("fc-cache"):
                subprocess.run(["fc-cache", "-f", USER_FONT_DIR],
                               capture_output=True, timeout=30)
            return True
        except Exception:
            return False

    def pick_font_file(self, which=None):
        """选择题目字体文件。

        本机 Tk 未启用 fontconfig，外部字体在 Tk 控件上无法生效，
        因此这里只用 Pillow 校验文件能否真正加载（题目字体走 Pillow 渲染），
        不再做 Tk 族名校验，避免把可用字体误判为不可用。
        """
        path = filedialog.askopenfilename(
            title="选择题目字体文件（.ttf / .ttc / .otf）",
            filetypes=[("字体文件", "*.ttf *.ttc *.otf *.otc"), ("所有文件", "*.*")])
        if not path:
            return
        # 先校验：Pillow 能否按不同字号真实加载
        probe = _font_obj(path, 32)
        if probe is None or (_text_w(ImageDraw.Draw(Image.new("RGB", (8, 8))),
                                     "Ag题0123", probe) <= 0):
            messagebox.showwarning(
                "字体不可用",
                "Pillow 无法加载该字体文件，未做修改。\n\n%s\n\n"
                "请换一个完整的 .ttf / .ttc / .otf 文件再试。" % path)
            return
        ensure_dirs()
        target = os.path.join(FONT_DIR, os.path.basename(path))
        if os.path.abspath(path) != os.path.abspath(target):
            try:
                shutil.copyfile(path, target)
                path = target
            except Exception:
                pass          # 拷贝失败就直接用原路径
        self._font_cache = {}
        self.conf["q_font_path"] = path
        save_json(CONF_FILE, self.conf)
        self.apply_theme()
        self.status_var.set("已启用题目字体：%s（%s）" % (
            self.font_display_name(), os.path.basename(path)))

    def font_display_name(self):
        """当前题目字体的展示名：读字体文件里的族名，读不到就用文件名。"""
        p = _rich_font_path()
        if not p:
            return "系统默认字体"
        fam = self._probe_font_family(p) or self._ttc_fallback_name(p)
        return fam or os.path.splitext(os.path.basename(p))[0]

    def reset_font(self, which):
        """清除指定字体设置，回落到系统默认。"""
        key = "q_font_path"
        self.conf.pop(key, None)
        self._font_cache = {}
        save_json(CONF_FILE, self.conf)
        self.apply_theme()

    def _build_style(self):
        t = self.theme()
        s = ttk.Style(self)
        try:
            s.theme_use("clam")
        except Exception:
            pass
        self.configure(bg=t["bg"])
        s.configure("TFrame", background=t["panel"])
        s.configure("Card.TFrame", background=t["card"])
        s.configure("TLabelframe", background=t["panel"], foreground=t["fg"],
                    bordercolor=t["border"])
        s.configure("TLabelframe.Label", background=t["panel"], foreground=t["sub"])
        _f = self.font_family()
        s.configure("TLabel", background=t["panel"], foreground=t["fg"], font=(_f, 10))
        s.configure("Card.TLabel", background=t["card"], foreground=t["fg"])
        s.configure("Sub.TLabel", background=t["panel"], foreground=t["sub"])
        s.configure("Sub.Card.TLabel", background=t["card"], foreground=t["sub"])
        s.configure("Title.TLabel", background=t["panel"], foreground=t["fg"],
                    font=(self.font_family(), 17, "bold"))
        s.configure("TButton", background=t["card"], foreground=t["fg"],
                    bordercolor=t["border"], focuscolor=t["accent"], padding=(10, 6),
                    font=(_f, 10))
        s.map("TButton", background=[("active", t["border"])])
        s.configure("Accent.TButton", background=t["accent"], foreground="#FFFFFF",
                    bordercolor=t["accent"], padding=(14, 8),
                    font=(self.font_family(), 11, "bold"))
        s.map("Accent.TButton", background=[("active", t["accent"])])
        s.configure("Ghost.TButton", background=t["panel"], foreground=t["sub"],
                    bordercolor=t["border"], padding=(8, 5), font=(_f, 9))
        s.configure("Nav.TButton", background=t["card"], foreground=t["fg"],
                    bordercolor=t["border"], padding=(12, 8),
                    font=(self.font_family(), 10))
        s.configure("TRadiobutton", background=t["panel"], foreground=t["fg"],
                    font=(_f, 10))
        s.configure("TCheckbutton", background=t["panel"], foreground=t["fg"],
                    font=(_f, 10))
        s.configure("TCombobox", fieldbackground=t["card"], background=t["panel"],
                    foreground=t["fg"], arrowcolor=t["fg"], font=(_f, 9))
        s.configure("TLabelframe.Label", background=t["panel"], foreground=t["sub"],
                    font=(_f, 10, "bold"))
        s.configure("Treeview.Heading", background=t["panel"], foreground=t["fg"],
                    font=(_f, 10, "bold"))
        s.configure("Treeview", background=t["card"], fieldbackground=t["card"],
                    foreground=t["fg"], bordercolor=t["border"], rowheight=26,
                    font=(_f, 10))
        s.configure("TProgressbar", background=t["accent"], troughcolor=t["border"])
        s.configure("TScrollbar", background=t["border"], troughcolor=t["panel"],
                    arrowcolor=t["fg"])

    def _sync_chrome_colors(self):
        """把根窗口、状态栏、三个页面 frame 的底色统一刷成当前主题色。
        状态栏此前只在 _build_shell 里建过一次，换主题时从没刷新，
        导致首页/刷题页底栏颜色不跟随背景色。"""
        t = self.theme()
        try:
            self.configure(bg=t["bg"])
        except Exception:
            pass
        for fr in (self.home_frame, self.quiz_frame, self.bank_frame, self.set_frame):
            if fr is not None:
                try:
                    fr.configure(bg=t["bg"])
                except Exception:
                    pass
        if getattr(self, "status_bar", None) is not None:
            try:
                self.status_bar.configure(bg=t["panel"],
                                          highlightbackground=t["border"])
                for w in self.status_bar.winfo_children():
                    if isinstance(w, tk.Label):
                        w.configure(bg=t["panel"], fg=t["sub"])
            except Exception:
                pass

    def apply_theme(self):
        self._build_style()
        self._sync_chrome_colors()
        self._repaint_all()

    def _repaint_all(self):
        page = self.page
        if page == "home":
            self.show_home(keep=True)
        elif page == "bank":
            self.show_banks(keep=True)
        elif page == "set":
            self.show_settings(keep=True)
        elif page == "quiz":
            self.build_quiz_page()
        self.status_var.set(self._status_text())

    # ------------------------------------------------------------ 外壳
    def _build_shell(self):
        t = self.theme()
        self.status_var = tk.StringVar(value=self._status_text())
        self.status_bar = tk.Frame(self, bg=t["panel"], height=26,
                                   highlightthickness=1, highlightbackground=t["border"])
        self.status_bar.pack(side="bottom", fill="x")
        self.status_bar.pack_propagate(False)
        tk.Label(self.status_bar, textvariable=self.status_var, bg=t["panel"], fg=t["sub"],
                 font=(self.font_family(), 9, "normal"), anchor="w", padx=10).pack(side="left", fill="x")
        tk.Label(self.status_bar, text="快捷键：Enter 下一题 | ← → 切题",
                 bg=t["panel"], fg=t["sub"], font=(self.font_family(), 9),
                 anchor="e", padx=10).pack(side="right")

        self.body = tk.Frame(self, bg=self.theme()["bg"])
        self.body.pack(side="top", fill="both", expand=True)

        self.home_frame = tk.Frame(self.body, bg=self.theme()["bg"])
        self.quiz_frame = tk.Frame(self.body, bg=self.theme()["bg"])
        self.bank_frame = tk.Frame(self.body, bg=self.theme()["bg"])
        self.set_frame = tk.Frame(self.body, bg=self.theme()["bg"])
        self.page = "home"

    def _status_text(self):
        total = self.stats.get("total", 0)
        right = self.stats.get("right", 0)
        wrong = self.stats.get("wrong", 0)
        rate = (right / (right + wrong) * 100) if (right + wrong) else 0.0
        return "今日刷题 %d 题   |   正确率 %.1f%%   |   错题数 %d" % (total, rate, wrong)

    def switch_page(self, name):
        for f in (self.home_frame, self.quiz_frame, self.bank_frame, self.set_frame):
            f.pack_forget()
        bg = self.theme()["bg"]
        if name == "home":
            self.home_frame.configure(bg=bg)
            self.home_frame.pack(fill="both", expand=True)
        elif name == "bank":
            self.bank_frame.configure(bg=bg)
            self.bank_frame.pack(fill="both", expand=True)
        elif name == "set":
            self.set_frame.configure(bg=bg)
            self.set_frame.pack(fill="both", expand=True)
        else:
            self.quiz_frame.configure(bg=bg)
            self.quiz_frame.pack(fill="both", expand=True)
        self.page = name
        # 滚轮只在答题页生效，其它页面解绑，避免设置页下拉框等被误滚
        if name == "quiz":
            self._install_wheel()
        else:
            self._uninstall_wheel()

    # ------------------------------------------------------------ 首页
    def show_home(self, keep=False):
        self.switch_page("home")
        for c in self.home_frame.winfo_children():
            c.destroy()
        t = self.theme()
        f = self.font_family()

        head = tk.Frame(self.home_frame, bg=t["bg"])
        head.pack(fill="x", padx=28, pady=(22, 4))
        tk.Label(head, text=APP_NAME, bg=t["bg"], fg=t["fg"],
                 font=(f, 22, "bold")).pack(side="left")
        tk.Label(head, text="  电脑端医学题库练习 · AI一键解析 / 字体调整、更改背景色 / AI辅助导入题库",
                 bg=t["bg"], fg=t["sub"], font=(f, 10)).pack(side="left", pady=(8, 0))

        # 背景色选择：与刷题页顶栏保持同一套主题键，切换即时生效
        tk.Label(head, text="背景", bg=t["bg"], fg=t["sub"],
                 font=(f, 9)).pack(side="right", padx=(6, 4))
        home_theme_var = tk.StringVar(value=THEMES[self.conf["theme"]]["name"])
        cb_home_th = ttk.Combobox(
            head, values=[THEMES[k]["name"] for k in THEME_KEYS],
            width=8, state="readonly", textvariable=home_theme_var, font=(f, 9))
        cb_home_th.pack(side="right")
        cb_home_th.bind(
            "<<ComboboxSelected>>",
            lambda e: self.set_theme_by_name(cb_home_th.get()))

        grid = tk.Frame(self.home_frame, bg=t["bg"])
        grid.pack(fill="both", expand=True, padx=28, pady=14)
        HOME_COLS, HOME_ROWS = 5, 2
        for c in range(HOME_COLS):
            grid.columnconfigure(c, weight=1, uniform="slot")
        for r in range(HOME_ROWS):
            grid.rowconfigure(r, weight=1, uniform="srow")

        # 图标字段：以 "ico:" 开头时走自绘几何图标（_draw_home_icon），
        # 否则按字符文本渲染。几何图标不受题目字体影响，左右留白对称。
        slots = [("题库管理", "导入 · 查看 · 删除题库", "ico:book", self.show_banks, True),
                 ("开始刷题", "选择题库与练习模式", "ico:pc", self.open_quiz_setup, True)]
        for i in range(2, 10):
            if i == 9:                      # 第 10 位：设置入口
                slots.append(("设置", "字体 · 外观 · 通用设置", "ico:gear",
                              self.show_settings, True))
            else:
                slots.append((SLOT_TITLE[i], "功能预留，敬请期待",
                              "ico:plus", None, False))

        # 字号：图标 28 / 标题 17 / 说明 13 / 序号 13 / 预留位 12
        self._home_fonts = {"icon": 28, "title": 17, "desc": 13, "no": 13, "tag": 12}

        for i, (title, desc, icon, cmd, enabled) in enumerate(slots):
            r, c = divmod(i, HOME_COLS)
            cell = tk.Frame(grid, bg=t["bg"])
            cell.grid(row=r, column=c, padx=7, pady=7, sticky="nsew")
            card_bg = t["card"] if enabled else t["panel"]
            card = tk.Frame(cell, bg=card_bg, cursor="hand2" if enabled else "arrow",
                            highlightthickness=1, highlightbackground=t["border"],
                            highlightcolor=t["accent"])
            card.place(relx=0, rely=0, relwidth=1, relheight=1)
            fg = t["fg"] if enabled else t["sub"]

            # 居中容器：内容高度由子控件决定，整体在卡片内垂直居中；
            # 顶部多留 14px 抵消左上角序号占据的空间，使视觉中心落在卡片正中
            box = tk.Frame(card, bg=card_bg)
            box.place(relx=0.5, rely=0.5, anchor="center", relwidth=0.94)
            box.pack_propagate(True)
            # 入口编号 1-10，左上角统一标注（不参与居中）
            tk.Label(card, text=str(i + 1), bg=card_bg,
                     fg=t["accent"] if enabled else t["border"],
                     font=(f, self._home_fonts["no"], "bold")).place(x=8, y=6)
            # 图标独占一行：两侧等宽弹簧保证落在水平中线，不会因标题宽度而偏
            icon_row = tk.Frame(box, bg=card_bg)
            icon_row.pack(fill="x")
            tk.Frame(icon_row, bg=card_bg).pack(side="left", expand=True)
            if isinstance(icon, str) and icon.startswith("ico:"):
                self._draw_home_icon(icon_row, icon[4:], card_bg,
                                     t["accent"] if enabled else t["border"])
            else:
                tk.Label(icon_row, text=icon, bg=card_bg,
                         fg=t["accent"] if enabled else t["border"],
                         font=self.cn_font_spec(self._home_fonts["icon"])
                         ).pack(side="left")
            tk.Frame(icon_row, bg=card_bg).pack(side="left", expand=True)
            # 标题：与答题页题干同一套渲染（PIL 自绘 + 题目字体），保持显示逻辑一致
            # 必须与答题页题干、设置页预览同源，都走 _rich_font_path()。
            # 早先直接读 conf，在字体被复制到 FONT_DIR 后会指向失效的旧路径，
            # 导致「设置页预览变了、首页纹丝不动」。
            qfp = _rich_font_path()
            # 两条分支必须互斥：此前用 `if not qfp` 兜底，自绘成功时默认标签
            # 仍会被 pack 一次，于是出现「自绘标题在左上 + 默认标题在正中」双份
            title_drawn = False
            if qfp:
                try:
                    # 自绘路径：画布撑满卡片宽度、文字逐行居中，不走
                    # make_rich_label 的 anchor="w"，避免标题贴到左上
                    _tb = make_centered_label(
                        box, title, card_bg, fg,
                        _px(self.conf.get("font_size", 15) + 4), 1000,
                        bold=True, font_path=qfp, pad_y=4, pady=(8, 0))
                    _tb.bind("<Button-1>", lambda e, cb=cmd: cb() if enabled else None)
                    title_drawn = True
                except Exception as _e:
                    # 自绘任何失败都要显式回落，不能留空白；
                    # 早先异常被 Tk 吞掉，界面表现为「字体没换」
                    title_drawn = False
                    print("[首页标题自绘失败，已回落默认字体] %r" % (_e,))
            if not title_drawn:
                tk.Label(box, text=title, bg=card_bg, fg=fg, anchor="center",
                         justify="center",
                         font=self.cn_font_spec(self.conf.get("font_size", 15) + 4, "bold")
                         ).pack(fill="x", pady=(8, 0))
            # 说明文字仅预留位保留，可用入口不显示
            if not enabled:
                tk.Label(box, text=desc, bg=card_bg, fg=t["sub"],
                         anchor="center", justify="center",
                         font=self.cn_font_spec(self._home_fonts["desc"])
                         ).pack(fill="x", pady=(4, 0))
                tk.Label(box, text="预留位", bg=card_bg, fg=t["border"],
                         anchor="center", justify="center",
                         font=self.cn_font_spec(self._home_fonts["tag"])
                         ).pack(fill="x", pady=(5, 0))
            if enabled:
                for wdg in (box, card):
                    wdg.bind("<Button-1>", lambda e, cb=cmd: cb())
                card.bind("<Enter>", lambda e, cd=card: cd.configure(
                    highlightbackground=self.theme()["accent"]))
                card.bind("<Leave>", lambda e, cd=card: cd.configure(
                    highlightbackground=self.theme()["border"]))

        # 每日刷题数据只保留在窗口底部状态栏，这里不再重复显示

    # ------------------------------------------------------------ 首页图标
    @staticmethod
    def _gear_pts(cx, r_out, r_in, teeth):
        """生成齿轮多边形顶点，按角度均匀分布，天然关于中心对称。"""
        import math
        pts = []
        step = math.pi / teeth          # 每齿占 180/teeth 度（半齿外、半齿内）
        for i in range(teeth * 2):
            a = i * step - math.pi / 2
            r = r_out if i % 2 == 0 else r_in
            pts.append((cx + r * math.cos(a), cx + r * math.sin(a)))
        return pts

    def _draw_home_icon(self, parent, kind, bg, fg):
        """用 Canvas 画几何图标，保证左右严格对称。

        字符图标（emoji / 符号）字形本身左右留白不均，再怎么居中都会
        看着偏移；这里所有坐标都以 S/2 为轴心对称给出。
        S 为画布边长，所有坐标按 S 等比换算，改 S 不用改坐标。
        """
        S = 48
        cv = tk.Canvas(parent, width=S, height=S, bg=bg,
                       highlightthickness=0, bd=0)
        cv.pack(side="left")
        c = S / 2.0                      # 中心轴
        o = {
            "book": lambda: (
                # 书：书脊 + 两页书页，整体关于 c 对称
                cv.create_rectangle(c - 15, c - 12, c + 15, c + 13,
                                    outline=fg, width=2),
                cv.create_line(c, c - 12, c, c + 13, fill=fg, width=2),
                cv.create_line(c - 11, c - 5, c - 3, c - 5, fill=fg, width=1),
                cv.create_line(c - 11, c + 1, c - 3, c + 1, fill=fg, width=1),
                cv.create_line(c + 3, c - 5, c + 11, c - 5, fill=fg, width=1),
                cv.create_line(c + 3, c + 1, c + 11, c + 1, fill=fg, width=1),
            ),
            "pc": lambda: (
                # 电脑：显示器外框 + 内屏 + 底座，全部关于 c 对称
                cv.create_rectangle(c - 15, c - 13, c + 15, c + 8,
                                    outline=fg, width=2),
                cv.create_rectangle(c - 12, c - 10, c + 12, c + 4,
                                    fill=fg, outline=fg),
                cv.create_polygon(c - 7, c + 12, c + 7, c + 12,
                                  c + 9, c + 8, c - 9, c + 8,
                                  fill=fg, outline=fg),
                cv.create_rectangle(c - 11, c + 12, c + 11, c + 14,
                                    fill=fg, outline=fg),
            ),
            "gear": lambda: (
                # 齿轮：8 齿多边形 + 中心孔
                cv.create_polygon(self._gear_pts(c, 15, 11, 8), fill=fg, outline=fg),
                cv.create_oval(c - 5, c - 5, c + 5, c + 5, fill=bg, outline=bg),
            ),
            "plus": lambda: (
                # 预留位：等长横竖两笔
                cv.create_line(c - 11, c, c + 11, c, fill=fg, width=2),
                cv.create_line(c, c - 11, c, c + 11, fill=fg, width=2),
                cv.create_oval(c - 13, c - 13, c + 13, c + 13,
                               outline=fg, width=1),
            ),
        }
        fn = o.get(kind, o["plus"])
        try:
            fn()
        except Exception as e:
            print("[首页图标绘制失败] %s: %r" % (kind, e))
        return cv

    # ------------------------------------------------------------ 设置
    def open_intro(self):
        """从设置页重新打开使用说明。"""
        self.show_intro()

    def show_settings(self, keep=False):
        self.switch_page("set")
        for c in self.set_frame.winfo_children():
            c.destroy()
        t, f = self.theme(), self.font_family()

        head = tk.Frame(self.set_frame, bg=t["bg"])
        head.pack(fill="x", padx=24, pady=(18, 6))
        tk.Label(head, text="设置", bg=t["bg"], fg=t["fg"],
                 font=(f, 18, "bold")).pack(side="left")
        tk.Label(head, text="  作用于刷题页的题干与选项，以及首页十个入口的文字；支持 .ttf ，选择后即时生效",
                 bg=t["bg"], fg=t["sub"], font=(f, 9)).pack(side="left", pady=(8, 0))
        ttk.Button(head, text="查看使用说明", style="Ghost.TButton",
                   command=self.open_intro).pack(side="right", padx=4)
        ttk.Button(head, text="返回首页", style="Ghost.TButton",
                   command=self.show_home).pack(side="right", padx=4)

        # 设置页内容较多，整体放进 Canvas+Scrollbar，保证滚到底能看到「关于软件信息」
        host = tk.Frame(self.set_frame, bg=t["bg"])
        host.pack(fill="both", expand=True)
        sc = tk.Canvas(host, bg=t["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(host, orient="vertical", command=sc.yview)
        sc.configure(yscrollcommand=sb.set)
        sc.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        body = tk.Frame(sc, bg=t["bg"])
        body.columnconfigure(0, weight=1)
        win_id = sc.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>",
                  lambda e: sc.configure(scrollregion=sc.bbox("all")))
        sc.bind("<Configure>",
                lambda e: sc.itemconfigure(win_id, width=e.width))
        # 让全局滚轮的「是否在设置页内」判断以 body 为基准
        self.set_scroll_target = body

        # 进入页面时从顶部开始，并预置一次滚动范围
        sc.update_idletasks()
        sc.configure(scrollregion=sc.bbox("all"))
        sc.yview_moveto(0)

        items = [
            ("题目字体", "q", "q_font_path",
             "作用于刷题页题干与选项文字，以及首页十个入口的文字；未设置时使用系统默认字体。！！！可在C:\Windows\Fonts查找你想用的字体！！！"),
        ]
        for row, (title, which, key, desc) in enumerate(items):
            box = tk.LabelFrame(body, text=title, bg=t["panel"], fg=t["fg"],
                                bd=1, relief="groove",
                                labelanchor="nw", font=(f, 11, "bold"))
            box.grid(row=row, column=0, sticky="ew", pady=(0, 12))
            box.columnconfigure(0, weight=1)

            cur = self.conf.get(key, "")
            cur_name = os.path.basename(cur) if cur else "系统默认字体"
            state = tk.Label(box, text="当前：%s" % cur_name, bg=t["panel"],
                             fg=t["fg"] if cur else t["sub"],
                             font=(f, 11, "bold" if cur else "normal"),
                             anchor="w", justify="left", wraplength=760)
            state.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 4))

            tk.Label(box, text=desc, bg=t["panel"], fg=t["sub"],
                     font=(f, 9), anchor="w", wraplength=760)\
                .grid(row=1, column=0, sticky="ew", padx=14)

            btns = tk.Frame(box, bg=t["panel"])
            btns.grid(row=2, column=0, sticky="w", padx=14, pady=10)
            ttk.Button(btns, text="选择字体文件…", style="Accent.TButton",
                       command=lambda w=which: self.pick_font_file(w))\
                .pack(side="left")
            ttk.Button(btns, text="恢复默认",
                       command=lambda w=which: (self.reset_font(w),
                                                self.show_settings(keep=True)))\
                .pack(side="left", padx=8)

            # 实时预览：直接用题目字体渲染，选完立刻看出字形变化
            pv_text = "预览 Ag 题干：女，28 岁，停经 50 天，最可能的诊断是"
            pv_holder = tk.Frame(box, bg=t["card"], bd=1, relief="solid")
            pv_holder.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 12))
            fp = _rich_font_path()
            if fp:
                # 题目字体走 Pillow 渲染，预览与实际显示完全一致
                make_rich_label(pv_holder, pv_text, t["card"], t["fg"],
                                _px(12), 1000, font_path=fp, pad_y=10)
            else:
                tk.Label(pv_holder, text=pv_text, bg=t["card"], fg=t["fg"],
                         font=("TkDefaultFont", 12), anchor="w",
                         justify="left", wraplength=1000, padx=10, pady=8)\
                    .pack(fill="x")

        # ---- AI 解答配置
        ai_box = tk.LabelFrame(body, text="AI 解答", bg=t["panel"], fg=t["fg"],
                               bd=1, relief="groove", labelanchor="nw",
                               font=(f, 11, "bold"))
        ai_box.grid(row=len(items), column=0, sticky="ew", pady=(0, 12))
        ai_box.columnconfigure(1, weight=1)

        tk.Label(ai_box, text="调用任意 OpenAI 兼容的聊天接口，在刷题页点「AI 解答」即可对当前题目提问。"
                             "密钥只保存在本机配置文件，不会外传。",
                 bg=t["panel"], fg=t["sub"], font=(f, 9),
                 anchor="w", wraplength=900)\
            .grid(row=0, column=0, columnspan=3, sticky="ew", padx=14, pady=(10, 6))

        self.ai_vars = {
            "ai_base_url": tk.StringVar(value=self.conf.get("ai_base_url", "")),
            "ai_api_key": tk.StringVar(value=self.conf.get("ai_api_key", "")),
            "ai_model": tk.StringVar(value=self.conf.get("ai_model", "")),
            "ai_temperature": tk.StringVar(value=str(self.conf.get("ai_temperature", 0.3))),
            "ai_timeout": tk.StringVar(value=str(self.conf.get("ai_timeout", 60))),
        }
        rows = [
            ("Base URL", "ai_base_url", 0, "接口地址，填到 /v1 即可，例如 https://api.deepseek.com/v1"),
            ("API Key", "ai_api_key", 1, "形如 sk-xxxxxxxx；留空则不启用 AI 解答"),
            ("模型名称", "ai_model", 0, "按服务商文档填写，例如 deepseek-chat、gpt-4o-mini、qwen-plus"),
            ("温度", "ai_temperature", 0, "0~1，越小答案越稳定，建议 0.2~0.4"),
            ("超时（秒）", "ai_timeout", 0, "请求多久算超时，网络慢可调大到 120"),
        ]
        r = 1
        for label, key, span, hint in rows:
            tk.Label(ai_box, text=label, bg=t["panel"], fg=t["fg"],
                     font=(f, 10), anchor="w", width=10)\
                .grid(row=r, column=0, sticky="w", padx=(14, 4), pady=3)
            show = "*" * 24 if (key == "ai_api_key" and self.ai_vars[key].get()) else ""
            ent = ttk.Entry(ai_box, textvariable=self.ai_vars[key],
                            width=58, show=show)
            ent.grid(row=r, column=1, sticky="ew", padx=4, pady=3)
            if key == "ai_api_key":
                self._ai_key_entry = ent
                ttk.Button(ai_box, text="显示", width=6,
                           command=self._toggle_key_visible)\
                    .grid(row=r, column=2, padx=(0, 14), pady=3)
            r += 1
            tk.Label(ai_box, text=hint, bg=t["panel"], fg=t["sub"],
                     font=(f, 8), anchor="w", wraplength=900)\
                .grid(row=r, column=0, columnspan=3, sticky="ew",
                      padx=18, pady=(0, 4))
            r += 1

        tk.Label(ai_box, text="提示词（可用 %s 代表题目全文）" % AI_PLACEHOLDER,
                 bg=t["panel"], fg=t["fg"], font=(f, 10), anchor="w")\
            .grid(row=r, column=0, columnspan=3, sticky="w", padx=14, pady=(8, 2))
        r += 1
        self.ai_prompt_text = tk.Text(ai_box, height=5, wrap="word", bd=1,
                                      relief="solid", bg=t["card"], fg=t["fg"],
                                      insertbackground=t["fg"],
                                      font=self.cn_font_spec(10))
        self.ai_prompt_text.grid(row=r, column=0, columnspan=3, sticky="ew",
                                 padx=14, pady=(0, 6))
        self.ai_prompt_text.insert("1.0", self.conf.get("ai_prompt", "") or DEFAULT_AI["ai_prompt"])
        r += 1

        btns = tk.Frame(ai_box, bg=t["panel"])
        btns.grid(row=r, column=0, columnspan=3, sticky="w", padx=14, pady=(2, 12))
        ttk.Button(btns, text="保存 AI 设置", style="Accent.TButton",
                   command=self.save_ai_conf).pack(side="left")
        ttk.Button(btns, text="测试连接",
                   command=self.test_ai_conn).pack(side="left", padx=8)
        ttk.Button(btns, text="恢复默认提示词",
                   command=lambda: self.reset_ai_prompt()).pack(side="left", padx=4)
        self.ai_state_lab = tk.Label(btns, text=self._ai_state_text(),
                                     bg=t["panel"], fg=t["sub"], font=(f, 9))
        self.ai_state_lab.pack(side="left", padx=12)

        # 设置页所有配置区块构建完毕，交给统一钩子追加尾部区块。
        # 新增任何设置项都只管往 body 里 grid，关于信息由这里兜底，
        # 保证它永远是设置页的最后一个区块。
        self._build_settings_footer(body)

        # 设置页内容常超出窗口，挂滚轮滚动（scroll_target 指向本页容器）
        self.set_scroll_target = self.set_frame
        self._install_wheel()

    # ------------------------------------------------------------ 设置页尾部
    def _build_settings_footer(self, body):
        """设置页末尾区块：关于软件信息。

        集中在一个方法里，是为了让「关于」不依赖任何具体配置项的
        行号或顺序；以后增删设置项都不会把它挤到中间去。
        """
        t, f = self.theme(), self.font_family()
        row = body.grid_size()[1]          # 当前已占用的行号，直接接在最后

        about = tk.LabelFrame(body, text="关于软件信息", bg=t["panel"], fg=t["fg"],
                              bd=1, relief="groove", labelanchor="nw",
                              font=(f, 11, "bold"))
        about.grid(row=row, column=0, sticky="ew", pady=(0, 12))
        about.columnconfigure(1, weight=1)

        info = [
            ("软件名称", APP_NAME),
            ("版本", APP_VERSION),
            ("数据目录", DATA_DIR),
            ("字体目录", FONT_DIR),
            ("Python", sys.version.split()[0]),
            ("平台", platform.system() + " " + platform.release()),
        ]
        inner = tk.Frame(about, bg=t["panel"])
        inner.grid(row=0, column=0, columnspan=2, sticky="ew", padx=14, pady=(6, 4))
        inner.columnconfigure(1, weight=1)
        for i, (k, v) in enumerate(info):
            tk.Label(inner, text=k + "：", bg=t["panel"], fg=t["sub"],
                     font=(f, 9), anchor="w", width=10).grid(
                row=i, column=0, sticky="nw", pady=1)
            tk.Label(inner, text=v, bg=t["panel"], fg=t["fg"],
                     font=(f, 9), anchor="w", justify="left",
                     wraplength=760).grid(
                row=i, column=1, sticky="w", pady=1)

        tk.Label(about,
                 text="本地运行的刷题练习工具，题库与配置均保存在本机，"
                      "不上传任何数据。AI 解答功能由你自行配置的第三方接口提供。",
                 bg=t["panel"], fg=t["sub"], font=(f, 8), anchor="w",
                 justify="left", wraplength=860).grid(
            row=1, column=0, columnspan=2, sticky="w", padx=14, pady=(2, 10))

    def _ai_state_text(self):
        return "已配置" if (self.conf.get("ai_api_key") or "").strip() else "未配置，AI 解答不可用"

    def _toggle_key_visible(self):
        if not hasattr(self, "_ai_key_entry"):
            return
        cur = self.ai_vars["ai_api_key"].get()
        show = self._ai_key_entry.cget("show")
        self._ai_key_entry.configure(show="" if show else "*")
        # 显示明文时把真实内容回填，隐藏时不改动变量
        if show and cur == "*" * 24:
            self.ai_vars["ai_api_key"].set(self.conf.get("ai_api_key", ""))

    def reset_ai_prompt(self):
        self.ai_prompt_text.delete("1.0", "end")
        self.ai_prompt_text.insert("1.0", DEFAULT_AI["ai_prompt"])

    def collect_ai_conf(self):
        """把界面输入写回 self.conf，做基本校验，返回 (ok, 错误信息)"""
        url = self.ai_vars["ai_base_url"].get().strip()
        key = self.ai_vars["ai_api_key"].get().strip()
        model = self.ai_vars["ai_model"].get().strip()
        if key == "*" * 24:
            key = self.conf.get("ai_api_key", "")
        if not url.startswith(("http://", "https://")):
            return False, "Base URL 必须以 http:// 或 https:// 开头。"
        if not model:
            return False, "请填写模型名称。"
        try:
            tp = float(self.ai_vars["ai_temperature"].get())
            if not 0 <= tp <= 2:
                return False, "温度需在 0~2 之间。"
        except Exception:
            return False, "温度需填写数字，例如 0.3。"
        try:
            to = int(float(self.ai_vars["ai_timeout"].get()))
            if to < 5:
                return False, "超时时间不能小于 5 秒。"
        except Exception:
            return False, "超时时间需填写整数秒，例如 60。"
        prompt = self.ai_prompt_text.get("1.0", "end").strip()
        self.conf["ai_base_url"] = url
        self.conf["ai_api_key"] = key
        self.conf["ai_model"] = model
        self.conf["ai_temperature"] = tp
        self.conf["ai_timeout"] = to
        self.conf["ai_prompt"] = prompt or DEFAULT_AI["ai_prompt"]
        return True, ""

    def save_ai_conf(self):
        ok, err = self.collect_ai_conf()
        if not ok:
            messagebox.showwarning("设置有误", err)
            return
        save_json(CONF_FILE, self.conf)
        self.ai_state_lab.configure(text=self._ai_state_text())
        messagebox.showinfo("已保存", "AI 设置已保存到本机。\n\n现在可在刷题页点「AI 解答」对当前题目提问。")

    def test_ai_conn(self):
        ok, err = self.collect_ai_conf()
        if not ok:
            messagebox.showwarning("设置有误", err)
            return
        if not self.conf.get("ai_api_key"):
            messagebox.showinfo("提示", "请先填写 API Key 再测试。")
            return
        self.ai_state_lab.configure(text="测试中…")
        probe = Question(kind="S", stem="（连通性测试，请只回复两个字：正常）",
                         options=[("A", "测试项一"), ("B", "测试项二")], answer="A")
        saved = self.conf.get("ai_prompt", "")

        def on_done(text):
            self.after(0, lambda: (
                self.ai_state_lab.configure(text="连接正常"),
                messagebox.showinfo("测试成功",
                                    "接口连通，模型返回：\n\n%s" % text[:300])))

        def on_error(msg):
            def run():
                self.ai_state_lab.configure(text="连接失败")
                messagebox.showwarning("测试失败", msg)
            self.after(0, run)

        # 测试不走业务提示词，避免带上题目模板
        self.conf["ai_prompt"] = "你是测试助手，请按用户要求简短回复。"
        request_ai(dict(self.conf), probe, on_done, on_error)
        self.conf["ai_prompt"] = saved

    # ------------------------------------------------------------ 题库管理
    def refresh_banks(self):
        """只扫目录、不解析文件。千题级题库的解析推迟到真正需要题目时，
        并走缓存，启动和切页不会被正则拖住。"""
        ensure_dirs()
        self.banks = []
        for fn in sorted(os.listdir(BANK_DIR)):
            if fn.lower().endswith((".md", ".markdown", ".docx", ".txt", ".json")):
                try:
                    self.banks.append(Bank(os.path.join(BANK_DIR, fn), lazy=True))
                except Exception:
                    pass

    def show_banks(self, keep=False):
        self.switch_page("bank")
        for c in self.bank_frame.winfo_children():
            c.destroy()
        t, f = self.theme(), self.font_family()

        head = tk.Frame(self.bank_frame, bg=t["bg"])
        head.pack(fill="x", padx=24, pady=(18, 6))
        tk.Label(head, text="题库管理", bg=t["bg"], fg=t["fg"],
                 font=(f, 18, "bold")).pack(side="left")
        tk.Label(head, text="  目前支持Word(.docx)",
                 bg=t["bg"], fg=t["sub"], font=(f, 9)).pack(side="left", pady=(8, 0))
        ttk.Button(head, text="返回首页", style="Ghost.TButton",
                   command=self.show_home).pack(side="right", padx=4)
        ttk.Button(head, text="删除选中题库", style="Ghost.TButton",
                   command=self.delete_bank).pack(side="right", padx=4)
        ttk.Button(head, text="导入题库", style="Accent.TButton",
                   command=self.import_bank).pack(side="right", padx=4)

        body = tk.Frame(self.bank_frame, bg=t["bg"])
        body.pack(fill="both", expand=True, padx=24, pady=6)
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=2)
        body.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(body, text="题库列表", padding=8)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        cols = ("name", "kind", "num")
        self.tree = ttk.Treeview(left, columns=cols, show="headings", height=12)
        self.tree.heading("name", text="题库名称")
        self.tree.heading("kind", text="格式")
        self.tree.heading("num", text="题目数")
        self.tree.column("name", width=280, anchor="w")
        self.tree.column("kind", width=80, anchor="center")
        self.tree.column("num", width=70, anchor="center")
        vs = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self._on_tree_dbl)

        right = ttk.LabelFrame(body, text="题目预览 / 格式说明", padding=10)
        right.grid(row=0, column=1, sticky="nsew")
        self.prev_text = tk.Text(right, wrap="word", font=(f, 10), bd=0,
                                 bg=t["card"], fg=t["fg"],
                                 insertbackground=t["fg"], spacing1=2, spacing3=4)
        ps = ttk.Scrollbar(right, orient="vertical", command=self.prev_text.yview)
        self.prev_text.configure(yscrollcommand=ps.set)
        self.prev_text.pack(side="left", fill="both", expand=True)
        ps.pack(side="right", fill="y")
        self.prev_text.insert("1.0", self._fmt_help())
        self.prev_text.configure(state="disabled")
        self.fill_tree()

    def _fmt_help(self):
        return ("【题库文件格式】\n\n"
                "每题以一级或二级标题开头，例如：\n\n"
                "单选题：\n"
                "1．题干内容……\n"
                "A．选项一\nB．选项二\nC．选项三\nD．选项四\n"
                "答案：A\n\n"
                "多选题：\n"
                "1．题干内容……\n"
                "A．选项一\nB．选项二\nC．选项三\nD．选项四\n"
                "答案：AC\n\n"
                "主观题：\n"
                "1．题干内容……\n"
                "答案：阿巴阿巴……\n\n"
                "或者没有任何标题（推荐！），例如：\n\n"
                "1．题干内容……\n"
                "A．选项一\nB．选项二\nC．选项三\nD．选项四\n"
                "答案：A\n\n"
                "2．题干内容……\n"
                "A．选项一\nB．选项二\nC．选项三\nD．选项四\n"
                "答案：AC\n\n"
                "3．题干内容……\n"
                "答案：阿巴阿巴……\n\n"
                "题型按「答案」自动判断：1 个字母=单选，2 个及以上字母=多选，没有选项=主观题。\n"
                "主观题同样会显示答案，请把参考答案写在「答案：」后；没有答案时显示「暂无参考答案」。\n"
                "题库只保存答案，不保存解析。\n"
                "支持选项符号：A.  A、  A)  A： 均可识别；答案行可用「答案：」或「正确答案：」。\n\n""双击左侧题库可预览已解析的题目。")

    def fill_tree(self):
        if not hasattr(self, "tree"):
            return
        # 批量增删：逐行 insert 会每行触发一次重绘，题库多时明显卡顿。
        # 先清旧行，插完再一次性刷新，只重绘一次。
        old = self.tree.get_children()
        if old:
            self.tree.delete(*old)
        rows = []
        for b in self.banks:
            ext = os.path.splitext(b.path)[1].lstrip(".").upper()
            rows.append((b.name, ext, b.count))
        for name, ext, cnt in rows:
            self.tree.insert("", "end", values=(name, ext, cnt))
        self.tree.event_generate("<<RefreshBanks>>")   # 触发一次重绘
        # 选中项与冻结状态在刷新后需要复位
        sel = getattr(self, "_bank_sel", "")
        if sel:
            for iid in self.tree.get_children():
                if self.tree.item(iid, "values") and self.tree.item(iid, "values")[0] == sel:
                    self.tree.selection_set(iid)
                    break

    def import_bank(self):
        paths = filedialog.askopenfilenames(
            title="选择题库文件",
            filetypes=[("题库文件", "*.md *.markdown *.docx *.txt *.json"),
                       ("Markdown", "*.md *.markdown"),
                       ("Word 文档", "*.docx"), ("全部文件", "*.*")])
        if not paths:
            return
        # 千题级 docx 解析要几秒到十几秒，必须放后台，否则主线程卡成「未响应」
        self._import_abort = False
        self._import_win = self._make_import_dialog(len(paths))

        def worker():
            ok, fail = [], []
            for n, p in enumerate(paths, 1):
                if self._import_abort:
                    fail.append((os.path.basename(p), "已取消"))
                    continue
                self.after(0, lambda i=n, t=os.path.basename(p): self._import_progress(i, t))
                try:
                    o, fa, _b = _do_import_one(p)
                except Exception as e:
                    o, fa = None, (os.path.basename(p), str(e))
                if o:
                    ok.append(o)
                if fa:
                    fail.append(fa)
            self.after(0, lambda: self._import_finish(ok, fail))

        threading.Thread(target=worker, daemon=True).start()

    def _make_import_dialog(self, total):
        t, f = self.theme(), self.font_family()
        win = tk.Toplevel(self)
        win.title("正在导入")
        win.configure(bg=t["bg"])
        win.resizable(False, False)
        win.transient(self)
        tk.Label(win, text="正在导入题库…", bg=t["bg"], fg=t["fg"],
                 font=(f, 12, "bold")).pack(padx=24, pady=(16, 4))
        self._import_lab = tk.Label(win, text="准备开始", bg=t["bg"], fg=t["sub"],
                                    font=(f, 9), width=44, anchor="w")
        self._import_lab.pack(padx=24)
        pb = ttk.Progressbar(win, length=320, mode="determinate",
                             maximum=max(total, 1), value=0)
        self._import_pb = pb
        pb.pack(padx=24, pady=10)

        def cancel():
            self._import_abort = True
            btn.configure(state="disabled", text="正在取消…")

        btn = ttk.Button(win, text="取消", style="Ghost.TButton", command=cancel)
        btn.pack(pady=(0, 14))
        win.protocol("WM_DELETE_WINDOW", cancel)
        win.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_y() + (self.winfo_height() - win.winfo_height()) // 3
        win.geometry("+%d+%d" % (max(x, 0), max(y, 0)))
        return win

    def _import_progress(self, i, name):
        if hasattr(self, "_import_pb") and self._import_pb.winfo_exists():
            self._import_pb.configure(value=i)
        if hasattr(self, "_import_lab") and self._import_lab.winfo_exists():
            self._import_lab.configure(text="(%d) %s" % (i, name[:38]))

    def _import_finish(self, ok, fail):
        w = getattr(self, "_import_win", None)
        if w is not None and w.winfo_exists():
            w.destroy()
        # 后台线程已经把文件放进 BANK_DIR，这里只需重建列表
        self.refresh_banks()
        self.fill_tree()
        msg = ""
        if ok:
            msg += "导入成功：\n" + "\n".join("  · %s（%d 题）" % (n, c) for n, c in ok) + "\n"
        if fail:
            msg += "导入失败：\n" + "\n".join("  · %s：%s" % (n, r) for n, r in fail)
        if not ok and not fail:
            msg = "未选择文件。"
        messagebox.showinfo("导入结果", msg.strip())
        self._import_abort = False

    def selected_bank(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在列表中选中一个题库。")
            return None
        name = self.tree.item(sel[0], "values")[0]
        for b in self.banks:
            if b.name == name:
                return b
        return None

    def delete_bank(self):
        b = self.selected_bank()
        if not b:
            return
        if not messagebox.askyesno("确认删除", "确定删除题库「%s」？此操作不可恢复。" % b.name):
            return
        try:
            os.remove(b.path)
        except Exception:
            pass
        # 一并清掉该题库的缓存与作答状态，避免 state 目录里积垃圾
        for getter in (cache_path_for, state_path_for):
            try:
                fp = getter(b.path)
                if os.path.exists(fp):
                    os.remove(fp)
            except Exception:
                pass
        self.refresh_banks()
        self.fill_tree()
        self.banks = [x for x in self.banks if x.name != b.name]
        if self.cur_bank is b:
            self.cur_bank = None
        self.prev_text.configure(state="normal")
        self.prev_text.delete("1.0", "end")
        self.prev_text.insert("1.0", "已删除题库：" + b.name)
        self.prev_text.configure(state="disabled")

    def _on_tree_dbl(self, event=None):
        """双击题库行直接预览该行题库（不依赖当前选中行）"""
        iid = ""
        if event is not None:
            try:
                iid = self.tree.identify_row(event.y)
            except Exception:
                iid = ""
        if iid:
            self.tree.selection_set(iid)
            vals = self.tree.item(iid, "values")
            if vals:
                self.preview_bank(vals[0])
                return
        self.preview_bank()

    def preview_bank(self, bank_name=None):
        b = None
        if bank_name:
            for x in self.banks:
                if x.name == bank_name:
                    b = x
                    break
        else:
            b = self.selected_bank()
        if not b:
            return
        # 预览需要真实题目，走 ensure_loaded（命中缓存就不跑正则）
        b.ensure_loaded()
        lines = ["题库：%s   共 %d 题\n%s\n" % (b.name, b.count, "=" * 46)]
        for i, q in enumerate(b.questions[:40], 1):
            lines.append("%d. 【%s】%s" % (i, KIND_LABEL.get(kind_of(q), "单选题"), q.stem[:60]))
            for ch, v in q.options[:5]:
                lines.append("     %s. %s" % (ch, v[:40]))
            lines.append("     答案：%s" % (q.answer or "—"))
            lines.append("")
        if b.count > 40:
            lines.append("……(仅预览前 40 题)")
        self.prev_text.configure(state="normal")
        self.prev_text.delete("1.0", "end")
        self.prev_text.insert("1.0", "\n".join(lines))
        self.prev_text.configure(state="disabled")

    # ------------------------------------------------------------ 开始刷题设置
    def open_quiz_setup(self):
        self.refresh_banks()
        if not self.banks:
            messagebox.showinfo("提示", "还没有题库，请先导入题库文件。")
            self.show_banks()
            return
        t, f = self.theme(), self.font_family()
        win = tk.Toplevel(self)
        win.title("开始刷题")
        win.configure(bg=t["bg"])
        win.resizable(False, False)
        win.transient(self)
        win.grab_set()

        tk.Label(win, text="选择题库与练习模式", bg=t["bg"], fg=t["fg"],
                 font=(f, 14, "bold")).pack(padx=20, pady=(16, 8))

        frm = ttk.LabelFrame(win, text="题库", padding=10)
        frm.pack(padx=20, fill="x")
        names = ["%s（%d 题）" % (b.name, b.count) for b in self.banks]
        var_bank = tk.StringVar(value=names[0])
        cb = ttk.Combobox(frm, textvariable=var_bank, values=names,
                          state="readonly", width=42, font=(f, 10))
        cb.pack(fill="x")

        md = ttk.LabelFrame(win, text="练习模式", padding=10)
        md.pack(padx=20, pady=10, fill="x")
        var_mode = tk.StringVar(value=self.conf.get("mode", "order"))
        ttk.Radiobutton(md, text="顺序练习（按题库顺序）", value="order",
                        variable=var_mode).pack(anchor="w", pady=2)
        ttk.Radiobutton(md, text="随机练习（打乱题序）", value="random",
                        variable=var_mode).pack(anchor="w", pady=2)

        btns = tk.Frame(win, bg=t["bg"])
        btns.pack(padx=20, pady=(4, 16), fill="x")

        def start():
            name = var_bank.get().split("（")[0].strip()
            self.cur_bank = next((b for b in self.banks if b.name == name), self.banks[0])
            self.mode = var_mode.get()
            self.conf["mode"] = self.mode
            self.conf["bank"] = self.cur_bank.name
            save_json(CONF_FILE, self.conf)
            win.destroy()
            self.start_quiz()

        ttk.Button(btns, text="取消", style="Ghost.TButton",
                   command=win.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="开始", style="Accent.TButton",
                   command=start).pack(side="right", padx=4)
        win.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_y() + (self.winfo_height() - win.winfo_height()) // 3
        win.geometry("+%d+%d" % (x, y))

    def start_quiz(self):
        self.qs = self.cur_bank.questions
        self.idx = 0
        # 恢复上次作答状态：按题库身份读取，源文件变了会自动落到新文件（即空状态）
        self.answers = load_answers(self.cur_bank.path) if self.cur_bank else {}
        self.order = list(range(len(self.qs)))
        if self.mode == "random":
            random.shuffle(self.order)
        # 恢复到第一道未作答题，免得每次都从头翻
        first_undone = next(
            (i for i in self.order
             if not self.answers.get(i, {}).get("submitted")), 0)
        if not self.qs:
            messagebox.showinfo("提示", "该题库没有可用题目。")
            return
        self.idx = first_undone
        self.build_quiz_page()

    # ------------------------------------------------------------ 刷题页
    def _ensure_quiz_attrs(self):
        """答题页尚未构建时不渲染，避免兜底控件叠坏界面。"""
        return hasattr(self, "quiz_canvas")

    def build_quiz_page(self):
        self._build_style()               # 保证主题/字体变更先落到 ttk 样式
        self.switch_page("quiz")
        for c in self.quiz_frame.winfo_children():
            c.destroy()
        t, f = self.theme(), self.font_family()
        self.quiz_frame.configure(bg=t["bg"])

        # ---- 顶栏：样式设置
        top = tk.Frame(self.quiz_frame, bg=t["panel"], height=42,
                       highlightthickness=1, highlightbackground=t["border"])
        top.pack(side="top", fill="x")
        top.pack_propagate(False)

        def lab(txt):
            return tk.Label(top, text=txt, bg=t["panel"], fg=t["sub"], font=(f, 9))

        lab("字号").pack(side="left", padx=(12, 4))
        ttk.Button(top, text="A－", width=4, style="Ghost.TButton",
                   command=lambda: self.set_font_size(-1)).pack(side="left")
        self.size_lab = tk.Label(top, text=str(self.conf["font_size"]), bg=t["panel"],
                                 fg=t["fg"], font=(f, 9), width=3)
        self.size_lab.pack(side="left", padx=3)
        ttk.Button(top, text="A＋", width=4, style="Ghost.TButton",
                   command=lambda: self.set_font_size(1)).pack(side="left", padx=(0, 12))

        lab("背景").pack(side="left", padx=(12, 4))
        theme_var = tk.StringVar(value=THEMES[self.conf["theme"]]["name"])
        cb_th = ttk.Combobox(top, values=[THEMES[k]["name"] for k in THEME_KEYS],
                             width=8, state="readonly", textvariable=theme_var, font=(f, 9))
        cb_th.pack(side="left")
        cb_th.bind("<<ComboboxSelected>>", lambda e: self.set_theme_by_name(cb_th.get()))

        nav = tk.Frame(top, bg=t["panel"])
        nav.pack(side="right", padx=10)
        ttk.Button(nav, text="题库列表", style="Ghost.TButton",
                   command=self.show_banks).pack(side="right", padx=3)
        ttk.Button(nav, text="首页", style="Ghost.TButton",
                   command=self.show_home).pack(side="right", padx=3)
        self.mode_lab = tk.Label(nav, text="%s · %s" % (
            self.cur_bank.name if self.cur_bank else "",
            "顺序练习" if self.mode == "order" else "随机练习"),
            bg=t["panel"], fg=t["sub"], font=(f, 9))
        self.mode_lab.pack(side="right", padx=10)

        # ---- 主体：题干区 + 答题卡
        body = tk.Frame(self.quiz_frame, bg=t["bg"])
        body.pack(side="top", fill="both", expand=True)
        # 答题卡每行固定 10 题，栏宽不再按 2/3 收窄：按内容宽度定宽，左侧题目区吃剩余空间
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=0, minsize=SHEET_MIN_W)
        body.rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=t["bg"])
        left.grid(row=0, column=0, sticky="nsew", padx=(16, 8), pady=12)
        left.rowconfigure(1, weight=1)
        left.columnconfigure(0, weight=1)

        self.head_lab = tk.Label(left, text="", bg=t["bg"], fg=t["sub"],
                                 font=(f, 9), anchor="w")
        self.head_lab.grid(row=0, column=0, sticky="w", pady=(0, 4))

        canvas_host = tk.Frame(left, bg=t["bg"])
        canvas_host.grid(row=1, column=0, sticky="nsew")
        self.quiz_canvas = tk.Canvas(canvas_host, bg=t["bg"], highlightthickness=0)
        self.vs = ttk.Scrollbar(canvas_host, orient="vertical", command=self.quiz_canvas.yview)
        self.quiz_canvas.configure(yscrollcommand=self.vs.set)
        self.quiz_canvas.pack(side="left", fill="both", expand=True)
        self.vs.pack(side="right", fill="y")
        self.card = tk.Frame(self.quiz_canvas, bg=t["card"],
                             highlightthickness=1, highlightbackground=t["border"])
        self.win_id = self.quiz_canvas.create_window((0, 0), window=self.card, anchor="nw")
        self.card.bind("<Configure>",
                       lambda e: self.quiz_canvas.configure(scrollregion=self.quiz_canvas.bbox("all")))
        self.quiz_canvas.bind("<Configure>",
                         lambda e: self.quiz_canvas.itemconfigure(self.win_id, width=e.width))
        # 答题页滚轮：绑在画布及其全部子控件上（bind_all 加层级过滤），
        # 用 bindtags 插到 widget 类绑定之前，避免滚动条/控件吃掉事件。
        self._install_wheel()

        # 题干容器：Tk 标签与 PIL 自绘二选一，共用同一个位置
        # ---- 题目区：1 个题干区 + 5 个独立选项区（固定分区，见 render_question）
        # 必须先建好内部标签再 pack 容器，否则容器按 0 高度定型会把标签压没。
        self.stem_host = tk.Frame(self.card, bg=t["card"])
        self.stem_lab = tk.Label(self.stem_host, text="", bg=t["card"], fg=t["fg"],
                                 wraplength=760, justify="left", anchor="nw",
                                 font=self.cn_font_spec(self.conf["font_size"] + 2, "bold"))
        self.stem_lab.pack(fill="x", anchor="w")
        self.stem_rich = None
        self.stem_host.pack(fill="x", padx=20, pady=(18, 10))

        # 5 个选项区：每区一个独立 Frame，整块可点。区号固定，不随题目增减重建，
        # 这样无论用默认字体（Tk 标签）还是题目字体（Pillow 图片），
        # 点击都落在同一个 Frame 上，绑定只有一份，不会出现点不动。
        self.opt_zones = []
        self.opt_frame = tk.Frame(self.card, bg=t["card"])
        # 注意：先不 pack。主观题没有选项，整个选项容器直接不显示，
        # 选择题才在 render_question 里按需要填好再 pack。
        for i in range(MAX_OPTION_ZONES):
            z = tk.Frame(self.opt_frame, bg=t["card"])
            # 同一父容器只能用一种布局管理器，这里统一 pack（外层用的是 pack）
            z.pack(fill="x", expand=True, pady=3)
            inner = tk.Frame(z, bg=t["card"])
            inner.pack(fill="x", expand=True)
            self.opt_zones.append({"root": z, "inner": inner,
                                   "rich": None, "lab": None, "ch": None})

        self.ans_frame = tk.Frame(self.card, bg=t["card"])
        self.ans_frame.pack(fill="x", padx=20, pady=(4, 16))

        # AI 解答区：与主观题答案同样的呈现方式，按需展开
        self.ai_frame = tk.Frame(self.card, bg=t["card"])
        self.ai_loading = False

        # 底部：上一题 / 下一题
        bottom = tk.Frame(self.quiz_frame, bg=t["panel"],
                          highlightthickness=1, highlightbackground=t["border"])
        bottom.pack(side="bottom", fill="x")
        self.prev_btn = ttk.Button(bottom, text="← 上一题", style="Nav.TButton",
                                   command=self.prev_q)
        self.prev_btn.pack(side="left", padx=(16, 6), pady=8)
        self.submit_btn = ttk.Button(bottom, text="提交答案", style="Accent.TButton",
                                     command=self.submit_answer)
        self.submit_btn.pack(side="left", padx=6, pady=8)
        self.ai_btn = ttk.Button(bottom, text="AI 解答", style="Ghost.TButton",
                                 command=lambda: self._safe_call(self.ask_ai))
        self.ai_btn.pack(side="left", padx=6, pady=8)
        self.next_btn = ttk.Button(bottom, text="下一题 →", style="Nav.TButton",
                                   command=self.next_q)
        self.next_btn.pack(side="left", padx=6, pady=8)
        self.prog = ttk.Progressbar(bottom, length=160, mode="determinate")
        self.prog.pack(side="right", padx=10, pady=14)
        self.pos_lab = tk.Label(bottom, text="", bg=t["panel"], fg=t["sub"], font=(f, 9))
        self.pos_lab.pack(side="right", padx=(10, 0))

        # 右侧答题卡：单 Canvas 自绘。1000 题时若用 Label 每格一个控件，
        # 控件数上千且每次切题全拆重建，卡顿明显；自绘后控件数恒为 1。
        # 定宽：固定 10 列，不随窗口拉伸。minsize 保证窗口缩到最小时
        # 也不会把第 10 列挤掉（列配置须在 grid 之前生效）
        body.columnconfigure(1, weight=0, minsize=SHEET_MIN_W)
        body.rowconfigure(0, weight=1)
        rb = ttk.LabelFrame(body, text="答题卡", padding=8)
        rb.grid(row=0, column=1, sticky="ns", padx=(8, 16), pady=12)
        rb.grid_propagate(False)
        # 栏宽 = 内容宽 + 滚动条与 padding 余量，画布定宽后格子不会被拉伸或裁切
        rb.configure(width=self._sheet_width() + 28)
        self.sheet_canvas = tk.Canvas(rb, bg=t["panel"], highlightthickness=0,
                                      height=SHEET_MIN_H)
        sheet_vs = ttk.Scrollbar(rb, orient="vertical",
                                 command=self.sheet_canvas.yview)
        self.sheet_canvas.configure(yscrollcommand=sheet_vs.set)
        sheet_vs.pack(side="right", fill="y")
        self.sheet_canvas.pack(side="left", fill="y", expand=False)
        # 画布显式定宽：确保 10 格既不被拉伸、也不会挤掉第 10 列
        self.sheet_canvas.configure(width=self._sheet_width())
        # 整块只绑一次点击：按坐标反查命中的题号，不给每格单独绑事件
        self.sheet_canvas.bind("<Button-1>", self._on_sheet_click)
        self.sheet_canvas.bind("<Configure>", self._on_sheet_resize)
        self._sheet_cells = []          # [(x0,y0,x1,y1,order_index,real)]
        self._sheet_heads = []          # [(x, 基线y, 题型, 标题)]
        self._sheet_hover = None
        # 图例：题型色在前，判分色在后，两行排布，窄栏也不会挤成一团
        self._sheet_legend(t, f, rb)

        self.render_question()
        # 页面控件已建好，补挂按键绑定（新建控件需要逐个挂上）

    def _sheet_legend(self, t, f, parent):
        """答题卡图例：竖向排在答题卡右下角，单独占一列，不覆盖任何题号格子。
        只保留判分色（正确/错误/已答/未答）。题型由分组标题文字区分，
        不再单独列色块——那三个色只用于分组标题前的小方块。"""
        lg = tk.Frame(parent, bg=t["panel"])
        lg.pack(side="bottom", anchor="e", fill=None, pady=(6, 2), padx=(0, 2))

        def swatch(host, text, color):
            box = tk.Frame(host, bg=t["panel"])
            box.pack(side="top", pady=1)
            tk.Label(box, text="  ", bg=color, width=2,
                     highlightthickness=1, highlightbackground=t["border"])\
                .pack(side="left")
            tk.Label(box, text=text, bg=t["panel"], fg=t["sub"],
                     font=(f, 8), width=3, anchor="w").pack(side="left", padx=(2, 0))

        for txt, key in (("正确", "right"), ("错误", "wrong"),
                         ("已答", "answered"), ("未答", "blank")):
            swatch(lg, txt, t.get(key, t["blank"]))

    # ------------------------------------------------------------ 渲染题目
    def cur_q(self):
        if not self.qs:
            return None
        real = self.order[self.idx]
        return self.qs[real]

    def cur_key(self):
        return self.order[self.idx]

    def render_question(self, scroll_sheet=False):
        if not self._ensure_quiz_attrs():
            return
        q = self.cur_q()
        if q is None:
            return
        t, f = self.theme(), self.font_family()
        fs = self.conf["font_size"]
        key = self.cur_key()
        st = self.answers.get(key, {"pick": [], "submitted": False, "ok": None})
        qfp = _rich_font_path()      # 题目字体（设了就走 Pillow 自绘）

        self.head_lab.configure(text="%s  |  %s  |  题号 #%d" % (
            self.cur_bank.name if self.cur_bank else "",
            KIND_LABEL.get(kind_of(q), "单选题"), key + 1))

        stem_txt = q.stem or "（题干见下方）"
        qfp = _rich_font_path()
        if qfp:
            # 题目字体经 Pillow 渲染，绕开 Tk 的字体限制
            if self.stem_rich is not None:
                self.stem_rich.destroy()
                self.stem_rich = None
            self.stem_lab.pack_forget()
            self.stem_rich, _ = make_rich_label(
                self.stem_host, stem_txt, t["card"], t["fg"],
                _px(fs + 2), 760, bold=True, font_path=qfp)
        else:
            if self.stem_rich is not None:
                self.stem_rich.destroy()
                self.stem_rich = None
            self.stem_lab.pack(fill="x", pady=(0, 4), anchor="w")
            self.stem_lab.configure(text=stem_txt,
                                    font=(f, fs + 2, "bold"), wraplength=760)

        # 选项：主观题不建/不显示任何选项区；选择题填入固定的 5 个选项区，整区可点
        items = [] if q.is_subjective else list(q.options or [])
        if not items:
            for zone in self.opt_zones:
                for c in zone["inner"].winfo_children():
                    c.destroy()
                zone["rich"] = None
                zone["lab"] = None
                zone["ch"] = None
                zone.pop("locked", None)
                zone["root"].pack_forget()
            self.opt_frame.pack_forget()
        else:
            self.opt_frame.pack(fill="x", padx=20, pady=(0, 8))
        clickable = (not q.is_subjective) and (not st.get("submitted"))
        for i, zone in enumerate(self.opt_zones):
            z, inner = zone["root"], zone["inner"]
            # 清空上一题留下的内容
            for c in inner.winfo_children():
                c.destroy()
            zone["rich"] = None
            zone["lab"] = None
            zone["ch"] = None
            z.pack(fill="x", expand=True, pady=3)   # 默认显示，不用到的区稍后隐藏
            z.configure(bg=t["card"])
            inner.configure(bg=t["card"])
            if i >= len(items):
                z.pack_forget()
                continue

            ch, val = items[i]
            zone["ch"] = ch
            label = "%s．%s" % (ch, val)
            picked = ch in st["pick"]
            show_bg = t["right"] if (st.get("submitted") and picked
                                     and not q.is_subjective) else t["card"]
            fg = t["accent"] if picked else t["fg"]
            z.configure(bg=show_bg)
            inner.configure(bg=show_bg)

            def cb(_e=None, c=ch, zone_ref=zone):
                # 注意：不能在这里引用循环变量 i，闭包延迟求值会拿到循环终值
                if zone_ref.get("locked") or self.lock_answer:
                    return "break"
                if kind_of(q) == "S":
                    self.on_single_pick(c)
                else:
                    self.on_pick(c)
                return "break"

            if qfp:
                # 题目字体：Pillow 自绘图片，绑在区内画布上
                box, _rd = make_rich_label(
                    inner, label, show_bg, fg, _px(fs), 700, bold=picked,
                    font_path=qfp, cursor="hand2" if clickable else "")
                zone["rich"] = box
            else:
                lb = tk.Label(inner, text=label, bg=show_bg, fg=fg,
                              font=(f, fs, "bold" if picked else "normal"),
                              anchor="w", justify="left", wraplength=700,
                              cursor="hand2" if clickable else "")
                lb.pack(fill="x", expand=True)
                zone["lab"] = lb

            # 点击绑定统一挂在区容器及其所有子控件上，一条路径，不重复绑
            if clickable:
                self._bind_click_tree(z, cb)
                self._bind_click_tree(inner, cb)
                try:
                    z.configure(cursor="hand2")
                except Exception:
                    pass

        # 选项区内容刚填进去时宽度还没算出来，图片文字会按最小宽度换行；
        # 等布局跑完按真实宽度重排一次。
        def _reflow():
            for zone in self.opt_zones:
                rd = getattr(zone.get("rich"), "redraw", None) if zone.get("rich") else None
                if rd:
                    try:
                        rd()
                    except Exception:
                        pass
        self.after_idle(_reflow)

        # 答案区
        for c in self.ans_frame.winfo_children():
            c.destroy()
        if q.is_subjective:
            if st.get("submitted"):
                # 主观题：提交后才展开答案
                self.show_answer_panel(q, st)
            else:
                tk.Label(self.ans_frame,
                         text="提示：主观题请先自行作答，点击「提交答案」后显示参考答案",
                         bg=t["card"], fg=t["sub"],
                         font=self.cn_font_spec(9)).pack(anchor="w")
        elif st["submitted"]:
            self.show_answer_panel(q, st)
        else:
            tk.Label(self.ans_frame, text="提示：选择后点击「提交答案」，或按 Enter 查看判分结果",
                     bg=t["card"], fg=t["sub"], font=(f, 9)).pack(anchor="w")

        # AI 解答区：随题目切换重建（结果缓存在 st["ai"]，返回的题仍在）
        self.render_ai_panel(st)

        # 底部状态
        total = len(self.qs)
        self.pos_lab.configure(text="第 %d / %d 题" % (self.idx + 1, total))
        self.prog.configure(maximum=total, value=self.idx + 1)
        self.prev_btn.configure(state="normal" if self.idx > 0 else "disabled")
        last = self.idx >= total - 1
        self.next_btn.configure(text="完成" if last else "下一题 →")
        self.submit_btn.configure(state=("disabled" if st.get("submitted") else "normal"))
        self.quiz_canvas.yview_moveto(0)
        self.render_sheet()

    def show_answer_panel(self, q, st):
        t, f = self.theme(), self.font_family()
        fs = self.conf["font_size"]
        box = tk.Frame(self.ans_frame, bg=t["panel"],
                       highlightthickness=1, highlightbackground=t["border"])
        box.pack(fill="x", pady=8)
        head = tk.Frame(box, bg=t["panel"])
        head.pack(fill="x", padx=10, pady=(8, 2))
        if q.is_subjective:
            ans_txt = (q.answer or "").strip()
            if ans_txt in NO_ANSWER_WORDS:
                verdict = "主观题 · 暂无参考答案"
                ans_txt = ""
            else:
                verdict = "主观题 · 参考答案"
            color = t["accent"]
        elif st["ok"]:
            verdict = "回答正确 ✓"
            color = "#2E7D46" if self.conf["theme"] != "dark" else "#7FD6A0"
        else:
            verdict = "回答错误 ✗"
            color = "#C0392B" if self.conf["theme"] != "dark" else "#F19C9C"
        tk.Label(head, text=verdict, bg=t["panel"], fg=color,
                 font=(f, 11, "bold"), anchor="w").pack(side="left")
        if not q.is_subjective:
            tk.Label(head, text="  正确答案：%s" % (q.answer or "—"), bg=t["panel"],
                     fg=t["fg"], font=(f, 10, "bold"), anchor="w").pack(side="left")
            if st.get("pick"):
                tk.Label(head, text="  你的答案：%s" % "".join(st["pick"]), bg=t["panel"],
                         fg=t["fg"], font=(f, 10), anchor="w").pack(side="left")
        else:
            # 主观题答案单独成块：保留换行与分点序号，完整显示
            if ans_txt:
                fp = _rich_font_path()
                holder = tk.Frame(box, bg=t["panel"])
                holder.pack(fill="x", padx=12, pady=(2, 10))
                if fp:
                    make_rich_label(holder, ans_txt, t["panel"], t["fg"],
                                    _px(fs), 740, bold=False, font_path=fp,
                                    line_gap=1.5)
                else:
                    tk.Label(holder, text=ans_txt, bg=t["panel"], fg=t["fg"],
                             font=self.cn_font_spec(fs), wraplength=740,
                             justify="left", anchor="nw").pack(fill="x")
            else:
                tk.Label(box, text="（本题未提供参考答案）", bg=t["panel"], fg=t["sub"],
                         font=(f, fs)).pack(anchor="w", padx=12, pady=(2, 10))

    # ------------------------------------------------------------ AI 解答
    def render_ai_panel(self, st):
        """按当前题目的 AI 状态重建解答区：无内容时整块隐藏，不占空间"""
        if not self._ensure_ai_frame():
            return
        for c in self.ai_frame.winfo_children():
            c.destroy()
        self.ai_frame.pack_forget()
        txt = st.get("ai") or ""
        t = self.theme()
        if self.ai_loading:
            self.ai_frame.pack(fill="x", padx=20, pady=(0, 16))
            tk.Label(self.ai_frame, text="AI 正在解答中…请稍候",
                     bg=t["card"], fg=t["sub"],
                     font=self.cn_font_spec(10)).pack(anchor="w")
            return
        if not txt:
            self._ai_btn_text("AI 解答")
            return
        self.ai_frame.pack(fill="x", padx=20, pady=(0, 16))
        fs = self.conf["font_size"]
        box = tk.Frame(self.ai_frame, bg=t["panel"],
                       highlightthickness=1, highlightbackground=t["border"])
        box.pack(fill="x")
        head = tk.Frame(box, bg=t["panel"])
        head.pack(fill="x", padx=10, pady=(8, 2))
        tk.Label(head, text="AI 解答", bg=t["panel"], fg=t["accent"],
                 font=(self.font_family(), 11, "bold"),
                 anchor="w").pack(side="left")
        ttk.Button(head, text="重新解答", style="Ghost.TButton",
                   command=lambda: self._safe_call(lambda: self.ask_ai(force=True))).pack(side="right", padx=2)
        ttk.Button(head, text="复制", style="Ghost.TButton",
                   command=self.copy_ai_text).pack(side="right", padx=2)
        holder = tk.Frame(box, bg=t["panel"])
        holder.pack(fill="x", padx=12, pady=(2, 10))
        fp = _rich_font_path()
        if fp:
            make_rich_label(holder, txt, t["panel"], t["fg"],
                            _px(fs), 740, bold=False, font_path=fp,
                            line_gap=1.5)
        else:
            tk.Label(holder, text=txt, bg=t["panel"], fg=t["fg"],
                     font=self.cn_font_spec(fs), wraplength=740,
                     justify="left", anchor="nw").pack(fill="x")
        self._ai_btn_text("AI 解答（已生成）")

    def _ensure_ai_frame(self):
        """AI 解答区在答题页构建时创建。若答题页尚未构建完成（例如启动后首次
        刷新、从设置页返回后重建），先补建，避免 AttributeError 让点击静默失效。"""
        if hasattr(self, "ai_frame") and self.ai_frame.winfo_exists():
            return True
        try:
            t = self.theme()
            self.ai_frame = tk.Frame(self.card, bg=t["card"])
            self.ai_loading = False
        except Exception:
            return False
        return True

    def _safe_call(self, fn):
        """所有 AI 相关按钮回调的统一入口：任何异常都弹窗，绝不静默失败"""
        try:
            return fn()
        except Exception as e:
            try:
                self.ai_loading = False
            except Exception:
                pass
            self._ai_report("操作失败：%s" % e)
            return None

    def _ai_btn_text(self, txt):
        try:
            self.ai_btn.configure(text=txt)
        except Exception:
            pass

    def copy_ai_text(self):
        q = self.cur_q()
        if q is None:
            return
        txt = self.answers.get(self.cur_key(), {}).get("ai") or ""
        if not txt:
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(txt)
            self.status_var.set("AI 解答已复制到剪贴板")
        except Exception:
            pass

    def _ai_report(self, msg):
        """AI 出错统一出口：弹窗 + 状态栏，绝不再静默失败"""
        try:
            self._ai_btn_text("AI 解答")
        except Exception:
            pass
        try:
            messagebox.showwarning("AI 解答失败", str(msg)[:800])
        except Exception:
            pass
        try:
            self.status_var.set("AI 解答失败")
        except Exception:
            pass

    def ask_ai(self, force=False):
        """向 AI 提问本题；同一题只问一次，force=True 时重新问"""
        if getattr(self, "ai_loading", False):
            return
        q = self.cur_q()
        if q is None:
            return
        key = self.cur_key()
        st = self.answers.setdefault(key, {"pick": [], "submitted": False, "ok": None})
        if st.get("ai") and not force:
            self.render_ai_panel(st)
            return
        if not (self.conf.get("ai_api_key") or "").strip():
            messagebox.showinfo(
                "提示",
                "还没配置 AI 服务。\n\n请到「设置 → AI 解答」填写 API Key、"
                "Base URL 与模型名称后再试。")
            self.show_settings(keep=True)
            return
        self.ai_loading = True
        if not self._ensure_ai_frame():
            self.ai_loading = False
            self._ai_report("答题页尚未就绪，请进入刷题页后再试。")
            return
        self.render_ai_panel(st)
        self._ai_btn_text("解答中…")

        def on_done(text):
            def run():
                try:
                    self.ai_loading = False
                    st["ai"] = text
                    if self.page == "quiz" and self.cur_key() == key:
                        self.render_question()
                    else:
                        self.render_ai_panel(st)
                    # AI 解答同样视为「已答」：答题卡该格变绿（主观题不判分）
                    if kind_of(q) == "X":
                        self.mark_answered(key)
                    else:
                        self.persist_answers()   # AI 文本也要留住
                    self.status_var.set("AI 解答已生成")
                except Exception as e:
                    self._ai_report("展示 AI 解答时出错：%s" % e)
            self.after(0, run)

        def on_error(msg):
            def run():
                try:
                    self.ai_loading = False
                    self.render_ai_panel(st)
                except Exception:
                    pass
                self._ai_report(msg)
            self.after(0, run)

        request_ai(dict(self.conf), q, on_done, on_error)

    def _bind_click_tree(self, widget, cb):
        """把点击回调绑到 widget 及其全部子孙控件上。
        自绘区是 Canvas+Frame+Label 的嵌套结构，只绑外层会被内层控件吃掉事件，
        必须逐层绑定，任何位置点到都能作答。"""
        try:
            widget.bind("<Button-1>", cb)
        except Exception:
            return
        for child in widget.winfo_children():
            self._bind_click_tree(child, cb)

    def on_pick(self, ch):
        q = self.cur_q()
        if q is None or q.is_subjective:
            return
        key = self.cur_key()
        st = self.answers.setdefault(key, {"pick": [], "submitted": False, "ok": None})
        if st["submitted"]:
            return
        # 以当前作答态为准计算新集合（不再依赖控件勾选状态，避免两者不同步）
        picked = list(st["pick"])
        if q.is_multi:
            st["pick"] = sorted(set(picked) ^ {ch})   # 再点一次取消
        else:
            st["pick"] = [ch] if ch not in picked else []
        self.render_sheet()
        self.render_question()      # 自绘选项需重画才能反映勾选态
        if st.get("submitted"):
            self.lock_answer = True

    def on_single_pick(self, ch):
        """单选题：点击选项即作答并判分，避免多选控件导致漏选"""
        q = self.cur_q()
        if q is None or kind_of(q) != "S":
            return
        key = self.cur_key()
        key = self._answer_key(key)
        st = self.answers.setdefault(key, {"pick": [], "submitted": False, "ok": None})
        # 已提交即锁定：单选题一次点击就判分，不允许改选，否则会把同一题重复计入统计
        if st.get("submitted"):
            return
        st["pick"] = [ch]
        st["submitted"] = True
        st["ok"] = (set(re.sub(r"[^A-H]", "", (q.answer or "").upper())) == set(st["pick"]))
        self._roll_stats_date()
        self.stats["total"] += 1
        if st["ok"]:
            self.stats["right"] += 1
        else:
            self.stats["wrong"] += 1
        save_json(STAT_FILE, self.stats)
        self.status_var.set(self._status_text())
        self.persist_answers()      # 对错状态落盘
        self.render_question()      # 重画选项与答案区

    def submit_answer(self):
        q = self.cur_q()
        if q is None:
            return
        key = self._answer_key(self.cur_key())
        st = self.answers.setdefault(key, {"pick": [], "submitted": False, "ok": None})
        if st.get("submitted"):
            return
        # 主观题：不判分、不计入统计，只标记已提交用于展开答案
        if q.is_subjective:
            st["submitted"] = True
            st["ok"] = None
            self.render_question()
            self.mark_answered(key)     # 答题卡立即变绿
            return
        if not st["pick"]:
            messagebox.showinfo("提示", "请先选择一个选项再提交。")
            return
        st["submitted"] = True
        correct = set(re.sub(r"[^A-H]", "", (q.answer or "").upper()))
        st["ok"] = (set(st["pick"]) == correct) if correct else False
        self.stats["total"] += 1
        if st["ok"]:
            self.stats["right"] += 1
        else:
            self.stats["wrong"] += 1
        save_json(STAT_FILE, self.stats)
        self.status_var.set(self._status_text())
        self.persist_answers()      # 对错状态落盘
        self.render_question()

    # ------------------------------------------------------------ 答题卡
    def _sheet_cols(self):
        """每行固定 SHEET_COLS（10）题，不再随窗口宽度变化"""
        return SHEET_COLS

    def _sheet_width(self):
        """答题卡内容宽度：左右留白 + 10 列，最后一格右侧仍留 SHEET_PADX，不被裁切"""
        return 2 * SHEET_PADX + self._sheet_cols() * SHEET_COL_W

    def _answer_key(self, real):
        """统一答案状态表的键类型。
        self.answers 由 cur_key() 写入，而 cur_key() 返回 order[idx]（显示序号）。
        Tk 的 int 与 Python int 在不同桥接路径下可能互为异类（1 != "1"），
        这里统一成 int，保证答题卡着色与分组统计取得到同一条记录。"""
        try:
            return int(real)
        except (TypeError, ValueError):
            return real

    def persist_answers(self):
        """落盘当前题库的作答状态。任何异常都吞掉：持久化失败不该影响答题。"""
        try:
            if self.cur_bank is not None:
                save_answers(self.cur_bank.path, self.answers)
        except Exception:
            pass

    def mark_answered(self, key):
        """把一道主观题标记为「已答」：提交答案 / AI 解答后调用。
        主观题不判分，ok 恒为 None，只置 submitted，由答题卡着色成 answered 绿色；
        同时落盘，重启后颜色保留。"""
        key = self._answer_key(key)
        st = self.answers.setdefault(key, {"pick": [], "submitted": False, "ok": None})
        if st.get("submitted") and st.get("ok") is None:
            self.render_sheet()
            return
        st["submitted"] = True
        st["ok"] = None
        self.persist_answers()          # 已答绿色重启后仍在
        self.render_sheet()

    def _sheet_cell_bg(self, real, gk):
        """格子底色：已判分显示对/错，主观题已答显示中性色，未答用 blank"""
        t = self.theme()
        st = self.answers.get(self._answer_key(real))
        if st and st.get("submitted"):
            if gk == "X":
                # 主观题不判分，但提交答案 / AI 解答后按「已答」用绿色标记，
                # 与客观题的 right 区分一档，避免被误读为判对
                return t.get("answered", t["blank"])
            return t["right"] if st.get("ok") else t["wrong"]
        return t["blank"]

    def render_sheet(self, ensure_visible=False):
        """Canvas 自绘答题卡。题量上千时控件数恒为 1，滚动与重绘都是 O(题目数) 的
        纯绘图操作，不再产生上千个 Tk 窗口对象。"""
        if not getattr(self, "sheet_canvas", None) or not self.sheet_canvas.winfo_exists():
            return
        c = self.sheet_canvas
        t, f = self.theme(), self.font_family()
        cols = self._sheet_cols()
        groups = [("S", "单选题"), ("M", "多选题"), ("X", "主观题")]
        cells = []
        heads = []          # [(x, 文字基线y, 题型, 标题文本)]，供 _draw_sheet 重画
        y = 6
        cur_idx = self.idx if self.qs else -1
        for gk, gname in groups:
            items = [(i, r) for i, r in enumerate(self.order)
                     if (kind_of(self.qs[r]) if r < len(self.qs) else "X") == gk]
            if not items:
                continue
            cnt = len(items)
            done = sum(1 for _, r in items
                       if self.answers.get(self._answer_key(r), {}).get("submitted"))
            ok = sum(1 for _, r in items
                     if self.answers.get(self._answer_key(r), {}).get("submitted")
                     and self.answers[self._answer_key(r)].get("ok"))
            bad = done - ok
            if gk == "X":
                head = "%s（%d）  已答%d 未答%d" % (gname, cnt, done, cnt - done)
            else:
                head = "%s（%d）  对%d 错%d 未答%d" % (gname, cnt, ok, bad, cnt - done)
            # 题型色块：S/M/X 分别用 k_s / k_m / k_x，与下方图例对应
            heads.append((6, y + 8, gk, head))
            y += SHEET_HEAD_H
            for k, (i, real) in enumerate(items):
                r, cc = divmod(k, cols)
                x0 = SHEET_PADX + cc * SHEET_COL_W
                y0 = y + r * (SHEET_CELL + SHEET_GAP)
                x1 = x0 + SHEET_CELL
                y1 = y0 + SHEET_CELL
                cells.append((x0, y0, x1, y1, i, real, gk))
            rows = (len(items) + cols - 1) // cols
            y += rows * (SHEET_CELL + SHEET_GAP) + 8

        self._sheet_cells = cells
        self._sheet_heads = heads
        self._draw_sheet(cur_idx)
        c.configure(scrollregion=(0, 0, max(self._sheet_width(), 10), max(y, 10)))
        if ensure_visible:
            self._ensure_sheet_visible(cur_idx)


    def _draw_sheet(self, cur_idx):
        """只画格子本体；当前题高亮单独一层，切题时成本低"""
        c = self.sheet_canvas
        t, f = self.theme(), self.font_family()
        c.delete("all")
        # delete("all") 会连分组标题一起清掉，这里按记录的位置重画色块+文字
        for x, ytxt, gk, head in self._sheet_heads:
            sw = 9
            c.create_rectangle(x, ytxt - 5, x + sw, ytxt - 5 + sw,
                               fill=t.get("k_" + gk.lower(), t["blank"]),
                               outline=t["border"], width=1, tags="head")
            c.create_text(x + sw + 5, ytxt, text=head, fill=t["fg"],
                          font=(f, 9, "bold"), anchor="w", tags="head")
        for x0, y0, x1, y1, i, real, gk in self._sheet_cells:
            bg = self._sheet_cell_bg(real, gk)
            c.create_rectangle(x0, y0, x1, y1, fill=bg,
                               outline=t["border"], width=1, tags="cell")
            c.create_text((x0 + x1) / 2.0, (y0 + y1) / 2.0, text=str(real + 1),
                          fill=t["fg"], font=(f, 9), tags="cell")
        # 当前题：强调描边画在最上层，避免被相邻格子盖住
        for x0, y0, x1, y1, i, real, gk in self._sheet_cells:
            if i == cur_idx:
                c.create_rectangle(x0 - 1, y0 - 1, x1 + 1, y1 + 1,
                                   outline=t["accent"], width=2, tags="cur")
                break

    def _sheet_row_of(self, idx):
        for x0, y0, x1, y1, i, real, gk in self._sheet_cells:
            if i == idx:
                return y0, y1
        return None

    def _ensure_sheet_visible(self, idx):
        """当前题不在视野内时滚动到可见区域，千题题库跳题才不会「跳了看不见」"""
        c = self.sheet_canvas
        pos = self._sheet_row_of(idx)
        if pos is None:
            return
        y0, y1 = pos
        try:
            h = c.winfo_height() or 0
        except Exception:
            h = 0
        if h <= 1:
            return
        top = float(c.canvasy(0))
        if y0 < top + 4:
            # 滚到目标格上方留 8px 余量
            c.yview_moveto(max(0.0, y0 - 8) / self._sheet_total_h())
        elif y1 > top + h - 4:
            need = (y1 + 8 - (top + h))
            c.yview_scroll(int(need), "units")

    def _sheet_total_h(self):
        try:
            return max(float(self.sheet_canvas.cget("scrollregion").split()[3]), 1.0)
        except Exception:
            return 1.0

    def _on_sheet_resize(self, e=None):
        """宽度变化要重排列数并整体重画（切题时不必走这里）"""
        if not getattr(self, "sheet_canvas", None) or not self.sheet_canvas.winfo_exists():
            return
        new_cols = self._sheet_cols()        # 固定列数，正常不会再触发重排
        if new_cols == getattr(self, "_sheet_cols_now", None):
            return
        self._sheet_cols_now = new_cols
        self.render_sheet(ensure_visible=True)

    def _on_sheet_click(self, e):
        x, y = e.x, e.y
        for x0, y0, x1, y1, i, real, gk in self._sheet_cells:
            if x0 <= x <= x1 and y0 <= y <= y1:
                self.goto(i)
                return "break"
        return

    def sheet_scroll(self, delta, units):
        """滚轮入口：Δ<0 向下。按整行滚动，半格看着发虚"""
        c = getattr(self, "sheet_canvas", None)
        if not c or not c.winfo_exists():
            return
        c.yview_scroll(delta, "units")

    def goto(self, i):
        if 0 <= i < len(self.qs):
            self.idx = i
            self.render_question(scroll_sheet=True)

    # ------------------------------------------------------------ 导航与快捷键
    def next_q(self):
        q = self.cur_q()
        # 主观题未查看过答案时，先展开答案
        if q and q.is_subjective:
            key = self.cur_key()
            st = self.answers.get(key)
            if not st or not st.get("submitted"):
                self.answers[key] = {"pick": [], "submitted": True, "ok": None}
                self.stats["total"] += 1
                self.persist_answers()
                self.render_question()
                return
        if self.idx < len(self.qs) - 1:
            self.idx += 1
            self.render_question()
        else:
            self.show_summary()

    def prev_q(self):
        if self.idx > 0:
            self.idx -= 1
            self.render_question()

    def show_summary(self):
        done = [v for v in self.answers.values() if v.get("submitted")]
        right = sum(1 for v in done if v.get("ok"))
        total = len(self.qs)
        unanswered = total - len(done)
        rate = (right / len(done) * 100) if done else 0.0
        messagebox.showinfo(
            "练习完成",
            "题库：%s\n模式：%s\n\n总题数：%d\n已作答：%d\n答对：%d\n正确率：%.1f%%\n未作答：%d\n\n今日累计刷题：%d 题"
            % (self.cur_bank.name, "顺序练习" if self.mode == "order" else "随机练习",
               total, len(done), right, rate, unanswered, self.stats.get("total", 0)))
        self.show_home()

    def _on_left(self):
        if self.page == "quiz":
            self.prev_q()

    def _on_right(self):
        if self.page == "quiz":
            self.next_q()

    def _on_enter(self):
        if self.page != "quiz":
            return
        q = self.cur_q()
        if q and not q.is_subjective:
            st = self.answers.get(self.cur_key())
            if st and st.get("submitted"):
                self.next_q()
            else:
                self.submit_answer()
        else:
            self.next_q()

    # ------------------------------------------------------------ 滚轮滚动
    @staticmethod
    def _wheel_step(e):
        """把不同平台的滚轮事件换算成滚动格数（正向=向下）"""
        d = getattr(e, "delta", 0)
        if d in (1, -1):                     # Linux Button-4/5 的 Tk 8.6 取值
            return -d
        elif d:                              # Windows 通常是 ±120 的整数倍
            return -(1 if d > 0 else -1) * max(1, abs(d) // 120)
        else:                                # delta 为 0 时按事件类型兜底
            return 1 if e.type == "5" else -1

    def _install_wheel(self):
        """答题页鼠标滚轮：全局捕获 + 层级过滤，保证在自建图片标签上也能滚。"""
        try:
            self.quiz_canvas.bindtags(("QuizWheel",) + self.quiz_canvas.bindtags())
        except Exception:
            pass
        self.bind_all("<MouseWheel>", self._on_wheel, add="+")
        self.bind_all("<Button-4>", self._on_wheel, add="+")
        self.bind_all("<Button-5>", self._on_wheel, add="+")

    def _uninstall_wheel(self):
        """离开答题页时解绑，避免设置页等地方的滚轮误触发。"""
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            try:
                self.unbind_all(seq)
            except Exception:
                pass

    def _on_wheel(self, e):
        """只在事件发生在答题页内部时滚动，其它页面原样放行。"""
        try:
            # 答题页滚画布，设置页滚本页容器(其可滚动区域由全局 Wheel 绑定接管)
            if self.page == "quiz":
                c = self.quiz_canvas
            elif self.page == "set":
                c = getattr(self, "set_scroll_target", None)
            else:
                return
            if c is None or not c.winfo_exists():
                return
            # 设置页：滚动范围会随布局变化，每次滚动前刷新一次，
            # 否则刚打开页面时 bbox 为空、滚不动。
            if self.page == "set":
                try:
                    c.configure(scrollregion=c.bbox("all"))
                except Exception:
                    pass
                c.yview_scroll(App._wheel_step(e) * 3, "units")
                return
            # 事件必须落在当前页子树内；同时记录是否发生在答题卡内部
            w = e.widget
            inside = False
            over_sheet = False
            sheet = getattr(self, "sheet_canvas", None)
            while w is not None:
                if w is c:
                    inside = True
                    break
                if sheet is not None and w is sheet:
                    over_sheet = True
                try:
                    w = w.master
                except Exception:
                    break
            if over_sheet:
                self.sheet_scroll(-App._wheel_step(e), 3)
                return
            if not inside:
                return
            c.yview_scroll(App._wheel_step(e), "units")
        except Exception:
            pass

    # ------------------------------------------------------------ 设置项
    def set_font_size(self, delta):
        v = max(10, min(24, self.conf["font_size"] + delta))
        self.conf["font_size"] = v
        self.size_lab.configure(text=str(v))
        save_json(CONF_FILE, self.conf)
        if self.page == "quiz":
            self.render_question()
            self.render_sheet(ensure_visible=True)

    def set_theme_by_name(self, name):
        for k, v in THEMES.items():
            if v["name"] == name:
                self.conf["theme"] = k
                break
        save_json(CONF_FILE, self.conf)
        self._build_style()
        self._sync_chrome_colors()
        self._repaint_all()


if __name__ == "__main__":
    app = App()
    app.mainloop()
