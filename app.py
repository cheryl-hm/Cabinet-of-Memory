# -*- coding: utf-8 -*-
"""
The Cabinet of Memory · 档案信息识别与结构化提取
v3.0 · 视觉对齐《Renaissance × Rococo》设计稿（代码适应设计）

相对原版的关键改动（每一条都对应一个真实的失败原因）：
1. 不再用 `try: from unstructured... except ImportError: st.error(...)` 后继续调用未定义名字；
   改用 python-docx 解析 .docx（纯 Python，无系统依赖），.doc 走 LibreOffice/antiword/catdoc 兜底。
2. 模型名可配置，默认 kimi-k3.1-pro（kimi-k2.6 已对 11 月后新注册账号停用，会直接 404）。
3. 调用参数降级链：temperature + response_format -> response_format -> temperature -> 裸调用。
4. JSON 解析健壮化：去 ``` 围栏、截取首个 { 到末个 }、去尾逗号，失败时二次纠正重试。
5. 解析失败不再被 `continue` 静默吞掉：逐文件记录状态与原因，页面可见。
6. 结果存 session_state，点"导出"触发 rerun 后表格与文件不会消失。
7. 页脚移出 tab2，不再只在第二个标签页可见。
"""

from __future__ import annotations

import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import tempfile
import time
import traceback
import struct
import hashlib
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

# ==========================================
# 0. 依赖探测（失败时留下原因，而不是让后面的调用 NameError）
# ==========================================
try:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    DOCX_ERR: Optional[str] = None
except Exception as _e:  # noqa: BLE001
    Document = None
    Table = None
    Paragraph = None
    DOCX_ERR = f"{type(_e).__name__}: {_e}"

try:
    from openai import OpenAI
    OPENAI_ERR: Optional[str] = None
except Exception as _e:  # noqa: BLE001
    OpenAI = None
    OPENAI_ERR = f"{type(_e).__name__}: {_e}"

try:
    import olefile  # 纯 Python，用来读 .doc 的 OLE 复合文档
    OLE_ERR: Optional[str] = None
except Exception as _e:  # noqa: BLE001
    olefile = None
    OLE_ERR = f"{type(_e).__name__}: {_e}"

# ==========================================
# 1. 页面配置 & 极致复古 CSS
# ==========================================
st.set_page_config(page_title="The Cabinet of Memory", page_icon="🕰️", layout="wide")

custom_css = """
<style>
    /* ============ RENAISSANCE × ROCOCO — The Cabinet of Memory & Form ============
       与设计稿 cabinet-of-memory.html 一比一对应的样式体系 */
    @import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,500;1,600&family=Noto+Serif+SC:wght@400;500;600;700&display=swap');
    :root {
        --paper: #f1ece1; --paper-2: #eae3d4;
        --ink: #2b251f; --ink-soft: #4a4238; --muted: #8a8173;
        --wine: #8a2a3a; --wine-deep: #6e1f2d;
        --moss: #56675a; --moss-deep: #44544a; --gold: #b3a284;
        --serif-latin: 'Cormorant Garamond', 'Times New Roman', Georgia, serif;
        --serif-cn: 'Noto Serif SC', 'Songti SC', 'SimSun', serif;
    }
    /* ---------- base：纸底 + 噪点颗粒（设计稿 body::before） ---------- */
    .stApp { background: var(--paper); color: var(--ink); font-family: var(--serif-cn); }
    .stApp::before {
        content: ""; position: fixed; inset: 0; pointer-events: none; z-index: 9999; opacity: .05;
        background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='180' height='180'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.9' numOctaves='2'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)'/%3E%3C/svg%3E");
    }
    #MainMenu, footer, header[data-testid="stAppHeader"], [data-testid="stToolbar"] { visibility: hidden; display: none !important; }
    .block-container { max-width: 1200px !important; padding: 0 48px 4rem !important; }
    /* ---------- masthead（设计稿 1:1） ---------- */
    .cm-masthead {
        position: relative; z-index: 2;
        background: linear-gradient(180deg,#f5f0e7 0%,#e7decb 100%);
        padding: 52px 56px 92px;
        clip-path: polygon(0 0,100% 0,100% 86%,96% 90%,92% 87%,87% 91%,81% 88%,75% 92%,68% 89%,61% 93%,54% 90%,47% 94%,40% 91%,33% 95%,26% 92%,19% 96%,12% 93%,5% 97%,0 94%,0 100%);
    }
    .cm-kicker { font-family: var(--serif-latin); font-size: 15px; letter-spacing: .42em; text-transform: uppercase; color: var(--ink-soft); margin-bottom: 22px; }
    .cm-h1 { font-family: var(--serif-latin); font-weight: 600; font-size: clamp(48px,6.6vw,92px); line-height: 1; letter-spacing: .01em; text-transform: uppercase; color: var(--ink); margin: 0 0 26px; }
    .cm-subtitle { font-size: clamp(20px,2.4vw,30px); font-weight: 500; color: var(--ink); position: relative; display: inline-block; padding-bottom: 20px; margin: 0; }
    .cm-subtitle::after { content: ""; position: absolute; left: 0; bottom: 0; width: 150px; height: 7px; border-radius: 45% 55% 50% 50%/60% 40% 60% 40%; background: var(--wine); transform: rotate(-1deg); }
    .cm-exp { margin-top: 34px; font-family: var(--serif-latin); }
    .cm-exp .line1 { font-size: 17px; letter-spacing: .28em; text-transform: uppercase; color: var(--ink-soft); }
    .cm-exp .line2 { font-size: 14px; letter-spacing: .18em; color: var(--muted); margin-top: 8px; font-style: italic; }
    .cm-green-corner { position: absolute; top: 0; right: 0; width: 190px; height: 150px; background: var(--moss-deep); clip-path: polygon(20% 0,100% 0,100% 100%,8% 72%); overflow: hidden; }
    .cm-green-corner svg { position: absolute; right: 10px; bottom: -26px; width: 240px; height: 220px; opacity: .95; }
    /* ---------- hero collage（撕纸边缘 + 覆盖层 + 大字标题） ---------- */
    .cm-hero {
        position: relative; z-index: 1; margin-top: -24px;
        clip-path: polygon(0 7%,5% 5%,11% 8%,18% 5%,26% 8%,34% 5%,42% 8%,50% 5%,58% 8%,67% 5%,76% 8%,85% 5%,93% 8%,100% 5%,100% 94%,93% 96%,86% 93%,78% 97%,70% 94%,62% 98%,54% 95%,46% 99%,38% 96%,30% 100%,22% 97%,14% 101%,6% 98%,0 100%);
    }
    .cm-hero-img {
        height: 560px;
        background-image: url("https://media.doubao.com/space/api/box/stream/download/all_by_mount_point/GJqYbn9pToDpuQxJGLDctp07nyh"), linear-gradient(150deg,#44544a 0%,#5a5248 45%,#6e1f2d 110%);
        background-size: cover, cover; background-position: center;
    }
    .cm-hero-shade { position: absolute; inset: 0; background: linear-gradient(180deg,rgba(30,24,18,.34) 0%,rgba(30,24,18,.12) 34%,rgba(30,24,18,.28) 100%); }
    .cm-hero .top-labels { position: absolute; top: 44px; left: 48px; right: 48px; display: flex; justify-content: space-between; z-index: 3; font-family: var(--serif-latin); font-size: 13px; letter-spacing: .22em; text-transform: uppercase; color: rgba(245,240,230,.85); }
    .cm-hero .top-labels .right span { margin-left: 26px; }
    .cm-hero-title { position: absolute; top: 26%; left: 0; right: 0; text-align: center; color: #f7f2e6; z-index: 3; }
    .cm-hero-title .l1, .cm-hero-title .l2 { font-family: var(--serif-latin); font-style: italic; font-weight: 500; letter-spacing: .04em; line-height: 1.08; text-transform: uppercase; text-shadow: 0 2px 18px rgba(20,14,10,.5); }
    .cm-hero-title .l1 { font-size: clamp(38px,5vw,72px); }
    .cm-hero-title .l2 { font-size: clamp(32px,4.4vw,60px); }
    .cm-hero-desc { position: absolute; left: 48px; bottom: 104px; max-width: 320px; color: #f2ecdd; z-index: 3; font-family: var(--serif-latin); font-size: 16px; line-height: 1.9; font-style: italic; }
    .cm-hero-desc::before { content: ""; display: block; width: 36px; height: 2px; background: var(--wine); margin-bottom: 14px; }
    .cm-scroll-cue { position: absolute; left: 48px; bottom: 60px; display: flex; align-items: center; gap: 14px; z-index: 3; font-family: var(--serif-latin); font-size: 13px; letter-spacing: .26em; text-transform: uppercase; color: #f2ecdd; }
    .cm-scroll-cue .dot { width: 38px; height: 38px; border: 1px solid rgba(245,240,230,.7); border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 16px; }
    .cm-hbtn { position: absolute; z-index: 4; background: #f4eee1; color: var(--ink); border: 1px solid rgba(43,37,31,.55); font-family: var(--serif-latin); font-size: 14px; letter-spacing: .24em; text-transform: uppercase; padding: 13px 26px; display: inline-flex; align-items: center; gap: 14px; text-decoration: none; transition: background .25s; }
    .cm-hbtn:hover { background: #fff; font-weight: 600; color: var(--ink); }
    .cm-hbtn .arr { font-size: 16px; line-height: 1; }
    .cm-hbtn.b1 { left: 50%; bottom: 32%; transform: translateX(-50%); }
    .cm-hbtn.b2 { right: 24%; bottom: 26%; }
    .cm-hbtn.b3 { right: 7%; bottom: 38%; }
    /* ---------- article（设计稿 .article） ---------- */
    .cm-h2 { font-family: var(--serif-cn); font-weight: 600; font-size: clamp(30px,3.6vw,46px); color: var(--ink); letter-spacing: .04em; margin: 0 0 10px; }
    .cm-en-sub { font-family: var(--serif-latin); font-style: italic; font-size: 19px; letter-spacing: .12em; text-transform: uppercase; color: var(--ink-soft); margin-bottom: 14px; }
    .cm-meta { font-family: var(--serif-latin); font-size: 13.5px; letter-spacing: .22em; text-transform: uppercase; color: var(--muted); padding-bottom: 22px; margin-bottom: 28px; border-bottom: 1px solid rgba(74,66,56,.25); }
    .cm-pullquote { margin: 34px 0 26px; padding: 24px 30px 24px 34px; position: relative; font-size: 22px; line-height: 1.9; font-weight: 600; color: var(--ink); }
    .cm-pullquote::before { content: ""; position: absolute; left: 0; top: 8px; bottom: 8px; width: 7px; background: var(--wine); border-radius: 2px; }
    /* ---------- note（设计稿右栏 Note，用于侧边栏） ---------- */
    .cm-note-h { font-family: var(--serif-latin); font-size: 14px; letter-spacing: .3em; text-transform: uppercase; color: var(--ink-soft); margin: 0 0 6px; }
    .cm-note-h::after { content: ""; display: block; width: 30px; height: 1px; background: var(--muted); margin-top: 10px; }
    .cm-note-p { font-family: var(--serif-latin); font-style: italic; font-size: 15px; line-height: 1.9; color: var(--ink-soft); margin: 10px 0 0; }
    .cm-sig { margin-top: 8px; font-family: var(--serif-latin); font-style: italic; font-size: 15px; color: var(--ink-soft); }
    /* ---------- widgets 适配 ---------- */
    [data-testid="stSidebar"] { background: var(--paper-2) !important; border-right: 1px solid rgba(74,66,56,.25) !important; }
    [data-testid="stTextInput"] input { background: transparent !important; border: none !important; border-radius: 0 !important; font-family: var(--serif-latin) !important; font-style: italic; color: var(--ink) !important; box-shadow: none !important; }
    /* 输入框 / 下拉框：去掉圆角白底，改成设计稿的下划线描边 */
    [data-testid="stTextInput"] div[class*="react-aria"] > div,
    [data-testid="stSelectbox"] div[class*="react-aria"] > div,
    [data-testid="stNumberInput"] div[class*="react-aria"] > div {
        background: transparent !important; border: none !important; box-shadow: none !important;
        border-bottom: 1px solid rgba(74,66,56,.4) !important; border-radius: 0 !important;
    }
    [data-testid="stTextInput"] div[class*="react-aria"]:focus-within > div,
    [data-testid="stSelectbox"] div[class*="react-aria"]:focus-within > div { border-bottom: 1.5px solid var(--wine) !important; }
    [data-testid="stSidebar"] .stButton > button { font-size: 12px !important; letter-spacing: .06em !important; padding: 12px 6px !important; line-height: 1.6 !important; }
    [data-testid="stFileUploaderDropzone"] { background: var(--paper-2) !important; border: 1px solid rgba(74,66,56,.4) !important; border-radius: 0 !important; position: relative; overflow: visible !important; min-height: 108px; display: flex; align-items: center; justify-content: center; }
    [data-testid="stFileUploaderDropzone"]::before { content: 'ARCHIVE DEPOSIT'; position: absolute; top: -11px; left: 20px; background: var(--moss-deep); color: #f2ecdd; font-family: var(--serif-latin); font-size: 12px; letter-spacing: .2em; padding: 2px 12px; z-index: 10; }
    [data-testid="stFileUploaderDropzone"] div { font-family: var(--serif-latin) !important; font-style: italic; color: var(--ink-soft) !important; }
    .stButton > button, .stDownloadButton > button { background: #f4eee1 !important; color: var(--ink) !important; border: 1px solid rgba(43,37,31,.55) !important; border-radius: 0 !important; font-family: var(--serif-latin) !important; font-weight: 500 !important; text-transform: uppercase !important; letter-spacing: .24em !important; padding: 14px 28px !important; box-shadow: none !important; transition: background .25s; }
    .stButton > button:hover, .stDownloadButton > button:hover { background: #fff !important; border: 1px solid var(--ink) !important; }
    /* tabs → 设计稿 bottomnav：右对齐、大写字距、选中 1px 墨线 */
    [data-testid="stTabs"] div[role="tablist"] { gap: 42px; justify-content: flex-end; border-bottom: 1px solid rgba(74,66,56,.25); margin: 10px 0 2.6rem; padding: 0; }
    [data-testid="stTab"] { background: transparent !important; padding: 14px 2px 12px !important; }
    [data-testid="stTab"] p { font-family: var(--serif-latin) !important; font-size: 16px !important; font-weight: 500 !important; letter-spacing: .2em !important; text-transform: uppercase; color: var(--ink-soft) !important; }
    [data-testid="stTab"]:hover p { color: var(--wine) !important; }
    [data-testid="stTab"][aria-selected="true"] p { color: var(--ink) !important; font-weight: 600 !important; }
    .react-aria-SelectionIndicator { background: var(--ink) !important; height: 1px !important; bottom: 0 !important; }
    [data-testid="stDataFrame"] { border: 1px solid rgba(74,66,56,.35) !important; border-radius: 0 !important; }
    [data-testid="stMetricValue"] { font-family: var(--serif-latin) !important; color: var(--ink) !important; }
    [data-testid="stMetricLabel"] p { font-family: var(--serif-latin) !important; letter-spacing: .1em; text-transform: uppercase; color: var(--muted) !important; font-size: 13px !important; }
    [data-testid="stMetric"] { border-bottom: 1px solid rgba(74,66,56,.25); padding-bottom: 10px; }
    [data-testid="stCaptionContainer"], [data-testid="stWidgetLabel"] p { color: var(--ink-soft); }
    [data-testid="stCaptionContainer"] { font-family: var(--serif-latin) !important; font-style: italic; }
    .stExpander { border: 1px solid rgba(74,66,56,.3) !important; border-radius: 0 !important; background: transparent !important; }
    .divider { height: 1px; background: rgba(74,66,56,.25); margin: 40px 0; }
    /* ---------- footer（设计稿 rococo flourish 收尾） ---------- */
    .cm-footer { margin-top: 90px; padding: 34px 0 6px; border-top: 1px solid rgba(74,66,56,.25); text-align: center; color: var(--muted); }
    .cm-flourish { width: 190px; opacity: .7; margin: 0 auto 4px; display: block; }
    .cm-footer .end { font-family: var(--serif-latin); font-variant: small-caps; letter-spacing: .3em; font-size: 15px; color: var(--ink-soft); }
    .cm-footer .fine { font-family: var(--serif-latin); font-style: italic; font-size: 13px; margin-top: 14px; opacity: .75; line-height: 2; }
</style>
"""
st.markdown(custom_css, unsafe_allow_html=True)

# ==========================================
# 2. Masthead + Hero（设计稿 1:1 复刻）
# ==========================================
masthead_html = """
<header class="cm-masthead">
    <div class="cm-green-corner" aria-hidden="true">
        <svg viewBox="0 0 220 200" fill="none" stroke="#e8e2d0" stroke-width="1.4">
            <path d="M150 190 C140 150 120 120 86 96 C60 78 40 62 30 34" />
            <path d="M148 178 c-18 -6 -30 -18 -34 -34 M132 156 c-20 -2 -34 -12 -42 -28 M112 132 c-18 0 -32 -8 -42 -22 M92 108 c-16 4 -30 0 -42 -12 M72 86 c-14 8 -28 8 -40 0 M56 62 c-12 10 -24 12 -36 8" />
            <path d="M156 186 c14 -16 18 -34 12 -54 M148 168 c18 -8 26 -24 24 -44" />
        </svg>
    </div>
    <p class="cm-kicker">Renaissance &nbsp;×&nbsp; Rococo</p>
    <h1 class="cm-h1">The Cabinet of Memory</h1>
    <p class="cm-subtitle">档案信息识别与结构化提取</p>
    <div class="cm-exp">
        <div class="line1">Archive / Extraction Experiment 02</div>
        <div class="line2">Structured Intel · Desktop First · Eternal Records</div>
    </div>
</header>

<section class="cm-hero">
    <div class="cm-hero-img"></div>
    <div class="cm-hero-shade"></div>
    <div class="top-labels">
        <div><span>The Cabinet / Print</span>&nbsp;&nbsp;<span>Archive</span></div>
        <div class="right"><span>Index</span><span>Search</span><span>Ledger</span></div>
    </div>
    <div class="cm-hero-title">
        <div class="l1">The Cabinet</div>
        <div class="l2">of Memory &amp; Form</div>
    </div>
    <div class="cm-hero-desc">
        A private archive of documents — parsed, structured and curated over time. For study. For use. For record.
    </div>
    <div class="cm-scroll-cue"><span class="dot">↓</span> Scroll to Explore</div>
    <a class="cm-hbtn b1" href="#cm-essay">Extract <span class="arr">→</span></a>
    <a class="cm-hbtn b2" href="#cm-essay">Library <span class="arr">→</span></a>
    <a class="cm-hbtn b3" href="#cm-essay">About <span class="arr">→</span></a>
</section>
"""
st.markdown(masthead_html, unsafe_allow_html=True)

# ==========================================
# 3. 常量
# ==========================================
BASE_URLS = {
    "中国站 platform.moonshot.cn": "https://api.moonshot.cn/v1",
    "国际站 platform.kimi.ai": "https://api.moonshot.ai/v1",
}
# 2026-11 起可用的模型；kimi-k2.6 / moonshot-v1 系列已对新账号停用
MODELS = ["kimi-k3.1-pro", "kimi-k3.1-pro-highspeed", "kimi-k3"]

FIELDS = ["机构", "年度", "实用情况", "文件标题", "发文字号", "发布日期", "核心要点", "原始文件名"]
TARGET_COLS = ["机构", "年度", "实用情况", "文件标题", "发文字号", "发布日期", "核心要点", "原始文件名"]

SYSTEM_PROMPT = "你是档案机器人，只输出一个合法的 JSON 对象，不输出任何解释文字或 Markdown 代码块。"

USER_PROMPT_TMPL = """请从下面的公文正文中抽取字段，输出一个 JSON 对象（键名必须与要求完全一致）。

字段要求：
- "机构"：发文单位全称（string）
- "年度"：四位年份（string），如 "2024"
- "文件标题"：公文标题（string）
- "发文字号"：如 "京政发〔2024〕5号"（string，没有就填 null）
- "发布日期"：YYYY-MM-DD（string，只能确定年月时补为 YYYY-MM-01；完全无法确定填 null）
- "核心要点"：恰好 3 条字符串组成的数组，每条 ≤ 40 字
- "实用情况"：只能是 "重要" 或 "一般"

正文如下（<<< 与 >>> 之间为正文，不属于需要解析的内容）：
<<<
{text}
>>>
"""


# ==========================================
# 4. 文本提取
# ==========================================
def _iter_block_items(doc):
    """按文档真实顺序遍历段落与表格（否则表格内容会丢）。"""
    from docx.oxml.ns import qn

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def read_docx(source: Any) -> str:
    """source 可以是路径或 file-like。"""
    doc = Document(source)
    parts: List[str] = []
    for item in _iter_block_items(doc):
        if isinstance(item, Paragraph):
            t = item.text.strip()
            if t:
                parts.append(t)
        else:
            for row in item.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                if any(cells):
                    parts.append(" | ".join(cells))
    return "\n".join(parts)


def _find_soffice() -> Optional[str]:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ):
        if os.path.exists(p):
            return p
    return None


FIELD_INSTR_RE = re.compile(r"\x13[^\x13\x14\x15]*\x14")
DOC_CTRL_MAP = {"\r": "\n", "\x07": "\t", "\x0b": "\n", "\x0c": "\n", "\xa0": " ", "\x1e": "-", "\x1f": ""}


def clean_doc_text(s: str) -> str:
    """清掉 Word 二进制文本里的域代码与控制符。"""
    for _ in range(8):  # 域可以嵌套，迭代剥几次
        new = FIELD_INSTR_RE.sub("", s)
        if new == s:
            break
        s = new
    s = s.replace("\x15", "").replace("\x13", "").replace("\x14", "")
    s = "".join(DOC_CTRL_MAP.get(ch, ch) for ch in s)
    s = re.sub(r"[\x00-\x08\x0e-\x1f]", "", s)
    s = re.sub(r"[ \t]+\n", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def read_doc_ole_text(data: bytes) -> str:
    """
    纯 Python 解析 Word 97-2003(.doc) 正文，不依赖 LibreOffice。

    原理：.doc 是 OLE 复合文档，正文并非按顺序存放，而是被切成若干 piece，
    由 Table 流里的 CLX/PlcPcd（分段表）记录每段的 CP 区间与文件偏移。
    按分段表拼接才能拿到正确顺序的中文正文；直接扫字符串会得到乱序或乱码。
    """
    if olefile is None:
        raise RuntimeError(f"olefile 未安装（pip install olefile）：{OLE_ERR}")

    ole = olefile.OleFileIO(io.BytesIO(data))
    wd = ole.openstream("WordDocument").read()
    n_fib = struct.unpack_from("<H", wd, 2)[0]

    # Word 6.0/95（nFib < 193）用的是另一套 FIB，正文是 fcMin..fcMac 的连续文本
    if n_fib < 193:
        fc_min, fc_mac = struct.unpack_from("<ii", wd, 0x18)
        raw = wd[fc_min:fc_mac]
        try:
            return clean_doc_text(raw.decode("gb18030"))
        except UnicodeDecodeError:
            return clean_doc_text(raw.decode("cp1252", "replace"))

    # FIB：0x000A 的 flags bit9 = 用 1Table 还是 0Table
    flags = struct.unpack_from("<H", wd, 0x0A)[0]
    wanted = "1Table" if (flags & 0x0200) else "0Table"
    tbl_name = next(
        (c for c in (wanted, "0Table" if wanted == "1Table" else "1Table") if ole.exists(c)),
        None,
    )
    if tbl_name is None:
        raise RuntimeError("缺少表流（Table stream），可能是 Word 6/95 等过旧格式或文档已损坏")
    table = ole.openstream(tbl_name).read()

    ccp_text = struct.unpack_from("<i", wd, 0x4C)[0]          # 正文字符数
    if ccp_text <= 0:
        return ""  # 只含图片/嵌入对象，或空文档
    fc_clx, lcb_clx = struct.unpack_from("<ii", wd, 0x01A2)    # 分段表位置
    clx = table[fc_clx: fc_clx + lcb_clx]

    # CLX = 若干 Prc(0x01) + 一个 Pcdt(0x02)
    i, plc = 0, b""
    while i < len(clx):
        if clx[i] == 1:
            cb = struct.unpack_from("<H", clx, i + 1)[0]
            i += 3 + cb
        elif clx[i] == 2:
            lcb = struct.unpack_from("<I", clx, i + 1)[0]
            plc = clx[i + 5: i + 5 + lcb]
            break
        else:
            break
    if not plc:
        raise RuntimeError("未找到分段表（可能是 Word 6/95 等过旧格式）")

    n = (len(plc) - 4) // 12
    cps = struct.unpack_from("<%di" % (n + 1), plc, 0)
    pcd_base = 4 * (n + 1)

    chunks: List[str] = []
    for k in range(n):
        cb_chars = cps[k + 1] - cps[k]
        if cb_chars <= 0:
            continue
        raw_fc = struct.unpack_from("<I", plc, pcd_base + k * 8 + 2)[0]
        compressed = (raw_fc >> 30) & 1
        fc = raw_fc & 0x3FFFFFFF
        if compressed:  # 单字节片段（纯 ASCII/西欧），偏移要折半
            fc //= 2
            raw_bytes = wd[fc: fc + cb_chars]
            chunk = None
            # 少数国产编辑器会把中文按 GBK 存成"单字节"片段，先试 gb18030
            if any(b > 127 for b in raw_bytes):
                try:
                    gb = raw_bytes.decode("gb18030")
                    if any("\u4e00" <= ch <= "\u9fff" for ch in gb):
                        chunk = gb
                except UnicodeDecodeError:
                    pass
            if chunk is None:
                chunk = raw_bytes.decode("cp1252", "replace")
            chunks.append(chunk)
        else:           # UTF-16LE 片段（中文正文走这里）
            chunks.append(wd[fc: fc + cb_chars * 2].decode("utf-16-le", "replace"))

    return clean_doc_text("".join(chunks)[:ccp_text])


def _looks_broken(text: str) -> bool:
    if not text or not text.strip():
        return True
    bad = text.count("\ufffd")
    return bad > max(5, len(text) * 0.02)


def read_doc_binary(data: bytes) -> Tuple[str, str]:
    """老式 .doc：内置解析器优先，外部工具兜底。按顺序试，第一个可用的就返回。"""
    errors: List[str] = []
    saw_empty = False

    # 1) 纯 Python，零系统依赖
    try:
        text = read_doc_ole_text(data)
        if text.strip() and not _looks_broken(text):
            return text, "内置 OLE 解析器"
        if not text.strip():
            saw_empty = True
        else:
            errors.append(f"内置解析器：结果含大量乱码（{len(text)} 字符）")
    except Exception as e:  # noqa: BLE001
        errors.append(f"内置解析器：{type(e).__name__}: {e}")

    tmpdir = tempfile.mkdtemp(prefix="cabinet_")
    try:
        # 关键：临时文件名必须是纯 ASCII，中文名会让 soffice 静默失败
        src = os.path.join(tmpdir, "src.doc")
        with open(src, "wb") as f:
            f.write(data)

        # 2) LibreOffice
        soffice = _find_soffice()
        if soffice:
            try:
                subprocess.run(
                    [soffice, "--headless", "--norestore", "--convert-to", "docx", "--outdir", tmpdir, src],
                    capture_output=True,
                    timeout=180,
                )
                out = os.path.join(tmpdir, "src.docx")
                if os.path.exists(out) and os.path.getsize(out) > 0:
                    text = read_docx(out)
                    if text.strip() and not _looks_broken(text):
                        return text, "LibreOffice 转 docx"
            except Exception as e:  # noqa: BLE001
                errors.append(f"LibreOffice：{type(e).__name__}: {e}")

        # 3) antiword / catdoc
        for tool, extra in (("antiword", ["-w", "0"]), ("catdoc", [])):
            exe = shutil.which(tool)
            if not exe:
                continue
            try:
                r = subprocess.run([exe, *extra, src], capture_output=True, timeout=120)
                if r.returncode == 0 and r.stdout.strip():
                    raw = r.stdout.decode("utf-8", "ignore")
                    if _looks_broken(raw):
                        raw = r.stdout.decode("gb18030", "ignore")
                    raw = clean_doc_text(raw)
                    if raw.strip() and not _looks_broken(raw):
                        return raw, f"{tool} 直接抽取"
            except Exception as e:  # noqa: BLE001
                errors.append(f"{tool}：{type(e).__name__}: {e}")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    if saw_empty:
        raise RuntimeError(
            "这个 .doc 里没有可提取的文字：正文只有图片、截图、扫描页或嵌入对象（域/图表）。"
            "这类文档需要 OCR 才能读出内容，不是解析器的问题——请换成文字版文档，"
            "或先做 OCR 再上传。"
        )
    raise RuntimeError(
        "该 .doc 无法解析。已尝试：内置 OLE 解析器、LibreOffice、antiword、catdoc。"
        "详细：" + "；".join(errors[:3]) +
        "。如果是加密/受保护的文档，或 Word 95 之前的格式，请用 Word 另存为 .docx 后重传。"
    )


OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"


def extract_text(uploaded) -> Tuple[str, str, Optional[str]]:
    """返回 (文本, 解析方式, 错误信息)。以真实文件头判断格式，防止改后缀的假 docx。"""
    name = getattr(uploaded, "name", "unknown")
    data = uploaded.getvalue()
    ext = os.path.splitext(name)[1].lower()

    if not data:
        return "", "", "文件是空的（0 字节）"

    try:
        is_ole = data[:8] == OLE_MAGIC
        is_zip = data[:4] == ZIP_MAGIC

        if is_zip:
            if Document is None:
                return "", "", f"python-docx 不可用：{DOCX_ERR}"
            text = read_docx(io.BytesIO(data))
            return text, "python-docx", None

        if is_ole:
            text, method = read_doc_binary(data)
            return text, method, None

        # 有些 .doc 其实是 RTF / 纯文本
        head = data[:200].lstrip()
        if head.startswith(b"{\\rtf"):
            raw = data.decode("latin-1", "ignore")
            txt = re.sub(r"\\[a-zA-Z]+-?\d* ?|[{}]", "", raw)
            return txt, "RTF 兜底抽取", None
        if ext in (".txt", ".md"):
            return data.decode("utf-8", "ignore"), "纯文本", None

        return "", "", f"无法识别的文件格式（后缀 {ext or '无'}，文件头 {data[:4]!r}）"
    except Exception as e:  # noqa: BLE001
        return "", "", f"{type(e).__name__}: {e}"


# ==========================================
# 5. LLM 抽取
# ==========================================
def _err_text(e: Exception) -> str:
    msg = str(e)
    code = getattr(e, "status_code", None)
    if code:
        msg = f"[HTTP {code}] {msg}"
    return f"{type(e).__name__}: {msg}"


def _is_param_error(e: Exception) -> bool:
    """参数不被支持（400/422），可以靠降级参数重试。"""
    code = getattr(e, "status_code", None)
    if code in (400, 404, 422):
        return True
    s = str(e).lower()
    return any(k in s for k in ("response_format", "temperature", "unsupported", "invalid_request"))


def _is_retryable(e: Exception) -> bool:
    code = getattr(e, "status_code", None)
    if code in (408, 409, 429, 500, 502, 503, 504):
        return True
    s = str(e).lower()
    return any(k in s for k in ("timeout", "timed out", "connection", "rate limit", "overload"))


# 账号级/权限级错误：重试没有任何意义，必须直接中断并告诉用户怎么办
FATAL_KEYS = (
    "suspended", "arrears", "overdue", "frozen", "insufficient", "balance",
    "invalid authentication", "incorrect api key", "invalid api key", "unauthorized",
    "model_not_found", "does not exist", "not found the model", "permission denied", "no permission",
)

HINTS: List[Tuple[Tuple[str, ...], str]] = [
    (("invalid authentication", "incorrect api key", "invalid api key", "unauthorized", "401"),
     "API Key 无效或已过期。到开放平台重新生成一个，粘贴时注意首尾不要带空格或换行。"),
    (("model_not_found", "does not exist", "not found the model", "permission denied", "no permission"),
     "所选模型不可用：当前账号没有权限，或模型名写错。侧边栏换一个模型，或到开放平台开通。"),
    (("suspended", "arrears", "overdue", "frozen"),
     "账户已被停用（通常是欠费、未实名或风控）。登录开放平台查看账户状态并充值/解封，重试无效。"),
    (("insufficient", "balance"),
     "账户余额不足。充值后重试，重试无效。"),
    (("exceeded", "quota", "limit reached", "rate limit", "too many requests", "429"),
     "触发限流或超出配额。已自动退避重试；仍失败请降低批量、隔几分钟再跑，或到开放平台确认额度。"),
    (("context_length", "too long", "maximum context", "token"),
     "文本超出模型上下文。把侧边栏「字符数上限」调小（如 8000）再试。"),
    (("timeout", "timed out"),
     "请求超时。服务端较慢，已重试；可稍后再跑或换高速版模型。"),
    (("connection", "ssl", "proxy"),
     "网络不通。检查部署环境能否访问 api.moonshot.cn / api.moonshot.ai。"),
]


def _is_fatal(e: Exception) -> bool:
    if getattr(e, "status_code", None) in (401, 403):
        return True
    low = str(e).lower()
    return any(k in low for k in FATAL_KEYS)


def friendly_error(e: Exception) -> str:
    """把 API 原始报错翻译成能直接照做的中文。"""
    raw = _err_text(e)
    low = raw.lower()
    for keys, hint in HINTS:
        if any(k in low for k in keys):
            return f"{hint}\n原始错误：{raw}"
    return f"调用失败：{raw}"


def call_llm(client, model: str, prompt: str, max_retries: int = 3) -> Tuple[Optional[str], Optional[str], bool]:
    """带参数降级 + 退避重试。返回 (内容, 友好错误, 是否致命)。"""
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ]
    # 不同模型对 temperature / response_format 的支持不一样，逐个降级
    variants: List[Dict[str, Any]] = [
        {"temperature": 0.1, "response_format": {"type": "json_object"}},
        {"response_format": {"type": "json_object"}},
        {"temperature": 0.1},
        {},
    ]

    last_err: Optional[str] = None
    fatal = False
    retryable = False
    for attempt in range(max_retries):
        for i, extra in enumerate(variants):
            try:
                resp = client.chat.completions.create(model=model, messages=messages, **extra)
                content = (resp.choices[0].message.content or "").strip()
                if not content:
                    # 思考型模型可能把内容放在 reasoning_content 里
                    content = (getattr(resp.choices[0].message, "reasoning_content", "") or "").strip()
                if content:
                    return content, None, False
                last_err = "模型返回空内容（可能被内容审核拦截，或 max_tokens 太小）"
                retryable = False
                break
            except Exception as e:  # noqa: BLE001
                fatal = _is_fatal(e)
                retryable = _is_retryable(e)
                last_err = friendly_error(e)
                if fatal:
                    return None, last_err, True       # 账号/权限问题，重试没意义
                if _is_param_error(e) and i < len(variants) - 1:
                    continue                          # 换一组参数再试
                break

        if attempt < max_retries - 1:
            time.sleep(1.5 * (2 ** attempt) if retryable else 0.8)
    return None, last_err, fatal


FENCE_RE = re.compile(r"^```[a-zA-Z0-9_-]*\s*|\s*```$")


def loads_loose(raw: str) -> Optional[dict]:
    """尽最大努力把模型输出变成 dict。"""
    if not raw:
        return None
    s = raw.strip()
    s = FENCE_RE.sub("", s).strip()

    try:
        obj = json.loads(s)
        return obj if isinstance(obj, dict) else None
    except Exception:  # noqa: BLE001
        pass

    i, j = s.find("{"), s.rfind("}")
    if i == -1 or j <= i:
        return None
    core = s[i : j + 1]
    candidates = [
        core,
        re.sub(r",\s*([}\]])", r"\1", core),          # 去尾逗号
        core.replace("“", '"').replace("”", '"'),      # 中文引号
        re.sub(r"\s+", " ", core),
    ]
    for c in candidates:
        try:
            obj = json.loads(c)
            if isinstance(obj, dict):
                return obj
        except Exception:  # noqa: BLE001
            continue
    return None


ENUM_RE = re.compile(r"^\s*[（(]?\s*(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*[)）.、]\s*")


def _as_list(v: Any) -> List[str]:
    if v is None:
        return []
    if isinstance(v, list):
        raw = [str(x).strip() for x in v]
    else:
        s = str(v)
        raw = [p.strip(" -•·\t") for p in re.split(r"[\n；;]+", s)]
        if len([p for p in raw if p]) <= 1:
            raw = [p.strip() for p in s.split("、")]
    out = []
    for p in raw:
        p = ENUM_RE.sub("", p).strip(" -•·\t：:")
        if p:
            out.append(p)
    return out[:3]


def _pick(d: dict, *keys: str) -> Any:
    for k in keys:
        v = d.get(k)
        if v not in (None, "", "null", "None", "N/A", "-"):
            return v
    return None


def normalize(d: dict, filename: str) -> dict:
    """统一字段名与取值，避免表格里出现 None / 空列。"""
    d = d or {}
    nian = _pick(d, "年度", "年份", "year")
    if nian is not None:
        m = re.search(r"(19|20)\d{2}", str(nian))
        nian = m.group(0) if m else str(nian).strip()

    pub = _pick(d, "发布日期", "成文日期", "date")
    if pub is not None:
        pub = str(pub).strip().replace("年", "-").replace("月", "-").replace("日", "")
        m = re.search(r"((?:19|20)\d{2})[-./]?(\d{1,2})?[-./]?(\d{1,2})?", pub)
        if m:
            y, mo, dd = m.group(1), m.group(2) or "01", m.group(3) or "01"
            pub = f"{y}-{int(mo):02d}-{int(dd):02d}"
        else:
            pub = None
    if pub is None and nian:
        pub = f"{nian}-01-01"

    usage = str(_pick(d, "实用情况", "重要程度", "level") or "").strip()
    if not usage:
        usage = "一般"
    usage = "重要" if any(k in usage for k in ("重要", "核心", "重点", "紧要", "高")) else "一般"

    if not nian and pub:
        nian = str(pub)[:4]

    points = _as_list(_pick(d, "核心要点", "要点", "summary", "key_points"))
    while len(points) < 3:
        points.append("")

    return {
        "机构": str(_pick(d, "机构", "发文单位", "单位") or "").strip(),
        "年度": str(nian or "").strip(),
        "实用情况": usage,
        "文件标题": str(_pick(d, "文件标题", "标题", "title") or "").strip(),
        "发文字号": str(_pick(d, "发文字号", "文号") or "").strip() or "—",
        "发布日期": pub or "",
        "核心要点": "\n".join(f"{i + 1}. {p}" for i, p in enumerate(points) if p),
        "原始文件名": filename,
    }


def extract_one(client, model: str, text: str, filename: str, max_chars: int) -> Tuple[Optional[dict], Optional[str], str, bool]:
    """返回 (数据, 友好错误, 原始返回片段, 是否致命)。"""
    body = text[:max_chars]
    prompt = USER_PROMPT_TMPL.format(text=body)

    raw, err, fatal = call_llm(client, model, prompt)
    if raw is None:
        return None, err, "", fatal

    data = loads_loose(raw)
    if data is None:
        # 二次纠正：告诉模型上次输出不合法
        fix_prompt = (
            "你上一次的输出无法被 json.loads 解析。请只输出一个 JSON 对象，"
            "不要 Markdown 代码块、不要注释、不要多余文字。\n\n原文：\n<<<\n" + body + "\n>>>"
        )
        raw2, err2, fatal2 = call_llm(client, model, fix_prompt, max_retries=1)
        if raw2:
            data = loads_loose(raw2)
            raw = raw2 if data else raw + "\n\n--- 第二次返回 ---\n" + raw2
        if data is None:
            return None, f"JSON 解析失败（{err2 or '格式不合法'}）", raw[-1200:], fatal2

    return normalize(data, filename), None, "", False


# ==========================================
# 5.5 档案库（SQLite 持久化，刷新/重开浏览器都不丢）
# ==========================================
DB_ENV = "ARCHIVE_DB"


def _resolve_db_path() -> Tuple[str, Optional[str]]:
    """优先级：环境变量 / st.secrets / app.py 同目录；不可写则退到临时目录并告知。"""
    def _cfg(key: str) -> Optional[str]:
        v = os.environ.get(key)
        if v:
            return v
        try:
            return st.secrets.get(key)  # 部署时写在 .streamlit/secrets.toml
        except Exception:  # noqa: BLE001
            return None

    preferred = _cfg(DB_ENV) or os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "archive.db"
    )
    try:
        os.makedirs(os.path.dirname(preferred) or ".", exist_ok=True)
        probe = preferred + ".probe"
        with open(probe, "wb") as f:
            f.write(b"0")
        os.remove(probe)

        # 目录里已有旧的 archive_system.db 就沿用，免得历史数据变成孤儿
        sibling = os.path.join(os.path.dirname(preferred) or ".", "archive_system.db")
        if not os.path.exists(preferred) and os.path.exists(sibling):
            return sibling, None
        return preferred, None
    except Exception as e:  # noqa: BLE001
        fallback = os.path.join(tempfile.gettempdir(), "archive.db")
        return fallback, f"数据库目录不可写，已改存 {fallback}（重启后会丢失）：{type(e).__name__}: {e}"


DB_PATH, DB_WARN = _resolve_db_path()

SCHEMA = """
CREATE TABLE IF NOT EXISTS records (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    file_sha   TEXT NOT NULL UNIQUE,
    model      TEXT NOT NULL DEFAULT '',
    org        TEXT DEFAULT '',
    year       TEXT DEFAULT '',
    usage      TEXT DEFAULT '',
    title      TEXT DEFAULT '',
    doc_no     TEXT DEFAULT '',
    pub_date   TEXT DEFAULT '',
    points     TEXT DEFAULT '',
    filename   TEXT DEFAULT '',
    chars      INTEGER DEFAULT 0,
    parser     TEXT DEFAULT '',
    created_at TEXT DEFAULT '',
    updated_at TEXT DEFAULT ''
);
"""

# 索引单独建：旧表结构不对时先修表再建索引，否则会先炸在 index 上
INDEXES = """
CREATE INDEX IF NOT EXISTS idx_records_year ON records(year);
CREATE INDEX IF NOT EXISTS idx_records_org  ON records(org);
"""

# 库字段 -> 界面列名
DB_COLS = [
    ("id", "ID"),
    ("org", "机构"),
    ("year", "年度"),
    ("usage", "实用情况"),
    ("title", "文件标题"),
    ("doc_no", "发文字号"),
    ("pub_date", "发布日期"),
    ("points", "核心要点"),
    ("filename", "原始文件名"),
    ("updated_at", "更新时间"),
]


def _conn() -> sqlite3.Connection:
    c = sqlite3.connect(DB_PATH, timeout=15)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA journal_mode=WAL")   # 多人同时读不互相锁
    c.execute("PRAGMA synchronous=NORMAL")
    return c


DB_NOTICE: Optional[str] = None


def db_init() -> Optional[str]:
    global DB_NOTICE
    try:
        with _conn() as c:
            c.executescript(SCHEMA)

            # 安全网：库里已存在 records 表但结构对不上（比如指向了老的 archive_system.db）
            # 就把它改名留档，再建新表，绝不静默删数据
            need = {k for k, _ in DB_COLS} | {"file_sha", "model", "chars", "parser", "created_at", "updated_at"}
            have = {r[1] for r in c.execute("PRAGMA table_info(records)").fetchall()}
            if have and not need <= have:
                legacy = f"records_legacy_{datetime.now():%Y%m%d%H%M%S}"
                c.execute(f'ALTER TABLE records RENAME TO "{legacy}"')
                c.executescript(SCHEMA)
                DB_NOTICE = f"检测到不兼容的旧表，已改名保存为 {legacy}，新表已重建（旧数据没有删）。"

            c.executescript(INDEXES)

            # 兼容早期版本：那时是 UNIQUE(file_sha, model)，同一文件换模型会多出一条
            row = c.execute(
                "SELECT sql FROM sqlite_master WHERE type='table' AND name='records'"
            ).fetchone()
            old_sql = (" ".join((row[0] or "").split()) if row else "")
            if "UNIQUE(file_sha, model)" in old_sql:
                c.executescript(
                    """
                    CREATE TABLE records_mig (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        file_sha TEXT NOT NULL UNIQUE,
                        model TEXT NOT NULL DEFAULT '',
                        org TEXT DEFAULT '', year TEXT DEFAULT '', usage TEXT DEFAULT '',
                        title TEXT DEFAULT '', doc_no TEXT DEFAULT '', pub_date TEXT DEFAULT '',
                        points TEXT DEFAULT '', filename TEXT DEFAULT '',
                        chars INTEGER DEFAULT 0, parser TEXT DEFAULT '',
                        created_at TEXT DEFAULT '', updated_at TEXT DEFAULT ''
                    );
                    INSERT INTO records_mig
                        SELECT * FROM records
                        WHERE id IN (SELECT MAX(id) FROM records GROUP BY file_sha);
                    DROP TABLE records;
                    ALTER TABLE records_mig RENAME TO records;
                    CREATE INDEX IF NOT EXISTS idx_records_year ON records(year);
                    CREATE INDEX IF NOT EXISTS idx_records_org  ON records(org);
                    """
                )
        return None
    except Exception as e:  # noqa: BLE001
        return f"{type(e).__name__}: {e}"


DB_INIT_ERR = db_init()


def db_upsert(rec: dict, file_sha: str, model: str, chars: int, parser: str) -> Tuple[str, Optional[str]]:
    """同一份文件（sha256）只留一条：再次处理（含换模型）就覆盖，避免重复堆积。"""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    payload = (
        str(rec.get("机构", "")), str(rec.get("年度", "")), str(rec.get("实用情况", "")),
        str(rec.get("文件标题", "")), str(rec.get("发文字号", "")), str(rec.get("发布日期", "")),
        str(rec.get("核心要点", "")), str(rec.get("原始文件名", "")),
    )
    try:
        with _conn() as c:
            row = c.execute("SELECT id FROM records WHERE file_sha=?", (file_sha,)).fetchone()
            if row:
                c.execute(
                    """UPDATE records SET model=?, org=?, year=?, usage=?, title=?, doc_no=?,
                       pub_date=?, points=?, filename=?, chars=?, parser=?, updated_at=? WHERE id=?""",
                    (model, *payload, chars, parser, now, row["id"]),
                )
                return "覆盖", None
            c.execute(
                """INSERT INTO records (file_sha, model, org, year, usage, title, doc_no, pub_date,
                   points, filename, chars, parser, created_at, updated_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (file_sha, model, *payload, chars, parser, now, now),
            )
            return "新增", None
    except Exception as e:  # noqa: BLE001
        return "失败", f"{type(e).__name__}: {e}"


def _where(keyword: str = "", org: str = "", year: str = "", usage: List[str] = None) -> Tuple[str, List[Any]]:
    """筛选条件只写一处，查询与批量删除共用。"""
    sql, params = "", []
    if keyword and keyword.strip():
        kw = f"%{keyword.strip()}%"
        sql += " AND (title LIKE ? OR points LIKE ? OR org LIKE ? OR doc_no LIKE ? OR filename LIKE ?)"
        params += [kw] * 5
    if org and org.strip():
        sql += " AND org LIKE ?"
        params.append(f"%{org.strip()}%")
    if year:
        sql += " AND year = ?"
        params.append(year)
    if usage:
        sql += " AND usage IN (%s)" % ",".join("?" * len(usage))
        params += list(usage)
    return sql, params


def db_query(keyword: str = "", org: str = "", year: str = "", usage: List[str] = None,
             limit: int = 2000) -> pd.DataFrame:
    cond, params = _where(keyword, org, year, usage)
    sql = "SELECT * FROM records WHERE 1=1" + cond + " ORDER BY updated_at DESC, id DESC LIMIT ?"
    params = [*params, int(limit)]
    try:
        with _conn() as c:
            rows = c.execute(sql, params).fetchall()
    except Exception:  # noqa: BLE001
        return pd.DataFrame(columns=[cn for _, cn in DB_COLS])
    if not rows:
        return pd.DataFrame(columns=[cn for _, cn in DB_COLS])
    df = pd.DataFrame([dict(r) for r in rows])
    df = df[[k for k, _ in DB_COLS if k in df.columns]].rename(columns=dict(DB_COLS))
    return df


def db_delete_filtered(keyword: str = "", org: str = "", year: str = "", usage: List[str] = None) -> Tuple[int, Optional[str]]:
    """按当前筛选条件批量删除。"""
    cond, params = _where(keyword, org, year, usage)
    try:
        with _conn() as c:
            n = c.execute("DELETE FROM records WHERE 1=1" + cond, params).rowcount
        return n, None
    except Exception as e:  # noqa: BLE001
        return 0, f"{type(e).__name__}: {e}"


def db_clear() -> Tuple[int, Optional[str]]:
    try:
        with _conn() as c:
            n = c.execute("DELETE FROM records").rowcount
        return n, None
    except Exception as e:  # noqa: BLE001
        return 0, f"{type(e).__name__}: {e}"


def db_facets() -> Tuple[List[str], List[str]]:
    try:
        with _conn() as c:
            years = [r[0] for r in c.execute(
                "SELECT DISTINCT year FROM records WHERE year<>'' ORDER BY year DESC").fetchall()]
            orgs = [r[0] for r in c.execute(
                "SELECT DISTINCT org FROM records WHERE org<>'' ORDER BY org").fetchall()]
        return years, orgs
    except Exception:  # noqa: BLE001
        return [], []


def db_stats() -> Tuple[int, int, int]:
    try:
        with _conn() as c:
            total = c.execute("SELECT COUNT(*) FROM records").fetchone()[0]
            imp = c.execute("SELECT COUNT(*) FROM records WHERE usage='重要'").fetchone()[0]
            files = c.execute("SELECT COUNT(DISTINCT filename) FROM records").fetchone()[0]
        return total, imp, files
    except Exception:  # noqa: BLE001
        return 0, 0, 0


def db_ids() -> List[int]:
    try:
        with _conn() as c:
            return [r[0] for r in c.execute("SELECT id FROM records ORDER BY id DESC").fetchall()]
    except Exception:  # noqa: BLE001
        return []


def db_delete(ids: List[int]) -> Tuple[int, Optional[str]]:
    if not ids:
        return 0, None
    try:
        with _conn() as c:
            c.execute("DELETE FROM records WHERE id IN (%s)" % ",".join("?" * len(ids)), ids)
        return len(ids), None
    except Exception as e:  # noqa: BLE001
        return 0, f"{type(e).__name__}: {e}"


def df_to_excel(df: pd.DataFrame, sheet: str = "档案库") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet)
    return buf.getvalue()


# ==========================================
# 6. 侧边栏
# ==========================================
with st.sidebar:
    st.markdown(
        """
    <div class="cm-note" style="margin:6px 0 18px;">
        <h4 class="cm-note-h">Registration</h4>
        <p class="cm-note-p">Enter the key, choose a model, and the vault does the rest.</p>
        <div class="cm-sig">— The Archivist</div>
    </div>
    """,
        unsafe_allow_html=True,
    )
    api_key = st.text_input("Kimi API Key", type="password", placeholder="sk-...")
    base_label = st.selectbox("接口地址", list(BASE_URLS.keys()), index=0)
    model = st.selectbox("模型", MODELS, index=0)
    max_chars = st.slider("每份档案送入模型的字符数上限", 2000, 60000, 20000, step=2000)

    test_clicked = st.button("Test Connection / 测试连接")

    st.markdown(
        """
    <div style="margin-top:30px; font-family:var(--serif-cn); font-size:13px; color:var(--ink-soft); line-height:1.9; padding:15px; border-left:3px solid var(--wine);">
        <strong>档案指南：</strong><br>
        · .docx 由 python-docx 直接读取。<br>
        · .doc 由内置 OLE 解析器（olefile）直接读取，无需 LibreOffice / antiword 等系统组件。<br>
        · 若显示“没有可提取的文字”，说明该文档正文是图片或扫描页，需要 OCR。<br>
        · 若提示“模型不存在”，请确认 Key 所属账号已开通当前所选模型。
    </div>
    """,
        unsafe_allow_html=True,
    )

    _t, _i, _f = db_stats()
    _short = DB_PATH if len(DB_PATH) <= 32 else "…" + DB_PATH[-31:]
    st.markdown(
        f"""
    <div style="margin-top:26px; padding-top:14px; border-top:1px solid rgba(74,66,56,.25); font-family:var(--serif-latin); font-size:13px; color:var(--ink-soft); line-height:1.9;">
        <b style="letter-spacing:.24em; text-transform:uppercase; font-weight:600; color:var(--ink-soft);">Archive Vault</b><br>
        已归档 {_t} 条 · 重要 {_i} 条<br>
        <span style="opacity:.65; font-size:11px; font-style:italic;">{_short}</span>
    </div>
    """,
        unsafe_allow_html=True,
    )

if test_clicked:
    if not api_key:
        st.sidebar.warning("请先填入 API Key")
    elif OpenAI is None:
        st.sidebar.error(f"openai SDK 不可用：{OPENAI_ERR}")
    else:
        try:
            c = OpenAI(api_key=api_key, base_url=BASE_URLS[base_label], timeout=30)
            r = c.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": "回复两个字：可用"}],
            )
            st.sidebar.success(f"连接正常：{(r.choices[0].message.content or '').strip()[:20]}")
        except Exception as e:  # noqa: BLE001
            st.sidebar.error(f"连接失败：{friendly_error(e)}")

# ==========================================
# 7. 主界面
# ==========================================
tab1, tab2 = st.tabs(["The Scriptorium / 提取", "The Library / 检索"])

with tab1:
    st.markdown(
        """
    <section class="cm-article" id="cm-essay">
        <h2 class="cm-h2">档案信息识别与结构化提取</h2>
        <div class="cm-en-sub">Curating the Fragments of Time</div>
        <div class="cm-meta">Scriptorium &nbsp;·&nbsp; .doc / .docx &nbsp;·&nbsp; Structured Extract</div>
    </section>
    <blockquote class="cm-pullquote">"Every document is a ghost of a moment — a structured whisper from the past, brought into the light of order."</blockquote>
    """,
        unsafe_allow_html=True,
    )

    # 【修改点1】: 初始化动态 Key，并修改上传组件
    if "uploader_key" not in st.session_state:
        st.session_state["uploader_key"] = 0

    uploaded_files = st.file_uploader(
        "将档案放入袋中 / Drop archives here",
        accept_multiple_files=True,
        type=["doc", "docx"],
        label_visibility="collapsed",
        key=f"uploader_{st.session_state['uploader_key']}"  # 绑定动态 Key
    )

    # 增加一键清空按钮
    if uploaded_files:
        col_clear, _ = st.columns([1, 4])
        with col_clear:
            if st.button("🗑️ 一键清空上传列表"):
                st.session_state["uploader_key"] += 1  # 改变 Key 值，强制刷新组件
                st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)

    _total0, _, _ = db_stats()
    if _total0 and not st.session_state.get("logs"):
        st.info(
            f"档案库中已有 {_total0} 条记录，刷新页面不会丢失 —— "
            "切到「The Library / 检索」可以查看、筛选和导出历史归档。"
        )

    c1, c2, c3 = st.columns([1, 2, 1])
    with c2:
        start_btn = st.button("Initiate Transcription / 开始识别")

    if start_btn:
        if not api_key:
            st.warning("请在左侧登记您的 API Key！")
        elif not uploaded_files:
            st.warning("请先将档案放入袋中（上传文件）！")
        elif OpenAI is None:
            st.error(f"openai SDK 不可用：{OPENAI_ERR}")
        else:
            client = OpenAI(api_key=api_key, base_url=BASE_URLS[base_label], timeout=120)
            results: List[dict] = []
            logs: List[dict] = []
            raw_cache: Dict[str, str] = {}
            fatal_msg: Optional[str] = None
            db_errors: List[str] = []
            bar = st.progress(0.0)
            status = st.empty()

            for i, f in enumerate(uploaded_files):
                status.markdown(
                    f"<p style='text-align:center; font-family:var(--serif-latin); font-style:italic; "
                    f"color:var(--wine); font-size:18px;'>✒️ Transcribing {i + 1}/{len(uploaded_files)}: {f.name}</p>",
                    unsafe_allow_html=True,
                )
                text, method, perr = extract_text(f)
                n_chars = len(text.strip())

                if perr or n_chars == 0:
                    reason = perr or "抽取到的正文为空（可能是扫描件/纯图片文档）"
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": "—",
                                 "状态": "❌ 失败", "入库": "—", "原因": reason})
                    bar.progress((i + 1) / len(uploaded_files))
                    continue

                data, lerr, raw_snippet, fatal = extract_one(client, model, text, f.name, max_chars)
                if data is None:
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": method,
                                 "状态": "❌ 失败", "入库": "—", "原因": lerr or "未知错误"})
                    if raw_snippet:
                        raw_cache[f.name] = raw_snippet
                    if fatal:
                        # 账号/权限/欠费这类错误，后面每份都会一样失败，直接停
                        fatal_msg = lerr
                        for rest in uploaded_files[i + 1:]:
                            logs.append({"文件": rest.name, "字符数": 0, "解析方式": "—",
                                         "状态": "⏭ 跳过", "入库": "—", "原因": "前序请求已失败，整批中止"})
                        break
                else:
                    # 入库：同一份文件（sha256）+ 同一模型只留一条，重复处理就覆盖
                    sha = hashlib.sha256(f.getvalue()).hexdigest()
                    action, db_err = db_upsert(data, sha, model, n_chars, method)
                    if db_err:
                        db_errors.append(f"{f.name}: {db_err}")
                    results.append(data)
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": method,
                                 "状态": "✅ 成功",
                                 "入库": action if not db_err else "失败",
                                 "原因": db_err or ""})
                bar.progress((i + 1) / len(uploaded_files))

            status.empty()
            bar.empty()
            st.session_state["results"] = results
            st.session_state["logs"] = logs
            st.session_state["raw"] = raw_cache
            st.session_state["model_used"] = model
            st.session_state["fatal"] = fatal_msg
            st.session_state["db_errors"] = db_errors

            # 【修改点2】: 解析完成后，自动清空上传列表并刷新界面
            st.session_state["uploader_key"] += 1
            st.rerun()

    # ---------- 渲染（读 session_state，导出按钮点击后 rerun 也不会消失）----------
    logs = st.session_state.get("logs") or []
    results = st.session_state.get("results") or []

    if logs:
        st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

        if st.session_state.get("fatal"):
            st.error("整批处理已中止 —— API 侧拒绝了请求，跟文档本身无关。\n\n" + st.session_state["fatal"])

        for e in (st.session_state.get("db_errors") or [])[:3]:
            st.warning(f"入库失败（记录仍在本次结果里，刷新后会丢）：{e}")

        st.markdown("#### 处理明细 / Processing Log")
        st.dataframe(pd.DataFrame(logs), hide_index=True)

        failed = [x for x in logs if x["状态"].startswith("❌")]
        if failed:
            st.error(f"{len(failed)} / {len(logs)} 份档案未成功，原因见上表。")
            raw = st.session_state.get("raw") or {}
            if raw:
                with st.expander("查看模型原始返回（排查 JSON 问题用）"):
                    for k, v in raw.items():
                        st.markdown(f"**{k}**")
                        st.code(v, language="json")

    if results:
        df = pd.DataFrame(results)
        df = df[[c for c in TARGET_COLS if c in df.columns]]

        st.markdown(
            f"""
        <div class="cm-article">
            <h2 class="cm-h2">数字化提取清单</h2>
            <div class="cm-en-sub">The Ledger of Extracted Truths</div>
            <div class="cm-meta">This Batch &nbsp;·&nbsp; {len(df)} Records &nbsp;·&nbsp; {st.session_state.get('model_used', model)}</div>
        </div>
        """,
            unsafe_allow_html=True,
        )
        st.dataframe(df, hide_index=True)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="提取结果")
        blob = output.getvalue()

        st.markdown("<br>", unsafe_allow_html=True)
        d1, d2, d3 = st.columns([1, 2, 1])
        with d2:
            st.download_button(
                label="Export Official Report / 导出正式报表",
                data=blob,
                file_name="Archive_Ledger.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        st.caption(f"共 {len(df)} 条记录 · 模型 {st.session_state.get('model_used', model)}")

with tab2:
    total, imp, files = db_stats()
    years, orgs = db_facets()

    st.markdown(
        f"""
    <div class="cm-article">
        <h2 class="cm-h2">档案库 · 检索</h2>
        <div class="cm-en-sub">The Archive Vault</div>
        <div class="cm-meta">Sqlite Vault &nbsp;·&nbsp; {total} Records &nbsp;·&nbsp; {files} Files</div>
    </div>
    """,
        unsafe_allow_html=True,
    )

    if DB_WARN:
        st.warning(DB_WARN)
    if DB_NOTICE:
        st.info(DB_NOTICE)
    if DB_INIT_ERR:
        st.error(f"数据库不可用，入库已停用：{DB_INIT_ERR}")

    m1, m2, m3 = st.columns(3)
    m1.metric("库中档案", f"{total} 条")
    m2.metric("重要档案", f"{imp} 条")
    m3.metric("涉及文件", f"{files} 份")

    if total == 0:
        st.markdown(
            """
        <div style="text-align: center; padding: 6rem 0 4rem;">
            <div style="font-size: 60px; margin-bottom: 20px;">🕯️</div>
            <p style="font-family:var(--serif-latin); font-style:italic; font-size: 30px; color: var(--muted);">The Vault is Still Empty</p>
            <p style="color: var(--ink-soft); font-family: var(--serif-cn); letter-spacing: .4em; font-size: 18px;">「 尚  无  归  档 」</p>
        </div>
        """,
            unsafe_allow_html=True,
        )
    else:
        f1, f2, f3, f4 = st.columns([2, 1.2, 1, 1.2])
        with f1:
            kw = st.text_input("关键词（标题 / 要点 / 机构 / 文号）", placeholder="如：营商环境")
        with f2:
            org_q = st.text_input("机构", placeholder="如：朝阳区")
        with f3:
            year_q = st.selectbox("年度", ["全部"] + years)
        with f4:
            usage_q = st.multiselect("实用情况", ["重要", "一般"], default=[])

        lib = db_query(
            keyword=kw,
            org=org_q,
            year="" if year_q == "全部" else year_q,
            usage=usage_q or None,
        )

        st.caption(f"命中 {len(lib)} 条" + ("" if len(lib) < 2000 else "（仅显示最近 2000 条）"))
        st.dataframe(lib, hide_index=True)

        if not lib.empty:
            b1, b2 = st.columns([1, 1])
            with b1:
                st.download_button(
                    label="Export Query / 导出检索结果",
                    data=df_to_excel(lib),
                    file_name=f"Archive_Query_{datetime.now():%Y%m%d_%H%M}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with b2:
                st.download_button(
                    label="Export All / 导出全库",
                    data=df_to_excel(db_query(limit=100000)),
                    file_name=f"Archive_Full_{datetime.now():%Y%m%d_%H%M}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

        with st.expander("危险操作 · 清理档案（支持批量）"):
            sure = st.checkbox("我确认删除，删除后不可恢复")
            b1, b2, b3 = st.columns([1.3, 1.3, 1])
            with b1:
                if st.button(f"删除筛选结果（{len(lib)} 条）", disabled=not sure or lib.empty):
                    n, derr = db_delete_filtered(
                        keyword=kw, org=org_q, year="" if year_q == "全部" else year_q,
                        usage=usage_q or None,
                    )
                    if derr:
                        st.error(f"删除失败：{derr}")
                    else:
                        st.success(f"已删除 {n} 条")
                        st.rerun()
            with b2:
                doomed = st.multiselect("按 ID 删除（可多选）", db_ids())
                if st.button(f"删除所选 ID（{len(doomed)} 条）", disabled=not sure or not doomed):
                    n, derr = db_delete(doomed)
                    if derr:
                        st.error(f"删除失败：{derr}")
                    else:
                        st.success(f"已删除 {n} 条")
                        st.rerun()
            with b3:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("清空全库", disabled=not sure):
                    n, derr = db_clear()
                    if derr:
                        st.error(f"清空失败：{derr}")
                    else:
                        st.success(f"已清空 {n} 条")
                        st.rerun()

    st.caption(f"数据库：{DB_PATH}")

# ==========================================
# 8. 页脚（放在 tabs 之外，任何标签页都可见）
# ==========================================
st.markdown(
    """
<div class="cm-footer">
    <svg class="cm-flourish" viewBox="0 0 220 120" fill="none" stroke="#cfc4ad" stroke-width="1.6" aria-hidden="true">
        <path d="M10 110 C60 100 90 80 96 46 C99 28 86 18 74 26 C64 32 66 46 78 48 C90 50 104 42 108 26 C112 8 132 2 146 14" />
        <path d="M30 104 C55 92 62 76 58 60" />
    </svg>
    <div class="end">— End of Record —</div>
    <div class="fine">
        The Cabinet of Memory © 2024 · Preserving the ephemeral nature of bureaucracy<br>
        Confidential · For Internal Use Only · Classified
    </div>
</div>
""",
    unsafe_allow_html=True,
)
