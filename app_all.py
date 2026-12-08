# -*- coding: utf-8 -*-
"""
The Cabinet of Memory · 档案信息识别与结构化提取
v2.0 修复版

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
import subprocess
import tempfile
import time
import traceback
import struct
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
    @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:ital,wght@0,400;0,700;0,900;1,400;1,700&family=Noto+Serif+SC:wght@400;700;900&family=Ma+Shan+Zheng&display=swap');
    :root {
        --paper: #f4f1ea; --paper-dark: #e8e2d4; --ink: #2c2621; --ink-soft: #5a524a;
        --wine: #722f37; --wine-deep: #4a1c22; --gold: #c5a059; --gold-dark: #8e6d31;
        --serif-latin: 'Playfair Display', serif; --serif-cn: 'Noto Serif SC', serif; --calligraphy: 'Ma Shan Zheng', cursive;
    }
    .stApp {
        background-color: var(--paper);
        background-image: radial-gradient(circle at 50% 50%, rgba(255,255,255,0.2) 0%, rgba(0,0,0,0.05) 100%), url("https://www.transparenttextures.com/patterns/paper-fibers.png");
        color: var(--ink); font-family: var(--serif-cn);
    }
    #MainMenu, header, footer, [data-testid="stToolbar"] { visibility: hidden; display: none !important; }
    .block-container {
        max-width: 1200px !important; padding: 4rem 2rem !important; background: rgba(241, 236, 225, 0.6);
        box-shadow: 0 0 100px rgba(0,0,0,0.1); border: 20px solid transparent;
        border-image: url('https://www.transparenttextures.com/patterns/dark-leather.png') 30 stretch; position: relative;
    }
    .block-container::after { content: ""; position: absolute; top: 10px; left: 10px; right: 10px; bottom: 10px; border: 1px solid var(--gold-dark); pointer-events: none; opacity: 0.4; }
    .masthead-title { font-family: var(--serif-latin); font-weight: 900; font-variant: small-caps; font-size: clamp(50px, 8vw, 110px); line-height: 0.9; color: var(--ink); text-align: center; margin-bottom: 0; text-shadow: 2px 2px 0px var(--gold); }
    .masthead-subtitle { font-family: var(--calligraphy); font-size: clamp(30px, 4vw, 50px); color: var(--wine); text-align: center; margin-top: -10px; margin-bottom: 40px; }
    [data-testid="stSidebar"] { background-color: var(--paper-dark) !important; border-right: 3px double var(--gold-dark) !important; }
    [data-testid="stSidebar"] .block-container { background: transparent !important; box-shadow: none !important; border: none !important; }
    [data-testid="stTextInput"] input { background: transparent !important; border: none !important; border-bottom: 1px solid var(--ink-soft) !important; font-family: var(--serif-latin) !important; font-style: italic; color: var(--wine-deep) !important; transition: all 0.3s; }
    [data-testid="stTextInput"] input:focus { border-bottom: 2px solid var(--wine) !important; }
    [data-testid="stFileUploadDropzone"] { background: #efebe0 !important; border: 2px solid var(--gold-dark) !important; border-radius: 0 !important; box-shadow: 5px 5px 15px rgba(0,0,0,0.1); position: relative; }
    [data-testid="stFileUploadDropzone"]::before { content: '📂 ARCHIVE DEPOSIT'; position: absolute; top: -12px; left: 20px; background: var(--gold); color: white; font-family: var(--serif-latin); font-size: 12px; padding: 2px 10px; z-index: 10; }
    [data-testid="stFileUploadDropzone"] div { font-family: var(--serif-latin) !important; font-style: italic; color: var(--ink-soft) !important; }
    .stButton > button { background: var(--wine) !important; color: var(--paper) !important; border: 2px solid var(--wine-deep) !important; border-radius: 0 !important; font-family: var(--serif-latin) !important; font-weight: 700 !important; text-transform: uppercase; letter-spacing: 4px !important; padding: 20px !important; box-shadow: 3px 3px 0 var(--gold-dark); transition: all 0.2s; }
    .stButton > button:hover { background: var(--wine-deep) !important; transform: translate(2px, 2px); box-shadow: 1px 1px 0 var(--gold-dark); }
    .stTabs [data-baseweb="tab-list"] { gap: 60px; justify-content: center; border-bottom: 2px double var(--gold-dark); margin-bottom: 3rem; }
    .stTabs [data-baseweb="tab"] { font-family: var(--serif-latin) !important; font-weight: 700; color: var(--ink-soft) !important; text-transform: uppercase; letter-spacing: 2px; background: transparent !important; }
    .stTabs [aria-selected="true"] { color: var(--wine) !important; border-bottom: 3px solid var(--wine) !important; }
    [data-testid="stDataFrame"] { border: 2px solid var(--gold-dark) !important; border-radius: 0 !important; }
    .divider { height: 2px; background: linear-gradient(to right, transparent, var(--gold-dark), transparent); margin: 40px 0; }
    .archive-footer { margin-top: 100px; padding: 60px 20px; text-align: center; background: rgba(0,0,0,0.03); border-top: 3px double var(--gold-dark); position: relative; color: var(--ink-soft); }
    .footer-seal { width: 120px; height: 120px; border: 4px double var(--wine); border-radius: 50%; display: flex; align-items: center; justify-content: center; margin: 0 auto 30px; font-family: var(--serif-latin); color: var(--wine); font-weight: 900; font-size: 20px; transform: rotate(-15deg); opacity: 0.7; border-style: double; box-shadow: 2px 2px 0 var(--gold-dark); }
    .footer-stamp-text { font-family: var(--serif-latin); font-variant: small-caps; letter-spacing: 5px; font-size: 14px; opacity: 0.6; }
</style>
"""
st.markdown(custom_css, unsafe_allow_html=True)

# ==========================================
# 2. Masthead
# ==========================================
masthead_html = """
<div style="text-align:center; position:relative; padding: 20px 0 60px;">
    <div style="font-family:var(--serif-latin); font-size:14px; letter-spacing:0.5em; color:var(--gold-dark); margin-bottom:10px;">
        ESTABLISHED MMXXIV · ARCHIVAL SYSTEM
    </div>
    <h1 class="masthead-title">The Cabinet of Memory</h1>
    <h2 class="masthead-subtitle">档案信息识别与结构化提取</h2>
    <div class="divider"></div>
    <div style="display:flex; justify-content:center; gap:40px; font-family:var(--serif-latin); font-style:italic; color:var(--ink-soft); font-size:16px;">
        <span>🖋️ Classical Typography</span>
        <span>📜 Structured Intel</span>
        <span>🕰️ Eternal Records</span>
    </div>
</div>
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
# 6. 侧边栏
# ==========================================
with st.sidebar:
    st.markdown(
        """
    <div style="border:1px solid var(--gold-dark); padding:20px; background:rgba(0,0,0,0.02);">
        <h3 style="font-family:var(--serif-latin); font-size:18px; color:var(--wine); text-align:center; letter-spacing:2px;">REGISTRATION</h3>
        <div style="width:100%; height:1px; background:var(--gold-dark); margin:10px 0 20px;"></div>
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
    <div style="background: rgba(197,160,89,0.1); padding: 3rem 2rem; text-align: center; margin-bottom: 3rem; border: 1px solid var(--gold-dark); position: relative; overflow: hidden;">
        <div style="position:absolute; top:-20px; right:-20px; font-size:100px; color:var(--gold); opacity:0.2; font-family:var(--serif-latin);">📜</div>
        <h2 style="font-family: var(--serif-latin); font-style: italic; font-size: clamp(32px, 4vw, 56px); color: var(--ink); margin-bottom: 20px; font-weight: 700;">
            Curating the Fragments of Time
        </h2>
        <p style="font-family: var(--serif-latin); font-size: 18px; font-style: italic; color: var(--ink-soft); max-width: 700px; margin: 0 auto; line-height: 2.2;">
            "Every document is a ghost of a moment, a structured whisper from the past. We bring them into the light of order."
        </p>
    </div>
    """,
        unsafe_allow_html=True,
    )

    uploaded_files = st.file_uploader(
        "将档案放入袋中 / Drop archives here",
        accept_multiple_files=True,
        type=["doc", "docx"],
        label_visibility="collapsed",
    )
    st.markdown("<br>", unsafe_allow_html=True)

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
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": "—", "状态": "❌ 失败", "原因": reason})
                    bar.progress((i + 1) / len(uploaded_files))
                    continue

                data, lerr, raw_snippet, fatal = extract_one(client, model, text, f.name, max_chars)
                if data is None:
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": method, "状态": "❌ 失败", "原因": lerr or "未知错误"})
                    if raw_snippet:
                        raw_cache[f.name] = raw_snippet
                    if fatal:
                        # 账号/权限/欠费这类错误，后面每份都会一样失败，直接停
                        fatal_msg = lerr
                        for rest in uploaded_files[i + 1:]:
                            logs.append({"文件": rest.name, "字符数": 0, "解析方式": "—",
                                         "状态": "⏭ 跳过", "原因": "前序请求已失败，整批中止"})
                        break
                else:
                    results.append(data)
                    logs.append({"文件": f.name, "字符数": n_chars, "解析方式": method, "状态": "✅ 成功", "原因": ""})
                bar.progress((i + 1) / len(uploaded_files))

            status.empty()
            bar.empty()
            st.session_state["results"] = results
            st.session_state["logs"] = logs
            st.session_state["raw"] = raw_cache
            st.session_state["model_used"] = model
            st.session_state["fatal"] = fatal_msg

    # ---------- 渲染（读 session_state，导出按钮点击后 rerun 也不会消失）----------
    logs = st.session_state.get("logs") or []
    results = st.session_state.get("results") or []

    if logs:
        st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

        if st.session_state.get("fatal"):
            st.error("整批处理已中止 —— API 侧拒绝了请求，跟文档本身无关。\n\n" + st.session_state["fatal"])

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
            """
        <div style="text-align: center; margin: 3rem 0 2rem;">
            <h2 style="font-family:var(--serif-cn); font-weight:900; font-size:36px; color:var(--ink); letter-spacing:.1em;">数字化提取清单</h2>
            <div style="font-family:var(--serif-latin); font-style:italic; font-size:20px; color:var(--gold-dark); letter-spacing:.2em;">The Ledger of Extracted Truths</div>
            <div style="width: 80px; height: 3px; background: var(--wine); margin: 20px auto;"></div>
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
    st.markdown(
        """
    <div style="text-align: center; padding: 8rem 0;">
        <div style="font-size: 60px; margin-bottom: 20px;">🕯️</div>
        <p style="font-family:var(--serif-latin); font-style:italic; font-size: 32px; color: var(--gold-dark);">The Library is Currently Locked</p>
        <p style="color: var(--ink-soft); font-family: var(--serif-cn); letter-spacing: .5em; font-size: 20px;">「 待  续 编 撰 」</p>
    </div>
    """,
        unsafe_allow_html=True,
    )

# ==========================================
# 8. 页脚（放在 tabs 之外，任何标签页都可见）
# ==========================================
st.markdown(
    """
<div class="archive-footer">
    <div class="footer-seal">
        <div style="text-align:center; line-height:1.2;">
            <span style="font-size:12px; display:block;">OFFICIAL</span>
            <span style="font-size:18px; display:block; font-weight:900;">ARCHIVE</span>
            <span style="font-size:12px; display:block;">MMXXIV</span>
        </div>
    </div>
    <div class="footer-stamp-text">— END OF RECORD —</div>
    <div style="margin-top: 30px; font-family: var(--serif-latin); font-style: italic; font-size: 13px; opacity: 0.5;">
        <p>The Cabinet of Memory © 2024 | Preserving the ephemeral nature of bureaucracy</p>
        <p style="font-size: 11px; letter-spacing: 2px;">CONFIDENTIAL · FOR INTERNAL USE ONLY · CLASSIFIED</p>
    </div>
    <div style="margin-top: 40px; opacity: 0.3; font-size: 40px;">🕯️ 📜 🖋️</div>
</div>
""",
    unsafe_allow_html=True,
)
