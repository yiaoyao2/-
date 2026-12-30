import streamlit as st
import pandas as pd
import sqlite3
import hashlib
import io
import os
import re
import traceback
import zipfile
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import msoffcrypto
import streamlit.components.v1 as components

# ============================================================
# 1. 页面配置
# ============================================================
st.set_page_config(
    page_title="备案配方表输出系统",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

APP_VERSION = "v2.4.0"

# ============================================================
# 2. 元素周期表主题（燕麦米 + 炭墨黑 + 森林墨绿）
# ============================================================
def load_css():
    st.markdown("""
    <style>
    .stApp {
        background: #F1EBDD;
        color: #2A2A27;
        font-family: "PingFang SC", "Microsoft YaHei", system-ui, sans-serif;
    }
    .stApp p, .stApp span, .stApp li, .stApp label { color: #2A2A27; }
    .stApp caption, .stMarkdown caption { color: #6F6146 !important; }
    .stApp small { color: #6F6146; }
    div[data-testid="stMainBlockContainer"] { max-width: 1080px !important; margin: 0 auto !important; }
    section[data-testid="stMain"] { padding-top: 1.2rem; }

    /* ---------- 背景层：周期表水印 / 浮动元素块 ---------- */
    .pgrid {
        position: fixed; inset: 0; z-index: 0; pointer-events: none;
        display: grid; grid-template-columns: repeat(auto-fill, 74px); gap: 10px; padding: 30px;
    }
    .pcell { width: 74px; height: 74px; border: 1px solid #D9D2C3; border-radius: 6px; opacity: .05; color: #191916; padding: 5px 6px; font-size: 11px; }
    .pcell b { display: block; font-size: 19px; font-family: Georgia, "Songti SC", serif; margin-top: 4px; }
    .tiles { position: fixed; inset: 0; z-index: 2; pointer-events: none; }
    .tile.tl { left: calc(50% - 724px) !important; }
    .tile.tr { left: calc(50% + 658px) !important; }
    .tile {
        position: absolute; width: 66px; height: 66px; pointer-events: auto; cursor: default;
        background: rgba(255,252,244,.78); border: 1px solid #D9D2C3; border-radius: 8px;
        padding: 6px 7px; transition: all .35s cubic-bezier(.2,.8,.3,1.2);
        box-shadow: 0 2px 10px rgba(80,70,40,.06);
        animation: float 7s ease-in-out infinite alternate;
    }
    .tile .n { font-size: 10px; color: #8A8578; }
    .tile .s { font-size: 21px; font-weight: 700; font-family: Georgia, "Songti SC", serif; color: #191916; line-height: 1.1; }
    .tile .z { font-size: 9px; color: #8A8578; }
    .tile:hover { transform: scale(1.22); border-color: #155C3B; background: #fffdf6; box-shadow: 0 10px 30px rgba(21,92,59,.18); z-index: 30; }
    .tile .tip {
        position: absolute; top: 74px; left: 50%; transform: translateX(-50%) translateY(6px);
        background: #191916; color: #F1EBDD; font-size: 11px; line-height: 1.5; padding: 8px 12px;
        border-radius: 6px; width: 150px; opacity: 0; pointer-events: none; transition: all .3s;
    }
    .tile .tip::before { content: ""; position: absolute; top: -4px; left: 50%; transform: translateX(-50%) rotate(45deg); width: 8px; height: 8px; background: #191916; }
    .tile:hover .tip { opacity: 1; transform: translateX(-50%) translateY(0); }
    @keyframes float { from { translate: 0 0; } to { translate: 0 -14px; } }
    @media (max-width: 1480px) { .tiles { display: none; } }

    /* ---------- 登录页 ---------- */
    .brand-panel {
        background: #191916; color: #F1EBDD; border-radius: 14px 0 0 14px;
        padding: 46px 40px 34px; position: relative; overflow: hidden; min-height: 560px;
    }
    [data-testid="stHorizontalBlock"]:has(.brand-panel) { gap: 0 !important; }
    [data-testid="stHorizontalBlock"]:has(.brand-panel) > div { padding: 0 !important; }
    [data-testid="stHorizontalBlock"]:has(.brand-panel) > div:last-child {
        background: #FFFDF6; border: 1px solid #D9D2C3; border-left: none;
        border-radius: 0 14px 14px 0; min-height: 560px; padding: 0 36px !important;
        display: flex; flex-direction: column; justify-content: center;
    }
    .brand-panel h1 { font-size: 27px; letter-spacing: 2px; font-weight: 600; line-height: 1.4; margin: 0 0 12px; font-family: "Songti SC", "SimSun", serif; color: #F1EBDD !important; }
    .brand-panel p, .brand-panel span, .brand-panel li { color: #F1EBDD !important; }
    .brand-panel p.desc { font-size: 13px; color: #B5AF9F !important; line-height: 1.9; margin: 0 0 20px; }
    .brand-panel .feat { list-style: none; font-size: 12.5px; color: #E9E2D0; margin: 0 0 22px; padding: 0; }
    .brand-panel .feat li { color: #E9E2D0 !important; }
    .brand-panel .feat li { padding: 6px 0; display: flex; align-items: center; gap: 10px; }
    .brand-panel .feat li::before { content: ""; width: 6px; height: 6px; border-radius: 50%; background: #155C3B; flex-shrink: 0; }
    .elem-row { display: flex; gap: 10px; }
    .elem { width: 62px; height: 62px; border: 1px solid rgba(241,235,221,.25); border-radius: 8px; padding: 6px 8px; transition: all .3s; }
    .elem .n { font-size: 10px; color: #9A9484 !important; }
    .elem .s { font-size: 20px; font-family: Georgia, "Songti SC", serif; color: #F1EBDD !important; }
    .elem:hover { border-color: #2E7D52; background: rgba(21,92,59,.18); transform: translateY(-4px); }
    .bp-art { position: absolute; right: 16px; bottom: 14px; width: 190px; opacity: .5; color: #F1EBDD; }
    .privacy { text-align: center; font-size: 11.5px; color: #6F6146 !important; margin-top: 18px; line-height: 1.8; }

    .stTabs [data-baseweb="tab"] { font-size: 14.5px; color: #8A8578; }
    .stTabs [aria-selected="true"] { color: #191916 !important; font-weight: 600; }
    .stTabs [data-baseweb="tab-highlight"] { background-color: #155C3B; height: 2.5px; }

    /* ---------- 输入控件 ---------- */
    .stTextInput > div > div > input {
        background: #FFFDF6; border: 1px solid #D9D2C3; border-radius: 9px;
        color: #2A2A27; font-size: 13.5px;
    }
    .stTextInput > div > div > input:focus {
        border-color: #155C3B; box-shadow: 0 0 0 3px rgba(21,92,59,.12);
    }
    .stTextInput label, .stFileUploader label {
        color: #2A2A27 !important; font-size: 13px;
    }
    .stFileUploader {
        border: 1.6px dashed #C8BFA8; border-radius: 11px;
        padding: 6px 10px 0; background: rgba(255,253,246,.6);
        transition: all .3s;
    }
    .stFileUploader:hover { border-color: #155C3B; background: rgba(21,92,59,.04); }
    .stFileUploader section[data-testid="stFileUploaderDropzone"] { background: transparent; border: none; }
    .stFileUploader > div > small, button[data-testid="stFileUploaderBrowseButton"] span { color: #8A8578; }
    button[data-testid="stFileUploaderBrowseButton"] {
        background: transparent; border: 1px solid #C8BFA8; color: #2A2A27; border-radius: 8px;
    }
    .stRadio label { color: #2A2A27 !important; font-size: 13px; }

    /* ---------- 按钮 ---------- */
    .stButton > button {
        background: #155C3B !important; color: #F7F2E7 !important; border: none; border-radius: 9px;
        letter-spacing: 4px; position: relative; overflow: hidden;
        transition: background .25s;
    }
    .stButton > button p, .stButton > button span { color: #F7F2E7 !important; }
    .stButton > button:hover { background: #1B7048; color: #ffffff; }
    .stButton > button::after {
        content: ""; position: absolute; top: 0; left: -80%; width: 50%; height: 100%;
        background: linear-gradient(105deg, transparent, rgba(255,255,255,.22), transparent);
        animation: shine 3.2s ease-in-out infinite;
    }
    .stButton > button[kind="secondary"] {
        background: #FFFDF6 !important; color: #2A2A27 !important; border: 1px solid #D9D2C3;
    }
    .stButton > button[kind="secondary"] p, .stButton > button[kind="secondary"] span { color: #2A2A27 !important; }
    .stButton > button[kind="secondary"]:hover { border-color: #155C3B; color: #155C3B; }
    .stButton > button[kind="secondary"]::after { display: none; }
    @keyframes shine { 0%, 55% { left: -80%; } 100% { left: 130%; } }

    /* ---------- 工作台 ---------- */
    .wb-head-card { background: #F7F2E7; border: 1px solid #D9D2C3; border-radius: 12px; overflow: hidden; margin-bottom: 14px; }
    .work-head {
        display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
        padding: 18px 26px 14px; border-bottom: 1px solid #D9D2C3;
        background: transparent;
    }
    .wh-left { display: flex; gap: 12px; align-items: center; }
    .wh-mark { width: 40px; height: 40px; background: #155C3B; border-radius: 10px; color: #F1EBDD; display: flex; align-items: center; justify-content: center; font-weight: 700; font-size: 18px; }
    .wh-left h2 { font-size: 17px; color: #191916 !important; font-family: "Songti SC", "SimSun", serif; margin: 0; }
    .wh-left small { display: block; font-size: 11px; color: #6F6146; margin-top: 2px; }
    .wh-right { display: flex; gap: 10px; align-items: center; font-size: 12.5px; color: #2A2A27; }
    .tag-mint { background: #E2EFE5; color: #155C3B; padding: 4px 13px; border-radius: 20px; font-size: 12px; }

    .steps { display: flex; align-items: center; justify-content: center; flex-wrap: wrap; padding: 20px 26px 18px; background: transparent; }
    .stp { display: flex; align-items: center; }
    .stp .dot {
        width: 34px; height: 34px; border-radius: 50%; border: 2px solid #D9D2C3;
        color: #8A8578; display: flex; align-items: center; justify-content: center;
        font-size: 14px; font-weight: 600; background: #FFFDF6; transition: all .3s;
    }
    .stp .lb { margin-left: 10px; font-size: 13.5px; color: #8A8578; }
    .stp.on .dot { border-color: #155C3B; background: #155C3B; color: #F7F2E7; box-shadow: 0 0 0 6px rgba(21,92,59,.12); }
    .stp.on .lb { color: #191916; font-weight: 600; }
    .stp.done .dot { border-color: #155C3B; color: #155C3B; }
    .stp.done .lb { color: #2A2A27; }
    .stp .ln { width: 80px; height: 2px; background: #D9D2C3; margin: 0 14px; position: relative; overflow: hidden; }
    .stp .ln::after { content: ""; position: absolute; inset: 0; background: #155C3B; transform: scaleX(0); transform-origin: left; transition: transform .8s ease; }
    .stp.done .ln::after { transform: scaleX(1); }

    .module {
        border: 1px solid #D9D2C3; border-radius: 12px; background: #FFFDF6;
        margin: 18px 0; overflow: hidden; transition: box-shadow .3s, border-color .3s;
    }
    .module:hover { box-shadow: 0 8px 26px rgba(80,70,40,.10); border-color: #C8BFA8; }

    /* Streamlit 原生带边框容器：唯一能真正把控件包进卡片的方式 */
    [class*="st-key-mod_"] {
        background: #FFFDF6; border: 1px solid #D9D2C3 !important; border-radius: 12px !important;
        padding: 14px 20px 10px !important; transition: box-shadow .3s, border-color .3s;
    }
    [class*="st-key-mod_"]:hover { box-shadow: 0 8px 26px rgba(80,70,40,.10); border-color: #C8BFA8 !important; }

    .mod-head { display: flex; align-items: baseline; flex-wrap: wrap; gap: 3px 12px; padding: 0 0 8px; }
    .module > .mod-head { padding: 15px 22px 4px; }
    .mod-no { font-size: 12px; color: #8A8578; font-family: Georgia, serif; letter-spacing: 1px; }
    .mod-head b { font-size: 15px; color: #191916 !important; }
    .mod-head small { font-size: 11.5px; color: #6F6146; }
    .mod-pad { padding: 12px 22px 18px; }
    .drop-icon { width: 38px; height: 38px; margin: 2px auto 4px; color: #8A8578; transition: color .3s; }
    .module:hover .drop-icon { color: #155C3B; }
    .drop-hint { text-align: center; font-size: 11.5px; color: #7A7261; line-height: 1.7; margin-top: 2px; }

    .result-ok { border-color: #155C3B; }
    .muted { font-size: 11px; color: #6F6146; text-align: center; line-height: 1.9; margin-top: 10px; }
    div[data-testid="stDataFrame"] { border: 1px solid #D9D2C3; border-radius: 10px; }
    </style>
    """, unsafe_allow_html=True)

ELEMENT_TILES = [
    {"s": "H",  "n": 1,  "zh": "氢", "use": "水（H₂O）基础溶剂",       "side": "l", "y": "12%", "t": 7},
    {"s": "C",  "n": 6,  "zh": "碳", "use": "有机成分骨架 · 活性物载体", "side": "r", "y": "8%",  "t": 9},
    {"s": "O",  "n": 8,  "zh": "氧", "use": "氢氧化物 · 氧化还原体系",  "side": "l", "y": "58%", "t": 8},
    {"s": "Si", "n": 14, "zh": "硅", "use": "硅氧烷 · 顺滑成膜剂",      "side": "r", "y": "44%", "t": 10},
    {"s": "P",  "n": 15, "zh": "磷", "use": "磷脂 · 屏障修护",          "side": "l", "y": "86%", "t": 8.5},
    {"s": "Ti", "n": 22, "zh": "钛", "use": "二氧化钛 · 物理防晒剂",    "side": "r", "y": "78%", "t": 7.5},
    {"s": "Fe", "n": 26, "zh": "铁", "use": "氧化铁 · 矿物着色",        "side": "r", "y": "26%", "t": 11},
    {"s": "Zn", "n": 30, "zh": "锌", "use": "氧化锌 · 防晒控油",         "side": "l", "y": "32%", "t": 9.5},
    {"s": "Au", "n": 79, "zh": "金", "use": "金箔 · 悦色提亮",          "side": "l", "y": "70%", "t": 10.5},
]

GRID_SYMBOLS = ["H", "He", "Li", "Be", "B", "C", "N", "O", "F", "Ne", "Na", "Mg", "Al", "Si", "P",
                "S", "Cl", "Ar", "K", "Ca", "Ti", "V", "Cr", "Mn", "Fe", "Co", "Ni", "Cu", "Zn",
                "Ga", "Se", "Rb", "Sr", "Zr", "Ag", "Sn", "I", "Ba", "Pt", "Au", "Hg", "Pb"]

def render_background():
    """背景三层中的两层：周期表水印 + 浮动元素块（纯 HTML/CSS，粒子画布单独注入）。"""
    cells, idx = [], 0
    for _ in range(90):
        sym = GRID_SYMBOLS[idx % len(GRID_SYMBOLS)]
        cells.append(f'<div class="pcell"><span>{idx + 1}</span><b>{sym}</b></div>')
        idx += 7
    tiles = "".join(
        f'<div class="tile {"tl" if e["side"] == "l" else "tr"}" style="top:{e["y"]};animation-duration:{e["t"]}s">'
        f'<div class="n">{e["n"]}</div><div class="s">{e["s"]}</div><div class="z">{e["zh"]}</div>'
        f'<div class="tip"><b>{e["s"]} · {e["zh"]}</b><br>{e["use"]}</div></div>'
        for e in ELEMENT_TILES
    )
    st.markdown(
        f'<div class="pgrid">{"".join(cells)}</div><div class="tiles">{tiles}</div>',
        unsafe_allow_html=True,
    )

def render_molecule_canvas():
    """分子粒子背景层：注入到页面根节点，鼠标可推开；沙箱受限时静默跳过。"""
    components.html("""
    <script>
    (function () {
      try {
        var doc = window.parent.document;
        if (doc.getElementById('mol-canvas')) return;
        var cvs = doc.createElement('canvas');
        cvs.id = 'mol-canvas';
        cvs.style.cssText = 'position:fixed;inset:0;z-index:1;pointer-events:none;';
        doc.body.appendChild(cvs);
        var ctx = cvs.getContext('2d');
        var mouse = { x: -9999, y: -9999 };
        function resize() { cvs.width = doc.documentElement.clientWidth; cvs.height = doc.documentElement.clientHeight; }
        resize();
        doc.defaultView.addEventListener('resize', resize);
        doc.defaultView.addEventListener('mousemove', function (e) { mouse.x = e.clientX; mouse.y = e.clientY; });
        var W = doc.documentElement.clientWidth, H = doc.documentElement.clientHeight, pts = [];
        for (var i = 0; i < 55; i++) {
          pts.push({ x: Math.random() * W, y: Math.random() * H, vx: (Math.random() - .5) * .5, vy: (Math.random() - .5) * .5, r: 1.6 + Math.random() * 1.8 });
        }
        function tick() {
          W = cvs.width; H = cvs.height;
          ctx.clearRect(0, 0, W, H);
          for (var i = 0; i < pts.length; i++) {
            var p = pts[i];
            var dx = p.x - mouse.x, dy = p.y - mouse.y, d2 = dx * dx + dy * dy;
            if (d2 < 140 * 140) { var f = (140 - Math.sqrt(d2)) / 140 * .35; p.vx += (dx / (Math.sqrt(d2) || 1)) * f; p.vy += (dy / (Math.sqrt(d2) || 1)) * f; }
            p.vx *= .985; p.vy *= .985;
            p.x += p.vx; p.y += p.vy;
            if (p.x < -20) p.x = W + 20; if (p.x > W + 20) p.x = -20;
            if (p.y < -20) p.y = H + 20; if (p.y > H + 20) p.y = -20;
            ctx.beginPath(); ctx.arc(p.x, p.y, p.r, 0, 7); ctx.fillStyle = 'rgba(21,92,59,.20)'; ctx.fill();
          }
          for (var a = 0; a < pts.length; a++) for (var b = a + 1; b < pts.length; b++) {
            var q = pts[a], w = pts[b], dd = (q.x - w.x) * (q.x - w.x) + (q.y - w.y) * (q.y - w.y);
            if (dd < 115 * 115) {
              ctx.beginPath(); ctx.moveTo(q.x, q.y); ctx.lineTo(w.x, w.y);
              ctx.strokeStyle = 'rgba(21,92,59,' + (0.10 * (1 - Math.sqrt(dd) / 115)).toFixed(3) + ')';
              ctx.lineWidth = 1; ctx.stroke();
            }
          }
          requestAnimationFrame(tick);
        }
        tick();
      } catch (e) { /* 沙箱受限时跳过，不影响页面 */ }
    })();
    </script>
    """, height=0)

def render_steps(stage):
    """三步进度条：返回 HTML 字符串，供头部卡片一并渲染。
    stage 0 = 停在「上传文件」；2 = 文件已就绪、进入执行；3 = 全部完成。"""
    names = ["上传文件", "设置参数", "执行提取"]
    html = ['<div class="steps">']
    for i, name in enumerate(names):
        cls = "stp"
        if stage == i:
            cls += " on"
        elif stage > i:
            cls += " done"
        html.append(f'<div class="{cls}">')
        if i > 0:
            html.append('<div class="ln"></div>')
        mark = "✓" if stage > i else str(i + 1)
        html.append(f'<div class="dot">{mark}</div><div class="lb">{name}</div></div>')
    html.append("</div>")
    return "".join(html)

def render_brand_panel():
    st.markdown("""
    <div class="brand-panel">
        <div class="logo">配</div>
        <h1>备案配方表<br>输出系统</h1>
        <p class="desc">面向化妆品研发与备案人员的配方解析工具：多工作表遍历、重复原料合并、成分含量自动计算，一键导出合规备案表格。</p>
        <ul class="feat">
            <li>元素级成分追溯 · 与周期表一一对应</li>
            <li>复合原料自动合并 · 含量自动折算</li>
            <li>文件全程内存处理 · 不存储不转发</li>
        </ul>
        <div class="elem-row">
            <div class="elem"><div class="n">1</div><div class="s">H</div><div class="n">氢·水基</div></div>
            <div class="elem"><div class="n">14</div><div class="s">Si</div><div class="n">硅·顺滑</div></div>
            <div class="elem"><div class="n">22</div><div class="s">Ti</div><div class="n">钛·防晒</div></div>
            <div class="elem"><div class="n">30</div><div class="s">Zn</div><div class="n">锌·控油</div></div>
        </div>
        <svg class="bp-art" viewBox="0 0 220 140" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round">
            <path d="M20 110 h44 a10 10 0 0 0 10-10 V60 a8 8 0 0 1 8-8 h6"></path>
            <path d="M88 52 h10 a8 8 0 0 1 8 8 v40 a10 10 0 0 0 10 10 h36"></path>
            <path d="M152 110 h44"></path>
            <circle cx="96" cy="30" r="12"></circle><circle cx="130" cy="22" r="9"></circle>
            <path d="M106 30 h15 M130 31 v6"></path>
            <path d="M170 34 l8 8 M178 34 l-8 8"></path>
        </svg>
    </div>
    """, unsafe_allow_html=True)

def render_drop_open(icon, hint, key=""):
    """上传区开口：线稿图标 + 格式提示，随后是原生上传组件。"""
    st.markdown(
        f'{icon}<p class="drop-hint">{hint}</p>',
        unsafe_allow_html=True,
    )

ICON_JAR = """
<svg class="drop-icon" viewBox="0 0 48 48" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round">
  <rect x="8" y="19" width="32" height="22" rx="4"></rect>
  <path d="M14 19 v-4 a4 4 0 0 1 4-4 h12 a4 4 0 0 1 4 4 v4"></path>
  <path d="M8 27 h32" opacity=".45"></path>
</svg>"""

ICON_DROPPER = """
<svg class="drop-icon" viewBox="0 0 48 48" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round">
  <rect x="17" y="15" width="14" height="27" rx="3"></rect>
  <path d="M20 15 v-4 h8 v4"></path>
  <rect x="21" y="2" width="6" height="6" rx="1.5"></rect>
  <path d="M17 27 h14" opacity=".45"></path>
</svg>"""

# ============================================================
# 3. 会话状态
# ============================================================
def init_session_state():
    defaults = {
        "user": None,
        "guest_authorized": False,
        "guest_remaining": 3,
        "extraction_result": None,
        "result_title": "",
        "extraction_success": False,
        "master_uploaded": False,
        "recipe_uploaded": False,
        "show_help": False,
        "show_master_input": False,
        "reset_counter": 0,
        "archive_no": f"PB-{datetime.now().strftime('%Y%m%d')}-{hashlib.md5(str(datetime.now().timestamp()).encode()).hexdigest()[:4].upper()}",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

# ============================================================
# 4. 账户数据库（sqlite，随容器生命周期）
# ============================================================
def init_db():
    conn = sqlite3.connect("users.db")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            remaining_uses INTEGER DEFAULT 0,
            is_permanent BOOLEAN DEFAULT 0,
            is_free_used BOOLEAN DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    conn.close()

def hash_pwd(pwd):
    return hashlib.sha256(pwd.encode()).hexdigest()

def get_user(username):
    conn = sqlite3.connect("users.db")
    row = conn.execute(
        "SELECT id, username, password, remaining_uses, is_permanent, is_free_used FROM users WHERE username = ?",
        (username,),
    ).fetchone()
    conn.close()
    return row

def create_user(username, password):
    conn = sqlite3.connect("users.db")
    try:
        conn.execute(
            "INSERT INTO users (username, password, remaining_uses, is_free_used) VALUES (?, ?, 0, 0)",
            (username, hash_pwd(password)),
        )
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        conn.close()
        return False

def grant_free_uses(username):
    conn = sqlite3.connect("users.db")
    row = conn.execute("SELECT is_free_used FROM users WHERE username = ?", (username,)).fetchone()
    if row and row[0] == 0:
        conn.execute(
            "UPDATE users SET remaining_uses = remaining_uses + 3, is_free_used = 1 WHERE username = ?",
            (username,),
        )
        conn.commit()
        conn.close()
        return True
    conn.close()
    return False

def deduct_use(username):
    conn = sqlite3.connect("users.db")
    conn.execute(
        "UPDATE users SET remaining_uses = remaining_uses - 1 WHERE username = ? AND remaining_uses > 0",
        (username,),
    )
    conn.commit()
    conn.close()

def add_permanent(username):
    conn = sqlite3.connect("users.db")
    conn.execute("UPDATE users SET is_permanent = 1 WHERE username = ?", (username,))
    conn.commit()
    conn.close()

# ============================================================
# 5. 使用码
# ============================================================
MASTER_CODES = ["YVIP888", "Y1006"]

# ============================================================
# 6. 列定义（母表 / 配方表）
# ============================================================
MASTER_COL_KEYWORDS = {
    "id": ["编码", "编号"],
    "name": ["中文名称", "中文名"],
    "inci": ["INCI", "INCE"],
    "content": ["含量", "金额"],
    "report": ["报送码", "备案号", "注册号"],
    "product": ["商品名称", "商品名"],
    "supplier": ["生产商"],
    "purpose": ["原料属性", "类别", "主要使用目的"],
}
RECIPE_CODE_KWS = ["原料代码", "代码", "物料代码", "原料编号", "编号", "编码", "code", "Code"]
RECIPE_RATIO_KWS = ["配比", "比例", "含量%", "添加量", "用量", "含量", "ratio", "Ratio"]
RECIPE_SHORT_KWS = ["原料简称", "原料简名", "简名", "简称", "名称", "原料名", "name", "Name"]

# ============================================================
# 7. 读取与解析（全部在内存中，不落盘）
# ============================================================
def decrypt_file(file_obj, password):
    decrypted = io.BytesIO()
    office_file = msoffcrypto.OfficeFile(file_obj)
    office_file.load_key(password=password)
    office_file.decrypt(decrypted)
    decrypted.seek(0)
    return decrypted

def read_recipe_table(decrypted_data):
    return pd.read_excel(decrypted_data, engine="openpyxl", header=None)

def process_merged_cells_from_bytes(decrypted_data):
    decrypted_data.seek(0)
    wb = load_workbook(decrypted_data, data_only=True)
    all_rows, all_columns = [], set()
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data = [list(row) for row in ws.iter_rows(values_only=True)]
        if not data or len(data) < 2:
            continue
        for mr in list(ws.merged_cells.ranges):
            top_left_value = data[mr.min_row - 1][mr.min_col - 1]
            for r in range(mr.min_row - 1, mr.max_row):
                for c in range(mr.min_col - 1, mr.max_col):
                    data[r][c] = top_left_value
        header, rows = data[0], data[1:]
        clean_header, header_count = [], {}
        for col in header:
            col_str = str(col).strip() if col is not None else ""
            if col_str == "" or col_str == "nan":
                col_str = f"Unnamed_{len(clean_header)}"
            if col_str in header_count:
                header_count[col_str] += 1
                col_str = f"{col_str}_{header_count[col_str]}"
            else:
                header_count[col_str] = 1
            clean_header.append(col_str)
            all_columns.add(col_str)
        for row in rows:
            if not row or all(v is None for v in row):
                continue
            row_dict = {"来源工作表": sheet_name}
            for i, col_name in enumerate(clean_header):
                if i < len(row):
                    value = row[i] if row[i] is not None else ""
                    if isinstance(value, str):
                        value = value.replace("\r\n", "\n").replace("\r", "\n")
                    row_dict[col_name] = value
                else:
                    row_dict[col_name] = ""
            all_rows.append(row_dict)
    if not all_rows:
        return pd.DataFrame()
    columns = ["来源工作表"] + sorted(all_columns)
    df = pd.DataFrame([[r.get(c, "") for c in columns] for r in all_rows], columns=columns)
    return df

def find_column_by_keywords(df, keywords):
    for col in df.columns:
        col_str = str(col).strip()
        for keyword in keywords:
            if keyword in col_str:
                return col
    return None

def find_all_matching_columns(df, keywords, row_idx):
    if row_idx is None or row_idx >= len(df):
        return []
    matches = []
    for col_idx, val in enumerate(df.iloc[row_idx]):
        if pd.isna(val):
            continue
        val_str = str(val).strip()
        for keyword in keywords:
            if keyword in val_str:
                matches.append((col_idx, val_str))
                break
    return matches

def find_header_row(df, code_kws, ratio_kws):
    """优先找同时含代码与配比关键词的行，退化到仅含代码关键词的行。"""
    for idx, row in df.iterrows():
        row_text = " ".join([str(v) for v in row if pd.notna(v)])
        if any(kw in row_text for kw in code_kws) and any(kw in row_text for kw in ratio_kws):
            return idx
    for idx, row in df.iterrows():
        row_text = " ".join([str(v) for v in row if pd.notna(v)])
        if any(kw in row_text for kw in code_kws):
            return idx
    return None

def load_master(master_file, master_pwd):
    """读取母表，返回 (母表信息, 错误提示)；成功时错误提示为 None。"""
    raw = master_file.read()
    master_file.seek(0)
    try:
        data = decrypt_file(io.BytesIO(raw), master_pwd) if master_pwd else io.BytesIO(raw)
    except Exception:
        return None, "附件一（母表）解密失败：请确认打开密码是否正确，或文件是否已损坏"
    df_master = process_merged_cells_from_bytes(data)
    if df_master.empty:
        return None, "附件一（母表）数据为空，请检查文件"
    cols = {key: find_column_by_keywords(df_master, kws) for key, kws in MASTER_COL_KEYWORDS.items()}
    if cols["id"] is None:
        return None, "附件一（母表）中未找到「编码」或「编号」列，请检查表头"
    return {"df": df_master, "cols": cols}, None

def load_recipe(recipe_file, recipe_pwd):
    """读取配方表，返回 (解析结果, 错误提示)；成功时错误提示为 None。"""
    raw = recipe_file.read()
    recipe_file.seek(0)
    try:
        data = decrypt_file(io.BytesIO(raw), recipe_pwd) if recipe_pwd else io.BytesIO(raw)
    except Exception:
        return None, "附件二（配方表）解密失败：请确认打开密码是否正确，或文件是否已损坏"
    df = read_recipe_table(data)
    header_row = find_header_row(df, RECIPE_CODE_KWS, RECIPE_RATIO_KWS)
    if header_row is None:
        return None, "附件二（配方表）中未找到表头行：表头需包含「原料代码」与「配比」"
    code_matches = find_all_matching_columns(df, RECIPE_CODE_KWS, header_row)
    ratio_matches = find_all_matching_columns(df, RECIPE_RATIO_KWS, header_row)
    short_matches = find_all_matching_columns(df, RECIPE_SHORT_KWS, header_row)
    if not code_matches:
        return None, "附件二（配方表）中未找到「原料代码」列，请检查表头"
    if not ratio_matches:
        return None, "附件二（配方表）中未找到「配比」列，请检查表头是否同时包含「原料代码」与「配比」"
    return {
        "df": df,
        "code_col": code_matches[0][0],
        "ratio_col": ratio_matches[0][0],
        "short_name_col": short_matches[0][0] if short_matches else None,
        "start_row": header_row + 1,
    }, None

# ============================================================
# 8. 提取核心
# ============================================================
def collect_ratios(recipe):
    """合并相同原料代码的配比，并单独收集无代码行。"""
    df = recipe["df"]
    raw_records = []
    for idx in range(recipe["start_row"], len(df)):
        code = df.iloc[idx, recipe["code_col"]]
        ratio = df.iloc[idx, recipe["ratio_col"]]
        if not (pd.notna(code) and str(code).strip() != ""):
            if recipe["short_name_col"] is not None:
                sn = df.iloc[idx, recipe["short_name_col"]]
                if pd.notna(sn) and str(sn).strip():
                    raw_records.append({
                        "code": f"NOCODE_{sn}_{idx}",
                        "ratio": float(ratio) if pd.notna(ratio) else 0,
                        "short_name": str(sn).strip(),
                        "is_nocode": True,
                    })
            continue
        sn = ""
        if recipe["short_name_col"] is not None:
            sn_val = df.iloc[idx, recipe["short_name_col"]]
            if pd.notna(sn_val):
                sn = str(sn_val).strip()
        raw_records.append({
            "code": str(code).strip(),
            "ratio": float(ratio) if pd.notna(ratio) else 0,
            "short_name": sn,
            "is_nocode": False,
        })

    code_ratio_map, code_short_name_map = {}, {}
    for rec in raw_records:
        if rec["is_nocode"]:
            continue
        if rec["code"] not in code_ratio_map:
            code_ratio_map[rec["code"]] = 0
            code_short_name_map[rec["code"]] = rec["short_name"]
        code_ratio_map[rec["code"]] += rec["ratio"]
    nocode_records = [rec for rec in raw_records if rec["is_nocode"]]
    return code_ratio_map, code_short_name_map, nocode_records

def build_result_rows(master, code_ratio_map, code_short_name_map, nocode_records, new_material_codes):
    """逐个原料代码匹配母表，生成结果行（含内部 _group_id 分组号）。"""
    df_master, cols = master["df"], master["cols"]
    id_col = cols["id"]
    results = []
    group_id = 1

    def _row(total_ratio, name_val, inci_val, content_val, actual_val,
             purpose_val, report_val, product_val, supplier_val, is_new, code, gid):
        return {
            "原料序号": None,
            "标准中文名称": name_val,
            "INCI名称": inci_val,
            "原料含量 (%)": format_number(total_ratio),
            "原料中成分含量 (%)": format_number(content_val) if content_val is not None else "",
            "实际成分含量 (%)": format_number(actual_val) if actual_val is not None else "",
            "主要使用目的": purpose_val,
            "备注": "",
            "是否新原料": "是" if is_new else "否",
            "注册号/备案号": report_val,
            "商品名": product_val,
            "生产商": supplier_val,
            "_code": code,
            "_group_id": gid,
        }

    for code, total_ratio in code_ratio_map.items():
        is_new = new_material_codes is not None and code in new_material_codes
        match = df_master[df_master[id_col].astype(str).str.strip() == str(code).strip()]
        if match.empty:
            display_name = code_short_name_map.get(code, "") or code
            results.append(_row(total_ratio, display_name, "", None, None, "", "", display_name, "",
                                is_new, code, group_id))
            group_id += 1
            continue

        first_row = match.iloc[0]
        purpose_val = first_row.get(cols["purpose"], "") if cols["purpose"] else ""
        report_val = first_row.get(cols["report"], "") if cols["report"] else ""
        product_val = first_row.get(cols["product"], "") if cols["product"] else ""
        supplier_val = first_row.get(cols["supplier"], "") if cols["supplier"] else ""

        for _, master_row in match.iterrows():
            name_val = master_row.get(cols["name"], "") if cols["name"] else ""
            if pd.isna(name_val):
                name_val = ""
            if isinstance(name_val, str):
                name_val = name_val.replace("\r\n", "\n").replace("\r", "\n")

            inci_val = master_row.get(cols["inci"], "") if cols["inci"] else ""
            if pd.isna(inci_val):
                inci_val = ""
            if isinstance(inci_val, str):
                inci_val = inci_val.replace("\r\n", "\n").replace("\r", "\n")

            content_val = master_row.get(cols["content"], None) if cols["content"] else None
            if pd.isna(content_val):
                content_val = None
            else:
                try:
                    content_val = float(content_val)
                except (ValueError, TypeError):
                    content_val = None

            actual_val = (total_ratio * content_val) / 100 if content_val is not None else None
            results.append(_row(total_ratio, name_val, inci_val, content_val, actual_val,
                                purpose_val, report_val, product_val, supplier_val,
                                is_new, code, group_id))
        group_id += 1

    for rec in nocode_records:
        results.append(_row(rec["ratio"], rec["short_name"], "", None, None, "", "",
                            rec["short_name"], "", False, rec["code"], group_id))
        group_id += 1
    return results

def assemble_result_df(results):
    """按配比降序排列并生成原料序号；返回 (df, 分组号列表, 序号→代码映射)。"""
    df = pd.DataFrame(results)
    df["_sort_key"] = pd.to_numeric(df["原料含量 (%)"], errors="coerce")
    df = df.sort_values(by=["_sort_key", "_group_id"], ascending=[False, True], na_position="last")
    df = df.drop(columns=["_sort_key"])
    group_ids = df["_group_id"].unique()
    seq_map = {gid: idx + 1 for idx, gid in enumerate(group_ids)}
    df["原料序号"] = df["_group_id"].map(seq_map)
    sorted_group_ids = df["_group_id"].tolist()
    # 序号 → 原料代码（供原料资料库遍历生成输出文件，前缀与序号一一对应）
    seq_code_map = {}
    for _, r in df.iterrows():
        seq_code_map[int(r["原料序号"])] = r["_code"]
    df = df.drop(columns=["_group_id", "_code"])
    return df, sorted_group_ids, seq_code_map

def write_formulas(ws, header_row, sorted_group_ids):
    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v:
            col_map[v] = c
    ratio_c = col_map.get("原料含量 (%)")
    content_c = col_map.get("原料中成分含量 (%)")
    actual_c = col_map.get("实际成分含量 (%)")
    if not (ratio_c and content_c and actual_c):
        return
    r_letter, c_letter = get_column_letter(ratio_c), get_column_letter(content_c)

    group_first_row_map = {}
    row, group_idx = header_row + 1, 0
    while row <= ws.max_row and group_idx < len(sorted_group_ids):
        current_group = sorted_group_ids[group_idx]
        first_row_of_group, group_count = row, 1
        while group_idx + group_count < len(sorted_group_ids) and sorted_group_ids[group_idx + group_count] == current_group:
            group_count += 1
        for i in range(group_count):
            group_first_row_map[row + i] = first_row_of_group
        row += group_count
        group_idx += group_count

    for row in range(header_row + 1, ws.max_row + 1):
        rv = ws.cell(row, ratio_c).value
        cv = ws.cell(row, content_c).value
        try:
            if rv is not None and rv != "":
                float(rv)
                ws.cell(row, ratio_c).number_format = "0.00000"
        except (ValueError, TypeError):
            pass
        try:
            if cv is not None and cv != "":
                float(cv)
                ws.cell(row, content_c).number_format = "0.00000"
        except (ValueError, TypeError):
            pass
        try:
            if rv is not None and cv is not None and rv != "" and cv != "":
                float(rv)
                float(cv)
                ratio_ref_row = group_first_row_map.get(row, row)
                cell = ws.cell(row, actual_c)
                cell.value = f"={r_letter}{ratio_ref_row}*{c_letter}{row}/100"
                cell.number_format = "0.00000"
        except (ValueError, TypeError):
            pass

def merge_group_rows(ws, header_row, sorted_group_ids):
    merge_cols = [1, 4, 7, 10, 11, 12]
    row, group_idx = header_row + 1, 0
    while row <= ws.max_row:
        if group_idx >= len(sorted_group_ids):
            break
        current_group = sorted_group_ids[group_idx]
        start_row, group_count = row, 1
        while group_idx + group_count < len(sorted_group_ids) and sorted_group_ids[group_idx + group_count] == current_group:
            group_count += 1
        end_row = start_row + group_count - 1
        if group_count > 1:
            for col_idx in merge_cols:
                ws.merge_cells(start_row=start_row, start_column=col_idx, end_row=end_row, end_column=col_idx)
                ws.cell(row=start_row, column=col_idx).alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True)
        row = end_row + 1
        group_idx += group_count

def find_ws_col(ws, header_row, keywords):
    for c in range(1, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val:
            for kw in keywords:
                if kw in str(val):
                    return c
    return None

def detect_red_rows(ws, header_row):
    """信息不完整的原料组，首行标红（第 1 序号为"水"时豁免）。"""
    spec = [
        (["标准中文名称", "中文名称"], "标准中文名称"),
        (["INCI名称", "INCI"], "INCI名称"),
        (["原料中成分含量", "含量"], "原料中成分含量"),
        (["主要使用目的", "目的"], "主要使用目的"),
        (["注册号/备案号", "报送码", "备案号", "注册号"], "注册号/备案号"),
        (["商品名", "商品名称"], "商品名"),
        (["生产商"], "生产商"),
    ]
    required_cols, col_names = [], []
    for kws, name in spec:
        col = find_ws_col(ws, header_row, kws)
        if col is not None:
            required_cols.append(col)
            col_names.append(name)
    name_c = find_ws_col(ws, header_row, ["标准中文名称", "中文名称"])

    data_rows = [
        (r, [ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
        for r in range(header_row + 1, ws.max_row + 1)
    ]
    red_rows, row_index = set(), 0
    while row_index < len(data_rows):
        excel_row, row_data = data_rows[row_index]
        current_seq = row_data[0]
        if current_seq is None or str(current_seq).strip() == "":
            row_index += 1
            continue
        group_rows = []
        while row_index < len(data_rows):
            next_seq = data_rows[row_index][1][0]
            if next_seq is not None and str(next_seq).strip() == str(current_seq).strip():
                group_rows.append(data_rows[row_index])
                row_index += 1
            else:
                break
        if not group_rows:
            continue
        group_has_missing = False
        for _, data in group_rows:
            for col_idx in required_cols:
                val = data[col_idx - 1]
                if val is None or (isinstance(val, str) and val.strip() == ""):
                    group_has_missing = True
        first_excel_row, first_data = group_rows[0]
        first_name = first_data[name_c - 1] if name_c is not None else ""
        first_seq = first_data[0]
        is_first_water = (
            first_seq is not None and str(first_seq).strip() == "1"
            and first_name is not None and str(first_name).strip() == "水"
        )
        if is_first_water:
            pass
        elif group_has_missing:
            red_rows.add(first_excel_row)
    return red_rows

def format_sheet(ws, header_row, red_rows):
    header_font = Font(name="宋体", size=11, bold=True)
    content_font = Font(name="宋体", size=11, bold=False)
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    red_font = Font(name="宋体", size=11, bold=False, color="FFFFFF")
    border = Border(left=Side(style="thin"), right=Side(style="thin"),
                    top=Side(style="thin"), bottom=Side(style="thin"))
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    max_col, max_row = ws.max_column, ws.max_row
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).border = border
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = header_font
        cell.alignment = center
    ws.row_dimensions[header_row].height = 30

    for row in range(header_row + 1, max_row + 1):
        ws.row_dimensions[row].height = None
        is_red = row in red_rows
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if is_red:
                cell.fill = red_fill
                cell.font = red_font
            else:
                cell.font = content_font
                cell.fill = PatternFill(fill_type=None)
            if col == 1:
                cell.alignment = center
            elif isinstance(cell.value, str) and "\n" in cell.value:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col in [2, 3, 6, 7, 8, 9, 11, 12]:
                cell.alignment = left
            else:
                cell.alignment = center

    for col in range(1, max_col + 1):
        max_len = 0
        col_letter = get_column_letter(col)
        for row in range(1, max_row + 1):
            v = ws.cell(row=row, column=col).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 60)

def build_ingredient_lists(df_result):
    """按实际含量递减拆分成分清单：主清单 / 微量成分（≤0.1%）/ 未收录原料。"""
    groups = {}
    for _, r in df_result.iterrows():
        seq = r["原料序号"]
        if seq in groups:
            continue
        name = str(r["标准中文名称"] or "").strip()
        inci = str(r["INCI名称"] or "").strip()
        raw = r["实际成分含量 (%)"]
        try:
            actual = float(raw) if raw not in (None, "") and not pd.isna(raw) else None
        except (ValueError, TypeError):
            actual = None
        groups[seq] = {"name": name, "inci": inci, "actual": actual,
                      "incomplete": (not name) or (not inci)}
    complete = [g for g in groups.values() if not g["incomplete"]]
    incomplete = [g for g in groups.values() if g["incomplete"]]
    complete.sort(key=lambda g: (g["actual"] if g["actual"] is not None else -1.0), reverse=True)
    main = [g for g in complete if g["actual"] is not None and g["actual"] > 0.1]
    trace = [g for g in complete if g["actual"] is not None and g["actual"] <= 0.1]
    no_actual = [g for g in complete if g["actual"] is None]  # 信息全但缺含量
    return main, trace, no_actual, incomplete

def append_ingredient_block(ws, df_result):
    """在结果表下方追加成分清单：中文段 + 英文段，未收录原料置底标红。"""
    main, trace, no_actual, incomplete = build_ingredient_lists(df_result)
    max_col = ws.max_column
    row = ws.max_row + 2

    def line(text, red=False):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        c = ws.cell(row, 1)
        c.value = text
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c.font = Font(name="宋体", size=11, color="9C0006" if red else "000000")
        if red:
            c.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        row += 1

    cn_all = "、".join(g["name"] for g in main + no_actual)
    cn_trace = "、".join(g["name"] for g in trace)
    en_all = "、".join(g["inci"] for g in main + no_actual)
    en_trace = "、".join(g["inci"] for g in trace)
    if cn_all:
        line("成分：" + cn_all)
    if cn_trace:
        line("其他微量成分：" + cn_trace)
    if en_all:
        line("成分（INCI）：" + en_all)
    if en_trace:
        line("其他微量成分：" + en_trace)
    if incomplete:
        names = "、".join((g["name"] or g["inci"] or "") for g in incomplete)
        line("未收录原料（信息不全）：" + names, red=True)

def style_workbook(df_result, title_text, sorted_group_ids):
    """在内存中完成标题行、公式、合并、标红与全部格式，返回 xlsx 字节流。"""
    buffer = io.BytesIO()
    df_result.to_excel(buffer, index=False)
    buffer.seek(0)
    wb = load_workbook(buffer)
    ws = wb.active

    if title_text:
        ws.insert_rows(1)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
        cell = ws.cell(1, 1)
        cell.value = title_text
        cell.font = Font(name="宋体", size=18, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 40

    header_row = 2 if title_text else 1
    write_formulas(ws, header_row, sorted_group_ids)
    merge_group_rows(ws, header_row, sorted_group_ids)
    red_rows = detect_red_rows(ws, header_row)
    format_sheet(ws, header_row, red_rows)
    append_ingredient_block(ws, df_result)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()

def build_material_zip(seq_code_map, material_lib_bytes, digit=3):
    """按原料序号遍历资料库 zip，生成输出 zip：捕获的复制，未捕获输出占位文件。
    资料库内文件/文件夹按原料代码命名；输出文件名前缀 = 原料序号，与结果表一一对应。"""
    if not material_lib_bytes:
        return None
    lib = zipfile.ZipFile(io.BytesIO(material_lib_bytes))
    names = lib.namelist()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for seq in sorted(seq_code_map):
            code = str(seq_code_map[seq]).strip()
            prefix = f"{seq:0{digit}d}_{code}"
            matched = []
            for name in names:
                base = name.rstrip("/").split("/")[-1]
                base_no_ext = base.rsplit(".", 1)[0] if "." in base else base
                if base_no_ext == code or name.rstrip("/") == code:
                    matched.append(name)
                elif name.startswith(code + "/"):
                    matched.append(name)
            if matched:
                for name in matched:
                    data = lib.read(name)
                    if name.startswith(code + "/"):
                        rel = name[len(code):].lstrip("/")
                        zo.writestr(f"{prefix}/{rel}" if rel else prefix, data)
                    else:
                        base = name.split("/")[-1]
                        ext = base.rsplit(".", 1)[1] if "." in base else ""
                        zo.writestr(f"{prefix}.{ext}" if ext else prefix, data)
            else:
                zo.writestr(f"{prefix}.txt",
                            f"未找到以 '{code}' 命名的原料资料文件，此文件为占位。\n"
                            f"请检查原料代码是否正确或资料库中是否包含该文件。")
    return out.getvalue()

def run_extraction(master_file, recipe_file, title_text, new_material_codes,
                   master_pwd, recipe_pwd, material_lib=None):
    """
    返回: (success, 结果表字节流, 原料资料输出zip字节流或None, 错误提示)
    母表、配方表、结果表、原料资料全程在内存中处理，不写入磁盘。
    """
    try:
        master, err = load_master(master_file, master_pwd)
        if master is None:
            return False, None, None, err
        recipe, err = load_recipe(recipe_file, recipe_pwd)
        if recipe is None:
            return False, None, None, err
        code_ratio_map, code_short_name_map, nocode_records = collect_ratios(recipe)
        results = build_result_rows(master, code_ratio_map, code_short_name_map,
                                    nocode_records, new_material_codes)
        df_result, sorted_group_ids, seq_code_map = assemble_result_df(results)
        result_bytes = style_workbook(df_result, title_text, sorted_group_ids)
        material_zip = None
        if material_lib is not None:
            try:
                material_bytes = material_lib.read()
                material_lib.seek(0)
                material_zip = build_material_zip(seq_code_map, material_bytes)
            except Exception:
                material_zip = None
        return True, result_bytes, material_zip, None
    except Exception:
        traceback.print_exc()
        return False, None, None, "处理失败：请检查表格是否包含「原料代码」「配比」「编码」等必需列后重试"

# ============================================================
# 9. 工具函数
# ============================================================
def format_number(value):
    if value is None or value == "" or pd.isna(value):
        return ""
    try:
        num = float(value)
        if abs(num) < 0.000005:
            return 0.0
        return round(num, 5)
    except (ValueError, TypeError):
        return value

def build_output_filename(title):
    """将用户标题清洗为安全的下载文件名，避免路径字符与注入。"""
    base = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", (title or "").strip()) or "提取结果"
    return f"{base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

def build_material_filename(title):
    """原料资料输出 zip 的文件名。"""
    base = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", (title or "").strip()) or "提取结果"
    return f"{base}_原料资料_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"

# ============================================================
# 10. 登录页（品牌分栏）
# ============================================================
def auth_page():
    init_session_state()
    load_css()
    render_background()
    render_molecule_canvas()

    col_brand, col_form = st.columns([1.15, 1], gap="small")
    with col_brand:
        render_brand_panel()
    with col_form:
        tab1, tab2 = st.tabs(["登 录", "注 册"])
        with tab1:
            username = st.text_input("用户名", key="login_user", placeholder="请输入用户名")
            password = st.text_input("密码", type="password", key="login_pwd", placeholder="请输入密码")
            if st.button("登 录", use_container_width=True, type="primary"):
                user = get_user(username)
                if user and user[2] == hash_pwd(password):
                    st.session_state.user = username
                    grant_free_uses(username)
                    st.rerun()
                else:
                    st.error("用户名或密码错误")
        with tab2:
            new_user = st.text_input("设置用户名", key="reg_user", placeholder="请设置用户名")
            new_pwd = st.text_input("设置密码", type="password", key="reg_pwd", placeholder="至少4位")
            confirm_pwd = st.text_input("确认密码", type="password", key="reg_confirm", placeholder="再次输入")
            if st.button("注 册", use_container_width=True):
                if not new_user or not new_pwd:
                    st.warning("请填写完整信息")
                elif new_pwd != confirm_pwd:
                    st.warning("两次密码不一致")
                elif len(new_pwd) < 4:
                    st.warning("密码至少4位")
                elif create_user(new_user, new_pwd):
                    st.success("注册成功，请登录")
                else:
                    st.error("用户名已存在")

        if st.button("以游客身份体验（免费 3 次）", use_container_width=True):
            st.session_state.user = "guest"
            st.session_state.guest_remaining = 3
            st.rerun()
        st.markdown(
            """
            <p class="privacy">上传文件仅在处理期间存在于服务器内存，完成或失败即释放<br>
            不存储 · 不转发 · 无人工查看</p>
            """,
            unsafe_allow_html=True,
        )

# ============================================================
# 11. 工作台
# ============================================================
def main_page():
    init_session_state()
    load_css()
    render_background()
    render_molecule_canvas()

    is_guest = st.session_state.user == "guest"
    if is_guest:
        remaining = max(st.session_state.guest_remaining, 0)
        is_permanent = st.session_state.get("guest_authorized", False)
    else:
        user = get_user(st.session_state.user)
        if user is None:
            st.error("用户不存在，请重新登录")
            st.session_state.clear()
            st.rerun()
        remaining = user[3]
        is_permanent = user[4]

    files_in = st.session_state.get("master_uploaded", False) and st.session_state.get("recipe_uploaded", False)
    archived = st.session_state.get("extraction_success", False)
    steps_html = render_steps(3 if archived else (2 if files_in else 0))

    # ---- 顶部状态栏 + 三步进度条（合并为一张卡）----
    st.markdown(
        f"""
        <div class="wb-head-card">
            <div class="work-head">
                <div class="wh-left">
                    <div class="wh-mark">配</div>
                    <div>
                        <h2>备案配方表输出系统</h2>
                        <small>配方表 → 备案标准表 · 卷宗编号 {st.session_state.archive_no}</small>
                    </div>
                </div>
                <div class="wh-right">
                    <span>经办人：{st.session_state.user}</span>
                    <span class="tag-mint">剩余 {remaining} / 3 次</span>
                    <span style="color:#6F6146;">{datetime.now().strftime('%Y年%m月%d日')}</span>
                </div>
            </div>
            {steps_html}
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_a, col_b, col_c = st.columns([5, 1, 1])
    with col_b:
        if st.button("使用码", key="master_btn", use_container_width=True):
            st.session_state.show_master_input = not st.session_state.show_master_input
    with col_c:
        if st.button("退 出", key="logout_btn", use_container_width=True):
            if is_guest:
                st.session_state.user = None
            else:
                st.session_state.clear()
                st.session_state.guest_remaining = 3
            st.query_params.clear()
            st.rerun()
    with col_a:
        st.write("")

    if st.session_state.get("show_master_input", False):
        master_code = st.text_input("请输入使用码", type="password")
        if st.button("确认解锁"):
            if master_code.strip().upper() in [c.upper() for c in MASTER_CODES]:
                if is_guest:
                    st.session_state.guest_authorized = True
                    st.success("游客授权成功")
                else:
                    add_permanent(st.session_state.user)
                    st.success("解锁成功，已获得永久授权")
                st.rerun()
            else:
                st.error("使用码无效")

    reset_suffix = st.session_state.get("reset_counter", 0)

    # ---- 模块 01 · 上传文件 ----
    with st.container(border=True, key="mod_upload"):
        st.markdown(
            '<div class="mod-head"><span class="mod-no">01</span><b>上传文件</b>'
            '<small>母表 + 配方表，支持 xlsx / xls，可设打开密码</small></div>',
            unsafe_allow_html=True,
        )
        col1, col2 = st.columns(2)
        with col1:
            render_drop_open(ICON_JAR, "母表（物料信息表）<br>需含「编码 / 编号」列 · 支持多工作表")
            master_file = st.file_uploader("母表", type=["xlsx", "xls"], key=f"master_upload_{reset_suffix}",
                                           label_visibility="collapsed")
            # 上传 / 移除后立刻重跑，让顶部进度条同步，不留一轮滞后
            if bool(master_file) != bool(st.session_state.master_uploaded):
                st.session_state.master_uploaded = bool(master_file)
                st.rerun()
        with col2:
            render_drop_open(ICON_DROPPER, "配方表（原料代码 + 配比）<br>相同代码配比自动合并")
            recipe_file = st.file_uploader("配方表", type=["xlsx", "xls"], key=f"recipe_upload_{reset_suffix}",
                                           label_visibility="collapsed")
            if bool(recipe_file) != bool(st.session_state.recipe_uploaded):
                st.session_state.recipe_uploaded = bool(recipe_file)
                st.rerun()
        colp1, colp2 = st.columns(2)
        with colp1:
            master_pwd = st.text_input("母表打开密码（如无则留空）", type="password", key="master_pwd")
        with colp2:
            recipe_pwd = st.text_input("配方表打开密码（如无则留空）", type="password", key="recipe_pwd")
        st.markdown(
            '<p class="drop-hint" style="text-align:left;">原料资料库（可选）：上传一个 zip 包，'
            '里面按原料代码命名的文件/文件夹；程序按结果表原料序号遍历捕获，未捕获的生成占位文件，'
            '输出同样打包成 zip 下载。</p>',
            unsafe_allow_html=True,
        )
        material_lib = st.file_uploader("原料资料库 zip（可选）", type=["zip"], key="material_lib")

    # ---- 模块 02 · 设置参数 ----
    with st.container(border=True, key="mod_params"):
        st.markdown(
            '<div class="mod-head"><span class="mod-no">02</span><b>设置参数</b>'
            '<small>标题将成为导出文件名</small></div>',
            unsafe_allow_html=True,
        )
        colA, colB = st.columns(2)
        with colA:
            title_text = st.text_input("表格标题（将作为文件名）", placeholder="例如：如微胶原抗皱面霜配方", key="title_text")
        with colB:
            new_material_option = st.radio("是否存在新原料？", ["否", "是"], horizontal=True)
            new_material_codes = None
            if new_material_option == "是":
                codes = st.text_input("输入新原料代码（逗号分隔）", placeholder="例如：YG001,YG002")
                if codes:
                    new_material_codes = [c.strip().upper() for c in codes.split(",") if c.strip()]

    # ---- 模块 03 · 执行提取 ----
    with st.container(border=True, key="mod_exec"):
        st.markdown(
            '<div class="mod-head"><span class="mod-no">03</span><b>执行提取</b>'
            '<small>处理在内存中完成，结束即释放</small></div>',
            unsafe_allow_html=True,
        )
        colX, colY, colZ = st.columns([3, 1, 1])
        with colX:
            if st.button("开 始 提 取", type="primary", use_container_width=True):
                if not master_file or not recipe_file:
                    st.error("请先上传母表与配方表")
                else:
                    with st.spinner("正在处理，请稍候…"):
                        success, result, material_zip, err = run_extraction(
                            master_file, recipe_file, title_text,
                            new_material_codes, master_pwd, recipe_pwd,
                            material_lib,
                        )
                    if success:
                        if is_guest:
                            st.session_state.guest_remaining -= 1
                            if is_permanent:
                                st.session_state.guest_remaining += 1
                        elif not is_permanent:
                            deduct_use(st.session_state.user)
                        st.session_state.extraction_result = result
                        st.session_state.material_zip = material_zip
                        st.session_state.result_title = title_text
                        st.session_state.extraction_success = True
                        st.rerun()
                    else:
                        st.error(result)
        with colY:
            if st.button("使用说明", use_container_width=True):
                st.session_state.show_help = not st.session_state.get("show_help", False)
        with colZ:
            if st.button("重 置", use_container_width=True):
                st.session_state.master_uploaded = False
                st.session_state.recipe_uploaded = False
                st.session_state.extraction_success = False
                st.session_state.extraction_result = None
                st.session_state.material_zip = None
                st.session_state.result_title = ""
                st.session_state.show_help = False
                st.session_state.reset_counter = st.session_state.get("reset_counter", 0) + 1
                for key in ["title_text", "master_pwd", "recipe_pwd"]:
                    if key in st.session_state:
                        del st.session_state[key]
                st.success("已重置：文件、密码、标题均已清空")
                st.rerun()

    # ---- 处理结果 ----
    if st.session_state.get("extraction_success", False):
        file_data = st.session_state.get("extraction_result")
        material_zip = st.session_state.get("material_zip")
        if isinstance(file_data, (bytes, bytearray)) and len(file_data) > 0:
            with st.container(border=True, key="mod_result"):
                st.markdown(
                    '<div class="mod-head"><span class="mod-no">04</span>'
                    '<b>处理结果</b><small>预览前 5 行 · 下载后即归档</small></div>',
                    unsafe_allow_html=True,
                )
                try:
                    preview_df = pd.read_excel(io.BytesIO(file_data), nrows=5)
                    st.dataframe(preview_df, use_container_width=True)
                except Exception:
                    pass
                st.success("提取完成，可下载归档")
                st.download_button(
                    label="下载结果 .xlsx",
                    data=file_data,
                    file_name=build_output_filename(st.session_state.get("result_title")),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                if material_zip:
                    st.markdown(
                        '<p class="drop-hint" style="text-align:left;">'
                        '原料资料输出（按原料序号命名，未捕获已生成占位文件）：</p>',
                        unsafe_allow_html=True,
                    )
                    st.download_button(
                        label="下载原料资料 .zip",
                        data=material_zip,
                        file_name=build_material_filename(st.session_state.get("result_title")),
                        mime="application/zip",
                        use_container_width=True,
                    )

    # ---- 权限检查 ----
    if not is_permanent and remaining <= 0:
        st.markdown(
            """
            <div class="module"><div class="mod-head"><span class="mod-no">·</span><b>本卷宗可用次数已用完</b></div>
            <div class="mod-pad"><p style="font-size:12.5px;color:#8A8578;line-height:1.9;">
            请注册 / 登录获取新次数，或输入使用码解锁永久授权。</p></div></div>
            """,
            unsafe_allow_html=True,
        )
        if os.path.exists("wechat_qr.png"):
            st.image("wechat_qr.png", caption="微信收款码", width=250)
        else:
            st.info("请将收款码图片命名为 wechat_qr.png 放在本程序同目录下")

    if st.session_state.get("show_help", False):
        with st.expander("使用说明", expanded=True):
            st.markdown("""
            **上传文件**：母表（需含「编码/编号」列，支持多工作表）与配方表（需含「原料代码」「配比」列）。
            **设置参数**：填写表格标题；如有新原料请标记并填写代码。
            **执行提取**：点击开始提取，相同代码配比自动合并，实际成分含量自动计算。
            **处理结果**：下载结果表格；文件仅存于内存，服务器不留副本。
            **次数**：游客免费 3 次（浏览器会话）；注册用户免费 3 次；使用码解锁永久授权。
            """)

    st.markdown(
        f"""
        <p class="muted">{APP_VERSION} · 文件仅存于内存，处理完即释放 · 元素级成分追溯，与周期表一一对应</p>
        """,
        unsafe_allow_html=True,
    )

# ============================================================
# 12. 程序入口
# ============================================================
def main():
    init_db()
    init_session_state()
    if "logout" in st.query_params:
        st.session_state.clear()
        st.query_params.clear()
        st.rerun()
    if st.session_state.user:
        main_page()
    else:
        auth_page()

if __name__ == "__main__":
    main()
