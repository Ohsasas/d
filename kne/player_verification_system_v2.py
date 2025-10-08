#!/usr/bin/env python3

"""

仮選手証システム v2.0

- Playwright依存を排除

- requests + BeautifulSoupベース

- 既存の管理者機能を統合

"""

import streamlit as st
import pandas as pd
import json
import requests
import sys
# 依存関係チェック（bs4 不足時に明示して停止）
_BS4_VERSION = None
try:
    from bs4 import BeautifulSoup  # type: ignore
    import bs4 as _bs4  # type: ignore
    _BS4_VERSION = getattr(_bs4, "__version__", "unknown")
except Exception:
    st.error(
        "依存パッケージ 'beautifulsoup4' が見つかりません。requirements.txt がデプロイで読み込まれているか確認してください。"
    )
    st.stop()
import sqlite3
import os
from datetime import datetime
import re
import unicodedata
from difflib import SequenceMatcher
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import schedule
import time
import threading

# ページ設定
st.set_page_config(
    page_title="🏀 仮選手証システム v2.0",
    page_icon="🏀",
    layout="wide"
)

# ...（以下、既存クラス・関数はそのまま）...


def main():
    """メイン関数"""

    # カスタムCSS（Google Fonts, KCBFブルー, Noto Sans JPフォント, カード・ボタン・フォームなど強化）
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@400;700&display=swap');
    :root {
        --kcbf-blue: #0057A4; /* KCBFロゴの青 */
        --navy: #23395d;
        --white: #fff;
        --gray-bg: #f4f6fa;
        --gray-border: #e2e8f0;
        --gray-text: #475569;
    }
    body, .main-header, .card, input, button, select, textarea {
        font-family: 'Noto Sans JP', 'Yu Gothic', '游ゴシック体', 'Meiryo', sans-serif !important;
        font-weight: 400;
        color: var(--gray-text);
        background: var(--gray-bg);
    }
    .main-container {
        max-width: 900px;
        margin: 0 auto;
        padding: 0 1.5rem;
    }
    .main-header {
        background: var(--kcbf-blue);
        padding: 2.5rem 1.5rem 2rem 1.5rem;
        border-radius: 18px;
        margin-bottom: 2.5rem;
        color: var(--white);
        text-align: center;
        box-shadow: 0 8px 32px rgba(30, 41, 59, 0.12);
        position: relative;
    }
    .main-header img {
        height: 72px;
        margin-bottom: 0.8rem;
        display: block;
        margin-left: auto;
        margin-right: auto;
    }
    .main-header h1 {
        margin: 0;
        font-size: 2.3rem;
        font-weight: 700;
        letter-spacing: 0.04em;
    }
    .main-header p {
        margin: 0.7rem 0 0 0;
        font-size: 1.15rem;
        opacity: 0.93;
        font-weight: 400;
    }
    .card {
        background: #fff;
        border-radius: 16px;
        box-shadow: 0 4px 20px rgba(30, 41, 59, 0.08);
        padding: 2rem 1.5rem;
        margin-bottom: 1.7rem;
        border: 1px solid var(--gray-border);
        position: relative;
    }
    .card::before {
        content: '';
        position: absolute;
        top: 0; left: 0;
        width: 5px; height: 100%;
        background: linear-gradient(180deg, var(--kcbf-blue), #0984e3 80%);
        border-radius: 16px 0 0 16px;
    }
    .stButton > button, .stForm button, button {
        background: var(--kcbf-blue);
        color: #fff;
        border: none;
        border-radius: 10px;
        padding: 0.7rem 1.7rem;
        font-weight: 600;
        font-size: 1rem;
        box-shadow: 0 2px 8px rgba(30,41,59,0.11);
        transition: background 0.2s, box-shadow 0.2s, transform 0.2s;
    }
    .stButton > button:hover, .stForm button:hover, button:hover {
        background: #23395d;
        transform: translateY(-2px) scale(1.01);
        box-shadow: 0 6px 20px rgba(30,41,59,0.17);
    }
    input, select, textarea {
        border-radius: 9px !important;
        border: 1.5px solid var(--gray-border) !important;
        font-size: 1rem !important;
        padding: 0.65rem 0.9rem !important;
        background: #f9fafb !important;
        color: #222 !important;
        margin-bottom: 0.8rem !important;
    }
    input:focus, select:focus, textarea:focus {
        border-color: var(--kcbf-blue) !important;
        box-shadow: 0 0 4px #0057A433 !important;
        outline: none !important;
    }
    h1, h2, h3 {
        font-weight: 700;
        color: var(--kcbf-blue);
        margin-top: 1.5rem;
        margin-bottom: 0.7rem;
        letter-spacing: 0.02em;
    }
    .status-badge {
        padding: 0.5rem 1.1rem;
        border-radius: 26px;
        font-size: 0.97rem;
        font-weight: 700;
        letter-spacing: 0.02em;
        box-shadow: 0 2px 7px rgba(0,0,0,0.08);
        display: inline-block;
    }
    .status-pending { background: #f1c40f; color: #fff; }
    .status-match { background: var(--kcbf-blue); color: #fff; }
    .status-error { background: #636e72; color: #fff; }
    /* Responsive */
    @media (max-width: 768px) {
        .main-header h1 { font-size: 1.3rem; }
        .main-header img { height: 48px; }
        .card { padding: 1.1rem 0.7rem; }
    }
    </style>
    """, unsafe_allow_html=True)

    # メインヘッダー：KCBFロゴ画像を追加（static/kcbf_logo.png を配置しておく想定）
    st.markdown("""
    <div class="main-header">
        <img src="static/kcbf_logo.png" alt="KCBFロゴ">
        <h1>仮選手証・スタッフ証発行システム</h1>
        <p>関東大学バスケットボール連盟 公式システム</p>
    </div>
    """, unsafe_allow_html=True)

    # ...（以下、既存のmain()ロジックはそのまま）...

if __name__ == "__main__":
    main()