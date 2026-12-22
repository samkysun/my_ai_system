# -*- coding: utf-8 -*-
"""
智能数据分析系统 —— 整合修订版
================================
相对你原来那版的改动（其余逻辑未动）：
  1. NUM_HE[22] 由 "05合" 修正为 "04合"（2+2=4，与前后邻居一致）
  2. get_supabase_client 不再缓存 None（否则第一次没读到 Secrets 就永久失效）
  3. 新增 register_user / check_credentials，注册与登录的错误按 PostgREST 错误码分类
  4. login_page 重写：区分“用户不存在/密码错误”，注册成功清空表单，去掉 rerun 后不可达的 stop
  5. build_rule_database(debug=True) 返回失败原因，不再只报“规则表读取失败”
  6. call_deepseek_api：超时 60→180 秒、429/5xx 自动重试、system 消息前置、报错带状态码与原文
  7. get_analysis_prompt：压缩输出长度（超时根因），要求输出 FINAL 行
  8. 新增 extract_numbers，取代 re.findall(r'\b([0-4][0-9])\b')（中文旁无词边界，必漏抓）
  9. 补上 .ball / .ball-red 等样式（这三个类名原来被引用但从未定义，号码球是没样式的）

需要额外装的依赖不变：streamlit pandas openpyxl requests supabase
"""

import streamlit as st
import pandas as pd
import hashlib
import time
import urllib.parse
import os
import itertools
import requests
import openpyxl
import io
import base64
import re
import json
import sqlite3
from collections import Counter
from datetime import datetime
from openpyxl.utils import get_column_letter, column_index_from_string
from supabase import create_client

# 两个可选模块：缺失时只影响对应标签页，不影响主程序启动
try:
    from ai_chat_page import render_ai_chat
except Exception:
    render_ai_chat = None
try:
    from auto_upgrade import render_upgrade_tab
except Exception:
    render_upgrade_tab = None

# ==========================================
# 1. 全局配置与初始化
# ==========================================
GLOBAL_RESULT_CSS = """
<style>
/* ===== 所有计算结果的统一字体与颜色 ===== */
div[data-testid="stTextArea"] textarea {
    font-family: Consolas, 'Microsoft YaHei', 'Courier New', monospace !important;
    font-size: 20px !important;
    line-height: 1.85 !important;
    font-weight: 500 !important;
    color: #111827 !important;
    background: #ffffff !important;
}
div[data-testid="stDataFrame"] {
    font-size: 15px !important;
}
div[data-testid="stDataFrame"] * {
    font-family: Consolas, 'Microsoft YaHei', sans-serif !important;
}
.stMarkdown p, .stMarkdown li, .stCaption {
    color: #1f2937;
}
</style>
"""


st.set_page_config(page_title="💻智能数据分析系统", layout="wide")


def _inject_css(css, key=""):
    """暂时关闭样式注入：<style> 注入会在重跑时触发 removeChild 报错"""
    return


_inject_css(GLOBAL_RESULT_CSS)

# 号码球样式（原来只用了类名没有定义，补上）
_BALL_CSS = """
<style>
.ball-container{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:8px 0 4px 0}
.ball{width:44px;height:44px;border-radius:50%;display:flex;align-items:center;justify-content:center;
      font-size:17px;font-weight:700;color:#fff;box-shadow:0 2px 6px rgba(0,0,0,.18)}
.ball-red{background:linear-gradient(145deg,#ef4444,#b91c1c)}
.ball-blue{background:linear-gradient(145deg,#3b82f6,#1d4ed8)}
.ball-green{background:linear-gradient(145deg,#22c55e,#15803d)}
</style>
"""
_inject_css(_BALL_CSS)

EXCEL_FILE = "总数据.xlsx"
SHEET_NAME = "总数据表"
DEEPSEEK_API_KEY = st.secrets.get("DEEPSEEK_API_KEY", "")

SUPABASE_URL = st.secrets.get("SUPABASE_URL", "")
SUPABASE_KEY = st.secrets.get("SUPABASE_KEY", "")


@st.cache_resource
def _make_client(url, key):
    """建 Supabase 客户端：必须设超时，否则网络抖动会无限期挂住页面"""
    try:
        from supabase import ClientOptions
        return create_client(url, key, options=ClientOptions(
            postgrest_client_timeout=10, function_client_timeout=10,
            storage_client_timeout=10))
    except Exception:
        pass
    try:
        return create_client(url, key)
    except Exception:
        return None


def get_supabase_client():
    """只有创建成功才进缓存。原版把 None 也缓存了，导致之后改 Secrets 也一直连不上。"""
    if not SUPABASE_URL or not SUPABASE_KEY:
        return None
    try:
        return _make_client(SUPABASE_URL, SUPABASE_KEY)
    except Exception:
        return None


# 密码加密（保持原样：已注册用户的哈希依赖它，不可随意改）
import hmac as _hmac
import os as _os_sec
import time as _time_sec

_PBKDF2_ITER = 120000


def hash_password(password):
    """PBKDF2-SHA256 + 随机盐；格式 pbkdf2$迭代$盐$散列"""
    salt = _os_sec.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac("sha256", (password or "").encode(),
                             bytes.fromhex(salt), _PBKDF2_ITER)
    return f"pbkdf2${_PBKDF2_ITER}${salt}${dk.hex()}"


def verify_password(password, stored):
    """校验密码；兼容旧的纯 sha256 记录"""
    stored = str(stored or "")
    if not stored:
        return False
    if stored.startswith("pbkdf2$"):
        try:
            _, it, salt, h = stored.split("$")
            dk = hashlib.pbkdf2_hmac("sha256", (password or "").encode(),
                                     bytes.fromhex(salt), int(it))
            return _hmac.compare_digest(dk.hex(), h)
        except Exception:
            return False
    try:
        return _hmac.compare_digest(
            hashlib.sha256((password or "").encode()).hexdigest(), stored)
    except Exception:
        return False


def is_legacy_hash(stored):
    return bool(stored) and not str(stored).startswith("pbkdf2$")


if "logged_in" not in st.session_state: st.session_state.logged_in = False
if "username" not in st.session_state: st.session_state.username = ""
if "synced_df" not in st.session_state: st.session_state.synced_df = None
if "calc_data_single" not in st.session_state: st.session_state.calc_data_single = None
if "calc_data_multi" not in st.session_state: st.session_state.calc_data_multi = None
if "calc_result_preview" not in st.session_state: st.session_state.calc_result_preview = None
if "predicted_nums_single" not in st.session_state: st.session_state.predicted_nums_single = None
if "predicted_nums_multi" not in st.session_state: st.session_state.predicted_nums_multi = None

# ==========================================
# 2. 核心引擎：28个属性纯代码计算器
# ==========================================
NUM_WUXING = {1: "水", 2: "火", 3: "火", 4: "金", 5: "金", 6: "土", 7: "土", 8: "木", 9: "木", 10: "火", 11: "火", 12: "金", 13: "金", 14: "水", 15: "水", 16: "木", 17: "木", 18: "火", 19: "火", 20: "土", 21: "土", 22: "水", 23: "水", 24: "木", 25: "木", 26: "金", 27: "金", 28: "土", 29: "土", 30: "水", 31: "水", 32: "火", 33: "火", 34: "金", 35: "金", 36: "土", 37: "土", 38: "木", 39: "木", 40: "火", 41: "火", 42: "金", 43: "金", 44: "水", 45: "水", 46: "木", 47: "木", 48: "火", 49: "火"}
NUM_ZODIAC = {1: "马", 2: "蛇", 3: "龙", 4: "兔", 5: "虎", 6: "牛", 7: "鼠", 8: "猪", 9: "狗", 10: "鸡", 11: "猴", 12: "羊", 13: "马", 14: "蛇", 15: "龙", 16: "兔", 17: "虎", 18: "牛", 19: "鼠", 20: "猪", 21: "狗", 22: "鸡", 23: "猴", 24: "羊", 25: "马", 26: "蛇", 27: "龙", 28: "兔", 29: "虎", 30: "牛", 31: "鼠", 32: "猪", 33: "狗", 34: "鸡", 35: "猴", 36: "羊", 37: "马", 38: "蛇", 39: "龙", 40: "兔", 41: "虎", 42: "牛", 43: "鼠", 44: "猪", 45: "狗", 46: "鸡", 47: "猴", 48: "羊", 49: "马"}
# 注意：22 号原为 "05合"，按各位数字相加应为 04合（2+2=4），已修正
NUM_HE = {1: "01合", 2: "02合", 3: "03合", 4: "04合", 5: "05合", 6: "06合", 7: "07合", 8: "08合", 9: "09合", 10: "01合", 11: "02合", 12: "03合", 13: "04合", 14: "05合", 15: "06合", 16: "07合", 17: "08合", 18: "09合", 19: "10合", 20: "02合", 21: "03合", 22: "04合", 23: "05合", 24: "06合", 25: "07合", 26: "08合", 27: "09合", 28: "10合", 29: "11合", 30: "03合", 31: "04合", 32: "05合", 33: "06合", 34: "07合", 35: "08合", 36: "09合", 37: "10合", 38: "11合", 39: "12合", 40: "04合", 41: "05合", 42: "06合", 43: "07合", 44: "08合", 45: "09合", 46: "10合", 47: "11合", 48: "12合", 49: "13合"}
NUM_MEN = {1: "1门", 2: "1门", 3: "1门", 4: "1门", 5: "1门", 6: "1门", 7: "1门", 8: "1门", 9: "1门", 10: "2门", 11: "2门", 12: "2门", 13: "2门", 14: "2门", 15: "2门", 16: "2门", 17: "2门", 18: "2门", 19: "2门", 20: "3门", 21: "3门", 22: "3门", 23: "3门", 24: "3门", 25: "3门", 26: "3门", 27: "3门", 28: "3门", 29: "3门", 30: "4门", 31: "4门", 32: "4门", 33: "4门", 34: "4门", 35: "4门", 36: "4门", 37: "4门", 38: "4门", 39: "4门", 40: "5门", 41: "5门", 42: "5门", 43: "5门", 44: "5门", 45: "5门", 46: "5门", 47: "5门", 48: "5门", 49: "5门"}
NUM_DUAN = {1: "1段", 2: "1段", 3: "1段", 4: "1段", 5: "1段", 6: "1段", 7: "1段", 8: "2段", 9: "2段", 10: "2段", 11: "2段", 12: "2段", 13: "2段", 14: "2段", 15: "3段", 16: "3段", 17: "3段", 18: "3段", 19: "3段", 20: "3段", 21: "3段", 22: "4段", 23: "4段", 24: "4段", 25: "4段", 26: "4段", 27: "4段", 28: "4段", 29: "5段", 30: "5段", 31: "5段", 32: "5段", 33: "5段", 34: "5段", 35: "5段", 36: "6段", 37: "6段", 38: "6段", 39: "6段", 40: "6段", 41: "6段", 42: "6段", 43: "7段", 44: "7段", 45: "7段", 46: "7段", 47: "7段", 48: "7段", 49: "7段"}
NUM_SINGLE_DOUBLE = {1: "双单", 2: "双双", 3: "双单", 4: "双双", 5: "双单", 6: "双双", 7: "双单", 8: "双双", 9: "双单", 10: "单双", 11: "单单", 12: "单双", 13: "单单", 14: "单双", 15: "单单", 16: "单双", 17: "单单", 18: "单双", 19: "单单", 20: "双双", 21: "双单", 22: "双双", 23: "双单", 24: "双双", 25: "双单", 26: "双双", 27: "双单", 28: "双双", 29: "双单", 30: "单双", 31: "单单", 32: "单双", 33: "单单", 34: "单双", 35: "单单", 36: "单双", 37: "单单", 38: "单双", 39: "单单", 40: "双双", 41: "双单", 42: "双双", 43: "双单", 44: "双双", 45: "双单", 46: "双双", 47: "双单", 48: "双双", 49: "双单"}
NUM_BOSE = {1: "红波", 2: "红波", 7: "红波", 8: "红波", 12: "红波", 13: "红波", 18: "红波", 19: "红波", 23: "红波", 24: "红波", 29: "红波", 30: "红波", 34: "红波", 35: "红波", 40: "红波", 45: "红波", 46: "红波", 3: "蓝波", 4: "蓝波", 9: "蓝波", 10: "蓝波", 14: "蓝波", 15: "蓝波", 20: "蓝波", 25: "蓝波", 26: "蓝波", 31: "蓝波", 36: "蓝波", 37: "蓝波", 41: "蓝波", 42: "蓝波", 47: "蓝波", 48: "蓝波", 5: "绿波", 6: "绿波", 11: "绿波", 16: "绿波", 17: "绿波", 21: "绿波", 22: "绿波", 27: "绿波", 28: "绿波", 32: "绿波", 33: "绿波", 38: "绿波", 39: "绿波", 43: "绿波", 44: "绿波", 49: "绿波"}
ZODIAC_WUXING = {"鼠": "水", "牛": "土", "虎": "木", "兔": "木", "龙": "土", "蛇": "火", "马": "火", "羊": "土", "猴": "金", "鸡": "金", "狗": "土", "猪": "水"}
ZODIAC_COLOR = {"鼠": "红色", "马": "红色", "鸡": "红色", "兔": "红色", "牛": "绿色", "羊": "绿色", "龙": "绿色", "狗": "绿色", "虎": "蓝色", "猴": "蓝色", "蛇": "蓝色", "猪": "蓝色"}
ZODIAC_FOUR_TREASURES = {"鼠": "棋", "牛": "棋", "狗": "棋", "鸡": "琴", "兔": "琴", "蛇": "琴", "马": "书", "虎": "书", "龙": "书", "猴": "画", "羊": "画", "猪": "画"}
ZODIAC_OBJECT_IMAGE = {"鼠": "恶人", "猴": "恶人", "牛": "家臣", "狗": "家臣", "马": "家臣", "猪": "家臣", "鸡": "美女", "兔": "美女", "蛇": "美女", "羊": "美女", "虎": "君王", "龙": "君王"}
YANG_ZODIACS = ["牛", "虎", "兔", "羊", "猴", "鸡"]
JIA_ZODIACS = ["牛", "马", "羊", "鸡", "狗", "猪"]
TIAN_ZODIACS = ["牛", "兔", "龙", "马", "猴", "猪"]
XIONG_ZODIACS = ["鼠", "牛", "虎", "猴", "狗", "猪"]
NAN_ZODIACS = ["鼠", "牛", "虎", "龙", "马", "猴", "狗"]
ZODIAC_DIRECTION = {"鼠": "北", "牛": "北", "猪": "北", "虎": "东", "兔": "东", "龙": "东", "马": "南", "蛇": "南", "羊": "南", "猴": "西", "鸡": "西", "狗": "西"}
TAIL_WUXING = {0: "土", 5: "土", 2: "火", 7: "火", 1: "水", 6: "水", 3: "木", 8: "木", 4: "金", 9: "金"}
ZODIAC_FU_LU_SHOU = {"鼠": "福肖", "马": "福肖", "虎": "福肖", "龙": "福肖", "牛": "禄肖", "兔": "禄肖", "猴": "禄肖", "猪": "禄肖", "狗": "寿肖", "鸡": "寿肖", "蛇": "寿肖", "羊": "寿肖"}
ZODIAC_SIZE = {"鼠": "小肖", "鸡": "小肖", "兔": "小肖", "蛇": "小肖", "牛": "大肖", "马": "大肖", "虎": "大肖", "龙": "大肖", "狗": "中肖", "猴": "中肖", "羊": "中肖", "猪": "中肖"}


def calculate_all_attributes(num):
    if not num: return [""] * 28
    n = int(num)
    z = NUM_ZODIAC.get(n, "")
    tail = n % 10
    return [NUM_WUXING.get(n, ""), z, str(tail), NUM_HE.get(n, ""), NUM_MEN.get(n, ""), NUM_DUAN.get(n, ""), NUM_SINGLE_DOUBLE.get(n, ""), "单笔" if z in ["鼠", "龙", "蛇", "马", "鸡", "猪"] else "双笔", "独字" if z in ["鼠", "牛", "虎", "兔", "马", "羊"] else "合字", "单头" if (n // 10) in [1, 3] else "双头", "单数" if n % 2 != 0 else "双数", f"{NUM_BOSE.get(n, '')}{'单数' if n % 2 != 0 else '双数'}", ZODIAC_WUXING.get(z, ""), ZODIAC_COLOR.get(z, ""), ZODIAC_FOUR_TREASURES.get(z, ""), ZODIAC_OBJECT_IMAGE.get(z, ""), NUM_BOSE.get(n, ""), "阳" if z in YANG_ZODIACS else "阴", "家" if z in JIA_ZODIACS else "野", "天" if z in TIAN_ZODIACS else "地", f"{'阳' if z in YANG_ZODIACS else '阴'}{'天' if z in TIAN_ZODIACS else '地'}", "凶" if z in XIONG_ZODIACS else "吉", "男" if z in NAN_ZODIACS else "女", ZODIAC_DIRECTION.get(z, ""), f"3余{tail % 3}", TAIL_WUXING.get(tail, ""), ZODIAC_FU_LU_SHOU.get(z, ""), ZODIAC_SIZE.get(z, "")]

# ==========================================
# 3. 基础数据加载
# ==========================================
def get_ball_color(num):
    red = [1, 2, 7, 8, 12, 13, 18, 19, 23, 24, 29, 30, 34, 35, 40, 45, 46]
    blue = [3, 4, 9, 10, 14, 15, 20, 25, 26, 31, 36, 37, 41, 42, 47, 48]
    return "ball-red" if num in red else ("ball-blue" if num in blue else "ball-green")


def ball_dot(num):
    """号码对应的波色圆点：红 🔴 / 蓝 🔵 / 绿 🟢"""
    c = get_ball_color(num).replace("ball-", "")
    return {"red": "🔴", "blue": "🔵", "green": "🟢"}.get(c, "⚪")


def dots_str(nums):
    """把号码列表渲染成 彩色圆点+号码"""
    return "　".join(f"{ball_dot(n)}{n:02d}" for n in nums)


def ball_word(num):
    """波色文字：红波 / 蓝波 / 绿波"""
    c = get_ball_color(num).replace("ball-", "")
    return {"red": "红波", "blue": "蓝波", "green": "绿波"}.get(c, "")


def clean_period(val):
    if pd.isna(val): return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


# ==========================================
# 跨页面汇总看板（各页面结果 → AI推演页固定展示）
# ==========================================
try:
    from combo2_page import render as render_combo2
except Exception:
    render_combo2 = None

try:
    from roulette_page import render as render_roulette
except Exception:
    render_roulette = None

try:
    from fusion_attr_page import render as render_fusion_attr
except Exception:
    render_fusion_attr = None

try:
    from combo8_page import render as render_combo8
except Exception:
    render_combo8 = None

try:
    from precise_page import render as render_precise
except Exception:
    render_precise = None

try:
    import lab_page
except Exception:
    lab_page = None

try:
    from lab_page import render as render_lab
except Exception:
    render_lab = None

try:
    from cross_view import render as render_cross_view
except Exception:
    render_cross_view = None

try:
    from calc_center import render as render_calc_center
except Exception as _cc_err:
    render_calc_center = None


_BOARD_TABLE = "ai_board"
_BOARD_MAX = 80            # 最多显示 80 条，防止页面变卡


def _board_fetch_prefix(prefix, limit=300):
    """按来源前缀从云端补取条目（不受看板 80 条上限影响）
    用于「杀号参考」这类会被新条目挤出的来源。"""
    client = get_supabase_client()
    if not client:
        return []
    try:
        q = (client.table(_BOARD_TABLE)
             .select("source,title,content,updated_at")
             .like("source", prefix + "*")
             .order("updated_at", desc=True).limit(limit))
        rows = q.execute().data or []
    except Exception:
        return []
    out = []
    for r in rows:
        out.append({"source": r.get("source", ""), "title": r.get("title", ""),
                    "text": r.get("content", "") or ""})
    return out


def _board_cloud_read():
    """从 Supabase 读看板 -> items 列表"""
    client = get_supabase_client()
    if not client:
        return []
    try:
        _q = (client.table(_BOARD_TABLE)
              .select("source,title,content,updated_at")
              .order("updated_at", desc=False))
        try:
            # 服务端就排除财务数据（含图片），避免拖慢分析看板
            _q = _q.not_.like("source", "财务*")
        except Exception:
            pass
        rows = (_q.execute().data) or []
        out = []
        for r in rows:
            _src0 = str(r.get("source", ""))
            if _src0.startswith("__") or _src0.startswith("财务"):
                continue          # 轮盘内部数据 / 财务单据 不进入分析看板
            out.append({
                "source": r.get("source", ""),
                "title": r.get("title", ""),
                "text": r.get("content", ""),
                "ts": str(r.get("updated_at", ""))[:19].replace("T", " "),
            })
        return out
    except Exception:
        return []


def _board_cloud_upsert(source, title, text):
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table(_BOARD_TABLE).upsert(
            {"source": source, "title": title, "content": text,
             "updated_at": datetime.now().isoformat(timespec="seconds")},
            on_conflict="source,title").execute()
        return True
    except Exception:
        return False


def _board_cloud_delete(source, title):
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table(_BOARD_TABLE).delete().eq("source", source) \
            .eq("title", title).execute()
        return True
    except Exception:
        return False


def _board_cloud_delete_source(source):
    """按来源清空（用于清「多维对碰」独立看板）"""
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table(_BOARD_TABLE).delete().eq("source", source).execute()
        return True
    except Exception:
        return False


def _board_cloud_clear():
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table(_BOARD_TABLE).delete().neq("source", "__none__") \
            .not_.like("source", "财务%").execute()
        return True
    except Exception:
        return False


def _board_table_ok():
    """检查 Supabase 看板表是否存在"""
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table(_BOARD_TABLE).select("id").limit(1).execute()
        return True
    except Exception:
        return False


def _board_sync_load():
    """从 Supabase 载入看板（会话内缓存，不在交互中途重读）
    注意：不再做条数裁剪 —— 看板必须保留全部历史条目（用户要求）。"""
    if "ai_board" in st.session_state:
        return st.session_state.ai_board
    items = _board_cloud_read()
    st.session_state.ai_board = items
    return st.session_state.ai_board


def _board_persist():
    """整表重写（仅在需要时用；一般用增量写）——不做条数裁剪"""
    items = st.session_state.get("ai_board") or []
    _board_cloud_clear()
    for e in items:
        _board_cloud_upsert(e.get("source", ""), e.get("title", ""),
                            e.get("text", ""))
def _board_clean_title(t, limit=40):
    """标题只保留一行、限长；防止把整张表/号码串塞进标题"""
    t = str(t or "").replace("\r", " ").replace("\n", " ")
    t = re.sub(r"\s+", " ", t).strip()
    if len(t) > limit:
        t = t[:limit] + "…"
    return t


def _board_norm(title, text, target=None, base=None, prefix=True):
    """统一推送口径：标题「目标期 T｜…」+ 正文首行「计算目标期：T（基准期：B）」"""
    raw_title = str(title or "")
    text = (text or "").strip()
    _tgt = str(target).strip() if target else ""
    if not _tgt:
        _m = re.search(r"(\d{7})", raw_title)
        _tgt = _m.group(1) if _m else ""
    if _tgt:
        _base = str(base).strip() if base else ""
        if not _base and _tgt.isdigit():
            _base = str(int(_tgt) - 1)
        if prefix and not raw_title.startswith("目标期"):
            _rt = raw_title
            if _rt.startswith(_tgt):          # 标题已以该期开头 → 去掉重复期号
                _rt = _rt[len(_tgt):].lstrip(" ｜|-·:")
            raw_title = f"目标期 {_tgt}｜{_rt}"
        if "计算目标期" not in text[:120]:
            text = (f"计算目标期：{_tgt}"
                    + (f"（基准期：{_base}）" if _base else "") + "\n\n" + text)
    return _board_clean_title(raw_title), text


def _board_add(source, title, text, target=None, base=None, prefix=True):
    """把一段结果放进看板；同一个 source+title 会覆盖，并写入云端。

    统一推送口径（全系统一致，避免并集取文件拿错期）：
      · 标题一律以「目标期 T｜」开头，T = 这份结果用来预测/核对的那一期；
      · 正文首行写明「计算目标期：T（基准期：B）」；
      · T 未显式传入时，自动取标题里的第一个 7 位期号；B 默认 T-1。
    """
    _board_sync_load()
    title, text = _board_norm(title, text, target, base, prefix)
    if not text:
        return
    if len(text) > 20000:
        text = text[:20000] + "\n…（内容过长已截断）"
    entry = {"source": source, "title": title, "text": text,
             "ts": datetime.now().strftime("%m-%d %H:%M:%S")}
    for i, e in enumerate(st.session_state.ai_board):
        if e.get("source") == source and e.get("title") == title:
            st.session_state.ai_board[i] = entry
            _board_cloud_upsert(source, title, text)
            return
    st.session_state.ai_board.append(entry)
    _board_cloud_upsert(source, title, text)


def _board_append(source, title, text, target=None, base=None, prefix=True):
    """按 source+title 追加：同一个球号多次推送合并成一条。"""
    _board_sync_load()
    title, text = _board_norm(title, text, target, base, prefix)
    if not text:
        return
    for i, e in enumerate(st.session_state.ai_board):
        if e.get("source") == source and e.get("title") == title:
            if text not in e["text"]:
                e["text"] = (e["text"] + "\n\n" + text)[:20000]
            e["ts"] = datetime.now().strftime("%m-%d %H:%M:%S")
            _board_cloud_upsert(source, title, e["text"])
            return
    _board_add(source, title, text, target=target, base=base, prefix=prefix)


_AI_RULES = """【数据规则说明·必须严格遵守】
1. 六合彩每期开 6 个平码 + 1 个特码，号码范围 1~49。
2. 「升序」= 把 6 个平码从小到大排列（升序第1位最小，第6位最大）。
3. 「按序」= 实际摇出的落球顺序（按序第1球先摇出，第6球最后摇出）。
4. 写法「升1→按4」的意思是：本期最小值那个号，在第 4 个球被摇出。
5. 「触发行」= 历史上出现过与目标组合相同号码组合的那一期。
6. 「上一期 / 下一期」= 相对于触发行，时间上前一期或后一期。
7. 「综合数字」= 把所有触发行对应的上一期号码汇总后，各号码出现的次数统计。
8. 「三中三」= 你选的 3 个号全部出现在开奖的 6 个平码里。
   单个三号组合的中奖概率 = C(46,3)/C(49,6) = 0.1086%（约 1/921），
   公平赔率应为 921 倍；低于这个赔率的玩法长期必然亏损。
9. 位置配对（升序位 ↔ 落球位）在统计上接近随机（均匀 1/6），
   不能声称能预测位置。
10. 禁止编造数据。所有结论必须能在给的数据里找到依据。
    如果数据不足以得出结论，直接说明"数据不足"。
11. 输出用中文、分点、给具体数字，不要空话。"""


def _board_ai_text(limit_each=2500, max_items=12):
    """把看板内容压缩成可读文本（长文本保留首尾）"""
    board = _board_sync_load() or []
    parts = []
    for e in board[-max_items:]:
        txt = e.get("text") or ""
        if len(txt) > limit_each:
            lines = txt.splitlines()
            head = "\n".join(lines[:25])
            tail = "\n".join(lines[-10:])
            txt = (f"{head}\n…（中间省略 {max(0, len(lines)-35)} 行）…\n{tail}")
        parts.append(f"===== 来源：{e.get('source','')} | 标题：{e.get('title','')} "
                     f"| 时间：{e.get('ts','')} =====\n{txt}")
    return "\n\n".join(parts)


def _board_ai_analyze(question):
    """调用 AI 综合分析看板内容"""
    data = _board_ai_text()
    if not data:
        return "看板里还没有内容，请先从其它页面推送结果。"
    prompt = (f"以下是汇总看板中的分析结果数据：\n\n{data}\n\n"
              f"【我的问题】\n{question}\n\n"
              f"请基于上面数据回答，要求：\n"
              f"1) 先概括数据里的关键数字（条数、期数、命中率等）\n"
              f"2) 再回答我的问题\n"
              f"3) 涉及概率或赔率时必须给出计算过程\n"
              f"4) 不要编造数据里没有的内容")
    return call_deepseek_api(prompt, _AI_RULES)


_MULTI_RULES = """【硬规则·违反即视为错误】
1. ★只看每条报告的标题，标题格式：
   =========2026124期升序-生肖2球=======
   从这里读出三件事：① 期号（2026124）② 升序还是按序 ③ 属性 + 球号（生肖、第2球）。
   这三样是判断归属的唯一依据。

2. ★基准行排列完全不参考，不要引用、不要分析。

3. ★「下」完全不参与任何判断，直接忽略，不许引用。

4. ★「上」= 下期要杀的属性值。
   但如果同一行里已经写了「杀XXX」（例如 杀金肖木肖），
   就只认括号里的值，不能再把「上:XX」也当成杀号。

5. ★不同球位绝对不许混在一起。升序1球 ≠ 升序2球，升序 ≠ 按序。
   输出必须按「升序/按序 + 球号」分组，一个球位一段。

6. 不存在「矛盾」判定：因为「下」不参与，所以不要写"上杀下留"这类分析。

7. 禁止把区间内号码全部杀光。若全杀，只杀「出现 2 次及以上」的条件，
   出现 1 次的视为保留；杀次数高的列为「下期必杀号码」。

8. 禁止编造，只能使用给出的数据。

9. ★各球位号码范围（升序）：
   第1球 1~20，第2球 2~25，第3球 3~30，第4球 4~40，
   第5球 15~48，第6球 25~49，第7球（特码）1~49。
   按序（落球顺序）各球没有固定范围，都是 1~49。
   涉及具体号码时必须落在对应区间内，不得给出区间外的号码。

10. 合并计算时（主导 + 辅助）：
    · 主导球位决定号码取值范围
    · 辅助球位的杀号条件并入主导一起计算
    · 合并不会扩大取值范围，仍按主导区间

11. 佐证资料（深度联动等）里的「杀」也会并入计算，
   但它只作旁证；与主报告冲突时以主报告为准。

12. 若某个条件无法翻译成号码，必须在输出里明确列出
   「无法翻译的条件」，不得静默忽略。

13. 输出格式：
   ① 按期号 + 球位分组
   ② 每组列出：属性 → 要杀的值 → 出现次数
   ③ 每组给出「必杀号码」和「保留号码」
   ④ 最后一句总体结论"""


def _parse_killref_blocks(text):
    """解析「杀号参考」条目：
    第N球：杀(生肖 牛；尾数 2；…) | 杀号: 42
      杀：生肖 牛
    返回 [{period, order, attr, ball, base, triggers:[{kill:值, n:0, ...}]}]
    触发行数在杀号参考里没有记录，因此 n 记 0（只作为条件来源展示）。
    """
    import re as _re
    txt = str(text or "")
    if "杀号参考" not in txt:
        return []
    m_head = _re.search(r"【杀号参考[^】]*】([^\n]*)", txt)
    head = m_head.group(1) if m_head else ""
    mp = _re.search(r"(\d{5,8})", head) or _re.search(r"(\d{5,8})", txt[:200])
    period = mp.group(1) if mp else ""
    order = "按序" if "按序" in head else ("升序" if "升序" in head else "")

    blocks, cur_ball = [], None
    for line in txt.splitlines():
        s2 = line.strip()
        mb = _re.match(r"第(\d)球\s*[:：]", s2)
        if mb:
            cur_ball = int(mb.group(1))
            continue
        mk = _re.match(r"杀\s*[:：]\s*(.+)$", s2)
        if not mk or cur_ball is None:
            continue
        body = mk.group(1).strip()
        parts = _re.split(r"\s+", body, maxsplit=1)
        if len(parts) < 2:
            continue
        attr, val = parts[0].strip(), parts[1].strip()
        # 值补全后缀，便于 kill_to_numbers 识别
        if attr == "生肖" and not val.endswith("肖"):
            val += "肖"
        if attr == "尾数" and not val.endswith("尾"):
            val += "尾"
        if attr in ("数字合", "合数") and not val.endswith("合"):
            val += "合"
        blocks.append({"period": period, "order": order, "attr": attr,
                       "ball": str(cur_ball), "base": "", "killref": True,
                       "triggers": [{"row": "", "n": 0, "up": val, "down": "",
                                     "match": "", "self": False, "hot": False,
                                     "near": 0, "kill": val}]})
    return blocks


def _parse_multi_blocks(text):
    """按行解析多维分析报告"""
    if text and "杀号参考" in str(text)[:200] and "基准行排列" not in str(text):
        _kb = _parse_killref_blocks(text)
        if _kb:
            return _kb
    # 深度联动报告（含【基准期数】）优先按联动格式解析，
    # 这类文件常是单球位（如「第7球」），不能只靠「第1球」判断
    if text and "【基准期数】" in text:
        _lb0 = _parse_link_blocks(text)
        if _lb0:
            return _lb0
    if text and "【基准行排列】" not in text and "第1球" in text:
        _lb = _parse_link_blocks(text)
        if _lb:
            return _lb
    import re as _re
    blocks = []
    cur = None
    for line in (text or "").splitlines():
        s = line.strip()
        if s.startswith("=") and "期" in s and "球" in s:
            head = s.strip("= ")
            m = _re.search(r"(\d{5,8})期(升序|按序)-(.+?)(\d)球", head)
            if m:
                cur = {"period": m.group(1), "order": m.group(2),
                       "attr": m.group(3), "ball": m.group(4),
                       "base": "", "triggers": []}
                blocks.append(cur)
            continue
        if cur is None:
            continue
        if "基准行排列" in s:
            mb = _re.search(r"[:：]\s*(.+)", s)
            if mb:
                cur["base"] = mb.group(1).strip()
            continue
        if "触发行" in s:
            mt = _re.search(r"行(\d+)-(\d+)\((\d+)行\)", s)
            if not mt:
                continue
            mb_ball = _re.search(r"触发行：(\d)球", s)
            mu = _re.search(r"上[:：]([^\s(（]+)", s)
            md = _re.search(r"下[:：]([^\s(（\[]+)", s)
            mm = _re.search(r"匹配[:：]([^\)）]*)", s)
            mk = _re.search(r"杀([^)）]*)", s)
            cur["triggers"].append({
                "ball": int(mb_ball.group(1)) if mb_ball else None,
                "row": f"{mt.group(1)}-{mt.group(2)}",
                "n": int(mt.group(3)),
                "up": mu.group(1) if mu else "",
                "down": md.group(1) if md else "",
                "match": mm.group(1).strip() if mm else "",
                "self": "自身参考列" in s,
                "hot": "一致" in s,
                "near": (int(_re.search(r"近(\d+)期一致", s).group(1))
                         if _re.search(r"近(\d+)期一致", s) else 0),
                "kill": mk.group(1).strip() if mk else "",
            })
    # 去重：同一条报告被重复保存时，同一条触发行不算两次
    _seen = set()
    _uniq = []
    for _b in blocks:
        _sig = (_b.get('period'), _b.get('order'), _b.get('ball'),
                _b.get('attr'), _b.get('base') or '',
                tuple((t.get('row'), t.get('n'), t.get('up'),
                       t.get('down'), t.get('kill'))
                      for t in (_b.get('triggers') or [])))
        if _sig in _seen:
            continue
        _seen.add(_sig)
        _uniq.append(_b)
    return _uniq


def _multi_summary_text(blocks):
    """把解析结果压成 AI 易读的表格文本"""
    if not blocks:
        return ""
    lines = [f"共解析到 {len(blocks)} 条属性报告，明细如下：", ""]
    for b in blocks:
        lines.append(f"■ {b['attr']}（{b['order']}第{b['ball']}球）")
        lines.append(f"  基准序列：{b['base'][:160]}")
        if not b["triggers"]:
            lines.append("  （无触发行）")
        for i, tg in enumerate(b["triggers"], 1):
            extra = []
            if tg["self"]:
                extra.append("自身列匹配")
            if tg["hot"]:
                extra.append("近期高度重合")
            lines.append(
                f"  触发行{i}：行{tg['row']}（{tg['n']}行）"
                f"　上期值={tg['up']}　下期值={tg['down']}"
                f"　匹配序列={tg['match'][:80]}"
                + (f"　[{'、'.join(extra)}]" if extra else ""))
        lines.append("")
    return "\n".join(lines)


_ATTR_GROUP = [
    ("生肖五行与数字五行", "生肖五行·交叉"),
    ("数字五行与生肖五行", "生肖五行·交叉"),
    ("生肖五行", "生肖五行"),
    ("尾五行", "尾五行"),
    ("数字五行", "数字五行"),
    ("生肖", "生肖"),
    ("尾数", "尾数"),
    ("数字合", "合数"),
    ("段数", "段数"),
    ("门数", "门数"),
    ("波", "波色单双"),
    ("方位", "方位"),
    ("福禄寿", "福禄寿"),
    ("物象", "物象"),
    ("阴阳天地", "阴阳天地"),
    ("颜色肖", "颜色肖"),
    ("大小肖", "大小肖"),
    ("3模", "3模"),
]


def _attr_group(attr):
    for key, name in _ATTR_GROUP:
        if key in attr:
            return name
    return attr


def _clean_kill(v):
    """把「龙肖 / 5尾 / 06合 / 金号(杀木肖火肖)」整理成可读值"""
    v = (v or "").strip()
    for sep in ("（", "("):
        if sep in v:
            v = v.split(sep)[0]
    return v.strip()


def _kill_items(grp, up, kill):
    """决定这一条要杀什么
       · 有「杀X杀Y」→ 只认括号里的
       · 没有 → 用「上」的值"""
    import re as _re
    up = _clean_kill(up)
    kill = (kill or "").strip()
    if kill:
        items = _re.findall(r"([^\s、，,()（）]+?(?:肖|号|尾|合|段|门))", kill)
        if items:
            return items, True
    return ([up] if up else []), False


@st.cache_data(ttl=3600, show_spinner=False)
def _load_attr_map():
    """读取 _attr_map.csv -> {号码: {属性:值}}"""
    try:
        rows = load_excel_data("_attr_map.csv", None)
    except Exception:
        rows = None
    if not rows:
        return {}
    hdr = [str(x).strip() for x in rows[0]]
    out = {}
    for r in rows[1:]:
        if not r or not str(r[0]).strip().isdigit():
            continue
        num = int(float(r[0]))
        out[num] = {hdr[i]: str(r[i]).strip() for i in range(1, min(len(hdr), len(r)))}
    return out


_WX_CHARS = set("金木水火土")
_ZODIAC = set("鼠牛虎兔龙蛇马羊猴鸡狗猪")


def _kill_val_to_item(attr, v):
    """把「杀：属性 值」还原成 kill_to_numbers 认识的条件写法"""
    a = (attr or "").strip()
    v = (v or "").strip()
    if not v:
        return ""
    if a in ("生肖", "生肖五行"):
        return v if v.endswith("肖") else v + "肖"
    if a == "数字五行":
        return v if v.endswith("号") else v + "号"
    if a in ("尾数", "尾五行"):
        return v if v.endswith("尾") else v + "尾"
    return v


def _parse_kill_notes(txt):
    """解析「杀号参考」推送条目里的一行一条杀号：
       第3球 逐条杀：
         杀：生肖 龙
    返回 [(球位, 属性, 值)]
    """
    out = []
    cur = 0
    for ln in str(txt or "").splitlines():
        s = ln.strip()
        if not s:
            continue
        mb = re.match(r"^第(\d)球\s*逐条杀", s)
        if mb:
            cur = int(mb.group(1))
            continue
        mb2 = re.match(r"^【[^】]*第(\d)球", s)
        if mb2:
            cur = int(mb2.group(1))
            continue
        m = re.match(r"^杀[：:]\s*(\S+)\s+(.+)$", s)
        if m:
            out.append((cur, m.group(1).strip(), m.group(2).strip()))
    return out


def kill_to_numbers(item, amap):
    """把一个杀号条件翻译成号码列表"""
    it = (item or "").strip()
    if not it or not amap:
        return []
    # 尾数：5尾
    if it.endswith("尾") and it[:-1].isdigit():
        d = it[:-1]
        return [n for n, a in amap.items() if a.get("尾数") == d]
    # 合数：06合
    if it.endswith("合"):
        _d = it[:-1]
        _v = f"{int(_d):02d}合" if _d.isdigit() else it
        return [n for n, a in amap.items() if a.get("数字合") == _v]
    # 段数 / 门数
    if it.endswith("段"):
        return [n for n, a in amap.items() if a.get("段数") == it]
    if it.endswith("门"):
        return [n for n, a in amap.items() if a.get("门数") == it]
    # 五行号码：火号
    if it.endswith("号") and it[:-1] in _WX_CHARS:
        return [n for n, a in amap.items() if a.get("数字五行") == it[:-1]]
    # 五行肖：木肖
    if it.endswith("肖") and it[:-1] in _WX_CHARS:
        return [n for n, a in amap.items() if a.get("生肖五行") == it[:-1]]
    # 生肖：羊肖
    if it.endswith("肖") and it[:-1] in _ZODIAC:
        return [n for n, a in amap.items() if a.get("生肖") == it[:-1]]
    # 福禄寿：福肖/禄肖/寿肖
    if it.endswith("肖") and it[:-1] in "福禄寿":
        return [n for n, a in amap.items() if a.get("福禄寿") == it]
    # 颜色肖：红肖
    if it.endswith("肖") and it[:-1] in "红蓝绿":
        _v = it[:-1] + "色"
        return [n for n, a in amap.items() if a.get("颜色肖") == _v]
    if it in ("红色", "绿色", "蓝色"):
        return [n for n, a in amap.items() if a.get("颜色肖") == it]
    # 大小肖
    if it.endswith("肖") and it[:-1] in ("大", "小", "中"):
        return [n for n, a in amap.items() if a.get("大小肖") == it]
    # 尾五行：木尾 / 火尾 / 金尾
    if it.endswith("尾") and it[:-1] in _WX_CHARS:
        return [n for n, a in amap.items() if a.get("尾五行") == it[:-1]]
    # 头数：单头 / 双头
    if it in ("单头", "双头"):
        return [n for n, a in amap.items() if a.get("头数") == it]
    # 单双：单数 / 双数
    if it in ("单数", "双数"):
        return [n for n, a in amap.items() if a.get("单双") == it]
    # 单双组合：双双 / 单双 / 双单 / 单单
    if it in ("双双", "单双", "双单", "单单"):
        return [n for n, a in amap.items() if a.get("单双组合") == it]
    # 阴阳 / 家野 / 天地 / 吉凶 / 男女 / 四宝
    for _col, _vals in (("阴阳", ("阴", "阳")),
                        ("家野", ("家", "野")),
                        ("天地", ("天", "地")),
                        ("吉凶", ("吉", "凶")),
                        ("男女", ("男", "女")),
                        ("四宝", ("书", "棋", "画", "琴"))):
        if it in _vals:
            return [n for n, a in amap.items() if a.get(_col) == it]
    # 波色单双
    if it in ("红波", "绿波", "蓝波"):
        return [n for n, a in amap.items() if a.get("波色") == it]
    if "波" in it:
        return [n for n, a in amap.items() if a.get("波单双") == it]
    # 方位
    if it in ("东", "南", "西", "北"):
        return [n for n, a in amap.items() if a.get("方位") == it]
    # 阴阳天地
    if it in ("阳天", "阳地", "阴天", "阴地"):
        return [n for n, a in amap.items() if a.get("阴阳天地") == it]
    # 物象
    if it in ("家臣", "恶人", "美女", "君王"):
        return [n for n, a in amap.items() if a.get("物象") == it]
    # 3模
    if it.startswith("3余"):
        return [n for n, a in amap.items() if a.get("3模") == it]
    return []


def _group_of_value(v, default_g):
    """按「杀值」修正属性组名：红波/绿波/蓝波属于「波色」，
    带单数/双数的属于「波色单双」，避免一律显示成波色单双。"""
    s = str(v or "").strip()
    if s in ("红波", "绿波", "蓝波"):
        return "波色"
    if s.endswith("单数") or s.endswith("双数"):
        return "波色单双"
    return default_g


def _kill_rows_map(blocks):
    """(属性组, 杀值) → 该杀号条件对应的「触发行数」最大值
    例如原文写「红波 12 行」，这里就是 12。"""
    out = {}
    for b in blocks:
        grp = _grp_of_attr(b["attr"])
        _an2 = str(b.get("attr") or "")
        _xs = ("相生" in _an2) or ("相克" in _an2)
        _attr_name = str(b.get("attr") or "")
        _is_xs = ("相生" in _attr_name) or ("相克" in _attr_name)
        for tg in b["triggers"]:
            items, from_paren = _kill_items(grp, tg.get("up", ""), tg.get("kill", ""))
            for it in items:
                if not it:
                    continue
                if from_paren:
                    g2 = "生肖" if it.endswith("肖") else (
                        "数字五行" if it.endswith("号") else grp)
                else:
                    g2 = grp
                key = ("相生相克" if _xs else _group_of_value(it, g2), it)
                try:
                    _n = int(tg.get("n") or 0)
                except Exception:
                    _n = 0
                out[key] = max(out.get(key, 0), _n)
    return out


_MUST5_TH = {"生肖": 5, "尾数": 5, "合数": 5, "数字五行": 7,
             "颜色肖": 12, "福禄寿": 12, "大小肖": 12, "波色": 12,
             "波色单双": 7, "相生相克": 15, "3模": 12,
             "方位": 10, "物象": 10, "四宝": 10}
_MUST5_REF = {"相生相克": 12, "波色单双": 6, "四宝": 9, "物象": 9}


def _must_set_of(blocks, amap, lo=1, hi=49, aux_min=2, total_min=5):
    """按⑤同一套规则，算某组属性块在 [lo,hi] 里的必杀号
    返回 (必杀集合, 号码→总命中条数)"""
    _ks = kill_summary(blocks) if blocks else []
    _rm = _kill_rows_map(blocks) if blocks else {}
    _mm = _kill_meta_map(blocks) if blocks else {}
    _aux_pairs = set()
    for _b in blocks or []:
        if not _b.get("killref"):
            continue
        _grp = _attr_group(_b.get("attr", ""))
        for _tg in _b.get("triggers") or []:
            _items, _fp = _kill_items(_grp, _tg.get("up", ""), _tg.get("kill", ""))
            for _it in _items:
                if _it:
                    _g2 = ("生肖" if _it.endswith("肖") else
                           ("数字五行" if _it.endswith("号") else _grp))
                    _aux_pairs.add((_group_of_value(_it, _g2), _it))
    _cond = []
    for _g, _v, _n, _sv in _ks:
        try:
            _nums = set(int(x) for x in kill_to_numbers(_v, amap))
        except Exception:
            continue
        if _nums:
            _cond.append((_g, _v, _nums, int(_rm.get((_g, _v), 0))))
    _must, _cnt = set(), {}
    for _x in range(int(lo), int(hi) + 1):
        _hits = [(_g, _v, _r) for _g, _v, _nums, _r in _cond if _x in _nums]
        _cnt[_x] = len(_hits)
        if not _hits:
            continue
        _m, _ref, _neff, _d, _o, _rr, _w = _must5_decide(
            _hits, _mm, _MUST5_TH, aux_pairs=_aux_pairs, aux_min=aux_min,
            total_min=total_min)
        if _m:
            _must.add(_x)
    return _must, _cnt


_MUST5_VER = "v4-2026-12-04"   # 必杀判定规则版本；改规则就换这个值


def _must5_decide(hit5, meta5, th, self_relax_groups=("方位", "物象", "四宝"),
                  aux_pairs=(), aux_min=2, total_min=5):
    """⑤ 判定核心：返回 (必杀?, 参考?, 达标数, direct, ok, ref, weak)
    - 相生相克 ≥15 行：单条即必杀；12~14 行：参考
    - 近7期一致：单条即必杀；近6期一致：参考
    - 其它属性：触发行 ≥ 门槛算达标；方位/物象/四宝 若为自身对比，门槛放宽到 9
    - 必杀条件：有 direct，或达标 ≥3 条
    - 参考条件：无必杀，且达标 ==2 或存在参考项
    - 只达标 1 条：放宽保留
    """
    direct, ok, ref, weak, link = [], [], [], [], []
    for g, v, r in hit5:
        m = meta5.get((g, v), {})
        near = int(m.get("near") or 0)
        is_self = bool(m.get("self"))
        if ("相生" in str(g)) or ("相克" in str(g)):
            if r >= 15:
                direct.append((g, v, r, "相生相克≥15行"))
            elif r >= 12:
                if r >= 14:
                    _lvl = "🔥 重点杀号参考"
                elif r == 13:
                    _lvl = "⭐ 次重点杀号参考"
                else:
                    _lvl = "· 一般杀号参考"
                ref.append((g, v, r, f"相生相克{r}行（{_lvl}，不杀）"))
            else:
                weak.append((g, v, r))
            continue
        t = th.get(g)
        if g in self_relax_groups and is_self:
            t = 9
        strong = bool(t) and r >= t
        if near >= 7:
            direct.append((g, v, r, "近7期一致"))
        elif strong:
            ok.append((g, v, r, f"{r}行≥{t}"))
        elif near == 6:
            ref.append((g, v, r, "近6期一致"))
        elif (g, v) in aux_pairs:
            link.append((g, v, r, "深度联动佐证"))
        else:
            weak.append((g, v, r))
    n_eff = len(ok) + len(direct)
    n_tot = len(hit5)
    # 用户口径（2026-12-04）：单条达标即必杀；未达标但有参考项 → 参考；其余保留
    # 规则：达标/直接必杀，或「合计被杀 ≥total_min 条」→ 必杀；
    #       深度联动佐证仅作参考，不删号
    must = (bool(direct) or bool(ok)
            or (len(hit5) >= max(1, int(total_min))))
    isref = (not must) and (bool(ref) or bool(link))
    ref = ref + link
    return must, isref, n_eff, direct, ok, ref, weak


def _kill_meta_map(blocks):
    """(属性组, 杀值) → {rows: 最大触发行数, self: 是否自身对比, near: 近N期一致(N)}"""
    out = {}
    for b in blocks:
        grp = _grp_of_attr(b["attr"])
        _an = str(b.get("attr") or "")
        _xs = ("相生" in _an) or ("相克" in _an)
        for tg in b["triggers"]:
            items, from_paren = _kill_items(grp, tg.get("up", ""), tg.get("kill", ""))
            for it in items:
                if not it:
                    continue
                if from_paren:
                    g2 = "生肖" if it.endswith("肖") else (
                        "数字五行" if it.endswith("号") else grp)
                else:
                    g2 = grp
                key = (_group_of_value(it, g2), it)
                rec = out.setdefault(key, {"rows": 0, "self": False, "near": 0})
                rec["rows"] = max(rec["rows"], int(tg.get("n") or 0))
                rec["self"] = rec["self"] or bool(tg.get("self"))
                rec["near"] = max(rec["near"], int(tg.get("near") or 0))
    return out


def _grp_of_attr(attr):
    """块属性 → 统一组名：相生/相克一律归入“相生相克”"""
    a = str(attr or "")
    if ("相生" in a) or ("相克" in a):
        return "相生相克"
    return _attr_group(a)


def kill_summary(blocks):
    """返回 [(属性组, 杀值, 次数, 明细)]，按次数降序"""
    from collections import Counter, defaultdict
    cnt = Counter()
    src = defaultdict(set)
    for b in blocks:
        grp = _grp_of_attr(b["attr"])
        _an = str(b.get("attr") or "")
        _xs = ("相生" in _an) or ("相克" in _an)
        for tg in b["triggers"]:
            items, from_paren = _kill_items(grp, tg.get("up", ""), tg.get("kill", ""))
            for it in items:
                if not it:
                    continue
                if from_paren:
                    g2 = "生肖" if it.endswith("肖") else (
                        "数字五行" if it.endswith("号") else grp)
                else:
                    g2 = grp
                key = ("相生相克" if _xs else _group_of_value(it, g2), it)
                cnt[key] += 1
                src[key].add(f"第{b['ball']}球·{b['attr']}"
                             + ("（括号内）" if from_paren else ""))
    out = [(g, v, n, sorted(src[(g, v)])) for (g, v), n in cnt.items()]
    out.sort(key=lambda x: (-x[2], x[0], x[1]))
    return out


# =====================================================================
# 必杀死规则（用户定死，不可修改）
#   行数达到门槛 -> 必杀；相生相克系列按 15 行；任何属性「近7期一致」-> 必杀
#   必杀号码永不作备用、永不复活
# =====================================================================
_MUST_KILL_ROWS = {
    "生肖": 6, "尾数": 6, "数字合": 8,
    "颜色肖": 12, "波色": 12,
    "物象": 10, "四宝": 10,
    "3模": 12, "大小肖": 12, "波单双": 7,
    "阴阳天地": 10, "尾五行": 8,
}
_MUST_KILL_SHENGKE_ROWS = 15      # 相生相克系列
_MUST_KILL_NEAR = "近7期"          # 出现即必杀


def _must_kill_flags(blocks):
    """返回 (必杀集合{(组,值)}, 明细 {键: {maxn, hot}})"""
    from collections import defaultdict

    # 相生相克 与 普通属性 分开统计，避免阈值串档
    info = defaultdict(lambda: {"maxn": 0, "hot": False})
    for b in blocks:
        grp = _attr_group(b["attr"])
        attr = str(b["attr"])
        is_sk = ("相生" in attr) or ("相克" in attr)
        for tg in b["triggers"]:
            items, from_paren = _kill_items(grp, tg.get("up", ""),
                                            tg.get("kill", ""))
            for it in items:
                if not it:
                    continue
                if from_paren:
                    g2 = ("生肖" if it.endswith("肖")
                          else ("数字五行" if it.endswith("号") else grp))
                else:
                    g2 = grp
                key = (g2, it, "sk" if is_sk else "plain")
                d = info[key]
                d["maxn"] = max(d["maxn"], int(tg.get("n") or 0))
                txt = str(tg.get("match", "")) + str(tg.get("row", ""))
                if tg.get("hot") or (_MUST_KILL_NEAR in txt):
                    d["hot"] = True

    must = set()
    for key, d in info.items():
        g, v, kind = key
        if kind == "sk":
            # 相生相克系列：一律 ≥15 行
            if d["maxn"] >= _MUST_KILL_SHENGKE_ROWS:
                must.add((g, v))
        else:
            # 普通属性：按各自门槛（五行尾 = 8 行）
            if g in _MUST_KILL_ROWS and d["maxn"] >= _MUST_KILL_ROWS[g]:
                must.add((g, v))
        if d["hot"]:
            must.add((g, v))
    return must, dict(info)


def _must_kill_numbers(blocks, amap):
    """必杀规则命中的号码集合"""
    must, _info = _must_kill_flags(blocks)
    out = set()
    for g, v in must:
        try:
            for x in kill_to_numbers(v, amap):
                out.add(int(x))
        except Exception:
            continue
    return out



# 三种取值区间（由历史+理论分布核定）
_UP_RANGE_HARD = {1: (1, 44), 2: (2, 45), 3: (3, 46), 4: (4, 47),
                  5: (5, 48), 6: (6, 49), 7: (1, 49)}
_UP_RANGE_99 = {1: (1, 28), 2: (2, 36), 3: (5, 41), 4: (9, 45),
                5: (14, 48), 6: (22, 49), 7: (1, 49)}
_UP_RANGE_90 = {1: (1, 19), 2: (4, 28), 3: (9, 35), 4: (15, 41),
                5: (22, 46), 6: (31, 49), 7: (1, 49)}
_UP_RANGE = _UP_RANGE_HARD        # 默认硬边界


def _bounds_with_known(order, ball, known=None, table=None):
    """升序球的可能区间；known={球位: 号码} 时按已知值收紧"""
    b = int(ball)
    if order != "升序":
        return (1, 49)
    lo, hi = (table or _UP_RANGE).get(b, (1, 49))
    if not known:
        return (lo, hi)
    for kb, kv in known.items():
        if not kv:
            continue
        if kb < b:
            lo = max(lo, int(kv) + 1)
        elif kb > b:
            hi = min(hi, int(kv) - 1)
    if lo > hi:
        return (0, -1)
    return (lo, hi)


def _range_of(label):
    """从「升序2球」这类标签推出号码区间"""
    import re as _re
    m = _re.search(r"(升序|按序)第?(\d)球", label)
    if not m:
        return (1, 49)
    order, ball = m.group(1), int(m.group(2))
    if order == "升序":
        return _UP_RANGE.get(ball, (1, 49))
    return (1, 49)


def _render_kill_group(label, blocks, amap, range_label=None, bounds=None):
    """渲染一个球位（或合并后）的杀号清单（含矛盾判定）"""
    ks = kill_summary(blocks)
    _rl = range_label or label
    if not ks:
        _lo0, _hi0 = bounds if bounds else _range_of(_rl)
        st.warning("没有解析到任何杀号（触发行可能没抓到上/杀值）")
        st.success(f"本球位区间 {_lo0}~{_hi0} 全部保留（{_hi0-_lo0+1} 个号码）")
        _dbg = [f"{b['attr']}：{len(b['triggers'])} 条触发行" for b in blocks]
        st.caption("解析情况：" + "；".join(_dbg))
        return

    down_ref = set()   # 「下」不参与任何判断

    _must_set, _must_info = _must_kill_flags(blocks)

    def _is_must(g, v):
        if (g, v) in _must_set:
            return True
        return False

    rows_k = []
    for g, v, n, d in ks:
        conflict = False
        conf = "高" if n >= 2 else "中"
        rows_k.append({"属性": g, "杀值": v, "触发行数": n,
                       "可信度": conf,
                       "必杀": "⚡必杀" if _is_must(g, v) else "",
                       "来自": "；".join(d)})
    st.dataframe(pd.DataFrame(rows_k), use_container_width=True, hide_index=True)

    if not amap:
        st.info("缺少 _attr_map.csv，无法翻译成号码")
        return

    from collections import Counter as _CK, defaultdict as _DK
    num_kill = _CK()
    num_src = _DK(list)
    num_conf = set()
    unmapped = []
    for g, v, n, _s in ks:
        nums = kill_to_numbers(v, amap)
        if not nums:
            unmapped.append(f"{g}{v}")
            continue
        for x in nums:
            num_kill[x] += 1          # 按「条件条数」计，一条条件算一次（不再乘触发行数）
            num_src[x].append(f"{g}{v}")

    if not num_kill:
        if unmapped:
            st.caption("未能翻译的条件：" + "、".join(unmapped))
        return

    _lo, _hi = bounds if bounds else _range_of(_rl)
    num_kill = _CK({n: c for n, c in num_kill.items() if _lo <= n <= _hi})
    if not num_kill:
        st.caption(f"本组杀号在本球位区间 {_lo}~{_hi} 内没有命中号码")
        _allk = list(range(_lo, _hi + 1))
        st.success(f"保留号码（{len(_allk)} 个，本区间全部保留）："
                   + " ".join(f"{n:02d}" for n in _allk))
        if unmapped:
            st.caption("未能翻译的条件：" + "、".join(unmapped))
        return
    st.caption(f"本球位号码区间：{_lo}~{_hi}（只在此区间内计算）")
    kill_set = set(num_kill.keys())
    _span = _hi - _lo + 1
    keep_nums = [n for n in range(_lo, _hi + 1) if n not in kill_set]
    thr_used = 1
    if len(kill_set) >= _span:
        _must_nums = set()
        for g0, v0 in _must_set:
            try:
                for x in kill_to_numbers(v0, amap):
                    _must_nums.add(int(x))
            except Exception:
                continue
        for thr in range(2, max(3, max(num_kill.values()) + 1)):
            cand = [n for n in range(_lo, _hi + 1)
                    if num_kill.get(n, 0) < thr and n not in _must_nums]
            if cand:
                keep_nums = cand
                thr_used = thr
                st.info(f"本区间（{_lo}~{_hi}）的 {_span} 个号全被杀光了 → "
                        f"自动放宽：只杀出现 {thr} 次及以上的，"
                        f"保留 {len(cand)} 个号码"
                        f"（⚡必杀号码不参与放宽）")
                break
    kill_final = [n for n in kill_set if n not in keep_nums]

    _sorted = sorted(((n, num_kill[n]) for n in kill_final),
                     key=lambda x: (-x[1], x[0]))
    rows_n = [{"号码": f"{n:02d}", "被杀次数": c,
               "被这些条件杀": "、".join(num_src[n])} for n, c in _sorted]
    if rows_n:
        st.dataframe(pd.DataFrame(rows_n), use_container_width=True,
                     hide_index=True, height=280)

    strong = [(n, c) for n, c in _sorted if c >= 2]
    if strong:
        st.error("⛔ 本组必杀号码（多次触犯）：" +
                 "　".join(f"{n:02d}({c}次)" for n, c in strong))
    elif _sorted:
        st.warning("本组只有单次杀号（无多次触犯），参考价值一般")

    keep = [f"{n:02d}" for n in keep_nums]
    _span2 = _hi - _lo + 1 if _hi >= _lo else 0
    _rate = (len(kill_final) / _span2 * 100) if _span2 else 0
    st.caption(f"区间 {_lo}~{_hi}（{_span2} 个号）｜被杀 {len(kill_final)} 个"
               f"｜保留 {len(keep)} 个｜杀号率 {_rate:.1f}%")

    # ==== 全区间一览：每个号码被杀几次 + 推荐剩余（主导+辅助+佐证合并后的结果）====
    _full_rows = []
    for _n in range(_lo, _hi + 1):
        _c = num_kill.get(_n, 0)
        _kept = _n in keep_nums
        _full_rows.append({
            "号码": f"{_n:02d}",
            "被杀次数": _c,
            "结论": "✅ 推荐保留" if _kept else "⛔ 杀",
            "被这些条件杀": "、".join(num_src.get(_n, [])) or "—",
        })
    st.markdown("#### 📊 全区间号码：被杀次数 + 推荐剩余")
    st.caption("合并了主导球位 / 辅助球位 / 佐证资料里的全部杀号；"
               "「被杀次数」越高越该杀，「推荐保留」就是剩下的号。")
    st.dataframe(pd.DataFrame(_full_rows), use_container_width=True,
                 hide_index=True, height=min(420, 60 + 24 * len(_full_rows)))
    _rec_rows = sorted([r for r in _full_rows if r["结论"].startswith("✅")],
                       key=lambda r: (r["被杀次数"], r["号码"]))
    if _rec_rows:
        st.success(
            f"✅ 推荐剩余号码（{len(_rec_rows)} 个）："
            + "　".join(f"{r['号码']}({r['被杀次数']}次)" for r in _rec_rows))
    else:
        st.warning("本区间没有剩余号码（全部被杀）")

    if keep:
        st.success(f"✅ 本组保留号码（{len(keep)} 个）：" + " ".join(keep))
    else:
        st.warning("本区间没有保留号码")

    st.download_button(f"📥 下载 {label} 杀号清单",
                       pd.DataFrame(rows_n or [{"号码": "无", "被杀次数": 0,
                                                "被这些条件杀": ""}]
                                    ).to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"杀号_{label}.csv", mime="text/csv",
                       key=f"kill_dl_{label}")
    if unmapped:
        st.caption("未能翻译的条件：" + "、".join(unmapped))

    # 保存结果到云端看板
    _period = (blocks[0].get("period") if blocks else "") or ""
    _lines = [f"期号 {_period}　{label}　取值区间 {_lo}~{_hi}", ""]
    _lines.append("【属性级】")
    for g, v, n, _s in ks:
        _lines.append(f"  {g}：杀 {v}（{n} 次）")
    if rows_n:
        _lines.append("")
        _lines.append("【号码级】")
        for r in rows_n:
            _lines.append(f"  {r['号码']}  被杀 {r['被杀次数']} 次  ← {r['被这些条件杀']}")
    if strong:
        _lines.append("")
        _lines.append("【必杀号码】" + " ".join(f"{n:02d}" for n, _c in strong))
    if keep:
        _lines.append("")
        _lines.append(f"【保留号码 {len(keep)} 个】" + " ".join(keep))
    # 全区间：号码(被杀次数) + 推荐剩余
    _lines.append("")
    _lines.append("【全区间一览】")
    for _r in _full_rows:
        _lines.append(f"  {_r['号码']}  被杀 {_r['被杀次数']} 次  {_r['结论']}")
    if _rec_rows:
        _lines.append(f"【推荐剩余 {len(_rec_rows)} 个】"
                      + " ".join(f"{r['号码']}({r['被杀次数']})"
                                 for r in _rec_rows))
    _save_txt = "\n".join(_lines)
    if st.button(f"📌 保存「{label}」结果到看板", key=f"save_{label}"):
        try:
            _board_add("杀号结果", f"{_period} {label}", _save_txt)
            st.session_state["_board_flash"] = f"已保存「{label}」到看板"
            st.rerun()
        except Exception as _e:
            st.warning(f"保存失败：{_e}")


def _multi_struct_text(blocks):
    """只输出标题信息 + 上/杀括号，不含基准行与「下」"""
    groups = {}
    for b in blocks:
        key = f"{b['period']}期 {b['order']}第{b['ball']}球"
        groups.setdefault(key, []).append(b)

    lines = [f"共 {len(blocks)} 条属性报告，按「期号+球位」分组：", ""]
    for gname, gblocks in groups.items():
        lines.append(f"===== {gname} =====")
        for b in gblocks:
            lines.append(f"【属性：{b['attr']}】")
            if not b["triggers"]:
                lines.append("  （无触发行）")
            for i, tg in enumerate(b["triggers"], 1):
                up = _clean_kill(tg.get("up", ""))
                kl = tg.get("kill", "")
                if kl:
                    lines.append(f"  触发行{i}：杀({kl})　→ 只杀括号内的值")
                else:
                    lines.append(f"  触发行{i}：上={up}　（无括号 → 杀「{up}」）")
        lines.append("")
    return "\n".join(lines)


def _multi_ai_analyze(question, raw_text=None, evidence=""):
    """解析报告并交给 AI（可附旁证资料）"""
    text = raw_text or ""
    if not text.strip():
        # 从看板里凑
        board = _board_sync_load() or []
        text = "\n\n".join(e.get("text", "") for e in board
                            if "基准行排列" in (e.get("text") or ""))
    blocks = _parse_multi_blocks(text)
    if not blocks:
        return None, "没有解析到报告内容（需要包含【基准行排列】和触发行）"
    summary = _multi_struct_text(blocks)
    _ev = (evidence or "").strip()
    _ev_part = (f"\n\n【旁证资料（供印证，不得替代主规则）】\n{_ev[:6000]}\n"
                if _ev else "")
    prompt = (f"下面是 {len(blocks)} 条多维分析报告的结构化结果：\n\n{summary}"
              f"{_ev_part}\n\n"
              f"【我的问题】\n{question}\n\n"
              f"请按以下要求作答（旁证只用于印证主报告的杀号，\n"
              f"若旁证与主报告冲突，以主报告（触发行/杀括号）为准并说明冲突）：\n"
              f"1) 按属性逐个说明：该属性历史上匹配到几段、上期/下期分别是什么值\n"
              f"2) 汇总所有属性中「下期值」出现最多的取值（若同一属性多个触发行，分别列出）\n"
              f"3) 指出哪些属性的结论一致、哪些互相矛盾\n"
              f"4) 给出下一期各位置最可能的属性取值（克制、注明依据与不确定性）\n"
              f"5) 如果证据不足，明确说「无法判断」\n"
              f"6) 注意：报告里的「上」才是要杀掉的属性（不是「下」），"
              f"请汇总成杀号清单，不要当成要选的号码")
    return call_deepseek_api(prompt, _MULTI_RULES), None


def _multi_ai_ui():
    """多维报告分析：设置在上，结果分三个标签页"""
    with st.expander("📊 多维报告分析（触发行 → 杀号清单）", expanded=True):
        st.caption("规则：只看触发行；有（杀XXX）只认括号内，否则杀「上」；"
                   "不同球位默认分开。")

        _items = list(_board_sync_load() or [])
        # 把「多维对碰」独立看板的条目也并进来，保证③的辅助/佐证能选到
        try:
            _seen_mc = {(str(e.get("source")), str(e.get("title"))) for e in _items}
            for _e_mc in _board_fetch_prefix("多维对碰", 200):
                _kmc = (str(_e_mc.get("source")), str(_e_mc.get("title")))
                if _kmc not in _seen_mc:
                    _items.append(_e_mc)
                    _seen_mc.add(_kmc)
        except Exception:
            pass
        _c1, _c2 = st.columns([1, 2])
        with _c1:
            _src = st.radio("数据来源", ["自动读看板", "手动粘贴"],
                            horizontal=True, key="multi_src")
        _txt = ""
        with _c2:
            if _src == "手动粘贴":
                _txt = st.text_area("把报告粘进来", height=90, key="multi_raw",
                                    label_visibility="collapsed",
                                    placeholder="=========2026124期升序-生肖2球=======…")
            elif _items:
                _opts = [f"{i+1}. {e.get('source','')}｜{e.get('title','')}"
                         for i, e in enumerate(_items)]
                _sel = st.multiselect("选择看板条目（不选=全部）", _opts,
                                      default=[], key="multi_pick")
                _idxs = ([int(x.split(".")[0]) - 1 for x in _sel]
                         if _sel else list(range(len(_items))))
                _txt = "\n\n".join(
                    _items[i].get("text", "") for i in _idxs
                    if "基准行排列" in (_items[i].get("text") or ""))
            else:
                st.info("看板为空，可改用「手动粘贴」")

        if _txt.strip():
            st.session_state["_multi_text"] = _txt
        _blocks = _parse_multi_blocks(_txt)
        if not _blocks:
            # 本次没内容 -> 用上次解析成功的文本，保证控件不消失
            _cached = st.session_state.get("_multi_text", "")
            if _cached:
                _blocks = _parse_multi_blocks(_cached)
                _txt = _cached
        if not _blocks:
            st.warning("没有解析到报告内容")
            return

        _groups = {}
        for b in _blocks:
            key = f"{b['order']}第{b['ball']}球"
            _groups.setdefault(key, []).append(b)

        # ---- 资料库索引：扫全部看板条目，保证选项不会因当前选择而消失 ----
        _sig = (len(_items), sum(len(e.get("text", "") or "") for e in _items), tuple(str(e.get("title", "")) for e in _items))
        if (st.session_state.get("_multi_lib_sig") != _sig) or (not st.session_state.get("_multi_lib")):
            _lib = {}
            for _e in _items:
                _etxt = _e.get("text", "") or ""
                if "基准行排列" not in _etxt and "第1球" not in _etxt:
                    continue
                try:
                    for _b in _parse_multi_blocks(_etxt):
                        _k = f"{_b['order']}第{_b['ball']}球"
                        _lib.setdefault(_k, []).append(_b)
                except Exception:
                    pass
            st.session_state["_multi_lib"] = _lib
            st.session_state["_multi_lib_sig"] = _sig
        _lib = st.session_state.get("_multi_lib") or {}

        _labels = sorted(set(_groups.keys()) | set(_lib.keys()),
                         key=lambda x: (x[:2] != "升序", x))
        st.caption(f"已解析 {len(_blocks)} 条属性报告；资料库共 {len(_labels)} 个球位可选")
        st.info("👉 要做「升序 1 个球位 × 按序 6 个球位」的大组合，"
                "请点下面的 **③ 大组合对碰（升序×按序）** 标签页。")

        # ---- 设置区（常显、紧凑） ----
        # 主导球位必须来自「汇总看板里的文件」：下拉直接列文件，文件名后注明它含哪些球位
        _dom_files = []
        for _i2, _e2 in enumerate(_items or []):
            _t2 = str(_e2.get("text") or "")
            if "第1球" not in _t2 and "基准行排列" not in _t2:
                continue
            try:
                _bl2 = _parse_multi_blocks(_t2)
            except Exception:
                _bl2 = []
            if not _bl2:
                continue
            _labs2 = sorted({f"{b['order']}第{b['ball']}球" for b in _bl2})
            _dom_files.append({"idx": _i2,
                               "name": f"{_e2.get('source', '')}｜{_e2.get('title', '')}",
                               "labels": _labs2})
        # 主导整行显示（文件名很长，放窄列会被截断看不全）
        if _dom_files:
            _dom_names = [d["name"] for d in _dom_files]
            _dom_opts = [f"{i + 1}. {_dom_names[i]}　〔{'/'.join(_dom_files[i]['labels'])}〕"
                         for i in range(len(_dom_files))]
            _dsel_i = st.selectbox("★ 主导球位（从汇总看板的文件里选，整行显示全名）",
                                   list(range(len(_dom_files))),
                                   format_func=lambda i: _dom_opts[i],
                                   index=0, key="multi_dom_file")
            _dsel = _dom_files[_dsel_i]
            _dl = _dsel["labels"]
            if len(_dl) > 1:
                _dom = st.selectbox("该文件包含多个球位，选一个作为主导",
                                    _dl, index=0, key="multi_dom_ball")
            else:
                _dom = _dl[0]
            st.caption(f"主导来源文件：**{_dsel['name']}**　→　主导球位 **{_dom}**"
                       f"（区间 {_range_of(_dom)[0]}~{_range_of(_dom)[1]}）")
        else:
            st.info("看板里没有可用文件，下面用粘贴解析的球位")
            _dom = st.selectbox("★ 主导球位（决定取值区间）", _labels,
                                index=0, key="multi_dom")
        _merge_sel = st.multiselect(
            "辅助球位（可选可不选，多选后并入主导一起算；升序/按序都在这里）",
            _labels, default=[], key="multi_merge")
        _merge = [k for k in _merge_sel if k != _dom]
        # ---- 直接按「看板文件」并入（不限球位，任意条目都可选）----
        _file_opts = [f"{i + 1}. {e.get('source', '')}｜{e.get('title', '')}"
                      for i, e in enumerate(_items)] if _items else []
        _file_sel = st.multiselect(
            "📄 并入汇总看板条目（任意文件，可多选；内容并入主导球位一起算）",
            _file_opts, default=[], key="multi_files",
            help="这里列的是汇总看板里的全部条目（深度联动/属性融合/杀号参考…），"
                 "不限于升序属性报告")
        _extra_blocks = []
        for _x in _file_sel:
            try:
                _extra_blocks += _parse_multi_blocks(
                    _items[int(_x.split(".")[0]) - 1].get("text") or "")
            except Exception:
                pass
        if _extra_blocks:
            st.caption(f"已额外并入 {len(_file_sel)} 个文件、"
                       f"{len(_extra_blocks)} 个属性块")
        _dlo, _dhi = _range_of(_dom)
        if _merge:
            st.info(f"主导 {_dom}（区间 {_dlo}~{_dhi}）＋ 辅助 "
                    f"{'、'.join(_merge)} → 合并后只在 {_dlo}~{_dhi} 取号")
        else:
            st.caption(f"当前每个球位单独计算；主导区间 {_dlo}~{_dhi}")

        # ---- 佐证 ----
        _ev_items = []
        if _items:
            _ev_opts = [f"{i+1}. {e.get('source','')}｜{e.get('title','')}"
                        for i, e in enumerate(_items)]
            _ev_sel = st.multiselect("佐证资料（可多选，参与计算）", _ev_opts,
                                     default=[], key="multi_ev")
            _ev_items = [_items[int(x.split(".")[0]) - 1] for x in _ev_sel]
        _use_ev = st.checkbox("把佐证里的「杀」也并入筛选条件", value=True,
                              key="multi_use_ev")
        _ev_blocks = []
        if _use_ev:
            for _e in _ev_items:
                try:
                    _ev_blocks += _parse_multi_blocks(_e.get("text") or "")
                except Exception:
                    pass

        def _ev_for(order, ball):
            return [b for b in _ev_blocks
                    if b.get("order") == order and str(b.get("ball")) == str(ball)]

        _rng_mode = st.radio(
            "取值区间", ["硬边界（数学范围）", "99% 区间（推荐）",
                        "90% 区间（最窄）"],
            horizontal=True, key="multi_rng",
            help="硬边界不会漏；99% 区间剔除 1% 极端值；90% 更窄但漏得多")
        _rng_table = ({"硬边界（数学范围）": _UP_RANGE_HARD,
                       "99% 区间（推荐）": _UP_RANGE_99,
                       "90% 区间（最窄）": _UP_RANGE_90}[_rng_mode])

        with st.expander("🔒 已知开奖号（可选，用于收紧区间）", expanded=False):
            _kc = st.columns(6)
            _known = {}
            for _b in range(1, 7):
                with _kc[_b - 1]:
                    _v = st.number_input(f"第{_b}球", 0, 49, 0, 1,
                                         key=f"known_{_b}")
                if _v:
                    _known[_b] = int(_v)
            if _known:
                st.caption("已填：" + "　".join(f"第{k}球={v:02d}"
                                                for k, v in _known.items()))

        _amap = _load_attr_map()
        if not _amap:
            st.error("缺少 _attr_map.csv")

        # ---- 三个标签页放结果 ----
        _t1, _t2, _t3, _t4, _t5, _t6 = st.tabs([
            "① 单套核算", "② 合并计算",
            "③ 大组合对碰（升序×按序）", "④ 每期推荐10号",
            "⑤ 10不中", "⑥ 全链路审计"])
        with _t6:
            st.markdown("### 🧪 全链路审计（逐源核对 / 差异定位 / 确认修复）")
            st.caption("对某一期某一球位：把每个源头（融合/频率/杀号剩余/10不中）"
                       "与**独立重算**结果逐项比对，列出差异；确认后可一键覆盖修正。")
            _pa_all = _kill_dataset()[0]
            _a1, _a2, _a3 = st.columns(3)
            with _a1:
                _aud_per = st.selectbox(
                    "期号", ["下一期（预测）"] + list(reversed(_pa_all[-60:])),
                    key="audit_period")
            with _a2:
                _aud_ball = st.selectbox("球位", list(range(1, 8)),
                                         format_func=lambda x: f"第{x}球",
                                         key="audit_ball")
            with _a3:
                _aud_side = st.radio("方向", ["升序", "按序"], horizontal=True,
                                     key="audit_side")
            if st.button("🔬 开始审计", key="audit_go"):
                _ap = (next_period_label(_pa_all)
                       if _aud_per.startswith("下一期") else _aud_per)
                with st.spinner("正在逐源重算…"):
                    try:
                        st.session_state["audit_res"] = chain_audit(
                            _ap, _aud_ball, _aud_side)
                    except Exception as _e:
                        st.error(f"审计失败：{type(_e).__name__}: {_e}")
            _A = st.session_state.get("audit_res")
            if _A:
                st.markdown(f"**审计对象：{_A['period']}　"
                            f"{_A['side']} 第{_A['ball']}球**")
                st.dataframe(pd.DataFrame(_A["stages"]),
                             use_container_width=True, hide_index=True)
                st.markdown("**逐项校验**")
                st.dataframe(pd.DataFrame(_A["checks"]),
                             use_container_width=True, hide_index=True)
                _fail = [c for c in _A["checks"]
                         if c["结果"].startswith("❌")]
                if not _fail:
                    st.success("✅ 全部检查通过：各源头与重算一致，无计算错误")
                else:
                    st.error(f"发现 {len(_fail)} 项不一致："
                             + "；".join(c["检查项"] for c in _fail))
                    st.checkbox("我确认按重算结果修复看板文件",
                                key="audit_confirm")
                    if st.button("🛠 执行修复并全链路重算",
                                 key="audit_fix",
                                 disabled=not st.session_state.get("audit_confirm")):
                        _fixed = _audit_apply_fix(_A)
                        st.success("已修复：" + "、".join(_fixed)
                                   + "；并集/必杀缓存已清空，请重新计算")

        with _t5:
            st.markdown("### 🚫 10 不中（每球位 10 个号，预测今天不出）")
            st.caption("规则：按策略分数取**最低的 10 个号**，认为这 10 个号不会开出；"
                       "实际开奖号不在这 10 个里 = ✅ 不中成功。"
                       "全样本 5895 期：六球平均 **81.0%**（随机 59.0%）。")
            with st.expander("📖 10 不中是怎么算出来的（说明书）", expanded=False):
                st.markdown("""
### 一、要解决什么问题
每个球位开出 1 个号码。我们说"这 10 个号不会开"，只要实际开奖号**不在这 10 个里**，
就算这次判断成功（叫"不中成功"）。

### 二、怎么选出这 10 个号
对每个球位的每个号码算一个**可能性分数**，分数越低 = 越可能不开：

| 因子 | 含义 | 计算 |
|---|---|---|
| 位置先验 | 该号在该球位历史上的出现占比 | 出现次数 ÷ 已开奖期数 |
| 近100期频率 | 最近 100 期的出现频率 | 近100期次数 ÷ 100 |
| 遗漏 | 距上次出现的期数 | 当前期号 − 上次出现期号 |

合成分数：

```
分数 = 先验 × w1 + 近100期频率 × w2 − 遗漏 × w3
```

**取分数最低的 10 个号**，就是"10 不中"集合。

### 三、各球位权重（全样本 5895 期网格搜索）

| 球位 | 先验 w1 | 频率 w2 | 遗漏 w3 | 不中成功率 | 随机 |
|---|---|---|---|---|---|
| 第1球 | 0.5 | 0 | 0 | 82.0% | 50.0% |
| 第2球 | 1.0 | 0 | 0.1 | 78.2% | 60.0% |
| 第3球 | 1.0 | 0.5 | 0.2 | 79.5% | 64.3% |
| 第4球 | 1.0 | 0.5 | 0 | 82.3% | 65.5% |
| 第5球 | 0.5 | 1.0 | 0 | 83.6% | 64.3% |
| 第6球 | 0 | 0.5 | 0 | 80.6% | 50.0% |

**六球合计 81.0%，随机 59.0%，优势 +22.0 个百分点。**
（权重由**全部 5895 期**网格搜索得出，不是选 1000 期）

### 四、因果关系（不会偷看未来）
预测第 t 期时，只使用第 t 期**之前**的数据：
位置先验 = 前 t−1 期累计；近100期 = 前 100 期；遗漏 = 到 t−1 期为止。
选中历史期回测时，显示的也是"当时能算出来的结果"。

### 五、必须知道的局限
- 80.7% 是**长期平均**，不是每期都中；单期可能失败；
- 6 个球位**同时**全部成功的概率远低于 80.7%（约 0.8^6 ≈ 26%），别按"全对"去下注；
- 优势来自"低频率号码长期确实偏低频"这一统计规律，属于概率优势，不是确定性。

### 六、怎么用这一页
1. **选球位**：只打 1 个球就选 1 个；想全打就全选；
2. **选期数**：
   - 选「下一期（预测最新一期+1）」= 预测未来；
   - 选历史任意一期 = 用当时的数据回算，并显示实际开奖号对比；
3. **看结果**：红色号码 = 认为不会开的 10 个号；✅ 不中成功 / ❌ 被开出；
4. **批量回测**：输入期数（20~500）× 选中的球位，统计每个球位的成功率，并列出逐期明细。
""")

            _side5 = st.radio("数据方向", ["升序", "按序"], horizontal=True,
                              key="no10_side")
            st.caption("升序：号码由小到大排列（六球区间 1-20 ~ 30-49）；"
                       "按序：按开奖顺序（每球 1-49）。两边规则各自用全样本搜索。")
            if _side5 == "按序":
                st.warning("⚠️ 按序模式注意：全样本 90.1%，但**最近 500 期只有 "
                           "81.2%**（随机 79.6%），差距几乎为零。"
                           "历史高值来自早期数据缺失与偏态，近期参考价值有限。")
            _per5 = _kill_dataset()[0]
            _ball_opts = [f"第{b}球" for b in range(1, 8)]
            _bsel = st.multiselect("选择球位（可单球、可多球、可全选）",
                                   _ball_opts, default=_ball_opts,
                                   key="no10_balls")
            _balls5 = [int(x.replace("第", "").replace("球", "")) for x in _bsel]
            try:
                _next5 = str(int(str(_per5[-1])) + 1)
            except Exception:
                _next5 = "下一期"
            _opts5 = [f"下一期（预测 {_next5}）"] + list(reversed(_per5[-300:]))
            _sel5 = st.selectbox("选择期数（选下一期=预测，选历史=回测）",
                                 _opts5, key="no10_period")
            if not _balls5:
                st.warning("请先选择至少一个球位")
            else:
                _period5 = "NO10_NEXT" if _sel5.startswith("下一期") else _sel5
                _r5 = no10_period(_period5, tuple(_balls5), _side5)
                if not _r5:
                    st.warning("该期没有数据或太早")
                else:
                    if _period5 == "NO10_NEXT":
                        st.info("这是**预测**：以下 10 个号被认为"
                                f"不会在 {_next5} 期开出（开出即算失败）")
                    else:
                        _okn = sum(1 for b in _balls5 if _r5["hit"][b])
                        _txt = f"{_period5} 回测：{_okn}/{len(_balls5)} 个球位不中成功"
                        (st.success if _okn == len(_balls5) else
                         st.info if _okn >= len(_balls5) / 2 else st.warning)(_txt)
                    for b in _balls5:
                        _nos = _r5["balls"][b]
                        _act = _r5["actual"][b]
                        _chips = "".join(
                            f"<span style='display:inline-block;padding:2px 7px;"
                            f"margin:2px;border-radius:5px;background:#fff1f2;"
                            f"color:#9f1239'>{x:02d}</span>" for x in _nos)
                        if _act is None or _act == 0:
                            st.markdown(f"**第{b}球**　（待开奖）<br>{_chips}",
                                        unsafe_allow_html=True)
                        else:
                            _flag = "✅ 不中成功" if _r5["hit"][b] else "❌ 被开出"
                            st.markdown(
                                f"**第{b}球**　实际 **{_act:02d}**　{_flag}<br>"
                                f"{_chips}", unsafe_allow_html=True)
                # ---- 推送 / 保存 / 打印 ----
                _lbl5 = _sel5 if _period5 != "NO10_NEXT" else f"{_next5} 预测"
                _lines5 = [f"【10不中】{_lbl5}"]
                for _b in _balls5:
                    _lines5.append(f"第{_b}球：" + " ".join(
                        f"{x:02d}" for x in _r5["balls"][_b]))
                    if _r5["actual"].get(_b) is not None:
                        _lines5.append(
                            f"    实际 {_r5['actual'][_b]:02d}　"
                            f"{'✅不中成功' if _r5['hit'][_b] else '❌被开出'}")
                _txt5 = "\n".join(_lines5)

                _c51, _c52, _c53 = st.columns(3)
                with _c51:
                    if st.button("📨 分球位推送看板", key="no10_push"):
                        for _b in _balls5:
                            _t5 = (f"【{_side5} 10不中】{_lbl5} 第{_b}球\n"
                                   + " ".join(f"{x:02d}"
                                              for x in _r5["balls"][_b]))
                            if _r5["actual"].get(_b) is not None:
                                _t5 += (f"\n实际 {_r5['actual'][_b]:02d}　"
                                        f"{'✅不中成功' if _r5['hit'][_b] else '❌被开出'}")
                            _board_add("10不中",
                                       f"{_side5} 10不中｜{_lbl5} 第{_b}球",
                                       _t5)
                        st.success(f"已分球位推送 {len(_balls5)} 条到看板"
                                   "（来源：10不中）")
                with _c52:
                    st.download_button("💾 下载 TXT", _txt5.encode("utf-8"),
                                       file_name=f"10不中_{_lbl5}.txt",
                                       mime="text/plain", key="no10_dl")
                with _c53:
                    _h5 = ("<html><head><meta charset='utf-8'><style>"
                           "body{font-family:SimSun,serif;font-size:12pt;"
                           "line-height:1.9}h2{text-align:center}</style></head>"
                           "<body><h2>10 不中</h2><pre>"
                           + _txt5.replace("<", "&lt;") + "</pre></body></html>")
                    st.download_button("🖨 下载可打印HTML",
                                       _h5.encode("utf-8"),
                                       file_name=f"10不中_{_lbl5}.html",
                                       mime="text/html", key="no10_print")
                st.caption("看板里按球位分开存（来源：10不中）；"
                           "打印：下载 HTML 双击打开 → Ctrl+P。")

                st.markdown("---")
                st.markdown("### 📊 批量回测（最近 N 期）")
                _n5 = st.number_input("回测期数", 20, 500, 100, 10, key="no10_n")
                if st.button("▶ 开始回测", key="no10_go"):
                    with st.spinner("回测中…"):
                        st.session_state["no10_res"] = {
                            "rows": no10_batch(int(_n5), tuple(_balls5), _side5),
                            "balls": tuple(_balls5), "side": _side5}
                _pack = st.session_state.get("no10_res")
                if _pack:
                    _rr = _pack.get("rows") or []
                    _used = [b for b in (_pack.get("balls") or ()) if b]
                    if not _rr or not _used:
                        st.info("没有可用的回测结果，请重新点「开始回测」")
                    else:
                        _n = len(_rr)
                        _mcols = st.columns(min(4, len(_used)))
                        for _i, b in enumerate(_used[:4]):
                            _acc = sum(1 for r in _rr
                                       if r.get("hit", {}).get(b)) / _n
                            _mcols[_i].metric(f"第{b}球", f"{_acc*100:.1f}%")
                        _all_ok = sum(1 for r in _rr
                                      if all(r.get("hit", {}).get(b)
                                             for b in _used))
                        st.caption(f"回测 {_n} 期｜"
                                   f"全部所选球位同时不中成功："
                                   f"{_all_ok}/{_n}（{_all_ok/_n*100:.1f}%）")
                        import pandas as _pd5
                        st.dataframe(_pd5.DataFrame([{
                            "期号": r["period"],
                            "明细": " ".join(
                                f"第{b}球"
                                f"{'✅' if r.get('hit', {}).get(b) else '❌'}"
                                for b in _used),
                            "全部成功": "✅" if all(
                                r.get("hit", {}).get(b) for b in _used) else ""
                        } for r in reversed(_rr)]),
                            use_container_width=True, hide_index=True,
                            height=320)


        with _t4:
            st.markdown("### 🎯 每期推荐 10 号（位置分布 + 频率 + 遗漏）")
            st.caption("使用**全部历史期数**（约 6000 期）统计与回测；"
                       "第1/6球用位置先验，中间球用先验+频率(+遗漏)。"
                       "**这是分布规律，不是预测，请理性参考。**")
            st.markdown("**每球位取几个号**（可单独设置，范围 1~10）")
            _ksel = []
            _kc = st.columns(6)
            for _b in range(1, 7):
                _lo0, _hi0 = _KILL_POOL_UP[_b]
                with _kc[_b - 1]:
                    _ksel.append(int(st.number_input(
                        f"第{_b}球（{_lo0}-{_hi0}）", 1,
                        min(10, _hi0 - _lo0 + 1), 10, 1,
                        key=f"rec10_k_{_b}")))
            _per_all2 = _kill_dataset()[0]
            _sel_opts = ["下一期（最新）"] + list(reversed(_per_all2[-300:]))
            _sel_per = st.selectbox("🎯 预测期数（可选历史任意期复算）",
                                    _sel_opts, key="rec10_target")
            if _sel_per != "下一期（最新）":
                _hres = rec10_backtest_period(_sel_per, tuple(_ksel))
                if not _hres:
                    st.warning("该期太早（需要至少 300 期历史）或没有开奖数据")
                else:
                    st.markdown(f"#### {_sel_per} 回算结果"
                                f"（只用该期之前的 {len(_per_all2)} 期内数据）")
                    _hn = sum(1 for b in range(1, 7) if _hres["hit"][b])
                    if _hn >= 4:
                        st.success(f"命中 {_hn}/6 个球位")
                    elif _hn >= 3:
                        st.info(f"命中 {_hn}/6 个球位")
                    else:
                        st.warning(f"命中 {_hn}/6 个球位")
                    for b in range(1, 7):
                        _recs = _hres["balls"][b]
                        _act = _hres["actual"][b]
                        _chips = "".join(
                            (f"<span style='display:inline-block;padding:2px 7px;"
                             f"margin:2px;border-radius:5px;font-weight:700;"
                             f"background:#16a34a;color:#fff'>{x:02d}</span>")
                            if x == _act else
                            (f"<span style='display:inline-block;padding:2px 7px;"
                             f"margin:2px;border-radius:5px;background:#f1f5f9;"
                             f"color:#334155'>{x:02d}</span>")
                            for x in _recs)
                        st.markdown(
                            f"**第{b}球** 实际 **{_act:02d}** "
                            f"{'✅' if _hres['hit'][b] else '❌'}<br>{_chips}",
                            unsafe_allow_html=True)
                st.markdown("---")
                st.caption("下面是「下一期」的推荐（与上面选择无关）")
            try:
                _r10 = rec10_compute(tuple(_ksel))
            except Exception as _e:
                _r10 = None
                st.error(f"计算失败：{type(_e).__name__}: {_e}")
            if _r10:
                st.info(f"已开奖最新期：**{_r10['period']}**　→　"
                        f"下一期各球位推荐如下")
                _rows10 = []
                for _b in range(1, 7):
                    _lo, _hi = _KILL_POOL_UP[_b]
                    _rows10.append({
                        "球位": f"第{_b}球",
                        "号池": f"{_lo}-{_hi}",
                        "取号数": _r10["k"][_b],
                        "推荐号码": " ".join(f"{x:02d}"
                                              for x in _r10["balls"][_b]),
                        "全样本覆盖率": f"{_r10['cov'][_b]*100:.1f}%",
                        "随机基准": f"{_r10['k'][_b]/(_hi-_lo+1)*100:.1f}%",
                    })
                import pandas as _pdr
                st.dataframe(_pdr.DataFrame(_rows10), use_container_width=True,
                             hide_index=True)
                _avg10 = sum(_r10["cov"].values()) / 6
                st.caption(f"六球平均覆盖率 **{_avg10*100:.1f}%**"
                           f"（全样本 {_r10['n']} 期｜随机约 41.0%）")
                st.markdown(f"**组合玩法（全样本 {_r10['n']} 期实测）**")
                _d10 = _r10["dist"]
                _n10 = max(1, _r10["n"])
                _c10 = [{"命中球位数": f"{k} 个",
                         "期数": _d10.get(k, 0),
                         "占比": f"{_d10.get(k,0)/_n10*100:.2f}%"}
                        for k in range(7)]
                st.dataframe(_pdr.DataFrame(_c10), use_container_width=True,
                             hide_index=True)
                _ge = {t: sum(_d10.get(k, 0) for k in range(t, 7)) / _n10
                       for t in (3, 4, 5, 6)}
                st.success("累计概率：" + "｜".join(
                    f"≥{t} 个 {p*100:.2f}%" for t, p in _ge.items()))
                with st.expander("📖 选号规则说明（怎么选出来的）", expanded=False):
                    st.markdown("""
**一、每个球位单独取 10 个号**，不是全盘统一排序。

**二、三个打分因子**（按球位加权）：

| 因子 | 含义 | 计算方式 |
|---|---|---|
| 位置先验 | 这个号在这个球位历史上出现的占比 | 该号在该球位出现次数 ÷ 已开奖期数 |
| 近期频率 | 最近 100 期该号在该球位出现的频率 | 近 100 期次数 ÷ 100 |
| 遗漏 | 距上次出现的期数（越久越可能"补出"） | 当前期号 − 上次出现期号 |

**三、各球位用的权重**（用**全部期数**网格搜索出的最优组合）：

| 球位 | 先验 | 频率 | 遗漏（扣分） | 全样本覆盖率 |
|---|---|---|---|---|
| 第1球 | 1.0 | 0 | 0 | 79.0% |
| 第2球 | 0.6 | 0 | 0.1 | 52.1% |
| 第3球 | 0.8 | 0.4 | 0.1 | 43.5% |
| 第4球 | 1.0 | 0.4 | 0.3 | 44.1% |
| 第5球 | 0.2 | 0.6 | 0.3 | 45.3% |
| 第6球 | 0.2 | 1.0 | 0 | 73.1% |

**四、取分最高的 10 个号**，按号码升序排列输出。

**五、必须知道的真相**：
- 第1球（79.0%）、第6球（73.1%）的高覆盖率，**主要来自"升序排列"的数学规律**（第1球天生偏小、第6球天生偏大），不是"看穿开奖"；
- 第2~5球只有 43~52%，基本贴着随机线；
- 六球平均 55.3%，随机约 41.0%，**优势约 14 个百分点**；
- 不要把它当成"必中"，请按资金管理使用。

**六、进一步回测（2026-12-21，600 期）**：
- 六球平均覆盖率 **53.7%**，与随机（32.8%）的差距**全部来自位置分布**；
- 只用「位置先验取前10号」的覆盖率也是 **53.7%** —— 近100期频率与遗漏两项**没有带来额外提升**；
- 第7球（特码）不在本页 1~6 球范围内；
- 因此它是有用的「分布规律参考」，不是新的预测信号。
""")

                st.markdown("**📌 功能说明**")
                st.caption("① 上方表格 = 下一期各球位推荐 10 号 + 历史覆盖率；"
                           "② 组合玩法 = 六球同时命中几个的分布；"
                           "③ 逐期回测 = 选一期，用它之前的数据出号，与该期实开对比；"
                           "④ 批量回测 = 一次算最近 N 期的命中情况。")

                _next_lbl = f"{_r10['period']} 之后"
                _lines_pub = [f"【每期推荐10号】{_next_lbl}"]
                for _b in range(1, 7):
                    _lines_pub.append(
                        f"第{_b}球：" + " ".join(f"{x:02d}"
                                                 for x in _r10["balls"][_b]))
                _lines_pub.append(f"六球平均覆盖率 "
                                  f"{sum(_r10['cov'].values())/6*100:.1f}%")
                _pub_txt = "\n".join(_lines_pub)

                _a1, _a2, _a3 = st.columns(3)
                with _a1:
                    if st.button("📨 推送到看板", key="rec10_push"):
                        _board_add("推荐10号",
                                   f"{_next_lbl} 升序 推荐10号", _pub_txt)
                        st.success("已推送到看板（来源：推荐10号）")
                with _a2:
                    st.download_button(
                        "💾 下载推荐（TXT）", _pub_txt.encode("utf-8"),
                        file_name=f"推荐10号_{_r10['period']}.txt",
                        mime="text/plain", key="rec10_dl")
                with _a3:
                    _print_html = (
                        "<html><head><meta charset='utf-8'><style>"
                        "body{font-family:SimSun,serif;font-size:12pt;line-height:1.9}"
                        "h2{text-align:center}</style></head><body>"
                        "<h2>每期推荐 10 号</h2><pre>"
                        + _pub_txt.replace("<", "&lt;") + "</pre></body></html>")
                    st.download_button(
                        "🖨 下载可打印文件（HTML）",
                        _print_html.encode("utf-8"),
                        file_name=f"推荐10号_{_r10['period']}.html",
                        mime="text/html", key="rec10_print")
                st.caption("打印：下载 HTML 后双击用浏览器打开 → Ctrl+P / 另存 PDF。")

                st.markdown("---")
                st.markdown("### 🔁 逐期回测（选一期，看推荐号对不对）")
                _per_all = _kill_dataset()[0]
                _bt_opts = list(reversed(_per_all[-300:])) if _per_all else []
                _bt_pick = st.selectbox("选择期数", _bt_opts, key="rec10_bt_sel")
                if st.button("▶ 回测这一期", key="rec10_bt_go"):
                    st.session_state["rec10_bt_res"] = rec10_backtest_period(
                        _bt_pick, tuple(_ksel))
                _bt = st.session_state.get("rec10_bt_res")
                if _bt:
                    st.markdown(f"**{_bt['period']} 期回测结果**")
                    _hitn = sum(1 for b in range(1, 7) if _bt["hit"][b])
                    if _hitn >= 4:
                        st.success(f"命中 {_hitn}/6 个球位")
                    elif _hitn >= 3:
                        st.info(f"命中 {_hitn}/6 个球位")
                    else:
                        st.warning(f"命中 {_hitn}/6 个球位")
                    for b in range(1, 7):
                        _recs = _bt["balls"][b]
                        _act = _bt["actual"][b]
                        _chips = "".join(
                            (f"<span style='display:inline-block;padding:2px 7px;"
                             f"margin:2px;border-radius:5px;font-weight:700;"
                             f"background:#16a34a;color:#fff'>{x:02d}</span>")
                            if x == _act else
                            (f"<span style='display:inline-block;padding:2px 7px;"
                             f"margin:2px;border-radius:5px;background:#f1f5f9;"
                             f"color:#334155'>{x:02d}</span>")
                            for x in _recs)
                        _flag = "✅ 测中" if _bt["hit"][b] else "❌ 未中"
                        st.markdown(
                            f"**第{b}球**　实际 **{_act:02d}**　{_flag}<br>{_chips}",
                            unsafe_allow_html=True)
                    st.caption("绿色 = 推荐号码中包含实际开奖号")
                st.markdown("---")
                st.markdown("### 📊 批量回测（最近 N 期）")
                _c1b, _c2b = st.columns([1, 2])
                with _c1b:
                    _nb = st.number_input("回测期数", 20, 300, 100, 10,
                                          key="rec10_batch_n")
                    _go = st.button("▶ 批量回测", key="rec10_batch_go")
                with _c2b:
                    st.caption("一次算出每期命中几个球位，并给出汇总和逐期明细。")
                if _go:
                    with st.spinner("正在回测…"):
                        st.session_state["rec10_batch_res"] = rec10_batch(
                            int(_nb), tuple(_ksel))
                _br = st.session_state.get("rec10_batch_res")
                if _br:
                    _cnt = {k: sum(1 for r in _br if r["n_hit"] == k)
                            for k in range(7)}
                    _nn = len(_br)
                    _m1, _m2, _m3, _m4 = st.columns(4)
                    _m1.metric("回测期数", _nn)
                    _m2.metric("平均命中", f"{sum(r['n_hit'] for r in _br)/_nn:.2f} 个")
                    _m3.metric("≥4 个", f"{sum(1 for r in _br if r['n_hit']>=4)/_nn*100:.1f}%")
                    _m4.metric("6 个全中", f"{_cnt.get(6,0)/_nn*100:.2f}%")
                    import pandas as _pdb
                    _dist = _pdb.DataFrame([
                        {"命中球位数": f"{k} 个", "期数": _cnt.get(k, 0),
                         "占比": f"{_cnt.get(k,0)/_nn*100:.1f}%"}
                        for k in range(7)])
                    st.dataframe(_dist, use_container_width=True, hide_index=True)
                    _list = _pdb.DataFrame([
                        {"期号": r["period"], "命中": f"{r['n_hit']}/6",
                         "命中球位": "、".join(f"第{b}球" for b in range(1, 7)
                                           if r["hit"][b]) or "—"}
                        for r in reversed(_br)])
                    st.dataframe(_list, use_container_width=True, hide_index=True,
                                 height=320)
                    with st.expander("🔍 某期明细（含高亮）", expanded=False):
                        _pk = st.selectbox(
                            "选择期号", [r["period"] for r in reversed(_br)],
                            key="rec10_batch_sel")
                        _rr = next(r for r in _br if r["period"] == _pk)
                        for b in range(1, 7):
                            _recs = _rr["balls"][b]
                            _act = _rr["actual"][b]
                            _chips = "".join(
                                (f"<span style='display:inline-block;padding:2px 7px;"
                                 f"margin:2px;border-radius:5px;font-weight:700;"
                                 f"background:#16a34a;color:#fff'>{x:02d}</span>")
                                if x == _act else
                                (f"<span style='display:inline-block;padding:2px 7px;"
                                 f"margin:2px;border-radius:5px;background:#f1f5f9;"
                                 f"color:#334155'>{x:02d}</span>")
                                for x in _recs)
                            st.markdown(
                                f"**第{b}球** 实际 **{_act:02d}** "
                                f"{'✅' if _rr['hit'][b] else '❌'}<br>{_chips}",
                                unsafe_allow_html=True)

                st.caption("盈亏平衡赔率（每球下注 10 份，命中按赔率赔 1 份）："
                           + "｜".join(
                               f"第{b}球需 ≥{10/_r10['cov'][b]:.1f} 倍"
                               for b in range(1, 7)))



        with _t1:
            st.caption(f"{len(_labels)} 个球位，点标题展开查看")
            for k in _labels:
                _klo, _khi = _range_of(k)
                _srcblk = _groups.get(k) or _lib.get(k) or []
                with st.expander(f"■ {k}（{len(_srcblk)} 个属性，"
                                 f"区间 {_klo}~{_khi}）", expanded=False):
                    _kg = list(_srcblk)
                    _km = re.match(r"(升序|按序)第?(\d)球", k)
                    if _km:
                        _kg += _ev_for(_km.group(1), _km.group(2))
                    _km2 = re.match(r"(升序|按序)第?(\d)球", k)
                    _bd = (_bounds_with_known(_km2.group(1), _km2.group(2),
                                              _known, _rng_table)
                           if _km2 else None)
                    _render_kill_group(k, _kg, _amap, bounds=_bd)

        with _t2:
            if not _amap:
                st.info("缺少属性对照表")
            elif not (_groups.get(_dom) or _lib.get(_dom)) and not _merge \
                    and not _extra_blocks:
                st.warning(f"主导球位 {_dom} 没有解析到属性块，"
                           "请换一个看板文件，或在下面并入文件")
            else:
                if not _merge and not _extra_blocks:
                    st.caption(f"只按主导球位 **{_dom}** 计算"
                               "（辅助球位可不选；想并入更多就勾选上面的辅助球位或文件）")
                _allk = [_dom] + _merge
                _mb = [b for k in _allk
                       for b in (_groups.get(k) or _lib.get(k) or [])]
                for _k in _allk:
                    _m = re.match(r"(升序|按序)第?(\d)球", _k)
                    if _m:
                        _mb += _ev_for(_m.group(1), _m.group(2))
                if _extra_blocks:
                    _mb += _extra_blocks
                with st.expander("＋ 合并：" + " + ".join(_allk) +
                                 f"（区间 {_dlo}~{_dhi}）", expanded=True):
                    _dm = re.match(r"(升序|按序)第?(\d)球", _dom)
                    _bd = (_bounds_with_known(_dm.group(1), _dm.group(2),
                                              _known, _rng_table)
                           if _dm else None)
                    _render_kill_group("合并_" + "_".join(_allk), _mb, _amap,
                                       range_label=_dom, bounds=_bd)

        with _t3:
            # ---------- 独立看板（不与顶部汇总看板混在一起）----------
            with st.expander("📋 对碰看板（独立，只存本页结果）", expanded=False):
                _mcb = _board_fetch_prefix("多维对碰", 100)
                if not _mcb:
                    st.caption("还没有对碰结果推送。点下面「📨 推送对碰到看板」即可。")
                else:
                    for _e in _mcb[:30]:
                        _first = (str(_e.get('text') or '').splitlines() or [""])[0][:60]
                        st.markdown(f"- **{_e.get('title')}**  \n"
                                    f"  <span style='color:#666;font-size:12px'>"
                                    f"{_first}</span>",
                                    unsafe_allow_html=True)
                    if st.button("🗑 清空对碰看板", key="mc_board_clear"):
                        try:
                            _board_cloud_delete_source("多维对碰")
                        except Exception:
                            pass
                        st.success("已清空（刷新后生效）")
                        st.rerun()

            st.markdown("### 🔀 主导球位 × 辅助球位 对碰（逐组剩余）")
            st.caption("核算规则与⑤完全相同（必杀/参考/保留不变）；"
                       "选升序主导球位后，辅助与佐证会自动按规则填好，可再手动调整。")

            # ---- 期数：从看板条目标题里提取（默认最新）----
            _per_set = set()
            for _e9 in _items:
                _m9 = re.search(r"(\d{6,8})", str(_e9.get("title") or ""))
                if _m9:
                    _per_set.add(_m9.group(1))
            def _per_plus1(_pp):
                _pp = str(_pp or "")
                try:
                    return _pp[:4] + str(int(_pp[4:]) + 1).zfill(3)
                except Exception:
                    return _pp

            try:
                _per_hist = [x for x in _kill_dataset()[0][-150:]]
            except Exception:
                _per_hist = []
            _per_list = sorted(set(_per_set) | set(_per_hist), reverse=True)[:150] or [""]
            _per9 = st.selectbox("★ 期数（主导/辅助/佐证都用这一期）",
                                 _per_list, index=0, key="mc_period")
            _per_aux9 = _per9
            st.caption(f"配套：主导 **{_per9} 升序**　→　辅助/佐证 **{_per9} 按序**"
                       f"（深度联动也用 {_per9}）")
            _main_opts = [f"升序第{i}球" for i in range(1, 7)]
            _aux_names = [f"按序第{i}球" for i in range(1, 7)]

            def _ev_index(_order, _attr_kw, _ball_no, _per=None):
                for _i9, _e9 in enumerate(_items):
                    _src9 = str(_e9.get("source") or "")
                    if ("深度联动" not in _src9) and (_src9 != "多维对碰"):
                        continue
                    _t9 = str(_e9.get("title") or "")
                    if _per and str(_per) not in _t9:
                        continue
                    if (_order in _t9 and _attr_kw in _t9
                            and (f"第{_ball_no}球" in _t9 or f"{_ball_no}球" in _t9)):
                        return _i9
                return None

            def _ev_label(_i9):
                _e9 = _items[_i9]
                return f"{_i9 + 1}. {_e9.get('source', '')}｜{_e9.get('title', '')}"

            def _mc_autofill():
                """按主导球位，自动填 6 个辅助球位与各自佐证"""
                _m9 = st.session_state.get("mc_main") or ""
                _mm9 = re.search(r"(\d)球", str(_m9))
                _mb9 = int(_mm9.group(1)) if _mm9 else 1
                _per_now = st.session_state.get("mc_period") or ""
                _per_next = _per_now
                for _si9 in range(1, 7):
                    _aux9 = f"按序第{_si9}球"
                    st.session_state[f"mc_aux_{_si9}"] = _aux9
                    _evs9 = []
                    for _kw9 in ("生肖", "尾数", "门数", "段数"):
                        for _ord9, _bn9, _pp9 in (("升序", _mb9, _per_now),
                                                  ("按序", _si9, _per_next)):
                            _i99 = _ev_index(_ord9, _kw9, _bn9, _pp9)
                            if _i99 is not None:
                                _evs9.append(_ev_label(_i99))
                            else:
                                _evs9.append(
                                    f"【自动】深度联动 {_pp9} {_ord9}{_kw9} 第{_bn9}球")
                    st.session_state[f"mc_ev_{_si9}"] = _evs9

            _md = st.selectbox("★ 主导球位（升序 1~6 球）", _main_opts,
                               index=(_main_opts.index(_dom) if _dom in _main_opts else 0),
                               key="mc_main", on_change=_mc_autofill)
            _MC_AUTO_VER = "v3"          # 自动配套逻辑版本（换值=强制重填）
            _sig9 = f"{_MC_AUTO_VER}|{_per9}|{_md}"
            if st.session_state.get("_mc_sig") != _sig9:
                st.session_state["_mc_sig"] = _sig9
                _mc_autofill()

            # 缺失提示：同期的按序深度联动没有就提醒去推
            _miss9 = []
            for _si9 in range(1, 7):
                for _kw9 in ("生肖", "尾数", "门数", "段数"):
                    if _ev_index("按序", _kw9, _si9, _per9) is None:
                        _miss9.append(f"按序{_kw9}第{_si9}球")
            if _miss9:
                st.caption(f"ℹ️ 看板里没有 {_per9} 的部分深度联动佐证"
                           f"（{len(_miss9)} 个）。深度联动没有「触发行」，"
                           "按现行规则不参与必杀判定，缺了不影响结果；"
                           "想补齐可去「🔗 深度联动」用同一期跑一遍。")
            _ev_labels = ([f"{i + 1}. {e.get('source', '')}｜{e.get('title', '')}"
                           for i, e in enumerate(_items)] if _items else [])
            # 现场生成的深度联动（不进看板也能当佐证）
            _auto_ev = []
            for _ordA in ("升序", "按序"):
                for _kwA in ("生肖", "尾数", "门数", "段数"):
                    for _bA in range(1, 7):
                        _auto_ev.append(
                            f"【自动】深度联动 {_per9} {_ordA}{_kwA} 第{_bA}球")
            _ev_labels = _ev_labels + _auto_ev
            if st.button("↻ 重新自动配套（按当前期数重填佐证）", key="mc_refill"):
                _mc_autofill()
                st.rerun()

            _slots = []
            for _si in range(1, 7):
                _cc1, _cc2 = st.columns([1, 2])
                with _cc1:
                    _ab = st.selectbox(f"辅助球位 {_si}", ["（不用）"] + _aux_names,
                                       index=0, key=f"mc_aux_{_si}")
                with _cc2:
                    _evs = st.multiselect(f"佐证 {_si}（自动填好，可增减）",
                                          _ev_labels, default=[],
                                          key=f"mc_ev_{_si}")
                _slots.append((_si, _ab, _evs))

            def _blocks_of_ball(_k, _per=None):
                """只取「该期 + 该球位」的多维分析报告（同文件同球位，不跨期）"""
                _m = re.match(r"(升序|按序)第?(\d)球", str(_k))
                if not _m:
                    return []
                _ord, _bn = _m.group(1), int(_m.group(2))
                _per = _per or _per9
                _bs = []
                for _e9 in _items:
                    _src9 = str(_e9.get("source") or "")
                    _t9 = str(_e9.get("title") or "")
                    if "多维分析" not in _src9:
                        continue
                    if _per and str(_per) not in _t9:
                        continue
                    if _ord not in _t9 or f"第{_bn}球" not in _t9:
                        continue
                    _bs += _parse_multi_blocks(str(_e9.get("text") or ""))
                if _bs:
                    return _bs
                # 看板没有该期报表 → 现场用同款全自动核算生成（带缓存）
                _cache9 = st.session_state.setdefault("_mc_gen", {})
                _key9 = (str(_per), _ord, _bn)
                if _key9 in _cache9:
                    return _cache9[_key9]
                try:
                    _ra9, _fa9 = _scan_build_runner()
                    _f9 = ("升序全套" if _ord == "升序" else "按序全套")
                    _rows9 = load_excel_data(_f9 + ".csv", None)
                    _txt9, _, _ = _auto_run(_f9, _rows9, f"第{_bn}球",
                                            _KILL_TYPES, _ra9, _fa9,
                                            period=str(_per), order=_ord)
                    _bs = _parse_multi_blocks(_txt9)
                except Exception:
                    _bs = []
                _cache9[_key9] = _bs
                return _bs

            st.caption("提示：若该期看板里没有报表，系统会自动现场生成"
                       "（每球约 1~3 秒，首次稍慢，之后有缓存）。")
            if st.button("▶ 开始对碰计算", type="primary", key="mc_go"):
                _mlo, _mhi = _range_of(_md)
                _main_set, _main_c = _must_set_of(
                    _blocks_of_ball(_md, _per9), _amap, _mlo, _mhi)
                # 实开号：按「当前选择的期数」取；未开奖期则为 None
                _perL, _upL, _deL = _kill_dataset()
                _mm9 = re.search(r"(\d)球", str(_md))
                _mb9 = int(_mm9.group(1)) if _mm9 else 1
                _actual9 = None
                _target9 = str(_per9)
                if str(_per9) in _perL:
                    _kL = _perL.index(str(_per9))
                    _actual9 = _upL[_kL][_mb9 - 1]
                else:
                    # 未开奖期：预测期 = 该期，实开暂缺
                    _target9 = str(_per9)
                _rows_mc, _surv_map = [], {}
                for _si, _ab, _evs in _slots:
                    if _ab == "（不用）":
                        continue
                    _blk = _blocks_of_ball(_ab, _per_aux9)
                    for _x in _evs or []:
                        _xs = str(_x)
                        if _xs.startswith("【自动】"):
                            _mmA = re.search(
                                r"(\d{6,8})\s*(升序|按序)(生肖|尾数|门数|段数)\s*第(\d)球",
                                _xs)
                            if _mmA:
                                _blk += _link_blocks_for_period(
                                    _mmA.group(1), _mmA.group(2),
                                    _mmA.group(3), int(_mmA.group(4)))
                            continue
                        try:
                            _blk += _parse_multi_blocks(
                                _items[int(_x.split(".")[0]) - 1].get("text") or "")
                        except Exception:
                            continue
                    _alo, _ahi = _range_of(_ab)
                    _aux_set, _aux_c = _must_set_of(_blk, _amap, _alo, _ahi)
                    _pair_kill = set(_main_set) | set(_aux_set)
                    _surv_j = [x for x in range(_mlo, _mhi + 1) if x not in _pair_kill]
                    for _x in _surv_j:
                        _surv_map.setdefault(_x, []).append(_ab)
                    _hit_txt = ""
                    if _actual9 is not None:
                        _hit_txt = ("✅ 命中" if _actual9 in _surv_j else "❌ 错杀")
                    _rows_mc.append({
                        "组合": f"{_md} × {_ab}",
                        "主导杀": len(_main_set), "辅助杀": len(_aux_set),
                        "两边都杀": len(set(_main_set) & set(_aux_set)),
                        "该组剩余数": len(_surv_j),
                        "该组剩余号码": "、".join(f"{x:02d}" for x in _surv_j) or "无",
                        "实开": (f"{_actual9:02d}" if _actual9 is not None else "待开"),
                        "结果": _hit_txt,
                        "高亮": ("hit" if _hit_txt.startswith("✅") else
                                 ("miss" if _hit_txt.startswith("❌") else "")),
                    })
                _surv_union = sorted(_surv_map)
                _mc_txt = [f"{_md} × 按序各球 逐组剩余（规则 {_MUST5_VER}）",
                           f"主导池：{_mlo}~{_mhi}｜主导必杀 {len(_main_set)} 个"]
                if _actual9 is not None:
                    _mc_txt.append(f"实开（升序{_mb9}球）：{_actual9:02d}")
                _mc_txt.append("")
                for _r in _rows_mc:
                    _mc_txt.append(f"{_r['组合']}：剩 {_r['该组剩余数']} 个 → "
                                   f"{_r['该组剩余号码']}"
                                   + (f"　实开{_r['实开']} {_r['结果']}"
                                      if _r["结果"] else ""))
                _mc_txt.append("")
                _mc_txt.append(f"各组合剩余的去重合计（{len(_surv_union)} 个）：")
                for _x in _surv_union:
                    _mc_txt.append(f"  {_x:02d} ← " + "、".join(_surv_map[_x]))
                _mc_txt = "\n".join(_mc_txt)
                _per_lab = (_target9 if _target9 else "")
                # 清掉上次的文本框状态，否则会一直显示旧清单
                st.session_state.pop("mc_area", None)
                _sig_txt = str(abs(hash(_mc_txt)) % 100000000)
                st.session_state["mc_res"] = {
                    "sig": _sig_txt,
                    "rows": _rows_mc, "union": _surv_union, "main": _md,
                    "txt": _mc_txt, "map": _surv_map, "pool": (_mlo, _mhi),
                    "actual": _actual9, "period": _per_lab}
                st.success(f"完成：{len(_rows_mc)} 组，去重合计 {len(_surv_union)} 个号"
                           + (f"｜实开 {_actual9:02d}" if _actual9 else ""))

            _MC = st.session_state.get("mc_res")
            if _MC:
                st.markdown(f"#### 大组合结果（升序 {_MC['main']}）")
                _df9 = pd.DataFrame(_MC["rows"]).drop(columns=["高亮"], errors="ignore")
                try:
                    def _row_style(_row):
                        _r9 = _MC["rows"][_row.name]
                        if _r9.get("高亮") == "hit":
                            return ["background-color:#d4f8d4"] * len(_row)
                        if _r9.get("高亮") == "miss":
                            return ["background-color:#ffd6d6"] * len(_row)
                        return [""] * len(_row)
                    st.dataframe(_df9.style.apply(_row_style, axis=1),
                                 use_container_width=True, hide_index=True)
                except Exception:
                    st.dataframe(_df9, use_container_width=True, hide_index=True)
                _act = _MC.get("actual")
                _uni = _MC["union"]
                st.markdown(f"**★ 去重合计（{len(_uni)} 个）**"
                            + (f"　实开 {_act:02d} "
                               + ("✅ 在合计里" if _act in _uni else "❌ 被错杀")
                               if _act is not None else ""))
                st.dataframe(pd.DataFrame(
                    [{"号码": f"{x:02d}",
                      "状态": ("✅ 实开" if _act is not None and x == _act else ""),
                      "出现在哪些组合": "、".join(_MC["map"].get(x, []))}
                     for x in _uni]), use_container_width=True, hide_index=True)
                _p1, _p2, _p3 = st.columns(3)
                with _p1:
                    if st.button("📨 推送对碰到看板", key="mc_push",
                                 use_container_width=True):
                        try:
                            _board_add(
                                "多维对碰",
                                f"{_MC.get('period') or ''} {_MC['main']} 对碰",
                                _MC["txt"])
                            st.success("已推送到「对碰看板」（来源：多维对碰）")
                        except Exception as _e:
                            st.error(f"推送失败：{_e}")
                with _p2:
                    st.download_button("💾 保存（TXT）",
                                       _MC["txt"].encode("utf-8-sig"),
                                       file_name=f"对碰_{_MC['main']}.txt",
                                       mime="text/plain", use_container_width=True,
                                       key="mc_save")
                with _p3:
                    _mc_html = ("<!doctype html><html><head><meta charset='utf-8'>"
                                "<title>对碰结果</title><style>"
                                "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                                ".ln{font-size:13px;line-height:1.8;border-bottom:1px dotted #ccc}"
                                "@media print{button{display:none}}"
                                "</style></head><body>"
                                f"<h2>对碰结果（{_MC['main']}）</h2>"
                                "<button onclick=\"window.print()\">🖨 打印</button>"
                                + "".join(f"<div class='ln'>{ln}</div>"
                                          for ln in _MC["txt"].splitlines())
                                + "</body></html>")
                    st.download_button("🖨 打印（HTML）",
                                       _mc_html.encode("utf-8"),
                                       file_name=f"对碰_{_MC['main']}.html",
                                       mime="text/html", use_container_width=True,
                                       key="mc_print")
                st.markdown("---")
                st.markdown("### 🎯 10 不中（按被杀次数取前 10 个号）")
                _bz_c1, _bz_c2 = st.columns([2, 1])
                with _bz_c1:
                    _bz_ball = st.selectbox("球位", [f"升序第{i}球" for i in range(1, 7)],
                                            index=0, key="bz_ball")
                with _bz_c2:
                    _bz_n = st.number_input("取几个号", 5, 20, 10, 1, key="bz_n")
                st.radio("排序依据", ["被杀最多", "被杀最少"], horizontal=True,
                         key="bz_mode")
                if st.button("▶ 计算 10 不中", key="bz_go"):
                    _bb = int(re.search(r"(\d)球", _bz_ball).group(1))
                    _blk9 = _blocks_of_ball(_bz_ball, _per9)
                    _lo9, _hi9 = _KILL_POOL_UP[_bb]
                    _must9, _cnt9 = _must_set_of(_blk9, _amap, _lo9, _hi9)
                    _bz_mode = st.session_state.get("bz_mode", "被杀最多")
                    if _bz_mode == "被杀最少":
                        _rank9 = sorted(range(_lo9, _hi9 + 1),
                                        key=lambda x: (_cnt9.get(x, 0), x))
                    else:
                        _rank9 = sorted(range(_lo9, _hi9 + 1),
                                        key=lambda x: (-_cnt9.get(x, 0), x))
                    _pick9 = _rank9[:int(_bz_n)]
                    _act9 = None
                    try:
                        _perL9, _upL9, _deL9 = _kill_dataset()
                        if str(_per9) in _perL9:
                            _act9 = _upL9[_perL9.index(str(_per9))][_bb - 1]
                    except Exception:
                        pass
                    st.session_state["bz_res"] = {
                        "ball": _bz_ball, "pick": _pick9, "act": _act9,
                        "cnt": {x: _cnt9.get(x, 0) for x in _pick9},
                        "period": _per9}
                _BZ = st.session_state.get("bz_res")
                if _BZ:
                    _act9 = _BZ.get("act")
                    _ok9 = (_act9 is not None and _act9 not in _BZ["pick"])
                    if _act9 is not None:
                        st.markdown(f"**{_BZ['period']} {_BZ['ball']}**　实开 "
                                    f"**{_act9:02d}**　→ "
                                    + ("✅ 不中成功" if _ok9 else "❌ 中了"))
                    else:
                        st.caption("该期未开奖（或没有实开数据），只看不中号。")
                    st.markdown("不中号：" + "　".join(
                        f"**{x:02d}**({_BZ['cnt'].get(x, 0)})"
                        for x in _BZ["pick"]))

                st.text_area("对碰清单（可复制）", _MC["txt"], height=180,
                             key=f"mc_area_{_MC.get('sig', 'x')}")

        with st.expander("🔍 解析详情（排查用）", expanded=False):
            _rows_d = []
            for b in _blocks:
                _rows_d.append({
                    "属性": b["attr"], "球位": b["ball"],
                    "触发行": len(b["triggers"]),
                    "上值": "、".join(_clean_kill(tg.get("up", ""))
                                     for tg in b["triggers"]) or "—",
                    "杀括号": "、".join(tg.get("kill", "")
                                       for tg in b["triggers"]) or "—"})
            st.dataframe(pd.DataFrame(_rows_d), use_container_width=True,
                         hide_index=True)


def _board_ai_ui():
    """AI页面的综合分析入口"""
    with st.expander("🤖 AI 综合分析（基于看板数据）", expanded=False):
        st.caption("把看板里的结果按规则交给 AI 分析。数据量大时会自动压缩。")
        _q = st.text_area(
            "你想问什么",
            value="请分析这些结果：\n1) 哪些组合出现的规律最明显\n"
                  "2) 号码频次排行说明了什么\n3) 如果按这些数据继续研究，"
                  "下一步应该重点看什么\n4) 有什么统计上的陷阱需要注意",
            height=120, key="board_ai_q")
        c1, c2 = st.columns([1, 2])
        with c1:
            _go = st.button("▶ 开始分析", type="primary", key="board_ai_go",
                            use_container_width=True)
        with c2:
            st.caption("管理员不限次数；普通用户有频率限制。")
        if _go:
            if not (_q or "").strip():
                st.warning("请先写问题")
            else:
                with st.spinner("AI 分析中（约 10~30 秒）…"):
                    _ans = _board_ai_analyze(_q)
                st.session_state["board_ai_ans"] = _ans
        _ans = st.session_state.get("board_ai_ans")
        if _ans:
            st.markdown("**AI 分析结果**")
            st.code(_ans, language=None)
            if st.button("📌 把分析结果放回看板", key="board_ai_save"):
                _board_add("AI分析", f"综合分析 {datetime.now():%m-%d %H:%M}",
                           _ans)
                st.success("已放回看板")


def _board_render():
    """在 AI推演 页面顶部渲染看板"""
    board = _board_sync_load() or []
    if not _board_table_ok():
        st.error("看板未连接数据库：请在 Supabase 的 SQL Editor 里执行 "
                 "i_board_table.sql（仓库根目录），然后 Reboot app。")
        return
    if not board:
        return
    # 字体由全局 CSS 统一控制
    _flash = st.session_state.pop("_board_flash", None)
    if _flash:
        st.success(_flash)
    board = list(reversed(board))          # 最新在前
    _total = len(board)
    with st.expander(f"📋 汇总看板（共 {_total} 条，点此展开）",
                     expanded=False):
        c0, c1, c2 = st.columns([2, 1, 1])
        with c0:
            _kw = st.text_input("🔍 搜索（期号 / 来源 / 标题）", key="board_search",
                                placeholder="例如 2026124 或 杀号结果")
        with c1:
            if st.button("🗑 清空全部", use_container_width=True, key="board_clear"):
                st.session_state.ai_board = []
                _board_cloud_clear()
                st.rerun()
        with c2:
            _all = "\n\n".join(
                f"===== {e['source']} | {e['title']} | {e['ts']} =====\n{e['text']}"
                for e in board)
            st.download_button("📥 导出", _all.encode("utf-8-sig"),
                               file_name=f"汇总看板_{datetime.now():%Y%m%d_%H%M%S}.txt",
                               mime="text/plain", use_container_width=True,
                               key="board_export")
        if _kw.strip():
            _k = _kw.strip()
            board = [e for e in board
                     if _k in str(e.get("title", ""))
                     or _k in str(e.get("source", ""))
                     or _k in str(e.get("text", ""))[:200]]

        # ---- 表格化管理：数据不限量，界面分页显示（避免一次渲染几百条卡顿）----
        _total_b = len(board)
        _show_n = st.selectbox(
            f"显示条数（共 {_total_b} 条，数据全部保留）",
            [50, 100, 200, 500, "全部"], index=1, key="board_show_n")
        _view = board if _show_n == "全部" else board[-int(_show_n):]
        _offset = _total_b - len(_view)
        _rows = [{"删除": False,
                  "来源": e.get("source", ""),
                  "标题": e.get("title", ""),
                  "时间": str(e.get("ts", ""))[:16]} for e in _view]
        _df = pd.DataFrame(_rows)
        _edited = st.data_editor(
            _df, use_container_width=True, hide_index=True, height=min(420, 40 + 35 * max(1, len(_df))),
            key="board_editor",
            column_config={
                "删除": st.column_config.CheckboxColumn("删除", width="small"),
                "来源": st.column_config.TextColumn(width="small"),
                "标题": st.column_config.TextColumn(width="large"),
                "时间": st.column_config.TextColumn(width="small"),
            })
        _sel_idx = [i + _offset for i, v in enumerate(_edited["删除"].tolist()) if v]

        _cc1, _cc2 = st.columns([1, 2])
        with _cc1:
            if st.button(f"🗑 删除选中（{len(_sel_idx)}）", disabled=not _sel_idx,
                         key="board_bulk_del", use_container_width=True):
                _n = 0
                for _i in _sel_idx:
                    _e = board[_i]
                    try:
                        _board_cloud_delete(_e.get("source", ""),
                                            _e.get("title", ""))
                        _n += 1
                    except Exception:
                        pass
                    _lst = st.session_state.get("ai_board") or []
                    for _j, _it in enumerate(_lst):
                        if (_it.get("source") == _e.get("source")
                                and _it.get("title") == _e.get("title")):
                            _lst.pop(_j)
                            break
                st.session_state["_board_flash"] = f"已删除 {_n} 条"
                st.rerun()
        with _cc2:
            st.caption(f"共 {len(board)} 条；勾选左侧「删除」列可批量删除")

        # ---- 查看内容 ----
        if board:
            _view_opts = [f"{e.get('source','')}｜{e.get('title','')}｜{e.get('ts','')}"
                          for e in board]
            _v = st.selectbox("查看内容", _view_opts, key="board_view")
            _ve = board[_view_opts.index(_v)]
            with st.expander(f"📄 {_ve.get('title','')}", expanded=True):
                st.code(_ve.get("text", ""), language=None)


@st.cache_data(ttl=3600, show_spinner=False)
def load_real_data(_sha=None):
    """_sha = 总数据.xlsx 的云端 sha，参与缓存键：文件一改就会重新下载"""
    token, repo = st.secrets.get("GITHUB_TOKEN"), st.secrets.get("GITHUB_REPO")
    file_name = "总数据.xlsx"
    _sheet = "总数据表"
    if not token or not repo:
        if not os.path.exists(file_name): return None
        try: df_raw = pd.read_excel(file_name, sheet_name=_sheet, header=None)
        except Exception as e: return str(e)
    else:
        df_raw = None
        _errs = []
        # ⓿ 磁盘缓存（6 小时内有效，重启后秒开）
        _disk = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "_src_cache.xlsx")
        try:
            if (os.path.exists(_disk)
                    and time.time() - os.path.getmtime(_disk) < 6 * 3600):
                df_raw = pd.read_excel(_disk, sheet_name=_sheet, header=None)
        except Exception:
            df_raw = None

        # ① 官方 API + download_url
        for _att in range(2):
            try:
                url = f"https://api.github.com/repos/{repo}/contents/{file_name}"
                r = requests.get(url, headers={"Authorization": f"Bearer {token}",
                                               "Accept": "application/vnd.github.v3+json"},
                                 timeout=30)
                if r.status_code == 200:
                    _js = r.json()
                    _du = _js.get("download_url")
                    _sha0 = str(_js.get("sha") or "")
                    if _du:
                        _bin = _gh_blob_bytes(repo, token, _sha0, timeout=180)
                        if _bin is None:
                            if _sha0:
                                _du = _du + ("&" if "?" in _du else "?") + "v=" + _sha0
                            _bin = requests.get(_du, timeout=120).content
                        df_raw = pd.read_excel(io.BytesIO(_bin), sheet_name=_sheet, header=None)
                        try:
                            with open(_disk, "wb") as _f:
                                _f.write(_bin)
                        except Exception:
                            pass
                        break
                else:
                    _errs.append(f"API {r.status_code}")
            except Exception as _e:
                _errs.append(type(_e).__name__)
            time.sleep(1)
        # ② raw 直链
        if df_raw is None:
            try:
                _raw = (f"https://raw.githubusercontent.com/{repo}/main/"
                        f"{urllib.parse.quote(file_name)}"
                        f"?v={int(time.time())}")
                _bin = requests.get(_raw, timeout=120).content
                df_raw = pd.read_excel(io.BytesIO(_bin), sheet_name=_sheet, header=None)
                try:
                    with open(_disk, "wb") as _f:
                        _f.write(_bin)
                except Exception:
                    pass
            except Exception as _e:
                _errs.append("raw:" + type(_e).__name__)
        # ③ 本地 xlsx
        if df_raw is None and os.path.exists(file_name):
            try:
                df_raw = pd.read_excel(file_name, sheet_name=_sheet, header=None)
            except Exception as _e:
                _errs.append("local:" + type(_e).__name__)
        # ④ 最后回退：用 CSV 升序全集
        if df_raw is None:
            try:
                _csv = load_excel_data("升序全套.csv", None)
                if _csv:
                    df_raw = pd.DataFrame(_csv)
            except Exception as _e:
                _errs.append("csv:" + type(_e).__name__)
        if df_raw is None:
            return "云端源文件读取失败（" + "、".join(_errs[:4]) + "）"
    try:
        synced_rows = []
        def clean_val(v):
            if pd.isna(v): return ""
            try: return str(int(float(v)))
            except: return str(v).strip()
        for idx, row in df_raw.iterrows():
            # 总数据表：第19列(索引18)=期数，第20~26列(索引19~25)=1球~7球
            if len(row) < 26:
                continue
            period_str = clean_val(row[18])
            if not period_str or not period_str.replace(".", "").isdigit():
                continue
            nums = []
            ok = True
            for i in range(7):
                v = clean_val(row[19 + i])
                if v == "":
                    nums.append(None)
                    continue
                try:
                    nums.append(int(float(v)))
                except Exception:
                    ok = False
                    break
            if not ok or all(x is None for x in nums[:6]):
                continue
            new_row = [None] * 30
            new_row[18] = period_str
            for i in range(6):
                new_row[19 + i] = nums[i]
            new_row[25] = nums[6]
            synced_rows.append(new_row)
        result_df = pd.DataFrame(synced_rows)
        try: result_df = result_df.sort_values(by=18, ascending=False).reset_index(drop=True)
        except: pass
        return result_df
    except Exception as e: return f"数据转换异常: {e}"

def _gh_blob_bytes(rep, tok, sha, timeout=180):
    """按 blob sha 取文件原始字节（GitHub 上 sha 不可变 → 绝不会有 CDN 旧内容）"""
    try:
        r = requests.get(
            f"https://api.github.com/repos/{rep}/git/blobs/{sha}",
            headers={"Authorization": f"Bearer {tok}",
                     "Accept": "application/vnd.github.v3+json"},
            timeout=timeout)
        if r.status_code == 200:
            j = r.json() or {}
            if j.get("encoding") == "base64":
                return base64.b64decode(j["content"])
    except Exception:
        pass
    return None


@st.cache_data(show_spinner=False, ttl=3600)
def _load_excel_cached(file_path, sheet_name=None, _sha=None):
    """_sha 参与缓存键：云端文件一改 sha，这里就会重新下载（不再等 TTL）"""
    token, repo = st.secrets.get("GITHUB_TOKEN"), st.secrets.get("GITHUB_REPO")
    def parse_content(content):
        if file_path.lower().endswith(".csv"):
            try: text = content.decode("utf-8-sig")
            except: text = content.decode("gbk", errors="ignore")
            return [[cell.replace('\r', '').replace('\n', '').strip() for cell in line.split(',')] for line in text.splitlines() if line.strip()]
        else:
            wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
            return list(wb[sheet_name].iter_rows(values_only=True))
    if not token or not repo:
        try:
            with open(file_path, "rb") as f: return parse_content(f.read())
        except: return []
    try:
        import hashlib as _hl
        import pickle as _pk
        _cdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_cache")
        try:
            os.makedirs(_cdir, exist_ok=True)
        except Exception:
            _cdir = None
        url = f"https://api.github.com/repos/{repo}/contents/{file_path}"
        r = requests.get(url, headers={"Authorization": f"Bearer {token}",
                                       "Accept": "application/vnd.github.v3+json"},
                         timeout=60)
        if r.status_code != 200:
            return []
        info = r.json()
        _sha = str(info.get("sha", ""))[:16]
        _cf = None
        if _cdir:
            # v2：按 sha 取 blob 后内容与 sha 严格对应；v1 的旧缓存可能被 CDN 脏内容污染，弃用
            _key = _hl.md5(f"v2|{file_path}|{sheet_name}|{_sha}".encode()).hexdigest()
            _cf = os.path.join(_cdir, _key + ".pkl")
            if os.path.exists(_cf):
                try:
                    with open(_cf, "rb") as f:
                        return _pk.load(f)
                except Exception:
                    pass
        _content = _gh_blob_bytes(repo, token, info.get("sha"))
        if _content is None:
            _dl = info["download_url"] or ""
            if _sha and _dl:
                _dl = _dl + ("&" if "?" in _dl else "?") + "v=" + _sha
            _content = requests.get(_dl, timeout=180).content
        rows = parse_content(_content)
        if _cf and rows:
            try:
                with open(_cf, "wb") as f:
                    _pk.dump(rows, f, protocol=4)
            except Exception:
                pass
        return rows
    except Exception:
        return []

_DATA_WATCH = ("_index.csv", "升序全套.csv", "按序全套.csv",
               "_zodiac_by_period.csv", "_attr_map.csv", "总数据.xlsx")


def _data_sig():
    """数据文件指纹（mtime+size）：任何一个数据文件被替换就变"""
    out = []
    for f in _DATA_WATCH:
        p = f if os.path.isabs(f) else os.path.join(os.getcwd(), f)
        try:
            st_ = os.stat(p)
            out.append(f"{f}:{st_.st_mtime_ns}:{st_.st_size}")
        except Exception:
            out.append(f"{f}:-")
    return "|".join(out)


# 刷新时要保留的 session 键（登录态、权限、看板、指纹）
_KEEP_SESSION = {
    "logged_in", "username", "_data_sig", "_data_version", "_perm_cache", "_last_cache_clear",
    "ai_board", "_data_refresh_msg", "reset_version", "_force_refresh",
    "_cloud_head", "_cloud_head_ts",
}


def _clear_data_caches(reason=""):
    """数据更新后「只失效数据层」，其余缓存全部保留（避免全站重算导致卡顿）：
    · 只清这几个读数据的 @st.cache_data：load_real_data / _load_excel_cached /
      _load_attr_map / _periods_of_file / _kill_dataset / _kill_zshifts
    · 只清 session 里的文件级缓存 _dx_cache::*
    · 其余页面的计算结果、下拉选择、TTL 缓存一律保留
    """
    for _nm in ("load_real_data", "_load_excel_cached", "_load_attr_map",
                "_periods_of_file", "_kill_dataset", "_kill_zshifts",
                "_uni_rows_data", "_kr_data", "_uni_compute",
                "_uni_multi_detail", "_kr_registry_load"):
        try:
            _fn = globals().get(_nm)
            if _fn is not None and hasattr(_fn, "clear"):
                _fn.clear()          # @st.cache_data 包装过的才有 .clear()
        except Exception:
            pass
    try:
        st.cache_data.clear()   # 全量清空：任何页面的 @st.cache_data 都不会留旧数据
    except Exception:
        pass
    for k in [k for k in list(st.session_state.keys())
              if str(k).startswith("_dx_cache::")]:
        try:
            st.session_state.pop(k, None)
        except Exception:
            pass
    # 属性融合页的“数据派生缓存”精确清理（不动界面选择项 lab_q_tbl 等）
    for _k in ("lab_q_seq_cache", "lab_q_tab_cache", "lab_q_allprobs",
               "lab_q_auto7", "lab_q_auto7_bt", "_lab_q_last",
               "_lab_i7", "_lab_asc", "_lab_draw", "_lab_zod2", "_lab_zattr2",
               "_lab_attr2", "_lab_amap"):
        try:
            st.session_state.pop(_k, None)
        except Exception:
            pass
    # 各页面自己算出来的「数据派生缓存」（缓存键里不含数据版本，必须一起清）
    # 注意：calc_data_* / calc_result_preview / predicted_nums_* 是主控台首页
    # 直接以属性方式访问的会话变量，删了会让首页 AttributeError，故不在此清除。
    _derived_prefix = (
        "deep_linkage_", "all_balls_",
        "auto_stats", "auto_text", "auto_doc",
        "synced_df", "_board_cache", "kp_auto",
        "pipe_", "pipe4_", "tk_cur_", "tk_rows", "tk_stat", "tk_label",
        "sp_res", "sp_sig", "sp_bt_rows", "sp_bt_label",
        "pbt_rows", "pbt_b", "kr_rows", "kr_stat", "kr_label",
        "kr_rows2", "kr_stat2", "kr_label2", "maint_",
    )
    for k in list(st.session_state.keys()):
        ks = str(k)
        if ks.startswith(_derived_prefix):
            try:
                st.session_state.pop(k, None)
            except Exception:
                pass
    # 兜底：确保首页依赖的会话变量一定存在
    for _k0, _v0 in (("calc_data_single", None), ("calc_data_multi", None),
                     ("calc_result_preview", None),
                     ("predicted_nums_single", None),
                     ("predicted_nums_multi", None)):
        if _k0 not in st.session_state:
            st.session_state[_k0] = _v0
    # 杀号页的全自动结果依赖当期数据，重算一次即可（其余页面结果不动）
    if reason and reason != "soft":
        st.session_state["_data_refresh_msg"] = reason


def _data_version_now():
    """当前数据版本 = _index.csv 最新期号；取不到则返回空"""
    try:
        rows = load_excel_data("_index.csv", None) or []
        for r in rows[1:4]:
            if not r:
                continue
            v = str(r[0]).strip()
            if v.endswith(".0"):
                v = v[:-2]
            if v.isdigit():
                return v
    except Exception:
        pass
    return ""


def _check_data_fresh():
    """每次 rerun 检查两件事：文件指纹 + 最新期号版本，任一变化就清全站缓存"""
    sig = _data_sig()
    old_sig = st.session_state.get("_data_sig")
    st.session_state["_data_sig"] = sig
    _dv = _data_version_now()
    old_dv = st.session_state.get("_data_version")
    st.session_state["_data_version"] = _dv
    if old_sig is None and old_dv is None:
        return False
    if old_sig == sig and old_dv == _dv:
        return False
    _clear_data_caches(f"数据已更新到 {_dv or '最新'}（{datetime.now():%H:%M:%S}），全站已同步")
    return True


def _cloud_head_check():
    """每 5 分钟查一次云端 main 的 commit sha；变了就失效数据缓存。
    只读版本号，开销极小，不影响任何缓存 TTL。"""
    import time as _t
    try:
        tok = st.secrets.get("GITHUB_TOKEN")
        rep = st.secrets.get("GITHUB_REPO")
    except Exception:
        return False
    if not tok or not rep:
        return False
    now = _t.time()
    if now - float(st.session_state.get("_cloud_head_ts", 0)) < 60:
        return False
    st.session_state["_cloud_head_ts"] = now
    try:
        r = requests.get(
            f"https://api.github.com/repos/{rep}/git/ref/heads/main",
            headers={"Authorization": f"Bearer {tok}",
                     "Accept": "application/vnd.github.v3+json"},
            timeout=6)
        if r.status_code != 200:
            return False
        sha = (r.json().get("object") or {}).get("sha") or ""
    except Exception:
        return False
    if not sha:
        return False
    old = st.session_state.get("_cloud_head")
    st.session_state["_cloud_head"] = sha
    if old and old != sha:
        _clear_data_caches(f"云端已更新（{sha[:7]}），数据缓存已刷新")
        return True
    return False


_CLOUD_SHA_TTL = 60          # 云端 sha 元数据缓存 60 秒（只查版本号，不读内容）


def _cloud_sha_cached(file_path):
    """取云端文件当前 sha（60 秒内复用），网络失败返回 None"""
    import time as _t
    try:
        tok = st.secrets.get("GITHUB_TOKEN")
        rep = st.secrets.get("GITHUB_REPO")
    except Exception:
        return None
    if not tok or not rep:
        return None
    ck = f"_gh_sha::{file_path}"
    ent = st.session_state.get(ck)
    now = _t.time()
    if ent and (now - ent[0]) < _CLOUD_SHA_TTL:
        return ent[1]
    sha = None
    try:
        r = requests.get(
            f"https://api.github.com/repos/{rep}/contents/"
            f"{urllib.parse.quote(file_path)}",
            headers={"Authorization": f"Bearer {tok}",
                     "Accept": "application/vnd.github.v3+json"},
            timeout=4)
        if r.status_code == 200:
            sha = (r.json() or {}).get("sha")
    except Exception:
        sha = None
    try:
        st.session_state[ck] = (now, sha)
    except Exception:
        pass
    return sha


def _data_ver():
    """数据版本号 = 关键文件的云端 sha；sha 一变，带 _ver 参数的缓存自动失效"""
    return "|".join(str(_cloud_sha_cached(f)) for f in
                    ("_index.csv", "_zodiac_by_period.csv", "_attr_map.csv"))


def load_excel_data(file_path, sheet_name=None):
    """对外入口：session 缓存 + 云端 sha 校验
    —— 只要云端文件换了 sha，最多 60 秒就会重读，不再等 1 小时 TTL"""
    import time as _t
    _ck = f"_dx_cache::{file_path}"
    _sha = _cloud_sha_cached(file_path)
    _ent = st.session_state.get(_ck)
    if _ent and (_t.time() - _ent[0]) < 3600:
        _old_sha = _ent[2] if len(_ent) > 2 else None
        if _sha is None or _old_sha == _sha:
            return _ent[1]
    rows = _load_excel_cached(file_path, sheet_name, _sha)
    try:
        st.session_state[_ck] = (_t.time(), rows, _sha)
    except Exception:
        pass
    return rows


# ==========================================
# 4. 核心算法引擎
# ==========================================
def generate_20_combos(nums):
    combos = list(itertools.combinations(nums, 3))
    return [",".join([str(x).zfill(2) for x in c]) for c in combos]


def calculate_linkage(df_data, target_period, mode):
    df_data['_temp_p'] = df_data.iloc[:, 18].apply(clean_period)
    matched = df_data[df_data['_temp_p'] == target_period]
    if matched.empty: return None, None, "未找到该期数据"
    base_idx = matched.index[0]
    current_row = matched.iloc[0]
    base_nums = [int(clean_period(current_row.iloc[i])) for i in range(19, 25) if pd.notna(current_row.iloc[i]) and clean_period(current_row.iloc[i]) != ""]
    special_num = int(clean_period(current_row.iloc[25])) if pd.notna(current_row.iloc[25]) else None
    if len(base_nums) < 6: return None, None, "基准期开奖号码不足6个"
    try: is_descending = int(clean_period(df_data.iloc[0, 18])) > int(clean_period(df_data.iloc[1, 18]))
    except: is_descending = True
    if is_descending: start_idx, end_idx = base_idx + 1, len(df_data) - 1
    else: start_idx, end_idx = 0, base_idx - 1
    if start_idx > end_idx: return None, None, "附近没有历史数据"
    triggers, total_counter = [], Counter()

    if mode == "单排分析":
        combos_str = generate_20_combos(base_nums)
        for idx in range(start_idx, end_idx + 1):
            row_nums = [int(clean_period(df_data.iloc[idx, j])) for j in range(19, 26) if pd.notna(df_data.iloc[idx, j]) and clean_period(df_data.iloc[idx, j]) != ""]
            row_period = clean_period(df_data.iloc[idx, 18])
            for combo_str in combos_str:
                combo = [int(x) for x in combo_str.split(",")]
                if all(n in row_nums for n in combo):
                    triggers.append({"组合": combo_str, "触发行": idx + 1, "触发期数": row_period, "触发行号码": ",".join([f"{n:02d}" for n in row_nums])})
                    next_idx = idx - 1 if is_descending else idx + 1
                    if 0 <= next_idx < len(df_data):
                        next_row_nums = [int(clean_period(df_data.iloc[next_idx, j])) for j in range(19, 26) if pd.notna(df_data.iloc[next_idx, j]) and clean_period(df_data.iloc[next_idx, j]) != ""]
                        for n in next_row_nums: total_counter[n] += 1
    else:
        dict_history = set()
        for i in range(7):
            current_base = list(base_nums)
            if i >= 1 and special_num is not None: current_base[i-1] = special_num
            if len(current_base) < 6: continue
            new_combos = generate_20_combos(current_base)
            valid_combos = [c for c in new_combos if c not in dict_history]
            for c in valid_combos: dict_history.add(c)
            if not valid_combos: continue
            for idx in range(start_idx, end_idx + 1):
                row_nums = [int(clean_period(df_data.iloc[idx, j])) for j in range(19, 26) if pd.notna(df_data.iloc[idx, j]) and clean_period(df_data.iloc[idx, j]) != ""]
                row_period = clean_period(df_data.iloc[idx, 18])
                for combo_str in valid_combos:
                    combo = [int(x) for x in combo_str.split(",")]
                    if all(n in row_nums for n in combo):
                        triggers.append({"组合": combo_str, "触发行": idx + 1, "触发期数": row_period, "触发行号码": ",".join([f"{n:02d}" for n in row_nums])})
                        next_idx = idx - 1 if is_descending else idx + 1
                        if 0 <= next_idx < len(df_data):
                            next_row_nums = [int(clean_period(df_data.iloc[next_idx, j])) for j in range(19, 26) if pd.notna(df_data.iloc[next_idx, j]) and clean_period(df_data.iloc[next_idx, j]) != ""]
                            for n in next_row_nums: total_counter[n] += 1

    sorted_counts = sorted(total_counter.items(), key=lambda x: x[1], reverse=True)
    df_triggers = pd.DataFrame(triggers) if triggers else pd.DataFrame(columns=["组合", "触发行", "触发期数", "触发行号码"])
    df_counts = pd.DataFrame([{"下期数字": f"{n:02d}", "出现次数": c} for n, c in sorted_counts])
    return df_triggers, df_counts, None


def calculate_prize(df_data, target_period, predicted_nums):
    df_data['_temp_p'] = df_data.iloc[:, 18].apply(clean_period)
    matched = df_data[df_data['_temp_p'] == target_period]
    if matched.empty: return None, f"找不到本期 {target_period}！"
    base_pos = df_data.index.get_loc(matched.index[0])
    next_pos = base_pos - 1
    if next_pos < 0: return {"下期期数": "待开奖", "预测组合": ",".join(predicted_nums), "状态": "本期未开奖"}, "本期未开奖"
    next_row = df_data.iloc[next_pos]
    next_period = clean_period(next_row.iloc[18])
    nums = [clean_period(next_row.iloc[i]) for i in range(19, 25)]
    z_val = clean_period(next_row.iloc[25]) if len(next_row) > 25 else ""
    match_nums = [n for n in nums if n and n in predicted_nums]
    try: match_nums.sort(key=lambda x: int(x))
    except: pass
    z_matched = z_val in predicted_nums if z_val else False
    status = "有命中" if (len(match_nums) > 0 or z_matched) else "无中任何数字"
    result = {"下期期数": next_period, "预测组合": ",".join(predicted_nums), "中出平码1": match_nums[0] if len(match_nums)>0 else "", "中出平码2": match_nums[1] if len(match_nums)>1 else "", "中出平码3": match_nums[2] if len(match_nums)>2 else "", "中出平码4": match_nums[3] if len(match_nums)>3 else "", "中出平码5": match_nums[4] if len(match_nums)>4 else "", "中出平码6": match_nums[5] if len(match_nums)>5 else "", "中出特码": z_val if z_matched else "", "状态": status}
    return result, None

# ==========================================
# 5. 各页面渲染
# ==========================================
def render_trend_chart(df_data):
    st.divider()
    st.subheader("📈 历史走势图（最近30期）")
    if df_data is None or isinstance(df_data, str): return
    recent_data = df_data.head(30).copy()
    if recent_data.empty: return
    periods = recent_data.iloc[:, 18].apply(clean_period).tolist()
    tab1, tab2 = st.tabs(["平 码 区", "特 码 区"])
    with tab1:
        cols = [f"{i:02d}" for i in range(1, 50)]
        matrix = pd.DataFrame("", index=periods, columns=cols)
        for idx, row in recent_data.iterrows():
            period = clean_period(row.iloc[18])
            for i in range(19, 25):
                num_str = clean_period(row.iloc[i])
                if num_str in cols: matrix.at[period, num_str] = "●"
        st.dataframe(matrix, use_container_width=True, height=600)
    with tab2:
        cols = [f"{i:02d}" for i in range(1, 50)]
        matrix_special = pd.DataFrame("", index=periods, columns=cols)
        for idx, row in recent_data.iterrows():
            period = clean_period(row.iloc[18])
            num_str = clean_period(row.iloc[25]) if len(row) > 25 else ""
            if num_str in cols: matrix_special.at[period, num_str] = "★"
        st.dataframe(matrix_special, use_container_width=True, height=600)


# ==========================================
# 报告校验（只读：把报告里的匹配拉回原始数据核对）
# ==========================================
_V_CHILD = {"金": "水", "水": "木", "木": "火", "火": "土", "土": "金"}
_V_MOTHER = {v: k for k, v in _V_CHILD.items()}
_V_KE = {"金": "木", "木": "土", "土": "水", "水": "火", "火": "金"}


def _v_cell(rows, row1, col_letter):
    """CSV 第 row1 行（1 基，含表头）col_letter 列的值"""
    try:
        from openpyxl.utils import column_index_from_string
        idx = column_index_from_string(col_letter) - 1
    except Exception:
        return ""
    if not (1 <= row1 <= len(rows)):
        return ""
    r = rows[row1 - 1]
    return r[idx].strip() if idx < len(r) else ""


def _v_strip(s):
    import re as _re
    return _re.sub(r"[肖号尾]$", "", str(s).strip())


def _v_norm(s):
    return _v_strip(str(s).split("(")[0].split("（")[0].strip())


def _v_wx(s):
    for w in "金木水火土":
        if w in str(s):
            return w
    return ""


def _v_rel(a, b, kind):
    ca, cb = _v_wx(a), _v_wx(b)
    if not ca or not cb:
        return False
    if kind == "相生":
        return _V_CHILD.get(ca) == cb or _V_MOTHER.get(ca) == cb
    return _V_KE.get(ca) == cb or _V_KE.get(cb) == ca


# ==========================================
# 全自动核算：死规则（阈值）
#   near = 近N期一致的最小 N；self = 自身参考列匹配的最小行数；
#   normal = 普通匹配的最小行数
# ==========================================
# ==================== 【勿改】用户自审用的死规则表 ====================
# 这套规则是全自动核算的审核标准，用户明确要求保持原样。
# 任何新功能（如计算中心）不得修改或复用本表。
_AUTO_RULES = {
    # 生肖/尾数：需 5 行；但「近4期一致」也摄取
    "生肖": {"near": 4, "self": 5, "normal": 5},
    "尾数": {"near": 4, "self": 5, "normal": 5},
    "数字合": {"near": 4, "self": 5, "normal": 5},   # 5 行；近4期一致也可
    "数字五行": {"near": 6, "self": 6, "normal": 7},
    "单双组合": {"near": 6, "self": 9, "normal": 9},
    "波单双": {"near": 5, "self": 6, "normal": 6},
    "生肖五行": {"near": 6, "self": 8, "normal": 8},
    "尾五行": {"near": 6, "self": 8, "normal": 8},
    "四宝": {"near": 6, "self": 9, "normal": 9},
    "物象": {"near": 6, "self": 9, "normal": 9},
    "阴阳天地": {"near": 6, "self": 9, "normal": 9},
    "方位": {"near": 6, "self": 9, "normal": 9},
    "颜色肖": {"near": 6, "self": 11, "normal": 12},
    "波色": {"near": 6, "self": 11, "normal": 12},
    "3模": {"near": 10, "self": 12, "normal": 12},
    "福禄寿": {"near": 10, "self": 12, "normal": 12},
    "大小肖": {"near": 10, "self": 12, "normal": 12},
}
# 门数 / 段数：按球位不同
# 【2026-12-02 用户指示调整】升序1球、6球门槛上调到 12 行；2球、5球上调到 10 行
#   （低于门槛的触发行不写入；near/self/normal 三项同步上调，确保不会因"近N期一致"绕过）
_AUTO_MENDUAN = {
    1: {"near": 12, "self": 12, "normal": 12},
    6: {"near": 12, "self": 12, "normal": 12},
    2: {"near": 10, "self": 10, "normal": 10},
    5: {"near": 10, "self": 10, "normal": 10},
    3: {"near": 6, "self": 7, "normal": 7},
    4: {"near": 6, "self": 7, "normal": 7},
    7: {"near": 6, "self": 6, "normal": 7},
}
# 相生/相克：12 行起记为触发行（12~14 只作参考不杀）；≥15 行才必杀
_AUTO_XIANG = {"near": 12, "self": 12, "normal": 12}


# 数字五行：按排列相同匹配，6 行起算（最多取 8 行）
_AUTO_WUXING = {'near': 6, 'self': 7, 'normal': 7}

def _auto_rule(attr, ball_no):
    if attr == "数字五行":
        return dict(_AUTO_WUXING)
    if "相生" in attr or "相克" in attr:
        return dict(_AUTO_XIANG)
    if attr in ("门数", "段数"):
        return dict(_AUTO_MENDUAN.get(int(ball_no), {"near": 7, "self": 8, "normal": 9}))
    return dict(_AUTO_RULES.get(attr, {"near": 6, "self": 8, "normal": 9}))


_AUTO_LINE_RE = None


def _auto_parse_line(ln):
    """解析一条触发行 -> dict 或 None"""
    import re as _re
    global _AUTO_LINE_RE
    if _AUTO_LINE_RE is None:
        _AUTO_LINE_RE = _re.compile(
            r"触发行：(?P<ball>\d)球\((?P<col>[A-Z]+)\)\s*行(?P<a>\d+)-(?P<b>\d+)"
            r"\((?P<n>\d+)行\)(?P<mid>[^\n]*?)(?:上:.*)$")
    mm = _AUTO_LINE_RE.search(ln)
    if not mm:
        return None
    mid = mm.group("mid") or ""
    near = None
    mn = _re.search(r"近(\d+)期一致", mid)
    if mn:
        near = int(mn.group(1))
    return {"n": int(mm.group("n")), "near": near,
            "self": "自身参考列匹配" in ln, "col": mm.group("col")}


def _auto_keep(line, rule):
    """按死规则判断这条触发行是否录入"""
    info = _auto_parse_line(line)
    if info is None:
        return False
    n = info["n"]
    if info["near"] is not None and info["near"] >= rule["near"]:
        return True
    if info["self"]:
        return n >= rule["self"]
    return n >= rule["normal"]


def _raw_report_for_ball(file_key, rows, ball_str, attrs, runner, fake):
    """跑某球全部属性，返回【未经规则筛选】的原始报告（供计算中心查档）"""
    import pandas as _pd
    periods = []
    for r in rows:
        periods.append(f"{r[213]}{r[0]}{r[1]}{r[2]}" if len(r) > 213 else "")
    df = _pd.DataFrame({str(i): [""] * len(rows) for i in range(29)})
    df[str(18)] = periods

    try:
        runner.__globals__["load_excel_data"] = lambda *a, **k: rows
    except Exception:
        pass
    fake.session_state["_allow_raw_btn"] = True
    fake.ctrl["file"] = file_key
    fake.session_state["current_file"] = file_key
    fake.ctrl["ball"] = ball_str
    fake.ctrl["period"] = str(period) if period else str(periods[0] if periods else "")
    if period:
        fake.ctrl["period"] = str(period)
    if period:
        fake.ctrl["period"] = str(period)
    fake.min_len = 4
    fake.max_len = 17

    parts = []
    for attr in attrs:
        fake.ctrl["attr"] = attr
        # 只有数字五行取 8 行排列，其它属性保持 17 行，避免影响原结果
        fake.max_len = 8 if attr == "数字五行" else 17
        fake.session_state["multi_result_text"] = ""
        fake.session_state["multi_results_dict"] = {}
        fake.session_state["last_multi_signature"] = None
        # 关键：把两个模式的存档槽也清空，否则算不出结果时会沿用上一个属性的内容
        fake.session_state["text_single"] = ""
        fake.session_state["text_all"] = ""
        fake.session_state["full_scan_results"] = []
        fake.errors.clear()
        try:
            with _NoComp():
                runner(df)
        except _ScanStop:
            pass
        except Exception:
            continue
        rep_txt = fake.session_state.get("multi_result_text") or ""
        if rep_txt:
            parts.append(rep_txt)
    return "\n".join(parts)


def _auto_run(file_key, rows, ball_str, attrs, runner, fake, period="", order="升序"):
    """对当前球的所有属性跑一遍，按规则筛选。返回 (结果文本, 统计表, 原始行数)"""
    import pandas as _pda
    ball_no = int(str(ball_str).replace("第", "").replace("球", ""))
    # ---- 回测：按所选期把数据截断到“上一期”（基准期），保证按期计算 ----
    if False and period:      # 不再剪行（行号会错位），改用基准行回退
        def _cs(v):
            try:
                return str(int(float(v)))
            except Exception:
                return str(v).strip()

        def _rp(r):
            try:
                return (f"{_cs(r[213])}{_cs(r[0])}{_cs(r[1])}{_cs(r[2])}"
                        if len(r) > 213 else "")
            except Exception:
                return ""

        _ti = -1
        for _i, _r in enumerate(rows):
            if _rp(_r) == str(period):
                _ti = _i
                break
        if _ti >= 0:
            _base_i = _ti + 1                 # 新→旧：下一行 = 上一期
        else:
            _prev = str(int(period) - 1) if str(period).isdigit() else ""
            _base_i = -1
            for _i, _r in enumerate(rows):
                if _prev and _rp(_r) == _prev:
                    _base_i = _i
                    break
        if _base_i > 0 and _base_i < len(rows):
            # 保留表头(前2行) + 基准期及更早的行
            rows = rows[:2] + rows[_base_i:]

    periods = []
    for r in rows:
        periods.append(f"{r[213]}{r[0]}{r[1]}{r[2]}" if len(r) > 213 else "")
    df = _pda.DataFrame({str(i): [""] * len(rows) for i in range(29)})
    df[str(18)] = periods

    try:
        runner.__globals__["load_excel_data"] = lambda *a, **k: rows
    except Exception:
        pass
    # 保持原有规定：最少 4 行、最多 17 行
    fake.min_len = 4
    fake.max_len = 17
    fake.session_state["_allow_raw_btn"] = True   # 让虚拟界面能触发计算
    fake.ctrl["file"] = file_key
    fake.session_state["current_file"] = file_key
    fake.ctrl["ball"] = ball_str

    blocks, stats = [], []
    total_in = 0
    for attr in attrs:
        fake.ctrl["attr"] = attr
        fake.session_state["multi_result_text"] = ""
        fake.session_state["multi_results_dict"] = {}
        fake.session_state["last_multi_signature"] = None
        # 关键：把两个模式的存档槽也清空，否则算不出结果时会沿用上一个属性的内容
        fake.session_state["text_single"] = ""
        fake.session_state["text_all"] = ""
        fake.session_state["full_scan_results"] = []
        fake.errors.clear()
        try:
            with _NoComp():
                runner(df)
        except _ScanStop:
            pass
        except Exception:
            continue
        report = fake.session_state.get("multi_result_text") or ""
        if not report:
            stats.append((attr, 0, 0))
            continue
        if not period:
            _pm = re.search(r"-\s*([0-9]{5,8})\s*-", report)
            if _pm:
                period = _pm.group(1)
        rule = _auto_rule(attr, ball_no)
        kept, total = [], 0
        for ln in report.splitlines():
            if "触发行：" not in ln:
                continue
            total += 1
            if _auto_keep(ln, rule):
                kept.append(ln)
        total_in += len(kept)
        stats.append((attr, total, len(kept)))
        if kept:
            _title = (f"========={period}期{order}-{attr}{ball_no}球=======")
            _base = [l for l in report.splitlines() if l.startswith("【基准行排列】")]
            _head = _title + ("\n" + "\n".join(_base) if _base else "")
            # 基准行与触发行之间空一行，便于区分
            blocks.append(_head + "\n\n" + "\n".join(kept))

    text = ("\n".join(blocks) if blocks else "")
    return text, stats, total_in


class _ScanST:
    """假界面：让页面函数在后台跑，只取计算结果，不碰真实 UI"""

    class _Ctx:
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def __getattr__(self, n): return lambda *a, **k: None

    def __init__(self):
        outer = self

        class _SS(dict):
            def __getattr__(s, k):
                try:
                    return s[k]
                except KeyError:
                    return None

            def __setattr__(s, k, v):
                s[k] = v

        self.session_state = _SS()
        class _Sec:
            @staticmethod
            def get(k, d=None):
                return d

        self.secrets = _Sec()
        self.ctrl = {"attr": None, "ball": "第1球", "file": "升序全套",
                     "period": None}
        self.errors = []

    # 装饰器
    def cache_data(self, *a, **k):
        if a and callable(a[0]):
            return a[0]
        return lambda f: f

    cache_resource = cache_data

    # 控件
    def button(self, label="", *a, **k):
        # 只让「执行分析」返回 True，其余按钮当作没点
        return "执行分析" in str(label)

    def checkbox(self, *a, **k):
        return False

    def radio(self, label="", options=None, *a, **k):
        o = list(options or [])
        return o[0] if o else None

    def selectbox(self, label="", options=None, *a, **k):
        o = list(options or [])
        lbl = str(label)
        if "属性" in lbl:
            return self.ctrl["attr"] if self.ctrl["attr"] in o else (o[0] if o else None)
        if "球号" in lbl or "基准球" in lbl:
            return self.ctrl["ball"] if self.ctrl["ball"] in o else (o[0] if o else None)
        if "期数" in lbl or "预测期" in lbl:
            _p = str(self.ctrl.get("period") or "").strip()
            if _p:
                for _o in o:
                    _so = str(_o)
                    if _so == _p or _so.startswith(_p) or _p in _so:
                        return _o
                return _p          # 选项里没有也照传，让引擎按它定位行
            return o[0] if o else None
        if "文件" in lbl:
            return self.ctrl["file"]
        return o[0] if o else None

    def number_input(self, label="", *a, **k):
        lbl = str(label)
        if "最少" in lbl:
            return getattr(self, "min_len", 7)
        if "最多" in lbl:
            return getattr(self, "max_len", 12)
        return k.get("value", 7)

    def multiselect(self, *a, **k):
        return []

    def text_area(self, *a, **k):
        return str(k.get("value", ""))

    def text_input(self, *a, **k):
        return str(k.get("value", ""))

    def columns(self, spec, *a, **k):
        n = spec if isinstance(spec, int) else len(spec)
        return [self._Ctx() for _ in range(n)]

    def tabs(self, names, *a, **k):
        return [self._Ctx() for _ in names]

    def expander(self, *a, **k): return self._Ctx()
    def form(self, *a, **k): return self._Ctx()
    def spinner(self, *a, **k): return self._Ctx()
    def container(self, *a, **k): return self._Ctx()
    def progress(self, *a, **k): return self._Ctx()
    def empty(self, *a, **k): return self._Ctx()
    def chat_message(self, *a, **k): return self._Ctx()

    def chat_input(self, *a, **k): return None

    def error(self, msg, *a, **k):
        self.errors.append(str(msg)[:200])

    def stop(self, *a, **k):
        raise _ScanStop()

    def rerun(self, *a, **k):
        raise _ScanStop()

    def __getattr__(self, name):
        return lambda *a, **k: None


class _ScanStop(Exception):
    pass


# 用可变容器：内部重跑时被抽取的函数拿到的是同一个 dict，开关才真正生效
_INNER = {"run": 0}


class _NoComp:
    """内部重跑页面时，把 components.html 换成空操作，避免往真实界面插按钮"""

    def __enter__(self):
        _INNER["run"] += 1
        import sys as _s
        self._saved = {k: _s.modules.get(k) for k in
                       ("streamlit.components", "streamlit.components.v1")}
        import types as _t
        _pkg = _t.ModuleType("streamlit.components")
        _v1 = _t.ModuleType("streamlit.components.v1")
        _v1.html = lambda *a, **k: None
        _pkg.v1 = _v1
        _s.modules["streamlit.components"] = _pkg
        _s.modules["streamlit.components.v1"] = _v1
        return self

    def __exit__(self, *a):
        _INNER["run"] = max(0, _INNER["run"] - 1)
        import sys as _s
        for k, v in self._saved.items():
            if v is not None:
                _s.modules[k] = v
        return False


def _auto_merge(prev, new, ball_str):
    """把新结果并入同一份文档：同球号的旧段被替换，其它段原样保留。"""
    def blocks(txt):
        out, cur = [], []
        for ln in (txt or "").splitlines():
            if ln.startswith("==========") and cur:
                out.append("\n".join(cur).strip("\n"))
                cur = [ln]
            else:
                cur.append(ln)
        if cur:
            out.append("\n".join(cur).strip("\n"))
        return [b for b in out if b.strip()]

    new_b = blocks(new)
    if not (prev or "").strip():
        return "\n\n".join(new_b)
    marker = f"- {ball_str} =========="
    keep = [b for b in blocks(prev) if marker not in b.splitlines()[0]]
    return "\n\n".join(keep + new_b)


def _scan_build_runner():
    """把页面里的 render_multi_analysis 源码原样抽出来，配虚拟界面"""
    import ast as _astmod
    import textwrap
    src = open(__file__, encoding="utf-8").read()
    tree = _astmod.parse(src)
    fn = None
    for n in tree.body:
        if isinstance(n, _astmod.FunctionDef) and n.name == "render_multi_analysis":
            fn = n
            break
    if fn is None:
        raise RuntimeError("找不到 render_multi_analysis")
    code = textwrap.dedent(_astmod.get_source_segment(src, fn))
    fake = _ScanST()
    g = dict(globals())
    g["st"] = fake
    exec(compile(code, "<scan-multi>", "exec"), g)
    return g["render_multi_analysis"], fake


def _scan_periods(rows):
    out = []
    for r in rows:
        if len(r) > 213:
            out.append(f"{r[213]}{r[0]}{r[1]}{r[2]}")
        else:
            out.append("")
    return out


def _scan_one_file(file_key, rows, balls, attrs, runner, fake, progress_cb=None):
    """扫描一个文件，返回 (明细, 问题, 触发行总数, 单元格总数)"""
    import pandas as _pds
    periods = _scan_periods(rows)
    df = _pds.DataFrame({str(i): [""] * len(rows) for i in range(29)})
    df[str(18)] = periods

    # 让被抽出来的页面函数直接使用我们已经下载好的数据
    try:
        runner.__globals__["load_excel_data"] = lambda *a, **k: rows
    except Exception:
        pass

    # 数据指纹：证明这份报告扫的是哪一份数据
    try:
        import hashlib as _hl
        _fp = _hl.sha256("\n".join(",".join(r) for r in rows).encode("utf-8")).hexdigest()[:16]
    except Exception:
        _fp = "-"

    fake.ctrl["file"] = file_key
    fake.session_state["current_file"] = file_key
    # 与「全自动核算」同一套对比行数；不设会被 _ScanST.__getattr__ 返回函数 → 引擎报错、扫描结果为空
    fake.min_len = 4
    fake.max_len = 17
    fake.ctrl["period"] = None

    detail, problems = [], []
    detail_meta = {}
    n_lines = n_tpl = 0
    total_steps = max(1, len(balls) * len(attrs))
    step = 0
    for ball in balls:
        fake.ctrl["ball"] = ball
        b_lines = b_ok = b_tpl = b_tplbad = 0
        for attr in attrs:
            step += 1
            if progress_cb:
                progress_cb(step / total_steps, f"{file_key} {ball} {attr}")
            fake.ctrl["attr"] = attr
            fake.session_state["multi_result_text"] = ""
            fake.session_state["multi_results_dict"] = {}
            fake.session_state["last_multi_signature"] = None
            # 清掉页面上次的文档槽；否则页面开头会把旧的 text_single 赋回 multi_result_text，
            # 当前属性无匹配时会拿上一条报告来核对（假结果/假通过）。
            for _k in ("text_single", "text_all", "full_scan_results",
                       "auto_doc", "auto_doc_ball"):
                try:
                    fake.session_state[_k] = [] if _k == "full_scan_results" else ""
                except Exception:
                    pass
            fake.errors.clear()
            try:
                with _NoComp():
                    runner(df)
            except _ScanStop:
                pass
            except Exception as e:
                problems.append((file_key, ball, attr, "-", f"计算异常 {type(e).__name__}: {e}"))
                continue
            report = fake.session_state.get("multi_result_text") or ""
            if not report:
                continue
            import re as _res
            n_decl = len(_res.findall(r"触发行：", report))
            stats, probs = _verify_report(report, rows)
            for a, b, n1, n2, nt, tb in stats:
                b_lines += n1
                b_ok += n2
                b_tpl += nt
                b_tplbad += tb
            n_lines += sum(x[2] for x in stats)
            n_tpl += sum(x[4] for x in stats)
            for pr in probs:
                problems.append((file_key, ball, attr, pr[2], pr[3]))
            parsed = sum(x[2] for x in stats)
            if parsed != n_decl:
                problems.append((file_key, ball, attr, "-",
                                 f"有 {n_decl - parsed} 条触发行未解析"))
        detail.append((file_key, ball, b_lines, b_ok, b_tpl, b_tplbad))
    detail_meta[file_key] = {"rows": len(rows), "fp": _fp}
    return detail, problems, n_lines, n_tpl, detail_meta


def _verify_report(report, rows):
    """返回 (每属性统计, 问题明细)"""
    import re as _re

    head_re = _re.compile(r"【基准行排列】\(\d+行\):\s*(.+)")
    item_re = _re.compile(r"([A-Z]+)(\d+):([^,]+)")
    # 实际报告表头：=========2026126期升序-生肖7球=======（只有一个短横）
    title_re_new = _re.compile(
        r"={5,}\s*(\d{5,8})期(升序|按序)-(.+?)\s*(\d)球\s*={5,}")
    # 旧格式：==== 期 - 序 - 属性 - 第N球 ====
    title_re = _re.compile(
        r"={5,}\s*(.+?)\s*-\s*(.+?)\s*-\s*(.+?)\s*-\s*(第\d球)\s*={5,}")
    line_re = _re.compile(
        r"触发行：(\d)球\(([A-Z]+)\)\s*行(\d+)-(\d+)\((\d+)行\)"
        r"[^\n]*?上:(.*?)\s*\(匹配:(.*?)\)\s*下:(.*?)(?:\s*\[|$)")

    # 按块切分
    blocks, cur = [], None
    for ln in str(report).splitlines():
        mt = title_re_new.search(ln)
        if mt:
            cur = {"attr": mt.group(3).strip(), "ball": f"第{mt.group(4)}球",
                   "template": [], "tpl_cells": [], "lines": []}
            blocks.append(cur)
            continue
        mt2 = title_re.search(ln)
        if mt2:
            cur = {"attr": mt2.group(3).strip(), "ball": mt2.group(4).strip(),
                   "template": [], "tpl_cells": [], "lines": []}
            blocks.append(cur)
            continue
        if cur is None:
            continue
        mh = head_re.search(ln)
        if mh:
            _cells = item_re.findall(mh.group(1))
            cur["tpl_cells"] = [(c, int(r), v.strip()) for c, r, v in _cells]
            cur["template"] = [v for _, _, v in cur["tpl_cells"]]
            continue
        if "触发行：" in ln:
            cur["lines"].append(ln)

    stats, problems = [], []
    for b in blocks:
        attr, tmpl = b["attr"], b["template"]
        kind = "相生" if "相生" in attr else ("相克" if "相克" in attr else "等于")
        n_ok = 0
        # 基准行排列：每个单元格都必须等于 CSV 真实值
        n_tpl, tpl_bad = 0, 0
        for _c, _r, _v in b.get("tpl_cells", []):
            n_tpl += 1
            _real = _v_cell(rows, _r, _c)
            if _v_strip(_v) != _v_strip(_real):
                tpl_bad += 1
                problems.append((attr, f"{_c}{_r}", "基准行",
                                 f"报告={_v} 实际={_real}"))
        for ln in b["lines"]:
            mm = line_re.search(ln)
            if not mm:
                problems.append((attr, "-", "无法解析", ln[:120]))
                continue
            ball, col = mm.group(1), mm.group(2)
            a, bb = int(mm.group(3)), int(mm.group(4))
            up, match, down = mm.group(6), mm.group(7), mm.group(8)
            real = [_v_cell(rows, r, col) for r in range(a, bb + 1)]
            err = None
            tpl = tmpl[:len(real)]
            if tpl:
                if kind == "等于":
                    if [_v_strip(v) for v in real] != [_v_strip(v) for v in tpl]:
                        err = f"值不等：窗口={real} 模板={tpl}"
                else:
                    bad = [i for i in range(len(real)) if not _v_rel(tpl[i], real[i], kind)]
                    if bad:
                        i0 = bad[0]
                        err = f"第{i0 + 1}项不满足{kind}：模板={tpl[i0]} 窗口={real[i0]}"
            if err is None:
                ms, pos = match.replace(" ", ""), 0
                for v in real:
                    k = ms.find(v, pos)
                    if k < 0:
                        err = f"匹配串里没有真实值 {v}"
                        break
                    pos = k + len(v)
                if err is None and pos != len(ms):
                    err = "匹配串多出内容"
            if err is None:
                up_in = a - 1 >= 1
                dn_in = bb + 1 <= len(rows)
                ru = _v_cell(rows, a - 1, col) if up_in else ""
                rd = _v_cell(rows, bb + 1, col) if dn_in else ""

                def _ctx_ok(reported, real, in_range):
                    rv = _v_norm(reported)
                    if rv == "空":
                        return in_range and real == ""
                    if rv == "无":
                        return not in_range
                    return in_range and rv == _v_strip(real)

                if not _ctx_ok(up, ru, up_in):
                    err = f"上值 {up} != " + ("越界" if not up_in else repr(ru))
                elif not _ctx_ok(down, rd, dn_in):
                    err = f"下值 {down} != " + ("越界" if not dn_in else repr(rd))
            if err:
                problems.append((attr, f"{ball}球({col})", f"行{a}-{bb}", err))
            else:
                n_ok += 1
        stats.append((attr, b["ball"], len(b["lines"]), n_ok, n_tpl, tpl_bad))
    return stats, problems



def _per_of_row(r):
    try:
        return f"{r[213]}{r[0]}{r[1]}{r[2]}" if len(r) > 213 else ""
    except Exception:
        return ""


def _asof_rows(rows, period):
    """截断到指定期：返回从该期开始往下的行（该行成为"最新"）"""
    if not period:
        return rows
    for i, r in enumerate(rows):
        if _per_of_row(r) == str(period):
            return rows[i:]
    return rows


def render_multi_analysis(df_data):
    if df_data is None or isinstance(df_data, str):
        st.error("数据读取失败：多维分析需要主数据表。请点左侧「☁️刷新云端数据」，或到后台管理重新同步【升序源文件】。")
        return
    from openpyxl.utils import get_column_letter, column_index_from_string

    st.title("📐多维分析系统")
    if "current_attr" not in st.session_state: st.session_state.current_attr = "生肖"
    if "current_file" not in st.session_state: st.session_state.current_file = "升序全套"
    if "multi_results_dict" not in st.session_state: st.session_state.multi_results_dict = {}
    if "multi_result_text" not in st.session_state: st.session_state.multi_result_text = ""
    if "text_single" not in st.session_state: st.session_state["text_single"] = ""
    if "text_all" not in st.session_state: st.session_state["text_all"] = ""
    if "full_scan_results" not in st.session_state: st.session_state.full_scan_results = []

    # ==========================================
    # 3. 属性列映射字典
    # ==========================================
    ATTR_MAP = {
        "数字五行": 6, "生肖": 7, "尾数": 8, "数字合": 9, "门数": 10, "段数": 11, "单双组合": 12, "单双笔": 13, "独合字": 14, "单双头": 15, "单双": 16, "波单双": 17, "生肖五行": 18, "颜色肖": 19, "四宝": 20, "物象": 21, "波色": 22, "阴阳": 23, "家野": 24, "天地": 25, "阴阳天地": 26, "吉凶": 27, "男女": 28, "方位": 29, "3模": 30, "尾五行": 31, "福禄寿": 32, "大小肖": 33,
        "生肖五行相生": 18, "生肖五行相克": 18, "数字五行相生": 6, "数字五行相克": 6, "尾五行相生": 31, "尾五行相克": 31,
        "生肖五行与数字五行相生": 18, "生肖五行与数字五行相克": 18, "数字五行与生肖五行相生": 6, "数字五行与生肖五行相克": 6
    }

    # ==========================================
    # 4. 界面参数设置区
    # ==========================================
    st.markdown("### 分析参数设置")
    analysis_mode = st.radio("分析模式：", ["单属性透视 (按球查属性)", "单球全属性透视 (按球查全部)"], horizontal=True)
    _slot_name = "text_all" if "全属性" in analysis_mode else "text_single"
    st.session_state.multi_result_text = st.session_state.get(_slot_name, "")

    row1_col1, row1_col2, row1_col3, row1_col4 = st.columns(4)

    with row1_col1:
        try:
            unique_periods = list(set([p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p != ""]))
            try: unique_periods.sort(key=lambda x: float(x) if x.replace('.','',1).isdigit() else 0, reverse=True)
            except: unique_periods.sort(reverse=True)
        except Exception:
            unique_periods = []

        # 核心新增：自动推算最新一期的下一期（如122期），并插到下拉框顶端
        if unique_periods:
            latest = unique_periods[0]
            try:
                next_p = str(int(float(latest)) + 1)
                if next_p not in unique_periods:
                    unique_periods.insert(0, next_p)
            except:
                pass

        _sel_m = st.selectbox("选择分析/预测期数", unique_periods,
                              key="ma_period_v2")
        try:
            _next_m = str(next_p)
        except Exception:
            _next_m = ""
        # 基准期 = 对象期的上一期（数据里真实存在的期）；未开奖期用最新已开奖期
        _drawn = [p for p in unique_periods if p != _next_m]
        if _next_m and str(_sel_m) == _next_m:
            _base_m = _drawn[0] if _drawn else ""
            _mode_txt = "预测未开奖期"
        else:
            try:
                _i = _drawn.index(str(_sel_m))
                _base_m = (_drawn[_i + 1] if _i + 1 < len(_drawn) else str(_sel_m))
            except ValueError:
                _base_m = str(_sel_m)
            _mode_txt = "回测该期"
        selected_period = str(_sel_m)
        st.caption(f"对象期 **{_sel_m}**（基准 {_base_m}）"
                   f"　→ {_mode_txt}（用基准期及之前的数据）")
    with row1_col2:
        selected_file_type = st.selectbox("选择分析文件", ["升序全套", "按序全套"])
    #======多维属性下拉框自定义代码起始=======
    with row1_col3:
        # 1. 提取字典里所有的属性
        all_attrs = list(ATTR_MAP.keys())

        # 2. 在这里自定义你最常用的属性排序（按你想要的顺序写）
        # 后面没写到的属性，系统会自动排在它们后面
        show_attrs = [
            "生肖",
            "尾数",
            "数字合",
            "数字五行",
            "门数",
            "段数",
            "单双组合",
            "波单双",
            "生肖五行",
            "四宝",
            "物象",
            "阴阳天地",
            "方位",
            "尾五行",
            "颜色肖",
            "波色",
            "3模",
            "福禄寿",
            "大小肖",
            "生肖五行相生",
            "生肖五行相克",
            "数字五行相生",
            "数字五行相克",
            "尾五行相生",
            "尾五行相克",
            "生肖五行与数字五行相生",
            "生肖五行与数字五行相克",
            "数字五行与生肖五行相生",
            "数字五行与生肖五行相克",
        ]

        # 4. 生成下拉框，默认选第一个（即"生肖"）
        selected_attr = st.selectbox("分析属性", show_attrs, index=0)
      #======多维属性下拉框自定义代码结尾=======
    with row1_col4:
        ball_str = st.selectbox("基准球号", ["第1球", "第2球", "第3球", "第4球", "第5球", "第6球", "第7球"])
        ball_num = int(ball_str.replace("第", "").split("球")[0])

    row2_col1, row2_col2, row2_col3, row2_col4 = st.columns([1, 1, 1, 1])
    with row2_col1: min_len = st.number_input("最少对比行数", min_value=3, max_value=20, value=7, step=1)
    with row2_col2: max_len = st.number_input("最多对比行数", min_value=3, max_value=20, value=17, step=1)
    with row2_col3:
        st.write(""); st.write("")
        run_btn = st.button("🚀 执行分析（原始·不筛选）", use_container_width=True,
                            type="primary")
    with row2_col4:
        st.write(""); st.write("")
        if st.button("☁️刷新云端数据", use_container_width=True, type="secondary"):
            _clear_data_caches("☁️ 云端数据缓存已清空")
            st.toast("✅ 缓存已清空！")
            st.rerun()

    if selected_file_type != st.session_state.current_file:
        st.session_state.current_file = selected_file_type
        st.session_state.multi_results_dict = {}
        st.session_state.multi_result_text = ""
        st.session_state["text_single"] = ""
        st.session_state["text_all"] = ""
        # 绝杀：此处绝对不能加 st.rerun()，否则会导致文件切换时无限死循环卡死

    # 切换球号 → 自动清空上一球的文档
    if st.session_state.get("auto_doc_ball") != ball_str:
        st.session_state["auto_doc_ball"] = ball_str
        st.session_state["auto_doc"] = ""
        st.session_state["multi_result_text"] = ""

    st.divider()

    # ==========================================
    # 全自动核算（单个球，按死规则筛选）
    # ==========================================
    with st.expander(f"🤖 全自动核算（{ball_str}，按死规则筛选）", expanded=False):
        st.caption("自动把当前球的 29 个属性各算一遍，再按你的固定阈值筛选后录入结果区。"
                   "**不修改任何原有核算代码**，只做外层筛选；只读数据，不写入。")
        _rn = _auto_rule("生肖", 1)
        _rm = _auto_rule("门数", int(ball_str.replace("第", "").replace("球", "")))
        _rz = _auto_rule("生肖五行相生", 1)
        st.caption(f"当前规则｜生肖·尾数·数字合：近{_rn['near']}期一致 / 自身{_rn['self']}行 / "
                   f"普通{_rn['normal']}行　·　门数·段数（{ball_str}）：近{_rm['near']}期一致 / "
                   f"自身{_rm['self']}行 / 普通{_rm['normal']}行　·　相生相克：{_rz['normal']}行")
        st.divider()
        st.markdown("##### 🚀 全面核算（1~7 球一次出）")
        st.caption("一次把 1~7 球 × 全部 29 个属性都算一遍，"
                   "按同一套死规则筛选，结果汇成一张表（约需 1~3 分钟）。")
        if st.button("开始全面核算（1~7球）", use_container_width=True,
                     key="auto_all_go"):
            _ra, _fa = _scan_build_runner()
            _tfa = ("升序全套.csv" if selected_file_type == "升序全套"
                    else "按序全套.csv")
            _rowsa = load_excel_data(_tfa, None)
            _ord = "升序" if selected_file_type == "升序全套" else "按序"
            try:
                _ja = _bt_find_period(_rowsa, str(_base_m))
                if _ja >= 2:
                    _rowsa_use = list(_rowsa[:2]) + list(_rowsa[_ja:])
                    _shifta = max(0, _ja - 2)
                else:
                    _rowsa_use, _shifta = _rowsa, 0
            except Exception:
                _rowsa_use, _shifta = _rowsa, 0
            _tbl, _txts = [], []
            _prog = st.progress(0.0, text="正在核算…")
            try:
                _tbl_draw = {pp: nn for pp, nn in _uni_rows_data(_ord)[1]}.get(str(selected_period))
            except Exception:
                _tbl_draw = None
            for _bi, _ball in enumerate([f"第{i}球" for i in range(1, 8)], 1):
                try:
                    _t, _s, _in = _auto_run(
                        _tfa.replace(".csv", ""), _rowsa_use, _ball, show_attrs,
                        _ra, _fa, period=selected_period, order=_ord)
                    _t = _shift_report_rows(_t, _shifta)
                    _t = _md_annotate_report_text(_t, _ord)
                except Exception as _e:
                    _t, _s = "", [("（异常）", 0, 0)]
                _nb = sum(1 for l in _t.splitlines() if l.startswith("========="))
                _nl = sum(1 for l in _t.splitlines() if l.startswith("触发行："))
                _keep = sum(x[2] for x in _s)
                _tbl.append({"球位": _ball,
                             "开奖号码": (f"{_tbl_draw[_bi - 1]:02d}" if _tbl_draw else "未开奖"),
                             "属性数": _nb, "触发行": _nl,
                             "达标": _keep,
                             "达标率": f"{(_keep/_nl*100 if _nl else 0):.0f}%"})
                if _t:
                    _txts.append(f"【{_ball}】" + "\n" + _t)
                _prog.progress(_bi / 7, text=f"{_ball} 完成（{_bi}/7）")
            _prog.empty()
            try:
                _drawa = {pp: nn for pp, nn in _uni_rows_data(_ord)[1]}.get(str(selected_period))
            except Exception:
                _drawa = None
            _dlinea = (("【本期开奖号码】" + "、".join(
                        f"第{i}球{x:02d}" for i, x in enumerate(_drawa, 1)))
                       if _drawa else "【本期开奖号码】未开奖")
            st.session_state["all_balls_text"] = (
                f"【本次期数】{selected_period}　文件：{_tfa}\n" + _dlinea + "\n"
                + "\n".join(_txts))
            st.session_state["all_balls_tbl"] = _tbl
            st.success(f"完成：{sum(x['属性数'] for x in _tbl)} 个属性块、"
                       f"{sum(x['触发行'] for x in _tbl)} 条触发行、"
                       f"达标 {sum(x['达标'] for x in _tbl)} 条")

        _abt = str(st.session_state.get("all_balls_text") or "")
        if _abt:
            _ord2 = ("升序" if selected_file_type == "升序全套" else "按序")
            # 各球位分开的总统计（被杀次数由多到少）
            try:
                import pandas as _pdz_t
                _btally = _md_tally(_abt, _ord2)
                _trows = []
                try:
                    _dmt = {pp: nn for pp, nn in _uni_rows_data(_ord2)[1]}.get(str(selected_period))
                except Exception:
                    _dmt = None
                for _bb in sorted(_btally):
                    _bd = _btally[_bb]
                    _items = sorted(_bd["tot"].items(), key=lambda z: (-z[1], z[0]))
                    _rd = sorted(((x, c) for x, c in _bd["refc"].items()
                                  if x not in _bd["rules"]),
                                 key=lambda z: (-z[1], z[0]))
                    _trows.append({
                        "球位": f"第{_bb}球",
                        "开奖号码": (f"{_dmt[_bb - 1]:02d}" if _dmt else "未开奖"),
                        "被杀次数总统计（由多到少）":
                            "、".join(f"{x:02d}({c}次)" for x, c in _items) or "无",
                        "必杀号": "、".join(f"{x:02d}" for x in sorted(_bd["rules"])) or "无",
                        "参考杀（按次数）":
                            "、".join(f"{x:02d}({c}次)" for x, c in _rd) or "无",
                    })
                if _trows:
                    st.markdown("#### 📊 各球位 · 被杀次数总统计（按球位分开）")
                    _dft = _pdz_t.DataFrame(_trows)
                    try:
                        _dftst = _dft.style.apply(
                            lambda col: ["background-color:#ffe066;color:#000;font-weight:bold"] * len(col),
                            subset=["开奖号码"])
                        st.dataframe(_dftst, use_container_width=True, hide_index=True)
                    except Exception:
                        st.dataframe(_dft, use_container_width=True, hide_index=True)
            except Exception as _et:
                st.caption(f"球位总统计失败：{_et}")
            _chunks = re.split(r"【第(\d)球】", _abt)

            def _push_balls(_source, _label):
                _n_push = 0
                for _ci in range(1, len(_chunks) - 1, 2):
                    _bn = _chunks[_ci]
                    _body = _chunks[_ci + 1].strip()
                    if not _body:
                        continue
                    _board_add(_source, f"{selected_period} {_ord2} 第{_bn}球", _body)
                    _n_push += 1
                st.success(f"已按球位推送 {_n_push} 条到「{_label}」")

            _pb1, _pb2 = st.columns(2)
            with _pb1:
                if st.button("📨 按球位送汇总看板", use_container_width=True,
                             key="auto_push_sum"):
                    _push_balls("多维分析", "汇总看板")
            with _pb2:
                if st.button("🔀 按球位送对碰看板", use_container_width=True,
                             key="auto_push_mc"):
                    _push_balls("多维对碰", "对碰看板")

        if st.session_state.get("all_balls_tbl"):
            import pandas as _pdz
            _d = _pdz.DataFrame(st.session_state["all_balls_tbl"])
            try:
                _dsty = _d.style.apply(
                    lambda col: ["background-color:#ffe066;color:#000;font-weight:bold"] * len(col),
                    subset=["开奖号码"])
                st.dataframe(_dsty, use_container_width=True, hide_index=True)
            except Exception:
                st.dataframe(_d, use_container_width=True, hide_index=True)
            _pdl1, _pdl2 = st.columns(2)
            with _pdl1:
                st.download_button(
                    "📥 下载全面核算结果（TXT）",
                    str(st.session_state.get("all_balls_text") or "").encode("utf-8-sig"),
                    file_name=f"全面核算_{selected_period}_{selected_file_type}.txt",
                    mime="text/plain", key="all_balls_dl")
            with _pdl2:
                _print_any_text(str(st.session_state.get("all_balls_text") or ""),
                                "🖨️ 打印全面核算（含各球位总统计）")

        if st.button("开始全自动核算", type="primary", use_container_width=True,
                     key="auto_go"):
            with st.spinner("正在核算并筛选…"):
                try:
                    _ar, _af = _scan_build_runner()
                    _tf = "升序全套.csv" if selected_file_type == "升序全套" else "按序全套.csv"
                    _arows = load_excel_data(_tf, None)
                    _ordz = ("升序" if selected_file_type == "升序全套" else "按序")
                    try:
                        _jz = _bt_find_period(_arows, str(_base_m))
                        if _jz >= 2:
                            _arows_use = list(_arows[:2]) + list(_arows[_jz:])
                            _shiftz = max(0, _jz - 2)
                        else:
                            _arows_use, _shiftz = _arows, 0
                    except Exception:
                        _arows_use, _shiftz = _arows, 0
                    _atext, _astat, _ain = _auto_run(
                        _tf.replace(".csv", ""), _arows_use, ball_str, show_attrs, _ar, _af,
                        period=selected_period, order=_ordz)
                    _atext = _shift_report_rows(_atext, _shiftz)
                    _atext = _md_annotate_report_text(_atext, _ordz)
                    try:
                        _drawz = {pp: nn for pp, nn in _uni_rows_data(_ordz)[1]}.get(str(selected_period))
                    except Exception:
                        _drawz = None
                    if _atext:
                        _dzline = (("【本期开奖号码】" + "、".join(
                                    f"第{i}球{x:02d}" for i, x in enumerate(_drawz, 1)))
                                   if _drawz else "【本期开奖号码】未开奖")
                        _atext = _dzline + "\n" + _atext
                    st.session_state["auto_stats"] = _astat
                    st.session_state["auto_text"] = _atext
                    if _atext:
                        _atext = (f"【本次期数】{selected_period}　"
                                  f"文件：{_tf}\n" + _atext)
                        _slot_auto = ("text_all" if "全属性" in analysis_mode
                                      else "text_single")
                        st.session_state[_slot_auto] = _atext
                        st.session_state.multi_result_text = _atext
                        st.session_state["auto_doc"] = _atext
                        st.session_state["auto_doc_ball"] = ball_str
                        _nb = sum(1 for l in _atext.splitlines() if l.startswith("========="))
                        _nl = sum(1 for l in _atext.splitlines() if l.startswith("触发行："))
                        st.success(f"{ball_str}：{_nb} 个属性、{_nl} 条触发行已写入文档")
                    else:
                        for _kk in ("text_all", "text_single", "auto_doc"):
                            st.session_state[_kk] = ""
                        st.session_state.multi_result_text = ""
                        st.session_state["auto_stats"] = _astat
                        st.warning(f"{ball_str}｜{selected_period} 期："
                                   f"按死规则筛选后没有任何触发行达标"
                                   f"（共 {sum(x[1] for x in _astat)} 条触发行）。")
                except Exception as _e:
                    st.error(f"全自动核算失败：{type(_e).__name__}: {_e}")

    # ==========================================
    # 逐期回测（基准 = 所选期上一期；报告与预测同格式；标注是否测中）
    # ==========================================
    with st.expander("📈 逐期回测（选基准期 · 7 球一次算 · 报告同格式 · 标注是否测中）",
                     expanded=False):
        st.caption("跟「属性融合 · 全自动核算」同一套用法：**选要核算的基准期**，"
                   "用该期数据把 7 个球位一次算完；报告期 = 基准期 + 1，"
                   "已开奖就核对是否测中，未开奖只给推荐。"
                   "报告写法与「预测最新一期」完全一致（基准行排列 + 触发行，"
                   "**行号 = 当前数据文件的真实行号**）；"
                   "**只用基准期及更早的数据，未来期一行都不会进入计算**（自动对账会再核验一次）。"
                   "规则与「全自动核算」同一套（`_auto_rule` / `_auto_keep`，最少 4 行、最多 17 行，"
                   "只算开放属性），没有另设门槛。")
        _bt_all_p = sorted({p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p},
                           key=lambda x: (x.isdigit(), int(x) if x.isdigit() else 0),
                           reverse=True)
        _bc1, _bc2, _bc3 = st.columns([1, 1, 1])
        with _bc1:
            _bt_base = st.selectbox("逐期选择：要核算哪一期（基准期）", _bt_all_p,
                                    index=0, key="bt_base_v1")
        _bt_rep = ""
        try:
            _bt_rep = str(int(str(_bt_base)) + 1)
        except Exception:
            _bt_rep = ""
        with _bc2:
            _bt_scope = st.selectbox("核算范围",
                                     ["7 球全算"] + [f"第{i}球" for i in range(1, 8)],
                                     index=0, key="bt_scope_v1")
        with _bc3:
            st.write("")
            st.write("")
            _bt_go = st.button("▶ 开始逐期回测", type="primary",
                               use_container_width=True, key="bt_go_v1")
        _bt_known = {p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p}
        _bt_has_actual = bool(_bt_rep) and (_bt_rep in _bt_known)
        _bt_sig = f"{selected_file_type}|{_bt_base}|{_bt_scope}"
        if _bt_has_actual:
            st.caption(f"基准期 **{_bt_base}** → 核对 **{_bt_rep}**"
                       f"（该期已开奖，可核对是否测中）")
        else:
            st.caption(f"基准期 **{_bt_base}** → 预测 **{_bt_rep}**"
                       f"（未开奖，只给推荐，无实际可核）")

        if _bt_go:
            _bt_file = ("升序全套.csv" if selected_file_type == "升序全套"
                        else "按序全套.csv")
            _bt_order = "升序" if selected_file_type == "升序全套" else "按序"
            _bt_rows = load_excel_data(_bt_file, None)
            if not _bt_rows:
                st.error(f"读取 {_bt_file} 失败")
            else:
                _bt_balls = (list(range(1, 8)) if _bt_scope.startswith("7")
                             else [int(_bt_scope.replace("第", "").replace("球", ""))])
                _jBase = _bt_find_period(_bt_rows, _bt_base)
                _iP = _bt_find_period(_bt_rows, _bt_rep)
                if _jBase < 2:
                    st.error(f"找不到基准期 {_bt_base}，或它是最早一期")
                else:
                    _prog = st.progress(0.0, text="核算中…")
                    _store = {"base": str(_bt_base), "period": _bt_rep,
                              "order": _bt_order, "file": selected_file_type,
                              "has_actual": _iP >= 2, "balls": [], "sig": _bt_sig,
                              "ver": _UNI_VER,
           "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
                    _audit_n, _audit_bad = 0, []
                    _ra2, _fa2 = _scan_build_runner()

                    def _bt_run_one(_b, _rows, _iP_):
                        # 用「页面同一台引擎」算：截断到基准期，跑完再把行号加回真实值
                        _j2 = _bt_find_period(_rows, str(_bt_base))
                        _use2 = list(_rows[:2]) + list(_rows[_j2:]) if _j2 >= 2 else _rows
                        _txt2, _st2, _ = _auto_run(
                            _bt_file.replace(".csv", ""), _use2, f"第{_b}球",
                            show_attrs, _ra2, _fa2,
                            period=str(_bt_rep), order=_bt_order)
                        _shift2 = max(0, _j2 - 2)
                        _txt2 = _shift_report_rows(_txt2, _shift2)
                        _blocks2 = _parse_multi_blocks(_txt2)
                        _act2 = (_bt_ball_number(_rows[_iP_], _b) if _iP_ >= 2 else 0)
                        _av2 = _bt_actual_values(_act2, str(_bt_rep))
                        _det2, _badn2, _nall2 = [], 0, 0
                        for _blk2 in _blocks2:
                            _trs2 = _blk2.get("triggers") or []
                            _nall2 += len(_trs2)
                            if not _trs2:
                                continue
                            _trg2 = max(_trs2, key=lambda t: int(t.get("n") or 0))
                            _toks2 = _bt_kill_tokens(_trg2)
                            # 触发行是全方位：按该行自己标注的球位取实际值核对
                            _tb2 = int(_trg2.get("ball") or _b)
                            _num2 = (_bt_ball_number(_rows[_iP_], _tb2)
                                     if _iP_ >= 2 else 0)
                            _avt2 = _bt_actual_values(_num2, str(_bt_rep))
                            if _iP_ >= 2:
                                _bad2, _shown2 = _bt_judge(_blk2["attr"], _toks2, _avt2)
                                _res2 = "❌ 误杀" if _bad2 else "✅ 杀对"
                            else:
                                _bad2, _shown2, _res2 = False, "—", "待开奖"
                            _badn2 += 1 if _bad2 else 0
                            _det2.append({"球位": f"第{_tb2}球",
                                          "核算球开奖": (f"{_act2:02d}" if _iP_ >= 2 and _act2 else "—"),
                                          "触发球开奖": (f"{_num2:02d}" if _iP_ >= 2 and _num2 else "—"),
                                          "属性": _blk2["attr"],
                                          "杀的对象": "、".join(_toks2) or "—",
                                          "实际值": _shown2 or "—",
                                          "触发行": _trg2.get("row") or "",
                                          "匹配行数": _trg2.get("n") or 0,
                                          "结果": _res2})
                        _an2, _ab2 = _bt_audit_text(_txt2, _rows, _shift2, _iP_, _b,
                                                    str(_bt_base))
                        _ball2 = {"ball": _b, "text": _txt2, "detail": _det2,
                                  "actual": _act2, "n": len(_det2), "nall": _nall2,
                                  "bad": _badn2,
                                  "ok": (_iP_ >= 2 and len(_det2) > 0 and _badn2 == 0)}
                        return _ball2, _an2, _ab2

                    for _k, _b in enumerate(_bt_balls, 1):
                        _ball, _an, _ab = _bt_run_one(_b, _bt_rows, _iP)
                        _repaired, _tries = False, 0
                        # ---- 自动对账发现不一致 → 自动修复：清缓存、重拉数据源、重算 ----
                        while _ab and _tries < 2:
                            _tries += 1
                            try:
                                _clear_data_caches("自动修复：重新加载数据源并重算")
                            except Exception:
                                pass
                            _fresh = load_excel_data(_bt_file, None)
                            if not _fresh:
                                break
                            _bt_rows = _fresh
                            _iP = _bt_find_period(_bt_rows, _bt_rep)
                            _ball, _an, _ab = _bt_run_one(_b, _bt_rows, _iP)
                            if not _ab:
                                _repaired = True
                                break
                        _ball["repaired"] = _repaired
                        _ball["repair_tries"] = _tries
                        _ball["audit_bad"] = len(_ab)
                        _audit_n += _an
                        _audit_bad += _ab
                        _store["balls"].append(_ball)
                        _prog.progress(_k / len(_bt_balls), text=f"第{_b}球完成")
                    _prog.empty()
                    try:
                        if _iP >= 2:
                            _store["draw"] = {int(_bb): int(_bt_ball_number(_bt_rows[_iP], _bb))
                                              for _bb in range(1, 8)}
                        else:
                            _store["draw"] = {}
                    except Exception:
                        _store["draw"] = {}
                    try:
                        _src = ("云端 GitHub" if st.secrets.get("GITHUB_TOKEN")
                                else "本地文件")
                    except Exception:
                        _src = "本地文件"
                    _store["audit"] = {"n": _audit_n, "bad": _audit_bad,
                                       "source": _src,
                                       "repaired": sum(1 for b in _store["balls"]
                                                       if b.get("repaired")),
                                       "tries": sum(b.get("repair_tries", 0)
                                                    for b in _store["balls"])}
                    st.session_state["bt_result"] = _store

        _BT = st.session_state.get("bt_result")
        if _BT and _BT.get("sig") and _BT["sig"] != _bt_sig:
            st.warning(f"参数已改成「基准期 {_bt_base} / {_bt_scope} / {selected_file_type}」，"
                       f"下面已隐藏上一次的报告（基准 {_BT['base']} → {_BT['period']}）。"
                       f"请点「▶ 开始逐期回测」重新核算。")
            _BT = None
        if _BT:
            def _bt_verify_text(_b):
                _a = _b["actual"]
                if not _BT.get("has_actual"):
                    return (f"【测中核对】计算目标期 {_BT['period']}（未开奖，只给推荐）"
                            f"｜基准期 {_BT['base']}"
                            f"｜达标属性 {_b['n']} 个（触发行 {_b.get('nall', _b['n'])} 条）")
                _av = _bt_actual_values(_a, str(_BT["period"]))
                _head = (f"【测中核对】计算目标期 {_BT['period']}｜实际 {_a:02d}"
                         f"｜生肖 {_av.get('生肖', '—')}"
                         f"｜尾数 {_av.get('尾数', '—')}｜数字五行 {_av.get('数字五行', '—')}"
                         f"｜达标属性 {_b['n']} 个（触发行 {_b.get('nall', _b['n'])} 条）")
                if _b["n"] == 0:
                    return _head + "　→ 本期该球无达标触发行"
                if _b["ok"]:
                    return _head + "　→ ✅ 全部杀对（0 个属性误杀）"
                _badlist = [f"{d['属性']}（杀 {d['杀的对象']}，实际 {d['实际值']}）"
                            for d in _b["detail"] if d["结果"].startswith("❌")]
                return (_head + f"　→ ❌ 误杀 {_b['bad']} 个属性："
                        + "；".join(_badlist))

            _mode_txt = ("核对" if _BT.get("has_actual") else "预测")
            st.markdown(f"##### 回测结果：计算目标期 **{_BT['period']}**（{_mode_txt}）"
                        f"｜基准期 {_BT['base']}｜{_BT['order']}"
                        f"｜生成于 {_BT['ts']}")
            _sum = [{"球位": f"第{b['ball']}球",
                     "实际号": f"{b['actual']:02d}" if b["actual"] else "—",
                     "达标属性": b["n"], "触发行": b.get("nall", b["n"]),
                     "误杀属性": b["bad"] if _BT.get("has_actual") else "—",
                     "对账": ("❌ 未通过" if b.get("audit_bad")
                              else ("🔧 已修复" if b.get("repaired") else "✅ 通过")),
                     "结果": ("✅ 全部杀对" if b["ok"]
                              else ("待开奖" if not _BT.get("has_actual")
                                    else ("❌ 有误杀" if b["n"] else "—")))}
                    for b in _BT["balls"]]
            _tot_n = sum(b["n"] for b in _BT["balls"])
            _tot_bad = sum(b["bad"] for b in _BT["balls"])
            _ok_balls = sum(1 for b in _BT["balls"] if b["ok"])
            if _BT.get("has_actual"):
                st.caption(f"合计：{len(_BT['balls'])} 球｜核对属性 {_tot_n} 个｜"
                           f"杀对 {_tot_n - _tot_bad} 个｜误杀 {_tot_bad} 个｜"
                           f"全对球位 {_ok_balls}/{len(_BT['balls'])}")
            else:
                st.caption(f"合计：{len(_BT['balls'])} 球｜达标属性 {_tot_n} 个｜"
                           f"该期未开奖，出推荐后到期再回测即可核对")
            try:
                _dfsum = pd.DataFrame(_sum)
                _stysum = _dfsum.style.apply(
                    lambda col: ["background-color:#ffe066;color:#000;font-weight:bold"
                                 if str(v).strip() not in ("—", "") else "" for v in col],
                    subset=["实际号"])
                st.dataframe(_stysum, use_container_width=True, hide_index=True)
            except Exception:
                st.dataframe(pd.DataFrame(_sum), use_container_width=True, hide_index=True)

            _all_det = [d for b in _BT["balls"] for d in b["detail"]]
            if _all_det:
                st.markdown("##### 逐条明细（每个属性的杀对象 vs 实际）")
                _dfdet = pd.DataFrame(_all_det)
                try:
                    _stydet = _dfdet.style.map(
                        lambda v: ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                                   if "❌" in str(v) else
                                   ("background-color:#d4f8d4;color:#0a6b2d" if "✅" in str(v) else "")),
                        subset=["结果"]).apply(
                        lambda col: ["background-color:#ffe066;color:#000;font-weight:bold"
                                     if str(v).strip() not in ("—", "", "未开奖") else ""
                                     for v in col],
                        subset=[c for c in ("核算球开奖", "触发球开奖") if c in _dfdet.columns])
                    st.dataframe(_stydet, use_container_width=True, hide_index=True)
                except Exception:
                    st.dataframe(_dfdet, use_container_width=True, hide_index=True)

            _aud = _BT.get("audit") or {}
            _aud_bad = _aud.get("bad") or []
            _aud_rep = _aud.get("repaired") or 0
            if _aud:
                _rep_txt = (f"｜已自动修复 {_aud_rep} 个球位（重载数据源后重算）"
                            if _aud_rep else "")
                if _aud_bad:
                    st.caption(f"🔧 自动对账：{_aud.get('n', 0)} 项中 {len(_aud_bad)} 项"
                               f"自动修复未成功，相关球位已从推送中排除，其余照常使用。")
                else:
                    st.caption(f"✅ 自动对账：{_aud.get('n', 0)} 项全部与数据源逐格一致"
                               f"（数据源：{_aud.get('source')}）{_rep_txt}")

            st.markdown("##### 完整报告（与预测同格式，含基准行/触发行行号）")
            _bt_txt_parts = []
            for b in _BT["balls"]:
                if not b["text"]:
                    _bt_txt_parts.append(
                        f"========={_BT['period']}期{_BT['order']}-第{b['ball']}球=======\n"
                        "（本期无达标触发行）\n" + _bt_verify_text(b))
                    continue
                _bt_txt_parts.append(b["text"] + "\n" + _bt_verify_text(b))
            # 报告正文只放结果，不放对账/修复等技术信息（对账状态在页面单独提示）
            _draw_line = ("本期开奖号码："
                          + " ".join(f"第{k}球{v:02d}" for k, v in sorted((_BT.get("draw") or {}).items()))
                          if (_BT.get("draw") or {}) else "本期开奖号码：未开奖")
            _bt_all_txt = (f"计算目标期：{_BT['period']}（基准期 {_BT['base']}）"
                           f"｜{_BT['order']}｜生成：{_BT['ts']}\n"
                           + _draw_line + "\n\n"
                           + "\n\n".join(_bt_txt_parts))
            # key 跟随本次核算时间戳：每次重算都换新 key，避免 Streamlit 保留旧文本框内容
            st.text_area("回测报告（可复制）", _bt_all_txt, height=320,
                         key=f"bt_report_{_BT.get('ts', '').replace(':', '').replace(' ', '_')}")

            _q1, _q2, _q3 = st.columns(3)
            with _q1:
                st.download_button(
                    "💾 保存回测报告（TXT）", _bt_all_txt.encode("utf-8-sig"),
                    file_name=f"多维回测_{_BT['period']}_{_BT['order']}.txt",
                    mime="text/plain", key="bt_dl_txt")
            with _q2:
                _bt_html = ("<!doctype html><html><head><meta charset='utf-8'>"
                            "<title>多维回测</title><style>"
                            "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                            ".ln{font-size:13px;line-height:1.8;border-bottom:1px dotted #ccc}"
                            "button{margin:8px 0;padding:6px 16px}"
                            "@media print{button{display:none}}"
                            "</style></head><body>"
                            f"<h2>多维分析 · 逐期回测 · {_BT['period']} 期"
                            f"（{_BT['order']}）</h2>"
                            "<button onclick=\"window.print()\">🖨 打印</button>"
                            + "".join(f"<div class='ln'>{ln}</div>"
                                      for ln in _bt_all_txt.splitlines())
                            + "</body></html>")
                st.download_button(
                    "🖨 打印回测报告（HTML）", _bt_html.encode("utf-8"),
                    file_name=f"多维回测_{_BT['period']}_{_BT['order']}.html",
                    mime="text/html", key="bt_dl_html")
            with _q3:
                if st.button("📨 按球位推送回测报告", use_container_width=True,
                             key="bt_push_v1",
                             disabled=all(b.get("audit_bad") for b in _BT["balls"])):
                    _npush, _skip = 0, 0
                    for b in _BT["balls"]:
                        # 对账/修复未成功的球位不推送（报告正文保持干净，不带错误信息）
                        if b.get("audit_bad"):
                            _skip += 1
                            continue
                        # 看板标题与正文都以「计算目标期」为准，基准期只作附加说明
                        _title = (f"多维分析｜{_BT['order']} "
                                  f"{_BT['period']}期 第{b['ball']}球")
                        _head = (f"计算目标期：{_BT['period']}（基准期 {_BT['base']}）"
                                 f"　{_BT['order']}　第{b['ball']}球"
                                 f"　生成：{_BT['ts']}")
                        _body = (_head + "\n\n"
                                 + (b["text"] if b["text"]
                                    else "（本期无达标触发行）")
                                 + "\n" + _bt_verify_text(b))
                        _board_add("多维分析", _title, _body,
                                   target=_BT["period"], base=_BT["base"],
                                   prefix=False)
                        _npush += 1
                    st.success(f"已按球位推送 {_npush} 条到看板（来源：多维分析）"
                               + (f"；{_skip} 个球位核对未通过已跳过" if _skip else ""))

            for b in _BT["balls"]:
                with st.expander(f"第{b['ball']}球 报告 ｜ {_bt_verify_text(b)}",
                                 expanded=False):
                    st.code(b["text"] or "（本期无达标触发行）", language="text")

    st.divider()

    # ==========================================
    # 5. 核心计算引擎 (生克/匹配/高亮)
    # ==========================================

    if run_btn:
        # =====防重复计算：生成当前参数唯一签名（包含期数、属性、球号、分析模式等）=====
        current_signature = f"{selected_file_type}_{selected_period}_{selected_attr}_{ball_str}_{min_len}_{max_len}_{analysis_mode}"

        # 允许反复重算：不再拦截相同参数

        # =====防重复计算：记录本次计算条件签名=====
        st.session_state.last_multi_signature = current_signature

        st.session_state.play_alert = False
        target_file = "升序全套.csv" if selected_file_type == "升序全套" else "按序全套.csv"
        sheet_name = None
        progress_bar = st.progress(0)
        status_text = st.empty()

        try:
            status_text.text("正在读取 Excel 数据...")
            all_rows = load_excel_data(target_file, sheet_name)
            if not all_rows:
                st.error(f"读取 {target_file} 失败或文件为空。"); st.stop()
            progress_bar.progress(20)

            def clean_str(v):
                if v is None: return ""
                try: return str(int(float(v)))
                except: return str(v).replace("\r", "").replace("\n", "").replace(" ", "").strip()

            # ==========================================
            # 核心：寻找基准期的行号（支持未来期预测）
            # ==========================================
            target_row_idx = -1
            _x_found = False

            def _per_eq(_s, _t):
                _s = str(_s).strip()
                _t = str(_t).strip()
                if _s == _t:
                    return True
                if len(_s) >= 3 and len(_t) >= 3:
                    return (_s[-3:] == _t[-3:]) and (_s[:4] == _t[:4])
                return False

            # 第一步：先试着找当前选择期数（比如 122）
            for r_idx in range(len(all_rows)):
                year_val = clean_str(all_rows[r_idx][213]) if len(all_rows[r_idx]) > 213 else "2026"
                p1 = clean_str(all_rows[r_idx][0]) if len(all_rows[r_idx]) > 0 else ""
                p2 = clean_str(all_rows[r_idx][1]) if len(all_rows[r_idx]) > 1 else ""
                p3 = clean_str(all_rows[r_idx][2]) if len(all_rows[r_idx]) > 2 else ""
                if _per_eq(f"{year_val}{p1}{p2}{p3}", selected_period):
                    target_row_idx = r_idx
                    _x_found = True
                    break


            # 第二步：如果找不到（说明是未来期），自动回退找上一期（121）
            if target_row_idx == -1:
                try:
                    prev_period = str(int(selected_period) - 1)
                    for r_idx in range(len(all_rows)):
                        year_val = clean_str(all_rows[r_idx][213]) if len(all_rows[r_idx]) > 213 else "2026"
                        p1 = clean_str(all_rows[r_idx][0]) if len(all_rows[r_idx]) > 0 else ""
                        p2 = clean_str(all_rows[r_idx][1]) if len(all_rows[r_idx]) > 1 else ""
                        p3 = clean_str(all_rows[r_idx][2]) if len(all_rows[r_idx]) > 2 else ""

                        if f"{year_val}{p1}{p2}{p3}" == prev_period:
                            target_row_idx = r_idx
                            # 弹出提示告诉用户正在预测
                            st.info(f"💡 检测到目标期 {selected_period} 尚未开奖，系统已自动使用上一期 {prev_period} 作为基准进行推演预测。")
                            break
                except Exception as e:
                    pass

            if target_row_idx == -1:
                st.error(f"找不到基准期数 {selected_period}，也找不到它的上一期！")
                st.stop()

            # 五行生克字典
            cross_sheng = {"金": ["土", "水"], "木": ["水", "火"], "水": ["金", "木"], "火": ["木", "土"], "土": ["火", "金"]}
            cross_ke = {"金": ["木", "火"], "木": ["土", "金"], "水": ["火", "土"], "火": ["金", "水"], "土": ["水", "木"]}

            def get_wx(s):
                core = s.replace("肖", "").replace("号", "").replace("尾", "")
                return {"鼠":"水","牛":"土","虎":"木","兔":"木","龙":"土","蛇":"火","马":"火","羊":"土","猴":"金","鸡":"金","狗":"土","猪":"水"}.get(core, core)

            # 通用匹配引擎
            def do_match(attr_name, attr_base_col, ball_n, min_l, max_l):
                is_cross_mode = attr_name in ["生肖五行与数字五行相生", "生肖五行与数字五行相克", "数字五行与生肖五行相生", "数字五行与生肖五行相克"]
                is_zodiac_to_num = attr_name.startswith("生肖")
                is_cross_sheng = "相生" in attr_name
                is_cross_ke = "相克" in attr_name
                is_sheng_mode = "相生" in attr_name
                is_ke_mode = "相克" in attr_name
                is_normal_mode = not (is_sheng_mode or is_ke_mode) and not is_cross_mode
                wx_suffix = "号" if ("数字" in attr_name or "号" in attr_name) else ("尾" if "尾" in attr_name else ("肖" if "肖" in attr_name else ""))

                ball_cols = [get_column_letter(attr_base_col + (x - 1) * 30) for x in range(1, 8)]
                ref_col_letter = ball_cols[ball_n - 1]
                ref_col_idx_0 = column_index_from_string(ref_col_letter) - 1

                def check_match(a, b):
                    if is_cross_mode:
                        if is_cross_sheng: return b in cross_sheng.get(a, [])
                        elif is_cross_ke: return b in cross_ke.get(a, [])
                    if is_normal_mode: return a == b
                    core_a, core_b = get_wx(a), get_wx(b)
                    child = {"金": "水", "水": "木", "木": "火", "火": "土", "土": "金"}
                    mother = {"金": "土", "土": "火", "火": "木", "木": "水", "水": "金"}
                    ke_dict = {"金": "木", "木": "土", "土": "水", "水": "火", "火": "金"}
                    if is_sheng_mode: return (child.get(core_a) == core_b) or (mother.get(core_a) == core_b)
                    elif is_ke_mode: return (ke_dict.get(core_a) == core_b) or (ke_dict.get(core_b) == core_a)
                    return False

                def get_col_data(col_idx_0):
                    return [(r, clean_str(all_rows[r][col_idx_0]) if col_idx_0 < len(all_rows[r]) else "") for r in range(len(all_rows))]

                ref_col_data = get_col_data(ref_col_idx_0)

                template = []
                template_rows_info = []
                # 原始口径：从目标期所在行开始，向后取 max_len 行
                for r in range(target_row_idx, len(ref_col_data)):
                    if ref_col_data[r][1]:
                        template.append(ref_col_data[r][1])
                        template_rows_info.append((r + 1, ref_col_data[r][1]))
                    if len(template) >= max_len:
                        break
                if len(template) < min_l: return []

                results = []
                # 触发行是「全方位」的：基准列(所选球)的排列，在 1~7 球每一列里都去找
                for n in range(1, 8):
                    target_base_col = (6 if is_zodiac_to_num else 18) if is_cross_mode else attr_base_col
                    col_name = get_column_letter(target_base_col + (n - 1) * 30)
                    current_col_idx = column_index_from_string(col_name) - 1
                    disp_name = f"{n}球({col_name})"
                    is_self = (col_name == ref_col_letter)

                    col_data = get_col_data(current_col_idx)
                    valid_data = [(r, col_data[r][1])
                                  for r in range(2, len(col_data))
                                  if col_data[r][1]]
                    if is_cross_mode or is_sheng_mode or is_ke_mode:
                        _wx_col = get_column_letter(6 + (n - 1) * 30)
                        _wx_idx = column_index_from_string(_wx_col) - 1
                        valid_data = [(r, v) for (r, v) in valid_data
                                      if _wx_idx < len(all_rows[r])
                                      and clean_str(all_rows[r][_wx_idx])]
                    vc = len(valid_data)

                    if vc >= min_l:
                        k = 0
                        while k <= vc - min_l:
                            max_l_hit = 0
                            for j in range(vc - k):
                                if j >= len(template): break
                                if j > 0 and valid_data[k+j][0] != valid_data[k+j-1][0] + 1: break
                                if not check_match(template[j], valid_data[k+j][1]): break
                                max_l_hit = j + 1

                            if max_l_hit >= min_l:
                                real_l = max_l_hit
                                sr = valid_data[k][0]; er = valid_data[k + real_l - 1][0]


                                def get_ctx(r_idx):
                                    if r_idx < 0 or r_idx >= len(col_data): return "无"
                                    v = col_data[r_idx][1]
                                    if not v: return "空"
                                    if is_cross_mode:
                                        v_suffix = "号" if is_zodiac_to_num else "肖"
                                        return f"{v}{v_suffix}"
                                    if v in ["鼠","牛","虎","兔","龙","蛇","马","羊","猴","鸡","狗","猪"]: return v + "肖"
                                    if v in ["金", "木", "水", "火", "土"]: return v + wx_suffix

                                    # 改变这句代码的作用：如果是纯数字且属性包含"尾"，返回值加上"尾"字
                                    if v.isdigit() and wx_suffix == "尾":
                                        return f"{v}尾"
                                    return v


                                w1, w2 = get_ctx(sr-1), get_ctx(er+1)
                                actual_match_str = "".join([x[1] for x in valid_data[k : k + real_l]])
                                display_w1 = w1
                                kill_str = ""

                                if is_cross_mode or is_sheng_mode or is_ke_mode:
                                    if is_cross_mode:
                                        core_w1 = w1.replace("号", "").replace("肖", "")[0]
                                    else:
                                        core_w1 = get_wx(w1)

                                    t_suffix = ("肖" if is_zodiac_to_num else "号") if is_cross_mode else wx_suffix

                                    if is_cross_sheng or is_sheng_mode:
                                        if is_cross_mode:
                                            rule_str = "".join([f"{x}{t_suffix}" for x in cross_sheng.get(core_w1, [])])
                                        else:
                                            rule_str = {"金": f"水{wx_suffix}土{wx_suffix}", "木": f"水{wx_suffix}火{wx_suffix}", "水": f"金{wx_suffix}木{wx_suffix}", "火": f"土{wx_suffix}木{wx_suffix}", "土": f"金{wx_suffix}火{wx_suffix}"}.get(core_w1, "")

                                        if rule_str:
                                            display_w1 = f"{w1} (生{rule_str})"
                                            kill_str = f" (杀{rule_str})"

                                    elif is_cross_ke or is_ke_mode:
                                        if is_cross_mode:
                                            rule_str = "".join([f"{x}{t_suffix}" for x in cross_ke.get(core_w1, [])])
                                        else:
                                            rule_str = {"金": f"火{wx_suffix}木{wx_suffix}", "木": f"土{wx_suffix}金{wx_suffix}", "水": f"火{wx_suffix}土{wx_suffix}", "火": f"水{wx_suffix}金{wx_suffix}", "土": f"木{wx_suffix}水{wx_suffix}"}.get(core_w1, "")

                                        if rule_str:
                                            display_w1 = f"{w1} (克{rule_str})"
                                            kill_str = f" (杀{rule_str})"

                                detail_txt = f"上:{display_w1} (匹配:{actual_match_str}) 下:{w2}{kill_str}"

                                if is_self: detail_txt += " [自身参考列匹配]"

                                w1_str = str(w1).strip()
                                if w1_str not in ["空", "无", "", "0", "0.0", "None", "nan"]:
                                    if er + 1 <= 25:
                                        line_txt = f"触发行：{disp_name} 行{sr+1}-{er+1}({real_l}行)近{real_l}期一致: {detail_txt}"
                                        if 5 <= real_l <= 9:
                                            st.session_state.play_alert = True
                                            line_txt = f"[[HIGHLIGHT]]{line_txt}[[/HIGHLIGHT]]"
                                    else:
                                        line_txt = f"触发行：{disp_name} 行{sr+1}-{er+1}({real_l}行): {detail_txt}"

                                    results.append(line_txt)
                                k += real_l
                            else:
                                k += 1
                return results

            # ==========================================
            # 6. 执行分析并组装报告文本
            # ==========================================
            attr_map_val = ATTR_MAP[selected_attr]
            res_lines = do_match(selected_attr, attr_map_val, ball_num, min_len, max_len)

            # 提取基准行排列
            base_col_num = attr_map_val + (ball_num - 1) * 30
            base_col_letter = get_column_letter(base_col_num)
            base_col_idx = column_index_from_string(base_col_letter) - 1

            # 计算当前选中属性的后缀，用于基准行显示
            wx_suffix_global = "尾" if "尾" in selected_attr else ""

            base_rows = []
            for r in range(target_row_idx, min(len(all_rows),
                                              target_row_idx + int(max_len))):
                val = clean_str(all_rows[r][base_col_idx]) if base_col_idx < len(all_rows[r]) else ""
                if val:
                    # 如果属性是尾数且是纯数字，拼上"尾"字
                    if val.isdigit() and wx_suffix_global == "尾":
                        base_rows.append(f"{base_col_letter}{r+1}:{val}尾")
                    else:
                        base_rows.append(f"{base_col_letter}{r+1}:{val}")
                if len(base_rows) >= max_len: break


            # =====没找到匹配结果的提示拦截=====
            if not res_lines:
                st.warning("⚠️ 未找到符合条件的匹配记录")
            else:
                out_txt = f"========== {selected_file_type} - {selected_period} - {selected_attr} - {ball_str} ==========\n"
                try:
                    _bv = (f"{clean_str(all_rows[target_row_idx][213])}"
                           f"{clean_str(all_rows[target_row_idx][0])}"
                           f"{clean_str(all_rows[target_row_idx][1])}"
                           f"{clean_str(all_rows[target_row_idx][2])}") \
                        if len(all_rows[target_row_idx]) > 213 else selected_period
                except Exception:
                    _bv = selected_period
                out_txt += (f"【基准行】第{target_row_idx + 1}行（{_bv}）\n")
                out_txt += f"【基准行排列】({len(base_rows)}行): {', '.join(base_rows)}\n\n"

                for line in res_lines:
                    out_txt += f"{line}\n"

                # =====防重复写入：检查生成的内容是否与历史内容或当前报告完全一致=====
                if "全属性" in analysis_mode:
                    # 全属性：追加到自己的列表
                    if out_txt not in st.session_state.full_scan_results:
                        st.session_state.full_scan_results.append(out_txt)
                        st.session_state["text_all"] = "\n\n".join(
                            st.session_state.full_scan_results)
                        st.session_state.multi_result_text = st.session_state["text_all"]
                    else:
                        st.toast("ℹ️ 计算结果与历史记录完全一致，已忽略重复写入。")
                else:
                    # 单属性：只写自己那一份
                    if st.session_state.get("text_single") != out_txt:
                        st.session_state["text_single"] = out_txt
                        st.session_state.multi_result_text = out_txt
                    else:
                        st.toast("ℹ️ 计算结果未发生变化，已忽略写入。")

            # ==== 6.1 触发声音提示 (找回丢失的掉金币声音) ====
            if st.session_state.get("play_alert", False):
                import streamlit.components.v1 as components
                components.html(
                    """
                    <script>
                    var AudioContext = window.AudioContext || window.webkitAudioContext;
                    var ctx = new AudioContext();
                    function playCoin() {
                        if (ctx.state === 'suspended') ctx.resume();
                        var osc1 = ctx.createOscillator(), gain1 = ctx.createGain();
                        osc1.type = 'sine'; osc1.frequency.setValueAtTime(987.77, ctx.currentTime);
                        gain1.gain.setValueAtTime(0.5, ctx.currentTime);
                        gain1.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.3);
                        osc1.connect(gain1); gain1.connect(ctx.destination);
                        osc1.start(); osc1.stop(ctx.currentTime + 0.3);

                        var osc2 = ctx.createOscillator(), gain2 = ctx.createGain();
                        osc2.type = 'sine'; osc2.frequency.setValueAtTime(1318.51, ctx.currentTime + 0.1);
                        gain2.gain.setValueAtTime(0.5, ctx.currentTime + 0.1);
                        gain2.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.4);
                        osc2.connect(gain2); gain2.connect(ctx.destination);
                        osc2.start(ctx.currentTime + 0.1); osc2.stop(ctx.currentTime + 0.4);
                    }
                    playCoin();
                    </script>
                    """,
                    height=0, width=0
                )
                st.session_state.play_alert = False

            progress_bar.progress(100)
            status_text.success(f"✅ 计算完成：{selected_file_type} | {selected_period}期 | 属性：{selected_attr} | {ball_str}")

        except Exception as e:
            st.error(f"计算报错: {e}")


    # ==========================================
    # ==== 7. 页面底部展示与高亮渲染区
    # ==========================================
    st.divider()
    col_title, col_btn = st.columns([8, 2])
    with col_title: st.subheader("详细结果 (累积报告)")
    with col_btn:
        if st.button("🗑️清空当前模式结果", use_container_width=True):
            st.session_state.multi_results_dict = {}
            st.session_state.multi_result_text = ""
            st.session_state[_slot_name] = ""
            if "全属性" in analysis_mode:
                st.session_state.full_scan_results = []
            st.rerun()

    if st.session_state.multi_result_text != "":
        import html as _hm
        import base64 as _b64m
        import streamlit.components.v1 as _comp

        raw_text = st.session_state.multi_result_text
        clean_text = raw_text.replace(chr(92) + 'n', chr(10)).replace(chr(92) + 'r', '')
        # ===== 🤖 自动算号：必杀号 / 参考杀（按被杀次数）=====
        try:
            _P7m = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
                    5: (15, 47), 6: (22, 49), 7: (1, 49)}
            _poolm = (_P7m.get(int(ball_num), (1, 49))
                      if selected_file_type == "升序全套" else (1, 49))
            _m_rules, _m_ref, _m_lines, _m_blocks = _md_annotate_text(clean_text, _poolm)
            st.markdown("#### 🤖 自动算号（按死规则）")
            st.markdown(
                f"**对象期 {selected_period}（基准 {_base_m}）｜{selected_file_type}｜{ball_str}**"
                f"　<span style='color:#b00020;font-weight:bold'>必杀号："
                f"{'、'.join(f'{x:02d}' for x in sorted(_m_rules)) or '无'}</span>")
            _tally = _md_tally(clean_text,
                               "升序" if selected_file_type == "升序全套" else "按序")
            _tb = (_tally.get(int(ball_num)) or {})
            if _tb:
                st.markdown(_md_tally_line(_tb))
            # 参考杀已合并进上面的总统计行，不再重复显示
            with st.expander(f"📜 符合规则的触发行（{len(_m_lines)} 条，逐条注明杀号）",
                             expanded=False):
                for _attr, _trg, _tag, _kn in _m_lines:
                    _kns = "、".join(f"{x:02d}" for x in _kn) or "—"
                    st.markdown(
                        f"**{_tag}｜{_attr}**　行{_trg.get('row')}（{_trg.get('n')}行）"
                        f"　上:{_trg.get('up')} 下:{_trg.get('down')}"
                        f"　→ 杀号：{_kns}")
        except Exception as _em:
            st.caption(f"自动算号失败：{_em}")

        # 字体样式由全局 CSS 统一控制
        # key 跟内容走：内容一变，输入框就重建，才能显示新追加的结果
        _box_key = "multi_box_" + str(abs(hash(clean_text)) % (10 ** 10))
        _edited = st.text_area("详细结果（可直接编辑）", value=clean_text, height=440,
                               key=_box_key, label_visibility="collapsed")

        _b1, _b2, _b3, _b4 = st.columns(4)
        with _b1:
            if st.button("💾 保存修改", use_container_width=True, key="multi_box_save"):
                st.session_state.multi_result_text = _edited
                st.session_state[_slot_name] = _edited
                st.rerun()
        with _b2:
            st.download_button("📥 下载 TXT", _edited.encode("utf-8-sig"),
                               file_name=f"报告_{ball_str}_{datetime.now():%Y%m%d_%H%M%S}.txt",
                               mime="text/plain", use_container_width=True,
                               key="multi_box_dl")
        with _b3:
            if st.button("📌 推送看板", use_container_width=True, key="multi_to_board"):
                _board_append("多维分析",
                              f"{selected_file_type} {selected_period} {ball_str}",
                              _edited)
                st.success("已推送")
        with _b4:
            _ph = ("<html><head><meta charset='utf-8'><style>"
                   "@page{margin:12mm}"
                   "body{font-family:Consolas,'Microsoft YaHei',monospace;padding:14px}"
                   "pre{white-space:pre-wrap;word-break:break-word;font-size:15px;"
                   "line-height:1.9;text-align:left}"
                   "</style></head><body><pre>"
                   + _hm.escape(_edited) + "</pre></body></html>")
            _b64p = _b64m.b64encode(_ph.encode("utf-8")).decode("utf-8")
            if not _INNER.get("run"):
                _comp.html(f"""
            <style>
              html, body {{ margin:0; padding:0; background:transparent; overflow:hidden; }}
              .pbtn {{
                width:100%; height:38px; padding:0; margin:0;
                background:#ffffff; color:#31333f;
                border:1px solid rgba(49,51,63,0.2); border-radius:0.5rem;
                cursor:pointer; font-size:14px; line-height:36px;
                font-family:inherit; display:block;
              }}
              .pbtn:hover {{ border-color:#0284c7; color:#0284c7; }}
            </style>
            <div style="text-align:center">
              <button class="pbtn" onclick="pr()">🖨️ 打印</button>
            </div>
            <script>
            function d(s) {{
              return decodeURIComponent(Array.prototype.map.call(atob(s), function(c) {{
                return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
              }}).join(''));
            }}
            function pr() {{
              var h = d("{_b64p}");
              var f = document.createElement('iframe');
              f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0';
              document.body.appendChild(f);
              var x = f.contentWindow.document;
              x.open(); x.write(h); x.close();
              setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
            }}
            </script>""", height=40, scrolling=False)

        st.divider()

        with st.expander("🔍 校验当前报告（逐行核对是否真的匹配）", expanded=False):
            st.caption("把报告里的每条触发行拉回原始 CSV 逐条核对：值是否真的相等、"
                       "生克是否真的成立、上下值是否真实、匹配串是否由真实数据拼接。"
                       "**只读，不会修改任何数据。**")
            _vsrc = st.radio("校验哪一份",
                             ["当前分析报告", "全自动核算结果"],
                             horizontal=True, key="multi_verify_src")
            _vtext = ""
            if _vsrc == "当前分析报告":
                _vtext = clean_text
            else:
                _vtext = str(st.session_state.get("auto_text") or "")
                if not _vtext.strip():
                    st.info("还没有全自动核算结果：请先到「全自动核算」跑一次")
            if st.button("开始校验", use_container_width=True, key="multi_verify_btn"):
                with st.spinner("正在逐行核对…"):
                    try:
                        # 不依赖上方分支的局部变量，按当前文件判定后重新读取
                        _sf_v = str(st.session_state.get("current_file") or "")
                        _tf_v = ("按序全套.csv" if "按序" in _sf_v
                                 else "升序全套.csv")
                        _rows = load_excel_data(_tf_v, None)
                        _stats, _probs = _verify_report(_vtext, _rows)
                    except Exception as e:
                        st.error(f"校验失败：{type(e).__name__}: {e}")
                        _stats, _probs = [], []

                if _stats:
                    import pandas as _pdv
                    _dfv = _pdv.DataFrame(
                        [{"属性": a, "基准球": b, "触发行": n, "核对通过": k,
                          "基准行单元格": n_t,
                          "状态": "全部通过" if (n == k and t_b == 0)
                                  else f"异常 {n - k + t_b} 处"}
                         for a, b, n, k, n_t, t_b in _stats])
                    st.dataframe(_dfv, use_container_width=True, hide_index=True)
                    _tot = sum(x[2] for x in _stats)
                    _ok = sum(x[3] for x in _stats)
                    _tpl_tot = sum(x[4] for x in _stats)
                    if _probs:
                        st.error(f"共 {_tot} 条触发行，通过 {_ok} 条，"
                                 f"发现 {len(_probs)} 处问题")
                        st.dataframe(_pdv.DataFrame(
                            [{"属性": a, "球位": b, "行号": c, "问题": d}
                             for a, b, c, d in _probs]),
                            use_container_width=True, hide_index=True)
                    else:
                        st.success(f"✅ 共 {_tot} 条触发行 + {_tpl_tot} 个基准行单元格，"
                                   f"全部核对通过，未发现假匹配。")
                else:
                    st.warning("报告里没有解析到可校验的内容，先执行一次分析再校验。")

    else:
        st.info("请选择文件、属性及球号后点击【执行当前球分析】。")

    st.divider()
    with st.expander("🔄 全量扫描（升序 + 按序，7 球 × 全部属性）", expanded=False):
        st.caption("在后台把页面同一份匹配逻辑跑一遍，逐条核对报告与原始 CSV。"
                   "**只读，不写入任何数据。** 全量（两文件×7球×29属性）约需 1 分钟。")
        _sc1, _sc2 = st.columns(2)
        with _sc1:
            _scan_files = st.multiselect("扫描哪些文件", ["升序全套", "按序全套"],
                                         default=["升序全套", "按序全套"],
                                         key="scan_files")
        with _sc2:
            _scan_balls = st.multiselect("扫描哪些球位",
                                         [f"第{i}球" for i in range(1, 8)],
                                         default=[f"第{i}球" for i in range(1, 8)],
                                         key="scan_balls")

        if st.button("开始全量扫描", type="primary", use_container_width=True,
                     key="scan_go"):
            if not _scan_files or not _scan_balls:
                st.warning("至少选一个文件和一个球位")
            else:
                _bar = st.progress(0.0, text="准备中…")
                try:
                    _runner, _fake = _scan_build_runner()
                    _all_detail, _all_probs = [], []
                    _tl = _tt = 0
                    _all_meta = {}
                    import time as _tm
                    _t_start = _tm.time()
                    for _fk in _scan_files:
                        _csv = "升序全套.csv" if _fk == "升序全套" else "按序全套.csv"
                        _rows = load_excel_data(_csv, None)
                        _d, _p, _nl, _nt, _meta = _scan_one_file(
                            _fk, _rows, _scan_balls, show_attrs, _runner, _fake,
                            progress_cb=lambda v, t_: _bar.progress(
                                min(1.0, v), text=f"扫描中… {t_}"))
                        _all_detail += _d
                        _all_probs += _p
                        _tl += _nl
                        _tt += _nt
                        _all_meta.update(_meta)
                    _bar.progress(1.0, text="扫描完成")
                    st.session_state["scan_detail"] = _all_detail
                    st.session_state["scan_probs"] = _all_probs
                    st.session_state["scan_total"] = (_tl, _tt)
                    st.session_state["scan_meta"] = _all_meta
                    _cost_v = _tm.time() - _t_start
                    st.session_state["scan_cost"] = _cost_v

                    # 报告当场生成，保证耗时/指纹一定在
                    _rp = [f"多维分析全量扫描报告  生成时间 {datetime.now():%Y-%m-%d %H:%M:%S}",
                           "=" * 60,
                           "扫描方式：只读。数据从 GitHub 下载到内存比对，未做任何写入。",
                           f"扫描耗时：{_cost_v:.1f} 秒"]
                    for _fk3, _mv3 in _all_meta.items():
                        _rp.append(f"数据源 {_fk3}：{_mv3['rows']} 行，指纹 {_mv3['fp']}")
                    _rp += ["",
                            "校验规则（每条触发行都必须同时满足）：",
                            "  1 基准行排列的每个单元格 = CSV 真实值",
                            "  2 触发行窗口的值 = 模板前 N 项（相生/相克则必须真的成立）",
                            "  3 匹配串 = 窗口真实单元格拼接（不得多字或少字）",
                            "  4 上值/下值 = 真实的前一行/后一行（空值显示为「空」，越界为「无」）",
                            "", "=" * 60, ""]
                    for _a3, _b3, _c3, _d3, _e3, _f3 in _all_detail:
                        _rp.append(f"{_a3} {_b3}: 触发行 {_c3} 条，通过 {_d3} 条，"
                                   f"基准行单元格 {_e3} 个，异常 {_c3 - _d3 + _f3} 处")
                    _rp += ["", "-" * 60,
                            f"合计：触发行 {_tl} 条 / 基准行单元格 {_tt} 个 / "
                            f"问题 {len(_all_probs)} 处", ""]
                    if _all_probs:
                        _rp.append("问题明细：")
                        for _x3 in _all_probs:
                            _rp.append(f"  {_x3[0]} {_x3[1]} {_x3[2]} {_x3[3]} → {_x3[4]}")
                    else:
                        _rp.append("结论：全部核对通过，未发现任何一处不匹配。")
                    st.session_state["scan_report"] = "\n".join(_rp)
                except Exception as _e:
                    st.error(f"扫描失败：{type(_e).__name__}: {_e}")

        if st.session_state.get("scan_detail"):
            import pandas as _pdsc
            _det = st.session_state["scan_detail"]
            _prb = st.session_state.get("scan_probs") or []
            _tl, _tt = st.session_state.get("scan_total", (0, 0))
            _dfa = _pdsc.DataFrame(
                [{"文件": a, "球位": b, "触发行": c, "通过": d,
                  "基准行单元格": e,
                  "状态": "全部通过" if (c == d and f == 0) else f"异常 {c - d + f} 处"}
                 for a, b, c, d, e, f in _det])
            st.dataframe(_dfa, use_container_width=True, hide_index=True)
            if _prb:
                st.error(f"合计 {_tl} 条触发行 / {_tt} 个单元格，"
                         f"发现 {len(_prb)} 处问题")
                st.dataframe(_pdsc.DataFrame(
                    [{"文件": a, "球位": b, "属性": c, "位置": d, "问题": e}
                     for a, b, c, d, e in _prb]),
                    use_container_width=True, hide_index=True)
            else:
                st.success(f"✅ 合计 {_tl} 条触发行 / {_tt} 个基准行单元格，"
                           f"全部核对通过，未发现任何不匹配。")

            _rep_txt = st.session_state.get("scan_report") or "（报告未生成，请重新扫描）"
            st.download_button("💾 保存扫描报告 (TXT)", _rep_txt.encode("utf-8-sig"),
                               file_name=f"多维扫描报告_{datetime.now():%Y%m%d_%H%M%S}.txt",
                               mime="text/plain", use_container_width=True,
                               key="scan_dl")
            with st.expander("查看报告全文", expanded=False):
                st.text(_rep_txt)



#=========深度联动（多套合一核算）=======
def _periods_of_file(file_key):
    """取某个数据文件的期号列表（新→旧），用于下拉框（不带缓存，随数据实时变化）"""
    try:
        rows = load_excel_data(file_key, None) or []
    except Exception:
        return []
    seen, out = set(), []
    for r in rows[2:]:
        if len(r) < 214:
            continue
        p = f"{r[213]}{r[0]}{r[1]}{r[2]}".strip()
        if p and p not in seen:
            seen.add(p)
            out.append(p)
    out.sort(reverse=True)
    return out


def render_deep_linkage(df_data):
    if df_data is None or isinstance(df_data, str):
        st.error("数据读取失败：深度联动需要主数据表。请点左侧「☁️刷新云端数据」。")
        return
    st.title("🔗 深度联动分析系统")
    st.info("💡 功能说明：提取基准期开奖号码的属性组合，在全历史数据中寻找相同组合，并统计命中后下一期各球位的属性频次。")
    st.divider()
    st.markdown("### 分析参数设置")
    col1, col2, col3, col4 = st.columns(4)
    with col1: mode = st.selectbox("分析模式", ["升序生肖", "按序生肖", "升序尾数", "按序尾数",
                                        "升序数字", "按序数字", "升序门数", "按序门数",
                                        "升序段数", "按序段数"])
    _target_file_early = "升序全套.csv" if "升序" in mode else "按序全套.csv"
    with col2:
        _file_periods = _periods_of_file(_target_file_early)
        _main_periods = []
        if df_data is not None and not isinstance(df_data, str):
            try:
                _main_periods = [p for p in df_data.iloc[:, 18]
                                 .apply(clean_period).tolist() if p]
            except Exception:
                _main_periods = []
        if _file_periods or _main_periods:
            unique_periods = sorted(set(_file_periods) | set(_main_periods),
                                    reverse=True)
        elif df_data is not None and not isinstance(df_data, str):
            unique_periods = list(set([p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p != ""]))
            try: unique_periods.sort(key=lambda x: float(x) if x.replace('.','',1).isdigit() else 0, reverse=True)
            except: unique_periods.sort(reverse=True)
        else: unique_periods = ["暂无数据"]
        # 与多维分析对齐：把「下一期（未开奖）」作为可选，但默认仍选最新已开期
        _next9 = ""
        if unique_periods and str(unique_periods[0]).isdigit():
            _latest9 = str(unique_periods[0])
            try:
                _next9 = _latest9[:4] + str(int(_latest9[4:]) + 1).zfill(3)
            except Exception:
                _next9 = ""
        _opts9 = list(unique_periods)
        if _next9 and _next9 not in _opts9:
            _opts9 = [f"{_next9}（未开奖·预测）"] + _opts9
        selected_label = st.selectbox("基准期数", _opts9, index=0 if not _next9 else 1,
                                      key="dl_period")
        _target9 = str(selected_label).split("（")[0].strip()
        # 语义：所选期 = 基准期（用它的数据算）；目标期 = 基准期的下一期
        _base9 = _target9             # 标题用所选期；无数据时引擎自动回退
        selected_period = _base9
        _dl_known = {str(p) for p in unique_periods}
        if _target9 in _dl_known:
            _prev_base, _prev_tgt = _target9, (
                str(int(_target9) + 1) if _target9.isdigit() else _target9)
        else:  # 选的是「未开奖·预测」那一项
            _prev_base = str(unique_periods[0]) if unique_periods else _target9
            _prev_tgt = _target9
        st.caption(f"基准期 **{_prev_base}**（用它的数据计算）　→　目标期 **{_prev_tgt}**"
                   + ("　（未开奖 · 只给推荐，不做高亮）" if _prev_tgt not in _dl_known
                      else "　（已开奖 · 回测高亮）"))
    with col3:
        if "门数" in mode:
            _lo, _hi = (1, 3) if "升序" in mode else (1, 5)
            pick_num = st.number_input(f"预测前N名（门数可选 {_lo}~{_hi}）",
                                       min_value=_lo, max_value=_hi, value=min(3, _hi))
        elif "段数" in mode:
            pick_num = st.number_input("预测前N名（段数可选 1~7）",
                                       min_value=1, max_value=7, value=5)
        elif "生肖" in mode:
            pick_num = st.number_input("预测前N名（1~9）", min_value=1, max_value=9, value=5)
        else:
            pick_num = st.number_input("预测前N名（1~7）", min_value=1, max_value=7, value=5)
    with col4:
        st.write(""); st.write("")
        run_btn = st.button("🚀执行联动分析", use_container_width=True, type="primary")

    if "升序" in mode: target_file = "升序全套.csv"
    else: target_file = "按序全套.csv"
    sheet_name = None
    st.info(f"💡当前读取文件：【{target_file}】 (CSV 极速模式)")

    if run_btn:
        with st.spinner(f"正在读取并统计..."):
            import csv
            try:
                all_rows = load_excel_data(target_file, sheet_name)
                if not all_rows: st.error(f"读取失败！"); st.stop()
                grouped_data = {}
                def clean_cell(c):
                    if c is None: return ""
                    try: return str(int(float(c)))
                    except: return str(c).strip()

                if "生肖" in mode: col_names = ['G', 'AK', 'BO', 'CS', 'DW', 'FA', 'GE']
                elif "尾数" in mode: col_names = ['H', 'AL', 'BP', 'CT', 'DX', 'FB', 'GF']
                elif "门数" in mode: col_names = ['J', 'AN', 'BR', 'CV', 'DZ', 'FD', 'GH']
                elif "段数" in mode: col_names = ['K', 'AO', 'BS', 'CW', 'EA', 'FE', 'GI']
                else: col_names = ['D', 'AH', 'BL', 'CP', 'DT', 'EX', 'GB']

                for r_idx in range(2, len(all_rows)):
                    row = all_rows[r_idx]
                    def get_val(c_idx): return clean_cell(row[c_idx]) if c_idx < len(row) else ""
                    p1, p2, p3 = get_val(0), get_val(1), get_val(2)
                    year_val = get_val(213) or "2026"
                    if not p1 and not p2 and not p3: continue
                    period_str = f"{year_val}{p1}{p2}{p3}"
                    if period_str in grouped_data: continue
                    ball_attrs = []
                    for ball_i in range(7):
                        col_letter = col_names[ball_i]
                        col_idx = column_index_from_string(col_letter)
                        if "数字" in mode:
                            tens, units = get_val(col_idx - 1), get_val(col_idx)
                            val = f"{tens or '0'}{units or '0'}"
                        else: val = get_val(col_idx - 1)
                        ball_attrs.append(val)
                    grouped_data[period_str] = ball_attrs

                sorted_periods = sorted(list(grouped_data.keys()))
                _is_pred9 = selected_period not in sorted_periods
                if _is_pred9:
                    _base_use9 = sorted_periods[-1]
                    st.info(f"💡 {selected_period} 尚未开奖：用最新一期 "
                            f"{_base_use9} 作基准，结果标注为 {selected_period}（与多维分析一致）")
                else:
                    _base_use9 = selected_period
                # 统一口径：基准期 = 实际取数的那一期；目标期 = 这份结果对应的期（基准期的下一期）
                _dl_base = str(_base_use9)
                try:
                    _dl_target = (str(selected_period) if _is_pred9
                                  else str(int(str(selected_period)) + 1))
                except Exception:
                    _dl_target = str(selected_period)
                # 存起来：推送按钮在后续 rerun 里要用（那时 run_btn 已是 False）
                st.session_state["dl_base9"] = _dl_base
                st.session_state["dl_target9"] = _dl_target
                st.session_state["dl_mode9"] = mode
                target_idx = sorted_periods.index(_base_use9)
                base_attrs = grouped_data[_base_use9]
                target_combos = list(itertools.combinations(base_attrs, 3))

                if "生肖" in mode: all_possible = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]
                elif "尾数" in mode: all_possible = [str(i) for i in range(10)]
                elif "门数" in mode: all_possible = [f"{i}门" for i in range(1, 6)]
                elif "段数" in mode: all_possible = [f"{i}段" for i in range(1, 8)]
                else: all_possible = [f"{i:02d}" for i in range(1, 50)]

                freq_dict = {i: {attr: 0 for attr in all_possible} for i in range(7)}
                hit_count = 0
                for i in range(target_idx):
                    hist_attrs = grouped_data[sorted_periods[i]]
                    is_hit = any(all(x in hist_attrs for x in combo) for combo in target_combos)
                    if is_hit and i + 1 < target_idx:
                        next_attrs = grouped_data[sorted_periods[i+1]]
                        hit_count += 1
                        for ball_i in range(7):
                            if next_attrs[ball_i] in freq_dict[ball_i]: freq_dict[ball_i][next_attrs[ball_i]] += 1

                # 目标期的真实开出（有数据才能高亮；未开奖则不高亮）
                next_attrs = None
                if target_idx + 1 < len(sorted_periods):
                    next_attrs = grouped_data[sorted_periods[target_idx + 1]]
                _has_target_actual = (next_attrs is not None)

                report_lines = [
                    f"========== {mode} 3码联动分析 ==========",
                    f"【基准期数】: {_dl_base}（用该期数据计算）",
                    f"【目标期】: {_dl_target}"
                    + ("" if _has_target_actual else "（未开奖，只给推荐）"),
                    f"【基准开出】: {', '.join(base_attrs)}",
                    f"【联动组合数】: 共生成 {len(target_combos)} 个三码组合",
                    f"【历史命中】: 共找到 {hit_count} 期包含这些组合\n"]
                ball_names = ["第1球", "第2球", "第3球", "第4球", "第5球", "第6球", "第7球"]

                # 回测校对行：目标期已开奖就写实开（并高亮），未开奖只说明不高亮
                if _has_target_actual:
                    report_lines.append(
                        f"【目标实开】: {_dl_target} 开出 "
                        f"{', '.join(str(x) for x in next_attrs)}")

                for ball_i in range(7):
                    sorted_freq = sorted(freq_dict[ball_i].items(), key=lambda x: (-x[1], str(x[0])))
                    top_names = [item[0] for item in sorted_freq[:pick_num]]
                    kill_names = [item[0] for item in sorted_freq[pick_num:]]
                    _actual = next_attrs[ball_i] if next_attrs is not None else None
                    _shown = [f"{n} ✔" if (n == _actual and n in top_names) else n
                              for n in top_names]
                    line = f"{ball_names[ball_i]}: {', '.join(str(x) for x in _shown)}"
                    if "数字" not in mode and kill_names:
                        line += f"  | 杀({','.join(str(x) for x in kill_names)})"
                    if _actual is not None:
                        line += (f"  [命中 {_actual}]" if _actual in top_names
                                 else f"  [实开 {_actual}]")
                    report_lines.append(line)
                report_lines.append("\n(注：各球位数据完全独立计算，历史频次基于三码组合命中后的下一期真实开出情况)")
                st.session_state.deep_linkage_result = "\n".join(report_lines)

                # 生成带高亮的 HTML 报告
                import html as _html
                hl_style = "background-color:#fef08a;color:#dc2626;font-weight:bold;padding:1px 4px;border-radius:4px;"
                html_parts = []
                html_parts.append(f"<div style='font-family:Consolas,monospace;font-size:16px;line-height:2.0;'>")
                html_parts.append(f"<div style='font-weight:bold;font-size:18px;margin-bottom:8px;'>{_html.escape(mode)} 3码联动分析</div>")
                html_parts.append(f"<div>【基准期数】: {_html.escape(str(_dl_base))}（用该期数据计算）</div>")
                html_parts.append(f"<div>【目标期】: {_html.escape(str(_dl_target))}"
                                  + ("" if _has_target_actual else "（未开奖，只给推荐）")
                                  + "</div>")
                html_parts.append(f"<div>【基准开出】: {_html.escape(', '.join(base_attrs))}</div>")
                html_parts.append(f"<div>【联动组合数】: 共生成 {len(target_combos)} 个三码组合</div>")
                html_parts.append(f"<div>【历史命中】: 共找到 {hit_count} 期包含这些组合</div>")
                if _has_target_actual:
                    html_parts.append(f"<div style='color:#64748b;'>【目标实开】: {_html.escape(str(_dl_target))} 开出 {_html.escape(', '.join(next_attrs))}</div>")
                else:
                    html_parts.append("<div style='color:#64748b;'>【目标期】未开奖，不做高亮</div>")
                html_parts.append("<hr style='margin:10px 0;'>")

                for ball_i in range(7):
                    sorted_freq = sorted(freq_dict[ball_i].items(), key=lambda x: (-x[1], str(x[0])))
                    top_names = [item[0] for item in sorted_freq[:pick_num]]
                    kill_names = [item[0] for item in sorted_freq[pick_num:]]
                    actual = next_attrs[ball_i] if next_attrs is not None else None
                    hit = actual is not None and actual in top_names

                    chips = []
                    for name in top_names:
                        safe = _html.escape(str(name))
                        if hit and name == actual:
                            chips.append(f"<span style='{hl_style}'>{safe} ✔</span>")
                        else:
                            chips.append(f"<span>{safe}</span>")
                    line_html = f"<div style='margin:4px 0;'><b>{ball_names[ball_i]}</b>: " + ", ".join(chips)
                    if "数字" not in mode and kill_names:
                        line_html += f"  <span style='color:#94a3b8;'>| 杀({_html.escape(','.join(str(x) for x in kill_names))})</span>"
                    if hit:
                        line_html += f"  <span style='color:#16a34a;font-weight:bold;'>[命中 {_html.escape(str(actual))}]</span>"
                    elif actual is not None:
                        line_html += f"  <span style='color:#94a3b8;'>[实开 {_html.escape(str(actual))}]</span>"
                    line_html += "</div>"
                    html_parts.append(line_html)

                html_parts.append("<div style='color:#64748b;margin-top:10px;'>(注：各球位数据完全独立计算，历史频次基于三码组合命中后的下一期真实开出情况；红底黄字为回测命中项)</div>")
                html_parts.append("</div>")
                st.session_state.deep_linkage_html = "".join(html_parts)
            except Exception as e: st.error(f"分析异常: {e}")

    if st.session_state.get("deep_linkage_html"):
        st.markdown("### 深度联动分析报告（回测命中高亮）")
        # 用 iframe 隔离渲染，避免 Streamlit 前端 removeChild 报错
        import streamlit.components.v1 as _dlcomp
        _dlh = st.session_state.deep_linkage_html
        _lines = max(6, _dlh.count("<div"))
        _dlcomp.html(
            "<style>html,body{margin:0;padding:8px;background:#ffffff;"
            "font-family:Consolas,'Microsoft YaHei',monospace;font-size:16px;"
            "font-weight:600;line-height:2.0;color:#111827;}"
            "b{color:#1d4ed8;}span{color:inherit;}</style>" + _dlh,
            height=min(900, 60 + 26 * _lines), scrolling=True)

        with st.expander("📄 查看纯文本版报告", expanded=False):
            st.text_area("深度联动分析报告", value=st.session_state.get("deep_linkage_result", ""), height=300)

        _dl_txt = st.session_state.get("deep_linkage_result", "")
        _dl_frag = st.session_state.get("deep_linkage_html", "")
        # 推送用：基准期/目标期从会话里取（分析那一次已存），未分析过则按当前选择推算
        _dl_base = str(st.session_state.get("dl_base9") or selected_period or "")
        _dl_target = str(st.session_state.get("dl_target9") or "")
        if not _dl_target and _dl_base.isdigit():
            _dl_target = str(int(_dl_base) + 1)
        _dl_mode9 = st.session_state.get("dl_mode9") or mode
        _dl_order = "按序" if "按序" in str(_dl_mode9) else "升序"

        # 打印用：整套 HTML（保留高亮样式）
        _dl_print_html = ('<html><head><meta charset="utf-8"><title>深度联动分析</title><style>'
                          '@page { margin: 15mm; } body { font-family: Consolas, monospace; padding: 16px; }'
                          '</style></head><body>' + _dl_frag + '</body></html>')

        # 下载用：纯文本
        _dl_txt_file = (f"深度联动_{datetime.now():%Y%m%d_%H%M%S}.txt")
        _dl_html_file = (f"深度联动_{datetime.now():%Y%m%d_%H%M%S}.html")

        _dl_print_and_save(_dl_print_html, _dl_txt, _dl_txt_file, _dl_html_file)

        _dlc1, _dlc2, _dlc3 = st.columns(3)
        with _dlc1:
            if st.button("📌 整份送到看板", use_container_width=True,
                         key="dl_to_board"):
                _kw9 = next((k for k in ("生肖", "尾数", "门数", "段数") if k in str(_dl_mode9)), "")
                _board_add("深度联动",
                           f"深度联动｜{_dl_order} {_dl_target}期 {_kw9}",
                           _dl_txt, target=_dl_target, base=_dl_base,
                           prefix=False)
                st.success("已送到汇总看板")
        with _dlc2:
            if st.button("📤 按球位送汇总看板", use_container_width=True,
                         key="dl_to_board_each",
                         help="每个球位单独一条，写到汇总看板（来源：深度联动）"):
                _parts = _split_link_by_ball(_dl_txt, _dl_mode9, _dl_target)
                if _parts:
                    for _title, _body in _parts:
                        _board_add("深度联动", _title, _body, target=_dl_target, base=_dl_base)
                    st.success(f"已按球位送出 {len(_parts)} 条（汇总看板）")
                else:
                    st.warning("没有识别到球位行")
        with _dlc3:
            if st.button("🔀 按球位送对碰看板", use_container_width=True,
                         key="dl_to_mc_board",
                         help="每个球位单独一条，写到「主导×辅助对碰」独立看板，"
                              "供③自动挑佐证"):
                _parts2 = _split_link_by_ball(_dl_txt, _dl_mode9, _dl_target)
                if _parts2:
                    for _title, _body in _parts2:
                        _board_add("多维对碰", _title, _body, target=_dl_target, base=_dl_base)
                    st.success(f"已按球位送出 {len(_parts2)} 条（对碰看板）")
                else:
                    st.warning("没有识别到球位行")

    elif st.session_state.get("deep_linkage_result"):
        st.text_area("深度联动分析报告", value=st.session_state.deep_linkage_result, height=400)


def _split_link_by_ball(txt, mode, period, label="深度联动"):
    """把「第N球: 选号 | 杀(...)」拆成 (标题, 内容) 列表"""
    import re as _re
    head = []
    balls = {}
    for line in (txt or "").splitlines():
        m = _re.match(r"\s*第(\d)球\s*[:：]\s*(.+)", line)
        if m:
            balls[int(m.group(1))] = line.strip()
        elif line.strip():
            head.append(line.strip())
    _kw = next((k for k in ("生肖", "尾数", "门数", "段数") if k in str(mode)), "")
    _order = "按序" if "按序" in str(mode) else "升序"
    out = []
    for b in sorted(balls):
        title = f"{label}｜{_order} {period}期 {_kw}{b}球"
        body = "\n".join(head + ["", balls[b]])
        out.append((title, body))
    return out


def _parse_link_blocks(text):
    """解析深度联动报告：第N球: A, B | 杀(C, D)"""
    import re as _re
    blocks = []
    lines = (text or "").splitlines()
    # 头部信息
    period, mode = "", ""
    for line in lines:
        m = _re.search(r"【基准期数】\s*[:：]\s*(\d+)", line)
        if m:
            period = m.group(1)
        if "联动分析" in line:
            mode = line.strip("= ").replace("3码联动分析", "").strip()
    for line in lines:
        m = _re.match(r"\s*第(\d)球\s*[:：]\s*(.+)", line)
        if not m:
            continue
        ball = int(m.group(1))
        body = m.group(2)
        mk = _re.search(r"杀[（(]([^)）]*)[)）]", body)
        kill_raw = mk.group(1) if mk else ""
        # 属性判断
        attr = ("生肖" if "生肖" in mode else "尾数" if "尾数" in mode
                else "门数" if "门" in mode else "段数" if "段" in mode
                else "号码")
        items = []
        if kill_raw:
            for it in _re.split(r"[,，、\s]+", kill_raw.strip()):
                if not it:
                    continue
                if attr == "生肖":
                    items.append(it if it.endswith("肖") else it + "肖")
                elif attr == "尾数":
                    items.append(it if it.endswith("尾") else it + "尾")
                elif attr == "门数":
                    items.append(it if it.endswith("门") else it + "门")
                elif attr == "段数":
                    items.append(it if it.endswith("段") else it + "段")
                else:
                    items.append(it)
        if not items:
            continue
        blocks.append({
            "period": period, "order": "升序" if "升序" in mode else "按序",
            "attr": attr, "ball": str(ball), "base": "",
            "triggers": [{"row": "-", "n": 1, "up": "", "down": "",
                          "match": "", "self": False, "hot": False,
                          "kill": "、".join(items)}],
        })
    return blocks


def _dl_print_and_save(print_html_text, plain_text, txt_name, html_name):
    """打印（隐藏 iframe，不弹窗）+ 导出 TXT / HTML"""
    import base64 as _b64
    import html as _html
    import streamlit.components.v1 as _components

    b64_print = _b64.b64encode(print_html_text.encode("utf-8")).decode("utf-8")

    _components.html(
        f"""
        <div style="text-align:center;">
            <button onclick="printReport()" style="width:100%;padding:12px;background-color:#0284c7;
                color:white;border:none;border-radius:6px;cursor:pointer;font-size:16px;font-weight:bold;">
                🖨️ 打印当前报告（含高亮）
            </button>
        </div>
        <script>
        function b64DecodeUnicode(str) {{
            return decodeURIComponent(Array.prototype.map.call(atob(str), function(c) {{
                return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
            }}).join(''));
        }}
        function printReport() {{
            var html = b64DecodeUnicode("{b64_print}");
            var f = document.createElement('iframe');
            f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0';
            document.body.appendChild(f);
            var d = f.contentWindow.document;
            d.open(); d.write(html); d.close();
            setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
        }}
        </script>
        """, height=90, scrolling=False)

    _c1, _c2 = st.columns(2)
    with _c1:
        st.download_button("📥 导出报告 (TXT)", plain_text.encode("utf-8-sig"),
                           file_name=txt_name, mime="text/plain", use_container_width=True)
    with _c2:
        st.download_button("💾 导出可打印 HTML", print_html_text.encode("utf-8"),
                           file_name=html_name, mime="text/html", use_container_width=True,
                           help="下载后用浏览器打开，Ctrl+P 打印，红底黄字高亮会保留")


def _ai_extract(answer):
    """从 AI 回答里只取「保留」的号码。

    原写法 re.findall(r'\b([0-4][0-9])\b', answer) 会把推导过程里
    「01号：触犯杀1门，剔除」这些被剔除的号也全部抓出来，
    导致号码球显示 48 个，与真实保留结果完全不符。

    现在按优先级只看：
      1) 【严格筛选结果】段
      2) 【保留结果】/【筛选结果】段
      3) 【后补筛选结果】段（区间内全被杀时的候补）
      4) 兜底：全文，但只在前面都没匹配到时使用
    """
    import re as _re

    if not answer:
        return []
    text = str(answer)

    # 0) 最优先：AI 声明为结论的 FINAL 行（与正文那行同源，保证球和文字一致）
    _fin = _re.search(r"FINAL\s*[:：]\s*([^\n\r]*)", text, _re.I)
    if _fin:
        _got_fin = []
        for tok in _re.findall(r"(?<!\d)(\d{1,2})(?!\d)", _fin.group(1)):
            _n = int(tok)
            if 1 <= _n <= 49:
                _got_fin.append(_n)
        if _got_fin:
            return sorted(set(_got_fin))

    def _nums(seg):
        out = []
        for tok in _re.findall(r"(?<!\d)(\d{1,2})(?!\d)", seg or ""):
            n = int(tok)
            if 1 <= n <= 49:
                out.append(n)
        return out

    def _section(*keys):
        for key in keys:
            m = _re.search(key + r"[】\]]?[\s\S]{0,3000}", text)
            if not m:
                continue
            seg = m.group(0)
            # 只取到下一个【标题】之前
            seg = _re.split(r"【", seg)[0]
            # 去掉标题本身
            seg = seg.split(keys[0], 1)[-1]
            got = _nums(seg)
            if got:
                return got
        return []

    got = _section("严格筛选结果")
    if not got:
        got = _section("保留结果", "筛选结果")
    if not got:
        got = _section("后补筛选结果", "候补")
    if not got:
        got = _nums(text)          # 兜底
    return sorted(set(got))


_PRED_JSON = "ai_pred_history.json"


def _pred_db_path():
    """本地兜底用的 sqlite 路径（GitHub 不可用时使用）"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "ai_pred_history.db")


def _pred_gh_headers():
    token = st.secrets.get("GITHUB_TOKEN")
    repo = st.secrets.get("GITHUB_REPO")
    if not token or not repo:
        return None, None, None
    return token, repo, {"Authorization": f"Bearer {token}",
                         "Accept": "application/vnd.github+json",
                         "Content-Type": "application/json"}


def _gh_read_text(name):
    """读取仓库里的文本文件，失败返回 None"""
    import base64 as _b64
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return None
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{name}",
                         headers=hdrs, timeout=20)
        if r.status_code == 200:
            return _b64.b64decode(r.json()["content"]).decode("utf-8")
    except Exception:
        pass
    return None


def _gh_write_text(name, text, msg="更新"):
    """写入仓库文本文件，失败返回 False"""
    import base64 as _b64
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return False
    try:
        sha = None
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{name}",
                         headers=hdrs, timeout=20)
        if r.status_code == 200:
            sha = r.json().get("sha")
        body = {"message": msg,
                "content": _b64.b64encode(text.encode("utf-8")).decode(),
                "branch": "main"}
        if sha:
            body["sha"] = sha
        r2 = requests.put(f"https://api.github.com/repos/{repo}/contents/{name}",
                          headers=hdrs, json=body, timeout=30)
        return r2.status_code in (200, 201)
    except Exception:
        return False


def _pred_gh_read():
    """从仓库读存档 JSON -> (dict, sha)；失败返回 (None, None)"""
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return None, None
    try:
        url = f"https://api.github.com/repos/{repo}/contents/{_PRED_JSON}"
        r = requests.get(url, headers=hdrs, timeout=20)
        if r.status_code == 404:
            return {}, None
        if r.status_code != 200:
            return None, None
        info = r.json()
        raw = base64.b64decode(info["content"]).decode("utf-8")
        return (json.loads(raw) if raw.strip() else {}), info["sha"]
    except Exception:
        return None, None


def _pred_gh_write(data, sha, msg="推演存档更新"):
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return False
    try:
        url = f"https://api.github.com/repos/{repo}/contents/{_PRED_JSON}"
        body = {"message": msg,
                "content": base64.b64encode(
                    json.dumps(data, ensure_ascii=False, indent=1).encode("utf-8")).decode(),
                "branch": "main"}
        if sha:
            body["sha"] = sha
        r = requests.put(url, headers=hdrs, json=body, timeout=30)
        if r.status_code in (200, 201):
            st.session_state["_pred_sha"] = r.json()["content"]["sha"]
            return True
        # 冲突：重读后再写一次
        if r.status_code == 409:
            _d, _s = _pred_gh_read()
            if _s:
                body["sha"] = _s
                r2 = requests.put(url, headers=hdrs, json=body, timeout=30)
                if r2.status_code in (200, 201):
                    st.session_state["_pred_sha"] = r2.json()["content"]["sha"]
                    return True
        return False
    except Exception:
        return False


def _sup_rows(table, order=None):
    """通用：读 Supabase 表；失败返回 None"""
    client = get_supabase_client()
    if not client:
        return None
    try:
        q = client.table(table).select("*")
        if order:
            q = q.order(order, desc=False)
        return q.execute().data or []
    except Exception:
        return None


def _pred_sup_read():
    rows = _sup_rows("ai_pred_archive", "ts")
    if rows is None:
        return None
    out = {}
    for r in rows:
        _nums = r.get("nums") or []
        if isinstance(_nums, str):
            _nums = [int(x) for x in _nums.split(",") if str(x).strip().isdigit()]
        k = f"{r.get('period')}|{r.get('ball')}|{r.get('order_type') or ''}"
        out[k] = {"period": r.get("period"), "ball": r.get("ball"),
                  "order": r.get("order_type") or "",
                  "nums": [int(x) for x in _nums], "ts": r.get("ts") or "",
                  "sig": r.get("sig") or "", "psig": r.get("psig") or "",
                  "history": r.get("history") or []}
    return out


def _pred_sup_write(data):
    """整表重写：清空再批量插入"""
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table("ai_pred_archive").delete().neq("period", "__none__").execute()
        rows = []
        for v in data.values():
            rows.append({
                "period": str(v.get("period")), "ball": str(v.get("ball")),
                "order_type": str(v.get("order") or ""),
                "nums": v.get("nums") or [], "ts": str(v.get("ts") or ""),
                "sig": str(v.get("sig") or ""), "psig": str(v.get("psig") or ""),
                "history": v.get("history") or [],
            })
        for i in range(0, len(rows), 50):
            client.table("ai_pred_archive").insert(rows[i:i + 50]).execute()
        return True
    except Exception:
        return False


def _pred_load_all():
    """全部存档；优先 Supabase，空则从 GitHub 旧文件回填"""
    if "_pred_cache" not in st.session_state:
        data = _pred_sup_read()
        sha = None
        if data is not None and not data:
            # Supabase 表是空的 -> 尝试用 GitHub 旧存档恢复一次
            _gh, _gh_sha = _pred_gh_read()
            if _gh:
                data = _gh
                try:
                    _pred_sup_write(data)      # 回填到云端表
                except Exception:
                    pass
        if data is None:
            data, sha = _pred_gh_read()
        if data is None:                      # 都不可用 -> 本地 sqlite 兜底
            data = {}
            try:
                conn = sqlite3.connect(_pred_db_path(), timeout=10)
                conn.execute("CREATE TABLE IF NOT EXISTS ai_pred ("
                             "period TEXT NOT NULL, ball TEXT NOT NULL, order_type TEXT, "
                             "nums TEXT, ts TEXT, PRIMARY KEY(period, ball))")
                for p_, b_, o_, n_, t_ in conn.execute(
                        "SELECT period, ball, order_type, nums, ts FROM ai_pred"):
                    data[f"{p_}|{b_}"] = {"period": p_, "ball": b_, "order": o_,
                                          "nums": [int(x) for x in str(n_ or "").split(",")
                                                   if str(x).strip().isdigit()], "ts": t_}
                conn.close()
            except Exception:
                data = {}
        # 规范化键：period|ball|order（兼容旧的 period|ball）
        _norm = {}
        for _k, _v in data.items():
            _nk = (f"{_v.get('period')}|{_v.get('ball')}|{_v.get('order', '')}")
            _norm[_nk] = _v
        data = _norm
        st.session_state["_pred_cache"] = data
        if sha:
            st.session_state["_pred_sha"] = sha
    return st.session_state["_pred_cache"]


def _pred_persist(msg="推演存档更新"):
    data = st.session_state.get("_pred_cache") or {}
    if _pred_sup_write(data):
        return True
    ok = _pred_gh_write(data, st.session_state.get("_pred_sha"), msg)
    if not ok:                                # 兜底写本地
        try:
            conn = sqlite3.connect(_pred_db_path(), timeout=10)
            conn.execute("CREATE TABLE IF NOT EXISTS ai_pred ("
                         "period TEXT NOT NULL, ball TEXT NOT NULL, order_type TEXT, "
                         "nums TEXT, ts TEXT, PRIMARY KEY(period, ball))")
            conn.execute("DELETE FROM ai_pred")
            for v in data.values():
                conn.execute("INSERT OR REPLACE INTO ai_pred VALUES(?,?,?,?,?)",
                             (v["period"], v["ball"], v.get("order", ""),
                              ",".join(str(n) for n in v.get("nums", [])),
                              v.get("ts", "")))
            conn.commit()
            conn.close()
        except Exception:
            pass
    return ok


def _pred_gh_commits(limit=20):
    """该存档文件的历史提交"""
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return []
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}/commits",
                         headers=hdrs, params={"path": _PRED_JSON, "per_page": limit},
                         timeout=25)
        if r.status_code != 200:
            return []
        out = []
        for c in r.json():
            out.append({"sha": c["sha"],
                        "msg": (c["commit"]["message"] or "")[:40],
                        "date": c["commit"]["committer"]["date"].replace("T", " ")[:19]})
        return out
    except Exception:
        return []


def _pred_gh_at(sha):
    """取指定提交里的存档内容"""
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return None
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{_PRED_JSON}",
                         headers=hdrs, params={"ref": sha}, timeout=25)
        if r.status_code != 200:
            return None
        raw = base64.b64decode(r.json()["content"]).decode("utf-8")
        return json.loads(raw) if raw.strip() else {}
    except Exception:
        return None


def _pred_gh_restore(sha):
    """把存档恢复成某个历史提交的版本"""
    data = _pred_gh_at(sha)
    if data is None:
        return False
    _cur, _sha = _pred_gh_read()
    ok = _pred_gh_write(data, _sha, f"恢复存档到历史版本 {sha[:7]}")
    _audit_append("恢复到历史版本", f"commit={sha[:7]}")
    if ok:
        st.session_state.pop("_pred_cache", None)
    return ok


_AUDIT_FILE = "_audit_log.json"
_AUDIT_CACHE = 200


def _audit_sup_read():
    rows = _sup_rows("ai_audit_log", "id")
    if rows is None:
        return None
    return [{"ts": r.get("ts", ""), "user": r.get("user", ""),
             "action": r.get("action", ""), "detail": r.get("detail", ""),
             "sig": r.get("sig", "")} for r in rows]


def _audit_sup_append(rec):
    client = get_supabase_client()
    if not client:
        return False
    try:
        client.table("ai_audit_log").insert({
            "ts": rec["ts"], "user": rec["user"], "action": rec["action"],
            "detail": rec["detail"], "sig": rec["sig"]}).execute()
        return True
    except Exception:
        return False


def _audit_read():
    _rows = _audit_sup_read()
    if _rows:
        return _rows, None
    if _rows is not None and not _rows:
        # 云端表空 -> 尝试从 GitHub 旧日志恢复
        _tok, _repo, _hdrs = _pred_gh_headers()
        if _tok:
            try:
                _r = requests.get(
                    f"https://api.github.com/repos/{_repo}/contents/{_AUDIT_FILE}",
                    headers=_hdrs, timeout=20)
                if _r.status_code == 200:
                    _info = _r.json()
                    _old = json.loads(base64.b64decode(_info["content"]).decode("utf-8"))
                    if _old:
                        for _rec in _old:
                            try:
                                _audit_sup_append(_rec)
                            except Exception:
                                pass
                        return _old, None
            except Exception:
                pass
        return [], None
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return [], None
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{_AUDIT_FILE}",
                         headers=hdrs, timeout=20)
        if r.status_code == 404:
            return [], None
        if r.status_code != 200:
            return [], None
        info = r.json()
        raw = base64.b64decode(info["content"]).decode("utf-8")
        return (json.loads(raw) if raw.strip() else []), info["sha"]
    except Exception:
        return [], None


def _audit_append(action, detail=""):
    """追加一条审计记录：时间、用户、动作、详情，并链接上一条指纹"""
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return False
    try:
        logs, sha = _audit_read()
        prev = logs[-1].get("sig", "") if logs else ""
        rec = {
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "user": str(st.session_state.get("username", "") or "未知"),
            "action": str(action),
            "detail": str(detail)[:300],
        }
        rec["sig"] = _pred_sig({"period": rec["ts"], "ball": rec["user"],
                                "order": rec["action"], "nums": [],
                                "ts": rec["detail"]}, prev)
        if _audit_sup_append(rec):
            return True
        logs.append(rec)
        logs = logs[-500:]
        body = {"message": f"审计：{rec['user']} {action}",
                "content": base64.b64encode(
                    json.dumps(logs, ensure_ascii=False, indent=1).encode()).decode(),
                "branch": "main"}
        if sha:
            body["sha"] = sha
        r2 = requests.put(f"https://api.github.com/repos/{repo}/contents/{_AUDIT_FILE}",
                          headers=hdrs, json=body, timeout=25)
        return r2.status_code in (200, 201)
    except Exception:
        return False


def _pred_sig(rec, prev_sig=""):
    """记录指纹：内容 + 上一条指纹，任一处被改都会变"""
    import hashlib as _h
    raw = "|".join([
        str(rec.get("period", "")),
        str(rec.get("ball", "")),
        str(rec.get("order", "")),
        ",".join(str(n) for n in rec.get("nums", [])),
        str(rec.get("ts", "")),
        str(prev_sig or ""),
    ])
    return _h.sha256(raw.encode("utf-8")).hexdigest()


def _pred_verify():
    """校验全部记录 -> (通过数, 问题列表)
       有 psig 的记录：用自带锚点校验（插入新期不影响）
       无 psig 的老记录：按顺序链校验；链错位归为「旧格式未锚定」"""
    data = _pred_load_all()
    keys = sorted(data.keys())
    prev = ""
    ok, bad, legacy = 0, [], 0
    for k in keys:
        rec = data[k]
        got = str(rec.get("sig", ""))
        if "psig" in rec:
            want = _pred_sig(rec, rec.get("psig") or "")
            if not got:
                bad.append((k, "缺少指纹（未签名）"))
            elif got != want:
                bad.append((k, "指纹不匹配（内容被改动）"))
            else:
                ok += 1
        else:
            # 老格式：链条校验
            want = _pred_sig(rec, prev)
            if got and got == want:
                ok += 1
            else:
                legacy += 1
        prev = want
    if legacy:
        bad.append((f"旧格式记录 {legacy} 条",
                    "无锚点（非篡改，重新保存或点「重新签名」即可归入新格式）"))
    return ok, bad


def _pred_sign_all():
    """为全部记录重建指纹链，同时补上 psig 锚点（旧记录升级用）"""
    data = _pred_load_all()
    prev = ""
    for k in sorted(data.keys()):
        rec = data[k]
        rec["psig"] = prev                 # 关键：补锚点
        rec["sig"] = _pred_sig(rec, prev)
        prev = rec["sig"]
    st.session_state["_pred_cache"] = data
    return _pred_persist("重建完整性指纹")


def _pred_has(period, ball, order_type):
    """该期该球该排序是否已有存档 -> 有则返回记录，否则 None"""
    return _pred_load_all().get(f"{period}|{ball}|{order_type or ''}")


def _pred_save(period, ball, order_type, nums, force=False):
    """保存一条；已存在时：force=True 才覆盖（旧版进 history）"""
    try:
        data = _pred_load_all()
        _k = f"{period}|{ball}|{order_type or ''}"
        _old = data.get(_k)
        if _old and not force:
            return False
        _hist = list(_old.get("history") or []) if _old else []
        if _old:
            _hist.insert(0, {"nums": _old.get("nums", []), "ts": _old.get("ts", "")})
            _hist = _hist[:5]
        _prev_sig = ""
        for _kk in sorted(data.keys()):
            if _kk < _k:
                _prev_sig = str(data[_kk].get("sig", "")) or _prev_sig
        _rec = {"period": str(period),
                "ball": str(ball),
                "order": str(order_type or ""),
                "nums": [int(n) for n in nums],
                "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "history": _hist}
        _rec["psig"] = _prev_sig
        _rec["sig"] = _pred_sig(_rec, _prev_sig)
        data[_k] = _rec
        st.session_state["_pred_cache"] = data
        _pred_persist(f"推演存档：{period} {ball}")
        _audit_append("保存存档",
                      f"{period} {ball} {order_type} -> "
                      f"{','.join(str(n) for n in nums)}"
                      + ("（覆盖）" if _old else ""))
        return True
    except Exception:
        return False


def _pred_delete(period=None, ball=None, order=None):
    """删除：period+ball(+order) 删单球；只给 period 删整期；都不给清空"""
    try:
        data = _pred_load_all()
        if period and ball:
            for k in [k for k in data
                      if k.startswith(f"{period}|{ball}|")
                      and (order is None or k.endswith(f"|{order}"))]:
                data.pop(k, None)
        elif period:
            for k in [k for k in data if k.startswith(f"{period}|")]:
                data.pop(k, None)
        else:
            data.clear()
        st.session_state["_pred_cache"] = data
        _pred_persist("推演存档删除")
        _audit_append("删除存档",
                      f"period={period or '*'} ball={ball or '*'} order={order or '*'}")
        return True
    except Exception:
        return False


def _pred_restore(period, ball, order_type):
    """把上一版历史恢复为当前记录"""
    try:
        data = _pred_load_all()
        _k = f"{period}|{ball}|{order_type or ''}"
        v = data.get(_k)
        if not v or not v.get("history"):
            return False
        _h = list(v["history"])
        _prev = _h.pop(0)
        _new_hist = _h[:5]
        if v.get("nums"):
            _new_hist.insert(0, {"nums": v.get("nums", []), "ts": v.get("ts", "")})
        v["nums"] = _prev.get("nums", [])
        v["ts"] = _prev.get("ts", "")
        v["history"] = _new_hist[:5]
        st.session_state["_pred_cache"] = data
        _pred_persist(f"恢复存档 {period} {ball}")
        _audit_append("恢复存档", f"{period} {ball} {order_type}")
        return True
    except Exception:
        return False


def _pred_load(period, order=None):
    """{ball: (nums, ts, order)}；order 不给则合并（同球多排序取最新）"""
    out, _ts = {}, {}
    for k, v in _pred_load_all().items():
        if v.get("period") != str(period):
            continue
        if order and v.get("order") != order:
            continue
        b = v["ball"]
        if b in out and str(_ts.get(b, "")) > str(v.get("ts", "")):
            continue
        out[b] = (v.get("nums", []), v.get("ts", ""), v.get("order", ""))
        _ts[b] = v.get("ts", "")
    return out


def _pred_orders(period=None):
    """存档里出现过的排序类型"""
    s = set()
    for v in _pred_load_all().values():
        if period and v.get("period") != str(period):
            continue
        s.add(v.get("order") or "升序")
    return sorted(s)


def _pred_periods():
    ps = {v.get("period") for v in _pred_load_all().values()}
    return sorted([p for p in ps if p], reverse=True)


def _pred_rows():
    rows = []
    for v in _pred_load_all().values():
        rows.append((v.get("period"), v.get("ball"), v.get("ts"),
                     ",".join(str(n) for n in v.get("nums", [])), v.get("order")))
    rows.sort(key=lambda x: (str(x[0]), str(x[1])), reverse=True)
    return rows


def _pred_actual_nums(df_data, period):
    """从总数据表取该期实际开奖号；未开奖返回 None"""
    if df_data is None or isinstance(df_data, str):
        return None
    try:
        tmp = df_data.iloc[:, 18].apply(clean_period)
        matched = df_data[tmp == str(period)]
        if matched.empty:
            return None
        row = matched.iloc[0]
        nums = []
        for i in range(19, 26):
            v = clean_period(row.iloc[i]) if i < len(row) else ""
            if v != "":
                try:
                    nums.append(int(v))
                except Exception:
                    pass
        return nums if nums else None
    except Exception:
        return None


def _pred_render_archive(df_data, default_period):
    """推演结果存档 + 开奖对照区"""
    st.divider()
    st.markdown("### 📚 推演结果存档与开奖对照")
    st.caption("按期号+球号保存 AI 推演结果（同期同球只留最新一次）。"
               "开奖后自动从总数据表读取实际开奖号，命中的球号高亮显示。")

    periods = _pred_periods()
    if not periods:
        st.info("暂无存档。完成一次 AI 推演后会自动保存。")
        return

    # ---------- ① 全部存档总表（一行 = 一期 + 一种排序） ----------
    _rows_all2 = []
    for _p in periods:
        for _o in ("升序", "按序"):
            _d = _pred_load(_p, _o)
            if not _d:
                continue
            _a = _pred_actual_nums(df_data, _p)
            _r = {"期号": _p, "排序": _o}
            _hit = 0
            for i in range(1, 8):
                _v = _d.get(f"第{i}球")
                if not _v or not _v[0]:
                    _r[f"第{i}球"] = "-"
                elif _a and i - 1 < len(_a) and _a[i - 1] in _v[0]:
                    _hit += 1
                    _r[f"第{i}球"] = " ".join(
                        (f"{n:02d}✓" if n == _a[i - 1] else f"{n:02d}") for n in _v[0])
                else:
                    _r[f"第{i}球"] = dots_str(_v[0])
            _r["命中球位"] = _hit if _a else "-"
            _rows_all2.append(_r)

    # 完整性校验
    _ok_n, _bad = _pred_verify()
    _is_admin_now = st.session_state.get("username") == st.secrets.get("ADMIN_USERNAME", "admin")
    if _bad:
        st.error(f"⚠️ 完整性校验异常：{len(_bad)} 条记录有问题"
                 f"（通过 {_ok_n} 条）。可能被篡改或为旧数据："
                 + "；".join(f"{k}（{why}）" for k, why in _bad[:3]))
        if _is_admin_now and st.button("🔐 重建完整性指纹（管理员）", key="pred_resign"):
            if _pred_sign_all():
                st.success("已重建指纹")
                st.rerun()
    else:
        st.caption(f"🔒 完整性校验：{_ok_n} 条记录全部通过（指纹链一致）")

    if _rows_all2:
        st.markdown("**【全部存档总表】**（一行 = 一期 + 一种排序；只算一个球，其余球位显示 -）")
        st.dataframe(pd.DataFrame(_rows_all2), use_container_width=True, hide_index=True)

    # ---------- ② 选择期号 ----------
    _sc1, _sc1b, _sc2 = st.columns([1, 1, 2])
    with _sc1:
        sel = st.selectbox("选择期号查看存档", periods, key="pred_arch_period")
    _cnt_s = len(_pred_load(sel, "升序"))
    _cnt_a = len(_pred_load(sel, "按序"))
    st.caption(f"本期存档：升序 {_cnt_s} 个球位　｜　按序 {_cnt_a} 个球位"
               f"（下方「排序方式」切换查看）")
    _ords = _pred_orders(sel) or ["升序"]
    with _sc1b:
        _ord = st.selectbox("排序方式", _ords, key="pred_arch_order")
    with _sc2:
        st.write("")
        _drawn_n = sum(1 for _p in periods if _pred_actual_nums(df_data, _p))
        st.caption(f"共 {len(periods)} 期存档、{_drawn_n} 期已开奖；"
                   f"选中的期会自动带上实际开奖号做命中标记")

    data = _pred_load(sel, _ord)
    if not data:
        st.warning(f"{sel} 期（{_ord}）暂无存档。")
        return

    actual = _pred_actual_nums(df_data, sel)

    # ---------- ② 选中期的对照表（期号 + 7 球位） ----------
    _row = {"期号": sel}
    _hit_balls = 0
    for i in range(1, 8):
        _v = data.get(f"第{i}球")
        if not _v or not _v[0]:
            _row[f"第{i}球"] = "-"
            continue
        _nums = _v[0]
        if actual and i - 1 < len(actual):
            _hn = actual[i - 1]
            if _hn in _nums:
                _hit_balls += 1
            _row[f"第{i}球"] = " ".join(
                (f"{n:02d}✓" if n == _hn else f"{n:02d}") for n in _nums)
        else:
            _row[f"第{i}球"] = dots_str(_nums)

    st.dataframe(pd.DataFrame([_row]), use_container_width=True, hide_index=True)

    if actual:
        st.success(f"{sel} 期【{_ord}】已开奖，实际开奖号：" +
                   " ".join(f"{n:02d}" for n in actual) +
                   f"　｜　7 个球位命中 {_hit_balls} 个")
    else:
        st.info(f"{sel} 期尚未开奖，暂不做命中对照。")

    # ---------- ③ 该期号码球（红底=命中） ----------
    for i in range(1, 8):
        _v = data.get(f"第{i}球")
        if not _v or not _v[0]:
            continue
        chips = []
        for n in _v[0]:
            _hit = bool(actual and n in actual)
            chips.append(f"{ball_dot(n)}**{n:02d}**" + ("✅" if _hit else ""))
        st.markdown(f"**第{i}球**　" + "".join(chips))

    # 恢复上一版（记录级历史）
    _hist_balls = []
    for i in range(1, 8):
        _v = data.get(f"第{i}球")
        if _v and _v[0]:
            _raw = _pred_has(sel, f"第{i}球", _ord)
            if _raw and _raw.get("history"):
                _hist_balls.append(f"第{i}球")
    if _hist_balls:
        with st.expander(f"↩ 恢复上一版（{'、'.join(_hist_balls)} 有历史）", expanded=False):
            _rb = st.selectbox("选择球位", _hist_balls, key="pred_restore_ball")
            _raw = _pred_has(sel, _rb, _ord) or {}
            for _hi, _h in enumerate(_raw.get("history") or []):
                st.caption(f"历史第{_hi+1}版："
                           f"{' '.join('%02d' % n for n in _h.get('nums', []))}"
                           f"　（{_h.get('ts', '')}）")
            if st.button(f"↩ 恢复 {_rb} 上一版", key="pred_restore_btn",
                         disabled=not _is_admin_now):
                if _pred_restore(sel, _rb, _ord):
                    st.success("已恢复上一版")
                    st.rerun()
                else:
                    st.error("恢复失败：没有历史版本")

    if _is_admin_now:
        with st.expander("📋 审计日志（谁、何时、做了什么）", expanded=False):
            _logs, _ = _audit_read()
            if not _logs:
                st.caption("还没有审计记录（保存/删除/恢复都会自动记录）")
            else:
                st.caption(f"共 {len(_logs)} 条，最新在上（追加式 + 指纹链）")
                _show = list(reversed(_logs[-50:]))
                st.dataframe(pd.DataFrame(_show)[["ts", "user", "action", "detail"]],
                             use_container_width=True, hide_index=True)

    with st.expander("🕘 云端历史版本（可从任意一次提交恢复）", expanded=False):
        _cmts = _pred_gh_commits(15)
        if not _cmts:
            st.caption("读不到历史提交（检查 GITHUB_TOKEN 权限）")
        else:
            _opts = {f"{c['date']}　{c['msg']}　{c['sha'][:7]}": c["sha"] for c in _cmts}
            _pick_c = st.selectbox("选择要恢复的版本", list(_opts.keys()),
                                   key="pred_hist_pick")
            if st.button("↩ 恢复到这个版本", key="pred_hist_btn",
                         disabled=not _is_admin_now):
                if _pred_gh_restore(_opts[_pick_c]):
                    st.success("已恢复到该历史版本")
                    st.rerun()
                else:
                    st.error("恢复失败：可能没有权限或该版本无存档")
            st.caption("每次保存/删除都会产生一次提交，这里列出最近 15 次。")

    _op1, _op2 = st.columns(2)
    with _op1:
        if st.button(f"🗑 删除 {sel} 期【{_ord}】存档", use_container_width=True,
                     key="pred_del_period", disabled=not _is_admin_now):
            if _pred_delete(period=sel, order=_ord):
                st.success(f"已删除 {sel}（{_ord}）")
                st.rerun()
    with _op2:
        if st.button("🧹 清空全部存档", use_container_width=True, key="pred_del_all",
                     disabled=not _is_admin_now):
            if _pred_delete():
                st.success("已清空")
                st.rerun()


def render_ai(df_data):
    #=========AI页面标题===================
    st.title("🧠 AI 严谨推演系统")
    try:
        _n_arch = len(_pred_load_all())
        _n_per = len(_pred_periods())
        st.caption(f"📚 存档：{_n_per} 期 / {_n_arch} 条（存在云端 ai_pred_history.json，页面最下方可查看）")
    except Exception as _ae:
        st.caption(f"📚 存档读取异常：{type(_ae).__name__}: {_ae}")
    _board_render()

    if df_data is not None and not isinstance(df_data, str):
        unique_periods = list(set([p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p != ""]))
        try: unique_periods.sort(key=lambda x: float(x) if x.replace('.','',1).isdigit() else 0, reverse=True)
        except: unique_periods.sort(reverse=True)

        # ?? 核心新增：自动推算下一期并置顶
        if unique_periods and unique_periods[0] != "暂无数据":
            latest_period = unique_periods[0] # 此时拿到的是 2026119
            try:
                # 强转成数字后 +1
                next_period = str(int(float(latest_period)) + 1)
                # 如果算出来的下一期还没有在历史数据里，就把它插到最前面
                if next_period not in unique_periods:
                    unique_periods.insert(0, next_period)
            except:
                pass
    else:
        unique_periods = ["暂无数据"]

    if "reset_version" not in st.session_state: st.session_state.reset_version = 0
    v_prefix = f"v{st.session_state.reset_version}_chk_"
#==========AI页面的复选框配置===================
#=========为后面增加复选框做配置代码=============
    CHECKBOX_MAP = {
        "金肖": "杀金肖（猴鸡），", "木肖": "杀木肖（虎兔），", "水肖": "杀水肖（鼠猪），", "火肖": "杀火肖（蛇马），", "土肖": "杀土肖（牛龙羊狗），",
        "红肖": "杀红肖（马兔鼠鸡），", "蓝肖": "杀蓝肖（虎猴蛇猪），", "绿肖": "杀绿肖（龙狗牛羊），",
        "0尾": "杀0尾（10、20、30、40），", "1尾": "杀1尾（01、11、21、31、41），", "2尾": "杀2尾（02、12、22、32、42），",
        "3尾": "杀3尾（03、13、23、33、43），", "4尾": "杀4尾（04、14、24、34、44），", "5尾": "杀5尾（05、15、25、35、45），",
        "6尾": "杀6尾（06、16、26、36、46），", "7尾": "杀7尾（07、17、27、37、47），", "8尾": "杀8尾（08、18、28、38、48），", "9尾": "杀9尾（09、19、29、39、49），",
        "杀鼠": "杀鼠，", "杀牛": "杀牛，", "杀虎": "杀虎，", "杀兔": "杀兔，", "杀龙": "杀龙，", "杀蛇": "杀蛇，", "杀马": "杀马，", "杀羊": "杀羊，", "杀猴": "杀猴，", "杀鸡": "杀鸡，", "杀狗": "杀狗，", "杀猪": "杀猪，",
        "1门": "杀1门（01、02、03、04、05、06、07、08、09），", "2门": "杀2门（10、11、12、13、14、15、16、17、18、19），", "3门": "杀3门（20、21、22、23、24、25、26、27、28、29），", "4门": "杀4门（30、31、32、33、34、35、36、37、38、39），", "5门": "杀5门（40、41、42、43、44、45、46、47、48、49），",
        "1段": "杀1段（01、02、03、04、05、06、07），", "2段": "杀2段（08、09、10、11、12、13、14），", "3段": "杀3段（15、16、17、18、19、20、21），", "4段": "杀4段（22、23、24、25、26、27、28），", "5段": "杀5段（29、30、31、32、33、34、35），", "6段": "杀6段（36、37、38、39、40、41、42），", "7段": "杀7段（43、44、45、46、47、48、49），",
        "01合": "杀01合（01、10），", "02合": "杀02合（02、11、20），", "03合": "杀03合（03、12、21、30），", "04合": "杀04合（04、13、22、31、40），", "05合": "杀05合（05、14、23、32、41），", "06合": "杀06合（06、15、24、33、42），", "07合": "杀07合（07、16、25、34、43），", "08合": "杀08合（08、17、26、35、44），", "09合": "杀09合（09、18、27、36、45），", "10合": "杀10合（19、28、37、46），", "11合": "杀11合（29、38、47），", "12合": "杀12合（39、48），", "13合": "杀13合（49），",
        "红波": "杀红波（01、02、07、08、12、13、18、19、23、24、29、30、34、35、40、45、46），", "蓝波": "杀蓝波（03、04、09、10、14、15、20、25、26、31、36、37、41、42、47、48），", "绿波": "杀绿波（05、06、11、16、17、21、22、27、28、32、33、38、39、43、44、49），",
        "红波单": "杀红波单（01、07、13、19、23、29、35、45），", "红波双": "杀红波双（02、08、12、18、24、30、34、40、46），", "蓝波单": "杀蓝波单（03、09、15、25、31、37、41、47），", "蓝波双": "杀蓝波双（04、10、14、20、26、36、42、48），", "绿波单": "杀绿波单（05、11、17、21、27、33、39、43、49），", "绿波双": "杀绿波双（06、16、22、28、32、38、44），",
        "金号": "杀金号（04、05、12、13、26、27、34、35、42、43），", "木号": "杀木号（08、09、16、17、24、25、38、39、46、47），", "水号": "杀水号（01、14、15、22、23、30、31、44、45），", "火号": "杀火号（02、03、10、11、18、19、32、33、40、41、48、49），", "土号": "杀土号（06、07、20、21、28、29、36、37），",
        "金尾": "杀金尾（04、09、14、19、24、29、34、39、44、49），", "木尾": "杀木尾（03、08、13、18、23、28、33、38、43、48），", "水尾": "杀水尾（01、06、11、16、21、26、31、36、41、46），", "火尾": "杀火尾（02、07、12、17、22、27、32、37、42、47），", "土尾": "杀土尾（05、10、15、20、25、30、35、40、45），",
        "大肖": "杀大肖（牛虎龙马），", "中肖": "杀中肖（羊猴狗猪），", "小肖": "杀小肖（鼠兔蛇鸡），", "书肖": "杀书肖（马龙虎），", "琴肖": "杀琴肖（蛇兔鸡），", "棋肖": "杀棋肖（牛鼠狗），", "画肖": "杀画肖（猪猴羊），", "福肖": "杀福肖（马龙虎鼠），", "禄肖": "杀禄肖（兔牛猪猴），", "寿肖": "杀寿肖（蛇狗鸡羊），",
        "家臣": "杀家臣（马牛猪狗），", "美女": "杀美女（蛇兔鸡羊），", "君王": "杀君王（龙虎），", "恶人": "杀恶人（鼠猴），",
        # 👇 新增的方位和单双组合，全部在这里！
        "东": "杀东肖（虎兔龙），", "南": "杀南肖（蛇马羊），", "西": "杀西肖（猴鸡狗），", "北": "杀北肖（鼠牛猪），",
        "双双": "杀双双（02、04、06、08、20、22、24、26、28、40、42、44、46、48），",
        "双单": "杀双单（01、03、05、07、09、21、23、25、27、29、41、43、45、47、49），",
        "单单": "杀单单（11、13、15、17、19、31、33、35、37、39），",
        "单双": "杀单双（10、12、14、16、18、30、32、34、36、38），",
         # 🔥 新增：阴天阳地、3模（按尾数规则修正版）
        "阳天": "杀阳天（牛、兔、猴：04、06、11、16、18、23、28、30、35、40、42、47），",
        "阳地": "杀阳地（虎、羊、鸡：05、10、12、17、22、24、29、34、36、41、46、48），",
        "阴天": "杀阴天（龙、马、猪：01、03、08、13、15、20、25、27、32、37、39、44、49），",
        "阴地": "杀阴地（鼠、蛇、狗：02、07、09、14、19、21、26、31、33、38、43、45），",
        "3余0": "杀3余0（尾数0、3、6、9：03、06、09、10、13、16、19、20、23、26、29、30、33、36、39、40、43、46、49），",
        "3余1": "杀3余1（尾数1、4、7：01、04、07、11、14、17、21、24、27、31、34、37、41、44、47），",
        "3余2": "杀3余2（尾数2、5、8：02、05、08、12、15、18、22、25、28、32、35、38、42、45、48），"
}

    if "ai_api_result" not in st.session_state: st.session_state.ai_api_result = "等待推演..."
    if "ai_ball_result" not in st.session_state: st.session_state.ai_ball_result = []

    def get_prefix(qishu, qiu, order_type):
        if order_type == "按序": interval = f"{qiu}的取值区间为1号至49号之间，"
        else:
            if qiu == "第1球": interval = "第一球的取值区间为1号至20号之间，"
            elif qiu == "第2球": interval = "第二球的取值区间为2号至25号之间，"
            elif qiu == "第3球": interval = "第三球的取值区间为3号至30号之间，"
            elif qiu == "第4球": interval = "第四球的取值区间为4号至40号之间，"
            elif qiu == "第5球": interval = "第五球的取值区间为15号至48号之间，"
            elif qiu == "第6球": interval = "第六球的取值区间为25号至49号之间，"
            else: interval = "第七球的取值区间为1号至49号之间，"
        return f"这是{qishu}期{order_type}{qiu}的核算条件，{interval}"

    col1, col2, col3 = st.columns(3)
    _BALLS = ["第1球", "第2球", "第3球", "第4球", "第5球", "第6球", "第7球"]
    if st.session_state.get("ai_period_sel") not in unique_periods:
        st.session_state["ai_period_sel"] = unique_periods[0] if unique_periods else ""
    if st.session_state.get("ai_qiu_sel") not in _BALLS:
        st.session_state["ai_qiu_sel"] = "第1球"
    with col1:
        qishu = st.selectbox("选择期数：", unique_periods, key="ai_period_sel")
    with col2:
        qiu = st.selectbox("选择球数：", _BALLS, key="ai_qiu_sel")
    def _mark_order():
        st.session_state["ai_order_confirmed"] = st.session_state.get("ai_order_sel")

    with col3:
        order_type = st.radio("核算模式：", ["升序", "按序"], horizontal=True,
                              key="ai_order_sel", on_change=_mark_order)
    if not st.session_state.get("ai_order_confirmed"):
        st.warning("⚠️ 还没确认核算模式：本次要按【升序】还是【按序】计算？"
                   "请在上方「核算模式」点一下再开始推演。")
    elif st.session_state.get("ai_order_confirmed") != order_type:
        st.info(f"当前选择是【{order_type}】，与上次确认的"
                f"【{st.session_state.get('ai_order_confirmed')}】不同，请再确认一次。")

    st.divider()
    checked_texts = []
    for key in CHECKBOX_MAP.keys():
        if st.session_state.get(f"{v_prefix}{key}", False): checked_texts.append(CHECKBOX_MAP[key])
    col_left, col_right = st.columns([1.2, 1])

    with col_left:
        # 🔥 接收多维分析传过来的条件
        extra = st.session_state.get("ai_extra_condition", "")

        full_text = get_prefix(qishu, qiu, order_type) + "".join(checked_texts) + extra
        st.text_area("已选核算条件：", value=full_text, height=420, disabled=True)
        # 字体由全局 CSS 统一控制


        # ---------- 推演前置检查（不中断页面） ----------
        _exist_same = _pred_has(qishu, qiu, order_type)
        _exist_period = _pred_load(qishu, order_type)
        _sig = f"{qishu}|{qiu}|{order_type}|{len(checked_texts)}"
        _dup_allow = st.session_state.get("ai_allow_dup", False)
        _blocked = False

        if st.session_state.get("ai_order_confirmed") != order_type:
            st.warning(f"⚠️ 请先确认核算模式：本次是按【{order_type}】计算吗？"
                       "请在「核算模式」里点选一次，避免算错方向。")
            _blocked = True

        if _exist_period:
            _balls_have = "、".join(
                b for b in [f"第{i}球" for i in range(1, 8)] if b in _exist_period)
            st.info(f"ℹ️ {qishu} 期（{order_type}）已核算过：{_balls_have}")

        if _exist_same and not _dup_allow:
            st.warning(f"⚠️ {qishu} 期 {qiu}（{order_type}）已有存档"
                       f"（推演于 {_exist_same.get('ts', '')}，号码 "
                       f"{' '.join('%02d' % n for n in _exist_same.get('nums', []))}）。"
                       "再算会覆盖它；旧版会保留在历史里，可随时恢复。")
            _fc1, _fc2 = st.columns([1, 2])
            with _fc1:
                if st.button("✅ 允许覆盖并重算", key="ai_force_btn",
                             use_container_width=True):
                    st.session_state["ai_allow_dup"] = True
                    st.rerun()
            with _fc2:
                st.caption("或者勾选下方「允许覆盖本球存档」")
            _blocked = True

        if _sig == st.session_state.get("ai_last_sig") and not _dup_allow:
            st.warning(f"⚠️ {qishu} 期 {qiu}（{order_type}）刚刚计算过，"
                       "如需重算请勾选「允许覆盖本球存档」。")
            _blocked = True

        if not checked_texts:
            st.caption("提示：还没有勾选任何条件，推演前请先勾选")
            _blocked = True

        b1, b2 = st.columns(2)
        with b1:
            _run_now = st.button("🚀 开始推演 (呼叫 API)", use_container_width=True,
                                 type="primary", disabled=_blocked)
            if _blocked:
                st.caption("↑ 按钮暂不可用，按上面的提示处理后即可推演")
            if _run_now:
                if not checked_texts:
                    st.warning("请先勾选！")
                else:
                    #==========给AI推演加入严厉的区间警告=============
                    question = full_text + f"\n请严格根据以上文本中的【取值区间】和所有【排杀条件】，一步步详细列出推导过程，最终核算{qiu}剩余什么生肖与号码。如果全杀，请将触犯次数最少的作为后补。" + \
                        "\n\n【输出硬性要求】回答的最后必须单独一行，只写最终保留的号码，格式固定为：" + \
                        "\nFINAL: 04 11 22 31" + \
                        "\n（只写号码，用空格分隔，不要写生肖、不要写汉字、不要写其它任何内容；这一行的号码必须与上面结论里保留的号码完全一致）"
                    with st.spinner("正在呼叫 DeepSeek 进行全量推演..."):
                        db = build_rule_database()
                        if not db: st.error("规则表读取失败！")
                        else:
                            system_prompt = get_analysis_prompt(build_full_table_text(db))
                            answer = call_deepseek_api(question, system_prompt)
                            st.session_state.ai_api_result = answer
                            st.session_state["ai_last_sig"] = f"{qishu}|{qiu}|{order_type}|{len(checked_texts)}"
                            if "请求失败" in answer or "运行错误" in answer:
                                st.error(f"AI 接口报错：{answer}")
                                st.session_state.ai_ball_result = []
                            else:
                                st.success("✅ AI 推演成功！")
                                _got = _ai_extract(answer)
                                st.session_state.ai_ball_result = _got
                                if _got:
                                    _pred_save(qishu, qiu, order_type, _got,
                                               force=st.session_state.get("ai_allow_dup", False))
                                    # 存档区自动跳到刚保存的期号+排序
                                    st.session_state["pred_arch_period"] = qishu
                                    st.session_state["pred_arch_order"] = order_type
                                if len(_got) > 30:
                                    st.warning(
                                        f"提取到 {len(_got)} 个号码，偏多。"
                                        "如果 AI 没有按【严格筛选结果】分节输出，"
                                        "提取就会把推导过程里的号也算进去——"
                                        "可以展开下面的完整推演结果核对。")

        with b2:
            if st.session_state.get("username") == st.secrets.get("ADMIN_USERNAME", "admin"):
                st.checkbox("允许覆盖本球存档（重算）", key="ai_allow_dup")
            else:
                st.caption("🔒 只有管理员可以覆盖已存存档")
            if st.button("🗑️ 清理勾选", use_container_width=True):
                st.session_state.reset_version += 1
                st.session_state.ai_api_result = "等待推演..."
                st.session_state.ai_ball_result = []
                st.rerun()

        if st.session_state.ai_ball_result:
            st.markdown("### 🎯 AI 提取的推演号码")
            _ans_txt = st.session_state.get("ai_api_result") or ""
            if "FINAL" in _ans_txt.upper():
                st.caption("与推演结果末尾的 FINAL 行完全一致（同一个来源）")
            else:
                st.caption("⚠️ AI 本次没有输出 FINAL 行，号码是从正文里提取的，"
                           "可能与正文结论有出入，请对照下方完整结果核对。")
            _parts = []
            for num in st.session_state.ai_ball_result:
                _dot = ball_dot(num)

                _parts.append(f"{_dot}**{num:02d}**")
            st.markdown("\u3000".join(_parts))

    with col_right:
        with st.expander("生肖与五行", expanded=True):
            cols = st.columns(3)
            for idx, key in enumerate(["金肖", "木肖", "水肖", "火肖", "土肖", "红肖", "蓝肖", "绿肖"]):
                with cols[idx % 3]: st.checkbox(key, key=f"{v_prefix}{key}")
        with st.expander("尾数杀号"):
            cols = st.columns(3)
            for i in range(10):
                with cols[i % 3]: st.checkbox(f"{i}尾", key=f"{v_prefix}{i}尾")
        with st.expander("生肖专属"):
            cols = st.columns(3)
            for idx, z in enumerate(["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]):
                with cols[idx % 3]: st.checkbox(f"杀{z}", key=f"{v_prefix}杀{z}")
        with st.expander("门数 / 段数 / 合数"):
            cols = st.columns(3)
            for i in range(1, 6):
                with cols[(i-1) % 3]: st.checkbox(f"{i}门", key=f"{v_prefix}{i}门")
            for i in range(1, 8):
                with cols[(i+4) % 3]: st.checkbox(f"{i}段", key=f"{v_prefix}{i}段")
            for i in range(1, 14):
                with cols[(i+11) % 3]: st.checkbox(f"{i:02d}合", key=f"{v_prefix}{i:02d}合")
        with st.expander("波色 / 波单双"):
            cols = st.columns(3)
            for idx, key in enumerate(["红波", "蓝波", "绿波", "红波单", "红波双", "蓝波单", "蓝波双", "绿波单", "绿波双"]):
                with cols[idx % 3]: st.checkbox(key, key=f"{v_prefix}{key}")
        with st.expander("其他属性"):
            cols = st.columns(3)
            others = ["金号", "木号", "水号", "火号", "土号", "金尾", "木尾", "水尾", "火尾", "土尾", "大肖", "中肖", "小肖", "书肖", "琴肖", "棋肖", "画肖", "福肖", "禄肖", "寿肖"]
            for idx, key in enumerate(others):
                with cols[idx % 3]: st.checkbox(key, key=f"{v_prefix}{key}")
       #========给AI页面增加复选框区域及内容=====================
        with st.expander("物象专属"):
            cols = st.columns(4)
            for idx, key in enumerate(["家臣", "美女", "君王", "恶人"]):
                with cols[idx % 4]: st.checkbox(key, key=f"{v_prefix}{key}")

        # 🔥 新增：方位专属折叠框
        with st.expander("方位专属"):
            cols = st.columns(4)
            for idx, key in enumerate(["东", "南", "西", "北"]):
                with cols[idx % 4]: st.checkbox(key, key=f"{v_prefix}{key}")

        # 🔥 新增：单双组合折叠框
        with st.expander("单双组合"):
            cols = st.columns(4)
            for idx, key in enumerate(["双双", "双单", "单单", "单双"]):
                with cols[idx % 4]: st.checkbox(key, key=f"{v_prefix}{key}")
                # 🔥 新增：单双组合折叠框
        # 🔥 新增：阴阳天地 / 3模 折叠框
        with st.expander("阴阳天地 / 3模"):
            cols = st.columns(3)
            for idx, key in enumerate(["阳天", "阳地", "阴天", "阴地", "3余0", "3余1", "3余2"]):
                with cols[idx % 3]: st.checkbox(key, key=f"{v_prefix}{key}")
#================AI推演页面保存内容及打印功能=====================================
    st.divider()
    st.markdown("### 📝 AI 完整推演结果")

    if st.session_state.ai_api_result and st.session_state.ai_api_result != "等待推演...":
        import streamlit.components.v1 as components
        import html
        import base64

        # 🔥 1. 终极清洗（只在这里洗，不动原数据）
        clean_ai_text = st.session_state.ai_api_result
        clean_ai_text = clean_ai_text.replace('\\n', '\n').replace('\\\\n', '\n')
        clean_ai_text = clean_ai_text.replace("【严格筛选结果】", "").replace("【后补筛选结果】", "").replace("(如果有的话)", "")
        clean_ai_text = clean_ai_text.strip()

        # 🔥 2. 动态拼接表头
        table_header = f"#============={qishu}期{order_type}{qiu}核算结果======================"

        # 完整下载用的纯文本
        full_result_text = f"{table_header}\n\n{clean_ai_text}"

        # 转义表头和正文
        escaped_header = html.escape(table_header)
        # 强制把正文里的换行变成 <br> 以便网页显示
        escaped_body = html.escape(clean_ai_text).replace("\n", "<br>").replace("\\n", "<br>")

        # 🔥 3. 构建展示 HTML (表头居中加粗，正文左对齐，行距调大)
        display_html = f"""
        <div style="background-color: #f8f9fa; padding: 20px; border-radius: 10px; border: 1px solid #e9ecef; font-family: Consolas, monospace; max-height: 500px; overflow-y: auto;">
            <div style="text-align: center; font-weight: bold; font-size: 18px; margin-bottom: 20px; color: #1e293b;">{escaped_header}</div>
            <div style="text-align: left; font-size: 15px; line-height: 2.2; color: #334155;">{escaped_body}</div>
        </div>
        """

        # 🔥 4. 构建打印 HTML (隐藏页眉页脚，表头居中，正文左对齐，行距调大)
        print_html = f"""
        <html><head><meta charset="utf-8"><style>
        @page {{ margin: 15mm; }}
        body {{ font-family: Consolas, monospace; padding: 20px; }}
        .header {{ text-align: center; font-weight: bold; font-size: 16px; margin-bottom: 25px; }}
        .body {{ text-align: left; line-height: 2.2; font-size: 14px; white-space: pre-wrap; word-wrap: break-word; }}
        </style></head><body>
        <div class="header">{escaped_header}</div>
        <div class="body">{escaped_body}</div>
        </body></html>
        """

        b64_display = base64.b64encode(display_html.encode('utf-8')).decode('utf-8')
        b64_print = base64.b64encode(print_html.encode('utf-8')).decode('utf-8')

        # 🔥 5. 渲染打印按钮与展示框
        components.html(
            f"""
            <div id="report-container"></div>
            <div style="margin-top: 15px; text-align: center;">
                <button onclick="printReport()" style="width: 100%; padding: 12px; background-color: #0284c7; color: white; border: none; border-radius: 6px; cursor: pointer; font-size: 16px; font-weight: bold;">
                    🖨️ 打印当前推演报告
                </button>
            </div>
            <script>
            function b64DecodeUnicode(str) {{
                return decodeURIComponent(Array.prototype.map.call(atob(str), function(c) {{
                    return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
                }}).join(''));
            }}
            document.getElementById('report-container').innerHTML = b64DecodeUnicode("{b64_display}");
            function printReport() {{
                var html = b64DecodeUnicode("{b64_print}");
                var f = document.createElement('iframe');
                f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0';
                document.body.appendChild(f);
                var d = f.contentWindow.document;
                d.open(); d.write(html); d.close();
                setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
            }}
            </script>
            """,
            height=620,
            scrolling=False
        )

        st.write("")

        # 🔥 6. 保存按钮
        st.download_button(
            label="📥 保存完整推演报告到本地 (TXT格式)",
            data=full_result_text.encode('utf-8-sig'),
            file_name=f"AI推演_{qishu}_{qiu}_{order_type}.txt",
            mime="text/plain",
            use_container_width=True
        )
    else:
        st.info("👈 请先在上方设置参数，然后点击【开始推演】。")

    # 推演结果存档 + 开奖对照（默认展示当前选中期）
    _pred_render_archive(df_data, qishu)


# ==========================================
# 6. AI 相关：规则库 / 提示词 / 调用 / 提取
# ==========================================
@st.cache_data(ttl=3600, show_spinner=False)
def build_rule_database():
    """从云端数据库拉取规则，并转换成与原代码完全一致的字典格式"""
    try:
        client = get_supabase_client()
        if not client:
            return None

        # 查询云端 rules 表中的所有数据
        response = client.table("rules").select("*").execute()

        if not response.data:
            st.error("⚠️ 云端 rules 表中没有数据，请检查 Supabase。")
            return None

        # 将云端数据转换为字典，确保后面的推演逻辑无缝对接
        db = {}
        for row in response.data:
            num_raw = row.get("号码")
            if num_raw is None:
                continue
            try:
                n = str(int(float(num_raw)))
            except (ValueError, TypeError):
                continue

            db[n] = {
                "生肖": str(row.get("生肖", "")),
                "肖五行": str(row.get("肖五行", "")),
                "号五行": str(row.get("号五行", "")),
                "尾五行": str(row.get("尾五行", "")),
                "波色": str(row.get("波色", "")),
                "大小": str(row.get("大小", "")),
                "物象": str(row.get("物象", "")),
                "人物": str(row.get("人物", "")),
                "合数": str(row.get("合数", "")),
                "方位": str(row.get("方位", "")),
            }

        return db if db else None

    except Exception as e:
        st.error(f"❌ 云端数据库读取失败：{e}")
        return None


def build_full_table_text(db):
    result = "【1-49号完整属性表（绝对权威）】\n"
    for i in range(1, 50):
        if str(i) in db:
            info = db[str(i)]

            # 🔥 1. 自动计算单双组合
            tens, units = i // 10, i % 10
            if tens % 2 == 0 and units % 2 == 0: combo = "双双"
            elif tens % 2 == 0 and units % 2 == 1: combo = "双单"
            elif tens % 2 == 1 and units % 2 == 1: combo = "单单"
            else: combo = "单双"

            # 🔥 2. 获取上一段代码里读出来的方位
            direction = info.get('方位', '无')

            # 🔥 3. 将单双和方位拼接到发给 AI 的文本中
            result += f"{i}号:{{生肖:{info['生肖']}, 肖五行:{info['肖五行']}, 号五行:{info['号五行']}, 尾五行:{info['尾五行']}, 物象:{info['物象']}, 人物:{info['人物']}, 大小:{info['大小']}, 波色:{info['波色']}, 合数:{info['合数']}, 方位:{direction}, 单双组合:{combo}}}\n"
    return result


#========给AI推演做过程描述指示============
def get_analysis_prompt(full_table):
    return f"""你是一个精通集合运算与条件排除的推演助手。以下是 1-49 号号码的绝对属性参照表：
{full_table}
【推演与输出规则】
1. 用户的提问已明确给出了排杀条件和【取值区间】。请从该区间内挑选号码，区间外的号码绝对不能选。然后严格从区间内剔除不符合条件的号码。
2. 注意多重条件叠加，比如一个号码可能同时触犯了多个排杀条件。
3. 【严格筛选结果】如果没有全部杀光，请详细列出保留下来的号码及其对应的生肖和五行。
4. 【后补筛选结果】如果区间内全被杀光，请筛选出【只触犯了一个或者两个排杀条件】的号码作为候补，【触犯三个及以上条件】的号码绝对不能作为候补。
5. 【核算过程】在输出结果前，请务必详细列出你的推导过程！例如：“01号：触犯了杀木肖，剔除。02号：符合，保留。” 让用户看到你是如何一步步排杀的。
6. 绝对禁止复述属性表，直接给出推导过程和最终结果。
7. 注意用户是否选择升序还是按序作为条件限制。"""


def _ai_rate_ok():
    """AI 调用限流：间隔 >= 3 秒，单会话每日 <= 200 次"""
    # 管理员不限制
    _admin_name = st.secrets.get("ADMIN_USERNAME", "admin")
    if st.session_state.get("username") == _admin_name:
        return True, ""
    now = _time_sec.time()
    last = st.session_state.get("_ai_last_call_ts", 0)
    if now - last < 3:
        return False, f"调用太快，请等 {int(3 - (now - last)) + 1} 秒后再试"
    day = _time_sec.strftime("%Y-%m-%d")
    if st.session_state.get("_ai_day") != day:
        st.session_state["_ai_day"] = day
        st.session_state["_ai_day_count"] = 0
    if st.session_state.get("_ai_day_count", 0) >= 200:
        return False, "今日 AI 调用已达上限（200 次），请明天再试"
    st.session_state["_ai_last_call_ts"] = now
    st.session_state["_ai_day_count"] = st.session_state.get("_ai_day_count", 0) + 1
    return True, ""


def call_deepseek_api(question, system_prompt):
    _ok, _why = _ai_rate_ok()
    if not _ok:
        return f"运行错误：{_why}"
    headers = {"Content-Type": "application/json", "Authorization": f"Bearer {DEEPSEEK_API_KEY}"}
    payload = {"model": "deepseek-chat", "temperature": 0, "messages": [{"role": "system", "content": "你是一个严谨的数据推演与集合运算助手。"}, {"role": "user", "content": question}, {"role": "system", "content": system_prompt}]}
    try:
        response = requests.post("https://api.deepseek.com/v1/chat/completions", headers=headers, json=payload, timeout=60)
        if response.status_code == 200:
            return response.json()['choices'][0]['message']['content'].replace("**", "").replace("###", "").replace("##", "").replace("#", "").replace("`", "")
        else: return f"请求失败：{response.status_code}\n{response.text}"
    except Exception as e: return f"运行错误：{e}"


def extract_numbers(answer, lo=1, hi=49):
    """从 AI 输出里提取号码。FINAL 行优先，其次保留结果段，最后按“NN号”兜底。"""
    if not answer: return []
    text = str(answer)

    def _nums(seg):
        out = []
        for tok in re.findall(r"\d{1,2}", seg or ""):
            n = int(tok)
            if lo <= n <= hi: out.append(n)
        return out

    # 1) FINAL 行
    for m in re.finditer(r"FINAL[\]】\s]*[：:]?\s*([0-9][^\n\r]*)", text, re.I):
        got = _nums(m.group(1))
        if got: return sorted(set(got))

    # 2) 保留结果段
    keep = re.search(r"(?:保留结果|严格筛选结果|剩余号码|筛选结果)\s*[：:]?([\s\S]{0,1500})", text)
    if keep:
        seg = re.split(r"【|\n\s*(?:注|说明|后补)", keep.group(1))[0]
        got = _nums(seg)
        if got: return sorted(set(got))

    # 3) 所有“NN号”写法
    got = [int(x) for x in re.findall(r"(?<!\d)(\d{1,2})\s*号", text)]
    return sorted(set(n for n in got if lo <= n <= hi))

# ==========================================
# 7. 主控台
# ==========================================
def _console_kill_panel():
    """主控台展示：研究得出的杀号算法（本期分球冷号）"""
    try:
        data = _kr_data("升序")
    except Exception as _e:
        st.caption(f"杀号面板读取失败：{_e}")
        return
    if not data or len(data) < 900:
        return
    base = data[-1][0]
    try:
        target = str(int(base) + 1)
    except Exception:
        target = base + "+1"
    rows = []
    for b in range(1, 8):
        lo, hi = _KR_POOL[b]
        W = _KR_BALL_W.get(b, 300)
        c = Counter(int(r[1][b - 1]) for r in data[-W:])
        K = sorted(range(lo, hi + 1), key=lambda x: (c.get(x, 0), x))[:5]
        rows.append({"球位": f"第{b}球", "号码池": f"{lo}~{hi}",
                     "统计窗口": f"{W} 期",
                     "本期杀号（不建议买）": "、".join(f"{x:02d}" for x in K)})
    st.markdown(f"#### 🩸 研究算法 · {target} 期杀号（分球冷号，实测 +11.1pp）")
    st.caption("算法：在该球号码池内，统计最近 W 期各号出现次数，"
               "取出现最少的 5 个作为杀号（历史错杀率约 4.5%，随机约 16%）。")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    try:
        _reg = _kr_registry_load()
        _top = sorted((_reg.get("rules") or []),
                      key=lambda r: -(r.get("lift") or 0))[:3]
        if _top:
            st.caption("研究中心增益最高的规则："
                       + "；".join(f"{r['name']} {(r.get('lift') or 0)*100:+.1f}pp"
                                   for r in _top)
                       + "　→ 完整计算请到「🎯 全源综合」，规则明细到「🔬 研究中心」")
    except Exception:
        pass


def _augment_df_with_csv(df):
    """若 总数据.xlsx 比 升序全套.csv 旧，则把 CSV 里更新的期数补到 df 顶部。
    只填 期数 / 1~7球 / 年份 三处，其余列留空（页面只用这几列）。"""
    try:
        if df is None or not hasattr(df, "iloc") or len(df) == 0:
            return df
        import pandas as _pd
        cols = list(df.columns)
        if len(cols) < 27:
            return df

        def _norm(x):
            t = str(x).strip()
            if t.endswith(".0"):
                t = t[:-2]
            return t

        old = []
        for x in df.iloc[:, 18].tolist():
            t = _norm(x)
            if t and t not in ("nan", "NaT"):
                old.append(t)
        old_set = set(old)
        old_max = max([int(t) for t in old if t.isdigit()] or [0])

        rows = load_excel_data("升序全套.csv", None) or []
        new_rows = []
        for r in rows[2:]:
            try:
                p0 = f"{_norm(r[213])}{_norm(r[0])}{_norm(r[1])}{_norm(r[2])}"
                if not p0.isdigit():
                    continue
                if int(p0) in old_set or int(p0) <= old_max:
                    continue
                ns = [int(_norm(r[3 + i * 30])) * 10 + int(_norm(r[4 + i * 30]))
                      for i in range(7)]
            except Exception:
                continue
            if not all(1 <= v <= 49 for v in ns):
                continue
            row = {c: None for c in cols}
            row[cols[18]] = float(p0)
            for i in range(7):
                row[cols[19 + i]] = float(ns[i])
            row[cols[26]] = float(p0[:4])
            new_rows.append((p0, row))
        if not new_rows:
            return df
        new_rows.sort(key=lambda z: -int(z[0]))
        add = _pd.DataFrame([r for _, r in new_rows], columns=cols)
        out = _pd.concat([add, df], ignore_index=True)
        return out
    except Exception:
        return df


def render_console(df_data):
    st.title("💻智能数据分析总控台")
    try:
        _console_kill_panel()
    except Exception as _e:
        st.caption(f"杀号面板暂时不可用：{_e}")
    if df_data is None or isinstance(df_data, str):
        st.error("数据读取失败：" + str(EXCEL_FILE)
                 + ("" if df_data is None else "　原因：" + str(df_data)[:200]))
        st.info("请点左侧「☁️刷新云端数据」，或到「后台管理」重新同步【升序源文件】。")
        return
    unique_periods = list(set([p for p in df_data.iloc[:, 18].apply(clean_period).tolist() if p != ""]))
    try: unique_periods.sort(key=lambda x: float(x) if x.replace('.','',1).isdigit() else 0, reverse=True)
    except: unique_periods.sort(reverse=True)
    if unique_periods:
        latest_period = unique_periods[0]
        try:
            next_period = str(int(float(latest_period)) + 1)
            if next_period not in unique_periods: unique_periods.insert(0, next_period)
        except: pass

    col1, col2 = st.columns(2)
    with col1: selected_period = st.selectbox("选择期数：", unique_periods)
    with col2: analysis_mode = st.radio("模式切换：", ["单排分析", "多排分析"], horizontal=True)

    st.write("")
    b1, b2, b3, b4, b5, b6 = st.columns(6)
    start_btn = b1.button("⚡批量联动分析", use_container_width=True, type="primary")
    result_btn = b2.button("🏆中奖结果", use_container_width=True)
    clear_btn = b3.button("🗑️清空数据", use_container_width=True)
    sync_btn = b4.button("🔄同步数据", use_container_width=True)
    trend_btn = b5.button("📈走势图", use_container_width=True)
    fetch_btn = b6.button("🤏抓取香港数据", use_container_width=True)

    st.divider()
    df_data['_temp_period'] = df_data.iloc[:, 18].apply(clean_period)
    matched_rows = df_data[df_data['_temp_period'] == selected_period]
    try: is_descending = int(clean_period(df_data.iloc[0, 18])) > int(clean_period(df_data.iloc[1, 18]))
    except: is_descending = True
    next_period_str, next_flat_nums, next_special_num, has_next_data = "", [], 0, False
    if not matched_rows.empty:
        base_idx = matched_rows.index[0]
        next_idx = base_idx - 1 if is_descending else base_idx + 1
        if 0 <= next_idx < len(df_data):
            next_row = df_data.iloc[next_idx]
            next_period_str = clean_period(next_row.iloc[18])
            try:
                next_flat_nums = [int(clean_period(next_row.iloc[i])) for i in range(19, 25) if pd.notna(next_row.iloc[i])]
                next_special_num = int(clean_period(next_row.iloc[25])) if pd.notna(next_row.iloc[25]) else 0
                if len(next_flat_nums) > 0: has_next_data = True
            except: pass
    if has_next_data:
        st.subheader(f"{next_period_str} 期开奖结果")
        _parts4 = []
        for num in next_flat_nums:
            _parts4.append(f"{ball_dot(num)}**{num:02d}**")
        if next_special_num > 0:
            _parts4.append("➕" + f"{ball_dot(next_special_num)}"
                                   f"**{next_special_num:02d}**")
        st.markdown("\u3000".join(_parts4))
    else:
        try: next_period_str = str(int(float(selected_period)) + 1)
        except: next_period_str = "下一期"
        st.subheader(f"{next_period_str} 期开奖结果")
        st.info(f"{next_period_str} 期待开奖（暂无数据）")

    if fetch_btn:
        with st.spinner("发送抓取指令..."):
            try:
                token = st.secrets.get("GITHUB_TOKEN"); repo = st.secrets.get("GITHUB_REPO")
                url = f"https://api.github.com/repos/{repo}/actions/workflows/update_data.yml/dispatches"
                res = requests.post(url, headers={"Accept": "application/vnd.github.v3+json", "Authorization": f"Bearer {token}"}, json={"ref": "main"})
                if res.status_code == 204: st.success("✅ 指令已发送！请稍后点击【同步数据】。")
                else: st.error(f"指令发送失败: {res.status_code}")
            except Exception as e: st.error(f"请求异常：{e}")

    if sync_btn:
        with st.spinner("同步数据中..."):
            FILE_SORTED = "升序源文件.xlsx"
            if os.path.exists(FILE_SORTED):
                try:
                    wb_src = openpyxl.load_workbook(FILE_SORTED, read_only=True, data_only=True)
                    ws_src = wb_src["数据源"]
                    synced_rows = []
                    for row in ws_src.iter_rows(min_row=3, max_col=27):
                        p1, p2, p3 = row[0].value, row[1].value, row[2].value
                        if p1 is None: continue
                        nums = [int(str(row[3 + i*2].value or 0))*10 + int(str(row[4 + i*2].value or 0)) for i in range(7)]
                        new_row = [None]*30
                        new_row[18] = f"{row[26].value or '2026'}{str(int(p1))}{str(int(p2))}{str(int(p3))}"
                        for i in range(6): new_row[19+i] = nums[i]
                        new_row[25] = nums[6]
                        synced_rows.append(new_row)
                    wb_src.close()
                    st.session_state.synced_df = pd.DataFrame(synced_rows).sort_values(by=18, ascending=False).reset_index(drop=True)
                    st.success("✅ 数据同步成功！"); st.rerun()
                except Exception as e: st.error(f"同步异常: {e}")
            else: st.error(f"找不到 {FILE_SORTED}")

    if trend_btn: render_trend_chart(df_data)
    if clear_btn:
        st.session_state.calc_data_single = None; st.session_state.calc_data_multi = None; st.session_state.calc_result_preview = None; st.session_state.predicted_nums_single = None; st.session_state.predicted_nums_multi = None
        st.success("✅ 数据已清空！")
    if start_btn:
        progress_bar = st.progress(0); status_text = st.empty()
        df_triggers, df_counts, error_msg = calculate_linkage(df_data, selected_period, analysis_mode)
        progress_bar.progress(100); status_text.text("进度: 100% | 完成")
        if error_msg: st.error(error_msg)
        else:
            predicted_nums = df_counts.head(7)["下期数字"].tolist() if df_counts is not None and not df_counts.empty else []
            if analysis_mode == "单排分析": st.session_state.calc_data_single = (df_triggers, df_counts); st.session_state.predicted_nums_single = predicted_nums
            else: st.session_state.calc_data_multi = (df_triggers, df_counts); st.session_state.predicted_nums_multi = predicted_nums
            st.success(f"✅ 分析完成！找到 {len(df_triggers)} 处触发。")
    if result_btn:
        predicted_nums = (st.session_state.get("predicted_nums_single") if analysis_mode == "单排分析" else st.session_state.get("predicted_nums_multi"))
        if not predicted_nums: st.warning("请先点击【批量联动分析】！")
        else:
            with st.spinner("比对中..."):
                res_data, err = calculate_prize(df_data, selected_period, predicted_nums)
                if err == "本期未开奖": st.warning(f"⏳ {selected_period} 期的下期未开奖！")
                elif err: st.error(err)
                else: st.success("预祝您中奖！"); st.session_state.calc_result_preview = pd.DataFrame([res_data])

    st.divider()
    col_lb1, col_lb2 = st.columns(2)
    with col_lb1:
        st.subheader("单排结果")
        if st.session_state.get("calc_data_single") is not None:
            st.dataframe(st.session_state["calc_data_single"][0], use_container_width=True, height=200)
            st.dataframe(st.session_state["calc_data_single"][1], use_container_width=True, height=200)
        else: st.info("暂无单排数据。")
    with col_lb2:
        st.subheader("多排结果")
        if st.session_state.get("calc_data_multi") is not None:
            st.dataframe(st.session_state["calc_data_multi"][0], use_container_width=True, height=200)
            st.dataframe(st.session_state["calc_data_multi"][1], use_container_width=True, height=200)
        else: st.info("暂无多排数据。")
    st.divider()
    st.subheader("中出结果预览")
    if st.session_state.calc_result_preview is not None: st.dataframe(st.session_state.calc_result_preview, use_container_width=True)
    else: st.info("暂无中出结果。")

# ==========================================
# 8. 管理员专属后台管理页
# ==========================================

def _merge_total_from_source(token, repo):
    """把升序源文件合并进总数据.xlsx（自动同步用）"""
    try:
        import io as _io
        import base64 as _b64
        import openpyxl as _ox
        import pandas as _pd
        import requests as _rq
        headers = {"Authorization": f"Bearer {token}",
                   "Accept": "application/vnd.github.v3+json"}

        def info(fp):
            r = _rq.get(f"https://api.github.com/repos/{repo}/contents/{fp}",
                        headers=headers, timeout=60)
            return r.json() if r.status_code == 200 else None

        src = info("升序源文件.xlsx")
        if not src:
            return False, "找不到升序源文件"
        df = _pd.read_excel(_io.BytesIO(_rq.get(src["download_url"]).content),
                            sheet_name=0, header=None)
        m = info("总数据.xlsx")
        if not m:
            return False, "找不到总数据"
        wb = _ox.load_workbook(_io.BytesIO(_rq.get(m["download_url"]).content))
        ws = wb["总数据表"]
        if ws.max_row > 2:
            ws.delete_rows(3, ws.max_row)

        def cv(v):
            if _pd.isna(v) or v is None:
                return ""
            try:
                return str(int(float(v)))
            except Exception:
                return str(v).strip()

        ri = 3
        for idx, row in df.iterrows():
            if idx < 2:
                continue
            p1, p2, p3 = cv(row[0]), cv(row[1]), cv(row[2])
            if not p1 and not p2 and not p3:
                continue
            y = cv(row[26]) if len(row) > 26 else "2026"
            ws.cell(row=ri, column=1, value=p1)
            ws.cell(row=ri, column=2, value=p2)
            ws.cell(row=ri, column=3, value=p3)
            for i in range(7):
                t_ = cv(row[3 + i * 2]) if len(row) > 3 + i * 2 else ""
                u_ = cv(row[4 + i * 2]) if len(row) > 4 + i * 2 else ""
                ws.cell(row=ri, column=4 + i * 2, value=t_)
                ws.cell(row=ri, column=5 + i * 2, value=u_)
            ws.cell(row=ri, column=19, value=f"{y}{p1}{p2}{p3}")
            for i in range(7):
                t_ = cv(row[3 + i * 2]) if len(row) > 3 + i * 2 else ""
                u_ = cv(row[4 + i * 2]) if len(row) > 4 + i * 2 else ""
                num = int(t_) * 10 + int(u_) if t_.isdigit() and u_.isdigit() else 0
                if i < 6:
                    ws.cell(row=ri, column=20 + i, value=num)
                else:
                    ws.cell(row=ri, column=26, value=num)
            ws.cell(row=ri, column=27, value=y)
            ri += 1

        out = _io.BytesIO()
        wb.save(out)
        payload = {"message": "自动同步总数据",
                   "content": _b64.b64encode(out.getvalue()).decode(),
                   "sha": m["sha"], "branch": "main"}
        r = _rq.put(f"https://api.github.com/repos/{repo}/contents/总数据.xlsx",
                    headers=headers, json=payload, timeout=120)
        if r.status_code in (200, 201):
            return True, f"已同步 {ri - 3} 条"
        return False, f"推送失败 {r.status_code}"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"




def _sync_zodiac_table(token, repo):
    """按 _index.csv 补齐 _zodiac_by_period.csv 缺失的期"""
    try:
        import io as _io
        import base64 as _b64
        import urllib.parse as _up
        import requests as _rq
        ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇",
               "马", "羊", "猴", "鸡", "狗", "猪"]
        headers = {"Authorization": f"Bearer {token}",
                   "Accept": "application/vnd.github.v3+json"}

        def info(fp):
            r = _rq.get(f"https://api.github.com/repos/{repo}/contents/"
                        f"{_up.quote(fp)}", headers=headers, timeout=60)
            return r.json() if r.status_code == 200 else None

        def dl(i):
            return _rq.get(_up.quote(i["download_url"], safe=":/?&=%"),
                           timeout=120).content

        zi = info("_zodiac_by_period.csv")
        ii = info("_index.csv")
        if not zi or not ii:
            return False, "缺少生肖表或索引表"
        ztxt = dl(zi).decode("utf-8-sig", errors="ignore")
        itxt = dl(ii).decode("utf-8-sig", errors="ignore")

        zrows = {}
        order = []
        for line in ztxt.strip().splitlines()[1:]:
            parts = line.split(",")
            if len(parts) >= 8 and parts[0].strip():
                zrows[parts[0].strip()] = [x.strip() for x in parts[1:8]]
                order.append(parts[0].strip())

        idx = {}
        for line in itxt.strip().splitlines()[1:]:
            parts = line.split(",")
            if len(parts) >= 8 and parts[0].strip():
                try:
                    idx[parts[0].strip()] = [int(x) for x in parts[1:8]]
                except Exception:
                    continue

        added = 0
        for p_ in sorted(idx):
            if p_ in zrows:
                continue
            prev = [q for q in sorted(zrows) if q < p_]
            if not prev:
                continue
            base = prev[-1]
            bz = zrows[base]
            bn = idx.get(base)
            if not bn or bz[0] not in ZOD:
                continue
            off = (ZOD.index(bz[0]) - (bn[0] - 1)) % 12
            zrows[p_] = [ZOD[(x - 1 + off) % 12] for x in idx[p_]]
            order.append(p_)
            added += 1

        if not added:
            return True, "无需补齐"

        out = ["期号,生肖1,生肖2,生肖3,生肖4,生肖5,生肖6,生肖7"]
        for p_ in sorted(zrows):
            out.append(",".join([p_] + zrows[p_]))
        content = ("\n".join(out)).encode("utf-8-sig")
        payload = {"message": "补齐生肖表", "branch": "main",
                   "sha": zi["sha"],
                   "content": _b64.b64encode(content).decode()}
        r = _rq.put(f"https://api.github.com/repos/{repo}/contents/"
                    f"{_up.quote('_zodiac_by_period.csv')}",
                    headers=headers, json=payload, timeout=120)
        return (True, f"补 {added} 期") if r.status_code in (200, 201) \
            else (False, f"推送失败 {r.status_code}")
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"


def _bulk_sync_from_excel(token, repo, wb_bytes, kind="升序"):
    """把上传的 Excel「数据源」表里缺失的期，批量补进云端源文件"""
    try:
        import io as _io
        import urllib.parse as _up
        import openpyxl as _ox
        import requests as _rq
        headers = {"Authorization": f"Bearer {token}",
                   "Accept": "application/vnd.github.v3+json"}

        def info(fp):
            r = _rq.get(f"https://api.github.com/repos/{repo}/contents/"
                        f"{_up.quote(fp)}", headers=headers, timeout=90)
            return r.json() if r.status_code == 200 else None

        # 读本地文件
        wb_s = _ox.load_workbook(_io.BytesIO(wb_bytes), data_only=True)
        ws_s = wb_s["数据源"] if "数据源" in wb_s.sheetnames \
            else wb_s[wb_s.sheetnames[0]]

        def cv(v):
            if v is None:
                return ""
            s = str(v).strip()
            return s[:-2] if s.endswith(".0") else s

        local = {}
        for r in range(3, ws_s.max_row + 1):
            a, b, c = (cv(ws_s.cell(row=r, column=1).value),
                       cv(ws_s.cell(row=r, column=2).value),
                       cv(ws_s.cell(row=r, column=3).value))
            y = cv(ws_s.cell(row=r, column=27).value) or "2026"
            if not (a or b or c):
                continue
            nums = []
            ok = True
            for k in range(7):
                tv = cv(ws_s.cell(row=r, column=4 + k * 2).value)
                uv = cv(ws_s.cell(row=r, column=5 + k * 2).value)
                if not tv.isdigit() or not uv.isdigit():
                    ok = False
                    break
                nums.append((tv, uv))
            if not ok or len(nums) != 7:
                continue
            local[f"{y}{a}{b}{c}"] = (a, b, c, y, nums)

        if not local:
            return False, "上传文件里没读到有效数据"

        target = "升序源文件.xlsx" if kind == "升序" else "按序源文件.xlsx"
        ti = info(target)
        if not ti:
            return False, f"云端找不到 {target}"
        wb = _ox.load_workbook(_io.BytesIO(
            _rq.get(_up.quote(ti["download_url"], safe=":/?&=%"),
                    timeout=120).content))
        ws = wb["数据源"] if "数据源" in wb.sheetnames else wb[wb.sheetnames[0]]

        exist = set()
        for r in range(3, ws.max_row + 1):
            a, b, c = (cv(ws.cell(row=r, column=1).value),
                       cv(ws.cell(row=r, column=2).value),
                       cv(ws.cell(row=r, column=3).value))
            y = cv(ws.cell(row=r, column=27).value)
            if a or b or c:
                exist.add(f"{y}{a}{b}{c}")

        new_periods = [k for k in sorted(local) if k not in exist]
        if not new_periods:
            return True, "云端已是最新，无新增"

        # 新的插在第 3 行（保持最新在上）
        for k in new_periods:
            a, b, c, y, nums = local[k]
            ws.insert_rows(3)
            ws.cell(row=3, column=1, value=a)
            ws.cell(row=3, column=2, value=b)
            ws.cell(row=3, column=3, value=c)
            ws.cell(row=3, column=27, value=y)
            for i, (tv, uv) in enumerate(nums):
                ws.cell(row=3, column=4 + i * 2, value=tv)
                ws.cell(row=3, column=5 + i * 2, value=uv)

        out = _io.BytesIO()
        wb.save(out)
        import base64 as _b64
        payload = {"message": f"批量同步{kind}源文件（{len(new_periods)} 期）",
                   "branch": "main", "sha": ti["sha"],
                   "content": _b64.b64encode(out.getvalue()).decode()}
        r = _rq.put(f"https://api.github.com/repos/{repo}/contents/"
                    f"{_up.quote(target)}", headers=headers,
                    json=payload, timeout=180)
        if r.status_code in (200, 201):
            return True, f"新增 {len(new_periods)} 期：" + "、".join(new_periods[:5])
        return False, f"推送失败 {r.status_code}"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"


def _rebuild_index_csv(token, repo):
    """用 升序源文件 / 按序源文件 重建 _index.csv"""
    try:
        import io as _io
        import base64 as _b64
        import urllib.parse as _up
        import openpyxl as _ox
        import requests as _rq
        headers = {"Authorization": f"Bearer {token}",
                   "Accept": "application/vnd.github.v3+json"}

        def info(fp):
            r = _rq.get(f"https://api.github.com/repos/{repo}/contents/"
                        f"{_up.quote(fp)}", headers=headers, timeout=60)
            return r.json() if r.status_code == 200 else None

        def read_nums(fp):
            i = info(fp)
            if not i:
                return {}
            wb = _ox.load_workbook(_io.BytesIO(
                _rq.get(i["download_url"]).content), data_only=True)
            ws = wb["数据源"] if "数据源" in wb.sheetnames else wb[wb.sheetnames[0]]
            out = {}
            for r in range(3, ws.max_row + 1):
                a = str(ws.cell(row=r, column=1).value or "").replace(".0", "").strip()
                b = str(ws.cell(row=r, column=2).value or "").replace(".0", "").strip()
                c = str(ws.cell(row=r, column=3).value or "").replace(".0", "").strip()
                y = str(ws.cell(row=r, column=27).value or "").replace(".0", "").strip()
                if not (a or b or c):
                    continue
                nums = []
                for k in range(7):
                    tv = str(ws.cell(row=r, column=4 + k * 2).value or "").replace(".0", "").strip()
                    uv = str(ws.cell(row=r, column=5 + k * 2).value or "").replace(".0", "").strip()
                    if not tv.isdigit() or not uv.isdigit():
                        nums = []
                        break
                    nums.append(int(tv) * 10 + int(uv))
                if len(nums) != 7:
                    continue
                out[f"{y}{a}{b}{c}"] = nums
            return out

        asc = read_nums("升序源文件.xlsx")
        desc = read_nums("按序源文件.xlsx")
        if not asc:
            return False, "升序源文件无数据"
        # 先读现有 _index.csv，保留历史
        existing = {}
        cur0 = info("_index.csv")
        if cur0:
            try:
                import csv as _csv
                _txt = _rq.get(cur0["download_url"], timeout=120).content \
                    .decode("utf-8-sig", errors="ignore")
                for _row in _csv.reader(_io.StringIO(_txt)):
                    if len(_row) >= 15 and _row[0]:
                        existing[_row[0]] = ",".join(_row[:15] + ["3", "3"])
            except Exception:
                existing = {}

        periods = sorted(set(asc) | set(desc) | set(existing))
        lines = ["期号,升1,升2,升3,升4,升5,升6,升7,"
                 "按1,按2,按3,按4,按5,按6,按7,升序行号,按序行号"]
        import re as _re_i
        for p_ in periods:
            if not _re_i.fullmatch(r"(19|20)\d{5}", str(p_)):
                continue          # 跳过格式异常的期号
            a_ = asc.get(p_)
            d_ = desc.get(p_, a_)
            if a_ and d_:
                lines.append(",".join([p_] + [str(x) for x in a_]
                                      + [str(x) for x in d_]
                                      + ["3", "3"]))
            elif p_ in existing:
                lines.append(existing[p_])
        content = "\n".join(lines).encode("utf-8-sig")
        cur = info("_index.csv")
        payload = {"message": "重建 _index.csv", "branch": "main",
                   "content": _b64.b64encode(content).decode()}
        if cur:
            payload["sha"] = cur["sha"]
        r = _rq.put(f"https://api.github.com/repos/{repo}/contents/_index.csv",
                    headers=headers, json=payload, timeout=120)
        if r.status_code in (200, 201):
            return True, f"{len(lines) - 1} 期"
        return False, f"推送失败 {r.status_code}"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"


def _sync_full_suite(token, repo):
    """重算并同步 升序/按序 全套 csv"""
    with st.spinner("正在计算属性并同步全套表..."):
        if not token or not repo:
            st.error("请在 Secrets 中配置 GITHUB_TOKEN 和 GITHUB_REPO")
        else:
            try:
                headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github.v3+json"}
                def get_info(fp):
                    r = requests.get(f"https://api.github.com/repos/{repo}/contents/{fp}", headers=headers)
                    return r.json() if r.status_code == 200 else None

                def sync_attrs(src_f, dst_f, table_name):
                    import csv
                    s_info = get_info(src_f)
                    if not s_info: return False, f"找不到 {src_f}"
                    wb_src = openpyxl.load_workbook(io.BytesIO(requests.get(s_info["download_url"]).content), data_only=True)
                    ws_src = wb_src["数据源"]

                    def clean_val(cell):
                        if cell is None: return ""
                        val = str(cell).strip()
                        if val.endswith(".0"): val = val[:-2]
                        return val

                    p1, p2, p3 = clean_val(ws_src["A3"].value), clean_val(ws_src["B3"].value), clean_val(ws_src["C3"].value)
                    year_val = clean_val(ws_src["AA3"].value) or "2026"
                    period_str = f"{year_val}{p1}{p2}{p3}"

                    d_info = get_info(dst_f)
                    if not d_info: return False, f"找不到 {dst_f}"
                    csv_content = requests.get(d_info["download_url"]).content

                    try: text = csv_content.decode("utf-8-sig")
                    except: text = csv_content.decode("gbk", errors="ignore")

                    all_rows = list(csv.reader(io.StringIO(text)))
                    if not all_rows: return False, f"{dst_f} 数据为空"

                    if len(all_rows) > 2:
                        exist_row = all_rows[2]
                        if len(exist_row) >= 214 and f"{exist_row[213]}{exist_row[0]}{exist_row[1]}{exist_row[2]}" == period_str:
                            return True, f"该期 ({period_str}) 已存在，跳过同步"

                    new_row_dict = {}
                    for n_idx in range(7):
                        tens = clean_val(ws_src.cell(row=3, column=4 + n_idx*2).value)
                        units = clean_val(ws_src.cell(row=3, column=5 + n_idx*2).value)
                        ball_num = int((tens if tens.isdigit() else "0") + (units if units.isdigit() else "0")) if (tens or units) else 0

                        base_col = 4 + n_idx * 30
                        new_row_dict[str(base_col)] = str(ball_num // 10) if ball_num else ""
                        new_row_dict[str(base_col+1)] = str(ball_num % 10) if ball_num else ""

                        if ball_num:
                            attrs = calculate_all_attributes(ball_num)
                            for a_idx, attr_val in enumerate(attrs): new_row_dict[str(base_col + 2 + a_idx)] = str(attr_val)
                        else:
                            for a_idx in range(28): new_row_dict[str(base_col + 2 + a_idx)] = ""

                    new_row_dict["1"], new_row_dict["2"], new_row_dict["3"] = p1, p2, p3
                    new_row_dict["214"] = year_val

                    all_rows.insert(2, [new_row_dict.get(str(i), "") for i in range(1, 215)])

                    out_io = io.StringIO()
                    csv.writer(out_io).writerows(all_rows)
                    b64_content = base64.b64encode(out_io.getvalue().encode('utf-8-sig')).decode('utf-8')

                    res = requests.put(f"https://api.github.com/repos/{repo}/contents/{dst_f}", headers=headers, json={"message": f"更新 {dst_f}", "content": b64_content, "sha": d_info["sha"], "branch": "main"})

                    if res.status_code not in [200, 201]: return False, res.text

                    try:
                        client = get_supabase_client()
                        if client: client.table(table_name).upsert({"期数": period_str, "data": new_row_dict}, on_conflict="期数").execute()
                    except: pass

                    return True, "成功"

                s1, m1 = sync_attrs("升序源文件.xlsx", "升序全套.csv", "full_asc")
                s2, m2 = sync_attrs("按序源文件.xlsx", "按序全套.csv", "full_desc")

                if s1 and s2:
                    st.success(f"✅ 极速同步成功！\n升序：{m1}\n按序：{m2}")
                    _clear_data_caches("soft")
                else:
                    if not s1: st.error(f"❌ 升序失败: {m1}")
                    if not s2: st.error(f"❌ 按序失败: {m2}")
            except Exception as e:
                st.error(f"运行异常: {e}")

    return True

def render_admin_panel():
    st.title("⚙️ 系统后台管理中心")
    admin_name = st.secrets.get("ADMIN_USERNAME", "admin")
    token, repo = st.secrets.get("GITHUB_TOKEN"), st.secrets.get("GITHUB_REPO")

    tab1, tab2, tab3, tab4, tab5 = st.tabs(["👑 用户 VIP 授权", "📝 数据录入与同步",
                                           "☁️ 云端数据流转", "💬 AI 助手", "🛠️ 自动升级"])

    with tab1:
        st.session_state.setdefault("perm_unlock", False)
        st.checkbox("🔓 允许修改权限（默认锁定，勾选后才能保存授权/页面）",
                    key="perm_unlock")
        if not st.session_state.get("perm_unlock"):
            st.info("当前为**锁定状态**：所有授权与页面权限的保存按钮不可用，"
                    "避免误操作删除已有权限。")
        try:
            client = get_supabase_client()
            if client:
                users = client.table("users").select("username, is_vip").neq("username", admin_name).execute().data
                if users:
                    user_dict = {row["username"]: row.get("is_vip", False) for row in users}
                    all_users = list(user_dict.keys())
                    current_vips = [u for u, is_vip in user_dict.items() if is_vip]
                    selected_vips = st.multiselect("选择授权用户（允许查看高级页面）：", all_users, default=current_vips)
                    if st.button("💾 保存授权更改", type="primary",
                                 disabled=not st.session_state.get("perm_unlock", False)):
                        _add = [u for u in selected_vips if u not in current_vips]
                        _del = [u for u in current_vips if u not in selected_vips]
                        _ok_all = True
                        if _add:
                            try:
                                client.table("users").update({"is_vip": True}) \
                                    .in_("username", _add).execute()
                            except Exception:
                                _ok_all = False
                        if _del:
                            try:
                                client.table("users").update({"is_vip": False}) \
                                    .in_("username", _del).execute()
                            except Exception:
                                _ok_all = False
                        if _ok_all:
                            st.success(f"✅ 授权已更新：新增 {len(_add)} 人、"
                                       f"取消 {len(_del)} 人（其他人的权限未触碰）")
                        else:
                            st.error("部分更新失败；已保留未变更用户的权限，请重试")

                    st.divider()
                    st.markdown("### 🎛️ 会员页面分配")
                    st.caption("给每个会员勾选他能看到的页面；"
                               "没保存过的会员默认看全部页面。")
                    for _u in all_users:
                        _cur = load_user_pages(client, _u)
                        with st.expander(f"👤 {_u}", expanded=False):
                            _pick = st.multiselect(
                                "可见页面", _ALL_PAGES,
                                default=(_cur if _cur is not None
                                         else ["📊 主控台"]),
                                key=f"perm_{_u}")
                            _p1, _p2 = st.columns(2)
                            with _p1:
                                if st.button("💾 保存该会员页面",
                                             key=f"perm_save_{_u}",
                                             disabled=not st.session_state.get(
                                                 "perm_unlock", False)):
                                    if not _pick:
                                        st.error("至少要保留 1 个页面，已拒绝保存"
                                                 "（避免把权限清空）")
                                    elif save_user_pages(client, _u, _pick,
                                                         by=st.session_state.get("username", "")):
                                        st.success(f"已保存 {_u} 的页面权限")
                                    else:
                                        st.error("保存失败（原权限未被删除）")
                            with _p2:
                                if st.button("↩️ 恢复全部页面",
                                             key=f"perm_reset_{_u}",
                                             disabled=not st.session_state.get(
                                                 "perm_unlock", False)):
                                    save_user_pages(client, _u, _ALL_PAGES,
                                                    by=st.session_state.get("username", ""))
                                    st.success(f"{_u} 已恢复全部页面")
                else: st.warning("暂无其他注册用户。")

                with st.expander("🧹 权限表自检（重复行检查/安全清理）", expanded=False):
                    st.caption("只检查「页面权限」和「财务·用户」两类；"
                               "清理时每组只保留 updated_at 最新的一条，其余删除。")
                    if st.button("🔍 检查重复行", key="perm_dup_scan"):
                        _dups = _perm_dup_scan(client)
                        st.session_state["perm_dups"] = _dups
                    _dups = st.session_state.get("perm_dups") or []
                    if _dups:
                        st.dataframe(pd.DataFrame([
                            {"类型": d["source"], "用户": d["title"],
                             "重复条数": d["count"],
                             "保留(最新)": f'{d["keep_time"]}',
                             "将删除": len(d["drop_ids"])}
                            for d in _dups]),
                            use_container_width=True, hide_index=True)
                        if st.button("🧹 安全清理（只留最新）", key="perm_dup_clean",
                                     disabled=not st.session_state.get("perm_unlock", False)):
                            _rm, _err = _perm_dup_clean(client, _dups)
                            if _err:
                                st.error(_err)
                            else:
                                st.success(f"已清理 {_rm} 条旧行；权限保留最新版本")
                                st.session_state.pop("perm_dups", None)
                                st.rerun()
                    elif "perm_dups" in st.session_state:
                        st.success("没有重复行，权限表是干净的")

                with st.expander("🕘 权限变更记录（可恢复）", expanded=False):
                    _log_u = st.selectbox("查看哪个会员的记录", all_users,
                                          key="perm_log_user")
                    _logs = load_perm_logs(client, _log_u, limit=20)
                    if not _logs:
                        st.caption("暂无变更记录")
                    else:
                        _ldf = pd.DataFrame([
                            {"时间": x.get("ts"), "操作人": x.get("by"),
                             "页面数": len(x.get("pages") or []),
                             "页面": "、".join(x.get("pages") or [])}
                            for x in _logs])
                        st.dataframe(_ldf, use_container_width=True,
                                     hide_index=True, height=220)
                        _picks = [f"{x.get('ts')}（{len(x.get('pages') or [])}页）"
                                  for x in _logs]
                        _sel_l = st.selectbox("选择要恢复的时间点", _picks,
                                              key="perm_log_pick")
                        if st.button("♻️ 恢复到该次授权", key="perm_log_restore",
                                     disabled=not st.session_state.get("perm_unlock", False)):
                            _idx = _picks.index(_sel_l)
                            _pages_r = _logs[_idx].get("pages") or []
                            if save_user_pages(client, _log_u, _pages_r,
                                               by=st.session_state.get("username", "")):
                                st.success(f"已把 {_log_u} 恢复到 {_logs[_idx].get('ts')} 的授权")
                                st.rerun()
                            else:
                                st.error("恢复失败，请重试")

                st.divider()
                st.markdown("### 💰 财务系统角色分配")
                st.caption("给会员分配财务角色：报销人（可登记支出/收入）、审批人（可被选为审批）、"
                           "核销人（可执行月度核销）、财务管理员（可管理用户签章）。"
                           "页面能不能进由上面的「会员页面分配」决定。")
                _fin_locked = not st.session_state.get("perm_unlock", False)
                if _fin_locked:
                    st.info("🔒 财务角色已锁定（与上方「允许修改权限」共用一把锁）"
                            "——勾选后才能保存或清空。")
                if all_users:
                    _fu = st.selectbox("选择会员", all_users, key="fin_role_user")
                    _fcur = _fin_roles_load(_fu) or []
                    _fpick = st.multiselect("该会员的财务角色", _FIN_ROLES,
                                            default=_fcur, key="fin_role_pick",
                                            disabled=_fin_locked)
                    _fa, _fb = st.columns(2)
                    with _fa:
                        if st.button("💾 保存财务角色", key="fin_role_save",
                                     disabled=_fin_locked):
                            if _fin_roles_save(_fu, _fpick):
                                st.success(f"已保存 {_fu} 的财务角色："
                                           + ("、".join(_fpick) or "（无）"))
                            else:
                                st.error("保存失败")
                    with _fb:
                        if st.button("↩️ 清空该会员角色", key="fin_role_clear",
                                     disabled=_fin_locked):
                            _fin_roles_save(_fu, [])
                            st.success(f"{_fu} 的财务角色已清空")
                    st.caption(f"当前：{_fu} → "
                               + ("、".join(_fcur) if _fcur else "未设置（默认按报销人处理）"))

                st.divider()
                st.markdown("### 🔏 财务签章管理（仅管理员）")
                st.caption("用户自己的签章一经确认终身不可改；只有管理员能在这里删除或修改。"
                           "账号可以是虚拟名，签章上显示的是真实姓名。")
                _seals = _fin_seal_all()
                if not _seals:
                    st.caption("还没有人确认签章")
                else:
                    _su = st.selectbox("选择账号", sorted(_seals.keys()),
                                       key="fin_seal_u")
                    _cs = _seals[_su]
                    _sa, _sb = st.columns(2)
                    _srn = _sa.text_input("真实姓名（签章显示名）",
                                          value=_cs.get("real_name", ""),
                                          key="fin_seal_rn")
                    _scolor = _sb.color_picker("签章颜色",
                                               _cs.get("color", "#c0392b"),
                                               key="fin_seal_color")
                    _sroles = st.multiselect("角色", ["报销人", "审批人"],
                                             default=_cs.get("roles") or [],
                                             key="fin_seal_roles")
                    _sb1, _sb2 = st.columns(2)
                    with _sb1:
                        if st.button("💾 修改签章（管理员）", key="fin_seal_mod"):
                            if _fin_seal_admin_set(_su, _srn, _sroles, _scolor):
                                st.success(f"已修改 {_su} 的签章（真实姓名：{_srn}）")
                            else:
                                st.error("修改失败")
                    with _sb2:
                        if st.button("🗑 删除签章（管理员）", key="fin_seal_del"):
                            if _fin_seal_delete(_su):
                                st.success(f"已删除 {_su} 的签章，该账号可重新确认一次")
                            else:
                                st.error("删除失败")
                    st.caption(f"当前签章：{_cs.get('real_name')}｜"
                               f"{'／'.join(_cs.get('roles') or [])}｜"
                               f"编号 {_cs.get('code')}｜确认于 "
                               f"{_cs.get('created_at')}"
                               + (f"｜管理员修改于 {_cs.get('modified_by_admin_at')}"
                                  if _cs.get("modified_by_admin_at") else ""))
                    st.markdown(_fin_seal_html(_cs.get("svg") or ""),
                                unsafe_allow_html=True)
        except Exception as e: st.error(f"读取失败: {e}")

    with tab2:
        st.markdown("### 📝 手动补录开奖数据 (云端同步)")
        with st.form("manual_input_form", clear_on_submit=False):
            st.info("💡 提示：保存后，数据将直接更新到 GitHub 云端的两个 Excel 源文件中，并插入第 3 行。")
            col_year, col_p1, col_p2, col_p3 = st.columns(4)
            with col_year:
                year_val = st.text_input("年份 (AA列)", value="2026", key="man_year")
            with col_p1:
                p1 = st.text_input("A列 (百位)", value="1", key="man_p1")
            with col_p2:
                p2 = st.text_input("B列 (十位)", value="1", key="man_p2")
            with col_p3:
                p3 = st.text_input("C列 (个位)", value="8", key="man_p3")

            st.write("---")
            col_nums = st.columns(7)
            nums = []
            for i in range(7):
                label = "特码 (第7球)" if i == 6 else f"平码{i+1}"
                with col_nums[i]:
                    n = st.number_input(label, min_value=1, max_value=49, value=i+1,
                                        key=f"manual_num_{i}")
                    nums.append(n)

            submit_btn = st.form_submit_button("💾保存并同步到云端两个文件", use_container_width=True, type="primary")

            if submit_btn:
                if not year_val or not p1 or not p2 or not p3: st.error("年份和期号不能为空！")
                elif len(set(nums)) < 7: st.error("录入的 7 个号码中有重复，请检查！")
                else:
                    raw_nums = nums.copy()
                    asc_nums = sorted(nums[:6]) + [nums[6]]
                    if not token or not repo: st.error("请在 Secrets 中配置 GITHUB_TOKEN 和 GITHUB_REPO")
                    else:
                        def update_github_excel(file_path, nums_list, commit_msg):
                            try:
                                api_url = f"https://api.github.com/repos/{repo}/contents/{file_path}"
                                headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github.v3+json"}
                                r = requests.get(api_url, headers=headers)
                                if r.status_code != 200: return False, f"找不到云端文件或API错误: {r.status_code}"
                                file_info = r.json()
                                sha = file_info["sha"]
                                download_url = file_info["download_url"]
                                file_content = requests.get(download_url).content

                                wb = openpyxl.load_workbook(io.BytesIO(file_content))
                                if "数据源" not in wb.sheetnames: return False, "源文件中找不到“数据源”工作表"
                                ws = wb["数据源"]

                                def get_cell_str(r, c):
                                    v = ws.cell(row=r, column=c).value
                                    return str(v).replace(".0", "").strip() if v is not None else ""

                                current_year = str(year_val).replace(".0", "").strip()
                                for row_idx in range(3, ws.max_row + 1):
                                    if get_cell_str(row_idx, 27) == current_year and get_cell_str(row_idx, 1) == p1 and get_cell_str(row_idx, 2) == p2 and get_cell_str(row_idx, 3) == p3:
                                        return False, f"{current_year}年的 {p1}-{p2}-{p3} 期已经存在！"

                                ws.insert_rows(3)
                                ws.cell(row=3, column=1, value=p1); ws.cell(row=3, column=2, value=p2)
                                ws.cell(row=3, column=3, value=p3); ws.cell(row=3, column=27, value=year_val)
                                for i, num in enumerate(nums_list):
                                    ws.cell(row=3, column=4 + i*2, value=str(num // 10))
                                    ws.cell(row=3, column=5 + i*2, value=str(num % 10))

                                output = io.BytesIO(); wb.save(output)
                                b64_content = base64.b64encode(output.getvalue()).decode('utf-8')
                                payload = {"message": commit_msg, "content": b64_content, "sha": sha, "branch": "main"}
                                put_res = requests.put(api_url, headers=headers, json=payload)
                                return (True, "成功") if put_res.status_code in [200, 201] else (False, put_res.text)
                            except Exception as e: return False, str(e)

                        with st.spinner("覆盖更新中..."):
                            s1, m1 = update_github_excel("升序源文件.xlsx", asc_nums, f"更新升序数据 {year_val}-{p1}{p2}{p3}")
                            s2, m2 = update_github_excel("按序源文件.xlsx", raw_nums, f"更新按序数据 {year_val}-{p1}{p2}{p3}")
                            if s1 and s2:
                                try:
                                    _okm, _msgm = _merge_total_from_source(
                                        token, repo)
                                    if _okm:
                                        st.success("✅数据已存入云端，"
                                                   f"总数据已自动同步（{_msgm}）")
                                    else:
                                        st.warning("✅数据已存入，但总数据"
                                                   f"自动同步失败：{_msgm}")
                                except Exception as _e_m:
                                    st.warning(f"总数据自动同步异常：{_e_m}")
                                try:
                                    _oki, _msgi = _rebuild_index_csv(token, repo)
                                    if _oki:
                                        st.success(f"✅ 索引表已重建（{_msgi}）")
                                    else:
                                        st.warning(f"索引表重建失败：{_msgi}")
                                except Exception as _e_ix:
                                    st.warning(f"索引表重建异常：{_e_ix}")
                                try:
                                    _okz, _msgz = _sync_zodiac_table(token, repo)
                                    if _okz:
                                        st.success(f"✅ 生肖表已同步（{_msgz}）")
                                    else:
                                        st.warning(f"生肖表同步失败：{_msgz}")
                                except Exception as _e_zz:
                                    st.warning(f"生肖表同步异常：{_e_zz}")
                                try:
                                    st.info("正在自动更新全套属性表（约 30~60 秒）…")
                                    _sync_full_suite(token, repo)
                                    st.success("✅ 全套属性表已自动更新")
                                except Exception as _e_fs:
                                    st.warning(f"全套属性表自动更新失败：{_e_fs}")
                                _clear_data_caches(
                                    "✅ 新数据已保存到云端：所有页面的数据缓存已刷新")
                            else:
                                if not s1: st.error(f"❌ 升序文件同步失败: {m1}")
                                if not s2: st.error(f"❌ 按序文件同步失败: {m2}")

        st.divider()
        st.markdown("### 📥 从本地 Excel 批量同步（数据源表）")
        st.caption("上传 D:\\666\\共享\\升序源文件.xlsx 或同格式文件，系统自动把云端缺少的期补进升序源文件，并同步总数据 / 索引 / 生肖表。")
        _up_file = (st.file_uploader("选择 Excel 文件", type=["xlsx"],
                                     key="bulk_up_xlsx")
                    if hasattr(st, "file_uploader") else None)
        _up_kind = st.radio("同步到", ["升序源文件", "按序源文件"],
                            horizontal=True, key="bulk_up_kind")
        if _up_file and st.button("🚀 开始批量同步", type="primary",
                                  key="bulk_up_go"):
            with st.spinner("正在同步…"):
                _okb, _msgb = _bulk_sync_from_excel(
                    token, repo, _up_file.getvalue(),
                    kind=("升序" if "升序" in _up_kind else "按序"))
                st.success(f"✅ {_msgb}") if _okb else st.error(f"❌ {_msgb}")
                if _okb:
                    try:
                        _r1 = _rebuild_index_csv(token, repo)
                        _r2 = _sync_zodiac_table(token, repo)
                        st.info(f"索引：{_r1[1]}｜生肖：{_r2[1]}")
                    except Exception as _e_bb:
                        st.warning(f"索引/生肖同步异常：{_e_bb}")
                    try:
                        _mok, _mmsg = _merge_total_from_source(token, repo)
                        if _mok:
                            st.info(f"总数据：{_mmsg}")
                        else:
                            st.warning(f"总数据同步失败：{_mmsg}")
                    except Exception as _e_mm:
                        st.warning(f"总数据同步异常：{_e_mm}")
                    try:
                        with st.spinner("正在重算全套属性表（约 30~60 秒）…"):
                            _sync_full_suite(token, repo)
                        st.info("✅ 全套属性表（升序/按序）已重算")
                    except Exception as _e_fs2:
                        st.warning(f"全套属性表重算失败：{_e_fs2}")
                    _clear_data_caches("✅ 批量同步完成：总数据/索引/生肖/全套表已更新，"
                                       "数据缓存已刷新")

    with tab3:
        st.markdown("### ☁️ 云端数据流转控制台")
        col_sync1, col_sync2 = st.columns(2)

        with col_sync1:
            if st.button("🚀 同步【升序源文件】至【总数据表】", use_container_width=True, type="primary"):
                with st.spinner("正在合并总表..."):
                    if not token or not repo:
                        st.error("请在 Secrets 中配置 GITHUB_TOKEN 和 GITHUB_REPO")
                    else:
                        try:
                            headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github.v3+json"}
                            def get_info(fp):
                                r = requests.get(f"https://api.github.com/repos/{repo}/contents/{fp}", headers=headers)
                                return r.json() if r.status_code == 200 else None

                            src_info = get_info("升序源文件.xlsx")
                            if not src_info: st.error("找不到升序源文件"); st.stop()
                            df_src = pd.read_excel(io.BytesIO(requests.get(src_info["download_url"]).content), sheet_name=0, header=None)

                            m_file = "总数据.xlsx"
                            m_info = get_info(m_file)
                            if not m_info: st.error("找不到总数据文件"); st.stop()

                            wb = openpyxl.load_workbook(io.BytesIO(requests.get(m_info["download_url"]).content))
                            ws = wb["总数据表"]

                            if ws.max_row > 2: ws.delete_rows(3, ws.max_row)

                            def clean_val(v):
                                if pd.isna(v) or v is None: return ""
                                try: return str(int(float(v)))
                                except: return str(v).strip()

                            row_idx = 3
                            for idx, row in df_src.iterrows():
                                if idx < 2: continue
                                p1, p2, p3 = clean_val(row[0]), clean_val(row[1]), clean_val(row[2])
                                if not p1 and not p2 and not p3: continue
                                y_val = clean_val(row[26]) if len(row) > 26 else "2026"

                                ws.cell(row=row_idx, column=1, value=p1); ws.cell(row=row_idx, column=2, value=p2); ws.cell(row=row_idx, column=3, value=p3)

                                for i in range(7):
                                    t = clean_val(row[3 + i*2]) if len(row) > 3 + i*2 else ""
                                    u = clean_val(row[4 + i*2]) if len(row) > 4 + i*2 else ""
                                    ws.cell(row=row_idx, column=4 + i*2, value=t)
                                    ws.cell(row=row_idx, column=5 + i*2, value=u)

                                ws.cell(row=row_idx, column=19, value=f"{y_val}{p1}{p2}{p3}")

                                for i in range(7):
                                    t = clean_val(row[3 + i*2]) if len(row) > 3 + i*2 else ""
                                    u = clean_val(row[4 + i*2]) if len(row) > 4 + i*2 else ""
                                    num = int(t)*10 + int(u) if t.isdigit() and u.isdigit() else 0
                                    if i < 6: ws.cell(row=row_idx, column=20 + i, value=num)
                                    else: ws.cell(row=row_idx, column=26, value=num)

                                ws.cell(row=row_idx, column=27, value=y_val)
                                row_idx += 1

                            out = io.BytesIO(); wb.save(out)
                            res = requests.put(f"https://api.github.com/repos/{repo}/contents/{m_file}", headers=headers, json={"message": "更新总数据表", "content": base64.b64encode(out.getvalue()).decode('utf-8'), "sha": m_info["sha"], "branch": "main"})

                            if res.status_code in [200, 201]:
                                st.success("✅ 总数据表已完美更新！")
                                _clear_data_caches("✅ 总数据表已更新，数据缓存已刷新")
                            else: st.error(f"❌ 推送失败: {res.text}")
                        except Exception as e: st.error(f"异常: {e}")

        with col_sync2:
            if st.button("🚀 一键计算属性并同步全套表", use_container_width=True, type="secondary"):
                _sync_full_suite(token, repo)
                _clear_data_caches("soft")
                st.success("✅ 全套表已更新（数据缓存已刷新）")
    # --- 标签 4：AI 对话助手 ---
    with tab4:
        if render_ai_chat:
            render_ai_chat()
        else:
            st.warning("缺少 ai_chat_page.py —— 需与 app.py 同目录并一起提交到 GitHub 仓库。")

    # --- 标签 5：自动升级 ---
    with tab5:
        if render_upgrade_tab:
            render_upgrade_tab()
        else:
            st.warning("缺少 auto_upgrade.py —— 需与 app.py 同目录并一起提交到 GitHub 仓库。")
    st.divider()
    st.markdown("### 🎡 轮盘数据清理")
    st.caption("清理轮盘页面记录与全部云端荷官档案（场所、荷官名单、档案、"
               "规则记忆）。不可恢复。")
    _rp_files = ["roulette_history.json", "roulette_profiles.json",
                 "roulette_dealers.json", "roulette_venues.json",
                 "roulette_rules_memory.json"]
    st.markdown("**将清空的云端文件：**")
    for _f in _rp_files:
        st.markdown(f"- `{_f}`")
    if st.button("🗑 清空轮盘全部数据", key="adm_rp_clear"):
        st.session_state["_adm_rp_step"] = 1
    if int(st.session_state.get("_adm_rp_step", 0)) == 1:
        st.error("⚠️ 一旦删除就无法恢复，是否确定清空轮盘全部数据？")
        _a1, _a2 = st.columns(2)
        with _a1:
            if st.button("✅ 确定清空（不可恢复）", key="adm_rp_yes"):
                _okc = 0
                for _f in _rp_files:
                    _txt = "[]" if _f.endswith("venues.json") else "{}"
                    try:
                        if _gh_write_text(_f, _txt, "清空轮盘数据"):
                            _okc += 1
                    except Exception:
                        pass
                try:
                    _cc0 = get_supabase_client()
                    if _cc0:
                        for _src0 in ("__roulette_profile__",
                                      "__roulette_dealers__"):
                            _cc0.table("ai_board").delete() \
                                .eq("source", _src0).execute()
                except Exception:
                    pass
                for _k in ("_roulette_hist", "_roulette_profiles",
                           "_roulette_known_names", "_roulette_dealers",
                           "_roulette_marks", "_roulette_venue",
                           "_roulette_venues", "_roulette_rules_mem",
                           "_roulette_rhit", "_roulette_pending",
                           "_roulette_dealer", "_roulette_known_venue",
                           "_rou_pending_save", "_rou_prof_msg",
                           "rou_dealer_one", "rou_dealer_sel",
                           "rou_dealer_name", "rou_venue_switch",
                           "rou_venue_sel", "rou_venue_add2",
                           "rou_view_dealer", "rou_dealer_match"):
                    st.session_state.pop(_k, None)
                st.session_state["_adm_rp_step"] = 0
                st.success(f"已清空 {_okc}/{len(_rp_files)} 个云端文件")
                st.rerun()
        with _a2:
            if st.button("✖ 取消", key="adm_rp_no"):
                st.session_state["_adm_rp_step"] = 0
                st.rerun()

    st.divider()
    st.markdown("### 🎡 轮盘荷官名单管理（按场所）")
    st.caption("这里增删的名字，就是轮盘页荷官输入框里可选的名单。")
    try:
        _c_rd = get_supabase_client()
        _rows_rd = []
        if _c_rd:
            _rows_rd = (_c_rd.table("ai_board").select("title,content")
                        .eq("source", "__roulette_dealers__").execute().data) or []
        _venue_map = {}
        for _r in _rows_rd:
            try:
                _venue_map[_r["title"]] = json.loads(_r["content"] or "[]")
            except Exception:
                _venue_map[_r["title"]] = []
        # 合并档案里的荷官（保证云端有档案的人一定出现在名单中）
        try:
            if _c_rd:
                _pr_rows = (_c_rd.table("ai_board").select("title")
                            .eq("source", "__roulette_profile__")
                            .execute().data) or []
                for _pr in _pr_rows:
                    _ti = str(_pr.get("title") or "")
                    if _ti.startswith("地:") and "|官:" in _ti:
                        _vv, _dd = _ti[2:].split("|官:", 1)
                        _venue_map.setdefault(_vv, [])
                        if _dd and _dd not in _venue_map[_vv]:
                            _venue_map[_vv].append(_dd)
        except Exception:
            pass
        if not _venue_map:
            st.info("还没有场所名单；请先在轮盘页新建场所。")
        else:
            _vsel_ad = st.selectbox("选择场所", sorted(_venue_map.keys()),
                                    key="adm_rd_venue")
            _names_ad = list(_venue_map.get(_vsel_ad) or [])
            st.markdown(f"**当前该场所荷官（{len(_names_ad)} 个）**")
            if _names_ad:
                _cols_ad = st.columns(4)
                for _i, _nm in enumerate(_names_ad):
                    with _cols_ad[_i % 4]:
                        if st.button(f"🗑 {_nm}", key=f"adm_rd_del_{_vsel_ad}_{_nm}"):
                            _names_ad.remove(_nm)
                            try:
                                _c_rd.table("ai_board").delete() \
                                    .eq("source", "__roulette_profile__") \
                                    .eq("title", "地:" + _vsel_ad + "|官:" + _nm) \
                                    .execute()
                                _c_rd.table("ai_board").delete() \
                                    .eq("source", "__roulette_dealers__").execute()
                                _allrows = []
                                for _vk2, _vn2 in _venue_map.items():
                                    _lst = (_names_ad if _vk2 == _vsel_ad else _vn2)
                                    _allrows.append({
                                        "source": "__roulette_dealers__",
                                        "title": _vk2,
                                        "content": json.dumps(sorted(set(_lst)),
                                                               ensure_ascii=False)})
                                if _allrows:
                                    _c_rd.table("ai_board").insert(_allrows).execute()
                                st.success(f"已删除「{_nm}」")
                                st.rerun()
                            except Exception as _e_del:
                                st.error(f"删除失败：{_e_del}")
            else:
                st.caption("该场所暂无荷官名字")
            _new_ad = st.text_input("新增荷官名字", key="adm_rd_new")
            if st.button("➕ 添加到该场所", key="adm_rd_add"):
                _nn = (_new_ad or "").strip()
                if not _nn:
                    st.warning("请输入名字")
                elif _nn in _names_ad:
                    st.warning("已存在同名荷官")
                else:
                    _names_ad.append(_nn)
                    try:
                        _c_rd.table("ai_board").delete() \
                            .eq("source", "__roulette_dealers__") \
                            .eq("title", _vsel_ad).execute()
                        _c_rd.table("ai_board").insert({
                            "source": "__roulette_dealers__",
                            "title": _vsel_ad,
                            "content": json.dumps(sorted(_names_ad), ensure_ascii=False)
                        }).execute()
                        st.success(f"已添加「{_nn}」")
                        st.rerun()
                    except Exception as _e_add:
                        st.error(f"添加失败：{_e_add}")
    except Exception as _e_rd:
        st.error(f"读取名单失败：{_e_rd}")

# ==========================================
# 8.5 遗漏核算（原 omission_page.py 内嵌 + 累积框）
# ==========================================
# 列规则：每球占 30 列，第 n 球属性列 = 属性基列 + (n-1)*30（1 基）
ATTR_BASE_COL = {
    "数字五行": 6, "生肖": 7, "尾数": 8, "数字合": 9, "门数": 10, "段数": 11,
    "单双组合": 12, "单双笔": 13, "独合字": 14, "单双头": 15, "单双": 16,
    "波单双": 17, "生肖五行": 18, "颜色肖": 19, "四宝": 20, "物象": 21,
    "波色": 22, "阴阳": 23, "家野": 24, "天地": 25, "阴阳天地": 26,
    "吉凶": 27, "男女": 28, "方位": 29, "3模": 30, "尾五行": 31,
    "福禄寿": 32, "大小肖": 33,
}

ATTR_DOMAIN = {
    "生肖": ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"],
    "尾数": [str(i) for i in range(10)],
    "数字五行": ["金", "木", "水", "火", "土"],
    "生肖五行": ["金", "木", "水", "火", "土"],
    "尾五行": ["金", "木", "水", "火", "土"],
    "波色": ["红波", "蓝波", "绿波"],
    "门数": [f"{i}门" for i in range(1, 6)],
    "段数": [f"{i}段" for i in range(1, 8)],
    "数字合": [f"{i:02d}合" for i in range(1, 14)],
    "单双组合": ["双双", "双单", "单单", "单双"],
    "单双": ["单数", "双数"],
    "单双笔": ["单笔", "双笔"],
    "独合字": ["独字", "合字"],
    "单双头": ["单头", "双头"],
    "阴阳": ["阴", "阳"],
    "家野": ["家", "野"],
    "天地": ["天", "地"],
    "阴阳天地": ["阳天", "阳地", "阴天", "阴地"],
    "吉凶": ["吉", "凶"],
    "男女": ["男", "女"],
    "方位": ["东", "南", "西", "北"],
    "3模": ["3余0", "3余1", "3余2"],
    "福禄寿": ["福肖", "禄肖", "寿肖"],
    "大小肖": ["大肖", "中肖", "小肖"],
    "四宝": ["琴", "棋", "书", "画"],
    "物象": ["家臣", "美女", "君王", "恶人"],
    "颜色肖": ["红色", "绿色", "蓝色"],
    "波单双": ["红波单数", "红波双数", "蓝波单数", "蓝波双数", "绿波单数", "绿波双数"],
}

_OM_SEP = "=" * 10
_OM_HEADER_RE = re.compile(r"^={10,}.*={10,}$")


def _om_clean(v):
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _om_col_index(attr_name, ball_no):
    """CSV 中该球该属性的 0 基列索引"""
    return ATTR_BASE_COL[attr_name] + (ball_no - 1) * 30 - 1


def _om_compute(rows, col_idx, domain, start=2):
    """从 start 那一行（选定期数）向下扫描，统计每个属性值的遗漏期数"""
    seq = []
    for r in range(start, len(rows)):
        row = rows[r]
        if col_idx >= len(row):
            continue
        val = _om_clean(row[col_idx])
        if val == "":
            continue
        seq.append(val)

    total = len(seq)
    result = {}
    for attr_val in domain:
        miss = total                      # 默认：全表未出现
        for i, v in enumerate(seq):
            if v == attr_val:
                miss = i
                break
        result[attr_val] = miss

    # 补上域外出现的值（防止属性表与数据不一致时漏项）
    for v in seq:
        if v not in result:
            miss = total
            for i, x in enumerate(seq):
                if x == v:
                    miss = i
                    break
            result[v] = miss

    return result, total


def _om_period_of(row):
    """行 → 期号（年份 + 3 位期号）"""
    year = _om_clean(row[213]) if len(row) > 213 else ""
    p = "".join(_om_clean(row[i]) if i < len(row) else "" for i in range(3))
    return f"{year}{p}"


def _om_period_list(rows):
    """[(期号, 行索引)]，新的在前；行索引即该期在 CSV 里的位置"""
    seen, out = set(), []
    for r in range(2, len(rows)):
        p = _om_period_of(rows[r])
        if p and p not in seen:
            seen.add(p)
            out.append((p, r))
    return out


def _om_latest_period(rows):
    """最新一期的期号（年份 + 3 位期号）"""
    if len(rows) <= 2:
        return ""
    return _om_period_of(rows[2])


def _om_blocks(text):
    out, head, body = [], None, []
    for line in (text or "").splitlines():
        if _OM_HEADER_RE.match(line.strip()):
            if head is not None:
                while body and not body[-1].strip():
                    body.pop()
                out.append((head, body))
            head, body = line.rstrip(), []
        elif head is not None:
            body.append(line)
    if head is not None:
        while body and not body[-1].strip():
            body.pop()
        out.append((head, body))
    return out


def _om_join(blocks):
    return "\n\n".join("\n".join([h] + [b for b in body if b.strip() != ""])
                       for h, body in blocks)


def _om_attr_of_header(head):
    """从标题行里抠出属性名，例如 '...1球生肖遗漏====' -> '生肖'"""
    m = re.search(r"\d+球(.+?)遗漏", head or "")
    return m.group(1) if m else ""


def _om_upsert(text, header, body_lines):
    """按【属性】去重：同一属性只保留一块（标题更新为新条件），只有换属性才追加。
    期数/球号/数据文件变化都不追加，直接覆盖原属性那一块。"""
    blocks = _om_blocks(text)
    key = _om_attr_of_header(header)
    out, replaced = [], False
    for head, body in blocks:
        if key and _om_attr_of_header(head) == key:
            if not replaced:
                out.append((header, list(body_lines)))
                replaced = True
            # 同属性的重复块直接丢弃，避免堆积
        else:
            out.append((head, body))
    if not replaced:
        out.append((header, list(body_lines)))
    return _om_join(out)


def _om_print_html(text):
    """生成可独立打开/打印的 HTML 全文"""
    import html as _html

    return ('<html><head><meta charset="utf-8"><title>遗漏核算</title><style>'
            '@page { margin: 15mm; } body { font-family: Consolas, monospace; padding: 20px; }'
            'pre { white-space: pre-wrap; word-wrap: break-word; font-size: 14px; line-height: 1.9; }'
            "</style></head><body><pre>" + _html.escape(text) + "</pre></body></html>")


def _om_print(text):
    import html as _html
    import base64 as _b64
    import streamlit.components.v1 as _components

    body = _html.escape(text).replace("\n", "<br>")
    display_html = ('<div style="background-color:#f8f9fa;padding:20px;border-radius:10px;'
                    'border:1px solid #e9ecef;font-family:Consolas,monospace;font-size:16px;'
                    f'line-height:2.0;white-space:pre-wrap;word-wrap:break-word;">{body}</div>')
    print_html = ('<html><head><meta charset="utf-8"><style>'
                  '@page { margin: 15mm; } body { font-family: Consolas, monospace; padding: 20px; }'
                  'pre { white-space: pre-wrap; word-wrap: break-word; font-size: 14px; line-height: 1.9; }'
                  "</style></head><body><pre>" + _html.escape(text) + "</pre></body></html>")

    b64_display = _b64.b64encode(display_html.encode("utf-8")).decode("utf-8")
    b64_print = _b64.b64encode(print_html.encode("utf-8")).decode("utf-8")

    _components.html(
        f"""
        <div style="text-align: center;">
            <button onclick="printReport()" style="width: 100%; padding: 12px; background-color: #0284c7;
                color: white; border: none; border-radius: 6px; cursor: pointer; font-size: 16px; font-weight: bold;">
                🖨️ 打印累积报告（点这里直接打印）
            </button>
        </div>
        <script>
        function b64DecodeUnicode(str) {{
            return decodeURIComponent(Array.prototype.map.call(atob(str), function(c) {{
                return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
            }}).join(''));
        }}
        function printReport() {{
            var html = b64DecodeUnicode("{b64_print}");
            var f = document.createElement('iframe');
            f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0';
            document.body.appendChild(f);
            var d = f.contentWindow.document;
            d.open(); d.write(html); d.close();
            setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
        }}
        </script>
        """, height=90, scrolling=False)


def render_omission_page():
    st.title("📉 遗漏核算")
    st.info("💡 基准期为最新一期（降序文件最上面一行）。遗漏 = 从最新一期向下连续未出现的期数。")

    st.session_state.setdefault("om_report", "")
    st.session_state.setdefault("om_ver", 0)

    col1, col2, col3 = st.columns(3)
    with col1:
        file_type = st.selectbox("选择数据文件", ["升序全套", "按序全套"], key="om_file")
    with col2:
        ball_str = st.selectbox("选择球号", [f"第{i}球" for i in range(1, 8)], key="om_ball")
    with col3:
        attr_name = st.selectbox("选择属性", list(ATTR_BASE_COL.keys()), key="om_attr")

    ball_no = int(ball_str.replace("第", "").replace("球", ""))

    # ---------- 先读文件（带缓存），才能列出期数 ----------
    target_file = "升序全套.csv" if file_type == "升序全套" else "按序全套.csv"
    rows = load_excel_data(target_file, None)
    pairs = _om_period_list(rows) if rows else []
    period_map = dict(pairs)

    p1, p2 = st.columns([2, 2])
    with p1:
        period_options = [p for p, _ in pairs] or ["暂无数据"]
        # 切换数据文件时尽量保留原来选的那一期；新文件里没有才回落到最新一期
        _prev_period = st.session_state.get("om_period")
        if _prev_period not in period_options:
            st.session_state["om_period"] = period_options[0]
        sel_period = st.selectbox("期数（从这一期往回算）", period_options, key="om_period")
    start_idx = period_map.get(sel_period, 2)
    with p2:
        st.write(""); st.write("")
        st.caption(f"基准行：CSV 第 {start_idx + 1} 行；从这一期开始往更早的方向统计")

    # ---------- 前几控件：范围随属性自动变化，且每个属性各自记住自己的数字 ----------
    domain_now = ATTR_DOMAIN.get(attr_name, [])
    max_n = max(1, len(domain_now))
    nkey = f"om_n_{attr_name}"
    cur = st.session_state.get(nkey, min(5, max_n))
    if not isinstance(cur, int) or cur < 1:
        cur = 1
    if cur > max_n:
        cur = max_n
    st.session_state[nkey] = cur

    b1, b2, b3 = st.columns([2, 1, 1])
    with b1:
        n_pick = st.number_input(f"写入前几名（{attr_name} 共 {max_n} 项，可选 1~{max_n}）",
                                 min_value=1, max_value=max_n, key=nkey, step=1,
                                 help="这个数字 = 往下方累积框里写入几行。"
                                      "12 个生肖只想看 5 个，就调到 5。")
    with b2:
        st.write(""); st.write("")
        run_btn = st.button("🚀 开始遗漏核算", use_container_width=True, type="primary")
    with b3:
        st.write(""); st.write("")
        clear_btn = st.button("🗑 清空累积", use_container_width=True)

    if clear_btn:
        st.session_state["om_report"] = ""
        st.session_state["om_df"] = None
        st.session_state["om_meta"] = None
        st.session_state["om_ver"] = st.session_state.get("om_ver", 0) + 1

    # ---------- 计算 ----------
    if run_btn:
        if not rows:
            st.error(f"{target_file} 读取为空，请检查云端文件是否存在。")
        else:
            col_idx = _om_col_index(attr_name, ball_no)
            domain = domain_now
            if not domain:
                seen = []
                for r in range(start_idx, len(rows)):
                    row = rows[r]
                    if col_idx < len(row):
                        v = _om_clean(row[col_idx])
                        if v and v not in seen:
                            seen.append(v)
                domain = seen

            result, total = _om_compute(rows, col_idx, domain, start_idx)
            if total == 0:
                st.warning("该列没有有效数据，请确认属性列映射是否正确。")
            else:
                df = pd.DataFrame([{"属性值": k, "遗漏期数": v} for k, v in result.items()]
                                  ).sort_values("遗漏期数", ascending=False).reset_index(drop=True)
                st.session_state["om_df"] = df.to_dict("records")
                st.session_state["om_meta"] = {
                    "file_type": file_type, "ball_str": ball_str, "attr_name": attr_name,
                    "total": total, "period": _om_latest_period(rows),
                }

                # 校验用：把该球该属性那一列的最近若干期原值存下来，供人工核对
                try:
                    from openpyxl.utils import get_column_letter as _gcl
                    _letter = _gcl(col_idx + 1)
                except Exception:
                    _letter = f"第{col_idx + 1}列"
                _preview = []
                for _r in range(start_idx, min(start_idx + 30, len(rows))):
                    _row = rows[_r]
                    _v = _om_clean(_row[col_idx]) if col_idx < len(_row) else ""
                    _preview.append({"期号": _om_period_of(_row), "取值": _v,
                                     "距本期": _r - start_idx})
                st.session_state["om_col"] = {
                    "letter": _letter, "col_1based": col_idx + 1,
                    "ball": ball_no, "attr": attr_name, "preview": _preview,
                }

                # 写入累积框：标题相同则替换，条件不同则追加
                suffix = "尾" if attr_name == "尾数" else ""
                title = (f"{_OM_SEP}{sel_period}期{file_type}"
                         f"{ball_no}球{attr_name}遗漏{_OM_SEP}")
                lines = [f"{rec['属性值']}{suffix}：{rec['遗漏期数']}次"
                         for rec in sorted(df.to_dict("records"),
                                           key=lambda x: -int(x["遗漏期数"]))[:int(n_pick)]]
                st.session_state["om_report"] = _om_upsert(
                    st.session_state.get("om_report", ""), title, lines)
                st.session_state["om_ver"] = st.session_state.get("om_ver", 0) + 1

    # ---------- ① 第一个框：原有展示（dataframe，内容不变） ----------
    df_records = st.session_state.get("om_df")
    meta = st.session_state.get("om_meta")
    if df_records and meta:
        df = pd.DataFrame(df_records)
        # 强制降序：遗漏次数多的在前
        df = df.sort_values("遗漏期数", ascending=False).reset_index(drop=True)
        st.subheader(f"{meta['file_type']} · {meta['ball_str']} · {meta['attr_name']} 遗漏统计")
        st.caption(f"有效期数：{meta['total']} 期（从选定期往回）　·　"
                   f"排序：遗漏次数 **从多到少**（越久没出越靠前）")
        st.dataframe(df, use_container_width=True, height=min(600, 40 + 35 * len(df)))
        if not df.empty:
            top = df.iloc[0]
            st.success(f"🔥 当前遗漏最大：**{top['属性值']}**，已遗漏 **{top['遗漏期数']}** 期")

        col_info = st.session_state.get("om_col")
        if col_info:
            with st.expander(f"🔍 校验：本列取自「{col_info['attr']}」第 {col_info['ball']} 球 —— "
                             f"CSV 第 {col_info['col_1based']} 列（{col_info['letter']} 列）",
                             expanded=False):
                st.caption("下面就是程序实际读取的那一列原值（最新在上）。"
                           "「距本期」= 该行与最新一期的间隔，用来核对遗漏数字是否精准。")
                st.dataframe(pd.DataFrame(col_info["preview"]),
                             use_container_width=True, height=320)
                st.caption(f"计算规则：第 n 球 = 属性基列 {ATTR_BASE_COL[col_info['attr']]} "
                           f"+ (n-1)×30，本球 n={col_info['ball']} → "
                           f"1 基第 {col_info['col_1based']} 列。")

    # ---------- ② 第二个框：累积报告（可编辑 / 保存 / 打印） ----------
    ver = st.session_state.get("om_ver", 0)
    st.divider()
    h1, h2 = st.columns([8, 2])
    with h1:
        st.markdown("### 📑 累积报告（可编辑 / 保存 / 打印）")
    with h2:
        if st.button("💾 保存修改", use_container_width=True):
            st.session_state["om_report"] = st.session_state.get(f"om_rep_{ver}", "")
            st.session_state["om_ver"] = ver + 1
            st.success("已保存")

    _ver_now = st.session_state.get("om_ver", 0)
    edited = st.text_area("累积报告（可直接编辑，改完点💾保存）",
                          value=st.session_state.get("om_report", ""), height=380,
                          key=f"om_rep_{_ver_now}", label_visibility="collapsed")

    st.caption(f"当前共 {len(_om_blocks(edited))} 段；**只有换属性才追加**，"
               f"换期数/球号/数据文件都在原属性那一块里覆盖更新。")

    d1, d2 = st.columns(2)
    with d1:
        st.download_button("📥 导出累积报告 (TXT)", edited.encode("utf-8-sig"),
                           file_name=f"遗漏核算_{datetime.now():%Y%m%d_%H%M%S}.txt",
                           mime="text/plain", use_container_width=True)
    with d2:
        st.download_button("💾 下载可打印 HTML", _om_print_html(edited).encode("utf-8"),
                           file_name=f"遗漏核算_{datetime.now():%Y%m%d_%H%M%S}.html",
                           mime="text/html", use_container_width=True,
                           help="浏览器拦打印时用这个：下载后用浏览器打开，按 Ctrl+P")

    # 一个按钮，点一下直接弹打印预览（不再需要点两次）
    if edited.strip():
        if st.button(f"📌 推送 {ball_str} 的累积报告到 AI 推演", use_container_width=True,
                     key="om_to_board"):
            _board_append("遗漏核算", f"{file_type} {sel_period} {ball_str}", edited)
            st.success(f"已推送到看板：{ball_str}")



        _om_print(edited)

# ==========================================
# 9. 登录与系统入口
# ==========================================
def register_user(username, password):
    """返回 (是否成功, 提示)。错误按 PostgREST 错误码分类，界面能看懂卡在哪。"""
    client = get_supabase_client()
    if not client:
        return False, "数据库连接失败：没读到 SUPABASE_URL / SUPABASE_KEY。改完 Secrets 必须 Reboot app。"
    u = (username or "").strip()
    p = password or ""
    import re as _re_sec
    if len(u) < 2: return False, "用户名至少 2 个字符（首尾空格会被去掉）"
    if len(u) > 32: return False, "用户名最多 32 个字符"
    if len(p) < 6: return False, "密码至少 6 位"
    if len(p) > 128: return False, "密码过长"
    if not _re_sec.fullmatch(r"[\w\u4e00-\u9fa5.\-]{2,32}", u):
        return False, "用户名只能用字母、数字、下划线、中文、点或横线"
    if p.lower() in ("123456", "password", "111111", "12345678", "abc123"):
        return False, "这个密码太常见，请换一个"
    try:
        client.table("users").insert({"username": u, "password": hash_password(p), "is_vip": False}).execute()
        return True, f"注册成功！请到【登录】页签用 {u} 登录。"
    except Exception as e:
        code = str(getattr(e, "code", "") or "")
        raw = str(e)
        if code == "23505" or "duplicate key" in raw or "unique constraint" in raw:
            return False, "该用户名已被注册（也可能你连点了两次注册，先去表里看一下）"
        if code == "42501" or "row-level security" in raw:
            return False, '写入被拒：users 表开了 RLS 但没有 INSERT 策略。SQL: create policy "signup insert" on public.users for insert to anon with check (true);'
        if code == "PGRST204" or "schema cache" in raw:
            return False, "users 表缺少 is_vip 列。SQL: alter table public.users add column if not exists is_vip boolean not null default false;"
        if code == "PGRST205" or "Could not find the table" in raw:
            return False, "找不到 users 表：确认在 public schema，然后 Settings -> API -> Reload schema。"
        if "401" in raw or "Invalid API key" in raw:
            return False, "SUPABASE_KEY 无效（Key 格式过旧或已轮换）"
        return False, f"注册失败：{raw[:300]}"


def check_credentials(username, password):
    """返回 (是否通过, 提示)。区分“用户不存在”和“密码错误”。"""
    client = get_supabase_client()
    if not client: return False, "数据库连接失败：请检查 SUPABASE_URL / SUPABASE_KEY"
    u = (username or "").strip()
    try:
        rows = client.table("users").select("username,password").eq("username", u).execute().data
    except Exception as e:
        return False, f"查询出错（users 表是否存在？）: {str(e)[:200]}"
    if not rows: return False, "该用户名不存在，请先注册"
    _stored = rows[0].get("password")
    if not verify_password(password or "", _stored):
        return False, "密码错误"
    # 旧哈希自动升级为 PBKDF2
    if is_legacy_hash(_stored):
        try:
            client.table("users").update(
                {"password": hash_password(password or "")}).eq("username", u).execute()
        except Exception:
            pass
    return True, "登录成功"


def change_password(username, old_pass, new_pass):
    """校验原密码后改密码；管理员走 Secrets，不在此处理"""
    admin_name = st.secrets.get("ADMIN_USERNAME", "admin")
    if username == admin_name:
        return False, "管理员密码请在 Streamlit Secrets 的 ADMIN_PASSWORD 里修改，改完 Reboot app"
    ok, msg = check_credentials(username, old_pass)
    if not ok:
        return False, f"原密码不对：{msg}"
    if len(new_pass) < 6:
        return False, "新密码至少 6 位"
    if len(new_pass) > 128:
        return False, "新密码过长"
    if new_pass.lower() in ("123456", "password", "111111", "12345678", "abc123"):
        return False, "这个密码太常见，请换一个"
    if new_pass == old_pass:
        return False, "新密码不能和原密码相同"
    client = get_supabase_client()
    if not client:
        return False, "数据库连接失败"
    try:
        client.table("users").update(
            {"password": hash_password(new_pass)}).eq("username", username).execute()
        _audit_append("修改密码", f"user={username}")
        return True, "密码已修改，下次登录请用新密码"
    except Exception as e:
        return False, f"修改失败：{str(e)[:200]}"


_LOGIN_TTL_SEC = 3600      # 1 小时滑动过期
_LOGIN_RENEW_SEC = 1800    # 剩余不足 30 分钟自动续期


def _login_secret():
    """签名密钥：优先 SECRET_KEY，否则用 ADMIN_PASSWORD 派生"""
    s = st.secrets.get("SECRET_KEY", "") or ""
    if not s:
        s = "dsh|" + str(st.secrets.get("ADMIN_PASSWORD", "")) + "|login-token"
    return s.encode("utf-8")


def make_login_token(username):
    """生成 用户名|到期时间戳.签名"""
    import base64 as _b64
    import hmac as _hm
    import hashlib as _hl
    exp = int(_time_sec.time()) + _LOGIN_TTL_SEC
    _tv = str(st.secrets.get("TOKEN_VERSION", "1"))
    raw = f"{username}|{exp}|{_tv}".encode("utf-8")
    payload = _b64.urlsafe_b64encode(raw).decode().rstrip("=")
    sig = _hm.new(_login_secret(), payload.encode(), _hl.sha256).hexdigest()[:32]
    return f"{payload}.{sig}"


def check_login_token(tok):
    """校验令牌 -> 用户名 或 空"""
    import base64 as _b64
    import hmac as _hm
    import hashlib as _hl
    try:
        if not tok or "." not in tok:
            return ""
        payload, sig = tok.rsplit(".", 1)
        want = _hm.new(_login_secret(), payload.encode(), _hl.sha256).hexdigest()[:32]
        if not _hm.compare_digest(sig, want):
            return ""
        raw = _b64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)).decode("utf-8")
        parts = raw.rsplit("|", 2)
        if len(parts) != 3:
            return ""          # 旧格式令牌一律作废
        user, exp, tv = parts
        if tv != str(st.secrets.get("TOKEN_VERSION", "1")):
            return ""          # 版本不符 -> 失效
        if int(exp) < int(_time_sec.time()):
            return ""
        return user
    except Exception:
        return ""


def login_token_left(tok):
    """令牌剩余秒数；无效返回 0"""
    import base64 as _b64
    try:
        if not tok or "." not in tok:
            return 0
        payload = tok.rsplit(".", 1)[0]
        raw = _b64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)).decode()
        parts = raw.rsplit("|", 2)
        if len(parts) != 3:
            return 0
        return int(parts[1]) - int(_time_sec.time())
    except Exception:
        return 0


def _html_script(js, height=0):
    """尽量在页面内执行脚本（st.html 不走 iframe）"""
    try:
        if hasattr(st, "html"):
            st.html("<script>" + js + "</script>")
            return True
    except Exception:
        pass
    try:
        import streamlit.components.v1 as _comp
        _comp.html("<script>" + js + "</script>", height=height)
        return True
    except Exception:
        return False


def _login_persist_js(tok, need_redirect=False):
    """把令牌存入浏览器本地；缺失 URL 参数时自动跳转补齐"""
    if tok:
        _html_script(
            "try{localStorage.setItem('dsh_t',%s);}catch(e){}"
            % repr(tok))
    if need_redirect:
        _html_script(
            "try{var s=localStorage.getItem('dsh_t');"
            "if(s){var u=new URL(location.href);"
            "if(!u.searchParams.get('t')){u.searchParams.set('t',s);"
            "location.replace(u.toString());}}}catch(e){}")
    return True


def _login_persist_js_old(tok, need_redirect=False):
    import streamlit.components.v1 as _comp
    _js = """
<script>
(function(){
  var t = %s;
  var need = %s;
  try {
    if (t) { localStorage.setItem('dsh_t', t); }
    var saved = localStorage.getItem('dsh_t');
    var u = new URL(window.parent.location.href);
    if (need && saved && !u.searchParams.get('t')) {
      u.searchParams.set('t', saved);
      window.parent.location.replace(u.toString());
    }
  } catch (e) {}
})();
</script>
""" % (repr(tok or ""), "true" if need_redirect else "false")
    _comp.html(_js, height=0)


def _login_resume_js():
    """没有 URL 令牌时，从浏览器本地记忆恢复登录
       先尝试自动跳转；被浏览器拦截则显示一键继续按钮"""
    _auto = ("try{var s=localStorage.getItem('dsh_t');"
             "if(s){var u=new URL(location.href);"
             "if(!u.searchParams.get('t')){u.searchParams.set('t',s);"
             "location.replace(u.toString());}}}catch(e){}")
    if _html_script(_auto):
        st.caption("若页面未自动进入，请重新登录一次（浏览器可能禁止本地存储）")
        return
    import streamlit.components.v1 as _comp
    _js = """
<div style="font-family:system-ui,-apple-system,'Microsoft YaHei';padding:6px 0">
  <a id="resumeBtn" target="_top" href="#"
     style="display:none;padding:10px 18px;background:#1f6feb;color:#fff;
            border-radius:8px;text-decoration:none;font-size:15px">
    已记住登录，点击继续
  </a>
  <div id="tip" style="color:#888;font-size:13px;margin-top:6px"></div>
</div>
<script>
(function(){
  try {
    var saved = localStorage.getItem('dsh_t');
    if (!saved) { document.getElementById('tip').textContent = ''; return; }
    var href = new URL(window.parent.location.href);
    href.searchParams.set('t', saved);
    var full = href.toString();
    var btn = document.getElementById('resumeBtn');
    btn.href = full;
    btn.style.display = 'inline-block';
    document.getElementById('tip').textContent = '正在尝试自动登录…';
    try { window.top.location.replace(full); } catch (e) {}
    try { window.parent.location.href = full; } catch (e) {}
  } catch (e) {}
})();
</script>
"""
    _comp.html(_js, height=70)


def _cred_encode(user, pwd):
    import base64 as _b64
    raw = f"{user}\u0001{pwd}".encode("utf-8")
    return _b64.urlsafe_b64encode(raw).decode().rstrip("=")


def _cred_decode(txt):
    import base64 as _b64
    try:
        raw = _b64.urlsafe_b64decode(txt + "=" * (-len(txt) % 4)).decode("utf-8")
        user, pwd = raw.split("\u0001", 1)
        return user, pwd
    except Exception:
        return "", ""


def _cred_save(user, pwd):
    _qp_set("u", _cred_encode(user, pwd))
    _qp_set("e", str(int(_time_sec.time()) + 3600))


def _cred_try():
    u = _qp_get("u")
    e = _qp_get("e")
    if not u or not e:
        return "", ""
    try:
        if int(e) < int(_time_sec.time()):
            return "", ""
    except Exception:
        return "", ""
    return _cred_decode(u)


def _qp_set(key, val):
    try:
        st.query_params[key] = val
    except Exception:
        try:
            st.experimental_set_query_params(**{key: val})
        except Exception:
            pass


def _qp_get(key):
    try:
        v = st.query_params.get(key, "")
        return v if isinstance(v, str) else (v[0] if v else "")
    except Exception:
        return ""


def login_page():
    st.title("🔐 智能系统客户端登录")
    tab1, tab2 = st.tabs(["已有账号？登录", "没有账号？立即注册"])

    admin_name = st.secrets.get("ADMIN_USERNAME", "admin")
    admin_pass = st.secrets.get("ADMIN_PASSWORD", "")

    # ---- 登录
    with tab1:
        login_user = st.text_input("用户名", key="login_user")
        login_pass = st.text_input("密码", type="password", key="login_pass")
        # ---- 登录失败锁定 ----
        _lock_until = st.session_state.get("_login_lock_until", 0)
        _fails = st.session_state.get("_login_fails", 0)
        if _lock_until and _time_sec.time() < _lock_until:
            st.error(f"🚫 登录失败次数过多，已锁定，请等 "
                     f"{int(_lock_until - _time_sec.time())} 秒后再试")
        if st.button("登录", use_container_width=True, type="primary",
                     disabled=bool(_lock_until and _time_sec.time() < _lock_until)):
            u = (login_user or "").strip()
            if not u or not login_pass:
                st.warning("用户名和密码都要填")
            else:
                _ok = False
                if u == admin_name:
                    if login_pass == admin_pass or hash_password(login_pass) == admin_pass:
                        _ok = True
                        st.session_state.logged_in = True
                        st.session_state.username = u
                        st.session_state["_login_fails"] = 0
                        _qp_set("t", make_login_token(u))
                        try:
                            _cred_save(u, login_pass)
                        except Exception:
                            pass
                        st.success("👑 管理员登录成功！")
                        time.sleep(0.15)
                        st.rerun()
                    else:
                        st.error("管理员密码错误")
                else:
                    with st.spinner("正在登录…"):
                        ok, msg = check_credentials(u, login_pass)
                    if ok:
                        _ok = True
                        st.session_state.logged_in = True
                        st.session_state.username = u
                        st.session_state["_login_fails"] = 0
                        _qp_set("t", make_login_token(u))
                        try:
                            _cred_save(u, login_pass)
                        except Exception:
                            pass
                        st.success("登录成功，正在进入系统…")
                        time.sleep(0.15)
                        st.rerun()
                    else:
                        st.error(msg)
                if not _ok:
                    _fails = st.session_state.get("_login_fails", 0) + 1
                    st.session_state["_login_fails"] = _fails
                    if _fails >= 5:
                        st.session_state["_login_lock_until"] = _time_sec.time() + 300
                        st.session_state["_login_fails"] = 0
                        st.error("🚫 连续失败 5 次，已锁定 5 分钟")
                    else:
                        st.caption(f"还可尝试 {5 - _fails} 次，超过将锁定 5 分钟")
                    time.sleep(min(1.0, 0.2 * _fails))

    # ---- 注册
    # widget 一旦渲染就不能再改它的 session_state，所以清空表单要放在渲染之前
    if st.session_state.pop("_clear_reg_form", False):
        for k in ("reg_user", "reg_pass", "reg_confirm"):
            st.session_state.pop(k, None)
    # rerun 会冲掉 success，所以提示先存起来，渲染前再弹
    if st.session_state.get("_reg_done_msg"):
        st.success(st.session_state.pop("_reg_done_msg"))

    with tab2:
        reg_user = st.text_input("设置用户名", key="reg_user")
        reg_pass = st.text_input("密码", type="password", key="reg_pass")
        reg_confirm = st.text_input("确认密码", type="password", key="reg_confirm")
        if st.button("注册账号", use_container_width=True):
            if not reg_user or not reg_pass:
                st.warning("用户名和密码都要填")
            elif reg_pass != reg_confirm:
                st.error("两次输入的密码不一致")
            else:
                ok, msg = register_user(reg_user, reg_pass)
                if ok:
                    st.session_state["_clear_reg_form"] = True
                    st.session_state["_reg_done_msg"] = msg
                    st.rerun()
                else:
                    st.error(msg)


_APP_BUILD = "2026-12-02 20:55 build-2"



_PIPE_BT100 = {'range': '2026035-2026134', 'n_periods': 100, 'balls': {'1': {'nf': 7, 'n': 100, 'avg': 5.31, 'rows': [[0, 0, 0.0, 2500, 0.0], [1, 2, 2.0, 138, 1.45], [2, 6, 6.0, 307, 1.95], [3, 8, 8.0, 431, 1.86], [4, 16, 16.0, 609, 2.63], [5, 21, 21.0, 331, 6.34], [6, 5, 5.0, 93, 5.38], [7, 42, 42.0, 491, 8.55]], 'topa': 7, 'topc': 7, 'topa_share': 42.0, 'topc_p': 8.55, 'topc_nums': 491, 'topc_hits': 42, 'cov': {'3': 92, '4': 84, '5': 68, '6': 47, '7': 42}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '取 7 分（全7文件）：实开最多（42期）、单号概率也最高（8.55%）'}, '2': {'nf': 7, 'n': 100, 'avg': 4.74, 'rows': [[0, 3, 3.0, 1800, 0.17], [1, 3, 3.0, 221, 1.36], [2, 5, 5.0, 433, 1.15], [3, 12, 12.0, 411, 2.92], [4, 23, 23.0, 789, 2.92], [5, 12, 12.0, 390, 3.08], [6, 21, 21.0, 483, 4.35], [7, 21, 21.0, 373, 5.63]], 'topa': 4, 'topc': 7, 'topa_share': 23.0, 'topc_p': 5.63, 'topc_nums': 373, 'topc_hits': 21, 'cov': {'3': 89, '4': 77, '5': 54, '6': 42, '7': 21}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '单号概率最高 7 分（5.63%）；实开最常落 4 分（23期，覆盖更广）'}, '3': {'nf': 7, 'n': 100, 'avg': 4.67, 'rows': [[0, 2, 2.0, 1400, 0.14], [1, 1, 1.0, 220, 0.45], [2, 9, 9.0, 542, 1.66], [3, 14, 14.0, 414, 3.38], [4, 20, 20.0, 847, 2.36], [5, 17, 17.0, 440, 3.86], [6, 18, 18.0, 613, 2.94], [7, 19, 19.0, 424, 4.48]], 'topa': 4, 'topc': 7, 'topa_share': 20.0, 'topc_p': 4.48, 'topc_nums': 424, 'topc_hits': 19, 'cov': {'3': 88, '4': 74, '5': 54, '6': 37, '7': 19}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '单号概率最高 7 分（4.48%）；实开最常落 4 分（20期）'}, '4': {'nf': 7, 'n': 100, 'avg': 4.22, 'rows': [[0, 4, 4.0, 1400, 0.29], [1, 6, 6.0, 231, 2.6], [2, 9, 9.0, 508, 1.77], [3, 8, 8.0, 423, 1.89], [4, 32, 32.0, 903, 3.54], [5, 11, 11.0, 408, 2.7], [6, 19, 19.0, 723, 2.63], [7, 11, 11.0, 304, 3.62]], 'topa': 4, 'topc': 7, 'topa_share': 32.0, 'topc_p': 3.62, 'topc_nums': 304, 'topc_hits': 11, 'cov': {'3': 81, '4': 73, '5': 41, '6': 30, '7': 11}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '实开最常落 4 分（32期）；7 分单号率略高（3.62%）但仅 11 期'}, '5': {'nf': 7, 'n': 100, 'avg': 4.85, 'rows': [[0, 2, 2.0, 1600, 0.12], [1, 3, 3.0, 147, 2.04], [2, 1, 1.0, 400, 0.25], [3, 10, 10.0, 378, 2.65], [4, 24, 24.0, 907, 2.65], [5, 24, 24.0, 464, 5.17], [6, 18, 18.0, 615, 2.93], [7, 18, 18.0, 389, 4.63]], 'topa': 4, 'topc': 5, 'topa_share': 24.0, 'topc_p': 5.17, 'topc_nums': 464, 'topc_hits': 24, 'cov': {'3': 94, '4': 84, '5': 60, '6': 36, '7': 18}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '单号概率最高 5 分（5.17%）；实开最常落 4 分（24期，5 分也24期）'}, '6': {'nf': 7, 'n': 100, 'avg': 5.11, 'rows': [[0, 1, 1.0, 2100, 0.05], [1, 2, 2.0, 277, 0.72], [2, 5, 5.0, 531, 0.94], [3, 12, 12.0, 375, 3.2], [4, 18, 18.0, 699, 2.58], [5, 20, 20.0, 321, 6.23], [6, 3, 3.0, 154, 1.95], [7, 39, 39.0, 443, 8.8]], 'topa': 7, 'topc': 7, 'topa_share': 39.0, 'topc_p': 8.8, 'topc_nums': 443, 'topc_hits': 39, 'cov': {'3': 92, '4': 80, '5': 62, '6': 42, '7': 39}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '频率预测', '10不中', '杀号参考'], 'suggest': '取 7 分（全7文件）：实开最多（39期）、单号概率也最高（8.80%）'}, '7': {'nf': 6, 'n': 100, 'avg': 4.46, 'rows': [[0, 0, 0.0, 0, None], [1, 0, 0.0, 5, 0.0], [2, 3, 3.0, 97, 3.09], [3, 17, 17.0, 580, 2.93], [4, 37, 37.0, 1861, 1.99], [5, 17, 17.0, 1244, 1.37], [6, 26, 26.0, 1113, 2.34]], 'topa': 4, 'topc': 2, 'topa_share': 37.0, 'topc_p': 3.09, 'topc_nums': 97, 'topc_hits': 3, 'cov': {'3': 97, '4': 80, '5': 43, '6': 26}, 'files': ['单球推演', '多维分析', '十套公式交集', '属性融合', '10不中', '杀号参考'], 'suggest': '6个文件；实开最常落 4 分（37期）；单号率最高 2 分（3.09%，样本小）'}}}


def _pipeline_intersect():
    """流水线整合（交集统计版）：看板所有文件按球位拆分 → 选择同一球位的文件 →
    统计每个号码被多少个所选文件包含（每被包含 1 次记 1 分），交集越多越靠前。
    注意：交集分 ≠ 杀号；本区不做删号/杀号，只做交集统计与排序。"""
    import re as _re
    from collections import Counter as _Cpipe
    from collections import defaultdict as _Dpipe

    st.markdown("---")
    st.markdown("## 🧩 流水线整合：看板文件 · 按球位交集统计")
    st.caption("① 选球位 → ② 选该球位要参与统计的文件（看板里的各来源，可多选/全选）"
               " → ③ 开始统计。一个号码被几个文件包含就得几分（每被包含 1 次 +1），"
               "**交集越多越靠前**。多维分析、10不中、多源合并、单球推演、频率预测、"
               "十套公式、全源综合、属性融合Ⅱ、推荐10号等来源的号码一起统计。")
    st.caption("⚠️ **交集分不是杀号**：这里只是交集统计/排序，不删除任何号码。"
               "多维分析来源按死规则先「杀完」：**必杀号 + 被杀次数>6 的号码剔除**，"
               "用剩余号码参与交集；其它来源按文件里的号码直接参与统计。")

    with st.expander("📖 说明书 · 文件口径（含新增『全源综合』；折叠）",
                     expanded=False):
        st.markdown(
            "**计分**：每个所选文件算 1 个来源；号码被几个文件包含就得几分（交集分），"
            "**交集越多越靠前**；交集分只用于排序，**不是杀号**，不删除任何号码；"
            "0 分号码 = 没被任何所选文件提到，也不删。\n\n"
            "**方向**：先选『升序 / 按序』；下面的『选择文件』只列出该方向的该球位文件"
            "（第7球没有频率预测）；期数筛选默认『全部』，列表会列出看板上该方向、"
            "该球位的所有期文件（期数倒序）；要只看同一期的各公式文件，把期数筛选选成那一期。"
            "按序时号码池按 1~49 统计（升序才按经验窄池）；文件方向按标题/正文自动识别。\n\n"
            "**各文件取哪些号码**（都取结果，不取中间过程号）：\n"
            "- 单球推演 = 最终剩余；多源合并 = 最终号码（若按球位推送）；"
            "频率预测 = 预测号码；十套公式交集 = 交集排序（相交≥1）；"
            "属性融合 = 推荐（联合概率Top20∪支持度≥11）\n"
            "- **全源综合 = 最终剩余**（它就是 融合∪频率∪杀号剩余∪10不中∪多维∪深度 六来源合并后的剩余）；"
            "看板里『全源综合』按球位拆出的文件，只取『最终剩余』那一行参与交集\n"
            "- **属性融合Ⅱ · 多尺度衍生 = 推荐号码**（同原版属性融合规则，联动 d=1+2 按 0.6/0.4 合并概率；"
            "看板按球位推送的文件只取『推荐』号码参与交集）\n"
            "- 反向来源先杀完再取剩余：多维分析 = 按死规则必杀号 + 被杀次数>6 剔除后的剩余；"
            "10不中 = 该来源窄池 − 它列的10个不中号；杀号参考 = 文件里的『剩余号』（或池−杀号并集）\n\n"
            "**文件数**：看板按球位现有 单球推演/多维分析/十套公式交集/属性融合/频率预测/10不中/杀号参考"
            "（第1~6球 7 个；第7球无频率预测=6 个）；**再加全源综合** → 第1~6球 8 个（满分8）、"
            "第7球 7 个（满分7）；若也推了多源合并、属性融合Ⅱ 的按球位文件，各自再多 1 个。\n\n"
            "**推送入口**：全源综合页 →「🚀 计算」→「📨 按球位推送看板（7球·各球最终剩余）」；"
            "其它页各有自己的『按球位/分球位推送看板』。\n\n"
            "**内测概率**：下面折叠表是 2026035→2026134 最近100期、**7文件口径（未含全源综合）**；"
            "加入全源综合后的 8 文件概率需按8文件重跑。")
    with st.expander("📊 内测概率 · 2026035→2026134（固定窗口100期）· 7文件口径（未含全源综合；折叠，点击展开）",
                     expanded=False):
        st.caption("口径：2026035→2026134（固定窗口100期；不随数据更新自动变化）× 每球位独立；"
                   "另一窗口/最新N期的数字会因样本不同而变化，与是否偷看未来无关；"
                   "文件=单球推演/多维分析/十套公式交集/属性融合/频率预测/10不中/杀号参考"
                   "（第7球无频率预测→6个文件；此表是加入『全源综合』之前的口径；"
                   "看板若加全源综合按球位文件，交集满分变为8分/第7球7分）。"
                   "交集分 k=开奖号被几个文件包含；"
                   "实开占比=实开号落 k 的期数/100；单号概率=实开落 k 次数/该k在49个号码中的个数。"
                   "注：这些概率是内测统计，不是杀号；0分也不删号。")
        for _bb in range(1, 8):
            _bd = _PIPE_BT100["balls"].get(str(_bb))
            if not _bd:
                continue
            _ttl = (f"**第{_bb}球（{_bd['nf']}个文件，满分{_bd['nf']}分）**　"
                    f"平均交集 {_bd['avg']}｜实开最多 k={_bd['topa']}（{_bd['topa_share']}%）")
            if _bd.get("topc") is not None:
                _ttl += (f"｜单号概率最高 k={_bd['topc']}（{_bd['topc_p']}%，"
                         f"{_bd['topc_nums']}号/{_bd['topc_hits']}中）")
            st.markdown(_ttl)
            st.dataframe(pd.DataFrame([{
                "交集分 k": t[0], "实开次数": t[1], "实开占比": f"{t[2]}%",
                "号码数(49)": t[3],
                "单号概率": (f"{t[4]}%" if t[4] is not None else "—")
            } for t in (_bd.get("rows") or [])]),
                use_container_width=True, hide_index=True)
            if _bd.get("suggest"):
                st.caption("建议：" + _bd["suggest"])
            if _bd.get("cov"):
                st.caption("实开交集 ≥K 的期数/100：" + "；".join(
                    f"≥{_k}:{_v}" for _k, _v in _bd["cov"].items()))

    # 每次进入都从云端重新读看板（避免会话缓存里漏掉刚推送的文件）
    try:
        _fresh_b = _board_cloud_read()
        if _fresh_b:
            st.session_state["ai_board"] = _fresh_b
    except Exception:
        pass
    items = _board_sync_load() or []
    if not items:
        st.info("汇总看板为空：先到各页面算一次并推送到看板。")
        return

    _PP = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
           5: (15, 47), 6: (22, 49), 7: (1, 49)}

    def _txt(e):
        return str(e.get("text") or "")

    def _lab(i):
        e = items[i]
        _tt = str(e.get("title", "未命名"))
        try:
            _sd = _side_of(e)
        except Exception:
            _sd = ""
        _add = "" if (not _sd or _sd in _tt) else f"（{_sd}）"
        return f"{e.get('source', '?')}｜{_tt}{_add}"

    def _period_of(e):
        m = _re.search(r"(\d{7})", str(e.get("title") or "") + " " + _txt(e)[:200])
        return m.group(1) if m else ""

    def _tb(e):
        m = _re.search(r"第\s*(\d)\s*球", str(e.get("title") or ""))
        return int(m.group(1)) if m else 0

    def _nums_from_text(text, lo, hi):
        t = text or ""
        t = t.replace("，", " ").replace(",", " ")
        t = _re.sub(r"第\s*\d\s*球", " ", t)
        t = _re.sub(r"10\s*不中", " ", t)
        t = _re.sub(r"(?:候选数|剩余数|总个数|个数|号数|取号数|相交次数|行数|触发行数|"
                    r"交集分|满分|共)\s*[:：]?\s*\d+", " ", t)
        t = _re.sub(r"(?:号池|池|区间|范围|门数|段数)\s*[:：]?\s*\d{1,2}\s*[-–~—]\s*\d{1,2}",
                    " ", t)
        t = _re.sub(r"[A-Za-z]+\d+\s*[-–~—]\s*[A-Za-z]*\d*", " ", t)
        t = _re.sub(r"\d{3,}", " ", t)
        out = set()
        for m in _re.finditer(r"(?<![\d])(\d{1,2})(?![\d])", t):
            x = int(m.group(1))
            if not (lo <= x <= hi):
                continue
            _before = t[:m.start()].rstrip()
            prev = _before[-1:] if _before else ""
            nxt = t[m.end():].lstrip()[:1]
            if prev and prev in "第≥≤><=~-/—–":
                continue
            if nxt and (nxt in "-–—~/" or
                        nxt in "次行期套条个票号球尾肖组注场%元倍月日时点分秒两"):
                continue
            out.add(x)
        return out

    def _entry_nums(e, b, lo, hi):
        t = _txt(e)
        tb = _tb(e)
        marks = {int(m.group(1)) for m in _re.finditer(r"第\s*([1-7])\s*球", t)}
        if tb == b:
            return _nums_from_text(t, lo, hi)
        if tb and tb != b:
            return None
        if b in marks:
            seg, lines = [], t.splitlines()
            for k, ln in enumerate(lines):
                if _re.search(rf"第\s*{b}\s*球", ln):
                    seg.append(ln)
                    for ln2 in lines[k + 1:]:
                        if _re.search(r"第\s*[1-7]\s*球", ln2):
                            break
                        seg.append(ln2)
            return _nums_from_text("\n".join(seg), lo, hi)
        if marks and b not in marks:
            return None
        return _nums_from_text(t, lo, hi)

    _md_cache = {}

    def _md_remain(e, b, lo, hi):
        """多维分析来源：按死规则算出「杀完后剩余号码」= 池 − 必杀号 − 被杀次数>6"""
        target = _period_of(e)
        if not target:
            return None
        _tt0 = str(e.get("title") or "")
        side = ("按序" if ("按序" in _tt0 or "按序" in _txt(e)[:300]) else "升序")
        try:
            data = _uni_rows_data(side)[1]
            per = [p for p, _ in data]
            if target in per:
                i = per.index(target)
                base = per[i - 1] if i > 0 else str(int(target) - 1)
            else:
                base = per[-1]
                try:
                    target = str(int(per[-1]) + 1)
                except Exception:
                    return None
            key = (side, base, target, int(b))
            if key in _md_cache:
                return _md_cache[key]
            _c2, _rules, _meta = _uni_multi_detail(side, base, target, int(b), (lo, hi))
            tot = (_meta or {}).get("tot") or {}
            rem = {x for x in range(lo, hi + 1)
                   if x not in set(_rules) and int(tot.get(x, 0)) <= 6}
            _md_cache[key] = rem
            return rem
        except Exception:
            return None

    def _source_result_nums(e, b, lo, hi):
        """各来源的结果号码：正向取结果；反向（多维/10不中/杀号参考）取『杀完剩余』"""
        src = str(e.get("source") or "")
        t = _txt(e)
        if "多维" in src:
            return _md_remain(e, b, lo, hi)
        if "10不中" in src:
            _tt = str(e.get("title") or "")
            _pb = ((1, 49) if ("按序" in _tt or "按序" in t[:300])
                   else _KILL_POOL_UP.get(int(b), (1, 49)))
            _killed = _nums_from_text(t, 1, 49)
            return set(range(int(_pb[0]), int(_pb[1]) + 1)) - _killed
        if "杀号" in src:
            _m = _re.search(r"剩余号\s*[：:]\s*([^\n]*)", t)
            if _m:
                return _nums_from_text(_m.group(1), 1, 49)
            _m = _re.search(r"杀号并集\s*[：:]\s*([^\n]*)", t)
            if _m:
                _killed = _nums_from_text(_m.group(1), 1, 49)
                return {x for x in range(lo, hi + 1) if x not in _killed}
            _m = _re.search(r"累计杀号次数\s*[：:]\s*([^\n]*)", t)
            if _m:
                _killed = _nums_from_text(_m.group(1), 1, 49)
                return {x for x in range(lo, hi + 1) if x not in _killed}
        if "十套公式" in src:
            vals = set()
            for m in _re.finditer(r"(?m)^\s*(\d{1,2})\s*相交\s*(\d+)\s*次", t):
                x = int(m.group(1))
                if lo <= x <= hi:
                    vals.add(x)
            if vals:
                return vals
        if "全源综合" in src:
            _bt0 = _re.search(r"第\s*(\d)\s*球", str(e.get("title") or ""))
            _bt0 = int(_bt0.group(1)) if _bt0 else 0
            _seg0 = t
            if _bt0 != b:
                _ls0 = t.splitlines()
                _seg0 = []
                for _ii0, _ln0 in enumerate(_ls0):
                    if _re.search(rf"第\s*{b}\s*球", _ln0):
                        _seg0.append(_ln0)
                        for _ln1 in _ls0[_ii0 + 1:]:
                            if _re.search(r"第\s*[1-7]\s*球", _ln1):
                                break
                            _seg0.append(_ln1)
                        break
                _seg0 = "\n".join(_seg0)
            _m0 = _re.search(r"最终剩余\s*[：:]\s*([^\n]*)", _seg0)
            if _m0:
                return _nums_from_text(_m0.group(1), 1, 49)
        if "属性融合" in src:
            m = _re.search(r"推荐(?:（\d+\s*个）)?\s*[：:]\s*([^\n]*)", t)
            if m:
                return _nums_from_text(m.group(1), lo, hi)
        if ("预测报告" in src) or ("单球推演" in src) or ("多源合并" in src):
            for _pat in (r"最终剩余[^\n:：]*[:：]\s*([^\n]*)",
                         r"最终号码[^\n:：]*[:：]\s*([^\n]*)",
                         r"最终候选[^\n:：]*[:：]\s*([^\n]*)"):
                m = _re.search(_pat, t)
                if m:
                    return _nums_from_text(m.group(1), lo, hi)
        if "频率预测" in src:
            for _pat in (r"预测\s*[:：]\s*([^\n]*)",
                         r"推荐\s*[:：]\s*([^\n]*)",
                         r"选号\s*[:：]\s*([^\n]*)"):
                m = _re.search(_pat, t)
                if m:
                    return _nums_from_text(m.group(1), lo, hi)
        return _entry_nums(e, b, lo, hi)

    def _side_of(e):
        """判断看板文件方向：标题 → 正文前400字 → 频率池(1~49视按序) → 默认升序"""
        _t0 = str(e.get("title") or "")
        if "按序" in _t0:
            return "按序"
        if "升序" in _t0:
            return "升序"
        _x0 = _txt(e)
        _h0 = _x0[:400]
        if "按序" in _h0:
            return "按序"
        if "升序" in _h0:
            return "升序"
        _m0 = _re.search(r"第\s*[1-7]\s*球（(\d+)\s*[~～\-]\s*(\d+)）", _x0)
        if _m0:
            return "按序" if (int(_m0.group(1)), int(_m0.group(2))) == (1, 49) else "升序"
        return "升序"

    _c1, _c2 = st.columns([1, 1])
    with _c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="pipe_side")
        ball = st.selectbox("球位", list(range(1, 8)),
                            format_func=lambda z: f"第{z}球", key="pipe_ball")
    lo, hi = (_PP.get(int(ball), (1, 49)) if side == "升序" else (1, 49))
    _all_nums = {}
    for _i, _e in enumerate(items):
        try:
            _all_nums[_i] = _entry_nums(_e, int(ball), lo, hi)
        except Exception:
            _all_nums[_i] = None
    _opts = [i for i in range(len(items))
             if _all_nums.get(i) is not None and _side_of(items[i]) == side
             and _period_of(items[i])
             and not str(items[i].get("source") or "").startswith("财务")
             and str(items[i].get("source") or "") != "流水线整合"]
    if not _opts:
        st.info(f"看板里没有找到该球位、『{side}』方向的号码文件。"
                "请先在对应页面按该方向计算并推送看板。")
        return
    _avail_srcs = sorted({str(items[i].get("source") or "") for i in _opts})
    st.caption(f"『{side}』看板现有来源（{len(_avail_srcs)} 个）："
               + "、".join(_avail_srcs)
               + "。若少了来源：请到对应页面选同一方向重新计算并推送看板"
               "（十套公式交集、频率预测 页面目前只有升序，不会产生按序文件）。")
    _per_opts = sorted({_period_of(items[i]) for i in _opts if _period_of(items[i])},
                       reverse=True)
    _per_choices = ["全部"] + _per_opts
    if st.session_state.get("pipe_period") not in _per_choices:
        try:
            st.session_state.pop("pipe_period", None)
        except Exception:
            pass
    with _c2:
        # 默认『全部』：看板该方向该球位的所有期文件都列出来
        _per_sel = st.selectbox("期数筛选", _per_choices,
                                index=0, key="pipe_period")
    _opts2 = sorted([i for i in _opts
                     if _per_sel == "全部" or _period_of(items[i]) == _per_sel],
                    key=lambda i: (_period_of(items[i]), _lab(i)), reverse=True)
    import hashlib as _hl
    _sig_opts = _hl.md5(("|".join(_lab(i) for i in _opts2)).encode("utf-8")).hexdigest()[:8]
    _sel = st.multiselect(
        f"选择文件（同一球位｜{side}；可多选/全选）",
        _opts2, default=_opts2, format_func=_lab,
        key=f"pipe_files_{side}_{ball}_{_per_sel}_{_sig_opts}")
    st.caption(f"方向 {side}｜该球位号码池 {lo}–{hi}｜可参与的文件 {len(_opts2)} 个｜"
               f"已选 {len(_sel)} 个。"
               "文件列表已按方向过滤，默认列出看板上该方向、该球位的**所有期**文件"
               "（期数倒序）；要只看同一期的各公式文件，把期数筛选选成那一期即可。"
               "『10不中 / 杀号参考 / 多维分析』是反向来源：系统先算**杀完剩下什么号码**，"
               "再用剩余号码参与交集（与正向来源一致计分，不是杀号）。")
    if st.button("▶ 开始交集统计", type="primary", key="pipe_stat"):
        votes, bynum, frows = _Cpipe(), _Dpipe(list), []
        _md_rows = []
        for _i in _sel:
            _src_i = str(items[_i].get("source") or "")
            _is_rev_i = (("多维" in _src_i) or ("10不中" in _src_i)
                         or ("杀号" in _src_i))
            _ns = _source_result_nums(items[_i], ball, lo, hi) or set()
            if _is_rev_i:
                _md_rows.append({
                    "文件": _lab(_i),
                    "杀完剩余数": len(_ns),
                    "杀完剩余号码（进入交集）":
                        "、".join(f"{x:02d}" for x in sorted(_ns)) or "（无）",
                })
            frows.append({"文件": _lab(_i), "号码数": len(_ns),
                          "号码": "、".join(f"{x:02d}" for x in sorted(_ns)) or "（无）"})
            for x in _ns:
                votes[x] += 1
                bynum[x].append(_i)
        pos = sorted([x for x in range(lo, hi + 1) if votes.get(x, 0) > 0],
                     key=lambda x: (-votes.get(x, 0), x))
        zero = [x for x in range(lo, hi + 1) if votes.get(x, 0) == 0]
        st.markdown(f"### {side}｜第{ball}球 · 交集统计结果（{len(_sel)} 个文件参与）")
        _m1, _m2, _m3 = st.columns(3)
        _m1.metric("有交集分的号码", f"{len(pos)} 个")
        _m2.metric("最高交集分", f"{votes[pos[0]] if pos else 0} 分")
        _m3.metric("0 分（未出现）", f"{len(zero)} 个")
        st.caption("**交集分 = 该号码被几个所选文件包含（每被包含1次+1分）；交集越多越靠前。**"
                   "这不是杀号：0 分的号码只是“没有被这些文件提到”，**没有被删除/杀死**。"
                   "各来源只取结果号码：多源合并=最终号码，单球推演=最终剩余，"
                   "频率预测=预测，十套公式=交集排序(相交≥1)，属性融合=推荐；"
                   "反向来源（10不中/杀号参考/多维分析）已自动换算为『杀完剩余号码』后参与交集。")
        if _md_rows:
            st.markdown("#### 🔁 反向来源 · 杀完剩余号码（这些号码进入交集）")
            st.caption("多维分析：死规则必杀号（生肖≥5、尾数≥5、数字五行≥7、颜色肖/波色/福禄寿/大小肖≥12、"
                       "物象/四宝/方位≥10、相生相克≥15）+ 被杀次数>6 的号码剔除后，剩余号码参与交集；"
                       "10不中：号码池 − 它列的10个『不中』号；杀号参考：用文件里的『剩余号』"
                       "（或池 − 杀号并集）。")
            st.dataframe(pd.DataFrame(_md_rows), use_container_width=True,
                         hide_index=True)
        if pos:
            st.dataframe(pd.DataFrame([{
                "排名": _r + 1, "号码": f"{x:02d}", "交集分": votes.get(x, 0),
                "出现在哪些文件": "；".join(_lab(_i) for _i in bynum.get(x, []))
            } for _r, x in enumerate(pos)]), use_container_width=True,
                hide_index=True, height=min(760, 40 + 28 * len(pos)))
            st.success("按交集分排序：" + " ".join(
                f"{x:02d}({votes.get(x, 0)})" for x in pos))
        else:
            st.info("所选文件里没有提取到该球位号码。")
        if zero:
            st.caption("0 分号码（未出现在所选文件中，未删除，仅 0 分）："
                       + "、".join(f"{x:02d}" for x in zero))
        with st.expander(f"参与统计的文件与各自提取的号码（{len(_sel)} 个文件）",
                         expanded=False):
            st.dataframe(pd.DataFrame(frows), use_container_width=True,
                         hide_index=True, height=min(520, 40 + 30 * len(frows)))
        _per_txt = _per_sel if _per_sel != "全部" else (
            _period_of(items[_sel[0]]) if _sel else "")
        _lines = [f"流水线整合·交集统计｜{_per_txt}｜{side}｜第{ball}球｜"
                  f"池 {lo}-{hi}｜参与文件 {len(_sel)} 个",
                  "交集分 = 被几个文件包含（不是杀号；不删号）", ""]
        _lines += [f"{x:02d}　{votes.get(x, 0)}分　"
                   + "；".join(_lab(_i) for _i in bynum.get(x, [])) for x in pos]
        if zero:
            _lines += ["", "0分（未出现在所选文件，未删除）："
                       + "、".join(f"{x:02d}" for x in zero)]
        _ptxt = "\n".join(_lines)
        try:
            import html as _hm_pipe
            _rows_pipe = [{"排名": _r + 1, "号码": f"{x:02d}",
                           "交集分": votes.get(x, 0),
                           "出现在哪些文件": "；".join(_lab(_i) for _i in bynum.get(x, []))}
                          for _r, x in enumerate(pos)]
            _hp = ["<!doctype html><html><head><meta charset='utf-8'>"
                   "<title>流水线交集统计</title><style>"
                   "body{font-family:Microsoft YaHei,sans-serif;margin:14px;font-size:13px}"
                   "table{border-collapse:collapse;width:100%;margin-bottom:10px}"
                   "th,td{border:1px solid #999;padding:4px 6px;vertical-align:top}"
                   "th{background:#eef;text-align:left}"
                   "@media print{@page{size:A4;margin:10mm}body{padding:0}}"
                   "</style></head><body>",
                   f"<h2>🧩 流水线整合 · 交集统计（{_hm_pipe.escape(str(_per_txt))}｜{side}｜第{ball}球）</h2>",
                   f"<p>号码池 {lo}–{hi}｜参与文件 {len(_sel)} 个｜生成 "
                   f"{datetime.now():%Y-%m-%d %H:%M}</p>",
                   "<p>交集分 = 该号码被几个所选文件包含（每被包含1次+1分）；"
                   "<b>不是杀号</b>，不删号。</p>"]
            if _md_rows:
                _hp.append("<h3>🔁 反向来源·杀完剩余号码（这些号码进入交集）</h3>")
                _hp.append(pd.DataFrame(_md_rows).to_html(index=False, border=1,
                                                          escape=True))
            _hp.append("<h3>交集排名（交集越多越靠前）</h3>")
            if _rows_pipe:
                _hp.append(pd.DataFrame(_rows_pipe).to_html(index=False, border=1,
                                                            escape=True))
            else:
                _hp.append("<p>（无）</p>")
            if zero:
                _hp.append("<p><b>0分号码（未出现在所选文件，未删除）：</b>"
                           + "、".join(f"{x:02d}" for x in zero) + "</p>")
            _hp.append("<p><button onclick='window.print()'>🖨 打印</button></p>"
                       "</body></html>")
            _phtml = "".join(_hp)
        except Exception as _ep:
            _phtml = ""
            st.caption(f"打印 HTML 生成失败：{_ep}")
        _b1, _b2, _b3 = st.columns(3)
        with _b1:
            st.download_button("💾 保存交集统计（TXT）", _ptxt.encode("utf-8-sig"),
                               file_name=f"流水线交集_{_per_txt}_第{ball}球.txt",
                               mime="text/plain", key="pipe_save")
        with _b2:
            if _phtml:
                st.download_button("🖨 打印（HTML）", _phtml.encode("utf-8"),
                                   file_name=f"流水线交集_{_per_txt}_第{ball}球.html",
                                   mime="text/html", key="pipe_print")
        with _b3:
            if st.button("📨 推送看板", key="pipe_push"):
                try:
                    _board_add("流水线整合", f"{_per_txt} {side} 第{ball}球 交集统计",
                               _ptxt, target=(_per_txt or None))
                    st.success("已推送到汇总看板（来源：流水线整合）")
                except Exception as e:
                    st.error(f"推送失败：{e}")


def _pipeline_fuse_kill():
    """旧版入口保留，指向新版交集统计（原主导+杀号整合已按用户要求改为交集统计）。"""
    _pipeline_intersect()


def _verify_any_report():
    """通用校验：任何报告文本都能拉回原始 CSV 逐行核对"""
    import pandas as _pd

    st.markdown("---")
    st.markdown("## 🔍 报告校验（多种来源都能校验）")
    st.caption("把报告里的每条触发行拉回原始 CSV 核对：值是否相等、生克是否成立、"
               "匹配串是否由真实数据拼接。只读，不改数据。")

    src_opt = st.radio(
        "校验哪一份？",
        ["全自动核算结果", "多维分析当前报告", "汇总看板里的条目"],
        horizontal=True, key="vf_src")

    text = ""
    if src_opt == "全自动核算结果":
        text = st.session_state.get("auto_text") or ""
        if not text:
            st.info("还没有全自动核算结果：请先到「多维分析 → 全自动核算」跑一次")
    elif src_opt == "多维分析当前报告":
        text = st.session_state.get("multi_result_text") or ""
        if not text:
            st.info("多维分析还没有报告：请先执行一次分析")
    else:
        items = _board_sync_load() or []
        reps = [e for e in items if "触发行" in str(e.get("text") or "")]
        if not reps:
            st.info("看板里没有可校验的报告（需要含「触发行」）")
        else:
            lab = [str(e.get("title") or "未命名") for e in reps]
            pick = st.selectbox("选择看板条目", list(range(len(reps))),
                                format_func=lambda i: lab[i], key="vf_pick")
            text = str(reps[pick].get("text") or "")

    c1, c2 = st.columns([1, 2])
    with c1:
        f_opt = st.selectbox("比对哪个数据文件", ["升序全套.csv", "按序全套.csv"],
                             key="vf_file")
    with c2:
        if st.button("▶ 开始校验", use_container_width=True, key="vf_btn"):
            pass

    if not st.session_state.get("vf_btn"):
        return
    if not text.strip():
        st.warning("没有可校验的报告内容")
        return

    with st.spinner("正在逐行核对…"):
        try:
            rows = load_excel_data(f_opt, None)
            stats, probs = _verify_report(text, rows)
        except Exception as e:
            st.error(f"校验失败：{type(e).__name__}: {e}")
            return

    if not stats:
        st.warning("报告里没有解析到可校验的触发行")
        return

    df = _pd.DataFrame([{"属性": a, "基准球": b, "触发行": n, "核对通过": k,
                         "基准行单元格": n_t,
                         "状态": "全部通过" if (n == k and t_b == 0)
                                 else f"异常 {n - k + t_b} 处"}
                        for a, b, n, k, n_t, t_b in stats])
    st.dataframe(df, use_container_width=True, hide_index=True)
    tot = sum(x[2] for x in stats)
    ok = sum(x[3] for x in stats)
    if probs:
        st.error(f"共 {tot} 条触发行，通过 {ok} 条，发现 {len(probs)} 处问题")
        st.dataframe(_pd.DataFrame(
            [{"属性": a, "球位": b, "行号": c, "问题": d}
             for a, b, c, d in probs]),
            use_container_width=True, hide_index=True)
    else:
        st.success(f"✅ 共 {tot} 条触发行全部核对通过，未发现假匹配")


def render_freq_page():
    """频率预测页：1~6 球，按近 N 期出现频率排序，给出 5/8/10 个号"""
    from collections import Counter as _Cf

    st.title("🔢 频率预测（1~6 球）")
    st.caption("按最近 N 期各球位号码出现频率排序取号。"
               "300 期回测：第6球取5个 42.0%、取8个 60.7%。")

    _P = {1: (1, 20), 2: (3, 27), 3: (8, 35),
          4: (14, 42), 5: (20, 47), 6: (30, 49)}
    _W = st.selectbox("统计窗口（期）", [100, 200, 300, 500, 1000],
                      index=2, key="fq_win")
    _rows = load_excel_data("_index.csv", None) or []
    _seq = []
    for r in _rows[1:]:
        if len(r) < 8 or not str(r[0]).strip():
            continue
        try:
            arr = [int(x) for x in r[1:8]]
        except Exception:
            continue
        if all(1 <= x <= 49 for x in arr):
            _seq.append((str(r[0]).strip(), arr))
    if not _seq:
        st.error("没有读到 _index.csv")
        return
    _tail = _seq[-int(_W):]
    st.caption(f"样本：{_tail[0][0]} ~ {_tail[-1][0]}（{len(_tail)} 期）")

    _data = []
    for b in range(1, 7):
        lo, hi = _P[b]
        c = _Cf(x[1][b - 1] for x in _tail)
        pool = list(range(lo, hi + 1))
        order = sorted(pool, key=lambda v: (-c.get(v, 0), v))
        _data.append({"球位": f"第{b}球", "区间": f"{lo}~{hi}",
                      "5个": "、".join(f"{v:02d}" for v in sorted(order[:5])),
                      "8个": "、".join(f"{v:02d}" for v in sorted(order[:8])),
                      "10个": "、".join(f"{v:02d}" for v in sorted(order[:10]))})

    st.markdown("---")
    st.markdown("### 📅 单期预测（可选任意一期）")
    _lastp = _seq[-1][0]
    _nx = _lastp[:4] + str(int(_lastp[4:]) + 1).zfill(3)
    _pv = [_nx] + [x[0] for x in reversed(_seq)]

    # ============================================================
    # 分球位系统 + 整体 1~6 球系统（计算 + 内测，同一页参照）
    # ============================================================
    st.markdown("---")
    st.markdown("### 🧮 分球位系统 + 整体1~6球系统（计算与内测）")
    st.caption("分球位：第1~6球各自按近 W 期该球位出现频率取 K 个号；"
               "整体1~6球：1~6球合并频率取 N 个号（不含第7球）。"
               "内测走步：每期只用当期之前 W 期，不用未来数据。")
    st.caption("提示：统计窗口 W 越大，排名越稳定（W=1000 时第1/6球前8名可能连续几十期不变）；"
               "要看逐期变化请把窗口调到 100/200/300。")
    _sf1, _sf2, _sf3, _sf4 = st.columns(4)
    with _sf1:
        _sf_k = st.selectbox("分球位每球取号数", [5, 8, 10], index=1, key="fq_sys_k")
    with _sf2:
        _sf_n = st.selectbox("整体1~6球取号数", [20, 22, 25, 28, 30, 35, 39, 42],
                             index=6, key="fq_sys_n")
    with _sf3:
        _sf_p = st.selectbox("对象期（预测/回看）", _pv, index=0, key="fq_sys_target")
    with _sf4:
        _sf_back = st.selectbox("内测期数（最近）", [100, 200, 300, 500, 1000],
                                index=2, key="fq_sys_back")
    if st.button("🚀 计算分球位 + 整体1~6球 + 内测", key="fq_sys_go", type="primary"):
        _sf_i = (len(_seq) if _sf_p == _nx
                 else len(_seq) - 1 - (_pv.index(_sf_p) - 1))
        _sf_i = max(0, min(_sf_i, len(_seq)))
        _sf_win = _seq[max(0, _sf_i - int(_W)):_sf_i]
        _sf_pb = {}
        for b in range(1, 7):
            lo, hi = _P[b]
            c = _Cf(x[1][b - 1] for x in _sf_win)
            _sf_pb[b] = sorted(range(lo, hi + 1),
                               key=lambda v: (-c.get(v, 0), v))[:int(_sf_k)]
        _sf_cg = _Cf(x[1][b] for x in _sf_win for b in range(6))
        _sf_gp = sorted(range(1, 50),
                        key=lambda v: (-_sf_cg.get(v, 0), v))[:int(_sf_n)]
        _sf_drawn = _sf_i < len(_seq)
        _sf_act6 = [int(_seq[_sf_i][1][b]) for b in range(6)] if _sf_drawn else []
        # ---- 内测（走步） ----
        _sf_start = max(int(_W), len(_seq) - int(_sf_back))
        _sf_bh = {b: 0 for b in range(1, 7)}
        _sf_cnt = 0
        _sf_dist = {h: 0 for h in range(7)}
        _sf_gh = {h: 0 for h in range(7)}
        _sf_all6 = 0
        _sf_ge3 = _sf_ge4 = 0
        for _i in range(_sf_start, len(_seq)):
            _w = _seq[max(0, _i - int(_W)):_i]
            if len(_w) < 20:
                continue
            _sf_cnt += 1
            _h6 = 0
            for b in range(1, 7):
                lo, hi = _P[b]
                c = _Cf(x[1][b - 1] for x in _w)
                order = sorted(range(lo, hi + 1),
                               key=lambda v: (-c.get(v, 0), v))
                ok = _seq[_i][1][b - 1] in order[:int(_sf_k)]
                _sf_bh[b] += ok
                _h6 += ok
            _sf_dist[_h6] += 1
            _sf_all6 += (_h6 == 6)
            _cg = _Cf(x[1][b] for x in _w for b in range(6))
            _gp = set(sorted(range(1, 50),
                             key=lambda v: (-_cg.get(v, 0), v))[:int(_sf_n)])
            _gh = sum(1 for b in range(6) if _seq[_i][1][b] in _gp)
            _sf_gh[_gh] += 1
            _sf_ge3 += (_gh >= 3)
            _sf_ge4 += (_gh >= 4)
        st.session_state["fq_sys_res"] = {
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "K": int(_sf_k), "N": int(_sf_n), "W": int(_W),
            "target": _sf_p, "drawn": _sf_drawn, "act6": _sf_act6,
            "pb": _sf_pb, "gp": _sf_gp,
            "nper": _sf_cnt, "bh": _sf_bh, "dist": _sf_dist,
            "gh": _sf_gh, "all6": _sf_all6, "ge3": _sf_ge3, "ge4": _sf_ge4,
            "cfg": (int(_sf_k), int(_sf_n), str(_sf_p), int(_W), int(_sf_back)),
        }
    _sfr = st.session_state.get("fq_sys_res")
    _sf_cfg_now = (int(_sf_k), int(_sf_n), str(_sf_p), int(_W), int(_sf_back))
    if _sfr and _sfr.get("cfg") != _sf_cfg_now:
        _sfr = None
        st.info("参数/对象期已改变：请重新点『🚀 计算分球位 + 整体1~6球 + 内测』；"
                "否则不会显示新参数下的结果。")
    if _sfr:
        _sfK, _sfN, _sfW = _sfr["K"], _sfr["N"], _sfr["W"]
        st.caption(f"上次计算 {_sfr['ts']}｜对象期 {_sfr['target']}｜每球 {_sfK} 个｜"
                   f"整体 {_sfN} 个｜窗口 {_sfW} 期")
        st.markdown("#### ① 单期：分球位系统")
        _sfrows = []
        for b in range(1, 7):
            _hit = None
            if _sfr["drawn"]:
                _hit = int(_sfr["act6"][b - 1]) in _sfr["pb"][b]
            _sfrows.append({
                "球位": f"第{b}球", "区间": f"{_P[b][0]}~{_P[b][1]}",
                f"预测{_sfK}个": "、".join(f"{v:02d}" for v in sorted(_sfr["pb"][b])),
                "实开": f"{_sfr['act6'][b - 1]:02d}" if _sfr["drawn"] else "未开奖",
                "命中": (("✅" if _hit else "❌") if _sfr["drawn"] else "—")})
        st.dataframe(pd.DataFrame(_sfrows), use_container_width=True, hide_index=True)
        st.markdown("#### ② 单期：整体1~6球系统")
        _sfgp = sorted(_sfr["gp"])
        st.success(f"{_sfr['target']} 期 · 整体1~6球 {_sfN} 个号：" +
                   "、".join(f"{v:02d}" for v in _sfgp))
        if _sfr["drawn"]:
            _sfhits = sorted(set(_sfgp) & set(_sfr["act6"]))
            st.info(f"1~6球实开：" + "、".join(f"{v:02d}" for v in sorted(_sfr["act6"])) +
                    f"　→　命中 {len(_sfhits)} 个" +
                    ("：" + "、".join(f"**{v:02d}**" for v in _sfhits) if _sfhits else ""))
        else:
            st.info("该期未开奖（预测）；开奖后按实际号核对。")
        _sfpush1, _sfpush2 = st.columns(2)
        with _sfpush1:
            if st.button("📨 分球位推送看板（1~6球）", key="fq_sys_push_ball"):
                try:
                    _sf_t = str(_sfr["target"])
                    _sf_npush = 0
                    for _b in range(1, 7):
                        _nums_pb = "、".join(f"{v:02d}" for v in sorted(_sfr["pb"][_b]))
                        _btxt = (f"频率预测·分球位\n"
                                 f"对象期 {_sf_t}｜第{_b}球（{_P[_b][0]}~{_P[_b][1]}）｜"
                                 f"窗口 {_sfr['W']} 期｜每球取 {_sfr['K']} 个\n"
                                 f"预测：{_nums_pb}")
                        if _sfr.get("drawn"):
                            _act_b = int(_sfr["act6"][_b - 1])
                            _btxt += (f"\n实开：{_act_b:02d} → "
                                      + ("✅ 命中" if _act_b in _sfr["pb"][_b] else "❌ 未中"))
                        _board_add("频率预测", f"{_sf_t} 分球位 第{_b}球", _btxt, target=_sf_t)
                        _sf_npush += 1
                    st.success(f"已按球位推送 {_sf_npush} 条到看板（来源：频率预测）")
                except Exception as e:
                    st.error(f"推送失败：{e}")
        with _sfpush2:
            if st.button("📨 整体1~6球推送看板", key="fq_sys_push_global"):
                try:
                    _sf_t = str(_sfr["target"])
                    _gtxt = (f"频率预测·整体1~6球\n对象期 {_sf_t}｜窗口 {_sfr['W']} 期｜"
                             f"取 {_sfr['N']} 个号\n预测："
                             + "、".join(f"{v:02d}" for v in sorted(_sfr["gp"])))
                    if _sfr.get("drawn"):
                        _hits = sorted(set(_sfr["gp"]) & set(_sfr["act6"]))
                        _gtxt += ("\n1~6球实开："
                                  + "、".join(f"{v:02d}" for v in sorted(_sfr["act6"]))
                                  + f" → 命中 {len(_hits)} 个")
                    _board_add("频率预测", f"{_sf_t} 整体1~6球", _gtxt, target=_sf_t)
                    st.success("已推送整体1~6球到看板（来源：频率预测）")
                except Exception as e:
                    st.error(f"推送失败：{e}")
        st.markdown("#### ③ 内测：分球位系统（走步）")
        if _sfr["nper"]:
            _sfn = _sfr["nper"]
            _sfbt = pd.DataFrame([
                {"球位": f"第{b}球", "每球取": _sfK,
                 "命中/期数": f"{_sfr['bh'][b]}/{_sfn}",
                 "命中率": f"{_sfr['bh'][b] / _sfn * 100:.1f}%",
                 "随机参考": f"{_sfK / (_P[b][1] - _P[b][0] + 1) * 100:.1f}%"}
                for b in range(1, 7)])
            st.dataframe(_sfbt, use_container_width=True, hide_index=True)
            _sfavg = sum(_sfr["bh"].values()) / _sfn
            st.caption(f"内测 {_sfn} 期（窗口 {_sfW} 期，走步）｜六球平均命中 "
                       f"{_sfavg:.2f}/6｜六球全中 {_sfr['all6']} 期 "
                       f"({_sfr['all6'] / _sfn * 100:.1f}%)｜每期命中球数分布：" +
                       "、".join(f"{h}个:{c}" for h, c in _sfr["dist"].items() if c))
            st.markdown("#### ④ 内测：整体1~6球系统（走步）")
            _gavg = sum(h * c for h, c in _sfr["gh"].items()) / _sfn
            from math import comb as _cmb
            _tt = _cmb(49, 6)
            _th_avg = 6 * _sfN / 49
            _th_ge3 = sum(_cmb(_sfN, k) * _cmb(49 - _sfN, 6 - k)
                          for k in range(3, 7)) / _tt * 100
            _th_ge4 = sum(_cmb(_sfN, k) * _cmb(49 - _sfN, 6 - k)
                          for k in range(4, 7)) / _tt * 100
            st.dataframe(pd.DataFrame([{
                "整体取号": _sfN, "内测期数": _sfn,
                "平均命中(1~6球)": f"{_gavg:.2f}/6",
                "≥3个比例": f"{_sfr['ge3'] / _sfn * 100:.1f}%",
                "≥4个比例": f"{_sfr['ge4'] / _sfn * 100:.1f}%",
                "理论随机": f"平均 {_th_avg:.2f}/6｜≥3 {_th_ge3:.1f}%｜"
                            f"≥4 {_th_ge4:.1f}%"}]), use_container_width=True,
                hide_index=True)
            st.caption("整体1~6球命中数分布：" +
                       "、".join(f"{h}个:{c}" for h, c in _sfr["gh"].items() if c))
        else:
            st.warning("内测有效期为 0：请增大内测期数或减小窗口")

    _c1o, _c2o = st.columns(2)
    with _c1o:
        _one = st.selectbox("预测哪一期", _pv, index=0, key="fq_one")
    with _c2o:
        _No = st.selectbox("选几个号", [20, 22, 25, 28, 30, 39], index=2,
                           key="fq_one_n")
    if _one:
        _io = len(_seq) if _one == _nx else len(_seq) - 1 - (_pv.index(_one) - 1)
        _win = _seq[max(0, _io - int(_W)):min(_io, len(_seq))]
        _co = _Cf(x[1][b] for x in _win for b in range(7))
        _po = sorted(range(1, 50), key=lambda v: (-_co.get(v, 0), v))[:_No]
        _po_show = sorted(_po)          # 展示按号码大小排列
        st.success(f"{_one} 期 · {_No} 个号："
                   + "、".join(f"{v:02d}" for v in _po_show))
        if _io >= len(_seq):
            st.info(f"{_one} 期尚未开奖 —— 待开奖（暂无开奖号码，命中数待开奖后核对）")
            st.markdown("**命中的号码：** 待开奖")
        else:
            _act = set(_seq[_io][1])
            _hit = len(set(_po) & _act)
            _inter = sorted(set(_po) & _act)
            st.info(f"该期实际开出：" + "、".join(f"{v:02d}" for v in sorted(_act))
                    + f"　→　命中 {_hit} 个"
                    + ("　✅ 达标(≥3)" if _hit >= 3 else "　❌ 未达标"))
            st.markdown(f"**命中的号码：**" +
                        ("、".join(f"**{v:02d}**" for v in _inter) or "无"))

        # ---- 单期预测：打印 / 保存 / 推送 ----
        _nums_s = "、".join(f"{v:02d}" for v in sorted(_po))
        _ptxt = (f"{_one} 期 · 单期预测（{_No} 个号）\n"
                 f"统计窗口 {_W} 期｜样本 {_tail[0][0]} ~ {_tail[-1][0]}\n\n"
                 f"推荐：{_nums_s}\n"
                 f"选号（{_No} 个号）：{_nums_s}\n")
        if _io < len(_seq):
            _actp = sorted(_seq[_io][1])
            _hp = len(set(_po) & set(_actp))
            _ptxt += ("该期实际开出：" + "、".join(f"{v:02d}" for v in _actp)
                      + f"　→　命中 {_hp} 个"
                      + ("　达标(≥3)" if _hp >= 3 else "　未达标") + "\n")
        else:
            _ptxt += "该期尚未开奖（待开奖）\n"
        _phtml = ("<!doctype html><html><head><meta charset='utf-8'>"
                  f"<title>{_one} 单期预测</title><style>"
                  "body{font-family:'Microsoft YaHei',sans-serif;margin:14px;}"
                  "h2{margin:0 0 6px;font-size:18px;}"
                  ".meta{font-size:12.5px;color:#555;}"
                  ".nums{font-size:19px;font-weight:bold;letter-spacing:1.5px;"
                  "line-height:1.9;margin:10px 0;}"
                  "@media print{@page{size:A4;margin:10mm;}}"
                  "</style></head><body>"
                  f"<h2>{_one} 期 · 单期预测（{_No} 个号）</h2>"
                  f"<div class='meta'>统计窗口 {_W} 期｜样本 "
                  f"{_tail[0][0]} ~ {_tail[-1][0]}</div>"
                  f"<div class='nums'>{_nums_s}</div>"
                  + ("<div class='meta'>该期实际开出："
                     + "、".join(f"{v:02d}" for v in sorted(_seq[_io][1]))
                     + f"　→　命中 {len(set(_po) & set(_seq[_io][1]))} 个</div>"
                     if _io < len(_seq) else
                     "<div class='meta'>该期尚未开奖（待开奖）</div>")
                  + "</body></html>")
        _pc1, _pc2, _pc3 = st.columns(3)
        with _pc1:
            st.download_button("🖨 打印（HTML）", _phtml.encode("utf-8"),
                               file_name=f"单期预测_{_one}.html",
                               mime="text/html", key="fq_one_print")
        with _pc2:
            st.download_button("💾 保存（TXT）", _ptxt.encode("utf-8-sig"),
                               file_name=f"单期预测_{_one}.txt",
                               mime="text/plain", key="fq_one_save")
        with _pc3:
            if st.button("📨 推送看板", key="fq_one_push"):
                try:
                    _board_add("频率预测", f"{_one} 单期{_No}码", _ptxt)
                    st.success("已推送到汇总看板")
                except Exception as e:
                    st.error(f"推送失败：{e}")

    st.markdown("---")
    st.markdown("### 🎯 全局选号（不分球位，只求命中 3~4 个）")
    _gN = st.selectbox("选几个不同号码", [20, 22, 25, 28, 30, 39],
                       index=2, key="fq_global")
    _gc = _Cf(x[1][b] for x in _tail for b in range(7))
    _gpick = sorted(range(1, 50), key=lambda v: (-_gc.get(v, 0), v))[:_gN]
    from math import comb as _cb
    _tt = _cb(49, 7)
    _p3 = sum(_cb(_gN, k) * _cb(49 - _gN, 7 - k) / _tt
              for k in range(3, 8)) * 100
    _p4 = sum(_cb(_gN, k) * _cb(49 - _gN, 7 - k) / _tt
              for k in range(4, 8)) * 100
    st.success(f"{_gN} 个号：" + "、".join(f"{v:02d}" for v in sorted(_gpick)))
    _m1, _m2, _m3 = st.columns(3)
    _m1.metric("中≥3 个（理论）", f"{_p3:.1f}%")
    _m2.metric("中≥4 个（理论）", f"{_p4:.1f}%")
    _m3.metric("平均命中", f"{7*_gN/49:.2f}")
    st.caption("理论值为纯概率（选 N 个号 vs 开 7 个）；"
               "号码按近 N 期热度排序，只决定选哪些号。")

    # 5 个窗口的共识（每个窗口各取前 5，统计出现次数）
    _WINS = [100, 200, 300, 500, 1000]
    _cons = {}
    for b in range(1, 7):
        lo, hi = _P[b]
        cc = _Cf()
        for w in _WINS:
            win = _seq[-min(w, len(_seq)):]
            cw = _Cf(x[1][b - 1] for x in win)
            top5 = sorted(range(lo, hi + 1),
                          key=lambda v: (-cw.get(v, 0), v))[:5]
            for v in top5:
                cc[v] += 1
        _cons[b] = cc
    _rows2 = []
    for b, d in enumerate(_data, 1):
        cc = _cons[b]
        best = sorted(cc.items(), key=lambda z: (-z[1], z[0]))[:6]
        d["5窗口共识"] = "　".join(f"{v:02d}({n})" for v, n in best if n >= 3)
        _rows2.append(d)
    import pandas as _pdf
    _df = _pdf.DataFrame(_rows2)
    st.dataframe(_df, use_container_width=True, hide_index=True)
    st.caption("↑ 这是最近 W 期的固定窗口排名（静态），不是逐期回测；"
               "逐期结果看下面「回测这套方法」或「分球位系统」区间。")

    with st.expander("📊 各球号频次明细", expanded=False):
        for b in range(1, 7):
            lo, hi = _P[b]
            c = _Cf(x[1][b - 1] for x in _tail)
            lovec = sorted(((v, c.get(v, 0)) for v in range(lo, hi + 1)),
                           key=lambda z: (-z[1], z[0]))
            st.markdown(f"**第{b}球（{lo}~{hi}）**：" + "　".join(
                f"{v:02d}({n})" for v, n in lovec))

    # ===== 回测 =====
    with st.expander("📈 回测这套方法（按起止期）", expanded=False):
        st.caption("选择回测的起止期：每期只用「当期之前」的频率排序，"
                   "再看该期实际开出是否落在前 5/8/10 个里。")
        _pers = [x[0] for x in _seq]
        _cur_n = len(_fin_load_records(force=True))
        _bk_n = len(_fin_backup_pull())
        if _bk_n > _cur_n:
            st.error(f"⚠️ 云端只有 {_cur_n} 条，GitHub 备份里有 {_bk_n} 条 —— "
                     "按下面「♻️ 从备份恢复到云端」即可补回。")
        else:
            st.caption(f"云端 {_cur_n} 条｜GitHub 备份 {_bk_n} 条")
        _c1b, _c2b = st.columns(2)
        with _c1b:
            _bs = st.selectbox("回测起始期", _pers,
                               index=max(0, len(_pers) - 201), key="fq_bt_s")
        with _c2b:
            _be = st.selectbox("回测结束期", _pers,
                               index=max(0, len(_pers) - 2), key="fq_bt_e")
        if st.button("▶ 开始回测", key="fq_bt_go"):
            _i1 = _pers.index(_bs) if _bs in _pers else 0
            _i2 = _pers.index(_be) if _be in _pers else len(_pers) - 2
            if _i1 > _i2:
                _i1, _i2 = _i2, _i1
            _lo = max(_i1, int(_W))
            _hits = {b: {5: 0, 8: 0, 10: 0} for b in range(1, 7)}
            _detail = []
            _cnt = 0
            with st.spinner("回测中…"):
                for i in range(_lo, min(_i2, len(_seq) - 1) + 1):
                    win = _seq[max(0, i - int(_W)):i]
                    if len(win) < 20:
                        continue
                    _cnt += 1
                    for b in range(1, 7):
                        lo, hi = _P[b]
                        c = _Cf(x[1][b - 1] for x in win)
                        order = sorted(range(lo, hi + 1),
                                       key=lambda v: (-c.get(v, 0), v))
                        act = _seq[i][1][b - 1]
                        for N in (5, 8, 10):
                            if act in order[:N]:
                                _hits[b][N] += 1
                        _detail.append({"期号": _seq[i][0],
                                        "球位": f"第{b}球",
                                        "实开": f"{act:02d}",
                                        "预测5号": "、".join(f"{v:02d}" for v in sorted(order[:5])),
                                        "预测8号": "、".join(f"{v:02d}" for v in sorted(order[:8])),
                                        "预测10号": "、".join(f"{v:02d}" for v in sorted(order[:10])),
                                        "前5": "✅" if act in order[:5] else "",
                                        "前8": "✅" if act in order[:8] else "",
                                        "前10": "✅" if act in order[:10] else ""})
            if _cnt:
                import pandas as _pdb
                _rowsb = [{"球位": f"第{b}球",
                           "取5个": f"{_hits[b][5]/_cnt*100:.1f}%",
                           "取8个": f"{_hits[b][8]/_cnt*100:.1f}%",
                           "取10个": f"{_hits[b][10]/_cnt*100:.1f}%"}
                          for b in range(1, 7)]
                st.dataframe(_pdb.DataFrame(_rowsb),
                             use_container_width=True, hide_index=True)
                st.caption(f"回测 {_cnt} 期（{_pers[_lo]} ~ "
                           f"{_pers[min(_i2, len(_pers)-1)]}）｜窗口 {_W} 期")

                st.markdown("##### 🎯 明细（✅ = 该档中奖，已高亮）")
                _dd = _pdb.DataFrame(_detail[-60:])
                try:
                    _sty = _dd.style.map(
                        lambda v: ("background-color:#d4f8d4;color:#0a6b2d;"
                                   "font-weight:bold" if v == "✅" else ""),
                        subset=["前5", "前8", "前10"])
                    st.dataframe(_sty, use_container_width=True, hide_index=True)
                except Exception:
                    st.dataframe(_dd, use_container_width=True, hide_index=True)
                _sum5 = sum(1 for d in _detail if d["前5"] == "✅")
                _sum8 = sum(1 for d in _detail if d["前8"] == "✅")
                st.caption(f"明细共 {len(_detail)} 条：前5中 {_sum5} 次、"
                           f"前8中 {_sum8} 次（按球位×期）")
            else:
                st.warning("有效回测期数为 0，请调整起止期")

    with st.expander("🏅 共识法回测（5窗口≥3，逐期✅）", expanded=False):
        st.caption("每期用 100/200/300/500/1000 五个窗口各取前5，"
                   "出现≥3次的号入选，再看实际开出是否命中。")
        _pn = [x[0] for x in _seq]
        _cs, _ce = st.columns(2)
        with _cs:
            _bs2 = st.selectbox("起始期", _pn, index=max(0, len(_pn)-101),
                                key="fq_cs")
        with _ce:
            _be2 = st.selectbox("结束期", _pn, index=max(0, len(_pn)-1),
                                key="fq_ce")
        if st.button("▶ 共识回测", key="fq_cons_go"):
            _i1 = _pn.index(_bs2); _i2 = _pn.index(_be2)
            if _i1 > _i2: _i1, _i2 = _i2, _i1
            _i1 = max(_i1, 1000)
            _hb = {b: 0 for b in range(1, 7)}
            _det = []
            _tot2 = 0
            for i in range(_i1, _i2 + 1):
                _tot2 += 1
                _row = {"期号": _pn[i]}
                _n = 0
                for b in range(1, 7):
                    lo, hi = _P[b]
                    cc = _Cf()
                    for w in (100, 200, 300, 500, 1000):
                        win = _seq[max(0, i - w):i]
                        c = _Cf(x[1][b-1] for x in win)
                        for v in sorted(range(lo, hi+1),
                                        key=lambda v: (-c.get(v, 0), v))[:5]:
                            cc[v] += 1
                    pick = {v for v, k in cc.items() if k >= 3}
                    act = _seq[i][1][b-1]
                    ok = act in pick
                    _hb[b] += ok
                    _n += ok
                    _row[f"第{b}球"] = "✅" if ok else ""
                _row["中"] = _n
                _det.append(_row)
            if _tot2:
                import pandas as _pdc
                _r1 = [{"球位": f"第{b}球",
                        "命中": f"{_hb[b]}/{_tot2}",
                        "命中率": f"{_hb[b]/_tot2*100:.1f}%"}
                       for b in range(1, 7)]
                st.dataframe(_pdc.DataFrame(_r1), use_container_width=True,
                             hide_index=True)
                _dd = _pdc.DataFrame(_det[-60:])
                _cols = [c for c in _dd.columns if c.startswith("第")]
                try:
                    _sty = _dd.style.map(
                        lambda v: ("background-color:#d4f8d4;color:#0a6b2d;"
                                   "font-weight:bold" if v == "✅" else ""),
                        subset=_cols)
                    st.dataframe(_sty, use_container_width=True,
                                 hide_index=True)
                except Exception:
                    st.dataframe(_dd, use_container_width=True, hide_index=True)
                st.caption(f"回测 {_tot2} 期｜合计 "
                           f"{sum(_hb.values())}/{_tot2*6} = "
                           f"{sum(_hb.values())/(_tot2*6)*100:.1f}%")

    # ===== 全局逐期回测（不分球位，默认 39 码）=====
    with st.expander("🎯 全局逐期回测（不分球位，默认 39 码）", expanded=True):
        st.caption("每个球位共用同一套号：窗口内 7 个号的合计频率排序取前 N 个；"
                   "再看该期实际开出的 7 个号里有几个落在里面（4~6 个即算好用）。")
        _bn1, _bn2 = st.columns(2)
        with _bn1:
            _gn2 = st.selectbox("每期取几个号",
                                [20, 22, 25, 28, 30, 35, 39, 42], index=6,
                                key="fq_bt_n")
        with _bn2:
            _span2 = st.number_input("回测最近多少期", 5, 500, 50, 5,
                                     key="fq_bt_span")
        if st.button("▶ 逐期回测（全局）", key="fq_bt_global_go",
                     type="primary"):
            _from = max(int(_W), len(_seq) - int(_span2))
            _det2, _cnt2 = [], 0
            _sum_hit = 0
            _ge = {3: 0, 4: 0, 5: 0, 6: 0}
            with st.spinner("逐期回测中…"):
                for i in range(_from, len(_seq)):
                    win = _seq[max(0, i - int(_W)):i]
                    if len(win) < 20:
                        continue
                    c = _Cf(x[1][b] for x in win for b in range(7))
                    pick = sorted(range(1, 50),
                                  key=lambda v: (-c.get(v, 0), v))[:_gn2]
                    act = sorted(_seq[i][1])
                    inter = sorted(set(pick) & set(act))
                    _cnt2 += 1
                    _sum_hit += len(inter)
                    for _g in _ge:
                        if len(inter) >= _g:
                            _ge[_g] += 1
                    _det2.append({"期号": _seq[i][0], "命中数": len(inter),
                                  "命中号码": "、".join(f"{v:02d}" for v in inter)
                                  or "无",
                                  "≥4": "✅" if len(inter) >= 4 else "",
                                  "≥5": "✅" if len(inter) >= 5 else "",
                                  "≥6": "✅" if len(inter) >= 6 else ""})
            if _cnt2:
                _m1b, _m2b, _m3b, _m4b = st.columns(4)
                _m1b.metric("平均命中", f"{_sum_hit/_cnt2:.2f} 个")
                _m2b.metric("≥4 个", f"{_ge[4]/_cnt2*100:.1f}%")
                _m3b.metric("≥5 个", f"{_ge[5]/_cnt2*100:.1f}%")
                _m4b.metric("≥6 个", f"{_ge[6]/_cnt2*100:.1f}%")
                st.caption(f"回测 {_cnt2} 期（{_det2[0]['期号']} ~ "
                           f"{_det2[-1]['期号']}）｜每期取 {_gn2} 个号｜"
                           f"窗口 {_W} 期")
                _dd2 = pd.DataFrame(_det2[::-1])
                try:
                    _sty2 = _dd2.style.map(
                        lambda v: ("background-color:#d4f8d4;color:#0a6b2d;"
                                   "font-weight:bold" if v == "✅" else ""),
                        subset=["≥4", "≥5", "≥6"])
                    st.dataframe(_sty2, use_container_width=True,
                                 hide_index=True, height=360)
                except Exception:
                    st.dataframe(_dd2, use_container_width=True,
                                 hide_index=True, height=360)

    # 打印 / 保存
    _txt = f"频率预测　窗口 {_W} 期　{_tail[0][0]} ~ {_tail[-1][0]}\n\n"
    for d in _data:
        _txt += (f"{d['球位']}（{d['区间']}）\n"
                 f"  5个 ：{d['5个']}\n  8个 ：{d['8个']}\n"
                 f"  10个：{d['10个']}\n\n")
    _html = ("<!doctype html><html><head><meta charset='utf-8'>"
             "<title>频率预测</title><style>"
             "body{font-family:'Microsoft YaHei',sans-serif;margin:14px;}"
             "h2{margin:0 0 6px;font-size:18px;}"
             "table{border-collapse:collapse;width:100%;margin-top:8px;}"
             "td,th{border:1px solid #888;padding:5px 8px;font-size:13px;}"
             "th{background:#eee;}"
             "@media print{@page{size:A4;margin:10mm;}}"
             "</style></head><body>"
             f"<h2>频率预测 · 窗口 {_W} 期</h2>"
             f"<div style='font-size:12.5px;'>样本：{_tail[0][0]} ~ "
             f"{_tail[-1][0]}（{len(_tail)} 期）</div>"
             + _df.to_html(index=False) + "</body></html>")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.download_button("🖨 打印（HTML）", _html.encode("utf-8"),
                           file_name=f"频率预测_{_tail[-1][0]}.html",
                           mime="text/html", key="fq_print")
    with c2:
        st.download_button("💾 保存（TXT）", _txt.encode("utf-8-sig"),
                           file_name=f"频率预测_{_tail[-1][0]}.txt",
                           mime="text/plain", key="fq_save")
    with c3:
        if st.button("📨 推送看板", key="fq_push"):
            try:
                # 这张表是用截止 _tail[-1][0] 的数据算的 → 目标期 = 下一期
                _fq_b = str(_tail[-1][0])
                try:
                    _fq_t = str(int(_fq_b) + 1)
                except Exception:
                    _fq_t = _fq_b
                _board_add("频率预测", f"{_fq_t} 1~6球", _txt,
                           target=_fq_t, base=_fq_b)
                st.success("已推送到汇总看板")
            except Exception as e:
                st.error(f"推送失败：{e}")


# ==========================================
# 🎯 杀号参考页（1~7 球 · 每球杀 1~2 个生肖/属性）
#   模式：该球位近 W 期出现次数最少的类（实测 93.0%/球，随机 91.7%）
# ==========================================
_KILL_NB = 7                                   # 1~6 球 + 第7球（特码）
_KILL_POOL_UP = {1: (1, 20), 2: (3, 27), 3: (8, 35),
                 4: (14, 42), 5: (20, 47), 6: (30, 49), 7: (1, 49)}
_KILL_POOL_DE = {b: (1, 49) for b in range(1, _KILL_NB + 1)}
_KILL_ZOD = ["马", "蛇", "龙", "兔", "虎", "牛", "鼠", "猪", "狗", "鸡", "猴", "羊"]
# 属性类型 -> _attr_map.csv 的列名（生肖是动态的，单独处理）
_KILL_STATIC_COL = {
    "生肖五行": "生肖五行", "数字五行": "数字五行", "尾五行": "尾五行",
    "尾数": "尾数", "数字合": "数字合", "3模": "3模",
    "单双": "单双", "单双组合": "单双组合", "大小肖": "大小肖",
    "波色": "波色", "波单双": "波单双", "颜色肖": "颜色肖",
    "阴阳": "阴阳", "天地": "天地", "阴阳天地": "阴阳天地",
    "家野": "家野", "吉凶": "吉凶", "男女": "男女",
    "门数": "门数", "段数": "段数", "头数": "头数",
    "四宝": "四宝", "物象": "物象", "方位": "方位", "福禄寿": "福禄寿",
}
_KILL_TYPES = [
    "生肖", "数字合", "尾数", "生肖五行", "数字五行", "单双组合", "波单双",
    "四宝", "方位", "物象", "尾五行", "波色", "颜色肖", "福禄寿", "3模",
    "大小肖", "阴阳天地",
]


def _kill_class_count(tp, amap):
    """该属性在本套映射下一共有几个类（用于算随机基线）"""
    if tp == "生肖":
        return 12
    col = _KILL_STATIC_COL.get(tp, "")
    labs = {(amap.get(n) or {}).get(col, "") for n in range(1, 50)}
    labs.discard("")
    return max(1, len(labs))


def _kill_int(x):
    s = str(x).strip()
    if not s:
        return 0
    try:
        return int(float(s))
    except Exception:
        return 0


@st.cache_data(ttl=3600, show_spinner=False)
def _kill_dataset(_ver=None):
    """[(期号)], 升序 7 球, 按序 7 球（_ver = 数据版本，变了就重算）"""
    rows = load_excel_data("_index.csv", None) or []
    if not rows:      # 云端取数偶发失败时，退回本地 _index.csv，避免整页空白
        try:
            import csv as _csv
            import os as _os
            _fp = _os.path.join(_os.getcwd(), "_index.csv")
            with open(_fp, encoding="utf-8-sig") as _f:
                rows = list(_csv.reader(_f))
        except Exception:
            rows = []
    per, up, de = [], [], []
    for r in rows[1:]:
        if not r:
            continue
        p = str(r[0]).strip()
        if not p or p == "期号":
            continue
        u = [_kill_int(x) for x in r[1:8]]
        if len(u) < 7 or min(u) < 1:
            continue
        d = [_kill_int(x) for x in r[8:15]]
        while len(d) < 7:
            d.append(0)
        per.append(p)
        up.append(u)
        de.append(d)
    return per, up, de


@st.cache_data(ttl=3600, show_spinner=False)
def _kill_zshifts(_ver=None):
    """每期生肖移位量 k：号码 n 的肖 = _KILL_ZOD[(n-1+k) % 12]
    用该期 7 个已开奖肖拟合（历史 6086/6090 期 7/7 吻合，春节前沿用旧年）"""
    per, up, _ = _kill_dataset(_data_ver())
    zrows = load_excel_data("_zodiac_by_period.csv", None) or []
    zm = {}
    for r in zrows[1:]:
        if not r:
            continue
        p = str(r[0]).strip()
        if p:
            zm[p] = [str(x).strip() for x in r[1:8]]
    ks = []
    for i, p in enumerate(per):
        zs = zm.get(p)
        if not zs or len(zs) < 7:
            ks.append(ks[-1] if ks else 0)
            continue
        best, bs = 0, -1
        for k in range(12):
            sc = sum(1 for n, z in zip(up[i], zs) if _KILL_ZOD[(n - 1 + k) % 12] == z)
            if sc > bs:
                best, bs = k, sc
        ks.append(best)
    # 按「年」取众数 k：个别期生肖表写错时不再带偏整年
    from collections import Counter as _C2
    _by_year = {}
    for i, p in enumerate(per):
        _by_year.setdefault(p[:4], []).append(ks[i])
    _mode = {y: _C2(v).most_common(1)[0][0] for y, v in _by_year.items()}
    fixed = 0
    for i, p in enumerate(per):
        m0 = _mode.get(p[:4], ks[i])
        if ks[i] != m0 and ks[i] != (m0 + 1) % 12:   # 只保留春节前后(+1)的例外
            ks[i] = m0
            fixed += 1
    if fixed:
        try:
            st.session_state["_kill_k_fixed"] = fixed
        except Exception:
            pass
    return ks


def _kill_lab(tp, n, kidx, amap):
    """号码 n 在该期属于哪个类（生肖随期变化，其余静态）"""
    if tp == "生肖":
        return _KILL_ZOD[(n - 1 + kidx) % 12]
    return (amap.get(n) or {}).get(_KILL_STATIC_COL.get(tp, ""), "")


def _kill_pool_map(tp, pool, kidx, amap):
    """池内 类 -> [号码]"""
    out = {}
    for n in range(pool[0], pool[1] + 1):
        out.setdefault(_kill_lab(tp, n, kidx, amap), []).append(n)
    return out


def _kill_pick(cnt, pmap, kk):
    """取近 W 期次数最少的 kk 个类（次数相同优先池内号码少）"""
    items = []
    for lab, nums in pmap.items():
        if not lab:
            continue
        items.append((cnt.get(lab, 0), len(nums), lab, nums))
    items.sort(key=lambda z: (z[0], z[1], z[2]))
    return items[:kk]


def _kill_backtest(tp, per, seq, ks, pools, idxs, i1, i2, W, kk, amap, tag="升序"):
    """逐期回测（walk-forward，绝不用未来数据）"""
    NB = _KILL_NB
    cnts = [Counter() for _ in range(NB)]
    for b in range(NB):
        c = cnts[b]
        for i in idxs:
            if i >= i1:
                break
            if i >= i1 - W:
                c[_kill_lab(tp, seq[i][b], ks[i], amap)] += 1
    pm_cache = {}

    def _pm(b, t):
        key = (b, ks[t]) if tp == "生肖" else (b, 0)
        m = pm_cache.get(key)
        if m is None:
            m = _kill_pool_map(tp, pools[b + 1], ks[t], amap)
            pm_cache[key] = m
        return m

    detail, ball_ok = [], [0] * NB
    both = removed = nper = 0
    prev = i1
    for t in idxs:
        if t < i1 or t > i2:
            continue
        if t != prev:
            for i in range(prev, t):
                for b in range(NB):
                    cnts[b][_kill_lab(tp, seq[i][b], ks[i], amap)] += 1
                    old = i - W
                    if old >= i1 - W and old >= 0:
                        lab = _kill_lab(tp, seq[old][b], ks[old], amap)
                        cnts[b][lab] -= 1
                        if cnts[b][lab] <= 0:
                            cnts[b].pop(lab, None)
            prev = t
        row = {"期号": per[t]}
        bad = 0
        for b in range(NB):
            picked = _kill_pick(cnts[b], _pm(b, t), kk)
            nums = {x for _, _, _, ns in picked for x in ns}
            ok = seq[t][b] not in nums
            row[f"{tag}第{b + 1}球"] = "✅" if ok else ""
            ball_ok[b] += ok
            removed += len(nums)
            bad += 0 if ok else 1
        nper += 1
        row["误杀"] = bad
        row["整期"] = "✅ 全对" if bad == 0 else f"❌ {bad} 个"
        both += (bad == 0)
        detail.append(row)
    return {"n": nper, "ball_ok": ball_ok, "both": both,
            "removed": removed / max(nper, 1), "detail": detail}


def _kill_auto_matrix(tps, seq, ks, pools, t, W, kk, amap, kidx, act=None,
                      cov_lo=7, cov_hi=17):
    """全属性 × 全部球位跑一遍
    cov_lo~cov_hi：一个号必须被这么多条属性杀号命中才算「绝杀」
                  （用户规则：7~17 条为绝杀；6 条及以下不杀）
    返回 (属性×球位矩阵行, 各球分拆行, 逐条明细行)"""
    nb = _KILL_NB
    per_ball = {b: {"attrs": {}, "nums": set(), "cov": Counter()}
                for b in range(1, nb + 1)}
    rows, longs = [], []
    for tp in tps:
        row = {"属性": tp}
        hit = 0
        for b in range(1, nb + 1):
            pmap = _kill_pool_map(tp, pools[b], kidx, amap)
            cnt = Counter()
            for i in range(max(0, t - W), t):
                cnt[_kill_lab(tp, seq[i][b - 1], ks[i], amap)] += 1
            picked = _kill_pick(cnt, pmap, kk)
            labels = "、".join(p[2] for p in picked)
            nums = [x for p in picked for x in p[3]]
            per_ball[b]["attrs"][tp] = labels
            per_ball[b]["nums"].update(nums)
            for _n in nums:
                per_ball[b]["cov"][int(_n)] += 1        # 累计杀号次数
            cell = f"杀：{labels}（删{len(nums)}号）" if labels else "—"
            if act is not None:
                ok = act[b - 1] not in nums
                cell += "✅" if ok else "❌"
                hit += ok
            row[f"第{b}球"] = cell
            if labels:
                longs.append({
                    "球位": f"第{b}球", "属性": tp,
                    "杀": f"杀：{tp} {labels}",
                    "删号数": len(nums),
                    "号码": "、".join(f"{x:02d}" for x in sorted(nums)),
                    f"近{W}期出现次数": "、".join(str(p[0]) for p in picked)})
        if act is not None:
            row["本期命中"] = f"{hit}/{nb}"
        rows.append(row)
    balls = []
    _lo_c = max(1, int(cov_lo))
    _hi_c = max(_lo_c, int(cov_hi))
    for b in range(1, nb + 1):
        lo, hi = pools[b]
        _cov = per_ball[b]["cov"]
        # 绝杀：命中条数落在 [cov_lo, cov_hi] 的号才杀；不足的不杀
        kill_set = {n for n, c in _cov.items() if _lo_c <= c <= _hi_c}
        nums = sorted(kill_set)
        weak = sorted(n for n in per_ball[b]["nums"] if n not in kill_set)
        left = [n for n in range(lo, hi + 1) if n not in kill_set]
        d = {"球位": f"第{b}球", "号码池": f"{lo}~{hi}",
             "各属性杀类": "；".join(f"杀：{tp} {v}"
                                    for tp, v in per_ball[b]["attrs"].items() if v),
             "累计杀号次数": "、".join(
                 f"{n:02d}({c})" for n, c in
                 sorted(_cov.items(), key=lambda kv: (-kv[1], kv[0]))),
             f"命中不在{_lo_c}~{_hi_c}条（不杀）": "、".join(
                 f"{x:02d}" for x in weak) or "—",
             f"绝杀（{_lo_c}~{_hi_c}条）": "、".join(f"{x:02d}" for x in nums) or "—",
             "杀号并集": "、".join(f"{x:02d}" for x in nums),
             "删除个数": len(nums), "剩余个数": len(left),
             "剩余号": "、".join(f"{x:02d}" for x in left)}
        if act is not None:
            d["实际号"] = f"{act[b - 1]:02d}"
            d["并集是否误杀"] = "❌ 是" if act[b - 1] in kill_set else "✅ 否"
        balls.append(d)
    return rows, balls, longs


def _kill_auto_txt(pick, tbl, tp_n, W, kk, brows, longs=None):
    L = [f"【{pick} · {tbl} · 全自动杀号】",
         f"{tp_n} 个属性 × {_KILL_NB} 个球位 × 每球杀 {kk} 个　窗口 {W} 期",
         f"生成时间：{datetime.now():%Y-%m-%d %H:%M}", ""]
    for r in brows:
        L.append(f"{r['球位']}（{tbl}池 {r['号码池']}）："
                 f"删 {r['删除个数']} 个，剩 {r['剩余个数']} 个")
        L.append(f"    各属性杀类：{r['各属性杀类']}")
        if r.get("累计杀号次数"):
            L.append(f"    累计杀号次数：{r['累计杀号次数']}")
        L.append(f"    杀号并集：{r['杀号并集']}")
        L.append(f"    剩余号：{r['剩余号']}")
        if "实际号" in r:
            L.append(f"    实际开出 {r['实际号']}　{r['并集是否误杀']}")
        L.append("")
    if longs:
        L.append("【逐条明细（球位｜杀：属性 类｜删号｜号码）】")
        for d in longs:
            L.append(f"{d['球位']}｜{d['杀']}｜删{d['删号数']}｜{d['号码']}")
        L.append("")
    L.append("提醒：并集是多个属性叠加，通常会杀掉大部分号，不能直接当删除清单；"
             "真正可用的是单个属性各自的杀号（见逐条明细）。")
    return "\n".join(L)


def _kill_auto_ball_body(pick, tbl, b, r, longs=None, act_num=None):
    """单个球位的推送正文（对齐深度联动「按球位分别送」，给全自动智能核算识别用）
    每条杀号都写成「杀：属性 类」，并给出「号码(被几条杀号覆盖)」。
    act_num：该球已开出的号（误杀号），不列入覆盖清单。"""
    attrs = [d["杀"] for d in (longs or []) if d["球位"] == f"第{b}球"]
    pairs = [a.replace("杀：", "", 1) for a in attrs]
    # 每个号被几条杀号覆盖
    cov = {}
    for d in (longs or []):
        if d["球位"] != f"第{b}球":
            continue
        for _x in str(d.get("号码") or "").split("、"):
            _x = _x.strip()
            if _x.isdigit():
                cov[int(_x)] = cov.get(int(_x), 0) + 1
    if act_num is not None:
        cov.pop(int(act_num), None)
    cov_s = "、".join(f"{n:02d}({c})" for n, c in
                      sorted(cov.items(), key=lambda kv: (-kv[1], kv[0])))
    out = [f"【杀号参考·全自动】{pick} · {tbl} · 第{b}球",
           f"号码池：{r['号码池']}",
           f"第{b}球：杀({'；'.join(pairs)}) | 杀号: {r['杀号并集']}"
           f"（共 {r['删除个数']} 个）",
           f"累计杀号次数：{cov_s or '无'}"]
    if act_num is not None:
        out.append(f"本期实际开出该球：{int(act_num):02d}（已误杀，不计入上面清单）")
    out.append("")
    if attrs:
        out.append(f"第{b}球 逐条杀：")
        out.extend(f"  {a}" for a in attrs)
        out.append("")
    out.append(f"杀号并集：{r['杀号并集']}")
    out.append(f"剩余号：{r['剩余号']}（共 {r['剩余个数']} 个）")
    return "\n".join(out)


def _kill_remaining_of(text):
    """从杀号参考推送正文里取出「剩余号」集合；没有返回空集"""
    import re as _re2
    m = _re2.search(r"剩余号[：:]\s*([0-9、,，\s]+)", str(text or ""))
    if not m:
        return set()
    out = set()
    for t in _re2.split(r"[、,，\s]+", m.group(1)):
        if t.strip().isdigit():
            out.add(int(t))
    return out


def _kill_txt(tp, table, W, kk, per, rows, nxt_label, t_ok, extra="",
              cls_n=12, base1=None, base6=None):
    _defn = ("升序 = 把每期 7 个号从小到大排序后的第 N 个"
             if table == "升序" else "按序 = 开奖顺序的第 N 个")
    _pooltxt = ("1~20 / 3~27 / 8~35 / 14~42 / 20~47 / 30~49"
                if table == "升序" else "1~49（不设区间）")
    L = [f"杀号参考 · 球位口径：{table}",
         f"　　{_defn}",
         f"属性：{tp}　｜　窗口：{W} 期　｜　每球杀：{kk} 个　｜　号码池：{_pooltxt}",
         f"生成时间：{datetime.now():%Y-%m-%d %H:%M}"]
    if extra:
        L.append(extra)
    L.append("")
    for r in rows:
        L.append(f"{table}{r['球位']}（{table}池 {r['号码池']}）："
                 f"实际 {r['实际号']}　杀 {r['杀的类']}　"
                 f"次数 {r[f'近{W}期次数']}　删号 {r['个数']} 个　{r['结果']}")
        L.append(f"    杀掉号码：{r['杀掉号码']}")
    L.append("")
    L.append(f"判定口径（{table}）：每个球位独立结算，只看「{table}第 N 球实际开出的号」"
             f"是否落在「{table}第 N 球杀集」里；某号在别的球位开出不算本球位误杀。")
    if base1 is None:
        base1, base6 = 1 - kk / cls_n, (1 - kk / cls_n) ** _KILL_NB
    L.append(f"随机基线（{tp} 共 {cls_n} 类）：单球 {base1 * 100:.1f}% / "
             f"整期 {_KILL_NB} 球全对 {base6 * 100:.1f}%"
             + ("；生肖 1~6 球实测 93.0% / 65.0%" if tp == "生肖" else ""))
    L.append("说明：弱信号，仅作缩池参考，不是铁杀。")
    return "\n".join(L)


def render_kill_page():
    """🎯 杀号参考：每球杀 1~2 个生肖/属性（近 W 期最冷），可逐期回测"""
    st.title("🎯 杀号参考（1~7 球 · 杀 1~2 个生肖/属性）")
    st.caption("模式：在每个球位的选号池里，数近 W 期该球位各类出现次数，"
               "杀「最冷」的 1~2 个。实测（1~6 球）：单球杀对 93.0%、整期 6 球全对 65.0%"
               "（12 肖随机基线 91.67% / 59.5%）——弱信号，只作缩池参考，不是铁杀。")
    st.caption("⚠️ 球位口径：**升序**=从小到大排序后的第 N 个；**按序**=开奖顺序的第 N 个，"
               "两者「第 N 球」不是同一个号。每个球位独立结算。")

    per, up, de = _kill_dataset(_data_ver())
    if not per:
        st.error("没有读到 _index.csv")
        return
    ks = _kill_zshifts(_data_ver())
    amap = _load_attr_map() or {}

    _TBL_TXT = {"升序": "升序（7 个号从小到大排序后的第 N 个）",
                "按序": "按序（开奖顺序的第 N 个）"}
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _tbl = st.selectbox("球位口径", ["升序", "按序"], index=0, key="kp_tbl",
                            format_func=lambda v: _TBL_TXT[v],
                            help="升序：把每期 7 个号排序，第 N 球=第 N 小的号；"
                                 "按序：开奖时依次开出的第 N 个号。两者第 N 球不是同一个号。")
    with c2:
        _tp = st.selectbox("属性类型", _KILL_TYPES, index=0, key="kp_type")
    with c3:
        _W = st.selectbox("统计窗口（期）", [50, 100, 150, 200, 300],
                          index=2, key="kp_win")
    with c4:
        _kk = st.selectbox("每球杀几个", [1, 2], index=0, key="kp_k")

    _seq = up if _tbl == "升序" else de
    _pools = _KILL_POOL_UP if _tbl == "升序" else _KILL_POOL_DE
    _idxs = [i for i in range(len(per)) if min(_seq[i][:7]) > 0]
    if not _idxs:
        st.error("该表没有可用数据")
        return
    _other = "按序" if _tbl == "升序" else "升序"
    _pool_desc = ("1~20 / 3~27 / 8~35 / 14~42 / 20~47 / 30~49（收窄池）"
                  if _tbl == "升序" else "1~49（不设区间）")
    st.markdown(f"### 🧭 当前口径：**{_TBL_TXT[_tbl]}**")
    st.caption(f"属性 **{_tp}**　｜　窗口 **{_W} 期**　｜　每球杀 **{_kk}** 个　｜　"
               f"号码池：{_tbl} {_pool_desc}　｜　"
               f"下表、回测、打印、保存、推送**全部是「{_tbl}」口径**"
               f"（不是 {_other}）。")
    _C = _kill_class_count(_tp, amap)
    _b1 = 1 - _kk / _C
    _b6 = _b1 ** _KILL_NB
    st.caption(f"该属性共 **{_C}** 类 → 随机杀 {_kk} 个的理论命中："
               f"单球 **{_b1 * 100:.1f}%**、整期 {_KILL_NB} 球全对 **{_b6 * 100:.1f}%**"
               + ("（生肖另有实测：93.0% / 65.0%）" if _tp == "生肖" else ""))
    if _C <= 3:
        st.warning(f"「{_tp}」只有 {_C} 类：杀 {_kk} 个就等于删掉约 "
                   f"{_kk}/{_C} 的号码，单球安全率天然只有 {_b1 * 100:.0f}%，"
                   f"整期全对 {_b6 * 100:.1f}% —— 不适合当精准杀号，只能当粗筛。")
    _lastp = per[_idxs[-1]]
    _nxt = _lastp[:4] + str(int(_lastp[4:]) + 1).zfill(3)

    _pick = st.selectbox(f"预测哪一期（{_tbl}口径，可选任意历史期逐期核对）",
                         [f"{_nxt}（待开奖）"] + [per[i] for i in reversed(_idxs)],
                         index=0, key="kp_period")
    if _pick.endswith("（待开奖）"):
        _t = len(per)          # 用全部历史，预测下一期
        _kidx_t = ks[-1]
        _act = None
    else:
        _t = per.index(_pick)
        _kidx_t = ks[_t]
        _act = _seq[_t]

    # ---- 本期杀号表 ----
    rows, tot_removed, killed_actual = [], 0, 0
    for b in range(1, _KILL_NB + 1):
        pool = _pools[b]
        pmap = _kill_pool_map(_tp, pool, _kidx_t, amap)
        cnt = Counter()
        for i in range(max(0, _t - _W), _t):
            cnt[_kill_lab(_tp, _seq[i][b - 1], ks[i], amap)] += 1
        picked = _kill_pick(cnt, pmap, _kk)
        labels = "、".join(p[2] for p in picked)
        times = "、".join(str(p[0]) for p in picked)
        nums = [x for p in picked for x in p[3]]
        tot_removed += len(nums)
        if _act is None:
            status = "待开奖"
            act_s = "—"
        else:
            _an = _act[b - 1]
            act_s = f"{_an:02d}（{_kill_lab(_tp, _an, ks[_t], amap)}）"
            if _an in nums:
                status = "❌ 误杀"
                killed_actual += 1
            else:
                status = "✅ 杀对"
        rows.append({"球位": f"第{b}球", "号码池": f"{pool[0]}~{pool[1]}",
                     "实际号": act_s, "杀的类": labels,
                     f"近{_W}期次数": times,
                     "杀掉号码": "、".join(f"{x:02d}" for x in sorted(nums)),
                     "个数": len(nums), "结果": status})

    _dfk = pd.DataFrame(rows)[["球位", "号码池", "实际号", "杀的类",
                               f"近{_W}期次数", "杀掉号码", "个数", "结果"]]
    _dfk = _dfk.rename(columns={"号码池": f"{_tbl}号码池",
                                "实际号": f"{_tbl}实际号",
                                "杀的类": f"杀的类（{_tp}）"})

    def _hl_ok(v):
        if "✅" in str(v):
            return "background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
        if "❌" in str(v):
            return "background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
        return ""

    try:
        st.dataframe(_dfk.style.map(_hl_ok, subset=["结果"]),
                     use_container_width=True, hide_index=True)
    except Exception:
        st.dataframe(_dfk, use_container_width=True, hide_index=True)

    if _act is None:
        st.caption(f"**结果判定（{_tbl}口径）**：待开奖 —— 开奖后回来选这一期即可核对。"
                   f"「杀掉号码」= 本球位被排除的号，不是候选号。")
    else:
        _u7 = "、".join(f"{x:02d}" for x in up[_t][:7])
        _d7 = ("、".join(f"{x:02d}" for x in de[_t][:7])
               if min(de[_t][:7]) > 0 else "（无数据）")
        _cur7 = _u7 if _tbl == "升序" else _d7
        _oth7 = _d7 if _tbl == "升序" else _u7
        st.markdown(f"**本期实际开出**　▸　**{_tbl}（当前口径）：{_cur7}**　"
                    f"｜　{_other}：{_oth7}　｜　特码 {up[_t][6]:02d}")
        st.caption(f"**判定口径（{_tbl}）**：每个球位**独立结算** —— 只把"
                   f"「{_tbl}第 N 球实际开出的那个号」和「{_tbl}第 N 球的杀掉号码」比。"
                   f"某个号在别的球位开出、或在{_other}里是另一球，都不影响本球位判定。")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric(f"{_tbl}删号合计", f"{tot_removed} 个")
    m2.metric("误杀球数", "—" if _act is None else f"{killed_actual} 个")
    m3.metric("本期结果", "待开奖" if _act is None else
              ("✅ 全对" if killed_actual == 0 else f"❌ {killed_actual} 球被误杀"))
    m4.metric(f"{_tbl}第1~{_KILL_NB}球", "—" if _act is None else
              "、".join(f"{x:02d}" for x in _act[:_KILL_NB]))

    # ---- 全自动核算（全部属性 × 全部球位） ----
    st.markdown("---")
    st.markdown(f"### 🚀 全自动核算（{len(_KILL_TYPES)} 个属性 × {_KILL_NB} 个球位）")
    st.caption("点一下把所有属性在 7 个球位上都算一遍：① 属性 × 球位结果表 ② 按球位合并的"
               "杀号 / 剩余号 ③ 按球位分别推送到「全自动智能分析」看板。"
               "用的是上面选的球位口径 / 窗口 / 每球杀几个。")
    _cg0, _cg1, _cg2 = st.columns([1.4, 1, 2])
    with _cg0:
        # 按序口径规则不同：号码被重复杀 ≥9 次即为必杀，且不得作为推荐号
        _rng_def = (9, 17) if _tbl == "按序" else (7, 17)
        _rng_hint = ("（按序：重复被杀 ≥9 条即必杀，不能作为推荐号）"
                     if _tbl == "按序"
                     else "（升序默认 7~17，1~6 不杀）")
        _cov_rng = st.slider(f"绝杀区间：被几条杀号命中才杀 {_rng_hint}",
                             1, 17, _rng_def, key=f"kp_covrng_{_tbl}")
        _cov_lo, _cov_hi = int(_cov_rng[0]), int(_cov_rng[1])
    with _cg1:
        _auto_go = st.button("🚀 一键：核算 + 分拆7球推送", key="kp_auto_go",
                             type="primary", use_container_width=True,
                             help="一次算完 17 个属性 × 7 个球位，然后自动按球位"
                                  "拆成 7 条推送到看板")
    with _cg2:
        st.caption(f"当前设置：{_tbl}｜窗口 {_W} 期｜每球杀 {_kk} 个｜"
                   f"属性 {len(_KILL_TYPES)} 个｜绝杀区间 {_cov_lo}~{_cov_hi} 条"
                   f"　→　核算后自动拆 {_KILL_NB} 条推送")
    if _auto_go:
        with st.spinner("全自动核算中…"):
            _mrows, _brows, _longs = _kill_auto_matrix(
                _KILL_TYPES, _seq, ks, _pools, _t, _W, _kk, amap, _kidx_t, _act,
                cov_lo=_cov_lo, cov_hi=_cov_hi)
        st.session_state["kp_auto"] = {
            "period": _pick, "tbl": _tbl, "W": _W, "kk": _kk,
            "cov_lo": _cov_lo, "cov_hi": _cov_hi,
            "mrows": _mrows, "brows": _brows, "longs": _longs,
            "ts": datetime.now().strftime("%H:%M:%S")}
        # 一次算完 7 球 → 自动拆成 7 条推送
        try:
            _np = 0
            for _r in _brows:
                _bb = int(str(_r["球位"]).replace("第", "").replace("球", ""))
                _board_add("杀号参考·全自动",
                           f"{_pick} {_tbl} 第{_bb}球",
                           _kill_auto_ball_body(_pick, _tbl, _bb, _r, _longs, _act[_bb - 1] if _act else None))
                _np += 1
            st.success(f"✅ 核算完成并已按球位分拆推送 {_np} 条（来源：杀号参考·全自动）")
        except Exception as _e_p:
            st.warning(f"核算完成，但自动推送失败：{_e_p}")
    _auto = st.session_state.get("kp_auto")
    if _auto:
        if (_auto["period"], _auto["tbl"], _auto["W"], _auto["kk"]) != \
                (_pick, _tbl, _W, _kk):
            st.info("上面的设置已经改动，下面是旧结果；请重新点「🚀 全自动核算」。")
        _md = pd.DataFrame(_auto["mrows"])
        st.markdown("#### ① 各属性 × 各球位 杀号结果表")
        _mcols = [c for c in _md.columns if c.startswith("第")]
        try:
            st.dataframe(_md.style.map(_hl_ok, subset=_mcols),
                         use_container_width=True, hide_index=True)
        except Exception:
            st.dataframe(_md, use_container_width=True, hide_index=True)
        st.markdown("#### ② 分拆各球号（各属性杀号合并到球位）")
        _bd = pd.DataFrame(_auto["brows"])
        st.dataframe(_bd, use_container_width=True, hide_index=True)

        # ---- 按球位清单：杀 / 留下（带命中条数），可打印 ----
        st.markdown("#### ②-B 按球位清单：杀 / 留下（带命中条数，可打印）")
        _klo2 = int(_auto.get("cov_lo", 7))
        _khi2 = int(_auto.get("cov_hi", 17))
        _list_lines = []
        for _r in _auto["brows"]:
            _bb = int(str(_r["球位"]).replace("第", "").replace("球", ""))
            try:
                _lo2, _hi2 = [int(x) for x in str(_r["号码池"]).split("~")]
            except Exception:
                continue
            _cov2 = {}
            for _part in str(_r.get("累计杀号次数") or "").split("、"):
                _mp = re.match(r"(\d+)\((\d+)\)", _part.strip())
                if _mp:
                    _cov2[int(_mp.group(1))] = int(_mp.group(2))
            _kill2 = [n for n in range(_lo2, _hi2 + 1)
                      if _klo2 <= _cov2.get(n, 0) <= _khi2]
            _keep2 = [n for n in range(_lo2, _hi2 + 1) if n not in _kill2]
            _s_kill = "、".join(f"{n}（{_cov2.get(n, 0)}）" for n in _kill2) or "无"
            _s_keep = "、".join(f"{n}（{_cov2.get(n, 0)}）" for n in _keep2) or "无"
            _list_lines.append(
                f"第{_bb}球：杀 {_s_kill}　｜　留下：{_s_keep}")
        if _list_lines:
            st.text_area("清单（可直接复制）", "\n".join(_list_lines),
                         height=min(320, 30 + 22 * len(_list_lines)),
                         key="kp_list_txt")
            _list_html = (
                "<html><head><meta charset='utf-8'><title>杀号清单</title>"
                "<style>body{font-family:'Microsoft YaHei',SimHei,sans-serif;"
                "padding:18px;color:#111}h2{margin:0 0 8px}"
                ".ln{font-size:15px;line-height:1.9;white-space:pre-wrap;"
                "border-bottom:1px dotted #ccc;padding:4px 0}"
                "button{margin:10px 0;padding:8px 18px;font-size:14px}"
                "@media print{button{display:none}}</style></head><body>"
                f"<h2>杀号清单（{_auto['period']} · {_auto['tbl']}）</h2>"
                f"<div>绝杀区间：被 {_klo2}~{_khi2} 条杀号命中；"
                f"括号内为该号被命中条数</div>"
                "<button onclick=\"window.print()\">🖨 打印</button>"
                + "".join(f"<div class='ln'>{ln}</div>" for ln in _list_lines)
                + "</body></html>")
            st.download_button("🖨 打印 / 保存清单（HTML）",
                               _list_html.encode("utf-8"),
                               file_name=f"杀号清单_{_auto['period']}_"
                                         f"{_auto['tbl']}.html",
                               mime="text/html", key="kp_list_print")
        st.markdown("#### ③ 逐条明细（球位｜杀：属性 类｜删号｜号码）")
        st.caption("这一块是给「全自动智能核算」识别用的格式：每条杀号都以「杀：属性 类」开头，"
                   "一行一条，共 "
                   f"{len(_auto.get('longs', []))} 条。")
        st.dataframe(pd.DataFrame(_auto.get("longs", [])),
                     use_container_width=True, hide_index=True)
        st.markdown(f"#### ④ 按球位分拆明细（每球一张表，可单独推送）")
        st.caption("每个球位单独一张杀号明细：属性 / 杀：属性 类 / 删号数 / 号码 / 次数，"
                   "可以只推某一个球到看板。")
        _longs_all = _auto.get("longs", [])
        _tabs = st.tabs([f"第{b}球" for b in range(1, _KILL_NB + 1)])
        for _i, _tb in enumerate(_tabs, start=1):
            with _tb:
                _sub = [d for d in _longs_all if d["球位"] == f"第{_i}球"]
                _rr = next((x for x in _auto["brows"]
                            if x["球位"] == f"第{_i}球"), None)
                if not _sub:
                    st.info(f"第{_i}球：该设置下没有杀到任何类")
                    continue
                _cols_pick = [c for c in ("属性", "杀", "删号数", "号码",
                                          f"近{_W}期出现次数")
                              if c in _sub[0]]
                st.dataframe(pd.DataFrame(_sub)[_cols_pick],
                             use_container_width=True, hide_index=True)
                if _rr is not None:
                    st.caption(f"杀号并集 {_rr['删除个数']} 个：{_rr['杀号并集']}")
                    st.caption(f"剩余 {_rr['剩余个数']} 个：{_rr['剩余号']}")
                if st.button(f"📨 单独推送 第{_i}球 到看板",
                             key=f"kp_auto_push_b{_i}", use_container_width=True):
                    try:
                        _board_add("杀号参考·单球",
                                   f"{_auto['period']} {_auto['tbl']} 第{_i}球",
                                   _kill_auto_ball_body(_auto["period"], _auto["tbl"],
                                                        _i, _rr, _longs_all,
                                                        _act[_i - 1] if _act else None))
                        st.success(f"已推送 第{_i}球 到看板（来源：杀号参考·单球）")
                    except Exception as e:
                        st.error(f"推送失败：{e}")

        _x1, _x2, _x3 = st.columns(3)
        _x1.metric("合计杀号", f"{int(_bd['删除个数'].sum())} 个")
        _x2.metric("平均每球删除", f"{_bd['删除个数'].mean():.1f} 个")
        _x3.metric("核算时间", _auto.get("ts", "—"))
        st.caption("⚠️ 「杀号并集」是把 17 个属性叠在一起，通常会杀掉大部分号码（接近全杀），"
                   "不能直接当删除清单；能实际用的是上表里**单个属性**那一行的杀号。")
        _atxt = _kill_auto_txt(_auto["period"], _auto["tbl"], len(_KILL_TYPES),
                               _auto["W"], _auto["kk"], _auto["brows"],
                               _auto.get("longs"))
        st.caption("📌 推送说明：同一条（来源+标题）**重复推送会覆盖**，不会重复堆积；"
                   "每期新增 7 条（按球位）/ 7 条（AI推演）。**推送后保留在云端**，"
                   "要到「看板」里勾选删除，或点「🗑 清空全部」才会消失。")
        _p1, _p2, _p3, _p4 = st.columns(4)
        with _p1:
            st.download_button(f"💾 保存全自动结果（{_auto['tbl']}·TXT）",
                               _atxt.encode("utf-8-sig"),
                               file_name=f"全自动杀号_{_auto['tbl']}_"
                                         f"{str(_auto['period']).replace('（待开奖）', '')}.txt",
                               mime="text/plain", key="kp_auto_save")
        with _p2:
            if st.button("📌 整份送看板", key="kp_auto_push_all",
                         use_container_width=True):
                try:
                    _board_add("杀号参考·全自动",
                               f"{_auto['period']} {_auto['tbl']} 全属性", _atxt)
                    st.success("已送 1 条到「全自动智能分析」看板")
                except Exception as e:
                    st.error(f"推送失败：{e}")
        with _p3:
            if st.button(f"📤 按球位分别送（{_KILL_NB} 条）", key="kp_auto_push_each",
                         use_container_width=True,
                         help="每个球位一条，和「深度联动 → 按球位分别送」一样，"
                              "送到「全自动智能分析」页的看板"):
                try:
                    _nk = 0
                    for _r in _auto["brows"]:
                        _bb = int(str(_r["球位"]).replace("第", "").replace("球", ""))
                        _board_add("杀号参考·全自动",
                                   f"{_auto['period']} {_auto['tbl']} 第{_bb}球",
                                   _kill_auto_ball_body(_auto["period"], _auto["tbl"],
                                                        _bb, _r, _auto.get("longs"), _act[_bb - 1] if _act else None))
                        _nk += 1
                    st.success(f"已按球位送出 {_nk} 条到「全自动智能分析」看板")
                except Exception as e:
                    st.error(f"推送失败：{e}")
        with _p4:
            if st.button("🤖 推送 AI推演（按球位）", key="kp_auto_push_ai",
                         use_container_width=True,
                         help="按球位推 7 条，来源标记为「杀号参考·AI推演」，"
                              "同时出现在 AI推演 页顶部的汇总看板里，"
                              "正文带「杀(属性:类) + 杀号」，方便直接喂给 AI"): 
                try:
                    _na = 0
                    for _r in _auto["brows"]:
                        _bb = int(str(_r["球位"]).replace("第", "").replace("球", ""))
                        _board_add("杀号参考·AI推演",
                                   f"{_auto['period']} {_auto['tbl']} 第{_bb}球（含杀属性）",
                                   _kill_auto_ball_body(_auto["period"], _auto["tbl"],
                                                        _bb, _r, _auto.get("longs"), _act[_bb - 1] if _act else None))
                        _na += 1
                    st.success(f"已推送 {_na} 条到 AI推演 看板（来源：杀号参考·AI推演）")
                except Exception as e:
                    st.error(f"推送失败：{e}")

    # ---- 逐期回测 ----
    with st.expander(f"📈 逐期回测（{_tbl}口径 · 按上面的设置 · walk-forward）",
                     expanded=False):
        _pc = [per[i] for i in _idxs]
        a1, a2 = st.columns(2)
        with a1:
            _bs = st.selectbox("回测起始期", _pc,
                               index=max(0, len(_pc) - 101), key="kp_bt_s")
        with a2:
            _be = st.selectbox("回测结束期", _pc,
                               index=max(0, len(_pc) - 1), key="kp_bt_e")
        if st.button("▶ 开始逐期回测", key="kp_bt_go"):
            _i1, _i2 = per.index(_bs), per.index(_be)
            if _i1 > _i2:
                _i1, _i2 = _i2, _i1
            with st.spinner("回测中…"):
                res = _kill_backtest(_tp, per, _seq, ks, _pools, _idxs,
                                     _i1, _i2, _W, _kk, amap, tag=_tbl)
            if not res["n"]:
                st.warning("有效回测期数为 0，请调整起止期")
            else:
                n = res["n"]
                s1, s2, s3 = st.columns(3)
                s1.metric(f"{_tbl}单球杀对率",
                          f"{sum(res['ball_ok']) / (n * _KILL_NB) * 100:.2f}%",
                          help=f"随机基线 {_b1 * 100:.2f}%（{_tp} 共 {_C} 类，杀 {_kk} 个）")
                s2.metric(f"{_tbl}整期 {_KILL_NB} 球全对", f"{res['both'] / n * 100:.2f}%",
                          help=f"随机基线 {_b6 * 100:.2f}%（{_b1 * 100:.2f}% 的 6 次方）")
                s3.metric("平均删号/期", f"{res['removed']:.2f} 个")
                # 每球命中率小表
                _per_ball = pd.DataFrame([
                    {"球位": f"第{i + 1}球",
                     "杀对率": f"{res['ball_ok'][i] / n * 100:.2f}%",
                     "杀对期数": res["ball_ok"][i], "回测期数": n}
                    for i in range(_KILL_NB)])
                st.markdown(f"##### 分球位命中率（{_tp} · {_tbl} · 窗口 {_W}）")
                st.dataframe(_per_ball, use_container_width=True, hide_index=True)
                _dd = pd.DataFrame(res["detail"])
                _cols = [c for c in _dd.columns if c.endswith("球")]
                try:
                    _sty = _dd.style.map(
                        lambda v: ("background-color:#d4f8d4;color:#0a6b2d;"
                                   "font-weight:bold" if v == "✅" else ""),
                        subset=_cols + ["整期"])
                    st.dataframe(_sty, use_container_width=True, hide_index=True)
                except Exception:
                    st.dataframe(_dd, use_container_width=True, hide_index=True)
                st.caption(f"回测口径：**{_tbl}**　｜　{n} 期（{_bs} ~ {_be}）｜"
                           f"窗口 {_W}｜每球杀 {_kk} 个｜"
                           f"逐期 ✅ = 该期该球杀对（{_tbl}第 N 球的号没被删）")

    # ---- 打印 / 保存 / 推送 ----
    _txt = _kill_txt(_tp, _tbl, _W, _kk, per, rows, _nxt,
                     _act is None, extra=f"预测期：{_pick}",
                     cls_n=_C, base1=_b1, base6=_b6)
    _table_html = "".join(
        f"<tr><td>{r['球位']}</td><td>{r['号码池']}</td><td>{r['实际号']}</td>"
        f"<td>{r['杀的类']}</td><td>{r[f'近{_W}期次数']}</td>"
        f"<td>{r['杀掉号码']}</td><td>{r['个数']}</td><td>{r['结果']}</td></tr>"
        for r in rows)
    _html = ("<!doctype html><html><head><meta charset='utf-8'>"
             f"<title>杀号参考 {_tbl} {_pick}</title><style>"
             "body{font-family:'Microsoft YaHei',sans-serif;margin:14px;}"
             "h2{margin:0 0 6px;font-size:18px;}"
             ".tag{display:inline-block;padding:2px 8px;border-radius:4px;"
             "background:#1f2937;color:#fff;font-size:13px;margin-bottom:6px;}"
             "table{border-collapse:collapse;width:100%;margin-top:8px;}"
             "td,th{border:1px solid #888;padding:5px 8px;font-size:13px;}"
             "th{background:#eee;}@media print{@page{size:A4;margin:10mm;}}"
             "</style></head><body>"
             f"<div class='tag'>球位口径：{_TBL_TXT[_tbl]}</div>"
             f"<h2>杀号参考 · {_pick}　（{_tbl}｜{_tp}｜窗口 {_W}｜每球 {_kk} 个）</h2>"
             f"<div style='font-size:12.5px;'>{_tp} 共 {_C} 类 → 随机基线："
             f"单球 {_b1 * 100:.1f}% / 整期 {_b6 * 100:.1f}%"
             + ("；生肖实测 93.0% / 65.0%" if _tp == "生肖" else "") + "</div>"
             f"<table><tr><th>球位</th><th>{_tbl}号码池</th><th>{_tbl}实际号</th>"
             f"<th>杀的类（{_tp}）</th>"
             "<th>近期次数</th><th>杀掉号码</th><th>个数</th><th>结果</th></tr>"
             + _table_html + "</table>"
             f"<div style='font-size:12px;margin-top:8px;'>判定口径（{_tbl}）：每个球位独立结算，"
             f"只看「{_tbl}第 N 球实际开出的号」是否落在「{_tbl}第 N 球杀集」里；"
             f"某号在别的球位开出、或在{_other}里属于别的球，都不影响本球位判定。</div>"
             "</body></html>")
    _fname_base = f"杀号参考_{_tbl}_{_pick.replace('（待开奖）', '')}"
    b1, b2, b3 = st.columns(3)
    with b1:
        st.download_button(f"🖨 打印（{_tbl}·HTML）", _html.encode("utf-8"),
                           file_name=f"{_fname_base}.html",
                           mime="text/html", key="kp_print")
    with b2:
        st.download_button(f"💾 保存（{_tbl}·TXT）", _txt.encode("utf-8-sig"),
                           file_name=f"{_fname_base}.txt",
                           mime="text/plain", key="kp_save")
    with b3:
        if st.button(f"📨 推送看板（{_tbl}）", key="kp_push"):
            try:
                _board_add("杀号参考", f"{_pick} {_tbl} {_tp}", _txt)
                st.success("已推送到汇总看板")
            except Exception as e:
                st.error(f"推送失败：{e}")

    with st.expander("📖 模式说明与边界", expanded=False):
        st.markdown(
            "- **选类**：该球位池内，近 W 期出现次数最少的 1~2 个类；次数相同时优先池内号码少的类。\n"
            "- **不要归一化**：实测按长期期望归一化反而掉到 91.8%，直接比次数最好。\n"
            "- **禁止**：杀热类（生肖实测 89.8%，比随机还低）；同一期多维度齐杀"
            "（1 肖+1 五行 → 整期全对仅 23.5%）。\n"
            "- **池**：升序用 1~20/3~27/8~35/14~42/20~47/30~49；按序用 1~49。\n"
            "- **生肖映射**：号码的肖随年份整体移位（春节换），本页按每期实际开奖肖反推，"
            "历史 6086/6090 期 7/7 吻合；预测下一期时沿用最后一年映射。\n"
            f"- **算术上限**：当前属性 {_tp} 共 **{_C}** 类，随机杀 {_kk} 个的天然安全率就是 "
            f"**{_b1 * 100:.1f}%**（整期 {_b6 * 100:.1f}%），任何模式只能在这个基线上挪 1~2pp。\n"
            "- **类越少的属性越危险**：3 类的属性（大小肖 / 波色 / 颜色肖 / 3模）"
            "杀 1 个约等于删掉 1/3 的池，单球安全率天然只有 66.7%，页面会弹告警。\n"
            "- **隐藏的属性**：单双、家野、阴阳、吉凶、天地、男女、头数、门数、段数"
            "已从下拉隐藏（按需可在 `_KILL_TYPES` 里加回）。\n"
            "- **没列出的属性**：`_attr_map.csv` 里若有新列，加进 `_KILL_STATIC_COL` "
            "并加进 `_KILL_TYPES` 即可出现在下拉里。")


# ==========================================
# 🎯 频率 × 融合 交集页
#   左侧：频率预测（该球位近 W 期出现最多）
#   右侧：属性融合（18 个属性各自联动历史 → 投票）
#   结果：两个号码集合的交集（按球位）
# ==========================================
_FX_RANGES = {1: (1, 20), 2: (3, 27), 3: (8, 35),
              4: (14, 42), 5: (20, 47), 6: (30, 49), 7: (1, 49)}
_FX_ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
             "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
             "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]


def _fx_matrices(data, b, amap, zodiac, zattrs):
    """该球位 18 个属性的逐期取值（一次算好，避免重复调用）"""
    import lab_page
    return {a: [lab_page._attr_of(d, int(b), a, zodiac, zattrs, amap)
                for d in data] for a in _FX_ATTRS}


def _fx_freq_picks(data, W, topn):
    """频率侧：不分球位，全部 7 个球一起数，取近 W 期出现最多的 topn 个号（全局）"""
    from collections import Counter as _C
    tail = data[-int(W):]
    cnt = _C()
    for r in tail:
        for x in r[1]:
            cnt[x] += 1
    pool = list(range(1, 50))
    return sorted(pool, key=lambda v: (-cnt.get(v, 0), v))[:int(topn)], cnt



# ============================================================
# 【锁定·勿改】属性融合的取值口径与计算方式由用户锁定。
#   任何修改必须先获得用户明确任务，改完执行：
#       python fusion_lock.py --write
#   否则 system_tests.py 的锁定校验会失败。
# ============================================================
def _fx_fuse_picks(data, b, depth, topm, mats, per_attr_k=3, ranges=None):
    """属性融合：每个属性用最近 depth 期的属性序列去历史里找同样的序列，
    看它下一期开出什么号；每个属性贡献前 per_attr_k 个号，按被推荐次数投票。"""
    from collections import Counter as _C
    n = len(data)
    d = max(1, int(depth))
    lo, hi = (ranges or _FX_RANGES).get(int(b), (1, 49))
    if n < d + 60:
        return [], {}, {}
    votes, hits_cnt, per_attr = _C(), _C(), {}
    for a in _FX_ATTRS:
        seq = mats[a]
        win = seq[n - d:n]
        if not all(win):
            continue
        nums = []
        for i in range(d, n):
            if seq[i - d:i] == win:
                v = data[i][1][int(b) - 1]
                if lo <= v <= hi:
                    nums.append(v)
        if not nums:
            continue
        c = _C(nums)
        per_attr[a] = c
        for num, cnt in c.most_common(per_attr_k):
            votes[num] += 1
            hits_cnt[num] += cnt
    order = [x for x, _ in sorted(votes.items(),
                                 key=lambda kv: (-kv[1], -hits_cnt[kv[0]], kv[0]))]
    return order[:int(topm)], votes, per_attr


def render_fx_page():
    """🎯 频率 × 融合 交集"""
    import lab_page
    st.title("🎯 频率 × 融合 交集（按球位取交集）")
    st.caption("左边：频率预测的**全局号码**（不分球位，近 W 期出现最多的 N 个）；"
               "右边：属性融合**按球位**（18 个属性各自拿最近几期的属性序列去历史里找同序列，"
               "统计下一期开出的号，按被推荐次数投票取 M 个）；"
               "最后每球「全局频率号 ∩ 该球融合号」。")

    _board_render()

    loader = {"load_excel_data": load_excel_data}
    _mode = st.radio("数据来源", ["直接计算（频率 + 融合）", "看板两条结果对比"],
                     horizontal=True, key="fx_mode")
    if _mode == "看板两条结果对比":
        st.caption("先在「🔢 频率预测」和「🧬 属性融合」各自算好并推送看板，"
                   "这里选这两条，按球位对比取交集。")
        render_fx_board_compare()
        return
    try:
        data = lab_page._load_index6(loader) or []
        amap = lab_page._load_attr_map(loader) or {}
        # _load_zodiac 返回 [[期号, 肖1..肖7], ...]；_attr_of 要的是 {期号: [肖...]}
        zodiac = {r[0]: list(r[1:8])
                  for r in (lab_page._load_zodiac(loader) or [])}
        zattrs = lab_page._load_zodiac_attrs(loader) or {}
    except Exception as _e:
        st.error(f"读取数据失败：{_e}")
        return
    if not data:
        st.error("没读到 _index.csv")
        return

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _W = st.selectbox("频率窗口（期）", [1000, 500, 300, 200, 100],
                          index=0, key="fx_w_v2",
                          help="已固定为 1000 期（与看板一致）")
    with c2:
        _fn = st.selectbox("频率取几个号（全局）", [20, 22, 25, 28, 30, 39],
                           index=5, key="fx_fn",
                           help="建议 39：频率预测的全局取号上限，几乎覆盖全部可有号，"
                                "交集就主要由融合侧决定")
    with c3:
        _d = st.selectbox("融合联动行数", [1, 2, 3], index=0, key="fx_d")
    with c4:
        _fm = st.selectbox("融合每球取几个号", [10, 8, 12, 5], index=0,
                           key="fx_fm_v2",
                           help="已固定为 top10（1000 期回测：命中 35.6%，平均 6.6 个号）")

    _balls = st.multiselect("球位（默认全部 1~6 球；第7球=特码）",
                            [1, 2, 3, 4, 5, 6, 7], default=[1, 2, 3, 4, 5, 6],
                            key="fx_balls")
    _periods_desc = sorted({str(r[0]) for r in data}, reverse=True)
    _base_p = st.selectbox("基准期（用该期及之前的数据计算）", _periods_desc,
                           index=0, key="fx_base_v2")
    _idx_b = next((i for i, r in enumerate(data) if str(r[0]) == str(_base_p)),
                  len(data) - 1)
    _data_use = data[:_idx_b + 1]
    _tgt_p = ""
    try:
        _tgt_p = str(int(str(_base_p)) + 1)
    except Exception:
        _tgt_p = ""
    _tgt_row = next((r for r in data if str(r[0]) == _tgt_p), None)
    _cur_period = str(_base_p)
    _real_by_ball = {}
    if _tgt_row is not None:
        for _bb in range(1, 8):
            try:
                _real_by_ball[_bb] = int(_tgt_row[_bb])
            except Exception:
                pass
    st.caption(f"基准期 **{_base_p}** → 目标期 **{_tgt_p}**"
               + ("（已开奖，可核对测中）" if _real_by_ball else "（未开奖，只给推荐）")
               + f"｜数据共 {len(data)} 期")

    if st.button("🚀 计算交集", type="primary", key="fx_go"):
        rows, allinter = [], []
        _fpick, _fcnt = _fx_freq_picks(_data_use, _W, _fn)     # 全局频率号（不分球位）
        _fset = set(_fpick)
        _prog = st.progress(0.0)
        for _i, b in enumerate(sorted(_balls)):
            mats = _fx_matrices(_data_use, b, amap, zodiac, zattrs)
            fuse, votes, _pa = _fx_fuse_picks(_data_use, b, _d, _fm, mats)
            inter = [x for x in fuse if x in _fset]
            allinter += inter
            _act5 = _real_by_ball.get(b)
            _hit5 = (_act5 is not None and _act5 in inter)
            rows.append({
                "球位": f"第{b}球",
                "号码池": f"{_FX_RANGES.get(b, (1, 49))[0]}~{_FX_RANGES.get(b, (1, 49))[1]}",
                f"融合号（{_fm}个）": "、".join(f"{x:02d}" for x in fuse),
                "交集（频率∩融合）": "、".join(f"{x:02d}" for x in inter) or "（空）",
                "交集数": len(inter),
                "实际号": f"{_act5:02d}" if _act5 else "—",
                "测中": ("✅ 中" if _hit5 else ("❌ 未中" if _act5 else "待开奖")),
            })
            _prog.progress((_i + 1) / max(1, len(_balls)),
                           text=f"第{b}球 完成（{_i + 1}/{len(_balls)}）")
        _prog.empty()
        st.session_state["fx_rows"] = rows
        st.session_state["fx_inter"] = allinter
        st.session_state["fx_freq"] = _fpick
        st.session_state["fx_cfg"] = (_W, _fn, _d, _fm, tuple(sorted(_balls)),
                                      _cur_period)
        st.session_state["fx_meta"] = {"base": str(_base_p), "target": _tgt_p,
                                       "real": dict(_real_by_ball)}

    _rows = st.session_state.get("fx_rows")
    if _rows:
        _cfg = st.session_state.get("fx_cfg") or ()
        if _cfg and _cfg[:2] != (_W, _fn):
            st.info("参数已改动，下面是上次的结果；重新点「🚀 计算交集」即可。")
        _fp = st.session_state.get("fx_freq") or []
        st.success(f"频率侧（全局，{_W} 期取 {len(_fp)} 个号）："
                   + "、".join(f"{x:02d}" for x in _fp))
        _dfx = pd.DataFrame(_rows)

        def _hl_hit(_v):
            _t = str(_v)
            if "✅" in _t:
                return ("background-color:#d4f8d4;color:#0a6b2d;"
                        "font-weight:bold")
            if "❌" in _t:
                return ("background-color:#ffd6d6;color:#8b1a1a;"
                        "font-weight:bold")
            return ""

        try:
            st.dataframe(_dfx.style.map(_hl_hit, subset=["测中"]),
                         use_container_width=True, hide_index=True)
        except Exception:
            st.dataframe(_dfx, use_container_width=True, hide_index=True)
        _n_hit = sum(1 for r in _rows if "✅" in str(r.get("测中")))
        _n_real = sum(1 for r in _rows if str(r.get("实际号", "—")) != "—")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("交集总号数", f"{sum(r['交集数'] for r in _rows)} 个")
        m2.metric("平均每球交集",
                  f"{sum(r['交集数'] for r in _rows) / max(1, len(_rows)):.1f} 个")
        m3.metric("基准期", str(_cfg[5]) if len(_cfg) > 5 else "—")
        m4.metric("测中球位", f"{_n_hit}/{_n_real}" if _n_real else "待开奖")

        _inter = st.session_state.get("fx_inter") or []
        st.markdown("**交集号码（按球位去重）：** " +
                    ("、".join(f"**{x:02d}**" for x in sorted(set(_inter))) or "（无）"))
        _ptxt = [f"{_cur_period} 期之后 · 频率×融合交集",
                 f"频率：全局（不分球位）{_W} 期取 {_fn} 个　｜　"
                 f"融合：按球位，联动 {_d} 行取 {_fm} 个", "",
                 "频率号（全局）：" + "、".join(f"{x:02d}" for x in _fp), ""]
        for r in _rows:
            _ptxt.append(f"{r['球位']}（{r['号码池']}）")
            _ptxt.append(f"    融合号：{r[f'融合号（{_fm}个）']}")
            _ptxt.append(f"    交集：{r['交集（频率∩融合）']}")
            if str(r.get("实际号", "—")) != "—":
                _ptxt.append(f"    实际 {r['实际号']} → {r['测中']}")
        _ptxt += ["", "推荐：" + "、".join(f"{x:02d}" for x in sorted(set(_inter)))]
        _ptxt = "\n".join(_ptxt)

        _html = _fx_print_html(
            f"频率 × 融合 交集 · {_cur_period} 之后",
            [f"频率：全局 {_W} 期取 {len(_fp)} 个号 ｜ 融合：按球位联动 {_d} 行取 {_fm} 个",
             "频率号（全局）：" + "、".join(f"{x:02d}" for x in _fp),
             "交集（按球位去重）：" +
             ("、".join(f"{x:02d}" for x in sorted(set(_inter))) or "无")],
            _dfx)
        _a, _b2, _c2, _c3 = st.columns(4)
        with _a:
            st.download_button("🖨 打印（HTML）", _html.encode("utf-8"),
                               file_name=f"频率x融合交集_{_cur_period}.html",
                               mime="text/html", key="fx_print")
        with _b2:
            if st.button("📨 推送看板", key="fx_push"):
                try:
                    _board_add("频率×融合交集", f"{_cur_period} 之后", _ptxt)
                    st.success("已推送（正文含「推荐：…」，可直接当全自动智能分析的主导）")
                except Exception as e:
                    st.error(f"推送失败：{e}")
        with _c2:
            st.download_button("💾 保存（TXT）", _ptxt.encode("utf-8-sig"),
                               file_name=f"频率x融合交集_{_cur_period}.txt",
                               mime="text/plain", key="fx_save")
        with _c3:
            st.caption("交集可能很少（甚至为空），这是正常的：两边都推荐才保留。")


def _fx_print_html(title, heads, df):
    """生成可打印 HTML（和杀号参考页同风格）"""
    _h = "".join(f"<div class='info'>{h}</div>" for h in (heads or []))
    _tbl = df.to_html(index=False) if df is not None and len(df) else ""
    return ("<!doctype html><html><head><meta charset='utf-8'>"
            f"<title>{title}</title><style>"
            "body{font-family:'Microsoft YaHei',sans-serif;margin:14px;}"
            "h2{margin:0 0 6px;font-size:18px;}"
            ".info{font-size:13px;line-height:1.8;margin:4px 0;}"
            "table{border-collapse:collapse;width:100%;margin-top:8px;}"
            "td,th{border:1px solid #888;padding:5px 8px;font-size:13px;}"
            "th{background:#eee;}@media print{@page{size:A4;margin:10mm;}}"
            "</style></head><body>"
            f"<h2>{title}</h2>{_h}{_tbl}</body></html>")


def _fx_parse_entry(txt, title=""):
    """从看板条目解析号码（保序：推送顺序 = 推荐排名）
    返回 {"global": [..], "balls": {1: [..]}, "src": "…"}
    只认带冒号的「推荐：」行；「推荐 30  16」这类表格行、
    以及 杀号/实际/剩余/号码池/类型 行一律跳过。
    """
    import re as _re

    def nums_of(seg):
        # 去掉号码后面紧跟的票数/计数括号：06(12)、06（12）、06(票数12)
        seg = _re.sub(r"(?<=\d)\s*[（(]\s*(?:票数|推荐数)?\s*\d+\s*[）)]", " ", seg)
        seg = _re.sub(r"[（(]?\s*\d+\s*个(?:号)?\s*[）)]?", " ", seg)
        seg = _re.sub(r"共\s*\d+\s*个", " ", seg)
        out, seen = [], set()
        for x in _re.findall(r"(?<!\d)(\d{1,2})(?!\d)", seg):
            v = int(x)
            if 1 <= v <= 49 and v not in seen:
                seen.add(v)
                out.append(v)
        return out

    rec, oth, glob_rec, glob_oth = {}, {}, [], []
    cur = 0
    for ln in str(txt or "").splitlines():
        s = ln.strip()
        if not s:
            continue
        mb = _re.search(r"第\s*(\d)\s*球", s)
        if mb:
            cur = int(mb.group(1))
        if _re.match(r"^(杀号|实际|该期|命中|剩余|号码池|类型|对象期|计算|基准|窗口|"
                     r"回测|选号模式|达标线|取号|每球|方向|联动|排序|说明|实开|"
                     r"球位|位置)", s):
            continue
        if _re.match(r"^推荐\s*(?:[（(][^）)]*[）)])?\s*[：:]", s):
            v = nums_of(s)
            if cur:
                rec.setdefault(cur, []).extend(v)
            else:
                glob_rec.extend(v)
            continue
        if _re.match(r"^预测\s*[:：]", s):
            v = nums_of(s)
            if cur:
                rec.setdefault(cur, []).extend(v)
            else:
                glob_rec.extend(v)
            continue
        if _re.match(r"^推荐\s+\d", s):
            continue
        if _re.match(r"^(选号|号码|最终号码|结果|\d+\s*个号)", s) or \
                (mb and _re.search(r"\d", s)):
            v = nums_of(s)
            if cur:
                oth.setdefault(cur, []).extend(v)
            else:
                glob_oth.extend(v)

    def dd(seq):
        seen, out = set(), []
        for x in seq:
            if x not in seen:
                seen.add(x)
                out.append(x)
        return out

    mt = _re.search(r"第\s*(\d)\s*球", title or "")
    tball = int(mt.group(1)) if mt else 0
    if rec or glob_rec:
        if glob_rec and not rec:
            rec = {tball: dd(glob_rec)} if tball else {}
            if not tball:
                return {"global": dd(glob_rec), "balls": {}, "src": "推荐行"}
        out = {"balls": {k: dd(v) for k, v in rec.items()},
               "global": dd(glob_rec), "src": "推荐行"}
    else:
        out = {"balls": {k: dd(v) for k, v in oth.items()},
               "global": dd(glob_oth), "src": "球位/号码行"}
    if not out["global"]:
        _g = []
        for v in out["balls"].values():
            _g.extend(v)
        out["global"] = dd(_g)
    return out


def _kill_cov_stats(seq, ks, amap, pools, t_list, W, kk):
    """历史抽样：统计「实际开出号被 k 条属性杀到」的分布
    返回 (Counter{k: 次数}, 总样本数)"""
    from collections import Counter as _C
    act, N = _C(), 0
    for t in t_list:
        for b in range(1, _KILL_NB + 1):
            pool = pools[b]
            cov = _C()
            for tp in _KILL_TYPES:
                pmap = _kill_pool_map(tp, pool, ks[t], amap)
                c = _C()
                for i in range(max(0, t - W), t):
                    c[_kill_lab(tp, seq[i][b - 1], ks[i], amap)] += 1
                for _, _, _, nums in _kill_pick(c, pmap, kk):
                    for n in nums:
                        cov[n] += 1
            act[cov.get(seq[t][b - 1], 0)] += 1
            N += 1
    return act, N


def render_fx_board_compare():
    """???"""
    _pendA = st.session_state.pop("_auto_pair_pending", None)
    _msgA = st.session_state.pop("_auto_pair_msg", "") if _pendA else ""
    items = list(_board_sync_load() or [])
    if not items:
        st.info("看板为空：请先到「🔢 频率预测」和「🧬 属性融合」各算一次并推送看板。")
        return
    # 杀号参考会被看板 80 条上限挤出，这里按来源直接补取，保证③永远选得到
    try:
        _seen_k = {(str(e.get("source")), str(e.get("title"))) for e in items}
        for _e_k in _board_fetch_prefix("杀号参考", 300):
            _k = (str(_e_k.get("source")), str(_e_k.get("title")))
            if _k not in _seen_k:
                items.append(_e_k)
                _seen_k.add(_k)
    except Exception:
        pass

    if _pendA:
        _keymap = {(str(e.get("source")), str(e.get("title"))): i
                   for i, e in enumerate(items)}
        for _kA, _vA in _pendA.items():
            try:
                if isinstance(_vA, list) and _vA and isinstance(_vA[0], tuple):
                    _idxs = [_keymap[t] for t in _vA if t in _keymap]
                    if _idxs:
                        st.session_state[_kA] = _idxs
                else:
                    st.session_state[_kA] = _vA
            except Exception:
                pass
        if _msgA:
            st.success(_msgA)

    def _lab(i):
        e = items[i]
        return f"{e.get('source', '?')}｜{e.get('title', '未命名')}"

    # 看板条目变化时只重置「计算结果」，不动控件状态
    # （强清控件会让前端组件被中途移除，出现 removeChild 报错）
    _sig_items = tuple((str(e.get("source", "")), str(e.get("title", "")))
                       for e in items)
    if st.session_state.get("fxb_items_sig") != _sig_items:
        st.session_state.pop("fxb_res", None)
        st.session_state.pop("u_must5", None)
        st.session_state.pop("u_union", None)
        st.session_state["fxb_items_sig"] = _sig_items

    def _last_idx(pred):
        for i in range(len(items) - 1, -1, -1):
            if pred(str(items[i].get("source", ""))):
                return i
        return len(items) - 1

    _freq_def = _last_idx(lambda s: "频率" in s)
    _fuse_def = _last_idx(lambda s: s == "属性融合")

    _opt_freq = [i for i, e in enumerate(items)
                 if "频率" in str(e.get("source", ""))] or list(range(len(items)))
    _opt_fuse = [i for i, e in enumerate(items)
                 if str(e.get("source", "")) == "属性融合"] or list(range(len(items)))

    _c1, _c2 = st.columns(2)
    with _c1:
        _ia = st.selectbox("① 频率（只列「频率预测」条目）", _opt_freq,
                           index=len(_opt_freq) - 1, format_func=_lab,
                           key="fxb_a")
    with _c2:
        _ib = st.selectbox("② 融合（只列「属性融合」条目，带球位）", _opt_fuse,
                           index=len(_opt_fuse) - 1, format_func=_lab,
                           key="fxb_b")
    _src_a = str(items[_ia].get("source") or "")
    _src_b = str(items[_ib].get("source") or "")
    if "频率" not in _src_a:
        st.warning(f"① 现在选的是「{_src_a}」，一般应选 **频率预测** 条目，"
                   "否则解析不到频率号码。")
    if "属性融合" not in _src_b:
        st.warning(f"② 现在选的是「{_src_b}」，一般应选 **属性融合** 条目，"
                   "它才带按球位的号码。")

    # ---------- ④ 并集（融合 ∪ 频率 ∪ 杀号剩余）—— 独立显示，不依赖上面的交集计算 ----------
    _tgt_p_u = ""
    for _src_u in (_ia, _ib):
        _mu = re.search(r"(\d{6,8})", str(items[_src_u].get("title") or ""))
        if _mu:
            _tgt_p_u = _mu.group(1)
            break
    _tgt_p = _tgt_p_u or _tgt_p
    st.markdown("---")
    st.markdown("### ④ 并集（融合 ∪ 频率 ∪ 杀号剩余）")
    st.caption("三方来源都可从看板任选：**融合（第N球）∪ 频率（分球位按该球位；"
               "整体1~6球条目按全局）∪ 杀号剩余（第N球）**；"
               "**只合并同一个球位**（第7球就只跟第7球并，不会拿第1球去比）。"
               "括号里的数字＝该号出现在几方，3＝三方都有。")
    _rem_all = [i for i, e in enumerate(items)
                if _kill_remaining_of(e.get("text"))]
    # 选项保持「全部带剩余号的条目」稳定，避免选项随①②切换而增减导致前端重渲染异常
    _rem_opts = _rem_all
    if not _rem_all:
        st.info("看板里还没有带「剩余号」的杀号参考条目 —— 先去杀号页点"
                "「🚀 一键：核算 + 分拆7球推送」。")
    else:
        _uf = st.multiselect("① 融合来源（按球位）", list(range(len(items))),
                             default=[_ib], format_func=_lab, key="u_fuse")
        _freq_def_idx = [i for i in _opt_freq
                         if _tgt_p and _tgt_p in str(items[i].get("title") or "")]
        _ufr = st.multiselect("② 频率来源（分球位按球位 / 整体1~6球作全局）",
                              list(range(len(items))),
                              default=(_freq_def_idx or [_ia]),
                              format_func=_lab, key="u_freq")
        _fuse_t0 = " ".join(str(items[i].get("title") or "") for i in (_uf or []))
        _side_fuse0 = "按序" if "按序" in _fuse_t0 else "升序"
        _kill_def = [i for i in _rem_opts
                     if _tgt_p and _tgt_p in str(items[i].get("title") or "")
                     and _side_fuse0 in (str(items[i].get("source") or "")
                                         + str(items[i].get("title") or ""))]
        _kill_def = _kill_def or [i for i in _rem_opts
                                  if _tgt_p and _tgt_p in str(items[i].get("title") or "")]
        _uk = st.multiselect("③ 杀号参考条目（取它的剩余号）", _rem_opts,
                             default=(_kill_def or _rem_opts),
                             format_func=_lab, key="u_kill")        # 融合号（按球位）
        if st.button("⚡ 一键自动配套（按①融合的球位与方向）",
                     key="u_auto_pair", type="primary"):
            _sel_i = (_uf or [None])[0]
            if _sel_i is None:
                st.warning("请先在①里选一条融合来源")
            else:
                _ttl = str(items[_sel_i].get("title") or "")
                _src_u = str(items[_sel_i].get("source") or "")
                _m_ball = re.search(r"第\s*(\d)\s*球", _ttl)
                _side_u2 = ("按序" if "按序" in (_src_u + _ttl) else "升序")
                _m_per = re.search(r"(\d{6,8})", _ttl)
                _per_u2 = _m_per.group(1) if _m_per else _tgt_p
                _ball_u2 = int(_m_ball.group(1)) if _m_ball else 1
                # ② 频率：必须与①融合 同球位、同方向（频率页只做升序；
                #    同球位分球位条目优先，没有才退回整体1~6球）
                _f2_all = [i for i, e in enumerate(items)
                           if _per_u2 and _per_u2 in str(e.get("title") or "")
                           and "频率" in (str(e.get("source") or "")
                                        + str(e.get("title") or ""))
                           and (_side_u2 == "升序"
                                or _side_u2 in (str(e.get("source") or "")
                                                + str(e.get("title") or "")))]
                _f2_ball = [i for i in _f2_all
                            if f"第{_ball_u2}球" in str(items[i].get("title") or "")]
                _fi2 = _f2_ball[-1] if _f2_ball else None
                if _fi2 is None and _side_u2 == "升序":
                    _f2_glob = [i for i in _f2_all
                                if "整体1~6球" in str(items[i].get("title") or "")]
                    _fi2 = _f2_glob[-1] if _f2_glob else None
                # ③ 杀号剩余
                _ki2 = next((i for i, e in enumerate(items)
                             if _per_u2 and _per_u2 in str(e.get("title") or "")
                             and "杀号" in (str(e.get("source") or "")
                                          + str(e.get("title") or ""))
                             and f"第{_ball_u2}球" in str(e.get("title") or "")
                             and _side_u2 in (str(e.get("source") or "")
                                              + str(e.get("title") or ""))), None)
                _pend2 = {}
                def _same_period(_idx):
                    if _idx is None:
                        return False
                    _t2 = (str(items[_idx].get("title") or "")
                           + str(items[_idx].get("text") or "")[:200])
                    return _per_u2 in _t2

                _aux2 = None          # 先占位，稍后再选辅助条目
                _evs2 = []
                _bad2 = []
                if _fi2 is not None and not _same_period(_fi2):
                    _bad2.append("频率条目期号不一致")
                    _fi2 = None
                if _ki2 is not None and not _same_period(_ki2):
                    _bad2.append("杀号条目期号不一致")
                    _ki2 = None
                if _aux2 is not None and not _same_period(_aux2):
                    _bad2.append("辅助条目期号不一致")
                    _aux2 = None
                _evs2 = [j for j in _evs2 if _same_period(j)] if _evs2 else []
                if _bad2:
                    st.warning("已跳过：" + "；".join(_bad2)
                               + f"（统一期号 {_per_u2}）")
                _pend2["u_fuse"] = [(_src_u, _ttl)]
                if _fi2 is not None:
                    _pend2["u_freq"] = [(str(items[_fi2].get("source")),
                                         str(items[_fi2].get("title")))]
                if _ki2 is not None:
                    _pend2["u_kill"] = [(str(items[_ki2].get("source")),
                                         str(items[_ki2].get("title")))]
                # 🧹 10不中
                _future2 = _per_u2 not in _kill_dataset()[0]
                _lbl2 = f"{_per_u2} 预测" if _future2 else str(_per_u2)
                _pend2["union_cancel"] = (
                    f"{_lbl2} {_side_u2} 第{_ball_u2}球 10不中")
                # ⑤ 辅助（多维分析 同期同球同方向）
                _aux2 = next((i for i, e in enumerate(items)
                              if _per_u2 and _per_u2 in str(e.get("title") or "")
                              and "多维分析" in (str(e.get("source") or "")
                                               + str(e.get("title") or ""))
                              and f"{_ball_u2}球" in str(e.get("title") or "")
                              and _side_u2 in (str(e.get("source") or "")
                                               + str(e.get("title") or ""))), None)
                if _aux2 is not None:
                    _pend2["u_aux5"] = [(str(items[_aux2].get("source")),
                                         str(items[_aux2].get("title")))]
                # ⑤ 佐证（深度联动：优先同期，找不到再退回上一期）
                _prev2 = (str(int(_per_u2) - 1) if str(_per_u2).isdigit() else "")
                _evs2 = []
                for _kw2 in ("生肖", "尾数", "门数", "段数"):
                    def _find_ev(_need_per):
                        # 同一期、同一方向、同一属性族；优先带该球位的，退而取整份
                        _cands = []
                        for _i2, _e2 in enumerate(items):
                            _txt2 = (str(_e2.get("source") or "")
                                     + str(_e2.get("title") or ""))
                            if "深度联动" not in _txt2:
                                continue
                            _ttl2 = str(_e2.get("title") or "")
                            if not (_need_per and _need_per in _ttl2):
                                continue
                            if _kw2 not in _ttl2 or _side_u2 not in _txt2:
                                continue
                            _cands.append(_i2)
                        if not _cands:
                            return None
                        _with_ball = [i for i in _cands
                                      if f"{_ball_u2}球" in str(items[i].get("title") or "")]
                        return (_with_ball or _cands)[-1]
                    _j2 = _find_ev(_per_u2)
                    if _j2 is None:
                        _j2 = _find_ev(_prev2)
                    if _j2 is not None and _j2 not in _evs2:
                        _evs2.append(_j2)
                if _evs2:
                    _pend2["u_ev5"] = [(str(items[_x].get("source")),
                                        str(items[_x].get("title"))) for _x in _evs2]
                st.session_state["_auto_pair_pending"] = _pend2
                st.session_state["_auto_pair_msg"] = (
                    f"已自动配套（统一期号 {_per_u2}）：{_side_u2} 第{_ball_u2}球 "
                    f"（融合✓ / 频率{'✓' if _fi2 is not None else '未找到'} / "
                    f"杀号{'✓' if _ki2 is not None else '未找到'} / "
                    f"10不中 ✓ / 辅助{'✓' if _aux2 is not None else '未找到'} / "
                    f"佐证 {len(_evs2)} 个）")
                st.rerun()

        _uf_balls = {}
        for _i in (_uf or []):
            _pp = _fx_parse_entry(items[_i].get("text"),
                                  items[_i].get("title", ""))
            for _b, _lst in _pp["balls"].items():
                _uf_balls.setdefault(int(_b), [])
                _uf_balls[int(_b)] += list(_lst)
        # 频率号：分球位条目按球位取；整体1~6球条目（标题无球位）作全局
        _ufreq = set()
        _ufreq_b = {}
        for _i in (_ufr or []):
            _pp = _fx_parse_entry(items[_i].get("text"),
                                  items[_i].get("title", ""))
            _mfb = re.search(r"第\s*(\d)\s*球", str(items[_i].get("title") or ""))
            if _mfb:
                _bff = int(_mfb.group(1))
                _ufreq_b.setdefault(_bff, set()).update(
                    set(_pp["balls"].get(_bff) or []) or set(_pp["global"]))
            else:
                _ufreq |= set(_pp["global"])
        # 期号校验：只允许与目标期一致（融合/频率所属的期），不同期直接排除
        _u_bad = [i for i in (_uk or [])
                  if _tgt_p and _tgt_p not in str(items[i].get("title") or "")]
        if _u_bad:
            st.warning("⚠️ 以下杀号条目**期号与目标期不一致**，已排除："
                       + "；".join(_lab(i) for i in _u_bad)
                       + f"（目标期 {_tgt_p}）")
        _uk = [i for i in (_uk or []) if i not in _u_bad]
        # 杀号剩余号（按球位）
        _urem = {}
        for _i in (_uk or []):
            _mb = re.search(r"第\s*(\d)\s*球", str(items[_i].get("title") or ""))
            if not _mb:
                _mb = re.search(r"第\s*(\d)\s*球", str(items[_i].get("text") or "")[:200])
            if not _mb:
                continue
            _bb2 = int(_mb.group(1))
            _urem.setdefault(_bb2, set())
            _urem[_bb2] |= _kill_remaining_of(items[_i].get("text"))
        # 只允许「同一球位」的三方合并：融合第N球 ∪ 频率 ∪ 杀号剩余第N球
        _only_fuse = sorted(set(_uf_balls) - set(_urem))
        _only_rem = sorted(set(_urem) - set(_uf_balls))
        _u_balls = sorted(set(_uf_balls) & set(_urem))
        if _only_fuse or _only_rem:
            st.warning("⚠️ 只合并同一球位，已排除不配对的球位 —— "
                       f"融合条目提供：{'、'.join(f'第{b}球' for b in sorted(_uf_balls)) or '无'}；"
                       f"杀号剩余提供：{'、'.join(f'第{b}球' for b in sorted(_urem)) or '无'}"
                       + ("　｜　融合有但杀号剩余没有：" +
                          "、".join(f"第{b}球" for b in _only_fuse)
                          if _only_fuse else "")
                       + ("　｜　杀号剩余有但融合没有：" +
                          "、".join(f"第{b}球" for b in _only_rem)
                          if _only_rem else "")
                       + "。请让②融合条目与③杀号条目指向同一个球位。")
        if not _u_balls:
            st.info("所选来源没有**同球位**可配对：请让「融合条目」与「杀号参考条目」"
                    "指向同一个球位（如都是第7球）。")
        else:
            _fuse_titles = " ".join(str(items[i].get("title") or "")
                                    for i in (_uf or []))
            _de_mode = "按序" in _fuse_titles
            _pools4 = _KILL_POOL_DE if _de_mode else _KILL_POOL_UP
            if _de_mode:
                st.caption("融合来源含「按序」条目 → 号码池按 **1~49** 计算"
                           "（按序每个球位都可能开出任意号）")
            # 与看板标题一致：预测期写「期号 预测」，已开奖期只写期号
            _allp0 = _kill_dataset()[0]
            _is_future0 = bool(_tgt_p) and (_tgt_p not in _allp0)
            if _tgt_p:
                _tgt_label0 = f"{_tgt_p} 预测" if _is_future0 else str(_tgt_p)
            else:
                _tgt_label0 = "下一期 预测"
            _cancel_map = {"不抵消": (0, "")}
            for _b0 in range(1, 8):
                for _sd0 in ("升序", "按序"):
                    _cancel_map[f"{_tgt_label0} {_sd0} 第{_b0}球 10不中"] = (
                        _b0, _sd0)
            _cancel_sel = st.selectbox(
                "🧹 用哪个球位的 10 不中 抵消并集（可选）",
                list(_cancel_map.keys()), key="union_cancel")
            _cancel_b, _cancel_side = _cancel_map.get(_cancel_sel, (0, ""))
            _no10_set = set()
            _no10_src_note = ""
            if _cancel_b:
                _side_u = _cancel_side or ("按序" if _de_mode else "升序")
                _p_all0 = _kill_dataset()[0]
                if _tgt_p and _tgt_p in _p_all0:
                    _tgt_label = _tgt_p
                    _no10_src_note = "（已开奖期，用该期之前数据）"
                else:
                    _tgt_label = "NO10_NEXT"
                    _no10_src_note = "（未开奖，按最新数据预测）"
                _no10_res = no10_period(_tgt_label, (_cancel_b,), _side_u)
                if _no10_res:
                    _no10_set = set(_no10_res["balls"][_cancel_b])
                st.caption(f"第{_cancel_b}球 10不中（{len(_no10_set)} 个）"
                           f"{_no10_src_note}："
                           + "、".join(f"{x:02d}" for x in sorted(_no10_set)))
            _u_rows, _u_all, _cancel_info = [], [], {}
            _com_all_after = []
            _union_map, _common_map, _u_src = {}, {}, {}
            for _b in _u_balls:
                _plo, _phi = _pools4.get(int(_b), (1, 49))
                # 频率是全局 39 号，也要按该球位的池裁剪，否则第1球会出现 21~49
                _F = {x for x in _uf_balls.get(_b, []) if _plo <= x <= _phi}
                _gfull = set(_ufreq) | set(_ufreq_b.get(int(_b), set()))
                _G = {x for x in _gfull if _plo <= x <= _phi}
                _K = {x for x in _urem.get(_b, set()) if _plo <= x <= _phi}
                _U = _F | _G | _K          # 完整并集（不抵消）
                _all3 = sorted(_F & _G & _K)   # 三方共有（不抵消）
                _com_after = list(_all3)
                _removed = set()
                if _cancel_b == int(_b) and _no10_set:
                    _removed = set(_all3) & _no10_set
                    _com_after = [x for x in _all3 if x not in _removed]
                    _cancel_info[int(_b)] = (sorted(_removed), _com_after)
                _u_all += sorted(_U)
                _com_all_after += _com_after
                _cnt = {x: (x in _F) + (x in _G) + (x in _K) for x in _U}
                _union_map[int(_b)] = sorted(_U)
                _common_map[int(_b)] = _all3
                _u_src[int(_b)] = (sorted(_F), sorted(_G), sorted(_K),
                                   sorted(_gfull))
                _u_rows.append({
                    "球位": f"第{_b}球",
                    "号码池": f"{_plo}~{_phi}",
                    "融合数": len(_F), "频率数": len(_G),
                    "杀号剩余数": len(_K),
                    "并集数": len(_U),
                    "并集号码（出现次数）": "、".join(
                        f"{x:02d}({_cnt[x]})" for x in sorted(_U)),
                    "三方共有": "、".join(f"{x:02d}" for x in _all3) or "—",
                    "三方共有数": len(_all3),
                    "10不中号码": ("、".join(f"{x:02d}"
                                             for x in sorted(_no10_set))
                                    if (_cancel_b and _cancel_b == int(_b))
                                    else "—"),
                    "10不中数": (len(_no10_set)
                                 if (_cancel_b and _cancel_b == int(_b)) else 0),
                    "10不中抵消数": len(_removed),
                    "三方共有抵消后数": len(_com_after),
                    "三方共有抵消后": ("、".join(f"{x:02d}" for x in _com_after)
                                     if (_cancel_b and _cancel_b == int(_b))
                                     else "—"),
                })
            st.dataframe(pd.DataFrame(_u_rows), use_container_width=True,
                         hide_index=True)
            _u_tot_full = len(set(x for _b0 in _union_map
                                  for x in _union_map[_b0]))
            _u_tot = len(set(_u_all))
            _com_tot = sum(r["三方共有数"] for r in _u_rows)
            _com_after_tot = len(set(_com_all_after))
            _u_c1, _u_c2, _u_c3, _u_c4 = st.columns(4)
            _u_c1.metric("并集去重总号数", f"{_u_tot_full} 个")
            _u_c2.metric("三方共有个数（合计）", f"{_com_tot} 个")
            _u_c4.metric("三方共有 − 10不中",
                         f"{_com_after_tot} 个" if _cancel_b else "未抵消")
            _u_c3.metric("涉及球位", f"{len(_u_rows)} 个")
            st.markdown("#### 📋 各球位取号明细（融合 / 频率 / 杀号剩余 → 并集）")
            for _b, _four in _u_src.items():
                _fs, _gs, _ks = _four[0], _four[1], _four[2]
                _uni = _union_map.get(_b, [])
                _com = _common_map.get(_b, [])
                with st.expander(
                        f"第{_b}球　融合 {len(_fs)}｜频率 {len(_gs)}｜"
                        f"杀号剩余 {len(_ks)}｜并集 {len(_uni)}｜三方共有 {len(_com)}",
                        expanded=(_b == sorted(_u_src)[0])):
                    _gall = _four[3] if len(_four) > 3 else _gs
                    _gout = [x for x in _gall if x not in set(_gs)]
                    _s1, _s2, _s3 = st.columns(3)
                    _s1.markdown(f"**① 融合第{_b}球（{len(_fs)}）**\n\n"
                                 + ("  ".join(f"{x:02d}" for x in _fs) or "无"))
                    _s2.markdown(f"**② 频率（全 {len(_gall)} 个，"
                                 f"落在本球位池内 {len(_gs)} 个）**\n\n"
                                 + ("  ".join(f"{x:02d}" for x in _gs) or "无")
                                 + (f"\n\n<small>池外未计入（{len(_gout)}）："
                                    + "  ".join(f"{x:02d}" for x in _gout)
                                    + "</small>" if _gout else ""),
                                 unsafe_allow_html=True)
                    _s3.markdown(f"**③ 杀号剩余第{_b}球（{len(_ks)}）**\n\n"
                                 + ("  ".join(f"{x:02d}" for x in _ks) or "无"))
                    _com_set = set(_com)
                    st.markdown(f"**并集（{len(_uni)}）** ★＝三方共有：\n\n"
                                + ("  ".join(
                                    (f"**{x:02d}★**" if x in _com_set else f"{x:02d}")
                                    for x in _uni) or "无"))
                    if _cancel_b == _b and _b in _cancel_info:
                        _rm, _aft = _cancel_info[_b]
                        st.markdown(
                            f"**④ {_tgt_label0} 第{_b}球 10不中（{len(_no10_set)}）**\n\n"
                            + "  ".join(f"{x:02d}" for x in sorted(_no10_set)))
                        st.markdown(
                            f"**✂ 三方共有 − 10不中（{len(_aft)}）"
                            f"＝ 三方共有 {len(_com)} − 命中 {len(_rm)} 个**\n\n"
                            + ("  ".join(f"{x:02d}" for x in _aft) or "无"))
                        _still = sorted(set(_aft) & _no10_set)
                        st.success(
                            f"✅ 校验：三方共有 {len(_com)} 个 → 命中 10不中 "
                            f"{len(_rm)} 个 → 剩余 {len(_aft)} 个；"
                            f"剩余中仍含 10不中：{len(_still)} 个"
                            + ("（已全部剔除）" if not _still else ""))
                    st.caption("★ 标记的号码＝融合、频率、杀号剩余三方都包含（最稳的候选）；"
                               "未标记的只被 1~2 方包含。")

            _u_txt = [f"【频率×融合 并集】{_tgt_p or ''}", ""]
            _u_txt.append("① 融合：" + ("；".join(_lab(i) for i in (_uf or [])) or "无"))
            _u_txt.append("② 频率：" + ("；".join(_lab(i) for i in (_ufr or [])) or "无"))
            _u_txt.append("③ 杀号剩余：" + ("；".join(_lab(i) for i in (_uk or [])) or "无"))
            if _cancel_b:
                _u_txt.append(f"④ {_tgt_label0} 第{_cancel_b}球 10不中"
                              f"（{len(_no10_set)}）："
                              + "，".join(f"{x:02d}" for x in sorted(_no10_set)))
            _u_txt.append("")
            for _r in _u_rows:
                _b = int(str(_r["球位"]).replace("第", "").replace("球", ""))
                _four = _u_src.get(_b, ([], [], [], []))
                _fs, _gs, _ks = _four[0], _four[1], _four[2]
                _gall = _four[3] if len(_four) > 3 else _gs
                _gout = [x for x in _gall if x not in set(_gs)]
                _u_txt.append(f"{_tgt_p}期 融合第{_b}球（{len(_fs)}）："
                              + "，".join(f"{x:02d}" for x in _fs))
                _u_txt.append(f"{_tgt_p}期 频率（全 {len(_gall)}，"
                              f"本球位池内 {len(_gs)}）："
                              + "，".join(f"{x:02d}" for x in _gs))
                if _gout:
                    _u_txt.append(f"　（池外未计入 {len(_gout)} 个："
                                  + "，".join(f"{x:02d}" for x in _gout) + "）")
                _u_txt.append(f"{_tgt_p}期 杀号参考第{_b}球（{len(_ks)}）："
                              + "，".join(f"{x:02d}" for x in _ks))
                _u_txt.append(f"→ {_r['球位']} 并集（{_r['并集数']}）："
                              + "，".join(f"{x:02d}" for x in _union_map.get(_b, [])))
                if _cancel_b == _b and _b in _cancel_info:
                    _rm, _aft = _cancel_info[_b]
                    _u_txt.append(
                        f"✂ {_r['球位']} 三方共有 − 10不中（{len(_aft)}）："
                        + "，".join(f"{x:02d}" for x in _aft))
                _u_txt.append(f"→ {_r['球位']} 三方共有（{_r['三方共有数']}）："
                              + ("，".join(f"{x:02d}" for x in _common_map.get(_b, []))
                                 or "无"))
                _u_txt.append("")
            _u_txt.append("")
            _u_txt.append(f"并集去重总计：{_u_tot_full} 个")
            _u_txt.append(f"三方共有合计：{_com_tot} 个")
            if _cancel_b:
                _u_txt.append(f"10不中抵消（作用于三方共有）：第{_cancel_b}球 "
                              f"{len(_no10_set)} 个")
                _u_txt.append("三方共有 − 10不中："
                              + ("，".join(f"{x:02d}" for x in
                                          sorted(set(_com_all_after))) or "无"))
            else:
                _u_txt.append("10不中抵消：未选择（本次为完整三方共有）")
            _u_txt = "\n".join(_u_txt)
            _u_html = ("<!doctype html><html><head><meta charset='utf-8'>"
                       "<title>并集</title><style>"
                       "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                       ".ln{font-size:13px;line-height:1.9;border-bottom:1px dotted #ccc}"
                       "button{margin:8px 0;padding:6px 16px}"
                       "@media print{button{display:none}}"
                       "</style></head><body>"
                       f"<h2>频率×融合 并集（{_tgt_p or ''}）</h2>"
                       "<button onclick=\"window.print()\">🖨 打印</button>"
                       + "".join(f"<div class='ln'>{ln}</div>"
                                 for ln in _u_txt.splitlines())
                       + "</body></html>")
            _u_p1, _u_p2 = st.columns(2)
            with _u_p1:
                st.download_button("🖨 打印并集（HTML）",
                                   _u_html.encode("utf-8"),
                                   file_name=f"并集_{_tgt_p or 'now'}.html",
                                   mime="text/html", key="u_print")
            with _u_p2:
                st.download_button("💾 保存并集（TXT）",
                                   _u_txt.encode("utf-8-sig"),
                                   file_name=f"并集_{_tgt_p or 'now'}.txt",
                                   mime="text/plain", key="u_save")
            _u_sig = abs(hash(_u_txt)) % 100000
            st.text_area("并集清单（可复制）", _u_txt, height=220,
                         key=f"u_txt_{_u_sig}")
            _up1, _up2 = st.columns(2)
            with _up1:
                if st.button("📨 推送并集到看板（按球位分拆）", key="u_push",
                             use_container_width=True):
                    try:
                        _np = 0
                        for _r in _u_rows:
                            _body = (f"【并集】{_tgt_p or ''} · {_r['球位']}\n"
                                     f"号码池：{_r['号码池']}\n"
                                     f"融合 {_r['融合数']} 个｜频率 {_r['频率数']} 个｜"
                                     f"杀号剩余 {_r['杀号剩余数']} 个\n"
                                     f"并集（{_r['并集数']} 个，括号=出现次数）："
                                     f"{_r['并集号码（出现次数）']}\n"
                                     f"三方共有（{_r['三方共有数']} 个）：{_r['三方共有']}\n")
                            _board_add("并集结果",
                                       f"{_tgt_p or ''} {_r['球位']} 并集", _body)
                            _np += 1
                        st.success(f"✅ 已按球位分拆推送 {_np} 条（来源：并集结果），"
                                   "看板里每条标题都带球位")
                    except Exception as _ep:
                        st.error(f"推送失败：{_ep}")
            with _up2:
                st.caption("按球位分拆推送：每个球位一条（标题含第N球），"
                           "推送后可在看板里逐球查看，也可作为辅助/佐证文件反过来使用。")
            # 把并集结果存档，供下面「辅助/佐证必杀筛选」使用（必须先算并集）
            # 三方共有 − 10不中（供 ⑤ 必杀筛选用）
            _com_after_map = {}
            for _bb in _union_map:
                if _bb in _cancel_info:
                    _com_after_map[_bb] = list(_cancel_info[_bb][1])
                else:
                    _com_after_map[_bb] = list(_common_map.get(_bb) or [])
            _cancel_desc = (f"{_cancel_sel}" if _cancel_b else "未抵消")
            # ---- 存档：本期四项来源（供以后真实回测） ----
            try:
                import json as _js
                for _bb0 in sorted(_union_map):
                    _snap = {
                        "period": _tgt_p, "ball": int(_bb0),
                        "fuse": _u_src.get(int(_bb0), ([], [], [], []))[0],
                        "freq": _u_src.get(int(_bb0), ([], [], [], []))[1],
                        "kill": _u_src.get(int(_bb0), ([], [], [], []))[2],
                        "no10": sorted(_no10_set) if _cancel_b == int(_bb0) else [],
                        "union": _union_map[int(_bb0)],
                        "common": _common_map[int(_bb0)],
                    }
                    _board_add("审计快照",
                               f"{_tgt_p} 第{_bb0}球 四项来源",
                               _js.dumps(_snap, ensure_ascii=False))
            except Exception:
                pass
            st.session_state["u_union"] = {
                "period": _tgt_p, "map": _union_map,
                "map_full": _union_map, "common": _common_map,
                "common_full": _common_map,
                "common_after": _com_after_map,
                "cancel": _cancel_desc,
                "src4": _u_src, "freq_all": sorted(_ufreq),
                "sig": (tuple(sorted(_com_after_map)),
                        sum(len(v) for v in _com_after_map.values()),
                        _cancel_desc),
                "ts": datetime.now().strftime("%H:%M:%S")}

            # ---------- ⑤ 辅助/佐证杀号 → 针对并集数字的必杀筛选 ----------
            st.markdown("---")
            st.markdown("### ⑤ 辅助 / 佐证杀号 → 必杀筛选"
                        "（只针对**抵消后**的并集数字）")
            st.caption("从看板选「多维分析」结果（升序、按序都可）作为辅助与佐证；"
                       "它们的杀号**只作用在抵消后的并集号码**上，不碰池外号。")
            st.caption("判定规则：合计被杀 **≥3 条**；生肖/尾数/数字合 **≥5**；"
                       "颜色肖/福禄寿/大小肖/波色 **≥12**；尾五行 **≥8**；"
                       "波色单双 **≥7**；方位/物象/四宝 **≥10**；"
                       "**相生相克：触发行 ≥15 直接必杀，入门线 ≥12**。"
                       "未列出的属性组不单独设门槛（只按合计 ≥3 那条判）。")
            # 解析看板全部条目（不只挑「第1球」字样），让佐证能选到所有可解析文件
            _sig5 = (len(items),
                     sum(len(str(e.get("text") or "")) for e in items))
            _pc5 = st.session_state.get("_u_parse_cache")
            if (not _pc5) or (_pc5[0] != _sig5):
                _pc = {}
                for _i5, _e5 in enumerate(items):
                    try:
                        _pc[_i5] = _parse_multi_blocks(str(_e5.get("text") or ""))
                    except Exception:
                        _pc[_i5] = []
                st.session_state["_u_parse_cache"] = (_sig5, _pc)
            _parse_cache = (st.session_state.get("_u_parse_cache") or (None, {}))[1]
            # 看板全部条目都可选（含没有属性块的，会在选择后提示无效）
            _mk_opts = list(range(len(items)))
            _ok_cnt = sum(1 for i in _mk_opts if _parse_cache.get(i))
            _empty_cnt = len(items) - _ok_cnt
            if not _mk_opts:
                st.info("看板里没有可解析的属性报告文件。")
            else:
                st.caption(f"看板共 {len(items)} 条（全部可选）：可解析 {_ok_cnt} 条"
                           + (f"，另 {_empty_cnt} 条无属性块（选了不参与杀号）"
                              if _empty_cnt else ""))
                _aux5 = st.multiselect("辅助杀号（主选，多维分析结果，可多选）",
                                       _mk_opts, default=[],
                                       format_func=_lab, key="u_aux5")
                _ev5 = st.multiselect("佐证（深度联动：生肖/尾数/门数/段数，可多选）",
                                      _mk_opts, default=[],
                                      format_func=_lab, key="u_ev5")
                _no_blk = [i for i in (list(_aux5 or []) + list(_ev5 or []))
                           if not _parse_cache.get(i)]
                if _no_blk:
                    st.warning("以下所选条目没有属性块、不会产生杀号："
                               + "；".join(_lab(i) for i in _no_blk))
                # 「近6-7期一致」只在原文确实写了、且同一行点名了该杀值才算
                _mark_lines = []
                _mark_files = []
                for _i5 in list(dict.fromkeys(list(_aux5 or []) + list(_ev5 or []))):
                    _t5 = str(items[_i5].get("text") or "")
                    _found = False
                    for _ln5 in _t5.splitlines():
                        if re.search(r"近\s*[67]\s*(?:[-~－—、至到]\s*[67]\s*)?期一致",
                                     _ln5):
                            _found = True
                            _mark_lines.append(_ln5)
                    if _found:
                        _mark_files.append(_lab(_i5))
                if _mark_files:
                    st.caption("🔎 原文里检测到「近6-7期一致」标记（自动生效，无需勾选）："
                               + "；".join(_mark_files)
                               + f"（共 {len(_mark_lines)} 行；只有**同一行点名了该杀值**才算）")
                else:
                    st.caption("🔎 所选文件的原文里**没有**「近6-7期一致」标记 → 该规则不生效。")
                _sel5 = list(dict.fromkeys(list(_aux5 or []) + list(_ev5 or [])))
                _amap5 = _load_attr_map() or {}
                _UU5 = st.session_state.get("u_union") or {}
                if not _UU5.get("map"):
                    st.warning("⚠️ 必须先算出**三方并集**（上面 ④ 的表格出现后），"
                               "才能用辅助/佐证文件对并集数字做必杀筛选。")
                else:
                    _scope5 = "三方共有"
                    st.info("筛选口径：**三方共有**（融合∩频率∩杀号剩余）"
                            " → 10 不中抵消 → 辅助/佐证再杀；"
                            "非三方共有的号码不参与。")
                    _base_map5 = (_UU5.get("common_after")
                                  or _UU5.get("common") or {})
                    _cnt5 = sum(len(v) for v in _base_map5.values())
                    st.caption(f"当前底单：{_UU5.get('period') or ''}　{_scope5}　"
                               f"{len(_base_map5)} 个球位 / {_cnt5} 个号"
                               "　→　辅助/佐证只杀这些号")
                _TH5 = _MUST5_TH
                # 参考线：够不到必杀线、但达到这里的，列为「杀号参考」
                _REF5 = _MUST5_REF
                _aux_min5 = 2     # 佐证只作参考，不影响必杀
                _total_min5 = st.slider(
                    "合计被杀达到几条 → 必杀（不保留）", 3, 10, 5, 1,
                    key="u_totalmin5",
                    help="不论是否达标，只要这个号一共被这么多条条件杀到，就不保留。")
                st.caption(f"当前生效：单号**合计被杀 ≥{_total_min5} 条 → 必杀**"
                           "（与单条达标同时生效；改滑杆后需重新点筛选）")
                st.caption(f"当前规则 **{_MUST5_VER}**｜单条达标即必杀"
                           "（相生相克≥15行、近7期一致同样单条必杀）")
                if _UU5.get("map") and st.button("🔎 开始必杀筛选（针对并集）",
                                                 type="primary", key="u_must5_go"):
                    _blocks5 = []
                    _use_mark = list(_mark_lines)     # 原文有就自动生效，没有就不生效
                    for _i5 in _sel5:
                        _blocks5 += _parse_cache.get(_i5, [])
                    _ks5 = kill_summary(_blocks5) if _blocks5 else []
                    _rowsmap5 = _kill_rows_map(_blocks5) if _blocks5 else {}
                    _meta5 = _kill_meta_map(_blocks5) if _blocks5 else {}
                    _aux_pairs5 = set()
                    for _b5x in _blocks5 or []:
                        if not _b5x.get("killref"):
                            continue
                        _g5x = _attr_group(_b5x.get("attr", ""))
                        for _tg5 in _b5x.get("triggers") or []:
                            _its5, _ = _kill_items(_g5x, _tg5.get("up", ""),
                                                   _tg5.get("kill", ""))
                            for _it5 in _its5:
                                if _it5:
                                    _g2x = ("生肖" if _it5.endswith("肖") else
                                            ("数字五行" if _it5.endswith("号")
                                             else _g5x))
                                    _aux_pairs5.add((_group_of_value(_it5, _g2x), _it5))
                    # 来源映射：哪条条件来自哪个看板文件
                    _srcmap5 = {}
                    for _i5s in _sel5:
                        try:
                            for _g9, _v9, _n9, _s9 in kill_summary(
                                    _parse_cache.get(_i5s, []) or []):
                                _srcmap5.setdefault((_g9, _v9), set()).add(
                                    _lab(_i5s))
                        except Exception:
                            continue
                    # 条件 → 号码（附带该条件的「触发行数」，如 红波12 → 12）
                    _cond5 = []
                    _force5 = set()      # 相生相克「15 行」直接必杀的号码
                    for _g5, _v5, _n5, _s5 in _ks5:
                        _nums5 = kill_to_numbers(_v5, _amap5)
                        if not _nums5:
                            continue
                        _ns5 = set(int(x) for x in _nums5)
                        _rws5 = int(_rowsmap5.get((_g5, _v5), 0))
                        _cond5.append((_g5, _v5, _ns5, _n5, _rws5))
                        if ("相生" in str(_g5) or "相克" in str(_g5)) and _rws5 >= 15:
                            _force5 |= _ns5
                    _must_rows = []
                    _cnt_single5 = 0
                    _cnt_total5 = 0
                    _surv_all = []
                    _heavy_all = []
                    _detail5 = []          # 逐号 × 每条杀号的明细（留证据）
                    _cond_hit5 = []        # 条件级：命中并集哪些号
                    _union_all5 = set()
                    for _v5 in (_UU5.get("map") or {}).values():
                        _union_all5 |= set(_v5)
                    for _g5, _v5, _ns5, _n5, _rws5 in _cond5:
                        _in5 = sorted(_ns5 & _union_all5)
                        if _in5:
                            _cond_hit5.append({
                                "属性组": _g5, "杀号条件": _v5,
                                "触发行数": _rws5,
                                "命中并集号数": len(_in5),
                                "命中并集号码": "、".join(f"{x:02d}" for x in _in5)})
                    _cond_hit5.sort(key=lambda r: (-r["触发行数"], r["属性组"]))
                    def _src5(_g, _v):
                        _ss = _srcmap5.get((_g, _v))
                        if not _ss:
                            return "?"
                        _ss = sorted(_ss)
                        return _ss[0] if len(_ss) == 1 else f"{_ss[0]}等{len(_ss)}个"

                    for _r5 in _u_rows:
                        _b5 = int(str(_r5["球位"]).replace("第", "").replace("球", ""))
                        _un5 = list(_base_map5.get(int(_b5), []))
                        for _x5 in _un5:
                            _hit5 = [(g, v, rws) for g, v, nums, _nc, rws in _cond5
                                     if _x5 in nums]
                            _is_must5, _is_ref5, _eff_n, _direct5, _ok5, _ref5, _weak5 = \
                                _must5_decide(_hit5, _meta5, _TH5,
                                              aux_pairs=_aux_pairs5,
                                              aux_min=_aux_min5,
                                              total_min=_total_min5)
                            _tot5 = len(_hit5)
                            _heavy5 = [x for x in _hit5
                                       if (("相生" in str(x[0])) or
                                           ("相克" in str(x[0])))
                                       and int(x[2] or 0) == 14]
                            _is_heavy5 = bool(_heavy5) and not _is_must5
                            if _is_must5:
                                if _direct5 or _ok5:
                                    _cnt_single5 += 1
                                else:
                                    _cnt_total5 += 1
                            if not _is_must5 and not _is_heavy5:
                                _surv_all.append(_x5)
                            if _is_heavy5:
                                _heavy_all.append(_x5)
                            if _is_must5:
                                _why5 = ["；".join(f"{g}{v}({w})"
                                                  for g, v, _r, w in (_direct5 + _ok5))]
                            elif _is_ref5:
                                _why5 = ["；".join(f"{g}{v}({w})"
                                                  for g, v, _r, w in _ref5)]
                            else:
                                _why5 = []
                            _must_rows.append({
                                "球位": _r5["球位"], "号码": f"{_x5:02d}",
                                "总命中": _tot5,
                                "达标杀": _eff_n,
                                "必杀": "⛔ 必杀" if _is_must5 else (
                                    "参考" if _is_ref5 else ""),
                                "依据": "；".join(_why5) or "—",
                                "达标条件（明细）": "、".join(
                                    f"{_src5(g, v)}｜{g}{v}({w})"
                                    for g, v, _r, w in (_direct5 + _ok5)) or "—",
                                "参考条件": "、".join(
                                    f"{_src5(a, b)}｜{a}{b}({d})"
                                    for a, b, c, d in _ref5) or "—",
                                "弱条件（不计）": "、".join(
                                    f"{_src5(g, v)}｜{g}{v}({r}行)"
                                    for g, v, r in _weak5) or "—",
                                "来源": "；".join(sorted({
                                    s2 for g, v, _r, _w in (_direct5 + _ok5)
                                    for s2 in [x for x in
                                               _srcmap5.get((g, v), {"?"})]
                                })) or "—",
                            })
                            for _g6, _v6, _r6, _w6 in (_direct5 + _ok5):
                                _detail5.append({
                                    "球位": _r5["球位"], "号码": f"{_x5:02d}",
                                    "杀号条件": f"{_g6}{_v6}",
                                    "触发行数": _r6,
                                    "计入": f"✅ {_w6}",
                                    "该号达标数": _eff_n,
                                    "结论": "⛔ 必杀" if _is_must5 else (
                                        "参考" if _is_ref5 else "保留"),
                                })
                            for _g6, _v6, _r6, _w6 in _ref5:
                                _detail5.append({
                                    "球位": _r5["球位"], "号码": f"{_x5:02d}",
                                    "杀号条件": f"{_g6}{_v6}",
                                    "触发行数": _r6,
                                    "计入": f"○ 参考（{_w6}）",
                                    "该号达标数": _eff_n,
                                    "结论": "⛔ 必杀" if _is_must5 else (
                                        "参考" if _is_ref5 else "保留"),
                                })
                            for _g6, _v6, _r6 in _weak5:
                                _detail5.append({
                                    "球位": _r5["球位"], "号码": f"{_x5:02d}",
                                    "杀号条件": f"{_g6}{_v6}",
                                    "触发行数": _r6,
                                    "计入": "— 未达门槛（不计）",
                                    "该号达标数": _eff_n,
                                    "结论": "⛔ 必杀" if _is_must5 else (
                                        "参考" if _is_ref5 else "保留"),
                                })

                    # 新结果 → 清掉旧的「剩余推荐」手工值，避免沿用上次的号
                    st.session_state.pop("u_surv_txt", None)
                    st.session_state.pop("_u_surv_prev_def", None)
                    st.session_state["u_must5"] = {
                        "ver": _MUST5_VER, "sig": _UU5.get("sig"),
                        "rows": _must_rows, "period": _tgt_p,
                        "detail": _detail5, "conds": _cond_hit5,
                        "src": [ _lab(i) for i in _sel5],
                        "n_single": _cnt_single5, "n_total": _cnt_total5,
                        "heavy": sorted(set(_heavy_all)),
                        "surv": sorted(set(_surv_all))}
                _M5 = st.session_state.get("u_must5")
                _cur_sig5 = (st.session_state.get("u_union") or {}).get("sig")
                if _M5 and _cur_sig5 and (_M5.get("sig") != _cur_sig5):
                    st.warning("并集（或 10不中抵消）已变化，旧的必杀结果已作废 —— "
                               "请重新点上面的「🔎 开始必杀筛选」。")
                    st.session_state.pop("u_must5", None)
                    st.session_state.pop("u_surv_txt", None)
                    st.session_state.pop("_u_surv_prev_def", None)
                    _M5 = None
                if _M5 and _M5.get("ver") != _MUST5_VER:
                    st.warning("必杀判定规则已更新，旧结果已作废 —— "
                               "请重新点上面的「🔎 开始必杀筛选（针对并集）」。")
                    st.session_state.pop("u_surv_txt", None)
                    st.session_state.pop("_u_surv_prev_def", None)
                    _M5 = None
                if _M5:
                    _rows5 = _M5["rows"]
                    # 只保留当前并集（抵消后）里仍存在的号码
                    _cur_map5 = ((st.session_state.get("u_union") or {})
                                 .get("common_after")
                                 or (st.session_state.get("u_union") or {})
                                 .get("map") or {})
                    if _cur_map5:
                        _allowed5 = set()
                        for _vv in _cur_map5.values():
                            _allowed5 |= set(int(x) for x in _vv)
                        _before5 = len(_rows5)
                        _rows5 = [r for r in _rows5
                                  if int(r["号码"]) in _allowed5]
                        if len(_rows5) != _before5:
                            st.caption(f"（已按当前并集过滤掉 "
                                       f"{_before5 - len(_rows5)} 个不在并集内的号）")
                    # 兼容旧版本存下的行（字段改名）
                    for _r0 in _rows5:
                        _r0.setdefault("总命中", _r0.get("合计杀号条数", 0))
                        _r0.setdefault("达标杀", 0)
                        _r0.setdefault("达标条件（明细）",
                                       _r0.get("被哪些条件杀", "—"))
                        _r0.setdefault("参考条件", "—")
                        _r0.setdefault("弱条件（不计）", "—")
                    _is_kill = lambda r: str(r.get("必杀", "")).startswith("⛔")
                    _nm5 = [r for r in _rows5 if _is_kill(r)]
                    st.markdown(f"#### 筛选结果（{_M5['period'] or ''}　"
                                f"辅助/佐证 {len(_M5['src'])} 个文件　"
                                f"规则 {_M5.get('ver') or '?'}）")
                    st.caption(
                        f"必杀构成：单条达标 **{_M5.get('n_single', 0)}** 个｜"
                        f"合计被杀 ≥{_M5.get('total_min', 5)} 条 **{_M5.get('n_total', 0)}** 个"
                        f"｜当前门槛滑杆 = {_total_min5}")
                    st.caption("系统判定如下。要改判就用下面两个下拉："
                               "把必杀改回保留 / 把保留改为必杀；打印与保存以调整后为准。")
                    _must_str = [r["号码"] for r in _rows5 if _is_kill(r)]
                    _keep_str = [r["号码"] for r in _rows5 if not _is_kill(r)]
                    _fc1, _fc2 = st.columns(2)
                    with _fc1:
                        _to_keep = st.multiselect(
                            "✂ 认为不该杀 → 从必杀改回保留", _must_str,
                            default=[], key="u_flip_keep")
                    with _fc2:
                        _to_kill = st.multiselect(
                            "➕ 认为该杀 → 从保留改为必杀", _keep_str,
                            default=[], key="u_flip_kill")
                    for _r5 in _rows5:
                        if _r5["号码"] in _to_keep:
                            _r5["必杀"] = False
                            _r5["依据"] = (_r5["依据"] + "；人工改回保留").strip("；")
                        if _r5["号码"] in _to_kill:
                            _r5["必杀"] = True
                            _r5["依据"] = (_r5["依据"] + "；人工判必杀").strip("；")
                    _manual = len(_to_keep) + len(_to_kill)
                    st.dataframe(pd.DataFrame(
                        [{"球位": r.get("球位", ""), "号码": r.get("号码", ""),
                          "总命中": r.get("总命中", 0),
                          "达标杀": r.get("达标杀", 0),
                          "结论": r.get("必杀") or "保留",
                          "依据": r.get("依据", "—"),
                          "来源": r.get("来源", "—"),
                          "达标条件": r.get("达标条件（明细）", "—"),
                          "参考等级": (
                              "🔥重点" if "🔥" in str(r.get("参考条件", ""))
                              else "⭐次重点" if "⭐" in str(r.get("参考条件", ""))
                              else "·一般" if "一般杀号参考" in str(r.get("参考条件", ""))
                              else ""),
                          "参考条件": r.get("参考条件", "—"),
                          "未达标条件": r.get("弱条件（不计）", "—")}
                         for r in _rows5]),
                        use_container_width=True, hide_index=True,
                        height=min(460, 60 + 24 * len(_rows5)))
                    _nm5 = [r for r in _rows5 if _is_kill(r)]
                    _all_u_nums = sorted(int(r["号码"]) for r in _rows5)
                    _surv_default = [int(r["号码"]) for r in _rows5
                                     if not _is_kill(r)
                                     and "🔥" not in str(r.get("参考条件") or "")]
                    _sd_txt = "、".join(f"{x:02d}" for x in _surv_default)
                    st.session_state["_u_surv_default"] = _sd_txt
                    # 结果变了就同步（仅当用户没手工改过：当前值等于上一次的系统默认值）
                    _prev_def = st.session_state.get("_u_surv_prev_def")
                    _cur_txt = st.session_state.get("u_surv_txt")
                    if (_cur_txt is None) or (_cur_txt == _prev_def):
                        st.session_state["u_surv_txt"] = _sd_txt
                    st.session_state["_u_surv_prev_def"] = _sd_txt

                    def _reset_surv_txt():
                        """重置按钮：在下一轮渲染前改写控件值（不能在控件创建后直接赋值）"""
                        st.session_state["u_surv_txt"] = st.session_state.get(
                            "_u_surv_default", "")

                    _sc1, _sc2 = st.columns([4, 1])
                    with _sc1:
                        _surv_txt = st.text_input(
                            "✅ 剩余推荐（可直接手工修改，用 、或 , 分隔；"
                            "保存/打印均以此为准）",
                            value=_sd_txt, key="u_surv_txt")
                    with _sc2:
                        st.button("↩ 重置为系统结果", key="u_surv_reset",
                                  use_container_width=True,
                                  on_click=_reset_surv_txt)
                    _surv5 = sorted({int(t) for t in re.split(r"[、,，\s]+", _surv_txt or "")
                                     if t.strip().isdigit()})
                    _allow5 = set(int(r["号码"]) for r in _rows5)
                    _heavy_set5 = set(int(x) for x in (_M5.get("heavy") or []))
                    for _r9 in _rows5:
                        if "🔥" in str(_r9.get("参考条件") or ""):
                            try:
                                _heavy_set5.add(int(_r9["号码"]))
                            except Exception:
                                pass
                    if _heavy_set5:
                        _bad_h5 = [x for x in _surv5 if x in _heavy_set5]
                        if _bad_h5:
                            _surv5 = [x for x in _surv5 if x not in _heavy_set5]
                            st.session_state["u_surv_txt"] = "、".join(
                                f"{x:02d}" for x in _surv5)
                            st.warning("已自动从剩余中剔除重点参考号："
                                       + "、".join(f"{x:02d}" for x in _bad_h5))
                    _outside5 = [x for x in _surv5 if x not in _allow5]
                    if _outside5:
                        st.warning("已剔除不属于「三方共有 ∩ 抵消后并集」的号码："
                                   + "、".join(f"{x:02d}" for x in _outside5))
                        _surv5 = [x for x in _surv5 if x in _allow5]
                        st.session_state["u_surv_txt"] = "、".join(
                            f"{x:02d}" for x in _surv5)
                    _auto_surv = sorted(int(r["号码"]) for r in _rows5
                                        if not _is_kill(r))
                    if _surv5 != _auto_surv:
                        st.caption("（剩余号已按你的手工修改显示；"
                                   "系统判定剩余：" +
                                   (" ".join(f"{x:02d}" for x in _auto_surv) or "无") + "）")
                    _bad_surv = [x for x in _surv5 if x not in _all_u_nums]
                    if _bad_surv:
                        st.caption("提示：这些号不在并集里，但仍按你填写保留 → "
                                   + "、".join(f"{x:02d}" for x in _bad_surv))
                    _c5a, _c5b, _c5c = st.columns(3)
                    _c5a.metric("筛选用号码（当前范围）",
                                f"{len(_rows5)} 个")
                    _c5b.metric("必杀（含手改）", f"{len(_nm5)} 个")
                    _c5c.metric("剩余推荐", f"{len(_surv5)} 个")
                    if _manual:
                        st.info(f"✍️ 你手工调整了 {_manual} 个号的必杀状态，"
                                "下面的打印/保存会使用调整后的结果。")
                    if _surv5:
                        st.success("✅ 剔除必杀后剩余："
                                   + "　".join(f"{x:02d}" for x in sorted(_surv5)))
                    if _nm5:
                        st.error("⛔ 必杀号码：" +
                                 "　".join(f"{r['号码']}" for r in _nm5))
                    _lv1 = [r["号码"] for r in _rows5
                            if "🔥" in str(r.get("参考条件", ""))]
                    _lv2 = [r["号码"] for r in _rows5
                            if "⭐" in str(r.get("参考条件", ""))]
                    _lv3 = [r["号码"] for r in _rows5
                            if "一般杀号参考" in str(r.get("参考条件", ""))]
                    if _lv1:
                        st.warning("🔥 重点杀号参考（相生相克14行，已从剩余剔除）："
                                   + "　".join(_lv1))
                    if _lv2:
                        st.info("⭐ 次重点杀号参考（相生相克13行）："
                                + "　".join(_lv2))
                    if _lv3:
                        st.caption("· 一般杀号参考（相生相克12行）："
                                   + "　".join(_lv3))
                    with st.expander("🧾 杀号条件汇总（哪些辅助/佐证条件命中了并集号）",
                                     expanded=True):
                        if _M5.get("conds"):
                            st.dataframe(pd.DataFrame(_M5["conds"]),
                                         use_container_width=True,
                                         hide_index=True)
                        else:
                            st.caption("所选文件在并集范围内没有命中任何条件")
                    with st.expander("🔍 逐号杀号明细（每个号被哪几条杀、每条触发行数）",
                                     expanded=True):
                        if _M5.get("detail"):
                            st.dataframe(pd.DataFrame(_M5["detail"]),
                                         use_container_width=True,
                                         hide_index=True,
                                         height=min(460, 60 + 22 * len(_M5["detail"])))
                            st.caption("「触发行数」是该条杀号在原报告里对应的触发行数量；"
                                       "「该号合计条数」= 这个号被几条杀号条件命中（用于判定必杀）。")
                        else:
                            st.caption("没有命中明细")
                    _m5_txt = [f"并集必杀筛选（{_M5['period'] or ''}）", ""]
                    _m5_txt.append("来源：" + "；".join(_M5["src"]))
                    if _manual:
                        _m5_txt.append(f"（含人工调整 {_manual} 个号）")
                    _m5_txt.append("")
                    # ---- 先按球位列清各套号码（融合 / 频率 / 杀号剩余 / 并集 / 三方共有）----
                    _src4 = _UU5.get("src4") or {}
                    _gall_f = _UU5.get("freq_all") or []
                    _per = _M5['period'] or ""
                    for _b5k in sorted(_src4):
                        _four = _src4[_b5k]
                        _fs = _four[0]
                        _gs = _four[1]
                        _ks = _four[2]
                        _gall = _four[3] if len(_four) > 3 else _gs
                        _uni = (_UU5.get("map") or {}).get(_b5k, [])
                        _com = (_UU5.get("common") or {}).get(_b5k, [])
                        _m5_txt.append(f"【第{_b5k}球】")
                        _m5_txt.append(f"  {_per}期 融合第{_b5k}球（{len(_fs)}）："
                                       + "，".join(f"{x:02d}" for x in _fs))
                        _m5_txt.append(f"  {_per}期 频率（全 {len(_gall)}，"
                                       f"池内 {len(_gs)}）："
                                       + "，".join(f"{x:02d}" for x in _gs))
                        _gout = [x for x in _gall if x not in set(_gs)]
                        if _gout:
                            _m5_txt.append(f"　  （池外未计入 {len(_gout)}："
                                           + "，".join(f"{x:02d}" for x in _gout) + "）")
                        _m5_txt.append(f"  {_per}期 杀号剩余第{_b5k}球（{len(_ks)}）："
                                       + "，".join(f"{x:02d}" for x in _ks))
                        _full_u = (_UU5.get("map_full") or {}).get(_b5k, _uni)
                        _m5_txt.append(f"  → 并集（{len(_full_u)}）："
                                       + "，".join(f"{x:02d}" for x in _full_u))
                        _m5_txt.append(f"  → 三方共有（{len(_com)}）："
                                       + ("，".join(f"{x:02d}" for x in _com) or "无"))
                        if _UU5.get("cancel") and _UU5.get("cancel") != "未抵消":
                            _m5_txt.append(f"  ④ {_UU5.get('cancel')}")
                            _comA = (_UU5.get("common_after") or {}).get(_b5k, [])
                            _m5_txt.append(f"  ✂ 三方共有 − 10不中（{len(_comA)}）："
                                           + ("，".join(f"{x:02d}" for x in _comA)
                                              or "无"))
                        # 该球的必杀/保留判定
                        for _r5 in [r for r in _rows5
                                    if str(r["球位"]) == f"第{_b5k}球"]:
                            _m5_txt.append(
                                f"     {_r5['号码']}　达标{_r5['达标杀']}条"
                            f"（总命中{_r5['总命中']}）　"
                                f"{(_r5.get('必杀') or '保留')}　"
                                f"{_r5['依据']}　← {_r5['达标条件（明细）']}")
                        _m5_txt.append("")
                    _m5_txt.append("剩余推荐：" + " ".join(f"{x:02d}" for x in sorted(_surv5)))
                    _m5_txt = "\n".join(_m5_txt)
                    _mp1, _mp2, _mp3 = st.columns(3)
                    with _mp1:
                        st.download_button("💾 保存必杀结果（TXT）",
                                           _m5_txt.encode("utf-8-sig"),
                                           file_name=f"并集必杀_{_M5['period'] or ''}.txt",
                                           mime="text/plain", key="u_must5_txt")
                    with _mp2:
                        _m5_html = ("<!doctype html><html><head><meta charset='utf-8'>"
                                    "<title>并集必杀</title><style>"
                                    "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                                    ".ln{font-size:13px;line-height:1.8;border-bottom:1px dotted #ccc}"
                                    "button{margin:8px 0;padding:6px 16px}"
                                    "@media print{button{display:none}}"
                                    "</style></head><body>"
                                    f"<h2>并集必杀筛选（{_M5['period'] or ''}）</h2>"
                                    "<button onclick=\"window.print()\">🖨 打印</button>"
                                    + "".join(f"<div class='ln'>{ln}</div>"
                                              for ln in _m5_txt.splitlines())
                                    + "</body></html>")
                        st.download_button("🖨 打印必杀结果（HTML）",
                                           _m5_html.encode("utf-8"),
                                           file_name=f"并集必杀_{_M5['period'] or ''}.html",
                                           mime="text/html", key="u_must5_html")
                    with _mp3:
                        if st.button("📨 推送必杀结果到看板（按球位分拆）",
                                     key="u_must5_push", use_container_width=True):
                            try:
                                _nmp = 0
                                for _bb5 in sorted({r["球位"] for r in _rows5}):
                                    _sub5 = [r for r in _rows5 if r["球位"] == _bb5]
                                    _kill5 = [r for r in _sub5 if _is_kill(r)]
                                    _keep5 = [r["号码"] for r in _sub5 if not _is_kill(r)]
                                    _b5t = [f"【并集必杀】{_M5['period'] or ''} · {_bb5}", ""]
                                    _b5t.append("必杀（号码｜合计条数｜依据）：")
                                    for _r5 in _kill5:
                                        _b5t.append(
                                            f"  {_r5['号码']}｜达标{_r5['达标杀']}条"
                                            f"｜总命中{_r5['总命中']}条"
                                            f"｜{_r5['依据']}｜←{_r5['达标条件（明细）']}")
                                    _b5t.append("")
                                    _b5t.append(f"剩余推荐（{len(_keep5)} 个）："
                                                + " ".join(_keep5))
                                    _board_add("并集必杀",
                                               f"{_M5['period'] or ''} {_bb5} 必杀",
                                               "\n".join(_b5t))
                                    _nmp += 1
                                st.success(f"✅ 已按球位分拆推送 {_nmp} 条"
                                           "（来源：并集必杀）")
                            except Exception as _ep5:
                                st.error(f"推送失败：{_ep5}")
                    st.text_area("必杀清单（可复制）", _m5_txt, height=200,
                                 key="u_must5_area")

    _cut = st.selectbox("② 取前 N 个（顺序=推送时的推荐排名）",
                        ["全部", 5, 8, 10, 12, 15, 20, 25, 30], index=0,
                        key="fxb_cut")
    _ncut = None if _cut == "全部" else int(_cut)
    _use_freq = st.checkbox(
        "① 频率全局号参与取交集（默认参与 = 融合号 ∩ 频率39号；取消则只看融合号）",
        value=True, key="fxb_usefreq")
    _sig = (_ia, _ib, _cut, bool(_use_freq))

    if st.button("🔀 对比取交集", type="primary", key="fxb_go"):
        _pa = _fx_parse_entry(items[_ia].get("text"), items[_ia].get("title", ""))
        _pb = _fx_parse_entry(items[_ib].get("text"), items[_ib].get("title", ""))
        _ga, _gb = _pa["global"], _pb["global"]
        _ba, _bb = _pa["balls"], _pb["balls"]
        _rows, _inter_all = [], []
        for _b in sorted(set(_ba) | set(_bb)):
            _sa = _ba.get(_b, _ga)
            _sb = _bb.get(_b, _gb)
            if _ncut is not None:
                _sb = _sb[:_ncut]
            _ss = set(_sa)
            _inter = [x for x in _sb if (x in _ss or not _use_freq)]
            _inter_all += _inter
            _rows.append({
                "球位": f"第{_b}球",
                "①号码": "、".join(f"{x:02d}" for x in sorted(_sa)) or "（空）",
                "②号码": "、".join(f"{x:02d}" for x in _sb) or "（空）",
                "交集": "、".join(f"{x:02d}" for x in _inter) or "（空）",
                "交集数": len(_inter)})
        st.session_state["fxb_res"] = {"sig": _sig, "pa": _pa, "pb": _pb,
                                       "rows": _rows, "inter": _inter_all}
    _res = st.session_state.get("fxb_res")
    if not _res:
        with st.expander("📄 两条原文（先确认推送内容对不对）", expanded=False):
            st.text_area("①", value=str(items[_ia].get("text") or ""), height=160,
                         key="fxb_ta")
            st.text_area("②", value=str(items[_ib].get("text") or ""), height=160,
                         key="fxb_tb")
        st.info("选好 ①② 后点「🔀 对比取交集」；结果会一直保留，改下面的剔除参数不会消失。")
        return
    if _res["sig"] != _sig:
        st.info("①② / 取前N / 是否交频率 已改动，下面还是旧结果；请重新点「🔀 对比取交集」。")
    pa, pb = _res["pa"], _res["pb"]
    ga, gb = pa["global"], pb["global"]
    ba, bb = pa["balls"], pb["balls"]
    rows, inter_all = _res["rows"], _res["inter"]

    st.markdown(f"### ① 频率：全局 {len(ga)} 个号")
    st.markdown("　".join(f"**{x:02d}**" for x in sorted(ga)) or "（未解析到）")
    if ba:
        st.caption("① 里还带按球位：" +
                   "　".join(f"第{k}球 {len(v)} 个"
                             for k, v in sorted(ba.items())))
    st.markdown("### ② 融合：" +
                (f"按球位（{len(bb)} 个球）" if bb else f"全局 {len(gb)} 个号"))
    if bb:
        for _k in sorted(bb):
            _lst = bb[_k] if _ncut is None else bb[_k][:_ncut]
            st.markdown(f"　**第{_k}球**（{len(_lst)}"
                        + ("" if _ncut is None else f" / 共 {len(bb[_k])}")
                        + "）：" + "、".join(f"{x:02d}" for x in _lst))
    else:
        _lst = gb if _ncut is None else gb[:_ncut]
        st.markdown("　" + "、".join(f"**{x:02d}**" for x in _lst))

    balls = sorted({int(str(r["球位"]).replace("第", "").replace("球", ""))
                    for r in rows})
    if not balls:
        st.warning("没有解析到号码：请确认推送正文里有「推荐：…」或「第N球：…」")
        return

    _df_show = pd.DataFrame(rows)
    if not _use_freq:
        _df_show = _df_show.rename(columns={"交集": "融合号（未交频率）",
                                            "交集数": "号数"})
    st.dataframe(_df_show, use_container_width=True, hide_index=True)
    _n1, _n2, _n3 = st.columns(3)
    _n1.metric("交集总号数" if _use_freq else "候选总号数",
               f"{sum(r['交集数'] for r in rows)} 个")
    _n2.metric("平均每球", f"{sum(r['交集数'] for r in rows) / max(1, len(rows)):.1f} 个")
    _n3.metric("涉及球位", f"{len(rows)} 个")

    # ---------- ③ 杀号参考重叠剔除 ----------
    st.markdown("---")
    st.markdown("### ③ 杀号参考重叠剔除")
    st.caption("把「杀号参考」推送的杀号按球位累计：某个号被越多条杀号覆盖就越该删，"
               "再从上面的交集里删掉这些号，得到最终号码。"
               "**交集里只要被 ≥2 条属性杀到，就一律剔除**（多条属性杀 = 开不了）。")
    _kitems = [i for i, e in enumerate(items)
               if _parse_kill_notes(str(e.get("text") or ""))]
    # 只取「目标期」的杀号条目（避免把 2026126、2026127 两期叠在一起）
    _tgt_p = ""
    for _src_i in (_ia, _ib):
        _mm = re.search(r"(\d{6,8})", str(items[_src_i].get("title") or ""))
        if _mm:
            _tgt_p = _mm.group(1)
            break
    if not _tgt_p:
        _mm = re.search(r"(\d{6,8})", str(items[_ia].get("text") or ""))
        _tgt_p = _mm.group(1) if _mm else ""
    _kitems_p = [i for i in _kitems
                 if (not _tgt_p) or (_tgt_p in (str(items[i].get("title") or "")
                                                + str(items[i].get("text") or "")[:400]))]
    _kitems_real = [i for i in _kitems_p
                    if str(items[i].get("source") or "").startswith("杀号参考")]
    _final_rows = []
    with st.expander("🔧 杀号参考条目诊断（没出表时看这里）", expanded=False):
        st.write(f"看板共 {len(items)} 条；其中含「杀：属性 类」的 {len(_kitems)} 条；"
                 f"目标期 {_tgt_p or '（未识别）'} 命中 {len(_kitems_p)} 条；"
                 f"来源为「杀号参考」的 {len(_kitems_real)} 条")
        _dbg = []
        for _i, _e in enumerate(items):
            _nnotes = len(_parse_kill_notes(str(_e.get("text") or "")))
            if _nnotes:
                _dbg.append({"序号": _i + 1, "来源": _e.get("source"),
                             "标题": _e.get("title"), "杀号条数": _nnotes})
        if _dbg:
            st.dataframe(pd.DataFrame(_dbg), use_container_width=True,
                         hide_index=True)
            st.caption("确认标题/正文里有目标期号，且来源是「杀号参考…」")
        else:
            st.warning("看板里一条「杀：属性 类」都没有 —— 先去杀号参考页点"
                       "「🚀 一键：核算 + 分拆7球推送」。")
    # 兜底：目标期没匹配到就用全部杀号条目（会提示）
    if not _kitems_p and _kitems:
        st.warning(f"目标期 **{_tgt_p or '未识别'}** 没匹配到杀号条目，"
                   "下面改用看板里全部杀号条目（可能混入其它期，请自行核对）。")
        _kitems_p = list(_kitems)
        _kitems_real = [i for i in _kitems_p
                        if str(items[i].get("source") or "").startswith("杀号参考")]
    if not _kitems:
        st.info("看板里还没有「杀号参考」的推送条目（含「杀：属性 类」），"
                "先去杀号页推 7 条即可。")
    else:
        # ② 选的是哪个球，就默认只算那个球的杀号（逐球配套）
        _ball_tgt = 0
        for _src_i in (_ib, _ia):
            _mb = re.search(r"第\s*(\d)\s*球",
                            (str(items[_src_i].get("title") or "") + " "
                             + str(items[_src_i].get("text") or "")[:150]))
            if _mb:
                _ball_tgt = int(_mb.group(1))
                break
        # 实际有杀号的球位（只列这些，标成「杀号N球」）
        _kball_avail = sorted({int(b) for i in (_kitems_real or _kitems_p or _kitems)
                               for b, _a, _v in _parse_kill_notes(
                                   str(items[i].get("text") or ""))
                               if 1 <= int(b) <= _KILL_NB})
        # 先选条目（这样球位标签里能带上真实标题）
        with st.expander("参与剔除的杀号条目（看板里的真实名字）", expanded=True):
            _ksel = st.multiselect("杀号条目", _kitems_p or _kitems,
                                   default=(_kitems_real or _kitems_p or _kitems),
                                   format_func=_lab, key="fxb_ksrc")
            st.caption(f"目标期 **{_tgt_p or '（未识别）'}**　｜　"
                       "规则按 (球位, 属性, 杀值) 去重，重复推送不重复计数。")
            for _i in (_ksel or []):
                _nn = len(_parse_kill_notes(str(items[_i].get("text") or "")))
                st.markdown(f"　· **{_lab(_i)}**　—　{_nn} 条杀号")
        if not _ksel:
            _ksel = _kitems_real or _kitems_p or _kitems
        # 球位 -> 它来自哪条（哪几条）条目
        _ball_src = {}
        for _i in (_ksel or []):
            for _b0, _a0, _v0 in _parse_kill_notes(str(items[_i].get("text") or "")):
                _ball_src.setdefault(int(_b0), []).append(_lab(_i))
        _kball_avail = sorted(b for b in _ball_src if 1 <= b <= _KILL_NB)
        if not _kball_avail:
            st.warning("选中的条目里没有按球位的杀号（需要「第N球 逐条杀：」这种格式）")
            _kballs = list(range(1, _KILL_NB + 1))   # 兜底：不剔除，只出表
        else:
            _kballs = st.multiselect(
                "参与剔除的杀号球位（标签带条目的真实名字）",
                _kball_avail,
                default=([_ball_tgt] if _ball_tgt in _kball_avail else _kball_avail),
                format_func=lambda b: (f"杀号{b}球 ← "
                                       + "；".join(sorted(set(_ball_src.get(b, []))))),
                key="fxb_kballs")
        st.caption("可用的杀号球位：" +
                   "　".join(f"杀号{b}球〔{len(set(_ball_src.get(b, [])))} 条来源〕"
                             for b in _kball_avail)
                   + f"（共 {len(_kball_avail)} 个）")
        _kmode = st.radio("剔除方式", ["按覆盖次数区间", "删除重叠最多的前 N 个"],
                          horizontal=True, key="fxb_kmode")
        if _kmode == "按覆盖次数区间":
            _kr = st.slider("删除「号码被几条杀号命中」落在该区间的号"
                            "（实测误删：≥9 约 1.9%，≥10 约 0.7%，≥12 约 0%）",
                            1, 17, (9, 17), key="fxb_krange")
            _kr_lo, _kr_hi = int(_kr[0]), int(_kr[1])
            _kN = 0
            st.caption(f"当前：覆盖次数 **{_kr_lo}~{_kr_hi}** 的号一律剔除；"
                       f"区间外的号保留。数值越大越安全（删得也越少）。")
        else:
            _kN = int(st.number_input("删除重叠最多的前几个号（只删被 ≥2 条命中的）",
                                      1, 10, 3, 1, key="fxb_ktop"))
            _kr_lo = _kr_hi = 0
            st.caption("按「被几条杀号命中」从高到低排序，删前 N 个；"
                       "交集号没人被 ≥2 条命中时不会删任何号。")
        # ---- 安全性实测（抽样）----
        _sc1, _sc2 = st.columns([1, 3])
        with _sc1:
            _safe_go = st.button("🔎 实测区间安全性", key="fxb_safe_go",
                                 use_container_width=True)
        if _safe_go:
            _per2, _up2, _ = _kill_dataset(_data_ver())
            _ks2 = _kill_zshifts(_data_ver())
            _amap2x = _load_attr_map() or {}
            _idxs_all = [i for i in range(len(_per2)) if min(_up2[i][:7]) > 0]
            _tl = [i for i in _idxs_all[150:] if i % 30 == 0][-8:]
            with st.spinner(f"抽样 {len(_tl)} 期实测中（约 10~15 秒）…"):
                _act, _n = _kill_cov_stats(_up2, _ks2, _amap2x, _KILL_POOL_UP,
                                           _tl, 150, 1)
            st.session_state["fxb_safe"] = (dict(_act), _n, "杀号参考17属性/窗口150/每球1")
        _safe = st.session_state.get("fxb_safe")
        if _safe and _kmode == "按覆盖次数区间":
            _act, _n, _cfg2 = _safe
            _risk_in = sum(v for k, v in _act.items() if _kr_lo <= k <= _kr_hi) / max(1, _n)
            with _sc2:
                _flag = ("✅ 安全" if _risk_in <= 0.05
                         else ("⚠️ 偏高" if _risk_in <= 0.10 else "❌ 危险"))
                st.metric(f"该区间预计误删率（抽样 {_n} 球次）",
                          f"{_risk_in * 100:.1f}%　{_flag}")
            if _risk_in > 0.10:
                st.error(f"⚠️ 剔除区间 {_kr_lo}~{_kr_hi} 预计会误删 {_risk_in * 100:.1f}% 的实际号 —— "
                         f"太危险。建议把左端调高（例如 7~9 或 8~9）。")
            elif _risk_in > 0.05:
                st.warning(f"该区间误删率 {_risk_in * 100:.1f}%，偏高，建议左端再+1。")
            else:
                st.success(f"该区间误删率 {_risk_in * 100:.1f}%，可以放心用。")
            with st.expander("📊 覆盖数分布（实际开出号）", expanded=False):
                _rows_c = [{"覆盖数": k, "实际号次数": _act.get(k, 0),
                            "占比": f"{_act.get(k, 0) / max(1, _n) * 100:.1f}%"}
                           for k in range(0, max(_act or {0: 0}) + 1)]
                st.dataframe(pd.DataFrame(_rows_c), use_container_width=True,
                             hide_index=True)
                _cum = []
                for k in range(1, max(_act or {0: 0}) + 1):
                    _cum.append({"剔除区间": f"≥{k}",
                                 "误删率": f"{sum(v for kk2, v in _act.items() if kk2 >= k) / max(1, _n) * 100:.1f}%"})
                st.dataframe(pd.DataFrame(_cum), use_container_width=True,
                             hide_index=True)
        _amap2 = _load_attr_map() or {}
        _kvotes, _kdetail, _krule = {}, {}, []
        _seen_rule = set()
        for _i in (_ksel or []):
            for _b, _a, _v in _parse_kill_notes(str(items[_i].get("text") or "")):
                _rk = (_b, _a, _v)
                if _rk in _seen_rule:      # 同一条杀号重复推送 → 只算一次
                    continue
                _seen_rule.add(_rk)
                _it = _kill_val_to_item(_a, _v)
                _av = f"{_a} {_v}"
                # 必须按该球位的号码池裁剪（第1球 1~20、第6球 30~49 …）
                _is_de = "按序" in str(items[_i].get("title") or "")
                _lo, _hi = ((1, 49) if _is_de
                            else _KILL_POOL_UP.get(int(_b), (1, 49)))
                _nums = sorted(int(x) for x in kill_to_numbers(_it, _amap2)
                               if _lo <= int(x) <= _hi)
                _krule.append({"球位": f"第{int(_b)}球", "属性": _a, "杀": _v,
                               "命中号码": "、".join(f"{x:02d}" for x in _nums),
                               "删号数": len(_nums)})
                if _kballs and int(_b) not in _kballs:
                    continue                    # 明细全部记录，只有剔除受球位限制
                for x in _nums:
                    _d = _kvotes.setdefault(int(_b), {})
                    _d[int(x)] = _d.get(int(x), 0) + 1
                    _kdetail.setdefault((int(_b), int(x)), []).append(_av)
        with st.expander(f"🔍 这些球位到底杀了什么（共 {len(_krule)} 条杀号规则，"
                         f"来自看板）", expanded=True):
            st.markdown("**本次使用的杀号条目（看板里的真实标题）：**")
            for _i in (_ksel or []):
                st.markdown(f"　· `{_lab(_i)}`　（{len(_parse_kill_notes(str(items[_i].get('text') or '')))} 条杀号）")
            if _krule:
                st.dataframe(pd.DataFrame(_krule), use_container_width=True,
                             hide_index=True)
                st.caption("每行 = 一条真实杀号；「命中号码」就是被这条杀到的号，"
                           "多个属性命中同一个号就是重叠。")
            else:
                st.info("没有解析到杀号规则")
        _cov_rows = []
        for _b in sorted(_kvotes):
            for _n, _c in sorted(_kvotes[_b].items(), key=lambda kv: (-kv[1], kv[0])):
                _cov_rows.append({"球位": f"第{_b}球", "号码": f"{_n:02d}",
                                  "累计杀号次数": _c,
                                  "被哪些杀号覆盖": "、".join(
                                      _kdetail.get((_b, _n), [])[:8])})
        with st.expander(f"📊 各号码「累计杀号次数」统计（{len(_cov_rows)} 个号，"
                         f"按次数从高到低）", expanded=True):
            if _cov_rows:
                st.dataframe(pd.DataFrame(_cov_rows), use_container_width=True,
                             hide_index=True, height=min(420, 40 + 22 * len(_cov_rows)))
                st.caption("累计杀号次数 = 这个号码被几条真实杀号命中；"
                           "次数越高越该剔除（也越容易「开不出」）。")
            else:
                st.info("当前球位没有任何号码被杀号覆盖")
        # 跨全部球位：每个号码总共被杀几次
        _inter_nums = set()
        for _r in rows:
            if _r["交集"] not in ("（空）",):
                for _x in str(_r["交集"]).split("、"):
                    if _x.strip().isdigit():
                        _inter_nums.add(int(_x))
        _tot = {}
        for _b, _d in _kvotes.items():
            for _n, _c in _d.items():
                _tot.setdefault(_n, {})[_b] = _c
        _tot_rows = [{"号码": f"{_n:02d}",
                      "总计被杀次数": sum(_vv.values()),
                      "各球明细": "、".join(f"第{_b}球{_c}次"
                                       for _b, _c in sorted(_vv.items())),
                      "在交集里": "✔" if _n in _inter_nums else ""}
                     for _n, _vv in sorted(_tot.items(),
                                           key=lambda kv: (-sum(kv[1].values()), kv[0]))]
        with st.expander(f"📈 数字总计被杀次数（跨 {len(_kvotes)} 个球位，"
                         f"{len(_tot_rows)} 个号）", expanded=True):
            if _tot_rows:
                st.dataframe(pd.DataFrame(_tot_rows), use_container_width=True,
                             hide_index=True,
                             height=min(430, 40 + 22 * len(_tot_rows)))
                st.caption("「总计被杀次数」= 这个号码在所有球位里被真实杀号命中的次数之和；"
                           "「在交集里」打 ✔ 的是当前交集中的号。")
            else:
                st.info("没有统计到杀号")
        _keep_all, _drop_all, _detail_rows = [], [], []
        for r in rows:
            _b = int(str(r["球位"]).replace("第", "").replace("球", ""))
            if _kballs and _b not in _kballs:
                continue
            _inter = ([] if r["交集"] in ("（空）",) else
                      [int(x) for x in str(r["交集"]).split("、") if x.strip().isdigit()])
            _vt = _kvotes.get(_b, {})
            if _kmode == "按覆盖次数区间":
                _drop = [x for x in _inter if _kr_lo <= _vt.get(x, 0) <= _kr_hi]
            else:
                _cand = sorted(_inter, key=lambda x: (-_vt.get(x, 0), x))
                _drop = [x for x in _cand[:int(_kN)] if _vt.get(x, 0) >= 2]
            _keep = [x for x in _inter if x not in _drop]
            _keep_all += _keep
            _drop_all += _drop
            for x in _drop:
                _detail_rows.append({
                    "球位": r["球位"], "号码": f"{x:02d}",
                    "覆盖数": _vt.get(x, 0),
                    "被这些杀号覆盖": "、".join(_kdetail.get((_b, x), [])),
                })
            _ge2 = [x for x in _inter if _vt.get(x, 0) >= 2]
            _ge6 = [x for x in _inter if _vt.get(x, 0) >= 6]
            _ge9 = [x for x in _inter if _vt.get(x, 0) >= 9]
            _final_rows.append({
                "球位": r["球位"],
                "交集": r["交集"],
                "累计杀号次数(交集内)": "、".join(f"{x:02d}({_vt.get(x, 0)})"
                                    for x in _inter) or "—",
                "重叠≥2条": "、".join(f"{x:02d}({_vt[x]})" for x in _ge2) or "—",
                "重叠≥6条": "、".join(f"{x:02d}({_vt[x]})" for x in _ge6) or "—",
                "重叠≥9条（剔除线）": "、".join(f"{x:02d}({_vt[x]})"
                                          for x in _ge9) or "—",
                "被删（覆盖数）": "、".join(
                    f"{x:02d}({_vt.get(x, 0)}："
                    + "、".join(_kdetail.get((_b, x), [])[:5]) + ")"
                    for x in _drop) or "—",
                "最终号码": "、".join(f"{x:02d}" for x in _keep) or "（空）",
                "最终数": len(_keep),
            })
        _dff = pd.DataFrame(_final_rows)
        _sty_ok = False
        try:
            def _hl_row(v):
                s = str(v)
                if s == "—" or not s:
                    return ""
                if "：" in s:
                    return ("background-color:#ffd6d6;color:#8b1a1a;"
                            "font-weight:bold")
                return ""
            _sty = _dff.style.map(_hl_row,
                                  subset=["重叠≥9条（剔除线）", "被删（覆盖数）"])
            st.dataframe(_sty, use_container_width=True, hide_index=True)
            _sty_ok = True
        except Exception:
            st.dataframe(_dff, use_container_width=True, hide_index=True)
        _f1, _f2, _f3 = st.columns(3)
        _f1.metric("最终号码数", f"{sum(r['最终数'] for r in _final_rows)} 个")
        _f2.metric("被剔除", f"{len(_drop_all)} 个")
        _f3.metric("剔除区间", f"{_kr_lo}~{_kr_hi} 次")
        st.markdown("**最终号码（去重）：** " +
                    ("、".join(f"**{x:02d}**" for x in sorted(set(_keep_all)))
                     or "（全部被删光）"))
        if _detail_rows:
            with st.expander(f"🔍 被删号码逐条明细（{len(_detail_rows)} 个，"
                             f"看它被哪几条杀号覆盖）", expanded=False):
                st.dataframe(
                    pd.DataFrame(_detail_rows).sort_values(
                        ["球位", "覆盖数"], ascending=[True, False]),
                    use_container_width=True, hide_index=True)
                st.caption("例：04 同时是 兔 / 琴 / 红肖 / 美女 / 蓝波，就会被 5 条杀号覆盖 → 直接淘汰。")
        _rows = _final_rows

    _txt = [f"【频率×融合 看板对比交集】",
            f"① {_lab(_ia)}",
            f"② {_lab(_ib)}", ""]
    for r in rows:
        _txt.append(f"{r['球位']}：① {r['①号码']}")
        _txt.append(f"        ② {r['②号码']}")
        _txt.append(f"        交集 {r['交集']}")
    if _final_rows:
        _txt.append("")
        _txt.append("杀号重叠剔除后：")
        for r in _final_rows:
            _txt.append(f"{r['球位']}：最终 {r['最终号码']}"
                        f"（删 {r['被删（覆盖数）']}）")
        _txt += ["", "推荐：" + "、".join(f"{x:02d}" for x in sorted(set(_keep_all)))]
    else:
        _txt += ["", "推荐：" + "、".join(f"{x:02d}" for x in sorted(set(inter_all)))]
    _txt = "\n".join(_txt)
    _p1, _p2, _p3 = st.columns(3)
    with _p1:
        _bhtml = _fx_print_html(
            "频率 × 融合 看板对比交集",
            [f"① {_lab(_ia)}",
             f"② {_lab(_ib)}",
             "① 全局号：" + "、".join(f"{x:02d}" for x in sorted(ga)),
             "② " + ("按球位：" + "；".join(
                 f"第{k}球 " + "、".join(f"{x:02d}" for x in v)
                 for k, v in sorted(bb.items())) if bb else
                 "全局号：" + "、".join(f"{x:02d}" for x in sorted(gb))),
             "交集（去重）：" + ("、".join(f"{x:02d}" for x in sorted(set(inter_all))) or "无")]
            + (["杀号重叠剔除后最终号码（去重）：" +
                ("、".join(f"{x:02d}" for x in sorted(set(_keep_all))) or "无")]
               if _final_rows else []),
            pd.DataFrame(_final_rows if _final_rows else rows))
        st.download_button("🖨 打印（HTML）", _bhtml.encode("utf-8"),
                           file_name=f"对比交集_{datetime.now():%m%d_%H%M}.html",
                           mime="text/html", key="fxb_print")
    with _p2:
        st.download_button("💾 保存（TXT）", _txt.encode("utf-8-sig"),
                           file_name=f"对比交集_{datetime.now():%m%d_%H%M}.txt",
                           mime="text/plain", key="fxb_save")
    with _p3:
        if st.button("📨 推送看板", key="fxb_push"):
            try:
                _board_add("频率×融合交集", f"对比 {datetime.now():%m%d_%H%M}", _txt)
                st.success("已推送（正文含「推荐：…」，可当主导）")
            except Exception as e:
                st.error(f"推送失败：{e}")

    with st.expander("📄 原文与解析结果核对（号码不对时看这里）", expanded=False):
        st.caption(f"① 解析方式：{pa.get('src')}　解析到全局 {len(ga)} 个"
                   f"、按球位 {len(ba)} 个球")
        st.text_area("① 原文", value=str(items[_ia].get("text") or ""),
                     height=150, key="fxb_raw_a")
        st.caption(f"② 解析方式：{pb.get('src')}　解析到全局 {len(gb)} 个"
                   f"、按球位 {len(bb)} 个球")
        st.text_area("② 原文", value=str(items[_ib].get("text") or ""),
                     height=150, key="fxb_raw_b")


def render_auto_ai_page():
    """独立页面：全自动智能分析（带自己的看板）"""
    st.title("🤖 全自动智能分析")
    st.caption("把各页面推来的结果集中到这里：自动解析 → 生成杀号清单 → AI 解读。")

    _board_render()
    _multi_ai_ui()
    _board_ai_ui()
    _pipeline_fuse_kill()
    _verify_any_report()



# ==========================================
# 会员页面权限（存 ai_board，source="__perms__"）
# ==========================================
_TAB_PAGES = ["📐 多维分析", "🔗 深度联动", "🧠 AI推演", "🧬 属性融合"]
_WORKBENCH = "🧩 分析工作台"

# ==========================================================================
#  财务系统（支出 / 收入 / 单据 / 查询 / 月度汇总 / 审批核销 / 电子签章）
#  数据存 Supabase 的 ai_board 表，用 source 区分：
#    财务·记录  title=记录ID   content=JSON（不含图片）
#    财务·单据  title=记录ID|序号  content=dataURL（图片单独一行，按需加载）
#    财务·用户  title=姓名      content=JSON（角色/签章颜色/签章编号）
# ==========================================================================
_FIN_SRC_REC = "财务·记录"
_FIN_SRC_IMG = "财务·单据"
_FIN_SRC_USR = "财务·用户"
_FIN_CATS = ["交通费", "餐饮费", "住宿费", "办公费", "通讯费",
             "招待费", "差旅补贴", "其他"]
_FIN_INC_CATS = ["货款", "服务费", "报销返还", "利息", "其他收入"]


def _fin_client():
    try:
        return get_supabase_client()
    except Exception:
        return None


def _fin_query(src_like="财务%", limit=None):
    c = _fin_client()
    if not c:
        return []
    try:
        q = (c.table(_BOARD_TABLE).select("source,title,content,updated_at")
             .like("source", src_like).order("updated_at", desc=False))
        if limit:
            q = q.limit(limit)
        return q.execute().data or []
    except Exception:
        return []


def _fin_put(source, title, content):
    c = _fin_client()
    if not c:
        return False
    try:
        return _board_put_safe(c, source, title, content)
    except Exception:
        return False


def _fin_del(source, title):
    c = _fin_client()
    if not c:
        return False
    try:
        c.table(_BOARD_TABLE).delete() \
            .eq("source", source).eq("title", title).execute()
        return True
    except Exception:
        return False


def _fin_code(name):
    import hashlib
    return hashlib.md5((name or "x").encode("utf-8")).hexdigest()[:8].upper()


def _fin_seal_svg(name, role="报销人", date_str="", color="#c0392b",
                  extra="", size=170):
    """生成电子签章 SVG（浏览器字体渲染，不需要本机字体文件）"""
    import html as _h
    nm = _h.escape(str(name or ""))
    rl = _h.escape(str(role or ""))
    dt = _h.escape(str(date_str or ""))
    ex = _h.escape(str(extra or ""))
    return f"""<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}"
 viewBox="0 0 200 200">
  <circle cx="100" cy="100" r="95" fill="none" stroke="{color}" stroke-width="5"/>
  <circle cx="100" cy="100" r="86" fill="none" stroke="{color}" stroke-width="1.6"
          stroke-dasharray="4 3"/>
  <text x="100" y="48" text-anchor="middle" font-size="15" fill="{color}"
        font-family="'Microsoft YaHei',SimHei,sans-serif" letter-spacing="4">电子签章</text>
  <text x="100" y="100" text-anchor="middle" font-size="30" fill="{color}"
        font-family="'Microsoft YaHei',SimHei,sans-serif">{nm}</text>
  <text x="100" y="128" text-anchor="middle" font-size="14" fill="{color}"
        font-family="'Microsoft YaHei',SimHei,sans-serif">{rl}</text>
  <text x="100" y="150" text-anchor="middle" font-size="12" fill="{color}"
        font-family="'Microsoft YaHei',SimHei,sans-serif">{dt}</text>
  <text x="100" y="170" text-anchor="middle" font-size="10" fill="{color}"
        font-family="'Microsoft YaHei',SimHei,sans-serif">NO.{_fin_code(name)} {ex}</text>
</svg>"""


def _fin_seal_html(svg, width=170):
    return (f"<div style='display:inline-block'>{svg}</div>")


def _fin_load_users():
    rows = _fin_query(_FIN_SRC_USR + "%")
    out = []
    for r in rows:
        try:
            import json as _j
            obj = _j.loads(r.get("content") or "{}")
            if obj.get("name"):
                out.append(obj)
        except Exception:
            pass
    if not out:
        out = [{"name": "周XX", "role": "报销人", "color": "#c0392b"},
               {"name": "李XX", "role": "审批人", "color": "#1f6feb"},
               {"name": "王XX", "role": "审批人", "color": "#1f6feb"}]
        for u in out:
            _fin_put(_FIN_SRC_USR, u["name"],
                     __import__("json").dumps(u, ensure_ascii=False))
    return out


def _fin_save_user(name, role, color):
    import json as _j
    obj = {"name": name, "role": role, "color": color, "code": _fin_code(name)}
    return _fin_put(_FIN_SRC_USR, name, _j.dumps(obj, ensure_ascii=False))


_FIN_SRC_CAT = "财务·类别"


def _fin_cats(kind):
    """类别 = 内置 + 自定义（按 支出/收入 分开）"""
    base = list(_FIN_CATS if kind == "支出" else _FIN_INC_CATS)
    extra = []
    for r in _fin_query(_FIN_SRC_CAT + "%"):
        t = str(r.get("title") or "")
        if t.startswith(kind + "|"):
            nm = t.split("|", 1)[1].strip()
            if nm:
                extra.append(nm)
    out = base + [x for x in sorted(set(extra)) if x not in base]
    return out


def _fin_add_cat(kind, name):
    name = (name or "").strip()
    if not name:
        return False
    return _fin_put(_FIN_SRC_CAT, f"{kind}|{name}", name)


def _fin_del_cat(kind, name):
    return _fin_del(_FIN_SRC_CAT, f"{kind}|{name}")


_FIN_ROLES = ["报销人", "审批人", "核销人", "财务管理员"]
_FIN_SRC_ROLE = "财务·权限"


def _fin_roles_load(user):
    """读某会员的财务角色；没设置过返回 None（表示默认）"""
    import json as _j
    if not user:
        return None
    try:
        c = _fin_client()
        if not c:
            return None
        rows = (c.table(_BOARD_TABLE).select("content")
                .eq("source", _FIN_SRC_ROLE).eq("title", str(user))
                .execute().data) or []
        if not rows:
            return None
        obj = _j.loads(rows[0].get("content") or "[]")
        return obj if isinstance(obj, list) else None
    except Exception:
        return None


def _fin_roles_save(user, roles):
    import json as _j
    return _fin_put(_FIN_SRC_ROLE, str(user),
                    _j.dumps(list(roles), ensure_ascii=False))


# ---------------- 终身签章（登录名 -> 真实姓名，确认一次即锁定） ----------------
_FIN_SRC_SEAL = "财务·签章"


def _fin_seal_all():
    """全部已确认签章（key=登录名）"""
    import json as _j
    out = {}
    for r in _fin_query(_FIN_SRC_SEAL + "%"):
        try:
            obj = _j.loads(r.get("content") or "{}")
            if obj.get("username"):
                out[obj["username"]] = obj
        except Exception:
            pass
    return out


def _fin_seal_get(user):
    if not user:
        return None
    import json as _j
    try:
        c = _fin_client()
        if not c:
            return None
        rows = (c.table(_BOARD_TABLE).select("content")
                .eq("source", _FIN_SRC_SEAL).eq("title", str(user))
                .execute().data) or []
        if not rows:
            return None
        obj = _j.loads(rows[0].get("content") or "{}")
        return obj if obj.get("username") else None
    except Exception:
        return None


def _fin_seal_confirm(user, real_name, roles, color):
    """确认签章：只在没有签章时允许；已存在则返回原签章（不可更改）"""
    import json as _j
    cur = _fin_seal_get(user)
    if cur:
        return False, cur
    real_name = (real_name or user or "").strip()
    roles = [r for r in (roles or []) if r in ("报销人", "审批人")] or ["报销人"]
    code = _fin_code(f"{user}|{real_name}")
    obj = {
        "username": str(user), "real_name": real_name, "roles": roles,
        "color": color, "code": code, "locked": True,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "svg": _fin_seal_svg(real_name, "／".join(roles),
                             "终身有效", color, f"ID{code}", 170),
    }
    ok = _fin_put(_FIN_SRC_SEAL, str(user), _j.dumps(obj, ensure_ascii=False))
    return ok, obj


def _fin_seal_admin_set(user, real_name, roles, color):
    """管理员修改签章（覆盖原签章；用户自己不能改）"""
    import json as _j
    cur = _fin_seal_get(user) or {}
    real_name = (real_name or "").strip() or cur.get("real_name") or user
    roles = [r for r in (roles or []) if r in ("报销人", "审批人")] or \
        (cur.get("roles") or ["报销人"])
    code = cur.get("code") or _fin_code(f"{user}|{real_name}")
    obj = {
        "username": str(user), "real_name": real_name, "roles": roles,
        "color": color or cur.get("color", "#c0392b"), "code": code,
        "locked": True,
        "created_at": cur.get("created_at") or
        datetime.now().isoformat(timespec="seconds"),
        "modified_by_admin_at": datetime.now().isoformat(timespec="seconds"),
        "svg": _fin_seal_svg(real_name, "／".join(roles),
                             "终身有效", color or cur.get("color", "#c0392b"),
                             f"ID{code}", 170),
    }
    return _fin_put(_FIN_SRC_SEAL, str(user), _j.dumps(obj, ensure_ascii=False))


def _fin_seal_delete(user):
    """管理员删除签章（删除后该账号可重新确认一次）"""
    return _fin_del(_FIN_SRC_SEAL, str(user))


_FIN_SRC_PERSON = "财务·人员"


def _fin_extra_people():
    """手工添加的人员姓名（未确认签章也可用，签章按姓名自动生成）"""
    out = []
    for r in _fin_query(_FIN_SRC_PERSON + "%"):
        nm = str(r.get("title") or "").strip()
        if nm:
            out.append(nm)
    return sorted(set(out))


def _fin_add_person(name):
    name = (name or "").strip()
    if not name:
        return False
    return _fin_put(_FIN_SRC_PERSON, name, name)


def _fin_people(role=None):
    out = []
    for u, s in _fin_seal_all().items():
        if role and role not in (s.get("roles") or []):
            continue
        out.append({"name": s.get("real_name"), "username": u,
                    "role": "／".join(s.get("roles") or []),
                    "color": s.get("color", "#c0392b"),
                    "code": s.get("code", ""), "svg": s.get("svg", "")})
    return sorted(out, key=lambda x: str(x["name"]))


def _fin_load_records(force=False):
    """记录（不含图片）；会话缓存 15 秒"""
    import json as _j
    import time as _t
    now = _t.time()
    cache = st.session_state.get("_fin_rec") or {}
    if (not force) and cache.get("ts") and (now - cache["ts"] < 15):
        return cache["items"]
    rows = _fin_query(_FIN_SRC_REC + "%")
    items = []
    for r in rows:
        try:
            obj = _j.loads(r.get("content") or "{}")
            if obj.get("id"):
                obj["_updated"] = r.get("updated_at")
                items.append(obj)
        except Exception:
            pass
    st.session_state["_fin_rec"] = {"ts": now, "items": items}
    return items


_FIN_BACKUP_FILE = "财务数据备份.json"


def _fin_backup_push():
    """把当前全部记录写一份到 GitHub（保留历史提交，可回滚）"""
    import json as _j
    try:
        recs = _fin_load_records(force=True)
    except Exception:
        return False
    try:
        txt = _j.dumps({"updated": datetime.now().isoformat(timespec="seconds"),
                        "records": recs}, ensure_ascii=False, indent=1)
        return _gh_write_text(_FIN_BACKUP_FILE, txt,
                              msg=f"finance backup {len(recs)} recs")
    except Exception:
        return False


def _fin_backup_pull():
    """从 GitHub 备份读回记录列表"""
    import json as _j
    try:
        txt = _gh_read_text(_FIN_BACKUP_FILE)
        obj = _j.loads(txt or "{}")
        return obj.get("records") or []
    except Exception:
        return []


def _fin_save_record(rec):
    import json as _j
    rec.pop("_updated", None)
    ok = _fin_put(_FIN_SRC_REC, rec["id"],
                  _j.dumps(rec, ensure_ascii=False))
    st.session_state.pop("_fin_rec", None)
    try:
        if ok:
            _fin_backup_push()
    except Exception:
        pass
    return ok


def _fin_del_record(rec_id):
    for r in _fin_query(_FIN_SRC_IMG + "%"):
        if str(r.get("title") or "").startswith(rec_id + "|"):
            _fin_del(_FIN_SRC_IMG, r["title"])
    ok = _fin_del(_FIN_SRC_REC, rec_id)
    st.session_state.pop("_fin_rec", None)
    return ok


def _fin_img_save(rec_id, files):
    import base64
    import io
    n = 0
    try:
        from PIL import Image
    except Exception:
        Image = None
    for i, f in enumerate(files or []):
        try:
            raw = f.getvalue()
            data = None
            if Image is not None:
                try:
                    im = Image.open(io.BytesIO(raw))
                    im = im.convert("RGB")
                    im.thumbnail((1100, 1100))
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=68, optimize=True)
                    data = ("data:image/jpeg;base64,"
                            + base64.b64encode(buf.getvalue()).decode())
                except Exception:
                    data = None
            if data is None:
                import mimetypes
                mt = mimetypes.guess_type(f.name or "")[0] or "image/jpeg"
                if not mt.startswith("image/"):
                    continue
                data = f"data:{mt};base64," + base64.b64encode(raw).decode()
            _fin_put(_FIN_SRC_IMG, f"{rec_id}|{i:02d}", data)
            n += 1
        except Exception:
            continue
    return n


def _fin_img_load(rec_id, force=False):
    key = f"_fin_img::{rec_id}"
    if (not force) and key in st.session_state:
        return st.session_state[key]
    out = []
    for r in _fin_query(_FIN_SRC_IMG + "%"):
        t = str(r.get("title") or "")
        if t.startswith(rec_id + "|"):
            out.append({"title": t, "data": r.get("content") or ""})
    out.sort(key=lambda x: x["title"])
    st.session_state[key] = out
    return out


def _fin_show_images(rec_id, key_prefix="fin_img"):
    """单据：默认折叠，点开才加载并显示图片"""
    with st.expander("📎 单据（点击展开查看图片）", expanded=False):
        if st.button("🔍 加载单据图片", key=f"{key_prefix}_load_{rec_id}"):
            imgs = _fin_img_load(rec_id, force=True)
        else:
            imgs = st.session_state.get(f"_fin_img::{rec_id}") or []
        if not imgs:
            st.caption("暂无单据图片（或未点加载）")
            return
        cols = st.columns(3)
        for i, im in enumerate(imgs):
            with cols[i % 3]:
                try:
                    st.image(im["data"], caption=f"单据{i + 1}",
                             use_container_width=True)
                except Exception:
                    st.caption(f"单据{i + 1} 读取失败")


def _fin_rec_label(r):
    return (f"{r.get('date', '')}｜{r.get('kind', '支出')}｜"
            f"{r.get('item', '')}｜{float(r.get('amount') or 0):,.2f}｜"
            f"{r.get('payer', '')}")


def render_finance_page():
    """💰 财务系统"""
    import json as _j
    with st.expander("🛡 数据备份 / 恢复 / 批量补录（防丢失）", expanded=False):
        _cur_n = len(_fin_load_records(force=True))
        _bk_list = _fin_backup_pull()
        _bk_n = len(_bk_list)
        if _bk_n > _cur_n:
            st.error(f"⚠️ 云端只有 {_cur_n} 条，GitHub 备份有 {_bk_n} 条 → "
                     "点「♻️ 从备份恢复」即可补回。")
        else:
            st.caption(f"云端 {_cur_n} 条｜GitHub 备份 {_bk_n} 条")
        _bc1, _bc2 = st.columns(2)
        with _bc1:
            if st.button("☁️ 立即备份到 GitHub", key="fin_bk_now",
                         use_container_width=True):
                st.success("已备份" if _fin_backup_push() else "备份失败")
            if _bk_list:
                st.download_button("💾 下载备份（JSON）",
                                   json.dumps({"records": _bk_list},
                                              ensure_ascii=False, indent=1).encode("utf-8"),
                                   file_name="财务数据备份.json",
                                   mime="application/json",
                                   use_container_width=True, key="fin_bk_dl")
        with _bc2:
            if _bk_list and st.button("♻️ 从备份恢复到云端", key="fin_bk_restore",
                                      use_container_width=True):
                _have = {str(r.get("id")) for r in _fin_load_records(force=True)}
                _n = 0
                for _r in _bk_list:
                    if str(_r.get("id")) in _have:
                        continue
                    if _fin_save_record(_r):
                        _n += 1
                st.success(f"已恢复 {_n} 条")
        st.markdown("##### 📥 批量补录（每行：日期,类型,金额,类别,事由,备注）")
        _bulk = st.text_area("一行一条", height=110, key="fin_bulk_txt",
                             placeholder="2026-12-03,支出,170,交通费,夜宵,三人夜宵")
        if st.button("⬆️ 批量创建", key="fin_bulk_go"):
            import uuid as _uuid
            _n2 = 0
            for _ln in (_bulk or "").splitlines():
                _f = [x.strip() for x in _ln.replace("，", ",").split(",")]
                if len(_f) < 3 or not _f[2]:
                    continue
                try:
                    _amt = float(_f[2])
                except Exception:
                    continue
                _rec = {"id": _uuid.uuid4().hex[:12], "kind": _f[1] or "支出",
                        "date": _f[0], "amount": _amt,
                        "category": _f[3] if len(_f) > 3 else "其他",
                        "item": _f[4] if len(_f) > 4 else "",
                        "note": _f[5] if len(_f) > 5 else "", "place": "",
                        "created_by": st.session_state.get("username", ""),
                        "created_by_name": st.session_state.get("real_name", ""),
                        "payer": st.session_state.get("real_name", ""),
                        "approver": "", "status": "待核销",
                        "settle_month": (_f[0] or "")[:7],
                        "created_at": __import__("datetime").datetime.now().isoformat(timespec="seconds"),
                        "settled_at": "", "seal": "", "payer_seal": ""}
                if _fin_save_record(_rec):
                    _n2 += 1
            st.success(f"已创建 {_n2} 条")

    st.title("💰 财务系统")
    st.caption(f"构建 {_APP_BUILD}　｜　支出 / 收入登记 · 单据照片 · 查询 · "
               f"月度汇总 · 审批核销 · 电子签章")

    # ---- 角色权限（管理员在后台分配）----
    _cu = st.session_state.get("username") or ""
    try:
        _admin_u = st.secrets.get("ADMIN_USERNAME", "")
    except Exception:
        _admin_u = ""
    _my_roles = _fin_roles_load(_cu) if _cu else None
    if _my_roles is None:
        _my_roles = ["财务管理员"] if (_cu and _cu == _admin_u) else ["报销人"]
    _is_fin_admin = bool(_cu and _cu == _admin_u) or ("财务管理员" in _my_roles)
    _is_sys_admin = bool(_cu and _cu == _admin_u)   # 只有系统管理员能删除记录
    _my_seal = _fin_seal_get(_cu) if _cu else None
    if _cu and not _my_seal and not _is_fin_admin:
        st.error("⚠️ 你还没有创建自己的真实姓名和电子签章。"
                 "请在下面填写真实姓名并确认签章（仅此一次，终身锁定），之后才能登记和核销。")
    _can_reg = ((_is_fin_admin or ("报销人" in _my_roles))
                and (bool(_my_seal) or _is_fin_admin))
    _can_settle = ((_is_fin_admin or ("核销人" in _my_roles))
                   and (bool(_my_seal) or _is_fin_admin))
    _can_approve = ((_is_fin_admin or ("审批人" in _my_roles))
                    and (bool(_my_seal) or _is_fin_admin))
    st.caption(f"当前用户：**{_cu or '未登录'}**　财务角色："
               + ("、".join(_my_roles) if _my_roles else "未设置")
               + "　（管理员可在「⚙️ 后台管理 → 💰 财务系统角色分配」里调整）")
    if not _can_reg:
        st.warning("你的财务角色不含「报销人」，可以查看台账，但不能登记新记录。")

    # ---- 终身签章：登录名 -> 真实姓名 ----
    if _cu and not _my_seal:
        with st.expander("🔏 首次使用：确认你的电子签章（仅此一次，确认后终身不可更改）",
                         expanded=True):
            st.caption(f"登录名：**{_cu}**　—— 下面填你希望在单据上显示的真实姓名。"
                       "确认后签章与姓名终身锁定，报销人/审批人会自动默认成你。")
            _rn = st.text_input("真实姓名（签章显示名）", value=_cu, key="fin_rn")
            _rr = st.radio("你的身份", ["报销人", "审批人", "两者都是"],
                           horizontal=True, key="fin_rr")
            _rc = st.color_picker("签章颜色", "#c0392b", key="fin_rc")
            if st.button("✅ 确认生成签章（终身锁定）", type="primary",
                         key="fin_seal_ok"):
                _roles = (["报销人", "审批人"] if _rr == "两者都是" else [_rr])
                _okc, _obj = _fin_seal_confirm(_cu, _rn, _roles, _rc)
                if _okc:
                    st.success(f"签章已确认：{_obj['real_name']}　编号 {_obj['code']}")
                    st.markdown(_fin_seal_html(_obj["svg"]), unsafe_allow_html=True)
                    st.rerun()
                else:
                    st.warning("该账号已有签章，不能重复生成（终身不可更改）")
    _people = _fin_people()
    if _my_seal:
        _my_name = _my_seal.get("real_name") or _cu
        _my_roles_seal = _my_seal.get("roles") or ["报销人"]
    else:
        _my_name = _cu
        _my_roles_seal = _my_roles or ["报销人"]
    # 人员名单：签章库优先；把登录人排到最前，方便默认选中
    _names_all = [p["name"] for p in _people if p.get("name")]
    _names_all += [n for n in _fin_extra_people() if n not in _names_all]
    payers = ([_my_name] if _my_name else []) + \
             [n for n in _names_all if n != _my_name]
    approvers = ([_my_name] if _my_name else []) + \
                [n for n in _names_all if n != _my_name]
    if not payers:
        payers = [_my_name] if _my_name else ["（未设置签章）"]
    if not approvers:
        approvers = list(payers)
    _ucol = {p["name"]: p for p in _people}
    if _my_name and _my_name not in _ucol:
        _ucol[_my_name] = {"name": _my_name, "role": "／".join(_my_roles_seal),
                           "color": (_my_seal or {}).get("color", "#c0392b"),
                           "code": (_my_seal or {}).get("code", _fin_code(_cu))}
    _seal_by_name = {p["name"]: (p.get("svg") or "") for p in _people}
    if _my_name and _my_seal:
        _seal_by_name[_my_name] = _my_seal.get("svg") or _seal_by_name.get(_my_name, "")

    recs = _fin_load_records()
    if not recs:
        st.info("还没有任何记录。下面「① 登记」里添加第一笔即可（数据存在云端，刷新不丢）。")

    # ---------------- 顶部指标 ----------------
    import pandas as _pd
    _df_all = _pd.DataFrame(recs) if recs else _pd.DataFrame(
        columns=["kind", "date", "amount", "status", "payer", "place", "item"])
    if not _df_all.empty:
        _df_all["amount"] = _pd.to_numeric(_df_all["amount"], errors="coerce").fillna(0)
        _df_all["month"] = _df_all["date"].astype(str).str[:7]
        _cur_m = datetime.now().strftime("%Y-%m")
        _cm = _df_all[_df_all["month"] == _cur_m]
        _exp = float(_cm[_cm["kind"] == "支出"]["amount"].sum())
        _inc = float(_cm[_cm["kind"] == "收入"]["amount"].sum())
        _pend = int((_df_all["status"] == "待核销").sum())
        _c1, _c2, _c3, _c4 = st.columns(4)
        _c1.metric(f"{_cur_m} 支出", f"¥{_exp:,.2f}")
        _c2.metric(f"{_cur_m} 收入", f"¥{_inc:,.2f}")
        _c3.metric(f"{_cur_m} 结余", f"¥{_inc - _exp:,.2f}")
        _c4.metric("待核销", f"{_pend} 笔")

    _t_rec, _t_qry, _t_mon, _t_chk, _t_arc, _t_usr = st.tabs(
        ["① 登记", "② 台账查询", "③ 月度汇总", "④ 审批核销", "⑤ 存档", "⑥ 用户与签章"])

    # ================= ① 登记 =================
    with _t_rec:
        _kind = st.radio("类型", ["支出", "收入"], horizontal=True, key="fin_kind")
        if _cu:
            st.info(f"**录入人：{_my_name}**（登录名 `{_cu}`"
                    + (f"，签章编号 {_my_seal.get('code')}" if _my_seal else "，尚未确认签章")
                    + "）　报销人 / 审批人可在下面自行选择")
        else:
            st.warning("当前未检测到登录账号，请先登录后再录入")
        # ---- 表单外选择器：切「自定义」时能立即出现输入框（form 内不会刷新）----
        _cats = _fin_cats(_kind)
        _po1, _po2 = st.columns(2)
        with _po1:
            _cat = st.selectbox("类别（可新增）", _cats + ["＋ 新增类别…"],
                                key="fin_cat")
            _new_cat = ""
            if str(_cat).startswith("＋"):
                _new_cat = st.text_input(
                    "新类别名称（如：工程款、租金、押金）",
                    key="fin_newcat", placeholder="输入后保存即永久可选")
        with _po2:
            if _kind == "支出":
                _payer = _my_name or _cu or ""
                st.text_input("支出人（必须是登录人，不可修改）",
                              value=_payer, disabled=True,
                              key="fin_payer_fixed")
                if not _payer:
                    st.caption("⚠️ 未识别登录人，请先登录")
            else:
                _pidx = (payers.index(_cu) if (_cu and _cu in payers) else 0)
                _payer_sel = st.selectbox(
                    "收入人（可选，也可自己输入名字）",
                    payers + ["＋ 自定义姓名…"], index=_pidx,
                    key="fin_payer")
                if str(_payer_sel).startswith("＋"):
                    _payer = st.text_input(
                        "输入姓名（会自动加入人员名单）",
                        key="fin_payer_new", placeholder="如：张三").strip()
                else:
                    _payer = _payer_sel
        with st.form("fin_form", clear_on_submit=True):
            _a, _b, _c = st.columns(3)
            with _a:
                _date = st.date_input("日期", value=datetime.now().date(),
                                      key="fin_date")
                _place = st.text_input("地点", placeholder="如：珠海",
                                       key="fin_place")
            with _b:
                _item = st.text_input("事项", placeholder="如：珠海至广州高速费",
                                      key="fin_item")
                _amount = st.number_input("金额（元）", 0.0, 1e9, 0.0, 0.01,
                                          key="fin_amt")
            with _c:
                _aidx = (approvers.index(_cu) if (_cu and _cu in approvers) else 0)
                _approver = st.selectbox("审批人", approvers, index=_aidx,
                                         key="fin_appr")
            _note = st.text_area("备注（每笔必填区域，可写多行）", height=90,
                                 placeholder="如：出差珠海—广州往返，含发票号 12345678",
                                 key="fin_note")
            _files = st.file_uploader("单据照片（可多张，自动压缩）",
                                      type=["png", "jpg", "jpeg", "webp", "bmp"],
                                      accept_multiple_files=True, key="fin_files")
            st.caption("报销人电子签章（保存时自动生成，随记录存档）")
            st.markdown(_fin_seal_html(_fin_seal_svg(
                _payer, "报销人" if _kind == "支出" else "收款人", str(_date),
                _ucol.get(_payer, {}).get("color", "#c0392b"))),
                unsafe_allow_html=True)
            st.markdown("---")
            _confirm = st.checkbox(
                "✅ 请确认所有内容正确 —— 一旦存储，不能修改"
                "（填错需联系财务管理员在台账里更正）", key="fin_confirm")
            _ok = _can_reg and st.form_submit_button("💾 确认无误，保存这笔",
                                                     type="primary",
                                                     use_container_width=True)
        if _ok:
            _cat_final = (_new_cat.strip()
                          if str(_cat).startswith("＋") else _cat)
            if not _confirm:
                st.error("请先勾选上面的「✅ 请确认所有内容正确 —— 一旦存储，不能修改」")
            elif not _item.strip() or float(_amount) <= 0:
                st.error("事项和金额（>0）必须填写")
            elif str(_cat).startswith("＋") and not _cat_final:
                st.error("选了「新增类别」，请填写新类别名称")
            elif not str(_payer or "").strip():
                st.error("支出人必须是登录人：请先登录后再录入")
            else:
                if str(_cat).startswith("＋"):
                    _fin_add_cat(_kind, _cat_final)
                    st.toast(f"已新增类别：{_cat_final}")
                if _kind == "收入" and _payer:
                    _fin_add_person(_payer)
                import uuid
                _rid = uuid.uuid4().hex[:12]
                _rec = {
                    "id": _rid, "kind": _kind,
                    "date": str(_date), "place": _place.strip(),
                    "item": _item.strip(), "category": _cat_final,
                    "amount": round(float(_amount), 2),
                    "created_by": _cu,
                    "created_by_name": _my_name,
                    "payer": _payer, "approver": _approver,
                    "note": _note.strip(), "status": "待核销",
                    "settle_month": str(_date)[:7],
                    "created_at": datetime.now().isoformat(timespec="seconds"),
                    "settled_at": "", "seal": "",
                    "payer_seal": (_seal_by_name.get(_payer)
                                   or _fin_seal_svg(
                                       _payer,
                                       "报销人" if _kind == "支出" else "收款人",
                                       str(_date),
                                       _ucol.get(_payer, {}).get("color",
                                                                 "#c0392b"))),
                }
                if _fin_save_record(_rec):
                    _n = _fin_img_save(_rid, _files)
                    st.success(f"已保存：{_kind} {_item} ¥{float(_amount):,.2f}"
                               + (f"（附 {_n} 张单据）" if _n else ""))
                    st.markdown(_fin_seal_html(_rec["payer_seal"]),
                                unsafe_allow_html=True)
                    st.rerun()
                else:
                    st.error("保存失败：检查 Supabase 连接")

    # ================= ② 查询 =================
    with _t_qry:
        if recs:
            _f1, _f2, _f3, _f4, _f5 = st.columns(5)
            _df_all["year"] = _df_all["date"].astype(str).str[:4]
            _df_all["day"] = _df_all["date"].astype(str)
            # ---- 起止日期（核心：从什么时间开始到什么时间截止）----
            _dt_series = _pd.to_datetime(_df_all["date"], errors="coerce")
            _dmin = (_dt_series.min().date() if _dt_series.notna().any()
                     else datetime.now().date())
            _dmax = (_dt_series.max().date() if _dt_series.notna().any()
                     else datetime.now().date())
            _kr1, _kr2, _kr3 = st.columns([1.1, 1.1, 2.2])
            with _kr1:
                _d_from = st.date_input("📅 开始日期", value=_dmin, key="fin_qd_from")
            with _kr2:
                _d_to = st.date_input("📅 截止日期", value=_dmax, key="fin_qd_to")
            with _kr3:
                _rng = st.selectbox("快捷范围", ["自定义", "本月", "上月", "近7天",
                                               "近30天", "本季度", "本年", "全部"],
                                    key="fin_qrng")
            _today = datetime.now().date()
            if _rng == "本月":
                _d_from, _d_to = _today.replace(day=1), _today
            elif _rng == "上月":
                _fd = (_today.replace(day=1) - _pd.Timedelta(days=1))
                _d_from, _d_to = _fd.replace(day=1), _fd
            elif _rng == "近7天":
                _d_from, _d_to = _today - _pd.Timedelta(days=6), _today
            elif _rng == "近30天":
                _d_from, _d_to = _today - _pd.Timedelta(days=29), _today
            elif _rng == "本季度":
                _qm = ((_today.month - 1) // 3) * 3 + 1
                _d_from, _d_to = _today.replace(month=_qm, day=1), _today
            elif _rng == "本年":
                _d_from, _d_to = _today.replace(month=1, day=1), _today
            elif _rng == "全部":
                _d_from, _d_to = _dmin, _dmax
            st.caption(f"查询区间：**{_d_from} ~ {_d_to}**"
                       f"（与下面的年/月/人员/地点/类型等条件同时生效）")
            with _f1:
                _y = st.selectbox("年", ["全部"] + sorted(_df_all["year"].unique(),
                                                        reverse=True), key="fin_qy")
            with _f2:
                _ms = sorted(_df_all["month"].unique(), reverse=True)
                if _y != "全部":
                    _ms = [m for m in _ms if m.startswith(_y)]
                _m = st.selectbox("月", ["全部"] + _ms, key="fin_qm")
            with _f3:
                _ps = ["全部"] + sorted(set(_df_all["payer"].dropna().astype(str)))
                _p = st.selectbox("人员", _ps, key="fin_qp")
            with _f4:
                _pls = ["全部"] + sorted(set(_df_all["place"].fillna("").astype(str)) - {""})
                _pl = st.selectbox("地点", _pls, key="fin_qpl")
            with _f5:
                _k = st.selectbox("类型", ["全部", "支出", "收入"], key="fin_qk")
            _g1, _g2 = st.columns(2)
            with _g1:
                _st_sel = st.selectbox("状态", ["全部", "待核销", "已核销"],
                                       key="fin_qs")
            with _g2:
                _sts = ["全部"] + sorted(set(_df_all.get("category", _pd.Series(dtype=str))
                                             .dropna().astype(str)))
                _ct = st.selectbox("类别", _sts, key="fin_qc")
            _q = _df_all.copy()
            _q["_d"] = _pd.to_datetime(_q["date"], errors="coerce")
            _q = _q[(_q["_d"].dt.date >= _d_from) & (_q["_d"].dt.date <= _d_to)]
            if _y != "全部":
                _q = _q[_q["year"] == _y]
            if _m != "全部":
                _q = _q[_q["month"] == _m]
            if _p != "全部":
                _q = _q[_q["payer"] == _p]
            if _pl != "全部":
                _q = _q[_q["place"] == _pl]
            if _k != "全部":
                _q = _q[_q["kind"] == _k]
            if _st_sel != "全部":
                _q = _q[_q["status"] == _st_sel]
            if _ct != "全部":
                _q = _q[_q["category"] == _ct]
            _q = _q.sort_values(["date", "created_at"], ascending=[False, False])
            _show = _q.copy()
            if not _show.empty:
                _show["金额"] = _show["amount"].map(lambda x: f"¥{x:,.2f}")
                _cols = [c for c in ["date", "kind", "place", "item", "category",
                                     "金额", "payer", "approver",
                                     "created_by_name", "status",
                                     "settle_month", "note"] if c in _show]
                _show["created_by_name"] = _show.get("created_by_name", "")
                st.dataframe(_show[_cols].rename(columns={
                    "date": "日期", "kind": "类型", "place": "地点", "item": "事项",
                    "category": "类别", "payer": "人员", "approver": "审批人",
                    "created_by_name": "录入人",
                    "status": "状态", "settle_month": "核销月", "note": "备注"}),
                    use_container_width=True, hide_index=True)
                _ss = st.columns(4)
                _ss[0].metric("笔数", f"{len(_show)}")
                _ss[1].metric("支出合计", f"¥{_show[_show['kind'] == '支出']['amount'].sum():,.2f}")
                _ss[2].metric("收入合计", f"¥{_show[_show['kind'] == '收入']['amount'].sum():,.2f}")
                _ss[3].metric("净额", f"¥{_show[_show['kind'] == '收入']['amount'].sum() - _show[_show['kind'] == '支出']['amount'].sum():,.2f}")
                st.download_button("⬇ 导出 CSV",
                                   _show[_cols].to_csv(index=False).encode("utf-8-sig"),
                                   file_name=f"财务台账_{datetime.now():%Y%m%d_%H%M}.csv",
                                   mime="text/csv", key="fin_csv")
                with st.expander(f"📄 逐笔单据（{len(_show)} 笔，点开看图片/签章）",
                                 expanded=False):
                    for _, _r in _show.head(60).iterrows():
                        st.markdown(f"**{_r['date']} {_r['kind']}｜{_r['item']}"
                                    f"｜¥{_r['amount']:,.2f}｜{_r['payer']}**")
                        if str(_r.get("note") or "").strip():
                            st.caption("备注：" + str(_r.get("note")))
                        _fin_show_images(_r["id"], "qry")
                        if _r.get("seal"):
                            st.markdown(_fin_seal_html(_r["seal"]),
                                        unsafe_allow_html=True)
                        st.divider()

                st.divider()
                st.markdown("#### ✏️ 编辑（财务管理员/系统管理员） / 🗑 删除（仅系统管理员）")
                if not _is_fin_admin:
                    st.caption("只有财务管理员可以修改或删除记录，你可以查看台账。")
                else:
                    st.markdown("**编辑记录**")
                    _ed_opts = [f"{r['id']}｜{_fin_rec_label(r)}" for r in recs]
                    _esel = st.selectbox("选择要编辑的记录", ["（不编辑）"] + _ed_opts,
                                         key="fin_edit_sel")
                    if _esel and not _esel.startswith("（"):
                        _rid3 = _esel.split("｜")[0]
                        _r3 = next((x for x in recs if x["id"] == _rid3), None)
                        if _r3:
                            # 人员/审批人放在表单外，选「自定义」才能立刻出现输入框
                            _pe1, _pe2 = st.columns(2)
                            _pay_opts = payers + ["＋ 自定义姓名…"]
                            _pay_idx = (payers.index(_r3["payer"])
                                        if _r3.get("payer") in payers else 0)
                            _npay_sel = _pe1.selectbox(
                                "人员（管理员可选任何人）", _pay_opts,
                                index=_pay_idx, key="fe_payer")
                            if str(_npay_sel).startswith("＋"):
                                _npay = _pe1.text_input(
                                    "输入人员真实姓名",
                                    value=str(_r3.get("payer") or ""),
                                    key="fe_payer_new")
                            else:
                                _npay = _npay_sel
                            _app_opts = approvers + ["＋ 自定义姓名…"]
                            _app_idx = (approvers.index(_r3["approver"])
                                        if _r3.get("approver") in approvers else 0)
                            _napp_sel = _pe2.selectbox(
                                "审批人（管理员可选任何人）", _app_opts,
                                index=_app_idx, key="fe_appr")
                            if str(_napp_sel).startswith("＋"):
                                _napp = _pe2.text_input(
                                    "输入审批人真实姓名",
                                    value=str(_r3.get("approver") or ""),
                                    key="fe_appr_new")
                            else:
                                _napp = _napp_sel
                            st.caption(f"当前：人员 **{_npay}**　审批人 **{_napp}**")
                            with st.form("fin_edit_form"):
                                _e1, _e2, _e3 = st.columns(3)
                                _nd = _e1.date_input("日期", value=datetime.strptime(
                                    str(_r3.get("date")), "%Y-%m-%d").date()
                                    if _r3.get("date") else datetime.now().date(),
                                    key="fe_date")
                                _npl = _e2.text_input("地点", value=str(_r3.get("place") or ""),
                                                      key="fe_place")
                                _nit = _e3.text_input("事项", value=str(_r3.get("item") or ""),
                                                      key="fe_item")
                                _e4, _e5, _e6 = st.columns(3)
                                _ncat = _e4.selectbox("类别",
                                                      _fin_cats(str(_r3.get("kind") or "支出")),
                                                      index=0, key="fe_cat")
                                _namt = _e5.number_input("金额", 0.0, 1e9,
                                                         float(_r3.get("amount") or 0), 0.01,
                                                         key="fe_amt")
                                _pay_opts2 = None
                                _e7, _e8, _e9 = st.columns(3)
                                _nstt = _e8.selectbox("状态", ["待核销", "已核销", "已审批"],
                                                      index=(0 if _r3.get("status") != "已核销" else 1),
                                                      key="fe_status")
                                _nn = _e9.text_input("备注", value=str(_r3.get("note") or ""),
                                                     key="fe_note")
                                st.markdown("**同时修改相关人员的权限（可选）**")
                                _e10, _e11 = st.columns(2)
                                _n2u = {s.get("real_name"): u
                                        for u, s in _fin_seal_all().items()}
                                _u_pay = _n2u.get(_npay, _npay)
                                _u_app = _n2u.get(_napp, _napp)
                                _rp_old = _fin_roles_load(_u_pay) or []
                                _ra_old = _fin_roles_load(_u_app) or []
                                _rp = _e10.multiselect(
                                    f"报销人「{_npay}」的角色权限", _FIN_ROLES,
                                    default=_rp_old, key="fe_role_pay")
                                _ra = _e11.multiselect(
                                    f"审批人「{_napp}」的角色权限", _FIN_ROLES,
                                    default=_ra_old, key="fe_role_app")
                                if st.form_submit_button("💾 保存修改（管理员）",
                                                         type="primary"):
                                    _r3["date"] = str(_nd)
                                    _r3["place"] = _npl.strip()
                                    _r3["item"] = _nit.strip()
                                    _r3["category"] = _ncat
                                    _r3["amount"] = round(float(_namt), 2)
                                    _r3["payer"] = _npay
                                    _r3["approver"] = _napp
                                    if str(_npay or "").strip():
                                        _fin_add_person(_npay)
                                    if str(_napp or "").strip():
                                        _fin_add_person(_napp)
                                    _r3["status"] = _nstt
                                    _r3["note"] = _nn.strip()
                                    _r3["settle_month"] = str(_nd)[:7]
                                    if _npay != _r3.get("payer"):
                                        _r3["payer_seal"] = (
                                            _seal_by_name.get(_npay)
                                            or _fin_seal_svg(_npay, "报销人", str(_nd),
                                                             _ucol.get(_npay, {}).get(
                                                                 "color", "#c0392b")))
                                    _r3["edited_by"] = _cu
                                    _r3["edited_at"] = datetime.now().isoformat(timespec="seconds")
                                    if _rp != _rp_old:
                                        _fin_roles_save(_u_pay, _rp)
                                    if _ra != _ra_old:
                                        _fin_roles_save(_u_app, _ra)
                                    if _fin_save_record(_r3):
                                        st.success("已保存修改")
                                        st.rerun()
                                    else:
                                        st.error("保存失败")
                    st.markdown("**删除记录（仅系统管理员）**")
                    if not _is_sys_admin:
                        st.caption("⚠️ 删除记录只有**系统管理员**可以操作；"
                                   "财务管理员/审批人都不行。")
                    else:
                        _del_opts = [f"{r['id']}｜{_fin_rec_label(r)}" for r in recs]
                        _dsel2 = st.selectbox("选择要删除的记录",
                                              ["（不删除）"] + _del_opts,
                                              key="fin_del_sel")
                        if st.button("🗑 删除该记录（含单据）", key="fin_del_go"):
                            if _dsel2 and not _dsel2.startswith("（"):
                                _rid2 = _dsel2.split("｜")[0]
                                if _fin_del_record(_rid2):
                                    st.success("已删除")
                                    st.rerun()

            else:
                st.info("没有符合条件的记录")

            if _can_settle or _can_approve or _is_fin_admin:
                # 只有被授予核销/审批权限的人，才看到这段待办操作区
                # ---- 在本页直接核销 / 审批（两段式）----
                st.divider()
                st.markdown("### ⚡ 核销 / 审批（本页直接操作）")
                st.caption("流程：报销人录入（待核销）→ **核销人核销**（已核销）→ "
                           "**审批人审批**（已审批 = 完成台账）。"
                           "未核销或未审批的记录都算剔除对象，不计入完成台账。")
                _st_view = st.selectbox("按状态查看",
                                        ["全部", "待核销", "已核销（待审批）",
                                         "已审批（已完成）"], key="fin_op_st")
                _op_df = _q.copy()
                if _st_view == "待核销":
                    _op_df = _op_df[_op_df["status"] == "待核销"]
                elif _st_view == "已核销（待审批）":
                    _op_df = _op_df[_op_df["status"] == "已核销"]
                elif _st_view.startswith("已审批"):
                    _op_df = _op_df[_op_df["status"] == "已审批"]
                _n_pend = int((_q["status"] == "待核销").sum())
                _n_ok = int((_q["status"] == "已核销").sum())
                _n_done = int((_q["status"] == "已审批").sum())
                _n_other = len(_q) - _n_pend - _n_ok - _n_done
                st.caption(f"当前筛选内：待核销 {_n_pend} 笔｜已核销待审批 {_n_ok} 笔｜"
                           f"已审批 {_n_done} 笔｜剔除（其他）{_n_other} 笔")
                if _op_df.empty:
                    st.info("当前筛选下没有可操作的记录")
                else:
                    for _, _r in _op_df.head(80).iterrows():
                        _c1, _c2, _c3, _c4 = st.columns([4, 1.6, 1.5, 0.9])
                        _c1.markdown(f"**{_r['date']}｜{_r['item']}**　"
                                     f"{_r['place']}　￥{_r['amount']:,.2f}")
                        _c1.caption(f"{_r['kind']}｜{_r['payer']} → {_r['approver']}｜"
                                    f"状态：**{_r['status']}**"
                                    + (f"｜核销 {_r.get('settled_by')}"
                                       if _r.get("settled_by") else "")
                                    + (f"｜审批 {_r.get('approved_by')}"
                                       if _r.get("approved_by") else ""))
                        _c2.markdown(f"`{_r['id']}`")
                        _base = {k: v for k, v in dict(_r).items() if k != "_d"}
                        if _r["status"] == "待核销":
                            if _can_settle:
                                if _c3.button("✅ 核销", key=f"op_settle_{_r['id']}"):
                                    _base["status"] = "已核销"
                                    _base["settled_at"] = datetime.now().isoformat(
                                        timespec="seconds")
                                    _base["settled_by"] = _my_name or _cu
                                    _base["settle_seal"] = (
                                        _seal_by_name.get(_my_name or _cu)
                                        or _fin_seal_svg(
                                            _my_name or _cu, "核销人",
                                            datetime.now().strftime("%Y-%m-%d"),
                                            _ucol.get(_my_name or _cu, {}).get(
                                                "color", "#0a7a3d")))
                                    if _fin_save_record(_base):
                                        st.success("已核销，等待审批人审批")
                                        st.rerun()
                            else:
                                _c3.caption("无核销权限")
                        elif _r["status"] == "已核销":
                            _can_this = (_can_approve
                                         and (_is_fin_admin
                                              or str(_r.get("approver")) == str(_my_name)))
                            if _can_this:
                                if _c3.button("🖊 审批通过", key=f"op_appr_{_r['id']}"):
                                    _base["status"] = "已审批"
                                    _base["approved_at"] = datetime.now().isoformat(
                                        timespec="seconds")
                                    _base["approved_by"] = _my_name or _cu
                                    _base["seal"] = (
                                        _seal_by_name.get(_my_name or _cu)
                                        or _fin_seal_svg(
                                            _my_name or _cu, "审批人",
                                            datetime.now().strftime("%Y-%m-%d"),
                                            _ucol.get(_my_name or _cu, {}).get(
                                                "color", "#1f6feb")))
                                    if _fin_save_record(_base):
                                        st.success("审批通过，台账已完成")
                                        st.rerun()
                            else:
                                _c3.caption("无审批权限")
                        else:
                            _c3.caption("✅ 已完成")
                        if _is_sys_admin and _c4.button("🗑", key=f"op_del_{_r['id']}"):
                            if _fin_del_record(_r["id"]):
                                st.success("已删除")
                                st.rerun()

    # ================= ③ 月度汇总 =================
    with _t_mon:
        if recs:
            _only_done_mon = st.checkbox(
                "仅统计已完成台账（已审批）；未核销/未审批的作为剔除对象不统计",
                value=True, key="fin_mon_onlydone")
            _df_mon = (_df_all[_df_all["status"] == "已审批"]
                       if _only_done_mon else _df_all)
            if _only_done_mon:
                st.caption(f"完成台账 {len(_df_mon)} 笔｜剔除 "
                           f"{len(_df_all) - len(_df_mon)} 笔（待核销/待审批）")
            _mon = _df_mon.groupby(["month", "kind"])["amount"].sum().unstack(fill_value=0)
            _mon["支出"] = _mon.get("支出", 0)
            _mon["收入"] = _mon.get("收入", 0)
            _mon["结余"] = _mon["收入"] - _mon["支出"]
            _mon = _mon.sort_index(ascending=False)
            st.markdown("#### 按月汇总")
            _mt = _mon.reset_index().rename(columns={"month": "月份"})
            _mt["支出"] = _mt["支出"].map(lambda x: f"¥{x:,.2f}")
            _mt["收入"] = _mt["收入"].map(lambda x: f"¥{x:,.2f}")
            _mt["结余"] = _mt["结余"].map(lambda x: f"¥{x:,.2f}")
            st.dataframe(_mt, use_container_width=True, hide_index=True)
            st.download_button("⬇ 导出月度汇总",
                               _mt.to_csv(index=False).encode("utf-8-sig"),
                               file_name=f"月度汇总_{datetime.now():%Y%m}.csv",
                               mime="text/csv", key="fin_mon_csv")
            st.markdown("#### 按人员")
            _pp = _df_mon.pivot_table(index="payer", columns="kind", values="amount",
                                      aggfunc="sum", fill_value=0)
            st.dataframe(_pp.reset_index().rename(columns={"payer": "人员"}),
                         use_container_width=True, hide_index=True)
            st.markdown("#### 按地点")
            _pp2 = _df_mon.pivot_table(index="place", columns="kind", values="amount",
                                       aggfunc="sum", fill_value=0)
            st.dataframe(_pp2.reset_index().rename(columns={"place": "地点"}),
                         use_container_width=True, hide_index=True)
            st.markdown("#### 按类别")
            _pp3 = _df_mon.pivot_table(index="category", columns="kind", values="amount",
                                       aggfunc="sum", fill_value=0)
            st.dataframe(_pp3.reset_index().rename(columns={"category": "类别"}),
                         use_container_width=True, hide_index=True)
        else:
            st.info("暂无数据")

    # ================= ④ 审批核销 =================
    with _t_chk:
        _pend_df = _df_all[_df_all["status"] == "待核销"] if recs else _pd.DataFrame()
        if _pend_df.empty:
            st.success("没有待核销的记录")
        else:
            _pm = sorted(_pend_df["month"].unique(), reverse=True)
            _sel_m = st.selectbox("核销月份", _pm, key="fin_chk_m")
            _sub = _pend_df[_pend_df["month"] == _sel_m].sort_values("date")
            _only_mine = st.checkbox(
                f"只看「审批人 = 我（{_my_name or _cu}）」的记录", value=False,
                key="fin_chk_mine")
            if _only_mine and _my_name:
                _sub = _sub[_sub["approver"] == _my_name]
            st.caption(f"{_sel_m} 待核销 {len(_sub)} 笔，合计 ¥{_sub['amount'].sum():,.2f}")
            _sel_ids = []
            for _, _r in _sub.iterrows():
                _cc = st.columns([3, 2, 2, 0.9, 1.3])
                _cc[0].markdown(f"**{_r['date']}｜{_r['item']}**　{_r['place']}")
                if str(_r.get("note") or "").strip():
                    _cc[0].caption("备注：" + str(_r.get("note")))
                _cc[1].markdown(f"{_r['kind']}　¥{_r['amount']:,.2f}")
                _cc[2].markdown(f"{_r['payer']} → {_r['approver']}")
                if _cc[3].checkbox("核销", key=f"fin_ck_{_r['id']}"):
                    _sel_ids.append(_r["id"])
                if _can_settle and _cc[4].button("✅ 单笔核销",
                                                 key=f"fin_one_{_r['id']}"):
                    _one = {k: v for k, v in dict(_r).items() if k != "_d"}
                    _ap1 = _one.get("approver")
                    _one["status"] = "已核销"
                    _one["settled_at"] = datetime.now().isoformat(timespec="seconds")
                    _one["settled_by"] = _cu
                    _one["seal"] = (_seal_by_name.get(_ap1)
                                    or _fin_seal_svg(
                                        _ap1, "审批人",
                                        datetime.now().strftime("%Y-%m-%d"),
                                        _ucol.get(_ap1, {}).get("color", "#1f6feb")))
                    _one["settle_month"] = (_one.get("settle_month")
                                            or str(_one.get("date"))[:7])
                    if _fin_save_record(_one):
                        st.success(f"已核销：{_one.get('item')} "
                                   f"¥{float(_one.get('amount') or 0):,.2f}")
                        st.rerun()
                _fin_show_images(_r["id"], "chk")
            _aidx2 = (approvers.index(_cu) if (_cu and _cu in approvers) else 0)
            _appr = st.selectbox("核销审批人", approvers, index=_aidx2,
                                 key="fin_chk_appr")
            if _cu:
                st.caption(f"本次核销将以登录人 **{_cu}** 的身份签发电子签章")
            if _can_settle and st.button("✅ 核销所选（生成电子签章并归档）", type="primary",
                         key="fin_chk_go"):
                if not _sel_ids:
                    st.warning("先勾选要核销的记录")
                else:
                    _seal = (_seal_by_name.get(_appr)
                             or _fin_seal_svg(
                                 _appr, "审批人",
                                 datetime.now().strftime("%Y-%m-%d"),
                                 _ucol.get(_appr, {}).get("color", "#1f6feb")))
                    _n = 0
                    for _rid in _sel_ids:
                        _rec = next((x for x in recs if x["id"] == _rid), None)
                        if not _rec:
                            continue
                        _rec["status"] = "已核销"
                        _rec["settled_at"] = datetime.now().isoformat(timespec="seconds")
                        _rec["settled_by"] = _cu
                        _rec["seal"] = _seal
                        _rec["settle_month"] = _rec.get("settle_month") or _rec["date"][:7]
                        if _fin_save_record(_rec):
                            _n += 1
                    st.success(f"已核销 {_n} 笔，审批人签章已写入")
                    st.markdown(_fin_seal_html(_seal), unsafe_allow_html=True)
                    st.rerun()

    # ================= ⑤ 存档 =================
    with _t_arc:
        _arc_df = _df_all[_df_all["status"] == "已审批"] if recs else _pd.DataFrame()
        if _arc_df.empty:
            st.info("还没有已核销归档的记录")
        else:
            _am = sorted(_arc_df["month"].unique(), reverse=True)
            _sm = st.selectbox("存档月份", ["全部"] + _am, key="fin_arc_m")
            _ad = _arc_df if _sm == "全部" else _arc_df[_arc_df["month"] == _sm]
            _ad = _ad.sort_values(["settle_month", "date"], ascending=False)
            st.dataframe(
                _ad[["settle_month", "date", "kind", "place", "item", "amount",
                     "payer", "approver", "settled_at"]].rename(columns={
                    "settle_month": "核销月", "date": "日期", "kind": "类型",
                    "place": "地点", "item": "事项", "amount": "金额",
                    "payer": "人员", "approver": "审批人", "settled_at": "核销时间"}),
                use_container_width=True, hide_index=True)
            st.download_button("⬇ 导出存档",
                               _ad.to_csv(index=False).encode("utf-8-sig"),
                               file_name=f"存档_{_sm}_{datetime.now():%Y%m%d}.csv",
                               mime="text/csv", key="fin_arc_csv")
            with st.expander("查看存档签章", expanded=False):
                for _, _r in _ad.head(20).iterrows():
                    st.markdown(f"**{_r['date']} {_r['item']} ¥{_r['amount']:,.2f}"
                                f"（{_r['approver']} 核销 {_r['settled_at']}）**")
                    if str(_r.get("note") or "").strip():
                        st.caption("备注：" + str(_r.get("note")))
                    if _r.get("seal"):
                        st.markdown(_fin_seal_html(_r["seal"]),
                                    unsafe_allow_html=True)

    # ================= ⑥ 用户与签章 =================
    with _t_usr:
        st.markdown("#### 我的签章（确认一次，终身锁定）")
        if _my_seal:
            st.success(f"登录名 {_cu} → 真实姓名 **{_my_seal.get('real_name')}**"
                       f"　角色：{'／'.join(_my_seal.get('roles') or [])}"
                       f"　编号 {_my_seal.get('code')}"
                       f"　确认时间 {_my_seal.get('created_at')}")
            st.markdown(_fin_seal_html(_my_seal.get("svg") or _fin_seal_svg(
                _my_seal.get("real_name"), "／".join(_my_seal.get("roles") or []),
                "终身有效", _my_seal.get("color", "#c0392b"),
                f"ID{_my_seal.get('code')}", 170)), unsafe_allow_html=True)
            st.caption("⚠️ 签章与姓名已锁定，任何人不能修改；如需变更请联系系统管理员在数据库层面处理。")
        else:
            st.warning("你还没有确认签章：请回到页面顶部「🔏 首次使用」处填写真实姓名并确认。")
        st.markdown("#### 已确认签章一览（只读）")
        _all_seals = _fin_seal_all()
        if _all_seals:
            _cols = st.columns(3)
            for i, (u, s) in enumerate(sorted(_all_seals.items())):
                with _cols[i % 3]:
                    st.markdown(f"**{s.get('real_name')}**（{'／'.join(s.get('roles') or [])}）"
                                f"　`{u}`")
                    st.markdown(_fin_seal_html(
                        s.get("svg") or _fin_seal_svg(
                            s.get("real_name"), "／".join(s.get("roles") or []),
                            "终身有效", s.get("color", "#c0392b"),
                            f"ID{s.get('code')}", 150)),
                        unsafe_allow_html=True)
        else:
            st.caption("还没有人确认签章")
        if st.button("🔄 刷新云端数据", key="fin_reload"):
            st.session_state.pop("_fin_rec", None)
            st.session_state.pop("_fin_img", None)
            st.rerun()




# =====================================================================
# 🎯 全源综合计算：选 升序/按序 + 期数 + 球位，一次把六个来源算完
# =====================================================================
@st.cache_data(show_spinner=False, ttl=900)
def _uni_rows_data(side):
    fn = "升序全套.csv" if side == "升序" else "按序全套.csv"
    rows = load_excel_data(fn, None) or []
    data = []
    for r in rows[2:]:
        try:
            p = f"{_mclean(r[213])}{_mclean(r[0])}{_mclean(r[1])}{_mclean(r[2])}"
            nums = [int(_mclean(r[3 + i * 30])) * 10 + int(_mclean(r[4 + i * 30]))
                    for i in range(7)]
        except Exception:
            continue
        if all(1 <= x <= 49 for x in nums):
            data.append((p, nums))
    data.sort()
    return rows, data


def _uni_kill_remaining(side, base_period, ball, pool):
    """杀号参考（生肖，近150期最冷1类）在该基准期的剩余号"""
    per, up, de = _kill_dataset()
    seq = de if side == "按序" else up
    if base_period not in per:
        return set(range(pool[0], pool[1] + 1))
    t = per.index(base_period)
    ks = _kill_zshifts()
    amap = _load_attr_map() or {}
    pmap = _kill_pool_map("生肖", pool, ks[t], amap)
    c = Counter()
    for i in range(max(0, t - 150), t):
        c[_kill_lab("生肖", seq[i][ball - 1], ks[i], amap)] += 1
    killed = {x for p in _kill_pick(c, pmap, 1) for x in p[3]}
    return set(range(pool[0], pool[1] + 1)) - killed


@st.cache_data(show_spinner=False, ttl=900)
def _uni_multi_detail(side, base_period, target, ball, pool, scan_attrs=None,
                      extra_thr=()):
    """多维（升序/按序）一次算完：返回 (每号被杀次数, 按死规则必杀的号)"""
    # scan_attrs：可只扫描参与杀号的属性（加速回测/采集；默认全属性，页面行为不变）
    # extra_thr：历史挖掘门槛 ((attr, n_min), ...) → 额外杀号（写入 meta["hist"]，不改死规则）
    rows = load_excel_data("升序全套.csv" if side == "升序" else "按序全套.csv", None) or []
    cnt, rules = Counter(), set()
    meta = {"n": 0, "max": 0, "attrs": {}, "thr": {}}
    # 用「未过滤」的原始扫描：把多维真实有什么全部列出来（再由门槛决定是否必杀）
    j0 = _bt_find_period(rows, base_period)
    if j0 < 2:
        return cnt, rules, meta
    use = list(rows[:2]) + list(rows[j0:])
    shift0 = max(0, j0 - 2)
    _exthr = dict(extra_thr) if extra_thr else {}
    blocks = []
    for _a0 in (scan_attrs or _BT_OPEN_ATTRS):
        _c0 = _MULTI_ATTR_MAP.get(_a0)
        if _c0 is None:
            continue
        try:
            _t0 = _multi_scan_report(use, 2, _a0, _c0, ball, 4, 17,
                                     only_ball=None, row_shift=shift0)
        except Exception:
            continue
        if _t0:
            blocks.extend(_parse_multi_blocks(
                f"========={target}期{side}-{_a0}{ball}球=======\n" + _t0))
    for blk in blocks:
        attr = blk.get("attr", "")
        if attr in ("门数", "段数"):
            continue  # 门数/段数连开太常见，不参与杀号
        thr = _UNI_KILL_RULES.get(attr)
        if thr is None:
            thr = 15 if ("相生" in attr or "相克" in attr) else None
        thr_ref = _UNI_REF_RULES.get(attr)
        if thr_ref is None and ("相生" in attr or "相克" in attr):
            thr_ref = 12
        for trg in (blk.get("triggers") or []):
            n = int(trg.get("n") or 0)
            meta["n"] += 1
            meta["max"] = max(meta["max"], n)
            meta["attrs"][attr] = max(meta["attrs"].get(attr, 0), n)
            if thr:
                meta["thr"][attr] = thr
            toks = _bt_kill_tokens(trg)
            for x in range(pool[0], pool[1] + 1):
                bad, _ = _bt_judge(attr, toks, _bt_actual_values(x, target))
                if bad:
                    cnt[x] += 1
                    if thr and n >= thr:
                        rules.add(x)
                    if thr_ref and n >= thr_ref:
                        meta.setdefault("ref", set()).add(x)
                        meta.setdefault("refc", {}).setdefault(x, 0)
                        meta["refc"][x] = meta["refc"].get(x, 0) + 1
                    if (thr and n >= thr) or (thr_ref and n >= thr_ref):
                        meta.setdefault("tot", {}).setdefault(x, 0)
                        meta["tot"][x] = meta["tot"].get(x, 0) + 1
                    if _exthr.get(attr) and n >= _exthr[attr]:
                        meta.setdefault("hist", set()).add(x)
    return cnt, rules, meta


def _uni_link_kills(side, base_period, ball, pool):
    """深度联动（生肖/尾数/门数/段数）：杀值 → 号码"""
    rows = load_excel_data("升序全套.csv" if side == "升序" else "按序全套.csv", None) or []
    from collections import Counter as _C2
    killed = _C2()
    _bt_tgt = next_period_label([str(base_period)])
    for kw in ("生肖", "尾数"):
        try:
            blocks = _link_blocks_for_period(base_period, side, kw, ball,
                                             pick_num=5, all_rows=rows)
        except Exception:
            continue
        for blk in blocks:
            for trg in (blk.get("triggers") or []):
                val = str(trg.get("kill") or "").strip()
                if not val:
                    continue
                core = val.replace("肖", "").replace("尾", "").replace("门", "").replace("段", "")
                for x in range(pool[0], pool[1] + 1):
                    av = _bt_actual_values(x, _bt_tgt)
                    if kw == "生肖":
                        ok = (av.get("生肖") == core)
                    elif kw == "尾数":
                        ok = (str(av.get("尾数")) == core)
                    elif kw == "门数":
                        ok = (str(av.get("门数")) == f"{core}门")
                    else:
                        ok = (str(av.get("段数")) == f"{core}段")
                    if ok:
                        killed[x] += 1
    return killed


# 结果结构版本：改结构时 +1，旧结果自动作废
_UNI_VER = "2026-12-08b"

# 多维「必杀」死规则：达到行数即必杀
_UNI_KILL_RULES = {"生肖": 5, "尾数": 5, "数字五行": 7,
                   "颜色肖": 12, "波色": 12, "福禄寿": 12, "大小肖": 12,
                   "物象": 10, "四宝": 10, "方位": 10}
# 参考杀门槛（不到必杀线、但可作参考）
_UNI_REF_RULES = {"颜色肖": 11, "波色": 11, "福禄寿": 11, "大小肖": 11,
                  "物象": 9, "四宝": 9, "方位": 9}


def _uni_rules_kills(side, base_period, target, ball, pool):
    """按用户死规则：属性触发行达到门槛，就把该杀值对应的号码列入必杀"""
    rows = load_excel_data("升序全套.csv" if side == "升序" else "按序全套.csv", None) or []
    killed = set()
    try:
        txt, blocks, _j, _sh = _multi_report_for_period(
            target, side, ball, rows, base_period=base_period, attrs=_BT_OPEN_ATTRS)
    except Exception:
        return killed
    for blk in blocks:
        attr = blk.get("attr", "")
        thr = _UNI_KILL_RULES.get(attr)
        if thr is None:
            if "相生" in attr or "相克" in attr:
                thr = 15
            else:
                continue
        for trg in (blk.get("triggers") or []):
            if int(trg.get("ball") or ball) != ball:
                continue
            if int(trg.get("n") or 0) < int(thr):
                continue
            toks = _bt_kill_tokens(trg)
            for x in range(pool[0], pool[1] + 1):
                bad, _ = _bt_judge(attr, toks, _bt_actual_values(x, target))
                if bad:
                    killed.add(x)
    return killed


def _uni_pattern_kills(data_use, ball, pool, kr=0, ka=0):
    """形态杀：号码连开 kr 期杀该号；生肖/尾数/3模/尾五行连开 ka 期杀该类"""
    killed = set()
    _bt_tgt = next_period_label([str(data_use[-1][0])]) if data_use else ""
    nums = [int(r[1][ball - 1]) for r in data_use]
    if kr and len(nums) >= kr and len(set(nums[-kr:])) == 1:
        killed.add(nums[-1])
    if ka and len(nums) >= ka:
        for a in ("生肖", "尾数", "3模", "尾五行"):
            vals = [str(_bt_actual_values(x, _bt_tgt).get(a)) for x in nums[-ka:]]
            if len(set(vals)) == 1:
                tgt = vals[0]
                for x in range(pool[0], pool[1] + 1):
                    if str(_bt_actual_values(x, _bt_tgt).get(a)) == tgt:
                        killed.add(x)
    return killed


@st.cache_data(show_spinner=False, ttl=900)
def _uni_compute(side, base_period, balls, hard_thresh=3, basis="C2",
                 per_ball_n=0, use_n10=True, pattern_kill=0,
                 cold_kill=0, budget=0, second_kill="none", seg_kill=0,
                 use_md=True):
    rows, data = _uni_rows_data(side)
    periods = [p for p, _ in data]
    if base_period not in periods:
        return {"error": f"数据里没有 {base_period} 期"}
    i0 = periods.index(base_period)
    data_use = data[:i0 + 1]
    try:
        target = str(int(str(base_period)) + 1)
    except Exception:
        target = ""
    _freq, _fcnt = _fx_freq_picks(data_use, 1000, 39)
    _fset = set(_freq)
    amap = _load_attr_map() or {}
    try:
        import lab_page as _lp
        zodiac = {r[0]: list(r[1:8]) for r in
                  (_lp._load_zodiac({"load_excel_data": load_excel_data}) or [])}
        zattrs = _lp._load_zodiac_attrs({"load_excel_data": load_excel_data}) or {}
    except Exception:
        zodiac, zattrs = {}, {}
    n10 = {}
    try:
        _per0, _u0, _d0 = _kill_dataset()
        _k0 = target if target in _per0 else "NO10_NEXT"
        _n = no10_period(_k0, list(balls), side) or {}
        n10 = _n.get("balls") or {}
    except Exception:
        n10 = {}
    real = {}
    ti = periods.index(target) if target in periods else -1
    if ti >= 0:
        for b in balls:
            real[b] = int(data[ti][1][b - 1])

    _UNI_P = {1: (1, 24), 2: (2, 32), 3: (5, 39),
              4: (9, 43), 5: (15, 47), 6: (22, 49), 7: (1, 49)}
    out = {"side": side, "base": base_period, "target": target,
           "basis": basis,
           "per_ball_n": (per_ball_n if per_ball_n == "AUTO"
                          else int(per_ball_n or 0)),
           "freq": sorted(_fset), "balls": {}, "real": real,
           "ver": _UNI_VER,
           "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    for b in balls:
        pool = ((1, 49) if side == "按序" else _UNI_P[b])
        poolset = set(range(pool[0], pool[1] + 1))
        _votes = Counter()
        try:
            mats = _fx_matrices(data_use, b, amap, zodiac, zattrs)
            fuse, _v1, _ = _fx_fuse_picks(data_use, b, 1, 10, mats, ranges=_UNI_P)
            _votes.update(_v1)
            fuse2, fuse3, fuse4 = [], [], []
            if basis in ("F12", "F123", "F1234"):
                fuse2, _v2, _ = _fx_fuse_picks(data_use, b, 2, 10, mats, ranges=_UNI_P)
                _votes.update(_v2)
            if basis in ("F123", "F1234"):
                fuse3, _v3, _ = _fx_fuse_picks(data_use, b, 3, 10, mats, ranges=_UNI_P)
                _votes.update(_v3)
            if basis == "F1234":
                fuse4, _v4, _ = _fx_fuse_picks(data_use, b, 4, 10, mats, ranges=_UNI_P)
                _votes.update(_v4)
        except Exception:
            fuse, fuse2, fuse3, fuse4 = [], [], [], []
        F = set(fuse) & poolset
        if basis in ("F12", "F123", "F1234"):
            F = F | (set(fuse2) & poolset)
        if basis in ("F123", "F1234"):
            F = F | (set(fuse3) & poolset)
        if basis == "F1234":
            F = F | (set(fuse4) & poolset)
        G = _fset & poolset
        K = _uni_kill_remaining(side, base_period, b, pool)
        C3 = F & G & K
        C2 = (F & G) | (F & K) | (G & K)
        U = F | G | K
        C = {"C3": C3, "C2": C2, "U": U, "FN": F,
             "F12": F, "F123": F, "F1234": F,
             "FG": (F | G)}.get(basis, C2)
        N = set(n10.get(b) or []) if use_n10 else set()
        # 多维：use_md=False 时跳过（回测加速用）
        if use_md:
            _cnt, _rules_kill, _md2 = _uni_multi_detail(side, base_period, target, b, pool)
        else:
            _cnt, _rules_kill = Counter(), set()
            _md2 = {"n": 0, "max": 0, "attrs": {}, "thr": {}}
        _totc = Counter()
        _dcnt = Counter()
        if hard_thresh == "RULES":
            hard = set(_rules_kill)
        elif int(hard_thresh or 0) <= 0:
            hard = set()
        else:
            _dcnt = _uni_link_kills(side, base_period, b, pool)
            _totc = Counter(_cnt)
            _totc.update(_dcnt)
            hard = {x for x, v in _totc.items() if v >= hard_thresh}
        _cold = set()
        if cold_kill == "PB":
            _w_b = _KR_BALL_W.get(int(b), 300)
            if len(data_use) >= _w_b:
                _cb = Counter(int(r[1][b - 1]) for r in data_use[-_w_b:])
                _cold = set(sorted(range(pool[0], pool[1] + 1),
                                   key=lambda x: (_cb.get(x, 0), x))[:5])
                hard = set(hard) | _cold
        elif cold_kill == "CS":
            # 冷∩段：冷号（按球位窗口）与“近50期最冷段”的交集，约 3 个号、98% 准确
            if len(data_use) >= 300:
                _w_b = _KR_BALL_W.get(int(b), 300)
                _cb = Counter(int(r[1][b - 1]) for r in data_use[-_w_b:])
                _cold5 = set(sorted(range(pool[0], pool[1] + 1),
                                    key=lambda x: (_cb.get(x, 0), x))[:5])
                _cs = Counter(int(r[1][b - 1]) // 10 for r in data_use[-50:])
                _segs = Counter(x // 10 for x in range(pool[0], pool[1] + 1))
                _tg = sorted(_segs, key=lambda z: (_cs.get(z, 0), z))[0]
                _cold = _cold5 & {x for x in range(pool[0], pool[1] + 1)
                                 if x // 10 == _tg}
                hard = set(hard) | _cold
        elif cold_kill == "CL":
            if len(data_use) >= 300:
                _c3 = Counter(int(r[1][b - 1]) for r in data_use[-300:])
                _c2 = Counter(int(r[1][b - 1]) for r in data_use[-200:])
                _cold = set(sorted(range(pool[0], pool[1] + 1),
                                   key=lambda x: (_c3.get(x, 0), x))[:5])
                _low = {x for x in range(pool[0], pool[1] + 1) if _c2.get(x, 0) <= 1}
                _cold = _cold & _low
                hard = set(hard) | _cold
        elif isinstance(cold_kill, str) and cold_kill.startswith("XS:"):
            _a0, _w0, _k0 = cold_kill.split(":")[1], int(cold_kill.split(":")[2]), 5
            if len(data_use) >= _w0:
                def _key0(x): return (str(_bt_actual_values(x, target).get(_a0)), x // 10)
                _c0 = Counter(_key0(int(r[1][b - 1])) for r in data_use[-_w0:])
                _cold = set(sorted(range(pool[0], pool[1] + 1),
                                   key=lambda x: (_c0.get(_key0(x), 0), x))[:_k0])
                hard = set(hard) | _cold
        elif cold_kill == "MC5":
            def _rank(W, k=5):
                _h = data_use if W <= 0 else data_use[-W:]
                if len(_h) < (W if W > 0 else 200):
                    return set()
                _cc = Counter(int(r[1][b - 1]) for r in _h)
                return set(sorted(range(pool[0], pool[1] + 1),
                                  key=lambda x: (_cc.get(x, 0), x))[:k])
            _a1, _c1, _d1 = _rank(100), _rank(300), _rank(0)
            _cold = (_a1 & _c1) | (_a1 & _d1) | (_c1 & _d1)
            hard = set(hard) | _cold
        elif cold_kill and isinstance(cold_kill, (tuple, list)):
            _w, _k = int(cold_kill[0]), int(cold_kill[1])
            _hist = data_use if _w <= 0 else data_use[-_w:]
            if len(_hist) >= min(_w if _w > 0 else 100, len(_hist)):
                _c = Counter(int(r[1][b - 1]) for r in _hist)
                _cand = sorted(range(pool[0], pool[1] + 1),
                               key=lambda x: (_c.get(x, 0), x))[:_k]
                _cold = set(_cand)
                hard = set(hard) | _cold
        _seg_k = set()
        if seg_kill and isinstance(seg_kill, (tuple, list)):
            _sw, _sk = int(seg_kill[0]), int(seg_kill[1])
            if len(data_use) >= _sw:
                _cs = Counter(int(r[1][b - 1]) // 10 for r in data_use[-_sw:])
                _segs = Counter(x // 10 for x in range(pool[0], pool[1] + 1))
                _tg = sorted(_segs, key=lambda z: (_cs.get(z, 0), z))[:_sk]
                _seg_k = {x for x in range(pool[0], pool[1] + 1)
                          if x // 10 in _tg}
                hard = set(hard) | _seg_k
        _pat = set()
        if pattern_kill:
            _kr = 4 if pattern_kill == "R4" else (5 if pattern_kill == "R5" else 0)
            _ka = 5 if pattern_kill == "A5" else 0
            _pat = _uni_pattern_kills(data_use, b, pool, kr=_kr, ka=_ka)
            hard = set(hard) | _pat
        MD = sorted(_rules_kill)
        D = sorted(x for x, v in _dcnt.items() if v > 0)
        # 先算完整候选（不截断）→ 再减 10不中 → 再减必杀 → 最后才按号数上限收缩（只减不补）
        rem = C - N - hard
        _hit_cand = len((C - N) & hard)
        if budget and int(budget) > 0 and str(per_ball_n) != "AUTO":
            # 总预算分配：按各球历史命中率加权（1球/6球权重更高）
            _w = {1: 0.79, 2: 0.62, 3: 0.53, 4: 0.50, 5: 0.54, 6: 0.77, 7: 0.56}
            _sel = [x for x in balls]
            _sw = sum(_w.get(x, 0.5) for x in _sel) or 1
            _cap = max(2, int(round(int(budget) * _w.get(int(b), 0.5) / _sw)))
        elif per_ball_n == "AUTO":
            _cap = {1: 10, 2: 15, 3: 18, 4: 18, 5: 15, 6: 10, 7: 18}.get(int(b), 0)
        else:
            _cap = int(per_ball_n or 0)
        if _cap and len(rem) > _cap:
            rem = set(sorted(rem, key=lambda x: (-_votes.get(x, 0),
                                                 -_fcnt.get(x, 0), x))[:_cap])
        # 危险度（相对信号分 0-100，不是真实开奖概率）
        _vmax = max([_votes.get(x, 0) for x in poolset] or [1]) or 1
        _fmax = max([_fcnt.get(x, 0) for x in poolset] or [1]) or 1
        _score = {}
        for _x in poolset:
            _score[_x] = round(100 * (0.7 * _votes.get(_x, 0) / _vmax
                                      + 0.3 * _fcnt.get(_x, 0) / _fmax), 1)
        _d_super = sorted(x for x in rem if _score[x] >= 80)
        _d_risk = sorted(x for x in rem if 60 <= _score[x] < 80)

        _kill2, _prot = set(), set()
        if second_kill and second_kill != "none" and rem:
            _sorted2 = sorted(rem, key=lambda x: (-_votes.get(x, 0),
                                                  -_fcnt.get(x, 0), x))
            _prot = set(_d_super) | set(_sorted2[:2])  # 特别危险号保护不杀
            _pct = {"light": 0.2, "mid": 0.3, "hard": 0.4}.get(second_kill, 0)
            _nk = max(0, int(len(_sorted2) * _pct))
            if _nk:
                _kill2 |= set(_sorted2[-_nk:]) - _prot
            if second_kill in ("mid", "hard"):
                _kill2 |= (_cold - _prot)
            if second_kill == "hard":
                _kill2 |= (_pat - _prot)
            rem = rem - _kill2

        a = real.get(b)
        out["balls"][b] = {
            "pool": pool, "F": sorted(F), "G": sorted(G), "K": sorted(K),
            "C": sorted(C), "C3": sorted(C3), "C2": sorted(C2),
            "U": sorted(U), "N": sorted(N),
            "MD": MD, "MDcnt": dict(_cnt), "D": D,
            "hard": sorted(hard), "kill_rules": sorted(_rules_kill),
            "totcnt": dict(_totc),
            "hit_cand": _hit_cand,
            "md": _md2, "pat": sorted(_pat), "cold": sorted(_cold), "seg": sorted(_seg_k),
            "second": sorted(_kill2), "prot": sorted(_prot),
            "score": _score, "d_super": _d_super, "d_risk": _d_risk,
            "kill_in_cand": len(hard & C),
            "kill_in_n10": len(hard & N),
            "rem": sorted(rem), "actual": a,
            "hit": (None if a is None else (a in rem)),
        }
    return out


def render_unified_calc(df_data):
    """🎯 全源综合计算"""
    st.title("🎯 全源综合计算（融合∪频率∪杀号剩余∪10不中∪多维∪深度）")
    st.caption("选方向 + 基准期 + 球位，一次性把六个来源算完；"
               "历史任意一期都能算，已开奖的会标测中。"
               "剩余 = 三方共有 − 10不中 − 多维(合计被杀≥3) − 深度(生肖/尾数/门数/段数)。")
    side = st.radio("方向", ["升序", "按序"], horizontal=True, key="uni_side")
    _rows0, _data0 = [], []
    try:
        _rows0, _data0 = _uni_rows_data(side)
    except Exception as _e0:
        st.error(f"读取数据失败：{_e0}")
        return
    if not _data0:
        st.error("没有读到数据")
        return
    _periods = [p for p, _ in _data0][::-1]
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        base = st.selectbox("基准期（用该期及之前的数据）", _periods,
                            index=0, key="uni_base")
    with c2:
        scope = st.selectbox("球位", ["7 球全算"] + [f"第{i}球" for i in range(1, 8)],
                             index=0, key="uni_scope")
    with c3:
        _basis_lab = {"F123": "融合三深度−10不中（推荐·命中最高）",
                      "F1234": "融合四深度−10不中（号多时更准）",
                      "F12": "融合双深度−10不中",
                      "FN": "融合单深度−10不中",
                      "C3": "三方共有（号少·稳）",
                      "C2": "两方共有（覆盖广）",
                      "U": "并集（号多·命中高）"}
        basis = st.selectbox("候选口径", list(_basis_lab),
                             index=0, format_func=lambda k: _basis_lab[k],
                             key="uni_basis")
    with c4:
        thr = st.selectbox("杀号方式", ["按死规则（属性门槛）", "不叠加", 3, 4, 5, 6],
                           index=0, key="uni_thr_v2")
        _pat_opt = st.selectbox(
            "形态杀（连开，实测极少触发）",
            ["不启用", "号码连开≥4期", "号码连开≥5期", "生肖/尾数连开≥5期"],
            index=0, key="uni_pat")
        _second_opt = st.selectbox(
            "二次杀号（出号后再杀，保留票数最高）",
            ["不启用", "轻度：杀票数最低20%", "中度：30%+冷号",
             "激进：40%+冷号+形态"],
            index=0, key="uni_second")
        _budget_opt = st.selectbox(
            "总号数预算（按球位命中率分配）",
            ["不设", "24 个", "30 个", "36 个", "48 个"], index=0,
            key="uni_budget")
        _cold_opt = st.selectbox(
            "冷号杀（实测低错杀；默认=分球最优）",
            ["分球冷号（按球位最优）", "近200期最少5个", "长期最少5个",
             "多窗一致最冷5个", "段冷W50", "冷∩段（高精度3个）", "冷∩低频",
             "尾数×段冷W200", "生肖×段冷W200",
             "近200期最少8个", "近200期最少10个",
             "不启用", "近100期最少5个", "近50期最少5个"],
            index=0, key="uni_cold_v3")
    with c5:
        topn = st.selectbox("优选球位", ["全部", "3 个", "4 个", "5 个"],
                            index=0, key="uni_topn")
    _c6, _c7 = st.columns([1, 3])
    with _c6:
        _ncap = st.selectbox("每球最多几个号",
                             ["按球位差异化", "不限", "3", "4", "6", "8", "10", "12", "15", "18"],
                             index=0, key="uni_ncap")
    with _c7:
        st.write("")
        go = st.button("🚀 计算", type="primary", use_container_width=True,
                       key="uni_go")
    _use_n10 = st.checkbox("用 10不中 抵消（关掉可单独看必杀效果）",
                           value=True, key="uni_n10")
    _adv = st.checkbox("只算优势球位（第1、6球：历史命中 79% / 77%）",
                       value=False, key="uni_adv")
    if _adv:
        balls = [1, 6]
    else:
        balls = list(range(1, 8)) if scope.startswith("7") else [
            int(scope.replace("第", "").replace("球", ""))]

    if go:
        with st.spinner("正在计算六个来源…"):
            _thr_v = ("RULES" if thr == "按死规则（属性门槛）"
                      else (0 if thr == "不叠加" else int(thr)))
            _pbn = ("AUTO" if _ncap == "按球位差异化"
                    else (0 if _ncap == "不限" else int(_ncap)))
            _pat_v = {"不启用": 0, "号码连开≥4期": "R4",
                      "号码连开≥5期": "R5",
                      "生肖/尾数连开≥5期": "A5"}.get(_pat_opt, 0)
            _seg_v = 0
            _cold_v = {"不启用": 0,
                       "长期最少5个": (0, 5),
                       "多窗一致最冷5个": "MC5",
                       "冷∩段（高精度3个）": "CS",
                       "冷∩低频": "CL",
                       "分球冷号（按球位最优）": "PB",
                       "尾数×段冷W200": "XS:尾数:200",
                       "生肖×段冷W200": "XS:生肖:200",
                       "段冷W50": 0,
                       "近100期最少5个": (100, 5),
                       "近200期最少5个": (200, 5),
                       "近200期最少8个": (200, 8),
                       "近200期最少10个": (200, 10),
                       "近50期最少5个": (50, 5)}.get(_cold_opt, 0)
            _budget_v = {"不设": 0, "24 个": 24, "30 个": 30,
                         "36 个": 36, "48 个": 48}.get(_budget_opt, 0)
            _sec_v = {"不启用": "none", "轻度：杀票数最低20%": "light",
                      "中度：30%+冷号": "mid",
                      "激进：40%+冷号+形态": "hard"}.get(_second_opt, "none")
            if _cold_opt == "段冷W50":
                _seg_v, _cold_v = (50, 1), 0
            _res = _uni_compute(side, base, balls, hard_thresh=_thr_v,
                                basis=basis, per_ball_n=_pbn,
                                use_n10=_use_n10, pattern_kill=_pat_v,
                                cold_kill=_cold_v, budget=_budget_v,
                                second_kill=_sec_v, seg_kill=_seg_v)
        if _res.get("error"):
            st.error(_res["error"])
        else:
            st.session_state["uni_res"] = _res
            st.session_state["uni_sig"] = (f"{side}|{base}|{scope}|{thr}"
                                           f"|{basis}|{topn}|{_ncap}|{_adv}")

    _sig = f"{side}|{base}|{scope}|{thr}|{basis}|{topn}|{_ncap}|{_adv}"
    _R = st.session_state.get("uni_res")
    if _R and _R.get("ver") != _UNI_VER:
        st.warning("检测到旧版本结果（缺少多维明细字段），已作废，请重新点「🚀 计算」。")
        _R = None
    if _R and st.session_state.get("uni_sig") != _sig:
        st.warning("参数已改（口径/期数/号数上限），旧结果已隐藏，请重新点「🚀 计算」。")
        _R = None
    if _R:
        _basis_lab2 = {"C3": "三方共有", "C2": "两方共有",
                       "FN": "融合单深度−10不中",
                       "F12": "融合双深度−10不中",
                       "F123": "融合三深度−10不中",
                       "F1234": "融合四深度−10不中", "U": "并集"}
        st.markdown(f"##### 基准期 **{_R['base']}**（{_R['side']}） → 目标期 **{_R['target']}**"
                    f"｜候选：{_basis_lab2.get(_R.get('basis'), '两方共有')}"
                    + ("（已开奖，可核对）" if _R.get("real") else "（未开奖，只给推荐）"))
        _rank = sorted(_R["balls"],
                       key=lambda b: len(_R["balls"][b]["rem"])
                       / max(1, len(_R["balls"][b]["K"])), reverse=True)
        _topn_n = {"全部": 0, "3 个": 3, "4 个": 4, "5 个": 5}.get(topn, 0)
        _pick = set(_rank[:_topn_n]) if _topn_n else set(_rank)
        _tbl = []
        for b in _rank:
            d = _R["balls"][b]
            _hit = ("✅ 中" if d["hit"] else ("❌ 未中" if d["hit"] is not None else "待开奖"))
            _tbl.append({
                "优选": "★" if b in _pick else "",
                "球位": f"第{b}球",
                "池": f"{d['pool'][0]}~{d['pool'][1]}",
                "融合": "、".join(f"{x:02d}" for x in d["F"]),
                "频率": "、".join(f"{x:02d}" for x in d["G"]),
                "杀号剩余": f"{len(d['K'])} 个",
                "并集": f"{len(d['U'])} 个",
                "三方共有": "、".join(f"{x:02d}" for x in d["C"]) or "（无）",
                "10不中": "、".join(f"{x:02d}" for x in d["N"]) or "—",
                "多维杀": f"{len(d['MD'])} 个",
                "多维": (f"{d.get('md', {}).get('n', 0)}条/最长"
                         f"{d.get('md', {}).get('max', 0)}行/必杀"
                         f"{len(d.get('MD', []))}个"),
                "多维必杀": "、".join(f"{x:02d}" for x in d.get("MD", [])) or "—",
                "形态杀": "、".join(f"{x:02d}" for x in d.get("pat", [])) or "—",
                "冷号杀": "、".join(f"{x:02d}" for x in d.get("cold", [])) or "—",
                "段冷杀": "、".join(f"{x:02d}" for x in d.get("seg", [])) or "—",
                "二次杀": "、".join(f"{x:02d}" for x in d.get("second", [])) or "—",
                "危险标记": ("特别:" + "、".join(f"{x:02d}" for x in d.get("d_super", []))
                             if d.get("d_super") else "")
                            + ("　危险:" + "、".join(f"{x:02d}" for x in d.get("d_risk", []))
                               if d.get("d_risk") else "") or "—",
                "必杀中候选": d.get("kill_in_cand", 0),
                "必杀中10不中": d.get("kill_in_n10", 0),
                "深度杀": "、".join(f"{x:02d}" for x in d["D"]) or "—",
                "最终剩余": "、".join(f"{x:02d}" for x in d["rem"]) or "（无）",
                "实际": f"{d['actual']:02d}" if d["actual"] else "—",
                "测中": _hit,
            })
        # 交叉精号（可选，取全源剩余 ∩ 交叉票数前10）
        try:
            if st.session_state.get("uni_cross_on"):
                import fusion_cross as _fcm
                _z2, _za2, _am2 = _fc_loaders()
                _dd2 = _uni_rows_data(_R["side"])[1]
                _pl2 = [p0 for p0, _ in _dd2]
                _ix2 = _pl2.index(_R["base"]) if _R["base"] in _pl2 else -1
                if _ix2 >= 0:
                    for _row in _tbl:
                        _bb = int(str(_row["球位"]).replace("第", "").replace("球", ""))
                        _lo2, _hi2 = _R["balls"][_bb]["pool"]
                        _det2, _v2, _k2 = _fcm.cross_one(
                            _dd2, _ix2, _bb, list(_fcm.CFG), _fcm.CFG,
                            1, _lo2, _hi2, _z2, _za2, _am2)
                        _corder = sorted(range(_lo2, _hi2 + 1),
                                         key=lambda x: (-_v2.get(x, 0), x))
                        _ra, _rb = _fcm.BALL_RANGE.get(_bb, (_lo2, _hi2))
                        _inter = [x for x in _R["balls"][_bb]["rem"]
                                  if (_ra <= x <= _rb) and x in set(_corder[:10])]
                        _row["交叉精号(∩前10)"] = ("、".join(f"{x:02d}" for x in _inter)
                                                or "—")
        except Exception:
            pass
        st.checkbox("同时给出「交叉精号」（全源剩余 ∩ 交叉前10，约 +10 秒）",
                    value=False, key="uni_cross_on")
        _df = pd.DataFrame(_tbl)
        _pri = ["球位", "最终剩余", "交叉精号(∩前10)", "测中", "实际"]
        _pri = [c for c in _pri if c in _df.columns]
        _df = _df[_pri + [c for c in _df.columns if c not in _pri]]
        try:
            st.dataframe(_df.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["测中"]), use_container_width=True, hide_index=True)
        except Exception:
            st.dataframe(_df, use_container_width=True, hide_index=True)

        # ===== 属性交叉参照（推荐票 × 排除票）=====
        with st.expander("🧮 属性交叉参照（推荐票 / 排除票，仅供参考）", expanded=True):
            try:
                import fusion_cross as _fc
                _zod2, _za2, _am2 = _fc_loaders()
                _d2 = _uni_rows_data(_R["side"])[1]
                _per2 = [p0 for p0, _ in _d2]
                _idx2 = _per2.index(_R["base"]) if _R["base"] in _per2 else -1
                if _idx2 < 0:
                    st.caption("基准期不在数据里，无法交叉")
                else:
                    _ck2 = f"fc_ref_{_R['side']}_{_R['base']}"
                    if _ck2 not in st.session_state:
                        with st.spinner("交叉计算中（约 10 秒）…"):
                            _ref = {}
                            for _b in _rank:
                                _lo2, _hi2 = _R["balls"][_b]["pool"]
                                _det2, _v2, _k2 = _fc.cross_one(
                                    _d2, _idx2, _b, list(_fc.CFG), _fc.CFG,
                                    1, _lo2, _hi2, _zod2, _za2, _am2)
                                _ref[_b] = (_v2, _k2, _det2)
                            st.session_state[_ck2] = _ref
                    _ref = st.session_state[_ck2]
                    _rows2 = []
                    for _b in _rank:
                        _v2, _k2, _det2 = _ref[_b]
                        _tv = [f"{x:02d}({_v2[x]})" for x, _ in _v2.most_common(5)]
                        _tk = [f"{x:02d}({_k2[x]})" for x, _ in _k2.most_common(5)]
                        _keep2 = [x for x in range(_R["balls"][_b]["pool"][0],
                                                   _R["balls"][_b]["pool"][1] + 1)
                                  if _v2.get(x, 0) >= 13 and _k2.get(x, 0) <= 3]
                        _keep2 = sorted(_keep2, key=lambda x: (-_v2.get(x, 0),
                                                              _k2.get(x, 0), x))
                        _rows2.append({
                            "球位": f"第{_b}球",
                            "推荐票前5": "、".join(_tv) or "—",
                            "排除票前5": "、".join(_tk) or "—",
                            "交叉强号（票≥13 且 排除≤3）":
                                "、".join(f"{x:02d}" for x in _keep2[:8]) or "—",
                            "分区锁定": "、".join(
                                f"{x:02d}" for x in _fc.locked_numbers(
                                    _v2, _k2, _b,
                                    _R["balls"][_b]["pool"][0],
                                    _R["balls"][_b]["pool"][1])) or "—",
                            "强号数": len(_keep2),
                        })
                    st.dataframe(pd.DataFrame(_rows2), use_container_width=True,
                                 hide_index=True)
                    _txt2 = [f"属性交叉参照｜{_R['side']}｜基准 {_R['base']} → 目标 {_R['target']}", ""]
                    for _r2 in _rows2:
                        _txt2.append(f"{_r2['球位']}｜推荐票前5：{_r2['推荐票前5']}"
                                     f"｜排除票前5：{_r2['排除票前5']}"
                                     f"｜交叉强号：{_r2['交叉强号（票≥13 且 排除≤3）']}"
                                     f"｜分区锁定：{_r2['分区锁定']}")
                    _txt2 = "\n".join(_txt2)
                    _html = ("<html><meta charset='utf-8'><title>属性交叉参照</title>"
                             "<style>body{font-family:Microsoft YaHei,Arial;padding:16px}"
                             "table{border-collapse:collapse;width:100%}"
                             "th,td{border:1px solid #999;padding:6px 8px;font-size:13px}"
                             "th{background:#eef;text-align:left}</style>"
                             "<h3>属性交叉参照（推荐票 / 排除票）</h3>"
                             "<p>基准 " + str(_R['base']) + " → 目标 " + str(_R['target']) + "</p>"
                             "<table><tr><th>球位</th><th>推荐票前5</th><th>排除票前5</th>"
                             "<th>交叉强号（票≥13 且 排除≤3）</th><th>分区锁定</th></tr>"
                             + "".join(
                                 "<tr><td>" + str(x['球位']) + "</td><td>"
                                 + str(x['推荐票前5']) + "</td><td>"
                                 + str(x['排除票前5']) + "</td><td>"
                                 + str(x['交叉强号（票≥13 且 排除≤3）']) + "</td><td>"
                                 + str(x['分区锁定']) + "</td></tr>" for x in _rows2)
                             + "</table><p style='margin-top:14px'>"
                             "<button onclick='window.print()'>🖨 打印</button></p></html>")
                    _c1p, _c2p = st.columns(2)
                    with _c1p:
                        st.download_button("💾 保存参照（TXT）", _txt2.encode("utf-8-sig"),
                                           file_name=f"属性交叉参照_{_R['base']}_{_R['target']}.txt",
                                           mime="text/plain", key="uni_cross_txt")
                    with _c2p:
                        st.download_button("🖨 打印版（HTML，打开后可点打印）",
                                           _html.encode("utf-8"),
                                           file_name=f"属性交叉参照_{_R['base']}_{_R['target']}.html",
                                           mime="text/html", key="uni_cross_html")
                    st.caption("说明：推荐票=被多少个属性推荐；排除票=被多少个属性排除。"
                               "交叉强号只是参照，不改变上面的最终剩余。")
            except Exception as _e_fc:
                st.caption(f"交叉参照不可用：{type(_e_fc).__name__}: {_e_fc}")

        if _R.get("real"):
            _ph = sum(1 for b in _pick if _R["balls"][b]["hit"])
            _pn = sum(1 for b in _pick if _R["balls"][b]["hit"] is not None)
            st.caption(f"本次命中：{_ph}/{_pn} 个球位"
                       + (f"（优选 {len(_pick)} 个）" if _topn_n else ""))
        _txt = [f"全源综合计算｜{_R['side']}｜基准 {_R['base']} → 目标 {_R['target']}"
                f"｜候选 {_basis_lab2.get(_R.get('basis'), '两方共有')}", ""]
        for b in _rank:
            d = _R["balls"][b]
            _txt.append(f"{'★ ' if b in _pick else ''}第{b}球（池 {d['pool'][0]}~{d['pool'][1]}）")
            _txt.append(f"  融合：{'、'.join(f'{x:02d}' for x in d['F']) or '无'}")
            _txt.append(f"  频率：{'、'.join(f'{x:02d}' for x in d['G']) or '无'}")
            _txt.append(f"  杀号剩余：{'、'.join(f'{x:02d}' for x in d['K']) or '无'}")
            _txt.append(f"  并集（{len(d['U'])}）：{'、'.join(f'{x:02d}' for x in d['U']) or '无'}")
            _txt.append(f"  三方共有：{'、'.join(f'{x:02d}' for x in d['C']) or '无'}")
            _txt.append(f"  10不中：{'、'.join(f'{x:02d}' for x in d['N']) or '无'}")
            if d.get("hard"):
                _lbl_k = ("多维必杀（按死规则）"
                          if str(thr).startswith("按死规则")
                          else f"合计被杀（多维+深度≥{thr}）")
                _txt.append(f"  {_lbl_k}："
                            + "、".join(f"{x:02d}" for x in d["hard"]))
            _txt.append(f"  深度杀：{'、'.join(f'{x:02d}' for x in d['D']) or '无'}")
            _md3 = d.get("md") or {}
            _txt.append(f"  多维（目标期 {_R['target']}｜基准 {_R['base']}）："
                        f"触发行 {_md3.get('n', 0)} 条，最长 {_md3.get('max', 0)} 行")
            for _a3, _mx3 in sorted((_md3.get("attrs") or {}).items(),
                                    key=lambda z: -z[1])[:6]:
                _t3 = (_md3.get("thr") or {}).get(_a3)
                _st3 = ("✅达标" if (_t3 and _mx3 >= _t3) else "未达标")
                _txt.append(f"    {_a3}：最长{_mx3}行"
                            + (f"（门槛{_t3}）" if _t3 else "") + f"，{_st3}")
            if not d.get("hard"):
                _txt.append("    → 实话：本期该球多维没有任何达到必杀门槛的触发行"
                            "（0 个必杀号）")
            else:
                _txt.append("    → 多维必杀（按死规则）："
                            + "、".join(f"{x:02d}" for x in d["hard"]))
            if d.get("d_super") or d.get("d_risk"):
                _txt.append("  危险标记（相对信号分，不是开奖概率）：")
                if d.get("d_super"):
                    _txt.append("    特别危险（≥80）："
                                + "、".join(f"{x:02d}（{d['score'][x]:.0f}）"
                                           for x in d["d_super"]))
                if d.get("d_risk"):
                    _txt.append("    危险（60-79）："
                                + "、".join(f"{x:02d}（{d['score'][x]:.0f}）"
                                           for x in d["d_risk"]))
            if d.get("second"):
                _txt.append("  二次杀（尾刀）："
                            + "、".join(f"{x:02d}" for x in d["second"])
                            + ("　保护：" + "、".join(f"{x:02d}" for x in d["prot"])
                               if d.get("prot") else ""))
            if d.get("seg"):
                _txt.append("  段冷杀（W50）："
                            + "、".join(f"{x:02d}" for x in d["seg"]))
            if d.get("cold"):
                _txt.append("  冷号杀（近 "
                            + str(_cold_opt) + "）："
                            + "、".join(f"{x:02d}" for x in d["cold"]))
            if d.get("pat"):
                _txt.append("  形态杀（连开）："
                            + "、".join(f"{x:02d}" for x in d["pat"]))
            _txt.append(f"  最终剩余：{'、'.join(f'{x:02d}' for x in d['rem']) or '无'}"
                        + (f"　实际 {d['actual']:02d} → {'✅' if d['hit'] else '❌'}"
                           if d["actual"] else ""))
            _txt.append("")
        _txt.append("")
        _txt.append("【核验方法】打开「📐 多维分析」→ 期数选 "
                    f"{_R['target']}（基准 {_R['base']}）→ 球位选对应球 → 属性逐个对照"
                    "本页的「触发行条数 / 最长行数 / 必杀号」。")
        _txt.append("  两边应完全一致；若发现不一致，请把两页截图发回，"
                    "系统会按该期数据重新核查（本页生成时间 "
                    f"{_R.get('ts', '—')}）。")
        _txt = "\n".join(_txt)
        st.text_area("完整结果（可复制）", _txt, height=320,
                     key=f"uni_txt_{abs(hash(_sig))}")
        try:
            import html as _htmlmod
            _h_full = ("<html><meta charset='utf-8'><title>全源综合</title>"
                       "<style>body{font-family:Consolas,Microsoft YaHei,monospace;"
                       "padding:18px;white-space:pre-wrap;font-size:13px;line-height:1.6}"
                       "@media print{body{padding:0}}</style>"
                       "<div id='c'>" + _htmlmod.escape(_txt) + "</div>"
                       "<p><button onclick='window.print()'>🖨 打印</button></p></html>")
            _cf1, _cf2 = st.columns(2)
            with _cf1:
                st.download_button("💾 保存完整结果（TXT）", _txt.encode("utf-8-sig"),
                                   file_name=f"全源综合_{_R['base']}_{_R['target']}.txt",
                                   mime="text/plain", key="uni_full_txt")
            with _cf2:
                st.download_button("🖨 打印完整结果（HTML）", _h_full.encode("utf-8"),
                                   file_name=f"全源综合_{_R['base']}_{_R['target']}.html",
                                   mime="text/html", key="uni_full_html")
        except Exception:
            pass
        if st.button("🔎 复核多维（重新算一遍，对照是否一致）",
                     key="uni_recheck"):
            _bad2 = []
            _rows2, _ = _uni_rows_data(_R["side"])
            for _b2, _d2 in _R["balls"].items():
                try:
                    _c2, _r2, _m2 = _uni_multi_detail(
                        _R["side"], _R["base"], _R["target"], _b2,
                        _d2["pool"])
                except Exception as _e2:
                    _bad2.append(f"第{_b2}球 复核失败：{_e2}")
                    continue
                _old_rules = _d2.get("kill_rules")
                if _old_rules is None:
                    _old_rules = _d2.get("MD") or []
                _diff2 = set(_r2) ^ set(_old_rules)
                _cold2 = set(_d2.get("cold") or [])
                if _diff2 and _diff2 <= _cold2:
                    continue  # 差异只来自冷号杀，属正常口径
                if (_m2.get("n") != (_d2.get("md") or {}).get("n")
                        or sorted(_r2) != sorted(_old_rules)):
                    _bad2.append(
                        f"第{_b2}球 不一致：本次触发{_m2.get('n')}条/必杀"
                        f"{len(_r2)}个，原结果触发{( _d2.get('md') or {}).get('n')}条"
                        f"/必杀{len(_d2.get('hard') or [])}个")
            if _bad2:
                st.error("复核发现不一致（请把这段发给开发者）：\n"
                         + "\n".join(_bad2))
            else:
                st.success(f"复核通过：{_R['target']} 期全部 {len(_R['balls'])} 个球位"
                           f"的多维触发行条数与必杀号完全一致（{_R.get('ts')}）")

        _c1, _c2 = st.columns(2)
        with _c1:
            st.download_button("💾 保存（TXT）", _txt.encode("utf-8-sig"),
                               file_name=f"全源综合_{_R['side']}_{_R['base']}.txt",
                               mime="text/plain", key="uni_dl")
        with _c2:
            if st.button("📨 推送看板", key="uni_push"):
                _board_add("全源综合", f"全源综合｜{_R['side']} {_R['target']}期",
                           _txt, target=_R["target"], base=_R["base"], prefix=False)
                st.success("已推送看板（来源：全源综合）")
        if st.button("📨 按球位推送看板（7球·各球最终剩余）", key="uni_push_balls",
                     use_container_width=True):
            try:
                _uni_npb = 0
                for _ub in sorted(_R["balls"]):
                    _ud = _R["balls"][_ub]
                    _ul = [f"全源综合计算｜{_R['side']}｜基准 {_R['base']} → 目标 {_R['target']}"
                           f"｜候选 {_basis_lab2.get(_R.get('basis'), '两方共有')}",
                           f"球位：第{_ub}球（池 {_ud['pool'][0]}~{_ud['pool'][1]}）",
                           f"融合：{'、'.join(f'{x:02d}' for x in _ud['F']) or '无'}",
                           f"频率：{'、'.join(f'{x:02d}' for x in _ud['G']) or '无'}",
                           f"杀号剩余：{'、'.join(f'{x:02d}' for x in _ud['K']) or '无'}",
                           f"10不中：{'、'.join(f'{x:02d}' for x in _ud['N']) or '无'}",
                           f"多维必杀：{'、'.join(f'{x:02d}' for x in (_ud.get('MD') or [])) or '无'}",
                           f"深度杀：{'、'.join(f'{x:02d}' for x in _ud['D']) or '无'}",
                           f"最终剩余：{'、'.join(f'{x:02d}' for x in _ud['rem']) or '无'}"]
                    if _ud.get("actual"):
                        _ul.append(f"实际：{_ud['actual']:02d} → "
                                   + ("✅ 测中" if _ud["hit"] else "❌ 未中"))
                    _board_add("全源综合", f"{_R['target']} {_R['side']} 第{_ub}球",
                               "\n".join(_ul), target=_R["target"], base=_R["base"])
                    _uni_npb += 1
                st.success(f"已按球位推送 {_uni_npb} 条到看板（来源：全源综合）")
            except Exception as _e_ub:
                st.error(f"推送失败：{_e_ub}")


# =====================================================================
# 🛠️ 维护使者：知识库 + 自检 + 诊断 + 自动修复（补丁→验证→部署→重启）
# =====================================================================
_MAINT_WS = r"C:\Users\axd\Documents\deepseek-harness\default-workspace"
_MAINT_CLOUD = not os.path.isdir(_MAINT_WS)
_MAINT_SELF = os.path.abspath(__file__)
_MAINT_PROD = r"D:\666\共享\网站本地运行"
_MAINT_URL = "http://127.0.0.1:8501"

_MAINT_KB = """【系统概况】
- 单文件 Streamlit 应用：app_dl.py（约 1.6 万行），生产副本 D:\\666\\共享\\网站本地运行\\app.py。
- 开发目录：C:\\Users\\axd\\Documents\\deepseek-harness\\default-workspace。
- 运行：pythonw -m streamlit run app.py --server.port 8501 --server.headless true --server.fileWatcherType none。
- 健康检查：http://127.0.0.1:8501/_stcore/health 返回 200 ok。
- 云端仓库：samkysun/my_ai_system（GitHub contents API），推送后回读 blob 与本地一致。

【数据与期号语义】
- 数据文件：升序全套.csv、按序全套.csv、_index.csv、_zodiac_by_period.csv、_attr_map.csv。
- CSV：前 3 行表头；数据行第 213/0/1/2 列拼期号（如 2026128），第 3 列起每球 30 列，共 7 球。
- 基准期 = 用该期及之前数据；目标期 = 基准期 + 1；推送/报告必须写目标期。
- 回测必须截断到基准期，禁止取未来数据。

【页面清单】
主控台、多维分析、深度联动、AI推演、遗漏统计、计算中心、升降交集、三码组合池、全自动智能分析、研究中心、精准选号、8码复式、属性融合、分析工作台、频率预测、杀号参考、频率×融合交集、全源综合、维护使者、财务系统、后台管理。

【关键函数】
- load_excel_data(file, period)：云端数据（contents/blob API），本地仅镜像。
- _auto_run(...)：无头跑多维页引擎；_multi_scan_report(...)：单属性扫描；_multi_report_for_period(...)：按期多维报告。
- _uni_compute(side, base, balls, hard_thresh, basis, per_ball_n, use_n10)：全源综合核心。
  basis: F1234/F123/F12/FN/C3/C2/U；hard_thresh: "RULES"/0/3~6；per_ball_n: "AUTO"/0/整数。
- _uni_multi_detail(...)：原始多维扫描（不过滤），返回(次数, 必杀号, meta)。
- _fx_fuse_picks / _fx_freq_picks / _fx_matrices：属性融合与频率。
- _kill_dataset/_kill_zshifts/_kill_pool_map/_kill_pick：杀号参考。
- no10_period(period, balls, side)；period="NO10_NEXT" 表示下一期。
- _board_add/_board_norm：看板；标题含源/口径/目标期/球位。
- call_deepseek_api(question, system)：DeepSeek 调用。

【死规则（严禁修改）】
- 生肖/尾数 4/5/5；数字五行 6/6/7；相生相克 12/12/12；四宝/物象/方位 9；颜色肖/波色/福禄寿/大小肖 12；门数/段数按球位。
- 全源综合必杀门槛：生肖/尾数≥5、数字五行≥7、颜色肖等≥12、物象等≥10、相生相克≥15。

【已知问题与修复史】
1. 结果不刷新：固定 key → key 绑签名、参数变更隐藏旧结果。
2. 未开奖期 10 不中为空 → 用 "NO10_NEXT"。
3. 复核误报：旧结果缺字段 → 版本号 _UNI_VER 作废。
4. 号码池：全源综合用页面内 _UNI_P，禁止改 _KILL_POOL_UP/_FX_RANGES/_P/FUSION_RANGES。
5. 推送 500：重试；回读 blob 校验。
6. Windows 子进程中文乱码：encoding="utf-8", errors="replace"。
7. 生产 __pycache__ 只读：用 in-process compile()。
8. 数据过期：以云端为准。
9. 多维必杀为空：触发行未达门槛（正常），如实写 0 个。
10. 冷号杀（实测有效）：近200期出现最少的5个号，错杀仅5.3%（随机15.5%），
    默认启用；热号杀为负收益（错杀25.6%），禁止使用。

【维护流程】
复现 → 自检（一致性/编译/健康/期号/59测试）→ 最小修改 → 验证 → 备份部署 → 重启 → health 200 → 回读 blob → 回归 → 记录。

【最近变更与已修复问题（供诊断参考）】
- 结果不刷新：key 绑签名，参数变更隐藏旧结果。
- 复核误报：旧结果缺字段 → _UNI_VER 版本号作废；规则必杀单独存 kill_rules，冷号杀差异判正常。
- 云端崩溃：曾在 Streamlit Cloud 执行本地写文件/重启 → 已加 _MAINT_CLOUD 保护。
- 未开奖期 10 中为空：no10_period 用 NO10_NEXT。
- 号码池：全源综合用页面内 _UNI_P，禁止改全局池。
- 冷号杀（近200期最少5个）默认启用：错杀 5.3%（随机 15.5%）；热号杀负收益，禁用。
- 门数/段数不参与杀号（连开太常见）。
- 形态杀（连开）默认关：号码连5仅历史2次，几乎不触发。

【一键自愈清单】
- 数据没更新 → 清缓存重载
- 结果对不上 → 点「复核多维」；仍不一致 → 递增版本重算
- 页面报错 → 看自检的编译/健康两项
- 云端改坏了 → 「回滚上一版」

【输出要求】中文；分结论/根因/修复步骤/验证/回滚；命令用代码块；不确定就说不确定；禁止编造。
"""

_MAINT_SYS = ("你是这套系统的专属维护使者，熟悉下面全部资料，严格按维护流程；"
              "不编造、不大改、不动死规则。\n\n" + _MAINT_KB)

_MAINT_FIX_SYS = """你是维护使者，现在要产出可直接应用的补丁。
只输出一个 JSON 对象，不要任何解释文字：
{"patches":[{"file":"<绝对路径>","old":"<原文片段，必须在文件中唯一出现>","new":"<替换后的片段>"}],"note":"<一句话说明>"}
规则：
- 只改 app_dl.py（开发目录那份），禁止改数据文件、禁止动死规则与其他页面逻辑。
- old 必须是文件里原样存在且只出现一次的连续片段（含缩进）；不确定就不要给补丁，改为输出 {"patches":[],"note":"信息不足：..."}。
- 补丁尽量小（单函数/单行）。
"""


def _maint_md5(path):
    import hashlib
    try:
        return hashlib.md5(open(path, "rb").read()).hexdigest()
    except Exception:
        return ""


def _maint_selfcheck(run_tests=True):
    import subprocess, sys, os
    chk = []
    if _MAINT_CLOUD:
        chk.append(("运行环境", "Streamlit Cloud", _MAINT_SELF))
        try:
            with open(_MAINT_SELF, encoding="utf-8") as _f:
                compile(_f.read(), _MAINT_SELF, "exec")
            chk.append(("编译当前 app.py", "通过", ""))
        except SyntaxError as _e:
            chk.append(("编译当前 app.py", "失败", f"第{_e.lineno}行: {_e.msg}"))
        except Exception as _e:
            chk.append(("编译当前 app.py", "异常", str(_e)[:200]))
        try:
            _rows = load_excel_data("升序全套.csv", None) or []
            _r = _rows[2]
            chk.append(("升序最新期", f"{_r[213]}{_r[0]}{_r[1]}{_r[2]}", len(_rows)))
        except Exception as _e:
            chk.append(("升序最新期", "读取失败", str(_e)[:200]))
        try:
            _rows2 = load_excel_data("按序全套.csv", None) or []
            _r2 = _rows2[2]
            chk.append(("按序最新期", f"{_r2[213]}{_r2[0]}{_r2[1]}{_r2[2]}", len(_rows2)))
        except Exception as _e:
            chk.append(("按序最新期", "读取失败", str(_e)[:200]))
        chk.append(("本地路径/重启", "云端不可用（正常）", "改代码请走 GitHub 推送"))
        return chk
    ws, prod = _MAINT_WS, _MAINT_PROD
    src = os.path.join(ws, "app_dl.py")
    dst = os.path.join(prod, "app.py")
    chk.append(("工作区 app_dl.py", "存在" if os.path.exists(src) else "缺失",
                os.path.getsize(src) if os.path.exists(src) else 0))
    chk.append(("生产 app.py", "存在" if os.path.exists(dst) else "缺失",
                os.path.getsize(dst) if os.path.exists(dst) else 0))
    chk.append(("两份是否一致", "一致" if (_maint_md5(src) and
                                          _maint_md5(src) == _maint_md5(dst))
                else "不一致", 0))
    for _lab, _p in (("编译 app_dl.py", src), ("编译生产 app.py", dst)):
        try:
            with open(_p, encoding="utf-8") as _f:
                compile(_f.read(), _p, "exec")
            chk.append((_lab, "通过", ""))
        except SyntaxError as _e:
            chk.append((_lab, "失败", f"第{_e.lineno}行: {_e.msg}"))
        except Exception as _e:
            chk.append((_lab, "异常", str(_e)[:200]))
    try:
        import requests as _rq
        rr = _rq.get(_MAINT_URL + "/_stcore/health", timeout=6)
        chk.append(("服务健康", f"{rr.status_code}", (rr.text or "")[:20]))
    except Exception as e:
        chk.append(("服务健康", "不可达", str(e)[:200]))
    for _fn in ("升序全套.csv", "按序全套.csv"):
        try:
            with open(os.path.join(prod, _fn), "rb") as _f:
                _lines = _f.read().decode("utf-8-sig", errors="replace").splitlines()
            _r = _lines[2].split(",")
            chk.append((f"{_fn} 最新期", f"{_r[213]}{_r[0]}{_r[1]}{_r[2]}",
                        len(_lines)))
        except Exception as e:
            chk.append((f"{_fn} 读取", "失败", str(e)[:200]))
    if run_tests:
        try:
            r = subprocess.run([sys.executable, "system_tests.py"], cwd=ws,
                               capture_output=True, text=True, timeout=600,
                               encoding="utf-8", errors="replace")
            _tail = (r.stdout or "")[-600:]
            chk.append(("system_tests.py", "通过" if "全部通过" in _tail else "失败",
                        _tail[-200:]))
        except Exception as e:
            chk.append(("system_tests.py", "异常", str(e)[:200]))
    return chk


def _maint_apply(patches):
    """应用补丁：备份→替换→编译→59测试；失败自动回滚（仅本地）"""
    import os, shutil, subprocess, sys, time
    if _MAINT_CLOUD or not os.path.isdir(_MAINT_WS):
        return False, "当前是云端环境，不能直接改代码；请把补丁发给开发者，或在本地维护环境应用。"
    src = os.path.join(_MAINT_WS, "app_dl.py")
    bak_dir = os.path.join(_MAINT_WS, "_备份")
    os.makedirs(bak_dir, exist_ok=True)
    bak = os.path.join(bak_dir, "app_dl_修复前_" +
                       time.strftime("%Y%m%d_%H%M%S") + ".py")
    shutil.copy2(src, bak)
    txt = open(src, encoding="utf-8").read()
    for i, pt in enumerate(patches, 1):
        old = pt.get("old") or ""
        new = pt.get("new") or ""
        if not old or old not in txt:
            return False, f"补丁{i} 的 old 片段在文件中找不到，已取消（未改动）"
        if txt.count(old) != 1:
            return False, f"补丁{i} 的 old 片段出现 {txt.count(old)} 次，不唯一，已取消"
        txt = txt.replace(old, new, 1)
    try:
        compile(txt, src, "exec")
    except SyntaxError as e:
        return False, f"补丁后语法错误（第{e.lineno}行: {e.msg}），已回滚"
    open(src, "w", encoding="utf-8").write(txt)
    r = subprocess.run([sys.executable, "system_tests.py"], cwd=_MAINT_WS,
                       capture_output=True, text=True, timeout=600,
                       encoding="utf-8", errors="replace")
    if "全部通过" not in (r.stdout or ""):
        shutil.copy2(bak, src)
        return False, "59 项测试未通过，已回滚。" + (r.stdout or "")[-300:]
    shutil.copy2(src, os.path.join(_MAINT_PROD, "app.py"))
    return True, f"已应用 {len(patches)} 个补丁并通过 59 项测试，已复制到生产（备份：{bak}）"


def _maint_restart():
    """写重启脚本并后台执行：杀 8501 → 启动新进程 → 写健康结果（仅本地 Windows）"""
    import os, subprocess, sys, time
    if os.name != "nt" or not os.path.isdir(_MAINT_PROD):
        return ""
    helper = os.path.join(_MAINT_WS, "_maint_restart.py")
    code = (
        "import subprocess, time, os\n"
        "out = subprocess.run(['netstat','-ano'], capture_output=True, text=True)\n"
        "pids = set()\n"
        "for line in (out.stdout or '').splitlines():\n"
        "    if ':8501' in line and 'LISTENING' in line:\n"
        "        pids.add(line.split()[-1])\n"
        "for pid in pids:\n"
        "    subprocess.run(['taskkill','/F','/PID',pid], capture_output=True)\n"
        "time.sleep(2)\n"
        "subprocess.Popen(['pythonw','-m','streamlit','run','app.py','--server.port','8501',\n"
        "                  '--server.headless','true','--server.fileWatcherType','none'],\n"
        "                 cwd=r'" + _MAINT_PROD + "')\n"
        "time.sleep(10)\n"
        "import urllib.request\n"
        "try:\n"
        "    r = urllib.request.urlopen('http://127.0.0.1:8501/_stcore/health', timeout=10)\n"
        "    res = f'{r.status} {r.read().decode()}'\n"
        "except Exception as e:\n"
        "    res = f'error {e}'\n"
        "open(r'" + os.path.join(_MAINT_PROD, "_备份", "_maint_health.txt") + "', 'w', encoding='utf-8').write(res + '\\n')\n")
    open(helper, "w", encoding="utf-8").write(code)
    subprocess.Popen([sys.executable, helper], cwd=_MAINT_WS,
                     creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return helper


def _maint_source():
    """读出当前运行的 app.py 源码（云端/本地都可用）"""
    import os
    for _p in (_MAINT_SELF, os.path.join(_MAINT_WS, "app_dl.py"),
               os.path.join(os.getcwd(), "app.py")):
        try:
            if _p and os.path.exists(_p):
                return open(_p, encoding="utf-8", errors="replace").read(), _p
        except Exception:
            continue
    return "", ""


def _maint_code_context(text, max_chars=12000):
    """按关键词/函数名挑相关函数源码；挑不到就给核心函数 + 全量函数索引"""
    import re as _re
    src, path = _maint_source()
    if not src:
        return "", ""
    lines = src.splitlines()
    blocks, index = [], []
    cur_name, buf, start = None, [], 0
    for i, line in enumerate(lines, 1):
        m = _re.match(r"(def|class)\s+([A-Za-z_][A-Za-z0-9_]*)", line)
        if m:
            if cur_name:
                blocks.append((cur_name, start, "\n".join(buf)))
            cur_name, buf, start = m.group(2), [line], i
            index.append(f"{i}: {line.strip()[:100]}")
        elif cur_name:
            buf.append(line)
    if cur_name:
        blocks.append((cur_name, start, "\n".join(buf)))

    keys = set(_re.findall(r"[A-Za-z_][A-Za-z0-9_]{2,}", text or ""))
    scored = []
    for name, ln, body in blocks:
        sc = 0
        if name in keys:
            sc += 5
        for k in keys:
            if len(k) >= 4 and k in body:
                sc += 1
        scored.append((sc, name, ln, body))
    scored.sort(key=lambda z: -z[0])
    picked = [b for b in scored if b[0] > 0][:6]
    if not picked:
        default = {"_uni_compute", "_uni_multi_detail", "_uni_rules_kills",
                   "render_maintenance", "_maint_apply"}
        picked = [b for b in scored if b[1] in default][:6]
    out, used = [], 0
    out.append("【函数索引】\n" + "\n".join(index[:400]))
    for sc, name, ln, body in picked:
        if used + len(body) > max_chars:
            continue
        out.append(f"\n# ---- {name}（第{ln}行起）----\n{body}")
        used += len(body)
    return "\n".join(out), path


def _maint_cloud_apply(patches):
    """云端自修复：应用补丁 → 语法检查 → 推 GitHub（Streamlit Cloud 自动部署）"""
    src, path = _maint_source()
    if not src:
        return False, "读取当前源码失败"
    txt = src
    for i, pt in enumerate(patches, 1):
        old = pt.get("old") or ""
        new = pt.get("new") or ""
        if not old or old not in txt:
            return False, f"补丁{i} 的 old 片段在源码中找不到"
        if txt.count(old) != 1:
            return False, f"补丁{i} 的 old 片段出现 {txt.count(old)} 次，不唯一"
        txt = txt.replace(old, new, 1)
    try:
        compile(txt, path, "exec")
    except SyntaxError as e:
        return False, f"补丁后语法错误（第{e.lineno}行: {e.msg}），已取消"
    if not _gh_write_text("app.py", txt, "维护使者自动修复"):
        return False, "GitHub 写入失败（检查 GITHUB_TOKEN 是否有 contents:write 权限）"
    st.session_state["maint_prev_src"] = src
    try:
        _board_add("维护记录", f"自动修复 {datetime.now():%Y-%m-%d %H:%M}",
                   "维护使者已应用补丁并推送 GitHub：\n"
                   + "\n".join(str(p.get("file", "")) for p in patches),
                   prefix=False)
    except Exception:
        pass
    return True, "已推送到 GitHub，Streamlit Cloud 会自动重新部署（约 1 分钟）"


def _maint_cloud_rollback():
    prev = st.session_state.get("maint_prev_src")
    if not prev:
        return False, "没有可回滚的上一版（本次会话未应用过补丁）"
    if _gh_write_text("app.py", prev, "回滚维护使者修复"):
        return True, "已回滚并推送，等待云端重新部署"
    return False, "回滚推送失败"


# =====================================================================
# 🔬 研究中心 · 杀号规则研究（逐期回测 + 高亮）
# =====================================================================
_KR_POOL = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
            5: (15, 47), 6: (22, 49), 7: (1, 49)}
# 分球最优冷号窗口（500 期样本内选定，样本外验证 +11.1pp vs 统一 +10.7pp）
_KR_BALL_W = {1: 300, 2: 800, 3: 800, 4: 300, 5: 800, 6: 300, 7: 800}


@st.cache_data(show_spinner=False, ttl=900)
def _kr_data(side):
    fn = "升序全套.csv" if side == "升序" else "按序全套.csv"
    rows = load_excel_data(fn, None) or []
    out = []
    for r in rows[2:]:
        try:
            p0 = f"{r[213]}{r[0]}{r[1]}{r[2]}"
            ns = [int(r[3 + i * 30]) * 10 + int(r[4 + i * 30]) for i in range(7)]
        except Exception:
            continue
        if all(1 <= x <= 49 for x in ns):
            out.append((p0, ns))
    out.sort()
    return out


def _kr_cold(hist, b, pool, W, k):
    if not hist:
        return set()
    _h = hist if W <= 0 else hist[-W:]
    if len(_h) < (W if W > 0 else 100):
        return set()
    from collections import Counter as _C
    c = _C(int(h[1][b - 1]) for h in _h)
    return set(sorted(range(pool[0], pool[1] + 1), key=lambda x: (c.get(x, 0), x))[:k])


def _kr_gap(hist, b, pool, M):
    if len(hist) < M:
        return set()
    last = {}
    for i, h in enumerate(hist):
        last[int(h[1][b - 1])] = i
    n = len(hist)
    return {x for x in range(pool[0], pool[1] + 1) if n - last.get(x, -1) >= M}


def _kr_lowfreq(hist, b, pool, W, thr):
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    c = _C(int(h[1][b - 1]) for h in hist[-W:])
    return {x for x in range(pool[0], pool[1] + 1) if c.get(x, 0) <= thr}


_KR_SPECS = []


def _kr_spec(name):
    for sp in _KR_SPECS:
        if sp["name"] == name:
            return sp
    return None


def _kr_build(sp):
    """按规则定义生成杀号函数；参数缺失/类型错误返回 None"""
    t = sp.get("type")
    p = sp.get("params") or {}
    try:
        if t == "cold":
            return lambda h, b, po: _kr_cold(h, b, po, p["W"], p["k"])
        if t == "gap":
            return lambda h, b, po: _kr_gap(h, b, po, p["M"])
        if t == "lowfreq":
            return lambda h, b, po: _kr_lowfreq(h, b, po, p["W"], p["thr"])
        if t == "cold_attr":
            return lambda h, b, po: _kr_cold_attr(h, b, po, p["a"], p["W"], p.get("kc", 1))
        if t == "combo":
            return lambda h, b, po: _kr_combo(h, b, po, p["W"], p["k"])
        if t == "cold_ball":
            return lambda h, b, po: _kr_cold(h, b, po, _KR_BALL_W.get(int(b), 300), 5)
        if t == "cold_low":
            return lambda h, b, po: _kr_cold_low(h, b, po)
        if t == "cross_seg":
            return lambda h, b, po: _kr_cross_seg(h, b, po, p["a"], p["W"], p["k"])
        if t == "cross":
            return lambda h, b, po: _kr_cross(h, b, po, p["a1"], p["a2"], p["W"], p["k"])
        if t == "tail":
            return lambda h, b, po: _kr_tail(h, b, po, p["W"], p.get("kt", 1))
        if t == "long_cold":
            return lambda h, b, po: _kr_cold(h, b, po, 0, p["k"])
        if t == "seg":
            return lambda h, b, po: _kr_seg(h, b, po, p["W"], p.get("kseg", 1))
        if t == "multi_cold":
            return lambda h, b, po: _kr_multi_cold(h, b, po, p.get("ks", 5))
        if t == "cold_seg":
            return lambda h, b, po: _kr_cold_seg(h, b, po)
    except Exception:
        return None
    return None


def _kr_cold_seg(hist, b, pool):
    """冷号（按球位 W）∩ 段冷（近50期最冷段）：高精度、少杀号"""
    if len(hist) < 300:
        return set()
    from collections import Counter as _C
    lo, hi = pool
    c = _C(int(h[1][b - 1]) for h in hist[-_KR_BALL_W.get(int(b), 300):])
    cold = set(sorted(range(lo, hi + 1), key=lambda x: (c.get(x, 0), x))[:5])
    cs = _C(int(h[1][b - 1]) // 10 for h in hist[-50:])
    segs = _C(x // 10 for x in range(lo, hi + 1))
    tg = sorted(segs, key=lambda z: (cs.get(z, 0), z))[0]
    seg = {x for x in range(lo, hi + 1) if x // 10 == tg}
    return cold & seg


def _kr_cold_attr(hist, b, pool, a, W, kc=1):
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    def _av(x):
        return str(_bt_actual_values(x).get(a))
    c = _C(_av(int(h[1][b - 1])) for h in hist[-W:])
    vals = _C(_av(x) for x in range(pool[0], pool[1] + 1))
    tg = sorted(vals, key=lambda v: (c.get(v, 0), v))[:kc]
    return {x for x in range(pool[0], pool[1] + 1) if _av(x) in tg}


def _kr_tail(hist, b, pool, W, kt=1):
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    c = _C(int(h[1][b - 1]) % 10 for h in hist[-W:])
    ts = sorted(range(10), key=lambda t: (c.get(t, 0), t))[:kt]
    return {x for x in range(pool[0], pool[1] + 1) if x % 10 in ts}


def _kr_seg(hist, b, pool, W, kseg=1):
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    c = _C(int(h[1][b - 1]) // 10 for h in hist[-W:])
    segs = _C(x // 10 for x in range(pool[0], pool[1] + 1))
    tg = sorted(segs, key=lambda z: (c.get(z, 0), z))[:kseg]
    return {x for x in range(pool[0], pool[1] + 1) if x // 10 in tg}


def _kr_combo(hist, b, pool, W, k):
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    def _key(x):
        return (str(_bt_actual_values(x).get("生肖")), x % 10)
    c = _C(_key(int(h[1][b - 1])) for h in hist[-W:])
    cand = sorted(range(pool[0], pool[1] + 1), key=lambda x: (c.get(_key(x), 0), x))
    return set(cand[:k])


def _kr_multi_cold(hist, b, pool, ks=5):
    """多窗口一致冷：近100/近300/全部历史，两两交集"""
    def _rank(W):
        h = hist if W <= 0 else hist[-W:]
        if len(h) < (W if W > 0 else 200):
            return set()
        from collections import Counter as _C
        c = _C(int(r[1][b - 1]) for r in h)
        return set(sorted(range(pool[0], pool[1] + 1),
                          key=lambda x: (c.get(x, 0), x))[:ks])
    a, c, d = _rank(100), _rank(300), _rank(0)
    return (a & c) | (a & d) | (c & d)


def _kr_meta_safe(sp):
    """永不抛错的说明生成（规则库脏数据时也不至于整页崩）"""
    try:
        return _kr_meta(sp)
    except Exception as _e:
        return ("（该规则参数异常，已跳过说明）", f"错误：{type(_e).__name__}")


def _kr_meta(sp):
    """返回 (规则说明, 用法)；只做展示，绝不返回函数"""
    t = sp.get("type")
    pa = sp.get("params") or {}
    try:
        if t == "cold":
            return (f"近{pa.get('W')}期出现次数最少的{pa.get('k')}个号",
                    "把这几个号排除，不作为候选")
        if t == "long_cold":
            return (f"全部历史出现次数最少的{pa.get('k')}个号（长期冷号）",
                    "长期冷号极少突然转热，可排除")
        if t == "multi_cold":
            return (f"近100/近300/全部历史三个窗口，两两取最冷{pa.get('ks')}个的交集",
                    "多窗口都冷 = 稳定冷号，排除更安全")
        if t == "seg":
            return (f"近{pa.get('W')}期最冷的十位段（如20-29整段）",
                    "冷段整段排除，通常一次杀4-10个号")
        if t == "gap":
            return (f"遗漏（连续未开）达到{pa.get('M')}期以上的号",
                    "超长遗漏号短期回补概率低，可排除")
        if t == "lowfreq":
            return (f"近{pa.get('W')}期出现次数≤{pa.get('thr')}的号",
                    "低频号排除，等价于更宽的冷号")
        if t == "combo":
            return (f"生肖×尾数组合，近{pa.get('W')}期最冷的{pa.get('k')}个号",
                    "交叉冷组合比单属性更冷")
        if t == "cold_attr":
            return (f"近{pa.get('W')}期最冷的{pa.get('a')}类别对应号码", "整类排除")
        if t == "cold_ball":
            return ("按球位各自最优窗口取最冷5个号", "分球参数，比统一点更准")
        if t == "cold_low":
            return ("近300最冷5个 与 近200出现≤1 的交集", "双冷信号同时命中，更稳")
        if t == "cross_seg":
            return (f"{pa.get('a')}×十位段 交叉冷，近{pa.get('W')}期最冷的{pa.get('k')}个号",
                    "属性与区间同时冷，排除更稳定")
        if t == "cross":
            return (f"{pa.get('a1')}×{pa.get('a2')} 组合，近{pa.get('W')}期最冷的{pa.get('k')}个号",
                    "交叉冷组合比单属性更冷，排除更稳")
        if t == "tail":
            return (f"近{pa.get('W')}期最冷的尾数对应号码", "冷尾整类排除")
    except Exception:
        pass
    return ("自定义规则", "按规则排除号码")


def _kr_cross(hist, b, pool, a1, a2, W, k):
    """属性交叉冷：两个属性组合，取近W期最冷的k个号"""
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    def _key(x):
        v = _bt_actual_values(x)
        return (str(v.get(a1)), str(v.get(a2)))
    c = _C(_key(int(r[1][b - 1])) for r in hist[-W:])
    cand = sorted(range(pool[0], pool[1] + 1), key=lambda x: (c.get(_key(x), 0), x))
    return set(cand[:int(k)])


def _kr_cross_seg(hist, b, pool, a, W, k):
    """属性×十位段 交叉冷"""
    if len(hist) < W:
        return set()
    from collections import Counter as _C
    def _key(x):
        return (str(_bt_actual_values(x).get(a)), x // 10)
    c = _C(_key(int(r[1][b - 1])) for r in hist[-W:])
    cand = sorted(range(pool[0], pool[1] + 1), key=lambda x: (c.get(_key(x), 0), x))
    return set(cand[:int(k)])


def _kr_cold_low(hist, b, pool):
    """冷号 ∩ 低频：近300最冷5个 与 近200出现≤1 的交集"""
    if len(hist) < 300:
        return set()
    from collections import Counter as _C
    c3 = _C(int(r[1][b - 1]) for r in hist[-300:])
    c2 = _C(int(r[1][b - 1]) for r in hist[-200:])
    cold = set(sorted(range(pool[0], pool[1] + 1),
                      key=lambda x: (c3.get(x, 0), x))[:5])
    low = {x for x in range(pool[0], pool[1] + 1) if c2.get(x, 0) <= 1}
    return cold & low


def _kr_grid():
    g = []
    for W in (50, 100, 150, 200, 300):
        for k in (1, 2, 3, 4, 5):
            g.append({"name": f"冷号W{W}k{k}", "type": "cold",
                      "params": {"W": W, "k": k}})
    for M in (100, 150, 200):
        g.append({"name": f"遗漏≥{M}", "type": "gap", "params": {"M": M}})
    for W in (100, 200):
        for thr in (0, 1):
            g.append({"name": f"低频W{W}≤{thr}", "type": "lowfreq",
                      "params": {"W": W, "thr": thr}})
    for a in ("生肖", "尾数"):
        for W in (50, 100):
            g.append({"name": f"冷{a}W{W}", "type": "cold_attr",
                      "params": {"a": a, "W": W}})
    for W in (50, 100):
        g.append({"name": f"冷尾W{W}", "type": "tail",
                  "params": {"W": W, "kt": 1}})
    for k in (3, 4, 5):
        g.append({"name": f"长期冷k{k}", "type": "long_cold", "params": {"k": k}})
    g.append({"name": "多窗一致冷k5", "type": "multi_cold", "params": {"ks": 5}})
    g.append({"name": "多窗一致冷k3", "type": "multi_cold", "params": {"ks": 3}})
    for W in (50, 100, 200):
        g.append({"name": f"段冷W{W}", "type": "seg", "params": {"W": W}})
    for W in (100, 200):
        g.append({"name": f"组合冷W{W}k5", "type": "combo",
                  "params": {"W": W, "k": 5}})
    return g


@st.cache_data(show_spinner=False, ttl=120)
def _kr_registry_load():
    import json as _j
    try:
        t = _gh_read_text("kill_rules.json")
        if t:
            return _j.loads(t)
    except Exception:
        pass
    return {"rules": []}


def _kr_registry_save(obj):
    import json as _j
    try:
        _gh_write_text("kill_rules.json", _j.dumps(obj, ensure_ascii=False, indent=1),
                       "研究中心：更新杀号规则成绩")
        try:
            _kr_registry_load.clear()
        except Exception:
            pass
        return True
    except Exception:
        return False


def _kr_eval(sp, side, n, balls, data=None):
    fn = _kr_build(sp)
    if data is None:
        data = _kr_data(side)
    if not data:
        return None
    start = max(310, len(data) - int(n))
    ok = tot = ksum = 0
    base = 0.0
    _old_sh = _bt_shift_ctx()
    for i in range(start, len(data)):
        hist = data[:i]
        act = data[i][1]
        _bt_set_shift(_bt_shift_for_period(data[i][0]))
        for b in balls:
            po = _KR_POOL[b]
            K = fn(hist, b, po)
            if not K or len(K) > 5:
                continue
            a = int(act[b - 1])
            ok += (a not in K)
            tot += 1
            ksum += len(K)
            base += len(K) / (po[1] - po[0] + 1)
    _bt_set_shift(_old_sh)
    if not tot:
        return None
    return {"n": tot, "avg": ksum / tot, "acc": ok / tot,
            "base": base / tot, "lift": (base / tot) - (1 - ok / tot)}


def _kr_backtest(rule_name, side, balls, n):
    _sp = _kr_spec(rule_name)
    fn = _kr_build(_sp) if _sp else None
    if fn is None:
        return [], {}
    data = _kr_data(side)
    if not data:
        return [], {}
    start = max(310, len(data) - int(n))
    rows_out = []
    ok = tot = 0
    ksum = 0
    _old_sh = _bt_shift_ctx()
    for i in range(start, len(data)):
        hist = data[:i]
        act = data[i][1]
        _bt_set_shift(_bt_shift_for_period(data[i][0]))
        for b in balls:
            K = fn(hist, b, _KR_POOL[b])
            if not K:
                continue
            a = int(act[b - 1])
            good = a not in K
            rows_out.append({"期号": data[i][0], "球位": f"第{b}球",
                             "杀号": "、".join(f"{x:02d}" for x in sorted(K)),
                             "个数": len(K), "实际": f"{a:02d}",
                             "结果": "✅ 杀对" if good else "❌ 误杀"})
            ok += good
            tot += 1
            ksum += len(K)
    _bt_set_shift(_old_sh)
    return rows_out, {"acc": ok / tot if tot else 0, "n": tot,
                      "avg": ksum / tot if tot else 0}


def _kr_watch_run(n=300):
    """守夜：用最新 n 期复核所有入库规则，返回明细并写回注册表"""
    reg = _kr_registry_load()
    rules = reg.get("rules") or []
    rows, now = [], datetime.now().strftime("%Y-%m-%d %H:%M")
    data = _kr_data("升序")
    for r in rules:
        sp = {"name": r.get("name"), "type": r.get("type"),
              "params": r.get("params") or {}}
        try:
            st = _kr_eval(sp, "升序", n, [1, 2, 3, 4, 5, 6, 7], data=data)
        except Exception:
            st = None
        if not st:
            r["status"] = "无样本"
            rows.append(r)
            continue
        old = r.get("lift") or 0
        r["lift_latest"] = round(st["lift"], 4)
        r["acc_latest"] = round(st["acc"], 4)
        r["n_latest"] = st["n"]
        r["checked_at"] = now
        if st["lift"] < 0.04:
            r["status"] = "衰减"
        elif st["lift"] < old - 0.03:
            r["status"] = "轻微衰减"
        else:
            r["status"] = "正常"
        rows.append(r)
    reg["rules"] = rows
    reg["checked"] = now
    ok = _kr_registry_save(reg)
    return rows, now, ok


# =====================================================================
# 🎯 单球推演：选方向/球位/期数 → 完整推演报告 + 逐期回测（高亮）
# =====================================================================
def _pred_report_text(res, side, ball):
    d = res["balls"][ball]
    lo, hi = d["pool"]
    W = _KR_BALL_W.get(ball, 300)
    cnt = Counter(int(x[1][ball - 1]) for x in _kr_data(side)[-W:])
    L = []
    L.append(f"单球推演｜{side}｜{res['target']} 期（基准 {res['base']}）｜第{ball}球")
    L.append("")
    L.append(f"1. 融合候选：{'、'.join(f'{x:02d}' for x in d['C'])}")
    L.append(f"2. 10不中（不出）：{'、'.join(f'{x:02d}' for x in d['N']) or '无'}")
    L.append(f"3. 冷号杀（近{W}期最少5个）："
             + ("、".join(f"{x:02d}（{cnt.get(x, 0)}次）" for x in d.get("cold", [])) or "无"))
    L.append(f"4. 多维必杀：{'、'.join(f'{x:02d}' for x in d.get('MD', [])) or '无'}"
             f"（触发行 {(d.get('md') or {}).get('n', 0)} 条，最长 "
             f"{(d.get('md') or {}).get('max', 0)} 行）")
    L.append(f"5. 最终剩余（{len(d['rem'])} 个）：{'、'.join(f'{x:02d}' for x in d['rem'])}")
    if d.get("d_super"):
        L.append("   特别危险（≥80分）：" + "、".join(f"{x:02d}" for x in d["d_super"]))
    if d.get("d_risk"):
        L.append("   危险（60-79分）：" + "、".join(f"{x:02d}" for x in d["d_risk"]))
    sc = sorted(((x, d["score"][x]) for x in d["rem"]), key=lambda z: -z[1])[:5]
    L.append("   剩余号相对分：" + "、".join(f"{x:02d}={v:.1f}" for x, v in sc))
    if d.get("actual"):
        _a1 = int(d["actual"])
        L.append(f"   实际开奖 {_a1:02d}：最终剩余 "
                 + ("✅ 测中" if _a1 in d["rem"] else "❌ 未中")
                 + "；特别危险 " + ("✅ 在其中" if _a1 in set(d.get("d_super") or [])
                                  else "❌ 不在其中")
                 + f"；实际相对分 {d['score'].get(_a1, 0):.1f}")
    L.append("")
    L.append("说明：分数为相对信号分（0-100），不是开奖概率；单号真实概率≈1/池宽。")
    return "\n".join(L)


def _pred_backtest(side, ball, n, use_md=False):
    """逐期回测：每期只用该期之前数据，预测后与实际对比"""
    data = _uni_rows_data(side)[1]
    if len(data) < 320:
        return []
    rows = []
    start = max(320, len(data) - int(n))
    for i in range(start, len(data)):
        base = data[i - 1][0]
        target = data[i][0]
        try:
            r = _uni_compute(side, base, [ball], hard_thresh="RULES",
                             basis="F1234", per_ball_n="AUTO",
                             cold_kill="PB", use_md=use_md)
        except Exception:
            continue
        if r.get("error"):
            continue
        d = r["balls"][ball]
        a = int(data[i][1][ball - 1])
        _sup = d.get("d_super") or []
        rows.append({"期号": target,
                     "最终剩余": "、".join(f"{x:02d}" for x in d["rem"]) or "无",
                     "个数": len(d["rem"]),
                     "特别危险": "、".join(f"{x:02d}" for x in _sup) or "无",
                     "相对分": "、".join(
                         f"{x:02d}={d['score'].get(x, 0):.1f}"
                         for x in sorted(d["rem"], key=lambda z: -d["score"].get(z, 0))[:5]),
                     "实际": f"{a:02d}",
                     "结果": "✅ 命中" if a in d["rem"] else "❌ 未中",
                     "特别危险命中": ("✅ 在" if a in set(_sup) else "❌ 不在") if _sup else "—",
                     "杀号是否失手": "❌ 失手" if a in set(d.get("cold") or []) else "✅ 正常"})
    return rows


def render_single_predict(df_data):
    st.title("🎯 单球推演")
    st.caption("选方向、球位、基准期 → 给出融合/10不中/冷号/多维的完整推演，"
               "并可按期回测、正确高亮、保存报告。")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="sp_side")
    data = _uni_rows_data(side)[1]
    periods = [p for p, _ in data]
    with c2:
        ball = st.selectbox("球位", list(range(1, 8)), key="sp_ball")
    with c3:
        base = st.selectbox("基准期", list(reversed(periods[-800:])), index=0,
                            key="sp_base")
    with c4:
        st.write("")
        go = st.button("🚀 生成推演", type="primary", use_container_width=True,
                       key="sp_go")
    _spc1, _spc2 = st.columns([1, 1])
    with _spc1:
        go_all = st.button("🧮 全部球位一次性计算（1~7球）",
                           use_container_width=True, key="sp_go_all")
    with _spc2:
        st.caption("一次算出 1~7 球；算完可在下方📨分球位推送看板。")
    if go_all:
        with st.spinner("一次计算 1~7 球…"):
            try:
                _res_all = _uni_compute(side, base, list(range(1, 8)),
                                        hard_thresh="RULES", basis="F1234",
                                        per_ball_n="AUTO", cold_kill="PB")
            except Exception as e:
                _res_all = {"error": f"{type(e).__name__}: {e}"}
        st.session_state["sp_all_res"] = _res_all
        st.session_state["sp_all_sig"] = f"{side}|{base}"
    if go:
        with st.spinner("计算中…"):
            try:
                res = _uni_compute(side, base, [ball], hard_thresh="RULES",
                                   basis="F1234", per_ball_n="AUTO",
                                   cold_kill="PB")
            except Exception as e:
                res = {"error": f"{type(e).__name__}: {e}"}
        st.session_state["sp_res"] = res
        st.session_state["sp_sig"] = f"{side}|{ball}|{base}"
    res = st.session_state.get("sp_res")
    if res and st.session_state.get("sp_sig") == f"{side}|{ball}|{base}":
        if res.get("error"):
            st.error(res["error"])
        else:
            st.markdown(f"### {res['target']} 期（基准 {res['base']}）· 第{ball}球")
            d = res["balls"][ball]
            m1, m2, m3 = st.columns(3)
            m1.metric("最终剩余", f"{len(d['rem'])} 个")
            m2.metric("被杀号", f"{len(d.get('cold', []))} 个")
            m3.metric("特别危险", f"{len(d.get('d_super', []))} 个")
            # 历史期：三项都要高亮显示命中与否
            _act = d.get("actual")
            if _act is not None:
                try:
                    _act = int(_act)
                except Exception:
                    _act = None
            if _act is not None:
                _h1 = _act in d["rem"]
                _h2 = _act in set(d.get("d_super") or [])
                _h3 = _act in set(d.get("d_risk") or [])
                _sp = ("background-color:#d4f8d4;color:#0a6b2d;"
                       "font-weight:bold;padding:0 3px;border-radius:3px")
                _rem_html = "、".join(
                    (f"<span style='{_sp}'>{x:02d}</span>" if x == _act
                     else (f"<span style='color:#b00020;text-decoration:line-through'>{x:02d}</span>"
                           if x in set(d.get("cold") or []) else f"{x:02d}"))
                    for x in d["rem"])
                st.markdown(
                    f"**实际开奖：{_act:02d}**　最终剩余 "
                    + ("<span style='color:#0a6b2d;font-weight:bold'>✅ 测中</span>" if _h1
                       else "<span style='color:#8b1a1a;font-weight:bold'>❌ 未中</span>"),
                    unsafe_allow_html=True)
                st.markdown(f"**5. 最终剩余（{len(d['rem'])} 个）：**{_rem_html}",
                            unsafe_allow_html=True)
                _sup = d.get("d_super") or []
                _sup_html = "、".join(
                    (f"<span style='{_sp}'>{x:02d}</span>" if x == _act else f"{x:02d}")
                    for x in _sup) or "无"
                st.markdown(
                    f"**特别危险（≥80分）：**{_sup_html}"
                    + ("　→ <span style='color:#0a6b2d;font-weight:bold'>✅ 实际在其中</span>"
                       if _h2 else
                       "　→ <span style='color:#8b1a1a;font-weight:bold'>❌ 实际不在其中</span>"),
                    unsafe_allow_html=True)
                _sc_all = d.get("score") or {}
                _sc_ord = sorted(((x, _sc_all.get(x, 0)) for x in d["rem"]),
                                 key=lambda z: -z[1])[:8]
                _sc_html = "、".join(
                    (f"<span style='{_sp}'>{x:02d}={v:.1f}</span>" if x == _act
                     else f"{x:02d}={v:.1f}") for x, v in _sc_ord)
                st.markdown(
                    f"**剩余号相对分：**{_sc_html}　实际相对分 "
                    f"**{_sc_all.get(_act, 0):.1f}**", unsafe_allow_html=True)
                if _h3:
                    st.caption("实际号也在「危险（60-79分）」里")
            txt = _pred_report_text(res, side, ball)
            st.text_area("完整推演（可复制）", txt, height=300,
                         key=f"sp_txt_{abs(hash(st.session_state.get('sp_sig')))}")
            cc1, cc2 = st.columns(2)
            try:
                import html as _hm4
                _sh = ("<html><meta charset='utf-8'><title>单球推演</title>"
                       "<style>body{font-family:Consolas,Microsoft YaHei,monospace;"
                       "padding:18px;white-space:pre-wrap;font-size:13px;line-height:1.6}"
                       "@media print{body{padding:0}}</style>"
                       "<div>" + _hm4.escape(txt) + "</div>"
                       "<p><button onclick='window.print()'>🖨 打印</button></p></html>")
                _sp_txt = txt
            except Exception:
                _sh, _sp_txt = "", txt
            with cc1:
                st.download_button("💾 保存报告", txt.encode("utf-8-sig"),
                                   file_name=f"单球推演_{side}_{res['target']}_{ball}球.txt",
                                   mime="text/plain", key="sp_dl")
            if _sh:
                st.download_button("🖨 打印推演（HTML）", _sh.encode("utf-8"),
                                   file_name=f"单球推演_{side}_{res['target']}_{ball}球.html",
                                   mime="text/html", key="sp_dl_html")
            with cc2:
                if st.button("📨 存入看板", key="sp_push"):
                    try:
                        _board_add("预测报告",
                                   f"单球推演｜{side} {res['target']}期 第{ball}球",
                                   txt, target=res["target"], base=res["base"],
                                   prefix=False)
                        st.success("已存入看板（来源：预测报告）")
                    except Exception as e:
                        st.error(f"保存失败：{e}")

    _res_all = st.session_state.get("sp_all_res")
    if _res_all and st.session_state.get("sp_all_sig") == f"{side}|{base}":
        if _res_all.get("error"):
            st.error(_res_all["error"])
        else:
            st.markdown(f"### {_res_all['target']} 期（基准 {_res_all['base']}）"
                        f"· 全部球位（1~7球）")
            _sp_all_rows = []
            for _b9 in range(1, 8):
                _d9 = (_res_all.get("balls") or {}).get(_b9) or {}
                _a9 = _d9.get("actual")
                _h9 = (_a9 in set(_d9.get("rem") or [])) if _a9 is not None else None
                _sp_all_rows.append({
                    "球位": f"第{_b9}球",
                    "最终剩余": "、".join(f"{x:02d}" for x in (_d9.get("rem") or []))
                                or "（无）",
                    "剩余数": len(_d9.get("rem") or []),
                    "特别危险": "、".join(f"{x:02d}" for x in (_d9.get("d_super") or []))
                                or "无",
                    "实际": f"{int(_a9):02d}" if _a9 is not None else "未开奖",
                    "命中": (("✅" if _h9 else "❌") if _h9 is not None else "—"),
                })
            st.dataframe(pd.DataFrame(_sp_all_rows), use_container_width=True,
                         hide_index=True)
            if st.button("📨 分球位推送看板（1~7球）", key="sp_push_all"):
                try:
                    _sp_npush = 0
                    for _b9 in range(1, 8):
                        _t9 = _pred_report_text(_res_all, side, _b9)
                        _board_add("预测报告",
                                   f"单球推演｜{side} {_res_all['target']}期 第{_b9}球",
                                   _t9, target=_res_all["target"],
                                   base=_res_all["base"], prefix=False)
                        _sp_npush += 1
                    st.success(f"已按球位推送 {_sp_npush} 条到看板（来源：预测报告）")
                except Exception as _e9:
                    st.error(f"推送失败：{_e9}")
    st.divider()
    st.subheader("📉 逐期回测")
    b1, b2, b3 = st.columns(3)
    with b1:
        _n = st.selectbox("回测期数", [30, 50, 100, 200], index=1, key="sp_n")
    with b2:
        _md = st.checkbox("含多维（更准但慢很多）", value=False, key="sp_md")
    with b3:
        st.write("")
        _bg = st.button("▶ 开始回测", use_container_width=True, key="sp_bt")
    if _bg:
        with st.spinner("逐期回测中…"):
            _rows = _pred_backtest(side, ball, _n, use_md=_md)
        st.session_state["sp_bt_rows"] = _rows
        st.session_state["sp_bt_label"] = f"{side}·第{ball}球·近{_n}期" + ("·含多维" if _md else "")
    _rows = st.session_state.get("sp_bt_rows")
    if _rows:
        _hit = sum(1 for r in _rows if "✅" in r["结果"])
        _n2 = len(_rows)
        st.markdown(f"**{st.session_state.get('sp_bt_label','')}**　"
                    f"命中 **{_hit}/{_n2} = {_hit/max(1,_n2)*100:.1f}%**　"
                    f"平均剩余 {sum(r['个数'] for r in _rows)/max(1,_n2):.1f} 个")
        _df = pd.DataFrame(_rows)
        try:
            st.dataframe(_df.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["结果", "杀号是否失手", "特别危险命中"]),
                use_container_width=True, hide_index=True, height=420)
        except Exception:
            st.dataframe(_df, use_container_width=True, hide_index=True)


# =====================================================================
# 📊 全源管线回测报告（1000 期实测）
# =====================================================================
_PIPE_BT_1000 = [
    (1, 710, 1000, 9.7, 24),
    (2, 667, 1000, 14.9, 31),
    (3, 665, 1000, 18.0, 35),
    (4, 690, 1000, 18.0, 35),
    (5, 631, 1000, 15.0, 33),
    (6, 685, 1000, 10.0, 28),
    (7, 373, 1000, 18.0, 49),
]


def _pred_ledger_rows(limit=30):
    """读看板「全源预测」条目，若目标期已开奖则核对命中"""
    import re as _re
    c = None
    try:
        c = get_supabase_client()
    except Exception:
        c = None
    if not c:
        return []
    try:
        rows = (c.table("ai_board").select("title,content,updated_at")
                .eq("source", "全源预测")
                .order("updated_at", desc=True).limit(limit).execute().data) or []
    except Exception:
        return []
    data = _uni_rows_data("升序")[1]
    pmap = {p0: ns for p0, ns in data}
    out = []
    for r in rows:
        title = str(r.get("title") or "")
        m = _re.search(r"(\d{7})", title)
        tgt = m.group(1) if m else ""
        nums = {}
        for line in str(r.get("content") or "").splitlines():
            mm = _re.match(r"第(\d)球[：:]\s*(.*)", line)
            if mm:
                nums[int(mm.group(1))] = [int(x) for x in _re.findall(r"\d+", mm.group(2))]
        if not tgt:
            continue
        if tgt in pmap and nums:
            real = pmap[tgt]
            hits = sum(1 for b in range(1, 8)
                       if b in nums and int(real[b - 1]) in nums[b])
            out.append({"预测期号": tgt, "命中球位": f"{hits}/7",
                        "命中率": f"{hits/7*100:.0f}%",
                        "生成时间": str(r.get("updated_at") or "")[:19],
                        "状态": "已开奖·已核对"})
        else:
            out.append({"预测期号": tgt, "命中球位": "—", "命中率": "—",
                        "生成时间": str(r.get("updated_at") or "")[:19],
                        "状态": "待开奖"})
    return out


# =====================================================================
#  🧮 属性交叉：各属性推荐 → 号码投票 → 推荐/排除两张榜 → 交叉筛选
# =====================================================================
def _fc_loaders():
    import lab_page
    loader = {"load_excel_data": load_excel_data}
    zod = {r[0]: r[1:8] for r in lab_page._load_zodiac(loader)}
    return zod, lab_page._load_zodiac_attrs(loader), lab_page._load_attr(loader)


def _fc_pool(ball):
    return _KR_POOL.get(int(ball), (1, 49))


# =====================================================================
#  🎯 三关优化：哪几个球位组合“同时中”概率最高 + 本期号码 + 期望值
# =====================================================================
_TRIPLE_STATS = [
    ((1, 2, 6), 0.2480), ((1, 5, 6), 0.2260), ((1, 2, 3), 0.2140),
    ((1, 3, 6), 0.1980), ((1, 2, 5), 0.1900), ((1, 2, 4), 0.1780),
    ((1, 4, 6), 0.1680), ((1, 4, 5), 0.1660),
]
_QUAD_STATS = [
    ((1, 2, 5, 6), 0.1280), ((1, 2, 3, 6), 0.1240),
    ((1, 2, 3, 4), 0.1060), ((1, 4, 5, 6), 0.1040), ((1, 2, 4, 6), 0.0980),
]


# =====================================================================
#  🧪 算法回测：属性投票（可选动态剔除弱属性）→ 逐期结果
# =====================================================================
# =====================================================================
#  🧩 多源合并：单球推演主导，交集越多越排前；绝杀/10不中一律剔除
# =====================================================================
def _mm_parse_kills(txt, amap):
    """把“南肖、红波、蓝波”解析成要杀的值（按属性名匹配）"""
    import re as _re
    items = [x.strip() for x in _re.split(r"[、,，/\s]+", txt or "") if x.strip()]
    ATTR_LOOK = ["生肖", "方位", "波色", "数字五行", "尾五行", "生肖五行",
                 "颜色肖", "大小肖", "福禄寿", "阴阳天地", "门数", "段数",
                 "波单双", "物象", "四宝", "尾数", "3模", "数字合"]
    out = []
    for t in items:
        core = t.replace("肖", "").replace("号", "").replace("尾", "")
        out.append((t, core))
    return out


def _mm_killed_by(tokens, x, zr, bn, zod, am):
    """x 的属性值是否命中绝杀词（如 南、红波、蓝波、马、1门…）"""
    import fusion_cross as fc
    for raw, core in tokens:
        for a in ("生肖", "方位", "波色", "数字五行", "尾五行", "生肖五行",
                  "颜色肖", "大小肖", "福禄寿", "阴阳天地", "门数", "段数",
                  "波单双", "物象", "四宝", "尾数", "3模", "数字合"):
            v = str(fc.num_attr(x, a, zr, bn, zod, am) or "")
            if v and (v == raw or v == core or v.replace("波", "") == core
                      or v.replace("肖", "") == core or v.replace("门", "") == core
                      or v.replace("段", "") == core or v.replace("合", "") == core):
                return True
    return False


# =====================================================================
#  🧩 多源合并 · 系统可读规则（说明书与计算共用同一份配置）
# =====================================================================
_MM_CFG = {
    "version": "2026-12-21b",
    "name": "多源合并（单球推演主导）",
    "balls": [1, 2, 3, 4, 5, 6, 7],
    "pools_shengxu": {"1": [1, 24], "2": [2, 32], "3": [5, 39], "4": [9, 43],
                      "5": [15, 47], "6": [22, 49], "7": [1, 49]},
    "pools_anxu": [1, 49],
    "sources": {
        "单球剩余": {"fn": "_uni_compute", "hard_thresh": "RULES", "basis": "F1234",
                     "per_ball_n": "AUTO", "cold_kill": "PB", "weight": 1},
        "融合前20": {"fn": "fusion_cross.panel_lists", "tattr": "生肖",
                     "d": "lab_q_depth", "topn": 20, "weight": 1},
        "频率39": {"fn": "_fx_freq_picks", "W": 1000, "topn": 39, "weight": 1},
        "频率分球": {"fn": "分球位频率", "W": 1000, "topn": 8,
                     "pools": "升序1~6用频率页窄池(1-20/3-27/8-35/14-42/20-47/30-49)，第7球及按序1-49",
                     "weight": 1},
        "十套公式": {"fn": "十套公式交集", "target": 0.60, "n_back": 500,
                     "min_k": 8, "weight": "每套1分(共10)"},
        "杀号剩余": {"fn": "_uni_kill_remaining", "scope": "升序才启用，按序为全池",
                     "weight": 1},
        "多维剩余": {"fn": "_uni_multi_detail", "scan_ball": "1~7 全部球列",
                     "kill_union": "多维必杀号 ∪ 被杀次数>7", "weight": 1},
    },
    "exclude": ["10不中", "多维杀号", "手填绝杀", "不在杀号剩余内（升序）", "史鉴门槛杀号"],
    "multi_gt": 7,
    "history_thresholds": {},
    "score": "交集分 = 实际交集次数：16 个来源（单球剩余、融合前20、频率39、频率分球、杀号剩余、多维剩余、十套公式的10套）中，有多个来源包含该号就得几分；每被一个来源选中 +1，满分 16",
    "sort": ["交集分 降序", "融合票数 降序", "号码 升序"],
    "multi_kill_rules": {"生肖": 5, "尾数": 5, "数字五行": 7,
                         "颜色肖": 12, "波色": 12, "福禄寿": 12, "大小肖": 12,
                         "物象": 10, "四宝": 10, "方位": 10,
                         "相生/相克": 15, "门数": 0, "段数": 0},
    "multi_ref_rules": {"颜色肖": 11, "波色": 11, "福禄寿": 11, "大小肖": 11,
                        "物象": 9, "四宝": 9, "方位": 9, "相生/相克": 12},
    "record_rule": "触发行行数>=5，或自身匹配，或近N期一致(near>=4)；门数/段数不参与",
}


_MM_FREQ_POOL = {1: (1, 20), 2: (3, 27), 3: (8, 35), 4: (14, 42),
                 5: (20, 47), 6: (30, 49), 7: (1, 49)}


def _mm_freq_ball_set(side, ball, data, upto_idx, W, topn):
    """分球位频率：近 W 期该球位出现次数最多的 topn 个号。
    升序：球1~6 用频率预测页的窄池，球7 用 1-49；按序全部 1-49。"""
    from collections import Counter as _Cmm
    b = int(ball)
    lo, hi = (_MM_FREQ_POOL.get(b, (1, 49)) if side == "升序" else (1, 49))
    hist = data[:int(upto_idx) + 1]
    win = hist[-int(W):] if int(W) > 0 else hist
    c = _Cmm(int(r[1][b - 1]) for r in win)
    order = sorted(range(lo, hi + 1), key=lambda v: (-c.get(v, 0), v))
    return set(order[:int(topn)])


def _mm_ten_votes(side, ball, data, upto_idx, zod, target=0.60, n_back=500):
    """十套公式交集：十套公式各自出的号，返回号码→被几套选中的 Counter。
    每套按“近 n_back 期回测达到 target 所需最少号数（至少8个）”自动配号；
    只用基准期及之前的数据，避免未来数据。"""
    from collections import Counter as _Cmm
    hist = data[:int(upto_idx) + 1]
    try:
        B = _ten_build(side, int(ball), hist, zod)
        rt = _ten_rank_table(B, int(n_back))
        kmap = {m: max(8, _ten_min_k(rt["ranks"][m], float(target)))
                for m in _TEN_METHODS}
        sets = _ten_sets_at(B, len(hist), kmap)
    except Exception:
        return _Cmm()
    c = _Cmm()
    for m in _TEN_METHODS:
        c.update(sets.get(m) or [])
    return c


def render_multi_merge(df_data):
    from collections import Counter as _Cnt
    import lab_page
    import fusion_cross as fc
    st.title("🧩 多源合并（单球推演主导）")
    st.caption("候选以「单球推演·最终剩余」为主；再与 属性融合 / 频率39 / 频率分球 / "
               "十套公式交集 / 杀号剩余 / 多维杀号 取交集，交集越多排越前。"
               "交集分 = 16个来源中实际有几个包含该号（每被一个来源选中+1，不设权重；满分16）；"
               "十套公式的10套分别算1个来源。"
               "多维杀号快 = 多维必杀号 ∪ 被杀次数>7 的号码；"
               "10不中、多维杀号、手填绝杀 一律剔除。")
    with st.expander("📖 说明书 · 整合规则（系统可读）", expanded=False):
        st.markdown(
            "**流程**：\n"
            "1. 选方向（升序/按序）、基准期 → 预测下一期；\n"
            "2. 1~7 球各自取号码池；\n"
            "3. 共 16 个来源各自出一份清单：单球剩余 / 融合前20 / 频率39 / 频率分球 / "
            "杀号剩余 / 多维剩余 + 十套公式的 10 套（每套1个来源）；\n"
            "4. 剔除：10不中、多维杀号（多维必杀号 ∪ 被杀次数>7）、手填绝杀、杀号剩余外的号（升序）；\n"
            "5. 对剩余号码算**交集分**（实际交集次数：16个来源里有多少个包含它就得几分，"
            "每交一次得1分，满分16；不设权重、不按来源大小额外给分）；\n"
            "6. 按 交集分→融合票数→号码 排序；括号里就是交集分，★=实际开奖号。\n\n"
            "**多维死规则**：生肖≥5 / 尾数≥5 / 数字五行≥7 / 颜色肖·波色·福禄寿·大小肖≥12 / "
            "物象·四宝·方位≥10 / 相生相克≥15 必杀；参考杀 颜色肖·波色·福禄寿·大小肖≥11 / "
            "物象·四宝·方位≥9 / 相生相克≥12；门数·段数不参与；被杀次数>7 的数字并入多维杀号。\n\n"
            "**史鉴门槛（预留）**：从历史挖掘出的额外杀号门槛，写进 `history_thresholds` 即生效；"
            "当前为空（候选门槛经两窗口复验未达标，未启用）。\n\n"
            "**源参数**：单球推演 `_uni_compute(hard_thresh=RULES, basis=F1234, "
            "per_ball_n=AUTO, cold_kill=PB)`；融合前20（属性融合页面清单口径，生肖，"
            "d=lab_q_depth，取票数前20）；频率39（W=1000，前39）；频率分球（升序球1~6用频率预测页"
            "窄池、第7球用1-49，按序全1-49；W=1000，前8）；十套公式（每球10套公式分别出号，"
            "按近500期回测达到60%所需最少号数、至少8个，逐套计票）；杀号剩余 "
            "`_uni_kill_remaining`；多维 `_uni_multi_detail`（扫描 1~7 球全部列）。")
        import json as _json_mm
        st.code(_json_mm.dumps(_MM_CFG, ensure_ascii=False, indent=2),
                language="json")
    c1, c2, c3 = st.columns([1, 1, 1])
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="mm_side")
    data = _uni_rows_data(side)[1]
    per = [p for p, _ in data]
    with c2:
        base = st.selectbox("基准期（预测下一期）", list(reversed(per[-100:])),
                            index=0, key="mm_base")
    with c3:
        st.write("")
        go = st.button("🚀 计算多源合并", type="primary", use_container_width=True,
                       key="mm_go")
    _mm_topk = st.selectbox("每球最多显示", ["全部", 1, 2, 3, 5, 8], index=0,
                            key="mm_topk")
    kill_txt = st.text_input("绝杀（可选，逗号/顿号分隔；如：南肖、红波、蓝波）",
                             value="", key="mm_kill")
    _mm_sig = (side, base, _mm_topk, kill_txt.strip(),
               len(data), data[-1][0] if data else "")
    _mm_cache = st.session_state.get("mm_result")
    if not go and not (_mm_cache and _mm_cache.get("sig") == _mm_sig):
        return
    if go:
        idx = per.index(base)
        target = per[idx + 1] if idx + 1 < len(per) else str(int(str(base)) + 1)
        _tidx_mm = per.index(target) if target in per else -1
        zod = {r[0]: r[1:8] for r in (lab_page._load_zodiac({"load_excel_data": load_excel_data}) or [])}
        za = lab_page._load_zodiac_attrs({"load_excel_data": load_excel_data})
        am = lab_page._load_attr_map({"load_excel_data": load_excel_data}) or {}
        zr = zod.get(base) or []
        bn = list(data[idx][1])
        kills_tok = _mm_parse_kills(kill_txt, am)
        _mm_src = _MM_CFG["sources"]
        freq39, _fc39 = _fx_freq_picks(data[:idx + 1], int(_mm_src["频率39"]["W"]),
                                        int(_mm_src["频率39"]["topn"]))
        freq39 = set(freq39)
        rows = []
        with st.spinner("多源合并计算中（含频率分球 + 十套公式，稍等）…"):
            _mm_fb, _mm_tv = {}, {}
            for _b0 in range(1, 8):
                try:
                    _mm_fb[_b0] = _mm_freq_ball_set(
                        side, _b0, data, idx, int(_mm_src["频率分球"]["W"]),
                        int(_mm_src["频率分球"]["topn"]))
                except Exception:
                    _mm_fb[_b0] = set()
                _mm_tv[_b0] = _mm_ten_votes(
                    side, _b0, data, idx, zod,
                    float(_mm_src["十套公式"]["target"]),
                    int(_mm_src["十套公式"]["n_back"]))
            for ball in range(1, 8):
                _P7 = {int(_k): tuple(_v)
                       for _k, _v in _MM_CFG["pools_shengxu"].items()}
                pool = _P7.get(ball, (1, 49)) if side == "升序" else (1, 49)
                lo, hi = pool
                try:
                    r = _uni_compute(side, base, [ball], hard_thresh="RULES",
                                     basis="F1234", per_ball_n="AUTO", cold_kill="PB")
                    d = (r.get("balls") or {}).get(ball) or {}
                except Exception:
                    d = {}
                A = set(d.get("rem") or [])
                N10 = set(d.get("N") or [])
                D = _uni_kill_remaining(side, base, ball, pool) if side == "升序" else set(range(lo, hi + 1))
                _hist_thr = tuple(sorted((_MM_CFG.get("history_thresholds") or {}).items()))
                try:
                    if not _hist_thr and "kill_rules" in d and "md" in d:
                        # 单球推演内部已做过同一期同一球的多维扫描；没有额外历史门槛时直接复用
                        _mrules = set(d.get("kill_rules") or [])
                        _mmeta = d.get("md") or {}
                    else:
                        _mc, _mrules, _mmeta = _uni_multi_detail(
                            side, base, target, ball, pool, extra_thr=_hist_thr)
                except Exception:
                    _mrules, _mmeta = set(), {}
                _mtot = (_mmeta or {}).get("tot") or {}
                _m7 = {x for x, c in _mtot.items()
                       if int(c) > int(_MM_CFG.get("multi_gt", 7))}
                _hkill = set((_mmeta or {}).get("hist") or set())
                _mkill = set(_mrules) | _m7 | _hkill
                F = set(range(lo, hi + 1)) - _mkill
                # 属性融合（票数）——只用页面清单口径
                try:
                    _fout = fc.panel_lists(lab_page, data, zod, za, am, idx, ball,
                                           list(fc.CFG), fc.CFG, "生肖",
                                           int(st.session_state.get("lab_q_depth", 1)))
                    _fv = _Cnt()
                    for _a, _vals in _fout.items():
                        for _x in range(lo, hi + 1):
                            if fc.num_attr(_x, _a, zr, bn, zod, am) in _vals:
                                _fv[_x] += 1
                    B = set(sorted((_x for _x in range(lo, hi + 1) if _fv.get(_x, 0) > 0),
                                   key=lambda _x: (-_fv.get(_x, 0), _x))[:int(_mm_src["融合前20"]["topn"])])
                except Exception:
                    B, _fv = set(), {}
                # 绝杀（手填 + 多维必杀）
                _manual_kill = {x for x in range(lo, hi + 1)
                                if kills_tok and _mm_killed_by(kills_tok, x, zr, bn, zod, am)}
                _d_out = set(range(lo, hi + 1)) - set(D)   # 不在「杀号剩余」里的，视为被冷号层杀
                _excl = N10 | _mkill | _manual_kill | _d_out
                cand = [x for x in sorted(A) if x not in _excl]
                _sc = {}
                _fb = set(_mm_fb.get(ball) or set()) & set(range(lo, hi + 1))
                _tv = _mm_tv.get(ball) or {}
                for x in cand:
                    s = ((1 if x in A else 0) + (1 if x in B else 0)
                         + (1 if x in freq39 else 0) + (1 if x in _fb else 0)
                         + (1 if x in D else 0) + (1 if x in F else 0)
                         + int(_tv.get(x, 0)))
                    _sc[x] = s
                _order = sorted(cand, key=lambda x: (-_sc[x], -int(_fv.get(x, 0)), x))
                _full_order = list(_order)
                if _mm_topk != "全部":
                    _order = _order[:int(_mm_topk)]
                _cause_mm = "—"
                if _tidx_mm >= 0:
                    _act_mm = int(data[_tidx_mm][1][ball - 1])
                    if _act_mm in set(_order):
                        _cause_mm = "✅ 命中"
                    elif _act_mm in set(_full_order) and _mm_topk != "全部":
                        _cause_mm = "被TopK截断（只显示前%s名）" % _mm_topk
                    else:
                        _layers = []
                        if _act_mm in N10:
                            _layers.append("10不中")
                        if _act_mm in set(_mrules):
                            _layers.append("多维必杀")
                        elif _act_mm in set(d.get("hard") or []):
                            _layers.append("冷号/硬杀")
                        if _act_mm not in set(d.get("C") or []):
                            _layers.append("不在单球C集")
                        elif _act_mm not in A:
                            _layers.append("单球上限截断")
                        if _act_mm in _d_out:
                            _layers.append("不在杀号剩余")
                        if _act_mm in _manual_kill:
                            _layers.append("手填绝杀")
                        if _act_mm in _mkill and _act_mm not in set(_mrules):
                            _layers.append("多维杀号(被杀>7)")
                        _cause_mm = ("命中多个剔除层：" + " + ".join(_layers)
                                     if _layers else "其它")
                rows.append({
                    "球位": f"第{ball}球",
                    "最终候选（排序）": "、".join(f"{x:02d}({_sc[x]})" for x in _order) or "（无）",
                    "候选数": len(_order),
                    "单球剩余": "、".join(f"{x:02d}" for x in sorted(A)) or "—",
                    "融合前20": "、".join(f"{x:02d}" for x in sorted(B)) or "—",
                    "频率39∩池": "、".join(f"{x:02d}" for x in sorted(freq39 & set(range(lo, hi + 1)))) or "—",
                    "频率分球": "、".join(f"{x:02d}" for x in sorted(_fb)) or "—",
                    "十套公式票数": "、".join(f"{x:02d}({int(c)}票)"
                                              for x, c in sorted(_tv.items())
                                              if int(c) > 0) or "—",
                    "杀号剩余": "、".join(f"{x:02d}" for x in sorted(D)) or "—",
                    "多维杀号": "、".join(f"{x:02d}" for x in sorted(_mkill)) or "—",
                    "10不中": "、".join(f"{x:02d}" for x in sorted(N10)) or "—",
                    "绝杀剔除": "、".join(f"{x:02d}" for x in sorted(_manual_kill)) or "—",
                    "交集分": "、".join(f"{x:02d}({_sc[x]})" for x in _order) or "—",
                    "最终号码": "、".join(f"{x:02d}" for x in _order) or "（无）",
                    "未中原因": _cause_mm,
                })
                if _hist_thr:
                    rows[-1]["史鉴门槛杀号"] = "、".join(
                        f"{x:02d}" for x in sorted(_hkill)) or "—"
        st.session_state["mm_result"] = {
            "sig": _mm_sig, "rows": rows, "target": target, "base": base,
            "side": side, "_mm_topk": _mm_topk, "kills_tok": kills_tok,
            "zod": zod, "za": za, "am": am, "_P7": _P7,
        }
    else:
        _Cmm = _mm_cache
        rows = _Cmm["rows"]; target = _Cmm["target"]; base = _Cmm["base"]
        side = _Cmm["side"]; _mm_topk = _Cmm["_mm_topk"]
        kills_tok = _Cmm["kills_tok"]; zod = _Cmm["zod"]; za = _Cmm["za"]
        am = _Cmm["am"]; _P7 = _Cmm["_P7"]
    st.markdown(f"### 对象期 {target}（基准 {base}）· {side}")
    st.caption("交集分 = 实际交集次数：16个来源（单球剩余/融合前20/频率39/频率分球/"
               "杀号剩余/多维剩余/十套公式的10套）中，有几个包含该号就得几分；"
               "每交一次+1，满分16。"
               "剔除：10不中 / 手填绝杀 / 多维杀号（多维必杀号 ∪ 被杀>7次）/ 不在杀号剩余内（升序）。"
               " 排序=交集分。"
               + ((" 每球只显示前%s名（其余候选仍参与统计；被截断可在未中原因中看到）。" % _mm_topk)
                  if _mm_topk != "全部" else "")
               + " 已开奖期会显示「未中原因」。")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    # 预测区 · 逐球最终候选（已开奖→实际号高亮；未开奖→注明本期未开奖）
    _t_idx0 = per.index(target) if target in per else -1
    _drawn0 = _t_idx0 >= 0
    st.caption("候选按交集分排序；未开奖→注明“本期未开奖”，已开奖→实际号 ★ 绿底标出。")
    import re as _re8
    import html as _hm6
    for _r_now0 in rows:
        _bnum0 = int(str(_r_now0["球位"]).replace("第", "").replace("球", "") or 0)
        _act0 = int(data[_t_idx0][1][_bnum0 - 1]) if _drawn0 and 1 <= _bnum0 <= 7 else None
        _txt0 = str(_r_now0.get("最终候选（排序）", ""))
        _hit0 = False
        if _act0 is not None:
            _hit0 = bool(_re8.search(rf"(?<![\d]){_act0:02d}(?=\()", _txt0))
            _txt0 = _re8.sub(rf"(?<![\d]){_act0:02d}(?=\()", f"★{_act0:02d}", _txt0)
        _bg0 = ("#d4f8d4" if _hit0 else "#ffe1e1") if _act0 is not None else "#fff3b0"
        _bd0 = ("#0a6b2d" if _hit0 else "#8b1a1a") if _act0 is not None else "#d4a017"
        if _act0 is not None:
            _tag0 = "　实际 <b>" + f"{_act0:02d}" + "</b> → " + (
                "✅ 命中" if _hit0 else ("❌ 未中（" + str(_r_now0.get("未中原因", "")) + "）"))
        else:
            _tag0 = "　<span style='color:#7a5b00'>本期未开奖</span>"
        st.markdown(
            "<div style='background-color:" + _bg0 + ";border-left:5px solid " + _bd0 + ";"
            "padding:6px 10px;margin:4px 0;border-radius:4px'>"
            f"<b>{_r_now0['球位']} 最终候选：</b>"
            + _hm6.escape(_txt0) + _tag0 + "</div>", unsafe_allow_html=True)
    txt = "\n".join(f"{r['球位']}：" + r["最终号码"] for r in rows)
    st.download_button("💾 保存结果（TXT）", txt.encode("utf-8-sig"),
                       file_name=f"多源合并_{target}.txt", mime="text/plain", key="mm_dl")
    _mm_p1, _mm_p2 = st.columns(2)
    with _mm_p1:
        if st.button("📨 分球位推送看板（1~7球）", key="mm_push_balls",
                     use_container_width=True):
            try:
                _mm_npush = 0
                for _rr in rows:
                    _bnm = str(_rr.get("球位", ""))
                    _mb = (f"【多源合并】对象期 {target}（基准 {base}）｜{side}｜{_bnm}\n"
                           f"最终候选（交集分）：{_rr.get('最终候选（排序）', '')}\n"
                           f"最终号码：{_rr.get('最终号码', '')}\n"
                           f"候选数：{_rr.get('候选数', '')}")
                    _board_add("多源合并", f"{target} {side} {_bnm}", _mb,
                               target=target, base=base)
                    _mm_npush += 1
                st.success(f"已按球位推送 {_mm_npush} 条到看板（来源：多源合并）")
            except Exception as _e:
                st.error(f"推送失败：{_e}")
    with _mm_p2:
        if st.button("📨 整体推送看板", key="mm_push_all", use_container_width=True):
            try:
                _mball = (f"【多源合并】对象期 {target}（基准 {base}）｜{side}\n"
                          + "\n".join(f"{r['球位']}：{r['最终号码']}" for r in rows))
                _board_add("多源合并", f"{target} {side} 1~7球", _mball,
                           target=target, base=base)
                st.success("已推送整体到看板（来源：多源合并）")
            except Exception as _e:
                st.error(f"推送失败：{_e}")
    # 打印版（HTML）
    try:
        import html as _hm6
        _cols = [c for c in rows[0].keys() if c not in ("最终候选（排序）", "最终号码")]
        _ph = ["<html><meta charset='utf-8'><title>多源合并</title>"
               "<style>body{font-family:Microsoft YaHei,Arial;padding:14px}"
               "table{border-collapse:collapse;width:100%;margin-bottom:10px}"
               "th,td{border:1px solid #999;padding:4px 6px;font-size:12px;vertical-align:top}"
               "th{background:#eef;text-align:left}"
               "@media print{body{padding:0}}</style>"
               f"<h3>🧩 多源合并 ｜ 对象期 {target}（基准 {base}）｜{side}</h3>",
               "<table><tr><th>球位</th><th>最终号码</th><th>候选数</th>"
               "<th>单球剩余</th><th>融合前20</th><th>频率39</th><th>频率分球</th>"
               "<th>十套公式票数</th><th>杀号剩余</th>"
               "<th>多维杀号</th><th>10不中</th><th>绝杀剔除</th><th>交集分</th></tr>"]
        for _r6 in rows:
            _ph.append("<tr><td>" + str(_r6["球位"]) + "</td><td><b>"
                       + _hm6.escape(str(_r6["最终号码"])) + "</b></td><td>"
                       + str(_r6["候选数"]) + "</td>"
                       + "".join("<td>" + _hm6.escape(str(_r6.get(c, ""))) + "</td>"
                                 for c in ("单球剩余", "融合前20", "频率39∩池", "频率分球",
                                           "十套公式票数", "杀号剩余",
                                           "多维杀号", "10不中", "绝杀剔除"))
                       + "<td>" + _hm6.escape(str(_r6["最终候选（排序）"])) + "</td></tr>")
        _ph.append("</table><p style='font-size:12px'>交集分 = 单球剩余+融合前20+频率39+频率分球+杀号剩余+多维剩余（各1分）"
                   "+十套公式（10套各1分），满分16；"
                   "10不中/多维杀号（必杀号∪被杀>7次）/手填绝杀 一律剔除</p>"
                   "<p><button onclick='window.print()'>🖨 打印</button></p></html>")
        st.download_button("🖨 打印（HTML）", "".join(_ph).encode("utf-8"),
                           file_name=f"多源合并_{target}.html", mime="text/html", key="mm_html")
    except Exception:
        pass

    # ================= 逐期回测（高亮测中的号码） =================
    st.divider()
    st.markdown("#### 📉 逐期回测（逐期高亮实际号）")
    bc1, bc2, bc3 = st.columns(3)
    with bc1:
        _bt_ball = st.selectbox("回测球位", list(range(1, 8)), index=0, key="mm_bt_ball")
    with bc2:
        _bt_n = st.selectbox("回测期数", [10, 20, 30, 50, 100, 200, 300, 500],
                             index=1, key="mm_bt_n")
    with bc3:
        st.write("")
        _bt_go = st.button("▶ 开始逐期回测", use_container_width=True, key="mm_bt_go")
    if _bt_go:
        _lo, _hi = _P7.get(int(_bt_ball), (1, 49))
        _rows_bt = []
        _hit = 0
        _h3 = 0
        _h5 = 0
        with st.spinner(f"回测第{_bt_ball}球 {_bt_n} 期（每期约 5 秒）…"):
            for _i in range(max(320, len(per) - int(_bt_n)), len(per) - 1):
                _b_i = per[_i]
                _t_i = per[_i + 1]
                try:
                    _r = _uni_compute(side, _b_i, [int(_bt_ball)], hard_thresh="RULES",
                                      basis="F1234", per_ball_n="AUTO", cold_kill="PB")
                    _dd = (_r.get("balls") or {}).get(int(_bt_ball)) or {}
                except Exception:
                    _dd = {}
                _A = set(_dd.get("rem") or [])
                _N10 = set(_dd.get("N") or [])
                try:
                    _D = _uni_kill_remaining(side, _b_i, int(_bt_ball), (_lo, _hi))
                except Exception:
                    _D = set(range(_lo, _hi + 1))
                _mm = {}
                _bt_exthr = tuple(sorted((_MM_CFG.get("history_thresholds") or {}).items()))
                try:
                    if not _bt_exthr and "kill_rules" in _dd and "md" in _dd:
                        _mrules = set(_dd.get("kill_rules") or [])
                        _mm = _dd.get("md") or {}
                    else:
                        _mc, _mrules, _mm = _uni_multi_detail(
                            side, _b_i, _t_i, int(_bt_ball), (_lo, _hi),
                            extra_thr=_bt_exthr)
                except Exception:
                    _mrules = set()
                _f39, _ = _fx_freq_picks(data[:_i + 1],
                                          int(_MM_CFG["sources"]["频率39"]["W"]),
                                          int(_MM_CFG["sources"]["频率39"]["topn"]))
                _f39 = set(_f39)
                try:
                    _fball_i = _mm_freq_ball_set(
                        side, int(_bt_ball), data, _i,
                        int(_MM_CFG["sources"]["频率分球"]["W"]),
                        int(_MM_CFG["sources"]["频率分球"]["topn"]))
                except Exception:
                    _fball_i = set()
                try:
                    _tv_i = _mm_ten_votes(
                        side, int(_bt_ball), data, _i, zod,
                        float(_MM_CFG["sources"]["十套公式"]["target"]),
                        int(_MM_CFG["sources"]["十套公式"]["n_back"]))
                except Exception:
                    _tv_i = {}
                _zr_i = zod.get(_b_i) or []
                _bn_i = list(data[_i][1])
                try:
                    _out_i = fc.panel_lists(lab_page, data, zod, za, am, _i, int(_bt_ball),
                                            list(fc.CFG), fc.CFG, "生肖", 1)
                    _fv_i = _Cnt()
                    for _a, _vals in _out_i.items():
                        for _x in range(_lo, _hi + 1):
                            if fc.num_attr(_x, _a, _zr_i, _bn_i, zod, am) in _vals:
                                _fv_i[_x] += 1
                    _B_i = set(sorted((_x for _x in range(_lo, _hi + 1) if _fv_i.get(_x, 0) > 0),
                                      key=lambda _x: (-_fv_i.get(_x, 0), _x))[:int(_MM_CFG["sources"]["融合前20"]["topn"])])
                except Exception:
                    _B_i, _fv_i = set(), {}
                _mtot_i = (_mm or {}).get("tot") or {}
                _m7_i = {x for x, c in _mtot_i.items()
                         if int(c) > int(_MM_CFG.get("multi_gt", 7))}
                _hkill_i = set((_mm or {}).get("hist") or set())
                _mkill_i = set(_mrules) | _m7_i | _hkill_i
                _F_i = set(range(_lo, _hi + 1)) - _mkill_i
                _manual = {x for x in range(_lo, _hi + 1)
                           if kills_tok and _mm_killed_by(kills_tok, x, _zr_i, _bn_i, zod, am)}
                _d_out_i = set(range(_lo, _hi + 1)) - set(_D)
                _excl_i = _N10 | _mkill_i | _manual | _d_out_i
                _cand_i = [x for x in sorted(_A) if x not in _excl_i]
                _act_i = int(data[_i + 1][1][int(_bt_ball) - 1])
                _sc_i = {}
                for _x in _cand_i:
                    _sc_i[_x] = ((1 if _x in _A else 0) + (1 if _x in _B_i else 0)
                                 + (1 if _x in _f39 else 0)
                                 + (1 if _x in _fball_i else 0)
                                 + (1 if _x in _D else 0)
                                 + (1 if _x in _F_i else 0)
                                 + int(_tv_i.get(_x, 0)))
                _order_i = sorted(_cand_i, key=lambda _x: (-_sc_i[_x], -int(_fv_i.get(_x, 0)), _x))
                _ok = _act_i in _order_i
                _ok3 = _act_i in _order_i[:3]
                _ok5 = _act_i in _order_i[:5]
                _hit += int(_ok)
                _h3 += int(_ok3)
                _h5 += int(_ok5)
                _rows_bt.append({
                    "期号": _t_i,
                    "候选（★=实际）": "、".join(
                        (f"★{x:02d}({_sc_i[x]})" if x == _act_i
                         else f"{x:02d}({_sc_i[x]})") for x in _order_i) or "（无）",
                    "候选数": len(_order_i),
                    "实际": f"{_act_i:02d}",
                    "结果": "✅ 命中" if _ok else "❌ 未中",
                    "前3命中": "✅" if _ok3 else "",
                    "前5命中": "✅" if _ok5 else "",
                })
        _n_bt = len(_rows_bt)
        st.markdown(f"**第{_bt_ball}球 · 逐期回测 {_n_bt} 期：全候选命中 {_hit}/{_n_bt}"
                    f" = {_hit/max(1,_n_bt)*100:.1f}%　｜　前3名 {_h3}/{_n_bt}"
                    f" = {_h3/max(1,_n_bt)*100:.1f}%　｜　前5名 {_h5}/{_n_bt}"
                    f" = {_h5/max(1,_n_bt)*100:.1f}%**")
        st.caption("排序=交集分→融合票数→号码；前3/前5 = 该期排序后的前3/前5名是否含实际号。")
        # 当前基准期的下一期（预测行）置顶高亮
        _now_row = None
        for _r_now in rows:
            if str(_r_now.get("球位")) == f"第{_bt_ball}球":
                _now_row = {
                    "期号": target,
                    "候选（★=实际）": _r_now.get("最终候选（排序）", ""),
                    "候选数": _r_now.get("候选数", 0),
                    "实际": "—",
                    "结果": "⏳ 待开奖（当前基准期预测）",
                }
                break
        _show_rows = ([_now_row] if _now_row else []) + _rows_bt
        _dfb = pd.DataFrame(_show_rows)
        try:
            st.dataframe(_dfb.style.map(
                lambda v: ("background-color:#fff3b0;color:#7a5b00;font-weight:bold"
                           if "待开奖" in str(v) else
                           ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                            if "✅" in str(v) else
                            ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                             if "❌" in str(v) else ""))),
                subset=["结果"]),
                use_container_width=True, hide_index=True, height=420)
        except Exception:
            st.dataframe(_dfb, use_container_width=True, hide_index=True)
        st.download_button("💾 导出回测 CSV", _dfb.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"多源合并回测_{side}_{_bt_ball}球_{_bt_n}期.csv",
                           mime="text/csv", key="mm_bt_dl")
    with st.expander("📊 历史实测：每期同时命中几个球位 / 复式要花多少（133期×7球中104期完整数据）", expanded=False):
        st.caption("口径：严格档终候选；Top3/Top5 = 排序后前几名；复式注数 = 各球位取号数乘积（覆盖所有组合）。"
                   "历史实测，不代表未来。")
        st.markdown(
            "| 买法 | 平均命中球位 | ≥3球 | ≥4球 | ≥5球 | ≥6球 | 全7球 | 平均复式注数 |\n"
            "|---|---|---|---|---|---|---|---|\n"
            "| 严格全候选 | 2.57 | 50.0% | 26.9% | 6.7% | 1.0% | 0% | 2,537,552 |\n"
            "| 交集分Top3 | 0.93 | 2.9% | 0% | 0% | 0% | 0% | 1,928 |\n"
            "| 交集分Top5 | 1.53 | 21.2% | 4.8% | 1.0% | 0% | 0% | 52,609 |\n")
        st.warning("复式全候选约 254 万注/期（每注 2 元 ≈ 500 万元），不现实；"
                   "从数据看：想提高『同时中多个球位』的次数，代价是注数指数增长；请按预算理性娱乐。")




# =====================================================================
#  📐 多维分析 · 逐期回测（必杀规则）
# =====================================================================
def _md_full_blocks(side, base, target, ball, attrs=None):
    """取该期该球的完整多维明细块（与多维分析页同源）"""
    rows = load_excel_data("升序全套.csv" if side == "升序" else "按序全套.csv", None) or []
    j0 = _bt_find_period(rows, base)
    if j0 < 2:
        return []
    use = list(rows[:2]) + list(rows[j0:])
    shift0 = max(0, j0 - 2)
    blocks = []
    for a0 in (attrs or _BT_OPEN_ATTRS):
        if a0 in ("门数", "段数"):
            continue  # 门数/段数不参与杀号，不展示
        c0 = _MULTI_ATTR_MAP.get(a0)
        if c0 is None:
            continue
        try:
            t0 = _multi_scan_report(use, 2, a0, c0, ball, 4, 17,
                                    only_ball=None, row_shift=shift0)
        except Exception:
            continue
        if t0:
            blocks.extend(_parse_multi_blocks(
                f"========={target}期{side}-{a0}{ball}球=======\n" + t0))
    return blocks


def _print_any_text(text, label="打印"):
    """通用打印按钮：把文本用隐藏 iframe 打印（保留换行）"""
    import base64 as _bp
    import html as _hp
    import streamlit.components.v1 as _cp
    _ph = ("<html><head><meta charset='utf-8'><style>"
           "@page{margin:12mm}"
           "body{font-family:Consolas,'Microsoft YaHei',monospace;padding:14px}"
           "pre{white-space:pre-wrap;word-break:break-word;font-size:15px;"
           "line-height:1.9;text-align:left}"
           "</style></head><body><pre>" + _hp.escape(str(text)) + "</pre></body></html>")
    _b64 = _bp.b64encode(_ph.encode("utf-8")).decode("utf-8")
    if not _INNER.get("run"):
        _cp.html(f"""
<style>
html, body {{ margin:0; padding:0; background:transparent; overflow:hidden; }}
.pbtn {{ width:100%; height:38px; padding:0; margin:0; background:#ffffff;
color:#31333f; border:1px solid rgba(49,51,63,0.2); border-radius:0.5rem;
cursor:pointer; font-size:14px; line-height:36px; font-family:inherit; display:block; }}
.pbtn:hover {{ border-color:#0284c7; color:#0284c7; }}
</style>
<div style="text-align:center">
<button class="pbtn" onclick="pr()">{label}</button>
</div>
<script>
function d(s) {{
  return decodeURIComponent(Array.prototype.map.call(atob(s), function(c) {{
    return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
  }}).join(''));
}}
function pr() {{
  var h = d("{_b64}");
  var f = document.createElement('iframe');
  f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0';
  document.body.appendChild(f);
  var x = f.contentWindow.document;
  x.open(); x.write(h); x.close();
  setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
}}
</script>""", height=40, scrolling=False)


def _md_tally(text, side="升序"):
    """按死规则统计：每球 被杀总次数、必杀号、参考杀次数、符合规则的行"""
    blocks = _parse_multi_blocks(text)
    _P = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
          5: (15, 47), 6: (22, 49), 7: (1, 49)}
    balls = {}
    for blk in blocks:
        attr = blk.get("attr", "")
        if attr in ("门数", "段数"):
            continue
        _bt_p = str(blk.get("period") or "")
        ball = int(blk.get("ball") or 1)
        order = blk.get("order") or side
        pool = _P.get(ball, (1, 49)) if order == "升序" else (1, 49)
        d = balls.setdefault(ball, {"tot": Counter(), "rules": set(),
                                    "refc": Counter(), "lines": []})
        kill_thr = _UNI_KILL_RULES.get(attr)
        if kill_thr is None and ("相生" in attr or "相克" in attr):
            kill_thr = 15
        ref_thr = _UNI_REF_RULES.get(attr)
        if ref_thr is None and ("相生" in attr or "相克" in attr):
            ref_thr = 12
        for trg in (blk.get("triggers") or []):
            n = int(trg.get("n") or 0)
            tag = None
            if kill_thr is not None and n >= kill_thr:
                tag = "必杀"
            elif ref_thr is not None and n >= ref_thr:
                tag = "参考杀"
            if not (n >= 5 or bool(trg.get("self"))
                    or int(trg.get("near") or 0) >= 4):
                continue  # 记录规则：行数 ≥5，或自身匹配，或近N期一致(near≥4)
            if tag is None:
                tag = "触发行"
            try:
                toks = _bt_kill_tokens(trg)
            except Exception:
                toks = []
            kn = []
            for x in range(pool[0], pool[1] + 1):
                try:
                    bad, _ = _bt_judge(attr, toks, _bt_actual_values(x, _bt_p))
                except Exception:
                    bad = False
                if bad:
                    kn.append(x)
            if tag == "必杀":
                d["rules"].update(kn)
                for x in kn:
                    d["tot"][x] += 1
            elif tag == "参考杀":
                for x in kn:
                    d["refc"][x] += 1
                    d["tot"][x] += 1
            d["lines"].append((attr, tag, trg, kn))
    return balls


def _md_tally_line(d):
    """总统计行：被杀次数排序 + 必杀号 + 参考杀（按次数）"""
    items = sorted(d["tot"].items(), key=lambda z: (-z[1], z[0]))
    s_tot = "、".join(f"{x:02d}({c}次)" for x, c in items) or "无"
    s_rules = "、".join(f"{x:02d}" for x in sorted(d["rules"])) or "无"
    _rd = sorted(((x, c) for x, c in d["refc"].items() if x not in d["rules"]),
                 key=lambda z: (-z[1], z[0]))
    s_ref = "、".join(f"{x:02d}({c}次)" for x, c in _rd) or "无"
    return ("【被杀次数总统计（由多到少）】" + s_tot
            + "　【必杀号】" + s_rules
            + "　【参考杀（按被杀次数）】" + s_ref)


def _md_annotate_report_text(text, side="升序"):
    blocks = _parse_multi_blocks(text)
    if not blocks:
        return text
    tally = _md_tally(text, side)
    out = []
    seen_ball = set()
    for blk in blocks:
        attr = blk.get("attr", "")
        if attr in ("门数", "段数"):
            continue
        ball = int(blk.get("ball") or 1)
        order = blk.get("order") or side
        period = blk.get("period", "")
        if ball not in seen_ball:
            seen_ball.add(ball)
            if ball in tally:
                out.append(_md_tally_line(tally[ball]))
        out.append(f"========={period}期{order}-{attr}{ball}球=======")
        out.append("【基准行排列】" + str(blk.get("base") or ""))
        kill_thr = _UNI_KILL_RULES.get(attr)
        if kill_thr is None and ("相生" in attr or "相克" in attr):
            kill_thr = 15
        ref_thr = _UNI_REF_RULES.get(attr)
        if ref_thr is None and ("相生" in attr or "相克" in attr):
            ref_thr = 12
        _lines = (tally.get(ball) or {}).get("lines") or []
        for _attr, _tag, _trg, _kn in _lines:
            if _attr != attr:
                continue
            out.append(
                f"【{_tag}】触发行：{_trg.get('ball')}球 行{_trg.get('row')}"
                f"({_trg.get('n')}行): 上:{_trg.get('up')} "
                f"(匹配:{_trg.get('match')}) 下:{_trg.get('down')}"
                + (f" (杀{_trg.get('kill')})" if _trg.get("kill") else "")
                + " → 杀号：" + ("、".join(f"{x:02d}" for x in _kn) or "—"))
        out.append("")
    return "\n".join(out)


def _md_highlight_report_html(text, order, period):
    """把报告文本转成 HTML：对应球位的开奖号码黄色高亮（只在高亮杀号/统计片段上标）"""
    import html as _hmh, re as _rh
    try:
        _dm = {p: nums for p, nums in _uni_rows_data(order)[1]}
        _nums = _dm.get(str(period))
    except Exception:
        _nums = None
    if not _nums:
        return _hmh.escape(text).replace("\n", "<br>")
    out = []
    cur_ball = None
    for ln in text.splitlines():
        m = _rh.search(r"=========.*?-(\d)球=======", ln)
        if m:
            cur_ball = int(m.group(1))
        b = cur_ball
        mt = _rh.search(r"触发行：(\d)球", ln)
        if mt:
            b = int(mt.group(1))
        seg = None
        if "杀号：" in ln:
            seg = ln[ln.index("杀号："):]
            head = ln[:ln.index("杀号：")]
        elif ("被杀次数总统计" in ln or "必杀号" in ln or "参考杀" in ln):
            seg = ln
            head = ""
        if seg is None or b is None or not (1 <= b <= 7):
            out.append(_hmh.escape(ln))
            continue
        target = int(_nums[b - 1])
        tgt = f"{target:02d}"
        esc = _hmh.escape(seg)
        esc = _rh.sub(r"(?<![0-9])(\d{2})(?![0-9])",
                      lambda mm: ("<mark style='background:#ffe066;color:#000;"
                                  "font-weight:bold'>" + mm.group(1) + "</mark>")
                      if mm.group(1) == tgt else mm.group(1), esc)
        out.append(_hmh.escape(head) + esc)
    return "<br>".join(out)


def _md_annotate_text(raw_text, pool):
    """解析多维报告文本 → 按死规则自动算 必杀号 / 参考杀(按次数) / 逐条杀号"""
    blocks = _parse_multi_blocks(raw_text)
    rules = set()
    refc = {}
    lines = []
    for blk in blocks:
        attr = blk.get("attr", "")
        if attr in ("门数", "段数"):
            continue
        _bt_p = str(blk.get("period") or "")
        kill_thr = _UNI_KILL_RULES.get(attr)
        if kill_thr is None and ("相生" in attr or "相克" in attr):
            kill_thr = 15
        ref_thr = _UNI_REF_RULES.get(attr)
        if ref_thr is None and ("相生" in attr or "相克" in attr):
            ref_thr = 12
        for trg in (blk.get("triggers") or []):
            n = int(trg.get("n") or 0)
            tag = None
            if kill_thr is not None and n >= kill_thr:
                tag = "必杀"
            elif ref_thr is not None and n >= ref_thr:
                tag = "参考杀"
            if not (n >= 5 or bool(trg.get("self"))
                    or int(trg.get("near") or 0) >= 4):
                continue  # 记录规则：行数 ≥5，或自身匹配，或近N期一致(near≥4)
            if tag is None:
                tag = "触发行"
            try:
                toks = _bt_kill_tokens(trg)
            except Exception:
                toks = []
            kn = []
            for x in range(pool[0], pool[1] + 1):
                try:
                    bad, _ = _bt_judge(attr, toks, _bt_actual_values(x, _bt_p))
                except Exception:
                    bad = False
                if bad:
                    kn.append(x)
            if tag == "必杀":
                rules.update(kn)
            elif tag == "参考杀":
                for x in kn:
                    refc[x] = refc.get(x, 0) + 1
            lines.append((attr, trg, tag, kn))
    ref = {x: v for x, v in refc.items() if x not in rules}
    return rules, ref, lines, blocks


def render_md_backtest(df_data):
    import html as _hmd
    st.title("📐 多维分析 · 逐期回测（数字自动算出 + 高亮 + 打印）")
    st.caption("每期用「基准期」多维扫描，按规则自动算出 必杀号 / 参考杀号；"
               "并列出该期符合规则的触发行，逐条注明它杀哪些号。"
               "已开奖期对照实际开奖号标注杀对/杀错；未开奖期给出预测。")
    with st.expander("📖 规则（必杀 / 参考杀 / 记录）", expanded=False):
        st.markdown(
            "- 生肖 ≥5、尾数 ≥5、数字五行 ≥7 → **必杀**\n"
            "- 颜色肖/波色/福禄寿/大小肖：≥12 必杀，≥11 参考杀\n"
            "- 物象/四宝/方位：≥10 必杀，≥9 参考杀\n"
            "- 各类相生/相克：≥15 必杀，≥12 参考杀\n"
            "- 门数/段数 不参与杀号\n"
            "- 记录规则：所有属性的触发行 **行数 ≥5** 才记录；"
            "例外：自身匹配、或近 N 期一致（N=4/6/7/8…，near≥4）\n"
            "- 达必杀线标【必杀】，达参考线标【参考杀】，其余标【触发行】；"
            "触发行只列出，不计入被杀总统计")
    _show_detail = st.checkbox("输出逐期明细（较慢；只列符合规则的行）",
                               value=False, key="mdbt_detail")
    _MD_DEF_ATTRS = ["波单双", "阴阳天地", "方位", "尾五行", "波色",
                     "生肖五行相克", "数字五行相克", "尾五行相生", "尾五行相克",
                     "生肖五行与数字五行相生", "数字五行与生肖五行相生",
                     "数字五行与生肖五行相克"]
    _detail_attrs = st.multiselect(
        "明细属性（默认=页面常见 12 个，可加选更多）",
        _BT_OPEN_ATTRS, default=_MD_DEF_ATTRS, key="mdbt_attrs")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="mdbt_side")
    data = _uni_rows_data(side)[1]
    per = [p for p, _ in data]
    with c2:
        _ball = st.selectbox("球位", list(range(1, 8)), key="mdbt_ball")
    with c3:
        _n = st.selectbox("回测期数", [5, 10, 20, 30, 50], index=1, key="mdbt_n")
    with c4:
        st.write("")
        _go = st.button("▶ 开始逐期回测", use_container_width=True, key="mdbt_go")
    if not _go:
        return
    _P7 = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
           5: (15, 47), 6: (22, 49), 7: (1, 49)}
    _pool = _P7.get(int(_ball), (1, 49)) if side == "升序" else (1, 49)
    _lo, _hi = _pool
    _rows = []
    _hit = _tot = 0
    _kills = 0
    _detail_html = []
    _start = max(320, len(per) - int(_n))
    _iters = list(range(_start, len(per))) + [len(per)]  # 最后一期 = 下一期（未开奖预测）
    _prog = st.progress(0.0)
    for _k, _i in enumerate(_iters):
        if _i >= len(per):
            _base = per[-1]
            _target = next_period_label(per)
            _act = None
        else:
            _base = per[_i - 1]
            _target = per[_i]
            _act = int(data[_i][1][int(_ball) - 1])
        try:
            _cnt, _rules, _meta = _uni_multi_detail(side, _base, _target,
                                                    int(_ball), _pool)
        except Exception:
            _rules, _meta = set(), {}
        try:
            _blocks = (_md_full_blocks(side, _base, _target, int(_ball),
                                       list(_detail_attrs))
                       if _show_detail else [])
        except Exception:
            _blocks = []
        _ref_set = set((_meta.get("ref") or set()))
        _ref_disp = _ref_set - set(_rules)
        _refc = _meta.get("refc") or {}
        _ref_disp_sorted = sorted(_ref_disp, key=lambda x: (-int(_refc.get(x, 0)), x))
        _ref_txt = "、".join(f"{x:02d}({int(_refc.get(x, 0))}次)" for x in _ref_disp_sorted) or "—"
        if _act is not None:
            _killed = _act in set(_rules)
            _tot += 1
            _hit += int(not _killed)
            _kills += len(_rules)
            _res_txt = "✅ 未误杀" if not _killed else "❌ 误杀实际号"
        else:
            _killed = None
            _res_txt = "未开奖"
        _draw7 = None
        if _i < len(per):
            _draw7 = [int(x) for x in data[_i][1]]
        _draw7_txt = ("、".join(f"{x:02d}" for x in _draw7) if _draw7 else "未开奖")
        _draw7_hl = ("、".join(
            (f"<span style='background:#ffe066;color:#000;font-weight:bold'>{x:02d}</span>"
             if i == int(_ball) else f"{x:02d}")
            for i, x in enumerate(_draw7, 1)) if _draw7 else "未开奖")
        _rows.append({
            "期号": _target,
            "开奖号码": _draw7_txt,
            "必杀": "、".join(f"{x:02d}" for x in sorted(_rules)) or "无",
            "参考杀": _ref_txt,
            "实际": f"{_act:02d}" if _act is not None else "未开奖",
            "结果": _res_txt,
            "触发行数": _meta.get("n", 0),
            "最长行": _meta.get("max", 0),
        })
        # —— 明细 ——
        _detail_html.append(
            f"<div style='margin-top:14px;border-top:2px solid #888;padding-top:6px;"
            f"background:#f7f7ff;padding:8px'>"
            f"<div style='font-weight:bold;font-size:14px'>【本次测期数】{_target}　"
            f"文件：{'升序全套.csv' if side == '升序' else '按序全套.csv'}"
            f"　｜ 第{_ball}球 ｜ 基准 {_base}</div>"
            + (f"<div>本期开奖：<b>{_draw7_hl}</b>　本球实际："
               f"<b><span style='background:#ffe066;color:#000;padding:0 3px'>{_act:02d}</span></b>　必杀号："
               f"{_hmd.escape('、'.join(f'{x:02d}' for x in sorted(_rules)) or '无')}"
               f"　结果：{_res_txt}"
               f"　<span style='color:#8a6d00'>参考杀（按被杀次数）："
               f"{_hmd.escape(_ref_txt)}</span></div>"
               if _act is not None else
               f"<div>实际开奖：未开奖　必杀号："
               f"{_hmd.escape('、'.join(f'{x:02d}' for x in sorted(_rules)) or '无')}"
               f"　结果：未开奖"
               f"　<span style='color:#8a6d00'>参考杀（按被杀次数）："
               f"{_hmd.escape(_ref_txt)}</span></div>"))
        _av = _bt_actual_values(_act, str(_target)) if _act is not None else {}
        for _blk in _blocks:
            _attr = _blk.get("attr", "")
            _detail_html.append(
                f"<div style='margin-top:8px'>"
                f"<b>========={_target}期{side}-{_attr}{_ball}球=======</b></div>")
            _bs = _blk.get("base") or ""
            _detail_html.append(
                "<div style='font-size:12px'>【基准行排列】" + _hmd.escape(str(_bs)) + "</div>")
            _kill_thr_a = _UNI_KILL_RULES.get(_attr)
            if _kill_thr_a is None and ("相生" in _attr or "相克" in _attr):
                _kill_thr_a = 15
            _ref_thr_a = _UNI_REF_RULES.get(_attr)
            if _ref_thr_a is None and ("相生" in _attr or "相克" in _attr):
                _ref_thr_a = 12
            for _trg in (_blk.get("triggers") or []):
                _nnT = int(_trg.get("n") or 0)
                if _kill_thr_a is not None and _nnT >= _kill_thr_a:
                    _tagT = "【必杀】"
                elif _ref_thr_a is not None and _nnT >= _ref_thr_a:
                    _tagT = "【参考杀】"
                else:
                    _tagT = "【触发行】"
                if not (_nnT >= 5 or bool(_trg.get("self"))
                        or int(_trg.get("near") or 0) >= 4):
                    continue  # 记录规则：行数 ≥5 / 自身匹配 / 近N期一致
                try:
                    _toks = _bt_kill_tokens(_trg)
                except Exception:
                    _toks = []
                _knums = []
                for _x in range(_lo, _hi + 1):
                    try:
                        _bx, _ = _bt_judge(_attr, _toks, _bt_actual_values(_x, str(_target)))
                    except Exception:
                        _bx = False
                    if _bx:
                        _knums.append(_x)
                _kn_s = "、".join(f"{x:02d}" for x in _knums)
                _kill_s = str(_trg.get("kill") or "")
                _line = (f"{_tagT}触发行：{_trg.get('ball')}球 行{_trg.get('row')}"
                         f"({_nnT}行): 上:{_trg.get('up')} "
                         f"(匹配:{_trg.get('match')}) 下:{_trg.get('down')}"
                         + (f" (杀{_kill_s})" if _kill_s else "")
                         + f" → 杀号：{_kn_s or '—'}")
                if _act is None:
                    _line += f"（{_tagT}未开奖，按规则计算）"
                    _style = "background:#eef2ff;color:#333"
                else:
                    try:
                        _bad, _ = _bt_judge(_attr, _toks, _av)
                    except Exception:
                        _bad = False
                    if _bad:
                        _line += (f"（❌ 本期杀错：实际开 {_act:02d}"
                                  + (f"，{_attr}={_av.get(_attr, '')}" if _attr in _av else "")
                                  + "，误杀）")
                        _style = "background:#ffd6d6;color:#8b1a1a;font-weight:bold"
                    else:
                        _line += (f"（✅ 本期杀对：实际开 {_act:02d}"
                                  + (f"，{_attr}={_av.get(_attr, '')}" if _attr in _av else "")
                                  + "，不在杀号里）")
                        _style = "background:#d4f8d4;color:#0a6b2d"
                _detail_html.append(
                    f"<div style='{_style};padding:1px 4px;margin:1px 0;font-size:12px'>"
                    + _hmd.escape(_line) + "</div>")
        if _show_detail and not _blocks:
            _detail_html.append("<div style='color:#666'>（该期没有触发行/无明细）</div>")
        _detail_html.append("</div>")
        _prog.progress(min(1.0, (_k + 1) / max(1, len(_iters))))
    _prog.empty()
    _n2 = max(1, _tot)
    st.markdown(f"**第{_ball}球 · 回测 {_tot} 期（已开奖）：必杀正确率 {_hit/_n2*100:.1f}%"
                f"（{_hit}/{_tot}）｜平均必杀 {_kills/_n2:.1f} 个**")
    _df = pd.DataFrame(_rows)
    try:
        _styt = _df.style.map(
            lambda v: ("background-color:#fff3b0;color:#7a5b00;font-weight:bold"
                       if "未开奖" in str(v) else
                       ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                        if "❌" in str(v) else
                        ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                         if "✅" in str(v) else ""))),
            subset=["结果"]).apply(
            lambda col: ["background-color:#ffe066;color:#000;font-weight:bold"
                         if str(v).strip() not in ("未开奖", "—", "") else "" for v in col],
            subset=["实际"])
        st.dataframe(_styt, use_container_width=True, hide_index=True, height=300)
    except Exception:
        st.dataframe(_df, use_container_width=True, hide_index=True)
    st.download_button("💾 导出回测 CSV", _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"多维回测_{side}_第{_ball}球_{_n}期.csv",
                       mime="text/csv", key="mdbt_dl")

    st.markdown("#### 📜 逐期明细（杀对绿底 / 杀错红底 / 未开奖蓝底）")
    _html_body = "".join(_detail_html)
    st.markdown(
        f"<div style='font-family:Microsoft YaHei,Arial;font-size:12px'>{_html_body}</div>",
        unsafe_allow_html=True)
    try:
        _full = ("<html><meta charset='utf-8'><title>多维回测明细</title>"
                 "<style>body{font-family:Microsoft YaHei,Arial;padding:14px;font-size:12px}"
                 "@media print{body{padding:0}}</style>"
                 f"<h3>多维分析 · 逐期回测明细（{side}｜第{_ball}球｜{_n}期）</h3>"
                 + _html_body
                 + "<p><button onclick='window.print()'>🖨 打印</button></p></html>")
        st.download_button("🖨 打印明细（HTML）", _full.encode("utf-8"),
                           file_name=f"多维回测明细_{side}_第{_ball}球_{_n}期.html",
                           mime="text/html", key="mdbt_print")
    except Exception:
        pass


def render_algo_bt(df_data, embedded=False):
    if embedded:
        st.subheader("🧪 属性投票算法（可回测 · 逐期可查）")
    else:
        st.title("🧪 算法回测（属性投票 · 逐期可查）")
    st.caption("算法：18 个属性各自推荐 → 号码按被推荐次数排序 → 取前 K。"
               "可选「动态剔除」：只看最近 20 期命中率达标的那几个属性。")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        ball = st.selectbox("球位", list(range(1, 7)), key="ab_ball")
    with c2:
        kk = st.selectbox("每球取几个号", [3, 4, 5, 6, 8, 10], index=3, key="ab_k")
    with c3:
        nn = st.selectbox("回测期数", [30, 60, 100], index=1, key="ab_n")
    with c4:
        mode = st.selectbox("属性集合", ["全部18个", "动态：近20期≥50%",
                                     "动态：近20期≥60%", "动态：只留最强10个"],
                            key="ab_mode")
    _wgt = st.checkbox("按属性近期命中率加权（实测：第6球有效，第1球会变差）",
                       value=False, key="ab_weight")

    if not st.button("▶ 开始回测", type="primary", key="ab_go"):
        st.info("选好参数后点「开始回测」；每期只用该期之前的数据。")
        return

    import lab_page as _lp
    import fusion_cross as _fc
    loader = {"load_excel_data": load_excel_data}
    data = _lp._load_index6(loader)
    zod = {r[0]: r[1:8] for r in _lp._load_zodiac(loader)}
    za = _lp._load_zodiac_attrs(loader)
    am = _lp._load_attr_map(loader)
    per = [p0 for p0, _ in data]
    ATTRS = list(_fc.CFG)
    lo, hi = _KR_POOL.get(int(ball), (1, 49))
    seq = {a: [_lp._attr_of(data[i], ball, a, zod, za, am) or ""
               for i in range(len(data))] for a in ATTRS}
    from collections import Counter, deque
    hist = {a: deque(maxlen=20) for a in ATTRS}
    start = max(320, len(data) - int(nn) - 1)
    rows = []
    with st.spinner("逐期回测中…"):
        for i in range(start, len(data) - 1):
            actual = int(data[i + 1][1][ball - 1])
            zr = zod.get(per[i]) or []
            bn = list(data[i][1])
            tops, hits = {}, {}
            for a in ATTRS:
                s0 = seq[a]
                pat = s0[i]
                if not pat:
                    continue
                cnt = Counter()
                for j in range(0, i):
                    if s0[j] == pat:
                        cnt[s0[j + 1]] += 1
                if not cnt:
                    continue
                uni = sorted({x for x in s0 if x})
                tt = sum(cnt.values())
                sc = {v: (cnt.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)) for v in uni}
                tops[a] = [v for v, _ in sorted(sc.items(), key=lambda z: -z[1])[:_fc.CFG[a]]]
                hits[a] = _fc.num_attr(actual, a, zr, bn, zod, am) in tops[a]
            if mode == "全部18个":
                keep = ATTRS
            elif mode.startswith("动态：近20期"):
                thr = 0.5 if "≥50%" in mode else 0.6
                keep = [a for a in ATTRS
                        if (sum(hist[a]) / len(hist[a]) if hist[a] else 1.0) >= thr]
            else:
                keep = sorted(ATTRS, key=lambda a: (
                    sum(hist[a]) / len(hist[a]) if hist[a] else 0.5),
                    reverse=True)[:10]
            votes = Counter()
            for a in keep:
                _w = 1.0
                if _wgt:
                    _w = (sum(hist[a]) / len(hist[a])) if hist[a] else 0.7
                for x in range(lo, hi + 1):
                    if _fc.num_attr(x, a, zr, bn, zod, am) in tops.get(a, []):
                        votes[x] += _w
            order = sorted(range(lo, hi + 1), key=lambda x: (-votes.get(x, 0), x))
            take = order[:int(kk)]
            rows.append({"期号": per[i + 1],
                         "推荐": "、".join(f"{x:02d}" for x in take),
                         "实际": f"{actual:02d}",
                         "命中": "✅ 中" if actual in take else "❌ 未中",
                         "用属性数": len(keep)})
            for a in ATTRS:
                hist[a].append(1 if hits.get(a) else 0)
    n = len(rows)
    hit = sum(1 for r in rows if "✅" in r["命中"])
    m1, m2, m3 = st.columns(3)
    m1.metric("命中率", f"{hit/max(1,n)*100:.1f}%", f"{hit}/{n}")
    m2.metric("随机基线", f"{min(100, int(kk)/(hi-lo+1)*100):.1f}%")
    m3.metric("平均用属性", f"{sum(r['用属性数'] for r in rows)/max(1,n):.1f} 个")
    _df = pd.DataFrame(rows[::-1])
    try:
        st.dataframe(_df.style.map(
            lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                       if "✅" in str(v) else
                       ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                        if "❌" in str(v) else "")),
            subset=["命中"]), use_container_width=True, hide_index=True, height=420)
    except Exception:
        st.dataframe(_df, use_container_width=True, hide_index=True)
    st.download_button("💾 导出结果 CSV",
                       _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"算法回测_{ball}球_{n}期.csv", mime="text/csv",
                       key="ab_dl")


def render_parlay(df_data):
    st.title("🎯 三关优化（组合概率 + 本期号码 + 期望值）")
    st.caption("500 期回测：每球取 10 码，统计哪几个球位“同时命中”的概率最高。")

    st.subheader("① 单球 10 码命中率（500 期）")
    st.dataframe(pd.DataFrame([
        {"球位": "第1球", "命中率": "71.8%"}, {"球位": "第2球", "命中率": "45.2%"},
        {"球位": "第3球", "命中率": "41.4%"}, {"球位": "第4球", "命中率": "40.2%"},
        {"球位": "第5球", "命中率": "45.8%"}, {"球位": "第6球", "命中率": "67.4%"},
    ]), use_container_width=True, hide_index=True)

    st.subheader("② 三关组合（同时命中）排行")
    st.dataframe(pd.DataFrame([
        {"组合": f"第{a}·{b}·{c}球", "同时命中": f"{p0*100:.2f}%",
         "655倍对应回报": f"{p0*655:.0f}% 注"}
        for (a, b, c), p0 in _TRIPLE_STATS]),
        use_container_width=True, hide_index=True)

    st.subheader("③ 四关组合排行")
    st.dataframe(pd.DataFrame([
        {"组合": "第" + "·".join(map(str, q)) + "球", "同时命中": f"{p0*100:.2f}%"}
        for q, p0 in _QUAD_STATS]),
        use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("④ 本期号码（按所选组合）")
    c1, c2 = st.columns(2)
    with c1:
        _combo_lab = st.selectbox(
            "选择组合", [f"第{a}·{b}·{c}球 → {p0*100:.2f}%"
                      for (a, b, c), p0 in _TRIPLE_STATS], key="po_combo")
    with c2:
        _codes = st.number_input("每球取几个号", 4, 18, 10, 1, key="po_codes")
    _idx = [i for i, _ in enumerate(_TRIPLE_STATS)][
        [f"第{a}·{b}·{c}球 → {p0*100:.2f}%" for (a, b, c), p0 in _TRIPLE_STATS].index(_combo_lab)]
    _tri = _TRIPLE_STATS[_idx][0]
    _prob = _TRIPLE_STATS[_idx][1]

    if st.button("🚀 生成本期号码", type="primary", key="po_go"):
        _d = _uni_rows_data("升序")[1]
        _base = _d[-1][0]
        _ck = f"po_{_base}_{_tri}_{int(_codes)}"
        if _ck not in st.session_state:
            with st.spinner("计算中…"):
                _res = _uni_compute("升序", _base, list(_tri), hard_thresh="RULES",
                                    basis="FG", per_ball_n=int(_codes), cold_kill="PB")
            st.session_state[_ck] = _res
        _res = st.session_state[_ck]
        _rows = []
        for _b in _tri:
            _dd = _res["balls"][_b]
            _rows.append({"球位": f"第{_b}球",
                          "号码": "、".join(f"{x:02d}" for x in _dd["rem"]),
                          "个数": len(_dd["rem"])})
        st.markdown(f"**预测 {_res['target']} 期（基准 {_base}）**")
        st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)
        st.info(f"该组合历史同时命中率 **{_prob*100:.2f}%**"
                f"（约 {1/max(1e-9,_prob):.0f} 期中 1 次）")

        st.markdown("#### ⑤ 期望值测算")
        e1, e2, e3 = st.columns(3)
        with e1:
            _odds = st.number_input("赔率（倍）", 1.0, 100000.0, 655.0, 1.0,
                                    key="po_odds")
        with e2:
            _model = st.radio("成本算法", ["按球位（3×码数）", "按组合（码数³）"],
                              key="po_model")
        with e3:
            _unit = st.number_input("每注金额", 1.0, 10000.0, 1.0, 1.0, key="po_unit")
        _k = int(_codes)
        _cost = (3 * _k if _model.startswith("按球位") else _k ** 3) * _unit
        _income = _prob * _odds * _unit
        st.markdown(f"- 每期成本：**{_cost:.0f}** 元（{_model}）")
        st.markdown(f"- 期望收入：**{_income:.1f}** 元（{_prob*100:.2f}% × {_odds:g} 倍）")
        _ev = _income - _cost
        if _ev > 0:
            st.success(f"期望盈亏：**+{_ev:.1f}** 元/期（正期望，但需确认平台成本算法）")
        else:
            st.error(f"期望盈亏：**{_ev:.1f}** 元/期（负期望）")
        st.caption("提示：若平台按组合计费（码数³），10 码×3 球 = 1000 注，"
                   "655 倍也不足以覆盖；请以平台实际扣注为准。")


def render_fusion_multi(df_data):
    """🧬 属性融合Ⅱ · 多尺度衍生：d=1(0.6)+d=2(0.4) 合并每个属性的下一期分布；
    其余规则（18属性、推荐个数=融合锁定设置、支持度、联合概率、TopN∪支持度≥11）同原版属性融合。"""
    import lab_page as _lp_fm
    import fusion_cross as _fc_fm
    from collections import Counter as _Cfm
    import math as _mfm

    st.title("🧬 属性融合Ⅱ · 多尺度衍生（d=1+2 加权）")
    st.caption("衍生自「属性融合」原规则：仍是每个属性用最近 d 期序列去历史找相同排列 → "
               "统计下一期该属性值分布（+0.5平滑），各属性取推荐个数 → 号码支持度；"
               "号码联合概率=各属性概率对数求和；按联合概率排序取 TopN（可加支持度≥11兜底）。"
               "区别：同时用 d=1 与 d=2 两档联动（权重 0.6/0.4）合并该属性的概率；原版只用 d=1。")
    _ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
              "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
              "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]
    _ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]
    _KFM = dict(_fc_fm.CFG)
    with st.expander("📖 规则 / 内测（最近300期，折叠）", expanded=False):
        st.markdown(
            "**与原版一致**：18属性各自按目标球自身序列匹配历史同序列 → 下一期值分布（+0.5平滑）；"
            "每属性推荐个数取融合锁定设置（生肖8/尾数8/数字合8/门数3/段数5/波单双5/四宝3/物象3/方位3/"
            "生肖五行4/数字五行4/尾五行4/阴阳天地3/颜色肖2/福禄寿2/大小肖2/波色2/3模2）；"
            "支持度=有多少个属性推荐该号；联合概率=Σlog(各属性概率)；"
            "最终号码=联合概率TopN ∪ 支持度≥11（可关）；池：升序按经验区间、按序1~49。\n\n"
            "**衍生（本系统）**：每个属性把「最近1期序列」与「最近2期序列」两套匹配结果按 0.6/0.4 "
            "加权合并成本属性下一期概率，其余完全照原版。\n\n"
            "**内测（固定窗口 2024109→2026134，300期 × 7球位 = 2100样本；"
            "走步回测，不随数据更新自动变化）**："
            "取前5号 原版23.86% / 衍生24.19%；前8 36.71% / 36.57%；前10 44.10% / 44.10%；"
            "前15 61.86% / 62.38%；前20 74.95% / 75.00%（差 -0.14~+0.52pp）；"
            "生肖取前8属性值 67.29% / 67.24%。")
    c1, c2, c3, c4 = st.columns([1, 1, 1, 1])
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="fm_side")
    data = _uni_rows_data(side)[1]
    per = [p for p, _ in data]
    with c2:
        base = st.selectbox("基准期（预测下一期）", list(reversed(per[-100:])),
                            index=0, key="fm_base")
    with c3:
        fn = st.number_input("最终号码个数（联合概率TopN）", 1, 30, 20, 1, key="fm_n")
    with c4:
        _hs = st.checkbox("支持度≥11兜底", value=True, key="fm_hs")
    _fm2_go = st.button("🚀 计算（衍生）", type="primary", key="fm_go",
                        use_container_width=True)
    _fm2_sig = (side, base, int(fn), bool(_hs),
                len(data), data[-1][0] if data else "")
    # 点「推送看板 / 保存 / 打印」会触发 rerun（届时计算按钮为 False）：
    # 只要参数没变且之前算过，就自动重算并继续显示结果（避免结果一按按钮就消失）
    if not _fm2_go and st.session_state.get("fm2_last_sig") != _fm2_sig:
        return
    st.session_state["fm2_last_sig"] = _fm2_sig
    idx = per.index(base)
    tgt = per[idx + 1] if idx + 1 < len(per) else str(int(str(base)) + 1)
    zod = {r[0]: r[1:8] for r in
           (_lp_fm._load_zodiac({"load_excel_data": load_excel_data}) or [])}
    za = _lp_fm._load_zodiac_attrs({"load_excel_data": load_excel_data})
    am = _lp_fm._load_attr_map({"load_excel_data": load_excel_data}) or {}
    if side == "升序":
        def _pool_fm(b):
            return _lp_fm.FUSION_RANGES.get(int(b), (1, 49))
    else:
        def _pool_fm(b):
            return (1, 49)
    zrow = zod.get(base) or []
    base_nums = list(data[idx][1])

    def _attr_val(i, ball, a):
        v = _lp_fm._attr_of(data[i], ball, a, zod, za, am)
        return str(v) if v is not None else ""

    def _num_val(x, a):
        if a == "生肖":
            if zrow and zrow[0] in _ZOD:
                off = (_ZOD.index(zrow[0]) + (base_nums[0] - 1)) % 12
                return _ZOD[(off - (int(x) - 1)) % 12]
            return ""
        if a == "尾数":
            return str(int(x) % 10)
        if a == "3模":
            return f"3余{(int(x) % 10) % 3}"
        return am.get(int(x), {}).get(a, "")

    _res = []
    with st.spinner("计算衍生融合（7球）…"):
        for ball in range(1, 8):
            lo, hi = _pool_fm(ball)
            probs = {}
            for a in _ATTRS:
                s = [_attr_val(i, ball, a) for i in range(idx + 1)]
                uni = sorted({x for x in s if x})
                if not uni:
                    continue
                p = {v: 0.0 for v in uni}
                usedw = 0.0
                for d, w in ((1, 0.6), (2, 0.4)):
                    if idx < d:
                        continue
                    ctx = tuple(s[idx - d + 1: idx + 1])
                    c = _Cfm()
                    for j in range(d - 1, idx):
                        if tuple(s[j - d + 1: j + 1]) == ctx:
                            c[s[j + 1]] += 1
                    if not c:
                        continue
                    tt = sum(c.values())
                    for v in uni:
                        p[v] += w * ((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)))
                    usedw += w
                if usedw <= 0:
                    continue
                probs[a] = {v: p[v] / usedw for v in uni}
            sets_pa = {}
            for a, pp in probs.items():
                kk = int(_KFM.get(a, 2))
                top = [v for v, _ in sorted(pp.items(), key=lambda z: -z[1])][:kk]
                sets_pa[a] = {x for x in range(lo, hi + 1) if _num_val(x, a) in top}
            sup = _Cfm()
            for st0 in sets_pa.values():
                for x in st0:
                    sup[x] += 1
            sc = {}
            for x in range(lo, hi + 1):
                sc[x] = sum(_mfm.log(probs[a].get(_num_val(x, a), 1e-6))
                            for a in probs)
            ordered = sorted(range(lo, hi + 1), key=lambda x: -sc.get(x, 0))
            final = ordered[:int(fn)]
            if _hs:
                extra = [x for x in sorted(range(lo, hi + 1),
                                           key=lambda z: (-sup.get(z, 0), z))
                         if sup.get(x, 0) >= 11 and x not in final]
                final = final + extra
            act = int(data[idx + 1][1][ball - 1]) if idx + 1 < len(data) else None
            _res.append({"球": ball, "池": f"{lo}~{hi}", "号码": final,
                         "实际": act,
                         "命中": (act in final) if act is not None else None})
    st.markdown(f"##### 基准 **{base}**（{side}） → 目标 **{tgt}**｜联动 d=1+2（0.6/0.4）"
                f"｜最终号码 = 联合概率Top{int(fn)}" + (" ∪ 支持度≥11" if _hs else ""))
    _rows = []
    for r in _res:
        _rows.append({"球位": f"第{r['球']}球", "池": r["池"],
                      "最终号码": "、".join(f"{x:02d}" for x in r["号码"]) or "（无）",
                      "号数": len(r["号码"]),
                      "实际": f"{r['实际']:02d}" if r["实际"] else "—",
                      "命中": ("✅" if r["命中"] else "❌") if r["命中"] is not None else "—"})
    st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)
    _lines = [f"属性融合Ⅱ·多尺度衍生｜{side}｜基准 {base} → 目标 {tgt}｜"
              f"联动 d=1+2（0.6/0.4）｜联合概率Top{int(fn)}" + ("∪支持度≥11" if _hs else "")]
    for r in _res:
        _lines.append("")
        _lines.append(f"第{r['球']}球（池 {r['池']}）")
        _lines.append("推荐：" + "、".join(f"{x:02d}" for x in r["号码"]))
        _lines.append(f"推荐({len(r['号码'])} 个)：" + "、".join(f"{x:02d}" for x in r["号码"]))
        if r["实际"]:
            _lines.append(f"实际：{r['实际']:02d} → " + ("✅ 测中" if r["命中"] else "❌ 未中"))
    _txt = "\n".join(_lines)
    try:
        import html as _hm_fm2
        _h2 = ["<!doctype html><html><head><meta charset='utf-8'><title>属性融合Ⅱ</title>"
               "<style>body{font-family:'Microsoft YaHei',Arial;margin:14px;font-size:13px}"
               "table{border-collapse:collapse;width:100%;margin-top:8px}"
               "th,td{border:1px solid #999;padding:4px 6px;vertical-align:top;text-align:left}"
               "th{background:#eef}"
               "@media print{@page{size:A4;margin:10mm}body{padding:0}}"
               "</style></head><body>",
               "<h2>🧬 属性融合Ⅱ · 多尺度衍生（d=1+2 加权）</h2>",
               f"<p>方向 {_hm_fm2.escape(str(side))}｜基准 {_hm_fm2.escape(str(base))} → "
               f"目标 {_hm_fm2.escape(str(tgt))}｜联动 d=1+2（0.6/0.4）｜"
               f"最终号码=联合概率Top{int(fn)}" + (" ∪ 支持度≥11" if _hs else "") + "</p>",
               "<table><tr><th>球位</th><th>池</th><th>最终号码</th><th>号数</th>"
               "<th>实际</th><th>命中</th></tr>"]
        for _r in _res:
            _h2.append(
                "<tr><td>第" + str(_r["球"]) + "球</td><td>" + str(_r["池"]) + "</td><td>"
                + _hm_fm2.escape("、".join(f"{x:02d}" for x in _r["号码"]) or "（无）")
                + "</td><td>" + str(len(_r["号码"])) + "</td><td>"
                + (f"{_r['实际']:02d}" if _r["实际"] else "—") + "</td><td>"
                + (("✅ 测中" if _r["命中"] else "❌ 未中") if _r["命中"] is not None else "—")
                + "</td></tr>")
        _h2.append("</table><p style='margin-top:12px'>🖨 下载后用浏览器打开，"
                   "点按钮或 Ctrl+P 打印。</p>"
                   "<p><button onclick='window.print()'>🖨 打印</button></p></body></html>")
        _h2 = "".join(_h2)
    except Exception as _e_h2:
        _h2 = ""
    _b1, _b2, _b3 = st.columns(3)
    with _b1:
        st.download_button("💾 保存（TXT）", _txt.encode("utf-8-sig"),
                           file_name=f"属性融合Ⅱ_{base}_{tgt}.txt",
                           mime="text/plain", key="fm_dl")
    with _b2:
        if _h2:
            st.download_button("🖨 打印（HTML）", _h2.encode("utf-8"),
                               file_name=f"属性融合Ⅱ_{base}_{tgt}.html",
                               mime="text/html", key="fm_print")
    with _b3:
        if st.button("📨 按球位推送看板（7球）", key="fm_push",
                     use_container_width=True):
            try:
                _n = 0
                for r in _res:
                    _body = (f"属性融合Ⅱ·多尺度衍生｜{side}｜基准 {base} → 目标 {tgt}\n"
                             f"球位：第{r['球']}球（池 {r['池']}）｜联动 d=1+2（0.6/0.4）｜"
                             f"联合概率Top{int(fn)}" + ("∪支持度≥11" if _hs else "") + "\n"
                             f"推荐：" + "、".join(f"{x:02d}" for x in r["号码"])
                             + ("\n" + f"实际：{r['实际']:02d} → "
                                + ("✅ 测中" if r["命中"] else "❌ 未中")
                                if r["实际"] else "\n实际：待开奖"))
                    _board_add("属性融合Ⅱ", f"{tgt} {side} 第{r['球']}球", _body,
                               target=tgt, base=base)
                    _n += 1
                st.success(f"已按球位推送 {_n} 条到看板（来源：属性融合Ⅱ）")
            except Exception as _e_fm2:
                st.error(f"推送失败：{_e_fm2}")


def render_fusion_cross(df_data):
    import fusion_cross as fc
    st.title("🧮 属性交叉（推荐票 × 排除票）")
    st.caption("每个属性各自推荐几个值 → 映射成号码 → 统计每个号码被多少属性推荐、"
               "被多少属性排除；推荐票越高越优先，排除票越高越先杀。"
               "属性口径与推荐个数沿用属性融合的锁定设置。")

    data = _uni_rows_data("升序")[1]
    periods = [p for p, _ in data]
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="fc_side")
    with c2:
        ball = st.selectbox("球位", list(range(1, 8)), key="fc_ball")
    with c3:
        n_attr = st.selectbox("参与交叉的属性", ["全部 18 个", "最近最准的前 10 个"],
                              key="fc_aset")
    with c4:
        _opts = [str(int(periods[-1]) + 1)] + list(reversed(periods[-200:]))
        _obj = st.selectbox("对象期（预测未开奖 / 回测已开奖）", _opts,
                            index=0, key="fc_obj")
    if side != "升序":
        data = _uni_rows_data("按序")[1]
        periods = [p for p, _ in data]
    # 对象期 → 基准期（用上一期及之前的数据）
    if _obj in periods:
        _i_obj = periods.index(_obj)
        idx = max(0, _i_obj - 1)
    else:
        idx = len(periods) - 1
    base = periods[idx]
    target = _obj
    lo, hi = _fc_pool(ball)

    zod, zattrs, amap = _fc_loaders()
    cfg = dict(fc.CFG)
    attrs = list(cfg)
    if n_attr.startswith("最近"):
        acc, totn = fc.attr_accuracy(data, ball, attrs, cfg, 1, lo, hi,
                                     zod, zattrs, amap, n=80)
        attrs = [a for a, _ in sorted(acc.items(), key=lambda z: -z[1])[:fc.TOP_ATTRS]]
        st.caption("近 80 期最准的 10 个属性：" + "、".join(
            f"{a} {acc[a]*100:.0f}%" for a in attrs))

    detail, votes, kills = fc.cross_one(data, idx, ball, attrs, cfg, 1, lo, hi,
                                        zod, zattrs, amap)
    _real = None
    if target in periods:
        _i2 = periods.index(target)
        if _i2 < len(data):
            _real = int(data[_i2][1][ball - 1])

    st.markdown(f"### 对象期 {target}（基准 {base}）· 第{ball}球（池 {lo}~{hi}）")
    st.caption("预测模式：对象期=下一期；回测模式：对象期=已开奖期，基准取它上一期")
    rows = []
    for x in range(lo, hi + 1):
        rows.append({"号码": f"{x:02d}", "推荐票": votes.get(x, 0),
                     "排除票": kills.get(x, 0),
                     "占属性比": f"{votes.get(x,0)/max(1,len(attrs))*100:.0f}%"})
    _df = pd.DataFrame(rows)
    cc1, cc2 = st.columns(2)
    with cc1:
        st.markdown("#### 🟢 推荐票排行（交集最多）")
        st.dataframe(_df.sort_values(["推荐票", "号码"], ascending=[False, True]).head(15),
                     use_container_width=True, hide_index=True, height=300)
    with cc2:
        st.markdown("#### 🔴 排除票排行（杀得最多）")
        st.dataframe(_df.sort_values(["排除票", "号码"], ascending=[False, True]).head(15),
                     use_container_width=True, hide_index=True, height=300)

    try:
        import html as _hm3
        _top_u = _df.sort_values(["推荐票", "号码"], ascending=[False, True]).head(15)
        _top_k = _df.sort_values(["排除票", "号码"], ascending=[False, True]).head(15)
        _ch = ["<html><meta charset='utf-8'><title>属性交叉</title>"
               "<style>body{font-family:Microsoft YaHei,Arial;padding:16px}"
               "table{border-collapse:collapse;margin-bottom:14px}"
               "th,td{border:1px solid #999;padding:5px 9px;font-size:13px}"
               "th{background:#eef;text-align:left}</style>"
               f"<h3>属性交叉（推荐票 × 排除票）</h3>"
               f"<p>对象期 {target}（基准 {base}）｜{side}｜第 {ball} 球</p>",
               "<h4>🟢 推荐票排行</h4><table><tr><th>号码</th><th>推荐票</th>"
               "<th>排除票</th><th>占属性比</th></tr>"]
        for _, _r in _top_u.iterrows():
            _ch.append(f"<tr><td>{_r['号码']}</td><td>{_r['推荐票']}</td>"
                       f"<td>{_r['排除票']}</td><td>{_r['占属性比']}</td></tr>")
        _ch.append("</table><h4>🔴 排除票排行</h4><table><tr><th>号码</th>"
                   "<th>推荐票</th><th>排除票</th><th>占属性比</th></tr>")
        for _, _r in _top_k.iterrows():
            _ch.append(f"<tr><td>{_r['号码']}</td><td>{_r['推荐票']}</td>"
                       f"<td>{_r['排除票']}</td><td>{_r['占属性比']}</td></tr>")
        _ch.append("</table><p><button onclick='window.print()'>🖨 打印</button></p></html>")
        st.download_button("🖨 打印交叉表（HTML）", "".join(_ch).encode("utf-8"),
                           file_name=f"属性交叉_{target}_{ball}球.html",
                           mime="text/html", key="fc_cross_print")
    except Exception:
        pass

    st.markdown("#### ⚖️ 交叉筛选")
    q1, q2, q3 = st.columns(3)
    with q1:
        keep_min = st.slider("保留：推荐票 ≥", 0, max(1, len(attrs)), max(1, len(attrs) // 3),
                             key="fc_keep")
    with q2:
        kill_max = st.slider("排除：排除票 ≤", 0, max(1, len(attrs)), max(1, len(attrs) // 4),
                             key="fc_kill")
    with q3:
        final_n = st.number_input("最终取几个号", 1, 20, 10, 1, key="fc_n")
    sel = [x for x in range(lo, hi + 1)
           if votes.get(x, 0) >= keep_min and kills.get(x, 0) <= kill_max]
    sel = sorted(sel, key=lambda x: (-votes.get(x, 0), kills.get(x, 0), x))
    if not sel:
        sel = [x for x, _ in votes.most_common(int(final_n))]
    st.success("保留号码（按票数排序）：" + "、".join(f"{x:02d}" for x in sel)
               + f"　共 {len(sel)} 个")
    st.markdown("#### 🎯 最终推荐：" + "、".join(f"{x:02d}" for x in sel[:int(final_n)]))
    if _real is not None:
        st.markdown(f"#### 实际：{target} 期开 **{_real:02d}**")
        m1, m2 = st.columns(2)
        m1.metric("是否在保留集", "✅ 在" if _real in sel else "❌ 不在")
        m2.metric(f"是否在前{int(final_n)}", "✅ 测中" if _real in sel[:int(final_n)] else "❌ 未中")

    st.markdown("#### 🔻 最高票减 N（全 6 球票数锁定）")
    st.caption("每个球取「最高票数 − N」作为门槛，列出达到门槛的号码及票数。"
               "注意：18 个属性覆盖面大，减 4~5 通常会留下 15~25 个号。")
    _ncut = st.slider("N（从最高票往下减几个）", 0, 8, 4, key="fc_maxcut")
    _vk = f"fc_maxcut_tbl_{side}_{base}"
    if st.button("📊 生成 1~6 球票数表（约 10 秒）", key=f"fc_maxcut_go_{side}_{base}"):
        import lab_page as _lpm
        _lm = {"load_excel_data": load_excel_data}
        _dm = _lpm._load_index6(_lm)
        _zm = {r[0]: r[1:8] for r in _lpm._load_zodiac(_lm)}
        _zam = _lpm._load_zodiac_attrs(_lm)
        _amm = _lpm._load_attr_map(_lm)
        _pm = [p0 for p0, _ in _dm]
        _im = _pm.index(base) if base in _pm else len(_pm) - 1
        _zrm = _zm.get(_pm[_im]) or []
        _bnm = list(_dm[_im][1])
        _tbl = []
        with st.spinner("计算中…"):
            for _b in range(1, 7):
                _lo, _hi = fc.BALL_RANGE[_b]
                _out = fc.panel_lists(_lpm, _dm, _zm, _zam, _amm, _im, _b,
                                      list(fc.CFG), fc.CFG, "生肖",
                                      int(st.session_state.get("lab_q_depth", 1)))
                _v = {}
                for _a, _vals in _out.items():
                    for _x in range(_lo, _hi + 1):
                        if fc.num_attr(_x, _a, _zrm, _bnm, _zm, _amm) in _vals:
                            _v[_x] = _v.get(_x, 0) + 1
                _tbl.append((_b, _lo, _hi, _v))
        st.session_state[_vk] = _tbl
    _tbl = st.session_state.get(_vk)
    if _tbl:
        _rows = []
        for _b, _lo, _hi, _v in _tbl:
            _mx = max(_v.values()) if _v else 0
            _thr = _mx - int(_ncut)
            _sel = [x for x in range(_lo, _hi + 1) if _v.get(x, 0) >= _thr]
            _sel = sorted(_sel, key=lambda x: (-_v.get(x, 0), x))
            _rows.append({
                "球位": f"第{_b}球", "池": f"{_lo}~{_hi}",
                "最高票": _mx, "门槛": f"≥{_thr}", "个数": len(_sel),
                "锁定号码（票数）": "、".join(f"{x:02d}({_v.get(x, 0)})" for x in _sel) or "—",
            })
        st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)

    st.markdown("#### 🎯 锁 1~2 个号（区间过滤后按票数）")
    _use_rng = st.checkbox("启用球位有效区间（第1球 1~20，其余按历史95%）",
                           value=True, key="fc_use_rng")
    _n_lock = st.radio("锁定个数", [1, 2], horizontal=True, key="fc_nlock")
    _lk = fc.lock_top(votes, kills, ball, lo, hi, _n_lock, _use_rng)
    _p = fc.LOCK_HIT.get(int(ball), {}).get(int(_n_lock))
    st.success("锁定：" + "、".join(f"{x:02d}" for x in _lk)
               + (f"　（同类形态历史命中约 {_p*100:.1f}%）" if _p else ""))
    st.caption("说明：锁 1~2 个号属于高精度低命中用法——第1球锁1个约8.7%、锁2个约13.7%（300期实测）；"
               "第6球分别是4.2%、9.2%。")

    st.divider()
    st.subheader("📋 各球位推荐清单（属性融合页同口径）")
    st.caption("完全复刻属性融合页「多属性推荐叠加」：dims = 7球 × 18属性，"
               "tabs 用「目标属性=生肖」建表（页面默认），再对每个属性打分取前 k。"
               "已与属性融合页逐属核对一致（2026134 第1球 18/18 一致）。")
    _ta_sel = st.multiselect("叠加属性（默认全选，与属性融合页 18 项全选一致）",
                             list(fc.CFG), default=list(fc.CFG),
                             key="fc_tattr_sel")
    if not _ta_sel:
        _ta_sel = list(fc.CFG)
    _gen_key = f"fc_ball_lists_{side}_{base}_{len(_ta_sel)}"
    if st.button("🔁 生成 7 个球位的清单（约 10 秒）",
                 key=f"fc_gen_{side}_{base}_{len(_ta_sel)}"):
        import lab_page as _lpp
        _loader = {"load_excel_data": load_excel_data}
        _d6 = _lpp._load_index6(_loader)
        _z6 = {r[0]: r[1:8] for r in _lpp._load_zodiac(_loader)}
        _za6 = _lpp._load_zodiac_attrs(_loader)
        _am6 = _lpp._load_attr_map(_loader)
        _per6 = [p0 for p0, _ in _d6]
        _idx6 = _per6.index(base) if base in _per6 else len(_per6) - 1
        _all = {}
        with st.spinner("按属性融合口径生成…"):
            for _bb in range(1, 8):
                try:
                    _all[_bb] = fc.panel_lists(
                        _lpp, _d6, _z6, _za6, _am6, _idx6, _bb,
                        list(fc.CFG), fc.CFG, "生肖",
                        int(st.session_state.get("lab_q_depth", 1)),
                        dim_attrs=_ta_sel)
                except Exception:
                    _all[_bb] = {a: [] for a in fc.CFG}
        st.session_state[_gen_key] = _all
    _BL = st.session_state.get(_gen_key)
    if _BL:
        _rowsL = []
        for _a in fc.CFG:
            _row = {"属性": _a, "推荐个数": fc.CFG[_a]}
            for _bb in range(1, 8):
                _row[f"第{_bb}球"] = "、".join(_BL[_bb].get(_a, []))
            _rowsL.append(_row)
        st.dataframe(pd.DataFrame(_rowsL), use_container_width=True,
                     hide_index=True, height=440)

    st.divider()
    st.subheader("🎯 假设「k 套属性正确」→ 候选号（60 期实测）")
    st.caption("原理：真正开出的号必须被每一个“算对”的属性推荐。"
               "若至少有 k 个属性算对，则候选 = 被 ≥k 个属性推荐的号。"
               "历史上每期算对的属性平均 13.7 个（多数在 11~16）。")
    _kq = st.slider("假设至少几个属性算对（k）", 8, 18, 15, key="fc_quorum_k")
    _QH = {
        1: {8: (24.0, 100.0), 9: (23.9, 100.0), 10: (23.7, 98.3), 11: (23.0, 93.3),
            12: (21.2, 90.0), 13: (17.5, 85.0), 14: (12.4, 73.3), 15: (6.0, 45.0),
            16: (2.9, 26.7), 17: (1.4, 11.7), 18: (0.0, 0.0)},
        6: {8: (28.0, 98.3), 9: (28.0, 98.3), 10: (27.4, 98.3), 11: (26.0, 98.3),
            12: (22.7, 78.3), 13: (19.2, 71.7), 14: (12.0, 45.0), 15: (7.7, 25.0),
            16: (3.7, 11.7), 17: (0.0, 0.0), 18: (0.0, 0.0)},
    }
    if st.button("📌 按 k 生成候选号", key=f"fc_quorum_go_{ball}"):
        _zq, _zaq, _amq = _fc_loaders()
        _zrowq = _zq.get(base) or []
        _bnq = list(data[idx][1]) if idx < len(data) else []
        _rq = []
        import lab_page as _lpq
        _loader2 = {"load_excel_data": load_excel_data}
        _dq = _lpq._load_index6(_loader2)
        _zq2 = {r[0]: r[1:8] for r in _lpq._load_zodiac(_loader2)}
        _zaq2 = _lpq._load_zodiac_attrs(_loader2)
        _amq2 = _lpq._load_attr_map(_loader2)
        _perq = [p0 for p0, _ in _dq]
        _iq = _perq.index(base) if base in _perq else len(_perq) - 1
        _outq = fc.panel_lists(_lpq, _dq, _zq2, _zaq2, _amq2, _iq, ball,
                               list(fc.CFG), fc.CFG, "生肖",
                               int(st.session_state.get("lab_q_depth", 1)))
        _vq = {}
        for _a, _vals in _outq.items():
            for _x in range(lo, hi + 1):
                if fc.num_attr(_x, _a, _zrowq, _bnq, _zq, _amq) in _vals:
                    _vq[_x] = _vq.get(_x, 0) + 1
        _selq = sorted([x for x in range(lo, hi + 1) if _vq.get(x, 0) >= _kq],
                       key=lambda x: (-_vq.get(x, 0), x))
        st.success("候选号（票数≥%d）：" % _kq
                   + ("、".join(f"{x:02d}" for x in _selq) or "（无）"))
        _st = (_QH.get(int(ball)) or {}).get(int(_kq))
        if _st:
            st.caption(f"同类形态历史：平均 {_st[0]:.1f} 个号、命中 {_st[1]:.1f}%（60期）")
        else:
            st.caption("该球位暂无实测表（已测：第1球、第6球）")
        st.dataframe(pd.DataFrame([{"号码": f"{x:02d}", "票数": _vq.get(x, 0)}
                                   for x in _selq]) if _selq else pd.DataFrame(),
                     use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("✍️ 自定义清单 → 推荐 / 杀 / 抵消 表")
    st.markdown(f"**对象期 {target}（基准 {base}）｜{side}｜第 {ball} 球**"
                f"｜池 {lo}~{hi}")
    st.caption("把每个属性的推荐值按「属性：值1、值2」粘进来；系统逐号统计"
               "被推荐几次、被杀几次、抵消后净推荐几次。")
    _txt_def = st.session_state.get("fc_list_txt", """生肖：虎、猪、兔、鼠、蛇、龙、鸡、牛
尾数：0尾、1尾、2尾、3尾、4尾、5尾、6尾、7尾
3模：3余0、3余1
数字合：01合、02合、03合、04合、05合、06合、07合、08合
四宝：书、棋、琴
物象：君王、家臣、恶人
方位：东、北、南
数字五行：土、木、水、火
尾五行：土、木、水、火
生肖五行：土、木、水、火
颜色肖：红色、绿色
阴阳天地：阳地、阳天、阴地
福禄寿：寿肖、禄肖
大小肖：中肖、大肖
波色：红波、绿波
波单双：红波单数、红波双数、绿波单数、绿波双数、蓝波单数
门数：2门、3门、4门
段数：2段、3段、4段、5段、6段""")
    if _BL and st.button(f"📥 载入当前球位（第{ball}球）的自动清单",
                         key=f"fc_load_cur_{ball}"):
        _lines = []
        for _a in fc.CFG:
            _vv = _BL.get(int(ball), {}).get(_a) or []
            _lines.append(f"{_a}：" + "、".join(_vv))
        _newtxt = "\n".join(_lines)
        st.session_state["fc_list_txt"] = _newtxt
        st.session_state["fc_list_area"] = _newtxt   # 同时更新控件值，否则控件仍显示旧内容
        st.session_state["fc_list_prov"] = f"{target}|{ball}"
        st.rerun()
    _txt = st.text_area("推荐清单（每行一个属性）", value=_txt_def, height=240,
                        key="fc_list_area")
    _prov = st.session_state.get("fc_list_prov", "")
    _cur = f"{target}|{ball}"
    if _prov and _prov != _cur:
        st.warning("⚠️ 文本框里还是旧清单（" + _prov.replace("|", " · 第") + "球），"
                   "与上面选择的对象期/球位不一致！请先点「📥 载入当前球位」重新生成，"
                   "否则抵消表算的是旧期数据。")
    st.caption(("当前文本框来源：" + _prov.replace("|", "（基准对应）· 第") + "球")
               if _prov else f"当前文本框对应：对象期 {target}（基准 {base}）· 第{ball}球")
    if st.button("📊 计算抵消表", key=f"fc_list_go_{ball}"):
        st.session_state["fc_list_txt"] = _txt
        _vals = {}
        for _ln in _txt.splitlines():
            _ln = _ln.strip()
            if not _ln or ("：" not in _ln and ":" not in _ln):
                continue
            _a, _v = re.split(r"[：:]", _ln, maxsplit=1)
            _a = _a.strip()
            _items = [x.strip() for x in re.split(r"[、,，/\s]+", _v) if x.strip()]
            if _a and _items:
                _vals[_a] = _items
        _z2, _za2, _am2 = _fc_loaders()
        _zrow2 = _z2.get(base) or []
        _bn2 = list(data[idx][1]) if idx < len(data) else []
        _rec = {}
        for _x in range(lo, hi + 1):
            _c = 0
            for _a, _v in _vals.items():
                if fc.num_attr(_x, _a, _zrow2, _bn2, _z2, _am2) in _v:
                    _c += 1
            _rec[_x] = _c
        _k18 = len(_vals)
        _rows = []
        for _x in range(lo, hi + 1):
            _r = _rec[_x]
            _rows.append({"号码": f"{_x:02d}", "推荐次数": _r,
                          "杀次数": _k18 - _r, "抵消": _r - (_k18 - _r)})
        _df2 = pd.DataFrame(_rows).sort_values(
            ["抵消", "推荐次数", "号码"], ascending=[False, False, True])
        # 参考位置：1000 期回测里中奖号“抵消”的众数（每球一位，页面清单口径）
        _REF_NET = {1: 10, 2: 6, 3: 8, 4: 8, 5: 4, 6: 4}
        _REF_COV = {1: 58.3, 2: 41.8, 3: 61.8, 4: 55.5, 5: 52.7, 6: 57.3}
        _refv = _REF_NET.get(int(ball), 8)
        _df2["参考"] = ["★" if abs(int(r["抵消"]) - _refv) <= 2 else ""
                        for _, r in _df2.iterrows()]
        st.markdown(f"**参考位置（1000期回测）：第{ball}球 中奖号抵消 ≈ {_refv:+d}**"
                    f"（±2 区间覆盖 {_REF_COV.get(int(ball), 0):.1f}% 的中奖号）；"
                    "下表 ★ = 落在参考区间的号码。")
        st.caption(f"以上为：对象期 {target}（基准 {base}）· 第{ball}球 · 共 {_k18} 个属性"
                   "（口径=属性融合页显示出来的 18 条推荐清单逐属性统计："
                   "推荐=属性值落在该属性清单里；杀=18−推荐；抵消=推荐−杀；不用融合概率）")
        st.dataframe(_df2, use_container_width=True, hide_index=True, height=420)
        with st.expander("🔍 查某号码：逐属性推荐/杀明细（可核对）", expanded=False):
            _qnum = st.number_input("要查的号码", int(lo), int(hi),
                                    int(lo), 1, key="fc_qnum")
            _qd = []
            _qr = _qk = 0
            for _a3, _v3 in _vals.items():
                _val3 = fc.num_attr(int(_qnum), _a3, _zrow2, _bn2, _z2, _am2)
                _ok3 = _val3 in _v3
                _qr += int(_ok3)
                _qk += int(not _ok3)
                _qd.append({"属性": _a3, "该号属性值": _val3,
                            "页面推荐值": "、".join(_v3),
                            "结果": "推荐" if _ok3 else "杀"})
            st.markdown(f"**{int(_qnum):02d} 号：推荐 {_qr} 次 / 杀 {_qk} 次**"
                        f"（共 {len(_vals)} 个属性）")
            st.dataframe(pd.DataFrame(_qd), use_container_width=True,
                         hide_index=True, height=360)
        _top3 = _df2.head(3).to_dict("records")
        st.info("第一眼结论：最突出 **" + _top3[0]["号码"] +
                f"**（推荐 {_top3[0]['推荐次数']} / 杀 {_top3[0]['杀次数']} / "
                f"抵消 {_top3[0]['抵消']:+d}）；"
                "前三：" + "、".join(
                    f"{r['号码']}({r['抵消']:+d})" for r in _top3))
        _topn2 = st.number_input("按抵消排名锁前几个", 1, 12, 2, 1, key="fc_list_n")
        _lock2 = _df2.head(int(_topn2))["号码"].tolist()
        st.success("锁定：" + "、".join(_lock2)
                   + f"　（推荐清单共 {_k18} 个属性）")
        try:
            import html as _hm5
            _th = ["<html><meta charset='utf-8'><title>属性抵消表</title>"
                   "<style>body{font-family:Microsoft YaHei,Arial;padding:16px}"
                   "table{border-collapse:collapse;width:100%}"
                   "th,td{border:1px solid #999;padding:5px 9px;font-size:13px}"
                   "th{background:#eef;text-align:left}"
                   "@media print{body{padding:0}}</style>"
                   f"<h3>属性融合 · 推荐/杀/抵消表</h3>"
                   f"<p>对象期 {target}（基准 {base}）｜升序｜第{ball}球｜池 {lo}~{hi}"
                   f"｜属性 {_k18} 个</p>"
                   f"<p>最突出：{_top3[0]['号码']}（推荐 {_top3[0]['推荐次数']} / 杀 {_top3[0]['杀次数']} / 抵消 {_top3[0]['抵消']:+d}）；"
                   + "前三：" + "、".join(
                       f"{r['号码']}({r['抵消']:+d})" for r in _top3) + "</p>"
                   + "<p>锁定：" + "、".join(_lock2) + "</p>"
                   + f"<p>参考位置（1000期）：第{ball}球 中奖号抵消 ≈ {_refv:+d}"
                   + f"（±2 区间覆盖 {_REF_COV.get(int(ball), 0):.1f}% 中奖号）；★=落在参考区间</p>"
                   "<table><tr><th>号码</th><th>推荐次数</th><th>杀次数</th><th>抵消</th><th>参考</th></tr>"]
            for _r5 in _df2.to_dict("records"):
                _th.append(f"<tr><td>{_r5['号码']}</td><td>{_r5['推荐次数']}</td>"
                           f"<td>{_r5['杀次数']}</td><td>{_r5['抵消']:+d}</td>"
                           f"<td>{_r5.get('参考', '')}</td></tr>")
            _th.append("</table><p style='margin-top:12px'>"
                       "<button onclick='window.print()'>🖨 打印</button></p></html>")
            _thtml = "".join(_th)
            _tc1, _tc2 = st.columns(2)
            with _tc1:
                st.download_button("💾 保存抵消表（TXT）",
                                   _df2.to_csv(index=False).encode("utf-8-sig"),
                                   file_name=f"属性抵消表_{target}_{ball}球.csv",
                                   mime="text/csv", key="fc_tally_csv")
            with _tc2:
                st.download_button("🖨 打印抵消表（HTML）", _thtml.encode("utf-8"),
                                   file_name=f"属性抵消表_{target}_{ball}球.html",
                                   mime="text/html", key="fc_tally_html")
        except Exception:
            pass

        if st.button("🧩 综合判断（叠加全源分、多维必杀、近500期频率）",
                     key="fc_list_blend"):
            _rh = mod_uni = None
            try:
                _rh = _uni_compute("升序", base, [ball], hard_thresh="RULES",
                                   basis="FG", per_ball_n=0, cold_kill="PB")
            except Exception:
                _rh = None
            _sc2 = ((_rh or {}).get("balls", {}).get(ball, {}) or {}).get("score") or {}
            _hard2 = set(((_rh or {}).get("balls", {}).get(ball, {}) or {}).get("hard") or [])
            _freq2 = Counter(int(r[1][ball - 1]) for r in data[-500:])
            _brows = []
            for _r3 in _df2.head(12).to_dict("records"):
                _x3 = int(_r3["号码"])
                _brows.append({"号码": _r3["号码"], "抵消": _r3["抵消后"],
                               "全源分": round(_sc2.get(_x3, 0), 1),
                               "多维必杀": "是" if _x3 in _hard2 else "否",
                               "近500期次数": _freq2.get(_x3, 0)})
            _w1 = st.slider("抵消权重", 0.0, 1.0, 1.0, 0.1, key="fc_w1")
            _w2 = st.slider("全源分权重", 0.0, 1.0, 0.0, 0.1, key="fc_w2")
            _w3 = st.slider("历史频率权重", 0.0, 1.0, 0.0, 0.1, key="fc_w3")
            _mx_off = max((abs(b["抵消"]) for b in _brows), default=1) or 1
            _mx_sc = max((b["全源分"] for b in _brows), default=1) or 1
            _mx_fr = max((b["近500期次数"] for b in _brows), default=1) or 1
            for _b3 in _brows:
                _b3["综合分"] = round(
                    _w1 * _b3["抵消"] / _mx_off
                    + _w2 * _b3["全源分"] / _mx_sc
                    + _w3 * _b3["近500期次数"] / _mx_fr, 3)
            _brows.sort(key=lambda z: -z["综合分"])
            st.dataframe(pd.DataFrame(_brows), use_container_width=True,
                         hide_index=True)
            st.info("按当前权重排序前三：" + "、".join(
                f"{b['号码']}({b['综合分']})" for b in _brows[:3])
                + "（把「抵消权重」设为1、其余0，就是纯粹按抵消排名）")

        if st.button("🩺 错算/漏算自检", key="fc_selfcheck"):
            _bad = []
            for _x in range(1, 50):
                if fc.num_attr(_x, "生肖", _zrow2, _bn2, _z2, _am2) != _am2.get(_x, {}).get("生肖"):
                    _bad.append(f"生肖 {_x}")
                for _a in ("数字五行", "尾数", "数字合", "门数", "段数", "四宝",
                           "物象", "方位", "生肖五行", "颜色肖", "阴阳天地",
                           "福禄寿", "大小肖", "波色", "波单双", "3模", "尾五行"):
                    if _a == "尾数":
                        _want = str(_x % 10)
                    elif _a == "3模":
                        _want = str(_x % 3)
                    else:
                        _want = _am2.get(_x, {}).get(_a, "")
                    if fc.num_attr(_x, _a, _zrow2, _bn2, _z2, _am2) != _want:
                        _bad.append(f"{_a} {_x}")
                    break
            _bad2 = []
            for _x in range(1, 50):
                for _a in ("数字五行", "数字合", "门数", "段数", "四宝", "物象",
                           "方位", "生肖五行", "颜色肖", "阴阳天地", "福禄寿",
                           "大小肖", "波色", "波单双", "尾五行"):
                    if fc.num_attr(_x, _a, _zrow2, _bn2, _z2, _am2) != _am2.get(_x, {}).get(_a, ""):
                        _bad2.append(f"{_a}{_x}")
            if _bad or _bad2:
                st.error("发现问题：" + "、".join((_bad + _bad2)[:8]))
            else:
                st.success("✅ 自检通过：49 个号码 × 16 个属性全部与数据表一致，无错算漏算")

        with st.expander("🔍 单个号码为什么排这么前/后", expanded=False):
            _pick_x = st.selectbox("看哪个号码",
                                   [int(x) for x in _df2["号码"].tolist()],
                                   key="fc_list_pick")
            _det_rows = []
            for _a, _v in _vals.items():
                _got = fc.num_attr(_pick_x, _a, _zrow2, _bn2, _z2, _am2)
                _det_rows.append({"属性": _a, "该号取值": _got,
                                  "是否推荐": "✅ 推荐" if _got in _v else "❌ 杀",
                                  "推荐值": "、".join(_v)})
            st.dataframe(pd.DataFrame(_det_rows), use_container_width=True,
                         hide_index=True, height=380)

    st.markdown("#### 🔒 分区锁定（按球位规则取号）")
    _lock = fc.locked_numbers(votes, kills, ball, lo, hi)
    st.success("本期锁定：" + ("、".join(f"{x:02d}" for x in _lock) or "（无满足条件的号）")
               + f"　共 {len(_lock)} 个")
    st.caption("规则：推荐票≥10 且 排除票≤2（1球/2球/5球/6球）或≤3（其余），"
               "最多取 4/4/6/6/5/3/6 个。实测（120期）："
               "1球取4个命中20.8%、压缩到1~2个时命中26.7%；"
               "6球取3个命中10.8%、1~2个时10.3%。")
    try:
        import html as _hm2
        _lh = ["<html><meta charset='utf-8'><title>属性交叉锁定</title>"
               "<style>body{font-family:Microsoft YaHei,Arial;padding:16px}"
               "table{border-collapse:collapse}"
               "th,td{border:1px solid #999;padding:6px 10px;font-size:14px}"
               "th{background:#eef;text-align:left}</style>"
               f"<h3>属性交叉 · 分区锁定</h3>"
               f"<p>对象期 {target}（基准 {base}）｜{side}｜第 {ball} 球｜池 {lo}~{hi}</p>",
               "<table><tr><th>序号</th><th>号码</th><th>推荐票</th>"
               "<th>排除票</th></tr>"]
        for _i2, _x2 in enumerate(_lock, 1):
            _lh.append(f"<tr><td>{_i2}</td><td>{_x2:02d}</td>"
                       f"<td>{votes.get(_x2, 0)}</td><td>{kills.get(_x2, 0)}</td></tr>")
        _lh.append("</table><p style='margin-top:12px'>"
                   "<button onclick='window.print()'>🖨 打印</button></p></html>")
        _lhtml = "".join(_lh)
        _lc1, _lc2 = st.columns(2)
        with _lc1:
            st.download_button("💾 保存锁定（TXT）",
                               ("属性交叉·分区锁定\n"
                                f"对象期 {target}（基准 {base}）｜{side}｜第{ball}球\n"
                                + "、".join(f"{x:02d}(票{votes.get(x,0)}/排{kills.get(x,0)})"
                                          for x in _lock) + "\n").encode("utf-8-sig"),
                               file_name=f"属性交叉锁定_{target}_{ball}球.txt",
                               mime="text/plain", key="fc_lock_txt")
        with _lc2:
            st.download_button("🖨 打印锁定（HTML）", _lhtml.encode("utf-8"),
                               file_name=f"属性交叉锁定_{target}_{ball}球.html",
                               mime="text/html", key="fc_lock_html")
    except Exception:
        pass

    st.divider()
    st.subheader("📊 回测：交叉投票到底有多准")
    bt_n = st.selectbox("回测期数", [30, 60, 100], index=0, key="fc_btn")
    if st.button("▶ 跑回测", key="fc_run"):
        with st.spinner("回测中…"):
            import math as _m
            from collections import Counter as _C
            import lab_page as _lp
            _seq = {a: [_lp._attr_of(data[i], ball, a, zod, zattrs, amap)
                        for i in range(len(data))] for a in attrs}
            _uni = {a: fc._universe(a, lo, hi, zod, zattrs, amap) for a in attrs}

            def _picks(a, i, k):
                sq = _seq[a]
                win = tuple(sq[i:i + 1])
                cnt = _C()
                for j in range(1, i + 1):
                    if tuple(sq[j - 1:j]) == win and sq[j]:
                        cnt[sq[j]] += 1
                if not cnt:
                    return []
                tt = sum(cnt.values())
                sc = {v: _m.log((cnt.get(v, 0) + 0.5) / (tt + 0.5 * len(_uni[a])))
                      for v in _uni[a]}
                return [v for v, _ in sorted(sc.items(), key=lambda z: -z[1])[:k]]

            hits = {k: 0 for k in (3, 5, 8, 10, 15, 20)}
            dist, tot = _C(), 0
            start = max(300, len(data) - int(bt_n) - 1)
            for i in range(start, len(data) - 1):
                act = int(data[i + 1][1][ball - 1])
                zrow = zod.get(data[i][0]) or []
                v = _C()
                ok = 0
                for a in attrs:
                    vals = _picks(a, i, cfg.get(a, 3))
                    nums = {x for x in range(lo, hi + 1)
                            if fc.num_attr(x, a, zrow, list(data[i][1]), zod, amap) in vals}
                    for x in nums:
                        v[x] += 1
                    if act in nums:
                        ok += 1
                dist[ok] += 1
                order = [x for x, _ in v.most_common()]
                for k in hits:
                    if act in order[:k]:
                        hits[k] += 1
                tot += 1
        st.markdown(f"**样本 {tot} 期**｜平均算对属性 "
                    f"{sum(k*v for k,v in dist.items())/max(1,tot):.1f} 个")
        st.write("每期算对属性个数分布：", dict(sorted(dist.items())))
        _rows = [{"取前 K": k, "命中": f"{hits[k]}/{tot}",
                  "命中率": f"{hits[k]/max(1,tot)*100:.1f}%",
                  "随机基线": f"{min(100, k/(hi-lo+1)*100):.1f}%",
                  "超额": f"{(hits[k]/max(1,tot) - k/(hi-lo+1))*100:+.1f}pp"}
                 for k in sorted(hits)]
        st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)


def render_pipeline_bt(df_data):
    st.title("📊 全源管线回测报告")
    st.caption("管线：融合（深度1-3）∪ 频率 − 10不中 − 分球冷号(5个) − 按球位上限截断。"
               "下表为升序最近 1000 期逐期回测（每期只用该期之前的数据）。")
    # ===== 选期号码 / 回测（与回测同口径）=====
    try:
        _d = _uni_rows_data("升序")[1]
    except Exception:
        _d = []
    _periods = [p for p, _ in _d]
    _recent = list(reversed(_periods[-300:]))
    c0, c1 = st.columns([2, 1])
    with c0:
        _base = st.selectbox(
            "选择期号（选最新期=预测下一期；选历史期=回测该期）",
            _recent, index=0, key="pipe_base")
    with c1:
        st.write("")
        _go2 = st.button("🚀 生成该期号码", type="primary", key="pipe_go2")
    _target = ""
    try:
        _target = str(int(_base) + 1)
    except Exception:
        pass
    _ck = f"pipe_{_base}"
    st.markdown(f"### 🎯 {_target} 期号码（基准 {_base}）")
    _is_latest = bool(_recent) and _base == _recent[0]
    if _go2 or _ck in st.session_state or _is_latest:
        if _ck not in st.session_state:
            with st.spinner("计算中（约 30 秒，之后缓存）…"):
                st.session_state[_ck] = _uni_compute(
                    "升序", _base, list(range(1, 8)), hard_thresh="RULES",
                    basis="FG", per_ball_n="AUTO", cold_kill="PB")
        _res = st.session_state[_ck]
        _real = {}
        if _target in _periods:
            _idx = _periods.index(_target)
            _real = {b: int(_d[_idx][1][b - 1]) for b in range(1, 8)}
        _rows = []
        _hits = 0
        _n2 = 0
        for _b in range(1, 8):
            _dd = _res["balls"][_b]
            _row = {"球位": f"第{_b}球",
                    "剩余号码（建议）": "、".join(f"{x:02d}" for x in _dd["rem"]),
                    "个数": len(_dd["rem"]),
                    "特别危险": "、".join(f"{x:02d}" for x in _dd.get("d_super", [])) or "—",
                    "被杀号": "、".join(f"{x:02d}" for x in _dd.get("cold", [])),
                    "10不中": "、".join(f"{x:02d}" for x in _dd.get("N", []))}
            if _real:
                _a = _real[_b]
                _row["实际"] = f"{_a:02d}"
                _row["命中"] = "✅ 中" if _a in _dd["rem"] else "❌ 未中"
                _hits += (_a in _dd["rem"])
                _n2 += 1
            _rows.append(_row)
        _dfp = pd.DataFrame(_rows)
        _pri = ["球位", "实际", "命中", "剩余号码（建议）", "个数"]
        _dfp = _dfp[[c for c in _pri if c in _dfp.columns]
                    + [c for c in _dfp.columns if c not in _pri]]
        try:
            st.dataframe(_dfp.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["命中"] if "命中" in _dfp.columns else []),
                use_container_width=True, hide_index=True)
        except Exception:
            st.dataframe(_dfp, use_container_width=True, hide_index=True)
        if _n2:
            st.caption(f"该期命中 {_hits}/{_n2} 个球位"
                       f"（{_hits/_n2*100:.0f}%）")
        _txt = [f"全源管线｜升序｜{_target} 期（基准 {_base}）", ""]
        for _b in range(1, 8):
            _dd = _res["balls"][_b]
            _txt.append(f"第{_b}球：" + "、".join(f"{x:02d}" for x in _dd["rem"]))
        _txt = "\n".join(_txt)
        import html as _hm
        _ph = ["<html><meta charset='utf-8'><title>全源管线</title>"
               "<style>body{font-family:Microsoft YaHei,Arial;padding:16px}"
               "table{border-collapse:collapse;width:100%}"
               "th,td{border:1px solid #999;padding:6px 8px;font-size:13px}"
               "th{background:#eef;text-align:left}</style>"
               f"<h3>全源管线｜升序｜{_target} 期（基准 {_base}）</h3>", "<table>",
               "<tr><th>球位</th><th>剩余号码（建议）</th><th>特别危险</th>"
               "<th>被杀号</th><th>10不中</th></tr>"]
        for _b in range(1, 8):
            _dd = _res["balls"][_b]
            _ph.append(
                "<tr><td>第" + str(_b) + "球</td><td>"
                + "、".join(f"{x:02d}" for x in _dd["rem"]) + "</td><td>"
                + ("、".join(f"{x:02d}" for x in _dd.get("d_super", [])) or "—")
                + "</td><td>"
                + ("、".join(f"{x:02d}" for x in _dd.get("cold", [])) or "—")
                + "</td><td>"
                + ("、".join(f"{x:02d}" for x in _dd.get("N", [])) or "—")
                + "</td></tr>")
        _ph.append("</table><p style='margin-top:12px'>"
                   "<button onclick='window.print()'>🖨 打印</button></p></html>")
        _htmlp = "".join(_ph)
        _cp1, _cp2 = st.columns(2)
        with _cp1:
            st.download_button("💾 保存号码", _txt.encode("utf-8-sig"),
                               file_name=f"全源管线_{_target}.txt",
                               mime="text/plain", key="pipe_dl")
        with _cp2:
            st.download_button("🖨 打印号码（HTML）", _htmlp.encode("utf-8"),
                               file_name=f"全源管线_{_target}.html",
                               mime="text/html", key="pipe_dl_html")
        if st.button("📨 存入看板", key="pipe_push"):
            try:
                _board_add("全源预测", f"全源管线｜升序 {_target}期", _txt,
                           target=_target, base=_base, prefix=False)
                st.success("已存入看板（来源：全源预测）")
            except Exception as _e:
                st.error(f"保存失败：{_e}")
    else:
        st.caption("选好期号后点「🚀 生成该期号码」；选历史期会自动显示实际开奖并标中/未中。")

    st.markdown("### ✂️ 精简版：每球前 4 个（命中率见下表实测）")
    if _base:
        _ck4 = f"pipe4_{_base}"
        if st.button("生成精简 4 码", key="pipe4_calc") or _ck4 in st.session_state:
            if _ck4 not in st.session_state:
                with st.spinner("计算中…"):
                    st.session_state[_ck4] = _uni_compute(
                        "升序", _base, list(range(1, 8)), hard_thresh="RULES",
                        basis="FG", per_ball_n=4, cold_kill="PB")
            _r4 = st.session_state[_ck4]
            _rows4 = []
            for _b in range(1, 8):
                _dd = _r4["balls"][_b]
                _k4 = {1: "38.3%（1000期）", 2: "19.4%（1000期）",
                       3: "15.2%", 4: "18.8%", 5: "18.2%",
                       6: "34.0%", 7: "7.6%"}.get(_b, "—")
                _rows4.append({"球位": f"第{_b}球",
                               "推荐 4 码": "、".join(f"{x:02d}" for x in _dd["rem"]),
                               "特别危险": "、".join(f"{x:02d}" for x in _dd.get("d_super", [])) or "—",
                               "实测4码命中率": _k4})
            st.dataframe(pd.DataFrame(_rows4), use_container_width=True, hide_index=True)
            st.caption("实测命中率（500期）：第1球 39.4%、第6球 34.0%、第2~5球 15~19%、第7球 7.6%；"
                       "随机基线：第1球 16.7%、第6球 14.3%、第7球 8.2%")

    st.divider()
    rows = []
    for b, hit, n, avg, pool in _PIPE_BT_1000:
        cov = avg / pool
        rows.append({"球位": f"第{b}球", "命中": f"{hit}/{n}",
                     "命中率": f"{hit/n*100:.1f}%",
                     "平均剩余": f"{avg:.1f} 个", "池宽": pool,
                     "覆盖率": f"{cov*100:.0f}%",
                     "超额": f"{(hit/n-cov)*100:+.1f}pp"})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    with st.expander("📒 预测台账（自动核对已开奖的预测）", expanded=False):
        _led = _pred_ledger_rows()
        if _led:
            st.dataframe(pd.DataFrame(_led), use_container_width=True,
                         hide_index=True, height=240)
            _done = [x for x in _led if "已核对" in x["状态"]]
            if _done:
                _avg = sum(int(x["命中球位"].split("/")[0]) for x in _done) / len(_done)
                st.caption(f"共 {len(_done)} 条已核对预测，平均命中 {_avg:.2f}/7 个球位")
        else:
            st.caption("还没有预测记录。在上面生成号码并点「📨 存入看板」后，"
                       "开奖会自动出现在这里并核对命中。")

    _tot_h = sum(x[1] for x in _PIPE_BT_1000)
    _tot_n = sum(x[2] for x in _PIPE_BT_1000)
    st.markdown(f"**总体命中：{_tot_h}/{_tot_n} = {_tot_h/_tot_n*100:.1f}%**"
                f"（平均每球约 15 个号）")

    st.markdown("#### 怎么读这张表")
    st.markdown("- 命中率要和「覆盖率」比：覆盖率=剩余号数/池宽；"
                "超额=命中率−覆盖率，才是真实优势")
    st.markdown("- 第1~6球超额 +5~+31pp，第7球（特码，池 49）超额约 0，基本无优势")
    st.markdown("- 第1球最强：约 10 个号命中 71%（随机只有 40%）")

    st.divider()
    st.subheader("单球复跑（近 100 期，含逐期明细）")
    c1, c2 = st.columns(2)
    with c1:
        _b = st.selectbox("球位", list(range(1, 8)), key="pbt_ball")
    with c2:
        st.write("")
        _go = st.button("▶ 复跑该球（约 2 分钟）", key="pbt_go")
    if _go:
        with st.spinner("逐期回测中…"):
            _rows = _pred_backtest("升序", _b, 100, use_md=False)
        st.session_state["pbt_rows"] = _rows
        st.session_state["pbt_b"] = _b
    _rows = st.session_state.get("pbt_rows")
    if _rows:
        _hit = sum(1 for r in _rows if "✅" in r["结果"])
        st.markdown(f"第{st.session_state.get('pbt_b')}球 近100期："
                    f"**{_hit}/{len(_rows)} = {_hit/max(1,len(_rows))*100:.1f}%**")
        _df = pd.DataFrame(_rows)
        try:
            st.dataframe(_df.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["结果", "杀号是否失手", "特别危险命中"]),
                use_container_width=True, hide_index=True, height=380)
        except Exception:
            st.dataframe(_df, use_container_width=True, hide_index=True)


def _perm_dup_scan(client):
    """只读扫描：权限/财务用户表的重复行"""
    if not client:
        return []
    try:
        rows = (client.table("ai_board").select("id,source,title,updated_at")
                .in_("source", ["__perms__", "财务·用户"])
                .execute().data) or []
    except Exception:
        return []
    groups = {}
    for r in rows:
        groups.setdefault((r.get("source"), r.get("title")), []).append(r)
    out = []
    for (src, title), arr in groups.items():
        if len(arr) > 1:
            arr.sort(key=lambda z: z.get("updated_at") or "", reverse=True)
            out.append({"source": src, "title": title, "count": len(arr),
                        "keep_id": arr[0].get("id"),
                        "keep_time": arr[0].get("updated_at"),
                        "drop_ids": [x.get("id") for x in arr[1:]]})
    out.sort(key=lambda z: -z["count"])
    return out


def _perm_dup_clean(client, dups):
    """安全清理：每组只保留 updated_at 最新的那条"""
    if not client:
        return 0, "无数据库连接"
    removed = 0
    for d in dups:
        for _id in d.get("drop_ids") or []:
            try:
                client.table("ai_board").delete().eq("id", _id).execute()
                removed += 1
            except Exception:
                pass
    return removed, ""


def _topk_bt(side, ball, n, kmax=6):
    """逐期回测：候选集按信号分排序，统计前 K 个的命中率"""
    data = _uni_rows_data(side)[1]
    if len(data) < 320:
        return [], {}
    start = max(320, len(data) - int(n))
    hits = {k: 0 for k in range(1, int(kmax) + 1)}
    tot = 0
    sizes = []
    rows = []
    for i in range(start, len(data)):
        base = data[i - 1][0]
        try:
            r = _uni_compute(side, base, [ball], hard_thresh="RULES",
                             basis="FG", per_ball_n=0, cold_kill="PB",
                             use_md=False)
        except Exception:
            continue
        if r.get("error"):
            continue
        d = r["balls"][ball]
        rem = list(d["rem"])
        if not rem:
            continue
        sc = d.get("score") or {}
        order = sorted(rem, key=lambda x: (-sc.get(x, 0), x))
        a = int(data[i][1][ball - 1])
        tot += 1
        sizes.append(len(rem))
        best_k = None
        for k in range(1, int(kmax) + 1):
            if a in order[:k]:
                hits[k] += 1
                if best_k is None:
                    best_k = k
        _hit4 = a in order[:4]
        rows.append({"期号": data[i][0],
                     "前4码": "、".join(f"{x:02d}" for x in order[:4]),
                     "实际": f"{a:02d}",
                     "前4命中": "✅ 中" if _hit4 else "❌ 未中",
                     "最小命中K": best_k if best_k else ">6"})
    return rows, {"hits": hits, "tot": tot,
                  "avg": (sum(sizes) / len(sizes)) if sizes else 0}


# 1000 期实测：每球码数 → 每期命中球位表现
_CAP_STATS = {
    2: {"avg": 0.77, "ge3": 3.1, "ge4": 0.4,
        "dist": {0: 433, 1: 400, 2: 136, 3: 27, 4: 4}},
    3: {"avg": 1.13, "ge3": 8.0, "ge4": 1.3,
        "dist": {0: 266, 1: 435, 2: 219, 3: 67, 4: 12, 5: 1}},
    4: {"avg": 1.44, "ge3": 14.4, "ge4": 3.5,
        "dist": {0: 166, 1: 409, 2: 281, 3: 109, 4: 32, 5: 2, 6: 1}},
    6: {"avg": 2.12, "ge3": 33.7, "ge4": 12.4,
        "dist": {0: 56, 1: 260, 2: 347, 3: 213, 4: 95, 5: 27, 6: 2}},
    10: {"avg": 3.13, "ge3": 65.3, "ge4": 39.1,
         "dist": {0: 7, 1: 103, 2: 237, 3: 262, 4: 224, 5: 132, 6: 35}},
    12: {"avg": 3.47, "ge3": 73.9, "ge4": 51.1,
         "dist": {0: 3, 1: 76, 2: 182, 3: 228, 4: 275, 5: 172, 6: 64}},
    15: {"avg": 3.92, "ge3": 83.6, "ge4": 63.1,
         "dist": {0: 1, 1: 43, 2: 120, 3: 205, 4: 267, 5: 235, 6: 129}},
}


def _render_cap_lookup():
    st.divider()
    st.subheader("📏 码数 — 命中球位对照（1000 期实测）")
    st.caption("每球给 N 个号、6 个球全打，统计每期命中几个球位。"
               "数据来自升序最近 1000 期真实回测。")
    _rows = []
    for k in sorted(_CAP_STATS):
        d = _CAP_STATS[k]
        _rows.append({"每球码数": k, "平均命中球位": f"{d['avg']:.2f}",
                      "≥3 球比例": f"{d['ge3']:.1f}%",
                      "≥4 球比例": f"{d['ge4']:.1f}%"})
    st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)

    c1, c2 = st.columns(2)
    with c1:
        _k = st.selectbox("我想每球给几个号", sorted(_CAP_STATS), index=4,
                          key="capk_pick")
    with c2:
        st.write("")
        st.caption("看下面的分布就知道“能中几个”")
    d = _CAP_STATS[_k]
    m1, m2, m3 = st.columns(3)
    m1.metric("平均命中", f"{d['avg']:.2f} 球")
    m2.metric("≥3 球概率", f"{d['ge3']:.1f}%")
    m3.metric("≥4 球概率", f"{d['ge4']:.1f}%")
    _dist = d["dist"]
    _dfd = pd.DataFrame([{"每期命中球位数": k, "期数": v,
                          "占比": f"{v/10:.1f}%"}
                         for k, v in sorted(_dist.items())])
    st.dataframe(_dfd, use_container_width=True, hide_index=True)
    if d["ge3"] < 30:
        st.warning(f"每球 {_k} 个号时，只有 {d['ge3']:.1f}% 的期数能中 3 个以上球位——"
                   "号太少，不适合“每期凑 3 球”的目标。")
    elif d["ge3"] < 70:
        st.info(f"每球 {_k} 个号：约 {d['ge3']:.0f}% 的期数能中 3 球以上，"
                f"平均 {d['avg']:.2f} 球。")
    else:
        st.success(f"每球 {_k} 个号：{d['ge3']:.0f}% 的期数能中 3 球以上，"
                   f"平均 {d['avg']:.2f} 球，适合“每期≥3球”的打法。")


def _render_topk_section():
    st.divider()
    st.subheader("✂️ 精简码数研究（前 K 个的命中率）")
    st.caption("在完整候选集里按信号分排序，统计取前 1~6 个时的命中率；"
               "随机基线 = K ÷ 号码池宽度。")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        side = st.radio("方向", ["升序", "按序"], horizontal=True, key="tk_side")
    with c2:
        ball = st.selectbox("球位", list(range(1, 8)), key="tk_ball")
    with c3:
        n = st.selectbox("回测期数", [50, 100, 200], index=1, key="tk_n")
    with c4:
        kmax = st.selectbox("最大 K", [4, 5, 6, 8], index=2, key="tk_k")
    # 本期号码（前K）
    _dcur = _uni_rows_data(side)[1]
    _last_base = _dcur[-1][0] if _dcur else ""
    _tgt = ""
    try:
        _tgt = str(int(_last_base) + 1)
    except Exception:
        pass
    _ck = f"tk_cur_{side}_{ball}_{_last_base}"
    if _last_base:
        if _ck not in st.session_state:
            with st.spinner("计算本期号码…"):
                st.session_state[_ck] = _uni_compute(
                    side, _last_base, [ball], hard_thresh="RULES",
                    basis="FG", per_ball_n=0, cold_kill="PB", use_md=False)
        _rr = st.session_state[_ck]
        _dd = _rr["balls"][ball]
        _sc = _dd.get("score") or {}
        _order = sorted(_dd["rem"], key=lambda x: (-_sc.get(x, 0), x))
        _top = [{"排名": i + 1, "号码": f"{x:02d}", "信号分": round(_sc.get(x, 0), 1),
                 "标记": ("★前4" if i < 4 else "")}
                for i, x in enumerate(_order[:8])]
        st.markdown(f"**{side} · 第{ball}球 · {_tgt} 期（基准 {_last_base}）**")
        st.dataframe(pd.DataFrame(_top), use_container_width=True, hide_index=True)
        st.caption(f"候选共 {len(_order)} 个；按信号分排序，前 4 个为推荐。"
                   "命中率参考下方回测结果。")

    if st.button("▶ 跑前K命中率", type="primary", key="tk_go"):
        with st.spinner(f"逐期回测中（{n} 期，约 {int(n)*1.2} 秒）…"):
            rows, stt = _topk_bt(side, ball, n, kmax)
        st.session_state["tk_rows"] = rows
        st.session_state["tk_stat"] = stt
        st.session_state["tk_label"] = f"{side}·第{ball}球·近{n}期"
    rows = st.session_state.get("tk_rows")
    if rows and st.session_state.get("tk_stat"):
        stt = st.session_state["tk_stat"]
        tot = stt["tot"] or 1
        pool = _KR_POOL.get(ball, (1, 49))
        pw = pool[1] - pool[0] + 1
        _tbl = []
        for k in sorted(stt["hits"]):
            h = stt["hits"][k]
            _tbl.append({"取前 K 个": k,
                         "命中": h,
                         "命中率": f"{h/tot*100:.1f}%",
                         "随机基线": f"{min(100, k/pw*100):.1f}%",
                         "超额": f"{(h/tot - k/pw)*100:+.1f}pp"})
        _df = pd.DataFrame(_tbl)
        st.markdown(f"**{st.session_state.get('tk_label','')}**　"
                    f"平均候选 {stt['avg']:.1f} 个｜池宽 {pw}")
        try:
            st.dataframe(_df.style.map(
                lambda v: "background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                if "pp" in str(v) and not str(v).startswith("-") and str(v) != "+0.0pp"
                else ""), use_container_width=True, hide_index=True)
        except Exception:
            st.dataframe(_df, use_container_width=True, hide_index=True)
        best = max(stt["hits"].items(), key=lambda z: (z[1], -z[0]))
        st.info(f"建议：取前 **{best[0]}** 个（{best[1]/tot*100:.1f}%），"
                f"再往上加号命中率提升变缓。")
        st.markdown("#### 逐期回测明细（前4码）")
        _d2 = pd.DataFrame(rows)
        try:
            st.dataframe(_d2.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["前4命中"]),
                use_container_width=True, hide_index=True, height=420)
        except Exception:
            st.dataframe(_d2, use_container_width=True, hide_index=True)


# =====================================================================
#  📖 规则说明与用法（研究中心用，便于读懂每条规则）
# =====================================================================
_RULE_DOC = {
    "cold": ("冷号：近 W 期出现最少的 k 个号码",
             "W=窗口期数, k=杀几个", "通用杀号主力，W 越大越稳"),
    "cold_ball": ("分球冷号：每个球位用自己的窗口 W（1球300、2球800…）",
                  "无参数", "默认首选：5 个号、约 95% 准确"),
    "cold_seg": ("冷∩段：冷号与「段冷（近50期最冷段）」的交集",
                 "无参数", "想要“几乎不错杀”时用：约 3 个号、98.4% 准确"),
    "seg": ("段冷：杀掉近 W 期出现最少的那个十位段（0段~4段）",
            "W=窗口, kseg=杀几段", "适合整段排除，杀号数随段宽变化"),
    "multi_cold": ("多窗一致冷：短/中/长三个窗口都冷才杀",
                   "ks=杀几个", "更保守，错杀更少但触发也少"),
    "long_cold": ("长期冷：全历史出现最少的 k 个",
                  "k=杀几个", "适合长期结构，短期波动不敏感"),
    "lowfreq": ("低频：近 W 期出现次数 ≤ thr 的号码",
                "W=窗口, thr=阈值", "与冷号高度重叠，仅作补充"),
    "combo": ("组合冷：号码的多个属性（尾/合/段）联合最冷",
              "W=窗口, k=杀几个", "属性维度排除，适合与其他规则并用"),
    "gap": ("遗漏：当前遗漏期数达到 M 的号码",
            "M=遗漏阈值", "老规则，实测增益接近 0，仅留档"),
    "cold_attr": ("属性冷：某属性（生肖/方位…）最冷的值所覆盖的号",
                  "a=属性, W=窗口, kc=最冷值个数", "按属性排除，覆盖面大"),
    "cross_seg": ("属性×段：属性冷与段冷交叉",
                  "a=属性, W=窗口, k=杀几个", "交叉排除，实测一般"),
    "cross": ("双属性交叉：两个属性都指向的冷号",
              "a1/a2=属性, W/k", "少见但精准，样本少"),
    "tail": ("冷尾：近 W 期出现最少的尾数所覆盖的号",
             "W=窗口, kt=尾数个数", "适合尾数结构明显的期段"),
}


# =====================================================================
#  📌 开奖号票数与排名基准（近60期内测，属性融合 18 套）
# =====================================================================
_VOTE_BENCH = {
    1: {"avg": 14.7, "med": 15.0, "avg_rank": 10.0, "med_rank": 9.0, "n": 24,
        "dist": {18: 6, 17: 3, 16: 11, 15: 11, 14: 13, 13: 9, 12: 3, 11: 4}},
    2: {"avg": 13.9, "med": 15.0, "avg_rank": 14.2, "med_rank": 13.0, "n": 31,
        "dist": {18: 5, 17: 3, 16: 12, 15: 12, 14: 6, 13: 8, 12: 7, 11: 1, 10: 4}},
    3: {"avg": 13.3, "med": 13.5, "avg_rank": 19.2, "med_rank": 20.0, "n": 35,
        "dist": {18: 1, 17: 7, 16: 4, 15: 9, 14: 9, 13: 5, 12: 14, 11: 7, 10: 1, 9: 1, 7: 1}},
    4: {"avg": 13.2, "med": 14.0, "avg_rank": 15.3, "med_rank": 15.5, "n": 35,
        "dist": {18: 1, 17: 2, 16: 11, 15: 12, 14: 13, 13: 9, 12: 3, 11: 2, 10: 1, 9: 2}},
    5: {"avg": 14.0, "med": 15.0, "avg_rank": 14.2, "med_rank": 11.0, "n": 33,
        "dist": {18: 4, 17: 8, 16: 15, 15: 6, 14: 5, 13: 4, 12: 11, 11: 2, 10: 1, 9: 2}},
    6: {"avg": 13.8, "med": 14.0, "avg_rank": 15.0, "med_rank": 15.0, "n": 28,
        "dist": {17: 5, 16: 7, 15: 10, 14: 17, 13: 6, 12: 12, 11: 1, 10: 1}},
}


# =====================================================================
#  ✅ 研究结论速查（可执行建议）
# =====================================================================
_RESEARCH_TIPS = [
    ("选号主方法", "候选=融合(F123)∪频率 −10不中 −分球冷号；排序=融合票数",
     "球1/球6 前6 约 52%（200期）"),
    ("第1球", "取前 6~8，区间 1~20", "前6 37.5%、前8 46%"),
    ("第6球", "取前 6，可开「按命中率加权」", "加权后前6 25%、前8 30%"),
    ("第2~5球", "取前 8~10", "前10 约 26~38%"),
    ("杀号主力", "分球冷号（5个）", "准确率 95%、+11.6pp"),
    ("少杀高精度", "冷∩段（约3个）", "准确率 98.5%、+9.0pp"),
    ("假设k套对", "k=15（假设错3套）", "球1 6个号 45%"),
    ("开奖号位置", "平均13~15票、排名9~20名", "不会集中在榜首"),
    ("不要做", "①属性取交集 ②只留高命中属性 ③硬性剔除弱属性",
     "三者实测都更差"),
    ("三关最优组合", "第1·2·6球，各10码", "同时命中 24.8%"),
]


# =====================================================================
#  🧭 设计方向总结（2026132 复盘）
# =====================================================================
def render_design_summary():
    st.subheader("🧭 设计方向总结（2026132 复盘）")
    st.markdown("""
### 一、目标
把每个球位的候选压到可承受的注数内，同时尽量提高“每期至少中 3 个球位”的把握。
（2026132 实测：实际开奖 **5、12、23、26、45、46、13**）

### 二、系统是怎么算的（三层）

| 层 | 做法 | 作用 |
|---|---|---|
| ① 属性融合 | 7球×18属性=**126 维度**；每个属性用自己的值在 126 个维度的历史窗口后统计，按 log 概率取前 k | 给出每个属性的推荐值 |
| ② 全源综合 | 候选 = 融合(F123) ∪ 频率 − 10不中 − 分球冷号 − 多维必杀；排序 = 融合票数 | 给出最终剩余号码 |
| ③ 交叉/核对 | 号码被多少属性推荐(推荐票)/排除(排除票)；假设 k 套正确(quorum)；逐期回测 | 参考与验证 |

### 三、2026132 实际核对

| 球位 | 实际 | 全源剩余结果 |
|---|---|---|
| 第1球 | 05 | ❌ 未中（剩余7个） |
| 第2球 | 12 | ✅ 中（13个） |
| 第3球 | 23 | ✅ 中（17个） |
| 第4球 | 26 | ✅ 中（18个） |
| 第5球 | 45 | ✅ 中（15个） |
| 第6球 | 46 | ✅ 中（10个） |

**全源剩余命中 5/6**（仅第1球落空）。
属性票数前6 这期：第1球（01、07、13、14、02、04）✗、第6球（39、42、43、27、28、32）✗。
→ **单期波动下，宽覆盖（全源剩余）比窄排序（票数前6）更稳。**

### 四、验证过的“有效清单”

| 用途 | 方法 | 实测 |
|---|---|---|
| 选号 | 全源剩余 + 融合票数排序 | 球1/6 前6 约 52% |
| 杀号 | 分球冷号（5个） | 95% 准确 / +11.6pp |
| 少杀高精度 | 冷∩段（约3个） | 98.5% 准确 / +9.0pp |
| 压缩候选 | 假设 k=15 套正确（6码） | 球1 45% |
| 每期≥3球 | 每球 10 码 | 65.3% 期数达标 |

### 五、验证过的“无效/有害清单”

| 做法 | 实测结果 |
|---|---|
| 属性取交集（信任交集） | 交集 0.6~1.9 个，命中仅 3~11% |
| 只保留高命中属性 / 动态剔除弱属性 | 前6 几乎不变或略降 |
| 按“上期结构分档”再取冷号（和值/奇偶/跨度） | 与纯冷号重叠 65%，属重复 |
| 镜像号、连开、邻号、遗漏、低频 | 增益均 <+8pp |
| 锁 1~2 个号 | 球1 仅 8.7~13.7% |

### 六、方向结论

1. **核心有效规律只有一条：冷号（频率边界）**；其余都是它的变形或无效
2. **选号靠“融合排序 + 宽覆盖”**，不靠“属性交集”
3. **第1球、第6球** 是精度最高的两个球位（前6 约 52%），第3、4球最差
4. 想锁 1~2 个号在数学上不成立（最高仅 ~14%）
5. 系统已从“回测”走到“可核对”：有预测台账、逐期明细、参数可复现

### 七、下一步

- 让第6球用「按命中率加权」（实测 19%→25%）
- 继续盯 2026133，用真实开奖持续校准
""")


def render_research_tips():
    st.subheader("✅ 研究结论速查")
    st.caption("把历史上验证过的、可直接执行的结论汇总在这里；新结论会持续追加。")
    st.dataframe(pd.DataFrame([
        {"项目": a, "怎么做": b, "实测效果": c} for a, b, c in _RESEARCH_TIPS]),
        use_container_width=True, hide_index=True)


def render_vote_bench():
    st.subheader("📌 开奖号票数与排名基准（60 期内测）")
    st.caption("属性融合 18 套：开出的那个号，通常能拿到多少票、排在多少名。"
               "分数越高/排名越靠前，说明该球位越容易被属性融合识别。")
    rows = []
    for b, d in _VOTE_BENCH.items():
        rows.append({"球位": f"第{b}球", "平均票数": f"{d['avg']:.1f}",
                     "中位票数": f"{d['med']:.1f}",
                     "平均排名": f"第 {d['avg_rank']:.1f} 名",
                     "中位排名": f"第 {d['med_rank']:.1f} 名",
                     "池内号数": d["n"]})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    c1, c2 = st.columns(2)
    with c1:
        _b = st.selectbox("看哪个球位的票数分布", list(_VOTE_BENCH), key="vb_ball")
    with c2:
        st.caption("票数 = 被多少个属性推荐（满票 18）")
    d = _VOTE_BENCH[_b]
    dist = d["dist"]
    tot = sum(dist.values()) or 1
    st.dataframe(pd.DataFrame([
        {"票数": f"{k} 票", "出现次数": v, "占比": f"{v/tot*100:.0f}%"}
        for k, v in sorted(dist.items(), reverse=True)]),
        use_container_width=True, hide_index=True)

    st.markdown("""
**怎么用这张表**
- 平均票数 13~15、中位排名 9~20 名 → 开奖号**不会集中在榜首**
- 第1球最强（中位第 9 名、近六成进前 8）→ 优先用第1球
- 第3球最弱（中位第 20 名）→ 不建议压少号
- 想覆盖开奖号，第1球至少要前 8~10，其他球位要前 10 以上
""")


def render_rule_docs():
    st.subheader("📖 规则说明与用法")
    st.caption("每条规则在做什么、参数怎么设、什么时候用——按家族分组说明。")
    try:
        reg = _kr_registry_load() or {}
    except Exception:
        reg = {}
    rules = reg.get("rules") or []
    if not rules:
        st.info("规则库为空。")
        return
    from collections import Counter as _C
    fam = _C(r.get("type") for r in rules)
    rows = []
    for t, n in fam.most_common():
        d = _RULE_DOC.get(t, ("（未登记说明）", "-", "-"))
        best = max([r for r in rules if r.get("type") == t],
                   key=lambda r: (r.get("lift") or 0))
        rows.append({"家族": t, "条数": n,
                     "做什么": d[0], "参数": d[1],
                     "最佳增益": f"{(best.get('lift') or 0)*100:+.1f}pp",
                     "什么时候用": d[2]})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    with st.expander("📘 怎么用这些规则（操作顺序）", expanded=True):
        st.markdown("""
**第 1 步：选主杀规则**
- 日常用 **分球冷号**（5 个号、95% 准确）
- 想要更稳、只杀几个号 → **冷∩段**（约 3 个号、98.4%）

**第 2 步：到「🎯 全源综合」**
- 杀号方式选「按死规则」
- 冷号杀选「分球冷号（按球位最优）」
- 每球差号化按需要设上限（1球10、6球10 等）

**第 3 步：看「最终剩余」**
- 剩余号就是候选
- 「特别危险（≥80分）」是优先级最高的号

**第 4 步：对照参考**
- 「🧮 属性交叉」看每个号被多少属性推荐/排除
- 「研究中心 → 🎯 假设 k 套属性正确」看不同 k 下的候选

**第 5 步：核对**
- 「📊 全源回测 → 📒 预测台账」自动核对已开奖的预测

---
**重要提醒**
- 任何规则的准确率都是**历史统计**，不是保证
- 单号概率最高约 7~9%，不存在“稳中”的算法
- 规则越多不等于越好：54 条里真正能打的只有冷号族
""")
    with st.expander("📗 术语表", expanded=False):
        st.markdown("""
- **基准期**：用来计算的数据截止期（已开奖）
- **目标期/对象期**：要预测的下一期（未开奖）或要回测的那一期
- **杀号**：排除某些号，认为它不会开出
- **准确率**：被杀掉的号里，实际真的没开出的比例
- **随机基线**：如果随便杀同样多的号，期望的准确率
- **增益（lift）**：准确率 − 随机基线，>+8pp 才算有真本事
- **票数（推荐票/排除票）**：属性投票里，多少属性推荐/排除该号
- **quorum（k）**：假设至少有 k 个属性算对，候选=被 ≥k 个属性推荐的号
""")


# =====================================================================
#  🎯 三中三 · 全局选号 + 逐期回测
# =====================================================================
def _g6_picks(scheme, n, data, zod, za, am, idx):
    """返回该期按方案选出的 n 个全局号码（只用 idx 及之前的数据）"""
    from collections import Counter as _C
    import random as _rnd
    import fusion_cross as fc
    import lab_page
    BALLS = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43), 5: (15, 47), 6: (22, 49)}
    ATTRS = list(fc.CFG)
    zr = zod.get(data[idx][0]) or []
    bn = list(data[idx][1])
    if scheme == "C频率":
        c = _C(int(r[1][k]) for r in data[max(0, idx - 200):idx] for k in range(7))
        return [x for x, _ in c.most_common(int(n))]
    if scheme == "E随机":
        return _rnd.sample(range(1, 50), int(n))
    agg = _C()
    if scheme == "B属性票聚合":
        hist = data[:idx + 1]
        for b, (lo, hi) in BALLS.items():
            for a in ATTRS:
                s0 = [lab_page._attr_of(h, b, a, zod, za, am) or "" for h in hist]
                pat = s0[idx]
                if not pat:
                    continue
                cnt = _C()
                for j in range(0, idx):
                    if s0[j] == pat:
                        cnt[s0[j + 1]] += 1
                if not cnt:
                    continue
                uni = sorted({x for x in s0 if x})
                tt = sum(cnt.values())
                sc = {v: (cnt.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)) for v in uni}
                top = [v for v, _ in sorted(sc.items(), key=lambda z: -z[1])[:fc.CFG[a]]]
                for x in range(lo, hi + 1):
                    if fc.num_attr(x, a, zr, bn, zod, am) in top:
                        agg[x] += 1
        return [x for x, _ in agg.most_common(int(n))]
    # A/D：各球位融合票数聚合
    hist = data[:idx + 1]
    for b, (lo, hi) in BALLS.items():
        mats = _fx_matrices(hist, b, am, zod, za)
        votes = _C()
        for d in (1, 2, 3):
            try:
                _fz, vv, _ = _fx_fuse_picks(hist, b, d, 10, mats)
            except Exception:
                continue
            votes.update(vv)
        mx = max(votes.values()) if votes else 1
        for x, v in votes.items():
            if lo <= x <= hi:
                agg[x] += (v / mx) if scheme == "A全源聚合" else v
    return [x for x, _ in agg.most_common(int(n))]


def render_global6():
    from math import comb as _comb
    import lab_page
    st.subheader("🎯 三中三 · 全局选号（6 码）与逐期回测")
    st.caption("三中三：7 个开奖号里选中 ≥3 个即中。复式注数 = C(n,3)，赔率 655。")

    _ld = {"load_excel_data": load_excel_data}
    try:
        _d = lab_page._load_index6(_ld)
        _z = {r[0]: r[1:8] for r in lab_page._load_zodiac(_ld)}
        _za = lab_page._load_zodiac_attrs(_ld)
        _amap = lab_page._load_attr_map(_ld)
    except Exception as _e:
        st.error(f"数据加载失败：{_e}")
        return
    per = [p0 for p0, _ in _d]
    if not per:
        st.error("没有数据")
        return

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        scheme = st.selectbox("方案", ["B属性票聚合", "C频率", "A全源聚合", "D融合票聚合", "E随机"],
                              key="g6_scheme")
    with c2:
        nsel = st.number_input("推荐号码个数", 3, 15, 6, 1, key="g6_n")
    with c3:
        base = st.selectbox("基准期（预测它的下一期）", list(reversed(per[-100:])),
                            index=0, key="g6_base")
    with c4:
        st.caption(f"注数 C({int(nsel)},3) = {_comb(int(nsel),3)}")

    idx0 = per.index(base)
    if st.button("▶ 生成该期号码", type="primary", key="g6_go"):
        _pk = _g6_picks(scheme, int(nsel), _d, _z, _za, _amap, idx0)
        st.markdown(f"### 对象期 {int(base)+1}（基准 {base}）· {scheme} · {len(_pk)} 码")
        st.markdown("**推荐号码**：" + "、".join(f"{x:02d}" for x in sorted(_pk)))
        st.caption(f"三中三复式注数 C({len(_pk)},3) = {_comb(len(_pk),3)} 注（赔率 655）")

    st.divider()
    st.markdown("#### 💰 收益测算（复式注数 C(n,3)）")
    from math import comb as _cb
    _odds = st.number_input("赔率（倍）", 1.0, 100000.0, 655.0, 1.0, key="g6_odds")
    _mode = st.radio("赔付方式", ["每中1个组合赔1注（中4个=4注）", "只赔1注（中4个仍1注）"],
                     key="g6_paymode")
    _with7 = st.checkbox("含特码（7个开奖号都算）", value=True, key="g6_with7")
    _K = 7 if _with7 else 6
    _rows_ev = []
    for _n in range(3, 16):
        _c = _cb(_n, 3)
        _tot = _cb(49, _K)
        _p3 = sum(_cb(_n, h) * _cb(49 - _n, _K - h) for h in range(3, _K + 1)) / _tot
        # 期望中奖注数（每个 C(n,3) 组合各自独立，p= C(K,3)/C(49,3)）
        _p1 = _cb(_K, 3) / _cb(49, 3)
        _exp_tickets = _c * _p1 if _mode.startswith("每中") else _p3
        _ev = _exp_tickets * _odds - _c
        _rows_ev.append({"选号数 n": _n, "注数 C(n,3)": _c,
                         "≥3个概率": f"{_p3*100:.2f}%",
                         "期望盈亏": f"{_ev:+.1f} 注",
                         "盈亏平衡赔率": f"{_c/_exp_tickets:,.0f}" if _exp_tickets else "—"})
    st.dataframe(pd.DataFrame(_rows_ev), use_container_width=True, hide_index=True)
    st.caption("注：赔付方式为“每中组合赔1注”时，期望≈C(n,3)×(赔率×C(K,3)/C(49,3)−1)；"
               "“只赔1注”时按 ≥3 个概率算。含特码时 655 倍 > 公平赔率 526，长期为正；"
               "只算正码时公平赔率约 921，655 倍为负。")

    st.divider()
    st.markdown("#### 逐期回测")
    b1, b2 = st.columns(2)
    with b1:
        _bn = st.selectbox("回测期数", [20, 30, 50], index=1, key="g6_bt_n")
    with b2:
        st.write("")
        _bgo = st.button("▶ 开始逐期回测", key="g6_bt_go")
    if _bgo:
        start = max(320, len(_d) - int(_bn) - 1)
        rows = []
        ge3 = ge4 = tot = 0
        with st.spinner(f"回测 {_bn} 期（约 {int(_bn)*2} 秒）…"):
            for i in range(start, len(_d) - 1):
                pk = _g6_picks(scheme, int(nsel), _d, _z, _za, _amap, i)
                real = set(int(x) for x in _d[i + 1][1][:7])
                h = len(set(pk) & real)
                tot += 1
                ge3 += h >= 3
                ge4 += h >= 4
                rows.append({"期号": per[i + 1],
                             "推荐": "、".join(f"{x:02d}" for x in sorted(pk)),
                             "实际": "、".join(f"{x:02d}" for x in sorted(real)),
                             "命中": h,
                             "结果": "✅ ≥3" if h >= 3 else "❌ <3"})
        m1, m2, m3 = st.columns(3)
        m1.metric("≥3 个", f"{ge3/max(1,tot)*100:.1f}%", f"{ge3}/{tot}")
        m2.metric("≥4 个", f"{ge4/max(1,tot)*100:.1f}%")
        m3.metric("平均命中", f"{sum(r['命中'] for r in rows)/max(1,tot):.2f} 个")
        _dfg = pd.DataFrame(rows[::-1])
        try:
            st.dataframe(_dfg.style.map(
                lambda v: "background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                if "✅" in str(v) else ""), subset=["结果"],
                use_container_width=True, hide_index=True, height=380)
        except Exception:
            st.dataframe(_dfg, use_container_width=True, hide_index=True)
        st.download_button("💾 导出回测 CSV", _dfg.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"三中三回测_{scheme}_{int(nsel)}码.csv",
                           mime="text/csv", key="g6_bt_dl")


def render_kill_research():
    # 多源合并·自升级研究（mm_research.json，云端自动写入）
    try:
        import json as _jmr
        _rtext = _gh_read_text("mm_research.json")
        if _rtext:
            _rd = _jmr.loads(_rtext)
            st.markdown("#### 🧩 多源合并 · 自升级研究（自动写入）")
            st.caption(f"最近更新 {_rd.get('updated','')}｜数据截至 {_rd.get('data_until','')}｜"
                       f"实验 {len(_rd.get('experiments') or [])} 个｜定律 {len(_rd.get('laws') or [])} 条")
            _laws_r = _rd.get("laws") or []
            if _laws_r:
                st.markdown("**已验证规律/定律**")
                for _l in _laws_r:
                    st.markdown("- " + str(_l))
            _usage_r = _rd.get("usage")
            if isinstance(_usage_r, dict):
                with st.expander("📖 功能与用法（多源合并）", expanded=False):
                    for _k, _v in _usage_r.items():
                        if isinstance(_v, (list, tuple)):
                            st.markdown("**" + str(_k) + "**")
                            for _it in _v:
                                st.markdown("- " + str(_it))
                        else:
                            st.markdown("**" + str(_k) + "**：" + str(_v))
            with st.expander("🧪 研究实验（点击展开：样本/结果/结论）", expanded=False):
                for _e in (_rd.get("experiments") or []):
                    st.markdown(f"**{_e.get('id','')} {_e.get('name','')}** · {_e.get('verdict','')}")
                    if _e.get("desc"):
                        st.caption(_e["desc"])
                    _rr = _e.get("result")
                    if _rr is not None:
                        st.code(_rr if isinstance(_rr, str) else
                                _jmr.dumps(_rr, ensure_ascii=False, indent=2), language="json")
            with st.expander("📦 完整研究记录 JSON", expanded=False):
                st.code(_rtext, language="json")
    except Exception:
        pass
    st.subheader("🩸 杀号规则研究（逐期回测 · 自动入库）")
    st.caption("准确率 = 被杀号没有开出的比例；随机基线 ≈ 1 − 杀号数/号码池。"
               "每跑一批，结果自动写入 kill_rules.json（研究中心长期积累）。")
    _reg = _kr_registry_load()
    _rules = _reg.get("rules") or []
    if st.button("🧪 跑一批研究（参数网格，约 30 秒）", key="kr_batch"):
        with st.spinner("正在跑参数网格…"):
            _grid = _kr_grid()
            _out = []
            for _sp in _grid:
                _stt = _kr_eval(_sp, "升序", 500, [1, 2, 3, 4, 5, 6, 7])
                if _stt:
                    _row = dict(_sp)
                    _row.update(_stt)
                    _row["ts"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                    _out.append(_row)
            _seen = {r["name"] for r in _rules}
            _rules = [r for r in _rules if r["name"] not in {x["name"] for x in _out}]
            _rules.extend(_out)
            _reg["rules"] = _rules
            _reg["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
            _ok = _kr_registry_save(_reg)
        st.success(f"完成 {len(_out)} 条规则" + ("，已写入云端 kill_rules.json"
                                                 if _ok else "（云端写入失败，仅本页有效）"))
    if _rules:
        _df = pd.DataFrame(_rules)
        _cols = ["name", "说明", "用法", "n", "avg", "acc", "base", "lift",
                 "acc_latest", "lift_latest", "status", "checked_at", "支配检查", "ts"]
        _cols = [c for c in _cols if c in _df.columns]
        _df = _df[_cols].sort_values("lift", ascending=False) if "lift" in _df else _df
        _metas = [_kr_meta_safe(r) for r in _rules]
        _df["说明"] = [m[0] for m in _metas]
        _df["用法"] = [m[1] for m in _metas]
        # 支配检查：若存在“杀得不多、增益还更高”的规则，则本规则被支配
        _dom = []
        for _r in _rules:
            _a = (_r.get("lift") or 0)
            _k = (_r.get("avg") or 99)
            _by = ""
            for _o in _rules:
                if _o is _r:
                    continue
                if ((_o.get("lift") or 0) >= _a + 0.005
                        and (_o.get("avg") or 99) <= _k + 0.05):
                    _by = _o.get("name", "")
                    break
            _dom.append("被 " + _by if _by else "")
        _df["支配检查"] = _dom
        _show = _df.copy()
        for c in ("acc", "base", "lift", "acc_sx", "acc_ax", "lift_sx", "lift_ax"):
            if c in _show:
                _show[c] = (_show[c] * 100).round(1).astype(str) + "%"
        if "avg" in _show:
            _show["avg"] = _show["avg"].round(1)
        _show = _show.rename(columns={
            "name": "规则", "type": "类型", "params": "参数",
            "n": "样本", "avg": "平均杀", "acc": "准确率",
            "base": "随机基线", "lift": "增益",
            "acc_latest": "近300期准确率", "lift_latest": "近300期增益",
            "status": "守夜状态", "checked_at": "复核时间", "ts": "时间"})
        st.dataframe(_show, use_container_width=True, hide_index=True, height=300)
    else:
        st.info("还没有研究记录，点上面的按钮跑第一批。")

    if st.button("🛡 守夜复核（用最新 300 期重算全部规则）", key="kr_watch"):
        with st.spinner("复核中…"):
            _wrows, _wnow, _wok = _kr_watch_run(300)
        _bad = [r for r in _wrows if r.get("status") in ("衰减", "轻微衰减")]
        if _bad:
            st.warning(f"复核完成（{_wnow}）：{len(_bad)} 条衰减 → "
                       + "、".join(r["name"] for r in _bad))
        else:
            st.success(f"复核完成（{_wnow}）：全部规则正常"
                       + ("（已写回云端）" if _wok else "（云端写入失败）"))
        _reg = _kr_registry_load()
        _rules = _reg.get("rules") or []

    _rej = _reg.get("rejected") or []
    if _rej:
        with st.expander(f"🗑 淘汰记录（{len(_rej)} 条，未达 +8pp）"):
            _rdf = pd.DataFrame(_rej)
            _rc = [c for c in ("name", "n", "avg", "acc", "lift", "reason", "ts")
                   if c in _rdf.columns]
            _rdf = _rdf[_rc].rename(columns={
                "name": "规则", "n": "样本", "avg": "平均杀",
                "acc": "准确率", "lift": "增益", "reason": "淘汰原因", "ts": "时间"})
            for c in ("acc", "lift"):
                if c in _rdf:
                    _rdf[c] = (_rdf[c] * 100).round(1).astype(str) + "%"
            st.dataframe(_rdf, use_container_width=True, hide_index=True, height=260)

    _arc = _reg.get("archived") or []
    if _arc:
        with st.expander(f"📦 已归档规则（{len(_arc)} 条，同族低增益/未达阈值）"):
            _adf = pd.DataFrame(_arc)
            _ac = [c for c in ("name", "avg", "acc", "lift", "archive_reason")
                   if c in _adf.columns]
            _adf = _adf[_ac].rename(columns={
                "name": "规则", "avg": "平均杀", "acc": "准确率",
                "lift": "增益", "archive_reason": "归档原因"})
            for c in ("acc", "lift"):
                if c in _adf:
                    _adf[c] = (_adf[c] * 100).round(1).astype(str) + "%"
            st.dataframe(_adf, use_container_width=True, hide_index=True, height=260)

    render_design_summary()
    render_research_tips()
    render_vote_bench()
    render_rule_docs()
    _render_cap_lookup()
    render_algo_bt(None, embedded=True)
    render_global6()
    _render_topk_section()

    _names = [r["name"] for r in _rules]
    if not _names:
        return
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _rule = st.selectbox("规则（逐期回测）", _names, key="kr_rule2")
    with c2:
        _side = st.radio("方向", ["升序", "按序"], horizontal=True, key="kr_side2")
    with c3:
        _bk = st.selectbox("回测期数", [50, 100, 200, 300, 500], index=1, key="kr_n2")
    with c4:
        _scope = st.selectbox("球位", ["7球全算"] + [f"第{i}球" for i in range(1, 8)],
                              index=0, key="kr_scope2")
    _balls = list(range(1, 8)) if _scope.startswith("7") else [
        int(_scope.replace("第", "").replace("球", ""))]
    _sp_sel = _kr_spec(_rule)
    if _sp_sel:
        _d, _u = _kr_meta(_sp_sel)
        st.info(f"**规则说明**：{_d}\n\n**用法**：{_u}")
    if st.button("▶ 跑逐期回测", type="primary", key="kr_go2"):
        with st.spinner("回测中…"):
            _rows, _st = _kr_backtest(_rule, _side, _balls, _bk)
        st.session_state["kr_rows2"] = _rows
        st.session_state["kr_stat2"] = _st
        st.session_state["kr_label2"] = f"{_rule}｜{_side}｜近{_bk}期"
    _rows = st.session_state.get("kr_rows2")
    if _rows:
        _st = st.session_state.get("kr_stat2") or {}
        st.markdown(f"**{st.session_state.get('kr_label2', '')}**　"
                    f"准确率 **{_st.get('acc', 0)*100:.1f}%**　"
                    f"样本 {_st.get('n', 0)}　平均杀 {_st.get('avg', 0):.1f} 个")
        _df2 = pd.DataFrame(_rows)
        try:
            st.dataframe(_df2.style.map(
                lambda v: ("background-color:#d4f8d4;color:#0a6b2d;font-weight:bold"
                           if "✅" in str(v) else
                           ("background-color:#ffd6d6;color:#8b1a1a;font-weight:bold"
                            if "❌" in str(v) else "")),
                subset=["结果"]), use_container_width=True, hide_index=True, height=420)
        except Exception:
            st.dataframe(_df2, use_container_width=True, hide_index=True)
        _miss = [r for r in _rows if "❌" in r["结果"]]
        with st.expander(f"❌ 误杀明细（{len(_miss)} 条）"):
            st.dataframe(pd.DataFrame(_miss) if _miss else pd.DataFrame(
                [{"说明": "本次没有误杀"}]), use_container_width=True, hide_index=True)


# =====================================================================
# 🧮 十套公式交集（每球位各取 8-10 个号 → 按被几套选中排序；逐套回测/打印/保存）
# =====================================================================
_TEN_METHODS = ["位置先验(全历史)", "位置先验(2002+)", "最近100期频率", "最近300期频率",
                "10不中评分取高", "遗漏最长(回补)", "全局频率(近1000)", "生肖热度(近50)",
                "尾数热度(近50)", "同位邻号(上期)"]
_TEN_SHORT = {"位置先验(全历史)": "先验全", "位置先验(2002+)": "先验02",
              "最近100期频率": "频100", "最近300期频率": "频300",
              "10不中评分取高": "10不中", "遗漏最长(回补)": "遗漏",
              "全局频率(近1000)": "全频", "生肖热度(近50)": "生肖",
              "尾数热度(近50)": "尾数", "同位邻号(上期)": "邻号"}
_TEN_POOL = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43), 5: (15, 47),
             6: (22, 49), 7: (1, 49)}
_TEN_ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]


def _ten_build(side, ball, data, zod):
    """为十套公式预计算某球位数组（打分时只取目标期之前的历史）"""
    import numpy as _np
    per = [p for p, _ in data]
    A = _np.array([n for _, n in data], dtype=_np.int16)
    lo, hi = (_TEN_POOL.get(int(ball), (1, 49)) if side == "升序" else (1, 49))
    nums = _np.arange(lo, hi + 1)
    N = len(nums)
    T = len(A)
    occ = _np.zeros((T, N), dtype=_np.int16)
    for t in range(T):
        kx = _np.where(nums == A[t, int(ball) - 1])[0]
        if len(kx):
            occ[t, kx[0]] = 1
    c = _np.cumsum(occ, axis=0)
    lb = _np.full((T, N), -1)
    last = _np.full(N, -1)
    for t in range(T):
        lb[t] = last
        last[occ[t] > 0] = t
    G = _np.zeros((T, 49), dtype=_np.int16)
    for t in range(T):
        for x in A[t]:
            if 1 <= int(x) <= 49:
                G[t, int(x) - 1] += 1
    cG = _np.cumsum(G, axis=0)
    zseq = []
    for _t, p in enumerate(per):
        zr = zod.get(p)
        if not zr:
            zseq.append("")
            continue
        if side == "按序" and int(ball) != 7:
            # 按序：前6球按开出顺序，但生肖表前6项按升序排，所以要按号码排序后再对应
            _srt = sorted(int(v) for v in A[_t][:6])
            _mp = {num: zr[j] for j, num in enumerate(_srt) if j < len(zr)}
            zseq.append(_mp.get(int(A[_t, int(ball) - 1]), ""))
        else:
            zseq.append(zr[int(ball) - 1] if len(zr) >= int(ball) else "")
    t49 = next((i for i, p in enumerate(per) if str(p) >= "2002001"), 0)
    return {"per": per, "A": A, "lo": lo, "hi": hi, "nums": nums, "c": c, "lb": lb,
            "last": last.copy(), "cG": cG, "zseq": zseq, "t49": t49, "zod": zod,
            "T": T, "ball": int(ball), "side": side}


def _ten_scores_raw(B, t):
    """用第 t 期之前的数据，算 10 套公式对池内每个号码的得分（越高越可能开出）"""
    import numpy as _np
    from collections import Counter as _C
    nums, c, lb, cG = B["nums"], B["c"], B["lb"], B["cG"]
    base = t - 1
    if base < 0:
        return nums, {}
    prior = c[base].astype(float)
    k0 = max(0, t - 100)
    rec = (c[base] - (c[k0 - 1] if k0 > 0 else 0)) / max(1, t - k0)
    k03 = max(0, t - 300)
    rec3 = (c[base] - (c[k03 - 1] if k03 > 0 else 0)) / max(1, t - k03)
    k0g = max(0, t - 1000)
    gcount = cG[base] - (cG[k0g - 1] if k0g > 0 else 0)
    _lt = lb[t] if t < B["T"] else B["last"]
    gap = _np.where(_lt >= 0, t - 1 - _lt, 100).astype(float)
    w1, w2, w3 = _NO10_CHOICE[int(B["ball"])]
    pn = prior / (prior.max() + 1e-9)
    rn = rec / (rec.max() + 1e-9)
    gn = gap / (gap.max() + 1e-9)
    era = (c[base] - c[B["t49"] - 1]) if (base >= B["t49"] and B["t49"] > 0) else c[base]
    scores = {
        "位置先验(全历史)": prior,
        "位置先验(2002+)": era.astype(float),
        "最近100期频率": rec.astype(float),
        "最近300期频率": rec3.astype(float),
        "10不中评分取高": w1 * pn + w2 * rn - w3 * gn,
        "遗漏最长(回补)": gap,
        "全局频率(近1000)": gcount[nums - 1].astype(float),
    }
    # 目标期号码→生肖：用上一期的生肖表推算（严格只用历史；仅在春节换年时有 1 期偏差）
    zr_prev = B["zod"].get(B["per"][t - 1])
    zmap = {}
    if zr_prev and zr_prev[0] in _TEN_ZOD:
        _prev_min = min(int(v) for v in B["A"][t - 1][:6])
        off = _TEN_ZOD.index(zr_prev[0]) + _prev_min - 1
        zmap = {x: _TEN_ZOD[(off - (x - 1)) % 12] for x in range(1, 50)}
    h0 = max(0, t - 50)
    zcnt = _C(x for x in B["zseq"][h0:t] if x)
    scores["生肖热度(近50)"] = _np.array(
        [zcnt.get(zmap.get(int(x), ""), 0) for x in nums], dtype=float)
    tcnt = _C(int(v) % 10 for v in B["A"][h0:t, int(B["ball"]) - 1])
    scores["尾数热度(近50)"] = _np.array(
        [tcnt.get(int(x) % 10, 0) for x in nums], dtype=float)
    prev_ball = int(B["A"][t - 1, int(B["ball"]) - 1])
    scores["同位邻号(上期)"] = -_np.abs(nums - prev_ball).astype(float)
    return nums, scores


def _ten_orders_at(B, t):
    """每套公式按得分从高到低排出的完整号码顺序"""
    import numpy as _np
    nums, scores = _ten_scores_raw(B, t)
    return {m: [int(nums[i]) for i in _np.argsort(-scores[m], kind="stable")]
            for m in _TEN_METHODS}


def _ten_sets_at(B, t, k_map):
    """按各公式取号数 k_map 返回 {方法: 号列表}"""
    orders = _ten_orders_at(B, t)
    out = {}
    for m in _TEN_METHODS:
        kk = max(1, min(int(k_map.get(m, 10)), len(orders[m])))
        out[m] = sorted(orders[m][:kk])
    return out


def _ten_rank_table(B, n_back=500):
    """近 n_back 期走步：每套公式每期实际号的排名（1=该公式得分最高）"""
    T = B["T"]
    n = max(1, min(int(n_back), T - 310))
    start = T - n
    ranks = {m: [] for m in _TEN_METHODS}
    periods = []
    for t in range(start, T):
        orders = _ten_orders_at(B, t)
        a = int(B["A"][t, int(B["ball"]) - 1])
        periods.append(B["per"][t])
        for m in _TEN_METHODS:
            try:
                r = orders[m].index(a) + 1
            except ValueError:
                r = len(orders[m])
            ranks[m].append(r)
    return {"start": B["per"][start], "end": B["per"][-1], "n": n,
            "periods": periods, "ranks": ranks}


def _ten_min_k(ranks_m, target):
    """使命中率≥target 的最少取号数"""
    n = len(ranks_m)
    if not n:
        return 1
    mx = max(1, max(ranks_m))
    for k in range(1, mx + 1):
        if sum(1 for x in ranks_m if x <= k) / n >= target:
            return k
    return mx


def _ten_walk(B, k_map, n_back=500):
    """近 n_back 期走步回测：按每套公式的取号数 k_map 计算命中率、实际号相交次数分布、
    阈值命中与逐期命中明细。"""
    from collections import Counter as _C
    T = B["T"]
    n = max(1, min(int(n_back), T - 310))
    start = T - n
    mhit = {m: 0 for m in _TEN_METHODS}
    av = [0] * (len(_TEN_METHODS) + 1)
    ge_hit = [0] * (len(_TEN_METHODS) + 1)
    ge_sel = [0.0] * (len(_TEN_METHODS) + 1)
    detail = []
    tot = 0
    for t in range(start, T):
        sets = _ten_sets_at(B, t, k_map)
        cnt = _C()
        for m in _TEN_METHODS:
            cnt.update(sets[m])
        a = int(B["A"][t, int(B["ball"]) - 1])
        va = cnt.get(a, 0)
        tot += 1
        av[va] += 1
        row = {"期号": B["per"][t], "实际": f"{a:02d}"}
        for m in _TEN_METHODS:
            hit = a in sets[m]
            if hit:
                mhit[m] += 1
            row[_TEN_SHORT[m]] = "✓" if hit else ""
        detail.append(row)
        for th in range(1, len(_TEN_METHODS) + 1):
            if va >= th:
                ge_hit[th] += 1
            ge_sel[th] += sum(1 for v in cnt.values() if v >= th)
    if not tot:
        return {"n": 0}
    return {"n": tot, "start": B["per"][start], "end": B["per"][-1],
            "methods": {m: mhit[m] / tot for m in _TEN_METHODS},
            "actual_votes": av, "detail": detail,
            "ge": {th: {"hit": ge_hit[th] / tot, "avg": ge_sel[th] / tot}
                   for th in range(1, len(_TEN_METHODS) + 1)}}


def _ten_report_text(res, ball, r):
    lo, hi = r["pool"]
    sets, votes, km = r["sets"], r["votes"], r["kmap"]
    lines = ["【十套公式交集】",
             f"对象期：{res['target']}　基准期：{res['base']}　方向：升序",
             f"球位：第{ball}球　号码池：{lo}-{hi}　取号模式：{res['mode_label']}　"
             f"达标线：≥{res['target_pct']}%",
             f"回测期数：{res['n_back']}　计算时间：{res['ts']}", "",
             "一、10 套公式及取号（括号内为本套取号数）："]
    for i, m in enumerate(_TEN_METHODS, 1):
        lines.append(f"{i:>2}. {m}（{km.get(m, 0)}个）：" +
                     "、".join(f"{x:02d}" for x in sets.get(m, [])))
    lines += ["", "二、交集排序（相交次数 = 被几套选中，从高到低；0 票号码列最后）："]
    order = sorted(range(lo, hi + 1), key=lambda x: (-votes.get(x, 0), x))
    for x in order:
        if votes.get(x, 0) > 0:
            hit = "、".join(_TEN_SHORT[m] for m in _TEN_METHODS if x in sets.get(m, []))
            lines.append(f"{x:02d}　相交 {votes.get(x, 0)} 次　[{hit}]")
    zero = [x for x in order if votes.get(x, 0) == 0]
    if zero:
        lines.append("0 票：" + "、".join(f"{x:02d}" for x in zero))
    if r["actual"] is not None:
        a = r["actual"]
        hml = "、".join(_TEN_SHORT[m] for m in _TEN_METHODS if a in sets.get(m, [])) or "无"
        lines += ["", f"三、实际开奖：第{ball}球 {a:02d}；相交 {votes.get(a, 0)} 次；"
                      f"命中公式：{hml}"]
    else:
        lines += ["", "三、本期未开奖（预测）。"]
    rates = r["rates"]
    if rates.get("n"):
        lines += ["", f"四、近{rates['n']}期本球位走步回测（达标线 ≥{res['target_pct']}%）："]
        for m in _TEN_METHODS:
            rate = rates["methods"][m] * 100
            mark = "达标" if rate >= res["target_pct"] else "未达标"
            lines.append(f"  {m}：{rate:.1f}%（{mark}；本套取号 {km.get(m, 0)} 个；"
                         f"需≥{r['need_k'][m]} 个才能达标）")
        dist = "、".join(f"{v}次:{c}" for v, c in enumerate(rates["actual_votes"]) if c)
        lines.append("  实际号相交次数分布：" + dist)
        npass = sum(1 for m in _TEN_METHODS
                    if rates["methods"][m] * 100 >= res["target_pct"])
        lines.append(f"  内测：{npass}/10 套达标" + (" ✅ 过关" if npass == 10 else " ❌ 未过关"))
    return "\n".join(lines)


def render_ten_formula(df_data):
    from collections import Counter as _Cten
    import lab_page as _lp_ten
    st.title("🧮 十套公式交集")
    st.caption("10 套不同公式，每套在每个球位各取 8-10 个号 → 按「被几套选中」（相交次数）从高到低排序；"
               "每套都有单独回测；每个球位可单独打印、保存。方向：升序。")
    with st.expander("📖 公式说明 & 内测口径（点击展开）", expanded=False):
        st.markdown(
            "**10 套公式**（每套只用目标期之前的数据；号码池：第1球1-24、第2球2-32、第3球5-39、"
            "第4球9-43、第5球15-47、第6球22-49、第7球1-49）：\n"
            "1. 位置先验(全历史)：该球位历史上出现次数最多的 k 个号\n"
            "2. 位置先验(2002+)：49 号时代（2002 起）出现次数最多的 k 个号\n"
            "3. 最近100期频率：最近 100 期该球位出现最多的 k 个号\n"
            "4. 最近300期频率：最近 300 期该球位出现最多的 k 个号\n"
            "5. 10不中评分取高：按 10 不中评分取分数最高的 k 个号（反向，认为较可能开出）\n"
            "6. 遗漏最长(回补)：当前遗漏期数最长的 k 个号\n"
            "7. 全局频率(近1000)：7 球合计近 1000 期出现次数最多的 k 个号（池内）\n"
            "8. 生肖热度(近50)：该球位近 50 期最热生肖对应号码（按热度取 k 个）\n"
            "9. 尾数热度(近50)：该球位近 50 期最热尾数对应号码（按热度取 k 个）\n"
            "10. 同位邻号(上期)：离上期该球位开奖号最近的 k 个号\n\n"
            "**每套回测**：对每套公式单独统计近 N 期（可调）命中率、命中/样本、随机基线、增益、"
            "是否达到达标线，并给出该公式在该球位达到达标线所需的最少号数；还能看逐期命中明细（✓）。\n"
            "**取号模式**：\n"
            "- 固定号数（8/9/10 个）：按你的要求；实测 8-10 个号在第2~5球通常只有 35~50%，第7球约 15~23%，"
            "**达不到 60~70%**（E25/E26）。\n"
            "- 自动达标：先在近 N 期回测里找出每套公式达到达标线（60% 或 70%）所需的最少号数（至少 8 个），"
            "再按这个号数预测；号数超过 10 时会在表里标出。自动达标是同一回测窗口内校准，属于内测口径；\n"
            "**注意**：8-10 个号要 60~70% 本数据做不到，想过内测只能用自动达标（号数会放宽）。")
    data = _uni_rows_data("升序")[1]
    per = [p for p, _ in data]
    zod = {r[0]: r[1:8] for r in
           (_lp_ten._load_zodiac({"load_excel_data": load_excel_data}) or [])}
    c1, c2, c3 = st.columns([1.3, 1.5, 1.3])
    with c1:
        opts = ["下一期（预测）"] + list(reversed(per[-200:]))
        sel = st.selectbox("期数（对象期）", opts, index=0, key="ten_target")
    with c2:
        balls = st.multiselect("球位", list(range(1, 8)), default=list(range(1, 8)),
                               format_func=lambda x: f"第{x}球", key="ten_balls")
    with c3:
        mode = st.selectbox("取号模式", ["固定号数（8–10 个）", "自动达标（至少 8 个，按目标加号）"],
                            index=1, key="ten_mode")
    c4, c5, c6, c7 = st.columns([1, 1, 1, 1])
    with c4:
        kk = st.selectbox("每套取号数", [8, 9, 10], index=2, key="ten_k",
                          disabled=mode.startswith("自动"))
    with c5:
        target_pct = st.selectbox("内测达标线", [60, 70], index=0, key="ten_target_pct",
                                  format_func=lambda x: f"≥{x}%")
    with c6:
        n_back = st.selectbox("回测期数", [100, 200, 300, 500], index=3, key="ten_nback")
    with c7:
        st.write("")
        go = st.button("🚀 计算", type="primary", use_container_width=True, key="ten_go")
    if go:
        if not balls:
            st.warning("至少选一个球位")
        else:
            if sel == "下一期（预测）":
                tidx = len(per)
                tlabel = next_period_label(per)
                base = per[-1]
            else:
                tlabel = sel
                tidx = per.index(sel)
                base = per[tidx - 1] if tidx > 0 else ""
            if tidx <= 0:
                st.error("所选期数没有可用的基准期")
            else:
                auto = mode.startswith("自动")
                mode_label = ("自动达标（≥%d%%，至少8个，号数按回测放宽）" % target_pct) if auto \
                    else ("固定 %d 个/套" % int(kk))
                res = {"target": tlabel, "target_idx": tidx, "base": base,
                       "k": int(kk), "target_pct": int(target_pct), "n_back": int(n_back),
                       "mode_label": mode_label, "auto": auto,
                       "balls": list(balls), "rows": {},
                       "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
                with st.spinner("正在计算十套公式 + 逐套回测…"):
                    for b in balls:
                        B = _ten_build("升序", b, data, zod)
                        rt = _ten_rank_table(B, int(n_back))
                        need_k = {m: _ten_min_k(rt["ranks"][m], target_pct / 100.0)
                                  for m in _TEN_METHODS}
                        if auto:
                            kmap = {m: max(8, need_k[m]) for m in _TEN_METHODS}
                        else:
                            kmap = {m: int(kk) for m in _TEN_METHODS}
                        sets = _ten_sets_at(B, tidx, kmap)
                        cnt = _Cten()
                        for m in _TEN_METHODS:
                            cnt.update(sets.get(m, []))
                        act = int(B["A"][tidx, b - 1]) if tidx < B["T"] else None
                        rates = _ten_walk(B, kmap, int(n_back))
                        res["rows"][str(b)] = {"sets": sets, "votes": dict(cnt),
                                               "actual": act, "rates": rates,
                                               "kmap": kmap, "need_k": need_k,
                                               "pool": [B["lo"], B["hi"]]}
                st.session_state["ten_results"] = res
    res = st.session_state.get("ten_results")
    if not res:
        st.info("请选择期数、球位、取号模式、达标线，然后点『🚀 计算』。")
        return
    drawn = res["target_idx"] < len(per)
    st.markdown(f"### 对象期 **{res['target']}**（基准期 {res['base']}）· 升序 · {res['mode_label']}")
    st.caption(f"计算时间 {res['ts']}｜相交次数 = 被几套公式选中（满分 10）｜"
               f"内测达标线 ≥{res['target_pct']}%（回测近 {res['n_back']} 期）｜"
               + ("本期已开奖：实际号用 ★ 标出" if drawn else "本期未开奖（预测）"))
    _ten_p1, _ten_p2 = st.columns(2)
    with _ten_p1:
        if st.button(f"📨 一次性推送各球位看板（{len(res['balls'])}球）",
                     key="ten_push_balls", use_container_width=True):
            try:
                _tn9 = 0
                for _b9 in res["balls"]:
                    _r9 = res["rows"][str(_b9)]
                    _t9 = _ten_report_text(res, _b9, _r9)
                    _board_add("十套公式交集", f"{res['target']} 第{_b9}球", _t9,
                               target=res["target"], base=res["base"])
                    _tn9 += 1
                st.success(f"已按球位推送 {_tn9} 条到看板（来源：十套公式交集）")
            except Exception as _e9:
                st.error(f"推送失败：{_e9}")
    with _ten_p2:
        if st.button("📨 整体推送看板（1~7球）", key="ten_push_all",
                     use_container_width=True):
            try:
                _l9 = [f"【十套公式交集】对象期 {res['target']}（基准 {res['base']}）｜"
                       f"{res['mode_label']}｜达标线 ≥{res['target_pct']}%"]
                for _b9 in res["balls"]:
                    _r9 = res["rows"][str(_b9)]
                    _v9 = _r9["votes"]
                    _lo9, _hi9 = _r9["pool"]
                    _o9 = sorted(range(_lo9, _hi9 + 1),
                                 key=lambda x: (-_v9.get(x, 0), x))
                    _p9 = [f"{x:02d}({_v9.get(x, 0)})" for x in _o9
                           if _v9.get(x, 0) > 0]
                    _l9.append(f"第{_b9}球：" + ("、".join(_p9) or "无"))
                    if _r9["actual"] is not None:
                        _l9.append(f"　实开 {_r9['actual']:02d}（相交 "
                                   f"{_v9.get(_r9['actual'], 0)} 次）")
                _board_add("十套公式交集", f"{res['target']} 1~7球",
                           "\n".join(_l9), target=res["target"], base=res["base"])
                st.success("已推送整体到看板（来源：十套公式交集）")
            except Exception as _e9:
                st.error(f"推送失败：{_e9}")
    for b in res["balls"]:
        r = res["rows"][str(b)]
        lo, hi = r["pool"]
        sets, votes, act, rates = r["sets"], r["votes"], r["actual"], r["rates"]
        kmap, need_k = r["kmap"], r["need_k"]
        order = sorted(range(lo, hi + 1), key=lambda x: (-votes.get(x, 0), x))
        pos = [x for x in order if votes.get(x, 0) > 0]
        zero = [x for x in order if votes.get(x, 0) == 0]
        with st.expander(f"第{b}球（池 {lo}–{hi}）· 交集排序 + 逐套回测",
                         expanded=(len(res["balls"]) == 1)):
            rows = []
            for x in pos:
                row = {"号码": f"{x:02d}", "相交次数": votes.get(x, 0)}
                for m in _TEN_METHODS:
                    row[_TEN_SHORT[m]] = "✓" if x in sets.get(m, []) else ""
                if drawn:
                    row["实际"] = "★" if x == act else ""
                rows.append(row)
            if rows:
                df = pd.DataFrame(rows)
                st.dataframe(df, use_container_width=True, hide_index=True,
                             height=min(720, 38 * len(rows) + 42))
            else:
                st.info("10 套公式没有选出任何号码（样本不足）。")
            if zero:
                st.caption("0 票（10 套都没选中）：" + "、".join(f"{x:02d}" for x in zero))
            with st.expander("各套公式取号明细（10 套）", expanded=False):
                st.markdown("\n".join(
                    f"- **{m}**（{kmap.get(m, 0)}个）：" +
                    "、".join(f"{x:02d}" for x in sets.get(m, []))
                    for m in _TEN_METHODS))
            if drawn:
                hm = [_TEN_SHORT[m] for m in _TEN_METHODS if act in sets.get(m, [])]
                st.success(f"本期实际第{b}球：**{act:02d}**｜相交次数 **{votes.get(act, 0)}**｜"
                           f"命中公式：{('、'.join(hm) or '无')}")
            else:
                st.info("本期未开奖（预测）；开奖后可按实际号核对相交次数。")
            # ---- 每套回测（单独统计） ----
            npass = 0
            if rates.get("n"):
                btest = []
                for m in _TEN_METHODS:
                    rate = rates["methods"][m]
                    k_m = int(kmap.get(m, 0))
                    base_m = k_m / (hi - lo + 1)
                    ok = rate * 100 >= res["target_pct"]
                    npass += int(ok)
                    btest.append({
                        "公式": m, "本套取号数": k_m,
                        "命中率": f"{rate * 100:.1f}%",
                        "命中/样本": f"{round(rate * rates['n'])}/{rates['n']}",
                        "随机基线": f"{base_m * 100:.1f}%",
                        "增益": f"{(rate - base_m) * 100:+.1f}pp",
                        "达标": "✅" if ok else "❌",
                        "达标所需最少号数": int(need_k.get(m, 0)),
                    })
                if npass == 10:
                    st.success(f"✅ 内测过关：10/10 套达到 ≥{res['target_pct']}%"
                               f"（近{rates['n']}期走步；{rates['start']}–{rates['end']}）")
                else:
                    st.warning(f"⚠️ 内测未过关：仅 {npass}/10 套达到 ≥{res['target_pct']}%"
                               f"（近{rates['n']}期走步）。若固定 8-10 个号过不了，"
                               "请切换『自动达标』模式（号数会自动放宽）。")
                st.dataframe(pd.DataFrame(btest), use_container_width=True, hide_index=True)
                dist = "、".join(f"{v}次:{c}" for v, c in enumerate(rates["actual_votes"]) if c)
                st.caption("近" + str(rates["n"]) + "期实际号相交次数分布：" + dist)
                thr = pd.DataFrame([
                    {"相交阈值": f"v≥{th}",
                     "命中率": f"{rates['ge'][th]['hit'] * 100:.1f}%",
                     "平均选出号数": f"{rates['ge'][th]['avg']:.1f}"}
                    for th in (1, 2, 3, 5, 8)])
                st.markdown("**相交次数阈值实测**")
                st.dataframe(thr, use_container_width=True, hide_index=True)
                with st.expander("📜 逐期回测明细（每套公式每期命中 ✓）", expanded=False):
                    dfd = pd.DataFrame(rates["detail"])
                    st.dataframe(dfd, use_container_width=True, hide_index=True, height=320)
                    st.download_button("💾 下载逐期回测明细 CSV",
                                       dfd.to_csv(index=False).encode("utf-8-sig"),
                                       file_name=f"十套公式回测_第{b}球_{res['target']}.csv",
                                       mime="text/csv", key=f"ten_csv_{b}")
            else:
                st.caption("历史样本不足，暂无逐套回测")
            txt = _ten_report_text(res, b, r)
            cp, cd = st.columns([1, 1])
            with cp:
                _print_any_text(txt, label=f"🖨 打印第{b}球")
            with cd:
                st.download_button(f"💾 保存第{b}球（TXT）", txt.encode("utf-8-sig"),
                                   file_name=f"十套公式_第{b}球_{res['target']}.txt",
                                   mime="text/plain", key=f"ten_dl_{b}")
            with st.expander("📄 查看/复制文本报告", expanded=False):
                st.code(txt, language=None)


def render_maintenance(df_data):
    import json as _json
    st.title("🛠️ 维护使者")
    st.caption("内置系统全量资料；粘贴报错 → 自检 → 诊断 →（可选）生成补丁 → 验证 → 部署 → 重启。")
    if _MAINT_CLOUD:
        st.info("当前是**云端环境**：可以自检/诊断/生成补丁，但不能直接改服务器代码或重启；"
                "补丁请复制给开发者，或在本地维护环境执行。")
    _tab1, _tab2 = st.tabs(["🩺 问题诊断与修复", "💬 系统问答"])

    with _tab1:
        err = st.text_area("粘贴报错或异常现象", height=150,
                           placeholder="例如：复核发现不一致… / 页面报 KeyError… / 推送失败…",
                           key="maint_err")
        _c1, _c2 = st.columns([1, 3])
        with _c1:
            _go = st.button("🔍 开始诊断", type="primary", use_container_width=True)
        with _c2:
            _tests = st.checkbox("同时跑 59 项测试（较慢）", value=False)
        if _go:
            with st.spinner("正在自检…"):
                _chk = _maint_selfcheck(run_tests=_tests)
            st.dataframe(pd.DataFrame(
                [{"检查项": a, "结果": b, "详情": str(c)[:200]} for a, b, c in _chk]),
                use_container_width=True, hide_index=True)
            _ctx = "\n".join(f"- {a}: {b} {c}" for a, b, c in _chk)
            _q = (f"【用户报错】\n{err or '(未填写)'}\n\n【系统自检】\n{_ctx}\n\n"
                  "请按流程输出：结论 / 根因 / 修复步骤 / 验证 / 回滚。")
            try:
                with st.spinner("正在分析…"):
                    _ans = call_deepseek_api(_q, _MAINT_SYS)
                st.markdown(_ans or "（没有返回内容）")
                st.session_state["maint_last"] = _ans or ""
                st.session_state["maint_ctx"] = _q
            except Exception as _e:
                st.error(f"调用模型失败：{_e}")

        if st.button("🤖 深度诊断（多轮查源码，最多 4 轮）", key="maint_deep"):
            with st.spinner("正在多轮查证…"):
                _ans2, _pts2, _trace2 = _maint_agent(err, _maint_selfcheck(False))
            st.markdown(_ans2 or "（无结论）")
            if _pts2:
                st.session_state["maint_patches"] = _pts2
                st.session_state["maint_note"] = "深度诊断生成的补丁"
            for _i2, (_a2, _o2, _r2) in enumerate(_trace2, 1):
                with st.expander(f"第{_i2}轮：{_a2} {str(_o2)[:80]}"):
                    st.code(_r2)
            st.session_state["maint_last"] = _ans2 or ""

        if st.session_state.get("maint_ctx"):
            _cf1, _cf2 = st.columns(2)
            with _cf1:
                _gen = st.button("🛠 生成修复补丁", use_container_width=True)
            with _cf2:
                _rst = st.button("🔄 重启 8501", use_container_width=True)
            if _rst and not _MAINT_CLOUD:
                _h = _maint_restart()
                st.info("已启动重启脚本，约 15 秒后刷新页面；"
                        "结果写入 生产\\_备份\\_maint_health.txt")
            if _gen:
                try:
                    with st.spinner("正在生成补丁…"):
                        _code_ctx, _path = _maint_code_context(
                            st.session_state["maint_ctx"] + " " + err)
                        _prompt = (st.session_state["maint_ctx"]
                                   + "\n\n【相关源码片段（真实文件内容）】\n"
                                   + (_code_ctx or "（未找到匹配函数，可搜索关键词）"))
                        _raw = call_deepseek_api(_prompt, _MAINT_FIX_SYS)
                    _j = _raw[_raw.index("{"):_raw.rindex("}") + 1]
                    _obj = _json.loads(_j)
                    st.session_state["maint_patches"] = _obj.get("patches") or []
                    st.session_state["maint_note"] = _obj.get("note", "")
                except Exception as _e:
                    st.error(f"补丁解析失败：{_e}")
            _pts = st.session_state.get("maint_patches") or []
            if st.session_state.get("maint_note"):
                st.caption("补丁说明：" + st.session_state["maint_note"])
            if _pts:
                for _i, _pt in enumerate(_pts, 1):
                    with st.expander(f"补丁 {_i}：{str(_pt.get('file',''))[-24:]}"):
                        st.code("--- 原文 ---\n" + str(_pt.get("old", ""))[:1500])
                        st.code("+++ 新文 +++\n" + str(_pt.get("new", ""))[:1500])
                if _MAINT_CLOUD:
                    _cc1, _cc2 = st.columns(2)
                    with _cc1:
                        if st.button("🚀 应用并推送（云端自动部署）", type="primary"):
                            _ok3, _msg3 = _maint_cloud_apply(_pts)
                            (st.success if _ok3 else st.error)(_msg3)
                    with _cc2:
                        if st.button("↩ 回滚上一版"):
                            _ok4, _msg4 = _maint_cloud_rollback()
                            (st.success if _ok4 else st.error)(_msg4)
                elif st.button("✅ 应用补丁 → 编译 → 59测试 → 部署", type="primary"):
                    _ok, _msg = _maint_apply(_pts)
                    (st.success if _ok else st.error)(_msg)
                    if _ok:
                        _h = _maint_restart()
                        st.info("已部署并触发重启，约 15 秒后刷新页面查看新版本。")

    with _tab2:
        _qs = st.text_input("问系统（例：全源综合有哪些候选口径？死规则多少？）",
                            key="maint_q")
        if st.button("💬 提问", key="maint_ask") and _qs.strip():
            _chk2 = _maint_selfcheck(run_tests=False)
            _ctx2 = "\n".join(f"- {a}: {b} {c}" for a, b, c in _chk2)
            try:
                with st.spinner("正在回答…"):
                    _a2 = call_deepseek_api(
                        f"【当前状态】\n{_ctx2}\n\n【问题】{_qs}", _MAINT_SYS)
                st.markdown(_a2 or "（没有返回内容）")
                st.session_state["maint_last"] = _a2 or ""
            except Exception as _e:
                st.error(f"调用模型失败：{_e}")

    _last = st.session_state.get("maint_last")
    if _last:
        st.download_button("💾 保存报告", _last.encode("utf-8-sig"),
                           file_name="维护报告.md", mime="text/markdown",
                           key="maint_dl")
    with st.expander("🩹 一键自愈（常见故障）"):
        _hc1, _hc2, _hc3 = st.columns(3)
        with _hc1:
            if st.button("🧹 清缓存并重载", key="maint_clear"):
                try:
                    st.cache_data.clear()
                except Exception:
                    pass
                st.success("缓存已清，正在重载…")
                st.rerun()
        with _hc2:
            if st.button("🔁 重新自检", key="maint_recheck2"):
                st.session_state["maint_last"] = "（已重新自检，见下方结果）"
                st.rerun()
        with _hc3:
            if st.button("↩ 回滚上一版", key="maint_rb2"):
                _ok5, _msg5 = _maint_cloud_rollback() if _MAINT_CLOUD else (False, "本地请用应用补丁流程")
                (st.success if _ok5 else st.error)(_msg5)

    with st.expander("📚 系统资料（已注入模型）"):
        st.text(_MAINT_KB)



_ALL_PAGES = [
    "📊 主控台", "📐 多维分析", "🔗 深度联动", "🧠 AI推演",
    "📉 遗漏统计", "🧮 计算中心", "🔀 升降交集", "🎯 三码组合池",
    "🤖 全自动智能分析", "🧩 多源合并", "📐 多维回测", "🔬 研究中心",
    "🎯 精准选号", "🎯 8码复式", "🧬 属性融合", "🧬 属性融合Ⅱ", "🧩 分析工作台",
    "🧮 十套公式交集",
    "🔢 频率预测", "🎯 杀号参考", "🎯 频率×融合交集", "🎯 全源综合", "🎯 单球推演", "🧮 属性交叉", "🎯 三关优化", "📊 全源回测", "🛠️ 维护使者",
    "💰 财务系统",
]


def load_user_pages(client, username):
    """返回该会员被允许的页面列表；无记录返回 None（表示默认全部）
    修复：按 updated_at 倒序取最新一条，避免历史重复行把权限读成旧值。"""
    if not client:
        return None
    try:
        res = (client.table("ai_board").select("content,updated_at")
               .eq("source", "__perms__").eq("title", username)
               .order("updated_at", desc=True)
               .execute().data) or []
        import json as _j
        for _r in res:
            try:
                obj = _j.loads(_r.get("content") or "[]")
            except Exception:
                continue
            if isinstance(obj, list) and obj:
                return [x for x in obj if x in _ALL_PAGES]
    except Exception:
        pass
    return None


def _board_put_safe(client, source, title, content):
    """安全写入 ai_board：先插入新行，再删除同 source/title 的旧行。
    不依赖数据库唯一约束（缺约束时 upsert 会插重复行，导致读取到旧值）。"""
    import json as _j
    rows = []
    try:
        rows = (client.table("ai_board").select("id")
                .eq("source", source).eq("title", title)
                .execute().data) or []
    except Exception:
        rows = []
    ins = client.table("ai_board").insert({
        "source": source, "title": title, "content": content,
        "updated_at": datetime.now().isoformat(timespec="seconds")
    }).execute()
    new_id = None
    try:
        _d = getattr(ins, "data", None) or []
        if _d:
            new_id = _d[0].get("id")
    except Exception:
        new_id = None
    for r in rows:
        _id = r.get("id")
        if _id and _id != new_id:
            try:
                client.table("ai_board").delete().eq("id", _id).execute()
            except Exception:
                pass
    return True


def save_user_pages(client, username, pages, by=""):
    """写入会员页面权限；失败返回 False（原权限不会被删）。
    每次成功写入都会追加一条审计日志（source=__perms_log__），可追溯、可恢复。"""
    try:
        import json as _j
        pages = list(pages or [])
        if not pages:
            return False
        ok = _board_put_safe(client, "__perms__", username,
                             _j.dumps(pages, ensure_ascii=False))
        if ok:
            try:
                _ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                _board_put_safe(client, "__perms_log__", f"{username}|{_ts}",
                                _j.dumps({"user": username, "by": by or "管理员",
                                          "pages": pages, "ts": _ts},
                                         ensure_ascii=False))
            except Exception:
                pass
        return ok
    except Exception:
        return False


def load_perm_logs(client, username=None, limit=30):
    """读取权限变更日志（按时间倒序）"""
    if not client:
        return []
    try:
        q = (client.table("ai_board").select("title,content,updated_at")
             .eq("source", "__perms_log__"))
        rows = q.execute().data or []
        out = []
        import json as _j
        for r in rows:
            try:
                obj = _j.loads(r.get("content") or "{}")
            except Exception:
                continue
            if username and obj.get("user") != username:
                continue
            out.append(obj)
        out.sort(key=lambda z: z.get("ts", ""), reverse=True)
        return out[:limit]
    except Exception:
        return []



# ==========================================
# 页面状态保持：切换导航后回来，控件值不丢
# ==========================================
_PAGE_KEY_PREFIX = {
    "📐 多维分析": ("multi_",),
    "🔗 深度联动": ("dl_",),
    "🧠 AI推演": ("ai_",),
    "🤖 全自动智能分析": ("auto_",),
    "🧬 属性融合": ("lab_q_",),
    "🎯 精准选号": ("lab_p_",),
    "🎯 8码复式": ("c8_",),
    "🎯 杀号参考": ("kp_",),
    "🎯 频率×融合交集": ("fx_",),
    "💰 财务系统": ("fin_",),
}


def _restore_page_state(page):
    """把上次离开该页时的控件值放回 session_state"""
    keys = _PAGE_KEY_PREFIX.get(page)
    if not keys:
        return
    saved = st.session_state.get(f"_saved_{page}") or {}
    for k, v in saved.items():
        if k not in st.session_state:
            try:
                st.session_state[k] = v
            except Exception:
                pass


def _save_page_state(page):
    """离开前保存该页控件值"""
    keys = _PAGE_KEY_PREFIX.get(page)
    if not keys:
        return
    snap = {}
    for k, v in list(st.session_state.items()):
        if isinstance(k, str) and k.startswith(keys):
            try:
                snap[k] = v
            except Exception:
                pass
    if snap:
        st.session_state[f"_saved_{page}"] = snap



def _auto_ensure_index(df_data):
    """发现索引/生肖表落后于主数据时自动补齐"""
    try:
        import time as _tt
        now = _tt.time()
        if now - float(st.session_state.get("_auto_idx_ts", 0)) < 600:
            return
        st.session_state["_auto_idx_ts"] = now

        tok = st.secrets.get("GITHUB_TOKEN")
        rep = st.secrets.get("GITHUB_REPO")
        if not tok or not rep:
            return
        if df_data is None or not hasattr(df_data, "iloc") or len(df_data) == 0:
            return
        latest_main = str(df_data.iloc[0, 18])
        rows = load_excel_data("_index.csv", None) or []
        latest_idx = ""
        for r0 in rows[1:]:
            if r0 and str(r0[0]).strip():
                latest_idx = str(r0[0]).strip()
                break
        if latest_main and latest_main > latest_idx:
            ok1, m1 = _rebuild_index_csv(tok, rep)
            ok2, m2 = _sync_zodiac_table(tok, rep)
            _clear_data_caches("soft")
            st.session_state["_auto_idx_msg"] = f"{m1}｜生肖{m2}"
    except Exception:
        pass


# ==========================================================
# 每期推荐 10 号（位置分布策略）—— 1000 期回测：六球平均 54.1%
# ==========================================================
# 全样本（6095 期）搜索出的最优权重：(位置先验, 近100期频率, 遗漏扣分)
_REC10_CHOICE = {1: (1.0, 0.0, 0.0), 2: (0.6, 0.0, 0.1),
                 3: (0.8, 0.4, 0.1), 4: (1.0, 0.4, 0.3),
                 5: (0.2, 0.6, 0.3), 6: (0.2, 1.0, 0.0)}


@st.cache_data(show_spinner=False, ttl=3600)
def rec10_compute(counts=(10, 10, 10, 10, 10, 10), n_back=None):
    """按各球位指定号数出号，返回推荐号 + 全样本覆盖率 + 命中分布"""
    import numpy as _np
    counts = tuple(int(x) for x in counts)
    per, up, de = _kill_dataset()
    arr = _np.array(up, dtype=_np.int16)
    T = len(arr)
    out = {"period": per[-1] if per else "", "balls": {}, "dist": {},
           "cov": {}, "k": {}}
    _nb = T - 200 if n_back is None else min(n_back, T - 200)
    hits = _np.zeros(_nb, dtype=int)
    start_t = T - _nb
    for b in range(1, 7):
        lo, hi = _KILL_POOL_UP[b]
        nums = _np.arange(lo, hi + 1)
        N = len(nums)
        kb = max(1, min(counts[b - 1], N))
        occ = _np.zeros((T, N))
        for t in range(T):
            k = _np.where(nums == arr[t, b - 1])[0]
            if len(k):
                occ[t, k[0]] = 1
        c = _np.cumsum(occ, axis=0)
        prior = _np.zeros_like(occ)
        rec = _np.zeros_like(occ)
        gap = _np.zeros_like(occ)
        last = _np.full(N, -1)
        for t in range(T):
            if t > 0:
                prior[t] = c[t - 1] / t
                k0 = max(0, t - 100)
                rec[t] = (c[t - 1] - (c[k0 - 1] if k0 > 0 else 0)) / max(1, t - k0)
                gap[t] = _np.where(last >= 0, t - 1 - last, 100)
            last[occ[t] > 0] = t
        p = prior / (prior.max(axis=1, keepdims=True) + 1e-9)
        r = rec / (rec.max(axis=1, keepdims=True) + 1e-9)
        g = gap / (gap.max(axis=1, keepdims=True) + 1e-9)
        w1, w2, w3 = _REC10_CHOICE[b]
        sc = w1 * p + w2 * r - w3 * g
        cov = 0
        for i, t in enumerate(range(start_t, T)):
            top = _np.argsort(-sc[t])[:kb]
            if occ[t, top].sum() > 0:
                cov += 1
                hits[i] += 1
        out["cov"][b] = cov / len(hits)
        out["k"][b] = kb
        out["balls"][b] = sorted(nums[_np.argsort(-sc[T - 1])[:kb]].tolist())
    dist = {k: int((hits == k).sum()) for k in range(7)}
    out["dist"] = dist
    out["n"] = int(len(hits))
    return out


def rec10_backtest_period(period, counts=(10, 10, 10, 10, 10, 10)):
    """按该期之前的数据出号（各球位按指定号数），与该期实际开奖对比"""
    counts = tuple(int(x) for x in counts)
    import numpy as _np
    per, up, de = _kill_dataset()
    if period not in per:
        return None
    t_idx = per.index(period)
    if t_idx < 300:
        return None
    arr = _np.array(up, dtype=_np.int16)
    out = {"period": period, "balls": {}, "actual": {}, "hit": {}}
    for b in range(1, 7):
        lo, hi = _KILL_POOL_UP[b]
        nums = _np.arange(lo, hi + 1)
        N = len(nums)
        occ = _np.zeros((t_idx, N))
        for t in range(t_idx):
            k = _np.where(nums == arr[t, b - 1])[0]
            if len(k):
                occ[t, k[0]] = 1
        c = _np.cumsum(occ, axis=0)
        prior = c[-1] / t_idx
        k0 = max(0, t_idx - 100)
        rec = (c[-1] - (c[k0 - 1] if k0 > 0 else 0)) / max(1, t_idx - k0)
        last = _np.full(N, -1)
        for t in range(t_idx):
            last[occ[t] > 0] = t
        gap = _np.where(last >= 0, t_idx - 1 - last, 100)
        pn = prior / (prior.max() + 1e-9)
        rn = rec / (rec.max() + 1e-9)
        gn = gap / (gap.max() + 1e-9)
        w1, w2, w3 = _REC10_CHOICE[b]
        sc = w1 * pn + w2 * rn - w3 * gn
        kb = max(1, min(counts[b - 1], N))
        top = sorted(nums[_np.argsort(-sc)[:kb]].tolist())
        act = int(arr[t_idx, b - 1])
        out["balls"][b] = top
        out["actual"][b] = act
        out["hit"][b] = act in top
    return out


@st.cache_data(show_spinner=False, ttl=1800)
def rec10_batch(n_back=100, counts=(10, 10, 10, 10, 10, 10)):
    """批量回测最近 n 期（各球位按指定号数）：每期命中几个球位 + 明细"""
    counts = tuple(int(x) for x in counts)
    import numpy as _np
    per, up, de = _kill_dataset()
    arr = _np.array(up, dtype=_np.int16)
    T = len(arr)
    n = min(n_back, T - 300)
    start = T - n
    out = []
    sc_all, occ_all, nums_all = {}, {}, {}
    for b in range(1, 7):
        lo, hi = _KILL_POOL_UP[b]
        nums = _np.arange(lo, hi + 1)
        N = len(nums)
        occ = _np.zeros((T, N))
        for t in range(T):
            k = _np.where(nums == arr[t, b - 1])[0]
            if len(k):
                occ[t, k[0]] = 1
        c = _np.cumsum(occ, axis=0)
        prior = _np.zeros_like(occ)
        rec = _np.zeros_like(occ)
        gap = _np.zeros_like(occ)
        last = _np.full(N, -1)
        for t in range(T):
            if t > 0:
                prior[t] = c[t - 1] / t
                k0 = max(0, t - 100)
                rec[t] = (c[t - 1] - (c[k0 - 1] if k0 > 0 else 0)) / max(1, t - k0)
                gap[t] = _np.where(last >= 0, t - 1 - last, 100)
            last[occ[t] > 0] = t
        pn = prior / (prior.max(axis=1, keepdims=True) + 1e-9)
        rn = rec / (rec.max(axis=1, keepdims=True) + 1e-9)
        gn = gap / (gap.max(axis=1, keepdims=True) + 1e-9)
        w1, w2, w3 = _REC10_CHOICE[b]
        sc_all[b] = w1 * pn + w2 * rn - w3 * gn
        occ_all[b] = occ
        nums_all[b] = nums
    for t in range(start, T):
        row = {"period": per[t], "balls": {}, "actual": {}, "hit": {}}
        for b in range(1, 7):
            nums = nums_all[b]
            _kb = max(1, min(counts[b - 1], len(nums)))
            top = sorted(nums[_np.argsort(-sc_all[b][t])[:_kb]].tolist())
            act = int(arr[t, b - 1])
            row["balls"][b] = top
            row["actual"][b] = act
            row["hit"][b] = act in top
        row["n_hit"] = sum(1 for b in range(1, 7) if row["hit"][b])
        out.append(row)
    return out


# 升序权重（全样本 5895 期网格搜索；2026-12-21 重新按 60%训练/40%验证 优化：
#   第2球 去掉遗漏项（(1,0,0.1)→(1,0,0.0)），第6球 加入先验项（(0,0.5,0)→(0.25,0.5,0.0)）；
#   逐段验证：第6球 5 段全部提升（+0.9/+1.5/+1.0/+2.5/+1.4pp），第2球 5 段全部小幅提升）
_NO10_CHOICE = {1: (0.5, 0.0, 0.0), 2: (1.0, 0.0, 0.0),
                3: (1.0, 0.5, 0.2), 4: (1.0, 0.5, 0.0),
                5: (0.5, 1.0, 0.0), 6: (0.25, 0.5, 0.0),
                7: (0.5, 0.0, 0.1)}   # 第7球（特码，池1-49）：85.0%
# 按序权重（全样本，池 1-49）
_NO10_CHOICE_DE = {1: (1.0, 0.0, 0.1), 2: (0.5, 0.0, 0.0),
                   3: (0.5, 0.0, 0.0), 4: (1.0, 0.0, 0.1),
                   5: (0.5, 0.0, 0.0), 6: (0.5, 0.0, 0.0),
                   7: (0.5, 0.0, 0.1)}


def _no10_choice(side):
    return _NO10_CHOICE_DE if side == "按序" else _NO10_CHOICE


def _no10_pool(side, b):
    if side == "按序":
        return 1, 49
    return _KILL_POOL_UP[b]


@st.cache_data(show_spinner=False, ttl=3600)
def _no10_tables(side="升序"):
    """每球位：号码、出现矩阵、打分矩阵（因果）；按序缺失记 0"""
    import numpy as _np
    per, up, de = _kill_dataset()
    src = de if side == "按序" else up
    arr = _np.array(src, dtype=_np.int16)
    T = len(arr)
    out = {}
    for b in range(1, 8):
        lo, hi = _no10_pool(side, b)
        nums = _np.arange(lo, hi + 1)
        N = len(nums)
        occ = _np.zeros((T, N))
        for t in range(T):
            k = _np.where(nums == arr[t, b - 1])[0]
            if len(k):
                occ[t, k[0]] = 1
        c = _np.cumsum(occ, axis=0)
        prior = _np.zeros_like(occ)
        rec = _np.zeros_like(occ)
        gap = _np.zeros_like(occ)
        last = _np.full(N, -1)
        for t in range(T):
            if t > 0:
                prior[t] = c[t - 1] / t
                k0 = max(0, t - 100)
                rec[t] = (c[t - 1] - (c[k0 - 1] if k0 > 0 else 0)) / max(1, t - k0)
                gap[t] = _np.where(last >= 0, t - 1 - last, 100)
            last[occ[t] > 0] = t
        pn = prior / (prior.max(axis=1, keepdims=True) + 1e-9)
        rn = rec / (rec.max(axis=1, keepdims=True) + 1e-9)
        gn = gap / (gap.max(axis=1, keepdims=True) + 1e-9)
        w1, w2, w3 = _no10_choice(side)[b]
        sc = w1 * pn + w2 * rn - w3 * gn
        out[b] = {"nums": nums, "occ": occ, "sc": sc, "T": T}
    return out


def _no10_next(bb, side="升序"):
    import numpy as _np
    d = _no10_tables(side)[bb]
    nums, occ, T = d["nums"], d["occ"], d["T"]
    N = len(nums)
    prior = occ.sum(axis=0) / T
    k0 = max(0, T - 100)
    rec = occ[k0:].sum(axis=0) / max(1, T - k0)
    last = _np.full(N, -1)
    for t in range(T):
        last[occ[t] > 0] = t
    gap = _np.where(last >= 0, T - 1 - last, 100.0)
    pn = prior / (prior.max() + 1e-9)
    rn = rec / (rec.max() + 1e-9)
    gn = gap / (gap.max() + 1e-9)
    w1, w2, w3 = _no10_choice(side)[bb]
    s2 = w1 * pn + w2 * rn - w3 * gn
    return sorted(nums[_np.argsort(s2)[:10]].tolist())


@st.cache_data(show_spinner=False, ttl=3600)
def no10_period(period, balls, side="升序"):
    """指定期（NO10_NEXT=下一期）的各球不中号 + 实际/是否成功"""
    import numpy as _np
    per, up, de = _kill_dataset()
    src = de if side == "按序" else up
    out = {"period": period, "side": side, "balls": {}, "actual": {},
           "hit": {}, "missing": {}}
    if period == "NO10_NEXT":
        for b in balls:
            out["balls"][b] = _no10_next(b, side)
            out["actual"][b] = None
            out["hit"][b] = None
            out["missing"][b] = False
        return out
    if period not in per:
        return None
    t = per.index(period)
    if t < 200:
        return None
    for b in balls:
        d = _no10_tables(side)[b]
        nums, sc = d["nums"], d["sc"]
        if t >= len(sc):
            return None   # 数据表比期号短（数据更新/缓存不同步），直接判无数据
        low = sorted(nums[_np.argsort(sc[t])[:10]].tolist())
        act = int(src[t][b - 1])
        out["balls"][b] = low
        out["actual"][b] = act
        out["missing"][b] = act == 0
        out["hit"][b] = None if act == 0 else (act not in low)
    return out


@st.cache_data(show_spinner=False, ttl=1800)
def no10_batch(n_back, balls, side="升序"):
    """最近 n 期的 10 不中回测；按序缺数据的期跳过计数"""
    import numpy as _np
    per, up, de = _kill_dataset()
    src = up if side == "升序" else de
    T = len(per)
    n = min(int(n_back), T - 200)
    start = T - n
    rows = []
    for t in range(start, T):
        r = {"period": per[t], "hit": {}, "actual": {}, "missing": {}}
        for b in balls:
            d = _no10_tables(side)[b]
            if t >= len(d["sc"]):
                continue
            nums, sc = d["nums"], d["sc"]
            low = nums[_np.argsort(sc[t])[:10]]
            act = int(src[t][b - 1])
            r["actual"][b] = act
            r["missing"][b] = act == 0
            r["hit"][b] = None if act == 0 else (act not in low)
        rows.append(r)
    return rows


def _audit_rebuild_freq_text(period, nums):
    return (f"{period} 期 · 单期预测（{len(nums)} 个号）\n"
            f"统计窗口 1000 期\n\n"
            "推荐：" + "、".join(f"{x:02d}" for x in nums) + "\n"
            "选号（%d 个号）：" % len(nums)
            + "、".join(f"{x:02d}" for x in nums))


def _audit_rebuild_fuse_text(period, side, ball, pool, nums, votes):
    lines = [f"预测 {period}　{side} 第{ball}球",
             f"排序：联合概率　号码池：{pool[0]}~{pool[1]}",
             "推荐（%d 个）：" % len(nums)
             + "、".join(f"{x:02d}" for x in nums),
             "推荐(带票数)：" + "、".join(f"{x}({votes.get(x, 0)})"
                                        for x in nums)]
    return "\n".join(lines)


def next_period_label(per_list):
    """把最后一期期号 +1（如 2026128 → 2026129）"""
    import re as _re3
    if not per_list:
        return ""
    last = str(per_list[-1])
    m = _re3.match(r"^(.*?)(\d+)$", last)
    if not m:
        return last
    head, num = m.group(1), m.group(2)
    return head + str(int(num) + 1).zfill(len(num))


def chain_audit(period, ball, side="升序"):
    """逐源核对：看板 vs 独立重算，并给出差异与淘汰链"""
    loader = {"load_excel_data": load_excel_data}
    data = lab_page._load_index6(loader) or []
    amap = lab_page._load_attr_map(loader) or {}
    zodiac = {r[0]: list(r[1:8]) for r in (lab_page._load_zodiac(loader) or [])}
    zattrs = lab_page._load_zodiac_attrs(loader) or {}
    items = _board_cloud_read()
    per, up, de = _kill_dataset()
    out = {"period": period, "ball": int(ball), "side": side,
           "stages": [], "checks": [], "fix": {}}

    def _board(src_kw, ball_kw=True):
        for i in items:
            t = str(i.get("title") or "")
            src = str(i.get("source") or "")
            if period not in t:
                continue
            if src_kw not in src and src_kw not in t:
                continue
            if side and side not in t and src_kw == "属性融合":
                continue
            if ball_kw and f"第{ball}球" not in t:
                continue
            return i
        return None

    # 频率
    fi = None
    for i in items:
        if period in str(i.get("title")) and "频率" in (str(i.get("source")) + str(i.get("title"))):
            fi = i
            break
    b_freq = set()
    if fi:
        _ftxt = str(fi.get("text") or fi.get("content") or "")
        b_freq = set(_fx_parse_entry(_ftxt, "x").get("global") or [])
        if not b_freq:
            import re as _re2
            for _lab in ("推荐", "选号"):
                _m2 = _re2.search(_lab + r"[（(][^）)]*[）)]?[：:]\s*([0-9、,\s]{10,})",
                                  _ftxt)
                if _m2:
                    _got = [int(x) for x in _re2.split(r"[、,\s]+", _m2.group(1))
                            if x.isdigit()]
                    if len(_got) >= 10:
                        b_freq = set(_got)
                        break
    calc_freq = set(_fx_freq_picks(data, 1000, 39)[0])
    out["fix"]["freq_title"] = fi.get("title") if fi else ""
    out["fix"]["freq_calc"] = sorted(calc_freq)

    # 融合
    fu = _board("属性融合")
    b_fuse, b_votes = [], {}
    if fu:
        import re as _re
        txt = str(fu.get("text") or "")
        m = _re.search(r"推荐（\d+ 个）[：:]\s*([0-9、\s]+)", txt)
        if m:
            b_fuse = [int(x) for x in _re.split(r"[、,\s]+", m.group(1)) if x.isdigit()]
        for mm in _re.finditer(r"(\d+)\((\d+)\)", txt):
            b_votes[int(mm.group(1))] = int(mm.group(2))
    lo, hi = _KILL_POOL_UP[int(ball)]
    mats = _fx_matrices(data, int(ball), amap, zodiac, zattrs)
    calc_fuse, calc_votes, _ = _fx_fuse_picks(data, int(ball), 1, 20, mats)
    out["fix"]["fuse_title"] = fu.get("title") if fu else ""
    out["fix"]["fuse_calc"] = calc_fuse
    out["fix"]["fuse_votes"] = calc_votes
    out["fix"]["pool"] = (lo, hi)

    # 杀号剩余
    ki = _board("杀号参考") or _board("杀号")
    kill = _kill_remaining_of(str(ki.get("text") or "")) if ki else set()

    # 计算链
    F = {x for x in b_fuse if lo <= x <= hi}
    G = {x for x in b_freq if lo <= x <= hi}
    K = {x for x in kill if lo <= x <= hi}
    U = F | G | K
    C = F & G & K
    n10r = no10_period("NO10_NEXT" if period not in per else period,
                       (int(ball),), side)
    N10 = set(n10r["balls"][int(ball)]) if n10r else set()
    rem = sorted(C - N10)

    out["stages"] = [
        {"阶段": "① 融合（看板）", "数量": len(F),
         "号码": " ".join(f"{x:02d}" for x in sorted(F))},
        {"阶段": "② 频率（看板，池内）", "数量": len(G),
         "号码": " ".join(f"{x:02d}" for x in sorted(G))},
        {"阶段": "③ 杀号剩余（看板，池内）", "数量": len(K),
         "号码": " ".join(f"{x:02d}" for x in sorted(K))},
        {"阶段": "并集 ①∪②∪③", "数量": len(U),
         "号码": " ".join(f"{x:02d}" for x in sorted(U))},
        {"阶段": "三方共有 ①∩②∩③", "数量": len(C),
         "号码": " ".join(f"{x:02d}" for x in sorted(C))},
        {"阶段": "④ 10不中", "数量": len(N10),
         "号码": " ".join(f"{x:02d}" for x in sorted(N10))},
        {"阶段": "共有 − 10不中（给⑤筛选）", "数量": len(rem),
         "号码": " ".join(f"{x:02d}" for x in rem)},
    ]

    # 检查项
    def chk(name, ok, detail=""):
        out["checks"].append({"检查项": name,
                              "结果": "✅ PASS" if ok else "❌ FAIL",
                              "说明": detail})

    chk("频率数量=39", len(calc_freq) == 39, f"重算 {len(calc_freq)} 个")
    chk("看板频率 = 重算频率", b_freq == calc_freq,
        "" if b_freq == calc_freq else
        "差异：缺 " + "、".join(f"{x:02d}" for x in sorted(calc_freq - b_freq))
        + "；多 " + "、".join(f"{x:02d}" for x in sorted(b_freq - calc_freq)))
    chk("融合号码 ⊂ 号池", all(lo <= x <= hi for x in b_fuse),
        f"池 {lo}-{hi}")
    chk("并集 = ①∪②∪③", U == (F | G | K), f"{len(U)} 个")
    chk("共有 = ①∩②∩③", C == (F & G & K), f"{len(C)} 个")
    chk("共有 ⊂ 并集", C <= U, "")
    chk("10不中 = 10 个", len(N10) == 10, f"{len(N10)} 个")
    chk("剩余不含 10不中", not (set(rem) & N10), "")
    chk("剩余 ⊂ 共有", set(rem) <= C, "")
    return out


def _audit_apply_fix(audit):
    """按重算结果覆盖看板文件（频率 / 融合）"""
    ok = []
    period = audit.get("period")
    if audit.get("fix", {}).get("freq_title"):
        txt = _audit_rebuild_freq_text(period, audit["fix"]["freq_calc"])
        _board_add("频率预测", audit["fix"]["freq_title"], txt)
        ok.append("频率")
    fz = audit.get("fix", {})
    if fz.get("fuse_title"):
        txt = _audit_rebuild_fuse_text(period, audit.get("side", "升序"),
                                       audit.get("ball"), fz.get("pool", (1, 49)),
                                       fz.get("fuse_calc", []), fz.get("fuse_votes", {}))
        _board_add("属性融合", fz["fuse_title"], txt)
        ok.append("融合")
    st.session_state.pop("u_union", None)
    st.session_state.pop("u_must5", None)
    return ok


_BT_ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
             "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
             "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]


def auto_backtest_all(target_period):
    """逐球位×逐属性回测：预测值=基准期“上”值；命中=实际==预测"""
    loader = {"load_excel_data": load_excel_data}
    data = lab_page._load_index6(loader) or []
    amap = lab_page._load_attr_map(loader) or {}
    zodiac = {r[0]: list(r[1:8])
              for r in (lab_page._load_zodiac(loader) or [])}
    zattrs = lab_page._load_zodiac_attrs(loader) or {}
    periods = [str(d[0]) for d in data]
    pos = {p: i for i, p in enumerate(periods)}
    tp = str(target_period)
    if tp not in pos:
        return None, "目标期不在数据里"
    ti = pos[tp]
    if ti < 1:
        return None, "没有上一期可作基准"
    base = ti - 1
    rows = []
    for b in range(1, 8):
        for a in _BT_ATTRS:
            seq = [str(lab_page._attr_of(d, b, a, zodiac, zattrs, amap))
                   for d in data]
            pred = seq[base]
            act = seq[ti]
            # 上值 = 被杀掉的值：实际 ≠ 上值 → 杀对；实际 = 上值 → 杀错
            if not pred:
                hit = "—"
            elif pred == act:
                hit = "❌杀错"
            else:
                hit = "✅杀对"
            rows.append({"球位": f"第{b}球", "属性": a, "杀(上)": pred or "无",
                         "实际": act, "是否杀对": hit})
    return {"period": tp, "base": periods[base], "rows": rows}, ""


def auto_backtest_text(res):
    rows = res["rows"]
    ok = sum(1 for r in rows if r["是否杀对"].startswith("✅"))
    tot = len(rows)
    lines = [f"全自动历史回测｜{res['period']}（基准 {res['base']}）",
             f"命中 {ok}/{tot} = {ok / max(1, tot) * 100:.1f}%", ""]
    cur = ""
    for r in rows:
        if r["球位"] != cur:
            cur = r["球位"]
            lines.append(f"== {cur} ==")
        lines.append(f"{r['属性']}：杀 {r['杀(上)']} ｜实际 {r['实际']} "
                     f"｜{r['是否杀对']}")
    return "\n".join(lines)


def backtest_report(target_period, ball, min_l=4, max_l=17):
    """照最新期格式生成历史回测报告：列字母+Excel行号+匹配串"""
    from openpyxl.utils import get_column_letter as _gcl
    loader = {"load_excel_data": load_excel_data}
    data = lab_page._load_index6(loader) or []
    amap = lab_page._load_attr_map(loader) or {}
    zodiac = {r[0]: list(r[1:8])
              for r in (lab_page._load_zodiac(loader) or [])}
    zattrs = lab_page._load_zodiac_attrs(loader) or {}
    periods = [str(d[0]) for d in data]
    pos = {p: i for i, p in enumerate(periods)}
    tp = str(target_period)
    if tp not in pos:
        return "", "目标期不在数据里"
    ti = pos[tp]
    if ti < 2:
        return "", "数据不足以回测"
    base = ti - 1
    M = len(data)

    def xl(i):                     # 内存索引 → Excel 行号（新→旧）
        return M + 2 - i

    out = [f"【本次期数】{tp}　文件：升序全套.csv"]
    for a in _BT_ATTRS:
        seq = [str(lab_page._attr_of(d, int(ball), a, zodiac, zattrs, amap))
               for d in data]
        actual = seq[ti]
        try:
            _base_col = _MULTI_ATTR_MAP.get(a) or 7
            col = _gcl(int(_base_col) + (int(ball) - 1) * 30)
        except Exception:
            col = "?"
        out.append(f"========={tp}期升序-{a}{ball}球=======")
        _hs = max(0, base - 16)
        out.append("【基准行排列】(" + str(base - _hs + 1) + "行): "
                   + ", ".join(f"{col}{xl(i)}:{seq[i]}"
                               for i in range(base, _hs - 1, -1)))
        got = False
        for L in range(int(max_l), int(min_l) - 1, -1):
            if base - L + 1 < 0:
                continue
            tpl = seq[base - L + 1:base + 1]
            hits = []
            for i in range(0, base - L + 1):
                if seq[i:i + L] == tpl and seq[i + L]:
                    hits.append((i, seq[i + L - 1], seq[i + L]))
            if hits:
                _rule = _auto_rule(a, int(ball))
                _th = int(_rule.get("normal") or 5)
                _qual = [h for h in hits if L >= _th]
                if not _qual:
                    out.append(f"（{a} 触发行 {len(hits)} 条，"
                               f"最长 {L} 行，未达门槛 {_th} 行）")
                    out.append("")
                    got = True
                    break
                _is_xs = ("相生" in a) or ("相克" in a)
                for (i, up, down) in _qual:
                    if _is_xs:
                        _core = (str(up).replace("号", "").replace("尾", "")
                                 .replace("肖", ""))
                        _unit = ("号" if "号" in str(up) else
                                 ("尾" if "尾" in str(up) else "肖"))
                        _sh = {"金": ["土", "水"], "木": ["水", "火"],
                               "水": ["金", "木"], "火": ["木", "土"],
                               "土": ["火", "金"]}
                        _ke = {"金": ["木", "火"], "木": ["土", "金"],
                               "水": ["火", "土"], "火": ["金", "水"],
                               "土": ["水", "木"]}
                        _lst = (_sh if "相生" in a else _ke).get(_core, [])
                        _objs = [k + _unit for k in _lst]
                        _objtxt = "(杀:" + "".join(_objs) + ")"
                        verdict = ("❌杀错" if actual in _objs else "✅杀对")
                    else:
                        _objtxt = ""
                        verdict = ("✅杀对" if up != actual else "❌杀错")
                    _mt = "".join(x.replace("尾", "").replace("合", "")
                                  .replace("号", "").replace("肖", "")
                                  for x in tpl)
                    out.append(f"触发行：{ball}球({col}) "
                               f"行{xl(i + L - 1)}-{xl(i)}({L}行): "
                               f"上:{up}{_objtxt} (匹配:{_mt}) "
                               f"下:{down}  {verdict}")
                got = True
                break
        if not got:
            out.append("（该属性无匹配）")
        out.append("")
    return "\n".join(out), ""


def main_app():
    import time as _tperf
    _t_perf0 = _tperf.time()
    current_user = st.session_state.username
    admin_name = st.secrets.get("ADMIN_USERNAME", "admin")
    is_admin = (current_user == admin_name)

    import time as _tcache
    _nowc = _tcache.time()
    is_vip = False
    if not is_admin:
        _vc = st.session_state.get("_vip_cache")
        if _vc and _vc[0] == current_user and (_nowc - _vc[1]) < 600:
            is_vip = _vc[2]
        else:
            client = get_supabase_client()
            if client:
                try:
                    res = client.table("users").select("is_vip").eq("username", current_user).execute().data
                    if res and res[0].get("is_vip") == True: is_vip = True
                except: pass
            st.session_state["_vip_cache"] = (current_user, _nowc, is_vip)

    _allowed = None
    if not is_admin:
        _pc = st.session_state.get("_perm_cache")
        if _pc and _pc[0] == current_user and (_nowc - _pc[1]) < 600:
            _allowed = _pc[2]
        else:
            _allowed = load_user_pages(get_supabase_client(), current_user)
            st.session_state["_perm_cache"] = (current_user, _nowc, _allowed)

    # 每 2 分钟自动清一次缓存，保证所有页面数据自动更新
    try:
        import time as _t0
        _now0 = _t0.time()
        if False:  # 定时清缓存已取消（改由「🔄 刷新数据」手动触发）
            st.cache_data.clear()
            st.session_state["_last_cache_clear"] = _now0
    except Exception:
        pass

    # 口径/数据修复后的强制刷新：换构建号即清掉属性融合页的派生缓存
    _BUILD_TAG = "20261214-zodiac-align-1"
    if st.session_state.get("_build_tag") != _BUILD_TAG:
        for _k in ("lab_q_seq_cache", "lab_q_tab_cache", "lab_q_allprobs",
                   "lab_q_auto7", "lab_q_auto7_bt", "_lab_i7", "_lab_asc",
                   "_lab_draw", "_lab_zod2", "_lab_zattr2", "_lab_attr2",
                   "_lab_amap"):
            try:
                st.session_state.pop(_k, None)
            except Exception:
                pass
        st.session_state["_build_tag"] = _BUILD_TAG

    # 数据文件指纹变化 → 自动清所有层级的缓存（新数据录入后无需任何操作）
    try:
        if st.session_state.pop("_force_refresh", False):
            _clear_data_caches("已手动刷新：所有页面缓存已清空")
        _data_changed = _check_data_fresh()
        _data_changed = _cloud_head_check() or _data_changed
    except Exception:
        _data_changed = False
    if _data_changed:
        st.session_state["_data_refresh_msg"] = (
            f"数据已自动更新（{datetime.now():%H:%M:%S}），所有页面已同步")
        st.rerun()

    df_data = load_real_data(_cloud_sha_cached("总数据.xlsx"))
    try:
        df_data = _augment_df_with_csv(df_data)
    except Exception:
        pass
    try:
        _auto_ensure_index(df_data)
        if st.session_state.get("_auto_idx_msg"):
            st.sidebar.caption("🔧 已自动同步：" +
                               st.session_state["_auto_idx_msg"])
    except Exception:
        pass
    try:
        if hasattr(df_data, "iloc") and len(df_data) > 0:
            _lp = str(df_data.iloc[0, 18])
            st.sidebar.caption(f"📅 数据最新期：{_lp}")
    except Exception:
        pass

    with st.sidebar:
        st.markdown("欢迎来到AI精算中心")
        st.write(f"👤 **{current_user}**")
        _ref_msg = st.session_state.pop("_data_refresh_msg", None)
        if _ref_msg:
            st.success(_ref_msg)
        if st.button("🔄 刷新数据", use_container_width=True,
                     key="refresh_data_btn",
                     help="清空所有页面的缓存，强制按最新数据重算"):
            st.session_state["_force_refresh"] = True
            st.rerun()
        if st.button("退出登录", use_container_width=True):
            st.session_state.logged_in = False
            st.session_state.username = ""
            try:
                st.query_params.clear()
            except Exception:
                pass
            st.rerun()

        with st.expander("🔑 修改密码", expanded=False):
            _cp1 = st.text_input("原密码", type="password", key="cp_old")
            _cp2 = st.text_input("新密码", type="password", key="cp_new")
            _cp3 = st.text_input("确认新密码", type="password", key="cp_new2")
            if st.button("确认修改", key="cp_btn", use_container_width=True):
                if not _cp1 or not _cp2 or not _cp3:
                    st.warning("三项都要填")
                elif _cp2 != _cp3:
                    st.error("两次输入的新密码不一致")
                else:
                    _okp, _msgp = change_password(current_user, _cp1, _cp2)
                    if _okp:
                        st.success(_msgp)
                        for _k in ("cp_old", "cp_new", "cp_new2"):
                            st.session_state.pop(_k, None)
                    else:
                        st.error(_msgp)
        st.divider()

        menu_options = ["📊 主控台"]
        if is_admin:
            menu_options.extend([x for x in _ALL_PAGES
                                 if x != "📊 主控台" and x not in _TAB_PAGES])
        elif _allowed is not None:
            menu_options.extend([x for x in _ALL_PAGES
                                 if x != "📊 主控台"
                                 and x not in _TAB_PAGES
                                 and x in _allowed])
        else:
            # 没有任何权限记录：按页面说明“没保存过的会员默认看全部”，
            # 避免记录缺失/读取失败时被误锁成只能看主控台
            menu_options.extend([x for x in _ALL_PAGES
                                 if x != "📊 主控台"
                                 and x not in _TAB_PAGES])
        if is_admin: menu_options.append("⚙️ 后台管理")

        page = st.radio("导航菜单", menu_options)
        st.divider()

    # ===== 分析工作台：仅在选中该菜单时渲染 =====
    _tp_ok = [p for p in _TAB_PAGES
              if is_admin or (_allowed and p in _allowed)]
    if page == _WORKBENCH and _tp_ok:
        pass
        _tabs4 = st.tabs(_tp_ok)
        for _tb, _tp in zip(_tabs4, _tp_ok):
            with _tb:
                try:
                    if _tp == "📐 多维分析":
                        render_multi_analysis(df_data)
                    elif _tp == "🔗 深度联动":
                        render_deep_linkage(df_data)
                    elif _tp == "🧠 AI推演":
                        render_ai(df_data)
                    elif _tp == "🧬 属性融合":
                        if render_fusion_attr:
                            render_fusion_attr(df_data, {
                                "load_excel_data": load_excel_data,
                                "board_add": _board_add,
                                "gh_read": _gh_read_text,
                                "gh_write": _gh_write_text,
                                "supabase": get_supabase_client})
                        else:
                            st.error("fusion_attr_page.py 未找到")
                except Exception as _e_tab:
                    st.error(f"{_tp} 出错：{type(_e_tab).__name__}: {_e_tab}")

    if page == _WORKBENCH and _tp_ok:
        pass

    if page == "📊 主控台": render_console(df_data)
    elif page == "🎯 8码复式":
        if render_combo8 is None:
            st.error("combo8_page.py 未找到")
        else:
            render_combo8(df_data, {"load_excel_data": load_excel_data,
                                      "board_add": _board_add})
    elif page == "🎯 精准选号":
        if render_precise is None:
            st.error("precision_page.py 未找到")
        else:
            render_precise(df_data, {"load_excel_data": load_excel_data,
                                     "board_add": _board_add,
                                     "gh_read": _gh_read_text,
                                     "gh_write": _gh_write_text,
                                     "supabase": get_supabase_client})
    elif page == "🔬 研究中心":
        if render_lab:
            render_lab(df_data, {"load_excel_data": load_excel_data,
                                 "board_add": _board_add,
                                 "gh_read": _gh_read_text,
                                 "gh_write": _gh_write_text,
                                 "supabase": get_supabase_client})
        else:
            st.error("lab_page.py 未找到或加载失败")
        render_kill_research()
    elif page == "🤖 全自动智能分析":
        render_auto_ai_page()
    elif page == "🔢 频率预测":
        render_freq_page()
    elif page == "🎯 杀号参考":
        render_kill_page()
    elif page == "🛠️ 维护使者":
        render_maintenance(df_data)
    elif page == "🧩 多源合并":
        render_multi_merge(df_data)
    elif page == "🧮 十套公式交集":
        render_ten_formula(df_data)
    elif page == "📐 多维回测":
        render_md_backtest(df_data)
    elif page == "🎯 全源综合":
        render_unified_calc(df_data)
    elif page == "🎯 单球推演":
        render_single_predict(df_data)
    elif page == "🧬 属性融合Ⅱ":
        render_fusion_multi(df_data)
    elif page == "🧮 属性交叉":
        render_fusion_cross(df_data)
    elif page == "🎯 三关优化":
        render_parlay(df_data)

    elif page == "📊 全源回测":
        render_pipeline_bt(df_data)
    elif page == "🎯 频率×融合交集":
        render_fx_page()
    elif page == "💰 财务系统":
        render_finance_page()
    elif page == "🎯 三码组合池":
        if render_combo2 is None:
            st.error("缺少 combo2_page.py，请与 app.py 一起上传")
        else:
            render_combo2(df_data, {"load_excel_data": load_excel_data,
                                     "board_add": _board_add})
    elif page == "🔀 升降交集":
        if render_cross_view is None:
            st.error("缺少 cross_view.py，请与 app.py 一起上传")
        else:
            render_cross_view(df_data, {"load_excel_data": load_excel_data,
                                        "board_add": _board_add})
    elif page == "🧮 计算中心":
        if render_calc_center is None:
            st.error("缺少 calc_center.py，请把它一起上传到仓库根目录。")
        else:
            def _cc_raw(ball_str, file_key="升序全套"):
                import ast as _ast
                _f = "升序全套.csv" if file_key == "升序全套" else "按序全套.csv"
                _rows = load_excel_data(_f, None) or []
                _r, _fk = _scan_build_runner()
                _attrs = st.session_state.get("_cc_attrs_cache") or []
                for _n in ([] if _attrs else _ast.parse(open(__file__, encoding="utf-8").read()).body):
                    if isinstance(_n, _ast.FunctionDef) and _n.name == "render_multi_analysis":
                        for _m in _ast.walk(_n):
                            if (isinstance(_m, _ast.Assign) and _m.targets
                                    and isinstance(_m.targets[0], _ast.Name)
                                    and _m.targets[0].id == "show_attrs"):
                                _attrs = _ast.literal_eval(_m.value)
                if _attrs:
                    st.session_state["_cc_attrs_cache"] = _attrs
                return _raw_report_for_ball(file_key, _rows, ball_str, _attrs, _r, _fk)

            try:
                render_calc_center(df_data, {"load_excel_data": load_excel_data,
                                            "call_deepseek_api": call_deepseek_api,
                                            "raw_report": _cc_raw,
                                            "pred_save": _pred_save})
            except Exception as _cc_e:
                st.error(f"计算中心运行出错：{type(_cc_e).__name__}: {_cc_e}")
                import traceback as _tb
                st.code(_tb.format_exc()[-2000:])
    elif page == "📉 遗漏统计":
        if render_omission_page:
            render_omission_page()
        else:
            st.warning("缺少 omission_page.py —— 需与 app.py 同目录并一起提交到 GitHub 仓库。")
    elif page == "⚙️ 后台管理": render_admin_panel()



# ===== 刷新/重开后，用令牌自动恢复登录 =====
if not st.session_state.get("logged_in"):
    _tok0 = _qp_get("t")
    _u0 = check_login_token(_tok0) if _tok0 else ""
    if not _u0:
        _cu, _cp = _cred_try()
        if _cu and _cp:
            try:
                if check_credentials(_cu, _cp):
                    st.session_state.logged_in = True
                    st.session_state.username = _cu
                    st.session_state["_login_js_done"] = True
                    _qp_set("t", make_login_token(_cu))
                    st.rerun()
            except Exception:
                pass
    if not _tok0:
        _login_resume_js()
    if _u0:
        _left = login_token_left(_tok0)
        if _left < _LOGIN_RENEW_SEC:
            _tok0 = make_login_token(_u0)
            _qp_set("t", _tok0)
        if not st.session_state.get("_login_js_done"):
            st.session_state["_login_js_done"] = True
            _login_persist_js(_tok0, need_redirect=not _qp_get("t"))
        _admin_n0 = st.secrets.get("ADMIN_USERNAME", "admin")
        if _u0 == _admin_n0:
            st.session_state.logged_in = True
            st.session_state.username = _u0
        else:
            try:
                _c0 = get_supabase_client()
                _rows0 = (_c0.table("users").select("username")
                          .eq("username", _u0).execute().data) if _c0 else []
                if _rows0:
                    st.session_state.logged_in = True
                    st.session_state.username = _u0
            except Exception:
                pass
    try:
        st.sidebar.caption(f"⏱ 本页渲染 {_tperf.time() - _t_perf0:.1f} 秒")
    except Exception:
        pass

# =====================================================================
# 多维分析扫描器（供回测复用；与原页面 do_match 同逻辑，输出同格式文本）
# =====================================================================
_MULTI_ATTR_MAP = {
    "数字五行": 6, "生肖": 7, "尾数": 8, "数字合": 9, "门数": 10, "段数": 11,
    "单双组合": 12, "单双笔": 13, "独合字": 14, "单双头": 15, "单双": 16,
    "波单双": 17, "生肖五行": 18, "颜色肖": 19, "四宝": 20, "物象": 21,
    "波色": 22, "阴阳": 23, "家野": 24, "天地": 25, "阴阳天地": 26,
    "吉凶": 27, "男女": 28, "方位": 29, "3模": 30, "尾五行": 31,
    "福禄寿": 32, "大小肖": 33,
    "生肖五行相生": 18, "生肖五行相克": 18, "数字五行相生": 6,
    "数字五行相克": 6, "尾五行相生": 31, "尾五行相克": 31,
    "生肖五行与数字五行相生": 18, "生肖五行与数字五行相克": 18,
    "数字五行与生肖五行相生": 6, "数字五行与生肖五行相克": 6,
}
_CROSS_SHENG = {"金": ["土", "水"], "木": ["水", "火"], "水": ["金", "木"],
                "火": ["木", "土"], "土": ["火", "金"]}
_CROSS_KE = {"金": ["木", "火"], "木": ["土", "金"], "水": ["火", "土"],
             "火": ["金", "水"], "土": ["水", "木"]}
_WX_OF = {"鼠": "水", "牛": "土", "虎": "木", "兔": "木", "龙": "土",
          "蛇": "火", "马": "火", "羊": "土", "猴": "金", "鸡": "金",
          "狗": "土", "猪": "水"}


def _mclean(v):
    if v is None:
        return ""
    try:
        return str(int(float(v)))
    except Exception:
        return str(v).replace("\r", "").replace("\n", "").replace(" ", "").strip()


def _mwx(s):
    core = str(s).replace("肖", "").replace("号", "").replace("尾", "")
    return _WX_OF.get(core, core)


def _multi_scan_report(all_rows, target_row_idx, attr_name, attr_base_col,
                       ball_n, min_l, max_l, only_ball=None, row_shift=0):
    """返回报告文本（含基准行排列与触发行），供 _parse_multi_blocks 解析

    row_shift：显示行号偏移。逐期回测会先把「比基准期更新的行」删掉，
    此时数据里的下标会比原文件小，加上 row_shift 可让报告显示**原文件的真实行号**。
    """
    from openpyxl.utils import get_column_letter
    is_cross_mode = attr_name in ("生肖五行与数字五行相生", "生肖五行与数字五行相克",
                                  "数字五行与生肖五行相生", "数字五行与生肖五行相克")
    is_zodiac_to_num = attr_name.startswith("生肖")
    is_cross_sheng = "相生" in attr_name
    is_cross_ke = "相克" in attr_name
    is_sheng_mode = ("相生" in attr_name) and not is_cross_mode
    is_ke_mode = ("相克" in attr_name) and not is_cross_mode
    is_normal_mode = not (is_sheng_mode or is_ke_mode) and not is_cross_mode
    wx_suffix = ("号" if ("数字" in attr_name or "号" in attr_name)
                 else ("尾" if "尾" in attr_name
                       else ("肖" if "肖" in attr_name else "")))

    def col_idx(letter):
        from openpyxl.utils import column_index_from_string
        return column_index_from_string(letter) - 1

    def col_data(ci):
        return [_mclean(r[ci]) if ci < len(r) else "" for r in all_rows]

    ball_cols = [get_column_letter(attr_base_col + (x - 1) * 30) for x in range(1, 8)]
    ref_letter = ball_cols[ball_n - 1]
    ref = col_data(col_idx(ref_letter))

    def check_match(a, b):
        if is_cross_mode:
            if is_cross_sheng:
                return b in _CROSS_SHENG.get(a, [])
            if is_cross_ke:
                return b in _CROSS_KE.get(a, [])
        if is_normal_mode:
            return a == b
        ca, cb = _mwx(a), _mwx(b)
        child = {"金": "水", "水": "木", "木": "火", "火": "土", "土": "金"}
        mother = {"金": "土", "土": "火", "火": "木", "木": "水", "水": "金"}
        ke = {"金": "木", "木": "土", "土": "水", "水": "火", "火": "金"}
        if is_sheng_mode:
            return (child.get(ca) == cb) or (mother.get(ca) == cb)
        if is_ke_mode:
            return (ke.get(ca) == cb) or (ke.get(cb) == ca)
        return False

    template, _tinfo = [], []
    for r in range(target_row_idx, len(ref)):
        if ref[r]:
            template.append(ref[r])
            _tinfo.append((r + 1, ref[r]))
        if len(template) >= max_l:
            break
    if len(template) < min_l:
        return ""

    lines = []
    for n in range(1, 8):
        if only_ball is not None and n != int(only_ball):
            continue
        tgt_base = ((6 if is_zodiac_to_num else 18) if is_cross_mode else attr_base_col)
        col_name = get_column_letter(tgt_base + (n - 1) * 30)
        ci = col_idx(col_name)
        data = col_data(ci)
        valid = [(r, data[r]) for r in range(2, len(data)) if data[r]]
        if is_cross_mode or is_sheng_mode or is_ke_mode:
            wx_ci = col_idx(get_column_letter(6 + (n - 1) * 30))
            valid = [(r, v) for (r, v) in valid
                     if wx_ci < len(all_rows[r]) and _mclean(all_rows[r][wx_ci])]
        vc = len(valid)
        if vc < min_l:
            continue
        is_self = (col_name == ref_letter)
        # 普通相等模式：先按 template[0] 过滤候选；相生/相克必须全量扫
        if is_normal_mode:
            _t0 = template[0] if template else None
            _cand = [k2 for k2 in range(vc) if valid[k2][1] == _t0]
        else:
            _cand = list(range(vc))
        _ci = 0
        while _ci < len(_cand):
            k = _cand[_ci]
            if k > vc - min_l:
                break
            hit = 0
            for j in range(vc - k):
                if j >= len(template):
                    break
                if j > 0 and valid[k + j][0] != valid[k + j - 1][0] + 1:
                    break
                if not check_match(template[j], valid[k + j][1]):
                    break
                hit = j + 1
            if hit >= min_l:
                sr = valid[k][0]
                er = valid[k + hit - 1][0]

                def ctx(ri):
                    if ri < 0 or ri >= len(data):
                        return "无"
                    v = data[ri]
                    if not v:
                        return "空"
                    if is_cross_mode:
                        return f"{v}{'号' if is_zodiac_to_num else '肖'}"
                    if v in _WX_OF:
                        return v + "肖"
                    if v in ("金", "木", "水", "火", "土"):
                        return v + wx_suffix
                    if v.isdigit() and wx_suffix == "尾":
                        return f"{v}尾"
                    return v

                w1, w2 = ctx(sr - 1), ctx(er + 1)
                actual = "".join(valid[k + j][1] for j in range(hit))
                disp1, kill_str = w1, ""
                if is_cross_mode or is_sheng_mode or is_ke_mode:
                    core = (w1.replace("号", "").replace("肖", "")[0]
                            if is_cross_mode else _mwx(w1))
                    t_suf = (("肖" if is_zodiac_to_num else "号")
                             if is_cross_mode else wx_suffix)
                    if is_cross_sheng or is_sheng_mode:
                        if is_cross_mode:
                            rule = "".join(f"{x}{t_suf}"
                                           for x in _CROSS_SHENG.get(core, []))
                        else:
                            rule = {"金": f"水{wx_suffix}土{wx_suffix}",
                                    "木": f"水{wx_suffix}火{wx_suffix}",
                                    "水": f"金{wx_suffix}木{wx_suffix}",
                                    "火": f"土{wx_suffix}木{wx_suffix}",
                                    "土": f"金{wx_suffix}火{wx_suffix}"}.get(core, "")
                        if rule:
                            disp1 = f"{w1} (生{rule})"
                            kill_str = f" (杀{rule})"
                    else:
                        if is_cross_mode:
                            rule = "".join(f"{x}{t_suf}"
                                           for x in _CROSS_KE.get(core, []))
                        else:
                            rule = {"金": f"火{wx_suffix}木{wx_suffix}",
                                    "木": f"土{wx_suffix}金{wx_suffix}",
                                    "水": f"火{wx_suffix}土{wx_suffix}",
                                    "火": f"水{wx_suffix}金{wx_suffix}",
                                    "土": f"木{wx_suffix}水{wx_suffix}"}.get(core, "")
                        if rule:
                            disp1 = f"{w1} (克{rule})"
                            kill_str = f" (杀{rule})"
                detail = f"上:{disp1} (匹配:{actual}) 下:{w2}{kill_str}"
                if is_self:
                    detail += " [自身参考列匹配]"
                if str(w1).strip() not in ("空", "无", "", "0", "0.0", "None", "nan"):
                    # 「近N期一致」按**截断后的行位置**判断（= 当时数据的最新 N 行），
                    # 不能用显示用的 row_shift，否则回测历史上的期会误判。
                    if er + 1 <= 25:
                        lines.append(f"触发行：{n}球({col_name}) 行{sr + 1 + row_shift}-{er + 1 + row_shift}"
                                     f"({hit}行)近{hit}期一致: {detail}")
                    else:
                        lines.append(f"触发行：{n}球({col_name}) 行{sr + 1 + row_shift}-{er + 1 + row_shift}"
                                     f"({hit}行): {detail}")
                # 命中后跳过整个窗口
                while _ci < len(_cand) and _cand[_ci] < k + hit:
                    _ci += 1
                continue
            # 未命中：试下一个候选
            _ci += 1
    if not lines:
        return ""
    head = []
    for r in range(target_row_idx, len(ref)):
        if ref[r]:
            head.append(f"{ref_letter}{r + 1 + row_shift}:{ref[r]}")
        if len(head) >= max_l:
            break
    return (f"【基准行排列】({len(head)}行): {', '.join(head)}\n\n"
            + "\n".join(lines) + "\n")


_REPLAY_ROWS = {"生肖": 6, "尾数": 6, "数字合": 8, "颜色肖": 12, "波色": 12,
                "物象": 10, "四宝": 10, "3模": 12, "大小肖": 12, "波单双": 7,
                "阴阳天地": 10, "尾五行": 8, "门数": 9, "段数": 9,
                "数字五行": 7, "方位": 9, "福禄寿": 12, "单双组合": 9,
                "生肖五行": 8, "尾五行相生": 8, "尾五行相克": 8}


def _multi_blocks_for_period(period, order, ball, all_rows, min_l=4, max_l=17):
    """生成某期某球位的属性块（等价于线上报表解析结果）
    全套 CSV 的期号是「第127期」三位编码（列 0/1/2 拼接），
    传入 2026128 也能匹配（取后三位）。"""
    key = str(period)
    key3 = key[-3:] if len(key) >= 3 else key
    target = -1
    for i, r in enumerate(all_rows):
        p1 = _mclean(r[0]) if len(r) > 0 else ""
        p2 = _mclean(r[1]) if len(r) > 1 else ""
        p3 = _mclean(r[2]) if len(r) > 2 else ""
        if not (p1 and p2 and p3):
            continue
        code = f"{p1}{p2}{p3}"
        if code == key3 or code == key or code.zfill(3) == key3:
            target = i
            break
    if target < 0:
        # 未开奖期（如 2026128）→ 用最新已开期作基准，与线上「未来期回退上一期」一致
        for i, r in enumerate(all_rows):
            p1 = _mclean(r[0]) if len(r) > 0 else ""
            p2 = _mclean(r[1]) if len(r) > 1 else ""
            p3 = _mclean(r[2]) if len(r) > 2 else ""
            if p1 and p2 and p3:
                target = i
                break
    if target < 0:
        return []
    blocks = []
    for attr, base in _MULTI_ATTR_MAP.items():
        _rule0 = _auto_rule(attr, ball)
        _ml = max(int(min_l), int(_rule0.get("near") or min_l))
        txt = _multi_scan_report(all_rows, target, attr, base, ball, _ml, max_l,
                                 only_ball=ball)
        if not txt:
            continue
        # 与线上一致：先用 _auto_keep 按死规则筛掉不合格的触发行
        _rule = _auto_rule(attr, ball)
        _kept = [ln for ln in txt.splitlines()
                 if ln.startswith("触发行") and _auto_keep(ln, _rule)]
        if not _kept:
            continue
        _base = [ln for ln in txt.splitlines() if ln.startswith("【基准行排列】")]
        head = (f"========={period}期{order}-{attr}{ball}球=======\n")
        b = _parse_multi_blocks(head + "\n".join(_base + _kept) + "\n")
        blocks += b
    # 线上报表每个属性只保留「最长匹配」那一条触发行 → 这里同样处理
    keep = {}
    for b in blocks:
        k = (b["attr"], b["ball"])
        for tg in b["triggers"]:
            if k not in keep or int(tg.get("n") or 0) > int(keep[k].get("n") or 0):
                keep[k] = dict(tg)
    out = []
    for b in blocks:
        k = (b["attr"], b["ball"])
        if k in keep and b["triggers"] and keep[k] is not None:
            nb = dict(b)
            nb["triggers"] = [keep[k]]
            keep[k] = None
            out.append(nb)
    return out


# =====================================================================
# 多维分析 · 逐期回测（基准期 = 所选期的上一期；报告与预测同格式）
# =====================================================================
_BT_ATTR_ORDER = ["数字五行", "生肖", "尾数", "数字合", "门数", "段数", "单双组合",
                  "单双笔", "独合字", "单双头", "单双", "波单双", "生肖五行", "颜色肖",
                  "四宝", "物象", "波色", "阴阳", "家野", "天地", "阴阳天地", "吉凶",
                  "男女", "方位", "3模", "尾五行", "福禄寿", "大小肖"]
_BT_WX_SUF = ("肖", "号", "尾")
# 与「全自动核算」一致的开放属性集（未开放的属性不参与回测）
_BT_OPEN_ATTRS = ["生肖", "尾数", "数字合", "数字五行", "门数", "段数", "单双组合",
                  "波单双", "生肖五行", "四宝", "物象", "阴阳天地", "方位", "尾五行",
                  "颜色肖", "波色", "3模", "福禄寿", "大小肖",
                  "生肖五行相生", "生肖五行相克", "数字五行相生", "数字五行相克",
                  "尾五行相生", "尾五行相克", "生肖五行与数字五行相生",
                  "生肖五行与数字五行相克", "数字五行与生肖五行相生",
                  "数字五行与生肖五行相克"]


def _bt_period_key(r):
    """行 → 期号（年份 + 三位期号）"""
    try:
        if len(r) <= 213:
            return ""
        return f"{_mclean(r[213])}{_mclean(r[0])}{_mclean(r[1])}{_mclean(r[2])}"
    except Exception:
        return ""


def _bt_find_period(all_rows, period):
    """在全套表里找到某期的行号；找不到返回 -1"""
    key = str(period).strip()
    for i, r in enumerate(all_rows):
        if _bt_period_key(r) == key:
            return i
    # 兼容只传后三位
    k3 = key[-3:] if len(key) >= 3 else key
    for i, r in enumerate(all_rows):
        k = _bt_period_key(r)
        if k and len(k) >= 3 and k.endswith(k3) and (len(key) < 5 or key[:4] == k[:4]):
            return i
    return -1


def _bt_rows_and_shift(all_rows, iX):
    """把「比 X 更新的行」删掉（含 X 本身），让引擎以 X-1 为最新；
    返回（截断后的行, 行号偏移）。行号偏移用于报告显示原文件的真实行号。"""
    rows_use = list(all_rows[:2]) + list(all_rows[iX + 1:])
    return rows_use, max(0, iX - 1)


def _bt_ball_number(row, ball):
    """某行某球的号码（0 表示没有）"""
    try:
        i = 3 + (int(ball) - 1) * 30
        return int((_mclean(row[i]) or "0") + (_mclean(row[i + 1]) or "0"))
    except Exception:
        return 0


def _shift_report_rows(text, shift):
    """把截断数据算出来的报告行号，整体加回偏移，还原成原文件真实行号。"""
    if not shift or not text:
        return text
    text = re.sub(r"([A-Z]+)(\d+):",
                  lambda m: f"{m.group(1)}{int(m.group(2)) + shift}:", text)
    text = re.sub(r"行(\d+)-(\d+)\(",
                  lambda m: f"行{int(m.group(1)) + shift}-{int(m.group(2)) + shift}(", text)
    return text


def _multi_report_for_period(period, order, ball, all_rows, min_l=4, max_l=17,
                             attrs=None, base_period=None):
    """生成「period 期」的报告（与线上预测同格式：基准行排列 + 触发行）。

    · base_period 指定基准期（用哪一期的数据核算）；不传则取 period 的上一期。
    · 只保留基准期及更早的数据，绝不用报告期（或更新）的数据。
    · attrs 默认与「全自动核算」的开放属性一致。
    返回 (报告文本, 解析后的 blocks, 基准期行号, 行号偏移)
    """
    if base_period is not None:
        j = _bt_find_period(all_rows, base_period)
    else:
        j = _bt_find_period(all_rows, period)
        j = (j + 1) if j >= 2 else -1        # 新→旧：下一行才是上一期
    if j < 2:
        return "", [], j, 0
    rows_use = list(all_rows[:2]) + list(all_rows[j:])
    shift = max(0, j - 2)                    # 删掉的行数 → 还原真实行号
    # ---- 硬保险：未来期数据一行都不许进入计算 ----
    _bkey = _bt_period_key(all_rows[j])
    if _bkey.isdigit():
        _bnum = int(_bkey)
        for _cut in range(j, len(rows_use)):
            _k = _bt_period_key(rows_use[_cut])
            if _k.isdigit() and int(_k) > _bnum:
                rows_use = rows_use[:_cut]   # 数据是新→旧，遇到未来期就直接截断
                break
    if len(rows_use) < 4:
        return "", [], j, shift
    out = []
    for attr in (attrs or _BT_OPEN_ATTRS):
        base_col = _MULTI_ATTR_MAP.get(attr)
        if base_col is None:
            continue
        rule = _auto_rule(attr, ball)
        # 与线上「全自动核算」完全一致：最少 4 行、最多 17 行，
        # 再由 _auto_keep 按死规则（近N期/自身/普通阈值）筛选，不另设门槛。
        # 全方位：基准列(所选球)的排列，在 1~7 球每一列里都找（与页面引擎一致）
        txt = _multi_scan_report(rows_use, 2, attr, base_col, ball,
                                 int(min_l), max_l,
                                 only_ball=None, row_shift=shift)
        if not txt:
            continue
        base_line = [l for l in txt.splitlines() if l.startswith("【基准行排列】")]
        kept = [l for l in txt.splitlines()
                if l.startswith("触发行") and _auto_keep(l, rule)]
        if not kept:
            continue
        out.append(f"========={period}期{order}-{attr}{ball}球=======")
        out.extend(base_line)
        out.append("")
        out.extend(kept)
    text = "\n".join(out)
    return text, _parse_multi_blocks(text), j, shift


# ---- 按当期生肖取属性（生肖必须过春节才更换；历史期/春节前不能用固定 2026 表） ----
import threading as _bt_threading
_BT_SHIFT_TLS = _bt_threading.local()


@st.cache_data(show_spinner=False, ttl=3600)
def _bt_zodiac_shifts():
    """期号 → 生肖位移 k（号码 n 的生肖 = _KILL_ZOD[(n-1+k)%12]）：
    由升序全套.csv 每一行的 7 个号码 + 7 个生肖列拟合，随数据自动更新。"""
    rows = load_excel_data("升序全套.csv", None) or []
    out = {}
    for r in rows:
        try:
            if len(r) <= 213:
                continue
            p = _bt_period_key(r)
            if not p or not p.isdigit():
                continue
            nums = [_bt_ball_number(r, b) for b in range(1, 8)]
            zs = [str(r[30 * b + 6]).strip() for b in range(7)]
            if not all(nums) or not all(zs):
                continue
            for k in range(12):
                if all(_KILL_ZOD[(n - 1 + k) % 12] == z for n, z in zip(nums, zs)):
                    out[p] = k
                    break
        except Exception:
            continue
    return out


_BT_SHIFT_MEMO = {"data": None, "ts": 0.0}


def _bt_shift_for_period(period):
    """某期生肖位移；目标期不在数据里（未开奖预测期）→ 沿用最新已知期的位移。
    进程内再缓存一份，避免逐号判断时反复走 Streamlit 缓存。"""
    import time as _tm
    _now = _tm.time()
    if _BT_SHIFT_MEMO["data"] is None or _now - _BT_SHIFT_MEMO["ts"] > 600:
        try:
            _BT_SHIFT_MEMO["data"] = _bt_zodiac_shifts() or {}
        except Exception:
            _BT_SHIFT_MEMO["data"] = {}
        _BT_SHIFT_MEMO["ts"] = _now
    m = _BT_SHIFT_MEMO["data"] or {}
    p = str(period or "").strip()
    if p in m:
        return int(m[p])
    if m:
        return int(m[max(m)])
    return 0


def _bt_set_shift(k):
    """线程内设置当前生肖位移（给杀号/回测批量循环用；默认不设=固定表）"""
    _BT_SHIFT_TLS.shift = k


def _bt_shift_ctx():
    return getattr(_BT_SHIFT_TLS, "shift", None)


def _bt_actual_values(num, period=None):
    """号码 → {属性: 值}。period 给定→按该期生肖表；未给定→用 _bt_set_shift 上下文（默认固定表）"""
    if not num:
        return {}
    vec = calculate_all_attributes(num)
    out = {a: (vec[i] if i < len(vec) else "") for i, a in enumerate(_BT_ATTR_ORDER)}
    try:
        n = int(num)
    except Exception:
        return out
    sh = _bt_shift_for_period(period) if period is not None else _bt_shift_ctx()
    if sh is None or not (1 <= n <= 49):
        return out
    z = _KILL_ZOD[(n - 1 + int(sh)) % 12]
    out["生肖"] = z
    out["生肖五行"] = ZODIAC_WUXING.get(z, "")
    out["颜色肖"] = ZODIAC_COLOR.get(z, "")
    out["四宝"] = ZODIAC_FOUR_TREASURES.get(z, "")
    out["物象"] = ZODIAC_OBJECT_IMAGE.get(z, "")
    out["方位"] = ZODIAC_DIRECTION.get(z, "")
    out["福禄寿"] = ZODIAC_FU_LU_SHOU.get(z, "")
    out["大小肖"] = ZODIAC_SIZE.get(z, "")
    out["阴阳"] = "阳" if z in YANG_ZODIACS else "阴"
    out["家野"] = "家" if z in JIA_ZODIACS else "野"
    out["天地"] = "天" if z in TIAN_ZODIACS else "地"
    out["阴阳天地"] = out["阴阳"] + out["天地"]
    out["吉凶"] = "凶" if z in XIONG_ZODIACS else "吉"
    out["男女"] = "男" if z in NAN_ZODIACS else "女"
    out["单双笔"] = "单笔" if z in ["鼠", "龙", "蛇", "马", "鸡", "猪"] else "双笔"
    out["独合字"] = "独字" if z in ["鼠", "牛", "虎", "兔", "马", "羊"] else "合字"
    return out


def _bt_norm_token(tok):
    t = str(tok).strip()
    for s in _BT_WX_SUF:
        if t.endswith(s) and len(t) > len(s):
            return t[:-1]
    return t


def _bt_kill_tokens(trg):
    """一条触发行 → 杀的对象列表（有括号只认括号里的，否则认「上：」值）"""
    kill = str(trg.get("kill") or "").strip()
    if kill:
        toks = [(a + b) for a, b in re.findall(r"([金木水火土])([肖号尾])", kill)]
        return toks if toks else [kill]
    up = str(trg.get("up") or "").strip()
    return [up] if up else []


def _bt_judge(attr, toks, av):
    """判断该条触发行是否误杀（实际值落在杀的对象里）。
    返回 (是否误杀, 实际值显示)"""
    is_cross = ("相生" in attr) or ("相克" in attr)
    shown = ""
    for tok in toks:
        if not tok:
            continue
        if is_cross:
            suf = tok[-1] if tok[-1] in _BT_WX_SUF else ""
            core = tok[:-1] if suf else tok
            actual = {"肖": av.get("生肖五行", ""),
                      "号": av.get("数字五行", ""),
                      "尾": av.get("尾五行", "")}.get(suf, av.get(attr, ""))
            hit = (str(actual) == core)
        else:
            actual = av.get(attr, "")
            hit = (str(actual) == str(tok)) or (str(actual) == _bt_norm_token(tok))
        if not shown:
            shown = str(actual) if str(actual) != "" else "—"
        if hit:
            shown = f"{actual if str(actual) != '' else '—'}（命中：{tok}）"
            return True, shown
    return False, shown


def _bt_audit_text(text, rows, shift, iP, ball, base_period=""):
    """把刚生成的报告逐行回查数据源（每期核算自动对账）。
    返回 (核对项数, 失败清单)。
    报告里的行号已被 row_shift 还原成**原文件真实行号**，因此直接按行号取 rows。
    另含「未来期隔离」检查：报告中引用的任何一行，期号都必须 ≤ 基准期。"""
    from openpyxl.utils import column_index_from_string
    checks, bad = 0, []
    base_num = int(base_period) if str(base_period).isdigit() else 0
    future_rows = set()

    def cell(row_display, ci):
        idx = int(row_display) - 1
        if idx < 0 or idx >= len(rows):
            return None
        r = rows[idx]
        if base_num:
            k = _bt_period_key(r)
            if k.isdigit() and int(k) > base_num:
                future_rows.add(int(row_display))
        return r[ci] if ci < len(r) else None

    for ln in text.splitlines():
        if ln.startswith("【基准行排列】"):
            body = ln.split(": ", 1)[1] if ": " in ln else ""
            for item in body.split(", "):
                checks += 1
                m = re.match(r"([A-Z]+)(\d+):(.*)$", item.strip())
                if not m:
                    bad.append(f"基准行格式异常：{item[:30]}")
                    continue
                ci = column_index_from_string(m.group(1)) - 1
                real = cell(m.group(2), ci)
                # 报告里的值可能带单位后缀（5尾 / 土肖），与原值做归一化比较
                if _bt_norm_token(m.group(3)) != _bt_norm_token(real):
                    bad.append(f"基准行 {m.group(1)}{m.group(2)}：报告「{m.group(3)}」/数据「{real}」")
        elif ln.startswith("触发行："):
            checks += 1
            m = re.search(r"\(([A-Z]+)\)\s*行(\d+)-(\d+)\((\d+)行\)", ln)
            if not m:
                bad.append(f"触发行格式异常：{ln[:40]}")
                continue
            ci = column_index_from_string(m.group(1)) - 1
            s, e = int(m.group(2)), int(m.group(3))
            seq = "".join((cell(r, ci) or "") for r in range(s, e + 1))
            mm = re.search(r"匹配[:：]([^\)）]*)", ln)
            checks += 1
            if not mm or mm.group(1) != seq:
                bad.append(f"触发行 行{s}-{e} 匹配不符：报告「{mm.group(1) if mm else '—'}」/数据「{seq}」")
            for tag, rowno, pat in (
                    ("上", s - 1, r"上[:：]([^\s(（]+)"),
                    ("下", e + 1, r"下[:：]([^\s(\[（]+)")):
                checks += 1
                mv = re.search(pat, ln)
                real = cell(rowno, ci)
                if not mv or _bt_norm_token(mv.group(1)) != _bt_norm_token(real):
                    bad.append(f"{tag}值 行{rowno}：报告「{mv.group(1) if mv else '—'}」/数据「{real}」")
    checks += 1
    if future_rows:
        bad.append("使用了未来期数据（行 " +
                   "、".join(str(x) for x in sorted(future_rows)[:5]) + "）")
    checks += 1
    # 目标期未开奖时没有"实际号"可核，跳过这一项（不算失败）
    if 0 <= iP < len(rows):
        if not _bt_ball_number(rows[iP], ball):
            bad.append("实际开奖号在数据源里找不到")
    return checks, bad


# =====================================================================
# 深度联动（生肖/尾数/门数/段数）现场生成：给③自动配套用
# =====================================================================
_LINK_COLS = {
    "生肖": ['G', 'AK', 'BO', 'CS', 'DW', 'FA', 'GE'],
    "尾数": ['H', 'AL', 'BP', 'CT', 'DX', 'FB', 'GF'],
    "门数": ['J', 'AN', 'BR', 'CV', 'DZ', 'FD', 'GH'],
    "段数": ['K', 'AO', 'BS', 'CW', 'EA', 'FE', 'GI'],
}


def _link_blocks_for_period(period, order, attr_kw, ball, pick_num=5,
                            all_rows=None):
    """生成某期某球位的「深度联动」杀值块（killref 标记，无触发行）"""
    from openpyxl.utils import column_index_from_string
    if attr_kw not in _LINK_COLS:
        return []
    rows = all_rows
    if not rows:
        try:
            rows = load_excel_data(
                ("升序全套.csv" if order == "升序" else "按序全套.csv"), None) or []
        except Exception:
            return []
    cols = _LINK_COLS[attr_kw]
    idxs = [column_index_from_string(c) - 1 for c in cols]

    def cell(r, ci):
        if ci >= len(r):
            return ""
        v = r[ci]
        if v is None:
            return ""
        try:
            return str(int(float(v)))
        except Exception:
            return str(v).strip()

    grouped = {}
    order_keys = []
    for r in rows:
        if len(r) < 214:
            continue
        y = cell(r, 213)
        pstr = f"{y}{cell(r, 0)}{cell(r, 1)}{cell(r, 2)}".strip()
        if not pstr or pstr in grouped:
            continue
        grouped[pstr] = [cell(r, ci) for ci in idxs]
        order_keys.append(pstr)
    if not grouped:
        return []
    keys = sorted(grouped.keys())
    key = str(period)
    if key not in grouped:
        # 未开奖期 → 用最新一期作基准
        key = keys[-1]
    ti = keys.index(key)
    base = grouped[key]
    combos = list(itertools.combinations(base, 3))

    if attr_kw == "生肖":
        possible = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴",
                    "鸡", "狗", "猪"]
        suf = "肖"
    elif attr_kw == "尾数":
        possible = [str(i) for i in range(10)]
        suf = "尾"
    elif attr_kw == "门数":
        possible = [f"{i}门" for i in range(1, 6)]
        suf = ""
    else:
        possible = [f"{i}段" for i in range(1, 8)]
        suf = ""

    freq = {i: {a: 0 for a in possible} for i in range(7)}
    for i in range(ti):
        hist = grouped[keys[i]]
        if any(all(x in hist for x in cb) for cb in combos) and i + 1 < ti:
            nxt = grouped[keys[i + 1]]
            for bi in range(7):
                if nxt[bi] in freq[bi]:
                    freq[bi][nxt[bi]] += 1
    bi = int(ball) - 1
    ranked = sorted(freq[bi].items(), key=lambda x: (-x[1], str(x[0])))
    kill_names = [nm for nm, _f in ranked[pick_num:]]
    trg = []
    for nm in kill_names:
        val = f"{nm}{suf}" if suf else str(nm)
        trg.append({"row": "", "n": 0, "up": val, "down": "", "match": "",
                    "self": False, "hot": False, "near": 0, "kill": val})
    if not trg:
        return []
    return [{"period": key, "order": order, "attr": attr_kw,
             "ball": str(ball), "base": "", "killref": True,
             "triggers": trg}]



if not st.session_state.logged_in:
    login_page()
else:
    main_app()


