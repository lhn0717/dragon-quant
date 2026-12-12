import os
import json
import datetime
import sqlite3
from io import BytesIO
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# ==========================================
# 1. 页面配置与顶部导航视觉样式
# ==========================================
st.set_page_config(
    page_title="龙策量化 · 竞价寻龙策略研究系统",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .top-navbar {
        background: linear-gradient(90deg, #0f172a 0%, #1e293b 100%);
        border: 1px solid #334155;
        border-radius: 10px;
        padding: 12px 20px;
        margin-bottom: 16px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        color: #f8fafc;
    }
    .nav-title { font-size: 18px; font-weight: 700; letter-spacing: 0.5px; }
    .nav-badge {
        background: rgba(59, 130, 246, 0.2);
        color: #60a5fa;
        border: 1px solid rgba(59, 130, 246, 0.4);
        padding: 2px 10px;
        border-radius: 999px;
        font-size: 12px;
        margin-left: 10px;
    }
    .rule-box {
        background: #1e293b;
        border-left: 4px solid #3b82f6;
        padding: 10px 14px;
        border-radius: 6px;
        color: #cbd5e1;
        font-size: 13px;
        margin-bottom: 14px;
    }
    div[data-testid="stMetricValue"] { font-size: 24px; font-weight: 700; }
</style>
""", unsafe_allow_html=True)

# ==========================================
# 2. 国内 SQLPub MySQL 云数据库连接与自动建表
# ==========================================
USE_MYSQL = False
try:
    if all(k in st.secrets for k in ["MYSQL_HOST", "MYSQL_PORT", "MYSQL_DB", "MYSQL_USER", "MYSQL_PASSWORD"]):
        import pymysql
        USE_MYSQL = True
except Exception:
    USE_MYSQL = False

LOCAL_DB = "local_quant.db"

def get_db_conn():
    """获取数据库连接（云端 SQLPub MySQL 或 本地测试 SQLite）"""
    if USE_MYSQL:
        return pymysql.connect(
            host=st.secrets["MYSQL_HOST"],
            port=int(st.secrets["MYSQL_PORT"]),
            user=st.secrets["MYSQL_USER"],
            password=st.secrets["MYSQL_PASSWORD"],
            database=st.secrets["MYSQL_DB"],
            charset="utf8mb4",
            cursorclass=pymysql.cursors.DictCursor,
            autocommit=False,
            connect_timeout=10
        )
    else:
        conn = sqlite3.connect(LOCAL_DB)
        conn.row_factory = sqlite3.Row
        return conn

def init_database():
    """首次运行自动建表，若同级目录有《模式.xlsx》且表为空则自动导入"""
    conn = get_db_conn()
    cur = conn.cursor()
    if USE_MYSQL:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS strategies (
                id VARCHAR(64) PRIMARY KEY,
                name VARCHAR(128) NOT NULL,
                rules TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS stocks (
                id INT AUTO_INCREMENT PRIMARY KEY,
                strategy_id VARCHAR(64) DEFAULT 'jjxl_1',
                date VARCHAR(32),
                note VARCHAR(255) DEFAULT '',
                name VARCHAR(64) NOT NULL,
                boards INT DEFAULT 1,
                yClose DOUBLE DEFAULT 0,
                open DOUBLE DEFAULT 0,
                low DOUBLE DEFAULT 0,
                buyable VARCHAR(16) DEFAULT '可买',
                close DOUBLE DEFAULT 0,
                limitUp VARCHAR(16) DEFAULT '未涨停',
                nextHigh DOUBLE DEFAULT 0,
                nextLow DOUBLE DEFAULT 0,
                nextClose DOUBLE DEFAULT 0,
                custom_json TEXT
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        """)
        cur.execute("SELECT COUNT(*) AS cnt FROM strategies")
        s_cnt = cur.fetchone()["cnt"]
        if s_cnt == 0:
            cur.execute(
                "INSERT INTO strategies (id, name, rules) VALUES (%s, %s, %s)",
                ("jjxl_1", "竞价寻龙（①）",
                 "沪深主板。今日换手率>8%且涨停，收盘市值30亿-500亿；昨日竞价成交金额>3000万且竞价涨幅3%-8%，集合竞价换手率>0.4%，竞昨成交比>=3，非ST非退市。")
            )
        cur.execute("SELECT COUNT(*) AS cnt FROM stocks")
        st_cnt = cur.fetchone()["cnt"]
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS strategies (
                id TEXT PRIMARY KEY,
                name TEXT,
                rules TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS stocks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                strategy_id TEXT,
                date TEXT,
                note TEXT,
                name TEXT,
                boards INTEGER,
                yClose REAL,
                open REAL,
                low REAL,
                buyable TEXT,
                close REAL,
                limitUp TEXT,
                nextHigh REAL,
                nextLow REAL,
                nextClose REAL,
                custom_json TEXT DEFAULT '{}'
            )
        """)
        cur.execute("SELECT COUNT(*) FROM strategies")
        if cur.fetchone()[0] == 0:
            cur.execute(
                "INSERT INTO strategies VALUES (?, ?, ?)",
                ("jjxl_1", "竞价寻龙（①）",
                 "沪深主板。今日换手率>8%且涨停，收盘市值30亿-500亿；昨日竞价成交金额>3000万且竞价涨幅3%-8%，集合竞价换手率>0.4%，竞昨成交比>=3，非ST非退市。")
            )
        cur.execute("SELECT COUNT(*) FROM stocks")
        st_cnt = cur.fetchone()[0]

    if st_cnt == 0 and os.path.exists("模式.xlsx"):
        import_excel_initial(cur)

    conn.commit()
    conn.close()

def import_excel_initial(cur):
    import openpyxl
    wb = openpyxl.load_workbook("模式.xlsx", data_only=True)
    if "竞价寻龙（①）" not in wb.sheetnames:
        return
    ws = wb["竞价寻龙（①）"]
    ph = "%s" if USE_MYSQL else "?"
    sql = f"""
        INSERT INTO stocks (strategy_id, date, note, name, boards, yClose, open, low, buyable, close, limitUp, nextHigh, nextLow, nextClose, custom_json)
        VALUES ({ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph})
    """
    for r in range(4, ws.max_row + 1):
        y_close = ws.cell(r, 5).value
        name = ws.cell(r, 3).value
        if y_close is None and name is None:
            continue
        raw_d = ws.cell(r, 1).value
        if isinstance(raw_d, (int, float)):
            d_str = (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(raw_d))).strftime("%Y-%m-%d")
        else:
            d_str = str(raw_d or "")
        lim = str(ws.cell(r, 15).value or "").strip()
        lim_val = lim if lim in ["涨停", "炸板"] else "未涨停"
        buy_val = "可买" if str(ws.cell(r, 11).value or "").strip() == "可买" else "不可买"
        cur.execute(sql, (
            "jjxl_1", d_str, str(ws.cell(r, 2).value or "").strip(),
            str(name or f"未命名股票#{r-3}").strip(), int(ws.cell(r, 4).value or 1),
            round(float(ws.cell(r, 5).value or 0), 3), round(float(ws.cell(r, 6).value or 0), 3),
            round(float(ws.cell(r, 9).value or 0), 3), buy_val,
            round(float(ws.cell(r, 13).value or 0), 3), lim_val,
            round(float(ws.cell(r, 16).value or 0), 3), round(float(ws.cell(r, 18).value or 0), 3),
            round(float(ws.cell(r, 20).value or 0), 3), "{}"
        ))

init_database()

# ==========================================
# 3. 增删改查数据服务层
# ==========================================
def load_strategies():
    conn = get_db_conn()
    cur = conn.cursor()
    cur.execute("SELECT id, name, rules FROM strategies")
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return rows

def add_strategy(sid, name, rules):
    conn = get_db_conn()
    cur = conn.cursor()
    ph = "%s" if USE_MYSQL else "?"
    cur.execute(f"INSERT INTO strategies (id, name, rules) VALUES ({ph}, {ph}, {ph})", (sid, name, rules))
    conn.commit()
    conn.close()

def load_stocks(strategy_id):
    conn = get_db_conn()
    cur = conn.cursor()
    ph = "%s" if USE_MYSQL else "?"
    cur.execute(f"SELECT * FROM stocks WHERE strategy_id={ph} ORDER BY id ASC", (strategy_id,))
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    for r in rows:
        cj = r.get("custom_json") or "{}"
        r["custom_dict"] = json.loads(cj) if isinstance(cj, str) else cj
    return rows

def save_edited_dataframe(strategy_id, edited_df, original_ids, custom_cols):
    conn = get_db_conn()
    cur = conn.cursor()
    ph = "%s" if USE_MYSQL else "?"
    current_ids = set()

    for _, row in edited_df.iterrows():
        name_val = str(row.get("名称") or "").strip()
        y_close = float(row.get("昨日收盘价") or 0)
        if not name_val and y_close == 0:
            continue

        custom_obj = {col: str(row.get(col) or "") for col in custom_cols}
        c_json = json.dumps(custom_obj, ensure_ascii=False)
        params = (
            str(row.get("日期") or datetime.date.today().strftime("%Y-%m-%d")),
            str(row.get("备注") or ""),
            name_val,
            int(row.get("板数") or 1),
            round(float(row.get("昨日收盘价") or 0), 3),
            round(float(row.get("开盘价") or 0), 3),
            round(float(row.get("当日最低价") or 0), 3),
            str(row.get("是否可买") or "可买"),
            round(float(row.get("收盘价") or 0), 3),
            str(row.get("当日涨停？") or "未涨停"),
            round(float(row.get("次日最高价") or 0), 3),
            round(float(row.get("次日最低价") or 0), 3),
            round(float(row.get("次日收盘价") or 0), 3),
            c_json
        )
        row_id = row.get("_id")
        if pd.notna(row_id) and int(row_id) in original_ids:
            rid = int(row_id)
            current_ids.add(rid)
            cur.execute(f"""
                UPDATE stocks SET date={ph}, note={ph}, name={ph}, boards={ph}, yClose={ph}, open={ph},
                low={ph}, buyable={ph}, close={ph}, limitUp={ph}, nextHigh={ph}, nextLow={ph}, nextClose={ph}, custom_json={ph}
                WHERE id={ph}
            """, params + (rid,))
        else:
            cur.execute(f"""
                INSERT INTO stocks (strategy_id, date, note, name, boards, yClose, open, low, buyable, close, limitUp, nextHigh, nextLow, nextClose, custom_json)
                VALUES ({ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph}, {ph})
            """, (strategy_id,) + params)

    for did in (set(original_ids) - current_ids):
        cur.execute(f"DELETE FROM stocks WHERE id={ph}", (did,))

    conn.commit()
    conn.close()

# ==========================================
# 4. Excel 全部 24 列公式计算与《分析表》统计
# ==========================================
def compute_formulas(raw_rows, custom_cols):
    data = []
    for r in raw_rows:
        yc = float(r.get("yClose") or 0)
        op = float(r.get("open") or 0)
        lw = float(r.get("low") or 0)
        cl = float(r.get("close") or 0)
        nh = float(r.get("nextHigh") or 0)
        nl = float(r.get("nextLow") or 0)
        nc = float(r.get("nextClose") or 0)

        open_pct = ((op - yc) / yc * 100) if yc > 0 else 0.0
        avg_base = round((yc + op) / 2, 3) if (yc > 0 and op > 0) else 0.0
        min_pct = ((lw - yc) / yc * 100) if yc > 0 else 0.0
        buy_price = avg_base
        close_pnl = ((cl - buy_price) / buy_price * 100) if (buy_price > 0 and cl > 0) else 0.0

        has_next = (nh > 0 and cl > 0 and buy_price > 0)
        next_day_high_pct = ((nh - cl) / cl * 100) if has_next else None
        next_day_low_pct = ((nl - cl) / cl * 100) if (nl > 0 and cl > 0) else None
        next_day_close_pct = ((nc - cl) / cl * 100) if (nc > 0 and cl > 0) else None

        next_buy_high_pnl = ((nh - buy_price) / buy_price * 100) if has_next else None
        next_buy_close_pnl = ((nc - buy_price) / buy_price * 100) if (nc > 0 and buy_price > 0) else None
        next_buy_low_pnl = ((nl - buy_price) / buy_price * 100) if (nl > 0 and buy_price > 0) else None

        item = {
            "_id": r["id"],
            "日期": r["date"],
            "备注": r["note"],
            "名称": r["name"],
            "板数": int(r["boards"] or 1),
            "昨日收盘价": yc,
            "开盘价": op,
            "开盘涨幅(%)": round(open_pct, 2),
            "平均基准价": avg_base,
            "当日最低价": lw,
            "当日最小涨跌幅(%)": round(min_pct, 2),
            "是否可买": r["buyable"],
            "买入价": buy_price,
            "收盘价": cl,
            "收盘盈亏(%)": round(close_pnl, 2),
            "当日涨停？": r["limitUp"],
            "次日最高价": nh,
            "次日当日最高盈(%)": round(next_day_high_pct, 2) if next_day_high_pct is not None else None,
            "次日最低价": nl,
            "次日最大亏幅(%)": round(next_day_low_pct, 2) if next_day_low_pct is not None else None,
            "次日收盘价": nc,
            "次日收盘涨幅(%)": round(next_day_close_pct, 2) if next_day_close_pct is not None else None,
            "次日最高盈(%)": round(next_buy_high_pnl, 2) if next_buy_high_pnl is not None else None,
            "次日收盘价盈亏(%)": round(next_buy_close_pnl, 2) if next_buy_close_pnl is not None else None,
            "次日最高亏损(%)": round(next_buy_low_pnl, 2) if next_buy_low_pnl is not None else None,
        }
        cdict = r.get("custom_dict") or {}
        for col in custom_cols:
            item[col] = cdict.get(col, "")
        data.append(item)
    return pd.DataFrame(data)

def compute_analysis_tables(df):
    if df.empty:
        return pd.DataFrame(), pd.DataFrame(), 0.0

    ranges = [(2, 3), (3, 4), (4, 5), (5, 6), (6, 7), (7, 8)]
    rows_a = []
    for lo, hi in ranges:
        sub = df[(df["开盘涨幅(%)"] >= lo) & (df["开盘涨幅(%)"] < hi)]
        cnt = len(sub)
        if cnt == 0:
            rows_a.append({"竞价区间": f"{lo}% ~ {hi}%", "样本数": 0, "可买概率(%)": 0.0, "当日涨停概率(%)": 0.0, "平均次日最高涨跌幅(%)": 0.0, "次日涨停概率(>9.8%)(%)": 0.0, "平均次日日内最高涨幅(%)": 0.0})
        else:
            buy_prob = (sub["是否可买"] == "可买").mean() * 100
            zt_prob = (sub["当日涨停？"] == "涨停").mean() * 100
            valid_next = sub.dropna(subset=["次日最高盈(%)"])
            avg_next_high = valid_next["次日最高盈(%)"].mean() if not valid_next.empty else 0.0
            next_zt_prob = (sub["次日收盘涨幅(%)"] > 9.8).sum() / cnt * 100
            avg_intraday_high = valid_next["次日当日最高盈(%)"].mean() if not valid_next.empty else 0.0
            rows_a.append({
                "竞价区间": f"{lo}% ~ {hi}%", "样本数": cnt,
                "可买概率(%)": round(buy_prob, 2), "当日涨停概率(%)": round(zt_prob, 2),
                "平均次日最高涨跌幅(%)": round(avg_next_high, 2), "次日涨停概率(>9.8%)(%)": round(next_zt_prob, 2),
                "平均次日日内最高涨幅(%)": round(avg_intraday_high, 2),
            })

    rows_b = []
    for b in range(1, 7):
        sub = df[df["板数"] == b] if b < 6 else df[df["板数"] >= 6]
        label = f"{b}板" if b < 6 else "6板及以上"
        cnt = len(sub)
        if cnt == 0:
            rows_b.append({"连板高度": label, "样本数": 0, "可买概率(%)": 0.0, "当日涨停概率(%)": 0.0, "平均次日最高涨跌幅(%)": 0.0, "次日涨停概率(>9.8%)(%)": 0.0, "平均次日日内最高涨幅(%)": 0.0})
        else:
            buy_prob = (sub["是否可买"] == "可买").mean() * 100
            zt_prob = (sub["当日涨停？"] == "涨停").mean() * 100
            valid_next = sub.dropna(subset=["次日最高盈(%)"])
            avg_next_high = valid_next["次日最高盈(%)"].mean() if not valid_next.empty else 0.0
            next_zt_prob = (sub["次日收盘涨幅(%)"] > 9.8).sum() / cnt * 100
            avg_intraday_high = valid_next["次日当日最高盈(%)"].mean() if not valid_next.empty else 0.0
            rows_b.append({
                "连板高度": label, "样本数": cnt,
                "可买概率(%)": round(buy_prob, 2), "当日涨停概率(%)": round(zt_prob, 2),
                "平均次日最高涨跌幅(%)": round(avg_next_high, 2), "次日涨停概率(>9.8%)(%)": round(next_zt_prob, 2),
                "平均次日日内最高涨幅(%)": round(avg_intraday_high, 2),
            })

    non_zt = df[(df["当日涨停？"] != "涨停") & (df["次日当日最高盈(%)"].notna())]
    non_zt_avg = round(non_zt["次日当日最高盈(%)"].mean(), 2) if not non_zt.empty else 0.0
    return pd.DataFrame(rows_a), pd.DataFrame(rows_b), non_zt_avg

# ==========================================
# 5. 左侧可扩展模块栏与主界面渲染
# ==========================================
if "custom_cols" not in st.session_state:
    st.session_state.custom_cols = []

strategies = load_strategies()
strategy_map = {s["name"]: s for s in strategies}

with st.sidebar:
    st.markdown("### 🧭 策略模块导航")
    selected_name = st.radio("选择当前复盘策略", options=list(strategy_map.keys()), label_visibility="collapsed")
    current_strategy = strategy_map[selected_name]

    st.divider()
    with st.expander("➕ 添加新策略模块", expanded=False):
        new_s_name = st.text_input("新策略名称", placeholder="例如：首板反包（②）")
        new_s_rules = st.text_area("选股条件备注", placeholder="输入该模式的选股逻辑...")
        if st.button("确认添加模块", use_container_width=True):
            if new_s_name.strip() and new_s_name.strip() not in strategy_map:
                sid = f"strat_{int(datetime.datetime.now().timestamp())}"
                add_strategy(sid, new_s_name.strip(), new_s_rules.strip())
                st.success(f"已添加策略：{new_s_name}")
                st.rerun()
            else:
                st.warning("策略名称不能为空或重复")

    with st.expander("🧩 扩展表格自定义列", expanded=False):
        new_col_name = st.text_input("新字段名称", placeholder="例如：封单金额 / 题材概念")
        if st.button("追加到复盘表", use_container_width=True):
            c = new_col_name.strip()
            if c and c not in st.session_state.custom_cols:
                st.session_state.custom_cols.append(c)
                st.success(f"已追加列：{c}")
                st.rerun()

    st.divider()
    if USE_MYSQL:
        st.success("☁️ SQLPub 国内云数据库已连接")
    else:
        st.info("💻 本地测试模式（配置Secrets即连云端）")

raw_stocks = load_stocks(current_strategy["id"])
df_full = compute_formulas(raw_stocks, st.session_state.custom_cols)
df_a, df_b, non_zt_avg = compute_analysis_tables(df_full)

st.markdown(f"""
<div class="top-navbar">
    <div>
        <span class="nav-title">📈 龙策量化 · 短线策略复盘管理系统</span>
        <span class="nav-badge">{current_strategy["name"]}</span>
    </div>
    <div style="font-size:13px; color:#94a3b8;">
        样本总数: <b style="color:#f8fafc;">{len(df_full)}</b> 只 &nbsp;|&nbsp;
        自动公式引擎: <b style="color:#34d399;">运行中</b>
    </div>
</div>
""", unsafe_allow_html=True)

if current_strategy.get("rules"):
    st.markdown(f"<div class='rule-box'><b>📌 策略条件：</b>{current_strategy['rules']}</div>", unsafe_allow_html=True)

k1, k2, k3, k4 = st.columns(4)
if not df_full.empty:
    buy_rate = (df_full["是否可买"] == "可买").mean() * 100
    zt_rate = (df_full["当日涨停？"] == "涨停").mean() * 100
    valid_n = df_full.dropna(subset=["次日最高盈(%)"])
    avg_next_max = valid_n["次日最高盈(%)"].mean() if not valid_n.empty else 0.0
    avg_next_close = valid_n["次日收盘价盈亏(%)"].mean() if not valid_n.empty else 0.0
else:
    buy_rate = zt_rate = avg_next_max = avg_next_close = 0.0

k1.metric("可买成交率", f"{buy_rate:.1f}%")
k2.metric("当日封板涨停率", f"{zt_rate:.1f}%")
k3.metric("平均次日最高盈", f"{avg_next_max:+.2f}%")
k4.metric("平均次日收盘盈亏", f"{avg_next_close:+.2f}%")

tab_table, tab_analysis, tab_add = st.tabs(["📋 股票复盘明细台账（支持直接修改单元格）", "📊 自动规律分析表与图表", "➕ 录入新股票 / Excel导入导出"])

with tab_table:
    col_f1, col_f2, col_f3 = st.columns([2, 1, 1])
    search_kw = col_f1.text_input("🔍 搜索股票名称或备注", placeholder="输入股票名（如：闽发铝业、襄阳轴承）...")
    filter_buy = col_f2.selectbox("是否可买筛选", ["全部", "可买", "不可买"])
    filter_zt = col_f3.selectbox("当日涨停状态", ["全部", "涨停", "炸板", "未涨停"])

    view_df = df_full.copy()
    if not view_df.empty:
        if search_kw:
            view_df = view_df[view_df["名称"].str.contains(search_kw, na=False) | view_df["备注"].str.contains(search_kw, na=False)]
        if filter_buy != "全部":
            view_df = view_df[view_df["是否可买"] == filter_buy]
        if filter_zt != "全部":
            view_df = view_df[view_df["当日涨停？"] == filter_zt]

    st.caption("💡 操作提示：双击任意白色输入列可直接修改某一项；表格最底部空白行可快速新增；改完点击下方【保存表格更改并同步云端】即可自动重算全部公式。")

    disabled_cols = [
        "_id", "开盘涨幅(%)", "平均基准价", "当日最小涨跌幅(%)", "买入价",
        "收盘盈亏(%)", "次日当日最高盈(%)", "次日最大亏幅(%)", "次日收盘涨幅(%)",
        "次日最高盈(%)", "次日收盘价盈亏(%)", "次日最高亏损(%)"
    ]

    edited_df = st.data_editor(
        view_df,
        use_container_width=True,
        height=520,
        num_rows="dynamic",
        disabled=disabled_cols,
        column_config={
            "_id": None,
            "板数": st.column_config.NumberColumn("板数", min_value=1, max_value=30, step=1),
            "是否可买": st.column_config.SelectboxColumn("是否可买", options=["可买", "不可买"]),
            "当日涨停？": st.column_config.SelectboxColumn("当日涨停？", options=["涨停", "炸板", "未涨停"]),
            "昨日收盘价": st.column_config.NumberColumn("昨日收盘价", format="%.2f"),
            "开盘价": st.column_config.NumberColumn("开盘价", format="%.2f"),
            "当日最低价": st.column_config.NumberColumn("当日最低价", format="%.2f"),
            "收盘价": st.column_config.NumberColumn("收盘价", format="%.2f"),
            "次日最高价": st.column_config.NumberColumn("次日最高价", format="%.2f"),
            "次日最低价": st.column_config.NumberColumn("次日最低价", format="%.2f"),
            "次日收盘价": st.column_config.NumberColumn("次日收盘价", format="%.2f"),
        },
        key="stock_editor"
    )

    if st.button("💾 保存表格更改并同步云端", type="primary"):
        orig_ids = view_df["_id"].dropna().astype(int).tolist() if not view_df.empty else []
        save_edited_dataframe(current_strategy["id"], edited_df, orig_ids, st.session_state.custom_cols)
        st.success("✅ 已成功同步到 SQLPub 云数据库，所有公式与《分析表》已更新！")
        st.rerun()

with tab_analysis:
    if df_full.empty:
        st.info("当前策略暂无数据，请先录入股票。")
    else:
        st.subheader("1️⃣ 竞价涨幅区间规律统计（2% ~ 8%）")
        st.dataframe(df_a, use_container_width=True, hide_index=True)

        fig_a = make_subplots(specs=[[{"secondary_y": True}]])
        fig_a.add_trace(go.Bar(x=df_a["竞价区间"], y=df_a["平均次日最高涨跌幅(%)"], name="平均次日最高涨跌幅(%)", marker_color="#ef4444"), secondary_y=False)
        fig_a.add_trace(go.Scatter(x=df_a["竞价区间"], y=df_a["当日涨停概率(%)"], name="当日涨停概率(%)", mode="lines+markers", line=dict(color="#3b82f6", width=3)), secondary_y=True)
        fig_a.update_layout(title="不同竞价涨幅区间的次日最高溢价与当日涨停率", template="plotly_dark", height=360)
        st.plotly_chart(fig_a, use_container_width=True)

        st.subheader("2️⃣ 连板高度接力胜率统计（1板 ~ 6板+）")
        st.dataframe(df_b, use_container_width=True, hide_index=True)

        fig_b = make_subplots(specs=[[{"secondary_y": True}]])
        fig_b.add_trace(go.Bar(x=df_b["连板高度"], y=df_b["平均次日最高涨跌幅(%)"], name="平均次日最高涨跌幅(%)", marker_color="#f59e0b"), secondary_y=False)
        fig_b.add_trace(go.Scatter(x=df_b["连板高度"], y=df_b["次日涨停概率(>9.8%)(%)"], name="次日涨停概率(%)", mode="lines+markers", line=dict(color="#10b981", width=3)), secondary_y=True)
        fig_b.update_layout(title="不同连板高度的次日最高溢价与次日涨停概率", template="plotly_dark", height=360)
        st.plotly_chart(fig_b, use_container_width=True)

        st.info(f"📌 **当日未涨停次日表现统计**：在当日未封死涨停的样本中，次日日内最高平均涨跌幅为 **{non_zt_avg:+.2f}%**。")

with tab_add:
    c_form, c_io = st.columns([3, 2])
    with c_form:
        st.subheader("➕ 录入新股票")
        with st.form("add_stock_form", clear_on_submit=True):
            r1c1, r1c2, r1c3 = st.columns(3)
            f_date = r1c1.date_input("日期", value=datetime.date.today())
            f_name = r1c2.text_input("股票名称 *", placeholder="例如：闽发铝业")
            f_boards = r1c3.number_input("板数", min_value=1, max_value=30, value=1)

            r2c1, r2c2, r2c3 = st.columns(3)
            f_yc = r2c1.number_input("昨日收盘价 *", min_value=0.0, format="%.2f")
            f_op = r2c2.number_input("开盘价 *", min_value=0.0, format="%.2f")
            f_lw = r2c3.number_input("当日最低价", min_value=0.0, format="%.2f")

            r3c1, r3c2, r3c3 = st.columns(3)
            f_cl = r3c1.number_input("收盘价", min_value=0.0, format="%.2f")
            f_buy = r3c2.selectbox("是否可买", ["可买", "不可买"])
            f_zt = r3c3.selectbox("当日涨停？", ["涨停", "炸板", "未涨停"])

            r4c1, r4c2, r4c3 = st.columns(3)
            f_nh = r4c1.number_input("次日最高价（未出填0）", min_value=0.0, format="%.2f")
            f_nl = r4c2.number_input("次日最低价（未出填0）", min_value=0.0, format="%.2f")
            f_nc = r4c3.number_input("次日收盘价（未出填0）", min_value=0.0, format="%.2f")

            f_note = st.text_input("备注形态", placeholder="例如：高位反包 / 换手")

            submitted = st.form_submit_button("✅ 提交并写入云端数据库", type="primary", use_container_width=True)
            if submitted:
                if not f_name.strip() or f_yc <= 0:
                    st.error("请至少填写【股票名称】和大于 0 的【昨日收盘价】！")
                else:
                    new_row = pd.DataFrame([{
                        "_id": None, "日期": f_date.strftime("%Y-%m-%d"), "备注": f_note.strip(),
                        "名称": f_name.strip(), "板数": int(f_boards), "昨日收盘价": f_yc,
                        "开盘价": f_op, "当日最低价": f_lw, "是否可买": f_buy, "收盘价": f_cl,
                        "当日涨停？": f_zt, "次日最高价": f_nh, "次日最低价": f_nl, "次日收盘价": f_nc
                    }])
                    save_edited_dataframe(current_strategy["id"], new_row, [], st.session_state.custom_cols)
                    st.success(f"已成功录入【{f_name}】，所有公式与分析表已同步更新！")
                    st.rerun()

    with c_io:
        st.subheader("📤 导出最新 Excel 备份")
        st.write("随时将当前 SQLPub 云端数据库中的完整台账与《分析表》打包下载为标准 `.xlsx` 文件。")
        if not df_full.empty:
            buf = BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df_full.drop(columns=["_id"]).to_excel(writer, sheet_name=current_strategy["name"], index=False)
                df_a.to_excel(writer, sheet_name="分析表_竞价区间", index=False)
                df_b.to_excel(writer, sheet_name="分析表_连板高度", index=False)
            st.download_button(
                label="⬇️ 下载最新完整策略 Excel (.xlsx)",
                data=buf.getvalue(),
                file_name=f"{current_strategy['name']}_云端复盘备份_{datetime.date.today()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )