# dr-agon-app
import streamlit as st
import pandas as pd
import numpy as np
import requests
import json
from datetime import datetime, timedelta

# --- 页面设置 ---
st.set_page_config(page_title="龙头战法Pro", layout="wide")
st.title("🐉 龙头战法助手 Pro（光大证券专用版）")
st.caption("沪深300龙头 · 三道金牌选股 · 持仓自动同步 · 风控即时预警")

# --- 数据函数（腾讯接口，稳定快速）---
@st.cache_data(ttl=3600*12)
def get_index_data(days=200):
    try:
        url = f"https://ifzq.gtimg.cn/appstock/app/fqkline/get?param=sh000300,day,,,{days},qfq"
        resp = requests.get(url, timeout=10).text
        data = json.loads(resp)
        klines = data['data']['sh000300']['day']
        df = pd.DataFrame(klines, columns=['date','open','close','high','low','volume'])
        df = df[['date','open','close','high','low','volume']]
        df['date'] = pd.to_datetime(df['date'])
        df[['open','close','high','low','volume']] = df[['open','close','high','low','volume']].astype(float)
        df.sort_values('date', inplace=True)
        df.reset_index(drop=True, inplace=True)
        return df
    except:
        return pd.DataFrame()

@st.cache_data(ttl=3600*12)
def get_top50_list():
    top50 = [
        ('600519','贵州茅台'),('300750','宁德时代'),('600036','招商银行'),
        ('601318','中国平安'),('000858','五粮液'),('600900','长江电力'),
        ('000333','美的集团'),('601899','紫金矿业'),('600276','恒瑞医药'),
        ('002415','海康威视'),('600030','中信证券'),('601166','兴业银行'),
        ('000651','格力电器'),('002594','比亚迪'),('600887','伊利股份'),
        ('601398','工商银行'),('600585','海螺水泥'),('000568','泸州老窖'),
        ('601688','华泰证券'),('002304','洋河股份'),('600809','山西汾酒'),
        ('601088','中国神华'),('600028','中国石化'),('002475','立讯精密'),
        ('600309','万华化学'),('601857','中国石油'),('000002','万科A'),
        ('002142','宁波银行'),('600436','片仔癀'),('600031','三一重工'),
        ('002271','东方雨虹'),('600570','恒生电子'),('300059','东方财富'),
        ('600745','闻泰科技'),('002460','赣锋锂业'),('600690','海尔智家'),
        ('601012','隆基绿能'),('600104','上汽集团'),('000725','京东方A'),
        ('002714','牧原股份'),('300498','温氏股份'),('601668','中国建筑'),
        ('600019','宝钢股份'),('600050','中国联通'),('600547','山东黄金'),
        ('600196','复星医药'),('603288','海天味业'),('000776','广发证券'),
        ('002352','顺丰控股'),('300015','爱尔眼科')
    ]
    return pd.DataFrame(top50, columns=['代码','名称'])

@st.cache_data(ttl=3600*12)
def get_stock_daily(code, days=120):
    prefix = 'sh' if code.startswith('6') else 'sz'
    full_code = f"{prefix}{code}"
    url = f"https://ifzq.gtimg.cn/appstock/app/fqkline/get?param={full_code},day,,,{days},qfq"
    try:
        resp = requests.get(url, timeout=10).text
        data = json.loads(resp)
        klines = data['data'][full_code].get('day') or data['data'][full_code].get('qfqday')
        if not klines: return None
        df = pd.DataFrame(klines, columns=['date','open','close','high','low','volume'])
        df = df[['date','open','close','high','low','volume']]
        df['date'] = pd.to_datetime(df['date'])
        df[['open','close','high','low','volume']] = df[['open','close','high','low','volume']].astype(float)
        df.sort_values('date', inplace=True)
        df.reset_index(drop=True, inplace=True)
        return df
    except:
        return None

def check_signal(stock_df, index_latest):
    if stock_df is None or len(stock_df) < 60: return False, None
    df = stock_df.copy()
    df["ma5"] = df["close"].rolling(5).mean()
    df["ma20"] = df["close"].rolling(20).mean()
    df["vol_ma60"] = df["volume"].rolling(60).mean()
    prev = df.iloc[-2]; curr = df.iloc[-1]
    golden_cross = (prev["ma5"] <= prev["ma20"]) and (curr["ma5"] > curr["ma20"])
    vol_break = curr["volume"] > (curr["vol_ma60"] * 1.2) if not pd.isna(curr["vol_ma60"]) else False
    market_ok = index_latest["close"] > index_latest["ma20"]
    return golden_cross and vol_break, market_ok

def parse_guangda_excel(uploaded_file):
    """光大证券导出Excel解析（适配常见列名）"""
    try:
        df = pd.read_excel(uploaded_file, engine='openpyxl' if uploaded_file.name.endswith('.xlsx') else 'xlrd')
    except:
        return None
    col_map_code = ['证券代码','股票代码','代码']
    col_map_cost = ['成交均价','成本价','均价','成本']
    col_map_date = ['成交日期','日期','买入日期']
    code_col = next((c for c in col_map_code if c in df.columns), None)
    cost_col = next((c for c in col_map_cost if c in df.columns), None)
    date_col = next((c for c in col_map_date if c in df.columns), None)
    if not code_col or not cost_col: return None
    parsed = pd.DataFrame()
    parsed['code'] = df[code_col].astype(str).str.replace(r'\D','', regex=True).str.zfill(6)
    parsed['cost'] = pd.to_numeric(df[cost_col], errors='coerce')
    if date_col:
        parsed['buy_date'] = pd.to_datetime(df[date_col], errors='coerce')
    else:
        parsed['buy_date'] = datetime.today()
    parsed.dropna(subset=['code','cost'], inplace=True)
    return parsed[['code','cost','buy_date']]

def calc_risk(code, cost, buy_date):
    try:
        df = get_stock_daily(code, days=240)
        if df is None or df.empty: return None
        if isinstance(buy_date, datetime):
            df = df[df['date'] >= buy_date]
        if df.empty: return None
        curr = df.iloc[-1]['close']
        high = df['high'].max()
        stop_profit = high * 0.92
        stop_loss = cost * 0.95
        pnl = (curr/cost - 1)*100
        return {'code':code,'cost':cost,'current':curr,'pnl%':pnl,
                'period_high':high,'stop_profit':stop_profit,'stop_loss':stop_loss,
                'trigger_profit':curr < stop_profit,'trigger_loss':curr < stop_loss}
    except:
        return None

# --- 主界面 ---
with st.sidebar:
    st.header("大盘仪表")
    index_df = get_index_data()
    market_bull, market_60_above = False, False
    if not index_df.empty:
        index_df["ma20"] = index_df["close"].rolling(20).mean()
        index_df["ma60"] = index_df["close"].rolling(60).mean()
        latest = index_df.iloc[-1]
        prev = index_df.iloc[-2]
        st.metric("沪深300", f"{latest['close']:.2f}", delta=f"{latest['close']-prev['close']:.2f}")
        st.metric("MA20", f"{latest['ma20']:.2f}")
        st.metric("MA60", f"{latest['ma60']:.2f}")
        market_bull = latest['close'] > latest['ma20']
        market_60_above = latest['close'] > latest['ma60']
        if market_bull: st.success("✅ 大盘安全")
        else: st.error("❌ 大盘危险")
        if market_60_above: st.info("🟢 60线上，可持仓")
        else: st.error("🔴 跌破60日线，必须清仓！")

st.header("今日龙头信号")
if not market_bull:
    st.warning("大盘位于20日线下，不开新仓。")
else:
    with st.spinner("扫描龙头..."):
        top50 = get_top50_list()
        signal_list = []
        for _, row in top50.iterrows():
            code, name = row['代码'], row['名称']
            df = get_stock_daily(code)
            sig, _ = check_signal(df, latest)
            if sig:
                curr_close = df.iloc[-1]['close']
                vol_ratio = df.iloc[-1]['volume'] / df.iloc[-1]['vol_ma60']
                signal_list.append({'代码':code,'名称':name,'最新价':curr_close,'量比(20日)':f"{vol_ratio:.2f}"})
        if signal_list:
            st.success(f"🔥 共 {len(signal_list)} 只龙头触发信号")
            st.dataframe(pd.DataFrame(signal_list), use_container_width=True, hide_index=True)
            st.caption("尾盘14:50后确认，选择不同行业2-4只，每只20%-25%仓位。")
        else:
            st.info("今日无符合条件的个股。")

st.header("持仓风控（光大证券Excel导入）")
if 'holding' not in st.session_state:
    st.session_state.holding = []

tab1, tab2 = st.tabs(["📤 上传光大证券Excel", "✍️ 手动输入"])
with tab1:
    uploaded = st.file_uploader("选择光大证券导出的Excel文件", type=['xlsx','xls'])
    if uploaded:
        parsed = parse_guangda_excel(uploaded)
        if parsed is not None:
            st.success(f"解析成功，共{len(parsed)}条记录")
            st.dataframe(parsed)
            if st.button("导入这些持仓"):
                for _, row in parsed.iterrows():
                    found = False
                    for h in st.session_state.holding:
                        if h['code'] == row['code']:
                            h['cost'] = row['cost']
                            h['buy_date'] = row['buy_date']
                            found = True; break
                    if not found:
                        st.session_state.holding.append({
                            'code': row['code'],'cost': row['cost'],'buy_date': row['buy_date']
                        })
                st.experimental_rerun()
        else:
            st.error("未识别到代码/成本列，请确认表格包含“证券代码”“成交均价”等列。")

with tab2:
    with st.form("manual"):
        c1,c2,c3 = st.columns(3)
        code_in = c1.text_input("代码", "600519")
        cost_in = c2.number_input("成本", value=1800.0)
        date_in = c3.date_input("买入日期", datetime.today()-timedelta(days=30))
        if st.form_submit_button("添加"):
            code = code_in.strip().zfill(6)
            st.session_state.holding.append({'code':code,'cost':cost_in,'buy_date':date_in})
            st.experimental_rerun()

if st.session_state.holding:
    st.subheader("当前持仓明细")
    if not market_60_above:
        st.error("⚠️ 大盘跌破60日线，立即清仓所有股票！")
    risks = []
    for h in st.session_state.holding:
        risk = calc_risk(h['code'], h['cost'], h['buy_date'])
        if risk: risks.append(risk)
    if risks:
        df_risk = pd.DataFrame(risks)
        df_risk['止盈触发'] = df_risk['trigger_profit'].map({True:'⚠️是',False:'安全'})
        df_risk['止损触发'] = df_risk['trigger_loss'].map({True:'⚠️是',False:'安全'})
        st.dataframe(df_risk[['code','cost','current','pnl%','stop_profit','stop_loss','止盈触发','止损触发']],
                     use_container_width=True, hide_index=True)
        to_del = st.selectbox("删除持仓", [h['code'] for h in st.session_state.holding])
        if st.button("删除选中"):
            st.session_state.holding = [h for h in st.session_state.holding if h['code'] != to_del]
            st.experimental_rerun()
else:
    st.info("暂无持仓，请上传或手动添加。")
