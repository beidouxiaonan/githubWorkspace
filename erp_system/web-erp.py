import streamlit as st
import pandas as pd
import sqlite3
from datetime import datetime
import time

# --- 1. 数据库配置与结构自动升级 ---
def init_db():
    conn = sqlite3.connect('factory_mes_v3.db', check_same_thread=False)
    # 创建质检流水表
    conn.execute('''CREATE TABLE IF NOT EXISTS qa_flow 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, 生产单号 TEXT, 录入时间 TEXT, 操作时间 TEXT,
                  合格数量 INTEGER, 不合格数量 INTEGER, 状态 TEXT, 商家编码 TEXT, 生产商 TEXT, 加工点工价 REAL)''')
    # 创建包装流水表
    conn.execute('''CREATE TABLE IF NOT EXISTS pkg_flow 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, 包装工 TEXT, 类型 TEXT, 数量 INTEGER, 录入时间 TEXT, 操作时间 TEXT, 单价 REAL)''')
    # 创建工人信息表
    conn.execute('''CREATE TABLE IF NOT EXISTS workers 
                 (工号 TEXT PRIMARY KEY, 姓名 TEXT, 手机号 TEXT)''')
    
    # 自动升级检查：确保旧数据库补全“操作时间”字段
    try:
        conn.execute("SELECT 操作时间 FROM qa_flow LIMIT 1")
    except sqlite3.OperationalError:
        conn.execute("ALTER TABLE qa_flow ADD COLUMN 操作时间 TEXT")
        conn.execute("ALTER TABLE pkg_flow ADD COLUMN 操作时间 TEXT")
    conn.commit()
    return conn

conn = init_db()

# --- 2. 权限与登录配置 ---
USER_CREDS = {
    "admin": {"pw": "123", "role": "管理员", "menus": ["数据导入", "质检录入", "包装录入", "看板分析"]},
    "staff": {"pw": "456", "role": "录入员", "menus": ["质检录入", "包装录入"]},
    "boss":  {"pw": "789", "role": "看板人员", "menus": ["看板分析"]}
}

if 'auth' not in st.session_state:
    st.session_state.auth = {'ok': False, 'role': '', 'user': '', 'menus': []}

def login():
    st.sidebar.title("🔐 登录系统")
    u = st.sidebar.text_input("账号")
    p = st.sidebar.text_input("密码", type="password")
    if st.sidebar.button("登录"):
        if u in USER_CREDS and USER_CREDS[u]["pw"] == p:
            st.session_state.auth.update({'ok': True, 'role': USER_CREDS[u]["role"], 'user': u, 'menus': USER_CREDS[u]["menus"]})
            st.rerun()
        else: st.sidebar.error("密码错误")

# --- 3. 界面逻辑 ---
st.set_page_config(page_title="工厂MES管理系统", layout="wide")

if not st.session_state.auth['ok']:
    st.title("🏭 生产管理系统")
    login()
else:
    st.sidebar.success(f"当前用户: {st.session_state.auth['user']} ({st.session_state.auth['role']})")
    if st.sidebar.button("退出系统"):
        st.session_state.auth['ok'] = False
        st.rerun()
    
    choice = st.sidebar.radio("菜单导航", st.session_state.auth['menus'])

    # --- 模块 A: 数据导入 ---
    if choice == "数据导入":
        st.header("📂 基础资料导入")
        tab_imp, tab_worker = st.tabs(["导入生产/价格表", "维护工人档案"])
        with tab_imp:
            file = st.file_uploader("上传 Excel 文件", type=["xlsx"])
            if file:
                if st.button("🚀 确认同步至数据库"):
                    try:
                        df_ord = pd.read_excel(file, sheet_name=0)
                        df_pri = pd.read_excel(file, sheet_name=1)
                        # 清理列名空格
                        df_ord.columns = df_ord.columns.str.strip()
                        df_pri.columns = df_pri.columns.str.strip()
                        df_ord.to_sql('orders', conn, if_exists='replace', index=False)
                        df_pri.to_sql('prices', conn, if_exists='replace', index=False)
                        st.success("✅ 生产计划与价格表同步成功！")
                    except Exception as e: st.error(f"同步失败: {e}")
        with tab_worker:
            with st.form("add_worker"):
                c1, c2, c3 = st.columns(3)
                w_id, w_name, w_phone = c1.text_input("工号"), c2.text_input("姓名"), c3.text_input("手机号")
                if st.form_submit_button("保存工人信息"):
                    if w_id and w_name:
                        conn.execute("INSERT OR REPLACE INTO workers VALUES (?,?,?)", (w_id, w_name, w_phone))
                        conn.commit()
                        st.success("工人档案已更新")
                    else: st.error("请完整填写工号和姓名")
            st.dataframe(pd.read_sql("SELECT * FROM workers", conn), use_container_width=True)

    # --- 模块 B: 质检录入 ---
    elif choice == "质检录入":
        st.header("🔍 质检入库记录")
        try:
            ord_data = pd.read_sql("SELECT * FROM orders", conn)
            price_data = pd.read_sql("SELECT 商家编码, 加工点工价 FROM prices", conn)
            qa_history_all = pd.read_sql("SELECT * FROM qa_flow ORDER BY 操作时间 DESC", conn)
            
            # 搜索框与按钮对齐
            c_input, c_btn = st.columns([4, 1], vertical_alignment="bottom")
            with c_input:
                key = st.text_input("搜索单号/生产商/编码", placeholder="输入关键词...")
            with c_btn:
                search_btn = st.button("🔍 搜索", use_container_width=True)

            if key or search_btn:
                res = ord_data[ord_data.astype(str).apply(lambda x: key.lower() in x.str.lower().values, axis=1)]
                if not res.empty:
                    st.divider()
                    idx = st.selectbox("选择目标单据", res.index, 
                                       format_func=lambda x: f"{res.loc[x,'生产单号']} | {res.loc[x,'生产商']} [{'已完结' if res.loc[x,'状态']=='已完结' else '进行中'}]")
                    row = res.loc[idx]
                    
                    target_col = '计划生产次数'
                    planned_qty = row[target_col] if target_col in row else 0
                    this_ord_history = qa_history_all[qa_history_all['生产单号'] == row['生产单号']]
                    past_qty = this_ord_history['合格数量'].sum()
                    
                    with st.container(border=True):
                        st.subheader(f"订单详情：{row['生产单号']}")
                        
                        # 核心逻辑判断：如果已完结或合格数达标
                        if row['状态'] == '已完结' or past_qty >= planned_qty:
                            st.success(f"✅ 该单据已达标或已完结。累计合格：{past_qty} / 计划：{planned_qty}")
                            st.write("📖 **历史生产操作明细：**")
                            if not this_ord_history.empty:
                                st.dataframe(this_ord_history[['操作时间', '合格数量', '不合格数量', '状态']], use_container_width=True)
                            else:
                                st.info("该单据暂无详细流水记录。")
                        else:
                            st.markdown(f"**计划次数：** `{planned_qty}` | **累计已入库：** `{past_qty}` | **剩余缺口：** `{max(0, planned_qty-past_qty)}`")
                            col1, col2 = st.columns(2)
                            p_num = col1.number_input("本次合格数量", min_value=0, step=1)
                            f_num = col2.number_input("本次不合格数量", min_value=0, step=1)
                            
                            current_total = past_qty + p_num
                            auto_status = "已完结" if current_total >= planned_qty else "生产中"
                            
                            if st.button("📤 提交数据", type="primary", use_container_width=True):
                                op_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                p_match = price_data[price_data['商家编码'] == row['商家编码']]
                                unit_price = p_match['加工点工价'].values[0] if not p_match.empty else 0
                                
                                conn.execute("""INSERT INTO qa_flow (生产单号, 录入时间, 操作时间, 合格数量, 不合格数量, 状态, 商家编码, 生产商, 加工点工价) 
                                             VALUES (?,?,?,?,?,?,?,?,?)""",
                                             (row['生产单号'], datetime.now().strftime("%Y-%m-%d"), op_time, p_num, f_num, auto_status, 
                                              row['商家编码'], row['生产商'], unit_price))
                                conn.execute("UPDATE orders SET 状态 = ? WHERE 生产单号 = ?", (auto_status, row['生产单号']))
                                conn.commit()
                                st.success("数据提交成功！")
                                time.sleep(1)
                                st.rerun()
                else: st.warning("未找到匹配单据。")
        except Exception as e: st.error(f"发生错误: {e}")

    # --- 模块 C: 包装录入 ---
    elif choice == "包装录入":
        st.header("📦 包装录入管理")
        try:
            price_list = pd.read_sql("SELECT * FROM prices", conn)
            worker_df = pd.read_sql("SELECT * FROM workers", conn)
            if worker_df.empty:
                st.warning("请先在'数据导入'中维护工人档案。")
            else:
                with st.form("pkg_form"):
                    worker_name = st.selectbox("选择包装工", worker_df['姓名'].tolist())
                    spec = st.selectbox("规格", price_list['规格名称'].unique())
                    pkg_type = st.radio("计费类型", ["只包装工价", "剪包工价"], horizontal=True)
                    qty = st.number_input("包装数量", min_value=1, step=1)
                    if st.form_submit_button("确认录入", use_container_width=True):
                        u_price = price_list[price_list['规格名称']==spec][pkg_type].values[0]
                        op_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        conn.execute("INSERT INTO pkg_flow (包装工, 类型, 数量, 录入时间, 操作时间, 单价) VALUES (?,?,?,?,?,?)",
                                     (worker_name, pkg_type, qty, datetime.now().strftime("%Y-%m-%d"), op_time, u_price))
                        conn.commit()
                        st.success(f"包装记录已保存：{op_time}")
        except Exception as e: st.error(f"报错: {e}")

    # --- 模块 D: 看板分析 ---
    elif choice == "看板分析":
        st.header("📊 生产综合看板")
        qa_df = pd.read_sql("SELECT * FROM qa_flow ORDER BY 操作时间 DESC", conn)
        pkg_df = pd.read_sql("SELECT * FROM pkg_flow ORDER BY 操作时间 DESC", conn)
        tab1, tab2 = st.tabs(["工厂质检记录流水", "个人包装绩效明细"])
        with tab1:
            if not qa_df.empty:
                st.dataframe(qa_df, use_container_width=True)
            else: st.info("暂无记录")
        with tab2:
            if not pkg_df.empty:
                st.dataframe(pkg_df, use_container_width=True)
            else: st.info("暂无记录")