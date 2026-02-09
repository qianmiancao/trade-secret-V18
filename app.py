import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import io
import qrcode
import random
from PIL import Image

# --- 1. 系统初始化 ---
def init_system():
    if 'users_db' not in st.session_state:
        st.session_state.users_db = pd.DataFrame([
            {"用户名": "admin", "密码": "123", "姓名": "管理员", "角色": "管理员"},
            {"用户名": "approver", "密码": "123", "姓名": "审批主管", "角色": "审批人"},
            {"用户名": "user1", "密码": "123", "姓名": "张员工", "角色": "普通员工"}
        ])
    if 'secret_db' not in st.session_state:
        st.session_state.secret_db = pd.DataFrame(columns=[
            "秘点编号", "载体编号", "信息名称", "载体名称", "申请人", "审批人", 
            "得分", "密级", "保密措施", "保密起期", "保密止期", "存证状态", "审批状态"
        ])
    if 'loan_db' not in st.session_state:
        st.session_state.loan_db = pd.DataFrame(columns=[
            "单号", "秘点编号", "信息名称", "借阅人", "状态", "申请时间", "预计归还", "实际归还"
        ])
    if 'flow_logs' not in st.session_state:
        st.session_state.flow_logs = pd.DataFrame(columns=["秘点编号", "时间", "操作员", "环节", "详情"])

init_system()

# --- 2. 辅助工具函数 ---
def add_log(sid, action, detail):
    new_log = {"秘点编号": sid, "时间": datetime.now().strftime("%Y-%m-%d %H:%M"), 
               "操作员": st.session_state.user_info['姓名'], "环节": action, "详情": detail}
    st.session_state.flow_logs = pd.concat([st.session_state.flow_logs, pd.DataFrame([new_log])], ignore_index=True)

def gen_id(prefix):
    return f"{prefix}-{datetime.now().strftime('%Y%m%d%H%M')}-{random.randint(100, 999)}"

def to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='数据记录')
    return output.getvalue()

def filter_dataframe(df, query, cols):
    """通用搜索过滤函数"""
    if not query:
        return df
    # 在指定的多列中搜索
    mask = df[cols].apply(lambda row: row.astype(str).str.contains(query, case=False).any(), axis=1)
    return df[mask]

# --- 3. 登录界面 ---
if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.title("🛡️ 商密全生命周期管理系统")
    with st.container():
        u = st.text_input("用户名")
        p = st.text_input("密码", type="password")
        if st.button("进入系统"):
            match = st.session_state.users_db[(st.session_state.users_db["用户名"] == u) & (st.session_state.users_db["密码"] == p)]
            if not match.empty:
                st.session_state.logged_in = True
                st.session_state.user_info = match.iloc[0].to_dict()
                st.rerun()
            else: st.error("账号或密码错误")
    st.stop()

# --- 4. 侧边栏导航 ---
user = st.session_state.user_info
st.sidebar.title(f"👤 {user['姓名']}")
menu = st.sidebar.radio("管理菜单", [
    "1. 资产盘点与定密申请", 
    "2. 流程审批中心", 
    "3. 数字化台账(存证)", 
    "4. 借阅申请与审批", 
    "5. 标识生成与溯源", 
    "6. 历史审计检索"
])

if st.sidebar.button("安全登出"):
    st.session_state.logged_in = False
    st.rerun()

# --- 5. 模块开发 ---

# A. 资产盘点与申请
if menu == "1. 资产盘点与定密申请":
    st.header("🔍 资产盘点与定密申请")
    
    with st.expander("🛠️ 在线编号生成器", expanded=True):
        col1, col2 = st.columns(2)
        if col1.button("生成秘点编号(TS)"): st.session_state.ts_id = gen_id("TS")
        if col2.button("生成载体编号(ZT)"): st.session_state.zt_id = gen_id("ZT")
        ts_code = st.text_input("当前秘点编号", value=st.session_state.get('ts_id', ""))
        zt_code = st.text_input("当前载体编号", value=st.session_state.get('zt_id', ""))

    st.subheader("量化评估维度")
    sc1, sc2, sc3, sc4 = st.columns(4)
    c_v, i_v = sc1.slider("优势(C)", 1, 5, 3), sc2.slider("投入(I)", 1, 5, 3)
    l_v, d_v = sc3.slider("后果(L)", 1, 5, 3), sc4.slider("难度(D)", 1, 5, 3)
    
    score = (c_v*0.3 + i_v*0.2 + l_v*0.3 + d_v*0.2) * 20
    if score >= 85: r_lv, r_ms, r_yr, r_col = "核心商密(一级)", "物理隔离+强加密", 10, "red"
    elif score >= 65: r_lv, r_ms, r_yr, r_col = "重要商密(二级)", "水印+审计", 5, "orange"
    else: r_lv, r_ms, r_yr, r_col = "一般商密(三级)", "保密协议", 3, "blue"
    
    st.markdown(f"<div style='border:2px solid {r_col};padding:10px;border-radius:5px'><b>建议等级：</b>{r_lv} | <b>分值：</b>{score:.1f}</div>", unsafe_allow_html=True)

    with st.form("secret_apply"):
        f_name = st.text_input("信息/秘点名称")
        f_cname = st.text_input("载体名称")
        f_lv = st.selectbox("确定密级", ["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"], index=0)
        f_ms = st.text_area("确定保密措施", value=r_ms)
        f_yr = st.number_input("保密期限(年)", value=r_yr)
        if st.form_submit_button("提交定密申请"):
            if f_name and ts_code and zt_code:
                new_s = {"秘点编号": ts_code, "载体编号": zt_code, "信息名称": f_name, "载体名称": f_cname, "申请人": user['姓名'], "审批人": "待审", "得分": score, "密级": f_lv, "保密措施": f_ms, "保密起期": datetime.now().strftime("%Y-%m-%d"), "保密止期": (datetime.now() + timedelta(days=f_yr*365)).strftime("%Y-%m-%d"), "存证状态": "未存证", "审批状态": "待审批"}
                st.session_state.secret_db = pd.concat([st.session_state.secret_db, pd.DataFrame([new_s])], ignore_index=True)
                add_log(ts_code, "定密申请", f"申请人:{user['姓名']}")
                st.success("申请已提交")
            else: st.error("请补全信息和编号")

# B. 审批中心 (带检索)
elif menu == "2. 流程审批中心":
    st.header("⚖️ 定密业务审批中心")
    q = st.text_input("🔍 搜索待审事项 (输入编号或名称)")
    
    pending = st.session_state.secret_db[st.session_state.secret_db["审批状态"] == "待审批"]
    pending_filtered = filter_dataframe(pending, q, ["秘点编号", "信息名称", "申请人"])
    
    if pending_filtered.empty: st.info("无符合条件的待处理申请")
    else:
        for idx, row in pending_filtered.iterrows():
            with st.expander(f"审批请求: {row['信息名称']} ({row['秘点编号']})"):
                u_lv = st.selectbox("审定密级", ["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"], key=f"lv_{idx}")
                u_ms = st.text_area("审定措施", value=row['保密措施'], key=f"ms_{idx}")
                if st.button("批准核准", key=f"ok_{idx}"):
                    st.session_state.secret_db.at[idx, "审批状态"] = "已通过"
                    st.session_state.secret_db.at[idx, "审批人"] = user['姓名']
                    st.session_state.secret_db.at[idx, "密级"] = u_lv
                    st.session_state.secret_db.at[idx, "保密措施"] = u_ms
                    add_log(row['秘点编号'], "定密核准", f"审批人:{user['姓名']}")
                    st.rerun()
        st.download_button("📥 导出当前审批列表", to_excel(pending_filtered), "pending_list.xlsx")

# C. 数字化台账 (带检索)
elif menu == "3. 数字化台账(存证)":
    st.header("📊 数字化定密台账")
    q = st.text_input("🔍 搜索台账 (输入名称、编号、等级或申请人)")
    
    df = st.session_state.secret_db[st.session_state.secret_db["审批状态"]=="已通过"]
    df_filtered = filter_dataframe(df, q, ["秘点编号", "信息名称", "密级", "申请人"])
    
    if not df_filtered.empty:
        col1, col2 = st.columns([3, 1])
        sel = col1.selectbox("快速存证操作", df_filtered["秘点编号"])
        if col2.button("执行司法存证"):
            st.session_state.secret_db.loc[st.session_state.secret_db["秘点编号"]==sel, "存证状态"] = "已存证"
            add_log(sel, "司法存证", "完成法律效力固化")
            st.rerun()
    
    st.dataframe(df_filtered, use_container_width=True)
    st.download_button("📥 导出筛选后的台账", to_excel(df_filtered), "secret_ledger.xlsx")

# D. 借阅申请与审批 (带检索)
elif menu == "4. 借阅申请与审批":
    st.header("📂 借阅全流程管理")
    t1, t2 = st.tabs(["提交借阅申请", "借阅记录与归还管理"])
    
    with t1:
        approved = st.session_state.secret_db[st.session_state.secret_db["审批状态"]=="已通过"]
        with st.form("loan_apply"):
            l_name = st.selectbox("选择借阅对象", approved["信息名称"] if not approved.empty else ["无"])
            l_u = st.text_input("借阅事由")
            l_d = st.number_input("预计借阅天数", 1, 30, 7)
            if st.form_submit_button("发送借阅请求"):
                sid = approved[approved["信息名称"]==l_name]["秘点编号"].values[0]
                new_l = {"单号": f"LN-{random.randint(1000, 9999)}", "秘点编号": sid, "信息名称": l_name, "借阅人": user['姓名'], "状态": "待审批", "申请时间": datetime.now().strftime("%Y-%m-%d"), "预计归还": (datetime.now() + timedelta(days=l_d)).strftime("%Y-%m-%d"), "实际归还": "-"}
                st.session_state.loan_db = pd.concat([st.session_state.loan_db, pd.DataFrame([new_l])], ignore_index=True)
                st.success("借阅申请已发送，请等待核准")
    
    with t2:
        q_l = st.text_input("🔍 搜索借阅记录 (编号、人名、状态)")
        loan_filtered = filter_dataframe(st.session_state.loan_db, q_l, ["秘点编号", "借阅人", "状态", "信息名称"])
        
        for idx, row in loan_filtered.iterrows():
            with st.expander(f"单据: {row['信息名称']} ({row['状态']})"):
                if row["状态"] == "待审批":
                    if st.button("批准借出", key=f"l_ok_{idx}"):
                        st.session_state.loan_db.at[idx, "状态"] = "已借出"
                        add_log(row['秘点编号'], "借阅核准", f"借阅人:{row['借阅人']}")
                        st.rerun()
                elif row["状态"] == "已借出":
                    if st.button("确认归还", key=f"l_re_{idx}"):
                        st.session_state.loan_db.at[idx, "状态"] = "已归还"
                        st.session_state.loan_db.at[idx, "实际归还"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                        add_log(row['秘点编号'], "借阅归还", "载体安全回库")
                        st.rerun()
        st.dataframe(loan_filtered, use_container_width=True)
        st.download_button("📥 导出筛选后的借阅记录", to_excel(loan_filtered), "loan_records.xlsx")

# E. 标识生成与溯源 (带搜索)
elif menu == "5. 标识生成与溯源":
    st.header("🖨️ 标识生成与二维码溯源")
    approved = st.session_state.secret_db[st.session_state.secret_db["审批状态"]=="已通过"]
    
    q_p = st.text_input("🔍 快速查找秘点 (名称或编号)")
    p_filtered = filter_dataframe(approved, q_p, ["秘点编号", "信息名称"])
    
    if not p_filtered.empty:
        sel = st.selectbox("选择要查看的秘点", p_filtered["信息名称"])
        s = p_filtered[p_filtered["信息名称"]==sel].iloc[0]
        
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(f"<div style='border:2px solid red;padding:15px;border-radius:10px;background:white;'><h2 style='color:red;text-align:center;margin:0;'>商业秘密标识</h2><hr style='border:1px solid red;'><p><b>名称：</b>{s['信息名称']}</p><p><b>编号：</b>{s['秘点编号']}</p><p><b>载体：</b>{s['载体编号']}</p><p><b>到期：</b>{s['保密止期']}</p></div>", unsafe_allow_html=True)
        with c2:
            history = st.session_state.flow_logs[st.session_state.flow_logs["秘点编号"]==s['秘点编号']]
            latest = history['环节'].iloc[-1] if not history.empty else "定密入库"
            
            # 微信扫码极致优化：无符号纯文字排版
            qr_text = f"商密档案卡\n名称 {s['信息名称']}\n编号 {s['秘点编号']}\n载体 {s['载体编号']}\n密级 {s['密级']}\n当前环节 {latest}\n更新日期 {datetime.now().strftime('%Y-%m-%d')}"
            
            qr = qrcode.QRCode(version=1, error_correction=qrcode.constants.ERROR_CORRECT_H, box_size=10, border=4)
            qr.add_data(qr_text)
            qr.make(fit=True)
            img = qr.make_image(fill_color="black", back_color="white").convert('RGB')
            
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            st.image(buf.getvalue(), caption="微信扫码核对记录", width=250)
            st.download_button("📥 下载当前标识二维码", buf.getvalue(), f"QR_{s['秘点编号']}.png")

# F. 历史审计检索 (增强)
elif menu == "6. 历史审计检索":
    st.header("📜 历史流转审计")
    q_audit = st.text_input("🔍 搜索审计日志 (编号、环节、操作员)")
    
    logs = st.session_state.flow_logs
    logs_filtered = filter_dataframe(logs, q_audit, ["秘点编号", "环节", "操作员", "详情"])
    
    st.dataframe(logs_filtered, use_container_width=True)
    st.download_button("📥 导出审计日志", to_excel(logs_filtered), "audit_logs.xlsx")