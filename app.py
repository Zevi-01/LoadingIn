# -*- coding: utf-8 -*-
"""
Streamlit Community Cloud 入口: 出仓排车优化器
访问: https://share.streamlit.io 上 connect 这个 repo 即可部署
"""

import io
import streamlit as st
import pandas as pd
from outbound_truck_optimizer import (
    run, calc_q1, TRUCK_TYPES, MAX_PLT, Q1_RATE,
)

st.set_page_config(page_title="出仓排车优化器", page_icon="🚛", layout="wide")
st.title("🚛 出仓排车优化器 · 最低总成本Q")

# ---- 左侧: 车型配置 ----
with st.sidebar:
    st.header("车型配置")
    st.caption("如实际车型Q或上限有变动, 可在此临时覆盖")
    editable = st.checkbox("启用自定义车型", value=False)

    if editable:
        rows = []
        for t in TRUCK_TYPES:
            with st.expander(f"{t['name']} (当前Q={t['Q']})"):
                q    = st.number_input("Q值",     value=t["Q"],          key=f"q_{t['name']}")
                plt  = st.number_input("max_plt", value=t["max_plt"],    key=f"p_{t['name']}")
                vol  = st.number_input("max_vol", value=t["max_vol"],    key=f"v_{t['name']}")
                gw   = st.number_input("max_gw",  value=t["max_gw"],     key=f"g_{t['name']}")
            rows.append({"name": t["name"], "max_plt": int(plt),
                         "max_vol": float(vol), "max_gw": float(gw), "Q": int(q)})
        # 热更新全局
        import outbound_truck_optimizer as _m
        _m.TRUCK_TYPES = rows

    st.divider()
    st.caption("输入 Excel 表头: Loading | Booking Sequence | Plt Qty | Case Qty | GW | Vol")

# ---- 上传 ----
st.subheader("① 上传排车数据")
uploaded = st.file_uploader(
    "选择 Excel 文件 (.xlsx)",
    type=["xlsx"],
    help="Loading 是 LN 号主键; GW 可留空 (跳过毛重约束)",
)

# 也给个示例按钮
with st.expander("或使用内置示例数据 (点此展开)"):
    st.write("用于演示, 包含 38 条 LN 号 / 7 个客户")
    if st.button("生成示例数据", type="secondary"):
        sample_data = {
            "Loading": [617719,617720,617779,617780,617781,617782,617809,617810,
                        617814,617815,617816,617819,617820,617821,617822,617823,
                        617824,617829,617830,617831,617832,617833,617834,617835,
                        617836,617837,617838,617839,617840,617841,617842,617843,
                        617844,617875,617876,617877,617882,617889],
            "Booking Sequence": ["1(YUXIAN)","1(YUXIAN)","1(DANAE)","1(GANG)","1(GANG)","1(GANG)",
                                 "1(YUXIAN)","1(DANAE)","1(鸿博达)","1(集货仓)","1(集货仓)","1(集货仓)",
                                 "1(丽迅)","1(丽迅)","1(丽迅)","1(丽迅)","1(丽迅)","1(丽迅)","1(丽迅)",
                                 "1(集货仓)","1(集货仓)","1(丽迅)","1(丽迅)","1(丽迅)","1(鸿博达)","1(鸿博达)",
                                 "1(鸿博达)","1(鸿博达)","1(鸿博达)","1(鸿博达)","1(丽迅)","1(鸿博达)",
                                 "1(集货仓)","1(YD)","1(YD)","1(YD)","1(DANAE)","1(YUXIAN)"],
            "Plt Qty": [7,18,10,1,7,6,17,21,2,2,7,5,6,8,5,8,21,5,2,1,4,1,17,16,5,8,8,4,10,7,9,4,8,11,11,16,7,3],
            "Case Qty":[65,142,95,5,87,71,201,250,23,42,52,68,41,57,40,71,217,67,12,1,31,13,224,220,84,134,56,24,105,91,82,54,64,116,94,205,56,20],
            "GW":      [664,1474,854,61,744,635,1272,1589,169,271,807,537,699,689,588,851,1967,577,145,13,459,112,1741,1498,511,801,673,365,1025,575,870,383,997,1021,1033,1516,879,317],
            "Vol":     [12.5,30.9,17.6,1.4,15.2,12.8,29.6,36.5,4.2,4.6,14.1,10.1,12.4,14.1,11.8,17.3,49.1,9.9,3.4,0.4,8.1,2.2,38.0,34.2,11.3,17.6,15.1,6.5,20.8,13.7,19.0,7.9,17.4,22.4,22.9,34.9,15.0,5.7],
        }
        st.session_state["sample_bytes"] = pd.DataFrame(sample_data).to_excel(index=False)
        st.success("示例数据已生成, 请点击上方重新上传")

source = uploaded or ("sample_bytes" in st.session_state and
                      io.BytesIO(st.session_state["sample_bytes"]) if "sample_bytes" in st.session_state else None)

if not source:
    st.info("👆 请先上传 Excel 或生成示例数据")
    st.stop()

# ---- 跑优化 ----
st.subheader("② 运行优化")
col_btn, col_info = st.columns([1, 3])
with col_btn:
    run_clicked = st.button("🚀 开始排车", type="primary", use_container_width=True)

if run_clicked:
    with st.spinner("优化中... 客户分组 → 组内打包 → 全局合并"):
        # 保存为临时文件让 run() 读取
        import tempfile, os
        tmp_in = os.path.join(tempfile.gettempdir(), "upload.xlsx")
        tmp_out = os.path.join(tempfile.gettempdir(), "result.xlsx")

        if isinstance(source, io.BytesIO):
            source.seek(0)
        else:
            source.seek(0)
        with open(tmp_in, "wb") as f:
            f.write(source.read() if hasattr(source, "read") else source.getvalue())

        try:
            cars, total_q, over_limit = run(input_file=tmp_in, output_file=tmp_out, log=False)
        except Exception as e:
            st.error(f"运行失败: {e}")
            st.stop()

    # ---- 超限警告 ----
    if over_limit:
        st.error(f"⚠ 发现 {len(over_limit)} 条 LN 卡板数 > {MAX_PLT}, 无法装车, 已从排车中排除:")
        st.dataframe(pd.DataFrame(over_limit), use_container_width=True, hide_index=True)

    # ---- 展示 ----
    st.subheader("③ 排车结果")
    kpi1, kpi2, kpi3 = st.columns(3)
    kpi1.metric("车辆数", f"{len(cars)} 辆")
    kpi2.metric("总Q值 (最低成本)", f"{total_q:,.0f}")

    # 跨客户Q1汇总
    total_q1 = sum(calc_q1(c["lns"])[0] for c in cars)
    kpi3.metric("跨客户Q1合计", f"{total_q1:,.0f}",
                help=f"Q1 系数 = {Q1_RATE}/Vol·客户(取前K-1)")

    # 表格: 每辆车一行
    car_rows = []
    for idx, car in enumerate(cars, 1):
        tt = car["truck_type"]
        plt = sum(l["plt"] for l in car["lns"])
        vol = sum(l["vol"] for l in car["lns"])
        gw  = sum(l["gw"]  for l in car["lns"])
        q1, cust_vol = calc_q1(car["lns"])
        cust_names = "、".join(cust_vol.keys())
        q = tt["Q"] + q1
        car_rows.append({
            "车号": idx, "车型": tt["name"],
            "卡板": f"{plt}/{tt['max_plt']}",
            "体积": f"{vol:.1f}/{tt['max_vol']}",
            "毛重": f"{gw:.0f}/{tt['max_gw']}",
            "客户": cust_names,
            "同/跨": "⚠ 跨客户" if q1 > 0 else "✓ 同客户",
            "车型Q": tt["Q"],
            "Q1": round(q1, 2),
            "本车总成本": round(q, 2),
        })
    df_cars = pd.DataFrame(car_rows)
    st.dataframe(df_cars, use_container_width=True, hide_index=True)

    # 可展开: 每车 LN 明细
    with st.expander("📋 查看每车 LN 号明细"):
        for idx, car in enumerate(cars, 1):
            tt = car["truck_type"]
            q1, _ = calc_q1(car["lns"])
            cust_names = sorted({l["customer"] for l in car["lns"]})
            tag = f"⚠ Q1={q1:.0f}" if q1 > 0 else "✓ 同客户"
            st.markdown(f"**第{idx}车 · {tt['name']} · {tt['Q']} + Q1={q1:.0f} = {tt['Q']+q1:.0f}** · {tag}")
            detail = pd.DataFrame(car["lns"])
            detail = detail[["ln_no", "customer", "plt", "vol", "gw"]]
            detail.columns = ["LN号", "客户", "Plt", "Vol", "GW"]
            st.dataframe(detail, use_container_width=True, hide_index=True)

    # ---- 下载 ----
    st.subheader("④ 下载结果")
    with open(tmp_out, "rb") as f:
        st.download_button(
            label="⬇ 下载 排车结果.xlsx",
            data=f.read(),
            file_name="排车结果.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

# ---- 右侧: 算法说明 ----
with st.expander("📖 Q1 跨客户增点规则"):
    st.markdown("""
**最终确认公式:**
1. 每个客户 → 该车中所有 LN 的 **Vol 之和**
2. 升序排序
3. Q1 = 前 **(K-1)** 个之和 × 180  (K=客户数, 豁免 Vol 之和最大的那个客户)
4. 同客户 K=1 → Q1=0

| 场景 | cust_vol_sums | Q1 |
|------|--------------|-----|
| 2客户 | [甲总和=6, 乙总和=9] | 6×180 = 1080 |
| 3客户 | [5, 10, 15] | (5+10)×180 = 2700 |
| 同客户 | [X] | K-1=0 → **0** |
""")
