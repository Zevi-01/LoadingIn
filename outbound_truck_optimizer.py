# -*- coding: utf-8 -*-
"""
出仓排车优化器 —— 最低总成本Q方案
==================================
作者: Trae AI + 业务确认
版本: v4 (2026-12-03)

核心策略:
  Step A: 按客户分组
  Step B: 每组内部枚举车型组合 + 多策略FFD分配, 取最低Q
  Step C: 全局两两合并尝试 (同客户→跨客户, 仅当合并成本<原成本)

Q1 跨客户增点公式 (最终确认):
  Step 1: 每个客户 → 该车中所有LN的 Vol之和
  Step 2: 升序排序
  Step 3: Q1 = 前 (K-1) 个之和 × 180    # K=客户数, 豁免Vol之和最大的那个
  同客户 (K=1): Q1 = 0

输入Excel表头 (Loading是LN号主键):
  Loading | Booking Sequence | Plt Qty | Case Qty | GW | Vol

输出:
  排车结果.xlsx —— 每车车型、Q、Q1、LN明细

依赖: pandas, openpyxl
"""

from collections import defaultdict
import itertools
import pandas as pd

# =====================================================================
# 车型配置
# =====================================================================
TRUCK_TYPES = [
    # name        max_plt  max_vol  max_gw     Q
    {"name": "3T",         "max_plt": 3,  "max_vol": 12, "max_gw": 1000,  "Q": 2200},
    {"name": "8T",         "max_plt": 10, "max_vol": 25, "max_gw": 5500,  "Q": 2700},
    {"name": "10T",        "max_plt": 12, "max_vol": 35, "max_gw": 6500,  "Q": 2900},
    {"name": "12T",        "max_plt": 14, "max_vol": 38, "max_gw": 10000, "Q": 3000},
    {"name": "自备柜40HQ", "max_plt": 21, "max_vol": 65, "max_gw": 20000, "Q": 3600},
    {"name": "自备柜45HQ", "max_plt": 24, "max_vol": 72, "max_gw": 24000, "Q": 3800},
]
MAX_PLT  = 24   # 单LN卡板上限
Q1_RATE  = 180  # 跨客户增点系数

# =====================================================================
# 基础工具
# =====================================================================

def feasible_trucks(plt, vol, gw):
    """返回能装下指定卡板/体积/毛重的所有车型"""
    return [t for t in TRUCK_TYPES
            if t["max_plt"] >= plt and t["max_vol"] >= vol and t["max_gw"] >= gw]


def best_truck(plt, vol, gw):
    """返回Q最低的可行车型, 若都装不下返回 None"""
    cands = feasible_trucks(plt, vol, gw)
    return min(cands, key=lambda t: t["Q"]) if cands else None


def calc_q1(lns):
    """
    跨客户拼车增点. 规则:
      每个客户取该车中所有LN的 Vol之和, 升序排序,
      取前 (K-1) 个之和 × 180 (K=客户数, 豁免Vol之和最大的那个客户).
      同客户 K=1 → Q1=0.
    返回: (q1值, {客户: Vol之和} 字典)
    """
    cust_vol_sums = defaultdict(float)
    for ln in lns:
        cust_vol_sums[ln["customer"]] += ln["vol"]

    K = len(cust_vol_sums)
    if K < 2:
        return 0.0, dict(cust_vol_sums)

    sorted_sums = sorted(cust_vol_sums.values())
    q1 = sum(sorted_sums[:K - 1]) * Q1_RATE
    return q1, dict(cust_vol_sums)


def car_cost(car):
    """单车总成本 = 车型Q + Q1"""
    q1, _ = calc_q1(car["lns"])
    return car["truck_type"]["Q"] + q1


# =====================================================================
# Step B: 单客户内部打包 —— 枚举车型组合 + 多策略FFD
# =====================================================================

def _assign_to_buckets(lns_ordered, combo, strategy):
    """
    把有序LN列表分配到固定车型组合中.
    strategy: first_fit | best_fit | worst_fit | by_big_truck_first
    返回: (是否成功, buckets列表)
    """
    buckets = [{"plt": 0, "vol": 0, "gw": 0, "lns": [], "truck": t} for t in combo]

    for ln in lns_ordered:
        cands = []  # [(bucket_idx, 剩余卡板空间)]
        for bi, bk in enumerate(buckets):
            if (bk["plt"] + ln["plt"] <= bk["truck"]["max_plt"]
                    and bk["vol"] + ln["vol"] <= bk["truck"]["max_vol"]
                    and bk["gw"] + ln["gw"] <= bk["truck"]["max_gw"]):
                remain = bk["truck"]["max_plt"] - bk["plt"] - ln["plt"]
                cands.append((bi, remain))
        if not cands:
            return False, None

        if strategy == "first_fit":
            pick = cands[0][0]
        elif strategy == "best_fit":
            pick = min(cands, key=lambda x: x[1])[0]
        elif strategy == "worst_fit":
            pick = max(cands, key=lambda x: x[1])[0]
        elif strategy == "by_big_truck_first":
            biggest = max(buckets[ci]["truck"]["max_plt"] for ci, _ in cands)
            big_only = [(ci, r) for ci, r in cands
                        if buckets[ci]["truck"]["max_plt"] == biggest]
            pick = min(big_only, key=lambda x: x[1])[0]
        else:
            pick = cands[0][0]

        bk = buckets[pick]
        bk["plt"] += ln["plt"]
        bk["vol"] += ln["vol"]
        bk["gw"] += ln["gw"]
        bk["lns"].append(ln)

    return True, buckets


def pack_one_customer(lns_list):
    """
    为某客户的所有LN找最低Q的车辆配置.
    做法: 枚举 k_min ~ k_max 辆车的所有车型组合 (按Q总和升序),
    对每个组合尝试 (LN降序/升序) × (4种分配策略),
    第一个可行且Q最低的组合即为该客户的最优解.
    """
    total_plt = sum(l["plt"] for l in lns_list)
    k_min = (total_plt + 23) // 24       # 理论最少车数 (24卡板满配)
    k_max = min(len(lns_list), 10)       # 最多一车一条LN

    lns_desc = sorted(lns_list, key=lambda x: (-x["plt"], -x["vol"]))
    lns_asc  = sorted(lns_list, key=lambda x: (x["plt"], x["vol"]))
    strategies = ["first_fit", "best_fit", "worst_fit", "by_big_truck_first"]

    best_solution = None
    best_q = float("inf")

    for k in range(k_min, k_max + 1):
        combos = sorted(
            ((sum(t["Q"] for t in combo), combo)
             for combo in itertools.product(TRUCK_TYPES, repeat=k)),
            key=lambda x: x[0],
        )

        for q_sum, combo in combos:
            if q_sum >= best_q:
                break  # 剪枝: 后面只会更贵

            for lns_ordered in (lns_desc, lns_asc):
                for strat in strategies:
                    ok, buckets = _assign_to_buckets(lns_ordered, combo, strat)
                    if ok:
                        result = [{"lns": bk["lns"], "truck_type": bk["truck"]}
                                  for bk in buckets if bk["lns"]]
                        real_q = sum(r["truck_type"]["Q"] for r in result)
                        if real_q < best_q:
                            best_q = real_q
                            best_solution = result
                        break  # 这个combo可行, 不用再试其他策略
                if best_solution:
                    break  # k从最小开始, 找到可行即停

        if best_solution:
            break

    # 兜底: 每条LN单独开一辆
    if not best_solution:
        best_solution = [
            {"lns": [ln], "truck_type": best_truck(ln["plt"], ln["vol"], ln["gw"])}
            for ln in lns_desc
        ]

    return best_solution


# =====================================================================
# Step C: 全局两两合并尝试
# =====================================================================

def try_merge(cars, log=True):
    """
    迭代式两两合并: 遍历所有车对, 若合并后总成本 < 分开成本则执行合并.
    循环直到没有任何对能再节省成本为止.
    """
    safe_guard = 0
    improved = True

    while improved and safe_guard < 300:
        improved = False
        safe_guard += 1
        n = len(cars)
        i = 0

        while i < n:
            if i >= len(cars):
                break
            j = i + 1

            while j < n:
                if j >= len(cars):
                    break
                c1, c2 = cars[i], cars[j]

                merged_lns = c1["lns"] + c2["lns"]
                merged_tt = best_truck(
                    sum(l["plt"] for l in merged_lns),
                    sum(l["vol"] for l in merged_lns),
                    sum(l["gw"] for l in merged_lns),
                )
                if merged_tt is None:
                    j += 1
                    continue

                cost_sep = car_cost(c1) + car_cost(c2)
                q1_new, _ = calc_q1(merged_lns)
                cost_new = merged_tt["Q"] + q1_new

                if cost_new < cost_sep - 0.01:
                    customers_set = {ln["customer"] for ln in merged_lns}
                    tag = "同客户" if len(customers_set) == 1 else "跨客户"
                    if log:
                        print(f"  [合并:{tag}] {c1['lns'][0]['ln_no']}+{c2['lns'][0]['ln_no']}"
                              f" → {merged_tt['name']}"
                              f"  分开={cost_sep:.0f}  合并={cost_new:.0f}"
                              f"  (节省 {cost_sep - cost_new:.0f})")
                    cars[i] = {"lns": merged_lns, "truck_type": merged_tt}
                    cars.pop(j)
                    improved = True
                    n = len(cars)
                    break
                else:
                    reasons = []
                    if merged_tt["Q"] > max(c1["truck_type"]["Q"], c2["truck_type"]["Q"]):
                        reasons.append(f"车型Q={merged_tt['Q']}上升")
                    if q1_new > 0:
                        reasons.append(f"Q1={q1_new:.0f}")
                    if log:
                        print(f"  [不拼] {c1['lns'][0]['ln_no']}+{c2['lns'][0]['ln_no']}"
                              f"  分开={cost_sep:.0f}  合并={cost_new:.0f}"
                              f"  [{'|'.join(reasons) if reasons else '装不下'}]")
                j += 1

            if improved:
                break
            i += 1

    return cars


# =====================================================================
# 主入口
# =====================================================================

def run(input_file="排车数据.xlsx", output_file="排车结果.xlsx", log=True):
    """
    完整优化流程.
    返回: (cars列表, 总Q值)
    """
    if log:
        print("=" * 80)
        print("出仓排车优化器 —— 最低总成本Q方案")
        print("=" * 80)

    # ---- 读数据 ----
    df = pd.read_excel(input_file)
    grouped = df.groupby("Loading").agg({
        "Booking Sequence": "first",
        "Plt Qty":          "sum",
        "Case Qty":         "sum",
        "GW":               "sum",
        "Vol":              "sum",
    }).reset_index()
    grouped["GW"]       = grouped["GW"].fillna(0)
    grouped["Case Qty"] = grouped["Case Qty"].fillna(0)
    grouped["Vol"]      = grouped["Vol"].fillna(0)

    if log:
        print(f"\n读取LN数: {len(grouped)}")

    # 超限LN (单条>24卡板) 无法装车, 排除
    over_limit_df = grouped[grouped["Plt Qty"] > MAX_PLT]
    over_limit = []
    for _, r in over_limit_df.iterrows():
        over_limit.append({
            "LN号": r["Loading"],
            "客户": r["Booking Sequence"],
            "Plt Qty": int(r["Plt Qty"]),
            "超过": int(r["Plt Qty"] - MAX_PLT),
        })
    if over_limit:
        if log:
            print(f"\n⚠ 以下LN卡板数>{MAX_PLT}, 已排除:")
            for o in over_limit:
                print(f"    {o['LN号']}  Plt={o['Plt Qty']}  (超出{o['超过']})")
        grouped = grouped[grouped["Plt Qty"] <= MAX_PLT].reset_index(drop=True)

    lns = [{
        "ln_no":    r["Loading"],
        "customer": r["Booking Sequence"],
        "plt":      r["Plt Qty"],
        "case":     r["Case Qty"],
        "gw":       r["GW"],
        "vol":      r["Vol"],
    } for _, r in grouped.iterrows()]

    # ---- Step A: 按客户分组 ----
    cust_groups = defaultdict(list)
    for ln in lns:
        cust_groups[ln["customer"]].append(ln)

    if log:
        print(f"\n客户数: {len(cust_groups)}")
        for c, items in cust_groups.items():
            print(f"  {c}: {len(items)}条LN, 总卡板={sum(l['plt'] for l in items)}")

    # ---- Step B: 每组内部打包 ----
    if log:
        print("\n>>> Step B: 每个客户内部打包 (同客户Q1=0)")
    all_cars = []
    for cust, items in cust_groups.items():
        cars = pack_one_customer(items)
        total_plt = sum(l["plt"] for l in items)
        total_q = sum(c["truck_type"]["Q"] for c in cars)
        if log:
            print(f"  {cust}: {len(cars)}车, 卡板={total_plt}, Q={total_q}")
        all_cars.extend(cars)

    cost_before = sum(car_cost(c) for c in all_cars)
    if log:
        print(f"\nStep B 结束: {len(all_cars)}车, 总Q={cost_before:.2f}")

    # ---- Step C: 全局两两合并 ----
    if log:
        print("\n>>> Step C: 全局两两合并尝试 (跨客户需考虑Q1)")
    all_cars = try_merge(all_cars, log=log)
    cost_after = sum(car_cost(c) for c in all_cars)

    # ---- 最终输出 ----
    if log:
        print("\n" + "=" * 80)
        print(f"最终方案: {len(all_cars)}车, 总Q={cost_after:.2f}"
              f"  (Step B={cost_before:.2f} → 节省 {cost_before - cost_after:.2f})")
        print("=" * 80)
        for idx, car in enumerate(all_cars, 1):
            tt = car["truck_type"]
            total_plt = sum(l["plt"] for l in car["lns"])
            total_vol = sum(l["vol"] for l in car["lns"])
            total_gw  = sum(l["gw"]  for l in car["lns"])
            q1, cust_vol = calc_q1(car["lns"])
            car_q = tt["Q"] + q1
            cust_names = list(cust_vol.keys())
            tag = f"⚠ 跨客户 Q1={q1:.0f} {cust_names}" if q1 > 0 else f"✓ {cust_names[0]}"
            print(f"\n第{idx:2d}车 | {tt['name']}"
                  f"  Plt {total_plt}/{tt['max_plt']}"
                  f"  Vol {total_vol:.1f}/{tt['max_vol']}"
                  f"  GW  {total_gw:.0f}/{tt['max_gw']}"
                  f"  Q={car_q:.0f}  {tag}")
            for ln in car["lns"]:
                print(f"    - {ln['ln_no']}  Plt={ln['plt']}  Vol={ln['vol']:.2f}")

    # ---- 保存Excel ----
    rows = []
    for idx, car in enumerate(all_cars, 1):
        tt = car["truck_type"]
        q1, _ = calc_q1(car["lns"])
        for ln in car["lns"]:
            rows.append({
                "车号": idx,
                "车型": tt["name"],
                "卡板上限": tt["max_plt"],
                "体积上限": tt["max_vol"],
                "毛重上限": tt["max_gw"],
                "车型Q": tt["Q"],
                "跨客户": "是" if q1 > 0 else "否",
                "Q1": round(q1, 2),
                "本车总成本": round(tt["Q"] + q1, 2),
                "LN号": ln["ln_no"],
                "客户": ln["customer"],
                "Plt Qty": ln["plt"],
                "Case Qty": ln["case"],
                "GW": round(ln["gw"], 2),
                "Vol": round(ln["vol"], 2),
            })
    pd.DataFrame(rows).to_excel(output_file, index=False)
    if log:
        print(f"\n✓ 结果已保存: {output_file}")

    return all_cars, cost_after, over_limit


if __name__ == "__main__":
    run()
