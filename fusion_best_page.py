# -*- coding: utf-8 -*-
"""🏆 最强组合逐期回测：列出100期穷举最强组合，支持按球位逐期回测。"""
import streamlit as st
import pandas as pd
import fusion_backtest_engine as fbe
import fusion_consensus_page as fcp


LABEL = {
    "pair": "配对并集", "single": "单球推演", "full": "全源综合",
    "multi": "多源合并", "freq": "频率top8", "md": "升序多维(>5)",
    "cross": "属性交叉", "f2": "属性融合Ⅱ20号",
}

# 100期在样本内穷举得到的最强组合
OVERALL = {b: (["full", "cross"], True) for b in range(1, 7)}
BEST_MIN = {b: (["pair", "single", "multi", "freq", "md", "cross", "f2"], False)
            for b in range(1, 7)}
PER_BALL = {
    1: (["freq"], False),
    2: (["single", "full", "freq", "cross"], False),
    3: (["pair", "freq", "md", "cross", "f2"], False),
    4: (["pair", "single", "multi", "freq", "md", "cross", "f2"], False),
    5: (["cross", "f2"], False),
    6: (["cross"], True),
}
MODES = {
    "总最强（平均5码）": OVERALL,
    "保底最强（最低球位最高）": BEST_MIN,
    "逐球位最强（每球单独组合）": PER_BALL,
}
RATES = {
    "总最强（平均5码）": [50, 30, 24, 16, 23, 43],
    "保底最强（最低球位最高）": [39, 25, 23, 20, 22, 36],
    "逐球位最强（每球单独组合）": [54, 30, 28, 20, 26, 43],
}


def _source_names(keys):
    return " + ".join(LABEL.get(k, k) for k in keys) + (" + 三方核心" if keys and False else "")


def _pick(r, f2, b, keys, use_core, topn=5):
    lo, hi = fcp.R[b]
    s = r.get("sources") or {}
    n10 = set((r.get("n10") or {}).get(b) or [])
    cand = set(range(lo, hi + 1)) - n10
    if use_core:
        cand &= set((s.get("attr") or {}).get(b) or []) & set((s.get("freq") or {}).get(b) or []) & set((s.get("kill") or {}).get(b) or [])
    def has(x, k):
        if k == "f2":
            return x in set((f2 or {}).get(b) or [])
        return x in set((s.get(k) or {}).get(b) or [])
    ordered = sorted(cand, key=lambda x: (-sum(1 for k in keys if has(x, k)), -x))
    return ordered[:topn]


def render(data_loader=None):
    st.title("🏆 最强组合逐期回测")
    st.caption("以下组合来自100期在样本内穷举；2000期仍在核算，样本外结果需另行确认。"
               "每球固定5码，10不中硬剔除；频率为共识频率top8，不是频率39码。")
    st.markdown("## 100期样本内最强组合")
    rows = []
    for mode, combos in MODES.items():
        rows.append({
            "模式": mode,
            "球位组合": "；".join(f"升{b}:" + ",".join(combos[b][0]) + ("+核心" if combos[b][1] else "")
                                  for b in range(1, 7)),
            "各球位5码命中率": "、".join(f"{x}%" for x in RATES[mode]),
            "平均": f"{sum(RATES[mode])/6:.1f}%",
        })
    st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)

    st.markdown("## 逐期回测")
    try:
        periods = fbe.available_periods(data_loader, "升序")
    except Exception as e:
        st.error(f"读取期号失败：{e}")
        return
    if not periods:
        st.error("没有数据")
        return
    nextp = str(int(periods[-1]) + 1)
    opts = [nextp] + list(reversed(periods[-500:]))
    target = st.selectbox("选择回测/预测期", opts, key="best_target")
    mode = st.radio("组合", list(MODES.keys()), index=2,
                    horizontal=True, key="best_mode_v2")
    is_next = str(target) == nextp
    if not st.button("计算该期最强组合", type="primary", key="best_go"):
        return

    # 依赖由 app_dl 路由写入
    keys = ["_csm_uni", "_csm_md", "_csm_ten", "_csm_kill", "_csm_fc", "_csm_fx", "_csm_mmfb", "_csm_bt_attrs", "_csm_wx"]
    if any(st.session_state.get(k) is None for k in keys):
        st.error("缺少全系统计算接口，请从主菜单进入本页")
        return
    sig = str(st.session_state.get("_data_sig") or "")
    cache = st.session_state.get("best_cache")
    if not isinstance(cache, dict):
        cache = {}
    ckey = (str(target), bool(is_next), mode, sig)
    if ckey not in cache:
        try:
            with st.spinner("正在计算该期全系统来源…"):
                r = fcp._compute(data_loader, str(target), bool(is_next),
                                 st.session_state.get("_csm_uni"), st.session_state.get("_csm_md"),
                                 st.session_state.get("_csm_ten"), st.session_state.get("_csm_kill"),
                                 st.session_state.get("_csm_fc"), st.session_state.get("_csm_fx"),
                                 st.session_state.get("_csm_mmfb"), st.session_state.get("_csm_bt_attrs"),
                                 st.session_state.get("_csm_wx"))
                combos = MODES[mode]
                need_f2 = any("f2" in combos[b][0] for b in range(1, 7))
                f2 = None
                if need_f2:
                    f2 = fbe.fusion2_sets_for_period(data_loader, str(target), 20).get("sets")
                rows = []
                total = 0
                for b in range(1, 7):
                    keys_b, use_core = combos[b]
                    sel = _pick(r, f2, b, keys_b, use_core)
                    act = r.get("actual", {}).get(b)
                    hit = (act is not None and int(act) in sel)
                    total += int(hit)
                    rows.append({
                        "球位": f"升{b}", "组合": _source_names(keys_b) + (" + 三方核心" if use_core else ""),
                        "5码": "、".join(f"{x:02d}" for x in sel), "实际": ("未开奖" if act is None else f"{int(act):02d}"),
                        "结果": ("✅ 命中" if hit else ("❌ 未中" if act is not None else "未开奖")),
                    })
                cache[ckey] = {"rows": rows, "total": total, "target": str(target), "is_next": is_next}
                st.session_state["best_cache"] = cache
        except Exception as e:
            st.error(f"计算失败：{type(e).__name__}: {e}")
            return
    res = cache[ckey]
    st.success(f"{res['target']} 期：{mode}，{res['total']}/6 球命中")
    st.dataframe(pd.DataFrame(res["rows"]), hide_index=True, use_container_width=True)
    st.caption("组合来源由100期在样本内穷举产生；每个组合均未加入10不中以外的额外剔除。")
