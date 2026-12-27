# -*- coding: utf-8 -*-
"""全系统统筹：不用看板，直接按数据计算多系统候选，按票数/精度共识锁定1~2个号码。

支持的来源：属性融合1原版、升序×按序配对、单球推演、全源综合、多源合并、
频率预测、十套公式交集、杀号参考、多维分析、属性交叉、并集/并集必杀。
"""
import re
from collections import Counter

import streamlit as st

import fusion_backtest_engine as fbe
import fusion_cross as fc
import lab_page as lp

R = {1: (1, 20), 2: (3, 27), 3: (8, 35), 4: (14, 42),
     5: (20, 47), 6: (30, 49), 7: (1, 49)}
WIDE = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
        5: (15, 47), 6: (22, 49), 7: (1, 49)}
WEIGHTS = {
    "attr": 3.64, "pair": 3.52, "single": 4.74, "full": 4.60,
    "multi": 4.83, "freq": 5.19, "ten": 3.16, "kill": 3.72,
    "md": 3.06, "cross": 4.00, "unionkill": 3.60,
}
LABELS = {
    "attr": "属性融合1原版/7球全自动", "pair": "升序×按序配对并集P",
    "single": "单球推演", "full": "全源综合", "multi": "多源合并(自算)",
    "freq": "频率预测", "ten": "十套公式交集", "kill": "杀号参考",
    "md": "多维分析(杀完剩余)", "cross": "属性交叉强号",
    "union": "并集(融合∪频率∪杀号剩余)", "unionkill": "并集必杀",
    "n10": "10不中(排除)",
}

# 系统家族：以后新增高概率系统时，只需调用 register_source() 注册一个
# compute(ctx)->{球位: 号码集合} 的提供器，页面会自动纳入票数、精度权重和展示。
SOURCE_META = {
    "attr": {"label": LABELS["attr"], "weight": 3.64, "macro": True},
    "pair": {"label": LABELS["pair"], "weight": 3.52, "macro": True},
    "single": {"label": LABELS["single"], "weight": 4.74, "macro": False},
    "full": {"label": LABELS["full"], "weight": 4.60, "macro": True},
    "multi": {"label": LABELS["multi"], "weight": 4.83, "macro": True},
    "freq": {"label": LABELS["freq"], "weight": 5.19, "macro": True},
    "ten": {"label": LABELS["ten"], "weight": 3.16, "macro": False},
    "kill": {"label": LABELS["kill"], "weight": 3.72, "macro": False},
    "md": {"label": LABELS["md"], "weight": 3.06, "macro": False},
    "cross": {"label": LABELS["cross"], "weight": 4.00, "macro": False},
    "unionkill": {"label": LABELS["unionkill"], "weight": 3.60, "macro": True},
}
EXTRA_SOURCES = {}


def register_source(key, label, weight=3.0, compute=None, macro=False):
    """注册未来新系统。compute(ctx) 必须返回 {1..7: set(号码)}。

    ctx 包含 target/base/data_up/zod/target_index/base_index/actual/sources/R/WIDE；
    注册后自动加入票数、票数档位、宏观票和页面展示。
    """
    if compute is None:
        raise ValueError("compute 不能为空")
    EXTRA_SOURCES[str(key)] = {"label": str(label), "weight": float(weight),
                               "macro": bool(macro), "compute": compute}
    SOURCE_META[str(key)] = {"label": str(label), "weight": float(weight),
                             "macro": bool(macro)}


def _clip(s, lo, hi):
    return {int(x) for x in (s or []) if lo <= int(x) <= hi}


def _tier(votes, maxv):
    if votes >= maxv:
        return "A+"
    if votes >= maxv - 1:
        return "A"
    if votes >= maxv - 2:
        return "B"
    if votes >= maxv - 3:
        return "C"
    return "D"


def _compute(data_loader, target, is_next, uni, md, ten, kill, fc_loaders):
    if not uni or not md:
        raise RuntimeError("缺少单球/多维计算接口")
    sides, _ = fbe._load_sides(data_loader)
    data_up = sides["升序"]["data"]
    zod = sides["升序"]["zod"]
    ranges = sides["升序"]["ranges"]
    periods = [str(p) for p, _ in data_up]
    pr = fbe.run(data_loader, 1, 10, 15, True,
                 next_period=bool(is_next),
                 target_period=None if is_next else str(target))
    sp = pr["per_period"][str(target)]
    base = str(sp.get("base") or (periods[-1] if is_next else periods[periods.index(str(target)) - 1]))
    tu = len(data_up) if is_next else periods.index(str(target))
    bi = len(data_up) - 1 if is_next else tu - 1
    actual = {}
    for b in range(1, 8):
        if is_next:
            actual[b] = None
        elif b <= 6:
            actual[b] = (sp.get("actual") or {}).get(str(b))
        else:
            actual[b] = data_up[tu][1][6]

    # 属性融合1（含第7球支持度口径）
    attr = {}
    for b in range(1, 8):
        up = (sp.get("up") or {}).get(b) or {}
        attr[b] = _clip(up.get("full") or [], *R[b])

    # 配对P
    pair = {}
    for b in range(1, 8):
        s = set()
        if b <= 6:
            for bb in range(1, 7):
                s |= set(((sp.get("intersections") or {}).get(str(b), {})
                          or {}).get(str(bb), []))
        pair[b] = _clip(s, *R[b])

    # 单球推演 / 全源综合
    try:
        sres = uni("升序", base, list(range(1, 8)), hard_thresh="RULES",
                   basis="F1234", per_ball_n="AUTO", cold_kill="PB")
        fres = uni("升序", base, list(range(1, 8)), hard_thresh="RULES",
                   basis="F123", per_ball_n="AUTO", cold_kill="PB")
    except Exception as e:
        raise RuntimeError(f"单球/全源计算失败：{type(e).__name__}: {e}")
    single, full, n10 = {}, {}, {}
    for b in range(1, 8):
        d = (sres.get("balls") or {}).get(b) or {}
        single[b] = _clip(d.get("rem") or [], *R[b])
        n10[b] = set(d.get("N") or [])
        dd = (fres.get("balls") or {}).get(b) or {}
        full[b] = _clip(dd.get("rem") or [], *R[b])

    # 多维分析杀完剩余
    mdrem, mdrules, mdtot = {}, {}, {}
    for b in range(1, 8):
        _cnt, rules, meta = md("升序", base, str(target), b, WIDE[b])
        tot = (meta or {}).get("tot") or {}
        mdrules[b] = set(rules or [])
        mdtot[b] = {int(k): int(v) for k, v in tot.items()}
        mdrem[b] = _clip({x for x in range(WIDE[b][0], WIDE[b][1] + 1)
                          if x not in mdrules[b] and int(tot.get(x, 0)) <= 6}, *R[b])

    # 频率预测（升序分球位，W=300，top8）
    freq = {}
    win = data_up[max(0, tu - 300):tu]
    for b in range(1, 8):
        lo, hi = R[b]
        c = Counter(int(r[1][b - 1]) for r in win)
        freq[b] = set(sorted(range(lo, hi + 1),
                             key=lambda v: (-c.get(v, 0), v))[:8])

    # 十套公式交集（相交≥1）
    ten_set = {}
    if ten:
        for b in range(1, 8):
            try:
                c = ten("升序", b, data_up, bi, zod, 0.60, 500)
                ten_set[b] = _clip(set(c), *R[b])
            except Exception:
                ten_set[b] = set()
    else:
        for b in range(1, 8):
            ten_set[b] = set()

    # 杀号参考剩余（原始宽池，供多源合并判断；展示再裁剪）
    killraw, killrem = {}, {}
    if kill:
        for b in range(1, 8):
            try:
                killraw[b] = set(kill("升序", base, b, WIDE[b]))
                killrem[b] = _clip(killraw[b], *R[b])
            except Exception:
                killraw[b], killrem[b] = set(), set()
    else:
        for b in range(1, 8):
            killraw[b], killrem[b] = set(), set()

    # 属性交叉：推荐票/排除票
    cross_strong, cross_kills = {}, {}
    if fc_loaders:
        try:
            zz, za, am = fc_loaders()
            for b in range(1, 8):
                lo, hi = WIDE[b]
                _det, v, k = fc.cross_one(data_up, bi, b, list(fc.CFG), fc.CFG,
                                          1, lo, hi, zz, za, am)
                cross_strong[b] = _clip({x for x in range(lo, hi + 1)
                                         if v.get(x, 0) >= 13 and k.get(x, 0) <= 3},
                                        *R[b])
                cross_kills[b] = {x for x in range(lo, hi + 1)
                                  if k.get(x, 0) > 3}
        except Exception:
            cross_strong = {b: set() for b in range(1, 8)}
            cross_kills = {b: set() for b in range(1, 8)}
    else:
        cross_strong = {b: set() for b in range(1, 8)}
        cross_kills = {b: set() for b in range(1, 8)}

    # 并集/并集必杀
    union, unionkill = {}, {}
    for b in range(1, 8):
        union[b] = _clip(attr[b] | freq[b] | killrem[b], *R[b])
        unionkill[b] = union[b] & mdrem[b]

    # 多源合并（系统内自算简化版：单球为主，剔除10不中/多维/杀号外）
    multi = {}
    for b in range(1, 8):
        lo, hi = WIDE[b]
        excl = set(n10[b]) | set(mdrules[b]) | {x for x, c in mdtot[b].items() if c > 7}
        excl |= set(range(lo, hi + 1)) - set(killraw.get(b, set()))
        multi[b] = _clip(single[b] - excl, *R[b])

    systems = {
        "attr": attr, "pair": pair, "single": single, "full": full,
        "multi": multi, "freq": freq, "ten": ten_set, "kill": killrem,
        "md": mdrem, "cross": cross_strong, "unionkill": unionkill,
    }
    # 扩展系统：未来系统只需注册 compute(ctx)
    ctx = {"target": str(target), "base": base, "is_next": bool(is_next),
           "data_up": data_up, "zod": zod, "target_index": tu, "base_index": bi,
           "actual": actual, "sources": systems, "n10": n10,
           "R": R, "WIDE": WIDE, "attr": attr, "pair": pair,
           "single": single, "full": full, "multi": multi, "freq": freq,
           "ten": ten_set, "kill": killrem, "md": mdrem,
           "cross": cross_strong, "unionkill": unionkill}
    for _ek, _spec in EXTRA_SOURCES.items():
        try:
            _out = _spec["compute"](ctx) or {}
            systems[_ek] = {b: _clip(_out.get(b, _out.get(str(b), set())), *R[b])
                            for b in range(1, 8)}
        except Exception:
            systems[_ek] = {b: set() for b in range(1, 8)}

    tops = []
    pipes_out = {}
    for b in range(1, 8):
        lo, hi = R[b]
        cnts = {}
        pipe = Counter()
        active_keys = [k for k in systems if not (b == 7 and k == "pair")]
        maxv = len(active_keys)
        for x in range(lo, hi + 1):
            votes = 0
            macro = 0
            weighted = 0.0
            for k in active_keys:
                if x in systems[k].get(b, set()):
                    votes += 1
                    meta = SOURCE_META.get(k, {})
                    if meta.get("macro"):
                        macro += 1
                    weighted += float(meta.get("weight", WEIGHTS.get(k, 0)))
                    pipe[x] += 1
            cnts[x] = (votes, macro, weighted, x)
        ranked = []
        for x, (v, mc, w, _) in cnts.items():
            if x in n10[b]:
                continue
            ranked.append((v, mc, round(w, 2), pipe[x], x))
        # 票数为主；同票宏观/正面票优先，再按历史精度、流水线分
        ranked.sort(key=lambda z: (-z[0], -z[1], -z[2], -z[3], z[4]))
        top = ranked[:2]
        pipes_out[b] = pipe
        tops.append({
            "ball": b, "locks": [x for v, mc, w, p, x in top],
            "tiers": [(_tier(v, maxv), v) for v, mc, w, p, x in top],
            "ranked": ranked[:8],
        })
    return {
        "target": str(target), "base": base, "is_next": bool(is_next),
        "actual": actual, "sources": systems, "union": union,
        "unionkill": unionkill, "n10": n10, "cross_kills": cross_kills,
        "tops": tops, "pipes": pipes_out,
        "attr_de": {b: (sp.get("de") or {}).get(b) for b in range(1, 7)},
    }


def render(data_loader=None):
    st.title("🧠 全系统统筹（不用看板）")
    st.caption("直接读取系统内数据，逐期计算属性融合、配对、单球、全源、多源、频率、十套、杀号、"
               "多维、属性交叉、并集等候选，按票数+历史精度锁定1~2个号码；历史期自动核对并高亮。")
    with st.expander(f"🧩 系统家族（当前 {len(SOURCE_META)} 个；可继续加入）", expanded=False):
        _fam = [{"来源": SOURCE_META[k]["label"], "权重": SOURCE_META[k]["weight"],
                 "宏观": "是" if SOURCE_META[k].get("macro") else "否"}
                for k in SOURCE_META]
        st.dataframe(_fam, use_container_width=True, hide_index=True)
        st.caption("扩展接口：fusion_consensus_page.register_source(key,label,weight,compute,macro) 。"
                   "新系统注册后自动加入票数、档位、宏观票和页面展示。")
    uni = st.session_state.get("_csm_uni")
    md = st.session_state.get("_csm_md")
    ten = st.session_state.get("_csm_ten")
    kill = st.session_state.get("_csm_kill")
    fc_loaders = st.session_state.get("_csm_fc")
    if data_loader is None:
        st.error("没有数据接口")
        return
    try:
        periods = fbe.available_periods(data_loader, "升序")
    except Exception as e:
        st.error(f"读取期号失败：{e}")
        return
    if not periods:
        st.error("没有数据")
        return
    nextp = str(int(periods[-1]) + 1)
    opts = [nextp] + list(reversed(periods[-800:]))
    if st.session_state.get("fm_cons_period") not in opts:
        st.session_state["fm_cons_period"] = opts[0]
    sel = st.selectbox("选择分析/预测期数（全系统统筹）", opts,
                       index=0, key="fm_cons_period")
    is_next = str(sel) == nextp
    base_preview = periods[-1] if is_next else (
        periods[periods.index(str(sel)) - 1] if str(sel) in periods and periods.index(str(sel)) > 0 else "")
    st.caption(f"对象期 {sel}（基准 {base_preview}） → "
               + ("预测未开奖期" if is_next else "逐期回测，实际开奖号自动高亮"))
    sig = str(st.session_state.get("_data_sig") or "")
    cache = st.session_state.get("fm_cons_cache")
    if not isinstance(cache, dict):
        cache = {}
    key = (str(sel), bool(is_next), sig)
    if key not in cache:
        try:
            with st.spinner("正在计算全系统候选（约 30~90 秒）…"):
                cache[key] = _compute(data_loader, str(sel), is_next, uni, md, ten, kill, fc_loaders)
            st.session_state["fm_cons_cache"] = cache
        except Exception as e:
            st.error(f"全系统计算失败：{type(e).__name__}: {e}")
            return
    R0 = cache[key]
    st.success(f"已完成 {sel} 期全系统计算；实际号：" +
               ("未开奖" if is_next else "、".join(
                   f"升{b} " + (f"{int(R0['actual'][b]):02d}" if R0['actual'][b] is not None else "—")
                   for b in range(1, 8))))
    # 最终锁定表
    st.markdown("## 🎯 锁定结果")
    rows = []
    for t in R0["tops"]:
        b = t["ball"]
        a = t["locks"][0] if t["locks"] else None
        c = t["locks"][1] if len(t["locks"]) > 1 else None
        act = R0["actual"].get(b)
        hit = act is not None and act in t["locks"]
        ra = f"{a:02d}（{t['tiers'][0][1]}票/{t['tiers'][0][0]}）" if a is not None else "—"
        rc = f"{c:02d}（{t['tiers'][1][1]}票/{t['tiers'][1][0]}）" if c is not None else "—"
        act_txt = f"{int(act):02d}" if act is not None else "未开奖"
        if hit:
            act_txt = f"<span style='background-color:#ffe58f;color:#b00020;font-weight:800'>{int(act):02d} ✅</span>"
        rows.append({
            "球位": f"升{b}", "主锁": ra, "次锁": rc,
            "实际": act_txt, "回测结果": ("✅ 命中" if hit else ("❌ 未中" if act is not None else "未开奖")),
        })
    # 用 HTML 表格让实际号高亮生效
    h = ["<table style='width:100%;border-collapse:collapse;font-size:14px'>",
         "<tr><th>球位</th><th>主锁</th><th>次锁</th><th>实际</th><th>回测结果</th></tr>"]
    for r0 in rows:
        h.append("<tr>" + "".join(f"<td style='border:1px solid #bbb;padding:6px 8px'>{r0[k]}</td>"
                                  for k in ("球位", "主锁", "次锁", "实际", "回测结果")) + "</tr>")
    h.append("</table>")
    st.markdown("\n".join(h), unsafe_allow_html=True)
    # 来源明细
    st.markdown("## 📋 各系统候选（升序）")
    bsel = st.selectbox("查看球位", list(range(1, 8)), index=0, key="fm_cons_ball")
    act = R0["actual"].get(bsel)
    def mark(xs):
        out = []
        for x in sorted(xs or []):
            if act is not None and int(x) == int(act):
                out.append(f"<span style='background-color:#ffe58f;color:#b00020;font-weight:800'>{int(x):02d}</span>")
            else:
                out.append(f"{int(x):02d}")
        return "、".join(out) or "无"
    labels = [("attr", "属性融合1原版/7球全自动"), ("pair", "配对并集P"),
              ("single", "单球推演"), ("full", "全源综合"), ("multi", "多源合并(自算)"),
              ("freq", "频率预测top8"), ("ten", "十套公式交集"), ("kill", "杀号参考"),
              ("md", "多维分析杀完剩余"), ("cross", "属性交叉强号"),
              ("unionkill", "并集必杀"), ("union", "并集"), ("n10", "10不中(仅排除)"),
              ("pipeline", "流水线整合(交集分)")]
    for _ek, _spec in EXTRA_SOURCES.items():
        labels.append((_ek, _spec.get("label", _ek)))
    for k, lab in labels:
        if k == "union":
            s = R0["union"].get(bsel, set())
        elif k == "n10":
            s = R0["n10"].get(bsel, set())
        elif k == "pipeline":
            _pc = R0.get("pipes", {}).get(bsel, {})
            _ptxt = "、".join(f"{x:02d}({c})" for x, c in sorted(
                _pc.items(), key=lambda z: (-z[1], z[0]))[:10])
            st.markdown(f"- **{lab}**：{_ptxt or '无'}")
            continue
        else:
            s = (R0["sources"].get(k) or {}).get(bsel, set())
        st.markdown(f"- **{lab}**：{mark(s)}", unsafe_allow_html=True)
    if R0["actual"].get(bsel) is not None:
        st.caption(f"本球实际号：{int(R0['actual'][bsel]):02d}；上面所有包含它的来源均已高亮。")
    st.caption("票数=11个独立系统来源中选中该号的个数（第7球无配对，共10票）；"
               "10不中/排除票只作剔除，不作正向票；流水线与历史精度用于同票排序。")
    st.caption("『多源合并』为系统内按单球主候选+杀号/多维/10不中规则自算；"
               "『推荐/杀/抵消表』合并体现为：属性融合推荐、10不中/多维排除、并集/并集必杀。")


if __name__ == "__main__":
    render()
