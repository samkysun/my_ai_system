# -*- coding: utf-8 -*-
"""全系统统筹：不用看板，直接按数据计算多系统候选，按票数/精度共识锁定3个号码。

支持的来源：属性融合1原版、升序×按序配对、单球推演、全源综合、多源合并、
频率预测、十套公式交集、杀号参考、多维分析、属性交叉、并集/并集必杀。
"""
import importlib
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
    "union": "并集(融合∪频率∪杀号剩余)", "unionkill": "并集必杀(仅展示)",
    "n10": "10不中(排除)",
}

# 系统家族：以后新增高概率系统时，只需调用 register_source() 注册一个
# compute(ctx)->{球位: 号码集合} 的提供器，页面会自动纳入票数、精度权重和展示。
SOURCE_META = {
    "attr": {"label": LABELS["attr"], "weight": 3.64, "macro": True},
    # 配对P是属性融合的派生结果，不是独立宏观票；否则会在同票时挤掉交叉/
    # 单球支持的高票号（历史回测已出现 04 被 pair 宏观票挤出的案例）。
    "pair": {"label": LABELS["pair"], "weight": 3.52, "macro": False},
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
# 派生/过滤来源不单独投票：并集必杀是过滤层结果，不是独立预测票；不能给候选加票。
DERIVED_NO_VOTE = {"unionkill"}
# 76期训练/验证中，只用高精度小系统排序比全系统排序更稳：
# 频率、全源、单球、多源。其余高覆盖来源继续展示、参与校对，但不主导最终排序。
RANK_KEYS = ["freq", "full", "single", "multi"]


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


def _compute(data_loader, target, is_next, uni, md, ten, kill, fc_loaders,
             fx=None, mmfb=None, bt_attrs=None, wx=None):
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
    single, single_raw, full, n10 = {}, {}, {}, {}
    for b in range(1, 8):
        d = (sres.get("balls") or {}).get(b) or {}
        single_raw[b] = set(d.get("rem") or [])
        single[b] = _clip(single_raw[b], *R[b])
        n10[b] = set(d.get("N") or [])
        dd = (fres.get("balls") or {}).get(b) or {}
        full[b] = _clip(dd.get("rem") or [], *R[b])

    # 多维分析：必杀=死规则必杀号；参考杀单独保留；被杀次数>5 视为必杀。
    mdrem, mdrules, mdref, mdover5, mdtot = {}, {}, {}, {}, {}
    md_meta_attrs, md_meta_thr = {}, {}
    for b in range(1, 8):
        _cnt, rules, meta = md("升序", base, str(target), b, WIDE[b])
        tot = (meta or {}).get("tot") or {}
        mdrules[b] = set(rules or [])
        mdref[b] = set((meta or {}).get("ref") or [])
        mdtot[b] = {int(k): int(v) for k, v in tot.items()}
        mdover5[b] = {x for x, c in mdtot[b].items() if int(c) > 5}
        md_meta_attrs[b] = dict((meta or {}).get("attrs") or {})
        md_meta_thr[b] = dict((meta or {}).get("thr") or {})
        mdrem[b] = _clip({x for x in range(WIDE[b][0], WIDE[b][1] + 1)
                          if x not in mdrules[b] and x not in mdover5[b]}, *R[b])

    # 频率预测（升序分球位，W=300，top8）
    freq = {}
    win = data_up[max(0, tu - 300):tu]
    for b in range(1, 8):
        lo, hi = R[b]
        c = Counter(int(r[1][b - 1]) for r in win)
        freq[b] = set(sorted(range(lo, hi + 1),
                             key=lambda v: (-c.get(v, 0), v))[:8])

    # 十套公式交集（相交≥1；保留 Counter 供多源合并计分）
    ten_set, ten_counters = {}, {}
    if ten:
        for b in range(1, 8):
            try:
                c = ten("升序", b, data_up, bi, zod, 0.60, 500)
                ten_counters[b] = Counter(c)
                ten_set[b] = _clip(set(c), *R[b])
            except Exception:
                ten_counters[b], ten_set[b] = Counter(), set()
    else:
        for b in range(1, 8):
            ten_counters[b], ten_set[b] = Counter(), set()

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
    zz, za, am = {}, {}, {}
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

    # 多源合并（按原多源页口径：单球剩余 + 融合前20 + 频率39 + 频率分球
    # + 十套10套 + 杀号剩余 + 多维剩余，共16票；10不中/多维杀号/杀号外剔除）
    freq39 = set()
    if fx:
        try:
            _f39, _ = fx(data_up[:bi + 1], 1000, 39)
            freq39 = set(_f39)
        except Exception:
            freq39 = set()
    multi = {}
    for b in range(1, 8):
        wlo, whi = WIDE[b]
        pool = set(range(wlo, whi + 1))
        # 融合前20：属性融合页多属性叠加口径（生肖，d=lab_q_depth，取票数前20）
        B, _fv = set(), Counter()
        try:
            _depth = int(st.session_state.get("lab_q_depth", 1))
            _pl = fc.panel_lists(lp, data_up, zod, za, am, bi, b,
                                 list(fc.CFG), fc.CFG, "生肖", _depth)
            _zr = zod.get(base) or []
            _bn = list(data_up[bi][1])
            for _a, _vals in (_pl or {}).items():
                for _x in range(wlo, whi + 1):
                    if fc.num_attr(_x, _a, _zr, _bn, zod, am) in _vals:
                        _fv[_x] += 1
            B = set(sorted(range(wlo, whi + 1),
                           key=lambda _x: (-_fv.get(_x, 0), _x))[:20])
        except Exception:
            B = set()
        # 频率分球（W=1000，前8）
        try:
            fb = set(mmfb("升序", b, data_up, bi, 1000, 8)) if mmfb else set()
        except Exception:
            fb = set()
        D = set(killraw.get(b, set()))
        _mkill = set(mdrules[b]) | set(mdover5[b])
        F = pool - _mkill
        _excl = set(n10[b]) | _mkill | (pool - D)
        _tv = ten_counters.get(b) or Counter()
        _cand = sorted(set(single_raw.get(b, set())) - _excl)
        _sc = {}
        for x in _cand:
            _sc[x] = ((1 if x in single_raw.get(b, set()) else 0)
                      + (1 if x in B else 0)
                      + (1 if x in freq39 else 0)
                      + (1 if x in fb else 0)
                      + (1 if x in D else 0)
                      + (1 if x in F else 0)
                      + int(_tv.get(x, 0)))
        _order = sorted(_cand, key=lambda x: (-_sc.get(x, 0), -_fv.get(x, 0), x))
        multi[b] = _clip(set(_order), *R[b])

    systems = {
        "attr": attr, "pair": pair, "single": single, "full": full,
        "multi": multi, "freq": freq, "ten": ten_set, "kill": killrem,
        "md": mdrem, "cross": cross_strong, "unionkill": unionkill,
    }
    # ===== 运行前校对：属性融合查原版核心；多维查相生相克/必杀/参考/次数；
    # 单球/全源查原函数；频率与杀号交叉复核。任一失败则不允许出最终锁定。 =====
    audit = {"ok": True, "items": []}

    def _aok(name, detail):
        audit["items"].append({"项目": name, "结果": "✅", "说明": detail})

    def _abad(name, detail):
        audit["ok"] = False
        audit["items"].append({"项目": name, "结果": "❌", "说明": detail})

    # 相生相克五行关系定义
    exp_child = {"金": "水", "水": "木", "木": "火", "火": "土", "土": "金"}
    exp_ke = {"金": "木", "木": "土", "土": "水", "水": "火", "火": "金"}
    exp_cross_s = {"金": ["土", "水"], "木": ["水", "火"], "水": ["金", "木"],
                   "火": ["木", "土"], "土": ["火", "金"]}
    exp_cross_k = {"金": ["木", "火"], "木": ["土", "金"], "水": ["火", "土"],
                   "火": ["金", "水"], "土": ["水", "木"]}
    if wx:
        if wx.get("child") != exp_child or wx.get("ke") != exp_ke:
            _abad("五行生克定义", "五行相生/相克基础映射与标准不一致")
        else:
            _aok("五行生克定义", "金生水·水生木·木生火·火生土·土生金；金克木·木克土·土克水·水克火·火克金")
        if wx.get("cross_s") != exp_cross_s or wx.get("cross_k") != exp_cross_k:
            _abad("五行交叉生克", "交叉相生/相克映射不一致")
        else:
            _aok("五行交叉生克", "交叉相生=生我+我生；交叉相克=我克+克我（已核对）")
    cross_attrs = ["生肖五行相生", "生肖五行相克", "数字五行相生", "数字五行相克",
                   "尾五行相生", "尾五行相克", "生肖五行与数字五行相生",
                   "生肖五行与数字五行相克", "数字五行与生肖五行相生",
                   "数字五行与生肖五行相克"]
    if bt_attrs:
        _miss = [a for a in cross_attrs if a not in bt_attrs]
        if _miss:
            _abad("相生相克属性齐全", "缺少属性：" + "、".join(_miss))
        else:
            _aok("相生相克属性齐全", "10个相生/相克属性全部参与升序多维扫描")

    # 多维必杀/参考杀/次数>5 自洽
    try:
        for b in range(1, 8):
            expected = _clip({x for x in range(WIDE[b][0], WIDE[b][1] + 1)
                              if x not in mdrules[b] and x not in mdover5[b]}, *R[b])
            if expected != mdrem[b]:
                _abad("多维杀完剩余", f"升{b}球计算不自洽")
        _aok("多维必杀/参考杀/次数>5", "必杀=死规则；参考杀单独保留；被杀次数>5并入必杀；杀完剩余已逐球校验")
    except Exception as e:
        _abad("多维杀完剩余", f"{type(e).__name__}: {e}")

    # 多维：内部字段与原页面 _uni_multi_detail 结果一致（必杀/次数）
    try:
        for b in range(1, 8):
            d0 = (sres.get("balls") or {}).get(b) or {}
            _tot0 = {int(k): int(v) for k, v in
                     ((d0.get("md") or {}).get("tot") or {}).items()}
            if set(d0.get("MD") or []) != set(mdrules[b]) or _tot0 != mdtot[b]:
                _abad("多维原始字段", f"升{b}球与单球内部多维字段不一致")
        _aok("多维原始字段", "与 _uni_compute 内部 MD 字段一致")
    except Exception as e:
        _abad("多维原始字段", f"{type(e).__name__}: {e}")

    # 杀号剩余与单球内部 K 一致
    try:
        for b in range(1, 8):
            d0 = (sres.get("balls") or {}).get(b) or {}
            if set(d0.get("K") or []) != set(killraw.get(b, set())):
                _abad("杀号剩余", f"升{b}球与 _uni_compute 内部 K 字段不一致")
        _aok("杀号剩余", "与 _uni_compute 内部 K 字段一致")
    except Exception as e:
        _abad("杀号剩余", f"{type(e).__name__}: {e}")

    # 频率：与原始分球位频率函数复核（W=300, top8）
    if mmfb:
        try:
            _badf = []
            for b in range(1, 8):
                _ref = set(mmfb("升序", b, data_up, bi, 300, 8))
                if _ref != set(freq[b]):
                    _badf.append(b)
            if _badf:
                _abad("频率预测", "与原始分球位频率不一致，球位：" + "、".join(map(str, _badf)))
            else:
                _aok("频率预测", "逐球与原始分球位频率（W=300, top8）一致")
        except Exception as e:
            _abad("频率预测", f"{type(e).__name__}: {e}")

    # 属性融合：逐个球位、两个方向，与锁定原版核心比对
    if za and am and fc_loaders:
        try:
            _sides2, _seqs2, _U2 = fbe.prepare_sequences(data_loader)
            _dims = [(bb, aa) for bb in range(1, 8) for aa in fbe.ATTRS]
            _per_attr = "生肖"
            _bad_attr = []
            for side in ("升序", "按序"):
                _data2 = _sides2[side]["data"]
                _ranges2 = _sides2[side]["ranges"]
                _per2 = [str(p) for p, _ in _data2]
                _idx0 = (len(_per2) - 1) if is_next else (_per2.index(str(target)) - 1)
                _side_res = sp["up"] if side == "升序" else sp["de"]
                _seqs_side = {(bb, aa): _seqs2[(side, aa, bb)]
                              for bb in range(1, 8) for aa in fbe.ATTRS}
                for bb in range(1, 8):
                    try:
                        _orig = lp._fusion_ball_core(
                            bb, _per2, _data2, len(_data2), _sides2[side]["zod"],
                            za, am, _dims, _seqs_side, _per_attr, 1, _idx0,
                            fbe.ATTRS, fbe.ATTRS, lp.FUSION_K_DEFAULT, 20,
                            bb <= 6, bb == 7, True, False, 10, False, 7,
                            ranges=_ranges2)
                        _e = _side_res[bb]
                        if set(_orig.get("final_list") or []) != set(_e.get("full") or []):
                            _bad_attr.append(f"{side}升{bb}球")
                        elif any(int((_orig.get("support") or {}).get(x, 0)) !=
                                 int((_e.get("support") or {}).get(x, 0))
                                 for x in set(_orig.get("support") or {}) |
                                 set(_e.get("support") or {})):
                            _bad_attr.append(f"{side}升{bb}球(支持度)")
                    except Exception as _ae:
                        _bad_attr.append(f"{side}升{bb}球({type(_ae).__name__})")
            if _bad_attr:
                _abad("属性融合原版核心", "与原版核心不一致：" + "、".join(_bad_attr[:8]))
            else:
                _aok("属性融合原版核心", "升/按共14个球位逐一与原版核心比对一致")
        except Exception as e:
            _abad("属性融合原版核心", f"{type(e).__name__}: {e}")

    if not audit["ok"]:
        return {
            "target": str(target), "base": base, "is_next": bool(is_next),
            "audit": audit, "error": "校对未通过，已阻止全系统统筹计算",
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
        active_keys = [k for k in RANK_KEYS if k in systems]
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
        top = ranked[:3]
        _tvote = ranked[0][0] if ranked else 0
        same_top = [x for v, mc, w, p, x in ranked if v == _tvote]
        pipes_out[b] = pipe
        tops.append({
            "ball": b, "locks": [x for v, mc, w, p, x in top],
            "tiers": [(_tier(v, maxv), v) for v, mc, w, p, x in top],
            "same_top": same_top, "same_top_votes": _tvote,
            "ranked": ranked[:8],
        })
    return {
        "target": str(target), "base": base, "is_next": bool(is_next),
        "actual": actual, "sources": systems, "union": union,
        "unionkill": unionkill, "n10": n10, "cross_kills": cross_kills,
        "tops": tops, "pipes": pipes_out,
        "md_bisha": mdrules, "md_ref": mdref, "md_over5": mdover5, "md_tot": mdtot,
        "md_meta_attrs": md_meta_attrs, "md_meta_thr": md_meta_thr,
        "audit": audit,
        "attr_de": {b: (sp.get("de") or {}).get(b) for b in range(1, 7)},
    }


def render(data_loader=None):
    st.title("🧠 全系统统筹（不用看板）")
    st.caption("直接读取系统内数据，逐期计算属性融合、配对、单球、全源、多源、频率、十套、杀号、"
               "多维、属性交叉、并集等候选，按票数+历史精度锁定3个号码；历史期自动核对并高亮。")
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
    fx = st.session_state.get("_csm_fx")
    mmfb = st.session_state.get("_csm_mmfb")
    bt_attrs = st.session_state.get("_csm_bt_attrs")
    wx = st.session_state.get("_csm_wx")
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
    # 校对逻辑/数据变化时强制重新算，避免旧会话里的失败结果永久卡住页面。
    _cache_ver = "rank-precision4-20261228-1518"
    key = (_cache_ver, str(sel), bool(is_next), sig)
    # 校对自愈：首次失败先清缓存并 reload 引擎再重算一次；仍失败才展示错误。
    # 只自动修复模块/缓存类问题，不绕过真正的数据不一致。
    if key not in cache or not (cache[key].get("audit") or {}).get("ok", False):
        _ok = False
        _last_err = ""
        for _attempt in range(2):
            if _attempt == 1:
                cache.pop(key, None)
                try:
                    importlib.reload(fbe)
                except Exception:
                    pass
            try:
                with st.spinner("正在计算全系统候选（约 30~90 秒）…"
                                + ("，首次未通过，正在自动修复重试…" if _attempt else "")):
                    cache[key] = _compute(data_loader, str(sel), is_next, uni, md, ten,
                                          kill, fc_loaders, fx, mmfb, bt_attrs, wx)
                st.session_state["fm_cons_cache"] = cache
                if (cache[key].get("audit") or {}).get("ok", False):
                    _ok = True
                    break
                _last_err = (cache[key].get("error") or "校对未通过")
            except Exception as e:
                _last_err = f"{type(e).__name__}: {e}"
        if not _ok:
            st.error("全系统计算/校对失败（已自动清缓存并重载引擎重试一次）：" + _last_err)
            return
    R0 = cache[key]
    _au = R0.get("audit") or {}
    if _au.get("items"):
        st.markdown("## 🧪 运行前校对")
        st.dataframe(_au["items"], use_container_width=True, hide_index=True)
    if not _au.get("ok", False):
        st.error(R0.get("error") or "校对未通过，已阻止全系统统筹计算")
        return
    st.success(f"已完成 {sel} 期全系统统筹；校对全部通过。实际号：" +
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
        d = t["locks"][2] if len(t["locks"]) > 2 else None
        act = R0["actual"].get(b)
        hit = act is not None and act in t["locks"]
        def _rt(i, v):
            if v is None:
                return "—"
            return f"{v:02d}（{t['tiers'][i][1]}票/{t['tiers'][i][0]}）"
        ra = _rt(0, a); rc = _rt(1, c); rd = _rt(2, d)
        act_txt = f"{int(act):02d}" if act is not None else "未开奖"
        if hit:
            act_txt = f"<span style='background-color:#ffe58f;color:#b00020;font-weight:800'>{int(act):02d} ✅</span>"
        rows.append({
            "球位": f"升{b}", "主锁": ra, "次锁": rc, "第三码": rd,
            "实际": act_txt, "回测结果": ("✅ 命中" if hit else ("❌ 未中" if act is not None else "未开奖")),
        })
    # 用 HTML 表格让实际号高亮生效
    h = ["<table style='width:100%;border-collapse:collapse;font-size:14px'>",
         "<tr><th>球位</th><th>主锁</th><th>次锁</th><th>第三码</th><th>实际</th><th>回测结果</th></tr>"]
    for r0 in rows:
        h.append("<tr>" + "".join(f"<td style='border:1px solid #bbb;padding:6px 8px'>{r0[k]}</td>"
                                  for k in ("球位", "主锁", "次锁", "第三码", "实际", "回测结果")) + "</tr>")
    h.append("</table>")
    st.markdown("\n".join(h), unsafe_allow_html=True)
    # 展示同票最高组，防止“04明明很多支持却被前3截断”不透明
    _ties = []
    for t in R0["tops"]:
        if len(t.get("same_top") or []) > 2:
            _ties.append(f"升{t['ball']}：{t.get('same_top_votes')}票组 "
                         + "、".join(f"{x:02d}" for x in t["same_top"][:12])
                         + ("…" if len(t["same_top"]) > 12 else ""))
    if _ties:
        with st.expander("⚖️ 同票最高组（只取前3，其余为同票落选）", expanded=True):
            for _line in _ties:
                st.markdown("- " + _line)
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
              ("md_bisha", "多维·必杀号"), ("md_ref", "多维·参考杀"),
              ("md_over5", "多维·被杀>5次(视为必杀)"), ("md", "多维·杀完剩余"),
              ("cross", "属性交叉强号"),
              ("unionkill", "并集必杀(仅展示，不计票)"), ("union", "并集"), ("n10", "10不中(仅排除)"),
              ("pipeline", "流水线整合(交集分)")]
    for _ek, _spec in EXTRA_SOURCES.items():
        labels.append((_ek, _spec.get("label", _ek)))
    for k, lab in labels:
        if k == "union":
            s = R0["union"].get(bsel, set())
        elif k == "n10":
            s = R0["n10"].get(bsel, set())
        elif k in ("md_bisha", "md_ref", "md_over5"):
            s = R0.get(k, {}).get(bsel, set())
        elif k == "pipeline":
            _pc = R0.get("pipes", {}).get(bsel, {})
            _ptxt = "、".join(f"{x:02d}({c})" for x, c in sorted(
                _pc.items(), key=lambda z: (-z[1], z[0]))[:10])
            st.markdown(f"- **{lab}**：{_ptxt or '无'}")
            continue
        else:
            s = (R0["sources"].get(k) or {}).get(bsel, set())
        st.markdown(f"- **{lab}**：{mark(s)}", unsafe_allow_html=True)
    # 升序多维：相生相克触发核查（让“必杀什么/参考杀什么”可逐项复核）
    _mattrs = (R0.get("md_meta_attrs") or {}).get(bsel) or {}
    _mthr = (R0.get("md_meta_thr") or {}).get(bsel) or {}
    _cross_names = ["生肖五行相生", "生肖五行相克", "数字五行相生", "数字五行相克",
                    "尾五行相生", "尾五行相克", "生肖五行与数字五行相生",
                    "生肖五行与数字五行相克", "数字五行与生肖五行相生",
                    "数字五行与生肖五行相克"]
    _rows_cross = [{
        "相生相克属性": a,
        "最大触发行": int(_mattrs.get(a, 0) or 0),
        "必杀线": 15,
        "参考线": 12,
        "本次是否达必杀": "是" if int(_mattrs.get(a, 0) or 0) >= 15 else "否",
        "本次是否达参考": "是" if int(_mattrs.get(a, 0) or 0) >= 12 else "否",
    } for a in _cross_names]
    st.markdown(f"### 升序多维 · 相生相克触发核查（升{bsel}）")
    st.dataframe(_rows_cross, use_container_width=True, hide_index=True)
    st.caption("相生：金生水·水生木·木生火·火生土·土生金；相克：金克木·木克土·土克水·水克火·火克金。"
               "相生相克≥15行必杀，12~14行只作参考杀；被杀次数>5并入必杀。")
    if R0["actual"].get(bsel) is not None:
        st.caption(f"本球实际号：{int(R0['actual'][bsel]):02d}；上面所有包含它的来源均已高亮。")
    st.caption("最终排序票数=高精度小系统（频率、全源、单球、多源，共4票）中选中该号的个数；"
               "属性融合/十套/杀号/配对/多维/交叉仍作为高覆盖参照展示并参与校对，但不再主导排序。"
               "并集必杀只展示、不计票；10不中只作剔除。")
    st.caption("『多源合并』为系统内按单球主候选+杀号/多维/10不中规则自算；"
               "『推荐/杀/抵消表』合并体现为：属性融合推荐、10不中/多维排除、并集/并集必杀。")


if __name__ == "__main__":
    render()
