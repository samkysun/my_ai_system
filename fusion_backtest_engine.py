# -*- coding: utf-8 -*-
"""属性融合1（原版，d=1）逐期回测引擎：自动算出最近 N 期的升序/按序推荐，再做6×6配对。
只供配对页调用；不涉及属性融合Ⅱ，不使用 d=1+d2 加权。
"""
import math
from collections import Counter, defaultdict

import lab_page as lp

ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
         "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
         "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]
K = dict(lp.FUSION_K_DEFAULT)
ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]


def available_periods(data_loader, side="升序"):
    """返回数据里可回测的目标期号（升序/按序相同）。"""
    loader = {"load_excel_data": data_loader}
    data, _, _ = lp._fusion_data_for(loader, side)
    return [p for p, _ in data]


def run(data_loader, n_periods, min_sup=10, max_sup=15, use_ranges=True,
        target_period=None):
    """返回最近 n_periods 期（或指定一期）的配对回测数据（只计算升1~升6）。"""
    n_periods = max(1, int(n_periods))
    loader = {"load_excel_data": data_loader}
    sides = {}
    for side in ("升序", "按序"):
        data, zod, ranges = lp._fusion_data_for(loader, side)
        sides[side] = {"data": data, "zod": zod, "ranges": ranges}
    data_up = sides["升序"]["data"]
    data_de = sides["按序"]["data"]
    N = len(data_up)
    if N != len(data_de):
        raise ValueError("升序/按序数据长度不一致")
    if target_period:
        periods_all = [p for p, _ in data_up]
        if str(target_period) not in periods_all:
            raise ValueError(f"数据里没有 {target_period} 期")
        _ti = periods_all.index(str(target_period))
        T0, T1 = _ti, _ti + 1
        n_periods = 1
    else:
        n_periods = min(n_periods, N - 1)
        T0, T1 = N - n_periods, N

    zattrs = lp._load_zodiac_attrs(loader)
    amap = lp._load_attr_map(loader) or {}

    seqs = {}
    for side in ("升序", "按序"):
        data, zod = sides[side]["data"], sides[side]["zod"]
        for a in ATTRS:
            for b in range(1, 7):
                seqs[(side, a, b)] = [
                    str(lp._attr_of(data[i], b, a, zod, zattrs, amap) or "")
                    for i in range(N)]

    U = {}
    TRANS = {}
    for side in ("升序", "按序"):
        for a in ATTRS:
            for b in range(1, 7):
                seq = seqs[(side, a, b)]
                U[(side, a, b)] = sorted({v for v in seq if v})
                cnt = defaultdict(Counter)
                # 目标T0的基准是T0-1；历史转移只能用到 next <= T0-1
                for j in range(0, T0 - 1):
                    if seq[j] and seq[j + 1]:
                        cnt[seq[j]][seq[j + 1]] += 1
                TRANS[(side, a, b)] = cnt

    def candidate_maps(side, t):
        data, zod = sides[side]["data"], sides[side]["zod"]
        base = t - 1
        periods = [p for p, _ in data]
        zrow = zod.get(periods[base]) or []
        b0 = data[base][1][0]
        out = {}
        for a in ATTRS:
            m = {}
            for x in range(1, 50):
                if a == "生肖":
                    if zrow and zrow[0] in ZOD:
                        off = (ZOD.index(zrow[0]) + (b0 - 1)) % 12
                        m[x] = ZOD[(off - (x - 1)) % 12]
                    else:
                        m[x] = ""
                elif a == "尾数":
                    m[x] = str(x % 10)
                elif a == "3模":
                    m[x] = str(x % 3)
                else:
                    m[x] = amap.get(x, {}).get(a, "")
            out[a] = m
        return out

    def final_for_target(side, t):
        data, ranges = sides[side]["data"], sides[side]["ranges"]
        base = t - 1
        cmaps = candidate_maps(side, t)
        result = {}
        for b in range(1, 7):
            lo, hi = ranges.get(b, (1, 49))
            probs, tops = {}, {}
            for a in ATTRS:
                seq = seqs[(side, a, b)]
                c = TRANS[(side, a, b)].get(seq[base])
                if not c:
                    continue
                u = U[(side, a, b)]
                tt = sum(c.values())
                pp = {v: (c.get(v, 0) + 0.5) / (tt + 0.5 * len(u)) for v in u}
                probs[a] = pp
                tops[a] = set(sorted(pp, key=lambda v: (-pp[v], v))[:int(K.get(a, 3))])
            support = {}
            score = {}
            for x in range(lo, hi + 1):
                sup = 0
                sc = 0.0
                for a in ATTRS:
                    pp = probs.get(a)
                    if not pp:
                        continue
                    val = cmaps[a][x]
                    if val in tops[a]:
                        sup += 1
                    sc += math.log(pp.get(val, 1e-6))
                support[x] = sup
                score[x] = sc
            ordered = sorted(range(lo, hi + 1), key=lambda x: (-score[x], x))
            final20 = ordered[:20]
            # 属性融合原版页面默认 cb_highsup=True：支持度≥11 的号也纳入
            extra_hi = sorted(x for x in range(lo, hi + 1)
                              if support[x] >= 11 and x not in final20)
            full = list(final20) + extra_hi
            filt = sorted(x for x in full if min_sup <= support[x] <= max_sup)
            result[b] = {"full": full, "support": support, "filtered": filt,
                         "lo": lo, "hi": hi, "rank_way": "联合概率"}
        return result

    periods_out = []
    per_period = {}
    # per-ball frequency summary
    stat = {a: {"n": 0, "any": 0, "all6": 0, "sum": 0, "hist": Counter()}
            for a in range(1, 7)}
    for t in range(T0, T1):
        up = final_for_target("升序", t)
        de = final_for_target("按序", t)
        target = data_up[t][0]
        target_prev = data_up[t - 1][0] if t > 0 else ""
        periods_out.append(target)
        pd = {"up": up, "de": de, "intersections": {},
              "actual": {}, "freq": {}, "hit_any": {},
              "base": target_prev}
        for a in range(1, 7):
            act = data_up[t][1][a - 1]
            sets = []
            for b in range(1, 7):
                s = sorted(set(up[a]["filtered"]) & set(de[b]["filtered"]))
                sets.append(s)
                pd["intersections"].setdefault(str(a), {})[str(b)] = s
            freq = sum(1 for s in sets if act in s)
            pd["actual"][str(a)] = act
            pd["freq"][str(a)] = freq
            pd["hit_any"][str(a)] = freq > 0
            st = stat[a]
            st["n"] += 1
            st["any"] += int(freq > 0)
            st["all6"] += int(freq == 6)
            st["sum"] += freq
            st["hist"][freq] += 1
        per_period[target] = pd
        # 更新到下一期
        for side in ("升序", "按序"):
            for a in ATTRS:
                for b in range(1, 7):
                    seq = seqs[(side, a, b)]
                    TRANS[(side, a, b)][seq[t - 1]][seq[t]] += 1

    summary = []
    for a in range(1, 7):
        st = stat[a]
        n = st["n"]
        summary.append({
            "ball": a, "n": n, "any": st["any"],
            "any_pct": round(st["any"] / n * 100, 2),
            "all6": st["all6"], "all6_pct": round(st["all6"] / n * 100, 2),
            "avg": round(st["sum"] / n, 2),
            "dist": {str(k): st["hist"].get(k, 0) for k in range(7)},
        })
    return {
        "start": data_up[T0][0], "end": data_up[T1 - 1][0],
        "n_periods": n_periods, "periods": periods_out,
        "base_latest": data_up[T1 - 2][0] if T1 >= 2 else "",
        "summary": summary, "per_period": per_period,
        "min_sup": int(min_sup), "max_sup": int(max_sup),
        "use_ranges": bool(use_ranges),
    }
