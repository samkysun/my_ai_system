# -*- coding: utf-8 -*-
"""属性融合1（原版，d=1）逐期回测引擎：自动算出最近 N 期（或指定一期）的
升序/按序推荐，再做6×6配对。只供配对页调用；不涉及属性融合Ⅱ。

注意：升序数据（_index.csv）与按序数据（按序全套.csv）起始期不同、长度也不同，
所以本引擎按“同一期号”分别取两边索引，绝不混用两边的行位置。
"""
import math
from collections import Counter, defaultdict

import lab_page as lp

ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
         "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
         "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]
K = dict(lp.FUSION_K_DEFAULT)
ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]


def _load_sides(data_loader):
    loader = {"load_excel_data": data_loader}
    out = {}
    for side in ("升序", "按序"):
        data, zod, ranges = lp._fusion_data_for(loader, side)
        out[side] = {"data": data, "zod": zod, "ranges": ranges,
                     "index": {str(p): i for i, (p, _) in enumerate(data)}}
    return out, loader


def available_periods(data_loader, side="升序"):
    """返回两边都有、且两边都能找到基准期的目标期号。"""
    sides, _ = _load_sides(data_loader)
    up = sides["升序"]["data"]
    out = []
    for p, _ in up:
        p = str(p)
        if p not in sides["按序"]["index"]:
            continue
        try:
            prev = str(int(p) - 1)
        except Exception:
            continue
        if prev in sides["升序"]["index"] and prev in sides["按序"]["index"]:
            out.append(p)
    return out


def run(data_loader, n_periods, min_sup=10, max_sup=15, use_ranges=True,
        target_period=None):
    """返回最近 n_periods 期（或指定一期）的配对回测数据（只计算升1~升6）。"""
    sides, loader = _load_sides(data_loader)
    data_up = sides["升序"]["data"]
    data_de = sides["按序"]["data"]
    if not data_up or not data_de:
        raise ValueError("升序/按序数据为空")

    common_targets = available_periods(data_loader)
    if not common_targets:
        raise ValueError("升序/按序没有共同的可回测期号")
    if target_period:
        target_period = str(target_period)
        if target_period not in common_targets:
            raise ValueError(f"{target_period} 期在升序/按序中不存在或缺少基准期")
        targets = [target_period]
        n_periods = 1
    else:
        n_periods = min(max(1, int(n_periods)), len(common_targets))
        targets = common_targets[-n_periods:]

    zattrs = lp._load_zodiac_attrs(loader)
    amap = lp._load_attr_map(loader) or {}

    seqs = {}
    for side in ("升序", "按序"):
        data, zod = sides[side]["data"], sides[side]["zod"]
        for a in ATTRS:
            for b in range(1, 7):
                seqs[(side, a, b)] = [
                    str(lp._attr_of(data[i], b, a, zod, zattrs, amap) or "")
                    for i in range(len(data))]

    U = {}
    TRANS = {}
    for side in ("升序", "按序"):
        for a in ATTRS:
            for b in range(1, 7):
                seq = seqs[(side, a, b)]
                U[(side, a, b)] = sorted({v for v in seq if v})
                TRANS[(side, a, b)] = defaultdict(Counter)
    filled = {"升序": -1, "按序": -1}

    def ensure_trans(side, target):
        """补足到基准期之前（不能用目标期及未来）。"""
        i = sides[side]["index"][str(target)]
        need = i - 2
        start = filled[side] + 1
        if need >= start:
            for a in ATTRS:
                for b in range(1, 7):
                    seq = seqs[(side, a, b)]
                    cnt = TRANS[(side, a, b)]
                    for j in range(start, need + 1):
                        if seq[j] and seq[j + 1]:
                            cnt[seq[j]][seq[j + 1]] += 1
            filled[side] = need

    def candidate_maps(side, ti):
        data, zod = sides[side]["data"], sides[side]["zod"]
        base = ti - 1
        zrow = zod.get(str(data[base][0])) or []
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

    def final_for_target(side, target):
        ti = sides[side]["index"][str(target)]
        base = ti - 1
        ranges = sides[side]["ranges"]
        cmaps = candidate_maps(side, ti)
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
            extra_hi = sorted(x for x in range(lo, hi + 1)
                              if support[x] >= 11 and x not in final20)
            full = list(final20) + extra_hi
            filt = sorted(x for x in full if min_sup <= support[x] <= max_sup)
            result[b] = {"full": full, "support": support, "filtered": filt,
                         "lo": lo, "hi": hi, "rank_way": "联合概率"}
        return result

    periods_out = []
    per_period = {}
    stat = {a: {"n": 0, "any": 0, "all6": 0, "sum": 0, "hist": Counter()}
            for a in range(1, 7)}
    for target in targets:
        ensure_trans("升序", target)
        ensure_trans("按序", target)
        up = final_for_target("升序", target)
        de = final_for_target("按序", target)
        ti_up = sides["升序"]["index"][target]
        ti_de = sides["按序"]["index"][target]
        target_actual = data_up[ti_up][1]
        target_prev = data_up[ti_up - 1][0]
        periods_out.append(target)
        pd = {"up": up, "de": de, "intersections": {},
              "actual": {}, "freq": {}, "hit_any": {},
              "base": target_prev}
        for a in range(1, 7):
            act = target_actual[a - 1]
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
        "start": periods_out[0], "end": periods_out[-1],
        "n_periods": len(periods_out), "periods": periods_out,
        "base_latest": data_up[sides["升序"]["index"][periods_out[-1]] - 1][0],
        "summary": summary, "per_period": per_period,
        "min_sup": int(min_sup), "max_sup": int(max_sup),
        "use_ranges": bool(use_ranges),
    }
