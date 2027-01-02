# -*- coding: utf-8 -*-
"""属性融合1（原版，d=1）逐期回测引擎：自动算出最近 N 期（或指定一期）的
升序/按序推荐，再做6×6配对。只供配对页调用；不涉及属性融合Ⅱ。

注意：升序数据（_index.csv）与按序数据（按序全套.csv）起始期不同、长度也不同，
所以本引擎按“同一期号”分别取两边索引，绝不混用两边的行位置。
"""
import math
from collections import Counter, defaultdict

import lab_page as lp
from period_utils import next_period

ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
         "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
         "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]
K = dict(lp.FUSION_K_DEFAULT)
ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]
_SEQ_CACHE = {}


def _load_sides(data_loader):
    loader = {"load_excel_data": data_loader}
    out = {}
    for side in ("升序", "按序"):
        data, zod, ranges = lp._fusion_data_for(loader, side)
        out[side] = {"data": data, "zod": zod, "ranges": ranges,
                     "index": {str(p): i for i, (p, _) in enumerate(data)}}
    return out, loader


def prepare_sequences(data_loader):
    """构造/复用两侧属性序列；按数据签名缓存，避免每期/每次重建。"""
    sides, loader = _load_sides(data_loader)
    key = tuple(
        (side, len(sides[side]["data"]),
         str(sides[side]["data"][0][0]) if sides[side]["data"] else "",
         str(sides[side]["data"][-1][0]) if sides[side]["data"] else "",
         tuple(sides[side]["data"][-1][1]) if sides[side]["data"] else ())
        for side in ("升序", "按序"))
    if key in _SEQ_CACHE:
        return sides, _SEQ_CACHE[key][0], _SEQ_CACHE[key][1]
    zattrs = lp._load_zodiac_attrs(loader)
    amap = lp._load_attr_map(loader) or {}
    seqs, U = {}, {}
    for side in ("升序", "按序"):
        data, zod = sides[side]["data"], sides[side]["zod"]
        for a in ATTRS:
            for b in range(1, 8):
                seq = [str(lp._attr_of(data[i], b, a, zod, zattrs, amap) or "")
                       for i in range(len(data))]
                seqs[(side, a, b)] = seq
                U[(side, a, b)] = sorted({v for v in seq if v})
    _SEQ_CACHE[key] = (seqs, U)
    return sides, seqs, U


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


def multi_sets_for_period(data_loader, target_period, md_detail):
    """多维分析的升序/按序结果：宽池 − 必杀号 − 被杀次数>6，再按升序区间裁剪。"""
    if md_detail is None:
        raise ValueError("缺少多维分析计算接口")
    target_period = str(target_period)
    sides, _ = _load_sides(data_loader)
    common = available_periods(data_loader)
    _is_next = bool(common and target_period == next_period(common[-1]))
    if not _is_next and (target_period not in sides["升序"]["index"]
                        or target_period not in sides["按序"]["index"]):
        raise ValueError(f"升序/按序数据里没有 {target_period} 期")
    out = {"up": {}, "de": {}, "target": target_period}
    wide_up = {1: (1, 24), 2: (2, 32), 3: (5, 39), 4: (9, 43),
               5: (15, 47), 6: (22, 49)}
    for side, key in (("升序", "up"), ("按序", "de")):
        if _is_next:
            base = len(sides[side]["data"])
            base_period = common[-1]
        else:
            base = sides[side]["index"][target_period]
            if base < 1:
                continue
            base_period = sides[side]["data"][base - 1][0]
        ranges = sides[side]["ranges"]
        for b in range(1, 7):
            pool = (wide_up[b] if side == "升序" else (1, 49))
            try:
                _cnt, rules, meta = md_detail(
                    side, str(base_period), target_period, b, pool)
            except Exception as e:
                raise RuntimeError(f"多维分析计算失败（{side}第{b}球）："
                                   f"{type(e).__name__}: {e}")
            tot = (meta or {}).get("tot") or {}
            rem = {x for x in range(pool[0], pool[1] + 1)
                   if x not in set(rules) and int(tot.get(x, 0)) <= 6}
            lo, hi = ranges.get(b, (1, 49))
            out[key][b] = {x for x in rem if lo <= x <= hi}
    return out


def fusion2_sets_for_period(data_loader, target_period, topn=20):
    """属性融合Ⅱ（d=1+2，0.6/0.4）按球位的联合概率TopN集合（升序）。"""
    import math
    from collections import Counter as _C
    import fusion_cross as _fc
    sides, _ = _load_sides(data_loader)
    data = sides["升序"]["data"]
    per = [str(p) for p, _ in data]
    target_period = str(target_period)
    if target_period in per:
        ti = per.index(target_period)
        base_idx = ti - 1
    elif per and target_period == next_period(per[-1]):
        base_idx = len(data) - 1
    else:
        raise ValueError(f"升序数据里没有 {target_period} 期")
    if base_idx < 0:
        raise ValueError("没有基准期")
    base = per[base_idx]
    zod = {r[0]: r[1:8] for r in (lp._load_zodiac({"load_excel_data": data_loader}) or [])}
    za = lp._load_zodiac_attrs({"load_excel_data": data_loader})
    am = lp._load_attr_map({"load_excel_data": data_loader}) or {}
    zrow = zod.get(base) or []
    base_nums = list(data[base_idx][1])
    ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
             "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
             "福禄寿", "大小肖", "波色", "波单双", "门数", "段数"]
    ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]
    K = dict(_fc.CFG)

    def av(i, ball, a):
        v = lp._attr_of(data[i], ball, a, zod, za, am)
        return str(v) if v is not None else ""

    def nv(x, a):
        if a == "生肖":
            if zrow and zrow[0] in ZOD:
                off = (ZOD.index(zrow[0]) + (base_nums[0] - 1)) % 12
                return ZOD[(off - (int(x) - 1)) % 12]
            return ""
        if a == "尾数":
            return str(int(x) % 10)
        if a == "3模":
            return f"3余{(int(x) % 10) % 3}"
        return am.get(int(x), {}).get(a, "")

    out = {}
    for ball in range(1, 7):
        lo, hi = lp.FUSION_RANGES.get(ball, (1, 49))
        probs = {}
        for a in ATTRS:
            s = [av(i, ball, a) for i in range(base_idx + 1)]
            uni = sorted({x for x in s if x})
            if not uni:
                continue
            p = {v: 0.0 for v in uni}
            usedw = 0.0
            for d, w in ((1, 0.6), (2, 0.4)):
                if base_idx < d:
                    continue
                ctx = tuple(s[base_idx - d + 1: base_idx + 1])
                c = _C()
                for j in range(d - 1, base_idx):
                    if tuple(s[j - d + 1: j + 1]) == ctx:
                        c[s[j + 1]] += 1
                if not c:
                    continue
                tt = sum(c.values())
                for v in uni:
                    p[v] += w * ((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)))
                usedw += w
            if usedw > 0:
                probs[a] = {v: p[v] / usedw for v in uni}
        sc = {x: sum(math.log(probs[a].get(nv(x, a), 1e-6)) for a in probs)
              for x in range(lo, hi + 1)}
        order = sorted(range(lo, hi + 1), key=lambda x: -sc.get(x, 0))
        out[ball] = set(order[:int(topn)])
    return {"target": target_period, "base": base, "sets": out}


def sources_for_period(data_loader, pair_result, target_period, freq_w=300,
                       freq_k=8, uni_compute=None, use_freq=True,
                       use_single=True, freq_global=False, freq_topn=39,
                       use_no10=False):
    """提取指定期的 配对并集 / 频率预测(各球位或全局39码) / 单球推演(各球位)。

    只计算被选中的来源；use_freq/use_single 为 False 时跳过对应来源。
    pair_result 是 run(..., target_period=target_period) 的结果。
    """
    if (use_single or use_no10) and uni_compute is None:
        raise ValueError("缺少单球推演计算接口")
    target_period = str(target_period)
    sides, _ = _load_sides(data_loader)
    data_up = sides["升序"]["data"]
    idx_up = sides["升序"]["index"]
    if target_period not in idx_up:
        common = available_periods(data_loader)
        if common and target_period == next_period(common[-1]):
            ti = len(data_up)
            base_period = common[-1]
        else:
            raise ValueError(f"升序数据里没有 {target_period} 期")
    else:
        ti = idx_up[target_period]
        base_period = data_up[ti - 1][0]
    lo_hi = sides["升序"]["ranges"]
    pd = (pair_result.get("per_period") or {}).get(target_period) or {}

    pair_sets, freq_sets, single_sets = {}, {}, {}
    for b in range(1, 7):
        pair_sets[b] = set()
        for bb in range(1, 7):
            pair_sets[b] |= set(((pd.get("intersections") or {})
                                 .get(str(b), {}) or {}).get(str(bb), []))
        freq_sets[b] = set()
        single_sets[b] = set()
    # 频率预测
    # 普通模式：各球位分别取 topK；全局39码模式：全部7球统一计数取前39，
    # 再按升序球位区间裁剪（与“多源合并”的频率39同口径）。
    if use_freq:
        win = data_up[max(0, ti - int(freq_w)):ti]
        if freq_global:
            c_all = Counter(int(x) for r in win for x in r[1])
            top_all = sorted(range(1, 50),
                             key=lambda v: (-c_all.get(v, 0), v))[:int(freq_topn)]
            for b in range(1, 7):
                lo, hi = lo_hi.get(b, (1, 49))
                freq_sets[b] = {x for x in top_all if lo <= x <= hi}
        else:
            for b in range(1, 7):
                lo, hi = lo_hi.get(b, (1, 49))
                c = Counter(int(r[1][b - 1]) for r in win)
                order = sorted(range(lo, hi + 1), key=lambda v: (-c.get(v, 0), v))
                freq_sets[b] = set(order[:int(freq_k)])
    # 单球推演 / 10不中：沿用单球推演页默认口径
    sres = None
    if use_single or use_no10:
        try:
            sres = uni_compute(
                "升序", str(base_period), list(range(1, 7)),
                hard_thresh="RULES", basis="F1234", per_ball_n="AUTO",
                cold_kill="PB")
        except Exception as e:
            raise RuntimeError(f"单球推演计算失败：{type(e).__name__}: {e}")
        if sres.get("error"):
            raise RuntimeError(f"单球推演计算失败：{sres.get('error')}")
    if use_single and sres:
        for b in range(1, 7):
            d = (sres.get("balls") or {}).get(b) or {}
            lo, hi = lo_hi.get(b, (1, 49))
            single_sets[b] = {x for x in (d.get("rem") or []) if lo <= x <= hi}
    n10_sets = {}
    if use_no10 and sres:
        for b in range(1, 7):
            d = (sres.get("balls") or {}).get(b) or {}
            n10_sets[b] = set(d.get("N") or [])
    return {
        "target": target_period, "base": str(base_period),
        "pair": pair_sets, "freq": freq_sets, "single": single_sets,
        "n10": n10_sets,
        "actual": {b: (pd.get("actual") or {}).get(str(b)) for b in range(1, 7)},
        "freq_w": int(freq_w), "freq_k": int(freq_k),
    }


def run(data_loader, n_periods, min_sup=10, max_sup=15, use_ranges=True,
        target_period=None, next_period=False):
    """返回最近 n_periods 期（或指定一期/预测下期）的配对数据（只计算升1~升6）。"""
    sides, loader = _load_sides(data_loader)
    data_up = sides["升序"]["data"]
    data_de = sides["按序"]["data"]
    if not data_up or not data_de:
        raise ValueError("升序/按序数据为空")

    common_targets = available_periods(data_loader)
    if not common_targets:
        raise ValueError("升序/按序没有共同的可回测期号")
    _next_label = None
    _next_base = None
    if next_period:
        _next_base = common_targets[-1]
        _next_label = next_period(_next_base)
        # 给预测目标一个“虚拟行号”，final_for_target 只用其基准索引
        for side in ("升序", "按序"):
            sides[side]["index"][_next_label] = len(sides[side]["data"])
        targets = [_next_label]
        n_periods = 1
    elif target_period:
        target_period = str(target_period)
        if target_period not in common_targets:
            raise ValueError(f"{target_period} 期在升序/按序中不存在或缺少基准期")
        targets = [target_period]
        n_periods = 1
    else:
        n_periods = min(max(1, int(n_periods)), len(common_targets))
        targets = common_targets[-n_periods:]

    _prep_sides, seqs, U = prepare_sequences(data_loader)
    amap = lp._load_attr_map(loader) or {}
    TRANS = {}
    for side in ("升序", "按序"):
        for a in ATTRS:
            for b in range(1, 8):
                TRANS[(side, a, b)] = defaultdict(Counter)
    filled = {"升序": -1, "按序": -1}

    def ensure_trans(side, target):
        """补足到基准期之前（不能用目标期及未来）。"""
        i = sides[side]["index"][str(target)]
        need = i - 2
        start = filled[side] + 1
        if need >= start:
            for a in ATTRS:
                for b in range(1, 8):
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
                    # 与属性融合原版 _fusion_ball_core 的 na("3模") 完全一致
                    m[x] = f"3余{(x % 10) % 3}"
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
        for b in range(1, 8):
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
            if b == 7:
                # 原版页面第7球默认按支持度排序
                ordered = sorted(range(lo, hi + 1), key=lambda x: (-support[x], x))
                rk = "支持度"
            else:
                ordered = sorted(range(lo, hi + 1), key=lambda x: (-score[x], x))
                rk = "联合概率"
            final20 = ordered[:20]
            extra_hi = [x for x in sorted(range(lo, hi + 1),
                                         key=lambda z: (-support[z], z))
                        if support[x] >= 11 and x not in final20]
            full = list(final20) + extra_hi
            filt = sorted(x for x in full if min_sup <= support[x] <= max_sup)
            result[b] = {"full": full, "support": support, "filtered": filt,
                         "lo": lo, "hi": hi, "rank_way": rk}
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
        if target == _next_label:
            target_actual = None
            target_prev = _next_base
        else:
            target_actual = data_up[ti_up][1]
            target_prev = data_up[ti_up - 1][0]
        periods_out.append(target)
        pd = {"up": up, "de": de, "intersections": {},
              "actual": {}, "freq": {}, "hit_any": {},
              "base": target_prev}
        for a in range(1, 7):
            act = (None if target_actual is None else target_actual[a - 1])
            sets = []
            for b in range(1, 7):
                s = sorted(set(up[a]["filtered"]) & set(de[b]["filtered"]))
                sets.append(s)
                pd["intersections"].setdefault(str(a), {})[str(b)] = s
            if act is None:
                pd["actual"][str(a)] = None
                pd["freq"][str(a)] = 0
                pd["hit_any"][str(a)] = False
                continue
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
            "any_pct": round(st["any"] / n * 100, 2) if n else 0.0,
            "all6": st["all6"],
            "all6_pct": round(st["all6"] / n * 100, 2) if n else 0.0,
            "avg": round(st["sum"] / n, 2) if n else 0.0,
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
