# -*- coding: utf-8 -*-
"""属性交叉筛选（只读计算，不改变属性融合口径）

思想：
  · 每个属性按自己的“推荐个数”给出推荐值 → 映射成号码
  · 统计每个号码被多少个属性推荐（推荐票数）／被多少个属性排除（排除票数）
  · 推荐票数越高越优先；排除票数越高越先杀
  · 支持“只用最近最准的 N 个属性”（默认 10 个）模拟“每期约 10 个属性算对”
"""
import math
from collections import Counter

ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]

# 用户锁定的属性与推荐个数（来自属性融合页设置）
CFG = {
    "生肖": 8, "尾数": 8, "3模": 2, "数字合": 8, "四宝": 3, "物象": 3,
    "方位": 3, "数字五行": 4, "尾五行": 4, "生肖五行": 4, "颜色肖": 2,
    "阴阳天地": 3, "福禄寿": 2, "大小肖": 2, "波色": 2, "波单双": 5,
    "门数": 3, "段数": 5,
}
FINAL_N = 20
TOP_ATTRS = 10


def _am(amap):
    """兼容 (时间戳, 字典) 旧缓存"""
    if isinstance(amap, tuple) and len(amap) == 2 and isinstance(amap[1], dict):
        return amap[1]
    return amap if isinstance(amap, dict) else {}


def _universe(attr, lo, hi, zodiac, zattrs, amap):
    amap = _am(amap)
    vals = set()
    for x in range(lo, hi + 1):
        v = (amap.get(x) or {}).get(attr) if hasattr(amap, "get") else None
        if v:
            vals.add(v)
    return sorted(vals) or ["?"]


def num_attr(x, attr, zrow, base_nums, zodiac, amap):
    amap = _am(amap)
    """号码 x 在该属性下的取值（生肖按基准期生肖偏移推算）"""
    if attr == "生肖":
        z0 = (zrow or [""])[0]
        if z0 in ZOD and base_nums:
            off = (ZOD.index(z0) + (base_nums[0] - 1)) % 12
            return ZOD[(off - (int(x) - 1)) % 12]
        _a = amap.get(int(x)) or {} if hasattr(amap, "get") else {}
        return _a.get("生肖", "")
    if attr == "尾数":
        return str(int(x) % 10)
    if attr == "3模":
        # 口径：按“尾数”取模（0尾→余0，1/4/7→余1，2/5/8→余2）
        return f"3余{(int(x) % 10) % 3}"
    _a = amap.get(int(x)) or {} if hasattr(amap, "get") else {}
    return _a.get(attr, "")


def attr_seq(data, ball, attr, zodiac, zattrs, amap):
    return [_attr_val(data[i], ball, attr, zodiac, zattrs, amap)
            for i in range(len(data))]


def _attr_val(rec, ball, attr, zodiac, zattrs, amap):
    import lab_page
    return lab_page._attr_of(rec, ball, attr, zodiac, zattrs, amap)


def attr_picks(data, idx, ball, attr, k, d, lo, hi, zodiac, zattrs, amap):
    """与属性融合页完全一致的口径（_probs_all 的算法）：
    窗口 = seq[idx-d+1 : idx+1]；在历史里找同窗口，统计其“下一期”的取值；
    概率 = (次数+0.5)/(总次数+0.5*取值个数)；取概率最高的 k 个。"""
    seq = attr_seq(data, ball, attr, zodiac, zattrs, amap)
    n = len(seq)
    if idx < 0 or idx >= n:
        return []
    d = max(1, int(d))
    pat = tuple(seq[idx - d + 1: idx + 1])
    if not all(pat):
        return []
    cnt = Counter()
    for j in range(d - 1, idx):
        if tuple(seq[j - d + 1: j + 1]) == pat:
            nx = seq[j + 1] if j + 1 < n else ""
            if nx:
                cnt[nx] += 1
    if not cnt:
        return []
    tot = sum(cnt.values())
    uni = sorted({x for x in seq if x})
    if not uni:
        return []
    prob = {v: (cnt.get(v, 0) + 0.5) / (tot + 0.5 * len(uni)) for v in uni}
    return [v for v, _ in sorted(prob.items(), key=lambda z: (-z[1], str(z[0])))[:int(k)]]


def cross_one(data, idx, ball, attrs, kmap, d, lo, hi, zodiac, zattrs, amap):
    """返回 {attr: {"vals":[...], "nums":set}}, 以及 votes/kills"""
    amap = _am(amap)
    zrow = zodiac.get(data[idx][0]) or []
    base_nums = list(data[idx][1])
    detail, votes, kills = {}, Counter(), Counter()
    for a in attrs:
        vals = attr_picks(data, idx, ball, a, kmap.get(a, 3), d, lo, hi,
                          zodiac, zattrs, amap)
        nums = set()
        for x in range(lo, hi + 1):
            if num_attr(x, a, zrow, base_nums, zodiac, amap) in vals:
                nums.add(x)
        detail[a] = {"vals": vals, "nums": nums}
        for x in nums:
            votes[x] += 1
        for x in range(lo, hi + 1):
            if x not in nums:
                kills[x] += 1
    return detail, votes, kills


def attr_accuracy(data, ball, attrs, kmap, d, lo, hi, zodiac, zattrs, amap, n=100):
    """近 n 期每个属性的推荐是否命中（用于挑“最准的 10 个属性”）"""
    start = max(300, len(data) - n)
    hit = {a: 0 for a in attrs}
    tot = 0
    for i in range(start, len(data) - 1):
        tot += 1
        for a in attrs:
            vals = attr_picks(data, i, ball, a, kmap.get(a, 3), d, lo, hi,
                              zodiac, zattrs, amap)
            zrow = zodiac.get(data[i][0]) or []
            v = num_attr(int(data[i + 1][1][ball - 1]), a, zrow,
                         list(data[i][1]), zodiac, amap)
            if v in vals:
                hit[a] += 1
    return {a: hit[a] / max(1, tot) for a in attrs}, tot


# 分区锁定规则（按球位给不同个数，实测：1球前5命中33%、6球前6命中23%）
LOCK = {1: (4, 2), 2: (4, 2), 3: (6, 3), 4: (6, 3),
        5: (5, 2), 6: (3, 2), 7: (6, 3)}


def locked_numbers(votes, kills, ball, lo, hi, vmin=10):
    """按分区锁定规则取号：票≥vmin 且 排除≤阈值，按票数降序取前 K"""
    k, mk = LOCK.get(int(ball), (6, 3))
    sel = [x for x in range(lo, hi + 1)
           if votes.get(x, 0) >= vmin and kills.get(x, 0) <= mk]
    sel = sorted(sel, key=lambda x: (-votes.get(x, 0), kills.get(x, 0), x))
    return sel[:k]


# 各球位有效区间（历史 95% 覆盖；第1球按用户要求收到 ≤20）
BALL_RANGE = {1: (1, 20), 2: (3, 30), 3: (7, 37), 4: (11, 43),
              5: (17, 47), 6: (25, 49), 7: (1, 49)}

# 锁 1~2 个号的实测命中（300期，第1球，区间过滤后）
LOCK_HIT = {1: {1: 0.087, 2: 0.137}, 6: {1: 0.042, 2: 0.092}}


def lock_top(votes, kills, ball, lo, hi, n=2, use_range=True):
    """按票数锁前 n 个号（可先按球位有效区间过滤）"""
    a, b = (BALL_RANGE.get(int(ball), (lo, hi)) if use_range else (lo, hi))
    a, b = max(a, lo), min(b, hi)
    cand = [x for x in range(a, b + 1)]
    cand.sort(key=lambda x: (-votes.get(x, 0), kills.get(x, 0), x))
    return cand[:int(n)]


# 分球位规则（150 期实测最优）：(杀次数上限, 取前N)；None 表示不过滤杀次数
BALL_RULE = {1: (None, 6), 2: (4, 6), 3: (4, 6), 4: (None, 6),
             5: (None, 6), 6: (None, 6), 7: (None, 6)}

# 实测命中率（150 期，全源候选 + 属性融合排序）
RULE_HIT = {1: 0.553, 2: 0.280, 3: 0.207, 4: 0.293, 5: 0.293, 6: 0.473}


def rule_pick(votes, kills, ball, lo, hi, n=None):
    """按分球位规则取号：可选先过滤杀次数，再按票数取前 N"""
    kmax, k = BALL_RULE.get(int(ball), (None, 6))
    n = int(n or k)
    a, b = BALL_RANGE.get(int(ball), (lo, hi))
    a, b = max(a, lo), min(b, hi)
    cand = [x for x in range(a, b + 1)]
    if kmax is not None:
        cand = [x for x in cand if kills.get(x, 0) <= kmax]
    cand.sort(key=lambda x: (-votes.get(x, 0), kills.get(x, 0), x))
    return cand[:n]


def panel_lists(lab, data, zodiac, zattrs, amap, idx, tb, attrs, k_by_attr,
                tattr="生肖", d=1, balls=range(1, 8), dim_attrs=None):
    """完全复刻属性融合页「多属性推荐叠加」的算法：
    dims = 目标球位以外的全部(球位×属性)组合；tabs 用“目标属性 tattr”建表；
    每个候选属性再用同一批 tabs 打分取前 k。"""
    import math
    periods = [p for p, _ in data]
    _da = list(dim_attrs or CFG.keys())      # 参与建表的属性（默认全部18个）
    dims = [(b, a) for b in balls for a in _da]
    tseq = [lab_page_attr(lab, data, i, tb, tattr, zodiac, zattrs, amap) or ""
            for i in range(len(data))]
    seqs = {kk: [lab_page_attr(lab, data, i, kk[0], kk[1], zodiac, zattrs, amap) or ""
                 for i in range(len(data))] for kk in dims}
    tabs = {}
    for kk in dims:
        s0 = seqs[kk]
        pat = tuple(s0[idx - d + 1: idx + 1])
        c = Counter()
        for j in range(d - 1, idx):
            if tuple(s0[j - d + 1: j + 1]) == pat:
                c[tseq[j + 1]] += 1
        tabs[kk] = c
    out = {}
    for a in attrs:
        uni = sorted({(lab_page_attr(lab, data, i, tb, a, zodiac, zattrs, amap) or "")
                      for i in range(len(data))} - {""})
        if not uni:
            out[a] = []
            continue
        sc = {v: 0.0 for v in uni}
        for kk in dims:
            c = tabs[kk]
            if not c:
                continue
            tt = sum(c.values())
            for v in uni:
                sc[v] += math.log((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)))
        out[a] = [v for v, _ in sorted(sc.items(), key=lambda z: -z[1])[:int(k_by_attr.get(a, 3))]]
    return out


def lab_page_attr(lab, data, i, ball, attr, zodiac, zattrs, amap):
    return lab._attr_of(data[i], ball, attr, zodiac, zattrs, amap)


def panel_lists_v2(lab, data, zodiac, zattrs, amap, idx, tb, attrs, k_by_attr,
                   d=1, balls=range(1, 8), dim_attrs=None):
    """“全部叠加”口径：dims = 7球 × 选定属性（默认18个），
    每个属性用【自己的值】在 126 个维度的历史窗口后面统计，再打分取前 k。"""
    import math
    _da = list(dim_attrs or CFG.keys())
    dims = [(b, a) for b in balls for a in _da]
    seqs = {kk: [lab_page_attr(lab, data, i, kk[0], kk[1], zodiac, zattrs, amap) or ""
                 for i in range(len(data))] for kk in dims}
    # 每个维度的“后继位置”只算一次
    FOLLOW = {}
    for kk in dims:
        s0 = seqs[kk]
        if idx < 0 or idx >= len(s0):
            FOLLOW[kk] = []
            continue
        pat = s0[idx]
        FOLLOW[kk] = [j + 1 for j in range(0, idx) if s0[j] == pat]
    out = {}
    for a in attrs:
        sa = seqs.get((tb, a))
        if sa is None:
            sa = [lab_page_attr(lab, data, i, tb, a, zodiac, zattrs, amap) or ""
                  for i in range(len(data))]
        uni = sorted({x for x in sa if x})
        if not uni:
            out[a] = []
            continue
        sc = {v: 0.0 for v in uni}
        for kk in dims:
            J = FOLLOW.get(kk) or []
            if not J:
                continue
            c = Counter(sa[j] for j in J)
            tt = sum(c.values())
            for v in uni:
                sc[v] += math.log((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)))
        out[a] = [v for v, _ in sorted(sc.items(), key=lambda z: -z[1])[:int(k_by_attr.get(a, 3))]]
    return out
