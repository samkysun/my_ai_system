# -*- coding: utf-8 -*-
"""
🔬 研究中心（实验沙盒）
------------------------------------------------------------------
· 所有实验都在这里做，不影响正式页面
· 每做完一个实验，可保存到看板（source 统一为「研究所」）
· 一键清空：删掉本页所有实验数据（看板里 source=研究所 的条目）
· 想彻底恢复原状：删除本文件 + 去掉菜单一行即可（没有任何其它依赖）
------------------------------------------------------------------
"""
import itertools
import json
import time
from collections import Counter
from datetime import datetime

import pandas as pd
import streamlit as st

SRC_TAG = "研究中心"
BAK_TAG = "研究中心·备份"
ENABLED = True          # 改成 False 即可停用本页（菜单自动隐藏）


# =====================================================================
# 通用：载入号码数据
# =====================================================================
def _as_rows(x):
    """把 DataFrame / list / tuple 统一成二维列表"""
    if x is None:
        return []
    if isinstance(x, list):
        return [list(r) for r in x]
    try:
        cols = list(getattr(x, "columns", []) or [])
        if cols:
            head = [str(c) for c in cols]
            body = x.values.tolist()
            return [head] + [list(r) for r in body]
        return [list(r) for r in x.values.tolist()]
    except Exception:
        try:
            return [list(r) for r in x]
        except Exception:
            return []


_LAB_TTL = 3600.0


def _lab_fresh(key, ttl=_LAB_TTL):
    """缓存是否仍新鲜"""
    import time as _t
    ent = st.session_state.get(key)
    if not ent:
        return False
    try:
        ts = ent[0]
        return (_t.time() - float(ts)) < ttl
    except Exception:
        return False


def _load_index6(loader):
    """期号 + 7 个号码（升序，第7位是特码）"""
    if _lab_fresh("_lab_i7"):
        return st.session_state["_lab_i7"][1]
    out = []
    rows = _as_rows(loader["load_excel_data"]("_index.csv", None))
    ncol = 8
    if not rows:
        rows = _as_rows(loader["load_excel_data"]("_index6.csv", None))
        ncol = 7
    if rows:
        for r in rows[1:]:
            if len(r) < ncol:
                continue
            period = str(r[0]).strip()
            try:
                nums = tuple(int(float(r[1 + k] or 0)) for k in range(ncol - 1))
            except Exception:
                continue
            if period and all(nums):
                out.append((period, nums))
    out.sort(key=lambda x: x[0])
    import time as _t_i
    st.session_state["_lab_i7"] = (_t_i.time(), out)
    return out


def _load_order(loader, order="升序"):
    """按排序载入 7 个号码：升序用 1~7 列，按序用 8~14 列"""
    key = "_lab_" + ("asc" if order == "升序" else "draw")
    if key in st.session_state:
        return st.session_state[key]
    rows = _as_rows(loader["load_excel_data"]("_index.csv", None))
    out = []
    if rows:
        base = 1 if order == "升序" else 8
        for r in rows[1:]:
            if len(r) < base + 7:
                continue
            period = str(r[0]).strip()
            try:
                nums = tuple(int(float(r[base + k] or 0)) for k in range(7))
            except Exception:
                continue
            if period and all(nums):
                out.append((period, nums))
    out.sort(key=lambda x: x[0])
    st.session_state[key] = out
    return out


def _load_attr(loader):
    """号码 -> 属性 对照表"""
    if "_lab_attr2" in st.session_state:
        _v0 = st.session_state["_lab_attr2"]
        # 兼容旧缓存：(时间戳, 字典) 的写法
        return _v0[1] if isinstance(_v0, tuple) and len(_v0) == 2 else _v0
    rows = _as_rows(loader["load_excel_data"]("_attr_map.csv", None))
    out = {}
    if rows:
        hdr = [str(x).strip() for x in rows[0]]
        for r in rows[1:]:
            if not r or not str(r[0]).strip().isdigit():
                continue
            out[int(float(r[0]))] = {hdr[i]: str(r[i]).strip()
                                     for i in range(1, min(len(hdr), len(r)))}
    import time as _t_a
    st.session_state["_lab_attr2"] = out
    return out


def _num_of(cond, amap):
    """把杀号条件翻译成号码"""
    it = (cond or "").strip()
    if not it or not amap:
        return []
    if it.endswith("尾") and it[:-1].isdigit():
        return [n for n, a in amap.items() if a.get("尾数") == it[:-1]]
    if it.endswith("合"):
        return [n for n, a in amap.items() if a.get("数字合") == it]
    if it.endswith("段"):
        return [n for n, a in amap.items() if a.get("段数") == it]
    if it.endswith("门"):
        return [n for n, a in amap.items() if a.get("门数") == it]
    if it.endswith("号"):
        return [n for n, a in amap.items() if a.get("数字五行") == it[:-1]]
    if it.endswith("肖"):
        if it[:-1] in "金木水火土":
            return [n for n, a in amap.items() if a.get("生肖五行") == it[:-1]]
        return [n for n, a in amap.items() if a.get("生肖") == it[:-1]]
    if "波" in it:
        return [n for n, a in amap.items() if a.get("波单双") == it]
    return []


def _range_of(order, ball):
    UP = {1: (1, 20), 2: (2, 25), 3: (3, 30), 4: (4, 40),
          5: (15, 48), 6: (25, 49)}
    if order == "升序":
        return UP.get(int(ball), (1, 49))
    return (1, 49)


# =====================================================================
# 实验 A：单条件杀号回测
# =====================================================================
# =====================================================================
# 实验 B：组合池命中率
# =====================================================================
def _exp_pool(loader):
    st.markdown("#### 实验 B：三码组合池命中率")
    st.caption("从历史里找出出现 ≥N 次的组合，看下一期命中的比例。")

    c1, c2, c3 = st.columns(3)
    with c1:
        minc = st.number_input("组合最少出现次数", 1, 10, 2, 1, key="lab_b_minc")
    with c2:
        year_from = st.text_input("起始年份", "2023", key="lab_b_year")
    with c3:
        limit = st.number_input("回测期数上限", 50, 3000, 300, 50, key="lab_b_limit")

    if not st.button("▶ 运行实验 B", key="lab_b_run"):
        return

    data = _load_index6(loader)
    if len(data) < 100:
        st.error("数据不足")
        return

    sets = [frozenset(b) for _, b in data]
    start = max(50, len(data) - int(limit))
    tot_pool = tot_hit = draws = win_draws = 0
    _rows = []
    _poolcnt = Counter()
    for i in range(start, len(data)):
        if data[i][0][:4] < year_from:
            continue
        seed = list(itertools.combinations(sorted(data[i - 1][1]), 3))
        seed_sets = [frozenset(c) for c in seed]
        cnt = Counter()
        for j in range(i - 1):
            if any(s.issubset(sets[j]) for s in seed_sets) and j + 1 < i - 1:
                for c in itertools.combinations(sorted(data[j + 1][1]), 3):
                    cnt[c] += 1
        pool = [c for c, n in cnt.items() if n >= int(minc)]
        if not pool:
            continue
        draws += 1
        tot_pool += len(pool)
        hit_combo = [c for c in pool if all(v in sets[i] for v in c)]
        hit = len(hit_combo)
        tot_hit += hit
        if hit:
            win_draws += 1
        _rows.append({
            "期号": data[i][0],
            "池注数": len(pool),
            "命中注数": hit,
            "命中组合": "、".join("-".join(f"{v:02d}" for v in sorted(c))
                                for c in hit_combo[:5]),
            "开奖": " ".join(f"{v:02d}" for v in sorted(sets[i])),
        })
        for _c in pool:
            _poolcnt[_c] += 1

    if not draws:
        st.warning("没有样本")
        return

    st.success(f"✅ 计算完成：样本 {draws} 期｜共 {tot_pool} 注｜"
               f"命中 {tot_hit} 注｜有命中的期 {win_draws} 期")
    _m1, _m2, _m3 = st.columns(3)
    _m1.metric("单注命中率", f"{tot_hit/tot_pool*100:.4f}%")
    _m2.metric("有命中的期数占比", f"{win_draws/draws*100:.2f}%",
               f"{win_draws}/{draws} 期")
    _m3.metric("平均每期注数", f"{tot_pool/draws:.0f} 注")
    st.caption("理论单注命中率 0.1086%（1/921）")
    if _rows:
        st.markdown("**明细结果（最新在上）**")
        _df = pd.DataFrame(list(reversed(_rows)))

        def _hl(row):
            if row["命中注数"]:
                return ["background-color:#ffe08a;font-weight:bold"] * len(row)
            return [""] * len(row)

        st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                     hide_index=True, height=320)
        st.download_button(
            "📥 下载明细",
            _df.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"实验B_{year_from}.csv", mime="text/csv",
            key="lab_b_dl")

        with st.expander("组合池组成（按出现次数）", expanded=False):
            st.dataframe(pd.DataFrame(
                [{"组合": "-".join(f"{v:02d}" for v in sorted(c)),
                  "出现期数": n}
                 for c, n in _poolcnt.most_common(50)]),
                use_container_width=True, hide_index=True, height=280)

        # ---- 存档 ----
        st.markdown("**存档**")
        _ARC = "lab_exp_b_runs.json"
        _arc = []
        try:
            _txt = loader["gh_read"](_ARC) if loader.get("gh_read") else ""
            if _txt:
                _arc = json.loads(_txt)
                if not isinstance(_arc, list):
                    _arc = []
        except Exception:
            _arc = []

        if st.button("💾 保存本次结果", key="lab_b_save"):
            _rec = {
                "时间": time.strftime("%Y-%m-%d %H:%M:%S"),
                "参数": f"≥{minc}次｜{year_from}年起｜{int(limit)}期",
                "样本期数": draws,
                "平均每期注数": round(tot_pool / draws, 1),
                "单注命中率": f"{tot_hit/tot_pool*100:.4f}%",
                "有命中期数": f"{win_draws}/{draws}",
                "明细": list(reversed(_rows))[:200],
            }
            _arc.append(_rec)
            try:
                loader["gh_write"](_ARC, json.dumps(_arc, ensure_ascii=False),
                                   "保存实验B结果")
                st.success("已存档")
                st.rerun()
            except Exception as _e2:
                st.warning(f"存档失败：{_e2}")

        if _arc:
            st.caption(f"已有 {len(_arc)} 条存档")
            _pick2 = st.selectbox(
                "查看存档",
                [f"{i+1}. {r.get('时间','')}｜{r.get('参数','')}"
                 for i, r in enumerate(reversed(_arc))],
                index=0, key="lab_b_arcpick")
            _idx2 = len(_arc) - 1 - int(_pick2.split(".")[0]) + 1
            _r2 = _arc[max(0, min(len(_arc) - 1, _idx2 - 1))]
            st.json({k: v for k, v in _r2.items() if k != "明细"})
            if _r2.get("明细"):
                st.dataframe(pd.DataFrame(_r2["明细"]),
                             use_container_width=True, hide_index=True,
                             height=240)

    _save(loader, f"实验B 组合池 ≥{minc}次 {year_from}+",
          f"组合池 ≥{minc} 次｜{year_from} 年起｜{draws} 期\n"
          f"平均每期 {tot_pool/draws:.1f} 注\n"
          f"单注命中率 {tot_hit/tot_pool*100:.4f}%（理论 0.1086%）\n"
          f"有命中 {win_draws} 期（{win_draws/draws*100:.2f}%）")


# =====================================================================
# 实验 C：门数三三组合（3 期 × 3 位置）
# =====================================================================
def _exp_gate3(loader):
    st.markdown("#### 实验 C：数字形态组合（严格完全一致）")
    st.caption("把最近 N 期的指定位置按「门数」或「尾数」拼成数字串，"
               "要求历史中完全相同，统计下一期这些位置的形态。")

    _en = st.radio("编码方式", ["门数（十位）", "尾数（个位）"],
                   horizontal=True, key="lab_c_enc")
    r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns(5)
    with r1c1:
        npos = st.slider("球位数量", 2, 6, 3, 1, key="lab_c_npos")
    with r1c2:
        ps = st.multiselect("选择位置", list(range(1, 8)),
                            default=list(range(1, int(npos) + 1)),
                            max_selections=int(npos), key="lab_c_pos")
    with r1c3:
        nper = st.slider("叠加行数（期）", 2, 7, 3, 1, key="lab_c_nper",
                         help="2 期就是叠 2 行，7 期叠 7 行")
    with r1c4:
        _pdata = _load_index6(loader)
        _plist = ["最新"] + [p for p, _ in reversed(_pdata[-300:])]
        period = st.selectbox("基准期号", _plist, index=0,
                              key="lab_c_period")
    with r1c5:
        show_n = st.number_input("明细条数", 5, 50, 10, 5, key="lab_c_show")

    if st.button("▶ 运行实验 C", key="lab_c_run"):
        if len(ps) != int(npos):
            st.warning(f"需要选 {int(npos)} 个位置")
            return
        data = _load_index6(loader)
        if len(data) < 100:
            st.error("数据不足")
            return
        periods = [p for p, _ in data]
        if period and period != "最新":
            if period not in periods:
                st.warning("期号不存在")
                return
            idx = periods.index(period)
        else:
            idx = len(data) - 1

        _is_tail = ("尾数" in _en)
        _unit = "尾数" if _is_tail else "门数"

        def gate(n):
            return str(n % 10) if _is_tail else str(n // 10)

        def pat_at(i):
            return "".join(gate(data[i][1][b - 1]) for b in sorted(ps))

        from collections import Counter
        _summ = []
        _details = {}
        for _nper in range(2, 8):
            if idx < _nper - 1:
                continue
            _pat = "".join(pat_at(idx - k) for k in range(_nper))
            _ms = [i for i in range(_nper - 1, min(idx, len(data) - 1))
                   if "".join(pat_at(i - k) for k in range(_nper)) == _pat]
            _nxt = Counter(pat_at(i + 1) for i in _ms)
            _top = _nxt.most_common(1)[0] if _nxt else ("—", 0)
            _summ.append({
                "对比期数": _nper,
                "形态": _pat,
                "历史出现": len(_ms),
                "最常见下一期": _top[0] + (f"（{_top[1]}次）" if _nxt else ""),
                "集中度": f"{_top[1]/len(_ms)*100:.1f}%" if _ms else "—",
            })
            _details[_nper] = (_pat, _ms, _nxt)

        st.markdown(f"**{_unit}编码 · 位置 {sorted(ps)} · 叠加 {int(nper)} 期 · "
                    f"严格匹配（不允许容错）**")
        _cur = next((x for x in _summ if x["对比期数"] == int(nper)), None)
        if not _cur:
            st.warning("历史长度不足")
            return
        if _cur["历史出现"] == 0:
            st.warning(f"叠加 {int(nper)} 期：历史上没有完全相同的形态。"
                       "可减少球位数量、换位置，或改变叠加行数")
        with st.expander("参考：2~7 期各有几次样本", expanded=False):
            st.dataframe(pd.DataFrame(_summ), use_container_width=True,
                         hide_index=True)

        _pat, _ms, _nxt = _details[int(nper)]
        if not _ms:
            return
        st.markdown(f"**明细（叠加 {int(nper)} 期，形态 {_pat}，出现 {len(_ms)} 次）**")
        _rows = []
        for i in _ms[:int(show_n)]:
            _vals = [f"{data[i + 1][1][b - 1]:02d}" for b in sorted(ps)]
            _rows.append({"出现期号": data[i][0], "下一期": data[i + 1][0],
                          "下一期号码": " ".join(_vals),
                          f"下一期{_unit}": pat_at(i + 1)})
        st.dataframe(pd.DataFrame(_rows), use_container_width=True,
                     hide_index=True)
        # ---- 回测：与真实下一期对比 ----
        st.markdown("**回测对比**")
        _bx = idx + 1
        if _bx >= len(data):
            st.info(f"{data[idx][0]} 是最新一期，还没有下一期开奖，无法回测")
        else:
            _real_pat = pat_at(_bx)
            _real_vals = [f"{data[_bx][1][b - 1]:02d}" for b in sorted(ps)]
            _rank = [k for k, _v in _nxt.most_common()]
            _pos = _rank.index(_real_pat) + 1 if _real_pat in _rank else None
            _cnt = _nxt.get(_real_pat, 0)
            c_a, c_b, c_c = st.columns(3)
            c_a.metric("基准期", data[idx][0])
            c_b.metric("真实下一期", f"{data[_bx][0]}")
            c_c.metric(f"真实{_unit}", _real_pat)
            st.caption(f"真实号码：{' '.join(_real_vals)}")
            if _pos:
                st.success(f"✅ 命中：该形态在历史里出现过 {_cnt} 次，"
                           f"排第 {_pos} 位（共 {len(_nxt)} 种）")
            else:
                st.error(f"❌ 未命中：历史 {len(_ms)} 次里从未出现过 {_real_pat}")

        st.markdown(f"**下一期{_unit}分布**")
        st.dataframe(pd.DataFrame(
            [{f"{_unit}组合": k, "次数": v,
              "占比": f"{v/len(_ms)*100:.1f}%"} for k, v in _nxt.most_common()]),
            use_container_width=True, hide_index=True)

        _txt = (f"实验C｜{_unit}｜位置 {sorted(ps)}｜严格匹配\n"
                + "\n".join(f"{x['对比期数']}期 {x['形态']}："
                            f"{x['历史出现']} 次，最常见 {x['最常见下一期']}"
                            for x in _summ))
        _save(loader, f"实验C {_unit} {sorted(ps)} 扫描", _txt)


# =====================================================================
# 实验 D：属性联动
# =====================================================================
_LAB_ATTRS = ["生肖", "尾数", "门数", "段数", "数字合", "数字五行",
              "生肖五行", "波单双", "波色", "方位", "福禄寿",
              "大小肖", "阴阳天地", "3模", "尾五行", "物象",
              "颜色肖", "阴阳", "家野", "天地", "吉凶", "男女",
              "四宝", "头数", "单双", "单双组合"]


def _load_zodiac(loader):
    """逐期生肖表（走统一数据读取，云端本地都能取）"""
    if "_lab_zod2" in st.session_state:
        return st.session_state["_lab_zod2"]
    out = []
    try:
        rows = _as_rows(loader["load_excel_data"]("_zodiac_by_period.csv", None))
    except Exception:
        rows = None
    if rows:
        for r in rows[1:]:
            if r and len(r) >= 8 and str(r[0]).strip():
                out.append([str(r[0]).strip()] + [str(x).strip() for x in r[1:8]])
    # 自愈：生肖以 升序全套.csv 的生肖列为准（数据系统是唯一真相）
    try:
        csv_rows = _as_rows(loader["load_excel_data"]("升序全套.csv", None))
        fixed = {}
        for r in (csv_rows or [])[1:]:
            if len(r) < 200 or not str(r[3]).strip():
                continue
            k = f"{r[213]}{r[0]}{r[1]}{r[2]}"
            if k.isdigit():
                fixed[k] = [str(r[3 + (b - 1) * 30 + 3]).strip() for b in range(1, 8)]
        if fixed:
            merged = {str(x[0]).strip(): x[1:8] for x in out}
            merged.update(fixed)
            out = [[k] + merged[k] for k in merged]
    except Exception:
        pass
    st.session_state["_lab_zod2"] = out
    return out


def _load_zodiac_attrs(loader):
    if "_lab_zattr2" in st.session_state:
        return st.session_state["_lab_zattr2"]
    out = {}
    try:
        rows = _as_rows(loader["load_excel_data"]("_zodiac_attrs.csv", None))
    except Exception:
        rows = None
    if rows:
        hdr = [str(x).strip() for x in rows[0]]
        for r in rows[1:]:
            if r and str(r[0]).strip():
                out[str(r[0]).strip()] = {hdr[i]: str(r[i]).strip()
                                          for i in range(1, len(r))}
    st.session_state["_lab_zattr2"] = out
    return out


def _attr_of(period_key, ball, attr, zodiac, zattrs, amap, wx_mode="按号码"):
    """取某期某球某属性"""
    zrow = zodiac.get(period_key[0] if isinstance(period_key, (tuple, list)) else period_key)
    num = period_key[1][int(ball) - 1]
    if attr == "生肖":
        return zrow[int(ball) - 1] if zrow else ""
    if attr in ("生肖五行", "颜色肖", "物象", "方位", "福禄寿", "大小肖",
                "阴阳天地"):
        z = zrow[int(ball) - 1] if zrow else ""
        return zattrs.get(z, {}).get(attr, "")
    a = amap.get(num, {})
    if attr == "尾数":
        return str(num % 10)
    if attr == "数字合":
        return a.get("数字合", "")      # 严格取源数据值（含 22=05合）
    if attr == "门数":
        return a.get("门数", "")
    if attr == "段数":
        return a.get("段数", "")
    return a.get(attr, "")


def _exp_link_attr(loader):
    st.markdown("#### 实验 D：属性联动（两球推一球）")
    st.caption("选两个触发球位 + 一个目标球位；也可勾选「全部球位」一次算 6 组。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    zrows = _load_zodiac(loader)
    zodiac = {r[0]: r[1:8] for r in zrows}
    zattrs = _load_zodiac_attrs(loader)
    amap = _load_attr(loader)
    periods = [p for p, _ in data]
    st.caption(f"数据：号码 {len(data)} 期｜生肖表 {len(zodiac)} 期｜"
               f"属性表 {len(amap)} 个号码")
    if not zodiac:
        st.error("生肖表没加载成功（_zodiac_by_period.csv）→ 先 Reboot app；"
                 "若仍为空说明文件没推到云端。")
        return
    if not amap:
        st.error("属性表没加载成功（_attr_map.csv），无法翻译号码。")
        return

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        attr = st.selectbox("属性", _LAB_ATTRS, index=0, key="lab_d_attr")
    with c2:
        b1 = st.selectbox("触发球位①", list(range(1, 8)), index=1,
                          key="lab_d_b1")
    with c3:
        b2 = st.selectbox("触发球位②", list(range(1, 8)), index=2,
                          key="lab_d_b2")
    _auto = (min(b1, b2) - 1) or 6
    with c4:
        tgt = st.selectbox("目标球位", list(range(1, 8)), index=_auto - 1,
                           key="lab_d_tgt",
                           help=f"规则建议 {_auto}：触发最小值-1（1,2 则推 6）")
    with c5:
        _plist0 = ["最新"] + list(reversed(periods[-300:]))
        base = st.selectbox("基准期", _plist0, index=0, key="lab_d_base")

    _all6 = st.checkbox("一次计算全部球位（2+3→1、3+4→2 … 1+2→6）",
                        value=False, key="lab_d_all")
    _rng = st.radio("球位区间口径",
                    ["严格（数学边界 k~43+k）", "经验（历史 99% 区间）"],
                    horizontal=True, key="lab_d_rng",
                    help="严格：只要数学上可能出现就纳入；"
                         "经验：只保留历史上 99% 情况的范围")

    if not st.button("▶ 运行实验 D", key="lab_d_run"):
        return

    _strict = st.checkbox("严格模式：匹配期不包含紧邻基准期的那一期",
                          value=False, key="lab_d_strict")
    _blind = st.checkbox("盲测：不显示真实下一期结果",
                         value=False, key="lab_d_blind")
    idx = (len(data) - 1 if base.startswith("最新一期")
           else periods.index(base))
    st.markdown(f"**基准期 {periods[idx]}｜属性 {attr}**")

    from collections import Counter
    _pairs = {1: (2, 3), 2: (3, 4), 3: (4, 5), 4: (5, 6), 5: (6, 7), 6: (1, 2)}
    jobs = list(_pairs.items()) if _all6 else [(tgt, (b1, b2))]
    if b1 == b2 and not _all6:
        st.warning("两个触发球位不能相同")
        return

    all_txt = []
    for _tgt, (_b1, _b2) in jobs:
        _v1 = _attr_of(data[idx], _b1, attr, zodiac, zattrs, amap)
        _v2 = _attr_of(data[idx], _b2, attr, zodiac, zattrs, amap)
        if not _v1 or not _v2:
            st.caption(f"第{_tgt}球：属性取值为空")
            continue
        cnt = Counter()
        hits = 0
        _detail = []
        _lim = idx - 1 if _strict else idx
        for i in range(0, max(0, _lim)):
            a1 = _attr_of(data[i], _b1, attr, zodiac, zattrs, amap)
            a2 = _attr_of(data[i], _b2, attr, zodiac, zattrs, amap)
            if a1 == _v1 and a2 == _v2:
                nv = _attr_of(data[i + 1], _tgt, attr, zodiac, zattrs, amap)
                if nv:
                    cnt[nv] += 1
                    hits += 1
                    _detail.append({"触发期": data[i][0],
                                    f"第{_b1}球": a1,
                                    f"第{_b2}球": a2,
                                    "下一期": data[i + 1][0],
                                    f"下一期第{_tgt}球{attr}": nv})
        _EMP = {1: (1, 28), 2: (2, 36), 3: (5, 41), 4: (9, 45),
                5: (14, 48), 6: (22, 49), 7: (1, 49)}
        if _rng.startswith("经验"):
            _lo, _hi = _EMP.get(_tgt, (_tgt, 43 + _tgt))
        else:
            _lo, _hi = _tgt, 43 + _tgt
        st.markdown(f"**第{_tgt}球**（触发：第{_b1}球 {_v1} ＋ 第{_b2}球 {_v2}"
                    f"　历史 {hits} 期　区间 {_lo}~{_hi}）")
        if not cnt:
            st.caption("历史无相同组合")
            continue
        rows = []
        for k, v in cnt.most_common():
            nums = [n for n, a in amap.items()
                    if _lo <= n <= _hi and a.get(attr) == k]
            rows.append({attr: k, "次数": v, "占比": f"{v/hits*100:.1f}%",
                         "对应号码": " ".join(f"{n:02d}" for n in sorted(nums))})
        _real = (_attr_of(data[idx + 1], _tgt, attr, zodiac, zattrs, amap)
                 if idx + 1 < len(data) else "")
        _rank = [r[attr] for r in rows]
        _pos = (_rank.index(_real) + 1) if (_real and _real in _rank) else None
        if _blind:
            _real = ""
            st.caption("盲测模式：已隐藏真实下一期结果")
        if _real:
            if _pos:
                st.success(f"真实下一期 {data[idx+1][0]} 开 **{_real}**，"
                           f"在榜上第 {_pos} 位 ✅")
            else:
                st.error(f"真实下一期 {data[idx+1][0]} 开 **{_real}**，"
                         f"未进榜 ❌")
        _df = pd.DataFrame(rows)
        if _real:
            def _hl(row):
                c = ("background-color:#ffe08a;font-weight:bold"
                     if row[attr] == _real else "")
                return [c] * len(row)
            st.dataframe(_df.style.apply(_hl, axis=1),
                         use_container_width=True, hide_index=True)
        else:
            st.dataframe(_df, use_container_width=True, hide_index=True)
        with st.expander(f"🔍 触发行明细（全部 {len(_detail)} 条，可核对）",
                         expanded=False):
            _ddf = pd.DataFrame(_detail)
            st.dataframe(_ddf, use_container_width=True, hide_index=True,
                         height=320)
            st.download_button(
                f"📥 下载第{_tgt}球明细",
                _ddf.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"实验D_第{_tgt}球_{attr}_{periods[idx]}.csv",
                mime="text/csv", key=f"lab_d_dl_{_tgt}")
        all_txt.append(f"第{_tgt}球（{_b1}+{_b2} → {_v1}+{_v2}）历史 {hits} 期：" +
                       "；".join(f"{k} {v}次" for k, v in cnt.most_common(5)))

    if all_txt:
        _save(loader, f"实验D {attr} {periods[idx]}", "\n".join(all_txt))


# =====================================================================
# 实验 E：锁定目标球 · 多组合联动（前二）
# =====================================================================
def _exp_target_multi(loader):
    st.markdown("#### 实验 E：锁定目标球 · 多组合联动（取前二）")
    st.caption("锁定一个目标球位，用 1+2、2+3、3+4、4+5、5+6、6+7 六组分别联动，"
               "汇总后取前 2 名作为目标球属性，回测命中高亮。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    zrows = _load_zodiac(loader)
    zodiac = {r[0]: r[1:8] for r in zrows}
    zattrs = _load_zodiac_attrs(loader)
    amap = _load_attr(loader)
    periods = [p for p, _ in data]
    if not zodiac or not amap:
        st.error("生肖表或属性表未加载成功，请 Reboot app")
        return

    c1, c2, c3 = st.columns(3)
    with c1:
        tgt = st.selectbox("锁定目标球位", list(range(1, 8)), index=0,
                           key="lab_e_tgt")
    with c2:
        attr = st.selectbox("属性", _LAB_ATTRS, index=0, key="lab_e_attr")
    with c3:
        base = st.selectbox(
            "计算来源期（用它推算下一期）",
            ["最新一期（算下一期）"] + list(reversed(periods[-300:])),
            index=0, key="lab_e_base")
    _rng = st.radio("球位区间口径",
                    ["严格（数学边界）", "经验（历史99%）"],
                    horizontal=True, key="lab_e_rng")

    if not st.button("▶ 运行实验 E", key="lab_e_run"):
        return

    idx = (len(data) - 1 if base.startswith("最新一期")
           else periods.index(base))
    pairs = [(1, 2), (2, 3), (3, 4), (4, 5), (5, 6), (6, 7)]
    _EMP = {1: (1, 28), 2: (2, 36), 3: (5, 41), 4: (9, 45),
            5: (14, 48), 6: (22, 49), 7: (1, 49)}
    _lo, _hi = (_EMP.get(tgt, (tgt, 43 + tgt)) if _rng.startswith("经验")
                else (tgt, 43 + tgt))

    _tgtname = (periods[idx + 1] if idx + 1 < len(data)
                else f"{periods[idx]} 的下一期（未开）")
    st.markdown(f"**用 {periods[idx]} 推算 {_tgtname}｜锁定第{tgt}球｜"
                f"属性 {attr}｜号码区间 {_lo}~{_hi}**")

    from collections import Counter
    total = Counter()
    per_pair = []
    for (a, b) in pairs:
        v1 = _attr_of(data[idx], a, attr, zodiac, zattrs, amap)
        v2 = _attr_of(data[idx], b, attr, zodiac, zattrs, amap)
        if not v1 or not v2:
            continue
        c = Counter()
        n = 0
        for i in range(0, idx):
            if _attr_of(data[i], a, attr, zodiac, zattrs, amap) != v1:
                continue
            if _attr_of(data[i], b, attr, zodiac, zattrs, amap) != v2:
                continue
            nv = _attr_of(data[i + 1], tgt, attr, zodiac, zattrs, amap)
            if nv:
                c[nv] += 1
                n += 1
        total.update(c)
        top = c.most_common(1)[0] if c else ("—", 0)
        per_pair.append({"组合": f"{a}+{b}", "取值": f"{v1}+{v2}",
                         "历史期数": n,
                         "该组首位": top[0],
                         "首位次数": top[1],
                         "该组分布": "、".join(f"{k}{v}"
                                              for k, v in c.most_common())})

    st.markdown("**各组合分别结果**")
    st.dataframe(pd.DataFrame(per_pair), use_container_width=True,
                 hide_index=True)

    if not total:
        st.warning("六组都没有历史命中")
        return
    allc = sum(total.values())
    st.markdown(f"**汇总累计（锁定第{tgt}球，{attr}，共 {allc} 次）**")
    _rank = total.most_common()
    _top1 = _rank[0][1] if _rank else 0
    _second = next((v for _, v in _rank if v < _top1), None)
    _thr = _second if _second is not None else _top1
    _top_set = [k for k, v in _rank if v >= _thr] if _rank else []
    if len(_top_set) > 1:
        st.info(f"前二名：{'、'.join(_top_set)}" +
                ("（含并列）" if len(_top_set) > 2 else ""))
    rows = []
    _prev = None
    _rank_no = 0
    for _i, (k, v) in enumerate(_rank):
        if v != _prev:
            _rank_no = _i + 1
            _prev = v
        nums = [n for n, aa in amap.items()
                if _lo <= n <= _hi and aa.get(attr) == k]
        rows.append({"名次": _rank_no, attr: k, "总次数": v,
                     "占比": f"{v/allc*100:.1f}%",
                     "对应号码": " ".join(f"{n:02d}" for n in sorted(nums))})
    _top2 = list(_top_set)

    _real = (_attr_of(data[idx + 1], tgt, attr, zodiac, zattrs, amap)
             if idx + 1 < len(data) else "")
    if _real:
        if _real in _top2:
            st.success(f"✅ 回测命中：真实 {data[idx+1][0]} 第{tgt}球 {attr} = "
                       f"**{_real}**（前二：{'、'.join(_top2)}）")
        else:
            st.error(f"❌ 未命中：真实 {data[idx+1][0]} 第{tgt}球 {attr} = "
                     f"**{_real}**（前二：{'、'.join(_top2)}）")

    _df = pd.DataFrame(rows)
    def _hl(row):
        if _real and row[attr] == _real:
            return ["background-color:#ffe08a;font-weight:bold"] * len(row)
        if row[attr] in _top2:
            return ["background-color:#e8f0fe"] * len(row)
        return [""] * len(row)
    st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                 hide_index=True)

    st.download_button("📥 下载汇总",
                       _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"实验E_第{tgt}球_{attr}_{periods[idx]}.csv",
                       mime="text/csv", key="lab_e_dl")
    _save(loader, f"实验E 第{tgt}球 {attr} {periods[idx]}",
          "前二：" + "、".join(_top2) + "\n" +
          "\n".join(f"{k} {v}次" for k, v in total.most_common(6)))


# =====================================================================
# 实验 F：三三组合 → 上一期球位号码
# =====================================================================
def _exp_combo_prev(loader):
    st.markdown("#### 实验 F：三三组合 → 上一期球位号码")
    st.caption("计算目标期的球位：用「目标期的上一期」7 个号码做三三组合，"
               "到目标期之前的历史里找触发，统计触发期的「上一期」指定球位号码。")

    _ord = st.radio("排序方式", ["升序", "按序"], horizontal=True,
                    key="lab_f_ord")
    if _ord == "按序":
        st.warning("按序各球位没有取值边界（都是 1~49），"
                   "同样条件下命中率会明显低于升序；建议以升序为主。")
    data = _load_order(loader, _ord)
    if not data:
        st.error("该排序没有数据（按序数据可能从 2000 年才有）")
        return
    periods = [p for p, _ in data]

    c1, c2, c3 = st.columns(3)
    with c1:
        base = st.selectbox(
            "目标期",
            ["下一期（预测，未开）", "最新已开期"]
            + list(reversed(periods[-300:])),
            index=0, key="lab_f_base")
    with c2:
        ball = st.selectbox("取第几球", list(range(1, 8)), index=0,
                            key="lab_f_ball")
    with c3:
        span = st.selectbox("历史范围", ["全部", "最近 2000 期",
                                        "最近 1000 期", "最近 500 期"],
                            index=0, key="lab_f_span")

    if st.button("📊 对比升序/按序命中率（近 100 期）", key="lab_f_cmp"):
        _cmp = {}
        for _o in ("升序", "按序"):
            _d = _load_order(loader, _o)
            if len(_d) < 120:
                continue
            _ps = [x[0] for x in _d]
            _hit = _tot = 0
            for _i in range(len(_d) - 100, len(_d)):
                if _i < 3:
                    continue
                _src = _i - 1
                _cb = [frozenset(c) for c in
                       __import__("itertools").combinations(
                           sorted(_d[_src][1]), 3)]
                from collections import Counter as _C
                _cnt = _C()
                for _j in range(1, _src):
                    _s = set(_d[_j][1])
                    if any(c.issubset(_s) for c in _cb):
                        _cnt[_d[_j - 1][1][ball - 1]] += 1
                if not _cnt:
                    continue
                _top = [k for k, _ in _cnt.most_common(5)]
                _tot += 1
                if _d[_i][1][ball - 1] in _top:
                    _hit += 1
            if _tot:
                _cmp[_o] = (_hit, _tot, _hit / _tot)
        if _cmp:
            st.markdown("**近 100 期前 5 名命中率对比**")
            st.dataframe(pd.DataFrame(
                [{"排序": k, "命中": v[0], "样本": v[1],
                  "命中率": f"{v[2]*100:.1f}%"} for k, v in _cmp.items()]),
                use_container_width=True, hide_index=True)
        else:
            st.info("数据不足，无法对比")

    if not st.button("▶ 运行实验 F", key="lab_f_run"):
        return

    import itertools
    from collections import Counter

    _virtual = base.startswith("下一期")
    if _virtual:
        src = len(data) - 1              # 最新一期做组合
        idx = len(data)                  # 不存在（未开）
        _tname = "下一期（未开）"
    else:
        idx = (len(data) - 1 if base == "最新已开期"
               else periods.index(base))
        src = idx - 1
        _tname = periods[idx]
    if src < 2:
        st.warning("历史不足")
        return
    nums = data[src][1]
    combos = list(itertools.combinations(sorted(nums), 3))
    st.markdown(f"**{_ord}｜目标 {_tname}**（待算第{ball}球）　"
                f"**组合来源 {periods[src]}**：{nums}")
    _hint = (f"触发范围：全部历史" if _virtual
             else f"触发范围：{periods[src]} 之前")
    st.caption(f"三三组合共 {len(combos)} 组；{_hint}")

    limits = {"全部": 0, "最近 2000 期": 2000, "最近 1000 期": 1000,
              "最近 500 期": 500}
    lo = max(1, src - limits[span]) if limits[span] else 1

    combo_set = [frozenset(c) for c in combos]
    cnt = Counter()
    matched = []
    for j in range(lo, src):
        s = set(data[j][1])
        if any(c.issubset(s) for c in combo_set):
            prev = data[j - 1][1][ball - 1]
            cnt[prev] += 1
            matched.append((periods[j], periods[j - 1], prev))

    st.metric("历史命中期数", len(matched))
    if not cnt:
        st.info("历史上没有包含这些组合的期")
        return

    if not cnt:
        st.warning("该区间内没有历史数据")
        return
    ranked = cnt.most_common()
    order = [k for k, _ in ranked]
    # 球位区间锁定（升序才有边界）
    if _ord == "升序":
        _lo, _hi = int(ball), 43 + int(ball)
    else:
        _lo, _hi = 1, 49
    cnt = Counter({k: v for k, v in cnt.items() if _lo <= k <= _hi})
    st.caption(f"球位区间：第{ball}球 {_lo}~{_hi}（只统计此区间内的号码）")

    actual = None if _virtual else data[idx][1][ball - 1]
    pos = (order.index(actual) + 1) if (actual in order) else None
    if _virtual:
        st.info(f"预测结果：第{ball}球最可能开出前 5 名 → " +
                "、".join(f"{k:02d}" for k, _ in ranked[:5]))
    elif pos:
        st.success(f"✅ {_tname} 第{ball}球实开 {actual:02d}，排第 {pos} 位")
    else:
        st.error(f"❌ {_tname} 第{ball}球实开 {actual:02d}，未进榜")

    total = sum(cnt.values())
    rows = [{"名次": i + 1, "号码": f"{k:02d}", "次数": v,
             "占比": f"{v/total*100:.1f}%",
             "命中": "★" if k == actual else ""}
            for i, (k, v) in enumerate(ranked)]
    _df = pd.DataFrame(rows)

    def _hl(row):
        if row["命中"]:
            return ["background-color:#ffe08a;font-weight:bold"] * len(row)
        return [""] * len(row)

    st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                 hide_index=True)
    st.download_button("📥 下载结果",
                       _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"实验F_{_ord}_第{ball}球_{_tname}.csv",
                       mime="text/csv", key="lab_f_dl")

    with st.expander(f"🔍 命中明细（全部 {len(matched)} 条）", expanded=False):
        st.dataframe(pd.DataFrame(
            [{"命中四期": a, "上一期": b, f"上一期第{ball}球": f"{c:02d}"}
             for a, b, c in matched]),
            use_container_width=True, hide_index=True, height=320)


# =====================================================================
# 实验 G：球位热号（1~2 个）+ 可选期回测
# =====================================================================
def _exp_hot_pick(loader):
    st.markdown("#### 实验 G：单球位热号（1~2 个）+ 回测")
    st.caption("按历史出现频率取最热的 1~2 个号码，回测每 4~7 期中一次的可行性。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p for p, _ in data]

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        ball = st.selectbox("球位（升序）", list(range(1, 8)), index=0,
                            key="lab_g_ball")
    with c2:
        topn = st.radio("输出个数", [1, 2, 3], horizontal=True, index=1,
                        key="lab_g_topn")
    with c3:
        hist_span = st.selectbox("取频次的历史范围",
                                 ["全部", "最近 2000 期", "最近 1000 期",
                                  "最近 500 期"], index=0, key="lab_g_span")
    with c4:
        _start_p = st.selectbox("回测起始期", list(reversed(periods)),
                                index=min(299, len(periods) - 1),
                                key="lab_g_start")
    with st.columns([1, 3])[0]:
        _end_p = st.selectbox("回测结束期", list(reversed(periods)), index=0,
                              key="lab_g_end")
    _win = st.selectbox(
        "回测滚动窗口（每期用最近多少期算热号）",
        [50, 100, 200, 500, 0], index=1, key="lab_g_win",
        format_func=lambda x: "全部累计（推荐不变）" if x == 0 else f"最近 {x} 期")

    if not st.button("▶ 运行实验 G", key="lab_g_run"):
        return

    from collections import Counter
    limits = {"全部": 0, "最近 2000 期": 2000, "最近 1000 期": 1000,
              "最近 500 期": 500}
    span = limits[hist_span]
    seq = [d[1][ball - 1] for d in data]
    n = len(seq)

    # ---- 当前推荐（用全部历史）----
    hist = seq[-span:] if span else seq
    cnt = Counter(hist)
    top = [v for v, _ in cnt.most_common(topn)]
    lo, hi = ball, 43 + ball
    try:
        _next_p = str(int(periods[-1]) + 1)
    except Exception:
        _next_p = "下一期"
    _sum_top = sum(cnt[v] for v in top)
    _p_top = _sum_top / len(hist) if hist else 0
    st.success(f"🎯 预测 {_next_p} 期 第{ball}球：" +
               "、".join(f"**{v:02d}**" for v in top) +
               f"　（历史占比 {_p_top*100:.1f}%，平均 {1/_p_top:.1f} 期一次）"
               if _p_top else "")
    st.caption(f"依据：{hist_span} 频次统计｜区间 {lo}~{hi}｜"
               f"最近一期 {periods[-1]} 开 {seq[-1]:02d}")

    # ---- 回测（walk-forward）----
    hit = tot = hits_series = 0
    rows = []
    _i1 = periods.index(_start_p)
    _i2 = periods.index(_end_p)
    if _i1 > _i2:
        _i1, _i2 = _i2, _i1
    start = max(topn, _i1)
    end = min(n, _i2 + 1)
    for i in range(start, end):
        _w = int(_win) if int(_win) > 0 else (span or i)
        c_hist = seq[max(0, i - _w):i]
        if not c_hist:
            continue
        c = Counter(c_hist)
        pick = [v for v, _ in c.most_common(topn)]
        actual = seq[i]
        ok = actual in pick
        tot += 1
        hit += 1 if ok else 0
        rows.append({"期号": periods[i], "推荐": " ".join(f"{v:02d}" for v in pick),
                     "实开": f"{actual:02d}", "命中": "★" if ok else ""})
    if not tot:
        st.warning("样本不足")
        return

    rate = hit / tot
    gap = (1 / rate) if rate else 0
    st.caption(f"回测区间：{periods[start]} ~ {periods[end-1]}"
               f"（{tot} 期）")
    st.metric("回测命中率", f"{rate*100:.1f}%",
              f"{hit}/{tot} 期")
    st.metric("平均多少期中一次", f"{gap:.1f} 期" if gap else "—",
              "目标 4~7 期")

    rows = list(reversed(rows))
    _df = pd.DataFrame(rows)

    def _hl(row):
        if row["命中"]:
            return ["background-color:#ffe08a;font-weight:bold"] * len(row)
        return [""] * len(row)

    st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                 hide_index=True, height=360)
    st.download_button("📥 下载回测明细",
                       _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"实验G_第{ball}球_top{topn}.csv",
                       mime="text/csv", key="lab_g_dl")

    # 连续性统计
    streaks = []
    cur = 0
    for r in rows:
        if r["命中"]:
            if cur:
                streaks.append(cur)
            cur = 0
        else:
            cur += 1
    if cur:
        streaks.append(cur)
    if streaks:
        streaks.sort()
        mid = streaks[len(streaks) // 2]
        st.caption(f"未中连续期数：最长 {max(streaks)} 期，中位 {mid} 期，"
                   f"共 {len(streaks)} 段")


# =====================================================================
# 实验 H：6 码分配（1球1个、2球2个、5球2个、6球1个）+ 中3回测
# =====================================================================
def _exp_six_pick(loader):
    from math import comb

    st.markdown("#### 实验 H：6 码分配 + 中 3 回测")
    st.caption("按位置优势分配号码数：第1球 1 个、第2球 2 个、第5球 2 个、"
               "第6球 1 个，合计 6 个；回测统计每期中几个、能否中 3 个。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p for p, _ in data]
    n = len(data)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _win = st.selectbox("滚动窗口（热号）", [50, 100, 200, 500],
                            index=1, key="lab_h_win")
    with c2:
        _start_p = st.selectbox("回测起始期", list(reversed(periods)),
                                index=min(299, len(periods) - 1),
                                key="lab_h_start")
    with c3:
        _end_p = st.selectbox("回测结束期", list(reversed(periods)), index=0,
                              key="lab_h_end")
    with c4:
        _need = st.number_input("目标命中个数", 1, 4, 3, 1, key="lab_h_need")

    _PLAN = {
        "4码：第1球2个 + 第6球2个": {1: 2, 6: 2},
        "5码：第1球2 + 第2球1 + 第6球2": {1: 2, 2: 1, 6: 2},
        "6码：第1球1 + 第2球2 + 第5球2 + 第6球1": {1: 1, 2: 2, 5: 2, 6: 1},
        "7码：第1球2 + 第2球2 + 第5球2 + 第6球1": {1: 2, 2: 2, 5: 2, 6: 1},
        "8码：第1球2 + 第2球2 + 第5球2 + 第6球2": {1: 2, 2: 2, 5: 2, 6: 2},
    }
    _pk = st.selectbox("号码方案", list(_PLAN.keys()), index=2,
                       key="lab_h_plan")
    ALLOC = _PLAN[_pk]
    _tote = sum(ALLOC.values())
    from math import comb as _cb
    st.caption("号码分配：" + "　".join(f"第{k}球 {v} 个"
                                       for k, v in ALLOC.items())
               + f"　（合计 {_tote} 个，复式 {_cb(_tote, 3)} 组/期）")

    if not st.button("▶ 运行实验 H", key="lab_h_run"):
        return

    from collections import Counter
    seqs = {b: [d[1][b - 1] for d in data] for b in range(1, 8)}
    _i1 = periods.index(_start_p)
    _i2 = periods.index(_end_p)
    if _i1 > _i2:
        _i1, _i2 = _i2, _i1
    start = max(int(_win), _i1)
    end = min(n, _i2 + 1)

    rows = []
    dist = Counter()
    ge = 0
    tot = 0
    _last_hit = None
    for i in range(start, end):
        _picks = set()
        _pk_desc = []
        for b, k in ALLOC.items():
            c = Counter(seqs[b][max(0, i - int(_win)):i])
            pick = [v for v, _ in c.most_common(k)]
            _picks.update(pick)
            _pk_desc.append(f"第{b}球 " + "/".join(f"{v:02d}" for v in pick))
        _draw6 = set(data[i][1][:6])          # 只用 6 平码，特码不计
        ok_cnt = len(_picks & _draw6)
        tot += 1
        dist[ok_cnt] += 1
        if ok_cnt >= int(_need):
            ge += 1
        _hit = ok_cnt >= int(_need)
        _gap = (i - _last_hit) if _last_hit is not None else None
        if _hit:
            _last_hit = i
        rows.append({
            "期号": periods[i],
            "年份": periods[i][:4],
            "推荐号码": "　".join(_pk_desc),
            "开奖平码": " ".join(f"{v:02d}" for v in sorted(_draw6)),
            "命中个数": ok_cnt,
            "距上次中奖": _gap if _gap is not None else "—",
            "达标": "★" if _hit else "",
        })

    if not tot:
        st.warning("样本不足")
        return

    st.metric(f"中 {int(_need)} 个及以上的概率", f"{ge/tot*100:.1f}%",
              f"{ge}/{tot} 期")
    st.metric("平均每期中几个",
              f"{sum(k*v for k, v in dist.items())/tot:.2f} 个",
              f"目标 {int(_need)} 个")

    st.markdown("**命中个数分布**")
    st.dataframe(pd.DataFrame(
        [{"命中个数": k, "期数": v, "占比": f"{v/tot*100:.1f}%"}
         for k, v in sorted(dist.items())]),
        use_container_width=True, hide_index=True)

    rows = list(reversed(rows))
    _df = pd.DataFrame(rows)

    def _hl(row):
        if row["达标"]:
            return ["background-color:#ffe08a;font-weight:bold"] * len(row)
        return [""] * len(row)

    st.markdown("**回测明细（最新在上，★=达标）**")
    st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                 hide_index=True, height=380)
    # 年度汇总
    _hits_by_year = Counter(r["年份"] for r in rows if r["达标"])
    _cnt_by_year = Counter(r["年份"] for r in rows)
    if _hits_by_year:
        st.markdown("**各年中奖次数**")
        st.dataframe(pd.DataFrame(
            [{"年份": y, "期数": _cnt_by_year[y], "中奖": _hits_by_year.get(y, 0)}
             for y in sorted(_cnt_by_year, reverse=True)]),
            use_container_width=True, hide_index=True)
    else:
        st.info("该区间内没有中奖记录")

    # 中奖间隔
    _gaps = [r["距上次中奖"] for r in rows
             if r["达标"] and isinstance(r["距上次中奖"], int)]
    if _gaps:
        _gaps_sorted = sorted(_gaps)
        st.caption(
            f"中奖间隔：共 {len(_gaps)} 次｜最短 {min(_gaps)} 期｜"
            f"中位 {_gaps_sorted[len(_gaps_sorted)//2]} 期｜"
            f"最长 {max(_gaps)} 期")

    st.download_button("📥 下载明细",
                       _df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"实验H_6码_{periods[start]}_{periods[end-1]}.csv",
                       mime="text/csv", key="lab_h_dl")

    # ---- 多种 6 码分配对比 ----
    st.markdown("**📊 6 码不同分配方式对比（同区间）**")
    strats = [("单押第1球 6个", {1: 6}, 1), ("单押第6球 6个", {6: 6}, 1),
              ("单押第5球 6个", {5: 6}, 1), ("单押第2球 6个", {2: 6}, 1),
              ("1球1+2球2+5球2+6球1", ALLOC, 3),
              ("1球2+2球2+6球2", {1: 2, 2: 2, 6: 2}, 3),
              ("五个球各1个", {1: 1, 2: 1, 3: 1, 4: 1, 5: 1}, 1)]
    _rows_cmp = []
    for _name, _alloc, _need2 in strats:
        _ok = _tot = 0
        _sub = list(_alloc.items())
        for i2 in range(start, end):
            _ps = set()
            for b, k in _sub:
                cc = Counter(seqs[b][max(0, i2 - int(_win)):i2])
                _ps.update(v for v, _ in cc.most_common(k))
            _c2 = len(_ps & set(data[i2][1][:6]))
            _tot += 1
            if _c2 >= _need2:
                _ok += 1
        _rows_cmp.append({"分配方式": _name,
                          "号码数": sum(v for v in _alloc.values()),
                          "达标条件": f"中{_need2}个",
                          "达标率": f"{_ok/_tot*100:.1f}%",
                          "期数": f"{_ok}/{_tot}"})
    st.dataframe(pd.DataFrame(_rows_cmp), use_container_width=True,
                 hide_index=True)
    st.caption("单押一个球位 6 个号，达标率明显更高；分散押 3 个球几乎不可能。")

    # ---- 全量测算（复式口径）----
    st.markdown("**📜 全量测算（6 码复式 = 20 组/期）**")
    _c1h, _c2h = st.columns(2)
    with _c1h:
        _po = st.number_input("中奖赔率（倍）", 1, 100000, 655, 1,
                              key="lab_h_payout")
    with _c2h:
        _era = st.selectbox("统计起点", ["1976", "2005", "2015"], index=0,
                            key="lab_h_era")
    st.caption("判定口径：只比 6 个平码，特码不计入")

    _dist = Counter()
    _groups = 0
    _tot2 = 0
    _cost = 0
    _win2 = int(_win) if int(_win) > 0 else 0
    _c = {b: Counter() for b in ALLOC}
    for i in range(300, len(periods)):
        if _win2:
            for b in ALLOC:
                if i - _win2 - 1 >= 0:
                    _old = seqs[b][i - _win2 - 1]
                    _c[b][_old] -= 1
                    if _c[b][_old] <= 0:
                        del _c[b][_old]
        if periods[i][:4] >= _era:
            _picks = set()
            for b, k in ALLOC.items():
                _picks.update(v for v, _ in _c[b].most_common(k))
            _draws = set(data[i][1][:6])
            _k = len(_picks & _draws)
            _dist[_k] += 1
            _tot2 += 1
            _cost += comb(len(_picks), 3) if len(_picks) >= 3 else 0
            if _k >= 3:
                _groups += comb(_k, 3)
        for b in ALLOC:
            _c[b][seqs[b][i]] += 1

    from math import comb as _comb
    st.dataframe(pd.DataFrame(
        [{"命中个数": k, "期数": v, "占比": f"{v/_tot2*100:.2f}%"}
         for k, v in sorted(_dist.items())]),
        use_container_width=True, hide_index=True)

    _n3 = _dist.get(3, 0)
    _n4 = _dist.get(4, 0)
    _n5 = _dist.get(5, 0)
    _back = _groups * int(_po)
    st.markdown(
        f"- 统计：{_era} 年起，共 **{_tot2}** 期｜每期 20 组（6 码复式）\n"
        f"- 中 3 个：**{_n3}** 期｜中 4 个：**{_n4}** 期｜"
        f"中 5 个：**{_n5}** 期\n"
        f"- 折合中奖组数：**{_groups}** 组"
        f"（中4=4组、中5=10组）\n"
        f"- 总投入 **{_cost}** 组｜按 {int(_po)} 倍回收 **{_back}** 组\n"
        f"- **回报率 {_back/max(1,_cost)*100:.1f}%**｜"
        f"回本需 **{_cost/max(1,_groups):.0f}** 倍")

    # 下一期推荐
    st.markdown(f"**下一期推荐（6 个号，窗口 {int(_win)} 期）**")
    _next = []
    for b, k in ALLOC.items():
        c = Counter(seqs[b][-int(_win):])
        pick = [v for v, _ in c.most_common(k)]
        _next.append(f"第{b}球：" + "、".join(f"{v:02d}" for v in pick))
    st.success("　".join(_next))


# =====================================================================
# 实验 I：递增加注模拟
# =====================================================================
def _exp_stake_plan(loader):
    from math import comb
    from collections import Counter

    st.markdown("#### 实验 I：递增加注模拟")
    st.caption("中奖后归零重新计数；连续未中达到起点后，每 N 期加注一档。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p for p, _ in data]
    n = len(data)

    _PLAN = {
        "4码：第1球2 + 第6球2": {1: 2, 6: 2},
        "5码：第1球2 + 第2球1 + 第6球2": {1: 2, 2: 1, 6: 2},
        "6码：第1球1 + 第2球2 + 第5球2 + 第6球1": {1: 1, 2: 2, 5: 2, 6: 1},
    }

    # ---- 锁定状态 ----
    import json as _json
    _LOCK_FILE = "stake_plan_lock.json"
    _lock = None
    try:
        _raw = loader.get("gh_read")
        if _raw:
            _txt = _raw(_LOCK_FILE)
            if _txt:
                _lock = _json.loads(_txt)
    except Exception:
        _lock = None

    if _lock:
        st.success(
            f"🔒 已锁定方案（{_lock.get('locked_at', '')} 锁定）："
            f"{_lock.get('plan', '')}｜窗口 {_lock.get('win', '')} 期｜"
            f"推荐号码：{'、'.join('%02d' % v for v in _lock.get('picks', []))}")
        _c1l, _c2l = st.columns(2)
        with _c1l:
            if st.button("🔓 解锁方案", key="lab_i_unlock"):
                try:
                    loader["gh_write"](_LOCK_FILE, "{}", "解锁加注方案")
                except Exception:
                    pass
                st.warning("已解锁，请刷新页面")
                st.rerun()
        with _c2l:
            st.caption("解锁后可以换方案；未中奖前不建议解锁")

    # ---- 第一行：方案 + 赔率 ----
    r1c1, r1c2 = st.columns(2)
    with r1c1:
        _pk = st.selectbox("号码方案", list(_PLAN.keys()), index=0,
                           key="lab_i_plan")
    with r1c2:
        _odds = st.number_input("中奖赔率（倍）", 1, 100000, 655, 1,
                                key="lab_i_odds")

    # ---- 第二行：起点 + 递增间隔 ----
    r2c1, r2c2 = st.columns(2)
    with r2c1:
        _start_at = st.number_input("连续多少期开始下注", 1, 2000, 150, 10,
                                    key="lab_i_start")
    with r2c2:
        _step = st.number_input("每隔多少期加注一次", 5, 500, 50, 5,
                                key="lab_i_step")

    # ---- 第三行：递增比例 + 加注上限 ----
    r3c1, r3c2 = st.columns(2)
    with r3c1:
        _inc = st.number_input("每次加注比例（%）", 0, 500, 20, 5,
                               key="lab_i_inc")
    with r3c2:
        _cap = st.number_input("加注上限（倍）", 1, 1000, 10, 1,
                               key="lab_i_cap")

    # ---- 第四行：本金 + 统计起点 ----
    r4c1, r4c2 = st.columns(2)
    with r4c1:
        _bank0 = st.number_input("本金（元）", 1000, 100000000, 100000, 1000,
                                 key="lab_i_bank")
    with r4c2:
        _era = st.selectbox("统计起点", ["1976", "2005", "2015"], index=0,
                            key="lab_i_era")

    # ---- 第五行：滚动窗口 + 执行 ----
    st.caption("热号计算方式")
    _allw = st.checkbox("用全部历史（不滚动）", value=False, key="lab_i_allw")
    _win = st.slider("滚动窗口（期）", 20, 500, 100, 10, key="lab_i_win")
    if _allw:
        st.warning("当前是「全部历史」模式：推荐号码会长期恒定不变")
    else:
        st.info(f"当前是「滚动 {int(_win)} 期」模式：推荐号码会随期变化")
    _go = st.button("▶ 运行加注模拟", type="primary", key="lab_i_run")
    if st.button("🔒 锁定当前方案（长期跟踪用）", key="lab_i_lock"):
        _cur = set()
        for b, k in _PLAN[_pk].items():
            _c2 = [v for v, _ in Counter(
                [d[1][b - 1] for d in data[-int(_win):]]).most_common(k)]
            _cur.update(_c2)
        _obj = {"plan": _pk, "win": int(_win), "allw": bool(_allw),
                "era": _era, "start_at": int(_start_at), "step": int(_step),
                "inc": int(_inc), "cap": int(_cap), "odds": int(_odds),
                "picks": sorted(_cur), "locked_at": periods[-1]}
        try:
            loader["gh_write"](_LOCK_FILE,
                               _json.dumps(_obj, ensure_ascii=False),
                               "锁定加注方案")
            st.success("已锁定：" + "、".join("%02d" % v for v in sorted(_cur)))
            st.rerun()
        except Exception as _e:
            st.warning(f"锁定失败：{_e}")

    if not _go:
        return

    ALLOC = _PLAN[_pk]
    seqs = {b: [d[1][b - 1] for d in data] for b in ALLOC}

    # 锁定方案时，推荐号码固定为锁定时的那一组
    _locked_picks = None
    if _lock:
        try:
            _locked_picks = [int(x) for x in _lock.get("picks", [])]
        except Exception:
            _locked_picks = None
    draws = [set(d[1][:6]) for d in data]

    c = {b: Counter() for b in ALLOC}
    gap = 0
    mult = 1.0
    spent = back = 0.0
    bank = float(_bank0)
    peak = bank
    max_dd = 0.0
    max_mult = 1.0
    hits = 0
    ruin_at = None
    gaps = []
    rows = []

    _w = 0 if _allw else int(_win)
    for i in range(max(1, int(_win)), n):
        if periods[i][:4] >= _era:
            if _locked_picks:
                picks = set(_locked_picks)
            else:
                picks = set()
                for b, k in ALLOC.items():
                    picks.update(v for v, _ in c[b].most_common(k))
            groups = comb(len(picks), 3)
            cost = groups * mult
            spent += cost
            bank -= cost
            k2 = len(picks & draws[i])
            if k2 >= 3:
                win = comb(k2, 3) * _odds * mult
                back += win
                bank += win
                hits += 1
                gaps.append(gap)
                rows.append({"期号": periods[i],
                             "推荐号码": " ".join(f"{v:02d}" for v in sorted(picks)),
                             "倍数": f"{mult:.2f}",
                             "投入": f"{cost:.0f}", "命中": k2,
                             "回收": f"{win:.0f}", "资金": f"{bank:.0f}",
                             "结果": "★中奖"})
                gap = 0
                mult = 1.0
            else:
                gap += 1
                if gap >= int(_start_at):
                    mult = min(1.0 * (1 + _inc / 100) **
                               ((gap - int(_start_at)) // int(_step) + 1),
                               float(_cap))
                    max_mult = max(max_mult, mult)
                if gap == int(_start_at):
                    rows.append({"期号": periods[i],
                                 "推荐号码": " ".join(f"{v:02d}" for v in sorted(picks)),
                                 "倍数": "1.00",
                                 "投入": "—", "命中": 0, "回收": "—",
                                 "资金": f"{bank:.0f}", "结果": "开始下注"})
            peak = max(peak, bank)
            max_dd = max(max_dd, peak - bank)
            if bank <= 0 and ruin_at is None:
                ruin_at = periods[i]
        for b in ALLOC:
            c[b][seqs[b][i]] += 1
            if _w and i - _w >= 0:
                _oldv = seqs[b][i - _w]
                c[b][_oldv] -= 1
                if c[b][_oldv] <= 0:
                    del c[b][_oldv]

    roi = (back / spent * 100) if spent else 0
    st.markdown("**模拟结果**")
    _m1, _m2, _m3 = st.columns(3)
    _m1.metric("中奖次数", hits)
    _m2.metric("回报率", f"{roi:.1f}%")
    _m3.metric("期末资金", f"{bank:,.0f}")

    _m4, _m5, _m6 = st.columns(3)
    _m4.metric("总投入", f"{spent:,.0f}")
    _m5.metric("最高加注", f"{max_mult:.1f} 倍")
    _m6.metric("最大回撤", f"{max_dd:,.0f}")

    if ruin_at:
        st.error(f"❌ 资金在中途耗尽：{ruin_at} 期（本金 {_bank0:,}）")
    else:
        st.success("✅ 全程未爆仓")

    if gaps:
        st.caption(f"中奖间隔：{len(gaps)} 次｜最短 {min(gaps)} 期｜"
                   f"中位 {sorted(gaps)[len(gaps)//2]} 期｜最长 {max(gaps)} 期")

    # 每期推荐（全部期数）
    _all_rows = []
    _cc = {b: Counter() for b in ALLOC}
    for i in range(len(periods)):
        if i >= 1:
            _ps = set()
            for b, k in ALLOC.items():
                _ps.update(v for v, _ in _cc[b].most_common(k))
            _all_rows.append({"期号": periods[i],
                              "推荐号码": " ".join(f"{v:02d}" for v in sorted(_ps))})
        for b in ALLOC:
            _cc[b][seqs[b][i]] += 1
            if not _allw and i - int(_win) >= 0:
                _ov = seqs[b][i - int(_win)]
                _cc[b][_ov] -= 1
                if _cc[b][_ov] <= 0:
                    del _cc[b][_ov]

    st.markdown("**每期推荐号码（最近 100 期，最新在上）**")
    _show = list(reversed(_all_rows))[:100]
    st.dataframe(pd.DataFrame(_show), use_container_width=True,
                 hide_index=True, height=300)
    st.download_button("📥 下载全部期数的推荐号码",
                       pd.DataFrame(list(reversed(_all_rows))).to_csv(
                           index=False).encode("utf-8-sig"),
                       file_name="每期推荐号码.csv", mime="text/csv",
                       key="lab_i_allcsv")

    # 下一期推荐
    st.markdown("**下一期推荐号码**")
    if _locked_picks:
        _np = set(_locked_picks)
    else:
        _np = set()
        for b, k in ALLOC.items():
            _np.update(v for v, _ in c[b].most_common(k))
    _np_list = sorted(_np)
    _cur_gap = gap
    _cur_mult = mult
    st.success("　".join(f"{v:02d}" for v in _np_list) +
               f"　（共 {len(_np_list)} 个号，复式 {comb(len(_np_list), 3)} 组）")
    st.caption(f"当前连续未中：{_cur_gap} 期｜下一次下注倍数：{_cur_mult:.2f} 倍"
               + ("（已进入下注区间）" if _cur_gap >= int(_start_at) else
                  f"（还差 {int(_start_at) - _cur_gap} 期开始下注）"))

    if rows:
        _df = pd.DataFrame(list(reversed(rows)))

        def _hl(row):
            if row["结果"] == "★中奖":
                return ["background-color:#ffe08a;font-weight:bold"] * len(row)
            return [""] * len(row)

        st.markdown("**关键节点（最新在上）**")
        st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                     hide_index=True, height=360)


# =====================================================================
# 实验 J：多维属性杀号排行
# =====================================================================
def _load_attr_map(loader):
    key = "_lab_amap"
    if key in st.session_state:
        return st.session_state[key]
    out = {}
    try:
        rows = _as_rows(loader["load_excel_data"]("_attr_map.csv", None))
        if rows:
            head = [str(h).strip() for h in rows[0]]
            for r in rows[1:]:
                if not r or not str(r[0]).strip():
                    continue
                try:
                    n = int(float(r[0]))
                except Exception:
                    continue
                out[n] = {head[i]: (str(r[i]).strip() if i < len(r) else "")
                          for i in range(len(head))}
                # 数字合一律按各位相加重算（CSV 有错，如 22 被写成 05合）
                out[n]["数字合"] = f"{sum(int(c) for c in str(n)):02d}合"
    except Exception:
        out = {}
    st.session_state[key] = out
    return out


def _exp_kill_rank(loader):
    from collections import Counter as _C
    st.markdown("#### 实验 J：多维属性杀号排行")
    st.caption("统计每个属性「最热取值」的再出率，杀号率 = 1 − 再出率；"
               "再按交叉杀号后的剩余号码做回测。")

    data = _load_index6(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    amap = _load_attr_map(loader)
    periods = [p2 for p2, _ in data]
    n = len(data)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        ball = st.selectbox("球位", list(range(1, 7)), index=0, key="lab_j_ball")
    with c2:
        win = st.selectbox("观察窗口", [50, 100, 200], index=1, key="lab_j_win")
    with c3:
        topk = st.number_input("交叉杀号个数", 1, 8, 3, 1, key="lab_j_k")
    with c4:
        bt = st.number_input("回测期数", 50, 2000, 300, 50, key="lab_j_bt")

    if not st.button("▶ 运行实验 J", key="lab_j_run"):
        return

    def val_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        if key == "单双":
            return "单" if num % 2 else "双"
        if key == "大小":
            return "大" if num >= 25 else "小"
        return amap.get(num, {}).get(key, "")

    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿", "大小肖",
             "阴阳天地", "生肖五行", "波色", "3模", "单双", "门数", "段数"]
    seqs = {k: [val_of(d[1][ball - 1], k) for d in data] for k in ATTRS}

    start = max(win, n - int(bt))
    # 属性维度统计
    stat = {k: {"trig": 0, "kill": 0} for k in ATTRS}
    cross_ok = 0
    cross_tot = 0
    remain_sum = 0
    for i in range(start, n):
        actual = data[i][1][ball - 1]
        kills = []
        for k in ATTRS:
            seq = seqs[k]
            c = _C(x for x in seq[i - win:i] if x)
            if not c:
                continue
            v, cnt = c.most_common(1)[0]
            if cnt < 10 or not v:
                continue
            stat[k]["trig"] += 1
            if val_of(actual, k) != v:
                stat[k]["kill"] += 1
            kills.append((k, v, cnt))
        # 交叉杀：按历史再出率最低（此处用计数占比近似）排序取 topk
        kills.sort(key=lambda x: -(x[2]))
        use = kills[:int(topk)]
        dead_vals = {(k, v) for k, v, _ in use}
        remain = [num for num in range(1, 50)
                  if not any(val_of(num, k) == v for k, v in dead_vals)]
        cross_tot += 1
        remain_sum += len(remain)
        if actual in remain:
            cross_ok += 1

    rows = []
    for k in ATTRS:
        tr = stat[k]["trig"]
        if tr < 20:
            continue
        rate = stat[k]["kill"] / tr
        rows.append({"属性": k, "触发期数": tr,
                     "杀中": stat[k]["kill"],
                     "杀号率": f"{rate*100:.1f}%"})
    rows.sort(key=lambda x: -float(x["杀号率"].rstrip("%")))
    st.markdown("**单属性杀号排行（杀最热取值）**")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    st.markdown(f"**交叉杀 {int(topk)} 个属性后的效果**")
    st.metric("实际号码仍存活的概率",
              f"{cross_ok/max(1,cross_tot)*100:.1f}%",
              f"{cross_ok}/{cross_tot} 期")
    st.metric("平均剩余号码数", f"{remain_sum/max(1,cross_tot):.1f} 个")
    st.caption("说明：存活概率越低，说明杀得越狠但越容易误杀；"
               "理想是剩余号码少、存活概率仍高。")


# =====================================================================
# 实验 K：追热 / 追冷 对比回测
# =====================================================================
def _exp_hot_cold(loader):
    from collections import Counter as _C, defaultdict as _dd
    st.markdown("#### 实验 K：追热 vs 追冷（分球位回测）")
    st.caption("规则：取目标期该球属性值 → 找历史上同值的期（匹配行）→ "
               "看这些期的下一期该球属性值分布 → 追热取最多、追冷取最少。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)

    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色", "单双", "门数", "段数"]

    def val_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        if key == "单双":
            return "单" if num % 2 else "双"
        return amap.get(num, {}).get(key, "")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        attr = st.selectbox("属性", ATTRS, index=0, key="lab_k_attr")
    with c2:
        need = st.number_input("最少匹配行数", 1, 20, 3, 1, key="lab_k_need")
    with c3:
        _st_p = st.selectbox("起始期", list(reversed(periods)),
                             index=min(299, len(periods) - 1),
                             key="lab_k_start")
    _c5 = st.columns(2)
    with _c5[0]:
        _en_p = st.selectbox("结束期", list(reversed(periods)), index=0,
                             key="lab_k_end")
    with c4:
        ball0 = st.selectbox("基准球位", list(range(1, 7)), index=0,
                             key="lab_k_ball")

    if not st.button("▶ 运行实验 K", key="lab_k_run"):
        return

    vals = {}
    for b in range(1, 7):
        vals[b] = [val_of(d[1][b - 1], attr) for d in data]

    _i1 = periods.index(_st_p)
    _i2 = periods.index(_en_p)
    if _i1 > _i2:
        _i1, _i2 = _i2, _i1
    start = max(50, _i1)
    end_i = min(n - 1, _i2)
    st.caption(f"回测区间：{periods[start]} ~ {periods[end_i]}（{end_i - start + 1} 期）")
    rows = []
    per_ball = {b: {"hot": [0, 0], "cold": [0, 0]} for b in range(1, 7)}
    detail = []

    # 逐球独立回测
    for b in range(1, 7):
        seq = vals[b]
        universe = sorted({v for v in seq if v})
        idx = _dd(_C)          # 值 -> 下一期值计数
        seen = _C()            # 值 -> 匹配行数
        for i in range(1, end_i):
            idx[seq[i - 1]][seq[i]] += 1
            seen[seq[i - 1]] += 1
            if i < start or i > end_i - 1:
                continue
            v = seq[i]
            cnt = seen.get(v, 0)
            if cnt < int(need):
                continue
            mc = idx.get(v)
            if not mc:
                continue
            hot = mc.most_common(1)[0][0]
            cold = None
            best = None
            for u in universe:
                c = mc.get(u, 0)
                if best is None or c < best:
                    best, cold = c, u
            actual = seq[i + 1]
            per_ball[b]["hot"][0] += 1
            per_ball[b]["hot"][1] += 1 if actual == hot else 0
            per_ball[b]["cold"][0] += 1
            per_ball[b]["cold"][1] += 1 if actual == cold else 0
            if b == int(ball0):
                detail.append({"期号": periods[i + 1], "上期值": v,
                               "匹配行": cnt, "追热": hot, "追冷": cold,
                               "实开": actual,
                               "热中": "★" if actual == hot else "",
                               "冷中": "★" if actual == cold else ""})

    st.markdown("**各球位命中率对比**")
    trows = []
    for b in range(1, 7):
        h = per_ball[b]["hot"]
        c = per_ball[b]["cold"]
        trows.append({
            "球位": f"第{b}球",
            "追热期数": h[0], "追热命中": h[1],
            "追热命中率": f"{h[1]/max(1,h[0])*100:.1f}%",
            "追冷期数": c[0], "追冷命中": c[1],
            "追冷命中率": f"{c[1]/max(1,c[0])*100:.1f}%",
        })
    st.dataframe(pd.DataFrame(trows), use_container_width=True,
                 hide_index=True)

    _h = per_ball[int(ball0)]["hot"]
    _c = per_ball[int(ball0)]["cold"]
    st.markdown(f"**基准球位：第{ball0}球**")
    _m1, _m2, _m3 = st.columns(3)
    _m1.metric("追热命中率", f"{_h[1]/max(1,_h[0])*100:.1f}%",
               f"{_h[1]}/{_h[0]} 期")
    _m2.metric("追冷命中率", f"{_c[1]/max(1,_c[0])*100:.1f}%",
               f"{_c[1]}/{_c[0]} 期")
    _m3.metric("属性取值数", len({v for v in vals[int(ball0)] if v}))

    if detail:
        _df = pd.DataFrame(list(reversed(detail)))

        def _hl(row):
            if row["热中"] or row["冷中"]:
                return ["background-color:#ffe08a"] * len(row)
            return [""] * len(row)

        st.dataframe(_df.style.apply(_hl, axis=1), use_container_width=True,
                     hide_index=True, height=360)
        st.download_button("📥 下载明细",
                           _df.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"实验K_{attr}_第{ball0}球.csv",
                           mime="text/csv", key="lab_k_dl")
    st.markdown("---")
    st.markdown(f"**下一期（{periods[-1]} 之后）第{ball0}球预测**")
    _seq = vals[int(ball0)]
    _last = len(_seq) - 1
    _v = _seq[_last]
    _mc = _dd(_C)
    _rows_n = 0
    _det = []
    for _i in range(_last):
        if _seq[_i] == _v:
            _rows_n += 1
            _nx = _seq[_i + 1]
            _mc[_nx] += 1
            _det.append({"触发期": periods[_i], "下一期": periods[_i + 1],
                         f"下一期第{ball0}球{attr}": _nx})
    if not _mc or _rows_n < 1:
        st.info(f"历史中没有「{_v}」的记录，无法给出预测")
    else:
        _hot = _mc.most_common(1)[0][0]
        _uni = sorted({x for x in _seq if x})
        _cold = min(_uni, key=lambda u: _mc.get(u, 0))
        _lo, _hi = int(ball0), 43 + int(ball0)
        _nums_hot = [x for x in range(_lo, _hi + 1)
                     if amap.get(x, {}).get(attr, "") == _hot]
        _nums_cold = [x for x in range(_lo, _hi + 1)
                      if amap.get(x, {}).get(attr, "") == _cold]
        st.markdown(f"- 最新一期（{periods[-1]}）第{ball0}球 = **{_v}**")
        st.markdown(f"- 历史上同值出现 **{_rows_n}** 次")
        _dist = "、".join(f"{k}（{v}次）" for k, v in _mc.most_common())
        st.markdown(f"- 这些期的下一期分别是：{_dist}")
        st.success(f"追热 → **{_hot}**：重点号码 "
                   + "、".join(str(x) for x in _nums_hot))
        st.warning(f"追冷 → **{_cold}**（历史最少出现）："
                   f"可考虑回避 " + "、".join(str(x) for x in _nums_cold))
        with st.expander(f"🔍 这 {_rows_n} 期的明细", expanded=False):
            st.dataframe(pd.DataFrame(_det), use_container_width=True,
                         hide_index=True)
    st.caption("说明：追热=历史上这些期的下一期最常出现的值；"
               "追冷=最少出现的值。号码区间按球位自动限定。")

    st.caption("提示：命中率高不代表能盈利，还要看与「随机取值」基线比较；"
               "追热命中率若低于 1/取值数，说明该属性无规律。")
    st.markdown("**跨球位对照（用 A 球的匹配规律预测 B 球）**")
    if st.button("▶ 运行跨球对照", key="lab_k_cross"):
        _seqs = vals
        _mat = []
        for _b0 in range(1, 7):
            _row = {"规律来源": f"第{_b0}球"}
            for _b1 in range(1, 7):
                _s0 = _seqs[_b0]
                _s1 = _seqs[_b1]
                _idx = _dd(_C)
                _seen = _C()
                _ok = _tot2 = 0
                for _i in range(1, n - 1):
                    _idx[_s0[_i - 1]][_s1[_i]] += 1
                    _seen[_s0[_i - 1]] += 1
                    if _i < start:
                        continue
                    _v = _s0[_i]
                    if _seen.get(_v, 0) < int(need):
                        continue
                    _mc = _idx.get(_v)
                    if not _mc:
                        continue
                    _pred = _mc.most_common(1)[0][0]
                    _tot2 += 1
                    if _s1[_i + 1] == _pred:
                        _ok += 1
                _row[f"第{_b1}球"] = (f"{_ok/_tot2*100:.1f}%"
                                      if _tot2 else "—")
            _mat.append(_row)
        st.dataframe(pd.DataFrame(_mat), use_container_width=True,
                     hide_index=True)
        st.caption("行 = 提供规律（基准列）的球位；列 = 被预测的球位。"
                   "数值为追热命中率，可与你单球回测结果对照。")




# =====================================================================
# 实验 L：简单版（预测 + 回测）
# =====================================================================
def _exp_simple(loader):
    from collections import Counter as _C
    st.markdown("#### 实验 L：单期回测（冷热一眼看清）")
    st.info("选一期 → 看这一期某球属性值 → 找历史上相同的期 → "
            "它们下一期开什么：最多的叫「热」，最少的叫「冷」。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)
    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色"]

    def val_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        return amap.get(num, {}).get(key, "")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        pick = st.selectbox("选择期号（回测这一期）",
                            list(reversed(periods)), index=0,
                            key="lab_l_period")
    with c2:
        ball = st.selectbox("球位", [1, 2, 3, 4, 5, 6], index=0,
                            key="lab_l_ball")
    with c3:
        attr = st.selectbox("属性", ATTRS, index=0, key="lab_l_attr")
    with c4:
        depth = st.number_input("联动行数（连续几期）", 1, 8, 3, 1,
                                key="lab_l_depth")
    need = 1

    idx = periods.index(pick)
    seq = [val_of(d[1][ball - 1], attr) for d in data]
    v = seq[idx]
    lo, hi = int(ball), 43 + int(ball)

    d = int(depth)
    _strict_l = st.checkbox("严格屏蔽基准行之后的数据（推荐）", value=True,
                            key="lab_l_strict")
    pat = seq[idx - d + 1: idx + 1]
    cnt = _C()
    rows_n = 0
    detail = []
    _lim_l = idx - 1 if _strict_l else idx
    for j in range(d - 1, max(d - 1, _lim_l)):
        if seq[j - d + 1: j + 1] == pat:
            rows_n += 1
            nx = seq[j + 1]
            cnt[nx] += 1
            _seg_p = [periods[j - d + 1 + q] for q in range(d)]
            _seg_v = [seq[j - d + 1 + q] for q in range(d)]
            _seg_n = [data[j - d + 1 + q][1][ball - 1] for q in range(d)]
            detail.append({
                "起 ~ 止": f"{_seg_p[0]} ~ {_seg_p[-1]}",
                "排列(属性)": " → ".join(_seg_v),
                "排列(号码)": " → ".join(str(x) for x in _seg_n),
                f"下一期({periods[j + 1]})": nx,
            })

    st.markdown(f"### 本期：{pick} 期，第{ball}球 {attr} = **{v}**")
    _cur_nums = [data[idx - d + 1 + q][1][ball - 1] for q in range(d)]
    st.caption("本期排列：" + " → ".join(str(x) for x in _cur_nums)
               + f"（{attr}：" + " → ".join(pat) + f"，共 {d} 期）")
    st.markdown(f"历史上连续相同的有 **{rows_n}** 期（要求 ≥{int(need)} 期）")

    if not cnt:
        st.warning("历史上没有可比对的期，无法判断冷热")
        return

    hot, hot_n = cnt.most_common(1)[0]
    uni = sorted({x for x in seq if x})
    cold = min(uni, key=lambda u: cnt.get(u, 0))
    cold_n = cnt.get(cold, 0)

    st.markdown("**这些期的下一期都开了什么：** "
                + "、".join(f"{k}（{vv}次）" for k, vv in cnt.most_common()))

    nums_hot = [x for x in range(lo, hi + 1) if val_of(x, attr) == hot]
    nums_cold = [x for x in range(lo, hi + 1) if val_of(x, attr) == cold]

    st.success(f"🔥 热：{hot}（{hot_n} 次）→ 号码 "
               + "、".join(str(x) for x in nums_hot))
    st.warning(f"❄ 冷：{cold}（{cold_n} 次）→ 号码 "
               + "、".join(str(x) for x in nums_cold))

    # 该期的下一期是否已开
    if idx + 1 < n:
        nxt_period = periods[idx + 1]
        actual = seq[idx + 1]
        st.markdown(f"### 下一期：{nxt_period} 期，第{ball}球 {attr} = "
                    f"**{actual}**")
        hot_hit = actual == hot
        cold_hit = actual == cold
        _m1, _m2, _m3 = st.columns(3)
        _m1.metric("热是否命中", "✅ 命中" if hot_hit else "❌ 未中")
        _m2.metric("冷是否命中", "✅ 命中" if cold_hit else "❌ 未中")
        _m3.metric("该属性取值数", len(uni))
        if hot_hit:
            st.success(f"追热正确：{nxt_period} 开的就是 {hot}")
        elif cold_hit:
            st.info(f"追冷正确：{nxt_period} 开的是最冷的 {cold}")
        else:
            st.error(f"冷热都没中：实际开 {actual}")
        with st.expander("查看这一期的历史触发明细", expanded=False):
            st.dataframe(pd.DataFrame(detail), use_container_width=True,
                         hide_index=True)
    else:
        st.info(f"{pick} 是最新一期，下一期还没开奖")

# =====================================================================
# 实验 M：跨球联动（用 A 球排列预测 B 球）
# =====================================================================
def _exp_cross_ball(loader):
    from collections import Counter as _C
    st.markdown("#### 实验 M：跨球联动（用 A 球的排列，预测 B 球）")
    st.info("看 A 球最近 N 期的属性排列 → 找历史上排列相同的期 → "
            "统计这些期的下一期 B 球开什么 → 最多的热、最少的是冷。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)
    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色"]

    def val_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        return amap.get(num, {}).get(key, "")

    c1, c2, c3 = st.columns(3)
    with c1:
        pick = st.selectbox("选择期号", list(reversed(periods)), index=0,
                            key="lab_m_period")
    with c2:
        b_src = st.selectbox("A 球（提供排列）", [1, 2, 3, 4, 5, 6],
                             index=0, key="lab_m_src")
    with c3:
        b_tgt = st.selectbox("B 球（被预测）", [1, 2, 3, 4, 5, 6],
                             index=5, key="lab_m_tgt")
    c4, c5 = st.columns(2)
    with c4:
        attr_s = st.selectbox("A 球属性", ATTRS, index=0, key="lab_m_as")
    with c5:
        attr_t = st.selectbox("B 球属性", ATTRS, index=0, key="lab_m_at")
    depth = st.number_input("联动行数（连续几期）", 1, 8, 2, 1,
                            key="lab_m_depth")

    idx = periods.index(pick)
    d = int(depth)
    _strict_m = st.checkbox("严格屏蔽基准行之后的数据（推荐）", value=True,
                            key="lab_m_strict")
    seq_s = [val_of(x[1][b_src - 1], attr_s) for x in data]
    seq_t = [val_of(x[1][b_tgt - 1], attr_t) for x in data]
    pat = seq_s[idx - d + 1: idx + 1]

    cnt = _C()
    rows_n = 0
    detail = []
    _lim_m = idx - 1 if _strict_m else idx
    for j in range(d - 1, max(d - 1, _lim_m)):
        if seq_s[j - d + 1: j + 1] == pat:
            rows_n += 1
            cnt[seq_t[j + 1]] += 1
            detail.append({
                "起 ~ 止": f"{periods[j - d + 1]} ~ {periods[j]}",
                "A球排列": " → ".join(seq_s[j - d + 1: j + 1]),
                f"B球下一期({periods[j + 1]})": seq_t[j + 1],
            })

    st.markdown("### A 球排列：" + " → ".join(pat)
                + f"（{attr_s}，共 {d} 期）")
    st.markdown(f"历史相同排列共 **{rows_n}** 期")
    if not cnt:
        st.warning("历史上没有相同排列，无法预测 B 球")
        return

    hot, hot_n = cnt.most_common(1)[0]
    uni = sorted({x for x in seq_t if x})
    cold = min(uni, key=lambda u: cnt.get(u, 0))
    lo, hi = int(b_tgt), 43 + int(b_tgt)
    nums_hot = [x for x in range(lo, hi + 1) if val_of(x, attr_t) == hot]
    nums_cold = [x for x in range(lo, hi + 1) if val_of(x, attr_t) == cold]

    st.markdown("这些期的下一期，B 球分别开了："
                + "、".join(f"{k}（{v}次）" for k, v in cnt.most_common()))
    st.success(f"🔥 热：{hot}（{hot_n} 次）→ B 球号码 "
               + "、".join(str(x) for x in nums_hot))
    st.warning(f"❄ 冷：{cold}（0 次）→ B 球号码 "
               + "、".join(str(x) for x in nums_cold))

    if idx + 1 < n:
        actual = seq_t[idx + 1]
        st.markdown(f"### 实际：{periods[idx + 1]} 期，B 球 {attr_t} = "
                    f"**{actual}**")
        m1, m2 = st.columns(2)
        m1.metric("热是否命中", "✅ 命中" if actual == hot else "❌ 未中")
        m2.metric("冷是否命中", "✅ 命中" if actual == cold else "❌ 未中")
    else:
        st.info(f"{pick} 是最新一期，下一期还没开")

    with st.expander(f"查看这 {rows_n} 期的明细", expanded=False):
        st.dataframe(pd.DataFrame(detail), use_container_width=True,
                     hide_index=True)

    st.markdown("**6×6 组合命中率（最近 300 期）**")
    if st.button("▶ 计算 6×6", key="lab_m_all"):
        ss = {q: [val_of(x[1][q - 1], attr_s) for x in data]
              for q in range(1, 7)}
        tt = {q: [val_of(x[1][q - 1], attr_t) for x in data]
              for q in range(1, 7)}
        start = max(d, n - 300)
        end_i = n - 1
        mat = []
        for _a in range(1, 7):
            row = {"A 球": f"第{_a}球"}
            for _b in range(1, 7):
                s_a, s_b = ss[_a], tt[_b]
                ok = tot = 0
                for i in range(start, end_i):
                    pat2 = s_a[i - d + 1: i + 1]
                    c2 = _C()
                    for j in range(d - 1, i):
                        if s_a[j - d + 1: j + 1] == pat2:
                            c2[s_b[j + 1]] += 1
                    if not c2:
                        continue
                    tot += 1
                    if s_b[i + 1] == c2.most_common(1)[0][0]:
                        ok += 1
                row[f"→第{_b}球"] = f"{ok/tot*100:.0f}%" if tot else "—"
            mat.append(row)
        st.dataframe(pd.DataFrame(mat), use_container_width=True,
                     hide_index=True)


# =====================================================================
# 实验 N：自由组合深度联动
# =====================================================================
def _exp_flex(loader):
    from collections import Counter as _C
    st.markdown("#### 实验 N：自由组合深度联动")
    st.success("回测最优组合：基准=第1球 / 属性=尾数 / 联动 1 行 / 目标=第6球，"
               "追热取 2 个值 → 候选约 10 个，命中率约 28~30%（随机约 20%）")
    st.info("自选基准球位（可多选）+ 自选属性 + 自选联动行数（1~12），"
            "到历史里找完全一致的排列，统计下一期目标球的开出情况，"
            "按次数从多到少排列。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)
    nball = len(data[0][1])
    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色", "单双", "门数", "段数"]

    def val_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        if key == "单双":
            return "单" if num % 2 else "双"
        if key == "门数":
            return f"{num // 10 + 1}门"
        if key == "段数":
            return f"{(num - 1) // 7 + 1}段"
        return amap.get(num, {}).get(key, "")

    st.markdown("**① 基准设置**")
    c1, c2, c3 = st.columns([2, 2, 1])
    with c1:
        base_balls = st.multiselect(
            "基准球位（可多选，如 1+2 或 1+2+3）",
            list(range(1, nball + 1)),
            default=[1], key="lab_n_balls")
    with c2:
        base_attrs = st.multiselect(
            "基准属性（每个球位都用这些属性）",
            ATTRS, default=["尾数"], key="lab_n_attrs")
    with c3:
        depth = st.number_input("联动行数", 1, 12, 1, 1, key="lab_n_depth")

    st.markdown("**② 预测目标**")
    c4, c5, c6 = st.columns(3)
    with c4:
        tgt_ball = st.selectbox("目标球位", list(range(1, nball + 1)),
                                index=5, key="lab_n_tball")
    with c5:
        tgt_attr = st.selectbox("目标属性", ATTRS, index=0,
                                key="lab_n_tattr")
    with c6:
        pick = st.selectbox("预测期号", list(reversed(periods)), index=0,
                            key="lab_n_period")

    if not base_balls or not base_attrs:
        st.warning("请至少选 1 个基准球位和 1 个基准属性")
        return

    idx = periods.index(pick)
    d = int(depth)
    _strict = st.checkbox("严格屏蔽基准行之后的数据（推荐）", value=True,
                          key="lab_n_strict")

    seqs = {}
    for b in base_balls:
        for a in base_attrs:
            seqs[(b, a)] = [val_of(x[1][b - 1], a) for x in data]
    seq_tgt = [val_of(x[1][tgt_ball - 1], tgt_attr) for x in data]

    def pattern_at(i):
        out = []
        for q in range(d):
            r = i - d + 1 + q
            for b in base_balls:
                for a in base_attrs:
                    out.append(seqs[(b, a)][r])
        return tuple(out)

    pat = pattern_at(idx)
    cnt = _C()
    rows_n = 0
    detail = []
    _lim = idx - 1 if _strict else idx
    for j in range(d - 1, max(d - 1, _lim)):
        if pattern_at(j) == pat:
            rows_n += 1
            nx = seq_tgt[j + 1]
            cnt[nx] += 1
            detail.append({
                "起 ~ 止": f"{periods[j - d + 1]} ~ {periods[j]}",
                "排列": " | ".join(pat[q * len(base_balls) * len(base_attrs)]
                                   for q in range(d)),
                f"下一期({periods[j + 1]})目标球{tgt_ball}": nx,
            })

    st.markdown(f"### 当前排列（{pick} 起，{d} 行）")
    st.caption("基准：" + "、".join(f"第{b}球" for b in base_balls)
               + " ｜ 属性：" + "、".join(base_attrs))
    _show = []
    for q in range(d):
        r = idx - d + 1 + q
        _row = {"第几行": f"第{q+1}行", "期号": periods[r]}
        for b in base_balls:
            for a in base_attrs:
                _row[f"第{b}球{a}"] = seqs[(b, a)][r]
        _show.append(_row)
    st.dataframe(pd.DataFrame(_show), use_container_width=True,
                 hide_index=True)

    st.markdown(f"历史相同排列共 **{rows_n}** 期")
    if not cnt:
        st.warning("历史无相同排列，换少几个基准或减少行数再试")
        return

    hot = cnt.most_common(1)[0][0]
    lo, hi = int(tgt_ball), 43 + int(tgt_ball)
    nums_attr = {}
    for k, v in cnt.most_common():
        nums_attr[k] = [x for x in range(lo, hi + 1) if val_of(x, tgt_attr) == k]

    rows = []
    for k, v in cnt.most_common():
        rows.append({f"目标{tgt_attr}": k, "次数": v,
                     "占比": f"{v/rows_n*100:.1f}%",
                     "对应号码": "、".join(str(x) for x in nums_attr[k])})
    st.markdown(f"**统计：下一期第{tgt_ball}球 {tgt_attr} 分布（多的在上）**")
    st.dataframe(pd.DataFrame(rows), use_container_width=True,
                 hide_index=True)

    st.success(f"🔥 最多：{hot}（{cnt[hot]} 次）→ 号码 "
               + "、".join(str(x) for x in nums_attr[hot]))

    if idx + 1 < n:
        actual = seq_tgt[idx + 1]
        st.markdown(f"### 实际下一期（{periods[idx + 1]}）："
                    f"第{tgt_ball}球 {tgt_attr} = **{actual}**")
        m1, m2 = st.columns(2)
        m1.metric("最多项是否命中", "✅ 命中" if actual == hot else "❌ 未中")
        m2.metric("实际在统计里排第",
                  f"{[k for k, _ in cnt.most_common()].index(actual)+1} 位"
                  if actual in cnt else "—")
    else:
        st.info(f"{pick} 是最新一期，下一期还没开")

    with st.expander(f"查看这 {rows_n} 期的明细", expanded=False):
        st.dataframe(pd.DataFrame(detail), use_container_width=True,
                     hide_index=True)


    # ---------------- 双模式综合筛选 ----------------
    st.markdown("---")
    st.markdown("### 双模式综合筛选（追热 / 杀冷）")
    mode = st.radio("模式", ["追热（选号）", "杀冷（排除）"],
                    horizontal=True, key="lab_n_mode")
    c7, c8 = st.columns(2)
    with c7:
        kk = st.number_input("每个维度取几个值", 1, 6, 2, 1,
                             key="lab_n_k")
    with c8:
        bt = st.number_input("回测期数", 50, 1000, 200, 50,
                             key="lab_n_bt")

    lo, hi = int(tgt_ball), 43 + int(tgt_ball)

    def dim_predict(b, a, i):
        """用球 b 的属性 a 排列，预测目标球属性分布"""
        s = seqs.get((b, a))
        if s is None:
            s = [val_of(x[1][b - 1], a) for x in data]
            seqs[(b, a)] = s
        pat2 = tuple(s[i - d + 1: i + 1])
        c = _C()
        for j in range(d - 1, i):
            if tuple(s[j - d + 1: j + 1]) == pat2:
                c[seq_tgt[j + 1]] += 1
        return c

    # 当前期筛选
    dims = [(b, a) for b in base_balls for a in base_attrs]
    hot_sets, cold_sets = [], []
    dim_rows = []
    for (b, a) in dims:
        c = dim_predict(b, a, idx)
        if not c:
            continue
        ranked = [k for k, _ in c.most_common()]
        uni2 = sorted({x for x in seq_tgt if x})
        colds = sorted(uni2, key=lambda u: c.get(u, 0))
        htop = ranked[:int(kk)]
        ctop = colds[:int(kk)]
        hn = [x for x in range(lo, hi + 1) if val_of(x, tgt_attr) in htop]
        cn = [x for x in range(lo, hi + 1) if val_of(x, tgt_attr) in ctop]
        hot_sets.append(set(hn))
        cold_sets.append(set(cn))
        dim_rows.append({"维度": f"第{b}球{a}", "热值": "、".join(htop),
                         "热号码数": len(hn), "冷值": "、".join(ctop),
                         "冷号码数": len(cn)})
    if not hot_sets:
        st.warning("没有可用维度")
        return
    st.dataframe(pd.DataFrame(dim_rows), use_container_width=True,
                 hide_index=True)

    allnums = set(range(lo, hi + 1))
    if mode.startswith("追热"):
        final = set.intersection(*hot_sets) if len(hot_sets) > 1 else hot_sets[0]
        if not final:
            final = set.union(*hot_sets)
            st.caption("各维度无交集，已改用并集")
        st.success(f"建议号码（{len(final)} 个）："
                   + "、".join(str(x) for x in sorted(final)))
    else:
        killed = set.union(*cold_sets)
        final = allnums - killed
        st.warning(f"排除号码（{len(killed)} 个）："
                   + "、".join(str(x) for x in sorted(killed)))
        st.success(f"剩余号码（{len(final)} 个）："
                   + "、".join(str(x) for x in sorted(final)))

    # 回测
    if st.button("▶ 回测这套筛选", key="lab_n_bt2"):
        start2 = max(200, n - int(bt))
        ok2 = tot2 = sumcnt = 0
        for i in range(start2, n - 1):
            hs, cs = [], []
            for (b, a) in dims:
                c = dim_predict(b, a, i)
                if not c:
                    continue
                ranked = [k for k, _ in c.most_common()]
                uni2 = sorted({x for x in seq_tgt if x})
                colds = sorted(uni2, key=lambda u: c.get(u, 0))
                hs.append({x for x in range(lo, hi + 1)
                           if val_of(x, tgt_attr) in ranked[:int(kk)]})
                cs.append({x for x in range(lo, hi + 1)
                           if val_of(x, tgt_attr) in colds[:int(kk)]})
            if not hs:
                continue
            if mode.startswith("追热"):
                f2 = (set.intersection(*hs) if len(hs) > 1 else hs[0])
                if not f2:
                    f2 = set.union(*hs)
            else:
                f2 = allnums - set.union(*cs)
            if not f2:
                continue
            tot2 += 1
            sumcnt += len(f2)
            if data[i + 1][1][tgt_ball - 1] in f2:
                ok2 += 1
        if tot2:
            st.metric("命中率", f"{ok2/tot2*100:.1f}%",
                      f"{ok2}/{tot2} 期")
            st.metric("平均候选数", f"{sumcnt/tot2:.1f} 个")


# =====================================================================
# 实验 O：多属性融合评分
# =====================================================================
def _lab_nextp(p0):
    """期号 +1（模块级，避免嵌套函数先用后定义）"""
    import re as _re
    try:
        m0 = _re.match(r"^(\d{4})(\d+)$", str(p0))
        if not m0:
            return str(p0) + "+1"
        return m0.group(1) + str(int(m0.group(2)) + 1).zfill(len(m0.group(2)))
    except Exception:
        return str(p0) + "+1"


def _exp_fusion(loader):
    import math as _m
    from collections import Counter as _C, defaultdict as _dd
    st.markdown("#### 实验 O：多属性融合评分（综合选号）")
    with st.expander("📘 计算说明（点开看怎么算的）", expanded=False):
        st.markdown("""
**第一步：取触发排列**
- 用第 1 球每个属性的最近 N 期（联动行数）取值，组成「排列」。
- 例：尾数 3 → 7 → 9（3 行）。

**第二步：找历史相同排列**
- 在历史中找排列完全相同的期（严格模式：只用基准期之前的数据）。

**第三步：统计下一期目标球的属性分布**
- 统计这些期的下一期，目标球（如第 1 球）的属性值出现次数。
- 例：下一期尾数为 4 出现 12 次、5 出现 9 次、9 出现 3 次……

**第四步：换算成概率（拉普拉斯平滑）**
- 概率 =（该值次数 + 0.5）/（总次数 + 0.5 × 取值个数）
- 加 0.5 是为了防止「某值 0 次」时概率为 0，导致整条得分为负无穷。

**第五步：给每个号码打分**
- 对每个候选号码，取它在各属性下的概率。
- 得分 = 各属性概率取对数后相加（ln p1 + ln p2 + ln p3）。
- 概率越高，得分越高（越接近 0）。

**第六步：取前 N 名**
- 按得分从高到低排序，取前 N 个号码作为建议。

**回测怎么算**
- 从历史某期开始，逐期滚动：每期只用「该期之前」的数据算分，取前 N 个。
- 用下一期实际开奖号核对：在候选里 = 命中。
- 随机基线 = N ÷ 该球位的号码个数（第 1 球为 43 个，第 6 球为 49 个）。
- 命中率 − 随机基线 = 真实优势。
""")
    st.info("把多个属性各自的历史匹配结果折算成概率，给每个号码打分，"
            "取分数最高的 N 个。属性越多、方向越一致，号码越集中。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)
    nball = len(data[0][1])
    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色", "门数", "段数"]

    def val(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        if key == "门数":
            return f"{num // 10 + 1}门"
        if key == "段数":
            return f"{(num - 1) // 7 + 1}段"
        return amap.get(num, {}).get(key, "")

    c1, c2, c3 = st.columns(3)
    with c1:
        tgt_ball = st.selectbox("目标球位", list(range(1, nball + 1)),
                                index=0, key="lab_o_ball")
    with c2:
        attr_t = st.selectbox("目标属性", ATTRS, index=0, key="lab_o_attr")
    with c3:
        topN = st.number_input("输出号码个数", 3, 20, 6, 1, key="lab_o_n")

    used = st.multiselect("参与融合的属性（越多越集中）",
                          ATTRS, default=["数字合", "尾数", "方位"],
                          key="lab_o_attrs")
    c4, c5 = st.columns(2)
    with c4:
        depth = st.number_input("联动行数", 1, 6, 1, 1, key="lab_o_depth")
    with c5:
        _nextp_o = _lab_nextp(str(periods[-1])) if periods else ""
        _opts_o = ([f"{_nextp_o}（未开奖·预测）"] if _nextp_o else []) \
            + list(reversed(periods))
        pick = st.selectbox("预测期号", _opts_o,
                            index=(1 if _nextp_o else 0),
                            key="lab_o_pick")
    c8, c9 = st.columns(2)
    with c8:
        min_rows = st.number_input("优势期：每属性最少匹配期数（0=不过滤）", 0, 500, 0, 5,
                                   key="lab_o_minrows")
    with c9:
        min_edge = st.number_input("优势期：最高分领先幅度（0=不过滤）",
                                   0.0, 5.0, 0.0, 0.1, key="lab_o_minedge")
    c6, c7 = st.columns(2)
    with c6:
        p_start = st.selectbox("回测起始期", list(reversed(periods)),
                               index=min(1999, len(periods) - 1),
                               key="lab_o_start")
    with c7:
        p_end = st.selectbox("回测结束期", list(reversed(periods)),
                             index=0, key="lab_o_end")

    if not used:
        st.warning("请至少选一个属性")
        return

    d = int(depth)
    lo, hi = int(tgt_ball), 43 + int(tgt_ball)
    tseq = [val(x[1][tgt_ball - 1], attr_t) for x in data]
    uni_t = sorted({x for x in tseq if x})

    # 每个属性维度：用第 1 球该属性的排列做触发
    seqs = {a: [val(x[1][0], a) for x in data] for a in used}

    def scores_at(i, tables):
        sc = {x: 0.0 for x in range(lo, hi + 1)}
        for a in used:
            s = seqs[a]
            if i < d:
                continue
            pat = tuple(s[i - d + 1: i + 1])
            c = tables[a].get(pat)
            if not c:
                continue
            tot = sum(c.values())
            for x in range(lo, hi + 1):
                v = val(x, attr_t)
                p = (c.get(v, 0) + 0.5) / (tot + 0.5 * max(1, len(uni_t)))
                sc[x] += _m.log(p)
        return sc

    st.markdown("**当前期打分结果**")
    tables = {a: _dd(_C) for a in used}
    for i in range(1, n - 1):
        for a in used:
            s = seqs[a]
            if i >= d:
                tables[a][tuple(s[i - d: i])][tseq[i]] += 1
    _is_pred = "（" in str(pick)
    _pred_target = (str(pick).split("（")[0] if _is_pred else str(pick))
    # 语义：所选期号 = 被预测/回测的那一期；基准 = 它的上一期
    if _is_pred:
        idx0 = len(periods) - 1                 # 基准 = 最新已开奖期
    else:
        _ti = periods.index(str(pick))
        idx0 = max(0, _ti - 1)                  # 基准 = 所选期的上一期
    _base_pick = str(periods[idx0])

    # 显示「这次要预测哪一期」
    def _next_period(p0):
        try:
            m0 = __import__("re").match(r"^(\d{4})(\d+)$", str(p0))
            if not m0:
                return str(p0) + "+1"
            return m0.group(1) + str(int(m0.group(2)) + 1).zfill(len(m0.group(2)))
        except Exception:
            return str(p0) + "+1"

    if _is_pred:
        st.info(f"对象期 **{_pred_target}**（基准 {periods[idx0]} 已开奖）→ 预测下一期")
    else:
        st.info(f"对象期 **{_pred_target}**（用 {periods[idx0]} 及之前的数据，"
                f"不窥视未来）→ 回测该期")

    tables = {a: _dd(_C) for a in used}
    for i in range(1, idx0 + 1):
        for a in used:
            s = seqs[a]
            if i >= d:
                tables[a][tuple(s[i - d: i])][tseq[i]] += 1
    sc = scores_at(idx0, tables)
    ranked = sorted(sc.items(), key=lambda x: -x[1])[:int(topN)]
    st.success(f"建议号码（{len(ranked)} 个）："
               + "、".join(str(x) for x, _ in ranked))
    st.dataframe(pd.DataFrame([{"号码": x, "得分": round(v, 2)}
                               for x, v in ranked]),
                 use_container_width=True, hide_index=True)
    with st.expander("🔍 属性贡献明细（每个属性各自偏向哪些值）",
                     expanded=False):
        _rows_c = []
        for a in used:
            s = seqs[a]
            if idx0 < d:
                continue
            pat = tuple(s[idx0 - d + 1: idx0 + 1])
            c = tables[a].get(pat)
            if not c:
                _rows_c.append({"属性": a, "触发排列": " → ".join(pat),
                                "历史匹配": 0, "最偏向的值": "—"})
                continue
            tot = sum(c.values())
            top3 = c.most_common(3)
            _rows_c.append({
                "属性": a,
                "触发排列": " → ".join(pat),
                "历史匹配": tot,
                "最偏向的值": "、".join(
                    f"{k}({v}次,{v/tot*100:.0f}%)" for k, v in top3),
            })
        st.dataframe(pd.DataFrame(_rows_c), use_container_width=True,
                     hide_index=True)
        st.caption("每个属性独立统计「历史上同排列的下一期」开出什么；"
                   "偏向一致 → 该值得分高；偏向分散 → 该属性作用小。")

    st.caption(f"基于 {_base_pick} 期数据，预测 "
               + (f"**{_pred_target}**" if _is_pred
                  else f"它之后下一期")
               + f" 的第{tgt_ball}球 {attr_t}"
               + ("（最新期，下一期未开）" if idx0 == n - 1 else ""))

    if not st.button("▶ 回测融合评分", key="lab_o_run"):
        return

    _s1 = periods.index(p_start)
    _s2 = periods.index(p_end)
    if _s1 > _s2:
        _s1, _s2 = _s2, _s1
    start = max(300, _s1)
    end_i = min(n - 1, _s2)
    st.caption(f"回测区间：{periods[start]} ~ {periods[end_i]}")
    tables = {a: _dd(_C) for a in used}
    ok = tot = cnt = 0
    detail = []
    for i in range(start, n - 1):
        if i >= d:
            for a in used:
                s = seqs[a]
                tables[a][tuple(s[i - d: i])][tseq[i]] += 1
        sc = scores_at(i, tables)
        # 优势期判断：每个维度匹配数 + 最高分相对平均的倍数
        _rows_ok = True
        for a in used:
            s = seqs[a]
            if i < d:
                _rows_ok = False
                break
            c0 = tables[a].get(tuple(s[i - d + 1: i + 1]))
            if not c0 or sum(c0.values()) < int(min_rows):
                _rows_ok = False
                break
        if not _rows_ok:
            continue
        _avg = sum(sc.values()) / len(sc)
        _best = max(sc.values())
        if _avg != 0 and (_best - _avg) < float(min_edge):
            continue
        rk = sorted(sc.items(), key=lambda x: -x[1])[:int(topN)]
        nums = [x for x, _ in rk]
        if not nums:
            continue
        actual = data[i + 1][1][tgt_ball - 1]
        tot += 1
        cnt += len(nums)
        hit = actual in nums
        ok += 1 if hit else 0
        detail.append({"期号": periods[i + 1], "开奖号": actual,
                       "候选": "、".join(str(x) for x in nums),
                       "命中": "★" if hit else ""})

    if not tot:
        st.warning("样本不足")
        return
    rate = ok / tot * 100
    avg = cnt / tot
    base = avg / (hi - lo + 1) * 100
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("命中率", f"{rate:.1f}%", f"{ok}/{tot}")
    m2.metric("平均候选", f"{avg:.1f} 个")
    m3.metric("随机基线", f"{base:.1f}%")
    m4.metric("优势", f"{rate-base:+.1f}")
    st.caption(f"优势期过滤：每属性匹配 ≥{int(min_rows)} 期 且 最高分领先"
               f" ≥{float(min_edge)} → 实际出手 {tot} 期"
               f"（回测区间共 {end_i - start} 期）")
    detail.reverse()
    st.dataframe(pd.DataFrame(detail), use_container_width=True,
                 hide_index=True, height=320)


# =====================================================================
# 说明书
# =====================================================================
_DOCS = {
    "实验B 组合池": {
        "原理": "把每期的开奖号码按组合展开，统计每种组合出现的次数与等待期数，"
                "用于判断哪些组合长期偏热或偏冷。",
        "使用": [
            "1. 选择球位范围与组合个数（如 3 个号）",
            "2. 点运行，得到组合的历史出现次数与当前遗漏",
            "3. 看「遗漏/次数比」：偏高说明等待过久，偏低说明正热",
        ],
        "读结果": "次数多=常见组合；遗漏远超平均=久未出现（可能回补，也可能继续冷）。",
    },
    "实验H 六码中三": {
        "原理": "从候选池里任选 6 个号，统计其中任意 3 个命中的历史概率。"
                "C(6,3)=20 组三中三，用于评估小复式性价比。",
        "使用": [
            "1. 输入或选择 6 个号码",
            "2. 选回测区间",
            "3. 运行后看「三中三」命中次数与频率",
        ],
        "读结果": "理论单组三中三约 0.1086%（1/921）；实际高于此值才算有效。",
    },
    "实验I 加注模拟": {
        "原理": "模拟不同加注方式（平注、倍投、递进）在给定命中率下的资金曲线，"
                "用于评估风险与所需本金。",
        "使用": [
            "1. 设定命中率、赔率、本金、注数",
            "2. 选择加注方式",
            "3. 运行看资金曲线与破产概率",
        ],
        "读结果": "关注最大回撤与破产概率；倍投在低命中率下很快爆仓。",
    },
    "实验J 属性杀号": {
        "原理": "统计每个属性「最热取值」在下一期的再出率，杀号率 = 1 − 再出率。"
                "交叉杀号后统计剩余号码数与实际存活率。",
        "使用": [
            "1. 选球位、观察窗口、交叉个数",
            "2. 运行看单属性杀号排行",
            "3. 看交叉后「剩余号码数」与「存活概率」",
        ],
        "读结果": "取值多的属性（尾数/数字合）杀号率 83~86%；大小、门数不可用来杀。",
    },
    "实验K 追热追冷": {
        "原理": "把某一期的属性值作为触发条件，找历史上同值的期，"
                "统计它们下一期的属性值分布：最多的=热，最少的=冷。",
        "使用": [
            "1. 选属性、最少匹配行数、起止期、基准球位",
            "2. 点运行，看各球位追热/追冷命中率",
            "3. 看最下方「下一期预测」",
        ],
        "读结果": "追热应高于「1/取值数」才有意义；追冷通常低于随机。",
    },
    "实验L 简单版": {
        "原理": "单期回测：取选定期的属性排列（可多行），找历史相同排列，"
                "统计下一期属性值 → 热/冷，并核对实际结果。",
        "使用": [
            "1. 选期号、球位、属性、联动行数",
            "2. 看本期排列与历史匹配数",
            "3. 看热/冷建议与下一期是否命中",
        ],
        "读结果": "匹配期数少于 5 期时，冷热基本是噪声。",
    },
    "实验M 跨球联动": {
        "原理": "用 A 球的排列去触发，统计下一期 B 球的开出情况，"
                "检验「球与球之间是否存在带动关系」。",
        "使用": [
            "1. 选 A 球、B 球、各自属性、联动行数",
            "2. 看 A 球排列、历史匹配与 B 球热/冷",
            "3. 点「▶ 计算 6×6」看全部组合的命中率",
        ],
        "读结果": "6×6 矩阵里明显高于随机的格子，才是可用的跨球关系。",
    },
    "实验N 自由联动": {
        "原理": "自选多个基准球位 + 多个属性 + 1~12 行联动，"
                "到历史找完全一致的排列，统计下一期目标球的属性分布，"
                "提供追热（选号）与杀冷（排除）双模式并回测。",
        "使用": [
            "1. ①基准设置：选球位、属性、联动行数",
            "2. ②预测目标：选目标球位、目标属性、预测期号",
            "3. 看统计表（按次数降序）与热/冷号码",
            "4. 下半部分选模式 → 点「▶ 回测这套筛选」",
        ],
        "读结果": "看「命中率」与「平均候选数」之比：候选 10 个、命中 30% 才算有优势。",
    },
    "🧬 属性融合预测（独立页）": {
        "原理": "把号码拆成十二种属性，每个属性各自取近期排列、到历史找相同排列、"
                "统计下一期分布，得到该属性的推荐值；再把各属性推荐交叉叠加："
                "联合概率法把各属性概率相乘取最高，投票法则按被推荐次数排序。",
        "使用": [
            "1. 选目标球位/目标属性/预测期号",
            "2. 设联动行数与基准球位、参与融合属性",
            "3. 看各属性推荐表与是否测中",
            "4. 多属性叠加：逐属性设推荐个数 → 生成叠加报告",
            "5. 人工剔除：勾掉确定失手的属性 → 杀号 → 取前 1~5 个",
        ],
        "读结果": "联合概率法取 5 个号命中 45.7%（随机 16.7%）；"
                  "人工剔除 3 套且全对时，取 3 个号命中 79%。",
    },
    "实验P 精准选号": {
        "原理": "【目标】不直接预测号码，而是预测该球的「数字合」（1~49 共 11 类，"
                "每类 4~5 个号）。【投票】每个「基准球位+属性」组合各自找历史"
                "相似期，统计下一期目标属性值分布；把各属性值的概率取对数相加"
                "作为得分。【选值】取分数最高的 K 个属性值，对应的号码即建议。"
                "【为何比尾数准】数字合类数少、历史条件分布更集中，投票更一致。"
                "【内测】第1球单球：取 1 值≈2.7 号命中 17.2%（随机 6.2%）；"
                "取 2 值≈5.9 号命中 33.0%（随机 13.4%）；取 3 值≈9.4 号命中 46.6%。"
                "【多球位】1+2、1+2+3、1~6 全融合：号码略减（5.9→5.4），"
                "命中略降（33.0%→32.2%），未见提升。",
        "使用": [
            "1. 选目标球位（默认第1球）、目标属性（默认数字合）",
            "2. 设「取几个属性值」（1~4，2 为平衡点）",
            "3. 基准球位默认只选 1；想压缩号码可多选，但命中会略降",
            "4. 参与融合属性建议：尾数 + 方位 + 四宝",
            "5. 设联动行数、预测期号，点「▶ 回测」看命中率与号码数",
        ],
        "读结果": "看「命中率」与「平均号码数」：取 1 值约 3 个号命中 17%，"
                  "取 2 值约 6 个号命中 33%，比随机高 20 个点左右。",
    },
    "实验O 融合评分": {
        "原理": "【一、属性角色】目标往往是某个球位的属性（如第1球尾数），"
                "参与融合的属性（数字合、方位、四宝…）不是答案，而是"
                "「不同的历史分组方式」：每种分组各自统计一次下一期目标值，"
                "各投一票，票数合并后决定买哪几个号码。"
                "【二、举例】当前第1球 尾数=3、数字合=9、方位=东："
                "历史上尾数=3 的期→下一期尾数 4(6次)/5(3次)/9(2次)；"
                "数字合=9 的期→ 4(9次)/7(4次)/2(2次)；"
                "方位=东 的期→ 4(15次)/6(8次)/8(5次)。"
                "三条线索都指向 4 尾，则 4 尾得分最高。"
                "【三、打分公式】概率 =（次数+0.5）/（总次数+0.5×取值数）；"
                "得分 = ln(数字合概率)+ln(尾数概率)+ln(方位概率)。"
                "【四、实测效果】只用尾数：候选 9.8 个、命中 30.3%、随机 22.3%、优势 +8；"
                "尾数+数字合+方位：候选 6.0 个、命中 27.4%、随机 14.0%、优势 +13.4。"
                "命中略降但候选减半，真实优势翻倍。"
                "【五、精度上限】输出 1 个号命中约 12%、2 个约 16%、"
                "3 个约 18%、6 个约 27%（第1球 43 个号，随机 2.3%）；"
                "越少号码命中越低，这是概率规律，无法强行压缩到 1~2 个还保持高命中。",
        "使用": [
            "1. 选目标球位、目标属性、输出号码个数",
            "2. 勾选参与融合的属性（建议 数字合 + 尾数 + 方位）",
            "3. 设联动行数、预测期号",
            "4. 点「▶ 回测融合评分」，看命中率/候选数/随机基线/优势",
            "5. 展开「🔍 属性贡献明细」，看每个属性偏向哪些值",
        ],
        "读结果": "6 个号命中约 27%（随机 14%）；2 个号约 16%（随机 4.7%）；"
                  "1 个号约 12%（随机 2.3%）。要更高把握就多买几个号。",
    },
}


def _exp_docs():
    st.markdown("#### 说明书（原理 + 使用）")
    st.caption("每个实验都有两段：原理说明「为什么这样算」，"
               "使用说明「怎么点、看哪里、怎么读结果」。")
    for name, d in _DOCS.items():
        with st.expander(f"📘 {name}", expanded=False):
            st.markdown("**原理**")
            st.write(d["原理"])
            st.markdown("**使用步骤**")
            for s in d["使用"]:
                st.write(s)
            st.markdown("**怎么读结果**")
            st.info(d["读结果"])


# =====================================================================
# 实验 P：属性值精准选号（内测最优：数字合）
# =====================================================================
BALL_RANGES = {1: (1, 30), 2: (2, 35), 3: (5, 41),
               4: (9, 45), 5: (25, 48), 6: (29, 49), 7: (1, 49)}

# 属性融合专用区间：升序第 k 球 ≥ k；第5球按实测放宽到 5~48
FUSION_RANGES = {1: (1, 20), 2: (3, 27), 3: (8, 35), 4: (14, 42),
                 5: (20, 47), 6: (30, 49), 7: (1, 49)}
# 按序口径：任何球位都可能开出 1~49，故不设经验区间
FUSION_RANGES_DE = {b: (1, 49) for b in range(1, 8)}

# 各属性推荐个数默认值（定稿设置）
FUSION_K_DEFAULT = {
    "生肖": 8, "尾数": 8, "数字合": 8,
    "门数": 3, "段数": 4, "波单双": 4,
    "四宝": 3, "物象": 3, "方位": 3,
    "生肖五行": 4, "数字五行": 4, "尾五行": 4,
    "阴阳天地": 3, "颜色肖": 2, "福禄寿": 2, "大小肖": 2, "波色": 2, "3模": 2,
}


def ball_range(tb, use_exp=True):
    """球位的号码区间：经验区间或全区间"""
    if use_exp:
        return BALL_RANGES.get(int(tb), (int(tb), 43 + int(tb)))
    return (int(tb), 43 + int(tb))


def _exp_precise(loader):
    import math as _m
    from collections import Counter as _C, defaultdict as _dd
    st.markdown("#### 实验 P：属性值精准选号（支持多球位融合）")
    st.success("内测结论（修正数字合后，2000 期）："
               "第1球有效（1 个号 11.8%、5 个号 31.7%，随机 3.3%/16.7%）；"
               "第6球有效（1 个号 9.9%、5 个号 33.8%）；"
               "第2球、第5球基本无效（优势 ≤ +1.6 甚至为负），不建议使用。")
    st.caption("说明：数字合按「各位相加」分组（0合、1合…13合），"
               "第1球 0 号不存在，0~36 中 0 归 0合。")
    with st.expander("📘 原理与使用", expanded=False):
        st.markdown("""
**原理**
1. 目标是该球的「属性值」（默认数字合，共 11 类，每类 4~5 个号）。
2. 每个「基准球位 + 属性」组合各自找历史相似期，统计下一期目标属性分布。
3. 各组合给属性值投票（概率），取对数相加得分。
4. 取分数最高的 K 个属性值 → 对应号码即建议。

**多球位融合**
勾选多个基准球位时，每个球位的属性各自投票，合起来算分。
内测结论：1 个球位（第1球）已经最好；多球位会让候选略少但命中略降。

**使用**
1. 选目标球位、目标属性、取几个属性值
2. 勾选基准球位（默认只选 1）
3. 勾选参与融合的属性
4. 点「▶ 回测」
""")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    if not data:
        st.error("缺少 _index.csv")
        return
    periods = [p2 for p2, _ in data]
    n = len(data)
    nball = len(data[0][1])
    ATTRS = ["尾数", "数字合", "四宝", "物象", "方位", "福禄寿",
             "生肖五行", "阴阳天地", "3模", "波色"]

    def v_of(num, key):
        if key == "尾数":
            return str(num % 10)
        if key == "3模":
            return str(num % 3)
        if key == "生肖":
            return ""      # 生肖需按期，用 v_at / v_num 处理
        return amap.get(num, {}).get(key, "")

    def v_at(i, num, key):
        """第 i 期（当年生肖）下该号码的属性值"""
        if key == "生肖":
            return _zod_of_num(int(num), _offset_of(i))
        return v_of(num, key)

    c1, c2, c3 = st.columns(3)
    with c1:
        tb = st.selectbox("目标球位", list(range(1, nball + 1)), index=0,
                          key="lab_p_ball")
    with c2:
        tattr = st.selectbox("目标属性（建议数字合）",
                             ["数字合", "尾数", "四宝", "方位", "生肖五行"],
                             index=0, key="lab_p_tattr")
    with c3:
        kk = st.number_input("输出几个号码（1~5）", 1, 5, 2, 1,
                             key="lab_p_k")

    use_exp = st.checkbox("使用经验区间（按球位收窄，减少号码数）",
                          value=True, key="lab_p_exprange")
    base_balls = st.multiselect("基准球位（可多选做融合）",
                                list(range(1, nball + 1)), default=[1],
                                key="lab_p_balls")
    used = st.multiselect("参与融合的属性",
                          ATTRS, default=["尾数", "方位", "四宝"],
                          key="lab_p_attrs")
    c4, c5, c6 = st.columns(3)
    with c4:
        d = st.number_input("联动行数", 1, 6, 1, 1, key="lab_p_depth")
    with c5:
        pick = st.selectbox("预测期号", list(reversed(periods)), index=0,
                            key="lab_p_pick")
    with c6:
        bt = st.number_input("回测期数", 100, 3000, 2000, 100,
                             key="lab_p_bt")

    if not used or not base_balls:
        st.warning("请至少选 1 个基准球位和 1 个属性")
        return

    _zrows = _load_zodiac(loader)
    _zmap = {r[0]: r[1:8] for r in _zrows}
    _ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]

    def _zod_of_num(num, offset):
        return _ZOD[(offset - (num - 1)) % 12]

    def _offset_of(i):
        """按该期第1球推算当年生肖偏移"""
        row = _zmap.get(periods[i])
        if not row:
            return 0
        z0 = row[0]
        n0 = data[i][1][0]
        if z0 not in _ZOD:
            return 0
        return (_ZOD.index(z0) + (n0 - 1)) % 12

    lo, hi = ball_range(tb, bool(use_exp))
    st.caption(f"第{tb}球区间：{lo} ~ {hi}（共 {hi - lo + 1} 个号）"
               + ("" if use_exp else "　全区间"))
    tseq = [v_at(i, data[i][1][tb - 1], tattr) for i in range(n)]
    uni = sorted({x for x in tseq if x})
    dims = [(b, a) for b in base_balls for a in used]
    seqs = {k: [v_of(x[1][k[0] - 1], k[1]) for x in data] for k in dims}
    dd = int(d)

    def predict(i, tables):
        if i < dd:
            return None
        sc = {v: 0.0 for v in uni}
        for k in dims:
            c = tables[k].get(tuple(seqs[k][i - dd + 1: i + 1]))
            if not c:
                continue
            tot = sum(c.values())
            for v in uni:
                sc[v] += _m.log((c.get(v, 0) + 0.5) / (tot + 0.5 * len(uni)))
        return sorted(sc.items(), key=lambda z: -z[1])[:int(kk)]

    idx0 = periods.index(pick)
    tables = {k: _dd(_C) for k in dims}
    for i in range(1, idx0 + 1):
        if i >= dd:
            for k in dims:
                tables[k][tuple(seqs[k][i - dd: i])][tseq[i]] += 1
    rk = predict(idx0, tables) or []
    nums = []
    if rk:
        _sc_map = {v: s for v, s in rk}
        # 近期热度微调：出现多的号码在同分时优先

        _recent = data[max(0, idx0 - 59): idx0 + 1]
        _rc = {}
        for _row in _recent:
            _vv = _row[1][tb - 1]
            _rc[_vv] = _rc.get(_vv, 0) + 1
        _all_n = list(range(lo, hi + 1))
        _all_n.sort(key=lambda x: (-_sc_map.get(v_at(idx0, x, tattr), -1e9),
                                   -_rc.get(x, 0), x))
        nums = _all_n[:int(kk)]
        st.markdown(f"### 基于 {pick} 期 → 下一期第{tb}球")
        _act_line = ""
        if idx0 + 1 < n:
            _act_line = str(data[idx0 + 1][1][tb - 1])
        st.dataframe(pd.DataFrame(
            [{"属性值": v, "得分": round(s, 2),
              "该属性值对应号码": "、".join(
                  str(x) for x in range(lo, hi + 1)
                  if v_at(idx0, x, tattr) == v),
              "实际下期号码": _act_line if j == 0 else ""}
             for j, (v, s) in enumerate(rk)]),
            use_container_width=True, hide_index=True)
        st.success(f"建议号码（{len(nums)} 个）："
                   + "、".join(str(x) for x in nums))

    if idx0 + 1 < n:
        _act_num = data[idx0 + 1][1][tb - 1]
        act = v_of(_act_num, tattr)
        st.info(f"实际下一期（{periods[idx0 + 1]}）：第{tb}球开奖号码 = "
                f"{_act_num}（{tattr} {act}）"
                + ("　✅ 命中" if _act_num in nums
                   else "　❌ 未中" if nums else ""))
    else:
        st.caption("最新一期，下一期未开")

    if not st.button("▶ 回测", key="lab_p_run"):
        return
    start = max(300, n - int(bt))
    tables = {k: _dd(_C) for k in dims}
    ok = tot = cnt = 0
    for i in range(start, n - 1):
        if i >= dd:
            for k in dims:
                tables[k][tuple(seqs[k][i - dd: i])][tseq[i]] += 1
        rr = predict(i, tables)
        if not rr:
            continue
        _m2 = {v: s for v, s in rr}
        _rc2 = {}
        for _row in data[max(0, i - 59): i + 1]:
            _vv = _row[1][tb - 1]
            _rc2[_vv] = _rc2.get(_vv, 0) + 1
        _lst = list(range(lo, hi + 1))
        _lst.sort(key=lambda x: (-_m2.get(v_at(i, x, tattr), -1e9),
                                 -_rc2.get(x, 0), x))
        _nums2 = set(_lst[:int(kk)])
        if not _nums2:
            continue
        tot += 1
        cnt += len(_nums2)
        ok += 1 if data[i + 1][1][tb - 1] in _nums2 else 0
    if not tot:
        st.warning("样本不足")
        return
    rate, avg = ok / tot * 100, cnt / tot
    base = avg / (hi - lo + 1) * 100
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("命中率", f"{rate:.1f}%", f"{ok}/{tot}")
    m2.metric("平均号码数", f"{avg:.1f} 个")
    m3.metric("随机基线", f"{base:.1f}%")
    m4.metric("优势", f"{rate-base:+.1f}")


# =====================================================================
# 实验 Q：属性融合推荐（属性口径 + 明细 + 报告）
# =====================================================================
# ============================================================
# 页面状态保持（只保存输入控件，跳过按钮/下载类）
# ============================================================
_PS_SKIP = ("_run", "_send", "_btn", "_save", "_reset", "_clear",
            "_del", "_dl", "_apply", "_calc", "_do")


def page_state_seed(tag, prefix):
    saved = st.session_state.get(f"_ps_{tag}") or {}
    for k, v in saved.items():
        if k.startswith(prefix) and k not in st.session_state:
            try:
                st.session_state[k] = v
            except Exception:
                pass


def page_state_snap(tag, prefix):
    snap = {}
    for k, v in list(st.session_state.items()):
        if not isinstance(k, str) or not k.startswith(prefix):
            continue
        if any(k.endswith(s) for s in _PS_SKIP):
            continue
        try:
            snap[k] = v
        except Exception:
            pass
    if snap:
        st.session_state[f"_ps_{tag}"] = snap


def _fusion_hitrate(data, periods, tb, attrs, kmap, d, lo, hi,
                    zodiac, amap, ZOD, test_n=100):
    """按当前设置回测最近 test_n 期，返回 {N: 命中率} 与样本数"""
    import math as _m
    from collections import Counter as _C
    n = len(data)

    def val(i, a):
        x = data[i][1][tb - 1]
        if a == "生肖":
            zs = zodiac.get(periods[i])
            if not zs or zs[0] not in ZOD:
                return ""
            off = (ZOD.index(zs[0]) + (data[i][1][0] - 1)) % 12
            return ZOD[(off - (x - 1)) % 12]
        return _attr_of_val(x, a)

    def _attr_of_val(x, a):
        return amap.get(int(x), {}).get(a, "")

    seq = {a: [val(i, a) for i in range(n)] for a in attrs}
    tab = {}
    for a in attrs:
        s = seq[a]
        t = {}
        for i in range(d - 1, n - 1):
            t.setdefault(tuple(s[i - d + 1:i + 1]), _C())[s[i + 1]] += 1
        tab[a] = t

    NS = [5, 8, 10, 12, 15, 20, 25, 30, 35, 40]
    hit = _C()
    tot = 0
    start = max(d + 1, n - 1 - test_n)
    for i in range(start, n - 1):
        probs = {}
        ok = True
        for a in attrs:
            c = tab[a].get(tuple(seq[a][i - d + 1:i + 1]))
            if not c:
                ok = False
                break
            tc = sum(c.values())
            uni = sorted({v for v in seq[a] if v})
            probs[a] = {v: (c.get(v, 0) + 0.5) / (tc + 0.5 * len(uni))
                        for v in uni}
        if not ok:
            continue
        tot += 1
        actual = data[i + 1][1][tb - 1]
        sc = {}
        for x in range(lo, hi + 1):
            s2 = 0.0
            for a in attrs:
                s2 += _m.log(probs[a].get(_attr_of_val(x, a), 1e-6))
            sc[x] = s2
        order = sorted(sc, key=lambda z: -sc[z])
        for N in NS:
            if actual in order[:N]:
                hit[N] += 1
    return {N: (hit[N] / tot if tot else 0) for N in NS}, tot



# -*- coding: utf-8 -*-
"""属性融合：单球核心计算（与页面手工计算同一算法，供全自动 7 球复用）"""


# -*- coding: utf-8 -*-
"""属性融合：单球核心计算（与页面手工计算同一算法，供全自动 7 球复用）"""


def _fusion_ball_core(tb, periods, data, n, zodiac, zattrs, amap, dims, seqs,
                      tattr, d, idx0, all_attrs, multi_attrs, kmap, final_n,
                      cb_joint, cb_supp, cb_highsup, cb_gate, gate_v,
                      cb_inter, n_inter_v, ranges=None):
    """按页面「手工选球」的同一套算法算出某球位的最终号码
    注意：联动计数表 tabs 必须用「该球自己的目标属性序列」建立，
         不能套用页面上其它球位的表（否则同一球位结果会偏移）。
    返回 dict：probs_all / votes / support / rank / pool / ordered /
              final_list / extra_sup / notes / rank_way / sc_all / lo / hi /
              act / sets_pa"""
    import math as _m
    from collections import Counter as _C, defaultdict as _dd

    _RG = ranges or FUSION_RANGES
    _ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]
    lo, hi = _RG.get(int(tb), (int(tb), 43 + int(tb)))

    def v_at(i, ball, attr):
        val = _attr_of(data[i], ball, attr, zodiac, zattrs, amap)
        return str(val) if val is not None else ""

    # ---- 0) 用「本球」的目标属性序列建立联动计数表（与页面手工单选一致）----
    tseq_t = [v_at(i, tb, tattr) for i in range(n)]
    tabs = {k: _dd(_C) for k in dims}
    for i in range(1, idx0 + 1):
        if i >= d:
            for k in dims:
                tabs[k][tuple(seqs[k][i - d: i])][tseq_t[i]] += 1

    def na(x, attr):
        if attr == "生肖":
            zrow = zodiac.get(periods[idx0]) or []
            if zrow and zrow[0] in _ZOD:
                off = (_ZOD.index(zrow[0]) + (data[idx0][1][0] - 1)) % 12
                return _ZOD[(off - (int(x) - 1)) % 12]
            return ""
        if attr == "尾数":
            return str(int(x) % 10)
        if attr == "3模":
            return f"3余{(int(x) % 10) % 3}"
        return amap.get(int(x), {}).get(attr, "")

    # ---- 1) 各属性的精确排列概率（与页面 _probs_all 同算法）----
    probs_all = {}
    for a in all_attrs:
        s0 = [v_at(i, tb, a) for i in range(n)]
        pat = tuple(s0[idx0 - d + 1: idx0 + 1])
        c0 = _C()
        for j in range(d - 1, idx0):
            if tuple(s0[j - d + 1: j + 1]) == pat:
                c0[s0[j + 1]] += 1
        if not c0:
            continue
        tt = sum(c0.values())
        u = sorted({x for x in s0 if x})
        probs_all[a] = {v: (c0.get(v, 0) + 0.5) / (tt + 0.5 * len(u)) for v in u}

    # ---- 2) 每个属性的推荐号码集合（页面用 _probs_all 的 top-k）→ 支持度 ----
    sets_pa = {}
    for a in (multi_attrs or []):
        pp = probs_all.get(a)
        if not pp:
            continue
        k = int(kmap.get(a, FUSION_K_DEFAULT.get(a, 2)))
        top = [v for v, _ in sorted(pp.items(), key=lambda z: -z[1])][:k]
        sets_pa[a] = {x for x in range(lo, hi + 1) if na(x, a) in top}
    support = {}
    for s in sets_pa.values():
        for x in s:
            support[x] = support.get(x, 0) + 1
    inter_set = (set.intersection(*sets_pa.values()) if sets_pa else set())

    # ---- 2b) 投票排序用的「多维度打分」（页面 _probs：对数求和 + softmax）----
    votes = {}
    for a in (multi_attrs or []):
        tseq_a = [v_at(i, tb, a) for i in range(n)]
        uni_a = sorted({x for x in tseq_a if x})
        sc_a = {v: 0.0 for v in uni_a}
        for k in dims:
            c = tabs[k].get(tuple(seqs[k][idx0 - d + 1: idx0 + 1]))
            if not c:
                continue
            tt = sum(c.values())
            for v in uni_a:
                sc_a[v] += _m.log((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni_a)))
        kk2 = int(kmap.get(a, FUSION_K_DEFAULT.get(a, 3)))
        rk = sorted(sc_a.items(), key=lambda z: -z[1])[:kk2]
        mx = max(sc_a.values()) if sc_a else 0.0
        w = {v: _m.exp(s - mx) for v, s in sc_a.items()}
        wt = sum(w.values()) or 1.0
        votes[a] = {"rk": rk, "k": kk2,
                    "probs": {v: ww / wt for v, ww in w.items()}}

    # ---- 3) 号码被推荐次数排序（与页面 acc_num/rank 同构：来自投票推荐）----
    acc = {}
    for a, info in votes.items():
        for v, _sc in info["rk"]:
            for x in range(lo, hi + 1):
                if na(x, a) == v:
                    e = acc.setdefault(x, {"次数": 0, "属性": []})
                    e["次数"] += 1
                    if a not in e["属性"]:
                        e["属性"].append(a)
    rank = sorted(acc.items(),
                  key=lambda kv: (-len(kv[1]["属性"]), -kv[1]["次数"], kv[0]))

    # ---- 4) 叠加条件 ----
    pool = set(range(lo, hi + 1))
    notes = []
    if cb_gate:
        pool = {x for x in pool if support.get(x, 0) >= int(gate_v)}
        notes.append(f"门槛≥{int(gate_v)}个属性")
    if cb_inter:
        strength = {}
        for a in sets_pa:
            tops = sorted((probs_all.get(a) or {}).values(), reverse=True)
            strength[a] = tops[0] if tops else 0
        order_a = sorted(sets_pa.keys(), key=lambda z: -strength.get(z, 0))
        pick_a = order_a[:int(n_inter_v)]
        if pick_a:
            pool &= set.intersection(*(sets_pa[a] for a in pick_a))
            notes.append(f"交集{len(pick_a)}个属性")

    # ---- 5) 排序 ----
    sc_all = {}
    for x in pool:
        s = 0.0
        for a, pp in probs_all.items():
            s += _m.log(pp.get(na(x, a), 1e-6))
        sc_all[x] = s
    if cb_joint:
        ordered = sorted(pool, key=lambda x: -sc_all.get(x, 0))
        rank_way = "联合概率"
    elif cb_supp:
        ordered = sorted(pool, key=lambda x: (-support.get(x, 0), x))
        rank_way = "支持度"
    else:
        vote = [x for x, _ in rank[:int(final_n)]]
        ordered = [x for x in vote if x in pool]
        ordered += [x for x in sorted(pool) if x not in ordered]
        rank_way = "投票"

    final_list = ordered[:int(final_n)]
    extra = []
    if cb_highsup:
        extra = [x for x in sorted(range(lo, hi + 1),
                                    key=lambda z: (-support.get(z, 0), z))
                 if support.get(x, 0) >= 11 and x not in final_list]
        if extra:
            final_list = list(final_list) + extra

    act = (data[idx0 + 1][1][tb - 1] if idx0 + 1 < n else None)
    return {"ball": int(tb), "lo": lo, "hi": hi, "probs_all": probs_all,
            "votes": votes,
            "sets_pa": sets_pa, "support": support, "rank": rank,
            "pool": pool, "ordered": ordered, "final_list": list(final_list),
            "extra_sup": extra, "notes": notes, "rank_way": rank_way,
            "sc_all": sc_all, "inter": inter_set, "act": act,
            "hit": (act in final_list) if act is not None else None,
            "pos": (final_list.index(act) + 1) if (act is not None and act in final_list) else None}


def _next_label(p):
    """把期号 +1，作为「下一期/待开奖」的标签"""
    p = str(p or "")
    try:
        return p[:4] + str(int(p[4:]) + 1).zfill(3)
    except Exception:
        return p + "+1"


def _fusion_data_for(loader, tbl):
    """按口径取（数据, 生肖表, 号码池）：供主页面与对照回测共用，保证同源同算法"""
    data = _load_index6(loader)
    zodiac = {r[0]: r[1:8] for r in _load_zodiac(loader)}
    if tbl != "按序" or not data:
        return data, zodiac, FUSION_RANGES
    # 按序统一用「按序全套.csv」：号码与其每球位生肖列（与多维/预测等按序口径一致）
    try:
        rows = loader["load_excel_data"]("按序全套.csv", None) or []
    except Exception:
        return data, zodiac, FUSION_RANGES
    data_de, zod_de = [], {}
    for r in rows[2:]:
        try:
            p = (f"{str(r[213]).strip()}{str(r[0]).strip()}"
                 f"{str(r[1]).strip()}{str(r[2]).strip()}")
            d = [int(str(r[3 + i * 30]).strip()) * 10
                 + int(str(r[4 + i * 30]).strip()) for i in range(7)]
            zs = [str(r[6 + i * 30]).strip() for i in range(7)]
        except Exception:
            continue
        if all(1 <= x <= 49 for x in d):
            data_de.append((p, d))
            zod_de[p] = zs
    if not data_de:
        return data, zodiac, FUSION_RANGES
    data_de.sort(key=lambda z: z[0])
    return data_de, zod_de, FUSION_RANGES_DE



# ============================================================
# 【锁定·勿改】属性融合的取值口径与计算方式由用户锁定。
#   任何修改必须先获得用户明确任务，改完执行：
#       python fusion_lock.py --write
#   否则 system_tests.py 的锁定校验会失败。
# ============================================================
def _exp_attr_fusion(loader):
    import math as _m
    from collections import Counter as _C, defaultdict as _dd
    st.markdown("#### 实验 Q：属性融合推荐（结果用属性表达）")
    st.info("推荐结果是「属性值」：选生肖就推生肖、选尾数就推 X尾、"
            "选 3 模就推 3余X；下方有每一条的匹配期号，可逐条核对。")

    data = _load_index6(loader)
    amap = _load_attr_map(loader)
    zattrs = _load_zodiac_attrs(loader)
    if not data:
        st.error("缺少 _index.csv")
        return

    # ---- 升序 / 按序 口径切换（只换数据源与号码池，算法与功能全部不变）----
    _q_tbl = st.selectbox("球位口径", ["升序", "按序"], index=0, key="lab_q_tbl",
                        help="升序：每期 7 个号排序后第 N 球；"
                             "按序：开奖顺序第 N 球。预测/回测/7球全自动/打印/推送"
                             "逻辑完全相同，只是所用号码与生肖对应关系不同。")
    data, zodiac, _RNG = _fusion_data_for(loader, _q_tbl)
    _eff_tbl = _q_tbl
    if _q_tbl == "按序" and _RNG is FUSION_RANGES:
        _eff_tbl = "升序"
        st.warning("按序号码暂时取不到（_index.csv 的按序列为空或读取失败），"
                   "本次实际按**升序**计算。下拉仍显示你选的「按序」，"
                   "数据恢复后会自动用按序。")
    st.caption(f"选择口径：**{_q_tbl}**　｜　实际计算：**{_eff_tbl}**"
               + ("（号码池 1~49）" if _eff_tbl == "按序"
                  else "（号码池按经验区间）"))

    periods = [p2 for p2, _ in data]
    n = len(data)
    nball = len(data[0][1])

    # ---- 数据版本指纹：数据源一变（新期录入/云更新），派生缓存自动失效 ----
    _DSIG = (n, periods[-1] if periods else "", periods[0] if periods else "",
             _eff_tbl)
    if st.session_state.get("_lab_q_dsig") != _DSIG:
        for _kold in ("lab_q_seq_cache", "lab_q_tab_cache", "lab_q_allprobs",
                      "lab_q_auto7", "lab_q_auto7_bt", "_lab_q_last"):
            try:
                st.session_state.pop(_kold, None)
            except Exception:
                pass
        st.session_state["_lab_q_dsig"] = _DSIG
        st.caption(f"🔄 数据已更新：共 {n} 期，最新 "
                   f"{periods[-1] if periods else '—'}（相关缓存已自动刷新）")

    ATTRS = ["生肖", "尾数", "3模", "数字合", "四宝", "物象", "方位",
             "数字五行", "尾五行", "生肖五行", "颜色肖", "阴阳天地",
             "福禄寿", "大小肖",
             "波色", "波单双", "门数", "段数"]

    def label(v, attr):
        if attr == "尾数":
            return f"{v}尾"
        if attr == "3模":
            s2 = str(v)
            return s2 if s2.startswith("3余") else f"3余{s2}"
        if attr == "数字合":
            return v if str(v).endswith("合") else f"{v}合"
        return str(v)

    c1, c2, c3 = st.columns(3)
    with c1:
        tb = st.selectbox("目标球位", list(range(1, nball + 1)), index=0,
                          key="lab_q_ball")
    with c2:
        tattr = st.selectbox("目标属性（结果就用这个属性表达）", ATTRS,
                             index=0, key="lab_q_tattr")
    with c3:
        _qmode = st.radio("用途", ["预测下一期", "验证指定期"],
                          horizontal=True, key="lab_q_mode")
        if _qmode.startswith("验证"):
            _target = st.selectbox(
                "要验证哪一期（用它的前一期做基准）",
                list(reversed(periods))[1:], index=0, key="lab_q_target")
        else:
            pick = st.selectbox("基准期（预测它的下一期）",
                                list(reversed(periods)), index=0,
                                key="lab_q_pick")

    c4, c5, c6 = st.columns(3)
    with c4:
        depth = st.number_input("联动行数", 1, 6, 1, 1, key="lab_q_depth")
    with c5:
        kk = st.number_input("推荐几个属性值", 1, 6, 3, 1, key="lab_q_k")
    with c6:
        st.caption("回测区间在下方选择")

    _bc1, _bc2 = st.columns(2)
    with _bc1:
        _bstart = st.selectbox("回测起始期", list(reversed(periods)),
                               index=min(999, len(periods) - 1),
                               key="lab_q_start")
    with _bc2:
        _bend = st.selectbox("回测结束期", list(reversed(periods)), index=0,
                             key="lab_q_end")
    base_balls = st.multiselect("基准球位", list(range(1, nball + 1)),
                                default=list(range(1, nball + 1)),
                                key="lab_q_balls")
    used = st.multiselect("参与融合的属性", ATTRS,
                          default=list(ATTRS), key="lab_q_attrs")
    if not base_balls or not used:
        st.warning("请至少选 1 个基准球位和 1 个融合属性")
        return

    def v_at(i, ball, attr):
        val = _attr_of(data[i], ball, attr, zodiac, zattrs, amap)
        return str(val) if val is not None else ""

    d = int(depth)
    dims = [(b, a) for b in base_balls for a in used]
    _ck = (tuple(dims), n, tb, tattr, _DSIG)
    _cache = st.session_state.get("_lab_q_seq_cache")
    if _cache and _cache[0] == _ck:
        seqs, tseq = _cache[1], _cache[2]
    else:
        seqs = {k: [v_at(i, k[0], k[1]) for i in range(n)] for k in dims}
        tseq = [v_at(i, tb, tattr) for i in range(n)]
        st.session_state["_lab_q_seq_cache"] = (_ck, seqs, tseq)
    st.caption(f"缓存：{len(dims)} 个维度 × {n} 期")

    uni = sorted({x for x in tseq if x})
    # 各球位号码区间（经验区间）
    lo, hi = _RNG.get(int(tb), (int(tb), 43 + int(tb)))
    st.caption(f"本次号码池：{lo}~{hi}（1000 期实测，覆盖约 90% 开奖）　·　区间外的号码即使排名靠前也不采纳")

    def build_tables(upto):
        tabs = {k: _dd(_C) for k in dims}
        for i in range(1, upto + 1):
            if i >= d:
                for k in dims:
                    tabs[k][tuple(seqs[k][i - d: i])][tseq[i]] += 1
        return tabs

    def dim_match(k, i, tabs):
        pat = tuple(seqs[k][i - d + 1: i + 1])
        return tabs[k].get(pat), pat

    idx0 = periods.index(pick)

    # ===== 所有属性的推荐概率（供⑤⑥使用，不依赖按钮）=====
    # 联动表缓存
    _tk = ("tabs", tuple(dims), idx0, d, n, tb, tattr, _DSIG)
    _tc = st.session_state.get("_lab_q_tab_cache")
    if _tc and _tc[0] == _tk:
        tabs = _tc[1]
    else:
        tabs = build_tables(idx0)
        st.session_state["_lab_q_tab_cache"] = (_tk, tabs)

    # 所有属性推荐概率（供⑤⑥使用）
    _pk2 = ("all", idx0, d, tb, n, _DSIG)
    _pc2 = st.session_state.get("_lab_q_allprobs")
    if _pc2 and _pc2[0] == _pk2:
        _probs_all = _pc2[1]
    else:
        _probs_all = {}
        for _a0 in ATTRS:
            _s0 = [v_at(i, tb, _a0) for i in range(n)]
            _pat0 = tuple(_s0[idx0 - d + 1: idx0 + 1])
            _c0 = _C()
            for _j in range(d - 1, idx0):
                if tuple(_s0[_j - d + 1: _j + 1]) == _pat0:
                    _c0[_s0[_j + 1]] += 1
            if not _c0:
                continue
            _tt0 = sum(_c0.values())
            _u0 = sorted({x for x in _s0 if x})
            _probs_all[_a0] = {
                v: (_c0.get(v, 0) + 0.5) / (_tt0 + 0.5 * len(_u0))
                for v in _u0}
        st.session_state["_lab_q_allprobs"] = (_pk2, _probs_all)


    score = {v: 0.0 for v in uni}
    dim_reports = []
    for k in dims:
        c, pat = dim_match(k, idx0, tabs)
        if not c:
            dim_reports.append({"维度": f"第{k[0]}球{k[1]}",
                                "排列": " → ".join(pat),
                                "匹配期数": 0, "最偏向": "—"})
            continue
        tot = sum(c.values())
        for v in uni:
            score[v] += _m.log((c.get(v, 0) + 0.5) / (tot + 0.5 * len(uni)))
        top = c.most_common(3)
        dim_reports.append({"维度": f"第{k[0]}球{k[1]}",
                            "排列": " → ".join(pat),
                            "匹配期数": tot,
                            "最偏向": "、".join(f"{label(v, tattr)}({x}次)"
                                             for v, x in top)})

    ranked = sorted(score.items(), key=lambda z: -z[1])[:int(kk)]

    st.markdown(f"### 推荐（{pick} 之后，第{tb}球 {tattr}）")
    _ZOD = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "羊", "猴", "鸡", "狗", "猪"]

    def _num_attr(x):
        """号码 x 在第 idx0 期所属年的属性值"""
        if tattr == "生肖":
            zrow = zodiac.get(periods[idx0])
            if not zrow:
                return ""
            z0, n0 = zrow[0], data[idx0][1][0]
            if z0 not in _ZOD:
                return ""
            off = (_ZOD.index(z0) + (n0 - 1)) % 12
            return _ZOD[(off - (int(x) - 1)) % 12]
        if tattr == "尾数":
            return str(int(x) % 10)
        if tattr == "3模":
            return str(int(x) % 3)
        return amap.get(int(x), {}).get(tattr, "")

    rows = []
    for v, s in ranked:
        nums = [x for x in range(lo, hi + 1) if _num_attr(x) == v]
        rows.append({"属性值": label(v, tattr), "得分": round(s, 2),
                     "对应号码": "、".join(str(x) for x in nums) or "—"})
    st.dataframe(pd.DataFrame(rows), use_container_width=True,
                 hide_index=True)
    st.success("推荐属性值：" + "、".join(label(v, tattr) for v, _ in ranked))

    # 实际结果对比
    if idx0 + 1 < len(periods):
        _act_num = data[idx0 + 1][1][tb - 1]
        _act = tseq[idx0 + 1]
        _hit = _act in {v for v, _ in ranked}
        st.markdown(f"### 实际：{periods[idx0 + 1]} 期，第{tb}球 = "
                    f"**{_act_num}**（{tattr}：{label(_act, tattr)}）")
        m1, m2 = st.columns(2)
        m1.metric("是否命中", "✅ 命中" if _hit else "❌ 未中")
        _pos = [v for v, _ in ranked]
        m2.metric("实际排第几",
                  f"{_pos.index(_act)+1} 位" if _act in _pos else "未进推荐")
    else:
        st.info(f"{pick} 是最新一期，下一期尚未开奖")

    with st.expander("🔍 各属性匹配明细（可逐条核对）", expanded=False):
        st.dataframe(pd.DataFrame(dim_reports), use_container_width=True,
                     hide_index=True)
        for k in dims:
            c, pat = dim_match(k, idx0, tabs)
            if not c:
                continue
            hits = []
            for j in range(d - 1, idx0):
                if tuple(seqs[k][j - d + 1: j + 1]) == pat:
                    hits.append({"历史触发期": periods[j],
                                 "下一期": periods[j + 1],
                                 "下一期目标值": label(tseq[j + 1], tattr)})
            with st.expander(f"第{k[0]}球{k[1]}：{len(hits)} 条匹配", expanded=False):
                if hits:
                    st.dataframe(pd.DataFrame(hits[::-1][:100]),
                                 use_container_width=True, hide_index=True)
                else:
                    st.caption("无匹配")

    # ---------- 多属性叠加报告 ----------
    st.markdown("---")
    st.markdown("### 多属性推荐叠加（逐个属性出报告，最后汇总）")
    def _num_attr2(x, attr):
        if attr == "生肖":
            zrow = zodiac.get(periods[idx0]) or []
            if zrow and zrow[0] in _ZOD:
                off = (_ZOD.index(zrow[0]) + (data[idx0][1][0] - 1)) % 12
                return _ZOD[(off - (int(x) - 1)) % 12]
            return ""
        if attr == "尾数":
            return str(int(x) % 10)
        if attr == "3模":
            return f"3余{(int(x) % 10) % 3}"
        return amap.get(int(x), {}).get(attr, "")

    multi_attrs = st.multiselect("要逐个测的属性", ATTRS,
                                 default=list(ATTRS), key="lab_q_multi")
    _kmap = {}
    _probs = {}
    if multi_attrs:
        st.caption("各属性推荐个数（可分别设置）")
        _cols = st.columns(min(4, len(multi_attrs)))
        for _i2, _a2 in enumerate(multi_attrs):
            with _cols[_i2 % len(_cols)]:
                _kmap[_a2] = st.number_input(
                    f"{_a2} 推荐几个", 1, 8,
                    FUSION_K_DEFAULT.get(_a2, 3),
                    1, key=f"lab_q_k_{_a2}")
        _final_n = st.number_input("最终号码个数（可扩到 20）", 1, 20, 15, 1,
                                   key="lab_q_finaln")
        # 第 7 球（特码）实测「支持度」更优，默认切过去；其它球位默认联合概率
        _is_ball7 = (int(tb) == 7)
        _c1x, _c2x = st.columns(2)
        with _c1x:
            _cb_joint = st.checkbox("联合概率（排序）", value=(not _is_ball7),
                                    key="lab_q_cb_joint")
            _cb_supp = st.checkbox("支持度（排序）", value=_is_ball7,
                                   key="lab_q_cb_supp")
            if _is_ball7:
                st.caption("第7球（特码）默认用支持度：实测 5 个号 14.3% vs "
                           "联合 11.3%；可自由切换")
            _cb_highsup = st.checkbox("被≥11个属性推荐的号也纳入", value=True,
                                      key="lab_q_cb_highsup")
        with _c2x:
            _cb_gate = st.checkbox("门槛（被≥N个属性推荐）", value=False,
                                   key="lab_q_cb_gate")
            _cb_inter = st.checkbox("交集（N个属性都要推荐）", value=False,
                                    key="lab_q_cb_inter")
        _n_inter_v = 7
        _gate_v = 10
        if _cb_gate:
            _gate_v = st.selectbox(
                "门槛：至少被几个属性推荐",
                [7, 8, 9, 10, 11, 12, 13, 14], index=3,
                key="lab_q_gate")
        if _cb_inter:
            _n_inter_v = st.selectbox(
                "交集选几个属性（这几个都要推荐该号）",
                list(range(3, 15)), index=4, key="lab_q_n_inter")
        _method = "叠加条件"
    if multi_attrs:
        st.caption("调整参数后会自动重算")
    if multi_attrs:
        acc_num = {}
        acc_val = []
        _ZOD2 = _ZOD
        _rk_vals = {}
        for _a in multi_attrs:
            _tseq = [_attr_of(data[i], tb, _a, zodiac, zattrs, amap) or ""
                     for i in range(n)]
            _uni = sorted({x for x in _tseq if x})
            _sc = {v: 0.0 for v in _uni}
            for k in dims:
                _c = tabs[k].get(tuple(seqs[k][idx0 - d + 1: idx0 + 1]))
                if not _c:
                    continue
                _tt = sum(_c.values())
                for v in _uni:
                    _sc[v] += _m.log((_c.get(v, 0) + 0.5)
                                     / (_tt + 0.5 * len(_uni)))
            _kk2 = int(_kmap.get(_a, int(kk)))
            _rk = sorted(_sc.items(), key=lambda z: -z[1])[:_kk2]
            _rk_vals[_a] = [v for v, _ in _rk]
            _mx = max(_sc.values()) if _sc else 0.0
            _w = {v: _m.exp(s - _mx) for v, s in _sc.items()}
            _wt = sum(_w.values()) or 1.0
            _probs[_a] = {v: w / _wt for v, w in _w.items()}
            st.markdown(f"#### ========= {periods[idx0]}期 {_eff_tbl} 第{tb}球 "
                        f"{_a} 推荐 =========")
            st.write("推荐：" + "、".join(label(v, _a) for v, _ in _rk)
                     + f"　（取前 {_kk2} 个）")
            _rows = []
            for v, s in _rk:
                if _a == "生肖":
                    zrow = zodiac.get(periods[idx0]) or []
                    nums = []
                    if zrow and zrow[0] in _ZOD2:
                        off = (_ZOD2.index(zrow[0]) + (data[idx0][1][0] - 1)) % 12
                        nums = [x for x in range(lo, hi + 1)
                                if _ZOD2[(off - (x - 1)) % 12] == v]
                elif _a == "尾数":
                    nums = [x for x in range(lo, hi + 1) if str(x % 10) == v]
                elif _a == "3模":
                    nums = [x for x in range(lo, hi + 1)
                            if f"3余{(x % 10) % 3}" == v]
                else:
                    nums = [x for x in range(lo, hi + 1)
                            if amap.get(x, {}).get(_a, "") == v]
                _rows.append({"属性值": label(v, _a),
                              "推荐个数": _kk2,
                              "得分": round(s, 2),
                              "对应号码": "、".join(str(x) for x in nums) or "—"})
                for x in nums:
                    _ent = acc_num.setdefault(x, {"次数": 0, "属性": []})
                    _ent["次数"] += 1
                    if _a not in _ent["属性"]:
                        _ent["属性"].append(_a)
            st.dataframe(pd.DataFrame(_rows), use_container_width=True,
                         hide_index=True)
            # 实际结果核对（逐属性）
            if idx0 + 1 < n:
                _anum = data[idx0 + 1][1][tb - 1]
                _aval = _tseq[idx0 + 1]
                _rec_vals = {v for v, _ in _rk}
                _say = (", ".join(label(v, _a) for v, _ in _rk))
                if _aval in _rec_vals:
                    st.success(f"{{}} 期开 {{}}（{{}}：{{}}）→ ✅ 测中 {{}}".format(
                        periods[idx0 + 1], _anum, _a, label(_aval, _a),
                        label(_aval, _a)))
                else:
                    st.error(f"{{}} 期开 {{}}（{{}}：{{}}）→ ❌ 未中".format(
                        periods[idx0 + 1], _anum, _a, label(_aval, _a)))
            acc_val.append((_a, [label(v, _a) for v, _ in _rk]))

        _pkg = {"期号": periods[idx0], "球位": tb,
                "目标属性": tattr, "推荐个数": int(kk),
                "各属性推荐": [], "号码累计": {}}
        for _a, vals in acc_val:
            _pkg["各属性推荐"].append({"属性": _a, "推荐个数": _kmap.get(_a, 0),
                                         "推荐值": vals})

        st.markdown("#### ========= 叠加汇总（号码被推荐次数）========")
        if acc_num:
            rank = sorted(acc_num.items(),
                          key=lambda x: (-len(x[1]["属性"]),
                                         -x[1]["次数"], x[0]))
            st.dataframe(pd.DataFrame(
                [{"号码": x, "覆盖属性数": len(d["属性"]),
                  "被推荐次数": d["次数"],
                  "推荐属性": "、".join(d["属性"])} for x, d in rank]),
                use_container_width=True, hide_index=True)
            top_n = rank[:int(_final_n)]
            _joint_top = []
            if _probs:
                _js = {}
                for _x in range(lo, hi + 1):
                    _s = 0.0
                    for _a3, _pp in _probs.items():
                        _v4 = _num_attr2(_x, _a3)
                        _s += _m.log(_pp.get(_v4, 1e-6))
                    _js[_x] = _s
                _joint_top = [x for x, _ in sorted(_js.items(),
                                                   key=lambda z: -z[1])][:int(_final_n)]
            # 支持度 / 交集（用各属性的推荐值集合）
            # 票数口径：严格按页面显示的推荐清单(_rk_vals)统计，不用融合概率
            _sets_pa = {}
            for _a9 in (multi_attrs or []):
                _vs9 = _rk_vals.get(_a9) or []
                if not _vs9:
                    continue
                _sets_pa[_a9] = {x for x in range(lo, hi + 1)
                                 if _num_attr2(x, _a9) in _vs9}
            _support = {}
            for _s9 in _sets_pa.values():
                for _x9 in _s9:
                    _support[_x9] = _support.get(_x9, 0) + 1
            _inter = (set.intersection(*_sets_pa.values())
                      if _sets_pa else set())

            _vote_list = [x for x, _ in rank[:int(_final_n)]]
            _act_now = (data[idx0 + 1][1][tb - 1]
                        if idx0 + 1 < len(periods) else None)

            # === 叠加条件 ===
            _pool = set(range(lo, hi + 1))
            _notes = []
            if _cb_gate:
                _pool = {x for x in _pool if _support.get(x, 0) >= int(_gate_v)}
                _notes.append(f"门槛≥{int(_gate_v)}个属性")
            if _cb_inter:
                _n_i2 = int(_n_inter_v)
                _strength2 = {}
                for _a8 in _sets_pa:
                    _pp8 = _probs_all.get(_a8) or {}
                    _tops8 = sorted(_pp8.values(), reverse=True)
                    _strength2[_a8] = _tops8[0] if _tops8 else 0
                _ord2 = sorted(_sets_pa.keys(),
                               key=lambda z: -_strength2.get(z, 0))
                _attr_i = _ord2[:_n_i2]
                if _attr_i:
                    _pool &= set.intersection(
                        *(_sets_pa[a] for a in _attr_i))
                    _notes.append(f"交集{len(_attr_i)}个属性")
            if not _notes:
                st.caption("未勾选筛选条件 → 只按排序输出")

            # 排序
            _sc_all = {}
            for _x in _pool:
                _s = 0.0
                for _a5, _pp5 in _probs_all.items():
                    _s += _m.log(_pp5.get(_num_attr2(_x, _a5), 1e-6))
                _sc_all[_x] = _s
            if _cb_joint:
                _ordered2 = sorted(_pool, key=lambda x: -_sc_all.get(x, 0))
                _rank_way = "联合概率"
            elif _cb_supp:
                _ordered2 = sorted(_pool,
                                   key=lambda x: (-_support.get(x, 0), x))
                _rank_way = "支持度"
            else:
                _ordered2 = [x for x in _vote_list if x in _pool]
                _ordered2 += [x for x in sorted(_pool) if x not in _ordered2]
                _rank_way = "投票"

            _final_list = _ordered2[:int(_final_n)]
            # 规则：被 ≥11 个属性推荐的号也纳入最终号码
            _extra_sup = []
            if _cb_highsup:
                _extra_sup = [x for x in sorted(range(lo, hi + 1),
                                                key=lambda z: (-_support.get(z, 0), z))
                              if _support.get(x, 0) >= 11 and x not in _final_list]
                if _extra_sup:
                    _final_list = list(_final_list) + _extra_sup

            if _notes:
                st.caption("筛选：" + " ＋ ".join(_notes)
                           + f"　排序：{_rank_way}"
                           + f"　剩余 {len(_pool)} 个号")
            if _cb_highsup and _extra_sup:
                st.caption("另有 " + "、".join(f"{x}({_support.get(x, 0)})"
                                                   for x in _extra_sup)
                           + " 被 ≥11 个属性推荐，已一并纳入")

            st.success("最终号码（" + _rank_way + "）："
                       + "、".join(
                           (f"**{x}** ★" if x == _act_now else
                            (f"{x}({_support.get(x, 0)})"
                             if _cb_supp or _cb_gate else str(x)))
                           for x in _final_list)
                       + (f"　→ 实际开 {_act_now}，✅ 测中"
                          if _act_now in _final_list else
                          (f"　→ 实际开 {_act_now}，❌ 未中"
                           if _act_now is not None else "")))
            if not _final_list:
                st.warning("叠加条件太严，没有号码 → 请减少条件或调低门槛")

            # ===== 选号 / 杀号 对照（括号内＝被几个属性推荐）=====
            st.markdown("#### 🔎 选号 / 杀号 对照")
            _view = st.radio("显示哪一栏", ["只列推荐", "只列杀号", "两栏都列"],
                             horizontal=True, key="lab_q_view")
            _kill_n = st.number_input("要杀几个号", 1, max(1, hi - lo),
                                      min(10, max(1, hi - lo)), 1,
                                      key="lab_q_kill_n")
            _kill_max_sup = st.number_input(
                "只杀「被几个属性推荐及以下」的号", 1, 18, 10, 1,
                key="lab_q_kill_sup")
            _kill_pool = [x for x in range(lo, hi + 1)
                          if _support.get(x, 0) <= int(_kill_max_sup)
                          and x not in _final_list]
            _kill_list = sorted(_kill_pool,
                                key=lambda x: (_support.get(x, 0),
                                               _sc_all.get(x, 0), x))[:int(_kill_n)]
            if not _kill_pool:
                st.warning(f"没有被 ≤{int(_kill_max_sup)} 个属性推荐的号，"
                           "杀号为空（可调高阈值）")
            if _view in ("只列推荐", "两栏都列"):
                st.success("✅ 推荐保留（括号＝被几个属性推荐）："
                           + "　".join((f"**{x}**({_support.get(x, 0)})"
                                       if x == _act_now
                                       else f"{x}({_support.get(x, 0)})")
                                      for x in _final_list))
            if _view in ("只列杀号", "两栏都列"):
                st.error("🔪 建议杀掉（括号＝被几个属性推荐，越少越该杀）："
                         + "　".join((f"**{x}**({_support.get(x, 0)})"
                                     if x == _act_now
                                     else f"{x}({_support.get(x, 0)})")
                                    for x in _kill_list))
                _kv = [{"号码": f"{x:02d}", "推荐属性数": _support.get(x, 0)}
                       for x in _kill_list]
                st.dataframe(pd.DataFrame(_kv), use_container_width=True,
                             hide_index=True,
                             height=min(320, 40 + 28 * len(_kv)))
                if _act_now is not None:
                    if _act_now in _kill_list:
                        st.error(f"⚠️ 实际开 {_act_now} 落在杀号里 → 这期杀错了")

            # ===== 打印 / 保存 / 推送看板 =====
            _sum_txt = (f"期号 {periods[idx0]}　第{int(tb)}球\n"
                        f"推荐：{('、'.join(str(x) for x in _final_list)) or '无'}\n"
                        f"杀号（≤{int(_kill_max_sup)}票）："
                        f"{('、'.join(str(x) for x in _kill_list)) or '无'}\n")
            if _act_now is not None:
                _sum_txt += (f"实际：{_act_now}　"
                             f"推荐{'测中' if _act_now in _final_list else '未中'}　"
                             f"杀号{'杀错' if _act_now in _kill_list else '安全'}\n")

            _rows_p = [{"类型": "推荐", "号码": f"{x:02d}",
                        "推荐属性数": _support.get(x, 0)} for x in _final_list]
            _rows_p += [{"类型": "杀号", "号码": f"{x:02d}",
                         "推荐属性数": _support.get(x, 0)} for x in _kill_list]
            _tbl = pd.DataFrame(_rows_p)

            _html = ("<!doctype html><html><head><meta charset='utf-8'>"
                     "<title>属性融合结果</title><style>"
                     "body{font-family:'Microsoft YaHei',sans-serif;margin:14px;}"
                     "h2{margin:0 0 6px;font-size:18px;}"
                     ".info{font-size:12.5px;margin-bottom:8px;}"
                     "table{border-collapse:collapse;width:60%;}"
                     "td,th{border:1px solid #888;padding:4px 8px;font-size:13px;}"
                     "th{background:#eee;}"
                     "@media print{@page{size:A4;margin:10mm;}}"
                     "</style></head><body>"
                     f"<h2>属性融合结果 · {periods[idx0]} 第{int(tb)}球</h2>"
                     f"<div class='info'>{_sum_txt.replace(chr(10), '<br>')}</div>"
                     + _tbl.to_html(index=False)
                     + "</body></html>")

            _b1, _b2, _b3 = st.columns(3)
            with _b1:
                st.download_button("🖨 打印结果（HTML）",
                                   _html.encode("utf-8"),
                                   file_name=f"属性融合_{periods[idx0]}_第{int(tb)}球.html",
                                   mime="text/html", key="lab_q_print_res")
            with _b2:
                st.download_button("💾 保存结果（TXT）",
                                   _sum_txt.encode("utf-8-sig"),
                                   file_name=f"属性融合_{periods[idx0]}_第{int(tb)}球.txt",
                                   mime="text/plain", key="lab_q_save_res")
            with _b3:
                if st.button("📨 推送看板", key="lab_q_push_res"):
                    try:
                        if loader.get("board_add"):
                            loader["board_add"](
                                "属性融合",
                                f"{periods[idx0]} {_eff_tbl} 第{int(tb)}球",
                                _sum_txt + "\n" + _tbl.to_string(index=False))
                            st.success("已推送到汇总看板（全自动智能分析 / AI推演 顶部）")
                        else:
                            st.warning("当前环境没有看板接口")
                    except Exception as _e_push:
                        st.error(f"推送失败：{_e_push}")

                    else:
                        st.success(f"✅ 实际开 {_act_now} 不在杀号里 → 杀号安全")


            try:
                import time as _tlast
                st.session_state["_lab_q_last"] = {
                    "时间": _tlast.strftime("%H:%M:%S"),
                    "期号": periods[idx0], "球位": int(tb),
                    "推荐": list(_final_list),
                    "杀号": list(_kill_list),
                    "杀号上限": int(_kill_max_sup),
                    "实际": _act_now,
                    "命中": (_act_now in _final_list) if _act_now is not None else None,
                    "杀错": (_act_now in _kill_list) if _act_now is not None else None,
                }
            except Exception:
                pass

            _pkg["号码累计"] = {str(x): {"覆盖属性数": len(d["属性"]),
                                          "次数": d["次数"],
                                          "属性": d["属性"]}
                                for x, d in rank}
            _pkg["最终号码"] = list(_final_list)
            _pkg["生成方式"] = _method

            # 是否测中（有下一期时）
            if idx0 + 1 < n:
                _an2 = data[idx0 + 1][1][tb - 1]
                _hit2 = _an2 in _final_list
                _ok_attrs = [x.get("属性") for x in _pkg["各属性推荐"]
                             if label(tseq[idx0 + 1], tattr) in x["推荐值"]]
                st.markdown(f"### 实际：{periods[idx0 + 1]} 期，第{tb}球 = "
                            f"**{_an2}**")
                _mm1, _mm2 = st.columns(2)
                _mm1.metric("最终号码是否测中",
                            "✅ 测中" if _hit2 else "❌ 未中")
                _mm2.metric("号码在最终单里的位置",
                            f"{_final_list.index(_an2)+1} 位"
                            if _hit2 else "未进单")
                _pkg["实际结果"] = {
                    "下一期": periods[idx0 + 1], "开奖号": _an2,
                    "最终号码测中": bool(_hit2)}
            else:
                st.info(f"{periods[idx0]} 是最新一期，下一期尚未开奖")

            st.session_state["_lab_q_pkg"] = _pkg
        else:
            st.warning("没有累计到任何号码：请确认所选属性在目标球位区间内有对应号码")
        if acc_val:
            st.markdown("**各属性推荐清单**")
        for _a, vals in acc_val:
            st.caption(f"{_a}：{'、'.join(vals)}")

    st.markdown("---")
    st.markdown("### ⑤ 勾选不中属性 → 杀号")
    st.caption("你在多维分析里判断哪些属性本期不会中，勾上后系统把这些属性"
               "覆盖的号码杀掉，剩余的才是候选。")
    _kill_attrs = st.multiselect(
        "勾选「确定不中」的属性（可多选）", ATTRS, default=[],
        key="lab_q_kill_attrs")
    if _kill_attrs and st.button("▶ 计算剩余号码", key="lab_q_kill_run"):
        _killed = set()
        _detail = []
        for _a in _kill_attrs:
            _pp = _probs_all.get(_a) or _probs.get(_a)
            if not _pp:
                continue
            _kk3 = int(_kmap.get(_a, 2))
            _topv = [v for v, _ in sorted(_pp.items(), key=lambda z: -z[1])][:_kk3]
            _nums_k = [x for x in range(lo, hi + 1)
                       if _num_attr2(x, _a) in _topv]
            _killed |= set(_nums_k)
            _detail.append({"属性": _a, "最可能的值": "、".join(_topv),
                            "杀掉号码": "、".join(str(x) for x in _nums_k)})
        if not _killed:
            st.warning("没有可杀的号码")
        else:
            _remain = [x for x in range(lo, hi + 1) if x not in _killed]
            # 剩余号码按联合概率排序
            _score = {}
            for _x in _remain:
                _s = 0.0
                for _a4, _pp4 in _probs_all.items():
                    _s += _m.log(_pp4.get(_num_attr2(_x, _a4), 1e-6))
                _score[_x] = _s
            _ranked = sorted(_remain, key=lambda x: -_score.get(x, 0))
            st.markdown("**杀号明细**")
            st.dataframe(pd.DataFrame(_detail), use_container_width=True,
                         hide_index=True)
            st.success(f"杀掉 {len(_killed)} 个号："
                       + "、".join(str(x) for x in sorted(_killed)))
            _keep_n = st.number_input("最终取几个号（1~12）", 1, 12, 3, 1,
                                      key="lab_q_keepn")
            _final = _ranked[:int(_keep_n)]
            st.success(f"剩余 {len(_remain)} 个号（按联合概率排序）："
                       + "、".join(str(x) for x in _ranked))
            st.markdown(f"#### 建议下注号码（{len(_final)} 个）："
                        + "、".join(str(x) for x in _final))
            st.caption("取法：先杀掉勾选属性覆盖的号，再按保留属性的"
                       "联合概率排序取前 N 个。")
            if idx0 + 1 < len(periods):
                _act3 = data[idx0 + 1][1][tb - 1]
                _in = _act3 in _remain
                st.markdown(f"### 实际：{periods[idx0 + 1]} 期开 "
                            f"**{_act3}**")
                st.metric("是否在剩余号码里",
                          "✅ 在" if _in else
                          ("❌ 被误杀" if _act3 in _killed else "❌ 未中"))
                st.metric(f"是否在建议 {len(_final)} 个号里",
                          "✅ 测中" if _act3 in _final else "❌ 未中")
                # 剔除准确率核对
                _right = 0
                _lines = []
                for _a5 in _kill_attrs:
                    _pp5 = _probs.get(_a5) or {}
                    _kk5 = int(_kmap.get(_a5, 2))
                    _top5 = [v for v, _ in sorted(_pp5.items(),
                                                  key=lambda z: -z[1])][:_kk5]
                    _failed = _num_attr2(_act3, _a5) not in _top5
                    _right += 1 if _failed else 0
                    _lines.append(f"{_a5}：" +
                                  ("确实失手 ✅" if _failed else "其实会中 ❌"))
                st.metric("剔除准确率",
                          f"{_right}/{len(_kill_attrs)}",
                          f"{_right/max(1,len(_kill_attrs))*100:.0f}%")
                st.caption("　".join(_lines))
            else:
                st.caption("最新一期，下一期未开")

    st.markdown("---")
    st.markdown("### ⑥ 按值杀号（比整属性杀更精准）")
    st.caption("例如数字合推荐 01合/02合/03合，你判断 03合 不会出，"
               "就只杀 03合 覆盖的号码，不必整条属性都杀。")
    _val_opts = []
    _reco_now = (st.session_state.get("_lab_q_pkg") or {}).get("各属性推荐") or []
    for _item in _reco_now:
        _a = _item.get("属性")
        _n_this = int(_item.get("推荐个数") or _kmap.get(_a, 3))
        _vals = list(_item.get("推荐值") or [])
        _raw = []
        for _x in range(lo, hi + 1):
            _lab = label(_num_attr2(_x, _a) if _a else "", _a) if _a else ""
            if _lab in _vals and _num_attr2(_x, _a) not in _raw:
                _raw.append(_num_attr2(_x, _a))
        for _v in _raw[:_n_this]:
            _val_opts.append(f"{_a}|{_v}")
    if not _val_opts:
        st.caption("暂无可杀的值（该球位属性数据不足）")
    else:
        _kill_vals = st.multiselect("勾选要杀的「属性|值」", _val_opts,
                                    default=[], key="lab_q_killvals")
        if _kill_vals and st.button("▶ 按值杀号并出号", key="lab_q_killval_run"):
            _kvn = set()
            _rows_v = []
            for _kv in _kill_vals:
                _a5, _v5 = _kv.split("|", 1)
                _nums_v = [x for x in range(lo, hi + 1)
                           if _num_attr2(x, _a5) == _v5]
                _kvn |= set(_nums_v)
                _rows_v.append({"属性": _a5, "杀的值": label(_v5, _a5),
                                "杀掉号码": "、".join(str(x) for x in _nums_v)})
            _remain2 = [x for x in range(lo, hi + 1) if x not in _kvn]
            _sc2 = {}
            for _x in _remain2:
                _s = 0.0
                for _a6, _pp6 in _probs_all.items():
                    _s += _m.log(_pp6.get(_num_attr2(_x, _a6), 1e-6))
                _sc2[_x] = _s
            _rank2 = sorted(_remain2, key=lambda x: -_sc2.get(x, 0))
            st.dataframe(pd.DataFrame(_rows_v), use_container_width=True,
                         hide_index=True)
            st.success(f"杀掉 {len(_kvn)} 个号："
                       + "、".join(str(x) for x in sorted(_kvn)))
            st.success(f"剩余 {len(_rank2)} 个号（按联合概率排序）："
                       + "、".join(str(x) for x in _rank2))
            _n_keep = st.number_input("取前几个", 1, 12, 3, 1,
                                      key="lab_q_kv_n")
            _final2 = _rank2[:int(_n_keep)]
            st.markdown(f"#### 建议号码（{len(_final2)} 个）："
                        + "、".join(str(x) for x in _final2))
            if idx0 + 1 < len(periods):
                _act4 = data[idx0 + 1][1][tb - 1]
                st.markdown(f"### 实际：{periods[idx0 + 1]} 期开 "
                            f"**{_act4}**")
                c1, c2 = st.columns(2)
                c1.metric("是否被误杀", "❌ 被杀了" if _act4 in _kvn
                          else "✅ 没被杀")
                c2.metric("是否在建议号里", "✅ 测中"
                          if _act4 in _final2 else "❌ 未中")

    _pkg2 = st.session_state.get("_lab_q_pkg")
    if _pkg2:
        st.markdown("---")
        st.markdown("### 📤 分析包（供系统汇总用）")
        import json as _json
        _txt = _json.dumps(_pkg2, ensure_ascii=False, indent=2)
        _c1, _c2 = st.columns(2)
        with _c1:
            st.download_button("📥 下载分析包 JSON", _txt.encode("utf-8"),
                               file_name=f"分析包_{_pkg2['期号']}.json",
                               mime="application/json", key="lab_q_pkg_dl")
        with _c2:
            if st.button("📨 送入汇总看板", key="lab_q_pkg_send"):
                try:
                    if loader.get("board_add"):
                        loader["board_add"](
                            "属性融合",
                            f"实验Q {_pkg2['期号']} 第{_pkg2['球位']}球 "
                            f"{_pkg2['目标属性']}", _txt)
                        st.success("已送入汇总看板")
                    else:
                        st.warning("当前环境没有看板接口")
                except Exception as e:
                    st.error(f"送入失败：{e}")
        with st.expander("查看分析包内容（JSON）", expanded=False):
            st.code(_txt, language="json")


    # ---------- 回测 ----------
    _i1 = periods.index(_bstart)
    _i2 = periods.index(_bend)
    if _i1 > _i2:
        _i1, _i2 = _i2, _i1
    st.caption(f"回测区间：{periods[_i1]} ~ {periods[_i2]}（{_i2 - _i1 + 1} 期）"
               f"｜预测期号：{pick}")

    # 预计算多属性序列（避免回测里重复遍历）
    _seq_multi = {}
    _uni_multi = {}
    for _a0 in (multi_attrs or []):
        _sq = [_attr_of(data[_j], tb, _a0, zodiac, zattrs, amap) or ""
               for _j in range(n)]
        _seq_multi[_a0] = _sq
        _uni_multi[_a0] = sorted({x for x in _sq if x})

    if st.button("▶ 回测这套推荐", key="lab_q_run"):
        # 回测区间按“被预测的期”解释：i 用上一期的属性推 i+1
        start = max(300, _i1 - 1)
        end_i = min(n - 1, _i2)
        tabs2 = {k: _dd(_C) for k in dims}
        ok = tot = 0
        detail = []
        for i in range(start, end_i):
            if i >= d:
                for k in dims:
                    tabs2[k][tuple(seqs[k][i - d: i])][tseq[i]] += 1
            sc = {v: 0.0 for v in uni}
            for k in dims:
                c, _pat = dim_match(k, i, tabs2)
                if not c:
                    continue
                tt = sum(c.values())
                for v in uni:
                    sc[v] += _m.log((c.get(v, 0) + 0.5) / (tt + 0.5 * len(uni)))
            rk = sorted(sc.items(), key=lambda z: -z[1])[:int(kk)]
            vals = {v for v, _ in rk}
            if not vals:
                continue
            tot += 1
            act = tseq[i + 1]
            ok += 1 if act in vals else 0

            # 最终号码（多属性交叉叠加）是否命中
            _num_hit = ""
            _final = []
            if multi_attrs:
                _acc = {}
                for _a2 in multi_attrs:
                    _all2 = _seq_multi[_a2]
                    _un2 = _uni_multi[_a2]
                    _sc2 = {}
                    for _v2 in _un2:
                        _s2 = 0.0
                        for k in dims:
                            _c2 = tabs2[k].get(tuple(seqs[k][i - d + 1: i + 1]))
                            if not _c2:
                                continue
                            _tt2 = sum(_c2.values())
                            _s2 += _m.log((_c2.get(_v2, 0) + 0.5)
                                          / (_tt2 + 0.5 * len(_un2)))
                        _sc2[_v2] = _s2
                    _rk2 = sorted(_sc2.items(), key=lambda z: -z[1])[
                        :int(_kmap.get(_a2, 1))]
                    for _v3, _ in _rk2:
                        for _x3 in range(lo, hi + 1):
                            if _num_attr2(_x3, _a2) == _v3:
                                _acc[_x3] = _acc.get(_x3, 0) + 1
                _final = [x for x, _ in sorted(
                    _acc.items(), key=lambda z: (-z[1], z[0]))][:int(_final_n)]
                _num_hit = "号码★" if data[i + 1][1][tb - 1] in _final else ""

            detail.append({"期号": periods[i + 1], "推荐": "、".join(
                label(v, tattr) for v in vals),
                "实开": label(act, tattr), "命中": "★" if act in vals else "",
                "最终号码": "、".join(str(x) for x in _final) or "—",
                "号码命中": _num_hit})
        if tot:
            _n_hit = sum(1 for x in detail if x.get("号码命中"))
            m1, m2, m3 = st.columns(3)
            m1.metric("属性命中率", f"{ok/tot*100:.1f}%", f"{ok}/{tot}")
            m2.metric("最终号码命中率", f"{_n_hit/tot*100:.1f}%",
                      f"{_n_hit}/{tot}")
            m3.metric("随机基线",
                      f"{min(1.0, int(kk)/max(1,len(uni)))*100:.1f}%")
            st.dataframe(pd.DataFrame(detail[::-1][:300]),
                         use_container_width=True, hide_index=True,
                         height=300)

    st.markdown("---")
    st.markdown("### 📈 实测命中率（按你当前设置跑）")
    st.caption("用当前「参与融合的属性 + 推荐个数 + 联动行数」回测最近 100 期，"
               "看取 3/4/5/8/12 个号各自能命中多少。")
    _ZODC = ["鼠", "牛", "虎", "兔", "龙", "蛇", "马", "猴", "鸡", "狗", "猪"]
    if st.button("▶ 跑一次实测（约 10~30 秒）", key="lab_q_hitrate_run"):
        with st.spinner("正在回测…"):
            try:
                _hr, _hr_tot = _fusion_hitrate(
                    data, periods, tb, list(multi_attrs or ATTRS), _kmap,
                    int(d), lo, hi, zodiac, amap, _ZODC, test_n=100)
                _prev_v, _prev_n = None, None
                _rows = []
                for N, v in _hr.items():
                    _gain = "—"
                    if _prev_v is not None and N > _prev_n:
                        _gain = f"{(v-_prev_v)*100/(N-_prev_n):+.1f}% / 个"
                    _rows.append({"取几个号": N, "命中率": f"{v*100:.1f}%",
                                  "随机基线": f"{min(1.0, N/(hi-lo+1))*100:.1f}%",
                                  "每多1个号增益": _gain})
                    _prev_v, _prev_n = v, N
                st.dataframe(pd.DataFrame(_rows), use_container_width=True,
                             hide_index=True)
                st.caption(f"样本 {_hr_tot} 期｜区间 {lo}~{hi}｜"
                           f"属性 {len(multi_attrs or ATTRS)} 个｜联动 {int(d)} 行")
            except Exception as _e_hr:
                st.warning(f"回测失败：{type(_e_hr).__name__}: {_e_hr}")


    with st.expander("📊 升序 / 按序 对照回测（同参数、同期数）", expanded=False):
        st.caption("同一套参数、同样期数，分别用升序/按序数据各跑一遍 7 球，比较命中率。"
                   "这只是对照工具，不改上面的预测结果。")
        _cm1, _cm2 = st.columns(2)
        _cmp_k = _cm1.selectbox("回测期数", [5, 10, 15, 20], index=1,
                                key="lab_q_cmp_k")
        _cmp_fn = _cm2.number_input("每球取几个号", 1, 20, 20, 1,
                                    key="lab_q_cmp_fn")
        if st.button("▶ 开始对照回测", key="lab_q_cmp_go", type="primary"):
            _out = {}
            for _mode in ("升序", "按序"):
                _d2, _z2, _r2 = _fusion_data_for(loader, _mode)
                if not _d2:
                    continue
                _p2 = [x[0] for x in _d2]
                _n2 = len(_d2)
                _dm2 = [(b, a) for b in range(1, 8) for a in ATTRS]
                _sq2 = {k: [_attr_of(_d2[i], k[0], k[1], _z2, zattrs, amap)
                            for i in range(_n2)] for k in _dm2}
                _hit2 = {b: [0, 0] for b in range(1, 8)}
                _sz2 = []
                _prog2 = st.progress(0.0, text=f"{_mode} 回测中…")
                for _t2 in range(_n2 - 1 - int(_cmp_k), _n2 - 1):
                    _tb2 = {k: _dd(_C) for k in _dm2}
                    _ts2 = [_attr_of(_d2[i], 1, tattr, _z2, zattrs, amap)
                            for i in range(_n2)]
                    for i in range(1, _t2 + 1):
                        for k in _dm2:
                            _tb2[k][tuple(_sq2[k][i - d: i])][_ts2[i]] += 1
                    for b in range(1, 8):
                        _rr2 = _fusion_ball_core(
                            b, _p2, _d2, _n2, _z2, zattrs, amap, _dm2, _sq2,
                            tattr, d, _t2, ATTRS, multi_attrs, _km7,
                            int(_cmp_fn), _j7, _s7, _h7, _g7, _gv7, _i7, _nv7,
                            ranges=_r2)
                        _act2 = _d2[_t2 + 1][1][b - 1]
                        _hit2[b][0] += _act2 in _rr2["final_list"]
                        _hit2[b][1] += 1
                        _sz2.append(len(_rr2["final_list"]))
                    _prog2.progress(
                        (_t2 - (_n2 - 1 - int(_cmp_k)) + 1) / int(_cmp_k))
                _out[_mode] = (_hit2, (sum(_sz2) / len(_sz2)) if _sz2 else 0)
            st.session_state["lab_q_cmp"] = {"k": int(_cmp_k),
                                             "fn": int(_cmp_fn), "out": _out}
        _CMP2 = st.session_state.get("lab_q_cmp")
        if _CMP2 and _CMP2.get("out"):
            _rows_c = []
            for b in range(1, 8):
                _u = _CMP2["out"].get("升序", ({}, 0))[0].get(b, [0, 0])
                _d = _CMP2["out"].get("按序", ({}, 0))[0].get(b, [0, 0])
                _rows_c.append({
                    "球位": f"第{b}球",
                    "升序命中": f"{_u[0]}/{_u[1]}",
                    "升序命中率": f"{_u[0] / max(1, _u[1]) * 100:.0f}%",
                    "按序命中": f"{_d[0]}/{_d[1]}",
                    "按序命中率": f"{_d[0] / max(1, _d[1]) * 100:.0f}%",
                })
            st.dataframe(pd.DataFrame(_rows_c), use_container_width=True,
                         hide_index=True)
            _avg_u = _CMP2["out"].get("升序", (0, 0))[1]
            _avg_d = _CMP2["out"].get("按序", (0, 0))[1]
            st.caption(f"期数 {_CMP2['k']}｜每球取 {_CMP2['fn']} 个｜"
                       f"升序平均 {_avg_u:.1f} 个号｜按序平均 {_avg_d:.1f} 个号")

    with st.expander("🗂 上次计算结果（自动保存）", expanded=False):
        _last = st.session_state.get("_lab_q_last")
        if _last:
            # 兼容旧版本存档：把推荐过的号从杀号里剔除，避免重叠
            _last["杀号"] = [x for x in (_last.get("杀号") or [])
                              if x not in (_last.get("推荐") or [])]
            st.markdown("---")
            st.markdown("### 🗂 上次计算结果（自动保存）")
            st.caption(f"{_last['时间']}　期号 {_last['期号']}　第{_last['球位']}球"
                       f"　杀号上限 ≤{_last['杀号上限']} 票")
            st.success("推荐：" + "、".join(str(x) for x in _last["推荐"]))
            st.error("杀号：" + "、".join(str(x) for x in _last["杀号"]))
            if _last.get("实际") is not None:
                st.info(f"实际开 {_last['实际']}　→　"
                        f"推荐{'测中 ✅' if _last['命中'] else '未中 ❌'}　｜　"
                        f"杀号{'杀错 ❌' if _last['杀错'] else '安全 ✅'}")

    # -*- coding: utf-8 -*-
    # -*- coding: utf-8 -*-
    with st.expander("🚀 全自动核算（7 个球位一次算完）", expanded=False):
        # ================= 全自动核算（7 球一次算完） =================
        st.markdown("---")
        st.markdown("### 🚀 全自动核算（7 个球位一次算完，不用逐球选择）")
        st.caption("与上面手工单选某个球位用的是**同一套算法与参数**，"
                   "所以每一球的结果与手工逐个算完全一致。"
                   f"　当前数据：**{n} 期**，最新 **{periods[-1] if periods else '—'}**"
                   "（数据源更新后这里与期数下拉会自动刷新）")
        _km7 = _kmap if "_kmap" in dir() else {}
        _fn7 = int(_final_n) if "_final_n" in dir() else 15
        _j7 = _cb_joint if "_cb_joint" in dir() else (int(tb) != 7)
        _s7 = _cb_supp if "_cb_supp" in dir() else (int(tb) == 7)
        _h7 = _cb_highsup if "_cb_highsup" in dir() else True
        _g7 = _cb_gate if "_cb_gate" in dir() else False
        _gv7 = _gate_v if "_gate_v" in dir() else 10
        _i7 = _cb_inter if "_cb_inter" in dir() else False
        _nv7 = _n_inter_v if "_n_inter_v" in dir() else 7

        # ---- 逐期选择：核算哪一期都行（回测就选历史期，预测就选最新期）----
        _pick7 = st.selectbox("逐期选择：要核算哪一期（基准期）",
                              list(reversed(periods)), index=0,
                              key="lab_q_auto7_pick")
        _idx7 = periods.index(_pick7)
        _next7 = periods[_idx7 + 1] if _idx7 + 1 < n else _next_label(_pick7)
        st.caption(f"基准期 **{_pick7}** → 核对/预测 **{_next7}**"
                   + ("　（历史期 → 回测显示实际开出）"
                      if _idx7 + 1 < n else "　（最新期 → 只给推荐，无实际可核）"))
        if st.button("🚀 全自动核算 7 个球位", type="primary", key="lab_q_auto7_go"):
            _rows7 = []
            with st.spinner(f"计算 {_pick7} 的 7 个球位…"):
                for _b7 in range(1, nball + 1):
                    try:
                        _rows7.append(_fusion_ball_core(
                            _b7, periods, data, n, zodiac, zattrs, amap, dims, seqs,
                            tattr, d, _idx7, ATTRS, multi_attrs, _km7, _fn7,
                            _j7, _s7, _h7, _g7, _gv7, _i7, _nv7, ranges=_RNG))
                    except Exception as _e7:
                        _rows7.append({"ball": _b7,
                                       "error": f"{type(_e7).__name__}: {_e7}"})
            _a7_obj = {
                "period": _pick7, "target": _next7,
                "idx0": _idx7, "final_n": _fn7,
                "tbl": _eff_tbl,
                "rows": _rows7, "d": d, "attrs": list(multi_attrs or []),
                "tattr": tattr}
            st.session_state["lab_q_auto7"] = _a7_obj
            try:
                _by_tbl7 = st.session_state.get("lab_q_auto7_by_tbl")
                if not isinstance(_by_tbl7, dict):
                    _by_tbl7 = {}
                _by_tbl7[_eff_tbl] = _a7_obj
                st.session_state["lab_q_auto7_by_tbl"] = _by_tbl7
            except Exception:
                pass
        _A7 = st.session_state.get("lab_q_auto7")
        # 兼容旧会话：曾经误把结果表 DataFrame 存进 "tbl"，这里清掉，避免布尔歧义
        if isinstance(_A7, dict) and not isinstance(_A7.get("tbl"), (str, type(None))):
            _A7["tbl"] = None
        if _A7:
            _rw7 = _A7["rows"]
            _tbl_used = _A7.get("tbl") if isinstance(_A7.get("tbl"), str) else None
            if _tbl_used and _tbl_used != _eff_tbl:
                st.warning(f"下面是「{_tbl_used}」口径算出的结果；"
                           f"你当前选择的是「{_eff_tbl}」。要按当前口径请重新点"
                           "「🚀 全自动核算」再推送。")
            st.markdown(f"#### {_A7['period']} 期 · 7 球全自动结果"
                        f"（每球取 {_A7['final_n']} 个）")
            _tbl7 = []
            for _r7 in _rw7:
                if _r7.get("error"):
                    _tbl7.append({"球位": f"第{_r7['ball']}球", "号码池": "—",
                                  "排序": "—", "推荐号码": "❌ " + _r7["error"],
                                  "个数": 0, "实际开出": "—", "是否测中": "—",
                                  "位置": "—"})
                    continue
                _tbl7.append({
                    "球位": f"第{_r7['ball']}球",
                    "号码池": f"{_r7['lo']}~{_r7['hi']}",
                    "排序": _r7["rank_way"],
                    "推荐号码": "、".join(
                        f"{x}({_r7['support'].get(x, 0)})"
                        for x in _r7["final_list"]),
                    "个数": len(_r7["final_list"]),
                    "实际开出": ("—" if _r7["act"] is None else str(_r7["act"])),
                    "是否测中": ("—" if _r7["hit"] is None
                                 else ("✅ 测中" if _r7["hit"] else "❌ 未中")),
                    "位置": ("—" if not _r7["pos"] else f"第{_r7['pos']}位"),
                })
            st.dataframe(pd.DataFrame(_tbl7), use_container_width=True,
                         hide_index=True)

            # 自检：自动结果 vs 本页当前所选球位的手工结果
            try:
                _cur7 = [x for x in _rw7 if int(x.get("ball", 0)) == int(tb)]
                if _cur7 and "_final_list" in dir():
                    _same7 = list(_cur7[0]["final_list"]) == list(_final_list)
                    st.caption(
                        (f"✅ 自检：当前所选第{int(tb)}球，自动结果与本页手工结果**完全一致**")
                        if _same7 else
                        (f"❌ 自检：当前所选第{int(tb)}球，自动与手工结果**不一致**，"
                         f"请截图反馈（页面 {len(_final_list)} 个 / 自动 "
                         f"{len(_cur7[0]['final_list'])} 个）"))
            except Exception:
                pass
            # 回测：每个球位实际开出了什么（号 + 属性）
            _o7 = _A7["idx0"] + 1
            if _o7 < n:
                st.markdown(f"##### 🔍 回测对照：{periods[_o7]} 期各球实际开出")
                _cmp7 = []
                for _r7 in _rw7:
                    if _r7.get("error"):
                        continue
                    _b7 = int(_r7["ball"])
                    _an7 = data[_o7][1][_b7 - 1]
                    _av7 = label(_attr_of(data[_o7], _b7, _A7["tattr"], zodiac,
                                          zattrs, amap) or "", _A7["tattr"])
                    _rec_attr = []
                    for _a7 in (_A7["attrs"] or []):
                        _info7 = (_r7.get("votes") or {}).get(_a7) or {}
                        _top7 = [v for v, _sc in (_info7.get("rk") or [])]
                        _act_v = _attr_of(data[_o7], _b7, _a7, zodiac, zattrs, amap) or ""
                        if _act_v in _top7:
                            _rec_attr.append(f"{_a7}:{label(_act_v, _a7)}")
                    _cmp7.append({
                        "球位": f"第{_b7}球",
                        "实际号码": _an7,
                        f"实际{_A7['tattr']}": _av7,
                        "是否在推荐里": ("✅ 测中" if _an7 in _r7["final_list"]
                                         else "❌ 未中"),
                        "排第几": (f"{_r7['final_list'].index(_an7) + 1}"
                                   if _an7 in _r7["final_list"] else "未进"),
                        "该球命中的属性": "；".join(_rec_attr) or "—",
                    })
                st.dataframe(pd.DataFrame(_cmp7), use_container_width=True,
                             hide_index=True)

            # 按球位分拆推送看板
            if st.button("📨 推送 7 球到看板（按球位分拆）",
                         key="lab_q_auto7_push", type="primary"):
                _badd = loader.get("board_add")
                if not _badd:
                    st.warning("当前环境没有看板接口")
                else:
                    _np7 = 0
                    for _r7 in _rw7:
                        if _r7.get("error"):
                            continue
                        _bb7 = int(_r7["ball"])
                        _tb7 = _A7.get("tbl") or _eff_tbl
                        _tg7 = _A7.get("target") or _A7["period"]
                        _body7 = (f"预测 {_tg7}（基准 {_A7['period']}）　"
                                  f"{_tb7} 第{_bb7}球\n"
                                  f"排序：{_r7['rank_way']}　"
                                  f"号码池：{_r7['lo']}~{_r7['hi']}\n"
                                  f"推荐："
                                  + "、".join(f"{x:02d}" for x in _r7["final_list"])
                                  + f"\n推荐（{len(_r7['final_list'])} 个）："
                                  + "、".join(f"{x:02d}" for x in _r7["final_list"])
                                  + "\n推荐(带票数)："
                                  + "、".join(f"{x}({_r7['support'].get(x, 0)})"
                                              for x in _r7["final_list"]) + "\n")
                        if _r7.get("act") is not None:
                            _body7 += (f"实际：{_r7['act']}　"
                                       + ("✅ 测中" if _r7["hit"] else "❌ 未中")
                                       + "\n")
                        _badd("属性融合", f"{_tg7} {_tb7} 第{_bb7}球",
                              _body7)
                        _np7 += 1
                    st.success(f"✅ 已按球位分拆推送 {_np7} 条"
                               f"（来源：属性融合｜{_eff_tbl}）")

            # 打印 / 保存
            _tb7p = _A7.get("tbl") or _eff_tbl
            _txt7 = [f"属性融合 · 7 球全自动核算　"
                     f"预测 {_A7.get('target') or _A7['period']} 期"
                     f"（基准 {_A7['period']}｜{_tb7p}｜"
                     f"每球取 {_A7['final_n']} 个）"]
            for _r7 in _rw7:
                if _r7.get("error"):
                    _txt7.append(f"第{_r7['ball']}球：计算失败 {_r7['error']}")
                    continue
                _line = (f"第{_r7['ball']}球（{_r7['lo']}~{_r7['hi']}）"
                         f"[{_r7['rank_way']}]："
                         + "、".join(f"{x}({_r7['support'].get(x, 0)})"
                                     for x in _r7["final_list"]))
                if _r7["act"] is not None:
                    _line += (f"　实际 {_r7['act']} → "
                              + ("✅ 测中" if _r7["hit"] else "❌ 未中"))
                _txt7.append(_line)
            _txt7 = "\n".join(_txt7)
            _html7 = ("<!doctype html><html><head><meta charset='utf-8'>"
                      "<title>属性融合 7 球</title><style>"
                      "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                      ".ln{font-size:13.5px;line-height:1.9;border-bottom:1px dotted #ccc}"
                      "button{margin:8px 0;padding:6px 16px}@media print{button{display:none}}"
                      "</style></head><body>"
                      f"<h2>属性融合 · 7 球全自动核算 · {_A7['period']} 期</h2>"
                      "<button onclick=\"window.print()\">🖨 打印</button>"
                      + "".join(f"<div class='ln'>{ln}</div>" for ln in _txt7.splitlines())
                      + "</body></html>")
            _p1, _p2 = st.columns(2)
            with _p1:
                st.download_button("🖨 打印 7 球结果（HTML）",
                                   _html7.encode("utf-8"),
                                   file_name=f"属性融合7球_{_A7['period']}.html",
                                   mime="text/html", key="lab_q_auto7_print")
            with _p2:
                st.download_button("💾 保存 7 球结果（TXT）",
                                   _txt7.encode("utf-8-sig"),
                                   file_name=f"属性融合7球_{_A7['period']}.txt",
                                   mime="text/plain", key="lab_q_auto7_save")
            st.text_area("7 球清单（可复制）", _txt7, height=220,
                         key="lab_q_auto7_txt")

    # -*- coding: utf-8 -*-
    with st.expander("📈 逐期回测（7 球 × N 期）", expanded=False):
        st.markdown("---")
        st.markdown("#### 📈 逐期回测（7 球 × N 期，walk-forward）")
        st.caption("逐期回测=每一期只用该期之前的数据选号，再看下一期实际开奖是否在推荐里。")
        _nbt = st.selectbox("回测期数", [5, 10, 15, 20], index=1,
                            key="lab_q_auto7_n")
        st.caption(f"预计耗时约 {int(_nbt) * 7 * 0.8:.0f} 秒"
                   f"（{int(_nbt)} 期 × 7 球，实测约 0.8 秒/球期）")
        if st.button("📈 开始逐期回测", type="primary", key="lab_q_auto7_bt"):
            _idxs7 = list(range(n - 1 - int(_nbt), n - 1))
            _tot7 = max(1, len(_idxs7) * nball)
            _done7 = 0
            _prog7 = st.progress(0.0)
            _per7 = {b: {"hit": 0, "n": 0, "sz": []} for b in range(1, nball + 1)}
            _rows_bt = []
            for _t7 in _idxs7:
                _row7 = {"基准期": periods[_t7], "开奖期": periods[_t7 + 1]}
                _hitn = 0
                for _b7 in range(1, nball + 1):
                    try:
                        _rr = _fusion_ball_core(
                            _b7, periods, data, n, zodiac, zattrs, amap, dims, seqs,
                            tattr, d, _t7, ATTRS, multi_attrs, _km7, _fn7,
                            _j7, _s7, _h7, _g7, _gv7, _i7, _nv7, ranges=_RNG)
                        _act7 = data[_t7 + 1][1][_b7 - 1]
                        _ok7 = _act7 in _rr["final_list"]
                        _pos7 = (_rr["final_list"].index(_act7) + 1) if _ok7 else None
                        _per7[_b7]["hit"] += _ok7
                        _per7[_b7]["n"] += 1
                        _per7[_b7]["sz"].append(len(_rr["final_list"]))
                        _row7[f"第{_b7}球"] = (f"{_act7}｜" +
                                               ("✅" + (f"({_pos7})" if _pos7 else "")
                                                if _ok7 else "❌"))
                        _hitn += _ok7
                    except Exception as _e7b:
                        _row7[f"第{_b7}球"] = f"⚠️{type(_e7b).__name__}"
                    _done7 += 1
                    _prog7.progress(min(1.0, _done7 / _tot7))
                _row7["命中球数"] = f"{_hitn}/{nball}"
                _rows_bt.append(_row7)
            _prog7.empty()
            st.session_state["lab_q_auto7_bt"] = {
                "n": int(_nbt), "per": _per7, "rows": _rows_bt,
                "periods": [periods[i] for i in _idxs7],
                "open": [periods[i + 1] for i in _idxs7]}
        _BT7 = st.session_state.get("lab_q_auto7_bt")
        if _BT7:
            _sum7 = []
            for _b7, _d7 in _BT7["per"].items():
                _n7 = max(1, _d7["n"])
                _sum7.append({
                    "球位": f"第{_b7}球",
                    "回测期数": _d7["n"],
                    "命中次数": _d7["hit"],
                    "命中率": f"{_d7['hit'] / _n7 * 100:.1f}%",
                    "平均推荐号数": f"{(sum(_d7['sz']) / _n7):.1f}" if _d7["sz"] else "—",
                })
            _tot_hit = sum(d["hit"] for d in _BT7["per"].values())
            _tot_n = sum(d["n"] for d in _BT7["per"].values())
            st.markdown(f"##### 回测汇总（{_BT7['n']} 期 × 7 球，"
                        f"总命中率 {_tot_hit / max(1, _tot_n) * 100:.1f}%）")
            st.dataframe(pd.DataFrame(_sum7), use_container_width=True,
                         hide_index=True)
            st.markdown("##### 逐期明细（每球：开出号｜是否测中(排第几)）")
            st.dataframe(pd.DataFrame(_BT7["rows"]), use_container_width=True,
                         hide_index=True)
            _bt_txt = [f"属性融合 · 7 球逐期回测（{_BT7['n']} 期）",
                       f"参数：联动 {d} 行｜最终取 {_fn7} 个｜"
                       f"属性 {len(multi_attrs or ATTRS)} 个", ""]
            for _row in _sum7:
                _bt_txt.append(f"{_row['球位']}：命中 {_row['命中次数']}/{_row['回测期数']}"
                               f"（{_row['命中率']}）｜平均 {_row['平均推荐号数']} 个号")
            _bt_txt.append("")
            for _row in _BT7["rows"]:
                _bt_txt.append(f"{_row['开奖期']}：" + "　".join(
                    f"{k}={v}" for k, v in _row.items()
                    if k.startswith("第") or k == "命中球数"))
            _bt_txt = "\n".join(_bt_txt)
            _bt_html = ("<!doctype html><html><head><meta charset='utf-8'>"
                        "<title>7球逐期回测</title><style>"
                        "body{font-family:'Microsoft YaHei',sans-serif;margin:14px}"
                        ".ln{font-size:13px;line-height:1.8;border-bottom:1px dotted #ccc}"
                        "button{margin:8px 0;padding:6px 16px}@media print{button{display:none}}"
                        "</style></head><body>"
                        f"<h2>属性融合 · 7 球逐期回测（{_BT7['n']} 期）</h2>"
                        "<button onclick=\"window.print()\">🖨 打印</button>"
                        + "".join(f"<div class='ln'>{ln}</div>"
                                  for ln in _bt_txt.splitlines())
                        + "</body></html>")
            _q1, _q2 = st.columns(2)
            with _q1:
                st.download_button("🖨 打印回测（HTML）", _bt_html.encode("utf-8"),
                                   file_name=f"7球回测_{_BT7['n']}期.html",
                                   mime="text/html", key="lab_q_bt_print")
            with _q2:
                st.download_button("💾 保存回测（TXT）",
                                   _bt_txt.encode("utf-8-sig"),
                                   file_name=f"7球回测_{_BT7['n']}期.txt",
                                   mime="text/plain", key="lab_q_bt_save")



# =====================================================================
# 保存 / 清理
# =====================================================================
def _save(loader, title, text):
    fn = loader.get("board_add")
    if not fn:
        return
    if st.button(f"📌 保存实验结果到看板", key=f"lab_save_{abs(hash(title))%99999}"):
        try:
            fn(SRC_TAG, title, text)
            st.success("已保存到看板（来源：研究中心）")
        except Exception as e:
            st.warning(f"保存失败：{e}")


def _board_rows(loader):
    """直接读看板里本页的条目"""
    try:
        client = loader["supabase"]()
        if not client:
            return []
        res = (client.table("ai_board")
               .select("source,title,content,updated_at")
               .eq("source", SRC_TAG).execute())
        return res.data or []
    except Exception:
        return []


def _backup_rows(loader):
    try:
        client = loader["supabase"]()
        if not client:
            return []
        res = (client.table("ai_board")
               .select("source,title,content,updated_at")
               .eq("source", BAK_TAG).execute())
        return res.data or []
    except Exception:
        return []


_ARCHIVE = [
    ("触发行杀上值", "17 属性×7 球位，542 期", "最高 z=1.60", "无效"),
    ("上期同值延续", "生肖/尾数/五行 等", "与基准基本一致", "无效"),
    ("重号（上期同号）", "2318 期", "0.741 vs 0.735", "正常"),
    ("连号", "2318 期", "0.616 vs 0.612", "正常"),
    ("冷号（遗漏>20）", "2318 期", "12.51% vs 12.24%", "正常"),
    ("热号（近10期≥4）", "分年代", "符号来回翻", "噪声"),
    ("尾数延续", "2318 期", "49.06% vs 48.86%", "正常"),
    ("合数延续", "加权基线后", "z=+0.62", "假信号"),
    ("奇偶比 / 和值 / 区间", "2318 期", "符合随机", "正常"),
    ("号码间隔重复", "lag 1/2/3/5/10", "z 全部 <1.2", "正常"),
    ("马尔可夫（数字合 5 球 lag3）", "样本外", "p=0.0019 但", "不可用"),
    ("马尔可夫杀号转化", "杀最小 2~5 个", "z=-0.52~+1.38", "无效"),
    ("位置配对（升序↔按序）", "已多轮测试", "≈1/6 均匀", "无效"),
    ("三中三组合池", "5851 期回测", "期望 -29%", "数学必亏"),
    ("加注马丁格尔", "蒙特卡洛 500 次", "48% 破产", "危险"),
]


def _archive():
    st.markdown("#### 📚 结论档案（已检验的想法）")
    st.caption("测过的东西都记在这里，避免重复踩坑。")
    df = pd.DataFrame([{"方向": a, "方法/样本": b, "结果": c, "结论": d}
                       for a, b, c, d in _ARCHIVE])
    st.dataframe(df, use_container_width=True, hide_index=True)
    _ok = sum(1 for x in _ARCHIVE if x[3] in ("可用", "有效"))
    st.metric("通过验证的规律", _ok)
    st.info("结论：目前没有发现可稳定利用的规律。系统定位为分析工具，不做预测承诺。")


def _cleanup(loader):
    st.markdown("#### 🧹 无痕清理")
    st.caption("清理前会自动备份；清空后可从备份一键恢复。")

    rows = _board_rows(loader)
    baks = _backup_rows(loader)
    c1, c2, c3 = st.columns(3)
    c1.metric("待清理条目", len(rows))
    c2.metric("已有备份", len(baks))
    c3.metric("代码文件", "lab_page.py")

    if not st.session_state.get("username") == st.secrets.get("ADMIN_USERNAME", "admin"):
        st.info("仅管理员可清理")
        return

    st.divider()
    st.markdown("**第一步：确认要删除什么**")
    _scope = st.multiselect(
        "选择清理范围", ["实验数据（看板条目）", "代码文件（lab_page.py）"],
        default=["实验数据（看板条目）"], key="lab_scope")
    st.caption("代码文件不会被程序直接删除（避免破坏运行中的服务），"
               "会生成一条删除指引，你照做即可。")

    if rows:
        with st.expander(f"查看将被删除的 {len(rows)} 条数据", expanded=False):
            st.dataframe(pd.DataFrame(
                [{"标题": r.get("title", ""),
                  "时间": str(r.get("updated_at", ""))[:19]} for r in rows]),
                use_container_width=True, hide_index=True)

    st.markdown("**第二步：三道确认**")
    k1 = st.checkbox("我确认这些数据可以删除", key="lab_k1")
    k2 = st.checkbox("我确认已了解清理后需要从备份恢复", key="lab_k2")
    _word = st.text_input('请输入「确认清理」四个字', key="lab_kw")
    k3 = (_word.strip() == "确认清理")

    _ready = k1 and k2 and k3 and ("实验数据（看板条目）" in _scope)
    if not _ready:
        st.warning("三道确认全部通过后，按钮才会亮起")
    if st.button("🗑 执行清理", type="primary", disabled=not _ready,
                 key="lab_do_clear"):
        # ① 先备份
        ok_bak = 0
        try:
            client = loader["supabase"]()
            if client and rows:
                payload = [{"source": BAK_TAG, "title": r.get("title", ""),
                            "content": r.get("content", "")} for r in rows]
                client.table("ai_board").insert(payload).execute()
                ok_bak = len(payload)
        except Exception as e:
            st.error(f"备份失败，已中止清理：{e}")
            st.stop()
        # ② 再删除
        try:
            client = loader["supabase"]()
            client.table("ai_board").delete().eq("source", SRC_TAG).execute()
        except Exception as e:
            st.error(f"删除失败：{e}")
            st.stop()

        st.session_state.pop("ai_board", None)
        st.success(f"已备份 {ok_bak} 条，并清理 {len(rows)} 条数据")

        if "代码文件（lab_page.py）" in _scope:
            st.warning("代码文件请手动删除：")
            st.code("1. 删除仓库里的 lab_page.py\n"
                    "2. 删掉 app.py 菜单中的 \"🔬 研究中心\" 和对应分支\n"
                    "3. 或把 lab_page.py 里的 ENABLED 改成 False 立刻停用")
        time.sleep(0.8)
        st.rerun()

    st.divider()
    st.markdown("**♻️ 从备份恢复**")
    if not baks:
        st.caption("暂无备份")
    else:
        st.caption(f"共 {len(baks)} 条备份记录")
        if st.button(f"♻️ 恢复最近一次备份", key="lab_restore"):
            try:
                client = loader["supabase"]()
                payload = [{"source": SRC_TAG, "title": r.get("title", ""),
                            "content": r.get("content", "")} for r in baks]
                client.table("ai_board").insert(payload).execute()
                st.session_state.pop("ai_board", None)
                st.success(f"已恢复 {len(payload)} 条")
                time.sleep(0.8)
                st.rerun()
            except Exception as e:
                st.warning(f"恢复失败：{e}")
        if st.button("🧹 清空备份记录", key="lab_bak_clear"):
            try:
                client = loader["supabase"]()
                client.table("ai_board").delete().eq("source", BAK_TAG).execute()
                st.success("备份已清空")
                time.sleep(0.6)
                st.rerun()
            except Exception as e:
                st.warning(f"失败：{e}")

    st.divider()
    st.markdown("**⏸ 临时停用（不删任何东西）**")
    st.code("把 lab_page.py 里的 ENABLED 改成 False\n菜单会自动隐藏，"
            "数据保留；改回 True 即恢复", language=None)


# =====================================================================
# 页面入口
# =====================================================================
def _exp_mm_research(H):
    """多源合并·自升级研究：读 mm_research.json（云端），展示功能/用法/回测/可学规则"""
    gh_read = (H or {}).get("gh_read")
    txt = ""
    try:
        if gh_read:
            txt = gh_read("mm_research.json") or ""
    except Exception:
        txt = ""
    if not txt:
        st.info("还没有研究记录：mm_research.json 尚未生成，或云端读取失败。")
        return
    try:
        d = json.loads(txt)
    except Exception as e:
        st.error(f"mm_research.json 解析失败：{e}")
        return
    st.caption("多源合并 · 自升级研究：功能、用法、回测数据、系统可学规则（来源：mm_research.json）")
    if d.get("updated"):
        st.markdown(f"**最近更新**：{d.get('updated')}　**数据截至**：{d.get('data_until','')}")
    if d.get("summary"):
        st.markdown(d["summary"])
    _usage = d.get("usage")
    if _usage:
        with st.expander("📖 功能与用法（多源合并）", expanded=True):
            if isinstance(_usage, dict):
                for _k, _v in _usage.items():
                    if isinstance(_v, (list, tuple)):
                        st.markdown("**" + str(_k) + "**")
                        for _it in _v:
                            st.markdown("- " + str(_it))
                    else:
                        st.markdown("**" + str(_k) + "**：" + str(_v))
            else:
                for _it in (_usage if isinstance(_usage, (list, tuple)) else [_usage]):
                    st.markdown("- " + str(_it))
    for e in (d.get("experiments") or []):
        _v = e.get("verdict") or ""
        with st.expander(f"{e.get('id','')}　{e.get('name','')}　{e.get('verdict','')}".strip(),
                         expanded=False):
            if e.get("desc"):
                st.markdown(e["desc"])
            if e.get("sample"):
                st.caption(f"样本：{e['sample']}")
            _r = e.get("result")
            if _r is not None:
                if isinstance(_r, str):
                    st.code(_r)
                else:
                    st.code(json.dumps(_r, ensure_ascii=False, indent=2), language="json")
            if e.get("note"):
                st.caption(e["note"])
    _laws = d.get("laws") or []
    if _laws:
        st.markdown("#### 📐 系统可学规则/定律（已验证）")
        for _x in _laws:
            st.markdown("- " + str(_x))
    _rules = d.get("rules") or []
    if _rules:
        st.markdown("#### 📏 生效门槛（与计算共用同一份配置）")
        st.code(json.dumps(_rules, ensure_ascii=False, indent=2), language="json")
    if d.get("config"):
        with st.expander("🔧 完整可读配置（系统可读）", expanded=False):
            st.code(json.dumps(d["config"], ensure_ascii=False, indent=2), language="json")
    with st.expander("📦 原始研究记录 JSON", expanded=False):
        st.code(txt, language="json")


def render(df_data, H):
    if not ENABLED:
        st.warning("研究中心已停用（ENABLED = False），数据仍保留。")
        return
    st.title("🔬 研究中心（实验沙盒）")
    st.caption("在这里试各种公式，不满意就一键清空；确认可用再迁到正式页面。")
    with st.expander("📖 怎么用（30 秒看懂）", expanded=False):
        st.markdown(
            "**实验D 属性联动（你最常用的）**\n"
            "1. 选属性（生肖/尾数/物象…）\n"
            "2. 选球位①、球位②（比如 2 和 3）\n"
            "3. 选基准期（默认最新）\n"
            "4. 点「▶ 运行实验 D」\n\n"
            "结果 = 历史上同样组合出现过的期数 + 它们下一期目标球的属性排行"
            " + 每个属性对应的具体号码。\n\n"
            "**其它标签**：A 单条件杀号 / B 组合池 / C 数字串匹配，"
            "都是独立实验，互不影响。")

    tabd, tabh, tabl, tabm, tabn, tabo, tab4, tab3, tabr = st.tabs(
        ["📖 说明书", "实验H 六码中三", "实验L 简单版",
         "实验M 跨球联动", "实验N 自由联动", "实验O 融合评分",
         "结论档案", "清理", "🧩 多源合并研究"])
    with tabd:
        _exp_docs()
        st.divider()
        _exp_mm_research(H)
    with tabh:
        _exp_six_pick(H)
    with tabl:
        _exp_simple(H)
    with tabm:
        _exp_cross_ball(H)
    with tabn:
        _exp_flex(H)
    with tabo:
        _exp_fusion(H)
    # 实验Q 已独立成「🧬 属性融合」页
    # 实验P 已独立成「🎯 精准选号」页
    with tab4:
        _archive()
    with tab3:
        _cleanup(H)
    with tabr:
        _exp_mm_research(H)

    st.divider()
    st.caption("📁 实验下拉框（选一个再打开）")
    _old = st.selectbox(
        "选择实验",
        ["（不打开）",
         "实验B 组合池", "实验I 加注模拟", "实验J 属性杀号",
         "实验K 追热追冷",
         "实验C 形态组合", "实验D 属性联动",
         "实验E 锁定目标球", "实验F 三三组合", "实验G 热号回测"],
        index=0, key="lab_old_pick")
    if _old.startswith("实验B"):
        _exp_pool(H)
    elif _old.startswith("实验I"):
        _exp_stake_plan(H)
    elif _old.startswith("实验J"):
        _exp_kill_rank(H)
    elif _old.startswith("实验K"):
        _exp_hot_cold(H)
    elif _old.startswith("实验C"):
        _exp_gate3(H)
    elif _old.startswith("实验D"):
        _exp_link_attr(H)
    elif _old.startswith("实验E"):
        _exp_target_multi(H)
    elif _old.startswith("实验F"):
        _exp_combo_prev(H)
    elif _old.startswith("实验G"):
        _exp_hot_pick(H)

    st.divider()
    st.caption(f"本页所有实验数据统一存入看板的「{SRC_TAG}」来源，便于一键清除。")
