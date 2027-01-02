# -*- coding: utf-8 -*-
"""升序×按序 球位配对页：读取看板/粘贴两张属性融合推荐表，按支持度过滤后取交集。"""
import base64
import html as _html
import re
from collections import Counter

import streamlit as st

import fusion_backtest_engine as _fbe

# 升序球位经验区间（与属性融合页一致）
RANGES = {1: (1, 20), 2: (3, 27), 3: (8, 35), 4: (14, 42),
          5: (20, 47), 6: (30, 49), 7: (1, 49)}


def parse_table(text):
    """解析 第N球...：2(15)、3(14)... 格式；返回 {ball: {num: support}}。"""
    out = {}
    text = text or ""
    for m in re.finditer(r"第\s*([1-7])\s*球(.*?)(?=第\s*[1-7]\s*球|\Z)", text, re.S):
        ball = int(m.group(1))
        block = m.group(2)
        if "：" in block:
            body = block.split("：", 1)[1]
        elif ":" in block:
            body = block.split(":", 1)[1]
        else:
            body = block
        pairs = re.findall(r"(\d{1,2})\s*[（(]\s*(\d+)\s*[）)]", body)
        d = {}
        for ns, ss in pairs:
            n, s = int(ns), int(ss)
            if 1 <= n <= 49 and 0 <= s <= 30:
                d[n] = max(d.get(n, 0), s)
        if d:
            out[ball] = d
    return out


def match_tables(up_text, de_text, min_sup=10, max_sup=20, use_ranges=True):
    """返回解析后的两表与6×6交集；支持度在两边都需达到范围。"""
    up = parse_table(up_text)
    de = parse_table(de_text)
    result = {}
    for a in range(1, 7):
        lo, hi = RANGES[a]
        ua = {n: s for n, s in (up.get(a) or {}).items()
              if min_sup <= s <= max_sup and (not use_ranges or lo <= n <= hi)}
        row = {}
        for b in range(1, 7):
            db = {n: s for n, s in (de.get(b) or {}).items()
                  if min_sup <= s <= max_sup}
            common = sorted(set(ua) & set(db))
            row[b] = [(n, ua[n], db[n]) for n in common]
        result[a] = row
    return up, de, result


def table_from_auto(obj):
    """把属性融合1的 7 球全自动结果对象还原成可粘贴的推荐表文本。"""
    if not isinstance(obj, dict) or not obj.get("rows"):
        return ""
    lines = [f"属性融合 · 7 球全自动核算　预测 {obj.get('target')} 期"
             f"（基准 {obj.get('period')}｜{obj.get('tbl')}｜"
             f"每球取 {obj.get('final_n')} 个）"]
    for r in obj.get("rows") or []:
        if not isinstance(r, dict) or r.get("error"):
            continue
        ball = r.get("ball")
        if ball is None:
            continue
        sup = r.get("support") or {}
        final = r.get("final_list") or []
        lines.append(
            f"第{ball}球（{r.get('lo')}~{r.get('hi')}）[{r.get('rank_way')}]："
            + "、".join(f"{x}({sup.get(x, 0)})" for x in final))
    return "\n".join(lines)


def board_tables(board):
    """从看板 source=属性融合（不是属性融合Ⅱ）读取各期、各方向、各球位的带票数推荐。"""
    out = {}
    for e in board or []:
        if str(e.get("source") or "").strip() != "属性融合":
            continue
        title = str(e.get("title") or "")
        text = str(e.get("text") or e.get("content") or "")
        mt = re.search(r"目标期\s*(\d{7})", title) or re.search(r"(?:预测|目标期)\s*(\d{7})", text)
        if not mt:
            continue
        target = mt.group(1)
        if "按序 第" in title or "按序" in title:
            side = "按序"
        elif "升序 第" in title or "升序" in title:
            side = "升序"
        elif "按序" in text:
            side = "按序"
        elif "升序" in text:
            side = "升序"
        else:
            continue
        mb = re.search(r"第\s*([1-7])\s*球", title) or re.search(r"第\s*([1-7])\s*球", text)
        if not mb:
            continue
        ball = int(mb.group(1))
        sm = re.search(r"推荐\s*[（(]\s*带票数\s*[）)]\s*[：:]\s*([^\n]+)", text)
        if not sm:
            continue
        pairs = [(int(n), int(s)) for n, s in
                 re.findall(r"(\d{1,2})\s*[（(]\s*(\d+)\s*[）)]", sm.group(1))]
        if not pairs:
            continue
        rm = re.search(r"号码池\s*[：:]\s*(\d+)\s*[~～\-]\s*(\d+)", text)
        lo, hi = (int(rm.group(1)), int(rm.group(2))) if rm else RANGES[ball]
        rank = "联合概率"
        rk = re.search(r"排序\s*[：:]\s*([^\s　]+)", text)
        if rk:
            rank = rk.group(1)
        base = ""
        bm = re.search(r"基准(?:期)?\s*[：:]?\s*(\d{7})", text)
        if bm:
            base = bm.group(1)
        ent = out.setdefault(target, {"base": base, "升序": {}, "按序": {}})
        if base and not ent.get("base"):
            ent["base"] = base
        ent[side][ball] = {"pairs": pairs, "lo": lo, "hi": hi, "rank": rank}
    return out


def board_table_text(bt, target, side):
    ent = (bt or {}).get(target) or {}
    balls = ent.get(side) or {}
    if not balls:
        return ""
    lines = [f"属性融合 · 7 球全自动核算　预测 {target} 期"
             f"（基准 {ent.get('base', '')}｜{side}｜每球取 20 个）"]
    for b in range(1, 8):
        d = balls.get(b)
        if not d:
            continue
        pairs = "、".join(f"{n}({s})" for n, s in d.get("pairs") or [])
        lines.append(f"第{b}球（{d['lo']}~{d['hi']}）[{d['rank']}]：{pairs}")
    return "\n".join(lines)


def _common_numbers(result, a):
    sets = [{n for n, _, _ in result[a][b]} for b in range(1, 7)]
    return sorted(set.intersection(*sets)) if sets else []


def _freq_info(up, result, a, min_sup, max_sup, use_ranges):
    from collections import Counter
    cnt = Counter()
    for b in range(1, 7):
        for n, _, _ in result[a][b]:
            cnt[n] += 1
    vals = list(cnt.values())
    maxf = max(vals) if vals else 0
    minp = min(vals) if vals else 0
    max_nums = sorted(n for n, c in cnt.items() if c == maxf) if maxf else []
    min_nums = sorted(n for n, c in cnt.items() if c == minp) if minp else []
    lo, hi = RANGES[a]
    cand = {n for n, s in (up.get(a) or {}).items()
            if min_sup <= s <= max_sup and (not use_ranges or lo <= n <= hi)}
    zero_cand = sorted(cand - set(cnt))
    zero_all = sorted(set(range(lo, hi + 1)) - set(cnt))
    out_support = sorted(set(range(lo, hi + 1)) - cand)
    empty_pairs = [b for b in range(1, 7) if not result[a][b]]
    return {"max": maxf, "max_nums": max_nums, "min": minp,
            "min_nums": min_nums, "zero_cand": zero_cand,
            "zero_all": zero_all, "out_support": out_support,
            "empty_pairs": empty_pairs, "cnt": cnt}


def _freq_dist_text(inf):
    cnt = inf.get("cnt") or {}
    parts = []
    for c in range(6, 0, -1):
        ns = sorted(n for n, v in cnt.items() if v == c)
        parts.append(f"{c}次：" + ("、".join(f"{n:02d}" for n in ns) if ns else "无"))
    return "；".join(parts)


def _result_text(up, de, result, min_sup, max_sup, use_ranges):
    lines = [f"升序×按序配对　支持度 {min_sup}~{max_sup}"
             + ("　剔除升序区间外" if use_ranges else ""),
             "括号=升序支持/按序支持", ""]
    for a in range(1, 7):
        lo, hi = RANGES[a]
        lines.append(f"升{a}（{lo}~{hi}）")
        for b in range(1, 7):
            vals = result[a][b]
            if vals:
                txt = "、".join(f"{n:02d}({su}/{sd})" for n, su, sd in vals)
            else:
                txt = "无"
            lines.append(f"  升{a}：按{b}：{txt}")
        lines.append("")
    lines.append("六组共有交集数字（按1~按6都出现）")
    for a in range(1, 7):
        cm = _common_numbers(result, a)
        lines.append(f"升{a}：" + ("、".join(f"{n:02d}" for n in cm) if cm else "无"))
    lines.append("")
    lines.append("出现次数统计（按1~按6）")
    for a in range(1, 7):
        inf = _freq_info(up, result, a, min_sup, max_sup, use_ranges)
        def _ns(xs):
            return "、".join(f"{n:02d}" for n in xs) if xs else "无"
        lines.append(
            f"升{a}：最多{inf['max']}次({_ns(inf['max_nums'])})；"
            f"有出现中最少{inf['min']}次({_ns(inf['min_nums'])})；"
            f"区间内0次({_ns(inf['zero_all'])})；"
            f"升序候选内0次({_ns(inf['zero_cand'])})；"
            f"空交集({('按' + '、按'.join(str(b) for b in inf['empty_pairs'])) if inf['empty_pairs'] else '无'})")
        lines.append(f"  升{a}完整分布：" + _freq_dist_text(inf))
    return "\n".join(lines)


def _bt_table_text(pd, target, side):
    base = pd.get("base", "")
    sdata = pd.get(side) or {}
    lines = [f"属性融合1（原版）· 1~6 球全自动核算　预测 {target} 期"
             f"（基准 {base}｜{side}｜每球取 20 个）"]
    for b in range(1, 7):
        d = sdata.get(b) or sdata.get(str(b)) or {}
        if not d:
            continue
        sup = d.get("support") or {}
        full = d.get("full") or []
        lines.append(
            f"第{b}球（{d.get('lo')}~{d.get('hi')}）[{d.get('rank_way', '')}]："
            + "、".join(f"{x}({sup.get(x, 0)})" for x in full))
    return "\n".join(lines)


def _bt_intersection_text(pd):
    lines = []
    for a in range(1, 7):
        sets = []
        for b in range(1, 7):
            s = (pd.get("intersections") or {}).get(str(a), {}).get(str(b), [])
            sets.append(set(s))
        cm = sorted(set.intersection(*sets)) if sets else []
        freq = (pd.get("freq") or {}).get(str(a), 0)
        act = (pd.get("actual") or {}).get(str(a), "")
        _atxt = "未开奖" if act is None or str(act) == "" else f"{int(act):02d}"
        lines.append(f"升{a}（实际 {_atxt}，出现 {freq}/6；六组共有："
                     + ("、".join(f"{x:02d}" for x in cm) if cm else "无") + "）")
        for b in range(1, 7):
            s = (pd.get("intersections") or {}).get(str(a), {}).get(str(b), [])
            lines.append(f"  升{a}：按{b}：" + ("、".join(f"{x:02d}" for x in s) if s else "无"))
    return "\n".join(lines)


def _hl_nums(xs, actual):
    """把实际开奖号高亮；只用于逐期回测明细。"""
    try:
        act = int(actual) if actual is not None and str(actual) != "" else None
    except Exception:
        act = None
    if not xs:
        return "无"
    out = []
    for x in sorted(xs):
        if act is not None and int(x) == act:
            out.append(
                f"<span style='background-color:#ffe58f;color:#b00020;"
                f"font-weight:800;padding:0 3px;border-radius:3px'>{int(x):02d}</span>")
        else:
            out.append(f"{int(x):02d}")
    return "、".join(out)


def _dist_counts_text(pair_sets, actual):
    """六个配对的号码出现次数分布：号码（出现次数），按6→1次分组。"""
    cnt = Counter()
    for s in (pair_sets or []):
        for x in (s or []):
            cnt[int(x)] += 1
    try:
        act = int(actual) if actual is not None and str(actual) != "" else None
    except Exception:
        act = None
    parts = []
    for c in range(6, 0, -1):
        ns = sorted(x for x, v in cnt.items() if v == c)
        if not ns:
            continue
        items = []
        for x in ns:
            if act is not None and x == act:
                items.append(
                    f"<span style='background-color:#ffe58f;color:#b00020;"
                    f"font-weight:800;padding:0 3px;border-radius:3px'>"
                    f"{x:02d}</span>（{c}）")
            else:
                items.append(f"{x:02d}（{c}）")
        parts.append("、".join(items))
    if not parts:
        return "无"
    if len(parts) == 1:
        return parts[0]
    return parts[0] + "：" + "；".join(parts[1:])


def _dist_counts_plain(pair_sets):
    cnt = Counter()
    for s in (pair_sets or []):
        for x in (s or []):
            cnt[int(x)] += 1
    parts = []
    for c in range(6, 0, -1):
        ns = sorted(x for x, v in cnt.items() if v == c)
        if ns:
            parts.append("、".join(f"{x:02d}（{c}）" for x in ns))
    if not parts:
        return "无"
    if len(parts) == 1:
        return parts[0]
    return parts[0] + "：" + "；".join(parts[1:])


def _multi_pair_plain(mres, target):
    L = [f"【{target}期 多维分析升序×按序 6×6交集】"]
    for a in range(1, 7):
        Mu = (mres.get("up") or {}).get(a, set())
        for b in range(1, 7):
            Mb = (mres.get("de") or {}).get(b, set())
            s = sorted(set(Mu) & set(Mb))
            L.append(f"升{a}（多维）：按{b}：" +
                     ("、".join(f"{x:02d}" for x in s) if s else "无"))
    return "\n".join(L)


def _print_period_text(sp, target, src, mres, P, F, S, M, I,
                       use_f, use_s, use_md, src_w, src_k, no10=False,
                       use_mu=False, MU=None, use_f2=False, F2=None):
    """逐期回测/预测结果的可打印纯文本。"""
    names = ["P(配对并集)"]
    if use_f:
        names.append(f"频率{int(src_k)}码")
    if use_s:
        names.append("单球推演")
    if use_md:
        names.append("多维配对")
    if use_mu:
        names.append("升序多维分析")
    if use_f2:
        names.append("属性融合Ⅱ20号")
    if no10:
        names.append("剔除10不中")
    chosen = " + ".join(names)
    L = ["属性融合1（原版）· 逐期回测/预测",
         f"对象期：{target}（基准 {sp.get('base', '')}）",
         f"参与交集：{chosen}",
         f"频率参数：窗口 {int(src_w)} 期，全局前 {int(src_k)} 码（按球位池裁剪）"]
    if use_f:
        L.append("")
        L.append("出现次数统计（升1~升6）：（按1~按6）")
        for a in range(1, 7):
            sets_a = []
            for b in range(1, 7):
                sets_a.append((sp.get("intersections") or {}).get(str(a), {})
                              .get(str(b), []))
            act = (src.get("actual") or {}).get(a)
            L.append(f"{target}期：升{a}完整分布：" + _dist_counts_plain(sets_a))
            L.append(f"{target}期频率预测升序{a}球：" +
                     ("、".join(f"{x:02d}" for x in sorted(F.get(a, set())))
                      if F.get(a) else "无"))
            if act is not None:
                L.append(f"  实际：{int(act):02d}")
    L.append("")
    L.append(f"来源交集结果（{chosen}）")
    for a in range(1, 7):
        act = (src.get("actual") or {}).get(a)
        L.append(f"升{a}：" + ("、".join(f"{x:02d}" for x in sorted(I.get(a, set())))
                              if I.get(a) else "无")
                 + (f"（{len(I.get(a, set()))}个）" if I.get(a) else ""))
        if act is not None:
            L.append("  实际：" + f"{int(act):02d}" +
                     (" → ✅ 命中" if int(act) in I.get(a, set()) else " → ❌ 未中"))
        else:
            L.append("  实际：未开奖")
    L.append("")
    L.append("来源号码")
    for a in range(1, 7):
        L.append(f"升{a} P：" + ("、".join(f"{x:02d}" for x in sorted(P.get(a, set()))) or "无"))
        if use_f:
            L.append(f"升{a} 频率：" + ("、".join(f"{x:02d}" for x in sorted(F.get(a, set()))) or "无"))
        if use_s:
            L.append(f"升{a} 单球推演：" + ("、".join(f"{x:02d}" for x in sorted(S.get(a, set()))) or "无"))
        if use_md:
            L.append(f"升{a} 多维M：" + ("、".join(f"{x:02d}" for x in sorted(M.get(a, set()))) or "无"))
        if use_mu:
            L.append(f"升{a} 升序多维分析：" + ("、".join(f"{x:02d}" for x in sorted((MU or {}).get(a, set()))) or "无"))
        if use_f2:
            L.append(f"升{a} 属性融合Ⅱ20号：" + ("、".join(f"{x:02d}" for x in sorted((F2 or {}).get(a, set()))) or "无"))
    L.append("")
    L.append("【属性融合配对 6×6交集】")
    L.append(_bt_intersection_text(sp))
    if use_md and mres:
        L.append("")
        L.append(_multi_pair_plain(mres, target))
    return "\n".join(L)


def _target_of(text):
    m = re.search(r"预测\s*(\d{7})", str(text or ""))
    return m.group(1) if m else ""


def _print_pf_text(target, P, F, actual, n10=None, mu=None, f2=None):
    """P（属性融合配对并集）∩ 频率39码 的逐球位可打印文本。"""
    L = ["属性融合1（原版）· 升序 × 按序 球位配对",
         f"P ∩ 频率预测39码 交集号码（{target}期）"
         + ("（已剔除10不中）" if n10 else "")
         + ("（已按升序多维分析筛选）" if mu else "")
         + ("（已按属性融合Ⅱ20号筛选）" if f2 else ""), ""]
    for a in range(1, 7):
        s = sorted(set(P.get(a) or set()) & set(F.get(a) or set()))
        if f2:
            s = [x for x in s if x in set((f2 or {}).get(a, set()))]
        if mu:
            s = [x for x in s if x in set((mu or {}).get(a, set()))]
        if n10:
            s = [x for x in s if x not in set(n10.get(a) or [])]
        L.append(f"升{a}：" + ("、".join(f"{x:02d}" for x in s) if s else "无")
                 + (f"（{len(s)}个）" if s else ""))
        act = (actual or {}).get(a)
        if act is not None:
            L.append(f"  实际：{int(act):02d}"
                     + ("  ✅ 命中" if int(act) in s else "  ❌ 未中"))
        else:
            L.append("  实际：未开奖")
    L += ["", "P=升a与按1~按6六个球位交集的并集；"
              "频率39码=近1000期全部7球统一计数取前39，再按本球位池裁剪。"]
    return "\n".join(L)


def _print_html(text, target=""):
    safe = _html.escape(str(text or ""))
    head = ("属性融合1（原版）· 升序 × 按序 球位配对"
            + (f"（目标期 {target}）" if target else ""))
    return ("<!doctype html><html><head><meta charset='utf-8'>"
            "<title>升序按序配对</title><style>"
            "@page{margin:14mm}body{font-family:'Microsoft YaHei',Consolas,monospace;"
            "margin:0;padding:16px;font-size:13px;line-height:1.55}"
            "h2{font-size:18px;margin:0 0 10px}"
            "pre{white-space:pre-wrap;word-break:break-all;margin:0}"
            "@media print{button{display:none}}"
            "</style></head><body>"
            f"<h2>{_html.escape(head)}</h2>"
            "<p><button onclick='window.print()'>🖨 打印</button></p>"
            f"<pre>{safe}</pre></body></html>")


def _inline_print(html_text, key="fm_match_print"):
    """点按钮直接调浏览器打印；HTML 也可单独下载。"""
    import streamlit.components.v1 as components

    b64 = base64.b64encode(str(html_text).encode("utf-8")).decode("ascii")
    components.html(f"""
    <div style="text-align:center">
      <button onclick="printNow()" style="width:100%;padding:11px;background:#0284c7;
        color:#fff;border:0;border-radius:6px;cursor:pointer;font-size:15px;
        font-weight:700">🖨️ 打印当前配对结果（含升序/按序支持度）</button>
    </div>
    <script>
    function b64DecodeUnicode(str) {{
      return decodeURIComponent(Array.prototype.map.call(atob(str), function(c) {{
        return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
      }}).join(''));
    }}
    function printNow() {{
      var h = b64DecodeUnicode('{b64}');
      var f = document.createElement('iframe');
      f.style.position='fixed'; f.style.right='0'; f.style.bottom='0';
      f.style.width='0'; f.style.height='0'; f.style.border='0';
      document.body.appendChild(f);
      var d = f.contentWindow.document;
      d.open(); d.write(h); d.close();
      setTimeout(function() {{ f.contentWindow.focus(); f.contentWindow.print(); }}, 400);
    }}
    </script>
    """, height=72, scrolling=False)


def render(board_loader=None, data_loader=None):
    # 通过 session 传单球推演接口，避免 app/page 加载时序导致的参数不匹配
    uni_compute = st.session_state.get("_fm_uni_compute")
    md_detail = st.session_state.get("_fm_md_detail")
    st.title("🔗 属性融合1（原版）· 升序 × 按序 球位配对")
    st.caption("可直接在下方「逐期回测」选择期号：系统自动提取属性融合1（原版）"
               "该期的升序/按序两套结果并配对，不必先去属性融合页，也不必提取看板资料。"
               "上方仍保留看板/手动输入作为可选。页面按升1~升6 × 按1~按6 取交集，"
               "两边号码需达到支持度范围，默认保留推荐10~15次，并剔除升序球位区间外号码。")

    with st.expander("📘 口径说明", expanded=False):
        st.markdown("""
- 推荐表格式：`第1球（1~20）[联合概率]：2(15)、1(17)、…`；
- 括号里的数字是**被几个属性推荐**（支持度）；
- 先对两张表各自过滤支持度，再取交集；
- 升序球位区间：升1 1~20、升2 3~27、升3 8~35、升4 14~42、升5 20~47、升6 30~49；
- 第7球不参与本页的1~6配对；它只在原页面独立计算；
- 结果括号显示：`号码(升序支持/按序支持)`。
""")

    _board = []
    try:
        _board = (board_loader() if board_loader
                  else st.session_state.get("ai_board") or []) or []
    except Exception:
        _board = st.session_state.get("ai_board") or []
    _bt = board_tables(_board)
    _board_ready = False
    if _bt:
        _targets = sorted(_bt.keys())
        _board_target = st.selectbox("看板期号（属性融合·原版）", _targets,
                                     index=len(_targets) - 1,
                                     key="fm_match_board_target")
        _ent = _bt.get(_board_target) or {}
        _board_up = board_table_text(_bt, _board_target, "升序")
        _board_de = board_table_text(_bt, _board_target, "按序")
        _need = set(range(1, 7))
        _ok_up = _need <= set((_ent.get("升序") or {}).keys())
        _ok_de = _need <= set((_ent.get("按序") or {}).keys())
        if _ok_up and _ok_de:
            _board_ready = True
            st.success(f"已从看板读取属性融合1（原版）两套结果：预测 {_board_target} 期"
                       f"（基准 {_ent.get('base', '')}，升序/按序各7球）。")
            _sig = (_board_target, _board_up, _board_de)
            if st.session_state.get("fm_match_board_sig") != _sig:
                st.session_state["fm_match_board_sig"] = _sig
                st.session_state["fm_match_up"] = _board_up
                st.session_state["fm_match_de"] = _board_de
                st.session_state.pop("fm_match_result", None)
                st.session_state["fm_match_auto_pending"] = True
            st.caption("看板两套结果已自动填入并优先自动配对；"
                       "修改支持度/区间后可点「生成配对」重算。")
        else:
            _miss = []
            if not _ok_up:
                _miss.append("升序")
            if not _ok_de:
                _miss.append("按序")
            st.warning(f"看板期号 {_board_target} 只找到部分属性融合结果，缺少："
                       + "、".join(_miss) + "。请两套都推送看板，或手动粘贴。")
    else:
        st.info("看板里还没有「属性融合」（原版）的推荐条目。"
                "请先在「🧬 属性融合预测」把升序/按序两套结果都推送看板。")

    _by = st.session_state.get("lab_q_auto7_by_tbl") or {}
    _auto_up = table_from_auto(_by.get("升序"))
    _auto_de = table_from_auto(_by.get("按序"))
    if (not _board_ready) and _auto_up and _auto_de:
        _o = _by.get("升序") or {}
        _o2 = _by.get("按序") or {}
        st.success(f"已读取属性融合1（原版）两套结果：预测 {_o.get('target')} 期"
                   f"（基准 {_o.get('period')}，升序/按序各7球）。")
        st.caption("两套结果已自动填入下方输入框；点「生成配对」即可。"
                   "若输入框还是旧期，请点「重新读取两套结果」。")
        if _o.get("target") != _o2.get("target"):
            st.warning("两套结果的预测期不一致：升序="
                       f"{_o.get('target')}，按序={_o2.get('target')}。"
                       "请重新核算同一期。")
        if st.button("🔄 重新读取两套结果", key="fm_match_reload"):
            st.session_state["fm_match_up"] = _auto_up
            st.session_state["fm_match_de"] = _auto_de
            st.rerun()
        # 打开页面时自动填入，不覆盖手动粘贴过的内容
        if not st.session_state.get("fm_match_up"):
            st.session_state["fm_match_up"] = _auto_up
        if not st.session_state.get("fm_match_de"):
            st.session_state["fm_match_de"] = _auto_de
    elif (not _board_ready) and (_auto_up or _auto_de):
        st.info("只检测到一套结果。请在同一会话的「🧬 属性融合预测」页面"
                "切换升序/按序，各点一次「🚀 全自动核算 7 个球位」；"
                "两套都算完后本页会自动读取。也可直接粘贴两表。")

    c1, c2 = st.columns(2)
    with c1:
        up_txt = st.text_area("① 升序推荐表", height=230, key="fm_match_up",
                              placeholder="粘贴以「第1球…」开头的升序整段推荐表")
    with c2:
        de_txt = st.text_area("② 按序推荐表", height=230, key="fm_match_de",
                              placeholder="粘贴以「第1球…」开头的按序整段推荐表")

    c3, c4, c5 = st.columns([1, 1, 2])
    with c3:
        min_sup = st.number_input("支持度下限", 1, 20, 10, 1, key="fm_match_min")
    with c4:
        max_sup = st.number_input("支持度上限", 1, 20, 15, 1, key="fm_match_max",
                                  help="默认15：只取推荐10~15次；若要包含16次以上，把上限调高。")
    with c5:
        st.write("")
        use_ranges = st.checkbox("剔除升序球位区间外的号码", value=True,
                                 key="fm_match_range")

    _auto_pending = bool(st.session_state.pop("fm_match_auto_pending", False))
    if _board_ready and (_auto_pending or not st.session_state.get("fm_match_result")):
        _a_up = parse_table(st.session_state.get("fm_match_up") or _board_up)
        _a_de = parse_table(st.session_state.get("fm_match_de") or _board_de)
        if _a_up and _a_de:
            _, _, _a_res = match_tables(
                st.session_state.get("fm_match_up") or _board_up,
                st.session_state.get("fm_match_de") or _board_de,
                int(min_sup), int(max_sup), bool(use_ranges))
            st.session_state["fm_match_result"] = {
                "up": _a_up, "de": _a_de, "res": _a_res,
                "min": int(min_sup), "max": int(max_sup),
                "range": bool(use_ranges),
                "target": _target_of(st.session_state.get("fm_match_up") or _board_up)
                or _target_of(st.session_state.get("fm_match_de") or _board_de)}

    if st.button("🔗 生成配对", type="primary", key="fm_match_go"):
        up = parse_table(up_txt)
        de = parse_table(de_txt)
        missing_up = [f"升{b}" for b in range(1, 7) if b not in up]
        missing_de = [f"按{b}" for b in range(1, 7) if b not in de]
        if not up or not de:
            st.error("至少有一张表没有解析出号码。请粘贴包含「第1球…：2(15)」的整段推荐表。")
            return
        if missing_up or missing_de:
            st.warning("缺少球位：" + "、".join(missing_up + missing_de)
                       + "；缺失的配对会按空集处理。")
        _, _, result = match_tables(up_txt, de_txt, int(min_sup), int(max_sup),
                                    bool(use_ranges))
        st.session_state["fm_match_result"] = {
            "up": up, "de": de, "res": result, "min": int(min_sup),
            "max": int(max_sup), "range": bool(use_ranges),
            "target": _target_of(up_txt) or _target_of(de_txt)}
        st.success("配对完成：" + "；".join(
            f"升{a}解析{len(up.get(a, {}))}个、按{a}解析{len(de.get(a, {}))}个"
            for a in range(1, 7)))

    saved = st.session_state.get("fm_match_result")
    if saved:
        st.divider()
        for a in range(1, 7):
            lo, hi = RANGES[a]
            st.markdown(f"#### 升{a}（{lo}~{hi}）")
            for b in range(1, 7):
                vals = saved["res"][a][b]
                if vals:
                    txt = "、".join(f"{n:02d}({su}/{sd})" for n, su, sd in vals)
                else:
                    txt = "无"
                st.markdown(f"**升{a}：按{b}**：{txt}")
        st.divider()
        st.markdown("### 六组共有交集数字（按1~按6都出现）")
        for a in range(1, 7):
            cm = _common_numbers(saved["res"], a)
            st.markdown(f"**升{a}**："
                        + ("、".join(f"{n:02d}" for n in cm) if cm
                           else "无")
                        + (f"（{len(cm)}个）" if cm else ""))
        st.markdown("### 出现次数统计（按1~按6）")

        def _ns(xs):
            return "、".join(f"{n:02d}" for n in xs) if xs else "无"

        for a in range(1, 7):
            inf = _freq_info(saved["up"], saved["res"], a,
                             saved["min"], saved["max"], saved["range"])
            _empty = ("按" + "、按".join(str(b) for b in inf["empty_pairs"])
                      if inf["empty_pairs"] else "无")
            st.markdown(
                f"**升{a}**：最多 **{inf['max']}次**（{_ns(inf['max_nums'])}）；"
                f"有出现中最少 **{inf['min']}次**（{_ns(inf['min_nums'])}）；"
                f"区间内0次（{_ns(inf['zero_all'])}）；"
                f"升序候选内0次（{_ns(inf['zero_cand'])}）；"
                f"空交集（{_empty}）")
            st.markdown(f"　**升{a}完整分布**：" + _freq_dist_text(inf))
        st.caption("括号内：升序支持度 / 按序支持度。")
        _ptxt = _result_text(saved["up"], saved["de"], saved["res"],
                             saved["min"], saved["max"], saved["range"])
        _phtml = _print_html(_ptxt, saved.get("target", ""))
        _fc1, _fc2 = st.columns(2)
        with _fc1:
            st.download_button(
                "💾 保存配对结果（TXT）", _ptxt,
                file_name="升序按序配对结果.txt", mime="text/plain",
                key="fm_match_download", use_container_width=True)
        with _fc2:
            st.download_button(
                "🖨 下载可打印 HTML", _phtml.encode("utf-8"),
                file_name="升序按序配对结果.html", mime="text/html",
                key="fm_match_print_dl", use_container_width=True)
        _inline_print(_phtml)

    # ---------------- 逐期回测：按期号自动提取属性融合1原版结果 ----------------
    st.divider()
    st.markdown("## 📅 逐期回测（选择期号，自动提取属性融合1升序/按序）")
    st.caption("不用先去「属性融合」页计算，也不用推送或提取看板资料。"
               "选择期号后，系统自动用属性融合1（原版，d=1、18属性、联合概率+高支持兜底）"
               "提取该期升序/按序两套结果，再做 6×6 配对；不是属性融合Ⅱ。")
    if data_loader is None:
        st.error("当前页面没有数据接口，无法按期号自动提取。")
        _bt_periods = []
    else:
        try:
            _bt_periods = _fbe.available_periods(data_loader, "升序")
        except Exception as _e_ap:
            st.error(f"读取期号列表失败：{type(_e_ap).__name__}: {_e_ap}")
            _bt_periods = []
    _next_lbl = ""
    if _bt_periods:
        try:
            from period_utils import next_period
            _next_lbl = next_period(_bt_periods[-1])
        except Exception:
            _next_lbl = ""
    _next_opt = _next_lbl
    _single_opts = ([_next_opt] if _next_opt else []) + list(reversed(_bt_periods[-800:]))
    # 与多维分析下拉框一致：下一期直接作为普通期号插在最上方，并默认选中
    if _single_opts and st.session_state.get("fm_bt_single_period_v2") not in _single_opts:
        st.session_state["fm_bt_single_period_v2"] = _single_opts[0]
    _single_sel = st.selectbox(
        "选择分析/预测期数（属性融合·原版）", _single_opts,
        index=0 if _single_opts else None,
        key="fm_bt_single_period_v2")
    _single_is_next = bool(_next_opt and _single_sel == _next_opt)
    _single = str(_single_sel) if _single_sel else ""
    if _single:
        if _single_is_next:
            _base_show = _bt_periods[-1] if _bt_periods else ""
        else:
            try:
                _i_show = _bt_periods.index(_single)
                _base_show = _bt_periods[_i_show - 1] if _i_show > 0 else ""
            except Exception:
                _base_show = ""
        st.caption(f"对象期 **{_single}**（基准 {_base_show}）　→ "
                   + ("预测未开奖期" if _single_is_next else "回测该期")
                   + "（用基准期及之前的数据）")
    if _single and data_loader is not None:
        _s_sig = str(st.session_state.get("_data_sig") or "")
        _s_key = (str(_single), bool(_single_is_next), int(min_sup), int(max_sup),
                  bool(use_ranges), _s_sig)
        _s_cache = st.session_state.get("fm_bt_single_cache")
        if not isinstance(_s_cache, dict):
            _s_cache = {}
        if _s_key not in _s_cache:
            try:
                with st.spinner(f"正在提取 {_single} 期升序/按序并配对…"):
                    _s_cache[_s_key] = _fbe.run(
                        data_loader, 1, int(min_sup), int(max_sup),
                        bool(use_ranges),
                        next_period=bool(_single_is_next),
                        target_period=None if _single_is_next else str(_single))
                st.session_state["fm_bt_single_cache"] = _s_cache
            except Exception as _e_sp:
                st.error(f"单期提取失败：{type(_e_sp).__name__}: {_e_sp}")
                _s_cache = None
        _sres = (_s_cache.get(_s_key) if isinstance(_s_cache, dict) else None)
        if _sres:
            _sp = _sres["per_period"].get(str(_single)) or {}
            st.success(f"已自动提取属性融合1两套结果：{_single} 期"
                       f"（基准 {_sp.get('base', '')}）——无需看板资料。")
            _sp_rows = []
            for a in range(1, 7):
                _act_raw = (_sp.get("actual") or {}).get(str(a))
                _sp_rows.append({
                    "球位": f"升{a}",
                    "实际": (f"{int(_act_raw):02d}" if _act_raw is not None
                             else "未开奖"),
                    "出现组数": (_sp.get("freq") or {}).get(str(a), 0),
                    "至少1组": (("✅" if (_sp.get("hit_any") or {}).get(str(a))
                               else "❌") if _act_raw is not None else "—"),
                })
            st.dataframe(_sp_rows, use_container_width=True, hide_index=True)
            with st.expander("查看该期：属性融合1升序推荐表", expanded=False):
                st.code(_bt_table_text(_sp, str(_single), "升序"), language=None)
            with st.expander("查看该期：属性融合1按序推荐表", expanded=False):
                st.code(_bt_table_text(_sp, str(_single), "按序"), language=None)
            with st.expander("查看该期：6×6交集与六组共有", expanded=True):
                st.code(_bt_intersection_text(_sp), language=None)

            st.markdown(f"### 🔁 来源选择与交集（{_single} 期）")
            _SEL_F = "频率预测39码"
            _SEL_S = "单球推演（各球位）"
            _SEL_M = "多维分析升×按配对"
            _SEL_MU = "升序多维分析"
            _SEL_F2 = "属性融合Ⅱ（20号）"
            _pick_src = st.multiselect(
                "选择参与交集的来源（P=配对并集始终保留；其余可不选）",
                [_SEL_F, _SEL_F2, _SEL_S, _SEL_M],
                default=[_SEL_F, _SEL_F2],
                key="fm_src_pick_39_f2")
            _use_f = _SEL_F in _pick_src
            _use_f2 = _SEL_F2 in _pick_src
            _use_s = _SEL_S in _pick_src
            _use_md = _SEL_M in _pick_src
            # 升序多维分析单独勾选，默认勾选
            _use_mu = st.checkbox(
                "启用升序多维分析（勾选后从交集剔除其升序结果之外的号码）",
                value=True, key="fm_use_mu")
            _src_w = 1000
            _src_k = 39
            st.caption("频率预测39码：近1000期升序全部7球统一计数取前39，"
                       "再按各球位区间裁剪。属性融合Ⅱ（20号）：d=1+2按0.6/0.4"
                       "合并概率，每球取联合概率Top20；勾选后从交集剔除其外号码。")
            _src = None
            if _use_s and uni_compute is None:
                st.warning("当前页面未接入单球推演计算接口，无法提取单球推演。")
            else:
                _src_sig = str(st.session_state.get("_data_sig") or "")
                _src_key = (str(_single), int(_src_w), int(_src_k),
                            bool(_use_f), bool(_use_s), True, True,
                            int(min_sup), int(max_sup), bool(use_ranges), _src_sig)
                _src_cache = st.session_state.get("fm_src_cache")
                if not isinstance(_src_cache, dict):
                    _src_cache = {}
                if _src_key not in _src_cache:
                    try:
                        with st.spinner("正在提取所选来源…"):
                            _src_cache[_src_key] = _fbe.sources_for_period(
                                data_loader, _sres, str(_single),
                                freq_w=int(_src_w), freq_k=int(_src_k),
                                freq_global=True, freq_topn=39,
                                uni_compute=uni_compute,
                                use_freq=True,
                                use_single=bool(_use_s), use_no10=True)
                        st.session_state["fm_src_cache"] = _src_cache
                    except Exception as _e_src:
                        st.error(f"来源提取失败：{type(_e_src).__name__}: {_e_src}")
                        _src_cache = None
                _src = (_src_cache.get(_src_key) if isinstance(_src_cache, dict)
                        else None)

            _mres = None
            if _use_md or _use_mu:
                if md_detail is None:
                    st.warning("当前页面未接入多维分析计算接口，无法提取多维分析。")
                else:
                    _md_sig = str(st.session_state.get("_data_sig") or "")
                    _md_key = (str(_single), _md_sig)
                    _md_cache = st.session_state.get("fm_md_cache")
                    if not isinstance(_md_cache, dict):
                        _md_cache = {}
                    if _md_key not in _md_cache:
                        try:
                            with st.spinner("正在提取多维分析升序/按序并做6×6配对…"):
                                _md_cache[_md_key] = _fbe.multi_sets_for_period(
                                    data_loader, str(_single), md_detail)
                            st.session_state["fm_md_cache"] = _md_cache
                        except Exception as _e_md:
                            st.error(f"多维分析提取失败：{type(_e_md).__name__}: {_e_md}")
                            _md_cache = None
                    _mres = (_md_cache.get(_md_key) if isinstance(_md_cache, dict)
                             else None)

            _f2res = None
            if _use_f2:
                _f2_sig = str(st.session_state.get("_data_sig") or "")
                _f2_key = (str(_single), _f2_sig)
                _f2_cache = st.session_state.get("fm_f2_cache")
                if not isinstance(_f2_cache, dict):
                    _f2_cache = {}
                if _f2_key not in _f2_cache:
                    try:
                        with st.spinner("正在提取属性融合Ⅱ（20号）…"):
                            _f2_cache[_f2_key] = _fbe.fusion2_sets_for_period(
                                data_loader, str(_single), 20)
                        st.session_state["fm_f2_cache"] = _f2_cache
                    except Exception as _e_f2:
                        st.error(f"属性融合Ⅱ提取失败：{type(_e_f2).__name__}: {_e_f2}")
                        _f2_cache = None
                _f2res = (_f2_cache.get(_f2_key) if isinstance(_f2_cache, dict)
                          else None)

            if _src:
                _fmt = lambda xs: "、".join(f"{x:02d}" for x in sorted(xs)) or "无"
                if _use_f:
                    st.markdown("### 出现次数统计（升1~升6）：（按1~按6）")
                    for a in range(1, 7):
                        _sets_a = []
                        for b in range(1, 7):
                            _sets_a.append(((_sp.get("intersections") or {})
                                            .get(str(a), {}) or {}).get(str(b), []))
                        _act_a = (_src.get("actual") or {}).get(a)
                        if _act_a is None:
                            _act_a = (_sp.get("actual") or {}).get(str(a))
                        st.markdown(
                            f"**{_single}期：升{a}完整分布**："
                            + _dist_counts_text(_sets_a, _act_a),
                            unsafe_allow_html=True)
                        _fset = (_src.get("freq") or {}).get(a, set())
                        st.markdown(
                            f"**{_single}期频率39码（升序{a}球池内）**："
                            + _hl_nums(_fset, _act_a),
                            unsafe_allow_html=True)
                    st.caption("括号内为该号码在升a与按1~按6六个交集中出现的次数；"
                               "频率39码=近1000期全部7球统一计数取前39，再按本球位池裁剪。")
                _P, _F, _S, _M, _MU, _F2, _I = {}, {}, {}, {}, {}, {}, {}
                for a in range(1, 7):
                    _P[a] = set((_src.get("pair") or {}).get(a, set()))
                    _F[a] = set((_src.get("freq") or {}).get(a, set()))
                    _S[a] = set((_src.get("single") or {}).get(a, set()))
                    _F2[a] = set(((_f2res or {}).get("sets") or {}).get(a, set()))
                    if _mres:
                        _Mu = (_mres.get("up") or {}).get(a, set())
                        _u = set()
                        for b in range(1, 7):
                            _u |= (_Mu & set((_mres.get("de") or {}).get(b, set())))
                        _M[a] = _u
                        _MU[a] = set((_mres.get("up") or {}).get(a, set()))
                    else:
                        _M[a] = set()
                        _MU[a] = set()
                    _cur = set(_P[a])
                    if _use_f:
                        _cur &= _F[a]
                    if _use_s:
                        _cur &= _S[a]
                    if _use_md:
                        _cur &= _M[a]
                    if _use_mu:
                        _cur &= _MU[a]
                    if _use_f2:
                        _cur &= _F2[a]
                    _I[a] = _cur

                # 10不中：页面提供硬剔除开关；默认剔除，取消后看原始交集
                _n10src = _src.get("n10") or {}
                _pf_ex10 = st.checkbox(
                    "剔除10不中（作用于P∩F及各来源交集，默认勾选）",
                    value=True, key="fm_pf_ex10_v2")
                if _pf_ex10:
                    for a in range(1, 7):
                        _I[a] = set(_I[a]) - set(_n10src.get(a) or [])

                # 固定列出 P∩频率39码 交集（不受其它来源勾选影响）
                _PF = {a: set(_P[a]) & set(_F[a]) for a in range(1, 7)}
                _PFshow = {}
                for a in range(1, 7):
                    _x = set(_PF[a])
                    if _use_f2:
                        _x &= set(_F2.get(a) or set())
                    if _use_mu:
                        _x &= set(_MU.get(a) or set())
                    if _pf_ex10:
                        _x -= set(_n10src.get(a) or [])
                    _PFshow[a] = _x
                st.markdown(f"### 🔗 P ∩ 频率预测39码 交集号码（{_single} 期，当前勾选筛选）")
                _pf_txt = _print_pf_text(str(_single), _P, _F,
                                         _src.get("actual") or {},
                                         _n10src if _pf_ex10 else None,
                                         _MU if _use_mu else None,
                                         _F2 if _use_f2 else None)
                _pf_html = _print_html(_pf_txt, str(_single))
                for a in range(1, 7):
                    _pfa = (_src.get("actual") or {}).get(a)
                    _pfs = sorted(_PFshow[a])
                    st.markdown(
                        f"**升{a}**：" + _hl_nums(_pfs, _pfa)
                        + (f"（{len(_pfs)}个）" if _pfs else ""),
                        unsafe_allow_html=True)
                st.caption("该区会随10不中、升序多维分析勾选同步筛选；"
                           "取消对应勾选可查看未筛选的 P∩频率39码。")
                _pfc1, _pfc2 = st.columns(2)
                with _pfc1:
                    st.download_button(
                        "🖨 打印 / 保存 P∩频率39码（HTML）",
                        _pf_html.encode("utf-8"),
                        file_name=f"P_F39_{_single}.html",
                        mime="text/html", key="fm_pf39_print_html",
                        use_container_width=True)
                with _pfc2:
                    st.download_button(
                        "💾 保存 P∩频率39码（TXT）",
                        _pf_txt.encode("utf-8-sig"),
                        file_name=f"P_F39_{_single}.txt",
                        mime="text/plain", key="fm_pf39_print_txt",
                        use_container_width=True)

                _src_rows = []
                for a in range(1, 7):
                    _act = (_src.get("actual") or {}).get(a)
                    _hit = (_act in _I[a]) if _act is not None else None
                    _row = {"球位": f"升{a}", "配对并集P": _fmt(_P[a])}
                    if _use_f:
                        _row["频率39码"] = _fmt(_F[a])
                    if _use_s:
                        _row["单球推演"] = _fmt(_S[a])
                    if _use_md:
                        _row["多维配对M"] = _fmt(_M[a])
                    if _use_mu:
                        _row["升序多维分析"] = _fmt(_MU[a])
                    if _use_f2:
                        _row["属性融合Ⅱ20号"] = _fmt(_F2[a])
                    _row["交集(P∩已选来源)"] = _fmt(_I[a])
                    _row["实际"] = f"{int(_act):02d}" if _act is not None else "—"
                    _row["交集命中"] = ("✅" if _hit else "❌") if _hit is not None else "—"
                    _src_rows.append(_row)
                st.dataframe(_src_rows, use_container_width=True, hide_index=True)

                _chosen = []
                if _use_f:
                    _chosen.append("频率" + str(int(_src_k)) + "码")
                if _use_s:
                    _chosen.append("单球推演")
                if _use_md:
                    _chosen.append("多维配对")
                if _use_mu:
                    _chosen.append("升序多维分析")
                if _use_f2:
                    _chosen.append("属性融合Ⅱ20号")
                if _pf_ex10:
                    _chosen.append("剔除10不中")
                _chosen_txt = " + ".join(_chosen) if _chosen else "无（仅P）"
                for a in range(1, 7):
                    st.markdown(f"**升{a} 交集（P + {_chosen_txt}）**："
                                + _hl_nums(_I[a], (_src.get("actual") or {}).get(a))
                                + (f"（{len(_I[a])}个）" if _I[a] else ""),
                                unsafe_allow_html=True)
                st.caption("P=升a×按1~按6六个交集的并集，始终作为底池；"
                           "未勾选的来源不参与交集。频率39码按基准期前1000期全部7球计数取前39，"
                           "再按球位池裁剪；单球推演按单球推演页默认最终剩余；"
                           "勾选升序多维分析后，交集只保留其升序结果中的号码。"
                           + ("当前各来源交集已剔除10不中。" if _pf_ex10 else
                              "当前未剔除10不中。") )

                if _mres:
                    _mfmt = lambda xs: "、".join(f"{x:02d}" for x in sorted(xs)) or "无"
                    _mrows = []
                    for a in range(1, 7):
                        _act = (_src.get("actual") or {}).get(a)
                        _mrows.append({
                            "球位": f"升{a}",
                            "多维升序": _mfmt((_mres.get("up") or {}).get(a, set())),
                            "多维按序": _mfmt((_mres.get("de") or {}).get(a, set())),
                            "M=升a∩按1~6六组并集": _mfmt(_M[a]),
                            "实际": f"{int(_act):02d}" if _act is not None else "—",
                        })
                    st.markdown(f"#### 📐 多维分析升序 × 按序 6×6配对（{_single} 期）")
                    st.dataframe(_mrows, use_container_width=True, hide_index=True)
                    with st.expander(f"查看 {_single} 期：多维分析升×按 6×6交集",
                                     expanded=True):
                        for a in range(1, 7):
                            _Mu = (_mres.get("up") or {}).get(a, set())
                            _act_m = (_src.get("actual") or {}).get(a)
                            for b in range(1, 7):
                                _Mb = (_mres.get("de") or {}).get(b, set())
                                _s = sorted(set(_Mu) & set(_Mb))
                                _nums_txt = ("、".join(f"{x:02d}" for x in _s)
                                             if _s else "无")
                                _hit_m = False
                                try:
                                    _hit_m = (_act_m is not None
                                              and int(_act_m) in set(_s))
                                except Exception:
                                    _hit_m = False
                                if _hit_m:
                                    st.markdown(
                                        "<div style='background-color:#ffe58f;"
                                        "border-left:4px solid #d97706;padding:4px 8px;"
                                        "border-radius:4px;margin:2px 0'>"
                                        f"<b>升{a}（多维）：按{b}</b>：{_nums_txt}"
                                        "　<span style='color:#b00020;font-weight:700'>"
                                        "✅ 测中</span></div>",
                                        unsafe_allow_html=True)
                                else:
                                    st.markdown(f"**升{a}（多维）：按{b}**：{_nums_txt}")
                    st.caption("多维分析结果=宽池−必杀号−被杀次数>6，再按升序球位区间裁剪；"
                               "M=升a与按1~按6六组交集的并集。")

                st.markdown("### 🖨 打印 / 保存本期结果")
                _period_txt = _print_period_text(
                    _sp, str(_single), _src, _mres, _P, _F, _S, _M, _I,
                    bool(_use_f), bool(_use_s), bool(_use_md),
                    int(_src_w), int(_src_k), no10=bool(_pf_ex10),
                    use_mu=bool(_use_mu), MU=_MU,
                    use_f2=bool(_use_f2), F2=_F2)
                _period_html = _print_html(_period_txt, str(_single))
                _pc1, _pc2 = st.columns(2)
                with _pc1:
                    st.download_button(
                        "💾 保存本期结果（TXT）", _period_txt,
                        file_name=f"配对回测_{_single}.txt", mime="text/plain",
                        key="fm_period_download", use_container_width=True)
                with _pc2:
                    st.download_button(
                        "🖨 下载可打印 HTML", _period_html.encode("utf-8"),
                        file_name=f"配对回测_{_single}.html", mime="text/html",
                        key="fm_period_print_dl", use_container_width=True)
                _inline_print(_period_html, key="fm_period_print")

    st.markdown("### 批量汇总回测（可选）")
    _bt_n = st.selectbox(
        "回测期数（自动提取最近N期）", [10, 20, 50, 100],
        index=None, placeholder="请选择回测期数", key="fm_bt_n")
    if _bt_n:
        if data_loader is None:
            st.error("当前页面没有数据接口，无法自动计算回测。")
        else:
            _bt_sig = str(st.session_state.get("_data_sig") or "")
            _bt_key = (int(_bt_n), int(min_sup), int(max_sup),
                       bool(use_ranges), _bt_sig)
            _bt_cache = st.session_state.get("fm_bt_cache")
            if not isinstance(_bt_cache, dict):
                _bt_cache = {}
            if _bt_key not in _bt_cache:
                try:
                    with st.spinner(f"正在逐期计算最近 {_bt_n} 期并配对…"):
                        _bt_cache[_bt_key] = _fbe.run(
                            data_loader, int(_bt_n), int(min_sup),
                            int(max_sup), bool(use_ranges))
                    st.session_state["fm_bt_cache"] = _bt_cache
                except Exception as _e_bt:
                    st.error(f"回测计算失败：{type(_e_bt).__name__}: {_e_bt}")
                    _bt_cache = None
            _bt = _bt_cache.get(_bt_key) if isinstance(_bt_cache, dict) else None
            if _bt:
                st.success(f"已自动提取属性融合1两套结果：{_bt['start']}～{_bt['end']}，"
                           f"共 {_bt['n_periods']} 期。")
                if st.button("🔄 重新计算回测", key="fm_bt_clear"):
                    try:
                        st.session_state.pop("fm_bt_cache", None)
                    except Exception:
                        pass
                    st.rerun()

                _bt_rows = []
                for s in _bt["summary"]:
                    d = s.get("dist") or {}
                    _bt_rows.append({
                        "升球位": f"升{s['ball']}",
                        "至少1组命中率": f"{s['any_pct']:.2f}%",
                        "六组全中率": f"{s['all6_pct']:.2f}%",
                        "平均出现组数": s["avg"],
                        "0次": d.get("0", 0), "1次": d.get("1", 0),
                        "2次": d.get("2", 0), "3次": d.get("3", 0),
                        "4次": d.get("4", 0), "5次": d.get("5", 0),
                        "6次": d.get("6", 0),
                    })
                st.markdown("### 每个球位的回测汇总")
                st.dataframe(_bt_rows, use_container_width=True, hide_index=True)
                _pp = list(_bt["per_period"].values())
                _all6pos = sum(1 for pd in _pp if all(
                    pd.get("hit_any", {}).get(str(a)) for a in range(1, 7)))
                _anypos = sum(1 for pd in _pp if any(
                    pd.get("hit_any", {}).get(str(a)) for a in range(1, 7)))
                st.caption(f"每期6个球位全部覆盖：{_all6pos}/{_bt['n_periods']}；"
                           f"每期至少一个球位覆盖：{_anypos}/{_bt['n_periods']}。")

                _opts = list(reversed(_bt["periods"]))
                if st.session_state.get("fm_bt_period") not in _opts:
                    st.session_state["fm_bt_period"] = _opts[0]
                _pick = st.selectbox("选择查看哪一期（自动提取该期升序/按序结果）",
                                     _opts, key="fm_bt_period")
                _pd = _bt["per_period"].get(_pick) or {}
                st.markdown(f"#### {_pick} 期 · 该期回测明细")
                _obs = []
                for a in range(1, 7):
                    _obs.append({
                        "球位": f"升{a}",
                        "实际": f"{int(_pd.get('actual', {}).get(str(a), 0)):02d}",
                        "出现组数": _pd.get("freq", {}).get(str(a), 0),
                        "至少1组": "✅" if _pd.get("hit_any", {}).get(str(a))
                        else "❌",
                    })
                st.dataframe(_obs, use_container_width=True, hide_index=True)
                with st.expander("查看该期：属性融合1升序推荐表", expanded=False):
                    st.code(_bt_table_text(_pd, _pick, "升序"), language=None)
                with st.expander("查看该期：属性融合1按序推荐表", expanded=False):
                    st.code(_bt_table_text(_pd, _pick, "按序"), language=None)
                with st.expander("查看该期：6×6交集与六组共有", expanded=True):
                    st.code(_bt_intersection_text(_pd), language=None)
