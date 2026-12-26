# -*- coding: utf-8 -*-
"""升序×按序 球位配对页：粘贴两张属性融合推荐表，按支持度过滤后取交集。"""
import re

import streamlit as st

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
    return "\n".join(lines)


def render():
    st.title("🔗 属性融合1（原版）· 升序 × 按序 球位配对")
    st.caption("本页只做配对，不计算属性融合Ⅱ；请粘贴**属性融合1（原版）**的7球全自动推荐表。"
               "把升序表和按序表分别粘贴进来，页面按 升1~升6 × 按1~按6 取交集。"
               "两边号码都要达到支持度范围；默认保留推荐10~15次，"
               "并剔除升序球位区间外的号码。")

    with st.expander("📘 口径说明", expanded=False):
        st.markdown("""
- 推荐表格式：`第1球（1~20）[联合概率]：2(15)、1(17)、…`；
- 括号里的数字是**被几个属性推荐**（支持度）；
- 先对两张表各自过滤支持度，再取交集；
- 升序球位区间：升1 1~20、升2 3~27、升3 8~35、升4 14~42、升5 20~47、升6 30~49；
- 第7球不参与本页的1~6配对；它只在原页面独立计算；
- 结果括号显示：`号码(升序支持/按序支持)`。
""")

    _by = st.session_state.get("lab_q_auto7_by_tbl") or {}
    _auto_up = table_from_auto(_by.get("升序"))
    _auto_de = table_from_auto(_by.get("按序"))
    if _auto_up and _auto_de:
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
    elif _auto_up or _auto_de:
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
            "max": int(max_sup), "range": bool(use_ranges)}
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
        st.caption("括号内：升序支持度 / 按序支持度。")
        st.download_button(
            "💾 保存配对结果（TXT）",
            _result_text(saved["up"], saved["de"], saved["res"],
                         saved["min"], saved["max"], saved["range"]),
            file_name="升序按序配对结果.txt", mime="text/plain",
            key="fm_match_download")
