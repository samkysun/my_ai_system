# -*- coding: utf-8 -*-
"""全系统统筹内部回测/漏中诊断。

用法（在本地虚拟环境或云端控制台）：
    python fusion_consensus_backtest.py --periods 5
    python fusion_consensus_backtest.py --periods 20 --out 全系统统筹_内测.md

默认带“运行前校对”，逐期核对属性融合原版核心、多维必杀/参考杀/次数>5、
相生相克定义、单球/全源/频率/杀号等，任一期校对不通过会记录并阻止该期。
"""
import argparse
import json
import os
import sys
import time
from collections import Counter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import app_dl as app
import fusion_backtest_engine as fbe
import fusion_consensus_page as fcp


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--periods", type=int, default=5)
    ap.add_argument("--out", default="全系统统筹_内测报告.md")
    ap.add_argument("--no-audit", action="store_true",
                    help="跳过校对，只做速度测试（不建议用于正式结论）")
    args = ap.parse_args()
    periods = fbe.available_periods(app.load_excel_data, "升序")
    targets = periods[-int(args.periods):]
    wx = {"child": dict(app._V_CHILD), "ke": dict(app._V_KE),
          "cross_s": {k: list(v) for k, v in app._CROSS_SHENG.items()},
          "cross_k": {k: list(v) for k, v in app._CROSS_KE.items()}}
    sys_keys = ["attr", "pair", "single", "full", "multi", "freq", "ten",
                "kill", "md", "cross", "unionkill"]
    lbl = {"attr": "属性融合", "pair": "配对", "single": "单球", "full": "全源",
           "multi": "多源", "freq": "频率", "ten": "十套", "kill": "杀号",
           "md": "多维", "cross": "交叉", "unionkill": "并集必杀"}
    total_balls = hit1 = hit2 = 0
    reasons = Counter()
    src_hit = Counter()
    per_ball = Counter()
    ball_n = Counter()
    miss_rows = []
    period_rows = []
    t0 = time.time()
    for pi, target in enumerate(targets, 1):
        print(f"[{pi}/{len(targets)}] {target} ...", flush=True)
        r = fcp._compute(app.load_excel_data, target, False,
                         app._uni_compute, app._uni_multi_detail,
                         app._mm_ten_votes, app._uni_kill_remaining,
                         app._fc_loaders, app._fx_freq_picks,
                         app._mm_freq_ball_set, list(app._BT_OPEN_ATTRS), wx)
        au = r.get("audit") or {}
        if not au.get("ok", False):
            print("  audit failed:", r.get("error"), flush=True)
            period_rows.append((target, "校对未通过", 0, 0))
            continue
        p_hit1 = p_hit2 = 0
        for t in r["tops"]:
            b = t["ball"]
            actual = r["actual"].get(b)
            if actual is None:
                continue
            total_balls += 1
            ball_n[b] += 1
            locks = t["locks"]
            h1 = actual == locks[0] if locks else False
            h2 = actual in locks
            hit1 += int(h1)
            hit2 += int(h2)
            p_hit1 += int(h1)
            p_hit2 += int(h2)
            if h2:
                per_ball[b] += 1
            # 来源覆盖（不把10不中当正向来源）
            hit_sources = []
            for k in sys_keys:
                if b == 7 and k == "pair":
                    continue
                s = (r["sources"].get(k) or {}).get(b) or set()
                if actual in s:
                    src_hit[k] += 1
                    hit_sources.append(lbl[k])
            in_n10 = actual in (r.get("n10", {}).get(b) or set())
            in_bisha = actual in (r.get("md_bisha", {}).get(b) or set())
            in_over5 = actual in (r.get("md_over5", {}).get(b) or set())
            in_ref = actual in (r.get("md_ref", {}).get(b) or set())
            if in_n10:
                reasons["10不中硬剔除"] += 1
            if in_bisha:
                reasons["多维必杀规则"] += 1
            if in_over5:
                reasons["多维被杀>5"] += 1
            if in_ref:
                reasons["多维参考杀(未硬杀)"] += 1
            if not h2:
                # 计算实际号票数
                votes = 0
                for k in sys_keys:
                    if b == 7 and k == "pair":
                        continue
                    if actual in ((r["sources"].get(k) or {}).get(b) or set()):
                        votes += 1
                maxv = 10 if b == 7 else 11
                # 归因：落在哪些锁定/排除层
                why = []
                if in_n10:
                    why.append("10不中")
                if in_bisha or in_over5:
                    why.append("多维必杀")
                if not hit_sources:
                    why.append("无子系统命中")
                elif votes < maxv - 2:
                    why.append(f"票数低({votes}/{maxv})")
                else:
                    why.append(f"票数不低但被同票规则/仅取前2({votes}/{maxv})")
                reasons["漏中:" + "；".join(why)] += 1
                miss_rows.append({
                    "期": target, "球": b, "实际": actual,
                    "锁定": "/".join(f"{x:02d}" for x in locks),
                    "实际票数": votes, "最高票": maxv,
                    "命中来源": "、".join(hit_sources) or "无",
                    "排除": "10不中" if in_n10 else ("多维必杀" if (in_bisha or in_over5) else "—"),
                    "漏中原因": "；".join(why),
                })
        period_rows.append((target, "通过", p_hit1, p_hit2))
        print(f"  audit OK; top1={p_hit1} top2={p_hit2}", flush=True)
    elapsed = time.time() - t0
    lines = []
    lines.append("# 全系统统筹内部回测 / 漏中诊断")
    lines.append("")
    lines.append(f"期数：{len(targets)}；球位次数：{total_balls}；耗时：{elapsed:.1f}秒")
    lines.append("")
    lines.append("## 汇总")
    lines.append("")
    lines.append(f"- 主锁命中率：{hit1}/{total_balls} = {hit1/max(1,total_balls)*100:.2f}%")
    lines.append(f"- 两码命中率：{hit2}/{total_balls} = {hit2/max(1,total_balls)*100:.2f}%")
    lines.append("- 注：每球“两码命中率”是实际号落在主锁/次锁任一个；不是两码全中。")
    lines.append("")
    lines.append("## 按球位")
    lines.append("")
    lines.append("| 球位 | 次数 | 两码命中 | 命中率 |")
    lines.append("|---|---:|---:|---:|")
    for b in range(1, 8):
        n0 = ball_n[b]
        lines.append(f"| 升{b} | {n0} | {per_ball[b]} | {per_ball[b]/max(1,n0)*100:.1f}% |")
    lines.append("")
    lines.append("## 子系统覆盖到实际号的次数")
    lines.append("")
    lines.append("| 子系统 | 覆盖次数 | 覆盖率 |")
    lines.append("|---|---:|---:|")
    for k in sys_keys:
        lines.append(f"| {lbl[k]} | {src_hit[k]} | {src_hit[k]/max(1,total_balls)*100:.1f}% |")
    lines.append("")
    lines.append("## 漏中原因（粗分类）")
    lines.append("")
    lines.append("| 原因 | 次数 |")
    lines.append("|---|---:|")
    for k, v in reasons.most_common():
        lines.append(f"| {k} | {v} |")
    lines.append("")
    lines.append("## 逐期结果")
    lines.append("")
    lines.append("| 期 | 校对 | 主锁命中 | 两码命中 |")
    lines.append("|---|---|---:|---:|")
    for row in period_rows:
        lines.append(f"| {row[0]} | {row[1]} | {row[2]} | {row[3]} |")
    lines.append("")
    lines.append("## 漏中明细")
    lines.append("")
    lines.append("| 期 | 球 | 实际 | 原锁定 | 实际票数 | 命中来源 | 排除层 | 漏中原因 |")
    lines.append("|---|---:|---:|---|---:|---|---|---|")
    for row in miss_rows:
        lines.append(f"| {row['期']} | {row['球']} | {row['实际']:02d} | {row['锁定']} | "
                     f"{row['实际票数']} | {row['命中来源']} | {row['排除']} | {row['漏中原因']} |")
    out = os.path.join(HERE, args.out)
    open(out, "w", encoding="utf-8").write("\n".join(lines))
    print("written:", out, flush=True)
    print(f"主锁 {hit1}/{total_balls}  两码 {hit2}/{total_balls}", flush=True)


if __name__ == "__main__":
    main()
