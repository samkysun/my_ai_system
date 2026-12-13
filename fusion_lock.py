# -*- coding: utf-8 -*-
"""属性融合代码锁定：计算/校验核心函数源码指纹。

用法：
  python fusion_lock.py            # 打印当前指纹
  python fusion_lock.py --write    # 以当前代码为基线写入 fusion_lock.json
  python fusion_lock.py --check    # 与基线比对（不一致返回码 1）
"""
import hashlib
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
LOCK = os.path.join(HERE, "fusion_lock.json")

# 参与锁定的函数（属性融合的取值与计算核心）
TARGETS = {
    "lab_page.py": ["_attr_of", "_num_attr2", "_load_zodiac",
                    "_load_zodiac_attrs", "_load_attr", "_load_index6",
                    "_fusion_hitrate", "_exp_attr_fusion"],
    "app_dl.py": ["_fx_matrices", "_fx_fuse_picks", "_fx_freq_picks",
                  "_fx_attr"],
}


def _func_src(text, name):
    m = re.search(r"(?m)^def " + re.escape(name) + r"\(", text)
    if not m:
        return None
    start = m.start()
    m2 = re.search(r"(?m)^(def |class )", text[m.end():])
    end = m.end() + m2.start() if m2 else len(text)
    return text[start:end]


def compute():
    out = {}
    for fn, names in TARGETS.items():
        p = os.path.join(HERE, fn)
        if not os.path.exists(p):
            continue
        text = open(p, encoding="utf-8").read()
        for n in names:
            src = _func_src(text, n)
            out[f"{fn}::{n}"] = hashlib.sha256(
                (src or "").encode("utf-8")).hexdigest()[:16]
    digest = hashlib.sha256(
        json.dumps(out, sort_keys=True).encode()).hexdigest()[:16]
    return out, digest


def verify():
    if not os.path.exists(LOCK):
        return None, "缺少 fusion_lock.json"
    base = json.load(open(LOCK, encoding="utf-8"))
    cur, digest = compute()
    if digest == base.get("digest"):
        return True, "一致"
    diff = [k for k in set(cur) | set(base.get("funcs", {}))
            if cur.get(k) != base.get("funcs", {}).get(k)]
    return False, "被改动：" + "、".join(sorted(diff)[:6])


if __name__ == "__main__":
    cur, digest = compute()
    if "--write" in sys.argv:
        json.dump({"funcs": cur, "digest": digest},
                  open(LOCK, "w", encoding="utf-8"),
                  ensure_ascii=False, indent=1)
        print("已写入基线 digest =", digest)
    elif "--check" in sys.argv:
        ok, msg = verify()
        print(("✅ " if ok else "❌ ") + str(msg))
        sys.exit(0 if ok else 1)
    else:
        print(json.dumps(cur, ensure_ascii=False, indent=1))
        print("digest =", digest)
