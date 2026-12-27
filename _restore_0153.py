# -*- coding: utf-8 -*-
"""恢复到 2026-12-28 01:53 的本地系统状态并校验。

用法：
    python _restore_0153.py            # 只恢复本地文件
    python _restore_0153.py --push     # 恢复后再推送 app.py / 模块到云端
"""
import argparse
import hashlib
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BACKUP = os.path.join(HERE, "_backup_restore_20261228_0153")
FILES = [
    "app_dl.py", "fusion_consensus_page.py", "fusion_consensus_backtest.py",
    "fusion_backtest_engine.py", "fusion_match_page.py", "fusion_cross.py",
    "lab_page.py", "fusion_lock.json", "_push_ws.py", "system_tests.py",
    "2026138期_全系统比对与锁定.md", "2026138期_锁定表.csv",
    "全系统统筹_内测报告.md",
]


def md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--push", action="store_true")
    args = ap.parse_args()
    if not os.path.isdir(BACKUP):
        print("备份目录不存在:", BACKUP)
        return 1
    missing = [f for f in FILES if not os.path.exists(os.path.join(BACKUP, f))]
    if missing:
        print("备份不完整，缺少:", "、".join(missing))
        return 2
    print("将恢复到 2026-12-28 01:53 备份：", BACKUP)
    for f in FILES:
        src, dst = os.path.join(BACKUP, f), os.path.join(HERE, f)
        shutil.copy2(src, dst)
        print("已恢复", f, md5(dst))
    print("恢复完成。")
    if args.push:
        r = subprocess.run([sys.executable, os.path.join(HERE, "_push_ws.py")], cwd=HERE)
        print("推送返回码:", r.returncode)
        return r.returncode
    print("如需同步云端：python _restore_0153.py --push")
    return 0


if __name__ == "__main__":
    sys.exit(main())
