# -*- coding: utf-8 -*-
"""接入轮盘页面与通用 GitHub 读写"""
import ast

p = "app_dl.py"
t = open(p, encoding="utf-8").read()

# 1) 通用 GitHub 文本读写
if "def _gh_read_text" not in t:
    anchor = "def _pred_gh_read("
    assert anchor in t
    helper = '''def _gh_read_text(name):
    """读取仓库里的文本文件，失败返回 None"""
    import base64 as _b64
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return None
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{name}",
                         headers=hdrs, timeout=20)
        if r.status_code == 200:
            return _b64.b64decode(r.json()["content"]).decode("utf-8")
    except Exception:
        pass
    return None


def _gh_write_text(name, text, msg="更新"):
    """写入仓库文本文件，失败返回 False"""
    import base64 as _b64
    token, repo, hdrs = _pred_gh_headers()
    if not token:
        return False
    try:
        sha = None
        r = requests.get(f"https://api.github.com/repos/{repo}/contents/{name}",
                         headers=hdrs, timeout=20)
        if r.status_code == 200:
            sha = r.json().get("sha")
        body = {"message": msg,
                "content": _b64.b64encode(text.encode("utf-8")).decode(),
                "branch": "main"}
        if sha:
            body["sha"] = sha
        r2 = requests.put(f"https://api.github.com/repos/{repo}/contents/{name}",
                          headers=hdrs, json=body, timeout=30)
        return r2.status_code in (200, 201)
    except Exception:
        return False


'''
    t = t.replace(anchor, helper + anchor, 1)
    print("  OK 通用读写")

# 2) 导入
if "from roulette_page import render as render_roulette" not in t:
    t = t.replace('''try:
    from lab_page import render as render_lab''',
                  '''try:
    from roulette_page import render as render_roulette
except Exception:
    render_roulette = None

try:
    from lab_page import render as render_lab''', 1)
    print("  OK 导入")

# 3) 菜单
ROU = "\U0001f3a1 \u8f6e\u76d8\u7cfb\u7edf"
if ROU not in t:
    t = t.replace('"\U0001f52c \u7814\u7a76\u4e2d\u5fc3"]',
                  '"\U0001f52c \u7814\u7a76\u4e2d\u5fc3", "' + ROU + '"]', 1)
    print("  OK 菜单")

# 4) 分发
if f'elif page == "{ROU}"' not in t:
    t = t.replace('    elif page == "\U0001f52c \u7814\u7a76\u4e2d\u5fc3":',
                  '    elif page == "' + ROU + '":\n'
                  '        if render_roulette:\n'
                  '            render_roulette(df_data, {"gh_read": _gh_read_text,\n'
                  '                                       "gh_write": _gh_write_text})\n'
                  '        else:\n'
                  '            st.error("roulette_page.py 未找到")\n'
                  '    elif page == "\U0001f52c \u7814\u7a76\u4e2d\u5fc3":', 1)
    print("  OK 分发")

ast.parse(t)
open(p, "w", encoding="utf-8", newline="\n").write(t)
print("完成")
