# -*- coding: utf-8 -*-
"""一键更新：重新构建 -> 测试 -> 发布公网 -> 核对公网与局域网是否一致。

用法:
    py -3 publish.py            完整更新
    py -3 publish.py --check    只核对两边是否一致，不构建、不发布
    py -3 publish.py --dry-run  构建并测试，但不发布
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
INDEX = os.path.join(HERE, "index.html")
PROJECT = "jlamc"
BRANCH = "main"  # Pages 的 production 分支
PUBLIC_URL = "https://jlamc.pages.dev/"
LAN_URL = "http://localhost:8787/"

# Cloudflare 会在公网页面里自动插入统计脚本，比较时忽略
BEACON = re.compile(
    r"<!-- Cloudflare Pages Analytics -->.*?<!-- Cloudflare Pages Analytics -->", re.S)


def normalize(html):
    return BEACON.sub("", html).replace("\r\n", "\n").strip()


def local_page():
    with open(INDEX, encoding="utf-8") as f:
        return normalize(f.read())


def matches(url, expected):
    req = urllib.request.Request(
        url, headers={"User-Agent": "site-publish-check", "Cache-Control": "no-cache"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return normalize(r.read().decode("utf-8")) == expected
    except Exception as e:
        print(f"  无法访问 {url}: {e}")
        return False


def check(wait_public=0):
    expected = local_page()
    lan_ok = matches(LAN_URL, expected)
    print("局域网:", "一致" if lan_ok else "不一致或无法访问")
    deadline = time.time() + wait_public
    public_ok = matches(PUBLIC_URL, expected)
    while not public_ok and time.time() < deadline:
        time.sleep(5)  # 等 Cloudflare 生效
        public_ok = matches(PUBLIC_URL, expected)
    print("公网:  ", "一致" if public_ok else "不一致或无法访问")
    return lan_ok and public_ok


def run(cmd, step):
    print(f"\n=== {step} ===", flush=True)
    if subprocess.run(cmd, cwd=HERE).returncode != 0:
        sys.exit(f"失败于“{step}”，已停止。")


def main():
    args = set(sys.argv[1:])
    if args - {"--check", "--dry-run"}:
        sys.exit(__doc__)
    if "--check" in args:
        sys.exit(0 if check() else 1)

    wrangler = shutil.which("wrangler")
    if not wrangler and "--dry-run" not in args:
        sys.exit("没有找到 wrangler。请先运行: npm install -g wrangler ，再运行: wrangler login")

    run([sys.executable, "build.py"], "构建网页")
    # 测试里有一项会读取 8787 端口，所以局域网服务必须正在运行
    run([sys.executable, "-m", "unittest", "discover", "-s", ".", "-p", "test_*.py"], "运行测试")
    if "--dry-run" in args:
        print("\ndry-run 完成，没有发布到公网。")
        return

    # 只上传 index.html，源文件和脚本不会公开
    with tempfile.TemporaryDirectory() as tmp:
        shutil.copy(INDEX, os.path.join(tmp, "index.html"))
        run([wrangler, "pages", "deploy", tmp, "--project-name", PROJECT,
             "--branch", BRANCH, "--commit-dirty=true"], "发布到 Cloudflare Pages")

    print("\n=== 核对 ===")
    if not check(wait_public=90):
        sys.exit("发布命令已完成，但核对没有通过，请不要当作更新成功。")
    print("\n更新完成：公网和局域网内容一致。")


if __name__ == "__main__":
    main()
