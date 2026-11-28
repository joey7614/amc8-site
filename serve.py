# -*- coding: utf-8 -*-
"""Serve the AMC8 teaching site on the LAN, printing clickable URLs."""
import socket, sys, os
import functools
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))


def lan_ips():
    ips = set()
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None):
            ip = str(info[4][0])
            if ':' not in ip and not ip.startswith('127.'):
                ips.add(ip)
    except Exception:
        pass
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ips.add(s.getsockname()[0])
        s.close()
    except Exception:
        pass
    return sorted(ips)


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8787
    os.chdir(HERE)

    class Handler(SimpleHTTPRequestHandler):
        def end_headers(self):
            self.send_header("Cache-Control", "no-cache")
            super().end_headers()

    handler = functools.partial(Handler, directory=HERE)
    try:
        httpd = ThreadingHTTPServer(("0.0.0.0", port), handler)
    except OSError as e:
        if getattr(e, "winerror", None) == 10048 or getattr(e, "errno", None) == 98:
            print(f"端口 {port} 已被占用 —— 网站很可能已经在运行了。")
            print(f"直接访问 http://localhost:{port} 即可，无需重复启动。")
            return
        raise

    line = "=" * 62
    print(line)
    print("  AMC 8 教学网站已启动")
    print(f"  本机访问:     http://localhost:{port}")
    for ip in lan_ips():
        print(f"  局域网访问:   http://{ip}:{port}")
    print("  —— 在教室电脑 / 平板 / 投影机上打开上面的局域网地址即可 ——")
    print("  按 Ctrl+C 停止服务")
    print(line)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")


if __name__ == "__main__":
    main()
