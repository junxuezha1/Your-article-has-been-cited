"""本机启动入口，避开 macOS AirPlay 使用的 5000 端口。"""

import argparse
import os
import threading
import urllib.error
import urllib.request
import webbrowser
from pathlib import Path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--port", type=int, default=5055)
    args = parser.parse_args()
    os.chdir(Path(__file__).resolve().parent)
    url = f"http://127.0.0.1:{args.port}"
    try:
        with urllib.request.urlopen(url + "/api/task-status", timeout=2) as response:
            import json
            status = json.load(response)
        if isinstance(status, dict) and {"running", "stage", "progress", "log"} <= status.keys():
            print(f"系统已运行：{url}")
            if not args.no_browser:
                webbrowser.open(url)
            return
    except (OSError, ValueError, urllib.error.URLError):
        pass

    from app import app
    from werkzeug.serving import make_server

    server = make_server("127.0.0.1", args.port, app, threaded=True)
    if not args.no_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    print(f"引用通知系统已启动：{url}", flush=True)
    print("保持此终端窗口开启；按 Control+C 停止。", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
