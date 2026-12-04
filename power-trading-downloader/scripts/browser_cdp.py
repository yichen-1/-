#!/usr/bin/env python3
"""启动/检测带 CDP 调试端口的浏览器，用于接管已登录的电力交易平台会话。

关键点：不能对已经运行且未带 --remote-debugging-port 的浏览器追加调试端口。
必须让用户先关闭该浏览器的全部窗口，再用同一个 user-data-dir 重新启动，
这样 Cookie / localStorage 保留，登录态不会丢失，也不需要重新输入账号密码。
"""
import argparse
import json
import os
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

DEFAULT_PORT = 9222


def port_alive(port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=2) as r:
            return r.status == 200
    except Exception:
        return False


def detect_browsers():
    local = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    pf = Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
    pf86 = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"))
    return [
        {
            "key": "edge",
            "label": "Microsoft Edge",
            "exe_candidates": [
                pf86 / "Microsoft" / "Edge" / "Application" / "msedge.exe",
                pf / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            ],
            "profile": local / "Microsoft" / "Edge" / "User Data",
        },
        {
            "key": "chrome",
            "label": "Google Chrome",
            "exe_candidates": [
                pf / "Google" / "Chrome" / "Application" / "chrome.exe",
                pf86 / "Google" / "Chrome" / "Application" / "chrome.exe",
                local / "Google" / "Chrome" / "Application" / "chrome.exe",
            ],
            "profile": local / "Google" / "Chrome" / "User Data",
        },
    ]


def find_exe(info):
    for p in info["exe_candidates"]:
        if Path(p).exists():
            return str(p)
    return None


def cmd_status(port: int):
    if port_alive(port):
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=2) as r:
                data = json.load(r)
            print(json.dumps({
                "cdp": "alive",
                "port": port,
                "browser": data.get("Browser", ""),
                "endpoint": data.get("webSocketDebuggerUrl", ""),
            }, ensure_ascii=False, indent=2))
        except Exception as e:
            print(json.dumps({"cdp": "alive", "port": port, "error": str(e)}, ensure_ascii=False))
    else:
        print(json.dumps({"cdp": "down", "port": port}, ensure_ascii=False, indent=2))


def cmd_list():
    out = []
    for info in detect_browsers():
        exe = find_exe(info)
        out.append({
            "key": info["key"],
            "label": info["label"],
            "exe": exe,
            "profile": str(info["profile"]),
            "profile_exists": info["profile"].exists(),
        })
    print(json.dumps(out, ensure_ascii=False, indent=2))


def cmd_close(args):
    """温和关闭浏览器：先发 CDP Browser.close，再尝试窗口消息，最后才强制结束。

    强杀进程（Stop-Process -Force）会丢失会话 Cookie，导致登录态失效，
    因此必须优先走正常关闭通道，让浏览器把会话数据落盘。
    """
    port = args.port
    if port_alive(port):
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=3) as r:
                data = json.load(r)
            ws = data.get("webSocketDebuggerUrl")
            if ws:
                # 通过 CDP 发送 Browser.close，属于正常关闭，会话 Cookie 会保存
                try:
                    from websocket import create_connection
                    conn = create_connection(ws, timeout=5)
                    conn.send(json.dumps({"id": 1, "method": "Browser.close"}))
                    conn.close()
                    print("已通过 CDP 正常关闭浏览器")
                    for _ in range(20):
                        if not port_alive(port):
                            break
                        time.sleep(0.5)
                    return
                except ImportError:
                    print("提示: 安装 websocket-client 可用 CDP 优雅关闭", file=sys.stderr)
                except Exception as e:
                    print(f"CDP 关闭失败: {e}", file=sys.stderr)
        except Exception:
            pass

    # 无 CDP 时：用 PowerShell 发送窗口关闭消息（温和），等待自然退出
    ps = (
        "Get-Process {name} -ErrorAction SilentlyContinue | "
        "Where-Object {{ $_.MainWindowHandle -ne 0 }} | "
        "ForEach-Object {{ $_.CloseMainWindow() | Out-Null }}; "
        "Start-Sleep -Seconds 5; "
        "(Get-Process {name} -ErrorAction SilentlyContinue | Measure-Object).Count"
    )
    name = args.browser
    cmd = ["powershell", "-NoProfile", "-Command", ps.format(name=name)]
    try:
        out = subprocess.check_output(cmd, text=True).strip()
        print(f"窗口关闭后剩余 {name} 进程: {out}")
    except Exception as e:
        print(f"窗口关闭失败: {e}", file=sys.stderr)
    if not args.force:
        print("若仍有残留进程，确认无未保存工作后再加 --force。")
    else:
        subprocess.run(["powershell", "-NoProfile", "-Command",
                        f"Get-Process {name} -ErrorAction SilentlyContinue | Stop-Process -Force"],
                       check=False)
        print("已强制结束残留进程（注意：可能丢失会话 Cookie）")


def cmd_tabs(port: int):
    if not port_alive(port):
        print("CDP 端口未开启，请先运行 launch。", file=sys.stderr)
        sys.exit(2)
    with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as r:
        tabs = json.load(r)
    print(json.dumps([
        {"id": t.get("id", ""), "title": t.get("title", ""), "url": t.get("url", ""), "type": t.get("type", "")}
        for t in tabs if t.get("type") == "page"
    ], ensure_ascii=False, indent=2))


def cmd_launch(args):
    if port_alive(args.port):
        print(f"CDP 端口 {args.port} 已在运行，无需重启。")
        cmd_status(args.port)
        return

    info = next((b for b in detect_browsers() if b["key"] == args.browser), None)
    if info is None:
        print(f"未知浏览器: {args.browser}", file=sys.stderr)
        sys.exit(2)

    exe = find_exe(info)
    if not exe:
        print(f"未找到 {info['label']} 可执行文件，请用 --exe 指定。", file=sys.stderr)
        sys.exit(2)

    profile = Path(args.profile).expanduser() if args.profile else info["profile"]
    if not profile.exists():
        print(f"警告: 用户配置目录不存在: {profile}", file=sys.stderr)

    cmd = [
        exe,
        f"--remote-debugging-port={args.port}",
        f"--user-data-dir={profile}",
        "--no-first-run",
        "--no-default-browser-check",
    ]
    if args.url:
        cmd.append(args.url)

    print("即将启动:", " ".join(f'"{c}"' if " " in c else c for c in cmd))
    print("注意: 启动前请确认该浏览器的所有窗口都已关闭，否则调试端口不会生效。")
    subprocess.Popen(cmd, close_fds=True)
    for _ in range(30):
        if port_alive(args.port):
            print(f"CDP 已就绪: http://127.0.0.1:{args.port}")
            cmd_status(args.port)
            return
        time.sleep(0.5)
    print("启动后 15 秒内未检测到 CDP 端口，请检查浏览器是否完全关闭后重试。", file=sys.stderr)
    sys.exit(1)


def main():
    ap = argparse.ArgumentParser(description="CDP 浏览器接管工具")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="列出可接管的浏览器及其用户配置目录")
    p = sub.add_parser("status", help="检查 CDP 端口状态")
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    p = sub.add_parser("close", help="温和关闭浏览器（保留会话 Cookie）")
    p.add_argument("--browser", default="chrome", choices=["edge", "chrome"])
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    p.add_argument("--force", action="store_true", help="仅当窗口关闭无效时使用，可能丢失登录态")
    p = sub.add_parser("tabs", help="列出 CDP 浏览器中的标签页")
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    p = sub.add_parser("launch", help="以调试端口启动浏览器（保留登录态）")
    p.add_argument("--browser", default="edge", choices=["edge", "chrome"])
    p.add_argument("--profile", default=None, help="覆盖 user-data-dir 路径")
    p.add_argument("--exe", default=None, help="覆盖浏览器可执行文件路径")
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    p.add_argument("--url", default=None, help="启动后打开的 URL（可选）")

    args = ap.parse_args()
    if args.cmd == "list":
        cmd_list()
    elif args.cmd == "status":
        cmd_status(args.port)
    elif args.cmd == "close":
        cmd_close(args)
    elif args.cmd == "tabs":
        cmd_tabs(args.port)
    elif args.cmd == "launch":
        cmd_launch(args)


if __name__ == "__main__":
    main()
