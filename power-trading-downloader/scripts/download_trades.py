#!/usr/bin/env python3
"""接管已登录浏览器，在电力交易平台按标题关键词搜索并批量下载附件。

实测适配（山西 pmos.sx.sgcc.com.cn，2026-12）：
  - 页面主体在 iframe: pxf-settlement-outnetpub/#/.../columnHomeOvert
  - 左侧菜单在 iframe 内，需先点「市场运营」展开，再点「交易组织及出清」，最后点「中长期交易申报及成交情况」
  - 搜索框: input[placeholder="请输入标题"]，按钮文字为「查 询」（含空格）
  - 列表行标题是 <span class="hoverStyle">，不是 <a>
  - 详情弹窗 .el-dialog 在 iframe 内，附件是 <button class="el-button--text">，文件名在按钮文字里
  - 浏览器可能是 UKey 专用浏览器，自带 CDP 端口（如 49886），须用 --port 指定

用法：
  python download_trades.py --port 49886 \
      --keyword "年度及月度双边协商电力交易" \
      --out-dir "D:/下载/山西" [--province 山西] [--all-pages] [--dry-run]

依赖：pip install playwright （无需 playwright install，接管现有浏览器）
"""
import argparse
import json
import re
import shutil
import sys
import time
import unicodedata
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
except ImportError:
    print("缺少依赖，请先运行: python -m pip install playwright", file=sys.stderr)
    sys.exit(2)

try:
    from render_attachments import render_one
except ImportError:
    render_one = None


MENU_PATH = ["市场运营", "交易组织及出清", "中长期交易申报及成交情况"]
CDP = "http://127.0.0.1:{port}"
IFRAME_HINT = "pxf-settlement-outnetpub"
TITLE_SELECTOR = "span.hoverStyle"


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def safe_name(name: str) -> str:
    name = unicodedata.normalize("NFKC", name).strip()
    name = re.sub(r"[\\/:*?\"<>|\r\n\t]", "_", name)
    name = re.sub(r"\s+", " ", name)
    return name[:180]


def pick_page(context, url_hint=None):
    pages = [p for p in context.pages if not p.is_closed()]
    if url_hint:
        for p in pages:
            if url_hint in p.url:
                return p
    for p in pages:
        if p.url not in ("about:blank", ""):
            return p
    return pages[0] if pages else None


def find_content_frame(page):
    """定位承载菜单与列表的 iframe：优先 URL 特征，其次看正文是否含「市场运营」。"""
    for f in page.frames:
        if IFRAME_HINT in f.url:
            return f
    for f in page.frames:
        try:
            if f.locator("body").count() and "市场运营" in f.locator("body").inner_text():
                return f
        except Exception:
            pass
    return None


def click_visible_text(scope, page, text, exact=True, timeout=4000):
    """点击可见的文字元素；返回是否成功。"""
    loc = scope.get_by_text(text, exact=exact)
    if loc.count() == 0:
        loc = scope.get_by_text(text, exact=False)
    for i in range(loc.count()):
        el = loc.nth(i)
        try:
            if not el.is_visible():
                continue
            el.click(timeout=timeout)
            page.wait_for_timeout(900)
            return True
        except Exception:
            continue
    return False


def ensure_column(frame, page, menu_path, keyword):
    """确保处于目标栏目且列表可见。若搜索框已存在则跳过菜单导航，避免误折叠。"""
    if frame.locator('input[placeholder="请输入标题"]').count():
        log("已在目标栏目（搜索框可见），跳过菜单导航")
        return
    for label in menu_path:
        log(f"点击菜单: {label}")
        if not click_visible_text(frame, page, label):
            raise RuntimeError(f"未找到可点击菜单项: {label}")
    page.wait_for_timeout(800)
    if not frame.locator('input[placeholder="请输入标题"]').count():
        raise RuntimeError("导航后未找到标题搜索框")


def close_all_dialogs(page):
    """关闭所有 frame 中可见的详情弹窗，避免遮挡查询按钮。

    实测：弹窗的 .el-dialog__headerbtn 可能不可见（被内容盖住），
    遮罩点击也不生效；可靠方式是先点弹窗内部获得焦点，再按 Escape。
    """
    n = 0
    page.bring_to_front()
    for fr in page.frames:
        try:
            wrappers = fr.locator(".el-dialog__wrapper")
            for k in range(wrappers.count()):
                w = wrappers.nth(k)
                try:
                    if w.evaluate("e=>getComputedStyle(e).display") == "none":
                        continue
                    closed = False
                    btn = w.locator(".el-dialog__headerbtn")
                    if btn.count() and btn.first.is_visible():
                        btn.first.click(timeout=1500)
                        closed = True
                    if not closed:
                        d = w.locator(".el-dialog")
                        if d.count():
                            d.first.click(position={"x": 100, "y": 100}, timeout=1500)
                        page.keyboard.press("Escape")
                        page.wait_for_timeout(400)
                        closed = w.evaluate("e=>getComputedStyle(e).display") == "none"
                    if closed:
                        n += 1
                except Exception:
                    continue
        except Exception:
            continue
    if n:
        log(f"已关闭 {n} 个遗留弹窗")
    return n


def do_search(frame, page, keyword):
    log(f"搜索关键词: {keyword}")
    close_all_dialogs(page)
    # 常规菜单 tab（若存在）
    click_visible_text(frame, page, "常规菜单", timeout=1500)

    box = frame.locator('input[placeholder="请输入标题"]')
    if not box.count():
        raise RuntimeError("未找到标题搜索输入框")
    box.first.fill("")
    box.first.fill(keyword)
    page.wait_for_timeout(300)

    btn = None
    for cand in [
        frame.get_by_text("查 询"),
        frame.get_by_text("查询", exact=True),
        frame.locator("button", has_text=re.compile(r"查\s*询")),
    ]:
        if cand.count():
            btn = cand.first
            break
    if btn is None:
        raise RuntimeError("未找到查询按钮")
    btn.click()
    page.wait_for_timeout(2000)
    log("查询已提交")


def get_total(frame):
    text = ""
    try:
        text = frame.locator(".el-pagination__total").inner_text()
    except Exception:
        pass
    m = re.search(r"共\s*(\d+)\s*条", text)
    return int(m.group(1)) if m else None


def collect_rows(frame, keyword):
    rows = frame.locator("tr")
    matched = []
    for i in range(rows.count()):
        try:
            txt = rows.nth(i).inner_text()
        except Exception:
            continue
        if keyword in txt:
            matched.append(i)
    return matched


def click_next_page(frame, page):
    btn = frame.locator(".el-pagination .btn-next")
    if not btn.count():
        return False
    el = btn.first
    try:
        if not el.is_visible() or "disabled" in (el.get_attribute("class") or "") or el.get_attribute("disabled") is not None:
            return False
        el.click(timeout=3000)
        page.wait_for_timeout(1500)
        return True
    except Exception:
        return False


def open_detail(frame, page, row_index, keyword):
    """点击列表标题 span，返回详情弹窗 frame 对象。"""
    row = frame.locator("tr").nth(row_index)
    target = None
    spans = row.locator(TITLE_SELECTOR)
    for k in range(spans.count()):
        if keyword in (spans.nth(k).inner_text() or ""):
            target = spans.nth(k)
            break
    if target is None and spans.count():
        target = spans.first
    if target is None:
        target = row
    target.click()
    page.wait_for_timeout(1500)

    # 在所有 frame 中找可见的 .el-dialog，取含「附件」或标题的
    for fr in page.frames:
        try:
            dialogs = fr.locator(".el-dialog")
            for k in range(dialogs.count()):
                d = dialogs.nth(k)
                if not d.is_visible():
                    continue
                txt = d.inner_text()
                if "附件" in txt or keyword in txt:
                    return d
        except Exception:
            continue
    raise RuntimeError("未找到详情弹窗")


def attachment_buttons(dialog):
    """弹窗内附件按钮：el-button--text，文字含扩展名或附件名。"""
    out = []
    btns = dialog.locator("button")
    for k in range(btns.count()):
        el = btns.nth(k)
        try:
            if not el.is_visible():
                continue
        except Exception:
            continue
        txt = (el.inner_text() or "").strip()
        cls = el.get_attribute("class") or ""
        if not txt:
            continue
        if txt in ("预 览", "预览", "确 认", "取 消"):
            continue
        if re.search(r"\.(pdf|xls|xlsx|doc|docx|zip|rar)$", txt, re.I) or "el-button--text" in cls:
            out.append((txt, el))
    return out


def close_dialog(dialog, page):
    try:
        btn = dialog.locator(".el-dialog__headerbtn")
        if btn.count():
            btn.first.click(timeout=2000)
            page.wait_for_timeout(400)
            return
    except Exception:
        pass
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(300)
    except Exception:
        pass


def main():
    ap = argparse.ArgumentParser(description="电力交易平台附件批量下载（CDP 接管已登录浏览器）")
    ap.add_argument("--port", type=int, default=9222, help="CDP 端口；UKey 浏览器可能是 49886")
    ap.add_argument("--keyword", required=True, help="标题搜索关键词")
    ap.add_argument("--out-dir", required=True, help="下载保存目录")
    ap.add_argument("--province", default="", help="省份名，用于子目录归档")
    ap.add_argument("--url-hint", default="pmos.sx.sgcc.com.cn", help="目标标签页 URL 关键词")
    ap.add_argument("--menu-path", default="", help="自定义菜单路径，用 > 分隔")
    ap.add_argument("--all-pages", action="store_true", help="遍历所有分页")
    ap.add_argument("--max-pages", type=int, default=200, help="最大翻页数")
    ap.add_argument("--dry-run", action="store_true", help="仅列出命中与附件，不下载")
    ap.add_argument("--no-render", action="store_true", help="下载后不渲染图片（默认会渲染到「图片」子目录）")
    ap.add_argument("--image-dir", default="", help="图片输出目录，默认为下载目录下的「图片」子目录")
    ap.add_argument("--zoom", type=float, default=2.0, help="PDF 渲染倍数，默认 2.0")
    args = ap.parse_args()

    out_dir = Path(args.out_dir).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)
    if args.province:
        out_dir = out_dir / safe_name(args.province)
        out_dir.mkdir(parents=True, exist_ok=True)

    image_dir = Path(args.image_dir).expanduser() if args.image_dir else out_dir / "图片"
    if not args.no_render:
        image_dir.mkdir(parents=True, exist_ok=True)

    menu_path = [x.strip() for x in args.menu_path.split(">") if x.strip()] if args.menu_path else MENU_PATH

    results = []
    with sync_playwright() as pw:
        try:
            browser = pw.chromium.connect_over_cdp(CDP.format(port=args.port))
        except Exception as e:
            print(f"无法连接 CDP (端口 {args.port}): {e}", file=sys.stderr)
            sys.exit(2)

        context = browser.contexts[0] if browser.contexts else browser.new_context()
        page = pick_page(context, args.url_hint)
        if page is None:
            print("未找到目标标签页", file=sys.stderr)
            sys.exit(2)
        log(f"已接管标签页: {page.url}")

        frame = find_content_frame(page)
        if frame is None:
            raise RuntimeError("未找到内容 iframe（pxf-settlement-outnetpub）")
        log(f"已定位内容 iframe: {frame.url[:110]}")

        ensure_column(frame, page, menu_path, args.keyword)
        do_search(frame, page, args.keyword)

        total = get_total(frame)
        log(f"命中总数: {total}")

        page_no = 1
        while True:
            matched = collect_rows(frame, args.keyword)
            log(f"第 {page_no} 页命中 {len(matched)} 行")
            for idx in matched:
                try:
                    dialog = open_detail(frame, page, idx, args.keyword)
                except Exception as e:
                    log(f"  行 {idx} 打开详情失败: {e}")
                    continue

                atts = attachment_buttons(dialog)
                log(f"  行 {idx}: {len(atts)} 个附件")
                for ai, (text, btn) in enumerate(atts):
                    if args.dry_run:
                        log(f"    [dry-run] 附件 {ai+1}: {text}")
                        continue
                    fname = safe_name(text)
                    if not re.search(r"\.(pdf|xls|xlsx|doc|docx|zip|rar)$", fname, re.I):
                        fname += ".pdf"
                    dest = out_dir / fname
                    if dest.exists():
                        stem, suf = dest.stem, dest.suffix
                        k = 2
                        while (out_dir / f"{stem}_{k}{suf}").exists():
                            k += 1
                        dest = out_dir / f"{stem}_{k}{suf}"
                    try:
                        with page.expect_download(timeout=30000) as dl_info:
                            btn.click()
                        dl = dl_info.value
                        dl.save_as(str(dest))
                        log(f"    ✓ {dest.name}")
                        image_names = []
                        if not args.no_render:
                            try:
                                if render_one is None:
                                    raise RuntimeError("缺少渲染依赖，请安装 pymupdf 或 pypdfium2")
                                image_names = render_one(dest, image_dir, args.zoom)
                                if image_names:
                                    log(f"      → 图片: {', '.join(image_names)}")
                            except Exception as ie:
                                log(f"      ! 图片渲染失败: {ie}")
                        results.append({"page": page_no, "row": idx, "name": dest.name,
                                        "images": image_names, "status": "ok"})
                    except Exception as e:
                        log(f"    ✗ 下载失败 {text}: {e}")
                        results.append({"page": page_no, "row": idx, "name": text, "status": "fail", "error": str(e)})
                close_dialog(dialog, page)

            if not args.all_pages or page_no >= args.max_pages:
                break
            if not click_next_page(frame, page):
                log("没有更多分页")
                break
            page_no += 1

    ok = sum(1 for r in results if r["status"] == "ok")
    fail = sum(1 for r in results if r["status"] == "fail")
    log(f"完成: 成功 {ok}, 失败 {fail}, 目录 {out_dir}")
    print(json.dumps({"ok": ok, "fail": fail, "out_dir": str(out_dir), "results": results}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
