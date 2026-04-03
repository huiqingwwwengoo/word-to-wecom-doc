#!/usr/bin/env python3
"""
通过企微文档首页「导入」按钮，将本地文件原生导入为企微文档。

支持格式：
  - Word (.docx) → 企微在线文档
  - Excel (.xlsx/.xls/.csv) → 企微在线表格
  - PowerPoint (.pptx) → 企微在线演示文稿
  - 其他企微支持的格式 (.doc, .txt, .pdf, .xmind, .vsd 等)

核心原理：
  使用 Playwright 打开企微文档首页 → 点击「导入」按钮 → 通过隐藏的
  <input type="file"> 元素设置文件 → 企微后台完成格式转换 → 返回新文档 URL。

  这种方式利用企微原生的格式转换引擎，格式保留最完美，远优于先转 Markdown
  再模拟键盘输入的方式。

前置条件：
  1. 已安装 playwright 及 chromium：
     pip install playwright && playwright install chromium
  2. Linux 无桌面环境需安装 xvfb：
     apt-get install -y xvfb xclip
  3. Cookie 文件已就绪（默认 ~/.wecom-doc-cookies.json）

用法：
    python3 import_to_wecom.py --file report.docx
    python3 import_to_wecom.py --file data.xlsx
    python3 import_to_wecom.py --file slides.pptx
    python3 import_to_wecom.py --file report.docx --cookie-file /path/to/cookies.json
    python3 import_to_wecom.py --file report.docx --timeout 120

退出码：
    0  成功（stdout 输出新文档 URL）
    1  参数错误 / 文件不存在 / 依赖缺失
    2  Cookie 过期或登录失效
    3  导入失败（超时 / 企微不支持的格式 / 其他错误）
"""

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time

# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

DEFAULT_COOKIE_FILE = os.path.expanduser("~/.wecom-doc-cookies.json")
WECOM_HOME_URL = "https://doc.weixin.qq.com/"

# 企微支持导入的文件格式
SUPPORTED_EXTENSIONS = {
    ".docx", ".doc", ".txt", ".pdf",       # → 在线文档
    ".xlsx", ".xls", ".csv",                # → 在线表格
    ".pptx", ".ppt",                        # → 在线演示文稿
    ".xmind", ".vsd", ".vsdx",             # → 其他
}

# 登录检测关键词
LOGIN_INDICATORS = [
    "企业身份登录", "切换个人身份登录", "扫码登录",
    "请登录", "身份过期", "请重新登录",
]


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------

def load_cookies(cookie_file):
    """加载并验证 Cookie 文件。"""
    if not os.path.exists(cookie_file):
        print(f"错误: Cookie 文件不存在: {cookie_file}", file=sys.stderr)
        print(
            "请参考 Skill 说明中的「Cookie 配置」部分获取 Cookie。",
            file=sys.stderr,
        )
        sys.exit(1)

    try:
        with open(cookie_file, "r", encoding="utf-8") as f:
            cookies = json.load(f)
    except json.JSONDecodeError as e:
        print(f"错误: Cookie 文件格式损坏: {e}", file=sys.stderr)
        sys.exit(1)

    if isinstance(cookies, dict) and "cookies" in cookies:
        cookies = cookies["cookies"]

    if not isinstance(cookies, list) or len(cookies) == 0:
        print("错误: Cookie 文件内容为空。", file=sys.stderr)
        sys.exit(1)

    # 检查过期
    now = time.time()
    expired = sum(
        1 for c in cookies
        if 0 < c.get("expires", c.get("expirationDate", -1)) < now
    )
    if expired == len(cookies):
        print("错误: 所有 Cookie 已过期，请重新获取。", file=sys.stderr)
        sys.exit(2)
    elif expired > 0:
        print(
            f"警告: {expired}/{len(cookies)} 个 Cookie 已过期，可能影响访问。",
            file=sys.stderr,
        )

    return cookies


def normalize_cookie(cookie):
    """将 Cookie 转换为 Playwright 格式。"""
    entry = {
        "name": cookie.get("name", cookie.get("Name", "")),
        "value": cookie.get("value", cookie.get("Value", "")),
        "domain": cookie.get("domain", cookie.get("Domain", ".weixin.qq.com")),
        "path": cookie.get("path", cookie.get("Path", "/")),
    }
    same_site = cookie.get("sameSite", cookie.get("SameSite", "Lax"))
    same_site_map = {"no_restriction": "None", "lax": "Lax", "strict": "Strict"}
    if isinstance(same_site, str):
        entry["sameSite"] = same_site_map.get(same_site.lower(), same_site)
    else:
        entry["sameSite"] = "Lax"
    entry["httpOnly"] = cookie.get("httpOnly", cookie.get("HttpOnly", False))
    entry["secure"] = cookie.get("secure", cookie.get("Secure", False))
    return entry


def check_login_required(page):
    """检查页面是否需要登录。"""
    current_url = page.url
    if any(p in current_url for p in ["/login", "/passport", "/connect/oauth"]):
        return True
    try:
        page_text = page.inner_text("body")
    except Exception:
        return False
    return any(ind in page_text for ind in LOGIN_INDICATORS)


def ensure_xvfb():
    """Linux 下检查并使用 xvfb-run 包装当前脚本（如果尚未在虚拟显示器中）。"""
    if platform.system() != "Linux":
        return
    if os.environ.get("DISPLAY"):
        return
    if not shutil.which("xvfb-run"):
        print("警告: 未安装 xvfb，无头环境可能出问题。", file=sys.stderr)
        return
    # 用 xvfb-run 重新执行自身
    cmd = ["xvfb-run", "-a", sys.executable] + sys.argv
    result = subprocess.run(cmd)
    sys.exit(result.returncode)


# ---------------------------------------------------------------------------
# 核心导入逻辑
# ---------------------------------------------------------------------------

def import_file_to_wecom(file_path, cookie_file=DEFAULT_COOKIE_FILE, timeout=90):
    """
    通过企微文档首页「导入」按钮上传文件。

    参数:
        file_path:    本地文件绝对路径
        cookie_file:  Cookie JSON 文件路径
        timeout:      导入超时秒数

    返回:
        成功时返回新文档的 URL 字符串，失败时 sys.exit()。
    """
    from playwright.sync_api import sync_playwright

    file_path = os.path.abspath(file_path)
    file_name = os.path.splitext(os.path.basename(file_path))[0]

    # 加载 Cookie
    cookies = load_cookies(cookie_file)
    normalized = [normalize_cookie(c) for c in cookies]

    print(f"正在导入: {os.path.basename(file_path)}", file=sys.stderr)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
        )
        context.add_cookies(normalized)

        try:
            page = context.new_page()

            # 1. 打开企微文档首页
            print("  → 打开企微文档首页...", file=sys.stderr)
            page.goto(WECOM_HOME_URL, wait_until="networkidle", timeout=30000)
            page.wait_for_timeout(3000)

            # 检查登录状态
            if check_login_required(page):
                print("错误: Cookie 已失效，需要重新登录。", file=sys.stderr)
                browser.close()
                sys.exit(2)

            # 2. 查找并点击「导入」按钮
            print("  → 点击「导入」按钮...", file=sys.stderr)
            import_btn = None
            for selector in [
                'button:has-text("导入")',
                'div:has-text("导入"):not(:has(div:has-text("导入")))',
                '[class*="import"]',
                'text=导入',
            ]:
                try:
                    btn = page.locator(selector).first
                    if btn.is_visible(timeout=2000):
                        import_btn = btn
                        break
                except Exception:
                    continue

            if not import_btn:
                print("错误: 未找到「导入」按钮。", file=sys.stderr)
                page.screenshot(path="/tmp/wecom_import_debug.png")
                print("  调试截图已保存到 /tmp/wecom_import_debug.png", file=sys.stderr)
                browser.close()
                sys.exit(3)

            import_btn.click()
            page.wait_for_timeout(1500)

            # 3. 通过隐藏的 <input type="file"> 设置文件
            #    这是关键步骤：Playwright 的 set_input_files() 可以直接
            #    给 file input 设置文件，绕过系统级文件选择对话框。
            print("  → 上传文件...", file=sys.stderr)
            file_input = page.locator('input[type="file"]')
            if file_input.count() == 0:
                print("错误: 未找到文件上传入口。", file=sys.stderr)
                browser.close()
                sys.exit(3)

            file_input.first.set_input_files(file_path)
            print("  → 等待企微后台转换...", file=sys.stderr)

            # 4. 等待导入完成
            #    企微会在右下角弹出「导入完成 — xxx 已完成」提示。
            #    同时也可能弹出错误提示。
            start_time = time.time()
            doc_url = None

            while time.time() - start_time < timeout:
                page.wait_for_timeout(2000)

                # 检查是否出现错误提示
                try:
                    page_text = page.inner_text("body")
                    if "不支持" in page_text or "格式错误" in page_text:
                        print(f"错误: 企微不支持此文件格式。", file=sys.stderr)
                        browser.close()
                        sys.exit(3)
                except Exception:
                    pass

                # 检查是否导入完成
                try:
                    # 方法1: 检查文档列表中是否出现新文档
                    doc_links = page.locator(f'a[href*="doc.weixin.qq.com"]')
                    for i in range(doc_links.count()):
                        href = doc_links.nth(i).get_attribute("href") or ""
                        text = ""
                        try:
                            text = doc_links.nth(i).inner_text(timeout=500)
                        except Exception:
                            pass
                        if file_name in text and "/w3_" in href:
                            doc_url = href
                            break

                    # 方法2: 检查「导入完成」提示
                    if not doc_url:
                        complete_text = page.locator('text=导入完成')
                        if complete_text.count() > 0 and complete_text.first.is_visible(timeout=500):
                            # 尝试点击「打开」按钮
                            open_btn = page.locator('text=打开')
                            if open_btn.count() > 0 and open_btn.first.is_visible(timeout=500):
                                # 监听新页面
                                with context.expect_page(timeout=10000) as new_page_info:
                                    open_btn.first.click()
                                new_page = new_page_info.value
                                new_page.wait_for_timeout(3000)
                                doc_url = new_page.url
                                break

                    # 方法3: 检查是否有新 tab 打开了文档
                    if not doc_url:
                        for p in context.pages:
                            if p != page and "doc.weixin.qq.com" in p.url and "/w3_" in p.url:
                                doc_url = p.url
                                break

                    if doc_url:
                        break

                except Exception:
                    continue

            # 5. 如果上面的方法都没拿到 URL，尝试从首页文档列表获取
            if not doc_url:
                try:
                    page.goto(WECOM_HOME_URL, wait_until="networkidle", timeout=15000)
                    page.wait_for_timeout(3000)
                    # 查找最近的文档（通常排在第一个）
                    first_doc = page.locator(f'[class*="file-name"]:has-text("{file_name}")').first
                    if first_doc.is_visible(timeout=3000):
                        # 点击打开
                        with context.expect_page(timeout=10000) as new_page_info:
                            first_doc.click()
                        new_page = new_page_info.value
                        new_page.wait_for_timeout(3000)
                        doc_url = new_page.url
                except Exception:
                    pass

            browser.close()

            if not doc_url:
                print(
                    f"错误: 导入超时（{timeout}秒）。文件可能已导入但未能获取 URL。\n"
                    f"请手动访问 {WECOM_HOME_URL} 查看。",
                    file=sys.stderr,
                )
                sys.exit(3)

            # 清理 URL 参数
            doc_url = doc_url.split("?")[0] if "?" in doc_url else doc_url

            print(f"✅ 导入成功!", file=sys.stderr)
            print(f"  文档名称: {file_name}", file=sys.stderr)
            print(f"  文档链接: {doc_url}", file=sys.stderr)

            # 将 URL 输出到 stdout（方便脚本调用获取）
            print(doc_url)
            return doc_url

        except Exception as e:
            browser.close()
            print(f"错误: 导入过程异常: {e}", file=sys.stderr)
            sys.exit(3)


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="通过企微文档首页「导入」按钮上传本地文件",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
    %(prog)s --file report.docx
    %(prog)s --file data.xlsx
    %(prog)s --file slides.pptx --timeout 120
    %(prog)s --file report.docx --cookie-file /path/to/cookies.json
        """,
    )
    parser.add_argument(
        "--file", "-f", required=True,
        help="要导入的本地文件路径",
    )
    parser.add_argument(
        "--cookie-file", "-c",
        default=DEFAULT_COOKIE_FILE,
        help=f"Cookie 文件路径（默认: {DEFAULT_COOKIE_FILE}）",
    )
    parser.add_argument(
        "--timeout", "-t",
        type=int, default=90,
        help="导入超时秒数（默认: 90）",
    )
    args = parser.parse_args()

    # 校验文件
    file_path = os.path.abspath(args.file)
    if not os.path.exists(file_path):
        print(f"错误: 文件不存在: {file_path}", file=sys.stderr)
        sys.exit(1)

    ext = os.path.splitext(file_path)[1].lower()
    if ext not in SUPPORTED_EXTENSIONS:
        print(
            f"错误: 不支持的文件格式 '{ext}'。\n"
            f"支持的格式: {', '.join(sorted(SUPPORTED_EXTENSIONS))}",
            file=sys.stderr,
        )
        sys.exit(1)

    # 检查 Playwright
    try:
        import playwright
    except ImportError:
        print(
            "错误: 未安装 playwright。请运行:\n"
            "  pip install playwright && playwright install chromium",
            file=sys.stderr,
        )
        sys.exit(1)

    # Linux 无桌面环境下使用 xvfb
    ensure_xvfb()

    # 执行导入
    import_file_to_wecom(file_path, args.cookie_file, args.timeout)


if __name__ == "__main__":
    main()
