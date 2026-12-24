import csv
import glob
import json
import os
import re
import shutil
import argparse
import sys
import time
from pathlib import Path

import openpyxl
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

if sys.platform == "win32":
    import winreg


FIELDS = [
    "产品URL",
    "产品名",
    "变体ASIN",
    "Product_details",
    "颜色",
    "尺码",
    "价格",
    "主图",
    "评分",
    "评分数量",
    "评价_评分摘要",
    "评价_内容摘录",
    "其它图片URL",
    "配送信息",
    "卖家信息",
]

# Defaults can be overridden by CLI args.
MANUAL_LOGIN = True
TARGET_POSTAL_CODE = "33101"


def find_chrome_executable():
    """在多个位置查找 Chrome：环境变量、常见路径、注册表、PATH。"""
    candidates = []

    # 1) PATH 中查找（绿色版 / 手动加入 PATH 的情况）
    for name in ("chrome", "chrome.exe"):
        which = shutil.which(name)
        if which:
            candidates.append(Path(which))
            break

    # 2) 环境变量拼接（兼容系统盘不是 C: 的情况）
    for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(env_var)
        if base:
            candidates.append(Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe")

    # 3) 固定常见路径（兜底 + 跨平台）
    candidates.extend(
        [
            Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
            Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
            Path.home() / "AppData" / "Local" / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            Path("/usr/bin/google-chrome"),
            Path("/usr/bin/google-chrome-stable"),
            Path("/snap/bin/chromium"),
        ]
    )

    # 4) Windows 注册表 App Paths（Chrome 安装时会写入这里，最可靠）
    if sys.platform == "win32":
        reg_paths = [
            (winreg.HKEY_LOCAL_MACHINE,
             r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
            (winreg.HKEY_LOCAL_MACHINE,
             r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
            (winreg.HKEY_CURRENT_USER,
             r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"),
        ]
        for hive, subkey in reg_paths:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    path, _ = winreg.QueryValueEx(key, "")
                    if path:
                        candidates.append(Path(str(path).strip('"').strip()))
            except OSError:
                continue

    for p in candidates:
        try:
            if p and p.exists() and p.is_file():
                return str(p)
        except OSError:
            continue
    return ""


def parse_args():
    parser = argparse.ArgumentParser(
        description="Scrape Amazon product details from URLs in an xlsx file."
    )
    parser.add_argument("--input", help="Input xlsx path. Default: 产品链接.xlsx or first xlsx in script folder")
    parser.add_argument("--output", help="Output csv path. Default: 抓取结果.csv in script folder")
    parser.add_argument("--postal", default=TARGET_POSTAL_CODE, help="Postal/ZIP code to try set automatically")
    parser.add_argument("--headless", action="store_true", help="Run browser in headless mode")
    parser.add_argument("--chrome", help="Custom Chrome executable path")
    parser.add_argument("--wait-ms", type=int, default=3500, help="Wait milliseconds after opening product page")
    parser.add_argument("--gui", action="store_true", help="Use GUI dialogs instead of terminal prompts")
    return parser.parse_args()


def build_default_output_csv(base_dir: Path) -> str:
    stamp = time.strftime("%Y%m%d_%H%M%S")
    return str(base_dir / f"抓取结果_{stamp}.csv")


def wait_for_manual_ready(use_gui: bool):
    message = (
        "浏览器已打开。请先在 Chrome 中完成：\n"
        "1) 登录 Amazon（如需要）\n"
        "2) 处理验证码（如出现）\n"
        "3) 设置当前站点可用的邮编/邮政编码\n\n"
        "完成后点击确定继续批量抓取。"
    )
    if use_gui or os.environ.get("OPENURL_GUI") == "1":
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        messagebox.showinfo("准备抓取", message, parent=root)
        root.destroy()
        return

    print("浏览器已打开。请先在弹出的Chrome中完成：")
    print("1) 登录Amazon（如需要）")
    print("2) 处理验证码（如出现）")
    print("3) 设置当前站点可用的邮编/邮政编码（US/UK等都可以，只要不报错）")
    input("完成后回到终端按回车继续批量抓取...")


def extract_asin_from_url(url: str):
    m = re.search(r"/dp/([A-Z0-9]{10})", url)
    if m:
        return m.group(1)
    m = re.search(r"/gp/product/([A-Z0-9]{10})", url)
    return m.group(1) if m else ""


def first_text(soup, selectors):
    for sel in selectors:
        node = soup.select_one(sel)
        if node:
            txt = node.get_text(" ", strip=True)
            if txt:
                return txt
    return ""


def parse_twister_json(html: str):
    data = {"dimensionToAsinMap": {}, "selected_variations": {}, "currentAsin": "", "variationValues": {}}
    m = re.search(r'"dimensionToAsinMap"\s*:\s*(\{.*?\})\s*,\s*"variationValues"', html, re.S)
    if m:
        try:
            data["dimensionToAsinMap"] = json.loads(m.group(1))
        except Exception:
            pass
    m2 = re.search(r'"selected_variations"\s*:\s*(\{.*?\})\s*,\s*"dimensionValuesDisplayData"', html, re.S)
    if m2:
        try:
            data["selected_variations"] = json.loads(m2.group(1))
        except Exception:
            pass
    m3 = re.search(r'"currentAsin"\s*:\s*"([A-Z0-9]{10})"', html)
    if m3:
        data["currentAsin"] = m3.group(1)
    m4 = re.search(r'"variationValues"\s*:\s*(\{.*?\})\s*,\s*"asinVariationValues"', html, re.S)
    if m4:
        try:
            data["variationValues"] = json.loads(m4.group(1))
        except Exception:
            pass
    return data


def set_postal_code(page, postal_code: str):
    if not postal_code:
        return False
    try:
        current_url = page.url or ""
        if "amazon." not in current_url:
            page.goto("https://www.amazon.com/", wait_until="domcontentloaded", timeout=60000)
        page.click("#nav-global-location-popover-link", timeout=5000)
        # US flow
        if page.locator("#GLUXZipUpdateInput").count() > 0:
            page.fill("#GLUXZipUpdateInput", postal_code, timeout=5000)
            page.click("#GLUXZipUpdate", timeout=5000)
        # UK/other flow fallback
        elif page.locator("input[name='GLUXPostalCode']").count() > 0:
            page.fill("input[name='GLUXPostalCode']", postal_code, timeout=5000)
            if page.locator("input[type='submit']").count() > 0:
                page.locator("input[type='submit']").first.click(timeout=5000)
        time.sleep(2)
        if page.locator("#GLUXConfirmClose").count() > 0:
            page.click("#GLUXConfirmClose", timeout=3000)
        return postal_looks_applied(page, postal_code)
    except Exception:
        return False


def postal_looks_applied(page, postal_code: str):
    if not postal_code:
        return True
    try:
        txt = page.locator("#glow-ingress-line2").inner_text(timeout=3000)
        normalized_current = re.sub(r"\s+", "", (txt or "")).upper()
        normalized_target = re.sub(r"\s+", "", postal_code).upper()
        return normalized_target in normalized_current
    except Exception:
        return False


def is_amazon_block_page(html: str) -> bool:
    """Detect Amazon bot/captcha pages without false positives from normal product HTML."""
    if "To discuss automated access to Amazon data" in html:
        return True

    soup = BeautifulSoup(html, "html.parser")
    if soup.select_one("#productTitle, #title, #dp, #ppd, #centerCol"):
        return False
    if soup.select_one(
        "#captchacharacters, form[action*='validateCaptcha'], input[name='cvf_captcha_input']"
    ):
        return True

    body = soup.body
    if not body:
        return False
    body_text = body.get_text(" ", strip=True)
    if "Continue shopping" in body_text and len(body_text) < 600:
        return True
    return False


def wait_for_product_or_block(page, wait_ms: int):
    """Wait until the product page or a known block page has rendered."""
    deadline = time.time() + (wait_ms / 1000.0)
    selectors = (
        "#productTitle, #title, #dp, "
        "form[action*='validateCaptcha'], #captchacharacters, "
        "text=To discuss automated access to Amazon data"
    )
    remaining_ms = max(int((deadline - time.time()) * 1000), 500)
    try:
        page.wait_for_selector(selectors, timeout=remaining_ms)
    except Exception:
        pass
    leftover_ms = max(int((deadline - time.time()) * 1000), 0)
    if leftover_ms:
        page.wait_for_timeout(leftover_ms)


def on_product_page(page, url: str) -> bool:
    asin = extract_asin_from_url(url)
    current = page.url or ""
    if asin and asin in current:
        return True
    return "/dp/" in current or "/gp/product/" in current


def goto_product_page(page, url: str, timeout: int = 90000, retries: int = 3) -> bool:
    """Open a product page and tolerate Amazon redirect chains."""
    for attempt in range(1, retries + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout)
        except Exception as e:
            msg = str(e)
            if "interrupted by another navigation" not in msg:
                raise
            try:
                page.wait_for_load_state("domcontentloaded", timeout=20000)
            except Exception:
                pass

        if on_product_page(page, url):
            return True

        if attempt < retries:
            page.wait_for_timeout(2000)

    return on_product_page(page, url)


def parse_product(html: str, url: str):
    soup = BeautifulSoup(html, "html.parser")
    tw = parse_twister_json(html)
    title = first_text(soup, ["#productTitle", "#title span", "#title"])
    price = first_text(
        soup,
        [
            "#corePriceDisplay_desktop_feature_div .aok-offscreen",
            ".a-section.aok-align-center .aok-offscreen",
            ".priceToPay .a-offscreen",
            "#corePriceDisplay_desktop_feature_div .a-offscreen",
            "#priceblock_ourprice",
            "#priceblock_dealprice",
            ".a-price .a-offscreen",
        ],
    )
    if not price:
        # Fallback: rebuild from visible parts when offscreen text is blank.
        symbol = first_text(soup, ["#corePriceDisplay_desktop_feature_div .a-price-symbol", ".priceToPay .a-price-symbol"])
        whole = first_text(soup, ["#corePriceDisplay_desktop_feature_div .a-price-whole", ".priceToPay .a-price-whole"])
        frac = first_text(soup, ["#corePriceDisplay_desktop_feature_div .a-price-fraction", ".priceToPay .a-price-fraction"])
        whole = whole.replace(" ", "").replace("\n", "")
        if symbol and whole and frac:
            # Keep digits and decimal point only in whole part.
            whole = re.sub(r"[^0-9.]", "", whole)
            frac = re.sub(r"[^0-9]", "", frac)
            if whole and frac:
                if whole.endswith("."):
                    price = f"{symbol}{whole}{frac}"
                elif "." in whole:
                    price = f"{symbol}{whole}"
                else:
                    price = f"{symbol}{whole}.{frac}"
    rating = first_text(
        soup,
        ["#acrPopover .a-size-base", "#haulAverageCustomerReviewsContainer .a-text-bold", "span[data-hook='rating-out-of-text']"],
    )
    rating_count_raw = first_text(
        soup,
        ["#acrCustomerReviewText", "#haul-number-of-reviews", "span[data-hook='total-review-count']"],
    )
    rating_count = re.sub(r"[^\d]", "", rating_count_raw)
    landing = soup.select_one("#landingImage")
    main_img = ""
    if landing:
        main_img = landing.get("data-old-hires") or landing.get("src") or ""

    product_details = [x.get_text(" ", strip=True) for x in soup.select("#haulProductFactsDesktop_feature_div .haul-productFacts-desktop-row")]
    product_details = [x for x in product_details if x]

    all_colors = []
    all_sizes = []
    vv = tw.get("variationValues", {}) or {}
    if isinstance(vv.get("color_name"), list):
        all_colors = [str(x).strip() for x in vv.get("color_name", []) if str(x).strip()]
    if isinstance(vv.get("size_name"), list):
        all_sizes = [str(x).strip() for x in vv.get("size_name", []) if str(x).strip()]
    if not all_colors:
        all_colors = [x.get_text(" ", strip=True) for x in soup.select("#variation_color_name li[title] img[alt]")]
        all_colors = [x for x in all_colors if x]
    if not all_sizes:
        all_sizes = [x.get_text(" ", strip=True) for x in soup.select("#variation_size_name li[title] p")]
        all_sizes = [x for x in all_sizes if x]

    # Fallback to currently selected if full list is unavailable.
    if not all_colors:
        selected_color = tw.get("selected_variations", {}).get("color_name", "") or first_text(soup, ["#variation_color_name .selection"])
        if selected_color:
            all_colors = [selected_color]
    if not all_sizes:
        selected_size = tw.get("selected_variations", {}).get("size_name", "") or first_text(soup, ["#variation_size_name .selection"])
        if selected_size:
            all_sizes = [selected_size]

    amap = tw.get("dimensionToAsinMap", {}) or {}
    variant_asins = sorted(set(amap.values())) if amap else []
    if not variant_asins and tw.get("currentAsin"):
        variant_asins = [tw["currentAsin"]]

    other_imgs = []
    for m in re.finditer(r'"hiRes":"(https://m\.media-amazon\.com/images/I/[^"]+)"', html):
        u = m.group(1).replace("\\/", "/")
        if u not in other_imgs:
            other_imgs.append(u)
    if main_img:
        other_imgs = [u for u in other_imgs if u != main_img]

    delivery = first_text(
        soup,
        ["#deliveryBlockMessage span[data-csa-c-delivery-type='delivery']", "#deliveryBlockMessage", "#mir-layout-DELIVERY_BLOCK"],
    )
    seller = first_text(soup, ["#haul-dp-desktop-ships-from-sold-by-string", "#merchantInfoFeature_feature_div", "#sellerProfileTriggerId"])
    seller_name = first_text(soup, ["#haul-dp-desktop-ships-from-sold-by-merchant-name-link", "#sellerProfileTriggerId"])
    if seller_name and seller_name not in seller:
        seller = (seller + " " + seller_name).strip()

    review_titles = [x.get_text(" ", strip=True) for x in soup.select("[class*='main-view-review-title-'], [data-hook='review-title'] span")]
    review_titles = [x for x in review_titles if x]
    review_texts = [x.get_text(" ", strip=True) for x in soup.select("span[class*='review-text_'], [class*='secondary-view-review-text-container-'] span, span[data-hook='review-body'] span")]
    review_texts = [x for x in review_texts if x]

    asin_url = extract_asin_from_url(url)
    asin_page = tw.get("currentAsin") or asin_url

    return {
        "产品URL": url,
        "产品名": title,
        "变体ASIN": ", ".join(variant_asins) if variant_asins else asin_page,
        "Product_details": "；".join(product_details),
        "颜色": "；".join(all_colors),
        "尺码": "；".join(all_sizes),
        "价格": price,
        "主图": main_img,
        "评分": rating,
        "评分数量": rating_count,
        "评价_评分摘要": "；".join(review_titles[:5]),
        "评价_内容摘录": "；".join(review_texts[:5]),
        "其它图片URL": "；".join(other_imgs[:20]),
        "配送信息": delivery,
        "卖家信息": seller,
    }


def main():
    args = parse_args()
    base_dir = Path(__file__).resolve().parent
    if args.input:
        xlsx_path = str(Path(args.input).expanduser().resolve())
        if not Path(xlsx_path).exists():
            raise SystemExit(f"输入文件不存在: {xlsx_path}")
    else:
        files = glob.glob(str(base_dir / "*.xlsx"))
        if not files:
            raise SystemExit(f"当前脚本目录未找到 xlsx 文件: {base_dir}")
        preferred = str(base_dir / "产品链接.xlsx")
        xlsx_path = preferred if preferred in files else files[0]
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    urls = []
    for row in ws.iter_rows(values_only=True):
        for c in row:
            if isinstance(c, str) and "amazon." in c and ("/dp/" in c or "/gp/product/" in c):
                urls.append(c.strip())
    urls = list(dict.fromkeys(urls))

    rows = []
    out_csv = args.output or build_default_output_csv(base_dir)
    with sync_playwright() as p:
        chrome_exe = args.chrome or find_chrome_executable()
        if not chrome_exe:
            raise SystemExit("未自动找到 Chrome。可用 --chrome 指定路径。")
        browser = p.chromium.launch(
            executable_path=chrome_exe,
            headless=args.headless or (not MANUAL_LOGIN),
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = browser.new_context(locale="en-US", user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Safari/537.36")
        page = context.new_page()
        manual_mode = MANUAL_LOGIN and not args.headless
        postal_settled = not args.postal
        use_gui = args.gui or os.environ.get("OPENURL_GUI") == "1"

        try:
            page.goto("https://www.amazon.com/", wait_until="domcontentloaded", timeout=60000)
            if manual_mode:
                wait_for_manual_ready(use_gui)
                postal_settled = True
            elif args.postal:
                attempts = 0
                while (not postal_settled) and attempts < 3:
                    attempts += 1
                    if attempts > 1:
                        print(f"未检测到邮编/邮编码 {args.postal}，正在重试设置...")
                    postal_settled = set_postal_code(page, args.postal)
                if not postal_settled:
                    print(f"警告: 未确认邮编/邮政编码已应用: {args.postal}。继续抓取。")

            for u in urls:
                try:
                    reached = goto_product_page(page, u, timeout=90000)
                    wait_for_product_or_block(page, args.wait_ms)
                    html = page.content()
                    if (not reached and not on_product_page(page, u)) or is_amazon_block_page(html):
                        rows.append(
                            {
                                "产品URL": u,
                                "产品名": "",
                                "变体ASIN": extract_asin_from_url(u),
                                "Product_details": "",
                                "颜色": "",
                                "尺码": "",
                                "价格": "",
                                "主图": "",
                                "评分": "",
                                "评分数量": "",
                                "评价_评分摘要": "",
                                "评价_内容摘录": "触发Amazon反爬/验证页，需人工登录后重试",
                                "其它图片URL": "",
                                "配送信息": "",
                                "卖家信息": "",
                            }
                        )
                        continue
                    rows.append(parse_product(html, u))
                except Exception as e:
                    rows.append(
                        {
                            "产品URL": u,
                            "产品名": "",
                            "变体ASIN": extract_asin_from_url(u),
                            "Product_details": "",
                            "颜色": "",
                            "尺码": "",
                            "价格": "",
                            "主图": "",
                            "评分": "",
                            "评分数量": "",
                            "评价_评分摘要": "",
                            "评价_内容摘录": f"抓取失败: {e}",
                            "其它图片URL": "",
                            "配送信息": "",
                            "卖家信息": "",
                        }
                    )
        finally:
            try:
                context.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass

    with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for r in rows:
            w.writerow(r)
    print(out_csv)
    print(json.dumps(rows, ensure_ascii=True))


if __name__ == "__main__":
    main()
