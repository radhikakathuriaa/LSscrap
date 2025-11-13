#!/usr/bin/env python3
"""
lsscrap_bs4_selenium_multi_us_v3.py (custom image fields)

Multiple-ASIN Amazon scraper (Selenium + BeautifulSoup) with:
 - input cleaning (sanitize_and_extract) to recover ASINs from malformed strings
 - retries, debug artifacts, partial saves
 - sets delivery ZIP to Seattle (98101)
 - improved description extraction for Luxury pages
 - IMAGE FIELDS per user request:
     main_image, hires_image, all_images, swatch_images, image_selector_used

Usage:
 - put product links or ASINs in input_urls.xlsx under column 'urls'
 - run: python lsscrap_bs4_selenium_multi_us_v3.py
"""

import os
import re
import time
import json
import logging
from datetime import datetime
from time import sleep

import pandas as pd
from bs4 import BeautifulSoup

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException, TimeoutException
from webdriver_manager.chrome import ChromeDriverManager

# ---------- CONFIG ----------
INPUT_XLSX = "input_urls.xlsx"
PARTIAL_CSV = "results_partial.csv"
OUTPUT_BASE = "results"
DEBUG_DIR = "debug"
DEFAULT_URL = "https://www.amazon.com/dp/B0FGYGGCXZ"

ZIPCODE = "98101"   # Seattle
HEADLESS = False
SLEEP_AFTER_NAV = 2.0
MAX_RETRIES = 3
RETRY_BACKOFF = 2.0   # multiplier (exponential)

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
              "AppleWebKit/537.36 (KHTML, like Gecko) "
              "Chrome/120.0.0.0 Safari/537.36")

CAPTCHA_KEYWORDS = ["robot check", "captcha", "enter the characters", "are you a robot", "validatecaptcha"]

# Luxury selectors
LUXURY_BRAND_SEL = "#bond-byLine-desktop"
LUXURY_SIZE_OPTS = "#native_dropdown_selected_size_name option"
LUXURY_BULLETS = "ul.bondFeatureBulletsList li"
LUXURY_FIT_TIPS = "div.a-expander-content ul.bondExpanderText li"
LUXURY_COLOR_PROMPT = "#variation_color_name span.a-dropdown-prompt"
LUXURY_PRICE = "span.a-price.bondApexPrice span.a-offscreen"
LUXURY_BUYBOX_MSG = "#bond-buybox-partial-message"
LUXURY_ABOUT_CONTAINER = ".bondAboutTheDesignerText, .bondAboutTheDesignerTextContainer .bondAboutTheDesignerText"

# Generic selectors
GENERIC_TITLE = "#productTitle"
GENERIC_BYLINE = "#bylineInfo"
GENERIC_PRICE = "span.a-price > span.a-offscreen, #priceblock_ourprice, #priceblock_dealprice"

# ---------- LOGGING ----------
logger = logging.getLogger("lsscrap")
logger.setLevel(logging.INFO)
if not logger.handlers:
    ch = logging.StreamHandler()
    ch.setFormatter(logging.Formatter("%(asctime)s %(levelname)s: %(message)s", "%H:%M:%S"))
    logger.addHandler(ch)

# ---------- regex ----------
# match 10-character ASIN anywhere
_ASIN_RE = re.compile(r"\b([A-Z0-9]{10})\b", re.I)
# original asin extraction pattern (for URLs)
asin_re = re.compile(r"(?:/dp/|/gp/product/|asin=)([A-Z0-9]{10})", re.I)

# ---------- utilities ----------
def ensure_input_file():
    if os.path.exists(INPUT_XLSX):
        try:
            df = pd.read_excel(INPUT_XLSX, engine="openpyxl")
            if "urls" in df.columns and len(df) > 0:
                logger.info("Loaded input file '%s' (%d rows).", INPUT_XLSX, len(df))
                return df
        except Exception:
            logger.warning("Failed to read input file; recreating default.")
    df = pd.DataFrame({"urls": [DEFAULT_URL]})
    df.to_excel(INPUT_XLSX, index=False, engine="openpyxl")
    logger.info("Created default input file '%s' with URL %s", INPUT_XLSX, DEFAULT_URL)
    return df


def sanitize_and_extract(url_like):
    """
    Clean an input string and return (asin_or_None, visit_url)
    - finds first 10-char ASIN anywhere and returns canonical https://www.amazon.com/dp/ASIN
    - if no ASIN found, performs light cleanup of repeated patterns and returns that cleaned string
    """
    s = str(url_like).strip()
    m = _ASIN_RE.search(s)
    if m:
        asin = m.group(1).upper()
        clean_url = f"https://www.amazon.com/dp/{asin}"
        return asin, clean_url

    # No ASIN: attempt to remove repeated 'www.amazon.com' patterns and redundant prefixes
    cleaned = re.sub(r"(?:https?://)?(?:www\.)+(?:www\.)*", "https://www.", s, flags=re.I)
    cleaned = re.sub(r"(?:/www\.amazon\.com)+", "", cleaned, flags=re.I)
    # If cleaned now contains '/dp/<ASIN>' pattern, try again
    m2 = asin_re.search(cleaned)
    if m2:
        asin = m2.group(1).upper()
        clean_url = f"https://www.amazon.com/dp/{asin}"
        return asin, clean_url

    return None, cleaned


# ---------- IMAGE EXTRACTOR (per spec) ----------
def extract_images(soup):
    main_image = "not found"
    hires_image = "not found"
    all_images = "not found"
    swatch_images = "not found"
    selector_used = "not found"
    img = soup.select_one("img#landingImage, img[data-a-image-name='landingImage']")
    if img:
        selector_used = "img#landingImage"
        main_image = img.get("src") or img.get("data-src") or "not found"
        hires_image = img.get("data-old-hires") or img.get("data-src") or "not found"
        dai = img.get("data-a-dynamic-image")
        if dai:
            try:
                data = json.loads(dai)
                keys = list(data.keys())
                if keys:
                    all_images = " | ".join(keys)
            except Exception:
                pass
    # thumbnails / swatches
    candidates = []
    for sel in [
        "div#altImages img",
        "ol#altImages li img",
        "li.imageThumbnail img",
        "div#imageBlockThumbs img",
        "[data-action='thumb-action'] img",
        ".imgTagWrapper img",
    ]:
        for im in soup.select(sel):
            url = im.get("src") or im.get("data-src") or im.get("data-old-hires") or im.get("data-a-dynamic-image")
            if not url:
                continue
            if isinstance(url, str) and url not in candidates:
                candidates.append(url)
            elif isinstance(url, dict):
                # sometimes data-a-dynamic-image is a JSON string -> treat keys
                try:
                    data = json.loads(url)
                    for k in data.keys():
                        if k not in candidates:
                            candidates.append(k)
                except Exception:
                    pass
    if candidates:
        swatch_images = " | ".join(candidates)
    return {
        "main_image": main_image,
        "hires_image": hires_image,
        "all_images": all_images,
        "swatch_images": swatch_images,
        "image_selector_used": selector_used,
    }


# ---------- extractors ----------

def extract_description_best(soup):
    # 1) known selectors
    for sel in ("#productDescription", "#aplus", "#feature-bullets", ".a-section .a-spacing-small", ".bondExpanderText"):
        node = soup.select_one(sel)
        if node:
            txt = node.get_text(" ", strip=True)
            if txt and len(txt) > 20:
                return txt
    # 2) deep nested spans like /div/.../p/span/span
    deep_desc = soup.select("div p span span")
    for node in deep_desc:
        txt = node.get_text(" ", strip=True)
        if txt and len(txt) > 40:
            return txt
    # 3) fallback - longest candidate block excluding boilerplate
    candidates = []
    blacklist = ("you may also like","add to list","returns","privacy","free returns","buybox")
    for tag in soup.find_all(['p','span','div']):
        txt = tag.get_text(" ", strip=True)
        if not txt or len(txt) < 40:
            continue
        low = txt.lower()
        if any(b in low for b in blacklist):
            continue
        candidates.append(txt)
    if candidates:
        candidates.sort(key=len, reverse=True)
        return candidates[0]
    return "not found"


def extract_about_designer(soup):
    el = soup.select_one(LUXURY_ABOUT_CONTAINER)
    if el:
        txt = el.get_text(" ", strip=True)
        if txt and len(txt) > 10:
            return txt
    # fallback: paragraphs mentioning founded or creative director
    for p in soup.find_all(['p','div','span']):
        txt = p.get_text(" ", strip=True)
        if not txt:
            continue
        if ("founded" in txt.lower() or "creative director" in txt.lower() or "founded by" in txt.lower()) and len(txt) > 40:
            return txt
    return "not found"


def extract_you_may_also_like(soup, max_items=8):
    heading = soup.find(lambda t: t.name in ("h1","h2","h3","h4") and "you may also like" in t.get_text(" ", strip=True).lower())
    items = []
    if heading:
        for c in (heading.parent, heading.find_next_sibling(), heading.parent.find_next_sibling() if heading.parent else None):
            if not c:
                continue
            for a in c.find_all("a", href=True):
                m = asin_re.search(a['href'])
                title = a.get_text(" ", strip=True)
                if m and title and len(title) > 2:
                    items.append({"asin": m.group(1).upper(), "title": title, "href": a['href']})
            if items:
                seen = set()
                uniq = []
                for it in items:
                    if it['asin'] not in seen:
                        seen.add(it['asin'])
                        uniq.append(it)
                return uniq[:max_items]
    anchors = soup.find_all("a", href=True)
    seen = set()
    uniq = []
    for a in anchors:
        href = a['href']
        m = asin_re.search(href)
        if m:
            title = a.get_text(" ", strip=True)
            if not title or len(title) < 3:
                continue
            asin = m.group(1).upper()
            if asin in seen:
                continue
            seen.add(asin)
            uniq.append({"asin": asin, "title": title, "href": href})
        if len(uniq) >= max_items:
            break
    return uniq if uniq else "not found"


# ---------- parsers ----------

def parse_luxury_page(soup, asin, url):
    brand = soup.select_one(LUXURY_BRAND_SEL).get_text(" ", strip=True) if soup.select_one(LUXURY_BRAND_SEL) else "not found"
    sizes = []
    for opt in soup.select(LUXURY_SIZE_OPTS):
        txt = opt.get("data-a-html-content") or opt.get_text(" ", strip=True)
        if txt and "select" not in txt.lower():
            sizes.append(txt.strip())
    bullets = [li.get_text(" ", strip=True) for li in soup.select(LUXURY_BULLETS)]
    fit_tips = [li.get_text(" ", strip=True) for li in soup.select(LUXURY_FIT_TIPS)]
    color = soup.select_one(LUXURY_COLOR_PROMPT).get_text(" ", strip=True) if soup.select_one(LUXURY_COLOR_PROMPT) else "not found"
    price = soup.select_one(LUXURY_PRICE).get_text(" ", strip=True) if soup.select_one(LUXURY_PRICE) else "not found"
    buybox_msg = soup.select_one(LUXURY_BUYBOX_MSG).get_text(" ", strip=True) if soup.select_one(LUXURY_BUYBOX_MSG) else "not found"
    description = extract_description_best(soup)
    about_designer = extract_about_designer(soup)
    you_may = extract_you_may_also_like(soup)
    imgs = extract_images(soup)
    return {
        "url": url,
        "asin": asin,
        "brand": brand,
        "sizes": " | ".join(sizes) if sizes else "not found",
        "bullets": " | ".join(bullets) if bullets else "not found",
        "fit_tips": " | ".join(fit_tips) if fit_tips else "not found",
        "color": color,
        "price": price,
        "buybox_message": buybox_msg,
        "description": description,
        "about_designer": about_designer,
        "you_may_also_like": json.dumps(you_may, ensure_ascii=False) if you_may != "not found" else "not found",
        "main_image": imgs["main_image"],
        "hires_image": imgs["hires_image"],
        "all_images": imgs["all_images"],
        "swatch_images": imgs["swatch_images"],
        "image_selector_used": imgs["image_selector_used"],
    }


def parse_generic_page(soup, asin, url):
    def safe(sel):
        el = soup.select_one(sel)
        return el.get_text(" ", strip=True) if el else "not found"

    title = safe(GENERIC_TITLE)
    brand = safe(GENERIC_BYLINE)
    price = safe(GENERIC_PRICE)
    description = extract_description_best(soup)
    you_may = extract_you_may_also_like(soup)
    imgs = extract_images(soup)
    return {
        "url": url,
        "asin": asin,
        "title": title,
        "brand": brand,
        "price": price,
        "description": description,
        "you_may_also_like": json.dumps(you_may, ensure_ascii=False) if you_may != "not found" else "not found",
        "main_image": imgs["main_image"],
        "hires_image": imgs["hires_image"],
        "all_images": imgs["all_images"],
        "swatch_images": imgs["swatch_images"],
        "image_selector_used": imgs["image_selector_used"],
    }


# ---------- save helpers ----------

def save_partial(results):
    try:
        pd.DataFrame(results).to_csv(PARTIAL_CSV, index=False)
    except Exception:
        logger.exception("Failed to write partial CSV")


def save_final(input_df, scraped_df):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_name = f"{OUTPUT_BASE}_{ts}.xlsx"
    try:
        with pd.ExcelWriter(out_name, engine="openpyxl") as w:
            input_df.to_excel(w, sheet_name="Input", index=False)
            scraped_df.to_excel(w, sheet_name="Scraped", index=False)
        logger.info("Saved final workbook: %s", os.path.abspath(out_name))
        return [os.path.abspath(out_name)]
    except Exception:
        logger.exception("Could not write Excel; saving CSV fallback.")
        csv_out = f"{OUTPUT_BASE}_{ts}.csv"
        scraped_df.to_csv(csv_out, index=False)
        return [os.path.abspath(csv_out)]


# ---------- main ----------

def make_driver():
    opts = Options()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument(f"user-agent={USER_AGENT}")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    # reduce image load for speed; comment out to load images
    opts.add_experimental_option("prefs", {"profile.managed_default_content_settings.images": 2})

    chromedriver_path = ChromeDriverManager().install()
    driver = webdriver.Chrome(service=Service(chromedriver_path), options=opts)
    driver.set_page_load_timeout(60)
    logger.info("ChromeDriver started.")

    # Attempt to set cookies + ZIP (best-effort)
    try:
        driver.get("https://www.amazon.com/")
        time.sleep(1.2)
        driver.add_cookie({"name": "i18n-prefs", "value": "USD", "domain": ".amazon.com"})
        driver.add_cookie({"name": "lc-main", "value": "en_US", "domain": ".amazon.com"})
        driver.refresh()
        logger.info("Set cookies to USD / en_US")
    except Exception as e:
        logger.warning("Could not set cookies: %s", e)

    # Try to set ZIP via UI
    try:
        WebDriverWait(driver, 6).until(EC.element_to_be_clickable((By.ID, "nav-global-location-popover-link"))).click()
        zip_input = WebDriverWait(driver, 6).until(EC.presence_of_element_located((By.ID, "GLUXZipUpdateInput")))
        zip_input.clear()
        zip_input.send_keys(ZIPCODE)
        time.sleep(0.4)
        zip_input.send_keys(Keys.RETURN)
        try:
            WebDriverWait(driver, 3).until(EC.element_to_be_clickable((By.ID, "GLUXConfirmClose"))).click()
        except Exception:
            pass
        time.sleep(0.8)
        logger.info("Attempted to set delivery ZIP to %s", ZIPCODE)
    except Exception as e:
        logger.debug("Could not set ZIP via UI (best-effort): %s", e)

    return driver


def detect_captcha(html):
    if not html:
        return False
    low = html.lower()
    if "<title>robot check" in low:
        return True
    for kw in CAPTCHA_KEYWORDS:
        if kw in low:
            return True
    return False


def save_debug(asin, html, driver, tag=""):
    try:
        os.makedirs(DEBUG_DIR, exist_ok=True)
        ts = datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")
        safe_asin = asin or "unknown"
        html_path = os.path.join(DEBUG_DIR, f"{safe_asin}_{tag}_{ts}.html")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(html or "")
        try:
            shots = os.path.join(DEBUG_DIR, "screenshots"); os.makedirs(shots, exist_ok=True)
            png = os.path.join(shots, f"{safe_asin}_{tag}_{ts}.png")
            if driver:
                driver.save_screenshot(png)
        except Exception:
            pass
        logger.info("Saved debug: %s", html_path)
        return html_path
    except Exception:
        logger.exception("Failed saving debug artifact for %s", asin)
        return None


def main():
    df_in = ensure_input_file()
    urls = df_in["urls"].astype(str).tolist()
    if not urls:
        logger.error("No URLs to scrape.")
        return

    driver = make_driver()
    results = []
    captcha_prompted = False

    total = len(urls)
    for idx, raw in enumerate(urls, 1):
        raw_input = raw.strip()
        asin, visit_url = sanitize_and_extract(raw_input)
        if asin:
            logger.info("Sanitized input -> ASIN %s, visit URL %s", asin, visit_url)
        else:
            logger.info("No ASIN found in input; will visit cleaned URL: %s", visit_url)

        logger.info("Processing %d/%d: %s", idx, total, visit_url)
        success = False
        attempt = 0
        last_error_reason = ""

        while attempt < MAX_RETRIES and not success:
            attempt += 1
            if attempt > 1:
                wait_seconds = (RETRY_BACKOFF ** (attempt-1))
                logger.info("Retrying %s (attempt %d) after %.1fs", asin or visit_url, attempt, wait_seconds)
                sleep(wait_seconds)

            try:
                # navigate
                try:
                    driver.get(visit_url)
                except (WebDriverException, TimeoutException):
                    try:
                        driver.execute_script("window.location.href = arguments[0];", visit_url)
                    except Exception:
                        pass
                time.sleep(SLEEP_AFTER_NAV)
                html = driver.page_source

                # captcha handling
                if detect_captcha(html):
                    last_error_reason = "captcha"
                    logger.warning("CAPTCHA detected for %s on attempt %d.", asin or visit_url, attempt)
                    save_debug(asin, html, driver, tag=f"captcha_attempt{attempt}")
                    if not captcha_prompted:
                        captcha_prompted = True
                        input("CAPTCHA detected. Please solve it in the Chrome window, then press ENTER here to continue...")
                        try:
                            driver.refresh()
                        except Exception:
                            driver.get(visit_url)
                        time.sleep(SLEEP_AFTER_NAV)
                        html = driver.page_source
                        if detect_captcha(html):
                            logger.error("Still CAPTCHA after manual solve for %s.", asin or visit_url)
                            continue
                    else:
                        logger.error("CAPTCHA persists after manual solve for %s.", asin or visit_url)
                        break

                if not html or len(html) < 200:
                    last_error_reason = "empty_page"
                    logger.warning("Empty or tiny page for %s on attempt %d (len=%d).", asin or visit_url, attempt, len(html) if html else 0)
                    save_debug(asin, html, driver, tag=f"empty_attempt{attempt}")
                    continue

                soup = BeautifulSoup(html, "lxml")
                if soup.select_one(LUXURY_BRAND_SEL) or soup.select(LUXURY_SIZE_OPTS):
                    parsed = parse_luxury_page(soup, asin or "unknown", visit_url)
                else:
                    parsed = parse_generic_page(soup, asin or "unknown", visit_url)

                # validation - require at least one of description/title/brand
                ok_parse = any(parsed.get(k) and parsed.get(k) != "not found" for k in ("description", "title", "brand"))
                if not ok_parse:
                    last_error_reason = "parse_failed"
                    logger.warning("Parse produced no key fields for %s on attempt %d.", asin or visit_url, attempt)
                    save_debug(asin, html, driver, tag=f"parse_failed_attempt{attempt}")
                    continue

                parsed["_attempts"] = attempt
                parsed["_error_reason"] = ""
                results.append(parsed)
                save_partial(results)
                logger.info("✔ Scraped %s (attempt %d)", asin or visit_url, attempt)
                success = True

            except Exception as e:
                last_error_reason = "exception"
                logger.exception("Exception scraping %s on attempt %d: %s", asin or visit_url, attempt, e)
                try:
                    html = driver.page_source
                except Exception:
                    html = ""
                save_debug(asin, html, driver, tag=f"exception_attempt{attempt}")
                # continue to retry

        if not success:
            results.append({
                "url": visit_url,
                "asin": asin or "not found",
                "title": "not found",
                "brand": "not found",
                "price": "not found",
                "description": "not found",
                "you_may_also_like": "not found",
                "main_image": "not found",
                "hires_image": "not found",
                "all_images": "not found",
                "swatch_images": "not found",
                "image_selector_used": "not found",
                "_attempts": attempt,
                "_error_reason": last_error_reason or "unknown",
            })
            save_partial(results)
            logger.error("✖ Failed %s after %d attempts. Reason: %s", asin or visit_url, attempt, last_error_reason)

    try:
        driver.quit()
    except Exception:
        pass

    df_out = pd.DataFrame(results)
    saved_paths = save_final(df_in, df_out)
    logger.info("Done. Saved: %s", saved_paths)


if __name__ == "__main__":
    main()
