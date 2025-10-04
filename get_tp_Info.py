import requests
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from urllib.parse import urlparse
from datetime import datetime
import sys
import os
import re
import math

# ====== CONFIG ======
INPUT_XLSX = "transpac_tp_holiday_products.xlsx"  # <- replace with your file name
BASE_DOMAIN = "https://transpacbrands.com"
TIMEOUT = 30
# ====================

def make_session_with_retries():
    sess = requests.Session()
    retries = Retry(
        total=5,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retries)
    sess.mount("https://", adapter)
    sess.mount("http://", adapter)
    return sess

def connect_and_copy_cookies():
    chrome_options = Options()
    chrome_options.debugger_address = "127.0.0.1:9222"
    driver = webdriver.Chrome(options=chrome_options)
    driver.get(BASE_DOMAIN)
    driver.implicitly_wait(3)
    selenium_cookies = driver.get_cookies()
    driver.quit()
    session = make_session_with_retries()
    for c in selenium_cookies:
        session.cookies.set(c["name"], c["value"])
    return session

def load_urls_from_excel(path):
    df = pd.read_excel(path, engine="openpyxl")
    cols = {c.lower(): c for c in df.columns}
    sku_col = cols.get("sku")
    url_col = cols.get("product url")
    handle_col = cols.get("product handle")
    if not (url_col or handle_col):
        raise ValueError("Excel must have either 'Product URL' or 'Product Handle' column.")
    rows = []
    for _, row in df.iterrows():
        sku = str(row[sku_col]).strip() if sku_col else ""
        if url_col and pd.notna(row[url_col]) and str(row[url_col]).strip():
            url = str(row[url_col]).strip()
        else:
            handle = str(row[handle_col]).strip()
            if not handle:
                continue
            if "/products/" in handle:
                if handle.startswith("http"):
                    url = handle
                else:
                    url = f"{BASE_DOMAIN}{handle if handle.startswith('/') else '/' + handle}"
            else:
                url = f"{BASE_DOMAIN}/products/{handle}"
        rows.append((sku, url))
    return rows

def safe_split(text, start, after, default=""):
    try:
        part = text.split(start, 1)[1]
        return part.split(after, 1)[0]
    except Exception:
        return default

def parse_dimensions_from_html(html):
    w = safe_split(html, "Width:", "<").strip()
    d = safe_split(html, "Depth:", "<").strip()
    h = safe_split(html, "Height:", "<").strip()
    if any([w, d, h]):
        return (w, d, h)
    spans = html.split("metafield-dimension_value\">")[1:]
    values = []
    for s in spans:
        values.append(s.split("<", 1)[0].strip())
    if len(values) >= 3:
        return (values[0], values[1], values[2])
    m = re.search(r'(\d+(?:\.\d+)?)\s*[″"]?\s*[xX]\s*(\d+(?:\.\d+)?)\s*[″"]?\s*[xX]\s*(\d+(?:\.\d+)?)', html)
    if m:
        return (m.group(1), m.group(2), m.group(3))
    return ("", "", "")

def detect_occasion(title):
    title_lower = title.lower()
    if "christmas" in title_lower:
        return "Christmas"
    elif "halloween" in title_lower:
        return "Halloween"
    elif "easter" in title_lower:
        return "Easter"
    else:
        return "Holiday"

def main():
    if not os.path.exists(INPUT_XLSX):
        print(f"Input Excel not found: {INPUT_XLSX}")
        sys.exit(1)

    df = pd.read_excel(INPUT_XLSX, engine="openpyxl")
    if "SKU" not in df.columns:
        print("SKU column is required.")
        sys.exit(1)
    sku_col = "SKU"

    new_cols = [
        "Title", "Type", "Tags", "Occasion",
        "UPC", "Image", "Material", "InnerPack", "CasePack",
        "W", "D", "H", "Weight",
        "Qty1", "Price1", "Qty2", "Price2", "Qty3", "Price3",
        "Description", "Bullet1", "Bullet2", "Bullet3"
    ]
    for c in new_cols:
        if c not in df.columns:
            df[c] = ""

    row_index_by_sku = {str(v).strip(): i for i, v in df[sku_col].items() if str(v).strip()}
    products = load_urls_from_excel(INPUT_XLSX)
    if not products:
        print("No product URLs found in the Excel.")
        sys.exit(0)
    print(f"Found {len(products)} products to check\n")

    session = connect_and_copy_cookies()
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    }

    ok = fail = 0
    for idx, (sku, url) in enumerate(products, 1):
        path = urlparse(url).path
        try:
            r = session.get(url, headers=headers, timeout=TIMEOUT)
            html = r.text
            status = r.status_code

            # === NEW FIELDS ===
            # --- Improved extraction from JS aco_allProducts block ---
            title_match = re.search(r"title:\s*`([^`]+)`", html)
            ptype_match = re.search(r"type:\s*`([^`]+)`", html)
            tags_match = re.search(r"tags:\s*\[(.*?)\]", html, re.S)

            title = title_match.group(1).strip() if title_match else ""
            ptype = ptype_match.group(1).strip() if ptype_match else ""
            tags = ""
            if tags_match:
                raw_tags = tags_match.group(1)
                # Clean out quotes, brackets, and spaces
                tags_list = re.findall(r"['\"]([^'\"]+)['\"]", raw_tags)
                tags = "; ".join(t.strip() for t in tags_list if t.strip())
            print(f"title : {title} | tags : {tags[0:20]}")


            upc = safe_split(html, '"mpn": "', '"')
            image = safe_split(html, '"image": [', ']')
            if image:
                try:
                    image = image.split('"')[1]
                except Exception:
                    image = ""
            desc_raw = safe_split(html, '"description": "', '","').replace("\\", "")
            material = safe_split(html, "Primary Material: ", "<")
            inner_pack = safe_split(html, "Inner Pack: ", "<")
            case_pack = safe_split(html, "Case Pack: ", "<")

            weight = ""
            try:
                weight_g = safe_split(html, ',"weight":', ",")
                if weight_g:
                    weight = str(float(weight_g) / 1000.0)
            except Exception:
                pass
            W, D, H = parse_dimensions_from_html(html)

            qty_price_pairs = []
            try:
                prices_block = html.split('<td style="width: 65.3097%;">Price Per Item</td>', 1)[1]
                prices_block = prices_block.split("/tbody", 1)[0]
                chunks = prices_block.split('<td style="width: 33.2743%;">')[1:]
                for ch in chunks:
                    parts = ch.split("</td>")
                    qty = parts[0].strip()
                    price = parts[1].split(">", 1)[1].split("<", 1)[0].strip()
                    qty_price_pairs.append((qty, price))
            except Exception:
                pass

            bullets = []
            try:
                if "Key Features:" in desc_raw and "Why You'll Love It:" in desc_raw:
                    bull = desc_raw.split("Key Features:")[1].split("Why You'll Love It:")[0]
                    parts = [b.strip() for b in bull.split("• ") if b.strip()]
                    bullets = parts[:3]
            except Exception:
                pass
            description = desc_raw
            try:
                if "Key Features:" in desc_raw and "Why You'll Love It:" in desc_raw:
                    description = desc_raw.split("Key Features:")[0] + "\nWhy You'll Love It\n" + desc_raw.split("Why You'll Love It:")[1]
            except Exception:
                pass

            row_i = row_index_by_sku.get(str(sku).strip())
            if row_i is not None:
                df.at[row_i, "Title"] = title
                df.at[row_i, "Type"] = ptype
                df.at[row_i, "Tags"] = tags
                df.at[row_i, "Occasion"] = detect_occasion(title)
                df.at[row_i, "UPC"] = upc
                df.at[row_i, "Image"] = image
                df.at[row_i, "Material"] = material
                df.at[row_i, "InnerPack"] = inner_pack
                df.at[row_i, "CasePack"] = case_pack
                df.at[row_i, "W"] = W
                df.at[row_i, "D"] = D
                df.at[row_i, "H"] = H
                df.at[row_i, "Weight"] = weight
                if len(qty_price_pairs) > 0:
                    df.at[row_i, "Qty1"], df.at[row_i, "Price1"] = qty_price_pairs[0]
                if len(qty_price_pairs) > 1:
                    df.at[row_i, "Qty2"], df.at[row_i, "Price2"] = qty_price_pairs[1]
                if len(qty_price_pairs) > 2:
                    df.at[row_i, "Qty3"], df.at[row_i, "Price3"] = qty_price_pairs[2]
                for bi in range(min(3, len(bullets))):
                    df.at[row_i, f"Bullet{bi+1}"] = bullets[bi]
                df.at[row_i, "Description"] = description

            if 200 <= status < 400:
                ok += 1
            else:
                fail += 1
        except requests.RequestException as e:
            print(f"⚠️ ({idx}/{len(products)}) SKU {sku or '-'} → {path} ERROR: {e}")
            fail += 1

    out_name = "tp_full.xlsx"
    with pd.ExcelWriter(out_name, engine="openpyxl") as writer:
        sheet_name = "Products"
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        for col_idx, col_name in enumerate(df.columns, 1):
            max_len = max(len(str(col_name)), *(len(str(v)) for v in df[col_name].astype(str).values))
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 80)

    print("\n=== HTTP Check Summary ===")
    print(f"Total: {len(products)}  |  OK: {ok}  |  Fail/Errors: {fail}")
    print(f"Saved enriched sheet to: {out_name}")

if __name__ == "__main__":
    main()
