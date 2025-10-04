from selenium import webdriver
from selenium.webdriver.chrome.options import Options
import requests
import pandas as pd
from datetime import datetime

# === STEP 1: Connect to your already open, logged-in Chrome session ===
chrome_options = Options()
chrome_options.debugger_address = "127.0.0.1:9222"  # Chrome must be running with --remote-debugging-port=9222
driver = webdriver.Chrome(options=chrome_options)

# Load homepage (needed for domain cookies)
driver.get("https://transpacbrands.com")
driver.implicitly_wait(3)

# === STEP 2: Extract cookies from browser session ===
selenium_cookies = driver.get_cookies()
driver.quit()

# === STEP 3: Apply cookies to a requests.Session() ===
session = requests.Session()
for cookie in selenium_cookies:
    # Keep only name and value (domain scoping handled by requests when making calls)
    session.cookies.set(cookie["name"], cookie["value"])

# === STEP 4: Setup headers ===
base_domain = "https://transpacbrands.com"
base_url = f"{base_domain}/collections/tp-holiday"
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
    "Accept-Language": "en-US,en;q=0.9,ar-JO;q=0.8,ar;q=0.7",
    "Referer": base_url,
    "Cache-Control": "max-age=0",
    "Upgrade-Insecure-Requests": "1",
}

# === STEP 5: Scraping loop ===
all_products = {}  # sku -> (title, url_handle, type)
page = 1

while True:
    params = {
        "filter.v.availability": "1",
        "page": page
    }

    r = session.get(base_url, headers=headers, params=params, timeout=30)
    r.raise_for_status()
    html = r.text

    if "products\\/" not in html:
        break  # end of collection

    try:
        raw_product_list = html.split("web-pixels-manager-setup")[1].split("</script>")[0]
    except IndexError:
        print("⚠️ Unable to locate product block on page", page)
        break

    sep_product_list = raw_product_list.split("\\\"product\\\"")
    
    new_found = 0
    for p in sep_product_list[1:]:
        try:
            title = p.split("\\\",\\\"vendor\\\"")[0].split("\":\\\"")[1]
            url_handle = p.split("?_pos=")[0].split("products\\/")[1]
            type_ = p.split("type\\\":\\\"")[1].split("\\")[0]
            sku = p.split("sku\\\":\\\"")[1].split("\\")[0]
            if sku and sku not in all_products:
                all_products[sku] = (title, url_handle, type_)
                new_found += 1
        except Exception:
            continue

    if new_found == 0:
        break
    
    print(f"✅ Page {page} scraped, {new_found} products")
    page += 1

# === Step 6: Build DataFrame and write to Excel ===
rows = []
for sku, (title, url_handle, type_) in all_products.items():
    full_url = f"{base_domain}/products/{url_handle}"
    rows.append({
        "SKU": sku,
        "Title": title,
        "Type": type_,
        "Product Handle": url_handle,
        "Product URL": full_url
    })

df = pd.DataFrame(rows, columns=["SKU", "Title", "Type", "Product Handle", "Product URL"])

# Choose a filename with timestamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
xlsx_name = f"transpac_tp_holiday_products.xlsx"

# Write Excel with auto column widths
with pd.ExcelWriter(xlsx_name, engine="openpyxl") as writer:
    sheet_name = "Products"
    df.to_excel(writer, sheet_name=sheet_name, index=False)

    # Autosize columns
    ws = writer.sheets[sheet_name]
    for col_idx, col_name in enumerate(df.columns, 1):
        # Determine max length among header and column values
        try:
            max_len = max(
                len(str(col_name)),
                *(len(str(v)) for v in df[col_name].astype(str).values)
            )
        except ValueError:
            max_len = len(str(col_name))
        # Add a little padding
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 80)

print("\n=== Unique Products ===")
print(f"Total: {len(all_products)}")
print(f"Saved to: {xlsx_name}")
