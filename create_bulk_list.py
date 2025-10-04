import pandas as pd
import numpy as np

# === CONFIG ===
INPUT_FILE = "tp-unit-case.xlsx"
OUTPUT_FILE = "amazon-ready.xlsx"
# ==============

def safe_float(v):
    try:
        return float(str(v).replace("$", "").strip())
    except:
        return np.nan

def safe_int(v):
    try:
        return int(str(v).strip())
    except:
        return np.nan

def main():
    df = pd.read_excel(INPUT_FILE)

    # Ensure expected columns exist
    required_cols = ["SKU", "Title", "Type", "Qty", "Price", "Orderable",
                     "InnerPack", "Material", "CasePack", "W", "D", "H", "Weight",
                     "Description", "Bullet1", "Bullet2", "Bullet3", "Tags", "Occasion", "UPC", "Image"]
    for c in required_cols:
        if c not in df.columns:
            df[c] = ""

    rows = []
    for _, r in df.iterrows():
        sku = str(r["SKU"]).strip()
        qty = safe_int(r["Qty"])
        price = safe_float(r["Price"])
        orderable = str(r["Orderable"]).strip().capitalize()  # Yes / No
        innerpack = safe_float(r["InnerPack"])
        weight = safe_float(r["Weight"])
        w = safe_float(r["W"])
        d = safe_float(r["D"])
        h = safe_float(r["H"])

        # --- Dimension logic ---
        if pd.notna(w) and pd.notna(d):
            length = max(w, d)
            width = min(w, d)
        else:
            length, width = w, d

        # --- Height ---
        height = h

        # --- Price logic ---
        list_price = price
        cost_price = price * qty if r["Type"].lower() == "case" else price

        # --- UPC only for Unit ---
        upc = r["UPC"] if r["Type"].lower() == "unit" else ""

        # --- Package quantity only for Case ---
        package_qty = qty if r["Type"].lower() == "case" else ""

        # --- Core product info ---
        row = {
            "Vendor Code": "WJ2WX",
            "Vendor SKU": sku,
            "Product Type": "FIGURINE",
            "Item Name": r["Title"],
            "Brand Name": "Transpac Imports, Inc.",
            "External Product ID Type": "UPC" if upc else "",
            "External Product ID": upc,
            "Product Category": "Home Decor",
            "Product Subcategory": "Collectibles",
            "Item Type Keyword": "collectible-figurines",
            "Package Level": r["Type"],
            "Package Contains SKU Quantity": package_qty,
            "Package Contains SKU Identifier": sku.split("-")[0] if r["Type"].lower() == "case" else "",
            "Is Package Level Orderable": orderable,
            "Model Number": sku,
            "Model Name": r["Title"],
            "Manufacturer": "Transpac Imports",
            "List Price": "0.0",
            "Cost Price": cost_price,
            "Bullet Point 1": r["Bullet1"],
            "Bullet Point 2": r["Bullet2"],
            "Bullet Point 3": r["Bullet3"],
            "Generic Keyword": r["Tags"],
            "Material": r["Material"],
            "Number of Items": 1,
            "Item Type Name": "Figurine",
            "Product Description": r["Description"],
            "Color": "Multicolor",
            "Number of Pieces": innerpack,
            "Occasion": r["Occasion"],
            "Country of Origin": "China",
            "Item Length": length,
            "Item Length Unit": "Inches",
            "Item Width": width,
            "Item Width Unit": "Inches",
            "Item Height": height,
            "Item Height Unit": "Inches",
            "Item Weight": weight,
            "Item Weight Unit": "Pounds",
            "Main Image URL": r["Image"]
        }

        rows.append(row)

    out_df = pd.DataFrame(rows)

    # Maintain Amazon's column order as in your provided template
    amazon_order = [
        "Vendor Code", "Vendor SKU", "Product Type", "Item Name", "Brand Name",
        "External Product ID Type", "External Product ID",
        "Product Category", "Product Subcategory", "Item Type Keyword",
        "Package Level", "Package Contains SKU Quantity", "Package Contains SKU Identifier",
        "Is Package Level Orderable", "Model Number", "Model Name", "Manufacturer",
        "List Price", "Cost Price", "Bullet Point 1", "Bullet Point 2", "Bullet Point 3",
        "Generic Keyword", "Material", "Number of Items", "Item Type Name",
        "Product Description", "Color", "Number of Pieces", "Occasion",
        "Country of Origin", "Item Length", "Item Length Unit", "Item Width", "Item Width Unit",
        "Item Height", "Item Height Unit", "Item Weight", "Item Weight Unit",
        "Main Image URL"
    ]

    out_df = out_df.reindex(columns=amazon_order)
    out_df.to_excel(OUTPUT_FILE, index=False)
    print(f"✅ Vendor Central sheet saved as: {OUTPUT_FILE}")

if __name__ == "__main__":
    main()
