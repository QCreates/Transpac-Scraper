import pandas as pd
import re

# === CONFIG ===
INPUT_FILE = "tp_full.xlsx"      # change to your actual file name
OUTPUT_FILE = "tp-unit-case.xlsx"
# ==============

def parse_price(p):
    if pd.isna(p):
        return None
    try:
        return float(re.sub(r"[^0-9.]", "", str(p)))
    except:
        return None

def select_qty(row):
    casepack = row.get("CasePack", 0)
    try:
        casepack = int(casepack)
    except:
        casepack = 0

    qty_price_pairs = []
    for i in range(1, 4):
        qty = row.get(f"Qty{i}")
        price = parse_price(row.get(f"Price{i}"))
        if pd.notna(qty) and price is not None:
            try:
                qty = int(qty)
                qty_price_pairs.append((qty, price))
            except:
                continue

    if not qty_price_pairs:
        return None, None

    # Sort by price ascending, then qty ascending (for tie-break checks)
    qty_price_pairs.sort(key=lambda x: (x[1], x[0]))

    # Step 1: remove options > 50 if possible
    under_50 = [(q, p) for q, p in qty_price_pairs if q <= 50]
    chosen = None

    if under_50:
        # Step 2: prefer ones divisible by casepack (if casepack valid)
        if casepack > 0:
            divisible = [(q, p) for q, p in under_50 if q % casepack == 0]
            if divisible:
                # If multiple have same price, pick smaller qty for same price
                best_price = min(p for _, p in divisible)
                same_price = [q for q, p in divisible if p == best_price]
                if len(same_price) > 1:
                    chosen_qty = min(same_price)
                    chosen_price = best_price
                else:
                    # Otherwise pick largest qty under 50 divisible by casepack
                    chosen_qty, chosen_price = max(divisible, key=lambda x: x[0])
                return chosen_qty, chosen_price
        # Fallback to cheapest under 50
        chosen_qty, chosen_price = under_50[0]
        return chosen_qty, chosen_price
    else:
        # No qty <= 50, pick smallest overall
        chosen_qty, chosen_price = min(qty_price_pairs, key=lambda x: x[0])
        return chosen_qty, chosen_price


def process_file():
    df = pd.read_excel(INPUT_FILE)
    output_rows = []

    for _, row in df.iterrows():
        sku = row["SKU"]
        cost = (float)((row.get("Price1", ""))[1:])
        
        if cost > 10:
            price = cost * 2
        elif cost > 5:
            price = cost * 2.5
        else:
            price = cost * 3

        base_fields = {
            "SKU": sku,
            "Title": row.get("Title", ""),
            "Type": "Unit",
            "Product Handle": row.get("Product Handle", ""),
            "Product URL": row.get("Product URL", ""),
            "Tags": row.get("Tags", ""),
            "Occasion": row.get("Occasion", ""),
            "UPC": row.get("UPC", ""),
            "Image": row.get("Image", ""),
            "Material": row.get("Material", ""),
            "InnerPack": row.get("InnerPack", ""),
            "CasePack": row.get("CasePack", ""),
            "W": row.get("W", ""),
            "D": row.get("D", ""),
            "H": row.get("H", ""),
            "Weight": row.get("Weight", ""),
            "Qty": 1,
            "Price": price,
            "Description": row.get("Description", ""),
            "Bullet1": row.get("Bullet1", ""),
            "Bullet2": row.get("Bullet2", ""),
            "Bullet3": row.get("Bullet3", ""),
            "Orderable": "No"
        }
        output_rows.append(base_fields)
            
        chosen_qty, chosen_price = select_qty(row)

        if chosen_price > 10:
            final_price = chosen_price * 2
        elif chosen_price > 5:
            final_price = chosen_price * 2.5
        else:
            final_price = chosen_price * 3

        if chosen_qty and chosen_price:
            case_row = base_fields.copy()
            case_row["SKU"] = f"{sku}-{chosen_qty}"
            case_row["Type"] = "Case"
            case_row["Qty"] = chosen_qty
            case_row["Price"] = f"{final_price:.2f}"
            case_row["Orderable"] = "Yes"
            output_rows.append(case_row)

    out_df = pd.DataFrame(output_rows)
    out_df["UPC"] = out_df["UPC"].astype(str)

    # Write to Excel while preserving as text
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False)
        ws = writer.sheets["Sheet1"]

        # Format the UPC column as text
        from openpyxl.styles import numbers
        if "UPC" in out_df.columns:
            col_idx = list(out_df.columns).index("UPC") + 1
            for col in ws.iter_cols(min_col=col_idx, max_col=col_idx):
                for cell in col:
                    cell.number_format = numbers.FORMAT_TEXT


    print(f"✅ Processed file saved as {OUTPUT_FILE}")

if __name__ == "__main__":
    process_file()
