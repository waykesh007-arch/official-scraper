import time
import pandas as pd
from collections import Counter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---- Categorization Rules ----
def categorize(views):
    if len(views) < 7:
        return "NotEnoughReels"
    
    counts = {
        "C1L1": sum(v >= 1_000_000 for v in views),
        "C1L2": sum(v >= 500_000 for v in views),
        "C2L1": sum(v >= 300_000 for v in views),
        "C2L2": sum(v >= 200_000 for v in views),
        "C3L1": sum(v >= 100_000 for v in views),
        "C3L2": sum(v >= 50_000 for v in views),
        "C4L1": sum(v >= 20_000 for v in views),
        "C4L2": sum(v >= 10_000 for v in views),
    }

    if counts["C1L1"] >= 7:
        return "C1L1"
    elif counts["C1L2"] >= 7:
        return "C1L2"
    elif counts["C2L1"] >= 7:
        return "C2L1"
    elif counts["C2L2"] >= 7:
        return "C2L2"
    elif counts["C3L1"] >= 7:
        return "C3L1"
    elif counts["C3L2"] >= 7:
        return "C3L2"
    elif counts["C4L1"] >= 7:
        return "C4L1"
    elif counts["C4L2"] >= 7:
        return "C4L2"
    else:
        return "Uncategorized"

# ---- Parse view count text ----
def parse_views(text):
    text = text.lower().replace(',', '').strip()
    if 'm' in text:
        return int(float(text.replace('m', '')) * 1_000_000)
    elif 'k' in text:
        return int(float(text.replace('k', '')) * 1_000)
    else:
        try:
            return int(text)
        except:
            return 0

# ---- Chrome Setup ----
options = Options()
options.add_experimental_option("detach", True)
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

# ---- Login ----
driver.get("https://www.instagram.com/accounts/login/")
print("🟡 Log into your Instagram account in the browser window.")
input("🔐 Press Enter after you're logged in...")

# ---- Read Excel ----
df = pd.read_excel("input.xlsx")
if 'Username' not in df.columns:
    raise ValueError("Excel file must contain a 'Username' column.")

results = []

# ---- Main Loop ----
for i, row in df.iterrows():
    username = row['Username']
    print(f"\n🔍 Scraping: {username}")
    driver.get(f"https://www.instagram.com/{username}/reels/")
    time.sleep(5)

    for _ in range(3):
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)

    reels = driver.find_elements(By.CSS_SELECTOR, 'a[href*="/reel/"]')

    views = []
    counted = 0

    for reel in reels:
        if counted >= 15:
            break
        try:
            pinned_badge = reel.find_elements(By.CSS_SELECTOR, 'div.reel-header span')
            if pinned_badge:
                continue

            view_span = reel.find_element(By.CSS_SELECTOR, 'div > div > span')
            view_text = view_span.text.strip()
            view_count = parse_views(view_text)

            views.append(view_count)
            counted += 1
        except:
            continue

    avg_views = int(sum(views) / len(views)) if views else 0
    category = categorize(views)

    results.append({
        'Username': username,
        'View Count List': views,
        'Average Views': avg_views,
        'Category': category
    })

# ---- Count Categories ----
category_counts = Counter(r['Category'] for r in results)

# ---- Prepare Final Output ----
output_df = pd.DataFrame(results)
output_df = output_df.sort_values(by="Category")

# Add summary at bottom
summary_rows = [{'Username': '', 'View Count List': '', 'Average Views': '', 'Category': ''}]
summary_rows += [{'Username': '', 'View Count List': '', 'Average Views': '', 'Category': f'{cat} = {count}'} for cat, count in category_counts.items()]
summary_df = pd.DataFrame(summary_rows)

final_df = pd.concat([output_df, summary_df], ignore_index=True)
excel_file = "output_influencers.xlsx"
final_df.to_excel(excel_file, index=False)

# ---- Apply Color to Category Column ----
wb = load_workbook(excel_file)
ws = wb.active

# Color map
color_map = {
    "C1L1": "90EE90",   # light green
    "C1L2": "FFD580",   # light orange
    "C2L1": "ADD8E6",   # light blue
    "C2L2": "D8BFD8",   # light purple
    "C3L1": "FF9999",   # light red
    "C3L2": "D3D3D3",   # light gray
    "C4L1": "FFFF99",   # light yellow
    "C4L2": "FFCC99",   # peach
}

for row in ws.iter_rows(min_row=2, max_col=4):
    cat_cell = row[3]  # Category column
    cat_value = cat_cell.value
    if cat_value in color_map:
        fill = PatternFill(start_color=color_map[cat_value], end_color=color_map[cat_value], fill_type="solid")
        cat_cell.fill = fill

wb.save(excel_file)

print("\n✅ Done! Sorted, colored, and saved ➝ output_influencers.xlsx")