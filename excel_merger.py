import pandas as pd

# Load Excel files
file_ritm = "product_image.xlsx"
file_category_pos = "product_id.xlsx"

# Read the Excel files
df_ritm = pd.read_excel(file_ritm, header=None)  # No headers in your sample
df_category_pos = pd.read_excel(file_category_pos, header=None)

# Assign meaningful column names
df_ritm = df_ritm[[0, 1]]
df_ritm.columns = ['Product Name', 'Image Link']

df_category_pos = df_category_pos[[0, 2]]
df_category_pos.columns = ['Product Name', 'External ID']

# Clean whitespace in product names
df_ritm['Product Name'] = df_ritm['Product Name'].str.strip()
df_category_pos['Product Name'] = df_category_pos['Product Name'].str.strip()

# Merge by Product Name
merged_df = pd.merge(df_category_pos, df_ritm, on='Product Name', how='inner')

# Output only External ID and Image Link
result = merged_df[['External ID', 'Image Link']]
result.to_excel("matched_products.xlsx", index=False)

print("✅ Excel file created: matched_products.xlsx")
