import pandas as pd

df = pd.read_excel("controls.xlsx")

print("🔍 Raw column names:")
for i, col in enumerate(df.columns):
    print(f"{i+1}. {repr(col)}")

print("\n🔍 Sample of PwC column content detection:")
for col in df.columns:
    if "pwc" in col.lower() and "response" in col.lower():
        print(f"\n✅ Found matching column: {repr(col)}\n")
        print(df[col].head(5))  # show first 5 responses

