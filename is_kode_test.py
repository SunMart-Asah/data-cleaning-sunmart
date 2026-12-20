import pandas as pd
pj = pd.read_csv("clean_v2/penjualan_clean.csv", dtype=str)
t = pj[pj.is_kode_test == "True"]
print(t.groupby("kode_item").size().sort_values(ascending=False).head(30))