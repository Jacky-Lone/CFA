# sem_regression.py
# 用途：讀取「花卉公司」xlsx 的「外部因素資料」，執行 2SLS 系統方程回歸，
#      並在活頁簿新增「系統方程回歸分析」工作表後另存新檔。
# 依賴：pandas, numpy, statsmodels, openpyxl, linearmodels
# 安裝：pip install pandas numpy statsmodels openpyxl linearmodels

import pandas as pd
import numpy as np
import statsmodels.api as sm
from linearmodels.iv import IV2SLS
from openpyxl import load_workbook

INPUT_FILE = "花卉公司_部門成本池月別分攤_已更新檔.xlsx"
OUTPUT_FILE = "花卉公司_部門成本池月別分攤_已更新檔_含系統方程回歸.xlsx"
SHEET_EXT = "外部因素資料"
SHEET_OUT = "系統方程回歸分析"

# ---------- 1. 讀取外部因素資料 ----------
# 原檔第 4 列是表頭，第 5–16 列是 12 個月資料
raw = pd.read_excel(INPUT_FILE, sheet_name=SHEET_EXT, header=3)
# 只取前 12 列有效資料
df = raw.iloc[0:12].copy()

# 欄位對照（依你原檔 A–H）
# A=P, B=Prop, C=Fes, D=Wea, E=Sup, F=Qd, G=Qs, H=Y
df = df.rename(columns={
    df.columns[0]: "P",
    df.columns[1]: "Prop",
    df.columns[2]: "Fes",
    df.columns[3]: "Wea",
    df.columns[4]: "Sup",
    df.columns[5]: "Qd",
    df.columns[6]: "Qs",
    df.columns[7]: "Y",
})

# 轉數值、丟缺值
for c in ["P", "Prop", "Fes", "Wea", "Sup", "Qd", "Qs"]:
    df[c] = pd.to_numeric(df[c], errors="coerce")
df = df.dropna(subset=["P", "Prop", "Fes", "Wea", "Sup", "Qd", "Qs"]).reset_index(drop=True)

print("資料筆數：", len(df))
print(df[["P", "Prop", "Fes", "Wea", "Sup", "Qd", "Qs"]].head())

# ---------- 2. 第一階段：P 對所有外生變數回歸，得 P_hat ----------
X1 = sm.add_constant(df[["Prop", "Fes", "Wea", "Sup"]])
first_stage = sm.OLS(df["P"], X1).fit()
df["P_hat"] = first_stage.fittedvalues

print("\n第一階段 R² =", round(first_stage.rsquared, 4))
print(first_stage.summary())

# ---------- 3. 第二階段：需求 Qd = a - bP + cProp + dFes ----------
# 用 P_hat 代替 P（2SLS）
X_demand = sm.add_constant(df[["P_hat", "Prop", "Fes"]])
demand = sm.OLS(df["Qd"], X_demand).fit()

# ---------- 4. 第二階段：供給 Qs = e + fP - gWea - hSup ----------
X_supply = sm.add_constant(df[["P_hat", "Wea", "Sup"]])
supply = sm.OLS(df["Qs"], X_supply).fit()

print("\n需求方程式（2SLS）：")
print(demand.summary())
print("\n供給方程式（2SLS）：")
print(supply.summary())

# 係數取出（注意 statsmodels 的 const 在 index 0）
a = demand.params["const"]
b = -demand.params["P_hat"]      # 原式為 -bP，故 b = -係數
c = demand.params["Prop"]
d = demand.params["Fes"]

e = supply.params["const"]
f = supply.params["P_hat"]       # 原式為 +fP
g = -supply.params["Wea"]        # 原式為 -gWea
h = -supply.params["Sup"]        # 原式為 -hSup

print("\n結構係數估計：")
print(f"a={a:.6f}, b={b:.6f}, c={c:.6f}, d={d:.6f}")
print(f"e={e:.6f}, f={f:.6f}, g={g:.6f}, h={h:.6f}")

# ---------- 5. 均衡求解（用預估 Prop/Fes/Wea/Sup；此處用樣本平均為示例） ----------
Prop0 = df["Prop"].mean()
Fes0 = df["Fes"].mean()
Wea0 = df["Wea"].mean()
Sup0 = df["Sup"].mean()

P_star = (a - e + c * Prop0 + d * Fes0 + g * Wea0 + h * Sup0) / (b + f)
Q_star = a - b * P_star + c * Prop0 + d * Fes0
Q_check = e + f * P_star - g * Wea0 - h * Sup0

print("\n均衡解（以樣本平均外部因素代入）：")
print(f"P* = {P_star:.4f}, Q* = {Q_star:.4f}, Qd-Qs 檢核 = {Q_star - Q_check:.6f}")

# ---------- 6. 輸出到 Excel 新工作表 ----------
# 用 openpyxl 附加，避免覆蓋原格式
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

# 先把結果整理成 DataFrame
coef_rows = [
    ["需求", "a（截距）", a, demand.bse["const"], demand.tvalues["const"], demand.rsquared],
    ["需求", "b（P 係數，取正）", b, demand.bse["P_hat"], demand.tvalues["P_hat"], None],
    ["需求", "c（Prop）", c, demand.bse["Prop"], demand.tvalues["Prop"], None],
    ["需求", "d（Fes）", d, demand.bse["Fes"], demand.tvalues["Fes"], None],
    ["供給", "e（截距）", e, supply.bse["const"], supply.tvalues["const"], supply.rsquared],
    ["供給", "f（P 係數）", f, supply.bse["P_hat"], supply.tvalues["P_hat"], None],
    ["供給", "g（Wea，取正）", g, supply.bse["Wea"], supply.tvalues["Wea"], None],
    ["供給", "h（Sup，取正）", h, supply.bse["Sup"], supply.tvalues["Sup"], None],
]
coef_df = pd.DataFrame(coef_rows, columns=["方程式", "參數", "估計值", "標準誤", "t 值", "R²"])

eq_df = pd.DataFrame([
    ["均衡價格 P*", P_star],
    ["均衡數量 Q*", Q_star],
    ["Qd 檢核", Q_star],
    ["Qs 檢核", Q_check],
    ["Qd-Qs 差異", Q_star - Q_check],
], columns=["項目", "數值"])

# 載入原活頁簿
book = load_workbook(INPUT_FILE)

# 若已存在則移除
if SHEET_OUT in book.sheetnames:
    del book[SHEET_OUT]
ws = book.create_sheet(SHEET_OUT)

# 寫標題
ws["A1"] = "系統方程回歸分析｜2SLS（Qd=a−bP+cProp+dFes；Qs=e+fP−gWea−hSup；Qd=Qs）"
ws["A2"] = "注意：12 筆樣本僅供教學對照；結構係數最終以「價格均衡分析」校準值為準。"

# 寫係數表
start_row = 4
for j, col in enumerate(coef_df.columns, start=1):
    ws.cell(row=start_row, column=j, value=col)
for i, row in coef_df.iterrows():
    for j, val in enumerate(row, start=1):
        ws.cell(row=start_row + 1 + i, column=j, value=val)

# 寫均衡表
eq_start = start_row + len(coef_df) + 3
for j, col in enumerate(eq_df.columns, start=1):
    ws.cell(row=eq_start, column=j, value=col)
for i, row in eq_df.iterrows():
    for j, val in enumerate(row, start=1):
        ws.cell(row=eq_start + 1 + i, column=j, value=val)

# 寫第一階段摘要
fs_start = eq_start + len(eq_df) + 3
ws.cell(row=fs_start, column=1, value="第一階段（P 對 Prop、Fes、Wea、Sup）")
ws.cell(row=fs_start + 1, column=1, value="R²")
ws.cell(row=fs_start + 1, column=2, value=first_stage.rsquared)
ws.cell(row=fs_start + 2, column=1, value="F 值")
ws.cell(row=fs_start + 2, column=2, value=first_stage.fvalue)

book.save(OUTPUT_FILE)
print(f"\n已輸出：{OUTPUT_FILE}")