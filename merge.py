import os
import re
import subprocess
import sys
import pandas as pd
from tkinter import Tk, filedialog

DATE_RE = re.compile(r"(20\d{6})")

def detect_format(file_path):
    """在前20行里找到真实表头行，判断华泰(ht)/同花顺(ths)"""
    for encoding in ("GB18030", "GBK"):
        for separator in ("\t", ","):
            try:
                prev = pd.read_csv(file_path, sep=separator, encoding=encoding, header=None,
                                   nrows=20, dtype=str)
            except (UnicodeDecodeError, pd.errors.EmptyDataError, FileNotFoundError):
                continue
            for i in range(len(prev)):
                text = " ".join(str(x) for x in prev.iloc[i].tolist())
                if "成交日期" in text or "成交编号" in text:
                    return "ht", i, encoding, separator
                if "成交时间" in text or "成交序号" in text:
                    return "ths", i, encoding, separator
    return None, None, None, None

def clean_columns(data_frame):
    """去掉 pandas 自动生成的空列，列名去空格，绝不新增列"""
    data_frame.columns = [str(c).strip() for c in data_frame.columns]
    keep = [c for c in data_frame.columns if c and not c.lower().startswith("unnamed")]
    return data_frame[keep]

root = Tk()
root.withdraw()
folder_path = filedialog.askdirectory(title="请选择存放交割单的文件夹")
if not folder_path:
    print("❌ 未选择文件夹，退出")
    raise SystemExit

all_data = []
kinds = set()
file_dates = []
base_cols = None

for fname in os.listdir(folder_path):
    if not fname.lower().endswith((".xls", ".xlsx")):
        continue
    fpath = os.path.join(folder_path, fname)
    print(f"读取：{fname}")

    dlist = DATE_RE.findall(fname)
    if dlist:
        file_dates.extend(dlist)

    kind, header_row, encoding, separator = None, None, None, None
    if fname.lower().endswith(".xls"):
        kind, header_row, encoding, separator = detect_format(fpath)

    if fname.lower().endswith(".xlsx"):
        df = pd.read_excel(fpath, header=0, dtype=str)
        kind = "ht" if any("成交日期" in c or "成交编号" in c for c in df.columns) else "ths"
    elif kind is not None:
        df = pd.read_csv(fpath, sep=separator, header=header_row, encoding=encoding, dtype=str)
    else:
        print(f"  ⚠️ 无法识别格式，跳过：{fname}")
        continue

    df = clean_columns(df).dropna(how="all")

    if base_cols is None:
        base_cols = list(df.columns)
        print(f"  标准表头（来自第一张分表）：{base_cols}")
    elif list(df.columns) != base_cols:
        print(f"  ⚠️ 列头与标准不一致，按标准列对齐（不新增列）")
        df = df.reindex(columns=base_cols)

    all_data.append(df)
    kinds.add(kind)
    print(f"  识别为：{'华泰' if kind == 'ht' else '同花顺'}")

if not all_data:
    print("\n⚠️ 没有读到任何交割单")
    raise SystemExit

if len(kinds) > 1:
    print("\n⚠️ 文件夹里混了华泰和同花顺，列头已按第一张表强制对齐，建议分开跑")

df_all = pd.concat(all_data, ignore_index=True)

# 去重
for col in ("成交编号", "成交序号"):
    if col in df_all.columns:
        df_all = df_all.drop_duplicates(subset=[col], keep="first")
        break

# 排序
time_col = None
for col in ("成交日期", "成交时间"):
    if col in df_all.columns:
        time_col = col
        break
if time_col:
    sort_series = pd.to_datetime(df_all[time_col], errors="coerce")
    df_all = df_all.loc[sort_series.sort_values().index]

df_all = df_all.reset_index(drop=True)

# 前缀
kind_main = "ht" if "ht" in kinds else "ths"

# 日期
start_date = end_date = None
if file_dates:
    dts = [pd.to_datetime(d, format="%Y%m%d") for d in file_dates]
    start_date = min(dts).strftime("%Y%m%d")
    end_date = max(dts).strftime("%Y%m%d")
elif time_col:
    valid = pd.to_datetime(df_all[time_col], errors="coerce").dropna()
    if len(valid):
        start_date = valid.min().strftime("%Y%m%d")
        end_date = valid.max().strftime("%Y%m%d")
if not start_date:
    start_date = end_date = "unknown"

filename = f"{kind_main}_{start_date}_{end_date}_交割单.xlsx"
output_file = os.path.join(folder_path, filename)

assert list(df_all.columns) == base_cols, f"列头被改动：{list(df_all.columns)} != {base_cols}"

df_all.to_excel(output_file, index=False, engine="openpyxl")

print(f"\n✅ 合并完成，共 {len(df_all)} 条记录")
print(f"📋 输出列头：{list(df_all.columns)}")
print(f"📁 输出：{filename}")

try:
    if sys.platform == "win32":
        os.startfile(output_file)
    elif sys.platform == "darwin":
        subprocess.run(["open", output_file])
    else:
        subprocess.run(["xdg-open", output_file])
except Exception as e:
    print(f"⚠️ 自动打开失败，手动打开：{output_file}（{e}）")
