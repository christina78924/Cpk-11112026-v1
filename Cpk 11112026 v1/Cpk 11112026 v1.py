{\rtf1\ansi\ansicpg1252\cocoartf2867
\cocoatextscaling0\cocoaplatform0{\fonttbl\f0\fswiss\fcharset0 Helvetica;}
{\colortbl;\red255\green255\blue255;}
{\*\expandedcolortbl;;}
\paperw11900\paperh16840\margl1440\margr1440\vieww11520\viewh8400\viewkind0
\pard\tx720\tx1440\tx2160\tx2880\tx3600\tx4320\tx5040\tx5760\tx6480\tx7200\tx7920\tx8640\pardirnatural\partightenfactor0

\f0\fs24 \cf0 import streamlit as st\
import pandas as pd\
import numpy as np\
import re\
import io\
import os\
\
# --- \uc0\u35373 \u23450 \u32178 \u38913 \u27161 \u38988  ---\
st.set_page_config(page_title="IPQC CPK & Yield \uc0\u33258 \u21205 \u29983 \u25104 \u22120 ", layout="wide")\
st.title("\uc0\u55357 \u56522  IPQC CPK & Yield \u22577 \u34920 \u29983 \u25104 \u22120 ")\
st.markdown("\uc0\u33258 \u21205 \u25475 \u25551  Excel\u65292 \u20006 \u20381 \u29031 \u25351 \u23450 \u38918 \u24207 \u36664 \u20986  19 \u20491 \u31449 \u40670 \u30340 \u33391 \u29575 \u33287  CPK \u22577 \u34920 \u12290 ")\
\
# --- 1. \uc0\u23450 \u32681  19 \u20491 \u31449 \u40670 \u30340 \u27161 \u28310 \u38918 \u24207  ---\
TARGET_ORDER = [\
    "MLA assy installation",\
    "Mirror attachment",\
    "Barrel attachment",\
    "Condenser lens attach",\
    "LED Module  attachment",\
    "ILLU Module cover attachment",\
    "Relay lens attachment",\
    "LED FLEX GRAPHITE-1",\
    "reflector attach",\
    "singlet attach",\
    "HWP Mylar attach",\
    "PBS attachment",\
    "Doublet attachment",\
    "Top cover installation",\
    "PANEL PRECISION AA\uc0\u65288 LAA\u65289 ",\
    "POST DAA INSPECTION",\
    "PANEL FLEX ASSY",\
    "LCOS GRAPHITE ATTACH",\
    "DE OQC"\
]\
\
# --- 2. \uc0\u36628 \u21161 \u20989 \u24335 \u65306 \u21517 \u31281 \u27491 \u35215 \u21270  ---\
def normalize_name(name):\
    """\uc0\u31227 \u38500 \u31354 \u26684 \u12289 \u25324 \u34399 \u12289 \u29305 \u27530 \u31526 \u34399 \u20006 \u36681 \u23567 \u23531 \u65292 \u29992 \u26044 \u27169 \u31946 \u27604 \u23565 """\
    return name.lower().replace(" ", "").replace("\uc0\u12288 ", "").replace("(", "").replace(")", "").replace("\u65288 ", "").replace("\u65289 ", "").replace("-", "").replace("_", "")\
\
# \uc0\u24314 \u31435 \u23565 \u29031 \u34920  (Normalized Name -> Display Name)\
# \uc0\u36889 \u27171 \u23601 \u31639  Excel sheet \u21483 \u20570  "mirrorattachment" \u20063 \u33021 \u23565 \u25033 \u21040  "Mirror attachment"\
TARGET_MAP = \{\}\
for name in TARGET_ORDER:\
    key = normalize_name(name)\
    TARGET_MAP[key] = name\
\
# --- 3. \uc0\u26680 \u24515 \u35336 \u31639 \u20989 \u24335  (CPK) ---\
def calculate_cpk_value(data, usl, lsl):\
    try:\
        clean_data = pd.to_numeric(data, errors='coerce').dropna()\
        if len(clean_data) < 2: return np.nan\
        \
        mean = np.mean(clean_data)\
        std = np.std(clean_data, ddof=1)\
        if std == 0: return np.nan\
        \
        cpu = np.nan\
        cpl = np.nan\
        has_usl = False\
        has_lsl = False\
        \
        if not pd.isna(usl):\
            cpu = (usl - mean) / (3 * std)\
            has_usl = True\
        if not pd.isna(lsl):\
            cpl = (mean - lsl) / (3 * std)\
            has_lsl = True\
            \
        if has_usl and has_lsl: return min(cpu, cpl)\
        elif has_usl: return cpu\
        elif has_lsl: return cpl\
        else: return np.nan\
    except:\
        return np.nan\
\
# --- 4. \uc0\u23563 \u25214  Header \u21015 \u32034 \u24341  ---\
def find_header_row(df, keywords):\
    # \uc0\u25628 \u23563 \u21069  60 \u21015 \
    for i in range(min(60, len(df))):\
        row_str = " ".join(df.iloc[i].astype(str).fillna("").str.lower())\
        for kw in keywords:\
            if kw in row_str:\
                return i\
    return -1\
\
# --- 5. \uc0\u34389 \u29702 \u21934 \u19968  Sheet (Yield) ---\
def process_yield(station_display_name, df):\
    best_col = -1\
    max_count = 0\
    \
    # \uc0\u25475 \u25551 \u21069  30 \u27396 \u23563 \u25214  OK/NG\
    cols_to_scan = min(df.shape[1], 30)\
    \
    for c in range(cols_to_scan):\
        col_data = df.iloc[:, c].astype(str).str.upper()\
        ok_count = (col_data == "OK").sum()\
        ng_count = (col_data == "NG").sum()\
        total = ok_count + ng_count\
        \
        if total > max_count:\
            max_count = total\
            best_col = c\
            \
    if best_col != -1 and max_count > 0:\
        col_data = df.iloc[:, best_col].astype(str).str.upper()\
        ok_qty = (col_data == "OK").sum()\
        ng_qty = (col_data == "NG").sum()\
        total_qty = ok_qty + ng_qty\
        yield_rate = ok_qty / total_qty if total_qty > 0 else 0\
        \
        return \{\
            "Station": station_display_name,\
            "Total Qty": total_qty,\
            "OK Qty": ok_qty,\
            "NG Qty": ng_qty,\
            "Yield": yield_rate # \uc0\u20445 \u25345 \u25976 \u20540 \u65292 \u26368 \u24460 \u20877 \u26684 \u24335 \u21270 \
        \}\
    return None\
\
# --- 6. \uc0\u34389 \u29702 \u21934 \u19968  Sheet (CPK) ---\
def process_cpk(station_display_name, df):\
    # 1. \uc0\u23450 \u20301 \u27161 \u38988 \
    dim_row_idx = find_header_row(df, ["dim. no", "dim no", "dim.no"])\
    usl_row_idx = find_header_row(df, ["usl"])\
    lsl_row_idx = find_header_row(df, ["lsl"])\
    \
    if dim_row_idx == -1: return []\
\
    # 2. \uc0\u35299 \u26512 \u27396 \u20301 \
    headers = df.iloc[dim_row_idx].astype(str).fillna("").tolist()\
    dim_cols = \{\}\
    ignore_list = ["date", "time", "no.", "remark", "judge", "note", "supplier", "station", "model", "lot", "cavity", "nan", ""]\
    \
    for idx, name in enumerate(headers):\
        clean_name = name.strip()\
        if len(clean_name) > 1 and clean_name.lower() not in ignore_list:\
            dim_cols[idx] = clean_name\
\
    # 3. \uc0\u21462 \u24471 \u35215 \u26684 \u38480 \
    usls = \{\}\
    lsls = \{\}\
    \
    if usl_row_idx != -1:\
        row_vals = df.iloc[usl_row_idx].tolist()\
        for idx, val in enumerate(row_vals):\
            try: usls[idx] = float(val)\
            except: pass\
            \
    if lsl_row_idx != -1:\
        row_vals = df.iloc[lsl_row_idx].tolist()\
        for idx, val in enumerate(row_vals):\
            try: lsls[idx] = float(val)\
            except: pass\
\
    # 4. \uc0\u25552 \u21462 \u25976 \u25818 \u20006 \u35336 \u31639 \
    results = []\
    start_row = max(dim_row_idx, usl_row_idx, lsl_row_idx) + 1\
    \
    # \uc0\u25552 \u21462 \u38656 \u35201 \u30340 \u36039 \u26009 \u21312 \u22602 \
    data_block = df.iloc[start_row:].copy()\
    \
    # \uc0\u23563 \u25214 \u26085 \u26399 \u27396 \u20301  (\u20551 \u35373 \u22312 \u21069  15 \u27396 \u20839 )\
    date_col_idx = -1\
    for c in range(min(15, data_block.shape[1])):\
        sample = data_block.iloc[:, c].astype(str)\
        # \uc0\u27298 \u26597 \u26159 \u21542 \u26377  YYYY-MM-DD \u26684 \u24335 \
        if sample.str.contains(r'202\\d-\\d\{2\}-\\d\{2\}', regex=True).any():\
            date_col_idx = c\
            break\
            \
    if date_col_idx != -1:\
        # \uc0\u32113 \u19968 \u26085 \u26399 \u26684 \u24335  (\u21482 \u21462  YYYY-MM-DD)\
        data_block['Date_Clean'] = data_block.iloc[:, date_col_idx].astype(str).str.extract(r'(202\\d-\\d\{2\}-\\d\{2\})')[0]\
        data_block = data_block.dropna(subset=['Date_Clean'])\
        \
        grouped = data_block.groupby('Date_Clean')\
        \
        for date, group in grouped:\
            for col_idx, dim_name in dim_cols.items():\
                # \uc0\u21462 \u24471 \u35442 \u27396 \u20301 \u25976 \u25818 \
                vals = group.iloc[:, col_idx]\
                \
                u = usls.get(col_idx, np.nan)\
                l = lsls.get(col_idx, np.nan)\
                \
                cpk = calculate_cpk_value(vals, u, l)\
                \
                clean_vals = pd.to_numeric(vals, errors='coerce').dropna()\
                sample_size = len(clean_vals)\
                \
                if sample_size > 0:\
                    results.append(\{\
                        "Station": station_display_name,\
                        "Dim No": dim_name,\
                        "Date": date,\
                        "Sample Size": sample_size,\
                        "USL": u if not pd.isna(u) else "",\
                        "LSL": l if not pd.isna(l) else "",\
                        "CPK": round(cpk, 3) if not pd.isna(cpk) else ""\
                    \})\
                    \
    return results\
\
# --- \uc0\u20027 \u31243 \u24335 \u20171 \u38754  ---\
\
uploaded_file = st.file_uploader("\uc0\u55357 \u56514  \u35531 \u19978 \u20659  Excel \u27284 \u26696  (.xlsx)", type=["xlsx"])\
\
if uploaded_file is not None:\
    st.info("\uc0\u27491 \u22312 \u35712 \u21462 \u20006 \u20998 \u26512 \u25152 \u26377 \u20998 \u38913 \u65292 \u35531 \u31245 \u20505 ...")\
    \
    try:\
        xls = pd.ExcelFile(uploaded_file)\
        all_sheet_names = xls.sheet_names\
        \
        yield_list = []\
        cpk_list = []\
        \
        # \uc0\u24314 \u31435 \u36914 \u24230 \u26781 \
        progress_bar = st.progress(0)\
        \
        for i, sheet_name in enumerate(all_sheet_names):\
            # 1. \uc0\u27298 \u26597 \u26159 \u21542 \u28858 \u30446 \u27161 \u31449 \u40670 \
            norm_sheet = normalize_name(sheet_name)\
            \
            # \uc0\u27169 \u31946 \u27604 \u23565 \u25214 \u20986 \u27161 \u28310 \u21517 \u31281 \
            display_name = None\
            for key, val in TARGET_MAP.items():\
                if key in norm_sheet or norm_sheet in key:\
                    display_name = val\
                    break\
            \
            # \uc0\u29305 \u27530 \u20462 \u27491 \
            if "postdaa" in norm_sheet: display_name = "POST DAA INSPECTION"\
            if "ledmoduleattachment" in norm_sheet: display_name = "LED Module  attachment"\
            \
            # \uc0\u22914 \u26524 \u19981 \u26159 \u30446 \u27161 \u31449 \u40670 \u65292 \u25110 \u32773 \u26159  summary/slice \u31561 \u28961 \u38364 \u27284 \u26696 \u65292 \u21063 \u36339 \u36942 \
            if not display_name or any(x in norm_sheet for x in ["summary", "slice", "template", "inline", "history"]):\
                continue\
\
            # 2. \uc0\u35712 \u21462 \u35442  Sheet\
            df = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None)\
            \
            # 3. \uc0\u35336 \u31639 \
            y_res = process_yield(display_name, df)\
            if y_res: yield_list.append(y_res)\
            \
            c_res = process_cpk(display_name, df)\
            if c_res: cpk_list.extend(c_res)\
            \
            progress_bar.progress((i + 1) / len(all_sheet_names))\
\
        # --- \uc0\u25972 \u29702 \u33287 \u25490 \u24207  (Yield) ---\
        df_yield = pd.DataFrame(yield_list)\
        if not df_yield.empty:\
            # \uc0\u35373 \u23450 \u25490 \u24207 \
            df_yield['Station'] = pd.Categorical(df_yield['Station'], categories=TARGET_ORDER, ordered=True)\
            df_yield = df_yield.sort_values('Station')\
            # \uc0\u26684 \u24335 \u21270 \u30334 \u20998 \u27604 \
            df_yield["Yield"] = df_yield["Yield"].apply(lambda x: f"\{x*100:.2f\}%")\
\
        # --- \uc0\u25972 \u29702 \u33287 \u25490 \u24207  (CPK) ---\
        df_cpk = pd.DataFrame(cpk_list)\
        if not df_cpk.empty:\
            # \uc0\u35373 \u23450 \u25490 \u24207 \
            df_cpk['Station'] = pd.Categorical(df_cpk['Station'], categories=TARGET_ORDER, ordered=True)\
            # \uc0\u27396 \u20301 \u38918 \u24207 \
            cols = ["Station", "Dim No", "Date", "Sample Size", "USL", "LSL", "CPK"]\
            df_cpk = df_cpk[cols]\
            # \uc0\u22519 \u34892 \u25490 \u24207 \
            df_cpk = df_cpk.sort_values(by=['Station', 'Dim No', 'Date'])\
\
        st.success("\uc0\u9989  \u35336 \u31639 \u23436 \u25104 \u65281 ")\
        \
        # --- \uc0\u39023 \u31034 \u32080 \u26524  ---\
        tab1, tab2 = st.tabs(["\uc0\u33391 \u29575 \u32317 \u34920  (Yield)", "CPK \u35443 \u32048 \u22577 \u34920 "])\
        \
        with tab1:\
            st.dataframe(df_yield, use_container_width=True)\
            \
        with tab2:\
            st.dataframe(df_cpk, use_container_width=True)\
\
        # --- \uc0\u19979 \u36617 \u25353 \u37397  ---\
        output = io.BytesIO()\
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:\
            if not df_yield.empty:\
                df_yield.to_excel(writer, sheet_name='Yield Summary', index=False)\
            if not df_cpk.empty:\
                df_cpk.to_excel(writer, sheet_name='CPK Detail', index=False)\
                \
        output.seek(0)\
        \
        st.download_button(\
            label="\uc0\u55357 \u56549  \u19979 \u36617 \u23436 \u25972  Excel \u22577 \u34920 ",\
            data=output,\
            file_name="IPQC_Report.xlsx",\
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"\
        )\
        \
    except Exception as e:\
        st.error(f"\uc0\u30332 \u29983 \u37679 \u35492 \u65306 \{e\}")}