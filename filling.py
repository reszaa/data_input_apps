import streamlit as st
import pandas as pd
import time
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, coordinate_to_tuple
from babel.dates import format_date

XrTcVvBnMqLkJhG = Path(r"C:\Users\resza\developer_environment\web_app\asset\data_input.xlsx")


def AqWsEdRfTgYhUjK(PlMkoNjiBhuVgyC, YhnUjmIkOlPzXcV="tbl_realisasi_filling"):
    try:
        if not XrTcVvBnMqLkJhG.exists():
            st.error(f"F {XrTcVvBnMqLkJhG}")
            return False

        BnMqWeRtYuIoPas = load_workbook(XrTcVvBnMqLkJhG)
        LzKjHhGfFdDsSaA = None
        TargetTable = None

        for sheet in BnMqWeRtYuIoPas.worksheets:
            if YhnUjmIkOlPzXcV in sheet.tables:
                LzKjHhGfFdDsSaA = sheet
                TargetTable = sheet.tables[YhnUjmIkOlPzXcV]
                break

        if TargetTable is None:
            st.error(f"❌ T '{YhnUjmIkOlPzXcV}'")
            return False

        start_cell, end_cell = TargetTable.ref.split(":")
        start_row, start_col = coordinate_to_tuple(start_cell)
        end_row, end_col = coordinate_to_tuple(end_cell)

        ZxCvBnMqWeR = start_row + 1
        while ZxCvBnMqWeR <= LzKjHhGfFdDsSaA.max_row and LzKjHhGfFdDsSaA.cell(row=ZxCvBnMqWeR, column=start_col).value is not None:
            ZxCvBnMqWeR += 1

        WqEwReTrYtUyIuO = PlMkoNjiBhuVgyC.values.tolist()
        for VbNmZxCvAsDfGhJ in WqEwReTrYtUyIuO:
            for AsDfGhJkLzX, QwErTyUiOpA in enumerate(VbNmZxCvAsDfGhJ):
                LzKjHhGfFdDsSaA.cell(row=ZxCvBnMqWeR, column=start_col + AsDfGhJkLzX, value=QwErTyUiOpA)
            ZxCvBnMqWeR += 1

        NewEndRow = max(end_row, ZxCvBnMqWeR - 1)
        EndColLetter = get_column_letter(start_col + len(PlMkoNjiBhuVgyC.columns) - 1)
        TargetTable.ref = f"{start_cell}:{EndColLetter}{NewEndRow}"

        BnMqWeRtYuIoPas.save(XrTcVvBnMqLkJhG)
        return True
        
    except PermissionError:
        st.error("❌ A.")
        return False
    except Exception as YtReWqAsDfGhJkL:
        st.error(f"G: {YtReWqAsDfGhJkL}")
        return False



@st.fragment
def ZxCdVbBgNhMjKkL():
    st.subheader("📥 INPUT REALISASI FILLING")

    LkjHgfDsaMnbVcx = st.date_input("Tanggal Realisasi", datetime.now(), key="rec_date_fill")
    ZaqWsxEdcRfvTgb = st.number_input("Jumlah Item Produk", 1, 15, 1, key="num_item_fill")
    st.write("---")
    
    YhnUjmIkOlpPlmK = []
    OjnIhbUgvYfcTdx = 0 

    for EszRdxTfcYgvUhb in range(ZaqWsxEdcRfvTgb):
        IjnOkmPlzZaxScd, VfrBgtNhyMjuKio, QazWsxEdcRfvTgb, TfcRdxEszWaqQwe, RtyUioPasDfgHjk = st.columns([3, 1.2, 1.3, 1.5, 2])
        
        with IjnOkmPlzZaxScd:
            LzxCvbNmqWerTyu = st.text_input(f"Nama Produk {EszRdxTfcYgvUhb+1}", key=f"item_txt_fill_{EszRdxTfcYgvUhb}")
        with VfrBgtNhyMjuKio:
            IopAsdFghJklZxc = st.number_input(f"Jumlah (botol) {EszRdxTfcYgvUhb+1}", min_value=0, step=1, key=f"jml_in_fill_{EszRdxTfcYgvUhb}")
        with QazWsxEdcRfvTgb:
            VbnMqwErtYuiOpa = st.text_input(f"No. Batch {EszRdxTfcYgvUhb+1}", key=f"batch_txt_fill_{EszRdxTfcYgvUhb}")
        with TfcRdxEszWaqQwe:
            SdfGhjKlzXcvBnm = st.text_input(f"ED {EszRdxTfcYgvUhb+1}", key=f"ed_in_fill_{EszRdxTfcYgvUhb}")
        with RtyUioPasDfgHjk:
            QweRtyUioPasDfg = st.text_input(f"CATATAN {EszRdxTfcYgvUhb+1}", key=f"ken_txt_fill_{EszRdxTfcYgvUhb}")
        
        OjnIhbUgvYfcTdx += int(IopAsdFghJklZxc) 
        
        YhnUjmIkOlpPlmK.append({
            "Nama Produk": LzxCvbNmqWerTyu,
            "Jumlah": int(IopAsdFghJklZxc), 
            "No. Batch": VbnMqwErtYuiOpa,
            "ED": SdfGhjKlzXcvBnm,
            "CATATAN": QweRtyUioPasDfg 
        })

    st.divider()
    _, HjkLzxCvbNmqWer = st.columns([2, 1])
    
    with HjkLzxCvbNmqWer:
        st.metric("Total Jumlah Kumulatif", f"{OjnIhbUgvYfcTdx:,} botol")
    
    if st.button("💾 Simpan Realisasi Filling", type="primary", use_container_width=True):
        
        try:
            TyuIopAsdFghJkl = format_date(LkjHgfDsaMnbVcx, format='d MMMM yyyy', locale='id_ID')
        except Exception:
            TyuIopAsdFghJkl = LkjHgfDsaMnbVcx.strftime('%d %B %Y') 
            
        ZxcVbnMqwErtYui = []
        for OpaSdfGhjKlzXcv in YhnUjmIkOlpPlmK:
            if OpaSdfGhjKlzXcv["Nama Produk"] and OpaSdfGhjKlzXcv["Jumlah"] > 0:
                BnmQweRtyUioPas = OpaSdfGhjKlzXcv["ED"]

                ZxcVbnMqwErtYui.append({
                    "Tanggal": TyuIopAsdFghJkl,
                    "Nama Produk": OpaSdfGhjKlzXcv["Nama Produk"],
                    "Jumlah": int(OpaSdfGhjKlzXcv["Jumlah"]), 
                    "No. Batch": OpaSdfGhjKlzXcv["No. Batch"],
                    "ED": BnmQweRtyUioPas,
                    "CATATAN": OpaSdfGhjKlzXcv["CATATAN"]
                })

        if not ZxcVbnMqwErtYui:
            st.error("❌ Mohon isi minimal satu item produk dengan jumlah lebih dari 0.")
            return

        with st.spinner("Mengarsipkan data ke file exel..."):
            DfgHjkLzxCvbNmq = AqWsEdRfTgYhUjK(pd.DataFrame(ZxcVbnMqwErtYui), "tbl_realisasi_filling") 
        
        if DfgHjkLzxCvbNmq:
            st.success("✅ Data Realisasi Filling berhasil disimpan.")
            time.sleep(1)
            st.rerun()