import streamlit as st
import pandas as pd
import time
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, coordinate_to_tuple
from babel.dates import format_date

XrTcVvBnMqLkJhG = Path(r"C:\Users\resza\developer_environment\web_app\asset\data_input.xlsx")

def ZaQwSxCdErFvBgT(PlMkoNjiBhuVgyC, YhnUjmIkOlPzXcV="tbl_realisasi_mixing"):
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
def PoiUytRewQasDfg():
    st.subheader("📥 INPUT REALISASI MIXING")

    LkjHgfDsaMnbVcx = st.date_input("Tanggal Realisasi", datetime.now(), key="rec_date")
    ZaqWsxEdcRfvTgb = st.number_input("Jumlah Item Produk", 1, 15, 1)
    st.write("---")
    
    YhnUjmIkOlpPlmK = []
    OjnIhbUgvYfcTdx = 0.0 

    for EszRdxTfcYgvUhb in range(ZaqWsxEdcRfvTgb):
        IjnOkmPlzZaxScd, VfrBgtNhyMjuKio, QazWsxEdcRfvTgb, TfcRdxEszWaqQwe, RtyUioPasDfgHjk = st.columns([3, 1.2, 1.3, 1.5, 2])
        
        with IjnOkmPlzZaxScd:
            LzxCvbNmqWerTyu = st.text_input(f"Nama Produk {EszRdxTfcYgvUhb+1}", key=f"item_txt_{EszRdxTfcYgvUhb}")
        with VfrBgtNhyMjuKio:
            IopAsdFghJklZxc = st.number_input(f"Jumlah (kg) {EszRdxTfcYgvUhb+1}", min_value=0.0, step=1.0, key=f"jml_in_{EszRdxTfcYgvUhb}")
        with QazWsxEdcRfvTgb:
            VbnMqwErtYuiOpa = st.text_input(f"No. Batch {EszRdxTfcYgvUhb+1}", key=f"batch_txt_{EszRdxTfcYgvUhb}")
        with TfcRdxEszWaqQwe:
            SdfGhjKlzXcvBnm = st.date_input(f"ED {EszRdxTfcYgvUhb+1}", key=f"ed_in_{EszRdxTfcYgvUhb}")
        with RtyUioPasDfgHjk:
            QweRtyUioPasDfg = st.text_input(f"Kendala {EszRdxTfcYgvUhb+1}", key=f"ken_txt_{EszRdxTfcYgvUhb}")
        
        OjnIhbUgvYfcTdx += float(IopAsdFghJklZxc)
        
        YhnUjmIkOlpPlmK.append({
            "Nama Produk": LzxCvbNmqWerTyu,
            "Jumlah": float(IopAsdFghJklZxc),
            "No. Batch": VbnMqwErtYuiOpa,
            "ED": SdfGhjKlzXcvBnm,
            "Kendala": QweRtyUioPasDfg
        })

    st.divider()
    _, HjkLzxCvbNmqWer = st.columns([2, 1])
    
    if st.button("💾 Simpan Realisasi Mixing", type="primary", use_container_width=True):
        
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
                    "Jumlah": float(OpaSdfGhjKlzXcv["Jumlah"]),
                    "No. Batch": OpaSdfGhjKlzXcv["No. Batch"],
                    "ED": BnmQweRtyUioPas,
                    "Kendala": OpaSdfGhjKlzXcv["Kendala"]
                })

        if not ZxcVbnMqwErtYui:
            st.error("❌ M")
            return

        with st.spinner("Mengarsipkan data ke file exel..."):
            DfgHjkLzxCvbNmq = ZaQwSxCdErFvBgT(pd.DataFrame(ZxcVbnMqwErtYui), "tbl_realisasi_mixing")
        
        if DfgHjkLzxCvbNmq:
            st.success("✅ Data Realisasi Mixing berhasil disimpan.")
            time.sleep(1)
            st.rerun()

def KjHgFdSaQwErTyU():
    st.write("---")
    st.subheader("📋 15 Data Inputan Terakhir")
    
    if XrTcVvBnMqLkJhG.exists():
        try:
            VbNmZxXcVbNmQwE = pd.read_excel(XrTcVvBnMqLkJhG, sheet_name="REALISASI MIXING", skiprows=1, usecols="C:H")
            VbNmZxXcVbNmQwE = VbNmZxXcVbNmQwE.dropna(how="all")
            
            if not VbNmZxXcVbNmQwE.empty:
                GfDsAaQwErTyUuI = VbNmZxXcVbNmQwE.tail(15)
                st.dataframe(GfDsAaQwErTyUuI, use_container_width=True, hide_index=True)
            else:
                st.info("Belum ada baris data yang terisi di dalam file Excel.")
        except Exception as PlMkIjNnHbYgVcF:
            st.warning(f"Gagal membaca tabel preview: {PlMkIjNnHbYgVcF}")
    else:
        st.info("F.")

if __name__ == "__main__":
    st.set_page_config(layout="wide")
    PoiUytRewQasDfg()
    KjHgFdSaQwErTyU()