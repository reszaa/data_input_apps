import streamlit as st
import pandas as pd
from pathlib import Path
import time
from datetime import datetime 
from babel.dates import format_date, format_datetime


from mixing import PoiUytRewQasDfg, KjHgFdSaQwErTyU
from filling import ZxCdVbBgNhMjKkL, PzXcVbNmMqWeRtY
def show_work_dashboard():
    st.title("🏢 OFFICE PRODUCTION DASHBOARD")
    st.markdown("---")

    tabs = st.tabs([
        "🔄 Realisasi Mixing",
        "Realisasi Filling",
    ])
    
    with tabs[0]:
        PoiUytRewQasDfg() 
        KjHgFdSaQwErTyU() 
    with tabs[1]:
        ZxCdVbBgNhMjKkL() 
        PzXcVbNmMqWeRtY()

if __name__ == "__main__":

    st.set_page_config(
        page_title="Production Dashboard", 
        layout="wide"
    )
    
    show_work_dashboard()