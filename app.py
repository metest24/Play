import streamlit as st
import pandas as pd
import io
import os
import signal
from datetime import datetime
import matplotlib.pyplot as plt
import numpy as np

st.set_page_config(page_title="Passing Zone Tool", layout="wide")

# -----------------------
# Config & Initialization
# -----------------------
DEFAULT_EXTRA = ["No Hudl", "Hudl"]
DEFAULT_DOWNS  = ["1","2","3","4","0"]

DEFAULT_LAYOUT_DOWN = {
    "sections": [
        {
            "title": "Downs",
            "grid": [
                ["1","2","3","4","0"]
            ]
        }
    ]
}
DEFAULT_LAYOUT_DIST = {
    "sections": [
        {
            "title": "Dist",
            "grid": [
                ["25","24","23","22","21"],
                ["20","19","18","17","16"],
                ["15","14","13","12","11"],
                ["10","9","8","7","6"],
                ["5","4","3","2","1"]
            ]
        },
        {
            "title": "Long",
            "grid": [
                ["35","34","33","32","31"],
                ["30","29","28","27","26"]
            ]
        }
    ]
}

DEFAULT_LAYOUT_FORMATION ={
    
        "title": "Fomation",
        "grid": [
            ["Mountain", "Box", "Line", "Other"]
        ]
    

}


DEFAULT_LAYOUT_CALL = {
    "sections": [
        {
            "title": "Call",
            "grid": [
                ["Lock","13","Py"],
                ["Field","24","Dbl Neg"],
                ["Special","32","Dia"],
                ["Banjo","41","Other"]

            ]
        }
    ]
}
DEFAULT_LAYOUT_PRESSURE = {
    "sections": [
        {
            "title": "Pressure",
            "grid": [
                ["Aggro","Chill","Mix"],
                ["Aggro-QB","Chill-QB","Other"],
                ["Aggro-1+3","Chill 2+3","No Call"]
            ]
        }
    ]
}
DEFAULT_LAYOUT_RUSH = {
    "sections": [
        {
            "title": "Rush",
            "grid": [
                ["1","2","1-2"]
            ]
        }
    ]
}

# Session State
if "records" not in st.session_state:
    st.session_state.records = []  # list of dicts: {timestamp, field_id, formation, receiver}

if "last_clicked_down" not in st.session_state:
    st.session_state.last_clicked_down = None
if "layout_down" not in st.session_state:
    st.session_state.layout_down = DEFAULT_LAYOUT_DOWN

if "last_clicked_dist" not in st.session_state:
    st.session_state.last_clicked_dist = None
if "layout_dist" not in st.session_state:
    st.session_state.layout_dist = DEFAULT_LAYOUT_DIST

if "last_clicked_formation" not in st.session_state:
    st.session_state.last_clicked_formation = None
if "layout_formation" not in st.session_state:
    st.session_state.layout_formation = DEFAULT_LAYOUT_FORMATION


if "last_clicked_call" not in st.session_state:
    st.session_state.last_clicked_call = None
if "layout_call" not in st.session_state:
    st.session_state.layout_call = DEFAULT_LAYOUT_CALL

if "last_clicked_pressure" not in st.session_state:
    st.session_state.last_clicked_pressure = None
if "layout_pressure" not in st.session_state:
    st.session_state.layout_pressure = DEFAULT_LAYOUT_PRESSURE

if "last_clicked_rush" not in st.session_state:
    st.session_state.last_clicked_rush = None
if "layout_rush" not in st.session_state:
    st.session_state.layout_rush = DEFAULT_LAYOUT_RUSH

if "extra" not in st.session_state:
    st.session_state.extra = DEFAULT_EXTRA.copy()
if "selected_extra" not in st.session_state:
    st.session_state.selected_extra = None
if "down" not in st.session_state:
    st.session_state.down = DEFAULT_DOWNS.copy()
if "selected_down" not in st.session_state:
    st.session_state.selected_down = None


if "layout_rush" not in st.session_state:
    st.session_state.layout_rush = DEFAULT_LAYOUT_RUSH
if "_excel_bytes" not in st.session_state:
    st.session_state._excel_bytes = None

if "_excel_bytes_autosave" not in st.session_state:
    st.session_state._excel_bytes_autosave = None

# -----------------------
# Helpers & Caching
# -----------------------
def add_record(dwn, dst, form, call, pressure, rush, selected_extra):
    st.session_state.records.append({
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "down": dwn,
        "formation": form,
        "distance": dst,
        "call": call,
        "pressure": pressure,
        "rush": rush,
        "hudl": selected_extra
    })
    # Exporte invalidieren, damit bewusst neu gebaut werden
    st.session_state._excel_bytes = None

def make_excel(records):
    df_all_raw = pd.DataFrame(records) if records else \
                        pd.DataFrame(columns=["timestamp","field_id","formation","receiver"])
    df_out = df_all_raw.copy()

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            
        df_out.to_excel(writer, index=False, sheet_name="Eintraege")
            
    return excel_buffer.getvalue()

# -----------------------
# Sidebar (ganz Links)
# -----------------------
st.sidebar.header("⚙️ Aktionen")
if st.sidebar.button("🗑️ Alle Einträge löschen"):
    st.session_state.records = []

    # formation
    st.session_state.last_clicked_down = None
    st.session_state.last_clicked_dist = None
    st.session_state.last_clicked_formation = None

    # alle calls
    st.session_state.last_clicked_call = None
    st.session_state.last_clicked_pressure = None
    st.session_state.last_clicked_rush = None

    st.session_state._excel_bytes = None
    st.sidebar.success("Zurückgesetzt.")

if st.sidebar.button("🛑 Server beenden"):
    os.kill(os.getpid(), signal.SIGTERM) 


st.sidebar.markdown("---")
st.sidebar.subheader("📤 Export")

# State für Download-Bytes
if "_excel_bytes" not in st.session_state:
    st.session_state._excel_bytes = None



# --- Excel-Konfiguration & Export ---

with st.sidebar.expander("Excel-Export"):
    with st.form("xlsx_export_form", clear_on_submit=False):
        #st.markdown("**Welche Blätter sollen rein?**")
        #inc_entries = st.checkbox("Rohdaten (Eintraege)", value=True)
        #inc_pivot   = st.checkbox("Übersicht (Pivot)", value=True)

        make_xlsx = st.form_submit_button("Export starten", use_container_width=True)

    if make_xlsx:
        st.session_state._excel_bytes = make_excel(st.session_state.records)
        #df_all_raw = pd.DataFrame(st.session_state.records) if st.session_state.records else \
        #                pd.DataFrame(columns=["timestamp","field_id","formation","receiver"])
        #df_out = df_all_raw.copy()

        #excel_buffer = io.BytesIO()
        #with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            
        #    df_out.to_excel(writer, index=False, sheet_name="Eintraege")
        #    #if inc_pivot and piv_out is not None and not piv_out.empty:
        #    #    piv_out.to_excel(writer, sheet_name="Uebersicht")
        #st.session_state._excel_bytes = excel_buffer.getvalue()
        st.sidebar.success("Excel erstellt.")

# Download Excel (falls vorhanden)
if st.session_state._excel_bytes:
    st.sidebar.download_button(
        "⬇️ Excel herunterladen",
        data=st.session_state._excel_bytes,
        file_name="callsheet.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )


# -----------------------
# Hauptlayout: 3 Spalten
# -----------------------
left, mid, right = st.columns([3,2,3])

# ---- Left: Feld wählen (aus Layout)
def _select_field(fid: str, group: str):
    if group == "down":
        st.session_state.last_clicked_down = fid
        return
    if group == "dist":
        st.session_state.last_clicked_dist = fid
        return
    if group == "call":
        st.session_state.last_clicked_call = fid
        return
    if group == "pressure":
        st.session_state.last_clicked_pressure = fid
        return
    if group == "rush":
        st.session_state.last_clicked_rush = fid
        return
    if group == "form":
        st.session_state.last_clicked_formation = fid
        return

with left:
    st.subheader("1) Down wählen")

    for section in st.session_state.layout_down.get("sections", []):
        st.markdown(f"**{section.get('title','')}**")
        for row in section.get("grid", []):
            cols_down = st.columns(len(row))
            for c_idx, fid in enumerate(row):
                if fid in (None, "", "-"):
                    cols_down[c_idx].markdown("&nbsp;")
                    continue
                is_selected = (st.session_state.last_clicked_down == fid)
                btn_type = "primary" if is_selected else "secondary"
                cols_down[c_idx].button(
                    fid,
                    key=f"btn_down_{fid}",
                    type=btn_type,
                    use_container_width=True,
                    on_click=_select_field,
                    args=(fid,"down",)
                )

    for section in st.session_state.layout_dist.get("sections", []):
        st.markdown(f"**{section.get('title','')}**")
        for row in section.get("grid", []):
            cols = st.columns(len(row))
            for c_idx, fid in enumerate(row):
                if fid in (None, "", "-"):
                    cols[c_idx].markdown("&nbsp;")
                    continue
                is_selected = (st.session_state.last_clicked_dist == fid)
                btn_type = "primary" if is_selected else "secondary"
                cols[c_idx].button(
                    fid,
                    key=f"btn_dist_{fid}",
                    type=btn_type,
                    use_container_width=True,
                    on_click=_select_field,
                    args=(fid,"dist",)
                )
    
    st.subheader("2) Formation wählen")

    for row in st.session_state.layout_formation.get("grid", []):
        cols = st.columns(len(row))
        for c_idx, fid in enumerate(row):
            if fid in (None, "", "-"):
                cols[c_idx].markdown("&nbsp;")
                continue
            is_selected = (st.session_state.last_clicked_formation == fid)
            btn_type = "primary" if is_selected else "secondary"
            cols[c_idx].button(
                fid,
                key=f"btn_formation_{fid}",
                type=btn_type,
                use_container_width=True,
                on_click=_select_field,
                args=(fid,"form",)
            )


with mid:
    st.subheader("3) Call wählen")
    #st.caption("Klicke zuerst ein Feld. Danach wähle Empfänger & Formation und speichere.")

    # calls
    for section in st.session_state.layout_call.get("sections", []):
        st.markdown(f"**{section.get('title','')}**")
        for row in section.get("grid", []):
            cols = st.columns(len(row))
            for c_idx, fid in enumerate(row):
                if fid in (None, "", "-"):
                    cols[c_idx].markdown("&nbsp;")
                    continue
                is_selected = (st.session_state.last_clicked_call == fid)
                btn_type = "primary" if is_selected else "secondary"
                cols[c_idx].button(
                    fid,
                    key=f"btn_call_{fid}",
                    type=btn_type,
                    use_container_width=True,
                    on_click=_select_field,
                    args=(fid,"call",)
                )

    # pressure
    for section in st.session_state.layout_pressure.get("sections", []):
        st.markdown(f"**{section.get('title','')}**")
        for row in section.get("grid", []):
            cols = st.columns(len(row))
            for c_idx, fid in enumerate(row):
                if fid in (None, "", "-"):
                    cols[c_idx].markdown("&nbsp;")
                    continue
                is_selected = (st.session_state.last_clicked_pressure == fid)
                btn_type = "primary" if is_selected else "secondary"
                cols[c_idx].button(
                    fid,
                    key=f"btn_pressure_{fid}",
                    type=btn_type,
                    use_container_width=True,
                    on_click=_select_field,
                    args=(fid,"pressure",)
                )
    
    # rush
    for section in st.session_state.layout_rush.get("sections", []):
        st.markdown(f"**{section.get('title','')}**")
        for row in section.get("grid", []):
            cols = st.columns(len(row))
            for c_idx, fid in enumerate(row):
                if fid in (None, "", "-"):
                    cols[c_idx].markdown("&nbsp;")
                    continue
                is_selected = (st.session_state.last_clicked_rush == fid)
                btn_type = "primary" if is_selected else "secondary"
                cols[c_idx].button(
                    fid,
                    key=f"btn_rush_{fid}",
                    type=btn_type,
                    use_container_width=True,
                    on_click=_select_field,
                    args=(fid,"rush",)
                )


# ---- Mid: Formation, Empfänger, Speichern
with right:
    st.subheader("4) Comment und speichern")
    #st.caption("Wähle Formation & Receiver und speichere den Eintrag.")
    with st.form("entry_form", clear_on_submit=False):
        # Formation
        extra = st.session_state.extra
        cur_extra = st.session_state.selected_extra
        idx_extra = extra.index(cur_extra) if (cur_extra in extra) else 0
        selected_extra = st.radio("Extra", extra, index=idx_extra, horizontal=True)



        comments = st.text("Comments")


        submitted = st.form_submit_button(
            "✅ Eintrag speichern",
            use_container_width=True,
            disabled=(st.session_state.last_clicked_call is None)
        )

        #TODO add save
        empty_entry= st.form_submit_button(
            "✉️ Neuer Drive",
            use_container_width=True
        )

        st.markdown("---")
        clean_fields = st.form_submit_button(
            "🔄 Clean Fields",
            use_container_width=True
        )

    if submitted:
        st.session_state.selected_extra = selected_extra
        dwn = st.session_state.last_clicked_down
        dst = st.session_state.last_clicked_dist
        call = st.session_state.last_clicked_call
        pressure = st.session_state.last_clicked_pressure
        rush = st.session_state.last_clicked_rush
        form = st.session_state.last_clicked_formation


        # leerer eintrag bei drive ende
        # [dwn- dist als box + text] [call] [pressure] [rush] [hudl (clickbox)] [comment]


        add_record(dwn, dst, form, call, pressure, rush, selected_extra)
        st.success(f"Gespeichert: {dwn}&{dst}, {form} {call} {pressure} {rush} ({selected_extra})")
    
    if empty_entry:
        add_record(None, None, None, None, None, None, None)
        st.session_state._excel_bytes_autosave = make_excel(st.session_state.records)
        #TODO Download excel
        #st.download_button(
        #"⬇️ Download",
        #data=st.session_state._excel_bytes,
        #file_name="autosave.xlsx",
        #mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        #use_container_width=True
        #)

        st.success(f"Leeren Eintrag gespeichert!")

    if clean_fields:
        st.session_state.selected_extra = "No Hudl"
        st.session_state.last_clicked_down = None
        st.session_state.last_clicked_dist = None
        st.session_state.last_clicked_formation = None
        st.session_state.last_clicked_call = None
        st.session_state.last_clicked_pressure = None
        st.session_state.last_clicked_rush = None
        st.rerun()
        st.success(f"Fields Cleaned!")

    st.markdown("---")
    if st.session_state.records:
        df_all_raw = pd.DataFrame(st.session_state.records)
        st.markdown("**Letzten 5 Einträge**")
        st.dataframe(df_all_raw.tail(5), use_container_width=True, hide_index=True)
    else:
        st.caption("Noch keine Einträge.")


# Footer
st.markdown("---")
st.caption("Call Tool \n Ver. 0.1 ")
