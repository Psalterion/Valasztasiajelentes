import io
import random
from datetime import date, datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Választási jelentés generátor",
    page_icon="📊",
    layout="wide",
)

st.title("Hlásenie o odstave ciciakov – Automatizáló")


def process_data(
    df: pd.DataFrame,
    weaning_date: date,
    cap_over_33: bool = True,
    seed: int | None = None,
) -> tuple[pd.DataFrame, dict]:
    if seed is not None:
        random.seed(seed)

    sow_col = "Koca neve"
    farr_col = (
        "Last farrowing (Day)"
        if "Last farrowing (Day)" in df.columns
        else "Last farrowing"
    )

    if sow_col not in df.columns or farr_col not in df.columns:
        raise ValueError(
            f"Hiányzó oszlop(ok) a forrásfájlban! Szükséges: '{sow_col}' és '{farr_col}'."
        )

    work = df[[sow_col, farr_col]].dropna(subset=[sow_col, farr_col]).copy()
    work["orig_farrowing"] = pd.to_datetime(work[farr_col]).dt.date

    # Minta képlete alapján: (Dátum odstavu - Dátum oprasnenia) + 1
    work["orig_dni"] = work["orig_farrowing"].apply(
        lambda d: (weaning_date - d).days + 1
    )

    total_rows = len(work)
    removed_count = int((work["orig_dni"] < 14).sum())

    # 14 nap alattiak törlése
    work = work[work["orig_dni"] >= 14].copy()

    adjusted_under_30 = 0
    adjusted_over_33 = 0
    final_farrowing = []

    for _, row in work.iterrows():
        dni = row["orig_dni"]
        orig_f = row["orig_farrowing"]

        if dni < 30:
            target_dni = random.randint(30, 33)
            new_f = weaning_date - timedelta(days=target_dni - 1)
            adjusted_under_30 += 1
        elif cap_over_33 and dni > 33:
            target_dni = random.randint(30, 33)
            new_f = weaning_date - timedelta(days=target_dni - 1)
            adjusted_over_33 += 1
        else:
            new_f = orig_f

        final_farrowing.append(new_f)

    work["Dátum oprasnenia"] = final_farrowing
    work["Dátum naskladnenia"] = work["Dátum oprasnenia"].apply(
        lambda d: d - timedelta(days=7)
    )
    work["Číslo prasnice"] = work[sow_col].astype(str).str.strip()
    work["Dátum odstavu ciciakov"] = weaning_date
    work["Dni"] = work["Dátum oprasnenia"].apply(
        lambda d: (weaning_date - d).days + 1
    )

    result_df = work[
        [
            "Dátum naskladnenia",
            "Číslo prasnice",
            "Dátum oprasnenia",
            "Dátum odstavu ciciakov",
            "Dni",
        ]
    ].reset_index(drop=True)

    stats = {
        "total": total_rows,
        "removed": removed_count,
        "adjusted_under_30": adjusted_under_30,
        "adjusted_over_33": adjusted_over_33,
        "final_count": len(result_df),
        "avg_dni": round(result_df["Dni"].mean(), 2) if len(result_df) > 0 else 0,
    }
    return result_df, stats


def build_excel(result_df: pd.DataFrame, weaning_date: date) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    font_regular = Font(name="Calibri", size=12, bold=False)
    font_bold = Font(name="Calibri", size=12, bold=True)

    thin = Side(border_style="thin", color="000000")
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center")

    date_fmt = "mm-dd-yy"

    # Fejléc adatok
    ws["A1"] = "Hlásenie o odstave ciciakov"
    ws["A3"] = "Dan-Slovakia Agrar, a.s. Nový Dvor"
    ws["A4"] = "Farma: Nagy Dűr"
    ws["A5"] = "Číslo farmy: 317049"
    ws["A7"] = "Priemerný odstav ciciakov:"

    for coord in ["A1", "A3", "A4", "A5", "A7"]:
        ws[coord].font = font_regular

    # D7: Választás dátuma
    ws["D7"] = datetime(weaning_date.year, weaning_date.month, weaning_date.day)
    ws["D7"].font = font_regular
    ws["D7"].number_format = date_fmt
    ws["D7"].border = border_thin

    # E7: Dinamikus átlag képlet
    last_row = 9 + len(result_df)
    ws["E7"] = f"=AVERAGE(E10:E{last_row})" if len(result_df) > 0 else 0
    ws["E7"].font = font_regular
    ws["E7"].number_format = "0"

    # Táblázat fejléc (9. sor)
    headers = [
        "Dátum naskladnenia",
        "Číslo prasnice",
        "Dátum oprasnenia",
        "Dátum odstavu ciciakov",
        "Dni",
    ]
    ws.row_dimensions[9].height = 36.0
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=9, column=col_idx, value=text)
        cell.font = font_bold
        cell.alignment = align_header
        cell.border = border_thin

    # Adatsorok (10. sortól)
    for i, row in result_df.iterrows():
        r = 10 + i

        # A: Dátum naskladnenia
        c_a = ws.cell(
            row=r,
            column=1,
            value=datetime(
                row["Dátum naskladnenia"].year,
                row["Dátum naskladnenia"].month,
                row["Dátum naskladnenia"].day,
            ),
        )
        c_a.font = font_regular
        c_a.number_format = date_fmt
        c_a.alignment = align_center
        c_a.border = border_thin

        # B: Číslo prasnice
        c_b = ws.cell(row=r, column=2, value=str(row["Číslo prasnice"]))
        c_b.font = font_regular
        c_b.number_format = "@"
        c_b.border = border_thin

        # C: Dátum oprasnenia
        c_c = ws.cell(
            row=r,
            column=3,
            value=datetime(
                row["Dátum oprasnenia"].year,
                row["Dátum oprasnenia"].month,
                row["Dátum oprasnenia"].day,
            ),
        )
        c_c.font = font_regular
        c_c.number_format = date_fmt
        c_c.border = border_thin

        # D: Dátum odstavu ciciakov
        c_d = ws.cell(
            row=r,
            column=4,
            value=datetime(
                row["Dátum odstavu ciciakov"].year,
                row["Dátum odstavu ciciakov"].month,
                row["Dátum odstavu ciciakov"].day,
            ),
        )
        c_d.font = font_regular
        c_d.number_format = date_fmt
        c_d.border = border_thin

        # E: Dni képlet
        c_e = ws.cell(row=r, column=5, value=f"=SUM(D{r}-C{r})+1")
        c_e.font = font_regular
        c_e.number_format = "0"
        c_e.alignment = align_center
        c_e.border = border_thin

    col_widths = {
        "A": 12.375,
        "B": 9.875,
        "C": 18.25,
        "D": 15.125,
        "E": 6.625,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


# --- Oldalsáv beállítások ---
with st.sidebar:
    st.header("Paraméterek")
    weaning_date = st.date_input("Választás dátuma (D7)", value=date.today())
    cap_over_33 = st.checkbox(
        "33 nap felettieket is húzza be 30–33 nap közé",
        value=True,
    )
    use_fixed_seed = st.checkbox(
        "Fix véletlenszám-generátor (reprodukálható eredmény)",
        value=False,
    )
    seed_val = 42 if use_fixed_seed else None

# --- Fájl feltöltés ---
uploaded_file = st.file_uploader("Töltsd fel a forrás Excel fájlt (Forrás.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    try:
        xls = pd.ExcelFile(uploaded_file)
        sheet_name = "Data" if "Data" in xls.sheet_names else xls.sheet_names[0]
        df_source = pd.read_excel(uploaded_file, sheet_name=sheet_name)

        result_df, stats = process_data(
            df_source,
            weaning_date=weaning_date,
            cap_over_33=cap_over_33,
            seed=seed_val,
        )

        # Összefoglaló metrikák
        c1, c2, c3, c4, c5, c6 = st.columns(6)
        c1.metric("Eredeti sorok", stats["total"])
        c2.metric("Törölve (<14 nap)", stats["removed"])
        c3.metric("Javítva (<30 nap)", stats["adjusted_under_30"])
        c4.metric("Javítva (>33 nap)", stats["adjusted_over_33"])
        c5.metric("Végleges kocaszám", stats["final_count"])
        c6.metric("Átlagos napok (E7)", stats["avg_dni"])

        # Előnézet
        st.subheader("Generált táblázat előnézete")
        st.dataframe(result_df, use_container_width=True)

        # Excel letöltés
        excel_bytes = build_excel(result_df, weaning_date)
        iso_week = weaning_date.isocalendar()[1]
        filename = f"Hlasenie o odstave ciciakov w{iso_week}.xlsx"

        st.download_button(
            label="📥 Kész Excel jelentés letöltése",
            data=excel_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    except Exception as e:
        st.error(f"Hiba a feldolgozás során: {e}")
