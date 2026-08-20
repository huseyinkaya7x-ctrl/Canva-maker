
import io
import re
import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

st.set_page_config(page_title="WebBeds Canvas Automation", page_icon="🏨", layout="wide")
st.title("🏨 WebBeds Canvas Automation")
st.caption("Kontrat Excel'ini okuyup WebBeds Canvas dosyasını hazırlamak için.")

GENERAL_INFO_CELLS = {
    "Accommodation Name": "C2",
    "City": "C5",
    "Country": "C7",
    "Address": "C8",
    "Latitude": "C10",
    "Longitude": "C11",
    "Hotel Website": "C19",
}

CHILD_AGE_CELLS = {
    "Babies are considered below age": "C22",
    "1st child age range up to": "C23",
    "2nd child age range up to": "C24",
}

CATEGORY_ROWS = {
    "1 1/2 Stars": 26, "1 Star": 27, "2 Stars": 28, "3 Stars": 29,
    "4 Stars": 30, "5 Stars": 31, "6 Stars": 32,
    "Apartments": 33, "Guest House": 34, "Residence": 35,
}

ACCOMMODATION_TYPE_ROWS = {
    "Apartment": 37, "Beach": 38, "Family": 39, "General": 40, "Luxury": 41,
}

CURRENCIES = ["EUR", "USD", "GBP", "TRY", "AED", "CHF", "RUB", "SAR"]
ROOM_START_ROW = 173

def clean(v):
    return "" if v is None else str(v).strip()

def parse_board_currency(raw):
    raw = clean(raw)
    if not raw:
        return "", ""
    currency = next((c for c in CURRENCIES if re.search(rf"\b{c}\b", raw.upper())), "")
    board = raw
    if currency:
        board = re.sub(rf"\s*/?\s*\b{currency}\b\s*$", "", raw, flags=re.I).strip(" /")
    return board, currency

def find_board_currency(ws):
    for r in range(1, min(ws.max_row, 25) + 1):
        board, curr = parse_board_currency(ws.cell(r, 2).value)
        if board and curr:
            return board, curr, f"B{r}"
    for r in range(1, min(ws.max_row, 30) + 1):
        for c in range(1, min(ws.max_column, 15) + 1):
            board, curr = parse_board_currency(ws.cell(r, c).value)
            if board and curr:
                return board, curr, ws.cell(r, c).coordinate
    return "", "", ""

def detect_header(ws):
    for r in range(1, min(ws.max_row, 20) + 1):
        for c in range(1, min(ws.max_column, 8) + 1):
            v = clean(ws.cell(r, c).value)
            if "/" in v and ("*" in v or "HOTEL" in v.upper()):
                return v
    return ""

def detect_category(header):
    m = re.search(r"(\d)\s*\*", header or "")
    if m:
        candidate = f"{m.group(1)} Stars"
        if candidate in CATEGORY_ROWS:
            return candidate
    return "5 Stars"

def detect_child_ages(ws):
    patt = re.compile(r"(\d{1,2}(?:[.,]\d{1,2})?)\s*[-–]\s*(\d{1,2}(?:[.,]\d{1,2})?)")
    ranges = []
    for row in ws.iter_rows():
        for cell in row:
            for a, b in patt.findall(clean(cell.value)):
                ranges.append((a.replace(".", ","), b.replace(".", ",")))
    ranges = list(dict.fromkeys(ranges))

    def n(x):
        try: return float(x.replace(",", "."))
        except: return -1

    baby = ""
    zero_uppers = [b for a, b in ranges if n(a) == 0]
    if zero_uppers:
        baby = min(zero_uppers, key=n)

    max_child = ""
    uppers = [b for _, b in ranges]
    if uppers:
        max_child = max(uppers, key=n)

    return ranges, baby, max_child, max_child

def is_room_heading(text):
    u = text.upper()
    if not u:
        return False
    if any(x in u for x in ["P.P.P.D", "SINGLE ROOM", "DOUBLE ROOM", "CHD", "ADULT", "RELEASE DAYS", "MINIMUM STAY", "ROOM TYPE"]):
        return False
    return any(x in u for x in ["ROOM", "BEDROOM", "SUITE", "VILLA", "BUNGALOW"])

def room_sections(ws):
    heads = []
    for r in range(1, ws.max_row + 1):
        txt = clean(ws.cell(r, 2).value)
        if is_room_heading(txt):
            heads.append((r, txt))
    result = []
    for i, (r, name) in enumerate(heads):
        end = heads[i+1][0] - 1 if i+1 < len(heads) else ws.max_row
        result.append((name, r, end))
    return result

def parse_occ(label):
    u = label.upper()
    if "SINGLE ROOM" in u: return 1, 0
    if "DOUBLE ROOM+EXTRA BED" in u: return 3, 0
    if u.strip() == "DOUBLE ROOM": return 2, 0
    m = re.match(r"\s*(\d+)\s*\+\s*(\d+)\s*CHD", u)
    if m: return int(m.group(1)), int(m.group(2))
    m = re.match(r"\s*(\d+)\s*ADULT", u)
    if m: return int(m.group(1)), 0
    return None, None

def section_records(ws, start, end):
    out = []
    for r in range(start + 1, min(end, ws.max_row) + 1):
        label = clean(ws.cell(r, 2).value)
        ad, ch = parse_occ(label)
        if ad is not None:
            out.append({"label": label, "adults": ad, "children": ch})
    return out

def max_children(records, lo, hi):
    vals = [r["children"] for r in records if lo <= r["adults"] <= hi]
    return max(vals) if vals else 0

def max_occ(records, lo=None, hi=None):
    vals = []
    for r in records:
        if lo is not None and not (lo <= r["adults"] <= hi):
            continue
        vals.append(r["adults"] + r["children"])
    return max(vals) if vals else 0

def suggest_rooms(ws):
    rows = []
    debug = []
    for name, start, end in room_sections(ws):
        rec = section_records(ws, start, end)
        if not rec:
            continue
        u = name.upper()
        adults = sorted(set(r["adults"] for r in rec))
        debug.append({"Room": u, "Adult counts": ", ".join(map(str, adults)), "Conditions": len(rec)})

        if u.startswith("STANDARD ROOM") and 1 in adults:
            rows.append({
                "Room Name": "SINGLE " + u,
                "Min Adults": 1, "Max Adults": 1, "Min Children": 0,
                "Max Children": max_children(rec, 1, 1),
                "Extra Bed": "Y", "Max Occupancy": max_occ(rec, 1, 1),
            })
            non_single = [a for a in adults if a >= 2]
            if non_single:
                lo, hi = min(non_single), max(non_single)
                rows.append({
                    "Room Name": u,
                    "Min Adults": lo, "Max Adults": hi, "Min Children": 0,
                    "Max Children": max_children(rec, lo, hi),
                    "Extra Bed": "Y", "Max Occupancy": max_occ(rec, lo, hi),
                })

        elif ("CONNECTION" in u or "2 BEDROOM" in u) and all(a in adults for a in [1,2,3,4,5,6]):
            for lo, hi in [(1,2), (3,3), (4,6)]:
                suffix = f"{lo}-{hi} AD" if lo != hi else f"{lo} AD"
                rows.append({
                    "Room Name": f"{u} {suffix}",
                    "Min Adults": lo, "Max Adults": hi, "Min Children": 0,
                    "Max Children": max_children(rec, lo, hi),
                    "Extra Bed": "Y", "Max Occupancy": max_occ(rec, lo, hi),
                })

        else:
            lo, hi = min(adults), max(adults)
            rows.append({
                "Room Name": u,
                "Min Adults": lo, "Max Adults": hi, "Min Children": 0,
                "Max Children": max_children(rec, lo, hi),
                "Extra Bed": "Y", "Max Occupancy": max_occ(rec, lo, hi),
            })
    return rows, debug

def label_row(ws, prefix):
    for r in range(1, ws.max_row + 1):
        if clean(ws.cell(r, 1).value).startswith(prefix):
            return r
    return None

def clear_marks(ws, rows_map):
    for r in rows_map.values():
        ws[f"A{r}"] = None

def ensure_room_rows(ws, count):
    contract_row = label_row(ws, "Contract Type & Validity")
    if not contract_row:
        raise ValueError("Contract Type & Validity satırı bulunamadı.")
    available = contract_row - ROOM_START_ROW
    if count > available:
        ws.insert_rows(contract_row, count - available)

def write_rooms(ws, rooms):
    ensure_room_rows(ws, len(rooms))
    contract_row = label_row(ws, "Contract Type & Validity")

    for rng in list(ws.merged_cells.ranges):
        if ROOM_START_ROW <= rng.min_row < contract_row and rng.min_col == 1 and rng.max_col == 3:
            ws.unmerge_cells(str(rng))

    for r in range(ROOM_START_ROW, contract_row):
        for c in range(1, 10):
            cell = ws.cell(r, c)
            if not isinstance(cell, MergedCell):
                cell.value = None

    for idx, room in enumerate(rooms):
        r = ROOM_START_ROW + idx
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.cell(r, 1).value = clean(room["Room Name"]).upper()
        ws.cell(r, 4).value = int(room["Min Adults"])
        ws.cell(r, 5).value = int(room["Max Adults"])
        ws.cell(r, 6).value = int(room["Min Children"])
        ws.cell(r, 7).value = int(room["Max Children"])
        ws.cell(r, 8).value = clean(room["Extra Bed"]) or "Y"
        ws.cell(r, 9).value = int(room["Max Occupancy"])

def workbook_bytes(wb):
    b = io.BytesIO()
    wb.save(b)
    b.seek(0)
    return b.getvalue()

c1, c2 = st.columns(2)
with c1:
    contract_file = st.file_uploader("1) Otel kontratı (.xlsx)", type=["xlsx"])
with c2:
    canvas_file = st.file_uploader("2) Boş WebBeds Canvas (.xlsx)", type=["xlsx"])

if not contract_file or not canvas_file:
    st.info("İki Excel dosyasını da yükle.")
    st.stop()

contract_wb = load_workbook(contract_file, data_only=False)
contract_ws = max(contract_wb.worksheets, key=lambda s: s.max_row * max(1, s.max_column))
canvas_wb = load_workbook(canvas_file)
canvas_ws = canvas_wb["Hotel Canvas"] if "Hotel Canvas" in canvas_wb.sheetnames else canvas_wb.active

header = detect_header(contract_ws)
meal_plan, currency, source_cell = find_board_currency(contract_ws)
ranges, baby, child1, child2 = detect_child_ages(contract_ws)
suggestions, debug = suggest_rooms(contract_ws)

st.subheader("Kontrattan algılanan bilgiler")
a, b, c = st.columns(3)
with a:
    meal_plan = st.text_input("Meal Plan", value=meal_plan)
with b:
    currency = st.text_input("Currency", value=currency)
with c:
    st.text_input("Kaynak hücre", value=source_cell, disabled=True)

st.divider()
st.subheader("General Information")
name_default = header.split("/")[0].strip() if header else ""
city_default = header.split("/")[-1].strip().title() if header and "/" in header else ""

g1, g2 = st.columns(2)
with g1:
    hotel_name = st.text_input("Accommodation Name", value=name_default)
    city = st.text_input("City", value=city_default)
    country = st.text_input("Country", value="Turkey")
    address = st.text_input("Address")
    latitude = st.text_input("Latitude")
with g2:
    longitude = st.text_input("Longitude")
    website = st.text_input("Hotel Website")
    category = st.selectbox("CATEGORY", list(CATEGORY_ROWS.keys()), index=list(CATEGORY_ROWS.keys()).index(detect_category(header)))
    acc_type = st.selectbox("ACCOMMODATION TYPE", list(ACCOMMODATION_TYPE_ROWS.keys()), index=3)

st.divider()
st.subheader("Çocuk yaşları")
if ranges:
    st.caption("Kontratta bulunan yaş aralıkları: " + ", ".join(f"{a}-{b}" for a,b in ranges))
x1, x2, x3 = st.columns(3)
with x1:
    baby = st.text_input("Babies are considered below age", value=baby)
with x2:
    child1 = st.text_input("1st child age range up to", value=child1)
with x3:
    child2 = st.text_input("2nd child age range up to", value=child2)

st.divider()
st.subheader("Oda / Occupancy")
st.caption("Otomatik önerileri kontrol edip gerektiğinde düzenleyebilirsin. Family Room gibi özel kondisyonlarda son kontrol kullanıcıdadır.")

if debug:
    with st.expander("Kontrattan okunan oda grupları"):
        st.dataframe(pd.DataFrame(debug), use_container_width=True)

if not suggestions:
    suggestions = [{
        "Room Name":"STANDARD ROOM","Min Adults":1,"Max Adults":2,
        "Min Children":0,"Max Children":1,"Extra Bed":"Y","Max Occupancy":3
    }]

edited = st.data_editor(pd.DataFrame(suggestions), num_rows="dynamic", use_container_width=True)

note = st.text_input("Opsiyonel İngilizce not", placeholder="ADULTS ONLY HOTEL (+16).")

if st.button("✅ Canvas'ı Hazırla", type="primary", use_container_width=True):
    values = {
        "Accommodation Name": hotel_name, "City": city, "Country": country,
        "Address": address, "Latitude": latitude, "Longitude": longitude,
        "Hotel Website": website,
    }

    for key, cell in GENERAL_INFO_CELLS.items():
        value = values[key]
        if key in ("Latitude","Longitude") and clean(value):
            try: value = float(str(value).replace(",", "."))
            except: pass
        canvas_ws[cell] = value

    canvas_ws["C22"] = str(baby).replace(".", ",")
    canvas_ws["C23"] = str(child1).replace(".", ",")
    canvas_ws["C24"] = str(child2).replace(".", ",")

    clear_marks(canvas_ws, CATEGORY_ROWS)
    canvas_ws[f"A{CATEGORY_ROWS[category]}"] = "X"
    clear_marks(canvas_ws, ACCOMMODATION_TYPE_ROWS)
    canvas_ws[f"A{ACCOMMODATION_TYPE_ROWS[acc_type]}"] = "X"

    room_records = []
    for _, r in edited.iterrows():
        if not clean(r.get("Room Name")):
            continue
        room_records.append({
            "Room Name": clean(r["Room Name"]),
            "Min Adults": int(r["Min Adults"]),
            "Max Adults": int(r["Max Adults"]),
            "Min Children": int(r["Min Children"]),
            "Max Children": int(r["Max Children"]),
            "Extra Bed": clean(r["Extra Bed"]) or "Y",
            "Max Occupancy": int(r["Max Occupancy"]),
        })
    write_rooms(canvas_ws, room_records)

    currency_row = label_row(canvas_ws, "Currency")
    meal_row = label_row(canvas_ws, "Meal Plan / Board Types")
    canvas_ws.cell(currency_row + 1, 1).value = currency.upper()
    canvas_ws.cell(meal_row + 1, 1).value = meal_plan.upper()

    if clean(note):
        canvas_ws.cell(meal_row + 2, 1).value = note.upper()

    safe = re.sub(r'[\\/:*?"<>|]+', "", hotel_name).strip()
    safe = re.sub(r"\s+", "_", safe)
    filename = f"{safe}_Canva.xlsx" if safe else "Hotel_Canva.xlsx"

    st.success("Canvas hazırlandı.")
    st.download_button(
        "⬇️ Canvas'ı indir",
        data=workbook_bytes(canvas_wb),
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
