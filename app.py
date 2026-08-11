
import io
import re
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="WebBeds Canvas Automation", page_icon="🏨", layout="wide")

st.title("🏨 WebBeds Canvas Automation")
st.caption("Kontrat + WebBeds Canvas şablonunu yükle, bilgileri kontrol et ve doldurulmuş Excel'i indir.")

CURRENCY_CODES = ["EUR", "USD", "GBP", "TRY", "AED", "CHF", "RUB"]

CATEGORY_ROWS = {
    "1 1/2 Stars": 26,
    "1 Star": 27,
    "2 Stars": 28,
    "3 Stars": 29,
    "4 Stars": 30,
    "5 Stars": 31,
    "6 Stars": 32,
    "Apartments": 33,
    "Guest House": 34,
    "Residence": 35,
}

ACCOMMODATION_TYPE_ROWS = {
    "Apartment": 37,
    "Beach": 38,
    "Family": 39,
    "General": 40,
    "Luxury": 41,
}

def clean_text(v):
    return "" if v is None else str(v).strip()

def parse_board_and_currency(raw):
    raw = clean_text(raw)
    if not raw:
        return "", ""
    parts = [p.strip() for p in raw.split("/") if p.strip()]
    if len(parts) >= 2 and parts[-1].upper() in CURRENCY_CODES:
        return " / ".join(parts[:-1]).strip(), parts[-1].upper()
    # fallback: currency may appear anywhere
    upper = raw.upper()
    found = next((c for c in CURRENCY_CODES if re.search(rf"\b{re.escape(c)}\b", upper)), "")
    board = raw
    if found:
        board = re.sub(rf"\s*/?\s*\b{re.escape(found)}\b\s*$", "", raw, flags=re.I).strip(" /")
    return board, found

def norm_age(v):
    if v is None:
        return ""
    s = str(v).strip().replace(".", ",")
    return s

def scan_child_ages(ws):
    """
    Conservative helper:
    scans contract text for patterns such as 0-2,99 and 3-11,99.
    Returns detected ranges only; user always reviews before export.
    """
    text = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                text.append(str(c.value))
    joined = " | ".join(text)

    ranges = re.findall(r"(\d{1,2}(?:[.,]\d{1,2})?)\s*[-–]\s*(\d{1,2}(?:[.,]\d{1,2})?)", joined)
    normalized = [(a.replace(".", ","), b.replace(".", ",")) for a, b in ranges]

    baby = ""
    first_child = ""
    second_child = ""

    # Prefer 0-x for baby
    zero_ranges = [r for r in normalized if r[0] in ("0", "0,0", "0,00")]
    if zero_ranges:
        baby = zero_ranges[0][1]

    # Prefer the largest upper bound after baby for child
    def num(s):
        try:
            return float(s.replace(",", "."))
        except Exception:
            return -1

    child_candidates = [r for r in normalized if num(r[1]) > num(baby or "0")]
    if child_candidates:
        max_upper = max((r[1] for r in child_candidates), key=num)
        first_child = max_upper
        second_child = max_upper

    return baby, first_child, second_child

def clear_x_marks(ws, mapping):
    for row in mapping.values():
        ws[f"A{row}"] = None

def write_category(ws, category):
    clear_x_marks(ws, CATEGORY_ROWS)
    if category in CATEGORY_ROWS:
        ws[f"A{CATEGORY_ROWS[category]}"] = "X"

def write_accommodation_type(ws, acc_type):
    clear_x_marks(ws, ACCOMMODATION_TYPE_ROWS)
    if acc_type in ACCOMMODATION_TYPE_ROWS:
        ws[f"A{ACCOMMODATION_TYPE_ROWS[acc_type]}"] = "X"

def clear_room_rows(ws, start=174, end=178):
    for r in range(start, end + 1):
        for col in range(1, 10):
            ws.cell(r, col).value = None

def write_rooms(ws, rooms):
    clear_room_rows(ws)
    row = 174
    for room in rooms:
        if row > 178:
            break
        ws.cell(row, 1).value = room.get("Room Name", "")
        ws.cell(row, 4).value = room.get("Min Adults", "")
        ws.cell(row, 5).value = room.get("Max Adults", "")
        ws.cell(row, 6).value = room.get("Min Children", "")
        ws.cell(row, 7).value = room.get("Max Children", "")
        ws.cell(row, 8).value = room.get("Extra Bed", "")
        ws.cell(row, 9).value = room.get("Max Occupancy", "")
        row += 1

def workbook_bytes(wb):
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()

col1, col2 = st.columns(2)
with col1:
    contract_file = st.file_uploader("1) Otel kontratını yükle (.xlsx)", type=["xlsx"])
with col2:
    canvas_file = st.file_uploader("2) Boş WebBeds Canvas şablonunu yükle (.xlsx)", type=["xlsx"])

if not contract_file or not canvas_file:
    st.info("Devam etmek için kontrat ve Canvas şablonunu yükle.")
    st.stop()

try:
    contract_wb = load_workbook(contract_file, data_only=False)
    contract_ws = contract_wb.active

    canvas_wb = load_workbook(canvas_file)
    canvas_ws = canvas_wb["Hotel Canvas"] if "Hotel Canvas" in canvas_wb.sheetnames else canvas_wb.active
except Exception as exc:
    st.error(f"Excel dosyası açılamadı: {exc}")
    st.stop()

# Known mapping from current workflow
contract_b9 = contract_ws["B9"].value
detected_meal_plan, detected_currency = parse_board_and_currency(contract_b9)
baby_age, child1_age, child2_age = scan_child_ages(contract_ws)

st.subheader("Kontrattan otomatik okunan bilgiler")
a, b, c = st.columns(3)
with a:
    st.text_input("Kontrat B9", value=clean_text(contract_b9), disabled=True)
with b:
    currency = st.text_input("Currency → Canvas A181", value=detected_currency)
with c:
    meal_plan = st.text_input("Meal Plan → Canvas A186", value=detected_meal_plan)

st.divider()
st.subheader("Otel bilgileri")
st.caption("Bu alanlar WebBeds Canvas'ta kullandığımız sabit hücrelere yazılır.")

c1, c2 = st.columns(2)
with c1:
    accommodation_name = st.text_input("Accommodation Name")
    city = st.text_input("City")
    country = st.text_input("Country", value="Turkey")
    address = st.text_input("Address")
    latitude = st.text_input("Latitude")
with c2:
    longitude = st.text_input("Longitude")
    website = st.text_input("Hotel Website")
    category = st.selectbox("CATEGORY", list(CATEGORY_ROWS.keys()), index=4)
    acc_type = st.selectbox("ACCOMMODATION TYPE", list(ACCOMMODATION_TYPE_ROWS.keys()), index=3)

st.divider()
st.subheader("Çocuk yaşları")
st.caption("Kontrattan bulunan değerler öneri olarak gelir. 11,99 ise 11,99 olarak korunur; kaydetmeden önce kontrol et.")

a1, a2, a3 = st.columns(3)
with a1:
    babies_below = st.text_input("Babies are considered below age → C22", value=norm_age(baby_age))
with a2:
    first_child_up_to = st.text_input("1st child age range up to → C23", value=norm_age(child1_age))
with a3:
    second_child_up_to = st.text_input("2nd child age range up to → C24", value=norm_age(child2_age))

st.divider()
st.subheader("Odalar / Occupancy")
st.caption(
    "Çocuk fiyat kondisyonları 1 yetişkinli ve 2+ yetişkinli konaklamalarda farklıysa "
    "odayı Single + normal oda şeklinde ayır. Tabloyu burada kontrol edip düzenleyebilirsin."
)

default_rooms = [
    {
        "Room Name": "SINGLE STANDARD ROOM",
        "Min Adults": 1,
        "Max Adults": 1,
        "Min Children": 0,
        "Max Children": 3,
        "Extra Bed": "Y",
        "Max Occupancy": 4,
    },
    {
        "Room Name": "STANDARD ROOM",
        "Min Adults": 2,
        "Max Adults": 3,
        "Min Children": 0,
        "Max Children": 2,
        "Extra Bed": "Y",
        "Max Occupancy": 4,
    },
]

rooms = st.data_editor(
    default_rooms,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "Room Name": st.column_config.TextColumn("Room Name"),
        "Min Adults": st.column_config.NumberColumn("Min Adults", min_value=0, step=1),
        "Max Adults": st.column_config.NumberColumn("Max Adults", min_value=0, step=1),
        "Min Children": st.column_config.NumberColumn("Min Children", min_value=0, step=1),
        "Max Children": st.column_config.NumberColumn("Max Children", min_value=0, step=1),
        "Extra Bed": st.column_config.SelectboxColumn("Extra Bed", options=["Y", "N"]),
        "Max Occupancy": st.column_config.NumberColumn("Max Occupancy", min_value=1, step=1),
    },
)

st.divider()
st.subheader("Hücre eşleştirmesi")
st.code(
    """Accommodation Name → C2
City → C5
Country → C7
Address → C8
Latitude → C10
Longitude → C11
Hotel Website → C19
Babies age → C22
1st child age → C23
2nd child age → C24
CATEGORY → A26:A35 (seçili satıra X)
ACCOMMODATION TYPE → A37:A41 (seçili satıra X)
Rooms → A174:I178
Currency → A181
Meal Plan → A186
Contract Meal Plan source → B9"""
)

if st.button("✅ Canvas'ı Hazırla", type="primary", use_container_width=True):
    # General information
    canvas_ws["C2"] = accommodation_name.strip()
    canvas_ws["C5"] = city.strip()
    canvas_ws["C7"] = country.strip()
    canvas_ws["C8"] = address.strip()

    # Write coordinates as numbers when possible
    try:
        canvas_ws["C10"] = float(latitude.replace(",", ".")) if latitude.strip() else None
    except Exception:
        canvas_ws["C10"] = latitude.strip()

    try:
        canvas_ws["C11"] = float(longitude.replace(",", ".")) if longitude.strip() else None
    except Exception:
        canvas_ws["C11"] = longitude.strip()

    canvas_ws["C19"] = website.strip()

    # Child ages: keep exact comma notation as text
    canvas_ws["C22"] = babies_below.strip()
    canvas_ws["C23"] = first_child_up_to.strip()
    canvas_ws["C24"] = second_child_up_to.strip()

    write_category(canvas_ws, category)
    write_accommodation_type(canvas_ws, acc_type)

    # Rooms
    room_records = []
    for _, room in rooms.iterrows():
        name = clean_text(room.get("Room Name"))
        if not name:
            continue
        room_records.append({
            "Room Name": name.upper(),
            "Min Adults": room.get("Min Adults"),
            "Max Adults": room.get("Max Adults"),
            "Min Children": room.get("Min Children"),
            "Max Children": room.get("Max Children"),
            "Extra Bed": room.get("Extra Bed"),
            "Max Occupancy": room.get("Max Occupancy"),
        })
    write_rooms(canvas_ws, room_records)

    # Contract data
    canvas_ws["A181"] = currency.strip().upper()
    canvas_ws["A186"] = meal_plan.strip().upper()

    # Remove old misplaced values in B185 if any
    canvas_ws["B185"] = None

    output = workbook_bytes(canvas_wb)
    filename_base = accommodation_name.strip() or "WebBeds Hotel"
    safe_name = re.sub(r'[\\/:*?"<>|]+', "-", filename_base)
    out_name = f"Webbeds Hotel Canvas - {safe_name}.xlsx"

    st.success("Canvas hazırlandı.")
    st.download_button(
        "⬇️ Doldurulmuş Canvas'ı indir",
        data=output,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
