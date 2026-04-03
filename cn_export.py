import pandas as pd
from openpyxl import load_workbook
import requests
import sys
import re
from difflib import SequenceMatcher

TEMPLATE_FILE = r"C:\Users\choud\KIA1\KIA_PaplAutomation\CN Bulk Upload Template.xlsx"
PAPL_FILE = r"C:\Users\choud\KIA1\KIA_PaplAutomation\TP vendor freight master.xls"

ORIGIN = "Penukonda"
CONSIGNOR = "Glovis India Anantapur Private Limited"

NAME_THRESHOLD = 0.80
PLACE_THRESHOLD = 0.85

# ---------- PLACE ALIASES ----------
PLACE_ALIASES = {
    "BANGALORE": "BENGALURU",
    "BENGALORE": "BENGALURU",
    "GURGAON": "GURUGRAM",
    "BOMBAY": "MUMBAI",
    "CALCUTTA": "KOLKATA",
    "TRIVANDRUM": "THIRUVANANTHAPURAM",
    "ANANTHAPUR": "ANANTAPUR",
    "HARDWAR": "HARIDWAR",
    "HISSAR": "HISAR",
    "AMARAVATI": "AMRAVATI",
    "VADODARA": "BARODA",
    "BARODA": "BARODA",
    "BADODA": "BARODA",
    "SHOLAPUR": "SOLAPUR",
    "NEWDELHI": "DELHI",
    "NEW DELHI": "DELHI",

    # Added special mappings
    "REDHILLSCHENNAI": "CHENNAI",
    "REDHILLS-CHENNAI": "CHENNAI",
    "PENUKONDA-NAGAON": "NAGAON",
    "PENUKONDA-GUWAHATI": "GUWAHATI",
    "PENUKONDA-BURDWAN": "BURDWAN",
    "SOUTHAFRICA": "CHENNAIPORT",
    "SOUTH AFRICA": "CHENNAIPORT",
    "CHENNAI PORT": "CHENNAIPORT",
    "CHENNAIPORT": "CHENNAIPORT",
}

# ---------- MANUAL OVERRIDES ----------
OVERRIDES = {
    ("Mahadeva Motowheels Private Limited", "Raipur"): ("Mahadeva Cars Pvt Ltd", "Raipur"),
    ("Hridya Cars Pvt Ltd", "Hissar"): ("Hridya Cars Pvt Ltd", "Hisar"),
    ("Jps Motocorp Llp", "Amaravati"): ("Jps Motocorp Llp", "Amravati"),
    ("Shree Gopinathji Motors Private Limited", "Vadodara"): ("Shree Gopinathji Motors Private Limited", "Baroda"),
    ("Bijjargi Motors Private Limited", "Sholapur"): ("Bijjargi Motors Private Limited", "Solapur"),
    ("Rbr And Mavra Motors Private Limited", "Gopalganj Bihar"): ("Rbr And Mavra Motors Private Limited", "Gopalganj"),
    ("Sahu Refrigeration Industries Limited", "New Delhi"): ("Sahu Refrigeration Industries Limited", "Delhi"),
    ("Yashodha Mobility LLP", "Patiala"): ("Yashodha Mobility LLP", "Patiala"),
    ("Yashodha Automotive LLP", "Jalandhar"): ("Yashodha Kia", "Jalandhar"),
    ("SAS Autowheels Private Limited", "Raebareli"): ("Sas Autowheels Private Limited", "Raebareli"),
    ("B.D.Vanijya Udyog Private Limited", "Kolkata"): ("Bd Vanijaya", "Kolkata"),
    ("KIA SOUTH AFRICA (PTY) LTD.", "South Africa"): ("Glovis India Anantapur Private Limited", "Chennai port"),
    ("Automotive Manufacturers Pvt. Ltd.","Bangalore"):("Automotive Manufacturers Pvt. Ltd.","Bangalore")
}

# ---------- API ----------
def get_papl_data():
    url = "http://82.25.108.99:8375/retrieveAllPolygonAreas"
    try:
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            return data if isinstance(data, list) else []
        return []
    except Exception as e:
        print(f"Polygon API failed: {e}")
        return []

# ---------- NORMALIZATION ----------
def normalize_name(name):
    if pd.isna(name):
        return ""

    text = str(name).upper().strip()

    text = re.sub(r'\bPRIVATE\s+LIMITED\b', ' PVTLTD ', text)
    text = re.sub(r'\bPVT\.?\s*LTD\.?\b', ' PVTLTD ', text)
    text = re.sub(r'\bPVT\s+LIMITED\b', ' PVTLTD ', text)
    text = re.sub(r'\bPRIVATE\b', ' PVT ', text)
    text = re.sub(r'\bLIMITED\b', ' LTD ', text)
    text = re.sub(r'\bLLP\b', ' LLP ', text)

    text = re.sub(r'\bM\s*G\b', ' MG ', text)
    text = re.sub(r'[^A-Z0-9]', '', text)

    text = text.replace("BDVANIJYAUDYOGPVTLTD", "BDVANIJAYA")
    text = text.replace("BDVANIJYAUDYOGLTD", "BDVANIJAYA")
    text = text.replace("BDVANIJYAUDYOG", "BDVANIJAYA")
    text = text.replace("MGBROTHERPVTLTD", "MGBROTHER")
    text = text.replace("MGBROTHERPRIVATELIMITED", "MGBROTHER")

    return text

def normalize_place(place):
    if pd.isna(place):
        return ""

    raw = str(place).upper().strip()
    raw = raw.replace(".", "").replace(",", "")
    raw = " ".join(raw.split())

    raw = raw.replace(" BIHAR", "")
    raw = raw.replace("BIHAR", "")

    compact = re.sub(r'[^A-Z0-9]', '', raw)

    # direct raw match
    if raw in PLACE_ALIASES:
        alias = PLACE_ALIASES[raw]
        return re.sub(r'[^A-Z0-9]', '', alias.upper())

    # compact match
    if compact in PLACE_ALIASES:
        alias = PLACE_ALIASES[compact]
        return re.sub(r'[^A-Z0-9]', '', alias.upper())

    return compact

# ---------- SIMILARITY ----------
def similarity(a, b):
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a in b or b in a:
        return 0.96
    return SequenceMatcher(None, a, b).ratio()

def name_similarity(a, b):
    return similarity(normalize_name(a), normalize_name(b))

def place_similarity(a, b):
    return similarity(normalize_place(a), normalize_place(b))

# ---------- OVERRIDE CHECK ----------
def find_override_match(kia_consignee, kia_city):
    kia_name_norm = normalize_name(kia_consignee)
    kia_city_norm = normalize_place(kia_city)

    for (kia_name, kia_city_key), (papl_name, papl_city) in OVERRIDES.items():
        if (
            kia_name_norm == normalize_name(kia_name)
            and kia_city_norm == normalize_place(kia_city_key)
        ):
            return {
                "geoName": papl_name,
                "placeName": papl_city
            }
    return None

# ---------- MATCHING ----------
def find_best_papl_match(kia_consignee, kia_city, papl_data):
    override = find_override_match(kia_consignee, kia_city)
    if override:
        return override

    candidates = []

    for area in papl_data:
        geo = area.get("geoName")
        place = area.get("placeName")

        if not geo or not place:
            continue

        p_score = place_similarity(kia_city, place)
        n_score = name_similarity(kia_consignee, geo)
        combined = (p_score * 0.45) + (n_score * 0.55)

        candidates.append({
            "geoName": geo,
            "placeName": place,
            "place_score": p_score,
            "name_score": n_score,
            "combined": combined
        })

    place_matched = [c for c in candidates if c["place_score"] >= PLACE_THRESHOLD]
    if place_matched:
        best = max(place_matched, key=lambda x: (x["name_score"], x["combined"]))
        if best["name_score"] >= NAME_THRESHOLD:
            return best

    if candidates:
        best = max(candidates, key=lambda x: x["combined"])
        if best["name_score"] >= NAME_THRESHOLD and best["place_score"] >= 0.75:
            return best

    return {
        "geoName": kia_consignee,
        "placeName": kia_city
    }

# ---------- SAFE COLUMN GETTERS ----------
def get_kia_consignee(row):
    for col in ["Consignee", "Dealer Name", "Dealer"]:
        if col in row.index and pd.notna(row[col]):
            return str(row[col]).strip()
    return ""

def get_kia_city(row):
    for col in ["City", "Destination", "Place", "Dealer City"]:
        if col in row.index and pd.notna(row[col]):
            return str(row[col]).strip()
    return ""

def get_plate(row):
    if "Actual Plate No" in row.index and pd.notna(row["Actual Plate No"]):
        return str(row["Actual Plate No"]).strip()
    if "Plate No" in row.index and pd.notna(row["Plate No"]):
        return str(row["Plate No"]).strip()
    return ""

def get_dealer(row):
    for col in ["Dealer", "Dealer Name"]:
        if col in row.index and pd.notna(row[col]):
            return str(row[col]).strip()
    return ""

def get_model(row):
    if "Model" in row.index and pd.notna(row["Model"]):
        return str(row["Model"]).strip()
    return ""

# ---------- MODEL NORMALIZATION ----------
def normalize_model(model_value):
    if not model_value:
        return ""
    model_value = str(model_value).upper().strip()
    if "SELTOS" in model_value:
        return "SELTOS"
    if "SONET" in model_value:
        return "SONET"
    if "CARENS" in model_value:
        return "CARENS"
    if "CARNIVAL" in model_value or "EV9" in model_value:
        return "CARNIVAL/EV9"
    if "EV6" in model_value:
        return "EV6"
    if "SYROS" in model_value:
        return "SYROS"
    return model_value

# ---------- STRICT DATE PARSER ----------
def parse_tos_date(value):
    """
    Input can be like:
    01-04-2026
    01/04/2026
    2026-04-01
    Excel date / datetime
    Output: pandas Timestamp or NaT
    """
    if pd.isna(value):
        return pd.NaT

    # If already date-like
    if isinstance(value, pd.Timestamp):
        return value

    s = str(value).strip()
    if not s or s.lower() == "nan":
        return pd.NaT

    # IMPORTANT: dayfirst=True so 01-04-2026 => 1 April 2026
    dt = pd.to_datetime(s, errors="coerce", dayfirst=True)

    return dt

# ---------- MASTER FILE ----------
papl_master = pd.read_excel(PAPL_FILE, sheet_name="Domestics Movements", header=1)
papl_master.columns = [str(c).strip().upper() for c in papl_master.columns]

# Try loading Export Movement sheet
papl_export_master = None
try:
    papl_export_master = pd.read_excel(PAPL_FILE, sheet_name="Export Movement", header=1)
    papl_export_master.columns = [str(c).strip().upper() for c in papl_export_master.columns]
except Exception:
    papl_export_master = None

# ---------- RATE LOOKUP ----------
def get_rate_from_master(dealer, city, model):
    if not city or not model:
        return None

    dealer_norm = str(dealer).strip().upper() if dealer else ""
    city_raw = str(city).strip().upper()
    city_norm = normalize_place(city)
    model_norm = normalize_model(model)

    # ==========================================================
    # SPECIAL CASE: SOUTH AFRICA / CHENNAI PORT -> EXPORT MOVEMENT
    # ==========================================================
    if city_norm == "CHENNAIPORT" or city_raw.replace(" ", "") == "SOUTHAFRICA":
        if papl_export_master is not None:
            try:
                export_cols = [str(c).strip().upper() for c in papl_export_master.columns]

                # 1) If model column directly exists in Export sheet, use row matched on Chennai Port
                for _, row_exp in papl_export_master.iterrows():
                    row_values = [str(x).strip().upper() for x in row_exp.tolist() if pd.notna(x)]
                    row_values_compact = [v.replace(" ", "") for v in row_values]

                    if "CHENNAI PORT" in row_values or "CHENNAIPORT" in row_values_compact:
                        if model_norm in export_cols:
                            rate_val = pd.to_numeric(row_exp.get(model_norm), errors="coerce")
                            if pd.notna(rate_val):
                                return rate_val

                        # 2) fallback: first numeric value from matched row
                        for val in row_exp.tolist():
                            num = pd.to_numeric(val, errors="coerce")
                            if pd.notna(num):
                                return num
            except Exception as e:
                print(f"Export Movement lookup error: {e}")

        print("South Africa / Chennai Port rate not found in Export Movement sheet.")
        return None

    # ==========================================================
    # NORMAL DOMESTIC LOOKUP
    # ==========================================================
    required_cols = ["DEALER CODE", "DESTINATION"]
    for col in required_cols:
        if col not in papl_master.columns:
            print(f"Missing column in master: {col}")
            return None

    # normalize destination in master for robust matching
    master_dest_norm = papl_master["DESTINATION"].astype(str).apply(normalize_place)

    # First preference: dealer + destination
    if dealer_norm:
        match = papl_master[
            (papl_master["DEALER CODE"].astype(str).str.upper().str.strip() == dealer_norm) &
            (master_dest_norm == city_norm)
        ]

        if not match.empty:
            if model_norm in papl_master.columns:
                rate_value = pd.to_numeric(match.iloc[0][model_norm], errors="coerce")
                if pd.notna(rate_value):
                    return rate_value
            else:
                print(f"Model column not found in master: {model_norm}")

    # Fallback: destination only
    match_dest_only = papl_master[master_dest_norm == city_norm]
    if not match_dest_only.empty:
        if model_norm in papl_master.columns:
            rate_value = pd.to_numeric(match_dest_only.iloc[0][model_norm], errors="coerce")
            if pd.notna(rate_value):
                return rate_value

    return None

# ---------- INPUT CLEANUP ----------
def clean_input_df(df):
    # Remove completely blank rows
    df = df.dropna(how="all")

    # Remove duplicate header / dummy rows
    if "TOS No" in df.columns:
        tos_str = df["TOS No"].astype(str).str.strip().str.lower()
        df = df[
            df["TOS No"].notna() &
            (tos_str != "tos no") &
            (tos_str != "nan") &
            (tos_str != "")
        ]

    if "TOS Date" in df.columns:
        tos_date_str = df["TOS Date"].astype(str).str.strip().str.upper()
        df = df[tos_date_str != "DATE"]

    df = df.reset_index(drop=True)
    return df

# ---------- MAIN PROCESS ----------
def process_cn(input_file, filter_date=None):
    df = pd.read_excel(input_file)

    # Clean bad / dummy / duplicate-header rows
    df = clean_input_df(df)

    print("=" * 60)
    print("INPUT FILE LOADED")
    print("=" * 60)
    print("Columns found:", df.columns.tolist())
    print("Rows after cleanup:", len(df))
    print(df.head(5))
    print("=" * 60)

    # Apply date filter AFTER cleanup
    if filter_date and "TOS Date" in df.columns:
        df["TOS Date Parsed"] = df["TOS Date"].apply(parse_tos_date)
        filter_dt = pd.to_datetime(filter_date, errors="coerce")
        if pd.notna(filter_dt):
            df = df[df["TOS Date Parsed"].dt.date == filter_dt.date()]

    if df.empty:
        print("No data found after applying filter.")
        return None

    # ---------- CN NO LOGIC ----------
    cn_no_list = []
    prev_vehicle = None
    dealer_suffix_map = {}

    for _, row in df.iterrows():
        tos_no = str(row["TOS No"]).strip() if "TOS No" in row.index and pd.notna(row["TOS No"]) else ""
        vehicle = get_plate(row)
        dealer = get_dealer(row).lower()

        if prev_vehicle is None or vehicle != prev_vehicle:
            cn_no_list.append(tos_no)
            prev_vehicle = vehicle
            dealer_suffix_map = {dealer: ""}
        else:
            if dealer in dealer_suffix_map:
                suffix = dealer_suffix_map[dealer]
                cn_no_list.append(f"{tos_no}{suffix}")
            else:
                suffix = f"-{len(dealer_suffix_map)}"
                dealer_suffix_map[dealer] = suffix
                cn_no_list.append(f"{tos_no}{suffix}")

    # ---------- LOAD TEMPLATE ----------
    wb = load_workbook(TEMPLATE_FILE)
    ws = wb.active

    # Clear old rows (keep header row 1)
    for row_idx in range(2, ws.max_row + 1):
        for col in range(1, 27):
            ws.cell(row_idx, col).value = None

    papl_data = get_papl_data()

    # ---------- WRITE OUTPUT ----------
    for i, (_, row) in enumerate(df.iterrows(), start=2):
        plate = get_plate(row)
        kia_consignee = get_kia_consignee(row)
        kia_destination = get_kia_city(row)
        dealer_value = get_dealer(row)
        model_value = get_model(row)

        papl_match = find_best_papl_match(kia_consignee, kia_destination, papl_data)
        papl_consignee = papl_match["geoName"]
        papl_destination = papl_match["placeName"]

        actual_route = f"{ORIGIN}-{papl_destination}-{CONSIGNOR}"
        charge_route = f"{ORIGIN}-{papl_destination}-{CONSIGNOR}"

        # IMPORTANT:
        # Use matched PAPL destination for rate lookup
        # South Africa override -> Chennai port -> Export Movement
        rate = get_rate_from_master(papl_consignee, papl_destination, model_value)

        # Weight
        weight = row["MM Actual Weight"] if "MM Actual Weight" in row.index and pd.notna(row["MM Actual Weight"]) else 1

        # Model for output
        model_upper = str(model_value).upper()
        output_model = "SELTOS" if "NEW SELTOS" in model_upper else model_value

        # ---------- DATE FIX (STRICT yyyy-MM-dd TEXT OUTPUT) ----------
        tos_date_raw = parse_tos_date(row["TOS Date"]) if "TOS Date" in row.index else pd.NaT

        # IMPORTANT:
        # Upload validator wants exact text, not Excel date format
        tos_date_str = ""
        if pd.notna(tos_date_raw):
            tos_date_str = tos_date_raw.strftime("%Y-%m-%d")   # e.g. 2026-04-01

        # Debug
        print("-" * 60)
        print(f"Excel Row: {i}")
        print("TOS No:", row["TOS No"] if "TOS No" in row.index else "")
        print("Original Dealer:", dealer_value)
        print("Original City:", kia_destination)
        print("Matched PAPL Consignee:", papl_consignee)
        print("Matched PAPL Destination:", papl_destination)
        print("Rate Lookup Dealer:", papl_consignee)
        print("Rate Lookup City:", papl_destination)
        print("Model Raw:", model_value)
        print("Model Norm:", normalize_model(model_value))
        print("Rate Found:", rate)
        print("Weight:", weight)
        print("Freight:", rate * weight if rate is not None else "CHECK")
        print("TOS Date Raw:", row["TOS Date"] if "TOS Date" in row.index else "")
        print("TOS Date Output:", tos_date_str)

        # Write to template
        ws.cell(i, 1).value = cn_no_list[i - 2]
        ws.cell(i, 2).value = "Billed"

        # Column 3 - TOS Date (WRITE AS STRING EXACT FORMAT)
        ws.cell(i, 3).value = tos_date_str

        ws.cell(i, 4).value = "Anantapur"
        ws.cell(i, 5).value = "Anantapur"
        ws.cell(i, 6).value = CONSIGNOR
        ws.cell(i, 7).value = actual_route
        ws.cell(i, 8).value = charge_route
        ws.cell(i, 9).value = papl_consignee
        ws.cell(i, 10).value = plate
        ws.cell(i, 11).value = "Kia Rate Chart"
        ws.cell(i, 12).value = "Kia Fixed"
        ws.cell(i, 13).value = ""
        ws.cell(i, 14).value = row["Invoice No"] if "Invoice No" in row.index and pd.notna(row["Invoice No"]) else ""

        # Column 15 - Invoice Date / TOS Date (WRITE AS STRING EXACT FORMAT)
        ws.cell(i, 15).value = tos_date_str

        ws.cell(i, 16).value = output_model
        ws.cell(i, 17).value = weight
        ws.cell(i, 18).value = rate if rate is not None else "1"
        ws.cell(i, 19).value = (rate * weight) if rate is not None else "1"
        ws.cell(i, 20).value = ""
        ws.cell(i, 21).value = row["VIN"] if "VIN" in row.index and pd.notna(row["VIN"]) else ""
        ws.cell(i, 22).value = ""
        ws.cell(i, 23).value = ""
        ws.cell(i, 24).value = ""
        ws.cell(i, 25).value = ""
        ws.cell(i, 26).value = ""

    label = str(filter_date) if filter_date else "all"
    output_file = f"CN_Export_{label}.xlsx"
    wb.save(output_file)

    print("=" * 60)
    print(f"Saved: {output_file}")
    print("=" * 60)

    return output_file

# ---------- ENTRY ----------
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python cn_export.py <input_file.xlsx> [YYYY-MM-DD]")
        sys.exit(1)

    input_file = sys.argv[1]
    filter_date = sys.argv[2] if len(sys.argv) > 2 else None

    result = process_cn(input_file, filter_date=filter_date)
    print("Output file generated:", result)