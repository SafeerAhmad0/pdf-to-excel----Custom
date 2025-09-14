# app.py
import streamlit as st
import pdfplumber
import pandas as pd
import re
import io
import zipfile
from datetime import datetime

st.set_page_config(layout="centered", page_title="PDF → Excel (Sales/Rent/Combine)")

# ---------------------------
# Column definitions (exact order requested)
# ---------------------------
SALES_COLS = [
    "Date","sDay","sMonth","sYear","Price","Type","Status","Building","Project","Area",
    "Location","Specs","UnitNumber","TotalSize","eDay","eMonth","eYear","EndDate",
    "Duration","SoldBy","PricePerSqft"
]

RENT_COLS = [
    "Location","Specs","UnitNumber","TotalSize","eDay","eMonth","eYear","EndDate",
    "Duration","SoldBy","PricePerSqft"
]

COMBINE_COLS = RENT_COLS[:]  # same order as rent per request

# ---------------------------
# Helper functions
# ---------------------------
def clean_num(x):
    if not x: return None
    # Remove commas and any non-digit characters
    cleaned = re.sub(r"[^\d\.]", "", x)
    # Convert to integer
    try:
        return str(int(float(cleaned)))
    except:
        return None

def to_int_or_none(x):
    try:
        return int(float(x))
    except:
        return None

def parse_date_parts(dt_str):
    """Return (day, month, year) from dates like '22 Aug, 2025', '22 Aug 2025', '14 Apr 2025'."""
    if not dt_str: 
        return ("", "", "")
    
    # remove stray commas and extra whitespace
    dt = dt_str.replace(",", "").strip()
    
    # Try all possible date formats
    parsed = None
    for fmt in ["%d %b %Y", "%d %B %Y"]:
        try:
            parsed = datetime.strptime(dt, fmt)
            break
        except ValueError:
            continue
    
    if parsed is None:
        print(f"Warning: Could not parse date: {dt_str}")
        return ("", "", "")
    
    return (str(parsed.day), parsed.strftime("%B"), str(parsed.year))
    return (str(parsed.day), parsed.strftime("%B"), str(parsed.year))

# ---------------------------
# Core text-based parsers
# The parsers iterate lines and detect "record starts" and then read subsequent lines
# ---------------------------
def parse_sales_text(text):
    """
    Parse sales records from raw text (string).
    Returns list of dicts in SALES_COLS order (fields may be empty strings).
    """
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    rows = []
    
    # Debug: Print all lines to see the exact format
    print("\nDEBUG: All lines from PDF:")
    for idx, ln in enumerate(lines):
        print(f"Line {idx}: {repr(ln)}")
    print("END DEBUG\n")

    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        # Identify start of a sales record: Only match lines with price and sqft together
        # Pattern like "50,594,888 11,093" (price followed by sqft)
        if re.search(r"^[\d,]+,\d+\s+[\d,]+$", line):
            # initialize fields
            price = None
            total_size = None
            price_per_sqft = None
            tx_date = ""
            specs = ""
            unit = ""
            status = ""
            location = ""
            building = ""
            project = ""
            area = ""
            last_rental = ""
            resold = ""
            ltv = ""
            sold_by = ""

            # Debug: Print the current line being processed
            print(f"\nProcessing line: {repr(line)}")
            
            # The price is always in the "X,XXX,XXX Y,YYY" line as the first number
            price_pattern = r"^([\d,]+,\d+)\s+[\d,]+$"  # Matches "39,161,888 9,608"
            m_price = re.search(price_pattern, line)
            if m_price:
                raw_price = m_price.group(1)
                price = clean_num(raw_price)
                print(f"Found price: AED {raw_price} -> {price}")
            
            # Look for the price and sqft pattern on the same line (e.g., '39,161,888 9,608')
            total_size = None
            m_price_sqft = re.search(r'^[\d,]+\s+([\d,]+)(?!\s*per\s*sqft)$', line)
            if m_price_sqft:
                total_size = clean_num(m_price_sqft.group(1))
                print(f"Found total size: {m_price_sqft.group(1)} -> {total_size}")
            
            if total_size:
                print(f"Found total size: {total_size}")

            # peek next lines to extract per-sqft + date and specs/unit/status and location
            j = i + 1
            tx_date = ""
            price_per_sqft = None

            # Handle both formats:
            # Format 1: price+sqft -> "AED sqft" -> date -> price per sqft
            # Format 2: price+sqft -> date -> price per sqft
            
            while j < min(i + 4, n):  # Look at next 3 lines max
                lj = lines[j].strip()
                
                # Skip the "AED sqft" line if present
                if lj == "AED sqft":
                    j += 1
                    continue
                
                # Try to match date first (both formats have this)
                m_date = re.search(r"(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})", lj)
                if m_date:
                    tx_date = m_date.group(1).replace(",", "")
                    j += 1
                    continue
                
                # Try to match price per sqft
                m_pps = re.search(r"AED\s*([\d,\.]+)\s*per\s*sqft", lj, re.IGNORECASE)
                if m_pps:
                    price_per_sqft = clean_num(m_pps.group(1))
                    j += 1
                    continue
                
                j += 1

            # Move i to the last processed line
            i = j - 1

            # scan a small window for specs/unit/status and location
            scan_end = min(i+8, n)
            if j < n:
                l2 = lines[j]
                # Match line like "AED 1,719 per sqft LTV: 80% 22 Aug 2025"
                m_pps_date = re.search(r"AED\s*([\d,\.]+)\s*per\s*sqft(?:.?LTV:\s[\d\.]+%)?(?:.*?(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}))?", l2, re.IGNORECASE)
                if m_pps_date:
                    price_per_sqft = clean_num(m_pps_date.group(1))
                    if m_pps_date.group(2):
                        tx_date = m_pps_date.group(2)
                # If both not present, might be in same or later lines - we'll keep scanning
            # scan a small window (next up to 6 lines) for specs/unit/status/location/date etc.
            scan_end = min(i+8, n)
            for k in range(i+1, scan_end):
                lk = lines[k]
                # price per sqft
                if price_per_sqft is None:
                    m_pps = re.search(r"AED\s*([\d,\.]+)\s*per\s*sqft", lk, re.IGNORECASE)
                    if m_pps:
                        price_per_sqft = clean_num(m_pps.group(1))
                # transaction date (single date)
                if not tx_date:
                    m_date = re.search(r"(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})", lk)
                    if m_date:
                        tx_date = m_date.group(1).replace(",", "")
                # Debug: Print the line we're checking for unit number
                print(f"\nChecking line for unit number: {repr(lk)}")
                
                # specs + unit + type line looks like:
                # Old: "3 Beds Villa, No: 187 Ready"
                # New: "4 Beds Apartment, No: 2102"
                m_specs_unit = re.search(r"([\d,]+\s*Beds?\s*(?:Villa|Apartment|Studio|Penthouse)?),?\s*No:\s*(\d+)\s*(Ready|Not rented|Rented|Sold|Off-plan)?", lk, re.IGNORECASE)
                if m_specs_unit:
                    # specs part might contain '4 Beds Apartment'
                    specs_part = m_specs_unit.group(1).strip().rstrip(",")
                    specs = specs_part
                    if m_specs_unit.group(2):
                        unit = m_specs_unit.group(2).strip()
                        print(f"Found unit number: {unit}")
                    if m_specs_unit.group(3):
                        status = m_specs_unit.group(3).strip()
                else:
                    # Debug: If no match, show what pattern didn't match
                    print(f"No unit number match in this line")
                # last rental line (optional)
                m_last_rent = re.search(r"Last rental[:\s]AED\s([\d,\.]+)", lk, re.IGNORECASE)
                if m_last_rent:
                    last_rental = clean_num(m_last_rent.group(1))
                # LTV
                m_ltv = re.search(r"LTV[:\s]*([\d%\.]+)", lk, re.IGNORECASE)
                if m_ltv:
                    ltv = m_ltv.group(1)
                # Resold info
                m_resold = re.search(r"ReSold[:\s]*([\d]+)\s*Times", lk, re.IGNORECASE)
                if m_resold:
                    resold = m_resold.group(1)
                # Sold by vendor
                m_soldby = re.search(r"Sold\s*by\s*([A-Za-z0-9\s]+)", lk, re.IGNORECASE)
                if m_soldby:
                    sold_by = m_soldby.group(1).strip()
                # Handle both old and new location formats:
                # Old: "Al Reem 3, Arabian Ranches 1, Wadi Al Safa 6"
                # New: "Address Grand Downtown, Downtown Dubai"
                m_location = re.search(r"^([^,]+),\s*([^,]+),\s*([^,]+)$", lk.strip())
                m_new_location = re.search(r"^([^,]+),\s*([^,]+)$", lk.strip())
                
                if m_location:  # Old format with 3 parts
                    building = m_location.group(1).strip()
                    project = m_location.group(2).strip()
                    area = m_location.group(3).strip()
                    location = f"{building}, {project}, {area}"
                elif m_new_location and not building:  # New format with 2 parts (only if building not already set)
                    building = m_new_location.group(1).strip()  # e.g., "Address Grand Downtown"
                    area = m_new_location.group(2).strip()      # e.g., "Downtown Dubai"
                    project = building  # Use building name as project in this case
                    location = area     # Use area as location

                # Look for status keywords in the line (e.g., "Off-plan", "Ready", etc.)
                if not status:  # Only if status not already found
                    m_status = re.search(r'\b(Off-plan|Ready|Not Ready|Under Construction)\b', lk, re.IGNORECASE)
                    if m_status:
                        status = m_status.group(1)
                    location = lk.strip()  # keep full location string
            # build row fields
            sDay, sMonth, sYear = ("", "", "")
            if tx_date:
                sDay, sMonth, sYear = parse_date_parts(tx_date)
            # price per sqft fallback: compute if possible
            if not price_per_sqft and price and total_size:
                try:
                    price_per_sqft = str(round(float(price) / float(total_size)))
                except:
                    price_per_sqft = ""
            row = {
                "Date": tx_date or "",
                "sDay": sDay,
                "sMonth": sMonth,
                "sYear": sYear,
                "Price": str(price) if price else "",
                "Type": "Sale",
                "Status": status or "",
                "Building": building if 'building' in locals() else "",
                "Project": project if 'project' in locals() else "",
                "Area": area if 'area' in locals() else "",
                "Location": location or "",
                "Specs": specs or "",
                "UnitNumber": unit or "",
                "TotalSize": total_size or "",
                "eDay": "",
                "eMonth": "",
                "eYear": "",
                "EndDate": "",
                "Duration": "",
                "SoldBy": sold_by or "",
                "PricePerSqft": price_per_sqft or ""
            }
            rows.append(row)
            # move index forward beyond the scanned window to avoid repeating
            i = scan_end
            continue
        i += 1

    # ensure columns and return DataFrame
    df = pd.DataFrame(rows)
    for c in SALES_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[SALES_COLS]
    return df

def parse_rent_text(text):
    """
    Parse rental records from raw text (string).
    Each record pattern we target (based on your examples):
      AED 190,000 22 Aug, 2025 - 21 Aug, 2026
      Renewal 12 months
      2,779 Sqft, 3 Beds, Villa, No:RGaAl Reem II-TH-89
      Al Reem 2, Arabian Ranches 1, Wadi Al Safa 6
    """
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    rows = []
    
    # Debug: Print all lines from PDF
    print("\nDEBUG: All lines from rental PDF:")
    for idx, ln in enumerate(lines):
        print(f"Line {idx}: {repr(ln)}")
    print("END DEBUG\n")
    
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        # identify start: a line with AED and a date range OR AED alone
        if "AED" in line.upper():
            # Try to capture: price and a date-range on same line
            # e.g. "AED 190,000 22 Aug, 2025 - 21 Aug, 2026"
            m = re.search(r"AED\s*([\d,\.]+)(?:\s+)?(?:,?\s*)?(?:(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})\s*-\s*(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4}))?", line, re.IGNORECASE)
            price = clean_num(m.group(1)) if m else ""
            start_date = m.group(2).replace(",", "") if (m and m.group(2)) else ""
            end_date = m.group(3).replace(",", "") if (m and m.group(3)) else ""
            # Next line might be "Renewal 12 months" or "New"
            duration = ""
            typeline = ""
            j = i + 1
            if j < n:
                # often something like "Renewal 12 months" or "New" possibly on same next line
                if re.search(r"\b(New|Renewal|Renewed)\b", lines[j], re.IGNORECASE):
                    typeline = lines[j]
                    # extract duration if present
                    mdur = re.search(r"(\d+)\s*months", lines[j], re.IGNORECASE)
                    if mdur:
                        duration = mdur.group(1) + " months"
                    j += 1
            # Next line expected: specs + unit: "2,779 Sqft, 3 Beds, Villa, No:RGa..."
            specs_line = ""
            unit = ""
            total_size = ""
            if j < n:
                specs_line = lines[j]
                # try extract total_size and unit and specs
                msize = re.search(r"([\d,]+)\s*Sqft", specs_line, re.IGNORECASE)
                if msize:
                    total_size = clean_num(msize.group(1))
                # extract beds and property type
                # keep full specs string as-is (e.g. "2,779 Sqft, 3 Beds, Villa")
                # but we will store only the descriptive part (excluding unit)
                # Debug: Print the line we're checking for unit number
                print(f"\nChecking rental line for unit number: {repr(specs_line)}")
                
                # extract unit - get everything after "No:" in the specs line
                munit = re.search(r"No:\s*(.+?)(?:\s*$|\s+(?:Ready|Not\s+rented|Rented))", specs_line, re.IGNORECASE)
                if munit:
                    unit = munit.group(1).strip()
                    print(f"Found rental unit number: {unit}")
                else:
                    print("No unit number found in this line")
                
                # decide what "Specs" should show — following your format, keep "3 Beds, Villa"
                m_specs = re.search(r"\d+\s*Beds?.*?(Villa|Townhouse|Townhome|Apartment|TH)?", specs_line, re.IGNORECASE)
                # safer: remove Sqft and No: part to get specs
                specs_clean = re.sub(r"[\d,]+\s*Sqft[,]\s", "", specs_line, flags=re.IGNORECASE)
                specs_clean = re.sub(r"No[:\s]*[A-Za-z0-9\.\-]+", "", specs_clean, flags=re.IGNORECASE).strip().strip(",")
                specs = specs_clean
                j += 1
            else:
                specs = ""
            # Next line often location
            location = ""
            if j < n:
                # location line usually contains commas and words like 'Arabian','Reem','Mudon','Arabella'
                if ',' in lines[j] or any(k in lines[j].lower() for k in ['arabian','reem','mudon','arabella','wadi','safa','al','park','jumeirah']):
                    location = lines[j]
                    j += 1
            # Compute eDay,eMonth,eYear from start_date (per earlier mapping user asked eDay,eMonth,eYear from start date)
            eDay, eMonth, eYear = ("", "", "")
            if start_date:
                eDay, eMonth, eYear = parse_date_parts(start_date)
            # PricePerSqft compute if possible
            price_per_sqft = ""
            try:
                if price and total_size:
                    price_per_sqft = str(round(float(price) / float(total_size)))
            except:
                price_per_sqft = ""
            # Build row exactly in RENT_COLS order
            row = {
                "Location": location or "",
                "Specs": specs or "",
                "UnitNumber": unit or "",
                "TotalSize": total_size or "",
                "eDay": eDay or "",
                "eMonth": eMonth or "",
                "eYear": eYear or "",
                "EndDate": end_date or "",
                "Duration": duration or "",
                "SoldBy": "",  # leave empty per instruction
                "PricePerSqft": price_per_sqft or ""
            }
            rows.append(row)
            # advance i to j to continue after this block
            i = j
            continue
        i += 1

    # ensure columns and return DataFrame
    df = pd.DataFrame(rows)
    for c in RENT_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[RENT_COLS]
    return df

def parse_combine_text(text):
    # Combine uses same final columns as rent (per your instruction).
    # We'll parse rental-like blocks and also sales-like blocks and map into rent columns as best possible.
    
    # Debug: Print all lines from PDF
    print("\nDEBUG: All lines from combined PDF:")
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for idx, ln in enumerate(lines):
        print(f"Line {idx}: {repr(ln)}")
    print("END DEBUG\n")
    
    # For simplicity, parse rentals first (most combined files are rental-oriented), then fallback to sales parsing and adapt.
    print("\nAttempting to parse as rental data first...")
    rent_df = parse_rent_text(text)
    if not rent_df.empty:
        print("Successfully parsed as rental data!")
        return rent_df
    
    # fallback: try to parse sales and map fields into rent columns where meaningful
    print("\nNo rental data found, attempting to parse as sales data...")
    sales_df = parse_sales_text(text)
    rows = []
    for _, r in sales_df.iterrows():
        # map: Location -> r["Location"], Specs -> r["Specs"], UnitNumber->r["UnitNumber"], TotalSize->r["TotalSize"],
        # eDay/eMonth/eYear from sDay/sMonth/sYear, EndDate blank, Duration blank, SoldBy blank, PricePerSqft -> PricePerSqft
        row = {
            "Location": r.get("Location",""),
            "Specs": r.get("Specs",""),
            "UnitNumber": r.get("UnitNumber",""),
            "TotalSize": r.get("TotalSize",""),
            "eDay": r.get("sDay",""),
            "eMonth": r.get("sMonth",""),
            "eYear": r.get("sYear",""),
            "EndDate": "",
            "Duration": "",
            "SoldBy": "",
            "PricePerSqft": r.get("PricePerSqft","")
        }
        rows.append(row)
    df = pd.DataFrame(rows)
    for c in COMBINE_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[COMBINE_COLS]
    
    print(f"\nFinished parsing combined data. Found {len(df)} records.")
    if not df.empty:
        print("\nFirst row preview:")
        print(df.iloc[0].to_dict())
    
    return df

# ---------------------------
# UI + Processing
# ---------------------------
st.title("PDF → Excel Converter (Sales / Rent / Combine)")
st.write("Upload PDFs (one or many). Each input PDF will produce one Excel file (with multiple rows if the PDF contains multiple records).")

mode = st.selectbox("Choose type", ("Sales","Rent","Combine"))
uploaded_files = st.file_uploader("Upload PDF files", type=["pdf"], accept_multiple_files=True)

show_debug = st.checkbox("Show full extracted text preview (for first file)")

if uploaded_files:
    st.info(f"{len(uploaded_files)} file(s) uploaded.")
    if show_debug:
        # show raw text of first file
        first = uploaded_files[0]
        try:
            with pdfplumber.open(first) as pdf:
                full_text = "\n".join([p.extract_text() or "" for p in pdf.pages])
        except Exception as e:
            full_text = f"Error extracting text: {e}"
        st.text_area("Full extracted text (first file)", full_text[:20000], height=300)

    if st.button("Convert all PDFs and Download ZIP"):
        # process all files, produce one excel per PDF and zip
        out_zip_bytes = io.BytesIO()
        with zipfile.ZipFile(out_zip_bytes, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
            any_rows = False
            for up in uploaded_files:
                try:
                    with pdfplumber.open(up) as pdf:
                        text = "\n".join([p.extract_text() or "" for p in pdf.pages])
                except Exception as e:
                    st.error(f"Failed to read {up.name}: {e}")
                    continue

                if mode == "Sales":
                    df = parse_sales_text(text)
                elif mode == "Rent":
                    df = parse_rent_text(text)
                else:
                    df = parse_combine_text(text)

                if mode == "Sales":
                    df = df.reindex(columns=SALES_COLS, fill_value="")
                else:
                    df = df.reindex(columns=RENT_COLS, fill_value="")

                # write to excel in-memory
                excel_bytes = io.BytesIO()
                with pd.ExcelWriter(excel_bytes, engine="openpyxl") as writer:
                    df.to_excel(writer, index=False, sheet_name="Sheet1")
                excel_bytes.seek(0)

                excel_name = up.name.rsplit(".",1)[0] + ".xlsx"
                zf.writestr(excel_name, excel_bytes.read())
                any_rows = any_rows or (not df.empty)
                st.write(f"Processed {up.name} → {len(df)} rows")

        # IMPORTANT: move pointer back before download
        out_zip_bytes.seek(0)

        if not any_rows:
            st.warning("No rows extracted from any uploaded PDF. Enable 'Show full extracted text preview' and share the output for debugging.")
        else:
            st.success("All done — download the ZIP containing one .xlsx per PDF.")
            st.download_button(
                "Download ZIP of Excels",
                data=out_zip_bytes.getvalue(),
                file_name="converted_excels.zip",
                mime="application/zip"
            )