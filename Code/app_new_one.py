# app_new_one.py
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pdfplumber
import pandas as pd
import re
import io
import zipfile
from datetime import datetime
import os
from openpyxl.utils import get_column_letter  # For Excel column letters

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
    "Duration","SoldBy"
]

COMBINE_COLS = RENT_COLS[:]  # same order as rent per request

# ---------------------------
# Helper functions (same as original)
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

# Core parsing functions (same as original)
def parse_sales_text(text):
    """Parse sales records from raw text (string)."""
    # Clean input: remove any empty lines and normalize whitespace
    lines = [re.sub(r'\s+', ' ', ln.strip()) for ln in text.splitlines() if ln.strip()]
    rows = []
    
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        # Look for price pattern more flexibly
        if (re.search(r"^[\d,]+,\d+\s+[\d,]+$", line) or  # Standard format
            re.search(r"AED\s*[\d,]+,\d+\s+[\d,]+\s*sqft", line, re.IGNORECASE)):  # Alternative format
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
            
            price_pattern = r"^([\d,]+,\d+)\s+[\d,]+$"
            m_price = re.search(price_pattern, line)
            if m_price:
                raw_price = m_price.group(1)
                price = clean_num(raw_price)
            
            m_price_sqft = re.search(r'^[\d,]+\s+([\d,]+)(?!\s*per\s*sqft)$', line)
            if m_price_sqft:
                total_size = clean_num(m_price_sqft.group(1))
            
            j = i + 1
            tx_date = ""
            price_per_sqft = None
            
            while j < min(i + 4, n):
                lj = lines[j].strip()
                
                if lj == "AED sqft":
                    j += 1
                    continue
                
                m_date = re.search(r"(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})", lj)
                if m_date:
                    tx_date = m_date.group(1).replace(",", "")
                    j += 1
                    continue
                
                m_pps = re.search(r"AED\s*([\d,\.]+)\s*per\s*sqft", lj, re.IGNORECASE)
                if m_pps:
                    price_per_sqft = clean_num(m_pps.group(1))
                    j += 1
                    continue
                
                j += 1

            i = j - 1
            scan_end = min(i+30, n)  # Increased from 8 to 30 to scan more lines
            
            for k in range(i+1, scan_end):
                lk = lines[k]
                
                # Stop scanning if we hit another price entry
                if (re.search(r"^[\d,]+,\d+\s+[\d,]+$", lk) or
                    re.search(r"AED\s*[\d,]+,\d+\s+[\d,]+\s*sqft", lk, re.IGNORECASE)):
                    scan_end = k
                    break
                
                if price_per_sqft is None:
                    m_pps = re.search(r"AED\s*([\d,\.]+)\s*per\s*sqft", lk, re.IGNORECASE)
                    if m_pps:
                        price_per_sqft = clean_num(m_pps.group(1))
                
                if not tx_date:
                    m_date = re.search(r"(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})", lk)
                    if m_date:
                        tx_date = m_date.group(1).replace(",", "")
                
                m_specs_unit = re.search(r"([\d,]+\s*Beds?\s*(?:Villa|Apartment|Studio|Penthouse)?),?\s*No:\s*(\d+)\s*(Ready|Not rented|Rented|Sold|Off-plan)?", lk, re.IGNORECASE)
                if m_specs_unit:
                    specs_part = m_specs_unit.group(1).strip().rstrip(",")
                    specs = specs_part
                    if m_specs_unit.group(2):
                        unit = m_specs_unit.group(2).strip()
                    if m_specs_unit.group(3):
                        status = m_specs_unit.group(3).strip()

                m_last_rent = re.search(r"Last rental[:\s]AED\s([\d,\.]+)", lk, re.IGNORECASE)
                if m_last_rent:
                    last_rental = clean_num(m_last_rent.group(1))
                
                m_ltv = re.search(r"LTV[:\s]*([\d%\.]+)", lk, re.IGNORECASE)
                if m_ltv:
                    ltv = m_ltv.group(1)
                
                # Resold info
                m_resold = re.search(r"ReSold[:\s]*(\d+)\s*Times", lk, re.IGNORECASE)
                if m_resold:
                    resold = m_resold.group(1)
                    # Set SoldBy to resold count
                    sold_by = resold
                    
                    # Look for percentage after ReSold
                    m_resold_percent = re.search(r"ReSold[:\s]*\d+\s*Times\s*(?:[↑↓]?\s*(\d+)%)?", lk, re.IGNORECASE)
                    if m_resold_percent and m_resold_percent.group(1):
                        ltv = m_resold_percent.group(1) + "%"
                
                # Look for actual sold by name (will override resold count if it's a name)
                m_soldby = re.search(r"Sold\s*by\s*([A-Za-z0-9\s\-\.]+)", lk, re.IGNORECASE)
                if m_soldby:
                    name = m_soldby.group(1).strip()
                    # Only use name if it looks like a real name (not just numbers or special chars)
                    if re.search(r'[A-Za-z]', name):
                        sold_by = name

                m_location = re.search(r"^([^,]+),\s*([^,]+),\s*([^,]+)$", lk.strip())
                m_new_location = re.search(r"^([^,]+),\s*([^,]+)$", lk.strip())
                
                if m_location:
                    building = m_location.group(1).strip()
                    project = m_location.group(2).strip()
                    area = m_location.group(3).strip()
                    location = f"{building}, {project}, {area}"
                elif m_new_location and not building:
                    building = m_new_location.group(1).strip()
                    area = m_new_location.group(2).strip()
                    project = building
                    location = area

                # Look for status keywords first in their own lines
                m_status = re.search(r'\b(Off-plan|Ready|Not Ready|Not rented|Under Construction)\b', lk, re.IGNORECASE)
                if m_status:
                    status = m_status.group(1).strip()
                    # Standardize status capitalization
                    if status.lower() == "off-plan":
                        status = "Off-plan"
                    elif status.lower() == "ready":
                        status = "Ready"
                    elif status.lower() == "not ready":
                        status = "Not Ready"
                    elif status.lower() == "under construction":
                        status = "Under Construction"
                    elif status.lower() == "not rented":
                        status = "Not Rented"

            sDay, sMonth, sYear = ("", "", "")
            if tx_date:
                sDay, sMonth, sYear = parse_date_parts(tx_date)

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
                "Type": "Buy",  # Changed from "Sale" to "Buy"
                "Status": status or "",  # Will contain "Off-plan", "Ready", etc.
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
            i = scan_end
            continue
        i += 1

    df = pd.DataFrame(rows)
    for c in SALES_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[SALES_COLS]
    return df

def parse_rent_text(text):
    """Parse rental records from raw text (string) using sales column format."""
    # Clean input: remove any empty lines and normalize whitespace
    lines = [re.sub(r'\s+', ' ', ln.strip()) for ln in text.splitlines() if ln.strip()]
    rows = []
    
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        # More flexible AED pattern matching to handle various formats
        if (line.strip().upper().startswith("AED") or 
            re.search(r"^(?:Monthly |Annual |Yearly )?(?:Rent|Price)?\s*(?::|-)?\s*AED", line, re.IGNORECASE)):
            # Initialize variables
            price = ""
            start_date = ""
            end_date = ""
            duration = ""
            rental_type = ""  # New variable for New/Renewal status
            specs = ""
            unit = ""
            total_size = ""
            location = ""
            building = ""
            project = ""
            area = ""
            status = ""
            
            # Parse price and both start and end dates
            m = re.search(r"AED\s*([\d,\.]+)(?:\s+)?(?:,?\s*)?(?:(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4})\s*-\s*(\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4}))?", line, re.IGNORECASE)
            if not m:  # Skip if no match found
                i += 1
                continue
            
            price = clean_num(m.group(1)) if m else ""
            start_date = m.group(2).replace(",", "") if (m and m.group(2)) else ""
            end_date = m.group(3).replace(",", "") if (m and m.group(3)) else ""
            
            # Validate start date
            valid_start_date = False
            if start_date:
                for fmt in ["%d %b %Y", "%d %B %Y", "%d %b, %Y", "%d %B, %Y"]:
                    try:
                        datetime.strptime(start_date, fmt)
                        valid_start_date = True
                        break
                    except ValueError:
                        continue
            
            # Validate end date
            valid_end_date = False
            if end_date:
                for fmt in ["%d %b %Y", "%d %B %Y", "%d %b, %Y", "%d %B, %Y"]:
                    try:
                        datetime.strptime(end_date, fmt)
                        valid_end_date = True
                        break
                    except ValueError:
                        continue
            
            # Set dates based on validation
            if not valid_start_date:
                start_date = ""
            if not valid_end_date:
                end_date = ""
            
            # Parse start date into components for sDay, sMonth, sYear
            sDay, sMonth, sYear = parse_date_parts(start_date) if start_date else ("", "", "")
            
            # Look for rental type and duration
            j = i + 1
            if j < n:
                rental_type_match = re.search(r"\b(New|Renewal|Renewed|Transfer)\b", lines[j], re.IGNORECASE)
                if rental_type_match:
                    rental_type = rental_type_match.group(1).strip()
                    # Look for duration in the same line
                    mdur = re.search(r"(\d+)\s*months?", lines[j], re.IGNORECASE)
                    if mdur:
                        duration = mdur.group(1) + " months"
                    j += 1
                # If not found in next line, look in current line
                else:
                    rental_type_match = re.search(r"\b(New|Renewal|Renewed|Transfer)\b", line, re.IGNORECASE)
                    if rental_type_match:
                        rental_type = rental_type_match.group(1).strip()
                    mdur = re.search(r"(\d+)\s*months?", line, re.IGNORECASE)
                    if mdur:
                        duration = mdur.group(1) + " months"

            specs_line = ""
            unit = ""
            total_size = ""
            if j < n:
                specs_line = lines[j]
                msize = re.search(r"([\d,]+)\s*Sqft", specs_line, re.IGNORECASE)
                if msize:
                    total_size = clean_num(msize.group(1))

                munit = re.search(r"No:\s*(.+?)(?:\s*$|\s+(?:Ready|Not\s+rented|Rented))", specs_line, re.IGNORECASE)
                if munit:
                    unit = munit.group(1).strip()

                specs_clean = re.sub(r"[\d,]+\s*Sqft[,]\s", "", specs_line, flags=re.IGNORECASE)
                specs_clean = re.sub(r"No[:\s]*[A-Za-z0-9\.\-]+", "", specs_clean, flags=re.IGNORECASE).strip().strip(",")
                specs = specs_clean
                j += 1
            else:
                specs = ""

            location = ""
            if j < n:
                if ',' in lines[j] or any(k in lines[j].lower() for k in ['arabian','reem','mudon','arabella','wadi','safa','al','park','jumeirah']):
                    location = lines[j]
                    j += 1

            eDay, eMonth, eYear = ("", "", "")
            if start_date:
                eDay, eMonth, eYear = parse_date_parts(start_date)

            price_per_sqft = ""
            try:
                if price and total_size:
                    price_per_sqft = str(round(float(price) / float(total_size)))
            except:
                price_per_sqft = ""

            # Parse location and extract building/project/area if possible
            if location:
                parts = location.split(',')
                if len(parts) >= 3:  # Full format: building, project, area
                    building = parts[0].strip()
                    project = parts[1].strip()
                    area = parts[2].strip()
                elif len(parts) == 2:  # Shorter format: building + area
                    building = parts[0].strip()
                    project = ""  # Keep project empty for single-comma locations
                    area = parts[1].strip()

            # Get start date components
            sDay, sMonth, sYear = parse_date_parts(start_date) if start_date else ("", "", "")
            
            # Get end date components
            eDay, eMonth, eYear = parse_date_parts(end_date) if end_date else ("", "", "")

            # Build row with SALES_COLS format
            row = {
                "Date": start_date or "",  # Start date as main date
                "sDay": sDay,
                "sMonth": sMonth,
                "sYear": sYear,
                "Price": price or "",
                "Type": "Rent",  # Always "Rent" for type
                "Status": rental_type or "",  # New/Renewal/etc. as status
                "Building": building,
                "Project": project,
                "Area": area,
                "Location": location or "",
                "Specs": specs or "",
                "UnitNumber": unit or "",
                "TotalSize": total_size or "",
                "eDay": eDay,  # End date components
                "eMonth": eMonth,
                "eYear": eYear,
                "EndDate": end_date or "",  # Full end date
                "Duration": duration or "",
                "SoldBy": "",  # Keep empty as per requirement
                # "PricePerSqft": price_per_sqft or ""
            }
            rows.append(row)
            i = j
            continue
        i += 1

    df = pd.DataFrame(rows)
    # Ensure all SALES_COLS exist with proper ordering
    for c in SALES_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[SALES_COLS]  # Reorder columns to match SALES_COLS
    return df

def parse_combine_text(text):
    """Parse combined format (tries rental first, then sales as fallback)."""
    print("\nAttempting to parse as rental data first...")
    # Clean the input text by removing any empty lines
    text = "\n".join(line for line in text.splitlines() if line.strip())
    rent_df = parse_rent_text(text)
    if not rent_df.empty and len(rent_df) > 0 and any(rent_df["Location"].notna()):
        print("Successfully parsed as rental data!")
        return rent_df
    
    print("\nNo rental data found, attempting to parse as sales data...")
    sales_df = parse_sales_text(text)
    rows = []
    for _, r in sales_df.iterrows():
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
    return df

class PDFConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF → Excel Converter")
        self.root.geometry("400x300")
        
        # Variables
        self.selected_folder = ""
        
        # Create GUI elements
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill="both", expand=True)
        
        # Folder selection
        ttk.Button(main_frame, text="Select Folder with PDFs", command=self.select_folder, width=30).pack(pady=20)
        
        # Convert button
        ttk.Button(main_frame, text="Convert All PDFs to Excel", command=self.convert_files, width=30).pack(pady=20)
        
        # Status area
        self.status_text = tk.Text(main_frame, height=8, wrap="word")
        self.status_text.pack(fill="both", expand=True, pady=10)
        
    def select_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.selected_folder = folder
            self.log_message(f"Selected folder: {folder}")
            # Count PDF files in folder
            pdf_files = [f for f in os.listdir(folder) if f.lower().endswith('.pdf')]
            self.log_message(f"Found {len(pdf_files)} PDF files")
        
    def log_message(self, message):
        self.status_text.insert("end", message + "\n")
        self.status_text.see("end")
        
    def detect_content_type(self, text):
        """Detect type by analyzing the content pattern"""
        # Look for rental patterns (date ranges and renewal patterns)
        rental_indicators = [
            r"\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4}\s*-\s*\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4}",  # date range
            r"\b(Renewal|Renewed|New Rent)\b",  # rental keywords
            r"AED\s*[\d,]+\s*(?:per\s*month|monthly|annual)",  # rental price indicators
        ]
        
        # Look for sales patterns
        sales_indicators = [
            r"\b(Sold|Sale Price|Transfer)\b",  # sales keywords
            r"(Price|Value)\s*:\s*AED\s*[\d,]+",  # price format
            r"\b(Off-plan|Ready|Not Ready|Under Construction)\b",  # sales status
            r"LTV:\s*\d+%",  # LTV ratio
            r"ReSold\s*\d+\s*Times"  # Resold indicator
        ]
        
        rental_matches = sum(1 for pattern in rental_indicators if re.search(pattern, text, re.IGNORECASE))
        sales_matches = sum(1 for pattern in sales_indicators if re.search(pattern, text, re.IGNORECASE))
        
        # If we find strong rental indicators
        if rental_matches > sales_matches:
            return "Rent"
        # If we find strong sales indicators
        elif sales_matches > rental_matches:
            return "Sales"
        # If text has both patterns or neither pattern clearly
        else:
            # Try parsing as both types and see which gives better results
            sales_df = parse_sales_text(text)
            rent_df = parse_rent_text(text)
            
            # Compare results quality
            sales_quality = len(sales_df) if not sales_df.empty else 0
            rent_quality = len(rent_df) if not rent_df.empty else 0
            
            return "Sales" if sales_quality >= rent_quality else "Rent"
        
    def convert_files(self):
        if not self.selected_folder:
            messagebox.showwarning("No Folder", "Please select a folder first")
            return
        
        # Get all PDF files in the folder
        pdf_files = [f for f in os.listdir(self.selected_folder) if f.lower().endswith('.pdf')]
        if not pdf_files:
            messagebox.showwarning("No Files", "No PDF files found in the selected folder")
            return
        
        # Process each file
        processed_files = []
        for filename in pdf_files:
            file_path = os.path.join(self.selected_folder, filename)
            try:
                with pdfplumber.open(file_path) as pdf:
                    text = "\n".join([p.extract_text() or "" for p in pdf.pages])
                
                # Auto-detect type from content
                file_type = self.detect_content_type(text)
                
                # Try parsing with detected type first
                if file_type == "Sales":
                    df = parse_sales_text(text)
                else:
                    df = parse_rent_text(text)
                
                # If parsing failed (no data), try the other parser
                if df.empty:
                    df = parse_rent_text(text) if file_type == "Sales" else parse_sales_text(text)
                
                # If still empty, try combine parser as last resort
                if df.empty:
                    df = parse_combine_text(text)
                
                # Ensure all columns exist in correct order
                df = df.reindex(columns=SALES_COLS, fill_value="")
                
                # Clean the DataFrame
                df = df.replace(r'^\s*$', '', regex=True)  # Replace empty strings with ''
                df = df.replace(r'\s+', ' ', regex=True)   # Normalize whitespace
                
                # Remove any rows where all important columns are empty
                key_columns = ['Price', 'Location', 'Specs', 'UnitNumber']
                df = df.dropna(subset=key_columns, how='all')
                
                # Generate output filename in the same folder
                base_name = os.path.splitext(filename)[0]
                output_file = os.path.join(self.selected_folder, f"{base_name}.xlsx")
                
                # Save to Excel with AutoFilter
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name='Sheet1')
                    # Get the worksheet
                    worksheet = writer.sheets['Sheet1']
                    # Get the dimensions of the dataframe
                    max_row = len(df) + 1  # +1 for header row
                    max_col = len(df.columns)
                    # Get the last column letter
                    max_col_letter = get_column_letter(max_col)
                    # Add AutoFilter
                    worksheet.auto_filter.ref = f"A1:{max_col_letter}{max_row}"
                    
                    # Format header row
                    for col in range(1, max_col + 1):
                        cell = worksheet.cell(row=1, column=col)
                        cell.font = cell.font.copy(bold=True)  # Make headers bold
                        # Auto-adjust column width based on content
                        column_letter = get_column_letter(col)
                        worksheet.column_dimensions[column_letter].auto_size = True
                    
                processed_files.append(output_file)
                
                # Log the results
                self.log_message(f"Processed {filename} → {len(df)} valid records")
                if len(df) == 0:
                    self.log_message("Warning: No valid records found in this file")
                
            except Exception as e:
                self.log_message(f"Error processing {filename}: {str(e)}")
        
        if processed_files:
            self.log_message(f"\nAll done! Excel files saved in the same folder")
            messagebox.showinfo("Success", f"Converted {len(processed_files)} files")
        else:
            messagebox.showerror("Error", "No files were successfully processed")

if __name__ == "__main__":
    root = tk.Tk()
    app = PDFConverterGUI(root)
    root.mainloop()
