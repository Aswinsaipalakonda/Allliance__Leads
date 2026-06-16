import os
import re
import sys
import pandas as pd
import easyocr
from PIL import Image

def parse_ocr_text(text):
    """
    Parses fields from raw text blocks extracted by OCR.
    Uses keyword anchors and fallback logic to handle layout variations and noise.
    """
    # Split text into non-empty, stripped lines
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    name = ""
    date_time = ""
    phone = ""
    email = ""
    course = ""
    qualification = ""
    address = ""
    
    # 1. Date Time and Name parsing
    # Use standard date format MM/DD/YY HH:MM AM/PM
    date_pattern = r'\d{2}/\d{2}/\d{2,4}\s+\d{2}:\d{2}\s*(?:AM|PM|am|pm)'
    date_matches = re.findall(date_pattern, text)
    if date_matches:
        date_time = date_matches[0].strip()
        # Find the line containing the date and assume the preceding line is the Name
        for i, line in enumerate(lines):
            if date_time in line:
                if i > 0:
                    name = lines[i - 1]
                    break
                    
    # Fallback to "Lead details" anchor for Name and Date Time
    if not name or not date_time:
        for i, line in enumerate(lines):
            if "lead details" in line.lower():
                if i + 1 < len(lines) and not name:
                    name = lines[i + 1]
                if i + 2 < len(lines) and not date_time:
                    date_time = lines[i + 2]
                break

    # 2. General field parsing using keyword anchors
    for i, line in enumerate(lines):
        line_lower = line.lower()
        
        # Phone
        if "phone number" in line_lower:
            if i + 1 < len(lines):
                val = lines[i + 1]
                if val.lower() not in ["email address", "username", "request details"]:
                    phone = val
                
        # Email
        if "email address" in line_lower:
            if i + 1 < len(lines):
                val = lines[i + 1]
                if val.lower() not in ["request details", "which course"]:
                    email = val
                
        # Course Interested In
        if "which course" in line_lower or "course are you interested" in line_lower:
            if i + 1 < len(lines):
                val = lines[i + 1]
                if val.lower() not in ["what is your current qualification", "qualification"]:
                    course = val
                
        # Current Qualification
        if "what is your current qualification" in line_lower or "current qualification" in line_lower:
            if i + 1 < len(lines):
                val = lines[i + 1]
                if val.lower() not in ["street address", "address"]:
                    qualification = val
                
        # Street Address
        if "street address" in line_lower:
            if i + 1 < len(lines):
                val = lines[i + 1]
                # Address is usually the last field, but let's be safe
                address = val

    # 3. Post-processing and Cleanups
    if name:
        # Avoid garbage names like status bar texts
        if name.lower() in ["lead details", "call", "email", "stage"]:
            name = ""
        
    if phone:
        # Keep only digits, '+' and spaces
        phone = re.sub(r'[^\d+ ]', '', phone).strip()
        
    if email:
        email = email.replace(" ", "")
        # Correct typical OCR typos in domain separator
        email = email.replace(":", ".").replace(";", ".")
        if "@" not in email:
            email = ""

    # Fallback search for Email anywhere in the text if we missed it
    if not email:
        for line in lines:
            if "@" in line:
                cleaned = line.strip().replace(" ", "").replace(":", ".").replace(";", ".")
                if "@" in cleaned:
                    email = cleaned
                    break

    return {
        "Name": name.strip(),
        "Date_Time": date_time.strip(),
        "Phone": phone.strip(),
        "Email": email.strip(),
        "Course": course.strip(),
        "Qualification": qualification.strip(),
        "Address": address.strip()
    }

def main():
    folder = "screenshots"
    if not os.path.exists(folder):
        print(f"Error: Folder '{folder}' does not exist.")
        sys.exit(1)
        
    # Get all matching screenshots
    supported_exts = (".png", ".jpg", ".jpeg")
    files = sorted([f for f in os.listdir(folder) if f.lower().endswith(supported_exts)])
    total_files = len(files)
    
    if total_files == 0:
        print(f"No screenshots found in '{folder}/'.")
        sys.exit(0)
        
    print(f"Found {total_files} screenshots to process.")
    print("Initializing EasyOCR (English)...")
    try:
        reader = easyocr.Reader(['en'])
    except Exception as e:
        print(f"Failed to initialize EasyOCR: {e}")
        sys.exit(1)
        
    data = []
    failed_count = 0
    success_count = 0
    
    print("\nStarting lead extraction extraction pipeline...\n")
    for idx, file in enumerate(files, 1):
        path = os.path.join(folder, file)
        print(f"[{idx}/{total_files}] Processing '{file}'...")
        
        # Verify if image is corrupted
        try:
            with Image.open(path) as img:
                img.verify()
        except Exception as e:
            print(f"  [ERROR] Image '{file}' is corrupt or unreadable: {e}")
            failed_count += 1
            continue
            
        # Run OCR extraction
        try:
            results = reader.readtext(path, detail=0)
            text_block = "\n".join(results)
            
            # Parse lead fields
            lead_info = parse_ocr_text(text_block)
            
            data.append(lead_info)
            success_count += 1
            print(f"  [SUCCESS] Extracted: {lead_info['Name']} | Phone: {lead_info['Phone']}")
        except Exception as e:
            print(f"  [ERROR] Failed to process '{file}': {e}")
            failed_count += 1
            
    # Save results to Excel
    output_file = "all_leads.xlsx"
    if data:
        print(f"\nSaving {len(data)} lead records to '{output_file}'...")
        try:
            df = pd.DataFrame(data)
            
            # Reorder columns to match requested format exactly
            cols = ["Name", "Date_Time", "Phone", "Email", "Course", "Qualification", "Address"]
            df = df[cols]
            
            # Export using openpyxl for clean formatting
            writer = pd.ExcelWriter(output_file, engine='openpyxl')
            df.to_excel(writer, index=False, sheet_name="Leads")
            
            # Auto-adjust column widths
            workbook = writer.book
            worksheet = writer.sheets["Leads"]
            for col in worksheet.columns:
                max_len = 0
                col_letter = col[0].column_letter
                for cell in col:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                worksheet.column_dimensions[col_letter].width = max(max_len + 3, 10)
                
            writer.close()
            print("Successfully saved and formatted Excel sheet.")
        except Exception as e:
            print(f"[ERROR] Failed to write Excel file: {e}")
    else:
        print("\nNo leads were successfully extracted. Excel file not created.")
        
    print("\n" + "="*40)
    print("EXTRACTION SUMMARY")
    print("="*40)
    print(f"Total files found:      {total_files}")
    print(f"Total leads extracted:  {success_count}")
    print(f"Total failed images:    {failed_count}")
    print("="*40)

if __name__ == "__main__":
    main()