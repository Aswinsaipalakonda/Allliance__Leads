import os
import re
import sys
import pandas as pd
import easyocr
from PIL import Image

def is_label(text):
    text_lower = text.lower()
    labels = [
        "phone number",
        "email address",
        "which course",
        "course are you interested",
        "course applying for",
        "what is your current qualification",
        "current qualification",
        "highest qualification",
        "qualification",
        "street address",
        "address",
        "city",
        "username",
        "lead details",
        "request details",
        "contact info"
    ]
    for label in labels:
        if text_lower == label or text_lower.startswith(label):
            return True
    return False

def extract_rest_of_line(line, line_lower, keywords):
    for kw in keywords:
        if kw in line_lower:
            idx = line_lower.find(kw)
            rest = line[idx + len(kw):].strip()
            rest = re.sub(r'^[?:;\-\s]+', '', rest).strip()
            return rest
    return ""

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
    # Use standard date format MM/DD/YY HH:MM AM/PM (supporting : and .)
    date_pattern = r'\d{2}/\d{2}/\d{2,4}\s+\d{2}[:.]\d{2}\s*(?:AM|PM|am|pm)'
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

    # Clean up name from labels
    if name:
        if is_label(name) or name.lower() in ["call", "email", "stage", "not contacted", ">"]:
            name = ""

    # 2. General field parsing using keyword anchors
    for i, line in enumerate(lines):
        line_lower = line.lower()
        
        # Phone
        if "phone number" in line_lower or line_lower.startswith("phone"):
            val = extract_rest_of_line(line, line_lower, ["phone number", "phone"])
            if val:
                phone = val
            elif i + 1 < len(lines):
                next_line = lines[i + 1]
                if not is_label(next_line):
                    phone = next_line
                
        # Email
        if "email address" in line_lower or line_lower.startswith("email"):
            val = extract_rest_of_line(line, line_lower, ["email address", "email"])
            if val:
                email = val
            elif i + 1 < len(lines):
                next_line = lines[i + 1]
                if not is_label(next_line):
                    email = next_line
                
        # Course Interested In
        if "course applying for" in line_lower or "which course" in line_lower or "course are you interested" in line_lower:
            val = extract_rest_of_line(line, line_lower, ["course applying for", "which course", "course are you interested"])
            if val:
                course = val
            elif i + 1 < len(lines):
                next_line = lines[i + 1]
                if not is_label(next_line):
                    course = next_line
                
        # Current Qualification
        if "what is your current qualification" in line_lower or "current qualification" in line_lower or "highest qualification" in line_lower or line_lower.startswith("qualification"):
            val = extract_rest_of_line(line, line_lower, [
                "what is your current qualification", 
                "current qualification", 
                "highest qualification", 
                "qualification"
            ])
            if val:
                qualification = val
            elif i + 1 < len(lines):
                next_line = lines[i + 1]
                if not is_label(next_line):
                    qualification = next_line
                
        # Street Address / City
        if "street address" in line_lower or ("address" in line_lower and "email" not in line_lower):
            val = extract_rest_of_line(line, line_lower, ["street address", "address"])
            if val:
                address = val
            elif i + 1 < len(lines):
                next_line = lines[i + 1]
                if not is_label(next_line):
                    address = next_line
        elif line_lower == "city" or "city" in line_lower:
            found_city = ""
            if i + 1 < len(lines):
                next_line = lines[i + 1]
                if next_line and not is_label(next_line):
                    found_city = next_line
            if not found_city and i - 1 >= 0:
                prev_line = lines[i - 1]
                if prev_line and not is_label(prev_line) and prev_line != qualification and prev_line != course:
                    found_city = prev_line
            if found_city:
                address = found_city

    # 3. Post-processing and Cleanups
    if phone:
        # Keep only digits and '+'
        phone = re.sub(r'[^\d+]', '', phone).strip()
        # Ensure it has + prefix and single quote for Excel CSV text interpretation
        if not phone.startswith('+'):
            if len(phone) == 10:
                phone = "'+91" + phone
            elif len(phone) == 12 and phone.startswith('91'):
                phone = "'+" + phone
            else:
                phone = "'+" + phone
        else:
            phone = "'" + phone
        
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
    target_folder = sys.argv[1] if len(sys.argv) > 1 else "s1"
    if not os.path.exists(target_folder):
        print(f"Error: Folder '{target_folder}' does not exist.")
        sys.exit(1)
        
    # Get all matching screenshots
    supported_exts = (".png", ".jpg", ".jpeg")
    files = sorted([f for f in os.listdir(target_folder) if f.lower().endswith(supported_exts)])
    total_files = len(files)
    
    if total_files == 0:
        print(f"No screenshots found in '{target_folder}/'.")
        sys.exit(0)
        
    print(f"Processing folder: '{target_folder}'")
    print(f"Found {total_files} screenshots to process.")
    print("Initializing EasyOCR (English)...")
    try:
        reader = easyocr.Reader(['en'])
    except Exception as e:
        print(f"Failed to initialize EasyOCR: {e}")
        sys.exit(1)
        
    data = []
    seen_keys = set()
    failed_count = 0
    success_count = 0
    
    print("\nStarting lead extraction extraction pipeline...\n")
    for idx, file in enumerate(files, 1):
        path = os.path.join(target_folder, file)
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
            
            # De-duplicate
            lead_key = (
                lead_info["Name"].lower() + "_" +
                lead_info["Date_Time"].lower() + "_" +
                lead_info["Phone"].lower() + "_" +
                lead_info["Email"].lower()
            )
            if lead_key in seen_keys:
                print(f"  [SKIPPED] Duplicate lead: {lead_info['Name']} | Phone: {lead_info['Phone']}")
                continue
                
            seen_keys.add(lead_key)
            data.append(lead_info)
            success_count += 1
            print(f"  [SUCCESS] Extracted: {lead_info['Name']} | Phone: {lead_info['Phone']}")
        except Exception as e:
            print(f"  [ERROR] Failed to process '{file}': {e}")
            failed_count += 1
            
    # Save results to CSV
    output_csv = f"{target_folder}_leads.csv"
    if data:
        print(f"\nSaving {len(data)} lead records to '{output_csv}'...")
        try:
            df = pd.DataFrame(data)
            
            # Reorder columns to match requested format exactly
            cols = ["Name", "Date_Time", "Phone", "Email", "Course", "Qualification", "Address"]
            df = df[cols]
            df['Phone'] = df['Phone'].astype(str)
            
            # Export CSV
            df.to_csv(output_csv, index=False, encoding='utf-8-sig')
            df.to_csv("all_leads.csv", index=False, encoding='utf-8-sig')
            print(f"Successfully saved CSV file '{output_csv}'.")
        except PermissionError:
            print("[WARNING] File 's1_leads.csv' is currently open in another program. Saving to fallback file...")
            output_csv = f"{target_folder}_leads_updated.csv"
            df.to_csv(output_csv, index=False, encoding='utf-8-sig')
            print(f"Successfully saved to '{output_csv}'.")
        except Exception as e:
            print(f"[ERROR] Failed to write CSV output file: {e}")
    else:
        print("\nNo leads were successfully extracted. CSV file not created.")
        
    print("\n" + "="*40)
    print("EXTRACTION SUMMARY")
    print("="*40)
    print(f"Total files found:      {total_files}")
    print(f"Total leads extracted:  {success_count}")
    print(f"Total failed images:    {failed_count}")
    print("="*40)

if __name__ == "__main__":
    main()