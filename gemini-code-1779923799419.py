import fitz  # PyMuPDF
import json
import shutil
import os
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule
from google import genai
from google.genai import types

# Initialize the modern Google GenAI client (USE YOUR REAL SECURE KEY)
client = genai.Client(api_key="YOUR_GOOGLE_API_KEY")

def pdf_to_image_data(pdf_path):
    """Converts the first page of a PDF into raw image bytes for Gemini."""
    doc = fitz.open(pdf_path)
    page = doc.load_page(0) 
    pix = page.get_pixmap(dpi=150)
    img_data = pix.tobytes("png")
    return {
        "mime_type": "image/png",
        "data": img_data
    }

def extract_receipt_data(image_part):
    """Sends the image to Gemini and asks for itemized JSON data with 100% accuracy."""
    prompt = """
    You are an expert bookkeeping assistant. Your job is to extract data from this receipt with 100% accuracy.
    
    Return ONLY valid JSON matching this exact structure:
    {
      "merchant": "string",
      "date": "YYYY-MM-DD",
      "items": [
        {
          "quantity": integer,
          "description": "string",
          "unit_price": float
        }
      ],
      "tax": float,
      "total": float
    }

    CRITICAL RULES:
    1. Read the receipt slowly. Do NOT skip any purchased items.
    2. CONSOLIDATE DUPLICATES: If an item is listed multiple times, combine them into a single item entry with the correct "quantity" and the cost of one item as "unit_price".
    3. Look closely for the "Tax" or "Sales Tax" line item. Return as a float (or 0.0 if none).
    """
    
    # Using the modern flagship model gemini-2.5-flash for speed and structural accuracy
    response = client.models.generate_content(
        model='gemini-2.5-flash',
        contents=[
            types.Part.from_bytes(
                data=image_part["data"],
                mime_type=image_part["mime_type"]
            ),
            prompt
        ],
        config=types.GenerateContentConfig(
            response_mime_type="application/json"
        )
    )
    
    return json.loads(response.text)

def process_receipts_to_excel(base_folder, invoices_folder):
    """Injects dynamic, stretching SUM formulas for foolproof manual editing."""
    
    if not os.path.exists(invoices_folder):
        os.makedirs(invoices_folder)

    for job_folder_name in os.listdir(base_folder):
        job_folder_path = os.path.join(base_folder, job_folder_name)
        
        # --- THE BYPASS LOGIC ---
        # Explicitly skip the "Processed_Receipts" and the new "Unsorted_Receipts" folders
        if os.path.isdir(job_folder_path) and job_folder_name not in ["Processed_Receipts", "Unsorted_Receipts"]:
            
            archive_folder_path = os.path.join(job_folder_path, "Processed_Receipts")
            job_excel_path = os.path.join(invoices_folder, f"{job_folder_name}.xlsx")
            
            if os.path.exists(job_excel_path):
                wb = openpyxl.load_workbook(job_excel_path)
                ws = wb.active
                if ws.max_row > 1 and ws.cell(row=ws.max_row, column=1).value == "TOTAL":
                    ws.delete_rows(ws.max_row)
            else:
                wb = openpyxl.Workbook()
                ws = wb.active
                headers = [
                    "Job ID", "Receipt Date", "Merchant", "Quantity", "Item Description", 
                    "Unit Price", "Calculated Line Total", "Tax Paid", 
                    "Calculated Receipt Total", "Reported Receipt Total", "Source File", "Status"
                ]
                ws.append(headers)
                for cell in ws[1]:
                    cell.font = Font(bold=True)
            
            items_added = False
            
            for filename in os.listdir(job_folder_path):
                if filename.lower().endswith(".pdf"):
                    filepath = os.path.join(job_folder_path, filename)
                    print(f"Reading {filename} for Job: {job_folder_name}...")
                    
                    try:
                        image_part = pdf_to_image_data(filepath)
                        data = extract_receipt_data(image_part)
                        
                        extracted_items = data.get("items", [])
                        if not extracted_items:
                            continue
                            
                        raw_tax = data.get("tax")
                        tax_val = float(raw_tax) if raw_tax is not None else 0.0
                        raw_total = data.get("total")
                        rep_total_val = float(raw_total) if raw_total is not None else 0.0
                        
                        # --- STRETCHING MATH LOGIC ---
                        start_row = ws.max_row + 1
                        end_row = start_row + len(extracted_items) - 1
                        
                        for idx, item in enumerate(extracted_items):
                            row_num = start_row + idx
                            is_first = (idx == 0) 
                            
                            qty = item.get("quantity", 1)
                            unit_price = item.get("unit_price", 0.0)
                            
                            # Live line total
                            line_tot_f = f"=D{row_num}*F{row_num}"
                            
                            if is_first:
                                # Standard SUM range that stretches if rows are inserted
                                calc_tot_f = f"=SUM(G{start_row}:G{end_row}) + H{start_row}"
                                status_f = f'=IF(ABS(I{row_num}-J{row_num})>0.02, "⚠️ REVIEW", "MATCH")'
                                tax_cell = tax_val
                                rep_total_cell = rep_total_val
                            else:
                                calc_tot_f = ""
                                status_f = ""
                                tax_cell = ""
                                rep_total_cell = ""
                                
                            ws.append([
                                job_folder_name,
                                data.get("date"),
                                data.get("merchant"),
                                qty,
                                item.get("description"),
                                unit_price,
                                line_tot_f,        
                                tax_cell,          
                                calc_tot_f,        
                                rep_total_cell,    
                                filename,          
                                status_f           
                            ])
                            items_added = True
                            
                        if not os.path.exists(archive_folder_path):
                            os.makedirs(archive_folder_path)
                        shutil.move(filepath, os.path.join(archive_folder_path, filename))
                        print(f"  -> Successfully archived {filename}")
                        
                    except Exception as e:
                        print(f"  -> Error processing {filename}: {e}")
            
            if items_added:
                gt_row = ws.max_row + 1
                
                ws.append([
                    "TOTAL", "", "", "", "👉 RUNNING TOTALS TO DATE", "",
                    f"=SUM(G2:G{gt_row-1})",
                    f"=SUM(H2:H{gt_row-1})",
                    f"=SUM(I2:I{gt_row-1})",
                    f"=SUM(J2:J{gt_row-1})",
                    "", ""
                ])
                for cell in ws[gt_row]:
                    cell.font = Font(bold=True)
                
                ws.conditional_formatting._cf_rules = {} 
                red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                rule = FormulaRule(formula=['=$L2="⚠️ REVIEW"'], stopIfTrue=True, fill=red_fill)
                ws.conditional_formatting.add(f"A2:L{gt_row}", rule)
                
                wb.save(job_excel_path)
                print(f"-> Updated LIVE formulas in {job_folder_name}.xlsx")

if __name__ == "__main__":
    desktop_path = os.path.expanduser("~/Desktop")
    main_folder = os.path.join(desktop_path, "Receipt_Scanner")
    invoices_folder = os.path.join(desktop_path, "Job_Invoices") 
    unsorted_folder = os.path.join(main_folder, "Unsorted_Receipts")
    
    if not os.path.exists(main_folder):
        os.makedirs(main_folder)
        os.makedirs(unsorted_folder)
        print(f"\nI just created 'Receipt_Scanner' on your Desktop, including an 'Unsorted_Receipts' folder!")
    else:
        # Ensures the Unsorted folder is created even if the main folder already exists
        if not os.path.exists(unsorted_folder):
            os.makedirs(unsorted_folder)
            
        process_receipts_to_excel(main_folder, invoices_folder)
        print("\nAll done! Check the 'Job_Invoices' folder on your Desktop.")