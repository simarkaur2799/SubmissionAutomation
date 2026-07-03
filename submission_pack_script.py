import os
import shutil
import pandas as pd
from PyPDF2 import PdfReader, PdfWriter
from PyPDF2.generic import NameObject, TextStringObject
from datetime import datetime
import random
from openpyxl import load_workbook

# === CONFIGURATION ===

# --- Paths ---
root = "/Users/gurpreetlamsar/Library/CloudStorage/OneDrive-energyefficiencygroup.net/Documents/8. Handover/Script Document Filling"

common_docs_dir = os.path.join(root, "Common Folder")
common_files = [
    "PICI.pdf", "EERF.pdf", "PIPS.pdf", "PRIV.pdf", "Customer Sign Off Form.pdf",
    "Customer Feedback Form.pdf", "Claim Of Compliance PAS 2035.pdf",
    "Complaints procedure.pdf", "Lifestyle Advice and ventilation advice.pdf",
    "PCA & The IAA - Condensation Booklet.pdf"
]

import sys

if len(sys.argv) < 2:
    raise Exception("❌ No Excel file provided. Drag and drop the file onto the app.")

excel_file = sys.argv[1]
print(f"📄 Excel file received via drag-and-drop: {excel_file}")


dest_base = "/Users/gurpreetlamsar/Library/CloudStorage/OneDrive-energyefficiencygroup.net/ECO Process'/ECO 4 Jobs"

# --- Mapping for measure/installer to folder and files ---
MAPPING = {
    # --- EWI ---
    ("Dimitar Yankov", "EWI"): {"src": "EWI", "files": ["External Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Dimitar Yankov - Internal Feedback Form.pdf", "Dimitar Yankov - Method Statement B4.pdf", "EWI PRO Durashield Specification.pdf", "EWI Pro Technical-Maintenance Manual.pdf", "BBA-EPS copy.pdf", "Dimitar_EWI_EOOC.pdf"]},
    ("Rares Matei", "EWI"): {"src": "EWI", "files": ["External Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Petru Rares Matei - Internal Feedback Form.pdf", "Petru Rares Matei - Method Statement B4.pdf", "EWI PRO Durashield Specification.pdf", "EWI Pro Technical-Maintenance Manual.pdf", "BBA-EPS copy.pdf", "Rares_EWI_EOOC.pdf"]},
    ("Sukhwant Bains", "EWI"): {"src": "EWI", "files": ["External Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Sukhwant Bains - Internal Feedback Form.pdf", "Sukhwant Singh - Method Statement B4.pdf", "EWI PRO Durashield Specification.pdf", "EWI Pro Technical-Maintenance Manual.pdf", "BBA-EPS copy.pdf", "Sukhwant_EWI_EOOC.pdf"]},
    ("Valentin Daskalov", "EWI"): {"src": "EWI", "files": ["External Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Valentin Daskalov - Internal Feedback Form.pdf", "Valentin Daskalov - Method Statement B4.pdf", "EWI PRO Durashield Specification.pdf", "EWI Pro Technical-Maintenance Manual.pdf", "BBA-EPS copy.pdf", "Valentin_EWI_EOOC.pdf"]},
    ("Robert Koky", "EWI"): {"src": "EWI", "files": ["External Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Robert Koky  - Method Statement B4.pdf", "Robert Koky - Internal Feedback Form.pdf", "EWI PRO Durashield Specification.pdf", "EWI Pro Technical-Maintenance Manual.pdf", "BBA-EPS copy.pdf", "Robert_EWI_EOOC.pdf"]},
    # --- Boiler ---
    ("Jagjit Basra", "BOILER"): {"src": "Boiler", "files": ["BWOD.pdf", "PIHC.pdf", "Condensing Boiler Pre-Installation Building Inspection 2023.pdf", "Jagjit Basra - Internal Feedback Form.pdf", "Jagjit Basra - Method Statement C1.pdf", "Jagjit_EOOC.pdf"]},
    ("Jaspreet Singh", "BOILER"): {"src": "Boiler", "files": ["BWOD.pdf", "PIHC.pdf", "Condensing Boiler Pre-Installation Building Inspection 2023.pdf", "Jaspreet Singh - Internal Feedback Form.pdf", "Jaspreet Singh - Method Statement C1.pdf", "Jaspreet_EOOC.pdf"]},
    # --- HC/Controls ---
    ("Jagjit Basra", "TRV"): {"src": "HC", "files": ["Heating Controls Pre-Installation Building Inspection 2023.pdf", "Jagjit Basra - Internal Feedback Form.pdf", "Jagjit Basra - Method Statement C5.pdf", "Jagjit_EOOC.pdf", "Plumbright TRV technical data sheet.pdf", "TRV User guide.pdf"]},
    ("Jagjit Basra", "TTZC"): {"src": "HC", "dest": "TTZC", "files": ["Heating Controls Pre-Installation Building Inspection 2023.pdf", "Jagjit Basra - Internal Feedback Form.pdf", "Jagjit Basra - Method Statement TTZC.pdf", "Jagjit_EOOC.pdf", "TTZC User Guide.pdf", "TTZC Radbot 1 Specification.pdf", "PCDB-TTZC.pdf"]},
    ("Jaspreet Singh", "TRV"): {"src": "HC", "files": ["Heating Controls Pre-Installation Building Inspection 2023.pdf", "Jaspreet Singh - Internal Feedback Form.pdf", "Jaspreet Singh - Method Statement C5.pdf", "Jaspreet_EOOC.pdf", "Plumbright TRV technical data sheet.pdf", "TRV User guide.pdf"]},
    ("Jaspreet Singh", "TTZC"): {"src": "HC", "dest": "TTZC", "files": ["Heating Controls Pre-Installation Building Inspection 2023.pdf", "Jaspreet Singh - Internal Feedback Form.pdf", "Jaspreet Singh - Method Statement TTZC.pdf", "Jaspreet_EOOC.pdf", "TTZC User Guide.pdf", "TTZC Radbot 1 Specification.pdf", "PCDB-TTZC.pdf"]},
    ("James Taffinder", "P&RT"): {"src": "HC", "files": ["Heating Controls Pre-Installation Building Inspection 2023.pdf", "James Taffinder - Internal Feedback Form.pdf", "James Taffinder - Method Statement C5.pdf", "James_ELEC_EOOC.pdf", "ESI Esrtp4rf+ Specification.pdf", "ESI esrtp4rf-_user-instructions_web.pdf"]},
    # --- IWI ---
    ("Satnam Singh", "IWI"): {"src": "IWI", "files": ["Internal Wall Insulation Pre-Installation Building Inspection 2023.pdf", "Satnam Singh - Internal Feedback Form.pdf", "Satnam Singh - Method Statement B8.pdf", "Satnam_IWI_EOOC.pdf", "SWIP IWI Specification.pdf", "SWIP-Internal-Wall-Insulation-Aftercare-Content-2023.pdf"]},
    # --- Loft ---
    ("Rajdeep Singh", "LOFT"): {"src": "Loft", "files": ["Loft Insulation Pre-Installation Building Inspection 2023.pdf", "Rajdeep Singh - Internal Feedback Form.pdf", "Rajdeep Singh - Method Statement B9.pdf", "Loft Roll 40 and 44 Datasheet.pdf", "Rajdeep_Loft_EOOC.pdf"]},
}

# === 1. Extract project info from Excel ===
df = pd.read_excel(excel_file, sheet_name="Details", header=None, engine='openpyxl')
property_address = str(df.iloc[9, 2]).strip()
dest_folder = os.path.join(dest_base, property_address, "Submission Pack")
os.makedirs(dest_folder, exist_ok=True)

# --- Copy files ---
general_dest = os.path.join(dest_folder, "General")
os.makedirs(general_dest, exist_ok=True)
for file in ["Trickle Vent Specification copy.pdf", "Greenwood Unit CV2.1 User Guide.pdf"]:
    try: shutil.copy2(os.path.join(root, "General", file), os.path.join(general_dest, file)); print(f"✅ Copied general doc: {file}")
    except FileNotFoundError: print(f"❌ General doc not found: {file} (skipped)")

common_dest = os.path.join(dest_folder, "Common Folder")
os.makedirs(common_dest, exist_ok=True)
for file in common_files:
    try: shutil.copy2(os.path.join(common_docs_dir, file), os.path.join(common_dest, file)); print(f"✅ Copied common doc: {file}")
    except FileNotFoundError: print(f"❌ Common doc not found: {file} (skipped)")

for row in range(23, 30):
    installer, measure = str(df.iloc[row, 1]).strip(), str(df.iloc[row, 2]).strip()
    if installer and measure and (installer, measure.upper()) in MAPPING:
        map_info = MAPPING[(installer, measure.upper())]
        src_folder = os.path.join(root, map_info["src"])
        dest_subfolder = map_info.get("dest", map_info["src"])
        measure_dest_folder = os.path.join(dest_folder, dest_subfolder)
        os.makedirs(measure_dest_folder, exist_ok=True)
        for filename in map_info["files"]:
            try: shutil.copy2(os.path.join(src_folder, filename), os.path.join(measure_dest_folder, filename)); print(f"✅ Copied: {filename} → {measure_dest_folder}")
            except FileNotFoundError: print(f"❌ Not found: {os.path.join(src_folder, filename)}")


# --- Load workbook and get active measures ---
wb = load_workbook(excel_file, keep_vba=True)
def date_to_ddmmyyyy(s):
    s = str(s).strip()
    if not s or s.lower() == 'nan': return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d,%m,%Y"):
        try: return datetime.strptime(s.split()[0], fmt.split()[0]).strftime("%d/%m/%Y")
        except: continue
    return s.split()[0]
measures_block = []
for idx in range(24, 31):
    measure = str(df.iloc[idx, 2]).strip()
    if measure and measure.lower() != 'nan':
        measures_block.append({"measure": measure.upper(), "installer": str(df.iloc[idx, 1]).strip(), "install_date": date_to_ddmmyyyy(df.iloc[idx, 3]), "handover_date": date_to_ddmmyyyy(df.iloc[idx, 4])})
active_measures_in_details = {m["measure"] for m in measures_block}

# --- EXTRA: Copy PIHC.pdf to TTZC if TTZC is in the measures ---
if any(m["measure"].upper() == "TTZC" for m in measures_block):
    ttzc_folder = os.path.join(dest_folder, "TTZC")
    os.makedirs(ttzc_folder, exist_ok=True)
    pihc_path = os.path.join(root, "Boiler", "PIHC.pdf")
    ttzc_dest = os.path.join(ttzc_folder, "PIHC.pdf")
    try:
        shutil.copy2(pihc_path, ttzc_dest)
        print(f"✅ Copied PIHC.pdf to {ttzc_folder}")
    except Exception as e:
        print(f"❌ Could not copy PIHC.pdf to TTZC folder: {e}")

# --- DEDUPLICATED INSTALLER/COMPANY/ADDRESS FOR 'OPERATIVE' TABLE ---
unique_installers = []
unique_company_names = []
unique_addresses = []
seen = set()
for m in measures_block:
    installer = m['installer']
    if installer and installer not in seen:
        unique_installers.append(installer)
        unique_company_names.append("Energy Efficiency Group Limited")
        unique_addresses.append("Loughborough Technology Centre, Unit 29, Epinal Way, Loughborough, Leicestershire, LE11 3GE")
        seen.add(installer)



# --- TAB MARKING SECTION ---

# --- COMMON Folder Tab ---
ws_common = wb["COMMON Folder"]
common_doc_filename_map = {"EERF": "EERF.pdf", "PICI": "PICI.pdf", "PIPS": "PIPS.pdf", "PRIV": "PRIV.pdf", "CUSTOMER SIGN OFF FORM": "Customer Sign Off Form.pdf", "CUSTOMER FEEDBACK FORM": "Customer Feedback Form.pdf", "CLAIM OF COMPLIANCE PAS 2035": "Claim Of Compliance PAS 2035.pdf"}
common_remarks_map = {"EERF": {"rows": [8, 9, 10, 11], "remark_row": 8, "text": "Ticks, URN & Customer Signature Pending"}, "PICI": {"rows": [13, 14, 15, 16, 17], "remark_row": 13, "text": "Ticks, Signatures & Calculations Pending"}, "PIPS": {"rows": [19, 20, 21, 22], "remark_row": 19, "text": "Ticks, Signatures and Floorplan Pending"}, "PRIV": {"rows": range(85, 87)}, "CLAIM OF COMPLIANCE PAS 2035": {"rows": range(88, 89)}, "CUSTOMER FEEDBACK FORM": {"rows": range(90, 91), "remark_row": 90, "text": "Ticks Pending"}, "CUSTOMER SIGN OFF FORM": {"rows": range(92, 93), "remark_row": 92, "text": "Signatures Pending"}}
for short_code, info in common_remarks_map.items():
    if common_doc_filename_map.get(short_code) and os.path.exists(os.path.join(common_dest, common_doc_filename_map[short_code])):
        for row_num in info["rows"]: ws_common[f"C{row_num}"] = "Yes"
        print(f"✅ Marked YES for {short_code} on COMMON tab.")
        if info.get("remark_row") and info.get("text"):
            ws_common[f"D{info['remark_row']}"] = info["text"]; print(f"✍️  Added remark for {short_code}.")

# --- EWI Tab ---
if "EWI" in active_measures_in_details:
    ewi_config = {"External Wall Insulation Pre-Installation Building Inspection 2023.pdf": [7], "EWI PRO Durashield Specification.pdf": [36, 37], "_EWI_EOOC.pdf": [39, 40], " - Method Statement B4.pdf": [46], " - Internal Feedback Form.pdf": [48]}
    ewi_remarks_map = {"External Wall Insulation Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"}, " - Method Statement B4.pdf": {"row": 46, "text": "Signatures Pending"}}
    ws_ewi = wb["EWI"]
    for install in [m for m in measures_block if m['measure'] == 'EWI']:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            dest_folder_path = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(dest_folder_path, file_in_map)):
                    for config_key, rows in ewi_config.items():
                        if file_in_map == config_key:
                            for r in rows: ws_ewi[f"C{r}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} in EWI tab.")
                            if config_key in ewi_remarks_map:
                                ws_ewi[f"D{ewi_remarks_map[config_key]['row']}"] = ewi_remarks_map[config_key]['text']
                                print(f"✍️  Added remark for {file_in_map} in EWI tab.")
                        elif (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for r in rows: ws_ewi[f"C{r}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} (dynamic) in EWI tab.")
                            if config_key in ewi_remarks_map:
                                ws_ewi[f"D{ewi_remarks_map[config_key]['row']}"] = ewi_remarks_map[config_key]['text']
                                print(f"✍️  Added remark for {file_in_map} in EWI tab.")

print("DEBUG: active_measures_in_details =", active_measures_in_details)



# --- LOFT Tab ---
if "LOFT" in active_measures_in_details:
    loft_config = {"Loft Insulation Pre-Installation Building Inspection 2023.pdf": [7], "Loft Roll 40 and 44 Datasheet.pdf": [35, 36], "_Loft_EOOC.pdf": [38], " - Method Statement B9.pdf": [44], " - Internal Feedback Form.pdf": [46]}
    loft_remarks_map = {"Loft Insulation Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"}, " - Method Statement B9.pdf": {"row": 44, "text": "Signatures Pending"}}
    ws_loft = wb["LOFT"]
    for install in [m for m in measures_block if m['measure'] == 'LOFT']:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            measure_dest_folder = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(measure_dest_folder, file_in_map)):
                    for config_key, rows in loft_config.items():
                        if file_in_map == config_key or (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for row_num in rows:
                                ws_loft[f"C{row_num}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} in LOFT tab.")
                            # CORRECTED INDENTATION
                            if config_key in loft_remarks_map:
                                ws_loft[f"D{loft_remarks_map[config_key]['row']}"] = loft_remarks_map[config_key]['text']
                                print(f"✍️  Added remark for {file_in_map} in LOFT tab.")

# --- BOILER Tab ---
if "BOILER" in active_measures_in_details:
    boiler_config = {"BWOD.pdf": [62], "Condensing Boiler Pre-Installation Building Inspection 2023.pdf": [7], "_EOOC.pdf": [53, 54], " - Method Statement C1.pdf": [81], " - Internal Feedback Form.pdf": [83]}
    # --- ADDED COMMA HERE and defined the map ---
    boiler_remarks_map = {
        "Condensing Boiler Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"},
        " - Method Statement C1.pdf": {"row": 81, "text": "Signatures Pending"},
        "BWOD.pdf": {"row": 62, "text": "Fill & Signatures Pending"}
    }
    ws_boiler = wb["BOILER"]
    for install in [m for m in measures_block if m['measure'] == 'BOILER']:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            measure_dest_folder = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(measure_dest_folder, file_in_map)):
                    for config_key, rows in boiler_config.items():
                        if file_in_map == config_key or (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for r in rows: ws_boiler[f"C{r}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} in BOILER tab.")
                            # --- ADDED THIS BLOCK TO WRITE THE REMARKS ---
                            if config_key in boiler_remarks_map:
                                remark_info = boiler_remarks_map[config_key]
                                ws_boiler[f"D{remark_info['row']}"] = remark_info['text']
                                print(f"✍️  Added remark for {file_in_map} in BOILER tab.")

# --- IWI Tab ---
if "IWI" in active_measures_in_details:
    # Restored the 'Aftercare' document to the config to match previous versions
    iwi_config = {
        "Internal Wall Insulation Pre-Installation Building Inspection 2023.pdf": [7],
        "SWIP IWI Specification.pdf": [22, 23],
        "_IWI_EOOC.pdf": [25, 26],
        " - Method Statement B8.pdf": [34],
        " - Internal Feedback Form.pdf": [36]
    }
    # Corrected the remarks map
    iwi_remarks_map = {
        "Internal Wall Insulation Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"},
        " - Method Statement B8.pdf": {"row": 34, "text": "Signatures Pending"} # Corrected row from 81 to 34
    }
    ws_iwi = wb["IWI"]
    for install in [m for m in measures_block if m['measure'] == 'IWI']:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            measure_dest_folder = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(measure_dest_folder, file_in_map)):
                    for config_key, rows in iwi_config.items():
                        if file_in_map == config_key or (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for row_num in rows:
                                ws_iwi[f"C{row_num}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} in IWI tab.")
                            # Added the logic to write the remarks
                            if config_key in iwi_remarks_map:
                                remark_info = iwi_remarks_map[config_key]
                                ws_iwi[f"D{remark_info['row']}"] = remark_info['text']
                                print(f"✍️  Added remark for {file_in_map} in IWI tab.")

# --- TTZC Tab ---
if "TTZC" in active_measures_in_details:
    ttzc_config = {
        "Heating Controls Pre-Installation Building Inspection 2023.pdf": [7],
        "TTZC Radbot 1 Specification.pdf": [40, 41],
        "Jagjit_EOOC.pdf": [43, 44],
        " - Method Statement TTZC.pdf": [59],
        " - Internal Feedback Form.pdf": [61],
        "PCDB-TTZC.pdf": [50, 51]
    }
    # Corrected variable name and added closing brace
    ttzc_remarks_map = {
        "Heating Controls Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"},
        " - Method Statement TTZC.pdf": {"row": 59, "text": "Signatures Pending"}
    }
    ws_ttzc = wb["TTZC"]
    for install in [m for m in measures_block if m['measure'] == 'TTZC']:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            # TTZC has a special destination folder
            measure_dest_folder = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(measure_dest_folder, file_in_map)):
                    for config_key, rows in ttzc_config.items():
                        if file_in_map == config_key or (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for r in rows:
                                ws_ttzc[f"C{r}"] = "Yes"
                            print(f"🟢 Marked YES for {file_in_map} in TTZC tab.")
                            # Added the logic to write the remarks
                            if config_key in ttzc_remarks_map:
                                remark_info = ttzc_remarks_map[config_key]
                                ws_ttzc[f"D{remark_info['row']}"] = remark_info['text']
                                print(f"✍️  Added remark for {file_in_map} in TTZC tab.")

# --- PRT-SMT-TRV Tab ---
if any(m in active_measures_in_details for m in ["P&RT", "TRV"]):
    prt_trv_config = {
        "Heating Controls Pre-Installation Building Inspection 2023.pdf": [7],
        "ESI Esrtp4rf+ Specification.pdf": [42, 43],
        "Plumbright TRV technical data sheet.pdf": [42, 43],
        "_EOOC.pdf": [45, 46],
        "_ELEC_EOOC.pdf": [60],
        " - Method Statement C5.pdf": [62],
        " - Internal Feedback Form.pdf": [64]
    }
    # Corrected variable name and row number
    prt_trv_remarks_map = {
        "Heating Controls Pre-Installation Building Inspection 2023.pdf": {"row": 7, "text": "Signatures Pending"},
        " - Method Statement C5.pdf": {"row": 62, "text": "Signatures Pending"}
    }
    ws_prt = wb["PRT-SMT-TRV"]
    processed_rows = set()
    for install in [m for m in measures_block if m['measure'] in ["P&RT", "TRV"]]:
        if (install['installer'], install['measure']) in MAPPING:
            map_info = MAPPING[(install['installer'], install['measure'])]
            measure_dest_folder = os.path.join(dest_folder, map_info.get("dest", map_info["src"]))
            for file_in_map in map_info["files"]:
                if os.path.exists(os.path.join(measure_dest_folder, file_in_map)):
                    for config_key, rows in prt_trv_config.items():
                        if file_in_map == config_key or (config_key.startswith(("_", " ")) and file_in_map.endswith(config_key)):
                            for row_num in rows:
                                if row_num not in processed_rows:
                                    ws_prt[f"C{row_num}"] = "Yes"
                                    processed_rows.add(row_num)
                            print(f"🟢 Marked YES for {file_in_map} in PRT-SMT-TRV tab.")
                            # Added the logic to write the remarks
                            if config_key in prt_trv_remarks_map:
                                remark_info = prt_trv_remarks_map[config_key]
                                ws_prt[f"D{remark_info['row']}"] = remark_info['text']
                                print(f"✍️  Added remark for {file_in_map} in PRT-SMT-TRV tab.")
# --- TAB HIGHLIGHTING ---
GREEN_COLOR = "FF00FF00"
measure_to_tab_map = {"EWI": "EWI", "LOFT": "LOFT", "BOILER": "BOILER", "IWI": "IWI", "RIRI": "RIRI", "TTZC": "TTZC", "P&RT": "PRT-SMT-TRV", "TRV": "PRT-SMT-TRV"}
highlighted_tabs = set()
for tab_name in ["COMMON Folder", "GENERAL Folder"]:
    if tab_name in wb.sheetnames: wb[tab_name].sheet_properties.tabColor = GREEN_COLOR
for measure in active_measures_in_details:
    tab_to_highlight = measure_to_tab_map.get(measure)
    if tab_to_highlight and tab_to_highlight not in highlighted_tabs:
        if tab_to_highlight in wb.sheetnames:
            wb[tab_to_highlight].sheet_properties.tabColor = GREEN_COLOR; print(f"🎨 Highlighted tab: '{tab_to_highlight}' green.")
            highlighted_tabs.add(tab_to_highlight)

# --- CONSOLIDATED SAVE ---
checklist_filename = os.path.basename(excel_file)
checklist_save_path = os.path.join(dest_folder, checklist_filename)
wb.save(checklist_save_path)
print(f"✅ All Excel checklist updates saved to: {checklist_save_path}")

# === 2. Fill PDFs in the destination folder(s) ===
details = df.iloc[5:22, [1, 2]].dropna()
details.columns = ["Field", "Value"]
data = {str(row["Field"]).strip(): str(row["Value"]).strip() for _, row in details.iterrows()}

# Map D7-D13, E7-E13, F7-F13 to PDF fields roof_section_N, roof_type_N, roof_area_N (N = 1 to 7)
for i in range(7):
    section = str(df.iloc[6 + i, 3]).strip() if not pd.isna(df.iloc[6 + i, 3]) else ""
    roof_type = str(df.iloc[6 + i, 4]).strip() if not pd.isna(df.iloc[6 + i, 4]) else ""
    roof_area = str(df.iloc[6 + i, 5]).strip() if not pd.isna(df.iloc[6 + i, 5]) else ""
    
    # Only fill if at least one cell in this row is filled (optional: fill all, or individually)
    if section or roof_type or roof_area:
        data[f"roof_section_{i+1}"] = section
        data[f"roof_type_{i+1}"] = roof_type
        data[f"roof_area_{i+1}"] = roof_area
    else:
        # Optional: ensure they are blank if you want to clear previous values
        data[f"roof_section_{i+1}"] = ""
        data[f"roof_type_{i+1}"] = ""
        data[f"roof_area_{i+1}"] = ""

# C33 is pre-loft depth (row 32, col 2, zero-indexed)
pre_loft = df.iloc[32, 2] if not pd.isna(df.iloc[32, 2]) else ""
try:
    pre_loft_val = float(pre_loft)
except:
    pre_loft_val = None

for i in range(7):
    roof_type = str(df.iloc[6 + i, 4]).strip().lower() if not pd.isna(df.iloc[6 + i, 4]) else ""
    insulated = str(df.iloc[6 + i, 6]).strip().lower() if not pd.isna(df.iloc[6 + i, 6]) else ""
    roof_area = str(df.iloc[6 + i, 5]).strip() if not pd.isna(df.iloc[6 + i, 5]) else ""

    # Only process if roof is pitched and insulated = Yes
    if "pitched" in roof_type and insulated == "yes" and roof_area and pre_loft_val is not None:
        if pre_loft_val <= 100:
            data[f"roof_{i+1}_le_100"] = roof_area
            data[f"roof_{i+1}_gt_100"] = ""  # ensure this is blank
        elif pre_loft_val > 100:
            data[f"roof_{i+1}_le_100"] = ""
            data[f"roof_{i+1}_gt_100"] = roof_area
    else:
        # If insulated is "no", set both to "0" (string zero)
        if insulated == "no":
            data[f"roof_{i+1}_le_100"] = "0"
        else:
            data[f"roof_{i+1}_le_100"] = ""
            data[f"roof_{i+1}_gt_100"] = ""


# --- Calculate total roof area and sum for <=100 and >100 (for A, B, C fields) ---

def format_decimal(num):
    # Format to 2 decimal places, strip trailing zeros and decimal point if unnecessary
    if num is None or num == "":
        return ""
    try:
        num = float(num)
        s = f"{num:.2f}"
        if '.' in s:
            s = s.rstrip('0').rstrip('.')
        return s
    except Exception:
        return str(num)

total_roof_area = 0
total_le_100 = 0
total_gt_100 = 0

for i in range(7):
    # Get roof_area value
    try:
        roof_area = float(data.get(f"roof_area_{i+1}", "") or 0)
    except Exception:
        roof_area = 0

    total_roof_area += roof_area

    # Check if this area is assigned as <=100 or >100
    try:
        le_100 = float(data.get(f"roof_{i+1}_le_100", "") or 0)
    except Exception:
        le_100 = 0
    total_le_100 += le_100

    try:
        gt_100 = float(data.get(f"roof_{i+1}_gt_100", "") or 0)
    except Exception:
        gt_100 = 0
    total_gt_100 += gt_100

# Map totals to PDF fields (with formatting)
data["A"] = format_decimal(total_roof_area) if total_roof_area != 0 else ""
data["B"] = format_decimal(total_le_100) if total_le_100 != 0 else ""
data["C"] = format_decimal(total_gt_100) if total_gt_100 != 0 else ""

# Calculate percentages
B = total_le_100
C = total_gt_100
A = total_roof_area

# Percentage for B/A (≤100mm POPT)
if A and B:
    pct_le_100 = (B / A) * 100
    data["B_A_percent"] = f"{pct_le_100:.2f}".rstrip("0").rstrip(".")
else:
    data["B_A_percent"] = ""

print(f"DEBUG: B={B}, A={A}, B/A% = {data['B_A_percent']}")

# Percentage for C/A (>100mm POPT)
if A and C:
    pct_gt_100 = (C / A) * 100
    data["C_A_percent"] = f"{pct_gt_100:.2f}".rstrip("0").rstrip(".") + "%"  # or use your PDF field name
else:
    data["C_A_percent"] = ""



for i in range(8):  # 8 rows from D15:D22 etc.
    section = str(df.iloc[14+i, 3]).strip() if not pd.isna(df.iloc[14+i, 3]) else ""
    construction = str(df.iloc[14+i, 4]).strip() if not pd.isna(df.iloc[14+i, 4]) else ""
    wall_area = str(df.iloc[14+i, 5]).strip() if not pd.isna(df.iloc[14+i, 5]) else ""
 

    # Only fill if at least one field in the row is non-blank
    if section or construction or wall_area or insulated:
        data[f"wall_section_{i+1}"] = section
        data[f"wall_construction_{i+1}"] = construction
        data[f"wall_area_{i+1}"] = wall_area
       
    else:
        # Optional: Clear if you want to avoid old values persisting
        data[f"wall_section_{i+1}"] = ""
        data[f"wall_construction_{i+1}"] = ""
        data[f"wall_area_{i+1}"] = ""
# For rows 15-22 (i = 0..7)
for i in range(8):
    insulated = str(df.iloc[14 + i, 6]).strip().lower() if not pd.isna(df.iloc[14 + i, 6]) else ""
    wall_area = str(df.iloc[14 + i, 5]).strip() if not pd.isna(df.iloc[14 + i, 5]) else ""
    if insulated == "yes" and wall_area:
        data[f"wall_insulation_{i+1}"] = wall_area
    elif insulated == "no":
        data[f"wall_insulation_{i+1}"] = "0"
    else:
        data[f"wall_insulation_{i+1}"] = ""

# --- Calculate A: Total wall areas (all wall areas in F15-F22) ---
total_wall_area = 0
for i in range(8):
    val = str(df.iloc[14 + i, 5]).strip() if not pd.isna(df.iloc[14 + i, 5]) else ""
    if val:
        try:
            total_wall_area += float(val)
        except Exception:
            pass

# --- Calculate C: Total of wall_insulation_N (where G is Yes) ---
total_insulated_wall_area = 0
for i in range(8):
    area = data.get(f"wall_insulation_{i+1}", "")
    if area:
        try:
            total_insulated_wall_area += float(area)
        except Exception:
            pass

# --- Format as integer if whole, else 2 decimal places ---
def format_total(val):
    if val == int(val):
        return str(int(val))
    else:
        return f"{val:.2f}"

data["Aewi"] = format_total(total_wall_area)
data["Cewi"] = format_total(total_insulated_wall_area)

# Calculate IWI/EWI POPT percentage (C/A)
try:
    a_ewi = float(data.get("Aewi", "") or 0)
    c_ewi = float(data.get("Cewi", "") or 0)
    if a_ewi > 0 and c_ewi > 0:
        pct = (c_ewi / a_ewi) * 100
        # Show as whole number if integer, else 2 decimal places
        data["ewi_popt"] = f"{pct:.0f}" if pct == int(pct) else f"{pct:.2f}"
    else:
        data["ewi_popt"] = ""
except Exception:
    data["ewi_popt"] = ""

# Get the main construction type from C19 (row 18, col 2, zero-indexed)
main_construction_type = str(df.iloc[18, 2]).strip().lower() if not pd.isna(df.iloc[18, 2]) else ""

# Use ewi_popt (should be set/calculated earlier)
# e.g., ewi_popt = ... # Your logic here

if main_construction_type == "cavity":
    data['total wall area'] = "100"
elif main_construction_type == "solid":
    data['total wall area'] = str(data.get("ewi_popt", ""))
else:
    data['total wall area'] = ""


def format_popt(percent):
    if percent == "":
        return ""
    try:
        pct = float(percent)
    except Exception:
        return ""
    if pct == 0:
        return ""
    if pct >= 67:
        return "Yes"
    # Show as integer if whole, else 2 decimals
    pct_str = f"{pct:.0f}" if pct == int(pct) else f"{pct:.2f}"
    return f"N - ({pct_str})"

# --- EWI/IWI ---
ewi_popt = data.get("ewi_popt", "")
if "EWI" in active_measures_in_details:
    data["POPT_EWI"] = format_popt(ewi_popt)
if "IWI" in active_measures_in_details:
    data["POPT_IWI"] = format_popt(ewi_popt)

# --- LOFT ---
b_a_percent = data.get("B_A_percent", "")
if "LOFT" in active_measures_in_details:
    data["POPT_LOFT"] = format_popt(b_a_percent)

# --- Boiler ---
if "BOILER" in active_measures_in_details:
    data["POPT_Boiler"] = "Yes"

# --- Heating Controls ---
if any(x in active_measures_in_details for x in ["TTZC", "P&RT", "TRVS", "SMARTTHERM"]):
    data["POPT_Hc"] = "Yes"




# --- Room Thermostats (Room Thermostats field in PDF) ---
e37_value = str(df.iloc[36, 4]).strip() if not pd.isna(df.iloc[36, 4]) else ""

if not e37_value:  # If empty
    data["BWOD P&RT"] = "0"
elif e37_value in ["Programmer", "Thermostat", "Programmer and Thermostat", "Smart Thermostat"]:
    data["BWOD P&RT"] = "1"
else:
    data["BWOD P&RT"] = "0"  # Or leave blank if you want nothing written for other cases

# --- Thermostatic Radiator Valves (TRVs field in PDF) ---
e39_value = str(df.iloc[38, 4]).strip() if not pd.isna(df.iloc[38, 4]) else ""
e40_value = str(df.iloc[39, 4]).strip() if not pd.isna(df.iloc[39, 4]) else ""
trvs_value = ""
if e39_value:
    trvs_value = e39_value
elif e40_value:
    trvs_value = e40_value
data["BWOD TRV/TTZC"] = trvs_value



# E37: Post P&RT (Installed), col E = 4, row 36 (0-indexed)
e37_value = str(df.iloc[36, 4]).strip() if not pd.isna(df.iloc[36, 4]) else ""

# Reset all related PDF fields to blank (so they don't persist old values)
data["post_programmers_rt"] = ""
data["post_room_thermostat"] = ""
data["post_smart_thermostat"] = ""

if e37_value:
    if e37_value == "Programmer":
        data["post_programmers_rt"] = "1"
    elif e37_value == "Thermostat":
        data["post_room_thermostat"] = "1"
    elif e37_value == "Programmer and Thermostat":
        data["post_programmers_rt"] = "1"
        data["post_room_thermostat"] = "1"
    elif e37_value == "Smart Thermostat":
        data["post_smart_thermostat"] = "1"
# If blank, all stay blank

# E38: Post Rads
e38_value = str(df.iloc[37, 4]).strip() if not pd.isna(df.iloc[37, 4]) else ""
if e38_value:
    data["post_rads"] = e38_value

# E39: Post TRVs
e39_value = str(df.iloc[38, 4]).strip() if not pd.isna(df.iloc[38, 4]) else ""
if e39_value:
    data["post_trvs"] = e39_value

# E40: Post TTZC
e40_value = str(df.iloc[39, 4]).strip() if not pd.isna(df.iloc[39, 4]) else ""
if e40_value:
    data["post_ttzc"] = e40_value

# Read the relevant cells (convert to string, strip whitespace, check for NaN)
def safe_str(val):
    return "" if pd.isna(val) else str(val).strip()

heating_control = safe_str(df.iloc[36, 2])  # C37
pre_rads = safe_str(df.iloc[37, 2])         # C38
pre_trvs = safe_str(df.iloc[38, 2])         # C39
pre_trails = safe_str(df.iloc[39, 2])       # C40
pre_trail_trvs = safe_str(df.iloc[40, 2])   # C41

# --- Tick heating control checkboxes (only if C37 is filled) ---
data["Room Thermostat"] = "Off"
data["Boiler Programmer"] = "Off"
data["Smart Thermostat"] = "Off"
if heating_control:
    hc = heating_control.lower()
    if hc == "programmer":
        data["Boiler Programmer"] = "Yes"
    elif hc == "thermostat":
        data["Room Thermostat"] = "Yes"
    elif hc == "programmer and thermostat":
        data["Boiler Programmer"] = "Yes"
        data["Room Thermostat"] = "Yes"
    elif hc == "smart thermostat":
        data["Smart Thermostat"] = "Yes"

# --- Fill PIPS fields only if each cell is not blank ---
data["Pre Rads"] = pre_rads if pre_rads else ""
data["Pre TRVs"] = pre_trvs if pre_trvs else ""
data["Pre Trails"] = pre_trails if pre_trails else ""
data["Pre Trail TRVs"] = pre_trail_trvs if pre_trail_trvs else ""

# --- Full set / Not full set logic ---
heating_control = safe_str(df.iloc[36, 2])  # C37
pre_rads = safe_str(df.iloc[37, 2])         # C38
pre_trvs = safe_str(df.iloc[38, 2])         # C39

# Untick both by default
data["Full set"] = "Off"
data["Not full set"] = "Off"

def is_trvs_minus_1(rads, trvs):
    try:
        return int(trvs) == int(rads) - 1
    except:
        return False

# If ANY relevant field is blank, untick both
if not (heating_control and pre_rads and pre_trvs):
    data["Full set"] = "Off"
    data["Not full set"] = "Off"
elif (
    (heating_control.strip().lower() == "programmer and thermostat" and is_trvs_minus_1(pre_rads, pre_trvs))
    or
    (heating_control.strip().lower() == "smart thermostat" and is_trvs_minus_1(pre_rads, pre_trvs))
):
    data["Full set"] = "Yes"
    data["Not full set"] = "Off"
else:
    data["Full set"] = "Off"
    data["Not full set"] = "Yes"



# --- Loft insulation thickness logic (C33 and C34) ---

# Read C33 and C34 from the DataFrame
pre_loft = str(df.iloc[32, 2]).strip()
post_loft = str(df.iloc[33, 2]).strip()

# Fill start/finish depth fields
data['loft pre'] = pre_loft if pre_loft else ""
data['loft post'] = post_loft if post_loft else ""

# Set the tick boxes only if BOTH values are present
if pre_loft and post_loft:
    try:
        pre_val = float(pre_loft)
        post_val = float(post_loft)
        if pre_val <= 100 or post_val <= 100:
            data['less than 100'] = "Yes"
            data['more than 100'] = "Off"
        else:
            data['less than 100'] = "Off"
            data['more than 100'] = "Yes"
    except Exception as e:
        # If can't convert, untick both
        data['less than 100'] = "Off"
        data['more than 100'] = "Off"
else:
    # If either is blank, untick both
    data['less than 100'] = "Off"
    data['more than 100'] = "Off"


# Add these to the PDF field data
address_text = "Loughborough Technology Centre, Unit 29, Epinal Way, Loughborough, Leicestershire, LE11 3GE"
cert_body = "[BAB] OCEI132090"
for i, installer in enumerate(unique_installers):
    data[f"operative{i+1}"] = installer
    data[f"company_{i+1}"] = "Energy Efficiency Group Limited"
    data[f"address{i+1}"] = address_text
    data[f"Certificate Nos_{i+1}"] = cert_body

# --- Q6 Innovation Evidence Logic ---
if "EWI" in active_measures_in_details:
    data["innovation_measures_yes"] = "Yes"
    data["innovation_measures_no"] = "Off"
    data["valid_guarantee_certificate"] = "Yes"
else:
    data["innovation_measures_yes"] = "Off"
    data["innovation_measures_no"] = "Yes"
    data["valid_guarantee_certificate"] = "Off"


if "BOILER" in active_measures_in_details:
    data["Upgrade"] = "Yes"
    data["Not applicable"] = "Off"
    data["boiler annex"] = "C1"   # ← add this line
    print("DEBUG: Should tick Upgrade for Q7")
    print("DEBUG: Set boiler annex to C1")
else:
    data["Upgrade"] = "Off"
    data["Not applicable"] = "Yes"
    data["boiler annex"] = ""     # ← clear or set as needed when not boiler
    print("DEBUG: Should tick N/A for Q7")
    print("DEBUG: Clear boiler annex")

# -- Read from Excel --
brand_and_model = str(df.iloc[35, 2]).strip()  # C36, zero-indexed
model_qualifier = brand_and_model              # or adjust if you split it
fuel_type = "Gas"

# -- Only fill if BOILER present --
if "BOILER" in active_measures_in_details:
    data["Brand and model"] = brand_and_model         # PDF field name
    data["Model qualifier"] = model_qualifier         # PDF field name
    data["Fuel type"] = fuel_type                     # PDF field name
    data["Q4 Non-condensing Yes"] = "Yes"             # Tick Yes (PDF field)
    data["Q4 Non-condensing No"] = "Off"
    data["Steps non-condensing"] = "PCDB"             # PDF field name
    # Add additional fields as needed for Q4b, Q5, Q6


# EWI-specific fields: tick "Solid" and fill thickness if EWI is present
if "EWI" in active_measures_in_details:
    data["solid"] = "Yes"          # Tick the "Solid" checkbox
    data["ewi thickness"] = "100"  # Fill in thickness as 100

# IWI-specific fields: tick "Solid_2" and fill thickness if IWI is present
if "IWI" in active_measures_in_details:
    data["Solid_2"] = "Yes"
    data["iwi thickness"] = "100mm"


# Fill URN field from C13 (Excel row 13, pandas row 12, col 2)
urn_val = df.iloc[12, 2]
if pd.notna(urn_val):
    data["URN"] = str(urn_val).strip()
else:
    data["URN"] = ""


# Add Main Construction Type (from C18) as a field for PDF filling
data["Main Construction Type"] = str(df.iloc[18, 2]).strip()

# --- Auto-tick LA Flex or DWP based on C12 value ---
dwp_flex_value = str(df.iloc[11, 2]).strip().upper()
data["LA Flex"] = "Off"
data["DWP"] = "Off"
if dwp_flex_value == "LA FLEX":
    data["LA Flex"] = "Yes"
elif dwp_flex_value == "DWP":
    data["DWP"] = "Yes"


# --- Auto-tick PDF measure checkboxes based on Excel C23–C29 ---

# Map Excel codes to the PDF checkbox field names (adjust as needed)
MEASURE_CHECKBOX_MAP = {
    "EWI": "External Wall Insulation",
    "IWI": "Internal Wall Insulation",
    "LOFT": "Loft insulation",
    "TTZC": "Time  Temperature Zone",
    "P&RT": "Programmer  room",
    "TRV": "TRVs",
    "COMP": "Weatherload Compensation",
    "BOILER": "Upgrade",   
    "RIRI": "Room in Roof insulation",
    "SMARTTHERM": "Smart thermostat"
}

# First untick all measure checkboxes
for field in MEASURE_CHECKBOX_MAP.values():
    data[field] = "Off"

# Then tick only those that appear in the Excel's C23–C29
for m in measures_block:
    short = m["measure"].upper()
    longname = MEASURE_CHECKBOX_MAP.get(short)
    if longname:
        data[longname] = "Yes"



try:
    epc_score = int(float(str(df.iloc[15, 2]).strip()))  # C15 (row 15, col 3, zero-based)

    # Clear all bands first
    for letter in ["A", "B", "C", "D", "E", "F", "G"]:
        data[f"High {letter}"] = "Off"
        data[f"Low {letter}"] = "Off"

    if epc_score >= 92:
        data["High A"] = "Yes"
    elif 86 <= epc_score <= 91:
        data["High B"] = "Yes"
    elif 81 <= epc_score <= 85:
        data["Low B"] = "Yes"
    elif 75 <= epc_score <= 80:
        data["High C"] = "Yes"
    elif 69 <= epc_score <= 74:
        data["Low C"] = "Yes"
    elif 62 <= epc_score <= 68:
        data["High D"] = "Yes"
    elif 55 <= epc_score <= 61:
        data["Low D"] = "Yes"
    elif 47 <= epc_score <= 54:
        data["High E"] = "Yes"
    elif 39 <= epc_score <= 46:
        data["Low E"] = "Yes"
    elif 30 <= epc_score <= 38:
        data["High F"] = "Yes"
    elif 21 <= epc_score <= 29:
        data["Low F"] = "Yes"
    elif 11 <= epc_score <= 20:
        data["High G"] = "Yes"
    elif 1 <= epc_score <= 10:
        data["Low G"] = "Yes"
except Exception as e:
    print(f"Could not process EPC score from C15: {e}")


# --- Tickboxes from Tenure dropdown in C21 ---
tenure = str(df.iloc[20, 2]).strip().lower()

if tenure == "owner-occupied":
    data["Owner occupier"] = "Yes"
    data["Private tenant"] = "Off"
elif tenure == "private rented":
    data["Owner occupier"] = "Off"
    data["Private tenant"] = "Yes"
else:
    data["Owner occupier"] = "Off"
    data["Private tenant"] = "Off"


# --- Tick floor area checkbox based on C17 value ---
try:
    floor_area_str = str(df.iloc[17, 2]).strip()
    floor_area = float(floor_area_str) if floor_area_str else 0
    if floor_area <= 72:
        data["floor_area_0_72"] = "Yes"
    elif 73 <= floor_area <= 97:
        data["floor_area_73_97"] = "Yes"
    elif 98 <= floor_area <= 199:
        data["floor_area_98_199"] = "Yes"
    else:
        data["floor_area_200+"] = "Yes"
    print(f"🟩 Floor area {floor_area} m² → correct checkbox ticked.")
except Exception as e:
    print(f"⚠️ Could not process floor area from C17: {e}")


if str(df.iloc[5, 2]).strip(): data["Customer Name"] = str(df.iloc[5, 2]).strip()
try: data["Handover Date"] = date_to_ddmmyyyy(df.iloc[24, 4])
except: pass
address_part = data.get("Full Property Address", "") or data.get("Property Address", "")
postcode_part = data.get("Postcode", "")
if address_part and postcode_part: data["Combined Address"] = f"{address_part}, {postcode_part}"
elif address_part: data["Combined Address"] = address_part
data["Installation Measures"] = ", ".join(active_measures_in_details)
for date_field in ["Date of Survey", "Retrofit Design Date"]:
    if date_field in data: data[date_field] = date_to_ddmmyyyy(data[date_field])

measure_map = {m["measure"]: m for m in measures_block}
for m in measures_block: data[m["measure"]] = "Yes"; data[f'{m["measure"]} Installer'] = m["installer"]; data[f'{m["measure"]} Install Date'] = m["install_date"]; data[f'{m["measure"]} Handover Date'] = m["handover_date"]


# --- Add Boiler Installer Name and Accreditation Number for Gas Safe ---

# Find the installer for the BOILER measure
boiler_installer = None
for row in measures_block:
    if row["measure"].strip().upper() == "BOILER":
        boiler_installer = row["installer"].strip()
        break

# --- Set installer name and accreditation number for Boiler or TTZC ---
selected_installer = None

for m in measures_block:
    if m["measure"].strip().upper() in ("BOILER", "TTZC"):
        selected_installer = m["installer"].strip()
        break
    
boiler_product_details = str(df.iloc[35, 4]).strip()
boiler_serial_number = str(df.iloc[40, 4]).strip()

if selected_installer:
    data["operative_name"] = selected_installer
    if "jagjit basra" in selected_installer.lower():
        data["accreditation_number"] = "5788194"
    elif "jaspreet singh" in selected_installer.lower():
        data["accreditation_number"] = "5788193"
    else:
        data["accreditation_number"] = ""
        
# --- Add Boiler product details if relevant ---
if "BOILER" in active_measures_in_details and boiler_product_details:
    data["Boiler product details"] = boiler_product_details  # Use correct PDF field name here

if "BOILER" in active_measures_in_details and boiler_serial_number:
    data["Boiler serial number"] = boiler_serial_number  # PDF field name

   
hc_measures = [m for m in ["P&RT", "TRV", "TTZC"] if m in measure_map]
if hc_measures:
    hc_m = measure_map[hc_measures[0]]
    data["HC"] = "Yes"; data["HC Installer"] = hc_m["installer"]; data["HC Install Date"] = hc_m["install_date"]; data["HC Handover Date"] = hc_m["handover_date"]
measures_list = list(measures_block)
for i in range(9):
    data[f"Measure{i+1}"] = measures_list[i]["measure"] if i < len(measures_list) else ""
    data[f"Installer{i+1}"] = measures_list[i]["installer"] if i < len(measures_list) else ""
    data[f"cert_body_{i+1}"] = "[BAB] OCEI132090" if i < len(measures_list) else ""




MEASURE_DETAILS_MAP = {"EWI": "EWI Pro \nDurashield Pro \nEPS EWI System\n(BBA 18/5503)", "LOFT": "Knauf Loft Roll\n44 Loft Insulation\nBSEN 13501-1", "IWI": "SWIP Solid Wall Internal Wall Insulation System\nBBA 18/5506\nSWIP IWI1405/21", "RIRI": "SWIP Room in Roof Insulation System\nBBA 18/5506\nSWIP RIR1405/22", "P&RT": "ESI ESRTP4RF+ Programmable room thermostat", "TRV": "Plumbright Angled\nThermostatic Radiator\nValves", "TTZC": "Radbot 1 SCV100 ErP\nClass VIII."}
hc_details = [MEASURE_DETAILS_MAP.get(k, k) for k in hc_measures]
if hc_details: data["HC Details"] = "\n\n".join(hc_details)
for key, detail_text in MEASURE_DETAILS_MAP.items():
    if key in measure_map: data[f"{key} Details"] = detail_text

INSTALLER_FEEDBACK_CHOICES = ["Installation was carried out efficiently and to a high standard.", "The project finished ahead of schedule with no issues reported.", "The customer was pleased with both the installation and communication.", "Site was left clean and tidy after works were completed.", "Teamwork was excellent throughout the job."]
RC_FEEDBACK_CHOICES = ["Quality checks confirm all work meets required standards.", "No further action required; installation delivered as expected.", "Positive feedback received—thank you for your professionalism.", "All documentation and compliance checks completed successfully.", "Pleased to see strong collaboration and clear communication on this project."]
CUSTOMER_FEEDBACK_CHOICES = ["Great experience—everything was explained and the team were very professional.", "Installers arrived on time and the work was done quickly with no mess.", "Happy with the finished results; would recommend to others.", "Clear communication throughout the process. Very satisfied."]

# --- CORRECTED PDF FILLING FUNCTION ---
def fill_pdf(input_pdf, output_pdf, data):
    reader = PdfReader(input_pdf)
    writer = PdfWriter()
    fields_filled = set()
    for i, page in enumerate(reader.pages):
        if "/Annots" in page:
            for annot in page["/Annots"]:
                obj = annot.get_object()
                if obj.get("/T"):
                    field_name = obj.get("/T").strip()
                    base_field_name = field_name.split('#')[0].strip().lower()
                    value_to_fill = None

                    # Direct match from data dictionary
                    for data_key, data_value in data.items():
                        if data_key.lower() == base_field_name:
                            value_to_fill = data_value
                            break

                    # Random feedback fields
                    if "installer feedback" in base_field_name:
                        value_to_fill = random.choice(INSTALLER_FEEDBACK_CHOICES)
                    elif "rc feedback" in base_field_name:
                        value_to_fill = random.choice(RC_FEEDBACK_CHOICES)
                    elif "customer feedback" in base_field_name:
                        value_to_fill = random.choice(CUSTOMER_FEEDBACK_CHOICES)

                    if value_to_fill is not None:
                        if value_to_fill == "Yes":
                            obj.update({
                                NameObject("/V"): NameObject("/Yes"),
                                NameObject("/AS"): NameObject("/Yes")
                            })
                        elif value_to_fill == "Off":
                            obj.update({
                                NameObject("/V"): NameObject("/Off"),
                                NameObject("/AS"): NameObject("/Off")
                            })
                        else:
                            obj.update({
                                NameObject("/V"): TextStringObject(value_to_fill)
                            })
                        fields_filled.add(field_name)



    # Add all pages to the writer
    for page in reader.pages:
        writer.add_page(page)

    # Write the output file
    with open(output_pdf, "wb") as f:
        writer.write(f)

    return fields_filled


for subdir, _, files in os.walk(dest_folder):
    for file in files:
        if file.lower().endswith(".pdf"):
            in_pdf = os.path.join(subdir, file)
            fields_done = fill_pdf(in_pdf, in_pdf, data)
            if fields_done: print(f"✅ Filled: {in_pdf} ({len(fields_done)} fields)")

print("\n🎉 Submission pack creation and PDF filling complete.")
