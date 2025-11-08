import csv
import sys
from copy import copy
import openpyxl
from openpyxl.styles import Font
from datetime import datetime
from openpyxl.utils import get_column_letter, column_index_from_string
import re
import requests
import time

def create_budget_weekend_workbook(template_path, csv_path, start_row, end_row=None, name=None):
    csv_path = convert_data_encoding(csv_path)
    wb = openpyxl.Workbook()
    print("✅ -- Workbook created. --")
    if end_row is None:
        end_row = start_row
    for row_num in range(start_row, end_row + 1):
        header, row = create_data_list(csv_path, row_num)
        create_budget_weekend_sheet(wb, header, row, template_path)

    date_str = datetime.now().strftime("%Y-%m-%d")
    if name is not None:
        wb.save(f"{name}.xlsx")
    else:
        wb.save(f"CAP_Workbook_{date_str}.xlsx")


def convert_data_encoding(csv_path):
    with open(csv_path, encoding='latin1') as fin, open('BudgetsData_utf8.csv', 'w', encoding='utf-8', newline='') as fout:
        for line in fin:
            fout.write(line)

    print(f"------------------------ NEW WORKBOOK ------------------------")
    print("✅ -- Budgets Data (ugly) converted to UTF-8 (pretty). --")
    return 'BudgetsData_utf8.csv'


def create_data_list(csv_path, row_num):
    with open(csv_path, newline='', encoding='utf-8') as f:
        reader = csv.reader(f)
        all_rows = list(reader)
    if row_num < 1 or row_num > len(all_rows):
        raise ValueError('Row number out of range')
    header_row = all_rows[2]  # Assuming the third row (index 2) is the header
    data_row = all_rows[row_num - 1]  # row_num is 1-based
    print(f"------------------------ NEW SHEET ------------------------")
    print(f"✅ -- Data processed for row: {row_num} --")
    return header_row, data_row


def create_budget_weekend_sheet(wb, header, row, template_path):
    org_nickname = re.sub(r'[\\/*?:\[\]]', '', row[12].strip().replace(" ", "_"))
    sheet_name = org_nickname[:31]
    ws = wb.create_sheet(title=sheet_name)
    copy_template_to_sheet(wb, ws, template_path)
    print(f"✅ -- Capsheet Created for: {org_nickname} --")

    # Get budget_item1, budget_item2, budget_item3 by header index
    try:
        budget_item1 = row[23]
        budget_item2 = row[174]
        budget_item3 = row[275]
    except ValueError:
        print("Header not found for budget items.")
        budget_item1 = budget_item2 = budget_item3 = None

    fill_header(ws, row)

    # Map funding type to fill function
    funding_type_to_func = {
        "Organizational Maintenance": fill_organizational_maintenance,
        "Stand Alone Program": fill_program1,
        "Series Program": fill_series_program,
        "Trip: Conference or Team Competition": fill_conference_team_competition,
        "Trip: NOT a Conference or Team Competition": fill_other_trip,
        "Trip:  NOT a Conference or Team Competition": fill_other_trip,
        "Series Trip: Conference or Team Competition": fill_conference_team_competition, 
        "Series Trip: NOT a Conference or Team Competition": fill_other_trip,
        "Series Trip:  NOT a Conference or Team Competition": fill_other_trip,
        "Publication": fill_publication,
    }

    # Helper to call the right function for each budget event
    def handle_budget_event(budget_type, budget_num):
        print(f"----> Budget Event: {budget_type} (Item {budget_num})")
        func = funding_type_to_func.get(budget_type)
        if func:
            func(ws, row, budget_num)
        else:
            print(f"⚠️ No fill function mapped for: {budget_type}")

    fill_organizational_maintenance(ws, row, 1)

    if budget_item1 and budget_item1 not in ("...", "N/A", 'n/a', 'N/a', 'na', 'NA', 'None', 'none', '', ' ', None):
        handle_budget_event(budget_item1, 1)
    if budget_item2 and budget_item2 not in ("...", "N/A", 'n/a', 'N/a', 'na', 'NA', 'None', 'none', '', ' ', None):
        handle_budget_event(budget_item2, 2)
    if budget_item3 and budget_item3 not in ("...", "N/A", 'n/a', 'N/a', 'na', 'NA', 'None', 'none', '', ' ', None):
        handle_budget_event(budget_item3, 3)

    fill_footer(ws, row)
    print(f"✅ -- Data inputted. --")


def copy_template_to_sheet(wb, ws, template_path):
    template_wb = openpyxl.load_workbook(template_path)
    # Use the "capsheet" sheet from the template workbook
    template_ws = template_wb["capsheet"]

    # Copy all cells, including formatting, from template_ws to ws
    for row_idx, row in enumerate(template_ws.iter_rows(), 1):
        for col_idx, cell in enumerate(row, 1):
            new_cell = ws.cell(row=row_idx, column=col_idx, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.border = copy(cell.border)
                new_cell.fill = copy(cell.fill)
                new_cell.number_format = copy(cell.number_format)
                new_cell.protection = copy(cell.protection)
                new_cell.alignment = copy(cell.alignment)
    # Copy column widths
    for col_letter, col_dim in template_ws.column_dimensions.items():
        ws.column_dimensions[col_letter].width = col_dim.width
    # Copy row heights
    for row_num, row_dim in template_ws.row_dimensions.items():
        ws.row_dimensions[row_num].height = row_dim.height

# Done
def fill_header(ws, row):
    # Organization Name
    ws["A1"] = "Organization Name: " + (row[12])
    ws["A1"].font = Font(bold=True, size=16)

    # Organization Description
    ws["B1"] = row[14]

    # Submitted by Info
    ws["C1"] = "Submitted by: " + (row[15]) + " | Email: " + (row[17]) + " | Phone: " + str(row[18]) + " | Position: " + (row[16])
    ws["C1"].font = Font(bold=True)

    # SABO Number
    ws["K1"] = "SABO: " + str(row[13].strip().replace(" ", "").replace("-", "").replace("#", ""))
    ws["K1"].font = Font(bold=True, size=16)

# Done
def fill_program1(ws, data, budget_num):
    if budget_num == 1:
        print("----> First Budget Event: Standalone Program")

        # Program Info Header
        ws["A2"] = f"Program 1 Name: {str(data[74]).strip()}"
        ws["A2"].font = Font(bold=True)
        ws["A3"] = f"Event Description: {str(data[75]).strip()}"
        ws["B3"] = f"Date: {str(data[76]).strip()}"
        ws["C3"] = f"Attendance: {str(data[77]).strip()}"
        ws["D3"] = f"Location: {str(data[79]).strip()}"
        ws["E3"] = f"Admission Fee: {str(data[80]).strip()}"

        # Room Rental and Equipment
        try:
            ws["B5"] = float(data[82].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B5"] = data[82]
        ws["C5"] = data[83]

        # Advertising
        try:
            ws["B6"] = float(data[84].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B6"] = data[84]
        ws["C6"] = data[85]

        # Food
        try:
            ws["B7"] = float(data[86].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B7"] = data[86]
        ws["C7"] = data[87]

        # Supplies + Duplications
        try:
            ws["B8"] = float(data[88].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B8"] = data[88]
        ws["C8"] = data[89]

        # Contracts
        contract_indices = [91, 92, 93, 94, 95, 96, 97]
        contracts = [data[i] for i in contract_indices]
        contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
        if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
            ws["C9"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[98]
            ws["B9"] = data[90]

        # Other
        try:
            ws["B17"] = float(data[99].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError): 
            ws["B17"] = data[99]
        ws["C17"] = data[100]

    else:
        fill_program2(ws, data, budget_num)
    pass

# Done
def fill_program2(ws, data, budget_num):
    if budget_num == 2:
        print("----> Second Budget Event: Standalone Program")

        # Program Info Header
        ws["G2"] = f"Program 2 Name: {str(data[175]).strip()}"
        ws["G2"].font = Font(bold=True)
        ws["G3"] = f"Event Description: {str(data[176]).strip()}"
        ws["H3"] = f"Date: {str(data[177]).strip()}"
        ws["I3"] = f"Attendance: {str(data[178]).strip()}"
        ws["J3"] = f"Location: {str(data[180]).strip()}"
        ws["K3"] = f"Admission Fee: {str(data[181]).strip()}"

        # Room Rental and Equipment
        try:
            ws["H5"] = float(data[183].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H5"] = data[183]
        ws["I5"] = data[184]

        # Advertising
        try:
            ws["H6"] = float(data[185].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H6"] = data[185]
        ws["I6"] = data[186]

        # Food
        try:
            ws["H7"] = float(data[187].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H7"] = data[187]
        ws["I7"] = data[188]

        # Supplies + Duplications
        try:
            ws["H8"] = float(data[189].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H8"] = data[189]
        ws["I8"] = data[190]

        # Contracts
        contract_indices = [192, 193, 194, 195, 196, 197, 198]
        contracts = [data[i] for i in contract_indices]
        contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
        if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
            ws["I9"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[199]
            ws["H9"] = data[191]

        # Other
        try:
            ws["H17"] = float(data[200].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError): 
            ws["H17"] = data[200]
        ws["I17"] = data[201]

    else:
        fill_program3(ws, data, budget_num)
    pass

# Done
def fill_program3(ws, data, budget_num):
    if budget_num == 3:
        print("----> Third Budget Event: Standalone Program")

        section_to_fill = None

        # Check if sections are already filled (will have content after the colon)
        program1_filled = ws["A2"].value and ws["A2"].value.strip() != "Program 1 Name:"
        program2_filled = ws["G2"].value and ws["G2"].value.strip() != "Program 2 Name:"

        if not program1_filled:
            section_to_fill = 1
        elif not program2_filled:
            section_to_fill = 2
        else:
            print("⚠️ Both Standalone Program Sections already filled.")
            return
        
        if section_to_fill == 1:
            print("--------> Filling First Standalone Program Section")
            # Program Info Header
            ws["A2"] = f"Program 1 Name: {str(data[276]).strip()}"
            ws["A2"].font = Font(bold=True)
            ws["A3"] = f"Event Description: {str(data[277]).strip()}"
            ws["B3"] = f"Date: {str(data[278]).strip()}"
            ws["C3"] = f"Attendance: {str(data[279]).strip()}"
            ws["D3"] = f"Location: {str(data[282]).strip()}"
            ws["E3"] = f"Admission Fee: {str(data[283]).strip()}"

            # Room Rental and Equipment
            try:
                ws["B5"] = float(data[285].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B5"] = data[285]
            ws["C5"] = data[286]

            # Advertising
            try:
                ws["B6"] = float(data[287].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B6"] = data[287]
            ws["C6"] = data[288]

            # Food
            try:
                ws["B7"] = float(data[289].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B7"] = data[289]
            ws["C7"] = data[290]

            # Supplies + Duplications
            try:
                ws["B8"] = float(data[291].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B8"] = data[291]
            ws["C8"] = data[292]

            # Contracts
            contract_indices = [294, 295, 296, 297, 298, 299, 300]
            contracts = [data[i] for i in contract_indices]
            contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
            if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
                ws["C9"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[301]
                ws["B9"] = data[293]

            # Other
            try:
                ws["B17"] = float(data[302].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError): 
                ws["B17"] = data[302]
            ws["C17"] = data[303]

        else:  # section_to_fill == 2
            print("--------> Filling Second Standalone Program Section")

            # Program Info Header
            ws["G2"] = f"Program 2 Name: {str(data[276]).strip()}"
            ws["G2"].font = Font(bold=True)
            ws["G3"] = f"Event Description: {str(data[277]).strip()}"
            ws["H3"] = f"Date: {str(data[278]).strip()}"
            ws["I3"] = f"Attendance: {str(data[279]).strip()}"
            ws["J3"] = f"Location: {str(data[282]).strip()}"
            ws["K3"] = f"Admission Fee: {str(data[283]).strip()}"

            # Room Rental and Equipment
            try:
                ws["H5"] = float(data[285].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H5"] = data[285]
            ws["I5"] = data[286]

            # Advertising
            try:
                ws["H6"] = float(data[287].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H6"] = data[287]
            ws["I6"] = data[288]

            # Food
            try:
                ws["H7"] = float(data[289].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H7"] = data[289]
            ws["I7"] = data[290]

            # Supplies + Duplications
            try:
                ws["H8"] = float(data[291].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H8"] = data[291]
            ws["I8"] = data[292]

            # Contracts
            contract_indices = [294, 295, 296, 297, 298, 299, 300]
            contracts = [data[i] for i in contract_indices]
            contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
            if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
                ws["I9"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[301]
                ws["H9"] = data[293]

            # Other
            try:
                ws["H17"] = float(data[302].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError): 
                ws["H17"] = data[302]
            ws["I17"] = data[303]

# Done
def fill_organizational_maintenance(ws, data, budget_num):
    if budget_num == 1:
        print("----> Budget Event: Organizational Maintenance")

        # Room Rental and Equipment + Storage
        try:
            ws["B24"] = float(data[27].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B24"] = data[27]
        ws["C24"] = data[28]

        # Office Supplies
        try:
            ws["B25"] = float(data[29].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B25"] = data[29]
        ws["C25"] = data[30]

        # Advertising
        try:
            ws["B26"] = float(data[31].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B26"] = data[31]
        ws["C26"] = data[32]

        # Food for General Meetings
        try:
            ws["B27"] = float(data[33].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B27"] = data[33]
        ws["C27"] = data[34]

        # Promotional Giveaways
        try:
            ws["B28"] = float(data[35].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B28"] = data[35]
        ws["C28"] = data[36]

        # Software
        try:
            ws["B30"] = float(data[37].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B30"] = data[37]
        ws["C30"] = data[38]

        # Duplications
        try:
            ws["B31"] = float(data[39].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B31"] = data[39]
        ws["C31"] = data[40]

        # Phone Charges (Film Processing)
        try:
            ws["B32"] = float(data[41].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B32"] = data[41]
        ws["C32"] = data[42]

        # Uniforms/Costumes
        try:
            ws["B33"] = float(data[43].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B33"] = data[43]
        ws["C33"] = data[44]

        # Other
        try:
            ws["B35"] = float(data[45].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["B35"] = data[45]
        ws["C35"] = data[46]

# Done
def fill_series_program(ws, data, budget_num):
    if budget_num == 1:
        print("----> First Budget Event: Series Program")

        # Program Info Header
        ws["G21"] = "Series Program Name: " + str(data[103]).strip()
        ws["J21"] = "Location(s): " + str(data[109]).strip()
        ws["K21"] = "Admissions Fee: " + str(data[110]).strip()
        ws["L21"] = "Installments: " + str(data[105]).strip()
        ws["G22"] = "Description: " + str(data[104]).strip()
        ws["K22"] = "Attendance: " + str(data[107]).strip()
        ws["L22"] = "Dates: " + str(data[106]).strip()

        # Room Rental and Equipment
        try:
            ws["H24"] = float(data[112].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H24"] = data[112]
        ws["I24"] = data[113]

        # Advertising
        try:
            ws["H25"] = float(data[114].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H25"] = data[114]
        ws["I25"] = data[115]

        # Food
        try:
            ws["H26"] = float(data[116].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H26"] = data[116]
        ws["I26"] = data[117]

        # Supplies + Duplications
        try:
            ws["H27"] = float(data[118].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H27"] = data[118]
        ws["I27"] = data[119]

        # Contracts
        contract_indices = [121, 122, 123, 124, 125, 126, 127]
        contracts = [data[i] for i in contract_indices]
        contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
        if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
            ws["I28"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[128]
            ws["H28"] = data[120]

        # Other
        try:
            ws["H32"] = float(data[129].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H32"] = data[129]
        ws["I32"] = data[130]

    elif budget_num == 2:
        print("----> Second Budget Event: Series Program")

        # Program Info Header
        ws["G21"] = "Series Program Name: " + str(data[204]).strip()
        ws["J21"] = "Location: " + str(data[210]).strip()
        ws["K21"] = "Admissions Fee: " + str(data[211]).strip()
        ws["L21"] = "Installments: " + str(data[206]).strip()
        ws["G22"] = "Description: " + str(data[205]).strip()
        ws["K22"] = "Attendance: " + str(data[208]).strip()
        ws["L22"] = "Dates: " + str(data[207]).strip()

        # Room Rental and Equipment
        try:
            ws["H24"] = float(data[213].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H24"] = data[213]
        ws["I24"] = data[214]

        # Advertising
        try:
            ws["H25"] = float(data[215].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H25"] = data[215]
        ws["I25"] = data[216]

        # Food
        try:
            ws["H26"] = float(data[217].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H26"] = data[217]
        ws["I26"] = data[218]

        # Supplies + Duplications
        try:
            ws["H27"] = float(data[219].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H27"] = data[219]
        ws["I27"] = data[220]

        # Contracts
        contract_indices = [222, 223, 224, 225, 226, 227, 228]
        contracts = [data[i] for i in contract_indices]
        contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
        if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
            ws["I28"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[229]
            ws["H28"] = data[221]

        # Other
        try:
            ws["H32"] = float(data[230].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H32"] = data[230]
        ws["I32"] = data[231]
    else:
        print("----> Third Budget Event: Series Program")

        # Program Info Header
        ws["G21"] = "Series Program Name: " + str(data[306]).strip()
        ws["J21"] = "Location: " + str(data[313]).strip()
        ws["K21"] = "Admissions Fee: " + str(data[314]).strip()
        ws["L21"] = "Installments: " + str(data[308]).strip()
        ws["G22"] = "Description: " + str(data[307]).strip()
        ws["K22"] = "Attendance: " + str(data[310]).strip()
        ws["L22"] = "Dates: " + str(data[309]).strip()

        # Room Rental and Equipment
        try:
            ws["H24"] = float(data[316].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H24"] = data[316]
        ws["I24"] = data[317]

        # Advertising
        try:
            ws["H25"] = float(data[318].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H25"] = data[318]
        ws["I25"] = data[319]

        # Food
        try:
            ws["H26"] = float(data[320].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H26"] = data[320]
        ws["I26"] = data[321]

        # Supplies + Duplications
        try:
            ws["H27"] = float(data[322].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H27"] = data[322]
        ws["I27"] = data[323]

        # Contracts
        contract_indices = [325, 326, 327, 328, 329, 330, 331]
        contracts = [data[i] for i in contract_indices]
        contracts_needed = ", ".join(str(c) for c in contracts if str(c).strip())
        if contracts_needed != "None" and contracts_needed != "" and contracts_needed is not None:
            ws["I28"] = "(Types of Contracts: " + contracts_needed + ")" + " Description: " + data[332]
            ws["H28"] = data[324]

        # Other
        try:
            ws["H32"] = float(data[333].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H32"] = data[333]
        ws["I32"] = data[334]

# Done
def fill_publication(ws, data, budget_num):
    if budget_num != 1:
        print("ERROR: fill_publication called for budget_num other than 1")
        return
    
    # General Publication Info

    # Publication Section Header
    ws["A38"] = f"Media Publication ({data[50]})"
    ws["A38"].font = Font(bold=True)

    # Publication Name
    ws["A39"] = f"Publication Name: {data[48]}"
    ws["A39"].font = Font(bold=True)

    # Publication Type
    ws["F39"] = data[50]
    ws["F39"].font = Font(bold=True)

    # Description
    ws["A40"] = f"Description: {data[49]}"
    ws["A40"].font = Font(bold=True)

    # NEWSPAPER
    if data[50].strip().lower() == "newspaper":
        print("----> First Budget Event: Publication: Newspaper")

        # Number of Issues
        try:
            ws["B42"] = int(data[52].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B42"] = data[52]

        # Number of Copies per Issue
        try:
            ws["B43"] = int(data[53].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B43"] = data[53]

        # Number of Pages per Issues
        try:
            ws["B44"] = int(data[54].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B44"] = data[54]

        # Cost per Page
        ws["C43"] = f"Cost per page: {data[55]}"

        # Cost per Issue
        ws["C44"] = f"Cost per issue: {data[56]}"

        # Total Printing Costs
        try:
            ws["B45"] = int(data[57].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B45"] = data[57]

        # Total Delivery Costs
        try:
            ws["B46"] = int(data[58].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B46"] = data[58]

    # JOURNAL or MAGAZINE
    elif data[50].strip().lower() == "journal" or data[50].strip().lower() == "magazine":

        print("----> First Budget Event: Publication: Journal/Magazine")

        # Number of Issues
        try:
            ws["B42"] = int(data[60].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B42"] = data[60]

        # Number of Copies per Issue
        try:
            ws["B43"] = int(data[61].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B43"] = data[61]

        # Number of Pages per Issues
        try:
            ws["B44"] = int(data[62].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B44"] = data[62]

        # Cost per Page
        ws["C43"] = f"Cost per page: {data[63]}"

        # Cost per Issue
        ws["C44"] = f"Cost per issue: {data[64]}"

        # Total Printing Costs
        try:
            ws["B45"] = int(data[65].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B45"] = data[65]

        # Total Delivery Costs
        try:
            ws["B46"] = int(data[66].strip().replace(",", ""))
        except (ValueError, TypeError):
            ws["B46"] = data[66]

    elif data[50].strip().lower() == "online publication":
        print("----> First Budget Event: Publication: Online Publication")
        print("⚠️ ⚠️ ⚠️ ⚠️ ⚠️ ⚠️ Not implemented yet. ⚠️ ⚠️ ⚠️ ⚠️ ⚠️ ⚠️")

# Done
def fill_other_trip(ws, data, budget_num):
    if budget_num == 1:
        print("----> First Budget Event: Other Trip")

        # Header Information
        ws["G36"] = "Trip Name: " + str(data[154]).strip()
        ws["G36"].font = Font(bold=True)
        ws["H36"] = "Is this Series, If so Number of installments? " + str(data[155]).strip()
        ws["H36"].font = Font(bold=True)
        ws["G37"] = "Description: " + str(data[157]).strip()
        ws["G37"].font = Font(bold=True)
        ws["K36"] = "Location: " + str(data[156]).strip()
        ws["K36"].font = Font(bold=True)
        ws["H37"] = "Attendance: " + str(data[158]).strip()
        ws["H37"].font = Font(bold=True)
        ws["J37"] = f"Dates: {str(data[159]).strip()}"
        ws["J37"].font = Font(bold=True)


        # Advertising
        try:
            ws["H39"] = float(data[161].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H39"] = data[161]
        ws["I39"] = data[162]

        # Transportation
        try:
            ws["H40"] = float(data[163].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H40"] = data[163]
        ws["I40"] = data[164]

        # Admission/Entry Fees
        try:
            ws["H41"] = float(data[165].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H41"] = data[165]
        ws["I41"] = data[166]

        # Food
        try:
            ws["H42"] = float(data[167].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H42"] = data[167]
        ws["I42"] = data[168]

        # Other
        try:
            ws["H44"] = float(data[171].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H44"] = data[171]
        ws["I44"] = data[172]

    elif budget_num == 2:
        print("----> Second Budget Event: Other Trip")

        # Header Information
        ws["G36"] = "Trip Name: " + str(data[255]).strip()
        ws["G36"].font = Font(bold=True)
        ws["H36"] = "Is this Series, If so Number of installments? " + str(data[256]).strip()
        ws["H36"].font = Font(bold=True)
        ws["G37"] = "Description: " + str(data[258]).strip()
        ws["G37"].font = Font(bold=True)
        ws["K36"] = "Location: " + str(data[257]).strip()
        ws["K36"].font = Font(bold=True)
        ws["H37"] = "Attendance: " + str(data[259]).strip()
        ws["H37"].font = Font(bold=True)
        ws["J37"] = f"Dates: {str(data[260]).strip()}"
        ws["J37"].font = Font(bold=True)

        # Advertising
        try:
            ws["H39"] = float(data[262].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H39"] = data[262]
        ws["I39"] = data[263]

        # Transportation
        try:
            ws["H40"] = float(data[264].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H40"] = data[264]
        ws["I40"] = data[265]

        # Admission/Entry Fees
        try:
            ws["H41"] = float(data[266].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H41"] = data[266]
        ws["I41"] = data[267]

        # Food
        try:
            ws["H42"] = float(data[268].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H42"] = data[268]
        ws["I42"] = data[269]

        # Other
        try:
            ws["H44"] = float(data[272].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H44"] = data[272]
        ws["I44"] = data[273]

    else:
        print("----> Third Budget Event: Other Trip")

        # Header Information
        ws["G36"] = "Trip Name: " + str(data[358]).strip()
        ws["G36"].font = Font(bold=True)
        ws["H36"] = "Is this Series, If so Number of installments? " + str(data[359]).strip()
        ws["H36"].font = Font(bold=True)
        ws["G37"] = "Description: " + str(data[361]).strip()
        ws["G37"].font = Font(bold=True)
        ws["K36"] = "Location: " + str(data[360]).strip()
        ws["K36"].font = Font(bold=True)
        ws["H37"] = "Attendance: " + str(data[362]).strip()
        ws["H37"].font = Font(bold=True)
        ws["J37"] = f"Dates: {str(data[363]).strip()}"
        ws["J37"].font = Font(bold=True)

        # Advertising
        try:
            ws["H39"] = float(data[365].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H39"] = data[365]
        ws["I39"] = data[366]

        # Transportation
        try:
            ws["H40"] = float(data[367].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H40"] = data[367]
        ws["I40"] = data[368]

        # Admission/Entry Fees
        try:
            ws["H41"] = float(data[369].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H41"] = data[369]
        ws["I41"] = data[370]

        # Food
        try:
            ws["H42"] = float(data[371].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H42"] = data[371]
        ws["I42"] = data[372]

        # Other
        try:
            ws["H44"] = float(data[375].strip().replace("$", "").replace(",", ""))
        except (ValueError, TypeError):
            ws["H44"] = data[375]
        ws["I44"] = data[376]


    pass

def is_tristate_area_api(location):
    """Check if location is in the tristate area using Nominatim API"""
    try:
        # Clean up the location string
        location = location.strip()
        if not location:
            return False
        
        # Nominatim API (free, no key required)
        url = "https://nominatim.openstreetmap.org/search"
        params = {
            'q': location,
            'format': 'json',
            'limit': 1,
            'countrycodes': 'us',  # Limit to US only
            'addressdetails': 1
        }
        
        headers = {
            'User-Agent': 'CapsheetGenerator/1.0 (contact@example.com)'  # Required by Nominatim
        }
        
        response = requests.get(url, params=params, headers=headers, timeout=5)
        
        if response.status_code == 200:
            data = response.json()
            if data:
                address = data[0].get('address', {})
                state = address.get('state', '').lower()
                
                # Check if it's in NY, NJ, CT, PA, or DE
                tristate_states = ['new york', 'new jersey', 'connecticut', 'pennsylvania', 'delaware']
                is_tristate = any(ts in state for ts in tristate_states)
                
                print(f"API Result - Location: {location} | State: {state} | Tristate: {is_tristate}")
                return is_tristate
        
        print(f"API failed for: {location}, falling back to keyword matching")
        return is_tristate_area_fallback(location)
        
    except Exception as e:
        print(f"API error for {location}: {e}, using fallback")
        return is_tristate_area_fallback(location)
    finally:
        # Be respectful to the API - small delay
        time.sleep(0.1)

def is_tristate_area_fallback(location):
    """Fallback keyword matching if API fails"""
    location_lower = location.lower().strip()
    
    # Tristate keywords (expanded to include PA and DE)
    tristate_keywords = [
        # New York
        'ny', 'new york', 'nyc', 'new york city', 'manhattan', 'brooklyn', 'queens', 
        'bronx', 'staten island', 'long island', 'westchester', 'rockland', 'orange county ny',
        'albany', 'buffalo', 'rochester', 'syracuse', 'yonkers', 'mount vernon',
        
        # New Jersey  
        'nj', 'new jersey', 'newark', 'jersey city', 'paterson', 'elizabeth', 'edison',
        'woodbridge', 'lakewood', 'toms river', 'hamilton', 'trenton', 'camden',
        'bergen county', 'essex county', 'hudson county', 'middlesex county',
        
        # Connecticut
        'ct', 'connecticut', 'bridgeport', 'new haven', 'hartford', 'stamford', 'waterbury',
        'norwalk', 'danbury', 'new britain', 'west hartford', 'greenwich', 'hamden',
        
        # Pennsylvania
        'pa', 'pennsylvania', 'philadelphia', 'pittsburgh', 'allentown', 'erie', 'reading',
        'scranton', 'bethlehem', 'lancaster', 'harrisburg', 'altoona', 'york', 'wilkes-barre',
        'chester', 'west chester', 'king of prussia', 'norristown', 'bucks county', 
        'montgomery county', 'delaware county', 'lehigh county', 'northampton county',
        
        # Delaware
        'de', 'delaware', 'wilmington', 'dover', 'newark de', 'middletown', 'smyrna',
        'milford', 'seaford', 'georgetown', 'new castle county', 'kent county', 'sussex county'
    ]
    
    for keyword in tristate_keywords:
        if keyword in location_lower:
            return True
    
    return False

def is_tristate_area(location):
    """Main function to check if location is in tristate area"""
    return is_tristate_area_api(location)

# Done
def fill_conference_team_competition(ws, data, budget_num):

    if budget_num == 1:
        print("----> First Budget Event: Conference/Team Competition")

        location = str(data[135]).strip()
        try:
            is_local = is_tristate_area(location)
        except Exception as e:
            print(f"Error determining location for Conference/Team Competition: {e}")
            is_local = True  # Default to local if error occurs

        if is_local:
            print("--------> Local Conference/Team Competition")
            
            # Header Information
            ws["A53"] = "Name of Competition/Conference: " + str(data[133]).strip()
            ws["A53"].font = Font(bold=True)
            ws["B53"] = "Is this Series, If so Number of installments? " + str(data[134]).strip()
            ws["B53"].font = Font(bold=True)
            ws["A55"] = "Description: " + str(data[136]).strip()
            ws["A55"].font = Font(bold=True)
            ws["B55"] = "Location: " + str(data[135]).strip()
            ws["B55"].font = Font(bold=True)
            ws["D55"] = "Attendance: " + str(data[137]).strip()
            ws["D55"].font = Font(bold=True)
            ws["F55"] = f"Dates: {str(data[138]).strip()}"
            ws["F55"].font = Font(bold=True)

            # Transportation
            try:
                ws["B57"] = float(data[140].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B57"] = data[140]
            ws["C57"] = data[141]

            # Parking
            try:
                ws["B58"] = float(data[142].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B58"] = data[142]
            ws["C58"] = data[143]

            # Food
            try:
                ws["B59"] = float(data[144].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B59"] = data[144]
            ws["C59"] = data[145]

            # Lodging
            try:
                ws["B60"] = float(data[146].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B60"] = data[146]
            ws["C60"] = data[147]

            # Registration/Entry Fees
            try:
                ws["B61"] = float(data[148].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B61"] = data[148]
            ws["C61"] = data[149]

            # Other
            try:
                ws["B62"] = float(data[150].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B62"] = data[150]
            ws["C62"] = data[151]

        else:
            print("--------> National Conference/Team Competition")

            # Header Information
            ws["G47"] = "Name of Competition/Conference: " + str(data[133]).strip()
            ws["G47"].font = Font(bold=True)
            ws["H47"] = "Is this Series, If so Number of installments? " + str(data[134]).strip()
            ws["H47"].font = Font(bold=True)
            ws["G49"] = "Description: " + str(data[136]).strip()
            ws["G49"].font = Font(bold=True)
            ws["H49"] = "Location: " + str(data[135]).strip()
            ws["H49"].font = Font(bold=True)
            ws["J49"] = "Attendance: " + str(data[137]).strip()
            ws["J49"].font = Font(bold=True)
            ws["L49"] = f"Dates: {str(data[138]).strip()}"
            ws["L49"].font = Font(bold=True)

            # Transportation
            try:
                ws["H51"] = float(data[140].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H51"] = data[140]
            ws["I51"] = data[141]

            # Parking
            try:
                ws["H52"] = float(data[142].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H52"] = data[142]
            ws["I52"] = data[143]

            # Food
            try:
                ws["H53"] = float(data[144].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H53"] = data[144]
            ws["I53"] = data[145]

            # Lodging
            try:
                ws["H54"] = float(data[146].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H54"] = data[146]
            ws["I54"] = data[147]

            # Registration/Entry Fees + Admission Fees
            try:
                ws["H55"] = float(data[148].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H55"] = data[148]
            ws["I55"] = data[149]

            # Other
            try:
                ws["H56"] = float(data[150].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H56"] = data[150]
            ws["I56"] = data[151]

    elif budget_num == 2:
        print("----> Second Budget Event: Conference/Team Competition")

        location = str(data[236]).strip()
        try:
            is_local = is_tristate_area(location)
        except Exception as e:
            print(f"Error determining location for Conference/Team Competition: {e}")
            is_local = True  # Default to local if error occurs

        # Check if sections are already filled (will have content after the colon)
        local_filled = ws["A53"].value and ws["A53"].value.strip() != "Name of Competition/Conference:"
        national_filled = ws["G47"].value and ws["G47"].value.strip() != "Name of Competition/Conference:"
        
        if is_local and local_filled:
            is_local = False  # Force to national section if local already filled
        
        if not is_local and national_filled:
            is_local = True  # Force to local section if national already filled


    
        if is_local:
            print("--------> Local Conference/Team Competition")
            
            # Header Information
            ws["A53"] = "Name of Competition/Conference: " + str(data[234]).strip()
            ws["A53"].font = Font(bold=True)
            ws["B53"] = "Is this Series, If so Number of installments? " + str(data[235]).strip()
            ws["B53"].font = Font(bold=True)
            ws["A55"] = "Description: " + str(data[237]).strip()
            ws["A55"].font = Font(bold=True)
            ws["B55"] = "Location: " + str(data[236]).strip()
            ws["B55"].font = Font(bold=True)
            ws["D55"] = "Attendance: " + str(data[238]).strip()
            ws["D55"].font = Font(bold=True)
            ws["F55"] = f"Dates: {str(data[239]).strip()}"
            ws["F55"].font = Font(bold=True)

            # Transportation
            try:
                ws["B57"] = float(data[241].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B57"] = data[241]
            ws["C57"] = data[242]

            # Parking
            try:
                ws["B58"] = float(data[243].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B58"] = data[243]
            ws["C58"] = data[244]

            # Food
            try:
                ws["B59"] = float(data[245].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B59"] = data[245]
            ws["C59"] = data[246]

            # Lodging
            try:
                ws["B60"] = float(data[247].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B60"] = data[247]
            ws["C60"] = data[248]

            # Registration/Entry Fees
            try:
                ws["B61"] = float(data[249].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B61"] = data[249]
            ws["C61"] = data[250]

            # Other
            try:
                ws["B62"] = float(data[251].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B62"] = data[251]
            ws["C62"] = data[252]

        else:
            print("--------> National Conference/Team Competition")

            # Header Information
            ws["G47"] = "Name of Competition/Conference: " + str(data[234]).strip()
            ws["G47"].font = Font(bold=True)
            ws["H47"] = "Is this Series, If so Number of installments? " + str(data[235]).strip()
            ws["H47"].font = Font(bold=True)
            ws["G49"] = "Description: " + str(data[237]).strip()
            ws["G49"].font = Font(bold=True)
            ws["H49"] = "Location: " + str(data[236]).strip()
            ws["H49"].font = Font(bold=True)
            ws["J49"] = "Attendance: " + str(data[238]).strip()
            ws["J49"].font = Font(bold=True)
            ws["L49"] = f"Dates: {str(data[239]).strip()}"
            ws["L49"].font = Font(bold=True)

            # Transportation
            try:
                ws["H51"] = float(data[241].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H51"] = data[241]
            ws["I51"] = data[242]

            # Parking
            try:
                ws["H52"] = float(data[243].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H52"] = data[243]
            ws["I52"] = data[244]

            # Food
            try:
                ws["H53"] = float(data[245].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H53"] = data[245]
            ws["I53"] = data[246]

            # Lodging
            try:
                ws["H54"] = float(data[247].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H54"] = data[247]
            ws["I54"] = data[248]

            # Registration/Entry Fees + Admission Fees
            try:
                ws["H55"] = float(data[249].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H55"] = data[249]
            ws["I55"] = data[250]

            # Other
            try:
                ws["H56"] = float(data[251].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H56"] = data[251]
            ws["I56"] = data[252]

    else:
        print("----> Third Budget Event: Conference/Team Competition")

        location = str(data[339]).strip()
        try:
            is_local = is_tristate_area(location)
        except Exception as e:
            print(f"Error determining location for Conference/Team Competition: {e}")
            is_local = True  # Default to local if error occurs

        # Check if sections are already filled (will have content after the colon)
        local_filled = ws["A53"].value and ws["A53"].value.strip() != "Name of Competition/Conference:"
        national_filled = ws["G47"].value and ws["G47"].value.strip() != "Name of Competition/Conference:"

        if local_filled and national_filled:
            print("Both local and national data already filled, skipping to avoid overwriting.")
            return

        if is_local and local_filled:
            is_local = False  # Force to national section if local already filled
        
        if not is_local and national_filled:
            is_local = True  # Force to local section if national already filled

        if is_local:
            print("--------> Local Conference/Team Competition")
            
            # Header Information
            ws["A53"] = "Name of Competition/Conference: " + str(data[337]).strip()
            ws["A53"].font = Font(bold=True)
            ws["B53"] = "Is this Series, If so Number of installments? " + str(data[338]).strip()
            ws["B53"].font = Font(bold=True)
            ws["A55"] = "Description: " + str(data[340]).strip()
            ws["A55"].font = Font(bold=True)
            ws["B55"] = "Location: " + str(data[339]).strip()
            ws["B55"].font = Font(bold=True)
            ws["D55"] = "Attendance: " + str(data[341]).strip()
            ws["D55"].font = Font(bold=True)
            ws["F55"] = f"Dates: {str(data[342]).strip()}"
            ws["F55"].font = Font(bold=True)

            # Transportation
            try:
                ws["B57"] = float(data[344].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B57"] = data[344]
            ws["C57"] = data[345]

            # Parking
            try:
                ws["B58"] = float(data[346].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B58"] = data[346]
            ws["C58"] = data[347]

            # Food
            try:
                ws["B59"] = float(data[348].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B59"] = data[348]
            ws["C59"] = data[349]

            # Lodging
            try:
                ws["B60"] = float(data[350].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B60"] = data[350]
            ws["C60"] = data[351]

            # Registration/Entry Fees
            try:
                ws["B61"] = float(data[352].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B61"] = data[352]
            ws["C61"] = data[353]

            # Other
            try:
                ws["B62"] = float(data[354].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["B62"] = data[354]
            ws["C62"] = data[355]

        else:
            print("--------> National Conference/Team Competition")

            # Header Information
            ws["G47"] = "Name of Competition/Conference: " + str(data[337]).strip()
            ws["G47"].font = Font(bold=True)
            ws["H47"] = "Is this Series, If so Number of installments? " + str(data[338]).strip()
            ws["H47"].font = Font(bold=True)
            ws["G49"] = "Description: " + str(data[340]).strip()
            ws["G49"].font = Font(bold=True)
            ws["H49"] = "Location: " + str(data[339]).strip()
            ws["H49"].font = Font(bold=True)
            ws["J49"] = "Attendance: " + str(data[341]).strip()
            ws["J49"].font = Font(bold=True)
            ws["L49"] = f"Dates: {str(data[342]).strip()}"
            ws["L49"].font = Font(bold=True)

            # Transportation
            try:
                ws["H51"] = float(data[344].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H51"] = data[344]
            ws["I51"] = data[345]

            # Parking
            try:
                ws["H52"] = float(data[346].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H52"] = data[346]
            ws["I52"] = data[347]

            # Food
            try:
                ws["H53"] = float(data[348].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H53"] = data[348]
            ws["I53"] = data[349]

            # Lodging
            try:
                ws["H54"] = float(data[350].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H54"] = data[350]
            ws["I54"] = data[351]

            # Registration/Entry Fees + Admission Fees
            try:
                ws["H55"] = float(data[352].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H55"] = data[352]
            ws["I55"] = data[353]

            # Other
            try:
                ws["H56"] = float(data[354].strip().replace("$", "").replace(",", ""))
            except (ValueError, TypeError):
                ws["H56"] = data[354]
            ws["I56"] = data[355]

# TODO
def fill_footer(ws, data):
    # No Footers Yet
    pass


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print('Usage: python CapsheetGenerator.py <BudgetTemplate.xlsx> <BudgetData.csv> <start_row> <end_row> [name]')
        sys.exit(1)
    template_path = sys.argv[1]
    csv_path = sys.argv[2]
    start_row = int(sys.argv[3])
    end_row = int(sys.argv[4]) if len(sys.argv) > 4 else None
    name = sys.argv[5] if len(sys.argv) > 5 else None
    create_budget_weekend_workbook(template_path, csv_path, start_row, end_row, name)
