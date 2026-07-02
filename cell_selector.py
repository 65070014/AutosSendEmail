import streamlit as st
import pandas as pd
import openpyxl
import os
import time
from openpyxl.styles import Alignment
from io import BytesIO 
import zipfile
import xlwings as xw
from playwright.sync_api import sync_playwright
import urllib.parse 
import shutil

st.set_page_config(page_title="KPI Converter Tool", page_icon="📈", layout="wide")

def load_credentials():
    if os.path.exists("account_config.txt"):
        try:
            with open("account_config.txt", "r", encoding="utf-8") as f:
                lines = f.read().splitlines()
                if len(lines) == 2:
                    return lines[0], lines[1]
        except:
            pass
    return "", ""

def save_credentials(email, password):
    with open("account_config.txt", "w", encoding="utf-8") as f:
        f.write(f"{email}\n{password}")

def delete_credentials():
    if os.path.exists("account_config.txt"):
        os.remove("account_config.txt")

def welcome_page():
    st.title("Welcome to KPI Tools Hub")
    st.markdown("---")
    st.info("**Select Tools From Left Side**")
    
    col1, col2 = st.columns(2)
    with col1:
        st.success("**First Tool: KPI Splitter Tool**\n\n For Splitting Brn Dashboard From Jasmine Master Into Single File")
    with col2:
        st.warning("**Second Tool: KPI Converter For AI Tool**\n\n For Upload Brn Dashboard To Convert")



def kpi_converter_tool():
    st.markdown("# KPI Converter Tool")
    st.markdown("Upload Brn Dashboard To Convert")

    uploaded_files = st.file_uploader("Select Excel Files That You Need To Convert", type=['xlsx'], accept_multiple_files=True)

    if uploaded_files:
        if st.button("Start Convert"):
            top_zip_button = st.container(width=200)
            all_converted_files = {}

            for file in uploaded_files:
                st.write(f"Processing: **{file.name}**...")
                
                try:
                    df_main = pd.read_excel(file, sheet_name=0, header=None)
                    if len(df_main) < 100:
                        st.error(f"{file.name}: It's Not Brn Dashboard (Sheet1 Has {len(df_main)} Row)")
                        continue
                    df_main = pd.read_excel(file, sheet_name=0, header=None)
                    wb = openpyxl.load_workbook(file, data_only=True)
                    ws = wb.worksheets[0]

                    #หน้า overall
                    data_overall = {
                        'Branch name': [df_main.iloc[1, 3]],
                        'Ranking': [df_main.iloc[0, 4]],
                        'Financial score': [round(float(df_main.iloc[111, 8]), 4)],
                        'Single Captain': [f"{float(df_main.iloc[0, 11])*100:.0f}%"],
                        'PFS': [f"{float(df_main.iloc[35, 9]) * 100:.0f}%"],
                        'BB': [f"{float(df_main.iloc[74, 9]) * 100:.0f}%"],
                        'CMB': [f"{float(df_main.iloc[88, 9]) * 100:.0f}%"]
                    }
                    df_overall_new = pd.DataFrame(data_overall)




                    #หน้า detail
                    df_detailed = pd.DataFrame()
                    detailed_kpi_mapping = {
                        0: {'main_row': 11, 'data_row': 11, 'group_row': 10},  
                        1: {'main_row': 12, 'data_row': 12, 'group_row': 10}, 
                        2: {'main_row': 15, 'data_row': 15, 'group_row': 10},
                        3: {'main_row': 24, 'data_row': 24, 'group_row': 10},
                        4: {'main_row': 37, 'data_row': 37, 'group_row': 36},
                        5: {'main_row': 45, 'data_row': 45, 'group_row': 36},
                        6: {'main_row': 47, 'data_row': 50, 'group_row': 36},
                        7: {'main_row': 53, 'data_row': 53, 'group_row': 36},
                        8: {'main_row': 56, 'data_row': 56, 'group_row': 36},
                        9: {'main_row': 64, 'data_row': 64, 'group_row': 36},
                        10: {'main_row': 71, 'data_row': 71, 'group_row': 36},
                        11: {'main_row': 76, 'data_row': 76, 'group_row': 75},
                        12: {'main_row': 79, 'data_row': 81, 'group_row': 75},
                        13: {'main_row': 82, 'data_row': 84, 'group_row': 75},
                        14: {'main_row': 85, 'data_row': 87, 'group_row': 75},
                        15: {'main_row': 91, 'data_row': 91, 'group_row': 89},
                        16: {'main_row': 92, 'data_row': 92, 'group_row': 89},
                        17: {'main_row': 95, 'data_row': 97, 'group_row': 89},
                        18: {'main_row': 98, 'data_row': 100, 'group_row': 89},    
                    }

                    for i, coords in detailed_kpi_mapping.items():
                        try:
                            r_main = coords['main_row'] - 1  
                            r_data = coords['data_row'] - 1 
                            r_group = coords['group_row'] - 1


                            if i in [ 12, 13, 14, 17, 18]:
                                achieve_val = df_main.iloc[r_data, 9]
                            elif i == 6:
                                achieve_val = df_main.iloc[48, 9]
                            else:
                                achieve_val = df_main.iloc[r_main, 9]  

                            if i == 6:
                                df_detailed.at[i, '%KPIs'] = df_main.iloc[r_data, 1]
                            else:
                                df_detailed.at[i, '%KPIs'] = df_main.iloc[r_main, 1]

                            df_detailed.at[i, 'KPI Group'] = df_main.iloc[r_group, 1]

                            weight_val = df_main.iloc[r_main, 4]
                            df_detailed.at[i, '%Weight'] = f"{float(weight_val) * 100:.0f}%"
                        
                            df_detailed.at[i, 'Rating'] = df_main.iloc[r_main, 6]   
                            df_detailed.at[i, 'Weighted rating'] = df_main.iloc[r_main, 8]  


                            df_detailed.at[i, '%Achieve'] = f"{float(achieve_val) * 100:.0f}%" 
                            df_detailed.at[i, 'Target'] = df_main.iloc[r_data, 15]  
                            df_detailed.at[i, 'YTD Actual'] = round(float(df_main.iloc[r_data, 16]),5) 
                        except Exception as e:
                            st.error(f"Error {e}")

                            
                    #หน้า Month

                    all_columns = [
                        'KPI', 'KPI Group', 'Actual Total (YTD)', 'JAN', 'FEB', 'MAR', 
                        'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'
                    ]

                    df_monthly = pd.DataFrame(columns=all_columns)

                    month_mapping_cols = {
                        'Actual Total (YTD)': 16, 
                        'JAN': 18, 'FEB': 19, 'MAR': 20, 'APR' : 21, 'MAY' : 22,
                        'JUN' : 23, 'JUL': 24, 'AUG' : 25, 'SEP' : 26, 'OCT' : 27,
                        'NOV' : 28, 'DEC' : 29
                    }

                    row_mapping_monthly = {
                        0: {'name_row': 11, 'data_row': 11, 'group_row': 11},
                        1: {'name_row': 12, 'data_row': 12, 'group_row': 12},
                        2: {'name_row': 16, 'data_row': 16, 'group_row': 15},
                        3: {'name_row': 17, 'data_row': 17, 'group_row': 15},
                        4: {'name_row': 18, 'data_row': 18, 'group_row': 15},
                        5: {'name_row': 19, 'data_row': 19, 'group_row': 15 },
                        6: {'name_row': 20, 'data_row': 20, 'group_row': 15},
                        7: {'name_row': 21, 'data_row': 21, 'group_row': 15},
                        8: {'name_row': 22, 'data_row': 22, 'group_row': 15},
                        9: {'name_row': 23, 'data_row': 23, 'group_row': 15},
                        10: {'name_row': 25, 'data_row': 25, 'group_row': 24},
                        11: {'name_row': 26, 'data_row': 26, 'group_row': 24},
                        12: {'name_row': 27, 'data_row': 27, 'group_row': 24},
                        13: {'name_row': 28, 'data_row': 28, 'group_row': 24},
                        14: {'name_row': 29, 'data_row': 29, 'group_row': 24},
                        15: {'name_row': 30, 'data_row': 30, 'group_row': 24},
                        16: {'name_row': 31, 'data_row': 31, 'group_row': 24},
                        17: {'name_row': 32, 'data_row': 32, 'group_row': 24},
                        18: {'name_row': 38, 'data_row': 38, 'group_row': 37},
                        19: {'name_row': 39, 'data_row': 39, 'group_row': 37},
                        
                        # OL APE* 
                        20: {'name_row': 45, 'data_row': 46, 'group_row': 45},
                        
                        21: {'name_row': 50, 'data_row': 48, 'group_row': 47},
                        22: {'name_row': 54, 'data_row': 54, 'group_row': 53},
                        23: {'name_row': 55, 'data_row': 55, 'group_row': 53},
                        24: {'name_row': 57, 'data_row': 57, 'group_row': 56},
                        25: {'name_row': 58, 'data_row': 58, 'group_row': 56},
                        26: {'name_row': 59, 'data_row': 59, 'group_row': 56},
                        27: {'name_row': 65, 'data_row': 65, 'group_row': 64},  
                        28: {'name_row': 66, 'data_row': 66, 'group_row': 64},  
                        29: {'name_row': 72, 'data_row': 72, 'group_row': 71}, 
                        30: {'name_row': 73, 'data_row': 73, 'group_row': 71},  
                        31: {'name_row': 76, 'data_row': 76, 'group_row': 76},  
                        
                        # Shadow Area
                        32: {'name_row': 79, 'data_row': 80, 'group_row': 79},  # CASA Open A/C (Shadow)
                        33: {'name_row': 82, 'data_row': 83, 'group_row': 82},  # Fee Revenue (Shadow)
                        34: {'name_row': 85, 'data_row': 86, 'group_row': 85},  # Loan Implement (Shadow)
                        
                        35: {'name_row': 91, 'data_row': 91, 'group_row': 90},  
                        36: {'name_row': 92, 'data_row': 92, 'group_row': 90},  
                        37: {'name_row': 96, 'data_row': 96, 'group_row': 95},  # New Non-Borrowing (Shadow)
                        38: {'name_row': 99, 'data_row': 99, 'group_row': 98}   # Loan Accepted (Shadow)
                    }

                    for i, coords in row_mapping_monthly.items():
                        try:
                            r_name = coords['name_row'] - 1
                            r_data = coords['data_row'] - 1
                            r_group = coords['group_row'] - 1
                            
                            # KPI name
                            df_monthly.at[i, 'KPI'] = df_main.iloc[r_name, 1]

                            # group
                            df_monthly.at[i, 'KPI Group'] = df_main.iloc[r_group, 1]
                            
                            # data
                            for month_name, col_index in month_mapping_cols.items():
                                try:
                                    target_col = col_index
                                    if i == 20 and month_name == 'Actual Total (YTD)':
                                        target_col = 15
                                    if i == 21 and month_name == 'Actual Total (YTD)':
                                        target_col = 15

                                    val = df_main.iloc[r_data, target_col]
                                    
                                    source_cell = ws.cell(row=r_data + 1, column=target_col + 1)
                                    fmt = str(source_cell.number_format)

                                    # ทำ Custom Format เป็นค่าว่าง
                                    if fmt == ';;;':
                                        val = ""  
                                    elif pd.isna(val) or str(val).strip() == "" or str(val).strip() == "-":
                                        val = ""
                                    else:
                                        try:
                                            # fmt Accounting เป็นขีด
                                            num_val = float(val)
                                            if num_val == 0.0 and ('_' in fmt or '-' in fmt or '?' in fmt or '$' in fmt):
                                                val = "-"
                                            else:
                                                val = round(num_val, 5)
                                        except ValueError:
                                            val = val 
                                except Exception as e:
                                    st.error(f"Error {e}")
                                df_monthly.at[i, month_name] = val
                        except Exception as e:
                            st.error(f"Error {e}")
                            
                    output = BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        df_overall_new.to_excel(writer, sheet_name='Overall KPI', index=False)
                        df_detailed.to_excel(writer, sheet_name='Detailed KPI by KPI Groups', index=False)
                        df_monthly.to_excel(writer, sheet_name='Monthly and Total data by KPIs', index=False)
                        ws_monthly = writer.sheets['Monthly and Total data by KPIs']
                        
                        wb_writer = writer.book
                        if 'Brn Dashboard' in wb_writer.sheetnames:
                            del wb_writer['Brn Dashboard']

                        for row in ws_monthly.iter_rows(min_row=2, max_row=ws_monthly.max_row, min_col=1, max_col=ws_monthly.max_column):
                            try:
                                for cell in row:
                                    try:
                                        if cell.value == "-":
                                            cell.alignment = Alignment(horizontal='center', vertical='center')
                                    except Exception as e:
                                        st.error(f"Error {e}")
                            except Exception as e:
                                st.error(f"Error {e}")

                    excel_bytes = output.getvalue()
                    converted_filename = f"{file.name.replace('.xlsx', '')} For AI.xlsx"
                    all_converted_files[converted_filename] = excel_bytes

                    st.success(f"Convert {file.name} Success!")
                

                except Exception as e:
                    st.error(f"Error {file.name}: {e}")

            if all_converted_files:
                st.markdown("Ziped File")
                zip_buffer = BytesIO()
                with zipfile.ZipFile(
                    zip_buffer, "w", zipfile.ZIP_DEFLATED
                ) as master_zip:
                    for filename, file_data in all_converted_files.items():
                        master_zip.writestr(filename, file_data)
                with top_zip_button:
                    st.download_button(
                        label="Download All Files as ZIP",
                        data=zip_buffer.getvalue(),
                        file_name="All_Converted_KPI_Reports_For_AI.zip",
                        mime="application/zip",
                        key="download_master_zip_button",
                    )

def kpi_splitter_tool():
    st.markdown("# KPI Splitter Tool")
    st.markdown("Drag Down Your Jasmine Master And CPASS File")
    
    uploaded_files = st.file_uploader("Upload Files (2 File Maximum)", type=['xlsx'], accept_multiple_files=True)
    
    if uploaded_files:
        if len(uploaded_files) != 2:
            st.warning("Please Upload 2 File, KPIs File & CPASS File")
        else:
            master_file = None
            code_file = None
            
            for file in uploaded_files:
                try:
                    xl = pd.ExcelFile(file)
                    sheet_names_upper = [s.upper() for s in xl.sheet_names]
                        
                    if "BRN DASHBOARD" in sheet_names_upper or "HOME" in sheet_names_upper:
                        master_file = file
                        continue
                        
                    has_cpass_sheet = any("CPASS" in s for s in sheet_names_upper)
                    if has_cpass_sheet:
                        code_file = file
                        continue
                except:
                    pass
                    
            if master_file and code_file:
                col1, col2 = st.columns(2)
                with col1:
                    st.success(f"CPASS File {code_file.name}**")
                with col2:
                    st.info(f"KPIs Dashboard: **{master_file.name}**")

                if st.button("Start Split", type="primary"):
                    current_dir = os.getcwd()
                    status_box = st.empty()
                    
                    temp_master_path = os.path.join(current_dir, "temp_master_" + master_file.name)
                    temp_code_path = os.path.join(current_dir, "temp_code_" + code_file.name)
                    
                    with open(temp_master_path, "wb") as f:
                        f.write(master_file.getvalue())
                    with open(temp_code_path, "wb") as f:
                        f.write(code_file.getvalue())
                    zip_buffer = BytesIO()

                    start_total_time = time.time()
                    
                    # ตัวแปรสำหรับเก็บประวัติเวลาของแต่ละสาขา
                    time_log = []

                    try:
                        df_codes = pd.read_excel(temp_code_path)

                        app = xw.App(visible=True)
                        app.calculation = "automatic"
                        app.display_alerts = False  

                        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as master_zip:
                            for index, row in df_codes.iterrows():
                                start_file_time = time.time()
                                rc = str(row.iloc[1]).strip().replace(".0", "")
                                fill_rc = rc.zfill(3)  
                                raw_code = row.iloc[4]                 
                                branch_name = str(row.iloc[2]).strip() 
                                
                                if pd.isna(raw_code) or str(raw_code).strip() == "" or str(raw_code).lower() == "nan":
                                    continue

                                if pd.api.types.is_number(raw_code):
                                    branch_code = int(raw_code) if int(raw_code) == raw_code else raw_code
                                else:
                                    branch_code = str(raw_code).strip()

                                status_box.info(f"Processing: {branch_code} -> {rc}_{branch_name}")

                                wb_master = app.books.open(temp_master_path)
                                ws_control = wb_master.sheets["Home"]
                                ws_control.range("C22").value = branch_code
                                
                                app.calculate()
                                try:
                                    app.api.calculate()  
                                except:
                                    pass

                                clean_branch_name = branch_name.replace("/", "-").replace("\\", "-")
                                output_filename = f"{fill_rc}_{clean_branch_name}.xlsx"
                                output_path = os.path.join(current_dir, output_filename)

                                print("-" * 40)

                                wb_master.save(output_path)
                                wb_master.close()  

                                wb_new = app.books.open(output_path)
                                ws_new_dash = wb_new.sheets["Brn Dashboard"]

                                ws_new_dash.used_range.value = ws_new_dash.used_range.value

                                sheet_names = [s.name for s in wb_new.sheets]
                                for name in sheet_names:
                                    try:
                                        if name != "Brn Dashboard":
                                            wb_new.sheets[name].delete()
                                    except:
                                        pass

                                wb_new.save()
                                wb_new.close()
                                with open(output_path, "rb") as f:
                                    master_zip.writestr(output_filename, f.read())
                                
                                if os.path.exists(output_path):
                                    os.remove(output_path)
                                end_file_time = time.time()
                                file_duration = end_file_time - start_file_time
                                time_log.append({
                                    "index": index + 1,
                                    "CPASS": branch_code,
                                    "FileName": output_filename,
                                    "Time(Sec)": round(file_duration, 2)
                                })

                                status_box.success(f"Packed As Zip: {output_filename}")
                                status_box.success(f"Complete: {output_filename}")
                        end_total_time = time.time()
                        total_duration_sec = end_total_time - start_total_time
                        total_duration_min = total_duration_sec / 60
                        avg_time_per_file = total_duration_sec / len(df_codes) if len(df_codes) > 0 else 0
                        st.markdown("----")
                        st.markdown("### Processed Time")
                        col_m1, col_m2 = st.columns(2)
                        with col_m1:
                            st.metric(label="Total Time", value=f"{total_duration_min:.2f} นาที")
                        with col_m2:
                            st.metric(label="Avg Time (Every 1 Branch)", value=f"{avg_time_per_file:.2f} วินาที")
                        with st.expander("Time Log Deatails For Each Branch"):
                            st.dataframe(pd.DataFrame(time_log), width='stretch', hide_index=True)
                        st.markdown("---")

                        status_box.success("Processing Complete!")
                        st.download_button(
                            label="Download As Zip",
                            data=zip_buffer.getvalue(),
                            file_name="All_Branches_KPI_Split.zip",
                            mime="application/zip",
                            type="secondary"
                        )

                    except Exception as e:
                        st.error(f"Error: {e}")
                    finally:
                        try: wb_master.close()
                        except: pass
                        try: app.quit()
                        except: pass
                        
                        if os.path.exists(temp_master_path):
                            os.remove(temp_master_path)
                        if os.path.exists(temp_code_path):
                            os.remove(temp_code_path)
                            
            else:
                st.error("Connot Find CPASS File, Please Make Sure You Drop CPASS File Already")

def send_email_with_playwright(abm_email, bm_email, branch_name,rc_code, file_path, my_email, my_password):
    print(f"Starting Playwright: {branch_name}...")
    
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        try:
            page.goto("https://outlook.office.com/mail/")
            
            page.locator("input[name='loginfmt']").fill(my_email)
            page.locator("#idSIButton9").click()
            
            page.locator("input[name='passwd']").fill(my_password)
            page.locator("#idSIButton9").click()
            
            try:
                page.locator("#idSIButton9").click(timeout=3000)
            except:
                pass
            
            page.wait_for_url("**/mail/**", timeout=15000)

            subject_text = f"AI Advisory Branch Performance - {rc_code}"
            safe_subject = urllib.parse.quote(subject_text)
            emails = f"{abm_email};{bm_email}"
            deep_link_url = f"https://outlook.office.com/mail/deeplink/compose?to={emails}&subject={safe_subject}"

            print("Opening Email Window...")
            page.goto(deep_link_url)
            
            page.wait_for_selector("#recipient-well-label-to", state="visible", timeout=30000)

            abs_file_path = os.path.abspath(file_path)
            page.locator("input[type='file']").nth(1).set_input_files(abs_file_path)            
            print("Uploading Files...")
            page.wait_for_timeout(5000)

            page.keyboard.press("Control+Enter")
            print(f"{branch_name} Has Been Sent!")
            page.wait_for_timeout(3000)

        except Exception as e:
            print(f"Error: {e}")
        finally:
            browser.close()

def clean_email_string(raw_email):
    if pd.isna(raw_email) or str(raw_email).strip().lower() == "nan":
        return ""
    
    email_str = str(raw_email).strip()
    email_str = email_str.replace(",", ";").replace("\n", ";").replace(" ", ";")
    valid_emails = [e.strip() for e in email_str.split(";") if e.strip()]
    return ";".join(valid_emails)

def prepare_email_mapping(email_file_path):
    df_emails = pd.read_excel(email_file_path,sheet_name="BM&ABM")
    
    email_dict = {}
    
    for index, row in df_emails.iterrows():
        raw_rc = str(row.iloc[1]).strip()
        clean_rc = raw_rc.replace(".0", "").zfill(3) 
        
        abm_email = clean_email_string(str(row.iloc[14]).strip())
        bm_email = clean_email_string(str(row.iloc[9]).strip())
        
        email_dict[clean_rc] = {
            "abm_email": abm_email if abm_email.lower() != "nan" else "",
            "bm_email": bm_email if bm_email.lower() != "nan" else ""
        }
    return email_dict


def process_and_send_emails(converted_folder_path, email_mapping, my_email, my_password):
    for filename in os.listdir(converted_folder_path):
        
        if filename.endswith(".xlsx"):
            rc_code = filename[:3] 
            
            if rc_code in email_mapping:
                abm_email = email_mapping[rc_code]["abm_email"]
                bm_email = email_mapping[rc_code]["bm_email"]
                full_file_path = os.path.join(converted_folder_path, filename)
                
                print(f"Found!: {filename}")
                print(f"RC Code: {rc_code}")
                print(f"Sending To ABM: {abm_email} and BM: {bm_email}")
                
                send_email_with_playwright(
                    abm_email = abm_email, 
                    bm_email = bm_email, 
                    branch_name = filename.replace(".xlsx", ""), 
                    rc_code = rc_code,
                    file_path = full_file_path, 
                    my_email = my_email, 
                    my_password = my_password
                )
                
                print("-" * 50)
                
            else:
                print(f"Skip File {filename}: BM&ABM Email '{rc_code}' Not Found!")
                print("-" * 50)
                
def email_sender_tool():
    st.markdown("# Auto Email Sender")
    st.markdown("Sending Converted KPI Files With Outlook Tools")

    saved_email, saved_password = load_credentials()
    default_index = 0 if saved_email else 1

    with st.expander("Setup Your Outlook Account", expanded=True):
        my_email = st.text_input("Your Email", value=saved_email)
        my_password = st.text_input("Your Password", type="password", value=saved_password)

        save_choice = st.radio("Save My Account?", ["Y", "N"], index=default_index, horizontal=True)

    st.markdown("### Upload Files For Sending")
    email_mapping_file = st.file_uploader("BM&ABM File", type=['xlsx'], key="email_mapping")
    kpi_files = st.file_uploader("Upload Converted Files (Can Upload Multiple Files)", type=['xlsx'], accept_multiple_files=True, key="kpi_files")

    if st.button("Start Sending Email", type="primary"):
        if not my_email or not my_password:
            st.error("Please Enter Your Email & Password!!")
            return
        if not email_mapping_file or not kpi_files:
            st.error("Please Upload BM&ABM And KPI File Before Start")
            return
        if save_choice == "Y":
            save_credentials(my_email, my_password)
            st.toast("Your Account Has Been Saved")
        else:
            delete_credentials()

        status_box = st.empty()
        
        try:
            status_box.info("Reading BM&ABM Emails...")
            mapping_path = "temp_mapping.xlsx"
            with open(mapping_path, "wb") as f:
                f.write(email_mapping_file.getvalue())
            
            email_mapping_data = prepare_email_mapping(mapping_path)
            os.remove(mapping_path) 
        except Exception as e:
            st.error(f"Error Reading File BM&ABM: {e}")
            return

        temp_folder = "temp_kpi_to_send"
        if os.path.exists(temp_folder):
            shutil.rmtree(temp_folder)
        os.makedirs(temp_folder)

        try:
            status_box.info("Creating Email...")
            
            for file in kpi_files:
                file_path = os.path.join(temp_folder, file.name)
                with open(file_path, "wb") as f:
                    f.write(file.getvalue())

            process_and_send_emails(temp_folder, email_mapping_data, my_email, my_password)

            status_box.success("All Done!!!")
            
        except Exception as e:
            st.error(f"Error: {e}")
            
        finally:
            if os.path.exists(temp_folder):
                shutil.rmtree(temp_folder)



page_names_to_funcs = {
    "Home Page Welcome)": welcome_page,
    "KPI Splitter": kpi_splitter_tool,
    "KPI Converter For AI": kpi_converter_tool,
    "Auto Email Sender": email_sender_tool 
}

st.sidebar.markdown("Menu Navigation")
demo_name = st.sidebar.selectbox("Choose Tools:", list(page_names_to_funcs.keys()))

page_names_to_funcs[demo_name]()