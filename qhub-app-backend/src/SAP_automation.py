from playwright.sync_api import sync_playwright
from playwright.sync_api import TimeoutError
import time
import requests
import pandas as pd
import io
from io import BytesIO
from openpyxl import load_workbook
import argparse
import re
import os

# SharePoint client (shares cached token with Node.js)
from sharepoint_client import download_qhub_data, upload_qhub_data


user_id = os.getlogin()

# Default Excel path (fallback when not using SharePoint)
default_file_url = fr"C:\\Users\\adminqhubms\\Documents\\QHUB\\QHUB DATA.xlsx"

# NOTE: the script used to read the Excel file at import time. To allow an optional
# `--file` CLI argument, the read/write are performed inside `main()` using the
# provided file path (or the default if not provided).








# file_url = r"C:\\Users\\U392963\\OneDrive - Danfoss\\Qhub SAP inputs.xlsx"
# df = pd.read_excel(file_url, engine='openpyxl')
# df = df.fillna("")

# df = pd.read_excel(file_url, dtype={df.columns[82]: str})



# val = df.iloc[0, 53]
# if val == "" or val is None:
#     val = ""
# try:
#     int_val = int(float(val))
#     val = f"{int_val:02d}"
# except ValueError:
#     val= str(val)

# print(str(val))
i = 0






# if df.iloc[0, 26] == "":
#     ftg1_qty = ""
# else:
#     ftg1_qty = int(float(df.iloc[0, 26]))
# print(ftg1_qty)
# print("printed")


# deciding if north America or EMEA
NA = True
EMEA = ""
if NA:
    EMEA = False
    pass
else:
    NA = False
    EMEA =  True




# # loop to solve either blank and integer values 
# if df.iloc[i, 1] == "":
#     print(df.iloc[i, 1])
# else:
#     print(int(float(df.iloc[i, 1])))


# Define URLs
urls = {
    "page1": "https://fiori.danfoss.net/sap/bc/ui5_ui5/ui2/ushell/shells/abap/FioriLaunchpad.html?sap-client=010&sap-language=EN#itmds-create",
    "page2": "https://fiori.danfoss.net/sap/bc/ui5_ui5/ui2/ushell/shells/abap/FioriLaunchpad.html?sap-client=010&sap-language=EN#itmds-create",
    "page5": "https://fiori.danfoss.net/sap/bc/ui5_ui5/ui2/ushell/shells/abap/FioriLaunchpad.html?sap-client=010&sap-language=EN#Classification-assignObjectToClasses?sap-ui-tech-hint=GUI",
    "page4": "https://fiori.danfoss.net/sap/bc/ui5_ui5/ui2/ushell/shells/abap/FioriLaunchpad.html?sap-client=010&sap-language=EN#BillOfMaterial-create?sap-ui-tech-hint=GUI",
    "page3": "https://fiori.danfoss.net/sap/bc/ui5_ui5/ui2/ushell/shells/abap/FioriLaunchpad.html?sap-client=010&sap-language=EN#MaterialListingExclusion-create?sap-ui-tech-hint=GUI"
}

# Define the flags for each page (True = open, False = skip)

page_flags = {
    "page1": True,                                                              # it.mds
    "page2": True,  # Change to False to skip                                   # it.mds
    "page3": True,                                                               # VB01
    "page4": True,                                                              # CS01 
    "page5": True # Change to True to open                                    # CL20N
}



def main(uniq_key_value=None, file_path=None, use_sharepoint=False):
    with sync_playwright() as p:
        # choose data source: SharePoint or local file
        if use_sharepoint:
            print("Loading Excel file from SharePoint...")
            excel_bytes = download_qhub_data()
            df = pd.read_excel(BytesIO(excel_bytes), engine='openpyxl')
            file_to_use = None  # not a local path
        else:
            file_to_use = file_path or default_file_url
            print("Loading Excel file from local path:", file_to_use)
            df = pd.read_excel(file_to_use, engine='openpyxl')

        df = df.fillna("")

        # Define user data directories and the path to the browser executable

        edge_user_data_dir = fr"C:\\Users\\{user_id}\\AppData\\Local\\Microsoft\\Edge\\User Data\\Default"
        chrome_user_data_dir = fr"C:\\Users\\{user_id}\\AppData\\Local\\Google\\Chrome\\User Data\\Default"
        executable_path = r"C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe"




        # Launch the browser with persistent context using the user data directory
        browser = p.chromium.launch_persistent_context(
            user_data_dir=chrome_user_data_dir,  # You can change this to edge_user_data_dir if using Edge
            executable_path=executable_path,
            headless=False  # Set to True if you want the browser to run in the background
        )

        context = browser  # Here, the context is the persistent browser context
        previous_page = None  # Initialize previous page variable






        j = 0
        for j in range(1):

            i = j



            columns_to_track = [
                'Uniq_Key', 'Customer_Material', 'Material', 'LocationID', 'Description', 'Product_Hierarchy',
                'Gross_Weight', 'Net_Weight', 'Delivering_Plant', 'MRP_Type', 'MRP_Controller', 'Lot_Sizing_Procedure',
                'In_House_Production', 'Schedmargin', 'Strategy_Group', 'Availability_Check', 'Production_Supervisor',
                'Production_Scheduling_Profile', 'metal_tag_comment_ict', 'metal_tag_comment_comp_des', 'hose_ict',
                'hose_comp', 'hose_qty', 'Stretch Factor', 'ftg1_ict', 'ftg1_comp', 'ftg1_qty', 'Ftg1_D', 'ftg2_ict',
                'ftg2_comp', 'ftg2_qty', 'Ftg2_D', 'socket_ict', 'socket_comp', 'socket_qty', 'sleeve_ict', 'sleeve_comp',
                'sleeve_qty', 'clamp_ict', 'clamp_comp', 'clamp_qty', 'ziptie_ict', 'ziptie_comp', 'ziptie_qty', 'oring1_ict',
                'oring1_comp', 'oring1_qty', 'oring2_ict', 'oring2_comp', 'oring2_qty', 'flange1_ict', 'flange1_comp',
                'flange1_qty', 'flange2_ict', 'flange2_comp', 'flange2_qty', 'cap1_ict', 'cap1_comp', 'cap1_qty', 'cap2_ict',
                'cap2_comp', 'cap2_qty', 'oal_comment_ict', 'oal_comment_comp_des', 'cutlength_comment_ict',
                'cutlength_comment_comp_des', 'sleeve_comment_ict', 'sleeve_comment_comp_des', 'phase_angle_comment_ict',
                'phase_angle_comp_des', 'Hose_series', 'Hose_size', 'Fitting_series', 'Fittings_end_type_1',
                'Fitting_angle_shape_1', 'Fitting_end_size_1', 'Fittings_end_type_2', 'Fitting_angle_shape_2',
                'Fitting_end_size_2', 'Sleeve_coil_series', 'Thread_size_1', 'Thread_size_2', 'Overall_length_MM',
                'Fitting_phase_angle_degree', 'Brand', 'sub_brand', 'input_field', 'input_field2'
            ]

            column_index = {}

            # Populate the dictionary
            for col in columns_to_track:
                if col in df.columns:
                    column_index[col] = df.columns.get_loc(col)
                else:
                    print(f"Column '{col}' not found in the DataFrame.")



            # uniq_key_value = "314981Mudassir Shaikh92716118"    
            #uniq_key_value = Uniq_key

            df["Uniq Key"] = df["Uniq Key"].astype(str)
            df["Uniq Key"] = df["Uniq Key"].str.strip()
            Uniq_Key_row_index = df.index[df["Uniq Key"] == uniq_key_value].tolist()

            # # print(df.iloc[Uniq_Key_row_index,column_index['Fitting_angle_shape_1']])


            #priniting all values needed for SAP
            if not Uniq_Key_row_index:
                print("Provided uniq_key not found in the 'Uniq_Key' column.")
                print("Please check Uniq_Key and try again")
                exit()
            else:
                Uniq_Key_row_index = Uniq_Key_row_index[-1]  # Last matching index
                print("Uniq_Key matched; continuing SAP automation")
















            # customer_material_number = "92670176"

            
            # # try:
            # #     customer_material_number = str(int(float(customer_material_number)))
            # # except ValueError:
            # #     customer_material_number = str(customer_material_number)  # fallback to raw string


            # row_index = df.index[df["Customer_Material"].astype(str) == str(customer_material_number)]
            # print(type(customer_material_number))
            # # row_index = df.index[df["Customer_Material"] == customer_material_number].tolist()
            # print(row_index)

            

            # if not row_index.empty:
            #     print(f"Row index is: {row_index[0]}")
 

            #     if df.iloc[row_index[0], 2] == "":
            #         df.iloc[row_index[0], 2] = int(12345679)
            #         df.to_excel(file_url, index=False)

            #         print("Done, excel updated")

            #     else:
            #         pass
            #         # print("not empty")
            # else:
            #     pass
            # # row_index_list = row_index.tolist()

            # # if row_index_list:
            # #     print(f"Row index is: {row_index_list[0]}")
            # # else:
            # #     print("Value not found.")


            # column_name_index = {col: idx for idx, col in enumerate(df.columns)}
            # print(column_name_index)

            # location_id_index = column_name_index['LocationID']
            # row_index = 3
            # location_id_value = df.iloc[row_index, location_id_index]

            # # Print the value
            # print(f"LocationID value at row {row_index}: {location_id_value}")

            # # customer_material_value = df.iloc[row_index, customer_material_index]


            # # customer_material_number = str(int(float(df.iloc[i, 1])))
            # customer_material_number = str((df.iloc[i, 1]))
            # print(customer_material_number)


            Customer_Material = df.iloc[Uniq_Key_row_index, column_index['Customer_Material']]
            try:
                Customer_Material = int(Customer_Material) if isinstance(Customer_Material, float) and Customer_Material.is_integer() else Customer_Material
            except:
                pass

            print("Customer material resolved")




            # try:
            #     # Check if the variable Customer_Material is of type float
            #     if isinstance(Customer_Material, float):
            #         # Check if the float is actually a whole number (i.e., like 92716118.0)
            #         if Customer_Material.is_integer():
            #             # If it's a whole number float, convert it to int
            #             Customer_Material = int(Customer_Material)
            #         else:
            #             # If it's a decimal float (like 92716118.5), keep it as is
            #             Customer_Material = Customer_Material
            #     else:
            #         # If it's not a float (maybe it's already a string or int), leave it as is
            #         Customer_Material = Customer_Material
            # except Exception as e:
            #     # If any unexpected error happens, just skip conversion
            #     # You can print or log the error if needed: print(f"Error: {e}")
            #     pass


            Material_from_database = df.iloc[Uniq_Key_row_index, column_index['Material']]


            if Material_from_database == "":
                Material_from_database = "D121"
            else:
                try:
                    Material_from_database = int(Material_from_database) if isinstance(Material_from_database, float) and Material_from_database.is_integer() else Material_from_database
                    print(f'Danfoss Material number: "{Material_from_database}" already exists in Database, skipping IT.mds')
                    Dandoss_Material_number = str(Material_from_database)
                    page_flags["page2"] = False
                except:
                    pass


            # Check if page1 should be opened
            if page_flags["page1"]:
                # print(f"Opening page1 - {urls['page1']}")
                page1 = context.new_page()  # Create a new page in the context
                page1.goto(urls["page1"])

                page1.wait_for_load_state("load")

                #Checking if Danfoss logo is visble or not
                MAX_ATTEMPTS = 5
                attempt = 0
                success = False

                while attempt < MAX_ATTEMPTS:
                    try:
                        page1.wait_for_selector("#shell-header-icon", timeout=20000)
                        success = True

                        break
                    except TimeoutError:
                        page1.goto(urls["page1"]) #it.mds
                        attempt += 1
                if not success:
                    print("SAP is slow and failed to load the it.mds after multiple attempts. Exiting. " \
                    "Please try after sometime or set-up Manually.")
                    browser.close()


                # page1.wait_for_timeout(10000)  # Wait for 10 seconds
                if previous_page:
                    previous_page.close()
                previous_page = page1  # Set the current page as the previous page  





            # Check if page2 should be opened
            if page_flags["page2"]:
                # print(f"Opening page2 - {urls['page2']}")
                page2 = context.new_page()
                page2.goto(urls["page2"])
                page2.wait_for_load_state("load")


                # if previous_page:
                #     previous_page.close()
                # previous_page = page2



                # #It.mds- General
                # page2.goto(urls["page2"])
                # page2.wait_for_load_state("load")

                attempt = 0
                success = False
                iframe_selector = "iframe#application-itmds-create-iframe"
                

                while attempt < MAX_ATTEMPTS:
                    try:
                        page2.wait_for_selector(iframe_selector, state="visible", timeout=20000)
                        frame = page2.frame_locator(iframe_selector)
                        subtype = frame.get_by_label("SubType")
                        subtype.wait_for(state="visible", timeout=10000)
                        
                        success = True
                        break

                    except TimeoutError:
                        page2.goto(urls["page2"])
                        attempt += 1



                if not success:
                    print("SAP is slow and failed to load the it.mds after multiple attempts. Exiting. " \
                    "Please try after sometime or set-up Manually.")
                    browser.close()

                if previous_page:
                    previous_page.close()
                previous_page = page2



                subtype.click()
                subtype_input = frame.locator('div.lsListbox__value', has_text="Danfoss Material (ZDAN)")
                subtype_input.wait_for(state="visible", timeout=10000)
                subtype_input.click()

                Objectnumber = frame.get_by_label("Objectnumber")

                # checking if we have already taken 11M series number or not.
                # if df.iloc[i, 2] == "":
                #     material_number = "D120"
                # else:
                #     material_number = int(float(df.iloc[i, 2]))

                time.sleep(2)
                Objectnumber.fill(str(Material_from_database))

                page2.keyboard.press("Enter")
                time.sleep(2)


                for attempt in range(2):
                    Dandoss_Material_number = Objectnumber.input_value()
                    
                    # Ensure it's a string and check the conditions
                    if (Dandoss_Material_number.isdigit() and 
                        len(Dandoss_Material_number) == 8 and 
                        (Dandoss_Material_number.startswith("11") or Dandoss_Material_number.startswith("12"))):
                        
                        break  # Exit the loop if valid

                    else:
                        Objectnumber = frame.get_by_label("Objectnumber")
                        Objectnumber.click()
                        time.sleep(2)
                        page2.keyboard.press("Enter")





                LocationID = frame.get_by_label("LocationID")
                LocationID.click()
                
                LocationID_from_database = df.iloc[Uniq_Key_row_index,column_index["LocationID"]]

                if NA :
                    LocationID_input = frame.locator('div.lsListbox__value', has_text=str(LocationID_from_database)) #NA
                else:
                    LocationID_input = frame.locator('div.lsListbox__value', has_text=str(LocationID_from_database)) #EMEA

                # print(LocationID_from_database)

                LocationID_input.click()

                langauge_description = frame.locator("span[role='textbox'][ct='CBS'][lsdata*='FREETEXT']").nth(1)
                langauge_description.click()

                Description_from_database = df.iloc[Uniq_Key_row_index,column_index["Description"]]

                page2.keyboard.type(str(Description_from_database))   #Added for CNH PA)  #Added for CNH PA
                # page.keyboard.type("HOSE ASSY, AER-P, R13, ORS-FNS, ORS-F")  

                page2.keyboard.press("Enter")


                time.sleep(5)










                
                # #It.mds- Global
                time.sleep(2)

                Global_Tab = frame.get_by_role("tab", name="Global  ( * )")
                Global_Tab.click()

                attempt = 0
                success = False

                while attempt < MAX_ATTEMPTS:
                    try:
                        Product_Hierarchy = frame.get_by_role("textbox", name="Product Hierarchy ( BASIC )")
                        Product_Hierarchy.wait_for(state="visible", timeout=15000)

                        if Product_Hierarchy.is_visible() and Product_Hierarchy.is_enabled():
                            success = True
                            break
                        else:
                            raise Exception("Product Hierarchy is visible but not enabled.")

                    except (TimeoutError, Exception) as e:
                        Global_Tab.click()
                        attempt += 1

                if not success:
                    print("Failed to detect Product Hierarchy textbox after 3 attempts. Exiting.")
                    frame.page.context.browser.close()

                Product_Hierarchy.click()

                Product_Hierarchy_from_database = df.iloc[Uniq_Key_row_index,column_index["Product_Hierarchy"]]
                Product_Hierarchy.fill(str(Product_Hierarchy_from_database))



                Base_Unit_Of_Measure = frame.get_by_role("textbox", name="Base Unit Of Measure ( BASIC )")
                Base_Unit_Of_Measure.fill("PC")

                Lab_Office = frame.get_by_role("textbox", name="Lab/Office ( BASIC )")
                Lab_Office.fill("D07")


                Material_Group = frame.get_by_role("textbox", name="Material Group ( PROCURE )")
                Material_Group.fill("170101")
                page2.keyboard.press("Enter")

                # if df.iloc[i, 6] == "":
                #     pass
                # else:
                #     Gross_Weight = frame.get_by_role("textbox", name="Gross Weight ( BASIC )")
                #     Gross_Weight.click()
                #     time.sleep(1)
                #     Gross_Weight.clear()
                #     time.sleep(1)
                #     Gross_Weight_value = str(df.iloc[i, 6])
                #     Gross_Weight.fill(str(Gross_Weight_value))
                #     time.sleep(1)
                #     page2.keyboard.press("Enter")




                # if df.iloc[i, 7] == "":
                #     pass
                # else:
                #     Net_Weight = frame.get_by_role("textbox", name="Net Weight ( BASIC )")
                #     Net_Weight.click()
                #     time.sleep(1)
                #     Net_Weight.clear()
                #     time.sleep(1)
                #     Net_Weight_value = str(df.iloc[i, 7])
                #     Net_Weight.fill(str(Net_Weight_value))
                #     time.sleep(1)
                #     page2.keyboard.press("Enter")














                #Local Tab
                time.sleep(5)
                Local_Tab = frame.get_by_role("tab", name="Local  ( * )")
                Local_Tab.wait_for(state="visible", timeout=15000)
                Local_Tab.click()

                attempt = 0
                success = False

                while attempt < MAX_ATTEMPTS:
                    
                    time.sleep(5)
                    try:
                        print(attempt)
                        # Source_PROD_ENG = frame.get_by_role("textbox", name="Source (PROD_ENG)")
                        Source_PROD_ENG = frame.get_by_role("textbox", name="Source (PROD_ENG) Required")
                        
                        # Source_PROD_ENG = frame.get_by_label("Source (PROD_ENG) Required")
                        # time.sleep(20)
                        Source_PROD_ENG.wait_for(state="visible", timeout=20000)
                        # print(Source_PROD_ENG.is_visible())
                        # print(Source_PROD_ENG.is_enabled())

                        if Source_PROD_ENG.is_visible():# and Source_PROD_ENG.is_enabled():
                            print("Reaching here")
                            success = True
                            break
                        else:
                            # print("here?")
                            raise Exception("Source_PROD_ENG is visible but not enabled.")
                            

                    except (TimeoutError, Exception) as e:
                        Local_Tab.click()
                        # frame.page.wait_for_timeout(1000)
                        attempt += 1

                if not success:
                    print("Failed to detect Source_PROD_ENG textbox after 3 attempts. Exiting.")
                    page2.pause()
                    frame.page.context.browser.close()

                Source_PROD_ENG.click()
                Source_PROD_ENG.type("In-house")
                time.sleep(2)

                Val_Type_PROD_ENG = frame.get_by_role("textbox", name="Val. Type (PROD_ENG)")
                Val_Type_PROD_ENG.wait_for(state="visible", timeout=15000)
                Val_Type_PROD_ENG.click()
                time.sleep(2)
                Val_Type_PROD_ENG.click()
                time.sleep(2)
                Val_Type_PROD_ENG.type("Finished Material")

                time.sleep(2)

                time.sleep(2)                
                if NA:
                    Delivering_Plant_SALES = frame.get_by_role("textbox", name="Delivering Plant (SALES)")
                    Delivering_Plant_SALES.click()
                    time.sleep(2)
                    Delivering_Plant_SALES.click()
                    Delivering_Plant_from_database = df.iloc[Uniq_Key_row_index,column_index["Delivering_Plant"]]
                    Delivering_Plant_SALES.fill(str(Delivering_Plant_from_database))
                    time.sleep(2)
                    page2.keyboard.press("Enter")
                    time.sleep(2)
                    page2.keyboard.press("Enter")
                    time.sleep(1)

                time.sleep(2)
                if NA:
                    Critical_Part_PROCURE = frame.get_by_role("textbox", name="Critical Part (PROCURE)")
                    Critical_Part_PROCURE.clear()
                    time.sleep(1)
                    Critical_Part_PROCURE.type("X")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    Country_Of_Origin_PROCURE = frame.get_by_role("textbox", name="Country Of Origin (PROCURE)")
                    Country_Of_Origin_PROCURE.click()
                    time.sleep(2)
                    Country_Of_Origin_PROCURE.clear()
                    time.sleep(2)
                    Country_Of_Origin_PROCURE.type("US")
                    time.sleep(1)
                    page2.keyboard.press("Enter")
                    

                time.sleep(2)
                if NA:
                    Region_Of_Origin_PROCURE = frame.get_by_role("textbox", name="Region Of Origin (PROCURE)")
                    Region_Of_Origin_PROCURE.click()
                    time.sleep(1)
                    Region_Of_Origin_PROCURE.clear()
                    time.sleep(1)
                    Region_Of_Origin_PROCURE.type("OH")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    MRP_Group_PROD_ENG = frame.get_by_role("textbox", name="MRP Group (PROD_ENG)")
                    MRP_Group_PROD_ENG.type("Z999")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    MRP_Type_PROD_ENG = frame.get_by_role("textbox", name="MRP Type (PROD_ENG)")
                    MRP_Type_PROD_ENG.clear()
                    time.sleep(2)

                    MRP_Type_from_database = df.iloc[Uniq_Key_row_index,column_index["MRP_Type"]]
                    MRP_Type_PROD_ENG.fill(str(MRP_Type_from_database))    

                    # MRP_Type_PROD_ENG.type("PD")
                    time.sleep(2)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                MRP_Controller_PROD_ENG = frame.get_by_role("textbox", name="MRP Controller (PROD_ENG)")
                MRP_Controller_PROD_ENG.click()
                time.sleep(1)
                MRP_Controller_PROD_ENG.clear()
                time.sleep(2)

                MRP_Controller_from_database = df.iloc[Uniq_Key_row_index,column_index["MRP_Controller"]]
  

                if NA:
                    MRP_Controller_PROD_ENG.fill(str(MRP_Controller_from_database))    
                    # MRP_Controller_PROD_ENG.type("Z6Y")
                    time.sleep(1)
                    page2.keyboard.press("Enter")
                else:
                    MRP_Controller_PROD_ENG.fill(str(MRP_Controller_from_database))    
                    # MRP_Controller_PROD_ENG.type("ZFX")      # EMEA
                    time.sleep(2)
                    page2.keyboard.press("Enter")
                    


                time.sleep(2)
                if NA:
                    Lot_Sizing_Procedure_PROD_ENG = frame.get_by_role("textbox", name="Lot Sizing Procedure (PROD_ENG)")
                    # Lot_Sizing_Procedure_PROD_ENG.clear()
                    Lot_Sizing_Procedure_PROD_ENG.click()
                    time.sleep(1)
                    Lot_Sizing_Procedure_from_database = df.iloc[Uniq_Key_row_index,column_index["Lot_Sizing_Procedure"]]
                    Lot_Sizing_Procedure_PROD_ENG.type(str(Lot_Sizing_Procedure_from_database))
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)   
                if NA:
                    Backflush_PROD_PLAN = frame.get_by_role("textbox", name="Backflush (PROD_PLAN)")
                    Backflush_PROD_PLAN.clear()
                    time.sleep(1)
                    Backflush_PROD_PLAN.type("1")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    Prod_Stor_Location_PROD_ENG = frame.get_by_role("textbox", name="Prod. Stor. Location (PROD_ENG)")
                    Prod_Stor_Location_PROD_ENG.clear()
                    time.sleep(1)
                    Prod_Stor_Location_PROD_ENG.type("VWWP")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                In_House_Production_PROD_ENG = frame.get_by_role("textbox", name="In-House Production (PROD_ENG)")
                In_House_Production_PROD_ENG.click()
                time.sleep(1)
                In_House_Production_PROD_ENG.clear()
                time.sleep(1)
                In_House_Production_from_database = df.iloc[Uniq_Key_row_index,column_index["In_House_Production"]]

                try:
                    In_House_Production_from_database = int(In_House_Production_from_database) if isinstance(In_House_Production_from_database, float) and In_House_Production_from_database.is_integer() else In_House_Production_from_database
                except:
                    pass



                if NA:
                    In_House_Production_PROD_ENG.type(str(In_House_Production_from_database))
                    # In_House_Production_PROD_ENG.type("10")
                    page2.keyboard.press("Enter")
                    time.sleep(1)
                    page2.keyboard.press("Enter")                
                else:
                    In_House_Production_PROD_ENG.type(str(In_House_Production_from_database))
                    # In_House_Production_PROD_ENG.type("3")    #EMEA
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    Schedmargin_PROD_ENG = frame.get_by_role("textbox", name="Schedmargin (PROD_ENG)")
                    # Schedmargin_PROD_ENG.clear()
                    Schedmargin_PROD_ENG.click()
                    time.sleep(1)

                    Schedmargin_from_database = df.iloc[Uniq_Key_row_index,column_index["Schedmargin"]]
                    Schedmargin_PROD_ENG.type(str(Schedmargin_from_database))


                    # Schedmargin_PROD_ENG.type("Z00")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    Strategy_Group_PROD_PLAN = frame.get_by_role("textbox", name="Strategy Group (PROD_PLAN)")
                    # Strategy_Group_PROD_PLAN.clear()
                    Strategy_Group_PROD_PLAN.click()
                    time.sleep(1)

                    Strategy_Group_from_database = df.iloc[Uniq_Key_row_index,column_index["Strategy_Group"]]
                    Strategy_Group_PROD_PLAN.type(str(Strategy_Group_from_database))

                    # Strategy_Group_PROD_PLAN.type("Z6")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    Availability_Check_PROD_ENG = frame.get_by_role("textbox", name="Availability Check (PROD_ENG)")
                    Availability_Check_PROD_ENG.clear()
                    time.sleep(1)

                    Availability_Check_from_database = df.iloc[Uniq_Key_row_index,column_index["Availability_Check"]]
                    Availability_Check_PROD_ENG.type(str(Availability_Check_from_database))

                    # Availability_Check_PROD_ENG.type("XX")
                    time.sleep(1)
                    page2.keyboard.press("Enter")

                time.sleep(2)
                if NA:
                    pass
                else:
                    Individual_Coll_PROD_ENG = frame.get_by_role("textbox", name="Individual/Coll. (PROD_ENG)")   #EMEA
                    Individual_Coll_PROD_ENG.click()
                    time.sleep(1)
                    Individual_Coll_PROD_ENG.clear()   #EMEA
                    Individual_Coll_PROD_ENG.type("2")   #EMEA
                    time.sleep(1)    #EMEA
                    page2.keyboard.press("Enter")                
                    

                time.sleep(2)
                Production_Supervisor_PROD_ENG = frame.get_by_role("textbox", name="Production Supervisor (PROD_ENG)")
                Production_Supervisor_PROD_ENG.click()
                time.sleep(1)
                Production_Supervisor_PROD_ENG.clear()
                time.sleep(2)

                Production_Supervisor_from_database = df.iloc[Uniq_Key_row_index,column_index["Production_Supervisor"]]

                if NA:
                    Production_Supervisor_PROD_ENG.type(str(Production_Supervisor_from_database))
                    # Production_Supervisor_PROD_ENG.type("HFD")
                    page2.keyboard.press("Enter")

                else:
                    Production_Supervisor_PROD_ENG.type(str(Production_Supervisor_from_database))
                    # Production_Supervisor_PROD_ENG.type("M52")   #EMEA
                    time.sleep(2)
                    page2.keyboard.press("Enter")
                    time.sleep(1)

                time.sleep(2)
                if NA:
                    pass
                else:
                    Price_Unit_FINANCE = frame.get_by_role("textbox", name="Price Unit (FINANCE)")
                    Price_Unit_FINANCE.click()
                    time.sleep(1)
                    Price_Unit_FINANCE.clear()
                    Price_Unit_FINANCE.type("1000")   #EMEA
                    page2.keyboard.press("Enter")               
                    time.sleep(1)



                time.sleep(2)
                if NA:
                    Production_Scheduling_Profile_PROD_ENG = frame.get_by_role("textbox", name="Production Scheduling Profile (PROD_ENG)")
                    Production_Scheduling_Profile_PROD_ENG.clear()
                    time.sleep(1)

                    Production_Scheduling_Profile_from_database = df.iloc[Uniq_Key_row_index,column_index["Production_Scheduling_Profile"]]
                    Production_Scheduling_Profile_PROD_ENG.type(str(Production_Scheduling_Profile_from_database))

                    # Production_Scheduling_Profile_PROD_ENG.type("ZB0004")
                    time.sleep(1)
                    page2.keyboard.press("Enter")
                    time.sleep(3)




            #It.mds- Send Request

                success = False
                WAIT_SECONDS = 100

                poll_interval = 0.5  # seconds
                send_request_button = frame.get_by_role("button", name="Send Request")    # Wait for the "Send Request" button to be enabled and clickable
                start = time.time()
                while time.time() - start < WAIT_SECONDS:
                    try:
                        if send_request_button.is_visible():
                            # print("Send Request button is enabled. Clicking now...")
                            send_request_button.click()
                            time.sleep(1)
                            send_request_button.click()
                            success = True
                            
                            break
                    except Exception as e:
                        pass  # Ignore temporary issues like stale element

                    time.sleep(poll_interval)


                if not success:
                    print("Send Request button did not become enabled within 30 seconds.")
                    frame.page.context.browser.close()

                # print("Send button clicked")
                print("Danfoss Material Number: " + (Dandoss_Material_number))
                print((Dandoss_Material_number) + " It.mds is completed")


                #Updating Material number in excel file
                # workbook = load_workbook(file_url)
                # workbook.active
                # sheet = workbook.active
                # wb = load_workbook(file_url)
                # ws = wb.active

                df.iloc[Uniq_Key_row_index,column_index["Material"]] = Dandoss_Material_number
                # ws.cell(row=int(Uniq_Key_row_index), column=int(column_index["Material"]), value= Dandoss_Material_number)

                # Save back: SharePoint or local file
                if use_sharepoint:
                    buf = BytesIO()
                    df.to_excel(buf, index=False, engine='openpyxl')
                    upload_qhub_data(buf.getvalue())
                else:
                    df.to_excel(file_to_use, index=False)

                # print(type(Uniq_Key_row_index), type(column_index["Material"]), type(Dandoss_Material_number))


                # sheet(Uniq_Key_row_index,column_index["Material"]) = Dandoss_Material_number
                # wb.save(file_url)


                print("Danfoss Material Updated in Tracker")

                time.sleep(20)












































            if Customer_Material == "":
                print("There is no customer part number in database, skipping VB01")
                page_flags["page3"] = False
            else:
                pass


            # is customer_material is empty we can skip this as nothing to mentioned in VB01
            # Material_number = str(int(12055933))

            # Check if page4 should be opened
            if page_flags["page3"]:
                # print(f"Opening page3 - {urls['page3']}")
                page3 = context.new_page()
                page3.goto(urls["page3"])
                page3.wait_for_timeout(10000)
                if previous_page:
                    previous_page.close()
                previous_page = None



                MAX_ATTEMPTS =5
                attempt = 0
                success = False
                iframe_selector = "iframe#application-MaterialListingExclusion-create-iframe"

                while attempt < MAX_ATTEMPTS:
                    try:
                        page3.wait_for_selector(iframe_selector, state="visible", timeout=20000)
                        frame = page3.frame_locator(iframe_selector)
                        List_excl_filed = frame.locator('label:has-text("List/excl.type")')
                        List_excl_filed.wait_for(state="visible", timeout=10000)

                        success = True
                        break

                    except TimeoutError:
                        # page3.keyboard.press("Enter")
                        
                        # time.sleep(2)
                        # page3.goto(urls[page3])
                        page3.goto(urls["page3"])
                        # page1.goto(urls["page1"])
                        # time.sleep(5)
                        # page3.reload()
                        
                        attempt += 1

                if not success:
                    print("SAP is slow and failed to load the CS01 after 3 attempts.")
                    print("Please do VB01 manually for: "+ (Dandoss_Material_number) )
                    pass
                    # browser.close()



                List_excl_filed.click()
                time.sleep(3)

                page3.keyboard.type("Z003")
                time.sleep(2)
                page3.keyboard.press("Enter")




                material_customer_option = frame.locator("span:has-text('Material')").nth(0)
                material_customer_option.wait_for(state="visible", timeout=10000)
                material_customer_option.click()

                choose_button = frame.locator("div[title='Choose (Enter)']")   #choose button on pop up window
                choose_button.click()    
                time.sleep(2)

                material = frame.get_by_label("Material Required")
                material.wait_for(state="visible", timeout=10000)
                # material_field.type(str(df.iloc[1, 18]))   #Added for CNH Package

                material.fill(Dandoss_Material_number)  #12058925    12058950  12058951
                page3.keyboard.press("Enter")

                time.sleep(2)
                input_field = frame.locator('span.lsField__input[role="textbox"]').nth(0)
                input_field.click()

                ERP_ID1_from_database = df.iloc[Uniq_Key_row_index, column_index['input_field']]
                try:
                    ERP_ID1_from_database = int(ERP_ID1_from_database) if isinstance(ERP_ID1_from_database, float) and ERP_ID1_from_database.is_integer() else ERP_ID1_from_database
                except:
                    pass





                # if df.iloc[i, 86] == "":
                #     customer1_value = (df.iloc[i, 86])
                # else:
                #     customer1_value = int(float(df.iloc[i, 86]))

                page3.keyboard.type(str(ERP_ID1_from_database))   #Added for CNH Package
                # page3.keyboard.type(str(customer1_value))   #Added for CNH Package
                # page3.keyboard.type("7408828")

                page3.keyboard.press("Enter")

                time.sleep(2)

                ERP_ID2_from_database = df.iloc[Uniq_Key_row_index, column_index['input_field2']]
                try:
                    ERP_ID2_from_database = int(ERP_ID2_from_database) if isinstance(ERP_ID2_from_database, float) and ERP_ID2_from_database.is_integer() else ERP_ID2_from_database
                except:
                    pass




                if ERP_ID2_from_database == "":
                    pass
                else:
                    # customer2_value = int(float(df.iloc[i, 87]))

                    input_field = frame.locator('span.lsField__input[role="textbox"]').nth(1)  #EMEA
                    input_field.click()                               #EMEA
                    page3.keyboard.type(str(ERP_ID2_from_database))                    
                    # page3.keyboard.type(str(customer2_value))       #EMEA
                    page3.keyboard.press("Enter")                  #EMEA
                    time.sleep(2)                        

                Save_button = frame.get_by_role("button", name="Save")
                Save_button.wait_for(state="visible",timeout=10000)

                time.sleep(2)
                Save_button.click()
                Save_button.click()
                print(str(Dandoss_Material_number) + " VB01 is completed")
                
                time.sleep(5)


            j += 1

















































            # Check if page4 should be opened
            if page_flags["page4"]:
                # print(f"Opening page4 - {urls['page4']}")
                page4 = context.new_page()
                page4.goto(urls["page4"])
                # page4.wait_for_timeout(10000)
                if previous_page:
                    previous_page.close()
                previous_page = page4


                MAX_ATTEMPTS =3
                attempt = 0
                success = False
                iframe_selector = "iframe#application-BillOfMaterial-create-iframe"
                

                while attempt < MAX_ATTEMPTS:
                    try:
                        page4.wait_for_selector(iframe_selector, state="visible", timeout=30000)
                        frame = page4.frame_locator(iframe_selector)


                        material_field = frame.locator('input[title="Material Number"]')

                        material_field.wait_for(state="visible", timeout=10000)
                        # print("Reached here")
                        success = True
                        break

                    except TimeoutError:
                        # page4.keyboard.press("Enter")

                        # time.sleep(2)
                        
                        page4.goto(urls["page4"])
                        # time.sleep(5)
                        # page4.reload()
                        attempt += 1

                if not success:
                    print("SAP is slow and failed to load the CS01 after 3 attempts. Exiting.")
                    print("Please do CS01 manually for: "+ str(Dandoss_Material_number) )
                    pass
                    # browser.close()



                time.sleep(2)

                page4.keyboard.press("Enter")
                time.sleep(2)
                page4.keyboard.press("Enter")
                time.sleep(2)
                
                Plant_field = frame.locator('input[title="Plant"]')
                Plant_field.wait_for(state="visible", timeout=10000)
                time.sleep(2)
                Plant_field.click()
                time.sleep(2)
                

                # if NA:
                #     Plant_field_value = "J806"
                # else:
                #     Plant_field_value = "H803"

                # time.sleep(1)
                # Plant_field.clear()
                # time.sleep(1)
                # try:
                Plant_field.type(str(Delivering_Plant_from_database))
                time.sleep(2)
                page4.keyboard.press("Enter")
                BOM_Usage = frame.locator('input[title="BOM Usage"]')
                BOM_Usage.wait_for(state="visible", timeout=10000)
                time.sleep(2)
                BOM_Usage.click()
                BOM_Usage.type("1")
                page4.keyboard.press("Enter")
                time.sleep(2)
                page4.keyboard.press("Enter")
                # except TimeoutError:
                    # pass
                    # print("22222")
            #Metal tag comment
                # metal_tag_comment_ict = "T"

                metal_tag_comment_ict = df.iloc[Uniq_Key_row_index,column_index["metal_tag_comment_ict"]]
                # metal_tag_comment_ict = str(df.iloc[i, 18])   #Added for CNH Package

                # metal_tag_comment_comp_des = "Metal tag required"
                metal_tag_comment_comp_des = df.iloc[Uniq_Key_row_index,column_index["metal_tag_comment_comp_des"]]
                # metal_tag_comment_comp_des = str(df.iloc[i, 19])   #Added for CNH Package


            # #Hose
                # hose_ict = "L"
                hose_ict = str(df.iloc[Uniq_Key_row_index,column_index["hose_ict"]])
                # hose_ict = str(df.iloc[i, 20])   #Added for CNH Package

                hose_comp = str(df.iloc[Uniq_Key_row_index,column_index["hose_comp"]]) 
                # hose_comp = str(df.iloc[i, 21])   #Added for CNH Package

                hose_qty = str(df.iloc[Uniq_Key_row_index,column_index["hose_qty"]]) 
                # hose_qty = str(df.iloc[i, 22])    #Added for CNH Package


            #FTG1
                ftg1_ict = str(df.iloc[Uniq_Key_row_index,column_index["ftg1_ict"]])   #Added for CNH Package
                # ftg1_ict = str(df.iloc[i, 24])   #Added for CNH Package




                ftg1_comp = df.iloc[Uniq_Key_row_index,column_index["ftg1_comp"]]

                ftg1_comp = df.iloc[Uniq_Key_row_index,column_index["ftg1_comp"]]

                if ftg1_comp == "":
                    ftg1_comp = ""
                else:
                    ftg1_comp = str(ftg1_comp)   #Added for CNH Package


                # if df.iloc[i, 25] == "":
                #     ftg1_comp = ""
                # else:
                #     ftg1_comp = str(df.iloc[i, 25])   #Added for CNH Package


                ftg1_qty = df.iloc[Uniq_Key_row_index,column_index["ftg1_qty"]]
                if ftg1_qty =="":
                    ftg1_qty = ""
                else:
                    try:
                        ftg1_qty = int(ftg1_qty) if isinstance(ftg1_qty, float) and ftg1_qty.is_integer() else ftg1_qty
                    except:
                        pass



                # if df.iloc[i, 26] == "":
                #     ftg1_qty = ""
                # else:
                #     ftg1_qty = int(float(df.iloc[i, 26]))


            #FTG2


                ftg2_ict = str(df.iloc[Uniq_Key_row_index,column_index["ftg2_ict"]])   #Added for CNH Package
                # ftg2_ict = str(df.iloc[i, 28])   #Added for CNH Package


                ftg2_comp = df.iloc[Uniq_Key_row_index,column_index["ftg2_comp"]]

                if ftg2_comp == "":
                    ftg2_comp = ""
                else:
                    ftg2_comp = str(ftg2_comp)   #Added for CNH Package




                # if df.iloc[i, 29] == "":
                #     ftg2_comp = ""
                # else:
                #     ftg2_comp = str(df.iloc[i, 29])   #Added for CNH Package

                ftg2_qty = df.iloc[Uniq_Key_row_index,column_index["ftg2_qty"]]
                if ftg2_qty =="":
                    ftg2_qty = ""
                else:
                    try:
                        ftg2_qty = int(ftg2_qty) if isinstance(ftg2_qty, float) and ftg2_qty.is_integer() else ftg2_qty
                    except:
                        pass


                # if df.iloc[i, 30] == "":
                #     ftg2_qty = ""
                # else:
                #     ftg2_qty = int(float(df.iloc[i, 30]))            



            #Socket
                socket_ict = str(df.iloc[Uniq_Key_row_index,column_index["socket_ict"]])   #Added for CNH Package
                # socket_ict = str(df.iloc[i, 32])   #Added for CNH Package

                socket_comp = str(df.iloc[Uniq_Key_row_index,column_index["socket_comp"]]) 
                # socket_comp = str(df.iloc[i, 33])   #Added for CNH Package
                # socket_qty = str(df.iloc[i, 34])   #Added for CNH Package


                socket_qty = df.iloc[Uniq_Key_row_index,column_index["socket_qty"]]
                if socket_qty =="":
                    socket_qty = ""
                else:
                    try:
                        socket_qty = int(socket_qty) if isinstance(socket_qty, float) and socket_qty.is_integer() else socket_qty
                    except:
                        pass


                # if df.iloc[i, 34] == "":
                #     socket_qty = ""
                # else:
                #     socket_qty = int(float(df.iloc[i, 34]))



            #Sleeve
                sleeve_ict = str(df.iloc[Uniq_Key_row_index,column_index["sleeve_ict"]])  
                # sleeve_ict = str(df.iloc[i, 35])   #Added for CNH Package

                sleeve_comp = str(df.iloc[Uniq_Key_row_index,column_index["sleeve_comp"]]) 
                # sleeve_comp = str(df.iloc[i, 36])   #Added for CNH Package


                sleeve_qty = df.iloc[Uniq_Key_row_index,column_index["sleeve_qty"]]
                if sleeve_qty =="":
                    sleeve_qty = ""
                else:
                    sleeve_qty = str(sleeve_qty)




                # # sleeve_qty = str(df.iloc[i, 37])   #Added for CNH Package
                # if df.iloc[i, 37] == "":
                #     sleeve_qty = ""
                # else:
                #     sleeve_qty = str(df.iloc[i, 37])             



            #Clamps
                clamp_ict = str(df.iloc[Uniq_Key_row_index,column_index["clamp_ict"]]) 
                # clamp_ict = str(df.iloc[i, 38])   #Added for CNH Package

                clamp_comp = str(df.iloc[Uniq_Key_row_index,column_index["clamp_comp"]]) 
                # clamp_comp = str(df.iloc[i, 39])   #Added for CNH Package

                clamp_qty = df.iloc[Uniq_Key_row_index,column_index["clamp_qty"]]
                if clamp_qty =="":
                    clamp_qty = ""
                else:
                    try:
                        clamp_qty = int(clamp_qty) if isinstance(clamp_qty, float) and clamp_qty.is_integer() else clamp_qty
                    except:
                        pass



                # if df.iloc[i, 40] == "":
                #     clamp_qty = ""
                # else:
                #     clamp_qty = int(float(df.iloc[i, 40]))            


            #ZipTie
                ziptie_ict = str(df.iloc[Uniq_Key_row_index,column_index["ziptie_ict"]]) 
                # ziptie_ict = str(df.iloc[i, 41])   #Added for CNH Package

                ziptie_comp = str(df.iloc[Uniq_Key_row_index,column_index["ziptie_comp"]]) 
                # ziptie_comp = str(df.iloc[i, 42])   #Added for CNH Package


                ziptie_qty = df.iloc[Uniq_Key_row_index,column_index["ziptie_qty"]]
                if ziptie_qty =="":
                    ziptie_qty = ""
                else:
                    try:
                        ziptie_qty = int(ziptie_qty) if isinstance(ziptie_qty, float) and ziptie_qty.is_integer() else ziptie_qty
                    except:
                        pass




                # if df.iloc[i, 43] == "":
                #     ziptie_qty = ""
                # else:
                #     ziptie_qty = int(float(df.iloc[i, 43]))             




            #Oring1
                oring1_ict = str(df.iloc[Uniq_Key_row_index,column_index["oring1_ict"]])
                oring1_ict = str(df.iloc[i, 44])   #Added for CNH Package


                oring1_comp = str(df.iloc[Uniq_Key_row_index,column_index["oring1_comp"]])
                oring1_comp = str(df.iloc[i, 45])   #Added for CNH Package

                oring1_qty = df.iloc[Uniq_Key_row_index,column_index["oring1_qty"]]
                if oring1_qty =="":
                    oring1_qty = ""
                else:
                    try:
                        oring1_qty = int(oring1_qty) if isinstance(oring1_qty, float) and oring1_qty.is_integer() else oring1_qty
                    except:
                        pass





                # if df.iloc[i, 46] == "":
                #     oring1_qty = ""
                # else:
                #     oring1_qty = int(float(df.iloc[i, 46]))  




            #Oring2
                oring2_ict = str(df.iloc[Uniq_Key_row_index,column_index["oring2_ict"]])
                # oring2_ict = str(df.iloc[i, 47])   #Added for CNH Package

                oring2_comp = str(df.iloc[Uniq_Key_row_index,column_index["oring2_comp"]])
                # oring2_comp = str(df.iloc[i, 48])   #Added for CNH Package


                oring2_qty = df.iloc[Uniq_Key_row_index,column_index["oring2_qty"]]
                if oring2_qty =="":
                    oring2_qty = ""
                else:
                    try:
                        oring2_qty = int(oring2_qty) if isinstance(oring2_qty, float) and oring2_qty.is_integer() else oring2_qty
                    except:
                        pass



                # if df.iloc[i, 49] == "":
                #     oring2_qty = ""
                # else:
                #     oring2_qty = int(float(df.iloc[i, 49]))          
            
            #flange1
                flange1_ict = str(df.iloc[Uniq_Key_row_index,column_index["flange1_ict"]])
                # flange1_ict = str(df.iloc[i, 50])   #Added for CNH Package

                flange1_comp = str(df.iloc[Uniq_Key_row_index,column_index["flange1_comp"]])
                # flange1_comp = str(df.iloc[i, 51])   #Added for CNH Package
     
                flange1_qty = df.iloc[Uniq_Key_row_index,column_index["flange1_qty"]]
                if flange1_qty =="":
                    flange1_qty = ""
                else:
                    try:
                        flange1_qty = int(flange1_qty) if isinstance(flange1_qty, float) and flange1_qty.is_integer() else flange1_qty
                    except:
                        pass


                # if df.iloc[i, 52] == "":
                #     flange1_qty = ""
                # else:
                #     flange1_qty = int(float(df.iloc[i, 52]))          

            #flange2
                flange2_ict = str(df.iloc[Uniq_Key_row_index,column_index["flange2_ict"]])
                # flange2_ict = str(df.iloc[i, 53])   #Added for CNH Package

                flange2_comp = str(df.iloc[Uniq_Key_row_index,column_index["flange2_comp"]])
                # flange2_comp = str(df.iloc[i, 54])   #Added for CNH Package

                flange2_qty = df.iloc[Uniq_Key_row_index,column_index["flange2_qty"]]
                if flange2_qty =="":
                    flange2_qty = ""
                else:
                    try:
                        flange2_qty = int(flange2_qty) if isinstance(flange2_qty, float) and flange2_qty.is_integer() else flange2_qty
                    except:
                        pass


                # if df.iloc[i, 55] == "":
                #     flange2_qty = ""
                # else:
                #     flange2_qty = int(float(df.iloc[i, 55])) 


            #cap1
                cap1_ict = str(df.iloc[Uniq_Key_row_index,column_index["cap1_ict"]])
                # cap1_ict = str(df.iloc[i, 56])   #Added for CNH Package

                cap1_comp = str(df.iloc[Uniq_Key_row_index,column_index["cap1_comp"]])
                # cap1_comp = str(df.iloc[i, 57])   #Added for CNH Package


                cap1_qty = df.iloc[Uniq_Key_row_index,column_index["cap1_qty"]]
                if cap1_qty =="":
                    cap1_qty = ""
                else:
                    try:
                        cap1_qty = int(cap1_qty) if isinstance(cap1_qty, float) and cap1_qty.is_integer() else cap1_qty
                    except:
                        pass



                # if df.iloc[i, 58] == "":
                #     cap1_qty = ""
                # else:
                #     cap1_qty = int(float(df.iloc[i, 58]))         


            #cap2
                cap2_ict = str(df.iloc[Uniq_Key_row_index,column_index["cap2_ict"]])
                # cap2_ict = str(df.iloc[i, 59])   #Added for CNH Package

                cap2_comp = str(df.iloc[Uniq_Key_row_index,column_index["cap2_comp"]])
                # cap2_comp = str(df.iloc[i, 60])   #Added for CNH Package


                cap2_qty = df.iloc[Uniq_Key_row_index,column_index["cap2_qty"]]
                if cap2_qty =="":
                    cap2_qty = ""
                else:
                    try:
                        cap2_qty = int(cap2_qty) if isinstance(cap2_qty, float) and cap2_qty.is_integer() else cap2_qty
                    except:
                        pass



                # if df.iloc[i, 61] == "":
                #     cap2_qty = ""
                # else:
                #     cap2_qty = int(float(df.iloc[i, 61]))   




            #OAL comment
                oal_comment_ict = str(df.iloc[Uniq_Key_row_index,column_index["oal_comment_ict"]]) 
                # oal_comment_ict = str(df.iloc[i, 62])   #Added for CNH Package

                oal_comment_comp_des = str(df.iloc[Uniq_Key_row_index,column_index["oal_comment_comp_des"]])
                # oal_comment_comp_des = str(df.iloc[i, 63])   #Added for CNH Package


            #Cut length comment
                cutlength_comment_ict = str(df.iloc[Uniq_Key_row_index,column_index["cutlength_comment_ict"]])
                # cutlength_comment_ict = str(df.iloc[i, 64])   #Added for CNH Package

                cutlength_comment_comp_des = str(df.iloc[Uniq_Key_row_index,column_index["cutlength_comment_comp_des"]])
                # cutlength_comment_comp_des = str(df.iloc[i, 65])   #Added for CNH Package


            #Sleeve Length Comment
                sleeve_comment_ict = str(df.iloc[Uniq_Key_row_index,column_index["sleeve_comment_ict"]])
                # sleeve_comment_ict = str(df.iloc[i, 66])   #Added for CNH Package

                sleeve_comment_comp_des = str(df.iloc[Uniq_Key_row_index,column_index["sleeve_comment_comp_des"]])
                # sleeve_comment_comp_des = str(df.iloc[i, 67])   #Added for CNH Package



            #Phase angle comment
                phase_angle_comment_ict = str(df.iloc[Uniq_Key_row_index,column_index["phase_angle_comment_ict"]])
                # phase_angle_comment_ict = str(df.iloc[i, 68])   #Added for CNH Package

                phase_angle_comp_des = str(df.iloc[Uniq_Key_row_index,column_index["phase_angle_comp_des"]])
                # phase_angle_comp_des = str(df.iloc[i, 69])   #Added for CNH Package



                # #Component 1
                ICt = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]')
                bom_line = 1
                formatted_bom_line = f"00{bom_line}0"
                # --- Metal tag comment (T) ---
                if metal_tag_comment_ict.strip():
                    item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(metal_tag_comment_ict)
                    page4.keyboard.press("Enter")

                    Line_1 = frame.locator('input[name="InputField"][title="BOM Item Text (Line 1)"]')
                    Line_1.click()
                    Line_1_value = metal_tag_comment_comp_des
                    Line_1.type(Line_1_value)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"









            #     # --- Hose (L) ---   
                if bom_line == 2:
                    if hose_ict.strip():
                        # Item = frame.locator('//span[@role="textbox" and text()="0020"]')
                        Item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                        Item.click()
                        page4.keyboard.press("Tab")
                        time.sleep(1)
                        page4.keyboard.type(hose_ict)
                        time.sleep(1)
                        page4.keyboard.press("Tab")
                        time.sleep(1)
                        page4.keyboard.type(hose_comp)
                        page4.keyboard.press("Enter")

                        Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                        Quantity.wait_for(state="visible",timeout=10000)
                        Quantity.click()
                        Quantity.type(hose_qty)
                        page4.keyboard.press("Enter")
                        bom_line += 1
                        formatted_bom_line = f"00{bom_line}0"

                else:
                    if hose_ict.strip():
                        print(ICt.count())
                        item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                        item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                        item.wait_for(state="visible",timeout=10000)
                        
                        item.click()
                        
                        time.sleep(1)
                        
                        page4.keyboard.press("Tab")
                        time.sleep(1)
                        page4.keyboard.type(hose_ict)
                        time.sleep(1)

                        # print(item)
                        page4.keyboard.press("Tab")
                        time.sleep(1)
                        page4.keyboard.type(hose_comp)
                        page4.keyboard.press("Enter")

                        Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                        Quantity.wait_for(state="visible",timeout=10000)
                        Quantity.click()
                        Quantity.type(hose_qty)
                        page4.keyboard.press("Enter")
                        bom_line += 1
                        formatted_bom_line = f"00{bom_line}0"

                    






                if ftg1_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ftg1_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ftg1_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(ftg1_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"










                if ftg2_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ftg2_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ftg2_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(ftg2_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"









                if socket_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(socket_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(socket_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(socket_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"










                if sleeve_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(sleeve_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(sleeve_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(sleeve_qty)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    page4.mouse.wheel(0, 800)








                if clamp_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(clamp_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(clamp_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(clamp_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    page4.mouse.wheel(0, 800)






                if ziptie_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ziptie_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(ziptie_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(ziptie_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    page4.mouse.wheel(0, 800)



                if oring1_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(oring1_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(oring1_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(oring1_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    page4.mouse.wheel(0, 800)





                if oring2_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(oring2_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(oring2_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(oring2_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    page4.mouse.wheel(0, 800)





                if flange1_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(flange1_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(flange1_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(flange1_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"



                if flange2_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(flange2_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(flange2_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(flange2_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    if bom_line > 8:
                        page4.mouse.wheel(0, 800)






                if cap1_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(cap1_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(cap1_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(cap1_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    if bom_line > 8:
                        page4.mouse.wheel(0, 800)


                if cap2_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(cap2_ict)
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(cap2_comp)
                    page4.keyboard.press("Enter")

                    Quantity = frame.locator('input[name="InputField"][title="Component Quantity"]')
                    Quantity.wait_for(state="visible",timeout=10000)
                    Quantity.click()
                    Quantity.type(str(cap2_qty))
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    formatted_bom_line = f"00{bom_line}0"
                    if bom_line > 8:
                        page4.mouse.wheel(0, 800)
                




                if oal_comment_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(oal_comment_ict)
                    page4.keyboard.press("Enter")

                    Line_1 = frame.locator('input[name="InputField"][title="BOM Item Text (Line 1)"]')
                    Line_1.click()
                    Line_1_value = oal_comment_comp_des
                    Line_1.type(Line_1_value)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    if bom_line < 10:
                        formatted_bom_line = f"00{bom_line}0"
                    else:
                        page4.mouse.wheel(0, 800)
                        formatted_bom_line = f"0{bom_line}0"
                    





                if cutlength_comment_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(cutlength_comment_ict)
                    page4.keyboard.press("Enter")

                    Line_1 = frame.locator('input[name="InputField"][title="BOM Item Text (Line 1)"]')
                    Line_1.click()
                    Line_1_value = cutlength_comment_comp_des
                    Line_1.type(Line_1_value)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    if bom_line < 10:
                        formatted_bom_line = f"00{bom_line}0"
                    else:
                        page4.mouse.wheel(0, 800)
                        formatted_bom_line = f"0{bom_line}0"







                if sleeve_comment_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(sleeve_comment_ict)
                    page4.keyboard.press("Enter")

                    Line_1 = frame.locator('input[name="InputField"][title="BOM Item Text (Line 1)"]')
                    Line_1.click()
                    Line_1_value = sleeve_comment_comp_des
                    Line_1.type(Line_1_value)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    if bom_line < 10:
                        formatted_bom_line = f"00{bom_line}0"
                    else:
                        page4.mouse.wheel(0, 800)
                        formatted_bom_line = f"0{bom_line}0"









                if phase_angle_comment_ict.strip():

                    item = frame.locator(f'//span[@role="textbox" and text()="{formatted_bom_line}"]')
                    # item = frame.locator('//input[@role="textbox" and @type="text" and @name="InputField"]').nth(ICt.count()-1)   #Item 0010
                    # item = frame.locator('//span[@aria-haspopup="true" and @role="textbox"]').nth(0)
                    item.wait_for(state="visible",timeout=10000)
                    item.click()
                    time.sleep(1)
                    page4.keyboard.press("Tab")
                    time.sleep(1)
                    page4.keyboard.type(phase_angle_comment_ict)
                    page4.keyboard.press("Enter")

                    Line_1 = frame.locator('input[name="InputField"][title="BOM Item Text (Line 1)"]')
                    Line_1.click()
                    Line_1_value = phase_angle_comp_des
                    Line_1.type(Line_1_value)
                    page4.keyboard.press("Enter")
                    bom_line += 1
                    if bom_line < 10:
                        formatted_bom_line = f"00{bom_line}0"
                    else:
                        page4.mouse.wheel(0, 800)
                        formatted_bom_line = f"0{bom_line}0"


                Save_button = frame.get_by_role("button", name="Save")
                Save_button.wait_for(state="visible",timeout=10000)
                Save_button.click()
                print(str(Dandoss_Material_number) + " CS01 is completed")
                time.sleep(7)
            j += 1

































            if page_flags["page5"]:

                page5 = context.new_page()
                page5.goto(urls["page5"])


                if previous_page:
                    previous_page.close()
                previous_page = page5


                MAX_ATTEMPTS =5
                attempt = 0
                success = False
                iframe_selector = "iframe#application-Classification-assignObjectToClasses-iframe"
                

                while attempt < MAX_ATTEMPTS:
                    try:

                        page5.wait_for_selector(iframe_selector, state="visible", timeout=15000)
                        frame = page5.frame_locator(iframe_selector)
                        class_type = frame.locator('input[name="InputField"][title="Class Type"]')

                        class_type.wait_for(state="visible", timeout=10000)

                        success = True
                        break

                    except TimeoutError:
                        # page5.keyboard.press("Enter")

                        # time.sleep(2)

                        page5.reload()
                        
                        page5.goto(urls["page5"])
                        # time.sleep(5)
                        # page5.reload()
                        attempt += 1

                if not success:
                    print("SAP is slow and failed to load the CL20N after 3 attempts. Exiting.")
                    print("Please do CL20N manually for: "+ str(Dandoss_Material_number) )
                    pass
                    # browser.close()

                class_type.fill("Z10")
                page5.keyboard.press("Enter")

                material_option = frame.locator("span:has-text('Material')").nth(0)
                material_option.wait_for(state="visible", timeout=10000)
                material_option.click()

                select_button = frame.locator("div[title='Copy']")   #tick button on pop up window
                select_button.click()    

                material = frame.get_by_label("Material Required")
                material.wait_for(state="visible", timeout=10000)

                material.click()
                time.sleep(1)
                material.fill("")
                time.sleep(1)
                material.fill(Dandoss_Material_number)
                time.sleep(1)
                page5.keyboard.press("Enter")


                time.sleep(1)

                # material.fill(updated_Material_number)  #12058925    12058950  12058951  


                # insert_row_button = frame.locator('[title="Insert Row"]')  # + icon
                insert_row_button = frame.locator("//div[contains(@class, 'lsButton') and @title='Insert Row']")
                insert_row_button.wait_for(state="visible", timeout=5000)
                insert_row_button.click()









            #CL20N- HA
                CL20N_element_1 = frame.locator('input[name="InputField"]').nth(4)
                CL20N_element_1.click()
                time.sleep(1)
                CL20N_element_1.fill("HA")
                time.sleep(1)
                page5.keyboard.press("Enter")
                page5.keyboard.press("Enter")
                time.sleep(1)




                def fill_field_new(label_text, input_value):
                    
                    # Try primary locator strategy
                    try:
                        locator_name = frame.get_by_text(label_text, exact= True)
                        
                    except TimeoutError:
                        print(f"Failed to locate locator_name for '{label_text}'.")
                        # browser.close()
                        return False

                    # Scroll and try to interact with the field
                    for o in range(20):  # Limit scroll attempts to avoid infinite loop
                    # while True:
                        # print(o)
                        
                        if locator_name.is_visible():
                            locator_name.click()
                            time.sleep(1)
                            page5.keyboard.press("Tab")
                            time.sleep(1)

                            if label_text == "Thread size 1":
                                time.sleep(1)
                                # print("Reached inside the tab loop")
                                page5.keyboard.press("Tab")
                                time.sleep(1)


                            time.sleep(1)
                            page5.keyboard.type(input_value)
                            time.sleep(1)
                            page5.keyboard.press("Enter")
                            time.sleep(1)
                            page5.keyboard.press("Enter")
                            time.sleep(1)
                            # print(label_text)
                            return True
                            # success = True
                        o +=1
                        page5.mouse.wheel(0, 800)
                        # print("Scrolling1")
                        page5.mouse.wheel(0, 800)
                        # print("Scrolling2")
                        page5.wait_for_timeout(1000)
                        time.sleep(2)

                    print(f"'{label_text}' field not visible after scrolling.")
                    browser.close()
                    return False










                Hose_series_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Hose_series"]])
                # Hose_series_value = str(df.iloc[i, 70])
                fill_field_new("Hose series", Hose_series_from_database)


                Hose_size_from_database = df.iloc[Uniq_Key_row_index,column_index["Hose_size"]]
                # Hose_size_value = df.iloc[i, 71]

                if str(Hose_size_from_database).strip():

                    if Hose_size_from_database == "" or Hose_size_from_database is None:
                        Hose_size_from_database = ""
                    try:
                        int_val = int(float(Hose_size_from_database))
                        Hose_size_from_database = f"{int_val:02d}"
                    except ValueError:
                        Hose_size_from_database= str(Hose_size_from_database)

                    fill_field_new("Hose size", Hose_size_from_database)



                Fitting_series_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Fitting_series"]])
                # Fitting_series_value = str(df.iloc[i, 72])

                if str(Fitting_series_from_database).strip():
                    fill_field_new("Fitting series", Fitting_series_from_database)



                Fittings_end_type_1_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Fittings_end_type_1"]])
                # Fittings_end_type_1_value = str(df.iloc[i, 73])

                if str(Fittings_end_type_1_from_database).strip():
                    fill_field_new("Fittings end type 1", Fittings_end_type_1_from_database)



                Fitting_angle_shape_1_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Fitting_angle_shape_1"]])
                # Fitting_angle_shape_1_value = str(df.iloc[i, 74])

                if str(Fitting_angle_shape_1_from_database).strip():
                    fill_field_new("Fitting angle shape 1", Fitting_angle_shape_1_from_database)




                Fitting_end_size_1_from_database = df.iloc[Uniq_Key_row_index,column_index["Fitting_end_size_1"]]
                # Fitting_end_size_1_value = df.iloc[i, 75]

                if str(Fitting_end_size_1_from_database).strip():

                    if Fitting_end_size_1_from_database == "" or Fitting_end_size_1_from_database is None:
                        Fitting_end_size_1_from_database = ""
                    try:
                        int_val = int(float(Fitting_end_size_1_from_database))
                        Fitting_end_size_1_from_database = f"{int_val:02d}"
                    except ValueError:
                        Fitting_end_size_1_from_database= str(Fitting_end_size_1_from_database)
                    fill_field_new("Fitting end size 1", Fitting_end_size_1_from_database)




                Fittings_end_type_2_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Fittings_end_type_2"]])
                # Fittings_end_type_2_value = str(df.iloc[i, 76])
                if str(Fittings_end_type_2_from_database).strip():
                    fill_field_new("Fittings end type 2", Fittings_end_type_2_from_database)




                Fitting_angle_shape_2_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Fitting_angle_shape_2"]])
                # Fitting_angle_shape_2_value = str(df.iloc[i, 77])
                if str(Fitting_angle_shape_2_from_database).strip():
                    fill_field_new("Fitting angle shape 2", Fitting_angle_shape_2_from_database)




                Fitting_end_size_2_from_database = df.iloc[Uniq_Key_row_index,column_index["Fitting_end_size_2"]]
                # Fitting_end_size_2_value = df.iloc[i, 78]
                if str(Fitting_end_size_2_from_database).strip():

                    if Fitting_end_size_2_from_database == "" or Fitting_end_size_2_from_database is None:
                        Fitting_end_size_2_from_database = ""
                    try:
                        int_val = int(float(Fitting_end_size_2_from_database))
                        Fitting_end_size_2_from_database = f"{int_val:02d}"
                    except ValueError:
                        Fitting_end_size_2_from_database= str(Fitting_end_size_2_from_database)
                    fill_field_new("Fitting end size 2", Fitting_end_size_2_from_database)




                Sleeve_coil_series_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Sleeve_coil_series"]])
                # Sleeve_coil_series_value = str(df.iloc[i, 79])
                if str(Sleeve_coil_series_from_database).strip():
                    fill_field_new("Sleeve coil series", Sleeve_coil_series_from_database)



                Thread_size_1_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Thread_size_1"]])
                # Thread_size_1_value = str(df.iloc[i, 80])
                if str(Thread_size_1_from_database).strip():
                    fill_field_new("Thread size 1", Thread_size_1_from_database)




                Thread_size_2_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Thread_size_2"]])
                # Thread_size_2_value = str(df.iloc[i, 81])
                if str(Thread_size_2_from_database).strip():
                    fill_field_new("Thread size 2", Thread_size_2_from_database)




                Overall_length_MM_from_database = df.iloc[Uniq_Key_row_index,column_index["Overall_length_MM"]]
                # Overall_length_MM_value = df.iloc[i, 82]
                if str(Overall_length_MM_from_database).strip():

                    if Overall_length_MM_from_database == "" or Overall_length_MM_from_database is None:
                        Overall_length_MM_from_database = ""
                    else:
                        Overall_length_MM_from_database= str(int(float(Overall_length_MM_from_database)))

                    fill_field_new("Overall length MM", Overall_length_MM_from_database)




                Fitting_phase_angle_degree_from_database = df.iloc[Uniq_Key_row_index,column_index["Fitting_phase_angle_degree"]]
                # Fitting_phase_angle_degree_value = df.iloc[i, 83]
                if str(Fitting_phase_angle_degree_from_database).strip():


                    if Fitting_phase_angle_degree_from_database == "" or Fitting_phase_angle_degree_from_database is None:
                        Fitting_phase_angle_degree_from_database = ""
                    else:
                        Fitting_phase_angle_degree_from_database= str(int(float(Fitting_phase_angle_degree_from_database)))

                    
                    fill_field_new("Fitting phase angle degree", Fitting_phase_angle_degree_from_database)





                Save_button = frame.get_by_role("button", name="Save")
                Save_button.click()
                # print("Save button clicked")



                
                #CL20N- GLOBAL
                material_option = frame.locator("span:has-text('Material')").nth(0)
                material_option.wait_for(state="visible", timeout=10000)
                material_option.click()
                time.sleep(1)
                page5.keyboard.press("Enter")






                MAX_ATTEMPTS = 3

                attempts = 0
                while attempts < MAX_ATTEMPTS:
                    time.sleep(2)
                    insert_row_button = frame.locator("//div[contains(@class, 'lsButton') and @title='Insert Row']").nth(0)
                    time.sleep(2)
                    try:
                        insert_row_button.wait_for(state="visible", timeout=5000)
                        insert_row_button.click()
                        time.sleep(1)
                        break  
                    except TimeoutError:
                        time.sleep(1)
                        Save_button = frame.get_by_role("button", name="Save")
                        Save_button.wait_for(state="visible", timeout=10000)
                        Save_button.click()
                        time.sleep(1)
                        Save_button.click()
                        attempts += 1
                        print(f"Attempt {attempts} failed. HA is setup and Global needs to be setup manually.")
                    time.sleep(2)





                # group = frame.get_by_role("group", name="Assignments")
                # insert_row_button = group.get_by_label("Insert Row")
                # insert_row_button.wait_for(state="visible", timeout=5000)
                # insert_row_button.click()


                CL20N_element_2 = frame.locator('input[name="InputField"]').nth(4)
                CL20N_element_2.click()
                time.sleep(1)
                CL20N_element_2.fill("GLOBAL")
                time.sleep(1)
                page5.keyboard.press("Enter")
                page5.keyboard.press("Enter")
                

                MAX_ATTEMPTS = 3
                GLOBAL_tab = frame.get_by_role("tab", name="GLOBAL")
                attempts = 0
                while attempts < MAX_ATTEMPTS:
                    time.sleep(1)
                    GLOBAL_tab.click()
                    time.sleep(2)
                    try:

                        Brand_from_database = str(df.iloc[Uniq_Key_row_index,column_index["Brand"]])
                        # Brand_value = str(df.iloc[i, 84])
                        # print(Brand_value)
                        fill_field_new("Brand",Brand_from_database)
                        break  
                    except TimeoutError:
                        attempts += 1
                        print(f"Attempt {attempts} failed. Trying again to click GLOBAL Tab...")
                    time.sleep(2)


                
                
                Sub_brand_from_database = str(df.iloc[Uniq_Key_row_index,column_index["sub_brand"]])
                if Sub_brand_from_database.strip():
                # Sub_brand_value = str(df.iloc[i, 85])
                    fill_field_new("Sub brand", Sub_brand_from_database)
                    

                time.sleep(1)

                Save_button = frame.get_by_role("button", name="Save")
                Save_button.wait_for(state="visible", timeout=10000)
                Save_button.click()
                time.sleep(1)
                Save_button.click()


                time.sleep(2)
                # Exit_button.click()
                print(str(Dandoss_Material_number) + " CL20N is completed")





            # Final cleanup: Close the last open page if any
            if previous_page:
                previous_page.close()
                print("Closed last page")


# Run the script
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Run SAP automation for a given Uniq_Key')
    parser.add_argument('--uniq_key', dest='uniq_key', required=True, help='Uniq_Key value to locate the row in the Excel file')
    parser.add_argument('--file', dest='file', required=False, help='Optional path to the QHUB Excel file (overrides default)')
    parser.add_argument('--sharepoint', action='store_true', default=False, help='Read/write the Excel file from SharePoint instead of a local path')
    args = parser.parse_args()
    main(uniq_key_value=args.uniq_key, file_path=args.file, use_sharepoint=args.sharepoint)
