import pandas as pd
import time
import pandas as pd
import os
import FreeSimpleGUI as sg
import sys
from datetime import datetime
import shutil
from tkinter.filedialog import askopenfilename
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver import EdgeOptions
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
import sys

#Upload Tracker

def Fill(PathReportTracker):
    
    to_Payment =  pd.read_excel(PathReportTracker,sheet_name="Week_Period Covered", usecols='B,D,G,H,I,K')
    
    DT2 = to_Payment.dropna()  
    DT2.reset_index(drop=True, inplace=True)
    DT2.rename(columns=DT2.iloc[0], inplace = True)
    DT2.drop(0, inplace=True)
    DT2.reset_index(drop=True, inplace=True)    
    print(DT2)
    datas = {}
    headers = ["Headnoter", "Product Code", "GST Exclusive Amount", "GST Amount", "GST Inclusive Amount", "Payment Terms"]

    data_list = []

    def add_numbers(numbers):
        return sum(numbers)

    def product_code(products):
        return ", ".join(list(dict.fromkeys(products)))

    def Payment_terms(payterms):
        return (list(dict.fromkeys(payterms)))

    
    for i, g in DT2.groupby(['Headnoter']):

        temp_product_code = []
        temp_GST_Exclusive_Amount = []
        tmp_Amount = []
        tmp_GST_Inclusive_Amount = []
        tmp_PaymentTerms = []
        
        for index, row in g.iterrows():
            headNoter_Name = row["Headnoter"]
            temp_product_code.append(row["Product Code"])
            temp_GST_Exclusive_Amount.append(row["GST Exclusive Amount"])
            tmp_Amount.append(row["GST Amount"])
            tmp_GST_Inclusive_Amount.append(row["GST Inclusive Amount"])
            tmp_PaymentTerms.append(row["Payment Terms "])



        datas[headNoter_Name] =[product_code(temp_product_code), add_numbers(temp_GST_Exclusive_Amount), add_numbers(tmp_Amount), add_numbers(tmp_GST_Inclusive_Amount), tmp_PaymentTerms]
        
        #status = (headNoter_Name, product_code(temp_product_code), add_numbers(temp_GST_Exclusive_Amount), add_numbers(tmp_Amount), add_numbers(tmp_GST_Inclusive_Amount), driver)

        data_list.append([headNoter_Name, product_code(temp_product_code), add_numbers(temp_GST_Exclusive_Amount), add_numbers(tmp_Amount), add_numbers(tmp_GST_Inclusive_Amount), Payment_terms(tmp_PaymentTerms)])

        driver = webdriver.Edge(service = EdgeService(), options=options)
        actions = ActionChains(driver)
        driver.execute_script("document.body.style.zoom='65%'")
        driver.get(f"""https://reedelsevier.sharepoint.com/sites/LNGOBusApp/LN_AU_Editorial_IFP/Lists/Payment%20Requisition%2020/Item/newifs.aspx?
                    List=9d20a75a%2D10d5%2D48d0%2Da8d0%2Db71be256fc22&Source=https%3A%2F%2Freedelsevier%2Esharepoint%2Ecom%2Fsites%2FLNGOBusApp%
                    2FLN%5FAU%5FEditorial%5FIFP%2FSiteAssets%2FLNAUNZ%2520Editorial%2520Invoice%2520for%2520Processing%25202%2E0%2Easpx%3Fe%3D1%
                    253Acbe69875c9224e91853a96b0cf8f2af3&RootFolder=&Web=493d3cc7%2Db5bf%2D48ec%2Daa16%2D65e7a6c7a3fc""")
        
        WebDriverWait(driver, 80).until(EC.element_to_be_clickable((By.XPATH, "//span[text()='Click here to attach a file']")))
        #time.sleep(3)
        driver.find_element(By.XPATH, "//span[text()='Expense Type']//following::select[1]").click()
        time.sleep(1)
        driver.find_element(By.XPATH, "//span[text()='Expense Type']//following::select[1]").send_keys("COS", Keys.ENTER)

         # btn proceed
        driver.find_element(By.XPATH, "//span[text()='Expense Type']//following::input[1]").click()  
        time.sleep(5)
        btn_attach = driver.find_elements(By.XPATH, "//span[text()='Click here to attach a file']")
        if btn_attach:
            btn_attach[0].click()
            
        else:
            sg.popup_error("btn_attach not found. Try Agian.", title="ERROR")
        
        time.sleep(3.25)
        driver.find_element(By.ID, 'FileAttachmentUpload').send_keys(PathReportTracker)  #  input#FileAttachmentUpload
        time.sleep(2.25)
        driver.find_element(By.ID, 'DialogButton0').click()
        time.sleep(2.25)
        #Billed to
        driver.find_element(By.XPATH, "//span[text()='Billed To:']//following::select[1]").click()
        time.sleep(1.25)
        driver.find_element(By.XPATH, "//span[text()='Billed To:']//following::select[1]").send_keys("00AU0", Keys.ENTER)   
        # driver.find_element(By.XPATH, "//span/select/option[@value='00AU0 (Australia)']").click()
        time.sleep(4)
        #Vendor  //span[text()='Vendor Name']//following::input[1]   //span[text()='Vendor Name']//following::input[@type='text'][1]
        driver.find_element(By.XPATH, "//span[text()='Vendor Name']//following::input[@type='text'][1]").send_keys(headNoter_Name)
        time.sleep(2.25)
        #Acct Name select > option[value='WIP Headnoters']  //span[text()='Account Name']//following::select[1]
        driver.find_element(By.XPATH, "//span[text()='Account Name']//following::select[1]").click()
        driver.find_element(By.XPATH, "//span[text()='Account Name']//following::option[3]").click()
        # Dept Code
        time.sleep(2.25)
        driver.find_element(By.XPATH, "//span[text()='Department Code']//following::select[1]").click()
        driver.find_element(By.XPATH, "//span[text()='Department Code']//following::option[7]").click()
        
        #Product Code    td:nth-of-type(4) > .ba_prxYrF1YigpqJ3d4_0 > .c3_prxYrF1YigpqJ3d4_0 > .a_prxYrF1YigpqJ3d4_0.db_prxYrF1YigpqJ3d4_0.dk_prxYrF1YigpqJ3d4_0
        #time.sleep(2)
        #driver.find_element(By.XPATH, "//span[text()='Product ID:']//following::input[@type='text'][1]").send_keys(product_code(temp_product_code))
        
        #GST EXCLUSIVE AMT
        time.sleep(2.25)
        driver.find_element(By.XPATH, "//span[text()='Fees (Excluding GST)']//following::input[@type='text'][1]").send_keys(add_numbers(temp_GST_Exclusive_Amount))

        #GST AMT  
        time.sleep(2.25)
        driver.find_element(By.XPATH, "//span[text()='GST Amount']//following::input[@type='text'][1]").send_keys(add_numbers(tmp_Amount))

        #Currency   .az_prxYrF1YigpqJ3d4_0.f_prxYrF1YigpqJ3d4_0.k_prxYrF1YigpqJ3d4_0 > .cr_prxYrF1YigpqJ3d4_0 > .a_prxYrF1YigpqJ3d4_0.db_prxYrF1YigpqJ3d4_0.dd_prxYrF1YigpqJ3d4_0.q_prxYrF1YigpqJ3d4_0 > select
        time.sleep(1.25)
        driver.find_element(By.XPATH, "//span[text()='Currency']//following::select[1]").click()
        driver.find_element(By.XPATH, "//span[text()='Currency']//following::select[1]").send_keys("AUD", Keys.ENTER)
        # time.sleep(1)
        #driver.find_element(By.XPATH, "//div[@class='cr_prxYrF1YigpqJ3d4_0']/span/select/option[@value='AUD']").click()
        
        time.sleep(3)
        
        #Payment Terms
        if Payment_terms(str(tmp_PaymentTerms).replace("[","").replace("]","").replace("'","")) == "Pay Immediately":
            #driver.find_element(By.XPATH, "//span[text()='Payment Terms:']//following::input[@type='text'][1]").send_keys(Payment_terms(str(tmp_PaymentTerms).replace("[","").replace("]","").replace("'","")))
            driver.find_element(By.XPATH, "//span[text()='Payment Terms:']//following::input[@type='text'][1]").send_keys("P.I.")
        else:
            driver.find_element(By.XPATH, "//span[text()='Payment Terms:']//following::input[@type='text'][1]").send_keys(Payment_terms(str(tmp_PaymentTerms).replace("[","").replace("]","").replace("'","").replace(",","").replace(" ","")))
        #   Koulizis, Laertes (LNG-AKL);    Suarnaba, Angeline (REPH-MNL);
        actions.send_keys(Keys.PAGE_DOWN).perform()
        #driver.execute_script(f"window.scrollBy(0, 1000);")
        # Text Approver
        time.sleep(2) #  .bj_KEkRn7EughN9fSBW_1 .co_KEkRn7EughN9fSBW_1 div  .bn_KEkRn7EughN9fSBW_1 [colspan] .co_KEkRn7EughN9fSBW_1 div
        Tex_Approver = driver.find_elements(By.CSS_SELECTOR, ".bj_KEkRn7EughN9fSBW_1 .co_KEkRn7EughN9fSBW_1 div")
        if Tex_Approver:
               time.sleep(1)
               Tex_Approver[0].send_keys("Sunderajan, Shalini (LNG-KUL);")
               driver.find_element(By.XPATH, "//span[text()='Approver']//following::img[1]").click()
        else:
            print("Text_Approver Not Found")
        time.sleep(5)

        Tex_Specialist = driver.find_elements(By.CSS_SELECTOR, ".bn_KEkRn7EughN9fSBW_1 [colspan] .co_KEkRn7EughN9fSBW_1 div") 
        if Tex_Specialist:
               time.sleep(1)
               Tex_Specialist[0].send_keys("Santamena, Peter Paul (REPH-ILO);")
               driver.find_element(By.XPATH, "//span[text()='Assigned Invoice Specialist']//following::img[1]").click()
        else:
            print("Text_Specialist Not Found")

        #driver.execute_script(f"window.scrollBy(0, 1000);")
        
        time.sleep(3)
        actions.send_keys(Keys.PAGE_DOWN).perform()
        Btn_Submit = driver.find_elements(By.CSS_SELECTOR, ".de_KEkRn7EughN9fSBW_1:nth-of-type(1) .dd_KEkRn7EughN9fSBW_1") #.send_keys(Keys.CONTROL + Keys.HOME)
        time.sleep(3)
        ch = sg.popup_yes_no("Proceed to next item?", title="Next Item")
        if ch == 'Yes':
            if Btn_Submit:
              print("Submit OK")
              Btn_Submit[0].click()
            else:
              print("WALA OK")
        elif ch == 'No':
            pass
        # #Submit button //div[@class='ct_prxYrF1YigpqJ3d4_0']/table/tbody/tr/td/div[4]/span[1]/input
        # Btn_Submit = driver.find_elements(By.XPATH, "//div[@class='ct_prxYrF1YigpqJ3d4_0']/table/tbody/tr/td/div[4]/span[1]/input")
        # if Btn_Submit:
        #     print("Submitted")
        # else:
        #     print("Waley")
        time.sleep(5)
        driver.quit()

    
    Final_Data = pd.DataFrame(data_list, columns=headers)
    print(Final_Data)
    sg.popup("Done sending payment details.")
    sys.exit()
    return PathReportTracker

def ParseFileAttachment():
    Start = sg.PopupOKCancel("Import file to read.")
    if Start == 'OK':
        # show an "Open" dialog box and return the path to the selected file
        filename = askopenfilename()
        #2024 Editioial Tracker
        FilePath_EdTracker = filename
        #FilePath_EdTracker = currentFileLocation + "\\2024 Law Reports Editorial Tracker.xlsx"
        FilePath_Macro = currentFileLocation + "\\PPA_Collect.xlsm"
        FilePath_To_Payment = currentFileLocation + "\\PPA_Collect.xlsm"
        DataSheet_Macro = pd.read_excel(FilePath_Macro, 'Main')
        DataSheet_Macro.columns = DataSheet_Macro.iloc[0]
        DataSheet_Macro = DataSheet_Macro[1:]

        for index, row in DataSheet_Macro.iterrows():
            
            sheetname = ""
            sheetname = pd.read_excel(FilePath_EdTracker, sheet_name=row['Publication/Series'])

            new_header = sheetname.iloc[0].tolist() #grab the first row for the header
            df = sheetname[1:] #take the data less the header row
            df.columns = new_header #set the header row as the df header
            
            headnoter = ""
            productcode = ""
            numberpages = ""
            rate_p = ""
            
            for x, y in enumerate(df["MNC"]):
                row_Val = row['MNC']
                if row_Val.strip() == str(y).strip():
                    headnoter = df["Headnoter"][x+1]
                    productcode = df["Product Code"][x+1]
                    numberpages = df["Actual pages"][x+1]
                    rate_p = df["Amount of Headnoter Fee"][x+1]
                    #GstExAmount = df["Amount of Headnoter Fee"][x]
                    
            mnc.append(row['MNC'])
            headN.append(headnoter)
            pubSeries.append(row['Publication/Series'])
            prodCode.append(productcode)
            numPages.append(numberpages)
            rate.append(rate_p)
            #gstAmount.append(GstExAmount)        

        DATA = {'MNC':mnc,'Headnoter': headN, 'Publication/Series': pubSeries, 'Product Code': prodCode, 'Number of Pages': numPages, 'Rate': rate}

        DT = pd.DataFrame(DATA)
        DT = DT.sort_values('Headnoter')
        DT1  = DT.drop_duplicates()
        # print(DT1)
        #Writing to Temp File
        with pd.ExcelWriter(currentFileLocation + "\\temp\\" + "temp.xlsx") as writer:
            DT1.to_excel(writer, sheet_name="temp", index=False)
        
        df = pd.read_excel(FilePath_To_Payment, sheet_name='Headnoters')
        df1 = pd.read_excel(currentFileLocation + "\\temp\\" + "temp.xlsx", sheet_name='temp')
        #print(df1)
        headNoter_B = ""
        for index, row in df1.iterrows():

            for x, y in enumerate(df['Editorial']):
                if row['Headnoter'] == y.strip():
                        headNoter_B = df['Vendor Name'][x]

            MNC.append(row['MNC'])
            HEADNOTER.append(headNoter_B)
            PUBSERIES.append(row['Publication/Series'])
            PROD_CODE.append(row['Product Code'])
            NUM_PAGES.append(row['Number of Pages'])
            RATE.append(row['Rate'])

        DATA = {'MNC':MNC,'Headnoter': HEADNOTER, 'Publication/Series': PUBSERIES, 'Product Code': PROD_CODE, 'Number of Pages': NUM_PAGES, 'Rate': RATE}

        DF = pd.DataFrame(DATA)
        print(DF)

        with pd.ExcelWriter(currentFileLocation + "\\temp\\" + "\\Payment_Template.xlsx",engine="openpyxl",mode="a",if_sheet_exists="overlay") as writer:
            DF.to_excel(writer, sheet_name="Week_Period Covered", index=False, startrow=4, header=False, )
            sg.popup_notify("Done parsing data.")

        TodaysDate = datetime.today().strftime("%B %d, %Y")  #strftime("%m-%d-%Yyyy")

        original_file_path = currentFileLocation + "\\temp\\" + "\\Payment_Template.xlsx"
    
        duplicate_file_path = currentFileLocation + "\\Attachment\\" + TodaysDate + ".xlsx"

        shutil.copyfile(original_file_path, duplicate_file_path)

        #folder_path = currentFileLocation + "\\Attachment\\"

        
        # shutil.move(duplicate_file_path, os.path.join(folder_path, 'Payment_Template.xlsx'))
        # new_file_name = TodaysDate + ".xlsx"
        # shutil.move(os.path.join(folder_path, 'Payment_Template.xlsx'), os.path.join(folder_path, new_file_name))

        os.startfile(currentFileLocation + "\\Attachment\\")
    elif Start  == 'Cancel':
                sys.exit()
    

#-----------------------------------------------------------------------------------------------------------------------------------------------

options = EdgeOptions()
options.add_argument("--start-maximized")
#options.add_argument("--headless")
# driver = webdriver.Edge(service = EdgeService(), options=options)

currentFileLocation = os.getcwd()


mnc = []
headN = []
pubSeries = []
prodCode = []
numPages = []
rate = []
gstAmount = []
MNC = []
HEADNOTER = []
PUBSERIES = []
PROD_CODE = []
NUM_PAGES = []
RATE = []

layout = [
    [sg.HSep()],
    [sg.Button('Parse File Attachment', size=(50, 2))],
    [sg.HSep()],
    [sg.Button('Upload File Attachment', size=(50, 2))],
    [sg.HSep()],
]

window = sg.Window('Payment Processing Automation ver.1', layout)

while True:   
    event, values = window.read()

    if event == sg.WIN_CLOSED or event == 'Exit':
        sys.exit()
        
    elif event.startswith('Parse File Attachment'):
        ParseFileAttachment()

    elif event.startswith('Upload File Attachment'):
        PathReportTracker = sg.popup_get_file('Open File', no_window=True)
        if PathReportTracker:
            ch = sg.popup_yes_no ("Please confirm if the Excel file path", PathReportTracker, "is correct?", title="Excel")
            if ch == 'Yes':
                window.close()
                Fill(PathReportTracker)
                
            elif ch  == 'No':
                sys.exit()
    

    try:
        pass
    except:
        pass

