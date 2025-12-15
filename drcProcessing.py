import openpyxl
import csv
import os
import threading
import time

from datetime import datetime

from tkinter import *
from tkinter import ttk
from tkinter import filedialog
from tktooltip import ToolTip

from openpyxl.utils.cell import get_column_letter
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

#main Info --------------------------------------------------------------!!!!
wb_password = 'kalimotko'
app_version = '2.3'
headerTitle = 'ISSUES NEED TO FIX IN YOUR DRC: '
referenceFile = '//apdca-fschs01/Capital_N_Drive/AKUToolReference/DRCprioritization/drcReference1.xlsx'
# referenceFile = 'C:/Users/ygabiana/Desktop/temp.xlsx'
#Main code --------------------------------------------------------------!!!!
    
#--------External func-------
def checkDrcFile(drcl):
    header = ['Severity', 'Message', 'Category', 'Check', 'Design/BuildList', 'Object']
    try:
        if str(drcl[0][0]).lower() == str(header[0]).lower() and str(drcl[0][1]).lower() == str(header[1]).lower() and str(drcl[0][2]).lower() == str(header[2]).lower() and str(drcl[0][3]).lower() == str(header[3]).lower() and str(drcl[0][4]).lower() == str(header[4]).lower() and str(drcl[0][5]).lower() == str(header[5]).lower():
           return False
        else:
            return True
    except: return True

def checkLinks():
    pnew = label_path_drc_new['text']
    pold = label_path_drc_old["text"]
    if pnew != pold and pnew !="":
        label_status.configure(text='Click "Run" to proceed..', fg='green')
    elif pnew == '' and pold != '':
        label_status.configure(text='Select a DRC report..', fg='black')
    elif pnew == pold:
        label_status.configure(text='The files selected are identical..', fg='red')
    else:
        label_status.configure(text='Select the required files then hit run', fg='black')

def browseFiles(browsed):
    try:
        filename1 = filedialog.askopenfile(initialdir = "/áéá", title = "Select a File", filetypes=[("Excel files", "*.csv; *.xlsx")])
        if browsed == 'new': 
            fName = filename1.name
            label_path_drc_new.configure(text=fName)
            # rev = (os.path.split(fName)[1]).split('_')[1]
            # if entry_rev_new != '':
            #     entry_rev_new.delete(0,END)
            #     entry_rev_new.insert(0,rev)
            
        else: 
            pnew = label_path_drc_new['text']
            label_path_drc_old.configure(text=filename1.name)

        checkLinks()
    except:
        return None

def drcProcessing():
    global changeStatus
    changeStatus = True
    # check the inputs if valid
    drc = label_path_drc_new['text']
    if drc == '':
        label_status.configure(text='Error: No DRC File selected!', fg='red')
        changeStatus =False
        return None
    if entry_rev_new.get() == '':
        label_status.configure(text='Error: The rev(revision) is required!', fg='red')
        changeStatus =False
        return None
    
    #get the reference file
    try:
        save_here = os.path.dirname(drc)
        wb = openpyxl.load_workbook(referenceFile)
        ws =wb['Main']
        wsvi = wb['Validated items']

        wb.security = WorkbookProtection(workbookPassword=wb_password, lockStructure=True)
        ws.protection.password = wb_password
        ws.protection.sheet = True
        ws.protection.enable()
    except:
        label_status.configure(text='Error: Unable to fetch the reference file.', fg='red')
        changeStatus =False
        return None
        
    
    #if with compare, check if valid
    withCompare = False
    drc_prev_output = label_path_drc_old['text']
    if drc_prev_output != '':
        try:
            toComp = openpyxl.load_workbook(drc_prev_output)
            toComp_ws = toComp['Main']
            userCheck1 = toComp_ws.cell(2,1).value #get username (old version)
            userCheck2 = toComp_ws.cell(1,5).value #get username (New version)
            userCheck3 = toComp_ws.cell(2,5).value
            #check user name
            if userCheck1.find("user") != -1:
                oldUser = userCheck1[(userCheck1.find("user"))+5:]
            elif userCheck2.find("user") != -1:
                oldUser = userCheck2[(userCheck2.find("user"))+5:]
            else: oldUser = '*unable to get username'

            toComp_reference_name = toComp_ws.cell(4,1).value
            if toComp_reference_name == 'Errors/Warnings detected':
                withCompare = True
            else:
                label_status.configure(text='Error: Invalid "Compare to" file! ', fg='red')
                changeStatus =False
                return None
        except Exception as e:
            label_status.configure(text='Error: Invalid "Compare to" file! ', fg='red')
            changeStatus =False
            return None
    else:
        pass
    
    #load the DRC file selected
    lrow = ws.max_row
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    fill_color = PatternFill('solid', start_color='0066FF')
    fill_color_header = PatternFill('solid', start_color='D9D9D9')

    with open(drc, encoding="utf8") as f: 
        try:
            reader = csv.reader(f, delimiter=',')
            drc_list = list(reader)
            res =checkDrcFile(drc_list)
            if res == True:
                label_status.configure(text='Error: Invalid file selected.', fg='red')
                changeStatus =False
                return None
            else:
                #Basic info in the document
                now = datetime.now()
                dt_string = now.strftime("%d/%m/%Y %H:%M:%S")
                for c in range(1,7): ws.cell(1,c).fill = fill_color_header
                if withCompare: 
                    headerName = 'DRC COMPARISON REPORT'
                    ws.cell(3,5).value = f'TO: {os.path.basename(drc)} | Design: {str(drc_list[1][4])} | Rev: {entry_rev_new.get()}'
                    ws.cell(2,5).value = f'FROM: {os.path.basename(drc_prev_output)} (user: {oldUser})'
                else: 
                    headerName = 'DRC REPORT'
                    ws.cell(2,5).value = f'DRC: {os.path.basename(drc)} | Design: {str(drc_list[1][4])} | Rev: {entry_rev_new.get()}'
                ws.cell(1,1).value = headerName
                ws.cell(1,1).font = Font(size='14',bold=True)
                ws.cell(2,1).value = f'Created: {dt_string} | user: {username}'
                ws.cell(3,1).value = f'=HYPERLINK(\"{drc}\")'
                ws.cell(3,1).font = Font(color='0000EE',underline=SINGLE)

        except:
            label_status.configure(text='Error: Invalid file selected.', fg='red')
            changeStatus =False
            return None


    """
    if theres a need for a comparison!
        1. @ old drc check, get the sheet names except reference and main.
        2. @ new drc check, when the sheet has issue, cross check it in the old if the sheet is found.
        3. new loop for crosschecking the status and remarks and populating it on the new.
    """
    if withCompare == True:
        # 1. get sheet from OLD DRC CHECK
        toComp_sheets = toComp.get_sheet_names()
        toComp_sheets.pop(toComp_sheets.index('Main'))
        toComp_sheets.pop(toComp_sheets.index('REFERENCE'))
        try:
            toComp_sheets.pop(toComp_sheets.index('Validated items'))
        except: pass
        # get Validated Items from OLD DRC CHECK (Validated items)
        try:
            Vi_sheet = toComp["Validated items"]
            Vi_Lrow = Vi_sheet.max_row
            validatedItems = []
            if Vi_Lrow == 2: validatedItems = None
            else:
                for virow in range(3,Vi_Lrow + 1):
                    validatedItems.append([
                        Vi_sheet.cell(virow, 1).value,
                        Vi_sheet.cell(virow, 2).value,
                        Vi_sheet.cell(virow, 3).value,
                        Vi_sheet.cell(virow, 4).value,
                        Vi_sheet.cell(virow, 5).value,
                        Vi_sheet.cell(virow, 6).value,
                        Vi_sheet.cell(virow, 7).value,
                        Vi_sheet.cell(virow, 8).value,
                    ])
        except:
            validatedItems = None
    #----------------------------------------------------

    clrow = lrow + 1
    ref_row = 6
    retain_sheets = []
    indexVi = 2
    while ref_row != clrow:
        saver = []
        ref_issue = (ws.cell(ref_row,4)).value 
        #get the items of a specific issue
        for drc_row in drc_list:
            if str(ref_issue).lower() == str(drc_row[3]).lower():
                saver.append(drc_row)
        try: 
            issueName = saver[0][3]
            sheet_name = (ws.cell(ref_row,1)).value
            this_sheet = wb[str(sheet_name)]

            #check old sheet vs new if found, get the message and (status & remarks)
            if withCompare == True:
                if str(sheet_name) in toComp_sheets:
                    oldSheet = toComp[str(sheet_name)]
                    oldLRow = oldSheet.max_row 
                    toComp_toAdd = []
                    for row in reversed(range(1,oldLRow+1)):
                        v1 = oldSheet.cell(row,2).value
                        v2 = oldSheet.cell(row,6).value
                        v3 = oldSheet.cell(row,7).value
                        toComp_toAdd.append([v1,v2,v3])
                        if str(oldSheet.cell((row-2),1).value).replace(' ','') == str(headerTitle + issueName).replace(' ',''):
                            break

                        
            #Add header first
            head = this_sheet['A'+ str((this_sheet.max_row)+3)]
            head.value = headerTitle + issueName
            head.font = Font(color='FF0000', size='27',bold=True, italic=True)

            hdr= this_sheet.max_row
            header = ['Severity', 'Message', 'Category', 'Check', 'object', 'Validation Result', 'Remarks']
            header_width = [10,60,23,60,25,25,50]
            for index, val in enumerate(header):
                this_sheet.cell(hdr+1, index + 1).value = val
                this_sheet.cell(hdr+1, index + 1).border = thin_border
                this_sheet.cell(hdr+1, index + 1).fill = fill_color
                this_sheet.cell(hdr+1, index + 1).font = Font(color='FFFFFF', size='12',bold=True)
                this_sheet.column_dimensions[get_column_letter(index + 1)].width = header_width[index]

            #filter header
            this_sheet.auto_filter.ref = f'A{hdr+1}:G{hdr+1}'

            #now add the real data from the DRC
            firstRowForFormula = this_sheet.max_row + 1
            

            #     saver      ==   new drc
            # tocomp_toAdd   ==   old drc
            Retain = False
            for ss in saver:
                hdr= this_sheet.max_row +1
                index = 0
                addRow = True
                validated = False  
                # >> WITH COMPARE
                if withCompare == True:
                    for row in toComp_toAdd:
                        index = 0
                        drcOld = str(row[0]).replace(' ','')
                        drcNew = str(ss[1]).replace(' ','')
                        if ss[3] == "Empty End Of Bundle":
                            EEnew = str(ss[1]).replace(":","-",1).find(":")
                            EEold = str(row[0]).replace(":","-",1).find(":")
                            newEE = str(ss[1])[:EEnew]
                            oldEE = str(row[0])[:EEold]

                            #if found and has pending status
                            if newEE == oldEE and row[1] != "OK":
                                for i in range(8):
                                    if i != 4:
                                        index +=1
                                        if i < 6: this_sheet.cell(hdr,index).value = ss[i]
                                        this_sheet.cell(hdr,index).border = thin_border
                                this_sheet.cell(hdr,6).value = row[1]
                                this_sheet.cell(hdr,7).value = row[2]
                                Retain = True
                                addRow = False
                                break
                            #if found and has OK status
                            if  newEE == oldEE and row[1] == "OK":
                                addRow = False
                                validated = True
                                break
                            #if found in the validated items (old drc) (Empty end bundle version)
                            if validatedItems != None:
                                for item in validatedItems:
                                    EEoldVi = str(item[1]).replace(":","-",1).find(":")
                                    oldViEE = str(item[1])[:EEoldVi]
                                    if newEE == oldViEE:
                                        indexVi +=1
                                        for vindex in range(1,9):
                                            wsvi.cell(indexVi, vindex).value = item[vindex-1]
                                            wsvi.cell(indexVi, vindex).border = thin_border
                                        addRow = False
                                        break
                                if addRow == False: break


                        #if found and has pending status
                        if  drcNew == drcOld and row[1] != "OK":
                            for i in range(8):
                                if i != 4:
                                    index +=1
                                    if i < 6: this_sheet.cell(hdr,index).value = ss[i]
                                    this_sheet.cell(hdr,index).border = thin_border
                            this_sheet.cell(hdr,6).value = row[1]
                            this_sheet.cell(hdr,7).value = row[2]
                            Retain = True
                            addRow = False
                            break
                        #if found and has OK status
                        if  drcNew == drcOld and row[1] == "OK":
                            addRow = False
                            validated = True
                            validatedValue = [ss[0], ss[1], ss[2], ss[3], ss[5], row[1], row[2], oldUser]
                            break
                        #if found in validated items (old drc) (plain version)
                        if validatedItems != None:
                            for item in validatedItems:
                                drcViOld = str(item[1]).replace(" ","")
                                if drcViOld == drcNew:
                                    indexVi +=1
                                    for vindex in range(1,9):
                                        wsvi.cell(indexVi, vindex).value = item[vindex-1]
                                        wsvi.cell(indexVi, vindex).border = thin_border
                                    addRow = False
                                    break
                            if addRow == False: break

                    #if with pending (red) and (yellow) status
                    if addRow == True:            
                        Retain = True
                        for i in range(8):
                            if i != 4:
                                index +=1
                                if i < 6: this_sheet.cell(hdr,index).value = ss[i]
                                this_sheet.cell(hdr,index).border = thin_border
                    #if OK (green) status
                    if validated == True:
                        indexVi +=1
                        vvi = 0
                        for vv in validatedValue:
                            vvi+=1
                            wsvi.cell(indexVi, vvi).value = vv
                            wsvi.cell(indexVi, vvi).border = thin_border

                # >> NO COMPARE
                else:
                    Retain =True
                    for i in range(8):
                        if i != 4:
                            index +=1
                            if i < 6: this_sheet.cell(hdr,index).value = ss[i]
                            this_sheet.cell(hdr,index).border = thin_border

        
            if Retain != True:
                raise Exception()

            #now add the real data from the DRC
            lastRowForFormula = this_sheet.max_row


            #Validated: if all are OK
            #Please validate all items: if there is a blank
            #NOK: if there are no blank and with NOK
            # upper =(this_sheet.max_row) + 5
            # lower = upper + (len(saver)-1)
            upper = firstRowForFormula 
            lower = lastRowForFormula
            #the formulae
            ws.cell(ref_row,7).value = f"=IF(COUNTA('{sheet_name}'!A{upper}:A{lower})=COUNTIF('{sheet_name}'!F{upper}:F{lower},\"ok\"),\"Validated\",IF(COUNTBLANK('{sheet_name}'!F{upper}:F{lower})<>0,\"Please validate all items\",\"With Pending Item(s)\"))"
            
            goodstt = DifferentialStyle(font=Font(color="006100"), fill=PatternFill(bgColor="C6EFCE"))
            badstt = DifferentialStyle(font=Font(color="9C0006"), fill=PatternFill(bgColor="FFC7CE"))
            neutralstt = DifferentialStyle(font=Font(color="9C6500"), fill=PatternFill(bgColor="FFEB9C"))
            goodsttRule = Rule(type="containsText", operator="containsText", text="Validated", dxf=goodstt)
            badsttRule = Rule(type="containsText", operator="containsText", text="With Pending Item(s)", dxf=badstt)
            neutralsttRule = Rule(type="containsText", operator="containsText", text="Please validate all items", dxf=neutralstt)
            goodsttRule.formula = ['IF(G6="Validated",TRUE,FALSE)']
            badsttRule.formula = ['IF(G6="With Pending Item(s)",TRUE,FALSE)']
            neutralsttRule.formula = ['IF(G6="Please validate all items",TRUE,FALSE)']
            ws.conditional_formatting.add(f'G6:G{ws.max_row}', goodsttRule)
            ws.conditional_formatting.add(f'G6:G{ws.max_row}', badsttRule)
            ws.conditional_formatting.add(f'G6:G{ws.max_row}', neutralsttRule)

            # For reference A1 A2 A3...
            #Add the formatting on the reference sheet Yellow for non-OK and NOK, green for OK and red for NOK.
            good = DifferentialStyle(font=Font(color="006100"), fill=PatternFill(bgColor="C6EFCE"))
            bad = DifferentialStyle(font=Font(color="9C0006"), fill=PatternFill(bgColor="FFC7CE"))
            neutral = DifferentialStyle(font=Font(color="9C6500"), fill=PatternFill(bgColor="FFEB9C"))
            goodRule = Rule(type="containsText", operator="containsText", text="OK", dxf=good)
            badRule = Rule(type="containsText", operator="containsText", text="Pending", dxf=bad)
            neutralRule = Rule(type="containsText", operator="containsText", text="", dxf=neutral)
            goodRule.formula = [f'IF(F{firstRowForFormula}="OK",TRUE,FALSE)']
            badRule.formula = [f'IF(F{firstRowForFormula}="Pending",TRUE,FALSE)']
            neutralRule.formula = [f'IF(F{firstRowForFormula}<>"OK",IF(F{firstRowForFormula}<>"NOK",TRUE,FALSE),FALSE)']
            this_sheet.conditional_formatting.add(f'F{firstRowForFormula}:F{lastRowForFormula}', goodRule)
            this_sheet.conditional_formatting.add(f'F{firstRowForFormula}:F{lastRowForFormula}', badRule)
            this_sheet.conditional_formatting.add(f'F{firstRowForFormula}:F{lastRowForFormula}', neutralRule)
            #Add datavalidation on the table from column F:F
            data_val = DataValidation(type='list', formula1='"OK, Pending"')
            this_sheet.add_data_validation(data_val)
            #Protect sheet except the F:F of the table
            this_sheet.protection.enabled =True
            this_sheet.protection.password = wb_password
            this_sheet.protection.autoFilter = False
            protect = this_sheet.protection
            protect.formatColumns =False

            for thisRow in range(firstRowForFormula, lastRowForFormula + 1):
                data_val.add(this_sheet[f'F{thisRow}'])
                cell1 = this_sheet[f'F{thisRow}']
                cell2 = this_sheet[f'G{thisRow}']
                cell1.protection = Protection(locked=False)
                cell2.protection = Protection(locked=False)
            ref_row +=1  
            
            if Retain:
                retain_sheets.append(sheet_name)

    
        except:
            if len(saver) == 0:
                # ws.delete_rows(idx=ref_row,amount=1)
                ws.row_dimensions[ref_row].hidden = True
                ref_row +=1
            else:
                ws.row_dimensions[ref_row].hidden = True
                ref_row +=1 #incase if the Issue is not yet in the docs

    
    # return


    #get the sheets to delete
    wb_sheets = wb.get_sheet_names()
    wb_sheets_to_delete = wb_sheets
    wb_sheets_to_delete.pop(wb_sheets.index('Main'))
    wb_sheets_to_delete.pop(wb_sheets.index('REFERENCE'))
    wb_sheets_to_delete.pop(wb_sheets.index('Validated items'))
    for rtnsh in retain_sheets:
        if rtnsh in wb.sheetnames:
            wb_sheets_to_delete.pop(wb_sheets.index(rtnsh))
    #then delete the sheets
    for sheet in wb_sheets_to_delete:
        del wb[sheet]


    # Tail configs
    now = datetime.now()
    suffixer = now.strftime("%Y%m%d_%H%M%S")
    global fname
    fname = save_here + '/DRC-result ' + suffixer + '.xlsx'
    wb.save(fname)

    #End of DRC Processing
    


#--------Tkinter commands----
def clearLabel2():
    label_path_drc_old.configure(text="")
    label_status.configure(text='Select the required files then hit run', fg='black')
def clearLabel1():
    label_path_drc_new.configure(text="")
    label_status.configure(text='Select the required files then hit run', fg='black')

# def cancelProcess():
#     pass
def openFile():
    global changeStatus
    if changeStatus:
        try:
            global fname
            label_status.configure(text='Opening Report....', fg='blue')
            time.sleep(1.5)
            os.startfile(os.path.normpath(fname))
            label_status.configure(text='Done!', fg='green')
        except:
            label_status.configure(text='Error: Cannot open file.', fg='red')

def statusShow():
    entry_rev_new.configure(state=DISABLED)
    browse_drc_new.configure(state=DISABLED)
    browse_drc_old.configure(state=DISABLED)
    button_clear1.configure(state=DISABLED)
    button_clear2.configure(state=DISABLED)
    button_run.configure(state=DISABLED, background='#D9D9D9')
    # button_run.configure(text="Cancel", command=cancelProcess, background='#D9D9D9')
    runningThread = threading.enumerate()
    while len(runningThread) == 3:
        label_status.configure(text='Processing ', fg='blue')
        time.sleep(0.5)
        runningThread = threading.enumerate()
        if len(runningThread) != 3:
            break
        label_status.configure(text='Processing •', fg='blue')
        time.sleep(0.5)
        runningThread = threading.enumerate()
        if len(runningThread) != 3:
            break
        label_status.configure(text='Processing • •', fg='blue')
        time.sleep(0.5)
        runningThread = threading.enumerate()
        if len(runningThread) != 3:
            break
        label_status.configure(text='Processing • • •', fg='blue')
        time.sleep(0.5)
        runningThread = threading.enumerate()
        if len(runningThread) != 3:
            break
    
    button_run.configure(text="Run", background='#C9FBD6', command=drcProcessing1)
    entry_rev_new.configure(state=NORMAL)
    browse_drc_new.configure(state=NORMAL)
    browse_drc_old.configure(state=NORMAL)
    button_clear1.configure(state=NORMAL)
    button_clear2.configure(state=NORMAL)
    button_run.configure(state=NORMAL)
    # label_status.configure(text='Done!', fg='green')
    
    #final method!!
    openFile()

def drcProcessing1():
    t1 = threading.Thread(target=drcProcessing, name='main')
    t2 = threading.Thread(target=statusShow, name='status')
    t1.start()
    t2.start()

#Tkinter GUI --------------------------------------------------------------!!!!

#------window settings------------sS
root = Tk()
username = os.getlogin()
root.title('DRC Prioritization Tool ' + app_version + ' - ' + username.upper())
root.resizable(False,False)

#-------initialize-----------------
frm_app = ttk.Frame(root)
label_app = Label(frm_app, font=('Roboto',15,'bold'), fg='#216016', text="✔ DRC Prioritization Tool " + app_version + "",anchor=E,justify=LEFT)

frm_drc_new = ttk.Frame(root)
label_drc_new = Label(frm_drc_new, font=('Roboto',10), text="DRC Report : ", width=10, justify=RIGHT, anchor=E)
label_path_drc_new = Label(frm_drc_new, font=('Roboto',10), width=50, borderwidth=1,relief=GROOVE, justify=LEFT, anchor=W)
label_rev_new = Label(frm_drc_new, font=('Roboto',10), text="Rev : ")
entry_rev_new = Entry(frm_drc_new, font=('Roboto',10), width=14)

browse_drc_new = Button(frm_drc_new, font=('Roboto',10), text="browse file", command= lambda:browseFiles("new"), cursor='hand2')
button_clear1 = Button(frm_drc_new, font=('Roboto',10), text="clear", cursor='hand2', command=clearLabel1)

frm_drc_old = ttk.Frame(root)
label_drc_old = Label(frm_drc_old, font=('Roboto',10), text="Compare to : ", width=10, justify=RIGHT, anchor=E)
label_path_drc_old = Label(frm_drc_old, font=('Roboto',10), width=70, borderwidth=1,relief=GROOVE, justify=LEFT, anchor=W)
browse_drc_old = Button(frm_drc_old, font=('Roboto',10), text="browse file", command= lambda:browseFiles("old"), cursor='hand2')
button_clear2 = Button(frm_drc_old, font=('Roboto',10), text="clear", cursor='hand2', command=clearLabel2)

frm_buttons = ttk.Frame(root)
button_run = Button(frm_buttons, font=('Roboto',10), text="Run", width=15, background='#C9FBD6', cursor='hand2', command=drcProcessing1)
label_status = Label(frm_buttons, font=('Roboto',10,'italic'), width=35, background="#DEDEDE", text="Select the required files then hit run", fg="black")



#-------placing--------------------
frm_app.pack()
label_app.pack(padx=(40,370),pady=(15,15),side=LEFT)

frm_drc_new.pack()
label_drc_new.pack(pady=10,padx=5,side=LEFT)
label_path_drc_new.pack(pady=10,padx=5,side=LEFT)    
label_rev_new.pack(pady=10,padx=5,side=LEFT)
entry_rev_new.pack(pady=10,padx=5,side=LEFT)
browse_drc_new.pack(pady=10,padx=(5,7),side=LEFT)
button_clear1.pack(pady=10,padx=(0,10),side=RIGHT)
ToolTip(browse_drc_new, msg="  Browse DRC report with csv file type..", delay=0.5)

frm_drc_old.pack()
label_drc_old.pack(pady=10,padx=5,side=LEFT)
label_path_drc_old.pack(pady=10,padx=5,side=LEFT)
browse_drc_old.pack(pady=10,padx=(5,7),side=LEFT)
button_clear2.pack(pady=(15,20),padx=(0,10),side=RIGHT)
ToolTip(browse_drc_old, msg="  Browse DRC Check result..", delay=0.5)

# frm_checkbutton.pack()
# # checkbox_checkbutton.pack()
# checkbox_openfile.pack()

frm_buttons.pack()
label_status.pack(pady=(15,20),padx=(5,270), side=LEFT)
button_run.pack(pady=(15,20),padx=5,side=RIGHT)


root.mainloop()
