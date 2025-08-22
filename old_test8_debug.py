# import area
import openpyxl
from openpyxl.styles import Font
import tkinter as tk
from tkinter import filedialog
import io
import sys
from datetime import datetime

#modules related to tkinter
class RedirectText(io.StringIO):
    def __init__(self, text_widget):
        super().__init__()
        self.text_widget = text_widget

    def write(self, message):
        self.text_widget.insert(tk.END, message)
        self.text_widget.see(tk.END)  # Scroll to the end

def BOM_path(): # get file path
    file_path = filedialog.askopenfilename()
    default_BOM_link.set(file_path)

def SUM_path(): # get file path
    file_path = filedialog.askopenfilename()
    default_SUM_link.set(file_path) 

# def des_path(): # get file path
#     file_path = filedialog.askopenfilename()
#     default_des_link.set(file_path) 

def CODE12_needed(): # did they tick?
    print(CODE12_option.get())
    

def newfile_needed(): #did they need overwrite?
    print(newfile_option.get())

def RUN():
    #open BOM -----------------------------------------------------------
    link = default_BOM_link.get()
    old_book = openpyxl.load_workbook(link)
    sheet = old_book.worksheets[0]

    #open Summary BOM
    summary = openpyxl.load_workbook(default_SUM_link.get())
    names = summary.sheetnames
    #open BOM -----------------------------------------------------------

    #basic setting -------------------------------------------------------------
    CODE12_flag = CODE12_option.get()
    newfile_flag = newfile_option.get()
    manu_num = 3 #revise here if they have more than 3 manfacturers
    #basic setting -------------------------------------------------------------

    #modules
    def find_header_row(): #finding header row in BOM
        header_row = ""
        for i in range(1, sheet.max_row):
            for j in range(1, sheet.max_column):
                #print(sheet.cell(i,j).value)
                if (type(sheet.cell(i,j).value))==str:
                    if sheet.cell(i,j).value.lower() == "description":
                        header_row = i
                        return header_row

    def find_sum_header_row(): #find header row in Summary (among sheets)
        default_row = 1
        default_col = 1
        for SHEET in range (len(names)):
            if summary[names[SHEET]].cell(default_row, default_col).value!="Part_no":
                print("Headers are in different rows among sheets, pls revise")
        return (default_row)

    def create_target_list(): #create target list ["manuf1_name" , "manuf1_pn", "manuf2_name", .."manuf3_name", AIC12_3]
        temp_list = []
        for i in range (manu_num):
            temp_list.append("manuf"+str(i+1)+"_name")
            temp_list.append("manuf"+str(i+1)+"_pn")
            if CODE12_flag=="True":
                temp_list.append("AIC PN"+str(i+1)+"_12")
        # print(temp_list)
        return (temp_list)

    def find_manu_col(target_list): # BOM: locate manuf1 in header row
        manu_col = []
        for item in range (len(target_list)):
            for col in range (1, sheet.max_column+1):
                if sheet.cell(header_row, col).value !=None:
                    if sheet.cell(header_row, col).value.lower()==target_list[item].lower():
                        manu_col.append(col)
                        break
        return(manu_col)

    def find_sum_manu_col(): #Summary: locate manuf1 in header row  # SUMMARY header_row [15,16]
        target_list = ["manuf1_name", "manuf1_pn"]
        manu_col = []
        for SHEET in range (len(names)):
            temp_list = []
            for item in range (len(target_list)):
                for col in range (1, summary[names[SHEET]].max_column+1):
                    if summary[names[SHEET]].cell(sum_header_row, col).value.lower()==target_list[item]:
                        temp_list.append(col)
                        break
            manu_col.append(temp_list)
        check_flag = True
        for i in range (1, len(names)):
            if manu_col[0] != manu_col[i]:
                print("Headers are in different rows among sheets, pls revise")
                check_flag = False
                break
        if check_flag==True:
            return(manu_col[0])

    def create_BOM_list(): #[row, name1, pn1, (code12_1), name2, pn2, (code12_2), name3, pn3, (code12_3)], [36, 'MXIC', 'MX25L51245GMI-10G', 'CM1-00006101', 'MXIC', 'MX25L51245GMI-08G', 'CM2-00006101', None, None, None]
        BOM_list = []
        for row in range (header_row+1, sheet.max_row+1):
            if (type(sheet.cell(row, 1).value))==int:
                temp_list =[]
                temp_list.append(row)
                for col in range (len(manu_col)):
                    temp_list.append(sheet.cell(row, manu_col[col]).value)
                BOM_list.append(temp_list)
        # for i in range(len(BOM_list)):
        #     print(BOM_list[i])
        return(BOM_list)

    def create_SUM_list(): #[SHEET, part_no, name, pn, (code12)] 
        SUM_list = []
        for SHEET in range (len(names)):
            for row in range (sum_header_row+1, summary[names[SHEET]].max_row+1):
                temp_list = []
                temp_list.append(names[SHEET])
                temp_list.append(summary[names[SHEET]].cell(row, 1).value.strip())
                for col in range (len(sum_manu_col)):
                    temp_list.append(summary[names[SHEET]].cell(row, sum_manu_col[col]).value)
                if CODE12_flag=="True":
                    temp_list.append(summary[names[SHEET]].cell(row, sum_code12_col).value)
                    # print(temp_list)
                SUM_list.append(temp_list)
        # for i in range(len(SUM_list)):
        #     print(SUM_list[i])
        return (SUM_list)

    def find_aic15_col(): #find aic15 col
        for col in range (1, sheet.max_column+1):
            if sheet.cell(header_row, col).value=="AIC PN15" or sheet.cell(header_row, col).value=="Part_No1":
                return(col)

    def add_part_no_list():
        part_no_list = []
        for i in range(1, manu_num+1):
            part_no_list.append("Part_No"+str(i))
        #print(part_no_list)
        return(part_no_list)

    def check_and_add_part_no(aic15_col):
        #CHECK IF this OLD BOM is added with part_nos, & find AIC PN15
        for COL in range(1, sheet.max_column+1):
            if sheet.cell(1, COL).value == "Part_No1": #CONDITION: ONLY CHECK FOR PART_NO1
                revise_col = COL #just in case users have to edit part_nos column
            else: #this file has not added the part_nos, added 3 or 6 columns behind AIC PN15
                revise_col = aic15_col
                for i in range(len(part_no_list)): #adding part_no_list into OLD BOM
                    sheet.cell(header_row, revise_col+i).value = part_no_list[i]
                    sheet.column_dimensions[chr(64+revise_col+i)].width = 15
                    sheet.cell(header_row, revise_col+i).font = Font(bold = True)
        # for COL in range(1, new_ttl_cols+1):  #For checking header row items
        #     print(sheet.cell(header_row,COL).value)

    def create_code12_list(): # create code12 search target list    #['AIC PN1_12', 'AIC PN2_12', 'AIC PN3_12']
        temp = []
        for i in range (manu_num):
            temp.append("AIC PN"+str(i+1)+"_12")
        return (temp)

    def find_code12_col(code12_list): #BOM: search for code12's column   #[8, 11, 14]
        temp = []
        for i in range (manu_num):
            for column in range (1, sheet.max_column+1):
                if sheet.cell(header_row, column).value == code12_list[i]:
                    temp.append(column)
        return(temp)

    def find_sum_code12_col(): #18
        temp_sheet = summary[names[0]]
        for column in range (1, temp_sheet.max_column+1):
            if temp_sheet.cell(sum_header_row, column).value == "Manuf1_12Code":
                return (column)


    header_row = find_header_row() #6
    sum_header_row = find_sum_header_row() #1

    target_list = create_target_list()
    manu_col = find_manu_col(target_list) #[6, 7, 9, 10, 12, 13]
    sum_manu_col = find_sum_manu_col() #[15, 16, 18]
    code12_list = create_code12_list() #['aic pn1_12', 'aic pn2_12', ...]
    code12_col = find_code12_col(code12_list) #[8, 11 ,14]
    sum_code12_col = find_sum_code12_col()
    aic15_col = find_aic15_col() #16 #EDIT here to replace this column with part1 (+1 = insert new column, +0 = replace)

    BOM_LIST = create_BOM_list()
    SUM_LIST = create_SUM_list()

    part_no_list = add_part_no_list()
    check_and_add_part_no(aic15_col)

    print("Processing, ... code12 needed? ", CODE12_flag)

    
    if CODE12_flag == "True" and code12_col == []:
        # print(CODE12_flag, code12_col, type(code12_col))
        print("Your file didn't contain AIC PNX_12, pls add AIC PN1,2,3 and run this program again.")
        return(0)

    #METHOD 1: with code 12 -----------------------------------------------------------------------------------------------------------------------
    if CODE12_flag=="True": 
        for BOM_ROW in range (len(BOM_LIST)):
            for COL in range (1, len(BOM_LIST[0])-1, 3): #[8, 'FOXCONN', 'BB7020E-LH', 'CM1-00007022', None, None, None, None, None, None]
                temp_name, temp_pn, temp_code12 = BOM_LIST[BOM_ROW][COL], BOM_LIST[BOM_ROW][COL+1], BOM_LIST[BOM_ROW][COL+2]
                if (temp_name!= None and temp_pn != None):
                    temp_name, temp_pn = temp_name.strip().upper(), str(temp_pn).strip().upper()
                    #search in SUM_LIST
                    found_flag = False
                    for sum_row in range (len(SUM_LIST)):
                        sum_temp_name, sum_temp_pn = SUM_LIST[sum_row][2], SUM_LIST[sum_row][3]
                        if sum_temp_name != None and sum_temp_pn != None:
                            sum_temp_name, sum_temp_pn = str(sum_temp_name).upper().strip(), str(sum_temp_pn).upper().strip()
                            if sum_temp_name == temp_name and sum_temp_pn == temp_pn:
                                found_flag = True
                                sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//3).value = SUM_LIST[sum_row][1].upper()
                                sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//3).font = Font(color="000000FF")  #Blue 000000FF  #red 00FF0000
                                if temp_code12 == SUM_LIST[sum_row][4] == None:
                                    continue
                                elif temp_code12 != SUM_LIST[sum_row][4] and SUM_LIST[sum_row][4] != None:
                                    sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).value = SUM_LIST[sum_row][4].upper().strip()
                                    sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).font = Font(color="000000FF")  #Blue 000000FF  #red 00FF0000  #purple 00FF00FF
                                elif temp_code12 != SUM_LIST[sum_row][4] and SUM_LIST[sum_row][4] == None:
                                    print("BOM row: ", BOM_LIST[BOM_ROW][0], "\t", temp_name, "\t\t\t", temp_pn, "\t\t\t", "12 code not found in Summary BOM")
                                    sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).value = "not found"
                                    sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).font = Font(color="00FF0000")  #Blue 000000FF  #red 00FF0000  #purple 00FF00FF

                    if found_flag == False and COL//3==0: #aic15 -> strikethru + change code12-->not found
                        print("BOM row: ", BOM_LIST[BOM_ROW][0], "\t", temp_name, "\t\t\t", temp_pn, "\t\t\t", "manuf_name & manuf_pn not found in Summary BOM")
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//3).font = Font(color="00FF0000", strikethrough="single")  #Blue 000000FF  #red 00FF0000
                        
                        if (temp_code12 != None and SUM_LIST[sum_row][4] == None):
                            sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).font = Font(color="00FF0000", strikethrough="single")  #Blue 000000FF  #red 00FF0000

                    elif found_flag == False and COL//3 != 0:
                        print("BOM row: ", BOM_LIST[BOM_ROW][0], "\t", temp_name, "\t\t\t", temp_pn, "\t\t\t", "manuf_name & manuf_pn not found in Summary BOM")
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//3).value = "not found"
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//3).font = Font(color="00FF0000")  #Blue 000000FF  #red 00FF0000
                        
                        if (temp_code12 != None and SUM_LIST[sum_row][4] == None):
                            sheet.cell(BOM_LIST[BOM_ROW][0], code12_col[COL//3]).font = Font(color="00FF0000", strikethrough="single")  #Blue 000000FF  #red 00FF0000

    #METHOD 1: with code 12 -----------------------------------------------------------------------------------------------------------------------

    #METHOD 2: without code12 ----------------------------------------------------------------------------------------------------------------------
    else:
        for BOM_ROW in range (len(BOM_LIST)):
            for COL in range (1, len(BOM_LIST[0])-1, 2): #[8, 'FOXCONN', 'BB7020E-LH', 'CM1-00007022', None, None, None, None, None, None]
                temp_name, temp_pn = BOM_LIST[BOM_ROW][COL], BOM_LIST[BOM_ROW][COL+1]
                if (temp_name!= None and temp_pn != None):
                    temp_name, temp_pn = temp_name.strip().upper(), str(temp_pn).strip().upper()
                    #search in SUM_LIST
                    found_flag = False
                    for sum_row in range (len(SUM_LIST)):
                        sum_temp_name, sum_temp_pn = SUM_LIST[sum_row][2], SUM_LIST[sum_row][3]
                        if sum_temp_name != None and sum_temp_pn != None:
                            sum_temp_name, sum_temp_pn = str(sum_temp_name).upper().strip(), str(sum_temp_pn).upper().strip()
                            if sum_temp_name == temp_name and sum_temp_pn == temp_pn:
                                found_flag = True
                                sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//2).value = SUM_LIST[sum_row][1].upper()
                                sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//2).font = Font(color="000000FF")  #Blue 000000FF  #red 00FF0000

                    if found_flag == False and COL//3==0: #aic15 -> strikethru + change code12-->not found
                        print("BOM row: ", BOM_LIST[BOM_ROW][0], "\t", temp_name, "\t\t\t", temp_pn, "\t\t\t", "manuf_name & manuf_pn not found in Summary BOM")
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//2).font = Font(color="00FF0000", strikethrough="single")  #Blue 000000FF  #red 00FF0000

                    elif found_flag == False and COL//3 != 0:
                        print("BOM row: ", BOM_LIST[BOM_ROW][0], "\t", temp_name, "\t\t\t", temp_pn, "\t\t\t", "manuf_name & manuf_pn not found in Summary BOM")
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//2).value = "not found"
                        sheet.cell(BOM_LIST[BOM_ROW][0], aic15_col+COL//2).font = Font(color="00FF0000")  #Blue 000000FF  #red 00FF0000
    #METHOD 2: without code12 ----------------------------------------------------------------------------------------------------------------------

    if newfile_flag == "True":
        print(newfile_flag, "newfile flag", default_des_link.get(), type(default_des_link.get()))
        if default_des_link.get() == "":
            temp_link = link[:-5]
            link = temp_link + "_NEW_" + datetime.today().strftime('%Y-%m-%d_%H-%M-%S') + ".xlsx"
            # link = temp_link + "_NEW.xlsx"
            print("You didn't input for a new file name, your file will be saved as: ", link)
        else:
            temp_link = link[:-5]
            temp_link2 = (link[:-5] + default_des_link.get()).strip()
            if temp_link2 == temp_link or "/" in default_des_link.get() or "\\" in default_des_link.get() or ":" in default_des_link.get() or "*" in default_des_link.get() or "?"in default_des_link.get() or "\"" in default_des_link.get() or "<" in default_des_link.get() or ">"in default_des_link.get() or "|" in default_des_link.get():
                link = temp_link + "_NEW_" + datetime.today().strftime('%Y-%m-%d_%H-%M-%S') + ".xlsx"
                # link = temp_link + "_NEW.xlsx"
                print("You didn't input correct character (space /\\:*?\"<>) for a new file name, your file will be saved as: ", link)  
            else:
                link = link[:-5] + "_" + default_des_link.get().strip() + ".xlsx"
                print("You have inputted a new file name: ", default_des_link.get(), "your new file name is, ", link)
    
    # print("old book save:", old_book.save(link))
    old_book.save(link)
    print("Done, file revised, location: ", link)


root = tk.Tk()
root.title("OLD BOM")
root.geometry('1500x800')

#------------------------------------
frame = tk.Frame(root, bd=2, relief="groove", width=1000)
frame.pack(padx=10, pady=10)

default_BOM_link = tk.StringVar()
default_BOM_link.set('old/BMB-DPG0000A_B01_SIRIUS_BOM_2024-02-17_13-48-11.xlsx')
BOM_entry_label = tk.Label(frame, text="BOM File Location", font=('Arial',15,'bold'))
BOM_entry_label.grid(row=0, column=0, padx=10, pady=10)
BOM_entry = tk.Entry(frame, textvariable = default_BOM_link, font=('Arial',16), width=80)
BOM_entry.grid(row=0, column=2, padx=10, pady=10)
BOM_btn = tk.Button(frame,text="Open Folder ", command=BOM_path, font=('Arial',15,'bold'))
BOM_btn.grid(row=0, column=3, padx=10, pady=10)

default_SUM_link = tk.StringVar()
default_SUM_link.set('CX總表_CX.XLSX')
SUM_entry_label = tk.Label(frame, text="Summary File Location", font=('Arial',15,'bold'))
SUM_entry_label.grid(row=1, column=0, padx=10, pady=10)
SUM_entry = tk.Entry(frame, textvariable = default_SUM_link, font=('Arial',16), width=80)
SUM_entry.grid(row=1, column=2, padx=10, pady=10)
SUM_btn = tk.Button(frame,text="Open Folder ", command=SUM_path, font=('Arial',15,'bold'))
SUM_btn.grid(row=1, column=3, padx=10, pady=10)

newfile_label = tk.Label(frame, text="Create new file?", font=('Arial',15,'bold'))
newfile_label.grid(row=2, column=0, padx=10, pady=10)
newfile_option = tk.StringVar()   #link up to newfile_flag
newfile_chkbtn = tk.Checkbutton(frame, variable=newfile_option, onvalue="True", offvalue="False", command=newfile_needed)
newfile_chkbtn.grid(row=2, column=1, padx=10, pady=10)
newfile_chkbtn.select()

default_des_link = tk.StringVar()
default_des_link.set("")
des_entry_label = tk.Label(frame, text="New File Location", font=('Arial',15,'bold'))
des_entry_label.grid(row=2, column=2, padx=10, pady=10)
des_entry = tk.Entry(frame, textvariable = default_des_link, font=('Arial',16), width=80)
des_entry.grid(row=2, column=2, padx=10, pady=10)

# des_btn = tk.Button(frame,text="Open Folder ", command=des_path, font=('Arial',15,'bold'))
# des_btn.grid(row=2, column=3, padx=10, pady=10)

CODE12_label = tk.Label(frame, text="Fetch code 12?", font=('Arial',15,'bold'))
CODE12_label.grid(row=3, column=0, padx=10, pady=10)
CODE12_option = tk.StringVar()   #link up to CODE12_flag
CODE12_chkbtn = tk.Checkbutton(frame, variable=CODE12_option, onvalue="True", offvalue="False", command=CODE12_needed)
CODE12_chkbtn.grid(row=3, column=1, padx=10, pady=10)
CODE12_chkbtn.select()

RUN_btn = tk.Button(frame,text="RUN", command=RUN, font=('Arial',15,'bold'), width=15, bg="Green")
RUN_btn.grid(row=3, column=3, padx=10, pady=10)
#-----------------------------------------
frame2 = tk.Frame(root, bd=2, relief="groove", width=1000, height=100)
frame2.pack(padx=10, pady=10)

scrollbar = tk.Scrollbar(frame2)          # 建立滾動條
scrollbar.pack(side='right', fill='y')  # 將滾動條加在右側，垂直填滿
# 在 Frame 裡放入 text，設定 yscrollcommand=scrollbar.set
text = tk.Text(frame2, height=100, width=150, yscrollcommand=scrollbar.set)
text.pack()
scrollbar.config(command=text.yview)    # 設定 scrollbar 綁定 text 的 yview
sys.stdout = RedirectText(text)

root.mainloop()






