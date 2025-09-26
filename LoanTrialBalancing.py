import sys
import math
import os
import openpyxl 
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
from openpyxl.styles import Font,PatternFill,Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
import pymysql
import mysql.connector
import re


#! python3

print('start calling up the excel')



#set the directory 
os.chdir("C:\\Users\\daram\\pythonscripts")

#display working directory
print(os.getcwd()) 



#extract parameters from property file 
seperator="=="
keys ={}

with open('config.txt') as f:
    for line in f:
        if seperator in line:
            name, value = line.split(seperator,1)
            keys[name.strip()] = value.strip()

print("parameters -> ", keys)


#load the workbook 
wb = openpyxl.load_workbook("Template.xlsx")

 # Center-align the content of the cell
alignment = Alignment(horizontal='center', vertical='center')
alignment_with_wrap = Alignment(horizontal='center', vertical='center',wrap_text=True)

#greyout some rows 
# Define the grey fill style
grey_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="lightGray")

grey_fill_excptn_area = PatternFill(start_color="d4ebf2", end_color="d4ebf2", fill_type="solid")

green_fill = PatternFill(start_color="0099CC00", end_color="0099CC00", fill_type="lightTrellis")

red_fill = PatternFill(start_color="00FF6600", end_color="00FF6600", fill_type="lightTrellis")

fill_blank = PatternFill(start_color="00FFFFFF", end_color= "00FFFFFF", fill_type="solid")



#define default value
def defaultvalue(x):
    return 0 if x is None else x

#get the acctive sheet 
sheetname = wb["Cover Sheet"] 

#add logo 
sheetname.row_dimensions[1].height = 40
img = Image("Fiserv_log.jpg")
# Resize the image (adjust dimensions as needed)
img.width =400 #width in Pixels
img.height = 50 #height in pixels
#img.anchor ="B1"
 
sheetname.merge_cells("B1:C1")
# Add the image to a specific cell
sheetname.add_image(img,'B1')

# Define border styles
top_border = Border(
    top=Side(style='medium'),
    bottom=Side(style='thin')
    )

right_border = Border( 
    right=Side(style='medium')
    )

bottom_border = Border(
    top=Side(style='thin'),
    bottom=Side(style='medium')
    )
bottom_only_border = Border(
    bottom=Side(style='medium')
    )

bottom_only_border_thin = Border(
    bottom=Side(style='thin')
    )

# Define border styles
thick_border = Border(
    left=Side(style='medium'),
    right=Side(style='medium'),
    top=Side(style='medium'),
    bottom=Side(style='medium')
)

# Define thin border styles
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
    )

doble_border = Border( 
   # left=Side(style='double'),
   # right=Side(style='double'),
    top=Side(style='double'),
    bottom=Side(style='double')
    )

# Define border styles
left_border = Side(border_style='double')

left_border_none = Side(border_style=None) 


top=Side(style='thin')
bottom=Side(style='thin')
    

# Function to add borders without overriding existing ones
def add_border(cell, left=None, right=None, top=None, bottom=None):
    current_border = cell.border

    # Preserve existing borders and add new ones
    cell.border = Border(
        left=left if left else current_border.left,
        right=right if right else current_border.right,
        top=top if top else current_border.top,
        bottom=bottom if bottom else current_border.bottom,
    )



#display working directory
print(os.getcwd())

# Apply bold formatting to the cell
bold_font = Font(bold=True)

formattingAmountEx = keys['formattex']
formattingAmount = keys['formatt']
font_size = Font(size=50)
#define custant 
NETVAR= keys['variance']


# Create a comment
print("Add comment of accrued through date >>>>>")
comment_text = keys['commentText'] 
author = keys['authorComment']
comment = Comment(comment_text,author)

# Add the comment to the cell
sheetname['E4'].comment = comment
 
 #fill blank btw row 4 -5
for row in sheetname['A4:G5']:
    for cell in row: 
        cell.fill = fill_blank

#border the line below 3
for row in sheetname['A3:G3']:
    for cell in row: 
        cell.border = bottom_only_border_thin  

#border the line below 4
for row in sheetname['A5:G5']:
    for cell in row: 
        cell.border = bottom_only_border_thin 

#border the line below G4 
sheetname['G4'].border = bottom_only_border_thin

print("Number format parttern --> "+formattingAmount)

#set the headers 
#merge cells 
sheetname.merge_cells("A2:G2")
 #set title 
cell2 = sheetname['A2']
cell2.font = Font(name="Aptos Narrow", size=12)

sheetname['A2'] = "Loan Conversion balance Sheet" 
sheetname.row_dimensions[2].height = 20
 # Center-align the content of the cell
sheetname['A2'].alignment = alignment
 

# Define the range of cells to apply borders
cell_range = sheetname['A2:G2']

# Apply the border to each cell in the range
for row in sheetname['A7:G7']:
    for cell in row:
        cell.border = doble_border
        cell.fill = grey_fill

#fill the title 
for row in cell_range:
    for cell in row:
        cell.fill = grey_fill
        cell.border = doble_border
#end of the cell BORDERS
sheetname['H2'].border = left_border

sheetname.row_dimensions[3].height = 25
sheetname.row_dimensions[5].height = 25

 #set parameters 
sheetname['A3'] = "INSTITUTION NAME:"
sheetname['B3'] = keys['clientname']  
sheetname['D3'] = "CONVERSION/TAPE DATE:" 
sheetname['G3']=keys['conversiondate']
sheetname['D4'] = "Accrued Through Date:" 
sheetname['G4']=keys['accruedthrough']

 

sheetname['A5'] = f"BALANCED BY:  {keys['balancedby']}" 
#sheetname['B5']=keys['balancedby']
if keys['ismerger'] == "Y":
    sheetname['A6']= "MANAGER BRANCH:" 
    sheetname['B6']=keys['branch']


sheetname['B6'].font = bold_font

sheetname['A7'] = "ITEM/TASK"  
sheetname['A7'].font = bold_font
sheetname['A7'].alignment = alignment
#Setting dmpdsts
#merge cells 
sheetname.merge_cells("B7:C7")
sheetname['B7'] = "CURRENT SYSTEM" 
sheetname['B7'].font = bold_font

sheetname['B7'].alignment = alignment


#Setting DNA
#merge cells 
sheetname.merge_cells("D7:E7")
sheetname['D7'] = "DNA SYSTEM" 
sheetname['D7'].font = bold_font
# Center-align the content of the cell
sheetname['D7'].alignment = alignment
 
 #Setting Variance
 #merge cells 
sheetname.merge_cells("F7:G7")
sheetname['F7'] = "VARIANCES- SEE EXPLANATIONS BELOW" 
sheetname['F7'].font = bold_font
# Center-align the content of the cell
sheetname['F7'].alignment = alignment_with_wrap
sheetname.row_dimensions[7].height = 30
 
list_with_variance={}
tRow = 8 

def creating_the_template(p_tRow,p_bal_type,p_cml,p_cns, p_mtg,P_position,P_format,P_bal_type_key,p_top_border):
    sheetname[f'A{p_tRow}'] = p_bal_type
    sheetname[f'D{p_tRow}'] = p_cml
    sheetname[f'D{p_tRow+1}'] = p_cns
    sheetname[f'D{p_tRow+2}'] = p_mtg
    sheetname[f'F{p_tRow}'] = P_position
    sheetname[f'G{p_tRow}'] = f"=C{p_tRow}+C{p_tRow+1}+C{p_tRow+2}-E{p_tRow}-E{p_tRow+1}-E{p_tRow+2}"
    #format currency
    sheetname[f'G{p_tRow}'].number_format = P_format 
    list_with_variance[P_bal_type_key] = f'G{p_tRow}'
    #border the line 
    for prow in sheetname[f'A{p_tRow}:G{p_tRow}']:
        for top_cell in prow:
            top_cell.border = p_top_border  

def creating_the_template_amrt(p_tRow,p_bal_type,p_amrt, P_position,P_format,P_bal_type_key,p_top_border):
    sheetname[f'A{p_tRow}'] = p_bal_type
    sheetname[f'D{p_tRow}'] = p_amrt 
    sheetname[f'F{p_tRow}'] = P_position
    sheetname[f'G{p_tRow}'] = f"=C{p_tRow}+C{p_tRow+1}+C{p_tRow+2}-E{p_tRow}-E{p_tRow+1}-E{p_tRow+2}" 
    #format currency
    sheetname[f'G{p_tRow}'].number_format = P_format 
    list_with_variance[P_bal_type_key] = f'G{p_tRow}'
    #border the line 
    for p_row in sheetname[f'A{p_tRow}:G{p_tRow}']:
        for armt_top_cell in p_row:
            armt_top_cell.border = p_top_border 

creating_the_template(tRow,"Principal Balance","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(1)",formattingAmount,"PRINCIPALBALANCE",top_border)  

tRow = tRow+3

sheetname[f'A{tRow}'] = "Accrued Interest"
sheetname[f'D{tRow}'] = "CM_TRIAL"
sheetname[f'D{tRow+1}'] = "CN_TRIAL"
sheetname[f'D{tRow+2}'] = "MG_TRIAL"
sheetname[f'F{tRow}'] = "(2)"

sheetname[f'A{tRow+3}'] = "Non-Accrued Interest"
sheetname[f'D{tRow+3}'] = "CM_TRIAL"
sheetname[f'D{tRow+4}'] = "CN_TRIAL"
sheetname[f'D{tRow+5}'] = "MG_TRIAL"
sheetname[f'G{tRow}'] = f"=C{tRow}+C{tRow+1}+C{tRow+2}-E{tRow}-E{tRow+1}-E{tRow+2}-E{tRow+3}-E{tRow+4}-E{tRow+5}"
#format currency
sheetname[f'G{tRow}'].number_format = formattingAmount 
list_with_variance['ACCRUEDINTEREST'] = f'G{tRow}'

#border the line 
for row in sheetname[f'A{tRow}:G{tRow}']:
    for prin_top_cell in row:
        prin_top_cell.border = top_border   

tRow = tRow+6
creating_the_template(tRow,"Escrow Balance","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(3)",formattingAmount,"ESCROWBALANCE",top_border)

tRow = tRow+3
creating_the_template(tRow,"Loans In Process (LIP)","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(4)",formattingAmount,"LOANSINPROCESS",top_border)

tRow = tRow+3

creating_the_template(tRow,"Late Charge","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(5)",formattingAmount,"LATECHARGES",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"Deferred Fees","LN_AMRT", "(6)",formattingAmount,"DEFERREDFEES",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"Deferred Costs","LN_AMRT", "(7)",formattingAmount,"DEFERREDCOSTS",top_border)
 
tRow = tRow+3

sheetname[f'A{tRow}'] = "Original Comm (LOC)"
sheetname[f'D{tRow}'] = "CM_TRIAL"
sheetname[f'D{tRow+1}'] = "CN_TRIAL"
sheetname[f'D{tRow+2}'] = "MG_TRIAL"
sheetname[f'D{tRow+3}'] = "ML_TRIAL"
sheetname[f'F{tRow}'] = "(8)"
sheetname[f'G{tRow}'] = f"=C{tRow}+C{tRow+1}+C{tRow+2}-E{tRow}-E{tRow+1}-E{tRow+2}-E{tRow+3}"

#format currency
sheetname[f'G{tRow}'].number_format = formattingAmount 
list_with_variance['CREDITLIMIT'] = f'G{tRow}'

#border the line 
for row in sheetname[f'A{tRow}:G{tRow}']:
    for prin_top_cell in row:
        prin_top_cell.border = top_border  

tRow = tRow+4
creating_the_template(tRow,"Charge-off Balance","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(9)",formattingAmount,"CHARGEOFFBALANCE",top_border)
 
tRow = tRow+3
creating_the_template(tRow,"Unapplied Balance","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(10)",formattingAmount,"UNAPPLIEDBALANCE",top_border)

tRow = tRow+3
creating_the_template(tRow,"Investor Balance","CM_TRIAL/IL_TRIAL","CN_TRIAL/IL_TRIAL", "MG_TRIAL/IL_TRIAL","(11)",formattingAmount,"INVESTORBALANCE",top_border)

tRow = tRow+3
creating_the_template(tRow,"Participation","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(12)",formattingAmount,"PARTICIPATION",top_border)
 
tRow = tRow+3
creating_the_template(tRow,"YTD Interest","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(13)",formattingAmount,"YTDINTEREST",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"YTD Late Charge Paid","MM_YTD", "(14)",formattingAmount,"YTDLATECHARGEPAID",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"YTD Taxes","MM_YTD", "(15)",formattingAmount,"YTDTAXES",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"YTD Points Paid","MM_YTD", "(16)",formattingAmount,"YTDPOINTSPAID",top_border)

tRow = tRow+3
creating_the_template_amrt(tRow,"YTD PMI Paid","MM_YTD", "(17)",formattingAmount,"YTDPMIPAID",top_border)

tRow = tRow+3
creating_the_template(tRow,"Shadow Accounting IPTP","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(18)",formattingAmount,"SHADOWACCOUNTINGIPTP",top_border)

tRow = tRow+3

creating_the_template(tRow,"Forebearance Balance","CM_TRIAL","CN_TRIAL", "MG_TRIAL","(19)",formattingAmount,"FOREBEARANCEBALANCE",top_border)

#border the line 
for row in sheetname[f'A{tRow+2}:G{tRow+2}']:
    for prin_top_cell in row:
        prin_top_cell.border = bottom_border  

def def_switch_amt(value):
    return None if value==0 else value




def update_the_dmpdata_and_DNA_value(p_workbook_row, P_increment_row, p_source_data, p_dmpSum,p_dnasum):
    if p_source_data is not None:
        sheetname[f'B{p_workbook_row + P_increment_row}'] = p_source_data
    if p_dmpSum != 0:
        sheetname[f'C{p_workbook_row + P_increment_row}'] = p_dmpSum

    sheetname[f'E{p_workbook_row + P_increment_row}'] = p_dnasum


def update_the_dmpdata_and_DNA_value_lessthan3Major(p_workbook_row, P_increment_row, p_source_data, p_dmpSum, 
                                     p_dnasum,p_incr_dmp=None,p_incr_source=None):
    if p_incr_source ==P_increment_row and p_source_data is not None:
        sheetname[f'B{p_workbook_row + P_increment_row}'] = p_source_data
    elif p_source_data is not None:
        sheetname[f'B{p_workbook_row + p_incr_source}'] = p_source_data

    if p_incr_dmp==P_increment_row and p_dmpSum !=0:
        sheetname[f'C{p_workbook_row + P_increment_row}'] = p_dmpSum
    elif p_dmpSum != 0:
        sheetname[f'C{p_workbook_row + p_incr_dmp}'] = p_dmpSum
    #DNA Major follow the same format
    sheetname[f'E{p_workbook_row + P_increment_row}'] = p_dnasum

#Connection to DB 
print("Connection to DB.....")
try:
     # Establish the connection
    conn = pymysql.connect(host = keys['dbhost'],
    port = int(3306),
    user = keys['dbusername'],
    password = keys['dbpassword'],
    db = keys['dbname'])
except Exception as e:
     print(e)
# Check if the connection is successful
if conn:
     print ("connection successful") 

# Create a cursor object
cursor = conn.cursor()
 
# Write and execute the SELECT query
query = keys["loanbalancing"] #query in property file 
cursor.execute(query)

# Fetch all rows from the executed query
results = cursor.fetchall()

print(f"list_with_variance >>>>, {list_with_variance} list_with_variance['PRINCIPALBALANCE'] >> {list_with_variance['PRINCIPALBALANCE'][1:]}")

lRow = 0
 
dmpAmtypp=0
dnaSumypp=0
dmpAmtyppts=0
dnaSumyppts=0
dmpAmtyplate=0
dnaSumyplate=0
dmpAmtyptaxes=0
dnaSumyptaxes=0
dnaSumFee=0 
dmpAmtFee=0 
dmpAmtCost=0 
dnaSumCost=0
dmpdatayn='N' 
dmpdatayn_step_one='N'
counter_invest=0
counterYtdInt=0
counter_chgoff=0
counter_lip=0
counter_part=0
counter_shad=0
counter_unap=0
counter_frbr=0
 
# Print the results
for row in results:
    #print(row)
    
    if row[1] =='PRINCIPALBALANCE':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['PRINCIPALBALANCE'][1:])
        if row[4]=='CML':
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
            #sheetname[f'C{lRow}'] = row[2]
            #sheetname[f'D{lRow}'] = row[3]
            #sheetname[f'F{lRow}'] = row[5]
        if row[4]=='CNS':
            update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
        if row[4]=='MTG':
            update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
    elif row[1] =='ACCRUEDINTEREST':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['ACCRUEDINTEREST'][1:])
        if row[4]=='CML':
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        if row[4]=='CNS':
            update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
        if row[4]=='MTG':
            update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
    elif row[1] =='ESCROWBALANCE':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['ESCROWBALANCE'][1:])
        if row[4]=='CML':
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        if row[4]=='CNS':
            update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
        if row[4]=='MTG':
            update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
    elif row[1] =='LOANSINPROCESS':
        if counter_lip == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_lip=counter_lip + 1
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['LOANSINPROCESS'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='LATECHARGES':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['LATECHARGES'][1:])
        if row[4]=='CML':
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        if row[4]=='CNS':
            update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
        if row[4]=='MTG':
            update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
    elif row[1] =='DEFERREDFEES':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['DEFERREDFEES'][1:]) 
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtFee = dmpAmtFee + row[3]
                sheetname[f'C{lRow}'] = dmpAmtFee
            if row[5] is not None:
                dnaSumFee = dnaSumFee + row[5]
                sheetname[f'E{lRow}'] = dnaSumFee 

    elif row[1] =='DEFERREDCOSTS':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['DEFERREDCOSTS'][1:])
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtCost = dmpAmtCost + row[3]
                sheetname[f'C{lRow}'] = dmpAmtCost
            if row[5] is not None:
                dnaSumCost = dnaSumCost + row[5]
                sheetname[f'E{lRow}'] = dnaSumCost 

    elif row[1] =='CREDITLIMIT':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['CREDITLIMIT'][1:])
        if row[4]=='CML':
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        if row[4]=='CNS':
            update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
        if row[4]=='MTG':
            update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
        if row[4]=='MLN':
            update_the_dmpdata_and_DNA_value(lRow, 3, row[2], row[3], row[5])
    elif row[1] =='CHARGEOFFBALANCE':
        if counter_chgoff == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_chgoff=counter_chgoff + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['CHARGEOFFBALANCE'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='UNAPPLIEDBALANCE':
        if counter_unap == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_unap=counter_unap + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['UNAPPLIEDBALANCE'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='INVESTORBALANCE':
        if counter_invest == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_invest=counter_invest + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['INVESTORBALANCE'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='PARTICIPATION':
        if counter_part == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_part=counter_part + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['PARTICIPATION'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='YTDINTEREST':
        if counterYtdInt == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counterYtdInt=counterYtdInt + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['YTDINTEREST'][1:])
        print(f"YTDINTEREST dmpdatayn - {dmpdatayn} - dmpdatayn_step_one {dmpdatayn_step_one} ")
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='YTDLATECHARGEPAID':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['YTDLATECHARGEPAID'][1:])
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtyplate = dmpAmtyplate + row[3]
                sheetname[f'C{lRow}'] = dmpAmtyplate
            if row[5] is not None:
                dnaSumyplate = dnaSumyplate + row[5]
                sheetname[f'E{lRow}'] = dnaSumyplate 

    elif row[1] =='YTDTAXES':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['YTDTAXES'][1:]) 
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtyptaxes = dmpAmtyptaxes + row[3]
                sheetname[f'C{lRow}'] = dmpAmtyptaxes
            if row[5] is not None:
                dnaSumyptaxes = dnaSumyptaxes + row[5]
                sheetname[f'E{lRow}'] = dnaSumyptaxes 

    elif row[1] =='YTDPOINTSPAID':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['YTDPOINTSPAID'][1:])
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtyppts = dmpAmtyppts + row[3]
                sheetname[f'C{lRow}'] = dmpAmtyppts
            if row[5] is not None:
                dnaSumyppts = dnaSumyppts + row[5]
                sheetname[f'E{lRow}'] = dnaSumyppts 

    elif row[1] =='YTDPMIPAID':
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['YTDPMIPAID'][1:])
        if row[4]=='CML' or row[4]=='CNS' or row[4]=='MTG':
            if row[2] is not None:
                sheetname[f'B{lRow}'] = row[2]
            if  row[3] is not None:
                dmpAmtypp = dmpAmtypp + row[3]
                sheetname[f'C{lRow}'] = dmpAmtypp
            if row[5] is not None:
                dnaSumypp = dnaSumypp + row[5]
                sheetname[f'E{lRow}'] = dnaSumypp 

    elif row[1] =='SHADOWACCOUNTINGIPTP':
        if counter_shad == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_shad=counter_shad + 1
        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['SHADOWACCOUNTINGIPTP'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)

    elif row[1] =='FOREBEARANCEBALANCE':
        if counter_frbr == 0 and dmpdatayn =='Y' or dmpdatayn_step_one=='Y':
            #reset 
            dmpdatayn ='N'
            dmpdatayn_step_one='N'
        counter_frbr=counter_frbr + 1

        print("BAL CATEGORY ->>", row[1] , row[4])
        lRow = int(list_with_variance['FOREBEARANCEBALANCE'][1:])
        if row[4]=='CML':
            if row[2] is not None:
                dmpdatayn='Y'
            update_the_dmpdata_and_DNA_value(lRow, 0, row[2], row[3], row[5])
        elif row[4]=='CNS':
            if row[2] is not None:
                dmpdatayn_step_one='Y'
            if dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value(lRow, 1, row[2], row[3], row[5])
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 1, row[2], row[3], row[5],0,0)
        elif row[4]=='MTG':   
            if dmpdatayn_step_one=='Y':      
                update_the_dmpdata_and_DNA_value(lRow, 2, row[2], row[3], row[5])
            elif dmpdatayn=='Y':
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],1,1)
            else:
                update_the_dmpdata_and_DNA_value_lessthan3Major(lRow, 2, row[2], row[3], row[5],0,0)
    

else:
    print ("Clossing connection")
# Close the connection when done 
cursor.close()
conn.close()    

print(" Max rows >>>>>>>>>>>>> I am here ",sheetname.max_row)
#bold row E
for row in range(8, sheetname.max_row+2):
    cell = sheetname[f"D{row}"]
   # cell.font =bold_font
    cell.alignment = alignment
    #format currency amount DNA values
    currencycellDNA = sheetname[f"E{row}"] 
    currencycellDNA.number_format = formattingAmount 
    #format currency amount Dmpdata values
    currencycellDmp = sheetname[f"C{row}"] 
    currencycellDmp.number_format = formattingAmount 

    dmpdatabalsource = sheetname[f"B{row}"]
    dmpdatabalsource.alignment = alignment

    balanceNumber = sheetname[f"F{row}"]
    balanceNumber.alignment = alignment
    
    

# Add themed text to the column
color_font = Font(color="FF0000")

        
#auto size the entire excel 
for idx, col in enumerate(sheetname.columns, 1):
    sheetname.column_dimensions[get_column_letter(idx)].auto_size = True


#tracking the last exception cell 
countCell = sheetname.max_row + 4 #int(keys['startCell']) 
fillCount = countCell-4
#fill black between bal category and exceptions explaination condition 
for row in sheetname[f"A{fillCount}:G{fillCount+3}"]:
    for cell in row: 
        cell.fill = fill_blank

#apply the double borders 
for doubleBoarder in sheetname[f"B8:B{fillCount-1}"]:
    for cell in doubleBoarder: 
        add_border(cell,left_border)  
 
for doubleBoarder in sheetname[f"D8:D{fillCount-1}"]:
    for cell in doubleBoarder: 
        add_border(cell,left_border)  

for doubleBoarder in sheetname[f"H7:H{fillCount-1}"]:
    for cell in doubleBoarder: 
        add_border(cell,left_border)

for doubleBoarder in sheetname[f"F8:F{fillCount-1}"]:
    for cell in doubleBoarder: 
        add_border(cell,left_border)


global_countcell = 0
#populating the exceptions
def update_the_exception_condition(p_countCell, p_taskitems,p_bal_type, p_increment_row,p_net_val,p_color_font,p_add_Dmpdata_minus_dna_cell):
    global global_countcell
    print("festus===>>>row ", sheetname.max_row)
    global_countcell= sheetname.max_row
    sheetname[f"A{global_countcell}"] = p_taskitems
    list_with_value[p_bal_type]=  global_countcell
    print(list_with_value)
    global_countcell+=1
    #sheetname[f"A{countCell}"] = "    Loans with balances not converting" #chnages to exceptn
    sheetname[f"F{global_countcell}"] = p_net_val
    sheetname[f"F{global_countcell}"].font = p_color_font
    sheetname[f"F{global_countcell}"].alignment = alignment
    sheetname[f"G{global_countcell}"] = p_add_Dmpdata_minus_dna_cell
    if p_bal_type in ('CREDITLIMIT'): #,'ACCRUEDINTEREST'
        global_countcell+=p_increment_row+1
    else:
        global_countcell+=p_increment_row
        #Create grey fill 
    for prow in sheetname[f"A{global_countcell}": f"G{global_countcell}"]:
        for expl_top_cell in prow:
            expl_top_cell.border = top_border 
            expl_top_cell.fill = grey_fill_excptn_area 

  #  for pfill in sheetname[f"A{global_countcell-3}": f"G{global_countcell-1}"]:
  #     for fill_the_cell in pfill: 
  #        fill_the_cell.fill = fill_blank 




print("Start creating exception worksheet tabs for balancing category with variances#####...." )

sheetname[f'A{countCell-1}'] = "Explanation of any out of balance conditions:" 

#Border the excel to medium 
for row in sheetname[f'A{countCell}:G{countCell}']:
    for expl_top_cell in row:
        expl_top_cell.border = top_border 
        expl_top_cell.fill = grey_fill_excptn_area 


list_with_value={}


#create worksheet for the exception 
for row in range(8, countCell-4):
    Taskno=sheetname[f"F{row}"].value
    Taskname=sheetname[f"A{row}"].value
    if not Taskno ==None:
        Dmpdata_minus_dna_cell =(defaultvalue(sheetname[f"C{row}"].value), defaultvalue(sheetname[f"C{row+1}"].value), defaultvalue(sheetname[f"C{row+2}"].value),
                    - defaultvalue(sheetname[f"E{row}"].value), -defaultvalue(sheetname[f"E{row+1}"].value), - defaultvalue(sheetname[f"E{row+2}"].value)
                    )
        add_Dmpdata_minus_dna_cell = round(math.fsum(Dmpdata_minus_dna_cell),2)
        print(Taskname +" Variance# " + str(add_Dmpdata_minus_dna_cell))

        if not add_Dmpdata_minus_dna_cell ==0:
            #sheetname[f"G{row}"].fill = green_fill  
            mytable = str.maketrans("("," ")
            print(f"{Taskno.translate(mytable)}  {Taskname}")
            taskitems=f"{Taskno.translate(mytable)}  {Taskname}"
            exceptionsheet = wb.create_sheet(taskitems) 

            if Taskname.lower() == 'principal balance':
                #populating the exceptions 
                update_the_exception_condition(countCell, taskitems,"PRINCIPALBALANCE", 3, NETVAR,color_font,add_Dmpdata_minus_dna_cell)   
                
            elif Taskname.lower() == 'accrued interest': 
                 countCell+=4
                 update_the_exception_condition(countCell, taskitems,"ACCRUEDINTEREST", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell) 
                       
            elif Taskname.lower() == 'escrow balance': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"ESCROWBALANCE", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell) 
            
            elif Taskname.lower() == 'late charge':
                countCell+=4 
                update_the_exception_condition(countCell, taskitems,"LATECHARGES", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell) 
            
            elif Taskname.lower() == 'loans in process (lip)':
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"LOANSINPROCESS", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)  
                        
            elif Taskname.lower() == 'deferred fees': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"DEFERREDFEES", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)  
                        
            elif Taskname.lower() == 'deferred costs':
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"DEFERREDCOSTS", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)  
                        
            elif Taskname.lower() == 'original comm (loc)':
                countCell+=4 
                update_the_exception_condition(countCell, taskitems,"CREDITLIMIT", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)  
            
            elif Taskname.lower() == 'charge-off balance': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"CHARGEOFFBALANCE", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell) 
            
            elif Taskname.lower() == 'unapplied balance':
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"UNAPPLIEDBALANCE", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)  
                
            elif Taskname.lower() == 'investor balance': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"INVESTORBALANCE", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
                        
            elif Taskname.lower() == 'participation': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"PARTICIPATION", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
                        
            elif Taskname.lower() == 'ytd interest': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"YTDINTEREST", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
                        
            elif Taskname.lower() == 'ytd late charge paid':
                countCell+=4 
                update_the_exception_condition(countCell, taskitems,"YTDLATECHARGEPAID", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
            
            elif Taskname.lower() == 'ytd taxes': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"YTDTAXES", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
            
            elif Taskname.lower() == 'ytd points paid': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"YTDPOINTSPAID", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
            
            elif Taskname.lower() == 'ytd pmi paid': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"YTDPMIPAID", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
                
            elif Taskname.lower() == 'shadow accounting iptp': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"SHADOWACCOUNTINGIPTP", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)

            elif Taskname.lower() == 'forebearance balance': 
                countCell+=4
                update_the_exception_condition(countCell, taskitems,"FOREBEARANCEBALANCE", 3,NETVAR,color_font,add_Dmpdata_minus_dna_cell)
                



# Apply the grey fill to the specified range
for key, value in list_with_variance.items(): 
     changecell = str.maketrans("G","B")
     getcellnumber = str.maketrans("G"," ")
     cell=f"{value.translate(changecell)}" 
     cellno=f"{value.translate(getcellnumber)}" 
     splitcellAlp = cell[:1]
     splitcellnum = cell[1:]
     increasecell= f"{splitcellAlp}{int(splitcellnum)+1}"
     increasecell2 = f"{splitcellAlp}{int(splitcellnum)+2}"
     empty_category = sheetname[cell].value
     #print(f"Festus grey increasecell>>> {increasecell} increasecell2 >>>> {increasecell2} cell >>>>>> {cell} cellno>>>>> {cellno} value>>>>{value} ")
     empty_category1 = sheetname[increasecell].value
     empty_category2 = sheetname[increasecell2].value
     if  empty_category ==None and empty_category1 ==None and empty_category2 ==None:
         end_cell = int(cellno.strip())+2
         grey_range = sheetname[f'A{cellno.strip()}:G{end_cell}']
         for row in grey_range:
              for cell in row:
                   cell.fill = grey_fill 
         
         
def updateException(index):
    return 'N' if index is None or index ==0 else 'Y'

    
def update_exception_loan_not_converting(baltype, bal_value, prow, categorybal_comment):
            if categorybal_comment[-7:] =="balance":
                p_categorybal_comment=categorybal_comment[:-7]
                sheetname[f"A{list_with_value[baltype]+prow}"] =  f"Loans with {p_categorybal_comment} balances not converting"
                sheetname[f"E{list_with_value[baltype]+prow}"] = defaultvalue(bal_value)
            else:
                sheetname[f"A{list_with_value[baltype]+prow}"] =  f"Loans with {categorybal_comment} balances not converting"
                sheetname[f"E{list_with_value[baltype]+prow}"] = defaultvalue(bal_value)

def update_exception_loan_others(baltype, pre_bal_value_idx1, pre_bal_value_idx2, curr_bal_value_idx3 , curr_row, pre_row):
            if updateException(pre_bal_value_idx1)=='Y':
                    sheetname[f"A{list_with_value[baltype]+curr_row}"] = pre_bal_value_idx2.capitalize()
                    sheetname[f"E{list_with_value[baltype]+curr_row}"] = defaultvalue(curr_bal_value_idx3)
            else:
                    sheetname[f"A{list_with_value[baltype]+pre_row}"] = pre_bal_value_idx2.capitalize()
                    sheetname[f"E{list_with_value[baltype]+pre_row}"] = defaultvalue(curr_bal_value_idx3)

def update_exception_loan_others_step_two(baltype, pre_bal_value_idx1, pre_bal_value_idx2, curr_bal_value_idx3 ,curr_bal_value_idx4, curr_row, pre_row):
            if updateException(pre_bal_value_idx1)=='Y' and updateException(pre_bal_value_idx2)=='Y':
                    sheetname[f"A{list_with_value[baltype]+curr_row}"] = curr_bal_value_idx3.capitalize()
                    sheetname[f"E{list_with_value[baltype]+curr_row}"] = defaultvalue(curr_bal_value_idx4)
            else:
                    sheetname[f"A{list_with_value[baltype]+pre_row}"] = curr_bal_value_idx3.capitalize()
                    sheetname[f"E{list_with_value[baltype]+pre_row}"] = defaultvalue(curr_bal_value_idx4)




try:
     # Establish the connection
    conn = pymysql.connect(host = keys['dbhost'],
    port = int(3306),
    user = keys['dbusername'],
    password = keys['dbpassword'],
    db = keys['dbname'])
except Exception as e:
     print(e)
     
# Create a cursor object
cursor = conn.cursor()
# Write and execute the SELECT query
queryvariances = keys["loanbalancingvariance"]
cursor.execute(queryvariances)

# Fetch all rows from the executed query
results = cursor.fetchall()

headers = [description[0] for description in cursor.description ]

print(headers)
      
       
list_of_exception_position =[]

# Print the results
for row in results: 
   # print("Exception to process -->", row[0])

    for key in list_with_value.keys():

        if row[0]==key:
            print(f"find a match:  {row[0]}  ==  {key} ")
            if updateException(row[1])=='Y':
                update_exception_loan_not_converting(key, row[1], 1, key.lower() )
                 
            if updateException(row[2])=='Y' and updateException(row[3])=='Y':
                update_exception_loan_others(key, row[1], row[2], row[3] , 2, 1)
                 
            if updateException(row[4])=='Y' and updateException(row[5])=='Y':
                update_exception_loan_others_step_two(key, row[2], row[3], row[4] ,row[5], 3, 2)
                

            if updateException(row[6])=='Y' and updateException(row[7])=='Y':
                update_exception_loan_others_step_two(key, row[4], row[5], row[6] ,row[7], 4, 3)
                 
                
            #balance the exception 
            sheetname[f"G{list_with_value[key]+1}"] = F"= {list_with_variance[key]}-{f"E{list_with_value[key]+1}"}-{f"E{list_with_value[key]+2}"}-{f"E{list_with_value[key]+3}"}" 

            sheetname[f"G{list_with_value[key]+1}"].number_format = formattingAmountEx 
            
            #print("list_of_exception_position ==========", list_of_exception_position)
        
   
        

cursor.close()
conn.close()


#format the currency amt for exception section
print("Number Format - exeception section")
for row in range(int(keys['startCell']),sheetname.max_row):
     print(f"format amount area, E{row} ")
     sheetname[f"E{row}"].number_format = formattingAmount  
 
#add double border to the exception explaination areas 
start_cell =int(keys['startCell']) - 1
end_cell = sheetname.max_row-1
for doubleBoarderEx in sheetname[f"E{start_cell}:E{end_cell}"]:
    for cell in doubleBoarderEx: 
        add_border(cell,left_border)

for doubleBoarderEx in sheetname[f"F{start_cell}:F{end_cell}"]:
    for cell in doubleBoarderEx: 
        add_border(cell,left_border)

for doubleBoarderEx in sheetname[f"H{start_cell}:H{end_cell+1}"]:
    for cell in doubleBoarderEx: 
        add_border(cell,left_border)

#fill black  in the exceptions explaination areas function
def add_fill_blank_vertical_line(pCell_start,pcell_end, p_start_cell, p_end_cell, p_top, p_bottom):
    for row in sheetname[f"{pCell_start}{p_start_cell}:{pcell_end}{p_end_cell}"]:
        for cell in row: 
            add_border(cell,None,None,p_top,p_bottom)


add_fill_blank_vertical_line('A','G',start_cell,end_cell,top,bottom)

 


alphabet =[
  'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z',
  'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW', 'AX', 'AY', 'AZ',
  'BA', 'BB', 'BC', 'BD', 'BE', 'BF', 'BG', 'BH', 'BI', 'BJ', 'BK', 'BL', 'BM', 'BN', 'BO', 'BP', 'BQ', 'BR', 'BS', 'BT', 'BU', 'BV', 'BW', 'BX', 'BY', 'BZ',
  'CA', 'CB', 'CC', 'CD', 'CE', 'CF', 'CG', 'CH', 'CI', 'CJ', 'CK', 'CL', 'CM', 'CN', 'CO', 'CP', 'CQ', 'CR', 'CS', 'CT', 'CU', 'CV', 'CW', 'CX', 'CY', 'CZ',
  'DA', 'DB', 'DC', 'DD', 'DE', 'DF', 'DG', 'DH', 'DI', 'DJ', 'DK', 'DL', 'DM', 'DN', 'DO', 'DP', 'DQ', 'DR', 'DS', 'DT', 'DU', 'DV', 'DW', 'DX', 'DY', 'DZ',
  'EA', 'EB', 'EC', 'ED', 'EE', 'EF', 'EG', 'EH', 'EI', 'EJ', 'EK', 'EL', 'EM', 'EN', 'EO', 'EP', 'EQ', 'ER', 'ES', 'ET', 'EU', 'EV', 'EW', 'EX', 'EY', 'EZ',
  'FA', 'FB', 'FC', 'FD', 'FE', 'FF', 'FG', 'FH', 'FI', 'FJ', 'FK', 'FL', 'FM', 'FN', 'FO', 'FP', 'FQ', 'FR', 'FS', 'FT', 'FU', 'FV', 'FW', 'FX', 'FY', 'FZ',
  'GA', 'GB', 'GC', 'GD', 'GE', 'GF', 'GG', 'GH', 'GI', 'GJ', 'GK', 'GL', 'GM', 'GN', 'GO', 'GP', 'GQ', 'GR', 'GS', 'GT', 'GU', 'GV', 'GW', 'GX', 'GY', 'GZ'
]


try:
     # Establish the connection
    conn = pymysql.connect(host = keys['dbhost'],
    port = int(3306),
    user = keys['dbusername'],
    password = keys['dbpassword'],
    db = keys['dbname'])
except Exception as  e:
     print(e)
     
# Create a cursor object
cursor = conn.cursor()

sheets = wb.sheetnames  
oldsheetmajor = ""
print("-->>> ", sheets)  
 

queryloop = keys['loanqueryExceptions']
cursor.execute(queryloop)
ListofException = cursor.fetchall()

for x in range(len(ListofException)):
     print("------------------------------------------------------------------------------------------------------------")
     oldsheetmajor_count=0
     
     data = ListofException[x] 

     retrieveQueryparameters = []  
     for i in data:
         retrieveQueryparameters.append(i)

     exceptQuery = retrieveQueryparameters[2] #Extract the query from database
     cursor.execute(exceptQuery)
     exceptionresults = cursor.fetchall()
    
     print(f"retrieveQueryparameters >>>>>>>  {retrieveQueryparameters} ")
     exceptionTitle = retrieveQueryparameters[3]
     sumcolumnNo = retrieveQueryparameters[5] -1
     print(f"retrieveQueryparameters >>>>>>>creating the ws title>>>  {exceptionTitle}  >>>>sumcolumnNo >>> {sumcolumnNo}")

     #loop through exception worksheet to justify  
     for xcell in range(1,len(sheets)):
        key = sheets[xcell].strip() 
        print(f"key ==>>>{key}")

        match = re.search(retrieveQueryparameters[1], # major from tbl query
                            key.upper()) #exception sheet title 

        # MAJOR BALANCING WITH SIMILAR NAMES 
        matchsecondcheck = re.search('YTD LATE', # major from tbl query
                             retrieveQueryparameters[1]) #exception sheet title 

        #print(f">>>>match>>>>>  {match}  matchsecondcheck >>>>>{matchsecondcheck}")
        
        if match:
                print(f">>>>match>>>>>  {match.group()} >>>>oldsheetmajor>>>>>> {oldsheetmajor}  >>> matchsecondcheck  >>>>   {matchsecondcheck}") 

                print("xcel>>>looping the ws titles "+str(xcell)) 

                # Get column names for the exception to populate worksheet
                columns = [desc[0] for desc in cursor.description]  

                #select a worksheet
                sheettab = wb[sheets[xcell]] # get the desired sheet name
                maxColumn=sheettab.max_column
                columnheader_count = len(columns)
                
               
                

                 # MAJOR BALANCING WITH SIMILAR NAMES ==> check late charge & ytd late charge 
                if sheettab.title.strip() == '13)  YTD Late Charge Paid' and matchsecondcheck==None:
                    print("------here---check late charge & ytd late charge ")
                    continue
                
                print(f"maxcolum of >>>>>>>> {sheettab.title} >>maxColumn>>  {maxColumn} columnheader count >>> {len(columns)} >>> alphabet[sumcolumnNo-1] >>> {alphabet[sumcolumnNo-1]}")
        
                if maxColumn > 1:
                    oldsheetmajor_count=2
                    print("oldsheetmajor_count>>>" + str(oldsheetmajor_count))

                 #UPDATE WORKBOOK TITLES 
                if oldsheetmajor_count == 0:
                    cell_start = maxColumn-1
                    #cell_end=maxColumn+len(columns) 
                    cell_end=len(columns)-1 
                    sheettab.merge_cells(f"{alphabet[cell_start]}1:{alphabet[cell_end]}1") 
                    sheettab['A1'] = exceptionTitle 
                    sheettab['A1'].alignment =alignment
                    sheettab['A1'].font =bold_font
                    #placeholder 
                    placeholderColumnToSum = alphabet[sumcolumnNo]
                else:
                    print(f"aphabet>>>>  {alphabet[maxColumn]} ")
                    #cell_start = maxColumn+1
                    cell_start = maxColumn
                    cell_end=maxColumn+len(columns)
                    sheettab.merge_cells(f"{alphabet[cell_start]}1:{alphabet[cell_end-1]}1") 
                    sheettab[f'{alphabet[cell_start]}1'] = exceptionTitle 
                    sheettab[f'{alphabet[cell_start]}1'].alignment =alignment
                    sheettab[f'{alphabet[cell_start]}1'].font =bold_font
                    #placeholder 
                    placeholderColumnToSum = alphabet[cell_start+sumcolumnNo]

                    


                # Write column headers to the Excel sheet
                for col_num, column_title in enumerate(columns, start=1):
                    if maxColumn==1:
                        sheettab.cell(row=2, column=col_num, value=column_title)
                    else:
                        #sheettab.cell(row=2, column=col_num+maxColumn+oldsheetmajor_count, value=column_title)
                        sheettab.cell(row=2, column=col_num+maxColumn, value=column_title)


            # Write data rows to the Excel sheet
                for row_num, row_data in enumerate(exceptionresults, start=2):
                    for col_num, cell_value in enumerate(row_data, start=1):
                        if maxColumn==1:
                            sheettab.cell(row=row_num+1, column=col_num, value=cell_value)
                        else:
                            #sheettab.cell(row=row_num+1, column=col_num+maxColumn+oldsheetmajor_count, value=cell_value)
                            sheettab.cell(row=row_num+1, column=col_num+maxColumn, value=cell_value)
                
             #sum the column to get exception 
                maxrow = sheettab.max_row 
                print(f"placeholderColumnToSum >>> {placeholderColumnToSum} >>>>> maxrow>>>> {maxrow}  >>>alphabet[cell_end+1]>>>>>> {alphabet[cell_end+1]}")
                if maxColumn==1:
                    sheettab[f'{alphabet[cell_end+1]}2'] = f"=sum({placeholderColumnToSum}3:{placeholderColumnToSum}{maxrow})"
                    sheettab[f'{alphabet[cell_end+1]}2'].font=color_font
                    sheettab[f'{alphabet[cell_end+1]}2'].number_format = formattingAmount  
                else:
                    sheettab[f'{alphabet[cell_end]}2'] = f"=sum({placeholderColumnToSum}3:{placeholderColumnToSum}{maxrow})"
                    sheettab[f'{alphabet[cell_end]}2'].font=color_font
                    sheettab[f'{alphabet[cell_end]}2'].number_format = formattingAmount 
            
cursor.close()
conn.close() 


sheettab =  wb["Cover Sheet"]

signTab =  sheettab.max_row + 4 
maxColumn =  sheettab.max_column 

#fill black cell after exceptions explaination condition 
for row in sheetname[f"A{signTab -3}:zz{signTab+200}"]:
    for cell in row: 
        cell.fill = fill_blank

#fill black cell after exceptions explaination condition 
for row in sheetname[f"H1:zz{signTab -3}"]:
    for cell in row: 
        cell.fill = fill_blank

print(f"signTab >>>>{signTab} >>>>>>>>adding signature and date ")

sheettab[f"A{signTab}"] = "SIGNED:" 

for row in sheetname[f'B{signTab}:C{signTab}']:
    for expl_top_cell in row:
        expl_top_cell.border = bottom_only_border  

sheettab[f"D{signTab}"] = "DATE:"

for row in sheetname[f'E{signTab}:G{signTab}']:
    for expl_top_cell in row:
        expl_top_cell.border = bottom_only_border  
 

wb.save(f"{keys["workbookFilename"]}.xlsx ")


print('Task completed successfully')


