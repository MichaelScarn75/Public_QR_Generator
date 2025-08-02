# -*- coding: utf-8 -*-
"""
Created on Thu Aug  4 09:22:20 2022

@author: user
"""
from PIL import Image, ImageDraw, ImageFont
import glob
import os
import time
from re import sub
import qrcode
from openpyxl.workbook import Workbook
from openpyxl import load_workbook

Batch_Code = []
NAV_Code = []
Desc = []
Weight = []
UOM = []
Expiry_Date = []
Cert = []
String_QrCode = []
temp = []







# Reading Next Adjacent Cell
# --------------------------------------------------------------------------------------------------

def Next_Column_Pos(each_coordinate, file_path, count=None, sheet_name=None):
    wb = load_workbook(file_path)
    wb.active = wb[sheet_name]
    ws = wb.active
    
    column_letter = sub(r'[^a-zA-Z]', '', each_coordinate)
    column_num = ''
    for i in each_coordinate:
        if i.isdigit():
            column_num += str(i)

    
    if count != None:
        column_letter = chr(ord(column_letter) + count)
        
    coord = column_letter + str(column_num)
    

    return(ws[coord].value)
    
    
# --------------------------------------------------------------------------------------------------


    
    
    
    
    
    
    
    
    
    
#Delete Every PNGs in Image Folder
# --------------------------------------------------------------------------------------------------

def Delete_All_Pic(directory):
    if os.path.exists(directory + '/Image'):
        os.chdir(directory + '/Image')
        files = glob.glob(directory + '/Image/' + '*.PNG')
    
        for i in files:
            os.remove(i)
    
    else:
        os.makedirs(directory + '/Image')
    
        
        
# --------------------------------------------------------------------------------------------------
    
    
    
    
    
    
    
    
    
    
    
    
    
    


#Find The Excel File
# --------------------------------------------------------------------------------------------------

def Find_File(filename=None, ImageLoc=None):
    Search_Path = []
    Directory = ['Downloads','Desktop','Documents','Music','Pictures','Videos']

    for count in Directory:
        temp = 'C:\\Users\\' + os.getlogin() + '\\' + count
        Search_Path.append(temp)
    
    
    if ImageLoc != None:
        complete_path = ''
    # Walking top-down from the root
        for i in Search_Path:
            for root, dir, files in os.walk(i):
                if ImageLoc in files:
                    complete_path = os.path.join(root, '')
                    return complete_path
            
    else:        
        complete_path = filename
        return complete_path
        """
    # Walking top-down from the root
        for i in Search_Path:
            for root, dir, files in os.walk(i):
                if filename in files:
                    complete_path = os.path.join(root, filename)
                    return complete_path
                """
            
    
# --------------------------------------------------------------------------------------------------













# Reading from excel file
# --------------------------------------------------------------------------------------------------
def Read_From_Excel(file_path, sheet_name):
    wb = load_workbook(file_path)
    wb.active = wb[sheet_name]
    ws = wb.active
    

    temp = []

    loop = 1
    for row in ws.iter_rows(min_col = 1, max_col = 8, min_row = 2, max_row = 40):
        for cell in row:
            if loop == 1:
                if cell.value == Next_Column_Pos(cell.coordinate,file_path,1, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,2, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,3, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,4, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,5, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,6, sheet_name) == \
                    Next_Column_Pos(cell.coordinate,file_path,7, sheet_name) == None:
                    continue

            if cell.value == None:
                temp.append('Empty')
            else:
                temp.append(cell.value)
               
            loop += 1
        loop = 1
        if (not temp) == False:
            Batch_Code.append(temp[0])
            NAV_Code.append(temp[1])
            Desc.append(temp[2])
            Weight.append(temp[3])
            UOM.append(temp[4])
            Expiry_Date.append(temp[5])
            Cert.append(temp[6])
            temp_string = str(temp[0]) + '-' + str(temp[1]) + '-' + str(temp[2]) + '-' + str(temp[3]) + '-' + str(temp[4]) + '-' + str(temp[5]) + '-' + str(temp[6])
            String_QrCode.append(temp_string)
        temp = []

# --------------------------------------------------------------------------------------------------












# Generating QR Code
# --------------------------------------------------------------------------------------------------
def Generate_QR_Code(String_QrCode, directory):
    os.chdir(directory + '/Image')
    for i in range(0, len(String_QrCode)):
        qr_img = qrcode.make(String_QrCode[i])
        qr_img.save(format(str(i+2)+'.png'))


# --------------------------------------------------------------------------------------------------








        








# Merging QR Code with Text
# --------------------------------------------------------------------------------------------------
def Merge_Txt_With_QR_Code_And_Output(font_file_path, directory):
    os.chdir(directory + '\Image')
    for i in range (0, len(Desc)):
        img = Image.open(str(i+2) + '.png')
        myfont = ImageFont.truetype(font_file_path, 23)
    
        # text box is Horizontal times Height
        # img's fill can't be 255,0,0 RGB because img is a grayscale image
        #A is opaqueness
        canvas = Image.new('RGBA', (770, 450), (255, 255, 255, 255))
        background = Image.new('RGBA', (770, 450), (255, 255, 255, 255))
        edit = ImageDraw.Draw(background)
        text = 'Batch Code: ' + str(Batch_Code[i]) + '\nDescription: ' + str(Desc[i]) + '\nWeight: ' + str(Weight[i]) + str(UOM[i]) + '\n'\
            + 'Exp Date: ' + str(Expiry_Date[i]) + '\n' + str(Cert[i])
        edit.text((0, 0), text, (0,0,0), myfont)
        img = img.resize((250,250))
        canvas.paste(img, (270,30))
        canvas.paste(background, (120, 300))
    
        canvas.save(str(i+2) + '.png')
# --------------------------------------------------------------------------------------------------








def execute(file_path, font_file_path, directory, sheet_name):

    try:
        original = os.getcwd() + '/'
        original = original.replace('\\', '/')
        print('Generating QR Code, Please Wait....\n\n')
        if Find_File(filename=file_path):
            st = time.time()
            Delete_All_Pic(directory)
            et = time.time()
            elapsed_time = et-st
            print('Delete_All_Pic function took ', elapsed_time, ' to complete!')
            

            st = time.time()
            Read_From_Excel(file_path, sheet_name)
            et = time.time()
            elapsed_time = et-st
            print('Read_From_Excel function took ', elapsed_time, ' to complete!')
            
            
            st = time.time()
            Generate_QR_Code(String_QrCode, directory)
            et = time.time()
            elapsed_time = et-st
            print('Generate_QR_Code function took ', elapsed_time, ' to complete!')
            
            
            st = time.time()
            Merge_Txt_With_QR_Code_And_Output(font_file_path, directory)
            et = time.time()
            elapsed_time = et-st
            print('Merge_Txt_With_QR_Code_And_Output function took ', elapsed_time, ' to complete!')
            
            
            print('Generated successfully!!!\n\n')
        
        else:
            print('------------------------------------\n\
                  File not found!!!!\n\
                  Check your file\'s name! (must be \'QrCode\'!)')
    
    except Exception as e:
        print(e,'\n')
    
    except ValueError as e:
        print(e,'\n')
    
    except ImportError as e:
        print(e,'\n')
    
    except ModuleNotFoundError as e:
        print(e,'\n')
    
    except AttributeError as e:
        print(e,'\n')
