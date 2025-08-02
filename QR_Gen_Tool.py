# -*- coding: utf-8 -*-
"""
Created on Sun Sep 25 21:16:42 2022

@author: user
"""

from tkinter import *
from tkinter import ttk
from PIL import ImageTk, Image
from tkinter import filedialog
import QR_gen
import os

root = Tk()
root.title('QR Code Generator')
root.geometry("600x600")
file_path = ""
font_file_path = os.getcwd() + "/OpenSansBold.ttf"
font_file_path = font_file_path.replace('\\', '/')
ImageDir = os.getcwd()
sheetnames= [""]
index = 0

def Find_File():
    global file_path
    
    
    root.file_path = filedialog.askopenfilename(initialdir="", title="Select A File", filetypes=((".xlsx Files", "*.xlsx"), ("All Files", "*.*")))
    file_path = str(root.file_path)
    
    
    if file_path == "":
        print("Nothing!")
    else:
        Load_excel_button = Button(root, text="Load Excel", font=('Helvetica', 20),command=printfile, state=ACTIVE)
        Load_excel_button.place(x=150, y=70)
    return root.file_path



def Generate_QRCode():
    global file_path
    global font_file_path
    global ImageDir
    global current_sheetnames
    global index
    global dropdownlist_dropdown
    global Status_text
    
    
    index = dropdownlist_dropdown.current()
    current_sheetnames = sheetnames[index]
    
    
    QR_gen.execute(file_path, font_file_path, ImageDir,current_sheetnames)
    Status_text.destroy()
    Status_text = Text(root, height = 12, width=40, font=('Helvetica', 15))
    Status_text.insert('end',"Generated Successfully!")
    Status_text.config(state='disabled')
    Status_text.place(x=100, y=230)
    

    

def printfile():
    from openpyxl.workbook import Workbook
    from openpyxl import load_workbook
    global sheetnames
    global dropdownlist_dropdown
    global generate_button_img
    global generate_button_lbl
    global generate_button
    global dropdownlist_img #If do not declared dropdownlist_img as global variable, it will gets garbage collected after the class is instantiated.
                            #Need to save a reference. More info visit: https://stackoverflow.com/questions/16424091/why-does-tkinter-image-not-show-up-if-created-in-a-function
    
    
    wb = Workbook()
    wb = load_workbook(file_path)

    sheetnames = wb.sheetnames
    generate_button.destroy()
    
    
    dropdownlist_img = ImageTk.PhotoImage(Image.open("Asset\\excel_logo.png").resize((50,50), Image.ANTIALIAS))
    dropdownlist_lbl = Label(image=dropdownlist_img)
    dropdownlist_lbl.place(x=92, y=120)
    
    
    dropdownlist_dropdown = ttk.Combobox(state="readonly", font=('Helvetica', 20), values=sheetnames)
    dropdownlist_dropdown.place(x=150, y=130)
    
    generate_button_lbl.destroy()
    #generate_button_img is ard a global variable, no need to declare again
    generate_button_lbl = Label(image=generate_button_img)
    generate_button_lbl.place(x=92, y=170)
    
    generate_button = Button(root, text="Generate!", command=Generate_QRCode, font=('Helvetica', 20), state=ACTIVE)
    generate_button.place(x=150, y=170)
    
    
    return 0

global Status_text
global generate_button_img
global generate_button_lbl
global generate_button

select_file_img = ImageTk.PhotoImage(Image.open("Asset\\import_file_logo.png").resize((56,56), Image.ANTIALIAS))
select_file_lbl = Label(image=select_file_img)
select_file_lbl.place(x=92, y=8)


select_file_button = Button(root, text="Select File", font=('Helvetica', 20), command=Find_File)
select_file_button.place(x=150, y=10)

Load_excel_img = ImageTk.PhotoImage(Image.open("Asset\\Load_excel_logo.jpg").resize((56,56), Image.ANTIALIAS))
Load_excel_lbl = Label(image=Load_excel_img)
Load_excel_lbl.place(x=92, y=68)


Load_excel_button = Button(root, text="Load Excel", font=('Helvetica', 20), command=printfile, state=DISABLED)
Load_excel_button.place(x=150, y=70)

generate_button_img = ImageTk.PhotoImage(Image.open("Asset\\generate_logo.png").resize((56,56), Image.ANTIALIAS))
generate_button_lbl = Label(image=generate_button_img)
generate_button_lbl.place(x=92, y=130)


generate_button = Button(root, text="Generate!", font=('Helvetica', 20), command=Generate_QRCode, state=DISABLED)
generate_button.place(x=150, y=130)


Status_text = Text(root, height = 12, width=40, font=('Helvetica', 15))
Status_text.insert('end',"Waiting for user...")
Status_text.config(state='disabled')
Status_text.place(x=100, y=230)


root.mainloop()
