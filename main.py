from tkinter import *
from datetime import date
from tkinter import filedialog
from tkinter import messagebox
from PIL import Image, ImageTk
import os
from tkinter.ttk import Combobox
import openpyxl ,xlrd
from PIL.ImageStat import Global
from openpyxl import workbook, Workbook
import  pathlib


background="#011342"
framebg="#979999"
framefg="#06283D"

root =  Tk()
root.title("Student regestration")
root.geometry("1250x700+120+100")
root.config(bg=background)



file=pathlib.Path('student_data.xlsx')
if file.exists():
    pass
else:
    file=Workbook()
    sheet=file.active
    sheet['A1']="Registration No."
    sheet['B1'] = "Name"
    sheet['C1'] = "Class"
    sheet['D1'] = "Gender"
    sheet['E1'] = "DOB"
    sheet['F1'] = "Data of Registration"
    sheet['G1'] = "Religion"
    sheet['H1'] = "Skill"
    sheet['I1'] = "Father Name"
    sheet['J1'] = "Mother Name"
    sheet['K1'] = "Father Occupation"
    sheet['L1'] = "Mother Occupation"

    file.save('student_data.xlsx')
#serch
def search():
    text=Search.get()

    Clear()
    saveButton.config(state="disabled")

    file=openpyxl.load_workbook('student_data.xlsx')
    sheet=file.active

    for row in sheet.rows:
        if row[0].value==int(text):
            name=row[0]
            # print(str(name))
            reg_no_position=str(name)[14:-1]
            reg_number=str(name)[15:-1]

            # print(reg_no_position)
            # print(reg_number)
    try:
        print(str(name))

    except:
         messagebox.showerror("invaild","Invalid registration  number!!")
    x1=sheet.cell(row=int(reg_number),column=1).value
    x2 = sheet.cell(row=int(reg_number), column=2).value
    x3 = sheet.cell(row=int(reg_number), column=3).value
    x4 = sheet.cell(row=int(reg_number), column=4).value
    x5 = sheet.cell(row=int(reg_number), column=5).value
    x6 = sheet.cell(row=int(reg_number), column=6).value
    x7 = sheet.cell(row=int(reg_number), column=7).value
    x8 = sheet.cell(row=int(reg_number), column=8).value
    x9 = sheet.cell(row=int(reg_number), column=9).value
    x10 = sheet.cell(row=int(reg_number), column=10).value
    x11 = sheet.cell(row=int(reg_number), column=11).value
    x12 = sheet.cell(row=int(reg_number), column=12).value
    # print(x1)
    # print(x2)
    # print(x3)
    # print(x4)
    # print(x5)
    # print(x6)
    # print(x7)
    # print(x8)
    # print(x9)
    # print(x10)
    # print(x11)
    # print(x12)
    Registration.set(x1)
    Name.set(x2)
    Class.set(x3)

    if x4=='Female':
        R2.select()
    else:
        R1.select()

    DOB.set(x5)
    Date.set(x6)
    Religion.set(x7)
    Skill.set(x8)
    F_name.set(x9)
    M_name.set(x10)
    F_Occupation.set(x11)
    M_Occupation.set(x12)

    img=(Image.open('student_Image/'+str(x1)+".jpg"))
    resized_image=img.resize((190,190))
    photo2=ImageTk.PhotoImage(resized_image)
    lbl.config(image=photo2)
    lbl.image=photo2
#update
def Update():
    R1 = Registration.get()
    N1 = Name.get()
    C1 = Class.get()
    selection()
    G1=gender
    D2 = DOB.get()
    D1 = Date.get()
    Re1 = Religion.get()
    S1 = Skill.get()
    fathername = F_name.get()
    mothername = M_name.get()
    F1 = F_Occupation.get()
    M1 = M_Occupation.get()

    file=openpyxl.load_workbook('student_data.xlsx')
    sheet=file.active

    for row in sheet.rows:
        if row[0].value==int(R1):
            name=row[0]
            reg_no_position=str(name)[14:-1]
            reg_number=str(name)[15:-1]
    sheet.cell(row=int(reg_number),column=1,value=R1)
    sheet.cell(row=int(reg_number), column=2, value=N1)
    sheet.cell(row=int(reg_number), column=3, value=C1)
    sheet.cell(row=int(reg_number), column=4, value=G1)
    sheet.cell(row=int(reg_number), column=5, value=D2)
    sheet.cell(row=int(reg_number), column=6, value=D1)
    sheet.cell(row=int(reg_number), column=7, value=Re1)
    sheet.cell(row=int(reg_number), column=8, value=S1)
    sheet.cell(row=int(reg_number), column=9, value=fathername)
    sheet.cell(row=int(reg_number), column=10, value=mothername)
    sheet.cell(row=int(reg_number), column=11, value=F1)
    sheet.cell(row=int(reg_number), column=12, value=M1)
    file.save(r'student_Data.xlsx')
    try:
        img.save("student_Image/"+str(R1)+".jpg")
    except:
        pass

    messagebox.showinfo("update","Update Sucessfully!!")

    Clear()








#gender
def selection():
    global gender
    value=radio.get()
    if value==1:
        gender="Male"
    else:
        gender="Female"
#exit windows
def exit():
    root.destroy()
# Show image
def showimage():
    global filename
    global img
    filename=filedialog.askopenfilename(initialdir=os.getcwd(),title="Select image",filetypes=(("JPG File","*.jpg"),("PNG File","*.png"),("All Files","*.*")))

    img=Image.open(filename)
    resized_image=img.resize((190,190))
    photo2=ImageTk.PhotoImage(resized_image)
    lbl.config(image=photo2)
    lbl.image=photo2


#Registration No.
def registration_no():
    file=openpyxl.load_workbook('student_data.xlsx')
    sheet=file.active
    row=sheet.max_row

    max_row_value=sheet.cell(row=row,column=1).value

    try:
        Registration.set(max_row_value+1)
    except:
        Registration.set("1")

#Clear
def Clear():
    global img
    Name.set('')
    DOB.set('')
    Religion.set('')
    Skill.set('')
    F_name.set('')
    M_name.set('')
    F_Occupation.set('')
    M_Occupation.set('')
    Class.set("Select Class")


    registration_no()

    saveButton.config(state="normal")

    img1=PhotoImage(file="images/focus.png")
    lbl.config(image=img1)
    lbl.image=img1

    img=""
# save
def save():
    R1=Registration.get()
    N1=Name.get()
    C1=Class.get()
    try:
        G1=gender
    except:
        messagebox.showerror("error","Please select a gender")

    D2=DOB.get()
    D1=Date.get()
    Re1=Religion.get()
    S1=Skill.get()
    fathername=F_name.get()
    mothername=M_name.get()
    F1=F_Occupation.get()
    M1=M_Occupation.get()

    if N1=="" or C1=="Select Class" or D2=="" or Re1=="" or S1=="" or fathername=="" or mothername=="" or F1=="" or M1=="":
        messagebox.showerror("error","Please complete the form! ")
    else:
        file=openpyxl.load_workbook('student_data.xlsx')
        sheet=file.active
        sheet.cell(column=1,row=sheet.max_row+1,value=R1)
        sheet.cell(column=2, row=sheet.max_row, value=N1)
        sheet.cell(column=3, row=sheet.max_row, value=C1)
        sheet.cell(column=4, row=sheet.max_row, value=G1)
        sheet.cell(column=5, row=sheet.max_row, value=D2)
        sheet.cell(column=6, row=sheet.max_row, value=D1)
        sheet.cell(column=7, row=sheet.max_row, value=Re1)
        sheet.cell(column=8, row=sheet.max_row, value=S1)
        sheet.cell(column=9, row=sheet.max_row, value=fathername)
        sheet.cell(column=10, row=sheet.max_row, value=mothername)
        sheet.cell(column=11, row=sheet.max_row, value=F1)
        sheet.cell(column=12, row=sheet.max_row, value=M1)

        file.save(r'student_data.xlsx')
        try:
            img.save(r'student_Image/'+str(R1)+".jpg")
        except:
            messagebox.showinfo("info" ,"profile picture is not available!!!!")

        messagebox.showinfo("info","Successfully  data entered")

        Clear()

        registration_no()


#top frame
Label(root,text="email:regestration@example.com",width=10,height=3,bg="#f0687c",anchor='e').pack(side=TOP,fill=X)
Label(root,text="Student Registration",width=10,height=2,bg="#c36464",fg="#fff",font=('arial',20,'bold')).pack(side=TOP,fill=X)

#Search box to update
Search=StringVar()
Entry(root,textvariable=Search,width=15,bd=2,font=('arial',20)).place(x=820,y=70)
imageicon3=PhotoImage(file="images/search.png")
srch=Button(root,text="Search",compound=LEFT,image=imageicon3,width=123,height=40,bg='#68ddfa',font=('arial',13,'bold'),command=search)
srch.place(x=1060,y=66)

imageicon4=PhotoImage(file="images/loading-arrow.png")
update_button=Button(root,image=imageicon4,bg="#c36464", width=60,height=60,command=Update)
update_button.place(x=110,y=55)

#Registration
Label(root, text="Registration no:",font=('arial',13,'bold'),fg=framebg,bg=background).place(x=30,y=150)
Label(root, text="Date:",font=('arial',13,'bold'),fg=framebg,bg=background).place(x=500,y=150)

Registration=IntVar()
Date=StringVar()
reg_entry=Entry(root,textvariable=Registration,width=15,font=('arial',10))
reg_entry.place(x=160,y=150)


registration_no()

today=date.today()
d1=today.strftime("%d/%m/%Y")
date_entry=Entry(root,textvariable=Date,width=15,font=('arial',10)).place(x=550,y=150)

Date.set(d1)

#Student details
obj=LabelFrame(root,text="Student's Details",font=20,bd=2,width=900,fg=framefg,bg=framebg,height=250,relief=GROOVE)
obj.place(x=30,y=200)

Label(obj,text="Full Name:",font='arial 13' ,bg=framebg,fg=framefg).place(x=30,y=50)
Label(obj,text="Date of Birth:",font='arial 13' ,bg=framebg,fg=framefg).place(x=30,y=100)
Label(obj,text="Gender:",font='arial 13' ,bg=framebg,fg=framefg).place(x=30,y=150)


Label(obj,text="Class:",font='arial 13' ,bg=framebg,fg=framefg).place(x=500,y=50)
Label(obj,text="Religion:",font='arial 13' ,bg=framebg,fg=framefg).place(x=500,y=100)
Label(obj,text="Skills:",font='arial 13' ,bg=framebg,fg=framefg).place(x=500,y=150)

Name=StringVar()
name_entry=Entry(obj,textvariable=Name,width=20,font=('arial',10)).place(x=160,y=50)

DOB=StringVar()
dob_entry=Entry(obj,textvariable=DOB,width=20,font=('arial',10)).place(x=160,y=100)



radio=IntVar()
R1=Radiobutton(obj,text='Male',variable=radio,value=1,bg=framebg,fg=framefg,command=selection)
R1.place(x=150,y=150)
R2=Radiobutton(obj,text='Female',variable=radio,value=2,bg=framebg,fg=framefg,command=selection)
R2.place(x=200,y=150)


Religion=StringVar()
religion_entry=Entry(obj,textvariable=Religion,width=20,font=('arial',10)).place(x=630,y=100)

Skill=StringVar()
sk_entry=Entry(obj,textvariable=Skill,width=20,font=('arial',10)).place(x=630,y=150)

Class=Combobox(obj,values=['1','2','3','4','5','6','7','8','9','10','11','12'],font=('Roboto',10),width=17,state="r")
Class.place(x=630,y=50)
Class.set("Select Class")









#Parents details
obj2=LabelFrame(root,text="Parent's Details",font=(20),bd=2,width=900,fg=framefg,bg=framebg,height=220,relief=GROOVE)
obj2.place(x=30,y=470)
Label(obj2,text="Father's Name:",font=('arial',13),bg=framebg,fg=framefg).place(x=30,y=50)
Label(obj2,text="Occupation:",font=('arial',13),bg=framebg,fg=framefg).place(x=30,y=100)
F_name=StringVar()
f_entry=Entry(obj2,textvariable=F_name,width=20,font=('arial',10)).place(x=160,y=50)
F_Occupation=StringVar()
fo_entry=Entry(obj2,textvariable=F_Occupation,width=20,font=('arial',10)).place(x=160,y=100)


Label(obj2,text="Mother's Name:",font=('arial',13),bg=framebg,fg=framefg).place(x=500,y=50)
Label(obj2,text="Occupation:",font=('arial',13),bg=framebg,fg=framefg).place(x=500,y=100)

M_name=StringVar()
m_entry=Entry(obj2,textvariable=M_name,width=20,font=('arial',10)).place(x=630,y=50)
M_Occupation=StringVar()
mo_entry=Entry(obj2,textvariable=M_Occupation,width=20,font=('arial',10)).place(x=630,y=100)


#image
f3=Frame(root,bd=3,bg="black",width=200,height=200,relief=GROOVE)
f3.place(x=1000,y=150)
img=PhotoImage(file="images/focus.png",width=200,height=200)
lbl=Label(f3,bg="white",image=img,width=200,height=200 )
lbl.place(x=0,y=0)

#button
Button(root, text="upload",width=19,height=2,font=('arial',12,"bold"),bg="lightBlue",command=showimage).place(x=1000,y=370)
saveButton=Button(root, text="Save",width=19,height=2,font=('arial',12,"bold"),bg="lightgreen",command=save)
saveButton.place(x=1000,y=450)
Button(root, text="Reset",width=19,height=2,font=('arial',12,"bold"),bg="lightPink",command=Clear).place(x=1000,y=530)
Button(root, text="Exit",width=19,height=2,font=('arial',12,"bold"),bg="lightgray",command=exit).place(x=1000,y=610)




root.mainloop()