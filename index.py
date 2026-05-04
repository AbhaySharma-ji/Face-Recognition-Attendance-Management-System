from tkinter import *
from PIL import Image,ImageTk
import os
from tkinter import messagebox
from tkinter import filedialog
from openpyxl import Workbook
import openpyxl , xlrd
import pathlib
from tkinter.ttk import Combobox
import cv2
import face_recognition
import datetime 

import numpy as np

root = Tk()
root.geometry("1350x700+400+400")
root.title("Attendance mangement System")

file = pathlib.Path('Student_Registration_data.xlsx')
if file.exists():
    pass
else:
    file = Workbook()
    sheet = file.active
    sheet['A1'] = 'Student Name'
    sheet['B1'] = 'Enrollment Number'
    sheet['C1'] = 'Branch And Year'

    file.save('Student_Registration_data.xlsx')

# Students Attandance Records
file = pathlib.Path('Student_Attendance_Record_data.xlsx')
if file.exists():
    pass
else:
    file = Workbook()
    sheet = file.active
    sheet['A1'] = 'Student Name'
    sheet['B1'] = 'Enrollment Number'
    sheet['C1'] = 'Subjects'
    sheet['D1'] = 'Date'
    sheet['E1'] = 'Time'

    file.save('Student_Attendance_Record_data.xlsx')

name_val =StringVar()
enroll_val = StringVar()
branch_val = StringVar()
comboboxval = StringVar()
search_enroll = StringVar()

f1 =Frame(root,background ="brown",height=10)
f1.place(x=1,y=0,height=100,width=1360)

f2 = Frame(root,background="lightblue",)
f2.place(x=0,y=100,height=600,width=680)

f3=Frame(root,background="lightblue",)
f3.place(x=680,y=100,height=600,width=680)

f4 = Frame(root,background="lightblue",)
f4.place(x=0,y=100,height=50,width=680)

def set_default_img():
    
    # set default image
    def_img= Image.open("default_img\propic2.jpg")
    resized_img = def_img.resize((150,150))
    final_default_img = ImageTk.PhotoImage(resized_img)
    lbl.config(image=final_default_img)
    lbl.image = final_default_img

def register():
    name = name_val.get()
    enroll = enroll_val.get()
    branch_year =branch_val.get()
    

    if name =="" or enroll=="" or branch_year=="":
        messagebox.showerror("Error", "Please Fill All Input")

    else:
        file=openpyxl.load_workbook("Student_Registration_data.xlsx")
        sheet=file.active 
        sheet.cell(column=1,row=sheet.max_row+1,value=name)
        sheet.cell(column=2,row=sheet.max_row,value=enroll)
        sheet.cell(column=3,row=sheet.max_row,value=branch_year)
        
        file.save(r'Student_Registration_data.xlsx')

        print("data registered")
        messagebox.showinfo("Registration","Done")
        name_val.set("")
        enroll_val.set("")
        branch_val.set("")


        # # set default image
        set_default_img()
        


cap = cv2.VideoCapture(0)

# def re_try():
#     def_img= Image.open("default_img\propic2.jpg")
#     resized_img = def_img.resize((150,150))
#     final_default_img = ImageTk.PhotoImage(resized_img)
#     lbl.config(image=final_default_img)
#     lbl.image = final_default_img

def Search_attendance():
    print("hello world")
    
    search_enrol = search_enroll.get()
    second_page = Toplevel(root)
    
    second_page.geometry("500x500")
    
    second_page.title("Student Attendance")

    f1 = Frame(second_page, background="brown", height=60)
    f1.place(x=0, y=0, height=60, width=500)

    Label(f1, text="Enrollment NO:", font="Arial 15 bold", background="brown", fg="white").place(x=10, y=1, height=25)
    Label(f1, text="Name:", font="Arial 15 bold", background="brown", fg="white").place(x=10, y=30, height=25)

    
    # Label(f1, text="Name", font="Arial 15 bold", background="brown", fg="white").place(x=200, y=30, height=25)

    f3 = Frame(second_page, background="lightblue", height=10)
    f3.place(x=0, y=60, height=30, width=500)

    Label(f3, text="Subject Name", font="Arial 15 bold", background="lightblue", fg="black").place(x=60, y=3, height=25)
    Label(f3, text="Total Attendance", font="Arial 15 bold", background="lightblue", fg="black").place(x=290, y=3,height=25)

    f2 = Frame(second_page, background="lightblue")
    f2.place(x=0, y=90, height=410, width=500)

    
   
    
    file = openpyxl.load_workbook("Student_Attendance_Record_data.xlsx")
    sheet=file.active
    flag = 0
    for row in sheet.iter_rows():
        if row[1].value == search_enrol:
            stu_name = (row[0].value)
            stu_name = stu_name.split()[0]
            print(stu_name)
            print(row[1].value)
            flag =1
            
    if(flag == 0):
        messagebox.showwarning("Info","Invalid Enrollment Number")

    Label(f1, text=search_enrol, font="Arial 15 bold", background="brown", fg="white").place(x=200, y=1, height=25)
    Label(f1, text=stu_name, font="Arial 15 bold", background="brown", fg="white").place(x=200, y=30, height=25)        


    # for subject label
    Label(f2, text="DSA", font="Arial 15 bold", width=20, background="lightblue").grid(row=0, column=0)
    Label(f2, text="Math", font="Arial 15 bold", width=20, background="lightblue").grid(row=1, column=0)
    Label(f2, text="Discerete", font="Arial 15 bold", width=20, background="lightblue").grid(row=2, column=0)
    Label(f2, text="COA", font="Arial 15 bold", width=20, background="lightblue").grid(row=3, column=0)
    Label(f2, text="Python", font="Arial 15 bold", width=20, background="lightblue").grid(row=4, column=0)
    Label(f2, text="Web Development", font="Arial 15 bold", width=20, background="lightblue").grid(row=5, column=0)
    


    # for attendance
    c =0
    m =0
    ds=0
    d=0
    p=0
    web=0
    for row in sheet.iter_rows():
        if row[1].value == search_enrol:
            subname = row[2].value
            if(subname == "C O A"):
                c = c+1
            if(subname =="Discrete mathematics"):
                d = d+1
            if(subname == "Maths"):
                m = m+1
            if(subname =="Data Structure"):
                ds= ds+1
            if(subname == "Python"):
                p = p+1
            if(subname =="Web Development"):
                web= web+1
    



    Label(f2, text=ds, font="Arial 15 bold", width=20, background="lightblue").grid(row=0, column=1)
    Label(f2, text=m, font="Arial 15 bold", width=20, background="lightblue").grid(row=1, column=1)
    Label(f2, text=d, font="Arial 15 bold", width=20, background="lightblue").grid(row=2, column=1)
    Label(f2, text=c, font="Arial 15 bold", width=20, background="lightblue").grid(row=3, column=1)
    Label(f2, text=p, font="Arial 15 bold", width=20, background="lightblue").grid(row=4, column=1)
    Label(f2, text=web, font="Arial 15 bold", width=20, background="lightblue").grid(row=5, column=1)

    second_page.mainloop()
    

def give_attendance():
    try:
        known_faces = []
        known_names = []
    
        for filename in os.listdir('students_Images'):
            image = face_recognition.load_image_file(os.path.join('students_Images', filename))
            face_encodings = face_recognition.face_encodings(image)
            
            if face_encodings:  # Ensure that at least one face is detected in the image
                known_faces.append(face_encodings[0])  # Assuming one face per image
                known_names.append(os.path.splitext(filename)[0])

        students = known_names.copy()

        face_locations = []
        face_encodings = []

        now = datetime.datetime.now()
        current_date = now.strftime("%d/%m/%Y")
        current_time = now.strftime("%H:%M:%S")

        ret, frame = cap.read()
        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)

        # Recognized faces
        face_locations = face_recognition.face_locations(rgb_frame)
        face_encodings = face_recognition.face_encodings(rgb_frame, face_locations)

        for face_encoding in face_encodings:
            matches = face_recognition.compare_faces(known_faces, face_encoding)
            face_distance = face_recognition.face_distance(known_faces, face_encoding)
            best_match_index = np.argmin(face_distance)

            if matches[best_match_index]:
                name = known_names[best_match_index]
                recognized_name = [name]
                        
                subject_name = comboboxval.get()
                file=openpyxl.load_workbook("Student_Attendance_Record_data.xlsx")
                sheet=file.active 
                sheet.cell(column=1,row=sheet.max_row+1,value=(recognized_name [0]))
                sheet.cell(column=2,row=sheet.max_row,value=recognized_name [0].split()[1])
                sheet.cell(column=3,row=sheet.max_row,value=subject_name)
                sheet.cell(column=4,row=sheet.max_row,value=current_date)
                sheet.cell(column=5,row=sheet.max_row,value=current_time)
                
                file.save(r'Student_Attendance_Record_data.xlsx')
                print("Attendance done")
                messagebox.showinfo("Successfull !!",f"{recognized_name [0].split()[0]} आपकी उपस्थिति लिख ली गई है।")

    except:
        messagebox.showwarning("Unknown","Face is not matched Please Try Again.")



img =1
def capture_image():
    global img
    person_name = name_val.get()
    enroll_no = enroll_val.get()
    if not person_name:
        messagebox.showinfo("Info", "Please fill Name and Enrollment Number First")
    else:

        
        ret, frame = cap.read()
        if ret:
            frame_rgb = cv2.cvtColor(frame ,cv2.COLOR_BGR2RGB)
            # convert the frame to PIL Image
            image = Image.fromarray(frame_rgb)
            resize_img = image.resize((150,150))
            photo = ImageTk.PhotoImage(image = resize_img)
            
            # update the second label
            lbl.config(image = photo)
            lbl.image = photo 
            
            cv2.imwrite(f"students_Images\{person_name} {enroll_no}.png", frame)
            print("Image captured and saved as 'captured_image.png'")

def_img = Image.open("default_img\propic2.jpg")
resized_img = def_img.resize((150,150))
final_default_img = ImageTk.PhotoImage(resized_img)

lbl =Label(f2,image=final_default_img,height=150,width=150,background="red")
lbl.place(x=450,y=80)

Label(f1, text="Face Recognition Attendance Mangement System",font="verdana 30 bold",fg="black").place(x=150,y=10)

Label(f4,text="ADD STUDENT", font="verdana 20 bold",fg="black",background="lightblue").place(x=200,y=10)
Label(f3,text="ATTENDANCE", font="verdana 20 bold",fg="black",background="lightblue").place(x=200,y=10)

Label(f2, text="Name :",font="verdana 15 ",fg="black",background="lightblue").place(x=80,y=80)
Entry(f2,textvariable=name_val,font="verdana 10 ",width=20).place(x=90,y=120)

Label(f2,text="Enrollment No: ",font="verdana 15",fg="black",background="lightblue").place(x=80,y=150)
Entry(f2,textvariable=enroll_val,font="verdana 10 ",width=20).place(x=90,y=190)

Label(f2,text="Branch And Year: ",font="verdana 15",fg="black",background="lightblue").place(x=80,y=220)
Entry(f2,textvariable=branch_val,font="verdana 10 ",width=20).place(x=90,y=260)


# Capture buttton
Button(f2,text="Capture Image",font="verdana 15",fg="black",background="brown",height=0 ,width=15,command=capture_image).place(x=430,y=250)

# Retry Button
Button(f2,text="Retry",font="verdana 15",fg="black",background="brown",height=0 ,width=15,command=set_default_img).place(x=430,y=310)
# Register Button
Button(f2,text="Register",font="verdana 15",fg="black",background="brown",height=0 ,width=15,command=register).place(x=200,y=450)

# alltendance Section
att_lbl = Label(f3,height=350,width=600)
att_lbl.place(x=40,y=70)

# continous start screen
def update_frame():
    ret, frame = cap.read()
    if ret:
        frame = cv2.resize(frame,(400,400))
        frame_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        photo = ImageTk.PhotoImage(image=Image.fromarray(frame_rgb))
        att_lbl.config(image = photo)
        att_lbl.image = photo 
        root.after(10, update_frame)
        # cap.release()

update_frame()

# combobox

comboboxval=Combobox(f3,values=['Maths','Data Structure','Discrete mathematics','Web Development','Python','C O A'],font='verdana 15')
comboboxval.place(height=30,width=200,x=40,y=450)
comboboxval.set("Select Subject")

Button(f3,text="Give Attendance",font="verdana 15 ",command = give_attendance).place(height=30,width=200,x=40,y=500)


# search student attendance by a Enrollment Number
Label(f3, text="Search Student Attendance", font="verdana 15", fg="black",).place(x=280,y=450)


Entry(f3, textvariable=search_enroll, font="verdana 10", width=20).place(x=290, y=500,width=200,height=30)
search_enroll.set("Enter Enrollment Number")
Button(f3,text="Search",font="verdana 15 ",command = Search_attendance).place(height=30,width=150,x=500,y=500)



root.mainloop()
cap.release()
cv2.destroyAllWindows()
