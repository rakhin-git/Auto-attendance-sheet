from tkinter import*
from tkinter import messagebox 
import openpyxl
import os
import time


r=Tk()
r.title("AAS by Eng.Rb.")
r.minsize(500,350)
r.maxsize(500,350)
#r.geometry("200x200")

def header():
    Label(text="").pack()
    Label(text="").pack()
    l1=Label(r,text="Auto Attendance Sheet.",font=("times new roman",19,"bold"),fg="#008000")
    l1.pack()
    l2=Label(r,text="From .txt files.",font=("times new roman",16,"bold"),fg="#d2691e")
    l2.pack()
    
def reset():
    reset=Button(r,text="Reset",font=("times new roman",10),bd=3,fg="#9457eb",command=main_phase)
    reset.place(x=430,y=10)
    reset=Label(r,text="♦♦♦♦♦♦♦♦",font=("times new roman",15),fg="blue")
    reset.place(x=395,y=298)
    reset=Label(r,text="Eng.Rakhin babu",font=("times new roman",14),fg="red")
    reset.place(x=360,y=320)
    
def get_filenames(folder_path):
    all_files=[]
    for entry in os.listdir(folder_path):
        if os.path.isfile(os.path.join(folder_path,entry)):
            if(".txt" in entry):
                all_files.append(folder_path+"\\\\"+entry)
    return all_files
    
    
def dataprocess(regular,irregular,path):
    rollregular=regular.get()
    rollirregular=irregular.get()
    fpath=path.get()
    clear_page()
    header()
    reset()
    folder_path=fpath.replace("\\","\\\\")
    
    
    #regular roll checking
    if("," not in rollregular):
        messagebox.showerror("Auto attendance Sheet","Regular Roll Error\nPlease enter- 1st_roll , Last_roll")
        main_phase()
        
    #folder path checking
    if (os.path.exists(folder_path)!=1):
        messagebox.showerror("Auto attendance Sheet","Folder Path Error\nPlease enter currect folder path")
        main_phase()
        
#roll ready
    all_roll=["Roll"]
    cma=rollregular.index(",")
    for i in range(int(rollregular[:cma]),int(rollregular[cma+1:])+1):
        all_roll.append(i)
         
    s=""
    if(len(rollirregular)>0):
        for i in rollirregular:
            if(i==","):
                all_roll.append(int(s))   
                s=""
            else:
                s+=i
        all_roll.append(int(s))
    
    all_files=get_filenames(folder_path)

    if os.path.exists(folder_path+"\\Result_rbFile\\final_result.xlsx"):
        os.remove(folder_path+"\\Result_rbFile\\final_result.xlsx")
        os.rmdir(folder_path+"\\Result_rbFile")
        
    xfile=openpyxl.Workbook()
    sheet=xfile.active
    xfile.create_sheet(index=1 ,title="sheet1")


    #header calling
    for i in range(len(all_roll)):
        sheet.cell(row=i+2,column=2).value=all_roll[i]
    for i in range(len(all_files)):
        sheet.cell(row=2,column=i+3).value="Class-"+str(i+1)
    sheet.cell(row=2,column=i+4).value="Total"
        
 #*******************working below 
    #body calling
    all_rollf=[]
    all_rollf=all_roll[1:].copy()
    total=[0]*(len(all_rollf))
    for i in range(len(all_files)):
        file=open(all_files[i],"r+")
        data=file.read()
        file.close()
        for j in range(len(all_rollf)):
            if(str(all_rollf[j]) in data):
                sheet.cell(row=j+3,column=i+3).value=1
                total[j]+=1
            else:
                sheet.cell(row=j+3,column=i+3).value=0
            fxc=i+4
    for tl in range(len(total)):
        sheet.cell(row=tl+3,column=fxc).value=total[tl]

#*******************working up   
    os.mkdir(folder_path+"\\Result_rbFile")
    xfile.save(folder_path+"\\Result_rbFile\\final_result.xlsx")


    pc=Label(r,text="Task\nCompleted!",font=("times new roman",14,"bold"),fg="red")
    pc.place(x=185,y=155)

def dataentry():
    clear_page()
    header()
    reset()
    tx1=Label(r,text="Regular Roll like:",font=("times new roman",12))
    tx1.place(x=20,y=98)
    tx2=Label(r,text="1st_roll , last_roll :",font=("times new roman",12),fg="#008000")
    tx2.place(x=60,y=120)
    regular=Entry(r,width=20)
    regular.place(x=190,y=120)
    tx3=Label(r,text="Irregular Roll like:",font=("times new roman",12))
    tx3.place(x=20,y=160)
    tx4=Label(r,text="Roll-1 , Roll-2, . , Roll-N. If-have, Else-blank.",font=("times new roman",12),fg="#008000")
    tx4.place(x=60,y=180)
    irregular=Entry(r,width=76)
    irregular.place(x=20,y=210)
    pt=Label(r,text="Folder path*:",font=("times new roman",12),fg="#ba55d3")
    pt.place(x=10,y=250)
    path=Entry(r,width=50)
    path.place(x=98,y=250)
    btnp=Button(r,text="Process",font=("times new roman",16,"bold"),bd=8,command=lambda:dataprocess(regular,irregular,path))
    btnp.place(x=190,y=280)
    

def main_phase():
    clear_page()
    header()
    reset()
    btn1=Button(r,text="  Start  ",font=("times new roman",16,"bold"),fg="#bb3385",bd=8,command=dataentry)
    btn1.place(x=200,y=170)

      
def main():
    txt="Welcome to \n Auto attendance Sheet\nBy Eng.Rakhin babu.."
    ll=Label(r,text="",font=("times new roman",24,),fg="red")
    ll.pack(side="left",anchor="center",expand=1)
    def update(text,n=0):
        if n<=len(text)-1:
            ll.after(80,update,text,n+1)
            ll['text']=text[:n+1]
        else:
            time.sleep(2)
            main_phase()            
    r.after(100,update,txt)
 
def clear_page():
    for widget in r.winfo_children():
        widget.destroy()
    

main()
r.mainloop()
