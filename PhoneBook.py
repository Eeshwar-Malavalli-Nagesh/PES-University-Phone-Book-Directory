import csv
from tkinter import ttk
from tkinter import *
import tkinter.messagebox as tmsg
from tkinter.filedialog import asksaveasfilename
import os
import openpyxl


Eeshwar_root = Tk()

Eeshwar_root.geometry("1000x400")
# Eeshwar_root.minsize(1000,400)
# Eeshwar_root.maxsize(1000,400)
Eeshwar_root.title("Computer Project")
Eeshwar_root.iconbitmap("pesu.ico")


## Title
f1 = Frame(Eeshwar_root,bg="light grey",borderwidth=7)
f1.pack(fill=X)
title = Label(f1,text="PES University PhoneBook Directory",bg="white",
font=("comicsansms",16,"bold"),relief=SUNKEN)
title.pack()


## Functions
def add():
    global count

    srn_list=[]
    for record in data:
        srn_list.append(record[1])
    
    if not srn_entry.get() in srn_list:
        if branch_entry.get() == "EC" or branch_entry.get() == "CS" :
            if len(phone_entry.get()) == 10 :
                contact.insert(parent='',index='end',values=(count+1,
                srn_entry.get(),name_entry.get(),branch_entry.get(),
                email_entry.get(),phone_entry.get()))
                count+=1

                # adds list at the end of the data list
                data.append([f"{count}",srn_entry.get(),name_entry.get(),
                branch_entry.get(),email_entry.get(),phone_entry.get()]) 

                #clear entry boxes
                srn_entry.delete(0,END)
                name_entry.delete(0,END)
                branch_entry.delete(0,END)
                email_entry.delete(0,END)
                phone_entry.delete(0,END)

            else:
                tmsg.showerror("ERROR","Phone no. must have aleast 10")
                                
        else:
            tmsg.showerror("ERROR","In 'Branch' either enter EC or CS ")

    else:
        tmsg.showerror("ERROR","'Srn' is repeated again ")


def select():
    #clear entry boxes
    srn_entry.delete(0,END)
    name_entry.delete(0,END)
    branch_entry.delete(0,END)
    email_entry.delete(0,END)
    phone_entry.delete(0,END)

    try:
        #grab record
        selected=contact.focus()

        #grab record values
        values = contact.item(selected,'values')
        # values = It is a tuple of selected item

        #output to entry boxes
        srn_entry.insert(0,values[1]) 
        # values[0] means 1st member of list inserted
        name_entry.insert(0,values[2])
        branch_entry.insert(0,values[3])
        email_entry.insert(0,values[4])
        phone_entry.insert(0,values[5])

    except Exception:
        tmsg.showerror("ERROR","Please Select a contact")


def deselect(e):
    #clear entry boxes
    srn_entry.delete(0,END)
    name_entry.delete(0,END)
    branch_entry.delete(0,END)
    email_entry.delete(0,END)
    phone_entry.delete(0,END)
    
    contact.selection_remove(contact.focus())

Eeshwar_root.bind("<Button-3>", deselect)


def replace(): 
    try:
        selected=contact.selection()
        values = contact.item(selected,'values')
        #removes the selected values from the data list
        data.remove([values[0],values[1],values[2],values[3],values[4],values[5]])

    except Exception:
        tmsg.showerror("ERROR","Please Select a contact first")

    else:
        srn_list=[]
        for record in data:
            srn_list.append(record[1])

        if branch_entry.get() == "":
            tmsg.showerror("ERROR","To select a contact for replacing first click on 'Select Item'")
            data.insert(int(values[0])-1,[values[0],values[1],values[2],values[3],values[4],values[5]])

        else:    
            if not srn_entry.get() in srn_list:
                if branch_entry.get() == "EC" or branch_entry.get() == "CS":
                    if len(phone_entry.get()) == 10 :
                        #save new data 
                        contact.item(selected,text='',values=(values[0],srn_entry.get(),
                        name_entry.get(),branch_entry.get(),email_entry.get(),
                        phone_entry.get()))
                    
                        #adds to data list
                        data.insert(int(values[0])-1,
                        [f"{values[0]}",srn_entry.get(),
                        name_entry.get(),branch_entry.get(),
                        email_entry.get(),phone_entry.get()])

                        #clear entry boxes
                        srn_entry.delete(0,END)
                        name_entry.delete(0,END)
                        branch_entry.delete(0,END)
                        email_entry.delete(0,END)
                        phone_entry.delete(0,END)

                    else:
                        tmsg.showerror("ERROR","Phone no. must have aleast 10")

                else:
                    tmsg.showerror("ERROR","In 'Branch' either enter EC or CS ")

            else:
                tmsg.showerror("ERROR","'Srn' is repeated again ")


def delete():
    global f3
    global contact
    global Input_frame
    global srn_entry
    global name_entry
    global branch_entry
    global email_entry
    global phone_entry
    global count
    global data
    
    try:
        selected = contact.selection()
        values = contact.item(selected,'values')
        
        f = open("Delete values","w")
        f.write("")
        f.close()

        for record in data:
            if int(values[0])>int(record[0]):       
                with open("Delete values","a") as myfile:
                    export = csv.writer(myfile,delimiter=',')
                    export.writerow([f"{int(record[0])}",record[1],
                    record[2],record[3],record[4],record[5]])

            elif int(values[0])<int(record[0]):    
                with open("Delete values","a") as myfile:
                        export = csv.writer(myfile,delimiter=',')
                        export.writerow([f"{int(record[0])-1}",
                        record[1],record[2],record[3],record[4],
                        record[5]])

    except Exception:
        tmsg.showerror("ERROR","Please Select a contact first")
        
    else:
        warning = tmsg.askquestion("Warning!","Do you want to delete the selected contact?")
        if warning == "yes":
            for widgets in f3.winfo_children():
                widgets.destroy()

            data=[]
            f = open("Delete values","r")
            export = csv.reader(f)
            for row in export:
                if row!=[]:
                    data.append(row)
                else:
                    pass
            f.close()
            
            
            ## Table scrollbar
            scrolly = Scrollbar(f3)
            scrolly.pack(side=RIGHT, fill=Y)

            scrollx = Scrollbar(f3,orient='horizontal')
            scrollx.pack(side= BOTTOM,fill=X)

            contact = ttk.Treeview(f3,yscrollcommand=scrolly.set,xscrollcommand=scrollx.set)
            contact.pack()

            scrolly.config(command=contact.yview)
            scrollx.config(command=contact.xview)

            # Define our column
            contact['columns'] = ('S no.','Srn', 'name', 'branch', 'email', 'phone')

            # Format our column
            contact.column("#0",width=0, stretch=NO)
            contact.column("S no.",anchor=CENTER, width=45)
            contact.column("Srn",anchor=CENTER, width=110)
            contact.column("name",anchor=CENTER, width=200)
            contact.column("branch",anchor=CENTER,width=100)
            contact.column("email",anchor=CENTER,width=200)
            contact.column("phone",anchor=CENTER,width=103)

            #Create Headings 
            contact.heading("#0",text="",anchor=CENTER)
            contact.heading("S no.",text="S no.",anchor=CENTER)
            contact.heading("Srn",text="Srn",anchor=CENTER)
            contact.heading("name",text="Name",anchor=CENTER)
            contact.heading("branch",text="Branch",anchor=CENTER)
            contact.heading("email",text="Email",anchor=CENTER)
            contact.heading("phone",text="Phone no.",anchor=CENTER)
            
            count=0
            for record in data:
                contact.insert(parent='',index='end',iid = count,text='',
                values=(record[0],record[1],record[2],record[3],record[4],
                record[5]))
                count += 1

        else:
            data.insert(int(values[0])-1,[values[0],srn_entry.get(),
            name_entry.get(),branch_entry.get(),email_entry.get(),
            phone_entry.get()])

        #clear entry boxes
        srn_entry.delete(0,END)
        name_entry.delete(0,END)
        branch_entry.delete(0,END)
        email_entry.delete(0,END)
        phone_entry.delete(0,END)


def arrange():
    global f3
    global contact
    global Input_frame
    global srn_entry
    global name_entry
    global branch_entry
    global email_entry
    global phone_entry
    global count
    global data
    global a

    Arrange_Setup = Toplevel(Eeshwar_root)
    Arrange_Setup.title("Arrangement Setup")
    Arrange_Setup.geometry('310x190')
    Arrange_Setup.maxsize(310,190)
    Arrange_Setup.minsize(310,190)
    Arrange_Setup.iconbitmap("pesu.ico")

    def arrange_setup():
        global f3
        global contact
        global Input_frame
        global srn_entry
        global name_entry
        global branch_entry
        global email_entry
        global phone_entry
        global count
        global data
        global a

        temporary_data = []
        for record in data:
            temporary_data.append(record)

        temporary_data.sort(key=lambda x: x[a.get()])

        for widgets in f3.winfo_children():
            widgets.destroy()    

        # Table scrollbar
        scrolly = Scrollbar(f3)
        scrolly.pack(side=RIGHT, fill=Y)

        scrollx = Scrollbar(f3,orient='horizontal')
        scrollx.pack(side= BOTTOM,fill=X)

        contact = ttk.Treeview(f3,yscrollcommand=scrolly.set,xscrollcommand=scrollx.set)
        contact.pack()

        scrolly.config(command=contact.yview)
        scrollx.config(command=contact.xview)

        # Define our column
        contact['columns'] = ('S no.','Srn', 'name', 'branch', 'email', 'phone')

        # Format our column
        contact.column("#0",width=0, stretch=NO)
        contact.column("S no.",anchor=CENTER,width=45)
        contact.column("Srn",anchor=CENTER, width=110)
        contact.column("name",anchor=CENTER, width=200)
        contact.column("branch",anchor=CENTER,width=100)
        contact.column("email",anchor=CENTER,width=200)
        contact.column("phone",anchor=CENTER,width=103)

        #Create Headings 
        contact.heading("#0",text="",anchor=CENTER)
        contact.heading("S no.",text="S no.",anchor=CENTER)
        contact.heading("Srn",text="Srn",anchor=CENTER)
        contact.heading("name",text="Name",anchor=CENTER)
        contact.heading("branch",text="Branch",anchor=CENTER)
        contact.heading("email",text="Email",anchor=CENTER)
        contact.heading("phone",text="Phone no.",anchor=CENTER)

        data = []
        count=0
        for record in temporary_data:
            contact.insert(parent='',index='end',iid = count,text='',
            values=(count+1,record[1],record[2],record[3],record[4],record[5]))
            count += 1  

            data.append([f'{count}',record[1],record[2],record[3],record[4],record[5]])


    a = IntVar()

    Radio = Radiobutton(Arrange_Setup,text="Srn",padx=34,variable=a,indicatoron=0,
    value=1,command=arrange_setup,font=("comicsansms",10)).pack(anchor=N,fill=X)
    Radio = Radiobutton(Arrange_Setup,text="Name",padx=40,variable=a,indicatoron=0,
    value=2,command=arrange_setup,font=("comicsansms",10)).pack(anchor=N,fill=X)
    Radio = Radiobutton(Arrange_Setup,text="Branch",padx=30,variable=a,indicatoron=0,
    value=3,command=arrange_setup,font=("comicsansms",10)).pack(anchor=N,fill=X)
    Radio = Radiobutton(Arrange_Setup,text="Email",padx=30,variable=a,indicatoron=0,
    value=4,command=arrange_setup,font=("comicsansms",10)).pack(anchor=N,fill=X)
    Radio = Radiobutton(Arrange_Setup,text="Phone no.",padx=30,variable=a,indicatoron=0,
    value=5,command=arrange_setup,font=("comicsansms",10)).pack(anchor=N,fill=X)
    

def clear():
    global f3
    global contact
    global Input_frame
    global srn_entry
    global name_entry
    global branch_entry
    global email_entry
    global phone_entry
    global data

    warning = tmsg.askquestion("Warning!","Do you want to clear the list?")
    if warning == "yes":
        
        for widgets in f3.winfo_children():
         widgets.destroy()
        
        ## Table scrollbar
        scrolly = Scrollbar(f3)
        scrolly.pack(side=RIGHT, fill=Y)

        scrollx = Scrollbar(f3,orient='horizontal')
        scrollx.pack(side= BOTTOM,fill=X)

        contact = ttk.Treeview(f3,yscrollcommand=scrolly.set,xscrollcommand=scrollx.set)
        contact.pack()

        scrolly.config(command=contact.yview)
        scrollx.config(command=contact.xview)

        # Define our column
        contact['columns'] = ('S no.','Srn', 'name', 'branch', 'email', 'phone')

        # Format our column
        contact.column("#0",width=0, stretch=NO)
        contact.column("S no.",anchor=CENTER, width=45)
        contact.column("Srn",anchor=CENTER, width=110)
        contact.column("name",anchor=CENTER, width=200)
        contact.column("branch",anchor=CENTER,width=100)
        contact.column("email",anchor=CENTER,width=200)
        contact.column("phone",anchor=CENTER,width=103)

        #Create Headings 
        contact.heading("#0",text="",anchor=CENTER)
        contact.heading("S no.",text="S no.",anchor=CENTER)
        contact.heading("Srn",text="Srn",anchor=CENTER)
        contact.heading("name",text="Name",anchor=CENTER)
        contact.heading("branch",text="Branch",anchor=CENTER)
        contact.heading("email",text="Email",anchor=CENTER)
        contact.heading("phone",text="Phone no.",anchor=CENTER)
    
        data  = []
        global count
        count=0
        for record in data:
            contact.insert(parent='',index='end',iid = count,text='',
            values=(count+1,record[0],record[1],record[2],record[3],record[4]))
            count += 1


def save():
    file = asksaveasfilename(initialdir=os.getcwd(),
                            filetypes=(("Excel Files","*.XLSX"),("CSV File","*.csv"),
                                        ("Text Files","*.txt"),("All Files","*.*")))  
    
    try:
        heading = ['S no.', 'Srn', 'Name', 'Branch', 'Email', 'Phone no.']

        if os.path.basename(file)[len(os.path.basename(file))-4:] != 'XLSX':
            ''' If we want to save the data in any other file other than Excel file then 
            we use this procedure '''

            if not os.path.exists(file):
                with open(file,mode='w') as myfile:
                    export = csv.writer(myfile,delimiter=',')
                    '''A delimiter is a sequence of one or more characters for 
                    specifying the boundary between separate (',')'''
                    export.writerow(heading)

            with open(file,mode='a') as myfile:
                export = csv.writer(myfile,delimiter=',')            
                for row in data:
                    export.writerow(row)

        else:
            ''' If we want to save the data in Excel file then we use this procedure '''
            
            if not os.path.exists(file):
                workbook = openpyxl.Workbook()
                sheet = workbook.active
                sheet.append(heading)
                workbook.save(file)
                
            workbook = openpyxl.load_workbook(file)
            sheet = workbook.active
            for row in data:
                sheet.append(row)
            workbook.save(file)
                
        tmsg.showinfo("Saved",f"Your data has been saved in {os.path.basename(file)} successfully.")

    except Exception:
        pass


## Buttons
f2 = Frame(Eeshwar_root,borderwidth=20,bg="grey")
f2.pack(side=RIGHT,fill=Y)

add = Button(f2,text="Add",command=add,padx=30)
add.pack(pady=7)

select = Button(f2,text="Select Item",command=select,padx=14)
select.pack(pady = 7)

replace = Button(f2,text="Replace",command=replace,padx=23)
replace.pack(pady = 7)

delete = Button(f2,text="Delete",command=delete,padx=26)
delete.pack(pady = 10)

clear = Button(f2,text="Clear all",command=clear,padx=21)
clear.pack(pady = 7)

arrange = Button(f2,text="Arrange",command=arrange,padx=21)
arrange.pack(pady = 7)

save = Button(f2,text="Save List",command=save,padx=20)
save.pack(pady = 7, side = BOTTOM)


## Table
# Table Frame
f3 = Frame(Eeshwar_root)
f3.pack()

# Table scrollbar
scrolly = Scrollbar(f3)
scrolly.pack(side=RIGHT, fill=Y)

scrollx = Scrollbar(f3,orient='horizontal')
scrollx.pack(side= BOTTOM,fill=X)

contact = ttk.Treeview(f3,yscrollcommand=scrolly.set,xscrollcommand=scrollx.set)
contact.pack()

scrolly.config(command=contact.yview)
scrollx.config(command=contact.xview)

# Define our column
contact['columns'] = ('S no.','Srn', 'name', 'branch', 'email', 'phone')

# Format our column
contact.column("#0",width=0, stretch=NO)
contact.column("S no.",anchor=CENTER,width=45)
contact.column("Srn",anchor=CENTER, width=110)
contact.column("name",anchor=CENTER, width=200)
contact.column("branch",anchor=CENTER,width=100)
contact.column("email",anchor=CENTER,width=200)
contact.column("phone",anchor=CENTER,width=103)

#Create Headings 
contact.heading("#0",text="",anchor=CENTER)
contact.heading("S no.",text="S no.",anchor=CENTER)
contact.heading("Srn",text="Srn",anchor=CENTER)
contact.heading("name",text="Name",anchor=CENTER)
contact.heading("branch",text="Branch",anchor=CENTER)
contact.heading("email",text="Email",anchor=CENTER)
contact.heading("phone",text="Phone no.",anchor=CENTER)

#add data 
data  = [
["1","PES2202100867","Eeshwar M","EC","eeshwar@gmail.com","7989218605"],
["2","PES2202100868","Aayush V","CS","aayush@gmail.com","8800699092"],
["3","PES2202100940","Abhinav","CS","abhinav@gmail.com","9108260505"],
["4","PES2202100945","Devash","EC","devash@gmail.com","9353741919"]
]

count=0
for record in data:
    contact.insert(parent='',index='end',iid = count,text='',
    values=(record[0],record[1],record[2],record[3],record[4],record[5]))
    count += 1


## Input table
# Title
f4 = Frame(Eeshwar_root,bg="white",borderwidth=7)
f4.pack()

title = Label(f4,text="Input Table",bg="white",relief=SUNKEN,fg="red",
font=("comicsansms",16,"bold"))
title.pack()

# Header
f5 = Frame(Eeshwar_root)
f5.pack()

L1 = Label(f5,text="SRN",width=17,font=("comicsansms",10,"bold"))
#L1.pack(padx=2,side=LEFT)
L1.grid(row=0,column=0)

L2 = Label(f5,text="Name",width=16,font=("comicsansms",10,"bold"))
#L2.pack(padx=2,side=LEFT)
L2.grid(row=0,column=1)

L3 = Label(f5,text="Branch",width=9,font=("comicsansms",10,"bold"))
#L3.pack(padx=2,side=LEFT)
L3.grid(row=0,column=2)

L4 = Label(f5,text="Email",width=24,font=("comicsansms",10,"bold"))
#L4.pack(padx=2,side=LEFT)
L4.grid(row=0,column=3)

L5 = Label(f5,text="Phone no.",width=30,font=("comicsansms",10,"bold"))
#L5.pack(padx=2,side=LEFT)
L5.grid(row=0,column=4)

# Input values
Input_frame = Frame(Eeshwar_root,bg="black",borderwidth=2)
Input_frame.pack()

srn_entry = Entry(Input_frame,width=18)
#srn_entry.pack(padx=2,side=LEFT)
srn_entry.grid(row=0,column=0)

name_entry = Entry(Input_frame,width=24)
#name_entry.pack(padx=2,side=LEFT)
name_entry.grid(row=0,column=1)

branch_entry = Entry(Input_frame,width=13)
#branch_entry.pack(padx=2,side=LEFT)
branch_entry.grid(row=0,column=2)

email_entry = Entry(Input_frame,width=33)
#email_entry.pack(padx=2,side=LEFT)
email_entry.grid(row=0,column=3)

phone_entry = Entry(Input_frame,width=35)
#phone_entry.pack(padx=2,side=LEFT)
phone_entry.grid(row=0,column=4)


Eeshwar_root.mainloop()