from tkinter import ttk
import tkinter as tk
from tkinter import *
from tkinter import messagebox
import os
import datetime
import shutil
import docx
from ctypes import windll
from tkinter import Frame
from tkscrolledframe import ScrolledFrame


windll.shcore.SetProcessDpiAwareness(1)


def add_year():
    os.chdir(sootekpath_year)
    global add
    global listbox_add

    x = datetime.datetime.now()
    cur_year = (x.strftime("%Y"))
    fake_year = int(cur_year)-2000

    year_list = []
    
    for i in range(fake_year+1):
        year_list.append(str(cur_year))
        cur_year = int(cur_year)-1

    year_count = os.listdir(sootekpath_year)

    for i in year_count:
        if i in year_list:
            year_list.remove(i)

    add = tk.LabelFrame(gui,bg ="gray25")
    add.pack(padx = 80,fill = tk.X)



    listbox_add = tk.Listbox(add, font = "bold",bg = "grey25", fg = "white")
    listbox_add.pack(fill = tk.X)
    listbox_add.insert(1,"")

    for i in year_list:
        insert_count = 2
        listbox_add.insert(insert_count,i)
        insert_count += 1

    add_button = ttk.Button(add,text = "ADD", command = actual_add)
    add_button.pack(padx = 5 , pady = 5 , fill = tk.X)

def actual_add():
    entry_box = listbox_add.get(tk.ACTIVE)
    if entry_box != "":
        os.mkdir(entry_box)
        months = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]
        for i in months:
            os.chdir(sootekpath_year+"\\"+entry_box)
            os.mkdir(i)
            os.chdir(sootekpath_year+"\\"+entry_box+"\\"+i)
            folders = ["DATE","PARTICULARS","INCOME","EXPENSE"]
            for l in folders:
                os.mkdir(l)
        os.chdir(sootekpath_year)
        add.destroy()
        year_window()


def delete_year():
    os.chdir(sootekpath_year)
    global delete
    global listbox_delete

    year_list = os.listdir(sootekpath_year)

    delete = tk.LabelFrame(gui,bg ="gray25")
    delete.pack(padx = 80,fill = tk.X)


    listbox_delete = tk.Listbox(delete ,font = "bold", bg = "grey25", fg = "white")
    listbox_delete.pack(fill = tk.X)
    listbox_delete.insert(1,"")

    for i in year_list:
        insert_count = 2
        listbox_delete.insert(insert_count,i)
        insert_count += 1

    delete_button = ttk.Button(delete,text = "DELETE", width = int(width/35), command = actual_delete)
    delete_button.pack(padx = 5 , pady = 5 , fill = tk.X)


def actual_delete():
    entry_box = listbox_delete.get(tk.ACTIVE)
    if entry_box != "":
        MsgBox = messagebox.askquestion (entry_box,'Are you sure you want to Delete?',icon = 'warning')
        if MsgBox == 'yes':
            shutil.rmtree(r"{}".format(entry_box))
            delete.destroy()
            year_window()
 

def select_year(selected_item):
    global year

    try:
        add.destroy()
    except:
        pass

    try:
        delete.destroy()
    except:
        pass

    try:
        drop_month.destroy()
    except:
        pass

    try:
        add_frame.destroy()
    except:
        pass

    try:
        top_del.destroy()
    except:
        pass

    try:
        open_button.destroy()
    except:
        pass

    try:
        oframe.destroy()
    except:
        pass

    year = repr(selected_item.strip())
    year = year.replace("\'","")

    if year[0] == "A":
        add_year()
    elif year[0] == "D":
        delete_year()
    else:
        month_window()


def year_window():
    global drop_year
    os.chdir(sootekpath_year)

    try:
        add.destroy()
    except:
        pass

    try:
        delete.destroy()
    except:
        pass

    try:
        drop_month.destroy()
    except:
        pass

    try:
        drop_year.destroy()
    except:
        pass

    try:
        add_frame.destroy()
    except:
        pass

    try:
        top_del.destroy()
    except:
        pass

    try:
        open_button.destroy()
    except:
        pass

    try:
        oframe.destroy()
    except:
        pass

    files_year = os.listdir(sootekpath_year)

    menu_year = files_year
    menu_year.insert(0,"SELECT YEAR")
    menu_year.append("ADD...") 
    menu_year.append("DELETE...") 
    
    clicked_year = tk.StringVar()
    clicked_year.set(menu_year[0])

    s = ttk.Style()
    s.configure("TMenubutton", background="grey40" , font = "bold" , foreground = "white")
    
    drop_year = ttk.OptionMenu(gui, clicked_year, *menu_year, command = select_year)
    drop_year.pack(pady = 30, padx = 80, side = tk.TOP, fill = tk.X )
    drop_year["menu"].configure(bg="grey25" , fg ="white" , font = "bold")



def select_month(selected_item):
    global open_button
    global act_path
    global var_expense
    global var_month
    global var_year
    global var_income
    global var_date
    global var_particulars

    try:
        add_frame.destroy()
    except:
        pass

    try:
        top_del.destroy()
    except:
        pass

    try:
        open_button.destroy()
    except:
        pass

    try:
        oframe.destroy()
    except:
        pass

    open_button = tk.Button(output, text = "OPEN",font = "bold", bg = "gray80" ,command = opens)
    open_button.pack(pady = 10, padx = 80, side = tk.BOTTOM, fill = tk.X)    


    month = repr(selected_item.strip())
    month = month.replace("\'","")
    var_month = month
    var_year = year
    os.chdir(sootekpath_year+"\\"+year+"\\"+month)
    
    act_path = os.getcwd()
    var_date = "DATE"
    var_particulars = "PARTICULARS"
    var_income = "INCOME"
    var_expense = "EXPENSE"
    
    list_date = act_path+"\\%s" % var_date
    list_particulars = act_path+"\\%s" % var_particulars
    list_income = act_path+"\\%s" % var_income
    list_expense = act_path+"\\%s" % var_expense 

    def adds():
        global add_frame
        global add_frame

        try:
            add_frame.destroy()
        except:
            pass

        try:
            oframe.destroy()
        except:
            pass


        def enter(event = None):
            pos = (str(top_add.focus_get()).find("entry"))
            pos = str(top_add.focus_get())[pos:]
            if pos == "entry":
                e2.focus_set()
            elif pos == "entry2":
                e3.focus_set()
            elif pos == "entry3":
                e3_00.focus_set()
            elif pos == "entry4":
                e4.focus_set()
            elif pos == "entry5":
                e4_00.focus_set()
            elif pos == "entry6":
                add_func()
                e1.focus_set()

        def left(event = None):
            pos = (str(top_add.focus_get()).find("entry"))
            pos = str(top_add.focus_get())[pos:]

            if pos == "entry4":
                e3.focus_set()
            elif pos == "entry6":
                e4.focus_set()

        def right(event = None):
            pos = (str(top_add.focus_get()).find("entry"))
            pos = str(top_add.focus_get())[pos:]            
            if pos == "entry3":
                e3_00.focus_set()
            elif pos == "entry5":
                e4_00.focus_set()

        def down(event = None):
            pos = (str(top_add.focus_get()).find("entry"))
            pos = str(top_add.focus_get())[pos:]
            if pos == "entry":
                e2.focus_set()
            elif pos == "entry2":
                e3.focus_set()
            elif pos == "entry3":
                e4.focus_set()
            elif pos == "entry5":
                e1.focus_set()
            if pos == "entry4":
                e4_00.focus_set()
            elif pos == "entry6":
                e3_00.focus_set()

        def up(event = None):
            pos = (str(top_add.focus_get()).find("entry"))
            pos = str(top_add.focus_get())[pos:]
            if pos == "entry":
                e4.focus_set()
            elif pos == "entry2":
                e1.focus_set()
            elif pos == "entry3":
                e2.focus_set()
            elif pos == "entry5":
                e3.focus_set()
            if pos == "entry4":
                e4_00.focus_set()
            elif pos == "entry6":
                e3_00.focus_set()

        add_frame = tk.LabelFrame(gui,bg ="gray80", fg = "gray80")
        add_frame.pack(side = tk.TOP, fill = tk.X, pady = 30, padx = 80)

        top_add = tk.LabelFrame(add_frame,text="ADD",bg ="gray25", fg = "white", padx = 5)
        top_add.pack(fill = tk.X)

        root.bind('<Return>', enter)
        root.bind('<Left>', left)
        root.bind('<Right>', right)
        root.bind('<Up>', up)
        root.bind('<Down>', down)


        date_message = tk.Label(top_add,bg ="gray25" , fg = "orange", pady = 5,width = 40,anchor = tk.W)
        date_message.grid(row = 0, column = 4)
        particulars_message = tk.Label(top_add,bg ="gray25" , fg = "orange",pady = 11 ,width = 42,anchor = tk.W)
        particulars_message.grid(row = 1, column = 4)
        income_message = tk.Label(top_add,bg ="gray25" , fg = "orange", pady = 7,width = 40,anchor = tk.W)
        income_message.grid(row = 2, column = 4)
        expense_message =tk.Label(top_add,bg ="gray25" , fg = "orange" , pady = 6,width = 40,anchor = tk.W)
        expense_message.grid(row = 3, column = 4)

        e1_label = tk.Label(top_add, text="Date" , font = "bold", bg = "gray25" , fg = "white").grid(row=0, pady = 5)
        e2_label = tk.Label(top_add, text="Particulars" , font = "bold", bg = "gray25" , fg = "white").grid(row=1, pady = 5)
        e3_label = tk.Label(top_add, text="Income" , font = "bold", bg = "gray25" , fg = "white").grid(row=2, pady = 5)
        e4_label = tk.Label(top_add, text="Expense" , font = "bold", bg = "gray25" , fg = "white").grid(row=3, pady = 5)

        e1 = tk.Entry(top_add , font = "bold", width = int(width/93))
        e1.grid(row=0, column=1)
        e2 = tk.Entry(top_add , font = "bold", width = int(width/93))
        e2.grid(row=1, column=1)
        e3 = tk.Entry(top_add , font = "bold", width = int(width/93))
        e3.grid(row=2, column=1)
        e3_dot = tk.Label(top_add, text="." , font = "bold", bg = "gray25", fg = "white").grid(row=2 , column = 2)
        e3_00 = tk.Entry(top_add , font = "bold" , width = int(width/340))
        e3_00.grid(row=2, column=3)
        e4 = tk.Entry(top_add , font = "bold", width = int(width/93))
        e4.grid(row=3, column=1)
        e4_dot = tk.Label(top_add, text="." , font = "bold", bg = "gray25", fg = "white").grid(row=3 , column = 2) 
        e4_00 = tk.Entry(top_add , font = "bold" , width = int(width/340))
        e4_00.grid(row=3, column=3)

        def add_func():


            date_in = e1.get()
            particulars = e2.get()
            income = e3.get()
            income_dot = e3_00.get()
            expense = e4.get()
            expense_dot = e4_00.get()

            condition_date = True
            condition_particulars = True
            condition_income = True
            condition_expense = True
            condition_income_dot = True
            condition_expense_dot = True


            odd = ["january" , "march" , "may" , "july" , "august" ,"october" , "december"]
            even = ["april" , "june" , "september" , "november"]
            exclude = ["february"]

            max_date = 0

            if var_month.lower() in odd:
                max_date = 31
            elif var_month.lower() in even: 
                max_date = 30
            elif var_month.lower() in exclude:
                max_date = 29

            if date_in.isdigit():
                if int(date_in) != 0 and int(date_in) <= 31 and not(int(date_in) < 0) and len(date_in)<=2:
                    if int(date_in) <= max_date:
                        if (len(date_in) == 1):
                            date_in = "0"+date_in
                        date= date_in+"-"+var_month.capitalize()+"-"+var_year
                        date_message.config(text = "")
                        condition_date = True
                    elif int(date_in) <=31:
                        date_message.config(text =  date_in+" not in " + var_month.capitalize())
                        #messagebox.showinfo("Date",var_month +" does not have " + date_in + " days")
                        condition_date = False

                else:
                    date_message.config(text = "Enter Valid Date")
                    #messagebox.showinfo("Date","Enter a Valid Date")
                    condition_date = False
            else:
                date_message.config(text = "Enter Only Digits")
                #messagebox.showinfo("Date","Enter Digits For Date")
                condition_date = False

            if len(particulars) != 0:
                particulars_message.config(text = "")
                condition_particulars = True
            else:
                particulars_message.config(text = "  Particulars Empty")
                #messagebox.showinfo("Particulars","Particulars Empty") 
                condition_particulars = False


            if len(income_dot) <= 2:
                if income_dot.isdigit():
                    if len(income_dot) == 1:
                        income_dot = income_dot+"0"
                    income_message.config(text = "")
                    condition_income_dot = True
                elif len(income_dot) == 0:
                    income_dot = "00"
                    income_message.config(text = "")
                    condition_income_dot = True
                else:
                    income_message.config(text = "Enter Only Numbers")
                    #messagebox.showinfo("Income","Enter Only Numbers")
                    condition_income_dot = False
            else:
                income_message.config(text = "Decimal Exceded .00")
                #messagebox.showinfo("Income","Decimal Value Exceded")
                condition_income_dot = False

            if len(expense_dot) <= 2:
                if expense_dot.isdigit():
                    if len(expense_dot) == 1:
                        expense_dot = expense_dot+"0"
                    expense_message.config(text = "")
                    condition_expense_dot = True
                elif len(expense_dot) == 0:
                    expense_dot = "00"
                    expense_message.config(text = "")
                    condition_expense_dot = True
                else:
                    expense_message.config(text = "Enter Only Numbers")
                    #messagebox.showinfo("Expense","Enter Only Numbers")
                    condition_expense_dot = False
            else:
                expense_message.config(text = "Decimal Exceded .00")
                #messagebox.showinfo("Expense","Decimal Value Exceded")
                condition_expense_dot = False


            if income.isdigit():
                income = str(int(income))
                income = str(income+"."+income_dot)
                condition_income = True
            elif len(income) == 0:
                income = "0"
                income = str(income+"."+income_dot)
                condition_income = True                
            else:
                income_message.config(text = "Enter Only Numbers")
                #messagebox.showinfo("Income","Enter Only Numbers")
                condition_income = False


            if expense.isdigit():
                expense = str(int(expense))
                expense = str(expense+"."+expense_dot)
                condition_expense = True
            elif len(expense) == 0:
                expense = "0"
                expense = str(expense+"."+expense_dot)
                condition_expense= True
            else:
                expense_message.config(text = "Enter Only Numbers")
                #messagebox.showinfo("Expense","Enter Only Numbers")
                condition_expense = False


            if condition_date == True and condition_particulars == True and condition_income == True and condition_expense == True and condition_income_dot == True and condition_expense_dot == True:
                
                def create(a,b):
                    total_files = os.listdir(b)
                    count = 1
                    for i in range(len(total_files) + 1):
                        if i == len(total_files):
                            global create_intel
                            count = i+1
                            create_intel = date_in+"(%s)" % str(count)
                            os.chdir(act_path+"\\%s" % a)
                            create_file = open("%s.txt" % create_intel, "w+")
                            create_file.close()
                            os.chdir(act_path)
                            break
                    else:
                        os.chdir(act_path+"\\%s" % a)
                        create_file = open("%s.txt" % (date_in+"(1)"), "w+")
                        create_file.close()
                        os.chdir(act_path)


                def dates():
                    create(var_date,list_date)
                    os.chdir(act_path+"\\%s" % var_date)
                    f = open("%s.txt" % create_intel,"w")
                    f.write(date)
                    f.close()
                    os.chdir(act_path)
            
            
                def particularss():
                    create(var_particulars,list_particulars)
                    os.chdir(act_path+"\\%s" % var_particulars)
                    f = open("%s.txt" % create_intel,"w")
                    f.write(particulars)
                    f.close()
                    os.chdir(act_path)      
            
            
                def expenses():
                    create(var_expense,list_expense)
                    os.chdir(act_path+"\\%s" % var_expense)
                    f = open("%s.txt" % create_intel,"w")
                    f.write(expense)
                    f.close()
                    os.chdir(act_path)
                    
            
                def incomes():
                    create(var_income,list_income)
                    os.chdir(act_path+"\\%s" % var_income)
                    f = open("%s.txt" % create_intel,"w")
                    f.write(income)
                    f.close()
                    os.chdir(act_path)
            
                dates()
                particularss()
                expenses()
                incomes()

                top_add.destroy()
                adds()
                deletes()
                output_frame()

        add_button = tk.Button(add_frame, text = "ADD" , bg = "gray" , fg = "black", command = add_func).pack(fill = tk.X)
        add_space = tk.Label(top_add,text = " ", bg = "gray25" , fg = "gray25").grid(row = 4, column = 1)

    adds()

    def deletes():
        try:
            top_del.destroy()
        except:
            pass

        try:
            oframe.destroy()
        except:
            pass


        def delete_list():
            global top_del

            top_del = tk.LabelFrame(gui,text="DELETE",bg ="gray25", fg = "white")
            top_del.pack(padx = 80, fill = tk.X, side = tk.TOP)
              
            listbox = tk.Listbox(top_del, bg = "gray25", fg = "white", font = "bold") 

            os.chdir(act_path+"\\"+var_particulars)
            list_dir = os.listdir(act_path+"\\"+var_particulars)

            insert_count = 1
            listbox.insert(1,"")
            for entry in list_dir:
                insert_count+=1
                f = open(entry, "r")
                f_read = f.read()
                f.close()
                listbox.insert(insert_count,str(insert_count-1)+".  "+f_read)
            os.chdir(act_path)
            

            def del_box():
                MsgBox = messagebox.askquestion ('Delete','Are you sure you want to Delete?',icon = 'warning')
                if MsgBox == "yes":
                    entry_box = listbox.get(tk.ACTIVE)
                    folders_del = [var_date,var_particulars,var_expense,var_income]
                    entry_box = entry_box[4:]
                    os.chdir(act_path+"\\"+var_particulars)
                    list_dir = os.listdir(act_path+"\\"+var_particulars)
                    for i in list_dir:
                        f = open(i , "r")
                        f_read = f.read()
                        f.close()  
                        if f_read == entry_box:
                            wanted_file = i
                    os.chdir(act_path)
                    try:
                        for l in folders_del:
                            os.chdir(act_path+"\\%s" % l)
                            os.remove(wanted_file)
                            top_del.destroy()
                            deletes()
                    except:
                        pass
    
                    os.chdir(act_path)

            def check_del():
                if listbox.get(tk.ACTIVE) == "":
                    pass
                else:
                    del_box()
                    output_frame()

            btn = tk.Button(top_del, text = "DELETE", bg = "gray" , command = check_del)

            listbox.pack(fill=tk.X)
            btn.pack(fill=tk.BOTH)


        delete_list()
    deletes()
    

    def output_frame():
        global oframe
        try:
            oframe.destroy()
        except:
            pass

        total()

        oframe = tk.LabelFrame(output) 

        sf = ScrolledFrame(oframe)
        sf.pack(side="top", expand=1, fill="both")
        
        sf.bind_arrow_keys(oframe)
        sf.bind_scroll_wheel(oframe)
        
        inner_frame = sf.display_widget(Frame)

        folders = ["DATE","PARTICULARS","INCOME","EXPENSE"]
        tk.Label(inner_frame,text = folders[0]).grid(row = 0,column = 0, padx = 70)
        tk.Label(inner_frame,text = folders[1]).grid(row = 0,column = 1, sticky = tk.W)
        tk.Label(inner_frame,text = folders[2]).grid(row = 0,column = 2, padx = 40, sticky = tk.E)
        tk.Label(inner_frame,text = folders[3]).grid(row = 0,column = 3, padx = 40, sticky = tk.E)
        
        cur_dir = os.getcwd()

        rows = 1
        columns = 0

        for i in folders:
            os.chdir(cur_dir+"\\"+i)
            lists = os.listdir(os.getcwd())
            for l in lists:
                f = open(l , "r")
                f_read = f.read()
                f.close()
                if i == "PARTICULARS":
                    if len(f_read)>30:
                        f_read = f_read[:29]+" ..."
                    tk.Label(inner_frame,text = f_read,font = "bold").grid(row = rows,column = columns, sticky = tk.W)

                elif i == "INCOME":
                    if len(f_read)>10:
                       f_read = f_read[:9]+" ..."
                    tk.Label(inner_frame,text = f_read,font = "bold").grid(row = rows,column = columns, sticky = tk.E, padx = 40)

                elif i == "EXPENSE":
                    if len(f_read)>10:
                        f_read = f_read[:9]+" ..."
                    tk.Label(inner_frame,text = f_read,font = "bold").grid(row = rows,column = columns, sticky = tk.E, padx = 40)

                else:
                    tk.Label(inner_frame,text = f_read,font = "bold").grid(row = rows,column = columns)
                rows+=1
            rows= 1
            columns+=1


        tk.Label(inner_frame).grid()

        blank = tk.Label(inner_frame,text = total_var[0])
        blank.grid(column = 0, padx = 70)
        info = blank.grid_info()
        info = info["row"]

        tk.Label(inner_frame,text = total_var[1]).grid(row = info, column = 1, sticky = tk.E)
        tk.Label(inner_frame,text = total_var[2]).grid(row = info, column = 2, padx = 40, sticky = tk.E)
        tk.Label(inner_frame,text = total_var[3]).grid(row = info, column = 3, padx = 40, sticky = tk.E)        

        oframe.pack(side = tk.TOP, fill = tk.BOTH, expand = 1)

    total()
    output_frame()






def month_window():
    global drop_month
    
    files_month = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]

    max_len = width-int(width/1.0665)

    menu_month = files_month
    menu_month.insert(0,"SELECT MONTH")
    
    clicked_month = tk.StringVar()
    clicked_month.set(menu_month[0])

    s = ttk.Style()
    s.configure("TMenubutton", background="grey40" , font = "bold" , foreground = "white")
    
    drop_month = ttk.OptionMenu(gui, clicked_month, *menu_month, command = select_month)
    drop_month.pack(padx = 80, side = tk.TOP, fill = tk.X )
    drop_month["menu"].configure(bg="grey25" , fg ="white" , font = "bold")


def close():
    root.destroy()




def total():
    global total_var
    global count_exp
    count_exp = 0
    os.chdir(act_path+"\\%s" % var_expense)
    lists_exp = os.listdir(act_path+"\\%s" % var_expense)
    box_exp = []
    for i in lists_exp:
        reading_exp = open(i,"r")
        read_exp = reading_exp.read()
        reading_exp.close()
        box_exp.append(float(read_exp))
    for l in range(len(box_exp)):
        count_exp += box_exp[l]
    global count_inc
    count_inc = 0
    os.chdir(act_path+"\\%s" % var_income)
    lists_inc = os.listdir(act_path+"\\%s" % var_income)
    box_inc = []
    for i in lists_inc:
        reading_inc = open(i,"r")
        read_inc = reading_inc.read()
        reading_inc.close()
        box_inc.append(float(read_inc))
    for l in range(len(box_inc)):
        count_inc += box_inc[l]
    
    os.chdir(act_path)
    count_exp = str(count_exp)
    count_inc = str(count_inc)
    exp_find = count_exp.find(".")
    inc_find = count_inc.find(".")
    if len(count_exp[(exp_find+1):]) == 1:
        count_exp = count_exp+"0"
    if len(count_inc[(inc_find+1):]) == 1:
        count_inc = count_inc+"0"
    total_var = ["","     TOTAL :     ",count_inc,count_exp]

    balance = float(count_inc) - float(count_exp)
    print(balance)





def opens():
    
   
    space = ["","","",""]
    
    def opening():
        doc = docx.Document()
        folders = ["DATE","PARTICULARS","INCOME","EXPENSE"]
        main_list = []
        lists = os.listdir(act_path+"\\%s" % var_date)
    
        for i in range(len(lists)):
            current_list = []
            current = lists[i]
            for l in folders:
                os.chdir(act_path+"\\%s" % l)
                reading = open(current,"r")
                read = reading.read()
                reading.close()
                current_list.append(read)
            main_list.append(current_list)
            os.chdir(act_path)
    
        main_list.append(space)
        main_list.append(total_var)
    
    
        doc.add_heading("Monthly Entries"+" "+var_month.capitalize()+" "+var_year.capitalize(),0)
        calcTable = doc.add_table(rows=1,cols=4)
        calcTable.style= "Table Grid"
        hdr_Cells = calcTable.rows[0].cells
        hdr_Cells[0].text = "DATE"
        hdr_Cells[1].text = "PARTICULARS"
        hdr_Cells[2].text = "INCOME"
        hdr_Cells[3].text = "EXPENSE"
        
        for DATE, PARTICULARS, EXPENSE, INCOME in main_list:
            row_Cells = calcTable.add_row().cells
            row_Cells[0].text = DATE
            row_Cells[1].text = PARTICULARS
            row_Cells[2].text = EXPENSE
            row_Cells[3].text = INCOME

        try:
            doc.save(var_month+var_year+'exp.docx')
            os.system("start "+var_month+var_year+'exp.docx') 
        except:
            messagebox.showinfo("Word file", "Close current word document to open")


    total()
    opening()


sootekpath = os.getcwd()
sootekpath_year = sootekpath+"\\data"


try:
    directory = "data"
    
    path = os.path.join(sootekpath, directory) 
    
    os.mkdir(path) 

except:
    pass

root = tk.Tk()
root.title("pro wood")
root.configure(bg = "gray15")
root.resizable(0,0)
root.attributes('-fullscreen',True)
path_ico = sootekpath + "\\%s"%("media\\icon.ico")
root.iconbitmap('%s'%path_ico)


C = tk.Canvas(root, bg="blue", height=250, width=300)
filename = tk.PhotoImage(file = sootekpath+"\\%s" % ("media\\wood.png"))
background_label = tk.Label(root, image=filename)
background_label.place(x=0, y=0, relwidth=1, relheight=1)

C.grid(row=2,column=4)



width = root.winfo_screenwidth()
height = root.winfo_screenheight()

gui = tk.LabelFrame(root, text = "GRAPHICAL USER INTERFACE", padx = 5, pady = 5, width = int(width/2/1.2) , height = int(height/1.05) , bg = "gray80")
gui.pack_propagate(False)
gui.grid(row = 0 ,column = 0, pady = 10 , padx = 25)    

output = tk.LabelFrame(root, text = "OUTPUT", padx = 5, pady = 5, width = int(width/2/1.2) , height = int(height/1.05))
output.pack_propagate(False)
output.grid(row = 0, column = 1, pady = 10, padx = 5)   

close_button = tk.Button(gui, text = "CLOSE",font = "bold" ,command = close)
close_button.pack(pady = 10, padx = 80, side = tk.BOTTOM, fill = tk.X)    

year_window() 
    
root.mainloop()