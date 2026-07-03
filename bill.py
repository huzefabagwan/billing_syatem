import tkinter  as tk 
from tkinter import *
from tkinter import messagebox
import random
from tkinter import ttk  


root =tk.Tk()
root.geometry("1280x720")
root.title("biliing software")
title = Label(root , text = "welcome Bmart" , font = ("Times New Romman" , 30 , "bold") , bg = "lightblue" , fg = "white" , relief="groove" )
title.pack(fill=X)
# ===================================================varible====================
item = tk.StringVar()
Rate = tk.StringVar()
Quantity = IntVar()
c_phone =StringVar() 
c_name = StringVar()
bill_no = StringVar() 
x= random.randint(1000 , 9999 )
bill_no.set((x))

global l 
l = []

def welcome():
    # Text_area.delete(1.0 , END)
    Text_area.insert(END ,"\t WELCOME TO BMART" )
    Text_area.insert(END , f"\n\n BILL NO:\t\t{bill_no.get()}")
    Text_area.insert(END , f"\n\ncoustemer name  : \t\t{c_name.get()}")
    Text_area.insert(END , f"\n\ncoustemer number  : \t\t{c_phone.get()}")
    Text_area.insert(END , f"\n=========================================")
    Text_area.insert(END , f"\nproduct \t\t Qty \t\t price")
    Text_area.insert(END , f"\n=========================================")
    Text_area.config(font="arial 14 bold")

def additem():
    try:
        item_name = item.get()
        item_rate = item_rate = float(Rate.get()) if Rate.get() else 0  
        item_qty = Quantity.get()
        item_price = item_rate * item_qty
    
        if item_name == "":
            messagebox.showerror("Error", "Please enter an item name.")
        elif item_qty <= 0 or item_rate <= 0:
            messagebox.showerror("Error", "Quantity and Rate should be positive numbers.")
        else:
            l.append(item_price)
            Text_area.insert(END, f"\n{item_name}\t\t{item_qty}\t\t{item_price}")
            item.set("")
            Rate.set(0)
            Quantity.set(0)
    except Exception as e:
        messagebox.showerror("Error", str(e))



def billgen():
    if not l:
        messagebox.showerror("Error", "No items added to generate a bill.")
        return
    Text_area.insert(END, f"\n=========================================")
    total_bill = sum(l)
    Text_area.insert(END, f"\nTotal Bill: \t\t\t\t{total_bill}")
    Text_area.insert(END, f"\n=========================================")

def clear():
    item.set("")
    Rate.set(0)
    Quantity.set(0)
    c_name.set("")
    c_phone.set("")
    welcome()

def exit_app():
    root.destroy()

# =======================================================menu===========================================

    

    




# ========================================personal imformation ============================================

F1 =LabelFrame(root , text = "personal information" , font = ("Times New Romman" , 20 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "groove"  , bd =10 )
F1.place(x = 0 , y = 80, relwidth = 20)

costm_lbl = Label(F1 , text = "costemer name " , font = ("Times New Romman" , 15 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "groove")
costm_lbl.grid(row=0, column=0 , padx=10 , pady= 5)

costm_txt = Entry(F1 ,font="Arial 15 bold " , relief="sunken" , textvariable=c_name)
costm_txt.grid(row=0, column=1 , padx=10 , pady= 5)


costm_lbl = Label(F1 , text = "costemer mobile No. " , font = ("Times New Romman" , 15 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "groove")
costm_lbl.grid(row=0, column=5 , padx=10 , pady= 5)

costm_txt = Entry(F1 ,font="Arial 15 bold " , relief="sunken"  , textvariable=c_phone)
costm_txt.grid(row=0, column=6 , padx=10 , pady= 5)
# ======================================================================================


# ====================================================================================


p1 =LabelFrame(root , text = "product ditail" , font = ("Times New Romman" , 20 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "groove"  , bd =10 )
p1.place(x =  0 , y =190 , height=630 , width=500)

item_name =Label(p1 , text = " product name " , font = ("Times New Romman" , 15 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "sunken" )
item_name.grid(row =0, column=0, padx=30 , pady= 20)
# product_txt = Entry(p1, font="Arial 15 bold " , relief="sunken"  )
# product_txt.grid(row= 0 , column=1 , padx=30 , pady=20)


def on_select(event):
    selected_item = item.get()
    Rate.set(f"{option.get(selected_item, 0.00):.2f}")



option = {
     
        "Apples": 200,
        "Bananas": 60,
        "Oranges": 80,
        "Grapes": 120,
        "Mangoes": 150,
        "Potatoes": 30,
        "Onions": 40,
        "Tomatoes": 50,
        "Carrots": 60,
        "Spinach": 40
    ,
    
        "Milk": 60,
        "Curd": 50,
        "Butter": 250,
        "Cheese": 400,
        "Paneer": 300,
    
    
        "Rice": 50,
        "Wheat Flour (Atta)": 55,
        "Toor Dal": 140,
        "Moong Dal": 130,
        "Chana Dal": 80,
        "Rajma (Kidney Beans)": 160,
        "Chole (Chickpeas)": 120
    ,
     
        "Mustard Oil": 180,
        "Sunflower Oil": 160,
        "Turmeric Powder": 200,
        "Red Chilli Powder": 250,
        "Coriander Powder": 220,
        "Cumin Seeds": 300,
        "Garam Masala": 350
    ,
     
        "Sugar": 45,
        "Salt": 20,
        "Tea": 500,
        "Coffee": 600,
        "Biscuits": 30,
        "Maggi": 15,
        "Cold Drinks": 40
    }




dropdown = ttk.Combobox(p1, textvariable=item, values=list(option.keys()))
dropdown.grid(row=0, column=1, padx=50, pady=20)
dropdown.bind("<<ComboboxSelected>>", on_select)



# =============================================================


product_rate =Label(p1 , text = " product rate " , font = ("Times New Romman" , 15 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "sunken")
product_rate.grid(row =1, column=0, padx=30 , pady= 20)
product_txt = Entry(p1 , font="Arial 15 bold " , relief="sunken" , textvariable=Rate , state="readonly")
product_txt.grid(row= 1 , column=1 , padx=30 , pady=20)

    # ==============================================
item_qty =Label(p1 , text = " product qty " , font = ("Times New Romman" , 15 ,"bold" ) , bg = "blue" , fg = "white"  , relief = "sunken")
item_qty.grid(row =2, column=0, padx=30 , pady= 20)
product_txt = Entry(p1 , font="Arial 15 bold " , relief="sunken"  , textvariable=Quantity )
product_txt.grid(row= 2 , column=1 , padx=30 , pady=20 )



# =========================Button========================

btn = Button(p1, text = "add item" , font = "arial 15 bold " , bg = "lime"  , padx = 5 , pady = 10 ,command=additem  )  
btn.grid(row = 200 , column = 0 , padx=10 , pady=30)


btn = Button(p1, text = "clear" , font = "arial 15 bold " , bg = "lime"  , padx = 5 , pady = 10 , command=clear)  
btn.grid(row = 240 , column = 0 , padx=10 , pady=30)


btn = Button(p1, text = "genreate Bill " , font = "arial 15 bold " , bg = "lime"  , padx = 5 , pady = 10 , command=billgen)  
btn.grid(row = 200 , column = 1 , padx=10 , pady=30)


btn = Button(p1, text = "Exit" , font = "arial 15 bold " , bg = "lime"  , padx = 5 , pady = 10 ,command=exit_app )  
btn.grid(row = 240 , column = 1 , padx=10 , pady=30)


# ===============================================bill area ==============================

f3 = Label(root , relief="groove" , bd = 10)
f3.place(x = 700 , y = 180 , width = 500 , height = 500 )

bill_title = Label(f3 , text = "bill area" , font="arial 15 bold " , bg = "lightblue" , fg = "white" , relief="groove" , bd=7 ).pack(fill=X)
scrol_y = Scrollbar(f3  , orient= VERTICAL)
Text_area = Text(f3  , yscrollcommand=scrol_y)
scrol_y.pack(side=RIGHT , fill=Y)
scrol_y.config(command=Text_area.yview)
Text_area.pack()
welcome()
# =======================================================================

root.mainloop()


'''l = Label(root, text = "Fact of the Day")
l.config(font =("Courier", 14))
'''



