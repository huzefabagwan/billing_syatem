import tkinter as tk 
from tkinter import *




root = tk.Tk()
root.title("calculator")
root.geometry("350x700")
root.resizable(True , True )
root.minsize( 350 ,  600 )
root.maxsize(350  , 600 )
# currnt_font = (600)

root.config( bg = "gray" )

equation = ""
def show(value):
    global equation
    
    equation+=value   
    label_result.config(text = equation)
def clear():
    global equation
    equation = ""
    label_result.config(text =equation)

def  calculate():
    global equation 
    result = ""
    if equation != "" :
        try : 
            result = eval(equation)
        except :
             result = "error"
             equation = ""

    label_result.config(text = result)





label_result = Label(root , width = 25 , height = 2 , font = ("arial" , 30) , bg = "#E0F3CC")
label_result.pack()

Button(root ,text= "C" , width = 6 , height = 3 , font = ("arial " , 15 , "bold"), bd = 1 , fg = "black" ,bg = "#C6C6CF"  ,command = lambda : clear()  ).place(x= 6 , y = 106)#fg =forground


Button(root , text= "1 " , width = 6  , height = 3 , font = ("arial" , 15 ) , bd = 1 ,fg = "black" ,  bg= "#C6C6CF"  , command = lambda : show("1")).place(x = 7 , y = 430)

Button(root , text = "2" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("2")   ).place(x= 97 , y = 430)

Button(root , text = "3" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("3")   ).place(x= 188 , y = 430)

Button(root , text = "4" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("4")   ).place(x= 7 , y = 320)

Button(root , text = "5" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command = lambda : show("5")    ).place(x= 97 , y = 320)

Button(root , text = "6" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("6")   ).place(x= 188 , y = 320)

Button(root , text = "7" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("7")   ).place(x= 188 , y = 210)

Button(root , text = "8" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("8")   ).place(x= 97 , y = 210)


Button(root , text = "9" , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" ,command = lambda : show("9")   ).place(x= 7 , y = 210)

Button(root , text = "0" , width = 8 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command = lambda : show("0")    ).place(x= 46 , y = 530 )

Button(root , text = " = " , width = 9 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command =lambda : calculate()   ).place(x = 150  , y = 530)


Button(root , text = " . " , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command = lambda : show(".")   ).place(x= 188 , y = 106)

Button(root , text = " % " , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command = lambda : show("%")   ).place(x= 273 , y = 106)


Button(root , text = " + " , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" , command = lambda : show("+") ).place(x= 273 , y = 210)


Button(root , text = " - " , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF" , command = lambda : show("-")  ).place(x= 275 , y = 320)


Button(root , text = " x " , width = 6 , height = 3 , font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF"  ,command = lambda : show("*") ).place(x= 273 , y = 430)

Button(root , text = " / " , width = 6 , height = 3, font = ("arial" , 15 ) , bd =1 , fg = "black" , bg = "#C6C6CF",command = lambda : show("/")  ).place(x= 97 , y = 106)

root.mainloop()

