import tkinter as tk
from tkinter import  colorchooser, ttk
from time import strftime



# create the main window 
root = tk.Tk()
root.title("beautiful clock ")

# set a fixed window size that accommodates all elecment 
root.geometry("500x400") # adjuisted window siz to fit all widgets 
root.resizable(True , True)
root.minsize(400 , 300 ) # min window size (width , height ) 
root.maxsize(1200 , 800 ) # max window size (width , height)


# default fort setting |
current_font = "Brush Script MT"
current_color = "white"

#fucyiopn to display the current time 

def update_time():
    current_time = strftime('%I:%M:%S:%p ')
    time_label.config(text = current_time , font = (current_font , 50 ) , fg = current_color)
    time_label.after(1000 , update_time)



    # fuction to display the current time

def update_date():
    current_date = strftime('%A , %d  %B  %Y ')
    date_label.config(text = current_date , font = (current_font , 25 )  , fg = current_color)
    


def choose_color():
    global current_color
    color = colorchooser.askcolor(title = "Choose text color ")[1]
    if color :
        current_color = color
        update_time()
        update_date()


def change_font(event):
    global current_font
    current_font = font_var.get()
    update_time()
    update_date()


time_label = tk.Label(root , font = (current_font , 50 ), fg=current_color ,   bg = "black")
time_label.pack(pady = 10)


date_label = tk.Label(root , font = (current_font , 25) , fg=current_color , bg = "black")
date_label.pack(pady =5 )


update_time()
update_date()



font_var = tk.StringVar(root)
font_options = ["Times New Roman " , "Brush Scrip MT" , "Comic Sans MS " , "Lucida Handwiriting"]
font_var.set(current_font)

font_menu = ttk.OptionMenu(root , font_var , *font_options , command = change_font)
font_menu.pack(pady = 10)

color_button = tk.Button(root , text = "Choose Text Color" , command = choose_color , font =("Arial",12))
color_button.pack(pady =10 )



root.mainloop()



    