import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry
from openpyxl import Workbook, load_workbook
import os
from tkinter import messagebox

def save_data():
    name = entry_name.get()
    email = entry_email.get()
    phone = entry_phone.get()
    guardian_name = entry_guardian_name.get()
    guardian_phone = entry_guardian_phone.get()
    guardian_email = entry_guardian_email.get()
    address = entry_address.get("1.0", tk.END)  
    dob = entry_dob.get()
    pincode = entry_pincode.get()
    state = state_combobox.get()  
    district = entry_district.get()
    gender = gender_var.get()
    marks_10th = entry_marks_10th.get()
    marks_12th = entry_marks_12th.get()
    department = department_var.get()
    admission_date = entry_admission_date.get()

    if not name or not email or not phone or not guardian_name:
        messagebox.showerror("Error", "Please fill in all required fields.")
        return

    file_path = 'admission_form_data.xlsx'
    if not os.path.exists(file_path):
        wb = Workbook()
        sheet = wb.active
        sheet.append(['Name', 'Email', 'Phone no.', "Guardian's Name", "Guardian's Phone no.", "Guardian's Email",
                      'Address', 'Date of Birth', 'Pincode', 'State', 'District', 'Gender', '10th Marks(%)',
                      '12th Marks(%)', 'Department', 'Date of Admission'])
    else:
        wb = load_workbook(file_path)
        sheet = wb.active

    sheet.append([name, email, phone, guardian_name, guardian_phone, guardian_email, address, dob, pincode,
                  state, district, gender, marks_10th, marks_12th, department, admission_date])
    wb.save(file_path)
    messagebox.showinfo("Success", "Form data saved successfully!")
    clear_form()

def clear_form():
    entry_name.delete(0, tk.END)
    entry_email.delete(0, tk.END)
    entry_phone.delete(0, tk.END)
    entry_guardian_name.delete(0, tk.END)
    entry_guardian_phone.delete(0, tk.END)
    entry_guardian_email.delete(0, tk.END)
    entry_address.delete("1.0", tk.END)
    entry_dob.delete(0, tk.END)
    entry_pincode.delete(0, tk.END)
    state_combobox.set('')  
    entry_district.delete(0, tk.END)
    gender_var.set("Male")
    entry_marks_10th.delete(0, tk.END)
    entry_marks_12th.delete(0, tk.END)
    department_var.set(department_options[0])
    admission_date = entry_admission_date.get()

root = tk.Tk()
root.title("B.Tech Admission Form")
root.geometry("630x770")
root.resizable(0,0)

root.grid_columnconfigure(0, weight=1, minsize=200)
root.grid_columnconfigure(1, weight=2, minsize=400)
root.grid_rowconfigure(0, weight=1, minsize=40)
root.grid_rowconfigure(1, weight=1, minsize=40)
root.grid_rowconfigure(16, weight=1, minsize=60)

tk.Label(root, text="Student Name").grid(row=0, column=0, padx=20, pady=10, sticky="w")
entry_name = tk.Entry(root, width=40)
entry_name.grid(row=0, column=1, padx=20, pady=10)

tk.Label(root, text="Date of Birth (YYYY-MM-DD)").grid(row=1, column=0, padx=20, pady=10, sticky="w")
entry_dob = DateEntry(root, selectmode='day', date_pattern='yyyy-mm-dd', width=40)
entry_dob.grid(row=1, column=1, padx=20, pady=10)

tk.Label(root, text="Phone Number").grid(row=2, column=0, padx=20, pady=10, sticky="w")
entry_phone = tk.Entry(root, width=40)
entry_phone.grid(row=2, column=1, padx=20, pady=10)

tk.Label(root, text="Email Address").grid(row=3, column=0, padx=20, pady=10, sticky="w")
entry_email = tk.Entry(root, width=40)
entry_email.grid(row=3, column=1, padx=20, pady=10)

tk.Label(root, text="Guardian's Name").grid(row=4, column=0, padx=20, pady=10, sticky="w")
entry_guardian_name = tk.Entry(root, width=40)
entry_guardian_name.grid(row=4, column=1, padx=20, pady=10)

tk.Label(root, text="Guardian's Phone Number").grid(row=5, column=0, padx=20, pady=10, sticky="w")
entry_guardian_phone = tk.Entry(root, width=40)
entry_guardian_phone.grid(row=5, column=1, padx=20, pady=10)

tk.Label(root, text="Guardian's Email Address").grid(row=6, column=0, padx=20, pady=10, sticky="w")
entry_guardian_email = tk.Entry(root, width=40)
entry_guardian_email.grid(row=6, column=1, padx=20, pady=10)

tk.Label(root, text="Address").grid(row=7, column=0, padx=20, pady=10, sticky="w")
entry_address = tk.Text(root, height=4, width=40)
entry_address.grid(row=7, column=1, padx=20, pady=10)

tk.Label(root, text="Pincode").grid(row=8, column=0, padx=20, pady=10, sticky="w")
entry_pincode = tk.Entry(root, width=40)
entry_pincode.grid(row=8, column=1, padx=20, pady=10)

tk.Label(root, text="State").grid(row=9, column=0, padx=20, pady=10, sticky="w")
states = [
    "Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh", "Goa", "Gujarat", "Haryana",
    "Himachal Pradesh", "Jharkhand", "Karnataka", "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur",
    "Meghalaya", "Mizoram", "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim", "Tamil Nadu", "Telangana",
    "Tripura", "Uttar Pradesh", "Uttarakhand", "West Bengal"
]
state_combobox = ttk.Combobox(root, values=states, state="readonly", width=38)
state_combobox.grid(row=9, column=1, padx=20, pady=10)

tk.Label(root, text="District").grid(row=10, column=0, padx=20, pady=10, sticky="w")
entry_district = tk.Entry(root, width=40)
entry_district.grid(row=10, column=1, padx=20, pady=10)

gender_var = tk.StringVar()
gender_var.set("Male")
tk.Label(root,text ="       Gender").grid(row=11,column = 0, sticky ="w")
gender_frame = tk.Frame(root)
gender_frame.grid(row=11, column=1, columnspan=3, sticky="w")
tk.Radiobutton(gender_frame, text="Male", variable=gender_var, value="Male").grid(row=0, column=0, padx=10)
tk.Radiobutton(gender_frame, text="Female", variable=gender_var, value="Female").grid(row=0, column=1, padx=10)
tk.Radiobutton(gender_frame, text="Other", variable=gender_var, value="Other/Prefer not to say").grid(row=0, column=2, padx=10)

tk.Label(root, text="10th Marks (%)").grid(row=12, column=0, padx=20, pady=10, sticky="w")
entry_marks_10th = tk.Entry(root, width=40)
entry_marks_10th.grid(row=12, column=1, padx=20, pady=10)

tk.Label(root, text="12th Marks (%)").grid(row=13, column=0, padx=20, pady=10, sticky="w")
entry_marks_12th = tk.Entry(root, width=40)
entry_marks_12th.grid(row=13, column=1, padx=20, pady=10)

tk.Label(root, text="Department").grid(row=14, column=0, padx=20, pady=10, sticky="w")
department_options = ["Computer Science and Engineering", "Information Technology", "Electrical Engineering", "Electronics and Communication Engineering", "Artificial Intelligence and Machine Learning"]
department_var = tk.StringVar(value=department_options[0])
department_menu = tk.OptionMenu(root, department_var, *department_options)
department_menu.grid(row=14, column=1, padx=20, pady=10)

tk.Label(root, text="Date of Admission (YYYY-MM-DD)").grid(row=15, column=0, padx=20, pady=10, sticky="w")
entry_admission_date = DateEntry(root, selectmode='day', date_pattern='yyyy-mm-dd', width=40)
entry_admission_date.grid(row=15, column=1, padx=20, pady=10)

button_frame = tk.Frame(root)
button_frame.grid(row=16, column=0, columnspan=2, pady=20)

submit_button = tk.Button(button_frame, text="Submit", command=save_data, width=20)
submit_button.grid(row=0, column=0, padx=20)

clear_button = tk.Button(button_frame, text="Clear", command=clear_form, width=20)
clear_button.grid(row=0, column=1, padx=20)

root.mainloop()