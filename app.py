import customtkinter as ctk
import json
import smtplib
from email.message import EmailMessage
from tkinter import messagebox, filedialog
import os
from openpyxl import load_workbook
from datetime import datetime
from tkinter import messagebox
from openpyxl import load_workbook
from datetime import datetime
import tkinter as tk
from tkinter import ttk

# ---------------- SETTINGS ---------------- #

def open_settings():

    settings_window = ctk.CTkToplevel(app)
    settings_window.title("Settings")
    settings_window.geometry("500x350")

    ctk.CTkLabel(
        settings_window,
        text="Settings",
        font=("Arial", 24, "bold")
    ).pack(pady=20)

    ctk.CTkLabel(
        settings_window,
        text="Gmail Address"
    ).pack()

    gmail_entry = ctk.CTkEntry(
        settings_window,
        width=300
    )
    gmail_entry.pack(pady=10)

    ctk.CTkLabel(
        settings_window,
        text="App Password"
    ).pack()

    password_entry = ctk.CTkEntry(
        settings_window,
        width=300,
        show="*"
    )
    password_entry.pack(pady=10)

    def save_settings():

        data = {
            "email": gmail_entry.get(),
            "password": password_entry.get()
        }

        with open("settings.json", "w") as f:
            json.dump(data, f, indent=4)

        messagebox.showinfo(
            "Success",
            "Settings Saved Successfully"
        )

    ctk.CTkButton(
        settings_window,
        text="SAVE",
        command=save_settings
    ).pack(pady=20)


# ---------------- SEND ONE ---------------- #

def open_send_one():

    send_window = ctk.CTkToplevel(app)
    send_window.title("Send One")
    send_window.geometry("700x750")

    ctk.CTkLabel(
        send_window,
        text="SEND ONE",
        font=("Arial", 24, "bold")
    ).pack(pady=10)

    name_entry = ctk.CTkEntry(
        send_window,
        width=400,
        placeholder_text="Recruiter Name"
    )
    name_entry.pack(pady=10)

    email_entry = ctk.CTkEntry(
        send_window,
        width=400,
        placeholder_text="Recruiter Email"
    )
    email_entry.pack(pady=10)

    company_entry = ctk.CTkEntry(
        send_window,
        width=400,
        placeholder_text="Company Name"
    )
    company_entry.pack(pady=10)

    subject_entry = ctk.CTkEntry(
        send_window,
        width=400,
        placeholder_text="Email Subject"
    )
    subject_entry.pack(pady=10)

    body_text = ctk.CTkTextbox(
        send_window,
        width=500,
        height=200
    )
    body_text.pack(pady=10)

    pdf_path = ctk.StringVar()

    def choose_pdf():

        file = filedialog.askopenfilename(
            filetypes=[("PDF Files", "*.pdf")]
        )

        if file:
            pdf_path.set(file)

    ctk.CTkButton(
        send_window,
        text="Choose Resume PDF",
        command=choose_pdf
    ).pack(pady=10)

    ctk.CTkLabel(
        send_window,
        textvariable=pdf_path
    ).pack()

    def send_email():

        try:

            with open("settings.json", "r") as f:
                settings = json.load(f)

            sender_email = settings["email"]
            sender_password = settings["password"]

            receiver_email = email_entry.get()
            subject = subject_entry.get()
            body = body_text.get("1.0", "end")

            msg = EmailMessage()

            msg["From"] = sender_email
            msg["To"] = receiver_email
            msg["Subject"] = subject

            msg.set_content(body)

            if pdf_path.get():

                with open(pdf_path.get(), "rb") as f:

                    file_data = f.read()

                    msg.add_attachment(
                        file_data,
                        maintype="application",
                        subtype="pdf",
                        filename="KollaSagar_Resume.pdf"
                    )

            with smtplib.SMTP_SSL(
                "smtp.gmail.com",
                465
            ) as smtp:

                smtp.login(
                    sender_email,
                    sender_password
                )

                print("Sending to:", receiver_email)

                smtp.send_message(msg)

                print("Sent Successfully:", receiver_email)

            wb = load_workbook("recruiters.xlsx")
            ws = wb.active

            email_exists = False

            for row in ws.iter_rows(min_row=2):

                excel_email = str(row[1].value).strip()

                if excel_email == receiver_email:

                    email_exists = True

                    result = messagebox.askyesno(
                        "Duplicate Recruiter",
                        "Recruiter already exists.\n\nSend email anyway?"
                    )

                    if result:

                        row[4].value = datetime.now().strftime("%d-%m-%Y")
                        row[5].value = "Yes"
                        wb.save("recruiters.xlsx")
                        
                        
                        

                    return

            if not email_exists:

                ws.append([
                    name_entry.get(),
                    receiver_email,
                    company_entry.get(),
                    datetime.now().strftime("%d-%m-%Y"),
                    datetime.now().strftime("%d-%m-%Y"),
                    "Yes"
                ])

                wb.save("recruiters.xlsx")

            messagebox.showinfo(
                "Success",
                "Email Sent Successfully"
            )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )
    ctk.CTkButton(
        send_window,
        text="SEND EMAIL",
        command=send_email
    ).pack(pady=20)

def view_recruiters():

    view_window = ctk.CTkToplevel(app)
    view_window.title("View Recruiters")
    view_window.geometry("900x500")

    title = ctk.CTkLabel(
        view_window,
        text="Recruiters",
        font=("Arial", 24, "bold")
    )
    title.pack(pady=10)
    search_var = ctk.StringVar()

    search_entry = ctk.CTkEntry(
        view_window,
        width=300,
        textvariable=search_var,
        placeholder_text="Search Name, Email, Company"
    )

    search_entry.pack(pady=10)
    

    

    tree = ttk.Treeview(
        view_window,
        columns=("Name", "Email", "Company", "Date", "Last Sent", "Sent"),
        show="headings"
    )

    tree.heading("Name", text="Name")
    tree.heading("Email", text="Email")
    tree.heading("Company", text="Company")
    tree.heading("Date", text="Date Added")
    tree.heading("Last Sent", text="Last Sent")
    tree.heading("Sent", text="Sent")

    tree.pack(fill="both", expand=True, padx=10, pady=10)
    

    button_frame = ctk.CTkFrame(view_window)
    button_frame.pack(pady=10)
    def delete_recruiter():

        selected = tree.selection()

        if not selected:
            messagebox.showwarning(
                "Warning",
                "Please select a recruiter"
            )
            return

        result = messagebox.askyesno(
            "Delete",
            "Are you sure?"
        )

        if not result:
            return

        item = tree.item(selected[0])

        email = item["values"][1]

        wb = load_workbook("recruiters.xlsx")
        ws = wb.active

        for row in range(2, ws.max_row + 1):

            if str(ws.cell(row, 2).value) == str(email):

                ws.delete_rows(row)
                break

        wb.save("recruiters.xlsx")

        tree.delete(selected[0])

        messagebox.showinfo(
            "Success",
            "Recruiter Deleted"
        )

    
    

    
    def edit_recruiter():

        selected = tree.selection()

        if not selected:
            messagebox.showwarning(
                "Warning",
                "Please select a recruiter"
            )
            return

        item = tree.item(selected[0])

        values = item["values"]

        edit_window = ctk.CTkToplevel(view_window)
        edit_window.title("Edit Recruiter")
        edit_window.geometry("400x350")

        name_entry = ctk.CTkEntry(edit_window, width=250)
        name_entry.pack(pady=10)
        name_entry.insert(0, values[0])

        email_entry = ctk.CTkEntry(edit_window, width=250)
        email_entry.pack(pady=10)
        email_entry.insert(0, values[1])

        company_entry = ctk.CTkEntry(edit_window, width=250)
        company_entry.pack(pady=10)
        company_entry.insert(0, values[2])
        
        ctk.CTkLabel(
            edit_window,
            text="Sent Status"
        ).pack()

        sent_entry = ctk.CTkEntry(
            edit_window,
            width=250
        )
        sent_entry.pack(pady=10)
        sent_entry.insert(0, values[5])

        ctk.CTkLabel(
            edit_window,
            text="Last Sent Date"
        ).pack()

        last_sent_entry = ctk.CTkEntry(
            edit_window,
            width=250
        )
        last_sent_entry.pack(pady=10)
        last_sent_entry.insert(0, values[4])

        def save_changes():

            wb = load_workbook("recruiters.xlsx")
            ws = wb.active

            for row in range(2, ws.max_row + 1):

                if str(ws.cell(row, 2).value).strip().lower() == str(values[1]).strip().lower():

                    ws.cell(row, 1).value = name_entry.get()
                    ws.cell(row, 2).value = email_entry.get()
                    ws.cell(row, 3).value = company_entry.get()
                    ws.cell(row, 5).value = last_sent_entry.get()
                    ws.cell(row, 6).value = sent_entry.get()

                    break

            
            wb.save("recruiters.xlsx")

            tree.item(
                selected[0],
                values=(
                    name_entry.get(),
                    email_entry.get(),
                    company_entry.get(),
                    values[3],
                    last_sent_entry.get(),
                    sent_entry.get()
                )
            )

            messagebox.showinfo(
                "Success",
                "Recruiter Updated"
            )

            edit_window.destroy()

            
        ctk.CTkButton(
            edit_window,
            text="SAVE CHANGES",
            command=save_changes
        ).pack(pady=20)
    
    def load_recruiters(search_text=""):

        for item in tree.get_children():
            tree.delete(item)

        try:

            wb = load_workbook("recruiters.xlsx")
            ws = wb.active

            for row in ws.iter_rows(min_row=2, values_only=True):

                row_text = " ".join(
                    [str(x).lower() for x in row]
                )

                if search_text.strip().lower() in row_text:

                    tree.insert(
                        "",
                        "end",
                        values=row
                    )

        except Exception as e:
            messagebox.showerror(
                "Error",
                str(e)
            )
    ctk.CTkButton(
    button_frame,
        text="SEARCH",
        command=lambda: load_recruiters(
            search_var.get()
        )
    ).pack(side="left", padx=5)

    ctk.CTkButton(
        button_frame,
        text="RESET",
        command=lambda: load_recruiters("")
    ).pack(side="left", padx=5)

    ctk.CTkButton(
        button_frame,
        text="EDIT",
        command=edit_recruiter
    ).pack(side="left", padx=5)

    ctk.CTkButton(
        button_frame,
        text="DELETE",
        command=delete_recruiter
    ).pack(side="left", padx=5)
    
    load_recruiters()
def open_send_all():

    send_all_window = ctk.CTkToplevel(app)
    send_all_window.title("Send All Recruiters")
    send_all_window.geometry("700x700")

    ctk.CTkLabel(
        send_all_window,
        text="SEND ALL RECRUITERS",
        font=("Arial", 24, "bold")
    ).pack(pady=10)

    subject_entry = ctk.CTkEntry(
        send_all_window,
        width=500,
        placeholder_text="Email Subject"
    )
    subject_entry.pack(pady=10)

    body_text = ctk.CTkTextbox(
        send_all_window,
        width=500,
        height=250
    )
    body_text.pack(pady=10)

    pdf_path = ctk.StringVar()
    
    

    def choose_pdf():

        file = filedialog.askopenfilename(
            filetypes=[("PDF Files", "*.pdf")]
        )

        if file:
            pdf_path.set(file)

    ctk.CTkButton(
        send_all_window,
        text="Choose Resume PDF",
        command=choose_pdf
    ).pack(pady=10)

    ctk.CTkLabel(
        send_all_window,
        textvariable=pdf_path
    ).pack()         
    def send_all_emails():

        try:

            with open("settings.json", "r") as f:
                settings = json.load(f)

            sender_email = settings["email"]
            sender_password = settings["password"]

            wb = load_workbook("recruiters.xlsx")
            ws = wb.active

            sent_count = 0

            for row in range(2, ws.max_row + 1):

                recruiter_email = ws.cell(row, 2).value
                sent_status = str(ws.cell(row, 6).value).strip().lower()

                print(recruiter_email, sent_status)

                if sent_status in ["no", "n"]:

                    msg = EmailMessage()

                    msg["From"] = sender_email
                    msg["To"] = recruiter_email
                    msg["Subject"] = subject_entry.get()

                    msg.set_content(
                        body_text.get("1.0", "end")
                    )

                    if pdf_path.get():

                        with open(pdf_path.get(), "rb") as f:

                            file_data = f.read()

                            msg.add_attachment(
                                file_data,
                                maintype="application",
                                subtype="pdf",
                                filename="KollaSagar_Resume.pdf"
                            )

                    print("Sending to:", recruiter_email)

                    with smtplib.SMTP_SSL(
                        "smtp.gmail.com",
                        465
                    ) as smtp:

                        smtp.login(
                            sender_email,
                            sender_password
                        )

                        smtp.send_message(msg)

                    print("Sent Successfully:", recruiter_email)

                    ws.cell(row, 5).value = datetime.now().strftime("%d-%m-%Y")
                    ws.cell(row, 6).value = "Yes"

                    sent_count += 1

            wb.save("recruiters.xlsx")

            messagebox.showinfo(
                "Success",
                f"{sent_count} Emails Sent Successfully"
            )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )


    ctk.CTkButton(
        send_all_window,
        text="SEND TO ALL",
        command=send_all_emails
    ).pack(pady=20)

        
# ---------------- MAIN APP ---------------- #

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

app = ctk.CTk()

app.title("Recruiter Mail Sender")
app.geometry("800x500")

ctk.CTkLabel(
    app,
    text="Recruiter Mail Sender",
    font=("Arial", 30, "bold")
).pack(pady=30)

ctk.CTkButton(
    app,
    text="SEND ONE",
    width=250,
    height=50,
    command=open_send_one
).pack(pady=10)

ctk.CTkButton(
    app,
    text="SEND ALL",
    width=250,
    height=50,
    command=open_send_all
).pack(pady=10)

ctk.CTkButton(
    app,
    text="VIEW RECRUITERS",
    width=250,
    height=50,
    command=view_recruiters
).pack(pady=10)

ctk.CTkButton(
    app,
    text="SETTINGS",
    width=250,
    height=50,
    command=open_settings
).pack(pady=10)

app.mainloop()