import random
import sqlite3
import smtplib
from email.message import EmailMessage
from datetime import datetime
from openpyxl import Workbook, load_workbook
from zipfile import BadZipFile
import os


# =========================
# DATABASE CONNECTION
# =========================
# =========================

connection = sqlite3.connect("support.db")
cursor = connection.cursor()

cursor.execute('''
CREATE TABLE IF NOT EXISTS tickets (
    ticket_id INTEGER,
    employee_name TEXT,
    issue_type TEXT,
    status TEXT,
    created_date TEXT
)
''')

connection.commit()


# =========================
# EXCEL FILE SETUP
# =========================

EXCEL_FILE = "tickets.xlsx"


def ensure_excel_file():
    if os.path.exists(EXCEL_FILE):
        try:
            workbook = load_workbook(EXCEL_FILE)
            workbook.close()
            return
        except BadZipFile:
            backup_file = EXCEL_FILE + ".invalid.bak"
            os.replace(EXCEL_FILE, backup_file)
            print(f"Invalid Excel file detected. Renamed existing file to {backup_file}.")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Support Tickets"
    sheet.append([
        "Ticket ID",
        "Employee Name",
        "Issue Type",
        "Status",
        "Created Date"
    ])
    workbook.save(EXCEL_FILE)


ensure_excel_file()


# =========================
# GENERATE TICKET ID
# =========================


def generate_ticket_id():
    return random.randint(1000, 9999)


# =========================
# SEND EMAIL
# =========================

def send_email(ticket_id, employee_name, issue_type):

    sender_email = "YOUR_GMAIL@gmail.com"
    app_password = "YOUR_APP_PASSWORD"

    receiver_email = "YOUR_GMAIL@gmail.com"

    subject = f"New Support Ticket - {ticket_id}"

    body = f'''
New IT Support Ticket Generated

Ticket ID: {ticket_id}
Employee Name: {employee_name}
Issue Type: {issue_type}
Status: Open
'''


    message = EmailMessage()

    message["From"] = sender_email
    message["To"] = receiver_email
    message["Subject"] = subject

    message.set_content(body)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(sender_email, app_password)
            smtp.send_message(message)

        print("Email notification sent successfully")

    except Exception as error:
        print("Unable to send email")
        print(error)


# =========================
# SAVE TO DATABASE
# =========================


def save_to_database(ticket_id, employee_name, issue_type):

    created_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    cursor.execute('''
    INSERT INTO tickets VALUES (?, ?, ?, ?, ?)
    ''', (
        ticket_id,
        employee_name,
        issue_type,
        "Open",
        created_date
    ))

    connection.commit()


# =========================
# SAVE TO EXCEL
# =========================


def save_to_excel(ticket_id, employee_name, issue_type):

    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active

    created_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    sheet.append([
        ticket_id,
        employee_name,
        issue_type,
        "Open",
        created_date
    ])

    workbook.save(EXCEL_FILE)



# =========================
# CREATE TICKET
# =========================


def create_ticket(employee_name, issue_type):

    ticket_id = generate_ticket_id()

    save_to_database(ticket_id, employee_name, issue_type)

    save_to_excel(ticket_id, employee_name, issue_type)

    send_email(ticket_id, employee_name, issue_type)

    print("================================")
    print(" SUPPORT TICKET GENERATED")
    print("================================")
    print(f"Ticket ID     : {ticket_id}") 
    print(f"Employee Name : {employee_name}")
    print(f"Issue Type    : {issue_type}")
    print("Status        : Open")
    print("Ticket stored in Excel successfully")


# =========================
# WIFI ISSUE
# =========================


def wifi_issue(employee_name):

    print("WiFi Troubleshooting Steps")
    print("1. Restart router")
    print("2. Turn WiFi OFF and ON")
    print("3. Forget network and reconnect")
    print("4. Restart system")

    solved = input("Issue resolved? (yes/no): ").lower()

    if solved == "yes":
        print("Issue resolved successfully")
    
    else:
        create_ticket(employee_name, "WiFi Issue")   



# =========================
# PASSWORD RESET
# =========================


def password_reset(employee_name):

    print("Password Reset Steps")
    print("1. Open login page")
    print("2. Click forgot password")
    print("3. Verify OTP")
    print("4. Create new password")

    solved = input("Issue resolved? (yes/no): ").lower()

    if solved == "yes":
        print("Password reset successful")

    else:
        create_ticket(employee_name, "Password Reset")


# =========================
# VIEW TICKETS
# =========================


def view_tickets():

    print("========== ALL SUPPORT TICKETS ==========")

    cursor.execute("SELECT * FROM tickets")

    records = cursor.fetchall()

    for record in records:
        print(record)


# =========================
# MAIN MENU
# =========================


def chatbot_menu():

    print("====================================")
    print("      IT SUPPORT CHATBOT")
    print("====================================")

    employee_name = input("Enter Employee Name: ")

    while True:

        print("1. WiFi Issue")
        print("2. Password Reset")
        print("3. View Tickets")
        print("4. Exit")

        choice = input("Enter your choice: ")

        if choice == "1":
            wifi_issue(employee_name)

        elif choice == "2":
            password_reset(employee_name)

        elif choice == "3":
            view_tickets()

        elif choice == "4":
            print("Closing application")
            break

        else:
            print("Invalid choice")


# =========================
# START APPLICATION
# =========================

chatbot_menu()
connection.close()            