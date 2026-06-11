import requests
import sqlite3
from openpyxl import Workbook
from collections import Counter

# DATABASE FUNCTIONS

def create_database():
    try:
        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("""
        CREATE TABLE IF NOT EXISTS Users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            email TEXT,
            city TEXT,
            company TEXT
        )
        """)

        conn.commit()
        conn.close()

    except sqlite3.Error as e:
        print("Database Error:", e)

# API FUNCTIONS

def fetch_api_data():
    try:
        url = "https://jsonplaceholder.typicode.com/users"

        response = requests.get(url, timeout=10)

        if response.status_code == 200:
            data = response.json()

            if not data:
                print("API returned empty data.")
                return []

            return data

        else:
            print("API Error:", response.status_code)
            return []

    except requests.exceptions.RequestException as e:
        print("API Connection Error:", e)
        return []


def insert_users(users):
    try:
        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("DELETE FROM Users")

        for user in users:

            name = user["name"]
            email = user["email"]
            city = user["address"]["city"]
            company = user["company"]["name"]

            cursor.execute("""
            INSERT INTO Users(name,email,city,company)
            VALUES(?,?,?,?)
            """, (name, email, city, company))

        conn.commit()
        conn.close()

        print("Users loaded successfully.")

    except sqlite3.Error as e:
        print("Database Error:", e)

# VIEW USERS

def view_users():
    try:
        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("SELECT * FROM Users")

        records = cursor.fetchall()

        if not records:
            print("No records found.")
        else:
            print("\n--- USERS ---")
            for row in records:
                print(row)

        conn.close()

    except sqlite3.Error as e:
        print("Database Error:", e)

# SEARCH USER

def search_user():
    try:
        name = input("Enter Name: ")

        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("""
        SELECT * FROM Users
        WHERE name LIKE ?
        """, ('%' + name + '%',))

        records = cursor.fetchall()

        if records:
            for row in records:
                print(row)
        else:
            print("User not found.")

        conn.close()

    except sqlite3.Error as e:
        print("Database Error:", e)

# UPDATE EMAIL

def update_user():
    try:
        name = input("Enter Name: ")

        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("""
        SELECT * FROM Users
        WHERE name LIKE ?
        """, ('%' + name + '%',))

        user = cursor.fetchone()

        if user:

            new_email = input("Enter New Email: ")

            cursor.execute("""
            UPDATE Users
            SET email = ?
            WHERE id = ?
            """, (new_email, user[0]))

            conn.commit()

            print("Email Updated Successfully.")

        else:
            print("User not found.")

        conn.close()

    except sqlite3.Error as e:
        print("Database Error:", e)

# DELETE USER

def delete_user():
    try:
        name = input("Enter Name: ")

        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("""
        DELETE FROM Users
        WHERE name LIKE ?
        """, ('%' + name + '%',))

        conn.commit()

        if cursor.rowcount > 0:
            print("User Deleted Successfully.")
        else:
            print("User not found.")

        conn.close()

    except sqlite3.Error as e:
        print("Database Error:", e)

# COUNT USERS BY CITY

def count_users_by_city():
    try:
        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("SELECT city FROM Users")

        cities = cursor.fetchall()

        conn.close()

        city_dict = {}

        for city in cities:
            city_name = city[0]

            if city_name in city_dict:
                city_dict[city_name] += 1
            else:
                city_dict[city_name] = 1

        print("\nUsers Per City")

        for city, count in city_dict.items():
            print(f"{city} : {count}")

    except sqlite3.Error as e:
        print("Database Error:", e)

# EXPORT TO EXCEL

def export_to_excel():
    try:
        conn = sqlite3.connect("users.db")
        cursor = conn.cursor()

        cursor.execute("""
        SELECT name,email,city,company
        FROM Users
        """)

        records = cursor.fetchall()

        cursor.execute("SELECT city FROM Users")
        cities = [row[0] for row in cursor.fetchall()]

        conn.close()

        wb = Workbook()

        # Sheet 1
        ws1 = wb.active
        ws1.title = "All Users"

        ws1.append(["Name", "Email", "City", "Company"])

        for row in records:
            ws1.append(row)

        # Sheet 2
        ws2 = wb.create_sheet("Summary")

        total_users = len(records)
        total_cities = len(set(cities))

        city_counter = Counter(cities)

        most_common_city = "N/A"

        if city_counter:
            most_common_city = city_counter.most_common(1)[0][0]

        ws2.append(["Total Users", total_users])
        ws2.append(["Total Cities", total_cities])
        ws2.append(["Most Common City", most_common_city])

        wb.save("users_report.xlsx")

        print("Excel file exported successfully.")

    except Exception as e:
        print("Excel Export Error:", e)

# MENU

def main():

    create_database()

    while True:

        print("\n===== USER DATABASE MANAGER =====")
        print("1. Load Users From API")
        print("2. View All Users")
        print("3. Search User By Name")
        print("4. Update User Email")
        print("5. Delete User")
        print("6. Count Users Per City")
        print("7. Export Database To Excel")
        print("8. Exit")

        try:
            choice = int(input("Enter Choice: "))

            if choice == 1:
                users = fetch_api_data()

                if users:
                    insert_users(users)

            elif choice == 2:
                view_users()

            elif choice == 3:
                search_user()

            elif choice == 4:
                update_user()

            elif choice == 5:
                delete_user()

            elif choice == 6:
                count_users_by_city()

            elif choice == 7:
                export_to_excel()

            elif choice == 8:
                print("Thank You")
                break

            else:
                print("Invalid Choice.")

        except ValueError:
            print("Please enter a valid number.")

# START PROGRAM

main()