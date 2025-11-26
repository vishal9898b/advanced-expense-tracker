import json
import os
from datetime import datetime, date
try:
    from openpyxl import Workbook  
except ImportError:
    Workbook = None  

DATA_FILE = "advanced_expenses.json"


def load_data():
    """Load data from JSON file or create default structure."""
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, "r") as f:
                data = json.load(f)
        except:
            print("Error reading data file. Starting with empty data.")
            data = create_empty_data()
    else:
        data = create_empty_data()
    return data


def create_empty_data():
    """Return empty data structure."""
    return {
        "categories": ["Groceries", "Transportation", "Utilities", "Entertainment", "Others"],
        "expenses": []  
    }


def save_data(data):
    """Save data into JSON file."""
    try:
        with open(DATA_FILE, "w") as f:
            json.dump(data, f, indent=4)
    except:
        print("Error saving data file.")


def input_float(msg):
    """Ask user for a number until valid."""
    while True:
        value = input(msg)
        try:
            value = float(value)
            if value <= 0:
                print("Amount must be greater than 0.")
            else:
                return value
        except:
            print("Please enter a valid number.")


def input_date(msg, allow_empty=False, default=None):
    """
    Ask user for date in YYYY-MM-DD format.
    If allow_empty=True and user presses Enter, return default.
    """
    while True:
        text = input(msg)
        if allow_empty and text.strip() == "":
            return default
        try:
            d = datetime.strptime(text.strip(), "%Y-%m-%d").date()
            return d
        except:
            print("Invalid date format. Use YYYY-MM-DD.")


def choose_category(data):
    """Let user choose existing category or add new one."""
    while True:
        print("\nCategories:")
        for i, cat in enumerate(data["categories"], start=1):
            print(f"{i}. {cat}")
        print(f"{len(data['categories']) + 1}. Add new category")

        choice = input("Choose category number: ")

        try:
            choice = int(choice)
            if 1 <= choice <= len(data["categories"]):
                return data["categories"][choice - 1]
            elif choice == len(data["categories"]) + 1:
                new_cat = input("Enter new category name: ").strip()
                if new_cat == "":
                    print("Category name cannot be empty.")
                elif new_cat in data["categories"]:
                    print("This category already exists.")
                    return new_cat
                else:
                    data["categories"].append(new_cat)
                    print(f"Category '{new_cat}' added.")
                    return new_cat
            else:
                print("Invalid option.")
        except:
            print("Please enter a number.")


def add_expense(data):
    print("\n--- Add New Expense ---")
    today = date.today()
    exp_date = input_date(
        f"Enter date (YYYY-MM-DD) or press Enter for today ({today}): ",
        allow_empty=True,
        default=today
    )
    amount = input_float("Enter amount spent: ")
    desc = input("Enter description: ").strip()
    if desc == "":
        desc = "No description"

    category = choose_category(data)

    expense = {
        "date": exp_date.strftime("%Y-%m-%d"),
        "amount": amount,
        "desc": desc,
        "category": category
    }

    data["expenses"].append(expense)
    save_data(data)
    print("Expense added successfully!\n")


def list_expenses(data):
    """Print all expenses with index number."""
    print("\n--- All Expenses ---")
    if not data["expenses"]:
        print("No expenses found.")
        return

    for i, e in enumerate(data["expenses"], start=1):
        print(f"{i}. {e['date']} | {e['category']} | {e['amount']} | {e['desc']}")
    print()


def select_expense_index(data, action_name="select"):
    """Ask user to choose an expense by number."""
    if not data["expenses"]:
        print("No expenses to " + action_name + ".")
        return None

    list_expenses(data)
    choice = input(f"Enter expense number to {action_name}: ")
    try:
        idx = int(choice)
        if 1 <= idx <= len(data["expenses"]):
            return idx - 1  # list index
        else:
            print("Invalid number.")
            return None
    except:
        print("Please enter a valid number.")
        return None


def edit_expense(data):
    print("\n--- Edit Expense ---")
    idx = select_expense_index(data, "edit")
    if idx is None:
        return

    exp = data["expenses"][idx]
    print(f"Current: {exp['date']} | {exp['category']} | {exp['amount']} | {exp['desc']}")

    new_date = input("New date (YYYY-MM-DD) or Enter to keep same: ").strip()
    if new_date != "":
        try:
            d = datetime.strptime(new_date, "%Y-%m-%d").date()
            exp["date"] = d.strftime("%Y-%m-%d")
        except:
            print("Invalid date. Keeping old date.")

    new_amount = input("New amount or Enter to keep same: ").strip()
    if new_amount != "":
        try:
            val = float(new_amount)
            if val > 0:
                exp["amount"] = val
            else:
                print("Amount must be greater than 0. Keeping old amount.")
        except:
            print("Invalid amount. Keeping old amount.")

    new_desc = input("New description or Enter to keep same: ").strip()
    if new_desc != "":
        exp["desc"] = new_desc

    change_cat = input("Change category? (y/n): ").strip().lower()
    if change_cat == "y":
        exp["category"] = choose_category(data)

    save_data(data)
    print("Expense updated successfully!\n")


def delete_expense(data):
    print("\n--- Delete Expense ---")
    idx = select_expense_index(data, "delete")
    if idx is None:
        return

    exp = data["expenses"][idx]
    print(f"Deleting: {exp['date']} | {exp['category']} | {exp['amount']} | {exp['desc']}")
    confirm = input("Are you sure? (y/n): ").strip().lower()
    if confirm == "y":
        data["expenses"].pop(idx)
        save_data(data)
        print("Expense deleted.\n")
    else:
        print("Delete cancelled.\n")


def add_category_only(data):
    print("\n--- Add New Category ---")
    new_cat = input("Enter new category name: ").strip()
    if new_cat == "":
        print("Category name cannot be empty.")
        return
    if new_cat in data["categories"]:
        print("Category already exists.")
        return
    data["categories"].append(new_cat)
    save_data(data)
    print("Category added.\n")


def show_summary(data):
    print("\n--- Expense Summary & Analysis ---")
    if not data["expenses"]:
        print("No expenses to show.")
        return

    total = 0
    by_cat = {}
    dates = set()
    highest = None
    lowest = None

    for e in data["expenses"]:
        amt = e["amount"]
        total += amt

        cat = e["category"]
        by_cat[cat] = by_cat.get(cat, 0) + amt

        dates.add(e["date"])

        if highest is None or amt > highest["amount"]:
            highest = e
        if lowest is None or amt < lowest["amount"]:
            lowest = e

    num_days = len(dates)
    if num_days == 0:
        avg_daily = avg_weekly = avg_monthly = 0
    else:
        avg_daily = total / num_days
        avg_weekly = avg_daily * 7
        avg_monthly = avg_daily * 30  

    print(f"\nTotal spending: {total:.2f}")
    print("\nSpending by category:")
    for cat, amt in by_cat.items():
        print(f"- {cat}: {amt:.2f}")

    print("\nAverage expenses (approx):")
    print(f"- Daily average:   {avg_daily:.2f}")
    print(f"- Weekly average:  {avg_weekly:.2f}")
    print(f"- Monthly average: {avg_monthly:.2f}")

    print("\nHighest expense:")
    if highest:
        print(f"{highest['date']} | {highest['category']} | {highest['amount']} | {highest['desc']}")

    print("\nLowest expense:")
    if lowest:
        print(f"{lowest['date']} | {lowest['category']} | {lowest['amount']} | {lowest['desc']}")
    print()


def search_expenses(data):
    print("\n--- Search Expenses ---")
    if not data["expenses"]:
        print("No expenses to search.")
        return

    print("1. Search by keyword in description")
    print("2. Search by exact date (YYYY-MM-DD)")
    choice = input("Choose option: ").strip()

    results = []

    if choice == "1":
        key = input("Enter keyword: ").strip().lower()
        for e in data["expenses"]:
            if key in e["desc"].lower():
                results.append(e)
    elif choice == "2":
        d = input("Enter date (YYYY-MM-DD): ").strip()
        for e in data["expenses"]:
            if e["date"] == d:
                results.append(e)
    else:
        print("Invalid choice.")
        return

    if not results:
        print("No matching expenses found.\n")
        return

    print("\nSearch Results:")
    for e in results:
        print(f"{e['date']} | {e['category']} | {e['amount']} | {e['desc']}")
    print()


def export_to_excel(data):
    print("\n--- Export to Excel ---")
    if not data["expenses"]:
        print("No expenses to export.")
        return

    if Workbook is None:
        print("openpyxl is not installed.")
        print("Install it using: pip install openpyxl")
        return

    filename = input("Enter Excel filename (without extension): ").strip()
    if filename == "":
        filename = "expenses_export"
    filename = filename + ".xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Expenses"

    ws.append(["Date", "Description", "Amount", "Category"])

    for e in data["expenses"]:
        ws.append([e["date"], e["desc"], e["amount"], e["category"]])

    try:
        wb.save(filename)
        print(f"Expenses exported to '{filename}' successfully!\n")
    except:
        print("Error saving Excel file.\n")

def print_menu():
    print("""
        ADVANCED EXPENSE TRACKER
1. Add new expense
2. Edit an expense
3. Delete an expense
4. View all expenses
5. View summary & analysis
6. Add new category
7. Search expenses
8. Export to Excel (.xlsx)
0. Exit
""")


def main():
    data = load_data()

    while True:
        print_menu()
        choice = input("Enter your choice: ").strip()

        if choice == "1":
            add_expense(data)
        elif choice == "2":
            edit_expense(data)
        elif choice == "3":
            delete_expense(data)
        elif choice == "4":
            list_expenses(data)
        elif choice == "5":
            show_summary(data)
        elif choice == "6":
            add_category_only(data)
        elif choice == "7":
            search_expenses(data)
        elif choice == "8":
            export_to_excel(data)
        elif choice == "0":
            print("Exiting... Goodbye!")
            save_data(data)
            break
        else:
            print("Invalid choice. Please try again.\n")


if __name__ == "__main__":
    main()
