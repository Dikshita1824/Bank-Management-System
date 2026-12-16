import os
from datetime import date
import openpyxl as op

FILENAME = "Bank.xlsx"
WB_Main = None


def setupWorkbook():
    global WB_Main

    if os.path.exists(FILENAME):
        WB_Main = op.load_workbook(FILENAME)

    else:
        wb = op.Workbook()

        ws = wb.active
        ws.title = "Accounts"

        ws.append([
            "ACCOUNT_NO", "CUSTOMER_NAME", "AGE",
            "CITY", "PHONE_NO", "ACCOUNT_TYPE", "BALANCE"
        ])

        rec = wb.create_sheet("RECORD_INFO")
        rec.append(["LAST_ACCOUNT_NO"])
        rec.append([1000])

        txn = wb.create_sheet("Transactions")
        txn.append([
            "TRANSACTION_ID", "ACCOUNT_NO",
            "TYPE", "AMOUNT", "DATE", "DESCRIPTION"
        ])

        wb.save(FILENAME)
        WB_Main = op.load_workbook(FILENAME)


def findAccountRow(account_no):
    ws = WB_Main["Accounts"]

    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 1).value).upper() == account_no.upper():
            return r

    return None


def addTransaction(account_no, kind, amount, description):
    ws = WB_Main["Transactions"]

    ws.append([
        "TXN" + str(ws.max_row + 1000),
        account_no,
        kind,
        round(float(amount), 2),
        date.today().isoformat(),
        description
    ])



def updateOldTransactions():

    ws = WB_Main["Transactions"]

    for r in range(2, ws.max_row + 1):

        description = str(
            ws.cell(r, 6).value or ""
        ).strip().lower()

        if description == "demo withdrawal":
            ws.cell(r, 6).value = "Money Withdrawn"

        elif description == "demo deposit":
            ws.cell(r, 6).value = "Money Deposited"

    WB_Main.save(FILENAME)


def addAccountModule():

    print("\n--- Open New Account ---")

    name = input("Customer Name: ").strip()

    if not name:
        print("Name cannot be empty.")
        return

    try:
        age = int(input("Age: "))
        balance = float(input("Opening Balance: "))

        if age <= 0 or balance < 0:
            print("Enter a valid age and non-negative balance.")
            return

    except ValueError:
        print("Please enter valid numeric values.")
        return

    city = input("City: ").strip()
    phone = input("Phone Number: ").strip()

    kind = input("Account Type (Savings/Current): ").strip().title()

    if kind not in ("Savings", "Current"):
        print("Account type must be Savings or Current.")
        return

    rec = WB_Main["RECORD_INFO"]

    number = int(rec.cell(2, 1).value or 1000) + 1

    account_no = "ACC" + str(number)

    WB_Main["Accounts"].append([
        account_no, name, age, city, phone, kind, balance
    ])

    rec.cell(2, 1).value = number

    addTransaction(
        account_no, "OPENING", balance, "Opening balance"
    )

    WB_Main.save(FILENAME)

    print("Account created. Account Number:", account_no)


def displayAccountsModule():

    ws = WB_Main["Accounts"]

    print("\nDisplay All Accounts Module")

    print(
        f"{'ACCOUNT NO':<14}"
        f"{'CUSTOMER NAME':<22}"
        f"{'AGE':<6}"
        f"{'CITY':<15}"
        f"{'PHONE NO':<16}"
        f"{'TYPE':<12}"
        f"{'BALANCE':<12}"
    )

    print("-" * 97)

    found = False

    for r in range(2, ws.max_row + 1):

        v = [ws.cell(r, c).value for c in range(1, 8)]

        print(
            f"{str(v[0]):<14}"
            f"{str(v[1]):<22}"
            f"{str(v[2]):<6}"
            f"{str(v[3]):<15}"
            f"{str(v[4]):<16}"
            f"{str(v[5]):<12}"
            f"{float(v[6]):<12.2f}"
        )

        found = True

    if not found:
        print("No account records.")


def searchAccountModule():

    print("\nSearch Account Module")

    key = input(
        "Enter Account Number or Customer Name: "
    ).strip().lower()

    ws = WB_Main["Accounts"]

    found = False

    print(
        f"{'ACCOUNT NO':<14}"
        f"{'CUSTOMER NAME':<22}"
        f"{'AGE':<6}"
        f"{'CITY':<15}"
        f"{'PHONE NO':<16}"
        f"{'TYPE':<12}"
        f"{'BALANCE':<12}"
    )

    print("-" * 97)

    for r in range(2, ws.max_row + 1):

        acc = str(ws.cell(r, 1).value or "").lower()
        name = str(ws.cell(r, 2).value or "").lower()

        if key == acc or key in name:

            v = [ws.cell(r, c).value for c in range(1, 8)]

            print(
                f"{str(v[0]):<14}"
                f"{str(v[1]):<22}"
                f"{str(v[2]):<6}"
                f"{str(v[3]):<15}"
                f"{str(v[4]):<16}"
                f"{str(v[5]):<12}"
                f"{float(v[6]):<12.2f}"
            )

            found = True

    if not found:
        print("Account not found.")


def updateAccountModule():

    acc = input("Enter Account Number: ").strip().upper()

    r = findAccountRow(acc)

    if r is None:
        print("Account not found.")
        return

    print("1. Name")
    print("2. Age")
    print("3. City")
    print("4. Phone")
    print("5. Account Type")

    choice = input("Select detail to update: ").strip()

    ws = WB_Main["Accounts"]

    if choice in ("1", "3", "4"):

        col = {"1": 2, "3": 4, "4": 5}[choice]

        ws.cell(r, col).value = input("Enter new value: ").strip()

    elif choice == "2":

        try:
            age = int(input("Enter new age: "))

            if age <= 0:
                print("Age must be positive.")
                return

            ws.cell(r, 3).value = age

        except ValueError:
            print("Invalid age.")
            return

    elif choice == "5":

        kind = input("Savings or Current: ").strip().title()

        if kind not in ("Savings", "Current"):
            print("Invalid account type.")
            return

        ws.cell(r, 6).value = kind

    else:
        print("Invalid choice.")
        return

    WB_Main.save(FILENAME)

    print("Customer details updated.")


def depositModule():

    acc = input("Account Number: ").strip().upper()

    r = findAccountRow(acc)

    if r is None:
        print("Account not found.")
        return

    try:
        amount = float(input("Deposit Amount: "))

        if amount <= 0:
            raise ValueError

    except ValueError:
        print("Enter a valid amount greater than zero.")
        return

    ws = WB_Main["Accounts"]

    ws.cell(r, 7).value = round(
        float(ws.cell(r, 7).value) + amount, 2
    )

    addTransaction(
        acc, "DEPOSIT", amount, "Money Deposited"
    )

    WB_Main.save(FILENAME)

    print(
        "Deposit recorded. New Balance:",
        ws.cell(r, 7).value
    )


def withdrawModule():

    acc = input("Account Number: ").strip().upper()

    r = findAccountRow(acc)

    if r is None:
        print("Account not found.")
        return

    ws = WB_Main["Accounts"]

    balance = float(ws.cell(r, 7).value)

    try:
        amount = float(input("Withdrawal Amount: "))

        if amount <= 0 or amount > balance:
            print("Enter a valid amount within the available balance.")
            return

    except ValueError:
        print("Enter a valid amount.")
        return

    ws.cell(r, 7).value = round(balance - amount, 2)

    addTransaction(
        acc, "WITHDRAW", amount, "Money Withdrawn"
    )

    WB_Main.save(FILENAME)

    print(
        "Withdrawal recorded. New Balance:",
        ws.cell(r, 7).value
    )


def balanceEnquiryModule():

    acc = input("Account Number: ").strip().upper()

    r = findAccountRow(acc)

    if r is None:
        print("Account not found.")

    else:
        ws = WB_Main["Accounts"]

        print("Customer:", ws.cell(r, 2).value)
        print("Account:", acc)

        print(
            "Account Balance:",
            round(float(ws.cell(r, 7).value), 2)
        )


def transactionHistoryModule():

    acc = input("Account Number: ").strip().upper()

    if findAccountRow(acc) is None:
        print("Account not found.")
        return

    ws = WB_Main["Transactions"]

    found = False

    print("\nTransaction History Module")

    print(
        f"{'TXN ID':<14}"
        f"{'TYPE':<12}"
        f"{'AMOUNT':<12}"
        f"{'DATE':<14}"
        f"{'DESCRIPTION'}"
    )

    print("-" * 75)

    for r in range(2, ws.max_row + 1):

        if str(ws.cell(r, 2).value).upper() == acc:

            print(
                f"{str(ws.cell(r, 1).value):<14}"
                f"{str(ws.cell(r, 3).value):<12}"
                f"{float(ws.cell(r, 4).value):<12.2f}"
                f"{str(ws.cell(r, 5).value):<14}"
                f"{ws.cell(r, 6).value}"
            )

            found = True

    if not found:
        print("No transactions found.")


def closeAccountModule():

    acc = input("Account Number to close: ").strip().upper()

    r = findAccountRow(acc)

    if r is None:
        print("Account not found.")
        return

    ws = WB_Main["Accounts"]

    if float(ws.cell(r, 7).value) != 0:
        print("Account can be closed only when balance is zero.")
        return

    if input("Confirm close? (y/n): ").strip().lower() == "y":

        ws.delete_rows(r)

        WB_Main.save(FILENAME)

        print("Account closed.")


def MainModule():

    while True:

        os.system("cls" if os.name == "nt" else "clear")

        print("========== BANK MANAGEMENT SYSTEM ==========")

        print("1. Open New Account")
        print("2. Display All Accounts")
        print("3. Search Account")
        print("4. Update Customer Details")
        print("5. Deposit Money")
        print("6. Withdraw Money")
        print("7. Balance Enquiry")
        print("8. Transaction History")
        print("9. Close Account")
        print("0. Exit")

        choice = input("Choose an option: ").strip()

        actions = {
            "1": addAccountModule,
            "2": displayAccountsModule,
            "3": searchAccountModule,
            "4": updateAccountModule,
            "5": depositModule,
            "6": withdrawModule,
            "7": balanceEnquiryModule,
            "8": transactionHistoryModule,
            "9": closeAccountModule
        }

        if choice == "0":

            print("Thank you for using Bank Management System.")
            break

        action = actions.get(choice)

        if action:
            action()

        else:
            print("Invalid choice.")

        input("\nPress Enter to return to the main menu...")


if __name__ == "__main__":

    setupWorkbook()

    updateOldTransactions()

    MainModule()