# ==============  21/10/24 ================


import pandas  as pd
import os

class BankAccount:
    def __init__(self, owner, balance, account_type="savings"):
        self.owner = owner
        self.__balance = balance  # Private attribute
        self.account_type = account_type
        self.transaction_history = []

    def deposit(self, amount):
        self.__balance += amount
        self.transaction_history.append(f"Deposited {amount}")
        print(f"Deposited {amount}. New balance: {self.__balance}")
        self.save_to_excel()

    def withdraw(self, amount):
        if amount > self.__balance:
            print("Insufficient funds")
        else:
            self.__balance = amount
            self.transaction_history.append(f"Withdrew {amount}")
            print(f"Withdrew {amount}. New balance: {self.__balance}")
            self.save_to_excel()

    def save_to_excel(self):
        # Check if file exists, if it does read the existing data
        if os.path.exists("bank_data.xlsx"):
            existing_df = pd.read_excel("bank_data.xlsx")
            new_data = pd.DataFrame({
                "Owner": [self.owner],
                "Balance": [self.__balance],
                "Account Type": [self.account_type],
                "Transaction History": [", ".join(self.transaction_history)]
            })
            combined_df = pd.concat([existing_df, new_data], ignore_index=True)
            combined_df.to_excel("bank_data.xlsx", index=False)
        else:
            # If file does not exist, create a new one
            data = {
                "Owner": [self.owner],
                "Balance": [self.__balance],
                "Account Type": [self.account_type],
                "Transaction History": [", ".join(self.transaction_history)]
            }
            df = pd.DataFrame(data)
            df.to_excel("bank_data.xlsx", index=False)

    def load_from_excel(self, owner_name):
        try:
            df = pd.read_excel("bank_data.xlsx")
            account_data = df[df["Owner"] == owner_name]
            if not account_data.empty:
                self.owner = account_data["Owner"].values[0]
                self.__balance = account_data["Balance"].values[0]
                self.account_type = account_data["Account Type"].values[0]
                self.transaction_history = account_data["Transaction History"].values[0].split(", ")
                print(f"Loaded account for {self.owner}. Balance: {self.__balance}")
            else:
                print(f"No account found for {owner_name}")
        except FileNotFoundError:
            print("No database file found.")

# Create a new account and save to Excel
account = BankAccount("John", 1000)
account.deposit(800)
account.withdraw(500)
account.load_from_excel('John')


acc2 = BankAccount('huzefa',900)
acc2.deposit(200)
acc2.load_from_excel('huzefa')


# acc3 = BankAccount('huzefa bagwan',900)
# acc3.deposit(200)
# acc3.load_from_excel('huzefa bagwan')