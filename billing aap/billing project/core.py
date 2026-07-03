import json
import os
import random
from datetime import datetime

def normalize_phone(phone):
    if not phone:
        return ''
    return ''.join(ch for ch in str(phone) if ch.isdigit())


def load_json(path):
    if os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return []
    return []


def save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True) if os.path.dirname(path) else None
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=4, ensure_ascii=False)


def get_account_by_name(name):
    accounts = load_json('accounts.json')
    for acc in accounts:
        if acc.get('name','').strip().lower() == name.strip().lower():
            return acc
    return None


def update_account_after_payment(customer_name, phone, amount):
    accounts_file = 'accounts.json'
    accounts = load_json(accounts_file)
    updated_acc = None
    for account in accounts:
        if account.get('name','').strip().lower() == customer_name.strip().lower() or (phone and normalize_phone(account.get('phone','')) == normalize_phone(phone)):
            # Update total_paid
            account['total_paid'] = float(account.get('total_paid', 0) or 0) + float(amount)
            # Recompute remaining and advance based on canonical formula:
            # remaining = max(0, total_bill - total_paid)
            # if total_paid > total_bill, record advance separately
            total_bill = float(account.get('total_bill', 0) or 0)
            total_paid = float(account.get('total_paid', 0) or 0)
            remaining = total_bill - total_paid
            if remaining <= 0:
                # Customer has paid in full or in advance
                account['balance'] = 0.0
                # store advance explicitly (non-negative)
                account['advance'] = float(abs(remaining))
            else:
                account['balance'] = float(remaining)
                # clear any previous advance
                if 'advance' in account:
                    account['advance'] = 0.0
            updated_acc = account
            break
    save_json(accounts_file, accounts)
    return updated_acc


def record_payment(customer_name, phone, amount, bill_no=None):
    payments_file = 'payments.json'
    payments = load_json(payments_file)
    new_payment = {
        'customer_name': customer_name,
        'phone': phone,
        'amount': float(amount),
        'date': datetime.now().strftime('%Y-%m-%d')
    }
    if bill_no:
        new_payment['bill_no'] = bill_no
    payments.append(new_payment)
    save_json(payments_file, payments)
    return new_payment


def process_payment_transaction(bill_no, payment_amount, payment_date=None):
    """
    Process a payment for a transaction identified by bill_no.
    Updates transactions.json, payments.json and accounts.json accordingly.
    Returns (updated_transaction, payment_record, updated_account)
    """
    transactions_file = 'transactions.json'
    transactions = load_json(transactions_file)
    updated_tx = None
    for t in transactions:
        if t.get('bill_no') == bill_no:
            # existing paid amount
            prev_paid = float(t.get('payment_details', {}).get('amount', 0) or 0)
            total_paid = prev_paid + float(payment_amount)
            net_total = float(t.get('net_total', 0) or 0)
            remaining = net_total - total_paid

            if 'payment_details' not in t:
                t['payment_details'] = {}
            t['payment_details']['amount'] = total_paid
            t['payment_details']['date'] = (payment_date or datetime.now().strftime('%Y-%m-%d'))
            t['payment_details']['payment_method'] = t.get('payment_details', {}).get('payment_method', 'Cash')
            random_str = ''.join(random.choices('0123456789', k=4))
            t['payment_details']['reference'] = f"PAY-{datetime.now().strftime('%Y%m%d')}-{random_str}"

            if remaining <= 0:
                t['status'] = 'Completed'
            else:
                t['status'] = f"Paid ₹{total_paid:.2f}, Remaining ₹{remaining:.2f}"

            updated_tx = t
            break
    if updated_tx is None:
        raise ValueError(f"Transaction with bill_no {bill_no} not found")

    # Save transactions
    save_json(transactions_file, transactions)

    # Record payment
    # customer name and phone
    customer_name = updated_tx.get('party_name')
    phone = updated_tx.get('phone')
    payment_record = record_payment(customer_name, phone, payment_amount)

    # Update account
    updated_acc = update_account_after_payment(customer_name, phone, payment_amount)

    # Also attach remaining balance info to the updated transaction for UI convenience
    try:
        if updated_acc is not None:
            updated_tx['remaining_balance'] = float(updated_acc.get('balance', 0) or 0)
            if 'payment_details' in updated_tx:
                updated_tx['payment_details']['remaining_balance'] = updated_tx['remaining_balance']
            save_json(transactions_file, transactions)
    except Exception:
        pass

    return updated_tx, payment_record, updated_acc
