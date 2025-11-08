#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime

# Create a new workbook
wb = Workbook()
ws = wb.active
ws.title = "Transactions"

# Define headers
headers = ['Date', 'Description', 'Category', 'Amount', 'Type', 'Payment Method', 'Reference']

# Style the header row
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(bold=True, color='FFFFFF')

# Add headers
for col, header in enumerate(headers, start=1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

# Transaction data
transactions = [
    ['2025-01-05', 'Grocery Shopping', 'Food & Groceries', 125.50, 'Expense', 'Credit Card', 'TXN001'],
    ['2025-01-05', 'Salary Deposit', 'Salary', 3500.00, 'Income', 'Bank Transfer', 'TXN002'],
    ['2025-01-06', 'Electric Bill', 'Utilities', 89.75, 'Expense', 'Debit Card', 'TXN003'],
    ['2025-01-07', 'Coffee Shop', 'Dining', 15.20, 'Expense', 'Cash', 'TXN004'],
    ['2025-01-08', 'Freelance Project', 'Income', 850.00, 'Income', 'Bank Transfer', 'TXN005'],
    ['2025-01-09', 'Gas Station', 'Transportation', 62.30, 'Expense', 'Credit Card', 'TXN006'],
    ['2025-01-10', 'Netflix Subscription', 'Entertainment', 15.99, 'Expense', 'Credit Card', 'TXN007'],
    ['2025-01-10', 'Restaurant Dinner', 'Dining', 78.45, 'Expense', 'Debit Card', 'TXN008'],
    ['2025-01-12', 'Pharmacy', 'Healthcare', 34.60, 'Expense', 'Cash', 'TXN009'],
    ['2025-01-13', 'Amazon Purchase', 'Shopping', 156.89, 'Expense', 'Credit Card', 'TXN010'],
    ['2025-01-15', 'Gym Membership', 'Health & Fitness', 49.99, 'Expense', 'Debit Card', 'TXN011'],
    ['2025-01-16', 'Consulting Fee', 'Income', 1200.00, 'Income', 'Bank Transfer', 'TXN012'],
    ['2025-01-18', 'Mobile Phone Bill', 'Utilities', 55.00, 'Expense', 'Credit Card', 'TXN013'],
    ['2025-01-19', 'Book Store', 'Education', 42.30, 'Expense', 'Cash', 'TXN014'],
    ['2025-01-20', 'Uber Ride', 'Transportation', 28.50, 'Expense', 'Credit Card', 'TXN015'],
    ['2025-01-22', 'Dividend Payment', 'Investment Income', 185.75, 'Income', 'Bank Transfer', 'TXN016'],
    ['2025-01-23', 'Internet Bill', 'Utilities', 69.99, 'Expense', 'Debit Card', 'TXN017'],
    ['2025-01-25', 'Clothing Store', 'Shopping', 210.00, 'Expense', 'Credit Card', 'TXN018'],
    ['2025-01-26', 'Movie Tickets', 'Entertainment', 32.00, 'Expense', 'Cash', 'TXN019'],
    ['2025-01-28', 'Grocery Shopping', 'Food & Groceries', 142.35, 'Expense', 'Debit Card', 'TXN020'],
    ['2025-01-29', 'Bonus Payment', 'Salary', 500.00, 'Income', 'Bank Transfer', 'TXN021'],
    ['2025-01-30', 'Water Bill', 'Utilities', 45.20, 'Expense', 'Credit Card', 'TXN022'],
    ['2025-02-01', 'Rent Payment', 'Housing', 1500.00, 'Expense', 'Bank Transfer', 'TXN023'],
    ['2025-02-02', 'Pharmacy', 'Healthcare', 27.85, 'Expense', 'Cash', 'TXN024'],
    ['2025-02-03', 'Gas Station', 'Transportation', 58.90, 'Expense', 'Credit Card', 'TXN025'],
]

# Add data to worksheet
for row_idx, transaction in enumerate(transactions, start=2):
    for col_idx, value in enumerate(transaction, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)

        # Format amount column
        if col_idx == 4:  # Amount column
            cell.number_format = '$#,##0.00'
            # Color code based on type
            if transaction[4] == 'Income':
                cell.font = Font(color='008000')  # Green for income
            else:
                cell.font = Font(color='C00000')  # Red for expense

# Auto-adjust column widths
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter
    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = (max_length + 2)
    ws.column_dimensions[column_letter].width = adjusted_width

# Save the workbook
wb.save('transactions.xlsx')
print("Excel file created successfully: transactions.xlsx")
