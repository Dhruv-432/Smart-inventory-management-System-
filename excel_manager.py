import os
from openpyxl import Workbook, load_workbook

EXCEL_FILE = "Smart_Inventory.xlsx"


def create_excel_file():

    # Agar Excel file already hai toh kuch nahi karna
    if os.path.exists(EXCEL_FILE):
        return

    workbook = Workbook()

    # =========================================
    # PRODUCTS SHEET
    # =========================================

    products = workbook.active
    products.title = "Products"

    products_headers = [
        "Product ID",
        "Product Code",
        "Product Name",
        "Category",
        "Brand",
        "Quantity",
        "Min Stock",
        "Purchase Price",
        "Selling Price",
        "Supplier",
        "Expiry Date",
        "Status"
    ]

    products.append(products_headers)


    # =========================================
    # STOCK TRANSACTIONS SHEET
    # =========================================

    stock = workbook.create_sheet("Stock Transactions")

    stock_headers = [
        "Transaction ID",
        "Date",
        "Product Code",
        "Product Name",
        "Type",
        "Quantity",
        "Balance Stock",
        "Note"
    ]

    stock.append(stock_headers)


    # =========================================
    # SAVE EXCEL FILE
    # =========================================

    workbook.save(EXCEL_FILE)

    print("Excel file created successfully!")