
from openpyxl import Workbook
wb = Workbook()


ws1 = wb.active
ws1.title = "Employees"

employee_headers = [
    "Employee_ID", "Employee_Name", "Department",
    "Salary", "Experience", "City"
]

ws1.append(employee_headers)

employees = [
    [101, "Amit", "IT", 45000, 3, "Pune"],
    [102, "Priya", "HR", 35000, 2, "Mumbai"],
    [103, "Rahul", "IT", 60000, 5, "Pune"],
    [104, "Sneha", "Sales", 30000, 1, "Nashik"],
    [105, "Neha", "Finance", 50000, 4, "Mumbai"],
    [106, "Karan", "IT", 55000, 4, "Nagpur"],
    [107, "Pooja", "Sales", 40000, 3, "Pune"],
    [108, "Rohit", "Finance", 65000, 6, "Nagpur"]
]

for emp in employees:
    ws1.append(emp)


     #  PRODUCTS SHEET
ws2 = wb.create_sheet("Products")

product_headers = [
    "Product_ID", "Product_Name", "Category", "Price", "Stock"
]

ws2.append(product_headers)

products = [
    [201, "Laptop", "Electronics", 55000, 10],
    [202, "Mouse", "Accessories", 500, 50],
    [203, "Keyboard", "Accessories", 1200, 25],
    [204, "Monitor", "Electronics", 15000, 8],
    [205, "Chair", "Furniture", 5000, 15],
    [206, "Desk", "Furniture", 8000, 5]
]

for product in products:
    ws2.append(product)


          # SALES SHEET
ws3 = wb.create_sheet("Sales")

sales_headers = [
    "Sale_ID", "Employee_ID", "Product_ID",
    "Quantity", "Sale_Date"
]

ws3.append(sales_headers)

sales = [
    [301, 101, 201, 2, "2026-01-05"],
    [302, 103, 202, 5, "2026-01-08"],
    [303, 107, 204, 1, "2026-01-10"],
    [304, 105, 203, 3, "2026-01-12"],
    [305, 101, 205, 2, "2026-01-15"],
    [306, 108, 201, 1, "2026-01-18"],
    [307, 106, 206, 2, "2026-01-20"]
]

for sale in sales:
    ws3.append(sale)

wb.save("company_records.xlsx")

print("Company Excel file created successfully!")


    #   Q.2
from openpyxl import load_workbook
wb = load_workbook("company_records.xlsx")
ws = wb["Products"]

# Add Inventory Value column
ws.cell(row=1, column=6, value="Inventory_Value")

total_inventory = 0

print("\nPRODUCT INVENTORY DETAILS")

for row in range(2, ws.max_row + 1):

    product_id = ws.cell(row, 1).value
    product_name = ws.cell(row, 2).value
    price = ws.cell(row, 4).value
    stock = ws.cell(row, 5).value

    inventory_value = price * stock

    ws.cell(row, 6, inventory_value)

    total_inventory += inventory_value

    print(product_name, "=", inventory_value)

# Total inventory value
print("\nTotal Inventory Value:", total_inventory)

# Display products whose stock is below 10
print("\nLOW STOCK PRODUCTS")

for row in range(2, ws.max_row + 1):

    stock = ws.cell(row, 5).value

    if stock < 10:
        print(
            ws.cell(row, 1).value,
            ws.cell(row, 2).value,
            stock
        )

# Create Low Stock Report
if "Low_Stock_Report" in wb.sheetnames:
    del wb["Low_Stock_Report"]

report = wb.create_sheet("Low_Stock_Report")

report.append([
    "Product_ID",
    "Product_Name",
    "Category",
    "Price",
    "Stock",
    "Inventory_Value",
    "Stock_Status"
])

# Insert low stock products
for row in range(2, ws.max_row + 1):

    product_id = ws.cell(row, 1).value
    name = ws.cell(row, 2).value
    category = ws.cell(row, 3).value
    price = ws.cell(row, 4).value
    stock = ws.cell(row, 5).value
    inventory = ws.cell(row, 6).value

    # Stock status
    if stock == 0:
        status = "Out of Stock"

    elif stock < 5:
        status = "Critical"

    elif stock <= 10:
        status = "Low Stock"

    else:
        status = "Available"

    # Report only stock below 10
    if stock < 10:

        report.append([
            product_id,
            name,
            category,
            price,
            stock,
            inventory,
            status
        ])

wb.save("company_records.xlsx")

print("\nLow Stock Report Created Successfully!")

     # Q.3
    

from openpyxl import load_workbook

# Load original Excel file
wb = load_workbook("company_records.xlsx")

ws = wb["Employees"]

# Ask employee ID
emp_id = int(input("Enter Employee ID: "))

# Search employee
found = False
emp_row = None

for row in range(2, ws.max_row + 1):

    if ws.cell(row, 1).value == emp_id:
        found = True
        emp_row = row
        break

if found:

    print("\nEmployee Found!")

    print("Employee ID:", ws.cell(emp_row, 1).value)
    print("Name:", ws.cell(emp_row, 2).value)
    print("Department:", ws.cell(emp_row, 3).value)
    print("Salary:", ws.cell(emp_row, 4).value)
    print("Experience:", ws.cell(emp_row, 5).value)
    print("City:", ws.cell(emp_row, 6).value)

    print("\n1. Update Salary")
    print("2. Update City")
    print("3. Delete Employee")
    print("4. Exit")

    choice = int(input("Enter your choice: "))

    if choice == 1:

        new_salary = int(input("Enter New Salary: "))

        ws.cell(emp_row, 4).value = new_salary

        print("Salary Updated Successfully!")

    elif choice == 2:

        new_city = input("Enter New City: ")

        ws.cell(emp_row, 6).value = new_city

        print("City Updated Successfully!")

    elif choice == 3:

        confirm = input("Are you sure? (yes/no): ")

        if confirm.lower() == "yes":

            ws.delete_rows(emp_row, 1)

            print("Employee Deleted Successfully!")

        else:
            print("Delete Operation Cancelled!")

    elif choice == 4:

        print("No Changes Made.")

    else:

        print("Invalid Choice!")

else:

    print("Employee ID Does Not Exist!")

# Save into new file
wb.save("updated_company_records.xlsx")

print("\nUpdated Excel File Saved Successfully!")

    # Q.4



from openpyxl import load_workbook

wb = load_workbook("company_records.xlsx")

emp_ws = wb["Employees"]
product_ws = wb["Products"]
sales_ws = wb["Sales"]

# Create employee dictionary
employees = {}

for row in emp_ws.iter_rows(min_row=2, values_only=True):

    emp_id = row[0]

    employees[emp_id] = {
        "name": row[1],
        "department": row[2]
    }

# Create product dictionary
products = {}

for row in product_ws.iter_rows(min_row=2, values_only=True):

    product_id = row[0]

    products[product_id] = {
        "name": row[1],
        "category": row[2],
        "price": row[3]
    }

# Create Sales Report
if "Sales_Report" in wb.sheetnames:
    del wb["Sales_Report"]

report = wb.create_sheet("Sales_Report")

report.append([
    "Sale_ID",
    "Employee_Name",
    "Department",
    "Product_Name",
    "Category",
    "Quantity",
    "Unit_Price",
    "Sales_Amount"
])

# Store employee revenue
employee_revenue = {}

print("\nSALES DETAILS")

for row in sales_ws.iter_rows(min_row=2, values_only=True):

    sale_id = row[0]
    emp_id = row[1]
    product_id = row[2]
    quantity = row[3]

    # Match employee and product
    if emp_id in employees and product_id in products:

        emp_name = employees[emp_id]["name"]
        department = employees[emp_id]["department"]

        product_name = products[product_id]["name"]
        category = products[product_id]["category"]
        price = products[product_id]["price"]

        # Calculate sales amount
        amount = price * quantity

        print(
            emp_name,
            product_name,
            "Quantity:", quantity,
            "Amount:", amount
        )

        # Calculate employee revenue
        if emp_name in employee_revenue:
            employee_revenue[emp_name] += amount

        else:
            employee_revenue[emp_name] = amount

        # Add data to report
        report.append([
            sale_id,
            emp_name,
            department,
            product_name,
            category,
            quantity,
            price,
            amount
        ])

    else:

        print("Employee or Product ID not found:", sale_id)

# Display total sales revenue for each employee
print("\nEMPLOYEE WISE SALES REVENUE")

for name, revenue in employee_revenue.items():

    print(name, "=", revenue)

# Find highest revenue employee
if employee_revenue:

    highest_employee = max(
        employee_revenue,
        key=employee_revenue.get
    )

    print("\nHIGHEST SALES REVENUE")

    print("Employee:", highest_employee)

    print("Revenue:", employee_revenue[highest_employee])

# Save Excel file
wb.save("company_records.xlsx")

print("\nSales Report Created Successfully!")

    # Q.5


from openpyxl import load_workbook

# Load Excel workbook
wb = load_workbook("company_records.xlsx")

ws = wb["Products"]

# Find product using ID
def search_product(product_id):

    for row in range(2, ws.max_row + 1):

        if ws.cell(row, 1).value == product_id:
            return row

    return None

# Display all products
def display_products():

    print("\nALL PRODUCTS")

    count = 0

    for row in ws.iter_rows(min_row=2, values_only=True):

        print(row)
        count += 1

    print("\nTotal Products:", count)

# Search product
def search():

    product_id = int(input("Enter Product ID: "))

    row = search_product(product_id)

    if row is not None:

        print("\nProduct Found!")

        for col in range(1, ws.max_column + 1):

            print(
                ws.cell(1, col).value,
                ":",
                ws.cell(row, col).value
            )

    else:

        print("Product Not Found!")

# Add new product
def add_product():

    product_id = int(input("Enter Product ID: "))

    if search_product(product_id) is not None:

        print("Product ID Already Exists!")

        return

    name = input("Enter Product Name: ")
    category = input("Enter Category: ")
    price = float(input("Enter Price: "))
    stock = int(input("Enter Stock: "))

    # Add new record
    if ws.cell(1, 6).value == "Inventory_Value":

        ws.append([
            product_id,
            name,
            category,
            price,
            stock,
            price * stock
        ])

    else:

        ws.append([
            product_id,
            name,
            category,
            price,
            stock
        ])

    wb.save("company_records.xlsx")

    print("Product Added Successfully!")

# Update product
def update_product():

    product_id = int(input("Enter Product ID: "))

    row = search_product(product_id)

    if row is not None:

        print("\n1. Update Product Name")
        print("2. Update Category")
        print("3. Update Price")
        print("4. Update Stock")

        choice = int(input("Enter Choice: "))

        if choice == 1:

            name = input("Enter New Name: ")
            ws.cell(row, 2).value = name

        elif choice == 2:

            category = input("Enter New Category: ")
            ws.cell(row, 3).value = category

        elif choice == 3:

            price = float(input("Enter New Price: "))
            ws.cell(row, 4).value = price

        elif choice == 4:

            stock = int(input("Enter New Stock: "))
            ws.cell(row, 5).value = stock

        else:

            print("Invalid Choice!")
            return

        # Update inventory value if column exists
        if ws.cell(1, 6).value == "Inventory_Value":

            price = ws.cell(row, 4).value
            stock = ws.cell(row, 5).value

            ws.cell(row, 6).value = price * stock

        wb.save("company_records.xlsx")

        print("Product Updated Successfully!")

    else:

        print("Product Not Found!")

# Delete product
def delete_product():

    product_id = int(input("Enter Product ID: "))

    row = search_product(product_id)

    if row is not None:

        ws.delete_rows(row, 1)

        wb.save("company_records.xlsx")

        print("Product Deleted Successfully!")

    else:

        print("Product Not Found!")

# Main menu
while True:

    print("\n===== PRODUCT MANAGEMENT SYSTEM =====")

    print("1. Display All Products")
    print("2. Search Product")
    print("3. Add New Product")
    print("4. Update Product")
    print("5. Delete Product")
    print("6. Exit")

    choice = int(input("\nEnter Your Choice: "))

    if choice == 1:

        display_products()

    elif choice == 2:

        search()

    elif choice == 3:

        add_product()

    elif choice == 4:

        update_product()

    elif choice == 5:

        delete_product()

    elif choice == 6:

        print("Thank You! Program Terminated.")

        break

    else:

        print("Invalid Choice! Please Try Again.")