import openpyxl

inventory_file = openpyxl.load_workbook("inventory.xlsx")
list_of_products = inventory_file["Sheet1"]
products_per_supplier = {}
total_value_per_supplier = {}
inventory_less_than_10 = {}

for products_row in range (2, list_of_products.max_row + 1):
    supplier = list_of_products.cell(products_row, 4).value
    inventory = list_of_products.cell(products_row, 2).value
    price = list_of_products.cell(products_row, 3).value
    product_num = list_of_products.cell(products_row, 1).value


    # Calculated total value per supplier
    if supplier in products_per_supplier:
        products_per_supplier[supplier] = products_per_supplier[supplier] + 1
    else:
        products_per_supplier[supplier] = 1



    # Total Value per supplier
    if  supplier in total_value_per_supplier:
        total_value_per_supplier[supplier] += inventory * price
    else:
        total_value_per_supplier[supplier] = inventory * price

    #Calculated the number of inventory less than 10

    if inventory < 10:
        inventory_less_than_10[supplier] = int(inventory)

    #Add total value inventory and price
    list_of_products.cell(products_row, 5).value = inventory * price


inventory_file.save("inventory_with_total_value.xlsx")


print(products_per_supplier)
print(total_value_per_supplier)
print (inventory_less_than_10)

