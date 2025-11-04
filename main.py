import openpyxl

print("************************")
print("Welcome to Chuchu's To-do List")
print("************************")

# Create a new workbook
workbook = openpyxl.Workbook()

# Access the default sheet or rename it
worksheet = workbook.active
worksheet.title = "ChuChu's user data"

start_transaction = input("To start, please press (Y); to exit, please press (N): ")

if start_transaction.upper() == 'Y':
    user_data = []  # Initialize an empty list to store tasks

    while True:
        print("Please select a function:")
        print("1. Create a List")
        print("2. Edit List")
        print("3. Exit app")

        user_input = input('Function: ')

        if user_input == '1':
            print("Please input a task below:")
            new_item = input("Task: ")
            user_data.append(new_item)  # Add the task to the list
            print("Task added to the list.")
        elif user_input == '2':
            print("Current tasks:")
            for idx, task in enumerate(user_data, start=1):
                print(f"{idx}. {task}")

            task_index = int(input("Enter the index of the task to edit: ")) - 1
            if 0 <= task_index < len(user_data):
                new_task = input("Enter the new task: ")
                user_data[task_index] = new_task
                print("Task updated.")
            else:
                print("Invalid task index.")
        elif user_input == '3':
            print("Thank You For Using Chuchu's To-do list")
            break
        else:
            print("Please select 1, 2, or 3.")

    # Store the data in the spreadsheet
    for idx, task in enumerate(user_data, start=1):
        worksheet.cell(row=idx, column=1, value=task)

    # Save the workbook to a file
    workbook.save('User_data.xlsx')

elif start_transaction.upper() == 'N':
    print("Thank You For Using Chuchu's To-do list")
else:
    print("Please select 'Y' for yes and 'N' for no.")
