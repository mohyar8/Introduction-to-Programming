# -*- coding: utf-8 -*-
"""
Created on Wed May  3 16:33:23 2023

@author: ZeDo
"""
from openpyxl import load_workbook
from datetime import datetime
from openpyxl.styles import Alignment, numbers


# Define a function to load the Excel sheet
def load_excel_sheet(path):
    try:
        # Load the Excel sheet into a workbook object
        workbook = load_workbook(filename=path, data_only=True)
        # Get the active worksheet from the workbook
        worksheet = workbook.active
        return (workbook, worksheet)
    except FileNotFoundError:
        print(f"The file '{path}' was not found")
        return None
    except Exception as e:
        print(f"An error occurred while loading the file: {e}")
        return None


# Define a function to find a task by name
def find_task_by_name(name, worksheet):
    # Search for the task in the worksheet
    for row_num, row in enumerate(worksheet.iter_rows(min_row=2, values_only=True)):
        if row[0].strip().lower() == name.strip().lower():
            return row, row_num+2
    else:
        return None, None


# Define a function to modify the status of an existing task
def modify_task_status():
    # Ask the user for the name of the task
    name = input("Enter the name of the task: ")

    # Find the task in the worksheet
    task, task_row = find_task_by_name(name, worksheet)

    # If the task is found, modify its status
    if task:
        new_status = input("Enter the new status of the task: ")
        # task[5] = new_status
        worksheet.cell(row=task_row, column=6).value = new_status
        print("Task status modified successfully")
    else:
        print("The task doesn't exist; choose option 2 to add a new task")


# Define a function to remove an existing task
def remove_task():
    # Ask the user for the name of the task
    name = input("Enter the name of the task: ")

    # Find the task in the worksheet
    task, task_row = find_task_by_name(name, worksheet)

    # If the task is found, remove it from the worksheet
    if task:
        worksheet.delete_rows(task_row)
        print("Task removed successfully")
    else:
        print("The task doesn't exist; choose option 2 to add a new task")


# Define a function to print all the tasks that were assigned
# to a specific employee
def print_tasks_by_employee():
    # Ask the user for the name of the employee
    employee_name = input("Enter the name of the employee: ")

    # Search for the tasks assigned to the employee in the worksheet
    count = 0
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if row[2].strip().lower() == employee_name.strip().lower():
            count += 1
            if count == 1:
                print(f"Tasks assigned to {employee_name}:")
            print(
                f"Task: {row[0]}, Priority: {row[1]}, Assigned on: {row[3].strftime('%d/%m/%Y')}, Due: {row[4].strftime('%d/%m/%Y')}, Status: {row[5]}")

    # If no tasks were found, print a message
    if count == 0:
        print(f"No tasks were given to '{employee_name}'")


# Define a function to print all the tasks that have a specific priority
def print_tasks_by_priority():
    # Ask the user for the priority level
    priority = input("Enter the priority level: ")

    # Search for the tasks with the given priority in the worksheet
    count = 0
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if row[1].lower().strip() == priority.lower().strip():
            count += 1
            if count == 1:
                print(f"Tasks with priority '{priority}':")
            print(
                f"Task: {row[0]}, Assigned to: {row[2]}, Assigned on: {row[3].strftime('%d/%m/%Y')}, Due: {row[4].strftime('%d/%m/%Y')}, Status: {row[5]}")

    # If no tasks were found, print a message
    if count == 0:
        print(f"No tasks were found with priority '{priority}'")


# Ask the user for the path of the Excel sheet
path = input("Enter the path of the Excel sheet: ")

# Get the workbook and worksheet
workbook, worksheet = load_excel_sheet(path)


# Define the main menu
while True:
    print("Main menu:")
    print("1. Find a task by name")
    print("2. Add a new task")
    print("3. Modify the status of an existing task")
    print("4. Remove an existing task")
    print("5. Print all tasks assigned to a specific employee")
    print("6. Print all tasks with a specific priority")
    print("7. Save the file")
    print("8. Exit")

    # Ask the user for their choice
    choice = input("Enter your choice: ")

    # Execute the corresponding action based on the user's choice
    try:
        if choice == "1":
            # Find a task by name
            task_name = input("Enter the name of the task: ")
            task, task_row = find_task_by_name(task_name, worksheet)
            if task:
                print(f"Task: {task[0]}")
                print(f"Priority: {task[1]}")
                print(f"Assigned to: {task[2]}")
                print(f"Assigned on: {task[3].strftime('%d/%m/%Y')}")
                print(f"Due: {task[4].strftime('%d/%m/%Y')}")
                print(f"Status: {task[5]}")
            else:
                print("The task was not found")
        elif choice == "2":
            # Add a new task
            name = input("Enter the name of the task: ")
            priority = input("Enter the priority of the task: ")
            assigned_to = input(
                "Enter the name of the person who will handle the task: ")
            assigned_date_str = input(
                "Enter the date of assigning the task (DD/MM/YYYY): ")
            assigned_date = datetime.strptime(assigned_date_str, "%d/%m/%Y")
            due_date_str = input(
                "Enter the due date of the task (DD/MM/YYYY): ")
            due_date = datetime.strptime(due_date_str, "%d/%m/%Y")
            status = '0%'
            new_task = (name, priority, assigned_to,
                        assigned_date, due_date, status)
            exist_flag = False
            for row in worksheet.iter_rows(min_row=2, values_only=True):
                if ((row[0].strip().lower() == name.strip().lower()) and
                    (row[1].strip() == priority.strip()) and
                    (row[2].strip() == assigned_to.strip()) and
                        (row[3] == assigned_date) and (row[4] == due_date)):
                    exist_flag = True
            if exist_flag:
                print("This task already exists")
            else:
                worksheet.append(new_task)
                added_row = worksheet.max_row
                print(f"Task added successfully at row {added_row}")
                # Center the text in the cells of the added row
                for col in range(1, 7):
                    if col in [4, 5]:
                        cell = worksheet.cell(row=added_row, column=col)
                        cell.number_format = "DD/MM/YYYY"
                    cell = worksheet.cell(row=added_row, column=col)
                    cell.alignment = Alignment(
                        horizontal="center", vertical="center")
        elif choice == "3":
            # Modify the status of an existing task
            modify_task_status()
        elif choice == "4":
            # Remove an existing task
            remove_task()
        elif choice == "5":
            # Print all tasks assigned to a specific employee
            print_tasks_by_employee()
        elif choice == "6":
            # Print all tasks with a specific priority
            print_tasks_by_priority()
        elif choice == "7":
            # Save the file
            workbook.save(filename=path)
            print("The file was saved successfully")
        elif choice == "8":
            # Exit the program
            print("Goodbye!")
            break
        else:
            print("Invalid choice")
    except Exception as e:
        print(f"An error occurred: {e}")

# Save the file before exiting
workbook.save(filename=path)
