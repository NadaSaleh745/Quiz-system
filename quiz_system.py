import time
from openpyxl import Workbook, load_workbook
import os
import random
import datetime

results_file_path = '/Users/nada/PycharmProjects/RayaTraining/Quiz System/results_file.xlsx'
users_file_path = '/Users/nada/PycharmProjects/RayaTraining/Quiz System/users_file.xlsx'
quiz_file_path = '/Users/nada/PycharmProjects/RayaTraining/Quiz System/Python_questions_bank.xlsx'

def check_user_exist(file, sheet_name, username, password):
    try:
        workbook = load_workbook(file)
        sheet = workbook[sheet_name]

        for row in sheet.iter_rows(values_only=True):
            user_cell, pass_cell = row[2], row[3]
            if user_cell == username:
                if pass_cell == password:
                    return True
                else:
                    return False
        return False
    except FileNotFoundError:
        print(f"Error: File not found at {file}")
        return False
    except KeyError:
        print(f"Error: Sheet '{sheet_name}' not found in the workbook.")
        return False

def check_username_exists(file, sheet_name, username):
    try:
        workbook = load_workbook(file)
        sheet = workbook[sheet_name]

        for row in sheet.iter_rows(values_only=True):
            user_cell = row[2]
            if user_cell == username:
                return True
        return False
    except FileNotFoundError:
        print(f"Error: File not found at {file}")
        return False
    except KeyError:
        print(f"Error: Sheet '{sheet_name}' not found in the workbook.")
        return False

def sign_up(file= users_file_path, sheet_name='Sheet1'):
    workbook = load_workbook(file)
    sheet = workbook[sheet_name]
    first_name = input("Enter your first name: ")
    last_name = input("Enter your last name: ")
    while True:
        username = input("Username: ")
        if check_username_exists(file, sheet_name, username):
            print("This username is already taken. Please choose another one.")
        else:
            break
    password = input("Password: ")
    age = input("Age: ")
    faculty_name = input("Faculty: ")
    sheet.append([first_name, last_name, username, password, age, faculty_name])
    workbook.save(file)
    print("Thank you for registering!")
    return username

def log_in(file=users_file_path, sheet_name='Sheet1'):
    workbook = load_workbook(file)
    sheet = workbook[sheet_name]
    while True:
        username = input("Username: ")
        password = input("Password: ")
        if check_user_exist(file, sheet_name, username, password):
            print("Login successful!")
            return username
        elif check_username_exists(file, sheet_name, username):
            print("Incorrect password!")
        else:
            print("Incorrect username or password.")

def present_user_info(file, sheet_name, username):
    workbook = load_workbook(file)
    sheet = workbook[sheet_name]
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1, values_only=False))]
    for row in sheet.iter_rows(values_only=True):
        user_cell = row[2]
        if user_cell == username:
            for header, value in zip(headers, row):
                print(f"{header}: {value}")
            print()
            return True
    return False

def create_quiz(file, sheet_name, questions):
    if os.path.exists(file):
        workbook = load_workbook(file)
    else:
        workbook = Workbook()

    if sheet_name in workbook.sheetnames:
        print(f"Sheet '{sheet_name}' already exists. Choose another name.")
        return False

    sheet = workbook.create_sheet(title=sheet_name)

    sheet.append(["question number", "question", "true answer"])

    for i, q in enumerate(questions, start=1):
        sheet.append([i, q["question"], q["answer"]])

    workbook.save(file)
    print(f"Quiz '{sheet_name}' created successfully")
    return True

def list_quizzes(file):
    workbook = load_workbook(file)
    print("These are the available quizzes! Please choose the quiz you wish to take.\n")
    print("For true/false or yes/no questions, answer with true or false.\n")
    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        print(sheet.title)

    quiz_choice = int(input("Enter the number of the quiz you wish to take: "))
    return workbook.sheetnames[quiz_choice - 1]

def present_quiz_info(file, username):
    while True:
        workbook = load_workbook(file)
        choice = list_quizzes(file)
        sheet = workbook[choice]
        print(sheet.title)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            question = row[1]
            print(question)
        while True:
            approve_quiz = input("Do you wish to take the quiz? (y/n): ")
            if approve_quiz == "y":
                print("The quiz will start in 5 seconds!")
                time.sleep(5)
                take_quiz(file, choice, username)
                return
            elif approve_quiz == "n":
                print("Alright, let's choose another quiz.")
                break
            else:
                print("Not a valid choice.")

def take_quiz(file, sheet_name, username):
    results_workbook = load_workbook(results_file_path)
    results_sheet = results_workbook['Sheet1']
    quiz_workbook = load_workbook(file)
    quiz_sheet = quiz_workbook[sheet_name]
    users_workbook = load_workbook(users_file_path)
    users_sheet = users_workbook['Sheet1']
    score = 0
    count = 0
    questions = list(quiz_sheet.iter_rows(min_row=2, values_only=True))
    random.shuffle(questions)
    date = datetime.datetime.now()

    user_answers = []
    correct_answers = []

    print(f"\n--- Starting quiz: {quiz_sheet.title} ---")
    for idx, (question_number, question_text, correct_answer) in enumerate(questions, start=1):
        print(f"\nQuestion {idx}: {question_text}")
        user_answer = input("Your answer: ")

        user_answers.append(user_answer)
        correct_answers.append(correct_answer)
        if user_answer.strip().lower() == str(correct_answer).strip().lower():
            score += 1
        count += 1

        results_sheet.append([
            username,
            quiz_sheet.title,
            date.strftime("%Y-%m-%d %H:%M:%S"),
            question_text,
            user_answer,
            correct_answer
        ])

    results_workbook.save(results_file_path)

    percentage = str(score / count * 100) + '%'
    print(f"\nYour score is {percentage}% !!")

    for i, row in enumerate(users_sheet.iter_rows(min_row=2, values_only=True), start=2):
        if row[2] == username:
            users_sheet.cell(row=i, column=7, value=quiz_sheet.title)
            users_sheet.cell(row=i, column=8, value=percentage)
            break

    users_workbook.save(users_file_path)

    view_answers = input("Do you want to view the quiz questions correct answers and your answer? (y/n): ")
    if view_answers == "y":
        for i, (ca, ua) in enumerate(zip(correct_answers, user_answers), start=1):
            print(f"Q{i}: Your Answer = {ua}, Correct Answer = {ca}")

        retake = input("Do you wish to retake the quiz/other quiz? (y/n): ")
        if retake == "y":
            present_quiz_info(file, username)
        else:
            print("Thank you for your time!")
    else:
        retake = input("Do you wish to retake the quiz/other quiz? (y/n): ")
        if retake == "y":
            present_quiz_info(file, username)
        else:
            print("Thank you for your time!")



def start_quiz():
    users_sheet = 'Sheet1'
    while True:
        try:
            sign_option = int(input("Do you wish to log in or sign up? (1 for log in, 2 for sign up): "))

            if sign_option == 1:
                username = log_in(users_file_path, sheet_name=users_sheet)
                break
            elif sign_option == 2:
                username = sign_up(users_file_path, sheet_name=users_sheet)
                break
            else:
                print("That is not a valid option, please enter 1 or 2.")

        except ValueError:
            print("Invalid input. Please enter a number (1 for log in, 2 for sign up).")

    present_user_info(users_file_path, users_sheet, username)
    present_quiz_info(quiz_file_path, username)


'''
quiz2 = [
    {"question" : "When was python created?", "answer": "1991"},
    {"question" : "Sets are ordered data structures.", "answer": "False"},
    {"question": "The print function in Python automatically adds a newline.", "answer": "TRUE"}
]

create_quiz(quizzes_path, "Quiz 2", quiz2)
'''


start_quiz()