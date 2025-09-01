# Python Quiz System

## Table of Contents
- [Description](#description)
- [Features](#features)
- [Technologies Used](#technologies-used)
- [Project Structure](#project-structure)
- [User Guide](#user-guide)
- [Error Handling](#error-handling)
- [Support](#support)

## Description
This is a Python console application that simulates a quiz management system using Excel files as a storage backend.  
The system allows users to register, log in, view their profile, take quizzes, and track their results. Administrators can also create quizzes and store them in an Excel workbook. User details, quiz questions, and quiz results are all managed through separate Excel files.

## Features

### User Functionalities:
- Sign up with personal details (first name, last name, username, password, age, faculty).
- Log in with existing credentials.
- Display user profile information.
- Select and attempt quizzes.
- View score after completing a quiz.
- Option to review submitted answers against correct answers.
- Retake a quiz or attempt another quiz.

### Administrator Functionalities:
- Create new quizzes and add them to the quiz bank.
- Store quizzes in separate Excel sheets for organization.
- Track quiz attempts and store results in a results file.
- Update user profiles with their latest quiz attempt and score.

## Technologies Used
- **Python 3**
- **openpyxl** (for Excel file handling)
- **datetime** (for storing timestamps of quiz attempts)
- **os, random, time** (for supporting functionalities)

## Project Structure
```
├── quiz_system.py # Main program
├── users_file.xlsx # Stores user information
├── results_file.xlsx # Stores quiz results
└── Python_questions_bank.xlsx # Stores quiz questions
```

## User Guide
When you run the program, you will be prompted to choose between:
- **Log In (1):** Enter an existing username and password.
- **Sign Up (2):** Create a new account with your details.
- **Take a Quiz:** After logging in, available quizzes are listed. You can preview questions, approve to take the quiz, and attempt it.
- **Results:** Once the quiz is complete, your score will be displayed and recorded in the results file. You may also choose to review your answers against the correct ones.
- **Retake Option:** After completing a quiz, you can retake it or choose another quiz.

## Error Handling
- **File Handling Errors:** Detects missing Excel files or invalid sheet names and prints appropriate error messages.
- **Duplicate Username Check:** Prevents users from registering with an already existing username.
- **Login Validation:** Differentiates between incorrect username and incorrect password.
- **Input Validation:** Handles invalid choices for menu navigation (e.g., non-numeric inputs where numbers are required).
- **Quiz Sheet Check:** Ensures a new quiz cannot overwrite an existing sheet with the same name.

## Support
If you found this project useful, feel free to give it a star! 
Contributions and suggestions for improvements are welcome.
