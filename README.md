# BMI Calculator UserForm (Excel VBA Project)

## Project Overview
This project is a UserForm application developed in Microsoft Excel using VBA. It is designed for dietitians to calculate patients’ Body Mass Index (BMI) by entering height and weight data.

The system allows users to store patient data in Excel or calculate BMI through a simple interface.

## Intended Use
The UserForm allows users to:
- Enter patient weight and height
- Store patient data in Excel
- Calculate BMI
- Reset inputs
- Close the form

## How It Works

### 1. Data Input (CommandButton1)
- Two variables are defined: weight and height (Double data type)
- Values are entered via InputBox
- Validation is applied:
  - If weight is 0 or less, the user is prompted to enter a valid value
  - If height is 0 or less, the user is prompted to enter a valid value
- If inputs are valid, a confirmation message is shown

### 2. Data Processing (CommandButton2)

OptionButton1:
- Weight and height are written to Excel (Sheet1)
- Headers are written in the first row
- Data is written in the second row

OptionButton2:
- BMI is calculated using the formula:
  BMI = weight / height^2
- Result is displayed to the user

If no option is selected:
- User is prompted to select an option

### 3. Exit (CommandButton3)
- The UserForm is closed using:
  Unload Me

### 4. Reset Function
- Option buttons are reset to False
- Weight and height variables are reset to 0

## Key Features
- User input validation
- BMI calculation
- Data storage in Excel
- Option-based workflow
- Reset and exit functions

## Technologies Used
- Microsoft Excel
- VBA (Visual Basic for Applications)

## Result
- Option 1 stores data in Excel sheet
- Option 2 calculates and displays BMI
