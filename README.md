# Value Max savings calculation tool
This tool calculates savings based on a file submitted with claim counts by drug, and the sources listed below

Author: Amy Carlson
Create Date: 03/28/2024

## Sources
    prod-edap-ws-ae.DL_Specialty.Value_Max_Drug_List
    prod-edap-ws-ae.DL_Specialty.Value_Max_ICP
    prod-edap-ws-ae.DL_Specialty.Value_Max_LDD

## Info 
All three tables contain data provided by Sarah Romans in the original Value Max Quote Template tool (an excel file with formulas).
These tables require reload from csv if the data needs to be refreshed/updated.
Python scripts to reload these tables are found within this repository.

## Instructions for Updating Tables:
1. You will receive an Excel file with 4 tabs.
2. See steps below to copy data from each tab of the Excel file and paste into the respective CSV labeled files:
    IMPORTANT: You need to follow these copy and paste instructions very carefully 
    1) Open the CSV files located here : J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\Value Max Quote Tool\Files to load
    2) Open the new file and click on the Tab that corresponds to the open CSV file.
    3) Make sure the tab name you copy from the Excel file corresponds to the CSV file you are pasting to.
    4) On the CSV file select all data by clicking top left triangle or using ctrl A
    5) Right click and select �Clear contents� do NOT use delete or you will erase formatting.
    6) Go back to Excel file and copy all the data,
    7) Go back to csv file and right click on cell A1 to select Special Paste -values. Must NOT use regular paste or formatting will be wiped. Make sure the formatting looks the same as before you deleted the previous data(it will be different from the excel file).
    8) If a header field contains a year, make sure you remove the year from the header field after pasting.
    9) Save the csv file
    10) Repeat steps 1-9 for the other three tabs of the Excel file.
3. Open the Python program from the Repo https://github.com/Lord-of-the-Repos/Value_Max_Tool.git
4. Run each Python program

## Updating the Script
When updated, the python script needs to be compiled using pyinstaller using the following commands

cd "the directory the python file is located" 
pyinstaller --onefile Value_Max_Tool.py

The compiled exe file is found in the dist folder.