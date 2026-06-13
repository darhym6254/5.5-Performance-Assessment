# Final Exam - Python SDC205
# Student performance assessment

import csv
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.chart import PieChart, Reference

# -----------------------------------------------
# askUser function - asks for 5 numbers and totals them
# -----------------------------------------------
def askUser():
    total = 0

    # This loop runs 5 times and asks the user to enter a number each time.
    # Each number gets added to the total so we can display the sum at the end.
    for i in range(5):
        num = float(input("Enter a number: "))
        total = total + num

    print("The total of your five numbers is:", total)


# -----------------------------------------------
# askIncome function - asks for 5 names/incomes and saves to csv
# -----------------------------------------------
def askIncome():

    # This loop runs 5 times and collects a name and income from the user each time.
    # After collecting each entry, it immediately appends that data to the csv file
    # so nothing gets lost if the program crashes partway through.
    for i in range(5):
        name = input("Enter person's name: ")
        income = input("Enter their annual income: ")

        # open file in append mode so we don't overwrite existing data
        file = open("C:\\Python_SDC205\\5.5 Performance Assessment\\final.csv", "a")
        file.write("\n" + name + "," + income)
        file.close()

    print("Data saved to final.csv!")


# -----------------------------------------------
# excelPie function - reads the csv and makes a pie chart in Excel
# -----------------------------------------------
def excelPie():

    names = []
    incomes = []

    # read the csv file and pull out names and incomes
    file = open("C:\\Python_SDC205\\5.5 Performance Assessment\\final.csv", "r")
    reader = csv.reader(file)
    for row in reader:
        if len(row) < 2 or row[0].strip() == "":
            continue
        names.append(row[0].strip())
        incomes.append(int(row[1].strip().replace(",", "")))
    file.close()

    # create a new Excel workbook
    wb = openpyxl.Workbook()
    # grab the active sheet to put our data in
    ws = wb.active

    # write the headers to the sheet
    ws.append(["Name", "Income"])

    # loop through and write each name and income row to the spreadsheet
    for i in range(len(names)):
        ws.append([names[i], incomes[i]])

    # create a pie chart object
    pie = PieChart()

    # set the title of the pie chart to student ID and today's date
    pie.title = "djhymel101 June 13, 2026"

    # define the data range for the pie chart (the income column)
    data = Reference(ws, min_col=2, min_row=1, max_row=len(names) + 1)

    # add the income data to the pie chart
    pie.add_data(data, titles_from_data=True)

    # define the labels range (the names column)
    labels = Reference(ws, min_col=1, min_row=2, max_row=len(names) + 1)

    # set the labels so each slice shows the person's name
    pie.set_categories(labels)

    # add the pie chart to the worksheet at cell D2
    ws.add_chart(pie, "D2")

    # save the workbook as final.xlsx
    wb.save("C:\\Python_SDC205\\5.5 Performance Assessment\\final.xlsx")

    print("Excel pie chart saved to final.xlsx!")


# -----------------------------------------------
# verticalBar function - makes a bar chart using matplotlib
# -----------------------------------------------
def verticalBar():

    names = []
    incomes = []

    # read the csv to get the data for the bar chart
    file = open("C:\\Python_SDC205\\5.5 Performance Assessment\\final.csv", "r")
    reader = csv.reader(file)
    for row in reader:
        if len(row) < 2 or row[0].strip() == "":
            continue
        names.append(row[0].strip())
        incomes.append(int(row[1].strip().replace(",", "")))
    file.close()

    plt.bar(names, incomes)
    plt.title("djhymel101 June 13, 2026")
    plt.xlabel("Name")
    plt.ylabel("Annual Income")
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()


# -----------------------------------------------
# main program - call all the functions
# -----------------------------------------------
askUser()
askIncome()
excelPie()
verticalBar()
