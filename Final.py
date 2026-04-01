print("davowe9952")

def askUser():
    total = 0

    for i in range(5):
        number = int(input("Please enter a number: "))
        total += number

    print("The sum for the 5 numbers entered is:", total)

def askIncome():
    import openpyxl

    # load the Excel file
    wb = openpyxl.load_workbook("final.xlsx")
    ws = wb.active

    # find the next empty row
    row = ws.max_row + 1

    # this loop runs 5 times to collect data for five people
    for i in range(5):
        name = input("Please enter a name: ")
        income = int(input("Please enter their income: "))

        # write to column A (name) and column B (income)
        ws["A" + str(row)] = name
        ws["B" + str(row)] = income

        row += 1

    # save the Excel file
    wb.save("final.xlsx")

def excelPie():
    # import the libraries needed to work with Excel files and create a pie chart
    import openpyxl
    from openpyxl.chart import PieChart, Reference
    from datetime import datetime

    # load the existing Excel file that already contains the data
    wb = openpyxl.load_workbook("final.xlsx")

    # get the active worksheet so we can read the names and incomes
    ws = wb.active

    # get the total number of rows that contain data
    rows = ws.max_row

    # this loop converts all income values in column B to integers
    # this is needed so the pie chart can use the numbers correctly
    for row in range(1, rows + 1):
        ws["B" + str(row)] = int(ws["B" + str(row)].value)

    # create a reference for the names in column A
    # min_row is 1 because there is no header row in this file
    labels = Reference(ws, min_col=1, min_row=1, max_row=rows)

    # create a reference for the income values in column B
    # min_row is 1 because the data starts on the first row
    data = Reference(ws, min_col=2, min_row=1, max_row=rows)

    # create the PieChart object
    pie = PieChart()

    # create today's date in Month Day, Year format for the chart title
    today = datetime.now().strftime("%B %d, %Y")

    # set the title of the chart to the student ID and today's date
    pie.title = "davowe9952 " + today

    # add the numerical data to the pie chart
    pie.add_data(data)

    # set the category labels for each slice of the pie chart
    pie.set_categories(labels)

    # place the pie chart into the worksheet starting at cell D10
    ws.add_chart(pie, "D10")

    # save the workbook with the chart included
    wb.save("final.xlsx")

def verticalBar():
    # import libraries for Excel and plotting
    import openpyxl
    import matplotlib.pyplot as plt
    from datetime import datetime

    # load the Excel file
    wb = openpyxl.load_workbook("final.xlsx")
    ws = wb.active

    # lists to store names and incomes
    names = []
    incomes = []

    # get total number of rows
    rows = ws.max_row

    # loop through each row to collect data
    for row in range(1, rows + 1):
        # append names from column A
        names.append(ws["A" + str(row)].value)
        
        # append incomes from column B (cast to int)
        incomes.append(int(ws["B" + str(row)].value))

    # create today's date for the title
    today = datetime.now().strftime("%B %d, %Y")

    # create the bar graph
    plt.bar(names, incomes, label="Income")

    # set the title with student ID and date
    plt.title("davowe9952 " + today)

    # label the axes
    plt.xlabel("Name")
    plt.ylabel("Income")

    # show the legend
    plt.legend()

    # display the graph
    plt.show()

askUser()
askIncome()
excelPie()
verticalBar()

