
import pandas as pd
import os
from data import data
import matplotlib.pyplot as plt
from graphviz import Digraph



file = "students.xlsx"
total_file = "total.xlsx"

if not os.path.exists(file):    

    df = pd.DataFrame(data)
    df.to_excel(file, index=False)


def calculate():

    df = pd.read_excel(file)

    subjects = ["Tamil", "English", "Maths", "Science", "Computer"]

    df["Total"] = df[subjects].sum(axis=1)

    df["Result"] = df[subjects].apply(
        lambda row: "PASS" if all(row >= 35) else "FAIL",
        axis=1
    )

    result = df[["ID", "Name", "Total", "Result"]]

    result.to_excel(total_file, index=False)
def insert():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid in df["ID"].values:
        print("ID Already Exists")
        return

    name = input("Enter Name: ")
    dept = input("Enter Department: ")
    age = int(input("Enter Age: "))
    tamil = int(input("Enter Tamil Mark: "))
    english = int(input("Enter English Mark: "))
    maths = int(input("Enter Maths Mark: "))
    science = int(input("Enter Science Mark: "))
    computer = int(input("Enter Computer Mark: "))

    marks = [tamil, english, maths, science, computer]

    if any(mark < 0 or mark > 100 for mark in marks):
        print("Invalid Marks! Enter marks between 0 and 100")
        return

    new_data = pd.DataFrame([{
        "ID": sid,
        "Name": name,
        "Age": age,
        "Department": dept,
        "Tamil": tamil,
        "English": english,
        "Maths": maths,
        "Science": science,
        "Computer": computer
    }])

    df = pd.concat([df, new_data], ignore_index=True)

    df = df.sort_values(by="ID").reset_index(drop=True)
    df.to_excel(file, index=False)

    calculate()

    print("Student Inserted Successfully!")


# View
def view():

    df = pd.read_excel(file)

    print("\n1. View All")
    print("2. View Single")

    ch = input("Enter Choice: ")

    if ch == "1":

        print(df.to_string(index=False))

    elif ch == "2":

        sid = int(input("Enter ID: "))

        result = df[df["ID"] == sid]

        if not result.empty:
            print(result.to_string(index=False))
        else:
            print("Student Not Found")


# Update
def update():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    print("\n1. Update Name")
    print("2. Update Department")
    print("3. Update Marks")

    ch = input("Enter Choice: ")

    if ch == "1":

        name = input("Enter New Name: ")
        df.loc[df["ID"] == sid, "Name"] = name

    elif ch == "2":

        dept = input("Enter New Department: ")
        df.loc[df["ID"] == sid, "Department"] = dept

    elif ch == "3":

        print("\n1. Tamil")
        print("2. English")
        print("3. Maths")
        print("4. Science")
        print("5. Computer")

        sub = input("Select Subject: ")

        subjects = {
            "1": "Tamil",
            "2": "English",
            "3": "Maths",
            "4": "Science",
            "5": "Computer"
        }

        if sub not in subjects:
            print("Invalid Subject")
            return

        mark = int(input("Enter New Mark: "))

        if mark < 0 or mark > 100:
            print("Invalid Mark")
            return

        df.loc[df["ID"] == sid, subjects[sub]] = mark

    else:
        print("Invalid Choice")
        return

    df.to_excel(file, index=False)

    calculate()

    print("Student Updated Successfully!")


# Delete
def delete():

    df = pd.read_excel(file)

    sid = int(input("Enter ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    df = df[df["ID"] != sid]

    df.to_excel(file, index=False)

    calculate()

    print("Student Deleted Successfully!")

def enter_marks():

    df = pd.read_excel(file)

    sid = int(input("Enter Student ID: "))

    if sid not in df["ID"].values:
        print("Student Not Found")
        return

    print("Enter 5 Subject Marks")

    tamil = int(input("Tamil: "))
    english = int(input("English: "))
    maths = int(input("Maths: "))
    science = int(input("Science: "))
    computer = int(input("Computer: "))

    marks = [tamil, english, maths, science, computer]

    if any(mark < 0 or mark > 100 for mark in marks):
        print("Invalid Marks")
        return

    df.loc[df["ID"] == sid, "Tamil"] = tamil
    df.loc[df["ID"] == sid, "English"] = english
    df.loc[df["ID"] == sid, "Maths"] = maths
    df.loc[df["ID"] == sid, "Science"] = science
    df.loc[df["ID"] == sid, "Computer"] = computer

    df.to_excel(file, index=False)

    calculate()

    print("Marks Entered Successfully!")
# View Total
def view_total():

    calculate()

    df = pd.read_excel(total_file)

    print("\nSTUDENT TOTAL MARKS")

    print(df[["ID", "Name", "Total"]].to_string(index=False))

def view_result():

    calculate()

    df = pd.read_excel(total_file)

    print("\nSTUDENT RESULTS")

    print(df[["ID", "Name", "Result"]].to_string(index=False))

# Charts

def charts():

    while True:

        print("\n===== STUDENT ANALYSIS =====")
        print("1. Line Chart - Subject Average")
        print("2. Pie Chart - Result Analysis")
        print("3. Histogram - Marks Distribution")
        print("4. Bar Chart - Total Marks")
        print("5. Flowchart")
        print("6. Back")

        ch = input("Enter Choice: ")

        df = pd.read_excel(file)
        calculate()
        total = pd.read_excel(total_file)

        subjects = ["Tamil", "English", "Maths", "Science", "Computer"]

        if ch == "1":

            average = df[subjects].mean()

            plt.plot(
                subjects,
                average,
                marker="o"
            )

            plt.xlabel("Subjects")
            plt.ylabel("Average Marks")
            plt.title("Subject Average Analysis")
            plt.grid()
            plt.show()

        elif ch == "2":

            result = total["Result"].value_counts()

            plt.pie(
                result,
                labels=result.index,
                autopct="%1.1f%%"
            )

            plt.title("Student Pass and Fail Analysis")
            plt.show()

        elif ch == "3":

            marks = df[subjects].values.flatten()

            plt.hist(
                marks,
                bins=[0, 20, 40, 60, 80, 100],
                edgecolor="black"
            )

            plt.xlabel("Marks Range")
            plt.ylabel("Number of Marks")
            plt.title("Marks Distribution")
            plt.show()

        elif ch == "4":

            plt.bar(total["Name"], total["Total"])

            plt.xlabel("Student Name")
            plt.ylabel("Total Marks")
            plt.title("Student Total Marks Analysis")
            plt.xticks(rotation=45)
            plt.tight_layout()
            plt.show()

        elif ch == "5":

            flowchart()

        elif ch == "6":
            break

        else:
            print("Invalid Choice")

def flowchart():

    dot = Digraph("Employee Analysis")

    dot.attr(rankdir="LR", splines="curved", nodesep="0.5", ranksep="0.8")

    dot.attr("node", fontname="Arial", style="filled",
             shape="box", color="black")

    dot.node("A", "START", shape="circle", fillcolor="palegreen")

    dot.node("B", "Load Employee Data", fillcolor="lightblue")
    dot.node("C", "Main Menu", shape="hexagon", fillcolor="lightyellow")
    dot.node("D", "Add Employee", fillcolor="lavender")
    dot.node("E", "View Employee", fillcolor="lavender")
    dot.node("F", "Update Employee", fillcolor="lavender")
    dot.node("G", "Delete Employee", fillcolor="lavender")

    dot.node("H", "Calculate Salary", fillcolor="lightcyan")
    dot.node("I", "Salary Analysis", fillcolor="lightcyan")

    dot.node("J", "Generate Charts", shape="parallelogram",
             fillcolor="wheat")
    dot.node("K", "Save Changes", shape="cylinder",
             fillcolor="lightpink")

    dot.node("L", "Exit", shape="doublecircle", fillcolor="salmon")

    dot.edge("A", "B")
    dot.edge("B", "C")

    dot.edge("C", "D", label="1")
    dot.edge("C", "E", label="2")
    dot.edge("C", "F", label="3")
    dot.edge("C", "G", label="4")
    dot.edge("C", "H", label="5")
    dot.edge("C", "J", label="6")
    dot.edge("C", "L", label="7")

    dot.edge("D", "K")
    dot.edge("F", "K")
    dot.edge("G", "K")

    dot.edge("K", "C")
    dot.edge("E", "C")

    dot.edge("H", "I")
    dot.edge("I", "C")

    dot.edge("J", "C")

    dot.render("employee_analysis_flow", format="png", view=True)


flowchart()


while True:

    print("\n===== STUDENT MANAGEMENT SYSTEM =====")

    print("1. Insert")
    print("2. View")
    print("3. Update")
    print("4. Delete")
    print("5. View Total Marks")
    print("6. View Result")
    print("7. Charts")
    print("8. exit")

    ch = input("Enter Choice: ")

    if ch == "1":
        insert()

    elif ch == "2":
        view()

    elif ch == "3":
        update()

    elif ch == "4":
        delete()

    elif ch == "5":
        view_total()

    elif ch == "6":
        view_result()

    elif ch == "7":
        charts()
        
    elif ch == "8":
        print("Thank You!")
        break
    else:
        print("Invalid Choice")