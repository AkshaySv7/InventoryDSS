from flask import Flask, render_template, request, redirect, session
import pandas as pd
from datetime import date

app = Flask(__name__)
app.secret_key = "inventory_secret_key"

INVENTORY_FILE = "inventory.xlsx"
SALES_FILE = "sales.xlsx"
USERS_FILE = "users.xlsx"

# ---------------- DSS LOGIC ----------------

def get_inventory_status():
    inventory = pd.read_excel(INVENTORY_FILE)
    alerts = inventory[inventory["Current_Stock"] < inventory["Threshold"]]
    return inventory, alerts


def sales_summary_by_date(selected_date):
    sales = pd.read_excel(SALES_FILE)
    sales["Date"] = pd.to_datetime(sales["Date"]).dt.date

    return (
        sales[sales["Date"] == selected_date]
        .groupby("Product_ID")["Quantity Sold"]
        .sum()
        .reset_index()
    )


def inventory_sales_dss():
    inventory = pd.read_excel(INVENTORY_FILE)
    sales = pd.read_excel(SALES_FILE)

    sales_summary = (
        sales.groupby("Product_ID")["Quantity Sold"]
        .sum()
        .reset_index()
    )

    dss = pd.merge(inventory, sales_summary, on="Product_ID", how="left").fillna(0)

    dss["Decision"] = dss.apply(
        lambda row: "Restock"
        if row["Current_Stock"] < row["Threshold"]
        else "No Action",
        axis=1
    )

    return dss


def classify_products():
    inventory = pd.read_excel(INVENTORY_FILE)
    sales = pd.read_excel(SALES_FILE)

    sales["Date"] = pd.to_datetime(sales["Date"]).dt.date

    summary = (
        sales.groupby("Product_ID")
        .agg(
            total_sold=("Quantity Sold", "sum"),
            days_sold=("Date", "nunique")
        )
        .reset_index()
    )

    summary["Avg Daily Sales"] = summary["total_sold"] / summary["days_sold"]

    summary["Category"] = summary["Avg Daily Sales"].apply(
        lambda avg: "Fast Moving" if avg >= 10 else
                    "Medium Moving" if avg >= 5 else
                    "Slow Moving"
    )

    return pd.merge(
        inventory[["Product_ID", "Product_Name"]],
        summary,
        on="Product_ID",
        how="left"
    ).fillna(0).to_dict(orient="records")

def calculate_payroll():
    emp = pd.read_excel("employees.xlsx")

    try:
        att = pd.read_excel("attendance.xlsx")
    except:
        return []

    present = att[att["Status"] == "Present"]
    present_days = present.groupby("Employee_ID").size().reset_index(name="Days")

    payroll = []

    for _, row in emp.iterrows():
        days = present_days[present_days["Employee_ID"] == row["Employee_ID"]]
        days = days["Days"].values[0] if not days.empty else 0

        salary = (row["Base_Salary"] / 30) * days

        payroll.append({
            "Employee_ID": row["Employee_ID"],
            "Name": row["Name"],
            "Salary": round(salary, 2)
        })

    return payroll

def hrm_dss():
    att = pd.read_excel("attendance.xlsx")
    summary = att.groupby("Employee_ID")["Status"].value_counts().unstack(fill_value=0)

    decisions = []

    for emp_id, row in summary.iterrows():
        if row.get("Present", 0) < 10:
            decision = "Attendance Warning"
        else:
            decision = "Satisfactory"

        decisions.append({
            "Employee_ID": emp_id,
            "Decision": decision
        })

    return decisions

# ---------------- AUTH ROUTES ----------------

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]

        users = pd.read_excel(USERS_FILE)
        user = users[
            (users["Username"] == username) &
            (users["Password"] == password)
        ]

        if not user.empty:
            session["user"] = username
            session["role"] = user.iloc[0]["Role"]
            return redirect("/")
        else:
            return "❌ Invalid credentials"

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect("/login")


# ---------------- MAIN ROUTES ----------------

@app.route("/", methods=["GET", "POST"])
def index():
    if "user" not in session:
        return redirect("/login")

    inventory, alerts = get_inventory_status()
    dss = inventory_sales_dss()
    classification = classify_products()

    sales_summary = None
    if request.method == "POST":
        selected_date = request.form["sale_date"]
        sales_summary = sales_summary_by_date(
            pd.to_datetime(selected_date).date()
        )

    return render_template(
        "index.html",
        inventory=inventory.to_dict(orient="records"),
        alerts=alerts.to_dict(orient="records"),
        sales=sales_summary.to_dict(orient="records") if sales_summary is not None else None,
        classification=classification,
        restock=dss.to_dict(orient="records"),
        dss=dss.to_dict(orient="records")
    )


@app.route("/sell", methods=["POST"])
def sell():
    product_id = int(request.form["product_id"])
    quantity = int(request.form["quantity"])

    inventory = pd.read_excel(INVENTORY_FILE)
    sales = pd.read_excel(SALES_FILE)

    current_stock = inventory.loc[
        inventory["Product_ID"] == product_id, "Current_Stock"
    ].values[0]

    if current_stock < quantity:
        return "❌ Insufficient stock"

    inventory.loc[
        inventory["Product_ID"] == product_id, "Current_Stock"
    ] -= quantity

    new_sale = pd.DataFrame([{
        "Product_ID": product_id,
        "Quantity Sold": quantity,
        "Date": date.today()
    }])

    sales = pd.concat([sales, new_sale], ignore_index=True)

    inventory.to_excel(INVENTORY_FILE, index=False)
    sales.to_excel(SALES_FILE, index=False)

    return redirect("/")


@app.route("/add", methods=["POST"])
def add():
    product_id = int(request.form["product_id"])
    quantity = int(request.form["quantity"])

    inventory = pd.read_excel(INVENTORY_FILE)
    inventory.loc[
        inventory["Product_ID"] == product_id, "Current_Stock"
    ] += quantity

    inventory.to_excel(INVENTORY_FILE, index=False)
    return redirect("/")


@app.route("/export_dss")
def export_dss():
    dss = inventory_sales_dss()
    dss.to_excel("dss_output.xlsx", index=False)
    return "✅ DSS Output Exported to dss_output.xlsx"
    


@app.route("/hrm/attendance", methods=["POST"])
def mark_attendance():
    emp_id = int(request.form["emp_id"])
    date = request.form["date"]
    status = request.form["status"]

    try:
        df = pd.read_excel("attendance.xlsx")
    except:
        df = pd.DataFrame(columns=["Employee_ID", "Date", "Status"])

    new_row = {
        "Employee_ID": emp_id,
        "Date": date,
        "Status": status
    }

    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    df.to_excel("attendance.xlsx", index=False)

    return redirect("/hrm")

@app.route("/hrm", methods=["GET", "POST"])
def hrm():
    emp = pd.read_excel("employees.xlsx")
    payroll = calculate_payroll()

    try:
        att = pd.read_excel("attendance.xlsx")
        summary = (
            att[att["Status"] == "Present"]
            .groupby("Employee_ID")
            .size()
            .reset_index(name="Present_Days")
        )
    except:
        summary = []

    # 🔥 ADD THIS BLOCK
    try:
        perf = pd.read_excel("performance.xlsx")
        perf = pd.merge(
            perf,
            emp[["Employee_ID", "Name"]],
            on="Employee_ID",
            how="left"
        )
        performance_data = perf.to_dict(orient="records")
    except:
        performance_data = []

    return render_template(
        "hrm.html",
        employees=emp.to_dict(orient="records"),
        attendance=summary.to_dict(orient="records") if len(summary) else [],
        payroll=payroll,
        performance=performance_data   # 🔥 ADD THIS
    )


@app.route("/hrm/performance", methods=["POST"])
def add_performance():
    emp_id = int(request.form["emp_id"])
    month = request.form["month"]
    rating = request.form["rating"]

    try:
        df = pd.read_excel("performance.xlsx")
    except:
        df = pd.DataFrame(columns=["Employee_ID", "Month", "Rating"])

    new_row = {
        "Employee_ID": emp_id,
        "Month": month,
        "Rating": rating
    }

    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    df.to_excel("performance.xlsx", index=False)

    return redirect("/hrm")

@app.route("/hrm/recruit", methods=["POST"])
def recruit_employee():
    name = request.form["name"]
    department = request.form["department"]
    role = request.form["role"]
    salary = int(request.form["salary"])

    # Read employee file
    employees = pd.read_excel("employees.xlsx")

    # Auto-generate Employee ID
    new_id = employees["Employee_ID"].max() + 1

    new_employee = {
        "Employee_ID": new_id,
        "Name": name,
        "Department": department,
        "Role": role,
        "Base_Salary": salary
    }

    employees = pd.concat(
        [employees, pd.DataFrame([new_employee])],
        ignore_index=True
    )

    employees.to_excel("employees.xlsx", index=False)

    return redirect("/hrm")

@app.route("/hrm/add_employee", methods=["POST"])
def add_employee():
    name = request.form["name"]
    department = request.form["department"]
    salary = int(request.form["salary"])

    employees = pd.read_excel("employees.xlsx")
    new_id = employees["Employee_ID"].max() + 1 if not employees.empty else 1

    new_employee = {
        "Employee_ID": new_id,
        "Name": name,
        "Department": department,
        "Role": "Staff",
        "Base_Salary": salary
    }

    employees = pd.concat([employees, pd.DataFrame([new_employee])], ignore_index=True)
    employees.to_excel("employees.xlsx", index=False)

    return redirect("/hrm")




if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)

