from flask import Flask, request, jsonify, render_template
import openpyxl
import os

app = Flask(__name__)

EXCEL_FILE = "/app/tasks.xlsx"

# ------------------ CREATE EXCEL IF NOT EXISTS ------------------

def create_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Tasks"

        ws.append([
            "Name",
            "Date",
            "Start Time",
            "End Time",
            "Total Hours",
            "Task Completed"
        ])

        wb.save(EXCEL_FILE)

create_excel()

# ------------------ HOME ROUTE ------------------

@app.route("/")
def home():
    return render_template("index.html")

# ------------------ FORM SUBMIT ROUTE ------------------

@app.route("/submit", methods=["POST"])
def submit():

    try:

        data = request.get_json()

        if not data:
            return jsonify({"message": "No Data Received"}), 400

        name = data.get("name")
        date = data.get("date")
        start = data.get("start")
        end = data.get("end")
        hours = data.get("hours")
        task = data.get("task")

        if not name:
            return jsonify({"message": "Invalid Input"}), 400

        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active

        ws.append([
            name,
            date,
            start,
            end,
            hours,
            task
        ])

        wb.save(EXCEL_FILE)

        return jsonify({"message": "Task Saved Successfully!"})

    except Exception as e:
        print("ERROR:", str(e))
        return jsonify({"message": "Error Saving Task"}), 500

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)

