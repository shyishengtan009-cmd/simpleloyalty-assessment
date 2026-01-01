from flask import Flask, render_template
from openpyxl import load_workbook

app = Flask(__name__)

EXCEL_FILE = "static/table.xlsx"

@app.route("/")
def index():
    workbook = load_workbook(EXCEL_FILE, data_only=True)
    worksheet = workbook.active   

    # ----- TABLE 1 -----
    table1 = []
    for row in worksheet.iter_rows(values_only=True):
        table1.append(row)

    # ----- TABLE 2 (calculated from real cells) -----
    a5 = worksheet["A5"].value
    a20 = worksheet["A20"].value
    a15 = worksheet["A15"].value
    a7 = worksheet["A7"].value
    a13 = worksheet["A13"].value
    a12 = worksheet["A12"].value

    table2 = [
        {"category": "Alpha", "value": int(a5 + a20)},
        {"category": "Beta", "value": a15 / a7},
        {"category": "Charlie", "value": int(a13 * a12)},
    ]




    return render_template("index.html", table1=table1, table2=table2)

if __name__ == "__main__":
    app.run(debug=True)
