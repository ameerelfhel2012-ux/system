from flask import Flask, request, render_template
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from datetime import datetime
import os

app = Flask(__name__)
EXCEL_FILE = "sales.xlsx"

def add_sale(product_name, price, quantity):
    total = float(price) * int(quantity)
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # إنشاء الملف إذا لم يكن موجود
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Sales"

        # إضافة العناوين
        headers = ["Product", "Price", "Quantity", "Total", "Date"]
        ws.append(headers)

        # تنسيق العناوين
        ws["A1"].font = Font(color="FF0000", bold=True, size=25)
        ws["B1"].font = Font(color="FF0000", bold=True, size=25)
        ws["C1"].font = Font(color="FF0000", bold=True, size=25)
        ws["D1"].font = Font(color="FF0000", bold=True, size=25)
        ws["E1"].font = Font(color="FF0000", bold=True, size=25)

        # ضبط ارتفاع الصف الأول لتناسب الخط الكبير
        ws.row_dimensions[1].height = 40

        # ضبط عرض الأعمدة مناسب للقراءة
        ws.column_dimensions["A"].width = 50
        ws.column_dimensions["B"].width = 50
        ws.column_dimensions["C"].width = 50
        ws.column_dimensions["D"].width = 50
        ws.column_dimensions["E"].width = 50

        wb.save(EXCEL_FILE)

    # إضافة البيانات الجديدة
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.append([product_name, float(price), int(quantity), total, timestamp])
    wb.save(EXCEL_FILE)

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        product_name = request.form["product_name"]
        price = request.form["price"]
        quantity = request.form["quantity"]
        add_sale(product_name, price, quantity)
        return render_template("index.html", message="تمت إضافة البيع بنجاح!")
    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True)
