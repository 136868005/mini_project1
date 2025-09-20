from flask import Flask, render_template, request, redirect, url_for, flash, send_file
import sqlite3
import os
import pandas as pd
import io


app = Flask(__name__)
app.secret_key = "mysecretkey"

USERNAME = "admin"
PASSWORD = "1313**"

def init_db():
    
    if not os.path.exists('database.db'):

        output = io.StringIO()
        df.to_csv(output, index=False, encoding='utf-8-sig') 
        conn = sqlite3.connect('database.db')
        c = conn.cursor()
        c.execute('''CREATE TABLE orders (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        company TEXT NOT NULL,
                        order_date TEXT NOT NULL,
                        paid REAL NOT NULL)''')
        conn.commit()
        conn.close()


@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username")
        password = request.form.get("password")
        if username == USERNAME and password == PASSWORD:
            flash("Login สำเร็จ!", "success")
            return redirect(url_for("home"))
        else:
            flash("Username หรือ Password ไม่ถูกต้อง", "error")
    return render_template("index.html")

@app.route("/home", methods=["GET"])
def home():
    filter_month = request.args.get('filter_month')
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    if filter_month:
        c.execute("SELECT * FROM orders WHERE substr(order_date,1,7)=?", (filter_month,))
    else:
        c.execute("SELECT * FROM orders")
    orders = c.fetchall()
    conn.close()
    return render_template("home.html", orders=orders, selected_month=filter_month)


@app.route("/save_order", methods=["POST"])
def save_order():
    company = request.form['company']
    order_date = request.form['order_date']
    paid = request.form['paid']

    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("INSERT INTO orders (company, order_date, paid) VALUES (?,?,?)",
              (company, order_date, paid))
    conn.commit()
    conn.close()
    flash("✅ บันทึกข้อมูลเรียบร้อยแล้ว", "success")
    return redirect(url_for("home"))

@app.route("/edit/<int:order_id>", methods=["GET", "POST"])
def edit_order(order_id):
    conn = sqlite3.connect('database.db')
    c = conn.cursor()

    if request.method == "POST":
        company = request.form['company']
        order_date = request.form['order_date']
        paid = request.form['paid']

        c.execute("UPDATE orders SET company=?, order_date=?, paid=? WHERE id=?",
                  (company, order_date, paid, order_id))
        conn.commit()
        conn.close()
        flash("✅ แก้ไขข้อมูลเรียบร้อยแล้ว", "success")
        return redirect(url_for("home"))

    c.execute("SELECT * FROM orders WHERE id=?", (order_id,))
    order = c.fetchone()
    conn.close()
    return render_template("edit.html", order=order)

@app.route("/delete/<int:order_id>", methods=["POST"])
def delete_order(order_id):
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    c.execute("DELETE FROM orders WHERE id=?", (order_id,))
    conn.commit()
    conn.close()
    flash("❌ ลบข้อมูลเรียบร้อยแล้ว", "success")
    return redirect(url_for("home"))


@app.route("/export_excel", methods=["GET"])
def export_excel():
    filter_month = request.args.get('filter_month')
    conn = sqlite3.connect('database.db')
    c = conn.cursor()
    if filter_month:
        c.execute("SELECT * FROM orders WHERE substr(order_date,1,7)=?", (filter_month,))
    else:
        c.execute("SELECT * FROM orders")
    data = c.fetchall()
    conn.close()

    df = pd.DataFrame(data, columns=['ID', 'บริษัท', 'วันที่', 'ยอดเงินที่จ่าย'])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Orders')

        # สไตล์ภาษาไทย
        workbook = writer.book
        worksheet = writer.sheets['Orders']
        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'valign': 'middle',
            'align': 'center',
            'bg_color': "#F097B5",
            'border': 1,
            'font_name': 'Tahoma'
        })
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
            worksheet.set_column(col_num, col_num, 20)

    output.seek(0)
    return send_file(output,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,
                     download_name=f'orders_{filter_month if filter_month else "all"}.xlsx')

if __name__ == "__main__":
    init_db()
    app.run(debug=True)
