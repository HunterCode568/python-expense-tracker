from flask import Flask, render_template, request, redirect, send_file, session, flash
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func
from openpyxl import Workbook
from openpyxl import load_workbook
import os
from datetime import datetime

app = Flask(__name__)
app.secret_key = "expense_tracker_2026"

# ==========================================
# FORMAT RUPIAH
# ==========================================

def rupiah(angka):
    return "{:,.0f}".format(int(angka)).replace(",", ".")

app.jinja_env.filters["rupiah"] = rupiah

# ==========================================
# DATABASE
# ==========================================

app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///expense.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)

# ==========================================
# MODEL
# ==========================================

class Expense(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    category = db.Column(db.String(50), nullable=False)
    amount = db.Column(db.Integer, nullable=False)
    date = db.Column(db.String(20), nullable=False)

# ==========================================
# DASHBOARD
# ==========================================
@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        if username == "admin" and password == "12345":

            session["login"] = True

            return redirect("/")

        return "Username atau Password salah"

    return render_template("login.html")


# ==========================================
# DASHBOARD
# ==========================================

@app.route("/")
def home():

    if "login" not in session:
        return redirect("/login")

    keyword = request.args.get("search")
    category = request.args.get("category")
    sort = request.args.get("sort")

    query = Expense.query

    if keyword:
        query = query.filter(
            Expense.name.contains(keyword)
        )

    if category:
        query = query.filter(
            Expense.category == category
        )

    if sort == "terbaru":
        query = query.order_by(Expense.id.desc())

    elif sort == "terlama":
        query = query.order_by(Expense.id.asc())

    elif sort == "besar":
        query = query.order_by(Expense.amount.desc())

    elif sort == "kecil":
        query = query.order_by(Expense.amount.asc())

    else:
        query = query.order_by(Expense.id.desc())

    expenses = query.all()

    total_pengeluaran = sum(expense.amount for expense in expenses)

    jumlah_transaksi = len(expenses)

    pengeluaran_terbesar = max(
        [expense.amount for expense in expenses],
        default=0
    )

    rata_rata = (
        total_pengeluaran / jumlah_transaksi
        if jumlah_transaksi > 0
        else 0
    )

    return render_template(
        "index.html",
        expenses=expenses,
        total_pengeluaran=total_pengeluaran,
        jumlah_transaksi=jumlah_transaksi,
        pengeluaran_terbesar=pengeluaran_terbesar,
        rata_rata=rata_rata
    )

@app.route("/laporan")
def laporan():

    if "login" not in session:
        return redirect("/login")

    expenses = Expense.query.all()

    hari_ini = datetime.now().strftime("%Y-%m-%d")
    bulan_ini = datetime.now().strftime("%Y-%m")
    tahun_ini = datetime.now().strftime("%Y")

    total_hari = 0
    total_bulan = 0
    total_tahun = 0

    kategori = {}

    for expense in expenses:

        if expense.date == hari_ini:
            total_hari += expense.amount

        if expense.date.startswith(bulan_ini):
            total_bulan += expense.amount

        if expense.date.startswith(tahun_ini):
            total_tahun += expense.amount

        if expense.category not in kategori:
            kategori[expense.category] = 0

        kategori[expense.category] += expense.amount

    kategori_terbesar = "-"

    if kategori:
        kategori_terbesar = max(
            kategori,
            key=kategori.get
        )

    return render_template(
        "laporan.html",
        total_hari=total_hari,
        total_bulan=total_bulan,
        total_tahun=total_tahun,
        kategori_terbesar=kategori_terbesar
    )

@app.route("/about")
def about():

    if "login" not in session:
        return redirect("/login")

    return render_template("about.html")
# ==========================================
# TAMBAH
# ==========================================

@app.route("/add", methods=["GET", "POST"])
def add_expense():

    if request.method == "POST":
        name = request.form["name"].strip()
        category = request.form["category"]
        amount = int(request.form["amount"])
        date = request.form["date"]

        if name == "":
            flash("Nama pengeluaran tidak boleh kosong.", "danger")
            return redirect("/add")

        if amount <= 0:
            flash("Nominal harus lebih dari 0.", "danger")
            return redirect("/add")

        if date == "":
            flash("Tanggal harus diisi.", "danger")
            return redirect("/add")

        data = Expense(
            name=name,
            category=category,
            amount=amount,
            date=date
        )
        db.session.add(data)
        db.session.commit()

        flash("Data berhasil ditambahkan.", "success")

        return redirect("/")

    return render_template("add_expense.html")

# ==========================================
# EDIT
# ==========================================

@app.route("/edit/<int:id>", methods=["GET", "POST"])
def edit_expense(id):

    expense = Expense.query.get_or_404(id)

    if request.method == "POST":

        expense.name = request.form["name"]
        expense.category = request.form["category"]
        expense.amount = int(request.form["amount"])
        expense.date = request.form["date"]

        db.session.commit()

        flash("Data berhasil diperbarui.", "warning")

        return redirect("/")

    return render_template(
        "edit_expense.html",
        expense=expense
    )

# ==========================================
# DELETE
# ==========================================

@app.route("/delete/<int:id>")
def delete_expense(id):

    expense = Expense.query.get_or_404(id)

    db.session.delete(expense)
    db.session.commit()

    flash("Data berhasil dihapus.", "danger")

    return redirect("/")

# ==========================================
# EXPORT EXCEL
# ==========================================

@app.route("/export")
def export_excel():

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Data Pengeluaran"

    sheet.append([
        "No",
        "Nama",
        "Kategori",
        "Nominal",
        "Tanggal"
    ])

    expenses = Expense.query.order_by(
        Expense.id.asc()
    ).all()

    nomor = 1

    for expense in expenses:

        sheet.append([
            nomor,
            expense.name,
            expense.category,
            expense.amount,
            expense.date
        ])

        nomor += 1

    filename = "pengeluaran.xlsx"

    workbook.save(filename)

    return send_file(
        filename,
        as_attachment=True
    )
# ==========================================
# import excel
# ==========================================
@app.route("/import", methods=["GET", "POST"])
def import_excel():
    if request.method == "POST":
        file = request.files.get("file")
        if file:
            filename = "import.xlsx"
            file.save(filename)
            workbook = load_workbook(filename)
            sheet = workbook.active
            for row in sheet.iter_rows(min_row=2, values_only=True):
                data = Expense(
                    name=row[1],
                    category=row[2],
                    amount=int(row[3]),
                    date=row[4]
                )
                db.session.add(data)
            db.session.commit()
            os.remove(filename)
            flash("Data Excel berhasil diimport.", "info")
            return redirect("/")
    return render_template("import_excel.html")
# ==========================================
# LOGOUT
# ==========================================
@app.route("/logout")
def logout():
        session.clear()

        flash("Anda berhasil logout.", "secondary")

        return redirect("/login")
# ==========================================
# MAIN
# ==========================================

if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    app.run(debug=True)