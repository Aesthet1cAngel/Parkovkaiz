# Приложение «Аренда парковочных мест — Ижевск»
import os
import random
from datetime import datetime, timedelta
from functools import wraps

import pyodbc
from flask import Flask, abort, flash, redirect, render_template, request, session, url_for

from project_api import load_extra, weather

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "parking.accdb")
app = Flask(__name__)
app.secret_key = "change-me-please"   # ключ для подписи сессий


# Работа с базой данных
def connect():
    return pyodbc.connect(r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=" + DB_PATH)


def select(sql, args=(), one=False):
    """SELECT-запрос. Возвращает список строк или одну строку (None, если ничего не найдено)."""
    con = connect()
    try:
        cur = con.cursor()
        cur.execute(sql, args)
        rows = cur.fetchall()
        return (rows[0] if rows else None) if one else rows
    finally:
        con.close()


def execute(sql, args=()):
    """INSERT, UPDATE или DELETE без результата."""
    con = connect()
    try:
        con.cursor().execute(sql, args)
        con.commit()
    finally:
        con.close()


def insert(sql, args=()):
    """INSERT, который возвращает код новой записи."""
    con = connect()
    try:
        cur = con.cursor()
        cur.execute(sql, args)
        con.commit()
        return int(cur.execute("SELECT @@IDENTITY").fetchone()[0])
    finally:
        con.close()


# Ограничение доступа
def login_required(f):
    """Страница только для вошедших пользователей."""
    @wraps(f)
    def wrapper(*args, **kwargs):
        if "uid" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return wrapper


def admin_required(f):
    """Страница только для администратора."""
    @wraps(f)
    def wrapper(*args, **kwargs):
        if session.get("role") != "администратор":
            flash("Нужны права администратора")
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return wrapper


# Вход и регистрация
@app.route("/")
def index():
    return redirect(url_for("admin" if session.get("role") == "администратор" else "places"))


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        name = request.form["full_name"].strip()
        email = request.form["email"].strip().lower()
        phone = request.form["phone"].strip()
        password = request.form["password"]
        if not name or not email or len(password) < 4:
            flash("Заполните все поля (пароль от 4 символов)")
        elif select("SELECT код FROM Пользователи WHERE почта=?", (email,), one=True):
            flash("Такой email уже зарегистрирован")
        else:
            uid = insert("INSERT INTO Пользователи (ФИО, почта, телефон, пароль, роль) VALUES (?,?,?,?,?)",
                         (name, email, phone, password, "пользователь"))
            session.update(uid=uid, role="пользователь", name=name)
            return redirect(url_for("places"))
    return render_template("auth.html", mode="register")


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = request.form["email"].strip().lower()
        user = select("SELECT * FROM Пользователи WHERE почта=?", (email,), one=True)
        if user and user.пароль == request.form["password"]:
            session.update(uid=user.код, role=user.роль, name=user.ФИО)
            return redirect(url_for("index"))
        flash("Неверный email или пароль")
    return render_template("auth.html", mode="login")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# Список мест
@app.route("/places")
@login_required
def places():
    now = datetime.now()
    rows = select("SELECT код, номер_места, адрес, зона FROM Места WHERE активно=True ORDER BY код")
    # коды мест, занятых прямо сейчас (бронь уже началась и ещё не закончилась)
    busy = {r.код_места for r in select(
        "SELECT код_места FROM Брони WHERE статус<>'отменена' AND начало<=? AND окончание>?", (now, now))}
    tariffs = select("SELECT * FROM Тарифы ORDER BY цена_за_час DESC")
    return render_template("places.html", places=rows, busy=busy, tariffs=tariffs,
                           now=now.strftime("%Y-%m-%dT%H:%M"))


# Бронирование
@app.route("/book", methods=["POST"])
@login_required
def book():
    # 1. Данные формы
    try:
        place_id = int(request.form["place_id"])
        tariff_id = int(request.form["tariff_id"])
        hours = int(request.form["hours"])
        start = datetime.strptime(request.form["start"], "%Y-%m-%dT%H:%M")
    except (ValueError, KeyError):
        flash("Проверьте данные формы")
        return redirect(url_for("places"))

    # 2. Тариф и место должны существовать, место — быть активным
    tariff = select("SELECT * FROM Тарифы WHERE код=?", (tariff_id,), one=True)
    place = select("SELECT код FROM Места WHERE код=? AND активно=True", (place_id,), one=True)
    if not tariff or not place:
        flash("Место или тариф не найдены")
        return redirect(url_for("places"))

    # 3. Часы должны входить в диапазон тарифа
    if not tariff.мин_часов <= hours <= tariff.макс_часов:
        flash(f"Для тарифа «{tariff.название_тарифа}» доступно {tariff.мин_часов}–{tariff.макс_часов} ч")
        return redirect(url_for("places"))

    # 4. Время начала не должно быть в прошлом (допуск 5 минут)
    if start < datetime.now() - timedelta(minutes=5):
        flash("Время начала уже прошло")
        return redirect(url_for("places"))

    # 5. Место не должно быть занято на это время: ищем брони, пересекающиеся с новой по времени
    end = start + timedelta(hours=hours)
    overlap = select("SELECT COUNT(*) AS количество FROM Брони "
                     "WHERE код_места=? AND статус<>'отменена' AND начало<? AND окончание>?",
                     (place_id, end, start), one=True)
    if overlap.количество:
        flash("Место занято на это время")
        return redirect(url_for("places"))

    # 6. Стоимость = цена за час × число часов; создаём бронь и платёж
    total = round(float(tariff.цена_за_час) * hours, 2)
    booking_id = insert(
        "INSERT INTO Брони (код_пользователя, код_места, код_тарифа, начало, часов, окончание, итого, статус) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (session["uid"], place_id, tariff_id, start, hours, end, total, "новая"))
    account = "40817810" + "".join(random.choice("0123456789") for _ in range(12))   # номер счёта для демо-оплаты
    insert("INSERT INTO Платежи (код_брони, номер_счета, сумма, статус) VALUES (?,?,?,?)",
           (booking_id, account, total, "ожидает"))
    return redirect(url_for("pay", booking_id=booking_id))


# Оплата брони (здесь подключён внешний API)
@app.route("/pay/<int:booking_id>", methods=["GET", "POST"])
@login_required
def pay(booking_id):
    # Бронь должна принадлежать вошедшему пользователю
    booking = select("SELECT * FROM Брони WHERE код=? AND код_пользователя=?",
                     (booking_id, session["uid"]), one=True)
    payment = select("SELECT * FROM Платежи WHERE код_брони=?", (booking_id,), one=True)
    if not booking or not payment:
        abort(404)
    if booking.статус != "новая":          # уже оплачена или отменена
        return redirect(url_for("my"))

    if request.method == "POST":           # кнопка «Оплатить» (оплата демонстрационная)
        execute("UPDATE Платежи SET статус='успешно', дата_оплаты=? WHERE код_брони=?",
                (datetime.now(), booking_id))
        execute("UPDATE Брони SET статус='оплачено' WHERE код=?", (booking_id,))
        flash("Оплата прошла успешно (демо). Место забронировано!")
        return redirect(url_for("my"))

    # Кнопка «Показать температуру сейчас» добавляет к адресу ?extra=1
    extra = None
    if request.args.get("extra") == "1":
        place = select("SELECT широта, долгота FROM Места WHERE код=?", (booking.код_места,), one=True)
        extra = load_extra(weather, place.широта, place.долгота) if place else {"error": "Место не найдено."}
    return render_template("pay.html", b=booking, pm=payment, extra=extra)


# История броней
@app.route("/my")
@login_required
def my():
    rows = select(
        "SELECT b.код, b.начало, b.окончание, b.часов, b.итого, b.статус, p.номер_места, p.адрес, t.название_тарифа "
        "FROM (Брони b INNER JOIN Места p ON b.код_места=p.код) INNER JOIN Тарифы t ON b.код_тарифа=t.код "
        "WHERE b.код_пользователя=? ORDER BY b.начало DESC", (session["uid"],))
    return render_template("my.html", bookings=rows)


# Админ-панель
@app.route("/admin")
@admin_required
def admin():
    bookings = select(
        "SELECT b.код, b.начало, b.часов, b.итого, b.статус, p.номер_места, t.название_тарифа, u.ФИО "
        "FROM ((Брони b INNER JOIN Места p ON b.код_места=p.код) "
        "INNER JOIN Тарифы t ON b.код_тарифа=t.код) INNER JOIN Пользователи u ON b.код_пользователя=u.код "
        "ORDER BY b.начало DESC")
    return render_template("admin.html", bookings=bookings,
                           places=select("SELECT * FROM Места ORDER BY код"),
                           tariffs=select("SELECT * FROM Тарифы ORDER BY код"))


@app.route("/admin/place/add", methods=["POST"])
@admin_required
def place_add():
    f = request.form
    execute("INSERT INTO Места (номер_места, адрес, зона, активно) VALUES (?,?,?,?)",
            (f["place_number"], f["address"], f["zone"], True))
    return redirect(url_for("admin"))


@app.route("/admin/place/<int:pid>/toggle")
@admin_required
def place_toggle(pid):
    """Включить или отключить место."""
    place = select("SELECT активно FROM Места WHERE код=?", (pid,), one=True)
    if place:
        execute("UPDATE Места SET активно=? WHERE код=?", (not place.активно, pid))
    return redirect(url_for("admin"))


@app.route("/admin/tariff/add", methods=["POST"])
@admin_required
def tariff_add():
    f = request.form
    try:
        execute("INSERT INTO Тарифы (название_тарифа, цена_за_час, мин_часов, макс_часов) VALUES (?,?,?,?)",
                (f["tariff_name"], float(f["price"]), int(f["min_hours"]), int(f["max_hours"])))
    except ValueError:
        flash("Проверьте числа в форме тарифа")
    return redirect(url_for("admin"))


@app.route("/admin/tariff/<int:tid>/delete")
@admin_required
def tariff_delete(tid):
    """Удалить можно только тариф, по которому нет броней."""
    used = select("SELECT COUNT(*) AS количество FROM Брони WHERE код_тарифа=?", (tid,), one=True)
    if used.количество:
        flash("Тариф уже используется в бронях, удалить нельзя")
    else:
        execute("DELETE FROM Тарифы WHERE код=?", (tid,))
    return redirect(url_for("admin"))


@app.route("/admin/booking/<int:bid>/cancel")
@admin_required
def booking_cancel(bid):
    execute("UPDATE Брони SET статус='отменена' WHERE код=?", (bid,))
    return redirect(url_for("admin"))


if __name__ == "__main__":
    app.run(debug=True)
