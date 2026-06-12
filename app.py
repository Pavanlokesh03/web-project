# app.py
import language
from flask import Flask, render_template, request, redirect, url_for, session
import pandas as pd
import os
import re
import pickle
from openpyxl import Workbook
from datetime import datetime
from language import translations

app = Flask(__name__)
app.secret_key = "agrirent_secret_key"

def t(key):
    lang = session.get("lang", "en")
    return language.translations.get(lang, {}).get(key, key)


# context processor
@app.context_processor
def inject_translator():
    return dict(t=t)

model = pickle.load(open("model.pkl", "rb"))
le_purpose = pickle.load(open("le_purpose.pkl", "rb"))
le_equipment = pickle.load(open("le_equipment.pkl", "rb"))
ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"

DATABASE = "farmers.xlsx"
BOOKINGS_FILE = "bookings.xlsx"

equipments = [

    {"name": "Irrigation Pump", "brand": "Kirloskar", "price": "₹2500/day", "image": "pump.jpg","qty":3},
    {"name": "Raingun", "brand": "Jain Irrigation","price": "₹800/day",  "image": "raingun.jpg","qty":7},
    {"name": "Tractor", "brand": "Mahindra", "price": "₹1500/day", "image": "tractor1.png","qty":5},
    {"name": "Tractor", "brand": "John Deere", "price": "₹1700/day", "image": "tractor2.png","qty":5},
    {"name": "Tractor", "brand": "Swaraj", "price": "₹1400/day", "image": "tractor3.png","qty":5},
    {"name": "Power Sprayer", "brand": "Honda", "price": "₹500/day", "image": "sprayer1.png","qty":7},
    {"name": "Power Sprayer", "brand": "KisanKraft", "price": "₹550/day", "image": "sprayer2.png","qty":6},
    {"name": "Brush Cutter", "brand": "Husqvarna", "price": "₹500/day", "image": "brushcutter1.png","qty":8},
    {"name": "Brush Cutter", "brand": "Honda", "price": "₹550/day", "image": "brushcutter2.png","qty":8},
    {"name": "Chain saw", "brand": "Husqvarna", "price": "₹800/day", "image": "chainsaw1.png","qty":5},
    {"name": "Chain saw", "brand": "Stihl", "price": "₹900/day", "image": "chainsaw2.png","qty":5}

]

def get_seasonal_offers():
    month = datetime.now().month

    if month in [6, 7, 8, 9]:  # monsoon
        keywords = ["Power Sprayer","Brush Cutter"]
    elif month in [3, 4, 5]:  # summer
        keywords = ["Power Sprayer","Irrigation Pump", "Raingun"]
    elif month in [10,11,12,1,2]:  # winter
        keywords = ["Tractor","Chain saw"]
    else:
        keywords = []

    seasonal = []

    for eq in equipments:
        if eq["name"] in keywords:
            price = int(re.sub(r"[^\d]", "", eq["price"]))
            discount_price = int(price * 0.85)  # 15% discount

            eq_copy = eq.copy()
            eq_copy["old_price"] = price
            eq_copy["new_price"] = discount_price
            eq_copy["discount"] = 15

            seasonal.append(eq_copy)

    return seasonal


@app.route("/welcome")
def welcome():
    return render_template("welcome.html")

@app.route("/")
def start():
    return redirect(url_for("welcome"))

@app.route("/home")
def home():
    seasonal_offers = get_seasonal_offers()
    return render_template("index.html", equipments=equipments, seasonal_offers=seasonal_offers)


@app.route("/equipment")
def equipment_page():
    search = request.args.get("search", "").strip()
    brand = request.args.get("brand", "").strip()

    filtered = equipments
    if search:
        filtered = [eq for eq in filtered if search.lower() in eq["name"].lower()]

    if brand:
        filtered = [eq for eq in filtered if eq["brand"].lower() == brand.lower()]

    brands = sorted(set(eq["brand"] for eq in equipments))
    return render_template("equipment.html", equipments=filtered, brands=brands,
                           current_search=search, current_brand=brand)


@app.route("/login", methods=["GET", "POST"])
def login():

    message = ""

    if request.method == "POST":
        phone = request.form.get("phone", "").strip()
        password = request.form.get("password", "").strip()
        language = request.form.get("language", "en").strip()   # selected language

        if os.path.exists(DATABASE):
            df = pd.read_excel(DATABASE)
        else:
            df = pd.DataFrame(columns=["Name","Phone","Password","Language"])

        df["Phone"] = df["Phone"].astype(str).str.replace(".0","", regex=False).str.strip()
        phone = str(phone).strip()

        user = df[df["Phone"] == phone]

        if not user.empty:
            stored_password = str(user.iloc[0]["Password"]).strip()

            if stored_password == password:
                session["user"] = user.iloc[0]["Name"]
                session["phone"] = phone

                # IMPORTANT — use selected language first
                session["lang"] = language if language else user.iloc[0].get("Language","en")

                return redirect(url_for("home"))
            else:
                message = "Wrong Password"
        else:
            message = "User not found. Please create account."

    return render_template("login.html", message=message)

@app.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        name = request.form.get("name")
        phone = request.form.get("phone")
        password = request.form.get("password")
        language = request.form.get("language")   # ADD THIS

        if not os.path.exists("farmers.xlsx"):
            df = pd.DataFrame(columns=["Name","Phone","Password","Language"])
            df.to_excel("farmers.xlsx", index=False)

        df = pd.read_excel("farmers.xlsx")

        new = pd.DataFrame([[name, phone, password, language]],
                           columns=["Name","Phone","Password","Language"])

        df = pd.concat([df, new], ignore_index=True)
        df.to_excel("farmers.xlsx", index=False)

        session["user"] = name
        session["phone"] = str(phone)
        session["lang"] = language   # IMPORTANT

        return redirect(url_for("home"))

    return render_template("signup.html")

@app.route('/equipment/<name>')
def equipment_details(name):
    selected_brand = request.args.get("brand")
    clean_name = name.lower().replace("-", " ").strip()

    filtered = [eq for eq in equipments if eq["name"].lower() == clean_name]
    if selected_brand:
        filtered = [eq for eq in filtered if eq["brand"].lower() == selected_brand.lower()]

    if not filtered:
        # if nothing found, redirect to equipment list (safer than raising Jinja errors)
        return redirect(url_for("equipment_page"))

    return render_template("equipment_details.html", equipments=filtered, eq_name=clean_name)

equipment_purpose_map = {
    "Brush Cutter": ["Weeding"],
    "Chain saw": ["Tree Cutting"],
    "Irrigation Pump": ["Irrigation"],
    "Raingun": ["Irrigation"],
    "Power Sprayer": ["Spraying"],
    "Tractor": ["Ploughing", "Cultivation"]
}
@app.route("/recommend", methods=["POST"])
def recommend():
    try:
        land_size = float(request.form.get("land_size", 0))
        equipment = request.form.get("equipment", "").strip()

        # AUTO PURPOSE FROM EQUIPMENT
        purpose_list = equipment_purpose_map.get(equipment, ["Irrigation"])
        purpose = purpose_list[0].lower()

        equipment = equipment.lower()

        # normalize
        purpose_map = {
            "ploughing": "ploughing",
            "spraying": "spraying",
            "weeding": "weeding",
            "tree cutting": "tree cutting",
            "irrigation": "irrigation",
            "cultivation": "ploughing"
        }

        equipment_map = {
            "irrigation pump": "irrigation pump",
            "raingun": "raingun",
            "power sprayer": "power sprayer",
            "brush cutter": "brush cutter",
            "chain saw": "chain saw",
            "tractor": "tractor"
        }

        purpose = purpose_map.get(purpose, purpose)
        equipment = equipment_map.get(equipment, equipment)

        # ✅ HANDLE UNKNOWN PURPOSE
        if purpose not in le_purpose.classes_:
            purpose = le_purpose.classes_[0]

        # ✅ HANDLE UNKNOWN EQUIPMENT
        if equipment not in le_equipment.classes_:
            equipment = le_equipment.classes_[0]

        purpose_enc = le_purpose.transform([purpose])[0]
        equipment_enc = le_equipment.transform([equipment])[0]

        prediction = model.predict([[purpose_enc, land_size, equipment_enc]])
        qty = int(round(prediction[0]))

        return {"recommended_quantity": qty}

    except Exception as e:
        return {"error": str(e)}

@app.route('/book', methods=["POST"])
def book_equipment():
    if "user" not in session:
        return redirect(url_for("login"))

    farmer_name = session["user"]
    phone = session.get("phone")

    equipment = request.form.get("name", "")
    brand = request.form.get("brand", "")
    price = request.form.get("price", "")
    start_date = request.form.get("start_date", "")
    end_date = request.form.get("end_date", "")

    if not (equipment and start_date and end_date and price):
        return "Missing booking info", 400

    start = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    days = (end - start).days + 1

    p = re.sub(r'[^\d.]', '', price)
    price_number = int(float(p))
    total_amount = price_number * days

    # ✅ SAVE IN SESSION (IMPORTANT)
    session["pending_booking"] = {
        "Farmer Name": farmer_name,
        "Phone": phone,
        "Equipment": equipment,
        "Brand": brand,
        "Start Date": start_date,
        "End Date": end_date,
        "Days": days,
        "Total Amount": total_amount
    }

    booking_data = {
        "farmer": farmer_name,
        "name": equipment,
        "brand": brand,
        "start_date": start_date,
        "end_date": end_date,
        "days": days,
        "total": total_amount
    }

    return render_template("booking.html", booking=booking_data)
@app.route("/payment_success")
def payment_success():

    booking = session.get("pending_booking")

    if not booking:
        return redirect(url_for("home"))

    # create file if not exists
    if not os.path.exists(BOOKINGS_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Farmer Name","Phone","Equipment","Brand",
            "Start Date","End Date","Days","Total Amount"
        ])
        wb.save(BOOKINGS_FILE)

    dfb = pd.read_excel(BOOKINGS_FILE)

    new = pd.DataFrame([[
        booking["Farmer Name"],
        booking["Phone"],
        booking["Equipment"],
        booking["Brand"],
        booking["Start Date"],
        booking["End Date"],
        booking["Days"],
        booking["Total Amount"]
    ]], columns=[
        "Farmer Name","Phone","Equipment","Brand",
        "Start Date","End Date","Days","Total Amount"
    ])

    dfb = pd.concat([dfb, new], ignore_index=True)
    dfb.to_excel(BOOKINGS_FILE, index=False)

    session.pop("pending_booking", None)

    return render_template("booking_success.html", booking=booking)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/my_bookings")
def my_bookings():

    if "phone" not in session:
        return redirect(url_for("login"))

    phone = str(session["phone"]).strip()

    try:
        df = pd.read_excel(BOOKINGS_FILE)

        # normalize phone column
        df["Phone"] = df["Phone"].astype(str)
        df["Phone"] = df["Phone"].str.replace(".0","", regex=False)
        df["Phone"] = df["Phone"].str.strip()

        user_bookings = df[df["Phone"] == phone]

    except Exception as e:
        print("ERROR:", e)
        user_bookings = pd.DataFrame()

    bookings = user_bookings.to_dict(orient="records")

    return render_template("my_bookings.html", bookings=bookings)
ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"

@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    message = ""

    if request.method == "POST":
        username = request.form.get("username")
        password = request.form.get("password")

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["admin"] = True
            return redirect(url_for("admin_bookings"))
        else:
            message = "Invalid Admin Credentials"

    return render_template("admin_login.html", message=message)

@app.route('/admin/bookings')
def admin_bookings():

    # 🔐 ADMIN ACCESS CHECK (NEW)
    if "admin" not in session:
        return redirect(url_for("admin_login"))

    if not os.path.exists(BOOKINGS_FILE):
        return render_template("admin_bookings.html", bookings=[], total_revenue=0)

    try:
        df = pd.read_excel(BOOKINGS_FILE)
    except Exception:
        return render_template("admin_bookings.html", bookings=[], total_revenue=0)

    def parse_amount(v):
        if pd.isna(v):
            return 0
        s = str(v)
        s = re.sub(r'[^\d.]', '', s)
        try:
            return int(float(s))
        except Exception:
            return 0

    bookings = []
    total_revenue = 0
    for _, row in df.iterrows():
        total = parse_amount(row.get("Total Amount") or row.get("Total") or row.get("Amount") or 0)
        bookings.append({
            "farmer": row.get("Farmer Name", ""),
            "name": row.get("Equipment", ""),
            "brand": row.get("Brand", ""),
            "start": row.get("Start Date", ""),
            "end": row.get("End Date", ""),
            "days": int(row.get("Days") if not pd.isna(row.get("Days")) else 0),
            "total": int(total)
        })
        total_revenue += int(total)

    return render_template("admin_bookings.html", bookings=bookings, total_revenue=total_revenue)


if __name__ == "__main__":
    app.run(debug=True)