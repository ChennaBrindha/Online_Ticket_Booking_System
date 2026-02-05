from flask import Flask, render_template, request, redirect
from openpyxl import Workbook, load_workbook
import os

app = Flask(__name__)
FILE_NAME = "tickets.xlsx"

# Create Excel file if not exists
if not os.path.exists(FILE_NAME):
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Email", "Movie", "Seats"])
    wb.save(FILE_NAME)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/book", methods=["POST"])
def book():
    name = request.form["name"]
    email = request.form["email"]
    movie = request.form["movie"]
    seats = request.form["seats"]

    wb = load_workbook(FILE_NAME)
    ws = wb.active
    ws.append([name, email, movie, seats])
    wb.save(FILE_NAME)

    return redirect("/records")

@app.route("/records")
def records():
    wb = load_workbook(FILE_NAME)
    ws = wb.active
    data = list(ws.values)[1:]  # skip header
    return render_template("records.html", data=data)

if __name__ == "__main__":
    app.run(debug=True)
