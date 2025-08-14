from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import os
from werkzeug.utils import secure_filename
from logic import process_recharges
import io
import pandas as pd

app = Flask(__name__)
app.secret_key = "replace_with_a_secure_key"

INPUT_FOLDER = os.path.join(os.path.dirname(__file__), "..", "inputs")
os.makedirs(INPUT_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {"xlsx"}

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        # If they uploaded a client file
        if "client_file" in request.files:
            client_file = request.files["client_file"]
            if client_file and allowed_file(client_file.filename):
                filename = "client_recharge.xlsx"  # fixed name
                client_file.save(os.path.join(INPUT_FOLDER, filename))
                flash("Client recharge file updated successfully!")

        # If they uploaded a trigger file
        if "trigger_file" in request.files:
            trigger_file = request.files["trigger_file"]
            if trigger_file and allowed_file(trigger_file.filename):
                filename = "trigger_data.xlsx"  # fixed name
                trigger_file.save(os.path.join(INPUT_FOLDER, filename))
                flash("Trigger data file updated successfully!")

        # If they clicked process
        if "process" in request.form:
            output_file = process_recharges()
            return send_file(output_file, as_attachment=True)

        return redirect(url_for("index"))

    return render_template("index.html")

@app.route("/sample/<kind>", methods=["GET"])
def sample(kind):
    """
    Download sample Excel files:
    - /sample/client  -> client_recharge.xlsx format
    - /sample/trigger -> trigger_data.xlsx format
    """
    output = io.BytesIO()

    if kind == "client":
       # in main.py sample route, for kind == "client"
        df = pd.DataFrame(
            [
                {"Number": "01701234567", "Amount": 1000},
                {"Number": "01801234567", "Amount": 605},
                {"Number": "01901234567", "Amount": 242},
                {"Number": "01601234567", "Amount": 481},
                {"Number": "",            "Amount": 15},  # will be dropped (empty number)
            ]
        )

        filename = "client_recharge_sample.xlsx"
    elif kind == "trigger":
        trigger_path = os.path.join(INPUT_FOLDER, "trigger_data.xlsx")
        if os.path.exists(trigger_path):
            return send_file(
                trigger_path,
                as_attachment=True,
                download_name="trigger_data.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        # No fallback — inform user and go back to home
        flash("Trigger file not found: inputs/trigger_data.xlsx")
        return redirect(url_for("index"))
    else:
        # Fallback to client sample if unknown
        df = pd.DataFrame([{"Number": "01701234567", "Telco": "GP", "Amount": 1000}])
        filename = "client_recharge_sample.xlsx"

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)

    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5050)
