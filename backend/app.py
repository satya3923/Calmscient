from flask import Flask, jsonify, request
from flask_cors import CORS
import mysql.connector
from dotenv import load_dotenv
import os
from datetime import date
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from flask import send_file

load_dotenv()
app = Flask(__name__)
CORS(app)


def get_db_connection():
    return mysql.connector.connect(
        host=os.getenv("DB_HOST", "localhost"),
        user=os.getenv("DB_USER", "root"),
        password=os.getenv("DB_PASSWORD", ""),
        database=os.getenv("DB_NAME", "calmscient_doctor_demo"),
        port=int(os.getenv("DB_PORT", 3307)),
    )


def ensure_patient_profile_extra_table():
    conn = get_db_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS patient_profile_extra (
                patient_id INT NOT NULL PRIMARY KEY,
                location VARCHAR(255) DEFAULT NULL,
                alert_status VARCHAR(50) DEFAULT 'Low',
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                    ON UPDATE CURRENT_TIMESTAMP,
                CONSTRAINT fk_patient_profile_extra_patient
                    FOREIGN KEY (patient_id) REFERENCES patients(patient_id)
                    ON DELETE CASCADE
            ) ENGINE=InnoDB
        """)
        conn.commit()
    finally:
        cursor.close()
        conn.close()


@app.route("/")
def home():
    return jsonify({"message": "Calmscient API is running!"})


@app.route("/api/patients", methods=["GET"])
def get_patients():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("""
            SELECT p.*,
                (SELECT sl.sleep_hours FROM sleep_logs sl
                 WHERE sl.patient_id = p.patient_id
                 ORDER BY sl.log_date DESC, sl.sleep_log_id DESC LIMIT 1) AS sleep_hours,
                (SELECT ml.mood FROM mood_logs ml
                 WHERE ml.patient_id = p.patient_id
                 ORDER BY ml.log_date DESC, ml.mood_log_id DESC LIMIT 1) AS mood_status,
                COALESCE(pe.location, 'Not recorded') AS location,
                COALESCE(pe.alert_status, 'Low') AS alert_status
            FROM patients p
            LEFT JOIN patient_profile_extra pe ON pe.patient_id = p.patient_id
            ORDER BY p.patient_id DESC
        """)
        return jsonify(cursor.fetchall())
    except mysql.connector.Error as err:
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


@app.route("/api/patients/export", methods=["GET"])
def export_patients_excel():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("""
            SELECT p.*,
                (SELECT sl.sleep_hours FROM sleep_logs sl
                 WHERE sl.patient_id = p.patient_id
                 ORDER BY sl.log_date DESC, sl.sleep_log_id DESC LIMIT 1) AS sleep_hours,
                (SELECT ml.mood FROM mood_logs ml
                 WHERE ml.patient_id = p.patient_id
                 ORDER BY ml.log_date DESC, ml.mood_log_id DESC LIMIT 1) AS mood_status,
                COALESCE(pe.location, 'Not recorded') AS location,
                COALESCE(pe.alert_status, 'Low') AS alert_status
            FROM patients p
            LEFT JOIN patient_profile_extra pe ON pe.patient_id = p.patient_id
            ORDER BY p.patient_id DESC
        """)
        patients = cursor.fetchall()

        # Create Excel workbook in memory.
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Patients"

        columns = [
            ("Patient ID", "patient_id"),
            ("Practice ID", "practice_id"),
            ("First Name", "first_name"),
            ("Last Name", "last_name"),
            ("Email", "email"),
            ("Phone", "phone"),
            ("Date of Birth", "date_of_birth"),
            ("Gender", "gender"),
            ("Location", "location"),
            ("Sleep Hours", "sleep_hours"),
            ("Mood", "mood_status"),
            ("Alert Status", "alert_status"),
        ]
        sheet.append([heading for heading, _ in columns])
        for patient in patients:
            sheet.append([patient.get(key) for _, key in columns])

        # Style headers and make columns readable.
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(fill_type="solid", fgColor="245B68")
            cell.alignment = Alignment(horizontal="center")
        for col_cells in sheet.columns:
            max_length = max((len(str(cell.value or "")) for cell in col_cells), default=0)
            sheet.column_dimensions[col_cells[0].column_letter].width = min(max(max_length + 2, 14), 35)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name="calmscient_patients.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except mysql.connector.Error as err:
        return jsonify({"error": str(err)}), 500
    except Exception as err:
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


@app.route("/api/patients", methods=["POST"])
def add_patient():
    data = request.get_json(silent=True) or {}

    # Accept both snake_case and camelCase keys in case the frontend uses either.
    first_name = (data.get("first_name") or data.get("firstName") or "").strip()
    last_name = (data.get("last_name") or data.get("lastName") or "").strip()
    email = (data.get("email") or "").strip() or None
    phone = (data.get("phone") or "").strip() or None
    practice_id = data.get("practice_id", data.get("practiceId", 1))
    date_of_birth = data.get("date_of_birth") or data.get("dateOfBirth") or None
    gender = data.get("gender") or None
    location = (data.get("location") or "").strip() or None
    sleep_hours = data.get("sleep_hours", data.get("sleepHours"))
    mood_status = data.get("mood_status") or data.get("moodStatus") or data.get("mood") or None
    alert_status = data.get("alert_status") or data.get("alertStatus") or "Low"

    if not first_name or not last_name:
        return jsonify({"error": "First name and last name are required."}), 400

    if sleep_hours in ("", None):
        sleep_hours = None
    else:
        try:
            sleep_hours = float(sleep_hours)
            if sleep_hours < 0 or sleep_hours > 24:
                return jsonify({"error": "Sleep hours must be between 0 and 24."}), 400
        except (ValueError, TypeError):
            return jsonify({"error": "Sleep hours must be a number."}), 400

    conn = get_db_connection()
    cursor = conn.cursor()
    try:
        cursor.execute("""
            INSERT INTO patients
                (practice_id, first_name, last_name, email, phone, date_of_birth, gender)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
        """, (practice_id, first_name, last_name, email, phone, date_of_birth, gender))
        patient_id = cursor.lastrowid

        # Save location and alert status. Upsert protects against duplicate profile rows.
        cursor.execute("""
            INSERT INTO patient_profile_extra (patient_id, location, alert_status)
            VALUES (%s, %s, %s)
            ON DUPLICATE KEY UPDATE
                location = VALUES(location),
                alert_status = VALUES(alert_status)
        """, (patient_id, location, alert_status))

        # Save sleep data as a dated log.
        if sleep_hours is not None:
            cursor.execute("""
                INSERT INTO sleep_logs (patient_id, log_date, sleep_hours)
                VALUES (%s, %s, %s)
            """, (patient_id, date.today(), sleep_hours))

        # Save mood data as a dated log.
        if mood_status:
            cursor.execute("""
                INSERT INTO mood_logs (patient_id, log_date, mood)
                VALUES (%s, %s, %s)
            """, (patient_id, date.today(), mood_status))

        conn.commit()
        return jsonify({"message": "Patient added successfully.", "patient_id": patient_id}), 201

    except mysql.connector.Error as err:
        conn.rollback()
        return jsonify({"error": str(err)}), 500
    except Exception as err:
        conn.rollback()
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


@app.route("/api/providers")
def providers():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM providers")
        return jsonify(cursor.fetchall())
    except mysql.connector.Error as err:
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


@app.route("/api/practices")
def practices():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM practices")
        return jsonify(cursor.fetchall())
    except mysql.connector.Error as err:
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


@app.route("/api/screenings")
def screenings():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("SELECT * FROM screenings")
        return jsonify(cursor.fetchall())
    except mysql.connector.Error as err:
        return jsonify({"error": str(err)}), 500
    finally:
        cursor.close()
        conn.close()


if __name__ == "__main__":
    # Create the profile extension table before the server starts.
    ensure_patient_profile_extra_table()
    app.run(debug=True, port=5000)
