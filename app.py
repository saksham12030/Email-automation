from flask import Flask, render_template, request, jsonify, Response
import pandas as pd
import subprocess
import sys
import os
import json
from datetime import datetime
from io import StringIO

from config import CONTACTS_FILE, TRACKING_FILE

app = Flask(__name__)

TRACKING_COLUMNS = [
    "Company", "Email", "LinkedIn", "Name",
    "Date_Sent", "Status", "Follow_Up_Count", "Last_Follow_Up_Date"
]

STATUS_OPTIONS = ["Sent", "No Response", "Replied", "Follow-Up Sent", "Not Interested", "Invalid Email"]


# =================== CONTACTS MANAGEMENT ====================

@app.route("/")
def index():
    """Render main dashboard"""
    return render_template("index.html", status_options=STATUS_OPTIONS)


@app.route("/add_contacts", methods=["POST"])
def add_contacts():
    """Add new contacts to contacts.xlsx"""
    try:
        data = request.get_json()
        contacts = data.get("contacts", [])

        if not contacts:
            return jsonify({"success": False, "message": "No contacts provided"}), 400

        # Load existing contacts
        if os.path.exists(CONTACTS_FILE) and os.path.getsize(CONTACTS_FILE) > 0:
            existing_df = pd.read_excel(CONTACTS_FILE, engine='openpyxl')
        else:
            existing_df = pd.DataFrame(columns=["Company", "Mailid", "Name", "Linkedin Profile"])

        # Add new contacts
        new_rows = []
        for contact in contacts:
            company = contact.get("company", "").strip()
            email = contact.get("email", "").strip()
            name = contact.get("name", "").strip()
            linkedin = contact.get("linkedin", "").strip()

            if not company or not email:
                continue

            new_rows.append({
                "Company": company,
                "Mailid": email,
                "Name": name if name else "HR",
                "Linkedin Profile": linkedin if linkedin else ""
            })

        if not new_rows:
            return jsonify({"success": False, "message": "No valid contacts to add"}), 400

        new_df = pd.DataFrame(new_rows)
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
        combined_df.to_excel(CONTACTS_FILE, index=False, engine='openpyxl')

        return jsonify({
            "success": True,
            "message": f"Added {len(new_rows)} contact(s) successfully!",
            "total_contacts": len(combined_df)
        })

    except Exception as e:
        return jsonify({"success": False, "message": f"Error: {str(e)}"}), 500


# =================== TRACKING MANAGEMENT ====================

@app.route("/get_tracking", methods=["GET"])
def get_tracking():
    """Get all tracking records, optionally filtered by search"""
    try:
        search = request.args.get("search", "").strip().lower()

        if not os.path.exists(TRACKING_FILE) or os.path.getsize(TRACKING_FILE) == 0:
            return jsonify({"success": True, "records": []})

        df = pd.read_excel(TRACKING_FILE, engine='openpyxl')

        # Ensure columns exist
        for col in TRACKING_COLUMNS:
            if col not in df.columns:
                df[col] = ""

        if search:
            mask = df["Company"].str.lower().str.contains(search, na=False) | \
                   df["Name"].str.lower().str.contains(search, na=False) | \
                   df["Email"].str.lower().str.contains(search, na=False)
            df = df[mask]

        # Replace NaN/NaT values with None for valid JSON serialization
        df = df.astype(object).where(pd.notna(df), None)
        records = df.to_dict(orient="records")        # Include the actual DataFrame index for proper status updates
        for i, record in enumerate(records):
            record["_index"] = int(df.index[i])
        return jsonify({"success": True, "records": records})

    except Exception as e:
        return jsonify({"success": False, "message": f"Error: {str(e)}"}), 500


@app.route("/update_status", methods=["POST"])
def update_status():
    """Update status of a tracking record"""
    try:
        data = request.get_json()
        index = data.get("index")
        new_status = data.get("status")

        if index is None or not new_status:
            return jsonify({"success": False, "message": "Missing index or status"}), 400

        if not os.path.exists(TRACKING_FILE) or os.path.getsize(TRACKING_FILE) == 0:
            return jsonify({"success": False, "message": "Tracking file not found"}), 404

        df = pd.read_excel(TRACKING_FILE, engine='openpyxl')

        if index < 0 or index >= len(df):
            return jsonify({"success": False, "message": "Invalid record index"}), 400

        df.at[index, "Status"] = new_status
        df.to_excel(TRACKING_FILE, index=False, engine='openpyxl')

        return jsonify({
            "success": True,
            "message": f"Status updated to '{new_status}' for {df.at[index, 'Company']}"
        })

    except Exception as e:
        return jsonify({"success": False, "message": f"Error: {str(e)}"}), 500


@app.route("/update_status_by_email", methods=["POST"])
def update_status_by_email():
    """Update status for a record found by email"""
    try:
        data = request.get_json()
        email = data.get("email", "").strip().lower()
        new_status = data.get("status")

        if not email or not new_status:
            return jsonify({"success": False, "message": "Missing email or status"}), 400

        if not os.path.exists(TRACKING_FILE) or os.path.getsize(TRACKING_FILE) == 0:
            return jsonify({"success": False, "message": "Tracking file not found"}), 404

        df = pd.read_excel(TRACKING_FILE, engine='openpyxl')

        mask = df["Email"].str.lower().str.strip() == email
        if not mask.any():
            return jsonify({"success": False, "message": f"No record found with email: {email}"}), 404

        df.loc[mask, "Status"] = new_status
        df.to_excel(TRACKING_FILE, index=False, engine='openpyxl')

        companies = df.loc[mask, "Company"].tolist()
        return jsonify({
            "success": True,
            "message": f"Status updated to '{new_status}' for {', '.join(companies)}"
        })

    except Exception as e:
        return jsonify({"success": False, "message": f"Error: {str(e)}"}), 500


# =================== RUN AUTOMATION (REAL-TIME SSE) ====================

@app.route("/run_automation", methods=["GET"])
def run_automation():
    """Run the email automation script and return output via SSE stream"""
    return Response(
        stream_automation_output(),
        mimetype="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "X-Accel-Buffering": "no",
            "Connection": "keep-alive",
        }
    )


def stream_automation_output():
    """Generator that yields SSE events as the automation script produces output"""
    try:
        proc = subprocess.Popen(
            [sys.executable, "-u", "email_automation.py"],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
            universal_newlines=True,
        )

        # Read stdout line by line in real-time
        for line in iter(proc.stdout.readline, ""):
            if line:
                # Escape the line for safe SSE encoding
                escaped = line.rstrip("\n").replace("\r", "")
                yield f"data: {escaped}\n\n"

        proc.stdout.close()
        return_code = proc.wait()

        if return_code == 0:
            yield "data: __DONE__\n\n"
        else:
            yield f"data: __DONE__ (exit code: {return_code})\n\n"

    except Exception as e:
        yield f"data: ❌ Error: {str(e)}\n\n"
        yield "data: __DONE__\n\n"


# =================== STATS ====================

@app.route("/get_stats", methods=["GET"])
def get_stats():
    """Get dashboard statistics"""
    try:
        stats = {
            "total_contacts": 0,
            "total_sent": 0,
            "total_replied": 0,
            "total_follow_ups": 0,
            "pending_follow_ups": 0
        }

        if os.path.exists(CONTACTS_FILE) and os.path.getsize(CONTACTS_FILE) > 0:
            contacts_df = pd.read_excel(CONTACTS_FILE, engine='openpyxl')
            stats["total_contacts"] = len(contacts_df)

        if os.path.exists(TRACKING_FILE) and os.path.getsize(TRACKING_FILE) > 0:
            tracking_df = pd.read_excel(TRACKING_FILE, engine='openpyxl')
            # Ensure required columns exist
            for col in TRACKING_COLUMNS:
                if col not in tracking_df.columns:
                    tracking_df[col] = "" if col != "Follow_Up_Count" else 0
            # Convert Follow_Up_Count to numeric, fill NaN with 0
            tracking_df["Follow_Up_Count"] = pd.to_numeric(tracking_df["Follow_Up_Count"], errors="coerce").fillna(0)
            stats["total_sent"] = len(tracking_df)
            stats["total_replied"] = len(tracking_df[tracking_df["Status"] == "Replied"])
            stats["total_follow_ups"] = int(tracking_df["Follow_Up_Count"].sum())
            stats["pending_follow_ups"] = len(tracking_df[
                (tracking_df["Status"] != "Replied") &
                (tracking_df["Status"] != "Not Interested") &
                (tracking_df["Status"] != "Invalid Email") &
                (tracking_df["Follow_Up_Count"] < 3)
            ])

        return jsonify({"success": True, "stats": stats})

    except Exception as e:
        return jsonify({"success": False, "message": f"Error: {str(e)}"}), 500


if __name__ == "__main__":
    print("=" * 60)
    print("EMAIL AUTOMATION WEB DASHBOARD")
    print("=" * 60)
    print(f"Contacts file: {CONTACTS_FILE}")
    print(f"Tracking file: {TRACKING_FILE}")
    print("=" * 60)
    print("Open http://127.0.0.1:5000 in your browser")
    print("=" * 60)
    app.run(debug=True, host="127.0.0.1", port=5000)