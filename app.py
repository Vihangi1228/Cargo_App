import os
import io
import uuid
import json
import smtplib
import random

import string
import pandas as pd
from datetime import datetime
from email.message import EmailMessage

import requests
from fpdf import FPDF
from openpyxl import Workbook, load_workbook

from flask_sqlalchemy import SQLAlchemy
from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash, jsonify
from werkzeug.security import generate_password_hash, check_password_hash


EMAIL_ADDRESS = 'vihangifernando28@gmail.com'  #change Later
EMAIL_PASSWORD = 'jjkb lmnt kmbh mqcs'    # test  
RECAPTCHA_SECRET_KEY = '6LdjwG4rAAAAAB3RkwhB5sZYyE8duhYcBW5y1J6D'  # From Google reCAPTCHA

EXCEL_FILE = 'pickup_data.xlsx'

STATUS_TIMELINE = [
    'Parcel Pickup Confirmed',
    'Driver Assigned',
    'Driver En Route to Pickup Location',
    'Arrived at Pickup Location',
    'Parcel Collected',
    'At Local Drop-off Center',
    'Parcel Weighed & Verified',
    'Label Generated',
    'Order Received at Processing Hub',
    'Processing at Warehouse',
    'Quality & Compliance Check',
    'Dispatched from Warehouse',
    'In Transit to Destination City',
    'Arrived at Destination Hub',
    'Out for Delivery',
    'Near Delivery Location',
    'Delivered'
]

app = Flask(__name__)
app.secret_key = 'supersecretkey'  # Needed for session handling
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///cargo.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

# Database Model
class PickupRequest(db.Model):
    __tablename__ = 'pickup_request'

    id = db.Column(db.Integer, primary_key=True)
    tracking_id = db.Column(db.String(20), unique=True, nullable=False)
    customerName = db.Column(db.String(100))
    customerEmail = db.Column(db.String(100))
    customerPhone = db.Column(db.String(20))
    customerAddress = db.Column(db.String(200))
    pickUpDate = db.Column(db.String(20))
    pickUpTime = db.Column(db.String(20))
    item = db.Column(db.String(100))
    weight = db.Column(db.String(20))
    notes = db.Column(db.Text)
    batchNumber = db.Column(db.String(20))  

    # Relationship to PickupStatus
    statuses = db.relationship('PickupStatus', backref='request', lazy=True)


class PickupStatus(db.Model):
    __tablename__ = 'pickup_status'

    id = db.Column(db.Integer, primary_key=True)
    tracking_id = db.Column(db.String(20), db.ForeignKey('pickup_request.tracking_id'), nullable=False)
    trackingStatus = db.Column(db.String(100), nullable=False)
    timestamp = db.Column(db.DateTime, nullable=False)
    location = db.Column(db.String(200))
    note = db.Column(db.Text)
    batchNumber = db.Column(db.String(20))

class AdminUser(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(150), unique=True, nullable=False)
    password_hash = db.Column(db.String(256), nullable=False)

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)
    
def get_all_users():
    return AdminUser.query.all()

def update_admin_user(user_id, new_username, new_password):
    user = AdminUser.query.get(user_id)
    if user:
        user.username = new_username
        if new_password:
            user.set_password(new_password)
        db.session.commit()

def delete_admin_user(user_id):
    user = AdminUser.query.get(user_id)
    if user:
        db.session.delete(user)
        db.session.commit()

@app.route('/')
def homepage():
    return render_template('home.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        # Query the DB for the given username
        user = AdminUser.query.filter_by(username=username).first()

        # Validate: both username and password
        if user is not None and user.check_password(password):
            session['user'] = username
            return redirect(url_for('admin_dashboard'))
        else:
            error = "Invalid username or password"
            return render_template('login.html', error=error)

    return render_template('login.html')

@app.route("/edit-user/<int:user_id>", methods=["GET", "POST"])
def edit_user(user_id):
    if request.method == "POST":
        new_username = request.form['username']
        new_password = request.form['password']
        update_admin_user(user_id, new_username, new_password)
        flash("User updated successfully!", "success")
        return redirect(url_for("manage_users"))
    else:
        users = get_all_users()
        return render_template("manage_users.html", users=users, edit_user_id=user_id)

@app.route("/delete-user/<int:user_id>", methods=["POST"])
def delete_user(user_id):
    delete_admin_user(user_id)
    flash("User deleted successfully!", "success")
    return redirect(url_for("manage_users"))

@app.route('/manage-users', methods=['GET', 'POST'])
def manage_users():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        if AdminUser.query.filter_by(username=username).first():
            flash('Username already exists', 'danger')
        else:
            new_user = AdminUser(username=username)
            new_user.set_password(password)
            db.session.add(new_user)
            db.session.commit()
            flash('New admin user added successfully', 'success')
            return redirect(url_for('manage_users'))

    users = AdminUser.query.all()
    return render_template('manage_users.html', users=users)

@app.route('/admin/dashboard', methods=['GET', 'POST'])
def admin_dashboard():
    if 'user' not in session:
        return redirect(url_for('login'))
    
    status_timeline_json = json.dumps(STATUS_TIMELINE)

    if request.method == 'POST':
        # ✅ Handle record deletion
        if 'delete_tracking_id' in request.form:
            tracking_id_to_delete = request.form.get('delete_tracking_id')

            pickup = PickupRequest.query.filter_by(tracking_id=tracking_id_to_delete).first()
            if pickup:
                # Delete all related statuses first
                PickupStatus.query.filter_by(tracking_id=tracking_id_to_delete).delete()
                db.session.delete(pickup)
                db.session.commit()
                flash(f"🗑 Deleted record {tracking_id_to_delete}", "success")
            else:
                flash("⚠️ Record not found or already deleted.", "warning")

            return redirect(url_for('admin_dashboard'))

        # ✅ Bulk status update
        if request.form.get('bulk_mode') == 'true':
            ids_str = request.form.get('selected_ids', '')
            selected_ids = [tid.strip() for tid in ids_str.split(',') if tid.strip()]
            new_status = request.form.get('bulk_status')
            location = request.form.get('bulk_location')
            note = request.form.get('bulk_note')

            latest_statuses = []
            for tid in selected_ids:
                latest = PickupStatus.query.filter_by(tracking_id=tid).order_by(PickupStatus.timestamp.desc()).first()
                if latest:
                    latest_statuses.append(latest.trackingStatus)

            if len(set(latest_statuses)) != 1:
                flash("⚠️ Bulk update failed. Selected records do not share the same latest status.", "danger")
                return redirect(url_for('admin_dashboard'))

            current_status = latest_statuses[0]
            try:
                current_index = STATUS_TIMELINE.index(current_status)
                valid_next_statuses = STATUS_TIMELINE[current_index + 1:]
            except (ValueError, TypeError):
                valid_next_statuses = []

            if new_status not in valid_next_statuses:
                flash("⚠️ Invalid status selected for bulk update.", "danger")
                return redirect(url_for('admin_dashboard'))

            if selected_ids and new_status:
                for tid in selected_ids:
                    status = PickupStatus(
                        tracking_id=tid,
                        trackingStatus=new_status,
                        timestamp=datetime.now(),
                        location=location or 'Not specified',
                        note=note or ''
                    )
                    db.session.add(status)
                db.session.commit()
                flash(f"✅ {len(selected_ids)} record(s) updated!", "success")
            else:
                flash("⚠️ Bulk update failed. Please check the inputs.", "danger")

        # ✅ Individual status update
        elif 'tracking_id' in request.form:
            tracking_id = request.form.get('tracking_id')
            new_status = request.form.get('new_status')
            location = request.form.get('location')
            note = request.form.get('note')

            if tracking_id and new_status:
                status = PickupStatus(
                    tracking_id=tracking_id,
                    trackingStatus=new_status,
                    timestamp=datetime.now(),
                    location=location or 'Not specified',
                    note=note or ''
                )
                db.session.add(status)
                db.session.commit()
                flash(f"✅ Status updated for {tracking_id}", "success")
            else:
                flash("⚠️ Individual update failed. Please check the inputs.", "danger")

        return redirect(url_for('admin_dashboard'))

    # ✅ GET: Filtering
    selected_batch = request.args.get('batch_number')
    selected_status = request.args.get('status')

    batch_numbers = db.session.query(PickupRequest.batchNumber).distinct().all()
    statuses = db.session.query(PickupStatus.trackingStatus).distinct().all()

    query = PickupRequest.query
    if selected_batch:
        query = query.filter_by(batchNumber=selected_batch)

    filtered_requests = query.all()
    results = []

    for req in filtered_requests:
        latest_status = PickupStatus.query.filter_by(tracking_id=req.tracking_id)\
            .order_by(PickupStatus.timestamp.desc()).first()

        if selected_status and (not latest_status or latest_status.trackingStatus != selected_status):
            continue

        current_status = latest_status.trackingStatus if latest_status else None

        try:
            index = STATUS_TIMELINE.index(current_status)
            upcoming = STATUS_TIMELINE[index + 1:] if index < len(STATUS_TIMELINE) - 1 else []
        except (ValueError, TypeError):
            upcoming = []

        results.append((req, latest_status, upcoming))

    return render_template(
        'admin_dashboard.html',
        batch_numbers=[b[0] for b in batch_numbers],
        statuses=[s[0] for s in statuses],
        selected_batch=selected_batch,
        selected_status=selected_status,
        results=results,
        STATUS_TIMELINE=STATUS_TIMELINE,
        status_timeline_json=status_timeline_json
    )

@app.route('/home')
def home():
    tracking_id = ''
    cargo = None
    if 'user' not in session:
        return render_template('track.html', tracking_id=tracking_id, cargo=cargo)
    return render_template('track.html', tracking_id=tracking_id, cargo=cargo)

@app.route('/track', methods=['POST'])
def track():
    tracking_id = request.form.get('trackingId', '').strip()
    pickup = PickupRequest.query.filter_by(tracking_id=tracking_id).first()

    if not pickup:
        return render_template('track.html', tracking_id=tracking_id, cargo=None)

    # ✅ Fetch all status updates linked to this tracking ID (ordered by timestamp desc)
    statuses = PickupStatus.query.filter_by(tracking_id=tracking_id)\
                                 .order_by(PickupStatus.timestamp.desc()).all()

    updates = []
    for s in statuses:
        updates.append({
            "status": s.trackingStatus,
            "timestamp": s.timestamp.strftime("%Y-%m-%d %H:%M"),
            "location": s.location,
            "note": s.note
        })

    latest_status = updates[0]['status'] if updates else None

    # ✅ Construct cargo dict to pass to template
    cargo = {
        "updates": updates,
        "customer": {
            "name": pickup.customerName,
            "email": pickup.customerEmail,
            "phone": pickup.customerPhone,
            "address": pickup.customerAddress
        },
        "item": {
            "name": pickup.item,
            "weight": pickup.weight,
            "quantity": 1,
            "price": "N/A"
        },
        "eta": f"{pickup.pickUpDate}T17:00:00"
    }

    # ✅ Calculate ETA countdown
    eta_countdown = None
    try:
        eta_time = datetime.fromisoformat(pickup.pickUpDate + "T17:00:00")
        now = datetime.now()
        diff = eta_time - now
        if diff.total_seconds() > 0:
            eta_countdown = f"{diff.days} day(s), {diff.seconds // 3600} hour(s) remaining"
        else:
            eta_countdown = "Delivered or ETA reached"
    except Exception:
        eta_countdown = "ETA unavailable"

    return render_template(
        'track.html',
        tracking_id=tracking_id,
        cargo=cargo,
        latest_status=latest_status,
        timeline_statuses=[
            'Parcel Pickup Confirmed',
            'Driver Assigned',
            'Driver En Route to Pickup Location',
            'Arrived at Pickup Location',
            'Parcel Collected',
            'At Local Drop-off Center',
            'Parcel Weighed & Verified',
            'Label Generated',
            'Order Received at Processing Hub',
            'Processing at Warehouse',
            'Quality & Compliance Check',
            'Dispatched from Warehouse',
            'In Transit to Destination City',
            'Arrived at Destination Hub',
            'Out for Delivery',
            'Near Delivery Location',
            'Delivered'
        ],
        eta_countdown=eta_countdown
    )


@app.route('/send-message', methods=['POST'])
def send_message():
    name = request.form.get('name', '')
    email = request.form.get('email', '')
    subject = request.form.get('subject', '')
    message = request.form.get('message', '')
    recaptcha_response = request.form.get('g-recaptcha-response', '')

    # ✅ Google reCAPTCHA validation
    try:
        recaptcha_verification = requests.post(
            'https://www.google.com/recaptcha/api/siteverify',
            data={
                'secret': RECAPTCHA_SECRET_KEY,
                'response': recaptcha_response
            }
        )
        result = recaptcha_verification.json()
        if not result.get('success'):
            flash("reCAPTCHA verification failed. Please try again.", "danger")
            return redirect(url_for('contact'))
    except Exception as e:
        flash(f"Error verifying reCAPTCHA: {str(e)}", "danger")
        return redirect(url_for('contact'))

    # ✅ Send Email
    try:
        msg = EmailMessage()
        msg['Subject'] = f"[CargoTracker Contact] {subject}"
        msg['From'] = EMAIL_ADDRESS
        msg['To'] = EMAIL_ADDRESS
        msg.set_content(f"Name: {name}\nEmail: {email}\n\nMessage:\n{message}")

        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            smtp.send_message(msg)

        flash("Your message has been sent successfully.", "success")
    except Exception as e:
        flash(f"Failed to send email: {str(e)}", "danger")

    return redirect(url_for('contact'))


@app.route('/logout')
def logout():
    session.pop('user', None)
    return redirect(url_for('homepage'))

@app.route('/admin')
def admin():
    session.pop('user', None)
    return redirect(url_for('login'))

@app.route('/contact')
def contact():
    return render_template('contactus.html')

def generate_tracking_id():
    return str(uuid.uuid4()).split("-")[0].upper()

def generate_pdf(tracking_id, data):
    pdf = FPDF()
    pdf.add_page()

    # Logo (optional)
    logo_path = "logo.png"  # Update this path as needed
    if os.path.exists(logo_path):
        pdf.image(logo_path, x=10, y=8, w=30)

    pdf.set_font("Arial", 'B', 16)
    pdf.cell(0, 20, txt="Pickup Request Confirmation", ln=True, align='C')
    pdf.ln(5)

    # Tracking ID prominently
    pdf.set_font("Arial", 'B', 12)
    pdf.set_text_color(0, 102, 204)
    pdf.cell(0, 10, f"Tracking ID: {tracking_id}", ln=True, align='C')
    pdf.set_text_color(0, 0, 0)
    pdf.ln(10)

    # Table header
    pdf.set_fill_color(230, 240, 255)
    pdf.set_font("Arial", 'B', 12)
    pdf.cell(60, 10, "Field", border=1, fill=True)
    pdf.cell(130, 10, "Value", border=1, ln=True, fill=True)

    # Table content
    pdf.set_font("Arial", '', 12)
    for key, value in data.items():
        label = key.replace('_', ' ').title()
        pdf.cell(60, 10, label, border=1)
        pdf.cell(130, 10, str(value), border=1, ln=True)

    pdf.ln(10)

    # Message
    pdf.set_font("Arial", 'I', 11)
    pdf.multi_cell(0, 10, txt="Thank you for scheduling a pickup with us!\nYou can track your cargo anytime using the Tracking ID above at our tracking page.\n\nFor support, visit our website or contact our help center.")

    # Save
    filename = f"pickup_{tracking_id}.pdf"
    pdf.output(filename)

    return filename

@app.route('/pickup', methods=['GET', 'POST'])
def pickup():
    if request.method == 'POST':
        try:
            data = request.form.to_dict()
            item_name = data.get('item_name')
            if item_name == 'Other':
                item_name = data.get('custom_item')

            tracking_id = generate_tracking_id()

            # 🆕 Step 1: Find the latest batch number
            latest_request = PickupRequest.query.order_by(PickupRequest.id.desc()).first()
            if latest_request and hasattr(latest_request, 'batchNumber'):
                current_batch = latest_request.batchNumber
            else:
                current_batch = "BATCH-001"

            # 🆕 Step 2: Count how many requests in that batch
            count_in_batch = PickupRequest.query.filter_by(batchNumber=current_batch).count()

            # 🆕 Step 3: If more than 4, create new batch
            if count_in_batch >= 5:
                # Extract number from BATCH-001 → 1, then increment
                batch_num = int(current_batch.split("-")[1]) + 1
                current_batch = f"BATCH-{batch_num:03d}"

            # Create and save PickupRequest
            pickup = PickupRequest(
                tracking_id=tracking_id,
                customerName=data.get('name'),
                customerEmail=data.get('email'),
                customerPhone=data.get('phone'),
                customerAddress=data.get('pickup_address'),
                pickUpDate=data.get('pickup_date'),
                pickUpTime=data.get('pickup_time'),
                item=item_name,
                weight=data.get('item_weight'),
                notes=data.get('notes'),
                batchNumber=current_batch  
            )

            db.session.add(pickup)
            db.session.commit()

            # Create and save the first status record
            status = PickupStatus(
                tracking_id=tracking_id,
                trackingStatus="Parcel Pickup Confirmed",
                timestamp=datetime.now(),
                location=pickup.customerAddress,
                note=pickup.notes or "",
                batchNumber=current_batch
            )

            db.session.add(status)
            db.session.commit()

            # Generate PDF confirmation
            pdf_filename = generate_pdf(tracking_id, {
                "name": pickup.customerName,
                "email": pickup.customerEmail,
                "phone": pickup.customerPhone,
                "pickup_address": pickup.customerAddress,
                "pickup_date": pickup.pickUpDate,
                "pickup_time": pickup.pickUpTime,
                "item": pickup.item,
                "item_weight": pickup.weight,
                "notes": pickup.notes or ""
            })

            return jsonify({
                "status": "success",
                "tracking_id": tracking_id,
                "batch_number": current_batch,
                "pdf_url": f"/download/{pdf_filename}"
            })

        except Exception as e:
            print("Error:", e)
            db.session.rollback()
            return jsonify({"status": "error", "message": "Failed to save data"}), 500

    return render_template("place_pickup.html")


@app.route("/download/<filename>")
def download_pdf(filename):
    return send_file(filename, as_attachment=True)

@app.route('/admin_logout')
def admin_logout():
    session.pop('user', None)  # Remove user from session
    return redirect(url_for('login'))


if __name__ == '__main__':
    with app.app_context():
        db.create_all()  # Create tables safely within the Flask app context
    app.run(debug=True)

# if __name__ == '__main__':
#     with app.app_context():
#         db.create_all()  # Ensure tables exist

#         from datetime import datetime
#         new_status = PickupStatus(
#             tracking_id='3D5593A5',
#             trackingStatus='Driver Assigned',
#             timestamp=datetime.strptime('2025-07-01 14:30:00', '%Y-%m-%d %H:%M:%S'),
#             location='Warehouse A',
#             note='Package handed over to delivery driver',
#             batchNumber='BATCH-001'
#         )

#         db.session.add(new_status)
#         db.session.commit()

#         print("✅ Status inserted successfully")

#     app.run(debug=True)


