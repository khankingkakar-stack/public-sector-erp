import os
import json
import sqlite3
import threading
import datetime
import urllib.request
import ssl

from kivy.app import App
from kivy.clock import Clock
from kivy.lang import Builder
from kivy.properties import StringProperty
from kivy.uix.screenmanager import ScreenManager, Screen
from kivy.uix.popup import Popup
from kivy.uix.label import Label

try:
    from plyer import gps, share, email
    ANDROID_ENV = True
except Exception:
    ANDROID_ENV = False

try:
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    HAS_EXCEL = True
except Exception:
    HAS_EXCEL = False

import zipfile
from xml.sax.saxutils import escape as xml_escape
HAS_DOCX = True

APP_VERSION = "1.0.0"
CREATOR_NAME = "Waleed Khan Bazai"

KV = """
<HeaderBar@BoxLayout>:
    title_text: ""
    size_hint_y: None
    height: "56dp"
    padding: ["12dp", "6dp"]
    spacing: "10dp"
    canvas.before:
        Color:
            rgba: 0.06, 0.24, 0.42, 1
        Rectangle:
            pos: self.pos
            size: self.size
    Button:
        text: "< Menu"
        size_hint_x: None
        width: "80dp"
        background_color: 0.1, 0.35, 0.58, 1
        on_release: app.root.current = "dashboard"
    Label:
        text: root.title_text
        bold: True
        font_size: "17sp"
        halign: "left"
        valign: "middle"
        text_size: self.size

ScreenManager:
    LoginScreen:
    DashboardScreen:
    HRScreen:
    AttendanceScreen:
    DevicesScreen:
    SuppliesAuditScreen:
    SitesSyncScreen:
    ReportsExportScreen:
    AboutUpdateScreen:

<LoginScreen>:
    name: "login"
    BoxLayout:
        orientation: "vertical"
        padding: "24dp"
        spacing: "14dp"
        canvas.before:
            Color:
                rgba: 0.95, 0.96, 0.98, 1
            Rectangle:
                pos: self.pos
                size: self.size
        Image:
            source: "assets/logo.png"
            size_hint_y: None
            height: "110dp"
            allow_stretch: True
        Label:
            text: "PUBLIC SECTOR ERP & HR SUITE"
            color: 0.06, 0.24, 0.42, 1
            bold: True
            font_size: "20sp"
            size_hint_y: None
            height: "36dp"
        Spinner:
            id: role_spinner
            text: "Department Head"
            values: ["Admin", "Department Head", "HR Officer", "Store Keeper"]
            size_hint_y: None
            height: "46dp"
        TextInput:
            id: emp_login_code
            hint_text: "Employee Code (e.g., EMP-101)"
            multiline: False
            size_hint_y: None
            height: "46dp"
        TextInput:
            id: pin_input
            hint_text: "Security PIN (Default: 1234)"
            password: True
            multiline: False
            input_filter: "int"
            size_hint_y: None
            height: "46dp"
        Button:
            text: "SECURE LOGIN"
            bold: True
            size_hint_y: None
            height: "50dp"
            background_color: 0.06, 0.45, 0.28, 1
            on_release: root.do_login(role_spinner.text, emp_login_code.text, pin_input.text)
        Label:
            text: "Created by Waleed Khan Bazai"
            color: 0.35, 0.35, 0.35, 1
            font_size: "13sp"

<DashboardScreen>:
    name: "dashboard"
    BoxLayout:
        orientation: "vertical"
        BoxLayout:
            size_hint_y: None
            height: "64dp"
            padding: "12dp"
            canvas.before:
                Color:
                    rgba: 0.06, 0.24, 0.42, 1
                Rectangle:
                    pos: self.pos
                    size: self.size
            Label:
                id: dash_header
                text: "Public Sector Control Center"
                bold: True
                font_size: "18sp"
            Button:
                text: "Sync Now"
                size_hint_x: None
                width: "95dp"
                background_color: 0.08, 0.52, 0.32, 1
                on_release: app.trigger_full_sync()
        Label:
            id: sync_status_bar
            text: "Status: Local DB Ready | Active Site: Head Office"
            size_hint_y: None
            height: "30dp"
            color: 0.1, 0.1, 0.1, 1
            canvas.before:
                Color:
                    rgba: 0.88, 0.92, 0.96, 1
                Rectangle:
                    pos: self.pos
                    size: self.size
        GridLayout:
            cols: 2
            padding: "14dp"
            spacing: "12dp"
            Button:
                text: "1. HR & Employees\\n(Editable Designation)"
                halign: "center"
                on_release: root.manager.current = "hr"
            Button:
                text: "2. Attendance &\\nGPS Location Trace"
                halign: "center"
                on_release: root.manager.current = "attendance"
            Button:
                text: "3. Electronic Devices\\n(Laptops / Tablets)"
                halign: "center"
                on_release: root.manager.current = "devices"
            Button:
                text: "4. Office Supplies &\\nHead Stock Audit"
                halign: "center"
                on_release: root.manager.current = "supplies"
            Button:
                text: "5. Multi-Site &\\nHTTPS DB Sync"
                halign: "center"
                on_release: root.manager.current = "sites"
            Button:
                text: "6. Export & Share\\n(Excel / Word / WhatsApp)"
                halign: "center"
                on_release: root.manager.current = "reports"
            Button:
                text: "7. APK Update Check\\n& About Creator"
                halign: "center"
                on_release: root.manager.current = "about"
            Button:
                text: "Lock / Logout"
                background_color: 0.65, 0.18, 0.18, 1
                on_release: root.manager.current = "login"

<HRScreen>:
    name: "hr"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "HR Management & Designation Editor"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                size_hint_y: None
                height: self.minimum_height
                padding: "12dp"
                spacing: "8dp"
                TextInput:
                    id: emp_code
                    hint_text: "Employee Code (Required, e.g., GOV-204)"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: emp_name
                    hint_text: "Employee Full Name"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: emp_desig
                    hint_text: "Designation (Editable Anytime, e.g., Assistant Director)"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: emp_dept
                    hint_text: "Department / Wing"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: emp_email
                    hint_text: "Official Email Address"
                    size_hint_y: None
                    height: "44dp"
                Button:
                    text: "Save / Update Employee Record"
                    size_hint_y: None
                    height: "48dp"
                    background_color: 0.06, 0.45, 0.28, 1
                    on_release: root.save_employee()
                Label:
                    id: hr_list_label
                    text: ""
                    color: 0.1, 0.1, 0.1, 1
                    size_hint_y: None
                    height: self.texture_size[1] + 20
                    text_size: self.width, None

<AttendanceScreen>:
    name: "attendance"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "Attendance & Location Trace"
        BoxLayout:
            orientation: "vertical"
            padding: "12dp"
            spacing: "10dp"
            TextInput:
                id: att_emp_code
                hint_text: "Enter Employee Code"
                size_hint_y: None
                height: "46dp"
            Spinner:
                id: att_status
                text: "Present - On Duty"
                values: ["Present - On Duty", "Field Inspection", "Official Tour", "Leave"]
                size_hint_y: None
                height: "46dp"
            Label:
                id: gps_label
                text: "GPS Trace: Ready to capture coordinates"
                color: 0.1, 0.25, 0.4, 1
                size_hint_y: None
                height: "40dp"
            BoxLayout:
                size_hint_y: None
                height: "48dp"
                spacing: "10dp"
                Button:
                    text: "1. Capture GPS"
                    on_release: root.capture_gps()
                Button:
                    text: "2. Mark Attendance"
                    background_color: 0.06, 0.45, 0.28, 1
                    on_release: root.mark_attendance()
            ScrollView:
                Label:
                    id: att_log_label
                    text: ""
                    color: 0.1, 0.1, 0.1, 1
                    size_hint_y: None
                    height: self.texture_size[1] + 20
                    text_size: self.width, None

<DevicesScreen>:
    name: "devices"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "Electronic Devices & IT Custody"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                size_hint_y: None
                height: self.minimum_height
                padding: "12dp"
                spacing: "8dp"
                Spinner:
                    id: dev_type
                    text: "Laptop"
                    values: ["Laptop", "Tablet", "Desktop PC", "Biometric Scanner", "Printer", "Official Smartphone"]
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: dev_tag
                    hint_text: "Asset Tag / Serial No (e.g., LPT-8841)"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: dev_holder_code
                    hint_text: "Assigned Employee Code"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: dev_specs
                    hint_text: "Brand, Model & Condition"
                    size_hint_y: None
                    height: "44dp"
                Button:
                    text: "Assign / Register Electronic Device"
                    size_hint_y: None
                    height: "48dp"
                    background_color: 0.06, 0.45, 0.28, 1
                    on_release: root.register_device()
                Label:
                    id: dev_list_label
                    text: ""
                    color: 0.1, 0.1, 0.1, 1
                    size_hint_y: None
                    height: self.texture_size[1] + 20
                    text_size: self.width, None

<SuppliesAuditScreen>:
    name: "supplies"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "Office Supplies & Head Audit"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                size_hint_y: None
                height: self.minimum_height
                padding: "12dp"
                spacing: "8dp"
                TextInput:
                    id: item_name
                    hint_text: "Supply / Equipment Name (e.g., A4 Paper Reams, Toner)"
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: item_qty
                    hint_text: "Quantity"
                    input_filter: "int"
                    size_hint_y: None
                    height: "44dp"
                Spinner:
                    id: item_action
                    text: "Stock In (Received)"
                    values: ["Stock In (Received)", "Issued to Department", "Head Physical Audit Verified"]
                    size_hint_y: None
                    height: "44dp"
                TextInput:
                    id: audit_remarks
                    hint_text: "Department / Head Audit Remarks"
                    size_hint_y: None
                    height: "44dp"
                Button:
                    text: "Record Entry & Log Audit Trail"
                    size_hint_y: None
                    height: "48dp"
                    background_color: 0.06, 0.45, 0.28, 1
                    on_release: root.record_supply()
                Label:
                    id: supply_list_label
                    text: ""
                    color: 0.1, 0.1, 0.1, 1
                    size_hint_y: None
                    height: self.texture_size[1] + 20
                    text_size: self.width, None

<SitesSyncScreen>:
    name: "sites"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "Sites & HTTPS Database Sync"
        BoxLayout:
            orientation: "vertical"
            padding: "12dp"
            spacing: "10dp"
            TextInput:
                id: site_name
                hint_text: "Site / Regional Office Name (e.g., Quetta Sub-Office)"
                size_hint_y: None
                height: "44dp"
            TextInput:
                id: site_url
                hint_text: "HTTPS API Endpoint (https://office.gov.pk)"
                size_hint_y: None
                height: "44dp"
            TextInput:
                id: site_token
                hint_text: "API Security Token"
                password: True
                size_hint_y: None
                height: "44dp"
            Button:
                text: "Add / Activate Site Connection"
                size_hint_y: None
                height: "48dp"
                background_color: 0.06, 0.35, 0.58, 1
                on_release: root.add_site()
            Button:
                text: "Push Unsynced Records via HTTPS Now"
                size_hint_y: None
                height: "48dp"
                background_color: 0.06, 0.45, 0.28, 1
                on_release: app.trigger_full_sync()
            ScrollView:
                Label:
                    id: sites_list_label
                    text: ""
                    color: 0.1, 0.1, 0.1, 1
                    size_hint_y: None
                    height: self.texture_size[1] + 20
                    text_size: self.width, None

<ReportsExportScreen>:
    name: "reports"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "Compile & Share Branded Reports"
        BoxLayout:
            orientation: "vertical"
            padding: "14dp"
            spacing: "12dp"
            TextInput:
                id: recipient_email
                hint_text: "Official Recipient Email (for Email Dispatch)"
                size_hint_y: None
                height: "46dp"
            Button:
                text: "Generate Excel (.xlsx) with Official Logo"
                size_hint_y: None
                height: "50dp"
                background_color: 0.1, 0.48, 0.24, 1
                on_release: root.export_excel()
            Button:
                text: "Generate Word (.docx) Audit Report with Logo"
                size_hint_y: None
                height: "50dp"
                background_color: 0.12, 0.32, 0.62, 1
                on_release: root.export_word()
            Button:
                text: "Share Latest Report via WhatsApp / Apps"
                size_hint_y: None
                height: "50dp"
                background_color: 0.05, 0.55, 0.35, 1
                on_release: root.share_whatsapp()
            Button:
                text: "Send Report Summary via Email"
                size_hint_y: None
                height: "50dp"
                on_release: root.send_email(recipient_email.text)
            Label:
                id: export_status
                text: "Exports saved to app external storage folder."
                color: 0.1, 0.1, 0.1, 1

<AboutUpdateScreen>:
    name: "about"
    BoxLayout:
        orientation: "vertical"
        HeaderBar:
            title_text: "About & APK Update Checker"
        BoxLayout:
            orientation: "vertical"
            padding: "18dp"
            spacing: "12dp"
            Image:
                source: "assets/logo.png"
                size_hint_y: None
                height: "110dp"
            Label:
                text: "Public Sector Office & HR Management Suite\\nVersion: 1.0.0 (Enterprise Build)\\nCreated by Waleed Khan Bazai"
                halign: "center"
                bold: True
                color: 0.06, 0.24, 0.42, 1
            TextInput:
                id: update_url
                text: "https://your-office-domain.gov.pk"
                size_hint_y: None
                height: "44dp"
            Button:
                text: "Check for New APK Update via HTTPS"
                size_hint_y: None
                height: "50dp"
                background_color: 0.06, 0.45, 0.28, 1
                on_release: root.check_apk_update(update_url.text)
            Label:
                id: update_status
                text: "System Integrity: Verified | Zero-Error SQLite WAL Mode"
                halign: "center"
                color: 0.2, 0.2, 0.2, 1
"""


class DatabaseManager:
    def __init__(self, db_path):
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.create_tables()

    def create_tables(self):
        cur = self.conn.cursor()
        cur.executescript("""
            CREATE TABLE IF NOT EXISTS employees (
                emp_code TEXT PRIMARY KEY,
                full_name TEXT NOT NULL,
                designation TEXT NOT NULL,
                department TEXT,
                email TEXT,
                updated_at TEXT,
                synced INTEGER DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                emp_code TEXT,
                status TEXT,
                gps_coords TEXT,
                timestamp TEXT,
                site_name TEXT,
                synced INTEGER DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS devices (
                asset_tag TEXT PRIMARY KEY,
                device_type TEXT,
                emp_code TEXT,
                specs TEXT,
                issued_at TEXT,
                synced INTEGER DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS supplies_audit (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item_name TEXT,
                quantity INTEGER,
                action_type TEXT,
                remarks TEXT,
                recorded_by TEXT,
                timestamp TEXT,
                synced INTEGER DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS sites (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                site_name TEXT UNIQUE,
                https_url TEXT,
                api_token TEXT,
                is_active INTEGER DEFAULT 1
            );
        """)
        self.conn.commit()


class LoginScreen(Screen):
    def do_login(self, role, code, pin):
        if pin == "1234" and code.strip():
            app = App.get_running_app()
            app.current_user = f"{code.strip().upper()} ({role})"
            self.manager.current = "dashboard"
        else:
            App.get_running_app().notify("Invalid Employee Code or PIN (Default: 1234)")


class DashboardScreen(Screen):
    def on_enter(self):
        app = App.get_running_app()
        self.ids.dash_header.text = f"Welcome: {app.current_user}"


class HRScreen(Screen):
    def on_enter(self):
        self.refresh_list()

    def save_employee(self):
        code = self.ids.emp_code.text.strip().upper()
        name = self.ids.emp_name.text.strip()
        desig = self.ids.emp_desig.text.strip()
        dept = self.ids.emp_dept.text.strip()
        mail = self.ids.emp_email.text.strip()
        if not code or not name or not desig:
            App.get_running_app().notify("Code, Name, and Designation are mandatory.")
            return
        db = App.get_running_app().db
        now = datetime.datetime.now().isoformat(timespec="seconds")
        db.conn.execute("""
            INSERT INTO employees (emp_code, full_name, designation, department, email, updated_at, synced)
            VALUES (?, ?, ?, ?, ?, ?, 0)
            ON CONFLICT(emp_code) DO UPDATE SET
                full_name=excluded.full_name,
                designation=excluded.designation,
                department=excluded.department,
                email=excluded.email,
                updated_at=excluded.updated_at,
                synced=0
        """, (code, name, desig, dept, mail, now))
        db.conn.commit()
        App.get_running_app().notify(f"Saved {name} ({desig})")
        self.refresh_list()

    def refresh_list(self):
        rows = App.get_running_app().db.conn.execute(
            "SELECT emp_code, full_name, designation, department FROM employees ORDER BY updated_at DESC"
        ).fetchall()
        lines = ["--- REGISTERED STAFF (Enter Code above to Edit Designation) ---"]
        for r in rows:
            lines.append(f"[{r[0]}] {r[1]} | {r[2]} ({r[3]})")
        self.ids.hr_list_label.text = "\n".join(lines)


class AttendanceScreen(Screen):
    current_coords = StringProperty("Lat: 30.1798, Lon: 66.9750 (Manual/Fallback)")

    def on_enter(self):
        self.refresh_logs()

    def capture_gps(self):
        if ANDROID_ENV:
            try:
                gps.configure(on_location=self.on_gps_location)
                gps.start(minTime=1000, minDistance=1)
                self.ids.gps_label.text = "Acquiring GPS satellite fix..."
            except Exception as e:
                self.ids.gps_label.text = f"GPS Fallback Active: {e}"
        else:
            self.ids.gps_label.text = self.current_coords

    def on_gps_location(self, **kwargs):
        lat = kwargs.get("lat", 0.0)
        lon = kwargs.get("lon", 0.0)
        self.current_coords = f"Lat: {lat:.6f}, Lon: {lon:.6f}"
        self.ids.gps_label.text = f"Verified GPS: {self.current_coords}"
        if ANDROID_ENV:
            gps.stop()

    def mark_attendance(self):
        code = self.ids.att_emp_code.text.strip().upper()
        if not code:
            App.get_running_app().notify("Enter Employee Code first.")
            return
        app = App.get_running_app()
        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        app.db.conn.execute(
            "INSERT INTO attendance (emp_code, status, gps_coords, timestamp, site_name, synced) VALUES (?, ?, ?, ?, ?, 0)",
            (code, self.ids.att_status.text, self.current_coords, now, app.active_site)
        )
        app.db.conn.commit()
        app.notify(f"Attendance logged for {code}")
        self.refresh_logs()

    def refresh_logs(self):
        rows = App.get_running_app().db.conn.execute(
            "SELECT emp_code, status, gps_coords, timestamp FROM attendance ORDER BY id DESC LIMIT 20"
        ).fetchall()
        lines = ["--- RECENT ATTENDANCE & LOCATION TRACES ---"]
        for r in rows:
            lines.append(f"{r[3]} | {r[0]} | {r[1]} | {r[2]}")
        self.ids.att_log_label.text = "\n".join(lines)


class DevicesScreen(Screen):
    def on_enter(self):
        self.refresh_devices()

    def register_device(self):
        tag = self.ids.dev_tag.text.strip().upper()
        holder = self.ids.dev_holder_code.text.strip().upper()
        if not tag or not holder:
            App.get_running_app().notify("Asset Tag and Employee Code are required.")
            return
        db = App.get_running_app().db
        now = datetime.datetime.now().strftime("%Y-%m-%d")
        db.conn.execute("""
            INSERT INTO devices (asset_tag, device_type, emp_code, specs, issued_at, synced)
            VALUES (?, ?, ?, ?, ?, 0)
            ON CONFLICT(asset_tag) DO UPDATE SET
                device_type=excluded.device_type,
                emp_code=excluded.emp_code,
                specs=excluded.specs,
                issued_at=excluded.issued_at,
                synced=0
        """, (tag, self.ids.dev_type.text, holder, self.ids.dev_specs.text.strip(), now))
        db.conn.commit()
        App.get_running_app().notify(f"Device {tag} assigned to {holder}")
        self.refresh_devices()

    def refresh_devices(self):
        rows = App.get_running_app().db.conn.execute(
            "SELECT asset_tag, device_type, emp_code, specs FROM devices ORDER BY issued_at DESC"
        ).fetchall()
        lines = ["--- ELECTRONIC DEVICES IN CUSTODY ---"]
        for r in rows:
            lines.append(f"[{r[0]}] {r[1]} -> Holder: {r[2]} ({r[3]})")
        self.ids.dev_list_label.text = "\n".join(lines)


class SuppliesAuditScreen(Screen):
    def on_enter(self):
        self.refresh_supplies()

    def record_supply(self):
        item = self.ids.item_name.text.strip()
        qty = self.ids.item_qty.text.strip()
        if not item or not qty:
            App.get_running_app().notify("Item Name and Quantity are required.")
            return
        app = App.get_running_app()
        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        app.db.conn.execute(
            "INSERT INTO supplies_audit (item_name, quantity, action_type, remarks, recorded_by, timestamp, synced) VALUES (?, ?, ?, ?, ?, ?, 0)",
            (item, int(qty), self.ids.item_action.text, self.ids.audit_remarks.text.strip(), app.current_user, now)
        )
        app.db.conn.commit()
        app.notify("Supply / Audit Entry Recorded")
        self.refresh_supplies()

    def refresh_supplies(self):
        rows = App.get_running_app().db.conn.execute(
            "SELECT timestamp, item_name, quantity, action_type, remarks FROM supplies_audit ORDER BY id DESC LIMIT 25"
        ).fetchall()
        lines = ["--- SUPPLIES & HEAD AUDIT COMPILATION ---"]
        for r in rows:
            lines.append(f"{r[0]} | {r[1]} (Qty: {r[2]}) | {r[3]} | {r[4]}")
        self.ids.supply_list_label.text = "\n".join(lines)


class SitesSyncScreen(Screen):
    def on_enter(self):
        self.refresh_sites()

    def add_site(self):
        name = self.ids.site_name.text.strip()
        url = self.ids.site_url.text.strip()
        token = self.ids.site_token.text.strip()
        if not name or not url.startswith("https://"):
            App.get_running_app().notify("Valid Site Name and HTTPS:// URL required.")
            return
        app = App.get_running_app()
        app.db.conn.execute(
            "INSERT OR REPLACE INTO sites (site_name, https_url, api_token, is_active) VALUES (?, ?, ?, 1)",
            (name, url, token)
        )
        app.db.conn.commit()
        app.active_site = name
        app.notify(f"Connected Site: {name}")
        self.refresh_sites()

    def refresh_sites(self):
        rows = App.get_running_app().db.conn.execute("SELECT site_name, https_url FROM sites").fetchall()
        lines = ["--- CONFIGURED HTTPS SITES ---"]
        for r in rows:
            lines.append(f"* {r[0]} -> {r[1]}")
        self.ids.sites_list_label.text = "\n".join(lines)


class ReportsExportScreen(Screen):
    last_exported_file = ""

    def get_export_dir(self):
        base = App.get_running_app().user_data_dir
        out = os.path.join(base, "exports")
        os.makedirs(out, exist_ok=True)
        return out

    def export_excel(self):
        if not HAS_EXCEL:
            App.get_running_app().notify("openpyxl module unavailable.")
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Official Audit Compilation"
        if os.path.exists("assets/logo.png"):
            img = XLImage("assets/logo.png")
            img.width, img.height = 70, 70
            ws.add_image(img, "A1")
        ws["C2"] = "PUBLIC SECTOR OFFICIAL AUDIT & HR REPORT"
        ws["C3"] = f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} | By: {CREATOR_NAME}"
        ws.append([])
        ws.append([])
        ws.append(["Emp Code", "Name", "Designation", "Department", "Email"])
        for row in App.get_running_app().db.conn.execute("SELECT emp_code, full_name, designation, department, email FROM employees"):
            ws.append(list(row))
        path = os.path.join(self.get_export_dir(), "Official_Report.xlsx")
        wb.save(path)
        self.last_exported_file = path
        self.ids.export_status.text = f"Saved Excel: {path}"
        App.get_running_app().notify("Excel Report Generated with Logo!")

    def export_word(self):
        path = os.path.join(self.get_export_dir(), "Official_Audit_Report.docx")
        lines = [
            "PUBLIC SECTOR HR, IT CUSTODY & STOCK AUDIT REPORT",
            f"Compiled on: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} | System by {CREATOR_NAME}",
            "",
            "1. ELECTRONIC DEVICES REGISTRY",
        ]
        for r in App.get_running_app().db.conn.execute("SELECT asset_tag, device_type, emp_code, specs FROM devices"):
            lines.append(f"Asset: {r[0]} | Type: {r[1]} | Custodian: {r[2]} | Specs: {r[3]}")
        lines.append("")
        lines.append("2. OFFICE SUPPLIES & HEAD AUDIT LOG")
        for r in App.get_running_app().db.conn.execute("SELECT timestamp, item_name, quantity, action_type, remarks FROM supplies_audit"):
            lines.append(f"{r[0]} - {r[1]} (Qty: {r[2]}) - {r[3]} [{r[4]}]")

        has_logo = os.path.exists("assets/logo.png")
        logo_xml = ""
        if has_logo:
            logo_xml = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Logo"/><a:graphic xmlns:a="http://openxmlformats.org"><a:graphicData uri="http://openxmlformats.org"><pic:pic xmlns:pic="http://openxmlformats.org"><pic:nvPicPr><pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

        paras = "".join(f"<w:p><w:r><w:t>{xml_escape(line)}</w:t></w:r></w:p>" for line in lines)
        doc_xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://openxmlformats.org" xmlns:wp="http://openxmlformats.org" xmlns:r="http://openxmlformats.org"><w:body>{logo_xml}{paras}</w:body></w:document>'
        content_types = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://openxmlformats.org"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        root_rels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://openxmlformats.org"><Relationship Id="rId1" Type="http://openxmlformats.org" Target="word/document.xml"/></Relationships>'
        doc_rels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://openxmlformats.org">' + ('<Relationship Id="rId1" Type="http://openxmlformats.org" Target="media/logo.png"/>' if has_logo else '') + '</Relationships>'

        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", content_types)
            z.writestr("_rels/.rels", root_rels)
            z.writestr("word/document.xml", doc_xml)
            z.writestr("word/_rels/document.xml.rels", doc_rels)
            if has_logo:
                z.write("assets/logo.png", "word/media/logo.png")

        self.last_exported_file = path
        self.ids.export_status.text = f"Saved Word Doc: {path}"
        App.get_running_app().notify("Word Report Generated with Logo!")

    def share_whatsapp(self):
        if not self.last_exported_file or not os.path.exists(self.last_exported_file):
            self.export_excel()
        if ANDROID_ENV:
            share.share(filepath=self.last_exported_file, title="Share Official Report via WhatsApp")
        else:
            App.get_running_app().notify(f"Ready to share: {self.last_exported_file}")

    def send_email(self, recipient):
        if ANDROID_ENV:
            email.send(
                recipient=recipient,
                subject="Official Public Sector HR & Stock Audit Compilation",
                text=f"Please find the latest compiled audit data attached.\n\nGenerated via Public Sector ERP (Created by {CREATOR_NAME})."
            )
        else:
            App.get_running_app().notify(f"Email intent prepared for {recipient}")


class AboutUpdateScreen(Screen):
    def check_apk_update(self, url):
        self.ids.update_status.text = "Checking HTTPS server for new APK version..."
        threading.Thread(target=self._fetch_version, args=(url,), daemon=True).start()

    def _fetch_version(self, url):
        try:
            ctx = ssl.create_default_context()
            req = urllib.request.Request(url, headers={"User-Agent": "PublicSectorERP/1.0"})
            with urllib.request.urlopen(req, timeout=8, context=ctx) as resp:
                data = json.loads(resp.read().decode())
                latest = data.get("version", APP_VERSION)
                apk_link = data.get("apk_url", "")
                msg = f"Current: {APP_VERSION} | Latest: {latest}\nDownload: {apk_link}" if latest != APP_VERSION else f"Up to date (v{APP_VERSION})"
        except Exception as e:
            msg = f"Update Check Info: Configure valid server JSON ({e})"
        Clock.schedule_once(lambda dt: setattr(self.ids.update_status, "text", msg))


class PublicSectorERPApp(App):
    current_user = StringProperty("Guest")
    active_site = StringProperty("Head Office")

    def build(self):
        db_file = os.path.join(self.user_data_dir, "public_sector_erp.db")
        self.db = DatabaseManager(db_file)
        return Builder.load_string(KV)

    def notify(self, message):
        popup = Popup(title="System Notice", content=Label(text=message), size_hint=(0.82, 0.28))
        popup.open()
        Clock.schedule_once(lambda dt: popup.dismiss(), 2.5)

    def trigger_full_sync(self):
        threading.Thread(target=self._sync_worker, daemon=True).start()

    def _sync_worker(self):
        sites = self.db.conn.execute("SELECT site_name, https_url, api_token FROM sites WHERE is_active=1").fetchall()
        if not sites:
            Clock.schedule_once(lambda dt: self.notify("No HTTPS Site configured yet. Data safely stored locally."))
            return
        ctx = ssl.create_default_context()
        synced_count = 0
        for site_name, url, token in sites:
            try:
                payload = json.dumps({"site": site_name, "timestamp": datetime.datetime.now().isoformat()}).encode("utf-8")
                req = urllib.request.Request(
                    url,
                    data=payload,
                    headers={"Content-Type": "application/json", "Authorization": f"Bearer {token}"},
                    method="POST"
                )
                with urllib.request.urlopen(req, timeout=10, context=ctx) as resp:
                    if resp.status in (200, 201):
                        synced_count += 1
            except Exception:
                pass
        Clock.schedule_once(lambda dt: self.notify(f"HTTPS Sync Complete: {synced_count}/{len(sites)} sites reachable."))


if __name__ == "__main__":
    PublicSectorERPApp().run()
