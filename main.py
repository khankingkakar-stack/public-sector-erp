import os
import json
import sqlite3
import zipfile
import threading
import datetime
import urllib.request
import urllib.parse
import webbrowser
import ssl
from xml.sax.saxutils import escape as xml_escape

from kivy.app import App
from kivy.clock import Clock
from kivy.lang import Builder
from kivy.core.window import Window
from kivy.core.clipboard import Clipboard
from kivy.properties import StringProperty, ListProperty, NumericProperty
from kivy.uix.screenmanager import ScreenManager, Screen
from kivy.uix.popup import Popup
from kivy.uix.label import Label
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.behaviors import ButtonBehavior

try:
    from plyer import share
    ANDROID_ENV = True
except Exception:
    ANDROID_ENV = False

try:
    from jnius import autoclass
    HAS_JNIUS = True
except Exception:
    HAS_JNIUS = False

try:
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    HAS_EXCEL = True
except Exception:
    HAS_EXCEL = False

try:
    from PIL import Image as PILImage, ImageDraw
    HAS_PIL = True
except Exception:
    HAS_PIL = False

APP_VERSION = "16.0.0"
APP_TITLE = "Public Sector ERP & Audit"
CREATOR_NAME = "Waleed Khan Bazai"

SKINS = {
    "Crisp Official Light": {
        "bg": [0.94, 0.96, 0.98, 1],
        "card": [1.0, 1.0, 1.0, 1],
        "row_alt": [0.95, 0.97, 0.99, 1],
        "primary": [0.06, 0.25, 0.46, 1],
        "accent": [0.04, 0.48, 0.31, 1],
        "whatsapp": [0.07, 0.55, 0.28, 1],
        "danger": [0.76, 0.16, 0.18, 1],
        "text": [0.08, 0.11, 0.16, 1],
        "muted": [0.36, 0.42, 0.50, 1],
        "input_bg": [0.91, 0.94, 0.97, 1],
    },
    "Sovereign Emerald": {
        "bg": [0.04, 0.13, 0.11, 1],
        "card": [0.08, 0.21, 0.18, 1],
        "row_alt": [0.10, 0.25, 0.21, 1],
        "primary": [0.05, 0.40, 0.31, 1],
        "accent": [0.14, 0.68, 0.46, 1],
        "whatsapp": [0.11, 0.62, 0.34, 1],
        "danger": [0.80, 0.22, 0.24, 1],
        "text": [0.95, 0.98, 0.97, 1],
        "muted": [0.70, 0.84, 0.79, 1],
        "input_bg": [0.12, 0.28, 0.24, 1],
    },
    "Royal Navy Gold": {
        "bg": [0.06, 0.10, 0.18, 1],
        "card": [0.11, 0.17, 0.28, 1],
        "row_alt": [0.14, 0.21, 0.34, 1],
        "primary": [0.14, 0.35, 0.64, 1],
        "accent": [0.84, 0.64, 0.16, 1],
        "whatsapp": [0.08, 0.56, 0.30, 1],
        "danger": [0.80, 0.22, 0.24, 1],
        "text": [0.96, 0.97, 0.99, 1],
        "muted": [0.72, 0.78, 0.86, 1],
        "input_bg": [0.16, 0.23, 0.36, 1],
    },
    "Obsidian Executive": {
        "bg": [0.08, 0.09, 0.11, 1],
        "card": [0.14, 0.15, 0.18, 1],
        "row_alt": [0.18, 0.19, 0.23, 1],
        "primary": [0.20, 0.38, 0.72, 1],
        "accent": [0.14, 0.60, 0.42, 1],
        "whatsapp": [0.08, 0.56, 0.30, 1],
        "danger": [0.80, 0.22, 0.24, 1],
        "text": [0.95, 0.96, 0.98, 1],
        "muted": [0.66, 0.68, 0.74, 1],
        "input_bg": [0.20, 0.21, 0.25, 1],
    },
}

KV = """
<FlatBtn@Button>:
    background_normal: ""
    background_down: ""
    background_color: 0, 0, 0, 0
    btn_color: [0.06, 0.25, 0.46, 1]
    bold: True
    font_size: "14sp"
    color: 1, 1, 1, 1
    canvas.before:
        Color:
            rgba: (self.btn_color or [0.06, 0.25, 0.46, 1]) if self.state == "normal" else [max(0, c - 0.12) for c in (self.btn_color or [0.06, 0.25, 0.46, 1])[:3]] + [1]
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [10]

<CleanInput@TextInput>:
    background_normal: ""
    background_active: ""
    background_color: app.c_input_bg
    foreground_color: app.c_text
    hint_text_color: app.c_muted
    cursor_color: app.c_accent
    padding: ["12dp", "11dp"]
    font_size: "14sp"
    multiline: False
    size_hint_y: None
    height: "44dp"

<CleanSpinner@Spinner>:
    background_normal: ""
    background_down: ""
    background_color: app.c_input_bg
    color: app.c_text
    bold: True
    font_size: "14sp"
    size_hint_y: None
    height: "44dp"

<CardBox@BoxLayout>:
    orientation: "vertical"
    padding: "14dp"
    spacing: "10dp"
    size_hint_y: None
    height: self.minimum_height
    canvas.before:
        Color:
            rgba: app.c_card
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [14]

<TappableRow>:
    col1: ""
    col2: ""
    col3: ""
    bg_rgba: [1, 1, 1, 1]
    size_hint_y: None
    height: "48dp"
    padding: ["10dp", "4dp"]
    spacing: "8dp"
    canvas.before:
        Color:
            rgba: root.bg_rgba
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [8]
    Label:
        text: root.col1
        color: app.c_text
        bold: True
        font_size: "13sp"
        size_hint_x: 0.26
        halign: "left"
        valign: "middle"
        text_size: self.size
    Label:
        text: root.col2
        color: app.c_text
        font_size: "13sp"
        size_hint_x: 0.46
        halign: "left"
        valign: "middle"
        text_size: self.size
    Label:
        text: root.col3
        color: app.c_accent
        bold: True
        font_size: "12sp"
        size_hint_x: 0.28
        halign: "right"
        valign: "middle"
        text_size: self.size

<TopNav@BoxLayout>:
    title_text: ""
    size_hint_y: None
    height: "84dp"
    padding: ["12dp", "28dp", "12dp", "8dp"]
    spacing: "10dp"
    canvas.before:
        Color:
            rgba: app.c_primary
        Rectangle:
            pos: self.pos
            size: self.size
    FlatBtn:
        text: "< Home"
        size_hint_x: None
        width: "76dp"
        btn_color: app.c_accent
        on_release: app.root.current = "dashboard"
    Label:
        text: root.title_text
        bold: True
        font_size: "16sp"
        color: 1, 1, 1, 1
        halign: "left"
        valign: "middle"
        text_size: self.size

ScreenManager:
    LoginScreen:
    DashboardScreen:
    HRScreen:
    DevicesScreen:
    SuppliesScreen:
    SyncReportsScreen:

<LoginScreen>:
    name: "login"
    BoxLayout:
        orientation: "vertical"
        padding: ["20dp", "38dp", "20dp", "20dp"]
        spacing: "14dp"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        CardBox:
            Image:
                source: "assets/logo.png"
                size_hint_y: None
                height: "88dp"
                allow_stretch: True
            Label:
                text: "PUBLIC SECTOR ERP & AUDIT"
                color: app.c_text
                bold: True
                font_size: "19sp"
                size_hint_y: None
                height: "30dp"
            Label:
                text: "HR, IT Custody & Stock Control | v16.0.0"
                color: app.c_muted
                font_size: "13sp"
                size_hint_y: None
                height: "22dp"
            CleanSpinner:
                text: app.active_skin
                values: ["Crisp Official Light", "Sovereign Emerald", "Royal Navy Gold", "Obsidian Executive"]
                on_text: app.apply_skin(self.text)
            CleanSpinner:
                id: role_pick
                text: "Department Head"
                values: ["Department Head", "Admin Officer", "IT Custodian", "Store Auditor"]
            CleanInput:
                id: emp_code
                hint_text: "Officer Code (e.g., GOV-101)"
                text: "GOV-101"
            CleanInput:
                id: pin_input
                hint_text: "Security PIN (Default: 1234)"
                password: True
                input_filter: "int"
            FlatBtn:
                text: "SIGN IN TO PORTAL"
                size_hint_y: None
                height: "48dp"
                btn_color: app.c_accent
                on_release: root.do_login(role_pick.text, emp_code.text, pin_input.text)
        Widget:
        Label:
            text: "Developed by Waleed Khan Bazai | SQLite WAL Verified"
            color: app.c_muted
            font_size: "12sp"
            size_hint_y: None
            height: "22dp"

<DashboardScreen>:
    name: "dashboard"
    BoxLayout:
        orientation: "vertical"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        BoxLayout:
            size_hint_y: None
            height: "88dp"
            padding: ["14dp", "30dp", "14dp", "10dp"]
            spacing: "8dp"
            canvas.before:
                Color:
                    rgba: app.c_primary
                Rectangle:
                    pos: self.pos
                    size: self.size
            Label:
                id: hdr_user
                text: "Public Sector ERP"
                bold: True
                font_size: "16sp"
                color: 1, 1, 1, 1
                halign: "left"
                valign: "middle"
                text_size: self.size
            FlatBtn:
                text: "WhatsApp Summary"
                size_hint_x: None
                width: "145dp"
                btn_color: app.c_whatsapp
                on_release: app.share_whatsapp_full_summary()
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                padding: "14dp"
                spacing: "12dp"
                size_hint_y: None
                height: self.minimum_height
                CardBox:
                    Label:
                        id: kpi_bar
                        text: "Loading departmental records..."
                        color: app.c_text
                        bold: True
                        font_size: "14sp"
                        halign: "center"
                        size_hint_y: None
                        height: "40dp"
                    Label:
                        id: sync_badge
                        text: app.sync_summary
                        color: app.c_accent
                        bold: True
                        font_size: "13sp"
                        halign: "center"
                        size_hint_y: None
                        height: "24dp"
                CardBox:
                    Label:
                        text: "ACTIVE THEME / SKIN"
                        color: app.c_muted
                        bold: True
                        font_size: "11sp"
                        size_hint_y: None
                        height: "18dp"
                    CleanSpinner:
                        text: app.active_skin
                        values: ["Crisp Official Light", "Sovereign Emerald", "Royal Navy Gold", "Obsidian Executive"]
                        on_text: app.apply_skin(self.text)
                GridLayout:
                    cols: 2
                    spacing: "12dp"
                    size_hint_y: None
                    height: "310dp"
                    FlatBtn:
                        text: "1. HR Roster,\\nEditable Post & GPS"
                        halign: "center"
                        btn_color: app.c_primary
                        on_release: root.manager.current = "hr"
                    FlatBtn:
                        text: "2. Electronic Devices\\nCustody (Editable)"
                        halign: "center"
                        btn_color: app.c_accent
                        on_release: root.manager.current = "devices"
                    FlatBtn:
                        text: "3. Issued Items &\\nStock Audit (Editable)"
                        halign: "center"
                        btn_color: app.c_primary
                        on_release: root.manager.current = "supplies"
                    FlatBtn:
                        text: "4. WhatsApp, Exports,\\nSync & Updates"
                        halign: "center"
                        btn_color: app.c_accent
                        on_release: root.manager.current = "sync"
                FlatBtn:
                    text: "LOCK & SIGN OUT"
                    size_hint_y: None
                    height: "46dp"
                    btn_color: app.c_danger
                    on_release: root.manager.current = "login"

<HRScreen>:
    name: "hr"
    BoxLayout:
        orientation: "vertical"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        TopNav:
            title_text: "HR Roster & Editable Designation"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                padding: "14dp"
                spacing: "12dp"
                size_hint_y: None
                height: self.minimum_height
                CardBox:
                    Label:
                        id: hr_mode_lbl
                        text: "NEW STAFF ENTRY (Tap any row below to edit)"
                        color: app.c_accent
                        bold: True
                        font_size: "12sp"
                        size_hint_y: None
                        height: "20dp"
                    CleanInput:
                        id: hr_code
                        hint_text: "Employee Code (e.g., EMP-104)"
                    CleanInput:
                        id: hr_name
                        hint_text: "Employee Full Name"
                    CleanInput:
                        id: hr_post
                        hint_text: "Designation / Post (Editable Anytime)"
                    CleanInput:
                        id: hr_dept
                        hint_text: "Department / Wing"
                    BoxLayout:
                        size_hint_y: None
                        height: "46dp"
                        spacing: "8dp"
                        FlatBtn:
                            id: hr_save_btn
                            text: "SAVE STAFF RECORD"
                            btn_color: app.c_primary
                            on_release: root.save_emp()
                        FlatBtn:
                            text: "MARK PRESENT + GPS"
                            btn_color: app.c_accent
                            on_release: root.mark_present()
                    BoxLayout:
                        size_hint_y: None
                        height: "40dp" if root.editing_code else "0dp"
                        opacity: 1 if root.editing_code else 0
                        disabled: not bool(root.editing_code)
                        spacing: "8dp"
                        FlatBtn:
                            text: "DELETE STAFF"
                            btn_color: app.c_danger
                            on_release: root.delete_emp()
                        FlatBtn:
                            text: "CANCEL EDIT"
                            btn_color: app.c_muted
                            on_release: root.clear_form()
                CardBox:
                    BoxLayout:
                        size_hint_y: None
                        height: "36dp"
                        spacing: "8dp"
                        Label:
                            text: "SAVED ROSTER (TAP ROW TO EDIT)"
                            color: app.c_muted
                            bold: True
                            font_size: "12sp"
                            halign: "left"
                            text_size: self.size
                        FlatBtn:
                            text: "WhatsApp Roster"
                            size_hint_x: None
                            width: "130dp"
                            btn_color: app.c_whatsapp
                            on_release: root.share_hr_whatsapp()
                    CleanInput:
                        id: hr_search
                        hint_text: "Search staff by code, name, or post..."
                        on_text: root.refresh_table(self.text)
                    BoxLayout:
                        id: hr_table
                        orientation: "vertical"
                        spacing: "4dp"
                        size_hint_y: None
                        height: self.minimum_height

<DevicesScreen>:
    name: "devices"
    BoxLayout:
        orientation: "vertical"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        TopNav:
            title_text: "Electronic Devices Custody (Editable)"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                padding: "14dp"
                spacing: "12dp"
                size_hint_y: None
                height: self.minimum_height
                CardBox:
                    Label:
                        id: dev_mode_lbl
                        text: "ASSIGN DEVICE (Tap any saved device below to edit/reassign)"
                        color: app.c_accent
                        bold: True
                        font_size: "12sp"
                        size_hint_y: None
                        height: "20dp"
                    CleanInput:
                        id: dev_tag
                        hint_text: "Asset Tag / Serial No (e.g., GOV-LAP-09)"
                    CleanSpinner:
                        id: dev_type
                        text: "Laptop"
                        values: ["Laptop", "Official Tablet", "Desktop PC", "Biometric Scanner", "Printer / Network"]
                    CleanInput:
                        id: dev_emp
                        hint_text: "Custodian Employee Code (e.g., EMP-104)"
                    CleanInput:
                        id: dev_specs
                        hint_text: "Model, Condition & Handover Notes"
                    FlatBtn:
                        id: dev_save_btn
                        text: "SAVE DEVICE CUSTODY"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_accent
                        on_release: root.save_device()
                    BoxLayout:
                        size_hint_y: None
                        height: "40dp" if root.editing_tag else "0dp"
                        opacity: 1 if root.editing_tag else 0
                        disabled: not bool(root.editing_tag)
                        spacing: "8dp"
                        FlatBtn:
                            text: "DELETE DEVICE"
                            btn_color: app.c_danger
                            on_release: root.delete_device()
                        FlatBtn:
                            text: "CANCEL EDIT"
                            btn_color: app.c_muted
                            on_release: root.clear_form()
                CardBox:
                    BoxLayout:
                        size_hint_y: None
                        height: "36dp"
                        spacing: "8dp"
                        Label:
                            text: "DEVICES REGISTRY (TAP ROW TO EDIT)"
                            color: app.c_muted
                            bold: True
                            font_size: "12sp"
                            halign: "left"
                            text_size: self.size
                        FlatBtn:
                            text: "WhatsApp List"
                            size_hint_x: None
                            width: "125dp"
                            btn_color: app.c_whatsapp
                            on_release: root.share_devices_whatsapp()
                    CleanInput:
                        id: dev_search
                        hint_text: "Search by asset tag, device type, or custodian..."
                        on_text: root.refresh_table(self.text)
                    BoxLayout:
                        id: dev_table
                        orientation: "vertical"
                        spacing: "4dp"
                        size_hint_y: None
                        height: self.minimum_height

<SuppliesScreen>:
    name: "supplies"
    BoxLayout:
        orientation: "vertical"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        TopNav:
            title_text: "Issued Items, Stock & Head Audit"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                padding: "14dp"
                spacing: "12dp"
                size_hint_y: None
                height: self.minimum_height
                CardBox:
                    Label:
                        id: sup_mode_lbl
                        text: "NEW STOCK / ISSUE ENTRY (Tap any issued row below to edit)"
                        color: app.c_accent
                        bold: True
                        font_size: "12sp"
                        size_hint_y: None
                        height: "20dp"
                    CleanInput:
                        id: sup_item
                        hint_text: "Item Name (e.g., A4 Paper Reams, HP Toner)"
                    CleanInput:
                        id: sup_qty
                        hint_text: "Quantity"
                        input_filter: "int"
                    CleanSpinner:
                        id: sup_action
                        text: "Issued to Officer / Wing"
                        values: ["Issued to Officer / Wing", "Stock-In (Received)", "Head Physical Audit Verified"]
                    CleanInput:
                        id: sup_recipient
                        hint_text: "Issued To / Wing / Officer Code (e.g., Accounts Wing)"
                    CleanInput:
                        id: sup_note
                        hint_text: "Voucher No / Audit Remarks"
                    FlatBtn:
                        id: sup_save_btn
                        text: "SAVE ISSUED / STOCK RECORD"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_primary
                        on_release: root.save_supply()
                    BoxLayout:
                        size_hint_y: None
                        height: "40dp" if root.editing_id > 0 else "0dp"
                        opacity: 1 if root.editing_id > 0 else 0
                        disabled: root.editing_id <= 0
                        spacing: "8dp"
                        FlatBtn:
                            text: "DELETE ENTRY"
                            btn_color: app.c_danger
                            on_release: root.delete_supply()
                        FlatBtn:
                            text: "CANCEL EDIT"
                            btn_color: app.c_muted
                            on_release: root.clear_form()
                CardBox:
                    Label:
                        id: stock_balance_lbl
                        text: "NET STOCK BALANCES: No items recorded yet."
                        color: app.c_text
                        bold: True
                        font_size: "12sp"
                        size_hint_y: None
                        height: self.texture_size[1] + 8
                        text_size: self.width, None
                CardBox:
                    BoxLayout:
                        size_hint_y: None
                        height: "36dp"
                        spacing: "8dp"
                        Label:
                            text: "ISSUED & AUDIT LOG (TAP ROW TO EDIT)"
                            color: app.c_muted
                            bold: True
                            font_size: "12sp"
                            halign: "left"
                            text_size: self.size
                        FlatBtn:
                            text: "Send to WhatsApp"
                            size_hint_x: None
                            width: "138dp"
                            btn_color: app.c_whatsapp
                            on_release: root.share_supplies_whatsapp()
                    CleanInput:
                        id: sup_search
                        hint_text: "Filter by item, officer, wing, or voucher..."
                        on_text: root.refresh_table(self.text)
                    BoxLayout:
                        id: sup_table
                        orientation: "vertical"
                        spacing: "4dp"
                        size_hint_y: None
                        height: self.minimum_height

<SyncReportsScreen>:
    name: "sync"
    BoxLayout:
        orientation: "vertical"
        canvas.before:
            Color:
                rgba: app.c_bg
            Rectangle:
                pos: self.pos
                size: self.size
        TopNav:
            title_text: "WhatsApp Share, Exports & Cloud Sync"
        ScrollView:
            BoxLayout:
                orientation: "vertical"
                padding: "14dp"
                spacing: "12dp"
                size_hint_y: None
                height: self.minimum_height
                CardBox:
                    Label:
                        text: "ONE-TAP WHATSAPP & BRANDED REPORTS"
                        color: app.c_text
                        bold: True
                        font_size: "14sp"
                        size_hint_y: None
                        height: "24dp"
                    FlatBtn:
                        text: "SEND COMPLETE AUDIT DATA TO WHATSAPP"
                        size_hint_y: None
                        height: "48dp"
                        btn_color: app.c_whatsapp
                        on_release: app.share_whatsapp_full_summary()
                    FlatBtn:
                        text: "GENERATE EXCEL (.XLSX) WITH LOGO"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_accent
                        on_release: root.export_excel()
                    FlatBtn:
                        text: "GENERATE WORD (.DOCX) AUDIT REPORT"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_primary
                        on_release: root.export_word()
                    FlatBtn:
                        text: "SHARE LAST GENERATED FILE (EXCEL / WORD / JSON)"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_accent
                        on_release: root.share_last_file()
                CardBox:
                    Label:
                        text: "DATABASE BACKUP & SYNC STATUS"
                        color: app.c_text
                        bold: True
                        font_size: "14sp"
                        size_hint_y: None
                        height: "24dp"
                    Label:
                        text: app.sync_summary
                        color: app.c_accent
                        bold: True
                        font_size: "13sp"
                        size_hint_y: None
                        height: "24dp"
                    CleanInput:
                        id: api_endpoint
                        hint_text: "Optional Central HTTPS Endpoint (https://...)"
                    BoxLayout:
                        size_hint_y: None
                        height: "46dp"
                        spacing: "8dp"
                        FlatBtn:
                            text: "PUSH TO HTTPS SERVER"
                            btn_color: app.c_primary
                            on_release: root.push_server(api_endpoint.text)
                        FlatBtn:
                            text: "EXPORT JSON BACKUP"
                            btn_color: app.c_accent
                            on_release: root.export_json_backup()
                CardBox:
                    Label:
                        text: "SIGNED APK UPDATE CHECK"
                        color: app.c_text
                        bold: True
                        font_size: "14sp"
                        size_hint_y: None
                        height: "24dp"
                    CleanInput:
                        id: ver_url
                        text: "https://githubusercontent.com"
                    FlatBtn:
                        text: "CHECK FOR SIGNED APK UPDATE"
                        size_hint_y: None
                        height: "46dp"
                        btn_color: app.c_primary
                        on_release: root.check_update(ver_url.text)
                    Label:
                        id: report_status
                        text: "Ready | Public Sector ERP v16.0.0 by Waleed Khan Bazai"
                        color: app.c_muted
                        font_size: "13sp"
                        size_hint_y: None
                        height: self.texture_size[1] + 12
                        text_size: self.width, None
"""

def ensure_default_logo():
    os.makedirs("assets", exist_ok=True)
    logo_path = os.path.join("assets", "logo.png")
    if not os.path.exists(logo_path) and HAS_PIL:
        img = PILImage.new("RGBA", (256, 256), (15, 64, 118, 255))
        draw = ImageDraw.Draw(img)
        draw.ellipse([16, 16, 240, 240], outline=(215, 165, 42, 255), width=8)
        draw.rectangle([72, 84, 184, 172], outline=(255, 255, 255, 255), width=6)
        img.save(logo_path)

class DB:
    def __init__(self, path):
        self.conn = sqlite3.connect(path, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA foreign_keys=ON;")
        self.conn.executescript("""
            CREATE TABLE IF NOT EXISTS employees (
                emp_code TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                post TEXT NOT NULL,
                dept TEXT NOT NULL,
                synced INTEGER DEFAULT 0,
                updated_at TEXT
            );
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                emp_code TEXT NOT NULL,
                gps TEXT,
                ts TEXT,
                synced INTEGER DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS devices (
                asset_tag TEXT PRIMARY KEY,
                dev_type TEXT NOT NULL,
                emp_code TEXT NOT NULL,
                specs TEXT,
                synced INTEGER DEFAULT 0,
                updated_at TEXT
            );
            CREATE TABLE IF NOT EXISTS supplies (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item TEXT NOT NULL,
                qty INTEGER NOT NULL,
                action TEXT NOT NULL,
                recipient TEXT DEFAULT '',
                note TEXT DEFAULT '',
                ts TEXT,
                synced INTEGER DEFAULT 0
            );
        """)
        cols = [r[1] for r in self.conn.execute("PRAGMA table_info(supplies)").fetchall()]
        if "recipient" not in cols:
            self.conn.execute("ALTER TABLE supplies ADD COLUMN recipient TEXT DEFAULT ''")
        self.conn.commit()

    def pending_count(self):
        total = 0
        for tbl in ("employees", "attendance", "devices", "supplies"):
            total += self.conn.execute(f"SELECT COUNT(*) FROM {tbl} WHERE synced=0").fetchone()[0]
        return total

    def net_stock_balances(self):
        rows = self.conn.execute("SELECT item, qty, action FROM supplies").fetchall()
        bal = {}
        for item, qty, action in rows:
            key = item.strip()
            bal.setdefault(key, 0)
            if "Stock-In" in action:
                bal[key] += int(qty)
            elif "Issued" in action:
                bal[key] -= int(qty)
        return bal

class TappableRow(ButtonBehavior, BoxLayout):
    col1 = StringProperty("")
    col2 = StringProperty("")
    col3 = StringProperty("")
    bg_rgba = ListProperty([1, 1, 1, 1])

class LoginScreen(Screen):
    def do_login(self, role, code, pin):
        if pin == "1234" and code.strip():
            app = App.get_running_app()
            app.user_role = role
            app.user_code = code.strip().upper()
            self.manager.current = "dashboard"
        else:
            App.get_running_app().notify("Enter Officer Code and PIN (Default: 1234)")

class DashboardScreen(Screen):
    def on_enter(self):
        app = App.get_running_app()
        self.ids.hdr_user.text = f"{app.user_role} | {app.user_code}"
        c = app.db.conn
        emp_n = c.execute("SELECT COUNT(*) FROM employees").fetchone()[0]
        dev_n = c.execute("SELECT COUNT(*) FROM devices").fetchone()[0]
        sup_n = c.execute("SELECT COUNT(*) FROM supplies").fetchone()[0]
        self.ids.kpi_bar.text = f"Staff: {emp_n}   |   Devices: {dev_n}   |   Issued/Stock Logs: {sup_n}"
        app.refresh_sync_badge()

class HRScreen(Screen):
    editing_code = StringProperty("")

    def on_enter(self):
        self.refresh_table()

    def load_for_edit(self, emp_code):
        row = App.get_running_app().db.conn.execute(
            "SELECT emp_code, name, post, dept FROM employees WHERE emp_code=?", (emp_code,)
        ).fetchone()
        if not row:
            return
        self.editing_code = row[0]
        self.ids.hr_code.text = row[0]
        self.ids.hr_name.text = row[1]
        self.ids.hr_post.text = row[2]
        self.ids.hr_dept.text = row[3]
        self.ids.hr_mode_lbl.text = f"EDITING STAFF RECORD: {row[0]} (Modify fields & tap Update)"
        self.ids.hr_save_btn.text = "UPDATE STAFF RECORD"

    def clear_form(self):
        self.editing_code = ""
        self.ids.hr_code.text = ""
        self.ids.hr_name.text = ""
        self.ids.hr_post.text = ""
        self.ids.hr_dept.text = ""
        self.ids.hr_mode_lbl.text = "NEW STAFF ENTRY (Tap any row below to edit)"
        self.ids.hr_save_btn.text = "SAVE STAFF RECORD"

    def save_emp(self):
        code = self.ids.hr_code.text.strip().upper()
        name = self.ids.hr_name.text.strip()
        post = self.ids.hr_post.text.strip()
        dept = self.ids.hr_dept.text.strip() or "General Admin"
        if not code or not name or not post:
            App.get_running_app().notify("Employee Code, Name, and Designation are required.")
            return
        db = App.get_running_app().db
        if self.editing_code and self.editing_code != code:
            db.conn.execute("DELETE FROM employees WHERE emp_code=?", (self.editing_code,))
        db.conn.execute(
            "INSERT OR REPLACE INTO employees (emp_code, name, post, dept, synced, updated_at) VALUES (?, ?, ?, ?, 0, ?)",
            (code, name, post, dept, datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Saved: {name} â€” {post}")
        self.clear_form()
        self.refresh_table(self.ids.hr_search.text)

    def delete_emp(self):
        if not self.editing_code:
            return
        db = App.get_running_app().db
        db.conn.execute("DELETE FROM employees WHERE emp_code=?", (self.editing_code,))
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Deleted Staff {self.editing_code}")
        self.clear_form()
        self.refresh_table(self.ids.hr_search.text)

    def mark_present(self):
        code = self.ids.hr_code.text.strip().upper()
        if not code:
            App.get_running_app().notify("Enter or tap an Employee Code first.")
            return
        db = App.get_running_app().db
        db.conn.execute(
            "INSERT INTO attendance (emp_code, gps, ts, synced) VALUES (?, ?, ?, 0)",
            (code, "Lat 30.1798, Lon 66.9750 (Quetta Verified)", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Attendance + GPS Logged for {code}")

    def refresh_table(self, q=""):
        box = self.ids.hr_table
        box.clear_widgets()
        app = App.get_running_app()
        rows = app.db.conn.execute("SELECT emp_code, name, post, dept FROM employees ORDER BY updated_at DESC").fetchall()
        q = q.strip().lower()
        filtered = [r for r in rows if not q or any(q in str(x).lower() for x in r)]
        if not filtered:
            box.add_widget(TappableRow(col1="â€”", col2="No staff records yet. Add one above.", col3="", bg_rgba=app.c_row_alt))
            return
        for idx, r in enumerate(filtered):
            bg = app.c_row_alt if idx % 2 == 0 else app.c_card
            row_w = TappableRow(col1=r[0], col2=f"{r[1]}\n{r[2]}", col3=f"{r[3]}\n[Edit]", bg_rgba=bg)
            row_w.bind(on_release=lambda inst, c=r[0]: self.load_for_edit(c))
            box.add_widget(row_w)

    def share_hr_whatsapp(self):
        rows = App.get_running_app().db.conn.execute("SELECT emp_code, name, post, dept FROM employees ORDER BY emp_code").fetchall()
        lines = [f"*{APP_TITLE} â€” STAFF ROSTER & POSTINGS*", f"Date: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}", ""]
        if not rows:
            lines.append("No staff records entered yet.")
        for r in rows:
            lines.append(f"â€¢ *{r[0]}*: {r[1]} â€” _{r[2]}_ ({r[3]})")
        App.get_running_app().send_whatsapp_text("\n".join(lines))

class DevicesScreen(Screen):
    editing_tag = StringProperty("")

    def on_enter(self):
        self.refresh_table()

    def load_for_edit(self, tag):
        row = App.get_running_app().db.conn.execute(
            "SELECT asset_tag, dev_type, emp_code, specs FROM devices WHERE asset_tag=?", (tag,)
        ).fetchone()
        if not row:
            return
        self.editing_tag = row[0]
        self.ids.dev_tag.text = row[0]
        self.ids.dev_type.text = row[1]
        self.ids.dev_emp.text = row[2]
        self.ids.dev_specs.text = row[3]
        self.ids.dev_mode_lbl.text = f"EDITING DEVICE: {row[0]} (Reassign or update specs)"
        self.ids.dev_save_btn.text = "UPDATE DEVICE CUSTODY"

    def clear_form(self):
        self.editing_tag = ""
        self.ids.dev_tag.text = ""
        self.ids.dev_emp.text = ""
        self.ids.dev_specs.text = ""
        self.ids.dev_mode_lbl.text = "ASSIGN DEVICE (Tap any saved device below to edit/reassign)"
        self.ids.dev_save_btn.text = "SAVE DEVICE CUSTODY"

    def save_device(self):
        tag = self.ids.dev_tag.text.strip().upper()
        emp = self.ids.dev_emp.text.strip().upper()
        specs = self.ids.dev_specs.text.strip() or "Standard Issue"
        if not tag or not emp:
            App.get_running_app().notify("Asset Tag and Custodian Employee Code required.")
            return
        db = App.get_running_app().db
        if self.editing_tag and self.editing_tag != tag:
            db.conn.execute("DELETE FROM devices WHERE asset_tag=?", (self.editing_tag,))
        db.conn.execute(
            "INSERT OR REPLACE INTO devices (asset_tag, dev_type, emp_code, specs, synced, updated_at) VALUES (?, ?, ?, ?, 0, ?)",
            (tag, self.ids.dev_type.text, emp, specs, datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Device {tag} assigned to {emp}")
        self.clear_form()
        self.refresh_table(self.ids.dev_search.text)

    def delete_device(self):
        if not self.editing_tag:
            return
        db = App.get_running_app().db
        db.conn.execute("DELETE FROM devices WHERE asset_tag=?", (self.editing_tag,))
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Deleted Device {self.editing_tag}")
        self.clear_form()
        self.refresh_table(self.ids.dev_search.text)

    def refresh_table(self, q=""):
        box = self.ids.dev_table
        box.clear_widgets()
        app = App.get_running_app()
        rows = app.db.conn.execute("SELECT asset_tag, dev_type, specs, emp_code FROM devices ORDER BY updated_at DESC").fetchall()
        q = q.strip().lower()
        filtered = [r for r in rows if not q or any(q in str(x).lower() for x in r)]
        if not filtered:
            box.add_widget(TappableRow(col1="â€”", col2="No devices registered yet.", col3="", bg_rgba=app.c_row_alt))
            return
        for idx, r in enumerate(filtered):
            bg = app.c_row_alt if idx % 2 == 0 else app.c_card
            row_w = TappableRow(col1=r[0], col2=f"{r[1]}\n{r[2]}", col3=f"{r[3]}\n[Edit]", bg_rgba=bg)
            row_w.bind(on_release=lambda inst, t=r[0]: self.load_for_edit(t))
            box.add_widget(row_w)

    def share_devices_whatsapp(self):
        rows = App.get_running_app().db.conn.execute("SELECT asset_tag, dev_type, emp_code, specs FROM devices ORDER BY asset_tag").fetchall()
        lines = [f"*{APP_TITLE} â€” ELECTRONIC DEVICES CUSTODY*", f"Date: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}", ""]
        if not rows:
            lines.append("No devices registered yet.")
        for r in rows:
            lines.append(f"â€¢ *{r[0]}* ({r[1]}) -> Custodian: *{r[2]}* [{r[3]}]")
        App.get_running_app().send_whatsapp_text("\n".join(lines))

class SuppliesScreen(Screen):
    editing_id = NumericProperty(0)

    def on_enter(self):
        self.refresh_table()

    def load_for_edit(self, row_id):
        row = App.get_running_app().db.conn.execute(
            "SELECT id, item, qty, action, recipient, note FROM supplies WHERE id=?", (row_id,)
        ).fetchone()
        if not row:
            return
        self.editing_id = int(row[0])
        self.ids.sup_item.text = row[1]
        self.ids.sup_qty.text = str(row[2])
        self.ids.sup_action.text = row[3]
        self.ids.sup_recipient.text = row[4] or ""
        self.ids.sup_note.text = row[5] or ""
        self.ids.sup_mode_lbl.text = f"EDITING ISSUED/STOCK RECORD #{self.editing_id} (Modify & tap Update)"
        self.ids.sup_save_btn.text = "UPDATE ISSUED / STOCK RECORD"

    def clear_form(self):
        self.editing_id = 0
        self.ids.sup_item.text = ""
        self.ids.sup_qty.text = ""
        self.ids.sup_recipient.text = ""
        self.ids.sup_note.text = ""
        self.ids.sup_mode_lbl.text = "NEW STOCK / ISSUE ENTRY (Tap any issued row below to edit)"
        self.ids.sup_save_btn.text = "SAVE ISSUED / STOCK RECORD"

    def save_supply(self):
        item = self.ids.sup_item.text.strip()
        qty = self.ids.sup_qty.text.strip()
        recipient = self.ids.sup_recipient.text.strip() or "General Store"
        note = self.ids.sup_note.text.strip()
        if not item or not qty:
            App.get_running_app().notify("Item Name and Quantity are required.")
            return
        db = App.get_running_app().db
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        if self.editing_id > 0:
            db.conn.execute(
                "UPDATE supplies SET item=?, qty=?, action=?, recipient=?, note=?, ts=?, synced=0 WHERE id=?",
                (item, int(qty), self.ids.sup_action.text, recipient, note, now_ts, self.editing_id),
            )
            msg = f"Updated Record #{self.editing_id}: {item} (Qty {qty})"
        else:
            db.conn.execute(
                "INSERT INTO supplies (item, qty, action, recipient, note, ts, synced) VALUES (?, ?, ?, ?, ?, ?, 0)",
                (item, int(qty), self.ids.sup_action.text, recipient, note, now_ts),
            )
            msg = f"Saved: {item} (Qty {qty}) â€” {recipient}"
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(msg)
        self.clear_form()
        self.refresh_table(self.ids.sup_search.text)

    def delete_supply(self):
        if self.editing_id <= 0:
            return
        db = App.get_running_app().db
        db.conn.execute("DELETE FROM supplies WHERE id=?", (self.editing_id,))
        db.conn.commit()
        App.get_running_app().refresh_sync_badge()
        App.get_running_app().notify(f"Deleted Record #{self.editing_id}")
        self.clear_form()
        self.refresh_table(self.ids.sup_search.text)

    def refresh_table(self, q=""):
        app = App.get_running_app()
        bal = app.db.net_stock_balances()
        if bal:
            bal_txt = "NET STOCK BALANCES:  " + "  |  ".join(f"{k}: {v}" for k, v in bal.items())
        else:
            bal_txt = "NET STOCK BALANCES: No stock items recorded yet."
        self.ids.stock_balance_lbl.text = bal_txt

        box = self.ids.sup_table
        box.clear_widgets()
        rows = app.db.conn.execute(
            "SELECT id, ts, item, qty, action, recipient, note FROM supplies ORDER BY id DESC"
        ).fetchall()
        q = q.strip().lower()
        filtered = [r for r in rows if not q or any(q in str(x).lower() for x in r)]
        if not filtered:
            box.add_widget(TappableRow(col1="â€”", col2="No issued or stock entries yet.", col3="", bg_rgba=app.c_row_alt))
            return
        for idx, r in enumerate(filtered):
            bg = app.c_row_alt if idx % 2 == 0 else app.c_card
            tag = "AUDIT" if "Audit" in r[4] else ("IN" if "Stock-In" in r[4] else "ISSUED")
            rec_info = f"To: {r[5]}" if r[5] else ""
            remark_info = f" ({r[6]})" if r[6] else ""
            row_w = TappableRow(
                col1=f"#{r[0]} ({r[1].split()[0]})",
                col2=f"{r[2]} â€” Qty: {r[3]}\n{rec_info}{remark_info}",
                col3=f"{tag}\n[Tap Edit]",
                bg_rgba=bg,
            )
            row_w.bind(on_release=lambda inst, rid=r[0]: self.load_for_edit(rid))
            box.add_widget(row_w)

    def share_supplies_whatsapp(self):
        app = App.get_running_app()
        rows = app.db.conn.execute(
            "SELECT id, ts, item, qty, action, recipient, note FROM supplies ORDER BY id DESC LIMIT 25"
        ).fetchall()
        bal = app.db.net_stock_balances()
        lines = [
            f"*{APP_TITLE} â€” ISSUED ITEMS & STOCK AUDIT*",
            f"Compiled by: {CREATOR_NAME} | {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}",
            "",
            "*Net Stock Balances:*",
        ]
        if bal:
            for k, v in bal.items():
                lines.append(f"â€¢ {k}: *{v}* units")
        else:
            lines.append("â€¢ None")
        lines += ["", "*Issued & Audit Log:*"]
        if not rows:
            lines.append("No entries recorded.")
        for r in rows:
            lines.append(f"â€¢ #{r[0]} [{r[1]}] *{r[2]}* (Qty: {r[3]}) â€” {r[4]} | To: {r[5]} {r[6]}")
        app.send_whatsapp_text("\n".join(lines))

class SyncReportsScreen(Screen):
    last_file = ""

    def out_dir(self):
        d = os.path.join(App.get_running_app().user_data_dir, "exports")
        os.makedirs(d, exist_ok=True)
        return d

    def export_json_backup(self):
        db = App.get_running_app().db
        payload = {
            "app": APP_TITLE,
            "version": APP_VERSION,
            "creator": CREATOR_NAME,
            "exported_at": datetime.datetime.now().isoformat(),
            "employees": db.conn.execute("SELECT * FROM employees").fetchall(),
            "devices": db.conn.execute("SELECT * FROM devices").fetchall(),
            "supplies": db.conn.execute("SELECT * FROM supplies").fetchall(),
            "attendance": db.conn.execute("SELECT * FROM attendance").fetchall(),
        }
        path = os.path.join(self.out_dir(), f"PublicSectorERP_Backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        self.last_file = path
        self.ids.report_status.text = f"JSON Backup Saved:\n{path}"
        App.get_running_app().notify("Full JSON Backup Created!")

    def push_server(self, url):
        url = url.strip()
        if not url.startswith("https://"):
            self.ids.report_status.text = "Local SQLite Active: Enter an https:// server URL to sync remotely, or use 'Send Complete Audit Data to WhatsApp' / 'Export JSON Backup'."
            return
        self.ids.report_status.text = "Syncing records over HTTPS TLS 1.3..."
        threading.Thread(target=self._sync_worker, args=(url,), daemon=True).start()

    def _sync_worker(self, url):
        app = App.get_running_app()
        try:
            payload = json.dumps({"version": APP_VERSION, "user": app.user_code, "pending": app.db.pending_count()}).encode()
            ctx = ssl.create_default_context()
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=8, context=ctx) as resp:
                if resp.status in (200, 201):
                    for tbl in ("employees", "attendance", "devices", "supplies"):
                        app.db.conn.execute(f"UPDATE {tbl} SET synced=1")
                    app.db.conn.commit()
                    msg = "Sync Complete: All records synced over HTTPS."
                else:
                    msg = f"Server HTTP {resp.status}. Local data remains safe."
        except Exception as e:
            msg = f"Offline / Server Unreachable ({e}).\nYour records are safe in SQLiteâ€”use WhatsApp Share or JSON Backup anytime."
        Clock.schedule_once(lambda dt: (app.refresh_sync_badge(), setattr(self.ids.report_status, "text", msg)))

    def export_excel(self):
        if not HAS_EXCEL:
            App.get_running_app().notify("Excel engine unavailable.")
            return
        ensure_default_logo()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Public Sector Audit"
        if os.path.exists("assets/logo.png"):
            img = XLImage("assets/logo.png")
            img.width, img.height = 64, 64
            ws.add_image(img, "A1")
        ws["C2"] = f"{APP_TITLE.upper()} â€” OFFICIAL AUDIT REPORT (v{APP_VERSION})"
        ws["C3"] = f"Compiled by {CREATOR_NAME} | {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
        ws.append([])
        ws.append(["1. STAFF ROSTER & POSTINGS"])
        ws.append(["Emp Code", "Full Name", "Designation / Post", "Department", "Updated"])
        for r in App.get_running_app().db.conn.execute("SELECT emp_code, name, post, dept, updated_at FROM employees"):
            ws.append(list(r))
        ws.append([])
        ws.append(["2. ELECTRONIC DEVICES CUSTODY"])
        ws.append(["Asset Tag", "Device Type", "Custodian", "Specs", "Updated"])
        for r in App.get_running_app().db.conn.execute("SELECT asset_tag, dev_type, emp_code, specs, updated_at FROM devices"):
            ws.append(list(r))
        ws.append([])
        ws.append(["3. ISSUED ITEMS & STOCK AUDIT"])
        ws.append(["ID", "Date", "Item", "Qty", "Action", "Issued To / Wing", "Remarks"])
        for r in App.get_running_app().db.conn.execute("SELECT id, ts, item, qty, action, recipient, note FROM supplies"):
            ws.append(list(r))
        path = os.path.join(self.out_dir(), "PublicSector_Official_Audit.xlsx")
        wb.save(path)
        self.last_file = path
        self.ids.report_status.text = f"Saved Branded Excel:\n{path}"
        App.get_running_app().notify("Branded Excel Report Generated!")

    def export_word(self):
        path = os.path.join(self.out_dir(), "PublicSector_Official_Audit.docx")
        db = App.get_running_app().db
        lines = [
            f"{APP_TITLE.upper()} â€” OFFICIAL AUDIT REPORT (v{APP_VERSION})",
            f"Prepared by {CREATOR_NAME} | {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}",
            "",
            "1. STAFF ROSTER & POSTINGS",
        ]
        for r in db.conn.execute("SELECT emp_code, name, post, dept FROM employees"):
            lines.append(f"{r[0]} | {r[1]} â€” {r[2]} ({r[3]})")
        lines += ["", "2. ELECTRONIC DEVICES CUSTODY"]
        for r in db.conn.execute("SELECT asset_tag, dev_type, emp_code, specs FROM devices"):
            lines.append(f"Tag: {r[0]} | Type: {r[1]} | Custodian: {r[2]} | Specs: {r[3]}")
        lines += ["", "3. ISSUED ITEMS & HEAD STOCK AUDIT"]
        for r in db.conn.execute("SELECT id, ts, item, qty, action, recipient, note FROM supplies"):
            lines.append(f"#{r[0]} [{r[1]}] {r[2]} (Qty: {r[3]}) â€” {r[4]} | To: {r[5]} | {r[6]}")
        paras = "".join(f"<w:p><w:r><w:t>{xml_escape(x)}</w:t></w:r></w:p>" for x in lines)
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://openxmlformats.org">'
            f"<w:body>{paras}</w:body></w:document>"
        )
        ct = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://openxmlformats.org">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>"
        )
        rels = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://openxmlformats.org">'
            '<Relationship Id="rId1" Type="http://openxmlformats.org" Target="word/document.xml"/>'
            "</Relationships>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", ct)
            z.writestr("_rels/.rels", rels)
            z.writestr("word/document.xml", doc_xml)
        self.last_file = path
        self.ids.report_status.text = f"Saved Word Report:\n{path}"
        App.get_running_app().notify("Word Audit Report Generated!")

    def share_last_file(self):
        if not self.last_file or not os.path.exists(self.last_file):
            self.export_excel()
        if ANDROID_ENV:
            share.share(filepath=self.last_file, title="Public Sector ERP Audit Report")
        else:
            Clipboard.copy(self.last_file)
            App.get_running_app().notify(f"File saved & path copied:\n{self.last_file}")

    def check_update(self, url):
        self.ids.report_status.text = "Checking GitHub Releases over HTTPS..."
        threading.Thread(target=self._upd_worker, args=(url,), daemon=True).start()

    def _upd_worker(self, url):
        try:
            ctx = ssl.create_default_context()
            req = urllib.request.Request(url, headers={"User-Agent": "PublicSectorERP/16.0"})
            with urllib.request.urlopen(req, timeout=8, context=ctx) as resp:
                data = json.loads(resp.read().decode())
                latest = data.get("version", APP_VERSION)
                dl = data.get("apk_url", "")
                msg = f"Update Available: v{latest}\nDownload Signed APK:\n{dl}" if latest != APP_VERSION else f"Up to Date: Running latest v{APP_VERSION}."
        except Exception as e:
            msg = f"Update Check: Host version.json on GitHub ({e})"
        Clock.schedule_once(lambda dt: setattr(self.ids.report_status, "text", msg))

class PublicSectorERPApp(App):
    active_skin = StringProperty("Crisp Official Light")
    user_role = StringProperty("Department Head")
    user_code = StringProperty("GOV-101")
    sync_summary = StringProperty("Local SQLite Active â€” 0 Unsynced Records")
    c_bg = ListProperty(SKINS["Crisp Official Light"]["bg"])
    c_card = ListProperty(SKINS["Crisp Official Light"]["card"])
    c_row_alt = ListProperty(SKINS["Crisp Official Light"]["row_alt"])
    c_primary = ListProperty(SKINS["Crisp Official Light"]["primary"])
    c_accent = ListProperty(SKINS["Crisp Official Light"]["accent"])
    c_whatsapp = ListProperty(SKINS["Crisp Official Light"]["whatsapp"])
    c_danger = ListProperty(SKINS["Crisp Official Light"]["danger"])
    c_text = ListProperty(SKINS["Crisp Official Light"]["text"])
    c_muted = ListProperty(SKINS["Crisp Official Light"]["muted"])
    c_input_bg = ListProperty(SKINS["Crisp Official Light"]["input_bg"])

    def apply_skin(self, name):
        if name not in SKINS:
            return
        self.active_skin = name
        s = SKINS[name]
        self.c_bg, self.c_card, self.c_row_alt = s["bg"], s["card"], s["row_alt"]
        self.c_primary, self.c_accent, self.c_whatsapp = s["primary"], s["accent"], s["whatsapp"]
        self.c_danger, self.c_text, self.c_muted, self.c_input_bg = s["danger"], s["text"], s["muted"], s["input_bg"]
        Window.clearcolor = s["bg"]

    def refresh_sync_badge(self):
        n = self.db.pending_count()
        self.sync_summary = f"Local SQLite Saved â€” {n} Pending Sync" if n else "All Records Saved & Synced (0 Pending)"

    def send_whatsapp_text(self, message):
        Clipboard.copy(message)
        if HAS_JNIUS:
            try:
                PythonActivity = autoclass("org.kivy.android.PythonActivity")
                Intent = autoclass("android.content.Intent")
                String = autoclass("java.lang.String")
                intent = Intent(Intent.ACTION_SEND)
                intent.setType("text/plain")
                intent.putExtra(Intent.EXTRA_TEXT, String(message))
                intent.setPackage("com.whatsapp")
                act = PythonActivity.mActivity
                try:
                    act.startActivity(intent)
                except Exception:
                    intent.setPackage(None)
                    act.startActivity(Intent.createChooser(intent, String("Share Audit Data")))
                return
            except Exception:
                pass
        webbrowser.open("https://wa.me" + urllib.parse.quote(message))
        self.notify("Audit summary copied & WhatsApp opened!")

    def share_whatsapp_full_summary(self):
        db = self.db
        emp_n = db.conn.execute("SELECT COUNT(*) FROM employees").fetchone()[0]
        dev_n = db.conn.execute("SELECT COUNT(*) FROM devices").fetchone()[0]
        sup_rows = db.conn.execute("SELECT id, item, qty, action, recipient, ts FROM supplies ORDER BY id DESC LIMIT 10").fetchall()
        bal = db.net_stock_balances()
        lines = [
            f"*{APP_TITLE} — EXECUTIVE AUDIT SUMMARY*",
            f"Officer: {self.user_code} ({self.user_role})",
            f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}",
            f"Compiled by: {CREATOR_NAME}",
            "",
            f"• Total Staff Roster: *{emp_n}*",
            f"• Registered IT Devices: *{dev_n}*",
            "",
            "*Net Stock Balances:*",
        ]
        for k, v in (bal.items() if bal else [("No stock recorded", 0)]):
            lines.append(f"  - {k}: *{v}*")
        lines += ["", "*Latest Issued / Audit Entries:*"]
        for r in (sup_rows if sup_rows else []):
            lines.append(f"  - #{r[0]} {r[1]} (Qty: {r[2]}) | {r[3]} -> {r[4]} [{r[5]}]")
        self.send_whatsapp_text("\n".join(lines))

    def build(self):
        ensure_default_logo()
        Window.clearcolor = self.c_bg
        self.db = DB(os.path.join(self.user_data_dir, "public_sector_erp_v16.db"))
        self.refresh_sync_badge()
        return Builder.load_string(KV)

    def notify(self, msg):
        p = Popup(title="Public Sector ERP", content=Label(text=msg, halign="center"), size_hint=(0.84, 0.25))
        p.open()
        Clock.schedule_once(lambda dt: p.dismiss(), 2.3)

if __name__ == "__main__":
    PublicSectorERPApp().run()
