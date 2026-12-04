"""Shared browser, Excel, and D365 helpers."""
import atexit
import argparse
import re
import sys
import csv
import time
import zipfile
import xml.etree.ElementTree as ET
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from playwright.sync_api import expect, sync_playwright

# ---------------- ตั้งค่า ----------------
BASE = "https://operations-dc3-rth-prod01.crm5.dynamics.com"
APP_ID = "02d373cd-b255-ec11-8f8f-000d3ac7aa53"
LIST_URL = (
    f"{BASE}/main.aspx?appid={APP_ID}&forceUCI=1&pagetype=entitylist&etn=incident"
    "&viewid=a8ce8755-787a-f111-ab0e-6045bd219565&viewType=1039"
)
OPEN_CASE_FROM_LIST = True   # วิธี Resolve แบบกดหน้าจอ: เปิดเคสจากรายการ (ค้นหาเลขเคสแล้วคลิก) ไม่เปิดด้วยลิงก์ GUID
RECORD_URL = f"{BASE}/main.aspx?appid={APP_ID}&forceUCI=1&pagetype=entityrecord&etn=incident&id="
PROFILE_DIR = Path("browser_profile")          # ใช้ login เดียวกับ d365_recorder.py
DATA_DIR = Path(__file__).resolve().parent.parent / "data"
# โฟลเดอร์เก็บภาพ/ไฟล์ผลลัพธ์ (สร้างให้อัตโนมัติ):
#   results/form_row/      form_row*.png      ภาพฟอร์ม New Case ก่อนกด Save
#   results/resolve/       resolve_*.png      ภาพหน้าต่าง Resolve ก่อนกด Resolve
#   results/resolve_fail/  resolve_fail_*.png + resolve_fail_*.txt  เมื่อ Resolve ไม่สำเร็จ
RESULTS_DIR = Path("results")


def result_path(sub, filename):
    d = RESULTS_DIR / sub
    d.mkdir(parents=True, exist_ok=True)
    return d / filename


def excel_files():
    """คืนรายการไฟล์ Excel ใน data โดยเรียงตามชื่อ และไม่รวมไฟล์ชั่วคราวของ Excel"""
    if not DATA_DIR.is_dir():
        return []
    return sorted(
        (p for p in DATA_DIR.iterdir()
         if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm"}
         and not p.name.startswith("~$")),
        key=lambda p: p.name.lower(),
    )


def select_xlsx():
    """ให้ผู้ใช้เลือกไฟล์ Excel จาก data หรือระบุพาธเอง"""
    files = excel_files()
    if not files:
        sys.exit(f"ไม่พบไฟล์ Excel ในโฟลเดอร์ {DATA_DIR}")

    print(f"\nเลือกไฟล์ Excel จาก {DATA_DIR}:")
    for i, path in enumerate(files, 1):
        print(f"{i}. {path.name}")
    while True:
        choice = input("เลือกหมายเลขไฟล์ หรือระบุพาธไฟล์: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(files):
            return files[int(choice) - 1]
        path = Path(choice)
        if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"}:
            return path
        data_path = DATA_DIR / choice
        if data_path.is_file() and data_path.suffix.lower() in {".xlsx", ".xlsm"}:
            return data_path
        print("ไม่พบไฟล์ Excel กรุณาเลือกหมายเลขหรือระบุพาธใหม่")


def resolve_xlsx(path):
    """รองรับทั้งพาธเต็ม พาธสัมพัทธ์ และชื่อไฟล์ที่อยู่ใน data"""
    if path:
        candidate = Path(path)
        if candidate.is_file():
            return candidate
        data_path = DATA_DIR / path
        if data_path.is_file():
            return data_path
        sys.exit(f"ไม่พบไฟล์ Excel: {path}")
    return select_xlsx()


SHEET = "Cases"                                 # ชื่อชีตที่ใช้ (ถ้าไม่พบชื่อนี้จะใช้ชีตที่เปิดค้างอยู่)

# ชื่อหัวคอลัมน์ใน Excel
COL = {
    "title": "Case Title",
    "device": "Device Number/Config ID",
    "problem": "Problem Code",
    "priority": "Priority",
    "status": "Status Reason",
    "channel": "Channel",
    "summary": "Work Order Summary",       # สมมติว่าใส่ลงช่อง Description ของเคส
    "case_id": "Record Case ID",
    "rtype": "Resolution Type",
    "resolution": "Resolution",
    "rstatus": "Resolve Status",
}
OPTIONAL_COLS = {"rstatus"}   # ไม่มีในไฟล์ก็ทำงานได้ (rstatus จะถูกเพิ่มให้เอง)

STATUS_OK = "Resolve complete"
STATUS_FAIL = "Can't Resolve"
# ใส่ในช่อง Record Case ID เมื่อกด Save แล้วแต่ยืนยันเลขเคสไม่ได้ กันสร้างซ้ำตอนรันรอบหน้า
UNCONFIRMED = "ตรวจเอง: บันทึกแล้วแต่ไม่ได้เลขเคส"

# data-id ที่ได้จากการอัด
NEW_CASE_BTN = "incident|NoRelationship|HomePageGrid|Mscrm.HomepageGrid.incident.NewRecord"
SAVE_BTN = "incident|NoRelationship|Form|Mscrm.Form.incident.Save"
RESOLVE_BTN = "incident|NoRelationship|Form|Mscrm.Form.incident.Resolve"
TITLE = "title.fieldControl-text-box-text"
DESC = "description.fieldControl-text-box-text"
TICKET = "ticketnumber.fieldControl-text-box-text"
STATUS_SELECT = "statuscode.fieldControl-option-set-select"
CHANNEL_SELECT = "caseorigincode.fieldControl-option-set-select"
RTYPE_SELECT = "resolutionType_id.fieldControl-option-set-select"
RESOLUTION_INPUT = "resolution_id.fieldControl-text-box-text"
RESOLVE_OK = "ok_id"

# ปุ่ม dialog ที่ยอมให้กดอัตโนมัติ (ตามที่เห็นในการอัด) -- ปุ่มอื่นจะไม่ถูกกด
SAFE_DIALOG_SELECTORS = ['[data-id="ignore_save"]', '[data-id="confirmButton"]', '[data-id="okButton"]']
SAFE_DIALOG_LABELS = {"Ignore and save", "Save and continue", "Continue anyway", "OK"}


def valid_case_no(x):
    return bool(re.fullmatch(r"CAS-\d+-[A-Z0-9]+", x or ""))


def short_err(e):
    lines = str(e).strip().splitlines()
    return f"{type(e).__name__}: {lines[0][:300] if lines else ''}"


# ---------------- helpers ----------------
def vis(page, data_id):
    return page.locator(f'[data-id="{data_id}"]:visible').first


DIALOG_LOG = []      # ข้อความ dialog ที่เจอ (ใช้บอกสาเหตุตอน Resolve ไม่ได้)


def dialog_text(page):
    """ข้อความใน dialog ที่เปิดอยู่ (ถ้ามี)"""
    try:
        d = page.locator('[role="alertdialog"]:visible, [role="dialog"]:visible').last
        if d.count():
            return " ".join((d.inner_text(timeout=1500) or "").split())[:200]
    except Exception:
        pass
    return ""


def clear_dialogs(page, rounds=8):
    """กด dialog ที่รู้จัก (duplicate / unsaved / memo) จนไม่เหลือ  คืน True ถ้ากดอย่างน้อย 1 ครั้ง"""
    any_clicked = False
    for _ in range(rounds):
        clicked = False
        for sel in SAFE_DIALOG_SELECTORS:
            btn = page.locator(sel + ":visible")
            if btn.count():
                label = (btn.first.inner_text() or "").strip()
                if label in SAFE_DIALOG_LABELS:
                    note = dialog_text(page)
                    DIALOG_LOG.append(f"{label}: {note}")
                    print(f"   dialog -> {label}" + (f"  [{note[:90]}]" if note else ""))
                    btn.first.click()
                    page.wait_for_timeout(900)
                    clicked = any_clicked = True
                    break
                print(f"   (พบ dialog ที่ไม่รู้จัก '{label}' ไม่กดให้ ต้องกดเอง)")
        if not clicked:
            page.wait_for_timeout(1200)
            if not any(page.locator(s + ":visible").count() for s in SAFE_DIALOG_SELECTORS):
                return any_clicked
    return any_clicked


def set_text(page, data_id, value):
    el = vis(page, data_id)
    el.wait_for(timeout=20000)
    el.click()
    el.fill(value)
    el.press("Tab")           # ให้ D365 รับ change event


def dismiss_title_suggestion(page):
    """ปิดคำแนะนำค่าเดิมของ D365 ก่อนกรอก Case Title จาก Excel"""
    selectors = [
        '[data-id*="title"][data-id*="reject"]:visible',
        '[data-id*="title"][data-id*="dismiss"]:visible',
        '[data-id*="title"][data-id*="discard"]:visible',
        '[data-id*="title"][data-id*="cancel"]:visible',
        '[data-id*="suggestion"][data-id*="reject"]:visible',
        '[data-id*="suggestion"][data-id*="dismiss"]:visible',
        '[data-id*="suggestion"][data-id*="discard"]:visible',
        '[data-id*="suggestion"][data-id*="cancel"]:visible',
        '[aria-label*="reject" i]:visible',
        '[aria-label*="dismiss" i]:visible',
        '[aria-label*="discard" i]:visible',
        '[aria-label*="decline" i]:visible',
        '[title*="reject" i]:visible',
        '[title*="dismiss" i]:visible',
        '[title*="discard" i]:visible',
        '[title*="decline" i]:visible',
    ]
    for selector in selectors:
        button = page.locator(selector).first
        if button.count():
            button.click()
            page.wait_for_timeout(300)
            print("   ปิดคำแนะนำ Case Title แล้ว")
            return True
    return False


def set_case_title(page, value):
    """ปิดคำแนะนำที่อาจโผล่หลังโฟกัสช่อง แล้วกรอกชื่อเคสจาก Excel"""
    el = vis(page, TITLE)
    el.wait_for(timeout=20000)
    el.click()
    page.wait_for_timeout(300)
    dismiss_title_suggestion(page)
    el.fill(value)
    el.press("Tab")           # ให้ D365 รับ change event


def set_option(page, data_id, value):
    vis(page, data_id).click()
    opt = page.get_by_role("option", name=value, exact=True).first
    try:
        opt.wait_for(timeout=10000)
    except Exception:
        names = [t.strip() for t in page.get_by_role("option").all_inner_texts() if t.strip()]
        page.keyboard.press("Escape")
        raise RuntimeError(f"ไม่พบตัวเลือก '{value}' ตัวเลือกที่มี: {names[:12]}")
    opt.click()


def _norm(t):
    return " ".join((t or "").replace("*", " ").split()).casefold()


def lookup_matches(cur, want):
    """ค่าใน lookup ตรงกับที่ต้องการไหม: ต้องเท่ากัน หรือขึ้นต้นเหมือนกัน
    ไม่ใช้ 'มีคำนี้อยู่ในข้อความ' เพราะ 'Office Hour' จะไปตรงกับ 'Non-Office Hour'"""
    c, w = _norm(cur), _norm(want)
    if not c or c in ("---", "--") or not w:
        return False
    return c == w or c.startswith(w) or w.startswith(c)


def pick_item(items, text):
    """เลือกผลการค้นหาที่ข้อความตรงที่สุด: เท่ากันก่อน แล้วขึ้นต้นเหมือนกัน แล้วตัวแรก"""
    w = _norm(text)
    texts = []
    for i in range(items.count()):
        try:
            texts.append(_norm(items.nth(i).inner_text(timeout=2000)))
        except Exception:
            texts.append("")
    for i, t in enumerate(texts):
        if t == w:
            return items.nth(i)
    for i, t in enumerate(texts):
        if t.startswith(w):
            return items.nth(i)
    return items.first


def set_lookup(page, lk, text):
    """lookup เช่น ricoh_customerasset / ricoh_problemcode / ricoh_priority"""
    tag = page.locator(f'[data-id="{lk}.fieldControl-LookupResultsDropdown_{lk}_selected_tag_text"]:visible')
    if tag.count():
        if lookup_matches(tag.first.inner_text() or "", text):
            return                                   # มีค่านี้อยู่แล้ว ไปต่อ (ไม่ลบ)
        cancel = page.locator(f'[data-id="{lk}.fieldControl-LookupResultsDropdown_{lk}_microsoftIcon_cancelButton"]:visible')
        if cancel.count():
            cancel.first.click()
    inp = vis(page, f"{lk}.fieldControl-LookupResultsDropdown_{lk}_textInputBox_with_filter_new")
    inp.wait_for(timeout=15000)
    inp.click()
    inp.fill(text)
    items = page.locator(f'span[data-id^="{lk}.fieldControl-"]:visible', has_text=text)
    items.first.wait_for(timeout=15000)
    page.wait_for_timeout(400)                       # ให้รายการผลการค้นหาโหลดครบก่อนเลือก
    pick_item(items, text).click()
    page.wait_for_timeout(500)


def ensure_login(page):
    page.goto(LIST_URL)
    if "login.microsoftonline.com" in page.url or "login.live.com" in page.url:
        print("ยังไม่ได้ล็อกอิน: ล็อกอินในหน้าต่างเบราว์เซอร์ให้เสร็จ (รอสูงสุด 5 นาที)...")
        page.wait_for_url(re.compile(r"dynamics\.com/main\.aspx"), timeout=300000)
    page.locator(f'[data-id="{NEW_CASE_BTN}"]').first.wait_for(timeout=90000)
    clear_dialogs(page, rounds=2)


def recover(page):
    """หลังเคสพลาด: กลับหน้ารายการ (ทิ้งฟอร์มที่ค้าง ไม่กดบันทึกอะไรเพิ่ม) เพื่อไปเคสถัดไป"""
    try:
        page.goto(LIST_URL)
        page.locator(f'[data-id="{NEW_CASE_BTN}"]').first.wait_for(timeout=60000)
    except Exception as e:
        print(f"   (กลับหน้ารายการไม่สำเร็จ: {short_err(e)})")


def confirm(msg, yes):
    if yes:
        return True
    return input(f"{msg} [y/N]: ").strip().lower() == "y"


# ---------------- Excel ----------------
class Sheet:
    def __init__(self, path):
        self.path = path
        try:
            open(path, "ab").close()
        except PermissionError:
            sys.exit("เขียนไฟล์ Excel ไม่ได้: ปิดไฟล์นี้ใน Excel ก่อนแล้วรันใหม่")
        self.wb = openpyxl.load_workbook(path)
        self.ws = self.wb[SHEET] if SHEET in self.wb.sheetnames else self.wb.active
        self._restore_ext_validations()
        self._index()
        missing = [v for k, v in COL.items() if k not in OPTIONAL_COLS and v not in self.head]
        if missing:
            sys.exit(f"ไม่พบคอลัมน์ในชีต '{self.ws.title}': {missing} (ยังไม่ได้แก้ไฟล์ Excel)")
        if "rstatus" not in self.idx:
            self._add_status_column()
            self._index()

    def _restore_ext_validations(self):
        """dropdown ที่ดึงรายการจากชีตอื่น (เช่น Lists!A2:A4) Excel เก็บแบบ x14 ซึ่ง openpyxl จะทิ้งตอนเซฟ
        จึงอ่านจาก XML เดิมแล้วใส่กลับเป็น dropdown ปกติ เพื่อไม่ให้ dropdown หายหลังบอทเขียนไฟล์"""
        try:
            ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                  "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                  "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
                  "xm": "http://schemas.microsoft.com/office/excel/2006/main"}
            with zipfile.ZipFile(self.path) as z:
                wbx = ET.fromstring(z.read("xl/workbook.xml"))
                rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
                rid = next(sh.get("{%s}id" % ns["r"]) for sh in wbx.find("m:sheets", ns)
                           if sh.get("name") == self.ws.title)
                target = next(r.get("Target") for r in rels if r.get("Id") == rid)
                part = target.lstrip("/") if target.startswith("/") else "xl/" + target
                sheet = ET.fromstring(z.read(part))
            have = {str(dv.sqref) for dv in self.ws.data_validations.dataValidation}
            restored = 0
            for x in sheet.iter("{%s}dataValidation" % ns["x14"]):
                f = x.find("x14:formula1/xm:f", ns)
                rng = x.find("xm:sqref", ns)
                if f is None or rng is None or not f.text or not rng.text or rng.text in have:
                    continue
                dv = DataValidation(type=x.get("type") or "list", formula1=f.text,
                                    allow_blank=x.get("allowBlank") == "1",
                                    showErrorMessage=x.get("showErrorMessage") == "1",
                                    showInputMessage=x.get("showInputMessage") == "1")
                dv.add(rng.text)
                self.ws.add_data_validation(dv)
                restored += 1
            if restored:
                print(f"กู้ dropdown ที่อ้างอิงชีตอื่นกลับมา {restored} รายการ (กันหายตอนบอทเขียนไฟล์)")
        except Exception as e:
            print(f"(กู้ dropdown ไม่สำเร็จ: {short_err(e)})")

    def _index(self):
        self.head = {str(c.value).strip(): c.column for c in self.ws[1] if c.value}
        self.idx = {k: self.head[v] for k, v in COL.items() if v in self.head}

    def _save(self):
        try:
            self.wb.save(self.path)
            return True
        except PermissionError:
            return False

    def _add_status_column(self):
        """เพิ่มคอลัมน์ Resolve Status ต่อท้าย พร้อม dropdown และสีเขียว/แดง"""
        ws = self.ws
        last_col = max(self.head.values())
        col = last_col + 1
        letter = get_column_letter(col)
        max_row = max(ws.max_row, 2)
        end_row = max(max_row, 500)
        for r in range(1, max_row + 1):
            src, dst = ws.cell(r, last_col), ws.cell(r, col)
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
        ws.cell(1, col).value = COL["rstatus"]
        ws.column_dimensions[letter].width = 20

        dv = DataValidation(type="list", formula1=f'"{STATUS_OK},{STATUS_FAIL}"', allow_blank=True,
                            showErrorMessage=True, errorTitle="ค่าไม่ถูกต้อง",
                            error=f"เลือกจากรายการ: {STATUS_OK} / {STATUS_FAIL}")
        rng = f"{letter}2:{letter}{end_row}"
        dv.add(rng)
        ws.add_data_validation(dv)
        green = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
        red = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{STATUS_OK}"'], fill=green))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{STATUS_FAIL}"'], fill=red))
        if ws.auto_filter.ref:
            ws.auto_filter.ref = f"A1:{letter}{max_row}"
        if not self._save():
            sys.exit("เขียนไฟล์ Excel ไม่ได้: ปิดไฟล์นี้ใน Excel ก่อนแล้วรันใหม่")
        print(f"เพิ่มคอลัมน์ '{COL['rstatus']}' (คอลัมน์ {letter}) พร้อม dropdown ให้แล้ว")

    def get(self, row, key):
        if key not in self.idx:
            return ""
        v = self.ws.cell(row, self.idx[key]).value
        return "" if v is None else str(v).strip()

    def set(self, row, key, value):
        self.ws.cell(row, self.idx[key]).value = value
        if not self._save():     # เซฟทุกแถว กันข้อมูลหาย
            print(f"   !!! เขียน Excel ไม่ได้ (เปิดไฟล์ค้างอยู่?) จดไว้เอง: แถว {row} {COL[key]} = {value}")

    def rows(self):
        return range(2, self.ws.max_row + 1)
