"""Close/resolve case workflow."""
from tasks.common import *

# ---------------- Resolve ----------------
def _case_guid_once(page, ticket):
    return page.evaluate(
        """async (t) => {
            const q = `/api/data/v9.0/incidents?$select=incidentid&$filter=ticketnumber eq '${t}'`;
            const r = await fetch(q, {headers: {'Accept': 'application/json'}});
            if (!r.ok) return null;
            const j = await r.json();
            return j.value && j.value[0] ? j.value[0].incidentid : null;
        }""",
        ticket,
    )


def case_guid(page, ticket):
    """หา GUID ของเคส (ลอง 3 รอบ เพราะ API อ่านพลาดเป็นครั้งคราวได้)"""
    for i in range(3):
        try:
            g = _case_guid_once(page, ticket)
        except Exception:
            g = None
        if g:
            return g
        page.wait_for_timeout(2000)
    return None


def case_state(page, guid):
    """statecode ของเคส: 0=Active, 1=Resolved, 2=Cancelled (อ่านอย่างเดียว)"""
    return page.evaluate(
        """async (id) => {
            const q = `/api/data/v9.0/incidents(${id})?$select=statecode`;
            const r = await fetch(q, {headers: {'Accept': 'application/json'}});
            if (!r.ok) return null;
            const j = await r.json();
            return j.statecode;
        }""",
        guid,
    )


RESOLVE_SELECTORS = [
    f'[data-id="{RESOLVE_BTN}"]',
    '[data-id^="incident|NoRelationship|Form|"][data-id$=".Resolve"]',
]


def wait_not_processing(page, secs=60):
    """รอให้ overlay 'Processing...' ของ D365 หาย (ระหว่างนั้นหน้าจอถูกบัง กดอะไรไม่ได้)"""
    pat = re.compile(r"^\s*Processing\.\.\.\s*$", re.I)
    announced = False
    for _ in range(int(secs)):
        try:
            loc = page.get_by_text(pat)
            if loc.count() == 0 or not loc.first.is_visible():
                return True
        except Exception:
            return True
        if not announced:
            print("   รอระบบประมวลผล (Processing...)")
            announced = True
        page.wait_for_timeout(1000)
    return False


def wait_form_ready(page):
    """รอ command bar โหลด (ปุ่ม Save ขึ้น) แล้วเคลียร์ dialog เช่น Active Memo ที่มักโผล่หลังโหลดเสร็จ"""
    try:
        vis(page, SAVE_BTN).wait_for(timeout=45000)
    except Exception:
        pass
    page.wait_for_timeout(1500)
    wait_not_processing(page, 45)
    clear_dialogs(page, rounds=4)


def _visible_resolve_button(page):
    for sel in RESOLVE_SELECTORS:
        loc = page.locator(sel + ":visible")
        if loc.count():
            return loc.first
    by_name = page.get_by_role("button", name=re.compile(r"^Resolve Case"))
    if by_name.count():
        return by_name.first
    return None


def find_resolve_button(page, timeout=30):
    """หาปุ่ม Resolve Case หลายวิธี: data-id -> ชื่อปุ่ม -> เปิดเมนู ⋮ (More commands)"""
    end = time.time() + timeout
    while time.time() < end:
        b = _visible_resolve_button(page)
        if b is not None:
            return b
        page.wait_for_timeout(1000)
    try:
        page.locator('button[aria-label^="More commands"]:visible').first.click(timeout=3000)
        page.wait_for_timeout(800)
        b = _visible_resolve_button(page)
        if b is not None:
            print("   พบปุ่ม Resolve Case ในเมนู ⋮")
            return b
        page.keyboard.press("Escape")
    except Exception:
        pass
    return None


def wait_resolve_dialog(page, timeout=30):
    """คืน None เมื่อหน้าต่าง Resolve ขึ้นแล้ว หรือข้อความสาเหตุ ถ้าระบบไม่ยอมเปิด (เช่น activity ยังไม่ปิด)"""
    end = time.time() + timeout
    while time.time() < end:
        if page.locator(f'[data-id="{RTYPE_SELECT}"]:visible').count():
            return None
        clear_dialogs(page, rounds=1)
        if page.locator(f'[data-id="{RTYPE_SELECT}"]:visible').count():
            return None
    msgs = [m for m in DIALOG_LOG if m and "Ignore and save" not in m]
    left = dialog_text(page)
    if left:
        msgs.append(left)
    return "ระบบไม่เปิดหน้าต่าง Resolve: " + (" | ".join(msgs)[:250] if msgs else "ไม่มีข้อความจากระบบ")


def dump_resolve_debug(page, ticket, extra=""):
    """เซฟภาพ + รายการปุ่มบน command bar ตอน Resolve พลาด เพื่อดูสาเหตุจริง"""
    try:
        page.screenshot(path=str(result_path("resolve_fail", f"resolve_fail_{ticket}.png")))
        items = page.evaluate(
            r"""() => Array.from(document.querySelectorAll('[data-id^="incident|NoRelationship|Form|"]'))
                .filter(e => e.offsetParent !== null)
                .map(e => e.getAttribute('data-id') + ' | ' +
                          (e.getAttribute('aria-label') || e.innerText || '').replace(/\s+/g, ' ').slice(0, 80))"""
        )
        body = "\n".join(items) + f"\n\nURL: {page.url}\nDialogs: " + " || ".join(DIALOG_LOG) + (f"\n\nสาเหตุ: {extra}" if extra else "")
        result_path("resolve_fail", f"resolve_fail_{ticket}.txt").write_text(body, encoding="utf-8")
        print(f"   เซฟรายละเอียดไว้ที่ {RESULTS_DIR / 'resolve_fail'} (resolve_fail_{ticket}.png / .txt)")
    except Exception as e:
        print(f"   (เซฟรายละเอียดไม่สำเร็จ: {short_err(e)})")


def wait_enabled(page, btn, secs, stable=2):
    """รอให้ปุ่มกดได้ (ไม่เทา) ต่อเนื่อง `stable` ครั้ง สูงสุด secs วินาที"""
    ok = 0
    for _ in range(int(secs)):
        try:
            ok = ok + 1 if btn.is_enabled(timeout=1500) else 0
        except Exception:
            ok = 0
        if ok >= stable:
            return True
        page.wait_for_timeout(1000)
    return False


def form_is_dirty(page):
    """ฟอร์มมีค่าที่ยังไม่ Save หรือไม่ (ผ่าน Xrm และ/หรือหัวฟอร์มที่ขึ้น '- Unsaved')"""
    dirty = False
    try:
        v = page.evaluate("() => { try { return Xrm.Page.data.entity.getIsDirty(); } catch (e) { return null; } }")
        dirty = bool(v)
    except Exception:
        pass
    if not dirty:
        try:
            dirty = page.locator(':text-matches("Unsaved", "i"):visible').count() > 0
        except Exception:
            pass
    return dirty


def save_form(page, timeout=40):
    """กด Save แล้วรอจนฟอร์มไม่ Unsaved (เคลียร์ dialog เคสซ้ำ/Unsaved changes ระหว่างทาง) คืน True เมื่อ Saved"""
    vis(page, SAVE_BTN).click(timeout=10000)
    for _ in range(int(timeout // 2)):
        clear_dialogs(page, rounds=1)
        page.wait_for_timeout(1000)
        if not form_is_dirty(page):
            page.wait_for_timeout(1500)           # รอให้ command bar อัปเดตหลัง Saved
            wait_not_processing(page, 45)
            return True
    return False


def ensure_resolve_enabled(page, btn, allow_save=True):
    """ปุ่ม Resolve Case เทา = ฟอร์ม Unsaved/โหลดไม่เสร็จ: รอ -> Save -> รีโหลด แล้วเช็กอีกครั้ง"""
    if wait_enabled(page, btn, 10):
        return btn
    if not allow_save:
        return None
    print("   ปุ่ม Resolve Case ยังเทา (ฟอร์มอาจ Unsaved) -> กด Save ก่อน")
    vis(page, SAVE_BTN).click()
    clear_dialogs(page, rounds=6)             # Ignore and save / Save and continue
    if wait_enabled(page, btn, 20):
        return btn
    print("   ยังเทาอยู่ -> รีโหลดหน้าแล้วลองใหม่")
    page.reload()
    vis(page, TITLE).wait_for(timeout=60000)
    wait_form_ready(page)
    btn = find_resolve_button(page)
    if btn is not None and wait_enabled(page, btn, 20):
        return btn
    return None


def error_texts(page):
    """ข้อความ error/แจ้งเตือนที่ระบบแสดง (dialog ที่เคยกดผ่าน + alert ที่ค้างอยู่)"""
    out = list(DIALOG_LOG)
    try:
        out += [" ".join(t.split())[:200] for t in
                page.locator('[role="alert"]:visible, [role="alertdialog"]:visible').all_inner_texts()]
    except Exception:
        pass
    return [t for t in dict.fromkeys(out) if t]


def open_activities(page, guid):
    """activity ที่ยังเปิดอยู่ของเคส (อ่านอย่างเดียว) ใช้บอกสาเหตุเมื่อ Resolve ไม่ผ่าน"""
    try:
        return page.evaluate(
            r"""async (id) => {
                const q = `/api/data/v9.0/activitypointers?$select=subject,activitytypecode` +
                          `&$filter=_regardingobjectid_value eq ${id} and statecode eq 0&$top=10`;
                const r = await fetch(q, {headers: {'Accept': 'application/json'}});
                if (!r.ok) return null;
                const j = await r.json();
                return (j.value || []).map(a => `${a.activitytypecode}: ${(a.subject || '').slice(0, 50)}`);
            }""",
            guid,
        )
    except Exception:
        return None


def wait_resolved(page, guid, secs=120):
    """Resolve ใน D365 ใช้เวลาประมวลผลหลายวินาที (ขึ้น 'Processing...') จึงถามสถานะซ้ำจนเป็น Resolved หรือหมดเวลา"""
    state, none_count = None, 0
    for i in range(int(secs // 2)):
        page.wait_for_timeout(2000)
        state = case_state(page, guid)
        if state == 1:
            return 1
        if state not in (0, None):
            return state                      # เช่น 2 = Cancelled
        none_count = none_count + 1 if state is None else 0
        if none_count >= 3:
            return None                       # อ่านสถานะจาก API ไม่ได้
        if i == 0:
            print("   รอระบบประมวลผล Resolve...")
    return state


def fail_with_diagnostics(page, ticket, guid, headline):
    """Resolve ไม่ผ่าน: รวมข้อความจากระบบ + activity ที่ยังเปิด เป็นเหตุผล แล้วเซฟภาพ/ไฟล์ไว้"""
    msgs = error_texts(page)
    acts = open_activities(page, guid)
    reason = headline
    if msgs:
        reason += " | ข้อความจากระบบ: " + " / ".join(msgs)[:250]
    if acts:
        reason += f" | มี activity ที่ยังเปิด {len(acts)} รายการ: " + "; ".join(acts)[:150]
    dump_resolve_debug(page, ticket, reason)
    return "failed", reason


def open_case(page, ticket, guid):
    """เปิดเคสแบบที่คนทำ: ค้นหาเลขเคสในหน้ารายการแล้วคลิกเปิด ถ้าไม่สำเร็จค่อยถอยไปใช้ลิงก์ GUID
    คืน 'list' หรือ 'guid' (บอกว่าใช้ทางไหนเปิด)"""
    if OPEN_CASE_FROM_LIST:
        try:
            page.goto(LIST_URL)
            page.locator(f'[data-id="{NEW_CASE_BTN}"]').first.wait_for(timeout=60000)
            clear_dialogs(page, rounds=2)
            box = page.locator('input[placeholder*="Filter by keyword" i], '
                               'input[aria-label*="Filter by keyword" i]').first
            box.wait_for(timeout=15000)
            box.click()
            box.fill(ticket)
            box.press("Enter")
            row = page.locator('[role="row"]', has_text=ticket).first
            row.wait_for(timeout=20000)
            links = row.locator('a, [role="link"]')
            (links.first if links.count() else row.locator('[role="gridcell"]', has_text=ticket).first).click()
            page.wait_for_url(re.compile(re.escape(guid), re.I), timeout=20000)   # ยืนยันว่าเปิดถูกเคส
            vis(page, TITLE).wait_for(timeout=60000)
            print("   เปิดเคสจากรายการ")
            return "list"
        except Exception as e:
            print(f"   (เปิดจากรายการไม่ได้: {short_err(e)} -> ใช้ลิงก์ GUID แทน)")
    page.goto(RECORD_URL + guid)
    vis(page, TITLE).wait_for(timeout=60000)
    return "guid"


def resolve_case(page, ticket, rtype, text, args):
    """คืน ('done'|'failed'|'skipped', เหตุผล)  ถ้ามี exception ผู้เรียกจะนับเป็น failed"""
    print(f"\n[Resolve] {ticket}")
    if not valid_case_no(ticket):
        return "failed", "รูปแบบเลขเคสไม่ถูกต้อง"
    if BASE.split("//", 1)[1] not in page.url:        # หน้าเบราว์เซอร์ต้องอยู่ใน D365 ก่อนอ่าน API
        ensure_login(page)
    guid = case_guid(page, ticket)            # อ่านอย่างเดียว ผ่าน session ของหน้าเว็บเอง
    if not guid:
        return "failed", "ไม่พบเคสนี้ (หรืออ่าน API ไม่ได้)"
    st = case_state(page, guid)
    if st == 1:
        print("   เคสนี้ Resolved อยู่แล้ว")
        return "done", "Resolved อยู่แล้ว"
    if st == 2:
        return "failed", "เคสถูก Cancel ไปแล้ว"

    open_case(page, ticket, guid)             # เปิดจากรายการ (สำรอง: ลิงก์ GUID)
    wait_form_ready(page)                     # รอ command bar + เคลียร์ Active Memo

    btn = None
    for attempt in range(2):
        btn = find_resolve_button(page)
        if btn is not None:
            break
        if attempt == 0:
            print("   ยังไม่เห็นปุ่ม Resolve Case ลองรีโหลดหน้าอีกรอบ...")
            page.reload()
            vis(page, TITLE).wait_for(timeout=60000)
            wait_form_ready(page)
    if btn is None:
        dump_resolve_debug(page, ticket)
        return "failed", f"ไม่พบปุ่ม Resolve Case (ดูใน {RESULTS_DIR / 'resolve_fail'})"

    if not args.dry_run and not confirm(f"   Resolve {ticket} ด้วย [{rtype}] '{text[:40]}'?", args.yes):
        print("   ข้าม")
        return "skipped", ""

    # ฟอร์ม Unsaved (กฎ/สคริปต์ในฟอร์มแก้ค่าตอนโหลด) ทำให้ Resolve ไม่ทำงาน: Save ก่อนเสมอ
    if form_is_dirty(page):
        if args.dry_run:
            print("   dry-run: ฟอร์ม Unsaved (ตอนรันจริงจะกด Save ก่อน Resolve)")
        else:
            print("   ฟอร์ม Unsaved -> กด Save ก่อน Resolve")
            if not save_form(page):
                print("   ! Save แล้วฟอร์มยังเป็น Unsaved จะลองกด Resolve ต่อ")
            nb = find_resolve_button(page)
            if nb is not None:
                btn = nb

    btn = ensure_resolve_enabled(page, btn, allow_save=not args.dry_run)
    if btn is None:
        if args.dry_run:
            print("   dry-run: ปุ่ม Resolve Case เทา (ไม่ได้กด Save ให้)")
            return "skipped", ""
        return fail_with_diagnostics(page, ticket, guid, "ปุ่ม Resolve Case เทา (กดไม่ได้) แม้ Save/รีโหลดแล้ว")

    DIALOG_LOG.clear()
    reason = None
    for attempt in range(2):
        clicked = False
        wait_not_processing(page, 30)         # ถ้า overlay Processing... บังอยู่ รอให้หายก่อน
        for _ in range(2):                    # ถ้ามี dialog (เช่น Active Memo) โผล่มาบัง ให้เคลียร์แล้วกดใหม่
            try:
                btn.click(timeout=8000)
                clicked = True
                break
            except Exception:
                clear_dialogs(page, rounds=3)
        if clicked:
            reason = wait_resolve_dialog(page, timeout=20)   # Ignore and save -> หน้าต่าง Resolve
        else:
            reason = "กดปุ่ม Resolve Case ไม่ได้ (ปุ่มเทาหรือมีหน้าต่างบังอยู่)"
        if reason is None:
            break
        if attempt == 0 and not args.dry_run and form_is_dirty(page):   # dry-run ห้าม Save
            print("   หน้าต่าง Resolve ไม่เปิด และฟอร์ม Unsaved -> Save แล้วกดใหม่")
            save_form(page)
            nb = find_resolve_button(page)
            if nb is not None:
                btn = nb
                continue
        break
    if reason and args.dry_run and form_is_dirty(page):
        print("   dry-run: หน้าต่าง Resolve ไม่เปิดเพราะฟอร์ม Unsaved (ตอนรันจริงจะกด Save ก่อน)")
        return "skipped", ""
    if reason:
        return fail_with_diagnostics(page, ticket, guid, reason)
    set_option(page, RTYPE_SELECT, rtype)
    set_text(page, RESOLUTION_INPUT, text)
    page.screenshot(path=str(result_path("resolve", f"resolve_{ticket}.png")))
    if args.dry_run:
        input("   dry-run: กรอกครบแล้ว (ยังไม่กด Resolve) กด Enter เพื่อจบ...")
        return "skipped", ""

    DIALOG_LOG.clear()
    vis(page, RESOLVE_OK).click()
    clear_dialogs(page, rounds=3)
    try:
        page.locator(f'[data-id="{RESOLVE_OK}"]:visible').first.wait_for(state="hidden", timeout=30000)
    except Exception:
        return fail_with_diagnostics(page, ticket, guid, "กด Resolve แล้วแต่หน้าต่างไม่ปิด (ระบบน่าจะปฏิเสธ)")
    state = wait_resolved(page, guid)
    if state == 1:
        print("   Resolve แล้ว (ยืนยันจากระบบ: สถานะ Resolved)")
        wait_not_processing(page, 30)         # ให้ระบบเสร็จจริงก่อนไปเคสถัดไป
        return "done", ""
    if state is None:
        print("   กด Resolve แล้ว แต่อ่านสถานะจากระบบไม่ได้ ตรวจในหน้าเว็บอีกครั้ง")
        return "done", "ยืนยันสถานะจากระบบไม่ได้"
    return fail_with_diagnostics(page, ticket, guid, f"กด Resolve แล้วรอ 120 วินาที แต่ระบบยังรายงาน statecode={state} (ไม่ใช่ Resolved) รอบถัดไปจะเช็กสถานะซ้ำ")


# ---------------- Resolve ผ่าน API (ทางเลือก: ใช้ด้วย --api) ----------------
# เรียก action CloseIncident ของ Dataverse (ตัวเดียวกับที่ปุ่ม Resolve Case ในหน้าเว็บเรียก) ผ่าน session ของหน้าเว็บเอง
# ไม่ต้องคลิกปุ่ม จึงไม่ติดปัญหาฟอร์ม Unsaved / Processing... / ปุ่มเทา และได้ข้อความ error จริงจากเซิร์ฟเวอร์
# ข้อจำกัด: ข้ามกฎ/สคริปต์ฝั่งหน้าฟอร์ม (กฎฝั่งเซิร์ฟเวอร์ เช่น activity ที่ยังไม่ปิด ยังทำงานตามปกติ)
SUBJECT_MAX = 200          # ความยาวสูงสุดของ subject ใน incidentresolution

STATUS_OPTIONS_JS = r"""async () => {
    const q = `${location.origin}/api/data/v9.2/EntityDefinitions(LogicalName='incident')` +
              `/Attributes(LogicalName='statuscode')/Microsoft.Dynamics.CRM.StatusAttributeMetadata` +
              `?$select=LogicalName&$expand=OptionSet($select=Options)`;
    const r = await fetch(q, {headers: {'Accept': 'application/json', 'OData-MaxVersion': '4.0', 'OData-Version': '4.0'},
                              credentials: 'include'});
    if (!r.ok) return {error: 'HTTP ' + r.status};
    const j = await r.json();
    const opts = (j.OptionSet && j.OptionSet.Options) || [];
    return {options: opts.map(o => ({
        value: o.Value, state: o.State,
        label: (o.Label && o.Label.UserLocalizedLabel && o.Label.UserLocalizedLabel.Label) || ''}))};
}"""

CLOSE_JS = r"""async ([guid, status, subject]) => {
    const body = {
        IncidentResolution: {
            "@odata.type": "Microsoft.Dynamics.CRM.incidentresolution",
            "incidentid@odata.bind": `/incidents(${guid})`,
            subject: subject
        },
        Status: status
    };
    const r = await fetch(`${location.origin}/api/data/v9.2/CloseIncident`, {
        method: 'POST',
        headers: {'Accept': 'application/json', 'Content-Type': 'application/json; charset=utf-8',
                  'OData-MaxVersion': '4.0', 'OData-Version': '4.0'},
        credentials: 'include',
        body: JSON.stringify(body)
    });
    let msg = '';
    if (!r.ok) {
        try { const j = await r.json(); msg = (j.error && j.error.message) || JSON.stringify(j); }
        catch (e) { try { msg = await r.text(); } catch (e2) { msg = ''; } }
    }
    return {ok: r.ok, status: r.status, message: msg};
}"""

_STATUS_CACHE = {}


def resolved_status_value(page, label):
    """แปลงชื่อ Resolution Type (เช่น 'Resolved') เป็นค่า statuscode ของสถานะ Resolved อ่านจาก metadata ของระบบ
    คืน (ค่า, None) หรือ (None, ข้อความ error)"""
    if "opts" not in _STATUS_CACHE:
        res = page.evaluate(STATUS_OPTIONS_JS)
        if not res or res.get("error"):
            return None, f"อ่านรายการ Resolution Type จากระบบไม่ได้ ({(res or {}).get('error', 'ไม่มีผลลัพธ์')})"
        _STATUS_CACHE["opts"] = res.get("options", [])
    resolved = [o for o in _STATUS_CACHE["opts"] if o.get("state") == 1]     # statecode 1 = Resolved
    want = " ".join((label or "").split()).casefold()
    for o in resolved:
        if " ".join((o.get("label") or "").split()).casefold() == want:
            return o["value"], None
    names = [o.get("label") for o in resolved]
    return None, f"ไม่พบ Resolution Type '{label}' ในระบบ ตัวเลือกที่มี: {names}"


def resolve_case_api(page, ticket, rtype, text, args):
    """คืน ('done'|'failed'|'skipped', เหตุผล)  ทำงานเหมือน resolve_case แต่ไม่คลิกหน้าเว็บ"""
    print(f"\n[Resolve/API] {ticket}")
    if not valid_case_no(ticket):
        return "failed", "รูปแบบเลขเคสไม่ถูกต้อง"
    if BASE.split("//", 1)[1] not in page.url:
        ensure_login(page)
    guid = case_guid(page, ticket)
    if not guid:
        return "failed", "ไม่พบเคสนี้ (หรืออ่าน API ไม่ได้)"
    st = case_state(page, guid)
    if st == 1:
        print("   เคสนี้ Resolved อยู่แล้ว")
        return "done", "Resolved อยู่แล้ว"
    if st == 2:
        return "failed", "เคสถูก Cancel ไปแล้ว"

    subject = (text or "").strip()
    if not subject:
        return "failed", "ช่อง Resolution ว่าง"
    if len(subject) > SUBJECT_MAX:
        return "failed", f"Resolution ยาว {len(subject)} ตัวอักษร เกิน {SUBJECT_MAX} (ระบบไม่รับ) ตัดให้สั้นลงใน Excel"
    value, err = resolved_status_value(page, rtype)
    if err:
        return "failed", err

    print(f"   Resolution Type '{rtype}' -> statuscode {value} | Resolution: {subject[:60]}")
    if args.dry_run:
        print("   dry-run: ยังไม่ส่งคำสั่ง Resolve (ตรวจค่าข้างบนว่าถูกต้อง)")
        return "skipped", ""
    if not confirm(f"   Resolve {ticket} ผ่าน API ด้วย [{rtype}] '{subject[:40]}'?", args.yes):
        print("   ข้าม")
        return "skipped", ""

    res = page.evaluate(CLOSE_JS, [guid, value, subject])
    if not res or not res.get("ok"):
        status = (res or {}).get("status")
        msg = " ".join(((res or {}).get("message") or "").split())[:300]
        return "failed", f"ระบบปฏิเสธ (HTTP {status}): {msg or 'ไม่มีข้อความ'}"
    state = wait_resolved(page, guid)
    if state == 1:
        print("   Resolve แล้ว (ยืนยันจากระบบ: สถานะ Resolved)")
        return "done", ""
    if state is None:
        print("   ส่งคำสั่งแล้ว แต่อ่านสถานะจากระบบไม่ได้ ตรวจในหน้าเว็บอีกครั้ง")
        return "done", "ยืนยันสถานะจากระบบไม่ได้"
    return "failed", f"ส่งคำสั่งแล้วแต่ระบบยังรายงาน statecode={state} (ไม่ใช่ Resolved)"


def log_result(ticket, outcome, why):
    """บันทึกผล Resolve ทุกเคสลง results/resolve_log.csv (ไว้ดูย้อนหลังว่าพลาดเพราะอะไร)"""
    try:
        f = result_path("", "resolve_log.csv")
        new = not f.exists()
        with open(f, "a", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            if new:
                w.writerow(["เวลา", "เลขเคส", "ผล", "เหตุผล"])
            w.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), ticket, outcome, why])
    except Exception as e:
        print(f"   (บันทึก log ไม่สำเร็จ: {short_err(e)})")


def resolve_with_retry(page, ticket, rtype, text, args, tries=2):
    """Resolve 1 เคส ถ้าพลาดจะโหลดหน้าใหม่แล้วลองอีก (รอบถัดไปเช็กสถานะก่อน
    ถ้าเคสถูก Resolve ไปแล้วจะนับเป็นสำเร็จ) dry-run และ skipped ไม่ลองซ้ำ"""
    outcome, why = "failed", ""
    for i in range(tries):
        try:
            fn = resolve_case_api if getattr(args, "api", False) else resolve_case
            outcome, why = fn(page, ticket, rtype, text, args)
        except KeyboardInterrupt:
            raise
        except Exception as e:
            outcome, why = "failed", short_err(e)
            if not getattr(args, "api", False):
                dump_resolve_debug(page, ticket, why)
        if outcome != "failed" or args.dry_run:
            return outcome, why
        print(f"   ไม่สำเร็จ ({why})")
        recover(page)                               # กลับหน้ารายการ เริ่มรอบใหม่จากหน้าสะอาด
        if i + 1 < tries:
            print(f"   ลองใหม่ครั้งที่ {i + 2}/{tries} ...")
    return outcome, why
