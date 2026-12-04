"""
D365 Case Bot  (Python + Playwright)  -- New Case / Resolve Case จากไฟล์ Excel

สร้างจากการวิเคราะห์ recordings ของ session จริง (selector ทั้งหมดมาจาก data-id ที่อัดไว้)

วิธีใช้ (ปิด d365_recorder.py และปิดไฟล์ใน Excel ก่อน เพราะใช้ browser_profile/ และไฟล์เดียวกัน):

  # ทดลองกรอกฟอร์มแถวแรกโดยไม่บันทึก
  python main.py new --xlsx data\\data-xsecure.xlsx --dry-run

  # สร้างเคสจริง: ค่าเริ่มต้นทำ 1 แถว ถามยืนยันก่อน Save
  python main.py new --xlsx data\\data-xsecure.xlsx
  # หลายเคสต่อเนื่อง (0 = ทุกแถว) ไม่ถามยืนยัน ถ้าเคสไหนพลาดจะข้ามไปเคสถัดไป
  python main.py new --xlsx data\\data-xsecure.xlsx --limit 0 --yes

  # Resolve จาก Excel (แถวที่มี Record Case ID + Resolution และยังไม่ "Resolve complete")
  python main.py resolve --xlsx data\\data-xsecure.xlsx --limit 0 --yes
  # หรือเคสเดียว
  python main.py resolve --case CAS-07898-DCAQP --type Resolved --text "ดำเนินการเรียบร้อย"

คอลัมน์ "Resolve Status" ใน Excel (มี dropdown)
  Resolve complete = Resolve สำเร็จ (หรือเคสนั้น Resolved อยู่แล้ว)
  Can't Resolve    = Resolve ไม่สำเร็จ รันซ้ำได้ สคริปต์จะลองแถวนี้ใหม่
ถ้าไฟล์ยังไม่มีคอลัมน์นี้ สคริปต์จะเพิ่มให้เองตอนเริ่มรัน

หมายเหตุ: ระบบจริงเป็น PROD ค่าเริ่มต้นจึงจำกัด 1 แถวต่อครั้งและถามยืนยันก่อนบันทึก/Resolve
"""

from tasks.common import *
from tasks.create import CLICK_AUDIT_JS, log_new_result, new_case
from tasks.resolve import log_result, resolve_with_retry

# ---------------- main ----------------
_menu_mode = False
_next_menu_command = None
_menu_xlsx = None


def select_command():
    """คืน 'new' | 'resolve' (2.1 กดผ่านหน้าจอ) | 'resolve_api' (2.2 API) | None (ออก)"""
    print("\nเลือกการทำงาน")
    print("1. new case")
    print("2. resolve case")
    print("   2.1 Resolve (กดผ่านหน้าจอ)")
    print("   2.2 Resolve API")
    print("0. ออกจากโปรแกรม")
    while True:
        choice = input("เลือกเมนูดังกล่าว: ").strip()
        if choice == "1":
            return "new"
        if choice == "2.1":
            return "resolve"
        if choice == "2.2":
            return "resolve_api"
        if choice == "2":
            while True:
                sub = input("เลือกวิธี Resolve  1 = กดผ่านหน้าจอ (2.1)  2 = API (2.2): ").strip()
                if sub in ("1", "2.1"):
                    return "resolve"
                if sub in ("2", "2.2"):
                    return "resolve_api"
                print("กรุณาเลือก 1 หรือ 2")
        if choice == "0":
            return None
        print("กรุณาเลือกตัวเลือก")


def apply_menu_choice(args, choice):
    """แปลงตัวเลือกจากเมนูเป็น args.cmd และ args.api"""
    if choice == "resolve_api":
        args.cmd, args.api = "resolve", True
    elif choice == "resolve":
        args.cmd, args.api = "resolve", False
    else:
        args.cmd = choice


def wait_for_exit():
    """รอจนกว่าผู้ใช้จะกด q ก่อนออกจากโปรแกรม"""
    while True:
        choice = input("\nกด q แล้ว Enter เพื่อออกจากโปรแกรม: ").strip().lower()
        if choice == "q":
            return
        print("กรุณากด q เพื่อออกจากโปรแกรม")


def main():
    global _menu_mode, _next_menu_command, _menu_xlsx

    ap = argparse.ArgumentParser(description="D365 Case Bot")
    ap.add_argument("cmd", nargs="?", choices=["new", "resolve"],
                    help="คำสั่งที่ต้องการทำ ถ้าไม่ระบุจะแสดงเมนู")
    ap.add_argument("--xlsx")
    ap.add_argument("--case")
    ap.add_argument("--type", default="Resolved")
    ap.add_argument("--text")
    ap.add_argument("--limit", type=int, default=0,
                    help="จำนวนแถวสูงสุดที่ลอง (0 = ทุกแถว) ค่าเริ่มต้นทำทุกแถว")
    ap.add_argument("--row", type=int, help="ทำเฉพาะแถวนี้")
    ap.add_argument("--dry-run", action="store_true", help="กรอกแต่ไม่บันทึก")
    ap.add_argument("--yes", action="store_true", help="ใช้ต่อเนื่องเพื่อความเข้ากันได้ (ค่าเริ่มต้นไม่ถามอยู่แล้ว)")
    ap.add_argument("--api", action="store_true",
                    help="Resolve ผ่าน API (CloseIncident) แทนการคลิกหน้าเว็บ ใช้ --dry-run ดูค่าก่อนได้")
    ap.add_argument("--ask", action="store_true", help="ถามยืนยันก่อนบันทึกหรือ Resolve")
    args = ap.parse_args()
    args.yes = not args.ask

    if _next_menu_command is not None:
        apply_menu_choice(args, _next_menu_command)
        _next_menu_command = None
        args.xlsx = _menu_xlsx
    elif args.cmd is None:
        _menu_mode = True
        choice = select_command()
        if choice is None:
            return
        apply_menu_choice(args, choice)
        if not args.xlsx:
            args.xlsx = select_xlsx()
        _menu_xlsx = args.xlsx

    if args.cmd == "resolve" and not (args.xlsx or (args.case and args.text)):
        sys.exit("resolve ต้องมี --xlsx หรือ --case ... --text ...")
    if args.cmd in ("new", "resolve") and not (args.case and args.text):
        args.xlsx = resolve_xlsx(args.xlsx)

    sh = Sheet(args.xlsx) if args.xlsx else None
    results = []          # (แถว, ผล, เหตุผล)

    def on_dialog(d):     # ตอนข้ามเคสที่พลาด ยอมทิ้งฟอร์มที่ค้างโดยไม่บันทึก
        try:
            d.accept() if d.type == "beforeunload" else d.dismiss()
        except Exception:
            pass

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, no_viewport=True, args=["--start-maximized"])
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.set_default_timeout(20000)
        page.add_init_script(CLICK_AUDIT_JS)       # จดคลิกบนหน้าเว็บ ไว้ดูว่าใครกดลบช่องไหน
        page.on("dialog", on_dialog)
        try:
            ensure_login(page)

            if args.cmd == "resolve" and args.case:
                outcome, why = resolve_with_retry(page, args.case, args.type, args.text, args)
                log_result(args.case, outcome, why)
                results.append((0, outcome, why))
            else:
                attempted = 0
                for r in ([args.row] if args.row else sh.rows()):
                    if args.limit and attempted >= args.limit:
                        break

                    if args.cmd == "new":
                        if not (sh.get(r, "title") and not sh.get(r, "case_id")):
                            continue
                        attempted += 1
                        try:
                            outcome, why = new_case(page, sh, r, args), ""
                        except KeyboardInterrupt:
                            raise
                        except Exception as e:
                            outcome, why = "failed", short_err(e)
                            print(f"   ไม่สำเร็จ: {why}  -> ข้ามไปเคสถัดไป")
                            recover(page)
                        results.append((r, outcome, why))
                        if args.dry_run:
                            break

                    else:  # resolve จาก Excel
                        no, res = sh.get(r, "case_id"), sh.get(r, "resolution")
                        if not (no and res) or sh.get(r, "rstatus") == STATUS_OK:
                            continue
                        if not valid_case_no(no):
                            print(f"\n[แถว {r}] ข้าม: Record Case ID '{no}' ไม่ใช่เลขเคส")
                            results.append((r, "skipped", f"Record Case ID '{no}' ไม่ใช่เลขเคส"))
                            continue
                        attempted += 1
                        rtype = sh.get(r, "rtype") or "Resolved"
                        outcome, why = resolve_with_retry(page, no, rtype, res, args)
                        if not args.dry_run:
                            log_result(no, outcome, why)
                        if args.dry_run:
                            print(f"   dry-run: ผล = {outcome} {why}  (ไม่เขียนลง Excel)")
                        elif outcome == "done":
                            sh.set(r, "rstatus", STATUS_OK)
                        elif outcome == "failed":
                            sh.set(r, "rstatus", STATUS_FAIL)
                            print(f"   ไม่สำเร็จ: {why}  -> ทำเครื่องหมาย '{STATUS_FAIL}' แล้วข้ามไปเคสถัดไป")
                        results.append((r, outcome, why))
                        if args.dry_run:
                            break
        finally:
            ctx.close()

    ok = [x for x in results if x[1] == "done"]
    bad = [x for x in results if x[1] == "failed"]
    skip = [x for x in results if x[1] == "skipped"]
    print("\n=== สรุป ===")
    print(f"สำเร็จ {len(ok)} | ไม่สำเร็จ {len(bad)} | ข้าม {len(skip)}")
    for r, _, why in bad:
        print(f"  ไม่สำเร็จ แถว {r}: {why}")
    if not results and sh is not None:
        print("ไม่มีแถวที่ต้องทำ: new = ต้องมี Case Title และเว้น Record Case ID ว่าง | "
              f"resolve = ต้องมี Record Case ID และ Resolution และสถานะยังไม่ใช่ '{STATUS_OK}'")
    if _menu_mode:
        print()
        _next_menu_command = select_command()
        if _next_menu_command is not None:
            main()


if __name__ == "__main__":
    main()