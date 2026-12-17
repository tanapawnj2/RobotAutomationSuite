"""ตรวจและซ่อม cache ของ win32com (gen_py) ที่ไฟล์หลักหายหรือเขียนไม่ครบ

อาการ: gencache.EnsureDispatch(...) ขึ้น
    AttributeError: module 'win32com.gen_py.<GUID>x0x1x0' has no attribute 'CLSIDToClassMap'

สาเหตุที่เจอ: โฟลเดอร์ของ typelib ใน gen_py ยังมีไฟล์ interface (IRobotCase.py ...)
แต่ __init__.py หาย/ไม่ครบ (โดนลบค้างครึ่งทาง หรือโปรเซสถูกฆ่าตอนกำลังสร้าง)
Python จึง import เป็น package เปล่าๆ ที่ไม่มี CLSIDToClassMap

ต้องซ่อม "ก่อน" import ครั้งแรกในโปรเซสเท่านั้น: ถ้า package เสียถูก import เข้า
sys.modules ไปแล้ว การลบโฟลเดอร์แล้วลองใหม่ในโปรเซสเดิมจะยังเจอตัวเสียตัวเดิม
จึงลบเฉพาะโฟลเดอร์ที่เสียจริง (ไม่ลบทั้ง gen_py) แล้วให้ gencache สร้างใหม่ตอนใช้งานครั้งถัดไป
"""
import importlib
import os
import shutil
import sys


def _gen_path():
    try:
        import win32com
        return getattr(win32com, "__gen_path__", None)
    except Exception:
        return None


def _is_broken(pkg_dir):
    init = os.path.join(pkg_dir, "__init__.py")
    if not os.path.isfile(init):
        return True
    try:
        with open(init, "r", encoding="utf-8", errors="replace") as f:
            text = f.read()
    except OSError:
        return True
    return "CLSIDToClassMap" not in text or "MinorVersion" not in text


def repair():
    """คืน list ชื่อโฟลเดอร์ typelib ที่ซ่อม (ลบ) ไปแล้ว -- ว่างถ้าปกติดี"""
    gen = _gen_path()
    if not gen or not os.path.isdir(gen):
        return []
    fixed = []
    for name in os.listdir(gen):
        pkg = os.path.join(gen, name)
        # โฟลเดอร์ typelib ตั้งชื่อ <GUID>x<lcid>x<major>x<minor>
        if not os.path.isdir(pkg) or "x" not in name or not name[:1].isalnum():
            continue
        if not _is_broken(pkg):
            continue
        try:
            shutil.rmtree(pkg)
            fixed.append(name)
        except OSError as e:
            print(f"[gencache_repair] ลบ {name} ไม่สำเร็จ: {e}", file=sys.stderr)
    return fixed


def _purge_loaded_modules():
    """ถอด package เสียที่ถูก import ค้างใน sys.modules ออก (คงตัว win32com.gen_py เอาไว้)
    และล้าง dict ภายในของ gencache เพื่อให้ import/สร้างใหม่ได้จริงในโปรเซสเดิม"""
    for name in list(sys.modules):
        if name.startswith("win32com.gen_py."):
            del sys.modules[name]
    try:
        from win32com.client import gencache
        for attr in ("clsidToTypelib", "versionRedirectMap"):
            d = getattr(gencache, attr, None)
            if isinstance(d, dict):
                d.clear()
        if hasattr(gencache, "_LoadDicts"):
            gencache._LoadDicts()
    except Exception:
        pass
    importlib.invalidate_caches()


def keep_robot_open(app) -> None:
    """Mark Robot as the user's (UserControl) so it does not try to close -- and ask
    'save changes?' -- when this script releases its last reference."""
    try:
        if not app.UserControl:
            app.UserControl = True
        if not app.Interactive:
            app.Interactive = 1
    except Exception:
        pass


def ensure_dispatch(prog_id="Robot.Application"):
    """gencache.EnsureDispatch ที่กู้ตัวเองได้ -- ใช้แทนโค้ด "ลบ gen_py ทั้งโฟลเดอร์แล้วลองใหม่"
    1) ซ่อมโฟลเดอร์ที่เสียก่อนเริ่ม  2) ถ้ายังพัง (AttributeError ของ cache) ถอด module ที่ค้างอยู่
    ซ่อมซ้ำ แล้วลองอีกครั้งในโปรเซสเดิม  ข้อผิดพลาดอื่น (เช่น Robot ไม่ได้เปิด) ส่งต่อตามปกติ"""
    from win32com.client import gencache
    repair()
    try:
        app = gencache.EnsureDispatch(prog_id)
    except AttributeError:
        _purge_loaded_modules()
        repair()
        app = gencache.EnsureDispatch(prog_id)
    if prog_id.lower().startswith("robot.application"):
        keep_robot_open(app)
    return app


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    done = repair()
    if done:
        print("ซ่อม cache ของ win32com แล้ว: " + ", ".join(done))
