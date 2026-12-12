"""สร้างไฟล์สำหรับติดตั้งจากโฟลเดอร์ src/

    python3 build.py

ได้ผลลัพธ์:
  apps-script/Code.gs, apps-script/Index.html  → วางใน Google Apps Script (หลังบ้าน + หน้าเว็บสำรอง)
  docs/index.html                               → หน้าเว็บบน GitHub Pages (อ่านลิงก์หลังบ้านจาก docs/config.js)
"""
import json, pathlib

root = pathlib.Path(__file__).parent
src = root / "src"
defaults_js = json.dumps(json.loads((src / "defaults.json").read_text(encoding="utf-8")), ensure_ascii=False, indent=1)
emblem = (src / "emblem.b64").read_text().strip()

base = (src / "app.html").read_text(encoding="utf-8")
base = base.replace("/*__DEFAULTS__*/null", defaults_js).replace("__EMBLEM__", emblem)
gs = (src / "Code.gs").read_text(encoding="utf-8").replace("/*__DEFAULTS__*/null", defaults_js)

(root / "apps-script").mkdir(exist_ok=True)
(root / "docs").mkdir(exist_ok=True)
(root / "apps-script" / "Index.html").write_text(base.replace("<!--__CONFIG__-->", ""), encoding="utf-8")
# BOM: เปิดในเบราว์เซอร์/โปรแกรมแก้ข้อความแล้วเห็นภาษาไทยถูกต้อง
(root / "apps-script" / "Code.gs").write_text(gs, encoding="utf-8-sig")
(root / "docs" / "index.html").write_text(base.replace("<!--__CONFIG__-->", '<script src="config.js"></script>'), encoding="utf-8")
print("built apps-script/ and docs/index.html")
