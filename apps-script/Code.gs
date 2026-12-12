/**
 * ระบบปฏิทินการศึกษาและแผนปฏิบัติงาน — โรงเรียนวิเชียรชม
 * Google Apps Script (ฝั่งเซิร์ฟเวอร์) + Google Sheets เป็นฐานข้อมูล
 *
 * วิธีติดตั้ง (สรุป)
 * 1) สร้าง Google Sheets ใหม่ 1 ไฟล์ → เมนู ส่วนขยาย → Apps Script
 * 2) วางโค้ดไฟล์นี้ลงใน Code.gs และสร้างไฟล์ HTML ชื่อ Index แล้ววางโค้ดจาก Index.html
 * 3) เลือกฟังก์ชัน setupDatabase แล้วกด ▶ เรียกใช้ (อนุญาตสิทธิ์ครั้งแรก)
 * 4) ทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → เว็บแอป
 *      ดำเนินการในฐานะ: ฉัน   |   ผู้มีสิทธิ์เข้าถึง: ทุกคน
 * 5) เข้าสู่ระบบด้วย admin / admin1234 แล้วเปลี่ยนรหัสผ่านทันที
 *
 * ใช้หน้าเว็บบน GitHub Pages (หรือเว็บอื่น) แทนหน้าเว็บของ Apps Script ก็ได้:
 *   นำลิงก์เว็บแอป (ลงท้ายด้วย /exec) ไปใส่ใน docs/config.js → หน้าเว็บจะเรียก doPost ด้านล่าง
 *   ทดสอบว่า API ทำงานได้โดยเปิด  <ลิงก์เว็บแอป>?ping=1  ต้องเห็น {"ok":true,...}
 */

const APP_TITLE = 'ระบบปฏิทินการศึกษาและแผนปฏิบัติงาน โรงเรียนวิเชียรชม';
const TZ = 'Asia/Bangkok';
const SESSION_SECONDS = 6 * 60 * 60;
const DEFAULT_ADMIN = { username: 'admin', password: 'admin1234', name: 'ผู้ดูแลระบบ' };
const SHEET = { settings: 'Settings', holidays: 'Holidays', tasks: 'Tasks', users: 'Users' };
const HEAD = {
  Holidays: ['id', 'date', 'type', 'name', 'remark'],
  Tasks: ['id', 'ym', 'dept', 'dateText', 'detail', 'owner'],
  Users: ['id', 'username', 'name', 'role', 'status', 'salt', 'hash'],
};
const SETTING_KEYS = ['systemName', 'schoolName', 'areaName', 'address', 'director', 'academicYear',
  'term1Start', 'term1End', 'term2Start', 'term2End', 'targetDays',
  'deptAcademic', 'deptBudget', 'deptPersonnel', 'deptGeneral', 'deptOffice',
  'schoolCalSheetId', 'schoolCalUrl'];
const DEPTS = ['academic', 'budget', 'personnel', 'general', 'office'];
const HTYPES = ['holiday', 'special', 'makeup'];
const ROLES = ['admin', 'academic', 'viewer'];

const DEFAULTS = {
 "settings": {
  "systemName": "ระบบปฏิทินการศึกษาและแผนปฏิบัติงาน",
  "schoolName": "โรงเรียนวิเชียรชม",
  "areaName": "สำนักงานเขตพื้นที่การศึกษาประถมศึกษาสงขลา เขต 1",
  "address": "10 ถนนวิเชียรชม ตำบลบ่อยาง อำเภอเมืองสงขลา จังหวัดสงขลา 90000",
  "director": "นายไพฑูรย์ ทองมณี",
  "academicYear": "2569",
  "term1Start": "2026-05-18",
  "term1End": "2026-10-09",
  "term2Start": "2026-11-02",
  "term2End": "2027-03-31",
  "targetDays": 200,
  "deptAcademic": "กลุ่มบริหารงานวิชาการ",
  "deptBudget": "กลุ่มบริหารงานงบประมาณ",
  "deptPersonnel": "กลุ่มบริหารงานบุคคล",
  "deptGeneral": "กลุ่มบริหารงานทั่วไป",
  "deptOffice": "สำนักงานผู้อำนวยการ",
  "schoolCalSheetId": "",
  "schoolCalUrl": "https://wcc-calendar-e99e5.web.app/"
 },
 "holidays": [
  {
   "id": "h2569-0601",
   "date": "2026-06-01",
   "type": "holiday",
   "name": "วันหยุดชดเชยวันวิสาขบูชา",
   "remark": "วันวิสาขบูชาตรงกับวันอาทิตย์ที่ 31 พ.ค. 69"
  },
  {
   "id": "h2569-0603",
   "date": "2026-06-03",
   "type": "holiday",
   "name": "วันเฉลิมพระชนมพรรษาสมเด็จพระนางเจ้าฯ พระบรมราชินี",
   "remark": ""
  },
  {
   "id": "h2569-0728",
   "date": "2026-07-28",
   "type": "holiday",
   "name": "วันเฉลิมพระชนมพรรษาพระบาทสมเด็จพระเจ้าอยู่หัว",
   "remark": ""
  },
  {
   "id": "h2569-0729",
   "date": "2026-07-29",
   "type": "holiday",
   "name": "วันอาสาฬหบูชา",
   "remark": ""
  },
  {
   "id": "h2569-0730",
   "date": "2026-07-30",
   "type": "holiday",
   "name": "วันเข้าพรรษา",
   "remark": ""
  },
  {
   "id": "h2569-0812",
   "date": "2026-08-12",
   "type": "holiday",
   "name": "วันแม่แห่งชาติ",
   "remark": "วันคล้ายวันพระราชสมภพ สมเด็จพระบรมราชชนนีพันปีหลวง"
  },
  {
   "id": "h2569-1013",
   "date": "2026-10-13",
   "type": "holiday",
   "name": "วันนวมินทรมหาราช",
   "remark": "อยู่ในช่วงปิดภาคเรียน"
  },
  {
   "id": "h2569-1023",
   "date": "2026-10-23",
   "type": "holiday",
   "name": "วันปิยมหาราช",
   "remark": "อยู่ในช่วงปิดภาคเรียน"
  },
  {
   "id": "h2569-1207",
   "date": "2026-12-07",
   "type": "holiday",
   "name": "วันหยุดชดเชยวันพ่อแห่งชาติ",
   "remark": "วันชาติและวันพ่อแห่งชาติ (5 ธ.ค.) ตรงกับวันเสาร์"
  },
  {
   "id": "h2569-1210",
   "date": "2026-12-10",
   "type": "holiday",
   "name": "วันรัฐธรรมนูญ",
   "remark": ""
  },
  {
   "id": "h2569-1231",
   "date": "2026-12-31",
   "type": "holiday",
   "name": "วันสิ้นปี",
   "remark": ""
  },
  {
   "id": "h2570-0101",
   "date": "2027-01-01",
   "type": "holiday",
   "name": "วันขึ้นปีใหม่",
   "remark": ""
  },
  {
   "id": "h2570-0222",
   "date": "2027-02-22",
   "type": "holiday",
   "name": "วันหยุดชดเชยวันมาฆบูชา",
   "remark": "มาฆบูชาตรงกับวันเสาร์ที่ 20 ก.พ. 70 — ตรวจสอบกับประกาศวันหยุดปี 2570 อีกครั้ง"
  }
 ],
 "tasks": [
  {
   "id": "t-0501",
   "ym": "2026-05",
   "dept": "academic",
   "dateText": "14–15 พ.ค.",
   "detail": "ประชุมคณะครูเตรียมความพร้อมก่อนเปิดภาคเรียนที่ 1/2569 และส่งแผนการจัดการเรียนรู้",
   "owner": "งานหลักสูตรและการสอน"
  },
  {
   "id": "t-0502",
   "ym": "2026-05",
   "dept": "academic",
   "dateText": "18 พ.ค.",
   "detail": "เปิดภาคเรียนที่ 1 ปีการศึกษา 2569",
   "owner": "ฝ่ายวิชาการ"
  },
  {
   "id": "t-0503",
   "ym": "2026-05",
   "dept": "general",
   "dateText": "15 พ.ค.",
   "detail": "ปฐมนิเทศนักเรียนใหม่และประชุมผู้ปกครองชั้นอนุบาล 1 และ ป.1",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-0504",
   "ym": "2026-05",
   "dept": "budget",
   "dateText": "พ.ค. 69",
   "detail": "จัดซื้อหนังสือเรียน อุปกรณ์การเรียน และเครื่องแบบนักเรียน (โครงการสนับสนุนค่าใช้จ่ายการจัดการศึกษา)",
   "owner": "งานพัสดุ"
  },
  {
   "id": "t-0505",
   "ym": "2026-05",
   "dept": "personnel",
   "dateText": "18–29 พ.ค.",
   "detail": "จัดทำคำสั่งมอบหมายงานครูประจำชั้นและครูประจำวิชา ปีการศึกษา 2569",
   "owner": "งานบริหารบุคคล"
  },
  {
   "id": "t-0601",
   "ym": "2026-06",
   "dept": "academic",
   "dateText": "ทุกวันพุธ 15.30–16.30 น.",
   "detail": "ชุมชนแห่งการเรียนรู้ทางวิชาชีพ (PLC) ตามกลุ่มสาระการเรียนรู้",
   "owner": "หัวหน้ากลุ่มสาระฯ"
  },
  {
   "id": "t-0602",
   "ym": "2026-06",
   "dept": "academic",
   "dateText": "11 มิ.ย.",
   "detail": "พิธีไหว้ครู ประจำปีการศึกษา 2569",
   "owner": "งานกิจกรรมพัฒนาผู้เรียน"
  },
  {
   "id": "t-0603",
   "ym": "2026-06",
   "dept": "general",
   "dateText": "15 มิ.ย.–17 ก.ค.",
   "detail": "เยี่ยมบ้านนักเรียน (ระบบดูแลช่วยเหลือนักเรียน)",
   "owner": "ครูประจำชั้น"
  },
  {
   "id": "t-0604",
   "ym": "2026-06",
   "dept": "general",
   "dateText": "26 มิ.ย.",
   "detail": "กิจกรรมวันสุนทรภู่ และวันต่อต้านยาเสพติดโลก",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-0605",
   "ym": "2026-06",
   "dept": "budget",
   "dateText": "30 มิ.ย.",
   "detail": "รายงานผลการใช้จ่ายงบประมาณ ไตรมาสที่ 3",
   "owner": "งานการเงิน"
  },
  {
   "id": "t-0606",
   "ym": "2026-06",
   "dept": "personnel",
   "dateText": "มิ.ย. 69",
   "detail": "อบรมพัฒนาครูด้านการจัดการเรียนรู้เชิงรุก (Active Learning)",
   "owner": "งานพัฒนาบุคลากร"
  },
  {
   "id": "t-0701",
   "ym": "2026-07",
   "dept": "general",
   "dateText": "1 ก.ค.",
   "detail": "วันสถาปนาลูกเสือแห่งชาติ — ทบทวนคำปฏิญาณและกฎลูกเสือ",
   "owner": "กลุ่มลูกเสือ-เนตรนารี"
  },
  {
   "id": "t-0702",
   "ym": "2026-07",
   "dept": "academic",
   "dateText": "20–24 ก.ค.",
   "detail": "สอบกลางภาคเรียนที่ 1/2569",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-0703",
   "ym": "2026-07",
   "dept": "general",
   "dateText": "27 ก.ค.",
   "detail": "กิจกรรมแห่เทียนพรรษาและถวายพระพรชัยมงคล",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-0704",
   "ym": "2026-07",
   "dept": "academic",
   "dateText": "31 ก.ค.",
   "detail": "กิจกรรมวันภาษาไทยแห่งชาติ",
   "owner": "กลุ่มสาระภาษาไทย"
  },
  {
   "id": "t-0705",
   "ym": "2026-07",
   "dept": "budget",
   "dateText": "ก.ค. 69",
   "detail": "เร่งรัดการเบิกจ่ายงบประมาณก่อนสิ้นปีงบประมาณ 2569",
   "owner": "งานการเงิน"
  },
  {
   "id": "t-0706",
   "ym": "2026-07",
   "dept": "personnel",
   "dateText": "ก.ค. 69",
   "detail": "สำรวจความต้องการพัฒนาตนเองของครูและบุคลากร (ID Plan)",
   "owner": "งานพัฒนาบุคลากร"
  },
  {
   "id": "t-0801",
   "ym": "2026-08",
   "dept": "general",
   "dateText": "11 ส.ค.",
   "detail": "กิจกรรมวันแม่แห่งชาติ",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-0802",
   "ym": "2026-08",
   "dept": "academic",
   "dateText": "17–21 ส.ค.",
   "detail": "สัปดาห์วิทยาศาสตร์แห่งชาติ",
   "owner": "กลุ่มสาระวิทยาศาสตร์ฯ"
  },
  {
   "id": "t-0803",
   "ym": "2026-08",
   "dept": "budget",
   "dateText": "ส.ค. 69",
   "detail": "จัดทำร่างแผนปฏิบัติการประจำปีงบประมาณ 2570",
   "owner": "งานแผนงาน"
  },
  {
   "id": "t-0804",
   "ym": "2026-08",
   "dept": "personnel",
   "dateText": "ส.ค. 69",
   "detail": "เตรียมเอกสารประเมินผลการปฏิบัติงานครู รอบที่ 2 (1 เม.ย.–30 ก.ย. 69)",
   "owner": "งานบริหารบุคคล"
  },
  {
   "id": "t-0901",
   "ym": "2026-09",
   "dept": "general",
   "dateText": "10 ก.ย.",
   "detail": "ซ้อมแผนอพยพหนีไฟและภัยพิบัติ",
   "owner": "งานอาคารสถานที่"
  },
  {
   "id": "t-0902",
   "ym": "2026-09",
   "dept": "personnel",
   "dateText": "25 ก.ย.",
   "detail": "กิจกรรมมุทิตาจิตครูเกษียณอายุราชการ",
   "owner": "งานบริหารบุคคล"
  },
  {
   "id": "t-0903",
   "ym": "2026-09",
   "dept": "academic",
   "dateText": "28 ก.ย.–2 ต.ค.",
   "detail": "สอบปลายภาคเรียนที่ 1/2569",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-0904",
   "ym": "2026-09",
   "dept": "budget",
   "dateText": "30 ก.ย.",
   "detail": "ปิดบัญชีและสรุปผลการใช้จ่ายงบประมาณ ปีงบประมาณ 2569",
   "owner": "งานการเงิน"
  },
  {
   "id": "t-1001",
   "ym": "2026-10",
   "dept": "academic",
   "dateText": "5–9 ต.ค.",
   "detail": "ส่งผลการเรียนและ ปพ.5 ภาคเรียนที่ 1/2569",
   "owner": "งานทะเบียนและวัดผล"
  },
  {
   "id": "t-1002",
   "ym": "2026-10",
   "dept": "academic",
   "dateText": "9 ต.ค.",
   "detail": "ปิดภาคเรียนที่ 1/2569 (ปิดภาคเรียน 10 ต.ค.–1 พ.ย. 69)",
   "owner": "ฝ่ายวิชาการ"
  },
  {
   "id": "t-1003",
   "ym": "2026-10",
   "dept": "budget",
   "dateText": "1 ต.ค.",
   "detail": "เริ่มปีงบประมาณ 2570 — เสนออนุมัติแผนปฏิบัติการประจำปี",
   "owner": "งานแผนงาน"
  },
  {
   "id": "t-1004",
   "ym": "2026-10",
   "dept": "personnel",
   "dateText": "ต.ค. 69",
   "detail": "พิจารณาเลื่อนเงินเดือน ครั้งที่ 2 (1 ต.ค. 69)",
   "owner": "คณะกรรมการบริหารบุคคล"
  },
  {
   "id": "t-1005",
   "ym": "2026-10",
   "dept": "general",
   "dateText": "ต.ค. 69",
   "detail": "ปรับปรุงซ่อมแซมอาคารเรียนและห้องเรียนช่วงปิดภาคเรียน",
   "owner": "งานอาคารสถานที่"
  },
  {
   "id": "t-1006",
   "ym": "2026-10",
   "dept": "academic",
   "dateText": "29 ต.ค.",
   "detail": "ประชุมคณะครูก่อนเปิดภาคเรียนที่ 2/2569",
   "owner": "ฝ่ายวิชาการ"
  },
  {
   "id": "t-1101",
   "ym": "2026-11",
   "dept": "academic",
   "dateText": "2 พ.ย.",
   "detail": "เปิดภาคเรียนที่ 2 ปีการศึกษา 2569",
   "owner": "ฝ่ายวิชาการ"
  },
  {
   "id": "t-1102",
   "ym": "2026-11",
   "dept": "academic",
   "dateText": "16–20 พ.ย.",
   "detail": "นิเทศชั้นเรียน ครั้งที่ 1 ภาคเรียนที่ 2/2569",
   "owner": "ผู้บริหาร / หัวหน้าสายชั้น"
  },
  {
   "id": "t-1103",
   "ym": "2026-11",
   "dept": "general",
   "dateText": "24 พ.ย.",
   "detail": "กิจกรรมวันลอยกระทง",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-1104",
   "ym": "2026-11",
   "dept": "budget",
   "dateText": "พ.ย. 69",
   "detail": "ตรวจสอบพัสดุประจำปี 2569 และรายงานผลต่อผู้อำนวยการ",
   "owner": "คณะกรรมการตรวจสอบพัสดุ"
  },
  {
   "id": "t-1105",
   "ym": "2026-11",
   "dept": "personnel",
   "dateText": "พ.ย. 69",
   "detail": "จัดทำข้อตกลงในการพัฒนางาน (PA) ปีงบประมาณ 2570",
   "owner": "ครูทุกคน"
  },
  {
   "id": "t-1201",
   "ym": "2026-12",
   "dept": "general",
   "dateText": "4 ธ.ค.",
   "detail": "กิจกรรมวันพ่อแห่งชาติ",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-1202",
   "ym": "2026-12",
   "dept": "academic",
   "dateText": "14–18 ธ.ค.",
   "detail": "สอบกลางภาคเรียนที่ 2/2569",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-1203",
   "ym": "2026-12",
   "dept": "general",
   "dateText": "29–30 ธ.ค.",
   "detail": "กิจกรรมส่งท้ายปีเก่าต้อนรับปีใหม่ และจับสลากแลกของขวัญ",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-1204",
   "ym": "2026-12",
   "dept": "budget",
   "dateText": "ธ.ค. 69",
   "detail": "รายงานการใช้จ่ายเงินอุดหนุนรายหัว ไตรมาสที่ 1",
   "owner": "งานการเงิน"
  },
  {
   "id": "t-1205",
   "ym": "2026-12",
   "dept": "personnel",
   "dateText": "ธ.ค. 69",
   "detail": "อบรมพัฒนาครูด้านเทคโนโลยีดิจิทัลเพื่อการเรียนรู้",
   "owner": "งานพัฒนาบุคลากร"
  },
  {
   "id": "t-0101",
   "ym": "2027-01",
   "dept": "general",
   "dateText": "8 ม.ค.",
   "detail": "กิจกรรมวันเด็กแห่งชาติ",
   "owner": "งานกิจการนักเรียน"
  },
  {
   "id": "t-0102",
   "ym": "2027-01",
   "dept": "personnel",
   "dateText": "15 ม.ค.",
   "detail": "กิจกรรมวันครู",
   "owner": "งานบริหารบุคคล"
  },
  {
   "id": "t-0103",
   "ym": "2027-01",
   "dept": "general",
   "dateText": "20–22 ม.ค.",
   "detail": "กีฬาภายใน (กีฬาสี) ประจำปีการศึกษา 2569",
   "owner": "กลุ่มสาระสุขศึกษาและพลศึกษา"
  },
  {
   "id": "t-0104",
   "ym": "2027-01",
   "dept": "academic",
   "dateText": "25–29 ม.ค.",
   "detail": "นิเทศชั้นเรียน ครั้งที่ 2 ภาคเรียนที่ 2/2569",
   "owner": "ผู้บริหาร / หัวหน้าสายชั้น"
  },
  {
   "id": "t-0105",
   "ym": "2027-01",
   "dept": "budget",
   "dateText": "ม.ค. 70",
   "detail": "รับจัดสรรเงินอุดหนุนภาคเรียนที่ 2 และจัดซื้ออุปกรณ์การเรียน",
   "owner": "งานการเงิน / งานพัสดุ"
  },
  {
   "id": "t-0201",
   "ym": "2027-02",
   "dept": "academic",
   "dateText": "ก.พ. 70",
   "detail": "ทดสอบทางการศึกษาระดับชาติขั้นพื้นฐาน (O-NET) ชั้น ป.6 ตามประกาศ สทศ.",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-0202",
   "ym": "2027-02",
   "dept": "academic",
   "dateText": "ก.พ.–มี.ค. 70",
   "detail": "ประเมินคุณภาพผู้เรียน (NT) ชั้น ป.3 และการอ่านออกเขียนได้ (RT) ชั้น ป.1 ตามประกาศ สพฐ.",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-0203",
   "ym": "2027-02",
   "dept": "general",
   "dateText": "ก.พ. 70",
   "detail": "รับสมัครนักเรียนใหม่ ปีการศึกษา 2570 (อนุบาล 1 และ ป.1) ตามปฏิทิน สพฐ.",
   "owner": "งานรับนักเรียน"
  },
  {
   "id": "t-0204",
   "ym": "2027-02",
   "dept": "budget",
   "dateText": "ก.พ. 70",
   "detail": "จัดทำแผนการจัดซื้อจัดจ้างและรายงานการเงินประจำเดือน",
   "owner": "งานพัสดุ / งานการเงิน"
  },
  {
   "id": "t-0205",
   "ym": "2027-02",
   "dept": "personnel",
   "dateText": "ก.พ. 70",
   "detail": "สรุปผลการพัฒนาตนเองของครูตาม ID Plan ปีการศึกษา 2569",
   "owner": "งานพัฒนาบุคลากร"
  },
  {
   "id": "t-0301",
   "ym": "2027-03",
   "dept": "academic",
   "dateText": "8–12 มี.ค.",
   "detail": "สอบปลายภาคเรียนที่ 2/2569",
   "owner": "งานวัดผลและประเมินผล"
  },
  {
   "id": "t-0302",
   "ym": "2027-03",
   "dept": "academic",
   "dateText": "19 มี.ค.",
   "detail": "พิธีมอบประกาศนียบัตรนักเรียนชั้นอนุบาล 3 และ ป.6",
   "owner": "ฝ่ายวิชาการ"
  },
  {
   "id": "t-0303",
   "ym": "2027-03",
   "dept": "general",
   "dateText": "25 มี.ค.",
   "detail": "ประชุมผู้ปกครองและแจ้งผลการเรียนประจำปี",
   "owner": "ครูประจำชั้น"
  },
  {
   "id": "t-0304",
   "ym": "2027-03",
   "dept": "academic",
   "dateText": "31 มี.ค.",
   "detail": "ปิดภาคเรียนที่ 2/2569 และเริ่มจัดทำรายงานการประเมินตนเอง (SAR)",
   "owner": "งานประกันคุณภาพ"
  },
  {
   "id": "t-0305",
   "ym": "2027-03",
   "dept": "personnel",
   "dateText": "มี.ค. 70",
   "detail": "ประเมินผลการปฏิบัติงาน รอบที่ 1 (1 ต.ค. 69–31 มี.ค. 70)",
   "owner": "คณะกรรมการประเมิน"
  },
  {
   "id": "t-0306",
   "ym": "2027-03",
   "dept": "budget",
   "dateText": "มี.ค. 70",
   "detail": "รายงานผลการดำเนินงานตามแผนปฏิบัติการ ไตรมาสที่ 2",
   "owner": "งานแผนงาน"
  }
 ]
};

/* ------------------------------------------------------------------ web app */
function doGet(e) {
  setupIfNeeded_();
  if (e && e.parameter && e.parameter.ping) return json_({ ok: true, app: 'wcc-academic-calendar', time: new Date().toISOString() });
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------------------------------------------------------- database */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  return SpreadsheetApp.getActiveSpreadsheet();
}

/** เรียกครั้งแรกจากหน้า Apps Script เพื่อสร้างชีตและข้อมูลเริ่มต้น (เรียกซ้ำได้ ไม่ลบข้อมูลเดิม) */
function setupDatabase() {
  let ss = ss_();
  if (!ss) {
    ss = SpreadsheetApp.create('ฐานข้อมูลปฏิทินการศึกษา โรงเรียนวิเชียรชม');
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  }
  // Settings
  let sh = ss.getSheetByName(SHEET.settings);
  if (!sh) {
    sh = ss.insertSheet(SHEET.settings);
    sh.getRange('A:B').setNumberFormat('@');
    const rows = [['key', 'value']].concat(SETTING_KEYS.map(k => [k, String(DEFAULTS.settings[k] == null ? '' : DEFAULTS.settings[k])]));
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    styleHeader_(sh, 2);
  }
  // Holidays / Tasks
  [[SHEET.holidays, DEFAULTS.holidays], [SHEET.tasks, DEFAULTS.tasks]].forEach(([name, data]) => {
    let s = ss.getSheetByName(name);
    if (s) return;
    s = ss.insertSheet(name);
    const head = HEAD[name];
    s.getRange(1, 1, Math.max(data.length + 1, 1000), head.length).setNumberFormat('@');
    const rows = [head].concat(data.map(o => head.map(h => String(o[h] == null ? '' : o[h]))));
    s.getRange(1, 1, rows.length, head.length).setValues(rows);
    styleHeader_(s, head.length);
  });
  // Users
  let us = ss.getSheetByName(SHEET.users);
  if (!us) {
    us = ss.insertSheet(SHEET.users);
    us.getRange(1, 1, 500, HEAD.Users.length).setNumberFormat('@');
    const salt = Utilities.getUuid();
    us.getRange(1, 1, 2, HEAD.Users.length).setValues([
      HEAD.Users,
      ['u-admin', DEFAULT_ADMIN.username, DEFAULT_ADMIN.name, 'admin', 'active', salt, hash_(salt, DEFAULT_ADMIN.password)],
    ]);
    styleHeader_(us, HEAD.Users.length);
  }
  const first = ss.getSheets()[0];
  if (first && /^(Sheet1|ชีต1|แผ่นงาน1)$/.test(first.getName()) && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  return 'ติดตั้งฐานข้อมูลเรียบร้อย: ' + ss.getUrl();
}
function setupIfNeeded_() {
  const ss = ss_();
  if (!ss || !ss.getSheetByName(SHEET.settings) || !ss.getSheetByName(SHEET.users)) setupDatabase();
}
function styleHeader_(sh, n) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#c8191f').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}

function cell_(v, head) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, head === 'ym' ? 'yyyy-MM' : 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}
function readTable_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = values[0].map(String);
  return values.slice(1).filter(r => r[0] !== '' && r[0] != null).map(r => {
    const o = {};
    head.forEach((h, i) => { o[h] = cell_(r[i], h); });
    return o;
  });
}
function writeRow_(name, obj) {
  const sh = ss_().getSheetByName(name);
  const head = HEAD[name];
  const row = head.map(h => String(obj[h] == null ? '' : obj[h]));
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
  const idx = ids.indexOf(String(obj.id));
  const r = idx >= 0 ? idx + 2 : last + 1;
  const rng = sh.getRange(r, 1, 1, head.length);
  rng.setNumberFormat('@');
  rng.setValues([row]);
}
function deleteRow_(name, id) {
  const sh = ss_().getSheetByName(name);
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const idx = ids.indexOf(String(id));
  if (idx >= 0) sh.deleteRow(idx + 2);
}
function replaceTable_(name, list) {
  const sh = ss_().getSheetByName(name);
  const head = HEAD[name];
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
  if (!list.length) return;
  const rng = sh.getRange(2, 1, list.length, head.length);
  rng.setNumberFormat('@');
  rng.setValues(list.map(o => head.map(h => String(o[h] == null ? '' : o[h]))));
}
function readSettings_() {
  const sh = ss_().getSheetByName(SHEET.settings);
  const out = Object.assign({}, DEFAULTS.settings);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
    if (SETTING_KEYS.indexOf(String(k)) >= 0) out[k] = cell_(v, k);
  });
  out.targetDays = Number(out.targetDays) || 200;
  return out;
}
function writeSettings_(st) {
  const sh = ss_().getSheetByName(SHEET.settings);
  const rows = [['key', 'value']].concat(SETTING_KEYS.map(k => [k, String(st[k] == null ? '' : st[k])]));
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* -------------------------------------------------------------- sanitizers */
const str_ = (v, max) => String(v == null ? '' : v).trim().slice(0, max || 500);
const isDate_ = s => /^\d{4}-\d{2}-\d{2}$/.test(s);
function cleanTask_(t) {
  const o = {
    id: str_(t.id, 60) || 't-' + Utilities.getUuid().slice(0, 8),
    ym: str_(t.ym, 7), dept: DEPTS.indexOf(t.dept) >= 0 ? t.dept : 'academic',
    dateText: str_(t.dateText, 80), detail: str_(t.detail, 500), owner: str_(t.owner, 120),
  };
  if (!/^\d{4}-\d{2}$/.test(o.ym)) throw new Error('รูปแบบเดือนไม่ถูกต้อง');
  if (!o.detail) throw new Error('กรุณากรอกรายละเอียดกิจกรรม');
  return o;
}
function cleanHoliday_(h) {
  const o = {
    id: str_(h.id, 60) || 'h-' + Utilities.getUuid().slice(0, 8),
    date: str_(h.date, 10), type: HTYPES.indexOf(h.type) >= 0 ? h.type : 'holiday',
    name: str_(h.name, 200), remark: str_(h.remark, 200),
  };
  if (!isDate_(o.date)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  if (!o.name) throw new Error('กรุณากรอกชื่อวันหยุด');
  return o;
}
function cleanSettings_(s) {
  const o = {};
  SETTING_KEYS.forEach(k => { o[k] = str_(s[k] == null ? DEFAULTS.settings[k] : s[k], 300); });
  o.schoolCalSheetId = sheetIdOf_(o.schoolCalSheetId);
  if (o.schoolCalUrl && !/^https?:\/\//i.test(o.schoolCalUrl)) o.schoolCalUrl = '';
  ['term1Start', 'term1End', 'term2Start', 'term2End'].forEach(k => { if (!isDate_(o[k])) throw new Error('รูปแบบวันที่ไม่ถูกต้อง: ' + k); });
  if (!(o.term1Start <= o.term1End && o.term1End < o.term2Start && o.term2Start <= o.term2End)) throw new Error('ลำดับวันเปิด-ปิดภาคเรียนไม่ถูกต้อง');
  o.targetDays = Number(o.targetDays) || 200;
  return o;
}

/* --------------------------------------------------------------------- auth */
function hash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function publicUser_(u) { return { id: u.id, username: u.username, name: u.name, role: u.role, status: u.status }; }
function session_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('tok_' + token);
  return raw ? JSON.parse(raw) : null;
}
function require_(token, roles) {
  const u = session_(token);
  if (!u) throw new Error('SESSION_EXPIRED');
  if (roles && roles.indexOf(u.role) < 0) throw new Error('บัญชีของท่านไม่มีสิทธิ์ทำรายการนี้');
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify(u), SESSION_SECONDS); // ต่ออายุ
  return u;
}

function login(username, password) {
  const name = str_(username, 40).toLowerCase();
  const u = readTable_(SHEET.users).filter(x => String(x.username).toLowerCase() === name)[0];
  if (!u || hash_(u.salt, String(password)) !== u.hash) return { ok: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
  if (u.status === 'suspended') return { ok: false, message: 'บัญชีนี้ถูกระงับการใช้งาน กรุณาติดต่อผู้ดูแลระบบ' };
  const token = Utilities.getUuid();
  const pub = publicUser_(u);
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify(pub), SESSION_SECONDS);
  return { ok: true, token: token, user: pub, mustChangePassword: name === DEFAULT_ADMIN.username && password === DEFAULT_ADMIN.password };
}
function whoAmI(token) { return session_(token); }
function logout(token) { if (token) CacheService.getScriptCache().remove('tok_' + token); return true; }
function changePassword(token, oldPw, newPw) {
  const me = require_(token);
  if (String(newPw).length < 6) throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร');
  return withLock_(() => {
    const u = readTable_(SHEET.users).filter(x => x.id === me.id)[0];
    if (!u || hash_(u.salt, String(oldPw)) !== u.hash) throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
    u.salt = Utilities.getUuid(); u.hash = hash_(u.salt, String(newPw));
    writeRow_(SHEET.users, u);
    return true;
  });
}

/* ------------------------------------------------------------- public read */
function getInitialData() {
  setupIfNeeded_();
  return { settings: readSettings_(), holidays: readTable_(SHEET.holidays), tasks: readTable_(SHEET.tasks) };
}

/* ------------------------------------------------------------------ writes */
function saveSettings(token, s) { require_(token, ['admin']); const o = cleanSettings_(s || {}); withLock_(() => writeSettings_(o)); clearBig_('sce'); return o; }
function saveTask(token, t) { require_(token, ['admin', 'academic']); const o = cleanTask_(t || {}); withLock_(() => writeRow_(SHEET.tasks, o)); return o; }
function deleteTask(token, id) { require_(token, ['admin', 'academic']); withLock_(() => deleteRow_(SHEET.tasks, id)); return true; }
function saveHoliday(token, h) { require_(token, ['admin', 'academic']); const o = cleanHoliday_(h || {}); withLock_(() => writeRow_(SHEET.holidays, o)); return o; }
function deleteHoliday(token, id) { require_(token, ['admin', 'academic']); withLock_(() => deleteRow_(SHEET.holidays, id)); return true; }

function importData(token, data) {
  const me = require_(token, ['admin', 'academic']);
  if (!data || !Array.isArray(data.holidays) || !Array.isArray(data.tasks)) throw new Error('ข้อมูลนำเข้าไม่ถูกต้อง');
  const hs = data.holidays.map(cleanHoliday_), ts = data.tasks.map(cleanTask_);
  withLock_(() => {
    if (data.settings && me.role === 'admin') writeSettings_(cleanSettings_(data.settings));
    replaceTable_(SHEET.holidays, hs);
    replaceTable_(SHEET.tasks, ts);
  });
  return getInitialData();
}

/* ------------------------------------------------------------------- users */
function listUsers(token) { require_(token, ['admin']); return readTable_(SHEET.users).map(publicUser_); }
function saveUser(token, u) {
  const me = require_(token, ['admin']);
  return withLock_(() => {
    const all = readTable_(SHEET.users);
    const username = str_(u.username, 30).toLowerCase();
    if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw new Error('ชื่อผู้ใช้ต้องเป็นภาษาอังกฤษหรือตัวเลข 3–30 ตัว');
    if (all.some(x => x.username.toLowerCase() === username && x.id !== u.id)) throw new Error('ชื่อผู้ใช้นี้มีอยู่แล้ว');
    let row = u.id ? all.filter(x => x.id === u.id)[0] : null;
    if (u.id && !row) throw new Error('ไม่พบผู้ใช้งาน');
    if (!row) {
      if (String(u.password || '').length < 6) throw new Error('รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร');
      row = { id: 'u-' + Utilities.getUuid().slice(0, 8) };
    }
    row.username = username;
    row.name = str_(u.name, 120);
    row.role = ROLES.indexOf(u.role) >= 0 ? u.role : 'viewer';
    row.status = u.status === 'suspended' ? 'suspended' : 'active';
    if (row.id === me.id && (row.role !== 'admin' || row.status !== 'active')) throw new Error('ไม่สามารถลดสิทธิ์หรือระงับบัญชีที่กำลังใช้งานอยู่');
    if (u.password) {
      if (String(u.password).length < 6) throw new Error('รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร');
      row.salt = Utilities.getUuid(); row.hash = hash_(row.salt, String(u.password));
    }
    writeRow_(SHEET.users, row);
    return readTable_(SHEET.users).map(publicUser_);
  });
}
function deleteUser(token, id) {
  const me = require_(token, ['admin']);
  if (id === me.id) throw new Error('ไม่สามารถลบบัญชีที่กำลังใช้งานอยู่');
  return withLock_(() => {
    const admins = readTable_(SHEET.users).filter(x => x.role === 'admin' && x.id !== id);
    if (!admins.length) throw new Error('ต้องมีผู้ดูแลระบบอย่างน้อย 1 บัญชี');
    deleteRow_(SHEET.users, id);
    return readTable_(SHEET.users).map(publicUser_);
  });
}

/* =====================================================================
   เชื่อมต่อ "ปฏิทินกิจกรรมโรงเรียน" (https://wcc-calendar-e99e5.web.app)
   อ่านแบบอ่านอย่างเดียวจาก Google Sheet สำรอง (WCC_Calendar_backup)
   ชีตนี้เป็นบันทึกการกระทำ (create / update / delete) เรียงตามเวลา
   ระบบจะไล่อ่านทุกแถวเพื่อสร้างรายการกิจกรรมล่าสุด แล้วเก็บแคชไว้ 5 นาที
   ===================================================================== */
const SCHOOL_CAL_CACHE_SECONDS = 300;
const SCHOOL_DEPT_MAP = {
  'บริหารงานวิชาการ': 'academic', 'บริหารงานงบประมาณ': 'budget', 'บริหารงานบุคคล': 'personnel',
  'บริหารงานทั่วไป': 'general', 'สำนักงานผู้อำนวยการ': 'office',
};

function sheetIdOf_(v) {
  const s = String(v || '').trim();
  const m = s.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
  if (m) return m[1];
  return /^[a-zA-Z0-9_-]{20,}$/.test(s) ? s : '';
}

/** เรียกจากหน้าเว็บ: คืนกิจกรรมจากปฏิทินโรงเรียน (ไม่ต้องเข้าสู่ระบบ เพราะปฏิทินโรงเรียนเปิดสาธารณะอยู่แล้ว) */
function getSchoolEvents(forceRefresh) {
  const st = readSettings_();
  const id = sheetIdOf_(st.schoolCalSheetId);
  if (!id) return { ok: false, connected: false, message: 'ยังไม่ได้ตั้งค่า Google Sheet ของปฏิทินโรงเรียน' };
  if (!forceRefresh) {
    const cached = getBig_('sce');
    if (cached) return cached;
  }
  let ss;
  try { ss = SpreadsheetApp.openById(id); }
  catch (e) { return { ok: false, connected: true, message: 'เปิด Google Sheet ของปฏิทินโรงเรียนไม่ได้ — ให้ผู้ดูแลแชร์สิทธิ์ "ผู้มีสิทธิ์อ่าน" ให้บัญชีที่ติดตั้งระบบนี้' }; }
  const sh = ss.getSheetByName('ชีต1') || ss.getSheetByName('Sheet1') || ss.getSheets()[0];
  if (!sh || sh.getLastRow() < 2) return { ok: true, connected: true, events: [], updatedAt: new Date().toISOString(), rows: 0 };
  const rows = sh.getRange(1, 1, sh.getLastRow(), Math.max(11, sh.getLastColumn())).getDisplayValues();
  const events = buildSchoolEvents_(rows);
  const out = { ok: true, connected: true, events: events, updatedAt: new Date().toISOString(), rows: rows.length - 1, sheetName: ss.getName() };
  putBig_('sce', out, SCHOOL_CAL_CACHE_SECONDS);
  return out;
}

/** ไล่บันทึก create/update/delete ตามลำดับแถว → รายการกิจกรรมปัจจุบัน (ฟังก์ชันล้วน ทดสอบได้) */
function buildSchoolEvents_(rows) {
  const head = rows[0].map(h => String(h).trim().toLowerCase());
  const col = names => { for (const n of names) { const i = head.indexOf(n); if (i >= 0) return i; } return -1; };
  const C = {
    action: col(['action']), id: col(['firebase id', 'backendid', 'id']), date: col(['date']), time: col(['time']),
    title: col(['title']), dept: col(['department']), location: col(['location']), resp: col(['responsible']),
    link: col(['doc link', 'document_link', 'document link']), notes: col(['notes']),
  };
  const get = (r, i) => (i >= 0 && r[i] != null ? String(r[i]).trim() : '');
  const state = {};
  const order = [];
  for (let k = 1; k < rows.length; k++) {
    const r = rows[k];
    const action = get(r, C.action).toLowerCase();
    const id = get(r, C.id);
    if (!id || !action) continue;
    if (!state[id]) { state[id] = { deleted: false }; order.push(id); }
    if (action === 'delete') { state[id].deleted = true; continue; }
    if (action !== 'create' && action !== 'update') continue;
    state[id] = {
      deleted: false,
      id: id,
      date: normDate_(get(r, C.date)),
      time: normTime_(get(r, C.time)),
      title: get(r, C.title).slice(0, 300),
      deptName: get(r, C.dept),
      dept: SCHOOL_DEPT_MAP[get(r, C.dept)] || 'other',
      location: get(r, C.location).slice(0, 200),
      responsible: get(r, C.resp).slice(0, 300),
      link: /^https?:\/\/\S+$/i.test(get(r, C.link)) ? get(r, C.link) : '',
      notes: get(r, C.notes).slice(0, 300),
    };
  }
  return order.map(id => state[id]).filter(e => !e.deleted && e.date && e.title)
    .map(e => { const o = Object.assign({}, e); delete o.deleted; return o; })
    .sort((a, b) => (a.date + (a.time || '99')).localeCompare(b.date + (b.time || '99')));
}

/** วันที่ได้หลายรูปแบบ: 2026-05-08, 2569-05-08, 8/5/2026, 8/5/2569 → yyyy-MM-dd (ค.ศ.) */
function normDate_(s) {
  s = String(s || '').trim();
  let y, m, d, mt;
  if ((mt = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else if ((mt = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/))) { d = +mt[1]; m = +mt[2]; y = +mt[3]; }
  else return '';
  if (y > 2400) y -= 543;
  if (m < 1 || m > 12 || d < 1 || d > 31) return '';
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}
/** เวลาได้หลายรูปแบบ: 08.00, 8.3 (=08.30), 7:12, 13:00:00 → HH.mm ; 0:00 ถือว่าไม่ระบุเวลา */
function normTime_(s) {
  const mt = String(s || '').trim().match(/^(\d{1,2})\s*[.:]\s*(\d{1,2})/);
  if (!mt) return '';
  const hh = +mt[1], mm = mt[2].length === 1 ? +mt[2] * 10 : +mt[2];
  if (hh > 23 || mm > 59 || (hh === 0 && mm === 0)) return '';
  return ('0' + hh).slice(-2) + '.' + ('0' + mm).slice(-2);
}

/* แคชข้อมูลขนาดใหญ่ (CacheService เก็บได้ครั้งละไม่เกิน 100KB จึงแบ่งเป็นชิ้น) */
function putBig_(key, obj, seconds) {
  try {
    const s = JSON.stringify(obj), size = 90000, parts = Math.ceil(s.length / size), map = {};
    for (let i = 0; i < parts; i++) map[key + '_' + i] = s.slice(i * size, (i + 1) * size);
    map[key + '_n'] = String(parts);
    CacheService.getScriptCache().putAll(map, seconds);
  } catch (e) { /* แคชไม่ได้ก็อ่านสดทุกครั้ง */ }
}
function getBig_(key) {
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get(key + '_n') || 0);
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const got = c.getAll(keys); let s = '';
    for (const k of keys) { if (got[k] == null) return null; s += got[k]; }
    return JSON.parse(s);
  } catch (e) { return null; }
}
function clearBig_(key) { try { CacheService.getScriptCache().remove(key + '_n'); } catch (e) { /* ignore */ } }

/* =====================================================================
   API สำหรับหน้าเว็บที่โฮสต์ภายนอก (เช่น GitHub Pages)
   หน้าเว็บส่ง POST ข้อความ JSON {"fn": "<ชื่อฟังก์ชัน>", "args": [...]}
   ระบบตอบ {"ok": true, "data": ...} หรือ {"ok": false, "error": "..."}
   เรียกได้เฉพาะฟังก์ชันในรายการนี้ และฟังก์ชันที่แก้ข้อมูลยังตรวจสิทธิ์จาก token ทุกครั้ง
   ===================================================================== */
const API_FUNCTIONS = {
  getInitialData: getInitialData, getSchoolEvents: getSchoolEvents,
  login: login, whoAmI: whoAmI, logout: logout, changePassword: changePassword,
  saveSettings: saveSettings, saveTask: saveTask, deleteTask: deleteTask,
  saveHoliday: saveHoliday, deleteHoliday: deleteHoliday, importData: importData,
  listUsers: listUsers, saveUser: saveUser, deleteUser: deleteUser,
};
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = Object.prototype.hasOwnProperty.call(API_FUNCTIONS, req.fn) ? API_FUNCTIONS[req.fn] : null;
    if (!fn) throw new Error('ไม่รู้จักคำสั่ง: ' + String(req.fn).slice(0, 40));
    const args = Array.isArray(req.args) ? req.args.slice(0, 4) : [];
    const data = fn.apply(null, args);
    out = { ok: true, data: data === undefined ? null : data };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return json_(out);
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
