// ============================================================
//  อาคารสุพรีม — ตรวจเช็คซ่อมบำรุง  (App.jsx ไฟล์เดียวจบ)
//  Deploy: GitHub (suprem-psi) -> Vercel auto-deploy
//  เก็บข้อมูล: Google Sheets (Apps Script) + รูปใน Google Drive
//  โค้ดหน้าจอ / ระบบ 1-8 / QR / อนุมัติ / Excel เหมือนเดิมทุกอย่าง
// ------------------------------------------------------------
//  โครงไฟล์ (อ่านจากบนลงล่าง)
//  1. ค่าคงที่: บัญชีช่าง / ระบบ 1-8 / เบอร์เครื่องทุกจุด / FHC+FE 98 จุด
//  2. QR helpers: สร้างลิงก์ ?system=&machine= / สร้างรูป QR
//  3. PhotoBox + SigPad (คอมโพเนนต์ย่อย)
//  4. App(): state + สแกน QR (สด Android / ถ่ายรูป iPhone / เลือกเครื่องเอง)
//     + ล็อกอินชื่อช่าง + เปิดฟอร์ม + บันทึก + อนุมัติ + Excel + ล้างประวัติ
//  5. หน้า: login / dashboard / qr (แอดมิน) / pending / history / form
//  กฎที่ล็อคไว้: ช่างต้องสแกน QR งานนั้นก่อน (แอดมิน กวิน/พงพันธ์ ยกเว้น)
//  1 เครื่อง = 1 รูป / Code+เบอร์เครื่องล็อคจาก QR / ไม่มีปุ่มเพิ่มแถว
// ============================================================
import { useEffect, useMemo, useRef, useState } from 'react'
const SHEET_URL = 'https://script.google.com/macros/s/AKfycby1zPIm32KgoK0SUZRtHqIzmHhARTCrI5LNKmZQhFnMqIxSIe_mzvmTeBG7weQtzmXq/exec'
// แปลงวันที่ทุกแบบ -> 15-12-2026 14:49 (เช็ค ISO ด้วย regex อย่าเช็คแค่มีตัว T เพราะ Tue มี T)
const fmtExportDate = (v) => { if(!v) return ''; const s = String(v).trim(); if(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s)){ const a=s.slice(0,16).split('T'); const d=a[0].split('-'); const tm=(a[1]||'').split(':'); return `${d[2]}-${d[1]}-${d[0]} ${tm[0]||'00'}:${tm[1]||'00'}` } if(/^\d{4}-\d{2}-\d{2}$/.test(s)){ const d=s.split('-'); return `${d[2]}-${d[1]}-${d[0]}` } const dd = new Date(s); if(isNaN(dd)) return s; const y=String(dd.getFullYear()); const mo=String(dd.getMonth()+1).padStart(2,'0'); const da=String(dd.getDate()).padStart(2,'0'); const hh=String(dd.getHours()).padStart(2,'0'); const mi=String(dd.getMinutes()).padStart(2,'0'); return `${da}-${mo}-${y} ${hh}:${mi}` }
const hasSupabase = false
const hasSheets = true
// ---------- Google Sheets API (Apps Script) ----------
async function sheetApi(action, payload={}) {
  try {
    const res = await fetch(SHEET_URL, { method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body: JSON.stringify({action, ...payload}) })
    const txt = await res.text()
    try { return JSON.parse(txt) } catch { return {ok:false, raw:txt} }
  } catch(e) { return {ok:false, error:String(e?.message||e)} }
}
async function sheetList() {
  try {
    const res = await fetch(SHEET_URL + '?action=list&t=' + Date.now())
    const j = await res.json()
    return j?.records || []
  } catch { return [] }
}
function fileToBase64(file){
  return new Promise((resolve,reject)=>{
    const r = new FileReader()
    r.onload = ()=>{ const s = String(r.result||''); resolve(s.split(',')[1]||'') }
    r.onerror = reject
    r.readAsDataURL(file)
  })
}
async function sheetUploadPhoto(file){
  try {
    const base64 = await fileToBase64(file)
    const j = await sheetApi('uploadPhoto', { filename: file.name||'photo.jpg', mime: file.type||'image/jpeg', base64 })
    if(j?.ok && j?.url) return j.url
    return ''
  } catch { return '' }
}
import * as XLSX from 'xlsx'
import './styles.css'

const todayISO = () => new Date().toISOString().slice(0,10)
const nowDateTimeLocal = () => { const d = new Date(); const off = d.getTimezoneOffset(); const local = new Date(d.getTime() - off*60000); return local.toISOString().slice(0,16) }
const TECH_ACCOUNTS = [
  {name:'กวิน', pass:'123456', role:'admin'},
  {name:'ชัยรัตน์', pass:'123456', role:'tech'},
  {name:'อิศรา', pass:'123456', role:'tech'},
  {name:'สมบูรณ์', pass:'123456', role:'tech'},
  {name:'จารุวัฒน์', pass:'123456', role:'tech'},
  {name:'ณพภาดล', pass:'123456', role:'tech'},
  {name:'จิรพัฒน์', pass:'123456', role:'tech'},
  {name:'นิรัตน์', pass:'123456', role:'tech'},
  {name:'พงพันธ์', pass:'123456', role:'admin'},
]
const toTechEmail = (v) => { const s = (v||'').trim(); if(s.includes('@')) return s.toLowerCase(); const digits = s.replace(/\D/g,''); if(digits.length>=9 && digits.length<=10 && digits===s.replace(/\s/g,'')) { if(digits.length===10 && digits.startsWith('0')) return digits + '@phone.supreme'; if(digits.length===9) return '0'+digits+'@phone.supreme' } const norm = s.replace(/\s+/g,' ').trim().toLowerCase(); let h = 5381; for(let i=0;i<norm.length;i++){ h = ((h*33) + norm.charCodeAt(i)) >>> 0 } return 'tech' + h + '@tech.supreme' }
const uid = () => Math.random().toString(36).slice(2,10)
const OK = ['ปกติ','ไม่มี','อัดจาระบีเพิ่ม']

// ---------- 1. ระบบ 1-8 ----------
const APP_VERSION = 'v16-12-D5-8'
const SYSTEMS = [
  {key:'air', no:'1', name:'Cooling Tower', kind:'cooling', desc:'แบบฟอร์ม Liang Chi'},
  {key:'cold', no:'2', name:'COLD WATER PUMP', kind:'pump', desc:'ปั๊มน้ำเย็น'},
  {key:'wastewater', no:'3', name:'PUMP น้ำเสีย', kind:'pump', desc:'ปั๊มน้ำเสีย'},
  {key:'booster', no:'4', name:'BOOSTER PUMP', kind:'pump', desc:'ปั๊มเพิ่มแรงดัน'},
  {key:'sump', no:'5', name:'บ่อ SUMP', kind:'pump', desc:'ปั๊มบ่อสูบ'},
  {key:'sanitary', no:'5', name:'PUMP น้ำท่า', kind:'pump', desc:'ปั๊มน้ำท่า'},
  {key:'fan', no:'6', name:'พัดลมดูดอากาศ / อัดอากาศ', kind:'fan', desc:'พัดลม KEF / MAF'},
  {key:'cdp', no:'7', name:'PUMP CDP, PCHP, SCHP', kind:'pump', desc:'ปั๊มระบบทำความเย็น'},
  {key:'fire', no:'8', name:'ตู้ FHC และ ถังดับเพลิง', kind:'fire', desc:'ตาราง 98 จุด เกจแรงดัน/น้ำหนัก + สายฉีด + สิ่งกีดขวาง'},
]

// ---------- เบอร์เครื่องปั๊ม / พัดลม ----------
const PUMP_PRESETS = {
  cold: [
    {machineNo:'CWP-01', model:'CR45-5', location:'ห้องปั๊มชั้น G', kw:'', note:'160L-242FF300-G1'},
    {machineNo:'CWP-02', model:'CR45-5', location:'ห้องปั๊มชั้น G', kw:'', note:'160L-242FF300-G1'},
  ],
  wastewater: [
    {machineNo:'SSP-1', model:'TOS80C21.5', location:'Topo Room', kw:'1.5'},
    {machineNo:'SSP-2', model:'TOS80C21.5', location:'Topo Room', kw:'1.5'},
    {machineNo:'SSP-3', model:'TOS80C21.5', location:'ชั้นในห้อง AHU', kw:'1.5'},
    {machineNo:'SSP-4', model:'TOS80C21.5', location:'ชั้นในห้อง AHU', kw:'1.5'},
    {machineNo:'SSP-5', model:'TOS80C21.5', location:'ลานจอด G5', kw:'1.5'},
    {machineNo:'SEP-3-6', model:'TOS80C21.5', location:'ลานจอด G5', kw:'1.5'},
  ],
  booster: [
    {machineNo:'BP-01', model:'T-DA90LA', location:'ห้องปั๊มชั้น 18', kw:'1.5'},
    {machineNo:'BP-02', model:'T-DA90LA', location:'ห้องปั๊มชั้น 18', kw:'1.5'},
  ],
  sump: [
    {machineNo:'SDP-1', model:'TOS5082.75', location:'Pump Room', kw:'0.75'},
    {machineNo:'SDP-2', model:'TOS5082.75', location:'Pump Room', kw:'0.75'},
    {machineNo:'SDP-3', model:'TOS5082.75', location:'ลานจอดชั้น UG', kw:'0.75'},
    {machineNo:'SDP-4', model:'TOS5082.75', location:'ลานจอดชั้น UG', kw:'0.75'},
    {machineNo:'SDP-5', model:'TOS5082.75', location:'ลานจอดชั้น UG', kw:'0.75'},
    {machineNo:'SDP-6', model:'TOS5082.75', location:'ลานจอดชั้น UG', kw:'0.75'},
    {machineNo:'SDP-7', model:'TOS5082.75', location:'ลานจอดชั้น UG 5', kw:'0.75'},
    {machineNo:'SDP-8', model:'TOS5082.75', location:'ลานจอดชั้น UG 5', kw:'0.75'},
    {machineNo:'SDP-9', model:'TOS5082.75', location:'ชั้นใต้ดิน', kw:'0.75'},
    {machineNo:'SDP-10', model:'TOS5082.75', location:'ชั้นใต้ดิน', kw:'0.75'},
  ],
  sanitary: [
    {machineNo:'CRP-2', model:'REF 38773', location:'ห้องปั๊มน้ำท่า'},
    {machineNo:'CRP-3', model:'REF 38773', location:'ห้องปั๊มน้ำท่า'},
    {machineNo:'CRP-4', model:'REF 38773', location:'ห้องปั๊มน้ำท่า'},
    {machineNo:'CRP-5', model:'REF 38773', location:'ห้องปั๊มน้ำท่า'},
  ],
  fan: [
    {machineNo:'KEF-004', location:'ลานจอด ชั้น 4'}, {machineNo:'KEF-007', location:'ชั้น 4'},
    {machineNo:'KEF-009', location:'ลานจอดรถชั้น 4'}, {machineNo:'KEF-011', location:'ลานจอดรถชั้น 4'},
    {machineNo:'KEF-013', location:'ลานจอดรถชั้น 4'}, {machineNo:'KEF-015', location:'ลานจอดรถชั้น 4'},
    {machineNo:'KEF-017', location:'ลานจอดรถชั้น 4'}, {machineNo:'KEF-019', location:''},
    {machineNo:'KEF-021', location:''}, {machineNo:'KEF-023', location:''},
    {machineNo:'MAF-005', location:''}, {machineNo:'MAF-006', location:''}, {machineNo:'MAF-008', location:''},
    {machineNo:'MAF-010', location:''}, {machineNo:'MAF-012', location:''}, {machineNo:'MAF-014', location:''},
    {machineNo:'MAF-016', location:''}, {machineNo:'MAF-018', location:''}, {machineNo:'MAF-020', location:''},
    {machineNo:'MAF-022', location:''},
  ],
  cdp: [
    {machineNo:'SCHP-01', model:'411,6x8x15', location:'ชั้น 5'}, {machineNo:'SCHP-02', model:'411,6x8x15', location:'ชั้น 5'},
    {machineNo:'SCHP-03', model:'411,6x8x15', location:'ชั้น 5'}, {machineNo:'SCHP-04', model:'3344,4x5x12', location:'ชั้น 5'},
    {machineNo:'PCHP-01', model:'411,8x10x12', location:'ชั้น 5'}, {machineNo:'PCHP-02', model:'411,8x10x12', location:'ชั้น 5'},
    {machineNo:'PCHP-03', model:'411,8x10x12', location:'ชั้น 5'}, {machineNo:'PCHP-04', model:'3344,4x5x9.5', location:'ชั้น 5'},
    {machineNo:'CDP-01', model:'4118x 10x15', location:'ชั้น 5'}, {machineNo:'CDP-02', model:'4118x 10x15', location:'ชั้น 5'},
    {machineNo:'CDP-03', model:'4118x 10x15', location:'ชั้น 5'}, {machineNo:'CDP-04', model:'3344,4x5x11', location:'ชั้น 5'},
  ],
}

// === QR: Cooling Tower ไม่มีเบอร์ในโค้ดเดิม เพิ่มเป็น CT-01 / CT-02 ===
// ---------- Cooling Tower CT-01..CT-07 ----------
const COOLING_PRESETS = [
  {machineNo:'CT-01', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-02', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-03', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-04', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-05', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-06', model:'Liang Chi', location:'ชั้น6'},
  {machineNo:'CT-07', model:'Liang Chi', location:'ชั้น6'},
]

// ---------- FHC + ถังดับเพลิง 98 จุด ----------
const FIRE_RAW = `1|FHC|G01|PLAZA FL G|หน้าลิฟท์ S1
2|FHC|G02|PLAZA FL G|ข้างร้าน SE-ED
3|FHC|G03|PLAZA FL G|ใน Topsuper
4|FHC|G04|PLAZA FL G|หน้า Take home 4
5|FHC|G05|PLAZA FL G|หน้าลิฟท์ S1
6|FHC|101|PLAZA FL 1|ประตู Drop off
7|FHC|102|PLAZA FL 1|ข้างร้าน Macdonal
8|FHC|103|PLAZA FL 1|หน้าร้านสเวนเซ่น
9|FHC|104|PLAZA FL 1|หน้าห้องน้ำชั้น 1
10|FHC|105|PLAZA FL 1|หน้าลิฟท์ S1
11|FHC|201|PLAZA FL 2|ข้างร้านราชเทวี
12|FHC|202|PLAZA FL 2|ข้างร้านโมเดิร์นแอร์
13|FHC|203|PLAZA FL 2|ข้างร้านคลีเอท
14|FHC|204|PLAZA FL 2|หน้าลิฟท์ S1
15|FHC|301|PLAZA FL 3|ข้างร้านเสียง
16|FHC|302|PLAZA FL 3|หน้าร้าน Black Canyon
17|FHC|303|PLAZA FL 3|ข้างร้านโคลน
18|FHC|304|PLAZA FL 3|หน้าลิฟท์ S1
19|FHC|401|PLAZA FL 4|หน้าประตู ST1
20|FHC|402|PLAZA FL 4|ทางเข้าห้องน้ำชั้น 4
21|FHC|403|PLAZA FL 4|ในโรงหนังเมเจอร์
22|FHC|404|PLAZA FL 4|หน้าลิฟท์ S1
23|FHC|501|TOWER FL 5|หน้าลิฟท์ S1
24|FHC|601|TOWER FL 6|หน้าลิฟท์ S1
25|FHC|701|TOWER FL 7|หน้าลิฟท์ S1
26|FHC|801|TOWER FL 8|หน้าลิฟท์ S1
27|FHC|901|TOWER FL 9|หน้าลิฟท์ S1
28|FHC|1001|TOWER FL 10|หน้าลิฟท์ S1
29|FHC|1101|TOWER FL 11|หน้าลิฟท์ S1
30|FHC|1201|TOWER FL 12|หน้าลิฟท์ S1
31|FHC|1401|TOWER FL 14|หน้าลิฟท์ S1
32|FHC|1501|TOWER FL 15|หน้าลิฟท์ S1
33|FHC|1601|TOWER FL 16|หน้าลิฟท์ S1
34|FHC|1701|TOWER FL 17|หน้าลิฟท์ S1
35|FHC|1801|TOWER FL 18|หน้าลิฟท์ S1
36|FHC|CP01|CARPARK จขบ.|ลานจอดจักรยานยนต์
37|FHC|CP02|CARPARK G|ลานจอดชั้น G
38|FHC|CP03|CARPARK G.5|ลานจอดชั้น G.5
39|FHC|CP04|CARPARK 1.5 บน|ลานจอดชั้น 1.5 บน
40|FHC|CP05|CARPARK 1.5 ล่าง|ลานจอดชั้น 1.5 ล่าง
41|FHC|CP06|CARPARK 2|ลานจอดชั้น 2
42|FHC|CP07|CARPARK 2|ลานจอดชั้น 2
43|FHC|CP08|CARPARK 2.5 บน|ลานจอดชั้น 2.5 บน
44|FHC|CP09|CARPARK 2.5 บน|ลานจอดชั้น 2.5 บน
45|FHC|CP010|CARPARK 2.5 ล่าง|ลานจอดชั้น 2.5 ล่าง
46|FHC|CP011|CARPARK 2.5 ล่าง|ลานจอดชั้น 2.5 ล่าง
47|FHC|CP012|CARPARK 3|ลานจอดชั้น 3
48|FHC|CP013|CARPARK 3|ลานจอดชั้น 3
49|FHC|CP014|CARPARK 3.5 บน|ลานจอดชั้น 3.5 บน
50|FHC|CP015|CARPARK 3.5 บน|ลานจอดชั้น 3.5 บน
51|FHC|CP016|CARPARK 3.5 ล่าง|ลานจอดชั้น 3.5 ล่าง
52|FHC|CP017|CARPARK 3.5 ล่าง|ลานจอดชั้น 3.5 ล่าง
53|FHC|CP018|CARPARK 3.75|ลานจอดชั้น 3.75
54|FE|FE G01|PLAZA FL G|ในประตูหนีไฟ ST1
55|FE|FE G02|PLAZA FL G|ในประตูหนีไฟ ST1
56|FE|FE G03|PLAZA FL G|ในประตูหนีไฟ ST1
57|FE|FE G04|PLAZA FL G|Take home 2
58|FE|FE G05|PLAZA FL G|Take home 3
59|FE|FE G06|PLAZA FL G|Take home 4
60|FE|EF 101|PLAZA FL 1|ในประตูหนีไฟ ST1
61|FE|EF 102|PLAZA FL 1|ในประตูหนีไฟ ST1
62|FE|EF 103|PLAZA FL 1|ในประตูหนีไฟ ST1
63|FE|EF 201|PLAZA FL 2|ในประตูหนีไฟ ST1
64|FE|EF 202|PLAZA FL 2|ในประตูหนีไฟ ST1
65|FE|EF 203|PLAZA FL 2|ในประตูหนีไฟ ST1
66|FE|EF 301|PLAZA FL 3|ในประตูหนีไฟ ST1
67|FE|EF 302|PLAZA FL 3|ในประตูหนีไฟ ST1
68|FE|EF 303|PLAZA FL 3|ในประตูหนีไฟ ST1
69|FE|EF 401|PLAZA FL 4|ในประตูหนีไฟ ST1
70|FE|EF 402|PLAZA FL 4|ในประตูหนีไฟ ST1
71|FE|EF 403|PLAZA FL 4|ในประตูหนีไฟ ST1
72|FE|EF 601|TOWER FL 6|MDB
73|FE|EF 602|TOWER FL 6|หน้าห้อง CO2
74|FE|EF 603|TOWER FL 6|หน้าห้อง AHU NO.2
75|FE|EF 701|TOWER FL 7|หน้าห้อง AHU NO.1
76|FE|EF 702|TOWER FL 7|หน้าห้อง AHU NO.1
77|FE|EF 703|TOWER FL 7|หน้าห้อง AHU NO.3
78|FE|EF 704|TOWER FL 7|หน้าห้อง AHU NO.3
79|FE|EF 801|TOWER FL 8|หน้าห้อง AHU NO.1
80|FE|EF 802|TOWER FL 8|หน้าห้อง AHU NO.1
81|FE|EF 803|TOWER FL 8|หน้าห้อง AHU NO.3
82|FE|EF 804|TOWER FL 8|หน้าห้อง AHU NO.3
83|FE|EF 901|TOWER FL 9|หน้าห้อง AHU NO.1
84|FE|EF 902|TOWER FL 9|หน้าห้อง AHU NO.1
85|FE|EF 903|TOWER FL 9|หน้าห้อง AHU NO.3
86|FE|EF 904|TOWER FL 9|หน้าห้อง AHU NO.3
87|FE|EF 1001|TOWER FL 10|หน้าห้อง AHU NO.1
88|FE|EF 1002|TOWER FL 10|หน้าห้อง AHU NO.1
89|FE|EF 1003|TOWER FL 10|หน้าห้อง AHU NO.3
90|FE|EF 1004|TOWER FL 10|หน้าห้อง AHU NO.3
91|FE|EF 1101|TOWER FL 11|หน้าห้อง AHU NO.1
92|FE|EF 1102|TOWER FL 11|หน้าห้อง AHU NO.1
93|FE|EF 1103|TOWER FL 11|หน้าห้อง AHU NO.3
94|FE|EF 1104|TOWER FL 11|หน้าห้อง AHU NO.3
95|FE|EF 1201|TOWER FL 12|หน้าห้อง AHU NO.1
96|FE|EF 1202|TOWER FL 12|หน้าห้อง AHU NO.1
97|FE|EF 1203|TOWER FL 12|หน้าห้อง AHU NO.3
98|FE|EF 1204|TOWER FL 12|หน้าห้อง AHU NO.3`
const FIRE_PRESETS = FIRE_RAW.split('\n').map(l=>{const [no,desc,code,loc,room]=l.split('|'); return {no:+no, description:desc, code, location:loc, room}})

// ---------- หัวข้อตรวจ Cooling Tower ----------
const COOLING_GROUPS = [
  {group:'โครงสร้าง', items:[
    {label:'โครงสร้างภายใน', options:['มีการผุกร่อน','เริ่มมีการผุกร่อน','ปกติ']},
    {label:'ทางเดินด้านใน', options:['มีการผุกร่อน','เริ่มมีการผุกร่อน','ปกติ']},
    {label:'Bolts & Nuts', options:['ชำรุด','เริ่มเป็นสนิม','ปกติ']},
    {label:'Float Valve', options:['ชำรุด','ระดับน้ำมีปัญหา','ปกติ']},
    {label:'Ladder', options:['ชำรุด','เริ่มเป็นสนิม','ปกติ']},
    {label:'Fan Deck', options:['ชำรุด','เริ่มเป็นสนิม','ปกติ']},
    {label:'Out Let Pipe', options:['มีการอุดตัน','เริ่มมีสิ่งอุดตัน','ปกติ']},
  ]},
  {group:'ระบบจ่ายน้ำ', items:[
    {label:'อ่างน้ำร้อน', options:['อุดตัน','เริ่มอุดตัน','ปกติ']},
    {label:'Nozzle', options:['ชำรุด','อุดตัน','ปกติ']},
    {label:'Flow Control Valve', options:['ชำรุด','อุดตัน','ปกติ']},
  ]},
  {group:'ถ่ายเทความร้อน', items:[
    {label:'Filling', options:['อุดตันมาก','เริ่มอุดตัน','ปกติ']},
    {label:'Inlet Louver', options:['ชำรุด','จำนวนไม่ครบ','ปกติ']},
  ]},
  {group:'ใบพัด', items:[
    {label:'U-BOLT', options:['ชำรุด','เริ่มชำรุด','ปกติ']},
    {label:'สั่นสะเทือน', options:['มาก','สั่นบ้างเล็กน้อย','ปกติ']},
    {label:'มีเสียงดัง', options:['มี','ไม่มี']},
  ]},
  {group:'มอเตอร์', items:[
    {label:'สั่นสะเทือน', options:['มาก','สั่นเล็กน้อย','ปกติ']},
    {label:'ความร้อน', options:['สูงผิดปกติ','ปกติ']},
    {label:'มีเสียงดัง', options:['มี','ไม่มี']},
  ]},
]

// ===== QR HELPERS (ไม่ต้องติดตั้งไลบรารีเพิ่ม) =====
// ---------- 2. QR helpers ----------
const getAppBase = () => {
  if (typeof window === 'undefined') return ''
  return window.location.origin + window.location.pathname
}
const buildMachineLink = (base, systemKey, machineNo) => {
  const b = (base || getAppBase()).replace(/\/$/, '')
  return `${b}?system=${encodeURIComponent(systemKey)}&machine=${encodeURIComponent(machineNo)}`
}
const qrImageUrl = (link) => `https://api.qrserver.com/v1/create-qr-code/?size=240x240&margin=12&data=${encodeURIComponent(link)}`
// รวมทุกเบอร์เครื่อง 1-8 ไว้สร้าง QR
const ALL_QR_ITEMS = [
  ...COOLING_PRESETS.map(p => ({systemKey:'air', systemNo:'1', systemName:'Cooling Tower', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.cold||[]).map(p => ({systemKey:'cold', systemNo:'2', systemName:'COLD WATER PUMP', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.wastewater||[]).map(p => ({systemKey:'wastewater', systemNo:'3', systemName:'PUMP น้ำเสีย', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.booster||[]).map(p => ({systemKey:'booster', systemNo:'4', systemName:'BOOSTER PUMP', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.sump||[]).map(p => ({systemKey:'sump', systemNo:'5', systemName:'บ่อ SUMP', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.sanitary||[]).map(p => ({systemKey:'sanitary', systemNo:'5', systemName:'PUMP น้ำท่า', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...(PUMP_PRESETS.fan||[]).map(p => ({systemKey:'fan', systemNo:'6', systemName:'พัดลมดูดอากาศ / อัดอากาศ', machineNo:p.machineNo, model:p.model||'', location:p.location})),
  ...(PUMP_PRESETS.cdp||[]).map(p => ({systemKey:'cdp', systemNo:'7', systemName:'PUMP CDP, PCHP, SCHP', machineNo:p.machineNo, model:p.model, location:p.location})),
  ...FIRE_PRESETS.map(p => ({systemKey:'fire', systemNo:'8', systemName:'ตู้ FHC และ ถังดับเพลิง', machineNo:p.code, model:p.description, location:`${p.location} - ${p.room}`})),
]

function compressImage(file){
  return new Promise((resolve,reject)=>{
    const img = new Image()
    const url = URL.createObjectURL(file)
    img.onload = ()=>{
      const max = 1024
      let w = img.naturalWidth, h = img.naturalHeight
      if(w>max || h>max){ const r = Math.min(max/w, max/h); w=Math.round(w*r); h=Math.round(h*r) }
      const c = document.createElement('canvas'); c.width=w; c.height=h
      c.getContext('2d').drawImage(img,0,0,w,h)
      c.toBlob(b=>{ URL.revokeObjectURL(url); resolve(new File([b], file.name.replace(/\.[^.]+$/,'')+'.jpg',{type:'image/jpeg'})) }, 'image/jpeg', 0.82)
    }
    img.onerror = reject
    img.src = url
  })
}

const photoFingerprint = (f) => f ? `${f.name}|${f.size}|${f.lastModified}` : ''
// ---------- 3. กล่องแนบรูป ----------
function PhotoBox({photos, setPhotos}){
  const fileRef = useRef(null)
  const videoRef = useRef(null)
  const [camOn,setCamOn] = useState(false)
  const [camErr,setCamErr] = useState('')
  const [stream,setStream] = useState(null)
  const addFiles = async (list)=>{
    const arr = Array.from(list||[])
    for(const f of arr){
      try{ const small = f.type.startsWith('image/') ? await compressImage(f) : f
        const preview = URL.createObjectURL(small)
        setPhotos(prev=>[...prev, {file:small, preview, name:small.name}])
      }catch{ setPhotos(prev=>[...prev,{file:f, preview:URL.createObjectURL(f), name:f.name}]) }
    }
  }
  const startCam = async ()=>{
    setCamErr('')
    try{
      const s = await navigator.mediaDevices.getUserMedia({video:{facingMode:'environment'}, audio:false})
      setStream(s); setCamOn(true)
      setTimeout(()=>{ if(videoRef.current){ videoRef.current.srcObject=s; videoRef.current.play().catch(()=>{}) } },80)
    }catch(e){ setCamErr('เปิดกล้องไม่ได้: '+ (e?.message||e) + ' — ลองใช้ปุ่มเลือกจากไฟล์รูปแทน หรือตรวจว่าอนุญาตกล้องในเบราว์เซอร์แล้ว') }
  }
  const stopCam = ()=>{ stream?.getTracks().forEach(t=>t.stop()); setStream(null); setCamOn(false) }
  const snap = ()=>{
    const v = videoRef.current; if(!v) return
    const c = document.createElement('canvas'); c.width=v.videoWidth||1280; c.height=v.videoHeight||720
    c.getContext('2d').drawImage(v,0,0,c.width,c.height)
    c.toBlob(async b=>{
      const f = new File([b],'camera.jpg',{type:'image/jpeg'})
      const small = await compressImage(f)
      setPhotos(prev=>[...prev,{file:small, preview:URL.createObjectURL(small), name:'camera.jpg'}])
      stopCam()
    },'image/jpeg',0.85)
  }
  useEffect(()=>()=>{ stream?.getTracks().forEach(t=>t.stop()) },[stream])
  return <div className="card">
    <b>แนบรูปถ่าย (ใช้ได้จริงบนเว็บ https)</b>
    <p className="small">กด ถ่ายรูปจากกล้อง จะเด้งไปแอปกล้องของเครื่องบนมือถือ หรือกด เลือกจากไฟล์รูป ก็ได้ รูปจะถูกอัปโหลดขึ้น Google Sheets Storage ตอนกดบันทึก</p>
    <div className="row">
      <button type="button" className="btn btn-red" onClick={()=>fileRef.current?.click()}>เลือกจากไฟล์รูป</button>
      <button type="button" className="btn btn-ghost" onClick={camOn?stopCam:startCam}>{camOn?'ปิดกล้อง':'ถ่ายรูปจากกล้อง'}</button>
    </div>
    <input ref={fileRef} type="file" accept="image/*" multiple style={{display:'none'}} onChange={e=>{addFiles(e.target.files); e.target.value=''}} />
    <label className="btn btn-line" style={{display:'block',textAlign:'center',marginTop:8,cursor:'pointer'}}>📷 เปิดแอปกล้องของเครื่อง (แนะนำบนมือถือ)
      <input type="file" accept="image/*" capture="environment" style={{display:'none'}} onChange={e=>{addFiles(e.target.files); e.target.value=''}} />
    </label>
    {camErr && <div className="err">{camErr}</div>}
    {camOn && <div style={{marginTop:10}}><video ref={videoRef} playsInline muted style={{width:'100%',borderRadius:12,background:'#000'}} /><button type="button" className="btn btn-red" style={{marginTop:8,width:'100%'}} onClick={snap}>กดถ่ายภาพนี้</button></div>}
    {photos.length>0 && <div className="photo-grid" style={{marginTop:12}}>{photos.map((p,i)=><div key={i} style={{position:'relative'}}><img src={p.preview} alt="" /><button type="button" onClick={()=>setPhotos(prev=>prev.filter((_,j)=>j!==i))} style={{position:'absolute',top:6,right:6,background:'#c8102e',color:'#fff',border:0,borderRadius:999,padding:'4px 8px'}}>ลบ</button><div className="small">{p.name}</div></div>)}</div>}
  </div>
}

// ---------- กล่องลายเซ็น ----------
function SigPad({value, onChange, label}){
  const ref = useRef(null); const drawing = useRef(false); const pts = useRef([])
  useEffect(()=>{ if(value && ref.current){ const ctx=ref.current.getContext('2d'); ctx.clearRect(0,0,720,260); const img=new Image(); img.onload=()=>ctx.drawImage(img,0,0,720,260); img.src=value } },[value])
  const pos = (e)=>{ const r=ref.current.getBoundingClientRect(); const t=e.touches?.[0]||e; return {x:(t.clientX-r.left)/r.width*720, y:(t.clientY-r.top)/r.height*260} }
  const start=(e)=>{ e.preventDefault(); drawing.current=true; pts.current=[pos(e)] }
  const move=(e)=>{ if(!drawing.current) return; e.preventDefault(); const p=pos(e); const ctx=ref.current.getContext('2d'); ctx.strokeStyle='#0f172a'; ctx.lineWidth=3; ctx.lineCap='round'; const prev=pts.current[pts.current.length-1]; ctx.beginPath(); ctx.moveTo(prev.x,prev.y); ctx.lineTo(p.x,p.y); ctx.stroke(); pts.current.push(p) }
  const end=()=>{ if(!drawing.current) return; drawing.current=false; onChange(ref.current.toDataURL('image/png')) }
  return <div className="field"><label>{label}</label><canvas ref={ref} width={720} height={260} style={{width:'100%',height:110,border:'1px solid #e2e8f0',borderRadius:10,background:'#fff',touchAction:'none'}} onPointerDown={start} onPointerMove={move} onPointerUp={end} onPointerLeave={end} /><button type="button" className="btn btn-ghost" style={{marginTop:6}} onClick={()=>{ const c=ref.current; c.getContext('2d').clearRect(0,0,720,260); onChange('') }}>ล้างลายเซ็น</button></div>
}

function SettingsModal({version, user, hasSheets, onClose, accounts, onAddUser, onDeleteUser}){
  const [newName,setNewName] = useState(''); const [newPass,setNewPass] = useState('123456'); const [newRole,setNewRole] = useState('tech')
  return <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.5)',zIndex:50,overflow:'auto',padding:12}} onClick={onClose}><div className="card" style={{maxWidth:420,margin:'60px auto'}} onClick={e=>e.stopPropagation()}>
    <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}><h3>⚙️ ตั้งค่า</h3><button className="btn btn-ghost" onClick={onClose}>ปิด</button></div>
    <div style={{marginTop:12,lineHeight:2.1}}>
      <div><b>เวอร์ชันล่าสุด:</b> {version}</div>
      <div><b>ผู้ใช้:</b> {user?.name||user?.email||'-'}</div>
      <div><b>การเชื่อมต่อ:</b> {hasSheets?'เชื่อม Cloud แล้ว':'โหมดทดลอง'}</div>
    </div>
    {user?.role==='admin' && <div style={{marginTop:14,borderTop:'1px dashed #cbd5e1',paddingTop:12}}>
      <h4 style={{margin:'0 0 8px'}}>👥 ผู้ใช้งาน (แอดมินเท่านั้น)</h4>
      {(accounts||[]).map(u=><div key={u.name} style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:8,padding:'7px 0',borderBottom:'1px solid #eef2f7'}}><span><b>{u.name}</b> <span className="small">{u.role==='admin'?'แอดมิน':'ช่าง'}</span></span><button type="button" className="btn btn-ghost" style={{color:'#c8102e',fontSize:12}} disabled={u.name===user?.name} onClick={()=>onDeleteUser(u.name)}>ลบผู้ใช้</button></div>)}
      <div className="field" style={{marginTop:12}}><label>ชื่อผู้ใช้ใหม่</label><input value={newName} onChange={e=>setNewName(e.target.value)} placeholder="เช่น สมชาย" /></div>
      <div className="field"><label>รหัสผ่าน</label><input value={newPass} onChange={e=>setNewPass(e.target.value)} /></div>
      <div className="field"><label>สิทธิ์</label><select value={newRole} onChange={e=>setNewRole(e.target.value)}><option value="tech">ช่าง</option><option value="admin">แอดมิน</option></select></div>
      <button type="button" className="btn btn-red" style={{width:'100%',padding:12}} onClick={async()=>{ if(await onAddUser(newName,newPass,newRole)){ setNewName(''); setNewPass('123456'); setNewRole('tech') } }}>➕ เพิ่มผู้ใช้งาน</button>
    </div>}
  </div></div>
}
function BottomNav({view, setView, admin, onLogout, onRefresh}){
  const items = [['dashboard','🏠','หน้าหลัก'],['pending','⏳','รออนุมัติ'], ...(admin ? [['qr','📷','QR Code'],['history','📁','ประวัติ']] : [])]
  if(onLogout) items[0] = ['logout','🚪','ออกจากระบบ']
  return <nav className="nav">{items.map(([k,icon,text])=><button key={k} className={view===k?'active':''} onClick={()=>k==='logout' ? onLogout() : setView(k)}><span>{icon}</span>{text}</button>)}<button onClick={onRefresh}><span>🔄</span>รีเฟรช</button></nav>
}

// ---------- กราฟความคืบหน้าเดือนนี้ ----------
function Progress({records}){
  const now = nowDateTimeLocal().slice(0,7)
  const [month,setMonth] = useState(now)
  const status = (n,total) => n>=total ? 'full' : month<now ? (n ? 'part' : 'none') : (n ? 'doing' : 'wait')
  const done = new Set()
  const monthOf = (r) => { for(const v of [r.data?.date, r.date, r.month, r.created_at]){ if(!v) continue; const s=String(v).trim(); let m=s.match(/^(\d{4})-(\d{2})/); if(m){ let y=+m[1]; if(y>2400) y-=543; return y+'-'+m[2] } m=s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/); if(m){ let y=+m[3]; if(y>2400) y-=543; return y+'-'+String(m[2]).padStart(2,'0') } const dd=new Date(s); if(!isNaN(dd)) return dd.getFullYear()+'-'+String(dd.getMonth()+1).padStart(2,'0') } return '' }
  const sysKeyOf = (r) => SYSTEMS.some(s=>s.key===r.system_key) ? r.system_key : (SYSTEMS.find(s=>s.name===r.system_name)?.key || r.system_key)
  records.filter(r=>monthOf(r)===month).forEach(r=>{
    const d = r.data||{}
    const rows = d.coolingRows?.length ? d.coolingRows : (d.rows?.length ? d.rows : (r.rows||r.coolingRows||[]))
    rows.forEach(x=>{ const m = String(x.machineNo||x.code||'').trim().toUpperCase(); if(m) done.add(sysKeyOf(r)+'|'+m) })
  })
  const bars = SYSTEMS.map(s=>{
    const items = ALL_QR_ITEMS.filter(i=>i.systemKey===s.key)
    const n = items.filter(i=>done.has(s.key+'|'+String(i.machineNo).trim().toUpperCase())).length
    return {key:s.key, name:s.name, n, total:items.length}
  })
  const n = bars.reduce((a,b)=>a+b.n,0), total = ALL_QR_ITEMS.length
  const pct = total ? (n && n*100/total<10 ? (n*100/total).toFixed(1) : Math.floor(n*100/total)) : 0
  return <section className="card progress">
    <h2>ความคืบหน้าของงาน</h2>
    <input type="month" aria-label="เลือกเดือน" value={month} max={now} onChange={e=>setMonth(e.target.value||now)} />
    <div className="legend"><span className="full">ครบแล้ว</span>{month<now ? <><span className="part">ไม่ครบ</span><span className="none">ไม่ได้ตรวจ</span></> : <><span className="doing">กำลังตรวจ</span><span className="wait">ยังไม่เริ่ม</span></>}</div>
    <div className="progress-body">
      <div>
        <div className="donut" role="img" aria-label={`ตรวจแล้ว ${pct}%`} style={{background:`conic-gradient(var(--green) ${n*360/(total||1)}deg, #e6eaf0 0)`}}><div><b>{pct}%</b>ตรวจแล้ว</div></div>
        <p className="small">ตรวจแล้ว {n} จาก {total} จุด<br/>คงเหลือ {total-n} จุด</p>
      </div>
      <div className="bars">{bars.map(b=><div key={b.key} className={status(b.n,b.total)}>
        <div className="bar-label"><span>{b.name}</span><b>{b.n}/{b.total}</b></div>
        <div className="bar"><i style={{width:`${b.total ? b.n*100/b.total : 0}%`}} /></div>
      </div>)}</div>
    </div>
  </section>
}

// ---------- รูปเครื่อง: ใช้ public/machines/<key>.jpg ถ้ามี ไม่มีใช้ภาพวาด ----------
const hPump = c => <g><path d="M6 52h52v5H6z" fill="#475569"/><rect x="26" y="28" width="30" height="20" rx="4" fill={c}/><path d="M32 28v20M38 28v20M44 28v20M50 28v20" stroke="#fff" strokeOpacity=".5" strokeWidth="2"/><circle cx="17" cy="38" r="12" fill={c}/><circle cx="17" cy="38" r="4" fill="#fff"/><path d="M12 14h10v13H12z" fill="#64748b"/><path d="M10 12h14v4H10zM30 48h4v4h-4zM46 48h4v4h-4z" fill="#334155"/></g>
const vPump = c => <g><path d="M14 54h36v5H14z" fill="#475569"/><rect x="22" y="6" width="20" height="18" rx="3" fill={c}/><path d="M27 6v18M32 6v18M37 6v18" stroke="#fff" strokeOpacity=".5" strokeWidth="2"/><rect x="25" y="24" width="14" height="22" fill="#94a3b8"/><path d="M25 30h14M25 36h14M25 42h14" stroke="#475569"/><path d="M6 46h52v8H6z" fill="#64748b"/></g>
const subPump = c => <g><path d="M4 36q7-4 14 0t14 0 14 0 14 0v24H4z" fill="#bae6fd"/><path d="M32 22V6h20v6H38v10z" fill="#64748b"/><rect x="22" y="20" width="22" height="30" rx="8" fill={c}/><path d="M18 48h30v8H18z" fill="#334155"/></g>
const MACHINE_ART = {
  air: <g><path d="M12 24h40l6 34H6z" fill="#94a3b8"/><path d="M14 36h36M12 43h40M10 50h44" stroke="#fff" strokeWidth="3"/><path d="M20 12h24l3 12H17z" fill="#64748b"/><path d="M18 9h28v4H18z" fill="#334155"/></g>,
  cold: hPump('#2563eb'), wastewater: subPump('#92602a'), booster: vPump('#0f766e'), sump: subPump('#475569'), sanitary: vPump('#2563eb'), cdp: hPump('#15803d'),
  fan: <g><rect x="6" y="8" width="52" height="48" rx="6" fill="#64748b"/><circle cx="32" cy="32" r="20" fill="#e2e8f0"/><path d="M32 32q-4-18 8-17t-8 17q18-4 17 8t-17-8q4 18-8 17t8-17q-18 4-17-8t17 8z" fill="#1e3a5f"/><circle cx="32" cy="32" r="4" fill="#f59e0b"/></g>,
  fire: <g><rect x="4" y="8" width="30" height="50" rx="3" fill="#b91c1c"/><circle cx="19" cy="30" r="10" fill="none" stroke="#fff" strokeWidth="4"/><rect x="40" y="22" width="18" height="36" rx="7" fill="#dc2626"/><path d="M45 14h8v8h-8z" fill="#334155"/><path d="M45 16q-8 0-7 16" fill="none" stroke="#111827" strokeWidth="3"/><path d="M43 34h12v8H43z" fill="#fff"/></g>,
}
function MachinePic({k, name}){
  const [noPhoto,setNoPhoto] = useState(false)
  return <span className="system-icon">{noPhoto
    ? <svg viewBox="0 0 64 64" role="img" aria-label={name}>{MACHINE_ART[k]}</svg>
    : <img src={`/machines/${k}.jpg`} alt={name} onError={()=>setNoPhoto(true)} />}</span>
}

// ---------- ภาพหน้าล็อกอิน: ใช้ public/hero.jpg ถ้ามี ไม่มีใช้ภาพวาด ----------
function LoginArt(){
  const [noPhoto,setNoPhoto] = useState(false)
  if(!noPhoto) return <img className="login-art" src="/hero.jpg" alt="งานซ่อมบำรุงอาคาร" onError={()=>setNoPhoto(true)} />
  const gear = (x,y,r,c) => <g transform={`translate(${x} ${y})`}><circle r={r} fill="none" stroke={c} strokeWidth={r*.35}/><circle r={r*1.25} fill="none" stroke={c} strokeWidth={r*.28} strokeDasharray={`${r*.45} ${r*.532}`}/></g>
  return <svg className="login-art" viewBox="0 0 400 300" role="img" aria-label="ช่างซ่อมบำรุงอาคาร">
    <circle cx="200" cy="150" r="135" fill="#22345c"/>
    {gear(84,82,30,'#f59e0b')}{gear(132,46,17,'#94a3b8')}
    <path d="M262 270V70h92v200" fill="#3b5182"/>
    <path d="M276 90h18v18h-18zM320 90h18v18h-18zM276 126h18v18h-18zM320 126h18v18h-18zM276 162h18v18h-18zM320 162h18v18h-18z" fill="#bae6fd"/>
    <path d="M40 270h320" stroke="#94a3b8" strokeWidth="6" strokeLinecap="round"/>
    <path d="M150 190l-8 78h22l14-55 14 55h22l-8-78z" fill="#1e40af"/>
    <path d="M140 128q38-22 76 0l-6 66h-64z" fill="#f97316"/>
    <path d="M146 160h64" stroke="#fef08a" strokeWidth="7"/>
    <path d="M214 134l30 22 20-34" fill="none" stroke="#f97316" strokeWidth="17" strokeLinecap="round" strokeLinejoin="round"/>
    <path d="M143 134l-20 48" stroke="#f97316" strokeWidth="17" strokeLinecap="round"/>
    <path d="M262 126l14-30" stroke="#e2e8f0" strokeWidth="9" strokeLinecap="round"/>
    <path d="M268 80a15 15 0 1 0 22 10" fill="none" stroke="#e2e8f0" strokeWidth="8"/>
    <circle cx="178" cy="92" r="24" fill="#f2c29b"/>
    <path d="M150 87a28 28 0 0 1 56 0z" fill="#facc15"/><path d="M144 87h68" stroke="#facc15" strokeWidth="7" strokeLinecap="round"/>
    <rect x="90" y="228" width="54" height="40" rx="5" fill="#dc2626"/><path d="M104 228v-10h26v10" fill="none" stroke="#dc2626" strokeWidth="6"/><path d="M90 244h54" stroke="#fff" strokeWidth="3"/>
  </svg>
}

// ---------- 4. App หลัก ----------
export default function App(){
  const [user,setUser] = useState(null)
  const [justSaved,setJustSaved] = useState(false)
  function logout(){
    setUser(null); setJustSaved(false); setView('login'); setMsg(''); setDetail(null); setAuthPass(''); setHighlightMachine('')
    window.history.replaceState(null, '', window.location.pathname)
  }
  useEffect(()=>{
    document.querySelectorAll('.tablewrap table').forEach(t=>{
      const heads = [...t.querySelectorAll('thead th')].map(h=>h.textContent)
      t.querySelectorAll('tbody tr').forEach(tr=>[...tr.children].forEach((td,i)=>td.setAttribute('data-label', heads[i]||'')))
    })
  })
  const canSeeLeadAndSig = user?.role==='admin'
  const [leadChecker,setLeadChecker] = useState('กวิน')
  const [selectedIds,setSelectedIds] = useState([])
  const [approveDone,setApproveDone] = useState(false)
  const [leadSig2,setLeadSig2] = useState('')
  const getStatus = (r) => { const s = r?.data?.status || r?.status; if(s==='เสร็จงาน' || s==='อนุมัติแล้ว') return 'อนุมัติแล้ว'; if(s==='รอหัวหน้าตรวจสอบ' || s==='รออนุมัติ') return 'รออนุมัติ'; return ((r?.data?.sig2 || r?.sig2) ? 'อนุมัติแล้ว' : 'รออนุมัติ') }
  async function approveByLead(rec){
    if(!leadSig2) return alert('กวินต้องเซ็นลายเซ็นผู้ตรวจสอบก่อนกดปิดงาน')
    const checkerName = (leadChecker||'กวิน').trim()
    const newData = {...(rec.data||{}), checker:checkerName, sig2:leadSig2, status:'อนุมัติแล้ว'}
    const newRec = {...rec, checker:checkerName, status:'อนุมัติแล้ว', data:newData}
    if(hasSheets){ const r2 = await sheetApi('save', {record:newRec}); if(!r2?.ok){ alert('อนุมัติไม่สำเร็จ — บันทึกลง Sheets ไม่ได้ งานนี้ยังเป็นรออนุมัติอยู่ ลองใหม่อีกครั้ง'); return } }
    try{ const all = JSON.parse(localStorage.getItem('supreme_records')||'[]'); const found = all.some(x=>x.id===rec.id); const next = found ? all.map(x=> x.id===rec.id ? newRec : x) : [...all, newRec]; localStorage.setItem('supreme_records', JSON.stringify(next)) }catch{}
    setRecords(prev=>prev.map(x=> x.id===rec.id ? newRec : x))
    setLeadSig2(''); setMsg('อนุมัติเรียบร้อย — สถานะเป็น อนุมัติแล้ว'); setApproveDone(true)
  }
  async function approveSelected(){
    if(selectedIds.length===0) return alert('ยังไม่ได้เลือกงาน — ติ๊กถูกหน้างานที่ต้องการอนุมัติก่อน หรือกด เลือกทั้งหมด')
    if(!leadSig2) return alert('กวินต้องเซ็นลายเซ็นผู้ตรวจสอบก่อนกดอนุมัติทั้งหมด')
    const checkerName = (leadChecker||'กวิน').trim()
    const targets = records.filter(r=>selectedIds.includes(r.id))
    const nextRecs = targets.map(rec=>{ const newData = {...(rec.data||{}), checker:checkerName, sig2:leadSig2, status:'อนุมัติแล้ว'}; return {...rec, checker:checkerName, status:'อนุมัติแล้ว', data:newData} })
    if(hasSheets){ for(const nr of nextRecs){ let ok2=false; try{ const rr = await sheetApi('save', {record:nr}); ok2 = !!rr?.ok }catch{ ok2=false } if(!ok2){ alert('อนุมัติไม่สำเร็จ — บันทึกลง Sheets ไม่ได้ งานที่เหลือยังเป็นรออนุมัติอยู่ ลองใหม่อีกครั้ง'); return } } }
    try{ const all = JSON.parse(localStorage.getItem('supreme_records')||'[]'); const byId = new Map(all.map(x=>[x.id,x])); nextRecs.forEach(nr=>byId.set(nr.id, nr)); localStorage.setItem('supreme_records', JSON.stringify([...byId.values()])) }catch{}
    setRecords(prev=>prev.map(x=>{ const f = nextRecs.find(n=>n.id===x.id); return f||x }))
    setSelectedIds([]); setLeadSig2(''); setMsg(`อนุมัติเรียบร้อย ${nextRecs.length} งาน — สถานะเป็น อนุมัติแล้วทั้งหมด`); setApproveDone(true)
  }

  const [view,setView] = useState('login')
  const qrFileRef = useRef(null)
  const [showScanner,setShowScanner] = useState(false)
  const [targetSystemForScan,setTargetSystemForScan] = useState('')
  const [showScanHelp,setShowScanHelp] = useState(false)
  const [manualSystem,setManualSystem] = useState('booster')
  const [manualMachine,setManualMachine] = useState('BP-02')
  const [manualCode,setManualCode] = useState('')
  const [scanErr,setScanErr] = useState('')
  const scannerVideoRef = useRef(null)
  const scannerStreamRef = useRef(null)
  const scannerRafRef = useRef(null)
  function stopScanner(){ try{ if(scannerRafRef.current) cancelAnimationFrame(scannerRafRef.current) }catch{}; try{ scannerStreamRef.current?.getTracks()?.forEach(tr=>tr.stop()) }catch{}; scannerStreamRef.current=null }
  async function startScannerCamera(){
    setScanErr('')
    try{
      const stream = await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}}, audio:false})
      scannerStreamRef.current = stream
      const v = scannerVideoRef.current
      if(v){ v.srcObject = stream; await v.play().catch(()=>{}) }
      const BD = window.BarcodeDetector
      if(BD){
        const detector = new BD({formats:['qr_code']})
        const loop = async ()=>{
          if(!scannerStreamRef.current) return
          try{ const codes = await detector.detect(v); if(codes?.length){ const txt=codes[0].rawValue; setShowScanner(false); stopScanner(); setTimeout(()=>handleScannedText2(txt),100); return } }catch{}
          scannerRafRef.current = requestAnimationFrame(()=>setTimeout(loop,300))
        }
        loop()
      } else {
        setScanErr('เครื่องนี้สแกนสดไม่ได้ (iPhone) — กดปุ่ม “ถ่ายรูป QR แทน” ด้านล่าง')
      }
    }catch(e){ setScanErr('เปิดกล้องสดไม่ได้ — ต้องกดอนุญาตให้เว็บใช้กล้องก่อน หรือกด “ถ่ายรูป QR แทน” ด้านล่าง') }
  }
  useEffect(()=>{ if(showScanner){ startScannerCamera() } else { stopScanner() } }, [showScanner])
  async function handleQrPhoto(e){
    const f = e.target.files?.[0]; if(!f) return
    try{
      if(!window.jsQR){
        await new Promise((res,rej)=>{ const s=document.createElement('script'); s.src='https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js'; s.onload=res; s.onerror=rej; document.head.appendChild(s) })
      }
      const imgURL = URL.createObjectURL(f)
      const img = new Image(); img.src = imgURL
      await new Promise((res,rej)=>{ img.onload=res; img.onerror=rej })
      const canvas = document.createElement('canvas'); canvas.width = img.naturalWidth; canvas.height = img.naturalHeight
      const ctx = canvas.getContext('2d'); ctx.drawImage(img,0,0)
      const imgData = ctx.getImageData(0,0,canvas.width,canvas.height)
      const code = window.jsQR(imgData.data, canvas.width, canvas.height, {inversionAttempts:'attemptBoth'})
      URL.revokeObjectURL(imgURL)
      if(code?.data){ handleScannedText2(code.data) } else { alert('อ่าน QR จากรูปไม่ได้ — ถ่ายให้ QR อยู่กลางรูป ชัดๆ ไม่สะท้อนแสง แล้วถ่ายใหม่\n\nหรือเปิดแอปกล้องมือถือสแกน QR ที่ติดหน้าเครื่องโดยตรง แล้วกดลิงก์ที่เด้งขึ้นมา') }
    }catch(err){ alert('อ่าน QR ไม่ได้ — เปิดแอปกล้องมือถือสแกน QR ที่ติดหน้าเครื่องโดยตรง แล้วกดลิงก์ที่เด้งขึ้นมา') }
    e.target.value=''
  }
  function handleScannedText2(txt){
    const s = String(txt||'').trim(); if(!s) return
    try{ if(s.includes('system=') && s.includes('machine=')){ const u = new URL(s, window.location.origin); const sys=u.searchParams.get('system'); const mac=u.searchParams.get('machine'); if(sys&&mac){ setTimeout(()=>startSystem(sys,mac),100); return } } }catch{}
    const found = (typeof ALL_QR_ITEMS!=='undefined' ? ALL_QR_ITEMS : []).find(x=>x.machineNo===s)
    if(found){ setTimeout(()=>startSystem(found.systemKey, found.machineNo),100); return }
    alert('สแกนได้: '+s+'\nแต่หาเบอร์เครื่องนี้ไม่เจอ — สแกน QR ที่ติดหน้าเครื่องอีกครั้ง')
  }
  const [authMode,setAuthMode] = useState('login')
  const [authEmail,setAuthEmail] = useState('')
  const [authPass,setAuthPass] = useState('')
  const [authName,setAuthName] = useState('')
  const [authErr,setAuthErr] = useState('')
  const [authMsg,setAuthMsg] = useState('')
  const [records,setRecords] = useState([])
  const [systemKey,setSystemKey] = useState('')
  const [search,setSearch] = useState('')
  const [filterSys,setFilterSys] = useState('all')
  const [filterResult,setFilterResult] = useState('all')
  const [showSettings,setShowSettings] = useState(false)
  const [exportSys,setExportSys] = useState('all')
  const [detail,setDetail] = useState(null)
  const [msg,setMsg] = useState('')
  const [saveErr,setSaveErr] = useState('')
  const [isSaving,setIsSaving] = useState(false)
  const [refreshing,setRefreshing] = useState(false)
  const [qrBase,setQrBase] = useState('')
  const [qrSearch,setQrSearch] = useState('')
  const [qrFilter,setQrFilter] = useState('all')
  const [qrPrintSel,setQrPrintSel] = useState({})
  const [qrPerPage,setQrPerPage] = useState(12)
  const [managedUsers,setManagedUsers] = useState(()=>{ try{ const m=JSON.parse(localStorage.getItem('supreme_managed_users')||'null'); if(m) return {custom:m.custom||[],deleted:m.deleted||[]}; const old=JSON.parse(localStorage.getItem('supreme_users')||'[]'); return {custom:old.map(u=>({name:u.name,pass:u.pass,role:(u.name==='กวิน'||u.name==='พงพันธ์')?'admin':'tech'})),deleted:[]} }catch{ return {custom:[],deleted:[]} } })
  useEffect(()=>{ (async()=>{ const j=await sheetApi('listUsers'); if(j?.ok && j.managed){ setManagedUsers({custom:j.managed.custom||[],deleted:j.managed.deleted||[]}); try{ localStorage.setItem('supreme_managed_users',JSON.stringify(j.managed)) }catch{} } })() },[])
  const effectiveAccounts = () => { const del=new Set(managedUsers.deleted||[]); const map=new Map(); TECH_ACCOUNTS.forEach(u=>{ if(!del.has(u.name)) map.set(u.name,u) }); (managedUsers.custom||[]).forEach(u=>{ if(u.name && !del.has(u.name)) map.set(u.name,u) }); return [...map.values()] }
  async function saveManagedUsers(next){ setManagedUsers(next); try{ localStorage.setItem('supreme_managed_users',JSON.stringify(next)) }catch{}; const j=await sheetApi('saveUsers',{managed:next}); if(!j?.ok) alert('บันทึกในเครื่องนี้แล้ว แต่ยังซิงก์ไป Google Sheets ไม่ได้ — ต้องอัปเดต Apps Script เป็นไฟล์ใหม่ก่อน ช่างเครื่องอื่นถึงจะเห็นผู้ใช้ที่เพิ่ม/ลบ'); return j?.ok }
  async function adminAddUser(name,pass,role){ name=(name||'').trim(); if(!name||!pass){ alert('ใส่ชื่อผู้ใช้และรหัสผ่านก่อน'); return false } if(effectiveAccounts().some(u=>u.name===name)){ alert('มีชื่อผู้ใช้นี้อยู่แล้ว'); return false } const next={custom:[...(managedUsers.custom||[]).filter(u=>u.name!==name),{name,pass,role:role==='admin'?'admin':'tech'}],deleted:(managedUsers.deleted||[]).filter(n=>n!==name)}; await saveManagedUsers(next); alert('เพิ่มผู้ใช้ '+name+' แล้ว'); return true }
  async function adminDeleteUser(name){ if(name===user?.name){ alert('ลบผู้ใช้ที่กำลังล็อกอินอยู่ไม่ได้'); return } if(!confirm('ลบผู้ใช้ '+name+' ? ชื่อนี้จะล็อกอินไม่ได้อีก')) return; const next={custom:(managedUsers.custom||[]).filter(u=>u.name!==name),deleted:[...new Set([...(managedUsers.deleted||[]),name])]}; await saveManagedUsers(next); alert('ลบผู้ใช้ '+name+' แล้ว') }
  const [highlightMachine,setHighlightMachine] = useState('')
  const [date,setDate] = useState(nowDateTimeLocal())
  const [inspector,setInspector] = useState('')
  const [checker,setChecker] = useState('')
  const [project,setProject] = useState('อาคารสุพรีม')
  const [location,setLocation] = useState('')
  const [model,setModel] = useState('')
  const [ctCount,setCtCount] = useState('')
  const [design,setDesign] = useState({flow:'',hot:'',cold:'',wet:''})
  const [reducer,setReducer] = useState('')
  const [belt,setBelt] = useState({type:'',model:'',ratio:'',check:'',pulley:'',grease:'',noise:''})
  const [gear,setGear] = useState({model:'',ratio:'',level:'',oil:'',noise:''})
  const [fanInfo,setFanInfo] = useState({model:'',blades:'',angle:''})
  const [coolingRes,setCoolingRes] = useState({})
  const [note,setNote] = useState('')
  const [photos,setPhotos] = useState([])
  const [sig1,setSig1] = useState('')
  const [sig2,setSig2] = useState('')
  const [pumpRows,setPumpRows] = useState([{}])
  const [coolingRows,setCoolingRows] = useState([{}])
  const [coolingAddNo,setCoolingAddNo] = useState('')
  const [fireRows,setFireRows] = useState([{}])
  const [fireAddCode,setFireAddCode] = useState('')
  const missingPhotoRowIndex = (rows) => (rows||[]).findIndex(r => !r.photo && !r.photo_url)
  const hasDupPhoto = (rows) => { const seen = new Set(); for(const r of (rows||[])){ const fp = r.photoFingerprint || ''; if(fp){ if(seen.has(fp)) return true; seen.add(fp) } } return false }
  const tryAddRow = (rows, setRows, makeEmpty) => { const miss = missingPhotoRowIndex(rows); if(miss !== -1){ const no = rows[miss]?.machineNo || rows[miss]?.code || ''; setSaveErr(`แนบรูปแถวที่ ${miss+1}${no ? ' ('+no+')' : ''} ก่อน ถึงจะเพิ่มแถวที่ ${rows.length+1} ได้ — 1 เครื่อง = 1 รูป`); return false } setRows(prev => [...prev, makeEmpty()]); return true }
  async function onRowPhoto(rows, setRows, idx, file){ if(!file) return; const fp = photoFingerprint(file); if((rows||[]).some((r,i)=> i!==idx && r.photoFingerprint === fp)){ setSaveErr('รูปนี้ใช้ไปแล้วกับเครื่องอื่น ห้ามใช้รูปเดียวกันซ้ำ — ถ่ายรูปเครื่องนี้ใหม่'); return } try{ const small = file.type?.startsWith('image/') ? await compressImage(file) : file; const preview = URL.createObjectURL(small); setRows(prev => prev.map((x,i)=> i===idx ? {...x, photo:{file:small, preview, name:small.name}, photoFingerprint: fp, photoName: small.name} : x)) }catch{ const preview = URL.createObjectURL(file); setRows(prev => prev.map((x,i)=> i===idx ? {...x, photo:{file, preview, name:file.name}, photoFingerprint: fp, photoName: file.name} : x)) } }
  async function uploadRowPhotos(rows){ const out = []; for(const r of (rows||[])){ let url = r.photo_url || ''; if(r.photo?.file){ const up = await sheetUploadPhoto(r.photo.file); url = up || r.photo.preview } out.push({...r, photo_url: url, photoName: r.photoName || r.photo?.name || ''}) } return out }
  const rowPhotoCell = (rows, setRows, idx, r) => (r.photo || r.photo_url ? <div style={{position:'relative',width:70}}><img src={r.photo?r.photo.preview:r.photo_url} alt="" style={{width:70,height:52,objectFit:'cover',borderRadius:8}} /><button type="button" onClick={()=>setRows(prev=>prev.map((x,i)=>i===idx?{...x, photo:null, photo_url:'', photoFingerprint:'', photoName:''}:x))} style={{position:'absolute',top:-6,right:-6,background:'#c8102e',color:'#fff',border:'none',borderRadius:'50%',width:22,height:22,cursor:'pointer'}}>✕</button><div className="small" style={{fontSize:10}}>{(r.photoName||'').slice(0,16)}</div></div> : <div style={{display:'flex',flexDirection:'column',gap:4}}><label className="btn btn-line" style={{cursor:'pointer',whiteSpace:'nowrap',textAlign:'center'}}>🖼 เลือกไฟล์<input type="file" accept="image/*" style={{display:'none'}} onChange={e=>{onRowPhoto(rows,setRows,idx,e.target.files?.[0]); e.target.value=''}} /></label><label className="btn btn-red" style={{cursor:'pointer',whiteSpace:'nowrap',textAlign:'center'}}>📷 ถ่ายจากกล้อง<input type="file" accept="image/*" capture="environment" style={{display:'none'}} onChange={e=>{onRowPhoto(rows,setRows,idx,e.target.files?.[0]); e.target.value=''}} /></label></div>)
  const [pumpAddNo,setPumpAddNo] = useState('')
  const sys = SYSTEMS.find(s=>s.key===systemKey)

  useEffect(()=>{
    setQrBase(getAppBase())
    const sp = new URLSearchParams(window.location.search)
    const q = sp.get('system')
    const m = sp.get('machine')
    if(q && SYSTEMS.some(s=>s.key===q)){
      setSystemKey(q)
      if(m){
        try{ sessionStorage.setItem('pending_machine', JSON.stringify({system:q, machine:m})) }catch{}
        setHighlightMachine(m)
      }
    }
    // ล็อกอินแบบชื่อช่างในเครื่อง (ไม่ใช้ Google Sheets Auth)
    loadRecords()
  },[])
  useEffect(()=>{
    if(!user) return
    try{
      const pending = JSON.parse(sessionStorage.getItem('pending_machine')||'null')
      if(pending){
        sessionStorage.removeItem('pending_machine')
        setTimeout(()=>startSystem(pending.system, pending.machine), 350)
      }
    }catch{}
  },[user])
  async function loadRecords(){
    let local=[]
    try{ local = JSON.parse(localStorage.getItem('supreme_records')||'[]') }catch{ local=[] }
    try{
      const cloudRaw = await sheetList()
      if(cloudRaw && cloudRaw.length){
        const cloud = cloudRaw.map(r=>({id:r.id, ...r.data, data:r.data, photo_urls:r.photo_urls||r.data?.photo_urls||[], created_at:r.created_at, system_key:r.system_key, system_name:r.system_name, inspector:r.inspector||r.data?.inspector, checker:r.checker||r.data?.checker, date:r.date||r.data?.date, ok_count:r.ok_count??r.data?.ok_count, bad_count:r.bad_count??r.data?.bad_count}))
        const ids = new Set(cloud.map(x=>x.id))
        const localById = new Map(local.map(x=>[x.id, x]))
        const mergedCloud = cloud // Sheets เป็นหลัก — ข้อมูลเก่าในเครื่องห้ามทับสถานะใน Sheets
        const allMerged = [...mergedCloud, ...local.filter(x=>!ids.has(x.id))]
        const seen = new Set(); const deduped = []
        for(const r of allMerged){ const dd = r.data||r; const key = [r.system_key, r.date, r.inspector, JSON.stringify(dd.rows||dd.coolingRows||[])].join('|'); if(seen.has(key)) continue; seen.add(key); deduped.push(r) }
        setRecords(deduped)
      } else setRecords(local)
    }catch{ setRecords(local) }
  }
  async function refreshData(){ if(refreshing) return; setRefreshing(true); try{ await loadRecords() }catch{} setRefreshing(false); setMsg('อัปเดตข้อมูลล่าสุดแล้ว — ยังอยู่หน้าเดิม') }
  function startSystem(key, preselectMachine){
    if(user?.role!=='admin' && !preselectMachine){ alert('ต้องสแกน QR Code ของงานนั้นก่อน ถึงจะเข้าตรวจงานนั้นได้\n\nให้เปิดแอปกล้องโทรศัพท์ ส่อง QR ที่ติดหน้าเครื่องนั้น แตะแถบเหลืองที่เด้งขึ้นมา แล้วจะเข้าหน้าตรวจงานนั้นเลย'); return }
    const s = SYSTEMS.find(x=>x.key===key); setSystemKey(key); setDate(nowDateTimeLocal()); setInspector(user?.name||''); setChecker(''); setProject('อาคารสุพรีม'); setLocation(''); setModel(''); setCtCount(''); setDesign({flow:'',hot:'',cold:'',wet:''}); setReducer(''); setBelt({type:'',model:'',ratio:'',check:'',pulley:'',grease:'',noise:''}); setGear({model:'',ratio:'',level:'',oil:'',noise:''}); setFanInfo({model:'',blades:'',angle:''}); setCoolingRes({}); setNote(''); setPhotos([]); setSig1(''); setSig2(''); setSaveErr(''); setMsg('')
    setHighlightMachine(preselectMachine || '')
    setCoolingRows([{id:uid()}]); setPumpRows([{id:uid()}]); setFireRows([{id:uid()}])
    if(s.kind==='pump'||s.kind==='fan'){
      if(preselectMachine){
        const pre=(PUMP_PRESETS[key]||[]).find(p=>p.machineNo===preselectMachine)
        setPumpRows([{id:uid(), machineNo:preselectMachine, model:pre?.model||'', location:pre?.location||'', kw:pre?.kw||'', note:pre?.note||''}])
      } else {
        setPumpRows([{id:uid()}])
      }
    }
    if(s.kind==='fire'){
      if(preselectMachine){
        const pre=FIRE_PRESETS.find(p=>p.code===preselectMachine)
        setFireRows([{id:uid(), no:pre?.no, description:pre?.description||'', code:preselectMachine, location:pre?.location||'', room:pre?.room||''}])
      } else {
        setFireRows([{id:uid()}])
      }
    }
    if(s.kind==='cooling'){
      if(preselectMachine){
        const pre=COOLING_PRESETS.find(p=>p.machineNo===preselectMachine)
        setCoolingRows([{id:uid(), machineNo:preselectMachine, model:pre?.model||'Liang Chi', location:pre?.location||'ชั้น6'}])
        setNote(`ตรวจ ${preselectMachine}`)
        setCtCount('1')
      } else {
        setCoolingRows([{id:uid()}])
      }
    }
    setView('form'); window.scrollTo({top:0})
  }
  function openPendingAfterLogin(){
    try{
      const pending = JSON.parse(sessionStorage.getItem('pending_machine')||'null')
      if(pending){
        sessionStorage.removeItem('pending_machine')
        setTimeout(()=>startSystem(pending.system, pending.machine), 350)
        return true
      }
    }catch{}
    return false
  }
  const faceVideoRef = useRef(null)
  const faceStreamRef = useRef(null)
  const [facePhoto,setFacePhoto] = useState('')
  const [faceScanning,setFaceScanning] = useState(false)
  const [faceErr,setFaceErr] = useState('')
  function stopFaceScan(){ try{ faceStreamRef.current?.getTracks()?.forEach(tr=>tr.stop()) }catch{}; faceStreamRef.current=null; setFaceScanning(false) }
  async function startFaceScan(){ setFaceErr(''); try{ const stream = await navigator.mediaDevices.getUserMedia({video:{facingMode:'user'}, audio:false}); faceStreamRef.current=stream; setFaceScanning(true); setTimeout(()=>{ if(faceVideoRef.current){ faceVideoRef.current.srcObject=stream; faceVideoRef.current.play().catch(()=>{}) } },50) }catch(e){ setFaceErr('เปิดกล้องไม่ได้ — อนุญาตกล้องในเบราว์เซอร์ก่อน แล้วลองใหม่') } }
  async function captureFace(){ const v=faceVideoRef.current; if(!v) return; const c=document.createElement('canvas'); c.width=v.videoWidth||640; c.height=v.videoHeight||480; c.getContext('2d').drawImage(v,0,0,c.width,c.height); try{ if(window.FaceDetector){ const fd=new window.FaceDetector({fastMode:true}); const faces=await fd.detect(c); if(!faces.length){ setFaceErr('ไม่เจอใบหน้าในรูป — หันหน้าเข้ากล้องแล้วถ่ายใหม่'); return } } }catch{} setFacePhoto(c.toDataURL('image/jpeg',0.8)); setFaceErr(''); stopFaceScan() }
  async function handleAuth(e){
    e.preventDefault(); setAuthErr(''); setAuthMsg('')
    if(authMode==='face' && !facePhoto){ setAuthErr('ต้องสแกนหน้าก่อนเข้าสู่ระบบ — กด เปิดกล้องสแกนหน้า แล้วถ่ายรูป'); return }
    const loginEmail = toTechEmail(authEmail)
    const techName = (authEmail||'').trim()
    const builtIn = effectiveAccounts().find(x=>x.name===techName)
    if(builtIn){
      if(authPass!==builtIn.pass){ setAuthErr('รหัสผ่านไม่ถูก — รหัสของช่างทุกคนคือ 123456'); return }
      setUser({email:loginEmail, name:techName, role:builtIn.role}); setInspector(techName); if(authMode==='face'){ try{ sessionStorage.setItem('supreme_face_login', facePhoto) }catch{}; stopFaceScan() } setView('dashboard'); setTimeout(()=>openPendingAfterLogin(), 100); return
    }
    setAuthErr('ไม่พบชื่อผู้ใช้นี้ — ติดต่อแอดมินให้เพิ่มผู้ใช้งานให้ก่อน')
  }
  async function uploadPhotos(){
    if(!photos.length) return []
    const urls=[]
    for(const p of photos){
      const up = await sheetUploadPhoto(p.file)
      urls.push(up || p.preview)
    }
    return urls
  }
  function countResults(payload){
    let ok=0, bad=0
    if(payload.kind==='cooling'){ Object.values(payload.coolingRes||{}).forEach(v=>{ if(OK.includes(v)) ok++; else if(v) bad++ }) }
    if(payload.kind==='pump'||payload.kind==='fan'){ (payload.rows||[]).forEach(r=>{ ['control','heat','vibration','belt','filter'].forEach(k=>{ const v=r[k]; if(!v) return; if(v==='ปกติ') ok++; else bad++ }) }) }
    if(payload.kind==='fire'){ (payload.rows||[]).forEach(r=>{ if(r.result==='ปกติ' && r.hose!=='ไม่ปกติ') ok++; else if(r.result==='ไม่ปกติ' || r.hose==='ไม่ปกติ') bad++ }) }
    return {ok, bad}
  }

  const saveLockRef = useRef(false)
  async function saveForm(){
    setSaveErr(''); setMsg('')
    if(!date) return setSaveErr('กรุณาเลือกวันที่ + เวลาตรวจ')
    if(!inspector) return setSaveErr('กรุณากรอกชื่อผู้ตรวจ')
    if(sys.kind==='cooling'){
      if(coolingRows.some(r=>!r.machineNo)) return setSaveErr('กรุณาเลือกเบอร์เครื่อง Cooling ให้ครบทุกแถว')
      { const mi = missingPhotoRowIndex(coolingRows); if(mi!==-1) return setSaveErr(`แถวที่ ${mi+1} (${coolingRows[mi]?.machineNo||''}) ยังไม่มีรูป — 1 เครื่อง = 1 รูป ต้องแนบรูปก่อนบันทึก`) }
      if(hasDupPhoto(coolingRows)) return setSaveErr('มีรูปซ้ำกัน — 1 เครื่อง = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ')
      const allItems = [...COOLING_GROUPS.flatMap(g=>g.items)]
      const missing = allItems.filter(it=>!coolingRes[it.label])
      if(missing.length) return setSaveErr('ยังเลือกผลตรวจไม่ครบ: '+missing.map(m=>m.label).join(', '))
    }
    if(sys.kind==='pump'||sys.kind==='fan'){
      if(pumpRows.some(r=>!r.machineNo)) return setSaveErr('กรุณาเลือกเบอร์เครื่องให้ครบทุกแถว')
      { const mi = missingPhotoRowIndex(pumpRows); if(mi!==-1) return setSaveErr(`แถวที่ ${mi+1} (${pumpRows[mi]?.machineNo||''}) ยังไม่มีรูป — 1 เครื่อง = 1 รูป ต้องแนบรูปก่อนบันทึก`) }
      if(hasDupPhoto(pumpRows)) return setSaveErr('มีรูปซ้ำกัน — 1 เครื่อง = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ')
      if(pumpRows.some(r=>!r.control||!r.heat||!r.vibration)) return setSaveErr('กรุณาเลือก ชุดคอนโทรล / ความร้อน / สั่นสะเทือน ให้ครบทุกแถว')
      if(pumpRows.some(r=>[r.voltR,r.voltS,r.voltT,r.ampR,r.ampS,r.ampT].some(v=>!String(v??'').trim()))) return setSaveErr('กรุณากรอก VOLT R/S/T และ กระแส R/S/T ให้ครบทุกแถว — ช่องว่างบันทึกไม่ได้')
      if(sys.kind==='fan' && pumpRows.some(r=>!r.belt||!r.filter)) return setSaveErr('กรุณาเลือก สายพาน / เสียงลูกปืน ให้ครบทุกแถว')
    }
    if(sys.kind==='fire'){
      { const mi = missingPhotoRowIndex(fireRows); if(mi!==-1) return setSaveErr(`แถวที่ ${mi+1} (${fireRows[mi]?.code||''}) ยังไม่มีรูป — 1 จุด = 1 รูป ต้องแนบรูปก่อนบันทึก`) }
      if(hasDupPhoto(fireRows)) return setSaveErr('มีรูปซ้ำกัน — 1 จุด = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ')
      if(fireRows.some(r=>!r.code)) return setSaveErr('กรุณาเลือก Code ให้ครบทุกแถว')
      if(fireRows.some(r=>!r.result)) return setSaveErr('กรุณาเลือกเกจแรงดัน/น้ำหนัก ให้ครบทุกแถว')
      if(fireRows.some(r=>!r.hose)) return setSaveErr('กรุณาเลือกสายฉีด ให้ครบทุกแถว')
      if(fireRows.some(r=>!r.obstacle)) return setSaveErr('กรุณาเลือกสิ่งกีดขวาง ให้ครบทุกแถว')
    }
    const dupKey = (r)=> [r.system_key, r.date, r.inspector, JSON.stringify(((r.data?.rows||[]).map(x=>x.machineNo||x.code||'')))].join('|')
    const newRowsForDup = sys.kind==='fire' ? fireRows : sys.kind==='cooling' ? coolingRows : pumpRows
    const newKey = [sys.key, date, inspector, JSON.stringify(newRowsForDup.map(x=>x.machineNo||x.code||''))].join('|')
    if(records.some(r=>dupKey(r)===newKey)) return setSaveErr('งานนี้บันทึกไปแล้ว — บันทึกซ้ำไม่ได้')
    if(saveLockRef.current) return setSaveErr('กำลังบันทึกอยู่ — อย่ากดซ้ำ')
    saveLockRef.current = true; setIsSaving(true)
    let photo_urls=[]
    let finalPumpRows = pumpRows
    let finalFireRows = fireRows
    let finalCoolingRows = coolingRows
    try{
      if(sys.kind==='pump'||sys.kind==='fan'){ finalPumpRows = await uploadRowPhotos(pumpRows); setPumpRows(finalPumpRows); photo_urls = finalPumpRows.map(r=>r.photo_url).filter(Boolean) }
      else if(sys.kind==='fire'){ finalFireRows = await uploadRowPhotos(fireRows); setFireRows(finalFireRows); photo_urls = finalFireRows.map(r=>r.photo_url).filter(Boolean) }
      else if(sys.kind==='cooling'){ finalCoolingRows = await uploadRowPhotos(coolingRows); setCoolingRows(finalCoolingRows); photo_urls = finalCoolingRows.map(r=>r.photo_url).filter(Boolean) }
      else { photo_urls = await uploadPhotos() }
    }catch(err){ saveLockRef.current=false; setIsSaving(false); return setSaveErr(err.message) }
    if(!sig1){ saveLockRef.current=false; setIsSaving(false); return setSaveErr('กรุณาเซ็นลายเซ็นผู้ตรวจ (ช่างเซ็น) ก่อนกดบันทึก') }
    const saveStatus = sig2 ? 'อนุมัติแล้ว' : 'รออนุมัติ'
    const payload = {kind:sys.kind, date, inspector, checker, project, location, model, ctCount, design, reducer, belt, gear, fanInfo, coolingRes, coolingRows: sys.kind==='cooling' ? finalCoolingRows : [], rows: sys.kind==='fire'?finalFireRows: sys.kind==='cooling'?finalCoolingRows: finalPumpRows, note, sig1, sig2, photo_urls, status:saveStatus}
    const {ok,bad} = countResults(payload)
    const rec = {id:uid(), system_key:sys.key, system_name:sys.name, date, inspector, checker, status:saveStatus, data:payload, photo_urls, ok_count:ok, bad_count:bad, created_at:new Date().toISOString()}
    let cloudOk = false
    if(hasSheets){
      try{
        const j = await sheetApi('save', {record: rec})
        if(j?.ok) cloudOk = true
      }catch{ cloudOk = false }
    }
    try{
      const all = JSON.parse(localStorage.getItem('supreme_records')||'[]'); all.unshift(rec); localStorage.setItem('supreme_records', JSON.stringify(all))
    }catch{}
    setMsg(saveStatus==='อนุมัติแล้ว' ? 'บันทึก + ปิดงานเรียบร้อย' : 'ส่งให้กวินตรวจสอบแล้ว — สถานะ: รออนุมัติ (ช่างเซ็นแล้ว รอกวินเซ็นอนุมัติ)'); await loadRecords(); setJustSaved(true); saveLockRef.current=false; setIsSaving(false); setView(user?.role==='admin' ? 'history' : 'dashboard'); window.scrollTo({top:0})
  }
  async function exportExcel(){
    const filtered = [...filteredRecords()].sort((a,b)=> (a.date||'').localeCompare(b.date||'') || (a.created_at||'').localeCompare(b.created_at||''))
    const expFiltered = exportSys==='all' ? filtered : filtered.filter(r=>r.system_key===exportSys)
    if(!expFiltered.length) return alert('ไม่มีข้อมูลให้ส่งออก')
    const sheets = []
    const bySys = {}
    expFiltered.forEach(r=>{ (bySys[r.system_key]=bySys[r.system_key]||[]).push(r) })
    const sheetNames = {air:'Cooling Tower', cold:'COLD WATER PUMP', wastewater:'PUMP น้ำเสีย', booster:'BOOSTER PUMP', sump:'บ่อ SUMP', sanitary:'PUMP น้ำท่า', fan:'พัดลมดูดอากาศ', cdp:'CDP PCHP SCHP', fire:'FHC และ ถังดับเพลิง'}
    // Cooling: เก็บชื่อรายการตรวจทุกข้อจากทุกงาน เพื่อตั้งเป็นหัวคอลัมน์ของตัวเอง (ลำดับตามที่เจอครั้งแรก)
    const coolingLabels = []
    expFiltered.filter(r=>r.data?.kind==='cooling').forEach(r=>{ Object.keys(r.data?.coolingRes||{}).forEach(l=>{ if(!coolingLabels.includes(l)) coolingLabels.push(l) }) })
    const keys = exportSys==='all' ? Object.keys(bySys) : [exportSys]
    keys.forEach(k=>{
      const rows=[]
      ;(bySys[k]||[]).forEach(r=>{
        const d=r.data||{}
        if(d.kind==='cooling'){
          // Cooling: 1 เครื่องต่อ 1 แถว — ชื่อรายการตรวจแต่ละข้อเป็นหัวคอลัมน์ของตัวเอง เช่น โครงสร้างภายใน / Ladder / Float Valve (ไม่มีคอลัมน์ ปกติ / ไม่ปกติ แล้ว)
          // รุ่นกับชั้น เก็บไว้ในแถวของแต่ละเครื่อง (row.model / row.location) ไม่ได้อยู่ที่หัวงาน ต้องดึงจากแถวก่อน
          const cRows = d.coolingRows?.length ? d.coolingRows : (d.rows?.length ? d.rows : [{}])
          const badItems = Object.entries(d.coolingRes||{}).filter(([label,val])=>val && !OK.includes(val)).map(([label,val])=>`${label}:${val}`)
          cRows.forEach((row,ri)=>rows.push({วันที่:fmtExportDate(r.date), เบอร์เครื่อง:row.machineNo||'', โครงการ:d.project, สถานที่:row.location||d.location||'', รุ่น:row.model||d.model||'', 'จำนวน C/T':d.ctCount, 'Water Flow':d.design?.flow, 'Hot':d.design?.hot, 'Cold':d.design?.cold, 'Wet Bulb':d.design?.wet, Reducer:d.reducer, ผู้ตรวจ:r.inspector, ผู้ตรวจสอบ:r.checker, สถานะ:getStatus(r), ...Object.fromEntries(coolingLabels.map(l=>[l, d.coolingRes?.[l]||''])), 'รายการที่ไม่ปกติ':badItems.join('; '), รูป:row.photo_url||d.photo_urls?.[ri]||r.photo_urls?.[ri]||row.photoName||'', หมายเหตุ:row.note||d.note}))
        } else if(d.kind==='fire'){
          (d.rows||[]).forEach((row,ri)=>rows.push({วันที่:fmtExportDate(r.date), No:row.no, Description:row.description, Code:row.code, LOCATION:row.location, Room:row.room, 'เกจแรงดัน/น้ำหนัก':row.result||'', 'สายฉีด':row.hose||'', 'สิ่งกีดขวาง':row.obstacle||'', หมายเหตุ:row.note, ผู้ตรวจ:r.inspector, ผู้ตรวจสอบ:r.checker, สถานะ:getStatus(r), รูป:row.photo_url||d.photo_urls?.[ri]||r.photo_urls?.[ri]||row.photoName||''}))
        } else {
          (d.rows||[]).forEach((row,ri)=>rows.push({วันที่:fmtExportDate(r.date), เบอร์เครื่อง:row.machineNo, รุ่น:row.model, สถานที่:row.location, KW:row.kw, 'VOLT R':row.voltR, 'VOLT S':row.voltS, 'VOLT T':row.voltT, 'ชุดคอนโทรล':row.control, 'กระแส R':row.ampR, 'กระแส S':row.ampS, 'กระแส T':row.ampT, ความร้อน:row.heat, สั่นสะเทือน:row.vibration, 'เกจวัดแรงลม (psi)':row.airPsi||'', หมายเหตุ:row.note, ผู้ตรวจ:r.inspector, ผู้ตรวจสอบ:r.checker, สถานะ:getStatus(r), รูป:row.photo_url||d.photo_urls?.[ri]||r.photo_urls?.[ri]||row.photoName||''}))
        }
      })
      sheets.push({name:(sheetNames[k]||k).slice(0,31), rows})
    })
    // ส่งออกด้วย ExcelJS: ฝังรูปลงช่อง รูป ให้เห็นรูปเลย ไม่ใช่แค่ลิงก์ — รูปไหนโหลดไม่ได้จะเหลือเป็นลิงก์เหมือนเดิม
    try{
      if(!window.ExcelJS){
        setMsg('กำลังโหลดตัวฝังรูป...')
        for(const src of ['https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js','https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js','https://unpkg.com/exceljs@4.4.0/dist/exceljs.min.js']){ if(window.ExcelJS) break; await new Promise(res=>{ const s=document.createElement('script'); s.src=src; s.onload=res; s.onerror=res; document.head.appendChild(s) }) }
      }
      if(!window.ExcelJS) throw new Error('no exceljs')
      setMsg('กำลังฝังรูปลง Excel...')
      const wb = new window.ExcelJS.Workbook()
      for(const sh of sheets){
        const ws = wb.addWorksheet(sh.name)
        const rows = sh.rows.length?sh.rows:[{ข้อความ:'ไม่มีข้อมูล'}]
        const headers = Object.keys(rows[0])
        ws.addRow(headers)
        const photoCol = headers.indexOf('รูป')
        rows.forEach(r=>ws.addRow(headers.map(h=>r[h]??'')))
        ws.getRow(1).font = {bold:true}
        ws.columns = headers.map(h=>({width: h==='รูป'?32 : h==='หมายเหตุ'?28 : 18}))
        if(photoCol>=0){
          for(let i=0;i<rows.length;i++){
            const url = rows[i]['รูป']
            if(typeof url!=='string' || !url) continue
            const img = await fetchPhotoBytes(url)
            if(!img) continue
            const imgId = wb.addImage({buffer:img.buffer, extension:img.ext})
            ws.getRow(i+2).height = 95
            ws.addImage(imgId, {tl:{col:photoCol, row:i+1}, ext:{width:150, height:90}})
            ws.getCell(i+2, photoCol+1).value = ''
          }
        }
      }
      const buf = await wb.xlsx.writeBuffer()
      const blob = new Blob([buf], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
      const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=`Supreme_Maintenance_${todayISO()}.xlsx`; a.click(); setTimeout(()=>URL.revokeObjectURL(a.href), 5000)
      setMsg('ส่งออก Excel พร้อมรูปแล้ว ✓')
    }catch(e){
      const wb = XLSX.utils.book_new()
      sheets.forEach(sh=>{ const ws = XLSX.utils.json_to_sheet(sh.rows.length?sh.rows:[{ข้อความ:'ไม่มีข้อมูล'}]); XLSX.utils.book_append_sheet(wb, ws, sh.name) })
      XLSX.writeFile(wb, `Supreme_Maintenance_${todayISO()}.xlsx`)
      setMsg('ส่งออก Excel แล้ว (รูปบางรูปฝังไม่ได้ เลยใส่เป็นลิงก์เหมือนเดิม)')
    }
  }
  // ดึงไบต์รูปจาก Drive: ลอง thumbnail ก่อน (รองรับ CORS) แล้วค่อยลิงก์เดิม — โหลดไม่ได้คืน null ให้เหลือเป็นลิงก์
  async function fetchPhotoBytes(url){
    try{
      if(url.startsWith('data:image')){
        const base64 = url.split(',')[1]||''
        const bin = atob(base64)
        const arr = new Uint8Array(bin.length)
        for(let i=0;i<bin.length;i++) arr[i]=bin.charCodeAt(i)
        return {buffer:arr, ext: url.includes('png')?'png':'jpeg'}
      }
      const idMatch = url.match(/[?&]id=([^&]+)/) || url.match(/\/d\/([^\/]+)/)
      // 1) ขอรูปผ่าน Apps Script ของตัวเอง (มีสิทธิ์อ่าน Drive) — ไม่ติด CORS แบบดึงตรงจากเบราว์เซอร์
      if(idMatch){
        try{
          const j = await sheetApi('getPhoto', {id:idMatch[1]})
          if(j && j.ok && j.base64){
            const bin = atob(j.base64)
            const arr = new Uint8Array(bin.length)
            for(let i=0;i<bin.length;i++) arr[i]=bin.charCodeAt(i)
            if(arr.length>1000) return {buffer:arr, ext: (j.mime||'').includes('png')?'png':'jpeg'}
          }
        }catch(e){}
      }
      // 2) สำรอง: ดึงตรงจาก Drive
      const tries = []
      if(idMatch){ tries.push(`https://lh3.googleusercontent.com/d/${idMatch[1]}=w1000`); tries.push(`https://drive.google.com/thumbnail?id=${idMatch[1]}&sz=w1000`) }
      tries.push(url)
      for(const u of tries){
        try{
          const res = await fetch(u)
          if(!res.ok) continue
          const blob = await res.blob()
          if(!(blob.type||'').startsWith('image/')) continue
          const buf = new Uint8Array(await blob.arrayBuffer())
          if(buf.length>1000) return {buffer:buf, ext: blob.type.includes('png')?'png':'jpeg'}
        }catch(err){}
      }
    }catch(e){}
    return null
  }
  function filteredRecords(){
    return records.filter(r=>{
      if(filterSys!=='all' && r.system_key!==filterSys) return false
      if(filterResult==='ok' && !(r.bad_count===0)) return false
      if(filterResult==='bad' && !(r.bad_count>0)) return false
      if(search){
        const s = search.toLowerCase()
        const hay = JSON.stringify(r).toLowerCase()
        if(!hay.includes(s)) return false
      }
      return true
    })
  }
  const filteredQr = useMemo(()=>{
    return ALL_QR_ITEMS.filter(it=>{
      if(qrFilter!=='all' && it.systemKey!==qrFilter) return false
      if(qrSearch){
        const s = qrSearch.toLowerCase()
        const hay = `${it.machineNo} ${it.systemName} ${it.model||''} ${it.location||''}`.toLowerCase()
        if(!hay.includes(s)) return false
      }
      return true
    })
  },[qrFilter, qrSearch])
  const totalOk = records.reduce((a,r)=>a+(r.ok_count||0),0)
  const totalBad = records.reduce((a,r)=>a+(r.bad_count||0),0)

  if(view==='login'){
    return <div className="wrap login-wrap">
      <div className="login">
      <div className="login-brand">
        <LoginArt />
        <h1>อาคารสุพรีม</h1>
        <p>ระบบตรวจเช็คและซ่อมบำรุงอาคาร</p>
      </div>
      <div className="login-panel">
      <h2>ยินดีต้อนรับ</h2>
      {highlightMachine && <div className="okbox">📷 สแกน QR มา: <b>{highlightMachine}</b> ล็อกอินแล้วจะเปิดฟอร์มเครื่องนั้นทันที</div>}
      <div>
        <div className="segment">
          <button className={authMode==='login'?'btn btn-red':'btn btn-ghost'} style={{flex:1}} onClick={()=>{stopFaceScan(); setAuthMode('login')}}>เข้าสู่ระบบ</button>
          <button className={authMode==='face'?'btn btn-red':'btn btn-ghost'} style={{flex:1}} onClick={()=>setAuthMode('face')}>📷 สแกนหน้า</button>
        </div>
        <form onSubmit={handleAuth}>
          <div className="field"><label>ชื่อช่าง *</label><input value={authEmail} onChange={e=>setAuthEmail(e.target.value)} required /></div>
          <div className="field"><label>รหัสผ่าน</label><input type="password" value={authPass} onChange={e=>setAuthPass(e.target.value)} required /></div>
          {authErr && <div className="err">{authErr}</div>}
          {authMsg && <div className="okbox">{authMsg}</div>}
          {authMode==='face' && <div className="card" style={{marginTop:10}}>
            <b>📷 สแกนหน้า</b>
            <p className="small">สแกนหน้าก่อนเข้า แทนการทดลองใช้ — เปิดกล้อง หันหน้าเข้ากล้อง แล้วถ่ายรูป</p>
            {faceScanning && <video ref={faceVideoRef} autoPlay playsInline muted style={{width:'100%',borderRadius:10,background:'#000'}} />}
            {facePhoto && !faceScanning && <div><img src={facePhoto} alt="สแกนหน้า" style={{width:'100%',borderRadius:10}} /><div className="okbox">สแกนหน้าแล้ว ✓</div></div>}
            {faceErr && <div className="err">{faceErr}</div>}
            {!faceScanning && <button type="button" className="btn btn-ghost" style={{width:'100%',marginTop:6}} onClick={startFaceScan}>{facePhoto?'สแกนหน้าใหม่':'เปิดกล้องสแกนหน้า'}</button>}
            {faceScanning && <button type="button" className="btn btn-red" style={{width:'100%',marginTop:6}} onClick={captureFace}>ถ่ายรูปสแกนหน้า</button>}
          </div>}
          <button className="btn btn-red" style={{width:'100%',marginTop:10}}>{'เข้าสู่ระบบ'}</button>
        </form>
        <p className="small" style={{marginTop:10}}>เปิดใน Chrome / Safari บนมือถือ แล้วอนุญาตกล้องเมื่อเบราว์เซอร์ถาม กล้องจะใช้งานได้เพราะเว็บนี้เป็น https</p>
      </div>
      </div>
      </div>
    </div>
  }

  if(view==='qr'){
    if(user?.role!=='admin'){
      return <div className="wrap"><div className="card" style={{textAlign:'center'}}><h2>หน้านี้สำหรับแอดมินเท่านั้น</h2><p className="small">QR Code ให้กวิน (แอดมิน) เป็นคนจัดการ — ช่างสแกน QR ที่ติดหน้าเครื่องเพื่อเปิดฟอร์มตรวจได้เลย ไม่ต้องเข้าหน้านี้</p><button className="btn btn-red" style={{marginTop:10}} onClick={()=>setView('dashboard')}>กลับหน้าหลัก</button></div></div>
    }
    return <div className="wrap">
      <button className="btn btn-ghost" onClick={()=>setView('dashboard')}>← กลับหน้าหลัก</button>
      <h2 style={{margin:'12px 0 4px'}}>📷 QR Code ตรวจเช็ค 1-8</h2>
      <p className="small">สแกนแล้วเด้งไปฟอร์มของเบอร์เครื่องนั้นเลย ไม่ต้องเลือกเอง • รวม {ALL_QR_ITEMS.length} ใบ</p>
      <div className="card">
        <div className="field"><label>ลิงก์เว็บของคุณ (Base URL) — ต้องเป็นโดเมนที่ Deploy แล้ว ไม่งั้น QR จะสแกนไม่ติด</label><input value={qrBase} onChange={e=>setQrBase(e.target.value)} placeholder="https://supreme-maintenance.vercel.app" /></div>
        <div className="field"><label>ค้นหาเบอร์เครื่อง / สถานที่</label><input value={qrSearch} onChange={e=>setQrSearch(e.target.value)} placeholder="เช่น CWP-01, SDP-3, G01, EF 101" /></div>
        <div className="field"><label>หัวข้อ</label><select value={qrFilter} onChange={e=>setQrFilter(e.target.value)}><option value="all">ทั้งหมด 1-8</option>{SYSTEMS.map(s=><option key={s.key} value={s.key}>{s.no}. {s.name}</option>)}</select></div>
        <div className="okbox">วิธีใช้: เอา QR ไปติดหน้าเครื่องนั้นๆ ช่างสแกน → ล็อกอิน → ฟอร์มเปิดมาพร้อมเบอร์เครื่องนั้นทันที</div>
        <div style={{borderTop:'1px dashed #cbd5e1',marginTop:12,paddingTop:12}}>
          <b>🖨️ ปริ้น QR ลงแผ่น A4</b>
          <div className="small" style={{margin:'4px 0 8px'}}>ติ๊กเลือกเบอร์เครื่องที่ต้องการ ใส่จำนวนใบของแต่ละเบอร์ แล้วกดปริ้น จะจัดเรียงให้พอดีแผ่น A4 อัตโนมัติ</div>
          <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'end'}}>
            <div className="field" style={{margin:0}}><label>จำนวนต่อแผ่น A4</label><select value={qrPerPage} onChange={e=>setQrPerPage(Number(e.target.value))}><option value={6}>6 ใบ / แผ่น (ใหญ่)</option><option value={12}>12 ใบ / แผ่น</option><option value={20}>20 ใบ / แผ่น</option><option value={30}>30 ใบ / แผ่น (เล็ก)</option></select></div>
            <button type="button" className="btn btn-ghost" onClick={()=>{ const n={...qrPrintSel}; filteredQr.forEach(it=>{ n[it.systemKey+'|'+it.machineNo]=n[it.systemKey+'|'+it.machineNo]||1 }); setQrPrintSel(n) }}>เลือกที่แสดงทั้งหมด</button>
            <button type="button" className="btn btn-ghost" onClick={()=>setQrPrintSel({})}>ล้างที่เลือก</button>
            <button type="button" className="btn btn-red" style={{padding:'12px 18px'}} onClick={()=>{
              const labels=[]
              ALL_QR_ITEMS.forEach(it=>{ const q=Math.max(0,parseInt(qrPrintSel[it.systemKey+'|'+it.machineNo]||0,10)||0); for(let i=0;i<q;i++) labels.push(it) })
              if(!labels.length){ alert('ยังไม่ได้เลือกเบอร์เครื่อง — ติ๊กเลือกเบอร์ที่ต้องการปริ้นก่อน'); return }
              const cols = qrPerPage===6?2:qrPerPage===12?3:qrPerPage===20?4:5
              const rows = Math.ceil(qrPerPage/cols)
              const pages=[]
              for(let i=0;i<labels.length;i+=qrPerPage) pages.push(labels.slice(i,i+qrPerPage))
              const esc=s=>String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;')
              const html='<!doctype html><html><head><meta charset="utf-8"><title>QR อาคารสุพรีม</title><style>@page{size:A4 portrait;margin:10mm}*{box-sizing:border-box}body{margin:0;font-family:sans-serif}.page{display:grid;grid-template-columns:repeat('+cols+',1fr);grid-template-rows:repeat('+rows+',1fr);gap:4mm;height:277mm;page-break-after:always}.page:last-child{page-break-after:auto}.label{border:1px dashed #999;border-radius:3mm;padding:3mm;text-align:center;display:flex;flex-direction:column;align-items:center;justify-content:center;overflow:hidden}.sys{font-size:10pt;color:#444}.no{font-size:18pt;font-weight:800;margin:1mm 0}.label img{width:72%;max-width:100%;aspect-ratio:1}.loc{font-size:9pt;color:#555;margin-top:1mm}</style></head><body>'
                +pages.map(pg=>'<div class="page">'+pg.map(it=>'<div class="label"><div class="sys">'+esc(it.systemNo)+'. '+esc(it.systemName)+'</div><div class="no">'+esc(it.machineNo)+'</div><img src="'+qrImageUrl(buildMachineLink(qrBase,it.systemKey,it.machineNo))+'"><div class="loc">'+esc(it.model?('รุ่น '+it.model+' • '):'')+esc(it.location)+'</div></div>').join('')+'</div>').join('')
                +'<scr'+'ipt>window.onload=function(){setTimeout(function(){window.print()},600)}<\/scr'+'ipt></body></html>'
              const w=window.open('','_blank')
              if(!w){ alert('เบราว์เซอร์บล็อกหน้าต่างปริ้น — กดอนุญาต popup ก่อน'); return }
              w.document.write(html); w.document.close()
            }}>🖨️ ปริ้นที่เลือก ({Object.values(qrPrintSel).reduce((a,v)=>a+(parseInt(v,10)||0),0)} ใบ / {Math.max(0,Math.ceil(Object.values(qrPrintSel).reduce((a,v)=>a+(parseInt(v,10)||0),0)/qrPerPage))} แผ่น A4)</button>
          </div>
        </div>
      </div>
      <div style={{display:'grid', gridTemplateColumns:'repeat(auto-fill,minmax(170px,1fr))', gap:12}}>
        {filteredQr.map(it=>{
          const link = buildMachineLink(qrBase, it.systemKey, it.machineNo)
          const qrImg = qrImageUrl(link)
          return <div key={it.systemKey+'-'+it.machineNo} className="card" style={{textAlign:'center', padding:12}}>
            <div className="small">{it.systemNo}. {it.systemName}</div>
            <div style={{fontSize:20, fontWeight:800, margin:'4px 0'}}>{it.machineNo}</div>
            <img src={qrImg} alt={`QR ${it.machineNo}`} style={{width:'100%', maxWidth:180, background:'#fff', borderRadius:8, border:'1px solid #e2e8f0'}} />
            <div className="small" style={{marginTop:6}}>{it.model ? `รุ่น ${it.model} • ` : ''}{it.location}</div>
            <div className="small" style={{wordBreak:'break-all', color:'#64748b'}}>{link}</div>
            <label style={{display:'flex',alignItems:'center',justifyContent:'center',gap:8,marginTop:8,background:qrPrintSel[it.systemKey+'|'+it.machineNo]?'#fef9c3':'#f8fafc',border:'1px solid #e2e8f0',borderRadius:10,padding:'8px'}}>
              <input type="checkbox" style={{width:20,height:20}} checked={!!qrPrintSel[it.systemKey+'|'+it.machineNo]} onChange={e=>setQrPrintSel(prev=>{ const n={...prev}; if(e.target.checked) n[it.systemKey+'|'+it.machineNo]=n[it.systemKey+'|'+it.machineNo]||1; else delete n[it.systemKey+'|'+it.machineNo]; return n })} />
              <span style={{fontWeight:700,fontSize:13}}>ปริ้นเบอร์นี้</span>
              <span className="small">จำนวน</span>
              <input type="number" min="1" max="99" inputMode="numeric" style={{width:56,textAlign:'center',padding:'6px'}} value={qrPrintSel[it.systemKey+'|'+it.machineNo]||1} disabled={!qrPrintSel[it.systemKey+'|'+it.machineNo]} onChange={e=>setQrPrintSel(prev=>({...prev,[it.systemKey+'|'+it.machineNo]:Math.max(1,Math.min(99,parseInt(e.target.value,10)||1))}))} />
              <span className="small">ใบ</span>
            </label>
            <div style={{display:'flex', gap:6, marginTop:8}}>
              <button type="button" className="btn btn-ghost" style={{flex:1, fontSize:12}} onClick={()=>{ navigator.clipboard?.writeText(link); alert('คัดลอกลิงก์แล้ว: '+it.machineNo) }}>คัดลอกลิงก์</button>
              <a href={qrImg} download={`QR-${it.machineNo}.png`} className="btn btn-line" style={{flex:1, fontSize:12, textAlign:'center', textDecoration:'none'}}>โหลด QR</a>
            </div>
            <button type="button" className="btn btn-red" style={{width:'100%', marginTop:6, fontSize:12}} onClick={()=>startSystem(it.systemKey, it.machineNo)}>ทดสอบ → เปิดฟอร์มนี้</button>
          </div>
        })}
      </div>
      {filteredQr.length===0 && <div className="card">ไม่เจอเบอร์เครื่องที่ค้นหา</div>}
      <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
    </div>
  }

  if(view==='dashboard'){
    if(user?.role!=='admin'){
      const myPending = records.filter(r=>getStatus(r)==='รออนุมัติ' && (r.inspector===user?.name || r.inspector===user?.email))
      return <div className="wrap">
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}><div><b>อาคารสุพรีม</b><div className="small">{user?.name||user?.email} • ช่าง</div></div><div style={{display:'flex',gap:8}}><button className="btn btn-ghost" onClick={()=>setShowSettings(true)}>⚙️ ตั้งค่า</button><button className="btn btn-ghost" onClick={async()=>{ setUser(null); setView('login') }}>ออกจากระบบ</button></div></div>
        {showSettings && <SettingsModal version={APP_VERSION} user={user} hasSheets={hasSheets} onClose={()=>setShowSettings(false)} accounts={effectiveAccounts()} onAddUser={adminAddUser} onDeleteUser={adminDeleteUser} />}
        <div className="card" style={{background:'#fef9c3'}}>
          <b>📷 ตรวจงาน: สแกน QR ที่ติดหน้าเครื่องด้วยแอปกล้องโทรศัพท์</b>
          <div className="small" style={{marginTop:6,lineHeight:1.8}}>1. เปิดแอป <b>กล้อง</b> ของโทรศัพท์ (ไม่ใช่กล้องในเว็บ)<br/>2. ส่อง QR ที่ติดหน้าเครื่องนั้น ระยะประมาณ 1 คืบ<br/>3. แตะแถบสีเหลืองที่เด้งขึ้นมา<br/>4. ล็อกอินชื่อช่าง แล้วจะเข้าหน้าตรวจงานนั้นเลย</div>
        </div>
        <div className="card"><b>📄 เอกสารที่รออนุมัติ ({myPending.length} งาน)</b><div className="small">เห็นเฉพาะงานของตัวเองที่ส่งไปแล้ว รอกวินอนุมัติ</div></div>
        {myPending.length===0 && <div className="card">ยังไม่มีเอกสารรออนุมัติ — สแกน QR ที่หน้าเครื่องเพื่อเริ่มตรวจงานได้เลย</div>}
        {myPending.map(r=><div key={r.id} className="card"><div style={{display:'flex',justifyContent:'space-between'}}><b>{r.system_name||r.system_key}</b><span className="chip">รออนุมัติ</span></div><div className="small">{r.date||''} • ผู้ตรวจ: {r.inspector||''}</div><div style={{marginTop:10}}><button className="btn btn-ghost" style={{width:'100%'}} onClick={()=>{ setDetail(r); setView('pending') }}>ดูรายละเอียด →</button></div></div>)}
        <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
      </div>
    }
    return <div className="wrap">
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}><div><b>อาคารสุพรีม</b><div className="small">{user?.name||user?.email} • {hasSheets?'เชื่อม Cloud แล้ว':'โหมดทดลอง'}</div></div><div style={{display:'flex',gap:8}}><button className="btn btn-ghost" onClick={()=>setShowSettings(true)}>⚙️ ตั้งค่า</button><button className="btn btn-ghost" onClick={async()=>{ setUser(null); setView('login') }}>ออกจากระบบ</button></div></div>
        {showSettings && <SettingsModal version={APP_VERSION} user={user} hasSheets={hasSheets} onClose={()=>setShowSettings(false)} accounts={effectiveAccounts()} onAddUser={adminAddUser} onDeleteUser={adminDeleteUser} />}
      <div className="home-grid"><div>
      <section className="summary">
        <h1>ภาพรวมการตรวจเช็ค</h1>
        <div className="stats">
          <button className="stat" onClick={()=>setView('pending')}><b className="warn">{records.filter(r=>getStatus(r)==='รออนุมัติ').length}</b><span>งานรออนุมัติ</span></button>
          <button className="stat" onClick={()=>{ setFilterResult('ok'); setView('history') }}><b className="good">{totalOk}</b><span>ข้อที่ปกติ</span></button>
          <button className="stat" onClick={()=>{ setFilterResult('bad'); setView('history') }}><b className="danger">{totalBad}</b><span>ข้อที่ไม่ปกติ</span></button>
        </div>
      </section>
      <h2 className="systems-title">เลือกระบบที่จะตรวจ</h2>
      <input ref={qrFileRef} type="file" accept="image/*" capture="environment" style={{position:'absolute',opacity:0,width:1,height:1,pointerEvents:'none'}} onChange={handleQrPhoto} />
      <div className="systems">
      {SYSTEMS.map(s=>{
        const n = records.filter(r=>r.system_key===s.key).length
        return <div key={s.key} className="card system">
          <button className="system-main" onClick={()=>startSystem(s.key)}>
            <MachinePic k={s.key} name={s.name} />
            <span><b>{s.no}. {s.name}</b><span className="small">{s.desc}</span><span className="small">บันทึกแล้ว {n} ครั้ง</span></span>
          </button>
        </div>
      })}
      </div>
      </div>
      <Progress records={records} />
      </div>
      {false && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.85)',zIndex:300,display:'flex',alignItems:'center',justifyContent:'center',padding:12}}><div className="card" style={{maxWidth:480,width:'100%',margin:0}}>
        <h3 style={{margin:'4px 0'}}>📷 สแกน QR ด้วยแอปกล้องโทรศัพท์</h3>
        <p className="small">ไม่ใช้กล้องในแอปแล้ว สแกนด้วยแอปกล้องของเครื่อง สแกนติดชัวร์กว่า</p>
        <div style={{background:'#fef9c3',borderRadius:10,padding:12,textAlign:'left',lineHeight:1.9}}>
          <b>iPhone</b><br/>1. กดปุ่ม Home / ปัดขึ้น กลับหน้าจอหลัก<br/>2. เปิดแอป <b>กล้อง</b> (Camera)<br/>3. ส่อง QR ที่ติดหน้าเครื่อง ระยะประมาณ 1 คืบ ไม่ต้องซูม<br/>4. แตะแถบสีเหลืองที่เด้งขึ้นบนจอ<br/>5. ถ้ายังไม่ได้ล็อกอิน ให้ล็อกอินก่อน แล้วจะเด้งเข้าฟอร์มเครื่องนั้นเลย<br/><br/>
          <b>Android</b><br/>1. เปิดแอป <b>กล้อง</b> ของเครื่อง<br/>2. ส่อง QR ที่ติดหน้าเครื่อง แตะลิงก์ที่เด้งขึ้นมา<br/>3. ล็อกอินก่อนถ้ายังไม่ได้ล็อกอิน แล้วจะเด้งเข้าฟอร์มเครื่องนั้นเลย
        </div>
        <p className="small" style={{marginTop:10}}>⚠ อย่าสแกน QR จากจอคอม ให้สแกน QR บนกระดาษที่ปริ้นติดหน้าเครื่องเท่านั้น สแกนจากจอคอมมีแสงสะท้อน อ่านไม่ติด</p>
        <button className="btn btn-red" style={{width:'100%',padding:'14px',marginTop:6}} onClick={()=>{ setShowScanHelp(false); setTimeout(()=>startSystem(manualSystem, manualMachine),100) }}>✅ ไม่สแกนแล้ว — เปิดใบงาน {manualMachine} เลย</button>
        <button className="btn btn-ghost" style={{width:'100%',marginTop:8}} onClick={()=>setShowScanHelp(false)}>ปิด</button>
      </div></div>}
      {false && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.85)',zIndex:300,display:'flex',alignItems:'center',justifyContent:'center',padding:12}}><div className="card" style={{maxWidth:480,width:'100%',margin:0,textAlign:'center'}}>
        <h3 style={{margin:'4px 0'}}>📷 สแกน QR ของงานนั้น</h3>
        <p className="small">Android: เอา QR ไว้กลางกรอบเขียว สแกนติดแล้วเด้งเข้าฟอร์มเลย<br/>iPhone: ถ้ากล้องสดไม่สแกน ให้กด “ถ่ายรูป QR แทน” ด้านล่าง</p>
        <div style={{position:'relative',background:'#000',borderRadius:12,overflow:'hidden'}}><video ref={scannerVideoRef} playsInline muted autoPlay style={{width:'100%',display:'block'}} /><div style={{position:'absolute',inset:'18% 18%',border:'3px solid #22c55e',borderRadius:12,pointerEvents:'none'}} /></div>
        {scanErr && <div className="small" style={{background:'#fef9c3',padding:'10px',borderRadius:10,marginTop:10}}>{scanErr}</div>}
        <button className="btn btn-red" style={{width:'100%',marginTop:12,padding:'14px'}} onClick={()=>{ setShowScanner(false); stopScanner(); setShowScanHelp(true) }}>📷 ใช้แอปกล้องโทรศัพท์สแกนแทน (สแกนติดชัวร์กว่า)</button>
        <div style={{background:'#fef9c3',borderRadius:10,padding:12,marginTop:12,textAlign:'left'}}>
          <b>ถ้าสแกนยังไงก็ไม่ติด — เลือกเครื่องเอง เปิดใบงานได้เลย</b>
          <div className="field" style={{marginTop:8}}><label>หัวข้อ</label><select value={manualSystem} onChange={e=>{ setManualSystem(e.target.value); const first=(typeof ALL_QR_ITEMS!=='undefined'?ALL_QR_ITEMS:[]).find(x=>x.systemKey===e.target.value); if(first) setManualMachine(first.machineNo) }}>{SYSTEMS.map(s=><option key={s.key} value={s.key}>{s.no}. {s.name}</option>)}</select></div>
          <div className="field"><label>เบอร์เครื่อง</label><select value={manualMachine} onChange={e=>setManualMachine(e.target.value)}>{(typeof ALL_QR_ITEMS!=='undefined'?ALL_QR_ITEMS:[]).filter(x=>x.systemKey===manualSystem).map(x=><option key={x.machineNo} value={x.machineNo}>{x.machineNo}</option>)}</select></div>
          <button className="btn btn-red" style={{width:'100%',padding:'14px'}} onClick={()=>{ const m=(manualMachine||'').trim(); if(!m){ alert('เลือกเบอร์เครื่องก่อน'); return } setShowScanner(false); stopScanner(); setTimeout(()=>startSystem(manualSystem, m),100) }}>✅ เปิดใบงาน {manualMachine} เลย</button>
          <div className="field" style={{marginTop:10}}><label>หรือพิมพ์เบอร์เครื่อง เช่น BP-02 / G01 / CT-01</label><input value={manualCode} onChange={e=>setManualCode(e.target.value)} placeholder="BP-02" /></div>
          <button className="btn btn-line" style={{width:'100%'}} onClick={()=>{ const code=(manualCode||'').trim().toUpperCase(); if(!code){ alert('พิมพ์เบอร์เครื่องก่อน เช่น BP-02'); return } const f=(typeof ALL_QR_ITEMS!=='undefined'?ALL_QR_ITEMS:[]).find(x=>x.machineNo===code); if(!f){ alert('หาเบอร์ '+code+' ไม่เจอ — เช็คเบอร์ที่ติดหน้าเครื่องอีกครั้ง'); return } setShowScanner(false); stopScanner(); setTimeout(()=>startSystem(f.systemKey, f.machineNo),100) }}>🔍 เปิดใบงานจากเบอร์ที่พิมพ์</button>
        </div>
        <button className="btn btn-ghost" style={{width:'100%',marginTop:8}} onClick={()=>{ setShowScanner(false); stopScanner() }}>ปิดกล้อง</button>
      </div></div>}
      <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
    </div>
  }

  if(view==='pending'){
    const mine = (r)=> user?.role==='admin' || r.inspector===user?.name || r.inspector===user?.email
    const pendingList = records.filter(r=>getStatus(r)==='รออนุมัติ' && mine(r))
    const doneList = records.filter(r=>getStatus(r)==='อนุมัติแล้ว' && mine(r))
    return <div className="wrap">
      <h2 style={{margin:'12px 0 4px'}}>⏳ รออนุมัติ</h2>
      <p className="small">งานที่ช่างบันทึกแล้ว แต่หัวหน้ายังไม่อนุมัติ — ช่างเห็นเฉพาะงานของตัวเองในหน้านี้ (แอดมินเห็นทั้งหมด) • งานที่ตรวจใหม่ ให้สแกน QR ของงานนั้น (ยกเว้นกวิน แอดมิน กดเริ่มตรวจจากหน้าหลักได้)</p>
      <div style={{display:'flex',gap:10,margin:'12px 0'}}><div style={{flex:1,background:'#fef9c3',borderRadius:12,padding:12,textAlign:'center'}}><div style={{fontSize:22,fontWeight:800,color:'#854d0e'}}>{pendingList.length}</div><div className="small">รออนุมัติ</div></div><div style={{flex:1,background:'#dcfce7',borderRadius:12,padding:12,textAlign:'center'}}><div style={{fontSize:22,fontWeight:800,color:'#166534'}}>{doneList.length}</div><div className="small">อนุมัติแล้ว</div></div></div>
      {msg && <div className="okbox">{msg}</div>}
      {approveDone && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.55)',zIndex:200,display:'flex',alignItems:'center',justifyContent:'center',padding:16}}><div className="card" style={{maxWidth:360,width:'100%',textAlign:'center',margin:0}}><div style={{fontSize:44}}>✅</div><h3 style={{margin:'8px 0'}}>อนุมัติเรียบร้อย</h3><p style={{fontSize:16}}>{msg||'สถานะเป็น อนุมัติแล้ว'}</p><button className="btn btn-red" style={{width:'100%',marginTop:10,padding:'14px',fontSize:16}} onClick={()=>{ setApproveDone(false); setDetail(null) }}>OK — ปิดหน้านี้</button></div></div>}
      {user?.role==='admin' && pendingList.length>0 && <div className="card" style={{background:'#fefce8'}}>
        <label style={{display:'flex',alignItems:'center',gap:10,fontWeight:800,fontSize:16,cursor:'pointer'}}><input type="checkbox" checked={selectedIds.length===pendingList.length && pendingList.length>0} onChange={()=>{ if(selectedIds.length===pendingList.length) setSelectedIds([]); else setSelectedIds(pendingList.map(r=>r.id)) }} style={{width:22,height:22}} /> ✅ เลือกทั้งหมด ({selectedIds.length}/{pendingList.length} งาน)</label>
        <p className="small" style={{margin:'8px 0'}}>ติ๊กเลือกทั้งหมดครั้งเดียว งานทั้งหมดจะถูกดึงเข้ามาอยู่ในหัวข้อนี้ทันที แล้วเซ็นครั้งเดียว กดอนุมัติทีเดียวจบ</p>
        {selectedIds.length>0 && <div className="small" style={{background:'#fff',padding:'10px',borderRadius:10,margin:'8px 0',lineHeight:1.8}}><b>งานที่ดึงเข้ามาอนุมัติแล้ว ({selectedIds.length} งาน):</b><br/>{pendingList.filter(r=>selectedIds.includes(r.id)).map(r=>{ const dd=r.data||{}; const mm=dd.kind==='cooling' ? (dd.coolingRows?.[0]?.machineNo||dd.rows?.[0]?.machineNo||'') : dd.kind==='fire' ? (dd.rows?.[0]?.code||'') : (dd.rows?.[0]?.machineNo||''); return `• ${r.system_name}${mm?` • ${mm}`:''} — ${r.inspector}` }).join('  |  ')}</div>}
        <div className="field"><label>ผู้ตรวจสอบ (หัวหน้าทีมวิศวกรรม)</label><input value={leadChecker} onChange={e=>setLeadChecker(e.target.value)} /></div>
        <SigPad label="ลายเซ็นผู้ตรวจสอบ (กวินเซ็นครั้งเดียว) *" value={leadSig2} onChange={setLeadSig2} />
        <p className="small" style={{background:'#dcfce7',padding:'10px',borderRadius:10,margin:'8px 0'}}>✍ เซ็นตรงนี้ครั้งเดียว ลายเซ็นจะเด้งไปใส่ในช่องลายเซ็นผู้ตรวจสอบของทุกงานที่เลือกอัตโนมัติ ไม่ต้องเปิดเซ็นทีละงาน</p>
        <button className="btn btn-red" style={{width:'100%',marginTop:10,padding:'14px',fontSize:16}} onClick={approveSelected}>✅ อนุมัติที่เลือก ({selectedIds.length} งาน)</button>
      </div>}
      {pendingList.length===0 && <div className="card">✅ ไม่มีงานรออนุมัติแล้ว — งานทั้งหมดอนุมัติครบแล้ว</div>}
      {pendingList.map(r=>{
        const d=r.data||{}
        const machine = d.kind==='cooling' ? (d.coolingRows?.[0]?.machineNo || d.rows?.[0]?.machineNo || '') : d.kind==='fire' ? (d.rows?.[0]?.code || '') : (d.rows?.[0]?.machineNo || '')
        return <div key={r.id} className="card">
          <div style={{display:'flex',justifyContent:'space-between'}}><b>{r.system_name}{machine ? ` • ${machine}` : ''}</b><span style={{background:'#fef9c3',color:'#854d0e',padding:'4px 10px',borderRadius:999,fontSize:12,fontWeight:800}}>⏳ รออนุมัติ</span></div>
          <div className="small">{r.date} • ผู้ตรวจ {r.inspector} • ปกติ {r.ok_count} • ไม่ปกติ {r.bad_count}</div>
          {d.note && <div className="small">หมายเหตุ: {d.note}</div>}
          <div style={{display:'flex',gap:8,marginTop:10}}>
            <button className="btn btn-ghost" style={{flex:1}} onClick={()=>setDetail(r)}>ดูรายละเอียด</button>
            {user?.role==='admin' && <button className="btn btn-red" style={{flex:1}} onClick={()=>{ setDetail(r); setLeadChecker('กวิน') }}>✅ เปิดเพื่ออนุมัติ</button>}
          </div>
        </div>
      })}
      {detail && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.5)',zIndex:50,overflow:'auto',padding:12}}><div className="card" style={{maxWidth:680,margin:'20px auto'}}>
        <div style={{display:'flex',justifyContent:'space-between'}}><h3>{detail.system_name}</h3><button className="btn btn-ghost" onClick={()=>setDetail(null)}>ปิด</button></div>
        <p className="small">{detail.date} • ผู้ตรวจ {detail.inspector} • สถานะ {getStatus(detail)}</p>
        {detail.photo_urls?.length>0 && <div className="photo-grid">{detail.photo_urls.map((u,i)=><a key={i} href={u} target="_blank" rel="noreferrer"><img src={u} alt="" /></a>)}</div>}
        {detail.data?.kind==='fire' && <div className="tablewrap"><table className="machine-form"><thead><tr><th>No</th><th>Code</th><th>LOCATION</th><th>เกจแรงดัน/น้ำหนัก</th><th>สายฉีด</th><th>สิ่งกีดขวาง</th><th>หมายเหตุ</th></tr></thead><tbody>{detail.data.rows.map((row,i)=><tr key={i}><td data-label="No">{row.no}</td><td data-label="Code">{row.code}</td><td data-label="LOCATION">{row.location}</td><td data-label="เกจแรงดัน/น้ำหนัก">{row.result}</td><td data-label="สายฉีด">{row.hose}</td><td data-label="สิ่งกีดขวาง">{row.obstacle}</td><td data-label="หมายเหตุ">{row.note}</td></tr>)}</tbody></table></div>}
        {(detail.data?.kind==='pump'||detail.data?.kind==='fan') && <div className="tablewrap"><table className="machine-form"><thead><tr><th>เบอร์</th><th>รุ่น</th><th>คอนโทรล</th><th>ร้อน</th><th>สั่น</th><th>หมายเหตุ</th></tr></thead><tbody>{detail.data.rows.map((row,i)=><tr key={i}><td data-label="เบอร์">{row.machineNo}</td><td data-label="รุ่น">{row.model}</td><td data-label="คอนโทรล">{row.control}</td><td data-label="ร้อน">{row.heat}</td><td data-label="สั่น">{row.vibration}</td><td data-label="หมายเหตุ">{row.note}</td></tr>)}</tbody></table></div>}
        {detail.data?.kind==='cooling' && <div>{Object.entries(detail.data.coolingRes||{}).map(([k,v])=><div key={k} style={{display:'flex',justifyContent:'space-between',borderBottom:'1px solid #eee',padding:'6px 0'}}><span>{k}</span><b>{v}</b></div>)}</div>}
        <div style={{display:'flex',gap:10,marginTop:12}}>{detail.data?.sig1 && <div><div className="small">ลายเซ็นผู้ตรวจ (ช่างเซ็นแล้ว)</div><img src={detail.data.sig1} style={{width:'100%',border:'1px solid #eee',borderRadius:8}} /></div>}{detail.data?.sig2 && <div><div className="small">ลายเซ็นผู้ตรวจสอบ</div><img src={detail.data.sig2} style={{width:'100%',border:'1px solid #eee',borderRadius:8}} /></div>}</div>
        {detail.data?.note && <p>หมายเหตุรวม: {detail.data.note}</p>}
        {user?.role==='admin' && getStatus(detail)==='รออนุมัติ' && <div className="card" style={{background:'#fefce8',marginTop:12}}>
          <b>⏳ รออนุมัติ — กวินเซ็นอนุมัติตรงนี้</b>
          <div className="field"><label>ผู้ตรวจสอบ (หัวหน้าทีมวิศวกรรม)</label><input value={leadChecker} onChange={e=>setLeadChecker(e.target.value)} /></div>
          <SigPad label="ลายเซ็นผู้ตรวจสอบ (กวินเซ็นอนุมัติ) *" value={leadSig2} onChange={setLeadSig2} />
          <button className="btn btn-red" style={{width:'100%',marginTop:10}} onClick={()=>approveByLead(detail)}>✅ อนุมัติ + เซ็นปิดงาน</button>
        </div>}
        {user?.role!=='admin' && <p className="small" style={{background:'#f1f5f9',padding:'10px',borderRadius:10}}>งานนี้รอกวิน (หัวหน้าทีมวิศวกรรม) ตรวจสอบและเซ็นอนุมัติ — ช่างไม่ต้องทำอะไรเพิ่มแล้ว</p>}
      </div></div>}
      <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
    </div>
  }
  async function clearHistory(mode){
    let targets = []
    if(mode==='test'){
      const isTest = (r)=>{ const s = `${r.inspector||''} ${r.checker||''} ${(r.data||{}).note||''}`.toLowerCase(); return s.includes('เทส')||s.includes('test')||s.includes('ทดลอง')||s.includes('demo') }
      targets = records.filter(isTest)
      if(!targets.length) return alert('ไม่เจอข้อมูลเทส — ถ้าเทสโดยใช้ชื่อช่างจริง ให้ใช้วิธีกรองแล้วกด “ล้างงานที่เห็นอยู่” แทน')
    } else if(mode==='filtered'){ targets = filteredRecords() }
    else { targets = records }
    if(!targets.length) return alert('ไม่มีประวัติให้ลบ')
    const label = mode==='test' ? `ล้างข้อมูลเทส ${targets.length} งาน` : mode==='filtered' ? `ล้างงานที่เห็นอยู่ตอนนี้ ${targets.length} งาน` : `ล้างประวัติทั้งหมด ${targets.length} งาน (เทส + จริง)`
    if(mode==='all' && !confirm('ข้อมูลจริงจะหายด้วย — ส่งออก Excel เก็บไว้ก่อนหรือยัง?\nถ้าเก็บแล้วกด OK เพื่อไปต่อ')) return
    if(!confirm(`${label} ?\nลบแล้วกู้คืนไม่ได้`)) return
    if(!confirm(`ยืนยันอีกครั้ง: ${label}\nกด OK = ลบถาวร ทั้งแถว + รูปใน Storage + ข้อมูลในเครื่อง`)) return
    try{
      const ids = new Set(targets.map(r=>r.id))
      if(hasSheets){
        for(const r of targets){ try{ await sheetApi('delete', {id:r.id, system_key:r.system_key}) }catch{} }
      }
      const all = JSON.parse(localStorage.getItem('supreme_records')||'[]').filter(x=>!ids.has(x.id))
      localStorage.setItem('supreme_records', JSON.stringify(all))
      await loadRecords()
      if(hasSheets){
        const fresh = await sheetList()
        const stillThere = (fresh||[]).filter(x=>ids.has(String(x.id)))
        if(stillThere.length){
          alert(`ลบใน Sheets ไม่สำเร็จ — ยังเหลือ ${stillThere.length} งาน ข้อมูลเลยกลับมาเหมือนเดิม\nลองกดล้างอีกครั้ง หรือเช็คว่า Apps Script ที่ Deploy อยู่เป็นเวอร์ชันล่าสุดหรือยัง`)
          setMsg(`ลบไม่สำเร็จ — ยังเหลือ ${stillThere.length} งานใน Sheets`)
          await loadRecords()
          return
        }
      }
      setMsg(`ลบแล้ว ${targets.length} งาน — ${mode==='all' ? 'ประวัติว่างแล้ว ส่งออก Excel ครั้งต่อไปจะว่างด้วย' : 'งานที่เหลือยังอยู่ครบ'}`)
    }catch(e){ alert('ลบล้มเหลว: ' + (e?.message||e)) }
  }

  if(view==='history'){
    if(user?.role!=='admin'){
      return <div className="wrap"><div className="card" style={{textAlign:'center'}}><h2>หน้านี้สำหรับแอดมินเท่านั้น</h2><p className="small">ช่างทั่วไปดูประวัติหลังบ้านไม่ได้ — ให้กวิน (แอดมิน) เป็นคนดูให้</p><button className="btn btn-red" style={{marginTop:10}} onClick={()=>setView('dashboard')}>กลับหน้าหลัก</button></div></div>
    }
    const list = filteredRecords()
    return <div className="wrap">
      <header className="page-head">
        <h1>ประวัติการตรวจ <span className="small" style={{color:'#64748b',fontWeight:400}}>{APP_VERSION}</span></h1>
        {user?.role==='admin' && <button className="btn btn-green" onClick={exportExcel}>ส่งออก Excel</button>}
      </header>
      <div className="tiles">
        <div><b>{list.length}</b>งานที่แสดง</div>
        <div><b className="warn">{list.filter(r=>getStatus(r)==='รออนุมัติ').length}</b>รออนุมัติ</div>
        <div><b className="danger">{list.filter(r=>r.bad_count>0).length}</b>พบไม่ปกติ</div>
      </div>
      <div className="card filters">
        <div className="field"><label>ค้นหา</label><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="ค้นหา เบอร์เครื่อง / Code / สถานที่ / ผู้ตรวจ" /></div>
        <div className="row">
          <div className="field"><label>หมวด</label><select value={filterSys} onChange={e=>setFilterSys(e.target.value)}><option value="all">ทั้งหมด</option>{SYSTEMS.map(s=><option key={s.key} value={s.key}>{s.no}. {s.name}</option>)}</select></div>
          <div className="field"><label>ผล</label><select value={filterResult} onChange={e=>setFilterResult(e.target.value)}><option value="all">ทั้งหมด</option><option value="ok">ปกติทั้งหมด</option><option value="bad">มีไม่ปกติ</option></select></div>
          <div className="field"><label>ระบบที่ส่งออก</label><select value={exportSys} onChange={e=>setExportSys(e.target.value)}><option value="all">ทั้งหมด</option>{SYSTEMS.map(s=><option key={s.key} value={s.key}>{s.no}. {s.name}</option>)}</select></div>
        </div>
        {msg && <div className="okbox">{msg}</div>}
      </div>
      {list.length===0 && <div className="card">ยังไม่มีประวัติ หรือไม่ตรงกับตัวกรอง</div>}
      {list.map(r=>{
        const d=r.data||{}
        return <div key={r.id} className={r.bad_count>0?'card record has-bad':'card record'}>
          <div style={{display:'flex',justifyContent:'space-between',gap:8}}><b>{r.system_name}</b><span className={r.bad_count>0?'chip bad':'chip ok'}>{r.bad_count>0?`ไม่ปกติ ${r.bad_count} ข้อ`:'ปกติทั้งหมด'}</span></div>
          <div style={{marginTop:6}}><span style={{background: getStatus(r)==='อนุมัติแล้ว' ? '#dcfce7' : '#fef9c3', color: getStatus(r)==='อนุมัติแล้ว' ? '#166534' : '#854d0e', padding:'4px 10px', borderRadius:999, fontSize:12, fontWeight:800}}>{getStatus(r)==='อนุมัติแล้ว' ? '✅ อนุมัติแล้ว' : '⏳ รออนุมัติ'}</span></div>
          <div className="small">{r.date} • ผู้ตรวจ {r.inspector}</div>
          <div className="small">ปกติ {r.ok_count} • ไม่ปกติ {r.bad_count} • {r.photo_urls?.length?`มีรูป ${r.photo_urls.length} รูป`:'ไม่มีรูป'}</div>
          {d.note && <div className="small">หมายเหตุ: {d.note}</div>}
          <div style={{display:'flex',gap:8,marginTop:10}}>
            <button className="btn btn-ghost" style={{flex:1}} onClick={()=>setDetail(r)}>ดูรายละเอียด</button>
            <button className="btn btn-line" onClick={async()=>{
              if(!confirm('ลบรายการนี้?')) return
              if(hasSheets) await sheetApi('delete', {id:r.id, system_key:r.system_key})
              { const all=JSON.parse(localStorage.getItem('supreme_records')||'[]').filter(x=>x.id!==r.id); localStorage.setItem('supreme_records', JSON.stringify(all)) }
              loadRecords()
            }}>ลบ</button>
          </div>
        </div>
      })}
      <details className="card cleanup"><summary>จัดการพื้นที่และล้างข้อมูล</summary>
        <div style={{background:'#fef2f2',border:'1px solid #fecaca',padding:'12px',borderRadius:12,marginTop:12}}>
          <b>🧹 ล้างข้อมูล — กรณีพื้นที่เต็ม</b>
          <div className="small" style={{margin:'6px 0',lineHeight:1.8}}>ประวัติตอนนี้ <b>{records.length} งาน</b> • ที่เห็นตามตัวกรอง <b>{filteredRecords().length} งาน</b><br/>ปุ่มล้างจะลบทั้ง <b>แถวใน Google Sheets + ข้อมูลในเครื่อง</b> พร้อมกัน พื้นที่จะว่างทันที • ลบประวัติแล้ว <b>Excel ครั้งต่อไปจะว่างตาม</b> เพราะ Excel ดึงจากประวัตินี้</div>
          <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
            <button className="btn btn-line" style={{flex:1,background:'#fef9c3'}} onClick={()=>clearHistory('test')}>🧪 ล้างข้อมูลเทส</button>
            <button className="btn btn-line" style={{flex:1,background:'#ffedd5'}} onClick={()=>clearHistory('filtered')}>🔍 ล้างงานที่เห็นอยู่ ({filteredRecords().length})</button>
          </div>
          <button className="btn btn-line" style={{width:'100%',marginTop:8,background:'#fee2e2',color:'#991b1b',fontWeight:800}} onClick={()=>clearHistory('all')}>🗑 ล้างประวัติทั้งหมด ({records.length} งาน — เทส + จริง)</button>
          <div className="small" style={{background:'#fff',padding:'10px',borderRadius:10,marginTop:10,lineHeight:1.8}}>
            <b>ไฟล์ Excel ที่โหลดไปแล้ว ลบยังไง:</b><br/>
            • ไฟล์ Excel ไม่ได้อยู่ในแอป ลบประวัติในแอปแล้วไฟล์เก่ายังอยู่ ต้องลบไฟล์เอง<br/>
            • <b>มือถือ:</b> แอป ไฟล์ / Files → Downloads → หา <b>Supreme_Maintenance_*.xlsx</b> → กดค้าง → ลบ<br/>
            • <b>คอม:</b> โฟลเดอร์ Downloads → หา <b>Supreme_Maintenance_*.xlsx</b> → คลิกขวา → ลบ → ล้างถังขยะด้วย<br/>
            • <b>วิธีลบข้อมูลจริงให้ปลอดภัย:</b> 1) กด ส่งออก Excel เก็บไว้ 1 ชุด → 2) ค่อยกด ล้างประวัติทั้งหมด
          </div>
        </div>
      </details>
      {detail && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.5)',zIndex:50,overflow:'auto',padding:12}}><div className="card" style={{maxWidth:680,margin:'20px auto'}}>
        <div style={{display:'flex',justifyContent:'space-between'}}><h3>{detail.system_name}</h3><button className="btn btn-ghost" onClick={()=>setDetail(null)}>ปิด</button></div>
        <p className="small">{detail.date} • {detail.inspector}{canSeeLeadAndSig ? ` • ผู้ตรวจสอบ ${detail.data?.checker||''}` : ''}</p>
        {detail.photo_urls?.length>0 && <div className="photo-grid">{detail.photo_urls.map((u,i)=><a key={i} href={u} target="_blank" rel="noreferrer"><img src={u} alt="" /></a>)}</div>}
        {detail.data?.kind==='cooling' && <div>{Object.entries(detail.data.coolingRes||{}).map(([k,v])=><div key={k} style={{display:'flex',justifyContent:'space-between',borderBottom:'1px solid #eee',padding:'6px 0'}}><span>{k}</span><b>{v}</b></div>)}
        <div className="small">โครงการ {detail.data.project} • รุ่น {detail.data.model} • C/T {detail.data.ctCount} • Flow {detail.data.design?.flow} • Hot {detail.data.design?.hot} • Cold {detail.data.design?.cold} • Wet {detail.data.design?.wet} • Reducer {detail.data.reducer}</div></div>}
        {detail.data?.kind==='fire' && <div className="tablewrap"><table className="machine-form"><thead><tr><th>No</th><th>Code</th><th>LOCATION</th><th>เกจแรงดัน/น้ำหนัก</th><th>สายฉีด</th><th>สิ่งกีดขวาง</th><th>หมายเหตุ</th></tr></thead><tbody>{detail.data.rows.map((r,i)=><tr key={i}><td data-label="No">{r.no}</td><td data-label="Code">{r.code}</td><td data-label="LOCATION">{r.location}</td><td data-label="เกจแรงดัน/น้ำหนัก">{r.result}</td><td data-label="สายฉีด">{r.hose}</td><td data-label="สิ่งกีดขวาง">{r.obstacle}</td><td data-label="หมายเหตุ">{r.note}</td></tr>)}</tbody></table></div>}
        {(detail.data?.kind==='pump'||detail.data?.kind==='fan') && <div className="tablewrap"><table className="machine-form"><thead><tr><th>เบอร์</th><th>รุ่น</th><th>คอนโทรล</th><th>ร้อน</th><th>สั่น</th><th>หมายเหตุ</th></tr></thead><tbody>{detail.data.rows.map((r,i)=><tr key={i}><td data-label="เบอร์">{r.machineNo}</td><td data-label="รุ่น">{r.model}</td><td data-label="คอนโทรล">{r.control}</td><td data-label="ร้อน">{r.heat}</td><td data-label="สั่น">{r.vibration}</td><td data-label="หมายเหตุ">{r.note}</td></tr>)}</tbody></table></div>}
        <div style={{display:'flex',gap:10,marginTop:12}}>{canSeeLeadAndSig ? <>{detail.data?.sig1 && <div><div className="small">ลายเซ็นผู้ตรวจ</div><img src={detail.data.sig1} style={{width:'100%',border:'1px solid #eee',borderRadius:8}} /></div>}{detail.data?.sig2 && <div><div className="small">ลายเซ็นผู้ตรวจสอบ</div><img src={detail.data.sig2} style={{width:'100%',border:'1px solid #eee',borderRadius:8}} /></div>}</> : null}</div>
        {canSeeLeadAndSig && getStatus(detail)==='รออนุมัติ' && <div className="card" style={{background:'#fefce8',marginTop:12}}>
          <b>⏳ รออนุมัติ — กวินเซ็นอนุมัติตรงนี้</b>
          <p className="small">ลายเซ็นช่าง (ข้างบน) มีแล้ว ไม่ต้องเซ็นซ้ำ — กวินใส่ชื่อ + เซ็นลายเซ็นผู้ตรวจสอบ แล้วกดปุ่มปิดงาน</p>
          <div className="field"><label>ผู้ตรวจสอบ (หัวหน้าทีมวิศวกรรม)</label><input value={leadChecker} onChange={e=>setLeadChecker(e.target.value)} /></div>
          <SigPad label="ลายเซ็นผู้ตรวจสอบ (กวินเซ็นปิดงาน) *" value={leadSig2} onChange={setLeadSig2} />
          <button className="btn btn-red" style={{width:'100%',marginTop:10}} onClick={()=>approveByLead(detail)}>✅ ตรวจสอบ + เซ็นปิดงาน</button>
        </div>}
        {getStatus(detail)==='อนุมัติแล้ว' && <p className="small" style={{background:'#dcfce7',padding:'10px',borderRadius:10}}>✅ อนุมัติแล้ว — หัวหน้าตรวจสอบและเซ็นปิดงานเรียบร้อย</p>}
        {detail.data?.note && <p>หมายเหตุรวม: {detail.data.note}</p>}
      </div></div>}
      <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
    </div>
  }

  // FORM
  return <div className="wrap">
    <button className="btn btn-ghost" onClick={()=>setView('dashboard')}>← กลับหน้าหลัก</button>
    <h2 style={{margin:'12px 0 4px'}}>{sys.no}. {sys.name}</h2><p className="small">{sys.desc}</p>
    {highlightMachine && <div className="okbox">📷 มาจาก QR: <b>{highlightMachine}</b> — เบอร์เครื่องถูกเลือกให้แล้ว กรอกผลตรวจได้เลย</div>}
    {user?.role==='admin' && sys && (sys.kind==='pump'||sys.kind==='fan'||sys.kind==='fire') && pumpRows.length===1 && fireRows.length===1 && (
      <div className="card" style={{textAlign:'center'}}>
        <b>QR ของเครื่องนี้</b>
        <p className="small">เอาไปติดหน้าเครื่องได้เลย สแกนแล้วเด้งมาหน้านี้</p>
        {(() => {
          const m = sys.kind==='fire' ? (fireRows[0]?.code||'') : (pumpRows[0]?.machineNo||'')
          if(!m) return <div className="small">ยังไม่ได้เลือกเบอร์เครื่อง</div>
          const link = buildMachineLink(qrBase || getAppBase(), sys.key, m)
          return <div><img src={qrImageUrl(link)} alt="" style={{width:160, background:'#fff', borderRadius:8, border:'1px solid #e2e8f0'}} /><div style={{fontWeight:800, fontSize:18}}>{m}</div><div className="small" style={{wordBreak:'break-all'}}>{link}</div><button type="button" className="btn btn-line" style={{marginTop:8}} onClick={()=>{ navigator.clipboard?.writeText(link); alert('คัดลอกลิงก์ QR แล้ว') }}>คัดลอกลิงก์ QR</button></div>
        })()}
      </div>
    )}
    {saveErr && <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,.55)',zIndex:100,display:'flex',alignItems:'center',justifyContent:'center',padding:16}} onClick={()=>setSaveErr('')}>
      <div className="card" style={{maxWidth:420,width:'100%',textAlign:'center',margin:0}} onClick={e=>e.stopPropagation()}>
        <div style={{fontSize:44}}>⚠</div>
        <h3 style={{margin:'8px 0'}}>ยังบันทึกไม่ได้</h3>
        <p style={{fontSize:16,lineHeight:1.6}}>{saveErr}</p>
        <button className="btn btn-red" style={{width:'100%',marginTop:10,padding:'14px',fontSize:16}} onClick={()=>setSaveErr('')}>รับทราบ — กลับไปแก้</button>
      </div>
    </div>}
    <div className="card">
      <div className="row">
        <div className="field"><label>วันที่ + เวลาตรวจ *</label><input type="datetime-local" value={(date||'').slice(0,16)} onChange={e=>setDate(e.target.value)} /></div>
        
      </div>
      <div className="row">
        <div className="field"><label>ผู้ตรวจ / ชื่อช่าง *</label><input value={inspector} onChange={e=>setInspector(e.target.value)} placeholder="ชื่อผู้ตรวจ" /></div>
        {canSeeLeadAndSig ? <div className="field"><label>ผู้ตรวจสอบ (หัวหน้าทีมวิศวกรรม)</label><input value={checker} onChange={e=>setChecker(e.target.value)} placeholder="กวิน (หัวหน้าทีมวิศวกรรม)" /></div> : null}
      </div>
      {sys.kind==='cooling' && <>
      </>}
    </div>

    {sys.kind==='cooling' && <div className="card">
      <p className="small" style={{background:'#fefce8',padding:'8px',borderRadius:8}}>กฎรูป: 1 เครื่อง = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ</p>
      <h3>รายการเครื่อง Cooling Tower CT-01 ถึง CT-07 {highlightMachine && <span style={{background:'#fef08a', padding:'2px 8px', borderRadius:999, fontSize:12}}>มาจาก QR: {highlightMachine}</span>}</h3>
      <div className="tablewrap"><table className="machine-form cooling-form"><thead><tr><th>เบอร์เครื่อง *</th><th>รุ่น</th><th>สถานที่</th><th>รูป *</th><th>หมายเหตุ</th><th></th></tr></thead>
      <tbody>{coolingRows.map((r,idx)=><tr key={r.id||idx} style={r.machineNo && r.machineNo===highlightMachine ? {background:'#fefce8', outline:'2px solid #eab308'} : {}}>
        <td data-label="เบอร์เครื่อง *"><select disabled={!!highlightMachine} title={highlightMachine ? `ล็อคจาก QR: ${highlightMachine} แก้ไขไม่ได้` : ''} value={r.machineNo||''} onChange={e=>{ const v=e.target.value; const pre=COOLING_PRESETS.find(p=>p.machineNo===v); setCoolingRows(prev=>prev.map((x,i)=>i===idx?{...x, machineNo:v, model:pre?.model||x.model||'Liang Chi', location:pre?.location||x.location||'ชั้น6'}:x)) }}><option value="">-- เลือก --</option>{COOLING_PRESETS.map(p=><option key={p.machineNo} value={p.machineNo}>{p.machineNo}</option>)}</select></td>
        <td data-label="รุ่น"><input value={r.model||''} onChange={e=>setCoolingRows(prev=>prev.map((x,i)=>i===idx?{...x,model:e.target.value}:x))} /></td>
        <td data-label="สถานที่"><input value={r.location||''} onChange={e=>setCoolingRows(prev=>prev.map((x,i)=>i===idx?{...x,location:e.target.value}:x))} /></td>
        <td data-label="รูป *">{rowPhotoCell(coolingRows,setCoolingRows,idx,r)}</td>
        <td data-label="หมายเหตุ"><input value={r.note||''} onChange={e=>setCoolingRows(prev=>prev.map((x,i)=>i===idx?{...x,note:e.target.value}:x))} /></td>
        <td data-label=""><button type="button" className="btn btn-line" onClick={()=>setCoolingRows(prev=>prev.length<=1?prev:prev.filter((_,i)=>i!==idx))}>ลบ</button></td>
      </tr>)}</tbody></table></div>
    </div>}

    {sys.kind==='cooling' && <>
      {COOLING_GROUPS.map(g=><div key={g.group} className="card"><h3>{g.group}</h3>{g.items.map(it=><div key={it.label} className="field"><label>{it.label} *</label><div style={{display:'flex',flexWrap:'wrap',gap:6}}>{it.options.map(op=><button key={op} type="button" onClick={()=>setCoolingRes(prev=>({...prev,[it.label]:op}))} className={`btn ${coolingRes[it.label]===op ? (OK.includes(op)?'btn-green':'btn-red') : 'btn-ghost'}`} style={{flex:'1 1 30%',padding:'10px 6px',fontSize:13}}>{op}</button>)}</div></div>)}</div>)}
    </>}

    {(sys.kind==='pump'||sys.kind==='fan') && <div className="card">
      <p className="small" style={{background:'#fefce8',padding:'8px',borderRadius:8}}>กฎรูป: 1 เครื่อง = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ</p><h3>รายการเครื่อง {highlightMachine && <span style={{background:'#fef08a', padding:'2px 8px', borderRadius:999, fontSize:12}}>มาจาก QR: {highlightMachine}</span>}</h3>
      <div className="tablewrap"><table className="machine-form pump-form"><thead><tr><th>เบอร์เครื่อง *</th><th>รุ่น</th><th>สถานที่</th><th>KW</th><th>VOLT R/S/T</th><th>ชุดคอนโทรล *</th><th>กระแส R/S/T</th><th>ความร้อน *</th><th>สั่นสะเทือน *</th>{systemKey==='booster' && <th>เกจวัดแรงลม (psi) *</th>}{sys.kind==='fan'&&<><th>สายพาน *</th><th>เสียงลูกปืน *</th></>}<th>หมายเหตุ</th><th>รูป *</th><th></th></tr></thead>
      <tbody>{pumpRows.map((r,idx)=><tr key={r.id||idx} style={r.machineNo && r.machineNo===highlightMachine ? {background:'#fefce8', outline:'2px solid #eab308'} : {}}>
        <td data-label="เบอร์เครื่อง *"><select disabled={!!highlightMachine} title={highlightMachine ? `ล็อคจาก QR: ${highlightMachine} แก้ไขไม่ได้` : ''} value={r.machineNo||''} onChange={e=>{ const v=e.target.value; const pre=(PUMP_PRESETS[systemKey]||[]).find(p=>p.machineNo===v); setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x, machineNo:v, model:pre?.model||x.model||'', location:pre?.location||x.location||'', kw:x.kw||pre?.kw||''}:x)) }}><option value="">-- เลือก --</option>{(PUMP_PRESETS[systemKey]||[]).map(p=><option key={p.machineNo} value={p.machineNo}>{p.machineNo}</option>)}</select>{r.machineNo==='__custom' && <input placeholder="กรอกเบอร์เอง" onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x, machineNo:e.target.value}:x))} />}</td>
        <td data-label="รุ่น"><input value={r.model||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,model:e.target.value}:x))} /></td>
        <td data-label="สถานที่"><input value={r.location||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,location:e.target.value}:x))} /></td>
        <td data-label="KW"><input inputMode="decimal" placeholder="เช่น 1.5" value={r.kw||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,kw:e.target.value}:x))} /></td>
        <td data-label="VOLT R/S/T"><div style={{display:'flex',gap:4}}><input style={{width:55}} placeholder="R" value={r.voltR||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,voltR:e.target.value}:x))} /><input style={{width:55}} placeholder="S" value={r.voltS||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,voltS:e.target.value}:x))} /><input style={{width:55}} placeholder="T" value={r.voltT||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,voltT:e.target.value}:x))} /></div></td>
        <td data-label="ชุดคอนโทรล *"><select value={r.control||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,control:e.target.value}:x))}><option value="">--</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td>
        <td data-label="กระแส R/S/T"><div style={{display:'flex',gap:4}}><input style={{width:55}} placeholder="R" value={r.ampR||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,ampR:e.target.value}:x))} /><input style={{width:55}} placeholder="S" value={r.ampS||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,ampS:e.target.value}:x))} /><input style={{width:55}} placeholder="T" value={r.ampT||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,ampT:e.target.value}:x))} /></div></td>
        <td data-label="ความร้อน *"><select value={r.heat||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,heat:e.target.value}:x))}><option value="">--</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td>
        <td data-label="สั่นสะเทือน *"><select value={r.vibration||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,vibration:e.target.value}:x))}><option value="">--</option><option>ปกติ</option><option>สั่นเล็กน้อย</option><option>มาก</option></select></td>
        {systemKey==='booster' && <td data-label="เกจวัดแรงลม (psi) *"><input placeholder="psi" value={r.airPsi||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,airPsi:e.target.value}:x))} /></td>}
        {sys.kind==='fan'&&<><td data-label="สายพาน *"><select value={r.belt||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,belt:e.target.value}:x))}><option value="">--</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td><td data-label="เสียงลูกปืน *"><select value={r.filter||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,filter:e.target.value}:x))}><option value="">--</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td></>}
        <td data-label="หมายเหตุ"><input value={r.note||''} onChange={e=>setPumpRows(prev=>prev.map((x,i)=>i===idx?{...x,note:e.target.value}:x))} /></td>
        <td data-label="รูป *">{rowPhotoCell(pumpRows,setPumpRows,idx,r)}</td>
        <td data-label=""><button type="button" className="btn btn-line" onClick={()=>setPumpRows(prev=>prev.length<=1?prev:prev.filter((_,i)=>i!==idx))}>ลบ</button></td>
      </tr>)}</tbody></table></div>
    </div>}

    {sys.kind==='fire' && <div className="card">
      <p className="small" style={{background:'#fefce8',padding:'8px',borderRadius:8}}>กฎรูป: 1 จุด = 1 รูป ห้ามใช้รูปเดียวกันซ้ำ</p><h3>ตารางตรวจ 98 จุด {highlightMachine && <span style={{background:'#fee2e2',padding:'2px 8px',borderRadius:999,fontSize:12}}>🔒 Code {highlightMachine} ล็อคจาก QR แก้ไขไม่ได้</span>} {highlightMachine && <span style={{background:'#fef08a', padding:'2px 8px', borderRadius:999, fontSize:12}}>มาจาก QR: {highlightMachine}</span>}</h3>
      <div className="tablewrap"><table className="machine-form fire-form"><thead><tr><th>No.</th><th>Description</th><th>Code *</th><th>LOCATION</th><th>Room</th><th>เกจแรงดัน/น้ำหนัก *</th><th>สายฉีด *</th><th>สิ่งกีดขวาง *</th><th>หมายเหตุ</th><th>รูป *</th><th></th></tr></thead>
      <tbody>{fireRows.map((r,idx)=><tr key={r.id||idx} style={r.code && r.code===highlightMachine ? {background:'#fefce8', outline:'2px solid #eab308'} : {}}><td data-label="No.">{idx+1}</td><td data-label="Description"><input value={r.description||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,description:e.target.value}:x))} /></td>
        <td data-label="Code *"><select disabled={!!highlightMachine} title={highlightMachine ? `ล็อคจาก QR: ${highlightMachine} แก้ไขไม่ได้` : ''} style={{width:'100%',padding:8,borderRadius:8,border:'1px solid #e2e8f0',background:highlightMachine?'#f1f5f9':'#fff'}} value={r.code||''} onChange={e=>{ const v=e.target.value; const pre=FIRE_PRESETS.find(p=>p.code===v); setFireRows(prev=>prev.map((x,i)=>i===idx?{...x, code:v, description:pre?.description||x.description||'', location:pre?.location||x.location||'', room:pre?.room||x.room||'', no:pre?.no||x.no}:x)) }}><option value="">-- เลือก --</option>{FIRE_PRESETS.map(p=><option key={p.code} value={p.code}>{p.code} - {p.description}</option>)}</select></td>
        <td data-label="LOCATION"><input value={r.location||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,location:e.target.value}:x))} /></td><td data-label="Room"><input value={r.room||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,room:e.target.value}:x))} /></td>
        <td data-label="เกจแรงดัน/น้ำหนัก *"><select value={r.result||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,result:e.target.value}:x))}><option value="">-- เลือก --</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td>
        <td data-label="สายฉีด *"><select value={r.hose||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,hose:e.target.value}:x))}><option value="">-- เลือก --</option><option>ปกติ</option><option>ไม่ปกติ</option></select></td>
        <td data-label="สิ่งกีดขวาง *"><select value={r.obstacle||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,obstacle:e.target.value}:x))}><option value="">-- เลือก --</option><option>มี</option><option>ไม่มี</option></select></td>
        <td data-label="หมายเหตุ"><input value={r.note||''} onChange={e=>setFireRows(prev=>prev.map((x,i)=>i===idx?{...x,note:e.target.value}:x))} /></td>
        <td data-label="รูป *">{rowPhotoCell(fireRows,setFireRows,idx,r)}</td>
        <td data-label=""><button type="button" className="btn btn-line" onClick={()=>setFireRows(prev=>prev.length<=1?prev:prev.filter((_,i)=>i!==idx))}>ลบ</button></td></tr>)}</tbody></table></div>
    </div>}

    <div className="card">
      <div className="field"><label>หมายเหตุรวม</label><textarea rows={3} value={note} onChange={e=>setNote(e.target.value)} placeholder="ข้อที่ต้องแก้ไข / หมายเหตุ" /></div>
      <SigPad label="ลายเซ็นผู้ตรวจ (ช่างเซ็น) *" value={sig1} onChange={setSig1} />
      {canSeeLeadAndSig ? <><SigPad label="ลายเซ็นผู้ตรวจสอบ (หัวหน้าทีมวิศวกรรม - กวินเซ็นปิดงาน)" value={sig2} onChange={setSig2} /></> : null}
      <button className="btn btn-red" style={{width:'100%',marginTop:12}} onClick={saveForm} disabled={isSaving}>{isSaving?'กำลังบันทึก...':'บันทึกข้อมูล'}</button>
      <p className="small" style={{textAlign:'center',marginTop:8}}>{hasSheets?'บันทึกเข้า Google Sheets + รูปเข้า Google Drive':'บันทึกเข้า Google Sheets + สำรองในเครื่องนี้ด้วย'} </p>
    </div>
    <BottomNav view={view} setView={setView} admin={user?.role==='admin'} onLogout={justSaved && user?.role!=='admin' ? logout : null} onRefresh={refreshData} />
  </div>
}
