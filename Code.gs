// ════════════════════════════════════════════════════════
//  LG Subscribe CRM — Google Apps Script API  (MASTER)
//  Deploy: Web App | Execute as: Me | Anyone
//  แก้แล้ว Redeploy: Manage Deployments → Edit → New version → Deploy
//
//  [แก้ไขล่าสุด 20 ต.ค. 2569] Meta Densu Oct: แถวโครงใหม่ที่ J = วันเวลาลงทะเบียน
//  (เช่น "17 ต.ค. 2026 15:55:25") ถูกนับเป็นเบอร์ → ตกไปโครงเก่า ชื่อกลายเป็นวันที่สะดวก
//  แก้: เบอร์ต้องเป็นตัวเลขล้วน + สลับ J/K ตามชนิดข้อมูล (สินค้า / ลงทะเบียน)
//  [ก่อนหน้า] appendNote กันบรรทัดซ้ำจาก JSONP timeout+retry
//  [ก่อนหน้า] 'Lead LG Success': statusCol/picCol/notesCol เลื่อน
//  จาก 8/9/10 → 7/8/9 เพราะโครงสร้างชีตมีคอลัมน์ระหว่าง
//  Model Code กับ Status ลดลง (เหลือ Order No. / Total Rental
//  Amount / Price Policy Name 3 คอลัมน์) ทำให้ Status ที่เคย
//  อยู่คอลัมน์ I เลื่อนมาอยู่คอลัมน์ H, PIC จาก J → I, Remark
//  จาก K → J ตามภาพชีตที่ส่งมา (name/phone/productType ที่
//  column B/C/D ไม่เปลี่ยน จึงไม่ต้องแก้ใน parse())
//
//  หมายเหตุ: 'Lead Subscribe Lg.com' คืนกลับเป็นค่าเดิมแล้ว
//  (รอบที่แล้วแก้ผิดชีตเพราะเข้าใจผิดว่าภาพที่ส่งมาคือชีตนี้)
//
//  [Sync ต.ค. 2569] Spreadsheet ใหม่ (Oct 2026) — Promotion October 2026
//  https://docs.google.com/spreadsheets/d/1bCfGIsgqX2sehrHtmablFA0QPkVzCD2NGlpzOB9j280
//  (เดิม ก.ย.: 1EUfdN0N05b-R2sAWgCraTxkMtyfvQEAqUNbNUZ9D7ps)
//  (เดิม ส.ค.: 1aiyNPYJHy3TA0NRj7vNUBgZs_htLiPJ3VALGeL_nLA0)
//  (เดิม ก.ค.: 1wEiFHLZKq9ZKEEeuiNEvap-dCzzgrQl0t0nFtt7ZfOI)
//
//  [Oct ต.ค. 2569] Meta Densu Oct — ชื่อแท็บ gid 916609132
//  ตั้งแต่ 2 ต.ค. 2569 ฟอร์มใหม่คนละโครงกับแถวสะสม (เลือกต่อแถวใน parseMetaDensuOctRow)
//  ใหม่: A=ชื่อ B=Email C=เบอร์ D=บูโร E=ที่อยู่ F=ชำระ G=จังหวัด
//        H=วันที่สะดวก I=เวลา J=สินค้า K=วันเวลาที่ลงทะเบียน
//        N=Status O=Epromoter P=บันทึกกิจกรรม
//  เก่า (ก่อน 2 ต.ค.): A=ชำระ B=บูโร C=จังหวัด D=ที่อยู่ E=สินค้า F=วัน G=เวลา
//        H=ชื่อ I=วันเกิด J=เบอร์ K=อีเมล · N/O/P เดิม
//  picCol=14 statusCol=13 notesCol=15 ทั้งสองโครง
//  Meta Densu Sep / July / ITAX ยังใช้ parseMetaDensuJulyRow
//  ไฟล์นี้ไม่มีแท็บ Meta Densu (เก่า) และ Meta ITAX — ยังหาไว้ถ้าเพิ่มทีหลัง
//
//  [Hybrid] ชีตรายเดือน + หลีดอื่น mapping เดียวกับมิถุนายน
//  Meta → logic Meta Densu Oct / Meta Densu Sep / Meta Densu / Meta ITAX
//  หลีดอื่น (LG.com, LG Success, Consult, POP UP Braner) → column map เดิม
//
//  [POP UP ก.ค. 2569 — ดึง 0 รายชื่อ]
//  โครง Braner (ยืนยันจากชีตจริง):
//  A=วันที่ B=ยินยอม C=ชื่อ D=นามสกุล E=อีเมล F=เบอร์ G=Line H=จังหวัด
//  I=ประเภทสินค้า J=รหัสตัวแทน(ถ้ามี) K=Status L=PIC M=Remark
//  หาแท็บแบบ alias/fuzzy + อ่านหัวตาราง PIC/Status/Remark อัตโนมัติ
//  ถ้า picCol เดิม match 0 แถว → สแกนหาคอลัมน์ที่มีชื่อ promoter มากสุด
//
//  [Meta ITAX] โครงสร้างคอลัมน์เดียวกับ Meta Densu Sep
//  A=ชำระ C=จังหวัด E=สินค้า F=วันที่สะดวก G=เวลาติดต่อ
//  H=ชื่อ I=อายุ J=เบอร์ K=Email N=สถานะ O=Epromoter (P=หมายเหตุ ถ้ามี)
//
//  [Meta ที่อยู่] อ่านคอลัมน์ประเภทที่อยู่จากหัวตาราง (บ้านเดี่ยว / คอนโด)
//  ถ้าไม่มีหัวที่ตรง ไล่ค่าในชีต Meta ที่เป็นบ้านเดี่ยว/คอนโด แล้วแปะเป็น housingType
//
//  [Sell out Wuttichai.P] ฐานลูกค้าปิดการขายของ POND — ไม่ใช่หลีด
//  แท็บจริง: Sell out Wuttichai.P
//  A=No. B=Date C=OP/PO D=Category E=Model F=Quantity G=Amount
//  H=Policy Name I=Installation Date J=Customer K=tel L=Province
//  M=E-Promoter (WUTTICHAI.P) N=Remark
//  ไม่มีคอลัมน์ Status — ตั้ง Purchased อัตโนมัติ (ยกเลิก/ปฏิเสธเครดิตแยกสถานะ)
//  ดึงเฉพาะ promoter=POND (กัน CRM WUTTICHAI N. ดึงชีตนี้)
//
//  [ลงยอดขาย UI ถอดแล้ว ก.ย. 2569] ยังอ่านชีต Sell out เป็นฐานลูกค้า
//
//  [TikTok] แท็บชื่อ TikTok — ไม่เข้า META_PAIR (ไม่ dedup กับ Meta)
//  ฟอร์มชื่อนำ (ต.ค. 2569): A=ชื่อ B=นามสกุล C=ว่าง D=Email E=เบอร์
//    F=ประเภทที่พัก G=ช่องทางชำระ H=พื้นที่ I=วันสะดวก J=เวลา K=สินค้า L=วันลงทะเบียน
//  ฟอร์มเบอร์คอลัมน์ D (ไม่มี Final page): A=Email B=ชื่อ C=นามสกุล D=Phone
//    E=บูโร F=ที่พัก G=ชำระ H=พื้นที่ I=วันสะดวก J=เวลา K=สินค้า
//  ฟอร์มเก่า (B=Final/End page): A=Email C=ชื่อ D=นามสกุล E=Phone
//    F=ชำระ G=บูโร H=ที่พัก I=พื้นที่ J=วันสะดวก K=สินค้า L=เวลา
//  ทั้งสามฟอร์ม: M=Action N=Epromoter O=Remark
//  picCol=N(13) statusCol=M(12) notesCol=O(14)
// ════════════════════════════════════════════════════════

//  [V117 1 ธ.ค. 2569] แยก 3 แท็บ: 'ลูกค้าประวัติดี 6 เดือน เว็ป Lg' · 'ลูกค้าประวัติดี 12 เดือน เว็ป Lg' (A–L) · 'ลูกค้าประวัติดี 6 เดือน ของตัวแทน' (A–I, ชื่อเดิม)
//  [ลูกค้าประวัติดี 6 เดือน] เพิ่ม 23 พ.ย. 2569 — ฐานลูกค้าเดิมที่ชำระดี 6 เดือน
//  A=Contract No. B=Customer No. C=Customer Name D=Product E=Model
//  F=Phone No. G=Status H=PIC I=Remark · อ่านหัวตารางจริงก่อน (คอลัมน์เลื่อนได้)
//  [ลูกค้าเก่า LG] เพิ่ม 23 พ.ย. 2569 — A=Registration B=Installation C=Name D=Mobile
//  E=Model F=Order G=Amount H=Policy I=Card J=Method K=Status L=PIC M=Remark
// ════════════════════════════════════════════════════════

var SPREADSHEET_ID = '1YkRZg1s7BFij0PREvI8jnVgqYr_S_CeN2xBidziMCU4'; // Promotion November 2026 (23 พ.ย. 2569 · มีแท็บ ลูกค้าประวัติดี 6 เดือน) · เดิม 1bCfGIsgqX2sehrHtmablFA0QPkVzCD2NGlpzOB9j280
var PROMOTER       = 'POND';

// ชื่อ canonical ใน CRM (1 การ์ด POP UP) — resolveSheet หาแท็บจริงให้
var SHEET_NAMES = [
  'Meta Densu Nov','Meta Densu Oct','Meta Densu Sep','Meta Densu','Meta ITAX',
  'TikTok',
  'Lead Subscribe Lg.com','Lead LG Success','Lead Consult',
  'Lead Subscribe POP UP Braner',
  'ลูกค้าประวัติดี 6 เดือน เว็ป Lg',
  'ลูกค้าประวัติดี 12 เดือน เว็ป Lg',
  'ลูกค้าประวัติดี 6 เดือน ของตัวแทน',
  'ลูกค้าเก่า LG',
  'Sell out Wuttichai.P'
];

// ชื่อแท็บทางเลือก (สะกดผิด / เปลี่ยนชื่อ / ตัวพิมพ์เล็กใหญ่)
var SHEET_ALIASES = {
  'Meta Densu Nov': [
    'Meta Densu Nov',
    'Meta Densu November',
    'Meta Densu Nov 2026',
    'Meta Densu พ.ย.',
    'Meta Densu พ.ย. 2569',
    'Meta Desu Nov'
  ],
  'Meta Densu Oct': [
    'Meta Densu Oct',
    'Meta Densu October',
    'Meta Densu Oct 2026',
    'Meta Densu ต.ค.',
    'Meta Densu ต.ค. 2569',
    'Meta Desu Oct'
  ],
  'Meta Densu Sep': [
    'Meta Densu Sep',
    'Meta Densu September',
    'Meta Densu Sep 2026',
    'Meta Densu ก.ย.',
    'Meta Densu ก.ย. 2569',
    'Meta Desu Sep',
    'Meta Densu Aug',
    'Meta Densu August',
    'Meta Densu Aug 2026',
    'Meta Densu ส.ค.',
    'Meta Densu July'
  ],
  'Meta Densu': [
    'Meta Densu',
    'Meta densu',
    'meta densu',
    'META DENSU',
    'Meta Densu June',
    'Meta Densu เก่า',
    'Meta Densu (เก่า)'
  ],
  'Meta ITAX': [
    'Meta ITAX',
    'Meta Itax',
    'Meta iTax',
    'META ITAX',
    'Meta I-TAX'
  ],
  'TikTok': [
    'TikTok',
    'Tiktok',
    'TIKTOK',
    'Lead TikTok',
    'Lead Subscribe TikTok',
    'หลีด TikTok'
  ],
  'Lead Subscribe POP UP Braner': [
    'Lead Subscribe POP UP Braner',
    'Lead Subscribe POP UP Banner',
    'Lead POP UP Braner',
    'Lead POP UP Banner',
    'POP UP Braner',
    'POP UP Banner',
    'POP UP Bannar',
    'POP UP',
    'Lead Subscribe POP UP'
  ],
  'ลูกค้าเก่า LG': [
    'ลูกค้าเก่า LG',
    'ลูกค้าเก่าLG',
    'ลูกค้าเก่า LG.com',
    'Lead ลูกค้าเก่า LG',
    'หลีดลูกค้าเก่า LG',
    'ลูกค้าเก่า'
  ],
  'ลูกค้าประวัติดี 6 เดือน เว็ป Lg': [
    'ลูกค้าประวัติดี 6 เดือน เว็ป Lg',
    'ลูกค้าประวัติดี 6 เดือน เว็บ Lg',
    'ลูกค้าประวัติดี 6 เดือน เว็บ LG',
    'ลูกค้าประวัติดี 6 เดือน เว็ป LG',
    'ลูกค้าประวัติดี 6 เดือน เว็ปLg',
    'ลูกค้าประวัติดี 6 เดือน LG.com'
  ],
  'ลูกค้าประวัติดี 12 เดือน เว็ป Lg': [
    'ลูกค้าประวัติดี 12 เดือน เว็ป Lg',
    'ลูกค้าประวัติดี 12 เดือน เว็บ Lg',
    'ลูกค้าประวัติดี 12 เดือน เว็บ LG',
    'ลูกค้าประวัติดี 12 เดือน เว็ป LG',
    'ลูกค้าประวัติดี 12 เดือน เว็ปLg',
    'ลูกค้าประวัติดี 12 เดือน',
    'ลูกค้าประวัติดี 12 เดือน LG.com'
  ],
  'ลูกค้าประวัติดี 6 เดือน ของตัวแทน': [
    'ลูกค้าประวัติดี 6 เดือน ของตัวแทน',
    'ลูกค้าประวัติดี 6 เดือน ตัวแทน',
    'ลูกค้าประวัติดี 6 เดือนของตัวแทน',
    'ลูกค้าประวัติดี 6 เดือน',
    'ลูกค้าประวัติดี 6เดือน',
    'ลูกค้าประวัติดี6เดือน',
    'ลูกค้าประวัติดี 6 ด.',
    'ลูกค้าประวัติดี',
    'Lead ลูกค้าประวัติดี 6 เดือน',
    'หลีดลูกค้าประวัติดี 6 เดือน',
    'ลูกค้าประวัติดี 6 เดือน (Good History)',
    'Good History 6M',
    'Good History 6 Months'
  ],
  'Sell out Wuttichai.P': [
    'Sell out Wuttichai.P',
    'Sell out Wuttichai.P (POND)',
    'Sell out Wuttichai.P(POND)',
    'Sell out Wuttichai P',
    'Sell out Wuttichai P (POND)',
    'Sellout Wuttichai.P',
    'Sell out POND'
  ]
};

// ── ทดสอบก่อน Deploy ครั้งแรก ──────────────────────────
function testConnection() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Logger.log('OK: ' + ss.getSheets().map(function(s){ return s.getName(); }).join(', '));
}

// ── Entry point ─────────────────────────────────────────
function doGet(e) {
  var p        = (e && e.parameter) ? e.parameter : {};
  var action   = p.action || 'ping';
  var promoter = p.promoter || PROMOTER;
  var result;

  try {
    switch (action) {
      case 'ping':          result = { success:true, message:'API ready', promoter:promoter }; break;
      // [V111] ตอบจาก snapshot ที่เตรียมไว้ (เร็ว) · fresh=1 = อ่านชีตสด · v=<version> = ถ้าไม่เปลี่ยนตอบ notModified
      case 'getCustomers':  result = getCustomersFast(promoter, p.v || '', p.fresh === '1'); break;
      case 'getCustomersLive': result = getCustomers(promoter); break;
      case 'snapStatus':    result = snapStatus(); break;
      case 'getTeamReport': result = getTeamReport(); break;   // [V113] รายงานทั้งทีมครั้งเดียว (ไม่มีชื่อ/เบอร์จริง)
      case 'opStatus':      result = opStatus(p.op || ''); break;
      case 'debugSheets':   result = debugSheets(promoter); break;
      case 'getHeaders':    result = getHeaders(); break;
      case 'checkRows':     result = checkRows(p.sheet||'Lead LG Success', parseInt(p.n||'5',10), promoter); break;
      // [V111] เขียนชีต: op = รหัสงานจาก CRM · ส่งซ้ำ (retry) จะไม่เขียนซ้ำ ตอบผลเดิม
      case 'updateStatus':  result = runOnce_(p.op, function(){ return updateStatus(p.sheet, parseInt(p.row,10), p.status||''); }); break;
      case 'getNotes':      result = getNotes(p.sheet, parseInt(p.row,10)); break;
      case 'appendNote':    result = runOnce_(p.op, function(){ return appendNote(p.sheet, parseInt(p.row,10), p.note||''); }); break;
      case 'updateNotes':   result = runOnce_(p.op, function(){ return updateNotes(p.sheet, parseInt(p.row,10), p.notes||''); }); break;
      case 'setNoteHighlight': result = runOnce_(p.op, function(){ return setNoteHighlight(p.sheet, parseInt(p.row,10), parseInt(p.level||'0',10)); }); break;
      default:              result = { success:false, error:'Unknown action: '+action };
    }
  } catch(err) {
    result = { success:false, error:err.toString() };
  }

  var cb   = p.callback;
  var json = JSON.stringify(result);
  var mime = cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON;
  return ContentService.createTextOutput(cb ? cb+'('+json+')' : json).setMimeType(mime);
}

// ── Column config (0-based: A=0, B=1, … M=12 … W=22) ───
function getSheetConfig(name) {
  var cfg = {

    // Meta Densu Nov (พ.ย. 2569) — แท็บ gid 916609132 · ฟอร์มใหม่ A=ชำระ B=บูโร C=จังหวัด D=ที่พัก E=สินค้า
    // F=วันสะดวก G=เวลา H=ชื่อ I=วันเกิด J=Email K=เบอร์ · N=Action O=Epromoter P=หมายเหตุ
    // แถวเก่าในแท็บเดียวกัน (โครง ต.ค./ก.ค.) -> fallback parseMetaDensuOctRow
    'Meta Densu Nov': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuNovRow(row, disp); }
    },
    // Meta Densu Oct: แถวใหม่ตั้งแต่ 2 ต.ค. 2569 คนละคอลัมน์กับแถวเก่า
    // ใหม่ A=ชื่อ B=Email C=เบอร์ E=ที่อยู่ F=ชำระ G=จังหวัด H=วัน I=เวลา J=สินค้า K=ลงทะเบียน
    // เก่า A=ชำระ … H=ชื่อ J=เบอร์ · N=Status O=Epromoter P=หมายเหตุ ทั้งคู่
    'Meta Densu Oct': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuOctRow(row, disp); }
    },
    // Meta Densu Sep: โครงเดียวกัน — แท็บนี้ไม่มีในไฟล์ต.ค. แต่ยัง resolve ได้
    'Meta Densu Sep': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuJulyRow(row, disp); }
    },
    // alias ชื่อเก่า (ชีต Aug/July ยังอยู่) — โครงคอลัมน์เดียวกัน
    'Meta Densu Aug': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuJulyRow(row, disp); }
    },
    'Meta Densu July': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuJulyRow(row, disp); }
    },

    // Meta Densu (เก่า): โครงสร้างมิถุนายน — M=Status N=Epromoter O=Remark
    'Meta Densu': {
      picCol:13, statusCol:12, notesCol:14,
      parse: function(row, disp) { return parseMetaDensuLegacyRow(row, disp); }
    },

    // Meta ITAX: คอลัมน์เดียวกับ Meta Densu Sep
    // A=ชำระ C=จังหวัด D=ที่อยู่(บ้านเดี่ยว/คอนโด) E=สินค้า F=วันที่สะดวก G=เวลาติดต่อ
    // H=ชื่อ I=อายุ J=เบอร์ K=Email N=สถานะ O=Epromoter P=หมายเหตุ
    'Meta ITAX': {
      picCol:14, statusCol:13, notesCol:15,
      parse: function(row, disp) { return parseMetaDensuJulyRow(row, disp); }
    },

    // TikTok สามฟอร์มในแท็บเดียว — M=Action N=Epromoter O=Remark
    // ชื่อนำ (ต.ค. 2569): A+B=ชื่อ D=Email E=เบอร์ F=ที่พัก G=ชำระ H=พื้นที่
    //   I=วัน J=เวลา K=สินค้า L=วันลงทะเบียน
    // เบอร์อยู่ D: A=Email B+C=ชื่อ D=Phone E=บูโร F=ที่พัก G=ชำระ
    // เก่า (B=Final/End page): A=Email C+D=ชื่อ E=Phone L=เวลา
    'TikTok': {
      picCol:13, statusCol:12, notesCol:14,
      needsDisplay: true,
      parse: function(row, disp) { return parseTikTokRow(row, disp); }
    },

    // ── หลีดอื่น: mapping มิถุนายน 2569 (บนชีตกรกฎาคม) ──────────────
    'Lead Subscribe Lg.com': {
      picCol:8, statusCol:7, notesCol:9,
      parse: function(row) { return {
        name:           clean(row[1]),
        phone:          clean(row[6]),
        email:          '',
        age:            '',
        paymentChannel: '',
        province:       '',
        productType:    clean(row[3]),
        lineId:         ''
      };}
    },

    'Lead LG Success': {
      picCol:8, statusCol:7, notesCol:9,
      parse: function(row) { return {
        name:           clean(row[1]),   // B - Customer Name
        phone:          clean(row[2]),   // C - Mobile No.
        email:          '',
        age:            '',
        paymentChannel: '',
        province:       '',
        productType:    clean(row[3]),   // D - Model Code
        lineId:         ''
      };}
    },

    'Lead Consult': {
      picCol:22, statusCol:21, notesCol:23,
      parse: function(row) { return {
        name:           clean(row[4]),
        phone:          clean(row[6]),
        email:          clean(row[5]),
        age:            '',
        paymentChannel: '',
        province:       clean(row[10]),
        productType:    clean(row[9]),
        lineId:         clean(row[7])
      };}
    },

    // ลูกค้าประวัติดี 6 เดือน: A Contract No. B Customer No. C Customer Name D Product
    // E Model F Phone No. G Status H PIC I Remark (refineGoodHistoryConfig อ่านหัวตารางจริงทับ)
    'ลูกค้าประวัติดี 6 เดือน ของตัวแทน': {
      picCol:7, statusCol:6, notesCol:8,
      isGoodHistory: true, needsDisplay: true,
      colMap: { contract:0, custNo:1, name:2, product:3, model:4, phone:5 },
      parse: function(row, disp) {
        var m = this.colMap, d = disp || row;
        function at(i) { return i >= 0 && row.length > i ? cleanDisplay(row[i], d[i]) : ''; }
        var product = at(m.product), model = at(m.model);
        return {
          name:           at(m.name),
          phone:          goodHistoryPhone(at(m.phone)),
          email:          '',
          age:            '',
          paymentChannel: '',
          province:       '',
          productType:    product && model ? (product + ' · ' + model) : (product || model),
          lineId:         '',
          contractNo:     at(m.contract),
          customerNo:     at(m.custNo),
          model:          model
        };
      }
    },

    // ลูกค้าเก่า LG: A Registration Time B Installation Date C Customer Name D Mobile No.
    // E Model Code F Order No. G Total Subscription Amount H Price Policy Name
    // I Payment Card Type J Method of Recurring Payment K Status L PIC M Remark
    'ลูกค้าเก่า LG': {
      picCol:11, statusCol:10, notesCol:12,
      isGoodHistory: true, needsDisplay: true,
      colMap: { registered:0, install:1, name:2, phone:3, model:4, orderNo:5, amount:6, policy:7, cardType:8, method:9 },
      parse: function(row, disp) {
        var m = this.colMap, d = disp || row;
        function at(i) { return i >= 0 && row.length > i ? cleanDisplay(row[i], d[i]) : ''; }
        var card = at(m.cardType), method = at(m.method);
        return {
          name:           at(m.name),
          phone:          goodHistoryPhone(at(m.phone)),
          email:          '',
          age:            '',
          paymentChannel: card && method && card.toUpperCase() !== method.toUpperCase() ? (card + ' · ' + method) : (card || method),
          province:       '',
          productType:    at(m.model),
          lineId:         '',
          model:          at(m.model),
          registeredAt:   at(m.registered),
          installDate:    at(m.install),
          orderNo:        at(m.orderNo),
          amount:         at(m.amount),
          policyName:     at(m.policy)
        };
      }
    },

    // POP UP Braner: A วันที่ B ยินยอม C ชื่อ D นามสกุล E อีเมล F เบอร์
    // G Line H จังหวัด I สินค้า J รหัสตัวแทน K Status L PIC M Remark
    'Lead Subscribe POP UP Braner': {
      picCol:11, statusCol:10, notesCol:12,
      isPopup: true,
      parse: function(row) {
        var first = clean(row[2]), last = clean(row[3]);
        return {
          name:           (first+' '+last).trim(),
          phone:          clean(row[5]),
          email:          clean(row[4]),
          age:            '',
          paymentChannel: '',
          province:       clean(row[7]),
          productType:    clean(row[8]),
          lineId:         clean(row[6])
        };
      }
    },

    // โครงสั้น (ถ้ามีแท็บนี้): B ชื่อเต็ม C เบอร์ F Sale Consultant G สถานะ H หมายเหตุ
    'POP UP Bannar': {
      picCol:5, statusCol:6, notesCol:7,
      isPopup: true,
      parse: function(row) {
        var type = clean(row[3]), prod = clean(row[4]);
        var productType = type && prod ? (type + ' · ' + prod) : (type || prod);
        return {
          name:           clean(row[1]),
          phone:          clean(row[2]),
          email:          '',
          age:            '',
          paymentChannel: '',
          province:       '',
          productType:    productType,
          lineId:         ''
        };
      }
    },

    // Sell out POND: A=No. B=Date C=OP/PO D=Category E=Model F=Quantity G=Amount
    // H=Policy Name I=Installation Date J=Customer K=tel L=Province M=E-Promoter N=Remark
    // ไม่มีคอลัมน์ Status — picCol=M notesCol=N
    'Sell out Wuttichai.P': {
      picCol:12, statusCol:-1, notesCol:13,
      isSellout: true,
      parse: function(row, disp) { return parseSelloutPondRow(row, disp); }
    }
  };
  // [V117] ลูกค้าประวัติดี เว็บ LG 6/12 เดือน: A Contract B CustNo C Name D Type E Channel F Category
  // G Product H Model I Phone J Status K PIC L Remark — parse เดียวกับแท็บตัวแทน (หัวตารางจริงทับ)
  var ghWeb = {}, ghBase = cfg['ลูกค้าประวัติดี 6 เดือน ของตัวแทน'];
  for (var gk in ghBase) if (ghBase.hasOwnProperty(gk)) ghWeb[gk] = ghBase[gk];
  ghWeb.picCol = 10; ghWeb.statusCol = 9; ghWeb.notesCol = 11;
  ghWeb.colMap = { contract:0, custNo:1, name:2, product:6, model:7, phone:8 };
  cfg['ลูกค้าประวัติดี 6 เดือน เว็ป Lg'] = ghWeb;
  cfg['ลูกค้าประวัติดี 12 เดือน เว็ป Lg'] = ghWeb;
  cfg['ลูกค้าประวัติดี 6 เดือน'] = ghBase; // ชื่อเดิม (ก่อน 1 ธ.ค.) = แท็บตัวแทน
  // alias ชื่อแท็บ → ใช้ config เดียวกับ Braner
  if (!cfg[name] && isPopupSheetName(name)) {
    return cfg['Lead Subscribe POP UP Braner'];
  }
  return cfg[name] || null;
}

// ── หาชีตจริง (alias + case-insensitive + fuzzy POP UP) ─
function isPopupSheetName(name) {
  return /pop\s*up|braner|bannar|banner/i.test(String(name || ''));
}

// เทียบชื่อแท็บแบบทนทาน: trim · ยุบช่องว่าง · ตัวพิมพ์เล็กใหญ่
function normalizeSheetKey(name) {
  return String(name || '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '') // zero-width
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function resolveSheet(ss, preferredName) {
  var tried = {};
  function tryName(n) {
    if (!n || tried[n]) return null;
    tried[n] = true;
    var sh = ss.getSheetByName(n);
    // actualName = ชื่อแท็บจริงในชีต (กันตัวพิมพ์/ช่องว่างคนละแบบกับที่ค้น)
    return sh ? { sheet: sh, actualName: sh.getName() } : null;
  }
  var hit = tryName(preferredName);
  if (hit) return hit;

  // alias ของ preferred + reverse alias (ชื่อที่ส่งมาอาจเป็นแท็บจริง)
  var aliases = SHEET_ALIASES[preferredName] || [];
  for (var i = 0; i < aliases.length; i++) {
    hit = tryName(aliases[i]);
    if (hit) return hit;
  }
  for (var canon in SHEET_ALIASES) {
    if (!SHEET_ALIASES.hasOwnProperty(canon)) continue;
    var list = SHEET_ALIASES[canon];
    for (var a = 0; a < list.length; a++) {
      if (normalizeSheetKey(list[a]) === normalizeSheetKey(preferredName) ||
          normalizeSheetKey(canon) === normalizeSheetKey(preferredName)) {
        hit = tryName(canon);
        if (hit) return hit;
        for (var b = 0; b < list.length; b++) {
          hit = tryName(list[b]);
          if (hit) return hit;
        }
      }
    }
  }

  // case-insensitive / trim เทียบทุกแท็บในสเปรดชีต (exact หลัง normalize เท่านั้น)
  // ห้าม partial เช่น "Meta Densu" → "Meta Densu Oct" (คอลัมน์ Status/PIC คนละชุดกับ legacy)
  var want = normalizeSheetKey(preferredName);
  if (want) {
    var allTabs = ss.getSheets();
    for (var t = 0; t < allTabs.length; t++) {
      var tabName = allTabs[t].getName();
      if (normalizeSheetKey(tabName) === want) {
        return { sheet: allTabs[t], actualName: tabName };
      }
    }
  }

  if (isPopupSheetName(preferredName)) {
    var all = ss.getSheets();
    for (var j = 0; j < all.length; j++) {
      var n = all[j].getName();
      if (isPopupSheetName(n)) return { sheet: all[j], actualName: n };
    }
  }
  return null;
}

// หา config จากชื่อแท็บ (exact → case-insensitive → alias canon)
function lookupSheetConfig(name) {
  var direct = getSheetConfig(name);
  if (direct) return direct;
  // getSheetConfig ข้างในมี exact keys — สแกน case-insensitive ผ่าน resolve ชื่อ canon
  var want = normalizeSheetKey(name);
  var keys = [
    'Meta Densu Nov', 'Meta Densu Oct', 'Meta Densu Sep', 'Meta Densu Aug', 'Meta Densu July', 'Meta Densu', 'Meta ITAX',
    'TikTok',
    'Lead Subscribe Lg.com', 'Lead LG Success', 'Lead Consult',
    'Lead Subscribe POP UP Braner', 'POP UP Bannar',
    'ลูกค้าประวัติดี 6 เดือน เว็ป Lg', 'ลูกค้าประวัติดี 12 เดือน เว็ป Lg', 'ลูกค้าประวัติดี 6 เดือน ของตัวแทน',
    'ลูกค้าเก่า LG',
    'Sell out Wuttichai.P'
  ];
  for (var i = 0; i < keys.length; i++) {
    if (normalizeSheetKey(keys[i]) === want) {
      var c = getSheetConfig(keys[i]);
      if (c) return c;
    }
  }
  for (var canon in SHEET_ALIASES) {
    if (!SHEET_ALIASES.hasOwnProperty(canon)) continue;
    if (normalizeSheetKey(canon) === want) {
      var c2 = getSheetConfig(canon);
      if (c2) return c2;
    }
    var al = SHEET_ALIASES[canon];
    for (var j = 0; j < al.length; j++) {
      if (normalizeSheetKey(al[j]) === want) {
        var c3 = getSheetConfig(canon);
        if (c3) return c3;
      }
    }
  }
  return null;
}

// ลูกค้าประวัติดี 6 เดือน: หาคอลัมน์จากหัวตาราง ถ้าไม่เจอใช้ค่าเริ่มต้น A–I
function refineGoodHistoryConfig(cfg, headers) {
  var out = {};
  for (var k in cfg) if (cfg.hasOwnProperty(k)) out[k] = cfg[k];
  headers = headers || [];
  function pick(cur, kws) { var i = findHeaderCol(headers, kws); return i >= 0 ? i : cur; }
  // ลำดับคำค้นสำคัญ: คำเจาะจงก่อน (กัน 'Contract' ไปชน 'Start Date of Contract')
  var KW = {
    contract:   ['Contract No', 'เลขที่สัญญา'],
    custNo:     ['Customer No', 'Customer ID', 'Cust No', 'รหัสลูกค้า'],
    name:       ['Customer Name', 'ชื่อลูกค้า', 'ชื่อ-นามสกุล'],
    product:    ['Product', 'ประเภทสินค้า'],
    model:      ['Model', 'รุ่น'],
    phone:      ['Phone No', 'Mobile No', 'Phone', 'Mobile', 'เบอร์'],
    registered: ['Registration Time', 'Registration', 'วันลงทะเบียน'],
    install:    ['Installation Date', 'Start Date of Contract', 'วันติดตั้ง'],
    orderNo:    ['Order No', 'Order'],
    amount:     ['Total Subscription Amount', 'Amount', 'ค่าเช่า'],
    policy:     ['Price Policy', 'Policy'],
    cardType:   ['Payment Card Type', 'Card Type'],
    method:     ['Method of Recurring', 'Recurring Payment']
  };
  var m = {};
  for (var c in cfg.colMap) if (cfg.colMap.hasOwnProperty(c)) m[c] = KW[c] ? pick(cfg.colMap[c], KW[c]) : cfg.colMap[c];
  out.colMap    = m;
  out.statusCol = pick(cfg.statusCol, ['Status', 'สถานะ']);
  out.picCol    = pick(cfg.picCol,    ['PIC', 'Epromoter', 'E-Promoter']);
  out.notesCol  = pick(cfg.notesCol,  ['Remark', 'หมายเหตุ']);
  return out;
}

// เบอร์จากชีต (ตัวเลขล้วนอาจหาย 0 นำหน้า / มี +66)
function goodHistoryPhone(v) {
  var t = String(v || '').trim();
  if (!t) return '';
  var digits = t.replace(/[^0-9]/g, '');
  if (/^66\d{9}$/.test(digits)) return '0' + digits.slice(2);
  if (/^[689]\d{8}$/.test(digits)) return '0' + digits;
  if (/^0\d{9}$/.test(digits)) return digits; // 081-974-5595 -> 0819745595
  return t;
}

function findHeaderCol(headers, keywords) {
  for (var i = 0; i < headers.length; i++) {
    var h = normalizeKey(headers[i]);
    if (!h) continue;
    for (var k = 0; k < keywords.length; k++) {
      if (h.indexOf(normalizeKey(keywords[k])) !== -1) return i;
    }
  }
  return -1;
}

function normalizeHousingType(v) {
  var s = clean(v);
  if (!s) return '';
  var n = s.replace(/\s+/g, '').toLowerCase();
  if (n === 'condo' || n === 'apartment' || n === 'คอนโดมิเนียม') return 'คอนโด';
  if (n === 'house' || n === 'home' || n === 'บ้าน') return 'บ้านเดี่ยว';
  return s;
}

function isHousingValue(v) {
  var s = normalizeHousingType(v);
  if (!s) return false;
  var n = s.replace(/\s+/g, '').toLowerCase();
  return /คอนโด|condo|บ้านเดี่ยว|บ้านพัก|ทาวน์|house|home|^บ้าน$/.test(n);
}

function findHousingCol(headers, data) {
  var col = findHeaderCol(headers || [], [
    'ประเภทที่อยู่', 'ประเภทที่พัก', 'ที่พักอาศัย', 'ลักษณะที่อยู่',
    'ประเภทบ้าน', 'ที่อยู่อาศัย', 'บ้านเดี่ยว', 'คอนโด',
    'housing', 'residence', 'house type', 'ประเภทที่พักอาศัย',
    'สถานที่ติดตั้ง', 'ประเภทที่พักอาศัย', 'ที่อยู่ติดตั้ง'
  ]);
  if (col >= 0) return col;
  var maxCols = 0, r, c, hits, sample, v;
  sample = Math.min((data && data.length) || 0, 80);
  for (r = 1; r < sample; r++) {
    if (data[r].length > maxCols) maxCols = data[r].length;
  }
  for (c = 0; c < maxCols; c++) {
    hits = 0;
    for (r = 1; r < sample; r++) {
      if (isHousingValue(data[r][c])) hits++;
    }
    if (hits >= 3) return c;
  }
  return -1;
}

// สแกนหาคอลัมน์ที่มี promoter มากสุด (เมื่อ map เดิม match 0)
function autoFindPicCol(data, promoter) {
  var maxCols = 0, r, c, n, bestCol = -1, bestCount = 0;
  for (r = 1; r < data.length; r++) {
    if (data[r].length > maxCols) maxCols = data[r].length;
  }
  for (c = 0; c < maxCols; c++) {
    n = 0;
    for (r = 1; r < data.length; r++) {
      if (data[r].length > c && isPromoter(data[r][c], promoter)) n++;
    }
    if (n > bestCount) { bestCount = n; bestCol = c; }
  }
  return bestCount > 0 ? bestCol : -1;
}

function countPromoterInCol(data, col, promoter) {
  var n = 0, i;
  if (col < 0) return 0;
  for (i = 1; i < data.length; i++) {
    if (data[i].length > col && isPromoter(data[i][col], promoter)) n++;
  }
  return n;
}

// ปรับ config POP UP จากหัวตาราง + auto PIC
function refinePopupConfig(baseCfg, headers, data, promoter) {
  var cfg = {
    picCol: baseCfg.picCol,
    statusCol: baseCfg.statusCol,
    notesCol: baseCfg.notesCol,
    isPopup: true,
    parse: baseCfg.parse,
    detect: {}
  };
  var picH = findHeaderCol(headers, ['PIC', 'Epromoter', 'Sale Consultant', 'Consultant']);
  var stH  = findHeaderCol(headers, ['Status', 'สถานะ', 'ดำเนินการ']);
  var noH  = findHeaderCol(headers, ['Remark', 'หมายเหตุ', 'Notes', 'Note']);
  if (picH >= 0) { cfg.picCol = picH; cfg.detect.picFromHeader = colLetter(picH); }
  if (stH  >= 0) { cfg.statusCol = stH; cfg.detect.statusFromHeader = colLetter(stH); }
  if (noH  >= 0) { cfg.notesCol = noH; cfg.detect.notesFromHeader = colLetter(noH); }

  // โครงสั้น: มี Sale Consultant / คอลัมน์น้อย → parse แบบ Bannar
  var hJoin = headers.map(function(h){ return clean(h).toLowerCase(); }).join(' ');
  if (hJoin.indexOf('sale consultant') !== -1 || (headers.length <= 10 && picH >= 0 && picH <= 6)) {
    var shortCfg = getSheetConfig('POP UP Bannar');
    if (shortCfg) {
      cfg.parse = shortCfg.parse;
      if (picH < 0) cfg.picCol = shortCfg.picCol;
      if (stH < 0)  cfg.statusCol = shortCfg.statusCol;
      if (noH < 0)  cfg.notesCol = shortCfg.notesCol;
      cfg.detect.layout = 'short';
    }
  } else {
    cfg.detect.layout = 'braner';
  }

  var matched = countPromoterInCol(data, cfg.picCol, promoter);
  cfg.detect.matchedWithPicCol = matched;
  if (matched === 0 && data.length > 1) {
    var auto = autoFindPicCol(data, promoter);
    if (auto >= 0) {
      cfg.detect.autoPicCol = colLetter(auto);
      cfg.picCol = auto;
      // status/notes มักอยู่ข้างๆ PIC: Status ก่อน PIC, Remark หลัง PIC
      if (stH < 0) cfg.statusCol = Math.max(0, auto - 1);
      if (noH < 0) cfg.notesCol = auto + 1;
    }
  }
  return cfg;
}

function getRuntimeConfig(canonicalName, sheet, data, promoter) {
  var cfg = lookupSheetConfig(canonicalName) || lookupSheetConfig(sheet.getName())
         || getSheetConfig(canonicalName) || getSheetConfig(sheet.getName());
  if (!cfg) return null;
  if (cfg.isGoodHistory) {
    var ghHeaders = (data && data.length) ? data[0] : sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),1)).getValues()[0];
    return refineGoodHistoryConfig(cfg, ghHeaders);
  }
  if (!cfg.isPopup && !isPopupSheetName(canonicalName) && !isPopupSheetName(sheet.getName())) {
    return cfg;
  }
  var headers = (data && data.length) ? data[0] : sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),1)).getValues()[0];
  return refinePopupConfig(cfg, headers, data || [headers], promoter);
}

// ── getCustomers ────────────────────────────────────────
// ปรับความเร็ว: อ่านเฉพาะคอลัมน์ที่ใช้ · getDisplayValues เฉพาะชีต Meta
// · ข้าม auto PIC scan ถ้า picCol match แล้ว · จำกัด lastCol
function getCustomers(promoter) {
  var t0 = Date.now();
  var ss = openSs_();
  var sheetNames = SHEET_NAMES;
  var all = [], idNum = 1, sourceCounts = {}, sheetsFound = {};
  var usedSheetIds = {}; // กันอ่านแท็บ POP UP ซ้ำ

  for (var s = 0; s < sheetNames.length; s++) {
    var sName = sheetNames[s];
    var baseCfg = getSheetConfig(sName);
    if (!baseCfg) continue;
    if (baseCfg.isSellout && normalizeKey(promoter) !== 'POND') {
      sheetsFound[sName] = false;
      sourceCounts[sName] = 0;
      continue;
    }
    var resolved = resolveSheet(ss, sName);
    if (!resolved) { Logger.log('Not found: '+sName); sheetsFound[sName] = false; continue; }
    var sheet = resolved.sheet;
    var actualName = resolved.actualName;
    var sheetId = String(sheet.getSheetId());
    if (usedSheetIds[sheetId]) {
      sheetsFound[sName] = true;
      sourceCounts[sName] = sourceCounts[sName] || 0;
      continue;
    }
    usedSheetIds[sheetId] = true;
    sheetsFound[sName] = true;
    // รายงานทั้งชื่อ canonical และชื่อแท็บจริง
    if (actualName !== sName) sheetsFound[actualName] = true;
    sourceCounts[sName] = 0;

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) continue;
    // จำกัดคอลัมน์: Consult ใช้ถึง ~X(23) · Meta ถึง P(15) · กันชีตกว้างเกินจำเป็น
    var maxCol = Math.min(lastCol, 30);
    // Meta ใช้ display สำหรับวันที่/เบอร์ — ชีตอื่น parse จาก values พอ (เร็วขึ้น ~2x)
    var needsDisp = !!(META_PAIR[sName] || sName === 'Meta ITAX' || sName === 'TikTok' || (baseCfg && baseCfg.needsDisplay) || sName.indexOf('Meta') === 0 || (baseCfg && baseCfg.isSellout));
    // [V111] readRange_ จำผลอ่านไว้ระหว่าง rebuild — 12 Epromoter อ่านชีตเดียวกันแค่รอบเดียว
    var read  = readRange_(sheet, lastRow, maxCol, needsDisp);
    var data  = read.data;
    var disp  = needsDisp ? read.disp : null;
    var cfg  = getRuntimeConfig(sName, sheet, data, promoter);
    if (!cfg) continue;
    var housingCol = needsDisp && !cfg.isSellout ? findHousingCol(data[0], data) : -1;

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (row.length <= cfg.picCol) continue;
      if (cfg.isSellout) {
        if (!isSelloutPic(row[cfg.picCol], promoter)) continue;
      } else if (!isPromoter(row[cfg.picCol], promoter)) {
        continue;
      }

      var fields = cfg.parse(row, disp ? disp[i] : row);
      if (!fields.name && !fields.phone) continue;
      if (cfg.isSellout && isSelloutHeaderRow(row)) continue;
      if (fields.metaLayout !== 'oct-new' && !fields.housingType && housingCol >= 0 && row.length > housingCol) {
        fields.housingType = normalizeHousingType(
          cleanDisplay(row[housingCol], disp && disp[i] ? disp[i][housingCol] : row[housingCol])
        );
      } else if (!fields.housingType) {
        fields.housingType = '';
      }

      var notes = '';
      if (cfg.notesCol !== undefined && row.length > cfg.notesCol)
        notes = clean(row[cfg.notesCol]);

      var status = '';
      if (cfg.isSellout) status = selloutStatusFromInstall(fields.installDate);
      else if (cfg.statusCol >= 0 && row.length > cfg.statusCol) status = clean(row[cfg.statusCol]);

      // source = ชื่อแท็บจริง (เพื่อ updateStatus/notes เขียนถูกชีต)
      var cust = { id:idNum++, source:actualName, row:i+1,
                   status:status, notes:notes };
      for (var k in fields) cust[k] = fields[k];
      all.push(cust);
      sourceCounts[sName]++;
      if (actualName !== sName) {
        sourceCounts[actualName] = (sourceCounts[actualName] || 0) + 1;
      }
    }
  }
  var deduped = dedupeCustomers(all);
  return {
    success:true, count:deduped.length, rawCount:all.length,
    sourceCounts:sourceCounts, sheetsFound:sheetsFound, data:deduped,
    ms: Date.now() - t0
  };
}

// เปิดชีต + config รันไทม์ (รองรับ alias / หัวตาราง POP UP)
// เร็วขึ้น: ชีตที่ไม่ใช่ POP UP ใช้ config คงที่ — ไม่ต้อง getDataRange ทั้งชีต
function openSheetWithConfig(sheetName, promoter) {
  if (!sheetName) return { ok:false, error:'Missing sheet name' };
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var resolved = resolveSheet(ss, sheetName);
  if (!resolved) {
    // แจ้งชื่อแท็บที่มีจริง (ช่วย debug ชื่อไม่ตรง)
    var tabNames = ss.getSheets().map(function(s){ return s.getName(); });
    return {
      ok: false,
      error: 'Sheet not found: ' + sheetName +
        ' (แท็บในไฟล์: ' + tabNames.slice(0, 12).join(', ') +
        (tabNames.length > 12 ? '…' : '') + ')'
    };
  }
  var sheet = resolved.sheet;
  var actual = resolved.actualName; // ชื่อแท็บจริง
  var cfg = lookupSheetConfig(actual) || lookupSheetConfig(sheetName) || getSheetConfig(actual) || getSheetConfig(sheetName);
  // POP UP ต้องอ่านหัวตารางเพื่อ refine map — ชีตอื่นใช้ config ตายตัวพอ
  // ลูกค้าประวัติดี / ลูกค้าเก่า LG: อ่านหัวตารางเพื่อหา Status/PIC/Remark จริง
  if (cfg && cfg.isGoodHistory) {
    var ghHead = sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn() || 1, 30)).getValues()[0];
    cfg = refineGoodHistoryConfig(cfg, ghHead);
  }
  if (!cfg || cfg.isPopup || isPopupSheetName(actual) || isPopupSheetName(sheetName)) {
    var lastCol = Math.min(sheet.getLastColumn() || 1, 30);
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    // ใช้เฉพาะ header + แถวตัวอย่างไม่เกิน 80 แถวสำหรับ auto PIC (ไม่ดึงทั้งชีต)
    var sampleRows = Math.min(sheet.getLastRow() || 1, 80);
    var data = sheet.getRange(1, 1, sampleRows, lastCol).getValues();
    cfg = getRuntimeConfig(actual, sheet, data, promoter || PROMOTER)
       || lookupSheetConfig(actual)
       || lookupSheetConfig(sheetName)
       || getSheetConfig(actual)
       || getSheetConfig(sheetName);
  }
  if (!cfg) {
    return {
      ok: false,
      error: 'No config for sheet: ' + actual +
        ' (ส่งมาเป็น "' + sheetName + '") — ตรวจ mapping ใน Code.gs'
    };
  }
  return { ok: true, sheet: sheet, cfg: cfg, name: actual };
}

// ไม่เรียก SpreadsheetApp.flush() หลัง setValue — flush บังคับรอ commit
// จนช้า 30–60 วิ บน cold start ทำให้ CRM timeout ทั้งที่ Sheet เขียนแล้ว
// Apps Script จะ commit ตอนสคริปต์จบเอง

// ── updateStatus ────────────────────────────────────────
function updateStatus(sheetName, rowNum, newStatus) {
  if (!sheetName || !rowNum) return { success:false, error:'Missing params' };
  var opened = openSheetWithConfig(sheetName);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('Sheet not found: '+sheetName) };
  if (opened.cfg.isSellout || opened.cfg.statusCol < 0) {
    return { success:false, error:'ชีต Sell out ไม่มีคอลัมน์ Status — แก้ที่ Remark' };
  }
  opened.sheet.getRange(rowNum, opened.cfg.statusCol+1).setValue(newStatus);
  ovPut_(opened.name, rowNum, { status:newStatus });
  return { success:true, sheet:opened.name, row:rowNum, status:newStatus };
}

// ── getNotes ────────────────────────────────────────────
function getNotes(sheetName, rowNum) {
  if (!sheetName || !rowNum) return { success:false, error:'Missing params' };
  var opened = openSheetWithConfig(sheetName);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('Sheet not found: '+sheetName) };
  if (opened.cfg.notesCol===undefined) return { success:false, error:'No config/notesCol for '+opened.name };
  return { success:true, notes:clean(opened.sheet.getRange(rowNum, opened.cfg.notesCol+1).getValue()), sheet:opened.name };
}

// ── appendNote ──────────────────────────────────────────
function appendNote(sheetName, rowNum, note) {
  if (!sheetName || !rowNum || !note) return { success:false, error:'Missing params' };
  var opened = openSheetWithConfig(sheetName);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('Sheet not found: '+sheetName) };
  if (opened.cfg.notesCol===undefined) return { success:false, error:'No config/notesCol for '+opened.name };
  var cell = opened.sheet.getRange(rowNum, opened.cfg.notesCol+1);
  var cur  = clean(cell.getValue());
  var add  = clean(note);
  if (!add) return { success:true, sheet:opened.name, skipped:true };
  // กันซ้ำจาก JSONP timeout+retry: บรรทัดล่าสุดเหมือนกันแล้วไม่ append
  var lines = cur ? String(cur).split(/\r?\n/) : [];
  var last = lines.length ? clean(lines[lines.length - 1]) : '';
  if (last === add) return { success:true, sheet:opened.name, skipped:true };
  var next = cur ? cur + '\n' + add : add;
  cell.setValue(next);
  ovPut_(opened.name, rowNum, { notes:next });
  return { success:true, sheet:opened.name };
}

// ── setNoteHighlight — ใส่สีพื้นหลัง + ตัวหนา + ตัวอักษรแดง ช่อง Remark ──
// ไม่แก้ข้อความในเซลล์ — แค่จัดรูปแบบ
// level: 0=ล้างสไตล์, 1=เหลือง, 2=ส้ม, 3=เขียว
function setNoteHighlight(sheetName, rowNum, level) {
  if (!sheetName || !rowNum) return { success:false, error:'Missing params' };
  var opened = openSheetWithConfig(sheetName);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('Sheet not found: '+sheetName) };
  if (opened.cfg.notesCol===undefined) return { success:false, error:'No config/notesCol for '+opened.name };
  var colors = {
    0: null,        // ล้างสีพื้น
    1: '#FEF08A',   // เหลือง
    2: '#FDBA74',   // ส้ม
    3: '#86EFAC'    // เขียว
  };
  var lv = (level === 1 || level === 2 || level === 3) ? level : 0;
  var cell = opened.sheet.getRange(rowNum, opened.cfg.notesCol+1);
  cell.setBackground(colors[lv]);
  if (lv === 0) {
    cell.setFontWeight('normal');
    cell.setFontColor(null);
  } else {
    cell.setFontWeight('bold');
    cell.setFontColor('#C8102E');
  }
  return { success:true, sheet:opened.name, row:rowNum, level:lv, color:colors[lv] };
}

// ── updateNotes (overwrite — used for delete) ───────────
function updateNotes(sheetName, rowNum, notes) {
  if (!sheetName || !rowNum) return { success:false, error:'Missing params' };
  var opened = openSheetWithConfig(sheetName);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('Sheet not found: '+sheetName) };
  if (opened.cfg.notesCol===undefined) return { success:false, error:'No config/notesCol for '+opened.name };
  opened.sheet.getRange(rowNum, opened.cfg.notesCol+1).setValue(notes);
  ovPut_(opened.name, rowNum, { notes:clean(notes) });
  return { success:true, sheet:opened.name };
}

// ── debugSheets ─────────────────────────────────────────
function debugSheets(promoter) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheetNames = SHEET_NAMES;
  var report = [];
  sheetNames.forEach(function(sName) {
    var resolved = resolveSheet(ss, sName);
    if (!resolved) { report.push({sheet:sName, found:false}); return; }
    var data = resolved.sheet.getDataRange().getValues();
    var cfg  = getRuntimeConfig(sName, resolved.sheet, data, promoter);
    if (!cfg) { report.push({sheet:sName, found:true, actualName:resolved.actualName, hint:'no config'}); return; }
    var matched = 0, counts = {};
    for (var i = 1; i < data.length; i++) {
      var v = data[i].length > cfg.picCol ? clean(data[i][cfg.picCol]) : '(short)';
      counts[v] = (counts[v]||0)+1;
      var picOk = cfg.isSellout ? isSelloutPic(v, promoter) : isPromoter(v, promoter);
      if (picOk) matched++;
    }
    report.push({
      sheet:sName, actualName:resolved.actualName, found:true,
      totalRows:data.length-1, picColumn:colLetter(cfg.picCol),
      matchedPOND:matched, allPICValues:counts, detect:cfg.detect||null
    });
  });
  return { success:true, allTabs:ss.getSheets().map(function(s){return s.getName();}), report:report };
}

// ── getHeaders ──────────────────────────────────────────
function getHeaders() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var result = {};
  SHEET_NAMES.forEach(function(n) {
    var resolved = resolveSheet(ss, n);
    if (!resolved) { result[n]='ไม่พบ Sheet'; return; }
    result[n] = resolved.sheet.getRange(1,1,1,resolved.sheet.getLastColumn()).getValues()[0]
                     .map(function(h,i){ return colLetter(i)+': '+(h||'(ว่าง)'); });
    if (resolved.actualName !== n) result[n+' (แท็บจริง: '+resolved.actualName+')'] = result[n];
  });
  return { success:true, headers:result, allTabs:ss.getSheets().map(function(s){return s.getName();}) };
}

// ── checkRows ───────────────────────────────────────────
function checkRows(sheetName, n, promoter) {
  var opened = openSheetWithConfig(sheetName, promoter);
  if (!opened || !opened.ok) return { success:false, error:(opened && opened.error) || ('ไม่พบ Sheet: '+sheetName) };
  var cfg = opened.cfg, data = opened.sheet.getDataRange().getValues();
  var start = Math.max(1, data.length-n), rows = [];
  for (var i = start; i < data.length; i++) {
    var row    = data[i];
    var picVal = row.length > cfg.picCol ? String(row[cfg.picCol]) : '(short)';
    var fields = cfg.parse(row);
    var skip   = '';
    var picOk = cfg.isSellout ? isSelloutPic(picVal, promoter) : isPromoter(picVal, promoter);
    if (row.length <= cfg.picCol)          skip = 'แถวสั้น';
    else if (!picOk) skip = colLetter(cfg.picCol)+'="'+picVal+'" ไม่ใช่ '+(promoter||PROMOTER);
    else if (cfg.isSellout && isSelloutHeaderRow(row)) skip = 'แถวหัวตาราง';
    else if (!fields.name && !fields.phone) skip = 'ชื่อ+เบอร์ว่าง';
    rows.push({ sheetRow:i+1, passed:skip==='', skipReason:skip||'-',
                picVal:picVal, name:fields.name||'', phone:fields.phone||'' });
  }
  return { success:true, sheet:opened.name, totalRows:data.length-1, checkedLast:n,
           picColumn:colLetter(cfg.picCol), detect:cfg.detect||null, rows:rows };
}

// ── Helpers ─────────────────────────────────────────────
function clean(v) {
  if (v===null||v===undefined) return '';
  return String(v).trim();
}

function cleanDisplay(v, displayVal) {
  if (v instanceof Date) return String(displayVal||'').trim();
  return clean(v);
}

function normalizeKey(v) {
  return clean(v).replace(/[​-‍﻿]/g,'').replace(/\s+/g,'').toUpperCase();
}

// WUTTICHAI.N เป็นคนละคนกับ POND — ไม่ดึงเข้า CRM POND
function isWuttichaiN(key) {
  return /WUTTICHAI\.?N/.test(key) && !/WUTTICHAI\.?P/.test(key);
}

// POND กับ WUTTICHAI / WUTTICHAI.P / WUTTICHAI P. เป็นชื่อเดียวกัน
function isPondName(key) {
  if (!key) return false;
  if (key.indexOf('POND') !== -1) return true;
  if (isWuttichaiN(key)) return false;
  return key.indexOf('WUTTICHAI') !== -1;
}

function isPromoter(v, promoter) {
  var want = normalizeKey(promoter || PROMOTER);
  var key  = normalizeKey(v);
  if (!key || !want) return false;
  // ดึงทั้งแถวที่คอลัมน์ Epromoter เขียน POND และที่เขียน WUTTICHAI
  if (want === 'POND' && isPondName(key)) return true;
  if (key.indexOf(want) !== -1) return true;
  if (want === 'PAIRAT' && key.indexOf('PIRAT') !== -1) return true;
  if (want === 'PIRAT' && key.indexOf('PAIRAT') !== -1) return true;
  return false;
}

// ชีต Sell out Wuttichai.P — คอลัมน์ M เขียน WUTTICHAI.P ไม่ใช่ POND
// ดึงเฉพาะ CRM POND และห้ามชนกับ WUTTICHAI.N
function isSelloutPic(v, promoter) {
  var want = normalizeKey(promoter || PROMOTER);
  var key  = normalizeKey(v);
  if (!key) return false;
  if (want !== 'POND') return false;
  if (/WUTTICHAI\.?N/.test(key) && !/WUTTICHAI\.?P/.test(key)) return false;
  return /WUTTICHAI\.?P/.test(key) || key.indexOf('POND') !== -1;
}

function isSelloutHeaderRow(row) {
  var noVal = clean(row[0]).toLowerCase();
  var name  = clean(row[9]).toLowerCase();
  var tel   = clean(row[10]).toLowerCase();
  if (noVal === 'no.' || noVal === 'no' || noVal === 'no. ') return true;
  if (name === 'customer' || tel === 'tel') return true;
  return false;
}

function selloutStatusFromInstall(installDate) {
  var s = normalizeKey(installDate);
  var raw = clean(installDate);
  if (/CANCEL/.test(s) || raw.indexOf('ยกเลิก') !== -1) return 'Unqualified';
  if (/CREDITREJECTION|REJECTION/.test(s) || raw.indexOf('ปฏิเสธ') !== -1) return 'No Credit Card';
  if (raw.indexOf('รอยื่น') !== -1) return 'Follow up';
  return 'Purchased';
}

function parseSelloutPondRow(row, disp) {
  var cat = clean(row[3]), model = clean(row[4]);
  var productType = cat && model ? (cat + ' · ' + model) : (cat || model);
  return {
    name:           clean(row[9]),
    phone:          cleanDisplay(row[10], disp && disp[10]),
    email:          '',
    age:            '',
    paymentChannel: '',
    province:       clean(row[11]),
    productType:    productType,
    lineId:         '',
    orderNo:        clean(row[2]),
    category:       cat,
    model:          model,
    quantity:       cleanDisplay(row[5], disp && disp[5]),
    amount:         cleanDisplay(row[6], disp && disp[6]),
    policyName:     clean(row[7]),
    installDate:    cleanDisplay(row[8], disp && disp[8]),
    sellDate:       cleanDisplay(row[1], disp && disp[1]),
    isSellout:      true
  };
}

function colLetter(index) {
  var n=index+1, s='';
  while (n>0) { var r=(n-1)%26; s=String.fromCharCode(65+r)+s; n=Math.floor((n-1)/26); }
  return s;
}

function calcAge(val) {
  if (!val) return '';
  var d;
  if (val instanceof Date)                             d = val;
  else if (typeof val==='number' && val>1000)          d = new Date(Math.round((val-25569)*86400*1000));
  else                                                  d = new Date(val);
  if (!isNaN(d.getTime())) {
    var age = Math.floor((new Date()-d)/(365.25*24*60*60*1000));
    if (age>0 && age<120) return age;
  }
  return clean(val);
}

// ── Meta Densu เก่า (มิ.ย.) — อ่านรายชื่อ legacy ในชีตกรกฎาคม ──
// A=จังหวัด B=สินค้า D=ชำระ F=ชื่อ G=เพศ H/I=เบอร์ J=email · M=Status N=Epromoter O=Remark
function parseMetaDensuLegacyRow(row, disp) {
  var hDisp = cleanDisplay(row[7], disp&&disp[7]);
  var iVal  = clean(row[8]);
  var jVal  = clean(row[9]);
  var email = '';
  if (iVal.indexOf('@') !== -1)      email = iVal;
  else if (jVal.indexOf('@') !== -1) email = jVal;
  function isPhone(v) {
    return v.replace(/\D/g,'').length >= 9 && v.indexOf('@') === -1;
  }
  var phone = isPhone(iVal) ? iVal : (isPhone(hDisp) ? hDisp : '');
  var ageRaw = calcAge(row[7]);
  var age = (String(ageRaw).replace(/\D/g,'').length >= 9) ? '' : ageRaw;
  return {
    name:           clean(row[5]),
    phone:          phone,
    email:          email,
    age:            age,
    contactTime:    '',
    convenientDate: '',
    paymentChannel: clean(row[3]),
    province:       clean(row[0]),
    productType:    clean(row[1]),
    lineId:         ''
  };
}

// ── TikTok lead form ──────────────────────────────────
// ฟอร์มชื่อนำ (ต.ค. 2569): A=ชื่อ B=นามสกุล C=ว่าง D=Email E=เบอร์
//   F=ประเภทที่พัก G=ช่องทางชำระ H=พื้นที่ I=วันสะดวก J=เวลา K=สินค้า L=วันลงทะเบียน
// ฟอร์มเบอร์คอลัมน์ D: A=Email B=ชื่อ C=นามสกุล D=Phone E=บูโร F=ที่พัก
//   G=ชำระ H=พื้นที่ I=วันสะดวก J=เวลา K=สินค้า
// ฟอร์มเก่า (B=Final page / End page): A=Email C=ชื่อ D=นามสกุล E=Phone
//   F=ชำระ G=บูโร H=ที่พัก I=พื้นที่ J=วันสะดวก K=สินค้า L=เวลา
// ทั้งสามฟอร์ม: M=Action N=Epromoter O=Remark
function tiktokPhoneText(v, disp) {
  return cleanDisplay(v, disp).replace(/[\s\u00a0\-]+/g, '');
}
function isTikTokPhone(v) {
  var d = clean(v).replace(/\D/g, '');
  if (d.length >= 11 && d.indexOf('66') === 0) d = '0' + d.slice(2);
  if (d.length === 9) d = '0' + d;
  return d.length >= 9 && d.length <= 12;
}
function tiktokNamePart(v) {
  var s = clean(v);
  if (!s || s === '#N/A' || s.toUpperCase() === 'N/A' || s.toLowerCase() === 'null' || s === '-') return '';
  return s;
}
function tiktokHasAt(v) {
  return clean(v).indexOf('@') !== -1;
}
function tiktokIsLeadPage(v) {
  var s = clean(v).toLowerCase();
  return s.indexOf('final page') !== -1 || s.indexOf('end page') !== -1;
}
function tiktokIsRegisteredAt(v, disp) {
  var s = metaCellText(v, disp);
  if (!s || s.toLowerCase() === 'null') return false;
  if (/(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.)/.test(s)) return true;
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(s)) return true;
  if (/^\d{1,2}[\/.]\d{1,2}[\/.]\d{2,4}/.test(s)) return true;
  return v instanceof Date;
}
function tiktokPaymentAndHousing(fRaw, gRaw) {
  var f = tiktokNamePart(fRaw);
  var g = tiktokNamePart(gRaw);
  var pays = [];
  var housing = '';
  if (isMetaPaymentChannel(f)) pays.push(f);
  else if (f) housing = normalizeHousingType(f);
  if (isMetaPaymentChannel(g)) pays.push(g);
  else if (g && !housing) housing = normalizeHousingType(g);
  return { paymentChannel: pays.join(' · '), housingType: housing };
}
function isTikTokNameFirst(row, disp, phoneE) {
  if (!isTikTokPhone(phoneE)) return false;
  if (tiktokHasAt(row[0]) || tiktokIsLeadPage(row[1])) return false;
  if (tiktokHasAt(row[3])) return true;
  return tiktokIsRegisteredAt(row[11], disp && disp[11]);
}
function parseTikTokRow(row, disp) {
  var phoneD = tiktokPhoneText(row[3], disp && disp[3]);
  var phoneE = tiktokPhoneText(row[4], disp && disp[4]);
  if (isTikTokNameFirst(row, disp, phoneE)) {
    var payHome = tiktokPaymentAndHousing(row[5], row[6]);
    var emailD = tiktokNamePart(row[3]);
    return {
      name:           (tiktokNamePart(row[0]) + ' ' + tiktokNamePart(row[1])).trim(),
      phone:          phoneE,
      email:          emailD.indexOf('@') !== -1 ? emailD : '',
      age:            '',
      contactTime:    tiktokNamePart(row[9]),
      convenientDate: metaCellText(row[8], disp && disp[8]),
      paymentChannel: payHome.paymentChannel,
      creditBureau:   '',
      province:       tiktokNamePart(row[7]),
      housingType:    payHome.housingType,
      productType:    tiktokNamePart(row[10]),
      registeredAt:   metaCellText(row[11], disp && disp[11]),
      lineId:         '',
      tiktokLayout:   'name-first'
    };
  }
  var email = tiktokNamePart(row[0]);
  if (isTikTokPhone(phoneD) && !isTikTokPhone(phoneE)) {
    var firstN = tiktokNamePart(row[1]), lastN = tiktokNamePart(row[2]);
    return {
      name:           (firstN + ' ' + lastN).trim(),
      phone:          phoneD,
      email:          email,
      age:            '',
      contactTime:    clean(row[9]),
      convenientDate: cleanDisplay(row[8], disp && disp[8]),
      paymentChannel: clean(row[6]),
      creditBureau:   clean(row[4]),
      province:       clean(row[7]),
      housingType:    normalizeHousingType(clean(row[5])),
      productType:    clean(row[10]),
      lineId:         '',
      tiktokLayout:   'phone-d'
    };
  }
  var first = tiktokNamePart(row[2]), last = tiktokNamePart(row[3]);
  return {
    name:           (first + ' ' + last).trim(),
    phone:          phoneE,
    email:          email,
    age:            '',
    contactTime:    clean(row[11]),
    convenientDate: cleanDisplay(row[9], disp && disp[9]),
    paymentChannel: clean(row[5]),
    creditBureau:   clean(row[6]),
    province:       clean(row[8]),
    housingType:    normalizeHousingType(clean(row[7])),
    productType:    clean(row[10]),
    lineId:         '',
    tiktokLayout:   'final-page'
  };
}

// ── Meta Densu July / Meta ITAX parse ─────────────────
// A=ช่องทางชำระ C=จังหวัด D=ที่อยู่(บ้านเดี่ยว/คอนโด) E=สินค้า
// F=วันที่สะดวก G=ช่วงเวลาติดต่อ H=ชื่อ I=อายุ J=เบอร์ K=email
// N=สถานะ O=Epromoter P=หมายเหตุ
function parseMetaDensuJulyRow(row, disp) {
  var ageRaw = calcAge(row[8]);
  var age = (String(ageRaw).replace(/\D/g,'').length >= 9) ? '' : ageRaw;
  return {
    name:           clean(row[7]),
    phone:          cleanDisplay(row[9], disp&&disp[9]),
    email:          clean(row[10]),
    age:            age,
    contactTime:    clean(row[6]),
    convenientDate: cleanDisplay(row[5], disp&&disp[5]),
    paymentChannel: clean(row[0]),
    province:       clean(row[2]),
    housingType:    normalizeHousingType(clean(row[3])),
    productType:    clean(row[4]),
    lineId:         ''
  };
}

// ── Meta Densu Oct — สองโครงในแท็บเดียวกัน ─────────────
// ใหม่ (2 ต.ค. 2569 เป็นต้นไป):
//   A=ชื่อ นามสกุล B=Email C=เบอร์ D=เคยติดบูโร E=ที่อยู่ F=ชำระ
//   G=จังหวัด H=วันที่สะดวก I=เวลา J=สินค้า K=วันเวลาที่ลงทะเบียน
//   N=Status O=Epromoter P=บันทึกกิจกรรม
// เก่า: parseMetaDensuJulyRow (A=ชำระ H=ชื่อ J=เบอร์)
function isMetaPaymentChannel(v) {
  var s = clean(v).replace(/\s+/g, '');
  if (!s) return false;
  return s.indexOf('หักบัญชี') === 0 || s.indexOf('บัตรเครดิต') === 0 || s.indexOf('บัตรเดบิต') === 0;
}
function metaCellText(v, disp) {
  if (v instanceof Date || typeof v === 'number') return String(disp == null ? v : disp).trim();
  return clean(disp || v);
}
// เบอร์จริงต้องมีแต่ตัวเลข/ขีด/เว้นวรรค — กันวันเวลาลงทะเบียน
// เช่น "17 ต.ค. 2026 15:55:25" (ตัวเลข 12 หลัก) ถูกนับเป็นเบอร์
function isMetaPhoneText(v) {
  var s = clean(v);
  if (!s || !/^[+\d\s\-().]+$/.test(s)) return false;
  return isTikTokPhone(s);
}
// วันเวลาลงทะเบียน (Date / ตัวเลขวันที่ของชีต / ข้อความที่มีปี+เวลา หรือเดือนไทย)
function isMetaDateTimeCell(v, disp) {
  if (v instanceof Date) return true;
  var s = clean(disp || v);
  if (!s) return false;
  if (/(ม\.?ค|ก\.?พ|มี\.?ค|เม\.?ย|พ\.?ค|มิ\.?ย|ก\.?ค|ส\.?ค|ก\.?ย|ต\.?ค|พ\.?ย|ธ\.?ค)\./.test(s) && /\d{4}/.test(s)) return true;
  if (/\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}/.test(s)) return true;
  if (/(25[6-7]\d|20[2-3]\d)/.test(s) && /\d{1,2}:\d{2}/.test(s)) return true;
  return false;
}
function isMetaOctNewLayout(row, disp) {
  if (isMetaPaymentChannel(row[0])) return false;
  var phoneC = metaCellText(row[2], disp && disp[2]);
  var phoneJ = metaCellText(row[9], disp && disp[9]);
  if (!isMetaPhoneText(phoneC)) return false;
  // โครงเก่า: J = เบอร์จริง · โครงใหม่: J = สินค้า หรือ วันเวลาลงทะเบียน (แถวต้นเดือน)
  if (isMetaPhoneText(phoneJ)) return false;
  return true;
}
function parseMetaDensuOctRow(row, disp) {
  if (!isMetaOctNewLayout(row, disp)) {
    var old = parseMetaDensuJulyRow(row, disp);
    old.metaLayout = 'july';
    old.creditBureau = clean(row[1]);
    return old;
  }
  // แถวโครงใหม่บางช่วง J = วันเวลาลงทะเบียน (ไม่มีสินค้าใน J) → สลับ J/K ตามชนิดข้อมูล
  var colJ = metaCellText(row[9], disp && disp[9]);
  var colK = row.length > 10 ? metaCellText(row[10], disp && disp[10]) : '';
  var jIsDate = isMetaDateTimeCell(row[9], disp && disp[9]);
  var kIsDate = row.length > 10 && isMetaDateTimeCell(row[10], disp && disp[10]);
  var productType = colJ, registeredAt = colK;
  if (jIsDate && !kIsDate) { productType = colK; registeredAt = colJ; }
  return {
    name:           clean(row[0]),
    phone:          metaCellText(row[2], disp && disp[2]),
    email:          clean(row[1]),
    age:            '',
    contactTime:    clean(row[8]),
    convenientDate: metaCellText(row[7], disp && disp[7]),
    paymentChannel: clean(row[5]),
    creditBureau:   clean(row[3]),
    province:       clean(row[6]),
    housingType:    normalizeHousingType(clean(row[4])),
    productType:    productType,
    registeredAt:   registeredAt,
    lineId:         '',
    metaLayout:     'oct-new'
  };
}

// ── Meta Densu Nov — ฟอร์มใหม่ (J=Email K=เบอร์) + fallback แถวเก่าในแท็บเดียวกัน ──
function metaNovPhone(v, d) {
  var s = metaCellText(v, d).replace(/^p:/i, '').replace(/\s+/g, '');
  if (/^\+66\d{8,9}$/.test(s)) s = '0' + s.slice(3);
  return s;
}
function isMetaNovLayout(row, disp) {
  if (!row || row.length < 11) return false;
  var email = clean(row[9]);
  if (email.indexOf('@') < 0) return false;
  return isMetaPhoneText(metaNovPhone(row[10], disp && disp[10]));
}
function parseMetaDensuNovRow(row, disp) {
  if (!isMetaNovLayout(row, disp)) return parseMetaDensuOctRow(row, disp);
  var ageRaw = calcAge(row[8]);
  var age = (String(ageRaw).replace(/\D/g,'').length >= 9) ? '' : ageRaw;
  return {
    name:           clean(row[7]),
    phone:          metaNovPhone(row[10], disp && disp[10]),
    email:          clean(row[9]),
    age:            age,
    contactTime:    clean(row[6]),
    convenientDate: metaCellText(row[5], disp && disp[5]),
    paymentChannel: clean(row[0]),
    creditBureau:   clean(row[1]),
    province:       clean(row[2]),
    housingType:    normalizeHousingType(clean(row[3])),
    productType:    clean(row[4]),
    lineId:         '',
    metaLayout:     'nov-new'
  };
}

function isJuly2026Row(row, dateCol, dispRow) {
  var v = row[dateCol];
  var dispVal = dispRow && dispRow[dateCol];
  if (v === null || v === undefined || v === '') return false;
  var d;
  if (v instanceof Date) d = v;
  else if (typeof v === 'number' && v > 1000) d = new Date(Math.round((v - 25569) * 86400 * 1000));
  else {
    var s = clean(dispVal || v);
    var m = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) {
      var y = parseInt(m[3], 10);
      if (y >= 2500) y -= 543;
      d = new Date(y, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
    }
  }
  if (!d || isNaN(d.getTime())) return false;
  return d.getFullYear() === 2026 && d.getMonth() === 6;
}

// ── Dedup Meta Densu Oct + แท็บเดือนก่อน (Oct ชนะถ้าเบอร์ซ้ำ) ──
var META_PAIR = {'Meta Densu Nov':true, 'Meta Densu Oct':true, 'Meta Densu Sep':true, 'Meta Densu Aug':true, 'Meta Densu July':true, 'Meta Densu':true};
var SOURCE_PRIORITY = {
  'Meta Densu Nov': 0.5,
  'Meta Densu Oct': 1,
  'Meta Densu Sep': 2,
  'Meta Densu Aug': 3,
  'Meta Densu July': 4,
  'Meta Densu': 5
};

function phoneKey(phone) {
  var d = clean(phone).replace(/\D/g, '');
  if (d.length >= 11 && d.indexOf('66') === 0) d = '0' + d.slice(2);
  if (d.length === 9) d = '0' + d;
  return d.length >= 9 ? d : '';
}

function pickPreferredCustomer(a, b) {
  var pa = SOURCE_PRIORITY[a.source] || 50;
  var pb = SOURCE_PRIORITY[b.source] || 50;
  if (pa !== pb) return pa < pb ? a : b;
  var sa = clean(a.status).length, sb = clean(b.status).length;
  if (sa !== sb) return sa > sb ? a : b;
  return (a.row || 0) >= (b.row || 0) ? a : b;
}

function dedupeMetaOnly(list) {
  var byPhone = {}, noPhone = [], out = [], k, i, a;
  for (i = 0; i < list.length; i++) {
    var c = list[i];
    var key = phoneKey(c.phone);
    if (!key) { noPhone.push(c); continue; }
    if (!byPhone[key]) { byPhone[key] = {p: c, alts: []}; continue; }
    var bucket = byPhone[key];
    var winner = pickPreferredCustomer(bucket.p, c);
    var loser  = winner === bucket.p ? c : bucket.p;
    bucket.p = winner;
    bucket.alts.push({source: loser.source, row: loser.row, status: loser.status});
  }
  for (k in byPhone) {
    var b = byPhone[k], p = b.p;
    if (b.alts.length) {
      p.altRows = b.alts;
      p.sourceMerged = p.source;
      for (a = 0; a < b.alts.length; a++) {
        if (p.sourceMerged.indexOf(b.alts[a].source) === -1)
          p.sourceMerged += ' · ' + b.alts[a].source;
      }
    }
    out.push(p);
  }
  return out.concat(noPhone);
}

function dedupeCustomers(list) {
  var meta = [], rest = [], i, id = 1;
  for (i = 0; i < list.length; i++) {
    if (META_PAIR[list[i].source]) meta.push(list[i]);
    else rest.push(list[i]);
  }
  var merged = dedupeMetaOnly(meta).concat(rest);
  for (i = 0; i < merged.length; i++) merged[i].id = id++;
  return merged;
}

// ════════════════════════════════════════════════════════
//  [V111 · 24 พ.ย. 2569] โหลด CRM เร็ว: Snapshot + Overlay + เขียนครั้งเดียว
//  1) rebuildSnapshots (trigger ชั่วโมงละครั้ง 07–21 น. · V116) อ่านชีตรอบเดียว → เตรียมรายชื่อ 12 Epromoter
//     เก็บใน CacheService (gzip) · ข้ามรอบถ้าชีตไม่ถูกแก้ตั้งแต่รอบก่อน
//  2) getCustomers ตอบจาก snapshot ทันที + ทับด้วย overlay (Status/Remark ที่เพิ่งบันทึกจาก CRM)
//     ส่ง v=<version> มา ถ้าไม่มีอะไรเปลี่ยน → notModified (ไม่ต้องส่งรายชื่อทั้งก้อน)
//  3) เขียนชีตแนบ op=<รหัสงาน> → retry ซ้ำไม่เขียนซ้ำ · opStatus ถามได้ว่าบันทึกสำเร็จหรือยัง
//  ติดตั้งครั้งแรก: เลือกฟังก์ชัน setupSnapshots → Run (อนุญาตสิทธิ์) แล้ว Deploy → New version
// ════════════════════════════════════════════════════════
var CRM_PROMOTERS = ['POND','WUTTICHAI','CHANWIT','WICHIT','SHANCHANOK','PAIRAT','TAKDANAI','NOPPARAT','NARASAK','NIWAT','SURASAK','KASETSIRI'];
var SNAP_TTL          = 21600;  // วินาที (6 ชม. = สูงสุดของ CacheService)
var SNAP_CHUNK        = 90000;  // ตัวอักษรต่อชิ้น (CacheService จำกัด 100KB/คีย์)
// [V116] รายชื่อใหม่เข้าวันละ 2–3 รอบ → เตรียมชั่วโมงละครั้ง เฉพาะเวลาทำงาน (ประหยัดโควตา trigger 90 นาที/วัน)
// อยากเห็นรายชื่อใหม่ทันที = กดปุ่ม "โหลด" ใน CRM (อ่านชีตสด) · Status/Remark จาก CRM ขึ้นทันทีผ่าน overlay
var REBUILD_EVERY_HOURS = 1;
var REBUILD_HOUR_FROM   = 7;   // 07:00 เตรียมไว้ก่อนเริ่มงาน
var REBUILD_HOUR_TO     = 21;  // หลัง 21:00 หยุด
var REBUILD_MAX_AGE     = 5 * 60 * 60 * 1000; // ชีตไม่เปลี่ยนก็ rebuild อย่างน้อยทุก 5 ชม. (cache อยู่ได้ 6 ชม.)
var OV_KEY            = 'crm_ov';

var __SS = null, __READ_MEMO = null;
function openSs_() {
  if (!__SS) __SS = SpreadsheetApp.openById(SPREADSHEET_ID);
  return __SS;
}
function readRange_(sheet, lastRow, maxCol, wantDisp) {
  var key = sheet.getSheetId() + ':' + lastRow + ':' + maxCol;
  var hit = __READ_MEMO && __READ_MEMO[key];
  if (hit && (!wantDisp || hit.disp)) return hit;
  var range = sheet.getRange(1, 1, lastRow, maxCol);
  var out = { data: hit ? hit.data : range.getValues(), disp: wantDisp ? range.getDisplayValues() : null };
  if (__READ_MEMO) __READ_MEMO[key] = out;
  return out;
}

function snapKey_(promoter) { return 'snap_' + normalizeKey(promoter); }

function snapPut_(promoter, payload, builtAt) {
  try {
    var cache = CacheService.getScriptCache();
    var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(payload), 'application/json')).getBytes());
    var n = Math.ceil(b64.length / SNAP_CHUNK) || 1;
    var meta = { v: builtAt.toString(36) + '-' + b64.length.toString(36), n: n, builtAt: builtAt,
                 count: payload.count, buildMs: payload.ms, bytes: b64.length };
    var k = snapKey_(promoter), obj = {};
    for (var i = 0; i < n; i++) obj[k + '_' + meta.v + '_' + i] = b64.substr(i * SNAP_CHUNK, SNAP_CHUNK);
    cache.putAll(obj, SNAP_TTL);
    cache.put(k + '_meta', JSON.stringify(meta), SNAP_TTL); // meta หลังสุด → ไม่มีวันอ่านเจอชิ้นไม่ครบ
    return meta;
  } catch (e) {
    Logger.log('snapPut_ ' + promoter + ': ' + e);
    return null;
  }
}

function snapGet_(promoter) {
  try {
    var cache = CacheService.getScriptCache();
    var k = snapKey_(promoter);
    var metaRaw = cache.get(k + '_meta');
    if (!metaRaw) return null;
    var meta = JSON.parse(metaRaw), keys = [];
    for (var i = 0; i < meta.n; i++) keys.push(k + '_' + meta.v + '_' + i);
    var got = cache.getAll(keys), parts = [];
    for (var j = 0; j < keys.length; j++) {
      if (!got[keys[j]]) return null;
      parts.push(got[keys[j]]);
    }
    var json = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(parts.join('')), 'application/x-gzip')).getDataAsString('UTF-8');
    return { meta: meta, payload: JSON.parse(json) };
  } catch (e) {
    Logger.log('snapGet_ ' + promoter + ': ' + e);
    return null;
  }
}

// ── Overlay: ค่าที่ CRM เพิ่งเขียน (ยังไม่อยู่ใน snapshot) ──
function ovGet_() {
  try {
    var s = CacheService.getScriptCache().get(OV_KEY);
    return s ? JSON.parse(s) : {};
  } catch (e) { return {}; }
}
function ovSave_(ov) {
  var keys = Object.keys(ov);
  var s = JSON.stringify(ov);
  // กันเกิน 100KB: ทิ้งรายการเก่าสุดก่อน
  if (s.length > 95000) {
    keys.sort(function(a, b) { return ov[a].t - ov[b].t; });
    while (keys.length && s.length > 90000) { delete ov[keys.shift()]; s = JSON.stringify(ov); }
  }
  CacheService.getScriptCache().put(OV_KEY, s, SNAP_TTL);
}
function ovPut_(sheetName, rowNum, fields) {
  try {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(8000)) return;
    try {
      var ov = ovGet_();
      var key = sheetName + '|' + rowNum;
      var cur = ov[key] || {};
      for (var f in fields) if (fields.hasOwnProperty(f)) cur[f] = fields[f];
      cur.t = Date.now();
      ov[key] = cur;
      ovSave_(ov);
    } finally { lock.releaseLock(); }
  } catch (e) { Logger.log('ovPut_: ' + e); }
}
function ovPrune_(olderThan) {
  try {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(8000)) return;
    try {
      var ov = ovGet_(), changed = false;
      for (var k in ov) if (ov.hasOwnProperty(k) && ov[k].t < olderThan) { delete ov[k]; changed = true; }
      if (changed) ovSave_(ov);
    } finally { lock.releaseLock(); }
  } catch (e) { Logger.log('ovPrune_: ' + e); }
}
function applyOverlay_(payload, builtAt, ov) {
  var maxT = 0, list = payload.data || [];
  if (!Object.keys(ov).length) return 0;
  for (var i = 0; i < list.length; i++) {
    var c = list[i];
    var o = ov[c.source + '|' + c.row];
    if (!o || o.t < builtAt) continue;
    if (o.hasOwnProperty('status')) c.status = o.status;
    if (o.hasOwnProperty('notes')) c.notes = o.notes;
    if (o.t > maxT) maxT = o.t;
  }
  return maxT;
}

// ── getCustomers แบบเร็ว ──
function getCustomersFast(promoter, clientVersion, fresh) {
  var t0 = Date.now();
  var snap = fresh ? null : snapGet_(promoter);
  var payload, meta;
  if (snap) {
    payload = snap.payload; meta = snap.meta;
  } else {
    payload = getCustomers(promoter);           // อ่านชีตสด (ครั้งแรก / cache หาย / กดโหลดใหม่)
    meta = snapPut_(promoter, payload, t0) || { v: 'live' + t0.toString(36), builtAt: t0 };
  }
  var maxT = applyOverlay_(payload, meta.builtAt, ovGet_());
  var version = meta.v + (maxT ? '.' + maxT.toString(36) : '');
  if (clientVersion && clientVersion === version) {
    return { success:true, notModified:true, version:version, builtAt:meta.builtAt, ms:Date.now() - t0 };
  }
  payload.version = version;
  payload.builtAt = meta.builtAt;
  payload.cached  = !!snap;
  payload.buildMs = payload.ms;
  payload.ms      = Date.now() - t0;
  return payload;
}

// ── Trigger: เตรียม snapshot ชั่วโมงละครั้ง (07:00–21:00) ──
function rebuildSnapshots(force) {
  force = (force === true);
  var cache = CacheService.getScriptCache();
  var props = PropertiesService.getScriptProperties();
  if (cache.get('crm_rebuilding')) return 'busy';
  var lastBuild = Number(props.getProperty('snapLastBuild') || 0);
  if (!force) {
    var hour = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'H'));
    if (hour < REBUILD_HOUR_FROM || hour >= REBUILD_HOUR_TO) return 'skip (นอกเวลาทำงาน ' + hour + ':00)';
    var lastUpd = 0;
    try { lastUpd = DriveApp.getFileById(SPREADSHEET_ID).getLastUpdated().getTime(); } catch (e) {}
    var allPresent = CRM_PROMOTERS.every(function(p) { return !!cache.get(snapKey_(p) + '_meta'); });
    if (allPresent && lastUpd && lastUpd < lastBuild && Date.now() - lastBuild < REBUILD_MAX_AGE) return 'skip (ชีตไม่เปลี่ยน)';
  }
  cache.put('crm_rebuilding', '1', 330);
  var t0 = Date.now(), done = [], failed = [];
  __READ_MEMO = {};
  try {
    for (var i = 0; i < CRM_PROMOTERS.length; i++) {
      var p = CRM_PROMOTERS[i];
      try {
        var payload = getCustomers(p);
        if (snapPut_(p, payload, t0)) done.push(p + ':' + payload.count); else failed.push(p);
      } catch (e) { failed.push(p + ' ' + e); }
    }
    props.setProperty('snapLastBuild', String(t0));
    props.setProperty('snapLastBuildMs', String(Date.now() - t0));
    props.setProperty('snapLastResult', JSON.stringify({ done: done, failed: failed }).slice(0, 8000));
    ovPrune_(t0);
  } finally {
    __READ_MEMO = null;
    cache.remove('crm_rebuilding');
  }
  var msg = 'rebuilt ' + done.length + '/' + CRM_PROMOTERS.length + ' in ' + Math.round((Date.now() - t0) / 1000) + 's' + (failed.length ? ' · failed: ' + failed.join(', ') : '');
  Logger.log(msg);
  return msg;
}

// ── ติดตั้ง: Run ฟังก์ชันนี้ครั้งเดียวในหน้า Apps Script ──
function setupSnapshots() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'rebuildSnapshots') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('rebuildSnapshots').timeBased().everyHours(REBUILD_EVERY_HOURS).create();
  var msg = rebuildSnapshots(true);
  Logger.log('ติดตั้ง trigger ทุก ' + REBUILD_EVERY_HOURS + ' ชม. (' + REBUILD_HOUR_FROM + ':00–' + REBUILD_HOUR_TO + ':00) แล้ว · ' + msg);
  return msg;
}

function snapStatus() {
  var cache = CacheService.getScriptCache();
  var props = PropertiesService.getScriptProperties();
  var list = {};
  CRM_PROMOTERS.forEach(function(p) {
    var m = cache.get(snapKey_(p) + '_meta');
    list[p] = m ? JSON.parse(m) : null;
  });
  var triggers = ScriptApp.getProjectTriggers().filter(function(t) { return t.getHandlerFunction() === 'rebuildSnapshots'; }).length;
  var lb = Number(props.getProperty('snapLastBuild') || 0);
  return { success:true, triggers:triggers, lastBuild: lb ? new Date(lb).toString() : '',
           lastBuildMs: Number(props.getProperty('snapLastBuildMs') || 0),
           lastResult: props.getProperty('snapLastResult') || '',
           overlay: Object.keys(ovGet_()).length, snapshots: list };
}

// ── เขียนครั้งเดียวต่อ op (กันบันทึกซ้ำจาก retry / JSONP timeout) ──
function runOnce_(op, fn) {
  op = String(op || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64);
  if (!op) return fn();                          // CRM รุ่นเก่า (ไม่ส่ง op) ทำงานแบบเดิม
  var cache = CacheService.getScriptCache(), key = 'op_' + op, state = null;
  var lock = LockService.getScriptLock();
  if (lock.tryLock(8000)) {
    try {
      state = cache.get(key);
      if (!state) cache.put(key, 'pending', 600);
    } finally { lock.releaseLock(); }
  } else {
    state = cache.get(key);
  }
  if (state === 'pending') {
    for (var i = 0; i < 20; i++) {               // อีกคำขอกำลังเขียนรายการเดียวกัน — รอผล
      Utilities.sleep(1000);
      var s = cache.get(key);
      if (s && s !== 'pending') { var r0 = JSON.parse(s); r0.replay = true; return r0; }
      if (!s) break;
    }
    return { success:false, error:'timeout: รายการนี้กำลังบันทึกอยู่ — รอยืนยันจากชีต' };
  }
  if (state) { var r1 = JSON.parse(state); r1.replay = true; return r1; }
  var res;
  try { res = fn(); } catch (e) { cache.remove(key); throw e; }
  if (res && res.success) cache.put(key, JSON.stringify(res), SNAP_TTL);
  else cache.remove(key);
  return res;
}

function opStatus(op) {
  op = String(op || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 64);
  if (!op) return { success:false, error:'Missing op' };
  var s = CacheService.getScriptCache().get('op_' + op);
  if (!s) return { success:true, done:false, pending:false };
  if (s === 'pending') return { success:true, done:false, pending:true };
  return { success:true, done:true, result:JSON.parse(s) };
}


// ════════════════════════════════════════════════════════
//  [V113 · 25 พ.ย. 2569] รายงานสรุปผลการติดต่อทั้งทีม — เรียกครั้งเดียว
//  ใช้ snapshot ของ 12 Epromoter (+ overlay) ส่งเฉพาะที่รายงานใช้:
//  แหล่งลีด · แถว · Status · "บันทึกล่าสุด 1 บรรทัด" · แถวซ้ำ (altRows)
//  ไม่ส่งชื่อ / ที่อยู่ / อีเมล · เบอร์ → รหัสลับ (hash + salt) ใช้กันนับคนซ้ำเท่านั้น
//  ข้อความซ้ำๆ (เช่น "ไม่รับสายครั้งที่ 1") เก็บเป็นตารางเดียว → ขนาดเล็กมาก
// ════════════════════════════════════════════════════════
function teamSalt_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('teamReportSalt');
  if (!s) { s = Utilities.getUuid(); props.setProperty('teamReportSalt', s); }
  return s;
}
function pseudoPhone_(phone, salt) {
  var k = phoneKey(phone);
  if (!k) return '';
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + k);
  var d = '0';
  for (var i = 0; i < 11; i++) d += String(((bytes[i] % 10) + 10) % 10);
  return d;                                    // 12 หลัก ขึ้นต้น 0 — phoneKey ฝั่ง CRM ใช้ต่อได้ แต่ย้อนเป็นเบอร์จริงไม่ได้
}
function lastNoteLine_(notes) {
  var lines = clean(notes).split(/\r?\n/);
  for (var i = lines.length - 1; i >= 0; i--) {
    var t = clean(lines[i]);
    if (t) return t;
  }
  return '';
}

function getTeamReport() {
  var t0 = Date.now(), ov = ovGet_(), salt = teamSalt_();
  var seen = {}, srcIdx = {}, srcs = [], txtIdx = { '': 0 }, txts = [''], rows = [], live = [];
  function si(s) { s = String(s || ''); if (!srcIdx.hasOwnProperty(s)) { srcIdx[s] = srcs.length; srcs.push(s); } return srcIdx[s]; }
  function ti(s) { s = String(s || ''); if (!txtIdx.hasOwnProperty(s)) { txtIdx[s] = txts.length; txts.push(s); } return txtIdx[s]; }
  __READ_MEMO = {};
  try {
    for (var p = 0; p < CRM_PROMOTERS.length; p++) {
      var name = CRM_PROMOTERS[p];
      var snap = snapGet_(name), payload, builtAt;
      if (snap) { payload = snap.payload; builtAt = snap.meta.builtAt; }
      else {                                   // cache หาย → อ่านชีตสด (อ่านแต่ละแท็บครั้งเดียวด้วย memo)
        builtAt = Date.now();
        payload = getCustomers(name);
        snapPut_(name, payload, builtAt);
        live.push(name);
      }
      applyOverlay_(payload, builtAt, ov);
      var list = payload.data || [];
      for (var i = 0; i < list.length; i++) {
        var c = list[i];
        if (/^\s*sell\s*out/i.test(c.source || '')) continue;   // รายงานไม่รวม Sell out
        var key = c.source + '|' + c.row;
        if (seen[key]) continue;
        seen[key] = 1;
        var alts = (c.altRows || []).map(function(a) { return [si(a.source), a.row, ti(clean(a.status))]; });
        rows.push([si(c.source), c.row, pseudoPhone_(c.phone, salt), ti(clean(c.status)),
                   ti(lastNoteLine_(c.notes)), c.sourceMerged ? ti(c.sourceMerged) : 0, alts]);
      }
    }
  } finally {
    __READ_MEMO = null;
  }
  return { success:true, promoters:CRM_PROMOTERS.slice(), srcs:srcs, txts:txts, rows:rows,
           live:live, ms:Date.now() - t0 };
}
