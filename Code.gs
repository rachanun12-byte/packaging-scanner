const SHEET_MASTER = 'Master';
const SHEET_LOG = 'Log';
const SCAN_TOKEN = 'CHANGE_ME_TOKEN';

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, service: 'packaging-inventory-api' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (body.token !== SCAN_TOKEN) {
      return jsonResponse({ success: false, message: 'รหัสยืนยันไม่ถูกต้อง' });
    }

    const result = recordScan(
      body.barcode,
      body.mode,
      body.qty,
      body.scannerName,
      body.note
    );

    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ success: false, message: 'เกิดข้อผิดพลาดฝั่งเซิร์ฟเวอร์: ' + err.message });
  }
}

function recordScan(barcode, mode, qty, scannerName, note) {
  const code = String(barcode || '').trim();
  const type = String(mode || 'OUT').toUpperCase() === 'IN' ? 'IN' : 'OUT';
  const amount = Math.max(1, Number(qty) || 1);
  const staff = String(scannerName || '').trim();
  const remark = String(note || '').trim();

  if (!code) {
    return { success: false, message: 'ไม่พบรหัสบาร์โค้ด' };
  }
  if (!staff) {
    return { success: false, message: 'กรุณาระบุชื่อผู้สแกน' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName(SHEET_MASTER);
  const logSheet = ss.getSheetByName(SHEET_LOG);

  if (!masterSheet || !logSheet) {
    return { success: false, message: 'ไม่พบแท็บ Master หรือ Log ในชีต' };
  }

  const lastRow = masterSheet.getLastRow();
  if (lastRow < 2) {
    return { success: false, message: 'ไม่มีข้อมูลสินค้าในแท็บ Master' };
  }

  // Master columns: A=Barcode, B=Name, F=Current Stock, G=Min Stock, H=Unit
  const values = masterSheet.getRange(2, 1, lastRow - 1, 8).getValues();
  let foundRow = -1;
  let itemName = '';
  let currentStock = 0;
  let minStock = 0;
  let unit = '';

  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === code) {
      foundRow = i + 2;
      itemName = String(values[i][1] || code);
      currentStock = Number(values[i][5] || 0);
      minStock = Number(values[i][6] || 0);
      unit = String(values[i][7] || 'ชิ้น');
      break;
    }
  }

  if (foundRow === -1) {
    return { success: false, message: 'ไม่พบรหัสสินค้า: ' + code };
  }

  const delta = type === 'IN' ? amount : -amount;
  const nextStock = currentStock + delta;

  // หากชีตใช้สูตรคำนวณคอลัมน์ F อยู่แล้ว ให้ลบบรรทัด setValue ด้านล่างออกได้
  masterSheet.getRange(foundRow, 6).setValue(nextStock);

  const now = new Date();
  // Log A:G -> Timestamp, Type, Barcode, Name, Qty, Scanner, Note
  logSheet.appendRow([now, type, code, itemName, amount, staff, remark]);

  const isLow = nextStock <= minStock;
  const actionLabel = type === 'IN' ? 'รับเข้า' : 'เบิกออก';

  return {
    success: true,
    type: type,
    isLow: isLow,
    message: `${actionLabel} ${itemName} (${type === 'IN' ? '+' : '-'}${amount} ${unit})`,
    stock: `คงเหลือประมาณ ${nextStock} ${unit}${isLow ? ' (ต่ำกว่าเกณฑ์ขั้นต่ำ ' + minStock + ')' : ''}`
  };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
