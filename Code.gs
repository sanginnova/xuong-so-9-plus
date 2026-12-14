/**
 * XưởngSố 9+ (SmartLab QR) — Google Apps Script Backend (Tùy chọn đồng bộ đa thiết bị)
 * Lưu trữ trạng thái thiết bị/đồ nghề và nhật ký xưởng vào 2 sheet: Thiet_Bi, Nhat_Ky
 */

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.appendRow(headers);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#064e3b').setFontColor('#ffffff');
    }
  }
  return sh;
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shDev = getOrCreateSheet_('Thiet_Bi', ['Ma_TB', 'Ten_TB', 'Khu_Vuc', 'Trang_Thai', 'Nguoi_Giu', 'Loi_Hong', 'Bao_Duong', 'Chu_Ky_Ngay', 'JSON_Full']);
  const shLog = getOrCreateSheet_('Nhat_Ky', ['Thoi_Gian', 'Ma_TB', 'Ten_TB', 'Hanh_Dong', 'Nguoi_Thuc_Hien', 'Chi_Tiet']);

  const devRows = shDev.getDataRange().getValues().slice(1).map(r => {
    try { return JSON.parse(r[8]); } catch (err) { return null; }
  }).filter(Boolean);

  const logRows = shLog.getDataRange().getValues().slice(1).map(r => ({
    time: r[0], code: r[1], deviceName: r[2], action: r[3], actor: r[4], detail: r[5]
  }));

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, devices: devRows, logs: logRows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.fn === 'syncWorkshopState') {
      const shDev = getOrCreateSheet_('Thiet_Bi', ['Ma_TB', 'Ten_TB', 'Khu_Vuc', 'Trang_Thai', 'Nguoi_Giu', 'Loi_Hong', 'Bao_Duong', 'Chu_Ky_Ngay', 'JSON_Full']);
      const shLog = getOrCreateSheet_('Nhat_Ky', ['Thoi_Gian', 'Ma_TB', 'Ten_TB', 'Hanh_Dong', 'Nguoi_Thuc_Hien', 'Chi_Tiet']);

      if (Array.isArray(req.devices)) {
        shDev.getRange(2, 1, Math.max(1, shDev.getLastRow()), 9).clearContent();
        if (req.devices.length) {
          const rows = req.devices.map(d => [
            d.code, d.name, d.zone, d.status, d.borrower || '', d.faultReason || '', d.lastMaint || '', d.cycleDays || 30, JSON.stringify(d)
          ]);
          shDev.getRange(2, 1, rows.length, 9).setValues(rows);
        }
      }

      if (Array.isArray(req.logs)) {
        shLog.getRange(2, 1, Math.max(1, shLog.getLastRow()), 6).clearContent();
        if (req.logs.length) {
          const lrows = req.logs.map(l => [l.time, l.code, l.deviceName, l.action, l.actor, l.detail]);
          shLog.getRange(2, 1, lrows.length, 6).setValues(lrows);
        }
      }

      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, message: 'Đã đồng bộ dữ liệu xưởng lên Google Sheets.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, message: 'Hành động không hợp lệ.' }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
