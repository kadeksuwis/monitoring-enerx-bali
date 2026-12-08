/**
 * Monitoring Ener-X Hub & UID Bali 2026 - API (Google Apps Script)
 * Sumber utama: Sheet 'Probing Esol'
 */

const SHEET_UTAMA = 'Probing Esol';

function doGet(e) {
  return prosesRequest(e);
}

function doPost(e) {
  return prosesRequest(e);
}

function prosesRequest(e) {
  let out;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_UTAMA);
    
    // Fallback otomatis jika nama sheet sedikit berbeda
    if (!sheet) {
      const sheets = ss.getSheets();
      sheet = sheets.find(s => s.getName().toLowerCase().includes('probing esol')) ||
              sheets.find(s => s.getName().toLowerCase().includes('probing')) ||
              sheets[0];
    }

    const raw = sheet.getDataRange().getValues();
    if (raw.length < 2) {
      out = { ok: true, sheetName: sheet.getName(), updatedAt: formatWaktu(), rows: [] };
    } else {
      let headerIdx = 0;
      for (let i = 0; i < Math.min(5, raw.length); i++) {
        const rowStr = raw[i].map(c => String(c).trim().toUpperCase());
        if (rowStr.includes('NAMA PELANGGAN') || rowStr.includes('STATUS')) {
          headerIdx = i;
          break;
        }
      }

      const headers = raw[headerIdx].map(h => String(h).trim());
      const rows = [];

      for (let r = headerIdx + 1; r < raw.length; r++) {
        const row = raw[r];
        const obj = {};
        let hasContent = false;

        headers.forEach((h, c) => {
          if (!h) return;
          let val = row[c];
          if (val instanceof Date) {
            val = Utilities.formatDate(val, 'Asia/Makassar', 'yyyy-MM-dd');
          } else if (val === null || val === undefined) {
            val = '';
          } else {
            val = String(val).trim();
          }
          obj[h] = val;
          if (h !== 'NO' && val !== '') hasContent = true;
        });

        if (hasContent && obj['NAMA PELANGGAN']) {
          rows.push(obj);
        }
      }

      out = {
        ok: true,
        sheetName: sheet.getName(),
        updatedAt: formatWaktu(),
        rows: rows
      };
    }
  } catch (err) {
    out = { ok: false, error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatWaktu() {
  return Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm:ss') + ' WITA';
}