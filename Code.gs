// ============================================================================
// 1. FUNGSI UTAMA API (DIBACA OLEH WEBSITE MONITORING)
// ============================================================================
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Probing Esol") || ss.getSheets()[0];
    const values = sheet.getDataRange().getDisplayValues();
    
    if (values.length < 2) {
      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        sheetName: sheet.getName(),
        rows: [],
        updatedAt: Utilities.formatDate(new Date(), "Asia/Makassar", "dd/MM/yyyy HH:mm:ss") + " WITA"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    const headers = values[0].map(h => String(h).trim());
    const rows = [];

    for (let i = 1; i < values.length; i++) {
      const rowData = values[i];
      if (rowData.join("").trim() === "") continue;
      
      const obj = {};
      for (let j = 0; j < headers.length; j++) {
        if (headers[j]) {
          let val = rowData[j];
          // Otomatis tambahkan '0' jika kolom NO HP PIC diawali angka '8'
          if (headers[j].toUpperCase() === "NO HP PIC" && /^8\d+/.test(val.trim())) {
            val = "0" + val.trim();
          }
          obj[headers[j]] = val;
        }
      }
      rows.push(obj);
    }

    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      sheetName: sheet.getName(),
      rows: rows,
      updatedAt: Utilities.formatDate(new Date(), "Asia/Makassar", "dd/MM/yyyy HH:mm:ss") + " WITA"
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ============================================================================
// 2. GENERATOR TEMPLATE, DROPDOWN & DATA RAPI (JALANKAN SEKALI DI EDITOR)
// ============================================================================
function buatTemplateDanIsiData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Probing Esol");
  
  if (!sheet) {
    const sheet1 = ss.getSheetByName("Sheet1");
    if (sheet1 && sheet1.getLastRow() === 0) {
      sheet1.setName("Probing Esol");
      sheet = sheet1;
    } else {
      sheet = ss.insertSheet("Probing Esol");
    }
  }

  sheet.clear();
  sheet.getRange("A1:K500").clearDataValidations();

  const headers = [
    "NO",
    "NAMA PELANGGAN",
    "ALAMAT PELANGGAN",
    "JENIS PEKERJAAN",
    "TANGGAL SURVEY & PROBING",
    "NO HP PIC",
    "NAMA PIC",
    "TINDAK LANJUT",
    "POTENSI NILAI",
    "STATUS",
    "SPK"
  ];

  // Nomor HP sudah diperbaiki diawali '0' & penulisan Jenis Pekerjaan diseragamkan
  const initialData = [
    [1, "FUEL PUMP PERTAMINA", "Jl. Airport Ngurah Rai, Tuban, Kec. Kuta, Kab. Badung, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "22/09/2025", "081246882538", "Pak Endrik", "Menunggu Feedback", "", "Menunggu Feedback", "Perlu Follow Up"],
    [2, "PT. HFB (HAPPINES VILLAS)", "Jl. Sri Wedari, Gianyar, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "23/09/2025", "087806982847", "Pak Pras", "Perlu Follow Up", 47500000, "Terbit SPH", "Perlu Follow Up"],
    [3, "BANDARA I GUSTI NGURAH RAI", "Jl. Airport Ngurah Rai, Tuban, Kec. Kuta, Kab. Badung, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "23/09/2025", "081246882538", "Pak Endrik", "Menunggu Feedback", "", "Menunggu Feedback", "Perlu Follow Up"],
    [4, "AYANA RESORT GROUP", "Jimbaran, Kec. Kuta Selatan, Kab. Badung, Bali", "SEWA GENSET", "26/09/2025", "081236001414", "Pak Ernawan", "Ada Perubahan Harga Oleh Mitra", 298224000, "Done", "Sudah PO sesuai SPH Berikutnya"],
    [5, "BALI PECATU GRAHA", "Uluwatu, Pecatu, Kuta Selatan, Kab. Badung, Bali 80361", "PEMELIHARAAN TRAFO & CUBICLE", "04/11/2025", "087861556727", "Pak Wayan Ardika", "Perlu Follow Up", 24810000, "Terbit SPH", "Perlu Follow Up"],
    [6, "LEVEL 21 MALL", "Jl. Teuku Umar No.1, Dauh Puri Klod, Kota Denpasar, Bali", "SEWA UGB DAYA 250KVA", "04/12/2025", "089690807656", "Pak Syaiful Abdi", "Belum Deal", 44000000, "Belum Deal", "Perlu Follow Up"],
    [7, "BULELENG ALAM ASRI", "Ds. Gunungsari, Buleleng", "INSTALASI BARU, EV CHARGING, PEMELIHARAAN TRAFO & CUBICLE", "22/12/2025", "08113920801", "Bu Ayu", "Perlu Follow Up", "", "Perlu Follow Up", "Perlu Follow Up"],
    [8, "UNDIKSHA (Edutel)", "Kaliuntu, Singaraja, Buleleng", "PEMELIHARAAN TRAFO & CUBICLE", "18/12/2025", "08124659129", "Pak Anom", "Perlu Follow Up", 16530940, "Terbit SPH", "Perlu Follow Up"],
    [9, "UNDIKSHA (Kampus Bawah)", "Ahmad Yani, Singaraja, Buleleng", "PEMELIHARAAN TRAFO & CUBICLE", "18/12/2025", "08124659129", "Pak Anom", "Perlu Follow Up", 15697090, "Terbit SPH", "Perlu Follow Up"],
    [10, "UNDIKSHA (Kampus Tengah)", "Jl. Udayana No. 11, Singaraja, Buleleng", "PEMELIHARAAN TRAFO & CUBICLE", "18/12/2025", "08124659129", "Pak Anom", "Perlu Follow Up", 25773050, "Terbit SPH", "Perlu Follow Up"],
    [11, "AIRNAV DENPASAR", "Bandara International Ngurah Rai, Tuban, Badung, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "19/12/2025", "", "", "Done Pengerjaan", 131371140, "Terbit SPH", "Sudah PO sesuai SPH Berikutnya"],
    [12, "TANADEWA RESORT UBUD", "Jl. Padang Getas, Ubud, Kabupaten Gianyar, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "05/01/2026", "081338128644", "I Made Gustina", "Belum Deal", 15600000, "Belum Deal", "Sudah Dengan Mitra Lain"],
    [13, "PERUMDA AIR MINUM TIRTA AMERTHA JATI JEMBRANA", "Jl. Udayana No.29X, Negara, Kabupaten Jembrana, Bali", "PEMBANGUNAN JARINGAN JTR", "14/01/2026", "081234433935", "IB Kurniawan", "Belum Deal", 285770330, "Belum Deal", "Sudah Dengan Mitra Lain"],
    [14, "RSUD BULELENG", "Jl. Ngurah Rai No.30, Singaraja, Buleleng", "PEMELIHARAAN TRAFO & CUBICLE", "20/02/2026", "08123999111", "Bagian Umum", "Terbit SPH", 19795390, "Terbit SPH", "Perlu Follow Up"],
    [15, "RSUD KAB KLUNGKUNG", "Jl. Flamboyan No.40, Semarapura, Klungkung, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "15/03/2026", "08133888222", "Pak Wayan", "Terbit SPH", 16959310, "Terbit SPH", "Perlu Follow Up"],
    [16, "RS MANGUSADA", "Jl. Raya Kapal, Mengwi, Kabupaten Badung, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "12/04/2026", "08124600123", "IPSRS RS", "Done", 153096120, "Done", "PO/SPK BAST"],
    [17, "HARRIS HOTEL SUNSET ROAD", "Jl. Pura Mertasari, Pemogan, Denpasar Selatan, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "18/05/2026", "08199911122", "Chief Eng", "Terbit SPH", 37359420, "Terbit SPH", "Perlu Follow Up"],
    [18, "PT ALKONUSA TEKNIK INTERKON", "Denpasar Selatan, Kota Denpasar, Bali", "PERMOHONAN NIDI DAN SLO", "10/06/2026", "08123456789", "Pak Budi", "Done", 24110800, "Done", "PO/SPK BAST"],
    [19, "BANK BRI KC DENPASAR RENON", "Jl. Dr. Kusuma Atmaja No.1, Panjer, Denpasar Selatan, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "09/07/2026", "087862320238", "Pak IGD Sumantra", "Terbit SPH", 45000000, "Terbit SPH", "Perlu Follow Up"],
    [20, "VISESA UBUD RESORT", "Jl. Suweta, Kecamatan Ubud, Kabupaten Gianyar, Bali", "PEMELIHARAAN TRAFO & CUBICLE", "11/08/2026", "085953883387", "Pak Made Suarjaya", "Terbit SPH", 68500000, "Terbit SPH", "Perlu Follow Up"]
  ];

  // Header Styling
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers])
    .setBackground("#002855")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(1, 32);
  sheet.setFrozenRows(1);

  // Format Tanggal (Kolom E) & No HP (Kolom F) sebagai teks (@) agar angka 0 permanen
  sheet.getRange(2, 5, 500, 2).setNumberFormat("@");
  // Format Potensi Nilai (Kolom I) sebagai Rupiah
  sheet.getRange(2, 9, 500, 1).setNumberFormat('"Rp"#,##0');

  // Isi 20 data awal
  sheet.getRange(2, 1, initialData.length, headers.length).setValues(initialData);

  // Dropdown 1: JENIS PEKERJAAN (Kolom D / ke-4)
  const kerjaRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      "PEMELIHARAAN TRAFO & CUBICLE",
      "SEWA GENSET",
      "SEWA UGB DAYA 250KVA",
      "INSTALASI BARU, EV CHARGING, PEMELIHARAAN TRAFO & CUBICLE",
      "PEMBANGUNAN JARINGAN JTR",
      "PERMOHONAN NIDI DAN SLO",
      "PENAWARAN SPKLU"
    ], true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 4, 500, 1).setDataValidation(kerjaRule);

  // Dropdown 2: TINDAK LANJUT (Kolom H / ke-8) & STATUS (Kolom J / ke-10)
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      "Terbit SPH",
      "Done",
      "Done Pengerjaan",
      "Perlu Follow Up",
      "Menunggu Feedback",
      "Belum Deal",
      "Ada Perubahan Harga Oleh Mitra"
    ], true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 8, 500, 1).setDataValidation(statusRule);
  sheet.getRange(2, 10, 500, 1).setDataValidation(statusRule);

  // Dropdown 3: SPK (Kolom K / ke-11)
  const spkRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      "Perlu Follow Up",
      "Sudah PO sesuai SPH Berikutnya",
      "PO/SPK BAST",
      "Sudah Dengan Mitra Lain"
    ], true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 11, 500, 1).setDataValidation(spkRule);

  // Rapikan lebar kolom
  sheet.autoResizeColumns(1, headers.length);
  sheet.setColumnWidth(3, 280);
  sheet.setColumnWidth(4, 245);
}