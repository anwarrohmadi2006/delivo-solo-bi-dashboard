/**
 * Google Apps Script - Kimball ETL Engine & Secure Read-Only API (Delivo Solo)
 * Arsitektur: Google Sheets (Raw Input) -> Batch ETL (LockService) -> Kimball Mart -> doPost(e) -> Streamlit
 */

// Menyimpan konfigurasi tiga Google Sheets asli terpisah: Raw (baca-saja), Staging, dan Data Warehouse
const CONFIG = {
  RAW_SPREADSHEET_ID: "1flBjzknQ4RYXNm_xNtq_7F0b8o-pyuXm0zMe8TAPngs",      // Baca-saja, jangan diubah
  STAGING_SPREADSHEET_ID: "12zNpl7uiRO3fFvl2VHSMfMHzZrE_bBkUMhLL_Ssenls",  // Tujuan tab ETL_QUARANTINE
  DW_SPREADSHEET_ID: "1QZDzKd5YlJj87V3UU2ZzTAZ-aHHNjVlLlmyihMNgvic",       // Tujuan tab ETL_FACT_SHIPMENT, ETL_FACT_DAILY, META_SYNC
};

// Membuka spreadsheet sumber atau tujuan dengan fallback ke file aktif bila terikat (container-bound)
function bukaSpreadsheetAman(id) {
  if (id && id.trim() !== "") return SpreadsheetApp.openById(id.trim());
  return SpreadsheetApp.getActiveSpreadsheet();
}

// Menambahkan menu sinkronisasi manual di bilah atas Google Sheets
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Delivo BI")
    .addItem("Sync Kimball Sekarang", "runKimballETL")
    .addToUi();
}

// Menjalankan proses ETL Kimball 5 ekspedisi secara atomik dengan pengunci LockService
function runKimballETL() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    throw new Error("Proses ETL sedang berjalan oleh pemicu lain.");
  }
  try {
    // Membuka Raw hanya untuk membaca; menulis hasil ETL hanya ke Staging dan Data Warehouse
    const ssRaw = bukaSpreadsheetAman(CONFIG.RAW_SPREADSHEET_ID);
    const ssStaging = bukaSpreadsheetAman(CONFIG.STAGING_SPREADSHEET_ID);
    const ssDW = bukaSpreadsheetAman(CONFIG.DW_SPREADSHEET_ID);
    const hasilValid = [];
    const hasilKarantina = [];
    const petaPengirim = {};
    let nextShipperKey = 1;

    // Memproses seluruh lima tab sumber mentah sesuai aturan masing-masing ekspedisi
    const konfigTab = [
      { nama: "Lion", skip: 1, mode: "lion" },
      { nama: "WAHANA", skip: 2, mode: "wahana" },
      { nama: "TIKI", skip: 1, mode: "tiki" },
      { nama: "JNE", skip: 1, mode: "jne" },
      { nama: "JNT", skip: 1, mode: "jnt" },
    ];

    konfigTab.forEach((cfg) => {
      const ws = ssRaw.getSheetByName(cfg.nama);
      if (!ws) return;
      const rows = ws.getDataRange().getValues();
      let lastDate = null;

      for (let r = cfg.skip; r < rows.length; r++) {
        const row = rows[r];
        const kosong = row.every((c) => c === "" || c === null);
        if (kosong) continue;

        let resiId = "", tgl = null, jam = "", pengirim = "", layanan = "REGULER", berat = 0, ongkir = 0, status = "VALID";
        if (cfg.mode === "lion") {
          resiId = String(row[0] || "").trim();
          tgl = parseTanggalAman(row[1]);
          jam = tgl ? tgl.getHours() : "";
          pengirim = normalisasiPengirim(row[4]);
          layanan = String(row[12] || "REGPACK").trim().toUpperCase();
          berat = Number(row[15] || 0);
          ongkir = Number(row[16] || 0);
          status = String(row[17] || "VALID").trim().toUpperCase();
          if (status === "CNX" || status === "MISSING") {
            hasilKarantina.push([cfg.nama, r + 1, resiId, formatTanggal(tgl), pengirim, layanan, berat, ongkir, status, "V02", "Status batal/hilang"]);
            continue;
          }
        } else if (cfg.mode === "wahana") {
          tgl = parseTanggalAman(row[0]);
          jam = tgl ? tgl.getHours() : "";
          resiId = String(row[1] || "").trim();
          status = String(row[2] || "").trim();
          pengirim = normalisasiPengirim(row[4]);
          berat = Number(row[6] || 0);
          ongkir = Number(row[7] || 0);
          if (status.toLowerCase().includes("batal")) {
            hasilKarantina.push([cfg.nama, r + 1, resiId, formatTanggal(tgl), pengirim, layanan, berat, ongkir, status, "V02", "Status batal"]);
            continue;
          }
        } else if (cfg.mode === "tiki") {
          resiId = String(row[0] || "").trim();
          tgl = parseTanggalAman(row[1]);
          jam = tgl ? tgl.getHours() : "";
          layanan = String(row[3] || "REG").trim().toUpperCase();
          berat = Number(row[5] || 0);
          pengirim = normalisasiPengirim(row[6]);
          // Menormalisasi tarif TIKI dari satuan ribuan ke satuan Rupiah
          ongkir = Number(row[9] || 0) * 1000;
          status = String(row[10] || "TUNAI").trim().toUpperCase();
          if (status === "VOID") {
            hasilKarantina.push([cfg.nama, r + 1, resiId, formatTanggal(tgl), pengirim, layanan, berat, ongkir, status, "V02", "Status VOID"]);
            continue;
          }
        } else if (cfg.mode === "jne") {
          // Mengisi tanggal kosong akibat sel ter-merge menggunakan tanggal baris sebelumnya
          tgl = parseTanggalAman(row[0]) || lastDate;
          lastDate = tgl;
          resiId = `JNE-${r + 1}`;
          pengirim = normalisasiPengirim(row[1]);
          layanan = String(row[2] || "REG").trim().toUpperCase();
          ongkir = Number(row[3] || 0);
        } else if (cfg.mode === "jnt") {
          tgl = parseTanggalAman(row[0]) || lastDate;
          lastDate = tgl;
          resiId = `JNT-${r + 1}`;
          pengirim = normalisasiPengirim(row[1]);
          ongkir = Number(row[2] || 0);
        }

        if (!tgl || ongkir <= 0 || isNaN(ongkir)) {
          hasilKarantina.push([cfg.nama, r + 1, resiId, formatTanggal(tgl), pengirim, layanan, berat, ongkir || 0, status, "V03/V04", "Tanggal atau ongkir tidak valid"]);
          continue;
        }
        if (!petaPengirim[pengirim]) petaPengirim[pengirim] = nextShipperKey++;
        const isBigCargo = berat >= 10 || ongkir >= 1000000 ? 1 : 0;
        hasilValid.push([formatTanggal(tgl), cfg.nama, resiId, petaPengirim[pengirim], pengirim, layanan, berat, ongkir, isBigCargo, jam]);
      }
    });

    // Menyusun agregasi harian dan penanda has_bulk (>=20 resi/shipper) serta has_big_cargo (>=Rp1 jt)
    const agregat = {};
    const perShipperHari = {};
    hasilValid.forEach((r) => {
      const k = `${r[0]}|${r[1]}`;
      if (!agregat[k]) agregat[k] = { tgl: r[0], kurir: r[1], resi: 0, omzet: 0, berat: 0, big: 0 };
      agregat[k].resi += 1;
      agregat[k].omzet += r[7];
      agregat[k].berat += r[6];
      if (r[8] === 1) agregat[k].big = 1;

      const sk = `${r[0]}|${r[1]}|${r[4]}`;
      if (!perShipperHari[sk]) perShipperHari[sk] = { k, resi: 0, omzet: 0 };
      perShipperHari[sk].resi += 1;
      perShipperHari[sk].omzet += r[7];
    });
    const bulkSet = new Set();
    Object.values(perShipperHari).forEach((s) => {
      if (s.resi >= 20) bulkSet.add(s.k);
      if (s.omzet >= 1000000) agregat[s.k].big = 1;
    });

    const dailyRows = Object.keys(agregat).sort().map((k) => {
      const a = agregat[k];
      return [a.tgl, a.kurir, a.resi, a.omzet, Math.round(a.berat * 100) / 100, bulkSet.has(k) ? 1 : 0, a.big];
    });

    // Menulis hasil ETL ke tab khusus agar seluruh tab rumus asli di Staging dan DW tetap utuh
    tulisBatchSheet(ssStaging, "ETL_QUARANTINE", ["kurir", "baris_sumber", "resi_id", "tanggal", "nama_pengirim_clean", "layanan", "berat_kg", "ongkir_rp", "status", "rule_id", "alasan"], hasilKarantina);
    tulisBatchSheet(ssDW, "ETL_FACT_SHIPMENT", ["tanggal", "kurir", "resi_id", "shipper_key", "nama_pengirim_clean", "layanan_clean", "berat_kg", "omzet_bersih_rp", "is_big_cargo", "jam"], hasilValid);
    tulisBatchSheet(ssDW, "ETL_FACT_DAILY", ["tanggal", "kurir", "total_resi", "total_omzet_rp", "total_berat_kg", "has_bulk", "has_big_cargo"], dailyRows);
    tulisBatchSheet(ssDW, "META_SYNC", ["last_sync_iso", "valid_count", "quarantine_count", "total_omzet_rp", "raw_id", "staging_id", "dw_id"], [[new Date().toISOString(), hasilValid.length, hasilKarantina.length, hasilValid.reduce((s, x) => s + x[7], 0), CONFIG.RAW_SPREADSHEET_ID, CONFIG.STAGING_SPREADSHEET_ID, CONFIG.DW_SPREADSHEET_ID]]);
  } finally {
    lock.releaseLock();
  }
}

// Melayani endpoint API baca-saja (doPost) dari Staging dan Data Warehouse dengan token PropertiesService
function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || "{}");
    const secretToken = PropertiesService.getScriptProperties().getProperty("API_TOKEN");
    if (!secretToken || body.token !== secretToken) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Unauthorized" })).setMimeType(ContentService.MimeType.JSON);
    }
    const ssStaging = bukaSpreadsheetAman(CONFIG.STAGING_SPREADSHEET_ID);
    const ssDW = bukaSpreadsheetAman(CONFIG.DW_SPREADSHEET_ID);
    const meta = bacaSheetJson(ssDW, "META_SYNC");
    const factShipment = bacaSheetJson(ssDW, "ETL_FACT_SHIPMENT");
    const factDaily = bacaSheetJson(ssDW, "ETL_FACT_DAILY");
    const quarantine = bacaSheetJson(ssStaging, "ETL_QUARANTINE");
    const refTarget = bacaSheetJson(ssDW, "REF_TARGET_BULANAN");
    return ContentService.createTextOutput(
      JSON.stringify({
        ok: true,
        mode: "batch_3tier_sync",
        meta: meta[0] || {},
        fact_shipment: factShipment,
        fact_daily: factDaily,
        quarantine: quarantine,
        ref_target: refTarget,
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Menolak seluruh permintaan GET langsung dari browser demi keamanan endpoint
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Method Not Allowed. Gunakan doPost dengan token." })).setMimeType(ContentService.MimeType.JSON);
}

// Menormalisasi teks nama pengirim menjadi huruf kapital rapi tanpa simbol pemisah acak
function normalisasiPengirim(nilai) {
  return String(nilai || "TIDAK TERCATAT").toUpperCase().replace(/[_\-\.]+/g, " ").replace(/\s+/g, " ").trim();
}

// Mengurai nilai tanggal dari sel Excel/Sheets menjadi objek Date valid
function parseTanggalAman(val) {
  if (val instanceof Date && !isNaN(val)) return val;
  if (!val) return null;
  const s = String(val).replace(" +0000 +0000", "").trim();
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

// Memformat objek Date menjadi string ISO YYYY-MM-DD
function formatTanggal(d) {
  if (!d) return "";
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

// Menulis header dan seluruh baris data ke tab tujuan dalam satu panggilan batch
function tulisBatchSheet(ss, nama, header, rows) {
  const ws = ss.getSheetByName(nama) || ss.insertSheet(nama);
  ws.clearContents();
  ws.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length > 0) ws.getRange(2, 1, rows.length, header.length).setValues(rows);
}

// Membaca isi tab Sheets menjadi larik objek JSON siap kirim
function bacaSheetJson(ss, nama) {
  const ws = ss.getSheetByName(nama);
  if (!ws) return [];
  const data = ws.getDataRange().getValues();
  if (data.length < 2) return [];
  const hdr = data[0];
  return data.slice(1).map((r) => {
    const obj = {};
    hdr.forEach((h, i) => { obj[h] = r[i]; });
    return obj;
  });
}
