const FOLDER_ID = "16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK";
const CACHE_KEY_STORES = "JUS_ANTARA_STORE_LIST_V2";
const CACHE_TTL_SECONDS = 900; // 15 menit

const MONTH_DEFS = [
  { num: 1,  label: "Januari",   short: "Jan", keys: ["jan", "januari", "january"] },
  { num: 2,  label: "Februari",  short: "Feb", keys: ["feb", "februari", "february", "peb"] },
  { num: 3,  label: "Maret",     short: "Mar", keys: ["mar", "maret", "march"] },
  { num: 4,  label: "April",     short: "Apr", keys: ["apr", "april"] },
  { num: 5,  label: "Mei",       short: "Mei", keys: ["mei", "may"] },
  { num: 6,  label: "Juni",      short: "Jun", keys: ["jun", "juni", "june"] },
  { num: 7,  label: "Juli",      short: "Jul", keys: ["jul", "juli", "july"] },
  { num: 8,  label: "Agustus",   short: "Ags", keys: ["ags", "agu", "agst", "agustus", "aug", "august"] },
  { num: 9,  label: "September", short: "Sep", keys: ["sep", "sept", "september"] },
  { num: 10, label: "Oktober",   short: "Okt", keys: ["okt", "oct", "oktober", "october"] },
  { num: 11, label: "November",  short: "Nov", keys: ["nov", "november", "nop", "nopember"] },
  { num: 12, label: "Desember",  short: "Des", keys: ["des", "dec", "desember", "december"] }
];

const EXCLUDED_SHEETS = ["opening", "rekap", "summary", "master", "template", "db", "config", "referensi"];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("PAC — Petty cash Analytics & Control")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Mengambil daftar file dari folder Drive & mengekstrak nama store saja
 */
function getStoreList(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEY_STORES);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {}
    }
  }

  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  const stores = [];

  while (files.hasNext()) {
    const file = files.next();
    const rawName = file.getName();
    let storeName = rawName
      .replace(/^\d+\.\s*/i, "")
      .replace(/^LAPORAN\s+CASH\s*(JA)?\s*[-–:]\s*/i, "")
      .trim();

    stores.push({
      id: file.getId(),
      storeName: storeName || rawName,
      originalFileName: rawName
    });
  }

  stores.sort((a, b) => a.storeName.localeCompare(b.storeName));

  try {
    cache.put(CACHE_KEY_STORES, JSON.stringify(stores), CACHE_TTL_SECONDS);
  } catch (e) {}

  return stores;
}

/**
 * Deteksi nama & urutan bulan secara dinamis dari nama sheet, judul periode, atau tanggal baris
 */
function detectMonthInfo(sheetName, bannerText, sampleDateText) {
  const candidates = [sheetName, bannerText, sampleDateText];

  for (const raw of candidates) {
    if (!raw) continue;
    const clean = String(raw).toLowerCase().replace(/[^a-z\s]/g, " ").trim();
    const tokens = clean.split(/\s+/);

    for (const token of tokens) {
      if (token.length < 3) continue;
      for (const m of MONTH_DEFS) {
        if (m.keys.includes(token) || m.keys.some(k => k.length >= 3 && token.startsWith(k))) {
          return { num: m.num, label: m.label, short: m.short };
        }
      }
    }
  }

  return { num: 99, label: sheetName, short: sheetName.substring(0, 4) };
}

/**
 * Konversi string nominal ke angka murni
 */
function parseNumber(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  if (!val) return 0;
  let str = String(val).replace(/rp/gi, "").trim();
  if (!str || str === "-") return 0;
  str = str.replace(/,/g, "");
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

/**
 * Ambil HARI saja dari teks tanggal (dd/mm/yyyy, dd-mm-yyyy, dd.mm.yyyy, "1 Jan").
 * Bulan & tahun sengaja tidak dipakai: bulan mengikuti nama tab, tahun sering salah ketik.
 */
function parseDay(text) {
  const m = String(text || "").match(/^\s*(\d{1,2})(?=[\/\-.\s]|$)/);
  if (!m) return null;
  const d = parseInt(m[1], 10);
  return d >= 1 && d <= 31 ? d : null;
}

/* =====================  FILTER PERIODE  ===================== */

/**
 * Rapikan & validasi filter dari UI.
 * mode "all"    -> semua tab bulan
 * mode "months" -> hanya bulan tertentu: { months: [1,2,3] }
 * mode "range"  -> rentang tanggal tanpa tahun: { from:{m,d}, to:{m,d} } (boleh lintas tahun, mis. 20 Nov -> 10 Feb)
 */
function normalizeFilter(f) {
  const out = { mode: "all", months: [], from: null, to: null };
  if (!f || typeof f !== "object" || f.mode === "all") return out;

  if (f.mode === "months") {
    const list = Array.isArray(f.months) ? f.months.map(Number).filter(n => n >= 1 && n <= 12) : [];
    const uniq = Array.from(new Set(list)).sort((a, b) => a - b);
    if (uniq.length === 0) throw new Error("Pilih minimal satu bulan.");
    if (uniq.length === 12) return out;
    out.mode = "months";
    out.months = uniq;
    return out;
  }

  if (f.mode === "range" && f.from && f.to) {
    const fm = Number(f.from.m), fd = Number(f.from.d);
    const tm = Number(f.to.m), td = Number(f.to.d);
    const ok = [fm, tm].every(n => n >= 1 && n <= 12) && [fd, td].every(n => n >= 1 && n <= 31);
    if (!ok) throw new Error("Rentang tanggal tidak valid.");
    out.mode = "range";
    out.from = { m: fm, d: fd };
    out.to = { m: tm, d: td };
    return out;
  }

  throw new Error("Filter periode tidak dikenali.");
}

function rangeKeys(f) {
  return { fk: f.from.m * 100 + f.from.d, tk: f.to.m * 100 + f.to.d };
}

/** Apakah (bulan, hari) masuk rentang? Mendukung rentang yang melewati pergantian tahun. */
function inRange(m, d, f) {
  const key = m * 100 + d;
  const k = rangeKeys(f);
  return k.fk <= k.tk ? (key >= k.fk && key <= k.tk) : (key >= k.fk || key <= k.tk);
}

/** Level sheet: apakah bulan ini boleh dibaca sama sekali? */
function monthAllowed(num, f) {
  if (f.mode === "all") return true;
  if (num === 99) return false; // bulan tidak terdeteksi, tidak bisa dicocokkan
  if (f.mode === "months") return f.months.indexOf(num) !== -1;

  const k = rangeKeys(f);
  return k.fk <= k.tk
    ? (num >= f.from.m && num <= f.to.m)
    : (num >= f.from.m || num <= f.to.m);
}

/**
 * Pembersihan & ekstraksi kata inti universal untuk semua jenis barang/item
 */
function extractCoreItem(rawRincian) {
  let text = String(rawRincian)
    .toLowerCase()
    .replace(/fotocopy/g, "foto copy")
    .replace(/\bcabe\b/g, "cabai")
    .replace(/\bkresek\b/g, "plastik")
    .replace(/\belpiji\b/g, "gas")
    .replace(/\blpg\b/g, "gas");

  // Hapus awalan kata kerja/transaksi & ukuran/satuan (1kg, 500gr, 2 dus, dll.)
  text = text
    .replace(/^(pembelian|beli|biaya|bayar|uang|keperluan|tambahan|isi\s+ulang|refill|service|servis|perbaikan)\s+/g, "")
    .replace(/\b\d+([.,]\d+)?\s*(kg|gr|gram|ons|liter|ltr|ml|pcs|pack|pak|dus|box|ikat|bungkus|bks|bh|buah|roll|slop|galon|tabung|btl|botol|lembar|lbr|meter|m)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!text) {
    const fallback = String(rawRincian).trim();
    return { key: fallback.toLowerCase(), displayName: fallback };
  }

  const tokens = text.split(" ");
  const twoWordPrefixes = new Set([
    "foto", "air", "buku", "kertas", "plastik", "sabun", "tisu",
    "tissue", "kantong", "tali", "selang", "lampu", "kuas", "pisau", "es"
  ]);

  let coreKey = tokens[0];
  if (tokens.length > 1 && twoWordPrefixes.has(tokens[0])) {
    coreKey = tokens[0] + " " + tokens[1];
  }

  const displayName = coreKey.replace(/\b\w/g, c => c.toUpperCase());
  return { key: coreKey, displayName: displayName };
}

/**
 * Hitung kemiripan dua string (0.0 - 1.0) untuk menangkap typo ringan antarbaris
 */
function calcSimilarity(a, b) {
  if (a === b) return 1;
  if (!a || !b) return 0;
  if (a.startsWith(b) || b.startsWith(a)) return 0.9;

  const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 0; j <= b.length; j++) matrix[0][j] = j;

  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      matrix[i][j] = Math.min(
        matrix[i - 1][j] + 1,
        matrix[i][j - 1] + 1,
        matrix[i - 1][j - 1] + cost
      );
    }
  }
  const maxLen = Math.max(a.length, b.length);
  return 1 - matrix[a.length][b.length] / maxLen;
}

/**
 * Membaca & menganalisis sheet bulan pada file Store terpilih.
 * @param {string} fileId
 * @param {Object} [filterInput] filter periode dari UI (lihat normalizeFilter). Kosong = semua bulan.
 */
function analyzeStoreExpenses(fileId, filterInput) {
  const flt = normalizeFilter(filterInput);
  const ss = SpreadsheetApp.openById(fileId);
  const sheets = ss.getSheets();
  const monthlyResults = [];
  const skippedSheets = [];

  for (const sheet of sheets) {
    if (sheet.isSheetHidden()) continue;

    const rawSheetName = sheet.getName().trim();
    const lowerSheetName = rawSheetName.toLowerCase();
    if (EXCLUDED_SHEETS.some(ex => lowerSheetName === ex || lowerSheetName.includes(ex))) {
      continue;
    }

    // Cek cepat dari nama tab: kalau bulannya jelas & di luar periode, tab tidak perlu dibaca (lebih hemat waktu)
    const preInfo = detectMonthInfo(rawSheetName, "", "");
    if (preInfo.num !== 99 && !monthAllowed(preInfo.num, flt)) continue;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 5 || lastCol < 4) continue;

    const maxCols = Math.min(lastCol, 12);
    const range = sheet.getRange(1, 1, lastRow, maxCols);
    const displayValues = range.getDisplayValues();
    const rawValues = range.getValues();
    const bgColors = range.getBackgrounds();

    // Cari header dinamis
    let headerRowIdx = -1;
    let colMap = { tanggal: 0, rincian: 1, ket: 2, harga: 3, qty: 4, uangMasuk: 5, uangKeluar: 6, kategori: 9 };

    for (let r = 0; r < Math.min(displayValues.length, 10); r++) {
      const rowUpper = displayValues[r].map(c => String(c).toUpperCase().trim());
      const idxRincian = rowUpper.findIndex(c => c.includes("RINCIAN"));
      const idxHarga = rowUpper.findIndex(c => c.includes("HARGA"));

      if (idxRincian !== -1 && idxHarga !== -1) {
        headerRowIdx = r;
        const idxTgl = rowUpper.findIndex(c => c.includes("TANGGAL") || c === "TGL");
        const idxKet = rowUpper.findIndex(c => c === "KET" || c.includes("KETERANGAN"));
        const idxQty = rowUpper.findIndex(c => c.includes("QTY"));
        const idxMasuk = rowUpper.findIndex(c => c.includes("MASUK"));
        const idxKeluar = rowUpper.findIndex(c => c.includes("KELUAR"));
        const idxKat = rowUpper.findIndex(c => c.includes("KATEGORI"));

        if (idxTgl !== -1) colMap.tanggal = idxTgl;
        colMap.rincian = idxRincian;
        if (idxKet !== -1) colMap.ket = idxKet;
        colMap.harga = idxHarga;
        if (idxQty !== -1) colMap.qty = idxQty;
        if (idxMasuk !== -1) colMap.uangMasuk = idxMasuk;
        if (idxKeluar !== -1) colMap.uangKeluar = idxKeluar;
        if (idxKat !== -1) colMap.kategori = idxKat;
        break;
      }
    }

    if (headerRowIdx === -1) continue;

    // Deteksi warna legenda non-pengeluaran di kolom K (jika ada)
    const nonExpenseColors = new Set(["#00ff00", "#ffff00", "#00ffff"]);
    for (let r = 0; r < Math.min(5, displayValues.length); r++) {
      if (maxCols >= 11) {
        const legText = String(displayValues[r][10] || "").toLowerCase().trim();
        const legBg = String(bgColors[r][10] || "").toLowerCase();
        if (["cash", "setoran", "selisih kasir"].some(k => legText.includes(k)) && legBg !== "#ffffff") {
          nonExpenseColors.add(legBg);
        }
      }
    }

    const bannerText = displayValues.slice(0, headerRowIdx).flat().join(" ");
    let sampleDateText = "";
    let lastValidDate = "";
    let expenses = [];

    for (let r = headerRowIdx + 1; r < displayValues.length; r++) {
      const dispRow = displayValues[r];
      const valRow = rawValues[r];
      const bgRincian = String(bgColors[r][colMap.rincian] || "").toLowerCase();

      const tglCell = String(dispRow[colMap.tanggal] || "").trim();
      if (tglCell) {
        lastValidDate = tglCell;
        if (!sampleDateText) sampleDateText = tglCell;
      }

      const rincian = String(dispRow[colMap.rincian] || "").trim();
      if (!rincian) continue;

      const lowerRincian = rincian.toLowerCase();
      const kategori = colMap.kategori < dispRow.length ? String(dispRow[colMap.kategori] || "").trim() : "";
      const lowerKat = kategori.toLowerCase();

      // Skip baris non-pengeluaran (Cash, Setoran, Selisih Kasir, Saldo Awal, Total)
      if (
        nonExpenseColors.has(bgRincian) ||
        lowerKat.includes("setoran") ||
        lowerKat === "cash" ||
        lowerKat.startsWith("in -") ||
        lowerRincian === "setoran" ||
        lowerRincian === "cash" ||
        lowerRincian === "selisih kasir" ||
        lowerRincian === "saldo awal" ||
        lowerRincian.startsWith("total")
      ) {
        continue;
      }

      const ket = colMap.ket < dispRow.length ? String(dispRow[colMap.ket] || "").trim() : "";
      const harga = parseNumber(valRow[colMap.harga]);
      const qtyRaw = colMap.qty < valRow.length ? parseNumber(valRow[colMap.qty]) : 1;
      const qty = qtyRaw > 0 ? qtyRaw : 1;
      const uangKeluar = colMap.uangKeluar < valRow.length ? parseNumber(valRow[colMap.uangKeluar]) : 0;

      let nominal = harga;
      if (nominal <= 0 && uangKeluar > 0) {
        nominal = uangKeluar;
      } else if (qty > 1 && uangKeluar === harga * qty) {
        nominal = uangKeluar;
      }

      if (nominal <= 0) continue;

      expenses.push({
        tanggal: tglCell || lastValidDate || "-",
        rincian: rincian,
        ket: ket || "-",
        harga: harga,
        qty: qty,
        total: nominal,
        kategori: kategori || "LAINNYA"
      });
    }

    const monthInfo = detectMonthInfo(rawSheetName, bannerText, sampleDateText);

    // Filter level sheet (final, setelah bulan terdeteksi dari banner/tanggal bila nama tab tidak jelas)
    if (!monthAllowed(monthInfo.num, flt)) {
      if (monthInfo.num === 99) skippedSheets.push(rawSheetName);
      continue;
    }

    // Filter level baris: rentang tanggal (hari saja; bulan mengikuti tab)
    if (flt.mode === "range") {
      const wholeMonthInside = inRange(monthInfo.num, 1, flt) && inRange(monthInfo.num, 31, flt);
      expenses = expenses.filter(e => {
        const day = parseDay(e.tanggal);
        if (day === null) return wholeMonthInside; // tanggal tak terbaca: ikut hanya jika seluruh bulan di dalam rentang
        return inRange(monthInfo.num, day, flt);
      });
    }

    const totalPengeluaran = expenses.reduce((sum, item) => sum + item.total, 0);

    // Akumulasi Universal untuk Semua Barang/Item yang Sama atau Satu Kelompok
    const groupedList = [];

    expenses.forEach(item => {
      const core = extractCoreItem(item.rincian);

      let targetGroup = groupedList.find(
        g => g.key === core.key || calcSimilarity(g.key, core.key) >= 0.82
      );

      if (!targetGroup) {
        targetGroup = {
          key: core.key,
          rincian: core.displayName,
          kategori: item.kategori,
          total: 0,
          totalQty: 0,
          frekuensi: 0,
          details: []
        };
        groupedList.push(targetGroup);
      }

      // dipakai UI untuk menggabungkan All Store dan untuk export Excel
      item.coreKey = core.key;
      item.coreName = core.displayName;
      item.kelompok = targetGroup.rincian;

      targetGroup.total += item.total;
      targetGroup.totalQty += item.qty;
      targetGroup.frekuensi += 1;
      targetGroup.details.push({
        tanggal: item.tanggal,
        originalName: item.rincian,
        ket: item.ket,
        qty: item.qty,
        total: item.total
      });
    });

    const allGroupedSorted = groupedList.sort((a, b) => b.total - a.total);
    const top3Grouped = allGroupedSorted.slice(0, 3);

    // Per Transaksi Tunggal (Opsi Sekunder)
    const sortedTx = [...expenses].sort((a, b) => b.total - a.total);
    const top3Transactions = sortedTx.slice(0, 3);

    monthlyResults.push({
      monthNum: monthInfo.num,
      monthLabel: monthInfo.label,
      monthShort: monthInfo.short,
      originalSheetName: rawSheetName,
      transactionCount: expenses.length,
      uniqueItemCount: allGroupedSorted.length,
      totalPengeluaran: totalPengeluaran,
      top3Grouped: top3Grouped,
      top3Transactions: top3Transactions,
      allExpenses: sortedTx
    });
  }

  monthlyResults.sort((a, b) => a.monthNum - b.monthNum);

  const activeMonths = monthlyResults.filter(m => m.totalPengeluaran > 0);
  const grandTotal = monthlyResults.reduce((sum, m) => sum + m.totalPengeluaran, 0);
  const avgMonthly = activeMonths.length > 0 ? grandTotal / activeMonths.length : 0;

  let peakMonth = null;
  let highestGroupedItem = null;

  monthlyResults.forEach(m => {
    if (m.totalPengeluaran > 0 && (!peakMonth || m.totalPengeluaran > peakMonth.total)) {
      peakMonth = { label: m.monthLabel, total: m.totalPengeluaran };
    }
    if (m.top3Grouped && m.top3Grouped.length > 0) {
      const topGrp = m.top3Grouped[0];
      if (!highestGroupedItem || topGrp.total > highestGroupedItem.total) {
        highestGroupedItem = {
          rincian: topGrp.rincian,
          frekuensi: topGrp.frekuensi,
          monthLabel: m.monthLabel,
          total: topGrp.total
        };
      }
    }
  });

  return {
    fileName: ss.getName(),
    grandTotal: grandTotal,
    avgMonthly: avgMonthly,
    activeMonthCount: activeMonths.length,
    peakMonth: peakMonth,
    highestGroupedItem: highestGroupedItem,
    months: monthlyResults,
    filter: flt,
    skippedSheets: skippedSheets
  };
}