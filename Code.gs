const FOLDER_ID = "16K8_7r8BsbgOkNKIP5BkfbwQzo757HsK";
const CACHE_KEY_STORES = "JUS_ANTARA_STORE_LIST_V1";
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
    .setTitle("Cost & Petty Cash Analyzer — Jus Antara")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Mengambil daftar file dari folder Drive (dengan CacheService agar cepat)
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
 * Deteksi nama & urutan bulan secara dinamis dari nama sheet, banner periode, atau tanggal baris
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
 * Normalisasi kunci nama item untuk pengelompokan akumulasi tanpa merusak teks asli
 */
function normalizeItemKey(text) {
  return String(text)
    .toLowerCase()
    .replace(/^(pembelian|beli)\s+/i, "")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Membaca & menganalisis seluruh sheet bulan pada file Store terpilih
 */
function analyzeStoreExpenses(fileId) {
  const ss = SpreadsheetApp.openById(fileId);
  const sheets = ss.getSheets();
  const monthlyResults = [];

  for (const sheet of sheets) {
    if (sheet.isSheetHidden()) continue;

    const rawSheetName = sheet.getName().trim();
    const lowerSheetName = rawSheetName.toLowerCase();
    if (EXCLUDED_SHEETS.some(ex => lowerSheetName === ex || lowerSheetName.includes(ex))) {
      continue;
    }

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
    const expenses = [];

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
    const totalPengeluaran = expenses.reduce((sum, item) => sum + item.total, 0);

    // Top 3 Per Transaksi Terbesar
    const sortedTx = [...expenses].sort((a, b) => b.total - a.total);
    const top3Transactions = sortedTx.slice(0, 3);

    // Top 3 Akumulasi Item
    const groupedMap = {};
    expenses.forEach(item => {
      const key = normalizeItemKey(item.rincian);
      if (!groupedMap[key]) {
        groupedMap[key] = {
          rincian: item.rincian,
          kategori: item.kategori,
          total: 0,
          totalQty: 0,
          frekuensi: 0,
          details: []
        };
      }
      groupedMap[key].total += item.total;
      groupedMap[key].totalQty += item.qty;
      groupedMap[key].frekuensi += 1;
      groupedMap[key].details.push({
        tanggal: item.tanggal,
        ket: item.ket,
        qty: item.qty,
        total: item.total
      });
    });

    const top3Grouped = Object.values(groupedMap)
      .sort((a, b) => b.total - a.total)
      .slice(0, 3);

    monthlyResults.push({
      monthNum: monthInfo.num,
      monthLabel: monthInfo.label,
      monthShort: monthInfo.short,
      originalSheetName: rawSheetName,
      transactionCount: expenses.length,
      totalPengeluaran: totalPengeluaran,
      top3Transactions: top3Transactions,
      top3Grouped: top3Grouped,
      allExpenses: sortedTx
    });
  }

  monthlyResults.sort((a, b) => a.monthNum - b.monthNum);

  const activeMonths = monthlyResults.filter(m => m.totalPengeluaran > 0);
  const grandTotal = monthlyResults.reduce((sum, m) => sum + m.totalPengeluaran, 0);
  const avgMonthly = activeMonths.length > 0 ? grandTotal / activeMonths.length : 0;

  let peakMonth = null;
  let highestSingleTx = null;

  monthlyResults.forEach(m => {
    if (!peakMonth || m.totalPengeluaran > peakMonth.totalPengeluaran) {
      if (m.totalPengeluaran > 0) {
        peakMonth = { label: m.monthLabel, total: m.totalPengeluaran };
      }
    }
    if (m.top3Transactions && m.top3Transactions.length > 0) {
      const topItem = m.top3Transactions[0];
      if (!highestSingleTx || topItem.total > highestSingleTx.total) {
        highestSingleTx = {
          rincian: topItem.rincian,
          tanggal: topItem.tanggal,
          monthLabel: m.monthLabel,
          total: topItem.total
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
    highestSingleTx: highestSingleTx,
    months: monthlyResults
  };
}