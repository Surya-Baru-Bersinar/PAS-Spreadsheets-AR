const SHEET_CONFIG = {
  "Surabaya": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Banyumas": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Klaten": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Magelang": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Pati": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Tegal": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  },
  "Semarang": {
    nopelHeader: "Kode Pelanggan",
    nominalHeader: "Nominal Nota Belum Lunas"
  }
};

const SOURCE_SHEET_NAME = "DATA TERUTANG";
const NOT_FOUND_TEXT = "TIDAK ADA";

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();

  if (SHEET_CONFIG[sheetName]) {
    processSheet(sheetName);
  }
}

function onFormSubmitTrigger(e) {
  let sheetName = "";
  if (e && e.range) {
    sheetName = e.range.getSheet().getName();
  }
  
  if (sheetName && SHEET_CONFIG[sheetName]) {
    processSheet(sheetName);
  } else {
    processAllSheets();
  }
}

function processAllSheets() {
  for (const sheetName in SHEET_CONFIG) {
    processSheet(sheetName);
  }
}

function processSheet(targetSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(targetSheetName);
  const sourceSheet = ss.getSheetByName(SOURCE_SHEET_NAME);

  if (!targetSheet || !sourceSheet) return;

  const config = SHEET_CONFIG[targetSheetName];

  const sourceMap = buildSourceDataMap(sourceSheet);

  const targetData = targetSheet.getDataRange().getValues();
  if (targetData.length < 2) return;

  const headers = targetData[0].map(h => String(h).trim());
  const nopelColIndex = headers.indexOf(config.nopelHeader);
  const nominalColIndex = headers.indexOf(config.nominalHeader);

  if (nopelColIndex === -1 || nominalColIndex === -1) {
    Logger.log(`Header tidak ditemukan pada sheet ${targetSheetName}`);
    return;
  }

  const numRows = targetData.length - 1;
  const nominalRange = targetSheet.getRange(2, nominalColIndex + 1, numRows, 1);
  const existingNotes = nominalRange.getNotes();

  const outputValues = [];
  const outputNotes = [];

  for (let i = 1; i < targetData.length; i++) {
    const rawNopel = targetData[i][nopelColIndex];
    const nopel = String(rawNopel).trim();

    const currentNominalVal = targetData[i][nominalColIndex];
    const currentNoteVal = existingNotes[i - 1][0];

    if (!nopel) {
      outputValues.push([""]);
      outputNotes.push([""]);
      continue;
    }

    const isNominalEmpty = (currentNominalVal === "" || currentNominalVal === null || currentNominalVal === undefined);

    if (!isNominalEmpty) {
      outputValues.push([currentNominalVal]);
      outputNotes.push([currentNoteVal]);
      continue;
    }

    const customerRecords = sourceMap.get(nopel);

    if (customerRecords && customerRecords.length > 0) {
      const result = formatCustomerData(customerRecords);
      outputValues.push([result.totalText]);
      outputNotes.push([result.noteText]);
    } else {
      outputValues.push([NOT_FOUND_TEXT]);
      outputNotes.push([""]);
    }
  }

  nominalRange.setValues(outputValues);
  nominalRange.setNotes(outputNotes);
}

function buildSourceDataMap(sourceSheet) {
  const data = sourceSheet.getDataRange().getValues();
  const sourceMap = new Map();

  if (data.length < 2) return sourceMap;

  let headerRowIndex = -1;
  let colNopel = -1, colNoInv = -1, colTgl = -1, colTerutang = -1;

  for (let r = 0; r < data.length; r++) {
    const rowStr = data[r].map(h => String(h).trim());
    const idxNopel = rowStr.indexOf("No. Pelanggan");
    
    if (idxNopel !== -1) {
      headerRowIndex = r;
      colNopel = idxNopel;
      colNoInv = rowStr.indexOf("No. Invoice");
      colTgl = rowStr.indexOf("Tanggal");
      colTerutang = rowStr.indexOf("Total Terutang");
      break;
    }
  }

  if (headerRowIndex === -1 || colNopel === -1 || colNoInv === -1 || colTgl === -1 || colTerutang === -1) {
    Logger.log("Kolom wajib di sheet DATA TERUTANG tidak ditemukan/tidak sesuai!");
    return sourceMap;
  }

  for (let i = headerRowIndex + 1; i < data.length; i++) {
    const row = data[i];
    const nopel = String(row[colNopel]).trim();
    if (!nopel) continue;

    const noInv = String(row[colNoInv]).trim();
    const rawTgl = row[colTgl];
    
    const terutangVal = parseNumber(row[colTerutang]);

    const dateObj = parseDate(rawTgl);
    const tglFormatted = formatDateStr(dateObj, rawTgl);

    const record = {
      noInv: noInv,
      tglStr: tglFormatted,
      dateObj: dateObj,
      terutang: terutangVal
    };

    if (!sourceMap.has(nopel)) {
      sourceMap.set(nopel, []);
    }
    sourceMap.get(nopel).push(record);
  }

  return sourceMap;
}

function formatCustomerData(records) {
  records.sort((a, b) => a.dateObj - b.dateObj);

  let lines = [];
  let totalSum = 0;
  let lastMonthKey = null;

  records.forEach((rec) => {
    totalSum += rec.terutang;

    const currentMonthKey = rec.dateObj ? `${rec.dateObj.getFullYear()}-${rec.dateObj.getMonth() + 1}` : "LAINNYA";

    if (lastMonthKey !== null && currentMonthKey !== lastMonthKey) {
      lines.push(""); 
    }
    lastMonthKey = currentMonthKey;

    const formattedTerutang = formatRupiah(rec.terutang);
    lines.push(`${rec.noInv} ${rec.tglStr} ${formattedTerutang}`);
  });

  return {
    totalText: formatRupiah(totalSum),
    noteText: lines.join("\n")
  };
}

function parseNumber(val) {
  if (typeof val === 'number') return val;
  if (!val) return 0;
  const cleaned = String(val).replace(/[^0-9-]/g, '');
  return parseFloat(cleaned) || 0;
}

function formatRupiah(num) {
  return Math.round(num).toLocaleString('id-ID');
}

function parseDate(val) {
  if (val instanceof Date) return val;
  if (typeof val === 'string') {
    const parts = val.split(/[\/\-]/);
    if (parts.length === 3) {
      if (parts[0].length === 4) {
        return new Date(parts[0], parts[1] - 1, parts[2]);
      } else {
        return new Date(parts[2], parts[1] - 1, parts[0]);
      }
    }
  }
  return new Date(val);
}

function formatDateStr(dateObj, fallbackStr) {
  if (!dateObj || isNaN(dateObj.getTime())) return String(fallbackStr);
  const day = String(dateObj.getDate()).padStart(2, '0');
  const month = String(dateObj.getMonth() + 1).padStart(2, '0');
  const year = dateObj.getFullYear();
  return `${day}/${month}/${year}`;
}
