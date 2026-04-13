require('dotenv').config();
const express = require('express');
const XLSX = require('xlsx');
const fs = require('fs');
const cors = require('cors');
const { spawn } = require('child_process');
const path = require('path');
const cache = require('node-cache'); // For caching the data
const {
  isSharePointConfigured,
  warmUp,
  downloadQhubData,
  uploadQhubData,
  downloadProductDatabase,
} = require('./sharepointClient');

const productCache = new cache({ stdTTL: 60 * 60 });
let cachedProductData = null;
const app = express();
app.use(cors());
app.use(express.json());

// Determine data source
const USE_SHAREPOINT = isSharePointConfigured();
console.log(`Data source: ${USE_SHAREPOINT ? 'SharePoint (Microsoft Graph)' : 'Local file system'}`);

function maskSensitiveValue(value, start = 2, end = 2) {
  const raw = (value ?? '').toString();
  if (!raw) return '';
  if (raw.length <= start + end) return '*'.repeat(raw.length);
  return `${raw.slice(0, start)}${'*'.repeat(raw.length - start - end)}${raw.slice(-end)}`;
}

// Local file paths — used as fallback when SharePoint is not configured,
// and as temp location for SAP Python script (which needs a local file).
const EXCEL_FILE_PATH = process.env.EXCEL_FILE_PATH || path.join(__dirname, '..', 'temp', 'QHUB DATA.xlsx');
const PRODUCT_DB_PATH = process.env.PRODUCT_DB_PATH  || path.join(__dirname, '..', 'temp', 'QHub Product Database.xlsx');

/**
 * Read an Excel workbook from SharePoint (or local fallback).
 * @param {'qhubData'|'productDb'} which
 * @returns {Promise<import('xlsx').WorkBook>}
 */
async function readWorkbook(which) {
  if (USE_SHAREPOINT) {
    const buf = which === 'qhubData'
      ? await downloadQhubData()
      : await downloadProductDatabase();
    return XLSX.read(buf, { type: 'buffer', raw: true });
  }
  const localPath = which === 'qhubData' ? EXCEL_FILE_PATH : PRODUCT_DB_PATH;
  if (!fs.existsSync(localPath)) {
    throw Object.assign(new Error(`File not found: ${localPath}`), { code: 'ENOENT' });
  }
  return XLSX.readFile(localPath, { raw: true });
}

// Headers for your Excel file
const HEADERS = [
  'Case No.', 'Quote No.', 'Account Name', 'Customer ID', 'Customer RFQ',
  'Quote Type', 'Case Received Date', 'Customer Due Date', 'AE Completion Date',
  'PAE Name', 'Selling Plant', 'No. of Line Items', 'Current Line',
  'Customer Material No.', 'Customer Rev', 'Chart', 'Chart Rev',
  'Danfoss Material Number', 'Platform/Application', 'EAU', 'Danfoss MOQ', 'Customer Specific Part', 'Hose Assy. OAL', 'Uniq Key',
  'Hose 1 - Danfoss PN', 'Hose 1 - Qty', 'Hose 1 - Cost', 'Hose 1 - Series',
  'Hose 1 - Dash Size', 'Hose 1 - Working Pressure', 'Hose 1 - Bend Radius Min', 'Hose 1 - Brand',
  'Hose 2 - Danfoss PN', 'Hose 2 - Qty', 'Hose 2 - Cost', 'Hose 2 - Series',
  'Hose 2 - Dash Size', 'Hose 2 - Working Pressure', 'Hose 2 - Bend Radius Min', 'Hose 2 - Brand',
  'Fitting 1 - Danfoss PN', 'Fitting 1 - Qty', 'Fitting 1 - Cost', 'Fitting 1 - Series',
  'Fitting 1 - End Type', 'Fitting 1 - Size', 'Fitting 1 - Angle (Shape)',
  'Fitting 2 - Danfoss PN', 'Fitting 2 - Qty', 'Fitting 2 - Cost', 'Fitting 2 - Series',
  'Fitting 2 - End Type', 'Fitting 2 - Size', 'Fitting 2 - Angle (Shape)',
  'Fitting 3 - Danfoss PN', 'Fitting 3 - Qty', 'Fitting 3 - Cost', 'Fitting 3 - Series',
  'Fitting 3 - End Type', 'Fitting 3 - Size', 'Fitting 3 - Angle (Shape)',
  'Socket - Danfoss PN', 'Socket - Qty', 'Socket - Cost',
  "O'Ring 1 - Danfoss PN", "O'Ring 1 - Qty", "O'Ring 1 - Cost",
  "O'Ring 2 - Danfoss PN", "O'Ring 2 - Qty", "O'Ring 2 - Cost",
  "O'Ring 3 - Danfoss PN", "O'Ring 3 - Qty", "O'Ring 3 - Cost",
  "O'Ring 4 - Danfoss PN", "O'Ring 4 - Qty", "O'Ring 4 - Cost",
  "Hose Protection/Sleeve 1 - Danfoss PN", "Hose Protection/Sleeve 1 - Qty", "Hose Protection/Sleeve 1 - Cost",
  "Hose Protection/Sleeve 2 - Danfoss PN", "Hose Protection/Sleeve 2 - Qty", "Hose Protection/Sleeve 2 - Cost",
  "Flange 1 - Danfoss PN", "Flange 1 - Qty", "Flange 1 - Cost",
  "Flange 2 - Danfoss PN", "Flange 2 - Qty", "Flange 2 - Cost",
  "Caps - Danfoss PN", "Caps - Qty", "Caps - Cost",
  "Labels - Danfoss PN", "Labels - Qty", "Labels - Cost",
  "Cable/Zip Tie - Danfoss PN", "Cable/Zip Tie - Qty", "Cable/Zip Tie - Cost",
  "Tapes - Danfoss PN", "Tapes - Qty", "Tapes - Cost",
  "Other 1 - Danfoss PN", "Other 1 - Qty", "Other 1 - Cost",
  "Other 2 - Danfoss PN", "Other 2 - Qty", "Other 2 - Cost",
  "Other 3 - Danfoss PN", "Other 3 - Qty", "Other 3 - Cost",
  'Cleanliness Cost ($)', 'H/A Labour ($)', 'Sleeve Assy Labor Cost ($)', 'Accessories Labour Cost ($)',
  'Activation Lead Time (Days)', 'Lead Time (Days)', 'Phase Angle',
  'Total Cost ($)', 'Margin (%)', 'Total Price ($)',
  'Deviations', 'External Comments', 'Manufacturing Comment', 'Manufacturing Comment Contd.',
  'Identification Comments', 'MIC/ES/COC', 'Engineering Notes',
  'Export Date', 'Export Time'
];

// LOAD PRODUCT DATABASE WITH CORRECT COLUMNS - FIXED FOR YOUR TABLES

// remove this controller with sharepoint API fetch the excel sheet by givoing proper path
// app.get('/api/load-product-database', (req, res) => {
//   try {
//     console.log('🔍 Loading product database with correct columns...');
//     console.log('📁 Database path:', PRODUCT_DB_PATH);
//     if (!fs.existsSync(PRODUCT_DB_PATH)) {
//       console.error('❌ Database file not found:', PRODUCT_DB_PATH);
//       return res.status(404).json({ 
//         success: false, 
//         error: 'QHub Product Database.xlsx file not found at: ' + PRODUCT_DB_PATH
//       });
//     }
//     const workbook = XLSX.readFile(PRODUCT_DB_PATH);
//     console.log('📊 Available sheets:', workbook.SheetNames);
//     // Load Hoses from 'Hose' sheet, 'Hose_DB' table - Column A = Part Number, Column B = Cost
//     let hoses = [];
//     let hoseCosts = {};
//     try {
//       const hoseSheet = workbook.Sheets['Hose'];
//       if (hoseSheet) {
//         const hoseData = XLSX.utils.sheet_to_json(hoseSheet, { header: 1 });
//         console.log('📊 Raw hose data sample (first 5 rows):');
//         console.log(hoseData.slice(0, 5));
//         // Process data starting from row 2 (skip header)
//         for (let i = 1; i < hoseData.length; i++) {
//           const row = hoseData[i];
//           const partNumber = row[0]; // Column A
//           const cost = row[14];       // Column B (renamed as 'Cost')
//           if (partNumber && partNumber.toString().trim() !== '') {
//             const cleanPartNumber = partNumber.toString().trim();
//             const numericCost = parseFloat(cost) || 0;
//             hoses.push(cleanPartNumber);
//             hoseCosts[cleanPartNumber] = numericCost;
//             // Log first few entries for debugging
//             if (i <= 5) {
//               console.log(`🔧 Hose ${i}: "${cleanPartNumber}" = $${numericCost}`);
//             }
//           }
//         }
//         console.log('✅ Loaded hoses:', hoses.length, 'entries');
//       } else {
//         console.warn('⚠️ Hose sheet not found');
//       }
//     } catch (error) {
//       console.error('❌ Error reading hoses:', error.message);
//     }
//     // Load Fittings from 'Fittings-Frequently Quoted' sheet, 'Fitting_Table' - Column A = Part Number, Column B = Cost
//     let fittings = [];
//     let fittingCosts = {};
//     try {
//       const fittingSheet = workbook.Sheets['Fittings-Frequently Quoted'];
//       if (fittingSheet) {
//         const fittingData = XLSX.utils.sheet_to_json(fittingSheet, { header: 1 });
//         console.log('📊 Raw fitting data sample (first 5 rows):');
//         console.log(fittingData.slice(0, 5));
//         // Process data starting from row 2 (skip header)
//         for (let i = 1; i < fittingData.length; i++) {
//           const row = fittingData[i];
//           const partNumber = row[0]; // Column A
//           const cost = row[14];       // Column B (renamed as 'Cost')
//           if (partNumber && partNumber.toString().trim() !== '') {
//             const cleanPartNumber = partNumber.toString().trim();
//             const numericCost = parseFloat(cost) || 0;
//             fittings.push(cleanPartNumber);
//             fittingCosts[cleanPartNumber] = numericCost;
//             // Log first few entries for debugging
//             if (i <= 5) {
//               console.log(`🔩 Fitting ${i}: "${cleanPartNumber}" = $${numericCost}`);
//             }
//           }
//         }
//         console.log('✅ Loaded fittings:', fittings.length, 'entries');
//       } else {
//         console.warn('⚠️ Fittings-Frequently Quoted sheet not found');
//       }
//     } catch (error) {
//       console.error('❌ Error reading fittings:', error.message);
//     } 
//     const result = {
//       success: true,
//       hoses: hoses,
//       hoseCosts: hoseCosts,
//       fittings: fittings,
//       fittingCosts: fittingCosts,
//       counts: {
//         hoses: hoses.length,
//         fittings: fittings.length
//       }
//     };
//     console.log('✅ Database loaded successfully:');
//     console.log(`   - Hoses: ${result.counts.hoses} parts`);
//     console.log(`   - Fittings: ${result.counts.fittings} parts`);
//     console.log('📊 Sample hose costs:', Object.keys(hoseCosts).slice(0, 3));
//     console.log('📊 Sample fitting costs:', Object.keys(fittingCosts).slice(0, 3));
//     res.json(result);
//   } catch (error) {
//     console.error('❌ Critical error loading product database:', error);
//     res.status(500).json({ 
//       success: false, 
//       error: error.message,
//       stack: error.stack
//     });
//   }
// });
/**
 * Parse the product database workbook and return the result object.
 * Reused by both the API route and the startup pre-load.
 */
async function loadProductDatabaseFromSharePoint() {
    console.log('Loading product database with correct columns...');
    console.log('Data source:', USE_SHAREPOINT ? 'SharePoint' : PRODUCT_DB_PATH);

    const workbook = await readWorkbook('productDb');
    console.log('Available sheets:', workbook.SheetNames);

    // Load Hoses from 'Hose' sheet
    // Columns used per requirement:
    //   A (0): Part Number
    //   B (1): Hose Brand
    //   D (3): Hose Series
    //   E (4): Hose Dash Size
    //   M (12): Working Pressure (PSI)
    //   O (14): Bend Radius - Min (mm)
    //   Cost column already used at index 32 as per existing implementation
    let hoses = [];
    let hoseCosts = {};
    // hoseMeta maps PN -> { hoseBrand, hoseSeries, hoseDashSize, workingPressurePsi, bendRadiusMinMm, cost }
    let hoseMeta = {};
    try {
      const hoseSheet = workbook.Sheets['Hose'];
      if (hoseSheet) {
        const hoseData = XLSX.utils.sheet_to_json(hoseSheet, { header: 1, raw: true, defval: null });
        for (let i = 1; i < hoseData.length; i++) {
          const row = hoseData[i];
          const partNumber = row[0]; // Column A (0-indexed)
          const cost = row[32];      // Existing cost column being used (0-indexed)

          const hoseBrand = row[1];            // Column B
          const hoseSeries = row[3];           // Column D
          const hoseDashSize = row[4];         // Column E
          const workingPressurePsi = row[12];  // Column M
          const bendRadiusMinMm = row[14];     // Column O

          if (partNumber && partNumber.toString().trim() !== '') {
            const cleanPartNumber = partNumber.toString().trim();
            const numericCost = parseFloat(parseFloat(cost).toFixed(3)) || 0;
            hoses.push(cleanPartNumber);
            hoseCosts[cleanPartNumber] = numericCost;
            hoseMeta[cleanPartNumber] = {
              hoseBrand: (hoseBrand ?? '').toString().trim(),
              hoseSeries: (hoseSeries ?? '').toString().trim(),
              hoseDashSize: (hoseDashSize ?? '').toString().trim(),
              workingPressurePsi: (workingPressurePsi ?? '').toString().trim(),
              bendRadiusMinMm: (bendRadiusMinMm ?? '').toString().trim(),
              cost: numericCost,
            };
            //console.log(`Hose ${i}: "${cleanPartNumber}" = $${numericCost}`); // Log each entry
          }
        }
        console.log('Loaded hoses:', hoses.length, 'entries');
        
      } else {
        console.warn('Hose sheet not found');
      }
    } catch (error) {
      console.error('Error reading hoses:', error.message);
    }

    // Load Fittings from 'Fittings-Frequently Quoted' sheet, 'Fitting_Table'
    // Column A = Part Number, column 37 (index 36) = Cost, column 17 (index 16) = D-Dim (ft)
    let fittings = [];
    let fittingCosts = {};
    // New maps: fittingDDims (partNumber -> dDimFt) and fittingMeta (cost + dDim + labels)
    let fittingDDims = {};
    let fittingMeta = {};
    let fittingWarnings = [];
    try {
      const fittingSheet = workbook.Sheets['Fittings-Frequently Quoted'];
      if (fittingSheet) {
        const fittingData = XLSX.utils.sheet_to_json(fittingSheet, { header: 1, raw: true, defval: null });
        for (let i = 1; i < fittingData.length; i++) {
          const row = fittingData[i] || [];
          const partNumber = row[0]; // Column A (0-indexed)
          const cost = row[37];      // existing Cost column (0-indexed)
          const dDimRaw = row[16];   // D-Dim column (0-indexed)
          // Label columns per requirement
          const fittingSeries = row[31]; // Column AF (0-indexed)
          const fittingEndType = row[2]; // Column C (0-indexed)
          const fittingSize = row[5];    // Column F (0-indexed)
          const fittingAngle = row[7];   // Column H (0-indexed)

          if (!partNumber || partNumber.toString().trim() === '') continue;

          const cleanPartNumber = partNumber.toString().trim();
          const numericCost = parseFloat(parseFloat(cost).toFixed(3)) || 0;

          // Parse D-Dim -> default to 0 for invalid/missing values, collect warning
          let dDimFt = 0;
          if (dDimRaw !== undefined && dDimRaw !== null && String(dDimRaw).toString().trim() !== '') {
            const parsed = parseFloat(String(dDimRaw).trim());
            if (Number.isFinite(parsed) && parsed >= 0) {
              dDimFt = parsed;
            } else {
              fittingWarnings.push(`Invalid D-Dim for fitting ${cleanPartNumber} at row ${i + 1}`);
            }
          } else {
            // missing value
            fittingWarnings.push(`Missing D-Dim for fitting ${cleanPartNumber} at row ${i + 1}`);
          }

          fittings.push(cleanPartNumber);
          fittingCosts[cleanPartNumber] = numericCost;
          fittingDDims[cleanPartNumber] = dDimFt;
          fittingMeta[cleanPartNumber] = {
            cost: numericCost,
            dDimFt,
            fittingSeries: (fittingSeries ?? '').toString().trim(),
            fittingEndType: (fittingEndType ?? '').toString().trim(),
            fittingSize: (fittingSize ?? '').toString().trim(),
            fittingAngle: (fittingAngle ?? '').toString().trim(),
          };
        }

        const nonZero = Object.values(fittingDDims).filter(v => v > 0).length;
        console.log('Loaded fittings:', fittings.length, 'entries');
        console.log(`Fittings with non-zero D-Dim: ${nonZero}/${fittings.length}`);
        if (fittingWarnings.length) console.log('Fitting warnings sample:', fittingWarnings.slice(0, 5));
      } else {
        console.warn('Fittings-Frequently Quoted sheet not found');
      }
    } catch (error) {
      console.error('Error reading fittings:', error.message);
    }

    // NEW: Load JD Orings sheet -> O'Ring part numbers (col A) and costs (col B)
    let orings = [];         // list of part numbers from column A
    let oringCosts = {};     // map partNumber -> cost (from column B)
    try {
      const jdSheet = workbook.Sheets['JD Orings'];
      if (jdSheet) {
        const jdData = XLSX.utils.sheet_to_json(jdSheet, { header: 1, raw: true, defval: null });
        for (let i = 1; i < jdData.length; i++) {
          const row = jdData[i];
          const partNumber = row[0]; // Column A (0-indexed)
          const cost = row[1];       // Column B (0-indexed)
          if (partNumber && partNumber.toString().trim() !== '') {
            const cleanPN = partNumber.toString().trim();
            const numericCost = parseFloat(parseFloat(cost).toFixed(3)) || 0;
            orings.push(cleanPN);
            oringCosts[cleanPN] = numericCost;
            if (i <= 5) console.log(`O'Ring ${i}: "${cleanPN}" = $${numericCost}`);
          }
        }
        console.log(`Loaded JD Orings: ${orings.length} entries`);
      } else {
        console.warn("JD Orings sheet not found");
      }
    } catch (error) {
      console.error("Error reading JD Orings:", error.message);
    }

    // NEW: Load VWT P99 Cost sheet -> Part numbers (col A) and costs (col B) for other manually typed parts
    let vwtParts = [];       // list of part numbers from column A
    let vwtPartCosts = {};   // map partNumber -> cost (from column B)
    try {
      const vwtSheet = workbook.Sheets['VWT P99 Cost'];
      if (vwtSheet) {
        const vwtData = XLSX.utils.sheet_to_json(vwtSheet, { header: 1, raw: true, defval: null });
        for (let i = 1; i < vwtData.length; i++) {
          const row = vwtData[i];
          const partNumber = row[0]; // Column A (0-indexed)
          const cost = row[1];       // Column B (0-indexed)
          if (partNumber && partNumber.toString().trim() !== '') {
            const cleanPN = partNumber.toString().trim();
            const numericCost = parseFloat(parseFloat(cost).toFixed(3)) || 0;
            vwtParts.push(cleanPN);
            vwtPartCosts[cleanPN] = numericCost;
            if (i <= 5) console.log(`VWT P99 Part ${i}: "${cleanPN}" = $${numericCost}`);
          }
        }
        console.log(`Loaded VWT P99 Cost: ${vwtParts.length} entries`);
      } else {
        console.warn("VWT P99 Cost sheet not found");
      }
    } catch (error) {
      console.error("Error reading VWT P99 Cost:", error.message);
    }

    const result = {
      success: true,
      schemaVersion: 1,
      hoses: hoses,
      hoseCosts: hoseCosts,
      hoseMeta: hoseMeta,
      fittings: fittings,
      fittingCosts: fittingCosts,
      // new: per-fitting D-Dim (ft) map and meta
      fittingDDims: typeof fittingDDims !== 'undefined' ? fittingDDims : {},
      fittingMeta: typeof fittingMeta !== 'undefined' ? fittingMeta : {},
      // include new orings data
      orings: orings,
      oringCosts: oringCosts,
      // include new VWT P99 Cost data for other manually typed parts
      vwtParts: vwtParts,
      vwtPartCosts: vwtPartCosts,
      counts: {
        hoses: hoses.length,
        fittings: fittings.length,
        orings: orings.length,
        vwtParts: vwtParts.length
      },
      warnings: typeof fittingWarnings !== 'undefined' ? fittingWarnings : []
    };

    // Cache the data in both node-cache and simple in-memory cache
    productCache.set('productData', result);
    cachedProductData = result;

    console.log('Database loaded successfully:');
    console.log(`Hoses: ${result.counts.hoses} parts`);
    console.log(`Fittings: ${result.counts.fittings} parts`);
    console.log(`O'Rings: ${result.counts.orings} parts`);
    console.log(`VWT P99 Parts: ${result.counts.vwtParts} parts`);

    return result;
}

app.get('/api/load-product-database', async (req, res) => {
  try {
    // Return in-memory cached data if available for fastest response
    if (cachedProductData) {
      console.log('Returning cached product data (in-memory)');
      return res.json(cachedProductData);
    }

    // Fallback to node-cache if present and warm the in-memory cache
    const cachedData = productCache.get('productData');
    if (cachedData) {
      console.log('Returning cached product data (node-cache) and warming in-memory cache');
      cachedProductData = cachedData;
      return res.json(cachedData);
    }

    const result = await loadProductDatabaseFromSharePoint();
    res.json(result);
// ... your XLSX reading and parsing logic ...
  } catch (error) {
    console.error('Critical error loading product database:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// Replace single-row append route with multi-line aware append
app.post('/api/append-to-tracker', async (req, res) => {
  try {
    const { rowData, quoteData } = req.body;

    // Helper to determine if a line item is empty (no meaningful fields)
    const isEmptyLine = (li) => {
      if (!li) return true;
      if (li.partSpecific && (li.partSpecific.custMaterialNo || li.partSpecific.danfossMaterialNumber)) return false;
      if ((li.bomInfo || []).some(i => i && i.danfossPN)) return false;
      if ((li.additionalBomInfo || []).some(i => i && i.danfossPN)) return false;
      if (li.pricingDetails && li.pricingDetails.totalPrice) return false;
      return true;
    };

    let rowsToAppend = [];

    if (quoteData && Array.isArray(quoteData.lineItems)) {
      const providedCount = Number(quoteData.commonFields?.noOfLineItems) || quoteData.lineItems.length;
      const actualCount = quoteData.lineItems.length;
      if (providedCount !== actualCount) {
        return res.status(400).json({
          success: false,
          error: `Number of Line Items (${providedCount}) does not match lines provided (${actualCount}). Update No. of Line Items or add/remove lines.`
        });
      }

      const emptyLines = [];
      quoteData.lineItems.forEach((li, idx) => {
        if (isEmptyLine(li)) emptyLines.push(idx + 1);
      });
      if (emptyLines.length > 0) {
        return res.status(400).json({
          success: false,
          error: `Please fill data for lines: ${emptyLines.join(', ')} or reduce No. of Line Items.`,
          emptyLines
        });
      }

      for (let i = 0; i < quoteData.lineItems.length; i++) {
        rowsToAppend.push(formatQuoteDataForExcel(quoteData, i));
      }
    } else if (Array.isArray(rowData)) {
      rowsToAppend.push(rowData);
    } else {
      return res.status(400).json({ success: false, error: 'rowData (array) or quoteData with lineItems required' });
    }

    const appendResult = await appendRowsToQhubData(rowsToAppend);
    console.log(`Appended ${appendResult.appended} row(s) to QHUB DATA (${appendResult.sheet})`);
    res.json({ success: true, message: `Appended ${appendResult.appended} row(s)`, appendedLines: rowsToAppend.map((_, i) => i + 1) });

  } catch (error) {
    console.error('Error appending to tracker:', error);
    res.status(500).json({ success: false, error: error.message });
  }
});

// HELPER: append multiple rows to QHUB DATA.xlsx (creates file/sheet if missing)
// Supports both SharePoint and local file system.
async function appendRowsToQhubData(rows) {
  let workbook;
  let sheetName = 'QHUB_DATA';

  const shiftFormulaRows = (formula, fromRow1, toRow1) => {
    if (!formula || typeof formula !== 'string') return formula;
    const delta = toRow1 - fromRow1;
    if (delta === 0) return formula;
    return formula.replace(/(\$?[A-Za-z]{1,3})(\$?)(\d+)/g, (m, col, absRow, rowNum) => {
      if (absRow === '$') return m;
      const nextRow = Math.max(1, Number(rowNum) + delta);
      return `${col}${nextRow}`;
    });
  };

  const setCellValue = (worksheet, row1, col0, value) => {
    const address = XLSX.utils.encode_cell({ r: row1 - 1, c: col0 });
    if (value === undefined || value === null) {
      delete worksheet[address];
      return;
    }
    if (typeof value === 'number' && Number.isFinite(value)) {
      worksheet[address] = { t: 'n', v: value };
      return;
    }
    if (typeof value === 'boolean') {
      worksheet[address] = { t: 'b', v: value };
      return;
    }
    if (value instanceof Date) {
      worksheet[address] = { t: 'd', v: value };
      return;
    }
    worksheet[address] = { t: 's', v: String(value) };
  };

  try {
    workbook = await readWorkbook('qhubData');
    sheetName = workbook.SheetNames[0] || sheetName;
    let worksheet = workbook.Sheets[sheetName];

    if (!worksheet || !worksheet['!ref']) {
      const data = [HEADERS, ...rows];
      worksheet = XLSX.utils.aoa_to_sheet(data);
      workbook.Sheets[sheetName] = worksheet;
      if (!workbook.SheetNames.includes(sheetName)) {
        workbook.SheetNames.push(sheetName);
      }
    } else {
      const range = XLSX.utils.decode_range(worksheet['!ref']);
      const maxInputCol = rows.reduce(
        (m, r) => Math.max(m, (Array.isArray(r) ? r.length : 0) - 1),
        -1
      );
      const maxCol = Math.max(range.e.c, HEADERS.length - 1, maxInputCol);

      let lastRow1 = range.e.r + 1;

      rows.forEach((rowValues) => {
        const row = Array.isArray(rowValues) ? rowValues : [];
        const newRow1 = lastRow1 + 1;

        for (let c = 0; c <= maxCol; c++) {
          const hasInputValue = c < row.length;
          if (hasInputValue) {
            setCellValue(worksheet, newRow1, c, row[c]);
            continue;
          }

          const srcAddress = XLSX.utils.encode_cell({ r: lastRow1 - 1, c });
          const destAddress = XLSX.utils.encode_cell({ r: newRow1 - 1, c });
          const sourceCell = worksheet[srcAddress];

          if (sourceCell && sourceCell.f) {
            const clonedCell = { ...sourceCell };
            clonedCell.f = shiftFormulaRows(sourceCell.f, lastRow1, newRow1);
            delete clonedCell.w;
            delete clonedCell.v;
            worksheet[destAddress] = clonedCell;
          }
        }

        lastRow1 = newRow1;
      });

      worksheet['!ref'] = XLSX.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: lastRow1 - 1, c: maxCol }
      });
    }
  } catch (err) {
    // File does not exist yet – create a new workbook
    workbook = XLSX.utils.book_new();
    const data = [HEADERS, ...rows];
    const worksheet = XLSX.utils.aoa_to_sheet(data);
    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  }

  // Write back
  if (USE_SHAREPOINT) {
    const buf = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
    await uploadQhubData(buf);
  } else {
    fs.mkdirSync(path.dirname(EXCEL_FILE_PATH), { recursive: true });
    XLSX.writeFile(workbook, EXCEL_FILE_PATH);
  }

  return { appended: rows.length, sheet: sheetName };
}

// Replace existing formatQuoteDataForExcel with multi-line aware version
function formatQuoteDataForExcel(quoteData, lineIndex = 0) {
  const currentDate = new Date();
  const currentDateStr = currentDate.toLocaleDateString();
  const currentTimeStr = currentDate.toLocaleTimeString();

  // Select requested line item
  const lineItem = (quoteData.lineItems && quoteData.lineItems[lineIndex]) || {};
  const partSpecific = lineItem.partSpecific || {};
  const bomInfo = lineItem.bomInfo || [];
  const additionalBomInfo = lineItem.additionalBomInfo || [];
  const otherHaInfo = lineItem.otherHaInfo || {};
  const pricingDetails = lineItem.pricingDetails || {};
  const cmirInfo = lineItem.cmirInfo || {};

  const getBomItem = (index, defaultValue = '') => (bomInfo[index] || { danfossPN: defaultValue, qty: '', cost: '' });
  const getAdditionalBomItem = (index, defaultValue = '') => (additionalBomInfo[index] || { danfossPN: defaultValue, qty: '', cost: '' });

  const rowData = [
    // Common Fields (0-11)
    quoteData.commonFields?.caseNo || '',
    quoteData.commonFields?.quoteNo || '',
    quoteData.commonFields?.accountName || '',
    quoteData.commonFields?.customerId || '',
    quoteData.commonFields?.customerRfq || '',
    quoteData.commonFields?.quoteType || '',
    quoteData.commonFields?.caseReceivedDate || '',
    quoteData.commonFields?.customerDueDate || '',
    quoteData.commonFields?.aeCompletionDate || '',
    quoteData.commonFields?.paeName || '',
    quoteData.commonFields?.sellingPlant || '',
    quoteData.commonFields?.noOfLineItems || '1',

    // Current Line (12)
    String(lineIndex + 1),

  // Part Specific (13-22)
  partSpecific.custMaterialNo || '',
  partSpecific.customerRev || '',
  partSpecific.chart || '',
  partSpecific.chartRev || '',
  partSpecific.danfossMaterialNumber || '',
  partSpecific.platformApplication || '',
  partSpecific.eau || '',
  partSpecific.danfossMoq || '',
  // New: Customer Specific Part (inserted before Hose Assy. OAL)
  partSpecific.customerSpecificPart || '',
  partSpecific.hoseAssyOal || '',
  // New: Uniq Key (inserted after Hose Assy. OAL)
  partSpecific.uniqKey || '',

    // BOM Items - Hose 1 (22-30)
    getBomItem(0).danfossPN,
    getBomItem(0).qty,
    getBomItem(0).cost,
    getBomItem(0).hoseFields?.hoseSeries || '',
    getBomItem(0).hoseFields?.hoseDashSize || '',
    getBomItem(0).hoseFields?.workingPressure || '',
    getBomItem(0).hoseFields?.bendRadiusMin || '',
    getBomItem(0).hoseFields?.hoseBrand || '',

    // BOM Items - Hose 2 (31-38)
    getBomItem(1).danfossPN,
    getBomItem(1).qty,
    getBomItem(1).cost,
    getBomItem(1).hoseFields?.hoseSeries || '',
    getBomItem(1).hoseFields?.hoseDashSize || '',
    getBomItem(1).hoseFields?.workingPressure || '',
    getBomItem(1).hoseFields?.bendRadiusMin || '',
    getBomItem(1).hoseFields?.hoseBrand || '',

    // BOM Items - Fitting 1 (39-46)
    getBomItem(2).danfossPN,
    getBomItem(2).qty,
    getBomItem(2).cost,
    getBomItem(2).fittingFields?.fittingSeries || '',
    getBomItem(2).fittingFields?.fittingEndType || '',
    getBomItem(2).fittingFields?.fittingSize || '',
    getBomItem(2).fittingFields?.fittingAngle || '',

    // BOM Items - Fitting 2 (47-53)
    getBomItem(3).danfossPN,
    getBomItem(3).qty,
    getBomItem(3).cost,
    getBomItem(3).fittingFields?.fittingSeries || '',
    getBomItem(3).fittingFields?.fittingEndType || '',
    getBomItem(3).fittingFields?.fittingSize || '',
    getBomItem(3).fittingFields?.fittingAngle || '',

    // BOM Items - Fitting 3 (54-60)
    getBomItem(4).danfossPN,
    getBomItem(4).qty,
    getBomItem(4).cost,
    getBomItem(4).fittingFields?.fittingSeries || '',
    getBomItem(4).fittingFields?.fittingEndType || '',
    getBomItem(4).fittingFields?.fittingSize || '',
    getBomItem(4).fittingFields?.fittingAngle || '',

    // BOM Items - Socket (61-63)
    getBomItem(5).danfossPN,
    getBomItem(5).qty,
    getBomItem(5).cost,

    // Additional BOM Items - O'Rings (64-75)
    getAdditionalBomItem(0).danfossPN,
    getAdditionalBomItem(0).qty,
    getAdditionalBomItem(0).cost,
    getAdditionalBomItem(1).danfossPN,
    getAdditionalBomItem(1).qty,
    getAdditionalBomItem(1).cost,
    getAdditionalBomItem(2).danfossPN,
    getAdditionalBomItem(2).qty,
    getAdditionalBomItem(2).cost,
    getAdditionalBomItem(3).danfossPN,
    getAdditionalBomItem(3).qty,
    getAdditionalBomItem(3).cost,

    // Additional BOM Items - Hose Protection/Sleeve (76-81)
    getAdditionalBomItem(4).danfossPN,
    getAdditionalBomItem(4).qty,
    getAdditionalBomItem(4).cost,
    getAdditionalBomItem(5).danfossPN,
    getAdditionalBomItem(5).qty,
    getAdditionalBomItem(5).cost,

    // Additional BOM Items - Flanges (82-87)
    getAdditionalBomItem(6).danfossPN,
    getAdditionalBomItem(6).qty,
    getAdditionalBomItem(6).cost,
    getAdditionalBomItem(7).danfossPN,
    getAdditionalBomItem(7).qty,
    getAdditionalBomItem(7).cost,

    // Additional BOM Items - Caps (88-90)
    getAdditionalBomItem(8).danfossPN,
    getAdditionalBomItem(8).qty,
    getAdditionalBomItem(8).cost,

    // Additional BOM Items - Labels (91-93)
    getAdditionalBomItem(9).danfossPN,
    getAdditionalBomItem(9).qty,
    getAdditionalBomItem(9).cost,

    // Additional BOM Items - Cable/Zip Tie (94-96)
    getAdditionalBomItem(10).danfossPN,
    getAdditionalBomItem(10).qty,
    getAdditionalBomItem(10).cost,

    // Additional BOM Items - Tapes (97-99)
    getAdditionalBomItem(11).danfossPN,
    getAdditionalBomItem(11).qty,
    getAdditionalBomItem(11).cost,

    // Additional BOM Items - Others (100-111)
    getAdditionalBomItem(12).danfossPN,
    getAdditionalBomItem(12).qty,
    getAdditionalBomItem(12).cost,
    getAdditionalBomItem(13).danfossPN,
    getAdditionalBomItem(13).qty,
    getAdditionalBomItem(13).cost,
    getAdditionalBomItem(14).danfossPN,
    getAdditionalBomItem(14).qty,
    getAdditionalBomItem(14).cost,

    // Other HA Info (112-118)
    otherHaInfo.cleanlinessCost || '',
    otherHaInfo.haLabour || '',
    otherHaInfo.sleeveAssyLaborCost || '',
    otherHaInfo.accessoriesLabourCost || '',
    otherHaInfo.activationLeadTime || '',
    otherHaInfo.leadTime || '',
    otherHaInfo.phaseAngle || '',

    // Pricing Details (119-121)
    pricingDetails.totalCost || '',
    pricingDetails.marginPercent || '',
    pricingDetails.totalPrice || '',

    // CMIR Info (122-128)
    cmirInfo.deviations || '',
    cmirInfo.externalComments || '',
    cmirInfo.manufacturingComment || '',
    cmirInfo.manufacturingCommentContd || '',
    cmirInfo.identificationComments || '',
    cmirInfo.micEsCoc || '',
    cmirInfo.engineeringNotes || '',

    // Export Date and Time (129-130)
    currentDateStr,
    currentTimeStr
  ];

  return rowData;
}

// ENHANCED RETRIEVE DATA WITH MULTIPLE SEARCH OPTIONS
app.post('/api/retrieve-data', async (req, res) => {
  try {
    const { searchBy, searchValue, lineNumber } = req.body;

    console.log('Retrieve request received');

    // Validate that searchBy is provided
    if (!searchBy || searchBy.toString().trim() === '') {
      console.warn('Missing searchBy parameter');
      return res.status(400).json({
        success: false,
        error: 'Please select a search criteria (Case No., Quote No., Customer Material No., or Danfoss Material No.)'
      });
    }

    // Validate that searchValue is provided
    if (!searchValue || searchValue.toString().trim() === '') {
      console.warn('Missing searchValue parameter');
      return res.status(400).json({
        success: false,
        error: 'Please enter a search value'
      });
    }

    let workbook;
    try {
      workbook = await readWorkbook('qhubData');
    } catch (err) {
      if (err.code === 'ENOENT') {
        console.error('Excel file not found');
        return res.status(404).json({
          success: false,
          error: 'QHUB DATA.xlsx file not found'
        });
      }
      throw err;
    }

    const worksheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    if (data.length <= 1) {
      console.warn('No data rows found in tracker');
      return res.json({
        success: false,
        error: 'No data found in tracker'
      });
    }

    const headers = data[0];
    const rows = data.slice(1);

    console.log(`Total rows in sheet: ${rows.length}`);

    const searchColumns = {
      'caseNo': 0,
      'quoteNo': 1,
      'custMaterialNo': 13,
      'danfossMaterialNo': 17
    };

    const searchColumnIndex = searchColumns[searchBy];

    if (searchColumnIndex === undefined) {
      console.error('Invalid searchBy parameter:', searchBy);
      return res.status(400).json({
        success: false,
        error: 'Invalid search criteria. Please use: caseNo, quoteNo, custMaterialNo, or danfossMaterialNo'
      });
    }

    console.log(`Searching column index ${searchColumnIndex} (${searchBy})`);

    const matchingRows = rows.filter((row, rowIndex) => {
      const cellValue = row[searchColumnIndex];
      
      // Check if cell value exists and is not empty
      if (!cellValue || cellValue.toString().trim() === '') {
        return false;
      }
      
      const cellValueStr = cellValue.toString().trim().toLowerCase();
      const searchValueStr = searchValue.toString().trim().toLowerCase();
      
      // Use exact match for better accuracy (you can change to .includes() if needed)
      const matches = cellValueStr === searchValueStr || cellValueStr.includes(searchValueStr);

      // If lineNumber is specified and searchBy is not caseNo, filter by line number
      if (matches && lineNumber && searchBy !== 'caseNo' && searchBy !== 'quoteNo') {
        const rowLineNumber = row[12]; // Column index 12 is "Current Line"
        const lineMatch = rowLineNumber && rowLineNumber.toString() === lineNumber.toString();
        return lineMatch;
      }

      return matches;
    });

    console.log(`Search criteria: ${searchBy}${lineNumber ? ', with line filter' : ''}`);
    console.log(`Found ${matchingRows.length} matching row(s)`);

    if (matchingRows.length === 0) {
      console.warn(`No matches found for ${searchBy}`);
      return res.json({
        success: false,
        error: `No data found for ${searchBy}: "${searchValue}"${lineNumber ? ` on Line: ${lineNumber}` : ''}. Please verify the value exists in the tracker.`
      });
    }

    const selectedRow = matchingRows[0];
    
    // Map Excel data to frontend structure
    const getBomItem = (index) => {
      const baseIndex = 24 + (index * 8); // BOM items start at index 24
      return {
        danfossPN: selectedRow[baseIndex] || '',
        qty: selectedRow[baseIndex + 1] || '',
        cost: selectedRow[baseIndex + 2] || '',
        hoseFields: index < 2 ? {
          hoseSeries: selectedRow[baseIndex + 3] || '',
          hoseDashSize: selectedRow[baseIndex + 4] || '',
          workingPressure: selectedRow[baseIndex + 5] || '',
          bendRadiusMin: selectedRow[baseIndex + 6] || '',
          hoseBrand: selectedRow[baseIndex + 7] || ''
        } : undefined,
        fittingFields: index >= 2 && index <= 4 ? {
          fittingSeries: selectedRow[baseIndex + 3] || '',
          fittingEndType: selectedRow[baseIndex + 4] || '',
          fittingSize: selectedRow[baseIndex + 5] || '',
          fittingAngle: selectedRow[baseIndex + 6] || ''
        } : undefined
      };
    };

    const getAdditionalBomItem = (index) => {
      const baseIndex = 64 + (index * 3); // Additional BOM items start at index 64
      return {
        danfossPN: selectedRow[baseIndex] || '',
        qty: selectedRow[baseIndex + 1] || '',
        cost: selectedRow[baseIndex + 2] || ''
      };
    };

    // Create structured data matching frontend expectations
    const structuredData = {
      commonFields: {
        caseNo: selectedRow[0] || '',
        quoteNo: selectedRow[1] || '',
        accountName: selectedRow[2] || '',
        customerId: selectedRow[3] || '',
        customerRfq: selectedRow[4] || '',
        quoteType: selectedRow[5] || '',
        caseReceivedDate: selectedRow[6] || '',
        customerDueDate: selectedRow[7] || '',
        aeCompletionDate: selectedRow[8] || '',
        paeName: selectedRow[9] || '',
        sellingPlant: selectedRow[10] || '',
        noOfLineItems: selectedRow[11] || '1'
      },
      partSpecific: {
        custMaterialNo: selectedRow[13] || '',
        customerRev: selectedRow[14] || '',
        chart: selectedRow[15] || '',
        chartRev: selectedRow[16] || '',
        danfossMaterialNumber: selectedRow[17] || '',
        platformApplication: selectedRow[18] || '',
        eau: selectedRow[19] || '',
        danfossMoq: selectedRow[20] || '',
        customerSpecificPart: selectedRow[21] || '',
        hoseAssyOal: selectedRow[22] || '',
        uniqKey: selectedRow[23] || ''
      },
      bomInfo: [
        getBomItem(0), // Hose 1
        getBomItem(1), // Hose 2
        getBomItem(2), // Fitting 1
        getBomItem(3), // Fitting 2
        getBomItem(4), // Fitting 3
        getBomItem(5)  // Socket
      ],
      additionalBomInfo: [
        getAdditionalBomItem(0),  // O'Ring 1
        getAdditionalBomItem(1),  // O'Ring 2
        getAdditionalBomItem(2),  // O'Ring 3
        getAdditionalBomItem(3),  // O'Ring 4
        getAdditionalBomItem(4),  // Hose Protection/Sleeve 1
        getAdditionalBomItem(5),  // Hose Protection/Sleeve 2
        getAdditionalBomItem(6),  // Flange 1
        getAdditionalBomItem(7),  // Flange 2
        getAdditionalBomItem(8),  // Caps
        getAdditionalBomItem(9),  // Labels
        getAdditionalBomItem(10), // Cable/Zip Tie
        getAdditionalBomItem(11), // Tapes
        getAdditionalBomItem(12), // Other 1
        getAdditionalBomItem(13), // Other 2
        getAdditionalBomItem(14)  // Other 3
      ],
      otherHaInfo: {
        cleanlinessCost: selectedRow[112] || '',
        haLabour: selectedRow[113] || '',
        sleeveAssyLaborCost: selectedRow[114] || '',
        accessoriesLabourCost: selectedRow[115] || '',
        activationLeadTime: selectedRow[116] || '',
        leadTime: selectedRow[117] || '',
        phaseAngle: selectedRow[118] || ''
      },
      pricingDetails: {
        totalCost: selectedRow[119] || '',
        marginPercent: selectedRow[120] || '',
        totalPrice: selectedRow[121] || ''
      },
      cmirInfo: {
        deviations: selectedRow[122] || '',
        externalComments: selectedRow[123] || '',
        manufacturingComment: selectedRow[124] || '',
        manufacturingCommentContd: selectedRow[125] || '',
        identificationComments: selectedRow[126] || '',
        micEsCoc: selectedRow[127] || '',
        engineeringNotes: selectedRow[128] || ''
      }
    };

    console.log(`Retrieved and structured data for ${searchBy} (found ${matchingRows.length} matches, returning first match)`);

    res.json({
      success: true,
      data: structuredData,
      foundMatches: matchingRows.length,
      searchCriteria: searchBy,
      lineNumber: selectedRow[12] || ''
    });

  } catch (error) {
    console.error('Error retrieving data:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// GENERATE SALESFORCE CSV FILE
app.post('/api/generate-salesforce-csv', (req, res) => {
  try {
    const { quoteData } = req.body;

    console.log('Generating Salesforce CSV file...');

    // Build CSV with one row per line item using requested headers and mappings
    const csvData = [];
    const headers = [
      'Type',
      'Quantity',
      'Quoted Price',
      'Cost',
      'Customer Material Number',
      'Model Code',
      'Approval Comments',
      'External Comments',
      'Lead Time (Days)',
      'Min. Order Qty.',
      'Activation Lead Time',
      'Material Number',
      'Margin',
      'CRN Number',
      'Quote Number',
      'Account Name',
      'Completed by AE',
      'Completed Date (DD/MM/YYYY)',
      'No Quote Keyword'
    ];

    csvData.push(headers);

    // For each line item produce one CSV row with the requested mapping
    (quoteData.lineItems || []).forEach((lineItem) => {
      const common = quoteData.commonFields || {};
      const part = lineItem.partSpecific || {};
      const pricing = lineItem.pricingDetails || {};
      const other = lineItem.otherHaInfo || {};
      const cmir = lineItem.cmirInfo || {};

      // Assumptions (used when explicit fields are not present):
      // - Type: prefer part.type, fall back to common.quoteType, then 'Standard'
      // - Model Code: part.modelCode (if not present, empty)
      // - Approval Comments: cmir.deviations (if any)
      // - Cost: pricing.totalCost if available
      // - Quantity: part.eau
      const csvRow = [
        part.type || common.quoteType || 'Standard',                       // Type
        part.eau || '',                                                    // Quantity (EAU)
        pricing.totalPrice || '',                                          // Quoted Price (Total Price $)
        pricing.totalCost || '',                                           // Cost (Total Cost $)
        part.custMaterialNo || '',                                         // Customer Material Number
        part.modelCode || part.platformApplication || '',                  // Model Code
        cmir.deviations || '',                                             // Approval Comments
        cmir.externalComments || '',                                       // External Comments
        other.leadTime || '',                                              // Lead Time (Days)
        part.danfossMoq || '',                                              // Min. Order Qty.
        other.activationLeadTime || '',                                    // Activation Lead Time
        part.danfossMaterialNumber || '',                                  // Material Number
        pricing.marginPercent || pricing.margin || '',                     // Margin (%)
        common.caseNo || '',                                                // CRN Number (Case No.)
        common.quoteNo || '',                                                // Quote Number
        common.accountName || '',                                            // Account Name
        common.paeName || common.completedBy || '',                          // Completed by AE (PAE Name)
        common.aeCompletionDate || '',                                       // Completed Date (DD/MM/YYYY)
        common.noQuoteKeyword || ''                                          // No Quote Keyword
      ];

      csvData.push(csvRow);
    });

    const csvContent = csvData.map(row =>
      row.map(field => `"${field}"`).join(',')
    ).join('\n');

    const quoteNo = quoteData.commonFields.quoteNo || 'NO_QUOTE';
    const accountName = quoteData.commonFields.accountName || 'NO_ACCOUNT';
    const caseNo = quoteData.commonFields.caseNo || 'NO_CASE';

    const cleanQuoteNo = quoteNo.replace(/[^a-zA-Z0-9]/g, '');
    const cleanAccountName = accountName.replace(/[^a-zA-Z0-9]/g, '');
    const cleanCaseNo = caseNo.replace(/[^a-zA-Z0-9]/g, '');

    const fileName = `${cleanQuoteNo}_${cleanAccountName}_${cleanCaseNo}.csv`;

    console.log(`Generated Salesforce CSV with ${csvData.length - 1} rows`);

    res.json({
      success: true,
      csvContent: csvContent,
      fileName: fileName,
      rowCount: csvData.length - 1
    });

  } catch (error) {
    console.error('Error generating Salesforce CSV:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// Update send-to-salesforce to append all lines to QHUB DATA and return log of appended lines
app.post('/api/send-to-salesforce', async (req, res) => {
  try {
    const { quoteData } = req.body;
    console.log('Starting Send to Salesforce process...');

    if (!quoteData || !Array.isArray(quoteData.lineItems) || quoteData.lineItems.length === 0) {
      return res.status(400).json({ success: false, error: 'quoteData with lineItems is required' });
    }

    // Build rows for all lines and append first
    const rowsToAppend = quoteData.lineItems.map((_, idx) => formatQuoteDataForExcel(quoteData, idx));
    try {
      const appendResult = appendRowsToQhubData(rowsToAppend);
      console.log(`Appended ${appendResult.appended} line(s) to ${appendResult.sheet}`);
    } catch (appendErr) {
      console.error('Failed to append lines to QHUB DATA:', appendErr);
      return res.status(500).json({ success: false, error: 'Failed to append lines to QHUB DATA', details: appendErr.message });
    }

    // Build CSV payload for Salesforce (one row per line item using requested mapping)
    const csvData = [];
    const headers = [
      'Type',
      'Quantity',
      'Quoted Price',
      'Cost',
      'Customer Material Number',
      'Model Code',
      'Approval Comments',
      'External Comments',
      'Lead Time (Days)',
      'Min. Order Qty.',
      'Activation Lead Time',
      'Material Number',
      'Margin',
      'CRN Number',
      'Quote Number',
      'Account Name',
      'Completed by AE',
      'Completed Date (DD/MM/YYYY)',
      'No Quote Keyword'
    ];
    csvData.push(headers);

    (quoteData.lineItems || []).forEach((lineItem) => {
      const common = quoteData.commonFields || {};
      const part = lineItem.partSpecific || {};
      const pricing = lineItem.pricingDetails || {};
      const other = lineItem.otherHaInfo || {};
      const cmir = lineItem.cmirInfo || {};

      const csvRow = [
        part.type || common.quoteType || 'Standard',
        part.eau || '',
        pricing.totalPrice || '',
        pricing.totalCost || '',
        part.custMaterialNo || '',
        part.modelCode || part.platformApplication || '',
        cmir.deviations || '',
        cmir.externalComments || '',
        other.leadTime || '',
        part.danfossMoq || '',
        other.activationLeadTime || '',
        part.danfossMaterialNumber || '',
        pricing.marginPercent || pricing.margin || '',
        common.caseNo || '',
        common.quoteNo || '',
        common.accountName || '',
        common.paeName || common.completedBy || '',
        common.aeCompletionDate || '',
        common.noQuoteKeyword || ''
      ];

      csvData.push(csvRow);
    });

    const csvContent = csvData.map(row => row.map(field => `"${field}"`).join(',')).join('\n');

    const quoteNo = quoteData.commonFields.quoteNo || 'NO_QUOTE';
    const accountName = quoteData.commonFields.accountName || 'NO_ACCOUNT';
    const caseNo = quoteData.commonFields.caseNo || 'NO_CASE';
    const cleanQuoteNo = quoteNo.replace(/[^a-zA-Z0-9]/g, '');
    const cleanAccountName = accountName.replace(/[^a-zA-Z0-9]/g, '');
    const cleanCaseNo = caseNo.replace(/[^a-zA-Z0-9]/g, '');
    const fileName = `${cleanQuoteNo}_${cleanAccountName}_${cleanCaseNo}.csv`;

    console.log(`Generated Salesforce CSV with ${csvData.length - 1} rows`);

    // Return response including which lines were appended
    res.json({
      success: true,
      message: `Appended ${rowsToAppend.length} line(s) to QHUB DATA and generated Salesforce CSV.`,
      appendedLines: rowsToAppend.map((_, i) => i + 1),
      csvContent,
      fileName,
      rowCount: csvData.length - 1
    });

  } catch (error) {
    console.error('Error in Send to Salesforce:', error);
    res.status(500).json({ success: false, error: error.message });
  }
});

// Update SAP endpoints to append all lines before running automation
app.post('/api/send-to-sap-global', async (req, res) => {
  try {
    const { quoteData } = req.body;
    if (!quoteData || !Array.isArray(quoteData.lineItems) || quoteData.lineItems.length === 0) {
      return res.status(400).json({ success: false, error: 'quoteData with lineItems is required' });
    }

    const rowsToAppend = quoteData.lineItems.map((_, idx) => formatQuoteDataForExcel(quoteData, idx));
    await appendRowsToQhubData(rowsToAppend);

    const pythonScript = path.join(__dirname, 'SAP_automation.py');

    // Determine uniq key to pass to the Python script.
    // Priority order:
    // 1. req.body.uniq_key or req.body.uniqKey (frontend explicitly passes uniq key)
    // 2. req.query.uniq_key (GET/query param)
    // 3. quoteData.commonFields?.uniqKey
    // 4. quoteData.lineItems[0]?.partSpecific?.uniqKey
    const uniqKeyValue = req.body?.uniq_key || req.body?.uniqKey || req.query?.uniq_key || quoteData.commonFields?.uniqKey || (quoteData.lineItems && quoteData.lineItems[0]?.partSpecific?.uniqKey) || '';

    if (!uniqKeyValue) {
      console.error('Missing uniqKey - cannot run SAP automation. Provide uniq_key in the request body/query or include it in quoteData.');
      return res.status(400).json({ success: false, error: 'uniqKey is required (req.body.uniq_key / req.body.uniqKey / req.query.uniq_key or in quoteData)' });
    }

    console.log(`Passing uniq_key to SAP script: ${maskSensitiveValue(uniqKeyValue)}`);

    // Comprehensive validation - Whitelist approach for CWE-78 prevention
    // Uniq key must be alphanumeric, underscore, or hyphen only
    const uniqKeyAllowedPattern = /^[a-zA-Z0-9_-]+$/;
    if (!uniqKeyValue || typeof uniqKeyValue !== 'string' || uniqKeyValue.length === 0) {
      console.error('Invalid uniq_key: empty or not a string');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }
    if (uniqKeyValue.length > 255) {
      console.error('Invalid uniq_key: exceeds length limit');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }
    if (!uniqKeyAllowedPattern.test(uniqKeyValue)) {
      console.error('Invalid uniq_key: contains disallowed characters');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }

    // Sanitize uniq key - use only validated value, never pass raw input
    const sanitizedUniqKey = uniqKeyValue.trim().slice(0, 255);

    // Set headers for Server-Sent Events (SSE)
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    // Build Python args: use --sharepoint when SP is configured, else --file with local path
    const pythonArgs = [pythonScript, '--uniq_key', sanitizedUniqKey];
    if (USE_SHAREPOINT) {
      pythonArgs.push('--sharepoint');
    } else {
      pythonArgs.push('--file', EXCEL_FILE_PATH);
    }

    const pythonProcess = spawn('python', pythonArgs);

    let allLogs = [];
    let output = '';
    let errorOutput = '';

    pythonProcess.stdout.on('data', (data) => {
      const chunk = data.toString();
      output += chunk;
      console.log(`SAP Python output chunk received (${chunk.length} chars)`);
      
      // Parse JSON logs emitted by Python logger
      const logMatches = chunk.matchAll(/__LOG_JSON__(.+?)__LOG_JSON_END__/g);
      for (const match of logMatches) {
        try {
          const logEntry = JSON.parse(match[1]);
          allLogs.push(logEntry);
          // Send real-time log update via SSE
          res.write(`data: ${JSON.stringify({ type: 'log', data: logEntry })}\n\n`);
        } catch (e) {
          console.error('Failed to parse log JSON:', e);
        }
      }
    });

    pythonProcess.stderr.on('data', (data) => {
      errorOutput += data.toString();
      console.error(`SAP Python error chunk received (${data.toString().length} chars)`);
      res.write(`data: ${JSON.stringify({ type: 'error', message: data.toString() })}\n\n`);
    });

    pythonProcess.on('close', (code) => {
      if (code === 0) {
        res.write(`data: ${JSON.stringify({ 
          type: 'complete', 
          success: true, 
          message: `Appended ${rowsToAppend.length} line(s) and SAP automation completed.`,
          logs: allLogs,
          appendedLines: rowsToAppend.map((_, i) => i + 1)
        })}\n\n`);
      } else {
        res.write(`data: ${JSON.stringify({ 
          type: 'complete', 
          success: false, 
          error: 'SAP automation failed', 
          details: errorOutput || output,
          logs: allLogs
        })}\n\n`);
      }
      res.end();
    });

    pythonProcess.on('error', (err) => {
      console.error('Failed to start Python process:', err);
      res.write(`data: ${JSON.stringify({ 
        type: 'complete', 
        success: false, 
        error: 'Failed to start SAP automation process', 
        details: err.message 
      })}\n\n`);
      res.end();
    });

  } catch (error) {
    console.error('Error in Send to SAP Global:', error);
    res.status(500).json({ success: false, error: error.message });
  }
});

app.post('/api/send-to-sap-all-tcodes', async (req, res) => {
  try {
    const { quoteData } = req.body;
    if (!quoteData || !Array.isArray(quoteData.lineItems) || quoteData.lineItems.length === 0) {
      return res.status(400).json({ success: false, error: 'quoteData with lineItems is required' });
    }

    const rowsToAppend = quoteData.lineItems.map((_, idx) => formatQuoteDataForExcel(quoteData, idx));
    await appendRowsToQhubData(rowsToAppend);

    const pythonScript = path.join(__dirname, 'SAP_automation.py');

    // Determine uniq key to pass to the Python script for All T-Codes.
    // Priority order: request body/query first, else quoteData fields.
    const uniqKeyValueAll = req.body?.uniq_key || req.body?.uniqKey || req.query?.uniq_key || quoteData.commonFields?.uniqKey || (quoteData.lineItems && quoteData.lineItems[0]?.partSpecific?.uniqKey) || '';

    if (!uniqKeyValueAll) {
      console.error('Missing uniqKey - cannot run SAP All T-Codes automation. Provide uniq_key in the request body/query or include it in quoteData.');
      return res.status(400).json({ success: false, error: 'uniqKey is required (req.body.uniq_key / req.body.uniqKey / req.query.uniq_key or in quoteData)' });
    }

    console.log(`Passing uniq_key to SAP All T-Codes script: ${maskSensitiveValue(uniqKeyValueAll)}`);

    // Comprehensive validation - Whitelist approach for CWE-78 prevention
    // Uniq key must be alphanumeric, underscore, or hyphen only
    const uniqKeyAllowedPatternAll = /^[a-zA-Z0-9_-]+$/;
    if (!uniqKeyValueAll || typeof uniqKeyValueAll !== 'string' || uniqKeyValueAll.length === 0) {
      console.error('Invalid uniq_key: empty or not a string');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }
    if (uniqKeyValueAll.length > 255) {
      console.error('Invalid uniq_key: exceeds length limit');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }
    if (!uniqKeyAllowedPatternAll.test(uniqKeyValueAll)) {
      console.error('Invalid uniq_key: contains disallowed characters');
      return res.status(400).json({ success: false, error: 'Invalid uniq_key format' });
    }

    // Sanitize uniq key - use only validated value, never pass raw input
    const sanitizedUniqKeyAll = uniqKeyValueAll.trim().slice(0, 255);

    // Set headers for Server-Sent Events (SSE)
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    // Build Python args: use --sharepoint when SP is configured, else --file with local path
    const scriptPath = path.resolve(pythonScript);
    const pythonArgs = [scriptPath, '--all-tcodes', '--uniq_key', sanitizedUniqKeyAll];
    if (USE_SHAREPOINT) {
      pythonArgs.push('--sharepoint');
    } else {
      pythonArgs.push('--file', path.resolve(EXCEL_FILE_PATH));
    }

    const pythonProcess = spawn('python', pythonArgs);

    let allLogs = [];
    let output = '';
    let errorOutput = '';

    pythonProcess.stdout.on('data', (data) => {
      const chunk = data.toString();
      output += chunk;
      console.log(`SAP Python output chunk received (${chunk.length} chars)`);
      
      // Parse JSON logs emitted by Python logger
      const logMatches = chunk.matchAll(/__LOG_JSON__(.+?)__LOG_JSON_END__/g);
      for (const match of logMatches) {
        try {
          const logEntry = JSON.parse(match[1]);
          allLogs.push(logEntry);
          // Send real-time log update via SSE
          res.write(`data: ${JSON.stringify({ type: 'log', data: logEntry })}\n\n`);
        } catch (e) {
          console.error('Failed to parse log JSON:', e);
        }
      }
    });

    pythonProcess.stderr.on('data', (data) => {
      errorOutput += data.toString();
      console.error(`SAP Python error chunk received (${data.toString().length} chars)`);
      res.write(`data: ${JSON.stringify({ type: 'error', message: data.toString() })}\n\n`);
    });

    pythonProcess.on('close', (code) => {
      if (code === 0) {
        res.write(`data: ${JSON.stringify({ 
          type: 'complete', 
          success: true, 
          message: `Appended ${rowsToAppend.length} line(s) and SAP All T-Codes automation completed.`,
          logs: allLogs,
          appendedLines: rowsToAppend.map((_, i) => i + 1)
        })}\n\n`);
      } else {
        res.write(`data: ${JSON.stringify({ 
          type: 'complete', 
          success: false, 
          error: 'SAP All T-Codes automation failed', 
          details: errorOutput || output,
          logs: allLogs
        })}\n\n`);
      }
      res.end();
    });

    pythonProcess.on('error', (err) => {
      console.error('Failed to start Python process:', err);
      res.write(`data: ${JSON.stringify({ 
        type: 'complete', 
        success: false, 
        error: 'Failed to start SAP All T-Codes process', 
        details: err.message 
      })}\n\n`);
      res.end();
    });

  } catch (error) {
    console.error('Error in Send to SAP All T-Codes:', error);
    res.status(500).json({ success: false, error: error.message });
  }
});

const PORT = 3001;
app.listen(PORT,'0.0.0.0', async () => {
  console.log(`Backend server running on http://0.0.0.0:${PORT}`);
  console.log('Excel and product database paths configured');
  // Pre-warm SharePoint connection + download files
  await warmUp();
  // Pre-load and cache the product database so the first user request is instant
  if (USE_SHAREPOINT) {
    try {
      console.log('Pre-loading product database into cache...');
      await loadProductDatabaseFromSharePoint();
      console.log('Product database pre-loaded and cached — first request will be instant');
    } catch (err) {
      console.error('Product database pre-load failed (will load on first request):', err.message);
    }
  }
  console.log('Server ready for requests');
});

