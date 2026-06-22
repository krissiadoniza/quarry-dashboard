/**
 * Google Apps Script - Quarry Dashboard Data API
 * 
 * Deploy this as a Web App to serve JSON data to the dashboard.
 * 
 * SETUP:
 * 1. Create a Google Sheet with the required tabs (see README)
 * 2. Open Extensions > Apps Script
 * 3. Paste this entire script
 * 4. Deploy > New Deployment > Web App
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy the Web App URL and paste it in the dashboard
 */

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const action = e.parameter.action || 'all';
  
  try {
    let result = {};
    
    if (action === 'all' || action === 'hauling') {
      result.hauling = getHaulingData(ss);
    }
    if (action === 'all' || action === 'port') {
      result.portDeliveries = getPortDeliveries(ss);
    }
    if (action === 'all' || action === 'prcc') {
      result.prccDeliveries = getPRCCDeliveries(ss);
    }
    if (action === 'all' || action === 'volume') {
      result.volumeMonitoring = getVolumeMonitoring(ss);
    }
    if (action === 'all' || action === 'btb') {
      result.btbDeliveries = getBTBDeliveries(ss);
    }
    if (action === 'all' || action === 'plant') {
      result.plantDeliveries = getPlantDeliveries(ss);
    }
    
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ===== HAULING DATA =====
function getHaulingData(ss) {
  const sheet = ss.getSheetByName('Hauling');
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const result = [];
  
  // Skip header row
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0];
    
    if (!dateVal) continue;
    
    const dateStr = formatDate(dateVal);
    if (!dateStr) continue;
    
    result.push({
      date: dateStr,
      trucks: Number(row[1]) || 0,
      trucksRunning: Number(row[2]) || 0,
      screenTrips: Number(row[3]) || 0,
      boulderTrips: Number(row[4]) || 0,
      backfillTrips: Number(row[5]) || 0,
      totalTrips: Number(row[6]) || 0
    });
  }
  
  return result.sort((a, b) => a.date.localeCompare(b.date));
}

// ===== PORT DELIVERIES (BTB Aggregated) =====
function getPortDeliveries(ss) {
  const sheet = ss.getSheetByName('BTB');
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const byDate = {};
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0];
    if (!dateVal) continue;
    
    const dateStr = formatDate(dateVal);
    if (!dateStr) continue;
    
    const qty = Number(row[3]) || 20;
    
    if (!byDate[dateStr]) {
      byDate[dateStr] = { date: dateStr, deliveries: 0, totalQty: 0 };
    }
    byDate[dateStr].deliveries++;
    byDate[dateStr].totalQty += qty;
  }
  
  return Object.values(byDate).sort((a, b) => a.date.localeCompare(b.date));
}

// ===== BTB INDIVIDUAL RECORDS =====
function getBTBDeliveries(ss) {
  const sheet = ss.getSheetByName('BTB');
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const result = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0];
    if (!dateVal || !row[1]) continue;
    
    const dateStr = formatDate(dateVal);
    if (!dateStr) continue;
    
    result.push({
      date: dateStr,
      plateNo: String(row[1]).trim(),
      drNumber: String(row[2]).trim(),
      qty: Number(row[3]) || 20
    });
  }
  
  return result;
}

// ===== PRCC DELIVERIES =====
function getPRCCDeliveries(ss) {
  const sheet = ss.getSheetByName('PRCC');
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const byDate = {};
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0];
    if (!dateVal) continue;
    
    const dateStr = formatDate(dateVal);
    if (!dateStr) continue;
    
    const trucks = Number(row[1]) || 0;
    const mt = Number(row[2]) || 0;
    
    if (!byDate[dateStr]) {
      byDate[dateStr] = { date: dateStr, trucks: 0, mt: 0 };
    }
    byDate[dateStr].trucks += trucks;
    byDate[dateStr].mt += mt;
  }
  
  return Object.values(byDate).sort((a, b) => a.date.localeCompare(b.date));
}

// ===== VOLUME MONITORING =====
function getVolumeMonitoring(ss) {
  const sheet = ss.getSheetByName('Volume');
  if (!sheet) return { boulders: [], screenLimestone: [] };
  
  const data = sheet.getDataRange().getValues();
  const boulders = [];
  const screenLimestone = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const type = String(row[0]).toLowerCase();
    const month = row[1];
    const volume = Number(row[2]) || 0;
    
    if (!month || volume === 0) continue;
    
    if (type.includes('boulder')) {
      boulders.push({ month: String(month), volume: volume });
    } else if (type.includes('screen') || type.includes('limestone')) {
      screenLimestone.push({ month: String(month), volume: volume });
    }
  }
  
  return { boulders, screenLimestone };
}

// ===== PLANT DELIVERIES =====
function getPlantDeliveries(ss) {
  const sheet = ss.getSheetByName('Plant');
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const result = [];
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0];
    if (!dateVal) continue;
    
    const dateStr = formatDate(dateVal);
    if (!dateStr) continue;
    
    result.push({
      date: dateStr,
      po: String(row[1] || ''),
      trucks: Number(row[2]) || 0,
      mt: Number(row[3]) || 0
    });
  }
  
  return result;
}

// ===== HELPER: Format date =====
function formatDate(val) {
  if (!val) return null;
  
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  
  if (typeof val === 'number' && val > 40000) {
    const d = new Date(1899, 11, 30);
    d.setDate(d.getDate() + val);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${dd}`;
  }
  
  if (typeof val === 'string') {
    const d = new Date(val);
    if (!isNaN(d.getTime())) {
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, '0');
      const dd = String(d.getDate()).padStart(2, '0');
      return `${y}-${m}-${dd}`;
    }
  }
  
  return null;
}

// ===== HELPER: Populate sheet from current data (run once) =====
function populateFromCurrentData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Create sheets if they don't exist
  const sheets = {
    'Hauling': ['Date', 'Trucks', 'Trucks Running', 'Screen Trips', 'Boulder Trips', 'Backfill Trips', 'Total Trips'],
    'BTB': ['Date', 'Plate No', 'DR Number', 'QTY'],
    'PRCC': ['Date', 'Trucks', 'MT'],
    'Volume': ['Type', 'Month', 'Volume'],
    'Plant': ['Date', 'PO#', 'Trucks', 'MT']
  };
  
  for (const [name, headers] of Object.entries(sheets)) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  }
}
