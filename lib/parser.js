const XLSX = require('xlsx');
const { parse: csvParse } = require('csv-parse/sync');
const { detectReportType } = require('./detector');

// ---- File reading ----

function readXlsx(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const allSheets = {};
  for (const name of wb.SheetNames) {
    allSheets[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false });
  }
  return { sheets: allSheets, sheetNames: wb.SheetNames };
}

function readCsv(buffer) {
  const text = buffer.toString('utf-8');
  const rows = csvParse(text, { relax_column_count: true, skip_empty_lines: false, relax_quotes: true });
  return { sheets: { 'Sheet1': rows }, sheetNames: ['Sheet1'] };
}

async function readPdf(buffer) {
  const pdfParse = require('pdf-parse');
  const data = await pdfParse(buffer);
  // Convert PDF text to rows
  const lines = data.text.split('\n').map(line => line.split(/\t|\s{2,}/).map(s => s.trim()));
  return { sheets: { 'Sheet1': lines }, sheetNames: ['Sheet1'] };
}

// ---- Utility ----

function cleanStr(s) {
  if (s == null) return '';
  return String(s).trim();
}

function parseNumber(s) {
  if (s == null || s === '') return null;
  const str = String(s).trim().replace(/[$,\s]/g, '');
  if (str === '' || str === '-') return 0;
  // Handle parentheses as negative: (1234) -> -1234
  const match = str.match(/^\((.+)\)$/);
  if (match) return -parseFloat(match[1]);
  const num = parseFloat(str);
  return isNaN(num) ? null : num;
}

function isEmptyRow(row) {
  return !row || row.every(c => cleanStr(c) === '');
}

function detectEntityAndPeriod(rows) {
  let entityName = '';
  let period = '';
  
  // Scan first 15 rows for entity name and period
  for (let i = 0; i < Math.min(15, rows.length); i++) {
    const line = rows[i].map(c => cleanStr(c)).join(' ').trim();
    if (!line) continue;
    
    // Period patterns
    const periodPatterns = [
      /(?:january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\s+\d{4}\s*(?:-|through|to)\s*(?:january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\s+\d{4}/i,
      /(?:for the (?:year|period|month)s? (?:ended?|ending))\s+.+\d{4}/i,
      /\d{1,2}\/\d{1,2}\/\d{2,4}\s*(?:-|to|through)\s*\d{1,2}\/\d{1,2}\/\d{2,4}/,
      /(?:accrual|cash) basis/i
    ];
    
    for (const pat of periodPatterns) {
      const m = line.match(pat);
      if (m && !period) {
        period = m[0];
      }
    }
    
    // Entity: usually the first non-empty, non-header line
    if (!entityName && line.length > 2 && !/^(profit|balance|aging|general|trial|page|date|time)/i.test(line)) {
      entityName = cleanStr(rows[i][0]) || line.split(/\s{3,}/)[0];
    }
  }
  
  return { entityName, period };
}

// ---- P&L Parser ----

function parsePnL(rows) {
  const { entityName, period } = detectEntityAndPeriod(rows);
  
  // Find header row with period columns
  let headerIdx = -1;
  let periods = [];
  
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const row = rows[i].map(c => cleanStr(c));
    // Look for month/date headers or "Total" column
    const datelike = row.filter(c => /(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|total|\d{4})/i.test(c));
    if (datelike.length >= 1 && row.some(c => c !== '')) {
      // Check if this looks like a column header row
      const nonEmpty = row.filter(c => c !== '');
      if (nonEmpty.length >= 2) {
        headerIdx = i;
        periods = row.slice(1).filter(c => c !== '');
        break;
      }
    }
  }
  
  if (headerIdx === -1) {
    // Fallback: assume single-period, first col is label, second is amount
    headerIdx = 0;
    periods = ['Total'];
  }
  
  const lineItems = [];
  let currentSection = '';
  let indent = 0;
  
  for (let i = headerIdx + 1; i < rows.length; i++) {
    if (isEmptyRow(rows[i])) continue;
    
    const label = cleanStr(rows[i][0]);
    if (!label) continue;
    
    const values = rows[i].slice(1).map(parseNumber);
    
    // Detect section headers vs line items
    const isTotal = /^total\s/i.test(label);
    const isSection = values.every(v => v === null || v === 0) && !isTotal;
    
    if (isSection && !isTotal) {
      currentSection = label;
      indent = 0;
    }
    
    lineItems.push({
      label,
      section: currentSection,
      is_total: isTotal,
      is_section_header: isSection && !isTotal,
      values: Object.fromEntries(periods.map((p, j) => [p, values[j] || 0]))
    });
  }
  
  // Extract key totals
  const totals = {};
  for (const item of lineItems) {
    if (item.is_total) {
      const key = item.label.replace(/^total\s+/i, '').toLowerCase().replace(/\s+/g, '_');
      totals[key] = item.values;
    }
  }
  
  return {
    report_type: 'profit_and_loss',
    detected_format: 'xlsx',
    period: period || (periods.length > 1 ? `${periods[0]} - ${periods[periods.length - 1]}` : periods[0] || ''),
    entity_name: entityName,
    data: {
      line_items: lineItems,
      periods,
      totals
    },
    metadata: {
      rows_parsed: rows.length,
      line_items_found: lineItems.length,
      confidence: 0.85
    }
  };
}

// ---- Balance Sheet Parser ----

function parseBalanceSheet(rows) {
  const { entityName, period } = detectEntityAndPeriod(rows);
  
  let headerIdx = -1;
  let periods = [];
  
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const row = rows[i].map(c => cleanStr(c));
    const datelike = row.filter(c => /(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|total|as of|\d{4})/i.test(c));
    if (datelike.length >= 1) {
      headerIdx = i;
      periods = row.slice(1).filter(c => c !== '');
      break;
    }
  }
  
  if (headerIdx === -1) { headerIdx = 0; periods = ['Total']; }
  
  const lineItems = [];
  let currentCategory = ''; // ASSETS, LIABILITIES, EQUITY
  let currentSection = '';
  
  for (let i = headerIdx + 1; i < rows.length; i++) {
    if (isEmptyRow(rows[i])) continue;
    const label = cleanStr(rows[i][0]);
    if (!label) continue;
    
    const values = rows[i].slice(1).map(parseNumber);
    const isTotal = /^total\s/i.test(label);
    const isSection = values.every(v => v === null || v === 0) && !isTotal;
    
    if (/^assets$/i.test(label)) { currentCategory = 'assets'; currentSection = ''; }
    else if (/^liabilities$/i.test(label)) { currentCategory = 'liabilities'; currentSection = ''; }
    else if (/^equity$/i.test(label) || /stockholder|shareholder/i.test(label)) { currentCategory = 'equity'; currentSection = ''; }
    
    if (isSection && !isTotal) currentSection = label;
    
    lineItems.push({
      label,
      category: currentCategory,
      section: currentSection,
      is_total: isTotal,
      is_section_header: isSection && !isTotal,
      values: Object.fromEntries(periods.map((p, j) => [p, values[j] || 0]))
    });
  }
  
  const totals = {};
  for (const item of lineItems) {
    if (item.is_total) {
      const key = item.label.replace(/^total\s+/i, '').toLowerCase().replace(/\s+/g, '_');
      totals[key] = item.values;
    }
  }
  
  return {
    report_type: 'balance_sheet',
    detected_format: 'xlsx',
    period: period || periods[0] || '',
    entity_name: entityName,
    data: { line_items: lineItems, periods, totals },
    metadata: { rows_parsed: rows.length, line_items_found: lineItems.length, confidence: 0.85 }
  };
}

// ---- Aging Parser (AR/AP) ----

function parseAging(rows, type) {
  const { entityName, period } = detectEntityAndPeriod(rows);
  
  // Find the bucket header row
  let headerIdx = -1;
  let buckets = [];
  
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const row = rows[i].map(c => cleanStr(c));
    const agingCols = row.filter(c => /current|1\s*-\s*30|31\s*-\s*60|61\s*-\s*90|91|over|120|\bdue\b|total/i.test(c));
    if (agingCols.length >= 2) {
      headerIdx = i;
      buckets = row.filter(c => c !== '');
      // Remove first col if it's a name label
      if (/name|customer|vendor/i.test(buckets[0])) buckets.shift();
      break;
    }
  }
  
  if (headerIdx === -1) { headerIdx = 0; buckets = ['Total']; }
  
  const entries = [];
  
  for (let i = headerIdx + 1; i < rows.length; i++) {
    if (isEmptyRow(rows[i])) continue;
    const name = cleanStr(rows[i][0]);
    if (!name) continue;
    
    const isTotal = /^total$/i.test(name);
    const values = rows[i].slice(1).map(parseNumber);
    
    entries.push({
      name,
      is_total: isTotal,
      buckets: Object.fromEntries(buckets.map((b, j) => [b, values[j] || 0]))
    });
  }
  
  return {
    report_type: type === 'ar_aging' ? 'ar_aging_summary' : 'ap_aging_summary',
    detected_format: 'xlsx',
    period: period || '',
    entity_name: entityName,
    data: {
      entries,
      bucket_labels: buckets,
      total: entries.find(e => e.is_total)?.buckets || {}
    },
    metadata: { rows_parsed: rows.length, entries_found: entries.length, confidence: 0.85 }
  };
}

// ---- General Ledger / Trial Balance ----

function parseGeneral(rows) {
  const { entityName, period } = detectEntityAndPeriod(rows);
  
  let headerIdx = -1;
  let headers = [];
  
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const row = rows[i].map(c => cleanStr(c).toLowerCase());
    if (row.some(c => /debit|credit|balance/i.test(c)) && row.some(c => /account/i.test(c))) {
      headerIdx = i;
      headers = rows[i].map(c => cleanStr(c));
      break;
    }
  }
  
  if (headerIdx === -1) { headerIdx = 0; headers = rows[0]?.map(c => cleanStr(c)) || []; }
  
  const accounts = [];
  
  for (let i = headerIdx + 1; i < rows.length; i++) {
    if (isEmptyRow(rows[i])) continue;
    const cells = rows[i].map(c => cleanStr(c));
    if (!cells[0]) continue;
    
    const entry = {};
    headers.forEach((h, j) => {
      const val = parseNumber(cells[j]);
      entry[h.toLowerCase().replace(/\s+/g, '_') || `col_${j}`] = val !== null ? val : cells[j];
    });
    
    accounts.push(entry);
  }
  
  return {
    report_type: 'general_ledger',
    detected_format: 'xlsx',
    period: period || '',
    entity_name: entityName,
    data: { accounts, headers },
    metadata: { rows_parsed: rows.length, accounts_found: accounts.length, confidence: 0.80 }
  };
}

// ---- Main entry ----

async function parseFile(buffer, format, fileName, reportTypeHint, stripPii) {
  let data;
  if (format === 'xlsx') data = readXlsx(buffer);
  else if (format === 'csv') data = readCsv(buffer);
  else if (format === 'pdf') data = await readPdf(buffer);
  else throw new Error(`Unsupported format: ${format}`);
  
  // Use first sheet
  const sheetName = data.sheetNames[0];
  const rows = data.sheets[sheetName];
  
  // Detect report type
  let reportType = reportTypeHint;
  if (!reportType) {
    const detection = detectReportType(buffer, format, fileName);
    reportType = detection.detected_type;
  }
  
  let result;
  switch (reportType) {
    case 'pnl':
    case 'profit_and_loss':
      result = parsePnL(rows);
      break;
    case 'balance_sheet':
      result = parseBalanceSheet(rows);
      break;
    case 'ar_aging':
      result = parseAging(rows, 'ar_aging');
      break;
    case 'ap_aging':
      result = parseAging(rows, 'ap_aging');
      break;
    case 'general':
    case 'trial_balance':
      result = parseGeneral(rows);
      break;
    default:
      // Try P&L as default, it's most common
      result = parsePnL(rows);
      result.report_type = reportType || 'unknown';
      result.metadata.confidence = Math.max(0.3, (result.metadata.confidence || 0.5) - 0.3);
  }
  
  result.detected_format = format;
  
  // Strip PII if requested
  if (stripPii && result.data) {
    result = stripPiiFromResult(result);
  }
  
  return result;
}

function stripPiiFromResult(result) {
  // For aging reports, anonymize names
  if (result.data.entries) {
    result.data.entries.forEach((entry, i) => {
      if (!entry.is_total) {
        entry.name = `Entity_${i + 1}`;
      }
    });
  }
  // Remove entity name
  result.entity_name = '[REDACTED]';
  return result;
}

module.exports = { parseFile };
