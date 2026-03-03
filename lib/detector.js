const XLSX = require('xlsx');
const { parse: csvParse } = require('csv-parse/sync');

// Keywords that identify report types
const REPORT_SIGNATURES = {
  pnl: {
    keywords: ['profit and loss', 'profit & loss', 'income statement', 'p&l', 'net income', 'net loss',
               'total revenue', 'total income', 'cost of goods sold', 'cogs', 'gross profit',
               'total expenses', 'operating income', 'other income', 'other expense'],
    weight: 1
  },
  balance_sheet: {
    keywords: ['balance sheet', 'total assets', 'total liabilities', 'total equity',
               'stockholders equity', "shareholders' equity", 'current assets', 'current liabilities',
               'fixed assets', 'long-term liabilities', 'retained earnings', 'accounts receivable',
               'accounts payable', 'total liabilities and equity'],
    weight: 1
  },
  ar_aging: {
    keywords: ['a/r aging', 'ar aging', 'accounts receivable aging', 'receivable aging',
               'current', '1 - 30', '31 - 60', '61 - 90', '91 and over', '1-30', '31-60', '61-90',
               'over 90', '120+', 'past due', 'aging summary'],
    weight: 1
  },
  ap_aging: {
    keywords: ['a/p aging', 'ap aging', 'accounts payable aging', 'payable aging',
               'vendor', 'bills', 'vendor balance'],
    weight: 1
  },
  general: {
    keywords: ['general ledger', 'trial balance', 'debit', 'credit', 'beginning balance',
               'ending balance', 'journal', 'account no', 'account number', 'gl detail'],
    weight: 1
  }
};

function extractText(buffer, format) {
  let rows = [];
  try {
    if (format === 'xlsx') {
      const wb = XLSX.read(buffer, { type: 'buffer' });
      for (const name of wb.SheetNames) {
        const data = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
        rows.push(...data);
      }
    } else if (format === 'csv') {
      const text = buffer.toString('utf-8');
      rows = csvParse(text, { relax_column_count: true, skip_empty_lines: false });
    } else {
      // PDF - just use raw text
      return buffer.toString('utf-8', 0, Math.min(buffer.length, 10000)).toLowerCase();
    }
  } catch (e) {
    return buffer.toString('utf-8', 0, Math.min(buffer.length, 10000)).toLowerCase();
  }
  
  // Flatten to searchable text
  return rows.slice(0, 100).map(r => 
    (Array.isArray(r) ? r : Object.values(r)).join(' ')
  ).join('\n').toLowerCase();
}

function detectReportType(buffer, format, fileName = '') {
  const text = extractText(buffer, format);
  const fileNameLower = (fileName || '').toLowerCase();
  
  const scores = {};
  let bestType = 'unknown';
  let bestScore = 0;

  for (const [type, sig] of Object.entries(REPORT_SIGNATURES)) {
    let score = 0;
    let matches = [];
    for (const kw of sig.keywords) {
      if (text.includes(kw)) {
        score += sig.weight;
        matches.push(kw);
      }
      if (fileNameLower.includes(kw.replace(/[^a-z0-9]/g, ''))) {
        score += 0.5;
      }
    }
    scores[type] = { score, matches };
    if (score > bestScore) {
      bestScore = score;
      bestType = type;
    }
  }

  // Check filename hints
  if (fileNameLower.includes('p&l') || fileNameLower.includes('pnl') || fileNameLower.includes('profit')) {
    scores.pnl = scores.pnl || { score: 0, matches: [] };
    scores.pnl.score += 2;
    if (scores.pnl.score > bestScore) { bestScore = scores.pnl.score; bestType = 'pnl'; }
  }
  if (fileNameLower.includes('balance')) {
    scores.balance_sheet = scores.balance_sheet || { score: 0, matches: [] };
    scores.balance_sheet.score += 2;
    if (scores.balance_sheet.score > bestScore) { bestScore = scores.balance_sheet.score; bestType = 'balance_sheet'; }
  }
  if (fileNameLower.includes('aging') && fileNameLower.includes('receiv')) {
    bestType = 'ar_aging'; bestScore = Math.max(bestScore, 5);
  }
  if (fileNameLower.includes('aging') && fileNameLower.includes('payab')) {
    bestType = 'ap_aging'; bestScore = Math.max(bestScore, 5);
  }

  const confidence = bestScore === 0 ? 0 : Math.min(bestScore / 5, 0.99);

  return {
    detected_type: bestType,
    confidence: Math.round(confidence * 100) / 100,
    scores,
    detected_format: format
  };
}

module.exports = { detectReportType, extractText, REPORT_SIGNATURES };
