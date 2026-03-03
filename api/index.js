const express = require('express');
const Busboy = require('busboy');
const rateLimit = require('express-rate-limit');
const { parseFile } = require('../lib/parser');
const { detectReportType } = require('../lib/detector');

const app = express();

// Rate limiting
const limiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 100,
  message: { error: 'Too many requests, please try again later.' }
});
app.use(limiter);

// Max file size (4MB for Vercel)
const MAX_FILE_SIZE = 4 * 1024 * 1024;

// Health check
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', version: '1.0.0', timestamp: new Date().toISOString() });
});
app.get('/health', (req, res) => {
  res.json({ status: 'ok', version: '1.0.0', timestamp: new Date().toISOString() });
});

// Supported formats
app.get('/api/supported-formats', (req, res) => {
  res.json({
    supported_formats: ['csv', 'xlsx', 'xls', 'pdf'],
    supported_report_types: [
      { id: 'pnl', name: 'Profit & Loss', description: 'Income statement with revenue, expenses, net income' },
      { id: 'balance_sheet', name: 'Balance Sheet', description: 'Assets, liabilities, equity snapshot' },
      { id: 'ar_aging', name: 'AR Aging Summary', description: 'Accounts receivable aging buckets by customer' },
      { id: 'ap_aging', name: 'AP Aging Summary', description: 'Accounts payable aging buckets by vendor' },
      { id: 'general', name: 'General Ledger / Trial Balance', description: 'Account-level debit/credit detail' }
    ]
  });
});
app.get('/supported-formats', (req, res) => {
  res.redirect('/api/supported-formats');
});

// Parse uploaded file
function handleUpload(req, res, detectOnly = false) {
  const contentType = req.headers['content-type'] || '';
  if (!contentType.includes('multipart/form-data')) {
    return res.status(400).json({ error: 'Content-Type must be multipart/form-data' });
  }

  let fileBuffer = null;
  let fileName = '';
  let fileSize = 0;
  let reportTypeHint = '';
  let stripPii = false;

  const busboy = Busboy({ headers: req.headers, limits: { fileSize: MAX_FILE_SIZE } });
  
  busboy.on('file', (fieldname, file, info) => {
    if (fieldname === 'file') {
      fileName = info.filename || '';
      const chunks = [];
      file.on('data', (chunk) => {
        fileSize += chunk.length;
        if (fileSize > MAX_FILE_SIZE) {
          file.destroy();
          return res.status(413).json({ 
            error: 'File too large', 
            message: `Maximum file size is 4MB. Your file is ${(fileSize / 1024 / 1024).toFixed(1)}MB. Consider splitting the report or using a smaller date range.`
          });
        }
        chunks.push(chunk);
      });
      file.on('end', () => {
        fileBuffer = Buffer.concat(chunks);
      });
    }
  });

  busboy.on('field', (name, val) => {
    if (name === 'report_type') reportTypeHint = val;
    if (name === 'strip_pii') stripPii = val === 'true' || val === '1';
  });

  busboy.on('finish', async () => {
    if (!fileBuffer) {
      return res.status(400).json({ error: 'No file uploaded. Send a file in the "file" field.' });
    }

    try {
      const ext = fileName.split('.').pop().toLowerCase();
      const format = ['xlsx', 'xls'].includes(ext) ? 'xlsx' : ext === 'pdf' ? 'pdf' : 'csv';

      if (detectOnly) {
        const detection = detectReportType(fileBuffer, format, fileName);
        return res.json(detection);
      }

      const result = await parseFile(fileBuffer, format, fileName, reportTypeHint, stripPii);
      res.json(result);
    } catch (err) {
      console.error('Parse error:', err);
      res.status(422).json({ error: 'Failed to parse file', message: err.message });
    }
  });

  busboy.on('error', (err) => {
    console.error('Upload error:', err);
    res.status(500).json({ error: 'Upload failed', message: err.message });
  });

  req.pipe(busboy);
}

app.post('/api/parse', (req, res) => handleUpload(req, res, false));
app.post('/parse', (req, res) => handleUpload(req, res, false));
app.post('/api/detect', (req, res) => handleUpload(req, res, true));
app.post('/detect', (req, res) => handleUpload(req, res, true));

// Error handler
app.use((err, req, res, next) => {
  console.error(err);
  res.status(500).json({ error: 'Internal server error' });
});

module.exports = app;
