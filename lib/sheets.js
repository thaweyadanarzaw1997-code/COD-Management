const { google } = require('googleapis');

const COD_SHEET = 'COD';
const ROYAL_SHEET = 'Sheet3';
const PRODUCT_SHEET = 'Sheet1';

const COD_HEADERS = [
  'ID',
  'Date',
  'Waybill',
  'Customer Name',
  'Phone',
  'City',
  'Product Name',
  'ml',
  'Qty',
  'Item Price',
  'Delivery Charges',
  'Total Amount',
  'Paid Amount',
  'Unpaid Amount',
  'Has Voucher',
  'Voucher Photo',
  'Status',
  'Royal Paid Amount',
  'Royal Paid Date',
  'Notes'
];

const ROYAL_HEADERS = [
  'Type',
  'Outbound Date',
  'CusReference',
  'Customer',
  'Waybill',
  'From City',
  'To City',
  'Receiver Name',
  'Weight',
  'COD Amount',
  'Delivery Charge',
  'COD Charges',
  'Paid Amount',
  'Paid Date',
  'Service Type'
];

function getSheetsClient() {
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  const rawKey = process.env.GOOGLE_PRIVATE_KEY;
  const spreadsheetId = process.env.GOOGLE_SHEET_ID;

  if (!email || !rawKey || !spreadsheetId) {
    throw new Error('Missing Google Service Account environment variables.');
  }

  const privateKey = rawKey.replace(/\\n/g, '\n');

  const auth = new google.auth.JWT({
    email,
    key: privateKey,
    scopes: ['https://www.googleapis.com/auth/spreadsheets']
  });

  const sheets = google.sheets({ version: 'v4', auth });
  return { sheets, spreadsheetId };
}

function setCors(res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,PUT,DELETE,OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');
}

function normalizeWaybill(wb) {
  return String(wb || '').trim().toUpperCase().replace(/\s+/g, '');
}

function toNumber(val) {
  if (val === null || val === undefined || val === '') return 0;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function getMyanmarTimestamp() {
  const now = new Date();
  const mmTime = new Date(now.getTime() + 6.5 * 60 * 60 * 1000);
  return mmTime.toISOString().replace('T', ' ').slice(0, 16);
}

async function ensureHeaders(sheets, spreadsheetId, sheetName, expectedHeaders) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${sheetName}!A1:Z1`
  });
  const firstRow = res.data.values && res.data.values[0];
  if (!firstRow || firstRow.length === 0 || !firstRow[0]) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [expectedHeaders] }
    });
  }
}

async function getRoyalMap(sheets, spreadsheetId) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${ROYAL_SHEET}!A:O`
  });
  const rows = res.data.values || [];
  const map = new Map();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const wb = normalizeWaybill(r[4]);
    if (!wb) continue;

    map.set(wb, {
      rowIndex: i + 1,
      type: r[0] || '',
      outboundDate: r[1] || '',
      cusReference: r[2] || '',
      customer: r[3] || '',
      waybill: String(r[4] || '').trim(),
      fromCity: r[5] || '',
      toCity: r[6] || '',
      receiverName: r[7] || '',
      weight: toNumber(r[8]),
      codAmount: toNumber(r[9]),
      deliveryCharge: toNumber(r[10]),
      codCharges: toNumber(r[11]),
      paidAmount: toNumber(r[12]),
      paidDate: r[13] || '',
      serviceType: r[14] || ''
    });
  }
  return { map, totalRoyalRows: Math.max(0, rows.length - 1), rawRows: rows };
}

module.exports = {
  COD_SHEET,
  ROYAL_SHEET,
  PRODUCT_SHEET,
  COD_HEADERS,
  ROYAL_HEADERS,
  getSheetsClient,
  setCors,
  normalizeWaybill,
  toNumber,
  getMyanmarTimestamp,
  ensureHeaders,
  getRoyalMap
};
