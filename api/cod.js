const {
  COD_SHEET,
  COD_HEADERS,
  getSheetsClient,
  setCors,
  normalizeWaybill,
  toNumber,
  getMyanmarTimestamp,
  ensureHeaders,
  getRoyalMap
} = require('../lib/sheets');

async function getSheetIdByName(sheets, spreadsheetId, title) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const sheet = meta.data.sheets.find((s) => s.properties.title === title);
  return sheet ? sheet.properties.sheetId : null;
}

module.exports = async function handler(req, res) {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();

  try {
    const { sheets, spreadsheetId } = getSheetsClient();
    await ensureHeaders(sheets, spreadsheetId, COD_SHEET, COD_HEADERS);

    // CREATE NEW COD RECORD
    if (req.method === 'POST') {
      const b = req.body || {};
      const waybill = String(b.waybill || '').trim().toUpperCase();
      const customerName = String(b.customerName || '').trim();
      const phone = String(b.phone || '').trim();
      const city = String(b.city || '').trim();
      const productName = String(b.productName || '').trim();
      const ml = String(b.ml || '').trim();
      const qty = toNumber(b.qty) || 1;
      const itemPrice = toNumber(b.itemPrice);
      const deliveryCharges = toNumber(b.deliveryCharges);
      const totalAmount = itemPrice + deliveryCharges;
      const paidAmount = toNumber(b.paidAmount);
      const unpaidAmount = totalAmount - paidAmount;
      const hasVoucher = Boolean(b.hasVoucher);
      const voucherPhoto = hasVoucher ? String(b.voucherPhoto || '').trim() : '';
      const notes = String(b.notes || '').trim();

      if (!waybill || !customerName || !productName) {
        return res.status(400).json({
          success: false,
          error: 'Waybill, Customer Name နှင့် Product Name တို့ကို မဖြစ်မနေ ဖြည့်ပေးပါ။'
        });
      }

      // Check existing COD rows for duplicate waybill & generate ID
      const existingRes = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: `${COD_SHEET}!A:C`
      });
      const existingRows = existingRes.data.values || [];
      const wbNorm = normalizeWaybill(waybill);
      const isDuplicate = existingRows.slice(1).some((r) => normalizeWaybill(r[2]) === wbNorm);
      if (isDuplicate) {
        return res.status(409).json({
          success: false,
          error: `Waybill (${waybill}) သည် COD စာရင်းထဲတွင် ရှိပြီးသားဖြစ်နေပါသည်။`
        });
      }

      const timestamp = getMyanmarTimestamp();
      const dateCode = timestamp.slice(0, 10).replace(/-/g, '');
      const seq = String(existingRows.length).padStart(4, '0');
      const newId = `COD-${dateCode}-${seq}`;

      // Immediately check if Waybill already exists in Royal Sheet3
      const { map: royalMap } = await getRoyalMap(sheets, spreadsheetId);
      const royalMatch = royalMap.get(wbNorm);
      const status = royalMatch ? 'Delivered' : 'In Transit';
      const royalPaid = royalMatch ? royalMatch.paidAmount : '';
      const royalPaidDate = royalMatch ? royalMatch.paidDate : '';

      const rowValues = [
        newId,
        timestamp,
        waybill,
        customerName,
        phone,
        city,
        productName,
        ml,
        qty,
        itemPrice,
        deliveryCharges,
        totalAmount,
        paidAmount,
        unpaidAmount,
        hasVoucher ? 'Yes' : 'No',
        voucherPhoto,
        status,
        royalPaid,
        royalPaidDate,
        notes
      ];

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${COD_SHEET}!A:T`,
        valueInputOption: 'USER_ENTERED',
        insertDataOption: 'INSERT_ROWS',
        requestBody: { values: [rowValues] }
      });

      return res.status(200).json({
        success: true,
        message: 'COD အချက်အလက် သိမ်းဆည်းပြီးပါပြီ။',
        id: newId,
        status
      });
    }

    // UPDATE EXISTING COD RECORD
    if (req.method === 'PUT') {
      const b = req.body || {};
      const targetId = String(b.id || '').trim();
      if (!targetId) {
        return res.status(400).json({ success: false, error: 'Record ID လိုအပ်ပါသည်။' });
      }

      const existingRes = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: `${COD_SHEET}!A:T`
      });
      const rows = existingRes.data.values || [];
      let rowIndex = -1;
      let existingRow = null;

      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === targetId) {
          rowIndex = i + 1;
          existingRow = rows[i];
          break;
        }
      }

      if (rowIndex === -1) {
        return res.status(404).json({ success: false, error: 'ပြင်ဆင်မည့် COD Record ကို ရှာမတွေ့ပါ။' });
      }

      const waybill = String(b.waybill || '').trim().toUpperCase();
      const itemPrice = toNumber(b.itemPrice);
      const deliveryCharges = toNumber(b.deliveryCharges);
      const totalAmount = itemPrice + deliveryCharges;
      const paidAmount = toNumber(b.paidAmount);
      const unpaidAmount = totalAmount - paidAmount;
      const hasVoucher = Boolean(b.hasVoucher);
      const voucherPhoto = hasVoucher ? String(b.voucherPhoto || '').trim() : '';

      const { map: royalMap } = await getRoyalMap(sheets, spreadsheetId);
      const royalMatch = royalMap.get(normalizeWaybill(waybill));
      const status = royalMatch ? 'Delivered' : 'In Transit';

      const updatedRow = [
        targetId,
        existingRow[1] || getMyanmarTimestamp(),
        waybill,
        String(b.customerName || '').trim(),
        String(b.phone || '').trim(),
        String(b.city || '').trim(),
        String(b.productName || '').trim(),
        String(b.ml || '').trim(),
        toNumber(b.qty) || 1,
        itemPrice,
        deliveryCharges,
        totalAmount,
        paidAmount,
        unpaidAmount,
        hasVoucher ? 'Yes' : 'No',
        voucherPhoto,
        status,
        royalMatch ? royalMatch.paidAmount : '',
        royalMatch ? royalMatch.paidDate : '',
        String(b.notes || '').trim()
      ];

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${COD_SHEET}!A${rowIndex}:T${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: [updatedRow] }
      });

      return res.status(200).json({
        success: true,
        message: 'COD အချက်အလက် ပြင်ဆင်ပြီးပါပြီ။',
        status
      });
    }

    // DELETE COD RECORD
    if (req.method === 'DELETE') {
      const targetId = String((req.query && req.query.id) || (req.body && req.body.id) || '').trim();
      if (!targetId) {
        return res.status(400).json({ success: false, error: 'Record ID လိုအပ်ပါသည်။' });
      }

      const existingRes = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range: `${COD_SHEET}!A:A`
      });
      const rows = existingRes.data.values || [];
      let zeroBasedRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === targetId) {
          zeroBasedRow = i;
          break;
        }
      }

      if (zeroBasedRow === -1) {
        return res.status(404).json({ success: false, error: 'ဖျက်မည့် Record ကို ရှာမတွေ့ပါ။' });
      }

      const sheetId = await getSheetIdByName(sheets, spreadsheetId, COD_SHEET);
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [
            {
              deleteDimension: {
                range: {
                  sheetId,
                  dimension: 'ROWS',
                  startIndex: zeroBasedRow,
                  endIndex: zeroBasedRow + 1
                }
              }
            }
          ]
        }
      });

      return res.status(200).json({ success: true, message: 'Record ကို ဖျက်ပြီးပါပြီ။' });
    }

    return res.status(405).json({ error: 'Method not allowed' });
  } catch (err) {
    console.error('COD API error:', err);
    return res.status(500).json({ success: false, error: err.message });
  }
};
