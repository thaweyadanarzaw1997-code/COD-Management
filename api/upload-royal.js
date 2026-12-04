const {
  COD_SHEET,
  ROYAL_SHEET,
  ROYAL_HEADERS,
  COD_HEADERS,
  getSheetsClient,
  setCors,
  normalizeWaybill,
  ensureHeaders,
  getRoyalMap
} = require('../lib/sheets');

module.exports = async function handler(req, res) {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { rows } = req.body || {};
    if (!Array.isArray(rows) || rows.length === 0) {
      return res.status(400).json({ success: false, error: 'Excel data များ မပါဝင်ပါ။' });
    }

    const { sheets, spreadsheetId } = getSheetsClient();
    await ensureHeaders(sheets, spreadsheetId, ROYAL_SHEET, ROYAL_HEADERS);
    await ensureHeaders(sheets, spreadsheetId, COD_SHEET, COD_HEADERS);

    // 1. Read current Sheet3
    const royalData = await getRoyalMap(sheets, spreadsheetId);
    const existingMap = royalData.map;

    const batchUpdates = [];
    const newRowsToAppend = [];
    let updatedCount = 0;
    let addedCount = 0;

    // Deduplicate incoming rows by Waybill (keep latest occurrence)
    const incomingMap = new Map();
    for (const item of rows) {
      const wbNorm = normalizeWaybill(item.waybill);
      if (!wbNorm) continue;
      incomingMap.set(wbNorm, item);
    }

    for (const [wbNorm, item] of incomingMap.entries()) {
      const formattedRow = [
        item.type || 'Payable',
        item.outboundDate || '',
        item.cusReference || '',
        item.customer || '',
        String(item.waybill || '').trim(),
        item.fromCity || '',
        item.toCity || '',
        item.receiverName || '',
        item.weight !== '' && item.weight !== null && item.weight !== undefined ? item.weight : '',
        item.codAmount !== '' && item.codAmount !== null && item.codAmount !== undefined ? item.codAmount : '',
        item.deliveryCharge !== '' && item.deliveryCharge !== null && item.deliveryCharge !== undefined ? item.deliveryCharge : '',
        item.codCharges !== '' && item.codCharges !== null && item.codCharges !== undefined ? item.codCharges : '',
        item.paidAmount !== '' && item.paidAmount !== null && item.paidAmount !== undefined ? item.paidAmount : '',
        item.paidDate || '',
        item.serviceType || ''
      ];

      if (existingMap.has(wbNorm)) {
        const rowIndex = existingMap.get(wbNorm).rowIndex;
        batchUpdates.push({
          range: `${ROYAL_SHEET}!A${rowIndex}:O${rowIndex}`,
          values: [formattedRow]
        });
        updatedCount++;
      } else {
        newRowsToAppend.push(formattedRow);
        addedCount++;
      }
    }

    // 2. Apply updates & appends to Sheet3
    if (batchUpdates.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId,
        requestBody: {
          valueInputOption: 'USER_ENTERED',
          data: batchUpdates
        }
      });
    }

    if (newRowsToAppend.length > 0) {
      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${ROYAL_SHEET}!A:O`,
        valueInputOption: 'USER_ENTERED',
        insertDataOption: 'INSERT_ROWS',
        requestBody: { values: newRowsToAppend }
      });
    }

    // 3. Re-read Sheet3 & Sync COD Sheet statuses (Columns Q, R, S)
    const updatedRoyal = await getRoyalMap(sheets, spreadsheetId);
    const codRes = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range: `${COD_SHEET}!A:S`
    });
    const codRows = codRes.data.values || [];
    const codStatusUpdates = [];
    let newlyMatchedCount = 0;

    for (let i = 1; i < codRows.length; i++) {
      const r = codRows[i] || [];
      const wbNorm = normalizeWaybill(r[2]);
      if (!wbNorm) continue;

      const match = updatedRoyal.map.get(wbNorm);
      const currentStatus = String(r[16] || '').trim();
      const newStatus = match ? 'Delivered' : 'In Transit';
      const newRoyalPaid = match ? match.paidAmount : '';
      const newRoyalDate = match ? match.paidDate : '';

      if (match && currentStatus !== 'Delivered') {
        newlyMatchedCount++;
      }

      if (
        currentStatus !== newStatus ||
        String(r[17] || '') !== String(newRoyalPaid) ||
        String(r[18] || '') !== String(newRoyalDate)
      ) {
        codStatusUpdates.push({
          range: `${COD_SHEET}!Q${i + 1}:S${i + 1}`,
          values: [[newStatus, newRoyalPaid, newRoyalDate]]
        });
      }
    }

    if (codStatusUpdates.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId,
        requestBody: {
          valueInputOption: 'USER_ENTERED',
          data: codStatusUpdates
        }
      });
    }

    return res.status(200).json({
      success: true,
      addedCount,
      updatedCount,
      newlyMatchedCount,
      totalProcessed: incomingMap.size
    });
  } catch (err) {
    console.error('Upload Royal error:', err);
    return res.status(500).json({ success: false, error: err.message });
  }
};
