const {
  COD_SHEET,
  PRODUCT_SHEET,
  COD_HEADERS,
  getSheetsClient,
  setCors,
  normalizeWaybill,
  toNumber,
  ensureHeaders,
  getRoyalMap
} = require('../lib/sheets');

module.exports = async function handler(req, res) {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'GET') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { sheets, spreadsheetId } = getSheetsClient();
    await ensureHeaders(sheets, spreadsheetId, COD_SHEET, COD_HEADERS);

    const [codRes, royalData, prodRes] = await Promise.all([
      sheets.spreadsheets.values.get({ spreadsheetId, range: `${COD_SHEET}!A:T` }),
      getRoyalMap(sheets, spreadsheetId),
      sheets.spreadsheets.values.get({ spreadsheetId, range: `${PRODUCT_SHEET}!A:L` })
    ]);

    const codRows = codRes.data.values || [];
    const royalMap = royalData.map;
    const records = [];

    for (let i = 1; i < codRows.length; i++) {
      const r = codRows[i] || [];
      if (!r[0] && !r[2] && !r[3]) continue;

      const wbNorm = normalizeWaybill(r[2]);
      const royalMatch = wbNorm ? royalMap.get(wbNorm) || null : null;

      const itemPrice = toNumber(r[9]);
      const deliveryCharges = toNumber(r[10]);
      const totalAmount = r[11] !== undefined && r[11] !== '' ? toNumber(r[11]) : itemPrice + deliveryCharges;
      const paidAmount = toNumber(r[12]);
      const unpaidAmount = r[13] !== undefined && r[13] !== '' ? toNumber(r[13]) : totalAmount - paidAmount;

      const isDelivered = Boolean(royalMatch);

      records.push({
        rowNumber: i + 1,
        id: r[0] || `ROW-${i + 1}`,
        date: r[1] || '',
        waybill: String(r[2] || '').trim(),
        customerName: r[3] || '',
        phone: r[4] || '',
        city: r[5] || '',
        productName: r[6] || '',
        ml: r[7] || '',
        qty: toNumber(r[8]) || 1,
        itemPrice,
        deliveryCharges,
        totalAmount,
        paidAmount,
        unpaidAmount,
        hasVoucher: String(r[14] || '').toLowerCase() === 'yes' || Boolean(r[15]),
        voucherPhoto: r[15] || '',
        status: isDelivered ? 'Delivered' : 'In Transit',
        notes: r[19] || '',
        royal: royalMatch
          ? {
              outboundDate: royalMatch.outboundDate,
              toCity: royalMatch.toCity,
              receiverName: royalMatch.receiverName,
              weight: royalMatch.weight,
              codAmount: royalMatch.codAmount,
              deliveryCharge: royalMatch.deliveryCharge,
              codCharges: royalMatch.codCharges,
              paidAmount: royalMatch.paidAmount,
              paidDate: royalMatch.paidDate,
              serviceType: royalMatch.serviceType
            }
          : null
      });
    }

    // Reverse chronological order (newest first)
    records.reverse();

    // Parse Sheet1 products for autocomplete & auto-pricing
    const prodRows = prodRes.data.values || [];
    const products = [];
    for (let i = 1; i < prodRows.length; i++) {
      const p = prodRows[i] || [];
      const name = String(p[1] || p[0] || '').trim();
      const status = String(p[11] || 'Active').trim().toLowerCase();
      if (!name || status === 'inactive') continue;
      products.push({
        name,
        prices: {
          '3ml': toNumber(p[3]),
          '5ml': toNumber(p[4]),
          '10ml': toNumber(p[5]),
          '30ml': toNumber(p[6]),
          '100ml': toNumber(p[7])
        }
      });
    }

    // Summary stats
    const totalCount = records.length;
    const deliveredRecords = records.filter((x) => x.status === 'Delivered');
    const pendingRecords = records.filter((x) => x.status !== 'Delivered');

    const summary = {
      totalCount,
      deliveredCount: deliveredRecords.length,
      pendingCount: pendingRecords.length,
      royalTotalSheetRows: royalData.totalRoyalRows,
      totalItemValue: records.reduce((s, x) => s + x.itemPrice, 0),
      totalDeliveryCharges: records.reduce((s, x) => s + x.deliveryCharges, 0),
      totalOrderValue: records.reduce((s, x) => s + x.totalAmount, 0),
      totalCustomerPaid: records.reduce((s, x) => s + x.paidAmount, 0),
      totalUnpaidCOD: records.reduce((s, x) => s + x.unpaidAmount, 0),
      deliveredUnpaidCOD: deliveredRecords.reduce((s, x) => s + x.unpaidAmount, 0),
      pendingUnpaidCOD: pendingRecords.reduce((s, x) => s + x.unpaidAmount, 0),
      royalMatchedCodAmount: deliveredRecords.reduce((s, x) => s + (x.royal ? x.royal.codAmount : 0), 0),
      royalMatchedNetPaid: deliveredRecords.reduce((s, x) => s + (x.royal ? x.royal.paidAmount : 0), 0),
      royalMatchedFees: deliveredRecords.reduce(
        (s, x) => s + (x.royal ? x.royal.deliveryCharge + x.royal.codCharges : 0),
        0
      )
    };

    return res.status(200).json({
      success: true,
      summary,
      records,
      products
    });
  } catch (err) {
    console.error('Dashboard error:', err);
    return res.status(500).json({ success: false, error: err.message });
  }
};
