const ExcelJS = require('exceljs');

exports.handler = async function(event, context) {
  try {
    const body = event.body ? JSON.parse(event.body) : {};
    const entries = Array.isArray(body.entries) ? body.entries : [];
    const filters = body.filters || {};

    const wb = new ExcelJS.Workbook();

    const wsHist = wb.addWorksheet('History');
    wsHist.columns = [
      { header: 'ID', key: 'id', width: 8 },
      { header: 'DATE', key: 'date', width: 12 },
      { header: 'DESIGNATION', key: 'name', width: 40 },
      { header: 'PU', key: 'pu', width: 12 },
      { header: 'LOCATION', key: 'location', width: 18 },
      { header: 'QTE', key: 'qte', width: 8 },
      { header: 'MONTANT', key: 'montant', width: 14 },
      { header: 'NOTE', key: 'note', width: 30 }
    ];
    wsHist.getRow(1).font = { bold: true };

    entries.forEach(e => {
      wsHist.addRow({
        id: e.id,
        date: e.date,
        name: e.name,
        pu: e.pu,
        location: e.location,
        qte: e.qte,
        montant: (Number(e.qte)||0)*(Number(e.pu)||0),
        note: e.note||''
      });
    });

    const wsDay = wb.addWorksheet('DailyDetails');
    wsDay.columns = wsHist.columns;
    wsDay.getRow(1).font = { bold: true };
    entries.forEach(e => {
      wsDay.addRow({
        id: e.id,
        date: e.date,
        name: e.name,
        pu: e.pu,
        location: e.location,
        qte: e.qte,
        montant: (Number(e.qte)||0)*(Number(e.pu)||0),
        note: e.note||''
      });
    });

    const wsRec = wb.addWorksheet('Recap');
    wsRec.addRow(['Du', filters.from||'']);
    wsRec.addRow(['Au', filters.to||'']);
    wsRec.addRow([]);
    wsRec.addRow(['Emplacement', 'Qte Totale', 'Montant Total']);
    wsRec.getRow(4).font = { bold: true };
    const recap = {};
    function inRange(d, from, to) {
      if(!d) return false;
      const dd = new Date(d);
      if(from && new Date(from) > dd) return false;
      if(to && new Date(to) < dd) return false;
      return true;
    }
    entries.forEach(e => {
      if(!inRange(e.date, filters.from, filters.to)) return;
      if(filters.search && !( (e.name + ' ' + (e.note||'')).toLowerCase().includes(String(filters.search).toLowerCase()) )) return;
      const loc = e.location || 'UNKNOWN';
      if(!recap[loc]) recap[loc] = { qte:0, montant:0 };
      recap[loc].qte += Number(e.qte||0);
      recap[loc].montant += Number(e.qte||0)*Number(e.pu||0);
    });
    Object.keys(recap).forEach(loc => {
      wsRec.addRow([loc, recap[loc].qte, recap[loc].montant]);
    });
    wsRec.addRow([]);
    wsRec.addRow(['TOTAL', { formula: `SUM(B5:B${4 + Object.keys(recap).length})` }, { formula: `SUM(C5:C${4 + Object.keys(recap).length})` }]);

    const buf = await wb.xlsx.writeBuffer();

    return {
      statusCode: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="dispatch_export.xlsx"',
        'Access-Control-Allow-Origin': '*'
      },
      isBase64Encoded: true,
      body: Buffer.from(buf).toString('base64')
    };
  } catch (err) {
    console.error('Function error', err);
    return { statusCode: 500, headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify({ error: err.message }) };
  }
};
