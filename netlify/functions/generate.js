const XLSX = require('./xlsx.full.min.js');

exports.handler = async (event) => {
  try {
    const p = event.queryStringParameters || {};
    const sites = (p.sites || '').split('|').map(s => s.trim()).filter(Boolean);
    if (!sites.length) return { statusCode: 400, body: 'No sites provided' };

    const desc        = p.desc        || 'sector outage';
    const startStr    = p.start       || '';
    const endStr      = p.end         || '';
    const visitorName = p.name        || 'Imonhiosen Ejesei Christopher';
    const contact     = p.contact     || '08032191512';
    const email       = p.email       || 'christopher.ei@allstreamenergy.ng';
    const actClass    = p.actclass    || 'alarm clearing';
    const svcAffect   = p.svcaffect  || 'no';
    const downStart   = p.downstart   || 'NA';
    const downEnd     = p.downend     || 'NA';
    const affTech     = p.afftech     || 'NILL';

    const header = [
      'Site ID','Visitor Name','Visitor Contact Number','Visitor Email',
      'ACRTIVITY CLASSIFICATION','ACTIVITIES DESCRIPTION',
      'Activity Start Date & Time','Activity End Date & Time',
      'Service Affecting','Down Time Start Date & Time',
      'Down Time Start End Date & Time','Affected Technologies'
    ];

    const rows = sites.map(site => [
      site, visitorName, contact, email, actClass, desc,
      startStr, endStr, svcAffect, downStart, downEnd, affTech
    ]);

    const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
    ws['!cols'] = [
      {wch:10},{wch:28},{wch:18},{wch:32},{wch:20},{wch:20},
      {wch:20},{wch:20},{wch:14},{wch:18},{wch:22},{wch:18}
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');

    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const fname = sites.length === 1
      ? sites[0] + '.xlsx'
      : 'AccessRef_' + sites[0] + '_+' + (sites.length - 1) + 'more.xlsx';

    return {
      statusCode: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${fname}"`,
        'Access-Control-Allow-Origin': '*',
      },
      body: buf,
      isBase64Encoded: true,
    };
  } catch (err) {
    return { statusCode: 500, body: 'Error: ' + err.message };
  }
};
    
