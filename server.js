const express = require('express');
const ExcelJS = require('exceljs');
const { requireLicense } = require('./license');

const app = express();
app.use(express.static('.'));

app.get('/ping', function(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Expose-Headers', 'X-Features');
  res.setHeader('X-Features', 'sar,license');
  res.send('ok');
});

app.get('/generate', requireLicense, async function(req, res) {
  try {
    const p = req.query;
    const sites = (p.sites || '').split('|').map(function(s) { return s.trim(); }).filter(Boolean);
    if (!sites.length) return res.status(400).send('No sites provided');

    const desc        = p.desc      || 'sector outage';
    const startStr    = p.start     || '';
    const endStr      = p.end       || '';
    const visitorName = p.name      || '';
    const contact     = p.contact   || '';
    const email       = p.email     || '';
    const company     = p.company   || '';
    const actClass    = p.actclass  || '';
    const svcAffect   = p.svcaffect || 'no';
    const downStart   = p.downstart || 'NA';
    const downEnd     = p.downend   || 'NA';
    const affTech     = p.afftech   || 'NILL';

    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet('Sheet1');

    ws.columns = [
      { header: 'Site ID',                         key: 'site',      width: 12 },
      { header: 'Visitor Name',                    key: 'vname',     width: 28 },
      { header: 'Visitor Contact Number',          key: 'contact',   width: 22 },
      { header: 'Visitor Email',                   key: 'email',     width: 36 },
      { header: 'Company',                         key: 'company',   width: 24 },
      { header: 'Activity Start Date & Time',      key: 'start',     width: 24 },
      { header: 'Activity End Date & Time',        key: 'end',       width: 24 },
      { header: 'Service Affecting',               key: 'svc',       width: 18 },
      { header: 'Down Time Start Date & Time',     key: 'downstart', width: 26 },
      { header: 'Down Time Start End Date & Time', key: 'downend',   width: 28 },
      { header: 'Affected Technologies',           key: 'afftech',   width: 22 },
      { header: 'ACRTIVITY CLASSIFICATION',        key: 'actclass',  width: 24 },
      { header: 'ACTIVITIES DESCRIPTION',          key: 'desc',      width: 24 }
    ];

    var headerRow = ws.getRow(1);
    headerRow.eachCell(function(cell) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00B050' } };
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = {
        top:    { style: 'thin', color: { argb: 'FF007A3D' } },
        bottom: { style: 'thin', color: { argb: 'FF007A3D' } },
        left:   { style: 'thin', color: { argb: 'FF007A3D' } },
        right:  { style: 'thin', color: { argb: 'FF007A3D' } }
      };
    });
    headerRow.height = 36;

    sites.forEach(function(site, i) {
      var row = ws.addRow({
        site: site,
        vname: visitorName,
        contact: contact,
        email: email,
        company: company,
        start: startStr,
        end: endStr,
        svc: svcAffect,
        downstart: downStart,
        downend: downEnd,
        afftech: affTech,
        actclass: actClass,
        desc: desc
      });
      var rowBg = (i % 2 === 0) ? 'FFF2F2F2' : 'FFFFFFFF';
      row.eachCell(function(cell) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBg } };
        cell.alignment = { vertical: 'middle', wrapText: false };
        cell.border = {
          top:    { style: 'hair', color: { argb: 'FFCCCCCC' } },
          bottom: { style: 'hair', color: { argb: 'FFCCCCCC' } },
          left:   { style: 'hair', color: { argb: 'FFCCCCCC' } },
          right:  { style: 'hair', color: { argb: 'FFCCCCCC' } }
        };
      });
      row.height = 20;
    });

    ws.views = [{ state: 'frozen', ySplit: 1 }];

    var fname = sites.length === 1
      ? sites[0] + '.xlsx'
      : 'AccessRef_' + sites[0] + '_+' + (sites.length - 1) + 'more.xlsx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    res.setHeader('Access-Control-Allow-Origin', '*');

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error(err);
    res.status(500).send('Error: ' + err.message);
  }
});

// ATC site access request (SAR): the sheet NOC expects for sites with an ATC lock
app.get('/generate-sar', requireLicense, async function(req, res) {
  try {
    var p = req.query;
    var rawSites = (p.sites || '').split('|');
    var rawAtc   = (p.atc   || '').split('|');
    var rows = [];
    rawSites.forEach(function(s, i) {
      var site = s.trim();
      if (site) rows.push({ site: site, atc: (rawAtc[i] || '').trim() });
    });
    if (!rows.length) return res.status(400).send('No sites provided');

    var startDate = p.start   || '';
    var endDate   = p.end     || '';
    var vendor    = p.vendor  || 'MTN';
    var purpose   = p.purpose || 'Fault resolution';
    var keyId     = p.key     || 'AMK0231';
    var user      = p.user    || '';
    var access    = p.access  || 'Front Gate';

    var workbook = new ExcelJS.Workbook();
    var ws = workbook.addWorksheet('Sheet1');

    ws.columns = [
      { header: 'MTN Site ID',      key: 'site',    width: 14 },
      { header: 'ATC SITE ID',      key: 'atc',     width: 14 },
      { header: 'DATE OF ACTIVITY', key: 'start',   width: 17 },
      { header: 'END DATE',         key: 'end',     width: 15 },
      { header: 'VENDOR',           key: 'vendor',  width: 12 },
      { header: 'PURPOSE OF VISIT', key: 'purpose', width: 20 },
      { header: 'Acsys Key ID',     key: 'key',     width: 15 },
      { header: 'USER',             key: 'user',    width: 24 },
      { header: 'ACCESS REQUIRED',  key: 'access',  width: 18 }
    ];

    var black = { argb: 'FF000000' };
    var border = {
      top:    { style: 'thin', color: black },
      bottom: { style: 'thin', color: black },
      left:   { style: 'thin', color: black },
      right:  { style: 'thin', color: black }
    };

    var headerRow = ws.getRow(1);
    headerRow.eachCell(function(cell, colNumber) {
      var isKey = (colNumber === 7);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: isKey ? 'FF92D050' : 'FF4EA72E' } };
      cell.font = { color: black, size: 11 };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      cell.border = border;
    });
    headerRow.height = 42;

    rows.forEach(function(r) {
      // ATC site IDs are numbers like 628588; keep anything else (or leading zeros) as text
      var atcValue = /^[1-9][0-9]{0,14}$/.test(r.atc) ? Number(r.atc) : r.atc;
      var row = ws.addRow({
        site: r.site,
        atc: atcValue,
        start: startDate,
        end: endDate,
        vendor: vendor,
        purpose: purpose,
        key: keyId,
        user: user,
        access: access
      });
      row.eachCell(function(cell, colNumber) {
        var horizontal = 'left';
        if (colNumber === 2 || colNumber === 3 || colNumber === 4) horizontal = 'right';
        if (colNumber === 7) horizontal = 'center';
        cell.alignment = { vertical: 'middle', horizontal: horizontal, wrapText: true };
        cell.font = { color: black, size: 11 };
        cell.border = border;
      });
      row.height = 36;
    });

    ws.views = [{ state: 'frozen', ySplit: 1 }];

    var fname = rows.length === 1
      ? 'SAR_' + rows[0].site + '.xlsx'
      : 'SAR_' + rows[0].site + '_+' + (rows.length - 1) + 'more.xlsx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    res.setHeader('Access-Control-Allow-Origin', '*');

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error(err);
    res.status(500).send('Error: ' + err.message);
  }
});

var PORT = process.env.PORT || 3000;
app.listen(PORT, function() { console.log('Server running on ' + PORT); });
