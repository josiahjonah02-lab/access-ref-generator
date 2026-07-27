const express = require('express');
const ExcelJS = require('exceljs');

const app = express();
app.use(express.static('.'));

app.get('/ping', (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.send('ok');
});


app.get('/generate', async (req, res) => {
  try {
    const p = req.query;
    const sites = (p.sites || '').split('|').map(s => s.trim()).filter(Boolean);
    if (!sites.length) return res.status(400).send('No sites provided');

    const desc        = p.desc       || 'sector outage';
    const startStr    = p.start      || '';
    const endStr      = p.end        || '';
    const visitorName = p.name       || '';
    const contact     = p.contact    || '';
    const email       = p.email      || '';
    const company     = p.company    || '';
    const actClass    = p.actclass   || '';
    const svcAffect   = p.svcaffect  || 'no';
    const downStart   = p.downstart  || 'NA';
    const downEnd     = p.downend    || 'NA';
    const affTech     = p.afftech    || 'NILL';

    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet('Sheet1');

    // ── COLUMNS ─────────────────────────────────────────
    ws.columns = [
      { header: 'Site ID',                          key: 'site',       width: 12  },
      { header: 'Visitor Name',                     key: 'name',       width: 28  },
      { header: 'Visitor Contact Number',           key: 'contact',    width: 22  },
      { header: 'Visitor Email',                    key: 'email',      width: 36  },
      { header: 'Company',                          key: 'company',    width: 24  },
      { header: 'Activity Start Date & Time',       key: 'start',      width: 24  },
      { header: 'Activity End Date & Time',         key: 'end',        width: 24  },
      { header: 'Service Affecting',                key: 'svc',        width: 18  },
      { header: 'Down Time Start Date & Time',      key: 'downstart',  width: 26  },
      { header: 'Down Time Start End Date & Time',  key: 'downend',    width: 28  },
      { header: 'Affected Technologies',            key: 'afftech',    width: 22  },
      { header: 'ACRTIVITY CLASSIFICATION',         key: 'actclass',   width: 24  },
      { header: 'ACTIVITIES DESCRIPTION',           key: 'desc',       width: 24  },
    ];

    // ── STYLE HEADER ROW ─────────────────────────────────
    const headerRow = ws.getRow(1);
    headerRow.eachCell(cell => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF00B050' },  // green
      };
      cell.font = {
        bold: true,
        color: { argb: 'FFFFFFFF' },    // white text
        size: 11,
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: 'center',
        wrapText: true,
      };
      cell.border = {
        top:    { style: 'thin', color: { argb: 'FF007A3D' } },
        bottom: { style: 'thin', color: { argb: 'FF007A3D' } },
        left:   { style: 'thin', color: { argb: 'FF007A3D' } },
        right:  { style: 'thin', color: { argb: 'FF007A3D' } },
      };
    });
    headerRow.height = 36;

    // ── ADD DATA ROWS ────────────────────────────────────
    sites.forEach((site, i) => {
      const row = ws.addRow({
        site, name: visitorName, contact, email,
        company,
        start: startStr, end: endStr,
        svc: svcAffect, downstart: downStart,
        downend: downEnd, afftech: affTech,
        actclass: actClass, desc,
      });
      // alternate row shading
      const rowBg = i % 2 === 0 ? 'FFF2F2F2' : 'FFFFFFFF';
      row.eachCell(cell => {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: rowBg },
        };
        cell.alignment = { vertical: 'middle', wrapText: false };
        cell.border = {
          top:    { style: 'hair', color: { argb: 'FFCCCCCC' } },
          bottom: { style: 'hair', color: { argb: 'FFCCCCCC' } },
          left:   { style: 'hair', color: { argb: 'FFCCCCCC' } },
          right:  { style: 'hair', color: { argb: 'FFCCCCCC' } },
        };
      });
      row.height = 20;
    });

    // ── FREEZE HEADER ROW ────────────────────────────────
    ws.views = [{ state: 'frozen', ySplit: 1 }];

    // ── SEND FILE ────────────────────────────────────────
    const fname = sites.length === 1
      ? sites[0] + '.xlsx'
      : 'AccessRef_' + sites[0] + '_+' + (sites.length - 1) + 'more.xlsx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${fname}"`);
    res.setHeader('Access-Control-Allow-Origin', '*');

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error(err);
    res.status(500).send('Error: ' + err.message);
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on ${PORT}`));
      { header: 'Visitor Contact Number',           key: 'contact',    width: 22  },
      { header: 'Visitor Email',                    key: 'email',      width: 36  },
      { header: 'ACTIVITY CLASSIFICATION',         key: 'actclass',   width: 24  },
      { header: 'ACTIVITIES DESCRIPTION',           key: 'desc',       width: 24  },
      { header: 'Activity Start Date & Time',       key: 'start',      width: 24  },
      { header: 'Activity End Date & Time',         key: 'end',        width: 24  },
      { header: 'Service Affecting',                key: 'svc',        width: 18  },
      { header: 'Down Time Start Date & Time',      key: 'downstart',  width: 26  },
      { header: 'Down Time Start End Date & Time',  key: 'downend',    width: 28  },
      { header: 'Affected Technologies',            key: 'afftech',    width: 22  },
    ];

    // ── STYLE HEADER ROW ─────────────────────────────────
    const headerRow = ws.getRow(1);
    headerRow.eachCell(cell => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF00B050' },  // green
      };
      cell.font = {
        bold: true,
        color: { argb: 'FFFFFFFF' },    // white text
        size: 11,
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: 'center',
        wrapText: true,
      };
      cell.border = {
        top:    { style: 'thin', color: { argb: 'FF007A3D' } },
        bottom: { style: 'thin', color: { argb: 'FF007A3D' } },
        left:   { style: 'thin', color: { argb: 'FF007A3D' } },
        right:  { style: 'thin', color: { argb: 'FF007A3D' } },
      };
    });
    headerRow.height = 36;

    // ── ADD DATA ROWS ────────────────────────────────────
    sites.forEach((site, i) => {
      const row = ws.addRow({
        site, name: visitorName, contact, email,
        actclass: actClass, desc,
        start: startStr, end: endStr,
        svc: svcAffect, downstart: downStart,
        downend: downEnd, afftech: affTech,
      });
      // alternate row shading
      const rowBg = i % 2 === 0 ? 'FFF2F2F2' : 'FFFFFFFF';
      row.eachCell(cell => {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: rowBg },
        };
        cell.alignment = { vertical: 'middle', wrapText: false };
        cell.border = {
          top:    { style: 'hair', color: { argb: 'FFCCCCCC' } },
          bottom: { style: 'hair', color: { argb: 'FFCCCCCC' } },
          left:   { style: 'hair', color: { argb: 'FFCCCCCC' } },
          right:  { style: 'hair', color: { argb: 'FFCCCCCC' } },
        };
      });
      row.height = 20;
    });

    // ── FREEZE HEADER ROW ────────────────────────────────
    ws.views = [{ state: 'frozen', ySplit: 1 }];

    // ── SEND FILE ────────────────────────────────────────
    const fname = sites.length === 1
      ? sites[0] + '.xlsx'
      : 'AccessRef_' + sites[0] + '_+' + (sites.length - 1) + 'more.xlsx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${fname}"`);
    res.setHeader('Access-Control-Allow-Origin', '*');

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error(err);
    res.status(500).send('Error: ' + err.message);
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on ${PORT}`));
