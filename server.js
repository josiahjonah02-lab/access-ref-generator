const express = require('express');
const XLSX = require('xlsx');
const app = express();
app.use(express.static('.'));

app.get('/ping', (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.send('ok');
});
app.get('/generate', (req, res) => {
  const p = req.query;
  const sites = (p.sites||'').split('|').map(s=>s.trim()).filter(Boolean);
  if(!sites.length) return res.status(400).send('No sites');
  const header = ['Site ID','Visitor Name','Visitor Contact Number','Visitor Email','ACRTIVITY CLASSIFICATION','ACTIVITIES DESCRIPTION','Activity Start Date & Time','Activity End Date & Time','Service Affecting','Down Time Start Date & Time','Down Time Start End Date & Time','Affected Technologies'];
  const rows = sites.map(s=>[s,p.name||'Imonhiosen Ejesei Christopher',p.contact||'08032191512',p.email||'christopher.ei@allstreamenergy.ng',p.actclass||'alarm clearing',p.desc||'sector outage',p.start||'',p.end||'',p.svcaffect||'no',p.downstart||'NA',p.downend||'NA',p.afftech||'NILL']);
  const ws = XLSX.utils.aoa_to_sheet([header,...rows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  const fname = sites.length===1?sites[0]+'.xlsx':'AccessRef_'+sites[0]+'_+'+(sites.length-1)+'more.xlsx';
  const buf = XLSX.write(wb,{bookType:'xlsx',type:'buffer'});
  res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition',`attachment; filename="${fname}"`);
  res.setHeader('Access-Control-Allow-Origin','*');
  res.end(buf);
});

app.listen(process.env.PORT||3000);
