#!/usr/bin/env node
// Syncs weekly-update.xlsx's '2026 - Q4' and '2026 - Q3' sheets from the
// live Google Sheet the sites edit directly. The actual Google Sheets read
// has to happen via the Google Sheets MCP tool (only callable by the Claude
// agent, not from a plain script), so this script takes the fetched grids
// as JSON files and does the rest.
//
// Rather than diffing raw cells (which flags constant false positives - the
// "Updated"/"By" edit-tracking columns change on every edit regardless of
// whether figures moved, and percentages are stored as a raw fraction in
// the committed xlsx but arrive from the Sheets API as a rounded "133%"
// string), this parses both the committed sheet and the freshly-fetched
// grid with an exact copy of app.js's own parseQuarterSheet() and diffs the
// RESULT - the same rows/fields the dashboard actually reads. Columns the
// dashboard never reads (Updated/By, Boost Vouchers) naturally drop out.
//
// Usage: node sync-registrations-sheet.js <q4.json> <q3.json> <xlsx-path>
// q4.json / q3.json: JSON array-of-arrays, exactly what
// mcp__Google_Sheets__get_values returns in its "values" field for ranges
// "'2026 - Q4'!A1:AJ100" and "'2026 - Q3'!A1:AJ100" (wide/tall enough to
// cover every section with margin).
// Prints CHANGED or UNCHANGED to stdout, and a short field-level diff
// summary when CHANGED.
const XLSX = require('xlsx');
const fs = require('fs');

// --- exact copies of app.js's parsing helpers (see app.js for the originals) ---
const NORTH_SITES = ['Bolton','Bury','Rochdale','SQ'];
const WY_SITES = ['Bradford','Huddersfield','Silsden'];
const SOUTH_SITES = ['Denton','Altrincham','Stockport','Macclesfield'];
const ALL_DASHBOARD_SITES = [...NORTH_SITES, ...WY_SITES, ...SOUTH_SITES];
function normCentreName(v){
  const s=String(v||'').trim().replace(/^RRG Toyota\s+/i,'').replace(/^RRG\s+/i,'');
  if(/^salford( quays)?$/i.test(s)) return 'SQ';
  return s;
}
function isKnownCentreLabel(label){
  const c = normCentreName(label);
  return ALL_DASHBOARD_SITES.includes(c) || ['NORTH CDA','WY CDA','SOUTH CDA','Salford'].includes(c);
}
function ensureRow(rows, centre){
  const c = normCentreName(centre);
  let row = rows.find(r=>normCentreName(r.centre).toLowerCase()===c.toLowerCase());
  if(!row){ row={centre:c}; rows.push(row); }
  return row;
}
function updateRow(rows, centre, patch){
  const row = ensureRow(rows, centre);
  Object.assign(row, patch);
}
function nval(v){
  if(v===null||v===undefined||v==='') return 0;
  if(typeof v==='number') return v;
  const s=String(v).replace(/,/g,'').replace('%','').trim();
  const num=Number(s);
  return Number.isFinite(num)?num:0;
}
function pctval(v){
  if(v===null||v===undefined||v==='') return 0;
  if(typeof v==='number') return v>1? v/100 : v;
  const s=String(v).trim();
  const num=nval(s);
  return s.includes('%') ? num/100 : (num>1?num/100:num);
}
// parseQuarterRows is parseQuarterSheet from app.js, with the XLSX.utils.
// sheet_to_json call at the top removed - it already takes the
// array-of-arrays directly, since that's what both the freshly-fetched
// Sheets API grid and the re-read committed xlsx sheet are normalised to.
function parseQuarterRows(a, months, dest){
  const findSection = (txt)=>a.findIndex(r=>String(r && r[0] || '').toUpperCase().includes(txt));
  const nextSection = (start)=>{
    let next=a.length;
    for(let i=start+1;i<a.length;i++){
      const raw=a[i] && a[i][0];
      const label=String(raw||'').trim();
      if(!label || label.toUpperCase()==='TOTAL' || isKnownCentreLabel(raw)) continue;
      next=i; break;
    }
    return next;
  };
  const parseBetween = (start, handler)=>{
    if(start<0) return;
    const end=nextSection(start);
    for(let i=start+1;i<end;i++){
      const r=a[i]; if(!r || !r[0]) continue;
      const centre=normCentreName(r[0]);
      if(!isKnownCentreLabel(centre)) continue;
      handler(r, centre);
    }
  };
  const [m1,m2,m3]=months;
  parseBetween(findSection('REGISTRATIONS (COUNTING)'), (r, centre)=>{
    const patch={qtr_counting:nval(r[19]), qtr_fleet:nval(r[20]), qtr_total:nval(r[21]), qtr_target:nval(r[22]),
      to_go:nval(r[23]), per_week:nval(r[24]), qtr_regs:nval(r[25]), target:nval(r[26]), regs_v_target:pctval(r[27])};
    patch[m1+'_counting']=nval(r[1]); patch[m1+'_clcp']=nval(r[2]); patch[m1+'_fleet']=nval(r[3]); patch[m1+'_total']=nval(r[4]); patch[m1+'_target']=nval(r[5]);
    patch[m2+'_counting']=nval(r[7]); patch[m2+'_clcp']=nval(r[8]); patch[m2+'_fleet']=nval(r[9]); patch[m2+'_total']=nval(r[10]); patch[m2+'_target']=nval(r[11]);
    patch[m3+'_counting']=nval(r[13]); patch[m3+'_clcp']=nval(r[14]); patch[m3+'_fleet']=nval(r[15]); patch[m3+'_total']=nval(r[16]); patch[m3+'_target']=nval(r[17]);
    updateRow(dest.regs, centre, patch);
  });
  parseBetween(findSection('REGISTRATIONS (NON-COUNTING)'), (r, centre)=>{
    const patch={qtr_reg:nval(r[14]), qtr_unreg:nval(r[15]), qtr_total:nval(r[16]), qtr_budget:nval(r[17])};
    patch[m1+'_reg']=nval(r[1]); patch[m1+'_unreg']=nval(r[2]); patch[m1+'_total']=nval(r[3]); patch[m1+'_budget']=nval(r[4]);
    patch[m2+'_reg']=nval(r[5]); patch[m2+'_unreg']=nval(r[6]); patch[m2+'_total']=nval(r[7]); patch[m2+'_budget']=nval(r[8]);
    patch[m3+'_reg']=nval(r[9]); patch[m3+'_unreg']=nval(r[10]); patch[m3+'_total']=nval(r[11]); patch[m3+'_budget']=nval(r[12]);
    updateRow(dest.non, centre==='SQ' ? 'Salford' : centre, patch);
  });
  parseBetween(findSection('USED COUNTING VOLUME'), (r, centre)=>{
    const patch={qtr_counting:nval(r[10]), qtr_target:nval(r[11])};
    patch[m1+'_counting']=nval(r[1]); patch[m1+'_target']=nval(r[2]);
    patch[m2+'_counting']=nval(r[4]); patch[m2+'_target']=nval(r[5]);
    patch[m3+'_counting']=nval(r[7]); patch[m3+'_target']=nval(r[8]);
    updateRow(dest.used, centre, patch);
  });
  parseBetween(findSection('CENTRE FLEET'), (r, centre)=>{
    updateRow(dest.fleet, centre, {regs:nval(r[1]),target:nval(r[2]),pct:pctval(r[3]),active_orders:nval(r[5])});
    updateRow(dest.fleetMonthly, centre, {bch_regs:nval(r[1]),bch_target:nval(r[2]),active_orders:nval(r[5])});
  });
}
function parseQuarter(rows, months){
  const dest = {regs:[], non:[], used:[], fleet:[], fleetMonthly:[]};
  parseQuarterRows(rows, months, dest);
  return dest;
}
// --- end copied helpers ---

const [q4Path, q3Path, xlsxPath] = process.argv.slice(2);
if(!q4Path || !q3Path || !xlsxPath){
  console.error('Usage: node sync-registrations-sheet.js <q4.json> <q3.json> <xlsx-path>');
  process.exit(1);
}

function rowsFromSheet(ws){
  if(!ws) return [];
  return XLSX.utils.sheet_to_json(ws, {header:1, defval:null, raw:true});
}

const newQ4Grid = JSON.parse(fs.readFileSync(q4Path, 'utf8'));
const newQ3Grid = JSON.parse(fs.readFileSync(q3Path, 'utf8'));

const wb = XLSX.readFile(xlsxPath);
const oldQ4Grid = rowsFromSheet(wb.Sheets['2026 - Q4']);
const oldQ3Grid = rowsFromSheet(wb.Sheets['2026 - Q3']);

const oldQ4Parsed = parseQuarter(oldQ4Grid, ['oct','nov','dec']);
const newQ4Parsed = parseQuarter(newQ4Grid, ['oct','nov','dec']);
const oldQ3Parsed = parseQuarter(oldQ3Grid, ['jul','aug','sep']);
const newQ3Parsed = parseQuarter(newQ3Grid, ['jul','aug','sep']);

function diffParsed(label, oldP, newP){
  const diffs = [];
  ['regs','non','used','fleet','fleetMonthly'].forEach(section=>{
    const oldRows = oldP[section]||[], newRows = newP[section]||[];
    const centres = new Set([...oldRows.map(r=>r.centre), ...newRows.map(r=>r.centre)]);
    centres.forEach(centre=>{
      const oldRow = oldRows.find(r=>r.centre===centre) || {};
      const newRow = newRows.find(r=>r.centre===centre) || {};
      const fields = new Set([...Object.keys(oldRow), ...Object.keys(newRow)]);
      fields.forEach(f=>{
        // regs_v_target and pct are pure derivatives of qtr_total/qtr_target
        // (or qtr_counting/qtr_target, or regs/target) computed fresh by
        // app.js's ensureCdaTotals()/inline table formulas - never read
        // as-parsed for CDA rows, and fully determined by fields already
        // being compared here, so skip them rather than flag noise from
        // pctval()'s fraction-vs-percent-points ambiguity on raw xlsx reads.
        if(f==='centre' || f==='regs_v_target' || f==='pct') return;
        const ov = oldRow[f], nv = newRow[f];
        const same = (ov===nv) || (typeof ov==='number' && typeof nv==='number' && Math.abs(ov-nv)<1e-9);
        if(!same) diffs.push(`${label}.${section}.${centre}.${f}: ${JSON.stringify(ov)} -> ${JSON.stringify(nv)}`);
      });
    });
  });
  return diffs;
}

const diffs = [...diffParsed('Q4', oldQ4Parsed, newQ4Parsed), ...diffParsed('Q3', oldQ3Parsed, newQ3Parsed)];

if(diffs.length === 0){
  console.log('UNCHANGED');
  process.exit(0);
}

wb.Sheets['2026 - Q4'] = XLSX.utils.aoa_to_sheet(newQ4Grid);
wb.Sheets['2026 - Q3'] = XLSX.utils.aoa_to_sheet(newQ3Grid);
XLSX.writeFile(wb, xlsxPath);

console.log('CHANGED');
console.log(`${diffs.length} field(s) changed:`);
diffs.slice(0, 40).forEach(d=>console.log('  ' + d));
