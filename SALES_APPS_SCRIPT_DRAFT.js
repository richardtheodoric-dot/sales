// ================================================================
// MEDIA MATRIX — Sales & Database Dashboard Backend (DRAFT v1)
// Google Apps Script — paste into Extensions > Apps Script
// Deploy: Web App | Execute as: Me | Access: Anyone
//
// SETUP:
//   1. Create / choose one Google Spreadsheet for synced dashboard data
//   2. Paste SS_ID below
//   5. Deploy as Web App and paste the URL into SALES_DASHBOARD_DRAFT.html
// ================================================================

const SS_ID        = '1avzaPRl7CFW71lYEOEc-D8iniOXwOWY5MyyohZ-FeYQ'; // Auto-sync data store
const EXPORT_SS_ID = SS_ID;

// Access codes — must match the ones in the HTML file
const ADMIN_CODE = 'MMADMIN2024';
const OWNER_CODE = 'MMOWNER2024';

// ── ROUTING ──────────────────────────────────────────────────────
function doGet(e) {
  const a = e.parameter.action;
  if (a === 'getAppData')        return j(getAppData());
  if (a === 'getLeads')          return j(getLeads());
  if (a === 'getUsers')          return j(getUsers());
  if (a === 'getPeriodSummary')  return j(getPeriodSummary(e.parameter.periodKey));
  if (a === 'getMonthlySummary') return j(getMonthlySummary(e.parameter.monthKey));
  return j({ error: 'Unknown action: ' + a });
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  const a = b.action;
  if (a === 'saveLead')           return j(saveLead(b.lead, b.user));
  if (a === 'deleteLead')         return j(deleteLead(b.leadId));
  if (a === 'saveCampaign')       return j(saveCampaign(b.campaign));
  if (a === 'deleteCampaign')     return j(deleteCampaign(b.id));
  if (a === 'saveFollowup')       return j(saveFollowup(b.leadId, b.followup));
  if (a === 'saveInvoice')        return j(saveInvoice(b.invoice));
  if (a === 'updateInvoiceStatus')return j(updateInvoiceStatus(b.id, b.status));
  if (a === 'deleteInvoice')      return j(deleteInvoice(b.id));
  if (a === 'registerUser')       return j(registerUser(b.email, b.name, b.role));
  if (a === 'exportLeadsToSheet') return j(exportLeadsToSheet(b.user));
  return j({ error: 'Unknown action: ' + a });
}

function j(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── SHEET HELPER ─────────────────────────────────────────────────
function sh(name, headers) {
  return sh_(SS_ID, name, headers);
}

function ownerSh(name, headers) {
  return sh_(SS_ID, name, headers);
}

function sh_(spreadsheetId, name, headers) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers) {
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,headers.length)
        .setBackground('#1a1a2e').setFontColor('#fff').setFontWeight('bold');
    }
  }
  return sheet;
}

function styleSheet(sheet) {
  const last = sheet.getLastRow();
  const cols = Math.max(sheet.getLastColumn(), 1);
  sheet.setFrozenRows(1);
  sheet.setHiddenGridlines(true);
  sheet.getRange(1,1,Math.max(last,1),cols)
    .setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
  sheet.getRange(1,1,1,cols)
    .setBackground('#1a1a2e').setFontColor('#ffffff')
    .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
  if (last >= 2) {
    sheet.getRange(2,1,last-1,cols).setBackground('#ffffff').setWrap(true);
    try { sheet.autoResizeColumns(1, cols); } catch(e) {}
  }
}

// ── USERS ─────────────────────────────────────────────────────────
// Leads sheet headers:
// leadId | name | ig | industry | contactDate | qualification | campaign | phone | periodKey | monthKey | enteredBy | enteredAt

const LEADS_HEADERS = [
  'leadId','name','ig','industry','contactDate',
  'qualification','campaign','phone',
  'periodKey','monthKey','enteredBy','enteredAt'
];

const CAMPAIGN_HEADERS = ['id','name','status','updatedAt'];
const FOLLOWUP_HEADERS = ['leadId','seq','date','result','note','loggedAt'];
const INVOICE_HEADERS = ['id','invoiceNo','invoiceDate','client','description','price','qty','total','status','notes','createdAt','updatedAt'];

const DEFAULT_CAMPAIGNS = [
  ['c1','META - Resto Ceria','active'],
  ['c2','META - GlowUp Studio','active'],
  ['c3','META - Brand X','active'],
  ['c4','META - Properti Jaya','active'],
  ['c5','META - EduKu','active'],
  ['c6','Organic / Referral','active'],
  ['c7','META - Old Campaign Q1','inactive']
];

const SETTINGS_HEADERS = ['key','value'];

function getAppData() {
  return {
    leads: getLeads().leads,
    campaigns: getCampaigns().campaigns,
    followups: getFollowups().followups,
    invoices: getInvoices().invoices
  };
}

function registerUser(email, name, role) {
  const sheet = sh('Users', ['email','name','role','registeredAt']);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === email) {
      sheet.getRange(i+1,2,1,2).setValues([[name, role]]);
      return { success: true, existing: true };
    }
  }
  sheet.appendRow([email, name, role, new Date().toISOString()]);
  styleSheet(sheet);
  return { success: true, existing: false };
}

function getUsers() {
  const sheet = sh('Users', ['email','name','role','registeredAt']);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { users: [] };
  return { users: rows.slice(1).map(r => ({ email:r[0], name:r[1], role:r[2] })) };
}

// ── LEADS CRUD ────────────────────────────────────────────────────
function getLeads() {
  const sheet = sh('Leads', LEADS_HEADERS);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { leads: [] };
  return {
    leads: rows.slice(1).filter(r => r[0]).map(r => ({
      leadId:       r[0],
      name:         r[1],
      ig:           r[2],
      industry:     r[3],
      contactDate:  r[4] instanceof Date ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[4]||''),
      qualification:r[5],
      campaign:     r[6],
      phone:        r[7],
      periodKey:    r[8],
      monthKey:     r[9],
      enteredBy:    r[10],
      enteredAt:    r[11],
    }))
  };
}

function saveLead(lead, user) {
  if (!lead || !lead.leadId) return { success: false, error: 'Invalid lead data' };
  const sheet = sh('Leads', LEADS_HEADERS);
  const now = new Date().toISOString();
  // Check if lead already exists (update)
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === lead.leadId) {
      sheet.getRange(i+1,1,1,LEADS_HEADERS.length).setValues([[
        lead.leadId, lead.name||'', lead.ig||'', lead.industry||'',
        lead.contactDate||'', lead.qualification||'', lead.campaign||'', lead.phone||'',
        lead.periodKey||'', getMonthKey(lead.contactDate)||'',
        user?.name||lead.enteredBy||'', now
      ]]);
      styleSheet(sheet);
      return { success: true, updated: true };
    }
  }
  // New lead
  sheet.appendRow([
    lead.leadId, lead.name||'', lead.ig||'', lead.industry||'',
    lead.contactDate||'', lead.qualification||'', lead.campaign||'', lead.phone||'',
    lead.periodKey||'', getMonthKey(lead.contactDate)||'',
    user?.name||lead.enteredBy||'', now
  ]);
  styleSheet(sheet);
  return { success: true, updated: false };
}

function deleteLead(leadId) {
  const sheet = sh('Leads', LEADS_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === leadId) {
      sheet.deleteRow(i+1);
      deleteFollowupsForLead_(leadId);
      return { success: true };
    }
  }
  return { success: false, error: 'Lead not found' };
}

// ── CAMPAIGNS / FOLLOWUPS / INVOICES ─────────────────────────────
function getCampaigns() {
  const sheet = sh('Campaigns', CAMPAIGN_HEADERS);
  if (sheet.getLastRow() <= 1 && getSetting_('campaignsSeeded') !== 'true') {
    DEFAULT_CAMPAIGNS.forEach(c => sheet.appendRow([c[0], c[1], c[2], new Date().toISOString()]));
    setSetting_('campaignsSeeded', 'true');
    styleSheet(sheet);
  }
  const rows = sheet.getDataRange().getValues();
  return { campaigns: rows.slice(1).filter(r=>r[0]).map(r=>({ id:r[0], name:r[1], status:r[2]||'active' })) };
}

function getSetting_(key) {
  const sheet = sh('Settings', SETTINGS_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) return String(rows[i][1] || '');
  }
  return '';
}

function setSetting_(key, value) {
  const sheet = sh('Settings', SETTINGS_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      sheet.getRange(i+1,2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function saveCampaign(campaign) {
  if (!campaign || !campaign.id) return { success:false, error:'Invalid campaign' };
  const sheet = sh('Campaigns', CAMPAIGN_HEADERS);
  const rows = sheet.getDataRange().getValues();
  const now = new Date().toISOString();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === campaign.id) {
      sheet.getRange(i+1,1,1,CAMPAIGN_HEADERS.length).setValues([[campaign.id, campaign.name||'', campaign.status||'active', now]]);
      styleSheet(sheet);
      return { success:true, updated:true };
    }
  }
  sheet.appendRow([campaign.id, campaign.name||'', campaign.status||'active', now]);
  styleSheet(sheet);
  return { success:true, updated:false };
}

function deleteCampaign(id) {
  const sheet = sh('Campaigns', CAMPAIGN_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === id) { sheet.deleteRow(i+1); return { success:true }; }
  }
  return { success:false, error:'Campaign not found' };
}

function getFollowups() {
  const sheet = sh('Followups', FOLLOWUP_HEADERS);
  const rows = sheet.getDataRange().getValues();
  const followups = {};
  rows.slice(1).forEach(r => {
    if (!r[0]) return;
    const leadId = r[0];
    if (!followups[leadId]) followups[leadId] = [];
    followups[leadId].push({
      seq: Number(r[1]||0),
      date: r[2] instanceof Date ? Utilities.formatDate(r[2], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[2]||''),
      result: r[3] || '',
      note: r[4] || ''
    });
  });
  Object.keys(followups).forEach(id => followups[id].sort((a,b)=>a.seq-b.seq));
  return { followups };
}

function saveFollowup(leadId, followup) {
  if (!leadId || !followup) return { success:false, error:'Invalid follow-up' };
  const sheet = sh('Followups', FOLLOWUP_HEADERS);
  sheet.appendRow([leadId, followup.seq||'', followup.date||'', followup.result||'', followup.note||'', new Date().toISOString()]);
  styleSheet(sheet);
  return { success:true };
}

function deleteFollowupsForLead_(leadId) {
  const sheet = sh('Followups', FOLLOWUP_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === leadId) sheet.deleteRow(i+1);
  }
}

function getInvoices() {
  const sheet = ownerSh('Invoices', INVOICE_HEADERS);
  const rows = sheet.getDataRange().getValues();
  return { invoices: rows.slice(1).filter(r=>r[0]).map(r=>({
    id:r[0], invoiceNo:r[1],
    invoiceDate:r[2] instanceof Date ? Utilities.formatDate(r[2], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[2]||''),
    client:r[3], description:r[4],
    price:Number(r[5]||0), qty:Number(r[6]||0), total:Number(r[7]||0),
    status:r[8]||'Unpaid', notes:r[9]||'', createdAt:r[10]||'', updatedAt:r[11]||''
  })) };
}

function saveInvoice(invoice) {
  if (!invoice || !invoice.id) return { success:false, error:'Invalid invoice' };
  const sheet = ownerSh('Invoices', INVOICE_HEADERS);
  const rows = sheet.getDataRange().getValues();
  const now = new Date().toISOString();
  const row = [invoice.id, invoice.invoiceNo||'', invoice.invoiceDate||'', invoice.client||'', invoice.description||'', Number(invoice.price||0), Number(invoice.qty||0), Number(invoice.total||0), invoice.status||'Unpaid', invoice.notes||'', invoice.createdAt||now, now];
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === invoice.id) {
      sheet.getRange(i+1,1,1,INVOICE_HEADERS.length).setValues([row]);
      styleSheet(sheet);
      return { success:true, updated:true };
    }
  }
  sheet.appendRow(row);
  styleSheet(sheet);
  return { success:true, updated:false };
}

function updateInvoiceStatus(id, status) {
  const sheet = ownerSh('Invoices', INVOICE_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === id) {
      sheet.getRange(i+1,9,1,2).setValues([[status||'Unpaid', rows[i][9]||'']]);
      sheet.getRange(i+1,12).setValue(new Date().toISOString());
      return { success:true };
    }
  }
  return { success:false, error:'Invoice not found' };
}

function deleteInvoice(id) {
  const sheet = ownerSh('Invoices', INVOICE_HEADERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] === id) { sheet.deleteRow(i+1); return { success:true }; }
  }
  return { success:false, error:'Invoice not found' };
}

// ── PERIOD UTILITIES ──────────────────────────────────────────────
function getPeriodKey(dateStr) {
  const d = dateStr ? new Date(dateStr) : new Date();
  const day = d.getDate();
  const p = day <= 10 ? 1 : day <= 20 ? 2 : 3;
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-P' + p;
}

function getMonthKey(dateStr) {
  const d = dateStr ? new Date(dateStr) : new Date();
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0');
}

function formatPeriodLabel(key) {
  const m = key.match(/^(\d{4})-(\d{2})-P([123])$/);
  if (!m) return key;
  const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const year=parseInt(m[1]), month=parseInt(m[2]), period=parseInt(m[3]);
  const lastDay = new Date(year, month, 0).getDate();
  const ranges = [[1,10],[11,20],[21,lastDay]];
  const [s,e] = ranges[period-1];
  return s + '–' + e + ' ' + MONTHS[month-1] + ' ' + year;
}

// ── COMPUTED SUMMARIES ────────────────────────────────────────────
function getStats_(leads) {
  const total = leads.length;
  const hot   = leads.filter(l => l.qualification === 'hot').length;
  const warm  = leads.filter(l => l.qualification === 'warm').length;
  const cold  = leads.filter(l => l.qualification === 'cold').length;
  const hotPct  = total ? Math.round(hot/total*100) : 0;
  const warmPct = total ? Math.round(warm/total*100) : 0;
  const coldPct = total ? Math.round(cold/total*100) : 0;
  const campMap = {};
  leads.forEach(l => { campMap[l.campaign] = (campMap[l.campaign]||0)+1; });
  const campaigns = Object.entries(campMap).sort((a,b)=>b[1]-a[1])
    .map(([name,count])=>({name,count,pct:total?Math.round(count/total*100):0}));
  return { total, hot, warm, cold, hotPct, warmPct, coldPct, campaigns };
}

function getPeriodSummary(periodKey) {
  const all = getLeads().leads;
  const leads = all.filter(l => l.periodKey === periodKey);
  return { periodKey, periodLabel: formatPeriodLabel(periodKey), ...getStats_(leads), leads };
}

function getMonthlySummary(monthKey) {
  const all = getLeads().leads;
  const leads = all.filter(l => l.monthKey === monthKey || (l.periodKey||'').startsWith(monthKey));
  const p1 = getStats_(leads.filter(l=>(l.periodKey||'').endsWith('P1')));
  const p2 = getStats_(leads.filter(l=>(l.periodKey||'').endsWith('P2')));
  const p3 = getStats_(leads.filter(l=>(l.periodKey||'').endsWith('P3')));
  return { monthKey, ...getStats_(leads), byPeriod: { P1: p1, P2: p2, P3: p3 } };
}

// ── EXPORT TO SHEETS ──────────────────────────────────────────────
const EXPORT_LEAD_HEADERS = ['No','Name','IG','Bidang','Contact Date','Qualification','Campaign','PHONE'];
const EXPORT_PERIOD_METRICS = ['Total Leads','Hot Leads','Warm Leads','Cold Leads','Meetings'];

function exportQualificationLabel_(q) {
  const key = (q || '').toLowerCase();
  if (key === 'hot') return 'HOT (MEETING)';
  if (key === 'cold') return 'COLD (NO RESPONSE)';
  if (key === 'warm') return 'WARM';
  return (q || '').toUpperCase();
}

function exportMonthKey_(l) {
  if (l.monthKey) return l.monthKey;
  if (l.periodKey) return l.periodKey.slice(0,7);
  if (l.contactDate) return getMonthKey(l.contactDate);
  return '';
}

function exportMonthLabel_(key) {
  if (!key) return 'No Month';
  const m = key.match(/^(\d{4})-(\d{2})$/);
  if (!m) return key;
  const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return MONTHS[parseInt(m[2])-1] + ' ' + m[1];
}

function removeExportSheetIfExists_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (sheet && ss.getSheets().length > 1) ss.deleteSheet(sheet);
}

function ensureSheetSize_(sheet, rows, cols) {
  if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < cols) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
}

function exportLeadsToSheet(user) {
  try {
    const ss = SpreadsheetApp.openById(EXPORT_SS_ID);
    const all = getLeads().leads;
    const periodKeys = [...new Set(all.map(l=>l.periodKey).filter(Boolean))].sort();
    if (!periodKeys.length) periodKeys.push('');
    const monthKeys = [...new Set(all.map(exportMonthKey_).filter(Boolean))].sort();
    if (!monthKeys.length) monthKeys.push('');
    const monthLeadMap = {};
    monthKeys.forEach(mk => {
      monthLeadMap[mk] = all
        .filter(l=>mk ? exportMonthKey_(l)===mk : !exportMonthKey_(l))
        .sort((a,b)=>(a.contactDate||'').localeCompare(b.contactDate||'') || (a.name||'').localeCompare(b.name||''));
    });
    removeExportSheetIfExists_(ss, 'Monthly Summary');
    removeExportSheetIfExists_(ss, 'Follow-up Summary');

    // ── Tab 1: All Leads ─────────────────────────────
    let allSheet = ss.getSheetByName('All Leads');
    if (!allSheet) allSheet = ss.insertSheet('All Leads');
    allSheet.clear();
    allSheet.getRange(1,1,allSheet.getMaxRows(),allSheet.getMaxColumns()).breakApart();
    const allWidth = Math.max(monthKeys.length * EXPORT_LEAD_HEADERS.length, EXPORT_LEAD_HEADERS.length);
    const maxRows = Math.max.apply(null, monthKeys.map(mk=>monthLeadMap[mk].length).concat([0]));
    const leadRows = [Array(allWidth).fill(''), Array(allWidth).fill('')];
    monthKeys.forEach((mk, idx) => {
      const offset = idx * EXPORT_LEAD_HEADERS.length;
      leadRows[0][offset] = exportMonthLabel_(mk);
      EXPORT_LEAD_HEADERS.forEach((h, i)=>leadRows[1][offset+i] = h);
    });
    for (let r = 0; r < maxRows; r++) {
      const row = Array(allWidth).fill('');
      monthKeys.forEach((mk, idx) => {
        const offset = idx * EXPORT_LEAD_HEADERS.length;
        const l = monthLeadMap[mk][r];
        row[offset] = r + 1;
        if (l) {
          row[offset+1] = l.name || '';
          row[offset+2] = l.ig || '';
          row[offset+3] = l.industry || '';
          row[offset+4] = l.contactDate || '';
          row[offset+5] = exportQualificationLabel_(l.qualification);
          row[offset+6] = l.campaign || '';
          row[offset+7] = l.phone || '';
        }
      });
      leadRows.push(row);
    }
    ensureSheetSize_(allSheet, leadRows.length, allWidth);
    allSheet.getRange(1,1,leadRows.length,allWidth).setValues(leadRows);
    monthKeys.forEach((mk, idx) => {
      const col = idx * EXPORT_LEAD_HEADERS.length + 1;
      allSheet.getRange(1,col,1,EXPORT_LEAD_HEADERS.length).merge()
        .setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold')
        .setHorizontalAlignment('center');
      allSheet.getRange(2,col,1,EXPORT_LEAD_HEADERS.length)
        .setBackground('#111827').setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center');
      [46,180,150,130,115,155,240,145].forEach((w,i)=>allSheet.setColumnWidth(col+i,w));
      for (let r = 3; r <= leadRows.length; r++) {
        const q = String(leadRows[r-1][col+4] || '');
        const bg = q.indexOf('HOT') >= 0 ? '#fff7ed' : q.indexOf('WARM') >= 0 ? '#fef3c7' : q.indexOf('COLD') >= 0 ? '#f8fafc' : (r % 2 ? '#ffffff' : '#f9fafb');
        allSheet.getRange(r,col,1,EXPORT_LEAD_HEADERS.length).setBackground(bg);
      }
    });
    allSheet.getRange(1,1,leadRows.length,allWidth)
      .setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle')
      .setBorder(true,true,true,true,true,true,'#e5e7eb',SpreadsheetApp.BorderStyle.SOLID);
    allSheet.setFrozenRows(2);
    allSheet.setHiddenGridlines(true);

    // ── Tab 2: Period Summary ────────────────────────
    let pSheet = ss.getSheetByName('Period Summary');
    if (!pSheet) pSheet = ss.insertSheet('Period Summary');
    pSheet.clear();
    pSheet.getRange(1,1,pSheet.getMaxRows(),pSheet.getMaxColumns()).breakApart();
    const campaigns = [...new Set(all.map(l=>l.campaign || '—'))]
      .sort((a,b)=>all.filter(l=>(l.campaign||'—')===b).length - all.filter(l=>(l.campaign||'—')===a).length || a.localeCompare(b));
    const pWidth = Math.max(1 + periodKeys.length * EXPORT_PERIOD_METRICS.length, 1 + EXPORT_PERIOD_METRICS.length);
    const pRows = [Array(pWidth).fill(''), Array(pWidth).fill('')];
    pRows[0][0] = 'Campaign Name';
    periodKeys.forEach((pk, idx) => {
      const offset = 1 + idx * EXPORT_PERIOD_METRICS.length;
      pRows[0][offset] = formatPeriodLabel(pk);
      EXPORT_PERIOD_METRICS.forEach((h,i)=>pRows[1][offset+i] = h);
    });
    campaigns.forEach(campaign => {
      const row = Array(pWidth).fill('');
      row[0] = campaign;
      periodKeys.forEach((pk, idx) => {
        const offset = 1 + idx * EXPORT_PERIOD_METRICS.length;
        const leads = all.filter(l=>(pk ? l.periodKey===pk : !l.periodKey) && (l.campaign || '—')===campaign);
        const s = getStats_(leads);
        row[offset] = s.total;
        row[offset+1] = s.hot;
        row[offset+2] = s.warm;
        row[offset+3] = s.cold;
        row[offset+4] = s.hot;
      });
      pRows.push(row);
    });
    const totalRow = Array(pWidth).fill('');
    totalRow[0] = 'Total';
    periodKeys.forEach((pk, idx) => {
      const offset = 1 + idx * EXPORT_PERIOD_METRICS.length;
      const leads = all.filter(l=>pk ? l.periodKey===pk : !l.periodKey);
      const s = getStats_(leads);
      totalRow[offset] = s.total;
      totalRow[offset+1] = s.hot;
      totalRow[offset+2] = s.warm;
      totalRow[offset+3] = s.cold;
      totalRow[offset+4] = s.hot;
    });
    pRows.push(totalRow);
    ensureSheetSize_(pSheet, pRows.length, pWidth);
    pSheet.getRange(1,1,pRows.length,pWidth).setValues(pRows);
    pSheet.getRange(1,1).setBackground('#111827').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    periodKeys.forEach((pk, idx) => {
      const col = 2 + idx * EXPORT_PERIOD_METRICS.length;
      pSheet.getRange(1,col,1,EXPORT_PERIOD_METRICS.length).merge()
        .setBackground('#dbeafe').setFontColor('#1d4ed8').setFontWeight('bold')
        .setHorizontalAlignment('center');
      pSheet.getRange(2,col,1,EXPORT_PERIOD_METRICS.length)
        .setBackground('#111827').setFontColor('#ffffff').setFontWeight('bold')
        .setHorizontalAlignment('center');
      [95,85,85,85,85].forEach((w,i)=>pSheet.setColumnWidth(col+i,w));
    });
    pSheet.setColumnWidth(1,280);
    pSheet.getRange(1,1,pRows.length,pWidth)
      .setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle')
      .setBorder(true,true,true,true,true,true,'#e5e7eb',SpreadsheetApp.BorderStyle.SOLID);
    pSheet.getRange(pRows.length,1,1,pWidth).setBackground('#f3f4f6').setFontWeight('bold');
    pSheet.setFrozenRows(2);
    pSheet.setFrozenColumns(1);
    pSheet.setHiddenGridlines(true);

    return {
      success: true,
      totalLeads: all.length,
      sheetsUrl: 'https://docs.google.com/spreadsheets/d/' + EXPORT_SS_ID + '/edit',
      tabs: ['All Leads', 'Period Summary'],
      message: 'Exported ' + all.length + ' leads across 2 tabs.'
    };
  } catch(e) {
    Logger.log('exportLeadsToSheet error: ' + e);
    return { success: false, error: e.toString() };
  }
}
