/***** CONFIG — replace with your actual IDs *****/
const AUTH_SS_ID = '1i6HBTqGBdfNYPJUTQdYXxwOYnpq-9rNzzTR-bSHo2Kk';
const COLLECTION_SYSTEM_ID = 'COLLECTION';

/***** SCHEMA *****/
const SCHEMA = {
  BillsMaster: ['id','billDate','party','billNo','billAmount','dueDays','dueDate','payAmount','payDate','status','balanceAmount','notes','createdAt','createdBy'],
  PaymentLogs: ['id','billId','paymentDate','amountPaid','mode','refNo','chequeNo','remarks','enteredBy','timestamp'],
  FollowupLogs: ['id','billId','plannedDate','actualDate','remarks','nextFollowupDate','enteredBy','timestamp','outcome'],
  Config: ['Customer / Party Name','Credit Days','Credit Limit','Contact Person','Phone / Email','REMARKS','Credit Balance']
};

const ID_PREFIX = { BillsMaster:'B', PaymentLogs:'P', FollowupLogs:'F' };

/***** SPREADSHEET HELPERS *****/
const DATA_SS_ID = '1vEPVMBlutB1CI88TaMied0x40xDYG2kNNlJ4_myNPNA'; // Master Collection & Payment V.02 sheet ID. Leave blank if this script is bound to that sheet.
let _SS_CACHE = null;
function _ss(){
  if (!_SS_CACHE) _SS_CACHE = DATA_SS_ID ? SpreadsheetApp.openById(DATA_SS_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return _SS_CACHE;
}

const LOCAL_SHEETS = ['FollowupLogs', 'PaymentLogs'];

function _sheet(name){
  const ss = LOCAL_SHEETS.indexOf(name) > -1 ? SpreadsheetApp.getActiveSpreadsheet() : _ss();
  let sh = ss.getSheetByName(name);
  if (!sh){
    sh = ss.insertSheet(name);
    sh.appendRow(SCHEMA[name]);
  }
  return sh;
}

function _parseDateParam(val) {
  if (!val) return '';
  if (val instanceof Date) return val;
  const parts = String(val).split('-');
  if (parts.length === 3) {
    return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
  }
  const d = new Date(val);
  return isNaN(d) ? val : d;
}

function _readAll(name){
  const sh = _sheet(name);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0];
  const out = [];
  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    if (!row[headers.indexOf('id')] && (SCHEMA[name] || []).indexOf('id')>-1) continue;
    const obj = {};
    headers.forEach((h,idx)=> {
      let val = row[idx];
      if (val instanceof Date) {
        val = !isNaN(val.getTime()) ? Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd") : '';
      }
      obj[h] = val;
    });
    obj._row = i+1;
    out.push(obj);
  }
  return out;
}

function _nextId(name){
  const sh = _sheet(name);
  const lastRow = sh.getLastRow();
  const prefix = ID_PREFIX[name];
  const n = lastRow < 2 ? 1 : lastRow; // header occupies row1
  return prefix + String(n).padStart(4,'0');
}

function _now(){ return new Date(); }

/***** AUTH SHEET HELPERS (shared AUTH_SS_ID, same pattern as CLAP) *****/
function _authSS(){ return SpreadsheetApp.openById(AUTH_SS_ID); }
function _authSheet(name){ return _authSS().getSheetByName(name); }

function _authReadAll(name){
  const sh = _authSheet(name);
  const vals = sh.getDataRange().getValues();
  const headers = vals[0];
  const out = [];
  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    const obj = {};
    headers.forEach((h,idx)=> obj[h]=row[idx]);
    out.push(obj);
  }
  return out;
}

// Build Doer list for PAYTRACK from AUTH_USERS ⨝ AUTH_USER_ACCESS ⨝ AUTH_ROLES
function _readDoersFromAuth(){
  const users = _authReadAll('AUTH_USERS');
  const access = _authReadAll('AUTH_USER_ACCESS').filter(a => a.SYSTEM_ID === COLLECTION_SYSTEM_ID && a.STATUS === 'ACTIVE');
  const roles = _authReadAll('AUTH_ROLES');
  const roleMap = {};
  roles.forEach(r => roleMap[r.ROLE_ID] = r.ROLE_CODE);

  const byUserId = {};
  users.forEach(u => byUserId[u.USER_ID] = u);

  return access.map(a => {
    const u = byUserId[a.USER_ID];
    if (!u) return null;
    const roleCode = roleMap[a.ROLE_ID] || ''; // ADMIN / DOER
    return {
      id: u.USER_ID,
      name: u.FULL_NAME,
      dept: u.DEPARTMENT,
      designation: u.DESIGNATION,
      email: u.EMAIL,
      username: u.USER_ID,
      phone: u.MOBILE,
      role: roleCode,            // 'ADMIN' | 'DOER'
      active: u.STATUS === 'ACTIVE',
      photoUrl: u.AVATAR_URL || ''
    };
  }).filter(Boolean);
}

/***** AUTHENTICATION *****/
function _mkSession(user){
  return {
    sessionToken: Utilities.getUuid(),
    userId: user.id,
    role: user.role,
    user: user
  };
}

function authenticate(p){
  const users = _authReadAll('AUTH_USERS');
  const match = users.find(u =>
    (u.USER_ID === p.userId || u.EMAIL === p.userId) &&
    u.PASSWORD === p.password &&
    u.STATUS === 'ACTIVE'
  );
  if (!match) return { ok:false, error:'Invalid credentials' };

  const access = _authReadAll('AUTH_USER_ACCESS').find(a =>
    a.USER_ID === match.USER_ID && a.SYSTEM_ID === COLLECTION_SYSTEM_ID && a.STATUS === 'ACTIVE'
  );
  if (!access) return { ok:false, error:'No Collection Tracker access for this user' };

  const roles = _authReadAll('AUTH_ROLES');
  const roleCode = (roles.find(r => r.ROLE_ID === access.ROLE_ID) || {}).ROLE_CODE || '';

  const user = {
    id: match.USER_ID,
    name: match.FULL_NAME,
    dept: match.DEPARTMENT,
    designation: match.DESIGNATION,
    email: match.EMAIL,
    phone: match.MOBILE,
    role: roleCode,
    photoUrl: match.AVATAR_URL || ''
  };
  return { ok:true, ...( _mkSession(user) ) };
}

// SSO from Hub (same mechanism as CLAP's consumeSSOToken)
function consumeSSOToken(p){
  const sh = _authSheet('AUTH_SSO_TOKENS');
  const vals = sh.getDataRange().getValues();
  const headers = vals[0];
  const tIdx = headers.indexOf('TOKEN');
  const eIdx = headers.indexOf('EMAIL');
  const sIdx = headers.indexOf('SYSTEM_ID');
  const expIdx = headers.indexOf('EXPIRES_AT');
  const usedIdx = headers.indexOf('USED');

  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    if (row[tIdx] === p.token){
      if (row[usedIdx] === true) return { ok:false, error:'Token already used' };
      if (row[sIdx] !== COLLECTION_SYSTEM_ID) return { ok:false, error:'Token not valid for Collection Tracker' };
      if (new Date(row[expIdx]) < new Date()) return { ok:false, error:'Token expired' };

      sh.getRange(i+1, usedIdx+1).setValue(true); // burn single-use
      return _authenticateByEmail(row[eIdx]);
    }
  }
  return { ok:false, error:'Invalid token' };
}

function _authenticateByEmail(email){
  const users = _authReadAll('AUTH_USERS').filter(u => u.EMAIL === email && u.STATUS === 'ACTIVE');
  if (users.length === 0) return { ok:false, error:'No active user for this email' };
  if (users.length > 1) return { ok:false, needLogin:true, email, error:'Multiple accounts share this email — log in with User ID' };

  const match = users[0];
  const access = _authReadAll('AUTH_USER_ACCESS').find(a =>
    a.USER_ID === match.USER_ID && a.SYSTEM_ID === COLLECTION_SYSTEM_ID && a.STATUS === 'ACTIVE'
  );
  if (!access) return { ok:false, error:'No Collection Tracker access for this user' };

  const roles = _authReadAll('AUTH_ROLES');
  const roleCode = (roles.find(r => r.ROLE_ID === access.ROLE_ID) || {}).ROLE_CODE || '';

  const user = {
    id: match.USER_ID, name: match.FULL_NAME, dept: match.DEPARTMENT,
    designation: match.DESIGNATION, email: match.EMAIL, phone: match.MOBILE,
    role: roleCode, photoUrl: match.AVATAR_URL || ''
  };
  return { ok:true, ...( _mkSession(user) ) };
}

/***** WEB APP ENTRY *****/
function doGet(e){
  const t = HtmlService.createTemplateFromFile('Index');
  t.ssoBootstrap = 'null';
  if (e && e.parameter && e.parameter.sso){
    const result = consumeSSOToken({ token: e.parameter.sso });
    t.ssoBootstrap = JSON.stringify(result);
  }
  return t.evaluate()
    .setTitle('Collection Tracker')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(f){
  return HtmlService.createHtmlOutputFromFile(f).getContent();
}

/***** API DISPATCH *****/
function api(op, payload){
  try{
    const fn = OPS[op];
    if (!fn) return { ok:false, error:'Unknown op: '+op };
    const data = fn(payload || {});
    return { ok:true, data };
  }catch(err){
    return { ok:false, error: err.message };
  }
}

function apiBatch(calls){
  return calls.map(c => api(c.op, c.payload));
}

/***** DOMAIN OPS *****/
function _recalcBill(billId){
  const bills = _readAll('BillsMaster');
  const bill = bills.find(b => b.id === billId);
  if (!bill) return;
  const payments = _readAll('PaymentLogs').filter(p => p.billId === billId);
  const paid = payments.reduce((s,p)=> s + (Number(p.amountPaid)||0), 0);
  const balance = Number(bill.billAmount) - paid;
  const status = balance <= 0 ? 'PAID' : (paid > 0 ? 'PARTIAL' : 'PENDING');

  const sh = _sheet('BillsMaster');
  const headers = SCHEMA.BillsMaster;
  sh.getRange(bill._row, headers.indexOf('balanceAmount')+1).setValue(balance);
  sh.getRange(bill._row, headers.indexOf('status')+1).setValue(status);
}

function _configSheet(){ return _sheet('Config_Collection'); }

function _getOrCreateCreditColumn(sh, headers){
  let idx = headers.indexOf('Credit Balance');
  if (idx === -1) {
    idx = headers.length;
    sh.getRange(1, idx+1).setValue('Credit Balance');
  }
  return idx;
}

function _getPartyCredit(party){
  if (!party) return 0;
  const sh = _configSheet();
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const partyIdx = headers.indexOf('Customer / Party Name');
  const creditIdx = headers.indexOf('Credit Balance');
  if (partyIdx === -1 || creditIdx === -1) return 0;
  for (let i = 1; i < data.length; i++){
    if (data[i][partyIdx] === party) return Number(data[i][creditIdx]) || 0;
  }
  return 0;
}

function _consumePartyCredit(party, amount){
  if (!amount || amount <= 0) return;
  const sh = _configSheet();
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const partyIdx = headers.indexOf('Customer / Party Name');
  const creditCol = _getOrCreateCreditColumn(sh, headers);
  for (let i = 1; i < data.length; i++){
    if (data[i][partyIdx] === party){
      const current = Number(data[i][creditCol]) || 0;
      const newBal = Math.max(0, current - amount);
      sh.getRange(i + 1, creditCol + 1).setValue(newBal);
      return;
    }
  }
}

function _addPartyCredit(party, amount){
  if (!amount) return;
  const sh = _configSheet();
  const vals = sh.getDataRange().getValues();
  const headers = vals.length ? vals[0] : [];
  const partyIdx = headers.indexOf('Customer / Party Name');
  if (partyIdx === -1) return;
  const creditIdx = _getOrCreateCreditColumn(sh, headers);
  for (let i=1;i<vals.length;i++){
    if (vals[i][partyIdx] === party){
      const current = Number(vals[i][creditIdx]) || 0;
      sh.getRange(i+1, creditIdx+1).setValue(current + amount);
      return;
    }
  }
  const newRow = new Array(Math.max(headers.length, creditIdx+1)).fill('');
  newRow[partyIdx] = party;
  newRow[creditIdx] = amount;
  sh.appendRow(newRow);
}

function _readTallyPayments(){
  const sh = _ss().getSheetByName('Src_Payments');
  if (!sh) return [];
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const h = vals[0].map(x => String(x).trim());
  const iType = h.indexOf('Type'), iDate = h.indexOf('Date'), iVch = h.indexOf('Voucher Number'),
        iParty = h.indexOf('Party'), iBank = h.indexOf('Bank / Cash'),
        iRef = h.indexOf('Bill-wise Reference (#29)'), iChq = h.indexOf('Cheque / UTR No.'),
        iRem = h.indexOf('Remarks (#21)');
  if (iDate === -1 || iRef === -1) return [];
  const tz = Session.getScriptTimeZone();
  const out = [];
  for (let r = 1; r < vals.length; r++){
    const row = vals[r];
    if (iType > -1 && String(row[iType]).trim() !== 'Receipt') continue;
    const refText = String(row[iRef] || '');
    if (!refText) continue;
    let d = row[iDate];
    if (d instanceof Date) d = isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    refText.split(';').forEach((item, k) => {
      const m = item.match(/Ref\s+(.*?):\s*([0-9.,]+)/i);
      if (!m) return;
      out.push({
        id: 'T' + (r + 1) + '-' + k,
        billId: m[1].trim(),
        party: iParty > -1 ? String(row[iParty] || '') : '',
        paymentDate: String(d || ''),
        amountPaid: Number(m[2].replace(/,/g, '')) || 0,
        mode: iBank > -1 ? String(row[iBank] || '') : '',
        refNo: iVch > -1 ? String(row[iVch] || '') : '',
        chequeNo: iChq > -1 ? String(row[iChq] || '') : '',
        remarks: iRem > -1 ? String(row[iRem] || '') : ''
      });
    });
  }
  return out;
}

function _readLastOrders(party, limit){
  const sh = _ss().getSheetByName('Src_Sales');
  if (!sh || !party) return [];
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const h = vals[0].map(x => String(x).trim());
  const col = name => h.findIndex(x => x.indexOf(name) === 0);
  const iDate = col('Invoice Date'), iInv = col('Invoice Number'), iCust = col('Customer Name'),
        iProd = col('Product Name'), iSku = col('SKU'), iQty = col('Qty'), iUom = col('UOM'),
        iRate = col('Outward Price'), iAmt = col('Invoice Amount');
  if (iInv === -1 || iCust === -1) return [];
  const tz = Session.getScriptTimeZone();
  const target = String(party).trim().toLowerCase();
  const map = {};
  for (let r = 1; r < vals.length; r++){
    const row = vals[r];
    if (String(row[iCust] || '').trim().toLowerCase() !== target) continue;
    const inv = String(row[iInv] || '').trim();
    if (!inv) continue;
    let d = iDate > -1 ? row[iDate] : '';
    if (d instanceof Date) d = isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    if (!map[inv]) map[inv] = { invoiceNo: inv, date: String(d || ''), amount: Number(row[iAmt]) || 0, items: [] };
    map[inv].items.push({
      product: iProd > -1 ? String(row[iProd] || '') : '',
      sku: iSku > -1 ? String(row[iSku] || '') : '',
      qty: iQty > -1 ? Number(row[iQty]) || 0 : 0,
      uom: iUom > -1 ? String(row[iUom] || '') : '',
      rate: iRate > -1 ? Number(row[iRate]) || 0 : 0
    });
  }
  return Object.values(map)
    .sort((a,b) => a.date !== b.date ? (a.date < b.date ? 1 : -1) : (a.invoiceNo < b.invoiceNo ? 1 : -1))
    .slice(0, limit || 3);
}

function _readTallyPaymentsV2(){
  const ss = _ss();
  const sp = ss.getSheetByName('Src_Payments');
  const bm = ss.getSheetByName('BillMaster');
  if (!sp || !bm) return [];
  const tz = Session.getScriptTimeZone();
  const key = v => String(v == null ? '' : v).trim();
  const fmt = d => d instanceof Date ? (isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd')) : key(d);

  // party|ref -> bill numbers (ref = bill-wise id or billNo)
  const bv = bm.getDataRange().getValues();
  const bh = bv[0].map(key);
  const bId = bh.indexOf('id'), bParty = bh.indexOf('party'), bNo = bh.indexOf('billNo'), bType = bh.indexOf('Voucher Type');
  const refMap = {};
  for (let r = 1; r < bv.length; r++){
    const no = key(bv[r][bNo]);
    if (!no || (bType > -1 && key(bv[r][bType]) !== 'Sales')) continue;
    const party = key(bv[r][bParty]);
    [key(bv[r][bId]), no].forEach(ref => {
      if (!ref) return;
      const k = party + '|' + ref;
      if (!refMap[k]) refMap[k] = [];
      if (refMap[k].indexOf(no) === -1) refMap[k].push(no);
    });
  }

  // Voucher details from raw columns A-M: Particulars = bank/cash, Narration = remarks
  const sv = sp.getDataRange().getValues();
  const info = {};
  for (let r = 1; r < sv.length; r++){
    const row = sv[r];
    if (!row[0]) continue;
    info[key(row[5]) + '|' + key(row[0]) + '|' + key(row[6])] = { mode: key(row[8]), remarks: key(row[12]) };
  }

  // Parsed bill-wise lines from columns P-U
  const out = [];
  for (let r = 1; r < sv.length; r++){
    const row = sv[r];
    const party = key(row[15]), typ = key(row[16]);
    if (!party || (typ !== 'Receipt' && typ !== 'Credit Note')) continue;
    const bills = refMap[party + '|' + key(row[20])];
    if (!bills) continue;
    const vno = key(row[17]);
    const det = info[typ + '|' + party + '|' + vno] || {};
    bills.forEach((no, k) => out.push({
      id: 'T' + (r + 1) + '-' + k,
      billId: no,
      party: party,
      paymentDate: fmt(row[19]),
      amountPaid: Number(row[18]) || 0,
      mode: typ === 'Credit Note' ? 'Credit Note' : (det.mode || ''),
      refNo: vno,
      chequeNo: '',
      remarks: det.remarks || ''
    }));
  }
  return out;
}

const OPS = {
  getDoers(){
    return _readDoersFromAuth();
  },

  getBills(p){
    const sh = _ss().getSheetByName('BillMaster');
    if (!sh) return [];
    const vals = sh.getDataRange().getValues();
    const h = vals[0].map(x => String(x).trim());
    const tz = Session.getScriptTimeZone();
    const iNo = h.indexOf('billNo'), iType = h.indexOf('Voucher Type');
    const out = [];
    for (let i = 1; i < vals.length; i++){
      const row = vals[i];
      const no = String(row[iNo] == null ? '' : row[iNo]).trim();
      if (!no || (iType > -1 && String(row[iType]).trim() !== 'Sales')) continue;
      const obj = {};
      h.forEach((k, idx) => {
        if (!k) return;
        let v = row[idx];
        if (v instanceof Date) v = isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        obj[k] = v;
      });
      obj.ref = obj.id;
      obj.id = no;
      obj.creditDays = row[5];     // Column F
      obj.paymentTerms = row[24];  // Column Y
      obj._row = i + 1;
      out.push(obj);
    }
    // Old dues: Tally closing (Dr) not covered by this year's bills -> one "Opening Bal" row per party
    const pb = _ss().getSheetByName('Party Balance');
    if (pb){
      const pv = pb.getDataRange().getValues();
      const billBal = {};
      out.forEach(b => {
        const k = String(b.party || '').trim();
        billBal[k] = (billBal[k] || 0) + (Number(b.balanceAmount) || 0);
      });
      const now = new Date();
      const fyStart = (now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1) + '-04-01';
      for (let i = 1; i < pv.length; i++){
        const party = String(pv[i][0] || '').trim();                       // A: Party
        if (!party || String(pv[i][1]).trim() !== 'Debtor') continue;       // B: Debtor / Creditor
        if (String(pv[i][12]).trim() !== 'Dr') continue;                    // M: Dr / Cr
        const closing = Number(pv[i][11]) || 0;                             // L: Closing balance
        const oldDue = Math.round((closing - (billBal[party] || 0)) * 100) / 100;
        if (oldDue <= 0) continue;
        out.push({
          id: 'OB-' + party, ref: '', billNo: 'Opening Bal', party: party,
          billDate: fyStart, dueDate: fyStart, billAmount: oldDue, balanceAmount: oldDue,
          payAmount: 0, status: 'Overdue', creditDays: '', paymentTerms: '',
          notes: 'Previous year balance', isOpening: true
        });
      }
    }

    if (p && p.party) return out.filter(b => b.party === p.party);
    return out;
  },

  addBill(p){
    const sh = _sheet('BillsMaster');
    const id = _nextId('BillsMaster');
    const billDate = _parseDateParam(p.billDate);
    const dueDate = _parseDateParam(p.dueDate);
    let dueDays = 0;
    if (billDate instanceof Date && dueDate instanceof Date) {
      dueDays = Math.round((dueDate - billDate) / 86400000);
    }
    const billAmount = Number(p.billAmount) || 0;
    const availableCredit = _getPartyCredit(p.party);
    const creditApplied = Math.min(availableCredit, billAmount);
    const balanceAmount = billAmount - creditApplied;
    const status = balanceAmount <= 0 ? 'PAID' : (creditApplied > 0 ? 'PARTIAL' : 'PENDING');
    const row = SCHEMA.BillsMaster.map(k => {
      if (k==='id') return id;
      if (k==='status') return status;
      if (k==='balanceAmount') return balanceAmount;
      if (k==='billAmount') return billAmount;
      if (k==='createdAt') return _now();
      if (k==='createdBy') return p.enteredBy || '';
      if (k==='billDate') return billDate;
      if (k==='dueDate') return dueDate;
      if (k==='dueDays') return dueDays;
      return p[k] || '';
    });
    sh.appendRow(row);
    if (creditApplied > 0){
      _consumePartyCredit(p.party, creditApplied);
      _sheet('PaymentLogs').appendRow(SCHEMA.PaymentLogs.map(k=>{
        if (k==='id') return _nextId('PaymentLogs');
        if (k==='billId') return id;
        if (k==='timestamp') return _now();
        if (k==='amountPaid') return creditApplied;
        if (k==='paymentDate') return _now();
        if (k==='mode') return 'Credit Balance';
        if (k==='remarks') return 'Auto-applied from party credit balance';
        if (k==='enteredBy') return p.enteredBy || '';
        return '';
      }));
    }
    return { id, creditApplied };
  },

  updateBill(p){
    const bills = _readAll('BillsMaster');
    const bill = bills.find(b => b.id === p.id);
    if (!bill) throw new Error('Bill not found');
    const sh = _sheet('BillsMaster');
    const headers = SCHEMA.BillsMaster;
    Object.keys(p).forEach(k=>{
      if (k==='id') return;
      const idx = headers.indexOf(k);
      if (idx>-1) {
        let val = p[k];
        if (k === 'billDate' || k === 'dueDate') val = _parseDateParam(val);
        sh.getRange(bill._row, idx+1).setValue(val);
      }
    });
    if (p.billDate !== undefined || p.dueDate !== undefined) {
      const bDate = p.billDate !== undefined ? _parseDateParam(p.billDate) : new Date(bill.billDate);
      const dDate = p.dueDate !== undefined ? _parseDateParam(p.dueDate) : new Date(bill.dueDate);
      if (bDate instanceof Date && dDate instanceof Date) {
        const dueDays = Math.round((dDate - bDate) / 86400000);
        sh.getRange(bill._row, headers.indexOf('dueDays')+1).setValue(dueDays);
      }
    }
    return { ok:true };
  },

  getPaymentLogs(p){
    let logs = _readTallyPaymentsV2();
    if (p && p.billId) logs = logs.filter(l => l.billId === p.billId);
    return logs;
  },

  addPaymentLog(p){
    if (Number(p.creditUsed) > 0 && p.party) { _consumePartyCredit(p.party, Number(p.creditUsed)); }
    const sh = _sheet('PaymentLogs');
    const id = _nextId('PaymentLogs');
    const row = SCHEMA.PaymentLogs.map(k=>{
      if (k==='id') return id;
      if (k==='timestamp') return _now();
      if (k==='amountPaid') return Number(p.amountPaid) || 0;
      if (k==='paymentDate') return _parseDateParam(p[k]);
      return p[k] || '';
    });
    sh.appendRow(row);
    _recalcBill(p.billId);
    return { id };
  },

  payPartyBulk(p){
    if (Number(p.creditUsed) > 0) { _consumePartyCredit(p.party, Number(p.creditUsed)); }
    const results = [];
    (p.allocations || []).forEach(a => {
      if (!a.amount || Number(a.amount) <= 0) return;
      const sh = _sheet('PaymentLogs');
      const id = _nextId('PaymentLogs');
      const row = SCHEMA.PaymentLogs.map(k=>{
        if (k==='id') return id;
        if (k==='billId') return a.billId;
        if (k==='timestamp') return _now();
        if (k==='amountPaid') return Number(a.amount) || 0;
        if (k==='paymentDate') return _parseDateParam(p.paymentDate);
        if (k==='mode') return a.mode || '';
        if (k==='refNo') return a.refNo || '';
        if (k==='chequeNo') return a.chequeNo || '';
        if (k==='enteredBy') return p.enteredBy || '';
        return '';
      });
      sh.appendRow(row);
      _recalcBill(a.billId);
      results.push({ billId: a.billId, id });
    });
    if (p.leftover && Number(p.leftover) > 0){
      _addPartyCredit(p.party, Number(p.leftover));
    }
    return { count: results.length, leftover: Number(p.leftover) || 0 };
  },

  getFollowupLogs(p){
    let logs = _readAll('FollowupLogs');
    if (p && p.billId) logs = logs.filter(l => l.billId === p.billId);
    return logs;
  },

  addFollowupLog(p){
    const sh = _sheet('FollowupLogs');
    const id = _nextId('FollowupLogs');
    const row = SCHEMA.FollowupLogs.map(k=>{
      if (k==='id') return id;
      if (k==='timestamp') return _now();
      if (k==='plannedDate' || k==='actualDate' || k==='nextFollowupDate') return _parseDateParam(p[k]);
      return p[k] || '';
    });
    sh.appendRow(row);
    return { id };
  },

  getJournals(){
    const sh = _ss().getSheetByName('Src_Journals');
    if (!sh) return [];
    const vals = sh.getDataRange().getValues();
    if (vals.length < 2) return [];
    const h = vals[0].map(x => String(x).trim());
    const iDate = h.indexOf('Date'), iNo = h.indexOf('Voucher No.'), iLed = h.indexOf('Ledger'),
          iGrp = h.indexOf('Group'), iDr = h.indexOf('Debit'), iCr = h.indexOf('Credit'), iNar = h.indexOf('Narration');
    const tz = Session.getScriptTimeZone();
    const fmt = d => d instanceof Date ? (isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd')) : String(d || '');
    const byVch = {};
    for (let r = 1; r < vals.length; r++){
      const row = vals[r];
      const no = String(row[iNo] || '').trim();
      if (!no) continue;
      const k = no + '|' + fmt(row[iDate]);
      if (!byVch[k]) byVch[k] = [];
      byVch[k].push(row);
    }
    const out = [];
    Object.keys(byVch).forEach(k => {
      const lines = byVch[k];
      lines.forEach(row => {
        if (String(row[iGrp]).trim() !== 'Sundry Debtors') return;
        const dr = Number(row[iDr]) || 0, cr = Number(row[iCr]) || 0;
        out.push({
          party: String(row[iLed] || '').trim(),
          date: fmt(row[iDate]),
          voucherNo: String(row[iNo]).trim(),
          type: cr > 0 ? 'Cr' : 'Dr',
          amount: cr > 0 ? cr : dr,
          reason: lines.filter(x => x !== row).map(x => String(x[iLed] || '').trim()).filter(Boolean).join(', '),
          narration: iNar > -1 ? String(row[iNar] || '') : ''
        });
      });
    });
    return out;
  },

  getLastOrders(p){
    return _readLastOrders(p.party, p.limit || 3);
  },

  getConfig(){
    return _readAll('Config_Collection');
  },

  authenticate(p){ return authenticate(p); },
  consumeSSOToken(p){ return consumeSSOToken(p); }
};

/***** DIAGNOSTIC — run this manually from the editor, check Execution log *****/
function _debugGetBills(){
  Logger.log('Active spreadsheet: ' + (_ss() ? _ss().getName() : 'NULL — script is not container-bound'));
  Logger.log('Sheets found: ' + _ss().getSheets().map(s=>s.getName()).join(', '));
  Logger.log('getBills result: ' + JSON.stringify(api('getBills', {})));
}

