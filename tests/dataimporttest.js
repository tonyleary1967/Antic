// Worked examples for the import targets in import-data.js: accounts, terms, contracts, defaults, overheads, payroll,
// funding and stock purchases.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console: Object.assign({}, console, { warn() {} }), Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'import.js', 'import-structure.js', 'import-data.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
let fails = 0, n = 0;
const eq = (name, got, want) => { n++; const ok = typeof want === 'number' ? Math.abs(got - want) < 0.00001 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = (cols, rows, formulas) => ({ columns: cols.split(' '), formulaColumns: formulas || [], rows: (rows || []).map(r => Object.fromEntries(cols.split(' ').map((c, i) => [c, r[i] ?? null]))) });

function workbook() {
  return {
    AccountGroups: tb('GroupID Name Section', [['G01', 'FACILITIES', 'Overheads'], ['G02', 'FIN', 'Finance']]),
    Accounts: tb('AccountID Name GroupID Code', [['A001', 'Rent Expense', 'G01', '7100'], ['A002', 'Bank charges', 'G02']]),
    Sections: tb('Section', [['Cost of sales'], ['Payroll'], ['Overheads'], ['Finance'], ['Other income']]),
    Fx: tb('Currency', [['GBP'], ['USD'], ['Euro']]),
    EntityTypes: tb('TypeID Type Relationship', [['T01', 'Key Account', 'Customer'], ['T05', 'Manufacturer', 'Supplier'], ['T06', 'Overhead', 'Supplier']]),
    Entities: tb('EntityID Name Relationship TypeID Status', [['C001', 'Big Shop', 'Customer', 'T01'], ['V001', 'Landlord Ltd', 'Supplier', 'T06'], ['C002', 'Both Ways', 'Customer', 'T01'], ['V002', 'Both Ways', 'Supplier', 'T05']]),
    TermTypes: tb('TermTypeID TermType', [['TT01', 'Fee'], ['TT02', 'Payment'], ['TT07', 'Currency'], ['TT08', 'Discount'], ['TT09', 'Settlement discount'], ['TT10', 'Rebate'], ['TT11', 'Factoring'], ['TT12', 'Royalty'], ['TT13', 'Interest']]),
    CommercialTerms: tb('TermID TermTypeID AppliesTo Name Description', [['CT001', 'TT02', 'All', 'Payment Terms - 30 days'], ['CT002', 'TT07', 'All', 'Trading currency - GBP'], ['CT003', 'TT02', 'All', 'Payment Terms - 60 days'], ['CT004', 'TT08', 'Customer', 'Trade 5'], ['CT005', 'TT01', 'Customer', 'Listing fee'], ['CT006', 'TT11', 'Customer', 'Factored'], ['CT007', 'TT13', 'Customer', 'Old interest']]),
    TermParameters: tb('TermParamID TermID ParameterName ParameterValue Unit', [['TP0001', 'CT001', 'Days to pay', 30, 'days'], ['TP0002', 'CT002', 'Currency', 'GBP', 'text'], ['TP0003', 'CT003', 'Days to pay', 60, 'days'], ['TP0004', 'CT004', 'Discount', 0.05, '%'], ['TP0005', 'CT005', 'Amount per unit', 0.1, '£'], ['TP0006', 'CT006', 'Advance', 0.8, '%'], ['TP0007', 'CT006', 'Fee', 0.03, '%'], ['TP0008', 'CT007', 'Days to start', 14, 'days']]),
    EntityContracts: tb('ContractTermID EntityID TermID Start End', [['ET0001', 'C001', 'CT001'], ['ET0002', 'C001', 'CT002'], ['ET0003', 'V001', 'CT001']]),
    DefaultTerms: tb('DefaultTermID Relationship TypeID TermID Start End', [['DT001', 'Customer', null, 'CT001']]),
    Overheads: tb('OverheadID Scenario Version AccountID SupplierID Description Frequency StartDate EndDate Amount VatRate Currency PayDays Account', [['OH0001', 'Budget', 'B27', 'A001', 'V001', 'Studio rent', 'Monthly', S('01/01/2027'), null, 1000, 0.2, 'GBP', 0, 'Rent Expense'], ['OH0002', 'Budget', 'B27', 'A002', null, 'Card fees', 'Monthly', S('01/01/2027'), null, 50, 0, 'GBP', 0, 'Bank charges'],
      ['OH0003', 'Forecast', null, 'A002', null, 'Card fees', 'Monthly', S('01/01/2027'), null, 55, 0, 'GBP', 0, 'Bank charges']], ['Account']),
    Employees: tb('EmployeeID Name Role Scenario StartDate EndDate Salary Bonus PensionPct Healthcare OtherBenefit Currency', [['EM001', 'Pat Example', 'Designer', 'All', S('01/02/2025'), null, 30000, null, 0.03, null, null, 'GBP']]),
    Funding: tb('FundingID Scenario Version Source Type Frequency StartDate EndDate Amount InterestPct RepayMonths Description Currency', [['F001', 'Budget', null, 'High Street Bank', 'Loan', 'Lump sum', S('01/03/2027'), null, 80000, 0.075, 36, null, 'GBP']]),
    FundingTypes: tb('Type Meaning', [['Equity', 'x'], ['Loan', 'x'], ['Grant', 'x']]),
    Elements: tb('ElementID Type Name Status Code Stocked AccountID', [['E001', 'Card', 'Board', 'Active', 'CB1'], ['E002', 'Fees', 'Licence', 'Active'], ['E003', 'Card', 'Foil', 'Active']]),
    ElementTypes: tb('Type Stocked AccountID', [['Card', 'Yes'], ['Fees', 'No']]),
    ElementSources: tb('SourceID ElementID SupplierID LeadTime Currency Status', [['ES001', 'E001', 'V002', 10, 'USD', 'Active'], ['ES002', 'E003', 'V001', 5, 'GBP', 'Active'], ['ES003', 'E003', 'V002', 5, 'GBP', 'Active']]),
    StockPurchases: tb('PurchaseID Scenario Version Status OrderDate ElementID SourceID Qty UnitCost Currency DeliveryDate ProductID Ref Note', [['SP0001', 'Actual', null, 'Ordered', S('01/12/2026'), 'E001', 'ES001', 500, 0.2, 'USD', null, null, 'PO1']]),
    Orders: tb('ID', []), Products: tb('ProductID', []), ProductElements: tb('ProductElementID ProductID ElementID', []),
    Imports: tb('ImportID When User Target Source Added Updated Created Status', []), ImportChanges: tb('ChangeID ImportID TableName RecordID Action Before', []), ImportMaps: tb('MapID Name Target Definition', [])
  };
}
const VALUES = { ReportingCurrency: 'GBP', VatRate: 0.2, _PlanStart: S('01/01/2027') };
function storeOf(tables) {
  return { tables, failOn: null,
    async loadTables(names) { const o = {}; for (const x of names) { const t = tables[x]; if (!t) throw new Error('no ' + x); o[x] = { columns: t.columns, formulaColumns: t.formulaColumns, rows: t.rows.map(r => Object.assign({}, r)) }; } return o; },
    async addRows(x, recs) { if (this.failOn === x) throw new Error('Excel is busy'); for (const r of recs) tables[x].rows.push(Object.fromEntries(tables[x].columns.map(c => [c, r[c] ?? null]))); },
    async updateRows(x, key, ch) { for (const c of ch) { const r = tables[x].rows.find(y => y[key] === c.key); if (!r) throw new Error(x + ' ' + c.key); for (const k of Object.keys(c.values)) if (!tables[x].columns.includes(k)) throw new Error('no column ' + k); Object.assign(r, c.values); } },
    async deleteRows(x, key, keys) { tables[x].rows = tables[x].rows.filter(r => !keys.includes(r[key])); },
    async replaceRows(x, recs) { tables[x].rows = recs.map(r => Object.fromEntries(tables[x].columns.map(c => [c, r[c] ?? null]))); },
    async ensureTable(sheet, x, cols) { if (tables[x]) return false; tables[x] = { columns: cols.slice(), formulaColumns: [], rows: [] }; return true; },
    async ensureColumns() { return []; }, async dropEmptyColumns() { return []; }, async tableColumn() { return null; }, async ensureNames() {}, async writeCells() {}, async formatColumns() {},
    async readValues(refs) { return Object.fromEntries(refs.map(r => [r, VALUES[r] ?? null])); } };
}
/** Reads rows (headings first) into a target and checks them */
async function check(key, rows, edit, store) {
  const t = T.IMPORT_TARGETS[key]; store = store || storeOf(workbook());
  const d = await t.load(store), p = T.importRecords(rows, T.guessHeaderRow(rows), false);
  const def = Object.assign({ target: key, dateFormat: 'auto', map: t.guess(p.headers).map }, t.fresh(d)); if (edit) edit(def, d);
  return { c: t.check(p.records, def, d), def, d, store, t };
}
const op = (r, t, what = 'add') => (r.ops.find(o => o.t === t && o[what]) || {})[what];
const snap = s => JSON.stringify(Object.entries(s.tables).filter(([k]) => !/^Imp|^Stock(Rules|Adj)|^OpeningStock|^SourcePrices/.test(k)).map(([k, t]) => [k, t.rows.map(r => JSON.stringify(Object.fromEntries(Object.entries(r).filter(([c, v]) => v !== null && !t.formulaColumns.includes(c))))).sort()]));

(async () => {
  // ---------- accounts ----------
  let { c } = await check('Accounts', [['Account', 'Nominal code', 'Group', 'P&L section'], ['Rent', 7100, 'FACILITIES', 'Overheads'], ['Bank charges', '7900', 'FIN', ''], ['Paper', '5000', 'Materials', 'Cost of Goods Sold'], ['Ink', '5001', 'Materials', ''], ['Current account', '1200', 'Cash', 'Bank'], ['Mystery', '9999', '', ''], ['Odd', '9998', 'Newgroup', '']]);
  const A = c.rows;
  eq('accounts: code 7100 renames Rent Expense', op(A[0], 'Accounts', 'upd').values.Name, 'Rent');
  eq('accounts: matched by name, gets its code', op(A[1], 'Accounts', 'upd').values.Code, '7900');
  eq('accounts: QuickBooks type gives the new group its section', A[2].uses[0].ops[0].add.Section, 'Cost of sales');
  eq('accounts: the second account shares the new group', op(A[3], 'Accounts').GroupID, op(A[2], 'Accounts').GroupID);
  eq('accounts: a bank account is left out', A[4].action, 'skip');
  eq('accounts: no group is a problem', A[5].action, 'error');
  eq('accounts: a new group needs a section', A[6].messages[0].includes('needs a P&L section'), true);
  eq('accounts: one new group in all', c.shared.length, 1);
  ({ c } = await check('Accounts', [['Account', 'Type'], ['Expenses:Travel:Trains', 'Expenses']]));
  eq('accounts: Parent:Child gives name and group', `${op(c.rows[0], 'Accounts').Name}/${c.shared[0].name}`, 'Trains/Travel');
  const grp = [['Account', 'Group', 'P&L section'], ['Bank charges', 'FIN', 'Overheads']];
  ({ c } = await check('Accounts', grp)); eq('accounts: an existing group keeps its section', c.rows[0].action, 'same');
  ({ c } = await check('Accounts', grp, f => { f.moveGroups = true; })); eq('accounts: ... unless asked to move it', op(c.rows[0], 'AccountGroups', 'upd').values.Section, 'Overheads');

  // ---------- terms ----------
  ({ c } = await check('Terms', [['Term', 'Type', 'Parameter', 'Value'], ['Yearly rebate', 'Rebate', 'Rebate', '2.5%'], ['', '', 'Threshold', '£10,000'], ['', '', 'Paid', 'annually'], ['Trade 5', 'Trade discount', 'Discount', 7.5], ['Prompt', 'Settlement discount', 'Discount', '2%'], ['Trade 5b', 'Wibble', '', '1%'], ['Payment Terms - 60 days', 'Discount', '', '5%']]));
  const R = c.rows, pv = (r, name) => (r.ops.filter(o => o.add && o.t === 'TermParameters').map(o => o.add).find(p => p.ParameterName === name) || {}).ParameterValue;
  eq('terms: three lines make one term', R[0].ops.length, 4);
  eq('terms: 2.5% stored as 0.025', pv(R[0], 'Rebate'), 0.025);
  eq('terms: threshold', pv(R[0], 'Threshold'), 10000);
  eq('terms: annually = Yearly', pv(R[0], 'Paid'), 'Yearly');
  eq('terms: an existing term’s value changes', op(R[1], 'TermParameters', 'upd').values.ParameterValue, 0.075);
  eq('terms: a missing needed parameter', R[2].messages.join(), 'Needs Paid within');
  eq('terms: unknown type listed for matching', c.unknown.type.join(), 'Wibble');
  eq('terms: a term’s type can’t change', R[4].action, 'error');
  ({ c } = await check('Terms', [['Term', 'Type', 'Days to pay', 'Counted from', 'Discount (%)'], ['Net 45 EOM', 'Payment', 45, 'EOM', ''], ['Trade 10', 'Discount', '', '', '10%'], ['Payment Terms - 30 days', 'Payment', 30, '', '']]));
  eq('terms: side-by-side parameter columns', `${pv(c.rows[0], 'Days to pay')}/${pv(c.rows[0], 'Counted from')}/${pv(c.rows[1], 'Discount')}`, '45/End of month/0.1');
  eq('terms: a discount is for customers', op(c.rows[1], 'CommercialTerms').AppliesTo, 'Customer');
  eq('terms: no change', c.rows[2].action, 'same');
  ({ c } = await check('Terms', [['Name', 'x'], ['Net 15', 'x'], ['Due on receipt', 'x']]));
  eq('terms: a QuickBooks terms list', c.rows.map(r => pv(r, 'Days to pay')).join(), '15,0');
  ({ c } = await check('Terms', [['Term', 'Type', 'Value'], ['Listing fee', 'Fee', '3%']]));
  eq('terms: fee switches from £ to %, dropping the £', `${op(c.rows[0], 'TermParameters').ParameterName}/${op(c.rows[0], 'TermParameters', 'del').TermParamID}`, 'Share of sales/TP0005');
  ({ c } = await check('Terms', [['Term', 'Type', 'Parameter', 'Value'], ['Factored', 'Factoring', 'Advance', '98%']]));
  eq('terms: advance + stored fee over 100%', (c.rows[0].messages[0] || '').includes('over 100%'), true);

  // ---------- contracts and defaults ----------
  ({ c } = await check('Contracts', [['Customer or supplier', 'Term', 'From', 'To'], ['Big Shop', 'Payment Terms - 60 days', '01/04/2027', ''], ['Landlord Ltd', 'Payment Terms - 60 days', '', ''], ['Both Ways', 'Trade 5', '', ''], ['Nobody', 'Trade 5', '', ''], ['Landlord Ltd', 'Trade 5', '', ''], ['Big Shop', 'Gold', '', '']]));
  const K = c.rows;
  eq('contracts: the old term ends the day before', op(K[0], 'EntityContracts', 'upd').values.End, S('31/03/2027'));
  eq('contracts: the new one starts on its date', op(K[0], 'EntityContracts').Start, S('01/04/2027'));
  eq('contracts: with no date it replaces', op(K[1], 'EntityContracts', 'del').ContractTermID, 'ET0003');
  eq('contracts: a name that is both', K[2].messages[0].includes('say which'), true);
  eq('contracts: unknown name and term', c.unknown.owner.concat(c.unknown.term).join(), 'Nobody,Gold');
  eq('contracts: a customer term on a supplier', K[4].messages[0], 'Trade 5 is for customers');
  ({ c } = await check('Contracts', [['Customer', 'Term', 'From', 'To'], ['Big Shop', 'Payment Terms - 30 days', '', '31/03/2027'], ['Big Shop', 'Payment Terms - 60 days', '01/04/2027', '']]));
  eq('contracts: a dated pair in the file', `${c.counts.update}/${c.counts.add}/${c.counts.error}`, '1/1/0');
  ({ c } = await check('Contracts', [['Customer', 'Term', 'From'], ['Big Shop', 'Payment Terms - 60 days', '01/04/2027'], ['Big Shop', 'Payment Terms - 30 days', '']]));
  eq('contracts: two payment terms on the same dates', c.counts.error, 1);
  ({ c } = await check('Defaults', [['For', 'Type', 'Term'], ['Customers', '', 'Payment Terms - 30 days'], ['Supplier', 'Manufacturer', 'Payment Terms - 60 days'], ['Customer', '', 'Factored'], ['Customer', 'Nope', 'Trade 5']]));
  eq('defaults: already there', c.rows[0].action, 'same');
  eq('defaults: for a supplier type', op(c.rows[1], 'DefaultTerms').TypeID, 'T05');
  eq('defaults: factoring can’t be one', c.rows[2].messages[0], 'Factoring terms can’t be defaults');
  eq('defaults: unknown type', c.unknown.owner.join(), 'Nope');

  // ---------- overheads ----------
  const OH = [['Account', 'Description', 'Supplier', 'Amount', 'Start date', 'End date', 'Frequency', 'VAT rate'], ['7100', 'Studio rent', 'Landlord Ltd', 1100, '01/01/2027', '', 'Monthly', '20%'], ['7100 Rent', 'Storage', 'New Co', '250.00', '15/01/2027', '', 'per quarter', ''], ['Facilities:Bank charges', 'Refund', '', '(12.50)', '01/02/2027', '', '', '0%'], ['Nope', 'x', '', 5, '01/02/2027', '', '', ''], ['7100', 'Bad', '', 'abc', '99/99/2027', '', '', '']];
  const bud = f => { f.fixed.Scenario = 'Budget'; f.fixed.Version = 'b27'; f.createSuppliers = true; };
  ({ c } = await check('Overheads', OH, bud));
  const O = c.rows;
  eq('overheads: the same cost is updated', op(O[0], 'Overheads', 'upd').values.Amount, 1100);
  eq('overheads: only the amount changes', Object.keys(op(O[0], 'Overheads', 'upd').values).join(), 'Amount');
  eq('overheads: "7100 Rent" found by code', op(O[1], 'Overheads').AccountID, 'A001');
  eq('overheads: quarterly, workbook VAT rate', `${op(O[1], 'Overheads').Frequency}/${op(O[1], 'Overheads').VatRate}`, 'Quarterly/0.2');
  eq('overheads: new supplier shared', c.newSuppliers.join(), 'New Co');
  eq('overheads: a credit, 0% VAT, Parent:Child', `${op(O[2], 'Overheads').Amount}/${op(O[2], 'Overheads').VatRate}/${op(O[2], 'Overheads').AccountID}`, '-12.5/0/A002');
  eq('overheads: unknown account', c.unknown.account.join(), 'Nope');
  eq('overheads: bad number and date', O[4].messages.length, 2);
  ({ c } = await check('Overheads', OH)); eq('overheads: the scenario must be chosen', c.counts.error, 5);
  const dates = [S('01/01/2027'), S('01/02/2027'), S('01/03/2027')];
  ({ c } = await check('Overheads', [['Budget 2027'], ['Account', ...dates], ['7100', 1000, 1000, 0], ['Bank charges', '-', 20, 'oops']], bud));
  eq('overheads: a column per month (date headings)', c.rows.filter(r => r.action === 'add').length, 3);
  eq('overheads: each on the 1st', op(c.rows[1], 'Overheads').StartDate, S('01/02/2027'));
  eq('overheads: a bad cell is one problem', c.counts.error, 1);
  eq('months: headings', ['Jan 2027', 'Feb-27', 'mar', '04/2027', '2027-05', 'Total', 'Mayor', 'June'].map(m => T.monthHeading(m, S('01/04/2026'))).map(v => (v ? T.formatDate(v) : '-')).join(), '01/01/2027,01/02/2027,01/03/2027,01/04/2027,01/05/2027,-,-,01/06/2026');
  const one = [['Account', 'Description', 'Supplier', 'Amount', 'Start date', 'Frequency'], ['7100', 'Studio rent', 'Landlord Ltd', 1000, '01/01/2027', 'Monthly']];
  ({ c } = await check('Overheads', one, f => { bud(f); f.replace = true; }));
  eq('overheads: remove only in that scenario and version', c.rows.filter(r => r.action === 'remove').map(r => op(r, 'Overheads', 'del').OverheadID).join(), 'OH0002');
  eq('overheads: calculated columns aren’t kept for undo', 'Account' in op(c.rows.find(r => r.action === 'remove'), 'Overheads', 'del'), false);
  ({ c } = await check('Overheads', one.concat([['Nope', 'x', '', 1, '01/01/2027', '']]), f => { bud(f); f.replace = true; }));
  eq('overheads: nothing is removed while there are problems', `${c.counts.remove}/${c.held}`, '0/true');
  ({ c } = await check('Overheads', [['Account', 'Description', 'Amount', 'Start date'], ['7100', '=1+1', 5, '05/01/2027'], ['7100', '=1+1', 5, '05/01/2027']], bud));
  eq('overheads: two identical costs are two records, and text is never a formula', c.rows.map(r => op(r, 'Overheads').Description).join(), '1+1,1+1');

  // ---------- payroll ----------
  ({ c } = await check('Payroll', [['Employee', 'Job title', 'Salary', 'Hire date', 'Employer pension %'], ['Pat Example', 'Lead designer', 2750, '', '5%'], ['Sam Sample', 'Packer', 2000, '01/06/2027', '']], f => { f.fixed.Per = 'month'; }));
  eq('payroll: a monthly salary × 12', op(c.rows[0], 'Employees', 'upd').values.Salary, 33000);
  eq('payroll: matched by name, start date kept', 'StartDate' in op(c.rows[0], 'Employees', 'upd').values, false);
  eq('payroll: new person gets the default pension', op(c.rows[1], 'Employees').PensionPct, 0.03);
  ({ c } = await check('Payroll', [['Name', 'Salary', 'Start date'], ['Pat Example', 30000, '01/02/2025'], ['Pat Example', 36000, '01/02/2027']]));
  eq('payroll: a second record from a later date', `${c.counts.same}/${c.counts.add}`, '1/1');

  // ---------- funding ----------
  ({ c } = await check('Funding', [['Lender', 'Type', 'Amount', 'Date', 'Interest %', 'Months'], ['High Street Bank', 'Bank loan', 80000, '01/03/2027', 8, ''], ['Angel', 'Shares', '£50,000', '01/05/2027', '', ''], ['Other Bank', 'Loan', 1000, '01/05/2027', '5%', '']], f => { f.fixed.Scenario = 'Budget'; }));
  eq('funding: the loan’s rate changes', op(c.rows[0], 'Funding', 'upd').values.InterestPct, 0.08);
  eq('funding: shares = Equity', op(c.rows[1], 'Funding').Type, 'Equity');
  eq('funding: a new loan needs its months', c.rows[2].action, 'error');

  // ---------- stock purchases ----------
  ({ c } = await check('Purchases', [['Item', 'Supplier', 'Qty', 'Rate', 'Order date', 'PO number', 'Status'], ['CB1', '', 750, '', '01/12/2026', 'PO1', 'Closed'], ['Foil', '', 10, '', '02/12/2026', 'PO2', ''], ['Foil', 'Landlord Ltd', 10, 1.5, '02/12/2026', 'PO2', 'Open'], ['Licence', '', 1, '', '02/12/2026', '', '']], f => { f.fixed.Scenario = 'Actual'; }));
  eq('purchases: matched by reference', `${op(c.rows[0], 'StockPurchases', 'upd').values.Qty}/${op(c.rows[0], 'StockPurchases', 'upd').values.Status}`, '750/Received');
  eq('purchases: two suppliers: say which', c.rows[1].messages[0], 'Foil has 2 suppliers: say which');
  eq('purchases: the source’s currency', `${op(c.rows[2], 'StockPurchases').SourceID}/${op(c.rows[2], 'StockPurchases').Currency}`, 'ES002/GBP');
  eq('purchases: a charge can’t be stock', c.rows[3].action, 'error');

  // ---------- write, import again, undo; and export → import = no change ----------
  const files = {
    Accounts: [[['Account', 'Nominal code', 'Group', 'P&L section'], ['Paper', '5000', 'Materials', 'Cost of sales'], ['Rent', '7100', 'FACILITIES', '']]],
    Terms: [[['Term', 'Type', 'Value'], ['Trade 5', 'Discount', '6%'], ['Listing fee', 'Fee', '3%'], ['Net 14', 'Payment', '']]],
    Contracts: [[['Customer', 'Term', 'From'], ['Big Shop', 'Payment Terms - 60 days', '01/04/2027'], ['Landlord Ltd', 'Payment Terms - 60 days', '']]],
    Defaults: [[['For', 'Type', 'Term'], ['Customer', 'Key Account', 'Trade 5'], ['Customer', '', 'Payment Terms - 60 days']]],
    Overheads: [OH.slice(0, 4), f => { bud(f); f.replace = true; }],
    Payroll: [[['Name', 'Salary', 'Start date'], ['Pat Example', 31000, ''], ['Sam Sample', 24000, '01/06/2027']]],
    Funding: [[['Lender', 'Type', 'Amount', 'Date'], ['Angel', 'Equity', 5000, '01/05/2027']], f => { f.fixed.Scenario = 'Budget'; }],
    Purchases: [[['Item', 'Qty', 'Order date', 'PO number'], ['CB1', 750, '01/12/2026', 'PO1'], ['CB1', 100, '05/12/2026', 'PO9']], f => { f.fixed.Scenario = 'Actual'; }]
  };
  for (const [key, [rows, edit]] of Object.entries(files)) {
    const store = storeOf(workbook()); await T.IMPORT_TARGETS[key].load(store);   // opening adds Antic’s standard term types: not part of the import
    const before = snap(store);
    const a = await check(key, rows, edit, store);
    eq(`${key}: no problems`, a.c.rows.flatMap(r => r.messages).join('; '), '');
    const r = await a.t.run(store, a.c, a.def, a.d, 'test');
    const b = await check(key, rows, edit, store);
    eq(`${key}: the same file again changes nothing`, b.c.counts.add + b.c.counts.update + b.c.counts.remove, 0);
    const u = await T.undoImport(store, r.importId);
    eq(`${key}: undo puts everything back (${u.removed} removed, ${u.restored} restored)`, snap(store) === before, true);
    await T.writeImportSheet(store, key, a.d, true);
    const back = await T.readImportSheet(store, key), e = await check(key, back, null, store);
    eq(`${key}: export and import back = no change`, `${e.c.counts.add + e.c.counts.update + e.c.counts.error + e.c.counts.remove}/${e.c.counts.same > 0}`, '0/true');
  }
  // an account this import added, since used by an overhead, survives the undo (and so does its group)
  let s = storeOf(workbook()), a = await check('Accounts', files.Accounts[0], null, s), r = await a.t.run(s, a.c, a.def, a.d, 'x');
  s.tables.Overheads.rows.push({ OverheadID: 'OH0009', AccountID: s.tables.Accounts.rows.find(q => q.Name === 'Paper').AccountID });
  await T.undoImport(s, r.importId);
  eq('undo keeps an account now in use, and its group', `${s.tables.Accounts.rows.some(q => q.Name === 'Paper')}/${s.tables.AccountGroups.rows.some(q => q.Name === 'Materials')}`, 'true/true');
  // a write that fails part-way is logged, so it can be undone
  s = storeOf(workbook()); const was = snap(s); a = await check('Overheads', OH.slice(0, 4), bud, s); s.failOn = 'Overheads';
  let msg = ''; try { await a.t.run(s, a.c, a.def, a.d, 'x'); } catch (e) { msg = e.message; }
  eq('a part-written import says which to undo', msg.includes('undo IMP001'), true);
  s.failOn = null; await T.undoImport(s, 'IMP001'); eq('... and undoing it puts everything back', snap(s) === was, true);

  console.log(fails ? `${fails} of ${n} fail` : `${n} examples pass`);
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); console.log('1 fail'); process.exit(1); });
