// Worked examples for stock step 3: replenishment rules planned at Build model.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'ledger.js', 'analysis.js', 'report-sheets.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const D = x => T.formatDate(x);
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

// One element E1 (card), from S1: lead 30 days, breaks 1+ Â£2.00, 500+ Â£1.50 (minimum order 1 here), UK supplier paid 30 days.
// A second, faster but dearer source S2: lead 5 days, Â£3.00, minimum order 200.
// Product P1 = 2 x E1. Budget orders: 100 units of P1 (200 E1) on the 15th of every month, Jan-Dec 2027.
function tables(rules, extra = {}) {
  const orders = [];
  for (let m = 1; m <= 12; m++) orders.push({ ID: 'O' + m, 'Order Date': S(`01/${String(m).padStart(2, '0')}/2027`), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C1', Customer: 'Shop',
    'Product ID': 'P1', 'Product Ordered': 'Card', Quantity: 100, 'Order Value': 1000, 'Order Cost': 0, 'Shipment Date': S(`15/${String(m).padStart(2, '0')}/2027`), 'Customer Settlement Date': S(`15/${String(m).padStart(2, '0')}/2027`), 'Entry Status': 'Active' });
  return Object.assign({
    Entities: tb([{ EntityID: 'C1', Name: 'Shop', Relationship: 'Customer' }, { EntityID: 'V1', Name: 'UK Printer', Relationship: 'Supplier', PaymentDays: 30 }, { EntityID: 'V2', Name: 'Fast Printer', Relationship: 'Supplier' }]),
    AppliedFx: tb([{ Curr: 'GBP', RatetoGBP: 1 }]),
    Products: tb([{ ProductID: 'P1', Name: 'Card' }]), Elements: tb([{ ElementID: 'E1', Name: 'Card stock' }]),
    ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', QtyPerProduct: 2, SourceID: 'S2' }]),
    ElementSources: tb([{ SourceID: 'S1', ElementID: 'E1', SupplierID: 'V1', Currency: 'GBP', LeadTime: 30, Status: 'Active' },
      { SourceID: 'S2', ElementID: 'E1', SupplierID: 'V2', Currency: 'GBP', LeadTime: 5, Status: 'Active' }]),
    SourcePrices: tb([{ PriceID: 'a', SourceID: 'S1', MinQty: 1, Cost: 2 }, { PriceID: 'b', SourceID: 'S1', MinQty: 500, Cost: 1.5 }, { PriceID: 'c', SourceID: 'S2', MinQty: 200, Cost: 3 }]),
    OpeningStock: tb([{ OpeningID: 'OS1', ElementID: 'E1', Qty: 300, UnitCost: 1, Currency: 'GBP' }]),
    StockPurchases: tb([]), StockRules: tb(rules),
    Orders: tb(orders), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]),
    Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Forecast' }, { Scenario: 'Actual' }])
  }, extra);
}
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const build = t => T.buildLedger({ tables: t, values });
const months = T.monthsBetween(values._PlanStart, values.Plan_End);
const bought = rows => -rows.filter(r => r.Line === 'Product cost' && r.Account !== 'From stock').reduce((s, r) => s + r.Amount, 0);
const fromStock = rows => -rows.filter(r => r.Account === 'From stock').reduce((s, r) => s + r.Amount, 0);
const balOK = rows => T.ledgerBalances(rows, 'Budget', 'B', months, 0).filter(b => Math.abs(b.check) > 0.01).length;
// Supply "Stock" with no opening stock, no purchases and no rules: the shortfall must be replenished (planned)
// ---------------- cost of sales by type and nominal code ----------------
const sum = (rows, f = 'Amount') => rows.reduce((s, r) => s + (Number(r[f]) || 0), 0);
const groups0 = [{ GroupID: 'G01', Name: 'COGS', Section: 'Cost of sales' }, { GroupID: 'G02', Name: 'COGS-DEL', Section: 'Cost of sales' }, { GroupID: 'G03', Name: 'COGS-LAB', Section: 'Cost of sales' },
  { GroupID: 'G04', Name: 'COGS-MAT', Section: 'Cost of sales' }, { GroupID: 'G05', Name: 'PROF_FEES', Section: 'Overheads' }];
const accounts0 = [{ AccountID: 'A001', Name: 'Accountancy', GroupID: 'G05' }];
const types0 = [{ Type: 'Card' }, { Type: 'Envelope' }, { Type: 'Licence Fee' }, { Type: 'Finish', AccountID: 'A001' }];
const plan = T.cogsSetupPlan({ AccountGroups: groups0, Accounts: accounts0, ElementTypes: types0 });
eq('plan: renames 3 old groups', plan.renames.map(r => r.from + '>' + r.values.Name).join('; '), 'COGS-MAT>Direct product costs; COGS-DEL>Packaging and freight; COGS-LAB>Direct production costs');
eq('plan: adds 2 groups', plan.groups.map(g => g.GroupID + ' ' + g.Name).join('; '), 'G06 Direct sales costs; G07 Fees and licensing');
eq('plan: adds 5 accounts with codes', plan.accounts.map(a => a.AccountID + ' ' + a.Code).join(','), 'A002 5000,A003 5100,A004 5200,A005 5300,A006 5400');
eq('plan: type defaults (Finish already set, left alone)', plan.typeDefaults.map(x => x.key + '=' + x.values.AccountID).join(','), 'Card=A002,Envelope=A003,Licence Fee=A005');
// apply it
const groups = groups0.map(g => Object.assign({}, g, (plan.renames.find(r => r.key === g.GroupID) || {}).values)).concat(plan.groups);
const accounts = accounts0.concat(plan.accounts);
const etypes = types0.map(t => Object.assign({}, t, (plan.typeDefaults.find(x => x.key === t.Type) || {}).values));
const again = T.cogsSetupPlan({ AccountGroups: groups, Accounts: accounts, ElementTypes: etypes });
eq('plan run twice: nothing more to do', again.lines.length, 0);

// Product P2 = 2 x E1 (Card) + 1 x E2 (Envelope, its own source S3 at £0.10) + 1 x E3 (Licence Fee, element override to a second fees code)
function ct(extra = {}) {
  const t = tables([]);
  t.OpeningStock = tb([]);
  t.Elements.rows[0].Type = 'Card';
  t.Elements.rows.push({ ElementID: 'E2', Name: 'Envelope C6', Type: 'Envelope' }, { ElementID: 'E3', Name: 'Character licence', Type: 'Licence Fee', AccountID: 'A099' });
  t.ElementSources.rows.push({ SourceID: 'S3', ElementID: 'E2', SupplierID: 'V1', Currency: 'GBP', LeadTime: 0, Status: 'Active' }, { SourceID: 'S4', ElementID: 'E3', SupplierID: 'V1', Currency: 'GBP', LeadTime: 0, Status: 'Active' });
  t.SourcePrices.rows.push({ PriceID: 'd', SourceID: 'S3', MinQty: 1, Cost: 0.1 }, { PriceID: 'e', SourceID: 'S4', MinQty: 1, Cost: 0.25 });
  t.Products.rows.push({ ProductID: 'P2', Name: 'Card set' });
  t.ProductElements.rows.push({ ProductID: 'P2', ElementID: 'E1', QtyPerProduct: 2, SourceID: 'S2' }, { ProductID: 'P2', ElementID: 'E2', QtyPerProduct: 1, SourceID: 'S3' }, { ProductID: 'P2', ElementID: 'E3', QtyPerProduct: 1, SourceID: 'S4' });
  t.Orders.rows.forEach(o => { o['Product ID'] = 'P2'; });
  t.AccountGroups = tb(groups); t.Accounts = tb(accounts.concat([{ AccountID: 'A099', Name: 'Character royalties', Code: '5310', GroupID: 'G07' }])); t.ElementTypes = tb(etypes);
  return Object.assign(t, extra);
}
r = build(ct());
const jan = r.rows.filter(x => x.Scenario === 'Budget' && x.SourceID === 'O1' && x.Section === 'Cost of sales');
const by = f => { const m = {}; for (const x of jan) if (x.Amount) m[x[f]] = Math.round(((m[x[f]] || 0) + x.Amount) * 100) / 100; return m; };
eq('Jan: Direct product costs (200 cards at £3)', by('Line')['Direct product costs'], -600);
eq('Jan: Packaging and freight (100 envelopes at £0.10)', by('Line')['Packaging and freight'], -10);
eq('Jan: Fees and licensing (element override)', by('Line')['Fees and licensing'], -25);
eq('Jan: account labels', Object.keys(by('Account')).sort().join(' | '), '5000 · Materials and bought-in product | 5100 · Packaging, freight and postage | 5310 · Character royalties');
eq('Jan: no "Product cost" line any more', jan.some(x => x.Line === 'Product cost'), false);
eq('Jan: Supply bought for order', [...new Set(jan.map(x => x.Supply))].join(','), 'Bought for order');
eq('Jan: total unchanged by the split', sum(jan), -635);
eq('balance check', balOK(r.rows), 0);
// from stock: opening stock of cards
r = build(ct({ OpeningStock: tb([{ OpeningID: 'OS1', ElementID: 'E1', Qty: 300, UnitCost: 1, Currency: 'GBP' }]) }));
const janS = r.rows.filter(x => x.Scenario === 'Budget' && x.SourceID === 'O1' && x.Supply === 'From stock');
eq('from stock: line is the type', janS.map(x => x.Line).join(','), 'Direct product costs');
eq('from stock: account is the code', janS[0].Account, '5000 · Materials and bought-in product');
const rr = T.runReport(r.rows, { measures: ['costFromStock', 'costBought', 'unitsFromStock', 'cosPctSales', 'costOfSales'], filters: { Case: 'Base', Scenario: 'Budget', Version: 'B' }, by: null,
  window: { from: S('01/01/2027'), to: S('01/01/2027'), grain: 'total' } }, { openingBank: { Base: 0 }, fx: T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }]), baseCurrency: 'GBP' });
eq('measure: cost from stock £200', rr.total.costFromStock.whole, -200);
eq('measure: bought for orders £35', rr.total.costBought.whole, -35);
eq('measure: units from stock 200', rr.total.unitsFromStock.whole, 200);
eq('measure: cost of sales % of revenue (235 / 1000)', rr.total.cosPctSales.whole, 0.235);
const rt = T.runReport(r.rows, { measures: ['costOfSales', 'cosPctSales'], filters: { Case: 'Base', Scenario: 'Budget', Version: 'B', Section: ['Cost of sales'] }, by: 'Line',
  window: { from: S('01/01/2027'), to: S('01/01/2027'), grain: 'total' } }, { openingBank: { Base: 0 }, fx: T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }]), baseCurrency: 'GBP' });
eq('by type: % of revenue uses the whole revenue', rt.rows.find(x => x.key === 'Packaging and freight').values.cosPctSales.whole, 0.01);
// no cost of sales accounts set up (older workbook): everything in "Direct product costs", no account
r = build(ct({ AccountGroups: tb(groups0), Accounts: tb(accounts0), ElementTypes: tb(types0) }));
const janO = r.rows.filter(x => x.Scenario === 'Budget' && x.SourceID === 'O1' && x.Section === 'Cost of sales');
eq('not set up: one line "Direct product costs"', [...new Set(janO.map(x => x.Line))].join(','), 'Direct product costs');
eq('not set up: no account', janO.every(x => !x.Account), true);
eq('not set up: total the same', sum(janO), -635);
// old Ledger rows (before Supply): measures still work
const old = [{ Scenario: 'Budget', Version: 'B', Case: 'Base', Section: 'Cost of sales', Line: 'Product cost', Account: 'From stock', Period: S('01/01/2027'), Amount: -50, Quantity: 5 },
  { Scenario: 'Budget', Version: 'B', Case: 'Base', Section: 'Cost of sales', Line: 'Product cost', Account: null, Period: S('01/01/2027'), Amount: -20, Quantity: 2 }];
const ro = T.runReport(old, { measures: ['costFromStock', 'costBought'], filters: { Case: 'Base', Scenario: 'Budget', Version: 'B' }, by: null, window: { from: S('01/01/2027'), to: S('01/01/2027'), grain: 'total' } }, { openingBank: { Base: 0 }, fx: T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }]), baseCurrency: 'GBP' });
eq('old ledger: from stock', ro.total.costFromStock.whole, -50);
eq('old ledger: bought', ro.total.costBought.whole, -20);
// P&L sheet: cost of sales lines in the groups' order
r = build(ct());
const sheets = T.reportSheets(r.rows, values, 'x', { cogsOrder: T.cogsLineOrder(groups) });
const pl = sheets[0].grid.map(row => row[0]).filter(x => typeof x === 'string');
const i1 = pl.findIndex(x => /Direct product costs/.test(x)), i2 = pl.findIndex(x => /Packaging and freight/.test(x)), i3 = pl.findIndex(x => /Fees and licensing/.test(x));
eq('P&L: types in the groups order', i1 >= 0 && i1 < i2 && i2 < i3, true);
console.log(fails ? fails + ' FAILED' : 'all passed');
