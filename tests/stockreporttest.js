// Worked examples for stock step 2: stock purchases and opening stock in the Ledger, FIFO allocation of orders,
// price breaks on order-specific purchases, the balance check, and the report sheets' Stock lines.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'ledger.js', 'analysis.js', 'report-sheets.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

// V1: UK, GBP, 30 days. V2: overseas, USD (0.8), 10% import duty.
// E1 from S1: breaks 1+ £2.00, 1000+ £1.50 (lead 10 days). E2 from S2: 1 USD (lead 20 days). P1 = 1 x E1 + 2 x E2.
function tables(extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' },
      { EntityID: 'V001', Name: 'UK Printer', Relationship: 'Supplier', TypeID: 'T05', PaymentDays: 30 },
      { EntityID: 'V002', Name: 'Far East', Relationship: 'Supplier', TypeID: 'T08' }]),
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT15', TermType: 'Import duty' }]),
    CommercialTerms: tb([{ TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'DUTY', TermTypeID: 'TT15', Name: 'Duty 10%' }]),
    TermParameters: tb([{ TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'DUTY', ParameterName: 'Duty', ParameterValue: 0.1, Unit: '%' }, { TermID: 'DUTY', ParameterName: 'Days to pay', ParameterValue: 0, Unit: 'days' }]),
    EntityContracts: tb([{ EntityID: 'V001', TermID: 'P30' }, { EntityID: 'V002', TermID: 'DUTY' }]),
    DefaultTerms: tb([]),
    AppliedFx: tb([{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'USD', RatetoGBP: 0.8 }]),
    Products: tb([{ ProductID: 'P1', SKU: 'FLT-0001', Name: 'Flat card' }]),
    Elements: tb([{ ElementID: 'E1', Name: 'Card' }, { ElementID: 'E2', Name: 'Envelope' }]),
    ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', QtyPerProduct: 1, SourceID: 'S1' }, { ProductID: 'P1', ElementID: 'E2', QtyPerProduct: 2, SourceID: 'S2' }]),
    ElementSources: tb([{ SourceID: 'S1', ElementID: 'E1', SupplierID: 'V001', Currency: 'GBP', LeadTime: 10, Q1: 1, CostQ1: 2, Status: 'Active' },
      { SourceID: 'S2', ElementID: 'E2', SupplierID: 'V002', Currency: 'USD', LeadTime: 20, Q1: 1, CostQ1: 1, Status: 'Active' }]),
    SourcePrices: tb([{ PriceID: 'PB1', SourceID: 'S1', MinQty: 1, Cost: 2 }, { PriceID: 'PB2', SourceID: 'S1', MinQty: 1000, Cost: 1.5 }, { PriceID: 'PB3', SourceID: 'S2', MinQty: 1, Cost: 1 }]),
    OpeningStock: tb([{ OpeningID: 'OS1', ElementID: 'E1', Qty: 100, UnitCost: 1, Currency: 'GBP' }]),
    StockPurchases: tb([
      { PurchaseID: 'SP1', Scenario: 'Budget', ElementID: 'E1', SourceID: 'S1', Qty: 1000, OrderDate: S('10/01/2027'), Status: 'Ordered' },     // due 20/01, break 1000+ £1.50
      { PurchaseID: 'SP2', Scenario: 'All', ElementID: 'E2', SourceID: 'S2', Qty: 500, OrderDate: S('01/02/2027'), Status: 'Ordered' }]),     // due 21/02, 0.80 + 10% duty
    Orders: tb([
      order({ ID: 'O1', Quantity: 300, 'Shipment Date': S('01/02/2027') }),
      order({ ID: 'O2', Quantity: 500, 'Shipment Date': S('01/03/2027') }),
      order({ ID: 'O3', Quantity: 100, 'Shipment Date': S('01/03/2027'), Fulfil: 'Order' }),
      order({ ID: 'O4', Quantity: 100, 'Shipment Date': S('01/03/2027'), Status: 'Ordered', RepCat: 'Forecast', Version: 'F' }),
      order({ ID: 'O5', Quantity: 50, 'Shipment Date': S('01/04/2027'), Type: 'Return' })]),
    Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]),
    Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Forecast' }, { Scenario: 'Actual' }])
  }, extra);
}
function order(o) {
  return Object.assign({ ID: 'O1', 'Order Date': S('01/01/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Customer: 'Shop',
    'Product ID': 'P1', 'Product Ordered': 'Flat card', 'Order Value': 1000, 'Order Cost': 0, 'Customer Settlement Date': S('01/06/2027'), 'Entry Status': 'Active' }, o,
    { 'Purchase Inv date': o['Shipment Date'] });
}
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0.2, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP', OPENING_BANK: 0 };
const build = (t = tables(), v = values) => T.buildLedger({ tables: t, values: v }).rows;
const sum = (rows, f, field = 'Amount') => rows.filter(f).reduce((s, r) => s + r[field], 0);
const months = T.monthsBetween(values._PlanStart, values.Plan_End);
const fx = T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'USD', RatetoGBP: 0.8 }]);
const gbp = rs => T.convertLedger(rs, fx, 'GBP', 'GBP');

// ---------- step 4: stock measures (GBP; USD at 0.8) ----------
let rows = build();
const ctxR = { openingBank: { Base: 0 }, fx, baseCurrency: 'GBP' };
const rep = (measures, extra = {}) => T.runReport(rows, Object.assign({ measures, filters: { Case: 'Base', Scenario: 'Budget', Version: 'B' }, by: null,
  window: { from: S('01/01/2027'), to: S('01/12/2027'), grain: 'month' } }, extra), ctxR);
let r = rep(['stockValue', 'stockBought', 'costFromStock', 'costBought', 'unitsFromStock', 'unitsBought', 'shareFromStock', 'volumeSaving', 'capitalTied', 'slowStock', 'stockDays', 'stockTurn']);
const W = ms => r.total[ms].whole, M = (ms, i) => r.total[ms].per[i];
eq('stock value end of January (100 + 1500)', M('stockValue', 0), 1600);
eq('stock value end of Feb (1600 - 400 + 440)', M('stockValue', 1), 1640);
eq('stock value at the end (= balance sheet)', W('stockValue'), 450);
eq('stock bought in the year (1500 + 400 + 40 duty)', W('stockBought'), 1940);
eq('cost of sales from stock (400 + 1190)', W('costFromStock'), -1590);
eq('units from stock (O1 300 card; O2 500 card + 500 envelopes)', W('unitsFromStock'), 1300);
// bought: O1 E2 600, O2 E2 500, O3 E1 100 + E2 200; the O5 return reverses 50 E1 + 100 E2
eq('units bought for orders (600 + 500 + 300 - 150)', W('unitsBought'), 1250);
eq('share of units from stock', W('shareFromStock'), 1300 / 2550);
// SP1: 1000 at the 1000+ break £1.50 instead of £2.00 = £500 saved; orders bought below the break save nothing
eq('volume saving', W('volumeSaving'), 500);
eq('volume saving in January (SP1 delivered 20/01)', M('volumeSaving', 0), 500);
// capital tied up: end of January = stock 1600 - owed to UK Printer 1800 (with VAT, paid in Feb) = -200
eq('capital tied up end of January (stock less owed)', M('capitalTied', 0), 1600 - 1800);
eq('capital tied up end of Feb (UK Printer paid in Feb; Far East has no term, so paid on delivery)', M('capitalTied', 1), 1640);
// slow-moving: at the end of December, E1 (300 left) was last used 1 March: unused for 3 months
eq('slow-moving stock at the end', W('slowStock'), 450);
eq('nothing slow at the end of March', M('slowStock', 2), 0);
// days of cover in December: stock 450 / (December cost of sales / 31): December has no sales, so none
eq('no cover figure without cost of sales', M('stockDays', 11), null);
r = rep(['stockValue', 'costOfSales', 'stockDays', 'stockTurn'], { window: { from: S('01/03/2027'), to: S('01/03/2027'), grain: 'month' } });
const cosMar = -r.total.costOfSales.whole;
eq('days of cover in March = stock / (cost of sales / 31)', r.total.stockDays.whole, r.total.stockValue.whole / (cosMar / 31));
eq('stock turn in March = cost of sales / stock', r.total.stockTurn.whole, cosMar / r.total.stockValue.whole);
// by element
r = rep(['stockValue', 'costFromStock', 'unitsFromStock'], { by: 'Element', window: { from: S('01/01/2027'), to: S('01/12/2027'), grain: 'total' } });
const row = k => r.rows.find(x => x.key === k);
eq('by element: Card stock left (300 x 1.50)', row('Card').values.stockValue.whole, 450);
eq('by element: Envelope used up', row('Envelope').values.stockValue.whole, 0);
eq('by element: Card units from stock (300 + 500)', row('Card').values.unitsFromStock.whole, 800);
// a case switching stock off: everything bought for orders, no stock rows in the plan
const caseRows = T.buildLedger({ tables: tables(), values: Object.assign({}, values, { 'Stock|Purchases': 0 }) }, { caseName: 'No stock' }).rows;
eq('case Stock|Purchases = 0: no Budget stock purchases', caseRows.filter(x => x.Scenario === 'Budget' && x.Line === 'Stock purchases').length, 0);
eq('case Stock|Purchases = 0: All-scenario purchase kept in Actual', caseRows.filter(x => x.Scenario === 'Actual' && x.Line === 'Stock purchases').length > 0, true);
eq('case: balance check', T.ledgerBalances(gbp(caseRows), 'Budget', 'B', months, 0, 'No stock').filter(b => Math.abs(b.check) > 0.01).length, 0);
console.log(fails ? `${fails} FAILED` : 'all passed');