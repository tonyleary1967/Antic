// Worked examples for stock step 3: replenishment rules planned at Build model.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'ledger.js', 'analysis.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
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
const bought = rows => -rows.filter(r => !!r.Supply && r.Supply !== 'From stock').reduce((s, r) => s + r.Amount, 0);
const fromStock = rows => -rows.filter(r => r.Supply === 'From stock').reduce((s, r) => s + r.Amount, 0);
const balOK = rows => T.ledgerBalances(rows, 'Budget', 'B', months, 0).filter(b => Math.abs(b.check) > 0.01).length;
// Supply "Stock" with no opening stock, no purchases and no rules: the shortfall must be replenished (planned)
// ---------------- stock-takes and adjustments ----------------
// Actual orders: 100 x P1 (200 E1) shipping 15/01 and 15/02/2027; opening stock 300 E1 at £1.
const actualOrders = ['01', '02'].map(m => ({ ID: 'A' + m, 'Order Date': S(`01/${m}/2027`), Type: 'Sale', Status: 'Actual', RepCat: 'Actual', 'Customer ID': 'C1', Customer: 'Shop',
  'Product ID': 'P1', 'Product Ordered': 'Card', Quantity: 100, 'Order Value': 1000, 'Order Cost': 0, 'Shipment Date': S(`15/${m}/2027`), 'Customer Settlement Date': S(`15/${m}/2027`), 'Entry Status': 'Active' }));
function at(adjs, extra = {}) {
  const t = tables([], extra);
  t.Orders.rows.push(...actualOrders.map(o => Object.assign({}, o)));
  t.StockAdjustments = tb(adjs);
  return t;
}
const adjRows = (rows, sc) => rows.filter(r => r.Line === 'Stock adjustments' && (!sc || r.Scenario === sc));
const sum = (rows, f = 'Amount') => rows.reduce((s, r) => s + r[f], 0);
const balAct = rows => T.ledgerBalances(rows, 'Actual', '', months, 0).filter(b => Math.abs(b.check) > 0.01).length;
const cnt = (id, date, q, more = {}) => Object.assign({ AdjustmentID: id, Date: S(date), Kind: 'Count', ElementID: 'E1', CountedQty: q, Reason: 'Stock-take' }, more);
const adj = (id, date, q, reason, more = {}) => Object.assign({ AdjustmentID: id, Date: S(date), Kind: 'Adjust', ElementID: 'E1', Qty: q, Reason: reason }, more);

// 1 count below book: Actual book 100 (300 - 200), counted 80: -20 at £1. Forecast (default "Actual and Forecast") has no
//   orders, so its book is 300 and the count takes it to 80: -220. Budget is untouched.
r = build(at([cnt('SA1', '31/01/2027', 80)]));
eq('count loss: Actual -£20', sum(adjRows(r.rows, 'Actual')), -20);
eq('count loss: Actual units -20', sum(adjRows(r.rows, 'Actual'), 'Quantity'), -20);
eq('count loss: Forecast reset to the count (-220)', sum(adjRows(r.rows, 'Forecast')), -220);
eq('count loss: Budget untouched', adjRows(r.rows, 'Budget').length, 0);
eq('count loss: section Cost of sales', adjRows(r.rows, 'Actual')[0].Section, 'Cost of sales');
eq('count loss: reason in Adjustment', adjRows(r.rows, 'Actual')[0].Adjustment, 'Stock-take');
eq('count loss: balance check', balAct(r.rows), 0);
// after the count 80 are left, so February's 200 takes 80 from stock and buys 120
const feb = r.rows.filter(x => x.Scenario === 'Actual' && x.SourceID === 'A02');
eq('after count: Feb from stock £80', -sum(feb.filter(x => x.Supply === 'From stock')), 80);
eq('after count: Feb buys 120 units', sum(feb.filter(x => !!x.Supply && x.Supply !== 'From stock'), 'Quantity'), 120);
eq('result: book 100, counted 80', r.adjustments.find(x => x.scenario === 'Actual').book + '/' + r.adjustments.find(x => x.scenario === 'Actual').counted, '100/80');

// 2 count above book, Actual only: +50 at the latest lot cost (£1)
r = build(at([cnt('SA1', '31/01/2027', 150, { Scenario: 'Actual' })]));
eq('count gain: +£50', sum(adjRows(r.rows)), 50);
eq('count gain: Actual only', adjRows(r.rows, 'Forecast').length, 0);
const feb2 = r.rows.filter(x => x.Scenario === 'Actual' && x.SourceID === 'A02');
eq('after gain: Feb from stock £150', -sum(feb2.filter(x => x.Supply === 'From stock')), 150);
eq('count gain: balance check', balAct(r.rows), 0);
// 3 a gain at its own unit cost
r = build(at([cnt('SA1', '31/01/2027', 150, { Scenario: 'Actual', UnitCost: 2, Currency: 'GBP' })]));
eq('gain at own cost £2: +£100', sum(adjRows(r.rows)), 100);

// 4 an adjustment: 30 damaged on 10/01 (before January's shipment)
r = build(at([adj('SA2', '10/01/2027', -30, 'Damaged', { Scenario: 'Actual' })]));
eq('damaged: -£30', sum(adjRows(r.rows)), -30);
eq('damaged: reason', adjRows(r.rows)[0].Adjustment, 'Damaged');
eq('damaged: Jan still all from stock (270 held)', -sum(r.rows.filter(x => x.Scenario === 'Actual' && x.SourceID === 'A01' && x.Supply === 'From stock')), 200);
eq('damaged: Feb from stock 70', -sum(r.rows.filter(x => x.Scenario === 'Actual' && x.SourceID === 'A02' && x.Supply === 'From stock')), 70);
// 5 more than held: capped, with a warning
r = build(at([adj('SA2', '10/01/2027', -500, 'Lost or stolen', { Scenario: 'Actual' })]));
eq('over-loss capped at 300 held', sum(adjRows(r.rows), 'Quantity'), -300);
eq('over-loss: warning', r.warnings.some(w => w.includes('SA2')), true);

// 6 a purchase entered late (delivered 20/01, 100 at £1.50): the count still holds stock to 150, and the loss is
//   the oldest lots first (the opening stock's 100 left at £1): 50 at £1
const late = { StockPurchases: tb([{ PurchaseID: 'SP1', Scenario: 'Actual', Status: 'Received', OrderDate: S('05/01/2027'), DeliveryDate: S('20/01/2027'), ElementID: 'E1', SourceID: 'S1', Qty: 100, UnitCost: 1.5 }]) };
r = build(at([cnt('SA1', '31/01/2027', 150, { Scenario: 'Actual' })], late));
eq('late purchase: book 200', r.adjustments[0].book, 200);
eq('late purchase: loss FIFO 50 at £1', sum(adjRows(r.rows)), -50);
eq('late purchase: Feb from stock 150 (50 at £1 + 100 at £1.50)', -sum(r.rows.filter(x => x.Scenario === 'Actual' && x.SourceID === 'A02' && x.Supply === 'From stock')), 50 + 150);

// 7 a count on a shipment day is after the shipment (close of day): book 100, counted 100, no row
r = build(at([cnt('SA1', '15/01/2027', 100, { Scenario: 'Actual' })]));
eq('count on shipment day: no variance', adjRows(r.rows).length, 0);
eq('count on shipment day: book 100', r.adjustments[0].book, 100);

// 8 a gain with no lots and no cost: the worst-case landed cost (S2 £3): 40 found = +£120
const empty = at([adj('SA3', '10/01/2027', 40, 'Found', { Scenario: 'Actual' })]);
empty.OpeningStock = tb([]); empty.Orders.rows = empty.Orders.rows.filter(o => o.RepCat !== 'Actual');
r = build(empty);
eq('found with no cost: +£120 at worst case', sum(adjRows(r.rows)), 120);

// 9 versions: Forecast orders in version F1; a count with no version applies to that pool only
const fv = at([cnt('SA1', '31/03/2027', 0, { Scenario: 'Forecast' })]);
fv.Orders.rows.filter(o => o.RepCat === 'Budget').slice(0, 1).forEach(o => fv.Orders.rows.push(Object.assign({}, o, { ID: 'F1', RepCat: 'Forecast', Status: 'Forecast', Version: 'F1' })));
r = build(fv);
eq('forecast version: one row, in F1', adjRows(r.rows, 'Forecast').map(x => x.Version).join(','), 'F1');
eq('forecast version: -£100 (300 - 200 to 0)', sum(adjRows(r.rows, 'Forecast')), -100);

// 10 replenishment reacts: Budget min-level rule 400 on E1; a Budget count of 0 on 20/01 means more is planned
const rule = [{ RuleID: 'R1', ElementID: 'E1', Method: 'Minimum level', MinLevel: 400, Supplier: 'S1', Fallback: 'Replenish', Scenario: 'Budget' }];
const plannedQty = res => res.planned.filter(p => p.Scenario === 'Budget').reduce((s, p) => s + p.Qty, 0);
const before = plannedQty(build(tables(rule)));
const tr = tables(rule); tr.StockAdjustments = tb([cnt('SA1', '20/01/2027', 0, { Scenario: 'Budget' })]);
const afterR = build(tr);
eq('rule: the count raises planned buying', plannedQty(afterR) > before, true);
eq('rule: budget balance check', balOK(afterR.rows), 0);

// 11 book stock snapshot for the Stock-take tab
r = T.buildLedger({ tables: at([]), values }, { bookAt: { date: S('31/01/2027'), scenario: 'Actual', version: '' } });
eq('bookAt: 100 held', r.book.items.get('E1').qty, 100);
eq('bookAt: £100', r.book.items.get('E1').value, 100);
r = T.buildLedger({ tables: at([adj('SA2', '10/01/2027', -30, 'Damaged', { Scenario: 'Actual' })]), values }, { bookAt: { date: S('05/01/2027'), scenario: 'Actual' } });
eq('bookAt before the adjustment: 300', r.book.items.get('E1').qty, 300);
// 12 no adjustments: nothing changes
eq('no adjustments: no rows', adjRows(build(at([])).rows).length, 0);
// 13 reports: adjustments by reason, and shrinkage
r = build(at([adj('SA2', '10/01/2027', -30, 'Damaged', { Scenario: 'Actual' }), cnt('SA1', '31/01/2027', 60, { Scenario: 'Actual' })]));
const fxR = T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }]);
const rr = T.runReport(r.rows, { measures: ['stockAdjust', 'unitsAdjusted', 'shrinkage', 'costFromStock'], filters: { Case: 'Base', Scenario: 'Actual' }, by: 'Adjustment',
  window: { from: S('01/01/2027'), to: S('01/12/2027'), grain: 'month' } }, { openingBank: { Base: 0 }, fx: fxR, baseCurrency: 'GBP' });
eq('report: total adjustments -£40 (30 damaged + 10 counted short)', rr.total.stockAdjust.whole, -40);
eq('report: by reason', rr.rows.filter(g => g.values.stockAdjust.whole).map(g => g.key + ' ' + g.values.stockAdjust.whole).sort().join(', '), 'Damaged -30, Stock-take -10');
eq('report: shrinkage 40 / cost from stock (200 + 60 = £260)', rr.total.shrinkage.whole, 40 / 260);
// ---------------- planned loss (Budget and Forecast) ----------------
// No orders: opening stock 300 E1 at £1 only. 12% a year = 1% a month, at each month end, of the stock held.
const quiet = (extraValues = {}, rules = []) => { const t = tables(rules); t.Orders.rows = []; return T.buildLedger({ tables: t, values: Object.assign({}, values, extraValues) }, { baseValues: values }); };
const lossRows = (rows, sc) => rows.filter(r => r.Line === 'Stock adjustments' && r.Adjustment === 'Planned loss' && (!sc || r.Scenario === sc));
let L = T.buildLedger({ tables: (() => { const t = tables([]); t.Orders.rows = []; return t; })(), values: Object.assign({}, values, { StockLossPct: 0.12 }) });
eq('loss: Jan -£3 (1% of 300)', lossRows(L.rows, 'Budget')[0].Amount, -3);
eq('loss: dated 31/01', T.formatDate(lossRows(L.rows, 'Budget')[0].Period), '01/01/2027');
eq('loss: Feb 1% of 297 = -2.97', lossRows(L.rows, 'Budget')[1].Amount, -2.97);
eq('loss: 12 months in Budget', lossRows(L.rows, 'Budget').length, 12);
eq('loss: none in Actual', lossRows(L.rows, 'Actual').length, 0);
eq('loss: Forecast too', lossRows(L.rows, 'Forecast').length, 12);
eq('loss: total = 300 × (1 - 0.99^12)', sum(lossRows(L.rows, 'Budget')), -Math.round(300 * (1 - Math.pow(0.99, 12)) * 100) / 100);
eq('loss: balance check', balOK(L.rows), 0);
// 0% (the default): nothing
L = T.buildLedger({ tables: (() => { const t = tables([]); t.Orders.rows = []; return t; })(), values });
eq('no loss rate: no rows', lossRows(L.rows).length, 0);
// a rule's own rate wins over the parameter
const ruleL = [{ RuleID: 'R1', ElementID: 'E1', Method: 'None', Fallback: 'Order', Scenario: 'All', LossPct: 0.24 }];
L = T.buildLedger({ tables: (() => { const t = tables(ruleL); t.Orders.rows = []; return t; })(), values: Object.assign({}, values, { StockLossPct: 0.12 }) });
eq('rule rate 24%: Jan -£6', lossRows(L.rows, 'Budget')[0].Amount, -6);
// a case that changes StockLossPct replaces the rule's rate too
L = T.buildLedger({ tables: (() => { const t = tables(ruleL); t.Orders.rows = []; return t; })(), values: Object.assign({}, values, { StockLossPct: 0.06 }) }, { baseValues: Object.assign({}, values, { StockLossPct: 0.12 }) });
eq('case 6% replaces the rule: Jan -£1.50', lossRows(L.rows, 'Budget')[0].Amount, -1.5);
// with orders and a min-level rule: losses are bought back
const minRule = [{ RuleID: 'R1', ElementID: 'E1', Method: 'Minimum level', MinLevel: 400, Supplier: 'S1', Fallback: 'Replenish', Scenario: 'Budget' }];
const noLoss = T.buildLedger({ tables: tables(minRule), values });
const withLoss = T.buildLedger({ tables: tables(minRule), values: Object.assign({}, values, { StockLossPct: 0.12 }) });
eq('rule + loss: more is bought', plannedQty(withLoss) > plannedQty(noLoss), true);
eq('rule + loss: balance check', balOK(withLoss.rows), 0);
eq('rule + loss: loss rows by month end', lossRows(withLoss.rows, 'Budget').length > 0, true);
console.log(fails ? fails + ' FAILED' : 'all passed');

