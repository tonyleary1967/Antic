// Worked examples for stock step 3: replenishment rules planned at Build model.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'ledger.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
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
// ---------------- elements that aren't stock ----------------
// Product P2 = 2 x E1 (card, stocked) + 1 x E2 (licence, type "Licence Fee", from licensor V3 at £0.50, paid 60 days).
// Budget orders as before but for P2; opening stock 300 E1 and (wrongly) 1,000 E2; a rule for E2; an adjustment on E2.
function nt(extra = {}, typesStocked = 'No', elStocked = null) {
  const t = tables([{ RuleID: 'R1', ElementID: 'E2', Method: 'Minimum level', MinLevel: 500, Supplier: '@worst', Fallback: 'Replenish', Scenario: 'All' }]);
  t.Entities.rows.push({ EntityID: 'V3', Name: 'Licensor', Relationship: 'Supplier', PaymentDays: 60 });
  t.Products.rows.push({ ProductID: 'P2', Name: 'Licensed card' });
  t.Elements.rows.push({ ElementID: 'E2', Name: 'Character licence', Type: 'Licence Fee', Stocked: elStocked });
  t.ElementTypes = tb([{ Type: 'Card', Stocked: null }, { Type: 'Licence Fee', Stocked: typesStocked }]);
  t.Elements.rows[0].Type = 'Card';
  t.ProductElements.rows.push({ ProductID: 'P2', ElementID: 'E1', QtyPerProduct: 2, SourceID: 'S2' }, { ProductID: 'P2', ElementID: 'E2', QtyPerProduct: 1, SourceID: 'S3' });
  t.ElementSources.rows.push({ SourceID: 'S3', ElementID: 'E2', SupplierID: 'V3', Currency: 'GBP', LeadTime: 0, Status: 'Active' });
  t.SourcePrices.rows.push({ PriceID: 'd', SourceID: 'S3', MinQty: 1, Cost: 0.5 });
  t.OpeningStock.rows.push({ OpeningID: 'OS2', ElementID: 'E2', Qty: 1000, UnitCost: 0.5, Currency: 'GBP' });
  t.StockAdjustments = tb([{ AdjustmentID: 'SA1', Date: S('10/01/2027'), Kind: 'Adjust', ElementID: 'E2', Qty: -10, Reason: 'Other', Scenario: 'All' }]);
  t.Orders.rows.forEach(o => { o['Product ID'] = 'P2'; o['Product Ordered'] = 'Licensed card'; });
  return Object.assign(t, extra);
}
const sum = (rows, f = 'Amount') => rows.reduce((s, r) => s + r[f], 0);
const lic = rows => rows.filter(r => r.Scenario === 'Budget' && r.Element === 'Character licence');
r = build(nt());
eq('licence: no stock rows for it', lic(r.rows).filter(x => x.Balance === 'Stock').length, 0);
eq('licence: bought for each order (12 x 100 x £0.50)', -sum(lic(r.rows).filter(x => !!x.Supply)), 600);
eq('licence: against the licensor', lic(r.rows).filter(x => !!x.Supply)[0].Supplier, 'Licensor');
eq('licence: on the shipment date', T.formatDate(lic(r.rows).filter(x => !!x.Supply)[0].Period), '01/01/2027');
eq('licence: paid 60 days after', T.formatDate(lic(r.rows).filter(x => !!x.Supply)[0].CashPeriod), '01/03/2027');
eq('licence: no planned purchases', r.planned.filter(p => p.ElementID === 'E2').length, 0);
eq('licence: stock rows ignored (opening, rule, adjustment)', r.ignoredStock.map(x => x.what).sort().join(','), 'adjustment,opening,rule');
eq('card: still from stock first (Jan 200 from opening)', -sum(r.rows.filter(x => x.Scenario === 'Budget' && x.SourceID === 'O1' && x.Supply === 'From stock')), 200);
eq('licence: balance check', balOK(r.rows), 0);
// Supply "Stock" on a licence-only product
const lo = nt(); lo.ProductElements.rows = lo.ProductElements.rows.filter(x => !(x.ProductID === 'P2' && x.ElementID === 'E1')); lo.Orders.rows.forEach(o => o.Fulfil = 'Stock');
r = build(lo);
eq('licence-only stock order: reason given', r.supply[0].reasons.some(x => /charges/.test(x)), true);
eq('licence-only: nothing planned', r.planned.length, 0);
// the element's own setting overrides its type
r = build(nt({}, 'No', 'Yes'));
eq('element set to stocked: from stock again', lic(r.rows).some(x => x.Supply === 'From stock'), true);
r = build(nt({}, null, 'No'));
eq('element set to not stocked (type stocked): no stock rows', lic(r.rows).filter(x => x.Balance === 'Stock').length, 0);
// without ElementTypes or Stocked columns (older workbook): everything stocked, as before
const old = nt(); delete old.ElementTypes; old.Elements.rows.forEach(e => delete e.Stocked);
r = build(old);
eq('older workbook: licence still stocked', lic(r.rows).some(x => x.Supply === 'From stock'), true);
console.log(fails ? fails + ' FAILED' : 'all passed');


