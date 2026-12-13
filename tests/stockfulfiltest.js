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
const t1 = tables([]); t1.OpeningStock = tb([]);
t1.Orders.rows.forEach(o => o.Fulfil = 'Stock');
let r = build(t1);
eq('stock orders, nothing in stock: purchases planned', r.planned.filter(p => p.Scenario === 'Budget').length, 12);
eq('stock orders: first planned qty 200 (min order of worst source S2)', r.planned[0].Qty, 200);
eq('stock orders: nothing bought for the orders', bought(r.rows), 0);
eq('stock orders: all cost from stock', fromStock(r.rows), 2400 * 3);
eq('stock orders: balance check', balOK(r.rows), 0);
// Actual orders never replenish (plans only)
const t2 = tables([]); t2.OpeningStock = tb([]);
t2.Orders.rows.forEach(o => { o.Fulfil = 'Stock'; o.RepCat = 'Actual'; o.Status = 'Actual'; });
r = build(t2);
eq('actual stock orders: nothing planned', r.planned.length, 0);
// supply report
const t3 = tables([]); t3.OpeningStock = tb([{ OpeningID: 'OS1', ElementID: 'E1', Qty: 300, UnitCost: 1, Currency: 'GBP' }]);
t3.Orders.rows.forEach(o => o.Fulfil = 'Stock');
t3.Orders.rows[11].RepCat = 'Actual';
r = build(t3);
const s1 = r.supply.find(x => x.id === 'O1'), s2 = r.supply.find(x => x.id === 'O2'), s12 = r.supply.find(x => x.id === 'O12');
eq('supply: 12 orders reported', r.supply.length, 12);
eq('supply O1: 200 from stock', s1.fromStock, 200);
eq('supply O2: 100 from stock + 100 planned', s2.fromStock + '/' + s2.planned, '100/100');
eq('supply O12 Actual: reason given', s12.reasons.length, 1);
const t4 = tables([]); t4.OpeningStock = tb([]); t4.ElementSources.rows.forEach(s => s.Status = 'Inactive'); t4.Orders.rows.forEach(o => o.Fulfil = 'Stock');
r = build(t4);
eq('no active source: reason given', r.supply[0].reasons.some(x => x.startsWith('No active source')), true);
console.log(fails ? fails + ' FAILED' : 'all passed');

