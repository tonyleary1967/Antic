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

// One element E1 (card), from S1: lead 30 days, breaks 1+ £2.00, 500+ £1.50 (minimum order 1 here), UK supplier paid 30 days.
// A second, faster but dearer source S2: lead 5 days, £3.00, minimum order 200.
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

// 0. No rules: opening 300 covers January (200) and 100 of February; the rest is bought for each order from the worst case (S2 £3)
let r = build(tables([]));
eq('no rules: nothing planned', r.planned.length, 0);
eq('no rules: from stock = 300 at £1', fromStock(r.rows), 300);
eq('no rules: bought 2,100 units at £3 (S2, worst case)', bought(r.rows), 2100 * 3);

// 1. Minimum level 400, cheapest source (S1 at 500+: £1.50 vs S2 £3), buy the shortfall for orders
r = build(tables([{ RuleID: 'R1', ElementID: 'E1', Method: 'Minimum level', MinLevel: 400, Supplier: '@cheap', Fallback: 'Order' }]));
const p1 = r.planned.filter(p => p.Scenario === 'Budget');
eq('min level: purchases planned', p1.length > 0, true);
eq('min level: first planned on 01/01 (300 - 200 by arrival < 400)', D(p1[0].OrderDate), '01/01/2027');
eq('min level: from the cheapest source', p1[0].SourceID, 'S1');
eq('min level: arrives after the 30-day lead time', D(p1[0].DeliveryDate), '31/01/2027');
eq('min level: first quantity 400 - (300 - 200) = 300', p1[0].Qty, 300);
eq('min level: Budget plans are in version B', p1.every(p => p.Version === 'B'), true);
eq('min level: the rule (no scenario) also plans Forecast, which has no orders, with no version', r.planned.filter(p => p.Scenario === 'Forecast').every(p => p.Version === null), true);
eq('min level: balance check 0', balOK(r.rows), 0);
// January's 200 from opening; February's 200 is before the 31/01 arrival? No: it ships 15/02, after it.
const sp = r.rows.filter(x => x.Source === 'Stock' && x.Status === 'Planned');
eq('min level: planned purchases are in the Ledger', sp.length > 0, true);
eq('min level: planned purchase paid 30 days after delivery', D(sp.find(x => x.SourceID === p1[0].PurchaseID && x.Cash).CashPeriod), '01/03/2027');
const shortRows = bought(r.rows);
eq('min level: little or nothing bought for orders', shortRows <= 200 * 3, true);

// 2. Cover 2 months + 10%, S1 (named source)
r = build(tables([{ RuleID: 'R2', ElementID: 'E1', Method: 'Cover', CoverMonths: 2, BufferPct: 0.1, Supplier: 'S1', Fallback: 'Order' }]));
eq('cover: planned', r.planned.length > 0, true);
eq('cover: named source S1', r.planned.every(p => p.SourceID === 'S1'), true);
eq('cover: first order 01/01, to cover Feb-Mar 15ths after arrival (400 x 1.1 - 100) = 340', r.planned[0].Qty, 340);
eq('cover: balance check', balOK(r.rows), 0);

// 3. Monthly repeat 250 (above the 200 a month sold): stock builds by 50 a month
r = build(tables([{ RuleID: 'R3', ProductID: 'P1', Method: 'Monthly repeat', RepeatQty: 125, Supplier: '@worst', Fallback: 'Order' }]));
eq('repeat: one Budget purchase a month for 12 months', r.planned.filter(p => p.Scenario === 'Budget').length, 12);
eq('repeat: product rule 125 x 2 per product = 250 of E1 (S2 minimum 200)', r.planned[0].Qty, 250);
eq('repeat: worst case source S2', r.planned[0].SourceID, 'S2');
const bal = T.ledgerBalances(r.rows, 'Budget', 'B', months, 0);
eq('repeat: balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
eq('repeat: closing stock = (300 + 12 x 250 - 2400) units; 300 at £1 used first', bal[bal.length - 1].Stock, 900 * 3);

// 4. Replenish when short (no regular buying): each shortfall is bought just in time, at least the minimum order
r = build(tables([{ RuleID: 'R4', ElementID: 'E1', Method: 'None', Supplier: '@worst', Fallback: 'Replenish' }]));
eq('replenish: nothing bought for orders', bought(r.rows), 0);
eq('replenish: first shortfall Feb (100 short), S2 minimum 200', r.planned[0].Qty, 200);
eq('replenish: ordered lead time before the shipment', D(r.planned[0].OrderDate), '10/02/2027');
eq('replenish: arrives on the shipment date', D(r.planned[0].DeliveryDate), '15/02/2027');
eq('replenish: all 2,400 units go through stock', fromStock(r.rows), 300 + 2100 * 3);
eq('replenish: balance check', balOK(r.rows), 0);

// 5. Order Supply "Order" keeps it out of stock even with a rule; "Stock" replenishes without a rule
let t = tables([{ RuleID: 'R5', ElementID: 'E1', Method: 'None', Fallback: 'Replenish' }]);
t.Orders.rows.forEach(o => { o.Fulfil = 'Order'; });
r = build(t);
eq('Supply = Order: nothing from stock, nothing planned', fromStock(r.rows) + r.planned.length, 0);
t = tables([]);
t.Orders.rows.forEach(o => { o.Fulfil = 'Stock'; });
r = build(t);
eq('Supply = Stock without a rule: replenished', r.planned.length > 0 && bought(r.rows) === 0, true);

// 6. Actuals never plan; Forecast only if the rule's scenario allows
t = tables([{ RuleID: 'R6', ElementID: 'E1', Method: 'Minimum level', MinLevel: 400, Scenario: 'Forecast' }]);
r = build(t);
eq('rule for Forecast only: no Budget plans', r.planned.filter(p => p.Scenario === 'Budget').length, 0);
eq('rule for Forecast only: Forecast reviews still plan (no Forecast orders)', r.planned.filter(p => p.Scenario === 'Forecast').length > 0, true);
eq('no Actual plans', r.planned.filter(p => p.Scenario === 'Actual').length, 0);

console.log(fails ? `${fails} FAILED` : 'all passed');

