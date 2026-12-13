// Worked examples for import duty: landed cost per source, the worst-case pick, and the Ledger's Import duty line.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'ledger.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

function tables(links = [], defaults = [], extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' },
      { EntityID: 'V001', Name: 'UK Printer', Relationship: 'Supplier', TypeID: 'T05' },
      { EntityID: 'V002', Name: 'Far East Printer', Relationship: 'Supplier', TypeID: 'T08' }]),
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT15', TermType: 'Import duty' }]),
    CommercialTerms: tb([{ TermID: 'P60', TermTypeID: 'TT02', Name: '60 days' },
      { TermID: 'DUTY', TermTypeID: 'TT15', Name: 'Import duty 10% + 2p' }, { TermID: 'DUTY45', TermTypeID: 'TT15', Name: 'Import duty 5%, deferred' }]),
    TermParameters: tb([{ TermID: 'P60', ParameterName: 'Days to pay', ParameterValue: 60, Unit: 'days' },
      { TermID: 'DUTY', ParameterName: 'Duty', ParameterValue: 0.1, Unit: '%' }, { TermID: 'DUTY', ParameterName: 'Charge per unit', ParameterValue: 0.02, Unit: '£' },
      { TermID: 'DUTY', ParameterName: 'Days to pay', ParameterValue: 0, Unit: 'days' },
      { TermID: 'DUTY45', ParameterName: 'Duty', ParameterValue: 0.05, Unit: '%' }, { TermID: 'DUTY45', ParameterName: 'Days to pay', ParameterValue: 45, Unit: 'days' }]),
    EntityContracts: tb(links.map(([e, t, st, en]) => ({ EntityID: e, TermID: t, Start: st || null, End: en || null }))),
    DefaultTerms: tb(defaults),
    AppliedFx: tb([{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'USD', RatetoGBP: 0.8 }]),
    Products: tb([{ ProductID: 'P1', SKU: 'FLT-0001', Name: 'Flat card' }]),
    // the workbook picks the source; here the far-east one (landed 1.076 beats the UK 1.00)
    ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', QtyPerProduct: 2, SourceID: 'S2' }]),
    ElementSources: tb([{ SourceID: 'S1', ElementID: 'E1', SupplierID: 'V001', Currency: 'GBP', CostQ1: 1.0, Status: 'Active' },
      { SourceID: 'S2', ElementID: 'E1', SupplierID: 'V002', Currency: 'USD', CostQ1: 1.2, Status: 'Active' }]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Customer: 'Shop', Quantity: 100,
  'Product ID': 'P1', 'Product Ordered': 'Flat card', 'Order Value': 500, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o, v = values) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values: v }).rows;
const line = (rows, l, f = 'Amount') => rows.filter(r => r.Line === l).reduce((s, r) => s + r[f], 0);
const rate = c => ({ GBP: 1, USD: 0.8 }[c] || 1);

// 1. landed cost per source (as ElementSources[LandedQ1GBP])
let t = tables([['V002', 'DUTY']]);
let terms = T.termResolver(t);
const today = S('10/03/2027');
let c2 = T.landedCost(t.ElementSources.rows[1], rate, terms, today), c1 = T.landedCost(t.ElementSources.rows[0], rate, terms, today);
eq('net in GBP', c2.net, 0.96);
eq('duty 10% + 2p', c2.duty, 0.116);
eq('landed', c2.landed, 1.076);
eq('UK source: no duty', c1.duty, 0);
eq('worst case is the overseas source', c2.landed > c1.landed, true);
// without the term the UK source is dearer
terms = T.termResolver(tables());
eq('no duty term: overseas net only', T.landedCost(t.ElementSources.rows[1], rate, terms, today).landed, 0.96);

// 2. Ledger: supplier paid net in USD; duty a separate GBP line to customs
let rows = run(tables([['V002', 'DUTY'], ['V002', 'P60']]));
const pc = rows.filter(r => !!r.Supply);
eq('product cost to the supplier (USD, net)', line(rows, 'Direct product costs'), -240);
eq('product cost currency', pc[0].Currency, 'USD');
eq('import duty = 192 x 10% + 200 x 2p', line(rows, 'Import duty'), -23.2);
const du = rows.find(r => r.Line === 'Import duty');
eq('duty in GBP', du.Currency, 'GBP');
eq('duty under Cost of sales', du.Section, 'Cost of sales');
eq('duty against the supplier', du.Supplier, 'Far East Printer');
eq('duty account', du.Account, 'Customs');
eq('duty no VAT', du.VAT, 0);
eq('duty term tag', du.Term, 'Import duty 10% + 2p');
eq('duty paid on purchase (March)', T.formatDate(du.CashPeriod), '01/03/2027');
eq('supplier still on 60 days (May)', T.formatDate(pc[0].CashPeriod), '01/05/2027');
// actuals too (duty is a real cost, like payment timing)
eq('actual order: duty', line(run(tables([['V002', 'DUTY']]), { Status: 'Firm', RepCat: 'Actual' }), 'Import duty'), -23.2);

// 3. deferment: 5%, paid 45 days later (15/03 + 45 = 29/04 -> April)
rows = run(tables([['V002', 'DUTY45']]));
eq('5% duty', line(rows, 'Import duty'), -9.6);
eq('paid 45 days later', T.formatDate(rows.find(r => r.Line === 'Import duty').CashPeriod), '01/04/2027');

// 4. defaults: by supplier type (T08 = overseas), and for all suppliers; a contract wins
const dType = [{ Relationship: 'Supplier', TypeID: 'T08', TermID: 'DUTY45' }];
eq('type default applies', line(run(tables([], dType)), 'Import duty'), -9.6);
eq('contract beats type default', line(run(tables([['V002', 'DUTY']], dType)), 'Import duty'), -23.2);
const dAll = [{ Relationship: 'Supplier', TypeID: '', TermID: 'DUTY45' }];
eq('all-suppliers default', line(run(tables([], dAll)), 'Import duty'), -9.6);
eq('customer defaults do not apply', line(run(tables([], [{ Relationship: 'Customer', TypeID: '', TermID: 'DUTY45' }])), 'Import duty'), 0);

// 5. dates: a term starting after the order has no effect; one that has ended neither
eq('term not started yet', line(run(tables([['V002', 'DUTY', S('01/04/2027')]])), 'Import duty'), 0);
eq('term ended', line(run(tables([['V002', 'DUTY', null, S('28/02/2027')]])), 'Import duty'), 0);
eq('term current', line(run(tables([['V002', 'DUTY', S('01/01/2027'), S('31/12/2027')]])), 'Import duty'), -23.2);

// 6. cases: Duty 20% -> 38.4 + 4
eq('case changes the rate', line(run(tables([['V002', 'DUTY']]), {}, Object.assign({}, values, { [T.termCaseRef('DUTY', 'Duty')]: 0.2 })), 'Import duty'), -42.4);
// cost scaling (CP_Adjust 10%) scales the % part, not the per-unit charge: 19.2 x 1.1 + 4
eq('cost scaling on the % part', line(run(tables([['V002', 'DUTY']]), {}, Object.assign({}, values, { CP_Adjust: 0.1 })), 'Import duty'), -25.12);

// 7. a UK source has no duty line
rows = run(tables([['V002', 'DUTY']], [], { ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', QtyPerProduct: 2, SourceID: 'S1' }]) }));
eq('UK source: no duty', line(rows, 'Import duty'), 0);
eq('UK source cost', line(rows, 'Direct product costs'), -200);

// 8. returns reverse duty with the cost
eq('return order: duty credited', line(run(tables([['V002', 'DUTY']]), { Type: 'Return' }), 'Import duty') > 0, true);

console.log(fails ? `\n${fails} FAILED` : '\nall passed');


