// Worked examples for SKU variants: costing in the Ledger, Family and Options, Analysis by option.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'ledger.js', 'analysis.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

// helpers
eq('splitOptions', JSON.stringify(T.splitOptions(' Size , Finish ')), '["Size","Finish"]');
eq('variantOptions', T.optionsText(T.variantOptions({ OptionNames: 'Size, Finish' }, { OptionValues: 'Large, Gold' })), 'Size=Large; Finish=Gold');
eq('variantName', T.variantName('Flat card', ['Large', 'Gold']), 'Flat card (Large, Gold)');
eq('variantSku', T.variantSku('FLT-0012', ['Large', 'Gold foil']), 'FLT-0012-LAR-GOL');
eq('variantSku numbers whole', T.variantSku('FLT-0012', ['12']), 'FLT-0012-12');
eq('variantSku taken', T.variantSku('FLT-0012', ['Large'], new Set(['FLT-0012-LAR'])), 'FLT-0012-LAR-2');

// parent P1: card E1 x1 (V001 £0.40), envelope E2 x1 (V002 £0.10). Variant P2: large card E3 x1 replaces? no - replaces E1 with E1 x2; adds E4 box x1 (V002 £0.50); pack of 6
const tables = () => ({
  Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer' }, { EntityID: 'V001', Name: 'Printer', Relationship: 'Supplier', PaymentDays: 30 }, { EntityID: 'V002', Name: 'Packer', Relationship: 'Supplier', PaymentDays: 60 }]),
  Products: tb([{ ProductID: 'P1', Name: 'Flat card', SKU: 'FLT-1', OptionNames: 'Size, Finish' },
    { ProductID: 'P2', Name: 'Flat card (Large, Gold)', SKU: 'FLT-1-LAR-GOL', ParentID: 'P1', OptionValues: 'Large, Gold', PackQty: 6 },
    { ProductID: 'P3', Name: 'Flat card (Small, Plain)', SKU: 'FLT-1-SMA-PLA', ParentID: 'P1', OptionValues: 'Small, Plain' }]),
  ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', SourceID: 'S1', QtyPerProduct: 1 }, { ProductID: 'P1', ElementID: 'E2', SourceID: 'S2', QtyPerProduct: 1 },
    { ProductID: 'P2', ElementID: 'E1', SourceID: 'S1', QtyPerProduct: 2 }, { ProductID: 'P2', ElementID: 'E4', SourceID: 'S4', QtyPerProduct: 1 },
    { ProductID: 'P3', ElementID: 'E2', SourceID: 'S2', QtyPerProduct: 0 }]),
  ElementSources: tb([{ SourceID: 'S1', SupplierID: 'V001', CostQ1: 0.4, Currency: 'GBP' }, { SourceID: 'S2', SupplierID: 'V002', CostQ1: 0.1, Currency: 'GBP' }, { SourceID: 'S4', SupplierID: 'V002', CostQ1: 0.5, Currency: 'GBP' }]),
  Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }])
});
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Customer: 'Shop', Quantity: 10,
  'Product ID': 'P2', 'Product Ordered': 'Flat card (Large, Gold)', 'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Purchase Inv date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = os => T.buildLedger({ tables: Object.assign(tables(), { Orders: tb(os) }), values }).rows;
const cost = (rows, sup) => rows.filter(r => !!r.Supply && (!sup || r.Supplier === sup)).reduce((s, r) => s + r.Amount, 0);

// effective lines for P2: own E1 x2, own E4 x1, parent's E2 x 6 (E1 replaced)
const t = tables(); const byId = new Map(t.Products.rows.map(p => [p.ProductID, p])); const lines = id => t.ProductElements.rows.filter(r => r.ProductID === id);
const eff = T.effectiveLines(byId.get('P2'), byId.get('P1'), lines).map(l => `${l.row.ElementID}x${l.row.QtyPerProduct * l.weight}${l.inherited ? 'i' : ''}`).join(',');
eq('effective lines P2', eff, 'E1x2,E4x1,E2x6i');
// per unit of P2: E1 2 x 0.40 = 0.80 (Printer); E4 0.50 + E2 6 x 0.10 = 1.10 (Packer). 10 units: -8 and -11
let rows = run([order()]);
eq('variant cost: printer', cost(rows, 'Printer'), -8);
eq('variant cost: packer', cost(rows, 'Packer'), -11);
// P3 leaves the envelope out (own E2 x 0): only the parent's card, 10 x 0.40
rows = run([order({ 'Product ID': 'P3', 'Product Ordered': 'Flat card (Small, Plain)' })]);
eq('left out: cost', cost(rows), -4);
// the parent itself: 10 x 0.50
rows = run([order({ 'Product ID': 'P1', 'Product Ordered': 'Flat card' })]);
eq('parent cost', cost(rows), -5);
eq('parent family', rows.find(r => r.Line === 'Sales').Family, 'Flat card');
eq('parent options', rows.find(r => r.Line === 'Sales').Options, null);
// family and options on the variant's rows
rows = run([order(), order({ ID: 'O2', 'Product ID': 'P3', 'Product Ordered': 'Flat card (Small, Plain)', 'Order Value': 100 })]);
const sale = rows.find(r => r.Line === 'Sales' && r.SourceID === 'O1');
eq('variant family', sale.Family, 'Flat card');
eq('variant options', sale.Options, 'Size=Large; Finish=Gold');
// Analysis: revenue by Size
T.expandOptions(rows);
eq('dimension added', T.DIMENSIONS['Opt:Size'], 'Size');
const def = { measures: ['revenue'], filters: { Case: 'Base', Scenario: 'Budget', Version: 'B' }, by: 'Opt:Size', window: { from: S('01/01/2027'), to: S('01/12/2027'), grain: 'total' }, compare: null };
const res = T.runReport(rows, def, { openingBank: { Base: 0 }, _PlanStart: values._PlanStart, Plan_End: values.Plan_End, fx: { GBP: 1 }, ReportingCurrency: 'GBP' });
console.log('debug', JSON.stringify({ n: res.rows.length, keys: res.rows.map(r => r.key), total: res.total.revenue.whole, periods: res.periods.length, sample: rows.filter(r => r.Line === 'Sales').map(r => [r.Case, r.Scenario, r.Period, r['Opt:Size']]) }));
eq('by Size',res.rows.map(r => `${r.label}=${r.values.revenue.whole}`).join(','), 'Large=200,Small=100');
// balance check with VAT
const v2 = Object.assign({}, values, { VatRate: 0.2 });
rows = T.buildLedger({ tables: Object.assign(tables(), { Orders: tb([order({ 'Order Freq': 'Monthly', Repeats: 3 })]) }), values: v2 }).rows;
const bal = T.ledgerBalances(rows, 'Budget', 'B', T.monthsBetween(values._PlanStart, values.Plan_End).map(m => T.addMonths(m, 1) - 1), 0);
eq('balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
console.log(fails ? fails + ' FAILED' : 'all passed');

