// Worked examples for step 3: trade discount, settlement discount, rebates, cases changing terms, the Term column.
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

function tables(links = [], extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' }, { EntityID: 'V001', Name: 'Printer', Relationship: 'Supplier', TypeID: 'T05' }]),
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT04', TermType: 'Returns' },
      { TermTypeID: 'TT08', TermType: 'Discount' }, { TermTypeID: 'TT09', TermType: 'Settlement discount' }, { TermTypeID: 'TT10', TermType: 'Rebate' }]),
    CommercialTerms: tb([
      { TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'R50', TermTypeID: 'TT04', Name: 'Returns 50%' },
      { TermID: 'D10', TermTypeID: 'TT08', Name: 'Disc 10%' }, { TermID: 'SD2', TermTypeID: 'TT09', Name: '2% 10 days' }, { TermID: 'SD2S', TermTypeID: 'TT09', Name: 'Supplier 2% 10 days' },
      { TermID: 'RB5', TermTypeID: 'TT10', Name: 'Rebate 5% yearly' }, { TermID: 'RBQ', TermTypeID: 'TT10', Name: 'Rebate 5% quarterly over 500' }, { TermID: 'RBS', TermTypeID: 'TT10', Name: 'Supplier rebate 10%' }]),
    TermParameters: tb([
      { TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'R50', ParameterName: 'Max returns', ParameterValue: 0.5, Unit: '%' }, { TermID: 'R50', ParameterName: 'Return window', ParameterValue: 45, Unit: 'days' },
      { TermID: 'D10', ParameterName: 'Discount', ParameterValue: 0.1, Unit: '%' },
      { TermID: 'SD2', ParameterName: 'Discount', ParameterValue: 0.02, Unit: '%' }, { TermID: 'SD2', ParameterName: 'Paid within', ParameterValue: 10, Unit: 'days' }, { TermID: 'SD2', ParameterName: 'Take-up', ParameterValue: 0.5, Unit: '%' },
      { TermID: 'SD2S', ParameterName: 'Discount', ParameterValue: 0.02, Unit: '%' }, { TermID: 'SD2S', ParameterName: 'Paid within', ParameterValue: 10, Unit: 'days' }, { TermID: 'SD2S', ParameterName: 'Take-up', ParameterValue: 1, Unit: '%' },
      { TermID: 'RB5', ParameterName: 'Rebate', ParameterValue: 0.05, Unit: '%' }, { TermID: 'RB5', ParameterName: 'Paid', ParameterValue: 'Yearly', Unit: 'text' },
      { TermID: 'RBQ', ParameterName: 'Rebate', ParameterValue: 0.05, Unit: '%' }, { TermID: 'RBQ', ParameterName: 'Paid', ParameterValue: 'Quarterly', Unit: 'text' }, { TermID: 'RBQ', ParameterName: 'Threshold', ParameterValue: 500, Unit: '£' },
      { TermID: 'RBS', ParameterName: 'Rebate', ParameterValue: 0.1, Unit: '%' }]),
    EntityContracts: tb(links.map(([e, t]) => ({ EntityID: e, TermID: t }))), DefaultTerms: tb([]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Quantity: 100,
  'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o, v = values) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values: v }).rows;
const line = (rows, l, f = 'Amount') => rows.filter(r => r.Line === l).reduce((s, r) => s + r[f], 0);
const cashIn = (rows, month) => rows.filter(r => T.formatDate(r.CashPeriod) === month).reduce((s, r) => s + r.Cash, 0);

// 1. trade discount 10% from the terms: sales 200, discount -20, customer pays 180
let t = tables([['C001', 'P30'], ['C001', 'D10']]);
let rows = run(t);
eq('trade discount', line(rows, 'Trade discounts'), -20);
eq('sales at list', line(rows, 'Sales'), 200);
eq('customer pays 180 in April', cashIn(rows, '01/04/2027'), 180);
eq('Term column', rows.find(r => r.Line === 'Trade discounts').Term, 'Disc 10%');
eq('own discount (0) wins', line(run(tables([['C001', 'D10']]), { Discount: 0 }), 'Trade discounts'), 0);
eq('SP override: no discount', line(run(tables([['C001', 'D10']]), { 'SP Override': true }), 'Trade discounts'), 0);
eq('actual: no discount', line(run(tables([['C001', 'D10']]), { Status: 'Firm', RepCat: 'Actual' }), 'Trade discounts'), 0);
// returns are worked out on the discounted value: 50% of 180
eq('returns after discount', line(run(tables([['C001', 'D10'], ['C001', 'R50']])), 'Returns'), -90);

// 2. settlement discount 2% within 10 days, half take it; 30 days otherwise
rows = run(tables([['C001', 'P30'], ['C001', 'SD2']]));
eq('settlement discount', line(rows, 'Settlement discounts'), -2);
eq('cash in March (early half less discount)', cashIn(rows, '01/03/2027'), 98);
eq('cash in April (the rest)', cashIn(rows, '01/04/2027'), 100);
eq('settlement in Finance', rows.find(r => r.Line === 'Settlement discounts').Section, 'Finance');

// 3. yearly rebate 5%: 10 accrued in March, paid 30 days after 31/12/2027
rows = run(tables([['C001', 'RB5']]));
eq('yearly rebate', line(rows, 'Rebates'), -10);
const rb = rows.find(r => r.Line === 'Rebates');
eq('rebate accrued in March', T.formatDate(rb.Period), '01/03/2027');
eq('rebate paid January 2028', T.formatDate(rb.CashPeriod), '01/01/2028');
eq('rebate term', rb.Term, 'Rebate 5% yearly');
// rebate on net sales (after returns)
eq('rebate after returns', line(run(tables([['C001', 'RB5'], ['C001', 'R50']])), 'Rebates'), -5);

// 4. quarterly rebate with a 500 threshold
eq('below threshold: none', line(run(tables([['C001', 'RBQ']])), 'Rebates'), 0);
rows = run(tables([['C001', 'RBQ']]), { 'Order Date': S('10/01/2027'), 'Shipment Date': S('15/01/2027'), 'Order Freq': 'Monthly', Repeats: 3 });
eq('Q1 600 over threshold: 30', line(rows, 'Rebates'), -30);
eq('Q1 rebate paid in April (31/03 + 30)', T.formatDate(rows.find(r => r.Line === 'Rebates').CashPeriod), '01/04/2027');
rows = run(tables([['C001', 'RBQ']]), { 'Order Date': S('10/03/2027'), 'Shipment Date': S('15/03/2027'), 'Order Freq': 'Monthly', Repeats: 3 });
eq('split across quarters (200 + 400): none', line(rows, 'Rebates'), 0);

// 5. supplier settlement discount and rebate on product cost
const prod = { Products: tb([{ ProductID: 'P1' }]), ProductElements: tb([{ ProductID: 'P1', SourceID: 'S1', QtyPerProduct: 1 }]), ElementSources: tb([{ SourceID: 'S1', SupplierID: 'V001', CostQ1: 0.5, Currency: 'GBP' }]) };
rows = run(tables([['V001', 'P30'], ['V001', 'SD2S'], ['V001', 'RBS']], prod), { 'Product ID': 'P1', 'Purchase Inv date': S('05/03/2027') });
eq('product cost', line(rows, 'Direct product costs'), -50);
eq('settlement received', line(rows, 'Settlement discounts received'), 1);
eq('paid early in March: -49', rows.filter(r => r.Balance === 'Creditors' && T.formatDate(r.CashPeriod) === '01/03/2027').reduce((s, r) => s + r.Cash, 0), -49);
eq('supplier rebate', line(rows, 'Supplier rebates'), 5);

// 6. a case changes a term: discount 20%
rows = run(tables([['C001', 'D10']]), {}, Object.assign({}, values, { [T.termCaseRef('D10', 'Discount')]: 0.2 }));
eq('case: discount 20%', line(rows, 'Trade discounts'), -40);
eq('case ref parses', T.parseTermCaseRef('Term|D10|Discount').param, 'Discount');

// 7. everything at once, with VAT: the balance sheet still balances and debtors/creditors clear
const v2 = Object.assign({}, values, { VatRate: 0.2, Plan_End: S('31/12/2028') });
const tAll = tables([['C001', 'P30'], ['C001', 'D10'], ['C001', 'SD2'], ['C001', 'RB5'], ['C001', 'R50'], ['V001', 'P30'], ['V001', 'SD2S'], ['V001', 'RBS']], prod);
rows = T.buildLedger({ tables: Object.assign(tAll, { Orders: tb([order({ 'Product ID': 'P1', 'Purchase Inv date': S('05/03/2027'), 'Order Freq': 'Monthly', Repeats: 6 })]) }), values: v2 }).rows;
const months = T.monthsBetween(values._PlanStart, v2.Plan_End);
const bal = T.ledgerBalances(rows, 'Budget', 'B', months.map(m => T.addMonths(m, 1) - 1), 1000);
eq('balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
const last = bal[bal.length - 1];
eq('debtors cleared', Math.round(last.Debtors * 100) / 100, 0);
eq('creditors cleared', Math.round(last.Creditors * 100) / 100, 0);
console.log(fails ? fails + ' FAILED' : 'all passed');


