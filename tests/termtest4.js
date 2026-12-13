// Worked examples for step 4: deposits and per-customer factoring.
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
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT09', TermType: 'Settlement discount' }, { TermTypeID: 'TT11', TermType: 'Deposit' }, { TermTypeID: 'TT12', TermType: 'Factoring' }]),
    CommercialTerms: tb([
      { TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'SD2', TermTypeID: 'TT09', Name: '2% 10 days' },
      { TermID: 'DEP30', TermTypeID: 'TT11', Name: 'Deposit 30% 14 days before' }, { TermID: 'DEP50', TermTypeID: 'TT11', Name: 'Deposit 50% on order' },
      { TermID: 'FAC', TermTypeID: 'TT12', Name: 'Factor 80/3' }, { TermID: 'NOFAC', TermTypeID: 'TT12', Name: 'Not factored' }]),
    TermParameters: tb([
      { TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'SD2', ParameterName: 'Discount', ParameterValue: 0.02, Unit: '%' }, { TermID: 'SD2', ParameterName: 'Paid within', ParameterValue: 10, Unit: 'days' }, { TermID: 'SD2', ParameterName: 'Take-up', ParameterValue: 1, Unit: '%' },
      { TermID: 'DEP30', ParameterName: 'Deposit', ParameterValue: 0.3, Unit: '%' }, { TermID: 'DEP30', ParameterName: 'Days from order', ParameterValue: -14, Unit: 'days' },
      { TermID: 'DEP50', ParameterName: 'Deposit', ParameterValue: 0.5, Unit: '%' }, { TermID: 'DEP50', ParameterName: 'Days from order', ParameterValue: 0, Unit: 'days' },
      { TermID: 'FAC', ParameterName: 'Advance', ParameterValue: 0.8, Unit: '%' }, { TermID: 'FAC', ParameterName: 'Fee', ParameterValue: 0.03, Unit: '%' },
      { TermID: 'NOFAC', ParameterName: 'Advance', ParameterValue: 0, Unit: '%' }, { TermID: 'NOFAC', ParameterName: 'Fee', ParameterValue: 0, Unit: '%' }]),
    EntityContracts: tb(links.map(([e, t]) => ({ EntityID: e, TermID: t }))), DefaultTerms: tb([]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Quantity: 100,
  'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o, v = values) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values: v }).rows;
const line = (rows, l, f = 'Amount') => rows.filter(r => r.Line === l).reduce((s, r) => s + r[f], 0);
const cashIn = (rows, month, bal = 'Debtors') => rows.filter(r => r.Balance === bal && T.formatDate(r.CashPeriod) === month).reduce((s, r) => s + r.Cash, 0);

// 1. deposit 30%, 14 days before the order date (10/03 -> 24/02): 60 in February, 140 on 30 days (April)
let rows = run(tables([['C001', 'P30'], ['C001', 'DEP30']]));
eq('deposit in February', cashIn(rows, '01/02/2027'), 60);
eq('rest in April', cashIn(rows, '01/04/2027'), 140);
eq('deposit term tagged', rows.find(r => r.Term === 'Deposit 30% 14 days before') ? 'yes' : 'no', 'yes');
eq('sales unchanged', line(rows, 'Sales'), 200);
// deposits apply to actual orders too (cash timing, like payment)
eq('actual: deposit', cashIn(run(tables([['C001', 'P30'], ['C001', 'DEP30']]), { Status: 'Firm', RepCat: 'Actual' }), '01/02/2027'), 60);
// no deposit on a return
eq('return: no deposit', cashIn(run(tables([['C001', 'P30'], ['C001', 'DEP30']]), { Type: 'Return', 'Order Value': -200 }), '01/02/2027'), 0);

// 2. factoring term: 80% advance on invoice (March), 17% when the customer pays (April), 3% fee
rows = run(tables([['C001', 'P30'], ['C001', 'FAC']]));
eq('factor advance in March', cashIn(rows, '01/03/2027'), 160);
eq('balance in April', cashIn(rows, '01/04/2027'), 34);
eq('factoring fee', line(rows, 'Factoring fees'), -6);
eq('fee tagged with term', rows.find(r => r.Line === 'Factoring fees').Term, 'Factor 80/3');
// Dashboard factoring (80% + 15%) applies without a term; "Not factored" term overrides it
const vF = Object.assign({}, values, { Factor_OnDelivery: 0.8, Factor_OnSettlement: 0.15 });
rows = run(tables([['C001', 'P30']]), {}, vF);
eq('dashboard: advance', cashIn(rows, '01/03/2027'), 160);
eq('dashboard: fee', line(rows, 'Factoring fees'), -10);
rows = run(tables([['C001', 'P30'], ['C001', 'NOFAC']]), {}, vF);
eq('not factored: all in April', cashIn(rows, '01/04/2027'), 200);
eq('not factored: no fee', line(rows, 'Factoring fees'), 0);
// customer term beats the Dashboard
eq('term beats dashboard: fee', line(run(tables([['C001', 'P30'], ['C001', 'FAC']]), {}, vF), 'Factoring fees'), -6);

// 3. deposit 50% on the order date, rest factored 80/3: 100 deposit + 80 advance in March, 17 in April, fee 3
rows = run(tables([['C001', 'P30'], ['C001', 'DEP50'], ['C001', 'FAC']]));
eq('deposit + advance in March', cashIn(rows, '01/03/2027'), 180);
eq('deposit + factoring: April', cashIn(rows, '01/04/2027'), 17);
eq('deposit + factoring: fee on the rest', line(rows, 'Factoring fees'), -3);
// deposit + settlement discount: discount only on the rest (2% of 100 = 2)
rows = run(tables([['C001', 'P30'], ['C001', 'DEP50'], ['C001', 'SD2']]));
eq('deposit + settlement: discount', line(rows, 'Settlement discounts'), -2);
eq('deposit + settlement: March cash', cashIn(rows, '01/03/2027'), 100 + 100 - 2);

// 4. supplier deposit 50% on the order date: half of the 50 cost paid in March, half on 30 days from the invoice
const prod = { Products: tb([{ ProductID: 'P1' }]), ProductElements: tb([{ ProductID: 'P1', SourceID: 'S1', QtyPerProduct: 1 }]), ElementSources: tb([{ SourceID: 'S1', SupplierID: 'V001', CostQ1: 0.5, Currency: 'GBP' }]) };
rows = run(tables([['V001', 'P30'], ['V001', 'DEP50']], prod), { 'Product ID': 'P1', 'Purchase Inv date': S('20/03/2027') });
eq('supplier deposit in March', cashIn(rows, '01/03/2027', 'Creditors'), -25);
eq('supplier rest in April', cashIn(rows, '01/04/2027', 'Creditors'), -25);
eq('product cost unchanged', line(rows, 'Direct product costs'), -50);

// 5. a case changes the factoring fee to 5%
rows = run(tables([['C001', 'P30'], ['C001', 'FAC']]), {}, Object.assign({}, values, { [T.termCaseRef('FAC', 'Fee')]: 0.05 }));
eq('case: fee 5%', line(rows, 'Factoring fees'), -10);

// 6. everything with VAT: balances every month and clears
const v2 = Object.assign({}, values, { VatRate: 0.2 });
const tAll = tables([['C001', 'P30'], ['C001', 'DEP30'], ['C001', 'FAC'], ['V001', 'P30'], ['V001', 'DEP50']], prod);
rows = T.buildLedger({ tables: Object.assign(tAll, { Orders: tb([order({ 'Product ID': 'P1', 'Purchase Inv date': S('20/03/2027'), 'Order Freq': 'Monthly', Repeats: 6 })]) }), values: v2 }).rows;
const months = T.monthsBetween(values._PlanStart, values.Plan_End);
const bal = T.ledgerBalances(rows, 'Budget', 'B', months.map(m => T.addMonths(m, 1) - 1), 1000);
eq('balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
eq('February debtors negative (deposit received)', Math.round(bal[1].Debtors * 100) / 100, -72);
const last = bal[bal.length - 1];
eq('debtors cleared', Math.round(last.Debtors * 100) / 100, 0);
eq('creditors cleared', Math.round(last.Creditors * 100) / 100, 0);
console.log(fails ? fails + ' FAILED' : 'all passed');


