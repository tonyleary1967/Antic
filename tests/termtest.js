// Worked examples for live contract terms (step 2): one customer, one order, known answers.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'ledger.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

function tables(extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' }, { EntityID: 'C002', Name: 'Other', Relationship: 'Customer', TypeID: 'T01' },
      { EntityID: 'V001', Name: 'Printer', Relationship: 'Supplier', TypeID: 'T05' }]),
    TermTypes: tb([{ TermTypeID: 'TT01', TermType: 'Fee' }, { TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT04', TermType: 'Returns' }]),
    CommercialTerms: tb([
      { TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'P60E', TermTypeID: 'TT02', Name: '60 days EOM' }, { TermID: 'P90', TermTypeID: 'TT02', Name: '90 days' },
      { TermID: 'R50', TermTypeID: 'TT04', Name: 'Returns 50%' }, { TermID: 'F10', TermTypeID: 'TT01', Name: 'Fee 10p' }, { TermID: 'F5P', TermTypeID: 'TT01', Name: 'Fee 5%' }]),
    TermParameters: tb([
      { TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'P60E', ParameterName: 'Days to pay', ParameterValue: 60, Unit: 'days' }, { TermID: 'P60E', ParameterName: 'Counted from', ParameterValue: 'End of month', Unit: 'text' },
      { TermID: 'P90', ParameterName: 'Days to pay', ParameterValue: 90, Unit: 'days' },
      { TermID: 'R50', ParameterName: 'Max returns', ParameterValue: 0.5, Unit: '%' }, { TermID: 'R50', ParameterName: 'Return window', ParameterValue: 45, Unit: 'days' },
      { TermID: 'F10', ParameterName: 'Amount per unit', ParameterValue: 0.1, Unit: '£' }, { TermID: 'F5P', ParameterName: 'Share of sales', ParameterValue: 0.05, Unit: '%' }]),
    EntityContracts: tb([]), DefaultTerms: tb([]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Quantity: 100,
  'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values }).rows;
const line = (rows, l, f = 'Amount') => rows.filter(r => r.Line === l).reduce((s, r) => s + r[f], 0);
const cashMonth = (rows) => rows.filter(r => r.Line === 'Sales' && r.Cash).map(r => T.formatDate(r.CashPeriod)).join(',');

// 1. contract payment 30 days: shipped 15/03 -> paid 14/04 (April)
let t = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'P30' }]) });
eq('30 days: cash month', cashMonth(run(t)), '01/04/2027');
// 2. 60 days EOM: end of March 31/03 + 60 = 30/05 (May)
t = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'P60E' }]) });
eq('60 days EOM: cash month', cashMonth(run(t)), '01/05/2027');
eq('payDate 60 EOM', T.formatDate(T.payDate(S('15/03/2027'), { days: 60, eom: true })), '30/05/2027');
// 3. dated contracts: 30 days until 31/03/2027, 90 days from 01/04/2027. Order dated 10/03 uses 30; dated 10/04 uses 90
t = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'P30', End: S('31/03/2027') }, { EntityID: 'C001', TermID: 'P90', Start: S('01/04/2027') }]) });
eq('dated: March order', cashMonth(run(t)), '01/04/2027');
eq('dated: April order', cashMonth(run(tables({ EntityContracts: t.EntityContracts }), { 'Order Date': S('10/04/2027'), 'Shipment Date': S('15/04/2027') })), '01/07/2027');
// 4. type default (Key Account T02 -> 90 days) and business default (all customers -> 30 days)
t = tables({ DefaultTerms: tb([{ Relationship: 'Customer', TypeID: 'T02', TermID: 'P90' }, { Relationship: 'Customer', TypeID: null, TermID: 'P30' }]) });
eq('type default', cashMonth(run(t)), '01/06/2027');
eq('business default', cashMonth(run(t, { 'Customer ID': 'C002' })), '01/04/2027');
// contract beats the type default
t.EntityContracts = tb([{ EntityID: 'C001', TermID: 'P60E' }]);
eq('contract beats default', cashMonth(run(t)), '01/05/2027');
// 5. returns from terms (plans only): 50% of 200 = 100, credited 45 days after 15/03 = 29/04
t = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'R50' }, { EntityID: 'C001', TermID: 'F10' }]) });
let rows = run(t);
eq('live returns', line(rows, 'Returns'), -100);
eq('returns period', T.formatDate(rows.find(r => r.Line === 'Returns').Period), '01/04/2027');
eq('live fee per unit', line(rows, 'Customer fees'), -10);
// order's own values win: Returns Enabled FALSE and Unit Fee 0
rows = run(t, { 'Returns Enabled': false, 'Returns Value': 0, 'Unit Fee': 0, 'Unit Fees': 0, 'Unit Fee Basis': '£/unit' });
eq('order override: no returns', line(rows, 'Returns'), 0);
eq('order override: no fee', line(rows, 'Customer fees'), 0);
// actuals take only the order's values
rows = run(t, { Status: 'Firm', RepCat: 'Actual' });
eq('actual: no live returns', line(rows, 'Returns'), 0);
eq('actual: no live fee', line(rows, 'Customer fees'), 0);
// % fee: 5% of 200 = 10
t = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'F5P' }]) });
eq('live fee %', line(run(t), 'Customer fees'), -10);
// sell price adjust applies to live returns and % fees
rows = T.buildLedger({ tables: Object.assign(tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'R50' }, { EntityID: 'C001', TermID: 'F5P' }]) }), { Orders: tb([order()]) }), values: Object.assign({}, values, { SP_Adjust: 0.1 }) }).rows;
eq('SP adjust: returns', line(rows, 'Returns'), -110);
eq('SP adjust: % fee', line(rows, 'Customer fees'), -11);
// 6. balance check still zero with live terms and VAT
const v2 = Object.assign({}, values, { VatRate: 0.2 });
const t6 = Object.assign(tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'R50' }, { EntityID: 'C001', TermID: 'F10' }, { EntityID: 'C001', TermID: 'P60E' }]) }), { Orders: tb([order()]) });
rows = T.buildLedger({ tables: t6, values: v2 }).rows;
const months = T.monthsBetween(values._PlanStart, values.Plan_End);
const bal = T.ledgerBalances(rows, 'Budget', 'B', months.map(m => T.addMonths(m, 1) - 1), 1000);
eq('balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
eq('debtors cleared by year end', Math.round(bal[bal.length - 1].Debtors * 100) / 100, 0);
// 7. supplier payment term for product cost: 60 days EOM from purchase invoice 05/03 -> 30/05
const t7 = tables({ EntityContracts: tb([{ EntityID: 'V001', TermID: 'P60E' }]), Products: tb([{ ProductID: 'P1' }]),
  ProductElements: tb([{ ProductID: 'P1', SourceID: 'S1', QtyPerProduct: 1 }]), ElementSources: tb([{ SourceID: 'S1', SupplierID: 'V001', CostQ1: 0.5, Currency: 'GBP' }]) });
rows = run(t7, { 'Product ID': 'P1', 'Purchase Inv date': S('05/03/2027') });
const pc = rows.find(r => !!r.Supply);
eq('supplier EOM cash month', T.formatDate(pc.CashPeriod), '01/05/2027');
eq('product cost', pc.Amount, -50);
console.log(fails ? fails + ' FAILED' : 'all passed');

