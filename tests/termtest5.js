// Worked examples for step 5: royalties, marketing contributions and late payment.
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
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' }, { EntityID: 'V001', Name: 'Printer', Relationship: 'Supplier', TypeID: 'T05' },
      { EntityID: 'V009', Name: 'Artist Ltd', Relationship: 'Supplier', TypeID: 'T05' }]),
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT04', TermType: 'Returns' }, { TermTypeID: 'TT05', TermType: 'Interest' }, { TermTypeID: 'TT12', TermType: 'Factoring' },
      { TermTypeID: 'TT13', TermType: 'Royalty' }, { TermTypeID: 'TT14', TermType: 'Marketing contribution' }]),
    CommercialTerms: tb([
      { TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'R50', TermTypeID: 'TT04', Name: 'Returns 50%' }, { TermID: 'FAC', TermTypeID: 'TT12', Name: 'Factor 80/3' },
      { TermID: 'ROY10', TermTypeID: 'TT13', Name: 'Royalty 10% on FLT' }, { TermID: 'ROYU', TermTypeID: 'TT13', Name: 'Royalty 5p a unit, all' },
      { TermID: 'MC3', TermTypeID: 'TT14', Name: 'Marketing 3% quarterly' },
      { TermID: 'LATE', TermTypeID: 'TT05', Name: '15 days late, 8%' }, { TermID: 'LATE0', TermTypeID: 'TT05', Name: '15 days late' }, { TermID: 'OLDINT', TermTypeID: 'TT05', Name: 'Old interest term' }]),
    TermParameters: tb([
      { TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'R50', ParameterName: 'Max returns', ParameterValue: 0.5, Unit: '%' }, { TermID: 'R50', ParameterName: 'Return window', ParameterValue: 45, Unit: 'days' },
      { TermID: 'FAC', ParameterName: 'Advance', ParameterValue: 0.8, Unit: '%' }, { TermID: 'FAC', ParameterName: 'Fee', ParameterValue: 0.03, Unit: '%' },
      { TermID: 'ROY10', ParameterName: 'Royalty', ParameterValue: 0.1, Unit: '%' }, { TermID: 'ROY10', ParameterName: 'Products', ParameterValue: 'FLT-0001, Other card', Unit: 'text' }, { TermID: 'ROY10', ParameterName: 'Paid', ParameterValue: 'Quarterly', Unit: 'text' },
      { TermID: 'ROYU', ParameterName: 'Amount per unit', ParameterValue: 0.05, Unit: '£' }, { TermID: 'ROYU', ParameterName: 'Paid', ParameterValue: 'Yearly', Unit: 'text' }, { TermID: 'ROYU', ParameterName: 'Days after period end', ParameterValue: 60, Unit: 'days' },
      { TermID: 'MC3', ParameterName: 'Contribution', ParameterValue: 0.03, Unit: '%' }, { TermID: 'MC3', ParameterName: 'Paid', ParameterValue: 'Quarterly', Unit: 'text' },
      { TermID: 'LATE', ParameterName: 'Days late', ParameterValue: 15, Unit: 'days' }, { TermID: 'LATE', ParameterName: 'Interest rate', ParameterValue: 0.08, Unit: '%' },
      { TermID: 'LATE0', ParameterName: 'Days late', ParameterValue: 15, Unit: 'days' },
      { TermID: 'OLDINT', ParameterName: 'Days to start', ParameterValue: 30, Unit: 'days' }, { TermID: 'OLDINT', ParameterName: 'Interest rate', ParameterValue: 0.05, Unit: '%' }]),
    EntityContracts: tb(links.map(([e, t]) => ({ EntityID: e, TermID: t }))), DefaultTerms: tb([]),
    Products: tb([{ ProductID: 'P1', SKU: 'FLT-0001', Name: 'Flat card' }, { ProductID: 'P2', SKU: 'PUP-0001', Name: 'Pop-up card' }]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Customer: 'Shop', Quantity: 100,
  'Product ID': 'P1', 'Product Ordered': 'Flat card', 'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o, v = values) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values: v }).rows;
const line = (rows, l, f = 'Amount') => rows.filter(r => r.Line === l).reduce((s, r) => s + r[f], 0);
const cashIn = (rows, month, bal = 'Debtors') => rows.filter(r => r.Balance === bal && T.formatDate(r.CashPeriod) === month).reduce((s, r) => s + r.Cash, 0);

// 1. royalty 10% on FLT-0001 (matched by SKU), quarterly: 20 accrued in March, paid 30/04 (Q1 end + 30)
let rows = run(tables([['V009', 'ROY10']]));
eq('royalty by SKU', line(rows, 'Royalties'), -20);
let ry = rows.find(r => r.Line === 'Royalties');
eq('royalty paid in April', T.formatDate(ry.CashPeriod), '01/04/2027');
eq('royalty to the licensor', ry.Supplier, 'Artist Ltd');
eq('royalty term tag', ry.Term, 'Royalty 10% on FLT');
// not on another product; matched by name too
eq('other product: none', line(run(tables([['V009', 'ROY10']]), { 'Product ID': 'P2', 'Product Ordered': 'Pop-up card' }), 'Royalties'), 0);
eq('matched by name', line(run(tables([['V009', 'ROY10']]), { 'Product ID': 'P3', 'Product Ordered': 'Other card' }), 'Royalties'), -20);
// on net sales: with 50% returns, 10% of 100
eq('royalty after returns', line(run(tables([['V009', 'ROY10'], ['C001', 'R50']])), 'Royalties'), -10);
// per unit, every product, yearly + 60 days: 100 x 5p = 5, paid 01/03/2028 -> March 2028
rows = run(tables([['V009', 'ROYU']]), { 'Product ID': 'P2', 'Product Ordered': 'Pop-up card' });
eq('per unit royalty', line(rows, 'Royalties'), -5);
eq('yearly + 60 days (29/02/2028)', T.formatDate(rows.find(r => r.Line === 'Royalties').CashPeriod), '01/02/2028');
// two licensors on one product
eq('two licensors', line(run(tables([['V009', 'ROY10'], ['V001', 'ROYU']])), 'Royalties'), -25);
// order's own licence wins; actuals don't get royalty terms
eq('own licence: no royalty', line(run(tables([['V009', 'ROY10']]), { 'Licence Fee': 0.02, 'Licence Basis': '%' }), 'Royalties'), 0);
eq('own licence booked', line(run(tables([['V009', 'ROY10']]), { 'Licence Fee': 0.02, 'Licence Basis': '%' }), 'Licence fees'), -4);
eq('actual: no royalty', line(run(tables([['V009', 'ROY10']]), { Status: 'Firm', RepCat: 'Actual' }), 'Royalties'), 0);

// 2. marketing contribution 3% quarterly: 6 under Overheads, paid in April
rows = run(tables([['C001', 'MC3']]));
eq('marketing contribution', line(rows, 'Marketing contributions'), -6);
const mc = rows.find(r => r.Line === 'Marketing contributions');
eq('in Overheads', mc.Section, 'Overheads');
eq('paid in April', T.formatDate(mc.CashPeriod), '01/04/2027');
eq('customer on the row', mc.Customer, 'Shop');

// 3. late payment: 30 days + 15 late -> shipped 15/03 paid 29/04 (April); 8% a year for 15 days on 200 = 0.66
rows = run(tables([['C001', 'P30'], ['C001', 'LATE']]), { 'Shipment Date': S('20/03/2027') });
eq('late: paid in May (20/03 + 45 = 04/05)', cashIn(rows, '01/05/2027'), 200);
eq('late interest', line(rows, 'Late payment interest'), 200 * 0.08 * 15 / 365);
rows = run(tables([['C001', 'P30'], ['C001', 'LATE0']]), { 'Shipment Date': S('20/03/2027') });
eq('no rate: no interest', line(rows, 'Late payment interest'), 0);
eq('no rate: still late', cashIn(rows, '01/05/2027'), 200);
// actuals: late but no interest
rows = run(tables([['C001', 'P30'], ['C001', 'LATE']]), { 'Shipment Date': S('20/03/2027'), Status: 'Firm', RepCat: 'Actual' });
eq('actual: late', cashIn(rows, '01/05/2027'), 200);
eq('actual: no interest', line(rows, 'Late payment interest'), 0);
// factored: balance late, no interest to the business
rows = run(tables([['C001', 'P30'], ['C001', 'LATE'], ['C001', 'FAC']]), { 'Shipment Date': S('20/03/2027') });
eq('factored: no interest', line(rows, 'Late payment interest'), 0);
eq('factored: balance late', cashIn(rows, '01/05/2027'), 34);
// an old Interest term with only "Days to start" changes nothing
rows = run(tables([['C001', 'P30'], ['C001', 'OLDINT']]));
eq('old interest term: on time', cashIn(rows, '01/04/2027'), 200);
eq('old interest term: no interest', line(rows, 'Late payment interest'), 0);

// 4. supplier paid late with interest (cost): 0.5 x 100 = 50, 30 days + 15
const prod = { ProductElements: tb([{ ProductID: 'P1', SourceID: 'S1', QtyPerProduct: 1 }]), ElementSources: tb([{ SourceID: 'S1', SupplierID: 'V001', CostQ1: 0.5, Currency: 'GBP' }]) };
rows = run(tables([['V001', 'P30'], ['V001', 'LATE']], prod), { 'Purchase Inv date': S('20/03/2027') });
eq('supplier paid in May', cashIn(rows, '01/05/2027', 'Creditors'), -50);
eq('supplier late interest', line(rows, 'Late payment interest'), -50 * 0.08 * 15 / 365);
// overhead from a late-paying supplier: 30 + 15 days
const oh = { Accounts: tb([{ AccountID: 'A1', Name: 'Rent', GroupID: 'G1' }]), AccountGroups: tb([{ GroupID: 'G1', Name: 'Premises', Section: 'Overheads' }]),
  Overheads: tb([{ OverheadID: 'OH1', Scenario: 'Budget', AccountID: 'A1', Amount: 100, StartDate: S('20/03/2027'), Frequency: 'Lump-Sum', SupplierID: 'V001' }]) };
rows = T.buildLedger({ tables: tables([['V001', 'P30'], ['V001', 'LATE']], oh), values }).rows.filter(r => r.Source === 'Overhead');
eq('overhead paid late', T.formatDate(rows[0].CashPeriod), '01/05/2027');

// 5. a case changes the royalty to 15%
eq('case: royalty 15%', line(run(tables([['V009', 'ROY10']]), {}, Object.assign({}, values, { [T.termCaseRef('ROY10', 'Royalty')]: 0.15 })), 'Royalties'), -30);

// 6. all together with VAT: balances and clears
const v2 = Object.assign({}, values, { VatRate: 0.2, Plan_End: S('31/12/2028') });
const tAll = tables([['C001', 'P30'], ['C001', 'LATE'], ['C001', 'MC3'], ['C001', 'R50'], ['V009', 'ROY10'], ['V001', 'ROYU'], ['V001', 'P30'], ['V001', 'LATE']], prod);
rows = T.buildLedger({ tables: Object.assign(tAll, { Orders: tb([order({ 'Purchase Inv date': S('20/03/2027'), 'Order Freq': 'Monthly', Repeats: 6 })]) }), values: v2 }).rows;
const months = T.monthsBetween(values._PlanStart, v2.Plan_End);
const bal = T.ledgerBalances(rows, 'Budget', 'B', months.map(m => T.addMonths(m, 1) - 1), 1000);
eq('balance check', bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
const last = bal[bal.length - 1];
eq('debtors cleared', Math.round(last.Debtors * 100) / 100, 0);
eq('creditors cleared', Math.round(last.Creditors * 100) / 100, 0);
console.log(fails ? fails + ' FAILED' : 'all passed');
