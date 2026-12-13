// Worked examples for several fee terms at once (docs/concurrent-fees-proposal.md)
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
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' }, { EntityID: 'C002', Name: 'Other', Relationship: 'Customer', TypeID: 'T01' }]),
    TermTypes: tb([{ TermTypeID: 'TT01', TermType: 'Fee' }, { TermTypeID: 'TT04', TermType: 'Returns' }, { TermTypeID: 'TT05', TermType: 'Discount' }]),
    Products: tb([{ ProductID: 'P1', Name: 'Flat card', SKU: 'FLT-001' }, { ProductID: 'P2', Name: 'Boxed set', SKU: 'BOX-001' }]),
    CommercialTerms: tb([
      { TermID: 'LIST', TermTypeID: 'TT01', Name: 'Listing 5p' }, { TermID: 'EPOS', TermTypeID: 'TT01', Name: 'EPOS 1%' }, { TermID: 'WH', TermTypeID: 'TT01', Name: 'Warehouse 2p' },
      { TermID: 'BOXF', TermTypeID: 'TT01', Name: 'Box display 3%' }, { TermID: 'DEF', TermTypeID: 'TT01', Name: 'Default 10p' }, { TermID: 'DEF2', TermTypeID: 'TT01', Name: 'Default 2%' },
      { TermID: 'R50', TermTypeID: 'TT04', Name: 'Returns 50%' }, { TermID: 'D10', TermTypeID: 'TT05', Name: 'Discount 10%' }]),
    TermParameters: tb([
      { TermID: 'LIST', ParameterName: 'Amount per unit', ParameterValue: 0.05, Unit: '£' },
      { TermID: 'EPOS', ParameterName: 'Share of sales', ParameterValue: 0.01, Unit: '%' },
      { TermID: 'WH', ParameterName: 'Amount per unit', ParameterValue: 0.02, Unit: '£' },
      { TermID: 'BOXF', ParameterName: 'Share of sales', ParameterValue: 0.03, Unit: '%' }, { TermID: 'BOXF', ParameterName: 'Products', ParameterValue: 'BOX-001, Gift tin', Unit: 'text' },
      { TermID: 'DEF', ParameterName: 'Amount per unit', ParameterValue: 0.1, Unit: '£' },
      { TermID: 'DEF2', ParameterName: 'Share of sales', ParameterValue: 0.02, Unit: '%' },
      { TermID: 'R50', ParameterName: 'Max returns', ParameterValue: 0.5, Unit: '%' }, { TermID: 'R50', ParameterName: 'Return window', ParameterValue: 45, Unit: 'days' },
      { TermID: 'D10', ParameterName: 'Discount', ParameterValue: 0.1, Unit: '%' }]),
    EntityContracts: tb([]), DefaultTerms: tb([]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Quantity: 100,
  'Product ID': 'P1', 'Product Ordered': 'Flat card',
  'Order Value': 200, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('15/03/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP' };
const run = (t, o, v = values) => T.buildLedger({ tables: Object.assign(t, { Orders: tb([order(o)]) }), values: v }).rows;
const fees = rows => rows.filter(r => r.Line === 'Customer fees');
const total = rows => fees(rows).reduce((s, r) => s + r.Amount, 0);
const byTerm = (rows, name) => fees(rows).filter(r => r.Term === name).reduce((s, r) => s + r.Amount, 0);
const ec = (...ids) => tb(ids.map(x => typeof x === 'string' ? { EntityID: 'C001', TermID: x } : Object.assign({ EntityID: 'C001' }, x)));

// 1. two fees: 5p x 100 = 5, 1% of 200 = 2
let rows = run(tables({ EntityContracts: ec('LIST', 'EPOS') }));
eq('two fees: total', total(rows), -7);
eq('two fees: rows', fees(rows).length, 2);
eq('two fees: listing row', byTerm(rows, 'Listing 5p'), -5);
eq('two fees: EPOS row', byTerm(rows, 'EPOS 1%'), -2);
// 2. three fees
rows = run(tables({ EntityContracts: ec('LIST', 'EPOS', 'WH') }));
eq('three fees: total', total(rows), -9);
eq('three fees: warehouse', byTerm(rows, 'Warehouse 2p'), -2);
// fee cash: taken off what the customer pays, on the settlement date
eq('fee cash = amount', fees(rows).reduce((s, r) => s + r.Cash, 0), -9);
// 3. dated fees: warehouse only from 01/04/2027
const dated = () => tables({ EntityContracts: ec('LIST', { TermID: 'WH', Start: S('01/04/2027') }) });
eq('dated: March order (before)', total(run(dated())), -5);
eq('dated: April order (after)', total(run(dated(), { 'Order Date': S('10/04/2027'), 'Shipment Date': S('15/04/2027') })), -7);
// listing ends 31/03: April order has only warehouse
const ended = () => tables({ EntityContracts: ec({ TermID: 'LIST', End: S('31/03/2027') }, { TermID: 'WH', Start: S('01/04/2027') }) });
eq('ended: April order', total(run(ended(), { 'Order Date': S('10/04/2027'), 'Shipment Date': S('15/04/2027') })), -2);
// 4. defaults: the customer's own fees replace the defaults
const defs = tb([{ Relationship: 'Customer', TypeID: 'T02', TermID: 'DEF' }, { Relationship: 'Customer', TypeID: 'T02', TermID: 'DEF2' }, { Relationship: 'Customer', TypeID: null, TermID: 'WH' }]);
eq('type defaults: both apply', total(run(tables({ DefaultTerms: defs }))), -14);   // 10 + 4
eq('own fees replace defaults', total(run(tables({ DefaultTerms: defs, EntityContracts: ec('EPOS') }))), -2);
eq('all-customer default for other type', total(run(tables({ DefaultTerms: defs }), { 'Customer ID': 'C002' })), -2);
// own fee that has ended: the defaults apply again
eq('own fee ended: defaults', total(run(tables({ DefaultTerms: defs, EntityContracts: ec({ TermID: 'EPOS', End: S('28/02/2027') }) }))), -14);
// 5. Products filter: box display 3% only on BOX-001 (matched by SKU) or "Gift tin"
const withBox = () => tables({ EntityContracts: ec('LIST', 'BOXF') });
eq('product filter: flat card', total(run(withBox())), -5);
eq('product filter: boxed set', total(run(withBox(), { 'Product ID': 'P2', 'Product Ordered': 'Boxed set' })), -11);   // 5 + 6
eq('product filter by name', total(run(withBox(), { 'Product ID': 'PX', 'Product Ordered': 'Gift tin' })), -11);
// resolver directly
const R = T.termResolver(tables({ EntityContracts: ec('LIST', 'BOXF') }));
eq('resolver: all without keys', R.fees('C001', S('10/03/2027')).length, 2);
eq('resolver: flat card keys', R.fees('C001', S('10/03/2027'), ['P1', 'FLT-001', 'Flat card']).length, 1);
eq('resolver: fee() is the first', R.fee('C001', S('10/03/2027')).term.TermID, 'LIST');
eq('resolver: none', R.fees('C002', S('10/03/2027')).length, 0);
eq('resolver: fee() none', R.fee('C002', S('10/03/2027')), null);
// 6. the order's own fee replaces all the term fees
rows = run(tables({ EntityContracts: ec('LIST', 'EPOS', 'WH') }), { 'Unit Fee': 0.03, 'Unit Fees': 3, 'Unit Fee Basis': '£/unit' });
eq('own fee replaces: total', total(rows), -3);
eq('own fee replaces: rows', fees(rows).length, 1);
eq('own fee 0: no fees', total(run(tables({ EntityContracts: ec('LIST', 'EPOS') }), { 'Unit Fee': 0, 'Unit Fees': 0, 'Unit Fee Basis': '£/unit' })), 0);
// 7. actuals take only the order
eq('actual: no term fees', total(run(tables({ EntityContracts: ec('LIST', 'EPOS') }), { Status: 'Firm', RepCat: 'Actual' })), 0);
// 8. a return order: per-unit fees reverse, % fees follow the (negative) value
rows = run(tables({ EntityContracts: ec('LIST', 'EPOS') }), { Type: 'Return', 'Order Value': -200 });
eq('return: listing reverses', byTerm(rows, 'Listing 5p'), 5);
eq('return: EPOS reverses', byTerm(rows, 'EPOS 1%'), 2);
// 9. % fees are of the value after a trade discount (200 - 10% = 180 -> 1% = 1.80)
eq('% fee after discount', byTerm(run(tables({ EntityContracts: ec('LIST', 'EPOS', 'D10') })), 'EPOS 1%'), -1.8);
// 10. a case changes one fee only
const t10 = tables({ EntityContracts: ec('LIST', 'EPOS') });
t10.TermParameters = tb(T.termParamsForCase(t10.TermParameters.rows, { [T.termCaseRef('LIST', 'Amount per unit')]: 0.08 }));
rows = run(t10);
eq('case: listing changed', byTerm(rows, 'Listing 5p'), -8);
eq('case: EPOS unchanged', byTerm(rows, 'EPOS 1%'), -2);
// 11. Fee is no longer single; other kinds still are
eq('Fee not single', T.SINGLE_TERM_TYPES.includes('Fee'), false);
eq('Returns still single', T.SINGLE_TERM_TYPES.includes('Returns'), true);
eq('Fee kind has Products', T.TERM_KINDS.Fee.params.some(p => p.name === 'Products' && p.optional), true);
// 12. the same fee linked twice counts once
eq('duplicate link counts once', total(run(tables({ EntityContracts: ec('LIST', 'LIST') }))), -5);
// 13. VAT: balance still zero with fees and VAT
rows = run(tables({ EntityContracts: ec('LIST', 'EPOS', 'R50') }), {}, Object.assign({}, values, { VatRate: 0.2 }));
const bal = rows.filter(r => r.Balance === 'Debtors').reduce((s, r) => s + (r.Amount || 0) + (r.VAT || 0) - (r.Cash || 0), 0);
eq('debtors clear', bal, 0);

console.log(fails ? `\n${fails} FAILED` : '\nall passed');
