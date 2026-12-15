// Worked examples for the Adjusters split (Business parameters → Adjusters, Payroll settings; factoring stays a business parameter)
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({ classList: { add() {} }, setAttribute() {}, append() {}, addEventListener() {} }), createTextNode: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Node: function () {} };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'ledger.js', 'access.js', 'records.js', 'screens/cases.js', 'screens/parameters.js', 'screens/adjusters.js'])
  vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

function tables(extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' }, { EntityID: 'C002', Name: 'Other', Relationship: 'Customer', TypeID: 'T01' }]),
    TermTypes: tb([{ TermTypeID: 'TT01', TermType: 'Fee' }, { TermTypeID: 'TT09', TermType: 'Factoring' }]),
    CommercialTerms: tb([{ TermID: 'CT001', TermTypeID: 'TT09', Name: 'Own factoring', AppliesTo: 'Customer' }]),
    TermParameters: tb([{ TermParamID: 'TP0001', TermID: 'CT001', ParameterName: 'Advance', ParameterValue: 0.6, Unit: '%' }, { TermParamID: 'TP0002', TermID: 'CT001', ParameterName: 'Fee', ParameterValue: 0.05, Unit: '%' }]),
    EntityContracts: tb([]), DefaultTerms: tb([]), Products: tb([]),
    Orders: tb([]), Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]), Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Actual' }]),
    Cases: tb([{ CaseID: 'CS01', Name: 'Slow factor', Active: 'Yes' }, { CaseID: 'CS02', Name: 'Prices', Active: 'Yes' }]),
    CaseValues: tb([{ CaseValueID: 'CV001', CaseID: 'CS01', Parameter: 'Factor_OnDelivery', Value: 0.5 }, { CaseValueID: 'CV002', CaseID: 'CS02', Parameter: 'SP_Adjust', Value: 0.05 }])
  }, extra);
}
const order = (o = {}) => Object.assign({ ID: 'O1', 'Order Date': S('10/03/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Quantity: 100,
  'Order Value': 1000, 'Order Cost': 0, 'Shipment Date': S('15/03/2027'), 'Customer Settlement Date': S('14/05/2027'), 'Entry Status': 'Active' }, o);
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP', Factor_OnDelivery: 0.75, Factor_OnSettlement: 0.23 };
const orders = () => tb([order(), order({ ID: 'O2', 'Customer ID': 'C002' })]);
/** cash by customer and date: a fingerprint of the factoring effect */
function cash(t, v) {
  const rows = T.buildLedger({ tables: Object.assign({}, t, { Orders: orders() }), values: v }).rows;
  const m = {};
  for (const r of rows) if (r.Cash) { const k = r.SourceID + '|' + r.CashPeriod + '|' + r.Line + '|' + r.Balance; m[k] = +((m[k] || 0) + r.Cash).toFixed(4); }
  return JSON.stringify(Object.keys(m).sort().map(k => [k, m[k]]));
}
const caseSet = (t, v, name) => T.caseValueSets(t.Cases, t.CaseValues, v).find(c => c.name === name).values;

(async () => {
  // 1. factoring is a business parameter: every customer without its own Factoring term is factored
  const t0 = tables(), base = cash(t0, values);
  const o2 = JSON.parse(base).filter(x => x[0].startsWith('O2|'));
  eq('business factoring: advance on invoice', o2.find(x => x[0].includes('|46447|'))[1], 750);
  eq('business factoring: rest on settlement', o2.find(x => x[0].includes('|46508|'))[1], 230);
  // 2. a customer's own Factoring term is the exception
  const own = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'CT001' }]) });
  const ownCash = JSON.parse(cash(own, values));
  eq('own term: C001 advance 60%', ownCash.find(x => x[0].startsWith('O1|46447|'))[1], 600);
  eq('own term: C002 still on the facility', ownCash.find(x => x[0].startsWith('O2|46447|'))[1], 750);
  const out = tables({ TermParameters: tb([{ TermParamID: 'TP0001', TermID: 'CT001', ParameterName: 'Advance', ParameterValue: 0, Unit: '%' }, { TermParamID: 'TP0002', TermID: 'CT001', ParameterName: 'Fee', ParameterValue: 0, Unit: '%' }]),
    EntityContracts: tb([{ EntityID: 'C001', TermID: 'CT001' }]) });
  const outCash = JSON.parse(cash(out, values));
  eq('excluded customer: paid in full on settlement', outCash.filter(x => x[0].startsWith('O1|')).map(x => x[1]).join(','), '1000');
  // 3. a case can change the business factoring
  const caseCash = JSON.parse(cash(t0, caseSet(t0, values, 'Slow factor')));
  eq('case: advance 50%', caseCash.find(x => x[0].startsWith('O2|46447|'))[1], 500);
  eq('no factoring at 0 and 0', JSON.parse(cash(t0, Object.assign({}, values, { Factor_OnDelivery: 0, Factor_OnSettlement: 0 }))).filter(x => x[0].startsWith('O2|')).length, 1);
  // 4. where it lives
  const fg = T.PARAMETER_GROUPS.find(g => g.items.some(i => i.ref === 'Factor_OnDelivery'));
  eq('factoring on Business parameters', !!fg && fg.items.map(i => i.ref).join(','), 'Factor_OnDelivery,Factor_OnSettlement');
  const note = fg.items[1].note;
  eq('fee note', note({ Factor_OnDelivery: 0.75, Factor_OnSettlement: 0.23 }), 'The factor’s fee is the rest: ' + T.formatPct(0.02, 2));
  eq('fee note: none', note({ Factor_OnDelivery: 0, Factor_OnSettlement: 0 }), 'Not factored');
  eq('fee note: over 100%', note({ Factor_OnDelivery: 0.8, Factor_OnSettlement: 0.3 }), 'These add up to more than 100%');
  eq('factoring is a case parameter', ['Factor_OnDelivery', 'Factor_OnSettlement'].every(r => T.CASE_PARAMS.some(p => p.ref === r)), true);
  eq('factoring is not a default term', T.DEFAULTABLE_KINDS.includes('Factoring'), false);
  eq('one factoring term per customer', T.SINGLE_TERM_TYPES.includes('Factoring'), true);

  // 7. adjuster grid changes
  const adj = T.ADJUSTERS.filter(a => ['SP_Adjust', '_DebtorDelay'].includes(a.ref));
  const cases = [{ CaseID: 'CS01' }, { CaseID: 'CS02' }];
  const rows = [{ CaseValueID: 'CV001', CaseID: 'CS01', Parameter: 'SP_Adjust', Value: 0.05 }, { CaseValueID: 'CV002', CaseID: 'CS02', Parameter: 'SP_Adjust', Value: 0.1 },
    { CaseValueID: 'CV003', CaseID: 'CS02', Parameter: 'SP_Adjust', Value: 0.2 }];
  const orig = { base: { SP_Adjust: '13', _DebtorDelay: '0' }, cases: { 'CS01|SP_Adjust': '5', 'CS02|SP_Adjust': '10', 'CS01|_DebtorDelay': '', 'CS02|_DebtorDelay': '' } };
  const edit = { base: { SP_Adjust: '12.5', _DebtorDelay: '0' }, cases: { 'CS01|SP_Adjust': '', 'CS02|SP_Adjust': '-3', 'CS01|_DebtorDelay': '15', 'CS02|_DebtorDelay': '' } };
  let n = 0; const ch = T.adjusterChanges(adj, cases, rows, orig, edit, () => 'NEW' + (++n));
  eq('base value written as a fraction', JSON.stringify(ch.values), JSON.stringify({ SP_Adjust: 0.125 }));
  eq('blank case value removes its row', ch.remove.includes('CV001'), true);
  eq('changed case value updates the first row', JSON.stringify(ch.update), JSON.stringify([{ key: 'CV002', values: { Value: -0.03 } }]));
  eq('a duplicate row is removed', ch.remove.includes('CV003'), true);
  eq('new case value added', JSON.stringify(ch.add), JSON.stringify([{ CaseValueID: 'NEW1', CaseID: 'CS01', Parameter: '_DebtorDelay', Value: 15 }]));
  const sp = T.ADJUSTERS[0], dd = T.ADJUSTERS.find(a => a.ref === '_DebtorDelay');
  eq('problem: blank base', T.adjusterProblem(sp, '', false) !== '', true);
  eq('problem: blank case ok', T.adjusterProblem(sp, '', true), '');
  eq('problem: negative % ok', T.adjusterProblem(sp, '-5', false), '');
  eq('problem: -100% refused', T.adjusterProblem(sp, '-100', false) !== '', true);
  eq('problem: part days refused', T.adjusterProblem(dd, '2.5', false) !== '', true);
  eq('problem: negative days refused', T.adjusterProblem(dd, '-1', false) !== '', true);

  // 8. what moved where
  const bp = T.PARAMETER_GROUPS.flatMap(g => g.items.map(i => i.ref));
  eq('no adjuster left on Business parameters', T.ADJUSTERS.some(a => bp.includes(a.ref)), false);
  eq('no NI on Business parameters', bp.some(r => /^_NI/.test(r)), false);
  eq('NI on Payroll settings', T.PAYROLL_PARAMETER_GROUPS[0].items.map(i => i.ref).join(','), '_NILower,_NIUpper,_NIEmployer');
  eq('adjusters still in a case', T.ADJUSTERS.every(a => T.CASE_PARAMS.some(p => p.ref === a.ref && p.group === 'Adjusters')), true);

  // 9. roles: Adjusters takes the Parameter cases level for a role saved before it existed
  const access = { roles: [{ RoleID: 'RL09', Name: 'Planner' }, { RoleID: 'RL03' }], perms: [{ RoleID: 'RL09', Area: 'cases', Level: 'Edit' }, { RoleID: 'RL09', Area: 'parameters', Level: 'View' }] };
  eq('custom role: inherits cases level', T.roleLevels(access, 'RL09').adjusters, 2);
  access.perms.push({ RoleID: 'RL09', Area: 'adjusters', Level: 'View' });
  eq('custom role: own level wins once saved', T.roleLevels(access, 'RL09').adjusters, 1);
  eq('data enterer preset: view', T.roleLevels(access, 'RL03').adjusters, 1);

  console.log(fails ? `${fails} FAILED` : 'All passed');
  process.exitCode = fails ? 1 : 0;
})();
