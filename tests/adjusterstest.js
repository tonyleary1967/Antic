// Worked examples for the Adjusters split (Business parameters → Adjusters, Payroll settings, factoring as a default term)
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
/** an in-memory store: tables and named values */
function memStore(t, v) {
  return {
    t, v,
    async loadTables(names) { return Object.fromEntries(names.map(n => [n, { rows: t[n].rows }])); },
    async addRows(n, rows) { t[n].rows.push(...rows.map(r => Object.assign({}, r))); },
    async deleteRows(n, key, ids) { t[n] = tb(t[n].rows.filter(r => !ids.includes(r[key]))); },
    async updateRows(n, key, ups) { for (const u of ups) Object.assign(t[n].rows.find(r => r[key] === u.key), u.values); },
    async writeValues(o) { Object.assign(v, o); }
  };
}
const caseSet = (t, v, name) => T.caseValueSets(t.Cases, t.CaseValues, v).find(c => c.name === name).values;

(async () => {
  // 1. factoring moves to a default term with the same figures
  const t0 = tables(), v0 = Object.assign({}, values);
  const before = cash(t0, v0), beforeCase = cash(t0, caseSet(t0, v0, 'Slow factor'));
  const plan = T.factoringMovePlan(v0, t0);
  eq('plan: fee = 1 - 75% - 23%', plan.fee, 0.02);
  eq('plan: one case value to carry', plan.caseRows.length, 1);
  const t1 = JSON.parse(JSON.stringify(t0)), v1 = Object.assign({}, v0), st = memStore(t1, v1);
  const r = await T.moveFactoringToTerm(st, v1, t1);
  eq('new term id', r.termId, 'CT002');
  eq('dashboard delivery now 0', v1.Factor_OnDelivery, 0);
  eq('dashboard settlement now 0', v1.Factor_OnSettlement, 0);
  const term = t1.CommercialTerms.rows.find(x => x.TermID === 'CT002');
  eq('term name', term.Name, 'Factoring - 75% advance, 2% fee');
  eq('term applies to', term.AppliesTo, 'Customer');
  eq('term type', term.TermTypeID, 'TT09');
  eq('default for all customers', JSON.stringify(t1.DefaultTerms.rows.map(d => [d.Relationship, d.TypeID, d.TermID])), JSON.stringify([['Customer', null, 'CT002']]));
  eq('same cash after the move (base)', cash(t1, v1), before);
  eq('factoring still happens (more than one cash date per order)', JSON.parse(before).filter(x => x[0].startsWith('O2|')).length > 1, true);
  // 2. the case that changed factoring changes the term instead, with the same figures
  eq('old case value removed', t1.CaseValues.rows.some(x => x.Parameter === 'Factor_OnDelivery'), false);
  const cv = t1.CaseValues.rows.filter(x => x.CaseID === 'CS01').map(x => x.Parameter + '=' + x.Value).sort().join(', ');
  eq('case now changes the term', cv, 'Term|CT002|Advance=0.5, Term|CT002|Fee=0.27');
  eq('same cash after the move (case)', cash(t1, caseSet(t1, v1, 'Slow factor')), beforeCase);
  eq('other case untouched', t1.CaseValues.rows.filter(x => x.CaseID === 'CS02').length, 1);
  // 3. a customer's own factoring term still wins over the new default
  const own = tables({ EntityContracts: tb([{ EntityID: 'C001', TermID: 'CT001' }]) });
  const ownBefore = cash(own, values);
  const t3 = JSON.parse(JSON.stringify(own)), v3 = Object.assign({}, values);
  await T.moveFactoringToTerm(memStore(t3, v3), v3, t3);
  eq('own term still wins', cash(t3, v3), ownBefore);
  // 4. a type default still wins over the all-customers default
  const typed = tables({ DefaultTerms: tb([{ DefaultTermID: 'DT001', Relationship: 'Customer', TypeID: 'T01', TermID: 'CT001' }]) });
  const typedBefore = cash(typed, values);
  const t4 = JSON.parse(JSON.stringify(typed)), v4 = Object.assign({}, values);
  await T.moveFactoringToTerm(memStore(t4, v4), v4, t4);
  eq('type default still wins', cash(t4, v4), typedBefore);
  // 5. an existing all-customers factoring default: nothing new, the old values are just cleared
  const ex = tables({ DefaultTerms: tb([{ DefaultTermID: 'DT001', Relationship: 'Customer', TypeID: null, TermID: 'CT001' }]) });
  const exBefore = cash(ex, values);
  const t5 = JSON.parse(JSON.stringify(ex)), v5 = Object.assign({}, values);
  const r5 = await T.moveFactoringToTerm(memStore(t5, v5), v5, t5);
  eq('existing default: no new term', r5.termId, null);
  eq('existing default: terms unchanged', t5.CommercialTerms.rows.length, 1);
  eq('existing default: values cleared', v5.Factor_OnDelivery + v5.Factor_OnSettlement, 0);
  eq('existing default: same cash', cash(t5, v5), exBefore);
  // 6. nothing to move
  eq('no factoring: no plan', T.factoringMovePlan({ Factor_OnDelivery: 0, Factor_OnSettlement: 0 }, tables()), null);
  const over = T.factoringMovePlan({ Factor_OnDelivery: 0.8, Factor_OnSettlement: 0.3 }, tables());
  eq('over 100%: flagged', over.over, true);
  eq('over 100%: fee 0', over.fee, 0);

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
  eq('no NI or factoring on Business parameters', bp.some(r => /^_NI|^Factor_/.test(r)), false);
  eq('NI on Payroll settings', T.PAYROLL_PARAMETER_GROUPS[0].items.map(i => i.ref).join(','), '_NILower,_NIUpper,_NIEmployer');
  eq('adjusters still in a case', T.ADJUSTERS.every(a => T.CASE_PARAMS.some(p => p.ref === a.ref && p.group === 'Adjusters')), true);
  eq('factoring no longer a case parameter', T.CASE_PARAMS.some(p => /^Factor_/.test(p.ref)), false);

  // 9. roles: Adjusters takes the Parameter cases level for a role saved before it existed
  const access = { roles: [{ RoleID: 'RL09', Name: 'Planner' }, { RoleID: 'RL03' }], perms: [{ RoleID: 'RL09', Area: 'cases', Level: 'Edit' }, { RoleID: 'RL09', Area: 'parameters', Level: 'View' }] };
  eq('custom role: inherits cases level', T.roleLevels(access, 'RL09').adjusters, 2);
  access.perms.push({ RoleID: 'RL09', Area: 'adjusters', Level: 'View' });
  eq('custom role: own level wins once saved', T.roleLevels(access, 'RL09').adjusters, 1);
  eq('data enterer preset: view', T.roleLevels(access, 'RL03').adjusters, 1);

  console.log(fails ? `${fails} FAILED` : 'All passed');
  process.exitCode = fails ? 1 : 0;
})();
