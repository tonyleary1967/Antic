/* Antic online: the workbook's calculated columns, worked out in JavaScript (docs/database-design-proposal.md §4).
   Each function mirrors one Excel formula from the template, including Excel's own habits, so the online figures match
   the workbook's to the penny (tests/derivetest.js checks this against values Excel worked out):
   - lookups (XLOOKUP, COUNTIFS, MAXIFS) match text without regard to capitals, and take the first match in table order;
   - a lookup that lands on an empty cell is blank: it equals both "" and 0 in a comparison, and counts as 0 in sums;
   - an Excel error (#N/A, #DIV/0!) is NaN here, and carries through arithmetic as Excel's errors do.
   Dates are Excel serial numbers, as in the panel.
   Usage: SCHEMA_DERIVE.all(tables, params, { today }) -> tables with the calculated columns filled in (new row objects).
   tables: { Name: [rows keyed by Excel column name] } holding the stored (input) columns; params: { _PlanStart: 46023, ... }. */
(function (root) {
  const ERR = NaN;
  const isBlank = v => v === null || v === undefined || v === '';
  const key = v => isBlank(v) ? '' : String(v).toLowerCase();
  /** Excel's N(): a number stays, anything else is 0 */
  const N = v => typeof v === 'number' ? v : (v === true ? 1 : 0);
  /** A cell used in arithmetic: blank is 0, a numeric string is its number */
  const num = v => { if (isBlank(v)) return 0; if (typeof v === 'number') return v; if (v === true) return 1; if (v === false) return 0; const n = Number(v); return Number.isFinite(n) ? n : ERR; };
  /** Excel "=" between two values: text without regard to capitals; blank equals "" and 0 */
  const eq = (a, b) => {
    if (isBlank(a)) return isBlank(b) || b === 0;
    if (isBlank(b)) return a === 0;
    if (typeof a === 'string' || typeof b === 'string') return String(a).toLowerCase() === String(b).toLowerCase();
    return a === b;
  };
  /** Excel YEAR/MONTH of a serial (serial 0 is Excel's "0 January 1900") */
  const ym = s => { if (s < 1) return [1900, 1]; const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(s) * 86400000); return [d.getUTCFullYear(), d.getUTCMonth() + 1]; };
  /** =(YEAR(d)-YEAR(_PlanStart))*12+MONTH(d)-1 */
  const monthNo = (d, planStart) => { if (Number.isNaN(d)) return ERR; const [y, m] = ym(num(d)), [py] = ym(num(planStart)); return (y - py) * 12 + m - 1; };

  /** First row per key (XLOOKUP takes the first match), keys compared without regard to capitals */
  function index(rows, col) { const m = new Map(); for (const r of rows || []) { const k = key(r[col]); if (k !== '' && !m.has(k)) m.set(k, r); } return m; }
  /** XLOOKUP(k, table[col], table[field], dflt): not found -> dflt; found but empty -> null (blank) */
  const look = (idx, k, field, dflt) => { const r = isBlank(k) ? undefined : idx.get(key(k)); if (!r) return dflt; const v = r[field]; return isBlank(v) ? null : v; };
  const groupBy = (rows, col) => { const m = new Map(); for (const r of rows || []) { const k = key(r[col]); if (!m.has(k)) m.set(k, []); m.get(k).push(r); } return m; };

  // ---------------------------------------------------------------- the formulas, in dependency order
  function all(input, params = {}, opts = {}) {
    const P = params, today = opts.today != null ? opts.today : Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000);
    const reporting = isBlank(P.ReportingCurrency) ? 'GBP' : P.ReportingCurrency;
    const t = {}; for (const [k, rows] of Object.entries(input)) t[k] = (rows || []).map(r => Object.assign({}, r));
    const rows = n => t[n] || (t[n] = []);

    // AppliedFx: one row per currency in Fx; rate = AVERAGEIF(FXRates[Currency], curr, FXRates[XChangetoGBP]), else 1
    const fxBy = groupBy(rows('FXRates'), 'Currency');
    t.AppliedFx = rows('Fx').map(f => {
      const vals = (fxBy.get(key(f.Currency)) || []).map(r => r.XChangetoGBP).filter(v => typeof v === 'number');
      return { Curr: isBlank(f.Currency) ? null : f.Currency, RatetoGBP: vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : 1 };
    });
    const fxIdx = index(t.AppliedFx, 'Curr');
    const rate = c => { const v = look(fxIdx, c, 'RatetoGBP', 1); return v === null ? 0 : v; };

    // Accounts
    const grpIdx = index(rows('AccountGroups'), 'GroupID');
    for (const a of rows('Accounts')) { a.Group = look(grpIdx, a.GroupID, 'Name', ''); a.Section = look(grpIdx, a.GroupID, 'Section', ''); }

    // Terms
    const ttIdx = index(rows('TermTypes'), 'TermTypeID');
    const tpBy = groupBy(rows('TermParameters'), 'TermID');
    for (const c of rows('CommercialTerms')) { c.TermType = look(ttIdx, c.TermTypeID, 'TermType', ''); c.Parameters = (tpBy.get(key(c.TermID)) || []).length; if (isBlank(c.TermID)) c.Parameters = 0; }
    const termIdx = index(rows('CommercialTerms'), 'TermID');
    for (const p of rows('TermParameters')) p.Term = look(termIdx, p.TermID, 'Name', '');

    // Entities and their contracts
    const etIdx = index(rows('EntityTypes'), 'TypeID');
    const entIdx = index(rows('Entities'), 'EntityID');
    for (const e of rows('Entities')) e.Type = look(etIdx, e.TypeID, 'Type', '');
    for (const c of rows('EntityContracts')) {
      c.Entity = look(entIdx, c.EntityID, 'Name', '');
      c.Term = look(termIdx, c.TermID, 'Name', '');
      c.TermType = look(termIdx, c.TermID, 'TermType', '');
    }
    // TERMVALUE(entity, termType, param): the entity's terms of that type (any dates), then the first matching
    // parameter in TermParameters' order; "" when there's none
    const ecBy = groupBy(rows('EntityContracts'), 'EntityID');
    const termValue = (entity, type, param) => {
      const ids = new Set((ecBy.get(key(entity)) || []).filter(c => eq(c.TermType, type)).map(c => key(c.TermID)));
      if (!ids.size) return '';
      const p = rows('TermParameters').find(x => ids.has(key(x.TermID)) && eq(x.ParameterName, param));
      return p ? (isBlank(p.ParameterValue) ? null : p.ParameterValue) : '';
    };
    for (const e of rows('Entities')) {
      const c = termValue(e.EntityID, 'Currency', 'Currency');
      e.Currency = eq(c, '') ? reporting : c;
      e.PaymentDays = termValue(e.EntityID, 'Payment', 'Days to pay');
    }

    // Element sources. Online, Q1/CostQ1 are the first price break (smallest MinQty) in SourcePrices.
    const priceBy = groupBy(rows('SourcePrices'), 'SourceID');
    const elIdx = index(rows('Elements'), 'ElementID');
    const dutyTerm = supplierDutyTerm(t, entIdx, termIdx, today);
    for (const s of rows('ElementSources')) {
      // (a source without breaks keeps any Q1/CostQ1 it carries, as a workbook row does)
      const b = (priceBy.get(key(s.SourceID)) || []).filter(p => typeof p.Cost === 'number').sort((a, b) => num(a.MinQty) - num(b.MinQty))[0];
      if (b) { s.Q1 = num(b.MinQty); s.CostQ1 = b.Cost; } else if (!('CostQ1' in s)) { s.Q1 = null; s.CostQ1 = null; }
      s.Element = look(elIdx, s.ElementID, 'Name', '');
      s.Supplier = look(entIdx, s.SupplierID, 'Name', '');
      s.CostQ1GBP = num(s.CostQ1) * rate(s.Currency);
      const term = isBlank(s.SupplierID) ? '' : dutyTerm(s.SupplierID);
      const dp = name => (isBlank(s.SupplierID) || term === '') ? 0 : N(firstParam(t, term, name));
      s.DutyPct = dp('Duty');
      s.DutyUnit = dp('Charge per unit');
      s.LandedQ1GBP = s.CostQ1GBP * (1 + s.DutyPct) + s.DutyUnit;
    }
    const activeBy = groupBy(rows('ElementSources').filter(s => eq(s.Status, 'Active')), 'ElementID');
    for (const e of rows('Elements')) e.Sources = isBlank(e.ElementID) ? 0 : (activeBy.get(key(e.ElementID)) || []).length;
    const srcIdx = index(rows('ElementSources'), 'SourceID');

    // Product elements
    const prodIdx = index(rows('Products'), 'ProductID');
    for (const pe of rows('ProductElements')) {
      pe.Product = look(prodIdx, pe.ProductID, 'Name', '');
      pe.Element = look(elIdx, pe.ElementID, 'Name', '');
      // the active source with the highest landed cost (ties: the first in the table)
      const act = isBlank(pe.ElementID) ? [] : (activeBy.get(key(pe.ElementID)) || []);
      if (!act.length) pe.SourceID = '';
      else {
        const m = act.reduce((mx, s) => Math.max(mx, s.LandedQ1GBP), -Infinity);
        const hit = act.find(s => s.LandedQ1GBP === m);
        pe.SourceID = hit ? (isBlank(hit.SourceID) ? null : hit.SourceID) : '';
      }
      const noSource = eq(pe.SourceID, '');
      pe.Supplier = look(srcIdx, pe.SourceID, 'Supplier', '');
      if (noSource) pe.UnitCost = ERR;
      else {
        const g = look(srcIdx, pe.SourceID, 'LandedQ1GBP', ERR);
        const pc = look(prodIdx, pe.ProductID, 'Currency', '');
        pe.UnitCost = num(g) / rate(eq(pc, '') ? reporting : pc);
      }
      pe.LineCost = pe.UnitCost * num(pe.QtyPerProduct);
      pe.LeadTime = noSource ? 0 : num(look(srcIdx, pe.SourceID, 'LeadTime', ERR));
      pe.PayDays = noSource ? 0 : N(look(entIdx, look(srcIdx, pe.SourceID, 'SupplierID', ERR), 'PaymentDays', 0));
    }

    // Products: own element rows, plus a variant's parent rows x pack size (except elements the variant lists itself)
    const pes = rows('ProductElements');
    for (const p of rows('Products')) {
      let lines;
      if (eq(p.ParentID, '')) lines = pes.filter(r => !isBlank(p.ProductID) && eq(r.ProductID, p.ProductID)).map(r => ({ r, w: 1 }));
      else {
        const k = N(p.PackQty) === 0 ? 1 : p.PackQty;
        const own = new Set(pes.filter(r => eq(r.ProductID, p.ProductID)).map(r => key(r.ElementID)));
        lines = pes.map(r => ({ r, w: (eq(r.ProductID, p.ProductID) ? 1 : 0) + (eq(r.ProductID, p.ParentID) && !own.has(key(r.ElementID)) ? k : 0) })).filter(x => x.w > 0);
      }
      const variant = !eq(p.ParentID, '');
      p.BaseCost = lines.reduce((s, x) => s + x.r.LineCost * x.w, 0);
      p.SSP = num(p.Margin) < 1 ? p.BaseCost / (1 - num(p.Margin)) : ERR;
      const lead = lines.map(x => x.r.LeadTime), pay = lines.map(x => x.r.PayDays);
      p.LeadTime = lead.length ? Math.max(...lead) : 0;
      p.PayTerms = pay.length ? Math.min(...pay) : 0;
      p.Elements = lines.length;
      if (!variant && isBlank(p.ProductID)) { p.BaseCost = 0; p.LeadTime = 0; p.PayTerms = 0; p.Elements = 0; }
    }

    // Orders
    const revIdx = index(rows('RevStatus'), 'Status');
    const ps = num(P._PlanStart), dd = num(P._DebtorDelay), cd = num(P._CreditorDelay);
    for (const o of rows('Orders')) {
      o.Customer = look(entIdx, o['Customer ID'], 'Name', '');
      o['Cust Type'] = look(entIdx, o['Customer ID'], 'Type', 'Unclassified');
      o['Product Ordered'] = look(prodIdx, o['Product ID'], 'Name', '');
      o.RepCat = look(revIdx, o.Status, 'RepType', '');
      o.Sign = eq(o.Type, 'Return') ? -1 : 1;
      o.OrderMnth = monthNo(num(o['Order Date']), ps);
      // product cost and price, converted from the product's currency into the order's
      const conv = field => {
        const r = look(prodIdx, o['Product ID'], field, ERR), pc = look(prodIdx, o['Product ID'], 'Currency', '');
        const p = eq(pc, '') ? reporting : pc, oc = eq(o.Currency, '') ? p : o.Currency;
        return eq(p, oc) ? num(r) : num(r) * rate(p) / rate(oc);
      };
      o.Rate = conv('BaseCost');
      o['SP Full'] = N(o['List Price']) !== 0 ? o['List Price'] : conv('SSP');
      o['SP Disc'] = o['SP Override'] === true ? num(o['OR Sell Price']) : num(o['SP Full']) * (1 - num(o.Discount));
      const qty = num(o.Quantity);
      o['Order Value'] = qty * o['SP Disc'] * o.Sign;
      o['Returns Value'] = (o['Returns Enabled'] === true && eq(o.Type, 'Sale')) ? o['Order Value'] * N(o['Returns Pct']) : 0;
      o['Order Cost'] = qty * o.Rate * o.Sign;
      o['Unit Fees'] = eq(o['Unit Fee Basis'], '%') ? o['Order Value'] * N(o['Unit Fee']) : qty * N(o['Unit Fee']) * o.Sign;
      o['Licence Amount'] = eq(o['Licence Basis'], '£/unit') ? qty * N(o['Licence Fee']) * o.Sign : (o['Order Value'] - o['Returns Value']) * N(o['Licence Fee']);
      o['Gross Profit'] = o['Order Value'] - o['Returns Value'] - o['Order Cost'] - o['Unit Fees'] - o['Licence Amount'];
      o['Delivery date'] = o['Del Override'] === true ? num(o['OR Del Date']) : num(o['Order Date']) + num(look(prodIdx, o['Product ID'], 'LeadTime', 0));
      o['Delivery Mnth'] = monthNo(o['Delivery date'], ps);
      o['Shipment Date'] = o['Delivery date'] + N(o['Shipment Offset']);
      o['Shipment Mnth'] = monthNo(o['Shipment Date'], ps);
      o['Latest Returns Date'] = o['Returns Enabled'] === true ? o['Shipment Date'] + N(o['Returns Days']) : '';
      o['Customer Settlement Date'] = o['Shipment Date'] + N(look(entIdx, o['Customer ID'], 'PaymentDays', 0)) + dd;
      o['Customer Settlement Mnth'] = monthNo(o['Customer Settlement Date'], ps);
      o['Purchase Inv date'] = o['Delivery date'];
      o['Purchase Invoice Mnth'] = monthNo(o['Purchase Inv date'], ps);
      o['Purchase Settlement Date'] = o['Purchase Inv date'] + num(look(prodIdx, o['Product ID'], 'PayTerms', 0)) + cd;
      o['Purchase Settlement Mnth'] = monthNo(o['Purchase Settlement Date'], ps);
      o.FXRate2GBP = rate(o.Currency);
    }

    // Overheads
    const accIdx = index(rows('Accounts'), 'AccountID');
    for (const h of rows('Overheads')) {
      h.Account = look(accIdx, h.AccountID, 'Name', '');
      h.Group = look(accIdx, h.AccountID, 'Group', '');
      h.Section = look(accIdx, h.AccountID, 'Section', '');
      h.Supplier = eq(h.SupplierID, '') ? '' : look(entIdx, h.SupplierID, 'Name', '');
    }

    // Employees (monthly cost, with the Pay_Adjust and employer NI parameters)
    for (const e of rows('Employees')) {
      e.AdjSalary = N(e.Salary) * (1 + num(P.Pay_Adjust));
      e.MonthlySalary = e.AdjSalary / 12;
      e.EmployerNI = Math.max(0, e.AdjSalary / 52 - num(P._NIEmployer)) * num(P._NIEmployerRate) * 52 / 12;
      e.Pension = e.AdjSalary * N(e.PensionPct) / 12;
      e.Benefits = (N(e.Bonus) + N(e.Healthcare) + N(e.OtherBenefit)) / 12;
      e.MonthlyCost = e.MonthlySalary + e.EmployerNI + e.Pension + e.Benefits;
    }
    return t;
  }

  /** The first TermParameters value for a term and parameter name (XLOOKUP(1, (TermID=t)*(Name=name), Value, 0)) */
  function firstParam(t, term, name) {
    const p = (t.TermParameters || []).find(x => eq(x.TermID, term) && eq(x.ParameterName, name));
    return p ? (isBlank(p.ParameterValue) ? null : p.ParameterValue) : 0;
  }

  /** ElementSources[DutyPct]/[DutyUnit]'s choice of Import duty term for a supplier on `day`: the supplier's own
   *  contract term, else the default for its type, else the default for all suppliers (blank type). Among several,
   *  the one with the latest start (blank start counts as 0; ties: the first in the table). "" when there's none. */
  function supplierDutyTerm(t, entIdx, termIdx, day) {
    const K = 'Import duty';
    const ok = (s, e) => (isBlank(s) || num(s) <= day) && (isBlank(e) || num(e) >= day);
    const pick = list => { if (!list.length) return ''; let best = list[0]; for (const x of list) if (num(x.Start) > num(best.Start)) best = x; return isBlank(best.TermID) ? null : best.TermID; };
    const typeOfTerm = id => look(termIdx, id, 'TermType', '');
    return sup => {
      const ty = look(entIdx, sup, 'TypeID', ''), rl = look(entIdx, sup, 'Relationship', '');
      const a = pick((t.EntityContracts || []).filter(c => eq(c.EntityID, sup) && eq(c.TermType, K) && ok(c.Start, c.End)));
      if (!eq(a, '')) return a;
      const b = eq(ty, '') ? '' : pick((t.DefaultTerms || []).filter(d => eq(d.TypeID, ty) && eq(typeOfTerm(d.TermID), K) && ok(d.Start, d.End)));
      if (!eq(b, '')) return b;
      return pick((t.DefaultTerms || []).filter(d => eq(d.TypeID, '') && eq(d.Relationship, rl) && eq(typeOfTerm(d.TermID), K) && ok(d.Start, d.End)));
    };
  }

  const API = { all, monthNo, eq, num, N };
  if (typeof module !== 'undefined' && module.exports) module.exports = API;
  else { root.T = root.T || {}; root.T.derive = API; }
})(typeof window !== 'undefined' ? window : globalThis);
