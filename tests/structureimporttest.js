// Worked examples for importing whole product structures (docs/product-structure-import-proposal.md).
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity, localStorage: { getItem: () => null, setItem() {} } };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'import.js', 'import-structure.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
let fails = 0, n = 0;
const eq = (name, got, want) => { n++; const ok = typeof want === 'number' ? Math.abs(got - want) < 0.0005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };
const tb = (columns, rows) => ({ columns, rows: rows.map(r => Object.assign({}, r)) });

// ---------- the workbook ----------
// Supplier V001 Paper Co (30 days). Types Materials, Packaging. Elements E001 Card board (no code), E002 Envelope.
// Sources ES001 E001/V001 £0.20, ES002 E002/V001 £0.05. Product P001 FLT-DOG Dog card, margin 50%, = E001 + E002.
function workbook() {
  return {
    Entities: tb(['EntityID', 'Name', 'Relationship', 'TypeID', 'Status', 'PaymentDays'], [{ EntityID: 'V001', Name: 'Paper Co', Relationship: 'Supplier', TypeID: 'ST1', PaymentDays: 30 }, { EntityID: 'C001', Name: 'Shop', Relationship: 'Customer' }]),
    EntityContracts: tb(['ContractTermID', 'EntityID', 'TermID'], []),
    CommercialTerms: tb(['TermID', 'Name'], [{ TermID: 'CT001', Name: 'Payment Terms - 30 days' }, { TermID: 'CT002', Name: 'Trading currency - GBP' }]),
    EntityTypes: tb(['TypeID', 'Type', 'Relationship'], [{ TypeID: 'ST1', Type: 'Printer', Relationship: 'Supplier' }, { TypeID: 'ST2', Type: 'Importer', Relationship: 'Supplier' }]),
    ElementTypes: tb(['Type', 'Stocked', 'AccountID'], [{ Type: 'Materials' }, { Type: 'Packaging' }, { Type: 'Licence Fee', Stocked: 'No' }]),
    Elements: tb(['ElementID', 'Type', 'Name', 'Description', 'Status', 'Stocked', 'AccountID', 'Code'], [{ ElementID: 'E001', Type: 'Materials', Name: 'Card board', Status: 'Active' }, { ElementID: 'E002', Type: 'Packaging', Name: 'Envelope', Status: 'Active' }]),
    ElementSources: tb(['SourceID', 'ElementID', 'SupplierID', 'LeadTime', 'Currency', 'Q1', 'CostQ1', 'Q2', 'CostQ2', 'Q3', 'CostQ3', 'Status'],
      [{ SourceID: 'ES001', ElementID: 'E001', SupplierID: 'V001', LeadTime: 10, Currency: 'GBP', Q1: 1, CostQ1: 0.2, Status: 'Active' }, { SourceID: 'ES002', ElementID: 'E002', SupplierID: 'V001', LeadTime: 5, Currency: 'GBP', Q1: 1, CostQ1: 0.05, Status: 'Active' }]),
    SourcePrices: tb(['PriceID', 'SourceID', 'MinQty', 'Cost'], [{ PriceID: 'PB0001', SourceID: 'ES001', MinQty: 1, Cost: 0.2 }, { PriceID: 'PB0002', SourceID: 'ES002', MinQty: 1, Cost: 0.05 }]),
    Products: tb(['ProductID', 'Name', 'Description', 'Margin', 'Status', 'SKU', 'Currency', 'ParentID', 'OptionNames', 'OptionValues', 'PackQty'], [{ ProductID: 'P001', Name: 'Dog card', Margin: 0.5, Status: 'Active', SKU: 'FLT-DOG', Currency: 'GBP' }]),
    ProductElements: tb(['ProductElementID', 'ProductID', 'ElementID', 'QtyPerProduct'], [{ ProductElementID: 'PE001', ProductID: 'P001', ElementID: 'E001', QtyPerProduct: 1 }, { ProductElementID: 'PE002', ProductID: 'P001', ElementID: 'E002', QtyPerProduct: 1 }]),
    OpeningStock: tb(['OpeningID', 'ElementID', 'Qty', 'UnitCost', 'Currency', 'Note'], []),
    TxStatus: tb(['Status'], [{ Status: 'Active' }]),
    Fx: tb(['Currency'], [{ Currency: 'GBP' }, { Currency: 'EUR' }]),
    AppliedFx: tb(['Curr', 'RatetoGBP'], [{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'EUR', RatetoGBP: 0.85 }]),
    Accounts: tb(['AccountID', 'Name', 'Code'], [{ AccountID: 'A010', Name: 'Materials', Code: '5000' }]),
    AccountGroups: tb(['GroupID', 'Name'], [])
  };
}
const prep = w => T.prepareStructureData(Object.assign({ base: 'GBP', today: 46000, terms: null }, w));
const defOf = extra => Object.assign({ fixed: { Margin: '50', ElementType: 'Materials', Currency: 'GBP', Status: 'Active' }, createSuppliers: true, newSupplierType: 'ST1', variantLines: 'full', tolerance: 2, aliases: { supplier: {}, element: {} } }, extra || {});
const tab = (name, rows) => ({ name, rows });
const check = (tabs, def, w) => { const d = prep(w || workbook()); const read = T.readStructureTabs(tabs, def); return { d, read, c: T.checkStructureImport(T.structurePack(read), def, d) }; };
const prev = (c, sku) => c.preview.find(p => p.sku === sku) || {};
const rowOf = (c, part, label) => c.rows.find(r => r.part === part && String(r.label).includes(label)) || { messages: [], notes: [] };

// ---------- 1. a new product with a new element, a new supplier and two price breaks ----------
{
  const tabs = [
    tab('Elements', [['Element code', 'Element', 'Element type'], ['FOIL', 'Gold foil', 'Materials']]),
    tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['FOIL', 'Shiny Ltd', 1, 0.10], ['FOIL', 'Shiny Ltd', 1000, 0.08]]),
    tab('Products', [['SKU', 'Product', 'Sell price', 'Cost in source system'], ['FLT-CAT', 'Cat card', 1.00, 0.35]]),
    tab('Bill of materials', [['SKU', 'Element', 'Qty per product'], ['FLT-CAT', 'Card board', 1], ['FLT-CAT', 'Envelope', 1], ['FLT-CAT', 'FOIL', 1]])];
  const { c, read } = check(tabs, defOf());
  eq('1 pack mode', read.mode, 'pack');
  eq('1 new supplier', c.plan.suppliers.length, 1);
  eq('1 new supplier name', c.plan.suppliers[0].name, 'Shiny Ltd');
  eq('1 new element with its code', c.plan.elements[0].Code, 'FOIL');
  eq('1 new element ID', c.plan.elements[0].ElementID, 'E003');
  eq('1 new source (from its price breaks)', c.plan.sources.length, 1);
  eq('1 two price breaks', c.plan.prices.length, 2);
  eq('1 new product', c.plan.products.length, 1);
  eq('1 three BOM lines', c.plan.lines.length, 3);
  eq('1 cost = 0.20 + 0.05 + 0.10', prev(c, 'FLT-CAT').cost, 0.35);
  eq('1 margin from the sell price (1 - 0.35/1.00)', c.plan.products[0].Margin, 0.65);
  eq('1 cost matches the source system: not flagged', prev(c, 'FLT-CAT').flag, false);
  eq('1 lead time = the slowest source (10)', prev(c, 'FLT-CAT').lead, 10);
  eq('1 no problems', c.counts.error, 0);
}

// ---------- 2. an element code given to an element that has none yet ----------
{
  const { c } = check([tab('Elements', [['Element code', 'Element'], ['CB01', 'Card board']])], defOf());
  eq('2 no new element', c.plan.elements.length, 0);
  eq('2 E001 gets the code', (c.plan.elementUpdates[0] || {}).values && c.plan.elementUpdates[0].values.Code, 'CB01');
}

// ---------- 3. round trip: a BOM in the file replaces the product's lines ----------
{
  const { c } = check([tab('Bill of materials', [['SKU', 'Element', 'Qty per product'], ['FLT-DOG', 'Card board', 2]])], defOf());
  eq('3 old lines removed', c.plan.lineDeletes.length, 2);
  eq('3 one new line', c.plan.lines.length, 1);
  eq('3 cost now 2 x 0.20', prev(c, 'FLT-DOG').cost, 0.4);
  const same = check([tab('Bill of materials', [['SKU', 'Element', 'Qty per product'], ['FLT-DOG', 'Card board', 1], ['FLT-DOG', 'Envelope', 1]])], defOf()).c;
  eq('3 the same BOM changes nothing', same.plan.lineDeletes.length + same.plan.lines.length, 0);
  eq('3 ... and shows as no change', same.counts.same, 2);
}

// ---------- 4. price breaks replaced, Q1–Q3 kept in step ----------
{
  const { c } = check([tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['Card board', 'Paper Co', 1, 0.22], ['Card board', 'Paper Co', 500, 0.15]])], defOf());
  eq('4 old break removed', c.plan.priceDeletes.length, 1);
  eq('4 two new breaks', c.plan.prices.length, 2);
  const u = c.plan.sourceUpdates.find(x => x.key === 'ES001') || { values: {} };
  eq('4 CostQ1 mirrored', u.values.CostQ1, 0.22);
  eq('4 Q2 mirrored', u.values.Q2, 500);
  eq('4 product cost uses the first break', prev(c, 'FLT-DOG').cost, 0.27);
  const rising = check([tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['Card board', 'Paper Co', 1, 0.20], ['Card board', 'Paper Co', 500, 0.30]])], defOf()).c;
  eq('4 a dearer larger break is warned', rowOf(rising, 'prices', '500').notes.join(';').includes('Costs more'), true);
  const dup = check([tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['Card board', 'Paper Co', 1, 0.20], ['Card board', 'Paper Co', 1, 0.30]])], defOf()).c;
  eq('4 the same break twice is an error', dup.counts.error, 1);
}

// ---------- 5. variants: full lists reduced to the differences from the parent ----------
{
  const tabs = [
    tab('Elements', [['Element code', 'Element', 'Element type'], ['BOX', 'Gift box', 'Packaging']]),
    tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['BOX', 'Paper Co', 1, 0.50]]),
    tab('Products', [['SKU', 'Product', 'Parent SKU', 'Option names', 'Option values', 'Pack qty', 'Margin %'],
      ['FLT-DOG', 'Dog card', '', 'Size', '', '', '50'],
      ['FLT-DOG-L', 'Dog card large', 'FLT-DOG', '', 'Large', '', '50'],
      ['BOX-DOG-6', 'Dog card box of 6', 'FLT-DOG', '', 'Box of 6', 6, '50'],
      ['FLT-DOG-X', 'Dog card no envelope', 'FLT-DOG', '', 'Bare', '', '50']]),
    tab('Bill of materials', [['SKU', 'Element', 'Qty per product'],
      ['FLT-DOG-L', 'Card board', 2], ['FLT-DOG-L', 'Envelope', 1],
      ['BOX-DOG-6', 'Card board', 6], ['BOX-DOG-6', 'Envelope', 6], ['BOX-DOG-6', 'BOX', 1],
      ['FLT-DOG-X', 'Card board', 1]])];
  const { c } = check(tabs, defOf());
  const linesFor = id => c.plan.lines.filter(l => l.ProductID === id);
  const L = c.plan.products.find(p => p.SKU === 'FLT-DOG-L'), B = c.plan.products.find(p => p.SKU === 'BOX-DOG-6');
  eq('5 variant parent set', L.ParentID, 'P001');
  eq('5 variant takes the parent currency', L.Currency, 'GBP');
  eq('5 large keeps only the changed line', linesFor(L.ProductID).length, 1);
  eq('5 ... card board x 2', linesFor(L.ProductID)[0].QtyPerProduct, 2);
  eq('5 large cost unchanged by the reduction (0.40 + 0.05)', prev(c, 'FLT-DOG-L').cost, 0.45);
  eq('5 box of 6 keeps only the box', linesFor(B.ProductID).length, 1);
  eq('5 box cost = 6 x 0.25 + 0.50', prev(c, 'BOX-DOG-6').cost, 2.0);
  const rep = c.variants.find(v => v.sku === 'BOX-DOG-6');
  eq('5 report: 3 given, 1 kept', `${rep.given}/${rep.kept}`, '3/1');
  const X = c.plan.products.find(p => p.SKU === 'FLT-DOG-X');
  eq('5 a variant that leaves out a parent element gets a 0 line for it', linesFor(X.ProductID).map(l => l.ElementID + '=' + l.QtyPerProduct).sort().join(), 'E002=0');
  eq('5 ... so it costs the card board only', prev(c, 'FLT-DOG-X').cost, 0.2);
  eq('5 ... and the check says so', rowOf(c, 'bom', 'FLT-DOG-X').notes.join(';').includes('Qty 0'), true);
  eq('5 parent option names saved', (c.plan.productUpdates.find(u => u.key === 'P001') || { values: {} }).values.OptionNames, 'Size');
  const diff = check(tabs, defOf({ variantLines: 'diff' })).c;
  eq('5 "differences only" keeps every line given', diff.plan.lines.filter(l => l.ProductID === diff.plan.products.find(p => p.SKU === 'BOX-DOG-6').ProductID).length, 3);
  eq('5 ... its own lines replace the parent’s, so the box still costs 2.00', prev(diff, 'BOX-DOG-6').cost, 2.0);
  const loop = check([tab('Products', [['SKU', 'Product', 'Parent SKU', 'Margin %'], ['A-1', 'A one', 'FLT-DOG-L', 50], ['FLT-DOG-L', 'Dog card large', 'FLT-DOG', 50]])], defOf()).c;
  eq('5 a variant of a variant is refused', rowOf(loop, 'products', 'A-1').messages.join(';').includes('itself a variant'), true);
}

// ---------- 6. one flat sheet ----------
{
  const flat = tab('Sheet1', [
    ['SKU', 'Product', 'Sell price', 'Element code', 'Element', 'Element type', 'Qty per product', 'Supplier', 'Cost currency', 'Min qty', 'Unit cost', 'Lead time (days)'],
    ['PUP-OWL', 'Owl pop-up', 4.00, 'CB01', 'Card board', 'Materials', 3, 'Paper Co', 'GBP', 1, 0.20, 10],
    ['PUP-OWL', 'Owl pop-up', 4.00, 'GLUE', 'Glue dots', 'Materials', 4, 'Euro Adhesives', 'EUR', 1, 0.05, 20],
    ['PUP-OWL', 'Owl pop-up', 4.00, 'GLUE', 'Glue dots', 'Materials', 4, 'Euro Adhesives', 'EUR', 5000, 0.04, 20],
    ['PUP-OWL', 'Owl pop-up', 4.00, 'GLUE', 'Glue dots', 'Materials', 4, 'Glue UK', 'GBP', 1, 0.06, 3],
    ['PUP-BAT', 'Bat pop-up', 3.00, 'GLUE', 'Glue dots', 'Materials', 2, 'Glue UK', 'GBP', 1, 0.06, 4]]);
  const { c, read } = check([flat], defOf());
  eq('6 flat mode', read.mode, 'flat');
  eq('6 two products', c.plan.products.length, 2);
  eq('6 one new element (card board found by name and given its code)', c.plan.elements.length, 1);
  eq('6 two new suppliers', c.plan.suppliers.length, 2);
  eq('6 two new sources (card board from Paper Co is unchanged)', c.plan.sources.length, 2);
  eq('6 three new price breaks', c.plan.prices.length, 3);
  eq('6 BOM lines', c.plan.lines.length, 3);
  // glue: worst landed of €0.05 x 0.85 = £0.0425 and £0.06 → £0.06; owl = 3 x 0.20 + 4 x 0.06
  eq('6 owl cost uses the dearest source', prev(c, 'PUP-OWL').cost, 0.84);
  eq('6 a differing lead time on the same source is reported', c.rows.some(r => r.warn && /differs/.test(r.notes.join(' '))), true);
}

// ---------- 7. problems ----------
{
  const tabs = [
    tab('Products', [['SKU', 'Product', 'Margin %', 'Parent SKU'], ['FLT-NEW', 'New card', 40, ''], ['FLT-NEW', 'New card again', 40, ''], ['FLT-ORPH', 'Orphan', 40, 'NOPE']]),
    tab('Sources', [['Element', 'Supplier'], ['Card board', 'Nobody Ltd']]),
    tab('Bill of materials', [['SKU', 'Element', 'Qty per product'], ['FLT-DOG', 'Card board', 1], ['FLT-DOG', 'Mystery', 1]])];
  const { c } = check(tabs, defOf({ createSuppliers: false }));
  eq('7 duplicate SKU', rowOf(c, 'products', 'New card again').messages.join(';').includes('Also on line'), true);
  eq('7 missing parent', rowOf(c, 'products', 'FLT-ORPH').messages.join(';').includes('isn’t in the file or Antic'), true);
  eq('7 unknown supplier listed for matching', c.unknown.supplier.join(), 'Nobody Ltd');
  eq('7 unknown element listed for matching', c.unknown.element.join(), 'Mystery');
  eq('7 a bad BOM line leaves the whole BOM as it is', c.plan.lineDeletes.length + c.plan.lines.filter(l => l.ProductID === 'P001').length, 0);
  // matching the unknown element to Envelope makes the BOM go through
  const ok = check(tabs, defOf({ createSuppliers: false, aliases: { supplier: { 'nobody ltd': 'V001' }, element: { mystery: 'E002' } } })).c;
  eq('7 ... after matching, the BOM is the same as before', ok.plan.lineDeletes.length, 0);
  eq('7 ... and the supplier matched', ok.unknown.supplier.length, 0);
}

// ---------- 8. reconciliation and currency ----------
{
  const tabs = [
    tab('Sources', [['Element', 'Supplier', 'Currency'], ['Envelope', 'Paper Co', 'EUR']]),
    tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['Envelope', 'Paper Co', 1, 0.10]]),
    tab('Products', [['SKU', 'Product', 'Cost in source system'], ['FLT-DOG', 'Dog card', 0.30]])];
  const { c } = check(tabs, defOf());
  // 0.20 + 0.10 x 0.85 = 0.285 vs 0.30: -5% → flagged at 2%, not at 6%
  eq('8 EUR cost converted', prev(c, 'FLT-DOG').cost, 0.285);
  eq('8 flagged at 2%', prev(c, 'FLT-DOG').flag, true);
  eq('8 not flagged at 6%', prev(check(tabs, defOf({ tolerance: 6 })).c, 'FLT-DOG').flag, false);
  eq('8 source currency changed', (c.plan.sourceUpdates.find(u => u.key === 'ES002') || { values: {} }).values.Currency, 'EUR');
}

// ---------- 9. opening stock ----------
{
  const { c } = check([tab('Opening stock', [['Element', 'Qty', 'Unit cost'], ['Card board', 500, 0.2]])], defOf());
  eq('9 opening stock row', c.plan.opening.length, 1);
  eq('9 opening stock currency defaults to the reporting currency', c.plan.opening[0].Currency, 'GBP');
}

// ---------- 10. writing, importing again (nothing to do) and undo ----------
(async () => {
  const w = workbook();
  const store = {
    tables: Object.assign(w, { Imports: tb(['ImportID', 'When', 'User', 'Target', 'Source', 'Added', 'Updated', 'Created', 'Status'], []), ImportChanges: tb(['ChangeID', 'ImportID', 'TableName', 'RecordID', 'Action', 'Before'], []), ImportMaps: tb(['MapID', 'Name', 'Target', 'Definition'], []) }),
    async loadTables(names) { const o = {}; for (const n of names) { if (!this.tables[n]) throw new Error('no ' + n); o[n] = { columns: this.tables[n].columns, rows: this.tables[n].rows.map(r => Object.assign({}, r)) }; } return o; },
    async addRows(n, recs) { const t = this.tables[n]; for (const r of recs) { for (const k of Object.keys(r)) if (!t.columns.includes(k)) t.columns.push(k); t.rows.push(Object.assign({}, r)); } },
    async updateRows(n, key, ch) { for (const c of ch) { const r = this.tables[n].rows.find(x => x[key] === c.key); if (r) Object.assign(r, c.values); } },
    async deleteRows(n, key, keys) { const s = new Set(keys); this.tables[n].rows = this.tables[n].rows.filter(r => !s.has(r[key])); },
    async ensureTable() { return false; }, async ensureColumns() { return []; }, async readValues() { return { ReportingCurrency: 'GBP' }; }
  };
  const snapshot = () => JSON.stringify(['Entities', 'Elements', 'ElementTypes', 'ElementSources', 'SourcePrices', 'Products', 'ProductElements'].map(n => store.tables[n].rows.map(r => JSON.stringify(Object.fromEntries(Object.entries(r).filter(([, v]) => v !== null && v !== undefined)))).sort()));
  const before = snapshot();
  const tabs = [
    tab('Element types', [['Element type', 'Stocked', 'Nominal code'], ['Foils', 'Yes', '5000']]),
    tab('Elements', [['Element code', 'Element', 'Element type'], ['FOIL', 'Gold foil', 'Foils']]),
    tab('Price breaks', [['Element', 'Supplier', 'Min qty', 'Cost'], ['FOIL', 'Shiny Ltd', 1, 0.10], ['Card board', 'Paper Co', 1, 0.25]]),
    tab('Products', [['SKU', 'Product', 'Margin %', 'Parent SKU', 'Option values'], ['FLT-CAT', 'Cat card', 50, '', ''], ['FLT-CAT-G', 'Cat card gold', 50, 'FLT-CAT', 'Gold']]),
    tab('Bill of materials', [['SKU', 'Element', 'Qty per product'], ['FLT-CAT', 'Card board', 1], ['FLT-CAT-G', 'Card board', 1], ['FLT-CAT-G', 'FOIL', 1], ['FLT-DOG', 'Card board', 1]])];
  const def = defOf();
  let d = prep(await store.loadTables(T.STRUCT_TABLES.concat(['SourcePrices', 'OpeningStock'])));
  const c1 = T.checkStructureImport(T.structurePack(T.readStructureTabs(tabs, def)), def, d);
  const r = await T.runStructureImport(store, c1, def, d, 'test pack');
  eq('10 import logged', r.importId, 'IMP001');
  eq('10 new type written with its nominal code', (store.tables.ElementTypes.rows.find(t => t.Type === 'Foils') || {}).AccountID, 'A010');
  eq('10 new supplier written', store.tables.Entities.rows.some(e => e.Name === 'Shiny Ltd' && e.Relationship === 'Supplier'), true);
  const shiny = store.tables.Entities.rows.find(e => e.Name === 'Shiny Ltd');
  eq('10 its source points at it', store.tables.ElementSources.rows.some(s => s.SupplierID === shiny.EntityID), true);
  eq('10 FLT-DOG lost its envelope line', store.tables.ProductElements.rows.filter(l => l.ProductID === 'P001').length, 1);
  const g = store.tables.Products.rows.find(p => p.SKU === 'FLT-CAT-G');
  eq('10 gold variant stores only the foil', store.tables.ProductElements.rows.filter(l => l.ProductID === g.ProductID).map(l => l.ElementID).join(), 'E003');
  eq('10 card board break replaced', store.tables.SourcePrices.rows.filter(p => p.SourceID === 'ES001').map(p => p.Cost).join(), '0.25');
  // the same pack again: nothing to do
  d = prep(await store.loadTables(T.STRUCT_TABLES.concat(['SourcePrices', 'OpeningStock'])));
  const c2 = T.checkStructureImport(T.structurePack(T.readStructureTabs(tabs, def)), def, d);
  eq('10 importing again: nothing added', c2.counts.add, 0);
  eq('10 importing again: nothing changed', c2.counts.update, 0);
  // undo puts the workbook back
  const u = await T.undoImport(store, 'IMP001');
  eq('10 undo removed and restored rows', u.removed > 0 && u.restored > 0, true);
  eq('10 after undo the workbook is as it was', snapshot(), before);
  console.log(fails ? `${fails} of ${n} fail` : `${n} examples pass`);
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
