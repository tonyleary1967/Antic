// Worked examples for stock.js (step 1): price breaks, source choice, purchase cost, lots and position
global.window = global; global.T = {};
const src = require('path').resolve(__dirname, '../addin/src/js').replace(/\\/g, '/') + '/';
require(src + 'util.js'); require(src + 'model.js'); require(src + 'stock.js');
let pass = 0, fail = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 1e-9 : JSON.stringify(got) === JSON.stringify(want); ok ? pass++ : fail++; if (!ok) console.log('FAIL', name, 'got', got, 'want', want); };

// --- breaks from old columns and migration
const S = [
  { SourceID: 'ES001', ElementID: 'E001', SupplierID: 'V001', LeadTime: 30, Currency: 'GBP', Q1: 1, CostQ1: 1.0, Q2: 1000, CostQ2: 0.8, Q3: 5000, CostQ3: 0.6, Status: 'Active' },
  { SourceID: 'ES002', ElementID: 'E001', SupplierID: 'V002', LeadTime: 10, Currency: 'USD', Q1: 500, CostQ1: 1.5, Status: 'Active' },
  { SourceID: 'ES003', ElementID: 'E001', SupplierID: 'V003', LeadTime: 5, Currency: 'GBP', Q1: 1, CostQ1: 2.0, Status: 'InActive' },
  { SourceID: 'ES004', ElementID: 'E002', SupplierID: 'V001', LeadTime: 20, Currency: 'GBP', Q1: null, CostQ1: 0.1, Status: 'Active' }
];
eq('old breaks ES001', T.oldBreaks(S[0]), [{ PriceID: null, MinQty: 1, Cost: 1 }, { PriceID: null, MinQty: 1000, Cost: 0.8 }, { PriceID: null, MinQty: 5000, Cost: 0.6 }]);
eq('old breaks blank Q1 -> 0', T.oldBreaks(S[3]), [{ PriceID: null, MinQty: 0, Cost: 0.1 }]);
const prices = [{ PriceID: 'PB0001', SourceID: 'ES002', MinQty: 2000, Cost: 1.2 }, { PriceID: 'PB0002', SourceID: 'ES002', MinQty: 500, Cost: 1.5 }];
const mig = T.breaksToMigrate(S, prices);
eq('migrate: sources without rows', mig.map(r => r.SourceID).join(','), 'ES001,ES001,ES001,ES003,ES004');
eq('migrate: ids continue', mig[0].PriceID, 'PB0003');
const B = T.priceBreaks(S, prices);
eq('ES002 from SourcePrices, sorted', B.get('ES002').map(b => b.MinQty), [500, 2000]);
eq('ES001 falls back to Q1-Q3', B.get('ES001').length, 3);

// --- break for a quantity
eq('below first', T.breakFor(B.get('ES001'), 0).Cost, 1);
eq('at 999', T.breakFor(B.get('ES001'), 999).Cost, 1);
eq('at 1000', T.breakFor(B.get('ES001'), 1000).Cost, 0.8);
eq('at 4999', T.breakFor(B.get('ES001'), 4999).Cost, 0.8);
eq('at 5000', T.breakFor(B.get('ES001'), 5000).Cost, 0.6);
eq('at 1e6', T.breakFor(B.get('ES001'), 1e6).Cost, 0.6);
eq('below a 500 minimum uses first', T.breakFor(B.get('ES002'), 100).Cost, 1.5);
eq('mirror', T.mirrorBreaks(B.get('ES002')), { Q1: 500, CostQ1: 1.5, Q2: 2000, CostQ2: 1.2, Q3: null, CostQ3: null });

// --- source choice; USD rate 0.8 GBP per USD; V002 has 10% import duty
const rate = c => (c === 'USD' ? 0.8 : 1);
const terms = { duty: id => (id === 'V002' ? { pct: 0.1, perUnit: 0 } : null) };
const landedAt = (s, q) => { const b = T.breakFor(B.get(s.SourceID), q); return T.landedCost(s, rate, terms, 46000, b.Cost).landed; };
// ES001 first break £1.00; ES002 1.5 USD*0.8=1.2 +10% = 1.32 -> worst is ES002
eq('worst case', T.chooseSource(S.filter(s => s.ElementID === 'E001'), '@worst', 0, landedAt).SourceID, 'ES002');
// at 1000: ES001 0.8, ES002 1.32 -> cheapest ES001
eq('cheapest at 1000', T.chooseSource(S.filter(s => s.ElementID === 'E001'), '@cheap', 1000, landedAt).SourceID, 'ES001');
// at 2000: ES001 0.8, ES002 1.2*0.8*1.1=1.056 -> ES001
eq('cheapest at 2000', T.chooseSource(S.filter(s => s.ElementID === 'E001'), '@cheap', 2000, landedAt).SourceID, 'ES001');
eq('fastest skips inactive', T.chooseSource(S.filter(s => s.ElementID === 'E001'), '@fast', 1, landedAt).SourceID, 'ES002');
eq('specific', T.chooseSource(S, 'ES003', 1, landedAt).SourceID, 'ES003');
eq('no active source', T.chooseSource([S[2]], '@worst', 1, landedAt), null);

// --- purchase cost
const ctx = { sourceById: new Map(S.map(s => [s.SourceID, s])), breaks: B, rateOf: rate, terms, base: 'GBP' };
let c = T.purchaseCost({ SourceID: 'ES001', Qty: 1200, OrderDate: 46000 }, ctx);
eq('break used', c.brk.MinQty, 1000); eq('unit', c.unit, 0.8); eq('total', c.total, 960); eq('delivery = order + lead', c.delivery, 46030);
c = T.purchaseCost({ SourceID: 'ES002', Qty: 2000, OrderDate: 46000, DeliveryDate: 46005 }, ctx);
eq('landed with duty', c.landed, 1.2 * 0.8 * 1.1); eq('own delivery date', c.delivery, 46005);
c = T.purchaseCost({ SourceID: 'ES001', Qty: 10, UnitCost: 0.5, OrderDate: 46000 }, ctx);
eq('own unit cost wins', c.total, 5);

// --- lots and position
const tb = {
  OpeningStock: [{ OpeningID: 'OS001', ElementID: 'E001', Qty: 100, UnitCost: 0.9, Currency: 'GBP' }, { OpeningID: 'OS002', ElementID: 'E002', Qty: 50, UnitCost: null }],
  StockPurchases: [
    { PurchaseID: 'SP0001', Scenario: 'Budget', ElementID: 'E001', SourceID: 'ES001', Qty: 1000, OrderDate: 46000 },             // due 46030
    { PurchaseID: 'SP0002', Scenario: 'All', ElementID: 'E001', SourceID: 'ES001', Qty: 5000, OrderDate: 46100 },                // due 46130
    { PurchaseID: 'SP0003', Scenario: 'Forecast', ElementID: 'E001', SourceID: 'ES001', Qty: 7, OrderDate: 46000 },
    { PurchaseID: 'SP0004', Scenario: 'Budget', Version: 'B2', ElementID: 'E002', SourceID: 'ES004', Qty: 300, OrderDate: 46000 }
  ]
};
ctx.openingCost = () => 0.25;
const lots = T.stockLots(tb, 'Budget', '', ctx);
eq('E001 lots: opening, Budget, All (not Forecast)', lots.get('E001').map(l => l.id), ['OS001', 'SP0001', 'SP0002']);
eq('opening without cost uses openingCost', lots.get('E002')[0].unitGBP, 0.25);
let pos = T.stockPosition(lots, 46050);
eq('E001 qty at 46050', pos.get('E001').qty, 1100);
eq('E001 value', pos.get('E001').value, 100 * 0.9 + 1000 * 0.8);
eq('E001 on order', pos.get('E001').onOrder, 5000);
eq('E001 next due', pos.get('E001').next, 46130);
pos = T.stockPosition(lots, 46130);
eq('delivered on its date', pos.get('E001').qty, 6100);
eq('E002 version blank chosen: included', pos.get('E002').onOrder + pos.get('E002').received, 300);
eq('version filter excludes other version', T.stockLots(tb, 'Budget', 'B1', ctx).get('E002').length, 1);
eq('version filter keeps its own', T.stockLots(tb, 'Budget', 'B2', ctx).get('E002').length, 2);

// --- can make
eq('can make', T.canMake([{ ElementID: 'E001', qty: 2 }, { ElementID: 'E002', qty: 1 }], e => (e === 'E001' ? 1100 : 50)), 50);
eq('can make limited by E001', T.canMake([{ ElementID: 'E001', qty: 2 }, { ElementID: 'E002', qty: 1 }], e => (e === 'E001' ? 61 : 500)), 30);
eq('can make, missing element', T.canMake([{ ElementID: 'E001', qty: 1 }, { ElementID: 'E009', qty: 1 }], e => (e === 'E001' ? 10 : 0)), 0);

console.log(`${pass} passed, ${fail} failed`);
