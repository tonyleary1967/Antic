// Worked examples for stock step 2: stock purchases and opening stock in the Ledger, FIFO allocation of orders,
// price breaks on order-specific purchases, the balance check, and the report sheets' Stock lines.
const fs = require('fs'), vm = require('vm');
const ROOT = require('path').resolve(__dirname, '..').replace(/\\/g, '/') + '/';
const ctx = { document: { createElement: () => ({}) }, window: {}, console, Date, Math, JSON, Map, Set, WeakMap, Object, Array, Number, String, isNaN, RegExp, Intl, Infinity };
ctx.window.window = ctx.window; vm.createContext(ctx);
for (const f of ['util.js', 'model.js', 'stock.js', 'ledger.js', 'analysis.js', 'report-sheets.js']) vm.runInContext(fs.readFileSync(ROOT + 'addin/src/js/' + f, 'utf8').replace(/^window\.T = window\.T \|\| \{\};/m, 'window.T = window.T || {}; var T = window.T;'), ctx);
const T = ctx.window.T;
const S = s => { const [d, m, y] = s.split('/').map(Number); return T.dateToSerial(new Date(Date.UTC(y, m - 1, d))); };
const tb = rows => ({ rows });
let fails = 0;
const eq = (name, got, want) => { const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want; if (!ok) fails++; console.log((ok ? 'ok   ' : 'FAIL ') + name + ': ' + got + (ok ? '' : ' (want ' + want + ')')); };

// V1: UK, GBP, 30 days. V2: overseas, USD (0.8), 10% import duty.
// E1 from S1: breaks 1+ £2.00, 1000+ £1.50 (lead 10 days). E2 from S2: 1 USD (lead 20 days). P1 = 1 x E1 + 2 x E2.
function tables(extra = {}) {
  return Object.assign({
    Entities: tb([{ EntityID: 'C001', Name: 'Shop', Relationship: 'Customer', TypeID: 'T02' },
      { EntityID: 'V001', Name: 'UK Printer', Relationship: 'Supplier', TypeID: 'T05', PaymentDays: 30 },
      { EntityID: 'V002', Name: 'Far East', Relationship: 'Supplier', TypeID: 'T08' }]),
    TermTypes: tb([{ TermTypeID: 'TT02', TermType: 'Payment' }, { TermTypeID: 'TT15', TermType: 'Import duty' }]),
    CommercialTerms: tb([{ TermID: 'P30', TermTypeID: 'TT02', Name: '30 days' }, { TermID: 'DUTY', TermTypeID: 'TT15', Name: 'Duty 10%' }]),
    TermParameters: tb([{ TermID: 'P30', ParameterName: 'Days to pay', ParameterValue: 30, Unit: 'days' },
      { TermID: 'DUTY', ParameterName: 'Duty', ParameterValue: 0.1, Unit: '%' }, { TermID: 'DUTY', ParameterName: 'Days to pay', ParameterValue: 0, Unit: 'days' }]),
    EntityContracts: tb([{ EntityID: 'V001', TermID: 'P30' }, { EntityID: 'V002', TermID: 'DUTY' }]),
    DefaultTerms: tb([]),
    AppliedFx: tb([{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'USD', RatetoGBP: 0.8 }]),
    Products: tb([{ ProductID: 'P1', SKU: 'FLT-0001', Name: 'Flat card' }]),
    Elements: tb([{ ElementID: 'E1', Name: 'Card' }, { ElementID: 'E2', Name: 'Envelope' }]),
    ProductElements: tb([{ ProductID: 'P1', ElementID: 'E1', QtyPerProduct: 1, SourceID: 'S1' }, { ProductID: 'P1', ElementID: 'E2', QtyPerProduct: 2, SourceID: 'S2' }]),
    ElementSources: tb([{ SourceID: 'S1', ElementID: 'E1', SupplierID: 'V001', Currency: 'GBP', LeadTime: 10, Q1: 1, CostQ1: 2, Status: 'Active' },
      { SourceID: 'S2', ElementID: 'E2', SupplierID: 'V002', Currency: 'USD', LeadTime: 20, Q1: 1, CostQ1: 1, Status: 'Active' }]),
    SourcePrices: tb([{ PriceID: 'PB1', SourceID: 'S1', MinQty: 1, Cost: 2 }, { PriceID: 'PB2', SourceID: 'S1', MinQty: 1000, Cost: 1.5 }, { PriceID: 'PB3', SourceID: 'S2', MinQty: 1, Cost: 1 }]),
    OpeningStock: tb([{ OpeningID: 'OS1', ElementID: 'E1', Qty: 100, UnitCost: 1, Currency: 'GBP' }]),
    StockPurchases: tb([
      { PurchaseID: 'SP1', Scenario: 'Budget', ElementID: 'E1', SourceID: 'S1', Qty: 1000, OrderDate: S('10/01/2027'), Status: 'Ordered' },     // due 20/01, break 1000+ £1.50
      { PurchaseID: 'SP2', Scenario: 'All', ElementID: 'E2', SourceID: 'S2', Qty: 500, OrderDate: S('01/02/2027'), Status: 'Ordered' }]),     // due 21/02, 0.80 + 10% duty
    Orders: tb([
      order({ ID: 'O1', Quantity: 300, 'Shipment Date': S('01/02/2027') }),
      order({ ID: 'O2', Quantity: 500, 'Shipment Date': S('01/03/2027') }),
      order({ ID: 'O3', Quantity: 100, 'Shipment Date': S('01/03/2027'), Fulfil: 'Order' }),
      order({ ID: 'O4', Quantity: 100, 'Shipment Date': S('01/03/2027'), Status: 'Ordered', RepCat: 'Forecast', Version: 'F' }),
      order({ ID: 'O5', Quantity: 50, 'Shipment Date': S('01/04/2027'), Type: 'Return' })]),
    Overheads: tb([]), Accounts: tb([]), AccountGroups: tb([]), Employees: tb([]), Funding: tb([]),
    Scenarios: tb([{ Scenario: 'Budget' }, { Scenario: 'Forecast' }, { Scenario: 'Actual' }])
  }, extra);
}
function order(o) {
  return Object.assign({ ID: 'O1', 'Order Date': S('01/01/2027'), Type: 'Sale', Status: 'Budget', RepCat: 'Budget', Version: 'B', 'Customer ID': 'C001', Customer: 'Shop',
    'Product ID': 'P1', 'Product Ordered': 'Flat card', 'Order Value': 1000, 'Order Cost': 0, 'Customer Settlement Date': S('01/06/2027'), 'Entry Status': 'Active' }, o,
    { 'Purchase Inv date': o['Shipment Date'] });
}
const values = { _PlanStart: S('01/01/2027'), Plan_End: S('31/12/2027'), VatRate: 0.2, _DebtorDelay: 0, _CreditorDelay: 0, ReportingCurrency: 'GBP', OPENING_BANK: 0 };
const build = (t = tables(), v = values) => T.buildLedger({ tables: t, values: v }).rows;
const sum = (rows, f, field = 'Amount') => rows.filter(f).reduce((s, r) => s + r[field], 0);
const months = T.monthsBetween(values._PlanStart, values.Plan_End);
const fx = T.fxRates([{ Curr: 'GBP', RatetoGBP: 1 }, { Curr: 'USD', RatetoGBP: 0.8 }]);
const gbp = rs => T.convertLedger(rs, fx, 'GBP', 'GBP');

let rows = build();
const fromStock = id => sum(rows, r => r.SourceID === id && r.Supply === 'From stock');
const bought = (id, sup) => sum(rows, r => r.SourceID === id && !!r.Supply && r.Supply !== 'From stock' && r.Supplier === sup);

// O1 (1 Feb, 300): E1 300 = opening 100 at £1 + 200 of SP1 at £1.50 = £400; E2 600: SP2 not delivered until 21 Feb, so all bought
eq('O1 from stock (E1: 100 x 1 + 200 x 1.5)', fromStock('O1'), -400);
eq('O1 from-stock row is out of Stock', rows.find(r => r.SourceID === 'O1' && r.Supply === 'From stock').Balance, 'Stock');
eq('O1 E2 bought: 600 USD at 1', bought('O1', 'Far East'), -600);
eq('O1 E1 not bought', bought('O1', 'UK Printer'), 0);
eq('O1 import duty on the 600 bought: 600 x 0.8 x 10%', sum(rows, r => r.SourceID === 'O1' && r.Line === 'Import duty'), -48);
// O2 (1 Mar, 500): E1 500 more of SP1 at £1.50 = 750; E2 1000: SP2's 500 at 0.88 = 440, 500 bought
eq('O2 from stock (750 + 440)', fromStock('O2'), -1190);
eq('O2 E2 shortfall bought: 500 USD', bought('O2', 'Far East'), -500);
// O3: bought for the order (Fulfil = Order): 100 E1 at the first break (100 < 1000) = £200; 200 E2 = 200 USD
eq('O3 not from stock', fromStock('O3'), 0);
eq('O3 E1 bought at £2 (break for 100)', bought('O3', 'UK Printer'), -200);
eq('O3 E2 bought', bought('O3', 'Far East'), -200);
// O4 (Forecast, 1 Mar, 100): its own pool - opening E1 100 at £1, SP2 (All) 200 at 0.88; SP1 is Budget only
eq('O4 forecast from stock (100 + 176)', fromStock('O4'), -276);
// O5: a return isn't taken from stock (cost reversed as bought)
eq('O5 return not from stock', fromStock('O5'), 0);
eq('O5 return reverses a purchase at the first break (50 x 2)', bought('O5', 'UK Printer'), 100);

// Stock purchases
const sp1 = rows.filter(r => r.SourceID === 'SP1');
eq('SP1 only in Budget', [...new Set(sp1.map(r => r.Scenario))].join(), 'Budget');
eq('SP1 owed to the supplier: -1500 (break 1000+)', sum(sp1, r => r.Balance === 'Creditors' && r.Section === 'Stock'), -1500);
eq('SP1 into stock +1500', sum(sp1, r => r.Balance === 'Stock'), 1500);
eq('SP1 input VAT', sum(sp1, r => true, 'VAT'), -300);
eq('SP1 paid 30 days after delivery (20/01 + 30 = Feb)', T.formatDate(sp1.find(r => r.Cash).CashPeriod), '01/02/2027');
eq('SP1 paid with VAT', sum(sp1, r => true, 'Cash'), -1800);
eq('SP1 no profit or loss', sum(sp1, r => T.SECTIONS_PL.includes(r.Section)), 0);
const sp2 = rows.filter(r => r.SourceID === 'SP2');
eq('SP2 (All) in every scenario', [...new Set(sp2.map(r => r.Scenario))].sort().join(), 'Actual,Budget,Forecast');
eq('SP2 duty to customs per scenario: 500 x 0.8 x 10% = 40', sum(sp2, r => r.Scenario === 'Budget' && r.Line === 'Import duty' && r.Balance === 'Creditors'), -40);
eq('SP2 duty is part of stock cost', sum(sp2, r => r.Scenario === 'Budget' && r.Line === 'Import duty' && r.Balance === 'Stock'), 40);
eq('SP2 supplier owed 500 USD', sum(sp2, r => r.Scenario === 'Budget' && r.Line === 'Stock purchases' && r.Balance === 'Creditors'), -500);

// Balances: check is 0 every month in every scenario; closing stock
for (const [sc, ver, want] of [['Budget', 'B', 450], ['Forecast', 'F', 264], ['Actual', '', 540]]) {
  const bal = T.ledgerBalances(gbp(rows), sc, ver, months, 0);
  eq(`${sc}: balance check 0 every month`, bal.filter(b => Math.abs(b.check) > 0.01).length, 0);
  eq(`${sc}: closing stock`, bal[bal.length - 1].Stock, want);
  eq(`${sc}: opening stock is an opening balance (not profit)`, bal[0].OpeningStock, 100);
}
// Budget closing stock: E1 1000 - 200 - 500 = 300 x 1.50 = 450; E2 all used. Forecast: 300 E2 x 0.88. Actual: opening + SP2.
// stock at the end of January in Budget: opening 100 + SP1 1500 delivered 20/01
eq('Budget stock end of January', T.ledgerBalances(gbp(rows), 'Budget', 'B', months, 0)[0].Stock, 1600);

// Net profit sees the stock cost only when sold
const np = sc => sum(gbp(rows), r => r.Scenario === sc && r.Section === 'Cost of sales');
eq('Budget cost of sales = from stock + bought + duty', np('Budget'), -(400 + 480 + 48 + 1190 + 400 + 40 + 200 + 160 + 16) + (100 + 80 + 8));

// Cost adjustment +10% (plans): stock purchases cost 10% more, opening stock doesn't
rows = build(tables(), Object.assign({}, values, { CP_Adjust: 0.1 }));
eq('CP +10%: SP1 into stock 1650', sum(rows, r => r.SourceID === 'SP1' && r.Balance === 'Stock'), 1650);
eq('CP +10%: O1 from stock = 100 x 1 + 200 x 1.65', sum(rows, r => r.SourceID === 'O1' && r.Supply === 'From stock'), -430);
eq('CP +10%: balance check', T.ledgerBalances(gbp(rows), 'Budget', 'B', months, 0).filter(b => Math.abs(b.check) > 0.01).length, 0);

// Price break on an order bought for itself: 1,200 units of E1 reach the 1000+ break
rows = build(tables({ StockPurchases: tb([]), OpeningStock: tb([]), Orders: tb([order({ ID: 'O9', Quantity: 1200, 'Shipment Date': S('01/03/2027') })]) }));
eq('no stock: 1200 E1 at the 1000+ break (£1.50)', sum(rows, r => !!r.Supply && r.Supplier === 'UK Printer'), -1800);
eq('no stock: no Stock rows at all', rows.filter(r => r.Section === 'Stock' || r.Balance === 'Stock').length, 0);

// A purchase in a version: only that version's orders see it
rows = build(tables({ StockPurchases: tb([{ PurchaseID: 'SPV', Scenario: 'Budget', Version: 'OTHER', ElementID: 'E1', SourceID: 'S1', Qty: 1000, OrderDate: S('10/01/2027') }]), OpeningStock: tb([]),
  Orders: tb([order({ ID: 'O1', Quantity: 300, 'Shipment Date': S('01/02/2027') })]) }));
eq('version B order ignores version OTHER stock', sum(rows, r => r.SourceID === 'O1' && r.Supply === 'From stock'), 0);

// Report sheets: Stock on the balance sheet, opening stock with equity, stock payments in the cash flow
rows = build();
const sheets = T.reportSheets(rows, values, 'test');
const labels = s => s.grid.map(r => r[0]).filter(Boolean);
const bs = sheets.find(s => s.sheet === 'Balance sheet') || sheets[3];
eq('balance sheet: Stock line', labels(bs).includes('Stock (at cost)'), true);
eq('balance sheet: Opening stock line', labels(bs).includes('Opening stock'), true);
const cf = sheets.find(s => s.sheet === 'Cash flow') || sheets[2];
eq('cash flow: Paid for stock section', labels(cf).includes('Paid for stock'), true);
const pl = sheets[0];
eq('P&L: no Stock purchases line', labels(pl).includes('Stock purchases'), false);

console.log(fails ? `${fails} FAILED` : 'all passed');

