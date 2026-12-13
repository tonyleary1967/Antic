# Several fee terms at once: proposal (2026-12-11)

## Status

**Built on 2026-12-12** with the recommended answers (the user's choice): contract fees replace the defaults, an optional Products list, and an order's own fee replaces the term fees.
- **Code:** `terms.fees(entity, date, keys)` in model.js, with `fee()` kept as "the first"; Fee is out of `T.SINGLE_TERM_TYPES`; Fee kind has an optional Products parameter.
- **Ledger:** one Customer fees row per term.
- **Screens:** Orders (the hint lists each fee; "Set for this order" starts from their total) and the Customers "From the defaults" note.
- **Tests:** Node `feestest.js` (36 examples) and all the earlier sets pass. In the browser, a second fee on Northern Gift Agency added its own line, the order hint listed both fees, and the order total matched.
- **Manual:** edition 3.6.
- **Confirmed in Excel by the user on 2026-12-12.**

**The request (from the commercial terms review):** a customer can have several Fee terms that run at the same time. For example, a listing fee of £0.05 per unit, an EPOS data charge of 1% of sales and a warehouse charge of £0.02 per unit.

## How it works today

- Fee is a "single" kind (`T.SINGLE_TERM_TYPES`). A customer can have only one Fee term on any date. Customers and suppliers refuses overlapping dates, and adding a second Fee asks "Replace it / Keep both" (and Keep both then needs dates that don't overlap).
- The resolver's `terms.fee(customer, date)` returns one term: the contract's, else their type's default, else the all-customers default.
- The Ledger books one "Customer fees" line per order (Cost of sales, taken off what the customer pays), tagged with that term.
- An order can "Set for this order" one fee (Unit Fee + Unit Fee Basis on Orders), which replaces the term.

## What changes

1. **Fee is no longer single.** Any number of Fee terms can sit in a contract on the same dates. Adding one no longer asks "Replace it". Overlap checks stay for every other kind.
2. **All apply together.** The resolver gets `terms.fees(customer, date)`, which returns every Fee term valid on the date. Each one is worked out separately: a % of the order value after any trade discount, or an amount per unit.
3. **Ledger:** one "Customer fees" row per fee term, each tagged with its term, so Analysis by "Contract term" shows each fee separately. Cash timing is the same as now.
4. **Orders screen:** the Unit fee line lists each fee that applies, with the total.
5. **Cases:** no change. A case already changes one term's numbers by TermID, so each fee can still be changed on its own.
6. **Default terms:** the Default terms editor lets you add several Fee defaults too.

## Choices for you

**A. Contract fees and default fees together**
- **Recommended: a contract's fees replace the defaults.** If the customer has any Fee term of their own on that date, only theirs apply. Otherwise their type's default fees apply, and failing those, the all-customers default fees. This is the same as how every other kind works now.
- Alternative: they all add up. Contract fees, type default fees and all-customer default fees all apply. This means a default can't be switched off for one customer.

**B. Fees for some products only**
- **Recommended: yes, an optional "Products" parameter, as Royalty has.** It takes SKUs or names separated by commas, and if it's left out the fee covers every product. For example, a display fee only on boxed sets.
- Alternative: no, each fee applies to every product the customer buys.

**C. An order's own fee ("Set for this order")**
- **Recommended: it replaces all the term fees** for that order, as it does now. One figure is easy to understand, and the order screen shows what it replaces.
- Alternative: it's added on top of the term fees.

## Not changing

- The Excel Orders columns (Unit Fee, Unit Fee Basis, Unit Fees) still show only the order's own fee.
- Actuals still take only what's on the order.
- Older workbooks need no new columns or tables. A Products parameter is only stored on fees that use it.

## Testing

- Node examples: two and three concurrent fees (£ and %), dated fees that start and end mid-plan, the contract replacing defaults, a Products filter, the order's own fee, returns orders, and a case changing one fee.
- The earlier term test sets must still pass, and the demo figures must be unchanged (its customers have at most one fee).
- Browser: add two fees to a customer, check the order screen and Build model.

Manual edition 3.6.
