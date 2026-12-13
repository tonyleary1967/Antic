# Order entry dialog redesign (26 November 2026)

## Problems with the current "Add New Order" form
- Yellow fills everywhere, so it isn't clear what's an input and what's calculated.
- Dates are cut off and wrap ("06/12/202 / 6").
- Cryptic items: "R C" next to Customer, the "Ordered-" title, a "Percentage" checkbox for the licence fee.
- The summary format is broken: it shows "£ 0,000" instead of `£#,##0.00`.
- The customer terms listbox is pink, has no headers and needs a horizontal scrollbar.
- Six buttons with equal weight; Save isn't highlighted; Clear sits next to Close.

## New layout
- **Header:** "New order", with status and transaction type shown as small tags.
- **Two columns:**
  - **Left, inputs in fill-in order:**
    1. Customer and product: Customer, Currency, a one-line terms note, Product, Quantity.
    2. Pricing: unit cost and list price (read only), Discount %, Sell price (calculated, with an Override checkbox), Licence fee (value plus a % or £ dropdown, Include), Commission per unit (Include), Returns % and days (Include).
    3. Dates: Order date, Frequency, Delivery (Override), Ship offset, plus a shaded strip of calculated dates: Shipping, Supplier pay, Licence pay, Customer pays, Returns by.
  - **Right, live order summary laid out like a P&L:** revenue, returns, net revenue, product cost, licence, commission, total cost, then profit and margin highlighted.
- **Buttons:** Bulk entry and Find order on the left; Clear, Cancel (Esc) and **Save order** (the single primary button) on the right.

## Visual conventions
- White box: you can type here. Plain text: calculated, read only. Grey box: calculated but can be overridden.
- One font: Segoe UI 9 on Windows, Helvetica Neue on Mac. Labels go above their boxes.
- Sizes: form about 640 × 470 pt; left column about 420; summary about 190; boxes 18 pt high; buttons 75 × 22.

## Implementation
- Set each control's **Tag** to `in`, `ro`, `ov`, `kpi`, `primary` or `hint`; `StyleForm` styles controls by tag.
- **Override checkboxes** unlock their box and switch it to white.
- **One `Recalc` routine** updates the summary and is called from every input's `Change` event. A `mLoading` flag stops it firing while the form loads.
- **Validation on Save** outlines bad fields in red and shows a single status message.
- **Tab order** follows sections 1 → 2 → 3, then Save.

The code for these is in `../vba/OrderFormStyling.txt`. Paste it into the form's code module.
