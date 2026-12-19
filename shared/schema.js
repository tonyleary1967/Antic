/* Antic online: the database schema, the single definition of every stored table and column.
   Generated once on 2026-12-13 from the add-in's template and table lists; edit this file by hand from now on.
   Used by server/db/generate.js (SQL migrations), the API (Excel name <-> database name) and the workbook loader.
   Types: text, num (exact numeric), date (Excel serial in the panel), datetime, bool (null = blank, kept), json,
   value (a number or text, kept as it was entered: term parameter and case values).
   ref: the table a column links to (within the same business). derived: calculated columns, worked out in
   shared/derive.js and never stored. dropped: Excel columns not carried online (decided 2026-12-13). */
(function (root) {
  const SCHEMA = {
    version: 1,
    tables: [
      { name: "AccountGroups", db: "account_groups", sheet: "Accounts", key: "GroupID",
        cols: [
          {n: "GroupID",db: "group_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Section",db: "section",type: "text"}
        ] },
      { name: "Accounts", db: "accounts", sheet: "Accounts", key: "AccountID",
        cols: [
          {n: "AccountID",db: "account_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "GroupID",db: "group_id",type: "text",ref: "AccountGroups"},
          {n: "Code",db: "code",type: "text"}
        ],
        derived: ["Group","Section"] },
      { name: "Fx", db: "currencies", sheet: "FX", key: "Currency",
        cols: [
          {n: "Currency",db: "currency",type: "text"}
        ] },
      { name: "FXRates", db: "fx_rates", sheet: "FX", key: "ID",
        cols: [
          {n: "ID",db: "id",type: "text"},
          {n: "Date",db: "date",type: "date"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "XChangetoGBP",db: "xchange_to_gbp",type: "num"}
        ],
        note: "ID is a formula in Excel; online it is stored and given out by the API" },
      { name: "Entities", db: "entities", sheet: "Entities", key: "EntityID",
        cols: [
          {n: "EntityID",db: "entity_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Relationship",db: "relationship",type: "text"},
          {n: "TypeID",db: "type_id",type: "text",ref: "EntityTypes"},
          {n: "Status",db: "status",type: "text"}
        ],
        derived: ["Type","Currency","PaymentDays"] },
      { name: "EntityTypes", db: "entity_types", sheet: "Entities", key: "TypeID",
        cols: [
          {n: "TypeID",db: "type_id",type: "text"},
          {n: "Type",db: "type",type: "text"},
          {n: "Relationship",db: "relationship",type: "text"}
        ] },
      { name: "CommercialTerms", db: "commercial_terms", sheet: "Commercial Terms", key: "TermID",
        cols: [
          {n: "TermID",db: "term_id",type: "text"},
          {n: "TermTypeID",db: "term_type_id",type: "text",ref: "TermTypes"},
          {n: "AppliesTo",db: "applies_to",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"}
        ],
        derived: ["TermType","Parameters"] },
      { name: "TermParameters", db: "term_parameters", sheet: "Commercial Terms", key: "TermParamID",
        cols: [
          {n: "TermParamID",db: "term_param_id",type: "text"},
          {n: "TermID",db: "term_id",type: "text",ref: "CommercialTerms"},
          {n: "ParameterName",db: "parameter_name",type: "text"},
          {n: "ParameterValue",db: "parameter_value",type: "value"},
          {n: "Unit",db: "unit",type: "text"}
        ],
        derived: ["Term"] },
      { name: "EntityContracts", db: "entity_contracts", sheet: "Commercial Terms", key: "ContractTermID",
        cols: [
          {n: "ContractTermID",db: "contract_term_id",type: "text"},
          {n: "EntityID",db: "entity_id",type: "text",ref: "Entities"},
          {n: "TermID",db: "term_id",type: "text",ref: "CommercialTerms"},
          {n: "Start",db: "start",type: "date"},
          {n: "End",db: "end",type: "date"}
        ],
        derived: ["Entity","Term","TermType"] },
      { name: "TermTypes", db: "term_types", sheet: "Commercial Terms", key: "TermTypeID",
        cols: [
          {n: "TermTypeID",db: "term_type_id",type: "text"},
          {n: "TermType",db: "term_type",type: "text"}
        ] },
      { name: "Products", db: "products", sheet: "Product", key: "ProductID",
        cols: [
          {n: "ProductID",db: "product_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Margin",db: "margin",type: "num"},
          {n: "Status",db: "status",type: "text"},
          {n: "SKU",db: "sku",type: "text"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "ParentID",db: "parent_id",type: "text",ref: "Products"},
          {n: "OptionNames",db: "option_names",type: "text"},
          {n: "OptionValues",db: "option_values",type: "text"},
          {n: "PackQty",db: "pack_qty",type: "num"}
        ],
        derived: ["BaseCost","SSP","LeadTime","PayTerms","Elements"],
        dropped: ["OpeningStock"] },
      { name: "ProductElements", db: "product_elements", sheet: "Product", key: "ProductElementID",
        cols: [
          {n: "ProductElementID",db: "product_element_id",type: "text"},
          {n: "ProductID",db: "product_id",type: "text",ref: "Products"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "QtyPerProduct",db: "qty_per_product",type: "num"}
        ],
        derived: ["Product","Element","SourceID","Supplier","UnitCost","LineCost","LeadTime","PayDays"] },
      { name: "Elements", db: "elements", sheet: "Product", key: "ElementID",
        cols: [
          {n: "ElementID",db: "element_id",type: "text"},
          {n: "Type",db: "type",type: "text",ref: "ElementTypes"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Status",db: "status",type: "text"},
          {n: "Stocked",db: "stocked",type: "text"},
          {n: "AccountID",db: "account_id",type: "text",ref: "Accounts"},
          {n: "Code",db: "code",type: "text"}
        ],
        derived: ["Sources"] },
      { name: "ElementSources", db: "element_sources", sheet: "Product", key: "SourceID",
        cols: [
          {n: "SourceID",db: "source_id",type: "text"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "SupplierID",db: "supplier_id",type: "text",ref: "Entities"},
          {n: "LeadTime",db: "lead_time",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "Status",db: "status",type: "text"}
        ],
        derived: ["Q1", "CostQ1", "Element","Supplier","CostQ1GBP","DutyPct","DutyUnit","LandedQ1GBP"],
        dropped: ["Q1","CostQ1","Q2","CostQ2","Q3","CostQ3"] },
      { name: "ElementTypes", db: "element_types", sheet: "Product", key: "Type",
        cols: [
          {n: "Type",db: "type",type: "text"},
          {n: "Stocked",db: "stocked",type: "text"},
          {n: "AccountID",db: "account_id",type: "text",ref: "Accounts"}
        ] },
      { name: "Orders", db: "orders", sheet: "Orders", key: "ID",
        cols: [
          {n: "ID",db: "id",type: "text"},
          {n: "Order Date",db: "order_date",type: "date"},
          {n: "Type",db: "type",type: "text"},
          {n: "Status",db: "status",type: "text",ref: "RevStatus"},
          {n: "Version",db: "version",type: "text"},
          {n: "Order Freq",db: "order_freq",type: "text"},
          {n: "Repeats",db: "repeats",type: "num"},
          {n: "Description",db: "description",type: "text"},
          {n: "Customer ID",db: "customer_id",type: "text",ref: "Entities"},
          {n: "Product ID",db: "product_id",type: "text",ref: "Products"},
          {n: "Quantity",db: "quantity",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "Discount",db: "discount",type: "num"},
          {n: "SP Override",db: "sp_override",type: "bool"},
          {n: "OR Sell Price",db: "or_sell_price",type: "num"},
          {n: "Del Override",db: "del_override",type: "bool"},
          {n: "OR Del Date",db: "or_del_date",type: "date"},
          {n: "Shipment Offset",db: "shipment_offset",type: "num"},
          {n: "Returns Enabled",db: "returns_enabled",type: "bool"},
          {n: "Returns Pct",db: "returns_pct",type: "num"},
          {n: "Returns Days",db: "returns_days",type: "num"},
          {n: "Unit Fee",db: "unit_fee",type: "num"},
          {n: "Unit Fee Basis",db: "unit_fee_basis",type: "text"},
          {n: "Licence Fee",db: "licence_fee",type: "num"},
          {n: "Licence Basis",db: "licence_basis",type: "text"},
          {n: "Entry Status",db: "entry_status",type: "text"},
          {n: "Source Ref",db: "source_ref",type: "text"},
          {n: "List Price",db: "list_price",type: "num"},
          {n: "Fulfil",db: "fulfil",type: "text"}
        ],
        derived: ["Customer","Cust Type","Product Ordered","RepCat","Sign","OrderMnth","Rate","SP Full","SP Disc","Order Value","Returns Value","Order Cost","Unit Fees","Licence Amount","Gross Profit","Delivery date","Delivery Mnth","Shipment Date","Shipment Mnth","Latest Returns Date","Customer Settlement Date","Customer Settlement Mnth","Purchase Inv date","Purchase Invoice Mnth","Purchase Settlement Date","Purchase Settlement Mnth","FXRate2GBP"] },
      { name: "RevStatus", db: "rev_status", sheet: "Orders", key: "Status",
        cols: [
          {n: "Status",db: "status",type: "text"},
          {n: "RepType",db: "rep_type",type: "text"}
        ] },
      { name: "Overheads", db: "overheads", sheet: "Overheads", key: "OverheadID",
        cols: [
          {n: "OverheadID",db: "overhead_id",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "Version",db: "version",type: "text"},
          {n: "AccountID",db: "account_id",type: "text",ref: "Accounts"},
          {n: "SupplierID",db: "supplier_id",type: "text",ref: "Entities"},
          {n: "Description",db: "description",type: "text"},
          {n: "Frequency",db: "frequency",type: "text"},
          {n: "StartDate",db: "start_date",type: "date"},
          {n: "EndDate",db: "end_date",type: "date"},
          {n: "Amount",db: "amount",type: "num"},
          {n: "VatRate",db: "vat_rate",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "PayDays",db: "pay_days",type: "num"}
        ],
        derived: ["Account","Group","Section","Supplier"] },
      { name: "Employees", db: "employees", sheet: "Payroll", key: "EmployeeID",
        cols: [
          {n: "EmployeeID",db: "employee_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Role",db: "role",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "StartDate",db: "start_date",type: "date"},
          {n: "EndDate",db: "end_date",type: "date"},
          {n: "Salary",db: "salary",type: "num"},
          {n: "Bonus",db: "bonus",type: "num"},
          {n: "PensionPct",db: "pension_pct",type: "num"},
          {n: "Healthcare",db: "healthcare",type: "num"},
          {n: "OtherBenefit",db: "other_benefit",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"}
        ],
        derived: ["AdjSalary","MonthlySalary","EmployerNI","Pension","Benefits","MonthlyCost"] },
      { name: "Funding", db: "funding", sheet: "Funding", key: "FundingID",
        cols: [
          {n: "FundingID",db: "funding_id",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "Version",db: "version",type: "text"},
          {n: "Source",db: "source",type: "text"},
          {n: "Type",db: "type",type: "text"},
          {n: "Frequency",db: "frequency",type: "text"},
          {n: "StartDate",db: "start_date",type: "date"},
          {n: "EndDate",db: "end_date",type: "date"},
          {n: "Amount",db: "amount",type: "num"},
          {n: "InterestPct",db: "interest_pct",type: "num"},
          {n: "RepayMonths",db: "repay_months",type: "num"},
          {n: "Description",db: "description",type: "text"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"}
        ] },
      { name: "DefaultTerms", db: "default_terms", sheet: "Commercial Terms", key: "DefaultTermID",
        cols: [
          {n: "DefaultTermID",db: "default_term_id",type: "text"},
          {n: "Relationship",db: "relationship",type: "text"},
          {n: "TypeID",db: "type_id",type: "text",ref: "EntityTypes"},
          {n: "TermID",db: "term_id",type: "text",ref: "CommercialTerms"},
          {n: "Start",db: "start",type: "date"},
          {n: "End",db: "end",type: "date"}
        ] },
      { name: "StockPurchases", db: "stock_purchases", sheet: "Stock", key: "PurchaseID",
        cols: [
          {n: "PurchaseID",db: "purchase_id",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "Version",db: "version",type: "text"},
          {n: "Status",db: "status",type: "text"},
          {n: "OrderDate",db: "order_date",type: "date"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "SourceID",db: "source_id",type: "text",ref: "ElementSources"},
          {n: "Qty",db: "qty",type: "num"},
          {n: "UnitCost",db: "unit_cost",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "DeliveryDate",db: "delivery_date",type: "date"},
          {n: "ProductID",db: "product_id",type: "text",ref: "Products"},
          {n: "Ref",db: "ref",type: "text"},
          {n: "Note",db: "note",type: "text"}
        ] },
      { name: "OpeningStock", db: "opening_stock", sheet: "Stock", key: "OpeningID",
        cols: [
          {n: "OpeningID",db: "opening_id",type: "text"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "Qty",db: "qty",type: "num"},
          {n: "UnitCost",db: "unit_cost",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "Note",db: "note",type: "text"}
        ] },
      { name: "SourcePrices", db: "source_prices", sheet: "Stock", key: "PriceID",
        cols: [
          {n: "PriceID",db: "price_id",type: "text"},
          {n: "SourceID",db: "source_id",type: "text",ref: "ElementSources"},
          {n: "MinQty",db: "min_qty",type: "num"},
          {n: "Cost",db: "cost",type: "num"}
        ] },
      { name: "StockRules", db: "stock_rules", sheet: "Stock", key: "RuleID",
        cols: [
          {n: "RuleID",db: "rule_id",type: "text"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "ProductID",db: "product_id",type: "text",ref: "Products"},
          {n: "Method",db: "method",type: "text"},
          {n: "MinLevel",db: "min_level",type: "num"},
          {n: "CoverMonths",db: "cover_months",type: "num"},
          {n: "BufferPct",db: "buffer_pct",type: "num"},
          {n: "RepeatQty",db: "repeat_qty",type: "num"},
          {n: "Supplier",db: "supplier",type: "text"},
          {n: "Fallback",db: "fallback",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "Note",db: "note",type: "text"},
          {n: "LossPct",db: "loss_pct",type: "num"}
        ] },
      { name: "StockAdjustments", db: "stock_adjustments", sheet: "Stock", key: "AdjustmentID",
        cols: [
          {n: "AdjustmentID",db: "adjustment_id",type: "text"},
          {n: "Date",db: "date",type: "date"},
          {n: "Kind",db: "kind",type: "text"},
          {n: "ElementID",db: "element_id",type: "text",ref: "Elements"},
          {n: "CountedQty",db: "counted_qty",type: "num"},
          {n: "Qty",db: "qty",type: "num"},
          {n: "Reason",db: "reason",type: "text"},
          {n: "Scenario",db: "scenario",type: "text"},
          {n: "Version",db: "version",type: "text"},
          {n: "UnitCost",db: "unit_cost",type: "num"},
          {n: "Currency",db: "currency",type: "text",ref: "Fx"},
          {n: "BookQty",db: "book_qty",type: "num"},
          {n: "CountRef",db: "count_ref",type: "text"},
          {n: "Note",db: "note",type: "text"}
        ] },
      { name: "Roles", db: "roles", sheet: "Users", key: "RoleID",
        cols: [
          {n: "RoleID",db: "role_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Locked",db: "locked",type: "text"}
        ] },
      { name: "RolePermissions", db: "role_permissions", sheet: "Users", key: "RolePermID",
        cols: [
          {n: "RolePermID",db: "role_perm_id",type: "text"},
          {n: "RoleID",db: "role_id",type: "text",ref: "Roles"},
          {n: "Area",db: "area",type: "text"},
          {n: "Level",db: "level",type: "text"}
        ] },
      { name: "ImportMaps", db: "import_maps", sheet: "Imports", key: "MapID",
        cols: [
          {n: "MapID",db: "map_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Target",db: "target",type: "text"},
          {n: "Definition",db: "definition",type: "json"}
        ] },
      { name: "Imports", db: "imports", sheet: "Imports", key: "ImportID",
        cols: [
          {n: "ImportID",db: "import_id",type: "text"},
          {n: "When",db: "when",type: "datetime"},
          {n: "User",db: "user",type: "text"},
          {n: "Target",db: "target",type: "text"},
          {n: "Source",db: "source",type: "text"},
          {n: "Added",db: "added",type: "num"},
          {n: "Updated",db: "updated",type: "num"},
          {n: "Created",db: "created",type: "num"},
          {n: "Status",db: "status",type: "text"}
        ] },
      { name: "ImportChanges", db: "import_changes", sheet: "Imports", key: "ChangeID",
        cols: [
          {n: "ChangeID",db: "change_id",type: "text"},
          {n: "ImportID",db: "import_id",type: "text",ref: "Imports"},
          {n: "TableName",db: "table_name",type: "text"},
          {n: "RecordID",db: "record_id",type: "text"},
          {n: "Action",db: "action",type: "text"},
          {n: "Before",db: "before",type: "json"}
        ] },
      { name: "ReportDefs", db: "report_defs", sheet: "Saved reports", key: "ReportID",
        cols: [
          {n: "ReportID",db: "report_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Definition",db: "definition",type: "json"}
        ] },
      { name: "Dashboards", db: "dashboards", sheet: "Saved reports", key: "DashboardID",
        cols: [
          {n: "DashboardID",db: "dashboard_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Items",db: "items",type: "json"}
        ] },
      { name: "Cases", db: "cases", sheet: "Cases", key: "CaseID",
        cols: [
          {n: "CaseID",db: "case_id",type: "text"},
          {n: "Name",db: "name",type: "text"},
          {n: "Description",db: "description",type: "text"},
          {n: "Active",db: "active",type: "text"}
        ] },
      { name: "CaseValues", db: "case_values", sheet: "Cases", key: "CaseValueID",
        cols: [
          {n: "CaseValueID",db: "case_value_id",type: "text"},
          {n: "CaseID",db: "case_id",type: "text",ref: "Cases"},
          {n: "Parameter",db: "parameter",type: "text"},
          {n: "Value",db: "value",type: "value"}
        ] },
      { name: "Feedback", db: "feedback", sheet: "Feedback", key: "FeedbackID",
        cols: [
          {n: "FeedbackID",db: "feedback_id",type: "text"},
          {n: "Logged",db: "logged",type: "datetime"},
          {n: "User",db: "user",type: "text"},
          {n: "Category",db: "category",type: "text"},
          {n: "Text",db: "text",type: "text"},
          {n: "Screen",db: "screen",type: "text"},
          {n: "Record",db: "record",type: "text"},
          {n: "Version",db: "version",type: "text"},
          {n: "LastError",db: "last_error",type: "text"},
          {n: "Status",db: "status",type: "text"},
          {n: "DoneIn",db: "done_in",type: "text"}
        ] }
    ],
    ledger: [
      {n: "Scenario",db: "scenario",type: "text"},
      {n: "Version",db: "version",type: "text"},
      {n: "Source",db: "source",type: "text"},
      {n: "SourceID",db: "source_id",type: "text"},
      {n: "Section",db: "section",type: "text"},
      {n: "Line",db: "line",type: "text"},
      {n: "Account",db: "account",type: "text"},
      {n: "Period",db: "period",type: "date"},
      {n: "Amount",db: "amount",type: "num"},
      {n: "VAT",db: "vat",type: "num"},
      {n: "CashPeriod",db: "cash_period",type: "date"},
      {n: "Cash",db: "cash",type: "num"},
      {n: "Balance",db: "balance",type: "text"},
      {n: "Case",db: "case",type: "text"},
      {n: "Customer",db: "customer",type: "text"},
      {n: "CustomerType",db: "customer_type",type: "text"},
      {n: "Product",db: "product",type: "text"},
      {n: "Quantity",db: "quantity",type: "num"},
      {n: "Supplier",db: "supplier",type: "text"},
      {n: "Status",db: "status",type: "text"},
      {n: "SKU",db: "sku",type: "text"},
      {n: "Currency",db: "currency",type: "text"},
      {n: "Term",db: "term",type: "text"},
      {n: "Family",db: "family",type: "text"},
      {n: "Options",db: "options",type: "text"},
      {n: "Element",db: "element",type: "text"},
      {n: "Saving",db: "saving",type: "num"},
      {n: "Adjustment",db: "adjustment",type: "text"},
      {n: "Supply",db: "supply",type: "text"}
    ],
    // Fixed lists: part of the model's rules, the same for every business (not stored per business).
    lists: {
      TxStatus: {columns: ["Status"],rows: [["Active"],["InActive"],["Deleted"]]},
      Sections: {columns: ["Section"],rows: [["Cost of sales"],["Payroll"],["Overheads"],["Finance"],["Other income"]]},
      Relationships: {columns: ["Relationship"],rows: [["Customer"],["Supplier"]]},
      EntityStatus: {columns: ["Status"],rows: [["Target"],["Current"],["On Stop"],["Red"],["Amber"],["Green"]]},
      AppliesTo: {columns: ["Applies To"],rows: [["Customer"],["Supplier"],["All"]]},
      ParamUnits: {columns: ["Unit"],rows: [["%"],["days"],["£"],["number"],["text"]]},
      OrderTypes: {columns: ["OrderType"],rows: [["Monthly"],["Quarterly"],["Lump-Sum"]]},
      TxTypes: {columns: ["Tx Type"],rows: [["Sale"],["Return"]]},
      FeeBasis: {columns: ["Basis","Meaning"],rows: [["£/unit","Amount per unit sold"],["%","Percentage of order value"]]},
      Scenarios: {columns: ["Scenario"],rows: [["Budget"],["Forecast"],["Actual"]]},
      Frequencies: {columns: ["Frequency","Meaning"],rows: [["Lump sum","Once, on the start date"],["Monthly","Every month from start to end"],["Quarterly","Every 3 months from start to end"],["Annual","Every 12 months from start to end"]]},
      FundingTypes: {columns: ["Type","Meaning"],rows: [["Equity","Share capital invested"],["Loan","Borrowing, repaid with interest"],["Grant","Money received that is not repaid"]]}
    }
  };
  SCHEMA.byName = Object.fromEntries(SCHEMA.tables.map(t => [t.name, t]));
  if (typeof module !== 'undefined' && module.exports) module.exports = SCHEMA;
  else { root.T = root.T || {}; root.T.SCHEMA = SCHEMA; }
})(typeof window !== 'undefined' ? window : globalThis);
