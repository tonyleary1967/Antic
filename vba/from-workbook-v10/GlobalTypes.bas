Attribute VB_Name = "GlobalTypes"
Public Type CostTxOrg
    TxDate As Date
    CostType As String
    NC As String
    Description As String
    StartDate As Date
    EndDate As Date
    UnitCost As Double
    TotalCost As Double
    Quantity As Long
    Supplier As String
End Type

Public Type CostTx
    TxDate As Date
    Category As String
    Vendor As String
    Description As String
    NC As String
    CostType As String
    StartDate As Date
    EndDate As Date
    UnitNetCost As Double
    Qty As Integer
    TotalNetCost As Double
    VatAmount As Double
    VatRate As Double
End Type

Public Type ElementSource
    Id As String
    Element As String
    Supplier As String
    Q1 As Long
    CQ1 As Double
    Q2 As Long
    CQ2 As Double
    Q3 As Long
    CQ3 As Double
    LeadTime As Integer
End Type

Public Type Element
    FieldIdent As String
    Name As String
    Description As String
    Type As String
End Type

Public Type product
    Name As String
    Description As String
    BaseCost As Double
    Margin As Double
    RRP As Double
    Elements() As ElementSource
End Type

Public Type ContractTerm
    Id As String
    Type As String
    Name As String
    Description As String
    Term As String
    P1Name As String
    P1Amnt As Variant
    P2Name As String
    P2Amnt As Variant
    P3Name As String
    P3Amnt As Variant
End Type

Public Type Customer
    Name As String
    Type As String
    BaseCurrency As String
    SettlementTerms As Integer
    hasReturns As Boolean
    hasCommission As Boolean
    Contract() As ContractTerm
End Type

Public Type Supplier
    Name As String
    Type As String
    Contract() As ContractTerm
End Type


Public Type Order
    OrderType As String
    Customer As String
    OrderDate As Date
    Description As String
    DeliveryDate As Date
    ReturnsDate As Date
    ReturnsPc As Double
    product As String
    VolumeBracket As Long
    UnitCost As Double
    TotalCost As Double
    Quantity As Long
    Supplier As String
    SellPrice As Double
    TotalOrderValue As Double
    GP_PostRets As Double
    GrossMgn As Double
    Discount As Double
    ShipmentOffset As Integer
    ShippingDate As Date
    InvPaymentDate As Date
    SettlementDate As Date
    RevStatus As String
    Returns As Double
    FeesUnit As Double
    FeesOther As Double
    IncludesLicence As Boolean
    LicenceIsPc As Boolean
    LicenceRate As Double
    LicenceAmnt As Double
    Currency As String
    FXRate As Double
End Type


Public Type OrderFull
    Type As String
    Status As String
    RepCat As String
    OrderDate As Date
    Description As String
    Customer As String
    CustType As String
    productOrdered As String
    Quantity As Long
    Discount As Double
    ManualPrice As Double
 ''   SPFull
  '  SPDisc
  '  Ordervalue
'    Supplier
'    DeliveryManual
'    DeliveryDate
'    Shipment Offset
'    ShipmentDate
'    CustomerSettlementDate
''    Rate
'    OrderCost
'    LicenceFee
'    LicenceUnit
'    LicenceAmount
''    FeesUnit
 '   FeesOther
 '   PurchaseInvdate
 '   PurchaseSettlementDate
 '   Currency
  '  FXRate2GBP
   ' Entry Status
End Type

Public Type Employee
    Name As String
    StartDate As String
    BaseSalary As Double
End Type

Public Const IsCustomer = 1
Public Const IsSupplier = 2
Public Const IsProduct = 3

Public Entity As Integer

Public WorkingCustomer As Customer
Public WorkingProduct As product
Public WorkingSupplier As Supplier
