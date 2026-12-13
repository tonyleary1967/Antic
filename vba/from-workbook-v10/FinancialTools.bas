Attribute VB_Name = "FinancialTools"
Public curr As Integer
Const currGBP As Integer = 1
Const currUSD As Integer = 2
Dim DaysMonth(12) As Integer
Public Const Jan = 1
Public Const Feb = 2
Public Const Mar = 3
Public Const Apr = 4
Public Const May = 5
Public Const Jun = 6
Public Const Jul = 7
Public Const Aug = 8
Public Const sep = 9
Public Const Oct = 10
Public Const Nov = 11
Public Const Dec = 12

Function isLeapYear(ByVal YY As Long) As Boolean
    isLeapYear = IIf(YY Mod 100 = 0, YY Mod 400 = 0, YY Mod 4 = 0)
End Function

Public Function LGetCost(CurrDate As Date, CostType As String, CostAmount As Double, StartDate As Date, EndDate As Date)
Exit Function
    If (StartDate = 0) Or (EndDate = 0) Then
        LGetCost = 0
        Exit Function
    End If
        
    CM = Month(CurrDate)
    CD = Day(CurrDate)
    CY = Year(CurrDate)
    
    SM = Month(StartDate)
    sd = Day(StartDate)
    SY = Year(StartDate)
    
    EM = Month(EndDate)
    ed = Day(EndDate)
    EY = Year(EndDate)
    
    Dim DayRate As Double
    
    If isLeapYear(CY) Then LP = 1 Else LP = 0
    
    Select Case CostType
    
        Case "Annual"
          
            If ((CY = SY) And (CM >= SM)) Or ((CY > SY) And (CY < EY)) Or ((CY = EY) And (CM <= EM)) Then
            
                'Check for start and end months by curr month and year
            
                If ((CM = SM) And (CY = SY)) Or ((CM = EM) And (CY = EY)) Then 'If start or end month
                
                    If (CM = SM) And (CY = SY) Then 'If start month
            
                        CAmount = ((CD - sd) + 1) * (CostAmount / (365 + LP))
                    
                    Else
                
                        'If (CM = EM) And (CY = EY) Then
                
                        CAmount = (CD - (CD - ed)) * (CostAmount / (365 + LP))
                
                    End If
                    
                Else
                                
                    CAmount = CD * (CostAmount / (365 + LP))
                
                End If
            
            Else
                
                CAmount = 0
            
            End If
                    LGetCost = CAmount
                    Exit Function
            
        Case "Monthly"
        
            'Check i any cost due in 3-years
            'In or after Start year and  less or equal to End Year we include Start Month onwards until we reach EY and End Month
            'If Start Year and Month >= Start Month AND End Year > Start Year = AMOUNT
            'If START Year = End Year AND Current month <= End Year
            
            LGetCost = 0
            
            'If multi-year
            If (EY > SY) And (StartDate <> 0) Then
            
                'if in start year
                If (CY = SY) Then
                                
                    If (CM < SM) Then
                        CAmount = 0
                        LGetCost = CAmount
                        Exit Function
                    End If
                    
                    If (CM = SM) Then 'If start or end month
                            CAmount = ((CD - sd) + 1) * (CostAmount / CD)
                            LGetCost = CAmount
                            Exit Function
                    End If
                                                        
                    CAmount = CostAmount
                    LGetCost = CAmount
                    Exit Function
                    
                End If
            
                'In between start and end years
                If (CY > SY) And (CY < EY) Then
                    CAmount = CostAmount
                    LGetCost = CAmount
                    Exit Function
                End If
                
                'If before start and efter end years
                If (CY < SY) Or (CY > EY) Then
                    CAmount = 0
                    LGetCost = CAmount
                    Exit Function
                End If
            
                'If multi-year and in end year
                If (CY = EY) Then
                
                    If (CM > EM) Then CAmount = 0
                    If (CM < EM) Then CAmount = CostAmount
                    If (CM = EM) Then
                        CAmount = (CD - (CD - ed)) * (CostAmount / CD)
                    End If
                    
                    LGetCost = CAmount
                    Exit Function
                End If
                                                    
            End If
                
            'Start and End in same year
            If (EY = SY) And (StartDate <> 0) Then
                                                
                If (CY <> SY) Then
                    LGetCost = 0
                    Exit Function
                End If
                
                If (CM < SM) Then
                    LGetCost = 0
                    Exit Function
                End If
                    
                If (CM = SM) Then
                    CAmount = ((CD - sd) + 1) * (CostAmount / CD)
                    LGetCost = CAmount
                    Exit Function
                End If
                
                If (CM = EM) Then
                    CAmount = (CD - (CD - ed)) * (CostAmount / CD)
                    LGetCost = CAmount
                    Exit Function
                End If
                
                If (CM > SM) And (CM < EM) Then
                    CAmount = CostAmount
                    LGetCost = CAmount
                    Exit Function
                End If
                                                                                                        
                If (CM > EM) Then
                    LGetCost = 0
                    Exit Function
                End If
                                                                                                        
            End If
                      
        Case "LS", "CAPEX", "Lump-Sum"
            If (SM = CM) And (SY = CY) Then
                LGetCost = CostAmount
                Exit Function
            End If
                   
  
        Case "Period"
        
            'Rate per day - total amount / days
            DayRate = CostAmount / (EndDate - StartDate)
            
            'Return Zero if outside dates
            'If start and end in same year
            If (SY = EY) And ((CM < SM) Or (CM > EM)) Then
                LGetCost = 0
                Exit Function
            End If
            
            'If mulit-year and if start year and before start month or if end year and past end month
            If (EY > SY) Then
                If ((CY = SY) And (CM < SM)) Or ((CY = EY) And (CM > EM)) Then
                    LGetCost = 0
                    Exit Function
                End If
            End If
            
            If (CY < SY) Then
                    LGetCost = 0
                    Exit Function
                End If
                
               
               'If Start month then partial
                If ((CM = SM) And (CY = SY)) Then
                    CAmount = ((CD - sd) + 1) * DayRate
                    LGetCost = CAmount
                    Exit Function
                End If

'               'If end month
                If ((CM = EM) And (CY = EY)) Then
                    CAmount = (CD - (CD - ed)) * (DayRate)
                    LGetCost = CAmount
                    Exit Function
                End If
                
                'Full month
                
                Dim dys As Variant
                
                dys = MD(CY)
                LGetCost = dys(CM - 1) * DayRate
                
    End Select

End Function

Public Function MD(ByVal Y As Integer)

    Dim x As Integer, dys() As Integer
    x = 0
    
    If isLeapYear(Y) Then x = 1
    
    ReDim dys(0 To 12)
    
    MD = Array(31, 28 + x, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)

End Function
