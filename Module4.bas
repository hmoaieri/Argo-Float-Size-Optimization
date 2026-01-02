Attribute VB_Name = "Module4"
'Attribute VB_Name = "Module4"

Option Explicit

' ==============================================
' MAIN DESIGN CALCULATION FUNCTION
' ==============================================

Sub CalculateArgoFloatDesignCorrected()
    Dim wsInput As Worksheet, wsConst As Worksheet, wsOutput As Worksheet
    Dim startTime As Double
    startTime = Timer
    
    ' Set worksheet references
    Set wsInput = ThisWorkbook.Sheets("Input_Parameters")
    Set wsConst = ThisWorkbook.Sheets("Constants")
    
    ' Create or clear output sheet
    On Error Resume Next
    Set wsOutput = ThisWorkbook.Sheets("Design_Output")
    If wsOutput Is Nothing Then
        Set wsOutput = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        wsOutput.name = "Design_Output"
    End If
    On Error GoTo 0
    
    wsOutput.Cells.Clear
    
    ' ==============================================
    ' READ AND VALIDATE INPUTS
    ' ==============================================
    
    Dim inputData As Collection
    Set inputData = ReadAndValidateInputs(wsInput)
    
    Dim constData As Collection
    Set constData = ReadAndValidateConstants(wsConst)
    
    ' ==============================================
    ' PERFORM CALCULATIONS
    ' ==============================================
    
    Dim results As Collection
    Set results = PerformCalculations(inputData, constData)
    
    ' ==============================================
    ' GENERATE OUTPUT
    ' ==============================================
    
    GenerateOutputReport wsOutput, inputData, constData, results
    
    ' ==============================================
    ' DISPLAY RESULTS
    ' ==============================================
    
    Dim elapsedTime As Double
    elapsedTime = Timer - startTime
    
    ShowResultsSummary results, elapsedTime
End Sub

' ==============================================
' READ AND VALIDATE INPUTS
' ==============================================

Function ReadAndValidateInputs(ws As Worksheet) As Collection
    Dim col As New Collection
    
    With ws
        Debug.Print "=== READING INPUT PARAMETERS ==="
        
        ' Read values directly from exact cell positions based on sheet structure
        ' Parameter column A, Value column B starting at row 2
        
        ' Mission Parameters
        col.Add GetCellValue(.Range("B2")), "TargetDepth"         ' Target Depth
        col.Add GetCellValue(.Range("B3")), "ParkingDepth"       ' Parking Depth
        col.Add GetCellValue(.Range("B4")), "NumberofCycles"     ' Number of Cycles
        col.Add GetCellValue(.Range("B5")), "CyclePeriod"        ' Cycle Period
        col.Add GetCellValue(.Range("B6")), "AscentSpeed"        ' Ascent Speed
        col.Add GetCellValue(.Range("B7")), "DescentSpeed"       ' Descent Speed
        col.Add GetCellValue(.Range("B8")), "SurfaceTime"        ' Surface Time
        
        ' Hull Parameters (skip row 9 which is empty in sheet)
        col.Add GetCellValue(.Range("B10")), "HullLength"        ' Hull Length
        col.Add GetCellValue(.Range("B11")), "HullDiameter"      ' Hull Diameter
        col.Add GetCellValue(.Range("B12")), "Material"          ' Material
        col.Add GetCellValue(.Range("B13")), "HullThickness"     ' Hull Thickness (may be empty)
        col.Add GetCellValue(.Range("B14")), "PayloadMass"       ' Payload Mass
        
        ' Debug output
        Debug.Print "TargetDepth: " & col("TargetDepth")
        Debug.Print "ParkingDepth: " & col("ParkingDepth")
        Debug.Print "HullLength: " & col("HullLength")
        Debug.Print "HullDiameter: " & col("HullDiameter")
        Debug.Print "PayloadMass: " & col("PayloadMass")
        Debug.Print "AscentSpeed: " & col("AscentSpeed")
        Debug.Print "DescentSpeed: " & col("DescentSpeed")
    End With
    
    Set ReadAndValidateInputs = col
End Function

Function GetCellValue(cell As Range) As Variant
    On Error Resume Next
    If cell.HasFormula Then
        GetCellValue = cell.value
    ElseIf IsNumeric(cell.value) Then
        GetCellValue = CDbl(cell.value)
    ElseIf cell.value <> "" Then
        GetCellValue = cell.value
    Else
        GetCellValue = Empty
    End If
    On Error GoTo 0
End Function

' ==============================================
' READ CONSTANTS
' ==============================================

Function ReadAndValidateConstants(ws As Worksheet) As Collection
    Dim col As New Collection
    
    With ws
        Debug.Print vbCrLf & "=== READING CONSTANTS ==="
        
        ' Read constants from Constants sheet
        ' Column A: Constant name, Column B: Value, Column D: Code Name
        
        Dim lastRow As Long
        lastRow = .Cells(.Rows.count, 1).End(xlUp).row
        
        Dim i As Long
        For i = 2 To lastRow ' Start from row 2 (row 1 is header)
            Dim constName As String
            constName = Trim(.Cells(i, 1).value)
            Dim constValue As Variant
            constValue = .Cells(i, 2).value
            Dim codeName As String
            codeName = Trim(.Cells(i, 4).value)
            
            If constName <> "" And codeName <> "" Then
                ' Convert to Double if numeric
                If IsNumeric(constValue) Then
                    col.Add CDbl(constValue), codeName
                    Debug.Print codeName & " = " & constValue
                Else
                    col.Add constValue, codeName
                    Debug.Print codeName & " = '" & constValue & "'"
                End If
            End If
        Next i
    End With
    
    Set ReadAndValidateConstants = col
End Function

' ==============================================
' PERFORM CALCULATIONS
' ==============================================

Function PerformCalculations(inputData As Collection, constData As Collection) As Collection
    Dim results As New Collection
    
    ' ==============================================
    ' EXTRACT INPUTS
    ' ==============================================
    
    Dim D_o As Double, L As Double, M_payload As Double
    Dim H_max As Double, v_a As Double, N_cycles As Double
    Dim v_d As Double, H_park As Double, T_cycle As Double, T_surface As Double
    Dim t_input As Variant
    
    ' Read values from inputData collection
    D_o = CDbl(GetFromCollection(inputData, "HullDiameter"))
    L = CDbl(GetFromCollection(inputData, "HullLength"))
    M_payload = CDbl(GetFromCollection(inputData, "PayloadMass"))
    H_max = CDbl(GetFromCollection(inputData, "TargetDepth"))
    H_park = CDbl(GetFromCollection(inputData, "ParkingDepth"))
    v_a = CDbl(GetFromCollection(inputData, "AscentSpeed"))
    v_d = CDbl(GetFromCollection(inputData, "DescentSpeed"))
    N_cycles = CDbl(GetFromCollection(inputData, "NumberofCycles"))
    T_cycle = CDbl(GetFromCollection(inputData, "CyclePeriod"))
    T_surface = CDbl(GetFromCollection(inputData, "SurfaceTime"))
    
    ' Hull Thickness might be empty
    t_input = GetFromCollection(inputData, "HullThickness")
    
    ' Debug output
    Debug.Print "=== INPUT VALUES ==="
    Debug.Print "Hull Diameter: " & D_o & " m"
    Debug.Print "Hull Length: " & L & " m"
    Debug.Print "Payload Mass: " & M_payload & " kg"
    Debug.Print "Target Depth: " & H_max & " m"
    Debug.Print "Parking Depth: " & H_park & " m"
    Debug.Print "Ascent Speed: " & v_a & " m/s"
    Debug.Print "Descent Speed: " & v_d & " m/s"
    Debug.Print "Number of Cycles: " & N_cycles
    Debug.Print "Cycle Period: " & T_cycle & " days"
    Debug.Print "Surface Time: " & T_surface & " hours"
    If Not IsEmpty(t_input) Then
        Debug.Print "Hull Thickness (input): " & t_input & " m"
    End If
    
    ' ==============================================
    ' EXTRACT CONSTANTS
    ' ==============================================
    
    Dim rho_sw As Double, rho_Al As Double, rho_oil As Double
    Dim g As Double, C_D As Double, eta_batt As Double
    Dim f_safety As Double, E_elec_cycle As Double, k_margin As Double
    Dim alpha_be As Double, beta_be As Double, gamma_be As Double
    Dim M_el As Double, E_Al As Double, k_be As Double
    Dim sigma_yield As Double, SF As Double, k_DNV As Double, C_DNV As Double
    
    ' Read from constants collection
    rho_sw = CDbl(GetFromCollection(constData, "rho_sw"))
    rho_Al = CDbl(GetFromCollection(constData, "rho_Al"))
    rho_oil = CDbl(GetFromCollection(constData, "rho_oil"))
    g = CDbl(GetFromCollection(constData, "g"))
    C_D = CDbl(GetFromCollection(constData, "C_D"))
    eta_batt = CDbl(GetFromCollection(constData, "eta_batt"))
    f_safety = CDbl(GetFromCollection(constData, "f_safety"))
    E_elec_cycle = CDbl(GetFromCollection(constData, "E_elec_cycle"))
    k_margin = CDbl(GetFromCollection(constData, "k_margin"))
    alpha_be = CDbl(GetFromCollection(constData, "alpha_be"))
    beta_be = CDbl(GetFromCollection(constData, "beta_be"))
    gamma_be = CDbl(GetFromCollection(constData, "gamma_be"))
    M_el = CDbl(GetFromCollection(constData, "M_el"))
    E_Al = CDbl(GetFromCollection(constData, "E_Al"))
    k_be = CDbl(GetFromCollection(constData, "k_be"))
    sigma_yield = CDbl(GetFromCollection(constData, "sigma_yield"))
    SF = CDbl(GetFromCollection(constData, "SF"))
    k_DNV = CDbl(GetFromCollection(constData, "k_DNV"))
    C_DNV = CDbl(GetFromCollection(constData, "C_DNV"))
    
    Debug.Print "=== CONSTANTS ==="
    Debug.Print "rho_sw: " & rho_sw & " kg/m³"
    Debug.Print "rho_Al: " & rho_Al & " kg/m³"
    Debug.Print "g: " & g & " m/s²"
    Debug.Print "eta_batt: " & eta_batt & " kWh/kg"
    
    ' ==============================================
    ' 1. CALCULATE HULL THICKNESS
    ' ==============================================
    
    Dim t_hull As Double
    If Not IsEmpty(t_input) And IsNumeric(t_input) And t_input > 0 Then
        ' Use input thickness if provided
        t_hull = CDbl(t_input)
        Debug.Print "Using input hull thickness: " & t_hull & " m"
    Else
        ' Calculate thickness based on DNV rules
        t_hull = CalculateHullThicknessFromDNV(D_o, H_max, sigma_yield, SF, rho_sw, g, k_DNV, C_DNV)
        Debug.Print "Calculated hull thickness (DNV): " & t_hull & " m"
    End If
    
    ' Store t_hull in results collection for output
    results.Add t_hull, "HullThickness"
    
    ' ==============================================
    ' 2. CALCULATE BUOYANCY ENGINE VOLUME
    ' ==============================================
    
    Dim Delta_V As Double
    Delta_V = CalculateBuoyancyVolume(D_o, v_a, C_D, g, k_margin)
    results.Add Delta_V, "BuoyancyEngineVolume"
    
    ' ==============================================
    ' 3. CALCULATE MAXIMUM PRESSURE
    ' ==============================================
    
    Dim P_max As Double
    P_max = rho_sw * g * H_max
    results.Add P_max, "MaxPressure"
    
    ' ==============================================
    ' 4. CALCULATE MASSES
    ' ==============================================
    
    Dim M_hull As Double
    M_hull = CalculateHullMass(D_o, L, t_hull, rho_Al)
    results.Add M_hull, "HullMass"
    
    Dim M_battery As Double
    M_battery = CalculateBatteryMass(N_cycles, E_elec_cycle, eta_batt, f_safety, P_max, Delta_V)
    results.Add M_battery, "BatteryMass"
    
    Dim M_be As Double
    M_be = CalculateBuoyancyEngineMass(alpha_be, beta_be, gamma_be, Delta_V, P_max)
    results.Add M_be, "BuoyancyEngineMass"
    
    Dim M_oil As Double
    M_oil = 2 * rho_oil * Delta_V
    results.Add M_oil, "OilMass"
    
    ' ==============================================
    ' 5. CALCULATE TOTAL MASS
    ' ==============================================
    
    Dim M_total As Double
    M_total = M_hull + M_battery + M_be + M_oil + M_payload + M_el
    results.Add M_total, "TotalMass"
    
    ' ==============================================
    ' 6. CALCULATE DISPLACEMENT AND BALLAST
    ' ==============================================
    
    Dim V_disp As Double
    V_disp = CalculateDisplacementVolume(D_o, L)
    results.Add V_disp, "DisplacementVolume"
    
    Dim M_ballast As Double
    M_ballast = rho_sw * V_disp - M_total
    results.Add M_ballast, "BallastMass"
    
    ' ==============================================
    ' 7. CALCULATE BUOYANCY RESERVE
    ' ==============================================
    
    Dim buoyancy_reserve As Double
    If M_total > 0 Then
        buoyancy_reserve = (V_disp * rho_sw - M_total) / M_total * 100
    Else
        buoyancy_reserve = 0
    End If
    results.Add buoyancy_reserve, "BuoyancyReserve"
    
    ' ==============================================
    ' 8. READ AND CHECK CONSTRAINTS FROM INPUT SHEET
    ' ==============================================
    
    Dim constraints As Collection
    Set constraints = ReadConstraintsFromInputSheet()
    
    Dim isFeasible As Boolean
    Dim feasibilityMsg As String
    
    isFeasible = True
    feasibilityMsg = ""
    
    ' Primary buoyancy check
    If M_ballast < 0 Then
        isFeasible = False
        feasibilityMsg = "FAIL: Negative buoyancy - float will sink! " & _
                        "(Mass = " & Format(M_total, "0.0") & " kg > " & _
                        "Displacement = " & Format(rho_sw * V_disp, "0.0") & " kg)" & vbCrLf
    End If
    
    ' Check all constraints from input sheet
    If Not constraints Is Nothing Then
        Dim constraintDict As Object
        For Each constraintDict In constraints
            Dim paramName As String
            paramName = constraintDict("Name")
            Dim minVal As Double
            minVal = constraintDict("Min")
            Dim maxVal As Double
            maxVal = constraintDict("Max")
            
            ' Get current value for this parameter
            Dim currentVal As Double
            currentVal = GetParameterValue(paramName, D_o, L, t_hull, M_payload, H_max, _
                                          v_a, v_d, N_cycles, H_park, T_cycle, T_surface)
            
            ' Check constraint
            If minVal > 0 And currentVal < minVal Then
                isFeasible = False
                feasibilityMsg = feasibilityMsg & "FAIL: " & paramName & " (" & _
                                Format(currentVal, "0.###") & ") below minimum (" & _
                                Format(minVal, "0.###") & ")" & vbCrLf
            End If
            
            If maxVal > 0 And currentVal > maxVal Then
                isFeasible = False
                feasibilityMsg = feasibilityMsg & "FAIL: " & paramName & " (" & _
                                Format(currentVal, "0.###") & ") above maximum (" & _
                                Format(maxVal, "0.###") & ")" & vbCrLf
            End If
        Next constraintDict
    End If
    
    results.Add isFeasible, "IsFeasible"
    results.Add feasibilityMsg, "FeasibilityMessage"
    results.Add constraints, "Constraints"
    
    ' Store t_hull as the final hull thickness value
    results.Add t_hull, "FinalHullThickness"
    
    Set PerformCalculations = results
End Function

' ==============================================
' HELPER FUNCTIONS
' ==============================================

Function GetFromCollection(col As Collection, key As String) As Variant
    On Error Resume Next
    GetFromCollection = col(key)
    If Err.Number <> 0 Then
        GetFromCollection = Empty
    End If
    On Error GoTo 0
End Function

Function GetParameterValue(paramName As String, D_o As Double, L As Double, t_hull As Double, _
                          M_payload As Double, H_max As Double, v_a As Double, v_d As Double, _
                          N_cycles As Double, H_park As Double, T_cycle As Double, T_surface As Double) As Double
    Select Case paramName
        Case "Hull Diameter": GetParameterValue = D_o
        Case "Hull Length": GetParameterValue = L
        Case "Hull Thickness": GetParameterValue = t_hull
        Case "Payload Mass": GetParameterValue = M_payload
        Case "Target Depth": GetParameterValue = H_max
        Case "Parking Depth": GetParameterValue = H_park
        Case "Ascent Speed": GetParameterValue = v_a
        Case "Descent Speed": GetParameterValue = v_d
        Case "Number of Cycles": GetParameterValue = N_cycles
        Case "Cycle Period": GetParameterValue = T_cycle
        Case "Surface Time": GetParameterValue = T_surface
        Case Else: GetParameterValue = 0
    End Select
End Function

' ==============================================
' CALCULATION FUNCTIONS
' ==============================================

Function CalculateHullThicknessFromDNV(D_o As Double, H_max As Double, sigma_yield As Double, _
                                      SF As Double, rho_sw As Double, g As Double, _
                                      k_DNV As Double, C_DNV As Double) As Double
    ' Calculate hull thickness using DNV rules
    
    ' 1. Pressure at maximum depth
    Dim P_design As Double
    P_design = rho_sw * g * H_max
    
    ' 2. Allowable stress
    Dim sigma_allowable As Double
    sigma_allowable = sigma_yield / SF
    
    ' 3. Thickness for pressure (thin-walled cylinder)
    Dim t_pressure As Double
    t_pressure = (P_design * D_o) / (2 * sigma_allowable)
    
    ' 4. DNV formula: t = (P * D) / (2 * s) + k * D + C
    Dim t_dnv As Double
    t_dnv = (P_design * D_o) / (2 * sigma_allowable) + k_DNV * D_o + C_DNV
    
    ' 5. Use the larger of pressure thickness or DNV thickness
    Dim t_calc As Double
    t_calc = Application.WorksheetFunction.Max(t_pressure, t_dnv)
    
    ' 6. Apply minimum thickness (3mm) and corrosion allowance (1mm)
    t_calc = Application.WorksheetFunction.Max(t_calc, 0.003)
    t_calc = t_calc + 0.001  ' Corrosion allowance
    
    Debug.Print "=== HULL THICKNESS CALCULATION (DNV) ==="
    Debug.Print "P_design: " & P_design & " Pa"
    Debug.Print "sigma_allowable: " & sigma_allowable & " Pa"
    Debug.Print "t_pressure: " & t_pressure & " m"
    Debug.Print "t_dnv: " & t_dnv & " m"
    Debug.Print "Final thickness: " & t_calc & " m (" & t_calc * 1000 & " mm)"
    
    CalculateHullThicknessFromDNV = t_calc
End Function

Function CalculateBuoyancyVolume(D_o As Double, v_a As Double, C_D As Double, _
                                g As Double, k_margin As Double) As Double
    ' Calculate required buoyancy engine volume
    
    Dim A As Double
    A = WorksheetFunction.Pi * D_o ^ 2 / 4
    
    Dim Delta_V_req As Double
    If g > 0 Then
        Delta_V_req = (C_D * A * v_a ^ 2) / (2 * g)
    Else
        Delta_V_req = 0
    End If
    
    ' Apply safety margin
    Delta_V_req = k_margin * Delta_V_req
    
    ' Apply reasonable bounds (50 cm³ to 1000 cm³)
    Delta_V_req = Application.WorksheetFunction.Max(Delta_V_req, 0.00005)   ' 50 cm³
    Delta_V_req = Application.WorksheetFunction.Min(Delta_V_req, 0.001)     ' 1000 cm³
    
    ' Add 10% tolerance
    CalculateBuoyancyVolume = Delta_V_req * 1.1
    
    Debug.Print "=== BUOYANCY VOLUME ==="
    Debug.Print "A: " & A & " m²"
    Debug.Print "Delta_V_req: " & Delta_V_req & " m³"
    Debug.Print "Final Delta_V: " & CalculateBuoyancyVolume & " m³"
End Function

Function CalculateHullMass(D_o As Double, L As Double, t As Double, rho_Al As Double) As Double
    ' Calculate hull mass as cylinder shell
    
    Dim V_hull As Double
    V_hull = WorksheetFunction.Pi * D_o * t * L
    
    CalculateHullMass = rho_Al * V_hull
    
    Debug.Print "=== HULL MASS ==="
    Debug.Print "V_hull: " & V_hull & " m³"
    Debug.Print "M_hull: " & CalculateHullMass & " kg"
End Function

Function CalculateBatteryMass(N_cycles As Double, E_elec_cycle As Double, _
                             eta_batt As Double, f_safety As Double, _
                             P_max As Double, Delta_V As Double) As Double
    ' Calculate battery mass required for mission
    
    ' Convert units
    Dim E_elec_J As Double
    E_elec_J = E_elec_cycle * 3600  ' Wh to J
    
    Dim eta_batt_J As Double
    eta_batt_J = eta_batt * 3600000  ' kWh/kg to J/kg
    
    ' Calculate pump energy (2 cycles: fill and empty)
    Dim E_pump As Double
    E_pump = 2 * P_max * Delta_V
    
    ' Total energy for mission
    Dim E_total As Double
    E_total = N_cycles * (E_elec_J + E_pump)
    
    ' Battery mass with safety factor
    If eta_batt_J * f_safety > 0 Then
        CalculateBatteryMass = E_total / (eta_batt_J * f_safety)
    Else
        CalculateBatteryMass = 0
    End If
    
    Debug.Print "=== BATTERY MASS ==="
    Debug.Print "E_elec_J: " & E_elec_J & " J/cycle"
    Debug.Print "E_pump: " & E_pump & " J/cycle"
    Debug.Print "E_total: " & E_total & " J"
    Debug.Print "M_battery: " & CalculateBatteryMass & " kg"
End Function

Function CalculateBuoyancyEngineMass(alpha_be As Double, beta_be As Double, _
                                    gamma_be As Double, Delta_V As Double, _
                                    P_max As Double) As Double
    ' Calculate buoyancy engine mass
    
    CalculateBuoyancyEngineMass = alpha_be + _
                                 beta_be * Delta_V + _
                                 gamma_be * P_max * Delta_V
    
    Debug.Print "=== BUOYANCY ENGINE MASS ==="
    Debug.Print "M_be: " & CalculateBuoyancyEngineMass & " kg"
End Function

Function CalculateDisplacementVolume(D_o As Double, L As Double) As Double
    ' Calculate displacement volume of cylindrical hull
    
    CalculateDisplacementVolume = WorksheetFunction.Pi * D_o ^ 2 / 4 * L
    
    Debug.Print "=== DISPLACEMENT VOLUME ==="
    Debug.Print "V_disp: " & CalculateDisplacementVolume & " m³"
End Function

' ==============================================
' READ CONSTRAINTS FROM INPUT SHEET
' ==============================================

Function ReadConstraintsFromInputSheet() As Collection
    Dim constraints As New Collection
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Sheets("Input_Parameters")
    
    With ws
        Dim lastRow As Long
        lastRow = .Cells(.Rows.count, 1).End(xlUp).row
        
        Dim i As Long
        For i = 2 To lastRow
            Dim paramName As String
            paramName = Trim(.Cells(i, 1).value)
            
            If paramName <> "" And paramName <> "Parameter" Then
                Dim minVal As Variant
                minVal = .Cells(i, 4).value  ' Column D
                Dim maxVal As Variant
                maxVal = .Cells(i, 5).value  ' Column E
                
                ' Only add if has valid numeric min or max
                If (IsNumeric(minVal) And minVal <> 0) Or (IsNumeric(maxVal) And maxVal <> 0) Then
                    Dim constraintDict As Object
                    Set constraintDict = CreateObject("Scripting.Dictionary")
                    
                    constraintDict.Add "Name", paramName
                    constraintDict.Add "Min", IIf(IsNumeric(minVal), CDbl(minVal), 0)
                    constraintDict.Add "Max", IIf(IsNumeric(maxVal), CDbl(maxVal), 0)
                    constraintDict.Add "Unit", .Cells(i, 3).value
                    
                    constraints.Add constraintDict
                    
                    Debug.Print "Constraint: " & paramName & " [" & _
                                IIf(IsNumeric(minVal), minVal, "none") & " - " & _
                                IIf(IsNumeric(maxVal), maxVal, "none") & "]"
                End If
            End If
        Next i
    End With
    
    Set ReadConstraintsFromInputSheet = constraints
End Function

' ==============================================
' GENERATE OUTPUT REPORT
' ==============================================

Sub GenerateOutputReport(ws As Worksheet, inputData As Collection, _
                        constData As Collection, results As Collection)
    
    On Error GoTo ErrorHandler
    
    With ws
        .Cells.Clear
        
        ' ==============================================
        ' HEADER
        ' ==============================================
        
        .Range("A1").value = "ARGO FLOAT DESIGN CALCULATION"
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A1:D1").Merge
        
        .Range("A2").value = "Calculated based on input parameters"
        .Range("A2").Font.Italic = True
        .Range("A2:D2").Merge
        
        ' ==============================================
        ' INPUT SUMMARY
        ' ==============================================
        
        .Range("A4").value = "INPUT PARAMETERS"
        .Range("A4").Font.Bold = True
        .Range("A4").Interior.Color = RGB(200, 230, 255)
        .Range("A4:C4").Merge
        
        .Range("A5:C5").value = Array("Parameter", "Value", "Unit")
        .Range("A5:C5").Font.Bold = True
        
        Dim row As Long
        row = 6
        
        ' Show key input parameters
        Dim inputsToShow As Variant
        inputsToShow = Array( _
            "Hull Length", "Hull Diameter", "Material", "Payload Mass", _
            "Target Depth", "Parking Depth", "Ascent Speed", "Descent Speed", _
            "Number of Cycles", "Cycle Period", "Surface Time" _
        )
        
        Dim i As Long
        For i = 0 To UBound(inputsToShow)
            Dim paramName As String
            paramName = inputsToShow(i)
            Dim keyName As String
            keyName = Replace(paramName, " ", "")
            
            .Cells(row, 1).value = paramName
            .Cells(row, 2).value = GetFromCollection(inputData, keyName)
            
            ' Get unit from Input_Parameters sheet
            Dim wsInput As Worksheet
            Set wsInput = ThisWorkbook.Sheets("Input_Parameters")
            Dim unitCell As Range
            Set unitCell = wsInput.Range("A:A").Find(paramName, LookIn:=xlValues)
            If Not unitCell Is Nothing Then
                .Cells(row, 3).value = wsInput.Cells(unitCell.row, 3).value
            End If
            
            row = row + 1
        Next i
        
        ' ==============================================
        ' DESIGN RESULTS
        ' ==============================================
        
        row = row + 2
        
        .Cells(row, 1).value = "DESIGN RESULTS"
        .Cells(row, 1).Font.Bold = True
        .Cells(row, 1).Interior.Color = RGB(230, 255, 230)
        .Range("A" & row & ":D" & row).Merge
        
        row = row + 1
        
        .Range("A" & row & ":D" & row).value = Array("Parameter", "Value", "Unit", "Notes")
        .Range("A" & row & ":D" & row).Font.Bold = True
        
        row = row + 1
        
        ' Add design results - FIXED: Use results("FinalHullThickness") which equals t_hull
        Dim designResults As Variant
        designResults = Array( _
            Array("Hull Thickness (t)", results("FinalHullThickness"), "m", "Calculated based on DNV rules"), _
            Array("Buoyancy Engine Volume", results("BuoyancyEngineVolume"), "m³", "+10% tolerance included"), _
            Array("Buoyancy Engine Volume", results("BuoyancyEngineVolume") * 1000000, "cm³", "Practical units"), _
            Array("Total Mass (excluding ballast)", results("TotalMass"), "kg", "Includes all subsystems"), _
            Array("Required Ballast Mass", results("BallastMass"), "kg", "For neutral buoyancy"), _
            Array("Buoyancy Reserve", results("BuoyancyReserve"), "%", "Positive = floats, Negative = sinks") _
        )
        
        For i = 0 To UBound(designResults)
            .Cells(row, 1).value = designResults(i)(0)
            .Cells(row, 2).value = designResults(i)(1)
            .Cells(row, 3).value = designResults(i)(2)
            .Cells(row, 4).value = designResults(i)(3)
            row = row + 1
        Next i
        
        ' ==============================================
        ' MASS BREAKDOWN
        ' ==============================================
        
        row = row + 2
        
        .Cells(row, 1).value = "MASS BREAKDOWN"
        .Cells(row, 1).Font.Bold = True
        .Cells(row, 1).Interior.Color = RGB(255, 240, 200)
        .Range("A" & row & ":D" & row).Merge
        
        row = row + 1
        
        .Range("A" & row & ":D" & row).value = Array("Component", "Mass", "Unit", "% of Total")
        .Range("A" & row & ":D" & row).Font.Bold = True
        
        row = row + 1
        
        Dim M_total As Double
        M_total = results("TotalMass")
        
        Dim components As Variant
        components = Array( _
            Array("Hull", results("HullMass"), "kg", Format(results("HullMass") / M_total * 100, "0.0") & "%"), _
            Array("Battery", results("BatteryMass"), "kg", Format(results("BatteryMass") / M_total * 100, "0.0") & "%"), _
            Array("Buoyancy Engine", results("BuoyancyEngineMass"), "kg", Format(results("BuoyancyEngineMass") / M_total * 100, "0.0") & "%"), _
            Array("Hydraulic Oil", results("OilMass"), "kg", Format(results("OilMass") / M_total * 100, "0.0") & "%"), _
            Array("Payload", GetFromCollection(inputData, "PayloadMass"), "kg", Format(GetFromCollection(inputData, "PayloadMass") / M_total * 100, "0.0") & "%"), _
            Array("Electronics", GetFromCollection(constData, "M_el"), "kg", Format(GetFromCollection(constData, "M_el") / M_total * 100, "0.0") & "%") _
        )
        
        For i = 0 To UBound(components)
            .Cells(row, 1).value = components(i)(0)
            .Cells(row, 2).value = components(i)(1)
            .Cells(row, 3).value = components(i)(2)
            .Cells(row, 4).value = components(i)(3)
            row = row + 1
        Next i
        
        ' ==============================================
        ' HYDROSTATIC SUMMARY
        ' ==============================================
        
        row = row + 2
        
        .Cells(row, 1).value = "HYDROSTATIC SUMMARY"
        .Cells(row, 1).Font.Bold = True
        .Cells(row, 1).Interior.Color = RGB(230, 230, 255)
        .Range("A" & row & ":C" & row).Merge
        
        row = row + 1
        
        .Range("A" & row & ":C" & row).value = Array("Parameter", "Value", "Unit")
        .Range("A" & row & ":C" & row).Font.Bold = True
        
        row = row + 1
        
        Dim hydroData As Variant
        hydroData = Array( _
            Array("Displacement Volume", results("DisplacementVolume"), "m³"), _
            Array("Displaced Water Mass", results("DisplacementVolume") * GetFromCollection(constData, "rho_sw"), "kg"), _
            Array("Max Operating Pressure", results("MaxPressure") / 1000000, "MPa") _
        )
        
        For i = 0 To UBound(hydroData)
            .Cells(row, 1).value = hydroData(i)(0)
            .Cells(row, 2).value = hydroData(i)(1)
            .Cells(row, 3).value = hydroData(i)(2)
            row = row + 1
        Next i
        
        ' ==============================================
        ' FEASIBILITY STATUS
        ' ==============================================
        
        row = row + 2
        
        .Cells(row, 1).value = "DESIGN STATUS"
        .Cells(row, 1).Font.Bold = True
        
        Dim isFeasible As Boolean
        isFeasible = results("IsFeasible")
        
        Dim feasibilityMsg As String
        feasibilityMsg = results("FeasibilityMessage")
        
        If isFeasible Then
            .Cells(row, 1).Interior.Color = RGB(200, 255, 200)
            .Cells(row, 2).value = "? FEASIBLE DESIGN"
            .Cells(row, 2).Font.Color = RGB(0, 128, 0)
        Else
            .Cells(row, 1).Interior.Color = RGB(255, 200, 200)
            .Cells(row, 2).value = "? DESIGN ISSUES - REVIEW CONSTRAINTS"
            .Cells(row, 2).Font.Color = RGB(255, 0, 0)
        End If
        
        .Range("A" & row & ":D" & row).Merge
        
        ' Show feasibility details
        If feasibilityMsg <> "" Then
            row = row + 1
            .Cells(row, 1).value = "Design Notes:"
            .Cells(row, 1).Font.Italic = True
            .Range("A" & row & ":D" & row).Merge
            
            row = row + 1
            .Cells(row, 1).value = feasibilityMsg
            .Cells(row, 1).Font.Size = 9
            .Range("A" & row & ":D" & row).Merge
            .Cells(row, 1).WrapText = True
        End If
        
        ' ==============================================
        ' FORMATTING
        ' ==============================================
        
        .Columns("A:D").AutoFit
        
        Dim lastRowReport As Long
        lastRowReport = .Cells(.Rows.count, 1).End(xlUp).row
        
        With .Range("A4:D" & lastRowReport)
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
        End With
        
        ' Format numeric cells
        For i = 6 To lastRowReport
            If IsNumeric(.Cells(i, 2).value) Then
                Dim cellValue As Double
                cellValue = CDbl(.Cells(i, 2).value)
                
                If Abs(cellValue) < 0.001 And cellValue <> 0 Then
                    .Cells(i, 2).NumberFormat = "0.00E+00"
                ElseIf cellValue < 10 Then
                    .Cells(i, 2).NumberFormat = "0.000"
                Else
                    .Cells(i, 2).NumberFormat = "0.0"
                End If
            End If
        Next i
        
        .Activate
        .Range("A5").Select
        ActiveWindow.FreezePanes = True
        
        Exit Sub
    End With
    
ErrorHandler:
    MsgBox "Error in GenerateOutputReport: " & Err.description & vbCrLf & _
           "Line: " & Erl, vbCritical
End Sub

' ==============================================
' SHOW RESULTS SUMMARY
' ==============================================

Sub ShowResultsSummary(results As Collection, elapsedTime As Double)
    Dim msg As String
    
    msg = "DESIGN CALCULATION COMPLETE" & vbCrLf & vbCrLf
    msg = msg & "Key Results:" & vbCrLf
    
    ' Use FinalHullThickness which equals t_hull
    msg = msg & "• Hull Thickness: " & Format(results("FinalHullThickness") * 1000, "0.0") & " mm" & vbCrLf
    msg = msg & "• Buoyancy Engine: " & Format(results("BuoyancyEngineVolume") * 1000000, "0") & " cm³" & vbCrLf
    msg = msg & "• Total Mass: " & Format(results("TotalMass"), "0.0") & " kg" & vbCrLf
    
    Dim M_ballast As Double
    M_ballast = results("BallastMass")
    
    If M_ballast < 0 Then
        msg = msg & "• Ballast: " & Format(M_ballast, "0.0") & " kg ? (NEGATIVE - WILL SINK!)" & vbCrLf
    ElseIf M_ballast = 0 Then
        msg = msg & "• Ballast: " & Format(M_ballast, "0.0") & " kg (neutral buoyancy)" & vbCrLf
    Else
        msg = msg & "• Ballast: " & Format(M_ballast, "0.0") & " kg required" & vbCrLf
    End If
    
    Dim buoyancy_reserve As Double
    buoyancy_reserve = results("BuoyancyReserve")
    
    If buoyancy_reserve < -5 Then
        msg = msg & "• Buoyancy Reserve: " & Format(buoyancy_reserve, "0.0") & "% ? (CRITICAL - will sink)" & vbCrLf
    ElseIf buoyancy_reserve < 0 Then
        msg = msg & "• Buoyancy Reserve: " & Format(buoyancy_reserve, "0.0") & "% (negative - will sink)" & vbCrLf
    ElseIf buoyancy_reserve < 5 Then
        msg = msg & "• Buoyancy Reserve: " & Format(buoyancy_reserve, "0.0") & "% (low margin)" & vbCrLf
    Else
        msg = msg & "• Buoyancy Reserve: " & Format(buoyancy_reserve, "0.0") & "%" & vbCrLf
    End If
    
    msg = msg & vbCrLf & "Feasibility: "
    
    If results("IsFeasible") Then
        msg = msg & "? FEASIBLE" & vbCrLf
    Else
        msg = msg & "? NOT FEASIBLE" & vbCrLf
    End If
    
    msg = msg & vbCrLf & "Calculation time: " & Format(elapsedTime, "0.00") & " seconds" & vbCrLf
    msg = msg & "See 'Design_Output' sheet for complete results"
    
    MsgBox msg, vbInformation, "Design Calculation Complete"
End Sub

' ==============================================
' MAIN FUNCTION TO RUN
' ==============================================

Sub RunDesign()
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Debug.Print String(50, "=")
    Debug.Print "STARTING DESIGN CALCULATION"
    Debug.Print String(50, "=")
    
    Call CalculateArgoFloatDesignCorrected
    
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    Exit Sub
    
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    MsgBox "Error in calculation: " & Err.description & vbCrLf & _
           "Error number: " & Err.Number, vbCritical, "Calculation Error"
End Sub

