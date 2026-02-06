Sub MIRO()
    Dim oc, rngOC, rngLinhasOC As Range
    Dim session, stBase As Object
    Dim numberMIRO As LongLong
    Dim lineOC, linesDates As Long
    Dim idMiro As String
    
    Set wb = ThisWorkbook()
    Set stBase = wb.Worksheets("Lançamento")
    Set stFBL1N = wb.Worksheets("FBL1N")
    Set ME5A = stBase.ListObjects("Lancamento")
    Set dateTable = stFBL1N.ListObjects("tableMIRO")
    
    Set rngOC = ME5A.ListColumns("OC").DataBodyRange
    Set rngDates = dateTable.ListColumns("MIRO").DataBodyRange
    
    linesME5A = rngOC.Rows.Count
    
    If Not rngDates Is Nothing Then
        linesDates = rngDates.Rows.Count
    Else
        linesDates = 0
        stFBL1N.Range("L2").Value = "."
        stFBL1N.Range("L2").Value = ""
        Set rngDates = dateTable.ListColumns("MIRO").DataBodyRange
    End If
    
    newLineMiro = linesDates + 1
    
    On Error GoTo sapFechado
sapAberto:
    Set session = connectionSAP()
    On Error GoTo 0
        
    session.findById("wnd[0]/tbar[0]/okcd").Text = "ME23N"
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]").sendVKey 29
    session.findById("wnd[0]").sendVKey 28
    
    On Error Resume Next
        session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0019/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT14").Select
        session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0015/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT14").Select
    On Error GoTo 0
    
    For idxME5A = 1 To linesME5A
        oc = rngOC.Cells(idxME5A, 1)
        lineOC = rngOC.Cells(idxME5A, 2) / 10 - 1
        idMiro = rngOC.Cells(idxME5A, 9) & "-" & rngOC.Cells(idxME5A, 10)
        valorMiro = rngOC.Cells(idxME5A, 13)
        
        If Not valorMiro = "" Then GoTo proximo
        
        session.findById("wnd[0]").sendVKey 17
        session.findById("wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-EBELN").Text = oc
        session.findById("wnd[1]").sendVKey 0
        
        For i = 1 To lineOC
            session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0019/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB1:SAPLMEGUI:6000/btn%#AUTOTEXT002").press
        Next
        
        On Error Resume Next
        Set gridMIRO = session.findById("wnd[0]/usr/subSUB0:SAPLMEGUI:0019/subSUB3:SAPLMEVIEWS:1100/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1301/subSUB2:SAPLMEGUI:1303/tabsITEM_DETAIL/tabpTABIDT14/ssubTABSTRIPCONTROL1SUB:SAPLMEGUI:1316/ssubPO_HISTORY:SAPLMMHIPO:0100/cntlMEALV_GRID_CONTROL_MMHIPO/shellcont/shell")
        lenGridMIRO = gridMIRO.RowCount
        
        If gridMIRO Then
            For idxGridMIRO = 0 To lenGridMIRO
                typeMIRO = gridMIRO.GetCellValue(idxGridMIRO, "BEWTK")
                If typeMIRO = "RE-L" Then
                    amountMIRO = CDbl(gridMIRO.GetCellValue(idxGridMIRO, "DMBTR"))
                    numberMIRO = gridMIRO.GetCellValue(idxGridMIRO, "BELNR")
                    
                    If amountMIRO > 0 Then
                        rngDates.Cells(newLineMiro, 1).Value = numberMIRO
                    Else
                        rngDates.Cells(newLineMiro, 1).Value = "Estornada: " & numberMIRO
                    End If
                    
                    rngDates.Cells(newLineMiro, 0).Value = idMiro
                    newLineMiro = newLineMiro + 1
                    gridMIRO = Null
                    Exit For
                End If
            Next idxGridMIRO
        End If
proximo:
    Next idxME5A
    session.findById("wnd[0]").sendVKey 3
    session.findById("wnd[0]").sendVKey 3
    
    MsgBox "Finalizado com sucesso!"
    
Exit Sub

sapFechado:
    Err.Clear
    On Error GoTo 0
    
    Call OpenSAP
    
    Resume sapAberto
    
End Sub