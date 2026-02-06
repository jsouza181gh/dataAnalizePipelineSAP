Sub FBL1N()
    Dim rngFornecedores, rngDistinctVendors As Range
    Dim session, stBase, stHome As Object
    Dim primeiroDia, ultimoDia As Date
    Dim primeiroDiaStr, ultimoDiaStr As String

    Set wb = ThisWorkbook()
    Set stBase = wb.Worksheets("Lançamento")
    Set stHome = wb.Worksheets("Home")
    Set stFBL1N = wb.Worksheets("FBL1N")
    Set ME5A = stBase.ListObjects("Lancamento")
    Set rngVendors = ME5A.ListColumns("Cód. Forn.").DataBodyRange
    Set distinctVendors = CreateObject("Scripting.Dictionary")
    
    primeiroDia = stHome.Range("F2").Value 'DateSerial(Year(Date), Month(Date), 1)
    ultimoDia = Date
    primeiroDiaStr = Format(primeiroDia, "dd.MM.yyyy")
    ultimoDiaStr = Format(ultimoDia, "dd.MM.yyyy")
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    caminho = "C:\Users\Public\Downloads\"
    arquivo = "Relatório Pagamentos - FBL1N.xlsx"

    If fso.FileExists(caminho & arquivo) Then
            fso.DeleteFile caminho & arquivo, True
    End If
    
    On Error GoTo sapFechado
sapAberto:
    Set session = connectionSAP()
    On Error GoTo 0
    
    session.findById("wnd[0]/tbar[0]/okcd").Text = "FBL1N"
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]/usr/ctxtKD_BUKRS-LOW").Text = "BRK1"
    
    For Each vendor In rngVendors
        If Not distinctVendors.Exists(CStr(vendor)) Then
            distinctVendors.Add CStr(vendor), 1
        End If
    Next vendor
    vendorKeys = distinctVendors.keys
    
    For idxVendor = LBound(vendorKeys) + 1 To UBound(vendorKeys) + 1
        stFBL1N.Cells(idxVendor, 50).Value = vendorKeys(idxVendor - 1)
    Next idxVendor
    
    Set rngDistinctVendors = stFBL1N.Range("AX1:AX" & UBound(vendorKeys) + 1)
    rngDistinctVendors.Copy
    
    session.findById("wnd[0]/usr/ctxtKD_LIFNR-LOW").Text = ""
    session.findById("wnd[0]/usr/btn%_KD_LIFNR_%_APP_%-VALU_PUSH").press
    session.findById("wnd[1]/tbar[0]/btn[24]").press
    session.findById("wnd[1]").sendVKey 8
    rngDistinctVendors.Clear

    session.findById("wnd[0]/usr/ctxtSO_BUDAT-LOW").Text = primeiroDiaStr
    session.findById("wnd[0]/usr/ctxtSO_BUDAT-HIGH").Text = ultimoDiaStr
    
    session.findById("wnd[0]/usr/radX_AISEL").Select
    session.findById("wnd[0]").sendVKey 8
    
    session.findById("wnd[0]").sendVKey 16
    session.findById("wnd[1]/tbar[0]/btn[0]").press
    session.findById("wnd[1]/usr/ctxtDY_PATH").Text = "C:\Users\Public\Downloads\"
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = "Relatório Pagamentos - FBL1N.xlsx"
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 29
    session.findById("wnd[1]").sendVKey 0
    
    session.findById("wnd[0]").sendVKey 3
    session.findById("wnd[0]").sendVKey 3
    
    session.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").unselectAll
    
    wb.RefreshAll
    
    Exit Sub
    
sapFechado:
    Err.Clear
    On Error GoTo 0
    
    Call OpenSAP
    
    Resume sapAberto

End Sub