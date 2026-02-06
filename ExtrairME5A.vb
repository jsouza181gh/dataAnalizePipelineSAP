Sub atualizar()

Dim SapGui, Applic, connection, session, WSHShell
Dim caminho, arquivo As String
Dim fso, wb As Object
Dim mRows As Integer

Set wb = ThisWorkbook()
Set st = wb.Sheets("Home")
Set WSHShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
caminho = "C:\Users\Public\Downloads\"
arquivo = "Relatório Pagamentos - ME5A.xlsx"

'Verifica se já há arquivo com mesmo nome
If fso.FileExists(caminho & arquivo) Then
        fso.DeleteFile caminho & arquivo, True
End If

On Error GoTo sapFechado
sapAberto:
Set session = connectionSAP()
On Error GoTo 0

'Maximiza tela do SAP
session.findById("wnd[0]").maximize

'Entrar na transção
session.findById("wnd[0]/tbar[0]/okcd").Text = "ME5A" 'Nome da transação
session.findById("wnd[0]").sendVKey 0

'Abrir relatório
session.findById("wnd[0]").sendVKey 16 'Botão de seleções dinâmicas
session.findById("wnd[0]/usr/ssub%_SUBSCREEN_%_SUB%_CONTAINER:SAPLSSEL:2001/ssubSUBSCREEN_CONTAINER2:SAPLSSEL:2000/ssubSUBSCREEN_CONTAINER:SAPLSSEL:1106/btn%_%%DYN002_%_APP_%-VALU_PUSH").press 'Botão de seleções multiplas

nRows = st.Cells(1, 4).End(xlDown).Row
For i = 2 To nRows
    session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/txtRSCSEL_255-SLOW_I[1," & i - 2 & "]").Text = st.Cells(i, 4).Value 'Criado por
Next

session.findById("wnd[1]").sendVKey 8
session.findById("wnd[0]").sendVKey 8

'Extrair relatório
session.findById("wnd[0]").sendVKey 43 'Extrair em xlsx
session.findById("wnd[1]").sendVKey 0
session.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = arquivo 'Nome do arquivo
session.findById("wnd[1]").sendVKey 4
session.findById("wnd[2]/usr/ctxtDY_PATH").Text = caminho 'Caminho do arquivo
session.findById("wnd[1]").sendVKey 0
session.findById("wnd[1]").sendVKey 0

'Voltar para página inicial
session.findById("wnd[0]/tbar[0]/btn[3]").press
session.findById("wnd[0]/tbar[0]/btn[3]").press

'Atualizar Planilha
Call FBL1N

Exit Sub

sapFechado:
    Err.Clear
    On Error GoTo 0
    
    Call OpenSAP
    
    Resume sapAberto

End Sub

