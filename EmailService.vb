Sub emailAprovação()

Dim resposta As VbMsgBoxResult
Dim Email, fornecedores, aprovadores, aprovadoresAdm, aprovacaoAdm, st, stHome, wb, WordEditor, fso, ts As Object
Dim linhasHTML, linhaHTML, tabelaHTML, textoPadrao, textoPadrao2, assunto, assinatura, aprovadorestxt, aprovadoresAdmTxt As String
Dim nRows, qtdAprovadores As Integer
Dim tabela As Range

Set wb = ThisWorkbook()
Set st = wb.Worksheets("Solicitar Aprovação")
Set stHome = wb.Worksheets("Home")
Set fornecedores = CreateObject("Scripting.Dictionary")

st.Activate
nRows = st.Cells(1, 1).End(xlDown).Row

nomeColaborador = stHome.Range("B2") '"João Rodrigues"
cargoColaborador = stHome.Range("B3") '"Assistente Administrativo"
logradouro = stHome.Range("B4") '"Rod LMG 800, KM01, s/n"
bairro = stHome.Range("B5") '"Distrito Industrial Genesco"
cidade = stHome.Range("B6") '"Lagoa Santa"
estado = stHome.Range("B7") '"MG"
emailColaborador = stHome.Range("B8") '"joao.rodrigues@global.komatsu"
caminhoImgAssinatura = Environ$("APPDATA") & "\Microsoft\Signatures\" & stHome.Range("B9") & "\image001.png" '"Assinatura João (joao.rodrigues@global.komatsu)_arquivos

assinatura = _
    "Desde já, agradeço!" & _
    "<br><br>" & _
    "Atenciosamente," & _
    "<br><br>" & _
    nomeColaborador & " – " & cargoColaborador & _
    "<br>" & _
    "Komatsu Brasil International" & _
    "<br>" & _
    logradouro & ", " & bairro & _
    "<br>" & _
    cidade & " / " & estado & " / Brasil" & _
    "<br>" & _
    "Email: " & emailColaborador & _
    "<br>" & _
    "www.komatsu.com.br" & _
    "<br>" & _
    "<img width='400' src= '" & caminhoImgAssinatura & "'>"

For i = 2 To nRows
    cel = st.Cells(i, 6).Value
    If Not IsEmpty(cel) And Not fornecedores.Exists(cel) Then
        fornecedores.Add (cel), Nothing
    End If
Next

For Each fornecedor In fornecedores.keys

    linhasHTML = ""
    For i = 2 To nRows
        If Not st.Cells(i, 6).Value = fornecedor Or st.Cells(i, 8).Value = "ADM" Then GoTo pular_linha
        linhaHTML = "<tr><td>" & st.Cells(i, 1).Value & "</td><td>" & st.Cells(i, 2).Value & "</td><td>" & st.Cells(i, 3).Value & "</td><td>" & st.Cells(i, 4).Value & "</td><td>" & st.Cells(i, 5).Value & "</td><td>" & st.Cells(i, 6).Value & "</td><td>" & st.Cells(i, 10).Value & "</td></tr>"
        linhasHTML = linhasHTML & linhaHTML
pular_linha:
    Next
    
    If linhasHTML = "" Then GoTo proximoFornecedor
    
    Set aprovadores = CreateObject("Scripting.Dictionary")
    For i = 2 To nRows
        cel = st.Cells(i, 9).Value
        If Not IsEmpty(cel) And Not aprovadores.Exists(cel) And st.Cells(i, 6).Value = fornecedor And Not st.Cells(i, 8).Value = "ADM" Then
            aprovadores.Add (cel), Nothing
        End If
    Next
    
    aprovadorestxt = ""
    For Each aprovador In aprovadores.keys
        aprovadorestxt = aprovadorestxt & aprovador & ";"
    Next aprovador
    
    qtdAprovadores = aprovadores.Count
    
    If qtdAprovadores = 1 Then
        For i = 2 To nRows
            If st.Cells(i, 6).Value = fornecedor Then
                aprovador = st.Cells(i, 4).Value
                Exit For
            End If
        Next
        saudacao = "Prezado(a) " & aprovador & ",<br>"
    Else
        saudacao = "Prezados(as) Gestores(as),<br>"
    End If
    
    textoPadrao = _
        saudacao & _
        "<br>" & _
        "Solicito aprovação para o pagamento registrado conforme os detalhes abaixo. As informações completas estão disponíveis no sistema, e o pagamento será efetivado somente após autorização para prosseguir.<br>" & _
        "<br>" & _
        "Peço, por gentileza, que a aprovação seja realizada até " & Date + 1 & ", para garantir o cumprimento dos prazos acordados.<br>" & _
        "<br>"
        
    textoPadrao2 = _
        saudacao & _
        "<br>" & _
        "Solicito aprovação para o pagamento registrado conforme os detalhes abaixo. As informações completas estão disponíveis no sistema, e o pagamento será efetivado somente após autorização para prosseguir.<br>" & _
        "<br>" & _
        "<strong>Importante:</strong><font color='red'> A não aprovação dentro do prazo pode comprometer a execução dos processos internos, impactar o fechamento fiscal e resultar no bloqueio dos serviços, além de gerar a cobrança de juros e multas.</font><br>" & _
        "<br>"
    
    tabelaHTML = _
        "<table border='1' width='100%' cellpadding='5' cellspacing='0' bordercolor='black' style='border-collapse: collapse'>" & _
        "<tr bgcolor='#002060'>" & _
        "<th><font color='white'>REQ</font></th>" & _
        "<th><font color='white'>Linha</font></th>" & _
        "<th><font color='white'>Nível</font></th>" & _
        "<th><font color='white'>Aprovador</font></th>" & _
        "<th><font color='white'>Texto Breve</font></th>" & _
        "<th><font color='white'>Fornecedor</font></th>" & _
        "<th><font color='white'>Vencimento</font></th>" & _
        "</tr>" & _
        linhasHTML & _
        "</table>" & "<br>"
        
    resposta = MsgBox("Esse é o primeiro e-mail para essa aprovação? " & fornecedor, vbYesNo + vbQuestion, "Escolha uma opção")
    
    If resposta = vbYes Then
        assunto = "Solicitação de Aprovação - " & fornecedor
    Else
        assunto = "Pendência de Aprovação – " & fornecedor
        textoPadrao = textoPadrao2
    End If
            
    Set OutlookApp = CreateObject("Outlook.Application")
    Set Email = OutlookApp.CreateItem(0)
    Email.Display
    Email.To = aprovadorestxt
    Email.CC = "juliana.florencio@global.komatsu; priscilla.roth@global.komatsu; simone.rodrigues@global.komatsu"
    Email.Subject = assunto
    Email.HTMLBody = textoPadrao & tabelaHTML & assinatura
    
proximoFornecedor:
Next fornecedor

'E-mail ADM
Set aprovacaoAdm = CreateObject("Scripting.Dictionary")
For i = 2 To nRows
    cel = st.Cells(i, 8).Value 'Centro de Custo
    If Not IsEmpty(cel) And Not aprovacaoAdm.Exists(cel) Then
        aprovacaoAdm.Add (cel), Nothing
    End If
Next

If aprovacaoAdm.Exists("ADM") Then
    assunto = "Solicitação de Aprovação - Pagamentos ADM"
        
    Set aprovadoresAdm = CreateObject("Scripting.Dictionary")
    For i = 2 To nRows
        cel = st.Cells(i, 9).Value 'E-mail
        If Not IsEmpty(cel) And Not aprovadoresAdm.Exists(cel) And st.Cells(i, 8).Value = "ADM" Then
            aprovadoresAdm.Add (cel), Nothing
        End If
    Next
    
    aprovadoresAdmTxt = ""
    For Each aprovadorAdm In aprovadoresAdm.keys
        aprovadoresAdmTxt = aprovadoresAdmTxt & aprovadorAdm & ";"
    Next aprovadorAdm
    
    qtdAprovadoresAdm = aprovadoresAdm.Count
    
    If qtdAprovadoresAdm = 1 Then
        For i = 2 To nRows
            If st.Cells(i, 6).Value = fornecedor Then
                aprovador = st.Cells(i, 4).Value
                Exit For
            End If
        Next
        saudacao = "Prezado(a) " & aprovador & ",<br>"
    Else
        saudacao = "Prezados(as) Gestores(as),<br>"
    End If
    
    textoPadrao = _
        saudacao & _
        "<br>" & _
        "Solicito aprovação para o pagamento registrado conforme os detalhes abaixo. As informações completas estão disponíveis no sistema, e o pagamento será efetivado somente após autorização para prosseguir.<br>" & _
        "<br>" & _
        "Peço, por gentileza, que a aprovação seja realizada até " & Date + 1 & ", para garantir o cumprimento dos prazos acordados.<br>" & _
        "<br>"
    
    linhasHTML = ""
    For i = 2 To nRows
        If Not st.Cells(i, 8).Value = "ADM" Then GoTo pular_linha_ADM
        linhaHTML = "<tr><td>" & st.Cells(i, 1).Value & "</td><td>" & st.Cells(i, 2).Value & "</td><td>" & st.Cells(i, 3).Value & "</td><td>" & st.Cells(i, 4).Value & "</td><td>" & st.Cells(i, 5).Value & "</td><td>" & st.Cells(i, 6).Value & "</td></tr>"
        linhasHTML = linhasHTML & linhaHTML
pular_linha_ADM:
    Next
        
    tabelaHTML = _
        "<table border='1' width='100%' cellpadding='5' cellspacing='0' bordercolor='black' style='border-collapse: collapse'>" & _
        "<tr bgcolor='#002060'>" & _
        "<th><font color='white'>REQ</font></th>" & _
        "<th><font color='white'>Linha</font></th>" & _
        "<th><font color='white'>Nível</font></th>" & _
        "<th><font color='white'>Aprovador</font></th>" & _
        "<th><font color='white'>Texto Breve</font></th>" & _
        "<th><font color='white'>Fornecedor</font></th>" & _
        "</tr>" & _
        linhasHTML & _
        "</table>" & "<br>"
    
    Set OutlookApp = CreateObject("Outlook.Application")
    Set Email = OutlookApp.CreateItem(0)
        
    Email.Display
    Email.To = aprovadoresAdmTxt
    Email.CC = "juliana.florencio@global.komatsu"
    Email.Subject = assunto
    Email.HTMLBody = textoPadrao & tabelaHTML & assinatura
End If

End Sub

