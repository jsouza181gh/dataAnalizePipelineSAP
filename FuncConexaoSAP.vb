Function connectionSAP()
    If Not IsObject(app) Then
           Set SapGuiAuto = GetObject("SAPGUI")
           Set app = SapGuiAuto.GetScriptingEngine
        End If
        If Not IsObject(connection) Then
           Set connection = app.Children(0)
        End If
        If Not IsObject(session) Then
           Set session = connection.Children(0)
        End If
        If IsObject(WScript) Then
           WScript.ConnectObject session, "on"
           WScript.ConnectObject app, "on"
        End If
        session.findById("wnd[0]").maximize
        
        On Error Resume Next
            For i = 0 To 5
                session.findById("wnd[0]").sendVKey 3
            Next
        On Error GoTo 0
        
        Set connectionSAP = session
End Function
