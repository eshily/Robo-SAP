Sub Sleep(ms)
    Dim t
    t = Timer
    Do While Timer < t + (ms / 1000)
            ' Aguarda sem WScript
    Loop
End Sub



If Not IsObject(application) Then
    Set SapGuiAuto  = GetObject("SAPGUI")
    Set application = SapGuiAuto.GetScriptingEngine
End If
If Not IsObject(connection) Then
    Set connection = application.Children(0)
End If
If Not IsObject(session) Then
    Set session    = connection.Children(0)
End If
If IsObject(WScript) Then
    WScript.ConnectObject session,     "on"
    WScript.ConnectObject application, "on"
End If
 
Dim objExcel, objSheet, i, lastRow
Set objExcel = GetObject(, "Excel.Application")
Set objSheet = objExcel.ActiveWorkbook.ActiveSheet
 
' Encontrar a última linha preenchida na coluna A
lastRow = objSheet.Cells(objSheet.Rows.Count, 1).End(-4162).Row ' -4162 = xlUp
 
For i = 2 To lastRow

    
  
    session.findById("wnd[0]/tbar[0]/btn[15]").press ' Botão Voltar

    
    Do While session.Busy
        Sleep 500
    Loop

    ' Agora você pode iniciar a transação novamente (ex.: QM02)
    session.StartTransaction "IW52"
 
    NOTA    = Trim(CStr(objSheet.Cells(i, 1).Value))
    DATA    = Trim(CStr(objSheet.Cells(i, 2).Value))
    HORA    = Trim(CStr(objSheet.Cells(i, 3).Value))
    MOTIVO  = Trim(CStr(objSheet.Cells(i, 4).Value))
    POSICAO = CLng(objSheet.Cells(i, 5).Value) - 1 ' Ajuste para índice zero-based
 
    session.findById("wnd[0]").maximize
    session.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").doubleClickNode "F00004"
    session.findById("wnd[0]/usr/ctxtRIWO00-QMNUM").text = NOTA
    session.findById("wnd[0]/usr/ctxtRIWO00-QMNUM").caretPosition = Len(NOTA)
    session.findById("wnd[0]").sendVKey 0
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11").select
    
    ' Espera até que o SAP esteja pronto



    

    session.findById("wnd[0]").sendVKey 2
    session.findById("wnd[1]").sendVKey 4
    session.findById("wnd[2]/usr/cntlTREE_CONTROL_AREA/shellcont/shell").selectItem "          5","3"
    session.findById("wnd[2]/usr/cntlTREE_CONTROL_AREA/shellcont/shell").ensureVisibleHorizontalItem "          5","3"
    session.findById("wnd[2]/usr/cntlTREE_CONTROL_AREA/shellcont/shell").doubleClickItem "          5","3"
    session.findById("wnd[1]/usr/ctxtVIQMSM-ERLDAT").text = DATA
    session.findById("wnd[1]/usr/ctxtVIQMSM-ERLZEIT").text = HORA
    session.findById("wnd[1]/usr/ctxtVIQMSM-ERLZEIT").setFocus
    session.findById("wnd[1]/usr/ctxtVIQMSM-ERLZEIT").caretPosition = Len(HORA)
    session.findById("wnd[1]/usr/btnQMICON-LTMASS").press
 
    session.findById("wnd[0]/usr/tblSAPLSTXXEDITAREA/txtRSTXT-TXLINE[2,1]").text = MOTIVO
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[1]/tbar[0]/btn[6]").press
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER").getAbsoluteRow(POSICAO).selected = True
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER/txtVIQMSM-QSMNUM[0," & POSICAO & "]").setFocus
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER/txtVIQMSM-QSMNUM[0," & POSICAO & "]").caretPosition = 0
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/btnFC_ERLEDIGT").press
    session.findById("wnd[0]/tbar[0]/btn[11]").press
 
Next