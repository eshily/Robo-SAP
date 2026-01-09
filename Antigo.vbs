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

Dim objExcel, objSheet, i
Set objExcel = GetObject(, "Excel.Application")
Set objSheet = objExcel.ActiveWorkbook.ActiveSheet

For i = 2 To objSheet.UsedRange.Rows.Count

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
    
' Seleciona a linha antes de escrever o motivo
    session.findById("wnd[0]/usr/tblSAPLSTXXEDITAREA").getAbsoluteRow(2).selected = True
    session.findById("wnd[0]/usr/tblSAPLSTXXEDITAREA/txtRSTXT-TXLINE[2,1]").text = MOTIVO

    'session.findById("wnd[0]/usr/tblSAPLSTXXEDITAREA/txtRSTXT-TXLINE[2,1]").text = MOTIVO
    session.findById("wnd[0]/tbar[0]/btn[3]").press
    session.findById("wnd[1]/tbar[0]/btn[6]").press
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER").getAbsoluteRow(POSICAO).selected = True
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER/txtVIQMSM-QSMNUM[0," & POSICAO & "]").setFocus
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/tblSAPLIQS0MASSNAHMEN_VIEWER/txtVIQMSM-QSMNUM[0," & POSICAO & "]").caretPosition = 0
    session.findById("wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB11/ssubSUB_GROUP_10:SAPLIQS0:7120/btnFC_ERLEDIGT").press
    session.findById("wnd[0]/tbar[0]/btn[11]").press

Next
