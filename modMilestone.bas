Attribute VB_Name = "modMilestone"
Dim Session As Object

Sub ConnectToSAP()
    Dim SapGuiAuto, SAPApp, SAPConnection

    On Error Resume Next
    Set SapGuiAuto = GetObject("SAPGUI")
    On Error GoTo 0

    If SapGuiAuto Is Nothing Then
        MsgBox "SAP GUI is not running or scripting is not enabled.", vbCritical
        Exit Sub
    End If

    Set SAPApp = SapGuiAuto.GetScriptingEngine
    Set SAPConnection = SAPApp.Children(0)
    Set Session = SAPConnection.Children(0)

    Session.findById("wnd[0]").maximize
End Sub

Sub ListMilestones()

    ' Common path prefixes (reduce repetition in findById)
    Dim wnd0, treeShell, openBtn
    Dim wbsBase, milestoneBase, viewBase

    Call ConnectToSAP
    If Session Is Nothing Then Exit Sub

    Set projectsSheet = ThisWorkbook.Sheets("Projects")
    Set milestonesList = ThisWorkbook.Sheets("Milestone List")

    ' Define reusable path prefixes
    wnd0 = "wnd[0]"
    treeShell = "wnd[0]/shellcont/shellcont/shell"
    openBtn = "shellcont[0]/shell/shellcont[0]/shell"
    wbsBase = "wnd[0]/usr/subDETAIL_AREA:SAPLCNPB_M:1010/subIDENTIFICATION:SAPLCJWB:3991/"
    milestoneBase = "wnd[0]/usr/subDETAIL_AREA:SAPLCNPB_M:1020/subIDENTIFICATION:SAPLCJWB:3992/"
    viewBase = "wnd[0]/usr/subDETAIL_AREA:SAPLCNPB_M:1020/ssubVIEW_AREA:SAPLCJWB:3801/"

    ' Open Project Builder
    Session.findById(wnd0 & "/tbar[0]/okcd").Text = "/nCJ20N"
    Session.findById(wnd0).sendVKey 0

    lastRow = projectsSheet.Cells(projectsSheet.Rows.Count, "A").End(xlUp).Row
    milestonesList.Range("A2:X100000").ClearContents
    k = 2

    For i = 2 To lastRow
        projectCode = Trim(projectsSheet.Cells(i, 1).Value)
        If projectCode = "" Then GoTo NextProject

        ' Open project
        Set sapMenu = Session.findById(treeShell)
        sapMenu.findById(openBtn).pressButton "OPEN"

        Set projectField = Session.findById("wnd[1]/usr/ctxtCNPB_W_ADD_OBJ_DYN-PRPS_EXT")
        projectField.Text = projectCode
        Session.findById("wnd[1]").sendVKey 0

        ' Navigate tree until milestones
        Set tree = sapMenu.findById("shellcont[0]/shell/shellcont[1]/shell")
        milestoneFound = False
        ywbsFound = False
        j = 1

        Do While Not milestoneFound
            nodeId = Format(j, "000000")
            tree.selectedNode = nodeId

            ' Check WBS
            Set milestoneNameObj = Session.findById(wbsBase & "ctxtPRPS-POSID", False)

            If Not milestoneNameObj Is Nothing Then
                If Left(milestoneNameObj.Text, 12) = projectCode Then
                    If Not ywbsFound Then tree.expandNode nodeId

                    Set wbsNameObj = Session.findById(wbsBase & "txtPRPS-POST1", False)

                    If Not wbsNameObj Is Nothing Then
                        If InStr(1, milestoneNameObj.Text, "Y") > 0 And _
                           InStr(1, wbsNameObj.Text, "Billing", vbTextCompare) > 0 Then
                            tree.expandNode nodeId
                            ywbsFound = True
                        End If
                    End If
                End If
            End If

            ' Close unexpected popup
            Set closeWindow = Session.findById("wnd[1]", False)
            If Not closeWindow Is Nothing Then closeWindow.Close

            ' Check if on milestone
            Set milestoneNameObj = Session.findById(milestoneBase & "lblMLST-MLST_ZAEHL", False)

            If Not milestoneNameObj Is Nothing Then
                If Len(Trim(milestoneNameObj.Text)) > 0 Then
                    milestoneFound = True
                End If
            End If

            j = j + 1
            If j > 500 Then Exit Do   ' safety
        Loop

        ' Extract milestones
        Do
            Set milestoneNameObj = Session.findById(milestoneBase & "lblMLST-MLST_ZAEHL", False)
            If milestoneNameObj Is Nothing Then Exit Do

            On Error Resume Next
            milestoneName = Session.findById(milestoneBase & "txtMLTX-KTEXT").Text
            milestoneNumber = Session.findById(milestoneBase & "txtMLST-MLST_ZAEHL").Text
            milestoneDate = Session.findById(viewBase & "ctxtMLST-EDATU").Text
            milestoneCreator = Session.findById(viewBase & "txtMLST-USERH").Text
            On Error GoTo 0

            If milestoneName <> "" Or milestoneNumber <> "" Then
                milestonesList.Cells(k, 1).Value = projectCode
                milestonesList.Cells(k, 2).Value = milestoneDate
                milestonesList.Cells(k, 3).Value = milestoneNumber
                milestonesList.Cells(k, 4).Value = milestoneName
                milestonesList.Cells(k, 5).Value = milestoneCreator
                k = k + 1
            End If

            ' Next node
            j = j + 1
            nodeId = Format(j - 1, "000000")

            On Error Resume Next
            tree.selectedNode = nodeId
            If Err.Number <> 0 Then
                Err.Clear
                Exit Do
            End If
            On Error GoTo 0
        Loop

NextProject:
        On Error Resume Next
        Session.findById(wnd0 & "/tbar[0]/btn[3]").press
        On Error GoTo 0
    Next i

    MsgBox "Milestone extraction finished. " & (k - 2) & " records written.", vbInformation
End Sub

