Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Module NursingCarePlanReports
    Public oWord As Object
    Public NCP_Connection As New OdbcConnection(strconn)
    Public da_SysInfo As New OdbcDataAdapter
    Public ds_SysInfo As New DataSet
    Public SysInfo_Cmd As OdbcCommand
    Public da_CliCnt As New OdbcDataAdapter
    Public ds_CliCnt As New DataSet
    Public CliCnt_Cmd As OdbcCommand
    Public da_CliKey As New OdbcDataAdapter
    Public ds_CliKey As New DataSet
    Public CliKey_Cmd As OdbcCommand
    Public da_CarePlan As New OdbcDataAdapter
    Public ds_CarePlan As New DataSet
    Public CarePlan_Cmd As OdbcCommand
    Public da_Conditions As New OdbcDataAdapter
    Public ds_Conditions As New DataSet
    Public Conditions_Cmd As OdbcCommand
    Public da_Disease As New OdbcDataAdapter
    Public ds_Disease As New DataSet
    Public Disease_Cmd As OdbcCommand
    Public da_PlanningItems As New OdbcDataAdapter
    Public ds_PlanningItems As New DataSet
    Public PlanningItems_Cmd As OdbcCommand
    Public da_Interventions As New OdbcDataAdapter
    Public ds_Interventions As New DataSet
    Public Interventions_Cmd As OdbcCommand
    Public da_TObj As New OdbcDataAdapter
    Public ds_TObj As New DataSet
    Public TObj_Cmd As OdbcCommand

    Public Sub CliNcpRpt()
        Dim aq, bq As String
        Dim FoundCP As Boolean
        Try
            NCP_Connection.Open()
            SysInfo_Cmd = NCP_Connection.CreateCommand
            CliCnt_Cmd = NCP_Connection.CreateCommand
            CliKey_Cmd = NCP_Connection.CreateCommand
            CarePlan_Cmd = NCP_Connection.CreateCommand
            Conditions_Cmd = NCP_Connection.CreateCommand
            Disease_Cmd = NCP_Connection.CreateCommand
            PlanningItems_Cmd = NCP_Connection.CreateCommand
            Interventions_Cmd = NCP_Connection.CreateCommand
            TObj_Cmd = NCP_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for the Nursing Care Plan report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim sq As String = "select agencyname from sysinfo"
        sq = sq.ToUpper
        Try
            SysInfo_Cmd.CommandText = sq
            da_SysInfo.SelectCommand = SysInfo_Cmd
            da_SysInfo.Fill(ds_SysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ReportForm.clientkey > 0 Then
            LoopLimit = 0
        Else
            If ReportForm.check9.Checked Then
                aq = "select count(client_key) as clicount from clients"
            Else
                aq = "select count(client_key) as clicount from clients where is_current = 1"
            End If
            aq = aq.ToUpper
            Try
                CliCnt_Cmd.CommandText = aq
                da_CliCnt.SelectCommand = CliCnt_Cmd
                da_CliCnt.Fill(ds_CliCnt, "CliCnt")
            Catch ex As Exception
                MsgBox("Error executing:  " + aq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            LoopLimit = ds_CliCnt.Tables(0).Rows(0)(0) - 1 'oClicnt.fields("clicount").value
            ds_CliCnt.Clear()
            ds_CliCnt.Dispose()
            da_CliCnt.Dispose()
        End If
        If ReportForm.check9.value Then
            bq = "select client_key from clients order by client_key"
        Else
            bq = "select client_key from clients where is_current = 1 order by client_key"
        End If
        bq = bq.ToUpper
        Try
            CliKey_Cmd.CommandText = bq
            da_CliKey.SelectCommand = CliKey_Cmd
            da_CliKey.Fill(ds_CliKey, "CliKey")
        Catch ex As Exception
            MsgBox("Error executing:  " + bq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '** Determine if there are any care plans to report on
        FoundCP = False
        Dim I As Integer
        For I = 1 To LoopLimit
            If ReportForm.clientkey < 0 Then
                CliKey = ds_CliKey.Tables(0).Rows(I)(0) 'oCliKey.fields("client_key").value
                '                oCliKey.movenext()
            Else
                CliKey = ReportForm.clientkey
            End If
            GetCarePlan()
            If ds_CarePlan.Tables(0).Rows.Count > 0 Then '            If Not oCarePlan.eof Then
                FoundCP = True
                Exit For
            End If
            ds_CarePlan.Clear()
        Next
        If FoundCP Then
            If wp2use = "WINWORD" Then
                NcpRptWord()
                Dim WordUpForm As New WordUp
                WordUpForm.ShowDialog()
                Try
                    oWord.Application.Quit(wdDoNotSaveChanges)
                Catch ex As Exception
                End Try
                Try
                    oWord.dispose()
                Catch ex As Exception
                End Try
            Else
                NcpRptWP()
            End If
        Else
            Dim nAnswer As MsgBoxResult
            nAnswer = MsgBox("No records meet this criteria" + Chr(13) + Chr(10) + "Would you like to print another " + ReportForm.rptname.Trim + " report?", 68)
            'shownmsg = True
            'If nAnswer = 7 Then
            '    didnother = False
            'Else
            '    didnother = True
            'End If
        End If
        Try
            NCP_Connection.Close()
        Catch ex As Exception
        End Try

    End Sub
    Public Sub NcpRptWord()
        GotWord = True
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine")
        End Try
        With oWord
            .Documents.Add()
            .Visible = True
            With .Selection.PageSetup
                .LineNumbering.Active = wdFalse
                .Orientation = wdOrientPortrait
                .TopMargin = InchesToPoints(1)
                .BottomMargin = InchesToPoints(0.5)
                .LeftMargin = InchesToPoints(0.5)
                .RightMargin = InchesToPoints(0.5)
                .Gutter = InchesToPoints(0)
                .HeaderDistance = InchesToPoints(0.5)
                .FooterDistance = InchesToPoints(0.5)
                .PageWidth = InchesToPoints(8.5)
                .PageHeight = InchesToPoints(11)
                .FirstPageTray = wdPrinterDefaultBin
                .OtherPagesTray = wdPrinterDefaultBin
                .SectionStart = wdSectionNewPage
                .OddAndEvenPagesHeaderFooter = wdFalse
                .DifferentFirstPageHeaderFooter = wdFalse
                .VerticalAlignment = wdAlignVerticalTop
                .SuppressEndnotes = wdFalse
                .MirrorMargins = wdFalse
            End With

            .WindowState = wdWindowStateMaximize
            .ActiveWindow.DisplayScreenTips = 0
            .ActiveWindow.View.ShowFieldCodes = 0
            .Options.PrintFieldCodes = 0
            .ActiveWindow.ActivePane.DisplayRulers = 0
            If .Assistant.Visible Then
                .Assistant.Visible = False
            End If
            If .Assistant.Visible Then
                .Assistant.Visible = False
            End If
            '* Set up Header
            If .ActiveWindow.View.SplitSpecial <> wdPaneNone Then
                .ActiveWindow.Panes(2).Close()
            End If
            If .ActiveWindow.ActivePane.View.Type = wdNormalView Or .ActiveWindow.ActivePane.View.Type = wdOutlineView Then
                .ActiveWindow.ActivePane.View.Type = wdPrintView
            End If
            wdAlignTabCenter = 1
            wdAlignTabRight = 2
            wdTabLeaderSpaces = 0
        End With
        If GotWord Then
            For LoopCount = 0 To LoopLimit
                If ReportForm.clientkey < 0 Then
                    CliKey = ds_CliKey.Tables(0).Rows(LoopCount)(0) 'oCliKey.fields("client_key").value
                Else
                    CliKey = ReportForm.clientkey
                End If
                GetCarePlan()
                If ds_CarePlan.Tables(0).Rows.Count > 0 Then
                    Dim PlanKtr As Integer
                    For PlanKtr = 0 To ds_CarePlan.Tables(0).Rows.Count - 1 'Do While Not oCarePlan.eof
                        With oWord
                            .Selection.ParagraphFormat.TabStops.ClearAll()
                            .Selection.Font.size = 14
                            .selection.paragraphformat.alignment = wdAlignParagraphCenter
                            .Selection.TypeText(ds_SysInfo.Tables(0).Rows(0)(0).Trim)
                            .Selection.TypeParagraph()
                            .Selection.TypeText(ReportForm.rptname)
                            .Selection.TypeParagraph()
                            .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(1).Trim)
                            .Selection.TypeParagraph()
                            .selection.paragraphformat.alignment = wdAlignParagraphLeft
                            .Selection.TypeParagraph()
                            .Selection.Font.size = 10
                            .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(6.5), wdAlignTabRight, wdTabLeaderSpaces)
                            '.Selection.TypeText(oCarePlan.fields("careplanname").value)
                            .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(2).Trim)
                            '.Selection.TypeText(vbTab+"Responsible Person: "+iif(isnull(oCarePlan.fields("respname").value),'',oCarePlan.fields("respname").value))
                            .Selection.TypeText(vbTab + "Responsible Person: " + IIf(ds_CarePlan.Tables(0).Rows(PlanKtr)(15).Trim.Equals(System.DBNull.Value), "", ds_CarePlan.Tables(0).Rows(PlanKtr)(15).Trim))
                            .Selection.TypeParagraph()
                            .Selection.TypeParagraph()
                            .Selection.ParagraphFormat.TabStops.ClearAll()
                            '.Selection.TypeText("Start Date: " + dtoc(oCarePlan.fields("startdate").value) + vbTab + "Target Date: " + dtoc(oCarePlan.fields("enddate").value))
                            .Selection.TypeText("Start Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(3).ToShortDateString + vbTab + "Target Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(4).ToShortDateString)
                            If Not ds_CarePlan.Tables(0).Rows(PlanKtr)(5) Then 'oCareplan.fields("is_current").value Then
                                If #1/1/1900# <> ds_CarePlan.Tables(0).Rows(PlanKtr)(7) Then 'dtoc(oCarePlan.fields("termdate").value) Then
                                    '*              .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(6.5),wdAlignTabRight,wdTabLeaderSpaces)
                                    .Selection.typetext(vbTab + "Termination Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(7).ToShortDateString)
                                    .Selection.TypeParagraph()
                                    .Selection.typetext(vbTab + "Termination Reason: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(8).Trim)
                                    .Selection.ParagraphFormat.TabStops.ClearAll()
                                Else
                                    .Selection.TypeText(vbTab + "Completed Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(6).ToShortDateString)
                                End If
                            End If
                            .Selection.TypeParagraph()
                            .Selection.TypeParagraph()
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(9).Trim Then
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(9).Trim)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(10).Trim Then
                                .Selection.Font.size = 12
                                .Selection.typetext("Subjective Data:")
                                .Selection.TypeParagraph()
                                .Selection.Font.size = 10
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(10).Trim)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(11).Trim Then 'oCareplan.fields("objectivedata").value Then
                                .Selection.Font.size = 12
                                .Selection.typetext("Objective Data:")
                                .Selection.TypeParagraph()
                                .Selection.Font.size = 10
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(11).Trim) 'oCarePlan.fields("objectivedata").value)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(12).Trim Then 'oCareplan.fields("etiology").value Then
                                .Selection.Font.size = 12
                                .Selection.typetext("Etiology:")
                                .Selection.TypeParagraph()
                                .Selection.Font.size = 10
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(12).Trim)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(13).Trim Then 'oCareplan.fields("diagnosis").value Then
                                .Selection.Font.size = 12
                                .Selection.typetext("Diagnosis:")
                                .Selection.TypeParagraph()
                                .Selection.Font.size = 10
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(13).Trim)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(14).Trim Then 'oCareplan.fields("evaluation").value Then
                                .Selection.Font.size = 12
                                .Selection.typetext("Evaluation:")
                                .Selection.TypeParagraph()
                                .Selection.Font.size = 10
                                .Selection.TypeText(ds_CarePlan.Tables(0).Rows(PlanKtr)(14).Trim)
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                            End If
                            '* get client's conditions
                            Try
                                Conditions_Cmd.CommandText = "select condition from careplanconditions where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                                da_Conditions.SelectCommand = Conditions_Cmd
                                da_Conditions.Fill(ds_Conditions, "Conditions")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + Conditions_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            If ds_Conditions.Tables(0).Rows.Count < 0 Then 'Not oConditions.eof Then
                                .Selection.font.size = 12
                                .Selection.TypeText(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Conditions:")
                                .Selection.Font.Size = 10
                                .Selection.TypeParagraph()
                                Dim CondKtr As Integer
                                For CondKtr = 0 To ds_Conditions.Tables(0).Rows.Count - 1
                                    .selection.typetext(ds_Conditions.Tables(0).Rows(CondKtr)(0).Trim)
                                    .Selection.TypeParagraph()
                                Next
                                .Selection.TypeParagraph()
                                ds_Conditions.Clear()
                            End If
                            '* get client's diseases
                            Try
                                Disease_Cmd.CommandText = "select title from careplandiseases where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                                da_Disease.SelectCommand = Disease_Cmd
                                da_Disease.Fill(ds_Disease, "Disease")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + Disease_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            If ds_Disease.Tables(0).Rows.Count > 0 Then
                                .Selection.font.size = 12
                                .Selection.TypeText(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Diseases:")
                                .Selection.Font.Size = 10
                                .Selection.TypeParagraph()
                                Dim DisKtr As Integer
                                For DisKtr = 0 To ds_Disease.Tables(0).Rows.Count - 1
                                    .selection.typetext(ds_Disease.Tables(0).Rows(DisKtr)(0).Trim)
                                    .Selection.TypeParagraph()
                                Next
                                .Selection.TypeParagraph()
                            End If
                            ds_Disease.Clear()
                            '* get client's planning items
                            Try
                                PlanningItems_Cmd.CommandText = "select need, goal from careplanplanningitems where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                                da_PlanningItems.SelectCommand = PlanningItems_Cmd
                                da_PlanningItems.Fill(ds_PlanningItems, "PlanningItems")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + PlanningItems_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            If ds_PlanningItems.Tables(0).Rows.Count > 0 Then
                                .Selection.font.size = 12
                                .Selection.TypeText(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Planning Items:")
                                .Selection.Font.Size = 10
                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                                .selection.moveup(wdLine, 1)
                                Dim z As Integer = ds_PlanningItems.Tables(0).Rows.Count
                                .ActiveDocument.Tables.Add(.Selection.Range, z + 1, 2)
                                If Val(.Application.Version) >= 10.0 Then
                                    With .Selection.Tables(1)
                                        .Style = "Table Grid"
                                        .ApplyStyleHeadingRows = wdTrue
                                        .ApplyStyleLastRow = wdTrue
                                        .ApplyStyleFirstColumn = wdTrue
                                        .ApplyStyleLastColumn = wdTrue
                                    End With
                                End If
                                .Selection.typetext("Need:")
                                .Selection.MoveRight(wdCharacter, 1)
                                .Selection.typetext("Goal:")
                                For z = 0 To ds_PlanningItems.Tables(0).Rows.Count - 1
                                    .Selection.MoveRight(wdCharacter, 1)
                                    .selection.typetext(ds_PlanningItems.Tables(0).Rows(z)(0).Trim)
                                    .Selection.MoveRight(wdCharacter, 1)
                                    .selection.typetext(ds_PlanningItems.Tables(0).Rows(z)(1).Trim)
                                Next
                                .selection.movedown(wdLine, 1)
                                .Selection.TypeParagraph()
                            End If
                            ds_PlanningItems.Clear()
                            '* get client's planning items
                            Dim tq As String = " Select intervtype, shortdesc,intervention,intervention_code,intervention_desc,linktype,trainobj_linkkey,so_instruct,so_notes,so_cyclemon,so_cycleday,signoff_cyclemon,signoff_cycleday,so_title,so_resp_key,so_discipline,so_singoff,"
                            tq = tq + "medication,dosage,route,frequency,psychotrop,antidepress,seffects,rx_notes,devicetype,domainn,namenumber,replaclife,mainttype,maintsched,how2get1,careplan_key,ninterv_key,careplaninterv_key,obj_key from careplaninterventions "
                            tq = tq + "where careplan_key = " + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                            tq = tq + " order by shortdesc"
                            ' 0. intervtype  
                            ' 1. shortdesc                                                                   
                            ' 2. intervention                                                                                                                                                                                                                                                     
                            ' 3. intervention_code 
                            ' 4. intervention_desc                                                                                                                                                                                                                                                
                            ' 5. linktype 
                            ' 6. trainobj_linkkey 
                            ' 7. so_instruct                                                                                                                                                                                                                                                      
                            ' 8. so_notes                                                                                                                                                                                                                                                         
                            ' 9. so_cyclemon 
                            '10. so_cycleday 
                            '11. signoff_cyclemon 
                            '12. signoff_cycleday 
                            '13. so_title                                           
                            '14. so_resp_key 
                            '15. so_discipline             
                            '16. so_singoff  
                            '17. medication                     
                            '18. dosage    
                            '19. route                
                            '20. frequency                                
                            '21. psychotrop 
                            '22. antidepress 
                            '23. seffects                                                                                                                                                                                                                                                         
                            '24. rx_notes                                                                                                                                                                                                                                                         
                            '25. devicetype                                                                       
                            '26. domainn              
                            '27. namenumber                               
                            '28. replaclife           
                            '29. mainttype                                
                            '30. maintsched                               
                            '31. how2get1                                                                                                                                                                                                                                                         
                            '32. careplan_key 
                            '33. ninterv_key 
                            '34. careplaninterv_key
                            '35. obj_key
                            Try
                                Interventions_Cmd.CommandText = tq
                                da_Interventions.SelectCommand = Interventions_Cmd
                                da_Interventions.Fill(ds_Interventions, "Interventions")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + Interventions_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            If ds_Interventions.Tables(0).Rows.Count > 0 Then
                                .Selection.font.size = 12
                                .Selection.TypeText(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Interventions:")
                                .Selection.Font.Size = 10
                                .Selection.TypeParagraph()
                                Dim IntervKtr As Integer
                                For IntervKtr = 0 To ds_Interventions.Tables(0).Rows.Count - 1
                                    If ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "GD" Then
                                        .selection.typetext("General Directive")
                                        .selection.typeParagraph()
                                    ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "Rx" Then
                                        .selection.typetext("Medication: " + ds_Interventions.Tables(0).Rows(IntervKtr)(17).Trim)
                                        .selection.typeparagraph()
                                    ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "SO" Then
                                        .selection.typetext("Service Objective: " + ds_Interventions.Tables(0).Rows(IntervKtr)(13).Trim) '(oInterventions.fields("so_title").value))
                                        .selection.typeparagraph()
                                    ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "TO" Then
                                        Try
                                            TObj_Cmd.CommandText = "Select objno,progtitle from objectiv where obj_key=" + ds_Interventions.Tables(0).Rows(IntervKtr)(6).ToString.Trim 'LTrim(Str(oInterventions.fields("trainobj_linkkey").value))
                                            da_TObj.SelectCommand = TObj_Cmd
                                            da_TObj.Fill(ds_TObj, "TObj")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + TObj_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_TObj.Tables(0).Rows.Count > 0 Then
                                            .selection.typetext("Tranining Objective: " + ds_TObj.Tables(0).Rows(0)(0).Trim + " " + ds_TObj.Tables(0).Rows(0)(1).Trim)
                                            .selection.typeparagraph()
                                        Else
                                            .selection.typetext("Training Objective")
                                            .selection.typeparagraph()
                                        End If
                                        ds_TObj.Clear()
                                    ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "AD" Then
                                        .selection.typetext("Assistive Device: " + ds_Interventions.Tables(0).Rows(IntervKtr)(25).Trim) '(oInterventions.fields("devicetype").value))
                                        .selection.typeparagraph()
                                    Else
                                        .selection.typetext("Unexpected linktype - " + ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim) '.fields("linktype").value)
                                        .selection.typeparagraph()
                                    End If
                                    '.selection.typetext(vbTab + oInterventions.fields("intervtype").value + vbTab + oInterventions.fields("intervention").value)
                                    .selection.typetext(vbTab + ds_Interventions.Tables(0).Rows(IntervKtr)(0).Trim + vbTab + ds_Interventions.Tables(0).Rows(IntervKtr)(2).Trim)
                                    .Selection.TypeParagraph()
                                    'If "" <> oInterventions.fields("intervention_desc").value Then
                                    If "" <> ds_Interventions.Tables(0).Rows(IntervKtr)(4).Trim Then
                                        .selection.paragraphs.indent()
                                        .selection.paragraphs.indent()
                                        .selection.typetext(ds_Interventions.Tables(0).Rows(IntervKtr)(4).Trim) 'oInterventions.fields("intervention_desc").value)
                                        .selection.typeparagraph()
                                        .selection.paragraphs.outdent()
                                        .selection.paragraphs.outdent()
                                    End If
                                    .selection.typeparagraph()
                                Next
                                .Selection.TypeParagraph()
                            End If
                            ds_Interventions.Clear()
                        End With
                        'oCarePlan.movenext()
                        oWord.Selection.InsertBreak(wdPageBreak)
                    Next
                End If
            Next
        End If
    End Sub

    Public Sub NcpRptWP()
        Dim oWP As Object
        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try
        oWP.AppMaximize()
        oWP.FileNew()
        With oWP
            For LoopCount = 0 To LoopLimit
                If ReportForm.clientkey < 0 Then
                    CliKey = ds_CliKey.Tables(0).Rows(LoopCount)(0) 'oCliKey.fields("client_key").value
                Else
                    CliKey = ReportForm.clientkey
                End If
                GetCarePlan()
                If ds_CarePlan.Tables(0).Rows.Count > 0 Then
                    Dim PlanKtr As Integer
                    For PlanKtr = 0 To ds_CarePlan.Tables(0).Rows.Count - 1 'Do While Not oCarePlan.eof
                        '!'	*            .Selection.ParagraphFormat.TabStops.ClearAll
                        .Font("Arial")
                        .FontSize = (14 * WPFontFactor)
                        .Justification(2)
                        .Type(ds_SysInfo.Tables(0).Rows(0)(0).Trim) '.fields("agencyname").value))
                        .HardReturn()
                        .Type(Trim(ReportForm.rptname))
                        .HardReturn()
                        .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(1).Trim) 'oCarePlan.fields("cliname").value))
                        .HardReturn()
                        .Justification(0)
                        .HardReturn()
                        .FontSize = (10 * WPFontFactor)
                        '!'	*        .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(6.5),wdAlignTabRight,wdTabLeaderSpaces)
                        .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(2).Trim) '(oCarePlan.fields("careplanname").value))
                        .tab()
                        '.Type("Responsible Person: "+iif(isnull(oCarePlan.fields("respname").value),'',oCarePlan.fields("respname").value))
                        .Type("Responsible Person: " + IIf(ds_CarePlan.Tables(0).Rows(PlanKtr)(15).Trim.Equals(System.DBNull.Value), "", ds_CarePlan.Tables(0).Rows(PlanKtr)(15).Trim))
                        .HardReturn()
                        .HardReturn()
                        '!'	        .Selection.ParagraphFormat.TabStops.ClearAll
                        .Type("Start Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(3).ToShortDateString) 'dtoc(oCarePlan.fields("startdate").value))
                        .tab()
                        .type("Target Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(4).ToShortDateString) 'dtoc(oCarePlan.fields("enddate").value))
                        If Not ds_CarePlan.Tables(0).Rows(PlanKtr)(5) Then 'oCareplan.fields("is_current").value Then
                            If #1/1/1900# <> ds_CarePlan.Tables(0).Rows(PlanKtr)(7) Then 'dtoc(oCarePlan.fields("termdate").value) Then
                                '*              .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(6.5),wdAlignTabRight,wdTabLeaderSpaces)
                                .tab()
                                .Type("Termination Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(7).ToShortDateString) 'dtoc(oCarePlan.fields("termdate").value))
                                .HardReturn()
                                .tab()
                                .Type("Termination Reason: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(8).Trim) 'oCarePlan.fields("termcode").value)
                                '*            .Selection.ParagraphFormat.TabStops.ClearAll
                            Else
                                .tab()
                                .Type("Completed Date: " + ds_CarePlan.Tables(0).Rows(PlanKtr)(6).ToShortDateString) 'dtoc(oCarePlan.fields("completeddate").value))
                            End If
                        End If
                        .HardReturn()
                        .HardReturn()
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(9).Trim Then 'oCarePlan.fields("memo").value Then
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(9).Trim) 'oCarePlan.fields("memo").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(10).Trim Then 'oCareplan.fields("subjectivedata").value Then
                            .FontSize = (12 * WPFontFactor)
                            .Type("Subjective Data:")
                            .HardReturn()
                            .FontSize = (10 * WPFontFactor)
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(10).Trim) 'oCarePlan.fields("subjectivedata").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(11).Trim Then 'oCareplan.fields("objectivedata").value Then
                            .FontSize = (12 * WPFontFactor)
                            .Type("Objective Data:")
                            .HardReturn()
                            .FontSize = (10 * WPFontFactor)
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(11).Trim) 'oCarePlan.fields("objectivedata").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(12).Trim Then 'oCareplan.fields("etiology").value Then
                            .FontSize = (12 * WPFontFactor)
                            .Type("Etiology:")
                            .HardReturn()
                            .FontSize = (10 * WPFontFactor)
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(12).Trim) 'oCarePlan.fields("etiology").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(13).Trim Then 'oCareplan.fields("diagnosis").value Then
                            .FontSize = (12 * WPFontFactor)
                            .Type("Diagnosis:")
                            .HardReturn()
                            .FontSize = (10 * WPFontFactor)
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(13).Trim) 'oCarePlan.fields("diagnosis").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        If "" <> ds_CarePlan.Tables(0).Rows(PlanKtr)(14).Trim Then 'oCareplan.fields("evaluation").value Then
                            .FontSize = (12 * WPFontFactor)
                            .Type("Evaluation:")
                            .HardReturn()
                            .FontSize = (10 * WPFontFactor)
                            .Type(ds_CarePlan.Tables(0).Rows(PlanKtr)(14).Trim) 'oCarePlan.fields("evaluation").value)
                            .HardReturn()
                            .HardReturn()
                        End If
                        '* get client's conditions
                        Try
                            Conditions_Cmd.CommandText = "select condition from careplanconditions where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                            da_Conditions.SelectCommand = Conditions_Cmd
                            da_Conditions.Fill(ds_Conditions, "Conditions")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + Conditions_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_Conditions.Tables(0).Rows.Count < 0 Then 'Not oConditions.eof Then
                            .FontSize = (12 * WPFontFactor)
                            .Type(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Conditions:")
                            .FontSize = (10 * WPFontFactor)
                            .HardReturn()
                            Dim CondKtr As Integer
                            For CondKtr = 0 To ds_Conditions.Tables(0).Rows.Count - 1
                                .Type(ds_Conditions.Tables(0).Rows(CondKtr)(0).Trim)
                                .HardReturn()
                            Next
                            .HardReturn()
                        End If
                        ds_Conditions.Clear()
                        '* get client's diseases
                        Try
                            Disease_Cmd.CommandText = "select title from careplandiseases where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                            da_Disease.SelectCommand = Disease_Cmd
                            da_Disease.Fill(ds_Disease, "Disease")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + Disease_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_Disease.Tables(0).Rows.Count > 0 Then
                            .FontSize = (12 * WPFontFactor)
                            .Type(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Diseases:")
                            .FontSize = (10 * WPFontFactor)
                            .HardReturn()
                            Dim DisKtr As Integer
                            For DisKtr = 0 To ds_Disease.Tables(0).Rows.Count - 1
                                .Type(ds_Disease.Tables(0).Rows(DisKtr)(0).Trim)
                                .HardReturn()
                            Next
                            .HardReturn()
                        End If
                        ds_Disease.Clear()
                        '* get client's planning items
                        Try
                            PlanningItems_Cmd.CommandText = "select need, goal from careplanplanningitems where careplan_key=" + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                            da_PlanningItems.SelectCommand = PlanningItems_Cmd
                            da_PlanningItems.Fill(ds_PlanningItems, "PlanningItems")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + PlanningItems_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_PlanningItems.Tables(0).Rows.Count > 0 Then
                            .FontSize = (12 * WPFontFactor)
                            .Type(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Planning Items:")
                            .FontSize = (10 * WPFontFactor)
                            .HardReturn()
                            .HardReturn()
                            .PosLineUp()
                            Dim z As Integer = ds_PlanningItems.Tables(0).Rows.Count
                            .TableDragToCreate(0)
                            .TableCreate(2, z + 1)
                            .TablePosition(3)
                            .Type("Need:")
                            .PosTableTopCellNext()
                            .Type("Goal:")
                            For z = 0 To ds_PlanningItems.Tables(0).Rows.Count - 1
                                .PosTableTopCellNext()
                                .Type(ds_PlanningItems.Tables(0).Rows(z)(0).Trim)
                                .PosTableTopCellNext()
                                .Type(ds_PlanningItems.Tables(0).Rows(z)(1).Trim)
                            Next
                            .PosLineDown()
                            .HardReturn()
                        End If
                        ds_PlanningItems.Clear()
                        '* get client's planning items 
                        Dim tq As String = " Select intervtype, shortdesc,intervention,intervention_code,intervention_desc,linktype,trainobj_linkkey,so_instruct,so_notes,so_cyclemon,so_cycleday,signoff_cyclemon,signoff_cycleday,so_title,so_resp_key,so_discipline,so_singoff,"
                        tq = tq + "medication,dosage,route,frequency,psychotrop,antidepress,seffects,rx_notes,devicetype,domainn,namenumber,replaclife,mainttype,maintsched,how2get1,careplan_key,ninterv_key,careplaninterv_key,obj_key from careplaninterventions "
                        tq = tq + "where careplan_key = " + ds_CarePlan.Tables(0).Rows(PlanKtr)(16).ToString.Trim
                        tq = tq + " order by shortdesc"
                        Try
                            Interventions_Cmd.CommandText = tq
                            da_Interventions.SelectCommand = Interventions_Cmd
                            da_Interventions.Fill(ds_Interventions, "Interventions")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + Interventions_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_Interventions.Tables(0).Rows.Count > 0 Then
                            .FontSize = (12 * WPFontFactor)
                            .Type(mkplural(ds_CarePlan.Tables(0).Rows(PlanKtr)(0).Trim) + " Interventions:")
                            .FontSize = (10 * WPFontFactor)
                            .HardReturn()
                            Dim IntervKtr As Integer
                            For IntervKtr = 0 To ds_Interventions.Tables(0).Rows.Count - 1
                                If ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "GD" Then
                                    .Type("General Directive")
                                    .HardReturn()
                                ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "Rx" Then
                                    .Type("Medication: " + ds_Interventions.Tables(0).Rows(IntervKtr)(17).Trim) 'Trim(oInterventions.fields("medication").value))
                                    .HardReturn()
                                ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "SO" Then
                                    .Type("Service Objective: " + ds_Interventions.Tables(0).Rows(IntervKtr)(13).Trim) 'Trim(oInterventions.fields("so_title").value))
                                    .HardReturn()
                                ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "TO" Then
                                    Try
                                        TObj_Cmd.CommandText = "Select objno,progtitle from objectiv where obj_key=" + ds_Interventions.Tables(0).Rows(IntervKtr)(6).ToString.Trim 'LTrim(Str(oInterventions.fields("trainobj_linkkey").value))
                                        da_TObj.SelectCommand = TObj_Cmd
                                        da_TObj.Fill(ds_TObj, "TObj")
                                    Catch ex As Exception
                                        MsgBox("Error executing:  " + TObj_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                    End Try
                                    If ds_TObj.Tables(0).Rows.Count > 0 Then
                                        .Type("Tranining Objective: " + ds_TObj.Tables(0).Rows(0)(0).Trim + " " + ds_TObj.Tables(0).Rows(0)(1).Trim)
                                        .HardReturn()
                                    Else
                                        .Type("Training Objective")
                                        .HardReturn()
                                    End If
                                    ds_TObj.Clear()
                                ElseIf ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim = "AD" Then
                                    .Type("Assistive Device: " + ds_Interventions.Tables(0).Rows(IntervKtr)(25).Trim) '(oInterventions.fields("devicetype").value))
                                    .HardReturn()
                                Else
                                    .Type("Unexpected linktype - " + ds_Interventions.Tables(0).Rows(IntervKtr)(5).Trim) '.fields("linktype").value)
                                    .HardReturn()
                                End If
                                .tab()
                                .Type(ds_Interventions.Tables(0).Rows(IntervKtr)(0).Trim) 'oInterventions.fields("intervtype").value)
                                .tab()
                                .type(ds_Interventions.Tables(0).Rows(IntervKtr)(2).Trim) 'oInterventions.fields("intervention").value)
                                .HardReturn()
                                'If "" <> oInterventions.fields("intervention_desc").value Then
                                If "" <> ds_Interventions.Tables(0).Rows(IntervKtr)(4).Trim Then
                                    .Indent()
                                    .Indent()
                                    .Type(ds_Interventions.Tables(0).Rows(IntervKtr)(4).Trim) 'oInterventions.fields("intervention_desc").value)
                                    .HardReturn()
                                    '!'	                .selection.paragraphs.outdent
                                    '!'	                .selection.paragraphs.outdent
                                End If
                                .HardReturn()
                            Next
                            .HardReturn()
                        End If
                        ds_Interventions.Clear()
                    Next
                    .HardPageBreak()
                End If
            Next
        End With
    End Sub

    Public Sub GetCarePlan()
        Dim oq As String = "select clients.fname, rtrim(clients.fname)+rtrim(' '+rtrim(clients.mname))+' '+rtrim(clients.lname) as cliname, careplanname, startdate, enddate, careplan.is_current, completeddate, careplan.termdate, termcode, memo, subjectivedata, "
        oq = oq + "objectivedata, etiology, diagnosis, evaluation, rtrim(staff.ffirst)+rtrim(' '+rtrim(staff.middle))+' '+rtrim(staff.llast) as respname, careplan_key from careplan join clients on careplan.client_key=clients.client_key "
        oq = oq + "left outer join staff on staff.staff_key=careplan.staff_key where careplan.client_key=" + CliKey.ToString.Trim 'LTrim(Str(CliKey))
        If ReportForm.planbox.item(ReportForm.planbox.selectedindex).tolower = ("one " + ReferToCP).ToLower Then
            oq = oq + " and careplan.careplan_key=" + ReportForm.allcareplan(ReportForm.selplan.selectedindex).CarePlanKey.ToString.Trim 'ltrim(str(reportform.allcareplan[reportform.selplan.listindex,2]))
        End If
        oq = oq.ToUpper
        ' 0. fname            
        ' 1. cliname                                                
        ' 2. careplanname                                                                                         
        ' 3. startdate                                              
        ' 4. enddate                                                
        ' 5. is_current 
        ' 6. completeddate                                          
        ' 7. termdate                                               
        ' 8. termcode 
        ' 9. memo                                                                                                                                                                                                                                                             
        '10. subjectivedata                                                                                                                                                                                                                                                   
        '11. objectivedata                                                                                                                                                                                                                                                    
        '12. etiology                                                                                                                                                                                                                                                         
        '13. diagnosis                                                                                                                                                                                                                                                        
        '14. evaluation                                                                                                                                                                                                                                                       
        '15. respname
        '16. careplan_key

        Try
            CarePlan_Cmd.CommandText = oq
            da_CarePlan.SelectCommand = CarePlan_Cmd
            da_CarePlan.Fill(ds_CarePlan, "CarePlan")
        Catch ex As Exception
            MsgBox("Error executing:  " + oq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try

    End Sub
End Module
