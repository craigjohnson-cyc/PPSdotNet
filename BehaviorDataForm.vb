Imports System.Data.Odbc
Imports System.IO
Module BehaviorDataForm
    Public oWord As Object
    Public GotWord As Boolean

    Public Sub bform1(ByRef wc As String)
        If wp2use = "WINWORD" Then
            bForm1MSW(wc)
        Else
            bForm1WP(wc)
        End If
    End Sub
    Public Sub bForm1MSW(ByRef WhereClause As String)
        Dim oq, oqw, oord, oquery, SameTitle As String
        Dim CurrTable, brpct, z, abcFcount As Integer
        Dim da_BTargets As New OdbcDataAdapter
        Dim ds_BTargets As New DataSet
        Dim BTargets_Connection As New OdbcConnection(strconn)
        Dim BTargets_Cmd As OdbcCommand
        Dim da_BResponsePlan As New OdbcDataAdapter
        Dim ds_BResponsePlan As New DataSet
        Dim BResponsePlan_Cmd As OdbcCommand
        Dim da_BWatch As New OdbcDataAdapter
        Dim ds_BWatch As New DataSet
        Dim BWatch_Cmd As OdbcCommand
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If GotWord Then
            Try
                BTargets_Connection.Open()
                BTargets_Cmd = BTargets_Connection.CreateCommand
                BResponsePlan_Cmd = BTargets_Connection.CreateCommand
                BWatch_Cmd = BTargets_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try

            oq = "select btargets.type,clients.fname,clients.mname,clients.lname,clients.clientno,clients.client_key,btargets.btarget_key"
            oq = oq + " from btargets left outer join clients on btargets.client_key=clients.client_key"
            oq = oq.ToUpper
            oqw = ""
            oord = " order by clients.lname,clients.fname,clients.mname,clients.client_key,btargets.type"
            oord = oord.ToUpper
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord
            '0. type                                                         
            '1. fname            
            '2. mname                
            '3. lname            
            '4. clientno     
            '5. client_key  
            '6. btarget_key 

            Try
                BTargets_Cmd.CommandText = oquery
                da_BTargets.SelectCommand = BTargets_Cmd
                da_BTargets.Fill(ds_BTargets, "BTargets")
            Catch ex As Exception
                MsgBox("Error executing:  " + BTargets_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            With oWord
                .Documents.Add()
                .Visible = True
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
                .Selection.PageSetup.LeftMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.RightMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.TopMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.BottomMargin = 36 'InchesToPoints(0.5)
                CurrTable = 0
                Dim TargetKtr As Integer
                For TargetKtr = 0 To ds_BTargets.Tables(0).Rows.Count - 1 'Do While Not oBTargets.eof()
                    If CurrTable > 0 Then
                        .Selection.InsertBreak(wdPageBreak)
                        With .Selection.PageSetup.TextColumns
                            .SetCount(1)
                        End With
                    End If
                    CurrTable = CurrTable + 1
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, 1, 2) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                    Catch ex As Exception
                    End Try
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                    .Selection.TypeText(ds_BTargets.Tables(0).Rows(TargetKtr)(1).Trim + (" " + ds_BTargets.Tables(0).Rows(TargetKtr)(2)).trim + " " + ds_BTargets.Tables(0).Rows(TargetKtr)(3).trim)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 18
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText(ds_BTargets.Tables(0).Rows(TargetKtr)(0).Trim)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 18
                    .Selection.Font.Bold = 1
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.TypeParagraph()
                    CurrTable = CurrTable + 1
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, 1, 3) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                    Catch ex As Exception
                    End Try
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.5, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.5, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 4.5, wdAdjustNone)
                    .Selection.Move(wdColumn, -3)
                    '*.ActiveDocument.Tables.Item(currtable).Columns(1).PreferredWidth = 72*1.5
                    '*.ActiveDocument.Tables.Item(currtable).Columns(2).PreferredWidth = 72*1.5
                    '*.ActiveDocument.Tables.Item(currtable).Columns(3).PreferredWidth = 72*4.5
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Date: _________")
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Time: _________")
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Staff observing: _________________________________")
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.TypeParagraph()
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Did this begin immediately after an intervention was applied - if so which one: ")
                    .Selection.ParagraphFormat.SpaceBefore = 6
                    .Selection.TypeParagraph()
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Did this stop immediately after an intervention was applied - if so which one: ")
                    .Selection.ParagraphFormat.SpaceBefore = 6
                    .Selection.TypeParagraph()
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 12
                    .Selection.TypeText("Check each intervention that was applied in response to this:")
                    .Selection.ParagraphFormat.SpaceBefore = 6
                    .Selection.TypeParagraph()
                    .Selection.TypeParagraph()


                    Try
                        BResponsePlan_Cmd.CommandText = "select bresponseplan.intervname from bresponseplan where btarget_key=" + ds_BTargets.Tables(0).Rows(TargetKtr)(6).ToString.Trim + " order by bresponseplan.intervname"
                        da_BResponsePlan.SelectCommand = BResponsePlan_Cmd
                        da_BResponsePlan.Fill(ds_BResponsePlan, "BResponsePlan")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BResponsePlan_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    brpct = 0
                    If ds_BResponsePlan.Tables(0).Rows.Count > 0 Then 'Not oBResponsePlan.eof Then
                        brpct = ds_BResponsePlan.Tables(0).Rows.Count
                    End If
                    CurrTable = CurrTable + 1
                    .ActiveDocument.Tables.Add(.Selection.Range, brpct + 2, 8) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.25, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.85, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.35, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.85, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.4, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.5, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.45, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.85, wdAdjustNone)
                    .Selection.Move(wdColumn, -8)
                    .ActiveDocument.Tables.Item(CurrTable).Columns(1).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(1).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(1).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(1).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(1).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(4).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(4).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(6).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(6).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(8).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Columns(8).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    Dim ResponseKtr As Integer = 0
                    For z = 1 To brpct + 2
                        .Selection.MoveRight(wdCell)
                        If z <= brpct Then
                            .Selection.Font.Name = "Arial"
                            .Selection.Font.Size = 12
                            Try
                                .Selection.TypeText(ds_BResponsePlan.Tables(0).Rows(ResponseKtr)(0).Trim)
                            Catch ex As Exception
                                .Selection.TypeText("")
                            End Try
                        End If
                        .Selection.MoveRight(wdCell)
                        .Selection.Font.Name = "Arial"
                        .Selection.Font.Size = 12
                        .Selection.TypeText("by")
                        .Selection.MoveRight(wdCell)
                        .Selection.MoveRight(wdCell)
                        .Selection.Font.Name = "Arial"
                        .Selection.Font.Size = 12
                        .Selection.TypeText("for")
                        .Selection.MoveRight(wdCell)
                        .Selection.MoveRight(wdCell)
                        .Selection.Font.Name = "Arial"
                        .Selection.Font.Size = 12
                        .Selection.TypeText("mn.")
                        If z < brpct + 2 Then
                            .Selection.MoveRight(wdCell)
                            .Selection.MoveRight(wdCell)
                        End If
                        If Not ResponseKtr > ds_BResponsePlan.Tables(0).Rows.Count - 1 Then
                            ResponseKtr = ResponseKtr + 1
                        End If
                    Next
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 1, 1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 1, 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 2, 1).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 2, 1).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 1, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(CurrTable).Cell(brpct + 2, 2).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.TypeParagraph()
                    .Selection.ParagraphFormat.SpaceAfter = 12
                    .Selection.TypeText("Circle the correct answer from each list of factors below:")
                    .Selection.TypeParagraph()
                    .Selection.InsertBreak(wdSectionBreakContinuous)
                    With .Selection.PageSetup.TextColumns
                        .SetCount(3)
                        .EvenlySpaced = -1
                        .LineBetween = 0
                        .Width = 156
                        .Spacing = 36
                    End With
                    SameTitle = ""

                    Try
                        BWatch_Cmd.CommandText = "select factorname,abcfactors from bwatch where btarget_key=" + ds_BTargets.Tables(0).Rows(TargetKtr)(6).ToString.Trim + " order by factorname"
                        da_BWatch.SelectCommand = BWatch_Cmd
                        da_BWatch.Fill(ds_BWatch, "BWatch")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BWatch_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    abcFcount = ds_BWatch.Tables(0).Rows.Count
                    Dim zabc As Integer
                    For z = 0 To abcFcount - 1
                        If z > 0 Then
                            .Selection.TypeParagraph()
                        End If
                        .Selection.ParagraphFormat.SpaceBefore = 0
                        .Selection.ParagraphFormat.SpaceAfter = 6
                        .Selection.Font.Bold = -1
                        .Selection.Font.Name = "Arial"
                        .Selection.Font.Size = 12
                        .Selection.TypeText(ds_BWatch.Tables(0).Rows(z)(0).Trim)
                        .Selection.HomeKey(wdLine, wdExtend)
                        .Selection.MoveRight(wdCharacter, 1)
                        .Selection.TypeParagraph()
                        .Selection.Font.Bold = wdToggle
                        For zabc = 1 To memlines(ds_BWatch.Tables(0).Rows(z)(1))
                            .Selection.ParagraphFormat.SpaceBefore = 0
                            .Selection.ParagraphFormat.SpaceAfter = 0
                            .Selection.Font.Name = "Arial"
                            .Selection.Font.Size = 12
                            .Selection.TypeText(mline(ds_BWatch.Tables(0).Rows(z)(1), zabc).Trim)
                            .Selection.TypeParagraph()
                        Next
                        .Selection.TypeParagraph()
                    Next
                Next
            End With
            Try
                BTargets_Connection.Close()
            Catch ex As Exception
            End Try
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
        End If
    End Sub 'bForm1MSW
    Public Sub bForm1WP(ByRef WhereClause As String)
        Dim oq, oqw, oord, oquery, SameTitle As String
        Dim CurrTable, brpct, z, abcFcount As Integer

        Dim da_BTargets As New OdbcDataAdapter
        Dim ds_BTargets As New DataSet
        Dim BTargets_Connection As New OdbcConnection(strconn)
        Dim BTargets_Cmd As OdbcCommand
        Dim da_BResponsePlan As New OdbcDataAdapter
        Dim ds_BResponsePlan As New DataSet
        Dim BResponsePlan_Cmd As OdbcCommand
        Dim da_BWatch As New OdbcDataAdapter
        Dim ds_BWatch As New DataSet
        Dim BWatch_Cmd As OdbcCommand
        Try
            BTargets_Connection.Open()
            BTargets_Cmd = BTargets_Connection.CreateCommand
            BResponsePlan_Cmd = BTargets_Connection.CreateCommand
            BWatch_Cmd = BTargets_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try
        If GotWord Then

            oq = "select btargets.type,clients.fname,clients.mname,clients.lname,clients.clientno,clients.client_key,btargets.btarget_key"
            oq = oq + " from btargets left outer join clients on btargets.client_key=clients.client_key"
            oq = oq.ToUpper
            oqw = ""
            oord = " order by clients.lname,clients.fname,clients.mname,clients.client_key,btargets.type"
            oord = oord.ToUpper
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord
            '0. type                                                         
            '1. fname            
            '2. mname                
            '3. lname            
            '4. clientno     
            '5. client_key  
            '6. btarget_key 

            Try
                BTargets_Cmd.CommandText = oquery
                da_BTargets.SelectCommand = BTargets_Cmd
                da_BTargets.Fill(ds_BTargets, "BTargets")
            Catch ex As Exception
                MsgBox("Error executing:  " + BTargets_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            With oWord
                Dim TargetKtr As Integer
                For TargetKtr = 0 To ds_BTargets.Tables(0).Rows.Count - 1
                    'DDEExecute(wpddehandle,'MarginTop (MarginWidth: 0.5")')
                    'DDEExecute(wpddehandle,'MarginBottom (MarginWidth: 0.5")')
                    'DDEExecute(wpddehandle,'MarginLeft (MarginWidth: 0.5")')
                    'DDEExecute(wpddehandle,'MarginRight (MarginWidth: 0.5")')
                    'DDEExecute(wpddehandle,'TableCreate (Columns: 2; Rows: 1)')
                    'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignFull!)')
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Family: 16662; Attributes: FontMatchNormal!; Weight: 90; Width: WidthUnknown!; Source: PRSFile!; Type: 0; CharacterSet: FontMatchASCII!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                    'DDEExecute(wpddehandle,'Type (Text: "'+trim(oBTargets.fields("fname").value)+trim(' '+oBTargets.fields("mname").value)+' '+trim(oBTargets.fields("lname").value)+'")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "'+trim(oBTargets.fields("type").value)+'")')
                    'DDEExecute(wpddehandle,'Justification (Justification: Right!)')
                    'DDEExecute(wpddehandle,'PosLineEnd ()')
                    'DDEExecute(wpddehandle,'PosCharNext ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'TableCreate (Columns: 3; Rows: 1)')
                    'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.5")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.5")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 4.5")')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Date:")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Time:")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Staff Observing:")')
                    'DDEExecute(wpddehandle,'PosLineEnd ()')
                    'DDEExecute(wpddehandle,'PosCharNext ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Did this begin immediately after an intervention was applied - if so which one: ")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Did this stop immediately after an intervention was applied - if so which one: ")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Check each intervention that was applied in response to this:")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    .MarginTop(0.5 * WPInchesFactor)
                    .MarginBottom(0.5 * WPInchesFactor)
                    .MarginLeft(0.5 * WPInchesFactor)
                    .MarginRight(0.5 * WPInchesFactor)
                    .TableCreate(2, 1) ')
                    .TablePosition(2)
                    '??? DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    .Font("Arial")
                    .FontSize = (14 * WPFontFactor)
                    .Type(ds_BTargets.Tables(0).Rows(TargetKtr)(1).Trim + (" " + ds_BTargets.Tables(0).Rows(TargetKtr)(2)).trim + " " + ds_BTargets.Tables(0).Rows(TargetKtr)(3).trim)
                    .PosTableTopCellNext() ')
                    .Type(ds_BTargets.Tables(0).Rows(TargetKtr)(0).Trim)
                    .Justification(3) 'Justification: Right!)')
                    .PosLineEnd() ')
                    .PosCharNext() ')
                    .HardReturn() ')
                    .TableCreate(3, 1)
                    .TablePosition(2) 'PositionVal: AlignLeft!)')
                    '??DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    .TableColumnWidth(1.5 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(1.5 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(4.5 * WPInchesFactor)
                    .PosCharPrevious() ')
                    .PosCharPrevious() ')
                    .Type("Date:")
                    .PosTableTopCellNext() ')
                    .Type("Time:") ')
                    .PosTableTopCellNext() ')
                    .Type("Staff Observing:") ')
                    .PosLineEnd() ')
                    .PosCharNext() ')
                    .HardReturn() ')
                    .HardReturn() ')
                    .Type("Did this begin immediately after an intervention was applied - if so which one: ") ')
                    .HardReturn() ')
                    .HardReturn() ')
                    .Type("Did this stop immediately after an intervention was applied - if so which one: ") ')
                    .HardReturn() ')
                    .HardReturn() ')
                    .Type("Check each intervention that was applied in response to this:") ')
                    .HardReturn() ')
                    .HardReturn() ')

                    Try
                        BResponsePlan_Cmd.CommandText = "select bresponseplan.intervname from bresponseplan where btarget_key=" + ds_BTargets.Tables(0).Rows(TargetKtr)(6).ToString.Trim + " order by bresponseplan.intervname"
                        da_BResponsePlan.SelectCommand = BResponsePlan_Cmd
                        da_BResponsePlan.Fill(ds_BResponsePlan, "BResponsePlan")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BResponsePlan_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    brpct = ds_BResponsePlan.Tables(0).Rows.Count
                    'DDEExecute(wpddehandle,'TableCreate (Columns: 8; Rows: '+ltrim(str(brpct+2))+')')
                    'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)' )
                    .TableCreate(8, brpct + 2)
                    .TablePosition(2)
                    For z = 1 To brpct
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.25")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Outside!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.97")')
                        'DDEExecute(wpddehandle,'Type (Text: "'+trim(oBResponsePlan.fields("intervname").value)+'")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.38")')
                        'DDEExecute(wpddehandle,'Type (Text: "by")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.60")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.40")')
                        'DDEExecute(wpddehandle,'Type (Text: "for")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.50")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.45")')
                        'DDEExecute(wpddehandle,'Type (Text: "mn.")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.85")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        .TableColumnWidth(0.25 * WPInchesFactor)
                        .TableCellLine(5, 0) ' (Position: Outside!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.97 * WPInchesFactor)
                        .Type(ds_BResponsePlan.Tables(0).Rows(z - 1)(0).Trim)
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.38 * WPInchesFactor)
                        .Type("by") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.6 * WPInchesFactor)
                        .TableCellLine(4, 0) 'Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.4 * WPInchesFactor)
                        .Type("for") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.5 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.45 * WPInchesFactor)
                        .Type("mn.") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.85 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                    Next
                    For z = 1 To 2
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.25")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.97")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.38")')
                        'DDEExecute(wpddehandle,'Type (Text: "by")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.60")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.40")')
                        'DDEExecute(wpddehandle,'Type (Text: "for")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.50")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.45")')
                        'DDEExecute(wpddehandle,'Type (Text: "mn.")')
                        'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                        'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.85")')
                        'DDEExecute(wpddehandle,'TableCellLine (Position: Bottom!; Style: SingleLine!)')
                        .TableColumnWidth(0.25 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.97 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.38 * WPInchesFactor)
                        .Type("by") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.6 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.4 * WPInchesFactor)
                        .Type("for") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.5 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(0.45 * WPInchesFactor)
                        .Type("mn.") ')
                        .PosTableTopCellNext() ')
                        .TableColumnWidth(1.85 * WPInchesFactor)
                        .TableCellLine(4, 0) '(Position: Bottom!; Style: SingleLine!)')
                        If z = 1 Then
                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                            .PosTableTopCellNext() ')
                        Else
                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                            'DDEExecute(wpddehandle,'PosCharNext ()')
                            'DDEExecute(wpddehandle,'HardReturn ()')
                            'DDEExecute(wpddehandle,'HardReturn ()')
                            .PosLineEnd() ')
                            .PosCharNext() ')
                            .HardReturn() ')
                            .HardReturn() ')
                        End If
                    Next
                    'DDEExecute(wpddehandle,'Type (Text: "Circle The correct answer from each list of factors below")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'PosLineUp ()')
                    'DDEExecute(wpddehandle,'SelectLineEnd ()')
                    'DDEExecute(wpddehandle,'AttributeAppearanceToggle (Attrib: Bold!)')
                    'DDEExecute(wpddehandle,'PosLineDown ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    .Type("Circle The correct answer from each list of factors below") ')
                    .HardReturn() ')
                    .PosLineUp() ')
                    .SelectLineEnd() ')
                    '.AttributeAppearanceToggle (Attrib: Bold!)')
                    .BoldKey()
                    .PosLineDown() ')
                    .HardReturn() ')
                    Try
                        BWatch_Cmd.CommandText = "select factorname,abcfactors from bwatch where btarget_key=" + ds_BTargets.Tables(0).Rows(TargetKtr)(6).ToString.Trim + " order by factorname"
                        da_BWatch.SelectCommand = BWatch_Cmd
                        da_BWatch.Fill(ds_BWatch, "BWatch")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BWatch_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    abcFcount = ds_BWatch.Tables(0).Rows.Count
                    Dim zabc As Integer
                    For z = 0 To abcFcount - 1
                        'DDEExecute(wpddehandle,'Type (Text: "'+trim(oBWatch.fields("factorname").value)+'")')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        'DDEExecute(wpddehandle,'PosLineUp ()')
                        'DDEExecute(wpddehandle,'SelectLineEnd ()')
                        'DDEExecute(wpddehandle,'AttributeAppearanceToggle (Attrib: Bold!)')
                        'DDEExecute(wpddehandle,'PosLineDown ()')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        .Type(ds_BWatch.Tables(0).Rows(z)(0).Trim)
                        .HardReturn() ')
                        .PosLineUp() ')
                        .SelectLineEnd() ')
                        'DDEExecute(wpddehandle,'AttributeAppearanceToggle (Attrib: Bold!)')
                        .BoldKey()
                        .PosLineDown() ')
                        .HardReturn() ')
                        For zabc = 0 To memlines(ds_BWatch.Tables(0).Rows(z)(1))
                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(mline(oBWatch.fields("abcfactors").value,zabc))+'")')
                            'DDEExecute(wpddehandle,'HardReturn ()')
                            .Type(mline(ds_BWatch.Tables(0).Rows(z)(1), zabc).Trim)
                            .HardReturn() ')
                        Next
                    Next
                    If Not TargetKtr = ds_BTargets.Tables(0).Rows.Count - 1 Then '.eof() Then ' page break
                        'DDEExecute(wpddehandle,'HardPageBreak ()')
                        .HardPageBreak() ')
                    End If
                Next
                'DDEExecute(wpddehandle,'SelectAll ()')
                'DDEExecute(wpddehandle,'Font (Name: "Arial ")')
                'DDEExecute(wpddehandle,'SelectAll ()')
                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.1667")')
                'DDEExecute(wpddehandle,'PosDocTop ()')
                'DDEExecute(wpddehandle,'SelectLineDown ()')
                'DDEExecute(wpddehandle,'Font (Name: "Arial ")')
                'DDEExecute(wpddehandle,'PosDocTop ()')
                'DDEExecute(wpddehandle,'SelectLineDown ()')
                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                'DDEExecute(wpddehandle,'PosDocTop ()')
                .SelectAll() ')
                .Font("Arial")
                .SelectAll() ')
                .FontSize = (10 * WPFontFactor)
                .PosDocTop() ')
                .SelectLineDown() ')
                .Font("Arial")
                .PosDocTop() ')
                .SelectLineDown() ')
                .FontSize = (14 * WPFontFactor)
                .PosDocTop() ')
                'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                'maxed=ddeexecute(wpddehandle,'Quit ()')
                'maxed=ddeexecute(wpddehandle,'Quit ()')
                'maxed=ddeexecute(wpddehandle,'Quit ()')
            End With
            Try
                BTargets_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub 'bForm1WP
    Public Sub bForm2(ByRef wc As String)
        If wp2use = "WINWORD" Then
            bForm2MSW(wc)
        Else
            bForm2WP(wc)
        End If
    End Sub
    Public Sub bForm2MSW(ByRef WhereClause As String)
        GotWord = True
        Dim oq, oqw, oord, oquery, SameTitle, MyCap, Policy As String
        Dim CliKtr, CurrTable, brpct, z, abcFcount, TargCount, TargRows As Integer
        Dim da_Clients As New OdbcDataAdapter
        Dim ds_Clients As New DataSet
        Dim Clients_Connection As New OdbcConnection(strconn)
        Dim Clients_Cmd As OdbcCommand
        Dim da_BTargets As New OdbcDataAdapter
        Dim ds_BTargets As New DataSet
        Dim BTargets_Cmd As OdbcCommand
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If GotWord Then
            Try
                Clients_Connection.Open()
                Clients_Cmd = Clients_Connection.CreateCommand
                BTargets_Cmd = Clients_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
 
            oq = "select clients.fname,clients.mname,clients.lname,clients.clientno,clients.client_key,sysinfo.recordbehv"
            oq = oq + " from clients,sysinfo"
            oq = oq.ToUpper
            oqw = ""
            oord = " order by clients.lname,clients.fname,clients.mname,clients.client_key"
            oord = oord.ToUpper
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord

            Try
                Clients_Cmd.CommandText = oquery
                da_Clients.SelectCommand = Clients_Cmd
                da_Clients.Fill(ds_Clients, "Clients")
            Catch ex As Exception
                MsgBox("Error executing:  " + Clients_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            With oWord
                .Documents.Add()
                .Visible = True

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
                .Selection.PageSetup.LeftMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.RightMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.TopMargin = 36 'InchesToPoints(0.5)
                .Selection.PageSetup.BottomMargin = 36 'InchesToPoints(0.5)
                CurrTable = 0
                For CliKtr = 0 To ds_Clients.Tables(0).Rows.Count - 1 'Do While Not oClients.eof
                    If CurrTable > 0 Then
                        .Selection.InsertBreak(wdPageBreak)
                    End If
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    CurrTable = CurrTable + 1
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, 1, 2) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                    Catch ex As Exception
                    End Try
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(CliKtr)(0).trim + (" " + ds_Clients.Tables(0).Rows(CliKtr)(1)).trim + " " + ds_Clients.Tables(0).Rows(CliKtr)(2).trim)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 18
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    'If ReportForm.reportname.caption = "Behavior Data Form - Non-Targeted" Then
                    If RptName.Trim = "Behavior Data Form - Non-Targeted" Then
                        MyCap = "Behavior Data Form"
                    Else
                        MyCap = RptName.Trim
                    End If
                    .Selection.TypeText(MyCap)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 18
                    .Selection.Font.Bold = 1
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.TypeParagraph()
                    Policy = "Behaviors which put life, health, liberty or property at risk should be noted here.  "
                    If "" <> ds_Clients.Tables(0).Rows(CliKtr)(5).Trim Then
                        Policy = ds_Clients.Tables(0).Rows(CliKtr)(5).Trim
                    End If
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.TypeText(Policy)
                    .Selection.ParagraphFormat.SpaceBefore = 6
                    .Selection.TypeParagraph()
                    .Selection.TypeText("If the behavior is one of these targeted behaviors, note additional info on the sheet provided for it.")
                    .Selection.ParagraphFormat.SpaceBefore = 6
                    .Selection.ParagraphFormat.SpaceAfter = 12
                    .Selection.TypeParagraph()
                    .Selection.ParagraphFormat.SpaceBefore = 0
                    .Selection.ParagraphFormat.SpaceAfter = 6
                    Try
                        BTargets_Cmd.CommandText = "select type from btargets where client_key=" + ds_Clients.Tables(0).Rows(CliKtr)(4).ToString.Trim + " order by type"
                        da_BTargets.SelectCommand = BTargets_Cmd
                        da_BTargets.Fill(ds_BTargets, "BTargets")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BTargets_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    TargCount = ds_BTargets.Tables(0).Rows.Count
                    If TargCount > 0 Then
                        TargRows = Math.Floor((TargCount / 2) + 0.5)
                        z = 1
                        CurrTable = CurrTable + 1
                        Try
                            .ActiveDocument.Tables.Add(.Selection.Range, TargRows, 2) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        Catch ex As Exception
                        End Try
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                        .ActiveDocument.Tables.Item(CurrTable).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                        Dim TargetKtr As Integer
                        For TargetKtr = 0 To ds_BTargets.Tables(0).Rows.Count - 1 'Do While Not oBTargets.eof()
                            .Selection.TypeText(ds_BTargets.Tables(0).Rows(TargetKtr)(0).Trim)
                            .Selection.HomeKey(wdLine, wdExtend)
                            .Selection.Font.Name = "Arial"
                            .Selection.Font.Size = 14
                            .Selection.Font.Bold = 1
                            If z < TargCount Then
                                .Selection.MoveRight(wdCell)
                            End If
                            z = z + 1
                        Next
                    End If
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
                    .Selection.TypeParagraph()
                    CurrTable = CurrTable + 1
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, 18, 5) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                    Catch ex As Exception
                    End Try
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.05, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.9, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 3.27, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 1.58, wdAdjustNone)
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(72 * 0.7, wdAdjustNone)
                    .Selection.Move(wdColumn, -5)
                    .ActiveDocument.Tables.Item(CurrTable).Rows.Height = 72 * 0.4
                    .Selection.ParagraphFormat.SpaceBefore = 9
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.TypeText("Date")
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    .Selection.ParagraphFormat.SpaceBefore = 9
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.TypeText("Time")
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    .Selection.ParagraphFormat.SpaceBefore = 9
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.TypeText("Behavior Noted")
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    .Selection.ParagraphFormat.SpaceBefore = 9
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.TypeText("Count/Duration")
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.Font.Bold = 1
                    .Selection.MoveRight(wdCell)
                    .Selection.ParagraphFormat.SpaceBefore = 9
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.TypeText("Initial")
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 14
                    .Selection.Font.Bold = 1
                    .Selection.MoveDown(wdLine, 18)
                Next
            End With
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
            Try
                Clients_Connection.Close()
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If
    End Sub 'bForm2MSW
    Public Sub bForm2WP(ByRef WhereClause As String)
        GotWord = True
        Dim oq, oqw, oord, oquery, SameTitle, MyCap, Policy As String
        Dim CliKtr, CurrTable, brpct, z, abcFcount, TargCount, TargRows As Integer
        Dim da_Clients As New OdbcDataAdapter
        Dim ds_Clients As New DataSet
        Dim Clients_Connection As New OdbcConnection(strconn)
        Dim Clients_Cmd As OdbcCommand
        Dim da_BTargets As New OdbcDataAdapter
        Dim ds_BTargets As New DataSet
        Dim BTargets_Cmd As OdbcCommand

        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try
        If GotWord Then
            Try
                Clients_Connection.Open()
                Clients_Cmd = Clients_Connection.CreateCommand
                BTargets_Cmd = Clients_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try

            oq = "select clients.fname,clients.mname,clients.lname,clients.clientno,clients.client_key,sysinfo.recordbehv"
            oq = oq + " from clients,sysinfo"
            oq = oq.ToUpper
            oqw = ""
            oord = " order by clients.lname,clients.fname,clients.mname,clients.client_key"
            oord = oord.ToUpper
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord

            Try
                Clients_Cmd.CommandText = oquery
                da_Clients.SelectCommand = Clients_Cmd
                da_Clients.Fill(ds_Clients, "Clients")
            Catch ex As Exception
                MsgBox("Error executing:  " + Clients_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            With oWP
                'DDEExecute(wpddehandle,'MarginTop (MarginWidth: 0.5")')
                'DDEExecute(wpddehandle,'MarginBottom (MarginWidth: 0.5")')
                'DDEExecute(wpddehandle,'MarginLeft (MarginWidth: 0.5")')
                'DDEExecute(wpddehandle,'MarginRight (MarginWidth: 0.5")')
                'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                .MarginTop(0.5 * WPInchesFactor)
                .MarginBottom(0.5 * WPInchesFactor)
                .MarginLeft(0.5 * WPInchesFactor)
                .MarginRight(0.5 * WPInchesFactor)
                .Font("Arial")
                .FontSize = (14 * WPFontFactor)
                For CliKtr = 0 To ds_Clients.Tables(0).Rows.Count - 1 'Do While Not oClients.eof()

                    'DDEExecute(wpddehandle,'TableCreate (Columns: 2; Rows: 1)')
                    'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignFull!)')
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    'DDEExecute(wpddehandle,'Type (Text: "'+trim(oClients.fields("fname").value)+trim(' '+oClients.fields("mname").value)+' '+trim(oClients.fields("lname").value)+'")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    .TableCreate(2, 1) ')
                    .TablePosition(2) '(PositionVal: AlignFull!)')
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                    .Type(ds_Clients.Tables(0).Rows(CliKtr)(0).Trim + (" " + ds_Clients.Tables(0).Rows(CliKtr)(1)).trim + " " + ds_Clients.Tables(0).Rows(CliKtr)(2).Trim)
                    .PosTableTopCellNext() ')
                    If RptName = "Behavior Data Form - Non-Targeted" Then
                        MyCap = "Behavior Data Form"
                    Else
                        MyCap = RptName.Trim
                    End If
                    'DDEExecute(wpddehandle,'Type (Text: "'+trim(mycap)+'")')
                    'DDEExecute(wpddehandle,'Justification (Justification: Right!)')
                    'DDEExecute(wpddehandle,'PosTableBegin ()')
                    'DDEExecute(wpddehandle,'SelectLineDown ()')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightBold!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                    'DDEExecute(wpddehandle,'PosLineEnd ()')
                    '*DDEExecute(wpddehandle,'PosCharNext ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    .Type(MyCap.Trim)
                    .Justification(3) ' (Justification: Right!)')
                    .PosTableBegin() ')
                    .SelectLineDown() ')
                    .Font("Arial")
                    .FontSize = (12 * WPFontFactor)
                    .PosLineEnd() ')
                    .HardReturn() ')
                    .HardReturn() ')
                    Policy = "Behaviors which put life, health, liberty or property at risk should be noted here.  "
                    If "" <> ds_Clients.Tables(0).Rows(CliKtr)(5).Trim Then
                        Policy = ds_Clients.Tables(0).Rows(CliKtr)(5).Trim
                    End If
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    'DDEExecute(wpddehandle,'Type (Text: "'+trim(policy)+'")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    'DDEExecute(wpddehandle,'Type (Text: "If the behavior is one of these targeted behaviors, note additional info on the sheet provided for it.")')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    .Font("Arial")
                    .FontSize = (10 * WPFontFactor)
                    .Type(Policy.Trim)
                    .HardReturn() ')
                    .HardReturn() ')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    .Type("If the behavior is one of these targeted behaviors, note additional info on the sheet provided for it.") ')
                    .HardReturn() ')
                    .HardReturn() ')

                    Try
                        BTargets_Cmd.CommandText = "select type from btargets where client_key=" + ds_Clients.Tables(0).Rows(CliKtr)(4).ToString.Trim + " order by type"
                        da_BTargets.SelectCommand = BTargets_Cmd
                        da_BTargets.Fill(ds_BTargets, "BTargets")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BTargets_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    TargCount = ds_BTargets.Tables(0).Rows.Count
                    TargRows = 0
                    If TargCount > 0 Then
                        TargRows = Math.Floor((TargCount / 2) + 0.5)
                        z = 1
                        'DDEExecute(wpddehandle,'TableCreate (Columns: 2; Rows: '+ltrim(str(targrows))+')')
                        'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignFull!)')
                        'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                        .TableCreate(2, TargRows)
                        .TablePosition(1) '(PositionVal: AlignFull!)')
                        'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                        Dim TargetKtr As Integer
                        For TargetKtr = 0 To ds_BTargets.Tables(0).Rows.Count - 1 'Do While Not oBTargets.eof() 
                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oBTargets.fields("type").value)+'")')
                            .Type(ds_BTargets.Tables(0).Rows(TargetKtr)(0).Trim)
                            If z < (TargRows * 2) Then
                                'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                .PosTableTopCellNext() ')
                            End If
                            z = z + 1
                        Next
                    End If
                    'DDEExecute(wpddehandle,'PosTableBegin ()')
                    .PosTableBegin() ')
                    For z = 1 To TargRows
                        'DDEExecute(wpddehandle,'SelectLineDown ()')
                        .SelectLineDown() ')
                    Next
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightBold!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    'DDEExecute(wpddehandle,'PosLineEnd ()')
                    'DDEExecute(wpddehandle,'PosCharNext ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    'DDEExecute(wpddehandle,'HardReturn ()')
                    .Font("Arial")
                    .FontSize = (10 * WPFontFactor)
                    .PosLineEnd() ')
                    .PosCharNext() ')
                    .HardReturn() ')
                    .HardReturn() ')


                    'DDEExecute(wpddehandle,'TableCreate (Columns: 5; Rows: 18)')
                    'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                    'DDEExecute(wpddehandle,'TableRowHeight (RowHeight: Fixed! Amount: 0.40")')
                    '* set all column widths
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle7!; ResetAttributes: No!; ShowIn60: No!)')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.05")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.94")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.25")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 1.57")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 0.68")')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'PosCharPrevious ()')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightBold!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    'DDEExecute(wpddehandle,'Type (Text: "Date")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Time")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Behavior Noted")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Count/Duration")')
                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                    'DDEExecute(wpddehandle,'Type (Text: "Initial")')
                    'DDEExecute(wpddehandle,'PosTableBegin ()')
                    'DDEExecute(wpddehandle,'SelectLineDown ()')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightBold!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    .TableCreate(5, 18) ')
                    .TablePosition(2) '(PositionVal: AlignLeft!)')
                    .TableRowHeight(0.4 * WPInchesFactor)
                    '* set all column widths
                    'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle7!; ResetAttributes: No!; ShowIn60: No!)')
                    .TableColumnWidth(1.05 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(0.94 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(3.25 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(1.57 * WPInchesFactor)
                    .PosTableTopCellNext() ')
                    .TableColumnWidth(0.68 * WPInchesFactor)
                    .PosCharPrevious() ')
                    .PosCharPrevious() ')
                    .PosCharPrevious() ')
                    .PosCharPrevious() ')
                    .Font("Arial")
                    .FontSize = (10 * WPFontFactor)
                    .Type("Date") ')
                    .PosTableTopCellNext() ')
                    .Type("Time") ')
                    .PosTableTopCellNext() ')
                    .Type("Behavior Noted") ')
                    .PosTableTopCellNext() ')
                    .Type("Count/Duration") ')
                    .PosTableTopCellNext() ')
                    .Type("Initial") ')
                    .PosTableBegin() ')
                    .SelectLineDown() ')
                    .Font("Arial")
                    .FontSize = (10 * WPFontFactor)
                    Dim zrow As Integer
                    For zrow = 1 To 17
                        'DDEExecute(wpddehandle,'PosLineDown ()')
                        'DDEExecute(wpddehandle,'TableRowHeight (RowHeight: Fixed! Amount: 0.40")')
                        .PosLineDown() ')
                        .TableRowHeight(0.4 * WPInchesFactor)
                    Next
                    'DDEExecute(wpddehandle,'PosLineEnd ()')
                    'DDEExecute(wpddehandle,'PosCharNext ()')
                    .PosLineEnd() ')
                    .PosCharNext() ')
                    If Not CliKtr >= ds_Clients.Tables(0).Rows.Count - 1 Then 'oClients.eof Then
                        'DDEExecute(wpddehandle,'HardPageBreak ()')
                        .HardPageBreak() ')
                    End If
                Next

            End With
            Try
                Clients_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub 'bForm2WP
End Module
