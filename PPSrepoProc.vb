Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Module PPSrepoProc
    Public da_FaceSheet As New OdbcDataAdapter
    Public ds_FaceSheet As New DataSet
    Private FaceSheet_Connection As New OdbcConnection(strconn)
    Private FaceSheet_Cmd As OdbcCommand
    Public da_Clients As New OdbcDataAdapter
    Public ds_Clients As New DataSet
    Private Clients_Connection As New OdbcConnection(strconn)
    Private Clients_Cmd As OdbcCommand
    Public ClientsConnectionOpen As Boolean = False
    Public da_RelationInfo As New OdbcDataAdapter
    Public ds_RelationInfo As New DataSet
    Private RelationInfo_Connection As New OdbcConnection(strconn)
    Private RelationInfo_Cmd As OdbcCommand
    Public LoopLimit As Integer
    Public CliKeyKtr As Integer = 0
    Public CliKey As Integer = -9
    Public TableRows As Integer = 5
    Public CurRow As Integer = 0
    Public LoopCount As Integer
    Public oWord As Object
    Public aTabLabels(0, 5) As String
    Public TabCount As Integer = 0
    Public da_Objectiv As New OdbcDataAdapter
    Public ds_Objectiv As New DataSet
    Private Objectiv_Connection As New OdbcConnection(strconn)
    Private Objectiv_Cmd As OdbcCommand
    Public da_Tables As New OdbcDataAdapter
    Public ds_Tables As New DataSet
    Private Tables_Connection As New OdbcConnection(strconn)
    Private Tables_Cmd As OdbcCommand
    Public da_Schedule As New OdbcDataAdapter
    Public ds_Schedule As New DataSet
    Private Schedule_Connection As New OdbcConnection(strconn)
    Private Schedule_Cmd As OdbcCommand
    Public aStraTemp() As String
    Public nbf, nra As Date
    Public SkedDates() As Date
    Public telemen As Integer
    Public RptName2 As String
    Public scalez() As String
    Public numit As Integer = 0


    Public Sub FaceSheet()
        Try
            FaceSheet_Connection.Open()
            FaceSheet_Cmd = FaceSheet_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for FaceSheet report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim sq As String = "select agencyname from sysinfo"
        Try
            FaceSheet_Cmd.CommandText = sq
            da_FaceSheet.SelectCommand = FaceSheet_Cmd
            da_FaceSheet.Fill(ds_FaceSheet, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ReportForm.ClientKey > 0 Then
            LoopLimit = 1
        Else
            Dim aq As String
            If ReportForm.Check9.Checked Then
                aq = "select count(client_key) as clicount from clients"
            Else
                aq = "select count(client_key) as clicount from clients where is_current = 1"
            End If
            aq = aq.ToUpper
            Try
                FaceSheet_Cmd.CommandText = aq
                da_FaceSheet.SelectCommand = FaceSheet_Cmd
                da_FaceSheet.Fill(ds_FaceSheet, "clicount")
            Catch ex As Exception
                MsgBox("Error executing:  " + aq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            LoopLimit = ds_FaceSheet.Tables("clicount").Rows(0)(0)
            Dim bq As String
            If ReportForm.Check9.Checked Then
                bq = "select client_key from clients order by client_key"
            Else
                bq = "select client_key from clients where is_current = 1 order by client_key"
            End If
            Try
                FaceSheet_Cmd.CommandText = bq
                da_FaceSheet.SelectCommand = FaceSheet_Cmd
                da_FaceSheet.Fill(ds_FaceSheet, "clikeys")
            Catch ex As Exception
                MsgBox("Error executing:  " + bq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
        End If
        If wp2use = "WINWORD" Then
            WordFaceSheet()
        Else
            WPFaceSheet()
        End If
        Try
            FaceSheet_Connection.Close()
        Catch ex As Exception
        End Try
        If wp2use = "WINWORD" Then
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
    End Sub 'FaceSheet
    Public Sub WordFaceSheet()
        Dim GotWord As Boolean
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
            MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine")
        End Try
        GotWord = True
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
                '!'	    .TwoPagesOnOne = wdFalse
                '!'	    .BookFoldPrinting = wdFalse
                '!'	    .BookFoldRevPrinting = wdFalse
                '!'	    .BookFoldPrintingSheets = 1
                '!'	    .GutterPos = wdGutterPosLeft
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
            .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
            .Selection.ParagraphFormat.TabStops.ClearAll()
            .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(3.5), wdAlignTabCenter, wdTabLeaderSpaces)
            .Selection.ParagraphFormat.TabStops.Add(InchesToPoints(7.08), wdAlignTabRight, wdTabLeaderSpaces)
            '!'	      .Selection.ParagraphFormat.TabStops(InchesToPoints(6)),.Selection.ParagraphFormat.TabStops.Position(InchesToPoints(7.25))
            '!'	      .Selection.ParagraphFormat.TabStops(InchesToPoints(3)),.Selection.ParagraphFormat.TabStops.Position(InchesToPoints(3.5))
            .Selection.TypeText(vbTab + ds_FaceSheet.Tables("sysinfo").Rows(0)(0) + vbTab + "form# 65")
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab + "Face Sheet")
            .ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
            '!'	      .Selection.PageSetup.LeftMargin = 36 'InchesToPoints(0.5)
            '!'	      .Selection.PageSetup.RightMargin = 36 'InchesToPoints(0.5)
            '!'	      .Selection.PageSetup.TopMargin = 36 'InchesToPoints(0.5)
            '!'	      .Selection.PageSetup.BottomMargin = 36 'InchesToPoints(0.5)
        End With
        If GotWord Then
            For loopcount = 1 To LoopLimit
                If ReportForm.ClientKey < 0 Then
                    CliKey = ds_FaceSheet.Tables("clikeys").Rows(CliKeyKtr)(0)
                    CliKeyKtr = CliKeyKtr + 1
                Else
                    CliKey = ReportForm.ClientKey
                End If
                GetFaceInfo()
                '!'  0. facedate,
                '!'  1. ssn,
                '!'  2. facename,
                '!'  3. medicare,
                '!'  4. medicaid,
                '!'  5. address,
                '!'  6. address2,
                '!'  7. csz,
                '!'  8. county,
                '!'  9. hphone,
                '!' 10. dob,
                '!' 11. sex,
                '!' 12. marital,
                '!' 13. ethnic,
                '!' 14. langspok,
                '!' 15. langus,
                '!' 16. haircolor,
                '!' 17. height,
                '!' 18. eyecolor,
                '!' 19. weight,
                '!' 20. religion,
                '!' 21. idmarks,
                '!' 22. diag,
                '!' 23. allergies,
                '!' 24. admitdate,
                '!' 25. legalcomp,
                '!' 26. dol_adjuca,
                '!' 27. legalcomp,
                '!' 28. age,
                '!' 29. picture,
                '!' 30. pictureext,
                '!' 31. is_uscitz,
                '!' 32. a_num,
                '!' 33. a_numexpdt,
                '!' 34. client_key
                With oWord
                    Dim TempName As String = Path.GetTempPath + "temp_facepic" + ds_Clients.Tables(0).Rows(0)(34).ToString.Trim + "."
                    TempName = TempName + ds_Clients.Tables(0).Rows(0)(30).trim
                    Try
                        'Dim oFileStream As System.IO.FileStream
                        'oFileStream = New System.IO.FileStream(TempName, System.IO.FileMode.Create)
                        'oFileStream.Write(ds_Clients.Tables(0).Rows(0)(29), 0, ds_Clients.Tables(0).Rows(0)(29).length - 1)
                        'oFileStream.Close()
                        'Dim valstr As String = Convert.ToBase64String(ds_Clients.Tables(0).Rows(0)(29))
                        'Dim wc As Boolean = StrToFile(valstr, TempName, eIOtype.Append)
                        Dim ms As New MemoryStream
                        ms.Write(ds_Clients.Tables(0).Rows(0)(29), 0, ds_Clients.Tables(0).Rows(0)(29).length)
                        Dim imager As New Bitmap(ms)
                        imager.Save(TempName)
                        ms.Close()
                    Catch ex As Exception
                        File.Copy("default.bmp", TempName, True)
                    End Try
                    Dim FacePicture As String = TempName
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, 9, 3)
                    Catch ex As Exception
                    End Try
                    If Val(.Application.Version) >= 10.0 Then
                        With .Selection.Tables(1)
                            '!'	        If .Style <> "Table Grid" Then
                            .Style = "Table Grid"
                            '!'	        EndIf
                            .ApplyStyleHeadingRows = wdTrue
                            .ApplyStyleLastRow = wdTrue
                            .ApplyStyleFirstColumn = wdTrue
                            .ApplyStyleLastColumn = wdTrue
                        End With
                    End If
                    .Selection.Cells.SetWidth(InchesToPoints(2), wdAdjustNone)
                    '*      .Selection.Rows.SpaceBetweenColumns(InchesToPoints(0.15))
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(InchesToPoints(2.51), wdAdjustNone)
                    '*      .Selection.Rows.SpaceBetweenColumns(InchesToPoints(0.15))
                    .Selection.Move(wdColumn, 1)
                    .Selection.SelectColumn()
                    '*      .Selection.Cells.HeightRule(wdRow,wdHeightAuto)
                    .Selection.Cells.HeightRule = wdHeightAuto
                    With .Selection.Rows
                        .Alignment = wdAlignRowLeft
                        .AllowBreakAcrossPages = True
                        .SetLeftIndent(InchesToPoints(0), wdAdjustNone)
                    End With
                    .Selection.Cells.SetWidth(InchesToPoints(2.76), wdAdjustNone)
                    '*      .Selection.Rows.SpaceBetweenColumns(InchesToPoints(0.15))
                    .Selection.Collapse(wdCollapseStart)
                    .Selection.Move(wdColumn, -1)
                    .Selection.SelectColumn()
                    .Selection.Cells.SetWidth(InchesToPoints(2.76), wdAdjustNone)
                    '*      .Selection.Rows.SpaceBetweenColumns(InchesToPoints(0.15))
                    .Selection.MoveLeft(wdCharacter, 2)
                    .Selection.MoveDown(wdLine, 8, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.MoveDown(wdLine, 3)
                    .Selection.MoveLeft(wdCharacter, 1)
                    .Selection.MoveRight(wdCharacter, 1)
                    .Selection.InsertRows(3)
                    .Selection.MoveUp(wdLine, 1)
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.MoveRight(wdCharacter, 3, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.MoveRight(wdCharacter, 3, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.MoveRight(wdCharacter, 3, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.MoveUp(wdLine, 3)
                    Try
                        .Selection.InlineShapes.AddPicture(FacePicture, wdFalse, wdTrue)
                        .Selection.MoveLeft(wdCharacter, 1, wdExtend)
                        '*.Selection.MoveUp(wdLine,1,0)  ' not wdExtend)
                        .Selection.InlineShapes(1).Fill.Visible = msoFalse
                        .Selection.InlineShapes(1).Fill.Transparency = 0
                        .Selection.InlineShapes(1).Line.Weight = 0.75
                        .Selection.InlineShapes(1).Line.Transparency = 0
                        .Selection.InlineShapes(1).Line.Visible = msoFalse
                        .Selection.InlineShapes(1).LockAspectRatio = msoTrue
                        Dim hwRatio As Integer = .Selection.InlineShapes(1).Height / .Selection.InlineShapes(1).Width
                        If .Selection.InlineShapes(1).Height > .Selection.InlineShapes(1).Width * 1.5 Then
                            .Selection.InlineShapes(1).Height = 216
                            .Selection.InlineShapes(1).Width = 216 / hwRatio
                        Else
                            .Selection.InlineShapes(1).Height = 144 * hwRatio
                            .Selection.InlineShapes(1).Width = 144
                        End If
                        '*      .Selection.InlineShapes(1).Width(71.3)
                        .Selection.InlineShapes(1).PictureFormat.Brightness = 0.5
                        .Selection.InlineShapes(1).PictureFormat.Contrast = 0.5
                        .Selection.InlineShapes(1).PictureFormat.ColorType = msoPictureAutomatic
                        .Selection.InlineShapes(1).PictureFormat.CropLeft = 0
                        .Selection.InlineShapes(1).PictureFormat.CropRight = 0
                        .Selection.InlineShapes(1).PictureFormat.CropTop = 0
                        .Selection.InlineShapes(1).PictureFormat.CropBottom = 0
                    Catch ex As Exception
                    Finally
                        Kill(TempName)
                    End Try
                    '* line 1
                    '*.Selection.MoveUp(wdLine,4)
                    '*.Selection.MoveRight(wdCharacter,2)
                    .Selection.MoveRight(wdCell, 1, 0)
                    .Selection.TypeText("Face Sheet Review Date: " + ds_Clients.Tables(0).Rows(0)(0).ToString.Trim)
                    .Selection.MoveRight(wdCell, 1, 0)
                    .Selection.TypeText("SS #: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(1).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCharacter, 1)
                    '* line 2
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Name: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(2).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Medicare #: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(3).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 3
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Address: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(5).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Medicaid: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(4).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 4
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText("             " + ds_Clients.Tables(0).Rows(0)(7).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Place of Birth ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(8).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 5
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText("              " + ds_Clients.Tables(0).Rows(0)(6).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Date of Birth ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(10).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 6
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Phone: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(9).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Marital Status: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(12).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    Dim AcrossPageInInches As Integer = .Selection.Information(5) / 72
                    If AcrossPageInInches > 7 Then
                        .Selection.TypeText(Chr(13) + Chr(10) + "Sex: ")
                    Else
                        .Selection.TypeText("  Sex: ")
                    End If
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(11).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 7
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Languages Spoken: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(14).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Race: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(13).ToString.Trim + Chr(13) + Chr(10))
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("Color of Hair: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(16).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    AcrossPageInInches = .Selection.Information(5) / 72
                    If AcrossPageInInches > 6.9 Then
                        .Selection.TypeText(Chr(13) + Chr(10) + "Height: ")
                    Else
                        .Selection.TypeText("  Height: ")
                    End If
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(17).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 8
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("          Understood: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(15).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Color of Eyes: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(18).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    AcrossPageInInches = .Selection.Information(5) / 72
                    If AcrossPageInInches > 6.7 Then
                        .Selection.TypeText(Chr(13) + Chr(10) + "Weight: ")
                    Else
                        .Selection.TypeText("  Weight: ")
                    End If
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(19).ToString.Trim + " lbs")
                    .Selection.Font.Bold = wdFalse
                    '* line 9
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Religious Preference: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(20).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Identifying Marks: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(21).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    '* line 10
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Medical Diag: ")
                    .Selection.Font.Bold = wdTrue
                    Dim mdiag As String = ds_Clients.Tables(0).Rows(0)(22).ToString.Trim
                    mdiag = mdiag.Replace(Chr(13) + Chr(10), ", ")
                    If mdiag.Substring(mdiag.Length - 1, 1) = "," Then
                        mdiag = mdiag.Substring(0, mdiag.Length - 2)
                    End If
                    .Selection.TypeText(mdiag)
                    .Selection.Font.Bold = wdFalse
                    '* line 11
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Psychiatric Diag: ")
                    Dim da_DSM4Diag As New OdbcDataAdapter
                    Dim ds_DSM4Diag As New DataSet
                    Dim tq As String = "select dsm4axis1,dsm4axis2,dsm4axis3,dsm4axis4 from dsm4diag where client_key=" + CliKey.ToString.Trim
                    Try
                        FaceSheet_Cmd.CommandText = tq
                        da_DSM4Diag.SelectCommand = FaceSheet_Cmd
                        da_DSM4Diag.Fill(ds_DSM4Diag, "dsm4diag")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + tq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    Dim x1Diag, x1Diagnoses As String
                    If ds_DSM4Diag.Tables(0).Rows.Count > 0 Then 'Case  not  oDSM4Diag.Eof
                        x1Diag = ds_DSM4Diag.Tables(0).Rows(0)(0) '.Fields("dsm4axis1").Value
                        x1Diagnoses = ""
                        Dim mojo As Integer
                        Dim mojoTop As Integer = memlines(x1Diag)
                        Dim ThisLine As String
                        For mojo = 0 To mojoTop
                            ThisLine = mline(x1Diag, mojo).Trim
                            If ThisLine.Length > 0 Then
                                x1Diagnoses = x1Diagnoses + ThisLine
                                If mojo < mojoTop Then
                                    x1Diagnoses = x1Diagnoses + ", "
                                End If
                            End If
                        Next
                        ''!'	      x2diag=oDSM4Diag.fields("dsm4axis2").value
                        ''!'	      x2diagnoses=""
                        ''!'	      for mojo=1 to memlines(x2diag)
                        ''!'	        if len(trim(mline(x2diag,mojo)))>0
                        ''!'	          x2diagnoses=x2diagnoses+trim(mline(x2diag,mojo))
                        ''!'	          if mojo<memlines(x2diag)
                        ''!'	            x2diagnoses=x2diagnoses+", "
                        ''!'	          endif
                        ''!'	        endif
                        ''!'	      next
                        ''!'	      x4diag=oDSM4Diag.fields("dsm4axis4").value
                        ''!'	      x4diagnoses=""
                        ''!'	      for mojo = 1 to memlines(x4diag)
                        ''!'	        if len(trim(mline(x4diag,mojo)))>0
                        ''!'	          x4diagnoses=x4diagnoses+trim(mline(x4diag,mojo))
                        ''!'	          if mojo<memlines(x4diag)
                        ''!'	            x4diagnoses=x4diagnoses+", "
                        ''!'	          endif
                        ''!'	        endif
                        ''!'	      next
                    Else
                        x1Diagnoses = ""
                    End If
                    '!'	      dsmdiag=trim(iif(len(x1diagnoses)>0,x1diagnoses,"")+iif(len(x2diagnoses)>0,", "+x2diagnoses,"")+iif(len(x4diagnoses)>0,", "+x4diagnoses,""))
                    '!'	      dsmdiag=trim(iif(len(x1diagnoses)>0,x1diagnoses,"")+iif(len(x2diagnoses)>0,", "+x2diagnoses,""))
                    Dim dsmdiag As String = IIf(x1Diagnoses.Trim.Length > 0, x1Diagnoses.Trim, "none")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(dsmdiag)
                    .Selection.Font.Bold = wdFalse
                    '* line 12
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("Allergies: ")
                    .Selection.Font.Bold = wdTrue
                    Dim mallergies As String = ds_Clients.Tables(0).Rows(0)(23).ToString.Trim
                    mallergies = mallergies.Trim.Replace(Chr(13) + Chr(10), ", ")
                    If mallergies.Substring(mallergies.Length - 1, 1) = "," Then
                        mallergies = mallergies.Substring(0, mallergies.Length - 2)
                    End If
                    .Selection.TypeText(mallergies)
                    .Selection.Font.Bold = wdFalse
                    '* Set up second table
                    .Selection.MoveDown(wdLine, 1)
                    .Selection.TypeParagraph()
                    If Val(.Application.Version) >= 10.0 Then
                        Try
                            .ActiveDocument.Tables.Add(.Selection.Range, 5, 2, wdWord9TableBehavior, wdAutoFitFixed)
                        Catch ex As Exception
                        End Try
                    Else
                        Try
                            .ActiveDocument.Tables.Add(.Selection.Range, 5, 2)
                        Catch ex As Exception
                        End Try
                    End If
                    If Val(.Application.Version) > 9.0 Then
                        With .Selection.Tables(1)
                            '!'	        If .Style <> "Table Grid" Then
                            .Style = "Table Grid"
                            '!'	        EndIf
                            .ApplyStyleHeadingRows = wdTrue
                            .ApplyStyleLastRow = wdTrue
                            .ApplyStyleFirstColumn = wdTrue
                            .ApplyStyleLastColumn = wdTrue
                        End With
                    End If
                    .Selection.Tables(1).Columns(2).SetWidth(266, wdAdjustNone)
                    '* line 13
                    CurRow = CurRow + 1
                    .Selection.TypeText("Date of Admission" + IIf(ds_FaceSheet.Tables("sysinfo").Rows(0)(0).toLower.trim = "sunrise", " to Sunrise: ", ": "))
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(24).ToString.Trim)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.MoveRight(wdCell)
                    '* line 14
                    CurRow = CurRow + 1
                    .Selection.TypeText("Legal Status: ")
                    .Selection.Font.Bold = wdTrue
                    If ds_Clients.Tables(0).Rows(0)(25) And ds_Clients.Tables(0).Rows(0)(28) > 17 Then
                        .Selection.TypeText("Competent Adult")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) And ds_Clients.Tables(0).Rows(0)(28) < 18 Then
                        .Selection.TypeText("Competent Minor")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) = False And ds_Clients.Tables(0).Rows(0)(28) > 17 Then
                        .Selection.TypeText("Incompetent Adult")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) = False And ds_Clients.Tables(0).Rows(0)(28) < 18 Then
                        .Selection.TypeText("Incompetent Minor")
                    End If
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    .Selection.TypeText("US Citizen: ")
                    .Selection.Font.Bold = wdTrue
                    If ds_Clients.Tables(0).Rows(0)(31) = True Then
                        .Selection.TypeText("Yes   ")
                        .Selection.Font.Bold = wdFalse
                    Else
                        .Selection.TypeText("No   ")
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Alien Reg.# ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(32).ToString.Trim)
                        .Selection.Font.Bold = wdFalse
                    End If
                    .Selection.MoveRight(wdCell)
                    '* line 15
                    CurRow = CurRow + 1
                    .Selection.TypeText("Date of Adjudication, if applicable: ")
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(IIf(ds_Clients.Tables(0).Rows(0)(26) = #1/1/1900#, "N/A", ds_Clients.Tables(0).Rows(0)(26).ToString.Trim))
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)
                    If ds_Clients.Tables(0).Rows(0)(31) = False Then
                        .Selection.TypeText("AR# Exp. Date:")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_Clients.Tables(0).Rows(0)(33).ToString.Trim)
                        .Selection.Font.Bold = wdFalse
                    End If
                    .Selection.MoveRight(wdCell)
                    '*line 16
                    CurRow = CurRow + 1
                    .Selection.MoveRight(wdCharacter, 3, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.TypeText("Sources of Support: ")
                    Dim da_Supinfo As New OdbcDataAdapter
                    Dim ds_Supinfo As New DataSet
                    Dim sq As String = "select title from enroll where client_key = " + CliKey.ToString.Trim
                    Try
                        FaceSheet_Cmd.CommandText = sq
                        da_Supinfo.SelectCommand = FaceSheet_Cmd
                        da_Supinfo.Fill(ds_Supinfo, "supinfo")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    Dim Supports As String = ""
                    If ds_Supinfo.Tables(0).Rows.Count > 0 Then 'Not oSupinfo.Eof Then
                        Dim burt As Integer
                        For burt = 0 To ds_Supinfo.Tables(0).Rows.Count - 1 'Do While Not oSupinfo.Eof
                            Supports = Supports + ds_Supinfo.Tables(0).Rows(burt)(0).Trim
                            If burt < ds_Supinfo.Tables(0).Rows.Count - 1 Then
                                Supports = Supports + ", "
                            End If
                        Next
                    End If
                    ds_Supinfo.Clear()
                    ds_Supinfo.Dispose()
                    da_Supinfo.Dispose()
                    .Selection.Font.Bold = wdTrue
                    .Selection.TypeText(Supports)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCell)

                    GetContactInfo()
                    '* line 17
                    TableRows = TableRows + 1
                    CurRow = CurRow + 1
                    .Selection.Font.Bold = wdFalse
                    If ds_RelationInfo.Tables("father").Rows.Count > 0 Then ' not  oFatherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.TypeText("FATHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("father").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("father").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("father").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("father").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("father").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("father").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("father").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("father").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("father").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("father").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("father").Rows(0)(6))
                        End If
                    ElseIf ds_RelationInfo.Tables("stepfather").Rows.Count > 0 Then '  not  oSFatherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.TypeText("STEPFATHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("stepfather").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("stepfather").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("stepfather").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("stepfather").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("stepfather").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("stepfather").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("stepfather").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("stepfather").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("stepfather").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("stepfather").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("stepfather").Rows(0)(6))
                        End If
                    Else
                        .Selection.TypeText("FATHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText("UNKNOWN")
                    End If
                    .Selection.MoveRight(wdCell)
                    If ds_RelationInfo.Tables("mother").Rows.Count > 0 Then '  not  oMotherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("MOTHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("mother").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("mother").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("mother").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("mother").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("mother").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("mother").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("mother").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("mother").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("mother").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("mother").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("mother").Rows(0)(6))
                        End If
                    ElseIf ds_RelationInfo.Tables("stepmother").Rows.Count > 0 Then ' not  oSMotherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("STEPMOTHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("stepmother").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("stepmother").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("stepmother").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("stepmother").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("stepmother").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("stepmother").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("stepmother").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("stepmother").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("stepmother").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("stepmother").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("stepmother").Rows(0)(6))
                        End If
                    Else
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("MOTHER: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText("UNKNOWN")
                        .Selection.Font.Bold = wdFalse
                    End If
                    .Selection.MoveRight(wdCell)
                    '* line 18
                    TableRows = TableRows + 1
                    CurRow = CurRow + 1
                    If ds_RelationInfo.Tables("emergency").Rows.Count > 0 Then ' not  oEmerinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("EMERGENCY CONTACT: " + Chr(13) + Chr(10) + "Name: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("emergency").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("emergency").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("emergency").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("emergency").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("emergency").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("emergency").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(6))
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(" Relationship: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(7))
                        Else
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Relationship: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("emergency").Rows(0)(7))
                        End If
                    Else
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("EMERGENCY CONTACT: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(" UNKNOWN")
                        .Selection.Font.Bold = wdFalse
                    End If
                    .Selection.MoveRight(wdCell)
                    If ds_RelationInfo.Tables("guardian").Rows.Count > 0 Then '  not  oGuardianinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("GUARDIAN: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("guardian").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("guardian").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("guardian").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("guardian").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("guardian").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Hm Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("guardian").Rows(0)(4).Trim Then
                            .Selection.TypeText("N/A" + Chr(13) + Chr(10))
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("guardian").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("  Wk Ph: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("guardian").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("guardian").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("guardian").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("guardian").Rows(0)(6))
                        End If
                    Else
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("GUARDIAN: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText("UNKNOWN")
                        .Selection.Font.Bold = wdFalse
                    End If
                    .Selection.MoveRight(wdCell)
                    '* line 19
                    TableRows = TableRows + 1
                    CurRow = CurRow + 1
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("SUP COORD: ")
                    .Selection.Font.Bold = wdTrue
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("supcoord").Rows.Count = 0 Then 'oSupcoordinfo.Eof Then
                        .Selection.TypeText("N/A")
                    Else
                        .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("supcoord").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("supcoord").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("supcoord").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(4).Trim Then
                            .Selection.TypeText("Hm Ph: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(4))
                        End If
                        .Selection.Font.Bold = wdFalse
                        If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(4).Trim Then
                            .Selection.TypeText("  Wk Ph: ")
                        Else
                            .Selection.TypeText("Wk Ph: ")
                        End If
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("supcoord").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("supcoord").Rows(0)(6).Trim Then
                            If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(4).Trim Then
                                .Selection.Font.Bold = wdFalse
                                .Selection.TypeText(Chr(13) + Chr(10) + "Pager: ")
                                .Selection.Font.Bold = wdTrue
                                .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(6))
                            Else
                                .Selection.Font.Bold = wdFalse
                                .Selection.TypeText("  Pager: ")
                                .Selection.Font.Bold = wdTrue
                                .Selection.TypeText(ds_RelationInfo.Tables("supcoord").Rows(0)(6))
                            End If
                        End If
                    End If
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdFalse
                    '0. title, 
                    '1. provider, 
                    '2. notes as address, 
                    '3. code1 as contact, 
                    '4. code2 as phone 
                    If ds_RelationInfo.Tables("daysupports").Rows.Count > 0 Then 'If Not oOSupinfo.Eof Then
                        .Selection.TypeText("DAY SUPPORTS: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("daysupports").Rows(0)(0).Trim + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        Dim mojo As Integer
                        Dim mojoStr As String
                        For mojo = 1 To memlines(ds_RelationInfo.Tables("daysupports").Rows(0)(1))
                            mojoStr = mline(ds_RelationInfo.Tables("daysupports").Rows(0)(1), mojo - 1)
                            If mojoStr.Trim.Length > 0 Then
                                If mojo = 1 Then
                                    .Selection.TypeText(mojoStr.Trim + Chr(13) + Chr(10))
                                Else
                                    .Selection.TypeText("              " + mojoStr.Trim + Chr(13) + Chr(10))
                                End If
                            End If
                        Next
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Contact: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("daysupports").Rows(0)(3).Trim + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Phone: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("daysupports").Rows(0)(4).Trim)
                    End If
                    .Selection.MoveRight(wdCell)
                    '*line 20
                    TableRows = TableRows + 1
                    CurRow = CurRow + 1
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("DOCTOR: ")
                    .Selection.Font.Bold = wdTrue
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("doctor").Rows.Count = 0 Then 'oDrdinfo.Eof Then
                        .Selection.TypeText("N/A")
                    Else
                        .Selection.TypeText(ds_RelationInfo.Tables("doctor").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("doctor").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("doctor").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("doctor").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("doctor").Rows(0)(3) + Chr(13) + Chr(10))
                        '!'	          if not ""=oDrdinfo.fields("hphone").value
                        '!'	            .Selection.Font.Bold = wdFalse
                        '!'	            .Selection.TypeText("Hm Ph: ")
                        '!'	            .Selection.Font.Bold = wdTrue
                        '!'	            .Selection.TypeText(oDrdinfo.fields("hphone").value)
                        '!'	          endif
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Phone: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("doctor").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("doctor").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("doctor").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText("  Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("doctor").Rows(0)(6))
                        End If
                    End If
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("DENTIST: ")
                    .Selection.Font.Bold = wdTrue
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("dentist").Rows.Count = 0 Then 'oDentinfo.Eof Then
                        .Selection.TypeText("N/A")
                    Else
                        .Selection.TypeText(ds_RelationInfo.Tables("dentist").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("dentist").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("dentist").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("dentist").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("dentist").Rows(0)(3) + Chr(13) + Chr(10))
                        '!'	          if not ""=oDentinfo.fields("hphone").value
                        '!'	            .Selection.Font.Bold = wdFalse
                        '!'	            .Selection.TypeText("Hm Ph: ")
                        '!'	            .Selection.Font.Bold = wdTrue
                        '!'	            .Selection.TypeText(oDentinfo.fields("hphone").value)
                        '!'	          endif
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Phone: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("dentist").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("dentist").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("dentist").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText("  Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("dentist").Rows(0)(6))
                        End If
                    End If
                    .Selection.MoveRight(wdCell)
                    '* line 21
                    TableRows = TableRows + 1
                    CurRow = CurRow + 1
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("PSYCHIATRIST: ")
                    .Selection.Font.Bold = wdTrue
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("psyinfo").Rows.Count = 0 Then 'oPsyinfo.Eof Then
                        .Selection.TypeText("N/A")
                    Else
                        .Selection.TypeText(ds_RelationInfo.Tables("psyinfo").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("psyinfo").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("psyinfo").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("psyinfo").Rows(0)(3) + Chr(13) + Chr(10))
                        '!'	          if not ""=oPsyinfo.fields("hphone").value
                        '!'	            .Selection.Font.Bold = wdFalse
                        '!'	            .Selection.TypeText("Hm Ph: ")
                        '!'	            .Selection.Font.Bold = wdTrue
                        '!'	            .Selection.TypeText(oPsyinfo.fields("hphone").value)
                        '!'	          endif
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Phone: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("psyinfo").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText("  Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("psyinfo").Rows(0)(6))
                        End If
                    End If
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdFalse
                    .Selection.TypeText("HOSPITAL PREF: ")
                    .Selection.Font.Bold = wdTrue
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("hospital").Rows.Count = 0 Then 'oHospinfo.Eof Then
                        .Selection.TypeText("N/A")
                    Else
                        .Selection.TypeText(ds_RelationInfo.Tables("hospital").Rows(0)(0) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Address: ")
                        .Selection.Font.Bold = wdTrue
                        .Selection.TypeText(ds_RelationInfo.Tables("hospital").Rows(0)(1).Trim + Chr(13) + Chr(10))
                        If Not "" = ds_RelationInfo.Tables("hospital").Rows(0)(2).Trim Then
                            .Selection.TypeText("              " + ds_RelationInfo.Tables("hospital").Rows(0)(2).Trim + Chr(13) + Chr(10))
                        End If
                        .Selection.TypeText("              " + ds_RelationInfo.Tables("hospital").Rows(0)(3) + Chr(13) + Chr(10))
                        .Selection.Font.Bold = wdFalse
                        .Selection.TypeText("Phone: ")
                        .Selection.Font.Bold = wdTrue
                        If "" = ds_RelationInfo.Tables("hospital").Rows(0)(5).Trim Then
                            .Selection.TypeText("N/A")
                        Else
                            .Selection.TypeText(ds_RelationInfo.Tables("hospital").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("hospital").Rows(0)(6).Trim Then
                            .Selection.Font.Bold = wdFalse
                            .Selection.TypeText("  Pager: ")
                            .Selection.Font.Bold = wdTrue
                            .Selection.TypeText(ds_RelationInfo.Tables("hospital").Rows(0)(6))
                        End If
                    End If
                    .Selection.MoveRight(wdCell)
                    .Selection.Font.Bold = wdFalse
                    .Selection.MoveRight(wdCharacter, 3, wdExtend)
                    .Selection.Cells.Merge()
                    .Selection.TypeText("OTHER: ")
                End With
                If CurRow < TableRows Then
                    oWord.Selection.MoveDown(wdLine, (TableRows - CurRow) + 1)
                End If
                If LoopCount < LoopLimit Then
                    oWord.Selection.InsertBreak(wdPageBreak)
                End If
                ds_RelationInfo.Clear()
            Next
        End If
    End Sub 'WordFaceSheet

    Public Sub WPFaceSheet()
        Dim oWP As Object
        Dim GotWord As Boolean = False
        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try
        If GotWord Then
            oWP.AppMaximize()
            Dim inchesfactor As Integer = 1200
            Dim fontfactor As Integer = 16.66
            With oWP
                .Font("Arial")
                .FontSize = (14 * fontfactor)
                .MarginTop(0.5 * inchesfactor)
                .MarginBottom(0.55 * inchesfactor)
                .MarginLeft(0.5 * inchesfactor)
                .MarginRight(0.5 * inchesfactor)

                .Justification(2)
                .Type(ds_FaceSheet.Tables("sysinfo").Rows(0)(0).Trim)
                .HardReturn()
                .Type("Face Sheet")
                .HardReturn()
                .Justification(0)
                .FontSize = (10 * fontfactor)
                .HardReturn()
                .PosLineUp()
                .TableDragToCreate(0)
                .TableCreate(3, 9)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * inchesfactor)
                .TableRowMarginBottom(0.025 * inchesfactor)
                Dim z As Integer
                For z = 1 To 9
                    .PosLineDown()
                Next
                .TableDragToCreate(0)
                .TableCreate(1, 3)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * inchesfactor)
                .TableRowMarginBottom(0.025 * inchesfactor)
                For z = 1 To 3
                    .PosLineDown()
                Next
                .HardReturn()
                .TableDragToCreate(0)
                .TableCreate(2, 10)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * inchesfactor)
                .TableRowMarginBottom(0.025 * inchesfactor)
                For z = 1 To 13
                    .PosLineUp()
                Next
                .SelectOn(1)
                .SelectLineDown()
                For z = 1 To 7
                    .PosTableCellDown()
                Next
                .TableJoinCells()
                For LoopCount = 1 To LoopLimit
                    If ReportForm.ClientKey < 0 Then
                        CliKey = ds_FaceSheet.Tables("clikeys").Rows(CliKeyKtr)(0)
                        CliKeyKtr = CliKeyKtr + 1
                    Else
                        CliKey = ReportForm.ClientKey
                    End If
                    GetFaceInfo()
                    Dim TempName As String = Path.GetTempPath + "temp_facepic" + ds_Clients.Tables(0).Rows(0)(34).ToString.Trim + "."
                    TempName = TempName + ds_Clients.Tables(0).Rows(0)(30).trim
                    Try
                        Dim ms As New MemoryStream
                        ms.Write(ds_Clients.Tables(0).Rows(0)(29), 0, ds_Clients.Tables(0).Rows(0)(29).length)
                        Dim imager As New Bitmap(ms)
                        imager.Save(TempName)
                        ms.Close()
                    Catch ex As Exception
                        File.Copy("default.bmp", TempName, True)
                    End Try
                    Dim FacePicture As String = TempName
                    .BoxCreate("I&mage")
                    .BoxContentType(3)
                    .BoxImageRetrieve(1, FacePicture)
                    .BoxUpdateDisplay()
                    Dim bh As Integer = .envBoxHeight
                    Dim bw As Integer = .envBoxWidth
                    Dim hwRatio As Integer = .envBoxHeight / (.envBoxWidth / inchesfactor)
                    If .envBoxHeight > (.envBoxWidth / inchesfactor) * 1.5 Then
                        .BoxHeight = 3
                        .BoxWidth = Int((3 * inchesfactor) / hwRatio)
                        '!'	      .BoxHeight=216*inchesfactor
                        '!'	      .BoxWidth=(216*inchesfactor)/hwRatio
                    Else
                        .BoxHeight = Int(2 * hwRatio)
                        .BoxWidth = Int(2 * inchesfactor)
                        '!'	      .BoxHeight=(144*inchesfactor)*hwRatio
                        '!'	      .BoxWidth=144*inchesfactor
                    End If
                    .BoxHorizontalPosition = 0.6 * inchesfactor
                    '!'	      .Selection.InlineShapes(1).PictureFormat.Brightness = 0.5
                    '!'	      .Selection.InlineShapes(1).PictureFormat.Contrast = 0.5
                    '!'	      .Selection.InlineShapes(1).PictureFormat.ColorType = msoPictureAutomatic
                    '!'	      .Selection.InlineShapes(1).PictureFormat.CropLeft = 0
                    '!'	      .Selection.InlineShapes(1).PictureFormat.CropRight = 0
                    '!'	      .Selection.InlineShapes(1).PictureFormat.CropTop = 0
                    '!'	      .Selection.InlineShapes(1).PictureFormat.CropBottom = 0
                    .Type(" ")
                    .PosCharNext()
                    '* line 1
                    .Type("Face Sheet Review Date: " + ds_Clients.Tables(0).Rows(0)(0).ToString.Trim)
                    .PosCharNext()
                    .Type("SS #: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(1).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 2
                    .Type("Name: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(2).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Medicare #: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(3).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 3
                    .Type("Address: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(5).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Medicaid: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(4).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 4
                    .BoldKey()
                    .Type("             " + ds_Clients.Tables(0).Rows(0)(7).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Place of Birth ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(8).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 5
                    .PosCharNext()
                    .BoldKey()
                    .Type("              " + ds_Clients.Tables(0).Rows(0)(6).ToString.Trim)
                    .BoldKey()
                    .Type("Date of Birth ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(10).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 6
                    .Type("Phone: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(9).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Marital Status: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(12).ToString.Trim)
                    .BoldKey()
                    .HardReturn()
                    Dim AcrossPageInInches As Integer = .envPosition / inchesfactor
                    If AcrossPageInInches > 7 Then
                        .HardReturn()
                    End If
                    .Type("  Sex: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(11).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    '* line 7
                    .Type("Languages Spoken: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(14).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Race: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(13).ToString.Trim)
                    .BoldKey()
                    .HardReturn()
                    .Type("Color of Hair: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(16).ToString.Trim)
                    .BoldKey()
                    AcrossPageInInches = .envPosition / inchesfactor
                    If AcrossPageInInches > 6.9 Then
                        .HardReturn()
                    End If
                    .Type("Height: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(17).ToString.Trim)
                    .Type(Chr(34))
                    .BoldKey()
                    .PosCharNext()
                    '* line 8
                    .Type("          Understood: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(15).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Color of Eyes: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(18).ToString.Trim)
                    .BoldKey()
                    AcrossPageInInches = .envPosition / inchesfactor
                    If AcrossPageInInches > 6.7 Then
                        .HardReturn()
                    End If
                    .Type("  Weight: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(19).ToString.Trim + " lbs")
                    .BoldKey()
                    .PosCharNext()
                    '* line 9
                    .Type("Religious Preference: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(20).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .Type("Identifying Marks: ")
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(21).ToString.Trim)
                    .BoldKey()
                    .PosLineDown()
                    '* line 10
                    .Type("Medical Diag: ")
                    .BoldKey()
                    Dim mdiag As String = ds_Clients.Tables(0).Rows(0)(22).ToString.Trim
                    mdiag = mdiag.Replace(Chr(13) + Chr(10), ", ")
                    If mdiag.Substring(mdiag.Length - 1, 1) = "," Then
                        mdiag = mdiag.Substring(0, mdiag.Length - 2)
                    End If
                    .Type(mdiag)
                    .BoldKey()
                    .PosCharNext()
                    '* line 11
                    .Type("Psychiatric Diag: ")
                    .BoldKey()
                    Dim da_DSM4Diag As New OdbcDataAdapter
                    Dim ds_DSM4Diag As New DataSet
                    Dim tq As String = "select dsm4axis1,dsm4axis2,dsm4axis3,dsm4axis4 from dsm4diag where client_key=" + CliKey.ToString.Trim
                    Try
                        FaceSheet_Cmd.CommandText = tq
                        da_DSM4Diag.SelectCommand = FaceSheet_Cmd
                        da_DSM4Diag.Fill(ds_DSM4Diag, "dsm4diag")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + tq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    Dim x1Diag, x1Diagnoses As String
                    If ds_DSM4Diag.Tables(0).Rows.Count > 0 Then 'Case  not  oDSM4Diag.Eof
                        x1Diag = ds_DSM4Diag.Tables(0).Rows(0)(0) '.Fields("dsm4axis1").Value
                        x1Diagnoses = ""
                        Dim mojo As Integer
                        Dim mojoTop As Integer = memlines(x1Diag)
                        Dim ThisLine As String
                        For mojo = 0 To mojoTop
                            ThisLine = mline(x1Diag, mojo).Trim
                            If ThisLine.Length > 0 Then
                                x1Diagnoses = x1Diagnoses + ThisLine
                                If mojo < mojoTop Then
                                    x1Diagnoses = x1Diagnoses + ", "
                                End If
                            End If
                        Next
                        ''!'	      x2diag=oDSM4Diag.fields("dsm4axis2").value
                        ''!'	      x2diagnoses=""
                        ''!'	      for mojo=1 to memlines(x2diag)
                        ''!'	        if len(trim(mline(x2diag,mojo)))>0
                        ''!'	          x2diagnoses=x2diagnoses+trim(mline(x2diag,mojo))
                        ''!'	          if mojo<memlines(x2diag)
                        ''!'	            x2diagnoses=x2diagnoses+", "
                        ''!'	          endif
                        ''!'	        endif
                        ''!'	      next
                        ''!'	      x4diag=oDSM4Diag.fields("dsm4axis4").value
                        ''!'	      x4diagnoses=""
                        ''!'	      for mojo = 1 to memlines(x4diag)
                        ''!'	        if len(trim(mline(x4diag,mojo)))>0
                        ''!'	          x4diagnoses=x4diagnoses+trim(mline(x4diag,mojo))
                        ''!'	          if mojo<memlines(x4diag)
                        ''!'	            x4diagnoses=x4diagnoses+", "
                        ''!'	          endif
                        ''!'	        endif
                        ''!'	      next
                    Else
                        x1Diagnoses = ""
                    End If
                    '!'	      dsmdiag=trim(iif(len(x1diagnoses)>0,x1diagnoses,"")+iif(len(x2diagnoses)>0,", "+x2diagnoses,"")+iif(len(x4diagnoses)>0,", "+x4diagnoses,""))
                    '!'	      dsmdiag=trim(iif(len(x1diagnoses)>0,x1diagnoses,"")+iif(len(x2diagnoses)>0,", "+x2diagnoses,""))
                    Dim dsmdiag As String = IIf(x1Diagnoses.Trim.Length > 0, x1Diagnoses.Trim, "none")
                    .Type(dsmdiag)
                    .BoldKey()
                    .PosCharNext()
                    '* line 12
                    .Type("Allergies: ")
                    .BoldKey()
                    Dim mallergies As String = ds_Clients.Tables(0).Rows(0)(23).ToString.Trim
                    mallergies = mallergies.Trim.Replace(Chr(13) + Chr(10), ", ")
                    If mallergies.Substring(mallergies.Length - 1, 1) = "," Then
                        mallergies = mallergies.Substring(0, mallergies.Length - 2)
                    End If
                    .Type(mallergies)
                    .BoldKey()
                    .PosLineDown()
                    .PosLineDown()
                    '* line 13
                    '*    currow=currow+1
                    .Type("Date of Admission" + IIf(ds_FaceSheet.Tables("sysinfo").Rows(0)(0).toLower.trim = "sunrise", " to Sunrise: ", ": "))
                    .BoldKey()
                    .Type(ds_Clients.Tables(0).Rows(0)(24).ToString.Trim)
                    .BoldKey()
                    .PosCharNext()
                    .PosCharNext()
                    '* line 14
                    '*    currow=currow+1
                    .Type("Legal Status: ")
                    .BoldKey()
                    If ds_Clients.Tables(0).Rows(0)(25) And ds_Clients.Tables(0).Rows(0)(28) > 17 Then
                        .Type("Competent Adult")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) And ds_Clients.Tables(0).Rows(0)(28) < 18 Then
                        .Type("Competent Minor")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) = False And ds_Clients.Tables(0).Rows(0)(28) > 17 Then
                        .Type("Incompetent Adult")
                    ElseIf ds_Clients.Tables(0).Rows(0)(25) = False And ds_Clients.Tables(0).Rows(0)(28) < 18 Then
                        .Type("Incompetent Minor")
                    End If
                    .BoldKey()
                    .PosCharNext()
                    .Type("US Citizen: ")
                    .BoldKey()
                    If ds_Clients.Tables(0).Rows(0)(31) = True Then
                        .Type("Yes   ")
                        .BoldKey()
                    Else
                        .Type("No   ")
                        .BoldKey()
                        .Type("Alien Reg.# ")
                        .BoldKey()
                        .Type(ds_Clients.Tables(0).Rows(0)(32).ToString.Trim)
                        .BoldKey()
                    End If
                    .PosCharNext()
                    '* line 15
                    '*    currow=currow+1
                    .Type("Date of Adjudication, if applicable: ")
                    .BoldKey()
                    .Type(IIf(ds_Clients.Tables(0).Rows(0)(26) = #1/1/1900#, "N/A", ds_Clients.Tables(0).Rows(0)(26).ToString.Trim))
                    .BoldKey()
                    .PosCharNext()
                    If ds_Clients.Tables(0).Rows(0)(31) = False Then
                        .Type("AR# Exp. Date:")
                        .BoldKey()
                        .Type(ds_Clients.Tables(0).Rows(0)(33).ToString.Trim)
                        .BoldKey()
                    End If
                    .PosCharNext()
                    '*line 16
                    '*    currow=currow+1
                    .SelectCharNext()
                    .TableJoinCells()
                    .Type("Sources of Support: ")
                    Dim da_Supinfo As New OdbcDataAdapter
                    Dim ds_Supinfo As New DataSet
                    Dim sq As String = "select title from enroll where client_key = " + CliKey.ToString.Trim
                    Try
                        FaceSheet_Cmd.CommandText = sq
                        da_Supinfo.SelectCommand = FaceSheet_Cmd
                        da_Supinfo.Fill(ds_Supinfo, "supinfo")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    Dim Supports As String = ""
                    If ds_Supinfo.Tables(0).Rows.Count > 0 Then 'Not oSupinfo.Eof Then
                        Dim burt As Integer
                        For burt = 0 To ds_Supinfo.Tables(0).Rows.Count - 1 'Do While Not oSupinfo.Eof
                            Supports = Supports + ds_Supinfo.Tables(0).Rows(burt)(0).Trim
                            If burt < ds_Supinfo.Tables(0).Rows.Count - 1 Then
                                Supports = Supports + ", "
                            End If
                        Next
                    End If
                    ds_Supinfo.Clear()
                    ds_Supinfo.Dispose()
                    da_Supinfo.Dispose()
                    .BoldKey()
                    .Type(Supports)
                    .BoldKey()
                    .PosCharNext()

                    GetContactInfo()
                    '* line 17
                    '*        .ActiveDocument.Tables.Add(.Selection.Range,1,2,wdWord9TableBehavior,wdAutoFitFixed)
                    '*    tablerows=tablerows+1
                    '*    currow=currow+1
                    .BoldKey()
                    If ds_RelationInfo.Tables("father").Rows.Count > 0 Then ' not  oFatherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Type("FATHER: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("father").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("father").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("father").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("father").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("father").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("father").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("father").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("father").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("father").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("father").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("father").Rows(0)(6))
                        End If
                    ElseIf ds_RelationInfo.Tables("stepfather").Rows.Count > 0 Then '  not  oSFatherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .Type("STEPFATHER: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("stepfather").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("stepfather").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("stepfather").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("stepfather").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("stepfather").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("stepfather").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("stepfather").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("stepfather").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("stepfather").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("stepfather").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("stepfather").Rows(0)(6))
                        End If
                    Else
                        .Type("FATHER: ")
                        .BoldKey()
                        .Type("UNKNOWN")
                    End If
                    .PosCharNext()
                    If ds_RelationInfo.Tables("mother").Rows.Count > 0 Then '  not  oMotherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .BoldKey()
                        .Type("MOTHER: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("mother").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("mother").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("mother").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("mother").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("mother").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("mother").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("mother").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("mother").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("mother").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("mother").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("mother").Rows(0)(6))
                        End If
                    ElseIf ds_RelationInfo.Tables("stepmother").Rows.Count > 0 Then ' not  oSMotherinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .BoldKey()
                        .Type("STEPMOTHER: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("stepmother").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("stepmother").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("stepmother").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("stepmother").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("stepmother").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("stepmother").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("stepmother").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("stepmother").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("stepmother").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("stepmother").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("stepmother").Rows(0)(6))
                        End If
                    Else
                        .BoldKey()
                        .Type("MOTHER: ")
                        .BoldKey()
                        .Type("UNKNOWN")
                        .BoldKey()
                    End If
                    .PosCharNext()
                    '* line 18
                    '*        .ActiveDocument.Tables.Add(.Selection.Range,1,2,wdWord9TableBehavior,wdAutoFitFixed)
                    '*    tablerows=tablerows+1
                    '*    currow=currow+1
                    If ds_RelationInfo.Tables("emergency").Rows.Count > 0 Then ' not  oEmerinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .BoldKey()
                        .Type("EMERGENCY CONTACT: ")
                        .HardReturn()
                        .Type("Name: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("emergency").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("emergency").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("emergency").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("emergency").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("emergency").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("emergency").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("emergency").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("emergency").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("emergency").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("emergency").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("emergency").Rows(0)(6))
                            .BoldKey()
                            .Type(" Relationship: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("emergency").Rows(0)(7))
                        Else
                            .BoldKey()
                            .HardReturn()
                            .Type("Relationship: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("emergency").Rows(0)(7))
                        End If
                    Else
                        .BoldKey()
                        .Type("EMERGENCY CONTACT: ")
                        .BoldKey()
                        .Type(" UNKNOWN")
                        .BoldKey()
                    End If
                    .PosCharNext()
                    If ds_RelationInfo.Tables("guardian").Rows.Count > 0 Then '  not  oGuardianinfo.Eof
                        '0. name, 
                        '1. address, 
                        '2. address2, 
                        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                        '4. hphone, 
                        '5. wphone, 
                        '6. pager, 
                        '7. relation 
                        .BoldKey()
                        .Type("GUARDIAN: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("guardian").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("guardian").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("guardian").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("guardian").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("guardian").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Hm Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("guardian").Rows(0)(4).Trim Then
                            .Type("N/A")
                            .HardReturn()
                        Else
                            .Type(ds_RelationInfo.Tables("guardian").Rows(0)(4))
                        End If
                        .BoldKey()
                        .Type("  Wk Ph: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("guardian").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("guardian").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("guardian").Rows(0)(6).Trim Then
                            .BoldKey()
                            .HardReturn()
                            .Type("Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("guardian").Rows(0)(6))
                        End If
                    Else
                        .BoldKey()
                        .Type("GUARDIAN: ")
                        .BoldKey()
                        .Type("UNKNOWN")
                        .BoldKey()
                    End If
                    .PosCharNext()
                    '* line 19
                    '*        .ActiveDocument.Tables.Add(.Selection.Range,1,2,wdWord9TableBehavior,wdAutoFitFixed)
                    '*    tablerows=tablerows+1
                    '*    currow=currow+1
                    .BoldKey()
                    .Type("SUP COORD: ")
                    .BoldKey()
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("supcoord").Rows.Count = 0 Then 'oSupcoordinfo.Eof Then
                        .Type("N/A")
                    Else
                        .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("supcoord").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("supcoord").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("supcoord").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(4).Trim Then
                            .Type("Hm Ph: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(4))
                        End If
                        .BoldKey()
                        If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(5).Trim Then
                            .Type("  Wk Ph: ")
                        Else
                            .Type("Wk Ph: ")
                        End If
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("supcoord").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("supcoord").Rows(0)(6).Trim Then
                            If "" <> ds_RelationInfo.Tables("supcoord").Rows(0)(5).Trim Then
                                .BoldKey()
                                .HardReturn()
                                .Type("Pager: ")
                                .BoldKey()
                                .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(6))
                            Else
                                .BoldKey()
                                .Type("  Pager: ")
                                .BoldKey()
                                .Type(ds_RelationInfo.Tables("supcoord").Rows(0)(6))
                            End If
                        End If
                    End If
                    .PosCharNext()
                    .BoldKey()
                    '0. title, 
                    '1. provider, 
                    '2. notes as address, 
                    '3. code1 as contact, 
                    '4. code2 as phone 
                    If ds_RelationInfo.Tables("daysupports").Rows.Count > 0 Then 'If Not oOSupinfo.Eof Then
                        .Type("DAY SUPPORTS: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("daysupports").Rows(0)(0).Trim)
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        Dim mojo As Integer
                        Dim mojoStr As String
                        For mojo = 1 To memlines(ds_RelationInfo.Tables("daysupports").Rows(0)(1))
                            mojoStr = mline(ds_RelationInfo.Tables("daysupports").Rows(0)(1), mojo - 1)
                            If mojoStr.Trim.Length > 0 Then
                                If mojo = 1 Then
                                    .Type(mojoStr)
                                    .HardReturn()
                                Else
                                    .Type("              " + mojoStr)
                                    .HardReturn()
                                End If
                            End If
                        Next
                        .BoldKey()
                        .Type("Contact: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("daysupports").Rows(0)(3).Trim)
                        .HardReturn()
                        .BoldKey()
                        .Type("Phone: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("daysupports").Rows(0)(4).Trim)
                    End If
                    .PosCharNext()
                    '*line 20
                    '*        .ActiveDocument.Tables.Add(.Selection.Range,1,2,wdWord9TableBehavior,wdAutoFitFixed)
                    '*    tablerows=tablerows+1
                    '*    currow=currow+1
                    .BoldKey()
                    .Type("DOCTOR: ")
                    .BoldKey()
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("doctor").Rows.Count = 0 Then 'oDrdinfo.Eof Then
                        .Type("N/A")
                    Else
                        .Type(ds_RelationInfo.Tables("doctor").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("doctor").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("doctor").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("doctor").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("doctor").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Phone: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("doctor").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("doctor").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("doctor").Rows(0)(6).Trim Then
                            .BoldKey()
                            .Type("  Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("doctor").Rows(0)(6))
                        End If
                    End If
                    .PosCharNext()
                    .BoldKey()
                    .Type("DENTIST: ")
                    .BoldKey()
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("dentist").Rows.Count = 0 Then 'oDentinfo.Eof Then
                        .Type("N/A")
                    Else
                        .Type(ds_RelationInfo.Tables("dentist").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("dentist").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("dentist").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("dentist").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("dentist").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Phone: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("dentist").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("dentist").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("dentist").Rows(0)(6).Trim Then
                            .BoldKey()
                            .Type("  Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("dentist").Rows(0)(6))
                        End If
                    End If
                    .PosCharNext()
                    '* line 21
                    '*        .ActiveDocument.Tables.Add(.Selection.Range,1,2,wdWord9TableBehavior,wdAutoFitFixed)
                    '*    tablerows=tablerows+1
                    '*    currow=currow+1
                    .BoldKey()
                    .Type("PSYCHIATRIST: ")
                    .BoldKey()
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("psyinfo").Rows.Count = 0 Then 'oPsyinfo.Eof Then
                        .Type("N/A")
                    Else
                        .Type(ds_RelationInfo.Tables("psyinfo").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("psyinfo").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("psyinfo").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("psyinfo").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Phone: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("psyinfo").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("psyinfo").Rows(0)(6).Trim Then
                            .BoldKey()
                            .Type("  Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("psyinfo").Rows(0)(6))
                        End If
                    End If
                    .PosCharNext()
                    .BoldKey()
                    .Type("HOSPITAL PREF: ")
                    .BoldKey()
                    '0. name, 
                    '1. address, 
                    '2. address2, 
                    '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
                    '4. hphone, 
                    '5. wphone, 
                    '6. pager, 
                    '7. relation 
                    If ds_RelationInfo.Tables("hospital").Rows.Count = 0 Then 'oHospinfo.Eof Then
                        .Type("N/A")
                    Else
                        .Type(ds_RelationInfo.Tables("hospital").Rows(0)(0))
                        .HardReturn()
                        .BoldKey()
                        .Type("Address: ")
                        .BoldKey()
                        .Type(ds_RelationInfo.Tables("hospital").Rows(0)(1).Trim)
                        .HardReturn()
                        If Not "" = ds_RelationInfo.Tables("hospital").Rows(0)(2).Trim Then
                            .Type("              " + ds_RelationInfo.Tables("hospital").Rows(0)(2).Trim)
                            .HardReturn()
                        End If
                        .Type("              " + ds_RelationInfo.Tables("hospital").Rows(0)(3))
                        .HardReturn()
                        .BoldKey()
                        .Type("Phone: ")
                        .BoldKey()
                        If "" = ds_RelationInfo.Tables("hospital").Rows(0)(5).Trim Then
                            .Type("N/A")
                        Else
                            .Type(ds_RelationInfo.Tables("hospital").Rows(0)(5))
                        End If
                        If Not "" = ds_RelationInfo.Tables("hospital").Rows(0)(6).Trim Then
                            .BoldKey()
                            .Type("  Pager: ")
                            .BoldKey()
                            .Type(ds_RelationInfo.Tables("hospital").Rows(0)(6))
                        End If
                    End If
                    .PosCharNext()
                    .BoldKey()
                    .SelectCharNext()
                    .TableJoinCells()
                    .Type("OTHER: ")
                    '!'	    if currow<tablerows
                    '!'	      oWord.Selection.MoveDown(wdLine,(tablerows-currow)+1)
                    '!'	    endif
                    If LoopCount < LoopLimit Then
                        oWord.Selection.InsertBreak(wdPageBreak)
                    End If
                    ds_RelationInfo.Clear()
                Next
            End With
        End If
    End Sub 'WPFaceSheet
    Public Sub GetFaceInfo()
        ds_Clients.Clear()
        Try
            Clients_Connection.Open()
            Clients_Cmd = Clients_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Clients report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim oq As String = "select ltrim(str(month(current_timestamp)))+'/'+ltrim(str(day(current_timestamp)))+'/'+ltrim(str(year(current_timestamp))) as facedate,ssn,rtrim(fname)+rtrim(' '+rtrim(mname))+' '+rtrim(lname) as facename,medicare,medicaid,"
        oq = oq + "address,address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz,county,hphone,ltrim(datename(month,birthday))+' '+ltrim(str(day(birthday)))+', '+ltrim(str(year(birthday))) as dob,sex,marital,ethnic,langspok,langus,haircolor,height,"
        oq = oq + "eyecolor,weight,religion,idmarks,diag,allergies,ltrim(str(month(admitted)))+'/'+ltrim(str(day(admitted)))+'/'+ltrim(str(year(admitted))) as admitdate,legalcomp,"
        oq = oq + "ltrim(str(month(dol_adjuca)))+'/'+ltrim(str(day(dol_adjuca)))+'/'+ltrim(str(year(dol_adjuca))) as dol_adjuca,legalcomp,datediff(year,birthday,current_timestamp) as age,picture,pictureext,is_uscitz,a_num,"
        oq = oq + "ltrim(str(month(a_numexpdt)))+'/'+ltrim(str(day(a_numexpdt)))+'/'+ltrim(str(year(a_numexpdt))) as a_numexpdt,client_key"
        oq = oq + " from clients where client_key=" + CliKey.ToString.Trim
        Try
            Clients_Cmd.CommandText = oq
            da_Clients.SelectCommand = Clients_Cmd
            da_Clients.Fill(ds_Clients, "clients")
        Catch ex As Exception
            MsgBox("Error executing:  " + oq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '!'  0. facedate,
        '!'  1. ssn,
        '!'  2. facename,
        '!'  3. medicare,
        '!'  4. medicaid,
        '!'  5. address,
        '!'  6. address2,
        '!'  7. csz,
        '!'  8. county,
        '!'  9. hphone,
        '!' 10. dob,
        '!' 11. sex,
        '!' 12. marital,
        '!' 13. ethnic,
        '!' 14. langspok,
        '!' 15. langus,
        '!' 16. haircolor,
        '!' 17. height,
        '!' 18. eyecolor,
        '!' 19. weight,
        '!' 20. religion,
        '!' 21. idmarks,
        '!' 22. diag,
        '!' 23. allergies,
        '!' 24. admitdate,
        '!' 25. legalcomp,
        '!' 26. dol_adjuca,
        '!' 27. legalcomp,
        '!' 28. age,
        '!' 29. picture,
        '!' 30. pictureext,
        '!' 31. is_uscitz,
        '!' 32. a_num,
        '!' 33. a_numexpdt,
        '!' 34. client_key

        Try
            Clients_Connection.Close()
        Catch ex As Exception
        End Try

    End Sub 'GetFaceInfo

    Public Sub GetContactInfo()
        ds_RelationInfo.Clear()
        Try
            RelationInfo_Connection.Open()
            RelationInfo_Cmd = RelationInfo_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for RelationInfo report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        '* get Contact information
        '* Father
        '0. name, 
        '1. address, 
        '2. address2, 
        '3. rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, 
        '4. hphone, 
        '5. wphone, 
        '6. pager, 
        '7. relation 
        Dim tquery As String = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='FATHER' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "father")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Step Father
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='STEPFATHER' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "stepfather")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Mother
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='MOTHER' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "mother")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* StepMother
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='STEPMOTHER' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "stepmother")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Emergency Contact
        tquery = "select top 1 contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where emergency=1 and client_key = " + CliKey.ToString.Trim + " order by relation"
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "emergency")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Guardian
        tquery = "select top 1 contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where guardian=1 and client_key = " + CliKey.ToString.Trim + " order by relation"
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "guardian")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Support Coordinator
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='SUPPORT COORDINATOR' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "supcoord")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Doctor
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='DOCTOR' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "doctor")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Dentist
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='DENTIST' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "dentist")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Psychiatrist
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='PSYCHIATRIST' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "psyinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Hospital
        tquery = "select contact as name, address, address2, rtrim(city)+' '+rtrim(state)+' '+rtrim(zip) as csz, hphone, wphone, pager, relation from contacts where upper(rtrim(relation))='HOSPITAL' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "hospital")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        '* Day Supports
        '0. title, 
        '1. provider, 
        '2. notes as address, 
        '3. code1 as contact, 
        '4. code2 as phone 
        tquery = "select title, provider, notes as address, code1 as contact, code2 as phone from enroll where upper(rtrim(progloc))='DAY PROGRAM' and client_key = " + CliKey.ToString.Trim
        Try
            RelationInfo_Cmd.CommandText = tquery
            da_RelationInfo.SelectCommand = RelationInfo_Cmd
            da_RelationInfo.Fill(ds_RelationInfo, "daysupports")
        Catch ex As Exception
            MsgBox("Error executing:  " + tquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try

        Try
            RelationInfo_Connection.Close()
        Catch ex As Exception
            MsgBox("Error:  Unable to close connection for RelationInfo dataset" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
        End Try

    End Sub 'GetContactInfo


    Public Sub ttStyle()
        TabCount = 0
        dsked3(True, True)
    End Sub 'ttStyle
    Public Sub DataSked()
        TabCount = 0
        dsked3(True, False)
    End Sub 'DataSked
    Public Sub ObjList2()
        TabCount = 0
        dsked3(False, False, False)
    End Sub
    Public Sub WdDtFrm2(ByRef wc As String)
        TabCount = 0
        dsked3(False, False, True, wc)
    End Sub 'WdDtFrm2
    Public WordTableDex, HeaderDex As Integer
    Public SameClientNo, SameObjNo As String

    Public Sub dsked3(ByRef WithDates As Boolean, ByRef Fakett As Boolean, Optional ByVal dcform As Boolean = True, Optional ByRef WhereClause As String = " ")
        WithDates = ReportForm.DoDates
        Dim FoundOne, GotWord As Boolean
        Dim RepoTitle As String
        FoundOne = False
        If Not dcform Then
            RepoTitle = RptName
        Else
            RepoTitle = "Data Collection Form"
        End If
        LoadStratHdrs() '' Load Strategy Header Table
        WordTableDex = 0
        HeaderDex = 1
        SameClientNo = "*%&*^%^%$(%"
        SameObjNo = "*%&*^%^%$(%"
        'wdWindowStateMaximize = 1
        'wdWindowStateMinimize = 2
        'wdWindowStateNormal = 0
        'wdBorderBottom = -3
        'wdBorderDistanceFromPageEdge = 1
        'wdBorderDistanceFromText = 0
        'wdBorderHorizontal = -5
        'wdBorderLeft = -2
        'wdBorderRight = -4
        'wdBorderTop = -1
        'wdBorderVertical = -6
        'wdLineStyleNone = 0
        'wdLineStyleSingle = 1
        'wdLine = 5
        'wdStory = 6
        'wdExtend = 1
        'wdCell = 12
        'wdAlignParagraphCenter = 1
        'wdAlignParagraphDistribute = 4
        'wdAlignParagraphJustify = 3
        'wdAlignParagraphLeft = 0
        'wdAlignParagraphRight = 2
        'wdAlignTabRight = 2
        'wdSectionBreakContinuous = 3
        'wdSectionBreakNextPage = 2
        'wdPageBreak = 7
        'wdCharacter = 1
        'wdToggle = 9999998
        'wdSeekCurrentPageHeader = 9
        'wdSeekCurrentPageFooter = 10
        'wdSeekMainDocument = 0
        'wdFieldPage = 33
        'wdPrintView = 3
        'wdPaneNone = 0
        'wdLineStyleThinThickMedGap = 12
        'wdLineWidth300pt = 24
        'wdLineStyleDouble = 7
        'wdLineWidth100pt = 8
        'wdAlignParagraphLeft = 0
        'wdAlignParagraphCenter = 1
        'wdAlignParagraphRight = 2
        'wdAlignParagraphJustified = 3
        'vbTab = Chr(9)
        'wdSeekCurrentPageFooter = 10
        'wdSeekCurrentPageHeader = 9
        'wdFieldPage = 33



        ' 0. fname            
        ' 1. mname                
        ' 2. lname            
        ' 3. mon_ending                                             
        ' 4. agencyname                                              
        ' 5. clientno     
        ' 6. progtitle                                                    
        ' 7. sex                  
        ' 8. condition                                                                                            
        ' 9. objno      
        '10. objective                                                                                                                                                                                                                                                      
        '11. criteria                                                                              
        '12. iwill      
        '13. target                                                 
        '14. reslast          
        '15. resfirst         
        '16. resmiddle        
        '17. startdate                                              
        '18. strategy                                                                                                                                                                                                                                                         
        '19. data                                                         
        '20. usebaselin 
        '21. basestep                                              
        '22. progsteps                                                                                                                                                                                                                                                        
        '23. progstepscount 
        '24. taskanal                                                                                                                                                                                                                                                         
        '25. taskanalcount 
        '26. perflevel                                                                                                                                                                                                                                                        
        '27. perflevelcount 
        '28. env_factor 
        '29. totaltask 
        '30. chaintype   
        '31. obj_key     
        '32. evalmon     
        '33. evalday     
        '34. increase 
        '35. lastdaymon 
        '36. criterimon                                            
        '37. criteriper 
        '38. criterilas                                            
        '39. strategy2                                                                                                                                                                                                                                                        
        '40. strategy3                                                                                                                                                                                                                                                        
        '41. strategy4                                                                                                                                                                                                                                                        
        '42. strategy5                                                                                                                                                                                                                                                        
        '43. strategy6                                                                                                                                                                                                                                                        
        '44. amatarget
        '45. longgoal
        '46. client_key 

        Try
            Objectiv_Connection.Open()
            Objectiv_Cmd = Objectiv_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Data Collection Form report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim oq, oqw, oord, wclause2, oquery As String
        If glCustomCalif Then
            oq = "select clients.fname,clients.mname,clients.lname,(select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) as mon_ending,sysinfo.agencyname, clients.clientno, objectiv.progtitle, clients.sex, "
            oq = oq + "objectiv.condition, objectiv.objno as objno, objectiv.objective, objectiv.criteria, sysinfo.iwill, objectiv.target, isnull(staff.llast,'') as reslast, isnull(staff.ffirst,'') as resfirst, isnull(staff.middle,'') as resmiddle, objectiv.startdate, "
            oq = oq + "objectiv.strategy, objectiv.data, objectiv.usebaselin, objectiv.basestep, objectiv.progsteps, objectiv.progstepscount, objectiv.taskanal, objectiv.taskanalcount, objectiv.perflevel, objectiv.perflevelcount, objectiv.env_factor, objectiv.totaltask"
            oq = oq + ", objectiv.chaintype, objectiv.obj_key, objectiv.evalmon, objectiv.evalday, objectiv.increase, sysinfo.lastdaymon, objectiv.criterimon, objectiv.criteriper, objectiv.criterilas, objectiv.strategy2, objectiv.strategy3, objectiv.strategy4, objectiv"
            oq = oq + ".strategy5, objectiv.strategy6, CAST(0 as bit) as amatarget, objectiv.longgoal,objectiv.client_key as client_key from objectiv left outer join staff on objectiv.resp_key=staff.staff_key,clients,sysinfo "
            oq = oq + " where objectiv.client_key = clients.client_key and objectiv.is_current=1 and objectiv.priority=1 "
            If "" <> WhereClause Then
                If Not WhereClause.IndexOf("BTARGET_KEY") >= 0 Then '$upper(whereclause)
                    oq = oq + WhereClause.Replace(" WHERE ", " AND ")
                Else
                    oq = oq + " AND 2=3 "
                End If
            End If
            oq = oq + " union all select clients.fname,clients.mname,clients.lname,(select top 1 mon_ending from prognote where prognote.btarget_key=btargets.btarget_key order by mon_ending desc) as mon_ending,sysinfo.agencyname, clients.clientno, btargets.type, "
            oq = oq + "clients.sex, '' as condition, btargets.objno as objno, 'Will reduce ' + RTRIM(BTARGETS.TYPE)+' to '+ LTRIM(STR(BTARGETS.COUNTT))+' per '+RTRIM(BTARGETS.TARGTMUNIT) as objective, '' as criteria, sysinfo.iwill, btargets.datetime, isnull(staff"
            oq = oq + ".llast,'') as reslast, isnull(staff.ffirst,'') as resfirst, isnull(staff.middle,'') as resmiddle, btargets.startdate, btargets.notes, btargets.datacollec, CAST(0 as bit) as usebaselin, 0 as basestep, '' as progsteps, 0 as progstepscount, '' as "
            oq = oq + "taskanal, 0 as taskanalcount, '' as perflevel, 0 as perflevelcount, '' as env_factor, CAST(0 as bit) as totaltask, 0 as chaintype, btargets.btarget_key, 0 as evalmon, 0 as evalday, CAST(0 as bit) as increase, sysinfo.lastdaymon, btargets."
            oq = oq + "criterimon, btargets.criteriper, btargets.criterilas, '' as strategy2, '' as strategy3, '' as strategy4, '' as strategy5, '' as strategy6, CAST(1 as bit) as amatarget, '' as longgoal,btargets.client_key as client_key from btargets left outer join bhvplans on "
            oq = oq + "btargets.bhvpln_key=bhvplans.bhvpln_key left outer join staff on bhvplans.staff_key=staff.staff_key,clients,sysinfo where bhvplans.bhvpln_key = btargets.bhvpln_key and bhvplans.client_key = clients.client_key "
            If "" <> WhereClause Then
                If Not WhereClause.IndexOf("OBJ_KEY") >= 0 Then '$upper(whereclause)
                    wclause2 = WhereClause.Replace(" WHERE ", " AND ")
                    wclause2 = wclause2.Replace("objectiv", "btargets")
                    oq = oq + wclause2
                Else
                    oq = oq + " AND 2=3 "
                End If
            End If
            oord = " order by clients.lname,clients.fname,objectiv.client_key,objectiv.objno"
            oord = oord.ToUpper
            oquery = oq + oord
        Else
            oq = "select clients.fname,clients.mname,clients.lname,(select top 1 mon_ending from prognote where prognote.obj_key=objectiv.obj_key order by mon_ending desc) as mon_ending,sysinfo.agencyname, clients.clientno, objectiv.progtitle, clients.sex, "
            oq = oq + "objectiv.condition, objectiv.objno, objectiv.objective, objectiv.criteria, sysinfo.iwill, objectiv.target, isnull(staff.llast,'') as reslast, isnull(staff.ffirst,'') as resfirst, isnull(staff.middle,'') as resmiddle, objectiv.startdate, "
            oq = oq + "objectiv.strategy, objectiv.data, objectiv.usebaselin, objectiv.basestep, objectiv.progsteps, objectiv.progstepscount, objectiv.taskanal, objectiv.taskanalcount, objectiv.perflevel, objectiv.perflevelcount, objectiv.env_factor, objectiv."
            oq = oq + "totaltask, objectiv.chaintype, objectiv.obj_key, objectiv.evalmon, objectiv.evalday, objectiv.increase, sysinfo.lastdaymon, objectiv.criterimon, objectiv.criteriper, objectiv.criterilas, objectiv.strategy2, objectiv.strategy3, objectiv."
            oq = oq + "strategy4, objectiv.strategy5, objectiv.strategy6, CAST(0 as bit) as amatarget, objectiv.longgoal, objectiv.client_key from objectiv left outer join staff on objectiv.resp_key=staff.staff_key,clients,sysinfo"
            oq = oq.ToUpper
            oqw = " where objectiv.client_key = clients.client_key and objectiv.is_current=1 and objectiv.priority=1 "
            oord = " order by clients.lname,clients.fname,objectiv.client_key,objectiv.objno"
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
        End If
        If RptName.Substring(RptName.Length - 1, 1) = ")" Then
            RptName2 = RptName.Substring(0, RptName.IndexOf("(") - 1)
        Else
            RptName2 = RptName
        End If
        Try
            Objectiv_Cmd.CommandText = oquery
            da_Objectiv.SelectCommand = Objectiv_Cmd
            da_Objectiv.Fill(ds_Objectiv, "objectiv")
        Catch ex As Exception
            Dim xplain As String = "The SQL statement returned an error code.  Common reasons for this are insufficient rights, an invalid entry in Additional Conditions, modifications to the Query2Run field of the PPSRepo table, or required fields being removed from the table "
            MsgBox("Error executing:  " + oquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + xplain + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ds_Objectiv.Tables(0).Rows.Count > 0 Then 'Not oObjectiv.eof Then
            If Not ReportForm.cliBox.items(ReportForm.CliBox.SelectedIndex).ToLower.IndexOf("all ") >= 0 _
            And ReportForm.selectorarray(0).SignDocument Then '[20]
                Dim DocTitleForm As New DocTitle
                DocTitleForm.ShowDialog()
            End If
            If san = Nothing Then 'VarType(san) <> "C" Then
                san = "P"
            End If
            Try
                oWord = CreateObject("Word.Application")
                GotWord = True
            Catch ex As Exception
                GotWord = False
                MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine")
            End Try
            If GotWord Then
                With oWord
                    .Documents.Add()
                    .visible = True
                    .Selection.PageSetup.TopMargin = 36 'InchesToPoints(0.5)
                    .Selection.PageSetup.BottomMargin = 36 'InchesToPoints(0.5)
                    .Selection.PageSetup.LeftMargin = 27
                    .Selection.PageSetup.RightMargin = 27
                    .Selection.ParagraphFormat.TabStops.ClearAll()
                    .Selection.ParagraphFormat.TabStops.Add(558, 2) ' Position:=InchesToPoints(6), Alignment:=wdAlignTabRight, Leader:=wdTabLeaderSpaces
                    SameObjNo = ds_Objectiv.Tables(0).Rows(0)(31).ToString.Trim + ds_Objectiv.Tables(0).Rows(0)(46).ToString.Trim
                    SameClientNo = ds_Objectiv.Tables(0).Rows(0)(46).ToString.Trim
                    Dim rat As Integer
                    Dim TmBeg, TmEnd As Date
                    Dim anbf(), anra() As Date
                    TmBeg = #1/1/1900#
                    Dim adx As Integer = 0
                    For rat = 0 To ds_Objectiv.Tables(0).Rows.Count - 1 'Do While Not oObjectiv.eof
                        '32. evalmon     
                        '33. evalday     
                        nbf = ReportForm.DateFrom.value
                        nra = ReportForm.DateTo.value
                        If WithDates _
                        And ds_Objectiv.Tables(0).Rows(rat)(33) > 0 Or ds_Objectiv.Tables(0).Rows(rat)(32) > 0 _
                        And nbf <> #1/1/1900# _
                        And nra <> #1/1/1900# Then
                            TmBeg = IIf(ds_Objectiv.Tables(0).Rows(rat)(3).Equals(System.DBNull.Value), nbf, IIf(ds_Objectiv.Tables(0).Rows(rat)(3) > nbf, ds_Objectiv.Tables(0).Rows(rat)(3), nbf))
                            'tmbeg = IIf(isnull(oObjectiv.fields("mon_ending").value), nbf, max(ttod(oObjectiv.fields("mon_ending").value) + 1, nbf))
                            Dim DayOffset As Integer
                            Do While TmBeg <= nra
                                If ds_Objectiv.Tables(0).Rows(rat)(32) > 0 Then 'oObjectiv.fields("evalmon").value > 0 Then
                                    TmEnd = DateAdd(DateInterval.Day, -1, firstday(TmBeg, ds_Objectiv.Tables(0).Rows(rat)(32)))
                                    DayOffset = DatePart(DateInterval.Day, DateAdd(DateInterval.Day, -1, TmBeg))
                                    '35. lastdaymon 
                                    If Not ds_Objectiv.Tables(0).Rows(rat)(35) Then
                                        TmEnd = DateAdd(DateInterval.Day, DayOffset, TmEnd)
                                    End If
                                Else
                                    TmEnd = TmBeg
                                End If
                                TmEnd = DateAdd(DateInterval.Day, ds_Objectiv.Tables(0).Rows(rat)(33), TmEnd)
                                If TmBeg >= nbf Then
                                    ReDim Preserve anbf(adx)
                                    ReDim Preserve anra(adx)
                                    anbf(adx) = IIf(TmBeg > nbf, TmBeg, nbf) ' max(TmBeg, nbf))
                                    anra(adx) = IIf(TmEnd < nra, TmEnd, nra) 'min(TmEnd, nra))
                                    TmBeg = DateAdd(DateInterval.Day, 1, TmEnd)
                                    adx = adx + 1
                                Else
                                    TmBeg = DateAdd(DateInterval.Day, 1, TmEnd)
                                End If
                            Loop 'enddo()
                        Else
                            ReDim anbf(0)
                            ReDim anra(0)
                            anbf(0) = #1/1/1900#
                            anra(0) = #1/1/1900#
                            adx = 0
                        End If
                        Dim wasnra, wasnbf As Date
                        Dim zadx As Integer
                        wasnra = nra
                        wasnbf = nbf
                        Dim mgoal As String
                        For zadx = 0 To anra.GetUpperBound(0) 'adx
                            'pageno = 0
                            nra = anra(zadx)
                            nbf = anbf(zadx)
                            'headline = 0
                            'pageno = 1
                            FoundOne = True
                            '31,45
                            If Not SameObjNo = ds_Objectiv.Tables(0).Rows(rat)(31).ToString.Trim + ds_Objectiv.Tables(0).Rows(rat)(46).ToString.Trim Then
                                HeaderDex = HeaderDex + 1
                                If HeaderDex > 1 Then
                                    .ActiveDocument.Sections.Add()
                                End If
                                .ActiveDocument.PageSetup.DifferentFirstPageHeaderFooter = True
                                .ActiveDocument.Sections(HeaderDex).Headers(1).LinkToPrevious = False
                                .ActiveDocument.Sections(HeaderDex).Headers(1).PageNumbers.RestartNumberingAtSection = True
                                .ActiveDocument.Sections(HeaderDex).Headers(1).PageNumbers.StartingNumber = 1
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.ParagraphFormat.Alignment = wdAlignParagraphLeft
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.Font.Name = "Arial"
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.Font.Size = 12
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.Font.Bold = 1
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.Select()
                                .Selection.TypeParagraph()
                                .Selection.MoveUp() ' Unit:=wdLine, Count:=1
                                .Selection.ParagraphFormat.Borders(wdBorderTop).LineStyle = wdLineStyleDouble
                                .Selection.ParagraphFormat.Borders(wdBorderTop).LineWidth = 4 'wdLineWidth050pt
                                .Selection.ParagraphFormat.Borders(wdBorderLeft).LineStyle = wdLineStyleDouble
                                .Selection.ParagraphFormat.Borders(wdBorderLeft).LineWidth = 4 'wdLineWidth050pt
                                .Selection.ParagraphFormat.Borders(wdBorderBottom).LineStyle = wdLineStyleDouble
                                .Selection.ParagraphFormat.Borders(wdBorderBottom).LineWidth = 4 'wdLineWidth050pt
                                .Selection.ParagraphFormat.Borders(wdBorderRight).LineStyle = wdLineStyleDouble
                                .Selection.ParagraphFormat.Borders(wdBorderRight).LineWidth = 4 'wdLineWidth050pt
                                '* need to unindent header
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.ParagraphFormat.TabStops.ClearAll()
                                .ActiveDocument.Sections(HeaderDex).Headers(1).Range.ParagraphFormat.TabStops.Add(550, wdAlignTabRight)
                                Dim typeme As String = " " + ds_Objectiv.Tables(0).Rows(rat)(0).trim + (" " + ds_Objectiv.Tables(0).Rows(rat)(1)).trim + " " + ds_Objectiv.Tables(0).Rows(rat)(2).trim + " " + ds_Objectiv.Tables(0).Rows(rat)(5).trim + Chr(9) + ds_Objectiv.Tables(0).Rows(rat)(9).trim + "  "
                                typeme = typeme + ds_Objectiv.Tables(0).Rows(rat)(6).Trim
                                .Selection.TypeText(typeme)
                                .ActiveDocument.Sections(HeaderDex).Footers(1).LinkToPrevious = False
                                .ActiveDocument.Sections(HeaderDex).Footers(1).PageNumbers.RestartNumberingAtSection = True
                                .ActiveDocument.Sections(HeaderDex).Footers(1).PageNumbers.StartingNumber = 1
                                .ActiveDocument.Sections(HeaderDex).Footers(1).Range.Font.Name = "Arial"
                                .ActiveDocument.Sections(HeaderDex).Footers(1).Range.Font.Size = 8
                                .ActiveDocument.Sections(HeaderDex).Footers(1).Range.Font.Bold = 0
                                .ActiveDocument.Sections(HeaderDex).Footers(1).Range.Select()
                                .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(4).trim + " - " + RptName2 + " (Printed " + Now.ToShortDateString + ")" + Chr(9) + "Page ")
                                .Selection.EndKey(wdLine, 0)
                                .Selection.EndKey(wdLine, 0)
                                Try
                                    .Selection.Fields.Add(.Selection.Range, wdFieldPage)
                                Catch ex As Exception
                                End Try
                                .ActiveDocument.Sections(1).Footers(1).Range.ParagraphFormat.TabStops.ClearAll()
                                .ActiveDocument.Sections(1).Footers(1).Range.ParagraphFormat.TabStops.Add(540, wdAlignTabRight)
                                .ActiveWindow.ActivePane.Close()
                                If .ActiveWindow.View.SplitSpecial = wdPaneNone Then
                                    .ActiveWindow.ActivePane.View.Type = wdPrintView
                                Else
                                    .ActiveWindow.View.Type = wdPrintView
                                End If
                                .ActiveDocument.Sections(HeaderDex).Footers(2).LinkToPrevious = False
                                .ActiveDocument.Sections(HeaderDex).Footers(2).PageNumbers.RestartNumberingAtSection = True
                                .ActiveDocument.Sections(HeaderDex).Footers(2).PageNumbers.StartingNumber = 1
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.Font.Name = "Arial"
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.Font.Size = 8
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.Font.Bold = 0
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.Select()
                                .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(4).trim + " - " + RepoTitle + " (Printed " + Now.ToShortDateString + ")" + Chr(9) + "Page ")
                                .Selection.EndKey(wdLine, 0)
                                .Selection.EndKey(wdLine, 0)
                                .Selection.Fields.Add(.Selection.Range, wdFieldPage)
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.ParagraphFormat.TabStops.ClearAll()
                                .ActiveDocument.Sections(HeaderDex).Footers(2).Range.ParagraphFormat.TabStops.Add(540, wdAlignTabRight)
                                .ActiveWindow.ActivePane.Close()
                                If .ActiveWindow.View.SplitSpecial = wdPaneNone Then
                                    .ActiveWindow.ActivePane.View.Type = wdPrintView
                                Else
                                    .ActiveWindow.View.Type = wdPrintView
                                End If
                                .ActiveDocument.Sections(HeaderDex).Range.Select()
                                .Selection.EndKey(wdStory)
                                SameObjNo = ds_Objectiv.Tables(0).Rows(rat)(31).ToString.Trim + ds_Objectiv.Tables(0).Rows(rat)(46).ToString.Trim
                                SameClientNo = ds_Objectiv.Tables(0).Rows(rat)(46).ToString.Trim
                            End If
                            .Selection.Font.Name = "Arial"
                            .Selection.Font.Bold = True
                            .Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
                            .Selection.Font.Size = 16
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(4))
                            .Selection.TypeParagraph()
                            .Selection.TypeText(RptName2)
                            .Selection.Font.Size = 14
                            .Selection.TypeParagraph()
                            .Selection.TypeParagraph()
                            .Selection.ParagraphFormat.TabStops.ClearAll()
                            .Selection.ParagraphFormat.TabStops.Add(558, 2) ' Position:=InchesToPoints(6), Alignment:=wdAlignTabRight, Leader:=wdTabLeaderSpaces
                            .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                            .Selection.TypeText("Person:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(0).trim + (" " + ds_Objectiv.Tables(0).Rows(rat)(1)).trim + " " + ds_Objectiv.Tables(0).Rows(rat)(2).trim)
                            .Selection.TypeText(vbTab)
                            .Selection.Font.Bold = True
                            .Selection.TypeText("Person #:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(5).Trim)
                            .Selection.TypeParagraph()
                            .Selection.Font.Bold = True
                            .Selection.TypeText("Objective #:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(9).Trim)
                            .Selection.TypeText(vbTab)
                            .Selection.Font.Bold = True
                            .Selection.TypeText("Title:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(6).Trim)
                            .Selection.TypeParagraph()
                            .Selection.Font.Bold = True
                            .Selection.TypeText("Responsible Person:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(15).trim + (" " + ds_Objectiv.Tables(0).Rows(rat)(16)).trim + " " + ds_Objectiv.Tables(0).Rows(rat)(14).trim)
                            .Selection.TypeText(vbTab)
                            .Selection.Font.Bold = True
                            .Selection.TypeText("Implemented:  ")
                            .Selection.Font.Bold = False
                            .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(17).ToShortDateString)
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 6
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 12
                            If san <> "S" Then
                                Try
                                    .ActiveDocument.Tables.Add(.Selection.Range, 1, 1)
                                Catch ex As Exception
                                End Try
                                WordTableDex = WordTableDex + 1
                                If WordTableDex > .ActiveDocument.Tables.count Then
                                    WordTableDex = .ActiveDocument.Tables.count
                                End If
                                If Val(.Application.Version) >= 9.0 Then
                                    With .ActiveDocument.Tables(WordTableDex)
                                        .LeftPadding = 6
                                        .RightPadding = 6
                                    End With
                                Else
                                    .ActiveDocument.Tables(WordTableDex).Rows.SetLeftIndent(7, 0)
                                    .ActiveDocument.Tables(WordTableDex).Rows.SpaceBetweenColumns = 18
                                End If
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                                .Selection.Font.Italic = True
                                .Selection.Font.Size = 3
                                .Selection.TypeParagraph()
                                .Selection.Font.Size = 12
                                Dim SnipPeriod As String = "for " + ds_Objectiv.Tables(0).Rows(rat)(36).ToString.Trim + " of the last " + ds_Objectiv.Tables(0).Rows(rat)(38).ToString.Trim + " " + IIf(ds_Objectiv.Tables(0).Rows(rat)(37) = "P", "periods", "sessions")
                                Dim ObjTemp As String = pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), ds_Objectiv.Tables(0).Rows(rat)(8)).Trim + IIf("" = ds_Objectiv.Tables(0).Rows(rat)(8).Trim, "", ", ") + IIf(ds_Objectiv.Tables(0).Rows(rat)(12) = "I", "I ", ds_Objectiv.Tables(0).Rows(rat)(0).Trim + " ") + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), ds_Objectiv.Tables(0).Rows(rat)(10)).Trim
                                If usecriteria Then
                                    If criteriaprint = "N" Then
                                        ObjTemp = ObjTemp + " " + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), SnipPeriod).Trim
                                    ElseIf criteriaprint = "O" Then
                                        ObjTemp = ObjTemp + " " + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), ds_Objectiv.Tables(0).Rows(rat)(11)).Trim '+" by "+cmon(oObjectiv.fields("target").value)+' '+ltrim(str(day(oObjectiv.fields("target").value)))+', '+str(year(oObjectiv.fields("target").value),4)+'.'
                                    ElseIf criteriaprint = "B" Or "" = criteriaprint Then
                                        ObjTemp = ObjTemp + " " + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), ds_Objectiv.Tables(0).Rows(rat)(11)).Trim
                                        ObjTemp = ObjTemp + " " + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), SnipPeriod).Trim
                                    End If
                                Else
                                    ObjTemp = ObjTemp + " " + pronoun(ds_Objectiv.Tables(0).Rows(rat)(7), SnipPeriod).Trim
                                End If
                                ObjTemp = ObjTemp + " by " + GetMonthName(ds_Objectiv.Tables(0).Rows(rat)(13)) + " " + DatePart(DateInterval.Day, ds_Objectiv.Tables(0).Rows(rat)(13)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_Objectiv.Tables(0).Rows(rat)(13)).ToString.Trim + "."
                                .Selection.TypeText(ObjTemp)
                                .Selection.Font.Size = 3
                                .Selection.TypeParagraph()
                                .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                .Selection.TypeParagraph()
                                .Selection.Font.Size = 12
                                mgoal = ""
                                '!'	          mgoal=oObjectiv.fields("goal").value
                                '!'	          if ''<>trim(oObjectiv.fields("longgoal").value)
                                mgoal = ds_Objectiv.Tables(0).Rows(rat)(45).Trim
                                '!'	          endif
                                '!'	          if ''=trim(mgoal)
                                '!'	            select goals
                                '!'	            seek objectiv.clientno
                                '!'	            do while ''=trim(mgoal)  and  clientno=objectiv.clientno  and   not  eof()
                                '!'	              sele scales
                                '!'	              seek goals.barier_key
                                '!'	              do while ''=trim(mgoal)  and  scales_key=goals.barier_key  and   not  eof()
                                '!'	                startit=iif(""=trim(sysinfo.servoname),"Training         ",substr(sysinfo.trainname,1,8)+space(9))
                                '!'	                startit= stuff(startit,10,6,objectiv.objno)
                                '!'	                if subs(shortscale,1,17)==startit
                                '!'	                  mgoal=iif(''=goals->persongoal,'',goals->persongoal+chr(13)+chr(10))+goals->amplified
                                '!'	                endif
                                '!'	                skip
                                '!'	              enddo
                                '!'	              select goals
                                '!'	              skip
                                '!'	            enddo
                                '!'	            sele objectiv
                                '!'	          endif
                                If "" <> mgoal.Trim Then
                                    .Selection.Font.Size = 12
                                    .Selection.Font.Bold = True
                                    .Selection.TypeText(IIf("Personal Goals" = refertogoal Or "" = refertogoal, "Personal Goal:  ", refertogoal + ":"))
                                    .Selection.Font.Bold = False
                                    .Selection.Font.Size = 6
                                    .Selection.TypeParagraph()
                                    Try
                                        .ActiveDocument.Tables.Add(.Selection.Range, 1, 1)
                                    Catch ex As Exception
                                    End Try
                                    WordTableDex = WordTableDex + 1
                                    If WordTableDex > .ActiveDocument.Tables.count Then
                                        WordTableDex = .ActiveDocument.Tables.count
                                    End If
                                    If Val(.Application.Version) >= 9.0 Then
                                        With .ActiveDocument.Tables(WordTableDex)
                                            .LeftPadding = 6
                                            .RightPadding = 6
                                        End With
                                    Else
                                        .ActiveDocument.Tables(WordTableDex).Rows.SetLeftIndent(7, 0)
                                        .ActiveDocument.Tables(WordTableDex).Rows.SpaceBetweenColumns = 18
                                    End If
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                                    .Selection.Font.Italic = True
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                    .Selection.TypeText(mgoal)
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                    .Selection.MoveRight() ' Unit:=wdLine, Count:=1
                                    .Selection.MoveRight() ' Unit:=wdLine, Count:=1
                                End If

                                .Selection.TypeParagraph()
                                .Selection.TypeParagraph()
                                .Selection.Font.Size = 12
                                .Selection.Font.Bold = True
                                .Selection.TypeText("Strategy:  ")
                                .Selection.Font.Bold = False
                                .Selection.Font.Size = 6
                                .Selection.TypeParagraph()
                                Try
                                    .ActiveDocument.Tables.Add(.Selection.Range, 1, 1)
                                Catch ex As Exception
                                End Try
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle

                                '*--< Strategy
                                '*    1. Get ScreenPrompts for "trainobj" - was done during initialization.
                                '*    2. Build strategy sections with header
                                Dim strSex As String
                                Dim lastsec As Integer
                                ReDim aStraTemp(5)
                                strSex = ds_Objectiv.Tables(0).Rows(rat)(7) '("sex").value
                                aStraTemp(0) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(18)) '("strategy").value)
                                aStraTemp(1) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(39)) '("strategy2").value)
                                aStraTemp(2) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(40)) '("strategy3").value)
                                aStraTemp(3) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(41)) '("strategy4").value)
                                aStraTemp(4) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(42)) '("strategy5").value)
                                aStraTemp(5) = pronoun(strSex, ds_Objectiv.Tables(0).Rows(rat)(43)) '("strategy6").value)

                                '*    3. Print section
                                '*    3.2 If more than one strategy section, loop thru them adding "headers"
                                '*    3.2.1 Determine last used section
                                lastsec = 0
                                Dim I As Integer
                                For I = 0 To aStraTemp.GetUpperBound(0)
                                    If aStraTemp(I).Trim.Length > 0 Then  ' Skip blank strategies
                                        lastsec = I
                                    End If
                                Next
                                '*    3.2.2 Loop thru sections if there are any
                                If TabCount > 0 Then
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                    For I = 0 To lastsec
                                        If aStraTemp(I).Trim.Length > 0 Then  ' Skip blank strategies
                                            .Selection.Font.Bold = True
                                            .Selection.TypeText(aTabLabels(0, I).Trim)
                                            .Selection.Font.Bold = False
                                            .Selection.TypeParagraph()
                                            .Selection.Font.Italic = True
                                            .Selection.TypeText(aStraTemp(I))
                                            .Selection.Font.Italic = False
                                            .Selection.TypeParagraph()
                                            .Selection.TypeParagraph()
                                        End If
                                    Next
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                Else
                                    '*     3.3  Only one strategy
                                    .Selection.Font.Italic = True
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                    .Selection.TypeText(aStraTemp(0))
                                    .Selection.Font.Size = 3
                                    .Selection.TypeParagraph()
                                End If
                                WordTableDex = WordTableDex + 1
                                If WordTableDex > .ActiveDocument.Tables.count Then
                                    WordTableDex = .ActiveDocument.Tables.count
                                End If
                                If Val(.Application.Version) >= 9.0 Then
                                    With .ActiveDocument.Tables(WordTableDex)
                                        .LeftPadding = 6
                                        .RightPadding = 6
                                    End With
                                Else
                                    .ActiveDocument.Tables(WordTableDex).Rows.SetLeftIndent(7, 0)
                                    .ActiveDocument.Tables(WordTableDex).Rows.SpaceBetweenColumns = 18
                                End If
                                .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                .Selection.TypeParagraph()
                                .Selection.Font.Bold = True
                                .Selection.Font.Size = 12
                                .Selection.TypeText("Data to be collected:  ")
                                .Selection.Font.Bold = False
                                .Selection.TypeText(ds_Objectiv.Tables(0).Rows(rat)(19).Trim)
                                .Selection.TypeParagraph()

                                If ds_Objectiv.Tables(0).Rows(rat)(20) Then 'oObjectiv.fields("usebaselin").value Then
                                    .Selection.Font.Size = 6
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                    .Selection.Font.Bold = True
                                    .Selection.TypeText("Baseline:  ")
                                    .Selection.Font.Bold = False
                                    '.Selection.TypeText(LTrim(transform(oObjectiv.fields("basestep").value, "9999")))
                                    Dim strBaseStep As String
                                    If ds_Objectiv.Tables(0).Rows(rat)(21) < 10 Then
                                        strBaseStep = "   " + ds_Objectiv.Tables(0).Rows(rat)(21).ToString.Trim
                                    ElseIf ds_Objectiv.Tables(0).Rows(rat)(21) < 100 Then
                                        strBaseStep = "  " + ds_Objectiv.Tables(0).Rows(rat)(21).ToString.Trim
                                    ElseIf ds_Objectiv.Tables(0).Rows(rat)(21) < 1000 Then
                                        strBaseStep = " " + ds_Objectiv.Tables(0).Rows(rat)(21).ToString.Trim
                                    Else
                                        strBaseStep = ds_Objectiv.Tables(0).Rows(rat)(21).ToString.Trim
                                    End If
                                    .Selection.TypeText(strBaseStep)
                                    .Selection.TypeParagraph()
                                End If
                            End If

                            telemen = ds_Objectiv.Tables(0).Rows(rat)(25) '("taskanalcount").value
                            Dim perflev As Integer = ds_Objectiv.Tables(0).Rows(rat)(27) '("perflevelcount").value
                            Dim pgsteps As Integer = ds_Objectiv.Tables(0).Rows(rat)(23) '("progstepscount").value
                            Dim nst As Integer
                            If san <> "S" Then
                                nst = pgsteps
                                If nst > 0 Then
                                    If ds_Objectiv.Tables(0).Rows(rat)(28) Then '("env_factor").value Then
                                        ScalShow("ABC Factors: ", rat)
                                    Else
                                        ScalShow("Progress Steps: ", rat)
                                    End If
                                Else
                                    .Selection.Font.Size = 6
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                    If ds_Objectiv.Tables(0).Rows(rat)(30) Then '("chaintype").value = 1 Then
                                        .Selection.Font.Size = 10
                                        .Selection.Font.Bold = True
                                        .Selection.TypeText("Progress Measure: Percentage of Independence (actual/possible performance levels attained)")
                                        .Selection.TypeParagraph()
                                    Else
                                        .Selection.Font.Size = 10
                                        .Selection.Font.Bold = True
                                        .Selection.TypeText("Progress Measure: Number of Occurrences")
                                        .Selection.TypeParagraph()
                                    End If
                                End If
                                'If (Not 0Objectiv.fields("totaltask").value) And (Not oObjectiv.fields("env_factor").value) And compatmode And perflev > 0 Then
                                If (Not ds_Objectiv.Tables(0).Rows(rat)(29)) And (Not ds_Objectiv.Tables(0).Rows(rat)(28)) And CompatMode And perflev > 0 Then
                                    nst = perflev
                                Else
                                    nst = telemen
                                End If
                                'If (nst > 0 And oObjectiv.fields("env_factor").value Or oObjectiv.fields("chaintype").value = 1 Or (compatmode And perflev > 0)) Then
                                If (nst > 0 And ds_Objectiv.Tables(0).Rows(rat)(28) Or ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Or (CompatMode And perflev > 0)) Then
                                    Dim ppt As String
                                    If ds_Objectiv.Tables(0).Rows(rat)(28) Then '("env_factor").value
                                        ppt = "ABC Factors: "
                                    ElseIf ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Then '("chaintype").value=1
                                        ppt = "Task Elements: "
                                    Else
                                        ppt = "Scale: "
                                    End If
                                    ScalShow(ppt, rat)
                                End If
                            End If
                            'If san <> "S" And Not (oObjectiv.fields("env_factor").value Or oObjectiv.fields("chaintype").value = 1) Then
                            If san <> "S" And Not (ds_Objectiv.Tables(0).Rows(rat)(28) Or ds_Objectiv.Tables(0).Rows(rat)(30) = 1) Then
                                'If (Not oObjectiv.fields("totaltask").value) And (Not oObjectiv.fields("env_factor").value) And compatmode And perflev > 0 Then
                                If (Not ds_Objectiv.Tables(0).Rows(rat)(29)) And (Not ds_Objectiv.Tables(0).Rows(rat)(28)) And CompatMode And perflev > 0 Then
                                    nst = telemen
                                Else
                                    nst = perflev
                                End If
                                If nst > 0 Then
                                    'If oObjectiv.fields("env_factor").value Or oObjectiv.fields("chaintype").value = 1 Then'
                                    Dim ppt As String
                                    If ds_Objectiv.Tables(0).Rows(rat)(28) Or ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Then
                                        ppt = "Performance Levels: "
                                    Else
                                        ppt = "Secondary Scale: "
                                    End If
                                    ScalShow(ppt, rat)
                                End If
                            End If
                            '* print schedule
                            If Not ds_Objectiv.Tables(0).Rows(rat)(44) Then '("amatarget").value Then
                                Try
                                    Schedule_Connection.Open()
                                    Schedule_Cmd = Schedule_Connection.CreateCommand
                                Catch ex As Exception
                                    'MsgBox("Error:  Unable to open connection for Schedule report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                                End Try
                                Dim sqw As String = " where schedule.obj_key=" + ds_Objectiv.Tables(0).Rows(rat)(31).ToString.Trim
                                Dim sq As String = "select substring(CONVERT(nvarchar(30), T_TIME,100),12,7) AS TTIME,anytime,anyper,durationhr,durationmn,schedule.location,sunday,rsunday,monday,rmonday,tuesday,rtuesday,wednesday,rwednesday,thursday,rthursday,friday,rfriday,saturday,rsaturday,ranytime,ranyper,"
                                sq = sq + "isnull(staff.ffirst,'                ') as resfirst, isnull(staff.llast,'                ') as reslast, cast(ttime as datetime) as ordertime from schedule left outer join staff on schedule.resp_key=staff.staff_key " + sqw + " and IsDate(schedule.ttime)=1 union all "
                                sq = sq + "select ttime,anytime,anyper,durationhr,durationmn,schedule.location,sunday,rsunday,monday,rmonday,tuesday,rtuesday,wednesday,rwednesday,thursday,rthursday,friday,rfriday,saturday,rsaturday,ranytime,ranyper,"
                                sq = sq + "isnull(staff.ffirst,'                ') as resfirst, isnull(staff.llast,'                ') as reslast, cast('1/1/1900' as datetime) as ordertime from schedule left outer join staff on schedule.resp_key=staff.staff_key " + sqw + " and not IsDate(schedule.ttime)=1 "
                                sq = sq.ToUpper
                                Dim sord As String = " order by ordertime"
                                sord = sord.ToUpper
                                Dim squery As String = sq + sord
                                Try
                                    Schedule_Cmd.CommandText = squery
                                    da_Schedule.SelectCommand = Schedule_Cmd
                                    da_Schedule.Fill(ds_Schedule, "schedule")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                Dim HasSched As Boolean = ds_Schedule.Tables(0).Rows.Count > 0 'Not oSchedule.eof

                                If san <> "S" Then
                                    If ds_Schedule.Tables(0).Rows.Count > 0 Then 'Not oSchedule.eof Then
                                        .Selection.Font.Size = 10
                                        .Selection.Font.Bold = True
                                        .Selection.TypeText("Schedule:")
                                        .Selection.TypeParagraph()
                                        Dim blob As Integer
                                        For blob = 0 To ds_Schedule.Tables(0).Rows.Count - 1 'Do While Not oSchedule.eof
                                            Try
                                                .ActiveDocument.Tables.Add(.Selection.Range, 1, 1)
                                            Catch ex As Exception
                                            End Try
                                            WordTableDex = WordTableDex + 1
                                            If WordTableDex > .ActiveDocument.Tables.count Then
                                                WordTableDex = .ActiveDocument.Tables.count
                                            End If
                                            .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 558
                                            If Val(.Application.Version) >= 9.0 Then
                                                With .ActiveDocument.Tables(WordTableDex)
                                                    .LeftPadding = 6
                                                    .RightPadding = 6
                                                    .TopPadding = 6
                                                End With
                                            Else
                                                .ActiveDocument.Tables(WordTableDex).Rows.SetLeftIndent(4, 0)
                                                .ActiveDocument.Tables(WordTableDex).Rows.SpaceBetweenColumns = 18
                                                .ActiveDocument.Tables(WordTableDex).Columns(1).Width = .ActiveDocument.Tables(WordTableDex).Columns(1).Width - 10
                                                .Selection.Font.Size = 3
                                                .Selection.TypeParagraph()
                                            End If
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                                            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                                            .Selection.ParagraphFormat.TabStops.ClearAll()
                                            .Selection.ParagraphFormat.TabStops.Add(279, 1) ' Position:=InchesToPoints(3), Alignment:=wdAlignTabCenter, Leader:=wdTabLeaderSpaces
                                            .Selection.ParagraphFormat.TabStops.Add(543, 2) ' Position:=InchesToPoints(6), Alignment:=wdAlignTabRight, Leader:=wdTabLeaderSpaces
                                            If "" = ds_Schedule.Tables(0).Rows(blob)(0) Then
                                                .Selection.Font.Size = 10
                                                .Selection.TypeText("Train " + ds_Schedule.Tables(0).Rows(blob)(1).ToString.Trim + " times per " + ds_Schedule.Tables(0).Rows(blob)(2).Trim)
                                                .Selection.TypeText(vbTab)
                                            Else
                                                .Selection.Font.Size = 10
                                                .Selection.Font.Bold = True
                                                .Selection.TypeText("Time: ")
                                                .Selection.Font.Bold = False
                                                .Selection.TypeText(ds_Schedule.Tables(0).Rows(blob)(0))
                                                .Selection.TypeText(vbTab)
                                            End If
                                            Dim Durastring As String = ""
                                            If ds_Schedule.Tables(0).Rows(blob)(3) > 0 Then '("durationhr").value > 0 Then
                                                Durastring = Durastring + ds_Schedule.Tables(0).Rows(blob)(3).ToString.Trim + " Hours"
                                                If ds_Schedule.Tables(0).Rows(blob)(4) > 0 Then '("durationmn").value > 0 Then
                                                    Durastring = Durastring + ", "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(4) > 0 Then 'oSchedule.fields("durationmn").value > 0 Then
                                                Durastring = Durastring + ds_Schedule.Tables(0).Rows(blob)(4).ToString.Trim + " Minutes"
                                            End If
                                            .Selection.Font.Size = 10
                                            .Selection.Font.Bold = True
                                            .Selection.TypeText("Duration: ")
                                            .Selection.Font.Bold = False
                                            .Selection.TypeText(Trim(Durastring))
                                            .Selection.TypeText(vbTab)
                                            .Selection.Font.Size = 10
                                            .Selection.Font.Bold = True
                                            .Selection.TypeText("Location: ")
                                            .Selection.Font.Bold = False
                                            .Selection.TypeText(ds_Schedule.Tables(0).Rows(blob)(5).Trim)
                                            .Selection.TypeParagraph()

                                            Dim RecordDays As String = ""
                                            Dim TrainDays As String = ""
                                            If ds_Schedule.Tables(0).Rows(blob)(7) Then '("rsunday").value Then
                                                RecordDays = RecordDays + "Sunday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(6) Then 'oSchedule.fields("sunday").value Then
                                                    TrainDays = TrainDays + "Sunday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(9) Then 'oSchedule.fields("rmonday").value Then
                                                RecordDays = RecordDays + "Monday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(9) Then 'oSchedule.fields("monday").value Then
                                                    TrainDays = TrainDays + "Monday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(11) Then 'oSchedule.fields("rtuesday").value Then
                                                RecordDays = RecordDays + "Tuesday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(10) Then ' oSchedule.fields("tuesday").value Then
                                                    TrainDays = TrainDays + "Tuesday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(13) Then 'oSchedule.fields("rwednesday").value Then
                                                RecordDays = RecordDays + "Wednesday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(12) Then 'oSchedule.fields("wednesday").value Then
                                                    TrainDays = TrainDays + "Wednesday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(15) Then 'oSchedule.fields("rthursday").value Then
                                                RecordDays = RecordDays + "Thursday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(14) Then 'oSchedule.fields("thursday").value Then
                                                    TrainDays = TrainDays + "Thursday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(17) Then 'oSchedule.fields("rfriday").value Then
                                                RecordDays = RecordDays + "Friday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(16) Then 'oSchedule.fields("friday").value Then
                                                    TrainDays = TrainDays + "Friday, "
                                                End If
                                            End If
                                            If ds_Schedule.Tables(0).Rows(blob)(19) Then 'oSchedule.fields("rsaturday").value Then
                                                RecordDays = RecordDays + "Saturday, "
                                            Else
                                                If ds_Schedule.Tables(0).Rows(blob)(18) Then 'oSchedule.fields("saturday").value Then
                                                    TrainDays = TrainDays + "Saturday, "
                                                End If
                                            End If
                                            If Not RecordDays = Nothing Then
                                                RecordDays = RecordDays.Substring(0, RecordDays.Length - 2) ', 1, Len(recorddays) - 2)
                                            End If
                                            If Not TrainDays = Nothing Then
                                                TrainDays = TrainDays.Substring(0, TrainDays.Length - 2) ', 1, Len(traindays) - 2)
                                            End If
                                            If RecordDays = "Sunday, Monday, Tuesday, Wednesday, Thursday, Friday, Saturday" Then
                                                RecordDays = "Every Day"
                                            End If
                                            If TrainDays = "Sunday, Monday, Tuesday, Wednesday, Thursday, Friday, Saturday" Then
                                                TrainDays = "Every Day"
                                            End If
                                            If "" = ds_Schedule.Tables(0).Rows(blob)(0).Trim Then
                                                .Selection.Font.Size = 10
                                                .Selection.TypeText("Record Data " + ds_Schedule.Tables(0).Rows(blob)(20).ToString.Trim + " times per " + ds_Schedule.Tables(0).Rows(blob)(21).Trim)
                                                .Selection.TypeParagraph()

                                            Else
                                                .Selection.Font.Size = 10
                                                .Selection.Font.Bold = True
                                                .Selection.TypeText("Train and Record Data: ")
                                                .Selection.Font.Bold = False
                                                .Selection.TypeText(RecordDays)
                                                .Selection.TypeParagraph()
                                                If "" <> TrainDays Then
                                                    .Selection.Font.Size = 10
                                                    .Selection.Font.Bold = True
                                                    .Selection.TypeText("Train Only: ")
                                                    .Selection.Font.Bold = False
                                                    .Selection.TypeText(TrainDays)
                                                    .Selection.TypeParagraph()
                                                End If
                                                .Selection.Font.Size = 10
                                                .Selection.Font.Bold = True
                                                .Selection.Font.Bold = False
                                                .Selection.TypeText(vbTab)

                                            End If
                                            .Selection.Font.Size = 10
                                            .Selection.Font.Bold = True
                                            .Selection.TypeText("Trainer:  ")
                                            .Selection.Font.Bold = False
                                            .Selection.TypeText(ds_Schedule.Tables(0).Rows(blob)(22).Trim + " " + ds_Schedule.Tables(0).Rows(blob)(23).Trim)
                                            .Selection.Font.Size = 3
                                            .Selection.TypeParagraph()
                                            .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                            .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                                            .Selection.TypeParagraph()
                                        Next
                                    End If
                                End If
                            End If

                            perflev = ds_Objectiv.Tables(0).Rows(rat)(27) '("perflevelcount").value
                            If perflev > 0 Then
                                Dim worksteps As String = ds_Objectiv.Tables(0).Rows(rat)(26) '("perflevel").value
                                nst = perflev
                                Dim nrow As Integer = Math.Floor((nst + 1) / 2)
                                Dim thecol(Math.Max(0, nst)) As String
                                Dim maxlen As Integer = 0
                                Dim z, colct, rowct As Integer
                                For z = 0 To nst
                                    thecol(z) = mline(worksteps, z).Trim
                                    maxlen = Math.Max(maxlen, thecol(z).length)
                                Next
                                If maxlen > 50 Then
                                    colct = 1
                                    nrow = nst
                                Else
                                    colct = 2
                                    rowct = 1 + Math.Floor((perflev - 1) / colct)
                                End If
                                ReDim Preserve thecol(perflev)
                            End If

                            'If oObjectiv.fields("env_factor").value Or oObjectiv.fields("chaintype").value = 1 Then
                            If ds_Objectiv.Tables(0).Rows(rat)(28) Or ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Then
                                nst = ds_Objectiv.Tables(0).Rows(rat)(25) '("taskanalcount").value
                                If nst > 0 Then
                                    Dim ppt As String
                                    'If oObjectiv.fields("env_factor").value Or oObjectiv.fields("chaintype").value = 1 Then
                                    If ds_Objectiv.Tables(0).Rows(rat)(28) Or ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Then
                                        ppt = "Performance Levels: "
                                    Else
                                        ppt = "Secondary Scale: "
                                    End If
                                    ScalShow(ppt, rat)
                                End If
                            End If
                            Dim RealDates As Integer = 0
                            Dim DateRayLen As Integer
                            If dcform Then
                                DateRayLen = RayOfDates(rat)
                                If numit > 0 Then
                                    If Not dcform Then
                                        'ElseIf oObjectiv.fields("chaintype").value = 1 Or (oObjectiv.fields("env_factor").value And RealDates > 0) Then
                                    ElseIf ds_Objectiv.Tables(0).Rows(rat)(30) = 1 _
                                    Or (ds_Objectiv.Tables(0).Rows(rat)(28) And RealDates > 0) Then
                                        ttgrid(rat, DateRayLen)
                                    ElseIf ds_Objectiv.Tables(0).Rows(rat)(28) Then '("env_factor").value Then
                                        efgrid(rat)
                                    ElseIf Fakett Then
                                        ttgrid(rat, DateRayLen)
                                    Else
                                        ChainGrid(rat, perflev, DateRayLen, pgsteps)
                                    End If
                                End If
                                If zadx < adx Then
                                    .Selection.InsertBreak(wdSectionBreakNextPage)
                                End If
                            Else
                                '*.Selection.InsertBreak(wdSectionBreakNextPage)
                            End If
                        Next
                        '*.Selection.InsertBreak(wdSectionBreakNextPage)
                        nra = wasnra
                        nbf = wasnbf
                        ds_Schedule.Clear()
                    Next
                End With
            End If
        End If
        If Not FoundOne Then
            MsgBox("No records meet this criteria", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            'saidnone = True
        Else
            oWord.Selection.EndKey(wdStory)
            oWord.Selection.Delete(wdCharacter, 1)
            If glCustomCalif And "" <> ReportForm.docutitle Then
                oWord.ActiveDocument.SaveAs(Path.GetTempPath + ReportForm.docutitle.Trim)
            End If
            If "" = ReportForm.docutitle Then
                Dim WordUpForm As New WordUp
                WordUpForm.ShowDialog()
            End If
            Try
                oWord.ActiveDocument.close(0)
                oWord.quit()
            Catch ex As Exception

            End Try
            ds_Objectiv.Dispose()
            ds_Objectiv.Dispose()
            ds_Schedule.Dispose()
            da_Schedule.Dispose()
            Try
                Clients_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub

    Public Function RayOfDates(ByRef rat As Integer) As Integer
        '*sele schedule
        Dim mo As Integer = 0
        Dim tu As Integer = 0
        Dim we As Integer = 0
        Dim th As Integer = 0
        Dim fr As Integer = 0
        Dim sa As Integer = 0
        Dim su As Integer = 0
        Dim weekses(6) As Integer
        weekses(0) = 0
        weekses(1) = 0
        weekses(2) = 0
        weekses(3) = 0
        weekses(4) = 0
        weekses(5) = 0
        weekses(6) = 0
        Dim perday As Integer = 0
        Dim perweek As Integer = 0
        Dim permonth As Integer = 0
        Dim peryear As Integer = 0
        Dim xperday As Integer = 0
        Dim xperweek As Integer = 0
        Dim xpermonth As Integer = 0
        Dim xperyear As Integer = 0
        If Not ds_Objectiv.Tables(0).Rows(rat)(44) Then '("amatarget").value Then
            If ds_Schedule.Tables(0).Rows.Count > 0 Then
                'If Not oSchedule.bof Then
                '    oSchedule.movefirst()
                'End If
                'If Not (oSchedule.eof Or oSchedule.bof) Then

                ' 0. TTIME   
                ' 1. ANYTIME 
                ' 2. ANYPER 
                ' 3. DURATIONHR 
                ' 4. DURATIONMN 
                ' 5. LOCATION             
                ' 6. SUNDAY 
                ' 7. RSUNDAY 
                ' 8. MONDAY 
                ' 9. RMONDAY 
                '10. TUESDAY 
                '11. RTUESDAY 
                '12. WEDNESDAY 
                '13. RWEDNESDAY 
                '14. THURSDAY 
                '15. RTHURSDAY 
                '16. FRIDAY 
                '17. RFRIDAY 
                '18. SATURDAY 
                '19. RSATURDAY 
                '20. RANYTIME 
                '21. RANYPER 
                '22. RESFIRST         
                '23. RESLAST
                '24. ORDERTIME

                Dim cow As Integer
                For cow = 0 To ds_Schedule.Tables(0).Rows.Count - 1 'Do While Not oSchedule.eof
                    ' 7. RSUNDAY 
                    If ds_Schedule.Tables(0).Rows(cow)(7) Then '("rsunday").value Then
                        weekses(0) = weekses(0) + 1
                    End If
                    ' 9. RMONDAY 
                    If ds_Schedule.Tables(0).Rows(cow)(9) Then '("rmonday").value Then
                        weekses(1) = weekses(1) + 1
                        mo = mo + 1
                    End If
                    '11. RTUESDAY 
                    If ds_Schedule.Tables(0).Rows(cow)(11) Then '("rtuesday").value Then
                        weekses(2) = weekses(2) + 1
                        tu = tu + 1
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(13) Then '("rwednesday").value Then
                        weekses(3) = weekses(3) + 1
                        we = we + 1
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(15) Then '("rthursday").value Then
                        weekses(4) = weekses(4) + 1
                        th = th + 1
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(17) Then '("rfriday").value Then
                        weekses(5) = weekses(5) + 1
                        fr = fr + 1
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(19) Then '("rsaturday").value Then
                        weekses(6) = weekses(6) + 1
                        sa = sa + 1
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(21).Trim = "Day" Then '("ranyper").value = "Day" Then
                        perday = perday + 1
                        xperday = xperday + ds_Schedule.Tables(0).Rows(cow)(20) '("ranytime").value
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(21).Trim = "Week" Then '("ranyper").value = "Week" Then
                        perweek = perweek + 1
                        xperweek = xperweek + ds_Schedule.Tables(0).Rows(cow)(20) '("ranytime").value
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(21).Trim = "Month" Then '("ranyper").value = "Month" Then
                        permonth = permonth + 1
                        xpermonth = xpermonth + ds_Schedule.Tables(0).Rows(cow)(20) '("ranytime").value
                    End If
                    If ds_Schedule.Tables(0).Rows(cow)(21).Trim = "Year" Then '("ranyper").value = "Year" Then
                        peryear = peryear + 1
                        xperyear = xperyear + ds_Schedule.Tables(0).Rows(cow)(20) '("ranytime").value
                    End If
                Next
            End If
            Dim numdat As Integer = DateDiff(DateInterval.Day, nbf, nra) 'nra + 1 - nbf
            numit = 0
            Dim z, dowdex As Integer
            Dim disdate As Date
            For z = 0 To numdat - 1
                disdate = DateAdd(DateInterval.Day, z, nbf)
                dowdex = disdate.DayOfWeek
                numit = numit + weekses(dowdex)
                numit = numit + perday
                numit = numit + (xperweek * (perweek / 7))
                numit = numit + (xpermonth * (permonth / 30.4375))
                numit = numit + (xperyear * (peryear / 365.25))
                '!'	  numit=numit+(perweek/7)
                '!'	  numit=numit+(permonth/30.4375)
                '!'	  numit=numit+(peryear/365.25)
            Next
            Dim dtd As Integer = 0
            numit = Math.Ceiling(numit) 'Int(numit) + IIf(numit = Int(numit), 0, 1)
            If numit > 0 Then
                ReDim SkedDates(numit - 1)
                dtd = 0
                For z = 0 To numdat - 1
                    disdate = DateAdd(DateInterval.Day, z, nbf)
                    dowdex = disdate.DayOfWeek
                    If weekses(dowdex) > 0 Then
                        SkedDates(dtd) = disdate
                        dtd = dtd + 1
                    End If
                    '    Dim zz As Integer
                    '    For zz = 0 To disdate.DayOfWeek 'weekses(dowdex)
                    '        If ReportForm.dodates Then
                    '            SkedDates(dtd) = disdate 'nbf + z - 1)
                    '        End If
                    '        dtd = dtd + 1
                    '    Next
                Next
            Else
                If ds_Objectiv.Tables(0).Rows(rat)(30) = 1 Then '("chaintype").value = 1 Then
                    numit = 14
                ElseIf ds_Objectiv.Tables(0).Rows(rat)(28) Then '("env_factor").value Then
                    If telemen > 10 Then
                        numit = 7
                    Else
                        numit = 20
                    End If
                Else
                    numit = 20
                End If
                ReDim SkedDates(numit)
            End If
        Else
                    numit = 0
        End If

        Return numit
    End Function
    Public Sub ScalShow(ByRef Prompter As String, ByRef rat As Integer)
        Dim maxlen As Integer = 0
        Dim WorkSteps As String
        Dim nst As Integer
        If Prompter = "Progress Steps: " _
        Or (Prompter = "ABC Factors: " And ds_Objectiv.Tables(0).Rows(rat)(23) > 0) Then '("progstepscount").value > 0) Then
            WorkSteps = ds_Objectiv.Tables(0).Rows(rat)(22) '("progsteps").value
            nst = ds_Objectiv.Tables(0).Rows(rat)(23) '("progstepscount").value
        ElseIf Prompter = "Task Elements: " _
        Or (Prompter = "ABC Factors: " And ds_Objectiv.Tables(0).Rows(rat)(25) > 0) _
        Or Prompter = "Secondary Scale: " Then '("taskanalcount").value > 0) Or Prompter = "Secondary Scale: " Then
            WorkSteps = ds_Objectiv.Tables(0).Rows(rat)(24) '("taskanal").value
            nst = ds_Objectiv.Tables(0).Rows(rat)(25) '("taskanalcount").value
        ElseIf Prompter = "Performance Levels: " Or Prompter = "Scale: " Then
            WorkSteps = ds_Objectiv.Tables(0).Rows(rat)(26) '("perflevel").value
            nst = ds_Objectiv.Tables(0).Rows(rat)(27) '("perflevelcount").value
        End If
        Dim nrow As Integer = Math.Floor(((nst + 1) / 2)) 'Int((nst + 1) / 2)
        Dim tcol(Math.Max(0, nst - 1)) As String '[max(1,nst)]
        Dim z As Integer
        For z = 0 To nst - 1
            tcol(z) = mline(WorkSteps, z)
            maxlen = Math.Max(maxlen, tcol(z).Length)
        Next
        Dim colct As Integer
        If maxlen > 50 Then
            colct = 1
            nrow = nst
        Else
            colct = 1
        End If
        With oWord
            .Selection.TypeParagraph()
            .Selection.Font.Bold = True
            .Selection.Font.Size = 10
            .Selection.TypeText(Prompter)
            .Selection.Font.Bold = False
            Dim decreaseadjust As Integer = IIf(Prompter <> "Progress Steps" Or ds_Objectiv.Tables(0).Rows(rat)(34), 0, 1)
            If maxlen > 50 Then
                Try
                    .ActiveDocument.Tables.Add(.Selection.Range, nrow, 2)
                Catch ex As Exception
                End Try
                WordTableDex = WordTableDex + 1
                If WordTableDex > .ActiveDocument.Tables.count Then
                    WordTableDex = .ActiveDocument.Tables.count
                End If
                If Val(.Application.Version) >= 9.0 Then
                    With .ActiveDocument.Tables(WordTableDex)
                        .TopPadding = 3
                        .BottomPadding = 3
                        .LeftPadding = 6
                        .RightPadding = 6
                    End With
                End If
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 32
                .ActiveDocument.Tables(WordTableDex).Columns(2).Width = 526
                For z = 0 To nst - 1
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 10
                    .Selection.TypeText((z - decreaseadjust).ToString.Trim)
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 10
                    .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 10
                    .Selection.TypeText(tcol(z))
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 10
                    .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                    .Selection.MoveRight() ' Unit:=wdCell, Count:=1

                Next
            Else
                If nrow > 0 Then
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, nrow, 4)
                    Catch ex As Exception
                    End Try
                    WordTableDex = WordTableDex + 1
                    If WordTableDex > .ActiveDocument.Tables.count Then
                        WordTableDex = .ActiveDocument.Tables.count
                    End If
                    If Val(.Application.Version) >= 9.0 Then
                        With .ActiveDocument.Tables(WordTableDex)
                            .TopPadding = 3
                            .BottomPadding = 3
                            .LeftPadding = 6
                            .RightPadding = 6
                        End With
                    End If
                    Dim k As Integer
                    For k = 1 To nrow
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(1).width = 26
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(2).width = 253
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(3).width = 26
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(4).width = 253
                        '!'	      .ActiveDocument.Tables(wordtabledex).Columns(1).Width = 26
                        '!'	      .ActiveDocument.Tables(wordtabledex).Columns(2).Width = 253
                        '!'	      .ActiveDocument.Tables(wordtabledex).Columns(3).Width = 26
                        '!'	      .ActiveDocument.Tables(wordtabledex).Columns(4).Width = 253
                    Next
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                    Dim stno, stno2 As Integer
                    For z = 1 To nrow
                        '!'	    do case
                        '!'	    case pagerows>=nrow
                        '!'	      stno=z
                        '!'	      stno2=z+nrow
                        '!'	    case z>pagerows
                        '!'	      stno=pagerows*2+(z-pagerows)
                        '!'	      stno2=z+nrow
                        '!'	    otherwise
                        stno = z
                        stno2 = z + nrow
                        '!'	    endcase
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.Font.Size = 10
                        .Selection.TypeText((stno - decreaseadjust).ToString.Trim)
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.Font.Size = 10
                        .Selection.TypeText(tcol(stno - 1))
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                        If stno2 <= nst Then
                            .Selection.Font.Size = 3
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 10
                            .Selection.TypeText((stno2 - decreaseadjust).ToString.Trim)
                            .Selection.Font.Size = 3
                            .Selection.TypeParagraph()
                            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                            .Selection.Font.Size = 3
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 10
                            .Selection.TypeText(tcol(stno2 - 1))
                            .Selection.Font.Size = 3
                            .Selection.TypeParagraph()
                            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                        Else
                            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                            .Selection.MoveRight() ' Unit:=wdCell, Count:=1

                        End If
                        .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                    Next
                End If
            End If
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
        End With
    End Sub
    Public Sub ChainGrid(ByRef rat As Integer, ByRef PerfLev As Integer, ByRef DateRayLen As Integer, ByRef pgsteps As Integer)
        With oWord
            Dim k, z As Integer
            If ds_Objectiv.Tables(0).Rows(rat)(34) Then '("increase").value Then
                .Selection.TypeParagraph()
                If CompatMode And PerfLev > 0 And telemen > 0 Then
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, DateRayLen + 1, 8)
                    Catch ex As Exception
                    End Try
                ElseIf CompatMode And PerfLev > 0 Then
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, DateRayLen + 1, 7)
                    Catch ex As Exception
                    End Try
                Else
                    Try
                        .ActiveDocument.Tables.Add(.Selection.Range, DateRayLen + 1, 6)
                    Catch ex As Exception
                    End Try
                End If

                WordTableDex = WordTableDex + 1
                If WordTableDex > .ActiveDocument.Tables.count Then
                    WordTableDex = .ActiveDocument.Tables.count
                End If
                If Val(.Application.Version) >= 9.0 Then
                    With .ActiveDocument.Tables(WordTableDex)
                        .LeftPadding = 6
                        .RightPadding = 6
                    End With
                End If
                For k = 0 To DateRayLen
                    If CompatMode And PerfLev > 0 And telemen > 0 Then
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(1).width = 89
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(2).width = 40
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(3).width = 40
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(4).width = 40
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(5).width = 63
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(6).width = 54
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(7).width = 54
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(8).width = 173
                    ElseIf CompatMode And PerfLev > 0 Then
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(1).width = 96
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(2).width = 40
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(3).width = 40
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(4).width = 71
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(5).width = 64
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(6).width = 64
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(7).width = 182
                    Else
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(1).width = 103
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(2).width = 49
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(3).width = 77
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(4).width = 70
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(5).width = 70
                        .ActiveDocument.tables(WordTableDex).rows(k).cells(6).width = 189
                    End If
                Next
            Else
                Try
                    .ActiveDocument.Tables.Add(.Selection.Range, DateRayLen + 1, 5)
                Catch ex As Exception
                End Try
                WordTableDex = WordTableDex + 1
                If WordTableDex > .ActiveDocument.Tables.count Then
                    WordTableDex = .ActiveDocument.Tables.count
                End If
                If Val(.Application.Version) >= 9.0 Then
                    With .ActiveDocument.Tables(WordTableDex)
                        .LeftPadding = 6
                        .RightPadding = 6
                    End With
                End If
                For k = 0 To DateRayLen
                    .ActiveDocument.tables(WordTableDex).rows(k).cells(1).width = 117
                    .ActiveDocument.tables(WordTableDex).rows(k).cells(2).width = 63
                    .ActiveDocument.tables(WordTableDex).rows(k).cells(3).width = 91
                    .ActiveDocument.tables(WordTableDex).rows(k).cells(4).width = 84
                    .ActiveDocument.tables(WordTableDex).rows(k).cells(5).width = 203
                Next
            End If
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
            .Selection.Font.Bold = True
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.TypeText("Date")
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.MoveRight()

            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            If pgsteps > 0 Then
                .Selection.TypeText("Step")
            Else
                .Selection.TypeText("Count")
            End If
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.MoveRight()

            If CompatMode And PerfLev > 0 Then
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                If telemen > 0 Then
                    .Selection.TypeText("Scale 1")
                Else
                    .Selection.TypeText("Scale")
                End If
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                .Selection.MoveRight()
            End If
            If CompatMode And PerfLev > 0 And telemen > 0 Then
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                .Selection.TypeText("Scale 2")
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                .Selection.MoveRight()
            End If

            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.TypeText("Minutes")
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.MoveRight()
            If ds_Objectiv.Tables(0).Rows(rat)(34) Then '("increase").value Then
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                .Selection.TypeText("Sessions")
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                .Selection.MoveRight()
            End If
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.TypeText("Initials")
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.MoveRight()
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.TypeText("Notes")
            .Selection.Rows.HeadingFormat = wdToggle
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 10
            .Selection.MoveRight()
            .Selection.MoveRight()
            For z = 0 To SkedDates.GetUpperBound(0) 'dateraylen
                .ActiveDocument.Tables(WordTableDex).Cell(z + 1, 1).Select()
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
                'If Type("skeddates[z]") = "D" Then
                .Selection.TypeText(SkedDates(z).ToString.Trim)
                'End If
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 10
            Next
            .Selection.EndKey(wdStory)
            .Selection.TypeParagraph()
            Try
                .ActiveDocument.Tables.Add(.Selection.Range, 1, 1)
            Catch ex As Exception
            End Try
            WordTableDex = WordTableDex + 1
            If WordTableDex > .ActiveDocument.Tables.count Then
                WordTableDex = .ActiveDocument.Tables.count
            End If
            .Selection.ParagraphFormat.TabStops.ClearAll()
            .Selection.ParagraphFormat.TabStops.Add(18, 0, 0)
            .Selection.ParagraphFormat.TabStops.Add(536, 0, 3)
            .Selection.ParagraphFormat.TabStops.Add(554, 2, 0)
            .Selection.Font.Size = 12
            If ds_Objectiv.Tables(0).Rows(rat)(4).ToUpper.IndexOf("BRASS") >= 0 _
            Or ds_Objectiv.Tables(0).Rows(rat)(4).ToUpper.IndexOf("BLUEGRASS") >= 0 Then
                .Selection.TypeText("Summarize data and progress toward outcome:    ")
            Else
                .Selection.TypeText("Notes:    ")
            End If
            .Selection.Font.Size = 16
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeText(vbTab)
            .Selection.TypeParagraph()
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.MoveDown()
            .Selection.MoveDown()
            .Selection.Font.Size = 10
        End With
    End Sub 'ChainGrid
    Public Sub ttgrid(ByRef rat As Integer, ByRef DateRayLen As Integer)
        With oWord
            Dim st As Integer = 0
            Dim nd As Integer = SkedDates.GetUpperBound(0) 'Math.Min(DateRayLen, 14)
            Dim ntt As Integer = ds_Objectiv.Tables(0).Rows(rat)(25) '("taskanalcount").value
            Dim ct As Integer
            Dim mem, out As String
            Dim z, _mline, memo_size As Integer
            Dim factoray() As String
            Do While st <= SkedDates.GetUpperBound(0) 'DateRayLen
                ct = 0
                If ReportForm.dodates Then
                    Try
                        .ActiveDocument.Tables.Add(oWord.Selection.Range, 1, 15)
                    Catch ex As Exception
                    End Try
                    WordTableDex = WordTableDex + 1
                    If WordTableDex > .ActiveDocument.Tables.count Then
                        WordTableDex = .ActiveDocument.Tables.count
                    End If
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                    .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 180
                    For z = 2 To 15
                        .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 27
                    Next
                    If Val(.Application.Version) >= 9.0 Then
                        With .ActiveDocument.Tables(WordTableDex)
                            .LeftPadding = 2
                            .RightPadding = 2
                        End With
                    End If
                    .ActiveDocument.Tables(WordTableDex).Rows.AllowBreakAcrossPages = 0
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 8
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                    For z = st To nd
                        'If Type("skeddates[z]") = "D" Then
                        .Selection.TypeText(GetMonthName(SkedDates(z)).Substring(0, 3) + " " + DatePart(DateInterval.Day, SkedDates(z)).ToString.Trim)
                        .Selection.MoveRight() ' Unit:=wdCell, Count:=1
                        'End If
                    Next
                    .Selection.MoveDown()
                    .Selection.MoveDown()
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 10
                    Try
                        .ActiveDocument.Tables.Add(oWord.Selection.Range, Math.Max(ntt, 1), 15)
                    Catch ex As Exception
                    End Try
                    WordTableDex = WordTableDex + 1
                    If WordTableDex > .ActiveDocument.Tables.count Then
                        WordTableDex = .ActiveDocument.Tables.count
                    End If
                    .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 180
                    For z = 2 To 15
                        .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 27
                    Next
                    If Val(.Application.Version) >= 9.0 Then
                        With .ActiveDocument.Tables(WordTableDex)
                            .LeftPadding = 2
                            .RightPadding = 2
                        End With
                    End If
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 8
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                    mem = ds_Objectiv.Tables(0).Rows(rat)(24).Trim '("taskanal").value)
                    ct = 0
                    memo_size = memlines(mem)
                    ntt = memo_size
                    ReDim factoray(Math.Max(0, ntt))
                    factoray(0) = ""
                    out = ""
                    _mline = 0
                    For z = 0 To ntt
                        factoray(z) = mline(mem, z, _mline)
                    Next

                    For z = 0 To ntt
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.Font.Size = 8
                        .Selection.TypeText(factoray(z).Trim)
                        .Selection.Font.Size = 3
                        .Selection.TypeParagraph()
                        .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                        ct = ct + 1
                    Next
                    .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                    .Selection.MoveDown() ' Unit:=wdLine, Count:=1
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 8
                Else
                    Try
                        .ActiveDocument.Tables.Add(oWord.Selection.Range, 1, 15)
                    Catch ex As Exception
                    End Try
                    WordTableDex = WordTableDex + 1
                    If WordTableDex > .ActiveDocument.Tables.count Then
                        WordTableDex = .ActiveDocument.Tables.count
                    End If
                    .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 180
                    For z = 2 To 15
                        .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 27
                    Next
                    If Val(.Application.Version) >= 9.0 Then
                        With .ActiveDocument.Tables(WordTableDex)
                            .LeftPadding = 2
                            .RightPadding = 2
                        End With
                    End If
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                    .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                    .Selection.Font.Name = "Arial"
                    .Selection.Font.Size = 8
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 8
                    .Selection.TypeText("Number of Instances")
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                    ct = ct + 1
                End If
                .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 8
                Try
                    .ActiveDocument.Tables.Add(oWord.Selection.Range, 2 + IIf(ReportForm.dodates, 0, 1), 15)
                Catch ex As Exception
                End Try
                WordTableDex = WordTableDex + 1
                If WordTableDex > .ActiveDocument.Tables.count Then
                    WordTableDex = .ActiveDocument.Tables.count
                End If
                .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 180
                For z = 2 To 15
                    .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 27
                Next
                If Val(.Application.Version) >= 9.0 Then
                    With .ActiveDocument.Tables(WordTableDex)
                        .LeftPadding = 2
                        .RightPadding = 2
                    End With
                End If
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
                .Selection.Font.Name = "Arial"
                .Selection.Font.Size = 8
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 8
                .Selection.TypeText("Minutes")
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 8
                .Selection.TypeText("Initials")
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                If Not ReportForm.dodates Then
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.Font.Size = 8
                    .Selection.TypeText("Date")
                    .Selection.Font.Size = 3
                    .Selection.TypeParagraph()
                    .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                    ct = ct + 1
                End If
                .Selection.MoveDown() ' Unit:=wdCell, Count:=1
                .Selection.Font.Size = 3
                .Selection.TypeParagraph()
                .Selection.Font.Size = 8
                st = nd + 1
                nd = SkedDates.GetUpperBound(0) 'Math.Min(DateRayLen, st + 13)
            Loop
        End With
    End Sub

    Public Sub efgrid(ByRef rat As Integer)
        Dim numef As Integer = ds_Objectiv.Tables(0).Rows(rat)(25) '("taskanalcount").value
        Dim factoray(numef) As String
        Dim mem As String = ds_Objectiv.Tables(0).Rows(rat)(24) '("taskanal").value)
        Dim ct As Integer = 0
        Dim memo_size As Integer = memlines(mem)
        Dim out As String = ""
        Dim _mline As Integer = 0
        Dim z, stt, ndd, nmf As Integer
        For z = 0 To numef
            factoray(z) = mline(mem, z, _mline)
        Next
        Dim numpl As Integer = ds_Objectiv.Tables(0).Rows(rat)(27) '("perflevelcount").value
        ReDim scalez(numpl)
        mem = ds_Objectiv.Tables(0).Rows(rat)(26) '("perflevel").value)
        ct = 0
        memo_size = memlines(mem)
        out = ""
        _mline = 0
        For z = 0 To numpl
            scalez(z) = mline(mem, 1, _mline)
        Next
        If numef > 10 Then
            'pass1 = True
            For z = 1 To 6
                stt = 1
                ndd = 10
                Do While stt <= numef
                    efhead(stt, ndd, numpl)
                    eftable(1)
                    stt = stt + 10
                    ndd = ndd + 10
                Loop
            Next
        Else
            nmf = numef
            efhead(1, nmf, numpl)
            eftable(31)
        End If
    End Sub 'efgrid
    Public Sub efhead(ByRef st As Integer, ByVal nd As Integer, ByRef numpl As Integer)
        With oWord
            Dim z As Integer
            Try
                .ActiveDocument.Tables.Add(oWord.Selection.Range, 1, 13)
            Catch ex As Exception
            End Try
            WordTableDex = WordTableDex + 1
            If WordTableDex > .ActiveDocument.Tables.count Then
                WordTableDex = .ActiveDocument.Tables.count
            End If
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
            .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 77
            .ActiveDocument.Tables(WordTableDex).Columns(2).Width = 71
            .ActiveDocument.Tables(WordTableDex).Columns(3).Width = 30
            For z = 4 To 13
                .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 38
            Next
            If Val(.Application.Version) >= 9.0 Then
                With .ActiveDocument.Tables(WordTableDex)
                    .LeftPadding = 2
                    .RightPadding = 2
                End With
            End If

            .Selection.Font.Name = "Arial"
            .Selection.Font.Size = 12
            .Selection.TypeText("Date")
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.TypeText("Time")
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.Font.Size = 10
            .Selection.TypeText("Init.")
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.Font.Size = 7
            For z = st To Math.Max(nd, st + 9)
                If z <= numpl Then
                    .Selection.Font.Size = 7
                    .Selection.TypeText(scalez(z))
                End If
                .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            Next
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 8
        End With
    End Sub 'efhead
    Public Sub eftable(ByRef rowcount As Integer)
        With oWord
            Dim z As Integer
            Try
                .ActiveDocument.Tables.Add(oWord.Selection.Range, 1, 13)
            Catch ex As Exception
            End Try
            WordTableDex = WordTableDex + 1
            If WordTableDex > .ActiveDocument.Tables.count Then
                WordTableDex = .ActiveDocument.Tables.count
            End If
            .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 77
            .ActiveDocument.Tables(WordTableDex).Columns(2).Width = 71
            .ActiveDocument.Tables(WordTableDex).Columns(3).Width = 30
            For z = 4 To 13
                .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 38
            Next
            If Val(.Application.Version) >= 9.0 Then
                With .ActiveDocument.Tables(WordTableDex)
                    .LeftPadding = 2
                    .RightPadding = 2
                End With
            End If
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderLeft).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderRight).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
            .ActiveDocument.Tables.Item(WordTableDex).Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
            .Selection.MoveDown()
            .Selection.Font.Size = 10
            .Selection.TypeParagraph()
            .Selection.Font.Size = 8
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.MoveRight() ' Unit:=wdCell, Count:=1
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 8
            Try
                .ActiveDocument.Tables.Add(oWord.Selection.Range, 1, 13)
            Catch ex As Exception
            End Try
            WordTableDex = WordTableDex + 1
            If WordTableDex > .ActiveDocument.Tables.count Then
                WordTableDex = .ActiveDocument.Tables.count
            End If
            .ActiveDocument.Tables(WordTableDex).Columns(1).Width = 77
            .ActiveDocument.Tables(WordTableDex).Columns(2).Width = 71
            .ActiveDocument.Tables(WordTableDex).Columns(3).Width = 30
            For z = 4 To 13
                .ActiveDocument.Tables(WordTableDex).Columns(z).Width = 38
            Next
            If Val(.Application.Version) >= 9.0 Then
                With .ActiveDocument.Tables(WordTableDex)
                    .LeftPadding = 2
                    .RightPadding = 2
                End With
            End If
            .Selection.MoveDown()
            .Selection.Font.Size = 3
            .Selection.TypeParagraph()
            .Selection.Font.Size = 8
        End With
    End Sub 'eftable
    '*----------------------------------------------------------------------------------------------
    '* Get tab labels from Screen Prompt
    '*----------------------------------------------------------------------------------------------

    Public Sub LoadStratHdrs()

        '* Defined at top: public array aTabLabels[1,6]
        Dim I As Integer
        Dim recover As Boolean = False
        For I = 0 To 5
            aTabLabels(0, I) = ""
        Next
        TabCount = 0

        Try
            Tables_Connection.Open()
            Tables_Cmd = Tables_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Tables report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try


        Dim sq As String = "select tabprompt, tabseq from screenprompt where upper(screen_id) = 'TRAINOBJ' and tabseq between 1 and 6 order by tabseq"
        Try
            Tables_Cmd.CommandText = sq
            da_Tables.SelectCommand = Tables_Cmd
            da_Tables.Fill(ds_Tables, "tabcount")
        Catch ex As Exception
            'MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            recover = True
        End Try

        If ds_Tables.Tables(0).Rows.Count > 0 Then 'oTabLabels.eof Then
            Dim z As Integer
            For z = 0 To ds_Tables.Tables(0).Rows.Count - 1 'Do While .not.oTabLabels.eof.and.tabcount < 6
                TabCount = TabCount + 1  ' Count Prompt defintions
                I = ds_Tables.Tables(0).Rows(z)(1) '("tabseq").value
                aTabLabels(0, I - 1) = ds_Tables.Tables(0).Rows(z)(0) 'oTabLabels.fields("tabprompt").value
            Next
        End If
        ds_Tables.Clear()
        If recover Then
            TabCount = 0
        End If
        Try
            Tables_Connection.Close()
        Catch ex As Exception
        End Try
        ds_Tables.Dispose()
        da_Tables.Dispose()
    End Sub 'LoadStratHdrs
    Public Sub allmons(ByRef fn As String)
        '        parameters(fn)
        '        workobjkey = oPrintnote.fields("obj_key").value
        '        workclikey = oPrintnote.fields("client_key").value
        '        gForm = CreateObject("Form")
        '        gForm.Height = 168
        '        gForm.Width = 504
        '        gForm.addobject("graf", "HabGraph")
        '        gForm.addproperty("closeconnection")
        '        gForm.graf.height = 168
        '        gForm.graf.width = 504
        '        gForm.graf.fontsize = 6
        '        gForm.graf.activetop = 0.07
        '        gForm.graf.activeleft = 0.07
        '        gForm.graf.activebot = 0.9
        '        gForm.graf.activeright = 0.81
        '        If oPrintnote.fields("progstepscount").value > 0 Then
        '            gForm.graf.minimumtopval = oPrintnote.fields("progstepscount").value
        '        End If
        '        gForm.graf.graphbasezero = oPrintnote.fields("chaintype").value = 1.or.oPrintnote.fields("progmeasur").value = 1
        'gform.visible=.t.
        '        gForm.graf.loadprognotedata()
        '        gForm.graf.File2Write2 = fn
        '        gForm.graf.init()
        'gform.graf.visible=.t.
        '        gForm.graf.refresh()
        '        gForm.graf.MakeBMP = 1
        '        gForm.graf.destroy()
        '        gForm.destroy()
        '        st = time()
        '        Do While st = time()
        '            enddo()
        '            st = time()
        '            Do While st = time()
        '                enddo()
    End Sub
    Public Sub snapshot(ByRef fn As String)
        '        parameters(fn)
        '        workobjkey = oPrintnote.fields("obj_key").value
        '        workclikey = oPrintnote.fields("client_key").value
        '        gForm = CreateObject("Form")
        '        gForm.Height = 168
        '        gForm.Width = 504
        '        gForm.addobject("graf", "HabGraph")
        '        gForm.addproperty("closeconnection")
        '        gForm.graf.height = 168
        '        gForm.graf.width = 504
        '        gForm.graf.fontsize = 6
        '        gForm.graf.activetop = 0.07
        '        gForm.graf.activeleft = 0.07
        '        gForm.graf.activebot = 0.9
        '        gForm.graf.activeright = 0.81
        '        If oPrintnote.fields("progstepscount").value > 0 Then
        '            gForm.graf.minimumtopval = oPrintnote.fields("progstepscount").value
        '        End If
        '        gForm.graf.graphbasezero = oPrintnote.fields("chaintype").value = 1.or.oPrintnote.fields("progmeasur").value = 1
        'gform.visible=.t.
        '        gForm.graf.graphbegins = oPrintnote.fields("mon_begins").value
        '        gForm.graf.graphends = oPrintnote.fields("mon_ending").value
        '        gForm.graf.usebaselin = oPrintnote.fields("usebaselin").value
        '        gForm.graf.usesubtarg = oPrintnote.fields("usesubtarg").value
        '        gForm.graf.basestep = oPrintnote.fields("basestep").value
        '        gForm.graf.subtarstep = oPrintnote.fields("subtarstep").value
        '        gForm.graf.loadsessiondata()
        '        nmses = gForm.graf.rowcount
        '        gForm.graf.File2Write2 = fn
        '        gForm.graf.init()
        'gform.graf.visible=.t.
        '        gForm.graf.refresh()
        '        gForm.graf.MakeBMP = 1
        '        gForm.graf.destroy()
        '        gForm.destroy()
        '        st = time()
        '        Do While st = time()
        '            enddo()
        '            st = time()
        '            Do While st = time()
        '                enddo()
    End Sub
End Module
