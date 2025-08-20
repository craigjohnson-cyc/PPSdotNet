Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Module FaceSheetReport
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
            For LoopCount = 1 To LoopLimit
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
            'Dim WPInchesFactor As Integer = 1200
            'Dim WPFontFactor As Integer = 16.66
            With oWP
                .Font("Arial")
                .FontSize = (14 * WPFontFactor)
                .MarginTop(0.5 * WPInchesFactor)
                .MarginBottom(0.55 * WPInchesFactor)
                .MarginLeft(0.5 * WPInchesFactor)
                .MarginRight(0.5 * WPInchesFactor)

                .Justification(2)
                .Type(ds_FaceSheet.Tables("sysinfo").Rows(0)(0).Trim)
                .HardReturn()
                .Type("Face Sheet")
                .HardReturn()
                .Justification(0)
                .FontSize = (10 * WPFontFactor)
                .HardReturn()
                .PosLineUp()
                .TableDragToCreate(0)
                .TableCreate(3, 9)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * WPInchesFactor)
                .TableRowMarginBottom(0.025 * WPInchesFactor)
                Dim z As Integer
                For z = 1 To 9
                    .PosLineDown()
                Next
                .TableDragToCreate(0)
                .TableCreate(1, 3)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * WPInchesFactor)
                .TableRowMarginBottom(0.025 * WPInchesFactor)
                For z = 1 To 3
                    .PosLineDown()
                Next
                .HardReturn()
                .TableDragToCreate(0)
                .TableCreate(2, 10)
                .TablePosition(3)
                .TableSelectOn(5)
                .TableRowMarginTop(0.025 * WPInchesFactor)
                .TableRowMarginBottom(0.025 * WPInchesFactor)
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
                    Dim hwRatio As Integer = .envBoxHeight / (.envBoxWidth / WPInchesFactor)
                    If .envBoxHeight > (.envBoxWidth / WPInchesFactor) * 1.5 Then
                        .BoxHeight = 3
                        .BoxWidth = Int((3 * WPInchesFactor) / hwRatio)
                        '!'	      .BoxHeight=216*WPInchesFactor
                        '!'	      .BoxWidth=(216*WPInchesFactor)/hwRatio
                    Else
                        .BoxHeight = Int(2 * hwRatio)
                        .BoxWidth = Int(2 * WPInchesFactor)
                        '!'	      .BoxHeight=(144*WPInchesFactor)*hwRatio
                        '!'	      .BoxWidth=144*WPInchesFactor
                    End If
                    .BoxHorizontalPosition = 0.6 * WPInchesFactor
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
                    Dim AcrossPageInInches As Integer = .envPosition / WPInchesFactor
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
                    AcrossPageInInches = .envPosition / WPInchesFactor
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
                    AcrossPageInInches = .envPosition / WPInchesFactor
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


End Module
