Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Module ProgressNotesReport
    Public oWord As Object
    Public da_PrintSumNote As New OdbcDataAdapter
    Public ds_PrintSumNote As New DataSet
    Public PrintSumNote_Connection As New OdbcConnection(strconn)
    Public PrintSumNote_Cmd As OdbcCommand
    Public PrintedOne As Boolean
    Public base As String = Path.GetTempPath + "PXP\"

    Public Sub PnSuWord(ByRef WhereClause As String, Optional ByRef nra As Date = #1/1/1900#, Optional ByRef nbf As Date = #1/1/1900#)
        Dim c_begin, c_end, NotBefore, NorAfter As Date
        Dim amp, days, patt, sym, colr As Integer
        Dim ToledYa As Boolean = False
        Dim sbrowse(49) As String
        base = Path.GetTempPath + "PXP\"
        If nra = #1/1/1900# Then
            nra = Now()
        End If
        '!'	 0. prognote.notedate,
        '!'	 1. clients.fname,
        '!'	 2. clients.mname,
        '!'	 3. clients.lname,
        '!'	 4. clients.clientno,
        '!'	 5. clients.bhvintrval,
        '!'	 6. clients.behavobjno,
        '!'	 7. prognote.client_key,
        '!'	 8. prognote.objno,
        '!'	 9. objectiv.objno as objobjno,
        '!'	10. objectiv.obj_key,
        '!'	11. objectiv.progtitle,
        '!'	12. objectiv.usebaselin,
        '!'	13. objectiv.usesubtarg,
        '!'	14. objectiv.basestep,
        '!'	15. objectiv.subtarstep,
        '!'	16. prognote.einitial,
        '!'	17. prognote.mon_ending,
        '!'	18. prognote.mon_begins,
        '!'	19. prognote.prog_note,
        '!'	20. staff.llast,
        '!'	21. sysinfo.dailygraf,
        '!'	22. sysinfo.allmonth,
        '!'	23. sysinfo.notetext,
        '!'	24. staff.positionn,
        '!'	25. staff.ffirst,
        '!'	26. staff.middle,
        '!'	27. sysinfo.agencyname,
        '!'	28. clients.behavtitle,
        '!'	29. prognote.writer_key,
        '!'	30. prognote.prognote_key,
        '!'	31. prognote.staff_key,
        '!'	32. prognote.obj_key,
        '!'	33. prognote.notesignature,
        '!'	34. prognote.staffirst,
        '!'	35. prognote.staflast,
        '!'	36. objectiv.progsteps,
        '!'	37. objectiv.progstepscount,
        '!'	38. prognote.revstatus
        '!'	30. objectiv.progmeasur
        '!'	40. objectiv.chaintype

        PrintedOne = False
        'modify window screen noclose
        Dim elog As String = ""
        Try
            PrintSumNote_Connection.Open()
            PrintSumNote_Cmd = PrintSumNote_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Progress Notes Summary report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try

        Dim oq As String = "select prognote.notedate,clients.fname,clients.mname,clients.lname,clients.clientno,clients.bhvintrval,clients.behavobjno,prognote.client_key,prognote.objno,objectiv.objno as objobjno,objectiv.obj_key,objectiv.progtitle,objectiv.usebaselin,"
        oq = oq + "objectiv.usesubtarg,objectiv.basestep,objectiv.subtarstep,prognote.einitial,prognote.mon_ending,prognote.mon_begins,prognote.prog_note,isnull(staff.llast,'') as llast,sysinfo.dailygraf,sysinfo.allmonth,sysinfo.notetext,isnull(staff.positionn,'')"
        oq = oq + " as positionn,isnull(staff.ffirst,'') as ffirst,staff.middle,sysinfo.agencyname,clients.behavtitle,prognote.writer_key,prognote.prognote_key,prognote.staff_key,prognote.obj_key,prognote.notesignature,prognote.staffirst,prognote.staflast,"
        oq = oq + "objectiv.progsteps,objectiv.progstepscount,prognote.revstatus, objectiv.progmeasur, objectiv.chaintype from sysinfo,prognote left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = "
        oq = oq + "clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key"
        oq = oq.ToUpper
        Dim oqw As String = " WHERE objectiv.is_current=1 "
        Dim oord As String = " order by clients.lname,clients.fname,prognote.objno,prognote.mon_ending"
        oord = oord.ToUpper
        If "" = oqw.Trim Then
            oqw = WhereClause.ToUpper
        Else
            If "" = WhereClause.ToUpper Then
            Else
                oqw = oqw + WhereClause.Replace("WHERE ", "AND ")
            End If
        End If
        Dim oquery As String = oq + oqw + oord
        Try
            PrintSumNote_Cmd.CommandText = oquery
            da_PrintSumNote.SelectCommand = PrintSumNote_Cmd
            da_PrintSumNote.Fill(ds_PrintSumNote, "PSNote")
        Catch ex As Exception
            MsgBox("Error executing:  " + PrintSumNote_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        Dim Word3TableDex As Integer = 0
        HeaderDex = 0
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
        'wdColumnBreak = 8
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
        san = "P"
        If Not ds_PrintSumNote.Tables(0).Rows.Count > 0 Then
            Dim GotWord As Boolean
            Try
                oWord = CreateObject("Word.Application")
                GotWord = True
            Catch ex As Exception
                GotWord = False
                MsgBox("This message was returned while trying to create Microsoft Word object." + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + "Try installing or reinstalling Microsoft Word from this machine")
            End Try
            If GotWord Then
                oWord.Documents.Add()
                oWord.visible = True
                oWord.WindowState = wdWindowStateMaximize
                oWord.Selection.PageSetup.TopMargin = 36 'InchesToPoints(0.5)
                oWord.Selection.PageSetup.BottomMargin = 36 'InchesToPoints(0.5)
                oWord.Selection.PageSetup.LeftMargin = 27
                oWord.Selection.PageSetup.RightMargin = 27
                oWord.Options.PrintFieldCodes = 0
                With oWord
                    'oh = _SCREEN.height
                    'ow = _SCREEN.width
                    .WindowState = wdWindowStateNormal
                    'movhigh = LTrim(Str(Int(_SCREEN.height / 1.186), 5))
                    'movwide = LTrim(Str(Int(_SCREEN.width / 1.33), 5))
                    'movtop = LTrim(Str(Int((_SCREEN.top + _SCREEN.height) / 1.186), 5))
                    '.top = oh / 2 'int(val(movtop)/2)
                    '.left = 0
                    '.height = oh / 2 'int(val(movhigh)/2)
                    '.width = ow 'val(movwide)
                    .ActiveDocument.Sections(1).Footers(1).Range.Select()
                    .Selection.TypeText(Trim(thisagency) + " - Progress Note Summary (Printed " + Now.ToShortDateString + ")" + Chr(9) + "Page ")
                    .Selection.EndKey(wdLine, 0)
                    .Selection.EndKey(wdLine, 0)
                    .Selection.Fields.Add(.Selection.Range, wdFieldPage)
                    .ActiveDocument.Sections(1).Footers(1).Range.ParagraphFormat.TabStops.ClearAll()
                    .ActiveDocument.Sections(1).Footers(1).Range.ParagraphFormat.TabStops.Add(540, wdAlignTabRight)
                    .ActiveDocument.Sections(1).Footers(1).Range.Font.Name = "Arial"
                    .ActiveDocument.Sections(1).Footers(1).Range.Font.Size = 8
                    .ActiveDocument.Sections(1).Footers(1).Range.Font.Bold = 0
                    .ActiveWindow.ActivePane.Close()
                    If .ActiveWindow.View.SplitSpecial = wdPaneNone Then
                        .ActiveWindow.ActivePane.View.Type = wdPrintView
                    Else
                        .ActiveWindow.View.Type = wdPrintView
                    End If
                    .ActiveDocument.Select()
                    .Selection.Sections(1).Headers(1).PageNumbers.RestartNumberingAtSection = 1
                    .Selection.Sections(1).Headers(1).PageNumbers.StartingNumber = 1
                    .WindowState = wdWindowStateMaximize
                    'oh = .height
                    'ow = .width
                    .WindowState = wdWindowStateNormal
                    '.top = oh / 2 'int(val(movtop)/2)
                    '.left = 0
                    '.height = oh / 2 'int(val(movhigh)/2)
                    '.width = ow 'val(movwide)
                End With
            End If
        Else
            '*    timedmessage("No notes met the criteria for printing")
        End If
        Dim ktr As Integer
        For ktr = 0 To ds_PrintSumNote.Tables(0).Rows.Count - 1 'Do While Not oPrintsumnote.eof
            'If inkey() = 27 Then
            '    If timedmessage("Cancel Print?", 36) = 6 Then
            '        exit
            '    End If
            'End If
            If ds_PrintSumNote.Tables(0).Rows(ktr)(8).Trim = ds_PrintSumNote.Tables(0).Rows(ktr)(6).Trim And False Then
                If Not ToledYa Then
                    MsgBox("Behavior Data has been disabled by the System Manager.  We are unable to print Behavior Progress notes at this time", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    ToledYa = True
                End If
                'oPrintsumnote.MoveNext()
            Else
                StepsGrafs(ktr, nra)
            End If
        Next
        'modify window screen close
        'release(c_begin, c_end)
        If PrintedOne Then
            oWord.Selection.EndKey(wdStory, 0)
            oWord.Selection.TypeBackspace()
            oWord.Selection.TypeBackspace()
            oWord.Selection.TypeBackspace()
            oWord.Selection.Delete(wdCharacter, 1)
            oWord.Selection.Delete(wdCharacter, 1)
            oWord.Selection.Delete(wdCharacter, 1)
            Dim WordUpForm As New WordUp
            WordUpForm.ShowDialog()
            Try
                oWord.Application.Quit(wdDoNotSaveChanges)
            Catch ex As Exception
            End Try
            If Not PrintedOne Then
                'okdialog = timedmessage("No notes met the criteria for printing")
                MsgBox("No notes met the criteria for printing", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End If
        End If
        Try
            PrintSumNote_Connection.Close()
        Catch ex As Exception
        End Try
    End Sub 'PnSuWord
    Public Sub StepsGrafs(ByRef ktr As Integer, ByRef nra As Date)
        Dim backp, bakfoist, baklast, waspord, fw, bakpn As String
        '!'	 1. prognote.notedate,
        '!'	 2. clients.fname,
        '!'	 3. clients.mname,
        '!'	 4. clients.lname,
        '!'	 5. clients.clientno,
        '!'	 6. clients.bhvintrval,
        '!'	 7. clients.behavobjno,
        '!'	 8. prognote.client_key,
        '!'	 9. prognote.objno,
        '!'	10. objectiv.objno as objobjno,
        '!'	11. objectiv.obj_key,
        '!'	12. objectiv.progtitle,
        '!'	13. objectiv.usebaselin,
        '!'	14. objectiv.usesubtarg,
        '!'	15. objectiv.basestep,
        '!'	16. objectiv.subtarstep,
        '!'	17. prognote.einitial,
        '!'	18. prognote.mon_ending,
        '!'	19. prognote.mon_begins,
        '!'	20. prognote.prog_note,
        '!'	21. staff.llast,
        '!'	22. sysinfo.dailygraf,
        '!'	23. sysinfo.allmonth,
        '!'	24. sysinfo.notetext,
        '!'	25. staff.positionn,
        '!'	26. staff.ffirst,
        '!'	27. staff.middle,
        '!'	28. sysinfo.agencyname,
        '!'	29. clients.behavtitle,
        '!'	30. prognote.writer_key,
        '!'	31. prognote.prognote_key,
        '!'	32. prognote.staff_key,
        '!'	33. prognote.obj_key,
        '!'	34. prognote.notesignature,
        '!'	35. prognote.staffirst,
        '!'	36. prognote.staflast,
        '!'	37. objectiv.progsteps,
        '!'	38. objectiv.progstepscount,
        '!'	39. prognote.revstatus
        '!'	40. objectiv.progmeasur
        '!'	41. objectiv.chaintype
        Dim same As String = ds_PrintSumNote.Tables(0).Rows(ktr)(7).ToString.Trim + ds_PrintSumNote.Tables(0).Rows(ktr)(8).ToString.Trim
        Dim nra2 As Date = IIf(nra < ds_PrintSumNote.Tables(0).Rows(ktr)(17), nra, ds_PrintSumNote.Tables(0).Rows(ktr)(17)) '   min(nra, oPrintsumnote.fields("mon_ending").value)
        Dim pageno As Integer = 0
        Dim LoopForward, workline As Integer
        Dim MinDate, MaxDate As Date
        Dim vtA, vtB As String
        'If (Not oPrintsumnote.eof) And same = Str(oPrintsumnote.fields("client_key").value, 14) + oPrintsumnote.fields("objno").value Then
        If ktr < ds_PrintSumNote.Tables(0).Rows.Count And same = ds_PrintSumNote.Tables(0).Rows(ktr)(7).ToString.Trim + ds_PrintSumNote.Tables(0).Rows(ktr)(8).Trim Then
            With oWord
                .Selection.EndKey(wdStory, 0)
                LoopForward = ktr
                MinDate = Now()
                MaxDate = #1/1/1900#
                'Do While (Not oPrintsumnote.eof) And same = Str(oPrintsumnote.fields("client_key").value, 14) + oPrintsumnote.fields("objno").value
                Do While LoopForward < ds_PrintSumNote.Tables(0).Rows.Count And same = ds_PrintSumNote.Tables(0).Rows(ktr)(7).ToString.Trim + ds_PrintSumNote.Tables(0).Rows(ktr)(8).Trim
                    'If (Not oPrintsumnote.eof) And same = Str(oPrintsumnote.fields("client_key").value, 14) + oPrintsumnote.fields("objno").value Then
                    MinDate = IIf(MinDate < ds_PrintSumNote.Tables(0).Rows(LoopForward)(18), MinDate, ds_PrintSumNote.Tables(0).Rows(LoopForward)(18)) 'min(MinDate, oPrintsumnote.fields("mon_begins").value)
                    MaxDate = IIf(MaxDate > ds_PrintSumNote.Tables(0).Rows(LoopForward)(17), MaxDate, ds_PrintSumNote.Tables(0).Rows(LoopForward)(17)) 'max(MaxDate, oPrintsumnote.fields("mon_ending").value)
                    'End If
                    LoopForward = LoopForward + 1
                Loop
                workline = 2
                vtA = "Progress Notes Summary for " + GetMonthName(MinDate) + " " + DatePart(DateInterval.Day, MinDate).ToString.Trim + ", " + DatePart(DateInterval.Year, MinDate).ToString.Trim + " - " + GetMonthName(MaxDate) + " " + DatePart(DateInterval.Day, MaxDate).ToString.Trim
                vtA = vtA + ", " + DatePart(DateInterval.Year, MaxDate).ToString.Trim
                If thisagency.ToUpper.IndexOf("MOUNTAIN SHADOWS") > 0 Then
                    vtA = vtA + "  ___Annual     ___Semiannual"
                End If
                .Selection.Font.Name = "Arial"
                .Selection.Font.Size = 12
                .Selection.TypeText(vtA)
                .Selection.TypeParagraph()

                Dim propname As String
                Dim nmses, satcol As Integer
                Dim c_begin As Date
                Dim c_end As Date
                LoopForward = ktr
                'Do While (Not oPrintsumnote.eof) And same = Str(oPrintsumnote.fields("client_key").value, 14) + oPrintsumnote.fields("objno").value
                Do While LoopForward < ds_PrintSumNote.Tables(0).Rows.Count And same = ds_PrintSumNote.Tables(0).Rows(ktr)(7).ToString.Trim + ds_PrintSumNote.Tables(0).Rows(ktr)(8).Trim
                    PrintedOne = True
                    vtB = ds_PrintSumNote.Tables(0).Rows(LoopForward)(1).Trim + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(2).Trim, "", " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(2).Trim) + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(3).Trim + ",   " + "#" + ds_PrintSumNote.Tables(0).Rows(LoopForward)(4).Trim
                    .Selection.TypeText(vtB)
                    .Selection.TypeParagraph()
                    workline = workline + 1.2
                    .Selection.Font.Bold = True
                    .Selection.Font.Italic = True
                    'If oPrintsumnote.fields("objno").value = oPrintsumnote.fields("behavobjno").value Then
                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim Then
                        .Selection.TypeText("Objective #" + ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim + " - " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(28).Trim + " ")
                        .Selection.TypeParagraph()
                    Else
                        .Selection.TypeText("Objective #" + ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim + " - " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(11).Trim + " ")
                        .Selection.TypeParagraph()
                    End If
                    .Selection.Font.Bold = False
                    .Selection.Font.Italic = False
                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(21) Then
                        nmses = 1
                        c_begin = ds_PrintSumNote.Tables(0).Rows(LoopForward)(18) 'oPrintsumnote.fields("mon_begins").value
                        c_end = ds_PrintSumNote.Tables(0).Rows(LoopForward)(17) 'oPrintsumnote.fields("mon_ending").value
                        propname = base + foolya.ToString.Trim + ".BMP"
                        If ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim Then
                            nmses = 2
                        Else
                            snapshot(propname, LoopForward)
                        End If
                        foolya = foolya + 1
                        If nmses = 1 Then
                            If ds_PrintSumNote.Tables(0).Rows(LoopForward)(22) And Not _
                              (ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim And _
                               ds_PrintSumNote.Tables(0).Rows(LoopForward)(21)) Then
                                .Selection.InsertBreak(wdSectionBreakContinuous)
                                .Selection.PageSetup.TextColumns.Add()
                            End If

                            .Selection.InlineShapes.AddPicture(propname, 0, 1)
                            .Selection.TypeParagraph()
                            If ds_PrintSumNote.Tables(0).Rows(LoopForward)(22) And Not _
                            (ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim And _
                            ds_PrintSumNote.Tables(0).Rows(LoopForward)(21)) Then
                                .Selection.InsertBreak(wdColumnBreak)
                                .ActiveDocument.InlineShapes(1).Width = 252
                            End If
                        End If
                        Kill(propname)
                    End If
                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(22) And Not _
                    (ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim And _
                    ds_PrintSumNote.Tables(0).Rows(LoopForward)(21)) Then
                        propname = base + foolya.ToString.Trim + ".BMP"
                        If ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim = ds_PrintSumNote.Tables(0).Rows(LoopForward)(6).Trim Then
                            nmses = 2
                            bmpmaker(propname, LoopForward)
                        Else
                            allmons(propname, LoopForward)
                        End If
                        foolya = foolya + 1

                        'fhp = fontmetric(1, "Arial", 12) * 3
                        'fwp = fontmetric(6, "Arial", 12) * 3
                        satcol = IIf(ds_PrintSumNote.Tables(0).Rows(LoopForward)(21), 42, 2) ' was 54,2
                        .Selection.InlineShapes.AddPicture(propname, 0, 1)
                        .Selection.TypeParagraph()
                        If ds_PrintSumNote.Tables(0).Rows(LoopForward)(21) Then
                            .ActiveDocument.InlineShapes(2).Width = 252
                            .Selection.InsertBreak(wdSectionBreakContinuous)
                        End If
                        .Selection.PageSetup.TextColumns.SetCount(1)
                        Kill(propname)
                    End If
                    'If oPrintsumnote.fields("allmonth").value Or oPrintsumnote.fields("dailygraf").value Then
                    'End If
                    'Do While (Not oPrintsumnote.eof) And same = Str(oPrintsumnote.fields("client_key").value, 14) + oPrintsumnote.fields("objno").value
                    Do While LoopForward < ds_PrintSumNote.Tables(0).Rows.Count And same = ds_PrintSumNote.Tables(0).Rows(LoopForward)(7).ToString.Trim + ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim

                        Dim FoundGoodSig As Boolean = False
                        Dim binsig As String
                        If "" <> ds_PrintSumNote.Tables(0).Rows(LoopForward)(33) Then
                            binsig = hextobinarystring(ds_PrintSumNote.Tables(0).Rows(LoopForward)(33))
                            If "" <> binsig Then
                                Dim da_PublicKey As New OdbcDataAdapter
                                Dim ds_PublicKey As New DataSet
                                Dim PublicKey_Cmd As OdbcCommand
                                PublicKey_Cmd = PrintSumNote_Connection.CreateCommand
                                Dim pkq As String = "SELECT PUBLICKEY.CRYPTOPUBLICKEY FROM PUBLICKEY WHERE PUBLICKEY.STAFF_KEY = " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(29).ToString.Trim
                                Try
                                    PublicKey_Cmd.CommandText = pkq
                                    da_PublicKey.SelectCommand = PublicKey_Cmd
                                    da_PublicKey.Fill(ds_PublicKey, "PublicKey")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + pkq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                Dim da_Staff As New OdbcDataAdapter
                                Dim ds_Staff As New DataSet
                                Dim Staff_Cmd As OdbcCommand
                                Staff_Cmd = PrintSumNote_Connection.CreateCommand
                                Dim sq As String = "SELECT STAFF.FFIRST, STAFF.MIDDLE, STAFF.LLAST FROM PUBLICKEY,STAFF WHERE STAFF.STAFF_KEY = " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(29).ToString.Trim
                                Try
                                    Staff_Cmd.CommandText = sq
                                    da_Staff.SelectCommand = Staff_Cmd
                                    da_Staff.Fill(ds_Staff, "staff")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                Dim binkey As String
                                Dim PubKeyKtr As Integer = 0
                                Do While (Not FoundGoodSig) And PubKeyKtr < ds_PublicKey.Tables(0).Rows.Count
                                    binkey = hextobinarystring(ds_PublicKey.Tables(0).Rows(PubKeyKtr)(0))
                                    FoundGoodSig = verifysignature(ds_PrintSumNote.Tables(0).Rows(LoopForward)(19), ds_PrintSumNote.Tables(0).Rows(LoopForward)(19).ToString.Length, binkey, binkey.Length, binsig, binsig.Length) <> 0
                                    PubKeyKtr = PubKeyKtr + 1 'oPublicKey.MoveNext()
                                Loop
                                ds_PublicKey.Clear()
                                ds_PublicKey.Dispose()
                                da_PublicKey.Dispose()
                                ds_Staff.Clear()
                                ds_Staff.Dispose()
                                da_Staff.Dispose()
                            End If
                        End If
                        .Selection.Font.Bold = True
                        .Selection.Font.Italic = True
                        If FoundGoodSig Then
                            Dim vtD As String
                            If ds_PrintSumNote.Tables(0).Rows(LoopForward)(38).Trim = "Original" Then
                                vtD = "Written " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                            Else
                                vtD = "Revised " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                            End If
                            vtD = vtD + ".  Electronically signed by " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(20).Trim + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim, "", ", ")
                            vtD = vtD + ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim + ":"
                            .Selection.Font.Size = 8
                            .Selection.TypeText(vtD)
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 4
                            .Selection.TypeParagraph()
                            .Selection.Font.Size = 12
                        Else
                            Dim newobjno As String = ds_PrintSumNote.Tables(0).Rows(LoopForward)(8).Trim 'oPrintsumnote.fields("objno").value
                            Dim oldobjno As String
                            If newobjno = LTrim(newobjno) Then
                                oldobjno = newobjno.Substring(0, 6)
                            Else
                                oldobjno = Str(Val(newobjno))
                            End If
                            Dim vtC As String
                            If verifysig(ds_PrintSumNote.Tables(0).Rows(LoopForward)(16), ds_PrintSumNote.Tables(0).Rows(LoopForward)(29), ds_PrintSumNote.Tables(0).Rows(LoopForward)(4).Trim + oldobjno + ds_PrintSumNote.Tables(0).Rows(LoopForward)(17).ToShortDateString) Then
                                If ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim Is Nothing OrElse ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Equals(System.DBNull.Value) Then 'isnull(oPrintsumnote.fields("positionn").value) Then
                                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(38).Trim = "Original" Then
                                        vtC = "Written " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    Else
                                        vtC = "Revised " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    End If
                                    vtC = vtC + ".  Electronically initialed by " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(20).Trim '+":"
                                    vtC = vtC + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim, "", ", ") + ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim + ":"
                                    .Selection.Font.Size = 8
                                    .Selection.TypeText(vtC)
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 4
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                Else
                                    Dim vtD As String
                                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(38).Trim = "Original" Then
                                        vtD = "Written " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    Else
                                        vtD = "Revised " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    End If
                                    vtD = vtD + ".  Electronically initialed by " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(20).Trim
                                    vtD = vtD + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim, "", ", ") + ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim + ":"
                                    .Selection.Font.Size = 8
                                    .Selection.TypeText(vtD)
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 4
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                End If
                            Else
                                Dim vtE As String
                                If ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim Is Nothing OrElse ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim.Equals(System.DBNull.Value) Then
                                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(38).Trim = "Original" Then
                                        vtE = "Written " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    Else
                                        vtE = "Revised " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    End If
                                    vtE = vtE + " by " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(34).Trim + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(35).Trim '+":"
                                    vtE = vtE + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim, "", ", ") + ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim + ":"
                                    .Selection.Font.Size = 8
                                    .Selection.TypeText(vtE)
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 4
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                Else
                                    If ds_PrintSumNote.Tables(0).Rows(LoopForward)(38).Trim = "Original" Then
                                        vtE = "Written " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    Else
                                        vtE = "Revised " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(0).ToShortDateString
                                    End If
                                    vtE = vtE + " by " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(25).Trim + " " + ds_PrintSumNote.Tables(0).Rows(LoopForward)(20).Trim + IIf("" = ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim, "", ", ")
                                    vtE = vtE + ds_PrintSumNote.Tables(0).Rows(LoopForward)(24).Trim + ":"
                                    .Selection.Font.Size = 8
                                    .Selection.TypeText(vtE)
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 4
                                    .Selection.TypeParagraph()
                                    .Selection.Font.Size = 12
                                End If
                            End If
                        End If
                        .Selection.Font.Bold = False
                        .Selection.Font.Italic = False
                        .Selection.Font.Size = 10
                        .Selection.ParagraphFormat.LeftIndent = 16
                        .Selection.TypeText(ds_PrintSumNote.Tables(0).Rows(LoopForward)(19))
                        .Selection.TypeParagraph()
                        .Selection.ParagraphFormat.LeftIndent = 0
                        .Selection.Font.Size = 4
                        .Selection.TypeParagraph()
                        .Selection.Font.Size = 12
                        Dim replicate As Integer
                        Dim dashes As String = "__________"
                        For replicate = 1 To 8
                            .Selection.TypeText(dashes)
                        Next
                        .Selection.TypeParagraph()
                        'oPrintsumnote.MoveNext()
                    Loop
                Loop
                If PrintedOne Then
                    If thisagency.ToUpper.IndexOf("MOUNTAIN SHADOWS") > 0 Then
                        .Selection.Font.Size = 10
                        .Selection.TypeParagraph()
                        .Selection.TypeParagraph()
                        .Selection.TypeText("Recommendations:")
                        .Selection.TypeParagraph()
                        .Selection.TypeParagraph()
                        .Selection.TypeText("Signature:_______________________________________")
                        .Selection.Font.Size = 12
                    End If
                    .Selection.InsertBreak(wdSectionBreakNextPage)
                    .Selection.Sections(1).Headers(1).PageNumbers.RestartNumberingAtSection = 1
                    .Selection.Sections(1).Headers(1).PageNumbers.StartingNumber = 1
                End If
            End With
        End If

    End Sub 'StepsGrafs

    'Private Function ok2page()
    '    parameters(lin)
    '    If workline > lin Then
    '        pageno = pageno + 1
    '@ 61, 2 say " "+trim(oPrintsumnote.fields("agencyname").value)+" - Progress Notes Summary - Printed: "+dtoc(date()) font "Arial", 8 style "N" color rgb(0,0,0,255,255,255)
    '@ 61, 76.5 say str(pageno,3) font "Arial", 8 style "N" color rgb(0,0,0,255,255,255)
    '        workline = 2
    'vtE= "Progress Notes Summary for "+cmon(oPrintsumnote.fields("mon_begins").value)+' '+ltrim(str(day(oPrintsumnote.fields("mon_begins").value)))+', '+str(year(oPrintsumnote.fields("mon_begins").value),4)
    'vtE=vtE+' - '+cmon(oPrintsumnote.fields("MON_ENDING").value)+' '+ltrim(str(day(oPrintsumnote.fields("MON_ENDING").value)))+', '+str(year(oPrintsumnote.fields("MON_ENDING").value),4)
    '@ workline,2 say vtE font "Arial", 12 STYLE "N" color rgb(0,0,0,255,255,255)
    '        workline = workline + 1.2
    '        vtF = Trim(oPrintsumnote.fields("fname").value) + IIf("" = Trim(oPrintsumnote.fields("mname").value), "", " " + Trim(oPrintsumnote.fields("mname").value)) + " " + Trim(oPrintsumnote.fields("lname").value)
    '        vtF = vtF + ",   " + "#" + oPrintsumnote.fields("clientno").value
    '@ workline,2 say vtF Font "Arial",12 STYLE "N" color rgb(0,0,0,255,255,255)
    '        workline = workline + 1.2
    '        If oPrintsumnote.fields("objno").value = oPrintsumnote.fields("behavobjno").value Then
    '  @ workline,2 say "Objective #"+trim(ltrim(oPrintsumnote.fields("objno").value))+" - "+trim(rtrim(oPrintsumnote.fields("behavtitle").value))+" " Font "Arial",12 style "BI" color rgb(0,0,0,255,255,255)
    '        Else
    '  @ workline,2 say "Objective #"+trim(ltrim(oPrintsumnote.fields("objno").value))+" - "+trim(rtrim(oPrintsumnote.fields("progtitle").value))+" " Font "Arial",12 style "BI" color rgb(0,0,0,255,255,255)
    '        End If
    '        workline = workline + 2.4
    '        wkline = workline - z
    '    End If
    'End Function 'ok2page
    Private Function bmpmaker(ByVal fn As String, ByVal ktr As Integer)
        'parameters(fn)
        Dim bint, WorkObjKey, WorkCliKey As Integer
        bint = 2
        'If VarType(oPrintsumnote.fields("bhvintrval").value) = "C" Then
        If ds_PrintSumNote.Tables(0).Rows(ktr)(5).Trim = "Day" Then
            bint = 1
        ElseIf ds_PrintSumNote.Tables(0).Rows(ktr)(5).Trim = "Week" Then
            bint = 2
        ElseIf ds_PrintSumNote.Tables(0).Rows(ktr)(5).Trim = "Month" Then
            bint = 3
        ElseIf ds_PrintSumNote.Tables(0).Rows(ktr)(5).Trim = "Year" Then
            bint = 4
        ElseIf ds_PrintSumNote.Tables(0).Rows(ktr)(5).Trim = "Freq." Then
            bint = 5
        End If
        'End If
        WorkObjKey = ds_PrintSumNote.Tables(0).Rows(ktr)(10)
        WorkCliKey = ds_PrintSumNote.Tables(0).Rows(ktr)(7)
        Dim GraphForm As New ReportGraphForm
        GraphForm.ShowDialog()
        GraphForm.Height = 168
        GraphForm.Width = 504
        'gForm.addobject("graf", "HabGraph")
        graphform.picturebox1.height = 168
        graphform.picturebox1.width = 504
        'graphform.picturebox1.FontSize = 6
        'graphform.picturebox1.activetop = 0.07
        'graphform.picturebox1.activeleft = 0.07
        'graphform.picturebox1.activebot = 0.9
        'graphform.picturebox1.activeright = 0.81
        'graphform.picturebox1.summaryperiod = bint
        graphform.Visible = True
        GraphForm.PictureBox1.Image.Save(fn)
        'graphform.picturebox1.init()
        'graphform.picturebox1.dataload()
        graphform.picturebox1.visible = True
        graphform.picturebox1.refresh()
        'graphform.picturebox1.MakeBMP = 1
        'GraphForm.picturebox1.destroy()
        'GraphForm.destroy()
        GraphForm.Close()
        'st = time()
        'Do While st = time()
        'Loop
        'st = time()
        'Do While st = time()
        'Loop
    End Function 'bmpmaker
    Private Function allmons(ByVal fn As String, ByVal ktr As Integer)
        'parameters(fn)
        Dim bint, WorkObjKey, WorkCliKey As Integer
        WorkObjKey = ds_PrintSumNote.Tables(0).Rows(ktr)(10)
        WorkCliKey = ds_PrintSumNote.Tables(0).Rows(ktr)(7)
        Dim GraphForm As New ReportGraphForm
        GraphForm.ShowDialog()
        'gForm = CreateObject("Form")
        GraphForm.Height = 168
        GraphForm.Width = 504
        'gForm.addobject("graf", "HabGraph")
        graphform.picturebox1.height = 168
        graphform.picturebox1.width = 504
        'graphform.picturebox1.FontSize = 6
        'graphform.picturebox1.activetop = 0.07
        'graphform.picturebox1.activeleft = 0.07
        'GraphForm.PictureBox1.activebot = 0.9
        'GraphForm.PictureBox1.activeright = 0.81
        'If ds_PrintSumNote.Tables(0).Rows(37) > 0 Then
        '    GraphForm.PictureBox1.minimumtopval = ds_PrintSumNote.Tables(0).Rows(37) 'oPrintsumnote.fields("progstepscount").value
        'End If
        'GraphForm.PictureBox1.graphbasezero = ds_PrintSumNote.Tables(0).Rows(40) = 1 Or ds_PrintSumNote.Tables(0).Rows(39) = 1
        'graphform.Visible = True
        'graphform.picturebox1.loadprognotedata()
        GraphForm.PictureBox1.Image.Save(fn)
        'graphform.picturebox1.init()
        'graphform.picturebox1.visible = True
        'graphform.picturebox1.refresh()
        'GraphForm.PictureBox1.MakeBMP = 1
        'GraphForm.PictureBox1.destroy()
        GraphForm.Close()
        'st = time()
        'Do While st = time()
        '    enddo()
        '    st = time()
        '    Do While st = time()
        '        enddo()
    End Function 'allmons
    Private Function snapshot(ByVal fn As String, ByVal ktr As Integer)
        'parameters(fn)
        Dim bint, WorkObjKey, WorkCliKey As Integer
        WorkObjKey = ds_PrintSumNote.Tables(0).Rows(ktr)(10)
        WorkCliKey = ds_PrintSumNote.Tables(0).Rows(ktr)(7)
        gForm = CreateObject("Form")
        gForm.Height = 168
        gForm.Width = 504
        Dim GraphForm As New ReportGraphForm
        GraphForm.ShowDialog()
        'graphform.addobject("picturebox1", "HabGraph")
        GraphForm.PictureBox1.Height = 168
        GraphForm.PictureBox1.Width = 504
        '' ''GraphForm.PictureBox1.FontSize = 6
        '' ''GraphForm.PictureBox1.activetop = 0.07
        '' ''graphform.picturebox1.activeleft = 0.07
        '' ''graphform.picturebox1.activebot = 0.9
        '' ''GraphForm.PictureBox1.activeright = 0.81
        If ds_PrintSumNote.Tables(0).Rows(ktr)(37) > 0 Then
            ''''GraphForm.PictureBox1.minimumtopval = ds_PrintSumNote.Tables(0).Rows(37)
        End If
        '' ''GraphForm.PictureBox1.graphbasezero = ds_PrintSumNote.Tables(0).Rows(40) = 1 Or ds_PrintSumNote.Tables(0).Rows(39) = 1
        GraphForm.Visible = True
        '' ''GraphForm.PictureBox1.graphbegins = ds_PrintSumNote.Tables(0).Rows(18) 'oPrintsumnote.fields("mon_begins").value
        '' ''GraphForm.PictureBox1.graphends = ds_PrintSumNote.Tables(0).Rows(17) 'oPrintsumnote.fields("mon_ending").value
        '' ''GraphForm.PictureBox1.usebaselin = ds_PrintSumNote.Tables(0).Rows(12) 'oPrintsumnote.fields("usebaselin").value
        '' ''GraphForm.PictureBox1.usesubtarg = ds_PrintSumNote.Tables(0).Rows(13) 'oPrintsumnote.fields("usesubtarg").value
        '' ''GraphForm.PictureBox1.basestep = ds_PrintSumNote.Tables(0).Rows((14)'oPrintsumnote.fields("basestep").value
        '' ''GraphForm.PictureBox1.subtarstep = ds_PrintSumNote.Tables(0).Rows(15) 'oPrintsumnote.fields("subtarstep").value
        '' ''GraphForm.PictureBox1.loadsessiondata()
        GraphForm.PictureBox1.Image.Save(fn)
        '' ''graphform.picturebox1.init()
        GraphForm.PictureBox1.Visible = True
        graphform.picturebox1.refresh()
        '' ''GraphForm.PictureBox1.MakeBMP = 1
        '' ''GraphForm.PictureBox1.destroy()
        GraphForm.Close()
        'st = time()
        'Do While st = time()
        '    enddo()
        '    st = time()
        '    Do While st = time()
        '        enddo()

    End Function 'snapshot
End Module
