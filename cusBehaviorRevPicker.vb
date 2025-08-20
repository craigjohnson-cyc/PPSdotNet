Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorRevPicker

    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend ratio As Double
    Friend svWordSavePropertiesPrompt As Integer
    Friend ReviewKey As Integer
    Friend revStatus As String
    Friend ClientKey As Integer
    Friend mon_begins As Date
    Friend mon_ending As Date
    Friend MergeWorkDir As String
    Friend RevPPSRepoKey As Integer
    Friend TempName As String
    Friend PointNowPondering As Integer
    Friend PonderView As String
    Friend PointCount, PlanKey As Integer
    Friend CurrentFile As String
    Friend oXmlDoc As New Xml.XmlDocument
    Friend oXslDoc As New Xml.XmlDocument
    Friend MergeIndex As Integer
    Friend Structure struEventLogRay
        Friend Title As String
        Friend NoteDate As Date
        Friend Author As String
        Friend Description As String
        Friend EventLogKey As Integer
    End Structure
    Friend Structure struPoints
        Friend Col1 As String
        Friend Col2 As String
        Friend Col3 As String
        Friend Col4 As Integer
        Friend Col5 As String
    End Structure
    Friend Structure struBar
        Friend Title As Integer
        Friend tObjKey As Integer
        Friend sObjKey As Integer
        Friend RecommendKey As Integer
    End Structure
    Friend ProFil() As String
    Friend ProObj() As String

    Friend PointsToPonder() As struPoints
    Friend MergeTemplates() As String
    Friend MergeDataFiles() As String
    Friend MergeOutputs() As String
    Friend MergeMethods() As String
    Friend MergeRecCounts() As Integer
    Friend MergeDocIncluded() As String
    Friend MergeQueries() As String
    Friend MergeCount As Integer
    Friend EventLogArray() As struEventLogRay
    Friend SubRepo_Connection As New OdbcConnection(strconn)
    Friend SubRepo_Cmd As OdbcCommand
    Friend da_PPSRepo As New OdbcDataAdapter
    Friend ds_PPSRepo As New DataSet
    Friend da_SubRepo As New OdbcDataAdapter
    Friend ds_SubRepo As New DataSet
    Friend PPSRepo_Cmd As OdbcCommand
    Friend Repoq, SubRepoq As String
    Friend wdApp As Object
    Friend CloseConnection As Boolean = False
    Friend DidSave As Boolean
    Friend Clients_Connection As New OdbcConnection(strconn)
    Friend Clients_Cmd As OdbcCommand
    Friend da_Clients As New OdbcDataAdapter
    Friend ds_Clients As New DataSet
    Friend MPFElements_Cmd As OdbcCommand
    Friend da_MPFElements As New OdbcDataAdapter
    Friend ds_MPFElements As New DataSet
    Friend binsig As String
    Friend movhigh, movwide, movtop As String
    Friend oh, ow As Integer
    Friend MayEdit As Boolean = True
    Friend prefix As String
    Friend FoundTilde As Boolean = False
    Friend NotesBack As Integer
    Friend EndField As String = Chr(9)

    Friend Sub ActionOnRevPicker_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        RevPickerForm = PPSmain.RevPicker

        With RevPickerForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0

            ResizeMe2(RevPickerForm)

            'Lparameters(revkey, mayedit, rstatus)
            'ReviewForm.mayedit = mayedit
            If gotwp And ((Not gotmsword) Or prefer_wp) Then
                wp2use = "WordPerfect"
            End If
            .ReviewKey = ReviewForm.revkey
            .revStatus = ReviewForm.rstatus
            .ClientKey = openclikey
            .mon_begins = ReviewForm.mon_begins
            .mon_ending = ReviewForm.mon_ending
            .Text = "Reviews for " + Trim(openfirst) + Trim(" " + openmiddle) + " " + Trim(openlast)
            'Public oConnection
            wdWindowStateMaximize = 1
            wdWindowStateMinimize = 2
            wdWindowStateNormal = 0
            'ReviewForm.holdwindowstate = _Screen.WindowState
            'ReviewForm.holdwindowheight = _Screen.Height
            'sc2 = Scols()
            'sr2 = ((Sysmetric(2) / 2) - (Sysmetric(2) - _Screen.Height)) / (Fontmetric(1, _Screen.FontName, _Screen.FontSize) + Fontmetric(5, _Screen.FontName, _Screen.FontSize))
            Dim da_EventLog As New OdbcDataAdapter
            Dim ds_EventLog As New DataSet
            Dim EventLog_Connection As New OdbcConnection(strconn)
            Dim EventLog_Cmd As OdbcCommand
            Dim evq As String = "select title, notedate, rtrim(staff.ffirst)+rtrim(' '+staff.middle)+' '+rtrim(staff.llast) as author, ddescribe, eventlog_key from eventlog left outer join staff on eventlog.auth_key=staff.staff_key where client_key=" + openclikey.ToString.Trim
            evq = evq + " and notedate<'" + DateAdd(DateInterval.Day, 1, ReviewForm.mon_ending).ToString + "' order by notedate desc"
            Try
                EventLog_Connection.Open()
                EventLog_Cmd = EventLog_Connection.CreateCommand
                CloseConnection = True
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Eventlog table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
            Try
                EventLog_Cmd.CommandText = evq
                da_EventLog.SelectCommand = EventLog_Cmd
                da_EventLog.Fill(ds_EventLog, "eventlog")
            Catch ex As Exception
                MsgBox("Error:  Unable to select EventLog data for client_key= " + openclikey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Eventlog")
            End Try
            If ds_EventLog.Tables(0).Rows.Count > 0 Then
                ReDim EventLogArray(ds_EventLog.Tables(0).Rows.Count - 1)
                Dim z As Integer
                For z = 0 To ds_EventLog.Tables(0).Rows.Count - 1
                    EventLogArray(z).Title = ds_EventLog.Tables(0).Rows(z)(0)
                    EventLogArray(z).NoteDate = ds_EventLog.Tables(0).Rows(z)(1)
                    EventLogArray(z).Author = ds_EventLog.Tables(0).Rows(z)(2)
                    EventLogArray(z).Description = ds_EventLog.Tables(0).Rows(z)(3)
                    EventLogArray(z).EventLogKey = ds_EventLog.Tables(0).Rows(z)(4)
                Next
            End If
            ds_EventLog.Clear()
            ds_EventLog.Dispose()
            da_EventLog.Dispose()
            Try
                EventLog_Connection.Close()
                CloseConnection = False
                ds_EventLog.Clear()
                ds_EventLog.Dispose()
                da_EventLog.Dispose()
            Catch ex As Exception
                MsgBox("Error:  Unable to close connection for Eventlog table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
            End Try
            MergeWorkDir = Path.GetTempPath 'addbs(Sys(2023)) + "PPSQLMRG" 
            'If Not isdir(.mergeworkdir) Then
            '    MkDir(.mergeworkdir)
            'End If
            Try
                SubRepo_Connection.Open()
                CloseConnection = True
                SubRepo_Cmd = SubRepo_Connection.CreateCommand
                PPSRepo_Cmd = SubRepo_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for SubRepo table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
            RevPPSRepoKey = -9
            If "" = ReviewForm.reviewtype.trim Then
                If wp2use = "WordPerfect" Then
                    Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review (WP)'"
                    GetPPSRepo()
                    SubRepoq = "select templatefilename, templatedoc, datafile, outputt, method, query from subrepo where ppsrepo_key = " + RevPPSRepoKey.ToString.Trim
                    GetSubRepo()
                Else
                    Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review (Word)'"
                    GetPPSRepo()
                    SubRepoq = "select templatefilename, templatedoc, datafile, outputt, method, query from subrepo where ppsrepo_key = " + RevPPSRepoKey.ToString.Trim
                    GetSubRepo()
                End If
            Else
                If wp2use = "WordPerfect" Then
                    Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review (WP) " + ReviewForm.reviewtype.ToString + "'"
                    GetPPSRepo()
                    SubRepoq = "select templatefilename, templatedoc, datafile, outputt, method, query from subrepo where ppsrepo_key = " + RevPPSRepoKey.ToString.Trim
                    GetSubRepo()
                Else
                    Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review (Word) " + ReviewForm.reviewtype.trim + "'"
                    GetPPSRepo()
                    If ds_PPSRepo.Tables(0).Rows.Count = 0 Then 'oPPSRepo.Eof Then
                        Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review - " + ReviewForm.reviewtype.trim + " (Word) '"
                        GetPPSRepo()
                    End If
                    If ds_PPSRepo.Tables(0).Rows.Count = 0 Then 'oPPSRepo.Eof Then
                        Repoq = "SELECT PPSREP_KEY, TEMPLATEFILENAME, TEMPLATEDOC FROM PPSREPO WHERE REPONAME='Review (Word)'"
                        GetPPSRepo()
                    End If
                    'If ds_PPSRepo.Tables(0).Rows.Count > 0 Then 'Not oPPSRepo.Eof Then
                    '    RevPPSRepoKey = oPPSRepo.Fields("PPSREP_KEY").Value
                    'End If
                    SubRepoq = "select templatefilename, templatedoc, datafile, outputt, method, query from subrepo where ppsrepo_key = " + RevPPSRepoKey.ToString.Trim
                    GetSubRepo()
                End If
            End If
            If ds_SubRepo.Tables(0).Rows.Count = 0 Then '.Eof Then
                MergeCount = 5
                ReDim MergeTemplates(MergeCount)
                ReDim MergeDataFiles(MergeCount)
                ReDim MergeOutputs(MergeCount)
                ReDim MergeMethods(MergeCount)
                ReDim MergeRecCounts(MergeCount)
                ReDim MergeDocIncluded(MergeCount)
                ReDim MergeQueries(MergeCount)
                Dim z As Integer
                For z = 0 To 5
                    MergeQueries(z) = ""
                Next
                If wp2use = "WordPerfect" Then
                    MergeTemplates(0) = ""
                    MergeDataFiles(0) = "GOALSUPP.DAT"
                    MergeOutputs(0) = ""
                    MergeMethods(0) = "word"
                    MergeTemplates(1) = ""
                    MergeDataFiles(1) = "OBJECTIV.DAT"
                    MergeOutputs(1) = ""
                    MergeMethods(1) = "word"
                    MergeTemplates(2) = ""
                    MergeDataFiles(2) = "OBJHIST.DAT"
                    MergeOutputs(2) = ""
                    MergeMethods(2) = "word"
                    MergeTemplates(3) = ""
                    MergeDataFiles(3) = "SERVOBJ.DAT"
                    MergeOutputs(3) = ""
                    MergeMethods(3) = "word"
                    MergeTemplates(4) = ""
                    MergeDataFiles(4) = "OBJECTIV.DAT"
                    MergeOutputs(4) = ""
                    MergeMethods(4) = "word"
                    MergeTemplates(5) = "REVIEW.FRM"
                    MergeDataFiles(5) = "CLIENT.DAT"
                    MergeOutputs(5) = "REVIEW.WPD"
                    MergeMethods(5) = "word"
                Else
                    MergeTemplates(0) = "GOALSUPPm97"
                    MergeDataFiles(0) = "GOALSUPP.DLW"
                    MergeOutputs(0) = "GOALSUPP.DOC"
                    MergeMethods(0) = "word"
                    MergeTemplates(1) = "OBJLIST3m97"
                    MergeDataFiles(1) = "OBJECTIV.DLW"
                    MergeOutputs(1) = "OBJLIST1.DOC"
                    MergeMethods(1) = "word"
                    MergeTemplates(2) = "OBJHISTm97"
                    MergeDataFiles(2) = "OBJHIST.DLW"
                    MergeOutputs(2) = "OBJHIST.DOC"
                    MergeMethods(2) = "word"
                    MergeTemplates(3) = "SERVOBJ3m97"
                    MergeDataFiles(3) = "SERVOBJ.DLW"
                    MergeOutputs(3) = "SERVOBJ1.DOC"
                    MergeMethods(3) = "word"
                    MergeTemplates(4) = "OBSONLY3m97"
                    MergeDataFiles(4) = "OBJECTIV.DLW"
                    MergeOutputs(4) = "OBSONLY1.DOC"
                    MergeMethods(4) = "word"
                    Dim oq As String = "select '" + ReferToObj + "' as nameofself, objectiv.*, clients.lname, clients.fname, clients.lname as lastname, clients.fname as firstname, staff.ffirst as resfirst, staff.llast as reslast, clients.mname, clients.clientno, staff.positionn, (select "
                    oq = oq + "top 1 staff.llast from schedule left outer join staff on staff.staff_key=schedule.resp_key where schedule.obj_key=objectiv.obj_key order by schedule.sched_key) as trlast, (select top 1 staff.ffirst from schedule left outer join staff on "
                    oq = oq + "staff.staff_key=schedule.resp_key where schedule.obj_key=objectiv.obj_key order by schedule.sched_key) as trfirst, (select top 1 schedule.location from schedule order by schedule.sched_key) as skedloc from objectiv left outer join staff "
                    oq = oq + "on objectiv.resp_key=staff.staff_key left outer join clients on clients.client_key=objectiv.client_key"
                    Dim oqw As String = " where objectiv.is_current=1 and objectiv.is_service=1 and objectiv.client_key=" + LTrim(Str(.ClientKey))
                    Dim oord As String = " order by objectiv.objno"
                    oord = oord.ToUpper
                    Dim oquery As String = oq + oqw + oord
                    MergeQueries(4) = oquery
                    MergeTemplates(5) = "REVIEWm97"
                    MergeDataFiles(5) = "CLIENT.DLW"
                    MergeOutputs(6) = "REVIEW.DOC"
                    MergeMethods(6) = "word"
                End If
                For z = 0 To 5
                    MergeRecCounts(z) = 0
                    Kill(MergeWorkDir + MergeOutputs(z)) 'Erase (Addbs(.mergeworkdir)+.mergeoutputs[z])
                    Kill(MergeWorkDir + MergeDataFiles(z)) 'Erase (Addbs(.mergeworkdir)+.mergedatafiles[z])
                    If "" <> MergeTemplates(z).Trim And File.Exists(progpath + MergeTemplates(z)) Then
                        File.Copy(progpath + MergeTemplates(z), MergeWorkDir + MergeTemplates(z), True) 'Copy File (Addbs(progpath)+.mergetemplates[z]) To (Addbs(.mergeworkdir)+.mergetemplates[z])
                    End If
                Next
            Else
                ReDim MergeTemplates(ds_SubRepo.Tables(0).Rows.Count - 1)
                ReDim MergeDataFiles(ds_SubRepo.Tables(0).Rows.Count - 1)
                ReDim MergeOutputs(ds_SubRepo.Tables(0).Rows.Count - 1)
                ReDim MergeMethods(ds_SubRepo.Tables(0).Rows.Count - 1)
                ReDim MergeRecCounts(ds_SubRepo.Tables(0).Rows.Count - 1)
                ReDim MergeQueries(ds_SubRepo.Tables(0).Rows.Count - 1)
                For MergeCount = 0 To ds_SubRepo.Tables(0).Rows.Count - 1 'Do While Not oSubRepo.Eof
                    '0. templatefilename, 
                    '1. templatedoc, 
                    '2. datafile, 
                    '3. outputt, 
                    '4. method, 
                    '5. query 
                    MergeTemplates(MergeCount) = ds_SubRepo.Tables(0).Rows(MergeCount)(0) 'Trim(oSubRepo.Fields("templatefilename").Value))
                    MergeDataFiles(MergeCount) = ds_SubRepo.Tables(0).Rows(MergeCount)(2) 'Trim(oSubRepo.Fields("datafile").Value))
                    MergeOutputs(MergeCount) = ds_SubRepo.Tables(0).Rows(MergeCount)(3) 'Trim(oSubRepo.Fields("outputt").Value))
                    MergeMethods(MergeCount) = ds_SubRepo.Tables(0).Rows(MergeCount)(4) 'Trim(oSubRepo.Fields("method").Value))
                    MergeQueries(MergeCount) = ds_SubRepo.Tables(0).Rows(MergeCount)(5) 'Trim(oSubRepo.Fields("query").Value))
                    If "" = MergeDataFiles(MergeCount) Then
                        If MergeOutputs(MergeCount).ToUpper.Substring(MergeOutputs(MergeCount).Length - 5) = ".DOC" Then ' Right(Upper(Mergeoutputs(Mergecount)),4)='.DOC'
                            MergeDataFiles(MergeCount) = MergeOutputs(MergeCount).Substring(0, MergeOutputs(MergeCount).Length - 5) + ".DLW"
                        Else
                            MergeDataFiles(MergeCount) = MergeOutputs(MergeCount) + ".DLW"
                        End If
                    End If
                    If "" = MergeTemplates(MergeCount) Then
                        If MergeOutputs(MergeCount).ToUpper.Substring(MergeOutputs(MergeCount).Length - 5) = ".DOC" Then
                            MergeTemplates(MergeCount) = MergeOutputs(MergeCount).Substring(0, MergeOutputs(MergeCount).Length - 5) + ".M97"
                        Else
                            If Not wp2use = "WordPerfect" Then
                                MergeTemplates(MergeCount) = MergeOutputs(MergeCount) + ".M97"
                            End If
                        End If
                    End If
                    If "" = MergeMethods(MergeCount) Then
                        MergeMethods(MergeCount) = "word"
                    End If
                    MergeRecCounts(MergeCount) = 0
                    Dim fs As New FileStream(MergeWorkDir + MergeTemplates(MergeCount), FileMode.Create, FileAccess.Write)
                    Dim s As New StreamWriter(fs)
                    If fs.Length > 0 Then
                        Kill(MergeWorkDir + MergeTemplates(MergeCount))
                        s.WriteLine(ds_SubRepo.Tables(0).Rows(0)(1))
                        s.Close()
                    End If
                    Kill(MergeWorkDir + MergeOutputs(MergeCount))
                    Kill(MergeWorkDir + MergeDataFiles(MergeCount))
                    If "" <> MergeTemplates(MergeCount).Trim And File.Exists(progpath + MergeTemplates(MergeCount)) And Not _
                    File.Exists(MergeWorkDir + MergeTemplates(MergeCount)) Then
                        File.Copy(progpath + MergeTemplates(MergeCount), MergeWorkDir + MergeTemplates(MergeCount))
                    End If
                    fs.Dispose()
                    s.Dispose()
                Next
                MergeCount = MergeCount + 1
                ReDim Preserve MergeTemplates(MergeCount)
                ReDim Preserve MergeDataFiles(MergeCount)
                ReDim Preserve MergeOutputs(MergeCount)
                ReDim Preserve MergeMethods(MergeCount)
                ReDim Preserve MergeRecCounts(MergeCount)
                ReDim Preserve MergeQueries(MergeCount)
                MergeQueries(MergeCount) = ""
                MergeTemplates(MergeCount) = ds_SubRepo.Tables(0).Rows(0)(0) 'Trim(oPPSRepo.Fields("templatefilename").Value)
                If "" = MergeTemplates(MergeCount) Then
                    If wp2use = "WordPerfect" Then
                        MergeTemplates(MergeCount) = "REVIEW.FRM"
                        MergeDataFiles(MergeCount) = "CLIENT.DAT"
                        MergeOutputs(MergeCount) = "REVIEW.WPD"
                    Else
                        MergeTemplates(MergeCount) = "REVIEW.M97"
                        MergeDataFiles(MergeCount) = "CLIENT.DLW"
                        MergeOutputs(MergeCount) = "REVIEW.DOC"
                    End If
                End If
                MergeMethods(MergeCount) = "word"
                MergeRecCounts(MergeCount) = 0
            End If
            If ds_PPSRepo.Tables(0).Rows.Count > 0 Then 'Not oPPSRepo.Eof Then
                Dim fs As New FileStream(MergeWorkDir + MergeTemplates(MergeCount), FileMode.Create, FileAccess.Write)
                Dim s As New StreamWriter(fs)

                If fs.Length > 0 Then 'oStream.Size > 0 Then
                    Kill(MergeWorkDir + MergeTemplates(MergeCount))
                    s.WriteLine(ds_PPSRepo.Tables(0).Rows(0)(2))
                    s.Close()
                End If
                fs.Dispose()
                s.Dispose()
            End If
            ds_SubRepo.Clear()
            ds_SubRepo.Dispose()
            da_SubRepo.Dispose()
            ds_PPSRepo.Clear()
            ds_PPSRepo.Dispose()
            da_PPSRepo.Dispose()
            If wp2use = "WordPerfect" Then
                TempName = Path.GetTempPath + "\PPSEEMERGE\REVIEW.WPD"
            Else
                TempName = Path.GetTempPath + "\PPSEEMERGE\REVIEW.DOC"
            End If
            If Not Directory.Exists(TempName + "\PPSEEMERGE") Then
                Try
                    Directory.CreateDirectory(TempName + "\PPSEEMERGE")
                Catch ex As Exception

                End Try
            End If
            ReviewForm.SaveName = TempName
            Kill(TempName)
            binsig = ""
            Dim wc As String
            Dim da_oList As New OdbcDataAdapter
            Dim ds_oList As New DataSet
            Dim oList_Connection As New OdbcConnection(strconn)
            Dim oList_Cmd As OdbcCommand
            'If ""=reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,10]  or  ""=reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,9]
            If "" = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(9) Or _
               "" = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(8) Then
                Dim lq As String = "select mon_begins, mon_ending, review, reviewsignature, pointstoponder, pointnowpondering, ponderview from reviews where review_key = " + ReviewKey.ToString.Trim
                Try
                    oList_Connection.Open()
                    CloseConnection = True
                    oList_Cmd = oList_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for reviews table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                Try
                    oList_Cmd.CommandText = evq
                    da_oList.SelectCommand = oList_Cmd
                    da_oList.Fill(ds_oList, "oList")
                Catch ex As Exception
                    MsgBox("Error:  Unable to select reviews data for review_key= " + ReviewKey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select oList")
                End Try
                '0. mon_begins, 
                '1. mon_ending, 
                '2. review, 
                '3. reviewsignature, 
                '4. pointstoponder, 
                '5. pointnowpondering, 
                '6. ponderview 
                If ds_oList.Tables(0).Rows.Count > 0 Then 'Not oList.Eof Then
                    If "" <> ds_oList.Tables(0).Rows(0)(4) Then 'oList.Fields("pointstoponder").Value Then
                        wc = xmltoarray(ds_oList.Tables(0).Rows(0)(4), "revpickerform.pointstoponder") '(oList.Fields("pointstoponder").Value, "revpickerform.pointstoponder")
                        PointNowPondering = ds_oList.Tables(0).Rows(0)(5) '.Fields("pointnowpondering").Value
                        PonderView = ds_oList.Tables(0).Rows(0)(6) 'oList.Fields("ponderview").Value
                        If PointsToPonder Is Nothing Then
                            PointCount = -9
                        Else
                            PointCount = PointsToPonder.GetUpperBound(0)
                        End If
                    Else
                        If "" = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(9) Then 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,10]
                            RebuildPoints()
                        Else
                            wc = xmltoarray(ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(9), "revpickerform.pointstoponder")
                            PointNowPondering = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(10) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,11]
                            PonderView = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(11) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,12]
                            If PointsToPonder Is Nothing Then
                                PointCount = -9
                            Else
                                PointCount = PointsToPonder.GetUpperBound(0)
                            End If
                        End If
                    End If
                End If
            Else
                wc = xmltoarray(ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(9), "revpickerform.pointstoponder")
                PointNowPondering = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(10) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,11]
                PonderView = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(11) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,12]
                If PointsToPonder Is Nothing Then
                    PointCount = -9
                Else
                    PointCount = PointsToPonder.GetUpperBound(0)
                End If
            End If
            'If Vartype(revpickerform.pointstoponder[1,1])="L"
            '   RevPickerForm.pointcount = 0
            'End If
            If "" = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(8) Then 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,9]
                If ds_oList.Tables(0).Rows.Count > 0 AndAlso ds_oList.Tables(0).Rows(0)(2).length > 0 Then '(Not oList.Eof) And oList.Fields("review").actualsize > 0 Then
                    If ds_oList.Tables(0).Rows(0)(3) = "Legacy" Then 'oList.Fields("reviewsignature").Value = "Legacy" Then
                        binsig = "Legacy"
                    Else
                        If "" <> ds_oList.Tables(0).Rows(0)(3) Then 'oList.Fields("reviewsignature").Value Then
                            binsig = hextobinarystring(ds_oList.Tables(0).Rows(0)(3)) '(oList.Fields("reviewsignature").Value)
                        Else
                            binsig = ""
                        End If
                    End If
                    Dim fs As New FileStream(TempName, FileMode.Create, FileAccess.Write)
                    Dim s As New StreamWriter(fs)
                    'If fs.Length > 0 Then
                    Try
                        Kill(TempName)
                        s.WriteLine(ds_oList.Tables(0).Rows(0)(2))
                        s.Close()
                    Catch ex As Exception
                        MsgBox("Error encountered: " + ex.Message)
                    End Try
                    'End If
                    s.Dispose()
                    fs.Dispose()
                End If
                Try
                    ds_oList.Clear()
                    ds_oList.Dispose()
                    da_oList.Dispose()
                Catch ex As Exception
                End Try
            Else
                Dim revstring As String = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(8) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,9]
                binsig = ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(7) 'reviewform.gsel1.dataray[reviewform.gsel1.list.listindex,8]
                Dim fs As New FileStream(TempName, FileMode.Create, FileAccess.Write)
                Dim s As New StreamWriter(fs)
                Try
                    s.WriteLine(revstring)
                    s.Close()
                Catch ex As Exception
                    MsgBox("Error encountered: " + ex.Message)
                End Try
                s.Dispose()
                fs.Dispose()
            End If
            'movhigh = LTrim(Str(Int(_Screen.Height / 1.186), 5))
            'movwide = LTrim(Str(Int(_Screen.Width / 1.33), 5))
            'movtop = LTrim(Str(Int((_Screen.Top + _Screen.Height) / 1.186), 5))
            movhigh = (.Height / 1.186).ToString.Trim
            movwide = (.Width / 1.33).ToString.Trim
            movtop = ((.Top + .Height) / 1.186).ToString.Trim
            Dim GotWord, TriedToOpen As Boolean
            If File.Exists(TempName) Then
                GotWord = True
                TriedToOpen = False
                If wp2use = "Microsoft Word" Then
                    Try
                        Dim wdApp As Object = CreateObject("Word.Application")
                    Catch ex As Exception
                        GotWord = False
                    End Try
                    With wdApp
                        .documents.add()
                        .visible = True
                    End With
                    If GotWord Then
                        With wdApp
                            svWordSavePropertiesPrompt = .Options.SavePropertiesPrompt  ' JMT-20050215
                            .Options.SavePropertiesPrompt = 0  ' False  ' JMT-20050215
                            If MayEdit Then
                                If Not TriedToOpen Then
                                    .Visible = True
                                    .WindowState = 1 'wdWindowStateMaximize
                                    .Documents.Open(TempName)
                                End If
                                oh = .Height
                                ow = .Width
                                .WindowState = 0 'wdWindowStateNormal
                                ReviewForm.Visible = False
                                'ReviewForm.WindowState = 1
                                .Top = oh / 2 'int(val(movtop)/2)
                                .Left = 0
                                .Height = oh / 2 'int(val(movhigh)/2)
                                .Width = ow 'val(movwide)
                                '_Screen.MinHeight = -1
                                'Me.MinHeight = -1
                                'Modify Window Screen From 0,0 To sr2,sc2
                                'Set Status Bar Off
                                If CloseConnection Then
                                    Try
                                        EventLog_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        SubRepo_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        oList_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    CloseConnection = False
                                End If
                                PonderThis()
                            Else
                                .Documents.Open(TempName, 0, 1)
                                .Visible = True
                                .WindowState = 1 'wdWindowStateMaximize
                                RevPickerForm.Visible = False
                                'oStream.Close()
                                'oStream = ""
                                'oList.Close()
                                'oList = ""
                                'Release(oList)
                                If CloseConnection Then
                                    Try
                                        EventLog_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        SubRepo_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        oList_Connection.Close()
                                    Catch ex As Exception
                                    End Try
                                    CloseConnection = False
                                End If
                                MsgBox("Click OK when done with word", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                                'If VarType(wdApp) = "O" Then
                                .Options.SavePropertiesPrompt = svWordSavePropertiesPrompt  ' JMT-20050215
                                wdApp.Application.Quit()
                                'End If
                                wdApp = ""
                                wdApp.dispose()
                                RevPickerForm.Close()
                            End If
                        End With
                    Else
                        MsgBox("Unable to load Microsoft Word", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End If
                Else
                    MsgBox("PPS dotNET does not support Word Perfect at this time!", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    'StartWP()
                    'Modify Window Screen From 0,0 To sr2,sc2
                End If
            Else
                'oClients = ""
                'If VarType(oConnection) <> "O" Then
                '    .CloseConnection = True
                '    Do getconn
                'End If
                Kill(MergeWorkDir + "CLIENT.DLW")
                ReviewForm.savename = MergeWorkDir + MergeOutputs(MergeCount)
                Dim mgmodule As String = "REVIEW"
                If glCustom_GIMN Then
                    'Do rev_gimn
                    MsgBox("Need to code rev_gimn", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                Else
                    Mergers()
                    If wp2use = "Microsoft Word" Then
                        GotWord = True
                        Try
                            Dim wdApp As Object = CreateObject("Word.Application")
                            With wdApp
                                .documents.add()
                                .visible = True
                            End With
                        Catch ex As Exception
                            GotWord = False
                        End Try
                        If GotWord Then
                            DidSave = False
                            With wdApp
                                svWordSavePropertiesPrompt = .Options.SavePropertiesPrompt  ' JMT-20050215
                                .Options.SavePropertiesPrompt = 0  ' False  ' JMT-20050215
                                .Visible = True
                                .WindowState = 1 'wdWindowStateMaximize
                                If Val(.Application.Version) >= 11.0 Then
                                    .Application.DisplayAlerts = wdAlertsNone
                                End If
                                Dim mergedex As Integer
                                For mergedex = 0 To MergeCount
                                    If MergeRecCounts(mergedex) = 0 Then
                                        StrToFile("", MergeWorkDir + MergeOutputs(mergedex))
                                    ElseIf MergeMethods(mergedex) = "word" Then
                                        .Documents.Open(MergeWorkDir + MergeTemplates(mergedex))
                                        .ActiveDocument.MailMerge.OpenDataSource(MergeWorkDir + MergeDataFiles(mergedex))
                                        With .ActiveDocument.MailMerge
                                            .Destination = wdSendToNewDocument
                                            .MailAsAttachment = False 'False
                                            .MailAddressFieldName = ""
                                            .MailSubject = ""
                                            .SuppressBlankLines = True 'True
                                            With .Datasource
                                                .FirstRecord = wdDefaultFirstRecord
                                                .LastRecord = wdDefaultLastRecord
                                            End With
                                            .Execute() ' Pause:=False
                                        End With
                                        .Selection.HomeKey(wdStory)
                                        Do While .Selection.Find.Execute("~NO LINE~")
                                            .Selection.Delete()
                                            .Selection.Delete(wdCharacter, 1)
                                        Loop
                                        .Selection.HomeKey(wdStory)
                                        .Selection.Find.Execute("^d", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, "", wdReplaceAll)
                                        .Selection.HomeKey(wdStory)
                                        .Selection.Find.Execute("^b", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, "", wdReplaceAll)
                                        .Selection.HomeKey(wdStory)
                                        .Selection.Find.Execute("~TAB~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, Chr(9), wdReplaceAll)
                                        'If  not  ("FORM LETTER"$Upper(.Windows(2).Caption)  or  "FORMLETTER"$Upper(.Windows(2).Caption)  or  "CATALOG"$Upper(.Windows(2).Caption))
                                        If Not (.Windows(2).Caption.toupper.indexof("FORM LETTER") >= 0 Or _
                                                .Windows(2).Caption.toupper.indexof("FORMLETTER") >= 0 Or _
                                                .Windows(2).Caption.toupper.indexof("CATALOG") >= 0) Then
                                            .Windows(2).Activate()
                                            .ActiveDocument.Close(False)
                                        End If
                                        'If  not  ("FORM LETTER"$Upper(.Windows(1).Caption)  or  "FORMLETTER"$Upper(.Windows(1).Caption)  or  "CATALOG"$Upper(.Windows(1).Caption))
                                        If Not (.Windows(1).Caption.toupper.indexof("FORM LETTER") >= 0 Or _
                                                .Windows(1).Caption.toupper.indexof("FORMLETTER") >= 0 Or _
                                                .Windows(1).Caption.toupper.indexof("CATALOG") >= 0) Then
                                            .Windows(1).Activate()
                                            .ActiveDocument.Close(False)
                                        End If
                                        .ActiveDocument.SaveAs(MergeWorkDir + MergeOutputs(mergedex))
                                        If mergedex < Me.MergeCount Then
                                            .ActiveDocument.Close(False)
                                        End If
                                    End If
                                Next
                                .ActiveWindow.DisplayScreenTips = 0
                                .ActiveWindow.View.ShowFieldCodes = 0
                                .Options.PrintFieldCodes = 0
                                .ActiveWindow.ActivePane.DisplayRulers = 0
                                For mergedex = 1 To Me.MergeCount - 1
                                    'prefix=Upper(Subs(me.mergeoutputs[mergedex],1,At('.',me.mergeoutputs[mergedex])))
                                    prefix = MergeOutputs(mergedex).ToUpper.Substring(0, MergeOutputs(mergedex).IndexOf(".") - 1)
                                    .Selection.HomeKey(wdStory)
                                    FoundTilde = False
                                    Do While .Selection.Find.Execute("~INCLUDETEXT " + MergeOutputs(mergedex) + "~")
                                        .Selection.Delete()
                                        .Selection.Delete(wdCharacter, 1)
                                        If Val(.Application.Version) >= 9.0 Then
                                            .Selection.InsertFile(MergeWorkDir + MergeOutputs(mergedex))
                                        Else
                                            .Documents.Open(MergeWorkDir + MergeOutputs(mergedex))
                                            .ActiveDocument.Select()
                                            .Selection.Copy()
                                            .ActiveDocument.Close()
                                            .Selection.Paste()
                                        End If
                                        .Selection.HomeKey(wdStory)
                                        FoundTilde = True
                                    Loop
                                    Do While .Selection.Find.Execute("~INCLUDETEXT " + Me.MergeOutputs(mergedex) + " ~")
                                        .Selection.Delete()
                                        .Selection.Delete(wdCharacter, 1)
                                        If Val(.Application.Version) >= 9.0 Then
                                            .Selection.InsertFile(MergeWorkDir + MergeOutputs(mergedex))
                                        Else
                                            .Documents.Open(MergeWorkDir + MergeOutputs(mergedex))
                                            .ActiveDocument.Select()
                                            .Selection.Copy()
                                            .ActiveDocument.Close()
                                            .Selection.Paste()
                                        End If
                                        .Selection.HomeKey(wdStory)
                                        FoundTilde = True
                                    Loop
                                    If Not FoundTilde Then
                                        Dim zback As Integer
                                        For zback = Me.PointCount To 1 Step -1
                                            If PointsToPonder(zback).Col3 = MergeDataFiles(mergedex) Then
                                                'Adel(Me.PointsToPonder, zback)
                                                Dim x, y As Integer
                                                If PointsToPonder.GetUpperBound(0) > 0 Then
                                                    Dim tempray(PointsToPonder.GetUpperBound(0) - 1) As struPoints
                                                    For x = 0 To PointsToPonder.GetUpperBound(0)
                                                        If x <> zback Then
                                                            tempray(x).Col1 = PointsToPonder(x).Col1
                                                            tempray(x).Col2 = PointsToPonder(x).Col2
                                                            tempray(x).Col3 = PointsToPonder(x).Col3
                                                            tempray(x).Col4 = PointsToPonder(x).Col4
                                                            tempray(x).Col5 = PointsToPonder(x).Col5
                                                        End If
                                                    Next
                                                    ReDim PointsToPonder(tempray.GetUpperBound(0))
                                                    For x = 0 To PointsToPonder.GetUpperBound(0)
                                                        PointsToPonder(x).Col1 = tempray(x).Col1
                                                        PointsToPonder(x).Col2 = tempray(x).Col2
                                                        PointsToPonder(x).Col3 = tempray(x).Col3
                                                        PointsToPonder(x).Col4 = tempray(x).Col4
                                                        PointsToPonder(x).Col5 = tempray(x).Col5
                                                    Next
                                                Else
                                                    PointsToPonder(x).Col1 = ""
                                                    PointsToPonder(x).Col2 = ""
                                                    PointsToPonder(x).Col3 = ""
                                                    PointsToPonder(x).Col4 = 0
                                                    PointsToPonder(x).Col5 = ""
                                                End If
                                                PointCount = PointCount - 1
                                            End If
                                        Next
                                    End If
                                Next
                                .Selection.HomeKey(wdStory)
                                'oClients.MoveFirst()
                                If .ActiveWindow.View.SplitSpecial = wdPaneNone Then
                                    .ActiveWindow.ActivePane.View.Type = wdPrintView
                                Else
                                    .ActiveWindow.View.Type = wdPrintView
                                End If
                                Dim z As Integer
                                For z = 1 To 10
                                    ' 0. agencyname, 
                                    ' 1. folderdate,
                                    ' 2. nameofself, 
                                    ' 3. staflast,
                                    ' 4. staffirst,
                                    ' 5. bhvreslast,
                                    ' 6. bhvrsfirst,
                                    ' 7. age, 
                                    ' 8. userfirst, 
                                    ' 9. usermiddle, 
                                    '10. userlast, 
                                    '11. LNAME, 
                                    '12. FNAME, 
                                    '13. MNAME, 
                                    '14. SEX, 
                                    '15. HOMEVISION, 
                                    '16. HOMEPRESNT, 
                                    '17. WORKVISION, 
                                    '18. WORKPRESNT, 
                                    '19. PALSVISION,
                                    '20. PALSPRESNT, 
                                    '21. FUNVISION, 
                                    '22. FUNPRESNT, 
                                    '23. LERNVISION, 
                                    '24. LERNPRESNT, 
                                    '25. OTHRVISION, 
                                    '26. OTHRPRESNT, 
                                    '27. OTH2VISION, 
                                    '28. OTH2PRESNT, 
                                    '29. OTH3VISION, 
                                    '30. OTH3PRESNT, 
                                    '31. ADMITTED, 
                                    '32. ETHNIC, 
                                    '33. MEDICARE, 
                                    '34. MEDICAID, 
                                    '35. SSN, 
                                    '36. CLIENTNO, 
                                    '37. MARITAL, 
                                    '38. COUNTLEG, 
                                    '39. COUNTY, 
                                    '40. ADDRESS, 
                                    '41. ADDRESS2, 
                                    '42. CITY, 
                                    '43. STATE, 
                                    '44. ZIP, 
                                    '45. HPHONE, 
                                    '46. WPHONE, 
                                    '47. BEHAVOBJNO, 
                                    '48. BEHAVTITLE, 
                                    '49. PICTURE, 
                                    '50. PICTUREEXT, 
                                    '51. BIRTHDAY, 
                                    '52. CLIENT_KEY 
                                    .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
                                    .Selection.Find.Execute("~FNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(12).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~MNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(13).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~LNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(11).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~CLIENTNO~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(36).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~FOLDERDATE~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(1).ToString.Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~AGENCYNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(0).Trim, wdReplaceAll)
                                    .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
                                    .Selection.Find.Execute("~FNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(12).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~MNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(13).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~LNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(11), wdReplaceAll)
                                    .Selection.Find.Execute("~CLIENTNO~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(36).Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~FOLDERDATE~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(1).ToString.Trim, wdReplaceAll)
                                    .Selection.Find.Execute("~AGENCYNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ds_Clients.Tables(0).Rows(0)(0).Trim, wdReplaceAll)
                                    If .Selection.MoveDown(wdScreen) = 0 Then
                                        Exit For
                                    End If
                                Next
                                .ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
                                .Selection.HomeKey(wdStory)
                                Do While .Selection.Find.Execute("~LANDSCAPE~")
                                    .Selection.HomeKey(wdLine)
                                    .Selection.MoveDown(wdLine, wdExtend)
                                    .Selection.Delete()
                                    .Selection.InsertBreak(wdSectionBreakContinuous)
                                    .Selection.PageSetup.Orientation = wdOrientLandscape
                                    If .Selection.Find.Execute("~PORTRAIT~") Then
                                        .Selection.HomeKey(wdLine)
                                        .Selection.MoveDown(wdLine, wdExtend)
                                        .Selection.Delete()
                                        .Selection.InsertBreak(wdSectionBreakContinuous)
                                        .Selection.PageSetup.Orientation = wdOrientPortrait
                                    End If
                                Loop
                                .Selection.HomeKey(wdStory)
                                Do While .Selection.Find.Execute("~PICTURE HERE~")
                                    .Selection.Delete()
                                    TempName = MergeWorkDir + "temp" + ds_Clients.Tables(0).Rows(0)(50) 'Trim(oClients.Fields("pictureext").Value)
                                    'Clear(Resource(TempName))
                                    'oStream = CreateObject("adodb.stream")
                                    'oStream.Type = 1
                                    'oStream.Open()
                                    'oStream.Write(oClients.Fields("picture"))
                                    'If oStream.Size > 0 Then
                                    '    Erase (TempName)
                                    '    oStream.SaveToFile(TempName)
                                    '    .Selection.InlineShapes.AddPicture(TempName, 0, 1)
                                    '    .ActiveDocument.SaveAs(ReviewForm.savename)
                                    '    DidSave = True
                                    '    Erase (TempName)
                                    'End If
                                    Dim fs As New FileStream(TempName, FileMode.Create, FileAccess.Write)
                                    Dim s As New StreamWriter(fs)
                                    'If fs.Length > 0 Then
                                    Try
                                        Kill(TempName)
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        s.WriteLine(ds_Clients.Tables(0).Rows(0)(49))
                                        s.Close()
                                        DidSave = True
                                        .Selection.InlineShapes.AddPicture(TempName, 0, 1)
                                        .ActiveDocument.SaveAs(ReviewForm.savename)
                                        Try
                                            Kill(TempName)
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception
                                        DidSave = False
                                    End Try
                                    'End If
                                    s.Dispose()
                                    fs.Dispose()
                                Loop
                                If Not DidSave Then
                                    .ActiveDocument.SaveAs(ReviewForm.savename)
                                End If
                                .ActiveDocument.Activate()
                                oh = .Height
                                ow = .Width
                                .WindowState = 0 'wdWindowStateNormal
                                'movhigh = LTrim(Str(Int(_Screen.Height / 1.186), 5))
                                'movwide = LTrim(Str(Int(_Screen.Width / 1.33), 5))
                                'movtop = LTrim(Str(Int((_Screen.Top + _Screen.Height) / 1.186), 5))
                                movhigh = (.Height / 1.186).ToString.Trim
                                movwide = (.Width / 1.33).ToString.Trim
                                movtop = ((.Top + .Height)).ToString.Trim
                                ReviewForm.Visible = False
                                ReviewForm.WindowState = 1
                                .Top = oh / 2 'int(val(movtop)/2)
                                .Left = 0
                                .Height = oh / 2 'int(val(movhigh)/2)
                                .Width = ow 'val(movwide)
                                '_Screen.MinHeight = -1
                                'Modify Window Screen From 0,0 To sr2,sc2
                                'Set Status Bar Off
                            End With
                        Else
                            MsgBox("Unable to load Microsoft Word")
                        End If
                    Else
                        MsgBox("PPS dotNET does not support Word Perfect at this time!", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        'Declare Sleep In win32api Long
                        'StartWP()
                        'Set Message To "Setting Preferences"
                        'Ddeexecute(me.wpddehandle,'PrefLocationOfDocuments("'+Addbs(me.mergeworkdir)+'")')
                        'Ddeexecute(me.wpddehandle,'PrefLocationOfSpreadsheetFiles("'+Addbs(me.mergeworkdir)+'","'+Addbs(progpath)+'","'+Addbs(me.mergeworkdir)+'","'+Addbs(progpath)+'",1)')
                        'Ddeexecute(me.wpddehandle,'PrefSave()')
                        'Sleep(1000)
                        'Set Message To "Opening "+Addbs(me.mergeworkdir)+me.mergetemplates[me.mergecount]
                        'runme="FileOpen(Filename:""+Addbs(me.mergeworkdir)+me.mergetemplates[me.mergecount]+'")"
                        'maxed4 = Ddeexecute(Me.wpddehandle, runme)
                        'Sleep(2000)
                        'Set Message To "Merging "+Addbs(me.mergeworkdir)+me.mergetemplates[me.mergecount]
                        'runme='MergeRun(FormFileType:Current!;DataFileType:DataFile!;DataFile:"'+Addbs(me.mergeworkdir)+me.mergedatafiles[me.mergecount]+'";OutputFileType:ToNewDoc!)'
                        'maxed4 = Ddeexecute(Me.wpddehandle, runme)
                        'Sleep(2000)
                        'Set Message To "Replacing text in merged output"
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~TAB~")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString(chr(9))')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~NO LINE~[HRt]")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString("")')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~NO LINE~ [HRt]")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString("")')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~NO LINE~  [HRt]")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString("")')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~NO LINE~   [HRt]")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString("")')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Ddeexecute(me.wpddehandle,'PosDocTop()')
                        'Ddeexecute(me.wpddehandle,'SearchString("~NO LINE~")')
                        'Ddeexecute(me.wpddehandle,'ReplaceString("")')
                        'Ddeexecute(me.wpddehandle,'ReplaceForward(0)')
                        'Set Message To "Saving merged output"
                        'Ddeexecute(me.wpddehandle,'FileSave("'+Addbs(me.mergeworkdir)+me.mergeoutputs[me.mergecount]+'",4,1)')
                        'oref = ""
                        'Me.datwriter = ""
                        '_Screen.Activate()
                        '_Screen.MinHeight = -1
                        'Modify Window Screen From 0,0 To sr2,sc2
                        'Set Message To "Sizing windows"
                        'ddehandle = Me.wpddehandle
                        'maxed2 = Ddeexecute(Me.wpddehandle, "AppMinimize()")
                        'err0a = Ddelasterror()
                        'maxed3 = Ddeexecute(Me.wpddehandle, "AppRestore()")
                        'err1a = Ddelasterror()
                        'maxed5 = Ddeexecute(Me.wpddehandle, "AppSize(" + movwide + "," + movhigh + ")")
                        'err2a = Ddelasterror()
                    End If
                    Try
                        Clients_Connection.Close()
                    Catch ex As Exception
                    End Try
                    ds_Clients.Clear()
                    ds_Clients.Dispose()
                    da_Clients.Dispose()
                End If
                PonderThis()
            End If
            'DoDefault()
            ReviewForm.ToConclusion = False
            ReviewForm.CarryOn = False
        End With 'RevPickerForm

    End Sub 'ActionOnRevPicker_Load

    Private Sub GetPPSRepo()
        Try
            PPSRepo_Cmd.CommandText = Repoq
            da_PPSRepo.SelectCommand = PPSRepo_Cmd
            da_PPSRepo.Fill(ds_PPSRepo, "PPSRepo")
        Catch ex As Exception
            MsgBox("Error:  Unable to execute " & Repoq & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PPSRepo")
        End Try
        If ds_PPSRepo.Tables(0).Rows.Count > 0 Then
            RevPPSRepoKey = ds_PPSRepo.Tables(0).Rows(0)(0)
        Else
            RevPPSRepoKey = -9
        End If

    End Sub
    Private Sub GetSubRepo()
        Try
            SubRepo_Cmd.CommandText = SubRepoq
            da_SubRepo.SelectCommand = SubRepo_Cmd
            da_SubRepo.Fill(ds_SubRepo, "SubRepo")
        Catch ex As Exception
            MsgBox("Error:  Unable to execute " & SubRepoq & ": " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Source, MsgBoxStyle.OkOnly, "Select SubRepo")
        End Try

    End Sub
    '    Private Sub Button9_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button9.Click
    '        If thisform.wp2use = "WordPerfect" Then
    '  maxed=DDEExecute(thisform.wpddehandle,'FileSave("'+addbs(thisform.mergeworkdir)+thisform.mergeoutputs[thisform.mergecount]+'",4,1)')
    '  maxed=DDEExecute(thisform.wpddehandle,'Close(Save: No!)')
    '            For dz = 1 To 10
    '    domore=DDEExecute(thisform.wpddehandle,'AppMaximize()')
    '                If domore Then
    '      exit
    '                End If
    '    =pauser(1)
    '            Next
    '  maxed=DDEExecute(thisform.wpddehandle,'ExitWordPerfect ()')
    '  maxed=DDEExecute(thisform.wpddehandle,'ExitWordPerfect ()')
    '  maxed=DDEExecute(thisform.wpddehandle,'ExitWordPerfect ()')
    '  maxed=DDEExecute(thisform.wpddehandle,'Quit ()')
    '  maxed=DDEExecute(thisform.wpddehandle,'Quit ()')
    '  maxed=DDEExecute(thisform.wpddehandle,'Quit ()')
    '            maxed = DDETerminate(thisform.wpddehandle)
    '        End If
    'do form revsign
    '            If ReviewForm.carryon Then
    '                ReviewForm.carryon = False
    '            Else
    '                thisform.image1.picture = ""
    '                If isfile(addbs(sys(2023)) + "revimage.bmp") Then
    '                    Erase (addbs(sys(2023)) + "revimage.bmp")
    '                End If
    '                thisform.release()
    '            End If

    '            RELEASE(svWordSavePropertiesPrompt)  ' JMT-20050215
    '            If "" <> thisform.mergeworkdir Then
    '  declare Sleep in win32api long
    '                wc = Sleep(5000)
    '                gotemall = True
    '  holderror=on("ERROR")
    '  on Error gotemall=False
    '                Erase (addbs(thisform.mergeworkdir) + "*.*")
    '                RmDir(thisform.mergeworkdir)
    '                If Not gotemall Then
    '                    gotemall = True
    '                    wc = Sleep(5000)
    '                    Erase (addbs(thisform.mergeworkdir) + "*.*")
    '                    RmDir(thisform.mergeworkdir)
    '                    If Not gotemall Then
    '                        gotemall = True
    '                        wc = Sleep(5000)
    '                        Erase (addbs(thisform.mergeworkdir) + "*.*")
    '                        RmDir(thisform.mergeworkdir)
    '                        If Not gotemall Then
    '                            timedmessage("We were unable to remove this directory: " + thisform.mergeworkdir)
    '                        End If
    '                    End If
    '                End If
    '  on Error &holderror
    '            End If
    '            release(RevPickerForm)

    '    End Sub

    '    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
    '        thisform.notesback = max(0, thisform.notesback - 1)
    'if thisform.pointnowpondering>0  and  (thisform.pointstoponder[thisform.pointnowpondering,3]="OBJECTIV.DLW"  or  ( thisform.pointstoponder[thisform.pointnowpondering,3]="GOALSUPP.DLW"  and  thisform.pointstoponder[thisform.pointnowpondering,1]=trim(refertoobj)+' ') )
    '            If thisform.ponderview = "All Periods Graph" Or thisform.ponderview = "Daily Graph" Or thisform.ponderview = "Progress Note" Then
    '                thisform.ponderthis()
    '            End If
    '        End If

    '    End Sub

    '    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
    '        if ( not  reviewform.toconclusion)  and  thisform.pointnowpondering>0  and  thisform.pointstoponder[thisform.pointnowpondering,1]=trim(refertoobj)
    '            elog = ""
    '  do getconn
    '                '!'	  oConnection = CreateObject("adodb.connection")
    '                '!'	  oConnection.ConnectionString="PROVIDER=SQLOLEDB;SERVER="+trim(odbcservername)+";DATABASE="+trim(odbcdatabase)+";UID="+trim(odbcusername)+";PWD="+trim(loginpass)+";"
    '                '!'	  oConnection.Open
    '                oPrintnote = CreateObject("ADODB.Recordset")
    '                oPrintnote.ActiveConnection = oConnection
    '                oq = "select prognote.notedate, clients.fname, clients.mname, clients.lname,  clients.clientno, clients.bhvintrval, clients.behavobjno, clients.client_key, prognote.objno, objectiv.objno as objobjno, objectiv.obj_key, objectiv.progtitle, "
    '                oq = oq + "objectiv.usebaselin, objectiv.usesubtarg, objectiv.basestep, objectiv.subtarstep, prognote.einitial, prognote.mon_ending, prognote.mon_begins, prognote.prog_note, staff.llast, sysinfo.dailygraf, sysinfo.allmonth, sysinfo.notetext, staff.positionn, "
    '                oq = oq + "clients.behavtitle, staff.ffirst, staff.middle, staff.staff_key,  "
    '                oq = oq + "prognote.prognote_key from prognote left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"
    '                oq = upper(oq)
    '  oqw = " where prognote.obj_key="+ltrim(str(thisform.pointstoponder[thisform.pointnowpondering,4]))+" and prognote.mon_ending<='"+reviewform.mon_ending+"'" ' and prognote.obj_key="+ltrim(str(thisform.pointstoponder[thisform.pointnowpondering,4]))
    '                oord = " order by prognote.mon_ending desc"
    '                oord = upper(oord)
    '                oquery = oq + oqw + oord
    '                oPrintnote.Open(oquery, , 1, 3)
    '  For Each Error In oConnection.Errors
    '    if error.number<>0
    '      elog=elog+Error.Description+transform(Error.Number)+chr(13)+chr(10)
    '                    End If
    '  Next Error
    '                If "" <> elog Then
    '                    wcs = strtofile(oquery, "report_o.err")
    '                    timedmessage(elog)
    '                Else
    '                    If Not oPrintnote.eof Then
    '                        For z = 1 To thisform.notesback + 1
    '                            oPrintnote.MoveNext()
    '                        Next
    '                        If Not oPrintnote.eof Then
    '                            thisform.notesback = thisform.notesback + 1
    '                        End If
    '                    End If
    '                End If
    '                oPrintnote.close()
    '                oPrintnote = ""
    '                release(oPrintnote)
    '  do dropconn
    '                    '!'	  oConnection.close
    '                    '!'	  oConnection=""
    '                    '!'	  release oConnection
    '  if thisform.pointstoponder[thisform.pointnowpondering,3]="OBJECTIV.DLW"  or  ( thisform.pointstoponder[thisform.pointnowpondering,3]="GOALSUPP.DLW"  and  thisform.pointstoponder[thisform.pointnowpondering,1]=trim(refertoobj)+' ')
    '                        If thisform.ponderview = "All Periods Graph" Or thisform.ponderview = "Daily Graph" Or thisform.ponderview = "Progress Note" Then
    '                            thisform.ponderthis()
    '                        End If
    '                    End If
    'endif

    '    End Sub

    '    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click
    '        If Not ReviewForm.toconclusion Then
    '  do form revgraphselect
    '                thisform.ponderthis()
    'endif

    '    End Sub

    '    Private Sub Button4_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button4.Click
    '        If Not ReviewForm.toconclusion Then
    '            thisform.ponderview = "Progress Note"
    '            thisform.ponderthis()
    '        End If

    '    End Sub

    '    Private Sub Button5_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button5.Click
    '        If isfile(addbs(sys(2023)) + "revimage.bmp") And Not ReviewForm.toconclusion Then
    '            If thisform.edit1.visible Then
    '                _cliptext = thisform.edit1.value
    '            Else
    '                If thisform.wp2use = "WordPerfect" Then
    '      *ddehandle=thisform.wpddehandle
    '      *domore=DDEExecute(ddehandle,'PosDocTop()')
    '      *err1=ddelasterror()
    '      *domore=DDEExecute(ddehandle,'SearchString(StrgToLookFor: "'+trim(.pointstoponder[.pointnowpondering,1])+'")')
    '      *err2=ddelasterror()
    '      *domore=DDEExecute(ddehandle,'SearchNext(SearchMode: Regular!)')
    '      *err3=ddelasterror()
    '                    CF_BITMAP = 2
    '      Declare Long OpenClipboard In user32 Long hWnd
    '      Declare Long CloseClipboard In user32
    '      Declare Long EmptyClipboard In user32
    '      Declare Long SetClipboardData In user32 Long uFormat, Long hMem
    '      Declare Long CopyImage In user32 Long, long, long, long, long

    '                    If OpenClipboard(0) = 0 Then
    '        *Error "Cannot open clipboard"
    '                    End If
    '                    EmptyClipboard()

    '                    Local(toPicture, h)
    '                    toPicture = LoadPicture(addbs(sys(2023)) + "revimage.bmp")
    '                    If toPicture.Type = 1 Then ' Bitmap
    '                        h = CopyImage(toPicture.Handle, 0, 0, 0, 0)
    '                        SetClipboardData(CF_BITMAP, h)
    '                    End If
    '                    CloseClipboard()
    '                Else
    '                    With wdApp
    '                        .Documents.Add()
    '                        thisform.image1.picture = ""
    '                        .Selection.InlineShapes.AddPicture(addbs(sys(2023)) + "revimage.bmp", 0, 1)
    '                        wdExtend = 1
    '                        wdCharacter = 1
    '                        .Selection.MoveLeft(wdCharacter, 1, wdExtend)
    '                        .Selection.Copy()
    '                        .ActiveDocument.Close(0)
    '                        thisform.image1.picture = addbs(sys(2023)) + "revimage.bmp"
    '                        End With
    '    endif
    '            End If
    '        End If

    '    End Sub

    '    Private Sub Button6_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button6.Click
    '        With thisform
    '            .pointnowpondering = .pointnowpondering + 1
    '            .notesback = 0
    '  do case
    '  case .pointnowpondering>.pointcount+1
    '                .commandgroup1.command9.click()
    '  case .pointnowpondering>.pointcount
    '                .caption = "Reviews for " + Trim(openfirst) + Trim(" " + openmiddle) + " " + Trim(openlast) + ": Conclusion"
    '                .image1.visible = False
    '                .edit1.visible = True
    '                .edit1.value = ""
    '                If thisform.wp2use = "WordPerfect" Then
    '                    ddehandle = thisform.wpddehandle
    '      domore=DDEExecute(ddehandle,'PosDocBottom()')
    '                    err1 = ddelasterror()
    '                Else
    '                    wdStory = 6
    '                    wdApp.Selection.EndKey(wdStory)
    '                End If
    '                ReviewForm.toconclusion = True
    '                otherwise()
    '                .ponderthis()
    '                endcase()
    '                End With

    '    End Sub

    '    Private Sub Button7_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button7.Click
    '        With thisform
    '            .pointnowpondering = .pointnowpondering - 1
    '            .notesback = 0
    '            If .pointnowpondering < 1 Then
    '                .pointnowpondering = 1
    '            Else
    '                ReviewForm.toconclusion = False
    '                .ponderthis()
    '            End If
    '            End With

    '    End Sub

    '    Private Sub Button8_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button8.Click
    '        do form reveventlog
    '            thisform.ponderthis()

    '    End Sub


    ' 0. agencyname, 
    ' 1. folderdate,
    ' 2. nameofself, 
    ' 3. staflast,
    ' 4. staffirst,
    ' 5. bhvreslast,
    ' 6. bhvrsfirst,
    ' 7. age, 
    ' 8. userfirst, 
    ' 9. usermiddle, 
    '10. userlast, 
    '11. LNAME, 
    '12. FNAME, 
    '13. MNAME, 
    '14. SEX, 
    '15. HOMEVISION, 
    '16. HOMEPRESNT, 
    '17. WORKVISION, 
    '18. WORKPRESNT, 
    '19. PALSVISION,
    '20. PALSPRESNT, 
    '21. FUNVISION, 
    '22. FUNPRESNT, 
    '23. LERNVISION, 
    '24. LERNPRESNT, 
    '25. OTHRVISION, 
    '26. OTHRPRESNT, 
    '27. OTH2VISION, 
    '28. OTH2PRESNT, 
    '29. OTH3VISION, 
    '30. OTH3PRESNT, 
    '31. ADMITTED, 
    '32. ETHNIC, 
    '33. MEDICARE, 
    '34. MEDICAID, 
    '35. SSN, 
    '36. CLIENTNO, 
    '37. MARITAL, 
    '38. COUNTLEG, 
    '39. COUNTY, 
    '40. ADDRESS, 
    '41. ADDRESS2, 
    '42. CITY, 
    '43. STATE, 
    '44. ZIP, 
    '45. HPHONE, 
    '46. WPHONE, 
    '47. BEHAVOBJNO, 
    '48. BEHAVTITLE, 
    '49. PICTURE, 
    '50. PICTUREEXT, 
    '51. BIRTHDAY, 
    '52. CLIENT_KEY 

    Public Sub Mergers()
        Dim mergeindex, bax As Integer
        Dim wc As String
        Dim CloseClientsConnection As Boolean = False
        Dim fnm, fty, tnam, mgname As String
        Dim oq, oqw, oord, oquery As String
        EndField = Chr(9)
        Dim endrec As String = Chr(13) + Chr(10)
        Dim efielen As Integer = 1
        Dim ereclen As Integer = 2
        Dim AI_Cmd As OdbcCommand
        Dim da_AI As New OdbcDataAdapter
        Dim ds_AI As New DataSet
        Dim AI_Injur_Cmd As OdbcCommand
        Dim da_AI_Injur As New OdbcDataAdapter
        Dim ds_AI_Injur As New DataSet
        Dim Behavior_Cmd As OdbcCommand
        Dim da_Behavior As New OdbcDataAdapter
        Dim ds_Behavior As New DataSet
        Dim ProgNote_Cmd As OdbcCommand
        Dim da_ProgNote As New OdbcDataAdapter
        Dim ds_ProgNote As New DataSet
        Dim EventLog_Cmd As OdbcCommand
        Dim da_EventLog As New OdbcDataAdapter
        Dim ds_EventLog As New DataSet
        Dim List_Cmd As OdbcCommand
        Dim da_List As New OdbcDataAdapter
        Dim ds_List As New DataSet
        Dim ServObj_Cmd As OdbcCommand
        Dim da_ServObj As New OdbcDataAdapter
        Dim ds_ServObj As New DataSet
        Dim Objectiv_Cmd As OdbcCommand
        Dim da_Objectiv As New OdbcDataAdapter
        Dim ds_Objectiv As New DataSet
        Dim ObjHist_Cmd As OdbcCommand
        Dim da_ObjHist As New OdbcDataAdapter
        Dim ds_ObjHist As New DataSet
        Dim RevNote_Cmd As OdbcCommand
        Dim da_RevNote As New OdbcDataAdapter
        Dim ds_RevNote As New DataSet
        Dim Goals_Cmd As OdbcCommand
        Dim da_Goals As New OdbcDataAdapter
        Dim ds_Goals As New DataSet
        Dim Recommendations_Cmd As OdbcCommand
        Dim da_Recommendations As New OdbcDataAdapter
        Dim ds_Recommendations As New DataSet
        'declare integer nohibits in nohibit.dll string, integer
        'bax=set("exact")
        'set exact on
        '    With Me
        '        For mergeindex = 0 To MergeCount
        '            'declare wc[1]
        '            CurrentFile = MergeDataFiles(mergeindex)
        '            If MergeMethods(mergeindex).ToUpper = "XSL" Then
        '                '** generate some XML first
        '                sxsl = MergeTemplates(mergeindex)
        '                sxml = MergeDataFiles(mergeindex)
        '                'oXmlDoc.async = False
        '                'oXslDoc.async = False
        '                oXmlDoc.PreserveWhitespace = True
        '                oXslDoc.PreserveWhitespace = True
        '                Try
        '                    oXmlDoc.Load(sXml)
        '                Catch ex As Exception
        '                    MsgBox("XML Error Detected in file " + sXml + " :  " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        '                End Try
        '                xformresult = ""
        '                Try
        '                    oXslDoc.Load(sXsl)
        '                    xformresult = oXmlDoc.transformNode(oXslDoc)
        '                    StrToFile(xformresult, MergeOutputs(mergeindex))
        '                Catch ex As Exception
        '                    MsgBox("XML Error Detected in file " + sXml + " :  " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        '                End Try
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "CLIENT.DLW" Or MergeDataFiles(mergeindex).ToUpper = "CLIENT.DAT" Then
        '                'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
        '                If Not File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    mfolder = GetMonthName(Now) + " " + DatePart(DateInterval.Day, Now).ToString.Trim + ", " + DatePart(DateInterval.Year, Now).ToString.Trim
        '                    mfdate = Now.ToString.Trim
        '                    If wp2use = "WordPerfect" Then
        '                        oq = "select '" + thisagency.Replace(Chr(39), Chr(34)) + "' as agencyname, '" + mfolder + "' as folderdate, 'CLIENTS' as nameofself, (select LLAST from staff where staff.staff_key=clients.resp_key) as staflast, (select FFIRST from staff "
        '                        oq = oq + "where staff.staff_key=clients.resp_key) as staffirst, (select LLAST from staff where staff.staff_key=clients.bhvrsp_key) as bhvreslast, (select FFIRST from staff where staff.staff_key=clients.bhvrsp_key) "
        '                        oq = oq + "as bhvrsfirst, datediff(yy,birthday,'" + mfdate + "') as age, '" + userfirst + "' as userfirst, '" + usermiddle + "' as usermiddle, '" + userlast + "' as userlast, LNAME, FNAME, MNAME, SEX, HOMEVISION, HOMEPRESNT, WORKVISION, WORKPRESNT, PALSVISION, "
        '                        oq = oq + "PALSPRESNT, FUNVISION, FUNPRESNT, LERNVISION, LERNPRESNT, OTHRVISION, OTHRPRESNT, OTH2VISION, OTH2PRESNT, OTH3VISION, OTH3PRESNT, ADMITTED, ETHNIC, MEDICARE, MEDICAID, SSN, CLIENTNO, MARITAL, COUNTLEG, COUNTY, ADDRESS, ADDRESS2, CITY, "
        '                        oq = oq + "STATE, ZIP, HPHONE, WPHONE, BEHAVOBJNO, BEHAVTITLE, PICTURE, PICTUREEXT, BIRTHDAY, CLIENT_KEY from clients"
        '                    Else
        '                        oq = "select '" + thisagency.Replace(Chr(39), Chr(34)) + "' as agencyname, '" + mfolder + "' as folderdate, 'CLIENTS' as nameofself, (select LLAST from staff where staff.staff_key=clients.resp_key) as staflast, (select FFIRST from staff where staff.staff_key="
        '                        oq = oq + "clients.resp_key) as staffirst,(select LLAST from staff where staff.staff_key=clients.bhvrsp_key) as bhvreslast, (select FFIRST from staff where staff.staff_key=clients.bhvrsp_key) "
        '                        oq = oq + "as bhvrsfirst, '" + userfirst + "' as userfirst, '" + usermiddle + "' as usermiddle, '" + userlast + "' as userlast, datediff(yy,birthday,'" + mfdate + "') as age, * from clients"
        '                    End If
        '                    oqw = " where clients.client_key=" + ClientKey.ToString.Trim
        '                    oord = " order by clients.lname,clients.fname"
        '                    oord = oord.toupper
        '                    oquery = oq + oqw + oord
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    Try
        '                        Clients_Cmd.CommandText = oquery
        '                        da_Clients.SelectCommand = Clients_Cmd
        '                        da_Clients.Fill(ds_Clients, "Clients")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select Clients data for client_key= " + openclikey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Clients")
        '                    End Try
        '                    Dim MPFq As String = "select title, objno from mpfelements "
        '                    Try
        '                        MPFElements_Cmd.CommandText = oquery
        '                        da_MPFElements.SelectCommand = MPFElements_Cmd
        '                        da_MPFElements.Fill(ds_MPFElements, "MPFElements")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select MPFElements data:  " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select MPFElements")
        '                    End Try
        '                    Dim z2 As Integer = 1
        '                    If ds_MPFElements.Tables(0).Rows.Count > 0 Then
        '                        ReDim ProFil(ds_MPFElements.Tables(0).Rows.Count - 1)
        '                        ReDim ProObj(ds_MPFElements.Tables(0).Rows.Count - 1)
        '                        For z2 = 0 To ds_MPFElements.Tables(0).Rows.Count - 1 'Do While Not oMPFElements.eof
        '                            ProFil(z2) = ds_MPFElements.Tables(0).Rows(z2)(0)
        '                            ProObj(z2) = ds_MPFElements.Tables(0).Rows(z2)(0).replace("-", "_") 'strtran(oMPFElements.fields("objno").value,'-','_')
        '                        Next
        '                    End If
        '                    topprof = z2 - 1
        '                    datafileopen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    Dim y As Integer
        '                    Dim tnam As String
        '                    For y = 0 To ds_Clients.Tables(0).Columns.Count - 1
        '                        tnam = ds_Clients.Tables(0).Columns(y).ColumnName.Trim 'Trim(oClients.fields(y - 1).Name)
        '                        If tnam.ToLower <> "timestamp_column" And Not tnam.ToLower.Trim = "picture" Then
        '                            fieldnamewrite(tnam)
        '                        End If
        '                    Next
        '                    If mgmodule = "REVIEW" Then
        '                        tnam = "REVIEWTYPE"
        '                    Else
        '                        tnam = "YEARAGO"
        '                    End If
        '                    FieldNameWrite(tnam)
        '                    tnam = "AGENCYNAME"
        '                    FieldNameWrite(tnam)
        '                    tnam = "AI_SUMMARY"
        '                    FieldNameWrite(tnam)
        '                    tnam = "FOLDERDATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "REVCOVERS"
        '                    FieldNameWrite(tnam)
        '                    tnam = "REVSUBMIT"
        '                    FieldNameWrite(tnam)
        '                    tnam = "BHVTARGETS"
        '                    FieldNameWrite(tnam)
        '                    tnam = "BEHAVNOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "BEHAVNDATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1BEHV"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1BDAT"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2BEHV"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2BDAT"
        '                    FieldNameWrite(tnam)
        '                    tnam = "EVENTLOGS"
        '                    FieldNameWrite(tnam)
        '                    For profdex = 1 To topprof
        '                        tnam = "ACTION" + ProObj(profdex).trim
        '                        FieldNameWrite(tnam)
        '                    Next
        '                    tnam = "PTRAINNAME"
        '                    FieldNameWrite(tnam)
        '                    tnam = "POBJNAME"
        '                    FieldNameWrite(tnam)
        '                    tnam = "PSERVONAME"
        '                    FieldNameWrite(tnam)
        '                    tnam = "PGOALNAME"
        '                    FieldNameWrite(tnam)
        '                    headerclose()
        '                    If ds_Clients.Tables(0).Rows.Count > 0 Then
        '                        Dim cliKtr, zm As Integer
        '                        Dim sf As DateTime
        '                        For cliKtr = 0 To ds_Clients.Tables(0).Rows.Count - 1 'Do While Not oClients.eof
        '                            For zm = 0 To ds_Clients.Tables(0).Columns.Count - 1 'oClients.fields.count - 1
        '                                fnm = ds_Clients.Tables(0).Columns(zm).ColumnName.ToLower 'lower(oClients.fields(zm).name)
        '                                fty = ds_Clients.Tables(0).Columns(zm).DataType.Name 'oClients.fields(zm).type
        '                                If fnm = "timestamp_column" Or fnm.Trim = "picture" Or fnm.Trim = "voice_note" Then
        '                                ElseIf fty.ToLower = "boolean" Then 'fty = 11 Then
        '                                    tnam = IIf(ds_Clients.Tables(0).Rows(cliKtr)(zm), "Yes", "No") '.fields(zm).value, "Yes", "No")
        '                                    'ElseIf between(fty, 2, 6) Or between(fty, 14, 21) Or fty = 64 Or fty = 131 Or fty = 139 Then
        '                                ElseIf fty.ToLower = "int43" Or fty.ToLower = "single" Or fty.ToLower = "double" Then
        '                                    tnam = ds_Clients.Tables(0).Rows(cliKtr)(zm).ToString.Trim 'LTrim(Str(oClients.fields(zm).value))
        '                                ElseIf fty.ToLower = "datetime" Then 'fty = 7 Or between(fty, 133, 135) Then
        '                                    sf = ds_Clients.Tables(0).Rows(cliKtr)(zm) 'dtoc(ttod(oClients.fields(zm).value))
        '                                    If sf = #1/1/1900# Then 'dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                        tnam = "No Date Given"
        '                                    Else
        '                                        tnam = GetMonthName(sf) + " " + DatePart(DateInterval.Day, sf).ToString.Trim + ", " + DatePart(DateInterval.Year, sf).ToString.Trim
        '                                    End If
        '                                Else
        '                                    tnam = ds_Clients.Tables(0).Rows(cliKtr)(zm) 'Trim(oClients.fields(zm).value)
        '                                    If tnam Is Nothing OrElse tname.equals(System.DBNull.Value) Then
        '                                        tnam = ""
        '                                    End If
        '                                    If upper(Right(mgname, 10)) = "CLIENT.DLW" Then
        '                                        tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                        tnam = tnam.Replace(Chr(146), Chr(39)) 'tnam = strtran(tnam, Chr(146), "'")
        '                                        tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171)) 'tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10)) 'tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                        tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10)) 'tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam, tnam.Length)
        '                                    End If
        '                                    Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                        tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                                    Loop 'enddo()
        '                                End If
        '                                If Not (fnm = "timestamp_column" Or fnm.Trim = "picture") Then
        '                                    datawrite(tnam)
        '                                End If
        '                            Next
        '                            If mgmodule = "REVIEW" Then
        '                                tnam = ReviewForm.reviewtype.trim
        '                            End If
        '                            datawrite(tnam)
        '                            tnam = thisagency.Trim
        '                            datawrite(tnam)
        '                            tnam = ""
        '                            Dim sumct As Integer = 0
        '                            If permitted("AI", "SELECT") And permitted("AI_INJUR", "SELECT") Then
        '                                Dim AIq As String
        '                                If mgmodule = "REVIEW" Then
        '                                    'aiq="select ddate, nature, ai_key from ai where client_key = " + LTrim(Str(oClients.fields("client_key").value)) + " and ddate >= '" + ReviewForm.mon_begins + "' And ddate <= '" + ReviewForm.mon_ending + "'", , 1, 3)
        '                                    AIq = "select ddate, nature, ai_key from ai where client_key = " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " and ddate >= '" + ReviewForm.mon_begins.ToString + "' And ddate <= '" + ReviewForm.mon_ending.ToString + "'"
        '                                Else
        '                                    'oAI.Open("select ddate, nature, ai_key from ai where client_key = " + LTrim(Str(oClients.fields("client_key").value)) + " and ddate >= '" + dtoc(.dateoflastplan) + "' and ddate <= '" + dtoc(ttod(oPlans.fields("effective").value)) + "'", , 1, 3)
        '                                    AIq = "select ddate, nature, ai_key from ai where client_key = " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " and ddate >= '" + dateoflastplan.tostring + "' and ddate <= '" + Now.ToString + "'" 'dtoc(ttod(oPlans.fields("effective").value)) + "'"
        '                                End If
        '                                Try
        '                                    AI_Cmd.CommandText = AIq
        '                                    da_AI.SelectCommand = AI_Cmd
        '                                    da_AI.Fill(ds_AI, "AI")
        '                                Catch ex As Exception
        '                                    MsgBox("Error:  Unable to select AI data for client_key= " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select AI")
        '                                End Try
        '                                If ds_AI.Tables(0).Rows.Count > 0 Then
        '                                    Dim aiKtr As Integer
        '                                    For aiKtr = 0 To ds_AI.Tables(0).Rows.Count - 1 'Do While Not oAI.eof
        '                                        tnam = tnam + "On " + GetMonthName(ds_AI.Tables(0).Rows(aiKtr)(0)) + " " + DatePart(DateInterval.Day, ds_AI.Tables(0).Rows(aiKtr)(0)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_AI.Tables(0).Rows(aiKtr)(0)).ToString.Trim + " " + ds_AI.Tables(0).Rows(aiKtr)(1) + " was recorded." + Chr(13) + Chr(10)
        '                                        Dim Injurq As String
        '                                        Injurq = "select injurytype, bodypart, severity from ai_injur where ai_key = " + ds_AI.Tables(0).Rows(aiKtr)(2).ToString.Trim
        '                                        Try
        '                                            AI_Injur_Cmd.CommandText = Injurq
        '                                            da_AI_Injur.SelectCommand = AI_Injur_Cmd
        '                                            da_AI_Injur.Fill(ds_AI_Injur, "AI_Injur")
        '                                        Catch ex As Exception
        '                                            MsgBox("Error:  Unable to select AI_Injur data for ai_key= " + ds_AI.Tables(0).Rows(aiKtr)(2).ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select AI_Injur")
        '                                        End Try
        '                                        If ds_AI_Injur.Tables(0).Rows.Count > 0 Then
        '                                            'If (Not oAI_Injur.eof) And lower(oAI_Injur.fields("bodypart").value) <> "none" Then
        '                                            tnam = tnam + "The following injuries were recorded:" + Chr(13) + Chr(10)
        '                                            Dim InjurKtr As Integer
        '                                            For InjurKtr = 0 To ds_AI_Injur.Tables(0).Rows.Count - 1 'Do While Not oAI_Injur.eof
        '                                                If ds_AI_Injur.Tables(0).Rows(InjurKtr)(1) <> "none" Then
        '                                                    tnam = tnam + "  " + ds_AI_Injur.Tables(0).Rows(InjurKtr)(0).trim + " " + ds_AI_Injur.Tables(0).Rows(InjurKtr)(1).trim + " " + ds_AI_Injur.Tables(0).Rows(InjurKtr)(2).trim + Chr(13) + Chr(10)
        '                                                End If
        '                                            Next 'enddo()
        '                                        End If
        '                                        ds_AI_Injur.Clear()
        '                                        sumct = sumct + 1
        '                                    Next 'enddo()
        '                                End If
        '                                ds_AI.Clear()
        '                                If sumct = 0 Then
        '                                    tnam = "No accidents or incidents were recorded during this time." + Chr(13) + Chr(10)
        '                                End If
        '                            End If
        '                            Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                            Loop 'enddo()
        '                            tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                            tnam = tnam.Replace(Chr(146), Chr(39)) 'tnam = strtran(tnam, Chr(146), "'")
        '                            tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171)) 'tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                            tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10)) 'tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                            tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10)) 'tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                            wc = nohibits(tnam, tnam.Length)
        '                            datawrite(tnam)
        '                            If mgmodule = "REVIEW" Then
        '                                tnam = GetMonthName(Now) + " " + DatePart(DateInterval.Day, Now).ToString.Trim + ", " + DatePart(DateInterval.Year, Now).ToString.Trim
        '                            Else
        '                                'tnam=cmon(oPlans.fields("effective").value)+' '+ltrim(str(day(oPlans.fields("effective").value),2))+', '+str(year(oPlans.fields("effective").value),4)
        '                                MsgBox("Screen RevPicker - Method Mergers - Hit else code refering to oPlans, could not find any reference in Fox code reading oPlans!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        '                            End If
        '                            datawrite(tnam)
        '                            If mgmodule = "REVIEW" Then
        '                                tnam = GetMonthName(ReviewForm.mon_begins) + "  " + DatePart(DateInterval.Day, ReviewForm.mon_begins).ToString.Trim
        '                                If Not DatePart(DateInterval.Year, ReviewForm.mon_begins) = DatePart(DateInterval.Year, ReviewForm.mon_ending) Then
        '                                    tnam = tnam + ", " + DatePart(DateInterval.Year, ReviewForm.mon_begins)
        '                                End If
        '                                tnam = tnam + " - "
        '                                If Not DatePart(DateInterval.Year, ReviewForm.mon_begins).ToString.Trim + DatePart(DateInterval.Month, ReviewForm.mon_begins).ToString.Trim = DatePart(DateInterval.Year, ReviewForm.mon_ending).ToString.Trim + DatePart(DateInterval.Month, ReviewForm.mon_ending).ToString.Trim Then 'subs(dtos(ctod(ReviewForm.mon_begins)), 1, 6) = subs(dtos(ctod(ReviewForm.mon_ending)), 1, 6) Then
        '                                    tnam = tnam + GetMonthName(ReviewForm.mon_ending) + " " 'cmon(ctod(reviewform.mon_ending))+' '
        '                                End If
        '                                tnam = tnam + DatePart(DateInterval.Day, ReviewForm.mon_ending).ToString.Trim + ", " + DatePart(DateInterval.Year, ReviewForm.mon_ending)
        '                            Else
        '                                tnam = ""
        '                            End If
        '                            datawrite(tnam)
        '                            tnam = ""
        '                            If mgmodule = "REVIEW" Then
        '                                tnam = GetMonthName(Now) + " " + DatePart(DateInterval.Day, Now).ToString.Trim + ", " + DatePart(DateInterval.Year, Now).ToString.Trim 'dtol(dtoc(date()))
        '                            Else
        '                                tnam = ""
        '                            End If
        '                            datawrite(tnam)

        '                            tnam = ""
        '                            If permitted("BTARGETS", "SELECT") Then
        '                                Dim bq As String
        '                                bq = "select type, countt, targtmunit, datetime, reducincr from btargets where client_key = " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim
        '                                Try
        '                                    Behavior_Cmd.CommandText = bq
        '                                    da_Behavior.SelectCommand = Behavior_Cmd
        '                                    da_Behavior.Fill(ds_Behavior, "Behavior")
        '                                Catch ex As Exception
        '                                    MsgBox("Error:  Unable to select Behavior data for client_key= " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select btargets")
        '                                End Try
        '                                tnam = ""
        '                                If ds_Behavior.Tables(0).Rows.Count > 0 Then
        '                                    Dim bKtr As Integer
        '                                    For bKtr = 0 To ds_Behavior.Tables(0).Rows.Count - 1 'Do While Not oBehavior.eof
        '                                        If ds_Behavior.Tables(0).Rows(bKtr)(4) = "Reduce" Then
        '                                            tnam = tnam + "Reduce " + ds_Behavior.Tables(0).Rows(bKtr)(0).trim + " to " + ds_Behavior.Tables(0).Rows(bKtr)(1).ToString.Trim + " times per " + ds_Behavior.Tables(0).Rows(bKtr)(2).ToString.Trim + " by " + GetMonthName(ds_Behavior.Tables(0).Rows(bKtr)(3)) + " " + DatePart(DateInterval.Day, ds_Behavior.Tables(0).Rows(bKtr)(3)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_Behavior.Tables(0).Rows(bKtr)(3)).ToString.Trim + ".  " + Chr(13) + Chr(10)
        '                                        End If
        '                                    Next 'enddo()
        '                                End If
        '                                ds_Behavior.Clear()
        '                            End If
        '                            tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                            datawrite(tnam)
        '                            Dim tnam1 As String = ""
        '                            Dim tnam1a As String = ""
        '                            Dim tnam2 As String = ""
        '                            Dim tnam2a As String = ""
        '                            Dim tnam3 As String = ""
        '                            Dim tnam3a As String = ""
        '                            If "" <> ds_Clients.Tables(0).Rows(0)(47) Then ' Trim(oClients.fields("behavobjno").value) Then
        '                                Dim pnoteq As String = "select top 3 prog_note, notedate from prognote,clients where prognote.client_key = " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " and clients.client_key = " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim
        '                                pnoteq = pnoteq + " and objno = clients.behavobjno and mon_ending <= '" + ReviewForm.mon_ending.ToString.Trim + "' order by mon_ending desc"
        '                                Try
        '                                    ProgNote_Cmd.CommandText = pnoteq
        '                                    da_ProgNote.SelectCommand = ProgNote_Cmd
        '                                    da_ProgNote.Fill(ds_ProgNote, "ProgNote")
        '                                Catch ex As Exception
        '                                    MsgBox("Error:  Unable to select ProgNote data for client_key= " + ds_Clients.Tables(0).Rows(0)(52).ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ProgNote")
        '                                End Try
        '                                If ds_ProgNote.Tables(0).Rows.Count > 0 Then 'Not oPrognote.eof Then
        '                                    tnam1 = ds_ProgNote.Tables(0).Rows(0)(0) 'oPrognote.fields("prog_note").value
        '                                    tnam1 = tnam1.Replace(Chr(34), Chr(39)) 'tnam1=strtran(tnam1,'"',"'")
        '                                    tnam1 = tnam1.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                    tnam1 = tnam1.Replace(Chr(13), Chr(13) + Chr(10))
        '                                    tnam1 = tnam1.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                    wc = nohibits(tnam1, tnam1.Length)
        '                                    tnam1a = GetMonthName(ds_ProgNote.Tables(0).Rows(0)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(0)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(0)(1)).ToString.Trim
        '                                    'oPrognote.MoveNext()
        '                                    If ds_ProgNote.Tables(0).Rows.Count > 1 Then 'Not oPrognote.eof Then
        '                                        tnam2 = ds_ProgNote.Tables(0).Rows(1)(0)
        '                                        tnam2 = tnam2.Replace(Chr(34), Chr(39)) 'tnam2=strtran(tnam2,'"',"'")
        '                                        tnam2 = tnam2.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam2 = tnam2.Replace(Chr(13), Chr(13) + Chr(10))
        '                                        tnam2 = tnam2.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam2, tnam2.Length)
        '                                        tnam2a = GetMonthName(ds_ProgNote.Tables(0).Rows(1)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(1)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(1)(1)).ToString.Trim
        '                                        'oPrognote.MoveNext()
        '                                        If ds_ProgNote.Tables(0).Rows.Count > 2 Then 'Not oPrognote.eof Then
        '                                            tnam3 = ds_ProgNote.Tables(0).Rows(2)(0)
        '                                            tnam3 = tnam3.Replace(Chr(34), Chr(39)) 'tnam3=strtran(tnam3,'"',"'")
        '                                            tnam3 = tnam3.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                            tnam3 = tnam3.Replace(Chr(13), Chr(13) + Chr(10))
        '                                            tnam3 = tnam3.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                            wc = nohibits(tnam3, tnam3.Length)
        '                                            tnam3a = GetMonthName(ds_ProgNote.Tables(0).Rows(2)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(2)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(2)(1)).ToString.Trim
        '                                        End If
        '                                    End If
        '                                End If
        '                                ds_ProgNote.Clear()
        '                            End If
        '                            datawrite(tnam1)
        '                            datawrite(tnam1a)
        '                            datawrite(tnam2)
        '                            datawrite(tnam2a)
        '                            datawrite(tnam3)
        '                            datawrite(tnam3a)
        '                            tnam = ""

        '                            Dim eq As String
        '                            If mgmodule = "REVIEW" Then
        '                                eq = "select ddescribe, notedate from eventlog where client_key = " + ClientKey.ToString.Trim + " and notedate >= '" + ReviewForm.mon_begins + "' and notedate <= '" + ReviewForm.mon_ending.ToString.Trim + "'"
        '                            Else
        '                                'oEventLog.Open("select ddescribe, notedate from eventlog where client_key = " + LTrim(Str(thisform.clientkey)) + " and notedate >= '" + dtoc(.dateoflastplan) + "' and notedate <= '" + dtoc(ttod(oPlans.fields("effective").value)) + "'", , 1, 3)
        '                                MsgBox("Screen RevPicker - Method Mergers - Hit else code refering to oPlans, could not find any reference in Fox code reading oPlans!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        '                            End If
        '                            Try
        '                                EventLog_Cmd.CommandText = eq
        '                                da_EventLog.SelectCommand = EventLog_Cmd
        '                                da_EventLog.Fill(ds_EventLog, "EventLog")
        '                            Catch ex As Exception
        '                                MsgBox("Error:  Unable to select EventLog data for client_key= " + ClientKey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select EventLog")
        '                            End Try
        '                            Dim samday As Date = Now '"Z"
        '                            sumct = 0
        '                            If ds_EventLog.Tables(0).Rows.Count > 0 Then
        '                                Dim eKtr As Integer
        '                                For eKtr = 0 To ds_EventLog.Tables(0).Rows.Count - 1 'Do While Not oEventLog.eof
        '                                    If samday <> ds_EventLog.Tables(0).Rows(eKtr)(1) Then
        '                                        samday = ds_EventLog.Tables(0).Rows(eKtr)(1) 'dtoc(ttod(oEventLog.fields("notedate").value))
        '                                        tnam = tnam + "Events of " + GetMonthName(ds_EventLog.Tables(0).Rows(eKtr)(1)) + " " + DatePart(DateInterval.Day, ds_EventLog.Tables(0).Rows(eKtr)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_EventLog.Tables(0).Rows(eKtr)(1)).ToString.Trim + ":" + Chr(13) + Chr(10)
        '                                    End If
        '                                    tnam = tnam + ds_EventLog.Tables(0).Rows(eKtr)(0) + Chr(13) + Chr(10) + Chr(13) + Chr(10)
        '                                    sumct = sumct + 1
        '                                Next 'enddo()
        '                                ds_EventLog.Clear()
        '                            End If
        '                            If sumct = 0 Then
        '                                tnam = "No events were recorded during this time." + Chr(13) + Chr(10)
        '                            End If
        '                            wc = nohibits(tnam, tnam.Length)
        '                            tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                            tnam = tnam.Replace(Chr(146), Chr(39))
        '                            tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                            tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                            tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                            datawrite(tnam)
        '                            'If Not oMPFElements.bof Then
        '                            '    oMPFElements.MoveFirst()
        '                            'End If
        '                            Dim lq As String
        '                            lq = "select top 1 effective, meet_time, plan_key, planfile from plans where client_key = " + ClientKey.ToString.Trim + " and effective<'" + ReviewForm.mon_ending.ToString + "'"
        '                            Try
        '                                List_Cmd.CommandText = lq
        '                                da_List.SelectCommand = List_Cmd
        '                                da_List.Fill(ds_List, "plans")
        '                            Catch ex As Exception
        '                                MsgBox("Error:  Unable to select Plans data for client_key= " + ClientKey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Plans")
        '                            End Try
        '                            PlanKey = 0
        '                            If ds_List.Tables(0).Rows.Count > 0 Then 'Not oList.eof Then
        '                                PlanKey = ds_List.Tables(0).Rows(0)(2) '.fields("plan_key").value
        '                            End If
        '                            Dim MPFktr As Integer
        '                            For MPFktr = 0 To ds_MPFElements.Tables(0).Rows.Count - 1 'Do While Not oMPFElements.eof
        '                                Dim sq As String = "select top 1 notes from servobj where ('" + ds_MPFElements.Tables(0).Rows(MPFktr)(0).replace(Chr(39), Chr(39) + Chr(39)) + "'=SERVOBJ.TITLE OR '" + ds_MPFElements.Tables(0).Rows(MPFktr)(1).replace(Chr(39), Chr(39) + Chr(39)) + "'=servobj.objno) and servobj.client_key = " + ClientKey.ToString.Trim + " and servobj.plan_key = " + PlanKey.ToString.Trim + " order by target desc"
        '                                Try
        '                                    ServObj_Cmd.CommandText = sq
        '                                    da_ServObj.SelectCommand = ServObj_Cmd
        '                                    da_ServObj.Fill(ds_ServObj, "ServObj")
        '                                Catch ex As Exception
        '                                    MsgBox("Error:  Unable to select ServObj data for " + sq + Chr(13) + Chr(10) + Chr(13) + Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        '                                End Try
        '                                'If oServObj.eof Then
        '                                '    tnam = ""
        '                                'Else
        '                                '    tnam = oServObj.fields("notes").value
        '                                'End If
        '                                Try
        '                                    tnam = ds_ServObj.Tables(0).Rows(0)(0)
        '                                Catch ex As Exception
        '                                    tnam = ""
        '                                End Try
        '                                Do While tnam.Substring(tnam.Length = 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                    tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                                Loop 'enddo()
        '                                tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                tnam = tnam.Replace(Chr(146), Chr(39))
        '                                tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                                tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                wc = nohibits(tnam, tnam.Length)
        '                                datawrite(tnam)
        '                                ds_ServObj.Clear()
        '                                'oMPFElements.MoveNext()
        '                            Next 'enddo()
        '                            tnam = Chr(34) + refertotrain + Chr(34)
        '                            datawrite(tnam)
        '                            tnam = Chr(34) + refertoobj + Chr(34)
        '                            datawrite(tnam)
        '                            tnam = Chr(34) + refertoserv + Chr(34)
        '                            datawrite(tnam)
        '                            tnam = Chr(34) + refertogoal + Chr(34)
        '                            datawrite(tnam)
        '                            MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
        '                            recordclose()
        '                            ds_List.Clear()
        '                        Next 'enddo()
        '                    End If
        '                    datafileclose()
        '                    ds_MPFElements.Clear()
        '                Else
        '                    'getfrom=ascan(thisform.mergedatafiles,thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "OBJECTIV.DLW" Or MergeDataFiles(mergeindex) = "OBJECTIV.DAT" Then
        '                'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            ObjHist_Cmd = Clients_Connection.CreateCommand
        '                            RevNote_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    ' 0. nameofself 
        '                    ' 1. atsked 
        '                    ' 2. atstep                                                
        '                    ' 3. author_key  
        '                    ' 4. basescale1                                            
        '                    ' 5. basescale2                                            
        '                    ' 6. basestep                                              
        '                    ' 7. chaintype 
        '                    ' 8. client_key  
        '                    ' 9. completed                                              
        '                    '10. condition                                                                                            
        '                    '11. criteria                                                                              
        '                    '12. criterilas                                            
        '                    '13. criterimon                                            
        '                    '14. criteriper 
        '                    '15. data                                
        '                    '16. discipline                
        '                    '17. discussfor                                            
        '                    '18. domainn                             
        '                    '19. env_factor 
        '                    '20. eval_lastn                                            
        '                    '21. evalday     
        '                    '22. evalmethod 
        '                    '23. evalmon     
        '                    '24. feedbillin 
        '                    '25. goal                                     
        '                    '26. goal_key    
        '                    '27. goaltarget                                             
        '                    '28. hasprogram 
        '                    '29. increase 
        '                    '30. indepyesno 
        '                    '31. is_current 
        '                    '32. is_service 
        '                    '33. lastsessio                                             
        '                    '34. location                  
        '                    '35. longgoal                                                                                                                                                                                                                                                         
        '                    '36. minutes                                               
        '                    '37. money                                                 
        '                    '38. nextsess 
        '                    '39. objective                                                                                                                                                                                                                                                      
        '                    '40. objno  
        '                    '41. perflevel                                                                                                                                                                                                                                                        
        '                    '42. perflevelcount 
        '                    '43. plan_key 
        '                    '44. pn_duedate                                             
        '                    '45. priority 
        '                    '46. prog0  
        '                    '47. progdone                                               
        '                    '48. progmade 
        '                    '49. progmeasur 
        '                    '50. progsteps                                                                                                                                                                                                                                                        
        '                    '51. progstepscount 
        '                    '52. progtitle                                          
        '                    '53. reason                                   
        '                    '54. resp_key    
        '                    '55. revfirst         
        '                    '56. revlast          
        '                    '57. site     
        '                    '58. startdate                                              
        '                    '59. startstep                                             
        '                    '60. status                    
        '                    '61. strategy                                                                                                                                                                                                                                                         
        '                    '62. subtarscl1                                            
        '                    '63. subtarscl2                                            
        '                    '64. subtarstep                                            
        '                    '65. target                                                 
        '                    '66. taskanal                                                                                                                                                                                                                                                         
        '                    '67. taskanalcount 
        '                    '68. termcode 
        '                    '69. termdate                                               
        '                    '70. totaltask 
        '                    '71. usebaselin 
        '                    '72. usesubtarg 
        '                    '73. timestamp_column   
        '                    '74. obj_key     
        '                    '75. strategy2                                                                                                                                                                                                                                                        
        '                    '76. strategy3                                                                                                                                                                                                                                                        
        '                    '77. strategy4                                                                                                                                                                                                                                                        
        '                    '78. strategy5                                                                                                                                                                                                                                                        
        '                    '79. strategy6                                                                                                                                                                                                                                                        
        '                    '80. supersededby_key 
        '                    '81. sequence    
        '                    '82. lname            
        '                    '83. fname            
        '                    '84. lastname         
        '                    '85. firstname        
        '                    '86. resfirst         
        '                    '87. reslast          
        '                    '88. mname                
        '                    '89. clientno     
        '                    '90. positionn                        
        '                    '91. trlast           
        '                    '92. trfirst
        '                    '93. skedloc
        '                    oq = "select '" + refertoobj + "' as nameofself, objectiv.*, clients.lname, clients.fname, clients.lname as lastname, clients.fname as firstname, staff.ffirst as resfirst, staff.llast as reslast, clients.mname, clients.clientno, staff.positionn, (select "
        '                    oq = oq + "top 1 staff.llast from schedule left outer join staff on staff.staff_key=schedule.resp_key where schedule.obj_key=objectiv.obj_key order by schedule.sched_key) as trlast, (select top 1 staff.ffirst from schedule left outer join staff on "
        '                    oq = oq + "staff.staff_key=schedule.resp_key where schedule.obj_key=objectiv.obj_key order by schedule.sched_key) as trfirst, (select top 1 schedule.location from schedule order by schedule.sched_key) as skedloc from objectiv left outer join staff "
        '                    oq = oq + "on objectiv.resp_key=staff.staff_key left outer join clients on clients.client_key=objectiv.client_key"
        '                    oqw = " where objectiv.is_current=1 and objectiv.client_key=" + ClientKey.ToString.Trim
        '                    oord = " order by objectiv.objno"
        '                    oord = oord.toupper
        '                    oquery = oq + oqw + oord
        '                    Try
        '                        Objectiv_Cmd.CommandText = oquery
        '                        da_Objectiv.SelectCommand = Objectiv_Cmd
        '                        da_Objectiv.Fill(ds_Objectiv, "Objectiv")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select Objectiv data for client_key= " + ClientKey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
        '                    End Try

        '                    DataFileOpen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    For y = 0 To ds_Objectiv.Tables(0).Columns.Count - 1
        '                        tnam = ds_Objectiv.Tables(0).Columns(y).columnname.trim
        '                        If tnam.tolower <> "timestamp_column" Then
        '                            FieldNameWrite(tnam)
        '                        End If
        '                    Next
        '                    tnam = "OLDNEWCODE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "CURRNOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "CURRNDATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "CURRNEND"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1NOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1DATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1END"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2NOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2DATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2END"
        '                    FieldNameWrite(tnam)
        '                    tnam = "REVNOTE"
        '                    FieldNameWrite(tnam)
        '                    thisform.headerclose()
        '                    If ds_Objectiv.Tables(0).Rows.Count > 0 Then
        '                        Dim oKtr As Integer
        '                        For oKtr = 0 To ds_Objectiv.Tables(0).Rows.Count - 1 'Do While Not oObjectiv.eof
        '                            PointCount = PointCount + 1
        '                            ReDim Preserve PointsToPonder(PointCount)
        '                            PointsToPonder(PointCount).Col1 = refertoobj.Trim + " " + ds_Objectiv.Tables(0).Rows(oKtr)(40).Trim + ": " + ds_Objectiv.Tables(0).Rows(oKtr)(52).Trim
        '                            PointsToPonder(PointCount).Col3 = "OBJECTIV.DLW"
        '                            PointsToPonder(PointCount).Col4 = ds_Objectiv.Tables(0).Rows(oKtr)(74)
        '                            PointsToPonder(PointCount).Col5 = ds_Objectiv.Tables(0).Rows(oKtr)(0)
        '                            For zm = 0 To oObjectiv.fields.count - 1
        '                                fnm = ds_Objectiv.Tables(0).Columns(zm).columnname.tolower 'lower(oObjectiv.fields(zm).name)
        '                                fty = ds_Objectiv.Tables(0).Columns(zm).datatype.name 'oObjectiv.fields(zm).type
        '                                If fnm.tolower = "timestamp_column" Or fnm.trim = "picture" Or fnm.trim = "voice_note" Then
        '                                ElseIf fty.ToLower = "boolean" Then ' = 11 Then
        '                                    tnam = IIf(ds_Objectiv.Tables(0).Rows(oKtr)(zm), "Yes", "No")
        '                                    'ElseIf between(fty, 2, 6) Or between(fty, 14, 21) Or fty = 64 Or fty = 131 Or fty = 139 Then
        '                                ElseIf fty.ToLower = "int43" Or fty.ToLower = "single" Or fty.ToLower = "double" Then
        '                                    tnam = ds_Objectiv.Tables(0).Rows(oKtr)(zm).tostring.trim
        '                                    'ElseIf fty = 7 Or between(fty, 133, 135) Then
        '                                ElseIf fty.ToLower = "date" Or fty.ToLower = "datetime" Then
        '                                    sf = ds_Objectiv.Tables(0).Rows(oKtr)(zm)
        '                                    If sf = #1/1/1900# Then
        '                                        tnam = "No Date Given"
        '                                    Else
        '                                        tnam = GetMonthName(sf) + " " + DatePart(DateInterval.Day.sf).tostring.trim + ", " + DatePart(DateInterval.Year, sf).tostring.trim
        '                                    End If
        '                                Else
        '                                    tnam = ds_Objectiv.Tables(0).Rows(oKtr)(zm)
        '                                    If tnam Is Nothing OrElse tnam.equals(System.DBNull.Value) Then
        '                                        tnam = ""
        '                                    End If
        '                                    tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                    tnam = tnam.Replace(Chr(146), Chr(39))
        '                                    tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                    tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                                    tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                    wc = nohibits(tnam, tnam.length)
        '                                    Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10)
        '                                        tnam = tnam.Substring(0, tnam.Length - 2)
        '                                    Loop 'enddo()
        '                                End If
        '                                If Not fnm = "timestamp_column" Then
        '                                    datawrite(tnam)
        '                                End If
        '                            Next
        '                            If ds_Objectiv.Tables(0).Rows(oKtr)(65) < mon_begins Then 'ttod(oObjectiv.fields("target").value) < ctod(.mon_begins) Then
        '                                tnam = "O"
        '                            ElseIf ds_Objectiv.Tables(0).Rows(oKtr)(58) > mon_begins Then 'ttod(oObjectiv.fields("startdate").value) > ctod(.mon_ending) Then
        '                                tnam = "N"
        '                            Else
        '                                tnam = "C"
        '                            End If
        '                            datawrite(tnam)
        '                            Dim tnam1 As String = ""
        '                            Dim tnam2 As String = ""
        '                            Dim tnam3 As String = ""
        '                            Dim tnam1a As String = ""
        '                            Dim tnam2a As String = ""
        '                            Dim tnam3a As String = ""
        '                            Dim tnam1b As String = ""
        '                            Dim tnam2b As String = ""
        '                            Dim tnam3b As String = ""
        '                            If "" <> Trim(oObjectiv.fields("objno").value) Then
        '                                Dim qp As String = "select top 3 prog_note, notedate, mon_begins, mon_ending from prognote,clients where prognote.client_key = " + ClientKey.ToString.Trim + " and clients.client_key = " + ClientKey.ToString.Trim + " and objno = '" + ds_Objectiv.Tables(0).Rows(oKtr)(40)
        '                                qp = qp + "' and mon_ending <= '" + ReviewForm.mon_ending.ToString.Trim + "' order by mon_ending desc"
        '                                Try
        '                                    ProgNote_Cmd.CommandText = qp
        '                                    da_ProgNote.SelectCommand = ProgNote_Cmd
        '                                    da_ProgNote.Fill(ds_ProgNote, "ProgNote")
        '                                Catch ex As Exception
        '                                    MsgBox("Error:  Unable to select ProgNote data for " + qp + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ProgNote")
        '                                End Try
        '                                If ds_ProgNote.Tables(0).Rows.Count > 0 Then 'Not oPrognote.eof Then
        '                                    tnam1 = ds_ProgNote.Tables(0).Rows(0)(0) '.fields("prog_note").value
        '                                    tnam1 = tnam1.Replace(Chr(34), Chr(39)) 'tnam1=strtran(tnam1,'"',"'")
        '                                    tnam1 = tnam1.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                    tnam1 = tnam1.Replace(Chr(13), Chr(13) + Chr(10))
        '                                    tnam1 = tnam1.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                    wc = nohibits(tnam1, tnam1.Length)
        '                                    PointsToPonder(PointCount).Col2 = tnam1
        '                                    tnam1a = GetMonthName(ds_ProgNote.Tables(0).Rows(0)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(0)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(0)(1)).ToString.Trim
        '                                    tnam1b = GetMonthName(ds_ProgNote.Tables(0).Rows(0)(3)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(0)(3)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(0)(3)).ToString.Trim
        '                                    'oPrognote.MoveNext()
        '                                    If ds_ProgNote.Tables(0).Rows.Count > 1 Then 'Not oPrognote.eof Then
        '                                        tnam2 = ds_ProgNote.Tables(0).Rows(1)(0) 'oPrognote.fields("prog_note").value
        '                                        tnam2 = tnam2.Replace(Chr(34), Chr(39)) 'tnam2=strtran(tnam2,'"',"'")
        '                                        tnam2 = tnam2.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam2 = tnam2.Replace(Chr(13), Chr(13) + Chr(10))
        '                                        tnam2 = tnam2.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam2, tnam2.Length)
        '                                        tnam2a = GetMonthName(ds_ProgNote.Tables(0).Rows(1)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(1)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(1)(1)).ToString.Trim
        '                                        tnam2b = GetMonthName(ds_ProgNote.Tables(0).Rows(1)(3)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(1)(3)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(1)(3)).ToString.Trim
        '                                        'oPrognote.MoveNext()
        '                                        If ds_ProgNote.Tables(0).Rows.Count > 2 Then 'Not oPrognote.eof Then
        '                                            tnam3 = ds_ProgNote.Tables(0).Rows(2)(0) 'oPrognote.fields("prog_note").value
        '                                            tnam3 = tnam3.Replace(Chr(34), Chr(39)) 'tnam3=strtran(tnam3,'"',"'")
        '                                            tnam3 = tnam3.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                            tnam3 = tnam3.Replace(Chr(13), Chr(13) + Chr(10))
        '                                            tnam3 = tnam3.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                            wc = nohibits(tnam3, tnam3.Length)
        '                                            tnam3a = GetMonthName(ds_ProgNote.Tables(0).Rows(2)(1)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(2)(1)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(2)(1)).ToString.Trim
        '                                            tnam3b = GetMonthName(ds_ProgNote.Tables(0).Rows(2)(3)) + " " + DatePart(DateInterval.Day, ds_ProgNote.Tables(0).Rows(2)(3)).ToString.Trim + ", " + DatePart(DateInterval.Year, ds_ProgNote.Tables(0).Rows(2)(3)).ToString.Trim
        '                                        End If
        '                                    End If
        '                                End If
        '                                ds_ProgNote.Clear()
        '                            End If
        '                            Dim qrvn As String = "select top 1 prog_note, notedate, mon_begins, mon_ending from prognote,clients where prognote.client_key = " + ClientKey.ToString.Trim + " and clients.client_key = " + ClientKey.ToString.Trim + " and objno = '" + ds_Objectiv.Tables(0).Rows(oKtr)(40)
        '                            qrvn = qrvn + "' and mon_ending <= '" + ReviewForm.mon_ending.ToString.Trim + "' order by mon_ending desc"
        '                            Try
        '                                RevNote_Cmd.CommandText = qp
        '                                da_RevNote.SelectCommand = RevNote_Cmd
        '                                da_RevNote.Fill(ds_RevNote, "RevNote")
        '                            Catch ex As Exception
        '                                MsgBox("Error:  Unable to select RevNote data for " + qp + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select RevNote")
        '                            End Try
        '                            'tname = ""
        '                            'If Not oRevnote.eof Then
        '                            'tname=strtran(trim(oRevnote.fields("prog_note").value),'"',"'")
        '                            'End If
        '                            Try
        '                                tnam = ds_RevNote.Tables(0).Rows(0)(0).Replace(Chr(34), Chr(39))
        '                            Catch ex As Exception
        '                                tnam = ""
        '                            End Try
        '                            ds_RevNote.Clear()
        '                            datawrite(tnam1)
        '                            datawrite(tnam1a)
        '                            datawrite(tnam1b)
        '                            datawrite(tnam2)
        '                            datawrite(tnam2a)
        '                            datawrite(tnam2b)
        '                            datawrite(tnam3)
        '                            datawrite(tnam3a)
        '                            datawrite(tnam3b)
        '                            datawrite(tname)
        '                            tname = ""  ' revnote
        '                            recordclose()
        '                            MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
        '                            'oObjectiv.Movenext()
        '                        Next 'enddo()
        '                    End If
        '                    datafileclose()
        '                    ds_Objectiv.Clear()
        '                Else
        '                    'getfrom=ascan(thisform.mergedatafiles,thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "OBJHIST.DLW" Or MergeDataFiles(mergeindex).ToUpper = "OBJHIST.DAT" Then
        '                'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            ObjHist_Cmd = Clients_Connection.CreateCommand
        '                            RevNote_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    ' 0. nameofself 
        '                    ' 1. atsked 
        '                    ' 2. atstep                                                
        '                    ' 3. author_key  
        '                    ' 4. basescale1                                            
        '                    ' 5. basescale2                                            
        '                    ' 6. basestep                                              
        '                    ' 7. chaintype 
        '                    ' 8. client_key  
        '                    ' 9. completed                                              
        '                    '10. condition                                                                                            
        '                    '11. criteria                                                                              
        '                    '12. criterilas                                            
        '                    '13. criterimon                                            
        '                    '14. criteriper 
        '                    '15. data                                
        '                    '16. discipline                
        '                    '17. discussfor                                            
        '                    '18. domainn                             
        '                    '19. env_factor 
        '                    '20. eval_lastn                                            
        '                    '21. evalday     
        '                    '22. evalmethod 
        '                    '23. evalmon     
        '                    '24. feedbillin 
        '                    '25. goal                                     
        '                    '26. goal_key    
        '                    '27. goaltarget                                             
        '                    '29. 8hasprogram 
        '                    '30. increase 
        '                    '31. indepyesno 
        '                    '32. is_current 
        '                    '33. is_service 
        '                    '34. lastsessio                                             
        '                    '35. location                  
        '                    '36. longgoal                                                                                                                                                                                                                                                         
        '                    '37. minutes                                               
        '                    '38. money                                                 
        '                    '39. nextsess 
        '                    '40. objective                                                                                                                                                                                                                                                      
        '                    '41. objno  
        '                    '42. perflevel                                                                                                                                                                                                                                                        
        '                    '43. perflevelcount 
        '                    '44. plan_key 
        '                    '45. pn_duedate                                             
        '                    '46. priority 
        '                    '47. prog0  
        '                    '48. progdone                                               
        '                    '49. progmade 
        '                    '50. progmeasur 
        '                    '51. progsteps                                                                                                                                                                                                                                                        
        '                    '52. progstepscount 
        '                    '53. progtitle                                          
        '                    '54. reason                                   
        '                    '55. resp_key    
        '                    '56. revfirst         
        '                    '57. revlast          
        '                    '58. site     
        '                    '59. startdate                                              
        '                    '60. startstep                                             
        '                    '61. status                    
        '                    '62. strategy                                                                                                                                                                                                                                                         
        '                    '63. subtarscl1                                            
        '                    '64. subtarscl2                                            
        '                    '65. subtarstep                                            
        '                    '66. target                                                 
        '                    '67. taskanal                                                                                                                                                                                                                                                         
        '                    '68. taskanalcount 
        '                    '69. termcode 
        '                    '70. termdate                                               
        '                    '71. totaltask 
        '                    '72. usebaselin 
        '                    '73. usesubtarg 
        '                    '74. timestamp_column   
        '                    '75. obj_key     
        '                    '76. strategy2                                                                                                                                                                                                                                                        
        '                    '77. strategy3                                                                                                                                                                                                                                                        
        '                    '78. strategy4                                                                                                                                                                                                                                                        
        '                    '79. strategy5                                                                                                                                                                                                                                                        
        '                    '80. strategy6                                                                                                                                                                                                                                                        
        '                    '81. supersededby_key 
        '                    '82. sequence    
        '                    '83. positionn                        
        '                    '84. reslast          
        '                    '85. resfirst         
        '                    '86. lastname         
        '                    '87. firstname        
        '                    '88. middlename           
        '                    '89. clientno
        '                    '90. termreason
        '                    oq = "select 'Past " + refertoobj + "' as nameofself, objectiv.*, staff.positionn, staff.llast as reslast, staff.ffirst as resfirst, clients.lname as lastname, clients.fname as firstname, clients.mname as middlename, clients.clientno as clientno, "
        '                    oq = oq + "(select top 1 title from termcode where termcode.code=objectiv.termcode) as termreason from objectiv left outer join staff on objectiv.resp_key=staff.staff_key left outer join clients on clients.client_key=objectiv.client_key"
        '                    oqw = " where objectiv.is_current=0 and objectiv.client_key=" + LTrim(Str(.ClientKey)) + " and objectiv.termdate>='" + ReviewForm.mon_begins + "' and objectiv.termdate<='" + ReviewForm.mon_ending + "'"
        '                    oord = " order by objectiv.objno, objectiv.startdate"
        '                    oord = oord.ToUpper
        '                    oquery = oq + oqw + oord
        '                    Try
        '                        ObjHist_Cmd.CommandText = qp
        '                        da_ObjHist.SelectCommand = ObjHist_Cmd
        '                        da_ObjHist.Fill(ds_ObjHist, "ObjHist")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select ObjHist data for " + qp + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ObjHist")
        '                    End Try
        '                    DataFileOpen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    If ds_ObjHist.Tables(0).Rows.Count > 0 Then
        '                        Dim y As Integer
        '                        For y = 0 To ds_ObjHist.Tables(0).Columns.Count - 1
        '                            tnam = ds_ObjHist.Tables(0).Columns(y).ColumnName.Trim
        '                            If tnam.ToLower <> "timestamp_column" Then
        '                                FieldNameWrite(tnam)
        '                            End If
        '                        Next
        '                        headerclose()
        '                        Dim ohKtr As Integer
        '                        For ohKtr = 0 To ds_ObjHist.Tables(0).Rows.Count - 1 'Do While Not oObjHist.eof
        '                            PointCount = PointCount + 1
        '                            ReDim Preserve PointsToPonder(PointCount)
        '                            PointsToPonder(PointCount).Col1 = ds_ObjHist.Tables(0).Rows(ohKtr)(0).trim + " " + ds_ObjHist.Tables(0).Rows(ohKtr)(41).Trim + ": " + ds_ObjHist.Tables(0).Rows(ohKtr)(53).Trim
        '                            PointsToPonder(PointCount).Col2 = ds_ObjHist.Tables(0).Rows(ohKtr)(90)
        '                            PointsToPonder(PointCount).Col3 = "OBJHIST.DLW"
        '                            PointsToPonder(PointCount).Col4 = ds_ObjHist.Tables(0).Rows(ohKtr)(75)
        '                            PointsToPonder(PointCount).Col5 = ds_ObjHist.Tables(0).Rows(ohKtr)(0)
        '                            For zm = 0 To oObjHist.fields.count - 1
        '                                fnm = lower(oObjHist.fields(zm).name)
        '                                fty = oObjHist.fields(zm).type
        '                                If fnm = "timestamp_column" Or Trim(fnm) = "picture" Or Trim(fnm) = "voice_note" Then
        '                                ElseIf fty.ToLower = "boolean" Then ' = 11 Then
        '                                    tnam = IIf(ds_ObjHist.Tables(0).Rows(ohKtr)(zm), "Yes", "No")
        '                                    'ElseIf between(fty, 2, 6) Or between(fty, 14, 21) Or fty = 64 Or fty = 131 Or fty = 139 Then
        '                                ElseIf fty.ToLower = "int43" Or fty.ToLower = "single" Or fty.ToLower = "double" Then
        '                                    tnam = ds_ObjHist.Tables(0).Rows(ohKtr)(zm).tostring.trim 'LTrim(Str(oObjHist.fields(zm).value))
        '                                    'ElseIf fty = 7 Or between(fty, 133, 135) Then
        '                                ElseIf fty.ToLower = "date" Or fty.ToLower = "datetime" Then ' = 7 Or between(fty, 133, 135) Then
        '                                    Dim sf As Date = ds_ObjHist.Tables(0).Rows(ohKtr)(zm) 'dtoc(ttod(oObjHist.fields(zm).value))
        '                                    If sf = #1/1/1900# Then 'dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                        tnam = "No Date Given"
        '                                    Else
        '                                        tnam = GetMonthName(sf) + " " + DatePart(DateInterval.Day, sf).ToString.Trim + ", " + DatePart(DateInterval.Year, sf).ToString.Trim
        '                                    End If
        '                                Else
        '                                    tnam = ds_ObjHist.Tables(0).Rows(ohKtr)(zm) 'Trim(oObjHist.fields(zm).value)
        '                                    If tnam Is Nothing OrElse tnam.Equals(System.DBNull.Value) Then
        '                                        tnam = ""
        '                                    End If
        '                                    If mgname.substring(mgname.trim.length - 5, 4) = ".DLW" Then 'upper(Right(mgname, 4)) = ".DLW" Then
        '                                        tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                        tnam = tnam.Replace(Chr(146), Chr(39))
        '                                        tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                                        tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam, tnam.Length)
        '                                    End If
        '                                    Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                        tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                                    Loop '           enddo()
        '                                End If 'endcase()
        '                                If Not fnm = "timestamp_column" Then
        '                                    datawrite(tnam)
        '                                End If
        '                            Next
        '                            recordclose()
        '                            MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
        '                            'oObjHist.Movenext()
        '                        Next '    enddo()
        '                    End If
        '                    datafileclose()
        '                    ds_ObjHist.Clear()
        '                    'oObjHist.Close()
        '                    'oObjHist = ""
        '                    'release(oObjHist)
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf upper(.MergeDataFiles(mergeindex)) = "SERVOBJ.DLW" Or upper(.MergeDataFiles(mergeindex)) = "SERVOBJ.DAT" Then
        '                'If adir(wc, addbs(thisform.mergeworkdir) + .MergeDataFiles(mergeindex)) = 0 Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            ObjHist_Cmd = Clients_Connection.CreateCommand
        '                            RevNote_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    ' 0. nameofself 
        '                    ' 1. lastname         
        '                    ' 2. firstname        
        '                    ' 3. resfirst         
        '                    ' 4. reslast          
        '                    ' 5. asmdone_key 
        '                    ' 6. assess_key 
        '                    ' 7. assess_val                                                                                                                                                                                               
        '                    ' 8. assessment_key 
        '                    ' 9. billminute                                            
        '                    '10. client_key  
        '                    '11. completed                                              
        '                    '12. comptype 
        '                    '13. currihp 
        '                    '14. cyclehour                                             
        '                    '15. cycleday 
        '                    '16. cyclemin                                              
        '                    '17. cyclemon 
        '                    '18. daycomp 
        '                    '19. dischnotes                                                                                                                                                                                                                                                       
        '                    '20. discipline                
        '                    '21. executed                                               
        '                    '22. feedbillin 
        '                    '23. goal_key    
        '                    '24. in_ihp 
        '                    '25. in_review 
        '                    '26. mon_begins                                             
        '                    '27. mon_ending                                             
        '                    '28. mpf_key     
        '                    '29. notes                                                                                                                                                                                                                                                            
        '                    '30. objective                                                                                                                                                                                                                                                        
        '                    '31. objno  
        '                    '32. plan_key    
        '                    '33. probno 
        '                    '34. resp_key    
        '                    '35. startdate                                              
        '                    '36. target                                                 
        '                    '37. title                                              
        '                    '38. transition 
        '                    '39. transtargt                                             
        '                    '40. timestamp_column   
        '                    '41. servobj_key 
        '                    '42. stafeval_key 
        '                    '43. teameval_key 
        '                    '44. status                    
        '                    '45. asmtitle                                           
        '                    '46. asmsubtitle                                        
        '                    '47. usetimeslips 
        '                    '48. objsignoff 
        '                    '49. signature                                                                                                                                                                                                                                                        
        '                    '50. signoffdate                                            
        '                    '51. so_state                  
        '                    '52. enroll_key  
        '                    '53. voice_note                                                                                                                                                                                                                                                       
        '                    '54. positionn                        
        '                    '55. lname            
        '                    '56. fname            
        '                    '57. mname
        '                    '58. clientno
        '                    oq = "select '" + refertoserv + "' as nameofself, clients.lname as lastname, clients.fname as firstname, staff.ffirst as resfirst, staff.llast as reslast, servobj.*, staff.positionn, clients.lname, clients.fname, clients.mname, clients.clientno as "
        '                    oq = oq + "clientno from servobj left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on clients.client_key=servobj.client_key"
        '                    oqw = " where servobj.client_key=" + ClientKey.ToString.Trim + " and servobj.plan_key=0 and ( (not (servobj.mon_begins>'" + ReviewForm.mon_ending.ToString.Trim + "' or servobj.mon_ending<'" + ReviewForm.mon_begins.ToString.Trim + "' or servobj.comptype='E' "
        '                    oqw = oqw + "or servobj.in_review=0)) or (servobj.mon_begins='1/1/1900' and  not (servobj.startdate>'" + ReviewForm.mon_ending.ToString.Trim + "' or ( servobj.completed<'" + ReviewForm.mon_begins.ToString.Trim + "' and servobj.completed<>'1/1/1900') "
        '                    oqw = oqw + "or servobj.comptype='E' or servobj.in_review=0)) )"
        '                    If "" <> ReviewForm.revprefix Then
        '                        Dim rpl As Integer = ReviewForm.revprefix.length
        '                        oqw = oqw + " and right(objno," + rpl.ToString.Trim + ")='" + ReviewForm.revprefix + "'"
        '                    End If
        '                    oord = " order by servobj.objno, servobj.startdate"
        '                    oord = oord.ToUpper
        '                    oquery = oq + oqw + oord
        '                    Try
        '                        ServObj_Cmd.CommandText = oquery
        '                        da_ServObj.SelectCommand = ServObj_Cmd
        '                        da_ServObj.Fill(ds_ServObj, "ServObj")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select ServObj data for " + oquery + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        '                    End Try
        '                    DataFileOpen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    If ds_ServObj.Tables(0).Rows.Count > 0 Then
        '                        Dim y As Integer
        '                        For y = 0 To ds_ServObj.Tables(0).Columns.Count - 1 'oServObj.fields.count
        '                            tnam = ds_ServObj.Tables(0).Columns(y).ColumnName.Trim 'Trim(oServObj.fields(y - 1).name)
        '                            If tnam.ToLower <> "timestamp_column" Then
        '                                FieldNameWrite(tnam)
        '                            End If
        '                        Next
        '                        FieldNameWrite("OLDNEWCODE")
        '                        headerclose()
        '                        Dim soKtr As Integer
        '                        For soKtr = 0 To ds_ServObj.Tables(0).Rows.Count - 1 'Do While Not oServObj.eof
        '                            PointCount = PointCount + 1
        '                            ReDim Preserve PointsToPonder(PointCount)
        '                            If glcustomBrass Then
        '                                PointsToPonder(PointCount).Col1 = "Objective " + ds_ServObj.Tables(0).Rows(soKtr)(31).Trim + ": "
        '                            Else
        '                                PointsToPonder(PointCount).Col1 = ds_ServObj.Tables(0).Rows(soKtr)(0).trim + " " + ds_ServObj.Tables(0).Rows(soKtr)(31).Trim + ": " + ds_ServObj.Tables(0).Rows(soKtr)(37).Trim
        '                            End If
        '                            PointsToPonder(PointCount).Col2 = ds_ServObj.Tables(0).Rows(soKtr)(29).Trim 'Trim(oServObj.fields("notes").value)
        '                            PointsToPonder(PointCount).Col3 = "SERVOBJ.DLW"
        '                            PointsToPonder(PointCount).Col4 = ds_ServObj.Tables(0).Rows(soKtr)(41).Trim 'oServObj.fields("servobj_key").value
        '                            PointsToPonder(PointCount).Col5 = ds_ServObj.Tables(0).Rows(soKtr)(0).Trim 'oServObj.fields("nameofself").value
        '                            For zm = 0 To ds_ServObj.Tables(0).Columns.Count - 1 'oServObj.fields.count - 1
        '                                fnm = ds_ServObj.Tables(0).Columns(y).ColumnName.Trim.ToLower 'lower(oServObj.fields(zm).name)
        '                                fty = ds_ServObj.Tables(0).Columns(y).DataType 'oServObj.fields(zm).type
        '                                If fnm.Trim.ToLower = "timestamp_column" Or fnm.Trim.ToLower = "picture" Or fnm.Trim.ToLower = "voice_note" Then
        '                                ElseIf fty.Trim.ToLower = "boolean" Then 'fty = 11 Then
        '                                    tnam = IIf(ds_ServObj.Tables(0).Rows(soKtr)(zm), "Yes", "No")
        '                                    'ElseIf between(fty, 2, 6) Or between(fty, 14, 21) Or fty = 64 Or fty = 131 Or fty = 139 Then
        '                                ElseIf fty.ToLower = "int43" Or fty.ToLower = "single" Or fty.ToLower = "double" Then
        '                                    tnam = ds_ServObj.Tables(0).Rows(soKtr)(zm).tostring.trim
        '                                    'ElseIf fty = 7 Or between(fty, 133, 135) Then
        '                                ElseIf fty.ToLower.Trim = "date" Or fty.Trim.ToLower = "datetime" Then ' = 7 Or between(fty, 133, 135) Then
        '                                    sf = ds_ServObj.Tables(0).Rows(soKtr)(zm) 'dtoc(ttod(oServObj.fields(zm).value))
        '                                    If sf = #1/1/1900# Then 'sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                        tnam = "No Date Given"
        '                                    Else
        '                                        tnam = GetMonthName(sf) + " " + DatePart(DateInterval.Day, sf).tostring.trim + ", " + DatePart(DateInterval.Year, sf).tostring.trim
        '                                    End If
        '                                Else
        '                                    tnam = ds_ServObj.Tables(0).Rows(soKtr)(zm).Trim
        '                                    If tnam Is Nothing OrElse tnam.Equals(System.DBNull.Value) Then
        '                                        tnam = ""
        '                                    End If
        '                                    If mgname.ToUpper.Substring(mgname.Length - 5, 4) = ".DLW" Then 'upper(Right(mgname, 4)) = ".DLW" Then
        '                                        tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                        tnam = tnam.Replace(Chr(146), Chr(39))
        '                                        tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                                        tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam, tnam.Length)
        '                                    End If
        '                                    Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                        tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                                    Loop '              enddo()
        '                                End If
        '                                If tnam Is Nothing OrElse tnam.Equals(System.DBNull.Value) Then
        '                                    tnam = ""
        '                                End If
        '                                If Not fnm.Trim.ToLower = "timestamp_column" Then
        '                                    datawrite(tnam)
        '                                End If
        '                            Next
        '                            datawrite(tnam)
        '                            recordclose()
        '                            MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
        '                            'oServObj.MoveNext()
        '                        Next 'enddo()
        '                    End If
        '                    datafileclose()
        '                    ds_ServObj.Clear()
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "TEAMMEMB.DLW" Or MergeDataFiles(mergeindex).ToUpper = "TEAMMEMB.DAT" Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    oq = "select 'TEAMMEMB' as nameofself, teammemb.*, substring(rtrim(staff.ffirst)+rtrim(' '+staff.middle)+' '+rtrim(staff.llast)+space(32),1,32) as name, staff.address, staff.city, staff.state, staff.zip, substring(staff.positionn+space(32),1,32), "
        '                    oq = oq + "clients.lname, clients.fname, clients.mname, clients.clientno  from teammemb left outer join staff on teammemb.staff_key=staff.staff_key left outer join clients on teammemb.client_key=clients.client_key where teammemb.staff_key>0 and "
        '                    oq = oq + "teammemb.client_key=" + ClientKey.ToString.Trim + " and clients.client_key=" + ClientKey.ToString.Trim + " union all select 'TEAMMEMB' as nameofself, teammemb.*, substring(contacts.contact+space(32),1,32) as name, contacts.address, "
        '                    oq = oq + "contacts.city, contacts.state, contacts.zip, substring(contacts.relation+space(32),1,32), clients.lname, clients.fname, clients.mname, clients.clientno  from teammemb left outer join contacts on teammemb.contac_key=contacts.contac_key "
        '                    oq = oq + "left outer join clients on teammemb.client_key=clients.client_key where teammemb.contac_key>0 and teammemb.client_key=" + ClientKey.ToString.Trim + " and clients.client_key=" + ClientKey.ToString.Trim
        '                    basicmdata(oq, MergeDataFiles(mergeindex))
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "ENROLL.DLW" Or MergeDataFiles(mergeindex).ToUpper = "ENROLL.DAT" Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    oq = "select 'ENROLL' as nameofself, enroll.*, provider.address, provider.city, provider.state, provider.zip, provider.phone1, clients.lname, clients.fname, clients.mname, clients.clientno from enroll left "
        '                    oq = oq + "outer join provider on enroll.prov_key=provider.prov_key, clients where enroll.client_key=" + LTrim(Str(.ClientKey)) + " and clients.client_key=" + LTrim(Str(.ClientKey))
        '                    basicmdata(oq, MergeDataFiles(mergeindex))
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "CONTACTS.DLW" Or MergeDataFiles(mergeindex).ToUpper = "CONTACTS.DAT" Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    oq = "select 'CONTACTS' as nameofself, contacts.*, datediff(yy,birthday,'" + dtoc(.planeffective) + "') as agept from contacts, clients where contacts.client_key=" + LTrim(Str(.ClientKey)) + " and clients.client_key="
        '                    oq = oq + LTrim(Str(.ClientKey))
        '                    basicmdata(oq, MergeDataFiles(mergeindex))
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "GOALS.DLW" Or MergeDataFiles(mergeindex).ToUpper = "GOALS.DAT" Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            ObjHist_Cmd = Clients_Connection.CreateCommand
        '                            RevNote_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    ' 0. nameofself 
        '                    ' 1. amplified                                                                                                                                                                                                                                                        
        '                    ' 2. barier_key 
        '                    ' 3. client_key  
        '                    ' 4. completed                                              
        '                    ' 5. goalno 
        '                    ' 6. goalprio          
        '                    ' 7. notes                                                                                                                                                                                                                                                            
        '                    ' 8. persongoal                                                                                                                                                                                                                                                       
        '                    ' 9. resp_key    
        '                    '10. startdate                                              
        '                    '11. target                                                 
        '                    '12. title                                                        
        '                    '13 timestamp_column   
        '                    '14. goal_key    
        '                    '15. positionn                        
        '                    '16. lastname         
        '                    '17. firstname        
        '                    '18. middlename
        '                    '19. clientno
        '                    oq = "select '" + refertogoal + "' as nameofself, goals.*, staff.positionn, clients.lname as lastname, clients.fname as firstname, clients.mname as middlename, clients.clientno as clientno from goals left outer join staff on goals.resp_key=staff.staff_key left "
        '                    oq = oq + "outer join clients on clients.client_key=goals.client_key where goals.client_key=" + LTrim(Str(.ClientKey))
        '                    Try
        '                        Goals_Cmd.CommandText = oq
        '                        da_Goals.SelectCommand = Goals_Cmd
        '                        da_Goals.Fill(ds_Goals, "Goals")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select Goals data for " + oq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
        '                    End Try
        '                    DataFileOpen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    If ds_Goals.Tables(0).Rows.Count > 0 Then
        '                        Dim y As Integer
        '                        For y = 1 To ds_Goals.Tables(0).Columns.Count - 1
        '                            tnam = ds_Goals.Tables(0).Columns(y).ColumnName
        '                            If tnam.ToLower <> "timestamp_column" Then
        '                                FieldNameWrite(tnam)
        '                            End If
        '                        Next
        '                        tnam = "SKILSRVSUP"
        '                        FieldNameWrite(tnam)
        '                        headerclose()
        '                        Dim gKtr As Integer
        '                        For gKtr = 0 To ds_Goals.Tables(0).Rows.Count - 1 'Do While Not oGoals.eof
        '                            PointCount = PointCount + 1
        '                            ReDim Preserve PointsToPonder(PointCount)
        '                            PointsToPonder(PointCount).Col1 = ds_Goals.Tables(0).Rows(gKtr)(0).trim + "  " + ds_Goals.Tables(0).Rows(gKtr)(5).Trim + ": " + ds_Goals.Tables(0).Rows(gKtr)(12)
        '                            PointsToPonder(PointCount).Col2 = ds_Goals.Tables(0).Rows(gKtr)(8) + Chr(13) + Chr(10) + ds_Goals.Tables(0).Rows(gKtr)(1)
        '                            PointsToPonder(PointCount).Col3 = "GOALS.DLW"
        '                            PointsToPonder(PointCount).Col4 = ds_Goals.Tables(0).Rows(gKtr)(14)
        '                            PointsToPonder(PointCount).Col5 = ds_Goals.Tables(0).Rows(gKtr)(0)
        '                            For zm = 0 To ds_Goals.Tables(0).Columns.Count - 1 'oGoals.fields.count - 1
        '                                fnm = lower(oGoals.fields(zm).name)
        '                                fty = ds_Goals.Tables(0).Columns(y).ColumnName.ToLower
        '                                If fnm.Trim = "timestamp_column" Or fnm.Trim = "picture" Or fnm.Trim = "voice_note" Then
        '                                    'ElseIf fty = 11 Then
        '                                ElseIf fty.Trim = "boolean" Then
        '                                    tnam = IIf(ds_Goals.Tables(0).Rows(gKtr)(zm), "Yes", "No")
        '                                    'ElseIf between(fty, 2, 6) Or between(fty, 14, 21) Or fty = 64 Or fty = 131 Or fty = 139 Then
        '                                ElseIf fty.ToLower = "int43" Or fty.ToLower = "single" Or fty.ToLower = "double" Then
        '                                    tnam = ds_Goals.Tables(0).Rows(gKtr)(zm).tostring.trim
        '                                    'ElseIf fty = 7 Or between(fty, 133, 135) Then
        '                                ElseIf fty = "date" Or fty = "datetime" Then
        '                                    sf = ds_Goals.Tables(0).Rows(gKtr)(zm)
        '                                    If sf = #1/1/1900# Then 'dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                        tnam = "No Date Given"
        '                                    Else
        '                                        tnam = GetMonthName(sf) + " " + DatePart(DateInterval.Day, sf).tostring.trim + ", " + DatePart(DateInterval.Year, sf).tostring.trim
        '                                    End If
        '                                Else
        '                                    tnam = ds_Goals.Tables(0).Rows(gKtr)(zm)
        '                                    If tnam Is Nothing OrElse tnam.Equals(System.DBNull.Value) Then
        '                                        tnam = ""
        '                                    End If
        '                                    If upper(Right(mgname, 4)) = ".DLW" Then
        '                                        tnam = tnam.Replace(Chr(34), Chr(39)) 'tnam=strtran(tnam,'"',"'")
        '                                        tnam = tnam.Replace(Chr(146), Chr(39))
        '                                        tnam = tnam.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                        tnam = tnam.Replace(Chr(13), Chr(13) + Chr(10))
        '                                        tnam = tnam.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                                        wc = nohibits(tnam, tnam.Length)
        '                                    End If
        '                                    Do While tnam.Substring(tnam.Length - 3, 2) = Chr(13) + Chr(10) 'Right(tnam, 2) = Chr(13) + Chr(10)
        '                                        tnam = tnam.Substring(0, tnam.Length - 2) 'subs(tnam, 1, Len(tnam) - 2)
        '                                    Loop '              enddo()
        '                                End If
        '                                If Not fnm = "timestamp_column" Then
        '                                    datawrite(tnam)
        '                                End If
        '                            Next
        '                            Dim rq As String = "select title from recommendations where goal_key = " + ds_Goals.Tables(0).Rows(gKtr)(14).ToString.Trim
        '                            Try
        '                                Recommendations_Cmd.CommandText = rq
        '                                da_Recommendations.SelectCommand = Recommendations_Cmd
        '                                da_Recommendations.Fill(ds_Recommendations, "Recommendations")
        '                            Catch ex As Exception
        '                                MsgBox("Error:  Unable to select Recommendations data for " + rq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Recommendations")
        '                            End Try
        '                            tnam = ""
        '                            If ds_Recommendations.Tables(0).Rows.Count > 0 Then '(Not oRecommendations.eof) Then
        '                                Dim rKtr As Integer
        '                                For rKtr = 0 To ds_Recommendations.Tables(0).Rows.Count - 1 'Do While Not oRecommendations.eof
        '                                    tnam = tnam + "  " + ds_Recommendations.Tables(0).Rows(rKtr)(0).Trim + Chr(13) + Chr(10)
        '                                    'oRecommendations.MoveNext()
        '                                Next 'enddo()
        '                            End If
        '                            ds_Recommendations.Clear()
        '                            datawrite(tnam)
        '                            recordclose()
        '                            MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
        '                            sumct = sumct + 1
        '                            'oGoals.Movenext()
        '                        Next '        enddo()
        '                    End If
        '                    datafileclose()
        '                    ds_Goals.Clear()
        '                Else
        '                    'getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '                    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '                    Dim WhatDaHeck As Integer
        '                    For WhatDaHeck = 0 To MergeDataFiles.GetUpperBound(0)
        '                        If WhatDaHeck <> mergeindex Then
        '                            If MergeDataFiles(WhatDaHeck) = MergeDataFiles(mergeindex) Then
        '                                MergeRecCounts(mergeindex) = MergeRecCounts(WhatDaHeck)
        '                                Exit For
        '                            End If
        '                        End If
        '                    Next
        '                End If
        '            ElseIf MergeDataFiles(mergeindex).ToUpper = "GOALSUPP.DLW" Or MergeDataFiles(mergeindex).ToUpper = "GOALSUPP.DAT" Then
        '                If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
        '                    If Not CloseClientsConnection Then
        '                        Try
        '                            Clients_Connection.Open()
        '                            Clients_Cmd = Clients_Connection.CreateCommand
        '                            MPFElements_Cmd = Clients_Connection.CreateCommand
        '                            AI_Cmd = Clients_Connection.CreateCommand
        '                            AI_Injur_Cmd = Clients_Connection.CreateCommand
        '                            Behavior_Cmd = Clients_Connection.CreateCommand
        '                            ProgNote_Cmd = Clients_Connection.CreateCommand
        '                            EventLog_Cmd = Clients_Connection.CreateCommand
        '                            List_Cmd = Clients_Connection.CreateCommand
        '                            ServObj_Cmd = Clients_Connection.CreateCommand
        '                            Objectiv_Cmd = Clients_Connection.CreateCommand
        '                            ObjHist_Cmd = Clients_Connection.CreateCommand
        '                            RevNote_Cmd = Clients_Connection.CreateCommand
        '                            Goals_Cmd = Clients_Connection.CreateCommand
        '                            Recommendations_Cmd = Clients_Connection.CreateCommand
        '                            CloseClientsConnection = True
        '                        Catch ex As Exception
        '                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '                        End Try
        '                    End If
        '                    ' 0. rectype 
        '                    ' 1. nameofself 
        '                    ' 2. lastname         
        '                    ' 3. firstname        
        '                    ' 4. resfirst         
        '                    ' 5. reslast          
        '                    ' 6. amplified                                                                                                                                                                                                                                                        
        '                    ' 7. barier_key 
        '                    ' 8. client_key  
        '                    ' 9. completed                                              
        '                    '10. goalno 
        '                    '11. goalprio          
        '                    '12. notes                                                                                                                                                                                                                                                            
        '                    '13. persongoal                                                                                                                                                                                                                                                       
        '                    '14. resp_key    
        '                    '15. startdate                                              
        '                    '16. target                                                 
        '                    '17. title                                                        
        '                    '18. timestamp_column   
        '                    '19. goal_key    
        '                    '20. positionn                        
        '                    '21. lname            
        '                    '22. fname            
        '                    '23. mname
        '                    '24. clientno
        '                    oq = "select 'Goal' as rectype,'" + refertogoal + "' as nameofself, clients.lname as lastname, clients.fname as firstname, staff.ffirst as resfirst, staff.llast as reslast, goals.*, staff.positionn, clients.lname, clients.fname, clients.mname, "
        '                    oq = oq + "clients.clientno from goals left outer join staff on goals.resp_key=staff.staff_key left outer join clients on clients.client_key=goals.client_key where goals.client_key=" + ClientKey.ToString.Trim
        '                    If "" <> ReviewForm.revprefix Then
        '                        oq = oq + " and upper(left(goals.goalno," + LTrim(Str(Len(Trim(ReviewForm.revprefix)))) + "))='" + upper(Trim(ReviewForm.revprefix)) + "'"
        '                    End If
        '                    Try
        '                        Goals_Cmd.CommandText = oq
        '                        da_Goals.SelectCommand = Goals_Cmd
        '                        da_Goals.Fill(ds_Goals, "Goals")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select Goals data for " + oq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
        '                    End Try
        '                    otq = "select objectiv.*, '' as oreslast, '' as oresfirst from objectiv where goal_key = -1"
        '                    Try
        '                        Objectiv_Cmd.CommandText = otq
        '                        da_Objectiv.SelectCommand = Objectiv_Cmd
        '                        da_Objectiv.Fill(ds_Objectiv, "Objectiv")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select Objectiv data for " + otq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
        '                    End Try
        '                    osq = "select servobj.*, title as stitle, notes as snotes, '' as sreslast, '' as sresfirst from servobj where goal_key = -1"
        '                    Try
        '                        ServObj_Cmd.CommandText = osq
        '                        da_ServObj.SelectCommand = ServObj_Cmd
        '                        da_ServObj.Fill(ds_ServObj, "ServObj")
        '                    Catch ex As Exception
        '                        MsgBox("Error:  Unable to select ServObj data for " + osq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        '                    End Try
        '                    DataFileOpen()
        '                    mgname = MergeDataFiles(mergeindex)
        '                    Dim foundagoal As Boolean = False
        '                    Dim NumGoalFie As Integer = ds_Goals.Tables(0).Columns.Count
        '                    Dim NumTrainFie As Integer = ds_Objectiv.Tables(0).Columns.Count
        '                    Dim NumServFie As Integer = ds_ServObj.Tables(0).Columns.Count
        '                    Dim GoalFields(NumGoalFie - 1)
        '                    Dim y As Integer
        '                    For y = 0 To ds_Goals.Tables(0).Columns.Count - 1
        '                        tnam = ds_Goals.Tables(0).Columns(y).ColumnName.Trim
        '                        GoalFields(y) = tnam
        '                        If tnam.ToLower <> "timestamp_column" Then
        '                            FieldNameWrite(tnam)
        '                        End If
        '                    Next
        '                    Dim TrainFields(NumTrainFie - 1)
        '                    Dim yy As Integer
        '                    Dim AlreadyHaveField As Boolean
        '                    For y = 0 To ds_Objectiv.Tables(0).Columns.Count - 1
        '                        tnam = ds_Objectiv.Tables(0).Columns(y).ColumnName.Trim
        '                        TrainFields(y) = tnam
        '                        If tnam.ToLower <> "timestamp_column" Then 'And ascan(GoalFields, tnam) = 0 Then
        '                            AlreadyHaveField = False
        '                            For yy = 0 To GoalFields.GetUpperBound(0)
        '                                If tnam = GoalFields(yy) Then
        '                                    AlreadyHaveField = True
        '                                    Exit For
        '                                End If
        '                            Next
        '                            If Not AlreadyHaveField Then
        '                                FieldNameWrite(tnam)
        '                            End If
        '                        End If
        '                    Next
        '                    tnam = "CURRNOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "CURRNDATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "CURRNEND"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1NOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1DATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS1END"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2NOTE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2DATE"
        '                    FieldNameWrite(tnam)
        '                    tnam = "MINUS2END"
        '                    FieldNameWrite(tnam)
        '                    tnam = "REVNOTE"
        '                    FieldNameWrite(tnam)
        '                    Dim ServFields(NumServFie - 1)
        '                    For y = 0 To ds_ServObj.Tables(0).Columns.Count - 1
        '                        tnam = ds_ServObj.Tables(0).Columns(y).ColumnName.Trim
        '                        ServFields(y) = tnam
        '                        If tnam.ToLower <> "timestamp_column" Then 'And ascan(GoalFields, tnam) = 0 And ascan(TrainFields, tnam) = 0 Then
        '                            AlreadyHaveField = False
        '                            For yy = 0 To GoalFields.GetUpperBound(0)
        '                                If tnam = GoalFields(yy) Then
        '                                    AlreadyHaveField = True
        '                                    Exit For
        '                                End If
        '                            Next
        '                            If Not AlreadyHaveField Then
        '                                For yy = 0 To TrainFields.GetUpperBound(0)
        '                                    If tnam = TrainFields(yy) Then
        '                                        AlreadyHaveField = True
        '                                        Exit For
        '                                    End If
        '                                Next
        '                            End If
        '                            If Not AlreadyHaveField Then
        '                                FieldNameWrite(tnam)
        '                            End If
        '                        End If
        '                    Next
        '                    tnam = "BARNAME"
        '                    thisform.fieldnamewrite(tnam)
        '                    tnam = "SKILSRVSUP"
        '                    thisform.fieldnamewrite(tnam)
        '                    tnam = "PAGEBEFORE"
        '                    thisform.fieldnamewrite(tnam)
        '                    thisform.headerclose()
        '                    Do While Not oGoals.eof
        '                        .PointCount = .PointCount + 1
        '          declare pointstoponder(pointcount).col5
        '                        If glcustomBrass Then
        '            pointstoponder(pointcount).col1='Personal Goal: '+trim(oGoals.fields("goalno").value)+", "
        '                        Else
        '            pointstoponder(pointcount).col1=trim(oGoals.fields("rectype").value)+' '+trim(oGoals.fields("goalno").value)+": "+trim(oGoals.fields("title").value)
        '                        End If
        '                        PointsToPonder(PointCount).Col2 = Trim(oGoals.fields("persongoal").value) + Chr(13) + Chr(10) + Trim(oGoals.fields("amplified").value)
        '                        PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
        '                        PointsToPonder(PointCount).Col4 = oGoals.fields("goal_key").value
        '                        PointsToPonder(PointCount).Col5 = oGoals.fields("nameofself").value
        '                        For zm = 0 To oGoals.fields.count - 1
        '                            fnm = lower(oGoals.fields(zm).name)
        '                            fty = oGoals.fields(zm).type
        '            do case
        '            case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '            case fty=11
        '                                tnam = IIf(oGoals.fields(zm).value, "Yes", "No")
        '            case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                tnam = LTrim(Str(oGoals.fields(zm).value))
        '            case fty=7  or  between(fty,133,135)
        '                                sf = dtoc(ttod(oGoals.fields(zm).value))
        '              if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                    tnam = "No Date Given"
        '                                Else
        '                tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                End If
        '                                otherwise()
        '                                tnam = Trim(oGoals.fields(zm).value)
        '                                If isnull(tnam) Then
        '                                    tnam = ""
        '                                End If
        '                                If upper(Right(mgname, 4)) = ".DLW" Then
        '                tnam=strtran(tnam,'"',"'")
        '                                    tnam = strtran(tnam, Chr(146), "'")
        '                                    tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                    tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                    tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                wc=nohibits(@tnam,len(tnam))
        '                                End If
        '                                Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                    tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                    enddo()
        '                                    endcase()
        '                                    If Not fnm = "timestamp_column" Then
        '                                        thisform.datawrite(tnam)
        '                                    End If
        '          next
        '                        For zm = 0 To oObjectiv.fields.count - 1
        '                            fnm = lower(oObjectiv.fields(zm).name)
        '                            If ascan(goalfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                tnam = ""
        '                                thisform.datawrite(tnam)
        '                            End If
        '                        Next
        '                        For zm = 1 To 10
        '                            tnam = ""
        '                            thisform.datawrite(tnam)
        '                        Next
        '                        For zm = 0 To oServobj.fields.count - 1
        '                            fnm = lower(oServobj.fields(zm).name)
        '                            If ascan(goalfields, fnm) = 0 And ascan(trainfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                tnam = ""
        '                                thisform.datawrite(tnam)
        '                            End If
        '                        Next
        '                        tnam = ""  ' goals have no barname
        '                        thisform.datawrite(tnam)
        '                        oRecommendations = CreateObject("ADODB.Recordset")
        '                        oRecommendations.ActiveConnection = oConnection
        '                        oRecommendations.Open("select title, tobj_key, sobj_key, recomend_key from recommendations where goal_key = " + LTrim(Str(oGoals.fields("goal_key").value)), , 1, 3)
        '                        barct = 0
        '          declare barray[1,4]
        '                        tnam = ""
        '                        Do While Not oRecommendations.eof
        '                            tnam = tnam + "  " + Trim(oRecommendations.fields("title").value) + Chr(13) + Chr(10)
        '                            barct = barct + 1
        '            declare barray[barct,4]
        '            barray[barct,1]=oRecommendations.fields("title").value
        '            barray[barct,2]=oRecommendations.fields("tobj_key").value
        '            barray[barct,3]=oRecommendations.fields("sobj_key").value
        '            barray[barct,4]=oRecommendations.fields("recomend_key").value
        '                            oRecommendations.MoveNext()
        '                            enddo()
        '                            oRecommendations.Close()
        '                            oRecommendations = ""
        '                            release(oRecommendations)
        '                            thisform.datawrite(tnam)
        '                            tnam = "N"
        '                            If oGoals.fields("rectype").value = "Goal" And Not foundagoal Then
        '                                tnam = "Y"
        '                                foundagoal = True
        '                            End If
        '                            thisform.datawrite(tnam)
        '                         (mergeindex)counts([mergeindex] = .mergereccounts(mergeindex) + 1)
        '                            thisform.recordclose()
        '                            For zy = 1 To barct
        '            otq="select objectiv.*, staff.llast as oreslast, staff.ffirst as oresfirst from objectiv left outer join staff on staff.staff_key=objectiv.resp_key,recommendations where recommendations.tobj_key=objectiv.obj_key and recommendations.recomend_key="+ltrim(str(barray[zy,4]))
        '                                oObjectiv = CreateObject("ADODB.Recordset")
        '                                oObjectiv.ActiveConnection = oConnection
        '                                oObjectiv.Open(otq, , 1, 3)
        '                                osq = "select servobj.*, servobj.title as stitle, servobj.notes as snotes, staff.llast as sreslast, staff.ffirst as sresfirst from servobj left outer join staff on staff.staff_key=servobj.resp_key,recommendations where "
        '            osq=osq+"recommendations.sobj_key=servobj.servobj_key and recommendations.recomend_key="+ltrim(str(barray[zy,4]))
        '                                oServObj = CreateObject("ADODB.Recordset")
        '                                oServObj.ActiveConnection = oConnection
        '                                oServObj.Open(osq, , 1, 3)
        '            do case
        '            case barray[zy,2]>0  and   not  oObjectiv.eof
        '                                    .PointCount = .PointCount + 1
        '              declare pointstoponder(pointcount).col5
        '              pointstoponder(pointcount).col1=trim(refertoobj)+' '+trim(oObjectiv.fields("objno").value)+": "+trim(oObjectiv.fields("progtitle").value)
        '                                    PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
        '                                    PointsToPonder(PointCount).Col4 = oObjectiv.fields("obj_key").value
        '                                    PointsToPonder(PointCount).Col5 = refertotrain
        '                                    For zm = 0 To oGoals.fields.count - 1
        '                                        fnm = lower(oGoals.fields(zm).name)
        '                                        fty = oGoals.fields(zm).type
        '                do case
        '                case lower(fnm)="nameofself"
        '                                            tnam = refertoobj
        '                case lower(fnm)="rectype"
        '                                            tnam = "Training"
        '                case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '                case fty=11
        '                                            tnam = IIf(oGoals.fields(zm).value, "Yes", "No")
        '                case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                            tnam = LTrim(Str(oGoals.fields(zm).value))
        '                case fty=7  or  between(fty,133,135)
        '                                            sf = dtoc(ttod(oGoals.fields(zm).value))
        '                  if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                tnam = "No Date Given"
        '                                            Else
        '                    tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                            End If
        '                                            otherwise()
        '                                            tnam = Trim(oGoals.fields(zm).value)
        '                                            If isnull(tnam) Then
        '                                                tnam = ""
        '                                            End If
        '                                            If upper(Right(mgname, 4)) = ".DLW" Then
        '                    tnam=strtran(tnam,'"',"'")
        '                                                tnam = strtran(tnam, Chr(146), "'")
        '                                                tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                                tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                                tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                    wc=nohibits(@tnam,len(tnam))
        '                                            End If
        '                                            Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                                tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                                enddo()
        '                                                endcase()
        '                                                If Not fnm = "timestamp_column" Then
        '                                                    thisform.datawrite(tnam)
        '                                                End If
        '              next
        '                                    For zm = 0 To oObjectiv.fields.count - 1
        '                                        fnm = lower(oObjectiv.fields(zm).name)
        '                                        fty = oObjectiv.fields(zm).type
        '                do case
        '                case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '                case fty=11
        '                                            tnam = IIf(oObjectiv.fields(zm).value, "Yes", "No")
        '                case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                            tnam = LTrim(Str(oObjectiv.fields(zm).value))
        '                case fty=7  or  between(fty,133,135)
        '                                            sf = dtoc(ttod(oObjectiv.fields(zm).value))
        '                  if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                tnam = "No Date Given"
        '                                            Else
        '                    tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                            End If
        '                                            otherwise()
        '                                            tnam = Trim(oObjectiv.fields(zm).value)
        '                                            If isnull(tnam) Then
        '                                                tnam = ""
        '                                            End If
        '                                            If upper(Right(mgname, 4)) = ".DLW" Then
        '                    tnam=strtran(tnam,'"',"'")
        '                                                tnam = strtran(tnam, Chr(146), "'")
        '                                                tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                                tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                                tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                    wc=nohibits(@tnam,len(tnam))
        '                                            End If
        '                                            Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                                tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                                enddo()
        '                                                endcase()
        '                                                If ascan(goalfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                                    thisform.datawrite(tnam)
        '                                                End If
        '              next
        '* minus1note
        '                                    tnam1 = ""
        '                                    tnam2 = ""
        '                                    tnam3 = ""
        '                                    tnam1a = ""
        '                                    tnam2a = ""
        '                                    tnam3a = ""
        '                                    tnam1b = ""
        '                                    tnam2b = ""
        '                                    tnam3b = ""
        '                                    If "" <> Trim(oObjectiv.fields("objno").value) Then
        '                                        oPrognote = CreateObject("ADODB.Recordset")
        '                                        oPrognote.ActiveConnection = oConnection
        '                                        opn = "select top 3 prog_note, notedate, mon_begins, mon_ending from prognote,clients where prognote.client_key = " + LTrim(Str(thisform.clientkey)) + " and clients.client_key = " + LTrim(Str(thisform.clientkey)) + " and objno = '" + oObjectiv.fields("objno").value
        '                                        opn = opn + "' and mon_ending <= '" + ReviewForm.mon_ending + "' order by mon_ending desc"
        '                                        oPrognote.Open(opn, , 1, 3)
        '                                        If Not oPrognote.eof Then
        '                                            tnam1 = oPrognote.fields("prog_note").value
        '                  tnam1=strtran(tnam1,'"',"'")
        '                                            tnam1 = strtran(tnam1, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                            tnam1 = strtran(tnam1, Chr(13), Chr(13) + Chr(10))
        '                                            tnam1 = strtran(tnam1, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                  wc=nohibits(@tnam1,len(tnam1))
        '                                            PointsToPonder(PointCount).Col2 = tnam1
        '                  tnam1a=cmon(oPrognote.fields("notedate").value)+' '+ltrim(str(day(oPrognote.fields("notedate").value),2))+', '+str(year(oPrognote.fields("notedate").value),4)
        '                  tnam1b=cmon(oPrognote.fields("mon_ending").value)+' '+ltrim(str(day(oPrognote.fields("mon_ending").value),2))+', '+str(year(oPrognote.fields("mon_ending").value),4)
        '                                            oPrognote.MoveNext()
        '                                            If Not oPrognote.eof Then
        '                                                tnam2 = oPrognote.fields("prog_note").value
        '                    tnam2=strtran(tnam2,'"',"'")
        '                                                tnam2 = strtran(tnam2, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                                tnam2 = strtran(tnam2, Chr(13), Chr(13) + Chr(10))
        '                                                tnam2 = strtran(tnam2, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                    wc=nohibits(@tnam2,len(tnam2))
        '                    tnam2a=cmon(oPrognote.fields("notedate").value)+' '+ltrim(str(day(oPrognote.fields("notedate").value),2))+', '+str(year(oPrognote.fields("notedate").value),4)
        '                    tnam2b=cmon(oPrognote.fields("mon_ending").value)+' '+ltrim(str(day(oPrognote.fields("mon_ending").value),2))+', '+str(year(oPrognote.fields("mon_ending").value),4)
        '                                                oPrognote.MoveNext()
        '                                                If Not oPrognote.eof Then
        '                                                    tnam3 = oPrognote.fields("prog_note").value
        '                      tnam3=strtran(tnam3,'"',"'")
        '                                                    tnam3 = strtran(tnam3, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                                    tnam3 = strtran(tnam3, Chr(13), Chr(13) + Chr(10))
        '                                                    tnam3 = strtran(tnam3, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                      wc=nohibits(@tnam3,len(tnam3))
        '                      tnam3a=cmon(oPrognote.fields("notedate").value)+' '+ltrim(str(day(oPrognote.fields("notedate").value),2))+', '+str(year(oPrognote.fields("notedate").value),4)
        '                      tnam3b=cmon(oPrognote.fields("mon_ending").value)+' '+ltrim(str(day(oPrognote.fields("mon_ending").value),2))+', '+str(year(oPrognote.fields("mon_ending").value),4)
        '                                                End If
        '                                            End If
        '                                        End If
        '                                        oPrognote.Close()
        '                                        oPrognote = ""
        '                                        release(oPrognote)
        '                                    End If
        '                                    oRevnote = CreateObject("ADODB.Recordset")
        '                                    oRevnote.ActiveConnection = oConnection
        '                                    orevn = "select top 1 prog_note, notedate, mon_begins, mon_ending from prognote,clients where prognote.client_key = " + LTrim(Str(thisform.clientkey)) + " and clients.client_key = " + LTrim(Str(thisform.clientkey)) + " and objno = '" + oObjectiv.fields("objno").value
        '                                    orevn = orevn + "'  and mon_ending <= '" + ReviewForm.mon_ending + "' order by mon_ending desc"
        '                                    oRevnote.Open(orevn, , 1, 3)
        '              tname=''
        '                                    If Not oRevnote.eof Then
        '                tname=strtran(trim(oRevnote.fields("prog_note").value),'"',"'")
        '                                    End If
        '                                    oRevnote.Close()
        '                                    oRevnote = ""
        '                                    release(oRevnote)
        '                                    thisform.datawrite(tnam1)
        '                                    thisform.datawrite(tnam1a)
        '                                    thisform.datawrite(tnam1b)
        '                                    thisform.datawrite(tnam2)
        '                                    thisform.datawrite(tnam2a)
        '                                    thisform.datawrite(tnam2b)
        '                                    thisform.datawrite(tnam3)
        '                                    thisform.datawrite(tnam3a)
        '                                    thisform.datawrite(tnam3b)
        '                                    thisform.datawrite(tname)
        '                                    For zm = 0 To oServobj.fields.count - 1
        '                                        fnm = lower(oServobj.fields(zm).name)
        '                                        If ascan(goalfields, fnm) = 0 And ascan(trainfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                            tnam = ""
        '                                            thisform.datawrite(tnam)
        '                                        End If
        '                                    Next
        '              tnam=trim(barray[zy,1]) ' barname
        '                                    thisform.datawrite(tnam)
        '                                    tnam = ""
        '                                    thisform.datawrite(tnam)
        '                                    tnam = "N"
        '                                    thisform.datawrite(tnam)
        '                                    thisform.recordclose()
        '                             (mergeindex)ereccounts([mergeindex] = .mergereccounts(mergeindex) + 1)
        '            case barray[zy,3]>0  and   not  oServObj.eof
        '                                    .PointCount = .PointCount + 1
        '              declare pointstoponder(pointcount).col5
        '                                    If glcustomBrass Then
        '                pointstoponder(pointcount).col1='Objective '+trim(oServObj.fields("objno").value)+": "
        '                                    Else
        '                pointstoponder(pointcount).col1=trim(refertoserv)+' '+trim(oServObj.fields("objno").value)+": "+trim(oServObj.fields("title").value)
        '                                    End If
        '                                    PointsToPonder(PointCount).Col2 = Trim(oServObj.fields("notes").value)
        '                                    PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
        '                                    PointsToPonder(PointCount).Col4 = oServObj.fields("servobj_key").value
        '                                    PointsToPonder(PointCount).Col5 = refertoserv
        '                                    For zm = 0 To oGoals.fields.count - 1
        '                                        fnm = lower(oGoals.fields(zm).name)
        '                                        fty = oGoals.fields(zm).type
        '                do case
        '                case lower(fnm)="nameofself"
        '                                            tnam = refertoserv
        '                case lower(fnm)="rectype"
        '                  tnam='Service'
        '                case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '                case fty=11
        '                                            tnam = IIf(oGoals.fields(zm).value, "Yes", "No")
        '                case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                            tnam = LTrim(Str(oGoals.fields(zm).value))
        '                case fty=7  or  between(fty,133,135)
        '                                            sf = dtoc(ttod(oGoals.fields(zm).value))
        '                  if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                tnam = "No Date Given"
        '                                            Else
        '                    tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                            End If
        '                                            otherwise()
        '                                            tnam = Trim(oGoals.fields(zm).value)
        '                                            If isnull(tnam) Then
        '                                                tnam = ""
        '                                            End If
        '                  tnam=strtran(tnam,'"',"'")
        '                                            tnam = strtran(tnam, Chr(146), "'")
        '                                            tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                            tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                            tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                  wc=nohibits(@tnam,len(tnam))
        '                                            Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                                tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                                enddo()
        '                                                endcase()
        '                                                If Not fnm = "timestamp_column" Then
        '                                                    thisform.datawrite(tnam)
        '                                                End If
        '              next
        '                                    For zm = 0 To oObjectiv.fields.count - 1
        '                                        fnm = lower(oObjectiv.fields(zm).name)
        '                                        tnam = ""
        '                                        If ascan(servfields, fnm) > 0 And Not fnm = "timestamp_column" Then
        '                                            fty = oServobj.fields(fnm).type
        '                  do case
        '                  case fty=11
        '                                                tnam = IIf(oServobj.fields(fnm).value, "Yes", "No")
        '                  case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                                tnam = LTrim(Str(oServobj.fields(fnm).value))
        '                  case fty=7  or  between(fty,133,135)
        '                                                sf = dtoc(ttod(oServobj.fields(fnm).value))
        '                    if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                    tnam = "No Date Given"
        '                                                Else
        '                      tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                                End If
        '                                                otherwise()
        '                                                tnam = Trim(oServobj.fields(fnm).value)
        '                                                endcase()
        '                endif
        '                                        If ascan(goalfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                            thisform.datawrite(tnam)
        '                                        End If
        '                                    Next
        '                                    For zm = 1 To 10
        '                                        tnam = ""
        '                                        thisform.datawrite(tnam)
        '                                    Next
        '                                    For zm = 0 To oServobj.fields.count - 1
        '                                        fnm = lower(oServobj.fields(zm).name)
        '                                        fty = oServobj.fields(zm).type
        '                                        If ascan(goalfields, fnm) = 0 And ascan(trainfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                  do case
        '                  case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '                  case fty=11
        '                                                tnam = IIf(oServobj.fields(zm).value, "Yes", "No")
        '                  case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                                tnam = LTrim(Str(oServobj.fields(zm).value))
        '                  case fty=7  or  between(fty,133,135)
        '                                                sf = dtoc(ttod(oServobj.fields(zm).value))
        '                    if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                    tnam = "No Date Given"
        '                                                Else
        '                      tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                                End If
        '                                                otherwise()
        '                                                tnam = Trim(oServobj.fields(zm).value)
        '                                                If isnull(tnam) Then
        '                                                    tnam = ""
        '                                                End If
        '                    tnam=strtran(tnam,'"',"'")
        '                                                tnam = strtran(tnam, Chr(146), "'")
        '                                                tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                                tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                                tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                    wc=nohibits(@tnam,len(tnam))
        '                                                Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                                    tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                                    enddo()
        '                                                    endcase()
        '                                                    If isnull(tnam) Then
        '                                                        tnam = ""
        '                                                    End If
        '                                                    thisform.datawrite(tnam)
        '                endif
        '                                    Next
        '              tnam=trim(barray[zy,1]) ' barname
        '                                    thisform.datawrite(tnam)
        '                                    tnam = ""
        '                                    thisform.datawrite(tnam)
        '                                    tnam = "N"
        '                                    thisform.datawrite(tnam)
        '                                    thisform.recordclose()
        '                             (mergeindex)ereccounts([mergeindex] = .mergereccounts(mergeindex) + 1)
        '                                    otherwise()
        '                                    .PointCount = .PointCount + 1
        '              declare pointstoponder(pointcount).col5
        '              pointstoponder(pointcount).col1=barray[zy,1]
        '              pointstoponder(pointcount).col2=''
        '                                    PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
        '              pointstoponder(pointcount).col4=barray[zy,4]
        '                                    PointsToPonder(PointCount).Col5 = "Barrier"
        '                                    For zm = 0 To oGoals.fields.count - 1
        '                                        fnm = lower(oGoals.fields(zm).name)
        '                                        fty = oGoals.fields(zm).type
        '                do case
        '                case lower(fnm)="rectype"
        '                  tnam='Pending'
        '                case lower(fnm)="nameofself"
        '                  tnam='Skill, Service or Support'
        '                case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
        '                case fty=11
        '                                            tnam = IIf(oGoals.fields(zm).value, "Yes", "No")
        '                case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
        '                                            tnam = LTrim(Str(oGoals.fields(zm).value))
        '                case fty=7  or  between(fty,133,135)
        '                                            sf = dtoc(ttod(oGoals.fields(zm).value))
        '                  if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
        '                                                tnam = "No Date Given"
        '                                            Else
        '                    tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
        '                                            End If
        '                                            otherwise()
        '                                            tnam = Trim(oGoals.fields(zm).value)
        '                                            If isnull(tnam) Then
        '                                                tnam = ""
        '                                            End If
        '                  tnam=strtran(tnam,'"',"'")
        '                                            tnam = strtran(tnam, Chr(146), "'")
        '                                            tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
        '                                            tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
        '                                            tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
        '                  wc=nohibits(@tnam,len(tnam))
        '                                            Do While Right(tnam, 2) = Chr(13) + Chr(10)
        '                                                tnam = subs(tnam, 1, Len(tnam) - 2)
        '                                                enddo()
        '                                                endcase()
        '                                                If Not fnm = "timestamp_column" Then
        '                                                    thisform.datawrite(tnam)
        '                                                End If
        '              next
        '                                    For zm = 0 To oObjectiv.fields.count - 1
        '                                        fnm = lower(oObjectiv.fields(zm).name)
        '                                        tnam = ""
        '                                        If ascan(goalfields, fnm) = 0 And Not fnm = "timestamp_column" Then
        '                                            thisform.datawrite(tnam)
        '                                        End If
        '                                    Next
        '                                    For zm = 1 To 10
        '                                        tnam = ""
        '                                        thisform.datawrite(tnam)
        '                                    Next
        '                                    For zm = 0 To oServobj.fields.count - 1
        '                                        fnm = lower(oServobj.fields(zm).name)
        '                                            and scan(goalfields, fnm) = 0.and.ascan(trainfields, fnm) = 0 And  not fnm = "timestamp_column" Then
        '                                        tnam = ""
        '                                        thisform.datawrite(tnam)
        '                                            End If
        '        Next
        '              tnam=trim(barray[zy,1]) ' barname
        '        thisform.datawrite(tnam)
        '        tnam = ""
        '        thisform.datawrite(tnam)
        '        tnam = "N"
        '        thisform.datawrite(tnam)
        '        thisform.recordclose()
        '        .mergereccounts([merg(mergeindex)ergereccounts(mergeindex) + 1)
        '        endcase()
        '          next
        '        oGoals.Movenext()
        '        enddo()
        '        thisform.datafileclose()
        '        oGoals.Close()
        '        oGoals = ""
        '        release(oGoals)
        '      else
        '        getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '        thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '      endif
        '    case upper(.mergedatafiles(mergeindex))="BEHAVIOR.DLW"  or  upper(.mergedatafiles(mergeindex))="BEHAVIOR.DAT"
        '        If adir(wc, addbs(thisform.mergeworkdir) + .mergedatafiles(mergeindex)) = 0 Then
        '        declare bhfie[9,2]
        '        bhfie[1,1]="BANDNUMBER"
        '        bhfie[2,1]="FIRSTONE"
        '        bhfie[3,1]="ANTECEDENT"
        '        bhfie[4,1]="TARGBEHAV"
        '        bhfie[5,1]="BHVPURPOSE"
        '        bhfie[6,1]="FNAME"
        '        bhfie[7,1]="MNAME"
        '        bhfie[8,1]="LNAME"
        '        bhfie[9,1]="CLIENTNO"
        '        bhfie[1,2]=129
        '        bhfie[2,2]=129
        '        bhfie[3,2]=129
        '        bhfie[4,2]=129
        '        bhfie[5,2]=129
        '        bhfie[6,2]=129
        '        bhfie[7,2]=129
        '        bhfie[8,2]=129
        '        bhfie[9,2]=129
        '            bhdex = 9

        '            obr = "select * from behinter where behinter_key=-1"
        '            oBResponse = CreateObject("ADODB.Recordset")
        '            oBResponse.ActiveConnection = oConnection
        '            oBResponse.Open(obr, , 1, 3)
        '            For fiedex = 1 To oBResponse.fields.count
        '                If ascan(bhfie, upper(oBResponse.fields(fiedex - 1).name)) = 0 Then
        '                    bhdex = bhdex + 1
        '            dimension bhfie[bhdex,2]
        '            bhfie[bhdex,1]=upper(oBResponse.fields(fiedex-1).name)
        '            bhfie[bhdex,2]=oBResponse.fields(fiedex-1).type
        '                End If
        '            Next
        '            oBResponse.Close()
        '            oBResponse = ""
        '            obrp = "select * from breplace where breplace_key=-1"
        '            oBReplace = CreateObject("ADODB.Recordset")
        '            oBReplace.ActiveConnection = oConnection
        '            oBReplace.Open(obrp, , 1, 3)
        '            For fiedex = 1 To oBReplace.fields.count
        '                If ascan(bhfie, upper(oBReplace.fields(fiedex - 1).name)) = 0 Then
        '                    bhdex = bhdex + 1
        '            dimension bhfie[bhdex,2]
        '            bhfie[bhdex,1]=upper(oBReplace.fields(fiedex-1).name)
        '            bhfie[bhdex,2]=oBReplace.fields(fiedex-1).type
        '                End If
        '            Next
        '            oBReplace.Close()
        '            oBReplace = ""
        '            obw = "select * from bwatch where factor_key=-1"
        '            oBWatch = CreateObject("ADODB.Recordset")
        '            oBWatch.ActiveConnection = oConnection
        '            oBWatch.Open(obw, , 1, 3)
        '            For fiedex = 1 To oBWatch.fields.count
        '                If ascan(bhfie, upper(oBWatch.fields(fiedex - 1).name)) = 0 Then
        '                    bhdex = bhdex + 1
        '            dimension bhfie[bhdex,2]
        '            bhfie[bhdex,1]=upper(oBWatch.fields(fiedex-1).name)
        '            bhfie[bhdex,2]=oBWatch.fields(fiedex-1).type
        '                End If
        '            Next
        '            oBWatch.Close()
        '            oBWatch = ""
        '            ohy = "select bprevent.* from bprevent where bprevent_key=-1"
        '            oBPrevent = CreateObject("ADODB.Recordset")
        '            oBPrevent.ActiveConnection = oConnection
        '            oBPrevent.Open(ohy, , 1, 3)
        '            For fiedex = 1 To oBPrevent.fields.count
        '                If ascan(bhfie, upper(oBPrevent.fields(fiedex - 1).name)) = 0 Then
        '                    bhdex = bhdex + 1
        '            dimension bhfie[bhdex,2]
        '            bhfie[bhdex,1]=upper(oBPrevent.fields(fiedex-1).name)
        '            bhfie[bhdex,2]=oBPrevent.fields(fiedex-1).type
        '                End If
        '            Next
        '            oBPrevent.Close()
        '            oBPrevent = ""
        '            obt = "select 'BEHAVIOR' as nameofself, btargets.*, clients.lname,clients.fname,clients.mname,clients.clientno, hypothes.antecedent, hypothes.targbehav, hypothes.bhvpurpose from btargets left outer join clients on "
        '            obt = obt + "btargets.client_key=clients.client_key left outer join hypothes on btargets.hypothes_key=hypothes.hypothes_key where btargets.client_key=" + LTrim(Str(.ClientKey))
        '            oBTargets = CreateObject("ADODB.Recordset")
        '            oBTargets.ActiveConnection = oConnection
        '            oBTargets.Open(obt, , 1, 3)
        '            For fiedex = 1 To oBTargets.fields.count
        '                If ascan(bhfie, upper(oBTargets.fields(fiedex - 1).name)) = 0 Then
        '                    bhdex = bhdex + 1
        '            dimension bhfie[bhdex,2]
        '            bhfie[bhdex,1]=upper(oBTargets.fields(fiedex-1).name)
        '            bhfie[bhdex,2]=oBTargets.fields(fiedex-1).type
        '                End If
        '            Next
        '            thisform.datafileopen()
        '            mgname = .mergedatafiles(mergeindex)
        '            For y = 1 To bhdex
        '          tnam=trim(bhfie[y,1])
        '                If lower(tnam) <> "timestamp_column" Then
        '                    thisform.fieldnamewrite(tnam)
        '                End If
        '            Next
        '            thisform.headerclose()
        '        declare bhdata[bhdex]
        '            firsttarg = "Y"
        '            If Not oBTargets.eof Then
        '                Do While Not oBTargets.eof
        '                    firstinband = firsttarg
        '                    bandno = "1"
        '                    thisform.bhdblank()
        '                    For fiedex = 1 To oBTargets.fields.count
        '                        z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                        bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                    Next
        '                    thisform.bhdwrite()
        '                    obrp = "select * from breplace where breplace_key=" + LTrim(Str(oBTargets.fields("btarget_key").value))
        '                    oBReplace = CreateObject("ADODB.Recordset")
        '                    oBReplace.ActiveConnection = oConnection
        '                    oBReplace.Open(obrp, , 1, 3)
        '                    firstinband = "Y"
        '                    Do While Not oBReplace.eof
        '                        bandno = "2"
        '                        thisform.bhdblank()
        '                        For fiedex = 1 To oBTargets.fields.count
        '                            z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                            bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                        Next
        '                        For fiedex = 1 To oBReplace.fields.count
        '                            z2 = asubscript(bhfie, ascan(bhfie, oBReplace.fields(fiedex - 1).name), 1)
        '                            bhdata([z2] = oBReplace.fields(fiedex - 1).value)
        '                        Next
        '                        thisform.bhdwrite()
        '                        oBReplace.MoveNext()
        '                        enddo()
        '                        oBReplace.Close()
        '                        oBReplace = ""
        '                        obrp = "select * from bprevent where breplace_key=" + LTrim(Str(oBTargets.fields("btarget_key").value))
        '                        oBPrevent = CreateObject("ADODB.Recordset")
        '                        oBPrevent.ActiveConnection = oConnection
        '                        oBPrevent.Open(obrp, , 1, 3)
        '                        firstinband = "Y"
        '                        Do While Not oBPrevent.eof
        '                            bandno = "3"
        '                            thisform.bhdblank()
        '                            For fiedex = 1 To oBTargets.fields.count
        '                                z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                                bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                            Next
        '                            For fiedex = 1 To oBResponse.fields.count
        '                                z2 = asubscript(bhfie, ascan(bhfie, oBResponse.fields(fiedex - 1).name), 1)
        '                                bhdata([z2] = oBResponse.fields(fiedex - 1).value)
        '                            Next
        '                            thisform.bhdwrite()
        '                            oBResponse.MoveNext()
        '                            enddo()
        '                            oBResponse.Close()
        '                            oBResponse = ""
        '                            obrp = "select * from breplace where breplace_key=" + LTrim(Str(oBTargets.fields("btarget_key").value))
        '                            oBReplace = CreateObject("ADODB.Recordset")
        '                            oBReplace.ActiveConnection = oConnection
        '                            oBReplace.Open(obrp, , 1, 3)
        '                            firstinband = "Y"
        '                            Do While Not oBReplace.eof
        '                                bandno = "4"
        '                                thisform.bhdblank()
        '                                For fiedex = 1 To oBTargets.fields.count
        '                                    z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                                    bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                                Next
        '                                For fiedex = 1 To oBReplace.fields.count
        '                                    z2 = asubscript(bhfie, ascan(bhfie, oBReplace.fields(fiedex - 1).name), 1)
        '                                    bhdata([z2] = oBReplace.fields(fiedex - 1).value)
        '                                Next
        '                                thisform.bhdwrite()
        '                                oBReplace.MoveNext()
        '                                enddo()
        '                                oBReplace.Close()
        '                                oBReplace = ""

        '                                obrp = "select * from bwatch where breplace_key=" + LTrim(Str(oBTargets.fields("btarget_key").value))
        '                                oBWatch = CreateObject("ADODB.Recordset")
        '                                oBWatch.ActiveConnection = oConnection
        '                                oBWatch.Open(obrp, , 1, 3)
        '                                firstinband = "Y"
        '                                Do While Not oBWatch.eof
        '                                    bandno = "5"
        '                                    thisform.bhdblank()
        '                                    For fiedex = 1 To oBTargets.fields.count
        '                                        z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                                        bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                                    Next
        '                                    For fiedex = 1 To oBWatch.fields.count
        '                                        z2 = asubscript(bhfie, ascan(bhfie, oBWatch.fields(fiedex - 1).name), 1)
        '                                        bhdata([z2] = oBWatch.fields(fiedex - 1).value)
        '                                    Next
        '                                    thisform.bhdwrite()
        '                                    oBWatch.MoveNext()
        '                                    enddo()
        '                                    oBWatch.Close()
        '                                    oBWatch = ""
        '                                    oBTargets.MoveNext()
        '                                    firsttarg = "N"
        '                                    enddo()
        '                                    oBTargets.MoveFirst()
        '        endif
        '            obrp = "select * from bwatchlib where isdefault<>0"
        '            oBWatchLib = CreateObject("ADODB.Recordset")
        '            oBWatchLib.ActiveConnection = oConnection
        '            oBWatchLib.Open(obrp, , 1, 3)
        '            obil = "select * from bintvlib where isdefault<>0"
        '            oBIntvLib = CreateObject("ADODB.Recordset")
        '            oBIntvLib.ActiveConnection = oConnection
        '            oBIntvLib.Open(obil, , 1, 3)
        '            If Not (oBWatchLib.eof And oBIntvLib.eof) Then
        '                bandno = "6"
        '                thisform.bhdblank()
        '                For fiedex = 1 To oBTargets.fields.count
        '                    z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                    bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                Next
        '                For fiedex = 1 To oBWatchLib.fields.count
        '                    z2 = asubscript(bhfie, ascan(bhfie, oBWatchLib.fields(fiedex - 1).name), 1)
        '                    bhdata([z2] = oBWatchLib.fields(fiedex - 1).value)
        '                Next
        '                thisform.bhdwrite()
        '                oBWatchLib.MoveNext()

        '                firstinband = "Y"
        '                Do While Not oBIntvLib.eof
        '                    bandno = "7"
        '                    thisform.bhdblank()
        '                    For fiedex = 1 To oBTargets.fields.count
        '                        z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                        bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                    Next
        '                    For fiedex = 1 To oBIntvLib.fields.count
        '                        z2 = asubscript(bhfie, ascan(bhfie, oBIntvLib.fields(fiedex - 1).name), 1)
        '                        bhdata([z2] = oBIntvLib.fields(fiedex - 1).value)
        '                    Next
        '                    thisform.bhdwrite()
        '                    oBIntvLib.MoveNext()
        '                    enddo()
        '                    firstinband = "Y"
        '                    Do While Not oBWatchLib.eof
        '                        bandno = "8"
        '                        thisform.bhdblank()
        '                        For fiedex = 1 To oBTargets.fields.count
        '                            z2 = asubscript(bhfie, ascan(bhfie, oBTargets.fields(fiedex - 1).name), 1)
        '                            bhdata([z2] = oBTargets.fields(fiedex - 1).value)
        '                        Next
        '                        For fiedex = 1 To oBWatchLib.fields.count
        '                            z2 = asubscript(bhfie, ascan(bhfie, oBWatchLib.fields(fiedex - 1).name), 1)
        '                            bhdata([z2] = oBWatchLib.fields(fiedex - 1).value)
        '                        Next
        '                        thisform.bhdwrite()
        '                        oBWatchLib.MoveNext()
        '                        enddo()
        '        endif
        '            oBWatchLib.Close()
        '            oBWatchLib = ""
        '            oBIntvLib.Close()
        '            oBIntvLib = ""
        '            oBTargets.Close()
        '            oBTargets = ""
        '            thisform.datafileclose()
        '        Else
        '            getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '        thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '        End If
        '        otherwise()
        '        If adir(wc, addbs(thisform.mergeworkdir) + .mergedatafiles(mergeindex)) = 0 Then
        '        alyas=trim(subs(.mergedatafiles(mergeindex),1,at('.',.mergedatafiles(mergeindex))-1))
        '            oq = "select '" + alyas + "' as nameofself, " + alyas + ".*, clients.lname, clients.fname, clients.mname, clients.clientno from " + alyas + ", clients where " + alyas + ".client_key=" + LTrim(Str(.ClientKey)) + " and clients.client_key="
        '            oq = oq + LTrim(Str(.ClientKey))
        '            .basicmdata(oq, .mergedatafiles(mergeindex))
        '        Else
        '            getfrom = ascan(thisform.mergedatafiles, thisform.mergedatafiles(mergeindex))
        '        thisform.mergereccounts(mergeindex)=thisform.mergereccounts[getfrom]
        '        End If
        '        endcase()
        '        If "" <> thisform.mergequeries(mergeindex) Then
        '            myq = strtran(thisform.mergequeries(mergeindex), "-999", ltrim(str(thisform.clientkey)))
        '            qres = oConnection.Execute(myq)
        '            thisform.mergereccounts((mergeindex) = 0)
        '            If Not qres.eof Then
        '                Do While Not qres.eof
        '                    thisform.mergereccounts(mergeindex) = thisform.mergereccounts(mergeindex) + 1
        '                    qres.MoveNext()
        '                    enddo()
        '                    qres.Close()
        '      endif
        '            qres = ""
        '            release(qres)
        '        End If
        '  next
        '    End With
        'set exact &bax

    End Sub
    '    Public Sub BasicMData()
    '        parameters(oquery, filestub)
    '        oTempData = CreateObject("ADODB.Recordset")
    '        oTempData.ActiveConnection = oConnection
    '        oTempData.Open(oquery, , 1, 3)

    '        thisform.datafileopen()
    '        mgname = filestub
    '        For y = 1 To oTempData.fields.count
    '            tnam = Trim(oTempData.fields(y - 1).name)
    '            If lower(tnam) <> "timestamp_column" Then
    '                thisform.fieldnamewrite(tnam)
    '            End If
    '        Next
    '        thisform.headerclose()
    '*=fwrite(fcs,endfield,1)
    '        Do While Not oTempData.eof
    '            For zm = 0 To oTempData.fields.count - 1
    '                fnm = lower(oTempData.fields(zm).name)
    '                fty = oTempData.fields(zm).type
    '    do case
    '    case fnm="timestamp_column"  or  trim(fnm)="picture"  or  trim(fnm)="voice_note"
    '    case fty=11
    '                    tnam = IIf(oTempData.fields(zm).value, "Yes", "No")
    '    case between(fty,2,6)  or  between(fty,14,21)  or  fty=64  or  fty=131  or  fty=139
    '                    tnam = LTrim(Str(oTempData.fields(zm).value))
    '    case fty=7  or  between(fty,133,135)
    '                    sf = dtoc(ttod(oTempData.fields(zm).value))
    '      if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01}) 
    '                        tnam = "No Date Given"
    '                    Else
    '        tnam=cmon(ctod(sf))+' '+ltrim(str(day(ctod(sf)),2))+', '+str(year(ctod(sf)),4)
    '                    End If
    '                    otherwise()
    '                    tnam = Trim(oTempData.fields(zm).value)
    '                    If isnull(tnam) Then
    '                        tnam = ""
    '                    End If
    '                    If upper(Right(mgname, 4)) = ".DLW" Then
    '        tnam=strtran(tnam,'"',"'")
    '                        tnam = strtran(tnam, Chr(146), "'")
    '                        tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
    '                        tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
    '                        tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
    '        wc=nohibits(@tnam,len(tnam))
    '                    End If
    '                    Do While Right(tnam, 2) = Chr(13) + Chr(10)
    '                        tnam = subs(tnam, 1, Len(tnam) - 2)
    '                        enddo()
    '                        endcase()
    '                        If Not fnm = "timestamp_column" Then
    '                            thisform.datawrite(tnam)
    '                        End If
    '  next
    '            thisform.recordclose()
    '            oTempData.Movenext()
    '            enddo()
    '            thisform.datafileclose()
    '            oTempData.Close()
    '            oTempData = ""
    '            release(oTempData)

    '    End Sub
    Public Sub PonderThis()
        Dim servtext, workrefergoal As String
        Dim da_PrintNote As New OdbcDataAdapter
        Dim ds_PrintNote As New DataSet
        Dim PrintNote_Connection As New OdbcConnection(strconn)
        Dim PrintNote_Cmd As OdbcCommand
        Dim da_ServObj As New OdbcDataAdapter
        Dim ds_ServObj As New DataSet
        Dim ServObj_Cmd As OdbcCommand
        Dim da_Goals As New OdbcDataAdapter
        Dim ds_Goals As New DataSet
        Dim Goals_Cmd As OdbcCommand
        Dim da_ObjHist As New OdbcDataAdapter
        Dim ds_ObjHist As New DataSet
        Dim ObjHist_Cmd As OdbcCommand
        Dim oq, oqw, oord, oquery, reponder As String
        Dim EventLogSelection As Integer
        Try
            PrintNote_Connection.Open()
            PrintNote_Cmd = PrintNote_Connection.CreateCommand
            ServObj_Cmd = PrintNote_Connection.CreateCommand
            Goals_Cmd = PrintNote_Connection.CreateCommand
            ObjHist_Cmd = PrintNote_Connection.CreateCommand
            CloseConnection = True
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for PrintNote table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        workrefergoal = ReferToGoal
        If glcustomBrass Then
            workrefergoal = "Goal"
        End If
        With RevPickerForm
            .Label1.Visible = False
            PointNowPondering = Math.Min(PointNowPondering, PointCount)
            If PointNowPondering > 0 Then
                .Text = "Reviews for " + openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim + ": " + PointsToPonder(PointNowPondering).Col1
                If PonderView = "Event Log" Then
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = EventLogArray(EventLogSelection).Description
                ElseIf PointsToPonder(PointNowPondering).Col3 = "OBJECTIV.DLW" Or _
                (PointsToPonder(PointNowPondering).Col3 = "GOALSUPP.DLW" And _
                PointsToPonder(PointNowPondering).Col5 = ReferToTrain.Trim) Then
                    reponder = ""
                    If PonderView = "Total Task Graph" Then
                        oq = "select clients.fname, clients.mname, clients.lname,  clients.clientno, clients.client_key, objectiv.objno, objectiv.obj_key, objectiv.progtitle, objectiv.taskanal, objectiv.taskanalcount, objectiv.perflevel, objectiv.perflevelcount "
                        oq = oq + "from objectiv left outer join clients on objectiv.client_key = clients.client_key, sysinfo"
                        oq = oq.ToUpper
                        oqw = " where objectiv.totaltask=1 and objectiv.obj_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim
                        oord = " order by clients.lname,clients.fname,clients.mname,clients.client_key"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            PrintNote_Cmd.CommandText = oquery
                            da_PrintNote.SelectCommand = PrintNote_Cmd
                            da_PrintNote.Fill(ds_PrintNote, "PrintNote")
                            .GraphSheet1.Visible = True
                            .TextBox1.Visible = False
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PrintNote")
                            Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                        End Try
                        If ds_PrintNote.Tables(0).Rows.Count > 0 Then 'Not oPrintnote.eof Then
                            'do ttgraphmaker in ttgraph with addbs(sys(2023))+"revimage.bmp"
                            MsgBox("Code ttgraphmaker!", MsgBoxStyle.OkOnly)
                            'ttgraphmaker()
                        Else
                            .Label1.Visible = True
                            reponder = "All Periods Graph"
                        End If
                        '.image1.picture = addbs(sys(2023)) + "revimage.bmp"
                        Try
                            ds_PrintNote.Clear()
                        Catch ex As Exception

                        End Try
                    End If
                    If PonderView = "All Periods Graph" Or PonderView = "Daily Graph" Or reponder = "All Periods Graph" Then
                        oq = "select prognote.notedate, clients.fname, clients.mname, clients.lname,  clients.clientno, clients.bhvintrval, clients.behavobjno, clients.client_key, prognote.objno, objectiv.objno as objobjno, objectiv.obj_key, objectiv.progtitle, "
                        oq = oq + "objectiv.usebaselin, objectiv.usesubtarg, objectiv.basestep, objectiv.subtarstep, prognote.einitial, prognote.mon_ending, prognote.mon_begins, prognote.prog_note, staff.llast, sysinfo.dailygraf, sysinfo.allmonth, sysinfo.notetext, staff.positionn, "
                        oq = oq + "clients.behavtitle, staff.ffirst, staff.middle, staff.staff_key, prognote.prognote_key, objectiv.progsteps, objectiv.progstepscount, objectiv.progmeasur, objectiv.chaintype "
                        oq = oq + "from prognote left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"
                        oq = oq.ToUpper
                        oqw = " where prognote.obj_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim + " and prognote.mon_ending<='" + ReviewForm.mon_ending.ToString + "'"
                        oord = " order by prognote.mon_ending desc, prognote.notedate desc, prognote.revstatus desc"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            PrintNote_Cmd.CommandText = oquery
                            da_PrintNote.SelectCommand = PrintNote_Cmd
                            da_PrintNote.Fill(ds_PrintNote, "PrintNote")
                            .GraphSheet1.Visible = True
                            .TextBox1.Visible = False
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PrintNote")
                            Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                        End Try
                        If ds_PrintNote.Tables(0).Rows.Count > 0 Then 'Not oPrintnote.eof Then
                            'clear(resource(addbs(sys(2023)) + "revimage.bmp"))
                            If PonderView = "Daily Graph" Then
                                Dim z As Integer
                                'For z = 0 To NotesBack
                                '    oPrintnote.MoveNext()
                                'Next
                                'do snapshot in pnote3 with addbs(sys(2023))+"revimage.bmp"
                                snapshot(Path.GetTempPath + "revinage.bmp")
                            Else
                                'do allmons in pnote3 with addbs(sys(2023))+"revimage.bmp"
                                allmons(Path.GetTempPath + "revinage.bmp")
                            End If
                            '.image1.picture = addbs(sys(2023)) + "revimage.bmp"
                        Else
                            .Label1.Visible = True
                        End If
                        ds_PrintNote.Clear()
                    ElseIf PonderView = "Progress Note" Then
                        .GraphSheet1.Visible = False
                        .TextBox1.Visible = True
                        .TextBox1.Text = ""
                        ' 0. prognote.notedate, 
                        ' 1. clients.fname, 
                        ' 2. clients.mname, 
                        ' 3. clients.lname,  
                        ' 4. clients.clientno, 
                        ' 5. clients.bhvintrval, 
                        ' 6. clients.behavobjno, 
                        ' 7. clients.client_key, 
                        ' 8. prognote.objno, 
                        ' 9. objectiv.objno as objobjno, 
                        '10. objectiv.obj_key, 
                        '11. objectiv.progtitle, 
                        '12. objectiv.usebaselin, 
                        '13. objectiv.usesubtarg, 
                        '14. objectiv.basestep, 
                        '15. objectiv.subtarstep, 
                        '16. prognote.einitial, 
                        '17. prognote.mon_ending, 
                        '18. prognote.mon_begins, 
                        '19. prognote.prog_note, 
                        '20. Staff.llast, 
                        '21. sysinfo.dailygraf, 
                        '22. sysinfo.allmonth, 
                        '23. sysinfo.notetext, 
                        '24. Staff.positionn, 
                        '25. clients.behavtitle, 
                        '26. Staff.ffirst, 
                        '27. Staff.middle, 
                        '28. Staff.staff_key, 
                        '29. prognote.prognote_key 


                        oq = "select prognote.notedate, clients.fname, clients.mname, clients.lname,  clients.clientno, clients.bhvintrval, clients.behavobjno, clients.client_key, prognote.objno, objectiv.objno as objobjno, objectiv.obj_key, objectiv.progtitle, "
                        oq = oq + "objectiv.usebaselin, objectiv.usesubtarg, objectiv.basestep, objectiv.subtarstep, prognote.einitial, prognote.mon_ending, prognote.mon_begins, prognote.prog_note, staff.llast, sysinfo.dailygraf, sysinfo.allmonth, sysinfo.notetext, staff.positionn, "
                        oq = oq + "clients.behavtitle, staff.ffirst, staff.middle, staff.staff_key,  "
                        oq = oq + "prognote.prognote_key from prognote left outer join staff on prognote.writer_key = staff.staff_key left outer join clients on prognote.client_key = clients.client_key left outer join objectiv on prognote.obj_key = objectiv.obj_key, sysinfo"
                        oq = oq.ToUpper
                        oqw = " where prognote.obj_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim + " and prognote.mon_ending<='" + ReviewForm.mon_ending.ToString + "'"
                        oord = " order by prognote.mon_ending desc"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            PrintNote_Cmd.CommandText = oquery
                            da_PrintNote.SelectCommand = PrintNote_Cmd
                            da_PrintNote.Fill(ds_PrintNote, "PrintNote")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PrintNote")
                            Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                        End Try
                        'For z = 1 To .NotesBack
                        '    If Not oPrintnote.eof Then
                        '        oPrintnote.MoveNext()
                        '    End If
                        'Next
                        .GraphSheet1.Visible = False
                        .TextBox1.Visible = True
                        If ds_PrintNote.Tables(0).Rows.Count = 0 Then 'oPrintnote.eof Then
                            .TextBox1.Text = "<Progress Note not available - you may need to add one under Documentation - Data Entry and Progress Notes>"
                        Else
                            .TextBox1.Text = ds_PrintNote.Tables(0).Rows(ds_PrintNote.Tables(0).Rows.Count - 1)(19) 'oPrintnote.fields("PROG_NOTE").value
                        End If
                    End If
                ElseIf PointsToPonder(PointNowPondering).Col3 = "SERVOBJ.DLW" Or _
                (PointsToPonder(PointNowPondering).Col3 = "GOALSUPP.DLW" And _
                PointsToPonder(PointNowPondering).Col5 = ReferToServ.Trim) Then
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = ""
                    oq = "select notes, objective, target, completed from servobj"
                    oq = oq.ToUpper
                    oqw = " where servobj.servobj_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim
                    oord = ""
                    oord = oord.ToUpper
                    oquery = oq + oqw + oord
                    Try
                        ServObj_Cmd.CommandText = oquery
                        da_ServObj.SelectCommand = ServObj_Cmd
                        da_ServObj.Fill(ds_ServObj, "ServObj")
                    Catch ex As Exception
                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
                        Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                    End Try
                    If ds_ServObj.Tables(0).Rows.Count > 0 Then
                        servtext = IIf("" = ds_ServObj.Tables(0).Rows(0)(0).trim, ds_ServObj.Tables(0).Rows(0)(1).trim, ds_ServObj.Tables(0).Rows(0)(0).trim)
                        If ds_ServObj.Tables(0).Rows(0)(2) = #1/1/1900# Then 'ttod(oServObj.fields("target").value)={^1900-01-01}
                            'servtext=servtext+"  This "+refertoserv+", due "+cmonth(oServObj.fields("target").value)+' '+ltrim(str(day(oServObj.fields("target").value)))+', '+str(year(oServObj.fields("target").value),4)+", was not accomplished.  "
                            servtext = servtext + "  This " + ReferToServ + ", due " + ds_ServObj.Tables(0).Rows(0)(2).ToString + ", was not accomplished.  "
                        Else
                            'servtext=servtext+"  This "+refertoserv+" was accomplished on "+cmonth(oServObj.fields("completed").value)+' '+ltrim(str(day(oServObj.fields("completed").value)))+', ' +str(year(oServObj.fields("completed").value),4)+".  "
                            servtext = servtext + "  This " + ReferToServ + " was accomplished on " + ds_ServObj.Tables(0).Rows(0)(3).ToString + ".  "
                        End If
                        .TextBox1.Text = servtext
                    Else
                        .TextBox1.Text = ""
                    End If
                ElseIf PointsToPonder(PointNowPondering).Col3 = "GOALS.DLW" Then
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = ""
                    oq = "select goals.persongoal, goals.amplified from goals"
                    oq = oq.ToUpper
                    oqw = " where goals.goal_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim
                    oord = ""
                    oord = oord.ToUpper
                    oquery = oq + oqw + oord
                    Try
                        Goals_Cmd.CommandText = oquery
                        da_Goals.SelectCommand = Goals_Cmd
                        da_Goals.Fill(ds_Goals, "Goals")
                    Catch ex As Exception
                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
                        Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                    End Try
                    If Not ds_Goals.Tables(0).Rows.Count > 0 Then 'oGoals.eof Then
                        .TextBox1.Text = ""
                    Else
                        .TextBox1.Text = ds_Goals.Tables(0).Rows(0)(0) + Chr(13) + Chr(10) + ds_Goals.Tables(0).Rows(0)(1)
                    End If
                ElseIf PointsToPonder(PointNowPondering).Col3 = "GOALSUPP.DLW" And PointsToPonder(PointNowPondering).Col5 = ReferToGoal.Trim Then
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = ""
                    oq = "select goals.persongoal, goals.amplified from goals"
                    oq = oq.ToUpper
                    oqw = " where goals.goal_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim
                    oord = ""
                    oord = oord.ToUpper
                    oquery = oq + oqw + oord
                    Try
                        Goals_Cmd.CommandText = oquery
                        da_Goals.SelectCommand = Goals_Cmd
                        da_Goals.Fill(ds_Goals, "Goals")
                    Catch ex As Exception
                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
                        Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                    End Try
                    If Not ds_Goals.Tables(0).Rows.Count > 0 Then 'oGoals.eof Then
                        .TextBox1.Text = ""
                    Else
                        .TextBox1.Text = ds_Goals.Tables(0).Rows(0)(0) + Chr(13) + Chr(10) + ds_Goals.Tables(0).Rows(0)(1)
                    End If
                ElseIf PointsToPonder(PointNowPondering).Col3 = "OBJHIST.DLW" Then
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = ""
                    oq = "select objectiv.condition, objectiv.objective, objectiv.criterimon, objectiv.criterilas, objectiv.criteriper, objectiv.termdate, termcode.title from objectiv left outer join termcode on objectiv.termcode=termcode.code"
                    oq = oq.ToUpper
                    oqw = " where objectiv.is_current=0 and objectiv.obj_key=" + PointsToPonder(PointNowPondering).Col4.ToString.Trim
                    oord = ""
                    oord = oord.ToUpper
                    oquery = oq + oqw + oord
                    Try
                        ObjHist_Cmd.CommandText = oquery
                        da_ObjHist.SelectCommand = ObjHist_Cmd
                        da_ObjHist.Fill(ds_ObjHist, "ObjHist")
                    Catch ex As Exception
                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "report_o.err created " & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ObjHist")
                        Dim wcs As Boolean = StrToFile(oquery, "report_o.err")
                    End Try
                    If Not ds_ObjHist.Tables(0).Rows.Count > 0 Then 'oObjHist.eof Then
                        .TextBox1.Text = ""
                    Else
                        .TextBox1.Text = ds_ObjHist.Tables(0).Rows(0)(0).trim + " " + ds_ObjHist.Tables(0).Rows(0)(1)
                    End If
                Else
                    .GraphSheet1.Visible = False
                    .TextBox1.Visible = True
                    .TextBox1.Text = PointsToPonder(PointNowPondering).Col3.Trim
                End If
                wdStory = 6
                If wp2use = "Microsoft Word" Then
                    wdApp.selection.HomeKey(wdStory)
                    wdApp.selection.find.Execute(PointsToPonder(PointNowPondering).Col1.Trim)
                Else
                    MsgBox("PPSDotNet does not support Word Perfect at this time", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Word Perfect not Supported")
                    'ddehandle = thisform.wpddehandle
                    'domore=DDEExecute(ddehandle,'PosDocTop()')
                    'err1 = ddelasterror()
                    'domore=DDEExecute(ddehandle,'SearchString(StrgToLookFor: "'+trim(.pointstoponder[.pointnowpondering,1])+'")')
                    'err2 = ddelasterror()
                    'domore=DDEExecute(ddehandle,'SearchNext(SearchMode: Regular!)')
                    'err3 = ddelasterror()
                End If
            End If
        End With 'RevPickerForm
        Try
            PrintNote_Connection.Close()
            CloseConnection = False
        Catch ex As Exception
            MsgBox("Error:  Unable to close connection for PrintNote table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
        End Try

    End Sub
    Public Sub RebuildPoints()
        Dim mergeindex As Integer
        Dim wc() As struFileInfo
        Dim oq, oqw, oord, oquery, mgname, tnam1, otq, osq, rq As String
        Dim Points_Connection As New OdbcConnection(strconn)
        Dim Objectiv_Cmd As OdbcCommand
        Dim da_Objectiv As New OdbcDataAdapter
        Dim ds_Objectiv As New DataSet
        Dim ProgNote_Cmd As OdbcCommand
        Dim da_ProgNote As New OdbcDataAdapter
        Dim ds_ProgNote As New DataSet
        Dim ObjHist_Cmd As OdbcCommand
        Dim da_ObjHist As New OdbcDataAdapter
        Dim ds_ObjHist As New DataSet
        Dim ServObj_Cmd As OdbcCommand
        Dim da_ServObj As New OdbcDataAdapter
        Dim ds_ServObj As New DataSet
        Dim Goals_Cmd As OdbcCommand
        Dim da_Goals As New OdbcDataAdapter
        Dim ds_Goals As New DataSet
        Dim Recommendations_Cmd As OdbcCommand
        Dim da_Recommendations As New OdbcDataAdapter
        Dim ds_Recommendations As New DataSet
        Dim ConnectionIsOpen As Boolean = False
        Dim BarRay() As struBar
        Dim barct As Integer = 0
        If Not ConnectionIsOpen Then
            Try
                Points_Connection.Open()
                ConnectionIsOpen = True
                Objectiv_Cmd = Points_Connection.CreateCommand
                ProgNote_Cmd = Points_Connection.CreateCommand
                ObjHist_Cmd = Points_Connection.CreateCommand
                ServObj_Cmd = Points_Connection.CreateCommand
                Goals_Cmd = Points_Connection.CreateCommand
                Recommendations_Cmd = Points_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection in RebuildPoints routine " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If
        'Declare Integer nohibits in nohibit.dll String, Integer
        With Me
            For mergeindex = 0 To MergeCount
                '??declare wc[1]
                If MergeMethods(mergeindex).ToUpper = "XSL" Then
                    ' generate some XML first
                ElseIf MergeDataFiles(mergeindex) = "CLIENT.DLW" Then
                ElseIf MergeDataFiles(mergeindex) = "OBJECTIV.DLW" Then
                    If wc Is Nothing Then
                        ReDim wc(0)
                    Else
                        ReDim Preserve wc(wc.GetUpperBound(0) + 1)
                    End If
                    'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
                    If Not File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
                        ' 0. nameofself 
                        ' 1. atsked 
                        ' 2. atstep                                                
                        ' 3. author_key  
                        ' 4. basescale1                                            
                        ' 5. basescale2                                            
                        ' 6. basestep                                              
                        ' 7. chaintype 
                        ' 8. client_key  
                        ' 9. completed                                              
                        '10. condition                                                                                            
                        '11. criteria                                                                              
                        '12. criterilas                                            
                        '13. criterimon                                            
                        '14. criteriper 
                        '15. data                                
                        '16. discipline                
                        '17. discussfor                                            
                        '18. domainn                             
                        '19. env_factor 
                        '20. eval_lastn                                            
                        '21. evalday     
                        '22. evalmethod 
                        '23. evalmon     
                        '24. feedbillin 
                        '25. goal                                     
                        '26. goal_key    
                        '27. goaltarget                                             
                        '28. hasprogram 
                        '29. increase 
                        '30. indepyesno 
                        '31. is_current 
                        '32. is_service 
                        '33. lastsessio                                             
                        '34. location                  
                        '35. longgoal                                                                                                                                                                                                                                                         
                        '36. minutes                                               
                        '37. money                                                 
                        '38. nextsess 
                        '39. objective                                                                                                                                                                                                                                                      
                        '40. objno  
                        '41. perflevel                                                                                                                                                                                                                                                        
                        '42. perflevelcount 
                        '43. plan_key 
                        '44. pn_duedate                                             
                        '45. priority 
                        '46. prog0  
                        '47. progdone                                               
                        '48. progmade 
                        '49. progmeasur 
                        '50. progsteps                                                                                                                                                                                                                                                        
                        '51. progstepscount 
                        '52. progtitle                                          
                        '53. reason                                   
                        '54. resp_key    
                        '55. revfirst         
                        '56. revlast          
                        '57. site     
                        '58. startdate                                              
                        '59. startstep                                             
                        '60. status                    
                        '61. strategy                                                                                                                                                                                                                                                         
                        '62. subtarscl1                                            
                        '63. subtarscl2                                            
                        '64. subtarstep                                            
                        '65. target                                                 
                        '66. taskanal                                                                                                                                                                                                                                                         
                        '67. taskanalcount 
                        '68. termcode 
                        '69. termdate                                               
                        '70. totaltask 
                        '71. usebaselin 
                        '72. usesubtarg 
                        '73. timestamp_column   
                        '74. obj_key     
                        '75. strategy2                                                                                                                                                                                                                                                        
                        '76. strategy3                                                                                                                                                                                                                                                        
                        '77. strategy4                                                                                                                                                                                                                                                        
                        '78. strategy5                                                                                                                                                                                                                                                        
                        '79. strategy6                                                                                                                                                                                                                                                        
                        '80. supersededby_key 
                        '81. sequence    
                        '82. lname            
                        '83. fname            
                        '84. mname                
                        '85. clientno     
                        '86. positionn                        
                        '87. trlast           
                        '88. trfirst
                        '89. skedloc 

                        oq = "select '" + ReferToObj + "' as nameofself, objectiv.*, clients.lname, clients.fname, clients.mname, clients.clientno, staff.positionn, (select top 1 staff.llast from schedule left outer join staff on staff.staff_key=schedule.resp_key where "
                        oq = oq + "schedule.obj_key=objectiv.obj_key order by schedule.sched_key) as trlast, (select top 1 staff.ffirst from schedule left outer join staff on staff.staff_key=schedule.resp_key where schedule.obj_key=objectiv.obj_key order by "
                        oq = oq + "schedule.sched_key) as trfirst, (select top 1 schedule.location from schedule order by schedule.sched_key) as skedloc from objectiv left outer join staff on objectiv.resp_key=staff.staff_key left outer join clients on "
                        oq = oq + "clients.client_key=objectiv.client_key"
                        oqw = " where objectiv.client_key=" + ClientKey.ToString.Trim
                        oord = " order by objectiv.objno"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            Objectiv_Cmd.CommandText = oquery
                            da_Objectiv.SelectCommand = Objectiv_Cmd
                            da_Objectiv.Fill(ds_Objectiv, "objectiv")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
                        End Try
                        mgname = MergeDataFiles(mergeindex)
                        If ds_Objectiv.Tables(0).Rows.Count > 0 Then
                            Dim z As Integer
                            For z = 0 To ds_Objectiv.Tables(0).Rows.Count - 1 'Do While Not oObjectiv.eof
                                PointCount = PointCount + 1
                                ReDim Preserve PointsToPonder(PointCount)
                                PointsToPonder(PointCount).Col1 = ReferToObj.Trim + " " + ds_Objectiv.Tables(0).Rows(z)(40).trim + ": " + ds_Objectiv.Tables(0).Rows(z)(52).trim
                                PointsToPonder(PointCount).Col3 = "OBJECTIV.DLW"
                                PointsToPonder(PointCount).Col4 = ds_Objectiv.Tables(0).Rows(z)(74)
                                Dim pq As String
                                pq = "select top 1 prog_note, notedate, mon_begins, mon_ending from prognote,clients where prognote.client_key = " + openclikey.ToString.Trim + " and clients.client_key = " + openclikey.ToString.Trim + " and objno = clients.behavobjno order by mon_ending desc"
                                Try
                                    ProgNote_Cmd.CommandText = oquery
                                    da_ProgNote.SelectCommand = ProgNote_Cmd
                                    da_ProgNote.Fill(ds_ProgNote, "ProgNote")
                                Catch ex As Exception
                                    MsgBox("Error:  Unable to execute " & pq & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ProgNote")
                                End Try
                                If ds_ProgNote.Tables(0).Rows.Count > 0 Then 'Not oPrognote.eof Then
                                    tnam1 = ds_ProgNote.Tables(0).Rows(0)(0) 'oPrognote.fields("prog_note").value
                                    tnam1 = tnam1.Replace(Chr(34), Chr(39)) 'strtran(tnam1,'"',"'")
                                    tnam1 = tnam1.Replace(Chr(13) + Chr(10), Chr(172) + Chr(171))
                                    tnam1 = tnam1.Replace(Chr(13), Chr(13) + Chr(10))
                                    tnam1 = tnam1.Replace(Chr(172) + Chr(171), Chr(13) + Chr(10))
                                    NohiBits(tnam1, tnam1.Length)
                                    PointsToPonder(PointCount).Col2 = tnam1
                                Else
                                    PointsToPonder(PointCount).Col2 = ""
                                End If
                                ds_ProgNote.Clear()
                            Next
                        End If
                        ds_Objectiv.Clear()
                    End If
                ElseIf MergeDataFiles(mergeindex) = "OBJHIST.DLW" Then
                    'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
                    If Not File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
                        ' 0. nameofself 
                        ' 1. atsked 
                        ' 2. atstep                                                
                        ' 3. author_key  
                        ' 4. basescale1                                            
                        ' 5. basescale2                                            
                        ' 6. basestep                                              
                        ' 7. chaintype 
                        ' 8. client_key  
                        ' 9. completed                                              
                        '10. condition                                                                                            
                        '11. criteria                                                                              
                        '12. criterilas                                            
                        '13. criterimon                                            
                        '14. criteriper 
                        '15. data                                
                        '16. discipline                
                        '17. discussfor                                            
                        '18. domainn                             
                        '19. env_factor 
                        '20. eval_lastn                                            
                        '21. evalday     
                        '22. evalmethod 
                        '23. evalmon     
                        '24. feedbillin 
                        '25. goal                                     
                        '26. goal_key    
                        '27. goaltarget                                             
                        '28. hasprogram 
                        '29. increase 
                        '30. indepyesno 
                        '31. is_current 
                        '32. is_service 
                        '33. lastsessio                                             
                        '34. location                  
                        '35. longgoal                                                                                                                                                                                                                                                         
                        '36. minutes                                               
                        '37. money                                                 
                        '38. nextsess 
                        '39. objective                                                                                                                                                                                                                                                      
                        '40. objno  
                        '41. perflevel                                                                                                                                                                                                                                                        
                        '42. perflevelcount 
                        '43. plan_key 
                        '44. pn_duedate                                             
                        '45. priority 
                        '46. prog0  
                        '47. progdone                                               
                        '48. progmade 
                        '49. progmeasur 
                        '50. progsteps                                                                                                                                                                                                                                                        
                        '51. progstepscount 
                        '52. progtitle                                          
                        '53. reason                                   
                        '54. resp_key    
                        '55. revfirst         
                        '56. revlast          
                        '57. site     
                        '58. startdate                                              
                        '59. startstep                                             
                        '60. status                    
                        '61. strategy                                                                                                                                                                                                                                                         
                        '62. subtarscl1                                            
                        '63. subtarscl2                                            
                        '64. subtarstep                                            
                        '65. target                                                 
                        '66. taskanal                                                                                                                                                                                                                                                         
                        '67. taskanalcount 
                        '68. termcode 
                        '69. termdate                                               
                        '70. totaltask 
                        '71. usebaselin 
                        '72. usesubtarg 
                        '73. timestamp_column   
                        '74. obj_key     
                        '75. strategy2                                                                                                                                                                                                                                                        
                        '76. strategy3                                                                                                                                                                                                                                                        
                        '77. strategy4                                                                                                                                                                                                                                                        
                        '78. strategy5                                                                                                                                                                                                                                                        
                        '79. strategy6                                                                                                                                                                                                                                                        
                        '80. supersededby_key 
                        '81. sequence    
                        '82. positionn                        
                        '83. lastname         
                        '84. firstname        
                        '85. middlename           
                        '86. clientno
                        '87. termreason

                        oq = "select 'Past " + ReferToObj + "' as nameofself, objectiv.*, staff.positionn, clients.lname as lastname, clients.fname as firstname, clients.mname as middlename, clients.clientno as clientno, (select top 1 title from termcode where "
                        oq = oq + "termcode.code=objectiv.termcode) as termreason from objectiv left outer join staff on objectiv.resp_key=staff.staff_key left outer join clients on clients.client_key=objectiv.client_key"
                        oqw = " where objectiv.is_current=0 and objectiv.client_key=" + LTrim(Str(.ClientKey))
                        oord = " order by objectiv.objno, objectiv.startdate"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            ObjHist_Cmd.CommandText = oquery
                            da_ObjHist.SelectCommand = ObjHist_Cmd
                            da_ObjHist.Fill(ds_ObjHist, "ObjHist")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
                        End Try
                        mgname = MergeDataFiles(mergeindex)
                        If ds_ObjHist.Tables(0).Rows.Count > 0 Then
                            Dim z As Integer
                            For z = 0 To ds_ObjHist.Tables(0).Rows.Count - 1 'Do While Not oObjHist.eof
                                PointCount = PointCount + 1
                                ReDim Preserve PointsToPonder(PointCount)
                                PointsToPonder(PointCount).Col1 = ds_ObjHist.Tables(0).Rows(z)(0).ToString + " " + ds_ObjHist.Tables(0).Rows(z)(40) + ": " + ds_ObjHist.Tables(0).Rows(z)(52)
                                PointsToPonder(PointCount).Col2 = ds_ObjHist.Tables(0).Rows(z)(87) 'Trim(oObjhist.fields("termreason").value)
                                PointsToPonder(PointCount).Col3 = "OBJHIST.DLW"
                                PointsToPonder(PointCount).Col4 = ds_ObjHist.Tables(0).Rows(z)(74) 'oObjhist.fields("obj_key").value
                            Next
                            ds_ObjHist.Clear()
                        End If
                    End If
                ElseIf MergeDataFiles(mergeindex) = "SERVOBJ.DLW" Then
                    'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
                    If Not File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
                        ' 0. nameofself 
                        ' 1. asmdone_key 
                        ' 2. assess_key 
                        ' 3. assess_val                                                                                                                                                                                               
                        ' 4. assessment_key 
                        ' 5. billminute                                            
                        ' 6. client_key  
                        ' 7. completed                                              
                        ' 8. comptype 
                        ' 9. currihp 
                        '10. cyclehour                                             
                        '11. cycleday 
                        '12. cyclemin                                              
                        '13. cyclemon 
                        '14. daycomp 
                        '15. dischnotes                                                                                                                                                                                                                                                       
                        '16. discipline                
                        '17. executed                                               
                        '18. feedbillin 
                        '19. goal_key    
                        '20. in_ihp 
                        '21. in_review 
                        '22. mon_begins                                             
                        '23. mon_ending                                             
                        '24. mpf_key     
                        '25. notes                                                                                                                                                                                                                                                            
                        '26. objective                                                                                                                                                                                                                                                        
                        '27. objno  
                        '28. plan_key    
                        '29. probno 
                        '30. resp_key    
                        '31. startdate                                              
                        '32. target                                                 
                        '33. title                                              
                        '34. transition 
                        '35. transtargt                                             
                        '36. timestamp_column   
                        '37. servobj_key 
                        '38. stafeval_key 
                        '39. teameval_key 
                        '40. status                    
                        '41. asmtitle                                           
                        '42. asmsubtitle                                        
                        '43. usetimeslips 
                        '44. objsignoff 
                        '45. signature                                                                                                                                                                                                                                                        
                        '46. signoffdate                                            
                        '47. so_state                  
                        '48. enroll_key  
                        '49. voice_note                                                                                                                                                                                                                                                       
                        '50. positionn                        
                        '51. lname            
                        '52. fname            
                        '53. mname
                        '54. clientno  

                        Dim rpl As Integer
                        oq = "select '" + ReferToServ + "' as nameofself, servobj.*, staff.positionn, clients.lname, clients.fname, clients.mname, clients.clientno as clientno from servobj left outer join staff on servobj.resp_key=staff.staff_key left outer "
                        oq = oq + "join clients on clients.client_key=servobj.client_key"
                        oqw = " where servobj.client_key=" + ClientKey.ToString.Trim + " and servobj.plan_key=0 and ( (not (servobj.mon_begins>'" + ReviewForm.mon_ending.ToString + "' or servobj.mon_ending<'" + ReviewForm.mon_begins.ToString + "' or servobj.comptype='E' "
                        oqw = oqw + "or servobj.in_review=0)) or (servobj.mon_begins='1/1/1900' and  not (servobj.startdate>'" + ReviewForm.mon_ending.ToString + "' or ( servobj.completed<'" + ReviewForm.mon_begins.ToString + "' and servobj.completed<>'1/1/1900') "
                        oqw = oqw + "or servobj.comptype='E' or servobj.in_review=0)) )"
                        If "" <> ReviewForm.revprefix Then
                            rpl = ReviewForm.revprefix.length
                            oqw = oqw + " and right(objno," + rpl.ToString.Trim + ")='" + ReviewForm.revprefix + "'"
                        End If
                        oord = " order by servobj.objno, servobj.startdate"
                        oord = oord.ToUpper
                        oquery = oq + oqw + oord
                        Try
                            ServObj_Cmd.CommandText = oquery
                            da_ServObj.SelectCommand = ServObj_Cmd
                            da_ServObj.Fill(ds_ServObj, "ServObj")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
                        End Try
                        mgname = MergeDataFiles(mergeindex)
                        If ds_ServObj.Tables(0).Rows.Count > 0 Then
                            Dim z As Integer
                            For z = 0 To ds_ServObj.Tables(0).Rows.Count - 1 'Do While Not oServObj.eof
                                PointCount = PointCount + 1
                                ReDim Preserve PointsToPonder(PointCount)
                                PointsToPonder(PointCount).Col1 = ds_ServObj.Tables(0).Rows(z)(0).trim + " " + ds_ServObj.Tables(0).Rows(z)(27).Trim + ": " + ds_ServObj.Tables(0).Rows(z)(33).Trim
                                PointsToPonder(PointCount).Col2 = ds_ServObj.Tables(0).Rows(z)(25)
                                PointsToPonder(PointCount).Col3 = "SERVOBJ.DLW"
                                PointsToPonder(PointCount).Col4 = ds_ServObj.Tables(0).Rows(z)(37)
                                MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
                            Next
                        End If
                        ds_ServObj.Clear()
                    End If
                ElseIf MergeDataFiles(mergeindex) = "TEAMMEMB.DLW" Then
                ElseIf MergeDataFiles(mergeindex) = "ENROLL.DLW" Then
                ElseIf MergeDataFiles(mergeindex) = "CONTACTS.DLW" Then
                ElseIf MergeDataFiles(mergeindex) = "GOALS.DLW" Then
                    'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
                    If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
                        oq = "select '" + ReferToGoal + "' as nameofself, goals.*, staff.positionn, clients.lname as lastname, clients.fname as firstname, clients.mname as middlename, clients.clientno as clientno from goals left outer join staff on goals.resp_key=staff.staff_key left "
                        oq = oq + "outer join clients on clients.client_key=goals.client_key where goals.client_key=" + LTrim(Str(.ClientKey))
                        Try
                            Goals_Cmd.CommandText = oquery
                            da_Goals.SelectCommand = Goals_Cmd
                            da_Goals.Fill(ds_Goals, "Goals")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
                        End Try
                        mgname = MergeDataFiles(mergeindex)
                        If ds_Goals.Tables(0).Rows.Count > 0 Then
                            Dim z As Integer
                            For z = 0 To ds_Goals.Tables(0).Rows.Count - 1 'Do While Not oGoals.eof
                                PointCount = PointCount + 1
                                ReDim Preserve PointsToPonder(PointCount)
                                PointsToPonder(PointCount).Col1 = ds_Goals.Tables(0).Rows(z)(0).trim + " " + ds_Goals.Tables(0).Rows(z)(5).Trim + ": " + ds_Goals.Tables(0).Rows(z)(12).Trim
                                PointsToPonder(PointCount).Col2 = ds_Goals.Tables(0).Rows(z)(8).Trim + Chr(13) + Chr(10) + ds_Goals.Tables(0).Rows(z)(1).Trim
                                PointsToPonder(PointCount).Col3 = "GOALS.DLW"
                                PointsToPonder(PointCount).Col4 = ds_Goals.Tables(0).Rows(z)(13)
                                MergeRecCounts(mergeindex) = MergeRecCounts(mergeindex) + 1
                            Next
                        End If
                        ds_Goals.Clear()
                    End If
                ElseIf MergeDataFiles(mergeindex) = "GOALSUPP.DLW" Then ' NO LEGACY REVIEWS ARE KNOW TO USE goalsupp.dlw IN WORD FORMAT
                ElseIf MergeDataFiles(mergeindex) = "GOALSUPP.DLW" Then
                    'if adir(wc,addbs(thisform.mergeworkdir)+.mergedatafiles(mergeindex))=0
                    If File.Exists(MergeWorkDir + MergeDataFiles(mergeindex)) Then
                        oq = "select 'Goal' as rectype,'" + ReferToGoal + "' as nameofself, goals.*, staff.positionn, clients.lname, clients.fname, clients.mname, clients.clientno from goals left outer join staff on goals.resp_key=staff.staff_key left outer "
                        oq = oq + "join clients on clients.client_key=goals.client_key where goals.client_key=" + LTrim(Str(.ClientKey))
                        Try
                            Goals_Cmd.CommandText = oquery
                            da_Goals.SelectCommand = Goals_Cmd
                            da_Goals.Fill(ds_Goals, "Goals")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
                        End Try
                        otq = "select objectiv.* from objectiv where goal_key = -1"
                        Try
                            Objectiv_Cmd.CommandText = otq
                            da_Objectiv.SelectCommand = Objectiv_Cmd
                            da_Objectiv.Fill(ds_Objectiv, "Objectiv")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
                        End Try
                        osq = "select servobj.* from servobj where goal_key = -1"
                        Try
                            ServObj_Cmd.CommandText = osq
                            da_ServObj.SelectCommand = ServObj_Cmd
                            da_ServObj.Fill(ds_ServObj, "ServObj")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
                        End Try
                        mgname = MergeDataFiles(mergeindex)
                        Dim NumGoalFie As Integer = ds_Goals.Tables(0).Columns.Count
                        Dim NumTrainFie As Integer = ds_Objectiv.Tables(0).Columns.Count
                        Dim NumServFie As Integer = ds_ServObj.Tables(0).Columns.Count
                        If ds_Goals.Tables(0).Rows.Count > 0 Then
                            Dim z As Integer
                            For z = 0 To ds_Goals.Tables(0).Rows.Count - 1 'Do While Not oGoals.eof
                                PointCount = PointCount + 1
                                ReDim Preserve PointsToPonder(PointCount)
                                PointsToPonder(PointCount).Col1 = ds_Goals.Tables(0).Rows(z)(0).trim + " " + ds_Goals.Tables(0).Rows(z)(6).trim + ": " + ds_Goals.Tables(0).Rows(z)(13).trim
                                PointsToPonder(PointCount).Col2 = ds_Goals.Tables(0).Rows(z)(9).Trim + Chr(13) + Chr(10) + ds_Goals.Tables(0).Rows(z)(2).Trim
                                PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
                                PointsToPonder(PointCount).Col4 = ds_Goals.Tables(0).Rows(z)(14)
                                rq = "select title, tobj_key, sobj_key, recomend_key from recommendations where goal_key = " + ds_Goals.Tables(0).Rows(z)(14).ToString.Trim
                                Try
                                    Recommendations_Cmd.CommandText = rq
                                    da_Recommendations.SelectCommand = Recommendations_Cmd
                                    da_Recommendations.Fill(ds_Recommendations, "Recommendations")
                                Catch ex As Exception
                                    MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Recommendations")
                                End Try
                                barct = 0
                                Dim tnam As String = ""
                                If ds_Recommendations.Tables(0).Rows.Count > 0 Then
                                    ReDim BarRay(ds_Recommendations.Tables(0).Rows.Count - 1)
                                    Dim za As Integer
                                    For za = 0 To ds_Recommendations.Tables(0).Rows.Count - 1 'Do While Not oRecommendations.eof
                                        tnam = tnam + "  " + ds_Recommendations.Tables(0).Rows(za)(0).Trim + Chr(13) + Chr(10)
                                        BarRay(barct).Title = ds_Recommendations.Tables(0).Rows(za)(0)
                                        BarRay(barct).tObjKey = ds_Recommendations.Tables(0).Rows(za)(1)
                                        BarRay(barct).sObjKey = ds_Recommendations.Tables(0).Rows(za)(2)
                                        BarRay(barct).RecommendKey = ds_Recommendations.Tables(0).Rows(za)(3)
                                        barct = barct + 1
                                    Next
                                End If
                                ds_Recommendations.Clear()
                                Dim zy As Integer
                                For zy = 0 To barct
                                    otq = "select objectiv.* from objectiv,recommendations where recommendations.tobj_key=objectiv.obj_key and recommendations.recomend_key=" + BarRay(zy).RecommendKey.ToString.Trim
                                    Try
                                        Objectiv_Cmd.CommandText = otq
                                        da_Objectiv.SelectCommand = Objectiv_Cmd
                                        da_Objectiv.Fill(ds_Objectiv, "Objectiv")
                                    Catch ex As Exception
                                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
                                    End Try
                                    otq = "select servobj.* from servobj,recommendations where recommendations.sobj_key=servobj.servobj_key and recommendations.recomend_key=" + BarRay(zy).RecommendKey.ToString.Trim
                                    Try
                                        ServObj_Cmd.CommandText = otq
                                        da_ServObj.SelectCommand = ServObj_Cmd
                                        da_ServObj.Fill(ds_ServObj, "ServObj")
                                    Catch ex As Exception
                                        MsgBox("Error:  Unable to execute " & oquery & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
                                    End Try
                                    If BarRay(zy).tObjKey > 0 And ds_Objectiv.Tables(0).Rows.Count > 0 Then 'not  oObjectiv.eof
                                        PointCount = PointCount + 1
                                        ReDim Preserve PointsToPonder(PointCount)
                                        PointsToPonder(PointCount).Col1 = ReferToObj.Trim + " " + ds_Objectiv.Tables(0).Rows(0)(37).Trim + ": " + ds_Objectiv.Tables(0).Rows(0)(45).Trim
                                        PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
                                        PointsToPonder(PointCount).Col4 = ds_Objectiv.Tables(0).Rows(0)(65)
                                    ElseIf BarRay(zy).sObjKey > 0 And ds_ServObj.Tables(0).Rows.Count > 0 Then '  not  oServObj.eof
                                        PointCount = PointCount + 1
                                        ReDim Preserve PointsToPonder(PointCount)
                                        'pointstoponder(pointcount).Col1=trim(oServObj.fields("rectype").value)+' '+trim(oServObj.fields("objno").value)+": "+trim(oServObj.fields("title").value)
                                        PointsToPonder(PointCount).Col1 = ReferToServ + "  " + ds_ServObj.Tables(0).Rows(0)(23).trim + ": " + ds_ServObj.Tables(0).Rows(0)(29).trim
                                        PointsToPonder(PointCount).Col2 = ds_ServObj.Tables(0).Rows(0)(21).Trim
                                        PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
                                        PointsToPonder(PointCount).Col4 = ds_ServObj.Tables(0).Rows(0)(32)
                                    Else
                                        PointCount = PointCount + 1
                                        ReDim Preserve PointsToPonder(PointCount)
                                        PointsToPonder(PointCount).Col1 = BarRay(zy).Title
                                        PointsToPonder(PointCount).Col2 = ""
                                        PointsToPonder(PointCount).Col3 = "GOALSUPP.DLW"
                                        PointsToPonder(PointCount).Col4 = BarRay(zy).RecommendKey
                                    End If
                                    ds_Objectiv.Clear()
                                    ds_ServObj.Clear()
                                Next
                            Next
                        End If
                        ds_Goals.Clear()
                    End If
                ElseIf MergeDataFiles(mergeindex) = "BEHAVIOR.DLW" Then
                Else
                End If
            Next
        End With
        If PointCount > 0 Then
            Dim rptp(PointsToPonder.GetUpperBound(0)) As struPoints 'declare rptp[alen(revpickerform.pointstoponder,1),alen(revpickerform.pointstoponder,2)]
            Dim z As Integer
            For z = 0 To PointsToPonder.GetUpperBound(0)
                rptp(z).Col1 = PointsToPonder(z).Col1
                rptp(z).Col2 = PointsToPonder(z).Col3
                rptp(z).Col3 = PointsToPonder(z).Col3
                rptp(z).Col4 = PointsToPonder(z).Col4
                rptp(z).Col5 = PointsToPonder(z).Col5
            Next
            'acopy(RevPickerForm.pointstoponder, rptp)
            MsgBox("uncomment the following line of code arraytoxml", MsgBoxStyle.OkOnly)
            'ReviewForm.ds_Reviews.Tables(0).Rows(ReviewForm.DataGrid1.CurrentRowIndex)(9) = arraytoxml(rptp)
        End If

    End Sub
    '    Public Sub bhdBlank()
    '        For fiedex = 1 To bhdex
    '  do case
    '  case bhfie[fiedex,2]=11
    '                bhdata([fiedex] = False)
    '  case bhfie[fiedex,2]=7  or  between(bhfie[fiedex,2],133,135)
    '    bhdata[fiedex]={}
    '  case between(bhfie[fiedex,2],2,6)  or  between(bhfie[fiedex,2],14,21)  or  bhfie[fiedex,2]=64  or  bhfie[fiedex,2]=131  or  bhfie[fiedex,2]=139
    '                bhdata([fiedex] = 0)
    '  case bhfie[fiedex,1]="BANDNUMBER"
    '                bhdata([fiedex] = bandno)
    '  case bhfie[fiedex,1]="FIRSTONE"
    '                bhdata([fiedex] = firstinband)
    '                firstinband = "N"
    '                otherwise()
    '                bhdata([fiedex] = "")
    '                endcase()
    'next

    '    End Sub
    '    Public Sub bhdWrite()
    '        For y = 1 To bhdex
    '  mnam=bhfie[y,1]
    '  if isnull(bhdata[y])
    '                bhdata([y] = "")
    '            End If
    '  tnam=bhdata[y]
    '  do case
    '  case vartype(bhdata[y])$"CM"
    '                tnam = Trim(tnam)
    '    tnam=strtran(tnam,'"',"'")
    '                tnam = strtran(tnam, Chr(146), "'")
    '                tnam = strtran(tnam, Chr(13) + Chr(10), Chr(172) + Chr(171))
    '                tnam = strtran(tnam, Chr(13), Chr(13) + Chr(10))
    '                tnam = strtran(tnam, Chr(172) + Chr(171), Chr(13) + Chr(10))
    '    wc=nohibits(@tnam,len(tnam))
    '                Do While Right(tnam, 2) = Chr(13) + Chr(10)
    '                    tnam = subs(tnam, 1, Len(tnam) - 2)
    '                    enddo()
    '  case vartype(bhdata[y])="D"
    '                    sf = dtoc(tnam)
    '    if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
    '                        tnam = "No Date Given"
    '                    Else
    '      tnam=cmon(&mnam)+' '+ltrim(str(day(&mnam),2))+', '+str(year(&mnam),4)
    '                    End If
    '  case vartype(bhdata[y])="T"
    '                    sf = dtoc(ttod(tnam))
    '    if sf=dtoc({  /  /  })  or  sf=dtoc({^1900-01-01})
    '                        tnam = "No Date Given"
    '                    Else
    '      tnam=cmon(&mnam)+' '+ltrim(str(day(&mnam),2))+', '+str(year(&mnam),4)
    '                    End If
    '  case vartype(bhdata[y])="N"
    '                    If tnam = Int(tnam) Then
    '                        tnam = LTrim(Str(tnam, 19))
    '                    Else
    '                        tnam = LTrim(Str(tnam, 19, 2))
    '                    End If
    '  case vartype(bhdata[y])="L"
    '                    tnam = IIf(tnam, "Yes", "No")
    '                    endcase()
    '                    If lower(mnam) <> "timestamp_column" Then
    '                        thisform.datawrite(tnam)
    '                    End If
    'next
    '        thisform.recordclose()
    'thisform.mergereccounts(mergeindex)=thisform.mergereccounts(mergeindex)+1

    '    End Sub
    Public FieldCount As Integer
    Public FieldString As String
    Public DatWriter As Object
    Public wDatWriter As String
    Public FieldArray() As String

    Public Sub DataFileOpen()
        FieldCount = 0
        If wp2use = "WordPerfect" Then
            If DatWriter Is Nothing Then 'VarType(datwriter) <> "O" Then
                DatWriter = CreateObject("WordPerfect.PerfectScript")
                DatWriter.WPActivate()
            End If
            'erase (addbs(thisform.mergeworkdir)+thisform.mergedatafiles(mergeindex))
            Kill(MergeWorkDir + MergeDataFiles(MergeIndex))
            Dim oref As Object = DatWriter
            With oref
                .AppMaximize()
                If MergeIndex > 1 Then
                    '*.FileNew()
                End If
            End With
            oref = ""
            oref.dispose()
        Else
            'datwriter=fcreate(addbs(thisform.mergeworkdir)+thisform.mergedatafiles(mergeindex))
            wDatWriter = MergeWorkDir + MergeDataFiles(MergeIndex)
            Dim wc As Boolean = StrToFile("", wDatWriter)
            'If thisform.datwriter = -1 Then
            If Not wc Then
                MsgBox("Unable to create file " + wDatWriter + " which is needed to create requested document", "\<OK")
                MsgBox("add code to call form cancel", MsgBoxStyle.OkOnly)
                'formcancel.click()
            End If
        End If

    End Sub
    '    Public Sub DataFileClose()
    '        If thisform.wp2use = "WordPerfect" Then
    '            oref = thisform.datwriter
    '            With oref
    '                If Left(upper(Right(thisform.currentfile, 10)), 6) <> "CLIENT" Then
    '                    dt = "ZZZZZZZZZZZZ"
    '                    For zzz = 1 To thisform.fieldcount
    '                        .type(dt)
    '                        wpret = .MergeCode(10) ' EndField
    '                    Next
    '                    .type(dt)
    '                    wpret = .MergeCode(13) ' EndRecord
    '                End If
    '                .FileSave(addbs(thisform.mergeworkdir) + thisform.currentfile, 4, 1)
    '                .CloseNoSave(0)
    '                .Quit()
    '                .ExitWordPerfect()
    '                .Quit()
    '                .ExitWordPerfect()
    '                .Quit()
    '                .ExitWordPerfect()
    '                thisform.datwriter = ""
    '                End With
    '                oref = ""
    '                release(oref)
    'else
    '  =fclose(thisform.datwriter)
    'endif

    '    End Sub
    '    Public Sub DataWrite()
    '        parameters(dt)
    '        Do While Right(Trim(dt), 2) = Chr(13) + Chr(10)
    '            dt = Trim(dt)
    '            dt = subs(dt, 1, Len(dt) - 2)
    '            enddo()
    '            If thisform.wp2use = "WordPerfect" Then
    '                oref = thisform.datwriter
    '                With oref
    '                    workstr = dt
    '    do while '-'$workstr
    '      sayme=substr(workstr,1,at('-',workstr)-1)
    '                        .type(sayme)
    '                        .MinusSign()
    '      workstr=substr(workstr,at('-',workstr)+1)
    '                        enddo()
    '                        .type(workstr)
    '                        wpret = .MergeCode(10) ' EndField
    '                        End With
    '                        oref = ""
    '                        release(oref)
    'else
    '  =fwrite(thisform.datwriter,'"',1)
    '  =fwrite(thisform.datwriter,dt,len(dt))
    '  =fwrite(thisform.datwriter,'"',1)
    '  =fwrite(thisform.datwriter,endfield,efielen)
    'endif

    '    End Sub
    '    Public Sub HeaderClose()
    '        If thisform.wp2use = "WordPerfect" Then
    '            oref = thisform.datwriter
    '  declare Sleep in win32api long
    '            Sleep(1000)
    '            With oref
    '                wpret = .MergeCode(78, thisform.fieldstring + "UNUSED")
    '                End With
    '                oref = ""
    '                release(oref)
    '                thisform.fieldstring = ""
    '                thisform.fieldnowon = 0
    'else
    '  =fseek(thisform.datwriter,-efielen,1)
    '  =fwrite(thisform.datwriter,endrec,ereclen)
    'endif

    '    End Sub
    Public Sub FieldNameWrite(ByVal fn As String)
        FieldCount = FieldCount + 1
        If wp2use = "WordPerfect" Then
            If fn.Length > 10 Then
                fn = fn.Substring(0, 10) 'substr(fn, 1, 10)
            End If
            FieldString = FieldString + fn + ";"
            If FieldArray Is Nothing Then
                ReDim FieldArray(0)
            Else
                ReDim Preserve FieldArray(FieldCount)
            End If
            FieldArray(FieldCount) = fn
        Else
            '=fwrite(thisform.datwriter,fn,len(fn))
            '=fwrite(thisform.datwriter,endfield,1)
            StrToFile(fn, wDatWriter, eIOtype.Append, eWline.Wrt)
            StrToFile(EndField, wDatWriter, eIOtype.Append, eWline.Wrt)
        End If

    End Sub
    '    Public Sub RecordClose()
    '        If thisform.wp2use = "WordPerfect" Then
    '            oref = thisform.datwriter
    '            With oref
    '                wpret = .MergeCode(13) ' EndRecord
    '                End With
    '                oref = ""
    '                release(oref)
    '                thisform.fieldnowon = 0
    'else
    '  =fseek(thisform.datwriter,-efielen,1)
    '  =fwrite(thisform.datwriter,endrec,ereclen)
    'endif

    '    End Sub
    '    Public Sub StartWP()
    '        declare long WinExec in Win32API String
    'wret=Winexec('"'+wordperfectexe+'"')
    'do case
    'case wp2use="WPWIN12"
    '            wc = ddesetoption("TIMEOUT", 1000)
    '            retry = 20
    '            Do While retry > 0
    '                thisform.wpddehandle = ddeinitiate("WPWin12_Macros", "Commands")
    '                If thisform.wpddehandle <> -1 Then
    '      exit
    '                End If
    '                wc = pauser(4)
    '                retry = retry - 1
    '    set message to "DDE Initiate attempt "+ltrim(str(21-retry))+" of 20"
    '                enddo()
    '                wc = ddesetoption("TIMEOUT", 120000)
    'case wp2use="WPWIN11"
    '                wc = pauser(5)
    '                wc = ddesetoption("TIMEOUT", 1000)
    '                retry = 30
    '                Do While retry > 0
    '                    thisform.wpddehandle = ddeinitiate("WPWin11_Macros", "Commands")
    '                    If thisform.wpddehandle <> -1 Then
    '      exit
    '                    End If
    '                    wc = pauser(5)
    '                    retry = retry - 1
    '    set message to "DDE Initiate attempt "+ltrim(str(21-retry))+" of 20"
    '                    enddo()
    '                    wc = ddesetoption("TIMEOUT", 120000)
    'case wp2use="WPWIN10"
    '                    wc = ddesetoption("TIMEOUT", 1000)
    '                    retry = 20
    '                    Do While retry > 0
    '                        thisform.wpddehandle = ddeinitiate("WPWin10_Macros", "Commands")
    '                        If thisform.wpddehandle <> -1 Then
    '      exit
    '                        End If
    '                        wc = pauser(4)
    '                        retry = retry - 1
    '    set message to "DDE Initiate attempt "+ltrim(str(21-retry))+" of 20"
    '                        enddo()
    '                        wc = ddesetoption("TIMEOUT", 120000)
    'case wp2use="WPWIN9"  or  wp2use="WINWORD"
    '                        wc = ddesetoption("TIMEOUT", 1000)
    '                        retry = 40
    '                        Do While retry > 0
    '                            thisform.wpddehandle = ddeinitiate("WPWin9_Macros", "Commands")
    '                            If thisform.wpddehandle <> -1 Then
    '      exit
    '                            End If
    '                            wc = pauser(4)
    '                            retry = retry - 1
    '                            enddo()
    '                            wc = ddesetoption("TIMEOUT", 120000)
    'case wp2use="WPWIN8"
    '                            wc = ddesetoption("TIMEOUT", 1000)
    '                            retry = 40
    '                            Do While retry > 0
    '                                thisform.wpddehandle = ddeinitiate("WPWin8_Macros", "Commands")
    '                                If thisform.wpddehandle <> -1 Then
    '      exit
    '                                End If
    '                                wc = pauser(4)
    '                                retry = retry - 1
    '                                enddo()
    '                                wc = ddesetoption("TIMEOUT", 120000)
    'case wp2use="WPWIN7"
    '                                retry = 8
    '                                Do While retry > 0
    '                                    thisform.wpddehandle = ddeinitiate("WPWin7_Macros", "Commands")
    '                                    If thisform.wpddehandle <> -1 Then
    '      exit
    '                                    End If
    '                                    wc = pauser(1)
    '                                    retry = retry - 1
    '                                    enddo()
    'case wp2use="WPWIN"
    '                                    retry = 8
    '                                    Do While retry > 0
    '                                        thisform.wpddehandle = ddeinitiate("WPWin60_Macros", "Commands")
    '                                        If thisform.wpddehandle <> -1 Then
    '      exit
    '                                        End If
    '                                        wc = pauser(1)
    '                                        retry = retry - 1
    '                                        enddo()
    '                                        endcase()
    '                                        Erase (tempname)
    '                                        thisform.fieldcount = 0

    '    End Sub

    Friend Sub ActionOnGraphSheet1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

    End Sub 'ActionOnGraphSheet1_Load

End Class
