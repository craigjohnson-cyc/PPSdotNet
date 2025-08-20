Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Module AssessmentsReport
    Public da_Assessment As New OdbcDataAdapter
    Public ds_Assessment As New DataSet
    Private Assessment_Connection As New OdbcConnection(strconn)
    Private Assessment_Cmd As OdbcCommand
    Public da_SysInfo As New OdbcDataAdapter
    Public ds_SysInfo As New DataSet
    Private SysInfo_Cmd As OdbcCommand
    Public da_AssessSection As New OdbcDataAdapter
    Public ds_AssessSection As New DataSet
    Private AssessSection_Cmd As OdbcCommand
    Public da_AssessQues As New OdbcDataAdapter
    Public ds_AssessQues As New DataSet
    Private AssessQues_Cmd As OdbcCommand
    Public da_Hist As New OdbcDataAdapter
    Public ds_Hist As New DataSet
    Private Hist_Cmd As OdbcCommand
    Public da_Answer As New OdbcDataAdapter
    Public ds_Answer As New DataSet
    Private Answer_Cmd As OdbcCommand
    Public da_AsPosAnswr As New OdbcDataAdapter
    Public ds_AsPosAnswr As New DataSet
    Private AsPosAnswr_Cmd As OdbcCommand
    Public oWord As Object
    Public oWP As Object
    Public Structure struHist
        Public HistDate As Date
        Public HistKey As Integer
    End Structure
    Public HistRay() As struHist
    Public zrowz As Integer
    Public HistCount As Integer

    Public Sub PrintAssess(ByRef wc As String)
        If wp2use = "WINWORD" Then
            PrinSesMSW(wc)
        Else
            PrinSesWP(wc)
        End If
    End Sub

    Public Sub PrinSesWP(ByRef WhereClause As String)
        Dim mStrenNum, mNeedNum As Integer
        Dim retry As Integer = 0
        Dim GotWord As Boolean = False
        Dim subswid, workcol As Integer
        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try

        Dim LibAssess As Boolean = True
        Try
            Assessment_Connection.Open()
            Assessment_Cmd = Assessment_Connection.CreateCommand
            SysInfo_Cmd = Assessment_Connection.CreateCommand
            AssessSection_Cmd = Assessment_Connection.CreateCommand
            AssessQues_Cmd = Assessment_Connection.CreateCommand
            Hist_Cmd = Assessment_Connection.CreateCommand
            Answer_Cmd = Assessment_Connection.CreateCommand
            AsPosAnswr_Cmd = Assessment_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try

        Try
            SysInfo_Cmd.CommandText = "select strennum, weaknum from sysinfo"
            da_SysInfo.SelectCommand = SysInfo_Cmd
            da_SysInfo.Fill(ds_SysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + SysInfo_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ds_SysInfo.Tables(0).Rows.Count >= 0 Then
            mStrenNum = ds_SysInfo.Tables(0).Rows(0)(0)
            mNeedNum = ds_SysInfo.Tables(0).Rows(0)(1)
        Else
            mStrenNum = 0
            mNeedNum = 0
        End If
        ds_SysInfo.Dispose()
        da_SysInfo.Dispose()

        Dim oq, oqw, oord, oquery As String
        If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
            oq = "SELECT TITLE, EVAL_STREN, EVAL_NEED, EVALUATE, ASSESSMENT_KEY FROM ASSESSMENTS"
            oqw = ""
            oord = " ORDER BY ASSESSMENTS.TITLE"
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord
        Else
            If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "data sheet" Then
                oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
                oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments."
                oq = oq + "assessment_key order by completed desc) as servobjassessment_key from clients,assessments "
                oq = oq.ToUpper
                oqw = " where (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) is not null"
                oord = " order by clients.lname,clients.fname,assessments.title"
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
            Else
                oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
                oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj."
                oq = oq + "assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as servobjassessment_key from clients,assessments "
                oq = oq.ToUpper
                oqw = " where (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) is not null"
                oord = " order by clients.lname,clients.fname,assessments.title"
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
        End If


        Try
            Assessment_Cmd.CommandText = oquery
            da_Assessment.SelectCommand = Assessment_Cmd
            da_Assessment.Fill(ds_Assessment, "Assessment")
        Catch ex As Exception
            MsgBox("Error executing:  " + Assessment_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ds_Assessment.Tables(0).Rows.Count >= 0 Then 'Not oAssessment.eof Then
            If GotWord Then
                oWP.AppMaximize()
                Dim inchesfactor As Integer = 1200
                Dim fontfactor As Integer = 16.66
                With oWP
                    .Font("Arial")
                    .FontSize = (14 * fontfactor)
                    .MarginTop(0.75 * inchesfactor)
                    .MarginBottom(0.75 * inchesfactor)
                    .MarginLeft(0.33 * inchesfactor)
                    .MarginRight(0.33 * inchesfactor)

                    .Justification(2)
                    .Type(ds_FaceSheet.Tables("sysinfo").Rows(0)(0).Trim)
                    .HardReturn()
                    'DDEExecute(wpddehandle,'MarginTop (MarginWidth: 0.75")')
                    'DDEExecute(wpddehandle,'MarginBottom (MarginWidth: 0.75")')
                    'DDEExecute(wpddehandle,'MarginLeft (MarginWidth: 0.33")')
                    'DDEExecute(wpddehandle,'MarginRight (MarginWidth: 0.33")')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')

                    Dim tabletally As Integer = 0
                    Dim currpageheight As Integer = 0
                    Dim mCaption As String
                    Dim AssessKtr As Integer
                    For AssessKtr = 0 To ds_Assessment.Tables(0).Rows.Count - 1 'Do While Not oAssessment.eof
                        If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                            mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                        Else
                            mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " - " + ds_Assessment.Tables(0).Rows(AssessKtr)(2).Trim + (" " + ds_Assessment.Tables(0).Rows(AssessKtr)(2)).Trim + " " + ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                        End If
                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                        'DDEExecute(wpddehandle,'Type (Text: "'+mcaption+'")')
                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                        'DDEExecute(wpddehandle,'Justification (Justification: Center!)')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        'DDEExecute(wpddehandle,'Justification (Justification: Left!)')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        .FontSize = (14 * fontfactor)
                        .Type(mcaption)
                        .FontSize = (8 * fontfactor)
                        .Justification(2)
                        .HardReturn()
                        .Justification(1)
                        .HardReturn()

                        Try
                            AssessSection_Cmd.CommandText = "select section_key, sectioname, notes, eval_stren, eval_need, evaluate from assess_section where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " order by sequence"
                            da_AssessSection.SelectCommand = AssessSection_Cmd
                            da_AssessSection.Fill(ds_AssessSection, "AssessSection")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + AssessSection_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_AssessSection.Tables(0).Rows.Count > 0 Then 'Not oAssessSection.eof Then
                            Dim AssessSectionKtr As Integer
                            For AssessSectionKtr = 0 To ds_AssessSection.Tables(0).Rows.Count - 1 'Do While Not oAssessSection.eof
                                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.20")')
                                'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessSection.fields("sectioname").value)+'")')
                                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                                'DDEExecute(wpddehandle,'HardReturn ()')
                                'DDEExecute(wpddehandle,'HardReturn ()')
                                .FontSize = (10 * fontfactor)
                                .Type(ds_AssessSection.Tables(0).Rows(AssessSectionKtr)(1).Trim)
                                .FontSize = (8 * fontfactor)
                                .HardReturn()
                                .HardReturn()

                                Try
                                    AssessQues_Cmd.CommandText = "select quest_text, quest_type, quest_key, eval_stren, eval_need, evaluate, section_key from assessques where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectionKtr)(0).ToString.Trim + " order by sequence"
                                    da_AssessQues.SelectCommand = AssessQues_Cmd
                                    da_AssessQues.Fill(ds_AssessQues, "AssessQues")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + AssessQues_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                If ReportForm.progbox.SelectedIndex = 1 And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                                    Try
                                        Hist_Cmd.CommandText = "select top 5 asmdone_key from servobj where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " and client_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(3).ToString.Trim + " and completed<>'01/01/1900' order by completed desc"
                                        da_Hist.SelectCommand = Hist_Cmd
                                        da_Hist.Fill(ds_Hist, "Hist")
                                    Catch ex As Exception
                                        MsgBox("Error executing:  " + Hist_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                    End Try
                                    HistCount = 0
                                    HistCount = ds_Hist.Tables(0).Rows.Count
                                    'Do While Not oHist.eof
                                    '    HistCount = HistCount + 1
                                    'next
                                    'If HistCount > 0 Then
                                    '    oHist.MoveLast()
                                    'End If
                                End If
                                Dim AssessQuesKtr As Integer
                                For AssessQuesKtr = 0 To ds_AssessQues.Tables(0).Rows.Count - 1 'Do While Not oAssessQues.eof
                                    If ReportForm.progbox.SelectedIndex = 1 And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                                        '*print final results
                                        'If oAssessQues.fields("quest_type").value = "Multiple Choice" Then
                                        If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                            'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                            .FontSize = (10 * fontfactor)
                                            If currpageheight > 8 Then
                                                'DDEExecute(wpddehandle,'HardPageBreak ()')
                                                .HardPageBreak()
                                            End If
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(histcount+1))+'; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                            .TableDragToCreate(0)
                                            .TableCreate(HistCount + 1, 1)
                                            .TablePosition(3)
                                            .TableSelectOn(5)
                                            .TableRowMarginTop(0.025 * inchesfactor)
                                            .TableRowMarginBottom(0.025 * inchesfactor)
                                            If HistCount > 0 Then
                                                'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                .PosTableTopCellNext()
                                            End If
                                            subswid = 4.5 / HistCount
                                            Dim z As Integer
                                            For z = 1 To HistCount
                                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                                .TableColumnWidth(subswid)
                                                If z < HistCount Then
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext()
                                                End If
                                            Next
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            workcol = 2
                                            ds_Answer.Clear()
                                            If HistCount > 0 Then
                                                'oHist.MoveLast()
                                                Dim HistKtr As Integer = ds_Hist.Tables(0).Rows.Count - 1
                                                Do While Not HistKtr < 0 'oHist.bof
                                                    Try
                                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                        da_Answer.SelectCommand = Answer_Cmd
                                                        da_Answer.Fill(ds_Answer, "Answer")
                                                    Catch ex As Exception
                                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                    End Try
                                                    If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                        'DDEExecute(wpddehandle,'Type (Text: "'+' '+trim(oAnswer.fields("text_answer").value)+'")')
                                                        .Type(ds_Answer.Tables(0).Rows(0)(0).Trim)
                                                    End If
                                                    ds_Answer.Clear() 'oAnswer.Close()
                                                    HistKtr = HistKtr - 1 'oHist.MovePrevious()
                                                    workcol = workcol + 1
                                                Loop
                                            End If
                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                            'ElseIf oAssessQues.fields("quest_type").value = "Narrative" Or oAssessQues.fields("quest_type").value = "Text Answer" Then
                                        ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                        Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .HardReturn() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            .HardReturn()
                                            ds_Answer.Clear()
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(9).ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                'DDEExecute(wpddehandle,'Type (Text: "'+' '+trim(oAnswer.fields("text_answer").value)+'")')
                                                .Type(ds_Answer.Tables(0).Rows(0)(0).Trim)
                                            End If
                                            ds_Answer.Clear()
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .HardReturn() ')
                                            'ElseIf oAssessQues.fields("quest_type").value = "Numeric" Then
                                        ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then
                                            'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                            .FontSize = (10 * fontfactor)
                                            If currpageheight > 8 Then
                                                'DDEExecute(wpddehandle,'HardPageBreak ()')
                                                .HardPageBreak() ')
                                            End If
                                            tabletally = tabletally + 1


                                            'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(histcount+1))+'; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                            .TableCreate(HistCount + 1, 1)
                                            .TablePosition(3)
                                            '?? DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            .TableColumnWidth(3 * inchesfactor)
                                            .PosTableTopCellNext()
                                            subswid = 4.5 / HistCount
                                            Dim z As Integer
                                            For z = 1 To HistCount
                                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                                .TableColumnWidth(subswid * inchesfactor)
                                                If z < HistCount Then
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext() ')
                                                End If
                                            Next
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            workcol = 2
                                            If HistCount > 0 Then
                                                Dim HistKtr As Integer = ds_Hist.Tables(0).Rows.Count - 1 'oHist.MoveLast()
                                                ds_Answer.Clear()
                                                Do While Not HistKtr < 0 'oHist.bof
                                                    Try
                                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                        da_Answer.SelectCommand = Answer_Cmd
                                                        da_Answer.Fill(ds_Answer, "Answer")
                                                    Catch ex As Exception
                                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                    End Try
                                                    If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                        'DDEExecute(wpddehandle,'Type (Text: "'+' '+trans(oAnswer.fields("numeric_answer").value)+'")')
                                                        .Type(ds_Answer.Tables(0).Rows(0)(1).ToString.Trim)
                                                    End If
                                                    ds_Answer.Clear()
                                                    HistKtr = HistKtr - 1 'oHist.MovePrevious()
                                                    workcol = workcol + 1
                                                Loop
                                            End If
                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                        End If
                                    Else
                                        'If oAssessQues.fields("quest_type").value = "Multiple Choice" Then
                                        If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                            Try
                                                AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " order by sequence"
                                                da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                                da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswr")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            If ds_AsPosAnswr.Tables(0).Rows.Count = 0 Then 'If oAsPosAnswr.eof Then
                                                ds_AsPosAnswr.Clear() 'oAsPosAnswr.Close()
                                                Try
                                                    AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectionKtr)(0).ToString.Trim + " order by sequence"
                                                    da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                                    da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswr")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                                If ds_AsPosAnswr.Tables(0).Rows.Count = 0 Then 'If oAsPosAnswr.eof Then
                                                    ds_AsPosAnswr.Clear() 'oAsPosAnswr.Close()
                                                    Try
                                                        AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " order by sequence"
                                                        da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                                        da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswr")
                                                    Catch ex As Exception
                                                        MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                    End Try
                                                End If
                                            End If
                                            Dim anscount As Integer = ds_AsPosAnswr.Tables(0).Rows.Count
                                            'Do While Not oAsPosAnswr.eof
                                            'anscount = anscount + 1
                                            'oAsPosAnswr.MoveNext()
                                            'enddo()

                                            'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                            .FontSize(10 * fontfactor)
                                            If currpageheight > 8 Then
                                                'DDEExecute(wpddehandle,'HardPageBreak ()')
                                                .HardPageBreak() ')
                                            End If
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(anscount+1))+'; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                            .TableCreate(anscount + 1, 1)
                                            .TablePosition(2)
                                            '?? .TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            .TableColumnWidth(3 * inchesfactor)
                                            .PosTableTopCellNext()
                                            subswid = 4.5 / anscount
                                            Dim z As Integer
                                            For z = 1 To anscount
                                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                                .TableColumnWidth(subswid * inchesfactor)
                                                If z < anscount Then
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext() ')
                                                End If
                                            Next
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            workcol = 2
                                            If anscount > 0 Then
                                                Dim AsPosAnswrKtr As Integer
                                                For AsPosAnswrKtr = 0 To ds_AsPosAnswr.Tables(0).Rows.Count - 1
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                                                    'DDEExecute(wpddehandle,'TypeChar(5;24)')
                                                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                                    'DDEExecute(wpddehandle,'Type (Text: "'+' '+trim(oAsPosAnswr.fields("answertext").value)+'")')
                                                    .PosTableTopCellNext() ')
                                                    .FontSize(14 * fontfactor)
                                                    .TypeChar(5, 24) ')
                                                    .FontSize(10 * fontfactor)
                                                    .Type(ds_AsPosAnswr.Tables(0).Rows(AsPosAnswrKtr)(0))
                                                    workcol = workcol + 1
                                                Next
                                            End If
                                            '  DDEExecute(wpddehandle,'PosLineEnd ()')
                                            '  DDEExecute(wpddehandle,'PosCharNext ()')
                                            '  DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                            'case oAssessQues.fields("quest_type").value="Narrative"  or  oAssessQues.fields("quest_type").value="Text Answer"
                                        ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                        Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: 1; Rows: 6)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignFull!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle11!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'PosTableEnd ()')
                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .HardReturn() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            .HardReturn() ')
                                            .TableCreate(1, 6) ')
                                            .TablePosition(2)
                                            '??? DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle11!; ResetAttributes: No!; ShowIn60: No!)')
                                            .PosTableEnd() ')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                            'case oAssessQues.fields("quest_type").value="Numeric"
                                        ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then

                                            'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                            .FontSize(10 * fontfactor)
                                            If currpageheight > 8 Then
                                                'DDEExecute(wpddehandle,'HardPageBreak ()')
                                                .HardPageBreak() ')
                                            End If
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: 2; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignFull!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 5.50")')
                                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                            .TableCreate(2, ) ')
                                            .TablePosition(2)
                                            '??? TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            .TableColumnWidth(5.5 * inchesfactor)
                                            .PosTableTopCellNext() ')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            .PosTableTopCellNext() ')

                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')

                                        End If
                                    End If
                                Next
                                If ReportForm.progbox.SelectedIndex = 1 And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                                    ds_Hist.Clear()
                                End If
                                ds_AssessQues.Clear()
                            Next
                        End If
                        ds_AssessSection.Clear()
                        If AssessKtr < ds_Assessment.Tables(0).Rows.Count - 1 Then 'Not oAssessment.eof Then
                            'DDEExecute(wpddehandle,'HardPageBreak ()')
                            .HardPageBreak() ')
                        End If
                    Next
                    ds_Assessment.Clear()
                    'do form wordup
                    '*okdialog=timedmessage("Choose OK when done with Word")
                    'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                    'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                    'maxed=ddeexecute(wpddehandle,'ExitWordPerfect ()')
                    'maxed=ddeexecute(wpddehandle,'Quit ()')
                    'maxed=ddeexecute(wpddehandle,'Quit ()')
                    'maxed=ddeexecute(wpddehandle,'Quit ()')
                End With
            Else
                MsgBox("No assessments found to print", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End If
            Try
                Assessment_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub 'PrintSesWP
    Public Sub PrinSesMSW(ByRef WhereClause As String)
        Dim mStrenNum, mNeedNum As Integer
        Dim LibAssess As Boolean = True
        Try
            Assessment_Connection.Open()
            Assessment_Cmd = Assessment_Connection.CreateCommand
            SysInfo_Cmd = Assessment_Connection.CreateCommand
            AssessSection_Cmd = Assessment_Connection.CreateCommand
            AssessQues_Cmd = Assessment_Connection.CreateCommand
            Hist_Cmd = Assessment_Connection.CreateCommand
            Answer_Cmd = Assessment_Connection.CreateCommand
            AsPosAnswr_Cmd = Assessment_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim sq As String = "select strennum, weaknum from sysinfo"

        Try
            SysInfo_Cmd.CommandText = sq
            da_SysInfo.SelectCommand = SysInfo_Cmd
            da_SysInfo.Fill(ds_SysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + sq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ds_SysInfo.Tables(0).Rows.Count >= 0 Then
            mStrenNum = ds_SysInfo.Tables(0).Rows(0)(0)
            mNeedNum = ds_SysInfo.Tables(0).Rows(0)(1)
        Else
            mStrenNum = 0
            mNeedNum = 0
        End If
        ds_SysInfo.Dispose()
        da_SysInfo.Dispose()

        Dim oq, oqw, oord, oquery As String
        'If lower(ReportForm.clibox.list(ReportForm.clibox.listindex)) = "assessment library" Then
        If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
            '0. TITLE, 
            '1. EVAL_STREN, 
            '2. EVAL_NEED, 
            '3. EVALUATE, 
            '4. ASSESSMENT_KEY 
            oq = "SELECT TITLE, EVAL_STREN, EVAL_NEED, EVALUATE, ASSESSMENT_KEY FROM ASSESSMENTS"
            oqw = ""
            oord = " ORDER BY ASSESSMENTS.TITLE"
            If "" = oqw Then
                oqw = WhereClause.ToUpper
            Else
                If "" = WhereClause Then
                Else
                    oqw = oqw + WhereClause.Replace(" WHERE ", " AND ")
                End If
            End If
            oquery = oq + oqw + oord
        Else
            'If lower(ReportForm.progbox.list(ReportForm.progbox.listindex)) = "data sheet" Then
            If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "data sheet" Then
                oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
                oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments."
                oq = oq + "assessment_key order by completed desc) as servobjassessment_key from clients,assessments "
                oq = oq.ToUpper
                oqw = " where (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) is not null"
                oord = " order by clients.lname,clients.fname,assessments.title"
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
            Else
                oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
                oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj."
                oq = oq + "assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as servobjassessment_key from clients,assessments "
                oq = oq.ToUpper
                oqw = " where (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key order by completed desc) is not null"
                oord = " order by clients.lname,clients.fname,assessments.title"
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
        End If

        Try
            Assessment_Cmd.CommandText = oquery
            da_Assessment.SelectCommand = Assessment_Cmd
            da_Assessment.Fill(ds_Assessment, "Assessments")
        Catch ex As Exception
            MsgBox("Error executing:  " + oquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try

        ' 0. lname            
        ' 1. fname            
        ' 2. mname                
        ' 3. client_key  
        ' 4. title                                                                  
        ' 5. eval_stren 
        ' 6. eval_need 
        ' 7. evaluate 
        ' 8. assessment_key 
        ' 9. asmdone_key
        '10. servobjassessment_key
        If ds_Assessment.Tables(0).Rows.Count > 0 Then 'Not oAssessment.eof Then
            oWord = CreateObject("Word.Application")
            With oWord
                .Documents.Add()
                .Visible = True
                Dim tabletally As Integer = 0
                .WindowState = wdWindowStateMaximize
                .ActiveWindow.DisplayScreenTips = 0
                .ActiveWindow.View.ShowFieldCodes = 0
                .Options.PrintFieldCodes = 0
                .ActiveWindow.ActivePane.DisplayRulers = 0
                Try
                    If .Assistant.Visible Then
                        .Assistant.Visible = False
                    End If
                Catch ex As Exception
                End Try
                Try
                    If .Assistant.Visible Then
                        .Assistant.Visible = False
                    End If
                Catch ex As Exception
                End Try
                .Selection.PageSetup.LeftMargin = 24 'InchesToPoints(0.5)
                .Selection.PageSetup.RightMargin = 24 'InchesToPoints(0.5)
                .Selection.PageSetup.TopMargin = 54 'InchesToPoints(0.5)
                .Selection.PageSetup.BottomMargin = 54 'InchesToPoints(0.5)
                .Selection.Font.Name = "Arial"

                Dim mCaption As String
                Dim AssessKtr As Integer
                For AssessKtr = 0 To ds_Assessment.Tables(0).Rows.Count - 1 'Do While Not oAssessment.eof
                    If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                        mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                    Else
                        mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " - " + ds_Assessment.Tables(0).Rows(AssessKtr)(1).Trim + (" " + ds_Assessment.Tables(0).Rows(AssessKtr)(2)).Trim + " " + ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                    End If
                    .Selection.TypeText(mCaption)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Size = 16
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
                    .Selection.EndKey(wdLine)
                    .Selection.TypeParagraph()
                    .Selection.TypeParagraph()

                    Dim ASKey As Integer
                    If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                        ASKey = ds_Assessment.Tables(0).Rows(AssessKtr)(4)
                    Else
                        ASKey = ds_Assessment.Tables(0).Rows(AssessKtr)(8)
                    End If
                    '0. section_key, 
                    '1. sectioname, 
                    '2. notes, 
                    '3. eval_stren, 
                    '4. eval_need, 
                    '5. evaluate from 
                    '6. assess_section 
                    Dim ASq As String = "select section_key, sectioname, notes, eval_stren, eval_need, evaluate from assess_section where assessment_key=" + ASKey.ToString.Trim + " order by sequence"
                    Try
                        AssessSection_Cmd.CommandText = ASq
                        da_AssessSection.SelectCommand = AssessSection_Cmd
                        da_AssessSection.Fill(ds_AssessSection, "AssessSections")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + ASq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    If ds_AssessSection.Tables(0).Rows.Count > 0 Then 'Not oAssessSection.eof Then
                        Dim AssessSectKtr As Integer
                        Dim AQq As String
                        For AssessSectKtr = 0 To ds_AssessSection.Tables(0).Rows.Count - 1 'Do While Not oAssessSection.eof
                            .Selection.TypeText(ds_AssessSection.Tables(0).Rows(AssessSectKtr)(1).Trim)
                            .Selection.HomeKey(wdLine, wdExtend)
                            .Selection.Font.Size = 14
                            .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                            .Selection.EndKey(wdLine)
                            .Selection.TypeParagraph()
                            .Selection.TypeParagraph()

                            '0. quest_text, 
                            '1. quest_type, 
                            '2. quest_key, 
                            '3. eval_stren, 
                            '4. eval_need, 
                            '5. evaluate, 
                            '6. section_key 
                            AQq = "select quest_text, quest_type, quest_key, eval_stren, eval_need, evaluate, section_key from assessques where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectKtr)(0).ToString.Trim + " order by sequence"
                            Try
                                AssessQues_Cmd.CommandText = AQq
                                da_AssessQues.SelectCommand = AssessQues_Cmd
                                da_AssessQues.Fill(ds_AssessQues, "AssessQuess")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + AQq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try

                            If ReportForm.progbox.SelectedIndex = 1 _
                            And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower = "assessment library" Then
                                ReDim HistRay(4)
                                Dim ohistq As String = "select top 5 asmdone_key, completed from servobj where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " and client_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(3).ToString.Trim
                                ohistq = ohistq + " and completed<>'01/01/1900' order by completed desc"
                                Try
                                    Hist_Cmd.CommandText = ohistq
                                    da_Hist.SelectCommand = Hist_Cmd
                                    da_Hist.Fill(ds_Hist, "Hists")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + ohistq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                If ds_Hist.Tables(0).Rows.Count > 0 Then
                                    ReDim HistRay(ds_Hist.Tables(0).Rows.Count - 1)
                                    HistCount = 0
                                    For HistCount = 0 To ds_Hist.Tables(0).Rows.Count - 1
                                        HistRay(HistCount).HistKey = ds_Hist.Tables(0).Rows(HistCount)(0)
                                        HistRay(HistCount).HistDate = ds_Hist.Tables(0).Rows(HistCount)(1)
                                        HistCount = HistCount + 1
                                    Next
                                End If
                                tabletally = tabletally + 1
                                .Selection.Font.Size = 12
                                If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.25 Then
                                    .Selection.InsertBreak(wdPageBreak)
                                End If
                                Try
                                    .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                                Catch ex As Exception
                                End Try
                                If Val(.Application.Version) >= 9.0 Then
                                    .ActiveDocument.Tables(tabletally).RightPadding = 1
                                    .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                    .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                    .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                    .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                Else
                                    .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                    .ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                    Dim zrowz As Integer
                                    For zrowz = 0 To HistCount + 1
                                        .ActiveDocument.Tables(tabletally).Columns(zrowz).Select()
                                        .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                        .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                        .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                        .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                        .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                        .Selection.Rows.SpaceBetweenColumns = 1
                                        .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                    Next
                                    .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                End If
                                .Selection.TypeText(ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " done:")
                                Dim workcol As Integer = 2
                                Dim z As Integer
                                For z = HistCount To 1 Step -1
                                    .ActiveDocument.Tables(tabletally).Columns(workcol).Width = Int(348 / HistCount)
                                    .Selection.MoveRight()
                                    .Selection.TypeText(HistRay(z).HistDate.ToShortDateString)
                                    workcol = workcol + 1
                                Next
                                .Selection.MoveDown(wdLine, 1)
                                .Selection.EndKey(wdLine)
                                .Selection.TypeParagraph()
                                .Selection.MoveUp(wdLine, 1)
                                .Selection.Font.Size = 6
                                .Selection.MoveDown(wdLine, 1)
                            End If
                            Dim AssessQuesKtr As Integer
                            For AssessQuesKtr = 0 To ds_AssessQues.Tables(0).Rows.Count - 1 'Do While Not oAssessQues.eof
                                If ReportForm.progbox.listindex = 2 And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).tolower.trim = "assessment library" Then
                                    '*print final results
                                    If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Name = "Arial"
                                        .Selection.Font.Size = 9
                                        If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.25 Then
                                            .Selection.InsertBreak(wdPageBreak)
                                        End If
                                        tabletally = tabletally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                                        Catch ex As Exception
                                        End Try
                                        If .ActiveDocument.Tables.Count >= tabletally Then
                                            If Val(.Application.Version) >= 9.0 Then
                                                .ActiveDocument.Tables(tabletally).RightPadding = 1
                                                .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                                .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                            Else
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                                .ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                                Dim zrowz As Integer
                                                For zrowz = 0 To HistCount + 1
                                                    .ActiveDocument.Tables(tabletally).Columns(zrowz).Select()
                                                    '*.Selection.SelectColumn
                                                    .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                    .Selection.Rows.SpaceBetweenColumns = 1
                                                    .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                                Next
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                            End If
                                        Else
                                            tabletally = tabletally - 1
                                        End If
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        Dim workcol As Integer
                                        workcol = 2
                                        If HistCount > 0 Then
                                            'oHist.MoveLast()
                                            Dim HistKtr As Integer = ds_Hist.Tables(0).Rows.Count - 1
                                            Dim qoa As String
                                            Do While Not HistKtr < 0 'oHist.bof
                                                '*.ActiveDocument.Tables(tabletally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(workcol).Width = Int(348 / HistCount)
                                                .Selection.MoveRight()
                                                qoa = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key="
                                                qoa = qoa + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                Try
                                                    Answer_Cmd.CommandText = qoa
                                                    da_Answer.SelectCommand = Answer_Cmd
                                                    da_Answer.Fill(ds_Answer, "Answers")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + qoa.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                                If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                    .Selection.TypeText(" " + ds_Answer.Tables(0).Rows(0)(0).trim)
                                                End If
                                                ds_Answer.Clear() 'oAnswer.Close()
                                                'oHist.MovePrevious()
                                                HistKtr = HistKtr - 1
                                                workcol = workcol + 1
                                            Loop 'enddo()
                                        End If
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Size = 12
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                    Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Size = 12
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        .Selection.TypeParagraph()
                                        Dim qoa As String = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim
                                        qoa = qoa + " and assessment_section_done.asmdone_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(9).ToString.Trim
                                        Try
                                            Answer_Cmd.CommandText = qoa
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answers")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + qoa.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables.Count > 0 Then 'Not oAnswer.eof() Then
                                            .Selection.TypeText(" " + ds_Answer.Tables(0).Rows(0)(0).Trim)
                                        End If
                                        ds_Answer.Clear()
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Size = 12
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Name = "Arial"
                                        .Selection.Font.Size = 9
                                        If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.75 Then
                                            .Selection.InsertBreak(wdPageBreak)
                                        End If
                                        tabletally = tabletally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                                        Catch ex As Exception
                                        End Try
                                        If .ActiveDocument.Tables.Count >= tabletally Then
                                            If Val(.Application.Version) >= 9.0 Then
                                                .ActiveDocument.Tables(tabletally).RightPadding = 1
                                                .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                                .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                            Else
                                                .ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                                Dim zrowz As Integer
                                                For zrowz = 1 To HistCount + 1
                                                    .ActiveDocument.Tables(tabletally).Columns(zrowz).Select()
                                                    '*.Selection.SelectColumn
                                                    .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                    .Selection.Rows.SpaceBetweenColumns = 1
                                                    .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                                Next
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                            End If
                                        Else
                                            tabletally = tabletally - 1
                                        End If
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        Dim workcol As Integer = 2
                                        If HistCount > 0 Then
                                            'oHist.MoveLast()
                                            Dim HistKtr As Integer = ds_Hist.Tables(0).Rows.Count - 1
                                            Dim qoa As String
                                            Do While Not HistKtr < 0 'oHist.bof
                                                '*.ActiveDocument.Tables(tabletally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(workcol).Width = Int(348 / HistCount)
                                                .Selection.MoveRight()
                                                qoa = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim
                                                qoa = qoa + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                Try
                                                    Answer_Cmd.CommandText = qoa
                                                    da_Answer.SelectCommand = Answer_Cmd
                                                    da_Answer.Fill(ds_Answer, "Answers")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + qoa.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                                If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                    .Selection.TypeText(" " + ds_Answer.Tables(0).Rows(0)(1).ToString.Trim) 'trans(oAnswer.fields("numeric_answer").value))
                                                End If
                                                ds_Answer.Clear()
                                                HistKtr = HistKtr - 1
                                                workcol = workcol + 1
                                            Loop 'enddo()
                                        End If
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 0)
                                        .Selection.Font.Size = 12
                                    End If
                                Else
                                    If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                        Try
                                            AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " order by sequence"
                                            da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                            da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswrs")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If Not ds_AsPosAnswr.Tables(0).Rows.Count > 0 Then
                                            Try
                                                AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectKtr)(0).ToString.Trim + " order by sequence"
                                                da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                                da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswrs")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            If Not ds_AsPosAnswr.Tables(0).Rows.Count > 0 Then
                                                Try
                                                    AsPosAnswr_Cmd.CommandText = "select answertext,pointvalue from AsPosAnswr where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " order by sequence"
                                                    da_AsPosAnswr.SelectCommand = AsPosAnswr_Cmd
                                                    da_AsPosAnswr.Fill(ds_AsPosAnswr, "AsPosAnswrs")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + AsPosAnswr_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                            End If
                                        End If
                                        Dim AnsCount As Integer = ds_AsPosAnswr.Tables(0).Rows.Count
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 8
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Name = "Arial"
                                        .Selection.Font.Size = 9
                                        If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.25 Then
                                            .Selection.InsertBreak(wdPageBreak)
                                        End If
                                        tabletally = tabletally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, AnsCount + 1)
                                        Catch ex As Exception
                                        End Try
                                        If .ActiveDocument.Tables.Count >= tabletally Then
                                            If Val(.Application.Version) >= 9.0 Then
                                                .ActiveDocument.Tables(tabletally).RightPadding = 1
                                                .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                                .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                            Else
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                                .ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                                For zrowz = 1 To AnsCount + 1
                                                    .ActiveDocument.Tables(tabletally).Columns(zrowz).Select()
                                                    '*.Selection.SelectColumn
                                                    .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                    .Selection.Rows.SpaceBetweenColumns = 1
                                                    .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                                Next
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                            End If
                                        Else
                                            tabletally = tabletally - 1
                                        End If
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        Dim workcol As Integer = 2
                                        If AnsCount > 0 Then
                                            Dim AsPosAnswrKtr As Integer
                                            For AsPosAnswrKtr = 0 To ds_AsPosAnswr.Tables(0).Rows.Count - 1
                                                '*.ActiveDocument.Tables(tabletally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(workcol).Width = Int(348 / AnsCount)
                                                .Selection.MoveRight()
                                                .Selection.InsertSymbol(-3933, "Wingdings 2", 1)
                                                .Selection.TypeText("  " + ds_AsPosAnswr.Tables(0).Rows(AsPosAnswrKtr)(0).trim)
                                                workcol = workcol + 1
                                            Next
                                        End If
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                    Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 8
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Size = 12
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        .Selection.TypeParagraph()
                                        If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.25 Then
                                            .Selection.InsertBreak(wdPageBreak)
                                        End If
                                        tabletally = tabletally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 6, 1)
                                        Catch ex As Exception
                                        End Try
                                        If .ActiveDocument.Tables.Count >= tabletally Then
                                            If Val(.Application.Version) >= 9.0 Then
                                                .ActiveDocument.Tables(tabletally).RightPadding = 1
                                                .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                '*.ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                                '*.ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                                .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                            Else
                                                '*.ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                                .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                                                .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                .Selection.Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
                                                .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                            End If
                                            .ActiveDocument.Tables(tabletally).Rows.Height = 18
                                        Else
                                            tabletally = tabletally - 1
                                        End If
                                        .Selection.MoveDown(wdLine, 7)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 8
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.Font.Size = 12
                                        If .Selection.Information(wdVerticalPositionRelativeToPage) > 72 * 9.25 Then
                                            .Selection.InsertBreak(wdPageBreak)
                                        End If
                                        tabletally = tabletally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, 2)
                                        Catch ex As Exception
                                        End Try
                                        If .ActiveDocument.Tables.Count >= tabletally Then
                                            If Val(.Application.Version) >= 9.0 Then
                                                .ActiveDocument.Tables(tabletally).RightPadding = 1
                                                .ActiveDocument.Tables(tabletally).LeftPadding = 1
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(tabletally).Columns(1).PreferredWidth = 216
                                                .ActiveDocument.Tables(tabletally).Rows.AllowBreakAcrossPages = 0
                                            Else
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                                .ActiveDocument.Tables(tabletally).Columns(1).Width = 216
                                                For zrowz = 1 To 2
                                                    .ActiveDocument.Tables(tabletally).Columns(zrowz).Select()
                                                    '*.Selection.SelectColumn
                                                    .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                                    .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                                    .Selection.Rows.SpaceBetweenColumns = 1
                                                    .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                                Next
                                                .ActiveDocument.Tables(tabletally).Columns(1).Select()
                                            End If
                                            '*.ActiveDocument.Tables(tabletally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                            .ActiveDocument.Tables(tabletally).Columns(1).Width = 432
                                            '*.ActiveDocument.Tables(tabletally).Columns(2).PreferredWidthType = wdPreferredWidthPoints
                                            .ActiveDocument.Tables(tabletally).Columns(2).Width = 108
                                        Else
                                            tabletally = tabletally - 1
                                        End If
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim)
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                    End If
                                End If
                            Next
                            If ReportForm.progbox.SelectedIndex = 1 And Not _
                            ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower.Trim = "assessment library" Then
                                ds_Hist.Clear()
                            End If
                            ds_AssessQues.Clear()
                        Next
                    End If
                    ds_AssessSection.Clear()
                    If AssessKtr < ds_Assessment.Tables(0).Rows.Count - 1 Then 'Not oAssessment.eof Then
                        .Selection.InsertBreak(wdPageBreak)
                    End If
                Next
                ds_Assessment.Clear()

                Dim WordUpForm As WordUp
                WordUpForm.ShowDialog()
                '*okdialog=timedmessage("Choose OK when done with Word")
                Try
                    oWord.dispose()
                Catch ex As Exception
                End Try
            End With
        Else
            MsgBox("No assessments found to print", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End If
        Try
            Assessment_Connection.Close()
        Catch ex As Exception
        End Try
    End Sub 'PrintSesMSW
    Public Sub Assessment_Changes(ByRef wc As String)
        If wp2use = "WINWORD" Then
            SesChanMSW(wc)
        Else
            SesChanWP(wc)
        End If
    End Sub 'Assessment_Changes


    Public Sub SesChanMSW(ByRef Whereclause As String)
        Dim mStrenNum, mNeedNum, TableTally As Integer
        Dim libassess As Boolean = True
        Dim DoPrint As Boolean
        Dim da_Answer As New OdbcDataAdapter
        Dim ds_Answer As New DataSet
        Dim Answer_Cmd As OdbcCommand


        Try
            Assessment_Connection.Open()
            Assessment_Cmd = Assessment_Connection.CreateCommand
            SysInfo_Cmd = Assessment_Connection.CreateCommand
            AssessSection_Cmd = Assessment_Connection.CreateCommand
            AssessQues_Cmd = Assessment_Connection.CreateCommand
            Hist_Cmd = Assessment_Connection.CreateCommand
            Answer_Cmd = Assessment_Connection.CreateCommand
            AsPosAnswr_Cmd = Assessment_Connection.CreateCommand
            Answer_Cmd = Assessment_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try


        Try
            SysInfo_Cmd.CommandText = "select strennum, weaknum from sysinfo"
            da_SysInfo.SelectCommand = SysInfo_Cmd
            da_SysInfo.Fill(ds_SysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + SysInfo_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        If ds_SysInfo.Tables(0).Rows.Count > 0 Then
            mStrenNum = ds_SysInfo.Tables(0).Rows(0)(0)
            mNeedNum = ds_SysInfo.Tables(0).Rows(0)(1)
        End If
        ds_SysInfo.Clear()
        Dim oq, oqw, oord, oquery As String
        ' 0. lname            
        ' 1. fname            
        ' 2. mname                
        ' 3. client_key  
        ' 4. title                                                                  
        ' 5. eval_stren 
        ' 6. eval_need 
        ' 7. evaluate 
        ' 8. assessment_key 
        ' 9. asmdone_key
        '10. servobjassessment_key

        oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
        oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj."
        oq = oq + "assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as servobjassessment_key from clients,assessments"
        oq = oq.ToUpper
        oqw = " where (select count(assessment_key) from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900')>1"
        oord = " order by clients.lname,clients.fname,assessments.title"
        oord = oord.ToUpper
        If "" = oqw Then
            oqw = Whereclause.ToUpper
        Else
            If "" = Whereclause Then
            Else
                oqw = oqw + Whereclause.Replace(" WHERE ", " AND ")
            End If
        End If
        oquery = oq + oqw + oord

        Try
            Assessment_Cmd.CommandText = oquery
            da_Assessment.SelectCommand = Assessment_Cmd
            da_Assessment.Fill(ds_Assessment, "Assessment")
        Catch ex As Exception
            MsgBox("Error executing:  " + Assessment_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try

        If ds_Assessment.Tables(0).Rows.Count > 0 Then 'Not oAssessment.eof Then
            oWord = CreateObject("Word.Application")
            With oWord
                .Documents.Add()
                .Visible = True
                TableTally = 0
                .WindowState = wdWindowStateMaximize
                .ActiveWindow.DisplayScreenTips = 0
                .ActiveWindow.View.ShowFieldCodes = 0
                .Options.PrintFieldCodes = 0
                .ActiveWindow.ActivePane.DisplayRulers = 0
                Try
                    If .Assistant.Visible Then
                        .Assistant.Visible = False
                    End If
                Catch ex As Exception
                End Try
                Try
                    If .Assistant.Visible Then
                        .Assistant.Visible = False
                    End If
                Catch ex As Exception
                End Try
                .Selection.PageSetup.LeftMargin = 24 'InchesToPoints(0.5)
                .Selection.PageSetup.RightMargin = 24 'InchesToPoints(0.5)
                .Selection.PageSetup.TopMargin = 54 'InchesToPoints(0.5)
                .Selection.PageSetup.BottomMargin = 54 'InchesToPoints(0.5)
                .Selection.Font.Name = "Arial"

                Dim AssessKtr As Integer
                Dim mCaption As String
                For AssessKtr = 0 To ds_Assessment.Tables(0).Rows.Count - 1 'Do While Not oAssessment.eof
                    .Selection.TypeText(RptName.Trim)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Size = 16
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
                    .Selection.EndKey(wdLine)
                    .Selection.TypeParagraph()
                    If ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower.Trim = "assessment library" Then
                        mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim
                    Else
                        mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " - " + ds_Assessment.Tables(0).Rows(AssessKtr)(1).Trim + (" " + ds_Assessment.Tables(0).Rows(AssessKtr)(2)).Trim + " " + ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                    End If
                    .Selection.TypeText(mcaption)
                    .Selection.HomeKey(wdLine, wdExtend)
                    .Selection.Font.Size = 16
                    .Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
                    .Selection.EndKey(wdLine)
                    .Selection.TypeParagraph()
                    .Selection.TypeParagraph()

                    '0. section_key 
                    '1. sectioname                
                    '2. notes                                                                                                                                                                                                                                                            
                    '3. eval_stren 
                    '4. eval_need
                    '5. evaluate

                    Try
                        AssessSection_Cmd.CommandText = "select section_key, sectioname, notes, eval_stren, eval_need, evaluate from assess_section where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " order by sequence"
                        da_AssessSection.SelectCommand = AssessSection_Cmd
                        da_AssessSection.Fill(ds_AssessSection, "AssessSection")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + AssessSection_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    If ds_AssessSection.Tables(0).Rows.Count > 0 Then
                        Dim AssessSectKtr As Integer
                        For AssessSectKtr = 0 To ds_AssessSection.Tables(0).Rows.Count - 1 'Do While Not oAssessSection.eof
                            .Selection.TypeText(ds_AssessSection.Tables(0).Rows(AssessSectKtr)(1).Trim)
                            .Selection.HomeKey(wdLine, wdExtend)
                            .Selection.Font.Size = 14
                            .Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft
                            .Selection.EndKey(wdLine)
                            .Selection.TypeParagraph()
                            .Selection.TypeParagraph()
                            Try
                                AssessQues_Cmd.CommandText = "select quest_text, quest_type, quest_key, eval_stren, eval_need, evaluate, section_key from assessques where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectKtr)(0).ToString.Trim + " order by sequence"
                                da_AssessQues.SelectCommand = AssessQues_Cmd
                                da_AssessQues.Fill(ds_AssessQues, "AssessQues")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + AssessQues_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            Try
                                Hist_Cmd.CommandText = "select top 5 asmdone_key, completed from servobj where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " and client_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(3).ToString.Trim + " and completed<>'01/01/1900' order by completed desc"
                                da_Hist.SelectCommand = Hist_Cmd
                                da_Hist.Fill(ds_Hist, "Hist")
                            Catch ex As Exception
                                MsgBox("Error executing:  " + Hist_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            End Try
                            ReDim HistRay(4)
                            HistCount = 0
                            Dim HistKtr As Integer
                            For HistKtr = 0 To ds_Hist.Tables(0).Rows.Count - 1 'Do While Not oHist.eof
                                HistCount = HistCount + 1
                                HistRay(HistKtr).HistKey = ds_Hist.Tables(0).Rows(HistKtr)(0)
                                HistRay(HistKtr).HistDate = ds_Hist.Tables(0).Rows(HistKtr)(1)
                            Next
                            TableTally = TableTally + 1
                            .Selection.Font.Size = 12
                            Try
                                .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                            Catch ex As Exception
                            End Try

                            If Val(.Application.Version) >= 9.0 Then
                                .ActiveDocument.Tables(TableTally).RightPadding = 1
                                .ActiveDocument.Tables(TableTally).LeftPadding = 1
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidth = 216
                                .ActiveDocument.Tables(TableTally).Rows.AllowBreakAcrossPages = 0
                            Else
                                .ActiveDocument.Tables(TableTally).Columns(1).Select()
                                .ActiveDocument.Tables(TableTally).Columns(1).Width = 216
                                For zrowz = 1 To HistCount + 1
                                    .ActiveDocument.Tables(TableTally).Columns(zrowz).Select()
                                    '*.Selection.SelectColumn
                                    .Selection.Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                    .Selection.Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                    .Selection.Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                    .Selection.Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                    .Selection.Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                    .Selection.Rows.SpaceBetweenColumns = 1
                                    .Selection.Move(9, 1) 'Unit:=wdColumn, Count:=1
                                Next
                                .ActiveDocument.Tables(TableTally).Columns(1).Select()
                            End If
                            .Selection.TypeText(ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " done:")
                            Dim workcol As Integer = 2
                            Dim z As Integer
                            For z = HistCount To 1 Step -1
                                If Val(.Application.Version) >= 9.0 Then
                                    .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                    .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidth = 348 / HistCount
                                End If
                                .Selection.MoveRight()
                                .Selection.TypeText((HistRay(z - 1).HistDate.ToShortDateString))
                                workcol = workcol + 1
                            Next
                            .Selection.MoveDown(wdLine, 1)
                            .Selection.EndKey(wdLine)
                            .Selection.TypeParagraph()
                            .Selection.MoveUp(wdLine, 1)
                            .Selection.Font.Size = 6
                            .Selection.MoveDown(wdLine, 1)

                            Dim AssessQuesKtr As Integer
                            For AssessQuesKtr = 0 To ds_AssessQues.Tables(0).Rows.Count - 1 'Do While Not oAssessQues.eof
                                '*print final results
                                If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                    DoPrint = False
                                    .Selection.Font.Name = "Arial"
                                    .Selection.Font.Size = 9
                                    Try
                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(0).HistKey.ToString.Trim
                                        da_Answer.SelectCommand = Answer_Cmd
                                        da_Answer.Fill(ds_Answer, "Answer1")
                                    Catch ex As Exception
                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                    End Try
                                    If HistCount > 1 And ds_Answer.Tables("Answer1").Rows.Count > 0 Then 'Not oAnswer1.eof Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(1).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer2")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables("Answer2").Rows.Count > 0 Then 'Not oAnswer2.eof Then
                                            DoPrint = ds_Answer.Tables("Answer1").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                    End If
                                    If HistCount > 2 And ds_Answer.Tables("Answer1").Rows.Count > 0 Then 'Not oAnswer1.eof Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(2).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer3")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables("Answer3").Rows.Count > 0 Then 'Not oAnswer3.eof Then
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                    End If
                                    If HistCount > 3 And ds_Answer.Tables("Answer1").Rows.Count > 0 Then 'Not oAnswer1.eof Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(3).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer4")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables("Answer4").Rows.Count > 0 Then 'Not oAnswer4.eof Then
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                    End If
                                    If HistCount > 4 And ds_Answer.Tables("Answer1").Rows.Count > 0 Then 'Not oAnswer1.eof Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(4).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer5")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables("Answer5").Rows.Count > 0 Then 'Not oAnswer5.eof Then
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer5").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                    End If
                                    If DoPrint Then
                                        TableTally = TableTally + 1
                                        wdVerticalPositionRelativeToPage = 6
                                        If oWord.Selection.Information(wdVerticalPositionRelativeToPage) / 72 > 9 Then
                                        End If
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                                        Catch ex As Exception
                                        End Try
                                        .ActiveDocument.Tables(TableTally).RightPadding = 1
                                        .ActiveDocument.Tables(TableTally).LeftPadding = 1
                                        .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                        .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidth = 216
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        workcol = 2
                                        If HistCount > 0 Then
                                            'oHist.MoveLast()
                                            ds_Answer.Clear()
                                            HistKtr = ds_Hist.Tables(0).Rows.Count - 1
                                            Do While Not HistKtr < 0 'oHist.bof
                                                .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidth = 348 / HistCount
                                                .Selection.MoveRight()
                                                Try
                                                    Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                    da_Answer.SelectCommand = Answer_Cmd
                                                    da_Answer.Fill(ds_Answer, "Answers")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                                If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                    .Selection.TypeText("  " + ds_Answer.Tables(0).Rows(0)(0).Trim)
                                                End If
                                                ds_Answer.Clear()
                                                HistKtr = HistKtr - 1 'oHist.MovePrevious()
                                                workcol = workcol + 1
                                            Loop 'enddo()
                                        End If
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 1)
                                    End If
                                ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                    .Selection.TypeParagraph()
                                    .Selection.MoveUp(wdLine, 1)
                                    .Selection.Font.Size = 8
                                    .Selection.MoveDown(wdLine, 1)
                                    .Selection.Font.Size = 12
                                    .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                    .Selection.TypeParagraph()
                                    Try
                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(9).ToString.Trim
                                        da_Answer.SelectCommand = Answer_Cmd
                                        da_Answer.Fill(ds_Answer, "Answers")
                                    Catch ex As Exception
                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                    End Try
                                    If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                        .Selection.TypeText(" " + ds_Answer.Tables(0).Rows(0)(0).trim)
                                    End If
                                    ds_Answer.Clear()
                                    .Selection.MoveDown(wdLine, 1)
                                    .Selection.EndKey(wdLine)
                                    .Selection.TypeParagraph()
                                ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then
                                    DoPrint = False
                                    .Selection.Font.Name = "Arial"
                                    .Selection.Font.Size = 9
                                    Try
                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(0).HistKey.ToString.Trim
                                        da_Answer.SelectCommand = Answer_Cmd
                                        da_Answer.Fill(ds_Answer, "Answer1")
                                    Catch ex As Exception
                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                    End Try
                                    If HistCount > 1 Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(1).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer2")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        DoPrint = ds_Answer.Tables("Answer1").Rows(0)(1) = ds_Answer.Tables("Answer2").Rows(0)(1)
                                    End If
                                    If HistCount > 2 Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(2).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer3")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) = ds_Answer.Tables("Answer2").Rows(0)(1)
                                    End If
                                    If HistCount > 3 Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(3).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer4")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) = ds_Answer.Tables("Answer4").Rows(0)(1)
                                    End If
                                    If HistCount > 4 Then
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(4).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer5")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        DoPrint = DoPrint Or ds_Answer.Tables("Answer5").Rows(0)(1) = ds_Answer.Tables("Answer4").Rows(0)(1)
                                    End If
                                    If DoPrint Then
                                        TableTally = TableTally + 1
                                        Try
                                            .ActiveDocument.Tables.Add(.Selection.Range, 1, HistCount + 1)
                                        Catch ex As Exception
                                        End Try
                                        .ActiveDocument.Tables(TableTally).RightPadding = 1
                                        .ActiveDocument.Tables(TableTally).LeftPadding = 1
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderTop).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderLeft).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderBottom).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderRight).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Borders(wdBorderVertical).LineStyle = wdLineStyleNone
                                        .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidthType = wdPreferredWidthPoints
                                        .ActiveDocument.Tables(TableTally).Columns(1).PreferredWidth = 216
                                        .Selection.TypeText(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        workcol = 2
                                        If HistCount > 0 Then
                                            ds_Answer.Clear()
                                            HistKtr = ds_Hist.Tables(0).Rows.Count - 1
                                            Do While Not HistKtr < 0 'oHist.bof
                                                .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidthType = wdPreferredWidthPoints
                                                .ActiveDocument.Tables(TableTally).Columns(workcol).PreferredWidth = 348 / HistCount
                                                .Selection.MoveRight()
                                                Try
                                                    Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                    da_Answer.SelectCommand = Answer_Cmd
                                                    da_Answer.Fill(ds_Answer, "Answers")
                                                Catch ex As Exception
                                                    MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                End Try
                                                If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                    .Selection.TypeText("  " + ds_Answer.Tables(0).Rows(0)(1).ToString.Trim) 'trans(oAnswer.fields("numeric_answer").value))
                                                End If
                                                ds_Answer.Clear()
                                                HistKtr = HistKtr - 1
                                                workcol = workcol + 1
                                            Loop 'enddo()
                                            ds_Answer.Clear()
                                        End If
                                        .Selection.MoveDown(wdLine, 1)
                                        .Selection.EndKey(wdLine)
                                        .Selection.TypeParagraph()
                                        .Selection.MoveUp(wdLine, 1)
                                        .Selection.Font.Size = 6
                                        .Selection.MoveDown(wdLine, 0)
                                    End If
                                End If
                            Next
                            If ReportForm.progbox.listindex = 1 _
                            And Not ReportForm.clibox.items(ReportForm.clibox.SelectedIndex).ToLower.Trim = "assessment library" Then
                                ds_Hist.Clear()
                            End If
                            ds_AssessQues.Clear()
                        Next
                    End If
                    ds_AssessSection.Clear()
                Next
                ds_Assessment.Clear()
                'do form wordup
                Dim WordUpForm As New WordUp
                WordUpForm.ShowDialog()
                Try
                    oWord.dispose()
                Catch ex As Exception
                End Try
            End With
        Else
            MsgBox("No assessments completed for the same person two or more times were found to print", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End If
        Try
            Assessment_Connection.Close()
        Catch ex As Exception
        End Try
    End Sub 'SesChanMSW
    Public Sub SesChanWP(ByRef Whereclause As String)
        Dim mStrenNum, mNeedNum As Integer
        Dim GotWord, libassess, DoPrint As Boolean
        Dim mCaption As String
        Dim inchesfactor As Integer = 1200
        Dim fontfactor As Integer = 16.66
        Dim subswid, z, workcol, currpageheight As Integer
        Try
            oWP = CreateObject("WordPerfect.PerfectScript")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try

        If GotWord Then
            With oWP
                libassess = True
                Try
                    Assessment_Connection.Open()
                    Assessment_Cmd = Assessment_Connection.CreateCommand
                    SysInfo_Cmd = Assessment_Connection.CreateCommand
                    AssessSection_Cmd = Assessment_Connection.CreateCommand
                    AssessQues_Cmd = Assessment_Connection.CreateCommand
                    Hist_Cmd = Assessment_Connection.CreateCommand
                    Answer_Cmd = Assessment_Connection.CreateCommand
                    AsPosAnswr_Cmd = Assessment_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for Assessment report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try


                Try
                    SysInfo_Cmd.CommandText = "select strennum, weaknum from sysinfo"
                    da_SysInfo.SelectCommand = SysInfo_Cmd
                    da_SysInfo.Fill(ds_SysInfo, "sysinfo")
                Catch ex As Exception
                    MsgBox("Error executing:  " + SysInfo_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_SysInfo.Tables(0).Rows.Count >= 0 Then
                    mStrenNum = ds_SysInfo.Tables(0).Rows(0)(0)
                    mNeedNum = ds_SysInfo.Tables(0).Rows(0)(1)
                Else
                    mStrenNum = 0
                    mNeedNum = 0
                End If
                ds_SysInfo.Dispose()
                da_SysInfo.Dispose()

                Dim oq, oqw, oord, oquery As String
                oq = "select clients.lname, clients.fname, clients.mname, clients.client_key, assessments.title, assessments.eval_stren, assessments.eval_need, assessments.evaluate, assessments.assessment_key, (select top 1 asmdone_key from servobj where client_key"
                oq = oq + "=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as asmdone_key, (select top 1 assessment_key from servobj where client_key=clients.client_key and servobj."
                oq = oq + "assessment_key=assessments.assessment_key and completed<>'01/01/1900' order by completed desc) as servobjassessment_key from clients,assessments"
                oq = oq.ToUpper
                oqw = " where (select count(assessment_key) from servobj where client_key=clients.client_key and servobj.assessment_key=assessments.assessment_key and completed<>'01/01/1900')>1"
                oord = " order by clients.lname,clients.fname,assessments.title"
                oord = oord.ToUpper
                If "" = oqw Then
                    oqw = Whereclause.ToUpper
                Else
                    If "" = Whereclause Then
                    Else
                        oqw = oqw + Whereclause.Replace(" WHERE ", " AND ")
                    End If
                End If
                oquery = oq + oqw + oord

                Try
                    Assessment_Cmd.CommandText = oquery
                    da_Assessment.SelectCommand = Assessment_Cmd
                    da_Assessment.Fill(ds_Assessment, "Assessment")
                Catch ex As Exception
                    MsgBox("Error executing:  " + Assessment_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_Assessment.Tables(0).Rows.Count > 0 Then 'Not oAssessment.eof Then

                    'DDEExecute(wpddehandle,'MarginTop (MarginWidth: 0.75")')
                    'DDEExecute(wpddehandle,'MarginBottom (MarginWidth: 0.75")')
                    'DDEExecute(wpddehandle,'MarginLeft (MarginWidth: 0.33")')
                    'DDEExecute(wpddehandle,'MarginRight (MarginWidth: 0.33")')
                    'DDEExecute(wpddehandle,'Font (Name: "Arial "; Weight: WeightRegular!)')
                    'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                    .MarginTop(0.75 * inchesfactor)
                    .MarginBottom(0.75 * inchesfactor)
                    .MarginLeft(0.33 * inchesfactor)
                    .MarginRight(0.33 * inchesfactor)
                    .Font("Arial")
                    .FontSize = (14 * fontfactor)

                    Dim AssessKtr As Integer
                    For AssessKtr = 0 To ds_Assessment.Tables(0).Rows.Count - 1 'Do While Not oAssessment.eof
                        If ReportForm.clibox.Items(ReportForm.clibox.selectedIndex).ToLower = "assessment library" Then
                            mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(0).Trim
                        Else
                            mCaption = ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim + " - " + ds_Assessment.Tables(0).Rows(AssessKtr)(1).Trim + (" " + ds_Assessment.Tables(0).Rows(AssessKtr)(2)).Trim + " " + ds_Assessment.Tables(0).Rows(AssessKtr)(1).Trim
                        End If
                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.25")')
                        'DDEExecute(wpddehandle,'Justification (Justification: Center!)')
                        'DDEExecute(wpddehandle,'Type (Text: "'+rptname+'")')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        'DDEExecute(wpddehandle,'Type (Text: "'+mcaption+'")')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                        'DDEExecute(wpddehandle,'Justification (Justification: Left!)')
                        'DDEExecute(wpddehandle,'HardReturn ()')
                        .FontSize(14 * fontfactor)
                        .Justification(2)
                        .Type(RptName)
                        .HardReturn() ')
                        .HardReturn() ')
                        .Type(mCaption)
                        .HardReturn() ')
                        .FontSize = (8 * fontfactor)
                        .HardReturn()
                        .Justification(1)
                        .HardReturn()

                        Try
                            AssessSection_Cmd.CommandText = "select section_key, sectioname, notes, eval_stren, eval_need, evaluate from assess_section where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " order by sequence"
                            da_AssessSection.SelectCommand = AssessSection_Cmd
                            da_AssessSection.Fill(ds_AssessSection, "AssessSection")
                        Catch ex As Exception
                            MsgBox("Error executing:  " + AssessSection_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_AssessSection.Tables(0).Rows.Count > 0 Then 'Not oAssessSection.eof Then
                            Dim AssessSectionKtr As Integer
                            For AssessSectionKtr = 0 To ds_AssessSection.Tables(0).Rows.Count - 1 'Do While Not oAssessSection.eof
                                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.20")')
                                'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessSection.fields("sectioname").value)+'")')
                                'DDEExecute(wpddehandle,'FontSize (FontSize: 0.167")')
                                'DDEExecute(wpddehandle,'HardReturn ()')
                                'DDEExecute(wpddehandle,'HardReturn ()')
                                .FontSize(12 * fontfactor)
                                .Type(ds_AssessSection.Tables(0).Rows(AssessSectionKtr)(1).Trim)
                                .FontSize(10 * fontfactor)
                                .HardReturn() ')
                                .HardReturn() ')

                                Try
                                    AssessQues_Cmd.CommandText = "select quest_text, quest_type, quest_key, eval_stren, eval_need, evaluate, section_key from assessques where section_key=" + ds_AssessSection.Tables(0).Rows(AssessSectionKtr)(0).ToString.Trim + " order by sequence"
                                    da_AssessQues.SelectCommand = AssessQues_Cmd
                                    da_AssessQues.Fill(ds_AssessQues, "AssessQues")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + AssessQues_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                Try
                                    Hist_Cmd.CommandText = "select top 5 asmdone_key, completed from servobj where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " and client_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(3).ToString.Trim + " and completed<>'01/01/1900' order by completed desc"
                                    da_Hist.SelectCommand = Hist_Cmd
                                    da_Hist.Fill(ds_Hist, "Hist")
                                Catch ex As Exception
                                    MsgBox("Error executing:  " + Hist_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                End Try
                                ReDim HistRay(4)
                                HistCount = 0
                                Dim HistKtr As Integer
                                For HistKtr = 0 To ds_Hist.Tables(0).Rows.Count - 1 'Do While Not oHist.eof
                                    HistCount = HistCount + 1
                                    HistRay(HistKtr).HistKey = ds_Hist.Tables(0).Rows(HistKtr)(0) 'oHist.fields("asmdone_key").value)
                                    HistRay(HistKtr).HistDate = ds_Hist.Tables(0).Rows(HistKtr)(1) 'oHist.fields("completed").value)
                                Next

                                'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(histcount+1))+'; Rows: 1)')
                                'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                .TableCreate(HistCount + 1, 1)
                                .TablePosition(2) 'PositionVal: AlignLeft!)')
                                'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                .TableColumnWidth(3 * inchesfactor)
                                If HistCount > 0 Then
                                    .PosTableTopCellNext() ')
                                End If
                                subswid = 4.5 / HistCount
                                For z = 1 To HistCount
                                    'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                    .TableColumnWidth(subswid * inchesfactor)
                                    If z < HistCount Then
                                        .PosTableTopCellNext() ')
                                    End If
                                Next
                                'DDEExecute(wpddehandle,'PosTableBegin ()')
                                'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessment.fields("title").value)+" done:"+'")')
                                .PosTableBegin() ')
                                .Type(ds_Assessment.Tables(0).Rows(AssessKtr)(4).Trim)

                                workcol = 2
                                For z = HistCount To 1 Step -1
                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                    'DDEExecute(wpddehandle,'Type (Text: "'+dtoc(histdateray[z])+'")')
                                    .PosTableTopCellNext() ')
                                    .Type(HistRay(z).HistDate.ToShortDateString)
                                    workcol = workcol + 1
                                Next
                                'DDEExecute(wpddehandle,'PosLineEnd ()')
                                'DDEExecute(wpddehandle,'PosCharNext ()')
                                'DDEExecute(wpddehandle,'HardReturn ()')
                                .PosLineEnd() ')
                                .PosCharNext() ')
                                .HardReturn() ')
                                Dim AssessQuesKtr As Integer
                                For AssessQuesKtr = 0 To ds_AssessQues.Tables(0).Rows.Count - 1 'Do While Not oAssessQues.eof
                                    '*print final results
                                    'If oAssessQues.fields("quest_type").value = "Multiple Choice" Then
                                    If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Multiple Choice" Then
                                        DoPrint = False
                                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                        .FontSize(12 * inchesfactor)
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(0).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer1")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If HistCount > 1 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(1).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer2")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = ds_Answer.Tables("Answer1").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                        If HistCount > 2 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(2).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer3")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                        If HistCount > 3 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(3).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer4")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                        If HistCount > 4 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(4).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer5")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer5").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                        If doprint Then
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(histcount+1))+'; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                            .TableCreate(HistCount + 1, 1)
                                            .TablePosition(2)
                                            '??? DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            .TableColumnWidth(3 * inchesfactor)
                                            If HistCount > 0 Then
                                                'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                .PosTableTopCellNext() ')
                                            End If
                                            subswid = 4.5 / HistCount
                                            For z = 1 To HistCount
                                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                                .TableColumnWidth(subswid * inchesfactor)
                                                If z < HistCount Then
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext() ')
                                                End If
                                            Next
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+oAssessques.fields("quest_text").value+'")')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessKtr)(0).Trim)
                                            workcol = 2
                                            If HistCount > 0 Then
                                                HistKtr = ds_Hist.Tables(0).Rows.Count - 1 'oHist.MoveLast()
                                                ds_Answer.Clear()
                                                Do While Not HistKtr < 0 'oHist.bof
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext() ')
                                                    Try
                                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                        da_Answer.SelectCommand = Answer_Cmd
                                                        da_Answer.Fill(ds_Answer, "Answer")
                                                    Catch ex As Exception
                                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                    End Try
                                                    If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                        'DDEExecute(wpddehandle,'Type (Text: "'+' '+trim(oAnswer.fields("text_answer").value)+'")')
                                                        .Type(ds_Answer.Tables(0).Rows(0)(0).Trim)
                                                    End If
                                                    ds_Answer.Clear()
                                                    HistKtr = HistKtr - 1 'oHist.MovePrevious()
                                                    workcol = workcol + 1
                                                Loop
                                            End If
                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                        End If
                                        'ElseIf oAssessQues.fields("quest_type").value = "Narrative" Or oAssessQues.fields("quest_type").value = "Text Answer" Then
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Narrative" _
                                    Or ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Text Answer" Then
                                        'DDEExecute(wpddehandle,'HardReturn ()')
                                        'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                        'DDEExecute(wpddehandle,'HardReturn ()')
                                        .HardReturn() ')
                                        .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                        .HardReturn() ')
                                        ds_Answer.Clear()
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(9).ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                            'DDEExecute(wpddehandle,'Type (Text: "'+' '+trim(oAnswer.fields("text_answer").value)+'")')
                                            .Type(ds_Answer.Tables(0).Rows(0)(0).Trim)
                                        End If
                                        ds_Answer.Clear()
                                        'DDEExecute(wpddehandle,'HardReturn ()')
                                        .HardReturn() ')
                                        'case oAssessQues.fields("quest_type").value="Numeric"
                                    ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1).Trim = "Numeric" Then
                                        DoPrint = False
                                        'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                        .FontSize(12 * fontfactor)
                                        Try
                                            Hist_Cmd.CommandText = "select top 5 asmdone_key, completed from servobj where assessment_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(8).ToString.Trim + " and client_key=" + ds_Assessment.Tables(0).Rows(AssessKtr)(3).ToString.Trim + " and completed<>'01/01/1900' order by completed desc"
                                            da_Hist.SelectCommand = Hist_Cmd
                                            da_Hist.Fill(ds_Hist, "Hist")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Hist_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        ReDim HistRay(4)
                                        HistCount = 0
                                        For HistKtr = 0 To ds_Hist.Tables(0).Rows.Count - 1 'Do While Not oHist.eof
                                            HistCount = HistCount + 1
                                            HistRay(HistKtr).HistKey = ds_Hist.Tables(0).Rows(HistKtr)(0) 'oHist.fields("asmdone_key").value)
                                            HistRay(HistKtr).HistDate = ds_Hist.Tables(0).Rows(HistKtr)(1) 'oHist.fields("completed").value)
                                        Next
                                        ds_Answer.Clear()
                                        Try
                                            Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(0).HistKey.ToString.Trim
                                            da_Answer.SelectCommand = Answer_Cmd
                                            da_Answer.Fill(ds_Answer, "Answer1")
                                        Catch ex As Exception
                                            MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                        End Try
                                        If HistCount > 1 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(1).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer2")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = ds_Answer.Tables("Answer1").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                        If HistCount > 2 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(2).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer3")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer2").Rows(0)(1)
                                        End If
                                        If HistCount > 3 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(3).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer4")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer3").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                        If HistCount > 4 Then
                                            Try
                                                Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + HistRay(4).HistKey.ToString.Trim
                                                da_Answer.SelectCommand = Answer_Cmd
                                                da_Answer.Fill(ds_Answer, "Answer5")
                                            Catch ex As Exception
                                                MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                            End Try
                                            DoPrint = DoPrint Or ds_Answer.Tables("Answer5").Rows(0)(1) <> ds_Answer.Tables("Answer4").Rows(0)(1)
                                        End If
                                        If DoPrint Then
                                            'DDEExecute(wpddehandle,'FontSize (FontSize: 0.125")')
                                            .FontSize(12 * inchesfactor)
                                            If currpageheight > 8 Then
                                                'DDEExecute(wpddehandle,'HardPageBreak ()')
                                                .HardPageBreak() ')
                                            End If
                                            'DDEExecute(wpddehandle,'TableCreate (Columns: '+ltrim(str(histcount+1))+'; Rows: 1)')
                                            'DDEExecute(wpddehandle,'TablePosition (PositionVal: AlignLeft!)')
                                            'DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: 3.00")')
                                            'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                            .TableCreate(HistCount + 1, 1)
                                            .TablePosition(2)
                                            '??  DDEExecute(wpddehandle,'TableApplyStyle (Style: TableStyle2!; ResetAttributes: No!; ShowIn60: No!)')
                                            .TableColumnWidth(3 * inchesfactor)
                                            .PosTableTopCellNext() ')
                                            subswid = 4.5 / HistCount
                                            For z = 1 To HistCount
                                                'DDEExecute(wpddehandle,'TableColumnWidth (ColumnWidth: '+subswid+'")')
                                                .TableColumnWidth(subswid * inchesfactor)
                                                If z < HistCount Then
                                                    'DDEExecute(wpddehandle,'PosTableTopCellNext ()')
                                                    .PosTableTopCellNext() ')
                                                End If
                                            Next
                                            'DDEExecute(wpddehandle,'PosTableBegin ()')
                                            'DDEExecute(wpddehandle,'Type (Text: "'+trim(oAssessques.fields("quest_text").value)+'")')
                                            .PosTableBegin() ')
                                            .Type(ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0).Trim)
                                            workcol = 2
                                            If HistCount > 0 Then
                                                ds_Answer.Clear()
                                                HistKtr = ds_Hist.Tables(0).Rows.Count - 1
                                                Do While Not HistKtr < 0 'oHist.bof
                                                    Try
                                                        Answer_Cmd.CommandText = "select text_answer,numeric_answer from assessment_answers join assessment_section_done on assessment_answers.asection_key=assessment_section_done.asection_key where quest_key=" + ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2).ToString.Trim + " and assessment_section_done.asmdone_key=" + ds_Hist.Tables(0).Rows(HistKtr)(0).ToString.Trim
                                                        da_Answer.SelectCommand = Answer_Cmd
                                                        da_Answer.Fill(ds_Answer, "Answer")
                                                    Catch ex As Exception
                                                        MsgBox("Error executing:  " + Answer_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                                                    End Try
                                                    If ds_Answer.Tables(0).Rows.Count > 0 Then 'Not oAnswer.eof() Then
                                                        'DDEExecute(wpddehandle,'Type (Text: "'+' '+trans(oAnswer.fields("numeric_answer").value)+'")')
                                                        .Type(ds_Answer.Tables(0).Rows(0)(1).ToString.Trim)
                                                    End If
                                                    ds_Answer.Clear()
                                                    HistKtr = HistKtr - 1
                                                    workcol = workcol + 1
                                                Loop
                                            End If
                                            'DDEExecute(wpddehandle,'PosLineEnd ()')
                                            'DDEExecute(wpddehandle,'PosCharNext ()')
                                            'DDEExecute(wpddehandle,'HardReturn ()')
                                            .PosLineEnd() ')
                                            .PosCharNext() ')
                                            .HardReturn() ')
                                        End If
                                    End If
                                Next
                                If ReportForm.progbox.SelectedIndex = 1 And Not ReportForm.clibox.Items(ReportForm.clibox.selectedIndex).ToLower = "assessment library" Then
                                    ds_Hist.Clear()
                                End If
                                ds_AssessQues.Clear()
                            Next
                        End If
                        ds_AssessSection.Clear()
                    Next
                    ds_Assessment.Clear()
                Else
                    MsgBox("No assessments completed for the same person two or more times were found to print", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                End If
            End With
            Try
                Assessment_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub 'SesChanWP
End Module
