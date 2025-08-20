Imports System
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.Data
Imports System.Data.Odbc
Imports System.IO
Public Class cusBehaviorModiRepo

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oModiRepo As cntModiRepo

    'Data Adapters
    Friend daRepo As New OdbcDataAdapter

    'Data Sets
    Friend dsRepo As New DataSet

    'Connections
    Private RepoConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private RepoCmd As OdbcCommand

    'ODBC Transactions
    Private RepoTrans As OdbcTransaction

    'Transaction Flags
    Private RepoTransComitted As Boolean = True

    Private defdateranges(4) As String
    '
    Private HasRepo As Boolean = False
    Private inedit As Boolean = False
    Private lFirstTime As Boolean = True

    Friend Sub ActionOnModiRepo_Load(ByRef oCtrl As cntModiRepo, ByRef oForm As PPSDotNet.Form1)

        oModiRepo = oCtrl
        oMainForm = oForm

        If lFirstTime Then
            lFirstTime = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            LoadReports()
            FormatContainer()
        Else
            StartRepoTransaction()
        End If


    End Sub 'ActionOnModiRepo_Load

    Private Sub FormatContainer()

        With oModiRepo
            '.HelpProvider1.SetHelpKeyword(Me, "ModiRepo")

            defdateranges(0) = "All of Last Month"
            defdateranges(1) = "All of Next Month"
            defdateranges(2) = "Last Six Months"
            defdateranges(3) = "Last X Number of Months"
            defdateranges(4) = "All History"
            .btnSpellChkr.Enabled = False
            .Visible = True

            .GSel1.HasOptions = True
            'Set up datagrid 1

            '	0. reponame, 
            '	1. submenu, 
            '	2. repotype,  
            '	3. proc2do, 
            '	4. procinfile, 
            '	5. contents, 
            '	6. canscreen, 
            '	7. canfile,  
            '	8. sl_cli, 
            '	9. sl_staff, 
            '	10. sl_sobj, 
            '	11. sl_bydayofweek, 
            '	12. sl_date, 
            '	13. sl_daterange, 
            '	14. sl_domain, 
            '	15. sl_cats, 
            '	16. sl_location, 
            '	17. sl_pgms, 
            '	18. sl_assess, 
            '	19. sl_planf, 
            '	20. sl_filldates, 
            '	21. sl_defdaterange, 
            '	22. query2run, 
            '	23. orderedby, 
            '	24. security, 
            '	25. sl_audit, 
            '	26. nameofdatefield, 
            '	27. dbf2repo, 
            '	28. frxfile, 
            '	29. frtfile, 
            '   30. sl_signdoc,
            '   31. templatedoc,
            '   32. templatefilename,
            '   33. whereclause,
            '	34. ppsrep_key 
            .Gsel1.DataGrid.DataSource = dsRepo
            .Gsel1.DataGrid.DataMember = "repos"

            FormatGsel("repos", .GSel1)

            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "repos"
            Dim myDataCol3 As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Report Name"
                    .MappingName = "reponame"
                    .Width = 0.98 * oModiRepo.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oModiRepo.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With

            .Gsel1.DataGrid.CaptionVisible = False

            .Gsel1.DataGrid.ReadOnly = True
            .Gsel1.DataGrid.AllowNavigation = True
            .Gsel1.DataGrid.Enabled = True
            'DataBindings

            '.Text1.DataBindings.Add("Text", dsRepo, "repos.reponame") '	0. reponame, 
            .Text1.DataBindings.Add("Text", dsRepo, "repos.submenu") '	1. submenu, 
            .TextBox1.DataBindings.Add("Text", dsRepo, "repos.repotype") '	2. repotype,  
            .TextBox2.DataBindings.Add("Text", dsRepo, "repos.proc2do") '	3. proc2do, 
            .TextBox3.DataBindings.Add("Text", dsRepo, "repos.procinfile") '	4. procinfile, 
            '.TextBox4.DataBindings.Add("Text", dsRepo, "repos.contents") '	5. contents, 
            .TextBox4.DataBindings.Add("Text", dsRepo, "repos.templatefilename")
            .CheckBox1.DataBindings.Add("Checked", dsRepo, "repos.canscreen") '	6. canscreen, 
            .CheckBox3.DataBindings.Add("Checked", dsRepo, "repos.canfile") '	7. canfile,  
            .CheckBox4.DataBindings.Add("Checked", dsRepo, "repos.sl_cli") '	8. sl_cli, 
            .CheckBox5.DataBindings.Add("Checked", dsRepo, "repos.sl_staff") '	9. sl_staff, 
            .CheckBox15.DataBindings.Add("Checked", dsRepo, "repos.sl_sobj") '	10. sl_sobj, 
            .CheckBox7.DataBindings.Add("Checked", dsRepo, "repos.sl_bydayofweek") '	11. sl_bydayofweek, 
            .CheckBox6.DataBindings.Add("Checked", dsRepo, "repos.sl_date") '	12. sl_date, 
            .CheckBox20.DataBindings.Add("Checked", dsRepo, "repos.sl_daterange") '	13. sl_daterange, 
            .CheckBox11.DataBindings.Add("Checked", dsRepo, "repos.sl_domain") '	14. sl_domain, 
            .CheckBox9.DataBindings.Add("Checked", dsRepo, "repos.sl_cats") '	15. sl_cats, 
            .CheckBox14.DataBindings.Add("Checked", dsRepo, "repos.sl_location") '	16. sl_location, 
            .CheckBox10.DataBindings.Add("Checked", dsRepo, "repos.sl_pgms") '	17. sl_pgms, 
            .CheckBox8.DataBindings.Add("Checked", dsRepo, "repos.sl_assess") '	18. sl_assess, 
            .CheckBox13.DataBindings.Add("Checked", dsRepo, "repos.sl_planf") '	19. sl_planf, 
            .CheckBox21.DataBindings.Add("Checked", dsRepo, "repos.sl_filldates") '	20. sl_filldates, 
            '.ComboBox1.DataBindings.Add("Checked", dsRepo, "repos.sl_defdaterange") '	21. sl_defdaterange, 
            .Edit1.DataBindings.Add("Text", dsRepo, "repos.query2run") '	22. query2run, 
            .Edit2.DataBindings.Add("Text", dsRepo, "repos.orderedby") '	23. orderedby, 
            .HTextBox1.DataBindings.Add("Text", dsRepo, "repos.whereclause") '	33. whereclause, 
            .NumericUpDown1.DataBindings.Add("Value", dsRepo, "repos.security") '	24. security, 
            .CheckBox12.DataBindings.Add("Checked", dsRepo, "repos.sl_audit") '	25. sl_audit, 
            '.Text1.DataBindings.Add("Text", dsRepo, "repos.nameofdatefield") '	26. nameofdatefield, 
            '.Text1.DataBindings.Add("Text", dsRepo, "repos.dbf2repo") '	27. dbf2repo, 
            '	28. frxfile, 
            '	29. frtfile, 
            .CheckBox19.DataBindings.Add("Checked", dsRepo, "repos.sl_signdoc") '   30. sl_signdoc,
            '	31. ppsrep_key 
            .Gsel1.gDelete.Visible = True
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gOptions.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            .Gsel1.gInsert.Enabled = permitted("ppsrepo", "Insert")
            .Gsel1.gEdit.Enabled = permitted("ppsrepo", "Update")
            .Gsel1.gDelete.Enabled = permitted("ppsrepo", "Delete")
        End With 'oModiRepo

        Enabler(False)

    End Sub

    Private Sub StartRepoTransaction()
        GetReportconn()
        RepoTrans = RepoConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        RepoCmd.Transaction = RepoTrans
        RepoTransComitted = False
    End Sub

    Private Sub LoadReports()
        '	0. reponame, 
        '	1. submenu, 
        '	2. repotype,  
        '	3. proc2do, 
        '	4. procinfile, 
        '	5. contents, 
        '	6. canscreen, 
        '	7. canfile,  
        '	8. sl_cli, 
        '	9. sl_staff, 
        '	10. sl_sobj, 
        '	11. sl_bydayofweek, 
        '	12. sl_date, 
        '	13. sl_daterange, 
        '	14. sl_domain, 
        '	15. sl_cats, 
        '	16. sl_location, 
        '	17. sl_pgms, 
        '	18. sl_assess, 
        '	19. sl_planf, 
        '	20. sl_filldates, 
        '	21. sl_defdaterange, 
        '	22. query2run, 
        '	23. orderedby, 
        '	24. security, 
        '	25. sl_audit, 
        '	26. nameofdatefield, 
        '	27. dbf2repo, 
        '	28. frxfile, 
        '	29. frtfile, 
        '   30. sl_signdoc,
        '   31. templatedoc,
        '   32. templatefilename,
        '   33. whereclause,
        '	34. ppsrep_key 

        If RepoTransComitted Then
            StartRepoTransaction()

        End If
        Dim tq As String = ""
        tq = "select reponame, submenu, repotype,  proc2do, procinfile, contents, canscreen, canfile, sl_cli, sl_staff, sl_sobj, sl_bydayofweek, sl_date, sl_daterange, sl_domain, sl_cats, sl_location, sl_pgms, sl_assess, sl_planf, sl_filldates, "
        tq = tq + "sl_defdaterange, query2run, orderedby, security, sl_audit, nameofdatefield, dbf2repo, isnull(frxfile,'') as frxfile, isnull(frtfile,'') as frtfile, sl_signdoc,templatedoc,templatefilename,whereclause, ppsrep_key from ppsrepo order by reponame"
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daRepo)
        Try
            RepoCmd.CommandText = tq
            daRepo.SelectCommand = RepoCmd
            daRepo.Fill(dsRepo, "repos")
            daRepo.InsertCommand = cb.GetInsertCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access PPSREPO table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PPSREPO")
        End Try
        Try
            daRepo.UpdateCommand = cb.GetUpdateCommand()
        Catch ex2 As Exception
            tq = "UPDATE PPSREPO SET REPONAME =?, SUBMENU =?, REPOTYPE =?,  PROC2DO =?, PROCINFILE =?, CONTENTS =?, CANSCREEN =?, CANFILE =?,  SL_CLI =?, SL_STAFF =?, SL_SOBJ =?, SL_BYDAYOFWEEK =?, SL_DATE =?, SL_DATERANGE =?, SL_DOMAIN =?, SL_CATS =?, SL_LOCATION =?, SL_PGMS =?, SL_ASSESS =?, SL_PLANF =?, SL_FILLDATES =?, SL_DEFDATERANGE =?, QUERY2RUN =?, ORDEREDBY =?, SECURITY =?, SL_AUDIT =?, NAMEOFDATEFIELD =?, DBF2REPO =?, FRXFILE =?, FRTFILE =?, SL_SIGNDOC =?,templatedoc=?,templatefilename=?,whereclause=? WHERE PPSREP_KEY =?"
            daRepo.UpdateCommand = New OdbcCommand(tq, RepoConnection)
            '	0. REPONAME, 
            daRepo.UpdateCommand.Parameters.Add("@REPONAME", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(0).SourceColumn = "REPONAME"
            '	1. SUBMENU, 
            daRepo.UpdateCommand.Parameters.Add("@SUBMENU", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(1).SourceColumn = "SUBMENU"
            '	2. REPOTYPE,  
            daRepo.UpdateCommand.Parameters.Add("@REPOTYPE", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(2).SourceColumn = "REPOTYPE"
            '	3. PROC2DO, 
            daRepo.UpdateCommand.Parameters.Add("@PROC2DO", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(3).SourceColumn = "PROC2DO"
            '	4. PROCINFILE, 
            daRepo.UpdateCommand.Parameters.Add("@PROCINFILE", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(4).SourceColumn = "PROCINFILE"
            '	5. CONTENTS, 
            daRepo.UpdateCommand.Parameters.Add("@CONTENTS", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(5).SourceColumn = "CONTENTS"
            '	6. CANSCREEN, 
            daRepo.UpdateCommand.Parameters.Add("@CANSCREEN", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(6).SourceColumn = "CANSCREEN"
            '	7. CANFILE,  
            daRepo.UpdateCommand.Parameters.Add("@CANFILE", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(7).SourceColumn = "CANFILE"
            '	8. SL_CLI, 
            daRepo.UpdateCommand.Parameters.Add("@SL_CLI", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(8).SourceColumn = "SL_CLI"
            '	9. SL_STAFF, 
            daRepo.UpdateCommand.Parameters.Add("@SL_STAFF", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(9).SourceColumn = "SL_STAFF"
            '	10. SL_SOBJ, 
            daRepo.UpdateCommand.Parameters.Add("@SL_SOBJ", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(10).SourceColumn = "SL_SOBJ"
            '	11. SL_BYDAYOFWEEK, 
            daRepo.UpdateCommand.Parameters.Add("@SL_BYDAYOFWEEK", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(11).SourceColumn = "SL_BYDAYOFWEEK"
            '	12. SL_DATE, 
            daRepo.UpdateCommand.Parameters.Add("@SL_DATE", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(12).SourceColumn = "SL_DATE"
            '	13. SL_DATERANGE, 
            daRepo.UpdateCommand.Parameters.Add("@SL_DATERANGE", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(13).SourceColumn = "SL_DATERANGE"
            '	14. SL_DOMAIN, 
            daRepo.UpdateCommand.Parameters.Add("@SL_DOMAIN", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(14).SourceColumn = "SL_DOMAIN"
            '	15. SL_CATS, 
            daRepo.UpdateCommand.Parameters.Add("@SL_CATS", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(15).SourceColumn = "SL_CATS"
            '	16. SL_LOCATION, 
            daRepo.UpdateCommand.Parameters.Add("@SL_LOCATION", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(16).SourceColumn = "SL_LOCATION"
            '	17. SL_PGMS, 
            daRepo.UpdateCommand.Parameters.Add("@SL_PGMS", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(17).SourceColumn = "SL_PGMS"
            '	18. SL_ASSESS, 
            daRepo.UpdateCommand.Parameters.Add("@SL_ASSESS", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(18).SourceColumn = "SL_ASSESS"
            '	19. SL_PLANF, 
            daRepo.UpdateCommand.Parameters.Add("@SL_PLANF", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(19).SourceColumn = "SL_PLANF"
            '	20. SL_FILLDATES, 
            daRepo.UpdateCommand.Parameters.Add("@SL_FILLDATES", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(20).SourceColumn = "SL_FILLDATES"
            '	21. SL_DEFDATERANGE, 
            daRepo.UpdateCommand.Parameters.Add("@SL_DEFDATERANGE", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(21).SourceColumn = "SL_DEFDATERANGE"
            '	22. QUERY2RUN, 
            daRepo.UpdateCommand.Parameters.Add("@QUERY2RUN", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(22).SourceColumn = "QUERY2RUN"
            '	23. ORDEREDBY, 
            daRepo.UpdateCommand.Parameters.Add("@ORDEREDBY", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(23).SourceColumn = "ORDEREDBY"
            '	24. SECURITY, 
            daRepo.UpdateCommand.Parameters.Add("@SECURITY", OdbcType.Int)
            daRepo.UpdateCommand.Parameters(24).SourceColumn = "SECURITY"
            '	25. SL_AUDIT, 
            daRepo.UpdateCommand.Parameters.Add("@SL_AUDIT", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(25).SourceColumn = "SL_AUDIT"
            '	26. NAMEOFDATEFIELD, 
            daRepo.UpdateCommand.Parameters.Add("@NAMEOFDATEFIELD", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(26).SourceColumn = "NAMEOFDATEFIELD"
            '	27. DBF2REPO, 
            daRepo.UpdateCommand.Parameters.Add("@DBF2REPO", OdbcType.Image)
            daRepo.UpdateCommand.Parameters(27).SourceColumn = "DBF2REPO"
            '	28. FRXFILE, 
            daRepo.UpdateCommand.Parameters.Add("@FRXFILE", OdbcType.Image)
            daRepo.UpdateCommand.Parameters(28).SourceColumn = "FRXFILE"
            '	29. FRTFILE, 
            daRepo.UpdateCommand.Parameters.Add("@FRTFILE", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(29).SourceColumn = "FRTFILE"
            '   30. SL_SIGNDOC,
            daRepo.UpdateCommand.Parameters.Add("@SL_SIGNDOC", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(30).SourceColumn = "SL_SIGNDOC"
            '31. TEMPLATEDOC,
            daRepo.UpdateCommand.Parameters.Add("@TEMPLATEDOC", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(31).SourceColumn = "TEMPLATEDOC"
            '32. TEMPLATEFILENAME,
            daRepo.UpdateCommand.Parameters.Add("@TEMPLATEFILENAME", OdbcType.Bit)
            daRepo.UpdateCommand.Parameters(32).SourceColumn = "TEMPLATEFILENAME"
            '33. TEMPLATEFILENAME,
            daRepo.UpdateCommand.Parameters.Add("@WHERECLAUSE", OdbcType.Text)
            daRepo.UpdateCommand.Parameters(33).SourceColumn = "WHERECLAUSE"
            '	31. PPSREP_KEY 
            daRepo.UpdateCommand.Parameters.Add("@PPSREP_KEY", OdbcType.Int)
            daRepo.UpdateCommand.Parameters(34).SourceColumn = "PPSREP_KEY"
            daRepo.UpdateCommand.Transaction = daRepo.InsertCommand.Transaction
        End Try
        Try
            daRepo.DeleteCommand = cb.GetDeleteCommand
        Catch ex2 As Exception
            daRepo.DeleteCommand = New OdbcCommand("DELETE PPSREPO WHERE Repo_KEY = ?", RepoConnection)
            daRepo.DeleteCommand.Parameters.Add("@PPSREP_KEY", OdbcType.Int)
            daRepo.DeleteCommand.Parameters(0).Value = "PPSREP_KEY"
            daRepo.DeleteCommand.Transaction = daRepo.InsertCommand.Transaction
        End Try


        'Me.Text1.MaxLength = dsRepo.Tables(0).Rows(0)(1).length
        'me.text2.MaxLength=this.fiellength[3]
        'me.text3.MaxLength=this.fiellength[4]
        'me.text4.MaxLength=this.fiellength[5]
        'me.text5.MaxLength=this.fiellength[6]

    End Sub
    Private Function GetReportconn() As OdbcConnection
        Try
            RepoConnection.Open()
            RepoCmd = RepoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create TimeSlips Connection")
        End Try
        Return RepoConnection

    End Function
    Private Sub PerformLogicBindings()
        With oModiRepo
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .TextBox1.LostFocus, AddressOf ActionOn_TextBox1_LostFocus
            AddHandler .ComboBox1.SelectedIndexChanged, AddressOf ActionOn_ComboBox1_SelectedIndexChanged
            AddHandler .chkquery.Click, AddressOf ActionOn_ChkQuery_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .Button1.Click, AddressOf ActionOn_Button1_Click

        End With 'oModiRepo
    End Sub
    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim gotdata As Boolean = False
        Dim mcensusdat As Date
        Dim RptName As String = ""
        Dim AgencyName As String = ""
        Dim DSNname As String = ""
        Dim ConStr As String = ""

        With oModiRepo
            If dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2).toupper = "REPORT FORM" Then 'if upper(thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),3])="REPORT FORM"
                gotdata = True
                mcensusdat = #10/3/1998# '{^1998-10-03}
                RptName = .TextBox2.Text.Trim
                AgencyName = thisagency.Trim
                If "" = .Edit1.Text.Trim Then
                    MsgBox("No SQL statement was specified.  A SQL statement is required for reports of type Report Form. ", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    gotdata = False
                Else
                    DSNname = odbcservername.Trim
                    DSNname = DSNname.Replace(",", "_")
                    DSNname = DSNname.Replace("[", "_")
                    DSNname = DSNname.Replace("]", "_")
                    DSNname = DSNname.Replace("{", "_")
                    DSNname = DSNname.Replace("}", "_")
                    DSNname = DSNname.Replace("(", "_")
                    DSNname = DSNname.Replace(")", "_")
                    DSNname = DSNname.Replace(";", "_")
                    DSNname = DSNname.Replace("?", "_")
                    DSNname = DSNname.Replace("*", "_")
                    DSNname = DSNname.Replace("=", "_")
                    DSNname = DSNname.Replace("!", "_")
                    DSNname = DSNname.Replace("@", "_")
                    DSNname = DSNname.Replace("\", "_")
                    DSNname = DSNname.Replace("/", "_")
                    Dim ConnectionMade As Boolean = False
                    ConStr = "dsn=" + DSNname + ";uid=" + odbcusername.Trim + ";pwd=" + loginpass.Trim + ";database=" + odbcdatabase.Trim
                    Dim hdl As New OdbcConnection(ConStr)
                    Dim hdlCmd As OdbcCommand
                    Dim dahdl As New OdbcDataAdapter
                    Dim dshdl As New DataSet
                    'hdl = SQLSTRINGCONNECT(ConStr)
                    Try
                        hdl.Open()
                        hdlCmd = hdl.CreateCommand
                        ConnectionMade = True
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create hdl Connection")
                        gotdata = False
                    End Try

                    If ConnectionMade Then 'If hdl > 0 Then
                        'wc = sqlsetprop(hdl, 'asynchronous', .F.)
                        'wc = sqlsetprop(hdl, 'batchmode', .t.)
                        'wc2 = sqlexec(hdl, 'use '+trim(odbcdatabase))
                        'wc3 = sqlexec(hdl, thisform.edit1.value + Trim(" " + thisform.edit2.Value))
                        Dim wc As String = .Edit1.Text.Trim + (" " + .Edit2.Text).Trim
                        Try
                            hdlCmd.CommandText = wc
                            dahdl.SelectCommand = hdlCmd
                            dahdl.Fill(dshdl, "hdl")
                            'wc = cursorsetprop("UseMemoSize", 30)
                            'wc=cursorsetprop("FetchMemo",.t.)
                        Catch ex As Exception
                            MsgBox("The SQL statement returned an error code. " + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + .Edit1.Text.Trim + (" " + .Edit2.Text).Trim, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                            'strtofile(thisform.edit1.value, "badquery")
                            'strtofile(Message(), "sqlerror")
                            gotdata = False
                        End Try
                    End If
                    dropconn(hdl) 'wc6 = sqldisconnect(hdl)
                    '    If gotdata Then
                    '        If timedmessage("Create/Modify this Report?", 36) = 6 Then
                    '            dimension thisform.gsel1.beforeimage[alen(thisform.gsel1.dataray,1),alen(thisform.gsel1.dataray,2)]
                    '            acopy(thisform.gsel1.dataray, thisform.gsel1.beforeimage)
                    '            thisform.nowingsel=.t.
                    '            thisform.livegsel = thisform.gsel1
                    '            formtomodify= addbs(trim(progpath))+trim(thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),4])
                    '            If thisform.hasfrxfields Then
                    '                if ""<>thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),29] .and. ""<>thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),30]
                    '                    formtomodify= addbs(sys(2023))+trim(thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),4])
                    '                    Erase formtomodify + ".frx"
                    '                    Erase formtomodify + ".frt"
                    '                    strtofile(thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),29],formtomodify+".frx")
                    '                    strtofile(thisform.gsel1.dataray[max(thisform.gsel1.list.ListIndex,1),30],formtomodify+".frt")
                    '                End If
                    '            End If
                    '            push menu _MSYSMENU
                    '            set sysmenu to default
                    '            set help off
                    '            set sysmenu to _MFILE, _MEDIT, _MVIEW, _MTOOLS, _MREPORT, _MWINDOW
                    '            if ""<>alias()
                    '                copy To (addbs(trim(sys(2023)))+"Work.DBF")
                    '                use(addbs(Trim(sys(2023))) + "Work.DBF")
                    '            End If
                    '            holdreson=set("RESOURCE")
                    '            holdresfil=set("RESOURCE",1)
                    '            If isfile(addbs(Trim(progpath)) + "reportuser.dbf") Then
                    '                set resource to reportuser.dbf
                    '                set Resource on
                    '            Else
                    '                timedmessage("Unable to locate resource file " + addbs(Trim(progpath)) + "reportuser.dbf")
                    '            End If
                    '            mbegindate=date()
                    '            nbf=date()-1
                    '            nra=date()
                    '            modify Report (formtomodify) noenvironment
                    '            set Resource off
                    '            '*set Resource to
                    '            '*set Resource &holdreson
                    '            Close(Data)
                    '            If thisform.hasfrxfields.and.isfile(Trim(formtomodify) + ".FRX") Then
                    '                binstr = filetostr(Trim(formtomodify) + ".FRX")
                    '                ct = Len(binstr)
                    '                hexresult = Space((ct * 2) + 2)
                    '                retval=bin2hex(@binstr,@hexresult,ct)
                    '                thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),29]=hexresult
                    '                release(binstr, hexresult, ct)
                    '                binstr = filetostr(Trim(formtomodify) + ".FRT")
                    '                ct = Len(binstr)
                    '                hexresult = Space((ct * 2) + 2)
                    '                retval=bin2hex(@binstr,@hexresult,ct)
                    '                thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),30]=hexresult
                    '                thisform.gsel1.postedits()
                    '                Erase (formtomodify + ".frx")
                    '                Erase (formtomodify + ".frt")
                    '            End If
                    '            Erase (addbs(Trim(sys(2023))) + "Work.DBF")
                    '            pop menu _MSYSMENU
                    '        End If
                    '    End If
                End If
                'dodefault()
                'thisform.enabler(.t.)
            End If
            dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            Enabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oModiRepo

        inedit = 1

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        MsgBox("cusBehaviorModiRepo.ActionOn_Gsel1_Options_Click, need to show Import Report container", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Developer TODO note:")
        'do form repoimpexp
        'Dim RepoImpExpForm As RepoImpExp
        'RepoImpExpForm.ShowDialog()

    End Sub 'ActionOn_g1Options_Click

    Friend Sub ActionOn_TextBox1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oModiRepo
            If .TextBox1.Text.Trim.ToUpper = "REPORT FORM" Then
                .CheckBox1.CheckState = CheckState.Checked
                .CheckBox3.CheckState = CheckState.Checked
            End If
        End With 'oModiRepo

    End Sub 'ActionOnTextBox1_LostFocus

    Friend Sub ActionOn_ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oModiRepo
            If .ComboBox1.SelectedIndex >= 0 Then
                dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = defdateranges(.ComboBox1.SelectedIndex) 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),22]=thisform.defdateranges[1,this.listindex]
            Else
                dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = ""
            End If
        End With 'oModiRepo

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOn_ChkQuery_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim DSNname As String = odbcservername.Trim
        DSNname = DSNname.Replace(",", "_")
        DSNname = DSNname.Replace("[", "_")
        DSNname = DSNname.Replace("]", "_")
        DSNname = DSNname.Replace("{", "_")
        DSNname = DSNname.Replace("}", "_")
        DSNname = DSNname.Replace("(", "_")
        DSNname = DSNname.Replace(")", "_")
        DSNname = DSNname.Replace(";", "_")
        DSNname = DSNname.Replace("?", "_")
        DSNname = DSNname.Replace("*", "_")
        DSNname = DSNname.Replace("=", "_")
        DSNname = DSNname.Replace("!", "_")
        DSNname = DSNname.Replace("@", "_")
        DSNname = DSNname.Replace("\", "_")
        DSNname = DSNname.Replace("/", "_")
        Dim ConnectionMade As Boolean = False
        Dim ConStr As String = "dsn=" + DSNname + ";uid=" + odbcusername.Trim + ";pwd=" + loginpass.Trim + ";database=" + odbcdatabase.Trim
        Dim hdl As New OdbcConnection(ConStr)
        Dim hdlCmd As OdbcCommand
        Dim dahdl As New OdbcDataAdapter
        Dim dshdl As New DataSet
        'hdl = SQLSTRINGCONNECT(ConStr)
        Try
            hdl.Open()
            hdlCmd = hdl.CreateCommand
            ConnectionMade = True
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create hdl Connection")
        End Try

        With oModiRepo
            If ConnectionMade Then 'If hdl > 0 Then
                'wc = sqlsetprop(hdl, 'asynchronous', .F.)
                'wc = sqlsetprop(hdl, 'batchmode', .t.)
                'wc2 = sqlexec(hdl, 'use '+trim(odbcdatabase))
                'wc3 = sqlexec(hdl, thisform.edit1.value + Trim(" " + thisform.edit2.Value))
                Dim wc As String = .Edit1.Text.Trim
                If wc.ToUpper.IndexOf("WHERE 0=0") >= 0 Then
                    wc = wc.Replace("0=0", .HTextBox1.Text.Trim)
                Else
                    wc = wc + (" " + .Edit2.Text).Trim
                End If
                If wc.IndexOf("'PPSORDERBY'") >= 0 Then
                    wc = wc.Replace("'PPSORDERBY'", .Edit2.Text.Trim)
                Else
                    wc = wc + (" " + .Edit2.Text).Trim
                End If
                Try
                    hdlCmd.CommandText = wc
                    dahdl.SelectCommand = hdlCmd
                    dahdl.Fill(dshdl, "hdl")
                    MsgBox("The SQL statement returned no errors. ", MsgBoxStyle.OkOnly + MsgBoxStyle.Information)
                    'wc = cursorsetprop("UseMemoSize", 30)
                    'wc=cursorsetprop("FetchMemo",.t.)
                Catch ex As Exception
                    MsgBox("The SQL statement returned an error code. " + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + .Edit1.Text.Trim + (" " + .Edit2.Text).Trim, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    'strtofile(thisform.edit1.value, "badquery")
                    'strtofile(Message(), "sqlerror")
                End Try
            End If
        End With 'oModiRepo
        dropconn(hdl) 'wc6 = sqldisconnect(hdl)

    End Sub 'ActionOnChkQuery_Click

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oModiRepo
            inedit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsRepo.Tables(0)).EndCurrentEdit()
                .BindingContext(dsRepo.Tables(0)).Position = .BindingContext(dsRepo.Tables(0)).Count - 1
                .BindingContext(dsRepo.Tables(0)).AddNew()
                .BindingContext(dsRepo.Tables(0)).Position = .BindingContext(dsRepo.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsRepo.Tables(0)).Position
                dsRepo.Tables(0).Rows(NewRowDex)(0) = "" '	0. reponame, 
                dsRepo.Tables(0).Rows(NewRowDex)(1) = "" '	1. submenu, 
                dsRepo.Tables(0).Rows(NewRowDex)(2) = "" '	2. repotype,  
                dsRepo.Tables(0).Rows(NewRowDex)(3) = "" '	3. proc2do, 
                dsRepo.Tables(0).Rows(NewRowDex)(4) = "" '	4. procinfile, 
                dsRepo.Tables(0).Rows(NewRowDex)(5) = "" '	5. contents, 
                dsRepo.Tables(0).Rows(NewRowDex)(6) = 0 '	6. canscreen, 
                dsRepo.Tables(0).Rows(NewRowDex)(7) = 0 '	7. canfile,  
                dsRepo.Tables(0).Rows(NewRowDex)(8) = 0 '	8. sl_cli, 
                dsRepo.Tables(0).Rows(NewRowDex)(9) = 0 '	9. sl_staff, 
                dsRepo.Tables(0).Rows(NewRowDex)(10) = 0 '	10. sl_sobj, 
                dsRepo.Tables(0).Rows(NewRowDex)(11) = 0 '	11. sl_bydayofweek, 
                dsRepo.Tables(0).Rows(NewRowDex)(12) = 0 '	12. sl_date, 
                dsRepo.Tables(0).Rows(NewRowDex)(13) = 0 '	13. sl_daterange, 
                dsRepo.Tables(0).Rows(NewRowDex)(14) = 0 '	14. sl_domain, 
                dsRepo.Tables(0).Rows(NewRowDex)(15) = 0 '	15. sl_cats, 
                dsRepo.Tables(0).Rows(NewRowDex)(16) = 0 '	16. sl_location, 
                dsRepo.Tables(0).Rows(NewRowDex)(17) = 0 '	17. sl_pgms, 
                dsRepo.Tables(0).Rows(NewRowDex)(18) = 0 '	18. sl_assess, 
                dsRepo.Tables(0).Rows(NewRowDex)(19) = 0 '	19. sl_planf, 
                dsRepo.Tables(0).Rows(NewRowDex)(20) = 0 '	20. sl_filldates, 
                dsRepo.Tables(0).Rows(NewRowDex)(21) = 0 '	21. sl_defdaterange, 
                dsRepo.Tables(0).Rows(NewRowDex)(22) = "" '	22. query2run, 
                dsRepo.Tables(0).Rows(NewRowDex)(23) = "" '	23. orderedby, 
                dsRepo.Tables(0).Rows(NewRowDex)(24) = 0 '	24. security, 
                dsRepo.Tables(0).Rows(NewRowDex)(25) = 0 '	25. sl_audit, 
                dsRepo.Tables(0).Rows(NewRowDex)(26) = "" '	26. nameofdatefield, 
                dsRepo.Tables(0).Rows(NewRowDex)(27) = "" '	27. dbf2repo, 
                dsRepo.Tables(0).Rows(NewRowDex)(28) = "" '	28. frxfile, 
                dsRepo.Tables(0).Rows(NewRowDex)(29) = "" '	29. frtfile, 
                dsRepo.Tables(0).Rows(NewRowDex)(30) = 0 '   30. sl_signdoc,
                dsRepo.Tables(0).Rows(NewRowDex)(31) = ""
                dsRepo.Tables(0).Rows(NewRowDex)(32) = ""
                dsRepo.Tables(0).Rows(NewRowDex)(33) = ""
                dsRepo.Tables(0).Rows(NewRowDex)(34) = -1 '	31. ppsrep_key 

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsRepo.Tables(0)).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(34) = GetaKey("PPSREPO")
            Catch ex As Exception

            End Try
            Enabler(True)
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oModiRepo

    End Sub 'ActionOn_g1Insert_Click
    Private Sub Enabler(ByRef param As Boolean)
        With oModiRepo
            .Button1.Enabled = param
            .Text1.Enabled = param
            .TextBox1.Enabled = param
            .TextBox2.Enabled = param
            .TextBox3.Enabled = param
            .TextBox4.Enabled = param
            '.Edit1.Enabled = param
            '.Edit2.Enabled = param
            '.HTextBox1.Enabled = param
            .DateTimePicker1.Enabled = param
            .DateTimePicker2.Enabled = param
            .ComboBox1.Enabled = param
            .CheckBox1.Enabled = param
            '.CheckBox2.Enabled = param
            .CheckBox3.Enabled = param
            .CheckBox4.Enabled = param
            .CheckBox5.Enabled = param
            .CheckBox6.Enabled = param
            .CheckBox7.Enabled = param
            .CheckBox8.Enabled = param
            .CheckBox9.Enabled = param
            .CheckBox10.Enabled = param
            .CheckBox11.Enabled = param
            .CheckBox12.Enabled = param
            .CheckBox13.Enabled = param
            .CheckBox14.Enabled = param
            .CheckBox15.Enabled = param
            .CheckBox16.Enabled = param
            .CheckBox17.Enabled = param
            .CheckBox18.Enabled = param
            .CheckBox19.Enabled = param
            .CheckBox20.Enabled = param
            .CheckBox21.Enabled = param
            .NumericUpDown1.Enabled = param
            If param Then
                .Edit1.ReadOnly = False
                .Edit1.BackColor = ActiveBackColor
                .Edit1.ForeColor = ActiveForeColor
                .Edit2.ReadOnly = False
                .Edit2.BackColor = ActiveBackColor
                .Edit2.ForeColor = ActiveForeColor
                .HTextBox1.ReadOnly = False
                .HTextBox1.BackColor = ActiveBackColor
                .HTextBox1.ForeColor = ActiveForeColor
                .GSel1.DataGrid.ReadOnly = True
                .GSel1.DataGrid.AllowNavigation = True
            Else
                .Edit1.ReadOnly = True
                .Edit1.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.ReadOnly = True
                .Edit2.BackColor = DisabledBackColor
                .Edit2.ForeColor = DisabledForeColor
                .HTextBox1.ReadOnly = True
                .HTextBox1.BackColor = DisabledBackColor
                .HTextBox1.ForeColor = DisabledForeColor
                .GSel1.DataGrid.ReadOnly = False
                .GSel1.DataGrid.AllowNavigation = False
            End If
        End With 'oModiRepo

    End Sub

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oModiRepo
            .BindingContext(dsRepo.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daRepo.Update(dsRepo.Tables(0))
        End With 'oModiRepo

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oModiRepo
            dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daRepo.Update(dsRepo.Tables(0))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOptions.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("ppsrepo", "Insert")
            .GSel1.gEdit.Enabled = permitted("ppsrepo", "Update")
            .GSel1.gDelete.Enabled = permitted("ppsrepo", "Delete")
        End With 'oModiRepo

        Enabler(False)
        inedit = False

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oModiRepo
            .BindingContext(dsRepo.Tables(0)).CancelCurrentEdit()
            dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsRepo.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOptions.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("ppsrepo", "Insert")
            .GSel1.gEdit.Enabled = permitted("ppsrepo", "Update")
            .GSel1.gDelete.Enabled = permitted("ppsrepo", "Delete")
        End With 'oModiRepo

        Enabler(False)
        inedit = False

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oModiRepo.BindingContext(dsRepo.Tables(0)).EndCurrentEdit()
            daRepo.Update(dsRepo.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            RepoTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsRepo.Tables(0).Rows(oModiRepo.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(RepoConnection)
        dsRepo.Clear()
        LoadReports()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oModiRepo.BindingContext(dsRepo.Tables(0)).EndCurrentEdit()
            daRepo.Update(dsRepo.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            RepoTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        dsRepo.Clear()
        dsRepo.Dispose()
        dsRepo = Nothing
        daRepo.Dispose()
        daRepo = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        RepoTrans.Rollback()
        dsRepo.Clear()
        dsRepo.Dispose()
        dsRepo = Nothing
        daRepo.Dispose()
        daRepo = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim GotWord As Boolean = True
        Dim sErr As String

        With oModiRepo
            If dsRepo.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(31).length = 0 Then ' Is Nothing Then
                'create blank template
                Try
                    Dim wdApp As Object = CreateObject("Word.Application")
                    With wdApp
                        'svWordSavePropertiesPrompt = .Options.SavePropertiesPrompt  ' JMT-20050215
                        '.Options.SavePropertiesPrompt = 0  ' False  ' JMT-20050215
                        .Visible = True
                        .WindowState = 1 'wdWindowStateMaximize
                        .documents.add()
                        .ActiveDocument.SaveAs(Path.GetTempPath + Chr(34) + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32) + Chr(34))
                        Dim WordUpForm As New WordUp
                        WordUpForm.ShowDialog()
                        Try
                            .documents.Save()
                            .Application.Quit()
                        Catch ex As Exception
                        End Try
                        Try
                            dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = GetFileContents(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), sErr)
                            'Dim tmpByt() As Byte = GetFileContents(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), sErr)
                            'Dim yr As Integer
                            'For yr = 0 To tmpByt.GetUpperBound(0)
                            '    dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) + tmpByt(yr)
                            'Next
                        Catch ex As Exception
                            Dim i As Integer
                            Dim a As String = " "
                            For i = 1 To 20000
                                a = a + " "
                            Next
                            sErr = ""
                            dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = GetFileContents(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), sErr)
                        End Try
                        'NohiBits(dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31), dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31).length)
                        If sErr = "" Then
                            'Debug.WriteLine("File Saved!")
                        Else
                            MsgBox("Error Saving File: " & sErr, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End If
                        Kill(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32))
                        wdApp = ""
                        wdApp.dispose()
                    End With
                Catch ex As Exception
                    GotWord = False
                End Try
            Else
                'StrToFile(dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31), Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), eIOtype.Create, False)
                Dim SaveName As String = Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(32)
                Dim oFileStream As System.IO.FileStream
                oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
                oFileStream.Write(dsRepo.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(31), 0, dsRepo.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(31).length - 1)
                oFileStream.Close()

                Try
                    Dim wdApp As Object = CreateObject("Word.Application")
                    With wdApp
                        'svWordSavePropertiesPrompt = .Options.SavePropertiesPrompt  ' JMT-20050215
                        '.Options.SavePropertiesPrompt = 0  ' False  ' JMT-20050215
                        .Visible = True
                        .WindowState = 1 'wdWindowStateMaximize
                        .Documents.Open(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32))
                        .ActiveWindow.View.ShowFieldCodes = 1
                        Dim WordUpForm As New WordUp
                        WordUpForm.ShowDialog()
                        Try
                            .ActiveDocument.Save()
                            .Application.Quit()
                        Catch ex As Exception
                        End Try
                        'End If
                        Try
                            dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = GetFileContents(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), sErr)
                        Catch ex As Exception
                            Dim i As Integer
                            Dim a As String = " "
                            For i = 1 To 20000
                                a = a + " "
                            Next
                            sErr = ""
                            dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = GetFileContents(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32), sErr)
                        End Try
                        'NohiBits(dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31), dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31).length)
                        Kill(Path.GetTempPath + dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(32))
                        If sErr = "" Then
                            'Debug.WriteLine("File Saved!")
                        Else
                            MsgBox("Error Saving File: " & sErr, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End If
                        wdApp = ""
                        wdApp.dispose()
                    End With
                Catch ex As Exception
                    GotWord = False
                End Try
            End If
            'If dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31).length = 0 Then 'System.DBNull.Value Then
            '    dsRepo.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(31) = 0x
            'End If
            dsRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daRepo.Update(dsRepo.Tables(0))
        End With 'oModiRepo

    End Sub 'ActionOnButton1_Click


End Class
