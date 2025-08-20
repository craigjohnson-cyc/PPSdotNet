Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorMasterPlanFolder

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oMPF As cntMasterPlanFolder


    'Inherits gForm.gForm
    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    'Data Adapters
    Friend daMPF As New OdbcDataAdapter
    Friend daMPFelements As New OdbcDataAdapter

    'Data Sets
    Friend dsMPF As New DataSet
    Friend dsMPFelements As New DataSet

    'Connections
    Private MPFConnection As New OdbcConnection(strconn)
    Private MPFelementsConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private MPFCmd As OdbcCommand
    Private MPFelementsCmd As OdbcCommand
    Private MPFInsertCmd As OdbcCommand
    Private MPFUpdateCommand As OdbcCommand
    Private MPFDeleteCommand As OdbcCommand
    Private MPFelementsInsertCommand As OdbcCommand
    Private MPFelementsUpdateCommand As OdbcCommand
    Private MPFelementsDeleteCommand As OdbcCommand

    'ODBC Transactions
    Private MPFTrans As OdbcTransaction
    Private MPFelementsTrans As OdbcTransaction

    'Transaction Flags
    Private MPFelementsTransCommitted As Boolean
    Private MPFTransCommitted As Boolean

    Private AllStaffTable As New DataTable
    Private AllAssessTable As New DataTable

    Private inEdit As Boolean
    Private CanInsertMPF As Boolean
    Private CanEditMPF As Boolean
    Private CanDeleteMPF As Boolean
    Private CanInsertMPFelements As Boolean
    Private CanEditMPFelements As Boolean
    Private CanDeleteMPFelements As Boolean
    Private Canceling As Boolean = False

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnMasterPlanFolder_Load(ByRef oCtrl As cntMasterPlanFolder, ByRef oForm As PPSDotNet.Form1)

        oMPF = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                SetCombos()
                LoadMPFdata()
                GetMPFelementData()

                'Initial load, format container
                '------------------------------
                FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsMPF.Clear()
                dsMPFelements.Clear()

                'Load Data
                '---------
                LoadMPFdata()
                GetMPFelementData()

            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            StartMPFTransaction()
            StartMPFelementTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If


        '.ShowDialog()
        oMPF.Visible = True
        oMPF.btnSpellChkr.Enabled = False
        

    End Sub 'ActionOnMasterPlanFolder_Load

    Private Sub PerformLogicBindings()
        With oMPF
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .btnApply.Click, AddressOf ActionOnApplyClick
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .Combo1.SelectedIndexChanged, AddressOf ActionOnCombo1_SelectedIndexChanged
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .Combo4.SelectedIndexChanged, AddressOf ActionOn_Combo4_SelectedIndexChanged
            AddHandler .Text2.GotFocus, AddressOf ActionOn_Text2_GotFocus
            AddHandler .edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Pickfly1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oMPF
    End Sub

    Private Sub FormatContainer()

        With oMPF
            .Visible = False
            'origHeight = .Height
            'origWidth = .Width
            '.origHeight = .ClientSize.Height
            '.origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0
            'ResizeMe2(oMPF)

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next

            'Every,As Necessary,Once
            .Combo2.Items.Add("Every")
            .Combo2.Items.Add("As Necessary")
            .Combo2.Items.Add("Once")
            'Months,Days
            .Combo3.Items.Add("Months")
            .Combo3.Items.Add("Days")
            'Discipline
            Dim daStuff As New OdbcDataAdapter
            Dim dsStuff As New DataSet
            Dim StuffCmd As New OdbcCommand
            Dim StuffConn As New OdbcConnection(strconn)
            Try
                StuffConn.Open()
                StuffCmd = StuffConn.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
            Dim wc As String = "select * from piklist where fieldd='DISCIPLINE'"
            Try
                StuffCmd.CommandText = wc
                daStuff.SelectCommand = StuffCmd
                daStuff.Fill(dsStuff, "discipline")
            Catch ex As Exception
                MsgBox("Error: Unable to access PikList table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PikList")
            End Try
            If dsStuff.Tables("discipline").Rows.Count > 0 Then
                .Pickfly1.Items.Add(dsStuff.Tables("discipline").Rows(0)(0))
            End If
            dropconn(StuffConn)
            dsStuff.Clear()
            dsStuff.Dispose()
            dsStuff = Nothing
            daStuff.Dispose()
            daStuff = Nothing
            AllAssessTable.Columns.Add("title")
            AllAssessTable.Columns.Add("assessment_key")
            For r = 0 To allAssess.GetUpperBound(0)
                AllAssessTable.Rows.Add(New Object() {allAssess(r).Assessment, allAssess(r).AssessKey})
            Next



            MPFelementsTransCommitted = True
            MPFTransCommitted = True
            CanInsertMPF = permitted("MPF", "Insert")
            CanEditMPF = permitted("MPF", "Update")
            CanDeleteMPF = permitted("MPF", "Delete")

            CanInsertMPFelements = permitted("mpfelements", "Insert")
            CanEditMPFelements = permitted("mpfelements", "Update")
            CanDeleteMPFelements = permitted("mpfelements", "Delete")

            .Gsel1.DataGrid.DataSource = dsMPF
            .Gsel1.DataGrid.DataMember = "MPF"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "MPF"
            Dim myDataCol As New DataGridTextBoxColumn
            '0. mpfname, 
            '1. mpf_key

            FormatGsel("MPF", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Master Plan Folder Name"
                    .MappingName = "mpfname"
                    .Width = 0.9 * oMPF.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oMPF.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = CanInsertMPF
            .Gsel1.gEdit.Enabled = CanEditMPF
            .Gsel1.gDelete.Enabled = CanDeleteMPF
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False



            .Gsel2.DataGrid.DataSource = dsMPFelements
            .Gsel2.DataGrid.DataMember = "MPFelements"
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "MPFelements"
            Dim myDataCol2 As New DataGridTextBoxColumn
            '  0. objno, 
            '  1. mpfelements.title, 
            '  2. objective, 
            '  3. cyclemon, 
            '  4. cycleday, 
            '  5. notes, 
            '  6. discipline, 
            '  7. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, 
            '  8. comptype, 
            '  9. daycomp, 
            ' 10. resp_key, 
            ' 11. mpfelements.assessment_key, 
            ' 12. elem_key 

            FormatGsel("MPFelements", .GSel2)

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = 0.15 * oMPF.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Objective Title"
                    .MappingName = "title"
                    .Width = 0.75 * oMPF.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol2)
                oMPF.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = False
            .Gsel2.gInsert.Enabled = CanInsertMPF
            .Gsel2.gEdit.Enabled = CanEditMPF
            .Gsel2.gDelete.Enabled = CanDeleteMPF
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            'set up datagrids and databindings here

            .Text1.DataBindings.Add("Text", dsMPFelements, "MPFelements.objno") '  0. objno,
            .Text2.DataBindings.Add("Text", dsMPFelements, "MPFelements.title") '  1. mpfelements.title,
            .edit1.DataBindings.Add("Text", dsMPFelements, "MPFelements.objective") '  2. objective, 
            .Text3.DataBindings.Add("Text", dsMPFelements, "MPFelements.daycomp") '  9. daycomp,
            '  3. cyclemon, 
            '  4. cycleday, 
            .edit2.DataBindings.Add("Text", dsMPFelements, "MPFelements.notes") '  5. notes, 
            .Pickfly1.DataBindings.Add("Text", dsMPFelements, "MPFelements.discipline") '  6. discipline, 
            '  7. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, 
            '  8. comptype, 
            ' 10. resp_key, 
            .Combo1.DataSource = AllStaffTable
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"
            ' 11. mpfelements.assessment_key, 
            .Combo4.DataSource = AllAssessTable
            .Combo4.DisplayMember = "title"
            .Combo4.ValueMember = "assessment_key"
            ' 12. elem_key 

            '.edit1.controlsource = "thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),3]"
            '.edit2.controlsource = "thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),6]"
            '.pickfly1.controlsource = "thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),7]"
            If dsMPF.Tables(0).Rows.Count >= 0 Then
                .Gsel1.DataGrid.CurrentRowIndex = 0
            End If
            If dsMPFelements.Tables(0).Rows.Count >= 0 Then
                .Gsel2.DataGrid.CurrentRowIndex = 0
            End If
        End With 'oMPF

    End Sub
    Private Sub StartMPFTransaction()
        GetMPFconnection()
        MPFTrans = MPFConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        MPFCmd.Transaction = MPFTrans
        MPFTransCommitted = False
    End Sub
    Private Sub LoadMPFdata()
        If MPFTransCommitted Then
            StartMPFTransaction()
        End If
        Dim tq As String = "select mpfname, mpf_key from mpf order by mpfname"
        '0. mpfname, 
        '1. mpf_key
        Try
            MPFCmd.CommandText = tq
            daMPF.SelectCommand = MPFCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daMPF)
            daMPF.Fill(dsMPF, "MPF")
            Try
                daMPF.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build MPF Insert command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
            Try
                daMPF.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build MPF Update command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
            Try
                daMPF.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build MPF Delete command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access MPF table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select MPF")
        End Try

    End Sub
    Private Sub StartMPFelementTransaction()
        GetMPFelementConnection()
        MPFelementsTrans = MPFelementsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        MPFelementsCmd.Transaction = MPFelementsTrans
        MPFelementsTransCommitted = False

    End Sub
    Private Sub GetMPFelementData()
        If MPFelementsTransCommitted Then
            StartMPFelementTransaction()
        End If
        '  0. objno, 
        '  1. mpfelements.title, 
        '  2. objective, 
        '  3. cyclemon, 
        '  4. cycleday, 
        '  5. notes, 
        '  6. discipline, 
        '  7. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, 
        '  8. comptype, 
        '  9. daycomp, 
        ' 10. resp_key, 
        ' 11. mpfelements.assessment_key, 
        ' 12. elem_key 

        Dim MPFrow As Integer = IIf(oMPF.Gsel1.DataGrid.CurrentRowIndex >= 0, _
                                    oMPF.Gsel1.DataGrid.CurrentRowIndex, _
                                    0)
        Dim tq As String = "Select objno, mpfelements.title, objective, cyclemon, cycleday, notes, discipline, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, comptype, daycomp, resp_key, mpfelements.assessment_key,"
        tq = tq + "elem_key from mpfelements left outer join staff on mpfelements.resp_key=staff.staff_key left outer join assessments on mpfelements.assessment_key=assessments.assessment_key where mpfelements.mpf_key="
        tq = tq + dsMPF.Tables(0).Rows(MPFrow)(1).ToString.Trim + " order by objno"
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daMPFelements)
        Try
            MPFelementsCmd.CommandText = tq
            daMPFelements.SelectCommand = MPFelementsCmd
            daMPFelements.Fill(dsMPFelements, "MPFelements")
            Try
                daMPFelements.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build Assess_MPFelements Insert command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
            Try
                daMPFelements.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE MPFELEMENTS SET OBJNO=?, TITLE=?, OBJECTIVE=?, CYCLEMON=?, CYCLEDAY=?, NOTES=?, DISCIPLINE=?, COMPTYPE=?, DAYCOMP=?, RESP_KEY=?, ASSESSMENT_KEY=? WHERE ELEM_KEY=? "
                daMPFelements.UpdateCommand = New OdbcCommand(tq, MPFelementsConnection)
                '  0. OBJNO, 
                daMPFelements.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                daMPFelements.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                '  1. MPFELEMENTS.TITLE, 
                daMPFelements.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daMPFelements.UpdateCommand.Parameters(1).SourceColumn = "TITLE"
                '  2. OBJECTIVE, 
                daMPFelements.UpdateCommand.Parameters.Add("@OBJECTIVE", OdbcType.Char)
                daMPFelements.UpdateCommand.Parameters(2).SourceColumn = "OBJECTIVE"
                '  3. CYCLEMON, 
                daMPFelements.UpdateCommand.Parameters.Add("@CYCLEMON", OdbcType.Real)
                daMPFelements.UpdateCommand.Parameters(3).SourceColumn = "CYCLEMON"
                '  4. CYCLEDAY, 
                daMPFelements.UpdateCommand.Parameters.Add("@CYCLEDAY", OdbcType.Real)
                daMPFelements.UpdateCommand.Parameters(4).SourceColumn = "CYCLEDAY"
                '  5. NOTES, 
                daMPFelements.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daMPFelements.UpdateCommand.Parameters(5).SourceColumn = "NOTES"
                '  6. DISCIPLINE, 
                daMPFelements.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daMPFelements.UpdateCommand.Parameters(6).SourceColumn = "DISCIPLINE"
                '  8. COMPTYPE, 
                daMPFelements.UpdateCommand.Parameters.Add("@COMPTYPE", OdbcType.Char)
                daMPFelements.UpdateCommand.Parameters(7).SourceColumn = "COMPTYPE"
                '  9. DAYCOMP, 
                daMPFelements.UpdateCommand.Parameters.Add("@DAYCOMP", OdbcType.SmallInt)
                daMPFelements.UpdateCommand.Parameters(8).SourceColumn = "DAYCOMP"
                ' 10. RESP_KEY, 
                daMPFelements.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daMPFelements.UpdateCommand.Parameters(9).SourceColumn = "RESP_KEY"
                ' 11. MPFELEMENTS.ASSESSMENT_KEY, 
                daMPFelements.UpdateCommand.Parameters.Add("@ASSESSMENT_KEY", OdbcType.Int)
                daMPFelements.UpdateCommand.Parameters(10).SourceColumn = "ASSESSMENT_KEY"
                ' 12. ELEM_KEY 
                daMPFelements.UpdateCommand.Parameters.Add("@ELEM_KEY", OdbcType.Int)
                daMPFelements.UpdateCommand.Parameters(11).SourceColumn = "ELEM_KEY"
                daMPFelements.UpdateCommand.Transaction = daMPFelements.InsertCommand.Transaction
            End Try
            Try
                daMPFelements.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daMPFelements.DeleteCommand = New OdbcCommand("DELETE MPFELEMENTS WHERE ELEM_KEY = ?", MPFelementsConnection)
                daMPFelements.DeleteCommand.Parameters.Add("@ELEM_KEY", OdbcType.Int)
                daMPFelements.DeleteCommand.Parameters(0).Value = "ELEM_KEY"
                daMPFelements.DeleteCommand.Transaction = daMPFelements.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
        End Try
    End Sub
    Private Sub SetCombos()
        If Not Canceling Then
            With oMPF
                ' 10. resp_key, 
                Dim z As Integer
                .Combo1.Text = ""
                .Combo4.Text = ""
                Dim WhichRow As Integer = IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0)
                If dsMPFelements.Tables(0).Rows.Count > 0 Then
                    If Not dsMPFelements.Tables(0).Rows(WhichRow)(10) = 0 Then
                        For z = 0 To allStaff.GetUpperBound(0)
                            If allStaff(z).StaffKey = dsMPFelements.Tables(0).Rows(WhichRow)(10) Then
                                '.Combo1.SelectedIndex = z
                                .Combo1.Text = allStaff(z).StaffName
                                Exit For
                            End If
                        Next
                    End If
                    ' 11. mpfelements.assessment_key, 
                    If Not dsMPFelements.Tables(0).Rows(WhichRow)(11) = 0 Then
                        For z = 0 To allAssess.GetUpperBound(0)
                            If allAssess(z).AssessKey = dsMPFelements.Tables(0).Rows(WhichRow)(11) Then
                                '.Combo1.SelectedIndex = z
                                .Combo4.Text = allAssess(z).Assessment
                                Exit For
                            End If
                        Next
                    End If
                End If
                If dsMPFelements.Tables(0).Rows.Count <= 0 Then '.gsel2.rowcount = 0 Then
                    .Combo2.Text = ""
                    .NumericUpDown1.Visible = True
                    .Combo3.Visible = True
                    .Combo2.Items.Clear()
                    .Combo2.Items.Add("Every")
                    .Combo2.Items.Add("As Necessary")
                    .Combo2.Items.Add("Once")
                    .Combo3.Items.Clear()
                    .Combo3.Items.Add("Month")
                    .Combo3.Items.Add("Months")
                    .Combo3.Items.Add("Day")
                    .Combo3.Items.Add("Days")
                    .Combo3.Text = ""
                ElseIf dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) = -1 And _
                       dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) = -1 Then
                    'case .gsel2.dataray[.gsel2.list.listindex,4]==-1 and .gsel2.dataray[.gsel2.list.listindex,5]==-1
                    .Combo2.Text = "As Necessary"
                    .NumericUpDown1.Visible = False
                    .Combo3.Visible = False
                ElseIf dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) = 0 And _
                       dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) > 0 Then
                    'case .gsel2.dataray[.gsel2.list.listindex,5]==0 and .gsel2.dataray[.gsel2.list.listindex,4] > 0
                    .Combo2.Text = "Every"
                    .NumericUpDown1.Visible = True
                    .NumericUpDown1.Value = dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) 'thisform.gsel2.dataray[thisform.gsel2.list.listindex,4]
                    .Combo3.Visible = True
                    .Combo3.Items.Clear()
                    If dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) = 1 Then '.gsel2.dataray[.gsel2.list.listindex,4]==1
                        .Combo3.Items.Add("Month")
                        .Combo3.Items.Add("Day")
                        .Combo3.Text = "Month"
                    Else
                        .Combo3.Items.Add("Months")
                        .Combo3.Items.Add("Days")
                        .Combo3.Text = "Months"
                    End If
                ElseIf dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) = 0 And _
                       dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) > 0 Then
                    'case .gsel2.dataray[.gsel2.list.listindex,4]==0 and .gsel2.dataray[.gsel2.list.listindex,5] > 0
                    .Combo2.Text = "Every"
                    .NumericUpDown1.Visible = True
                    .NumericUpDown1.Value = dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) 'thisform.gsel2.dataray[thisform.gsel2.list.listindex,5]
                    .Combo3.Visible = True
                    .Combo3.Items.Clear()
                    If dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) = 1 Then '.gsel2.dataray[.gsel2.list.listindex,5]==1
                        .Combo3.Items.Add("Month")
                        .Combo3.Items.Add("Day")
                        .Combo3.Text = "Day"
                    Else
                        .Combo3.Items.Add("Months")
                        .Combo3.Items.Add("Days")
                        .Combo3.Text = "Days"
                    End If
                ElseIf dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(4) = 0 And _
                       dsMPFelements.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(3) = 0 Then
                    'case .gsel2.dataray[.gsel2.list.listindex,5]==0 and .gsel2.dataray[.gsel2.list.listindex,4]==0
                    .Combo2.Text = "Once"
                    .NumericUpDown1.Visible = False
                    .Combo3.Visible = False
                Else
                    .Combo2.Text = ""
                    .NumericUpDown1.Visible = True
                    .NumericUpDown1.Value = 12
                    .Combo3.Visible = True
                    .Combo2.Items.Clear()
                    .Combo2.Items.Add("Every")
                    .Combo2.Items.Add("As Necessary")
                    .Combo2.Items.Add("Once")
                    .Combo3.Items.Clear()
                    .Combo3.Items.Add("Month")
                    .Combo3.Items.Add("Months")
                    .Combo3.Items.Add("Day")
                    .Combo3.Items.Add("Days")
                    .Combo3.Text = ""
                End If
            End With 'oMPF
        End If
    End Sub
    Private Sub CycleRefresh()
        With oMPF
            If .Combo2.Text = "Every" Then
                .NumericUpDown1.Visible = True
                .Combo3.Visible = True
                If .NumericUpDown1.Value = 0 Then
                    .NumericUpDown1.Value = 12
                End If
                If .Combo3.Text = "Day" Or .Combo3.Text = "Days" Then
                    dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(4) = .NumericUpDown1.Value
                    dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = 0
                Else
                    dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = .NumericUpDown1.Value
                    dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(4) = 0
                End If
            ElseIf .Combo2.Text = "As Necessary" Then
                .NumericUpDown1.Visible = False
                .Combo3.Visible = False
                dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(4) = -1
                dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = -1
            ElseIf .Combo2.Text = "Once" Then
                .NumericUpDown1.Visible = False
                .Combo3.Visible = False
                dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(4) = 0
                dsMPFelements.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = 0
            End If
        End With 'oMPF

    End Sub
    Private Function GetMPFelementConnection() As OdbcConnection
        Try
            MPFelementsConnection.Open()
            MPFelementsCmd = MPFelementsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return MPFelementsConnection

    End Function
    Private Function GetMPFconnection() As OdbcConnection
        Try
            MPFConnection.Open()
            MPFCmd = MPFConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return MPFConnection

    End Function

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            inEdit = 0
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = False
            Try
                .BindingContext(dsMPF.Tables("MPF")).EndCurrentEdit()
                .BindingContext(dsMPF.Tables("MPF")).Position = .BindingContext(dsMPF.Tables("MPF")).Count - 1
                .BindingContext(dsMPF.Tables("MPF")).AddNew()
                .BindingContext(dsMPF.Tables("MPF")).Position = .BindingContext(dsMPF.Tables("MPF")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsMPF.Tables(0)).Position
                '0. mpfname, 
                '1. mpf_key
                dsMPF.Tables(0).Rows(NewRowDex)(0) = "" ' 0. mpfname,
                dsMPF.Tables(0).Rows(NewRowDex)(1) = -1  '1. MPF_key

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsMPF.Tables("MPF")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex)(26) = GetaKey("MPF")
            Catch ex As Exception

            End Try
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oMPF

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oMPF

        inEdit = 1

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            If dsMPFelements.Tables(0).Rows.Count > 0 Then
                Dim z As Integer
                For z = 0 To dsMPFelements.Tables(0).Rows.Count - 1
                    .BindingContext(dsMPFelements.Tables(0)).RemoveAt(z)
                Next
                dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
            End If
            .BindingContext(dsMPF.Tables("MPF")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daMPF.Update(dsMPF.Tables("MPF"))
        End With 'oMPF

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daMPF.Update(dsMPF.Tables("MPF"))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("MPF", "Insert")
            .GSel1.gEdit.Enabled = permitted("MPF", "Update")
            .GSel1.gDelete.Enabled = permitted("MPF", "Delete")
        End With 'oMPF

        inEdit = 1

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            .BindingContext(dsMPF.Tables("MPF")).CancelCurrentEdit()
            dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inEdit Then
                dsMPF.Tables("MPF").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsMPF.Tables("MPF")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("MPF", "Insert")
            .GSel1.gEdit.Enabled = permitted("MPF", "Update")
            .GSel1.gDelete.Enabled = permitted("MPF", "Delete")
        End With 'oMPF

        inEdit = 0

    End Sub 'ActionOn_g1Cancel_Click
    Private Sub Enabler(ByRef param As Boolean)
        With oMPF
            .Text1.Enabled = param
            .Text2.Enabled = param
            .Text3.Enabled = param
            .Combo1.Enabled = param
            .Combo2.Enabled = param
            .Combo3.Enabled = param
            .Combo4.Enabled = param
            .Pickfly1.Enabled = param
            .NumericUpDown1.Enabled = param
            If param Then
                .edit1.BackColor = ActiveBackColor
                .edit1.ForeColor = ActiveForeColor
                .edit2.BackColor = ActiveBackColor
                .edit2.ForeColor = ActiveForeColor
            Else
                .edit1.BackColor = DisabledBackColor
                .edit1.ForeColor = DisabledForeColor
                .edit2.BackColor = DisabledBackColor
                .edit2.ForeColor = DisabledForeColor
            End If
        End With 'oMPF
    End Sub
    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            inEdit = 0
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsMPFelements.Tables("MPFelements")).EndCurrentEdit()
                .BindingContext(dsMPFelements.Tables("MPFelements")).Position = .BindingContext(dsMPFelements.Tables("MPFelements")).Count - 1
                .BindingContext(dsMPFelements.Tables("MPFelements")).AddNew()
                .BindingContext(dsMPFelements.Tables("MPFelements")).Position = .BindingContext(dsMPFelements.Tables("MPFelements")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsMPFelements.Tables(0)).Position
                dsMPFelements.Tables(0).Rows(NewRowDex)(0) = "" '  0. objno, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(1) = "" '  1. mpfelements.title,  
                dsMPFelements.Tables(0).Rows(NewRowDex)(2) = "" '  2. objective,  
                dsMPFelements.Tables(0).Rows(NewRowDex)(3) = 0 '  3. cyclemon, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(4) = 0 '  4. cycleday, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(5) = "" '  5. notes, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(6) = "" '  6. discipline, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(7) = "" '  7. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(8) = "" '  8. comptype, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(9) = "" '  9. daycomp, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(10) = userstafky ' 10. resp_key, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(11) = -1 ' 11. mpfelements.assessment_key, 
                dsMPFelements.Tables(0).Rows(NewRowDex)(12) = -1  ' 12. elem_key 

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsMPFelements.Tables("MPFelements")).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex)(12) = GetaKey("MPFelements")
            Catch ex As Exception

            End Try
            Enabler(True)
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oMPF

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            Enabler(True)
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oMPF

        inEdit = 1

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            .BindingContext(dsMPFelements.Tables("MPFelements")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
        End With 'oMPF

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
            Enabler(False)
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Enabled = permitted("MPFelements", "Insert")
            .GSel2.gEdit.Enabled = permitted("MPFelements", "Update")
            .GSel2.gDelete.Enabled = permitted("MPFelements", "Delete")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oMPF

        inEdit = 1

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oMPF
            .BindingContext(dsMPFelements.Tables("MPFelements")).CancelCurrentEdit()
            dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inEdit Then
                dsMPFelements.Tables("MPFelements").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsMPFelements.Tables("MPFelements")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            Enabler(False)
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Enabled = permitted("MPFelements", "Insert")
            .GSel2.gEdit.Enabled = permitted("MPFelements", "Update")
            .GSel2.gDelete.Enabled = permitted("MPFelements", "Delete")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oMPF

        inEdit = 0

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOnApplyClick(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oMPF.BindingContext(dsMPFelements.Tables("MPFelements")).EndCurrentEdit()
            daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            MPFelementsTrans.Commit()
            MPFelementsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save MPFelements changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsMPFelements.Tables("MPFelements").Rows(oMPF.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

        Try
            oMPF.BindingContext(dsMPF.Tables("MPF")).EndCurrentEdit()
            daMPF.Update(dsMPF.Tables("MPF"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            MPFTrans.Commit()
            MPFTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save MPF changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsMPF.Tables("MPF").Rows(oMPF.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()


        dropconn(MPFelementsConnection)
        dsMPFelements.Clear()
        dropconn(MPFConnection)
        dsMPF.Clear()
        LoadMPFdata()
        GetMPFelementData()
        SetCombos()
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOnOkClick(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oMPF.BindingContext(dsMPFelements.Tables("MPFelements")).EndCurrentEdit()
            daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            MPFelementsTrans.Commit()
            MPFelementsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save MPFelements changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            oMPF.BindingContext(dsMPF.Tables("MPF")).EndCurrentEdit()
            daMPF.Update(dsMPF.Tables("MPF"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            MPFTrans.Commit()
            MPFTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save MPF changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsMPFelements.Clear()
        dsMPFelements.Dispose()
        dsMPFelements = Nothing
        daMPFelements.Dispose()
        daMPFelements = Nothing
        dsMPF.Clear()
        dsMPF.Dispose()
        dsMPF = Nothing
        daMPF.Dispose()
        daMPF = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Canceling = True
        MPFelementsTrans.Rollback()
        MPFTrans.Rollback()
        dsMPFelements.Clear()
        dsMPFelements.Dispose()
        dsMPFelements = Nothing
        daMPFelements.Dispose()
        daMPFelements = Nothing
        dsMPF.Clear()
        dsMPF.Dispose()
        dsMPF = Nothing
        daMPF.Dispose()
        daMPF = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oMPF.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOnCombo1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)


        ' 10. resp_key, 
        dsMPFelements.Tables(0).Rows(oMPF.GSel2.DataGrid.CurrentRowIndex)(10) = allStaff(oMPF.Combo1.SelectedIndex).StaffKey

    End Sub 'ActionOnCombo1_SelectedIndexChanged

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Try
            oMPF.BindingContext(dsMPFelements.Tables("MPFelements")).EndCurrentEdit()
            daMPFelements.Update(dsMPFelements.Tables("MPFelements"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsMPFelements.Clear()
        GetMPFelementData()
        SetCombos()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        SetCombos()

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionOn_Combo4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ' 11. mpfelements.assessment_key, 
        dsMPFelements.Tables(0).Rows(oMPF.GSel2.DataGrid.CurrentRowIndex)(11) = allAssess(oMPF.Combo1.SelectedIndex).AssessKey

    End Sub 'ActionOnCombo4_SelectedIndexChanged

    Friend Sub ActionOn_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oMPF
            .btnSpellChkr.Enabled = True
            TextToCheck = .Text2.Text
            ControlBeingChecked = .Text2
        End With 'oMPF

    End Sub 'ActionOnText2_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oMPF
            .btnSpellChkr.Enabled = True
            TextToCheck = .edit1.Text
            ControlBeingChecked = .edit1
        End With 'oMPF

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oMPF
            .btnSpellChkr.Enabled = True
            TextToCheck = .edit2.Text
            ControlBeingChecked = .edit2
        End With 'oMPF

    End Sub 'ActionOnEdit2_GotFocus

End Class
