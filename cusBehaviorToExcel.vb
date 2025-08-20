Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorToExcel

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oToExcel As cntToExcel

    'Data Adapters
    Public da_SubRepo As New OdbcDataAdapter

    'Data Sets
    Public ds_SubRepo As New DataSet

    'Connections
    Private SubRepo_Connection As New OdbcConnection(strconn)

    'ODBC Commands
    Private SubRepo_Cmd As OdbcCommand

    'ODBC Transactions
    Private SubRepo_Trans As OdbcTransaction

    'Transaction Flags
    Private SubRepo_TransCommitted As Boolean

    Private lFirstTime As Boolean = True

    Friend Sub ActionOnToExcel_Load(ByRef oCtrl As cntToExcel, ByRef oForm As PPSDotNet.Form1)

        oToExcel = oCtrl
        oMainForm = oForm

        If lFirstTime Then
            lFirstTime = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            Load_SubRepo_Data()
            FormatContainer()
        Else
            StartSubRepoTransaction()
        End If

    End Sub

    Private Sub FormatContainer()

        With oToExcel
            SubRepo_TransCommitted = True

            .GSel1.HasOptions = True
            .GSel1.gOptions.Text = "Move Data"

            .GSel1.DataGrid.DataSource = ds_SubRepo
            .GSel1.DataGrid.DataMember = "SubRepo"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "SubRepo"
            Dim myDataCol1 As New DataGridTextBoxColumn

            FormatGsel("SubRepo", .GSel1)

            '0. descriptio, 

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Description"
                    .MappingName = "descriptio"
                    .Width = 0.97 * oToExcel.GSel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .Gsel1.DataGrid.Width  '50 '.Gsel1.DataGrid.Width
                '    .NullText = String.Empty
                'End With

                ts1.GridColumnStyles.Add(myDataCol1)
                oToExcel.GSel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False

            .GSel1.gInsert.Visible = .GSel1.HasInsert 'has_g1_Insert
            .GSel1.gEdit.Visible = .GSel1.HasEdit 'has_g1_Edit
            .GSel1.gDelete.Visible = .GSel1.HasDelete 'has_g1_Delete
            .GSel1.gOptions.Visible = .GSel1.HasOptions 'has_g1_Options
            .GSel1.gCustom.Visible = .GSel1.HasCustom 'has_g1_Custom
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            .Gsel1.gInsert.Enabled = permitted("SubRepo", "Insert")
            .Gsel1.gEdit.Enabled = permitted("SubRepo", "Update")
            .Gsel1.gDelete.Enabled = permitted("SubRepo", "Delete")
            .Gsel1.gOptions.Enabled = True
            SubRepo_Enabler(False)
            'Add Databindings here
            '0. descriptio, 
            '1. query, 
            '2. startcell, 
            '3. templatefilename, 
            '4. outputt, 
            '5. subrepo_key()
            .TextBox1.DataBindings.Add("Text", ds_SubRepo, "SubRepo.query")
            .TextBox2.DataBindings.Add("Text", ds_SubRepo, "SubRepo.templatefilename")
            .TextBox3.DataBindings.Add("Text", ds_SubRepo, "SubRepo.startcell")
        End With 'oToExcel
    End Sub

    Private Sub StartSubRepoTransaction()
        Get_SubRepo_Connection()
        SubRepo_Trans = SubRepo_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SubRepo_Cmd.Transaction = SubRepo_Trans
        SubRepo_TransCommitted = False
    End Sub
    Private Sub Load_SubRepo_Data()
        Dim tq As String

        If SubRepo_TransCommitted Then
            StartSubRepoTransaction()
        End If

        '0. descriptio, 
        '1. query, 
        '2. startcell, 
        '3. templatefilename, 
        '4. outputt, 
        '5. subrepo_key()

        tq = "select descriptio, query, startcell, templatefilename, outputt, subrepo_key from subrepo where method='excel'"
        Try
            SubRepo_Cmd.CommandText = tq
            da_SubRepo.SelectCommand = SubRepo_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_SubRepo)
            da_SubRepo.Fill(ds_SubRepo, "SubRepo")
            Try
                da_SubRepo.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for SubRepo", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_SubRepo.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for SubRepo")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_SubRepo.UpdateCommand = New OdbcCommand(tq, SubRepo_Connection)
                ' 0. TITLE, 
                'da_SubRepo.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_SubRepo.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_SubRepo.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_SubRepo.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_SubRepo.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_SubRepo.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_SubRepo.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_SubRepo.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_SubRepo.UpdateCommand.Transaction = da_SubRepo.InsertCommand.Transaction

            End Try
            Try
                da_SubRepo.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for SubRepo")
                'da_SubRepo.DeleteCommand = New OdbcCommand("DELETE SubRepo WHERE SubRepo_KEY = ?", SubRepo_Connection)
                'da_SubRepo.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_SubRepo.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_SubRepo.DeleteCommand.Transaction = da_SubRepo.InsertCommand.Transaction
            End Try
            If ds_SubRepo.Tables(0).Rows.Count = 0 Then
                tq = "select ' ' as descriptio, ' ' as query, ' ' as startcell, ' ' as templatefilename, ' ' as outputt, -9 as subrepo_key from subrepo where method='excel'"
                Try
                    SubRepo_Cmd.CommandText = tq
                    da_SubRepo.SelectCommand = SubRepo_Cmd
                    da_SubRepo.Fill(ds_SubRepo, "SubRepo")
                    EmptyGsel = True
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access SubRepo - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SubRepo")
        End Try
    End Sub
    Private Function Get_SubRepo_Connection() As OdbcConnection
        Try
            SubRepo_Connection.Open()
            SubRepo_Cmd = SubRepo_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for SubRepo table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SubRepo_Connection
    End Function

    Private Sub PerformLogicBindings()
        With oToExcel
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .CheckBox1.CheckedChanged, AddressOf ActionOn_CheckBox1_CheckedChanged
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .TextBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .TextBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .TextBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox1.GotFocus, AddressOf ActionDisableSpellChkr
        End With 'oToExcel
    End Sub


    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oToExcel
            If EmptyGsel Then
                FillingEmptyGsel = True
                'tq = "select descriptio, query, startcell, templatefilename, outputt, subrepo_key from subrepo where method='excel'"
                Dim tq As String = "insert subrepo (method,subrepo_key) values ('excel'," + GetaKey("SubRepo").ToString.Trim + ")"

                'execute nonquery
                SubRepo_Cmd.CommandText = tq
                Try
                    SubRepo_Cmd.ExecuteNonQuery()
                Catch ex2 As Exception
                    MsgBox("An Error has occured: " + ex2.Message, MsgBoxStyle.Exclamation)
                End Try
                'load data
                Load_SubRepo_Data()

                'edit click
                ActionOn_Gsel1_Edit_Click(sender, e)
            Else
                .GSel1.gDelete.Visible = False
                .GSel1.gInsert.Visible = False
                .GSel1.gEdit.Visible = False
                .GSel1.gOptions.Visible = False
                .GSel1.gCustom.Visible = False
                .GSel1.gOK.Visible = True
                .GSel1.gCancel.Visible = True
                .Gsel1.DataGrid.ReadOnly = False
                .Gsel1.DataGrid.AllowNavigation = False
                .Gsel1.DataGrid.Enabled = True
                Try
                    Dim NewRowDex As Integer
                    'If EmptyGsel Then
                    '    ds_SubRepo.Tables(0).Rows.Add(ds_SubRepo.Tables(0).NewRow())
                    '    '.BindingContext(ds_SubRepo.Tables(0)).AddNew()
                    '    .BindingContext(ds_SubRepo.Tables(0)).Position = .BindingContext(ds_SubRepo.Tables(0)).Count - 1
                    '    NewRowDex = 0 '.BindingContext(ds_SubRepo.Tables(0)).Position

                    'Else
                    .BindingContext(ds_SubRepo.Tables(0)).EndCurrentEdit()
                    .BindingContext(ds_SubRepo.Tables(0)).Position = .BindingContext(ds_SubRepo.Tables(0)).Count - 1
                    .BindingContext(ds_SubRepo.Tables(0)).AddNew()
                    .BindingContext(ds_SubRepo.Tables(0)).Position = .BindingContext(ds_SubRepo.Tables(0)).Count - 1
                    NewRowDex = .BindingContext(ds_SubRepo.Tables(0)).Position
                    'End If
                    Dim z As Integer
                    For z = 0 To ds_SubRepo.Tables(0).Columns.Count - 1
                        If ds_SubRepo.Tables(0).Columns(z).DataType.Name = "String" Then
                            ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = ""
                        ElseIf ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                               ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Double" Or _
                               ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Single" Then
                            ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = 0
                        ElseIf ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                            ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = False
                        ElseIf ds_SubRepo.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                            ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                        Else
                            MsgBox("Unhandled datatype in Gsel Insert:  " + ds_SubRepo.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                        End If
                    Next


                    .Gsel1.DataGrid.CurrentRowIndex = .BindingContext(ds_SubRepo.Tables(0)).Count - 1
                    .Gsel1.DataGrid.Refresh()
                    .Gsel1.DataGrid.CurrentRowIndex = .BindingContext(ds_SubRepo.Tables(0)).Count - 1
                    ds_SubRepo.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(ds_SubRepo.Tables(0).Columns.Count - 1) = GetaKey("SubRepo")
                    SubRepo_Enabler(True)
                Catch ex As Exception
                    MsgBox("error" + ex.Message)
                End Try
            End If
        End With 'oToExcel
    End Sub

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'If EmptyGsel And FillingEmptyGsel Then
        '    Me.BindingContext(Meds_SubRepo.Tables(0)).Position = 0
        '    Me.Gsel1.DataGrid.CurrentRowIndex = 0
        'End If
        ds_SubRepo.Tables(0).Rows(oToExcel.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
        oToExcel.GSel1.DataGrid.ReadOnly = False
        oToExcel.GSel1.DataGrid.AllowNavigation = False
        oToExcel.GSel1.DataGrid.Enabled = True
        oToExcel.GSel1.gDelete.Visible = False
        oToExcel.GSel1.gInsert.Visible = False
        oToExcel.GSel1.gEdit.Visible = False
        oToExcel.GSel1.gCustom.Visible = False
        oToExcel.GSel1.gOptions.Visible = False
        oToExcel.GSel1.gOK.Visible = True
        oToExcel.GSel1.gCancel.Visible = True
        SubRepo_Enabler(True)

    End Sub

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        oToExcel.BindingContext(ds_SubRepo.Tables(0)).RemoveAt(oToExcel.GSel1.DataGrid.CurrentRowIndex)
        ds_SubRepo.Tables(0).Rows(oToExcel.GSel1.DataGrid.CurrentRowIndex).EndEdit()
        da_SubRepo.Update(ds_SubRepo.Tables(0))

    End Sub

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oToExcel
            ds_SubRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            da_SubRepo.Update(ds_SubRepo.Tables(0))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gCustom.Visible = .GSel1.HasCustom 'has_g1_Custom
            .GSel1.gOptions.Visible = .GSel1.HasOptions 'has_g1_Options
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("SubRepo", "Insert")
            .GSel1.gEdit.Enabled = permitted("SubRepo", "Update")
            .GSel1.gDelete.Enabled = permitted("SubRepo", "Delete")
            SubRepo_Enabler(False)
            If FillingEmptyGsel Then
                FillingEmptyGsel = False
                EmptyGsel = False
            End If
        End With 'oToExcel
    End Sub

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'If FillingEmptyGsel Then
        '    FillingEmptyGsel = False
        'End If

        With oToExcel
            .BindingContext(ds_SubRepo.Tables(0)).CancelCurrentEdit()
            Try
                ds_SubRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Catch ex As Exception
            End Try
            If InEdit Then
                ds_SubRepo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                Try
                    .BindingContext(ds_SubRepo.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
                Catch ex As Exception
                End Try
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Enabled = permitted("SubRepo", "Insert")
            .GSel1.gInsert.Enabled = permitted("SubRepo", "Insert")
            .GSel1.gEdit.Enabled = permitted("SubRepo", "Insert")
            .GSel1.gCustom.Visible = .GSel1.HasCustom 'has_g1_Custom
            .GSel1.gOptions.Visible = .GSel1.HasOptions 'has_g1_Options
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            SubRepo_Enabler(False)
        End With 'oToExcel
    End Sub
    Private Sub SubRepo_Enabler(ByRef param As Boolean)
        With oToExcel
            .TextBox2.Enabled = param
            .TextBox3.Enabled = param
            .CheckBox1.Enabled = param
            .Button1.Enabled = param
            If param Then
                .TextBox1.ReadOnly = False
                .TextBox1.BackColor = ActiveBackColor
                .TextBox1.ForeColor = ActiveForeColor
            Else
                .TextBox1.ReadOnly = True
                .TextBox1.BackColor = DisabledBackColor
                .TextBox1.ForeColor = DisabledForeColor
            End If
        End With 'oToExcel
    End Sub
    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oToExcel
            If "" <> .TextBox1.Text.Trim Then
                Dim z, y As Integer
                Dim oQ As String
                oQ = .TextBox1.Text.Trim
                Dim da_ExcelData As New OdbcDataAdapter
                Dim ds_ExcelData As New DataSet
                Dim ExcelData_Connection As New OdbcConnection(strconn)
                Dim ExcelData_Cmd As OdbcCommand
                Try
                    ExcelData_Connection.Open()
                    ExcelData_Cmd = ExcelData_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for ExcelData table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                Try
                    ExcelData_Cmd.CommandText = oQ
                    da_ExcelData.SelectCommand = ExcelData_Cmd
                    Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_ExcelData)
                    da_ExcelData.Fill(ds_ExcelData, "ExcelData")
                Catch ex As Exception

                End Try
                If "" <> .TextBox1.Text.Trim Then
                    'wdWindowStateMaximize = 1
                    Dim oXL As Object
                    Dim xCol, xRow, TopLeft, BotRight, BotLeft As String
                    oXL = CreateObject("excel.application")
                    Dim DidSave As Boolean = False
                    If "" = .TextBox3.Text.Trim Then
                        xCol = "A"
                        xRow = "1"
                    Else
                        xCol = .TextBox3.Text.Substring(0, 1) 'subs(Trim(thisform.text2.value), 1, 1)
                        xRow = .TextBox3.Text.Substring(1, 1) 'subs(Trim(thisform.text2.value), 2, 1)
                    End If
                    TopLeft = xCol + xRow
                    With oXL
                        .Visible = True
                        Dim wkRow, wkCol As String
                        If File.Exists(.TextBox2.Text.Trim) Then 'isfile(Trim(thisform.text1.value)) Then
                            .Workbooks.Open(.TextBox2.Text.Trim)
                            wkRow = xRow
                            wkCol = xCol
                            .Range(wkCol + wkRow).Select()
                            Do While Not .ActiveCell.Value.Equals(System.DBNull.Value) And ((VarType(.ActiveCell.Value) <> "C" And VarType(.ActiveCell.Value) <> "X") Or Not "" = .ActiveCell.Value.ToString.Trim)
                                If .CheckBox1.Checked Then
                                    wkRow = xRow
                                Else
                                    wkCol = xCol
                                End If
                                For z = 0 To ds_ExcelData.Tables(0).Columns.Count - 1 '.Fields().count - 1
                                    .Range(wkCol + wkRow).Select()
                                    .ActiveCell.Value = ""
                                    If .CheckBox1.Checked Then
                                        wkRow = (wkRow + 1).ToString.Trim
                                    Else
                                        wkCol = Chr(Asc(wkCol) + 1)
                                    End If
                                Next
                                If .CheckBox1.Checked Then
                                    wkCol = Chr(Asc(wkCol) + 1)
                                Else
                                    wkRow = (wkRow + 1).ToString.Trim
                                End If
                                If .CheckBox1.Checked Then
                                    wkRow = xRow
                                Else
                                    wkCol = xCol
                                End If
                                .Range(wkCol + wkRow).Select()
                            Loop
                        Else
                            .Workbooks.Add()
                            .ActiveWorkbook.SaveAs(.TextBox2.Text.Trim)
                        End If
                        wkRow = xRow
                        wkCol = xCol
                        For y = 0 To ds_ExcelData.Tables(0).Rows.Count - 1
                            'Do While .not.oQ.eof
                            If .CheckBox1.Checked Then
                                wkRow = xRow
                            Else
                                wkCol = xCol
                            End If
                            For z = 0 To ds_ExcelData.Tables(0).Columns.Count - 1 'oQ.Fields().count - 1
                                .Range(wkCol + wkRow).Select()
                                'if vartype(oQ.Fields(z).value)$"NI"
                                .ActiveCell.Value = ds_ExcelData.Tables(0).Rows(y)(z) 'oQ.Fields(z).value
                                'Else
                                '.ActiveCell.FormulaR1C1 = Trim(transform(oQ.Fields(z).value))
                                'End If
                                If .CheckBox1.Checked Then
                                    wkRow = (wkRow + 1).ToString.Trim
                                Else
                                    wkCol = Chr(Asc(wkCol) + 1)
                                End If
                                BotRight = wkCol + wkRow
                            Next
                            BotLeft = xCol + xRow
                            If .CheckBox1.Checked Then
                                wkCol = Chr(Asc(wkCol) + 1)
                            Else
                                wkRow = (wkRow + 1).ToString.Trim
                            End If
                            'oQ.MoveNext()
                        Next
                        .ActiveWorkbook.Save()
                    End With
                End If
            End If
        End With 'oToExcel
    End Sub

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oToExcel.BindingContext(ds_SubRepo.Tables(0)).EndCurrentEdit()
            da_SubRepo.Update(ds_SubRepo.Tables(0))
            Try
                SubRepo_Trans.Commit()
                SubRepo_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save SubRepo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to table SubRepo! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        ds_SubRepo.Clear()
        ds_SubRepo.Dispose()
        ds_SubRepo = Nothing
        da_SubRepo.Dispose()
        da_SubRepo = Nothing
        Load_SubRepo_Data()
    End Sub

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oToExcel.BindingContext(ds_SubRepo.Tables(0)).EndCurrentEdit()
            da_SubRepo.Update(ds_SubRepo.Tables(0))
            Try
                SubRepo_Trans.Commit()
                SubRepo_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save SubRepo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to table SubRepo! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        ds_SubRepo.Clear()
        ds_SubRepo.Dispose()
        ds_SubRepo = Nothing
        da_SubRepo.Dispose()
        da_SubRepo = Nothing
    End Sub

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        SubRepo_Trans.Rollback()
        ds_SubRepo.Clear()
        ds_SubRepo.Dispose()
        ds_SubRepo = Nothing
        da_SubRepo.Dispose()
        da_SubRepo = Nothing
    End Sub
    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oToExcel.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr
    Friend Sub ActionOn_CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        '4. outputt
        'Me.CheckBox1.DataBindings.Add("Checked", ds_SubRepo, "SubRepo.outputt")
        ds_SubRepo.Tables(0).Rows(Math.Max(oToExcel.GSel1.DataGrid.CurrentRowIndex, 0))(4) = oToExcel.CheckBox1.CheckState
    End Sub

End Class
