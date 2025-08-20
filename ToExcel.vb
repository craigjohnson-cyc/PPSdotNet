Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class ToExcel
    Public origHeight As Integer
    Public origWidth As Integer
    Public MouseIsDown = 0

    'Variables for DataGrid g1 - SubRepo
    Public g1_ButtonCount As Integer
    Public has_g1_Insert As Boolean = True
    Public has_g1_Edit As Boolean = True
    Public has_g1_Delete As Boolean = True
    Public has_g1_Options As Boolean = True
    Public has_g1_Custom As Boolean = False
    Public da_SubRepo As New OdbcDataAdapter
    Public ds_SubRepo As New DataSet
    Private SubRepo_Connection As New OdbcConnection(strconn)
    Private SubRepo_Cmd As OdbcCommand
    Dim SubRepo_Trans As OdbcTransaction
    Public SubRepo_TransCommitted As Boolean



    Private Sub ToExcel_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Dim ratio As Double
        ToExcelForm = Me
        Me.Visible = False
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        ResizeMe2(Me)
        SubRepo_TransCommitted = True
        Me.g1_Options.Text = "Move Data"
        Load_SubRepo_Data()
        Me.DataGrid1.DataSource = ds_SubRepo
        Me.DataGrid1.DataMember = "SubRepo"

        Dim ts1 As New DataGridTableStyle
        ts1.MappingName = "SubRepo"
        Dim myDataCol1 As New DataGridTextBoxColumn

        '0. descriptio, 

        With ts1.GridColumnStyles
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Description"
                .MappingName = "descriptio"
                .Width = 0.97 * Me.DataGrid1.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With

            'Repeat the following block for each column to be displayed in the datagrid

            'ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            'With .Item(1)                              'Remember to change the Item number!!
            '    .HeaderText = "Objective Title"
            '    .MappingName = "title"
            '    .Width = 0.4 * Me.DataGrid1.Width  '50 'Me.DataGrid1.Width
            '    .NullText = String.Empty
            'End With

            ts1.GridColumnStyles.Add(myDataCol1)
            DataGrid1.TableStyles.Add(ts1)
        End With
        Me.DataGrid1.CaptionVisible = False


        g1_ButtonCount = 0
        If has_g1_Insert Then
            g1_ButtonCount = g1_ButtonCount + 1
        End If
        If has_g1_Edit Then
            g1_ButtonCount = g1_ButtonCount + 1
        End If
        If has_g1_Delete Then
            g1_ButtonCount = g1_ButtonCount + 1
        End If
        If has_g1_Options Then
            g1_ButtonCount = g1_ButtonCount + 1
        End If
        If has_g1_Custom Then
            g1_ButtonCount = g1_ButtonCount + 1
        End If
        Me.g1_Insert.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_Edit.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_Delete.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_Options.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_Custom.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_OK.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        Me.g1_Cancel.Top = Me.DataGrid1.Top + Me.DataGrid1.Height
        ratio = (100 / g1_ButtonCount) * 0.01
        If has_g1_Insert Then
            Me.g1_Insert.Width = Me.DataGrid1.Width * ratio
            Me.g1_Insert.Left = Me.DataGrid1.Left
            If has_g1_Edit Then
                Me.g1_Edit.Width = Me.DataGrid1.Width * ratio
                Me.g1_Edit.Left = Me.g1_Insert.Left + Me.g1_Insert.Width
                If has_g1_Delete Then
                    Me.g1_Delete.Width = Me.DataGrid1.Width * ratio
                    Me.g1_Delete.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        End If
                    End If
                Else
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                        End If
                    End If
                End If
            Else
                If has_g1_Delete Then
                    Me.g1_Delete.Width = Me.DataGrid1.Width * ratio
                    Me.g1_Delete.Left = Me.g1_Insert.Left + Me.g1_Insert.Width
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        End If
                    End If
                Else
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Insert.Left + Me.g1_Insert.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Insert.Left + Me.g1_Insert.Width
                        End If
                    End If
                End If
            End If
        Else
            If has_g1_Edit Then
                Me.g1_Edit.Width = Me.DataGrid1.Width * ratio
                Me.g1_Edit.Left = Me.DataGrid1.Left
                If has_g1_Delete Then
                    Me.g1_Delete.Width = Me.DataGrid1.Width * ratio
                    Me.g1_Delete.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        End If
                    End If
                Else
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Edit.Left + Me.g1_Edit.Width
                        End If
                    End If
                End If
            Else
                If has_g1_Delete Then
                    Me.g1_Delete.Width = Me.DataGrid1.Width * ratio
                    Me.g1_Delete.Left = Me.DataGrid1.Left
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Delete.Left + Me.g1_Delete.Width
                        End If
                    End If
                Else
                    If has_g1_Options Then
                        Me.g1_Options.Width = Me.DataGrid1.Width * ratio
                        Me.g1_Options.Left = Me.DataGrid1.Left
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.g1_Options.Left + Me.g1_Options.Width
                        End If
                    Else
                        If has_g1_Custom Then
                            Me.g1_Custom.Width = Me.DataGrid1.Width * ratio
                            Me.g1_Custom.Left = Me.DataGrid1.Left
                        End If
                    End If
                End If
            End If
        End If
        Me.g1_OK.Width = Me.DataGrid1.Width * 0.5
        Me.g1_Cancel.Width = Me.g1_OK.Width
        Me.g1_OK.Left = Me.DataGrid1.Left
        Me.g1_Cancel.Left = Me.g1_OK.Left + Me.g1_OK.Width
        Me.g1_Insert.Visible = has_g1_Insert
        Me.g1_Edit.Visible = has_g1_Edit
        Me.g1_Delete.Visible = has_g1_Delete
        Me.g1_Options.Visible = has_g1_Options
        Me.g1_Custom.Visible = has_g1_Custom
        Me.g1_OK.Visible = False
        Me.g1_Cancel.Visible = False
        Me.g1_Insert.Enabled = permitted("SubRepo", "Insert")
        Me.g1_Edit.Enabled = permitted("SubRepo", "Update")
        Me.g1_Delete.Enabled = permitted("SubRepo", "Delete")
        Me.g1_Options.Enabled = True
        SubRepo_Enabler(False)
        'Add Databindings here
        '0. descriptio, 
        '1. query, 
        '2. startcell, 
        '3. templatefilename, 
        '4. outputt, 
        '5. subrepo_key()
        Me.TextBox1.DataBindings.Add("Text", ds_SubRepo, "SubRepo.query")
        Me.TextBox2.DataBindings.Add("Text", ds_SubRepo, "SubRepo.templatefilename")
        Me.TextBox3.DataBindings.Add("Text", ds_SubRepo, "SubRepo.startcell")


    End Sub

    Private Sub Load_SubRepo_Data()
        Dim tq As String

        If SubRepo_TransCommitted Then
            Get_SubRepo_Connection()
            SubRepo_Trans = SubRepo_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            SubRepo_Cmd.Transaction = SubRepo_Trans
            SubRepo_TransCommitted = False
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

    Private Sub g1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Insert.Click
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
            g1_Edit_Click(sender, e)
        Else
            Me.g1_Delete.Visible = False
            Me.g1_Insert.Visible = False
            Me.g1_Edit.Visible = False
            Me.g1_Options.Visible = False
            Me.g1_Custom.Visible = False
            Me.g1_OK.Visible = True
            Me.g1_Cancel.Visible = True
            Me.DataGrid1.ReadOnly = False
            Me.DataGrid1.AllowNavigation = False
            Me.DataGrid1.Enabled = True
            Try
                Dim NewRowDex As Integer
                'If EmptyGsel Then
                '    ds_SubRepo.Tables(0).Rows.Add(ds_SubRepo.Tables(0).NewRow())
                '    'Me.BindingContext(Me.ds_SubRepo.Tables(0)).AddNew()
                '    Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Count - 1
                '    NewRowDex = 0 'Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position

                'Else
                Me.BindingContext(Me.ds_SubRepo.Tables(0)).EndCurrentEdit()
                Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Count - 1
                Me.BindingContext(Me.ds_SubRepo.Tables(0)).AddNew()
                Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Count - 1
                NewRowDex = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position
                'End If
                Dim z As Integer
                For z = 0 To Me.ds_SubRepo.Tables(0).Columns.Count - 1
                    If Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "String" Then
                        Me.ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Single" Then
                        Me.ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        Me.ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        Me.ds_SubRepo.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + Me.ds_SubRepo.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                    End If
                Next


                Me.DataGrid1.CurrentRowIndex = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Count - 1
                Me.DataGrid1.Refresh()
                Me.DataGrid1.CurrentRowIndex = Me.BindingContext(Me.ds_SubRepo.Tables(0)).Count - 1
                ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(ds_SubRepo.Tables(0).Columns.Count - 1) = GetaKey("SubRepo")
                SubRepo_Enabler(True)
            Catch ex As Exception
                MsgBox("error" + ex.Message)
            End Try
        End If

    End Sub

    Private Sub g1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Edit.Click
        'If EmptyGsel And FillingEmptyGsel Then
        '    Me.BindingContext(Me.ds_SubRepo.Tables(0)).Position = 0
        '    Me.DataGrid1.CurrentRowIndex = 0
        'End If
        Me.ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex).BeginEdit()
        Me.DataGrid1.ReadOnly = False
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = True
        Me.g1_Delete.Visible = False
        Me.g1_Insert.Visible = False
        Me.g1_Edit.Visible = False
        Me.g1_Custom.Visible = False
        Me.g1_Options.Visible = False
        Me.g1_OK.Visible = True
        Me.g1_Cancel.Visible = True
        SubRepo_Enabler(True)

    End Sub

    Private Sub g1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Delete.Click
        Me.BindingContext(Me.ds_SubRepo.Tables(0)).RemoveAt(Me.DataGrid1.CurrentRowIndex)
        Me.ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex).EndEdit()
        Me.da_SubRepo.Update(Me.ds_SubRepo.Tables(0))

    End Sub

    Private Sub g1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_OK.Click
        ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex).EndEdit()
        da_SubRepo.Update(ds_SubRepo.Tables(0))
        Me.g1_Delete.Visible = True
        Me.g1_Insert.Visible = True
        Me.g1_Edit.Visible = True
        Me.g1_Custom.Visible = has_g1_Custom
        Me.g1_Options.Visible = has_g1_Options
        Me.g1_OK.Visible = False
        Me.g1_Cancel.Visible = False
        Me.g1_Insert.Enabled = permitted("SubRepo", "Insert")
        Me.g1_Edit.Enabled = permitted("SubRepo", "Update")
        Me.g1_Delete.Enabled = permitted("SubRepo", "Delete")
        SubRepo_Enabler(False)
        If FillingEmptyGsel Then
            FillingEmptyGsel = False
            EmptyGsel = False
        End If

    End Sub

    Private Sub g1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Cancel.Click
        'If FillingEmptyGsel Then
        '    FillingEmptyGsel = False
        'End If
        Me.BindingContext(Me.ds_SubRepo.Tables(0)).CancelCurrentEdit()
        Try
            Me.ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex).RejectChanges()
        Catch ex As Exception
        End Try
        If InEdit Then
            Me.ds_SubRepo.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex).CancelEdit()
        Else
            Try
                Me.BindingContext(Me.ds_SubRepo.Tables(0)).RemoveAt(Me.DataGrid1.CurrentRowIndex)
            Catch ex As Exception
            End Try
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(Me.DataGrid1.DataSource, Me.DataGrid1.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid1.Refresh()
        Me.g1_Delete.Visible = True
        Me.g1_Insert.Visible = True
        Me.g1_Edit.Visible = True
        Me.g1_Delete.Enabled = permitted("SubRepo", "Insert")
        Me.g1_Insert.Enabled = permitted("SubRepo", "Insert")
        Me.g1_Edit.Enabled = permitted("SubRepo", "Insert")
        Me.g1_Custom.Visible = has_g1_Custom
        Me.g1_Options.Visible = has_g1_Options
        Me.g1_OK.Visible = False
        Me.g1_Cancel.Visible = False
        SubRepo_Enabler(False)

    End Sub
    Private Sub SubRepo_Enabler(ByRef param As Boolean)
        Me.TextBox2.Enabled = param
        Me.TextBox3.Enabled = param
        Me.CheckBox1.Enabled = param
        Me.Button1.Enabled = param
        If param Then
            Me.TextBox1.ReadOnly = False
            Me.TextBox1.BackColor = ActiveBackColor
            Me.TextBox1.ForeColor = ActiveForeColor
        Else
            Me.TextBox1.ReadOnly = True
            Me.TextBox1.BackColor = DisabledBackColor
            Me.TextBox1.ForeColor = DisabledForeColor
        End If

    End Sub
    Private Sub g1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Options.Click

        If "" <> Me.TextBox1.Text.Trim Then
            Dim z, y As Integer
            Dim oQ As String
            oQ = Me.TextBox1.Text.Trim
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
            If "" <> Me.TextBox1.Text.Trim Then
                'wdWindowStateMaximize = 1
                Dim oXL As Object
                Dim xCol, xRow, TopLeft, BotRight, BotLeft As String
                oXL = CreateObject("excel.application")
                Dim DidSave As Boolean = False
                If "" = Me.TextBox3.Text.Trim Then
                    xCol = "A"
                    xRow = "1"
                Else
                    xCol = Me.TextBox3.Text.Substring(0, 1) 'subs(Trim(thisform.text2.value), 1, 1)
                    xRow = Me.TextBox3.Text.Substring(1, 1) 'subs(Trim(thisform.text2.value), 2, 1)
                End If
                topleft = xcol + xrow
                With oXL
                    .Visible = True
                    Dim wkRow, wkCol As String
                    If File.Exists(Me.TextBox2.Text.Trim) Then 'isfile(Trim(thisform.text1.value)) Then
                        .Workbooks.Open(Me.TextBox2.Text.Trim)
                        wkRow = xRow
                        wkCol = xCol
                        .Range(wkCol + wkRow).Select()
                        Do While Not .ActiveCell.Value.Equals(System.DBNull.Value) And ((VarType(.ActiveCell.Value) <> "C" And VarType(.ActiveCell.Value) <> "X") Or Not "" = .ActiveCell.Value.ToString.Trim)
                            If Me.CheckBox1.Checked Then
                                wkRow = xRow
                            Else
                                wkCol = xCol
                            End If
                            For z = 0 To ds_ExcelData.Tables(0).Columns.Count - 1 '.Fields().count - 1
                                .Range(wkCol + wkRow).Select()
                                .ActiveCell.Value = ""
                                If Me.CheckBox1.Checked Then
                                    wkRow = (wkRow + 1).ToString.Trim
                                Else
                                    wkCol = Chr(Asc(wkCol) + 1)
                                End If
                            Next
                            If Me.CheckBox1.Checked Then
                                wkCol = Chr(Asc(wkCol) + 1)
                            Else
                                wkRow = (wkRow + 1).ToString.Trim
                            End If
                            If Me.CheckBox1.Checked Then
                                wkRow = xRow
                            Else
                                wkCol = xCol
                            End If
                            .Range(wkCol + wkRow).Select()
                        Loop
                    Else
                        .Workbooks.Add()
                        .ActiveWorkbook.SaveAs(Me.TextBox2.Text.Trim)
                    End If
                    wkrow = xrow
                    wkCol = xCol
                    For y = 0 To ds_ExcelData.Tables(0).Rows.Count - 1
                        'Do While .not.oQ.eof
                        If Me.CheckBox1.Checked Then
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
                            If Me.CheckBox1.Checked Then
                                wkRow = (wkRow + 1).ToString.Trim
                            Else
                                wkCol = Chr(Asc(wkCol) + 1)
                            End If
                            botright = wkCol + wkRow
                        Next
                        botleft = xCol + xRow
                        If Me.CheckBox1.Checked Then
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

    End Sub

    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(ds_SubRepo.Tables(0)).EndCurrentEdit()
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

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(ds_SubRepo.Tables(0)).EndCurrentEdit()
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
        MyBase.OnOkClick(e)
    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        SubRepo_Trans.Rollback()
        ds_SubRepo.Clear()
        ds_SubRepo.Dispose()
        ds_SubRepo = Nothing
        da_SubRepo.Dispose()
        da_SubRepo = Nothing
        MyBase.OnCancelClick(e)
    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g1_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Insert.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Delete.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Options.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Custom.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_OK.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Button1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub CheckBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CheckBox1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox1.CheckedChanged
        '4. outputt
        'Me.CheckBox1.DataBindings.Add("Checked", ds_SubRepo, "SubRepo.outputt")
        ds_SubRepo.Tables(0).Rows(Math.Max(Me.DataGrid1.CurrentRowIndex, 0))(4) = Me.CheckBox1.CheckState
    End Sub
End Class
