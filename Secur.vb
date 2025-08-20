Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class Secur
    Public origHeight As Integer
    Public origWidth As Integer
    Public MouseIsDown = 0
    Public ratio As Double

    'Variables for DataGrid g1 - SecurityRoles
    Public g1_ButtonCount As Integer
    Public has_g1_Insert As Boolean = True
    Public has_g1_Edit As Boolean = True
    Public has_g1_Delete As Boolean = True
    Public has_g1_Options As Boolean = True
    Public has_g1_Custom As Boolean = True
    Public da_SecurityRoles As New OdbcDataAdapter
    Public ds_SecurityRoles As New DataSet
    Public SecurityRoles_Connection As New OdbcConnection(strconn)
    Public SecurityRoles_Cmd As OdbcCommand
    Public SecurityRoles_Trans As OdbcTransaction
    Public SecurityRoles_TransCommitted As Boolean

    'Variables for DataGrid g1 - Rights
    Public has_g2_Insert As Boolean = True
    Public has_g2_Edit As Boolean = True
    Public has_g2_Delete As Boolean = True
    Public has_g2_Options As Boolean = True
    Public has_g2_Custom As Boolean = True
    Public da_TableRights As New OdbcDataAdapter
    Public ds_TableRights As New DataSet
    Private Rights_Connection As New OdbcConnection(strconn)
    Private Rights_Cmd As OdbcCommand
    Dim TableRights_Trans As OdbcTransaction
    Public TableRights_TransCommitted As Boolean


    Public Structure struTableRights
        Public TableName As String
        Public SelectRights As Boolean
        Public InsertRights As Boolean
        Public UpdateRights As Boolean
        Public DeleteRights As Boolean
    End Structure
    Public TableRights() As struTableRights
    Public AllTableRights As New DataTable




    Private Sub Secur_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        SecurForm = Me
        Me.Visible = False
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        has_g1_Edit = False
        has_g1_Custom = False
        has_g2_Custom = False
        has_g2_insert = False
        has_g2_edit = False
        has_g2_Delete = False
        has_g2_Options = False
        ResizeMe2(Me)
        MyBase.btnSpellChkr.Enabled = False

        SecurityRoles_TransCommitted = True
        TableRights_TransCommitted = True
        AllTableRights.Columns.Add("TableName")
        AllTableRights.Columns.Add("SelectRights")
        AllTableRights.Columns.Add("InsertRights")
        AllTableRights.Columns.Add("UpdateRights")
        AllTableRights.Columns.Add("DeleteRights")
        AllTableRights.TableName = "TableRights"

        Load_SecurityRoles_Data()
        Me.DataGrid1.DataSource = ds_SecurityRoles
        Me.DataGrid1.DataMember = "SecurityRoles"

        Dim ts1 As New DataGridTableStyle
        ts1.MappingName = "SecurityRoles"
        Dim myDataCol1 As New DataGridTextBoxColumn

        ' Copy from green list those fields which will be displayed in the datagrid
        ' 

        With ts1.GridColumnStyles
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Group Name"
                .MappingName = "RoleName"
                .Width = 0.97 * Me.DataGrid1.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With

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
        Me.g1_Insert.Enabled = UserIsSysAdmin  'permitted("SecurityRoles", "Insert")
        Me.g1_Edit.Enabled = UserIsSysAdmin  'permitted("SecurityRoles", "Update")
        Me.g1_Delete.Enabled = UserIsSysAdmin  'permitted("SecurityRoles", "Delete")
        ' SecurityRoles_Enabler(False)
        'Add Databindings here


        Dim z As Integer
        ReDim TableRights(TableNames.GetUpperBound(0))
        Load_Rights_Data()
        Me.DataGrid2.DataSource = AllTableRights 'TableRights
        'Me.DataGrid2.DataMember = "TableRights"

        'Dim ts2 As New DataGridTableStyle
        ''Dim ts2 As DataGridTableStyle = New DataGridTableStyle()

        'ts2.MappingName = "AllTableRights" 'TableRights.GetType().Name
        ''ts2.MappingName = "TableRights"


        Me.DataGrid2.DataSource = ds_TableRights
        Me.DataGrid2.DataMember = "TableRights"

        Dim ts2 As New DataGridTableStyle
        ts2.MappingName = "TableRights"


        Dim myDataCol21 As New DataGridTextBoxColumn
        Dim myDataCol22 As New ClickableBooleanColumn
        Dim myDataCol23 As New DataGridBoolColumn
        Dim myDataCol24 As New DataGridBoolColumn
        Dim myDataCol25 As New DataGridBoolColumn

        '0. distinct(TABLE_NAME), 
        '1. cast(1 as bit) as selectrights, 
        '2. cast(1 as bit) as insertrights,
        '3. cast(1 as bit) as updaterights,
        '4. cast(1 as bit) as deleterights 

        With ts2.GridColumnStyles
            'ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            .Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Table Name"
                '.MappingName = "TableName"
                .MappingName = "TABLE_NAME"
                .Width = 0.3 * Me.DataGrid2.Width
                .NullText = String.Empty
            End With

            myDataCol22.NullText = False
            myDataCol22.AllowNull = False
            'ts2.GridColumnStyles.Add(New DataGridBoolColumn) '(myDataCol22)
            '.Add(myDataCol22)
            .Add(New DataGridBoolColumn) '(myDataCol22)
            With .Item(1)
                .HeaderText = "May Select"
                '.MappingName = "SelectRights"
                .MappingName = "selectrights"
                .Width = 0.15 * Me.DataGrid2.Width
                .NullText = String.Empty
            End With
            myDataCol23.NullText = False
            myDataCol23.AllowNull = False
            'ts2.GridColumnStyles.Add(New DataGridBoolColumn) '(myDataCol23)
            .Add(New DataGridBoolColumn) '(myDataCol23)
            With .Item(2)
                .HeaderText = "May Insert"
                '.MappingName = "InsertRights"
                .MappingName = "insertrights"
                .Width = 0.15 * Me.DataGrid2.Width
                .NullText = String.Empty
            End With
            myDataCol24.NullText = False
            myDataCol24.AllowNull = False
            'ts2.GridColumnStyles.Add(New DataGridBoolColumn) '(myDataCol24)
            .Add(New DataGridBoolColumn) '(myDataCol24)
            With .Item(3)
                .HeaderText = "May Update"
                '.MappingName = "UpdateRights"
                .MappingName = "updaterights"
                .Width = 0.15 * Me.DataGrid2.Width
                .NullText = String.Empty
            End With
            myDataCol25.NullText = False
            myDataCol25.AllowNull = False
            'ts2.GridColumnStyles.Add(New DataGridBoolColumn) '(myDataCol25)
            .Add(New DataGridBoolColumn) '(myDataCol25)
            With .Item(4)
                .HeaderText = "May Delete"
                '.MappingName = "DeleteRights"
                .MappingName = "deleterights"
                .Width = 0.15 * Me.DataGrid2.Width
                .NullText = String.Empty
            End With

            'ts2.GridColumnStyles.Add(myDataCol21)
            .Add(myDataCol21)
            DataGrid2.TableStyles.Add(ts2)
        End With
        Me.DataGrid2.CaptionVisible = False


        ' TableRights_Enabler(False)
        'Add Databindings here


    End Sub

    Public Sub Load_SecurityRoles_Data()
        Dim tq As String

        If SecurityRoles_TransCommitted Then
            Get_SecurityRoles_Connection()
            SecurityRoles_Trans = SecurityRoles_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            SecurityRoles_Cmd.Transaction = SecurityRoles_Trans
            SecurityRoles_TransCommitted = False
        End If

        'Add Green List here

        tq = "EXEC sp_helprole"
        Try
            SecurityRoles_Cmd.CommandText = tq
            da_SecurityRoles.SelectCommand = SecurityRoles_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_SecurityRoles)
            da_SecurityRoles.Fill(ds_SecurityRoles, "SecurityRoles")
            Try
                da_SecurityRoles.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for SecurityRoles", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_SecurityRoles.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for SecurityRoles")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_SecurityRoles.UpdateCommand = New OdbcCommand(tq, SecurityRoles_Connection)
                ' 0. TITLE, 
                'da_SecurityRoles.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_SecurityRoles.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_SecurityRoles.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_SecurityRoles.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_SecurityRoles.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_SecurityRoles.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_SecurityRoles.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_SecurityRoles.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_SecurityRoles.UpdateCommand.Transaction = da_SecurityRoles.InsertCommand.Transaction

            End Try
            Try
                da_SecurityRoles.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for SecurityRoles")
                'da_SecurityRoles.DeleteCommand = New OdbcCommand("DELETE SecurityRoles WHERE SecurityRoles_KEY = ?", SecurityRoles_Connection)
                'da_SecurityRoles.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_SecurityRoles.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_SecurityRoles.DeleteCommand.Transaction = da_SecurityRoles.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access SecurityRoles - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SecurityRoles")
        End Try
    End Sub
    Public Function Get_SecurityRoles_Connection() As OdbcConnection
        Try
            SecurityRoles_Connection.Open()
            SecurityRoles_Cmd = SecurityRoles_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for SecurityRoles table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SecurityRoles_Connection
    End Function

    Public Sub Load_Rights_Data()
        Dim tq As String
        Dim i, z As Integer
        For z = 0 To TableNames.GetUpperBound(0)
            TableRights(z).TableName = TableNames(z).TableName
            TableRights(z).SelectRights = False
            TableRights(z).InsertRights = False
            TableRights(z).UpdateRights = False
            TableRights(z).DeleteRights = False
        Next
        If TableRights_TransCommitted Then
            Get_Rights_Connection()
            TableRights_Trans = Rights_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            Rights_Cmd.Transaction = TableRights_Trans
            TableRights_TransCommitted = False
        End If

        'Add Green List here
        Dim da_Rights As New OdbcDataAdapter
        Dim ds_Rights As New DataSet

        tq = "select TABLE_NAME, PRIVILEGE_TYPE from INFORMATION_SCHEMA.TABLE_PRIVILEGES where GRANTEE='" + ds_SecurityRoles.Tables(0).Rows(Math.Max(DataGrid1.CurrentRowIndex, 0))(0) + "' order by table_name"
        Try
            Rights_Cmd.CommandText = tq
            da_Rights.SelectCommand = Rights_Cmd
            da_Rights.Fill(ds_Rights, "Rights")
        Catch ex As Exception
            MsgBox("Error: Unable to access Rights - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Rights")
        End Try

        tq = "select distinct(TABLE_NAME), cast(0 as bit) as selectrights, cast(0 as bit) as insertrights,cast(0 as bit) as updaterights,cast(0 as bit) as deleterights from INFORMATION_SCHEMA.TABLE_PRIVILEGES order by table_name"
        Try
            Rights_Cmd.CommandText = tq
            da_TableRights.SelectCommand = Rights_Cmd
            da_TableRights.Fill(ds_TableRights, "TableRights")
        Catch ex As Exception
            MsgBox("Error: Unable to access Rights - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Rights")
        End Try

        For z = 0 To ds_Rights.Tables(0).Rows.Count - 1
            For i = 0 To TableRights.GetUpperBound(0)
                If ds_TableRights.Tables(0).Rows(i)(0).Trim.ToUpper = ds_Rights.Tables(0).Rows(z)(0).Trim.ToUpper Then
                    If ds_Rights.Tables(0).Rows(z)(1) = "SELECT" Then
                        ds_TableRights.Tables(0).Rows(i)(1) = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "INSERT" Then
                        ds_TableRights.Tables(0).Rows(i)(2) = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "UPDATE" Then
                        ds_TableRights.Tables(0).Rows(i)(3) = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "DELETE" Then
                        ds_TableRights.Tables(0).Rows(i)(4) = True
                    End If
                    Exit For
                End If
            Next
        Next



        For z = 0 To ds_Rights.Tables(0).Rows.Count - 1
            For i = 0 To TableRights.GetUpperBound(0)
                If TableRights(i).TableName.Trim.ToUpper = ds_Rights.Tables(0).Rows(z)(0) Then
                    If ds_Rights.Tables(0).Rows(z)(1) = "SELECT" Then
                        TableRights(i).SelectRights = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "INSERT" Then
                        TableRights(i).InsertRights = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "UPDATE" Then
                        TableRights(i).UpdateRights = True
                    ElseIf ds_Rights.Tables(0).Rows(z)(1) = "DELETE" Then
                        TableRights(i).DeleteRights = True
                    End If
                    Exit For
                End If
            Next
        Next


        AllTableRights.Rows.Clear()
        Dim r As Integer
        For r = 0 To TableRights.GetUpperBound(0)
            AllTableRights.Rows.Add(New Object() {TableRights(r).TableName, TableRights(r).SelectRights, TableRights(r).InsertRights, TableRights(r).UpdateRights, TableRights(r).DeleteRights})
        Next

    End Sub
    Private Function Get_Rights_Connection() As OdbcConnection
        Try
            Rights_Connection.Open()
            Rights_Cmd = Rights_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Rights table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Rights_Connection
    End Function

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged
        Check4RightsChanged()
        ds_TableRights.Clear()
        Load_Rights_Data()
    End Sub
    Private Sub Check4RightsChanged()

        Dim z, i As Integer
        Dim tq As String
        For z = 0 To TableRights.GetUpperBound(0)
            For i = 0 To ds_TableRights.Tables(0).Rows.Count - 1
                If TableRights(z).TableName.Trim.ToUpper = ds_TableRights.Tables(0).Rows(i)(0).Trim.ToUpper Then
                    If TableRights(z).SelectRights <> ds_TableRights.Tables(0).Rows(i)(1) Then
                        'update select rights
                        If ds_TableRights.Tables(0).Rows(i)(1) Then
                            tq = "GRANT SELECT ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        Else
                            tq = "REVOKE SELECT ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        End If
                        Rights_Cmd.CommandText = tq
                        Rights_Cmd.ExecuteNonQuery()
                    End If
                    If TableRights(z).InsertRights <> ds_TableRights.Tables(0).Rows(i)(2) Then
                        'update insert rights
                        If ds_TableRights.Tables(0).Rows(i)(2) Then
                            tq = "GRANT INSERT ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        Else
                            tq = "REVOKE INSERT ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        End If
                        Rights_Cmd.CommandText = tq
                        Rights_Cmd.ExecuteNonQuery()
                    End If
                    If TableRights(z).UpdateRights <> ds_TableRights.Tables(0).Rows(i)(3) Then
                        'update update rights
                        If ds_TableRights.Tables(0).Rows(i)(1) Then
                            tq = "GRANT UPDATE ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        Else
                            tq = "REVOKE UPDATE ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        End If
                        Rights_Cmd.CommandText = tq
                        Rights_Cmd.ExecuteNonQuery()
                    End If
                    If TableRights(z).DeleteRights <> ds_TableRights.Tables(0).Rows(i)(4) Then
                        'update delete rights
                        If ds_TableRights.Tables(0).Rows(i)(1) Then
                            tq = "GRANT DELETE ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        Else
                            tq = "REVOKE DELETE ON " + ds_TableRights.Tables(0).Rows(i)(0) + " TO '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'" 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,1]+'"'
                        End If
                        Rights_Cmd.CommandText = tq
                        Rights_Cmd.ExecuteNonQuery()
                    End If
                End If
            Next
        Next

    End Sub

    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(ds_SecurityRoles.Tables(0)).EndCurrentEdit()
            da_SecurityRoles.Update(ds_SecurityRoles.Tables(0))
            Try
                SecurityRoles_Trans.Commit()
                SecurityRoles_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to Commit SecurityRoles changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to SecurityRoles! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            Me.BindingContext(ds_TableRights.Tables(0)).EndCurrentEdit()
            da_TableRights.Update(ds_TableRights.Tables(0))
            Try
                TableRights_Trans.Commit()
                TableRights_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to Commit TableRights changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to TableRights! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
        SecurityRoles_Trans.Rollback()
        TableRights_Trans.Rollback()
        ds_SecurityRoles.Clear()
        ds_SecurityRoles.Dispose()
        ds_SecurityRoles = Nothing
        da_SecurityRoles.Dispose()
        da_SecurityRoles = Nothing
        ds_TableRights.Clear()
        ds_TableRights.Dispose()
        ds_TableRights = Nothing
        da_TableRights.Dispose()
        da_TableRights = Nothing
        SecurForm = Nothing
        MyBase.OnCancelClick(e)
    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(ds_SecurityRoles.Tables(0)).EndCurrentEdit()
            da_SecurityRoles.Update(ds_SecurityRoles.Tables(0))
            Try
                SecurityRoles_Trans.Commit()
                SecurityRoles_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to Commit SecurityRoles changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to SecurityRoles! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            Me.BindingContext(ds_TableRights.Tables(0)).EndCurrentEdit()
            da_TableRights.Update(ds_TableRights.Tables(0))
            Try
                TableRights_Trans.Commit()
                TableRights_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to Commit TableRights changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Unable to save changes to TableRights! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        ds_SecurityRoles.Clear()
        ds_SecurityRoles.Dispose()
        ds_SecurityRoles = Nothing
        da_SecurityRoles.Dispose()
        da_SecurityRoles = Nothing
        ds_TableRights.Clear()
        ds_TableRights.Dispose()
        ds_TableRights = Nothing
        da_TableRights.Dispose()
        da_TableRights = Nothing
        SecurForm = Nothing
        MyBase.OnOkClick(e)


    End Sub






    Private Sub g1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Insert.Click
        Dim Secur2Insert As New PPSmain.secur2_insert
        Secur2Insert.ShowDialog()
    End Sub

    Private Sub g1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Delete.Click
        Dim tq As String = "sp_helprolemember '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0) + "'"
        Dim da_MayDelete As New OdbcDataAdapter
        Dim ds_MayDelete As New DataSet
        Dim cmd As OdbcCommand
        Try
            cmd.CommandText = tq
            da_MayDelete.SelectCommand = Rights_Cmd
            da_MayDelete.Fill(ds_MayDelete, "users")
        Catch ex As Exception

        End Try
        Dim MayDelete As Boolean = ds_MayDelete.Tables(0).Rows.Count = 0 'oTables.eof
        Dim whoson As String
        If Not MayDelete Then
            whoson = ""
            Dim z As Integer
            For z = 0 To ds_MayDelete.Tables(0).Rows.Count - 1 'Do While .not.oTables.eof
                whoson = whoson + ds_MayDelete.Tables(0).Rows(z)(1).trim + Chr(13) + Chr(10)
            Next
        End If
        ds_MayDelete.Clear()
        ds_MayDelete.Dispose()
        ds_MayDelete = Nothing
        da_MayDelete.Dispose()
        da_MayDelete = Nothing
        If MayDelete Then
            tq = "sp_droprole '" + ds_SecurityRoles.Tables(0).Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(0).trim + "'"
            Rights_Cmd.CommandText = tq
            Rights_Cmd.ExecuteNonQuery()
            ds_SecurityRoles.Clear()
            Load_SecurityRoles_Data()
        Else
            MsgBox("The following logins must be removed from this role before the role can be deleted: " + whoson, MsgBoxStyle.OkOnly + MsgBoxStyle.Exclamation)
        End If


    End Sub
End Class








