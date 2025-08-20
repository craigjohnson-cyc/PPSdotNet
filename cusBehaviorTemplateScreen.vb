Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorTemplateScreen

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oTemplateScreen As cntTemplateScreen

    'Data Adapters
    Public daTemplate As New OdbcDataAdapter
    Public daSubTemplate As New OdbcDataAdapter

    'Data Sets
    Public dsTemplate As New DataSet
    Public dsSubTemplate As New DataSet

    'Connections
    Private TemplateConnection As New OdbcConnection(strconn)
    Private SubTemplateConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private TemplateInsertCmd As OdbcCommand
    Private TemplateUpdateCommand As OdbcCommand
    Private TemplateDeleteCommand As OdbcCommand
    Private SubTemplateInsertCommand As OdbcCommand
    Private SubTemplateUpdateCommand As OdbcCommand
    Private SubTemplateDeleteCommand As OdbcCommand
    Private TemplateCmd As OdbcCommand
    Private SubTemplateCmd As OdbcCommand

    'ODBC Transactions
    Dim TemplateTrans As OdbcTransaction
    Dim SubTemplateTrans As OdbcTransaction

    'Transaction Flags
    Public SubTemplateTransCommitted As Boolean
    Public TemplateTransCommitted As Boolean

    Private FirstTime As Boolean = True
    Public inedit As Boolean
    Private dg1Query As String
    Private dg2Query As String
    Private CanInsertTemplates As Boolean
    Private CanEditTemplates As Boolean
    Private CanDeleteTemplates As Boolean
    Public CanInsertSubTemplates As Boolean
    Private CanEditSubTemplates As Boolean
    Private CanDeleteSubTemplates As Boolean
    Friend WithEvents OpenFileDialog1 As System.Windows.Forms.OpenFileDialog
    Public wasPrefer As Boolean


    Friend Sub ActionOnTemplateScreen_Load(ByRef oCtrl As cntTemplateScreen, ByRef oForm As PPSDotNet.Form1)

        oTemplateScreen = oCtrl
        oMainForm = oForm

        If FirstTime Then
            FirstTime = False

            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            ShowTemps()
            FormatContainer()
        Else
            StartTemplateTransaction()
            StartSubTemplateTransaction()
        End If

        With oTemplateScreen
            .Visible = True

        End With 'oTemplateScreen
        oMainForm.Visible = True

    End Sub 'ActionOnTemplateScreen_Load

    Private Sub FormatContainer()
        SubTemplateTransCommitted = True
        TemplateTransCommitted = True
        Dim TemplateTypes(2) As String
        TemplateTypes(0) = ReferToPlan
        TemplateTypes(1) = "Review"
        TemplateTypes(2) = "Behavior Plan"

        With oTemplateScreen
            Dim I As Integer
            For I = 0 To TemplateTypes.GetUpperBound(0)
                .ListBox1.Items.Add(TemplateTypes(I))
            Next
            .ListBox1.SelectedIndex = TemplateScreenPage

            'if "(WP)"$thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),1]
            'thisform.gsel2.BOptions.enabled=.f.
            'thisform.gsel2.BCustom.enabled=.f.
            'End If

            CanInsertTemplates = permitted("PPSREPO", "INSERT")
            CanEditTemplates = permitted("PPSREPO", "UPDATE")
            CanDeleteTemplates = permitted("PPSREPO", "DELETE")
            .GSel1.HasOptions = CanEditTemplates
            .GSel1.HasCustom = CanEditTemplates

            CanInsertSubTemplates = permitted("SUBREPO", "INSERT")
            CanEditSubTemplates = permitted("SUBREPO", "UPDATE")
            CanDeleteSubTemplates = permitted("SUBREPO", "DELETE")
            .GSel2.HasOptions = CanEditSubTemplates 'And this.hasoptions
            .GSel2.HasCustom = CanEditSubTemplates '.and.this.hascustom

            .Gsel1.DataGrid.DataSource = dsTemplate
            .Gsel1.DataGrid.DataMember = "Template"

            'Set up datagrid 1
            '0. REPONAME, 
            '1. DESCRIPTIO, 
            '2. 0x AS TEMPLATEDOC, 
            '3. TEMPLATEDOC AS BINARYTEMP, 
            '4. PPSREP_KEY 
            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "Template"
            Dim myDataCol3 As New DataGridTextBoxColumn

            FormatGsel("Template", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Master Templates"
                    .MappingName = "reponame"
                    .Width = 0.95 * oTemplateScreen.GSel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oTemplateScreen.GSel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False

            .Gsel1.gInsert.Enabled = CanInsertTemplates
            .Gsel1.gEdit.Enabled = CanEditTemplates
            .Gsel1.gDelete.Enabled = CanDeleteTemplates
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            If .GSel1.HasOptions Then
                .GSel1.gOptions.Visible = True
                .GSel1.gOptions.Enabled = True
            End If
            If .GSel1.HasCustom Then
                .GSel1.gCustom.Visible = True
                .GSel1.gCustom.Enabled = True
            End If

            'thisform.gsel1.foreignkeycount = 2
            'declare thisform.gsel1.foreignkeyvalue[2]
            'declare thisform.gsel1.foreignkeyname[2]
            'thisform.gsel1.foreignkeyname[1]="SUBMENU"
            'thisform.gsel1.foreignkeyname[2]="REPOTYPE"
            'thisform.gsel1.foreignkeyvalue[1]="Planning"
            'thisform.gsel1.foreignkeyvalue[2]="Word"

            .Gsel2.DataGrid.DataSource = dsSubTemplate
            .Gsel2.DataGrid.DataMember = "SubTemplate"

            'Set up datagrid 2

            '0. DESCRIPTIO,  
            '1. DATAFILE, 
            '2. OUTPUTT, 
            '3. TEMPLATEFILENAME, 
            '4. 0x AS TEMPLATEDOC, 
            '5. TEMPLATEDOC AS BINARYTEMP, 
            '6. PPSREPO_KEY, 
            '7. SUBREPO_KEY FROM SUBREPO  
            Dim ts2 As New DataGridTableStyle
            ts2.PreferredRowHeight = 30
            ts2.MappingName = "SubTemplate"

            FormatGsel("SubTemplate", .GSel2)

            Dim myDataCol6 As New DataGridTextBoxColumn
            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Word Sub-templates"
                    .MappingName = "DESCRIPTIO"
                    .Width = 0.35 * oTemplateScreen.GSel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Data File:"
                    .MappingName = "DATAFILE"
                    .Width = 0.2 * oTemplateScreen.GSel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "File to send results to:"
                    .MappingName = "OUTPUTT"
                    .Width = 0.2 * oTemplateScreen.GSel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Template File:"
                    .MappingName = "TEMPLATEFILENAME"
                    .Width = 0.2 * oTemplateScreen.GSel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol6)
                oTemplateScreen.GSel2.DataGrid.TableStyles.Add(ts2)
            End With

            .GSel2.DataGrid.CaptionVisible = False
            .Gsel2.gInsert.Enabled = CanInsertSubTemplates
            .Gsel2.gEdit.Enabled = CanEditSubTemplates
            .Gsel2.gDelete.Enabled = CanDeleteSubTemplates
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False
            If .GSel2.HasOptions Then
                .GSel2.gOptions.Visible = True
                .GSel2.gOptions.Enabled = True
            End If
            If .GSel2.HasCustom Then
                .GSel2.gCustom.Visible = True
                .GSel2.gCustom.Enabled = True
            End If
            .Gsel1.DataGrid.ReadOnly = True
            .Gsel1.DataGrid.AllowNavigation = True
            .Gsel2.DataGrid.ReadOnly = True
            .Gsel2.DataGrid.AllowNavigation = True

        End With 'oTemplateScreen
    End Sub
    Private Sub StartTemplateTransaction()
        GetTemplateConnection()
        TemplateTrans = TemplateConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        TemplateCmd.Transaction = TemplateTrans
        TemplateTransCommitted = False
    End Sub
    Private Sub LoadTemplateData()

        If TemplateTransCommitted Then
            StartTemplateTransaction()
        End If
        '0. REPONAME, 
        '1. DESCRIPTIO, 
        '2. 0x AS TEMPLATEDOC, 
        '3. TEMPLATEDOC AS BINARYTEMP, 
        '4. PPSREP_KEY 
        Try
            TemplateCmd.CommandText = dg1Query
            daTemplate.SelectCommand = TemplateCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daTemplate)
            'oConnection.begintransaction()
            daTemplate.Fill(dsTemplate, "Template")
            Try
                daTemplate.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert Command for Templates", MsgBoxStyle.OkOnly)
            End Try
            Try
                daTemplate.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Templates", MsgBoxStyle.OkOnly)
            End Try
            Try
                daTemplate.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Templates", MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access PPSREPO table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PPSREPO")
        End Try

    End Sub
    Private Sub StartSubTemplateTransaction()
        GetSubTemplateConnection()
        SubTemplateTrans = SubTemplateConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SubTemplateCmd.Transaction = SubTemplateTrans
        SubTemplateTransCommitted = False
    End Sub
    Private Sub LoadSubTemplateData()
        If SubTemplateTransCommitted Then
            StartSubTemplateTransaction()
        End If
        '0. DESCRIPTIO,  
        '1. DATAFILE, 
        '2. OUTPUTT, 
        '3. TEMPLATEFILENAME, 
        '4. 0x AS TEMPLATEDOC, 
        '5. TEMPLATEDOC AS BINARYTEMP, 
        '6. PPSREPO_KEY, 
        '7. SUBREPO_KEY FROM SUBREPO  
        Try
            SubTemplateCmd.CommandText = dg2Query
            daSubTemplate.SelectCommand = SubTemplateCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSubTemplate)
            'oConnection.begintransaction()
            daSubTemplate.Fill(dsSubTemplate, "SubTemplate")
            Try
                daSubTemplate.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Sub Templates", MsgBoxStyle.OkOnly)
            End Try
            Try
                daSubTemplate.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update command for Sub Templates", MsgBoxStyle.OkOnly)
            End Try
            Try
                daSubTemplate.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete command for Sub Templates", MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access SUBREPO table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SUBREPO")
        End Try
    End Sub
    Private Function GetTemplateConnection() As OdbcConnection
        Try
            TemplateConnection.Open()
            TemplateCmd = TemplateConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return TemplateConnection
    End Function
    Private Function GetSubTemplateConnection() As OdbcConnection
        Try
            SubTemplateConnection.Open()
            SubTemplateCmd = SubTemplateConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SubTemplateConnection
    End Function
    Private Sub ShowTemps()
        dsTemplate.Clear()
        dsSubTemplate.Clear()
        With oTemplateScreen
            If .ListBox1.SelectedIndex = 2 Then
                dg1Query = "SELECT REPONAME, DESCRIPTIO, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREP_KEY FROM PPSREPO WHERE LEFT(UPPER(REPOTYPE),5)='WORD ' AND UPPER(REPONAME) LIKE '%BEHAVIOR%'"
                LoadTemplateData()
                If dsTemplate.Tables(0).Rows.Count > 0 Then 'gsel1.rowcount > 0 Then
                    'gsel2.foreignkeyvalue[1]=gsel1.dataray[1,5]
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(0)(4).ToString.Trim 'ltrim(str(gsel1.dataray[1,5]))
                Else
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
                End If
                LoadSubTemplateData()
            ElseIf .ListBox1.SelectedIndex = 1 Then
                dg1Query = "SELECT REPONAME, DESCRIPTIO, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREP_KEY FROM PPSREPO WHERE LEFT(UPPER(REPOTYPE),5)='WORD ' AND UPPER(REPONAME) LIKE '%REVIEW%'"
                LoadTemplateData()
                If dsTemplate.Tables(0).Rows.Count > 0 Then ' gsel1.rowcount > 0 Then
                    'gsel2.foreignkeyvalue[1]=gsel1.dataray[1,5]
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(0)(4).ToString.Trim 'ltrim(str(gsel1.dataray[1,5]))
                Else
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
                End If
                LoadSubTemplateData()
            ElseIf .ListBox1.SelectedIndex = 0 Then
                dg1Query = "SELECT REPONAME, DESCRIPTIO, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREP_KEY FROM PPSREPO WHERE LEFT(UPPER(REPOTYPE),5)='WORD ' AND NOT (UPPER(REPONAME) LIKE '%BEHAVIOR%' OR UPPER(REPONAME) LIKE '%REVIEW%')"
                LoadTemplateData()
                If dsTemplate.Tables(0).Rows.Count > 0 Then ' gsel1.rowcount > 0 Then
                    'gsel2.foreignkeyvalue[1]=gsel1.dataray[1,5]
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(0)(4).ToString.Trim 'ltrim(str(gsel1.dataray[1,5]))
                Else
                    dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
                End If
                LoadSubTemplateData()
            End If
        End With 'oTemplateScreen
    End Sub

    Private Sub PerformLogicBindings()
        With oTemplateScreen
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .GSel1.gCustom.Click, AddressOf ActionOn_Gsel1_Custom_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .GSel2.gCustom.Click, AddressOf ActionOn_Gsel2_Custom_Click
            AddHandler .ListBox1.SelectedIndexChanged, AddressOf ActionOn_ListBox1_SelectedIndexChanged

        End With 'oTemplateScreen
    End Sub
    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        oTemplateScreen.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
        daTemplate.Update(dsTemplate.Tables("Template"))
        'dsTemplate.Clear()
        'LoadTemplateData()
        dsSubTemplate.Clear()
        With oTemplateScreen
            If dsTemplate.Tables(0).Rows.Count > 0 Then
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(4).ToString.Trim 'ltrim(str(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),5]))
            Else
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
            End If
            LoadSubTemplateData()
            If dsTemplate.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).indexof("(WP)") > 0 Then '"(WP)"$thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),1]
                .GSel2.gOptions.Enabled = False
                .GSel2.gCustom.Enabled = False
            Else
                .GSel2.gInsert.Enabled = CanInsertSubTemplates
                .GSel2.gEdit.Enabled = CanEditSubTemplates
                .GSel2.gDelete.Enabled = CanDeleteSubTemplates
                .GSel2.gOptions.Enabled = .GSel2.HasOptions
                .GSel2.gCustom.Enabled = .GSel2.HasCustom
            End If
        End With 'oTemplateScreen
    End Sub
    'Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged
    '    .BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
    '    daSubTemplate.Update(dsSubTemplate.Tables("SubTemplate"))
    '    dsSubTemplate.Clear()
    '    LoadSubTemplateData()

    'End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            ' commit SubTemplateations
            oTemplateScreen.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
            SubTemplateTrans.Commit()
            SubTemplateTransCommitted = True
            dsSubTemplate.Tables("SubTemplate").Rows(oTemplateScreen.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
            dropconn(SubTemplateConnection)
            ' commit Template
            oTemplateScreen.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
            TemplateTrans.Commit()
            TemplateTransCommitted = True
            dsTemplate.Tables("Template").Rows(oTemplateScreen.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
            dropconn(TemplateConnection)
            dsTemplate.Clear()
            ' reload data
            LoadTemplateData()
            dsSubTemplate.Clear()
            LoadSubTemplateData()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

    End Sub
    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            ' commit SubTemplateations
            oTemplateScreen.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
            SubTemplateTrans.Commit()
            SubTemplateTransCommitted = True
            dsSubTemplate.Tables("SubTemplate").Rows(oTemplateScreen.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
            dropconn(SubTemplateConnection)
            ' commit Template
            oTemplateScreen.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
            TemplateTrans.Commit()
            TemplateTransCommitted = True
            dsTemplate.Tables("Template").Rows(oTemplateScreen.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
            dropconn(TemplateConnection)
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsTemplate.Clear()
        dsTemplate.Dispose()
        dsTemplate = Nothing
        daTemplate.Dispose()
        daTemplate = Nothing
        dsSubTemplate.Clear()
        dsSubTemplate.Dispose()
        dsSubTemplate = Nothing
        daSubTemplate.Dispose()
        daSubTemplate = Nothing
    End Sub
    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        TemplateTrans.Rollback()
        SubTemplateTrans.Rollback()
        dsTemplate.Clear()
        dsTemplate.Dispose()
        dsTemplate = Nothing
        daTemplate.Dispose()
        daTemplate = Nothing
        dsSubTemplate.Clear()
        dsSubTemplate.Dispose()
        dsSubTemplate = Nothing
        daSubTemplate.Dispose()
        daSubTemplate = Nothing
    End Sub
    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            .GSel1.DataGrid.ReadOnly = False
            inedit = 0
            '0. REPONAME, 
            '1. DESCRIPTIO, 
            '2. 0x AS TEMPLATEDOC, 
            '3. TEMPLATEDOC AS BINARYTEMP, 
            '4. PPSREP_KEY 
            Try
                .BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
                .BindingContext(dsTemplate.Tables("Template")).Position = .BindingContext(dsTemplate.Tables("Template")).Count - 1
                .BindingContext(dsTemplate.Tables("Template")).AddNew()
                .BindingContext(dsTemplate.Tables("Template")).Position = .BindingContext(dsTemplate.Tables("Template")).Count - 1
                dsTemplate.Tables("Template").Rows(.BindingContext(dsTemplate.Tables("Template")).Position)(0) = ""
                dsTemplate.Tables("Template").Rows(.BindingContext(dsTemplate.Tables("Template")).Position)(1) = ""
                dsTemplate.Tables("Template").Rows(.BindingContext(dsTemplate.Tables("Template")).Position)(2) = "0x"
                dsTemplate.Tables("Template").Rows(.BindingContext(dsTemplate.Tables("Template")).Position)(3) = ""
                dsTemplate.Tables("Template").Rows(.BindingContext(dsTemplate.Tables("Template")).Position)(4) = -1
                .GSel1.DataGrid.Refresh()
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsTemplate.Tables("Template")).Count - 1
                .Refresh()
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex)(4) = GetaKey("PPSrepo")
            Catch ex As Exception

            End Try
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            LoadSubTemplateData()
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.gDelete.Enabled = False
        End With 'oTemplateScreen

    End Sub

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTemplateScreen
            If "" <> dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim And "" <> dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daTemplate.Update(dsTemplate.Tables("Template"))
                .GSel1.gDelete.Visible = True 'permitted("Template", "Delete")
                .GSel1.gInsert.Visible = True 'permitted("Template", "Insert")
                .GSel1.gEdit.Visible = True 'permitted("Template", "Update")
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                inedit = 1
                .GSel2.gInsert.Enabled = dsTemplate.Tables(0).Rows.Count > 0 And CanInsertSubTemplates
                .GSel2.gEdit.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanEditSubTemplates
                .GSel2.gDelete.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanDeleteSubTemplates
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Template number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTemplateScreen
            dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            inedit = 1
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.gDelete.Enabled = False
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTemplateScreen
            .BindingContext(dsTemplate.Tables("Template")).CancelCurrentEdit()
            dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsTemplate.Tables("Template")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel2.gInsert.Enabled = dsTemplate.Tables(0).Rows.Count > 0 And CanInsertSubTemplates
            .GSel2.gEdit.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanEditSubTemplates
            .GSel2.gDelete.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanDeleteSubTemplates
            inedit = 0
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oTemplateScreen
    End Sub
    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTemplateScreen
            .BindingContext(dsTemplate.Tables("Template")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
        End With 'oTemplateScreen
    End Sub
    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            If .GSel1.DataGrid.CurrentRowIndex >= 0 Then 'thisform.gsel1.list.listindex > 0 Then
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                Dim oWord As Object
                Dim gotWord As Boolean = False
                If (Not dsTemplate.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).indexof("Word") > 0) And _
                   (wp2use = "WPWIN" Or dsTemplate.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).indexof("WP") > 0) Then
                    '    declare long WinExec in Win32API String
                    '    If isfile(wordperfectexe) Then
                    '      wret=Winexec('"'+wordperfectexe+'"')
                    '    End If
                    '    *run /n &wordexe
                Else
                    Try
                        oWord = CreateObject("Word.Application")
                        gotWord = True
                        oWord.visible = True
                    Catch ex As Exception
                        MsgBox("Unable to open Microsoft Word: " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Launch MS Word")
                    End Try
                    '    *oWord = CreateObject("word.application")
                    '    waserror=on("ERROR")
                    '    gotword=.t.
                    '    on error gotword=.f.
                    '    oWord = CreateObject("word.application")
                    '    If Not gotword Then
                    '      gotword=.t.
                    '      oWord = GetObject(, "Word.Application")
                    '      If Not gotword Then
                    '        gotword=.t.
                    '        Declare Long WinExec in Win32API String
                    '        wret = Winexec(mswordexe)
                    '        oWord = GetObject(, "Word.Application")
                    '      End If
                    '    End If
                    '    on error &waserror
                End If
                wasPrefer = prefer_wp
                Dim path As String = Environment.GetEnvironmentVariable("Temp")
                Dim SaveName As String = path + "TEMPTEMP.DOC"
                Dim FoundDoc As Boolean = dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(3).getlength(0) > 0

                Dim oFileStream As System.IO.FileStream
                oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
                oFileStream.Write(dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(3), 0, dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(3).Length - 1)
                oFileStream.Close()

                Dim sErr As String
                If (Not dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(0).indexof("(Word)") > 0 And _
                   (wp2use = "WPWIN" Or _
                   dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(0).indexof("(WP)") > 0)) Then
                    prefer_wp = True
                    Dim PreferredWPversion As String
                    If PreferredWPversion = "WPWIN12" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin12_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN11" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin11_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN10" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin10_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN9" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin9_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN8" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin8_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN7" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin7_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    ElseIf PreferredWPversion = "WPWIN" Then
                        '      retry = 50
                        '      Do While retry > 0
                        '        ddehandle = ddeinitiate("WPWin60_Macros", "Commands")
                        '        If ddehandle <> -1 Then
                        '          exit
                        '        End If
                        '        wc = pauser(1)
                        '        retry = retry - 1
                        '      enddo()
                        '      runme='FileOpen(Filename:"'+savename+'")'
                        '      maxed4 = ddeexecute(ddehandle, runme)
                    End If
                Else
                    With oWord
                        .Visible = True
                        .WindowState = wdWindowStateMaximize
                        If FoundDoc Then
                            .Documents.Open(SaveName)
                        Else
                            .Documents.Add()
                            .ActiveDocument.SaveAs(SaveName)
                        End If
                        .ActiveWindow.DisplayScreenTips = 0
                        .ActiveWindow.View.ShowFieldCodes = 1
                        .Options.PrintFieldCodes = 1
                        .Application.Activate()
                    End With
                End If
                Dim Msg As String = "Click OK when done with Word"
                Dim nAnswer As MsgBoxResult
                nAnswer = MsgBox(Msg, MsgBoxStyle.OkOnly)
                If nAnswer = MsgBoxResult.Yes Then
                    oWord.ActiveDocument.Save()
                    oWord.Application.Quit()
                    oWord = Nothing
                    sErr = ""
                    dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(3) = GetFileContents(SaveName, sErr)
                    If sErr = "" Then
                        'Debug.WriteLine("File Saved!")
                    Else
                        MsgBox("Error Saving File: " & sErr, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End If

                End If
                '  *nAnswer = timedmessage(Msg)
                '  do form wordup
                '  If VarType(oWord) = "O" Then
                '    If Type("oWord.visible") = "L" Then
                '      oWord.ActiveDocument.Save()
                '      oWord.Application.Quit()
                '    End If
                '  Else
                '    maxed=ddeexecute(ddehandle,'ExitWordPerfect ()')
                '    st = subs(time(), 1, 8)
                '    Do While st = subs(time(), 1, 8)
                '    enddo()
                '    st = subs(time(), 1, 8)
                '    Do While st = subs(time(), 1, 8)
                '    enddo()
                '  endif
                '  oWord = ""
                '  *release oWord
                '  binstr = filetostr(savename)
                '  ct = Len(binstr)
                '  hexresult = Space((ct * 2) + 2)
                '  retval=bin2hex(@binstr,@hexresult,ct)
                '  thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),3]=hexresult
                '  _SCREEN.Closable=.t.
                '  this.Parent.postedits(.f.)
                '  thisform.nowingsel=.f.
                '  this.Enabled=.t.
                prefer_wp = wasPrefer
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daTemplate.Update(dsTemplate.Tables("Template"))
            End If
        End With 'oTemplateScreen

    End Sub

    Friend Sub ActionOn_Gsel1_Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            'MsgBox("Yea Right!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "You must be Kidding!")
            If .GSel1.DataGrid.CurrentRowIndex >= 0 Then 'thisform.gsel1.list.listindex > 0 Then
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                '  dimension this.parent.beforeimage[alen(this.parent.dataray,1),alen(this.parent.dataray,2)]
                '            acopy(this.parent.dataray, this.parent.beforeimage)
                '  thisform.nowingsel=.t.
                '            thisform.livegsel = this.parent
                Dim cancontinue As Boolean = True
                Dim SaveName As String = ""
                Dim myStream As Stream
                OpenFileDialog1.InitialDirectory = "c:\"
                OpenFileDialog1.Filter = "M97 files (*.m97)|*.M97|Merge files (*.mrg)|*.MRG|Doc files (*.doc)|*.DOC|PRI files (*.pri)|*.PRI|WP files (*.WPD)|*.WPD"
                OpenFileDialog1.FilterIndex = 2
                OpenFileDialog1.RestoreDirectory = True

                If OpenFileDialog1.ShowDialog() = DialogResult.OK Then
                    myStream = OpenFileDialog1.OpenFile()
                    If Not (myStream Is Nothing) Then
                        'Dim fileName As [String] = OpenFileDialog1.FileName
                        ' Insert code to read the stream here.
                        'dsTemplate.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex >= 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(3), 0, dsTemplate.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex >= 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(3) = mystream.read
                        'Dim myStr As String
                        'myStr = myStream.Read(, 0, myStream.Length - 1)
                        'If fileNa.Length <> 0 Then
                        'Try
                        'myStr = GetFileContents(fileName)
                        'Catch
                        'end Try
                        Dim bfr(myStream.Length - 1) As Byte
                        myStream.Read(bfr, 0, myStream.Length - 1)
                        'Dim encoder As New System.Text.ASCIIEncoding
                        dsTemplate.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(3) = bfr
                    End If
                    myStream.Close()
                End If
                dsTemplate.Tables("Template").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daTemplate.Update(dsTemplate.Tables("Template"))
            End If
        End With 'oTemplateScreen

        '    Do While cancontinue
        '        SaveName = OpenFileDialog("M97,MRG,DOC,PRI,WPD")
        '        If "" <> SaveName Then
        '            '                    foundfile = adir(wcray, savename) > 0
        '            '                    If foundfile Then
        '            '                        binstr = filetostr(savename)
        '            '                        ct = Len(binstr)
        '            '                        hexresult = Space((ct * 2) + 2)
        '            '        retval=bin2hex(@binstr,@hexresult,ct)
        '            '        thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),3]=hexresult
        '            '        thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),4]=binstr
        '            '        this.Parent.postedits(.f.)
        '            '        thisform.nowingsel=.f.
        '            '        cancontinue=.f.
        '            '                    Else
        '            '                        usersaid = timedmessage("file " + savename + " does not exist.  Click OK to enter another file or Cancel to abandon import", 65)
        '            '                        If usersaid = 2 Then
        '            '          cancontinue=.f.
        '            '                        Else
        '            '                            savename = ""
        '            '                        End If
        '            '                    End If
        '        Else
        '            cancontinue = False
        '        End If
        '    Loop
        'End If


    End Sub
    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            inedit = 0
            '0. DESCRIPTIO,  
            '1. DATAFILE, 
            '2. OUTPUTT, 
            '3. TEMPLATEFILENAME, 
            '4. 0x AS TEMPLATEDOC, 
            '5. TEMPLATEDOC AS BINARYTEMP, 
            '6. PPSREPO_KEY, 
            '7. SUBREPO_KEY FROM SUBREPO  
            Try
                .BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
                .BindingContext(dsSubTemplate.Tables("SubTemplate")).Position = .BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
                .BindingContext(dsSubTemplate.Tables("SubTemplate")).AddNew()
                .BindingContext(dsSubTemplate.Tables("SubTemplate")).Position = .BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsSubTemplate.Tables("SubTemplate")).Position
                dsSubTemplate.Tables(0).Rows(NewRowDex)(0) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(1) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(2) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(3) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(4) = "0x"
                dsSubTemplate.Tables(0).Rows(NewRowDex)(5) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(6) = ""
                dsSubTemplate.Tables(0).Rows(NewRowDex)(7) = -1

                .GSel2.DataGrid.Refresh()
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
                .Refresh()
                dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex)(11) = GetaKey("SubTemplateations")
            Catch ex As Exception

            End Try
            .GSel2.gDelete.Visible = False
            .GSel2.gOptions.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
            .GSel1.gOptions.Enabled = False
            .GSel1.gCustom.Enabled = False
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = False
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            If "" <> dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim And "" <> dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then
                dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daSubTemplate.Update(dsSubTemplate.Tables("SubTemplate"))
                .GSel2.gDelete.Visible = False
                .GSel2.gOptions.Visible = False
                .GSel2.gInsert.Visible = False
                .GSel2.gEdit.Visible = False
                .GSel2.gOK.Visible = True
                .GSel2.gCancel.Visible = True
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot enter a blank record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = 2 Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            .BindingContext(dsSubTemplate.Tables("SubTemplate")).CancelCurrentEdit()
            dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsSubTemplate.Tables("SubTemplate")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Enabled = permitted("Subrepo", "Delete")
            .GSel2.gOptions.Enabled = True
            .GSel2.gInsert.Enabled = permitted("Subrepo", "Insert")
            .GSel2.gEdit.Enabled = permitted("Subrepo", "Update")
            .GSel2.gDelete.Visible = True
            .GSel2.gOptions.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            inedit = 0
            .GSel1.gDelete.Enabled = permitted("Subrepo", "Delete")
            .GSel1.gOptions.Enabled = True
            .GSel1.gInsert.Enabled = permitted("Subrepo", "Insert")
            .GSel1.gEdit.Enabled = permitted("Subrepo", "Update")
            .GSel1.gDelete.Visible = True
            .GSel1.gOptions.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTemplateScreen
            'stashcurrentrow()
            dsSubTemplate.Tables("SubTemplate").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.gDelete.Visible = False
            .GSel2.gOptions.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            inedit = 1
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
            .GSel1.gOptions.Enabled = False
            .GSel1.gCustom.Enabled = False
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = False
        End With 'oTemplateScreen
    End Sub
    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        oTemplateScreen.BindingContext(dsSubTemplate.Tables("SubTemplate")).RemoveAt(oTemplateScreen.GSel2.DataGrid.CurrentRowIndex)
    End Sub
    Friend Sub ActionOn_Gsel2_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                Dim oWord As Object
                Dim gotWord As Boolean = False
                Try
                    oWord = CreateObject("Word.Application")
                    gotWord = True
                    oWord.visible = True
                Catch ex As Exception
                    MsgBox("Unable to open Microsoft Word: " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Launch MS Word")
                End Try

                '*  oWord = CreateObject("word.application")
                '  waserror=on("ERROR")
                '  gotword=.t.
                '  on error gotword=.f.
                '            oWord = CreateObject("word.application")
                '            If Not gotword Then
                '    gotword=.t.
                '                oWord = GetObject(, "Word.Application")
                '                If Not gotword Then
                '      gotword=.t.
                '      Declare Long WinExec in Win32API String
                '                    wret = Winexec(mswordexe)
                '                    oWord = GetObject(, "Word.Application")
                '                End If
                '            End If
                '  on error &waserror

                Dim path As String = Environment.GetEnvironmentVariable("Temp")
                Dim SaveName As String = path + "TEMPTMP2.DOC"
                Dim FoundDoc As Boolean = dsSubTemplate.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, .GSel2.DataGrid.CurrentRowIndex, 0))(5).getlength(0) > 0
                '  strtofile(thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),6],savename)
                Dim oFileStream As System.IO.FileStream
                oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
                oFileStream.Write(dsSubTemplate.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, .GSel2.DataGrid.CurrentRowIndex, 0))(5), 0, dsSubTemplate.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, .GSel2.DataGrid.CurrentRowIndex, 0))(5).Length - 1)
                oFileStream.Close()

                '  *thisform.filefrombinaryfield=.t.
                '  didsave=.f.
                If gotWord Then
                    With oWord
                        .Visible = True
                        .WindowState = wdWindowStateMaximize
                        If FoundDoc Then
                            .Documents.Open(SaveName)
                        Else
                            .Documents.Add()
                            .ActiveDocument.SaveAs(SaveName)
                        End If
                        .ActiveWindow.DisplayScreenTips = 0
                        .ActiveWindow.View.ShowFieldCodes = 1
                        .Options.PrintFieldCodes = 1
                        .Application.Activate()
                    End With
                    Dim Msg As String = "Click OK when done with Word"
                    Dim nAnswer As MsgBoxResult
                    Dim sErr As String
                    nAnswer = MsgBox(Msg, MsgBoxStyle.OkOnly)
                    If nAnswer = MsgBoxResult.Yes Then
                        oWord.ActiveDocument.Save()
                        oWord.Application.Quit()
                        oWord = Nothing
                        sErr = ""
                        dsSubTemplate.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, .GSel2.DataGrid.CurrentRowIndex, 0))(5) = GetFileContents(SaveName, sErr)
                        If sErr = "" Then
                            'Debug.WriteLine("File Saved!")
                        Else
                            MsgBox("Error Saving File: " & sErr, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End If

                    End If
                End If
                dsSubTemplate.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daSubTemplate.Update(dsSubTemplate.Tables(0))
                '            binstr = filetostr(savename)
                '            ct = Len(binstr)
                '            hexresult = Space((ct * 2) + 2)
                '  retval=bin2hex(@binstr,@hexresult,ct)
                '  thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),5]=hexresult
                '  thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),6]=binstr
                '  _SCREEN.Closable=.t.
                '  this.Parent.postedits(.f.)
                '  thisform.nowingsel=.f.
                '  this.enabled=.t.
            End If
        End With 'oTemplateScreen

    End Sub

    Friend Sub ActionOn_Gsel2_Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oTemplateScreen
            MsgBox("Yea Right!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "You must be Kidding!")
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dsSubTemplate.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                Dim cancontinue As Boolean = True
                Dim SaveName As String = ""
                Dim myStream As Stream
                OpenFileDialog1.InitialDirectory = "c:\"
                OpenFileDialog1.Filter = "M97 files (*.m97)|*.M97|Merge files (*.mrg)|*.MRG|Doc files (*.doc)|*.DOC|PRI files (*.pri)|*.PRI|WP files (*.WPD)|*.WPD"
                OpenFileDialog1.FilterIndex = 2
                OpenFileDialog1.RestoreDirectory = True

                If OpenFileDialog1.ShowDialog() = DialogResult.OK Then
                    myStream = OpenFileDialog1.OpenFile()
                    If Not (myStream Is Nothing) Then
                        Dim bfr(myStream.Length - 1) As Byte
                        myStream.Read(bfr, 0, myStream.Length - 1)
                        dsSubTemplate.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, .GSel2.DataGrid.CurrentRowIndex, 0))(5) = bfr
                    End If

                    Dim I As Integer
                    I = 1
                    I = 2
                    I = 3

                    myStream.Close()
                End If
                '  dimension this.parent.beforeimage[alen(this.parent.dataray,1),alen(this.parent.dataray,2)]
                '            acopy(this.parent.dataray, this.parent.beforeimage)
                '  thisform.nowingsel=.t.
                '            thisform.livegsel = this.parent
                '  cancontinue=.t.
                '            Do While cancontinue
                '                savename = getfile("M97,MRG,DOC,PRI,WPD,FRM")
                '                If "" <> savename Then
                '                    foundfile = adir(wcray, savename) > 0
                '                    If foundfile Then
                '                        binstr = filetostr(savename)
                '                        ct = Len(binstr)
                '                        hexresult = Space((ct * 2) + 2)
                '        retval=bin2hex(@binstr,@hexresult,ct)
                '        thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),5]=hexresult
                '        thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),6]=binstr
                '        this.Parent.postedits(.f.)
                '        thisform.nowingsel=.f.
                '        cancontinue=.f.
                '                    Else
                '                        usersaid = timedmessage("file " + savename + " does not exist.  Click OK to enter another file or Cancel to abandon import", 65)
                '                        If usersaid = 2 Then
                '          cancontinue=.f.
                '                        Else
                '                            savename = ""
                '                        End If
                '                    End If
                '                Else
                '      cancontinue=.f.
                '                End If
                '                enddo()
                dsSubTemplate.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daSubTemplate.Update(dsTemplate.Tables(0))
            End If
        End With 'oTemplateScreen
    End Sub

    Friend Sub ActionOn_ListBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        ShowTemps()
    End Sub


End Class
