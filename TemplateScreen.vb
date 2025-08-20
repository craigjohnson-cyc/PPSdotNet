Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class TemplateScreen
    Public origHeight As Integer
    Public origWidth As Integer
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2Ok As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents ListBox1 As System.Windows.Forms.ListBox
    Friend WithEvents g1Custom As System.Windows.Forms.Button
    Friend WithEvents g1Options As System.Windows.Forms.Button
    Friend WithEvents g2Custom As System.Windows.Forms.Button
    Friend WithEvents g2Options As System.Windows.Forms.Button
    Public MouseIsDown = 0
    Public TemplateInsertCmd, TemplateUpdateCommand, TemplateDeleteCommand, SubTemplateInsertCommand, SubTemplateUpdateCommand, SubTemplateDeleteCommand As OdbcCommand
    Public daTemplate As New OdbcDataAdapter
    Public dsTemplate As New DataSet
    Public daSubTemplate As New OdbcDataAdapter
    Public dsSubTemplate As New DataSet
    Public inedit As Boolean
    Private TemplateConnection As New OdbcConnection(strconn)
    Private TemplateCmd As OdbcCommand
    Dim TemplateTrans As OdbcTransaction
    Private SubTemplateConnection As New OdbcConnection(strconn)
    Private SubTemplateCmd As OdbcCommand
    Dim SubTemplateTrans As OdbcTransaction
    Public SubTemplateTransCommitted, TemplateTransCommitted As Boolean
    Public dg1Query, dg2Query As String
    Public CanInsertTemplates, CanEditTemplates, CanDeleteTemplates, HasTemplateOptions, HasTemplateCustom As Boolean
    Public CanInsertSubTemplates, CanEditSubTemplates, CanDeleteSubTemplates, HasSubTemplateOptions, HasSubTemplateCustom As Boolean
    Friend WithEvents OpenFileDialog1 As System.Windows.Forms.OpenFileDialog
    Public wasPrefer As Boolean

    Private Sub TemplateScreen_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        TemplateScreenForm = Me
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
        MyBase.btnSpellChkr.Enabled = False

        SubTemplateTransCommitted = True
        TemplateTransCommitted = True
        Dim TemplateTypes(2) As String
        TemplateTypes(0) = ReferToPlan
        TemplateTypes(1) = "Review"
        TemplateTypes(2) = "Behavior Plan"
        Dim I As Integer
        For I = 0 To TemplateTypes.GetUpperBound(0)
            ListBox1.Items.Add(TemplateTypes(I))
        Next
        ListBox1.SelectedIndex = TemplateScreenPage
        ShowTemps()
        'if "(WP)"$thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),1]
        'thisform.gsel2.BOptions.enabled=.f.
        'thisform.gsel2.BCustom.enabled=.f.
        'End If

        CanInsertTemplates = permitted("PPSREPO", "INSERT")
        CanEditTemplates = permitted("PPSREPO", "UPDATE")
        CanDeleteTemplates = permitted("PPSREPO", "DELETE")

        CanInsertSubTemplates = permitted("SUBREPO", "INSERT")
        CanEditSubTemplates = permitted("SUBREPO", "UPDATE")
        CanDeleteSubTemplates = permitted("SUBREPO", "DELETE")

        Me.DataGrid1.DataSource = dsTemplate
        Me.DataGrid1.DataMember = "Template"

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
        With ts1.GridColumnStyles
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Master Templates"
                .MappingName = "reponame"
                .Width = 0.95 * Me.DataGrid1.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With
            ts1.GridColumnStyles.Add(myDataCol3)
            DataGrid1.TableStyles.Add(ts1)
        End With
        HasTemplateOptions = CanEditTemplates 'And this.hasoptions
        HasTemplateCustom = CanEditTemplates '.and.this.hascustom
        Dim ratio As Double
        Dim g1ButtonCount As Integer = 3
        If HasTemplateOptions Then
            g1ButtonCount = g1ButtonCount + 1
        End If
        If HasTemplateCustom Then
            g1ButtonCount = g1ButtonCount + 1
        End If
        ratio = (100 / g1ButtonCount) * 0.01
        Me.DataGrid1.CaptionVisible = False
        Me.g1Insert.Width = Me.DataGrid1.Width * ratio
        Me.g1Edit.Left = Me.g1Insert.Left + Me.g1Insert.Width + 1
        Me.g1Edit.Width = Me.DataGrid1.Width * ratio
        Me.g1Delete.Width = Me.DataGrid1.Width * ratio
        Me.g1Delete.Left = Me.g1Edit.Left + Me.g1Edit.Width + 1
        If HasTemplateOptions Then
            If HasTemplateCustom Then
                Me.g1Options.Width = Me.DataGrid1.Width * ratio
                Me.g1Options.Left = Me.g1Delete.Left + Me.g1Delete.Width + 1
                Me.g1Custom.Width = Me.DataGrid1.Width * ratio
                Me.g1Custom.Left = Me.g1Options.Left + Me.g1Options.Width + 1
            Else
                Me.g1Options.Width = Me.DataGrid1.Width * ratio
                Me.g1Options.Left = Me.g1Delete.Left + Me.g1Delete.Width + 1
            End If
        Else
            If HasTemplateCustom Then
                Me.g1Custom.Width = Me.DataGrid1.Width * ratio
                Me.g1Custom.Left = Me.g1Delete.Left + Me.g1Delete.Width + 1
            End If
        End If
        Me.g1OK.Width = Me.DataGrid1.Width * 0.5
        Me.g1Cancel.Width = Me.g1OK.Width
        Me.g1OK.Left = Me.DataGrid1.Left
        Me.g1Cancel.Left = Me.g1OK.Left + Me.g1OK.Width

        Me.g1Insert.Enabled = CanInsertTemplates
        Me.g1Edit.Enabled = CanEditTemplates
        Me.g1Delete.Enabled = CanDeleteTemplates
        Me.g1Insert.Visible = True
        Me.g1Edit.Visible = True
        Me.g1Delete.Visible = True
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
        If HasTemplateOptions Then
            Me.g1Options.Visible = True
            Me.g1Options.Enabled = True
        End If
        If HasTemplateCustom Then
            Me.g1Custom.Visible = True
            Me.g1Custom.Enabled = True
        End If

        'thisform.gsel1.foreignkeycount = 2
        'declare thisform.gsel1.foreignkeyvalue[2]
        'declare thisform.gsel1.foreignkeyname[2]
        'thisform.gsel1.foreignkeyname[1]="SUBMENU"
        'thisform.gsel1.foreignkeyname[2]="REPOTYPE"
        'thisform.gsel1.foreignkeyvalue[1]="Planning"
        'thisform.gsel1.foreignkeyvalue[2]="Word"

        Me.DataGrid2.DataSource = dsSubTemplate
        Me.DataGrid2.DataMember = "SubTemplate"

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
        Dim myDataCol6 As New DataGridTextBoxColumn
        With ts2.GridColumnStyles
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Word Sub-templates"
                .MappingName = "DESCRIPTIO"
                .Width = 0.35 * Me.DataGrid2.Width '50 'Me.datagrid2.Width
                .NullText = String.Empty
            End With
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(1)
                .HeaderText = "Data File:"
                .MappingName = "DATAFILE"
                .Width = 0.2 * Me.DataGrid2.Width '50 'Me.datagrid2.Width
                .NullText = String.Empty
            End With
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(2)
                .HeaderText = "File to send results to:"
                .MappingName = "OUTPUTT"
                .Width = 0.2 * Me.DataGrid2.Width '50 'Me.datagrid2.Width
                .NullText = String.Empty
            End With
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(3)
                .HeaderText = "Template File:"
                .MappingName = "TEMPLATEFILENAME"
                .Width = 0.2 * Me.DataGrid2.Width '50 'Me.datagrid2.Width
                .NullText = String.Empty
            End With
            ts2.GridColumnStyles.Add(myDataCol6)
            DataGrid2.TableStyles.Add(ts2)
        End With
        HasSubTemplateOptions = CanEditSubTemplates 'And this.hasoptions
        HasSubTemplateCustom = CanEditSubTemplates '.and.this.hascustom
        Dim g2ButtonCount As Integer = 3
        If HasSubTemplateOptions Then
            g2ButtonCount = g2ButtonCount + 1
        End If
        If HasSubTemplateCustom Then
            g2ButtonCount = g2ButtonCount + 1
        End If
        ratio = (100 / g2ButtonCount) * 0.01
        Me.DataGrid2.CaptionVisible = False
        Me.g2Insert.Width = Me.DataGrid2.Width * ratio
        Me.g2Edit.Left = Me.g2Insert.Left + Me.g2Insert.Width + 1
        Me.g2Edit.Width = Me.DataGrid2.Width * ratio
        Me.g2Delete.Width = Me.DataGrid2.Width * ratio
        Me.g2Delete.Left = Me.g2Edit.Left + Me.g2Edit.Width + 1
        If HasSubTemplateOptions Then
            If HasSubTemplateCustom Then
                Me.g2Options.Width = Me.DataGrid2.Width * ratio
                Me.g2Options.Left = Me.g2Delete.Left + Me.g2Delete.Width + 1
                Me.g2Custom.Width = Me.DataGrid2.Width * ratio
                Me.g2Custom.Left = Me.g2Options.Left + Me.g2Options.Width + 1
            Else
                Me.g2Options.Width = Me.DataGrid2.Width * ratio
                Me.g2Options.Left = Me.g2Delete.Left + Me.g2Delete.Width + 1
            End If
        Else
            If HasSubTemplateCustom Then
                Me.g2Custom.Width = Me.DataGrid2.Width * ratio
                Me.g2Custom.Left = Me.g2Delete.Left + Me.g2Delete.Width + 1
            End If
        End If
        Me.g2Ok.Width = Me.DataGrid2.Width * 0.5
        Me.g2Cancel.Width = Me.g2Ok.Width
        Me.g2Ok.Left = Me.DataGrid2.Left
        Me.g2Cancel.Left = Me.g2Ok.Left + Me.g2Ok.Width

        Me.g2Insert.Enabled = CanInsertSubTemplates
        Me.g2Edit.Enabled = CanEditSubTemplates
        Me.g2Delete.Enabled = CanDeleteSubTemplates
        Me.g2Insert.Visible = True
        Me.g2Edit.Visible = True
        Me.g2Delete.Visible = True
        Me.g2Ok.Visible = False
        Me.g2Cancel.Visible = False
        If HasSubTemplateOptions Then
            Me.g2Options.Visible = True
            Me.g2Options.Enabled = True
        End If
        If HasSubTemplateCustom Then
            Me.g2Custom.Visible = True
            Me.g2Custom.Enabled = True
        End If
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True
        Me.DataGrid2.ReadOnly = True
        Me.DataGrid2.AllowNavigation = True


    End Sub
    Private Sub LoadTemplateData()

        If TemplateTransCommitted Then
            GetTemplateConnection()
            TemplateTrans = TemplateConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            TemplateCmd.Transaction = TemplateTrans
            TemplateTransCommitted = False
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
    Private Sub LoadSubTemplateData()
        If SubTemplateTransCommitted Then
            GetSubTemplateConnection()
            SubTemplateTrans = SubTemplateConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            SubTemplateCmd.Transaction = SubTemplateTrans
            SubTemplateTransCommitted = False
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
        If ListBox1.SelectedIndex = 2 Then
            dg1Query = "SELECT REPONAME, DESCRIPTIO, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREP_KEY FROM PPSREPO WHERE LEFT(UPPER(REPOTYPE),5)='WORD ' AND UPPER(REPONAME) LIKE '%BEHAVIOR%'"
            LoadTemplateData()
            If dsTemplate.Tables(0).Rows.Count > 0 Then 'gsel1.rowcount > 0 Then
                'gsel2.foreignkeyvalue[1]=gsel1.dataray[1,5]
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(0)(4).ToString.Trim 'ltrim(str(gsel1.dataray[1,5]))
            Else
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
            End If
            LoadSubTemplateData()
        ElseIf ListBox1.SelectedIndex = 1 Then
            dg1Query = "SELECT REPONAME, DESCRIPTIO, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREP_KEY FROM PPSREPO WHERE LEFT(UPPER(REPOTYPE),5)='WORD ' AND UPPER(REPONAME) LIKE '%REVIEW%'"
            LoadTemplateData()
            If dsTemplate.Tables(0).Rows.Count > 0 Then ' gsel1.rowcount > 0 Then
                'gsel2.foreignkeyvalue[1]=gsel1.dataray[1,5]
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(0)(4).ToString.Trim 'ltrim(str(gsel1.dataray[1,5]))
            Else
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
            End If
            LoadSubTemplateData()
        ElseIf ListBox1.SelectedIndex = 0 Then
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

    End Sub
    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged
        Me.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
        daTemplate.Update(dsTemplate.Tables("Template"))
        'dsTemplate.Clear()
        'LoadTemplateData()
        dsSubTemplate.Clear()
        With Me
            If dsTemplate.Tables(0).Rows.Count > 0 Then
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=" + dsTemplate.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(4).ToString.Trim 'ltrim(str(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),5]))
            Else
                dg2Query = "SELECT DESCRIPTIO, DATAFILE, OUTPUTT, TEMPLATEFILENAME, 0x AS TEMPLATEDOC, TEMPLATEDOC AS BINARYTEMP, PPSREPO_KEY, SUBREPO_KEY FROM SUBREPO WHERE SUBREPO.PPSREPO_KEY=-1732864"
            End If
            LoadSubTemplateData()
            If dsTemplate.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(0).indexof("(WP)") > 0 Then '"(WP)"$thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),1]
                Me.g2Options.Enabled = False
                Me.g2Custom.Enabled = False
            Else
                Me.g2Insert.Enabled = CanInsertSubTemplates
                Me.g2Edit.Enabled = CanEditSubTemplates
                Me.g2Delete.Enabled = CanDeleteSubTemplates
                Me.g2Options.Enabled = HasSubTemplateOptions
                Me.g2Custom.Enabled = HasSubTemplateCustom
            End If
        End With
    End Sub
    'Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged
    '    Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
    '    daSubTemplate.Update(dsSubTemplate.Tables("SubTemplate"))
    '    dsSubTemplate.Clear()
    '    LoadSubTemplateData()

    'End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        Try
            ' commit SubTemplateations
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
            SubTemplateTrans.Commit()
            SubTemplateTransCommitted = True
            dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).AcceptChanges()
            dropconn(SubTemplateConnection)
            ' commit Template
            Me.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
            TemplateTrans.Commit()
            TemplateTransCommitted = True
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()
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
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        Try
            ' commit SubTemplateations
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
            SubTemplateTrans.Commit()
            SubTemplateTransCommitted = True
            dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).AcceptChanges()
            dropconn(SubTemplateConnection)
            ' commit Template
            Me.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
            TemplateTrans.Commit()
            TemplateTransCommitted = True
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()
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
        MyBase.OnOkClick(e)
    End Sub
    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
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
        MyBase.OnCancelClick(e)
    End Sub
    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click
        Me.DataGrid1.ReadOnly = False
        inedit = 0
        '0. REPONAME, 
        '1. DESCRIPTIO, 
        '2. 0x AS TEMPLATEDOC, 
        '3. TEMPLATEDOC AS BINARYTEMP, 
        '4. PPSREP_KEY 
        Try
            Me.BindingContext(dsTemplate.Tables("Template")).EndCurrentEdit()
            Me.BindingContext(dsTemplate.Tables("Template")).Position = Me.BindingContext(dsTemplate.Tables("Template")).Count - 1
            Me.BindingContext(dsTemplate.Tables("Template")).AddNew()
            Me.BindingContext(dsTemplate.Tables("Template")).Position = Me.BindingContext(dsTemplate.Tables("Template")).Count - 1
            dsTemplate.Tables("Template").Rows(Me.BindingContext(dsTemplate.Tables("Template")).Position)(0) = ""
            dsTemplate.Tables("Template").Rows(Me.BindingContext(dsTemplate.Tables("Template")).Position)(1) = ""
            dsTemplate.Tables("Template").Rows(Me.BindingContext(dsTemplate.Tables("Template")).Position)(2) = "0x"
            dsTemplate.Tables("Template").Rows(Me.BindingContext(dsTemplate.Tables("Template")).Position)(3) = ""
            dsTemplate.Tables("Template").Rows(Me.BindingContext(dsTemplate.Tables("Template")).Position)(4) = -1
            Me.DataGrid1.Refresh()
            Me.DataGrid1.CurrentRowIndex = Me.BindingContext(dsTemplate.Tables("Template")).Count - 1
            Me.Refresh()
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex)(4) = GetaKey("PPSrepo")
        Catch ex As Exception

        End Try
        Me.DataGrid1.ReadOnly = False
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = True
        Me.g1Delete.Visible = False
        Me.g1Insert.Visible = False
        Me.g1Edit.Visible = False
        Me.g1OK.Visible = True
        Me.g1Cancel.Visible = True
        LoadSubTemplateData()
        Me.g2Insert.Enabled = False
        Me.g2Edit.Enabled = False
        Me.g2Delete.Enabled = False

    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1OK.Click
        If "" <> dsTemplate.Tables("Template").Rows(Me.DataGrid1.CurrentRowIndex)(0).trim And "" <> dsTemplate.Tables("Template").Rows(Me.DataGrid1.CurrentRowIndex)(1).trim Then
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).EndEdit()
            daTemplate.Update(dsTemplate.Tables("Template"))
            Me.g1Delete.Visible = True 'permitted("Template", "Delete")
            Me.g1Insert.Visible = True 'permitted("Template", "Insert")
            Me.g1Edit.Visible = True 'permitted("Template", "Update")
            Me.g1OK.Visible = False
            Me.g1Cancel.Visible = False
            inedit = 1
            Me.g2Insert.Enabled = dsTemplate.Tables(0).Rows.Count > 0 And CanInsertSubTemplates
            Me.g2Edit.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanEditSubTemplates
            Me.g2Delete.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanDeleteSubTemplates
        Else
            Dim usersaid As MsgBoxResult
            usersaid = MsgBox("The Template number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
            If usersaid = vbCancel Then
                g1Cancel_Click(sender, e)
            End If
        End If
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True
        Me.DataGrid1.Enabled = True
        Me.DataGrid2.ReadOnly = True
        Me.DataGrid2.AllowNavigation = True
        Me.DataGrid2.Enabled = True

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click
        dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
        inedit = 1
        Me.DataGrid1.ReadOnly = False
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = True
        Me.DataGrid2.Enabled = False
        Me.g1Delete.Visible = False
        Me.g1Insert.Visible = False
        Me.g1Edit.Visible = False
        Me.g1OK.Visible = True
        Me.g1Cancel.Visible = True
        Me.g2Insert.Enabled = False
        Me.g2Edit.Enabled = False
        Me.g2Delete.Enabled = False
    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click
        Me.BindingContext(dsTemplate.Tables("Template")).CancelCurrentEdit()
        dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).RejectChanges()
        If inedit Then
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).CancelEdit()
        Else
            Me.BindingContext(dsTemplate.Tables("Template")).RemoveAt(DataGrid1.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid1.Refresh()
        Me.g1Delete.Visible = True
        Me.g1Insert.Visible = True
        Me.g1Edit.Visible = True
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
        Me.g2Insert.Enabled = dsTemplate.Tables(0).Rows.Count > 0 And CanInsertSubTemplates
        Me.g2Edit.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanEditSubTemplates
        Me.g2Delete.Enabled = dsSubTemplate.Tables(0).Rows.Count > 0 And CanDeleteSubTemplates
        inedit = 0
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True
        Me.DataGrid1.Enabled = True
        Me.DataGrid2.ReadOnly = True
        Me.DataGrid2.AllowNavigation = True
        Me.DataGrid2.Enabled = True
    End Sub
    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click
        Me.BindingContext(dsTemplate.Tables("Template")).RemoveAt(DataGrid1.CurrentRowIndex)
    End Sub
    Private Sub g1Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Options.Click
        If Me.DataGrid1.CurrentRowIndex >= 0 Then 'thisform.gsel1.list.listindex > 0 Then
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
            Dim oWord As Object
            Dim gotWord As Boolean = False
            If (Not dsTemplate.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(0).indexof("Word") > 0) And
               (wp2use = "WPWIN" Or dsTemplate.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(0).indexof("WP") > 0) Then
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
            Dim FoundDoc As Boolean = dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3).getlength(0) > 0

            Dim oFileStream As System.IO.FileStream
            oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
            oFileStream.Write(dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3), 0, dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3).Length - 1)
            oFileStream.Close()

            Dim sErr As String
            If (Not dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(0).indexof("(Word)") > 0 And
               (wp2use = "WPWIN" Or
               dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(0).indexof("(WP)") > 0)) Then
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
                dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3) = GetFileContents(SaveName, sErr)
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
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).EndEdit()
            daTemplate.Update(dsTemplate.Tables("Template"))
        End If

    End Sub

    Private Sub g1Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Custom.Click
        'MsgBox("Yea Right!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "You must be Kidding!")
        If Me.DataGrid1.CurrentRowIndex >= 0 Then 'thisform.gsel1.list.listindex > 0 Then
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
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
                    'dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3), 0, dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3) = mystream.read
                    'Dim myStr As String
                    'myStr = myStream.Read(, 0, myStream.Length - 1)
                    'If fileName.Length <> 0 Then
                    'Try
                    'myStr = GetFileContents(fileName)
                    'Catch
                    'end Try
                    Dim bfr(myStream.Length - 1) As Byte
                    myStream.Read(bfr, 0, myStream.Length - 1)
                    'Dim encoder As New System.Text.ASCIIEncoding
                    dsTemplate.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(3) = bfr
                End If
                myStream.Close()
            End If
            dsTemplate.Tables("Template").Rows(DataGrid1.CurrentRowIndex).EndEdit()
            daTemplate.Update(dsTemplate.Tables("Template"))
        End If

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
    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click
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
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).EndCurrentEdit()
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Position = Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).AddNew()
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Position = Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
            Dim NewRowDex As Integer = Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Position
            dsSubTemplate.Tables(0).Rows(NewRowDex)(0) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(1) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(2) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(3) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(4) = "0x"
            dsSubTemplate.Tables(0).Rows(NewRowDex)(5) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(6) = ""
            dsSubTemplate.Tables(0).Rows(NewRowDex)(7) = -1

            Me.DataGrid2.Refresh()
            Me.DataGrid2.CurrentRowIndex = Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).Count - 1
            Me.Refresh()
            dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex)(11) = GetaKey("SubTemplateations")
        Catch ex As Exception

        End Try
        Me.g2Delete.Visible = False
        Me.g2Options.Visible = False
        Me.g2Insert.Visible = False
        Me.g2Edit.Visible = False
        Me.g2Ok.Visible = True
        Me.g2Cancel.Visible = True
        Me.g1Insert.Enabled = False
        Me.g1Edit.Enabled = False
        Me.g1Delete.Enabled = False
        Me.g1Options.Enabled = False
        Me.g1Custom.Enabled = False
        Me.DataGrid2.ReadOnly = False
        Me.DataGrid2.AllowNavigation = False
        Me.DataGrid2.Enabled = True
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = False
    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Ok.Click
        If "" <> dsSubTemplate.Tables("SubTemplate").Rows(Me.DataGrid2.CurrentRowIndex)(0).trim And "" <> dsSubTemplate.Tables("SubTemplate").Rows(Me.DataGrid2.CurrentRowIndex)(1).trim Then
            dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).EndEdit()
            daSubTemplate.Update(dsSubTemplate.Tables("SubTemplate"))
            Me.g2Delete.Visible = False
            Me.g2Options.Visible = False
            Me.g2Insert.Visible = False
            Me.g2Edit.Visible = False
            Me.g2Ok.Visible = True
            Me.g2Cancel.Visible = True
            inedit = 1
        Else
            Dim usersaid As MsgBoxResult
            usersaid = MsgBox("We cannot enter a blank record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
            If usersaid = 2 Then
                g2Cancel_Click(sender, e)
            End If
        End If
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True
        Me.DataGrid1.Enabled = True
        Me.DataGrid2.ReadOnly = True
        Me.DataGrid2.AllowNavigation = True
        Me.DataGrid2.Enabled = True
    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click
        Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).CancelCurrentEdit()
        dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).RejectChanges()
        If inedit Then
            dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).CancelEdit()
        Else
            Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).RemoveAt(DataGrid2.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid2.DataSource, DataGrid2.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid2.Refresh()
        Me.g2Delete.Enabled = permitted("Subrepo", "Delete")
        Me.g2Options.Enabled = True
        Me.g2Insert.Enabled = permitted("Subrepo", "Insert")
        Me.g2Edit.Enabled = permitted("Subrepo", "Update")
        Me.g2Delete.Visible = True
        Me.g2Options.Visible = True
        Me.g2Insert.Visible = True
        Me.g2Edit.Visible = True
        Me.g2Ok.Visible = False
        Me.g2Cancel.Visible = False
        inedit = 0
        Me.g1Delete.Enabled = permitted("Subrepo", "Delete")
        Me.g1Options.Enabled = True
        Me.g1Insert.Enabled = permitted("Subrepo", "Insert")
        Me.g1Edit.Enabled = permitted("Subrepo", "Update")
        Me.g1Delete.Visible = True
        Me.g1Options.Visible = True
        Me.g1Insert.Visible = True
        Me.g1Edit.Visible = True
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click
        'stashcurrentrow()
        dsSubTemplate.Tables("SubTemplate").Rows(DataGrid2.CurrentRowIndex).BeginEdit()
        Me.g2Delete.Visible = False
        Me.g2Options.Visible = False
        Me.g2Insert.Visible = False
        Me.g2Edit.Visible = False
        Me.g2Ok.Visible = True
        Me.g2Cancel.Visible = True
        inedit = 1
        Me.g1Insert.Enabled = False
        Me.g1Edit.Enabled = False
        Me.g1Delete.Enabled = False
        Me.g1Options.Enabled = False
        Me.g1Custom.Enabled = False
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = False
    End Sub
    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click
        Me.BindingContext(dsSubTemplate.Tables("SubTemplate")).RemoveAt(DataGrid2.CurrentRowIndex)
    End Sub
    Private Sub g2Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Options.Click
        If Me.DataGrid2.CurrentRowIndex >= 0 Then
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
            Dim FoundDoc As Boolean = dsSubTemplate.Tables(0).Rows(IIf(Me.DataGrid2.CurrentRowIndex >= 0, Me.DataGrid2.CurrentRowIndex, 0))(5).getlength(0) > 0
            '  strtofile(thisform.gsel2.dataray[max(1,thisform.gsel2.list.listindex),6],savename)
            Dim oFileStream As System.IO.FileStream
            oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
            oFileStream.Write(dsSubTemplate.Tables(0).Rows(IIf(Me.DataGrid2.CurrentRowIndex >= 0, Me.DataGrid2.CurrentRowIndex, 0))(5), 0, dsSubTemplate.Tables(0).Rows(IIf(Me.DataGrid2.CurrentRowIndex >= 0, Me.DataGrid2.CurrentRowIndex, 0))(5).Length - 1)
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
                    dsSubTemplate.Tables(0).Rows(IIf(Me.DataGrid2.CurrentRowIndex >= 0, Me.DataGrid2.CurrentRowIndex, 0))(5) = GetFileContents(SaveName, sErr)
                    If sErr = "" Then
                        'Debug.WriteLine("File Saved!")
                    Else
                        MsgBox("Error Saving File: " & sErr, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End If

                End If
            End If
            dsSubTemplate.Tables(0).Rows(DataGrid2.CurrentRowIndex).EndEdit()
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

    End Sub

    Private Sub g2Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Custom.Click
        MsgBox("Yea Right!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "You must be Kidding!")
        If Me.DataGrid2.CurrentRowIndex >= 0 Then
            dsSubTemplate.Tables(0).Rows(DataGrid1.CurrentRowIndex).BeginEdit()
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
                    dsSubTemplate.Tables(0).Rows(IIf(Me.DataGrid2.CurrentRowIndex >= 0, Me.DataGrid2.CurrentRowIndex, 0))(5) = bfr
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
            dsSubTemplate.Tables(0).Rows(DataGrid2.CurrentRowIndex).EndEdit()
            daSubTemplate.Update(dsTemplate.Tables(0))
        End If
    End Sub

    Private Sub ListBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ListBox1.SelectedIndexChanged
        ShowTemps()
    End Sub

End Class
