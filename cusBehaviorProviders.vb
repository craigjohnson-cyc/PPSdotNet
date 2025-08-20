Imports System.Data.Odbc
Imports System.IO
Public Class cusBehaviorProviders
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oProvider As cntProviders

    'Data Adapters
    Friend daProviders As New OdbcDataAdapter

    'Data Sets
    Friend dsProviders As New DataSet

    'Connections
    Private oConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private oCmd1 As OdbcCommand

    'ODBC Transactions
    Dim trans As OdbcTransaction 'OleDb.OleDbTransaction

    'Transaction Flags
    Private lTransCommitted As Boolean = True

    Friend rowvaluesatstart(0)
    Friend ColCount As Integer
    Friend InEdit As Boolean
    Private lFirstTime As Boolean = True

    Friend Sub ActionOnProviders_Load(ByRef oCtrl As cntProviders, ByRef oForm As PPSDotNet.Form1)

        oProvider = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If lFirstTime Then
            lFirstTime = False

            GetProviders()
            FormatContainer()
        Else
            StartTransaction()
        End If

    End Sub 'ActionOnProviders_Load

    Private Sub FormatContainer()
        With oProvider
            .Visible = False

            .Gsel1.DataGrid.DataSource = dsProviders
            .Gsel1.DataGrid.DataMember = "Providers"

            .Provider_Name.DataBindings.Add("Text", dsProviders, "Providers.name")
            .Address_1.DataBindings.Add("Text", dsProviders, "Providers.address")
            .Address_2.DataBindings.Add("Text", dsProviders, "Providers.address2")
            .City.DataBindings.Add("Text", dsProviders, "Providers.city")
            .ComboBox1.DataBindings.Add("Text", dsProviders, "Providers.state")
            .ComboBox1.DataSource = allState
            .ComboBox1.DisplayMember = "state"
            .Zip.DataBindings.Add("Text", dsProviders, "Providers.zip")
            .Text3.DataBindings.Add("Text", dsProviders, "Providers.providerno")
            'contact1, phone1, contact2, phone2, provtype, notes, prov_key 
            .Text4.DataBindings.Add("Text", dsProviders, "Providers.contact1")
            .Text5.DataBindings.Add("Text", dsProviders, "Providers.phone1")
            .Text6.DataBindings.Add("Text", dsProviders, "Providers.contact2")
            .Text7.DataBindings.Add("Text", dsProviders, "Providers.phone2")
            .Type_Combo.DataBindings.Add("Text", dsProviders, "Providers.provtype")
            .Type_Combo.DataSource = provtypes
            .Type_Combo.DisplayMember = "provtype"
            .Edit1.DataBindings.Add("Text", dsProviders, "Providers.notes")

            enabler(False)

            .Gsel1.gInsert.Enabled = permitted("PROVIDER", "INSERT")
            .Gsel1.gEdit.Enabled = permitted("PROVIDER", "UPDATE")
            .Gsel1.gDelete.Enabled = permitted("PROVIDER", "DELETE")

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Providers"

            FormatGsel("Providers", .GSel1)

            Dim myDataCol As New DataGridTextBoxColumn
            myDataCol.HeaderText = "Service Providers"
            myDataCol.MappingName = "name"
            myDataCol.Width = .Gsel1.DataGrid.Width
            ts1.GridColumnStyles.Add(myDataCol)
            Dim myDataCol3 As New DataGridTextBoxColumn
            ts1.GridColumnStyles.Add(myDataCol3)
            oProvider.Gsel1.DataGrid.TableStyles.Add(ts1)

            .Gsel1.DataGrid.CaptionVisible = False

            .Visible = True
            .btnSpellChkr.Enabled = False
        End With 'oProvider

    End Sub
    Private Sub StartTransaction()
        GetConnection()
        trans = oConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        oCmd1.Transaction = trans
        lTransCommitted = False
    End Sub

    Private Sub GetProviders()
        If lTransCommitted Then
            StartTransaction()
        End If

        Dim tq As String
        tq = "select name, address, address2, city, state, zip, providerno, contact1, phone1, contact2, phone2, provtype, notes, prov_key from provider order by name"
        Try
            oCmd1.CommandText = tq
            daProviders.SelectCommand = oCmd1
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daProviders)
            'oConnection.begintransaction()
            daProviders.Fill(dsProviders, "Providers")
            daProviders.InsertCommand = cb.GetInsertCommand()
            daProviders.UpdateCommand = cb.GetUpdateCommand()
            daProviders.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access Provider table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Provider")
        End Try

    End Sub

    Private Sub PerformLogicBindings()
        With oProvider
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .Provider_Name.GotFocus, AddressOf ActionOn_Provider_Name_GotFocus
            AddHandler .Address_1.GotFocus, AddressOf ActionOn_Address_1_GotFocus
            AddHandler .Address_2.GotFocus, AddressOf ActionOn_Address_2_GotFocus
            AddHandler .City.GotFocus, AddressOf ActionOn_City_GotFocus
            AddHandler .Text3.GotFocus, AddressOf ActionOn_Text3_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Zip.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Type_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text7.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oProvider
    End Sub
 
    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oProvider.BindingContext(dsProviders.Tables("Providers")).EndCurrentEdit()
            'daProviders.Update(dsProviders.Tables("Providers"))
            trans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsProviders.Clear()
        dsProviders.Dispose()
        dsProviders = Nothing
        daProviders.Dispose()
        daProviders = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oProvider.BindingContext(dsProviders.Tables("Providers")).EndCurrentEdit()
            'daProviders.Update(dsProviders.Tables("Providers"))
            trans.Commit()
            dsProviders.Tables("Providers").Rows(oProvider.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
            dropconn(oConnection)
            dsProviders.Clear()
            GetProviders()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        trans.Rollback()
        dsProviders.Clear()
        dsProviders.Dispose()
        dsProviders = Nothing
        daProviders.Dispose()
        daProviders = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProvider
            If .GSel1.gInsert.Text = "Insert" Then
                InEdit = 0
                Try
                    .BindingContext(dsProviders.Tables("Providers")).EndCurrentEdit()
                    .BindingContext(dsProviders.Tables("Providers")).Position = .BindingContext(dsProviders.Tables("Providers")).Count - 1
                    .BindingContext(dsProviders.Tables("Providers")).AddNew()
                    .BindingContext(dsProviders.Tables("Providers")).Position = .BindingContext(dsProviders.Tables("Providers")).Count - 1
                    '.BindingContext(dsProviders.Tables("Providers")).Position = .BindingContext(dsProviders.Tables("Providers")).Count
                    .GSel1.DataGrid.Refresh()
                    .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsProviders.Tables("Providers")).Count - 1
                    .Refresh()
                    dsProviders.Tables("Providers").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = GetaKey("provider")
                    'updateposition()
                Catch ex As Exception

                End Try
                enabler(True)
                .GSel1.gInsert.Text = "OK"
                .GSel1.gEdit.Text = "Cancel"
                .GSel1.gDelete.Enabled = False
                .GSel1.gDelete.Visible = False
                .Provider_Name.Focus()
            Else   'OK click 
                '.BindingContext(dsProviders.Tables("Providers")).EndCurrentEdit()
                'dsProviders.Tables("Providers").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()
                dsProviders.Tables("Providers").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daProviders.Update(dsProviders.Tables("Providers"))
                .GSel1.gInsert.Text = "Insert"
                .GSel1.gEdit.Text = "Edit"
                .GSel1.gDelete.Visible = True
                .GSel1.gDelete.Enabled = True
                enabler(False)
                InEdit = 1
            End If
        End With 'oProvider

    End Sub 'ActionOn_gInsert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProvider
            If .GSel1.gEdit.Text = "Edit" Then
                'stashcurrentrow()
                dsProviders.Tables("Providers").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                enabler(True)
                .GSel1.gInsert.Text = "OK"
                .GSel1.gEdit.Text = "Cancel"
                .GSel1.gDelete.Enabled = False
                .GSel1.gDelete.Visible = False
                .Provider_Name.Focus()
                InEdit = 1
            Else  'Cancel click
                .BindingContext(dsProviders.Tables("Providers")).CancelCurrentEdit()
                dsProviders.Tables("Providers").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
                If InEdit Then
                    dsProviders.Tables("Providers").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                Else
                    .BindingContext(dsProviders.Tables("Providers")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
                End If
                Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
                cm.Refresh()
                .GSel1.DataGrid.Refresh()
                'Dim ctrl As Control
                'For Each ctrl In .Controls
                '    ctrl.Refresh()
                'Next
                .GSel1.gInsert.Text = "Insert"
                .GSel1.gEdit.Text = "Edit"
                .GSel1.gDelete.Visible = True
                .GSel1.gDelete.Enabled = True
                enabler(False)
                InEdit = 0
            End If
        End With 'oProvider

    End Sub 'ActionOn_gEdit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oProvider.BindingContext(dsProviders.Tables("Providers")).RemoveAt(oProvider.GSel1.DataGrid.CurrentRowIndex)

    End Sub 'ActionOn_gDelete_Click

    Private Sub enabler(ByVal param As Boolean)

        With oProvider
            .Gsel1.DataGrid.ReadOnly = Not param
            .Gsel1.DataGrid.Enabled = Not param
            .Provider_Name.Enabled = param
            .Address_1.Enabled = param
            .Address_2.Enabled = param
            .City.Enabled = param
            .ComboBox1.Enabled = param
            .Zip.Enabled = param
            .Text3.Enabled = param
            .Text4.Enabled = param
            .Text5.Enabled = param
            .Text6.Enabled = param
            .Text7.Enabled = param
            .Edit1.Enabled = param
            .Type_Combo.Enabled = param
        End With 'oProvider

    End Sub

    Private Sub stashcurrentrow()
        ColCount = dsProviders.Tables("Providers").Columns.Count
        ReDim rowvaluesatstart(ColCount - 1)
        Dim z As Integer
        For z = 0 To ColCount - 1
            rowvaluesatstart(z) = dsProviders.Tables("Providers").Rows(oProvider.Gsel1.DataGrid.CurrentRowIndex)(z)
        Next

    End Sub

    Private Sub restorecurrentrow()
        'Me.BindingContext(dsProviders.Tables("Providers")).SuspendBinding()
        Dim z As Integer
        For z = 0 To ColCount - 1
            dsProviders.Tables("Providers").Rows(oProvider.Gsel1.DataGrid.CurrentRowIndex)(z) = rowvaluesatstart(z)
        Next
        'Me.BindingContext(dsProviders.Tables("Providers")).ResumeBinding()
        Dim cm As CurrencyManager = DirectCast(oProvider.BindingContext(oProvider.Gsel1.DataGrid.DataSource, oProvider.Gsel1.DataGrid.DataMember), CurrencyManager)
        cm.Refresh()
        oProvider.Refresh()

    End Sub

    Private Function GetConnection() As OdbcConnection
        Try
            oConnection.Open()
            oCmd1 = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return oConnection
    End Function

    Friend Sub ActionOn_Provider_Name_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .Provider_Name.Text
            ControlBeingChecked = .Provider_Name
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnProvider_Name_GotFocus

    Friend Sub ActionOn_Address_1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .Address_1.Text
            ControlBeingChecked = .Address_1
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnAddress_1_GotFocus

    Friend Sub ActionOn_Address_2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .Address_2.Text
            ControlBeingChecked = .Address_2
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnAddress_2_GotFocus

    Friend Sub ActionOn_City_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .City.Text
            ControlBeingChecked = .City
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnCity_GotFocus

    Friend Sub ActionOn_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .Text3.Text
            ControlBeingChecked = .Text3
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnText3_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProvider
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProvider

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oProvider.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

End Class
