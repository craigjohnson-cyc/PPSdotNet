Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorPickLister

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oPickLister As cntPickLister

    'Data Adapters
    Friend daPickListName As New OdbcDataAdapter
    Friend daPickListItems As New OdbcDataAdapter

    'Data Sets
    Friend dsPickListName As New DataSet
    Friend dsPickListItems As New DataSet

    'Connections
    Private PickListNameConnection As New OdbcConnection(strconn)
    Private PickListItemsConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private PickListNameCmd As OdbcCommand
    Private PickListItemsCmd As OdbcCommand

    'ODBC Transactions
    Private PickListNameTrans As OdbcTransaction
    Private PickListItemsTrans As OdbcTransaction

    'Transaction Flags
    Friend PickListItemsCommitted As Boolean
    Friend PickListNameTransCommitted As Boolean

    Private inedit As Boolean
    Private LoadingForm As Boolean = True

    Friend Sub ActionOnPickLister_Load(ByRef oCtrl As cntPickLister, ByRef oForm As PPSDotNet.Form1)

        oPickLister = oCtrl
        oMainForm = oForm

        If LoadingForm Then
            LoadingForm = False

            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            LoadPickListNames()
            LoadPickListItems()
            FormatContainer()
        Else
            StartPickListItemsTransaction()
        End If


    End Sub 'ActionOnPickLister_Load

    Private Sub FormatContainer()

        With oPickLister
            .Visible = False
            PickListItemsCommitted = True
            PickListNameTransCommitted = True

            .GSel2.HasOptions = permitted("PIKLIST", "Update")

            .btnSpellChkr.Enabled = False
            'Set up Datagrid1
            .DataGrid1.DataSource = dsPickListName
            .DataGrid1.DataMember = "picklistname"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "picklistname"
            Dim myDataCol0 As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Picklist"
                    .MappingName = "fieldd"
                    .Width = 0.9 * oPickLister.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol0)
                oPickLister.DataGrid1.TableStyles.Add(ts1)
            End With
            .DataGrid1.CaptionVisible = False
            .DataGrid1.ReadOnly = True


            'Set up Datagrid2
            .Gsel2.DataGrid.DataSource = dsPickListItems
            .Gsel2.DataGrid.DataMember = "picklistitems"
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "picklistitems"
            Dim myDataCol1 As New DataGridTextBoxColumn

            FormatGsel("picklistitems", .GSel2)

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Picklist Items"
                    .MappingName = "item"
                    .Width = 0.9 * oPickLister.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol1)
                oPickLister.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = False
            .Gsel2.DataGrid.ReadOnly = True
            .Gsel2.gInsert.Enabled = permitted("PIKLIST", "Insert")
            .Gsel2.gEdit.Enabled = permitted("PIKLIST", "Update")
            .Gsel2.gDelete.Enabled = permitted("PIKLIST", "Delete")
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOptions.Visible = .GSel2.HasOptions
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            .Visible = True
        End With 'oPickLister

    End Sub

    Private Sub LoadPickListNames()
        GetPickListNameConnection()
        Dim tq As String = "select fieldd,pikname_key from pikname where rtrim(pikname.fieldd)!='DOSCREEN' order by fieldd"
        Try
            PickListNameCmd.CommandText = tq
            daPickListName.SelectCommand = PickListNameCmd
            daPickListName.Fill(dsPickListName, "picklistname")
        Catch ex As Exception
            MsgBox("Error: Unable to access Pikname table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select pikname")
        End Try
    End Sub
    Private Sub StartPickListItemsTransaction()
        GetPickListItemsConnection()
        PickListItemsTrans = PickListItemsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PickListItemsCmd.Transaction = PickListItemsTrans
        PickListItemsCommitted = False

    End Sub
    Private Sub LoadPickListItems()
        If PickListItemsCommitted Then
            StartPickListItemsTransaction()
        End If
        Dim PickNameKey As String
        If oPickLister.DataGrid1.CurrentRowIndex >= 0 Then
            PickNameKey = dsPickListName.Tables(0).Rows(oPickLister.DataGrid1.CurrentRowIndex)(1).ToString.Trim
        Else
            PickNameKey = dsPickListName.Tables(0).Rows(0)(1).ToString.Trim
        End If
        Dim tq As String = "SELECT ITEM, PIKLIST_KEY FROM PIKLIST WHERE PIKNAME_KEY=" + PickNameKey
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPickListItems)
        Try
            PickListItemsCmd.CommandText = tq
            daPickListItems.SelectCommand = PickListItemsCmd
            daPickListItems.Fill(dsPickListItems, "picklistitems")
            Try
                daPickListItems.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create insert command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPickListItems.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create update command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPickListItems.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create delete command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select piklist")
        End Try

    End Sub
    Private Function GetPickListNameConnection() As OdbcConnection
        Try
            PickListNameConnection.Open()
            PickListNameCmd = PickListNameConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PickListNameConnection
    End Function
    Private Function GetPickListItemsConnection() As OdbcConnection
        Try
            PickListItemsConnection.Open()
            PickListItemsCmd = PickListItemsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PickListItemsConnection
    End Function

    Private Sub PerformLogicBindings()
        With oPickLister
            AddHandler .DataGrid1.CurrentCellChanged, AddressOf ActionOn_DataGrid1_CurrentCellChanged
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOptions.Click, AddressOf ActionOn_Gsel2_Options_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click

        End With 'oPickLister
    End Sub

    Friend Sub ActionOn_DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oPickLister.BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
        daPickListItems.Update(dsPickListItems.Tables(0))
        dsPickListItems.Clear()
        LoadPickListItems() '.dataload()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = False
        With oPickLister
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPickListItems.Tables(0)).Position = .BindingContext(dsPickListItems.Tables(0)).Count - 1
                .BindingContext(dsPickListItems.Tables(0)).AddNew()
                .BindingContext(dsPickListItems.Tables(0)).Position = .BindingContext(dsPickListItems.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPickListItems.Tables(0)).Position
                dsPickListItems.Tables(0).Rows(NewRowDex)(0) = Now ' 0. item,
                dsPickListItems.Tables(0).Rows(NewRowDex)(1) = -1  ' 1. piklist_key 

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsPickListItems.Tables(0)).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(12) = GetaKey("piklist")
            Catch ex As Exception

            End Try
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOptions.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
        End With 'oPickLister

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = True
        With oPickLister
            dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOptions.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oPickLister

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPickLister
            .BindingContext(dsPickListItems.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daPickListItems.Update(dsPickListItems.Tables(0))
        End With 'oPickLister

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPickLister
            .BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
            daPickListItems.Update(dsPickListItems.Tables(0))
            dsPickListItems.Clear()
            Dim tq As String = "SELECT ITEM, PIKLIST_KEY FROM PIKLIST WHERE PIKNAME_KEY=" + dsPickListName.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(1).ToString.Trim + "order by item"
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPickListItems)
            Try
                PickListItemsCmd.CommandText = tq
                daPickListItems.SelectCommand = PickListItemsCmd
                daPickListItems.Fill(dsPickListItems, "picklistitems")
                Try
                    daPickListItems.InsertCommand = cb.GetInsertCommand()
                Catch ex As Exception
                    MsgBox("Unable to create insert command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                Try
                    daPickListItems.UpdateCommand = cb.GetUpdateCommand()
                Catch ex As Exception
                    MsgBox("Unable to create update command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                Try
                    daPickListItems.DeleteCommand = cb.GetDeleteCommand()
                Catch ex As Exception
                    MsgBox("Unable to create delete command", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
            Catch ex As Exception
                MsgBox("Error: Unable to access piklist table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select piklist")
            End Try
            Dim I As Integer
            For I = 0 To dsPickListItems.Tables(0).Rows.Count - 1
                Dim q As String = "UPDATE PIKLIST SET ORDR=" + (I + 1).ToString.Trim + " WHERE PIKLIST_KEY=" + dsPickListItems.Tables(0).Rows(I)(1).ToString.Trim
                Dim oAdapt As New OdbcCommand(q, PickListItemsConnection)
                oAdapt.Transaction = PickListItemsTrans
                oAdapt.ExecuteNonQuery()
            Next
            .BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
        End With 'oPickLister

        daPickListItems.Update(dsPickListItems.Tables(0))
        dsPickListItems.Clear()
        LoadPickListItems()

    End Sub 'ActionOn_g2Options_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPickLister
            If dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim = "" Then
                Dim UserSaid As MsgBoxResult
                UserSaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Information + MsgBoxStyle.OkCancel, "Invalid Data")
                If UserSaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            Else
                dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daPickListItems.Update(dsPickListItems.Tables(0))
                .GSel2.gDelete.Visible = True
                .GSel2.gInsert.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gOptions.Visible = .GSel2.HasOptions
                .GSel2.gInsert.Enabled = permitted("piklist", "Insert")
                .GSel2.gEdit.Enabled = permitted("piklist", "Update")
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
                inedit = False
            End If
        End With 'oPickLister

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPickLister
            .BindingContext(dsPickListItems.Tables(0)).CancelCurrentEdit()
            dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsPickListItems.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsPickListItems.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gOptions.Visible = .GSel2.HasOptions
            .GSel2.gInsert.Enabled = permitted("piklist", "Insert")
            .GSel2.gEdit.Enabled = permitted("piklist", "Update")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oPickLister

        inedit = False

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oPickLister.BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
            daPickListItems.Update(dsPickListItems.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            PickListItemsTrans.Commit()
            PickListItemsCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save Picklist changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsPickListItems.Tables(0).Rows(oPickLister.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(PickListItemsConnection)
        dsPickListItems.Clear()
        LoadPickListItems()

        RebuildPicklists()
    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oPickLister.BindingContext(dsPickListItems.Tables(0)).EndCurrentEdit()
            daPickListItems.Update(dsPickListItems.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            PickListItemsTrans.Commit()
            PickListItemsCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save Picklist changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try


        dsPickListItems.Clear()
        dsPickListItems.Dispose()
        dsPickListItems = Nothing
        daPickListItems.Dispose()
        daPickListItems = Nothing
        dsPickListName.Clear()
        dsPickListName.Dispose()
        dsPickListName = Nothing
        daPickListName.Dispose()
        daPickListName = Nothing

        RebuildPicklists()

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        PickListItemsTrans.Rollback()
        dsPickListItems.Clear()
        dsPickListItems.Dispose()
        dsPickListItems = Nothing
        daPickListItems.Dispose()
        daPickListItems = Nothing
        dsPickListName.Clear()
        dsPickListName.Dispose()
        dsPickListName = Nothing
        daPickListName.Dispose()
        daPickListName = Nothing

    End Sub 'ActionOnCancelClick

End Class
