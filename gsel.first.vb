Imports System.Data.Odbc
Public Class gsel
    Public hasInsert As Boolean = True
    Public hasEdit As Boolean = True
    Public hasDelete As Boolean = True
    Public hasOptions As Boolean = True
    Public hasCustom As Boolean = True
    Public gButtonCount As Integer
    Public ratio As Double
    Public gDataAdapter As New OdbcDataAdapter
    Public gDataSet As New DataSet
    'Public gConnection As New OdbcConnection(strconn)
    Public gCmd As OdbcCommand
    Public gTrans As OdbcTransaction
    Public gTransCommitted As Boolean = False
    Delegate Sub ButtonPushed(ByVal WhichButton As String)
    Public Event ButtonClicked As ButtonPushed
    Private Sub gsel_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        gButtonCount = 0
        Me.gInsert.Height = Me.gInsert.Height / 2
        Me.gEdit.Height = Me.gInsert.Height
        Me.gDelete.Height = Me.gInsert.Height
        Me.gOptions.Height = Me.gInsert.Height
        Me.gCustom.Height = Me.gInsert.Height
        Me.gOK.Height = Me.gInsert.Height
        Me.gCancel.Height = Me.gInsert.Height
        Me.DataGrid.Height = Me.Height - (Me.gInsert.Height + 1)
        Me.DataGrid.Width = Me.Width
        If hasInsert Then
            gButtonCount = gButtonCount + 1
        End If
        If hasEdit Then
            gButtonCount = gButtonCount + 1
        End If
        If hasDelete Then
            gButtonCount = gButtonCount + 1
        End If
        If hasOptions Then
            gButtonCount = gButtonCount + 1
        End If
        If hasCustom Then
            gButtonCount = gButtonCount + 1
        End If
        Me.gInsert.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gEdit.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gDelete.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gOptions.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gCustom.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gOK.Top = Me.DataGrid.Top + Me.DataGrid.Height
        Me.gCancel.Top = Me.DataGrid.Top + Me.DataGrid.Height
        ratio = (100 / gButtonCount) * 0.01
        If hasInsert Then
            Me.gInsert.Width = Me.DataGrid.Width * ratio
            Me.gInsert.Left = Me.DataGrid.Left
            If hasEdit Then
                Me.gEdit.Width = Me.DataGrid.Width * ratio
                Me.gEdit.Left = Me.gInsert.Left + Me.gInsert.Width
                If hasDelete Then
                    Me.gDelete.Width = Me.DataGrid.Width * ratio
                    Me.gDelete.Left = Me.gEdit.Left + Me.gEdit.Width
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gDelete.Left + Me.gDelete.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gDelete.Left + Me.gDelete.Width
                        End If
                    End If
                Else
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gEdit.Left + Me.gEdit.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gEdit.Left + Me.gEdit.Width
                        End If
                    End If
                End If
            Else
                If hasDelete Then
                    Me.gDelete.Width = Me.DataGrid.Width * ratio
                    Me.gDelete.Left = Me.gInsert.Left + Me.gInsert.Width
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gDelete.Left + Me.gDelete.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gDelete.Left + Me.gDelete.Width
                        End If
                    End If
                Else
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gInsert.Left + Me.gInsert.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gInsert.Left + Me.gInsert.Width
                        End If
                    End If
                End If
            End If
        Else
            If hasEdit Then
                Me.gEdit.Width = Me.DataGrid.Width * ratio
                Me.gEdit.Left = Me.DataGrid.Left
                If hasDelete Then
                    Me.gDelete.Width = Me.DataGrid.Width * ratio
                    Me.gDelete.Left = Me.gEdit.Left + Me.gEdit.Width
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gDelete.Left + Me.gDelete.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gDelete.Left + Me.gDelete.Width
                        End If
                    End If
                Else
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gEdit.Left + Me.gEdit.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gEdit.Left + Me.gEdit.Width
                        End If
                    End If
                End If
            Else
                If hasDelete Then
                    Me.gDelete.Width = Me.DataGrid.Width * ratio
                    Me.gDelete.Left = Me.DataGrid.Left
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.gDelete.Left + Me.gDelete.Width
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gDelete.Left + Me.gDelete.Width
                        End If
                    End If
                Else
                    If hasOptions Then
                        Me.gOptions.Width = Me.DataGrid.Width * ratio
                        Me.gOptions.Left = Me.DataGrid.Left
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.gOptions.Left + Me.gOptions.Width
                        End If
                    Else
                        If hasCustom Then
                            Me.gCustom.Width = Me.DataGrid.Width * ratio
                            Me.gCustom.Left = Me.DataGrid.Left
                        End If
                    End If
                End If
            End If
        End If
        Me.gOK.Width = Me.DataGrid.Width * 0.5
        Me.gCancel.Width = Me.gOK.Width
        Me.gOK.Left = Me.DataGrid.Left
        Me.gCancel.Left = Me.gOK.Left + Me.gOK.Width
        Me.gInsert.Visible = hasInsert
        Me.gEdit.Visible = hasEdit
        Me.gDelete.Visible = hasDelete
        Me.gOptions.Visible = hasOptions
        Me.gCustom.Visible = hasCustom
        Me.gOK.Visible = False
        Me.gCancel.Visible = False

        'GetConnection()
        'gTrans = gConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        gCmd.Transaction = gTrans
        gTransCommitted = False

    End Sub
    'Private Function GetConnection() As OdbcConnection
    '    Try
    '        gConnection.Open()
    '        gCmd = gConnection.CreateCommand
    '    Catch ex As Exception
    '        MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Gsel Connection")
    '    End Try
    '    Return gConnection
    'End Function
    Public Sub gInsert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gInsert.Click
        RaiseEvent ButtonClicked("Insert Prior")
        Me.gDelete.Visible = False
        Me.gInsert.Visible = False
        Me.gEdit.Visible = False
        Me.gOptions.Visible = False
        Me.gCustom.Visible = False
        Me.gOK.Visible = True
        Me.gCancel.Visible = True
        'me.Gsel1.gDataSet.Tables(0).Columns(me.Gsel1.gDataSet.Tables(0).Columns.Count-1).DataType.Name
        Me.DataGrid.ReadOnly = False
        Me.DataGrid.AllowNavigation = True
        Me.DataGrid.Enabled = True
        Try
            Me.BindingContext(Me.gDataSet.Tables(0)).EndCurrentEdit()
            Me.BindingContext(Me.gDataSet.Tables(0)).Position = Me.BindingContext(Me.gDataSet.Tables(0)).Count - 1
            Me.BindingContext(Me.gDataSet.Tables(0)).AddNew()
            Me.BindingContext(Me.gDataSet.Tables(0)).Position = Me.BindingContext(Me.gDataSet.Tables(0)).Count - 1
            Dim NewRowDex As Integer = Me.BindingContext(Me.gDataSet.Tables(0)).Position
            Dim z As Integer
            For z = 0 To Me.gDataSet.Tables(0).Columns.Count - 1
                If Me.gDataSet.Tables(0).Columns(z).DataType.Name = "String" Then
                    Me.gDataSet.Tables(0).Rows(NewRowDex)(z) = ""
                ElseIf Me.gDataSet.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                       Me.gDataSet.Tables(0).Columns(z).DataType.Name = "Double" Or _
                       Me.gDataSet.Tables(0).Columns(z).DataType.Name = "Single" Then
                    Me.gDataSet.Tables(0).Rows(NewRowDex)(z) = 0
                ElseIf Me.gDataSet.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                    Me.gDataSet.Tables(0).Rows(NewRowDex)(z) = False
                ElseIf Me.gDataSet.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                    Me.gDataSet.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                Else
                    MsgBox("Unhandled datatype in Gsel Insert:  " + Me.gDataSet.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to Gsel Insert")
                End If
            Next
            Me.DataGrid.CurrentRowIndex = Me.BindingContext(Me.gDataSet.Tables("ServObj")).Count - 1
            Me.DataGrid.Refresh()
        Catch ex As Exception

        End Try
        RaiseEvent ButtonClicked("Insert After")
    End Sub

    Public Sub gEdit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gEdit.Click
        RaiseEvent ButtonClicked("Edit Prior")
        If DoDefault Then
            Me.gDataSet.Tables(0).Rows(Me.DataGrid.CurrentRowIndex).BeginEdit()
            Me.DataGrid.ReadOnly = False
            Me.DataGrid.AllowNavigation = False
            Me.DataGrid.Enabled = True
            Me.DataGrid.Enabled = False
            Me.gDelete.Visible = False
            Me.gInsert.Visible = False
            Me.gEdit.Visible = False
            Me.gCustom.Visible = False
            Me.gOptions.Visible = False
            Me.gOK.Visible = True
            Me.gCancel.Visible = True
        End If
        RaiseEvent ButtonClicked("Edit After")
    End Sub

    Public Sub gDelete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gDelete.Click
        RaiseEvent ButtonClicked("Delete Prior")
        Me.BindingContext(Me.gDataSet.Tables(0)).RemoveAt(Me.DataGrid.CurrentRowIndex)
        Me.gDataSet.Tables(0).Rows(Me.DataGrid.CurrentRowIndex).EndEdit()
        Me.gDataAdapter.Update(Me.gDataSet.Tables(0))
        RaiseEvent ButtonClicked("Delete After")
    End Sub

    Public Sub gOptions_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gOptions.Click
        RaiseEvent ButtonClicked("Options Prior")
        RaiseEvent ButtonClicked("Options After")
    End Sub

    Public Sub gCustom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gCustom.Click
        RaiseEvent ButtonClicked("Custom Prior")
        RaiseEvent ButtonClicked("Custom After")
    End Sub

    Public Sub gOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gOK.Click
        RaiseEvent ButtonClicked("OK Prior")
        If DoDefault Then
            Me.gEdit.Text = "Edit"
            Me.gDelete.Visible = True
            Me.gInsert.Visible = True
            Me.gEdit.Visible = True
            Me.gCustom.Visible = hasCustom
            Me.gOptions.Visible = hasOptions
            Me.gOK.Visible = False
            Me.gCancel.Visible = False
        Else
            If CancelGselEdit Then
                Me.gCancel_Click(sender, e)
            End If
        End If
        RaiseEvent ButtonClicked("OK After")
    End Sub

    Public Sub gCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gCancel.Click
        RaiseEvent ButtonClicked("Cancel Prior")
        Me.BindingContext(Me.gDataSet.Tables(0)).CancelCurrentEdit()
        Me.gDataSet.Tables(0).Rows(Me.DataGrid.CurrentRowIndex).RejectChanges()
        If InEdit Then
            Me.gDataSet.Tables(0).Rows(Me.DataGrid.CurrentRowIndex).CancelEdit()
        Else
            Me.BindingContext(Me.gDataSet.Tables(0)).RemoveAt(Me.DataGrid.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(Me.DataGrid.DataSource, Me.DataGrid.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid.Refresh()
        Me.gDelete.Visible = True
        Me.gInsert.Visible = True
        Me.gEdit.Visible = True
        Me.gCustom.Visible = hasCustom
        Me.gOptions.Visible = hasOptions
        Me.gOK.Visible = False
        Me.gCancel.Visible = False
        RaiseEvent ButtonClicked("Cancel After")
    End Sub

    Public Sub DataGrid1_Navigate(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs) Handles DataGrid.Navigate
        RaiseEvent ButtonClicked("GselIC Prior")
        RaiseEvent ButtonClicked("GselIC After")
    End Sub
End Class
