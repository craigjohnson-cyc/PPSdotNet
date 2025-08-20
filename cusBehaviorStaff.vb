Imports System.Data.Odbc
Imports System.IO

Public Class cusBehaviorStaff

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oStaff As cntStaff

    'Data Adapters
    Friend daStaff As New OdbcDataAdapter
    Friend daStaffStuff As New OdbcDataAdapter

    'Data Sets
    Friend dsStaff As New DataSet
    Friend dsStaffStuff As New DataSet

    'Connections
    Private StaffConn As New OdbcConnection(strconn)
    Private StaffStuffConn As New OdbcConnection(strconn)

    'ODBC Commands
    Private StaffCmd As OdbcCommand
    Private StaffStuffCmd As OdbcCommand

    'ODBC Transactions
    Private StaffTrans As OdbcTransaction

    'Transaction Flags
    Private StaffTransCommitted As Boolean = True

    Friend rowvaluesatstart(0)
    Friend StaffPosition(0), StaffLocation(0)
    Friend ShortStaffList(0, 1)
    Friend colcount As Integer
    Friend inedit As Boolean
    Private DataChanged As Boolean
    Friend whichkey As Integer
    Friend Really As Boolean
    Private DeferredUpdateRay(0) As String
    Private DeferredUpdateCount As Integer
    Private lFirstTime As Boolean = True

    Friend Sub ActionOnStaff_Load(ByRef oCtrl As cntStaff, ByRef oForm As PPSDotNet.Form1)

        oStaff = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If lFirstTime Then
            lFirstTime = False

            LoadData()
            PopulatePickLists()
            FormatContainer()
        Else
            StartStaffTransaction()
        End If


    End Sub 'ActionOnStaff_Load

    Private Sub FormatContainer()
        With oStaff
            listoldstaff = False
            DataChanged = False
            .Visible = False

            .Text15.Text = ""
            .Text16.Text = ""
            If UserIsSysAdmin Then
                .StaffGrid.HasOptions = True
                .StaffGrid.gOptions.Text = "Undelete"
                .Label14.Visible = True
                .ComboBox3.Visible = True
                .Edit1.Visible = True
                .Button1.Visible = True
            Else
                .StaffGrid.HasOptions = False
                .Label14.Visible = False
                .ComboBox3.Visible = False
                .Edit1.Visible = False
                .Button1.Visible = False
            End If


            Dim z, y As Integer
            y = .BindingContext(dsStaff.Tables("Staff")).Count - 1
            For z = 0 To dsStaff.Tables("Staff").Columns.Count - 1
                If dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Boolean" Then
                    dsStaff.Tables("Staff").Columns(z).DefaultValue = False
                ElseIf dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Byte" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.SByte" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Char" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.String" Then
                    dsStaff.Tables("Staff").Columns(z).DefaultValue = ""
                ElseIf dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.DateTime" Then
                    dsStaff.Tables("Staff").Columns(z).DefaultValue = Now
                ElseIf dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Decimal" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Double" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Int16" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Int32" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Int64" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.Single" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.UInt16" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.UInt32" Or _
                       dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.UInt64" Then
                    dsStaff.Tables("Staff").Columns(z).DefaultValue = 0
                ElseIf dsStaff.Tables("Staff").Columns(z).DataType.FullName = "System.TimeSpan" Then
                    dsStaff.Tables("Staff").Columns(z).DefaultValue = ""
                Else
                    MsgBox("this datatypes fullname is: " & dsStaff.Tables("Staff").Columns(z).DataType.FullName, MsgBoxStyle.OkOnly)
                End If
            Next

            ' 0. rtrim(llast)+', '+rtrim(ffirst)+' '+middle as fullname,
            ' 1. llast, 
            ' 2. ffirst, 
            ' 3. middle, 
            ' 4. address, 
            ' 5. city, 
            ' 6. state, 
            ' 7. zip, 
            ' 8. phone, 
            ' 9. staff_id, 
            '10. positionn, 
            '11. Location, 
            '12. birthday, 
            '13. started, 
            '14. Security, 
            '15. moneyhr, 
            '16. username, 
            '17. allrights, 
            '18. secucasman, 
            '19. secuobject, 
            '20. secuservob, 
            '21. secuassign, 
            '22. secuschedu,
            '23. secucaseis,
            '24. secucasekey,
            '25. seculocati,
            '26. seculocat2,
            '27. secudaypro,
            '28. secudaypr2,
            '29. secuspecif,
            '30. secuspeci2,
            '31. staff.is_current,
            '32. signpolicy,
            '33. viewpage1,
            '34. viewpage2,
            '35. viewpage3,
            '36. viewpage4,
            '37. viewpage5,
            '38. viewpage7,
            '39. viewpage8,
            '40. viewvision,
            '41. "" as rolelist,
            '42. staff_key


            .StaffGrid.DataGrid.DataSource = dsStaff
            .StaffGrid.DataGrid.DataMember = "Staff"

            .Text1.DataBindings.Add("Text", dsStaff, "Staff.ffirst")
            .Text2.DataBindings.Add("Text", dsStaff, "Staff.middle")
            .Text3.DataBindings.Add("Text", dsStaff, "Staff.llast")
            .Text4.DataBindings.Add("Text", dsStaff, "Staff.address")
            .Text5.DataBindings.Add("Text", dsStaff, "Staff.city")
            .Combo1.DataBindings.Add("Text", dsStaff, "Staff.state")
            .Combo1.DataSource = allState
            .Combo1.DisplayMember = "state"
            .Text6.DataBindings.Add("Text", dsStaff, "Staff.zip")
            .Text7.DataBindings.Add("Text", dsStaff, "Staff.phone")
            .Text8.DataBindings.Add("Text", dsStaff, "Staff.staff_id")
            .ComboBox1.DataBindings.Add("Text", dsStaff, "Staff.positionn")
            .ComboBox1.DataSource = StaffPosition
            .ComboBox1.DisplayMember = "position"
            .ComboBox2.DataBindings.Add("Text", dsStaff, "Staff.Location")
            .ComboBox2.DataSource = StaffLocation
            .ComboBox2.DisplayMember = "location"
            '.DateTimePicker1.DataBindings.Add("Value", dsStaff, "Staff.birthday")
            '.DateTimePicker2.DataBindings.Add("Value", dsStaff, "Staff.started")
            '.NumericUpDown1.DataBindings.Add("Value", dsStaff, "Staff.Security")
            .DateTimePicker1.DataBindings.Add("Text", dsStaff, "Staff.birthday")
            .DateTimePicker2.DataBindings.Add("Text", dsStaff, "Staff.started")
            .NumericUpDown1.DataBindings.Add("Text", dsStaff, "Staff.Security")
            .Text11.DataBindings.Add("Text", dsStaff, "Staff.moneyhr")
            .Text14.DataBindings.Add("Text", dsStaff, "Staff.username")
            '17. allrights, 
            '18. secucasman, 
            '19. secuobject, 
            '20. secuservob, 
            '21. secuassign, 
            '22. secuschedu,
            '23. secucaseis,
            '24. secucasekey,
            '25. seculocati,
            '26. seculocat2,
            '27. secudaypro,
            '28. secudaypr2,
            '29. secuspecif,
            '30. secuspeci2,
            '31. staff.is_current,
            '32. signpolicy,
            '33. viewpage1,
            '34. viewpage2,
            '35. viewpage3,
            '36. viewpage4,
            '37. viewpage5,
            '38. viewpage7,
            '39. viewpage8,
            '40. viewvision,
            .Edit1.DataBindings.Add("Text", dsStaff, "Staff.rolelist")
            '42. staff_key

            enabler(False)

            .StaffGrid.gInsert.Enabled = permitted("Staff", "INSERT")
            .StaffGrid.gEdit.Enabled = permitted("Staff", "UPDATE")
            .StaffGrid.gDelete.Enabled = permitted("Staff", "DELETE")
            .StaffGrid.gOptions.Enabled = False

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Staff"

            FormatGsel("Staff", .StaffGrid)

            Dim iscurrentCol As New ClickableBooleanColumn
            'Dim iscurrentCol As New RevCheckBox
            'Dim iscurrentCol As New DataGridBoolColumn
            iscurrentCol.MappingName = "is_current"
            iscurrentCol.HeaderText = ""
            iscurrentCol.Width = 30
            'turn off tristate
            iscurrentCol.AllowNull = False
            ts1.GridColumnStyles.Add(iscurrentCol)

            Dim myDataCol As New DataGridTextBoxColumn
            myDataCol.HeaderText = "Staff"
            myDataCol.MappingName = "fullname"
            myDataCol.Width = (.StaffGrid.DataGrid.Width * 0.9) - 30
            ts1.GridColumnStyles.Add(myDataCol)
            Dim myDataCol3 As New DataGridTextBoxColumn
            ts1.GridColumnStyles.Add(myDataCol3)
            .StaffGrid.DataGrid.TableStyles.Add(ts1)

            .StaffGrid.DataGrid.CaptionVisible = False

            'Dim ImageList1 As ImageList
            'Try
            '    ImageList1.Images.Add(Image.FromFile("Q:\dotnet\PPSDotNet\redx2.bmp"))
            '    ImageList1.Images.Add(Image.FromFile("Q:\dotnet\PPSDotNet\whitebox.bmp"))
            'Catch ex As Exception
            '    MsgBox("Error reading images: " & ex.Message, MsgBoxStyle.OKOnly)
            'End Try
            '' Assign the ImageList to the button control.   
            '.Check2.ImageList = ImageList1

            .Visible = True
        End With 'oStaff

    End Sub
    Private Sub StartStaffTransaction()
        GetConnection()
        StaffTrans = StaffConn.BeginTransaction(IsolationLevel.ReadUncommitted)
        StaffCmd.Transaction = StaffTrans
        StaffTransCommitted = False

    End Sub
    Private Sub LoadData()
        If StaffTransCommitted Then
            StartStaffTransaction()
        End If
        Dim tq As String
        If listoldstaff Then
            tq = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as fullname,llast,ffirst,middle,address,city,state,zip,phone,staff_id,positionn,location,birthday,started,security,moneyhr,username,allrights,secucasman,secuobject,secuservob,secuassign,"
            tq = tq + "secuschedu,secucaseis,secucasekey,seculocati,seculocat2,secudaypro,secudaypr2,secuspecif,secuspeci2,is_current,signpolicy,viewpage1,viewpage2,viewpage3,viewpage4,viewpage5,viewpage7,viewpage8,viewvision,'' as rolelist,staff_key "
            tq = tq + "from staff order by llast, ffirst, middle, str(staff_key,10)"
        Else
            tq = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as fullname,llast,ffirst,middle,address,city,state,zip,phone,staff_id,positionn,location,birthday,started,security,moneyhr,username,allrights,secucasman,secuobject,secuservob,secuassign,"
            tq = tq + "secuschedu,secucaseis,secucasekey,seculocati,seculocat2,secudaypro,secudaypr2,secuspecif,secuspeci2,is_current,signpolicy,viewpage1,viewpage2,viewpage3,viewpage4,viewpage5,viewpage7,viewpage8,viewvision,'' as rolelist,staff_key "
            tq = tq + "from staff where is_current=1 order by llast, ffirst, middle, str(staff_key,10)"
        End If
        Try
            StaffCmd.CommandText = tq
            daStaff.SelectCommand = StaffCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daStaff)
            daStaff.Fill(dsStaff, "Staff")
            daStaff.InsertCommand = cb.GetInsertCommand()
            daStaff.UpdateCommand = cb.GetUpdateCommand()
            daStaff.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access Staff table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Staff")
        End Try

    End Sub

    Private Sub PerformLogicBindings()
        With oStaff
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .StaffGrid.gInsert.Click, AddressOf ActionOn_StaffGrid_Insert_Click
            AddHandler .StaffGrid.gEdit.Click, AddressOf ActionOn_StaffGrid_Edit_Click
            AddHandler .StaffGrid.gDelete.Click, AddressOf ActionOn_StaffGrid_Delete_Click
            AddHandler .Check1.CheckedChanged, AddressOf ActionOn_Check1_CheckedChanged
            AddHandler .Check2.Paint, AddressOf ActionOn_Check2_Paint
            AddHandler .Check2.Paint, AddressOf ActionOn_BoolColumn_Paint
            AddHandler .Check2.CheckStateChanged, AddressOf ActionOn_Check2_CheckStateChanged
            AddHandler .StaffGrid.DataGrid.CurrentCellChanged, AddressOf ActionOn_StaffGrid_CurrentCellChanged
            AddHandler .StaffGrid.gOptions.Click, AddressOf ActionOn_StaffGrid_Options_Click
            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .Text1.LostFocus, AddressOf ActionMakeFullName
            AddHandler .Text2.LostFocus, AddressOf ActionMakeFullName
            AddHandler .Text3.LostFocus, AddressOf ActionMakeFullName
            AddHandler .Text2.GotFocus, AddressOf ActionOn_Text2_GotFocus
            AddHandler .Text3.GotFocus, AddressOf ActionOn_Text3_GotFocus
            AddHandler .Text4.GotFocus, AddressOf ActionOn_Text4_GotFocus
            AddHandler .Text5.GotFocus, AddressOf ActionOn_Text5_GotFocus
            AddHandler .Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text11.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text14.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text15.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text16.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Edit1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .StaffGrid.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Text2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check9.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check10.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check11.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check12.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check13.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check14.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check15.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check16.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check17.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check18.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Text1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oStaff
    End Sub

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oStaff.BindingContext(dsStaff.Tables("Staff")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        If DeferredUpdateRay.GetUpperBound(0) > 0 Then
            Dim z As Integer
            For z = 0 To DeferredUpdateRay.GetUpperBound(0)
                If Not DeferredUpdateRay(z) = Nothing Then
                    Try
                        StaffCmd.CommandText = DeferredUpdateRay(z).Trim
                        StaffCmd.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Error!: " & ex.Message)
                    End Try
                End If
            Next
        End If
        Try
            StaffTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsStaff.Clear()
        dsStaff.Dispose()
        dsStaff = Nothing
        daStaff.Dispose()
        daStaff = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oStaff.BindingContext(dsStaff.Tables("Staff")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        If DeferredUpdateRay.GetUpperBound(0) > 0 Then
            Dim z As Integer
            For z = 0 To DeferredUpdateRay.GetUpperBound(0)
                If "" <> DeferredUpdateRay(z).Trim Then
                    StaffCmd.CommandText = DeferredUpdateRay(z).Trim
                    StaffCmd.ExecuteNonQuery()
                End If
            Next
        End If
        Try
            StaffTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsStaff.Tables("Staff").Rows(oStaff.StaffGrid.DataGrid.CurrentRowIndex).AcceptChanges()
        dropconn(StaffConn)
        dsStaff.Clear()
        LoadData()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        StaffTrans.Rollback()
        dsStaff.Clear()
        dsStaff.Dispose()
        dsStaff = Nothing
        daStaff.Dispose()
        daStaff = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_StaffGrid_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            If .StaffGrid.gInsert.Text = "Insert" Then
                DataChanged = True
                .btnCancel.Enabled = True
                inedit = 0
                Try
                    '.BindingContext(dsStaff.Tables("Staff")).EndCurrentEdit()
                    .BindingContext(dsStaff.Tables("Staff")).Position = .BindingContext(dsStaff.Tables("Staff")).Count - 1
                    .BindingContext(dsStaff.Tables("Staff")).AddNew()
                    .BindingContext(dsStaff.Tables("Staff")).Position = .BindingContext(dsStaff.Tables("Staff")).Count - 1
                    .StaffGrid.Refresh()
                    .StaffGrid.DataGrid.ReadOnly = False
                    .StaffGrid.DataGrid.CurrentRowIndex = .BindingContext(dsStaff.Tables("Staff")).Count - 2
                    .StaffGrid.DataGrid.CurrentRowIndex = .BindingContext(dsStaff.Tables("Staff")).Count - 1
                    .Refresh()
                    dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(dsStaff.Tables("Staff").Columns.Count - 1) = GetaKey("Staff")
                Catch ex As Exception

                End Try
                enabler(True)
                .StaffGrid.gInsert.Text = "OK"
                .StaffGrid.gEdit.Text = "Cancel"
                .StaffGrid.gDelete.Enabled = False
                .StaffGrid.gDelete.Visible = False
                .Text1.Focus()
            Else   'OK click 
                '.BindingContext(dsStaff.Tables("Staff")).EndCurrentEdit()
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).EndEdit()
                'dsStaff.Tables("Staff").Rows(StaffGrid.CurrentRowIndex).AcceptChanges()
                daStaff.Update(dsStaff.Tables("Staff"))
                .StaffGrid.gInsert.Text = "Insert"
                .StaffGrid.gEdit.Text = "Edit"
                .StaffGrid.gDelete.Visible = True
                .StaffGrid.gDelete.Enabled = True
                enabler(False)
                inedit = 1
            End If
        End With 'oStaff

    End Sub 'ActionOn_gInsert_Click

    Friend Sub ActionOn_StaffGrid_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            If .StaffGrid.gEdit.Text = "Edit" Then
                DataChanged = True
                .btnCancel.Enabled = True
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).BeginEdit()
                enabler(True)
                .StaffGrid.gInsert.Text = "OK"
                .StaffGrid.gEdit.Text = "Cancel"
                .StaffGrid.gDelete.Enabled = False
                .StaffGrid.gDelete.Visible = False
                .Text1.Focus()
                inedit = 1
            Else  'Cancel click
                .BindingContext(dsStaff.Tables("Staff")).CancelCurrentEdit()
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).RejectChanges()
                If inedit Then
                    dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).CancelEdit()
                    'restorecurrentrow()
                    Dim cm As CurrencyManager = DirectCast(.BindingContext(.StaffGrid.DataGrid.DataSource, .StaffGrid.DataGrid.DataMember), CurrencyManager)
                    cm.Refresh()
                Else
                    .BindingContext(dsStaff.Tables("Staff")).RemoveAt(.StaffGrid.DataGrid.CurrentRowIndex)
                End If
                Dim ctrl As Control
                For Each ctrl In .Controls
                    ctrl.Refresh()
                Next
                .StaffGrid.gInsert.Text = "Insert"
                .StaffGrid.gEdit.Text = "Edit"
                .StaffGrid.gDelete.Visible = True
                .StaffGrid.gDelete.Enabled = True
                enabler(False)
                inedit = 0
            End If 'Me.gEdit.Text = "Edit"
        End With 'oStaff

    End Sub 'ActionOn_gEdit_Click

    Friend Sub ActionOn_StaffGrid_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'If dsStaff.Tables("Staff").Rows(StaffGrid.CurrentRowIndex)(31) Then
        '    DataChanged = True
        '    Me.FormCancel.Enabled = True
        '    dsStaff.Tables("Staff").Rows(StaffGrid.CurrentRowIndex).BeginEdit()
        '    dsStaff.Tables("Staff").Rows(StaffGrid.CurrentRowIndex)(31) = 0
        '    dsStaff.Tables("Staff").Rows(StaffGrid.CurrentRowIndex).EndEdit()
        '    daStaff.Update(dsStaff.Tables("Staff"))
        'Else
        '    If userissysadmin Then
        '        DataChanged = True
        '        Me.FormCancel.Enabled = True
        '        Me.BindingContext(dsStaff.Tables("Staff")).RemoveAt(StaffGrid.CurrentRowIndex)
        '    Else
        '        MsgBox("You do not have sufficent rights to delete Staff", MsgBoxStyle.Information + MsgBoxStyle.OKOnly, "Insufficent Rights")
        '    End If
        'End If

        Dim tq2 As String

        '        Public nocloseconn
        '        local(goforit, holdex, closecon)
        'closecon=.f.
        'icando=.t.
        '        With thisform.gsel1
        With oStaff
            If "" <> dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(16).trim And Not UserIsSysAdmin Then
                MsgBox("This user has a valid login and can only be deleted by a System Administrator", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                '                nodefault()
            Else
                Try
                    StaffStuffConn.Open()
                    StaffStuffCmd = StaffStuffConn.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection StaffStuff" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                '                holdlock = thisform.lockscreen
                '    thisform.lockscreen=.t.
                '    if .dataray[max(1,.list.listindex),32]
                If dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(31) Then
                    '      do getconn
                    '*!*	      oConnection = CreateObject("adodb.connection")
                    '*!*	      oConnection.ConnectionString="PROVIDER=SQLOLEDB;SERVER="+trim(odbcservername)+";DATABASE="+trim(odbcdatabase)+";UID="+trim(odbcusername)+";PWD="+trim(loginpass)+";"
                    '*!*	      oConnection.Open
                    '                        oServobj = CreateObject("ADODB.Recordset")
                    '                        oServobj.ActiveConnection = oConnection
                    '      oServobj.Open("select resp_key from servobj where servobj.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select resp_key from servobj where servobj.resp_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "Servobj")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access Servobj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Servobj")
                    End Try

                    '                        oTrainobj = CreateObject("ADODB.Recordset")
                    '                        oTrainobj.ActiveConnection = oConnection
                    '      oTrainobj.Open("select resp_key from objectiv where objectiv.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select resp_key from objectiv where objectiv.resp_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "Objectiv")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access Objectiv table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Objectiv")
                    End Try

                    '                        oSchedule = CreateObject("ADODB.Recordset")
                    '                        oSchedule.ActiveConnection = oConnection
                    '      oSchedule.Open("select resp_key from schedule where schedule.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select resp_key from schedule where schedule.resp_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "Schedule")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
                    End Try

                    '                        oClients1 = CreateObject("ADODB.Recordset")
                    '                        oClients1.ActiveConnection = oConnection
                    '      oClients1.Open("select resp_key from clients where clients.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select resp_key from clients where clients.resp_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "Clients")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access Clients table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Clients")
                    End Try

                    '                        oMpfelements = CreateObject("ADODB.Recordset")
                    '                        oMpfelements.ActiveConnection = oConnection
                    '      oMpfelements.Open("select resp_key from mpfelements where mpfelements.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select resp_key from mpfelements where mpfelements.resp_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "mpfelements")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access mpfelements table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select mpfelements")
                    End Try

                    '                        oTeammemb = CreateObject("ADODB.Recordset")
                    '                        oTeammemb.ActiveConnection = oConnection
                    '      oTeammemb.Open("select staff_key from teammemb where teammemb.staff_key="+ltrim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select staff_key from teammemb where teammemb.staff_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "teammemb")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access teammemb table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select teammemb")
                    End Try
                    '      if .not. oServobj.eof .or. .not. oTrainobj.eof .or. .not. oSchedule.eof .or. .not. oClients1.eof .or. .not. oMpfelements.eof .or. .not. oTeammemb.eof
                    If dsStaffStuff.Tables("Servobj").Rows.Count > 0 Or _
                       dsStaffStuff.Tables("Objectiv").Rows.Count > 0 Or _
                       dsStaffStuff.Tables("Schedule").Rows.Count > 0 Or _
                       dsStaffStuff.Tables("Clients").Rows.Count > 0 Or _
                       dsStaffStuff.Tables("mpfelements").Rows.Count > 0 Or _
                       dsStaffStuff.Tables("teammemb").Rows.Count > 0 _
                    Then
                        Dim transfer As MsgBoxResult
                        transfer = MsgBox("Transfer responsibilities to another staff member?", MsgBoxStyle.Question + MsgBoxStyle.YesNo)
                        '                            If thisform.deferredupdatecount > 0 Then
                        '                                saveit = timedmessage("We must save any changes before continuing. Click 'Yes' to save and continue.  Click 'No' to save changes later.  Clicking 'No' will not change this checkbox.", 68)
                        '                                If saveit = 6 Then
                        '            nocloseconn=.f.
                        '                                    thisform.formapply.click()
                        '                                End If
                        '                            End If
                        If transfer = MsgBoxResult.Yes Then
                            '    hc=set("COMPATIBLE")
                            '    set compatible off
                            '    oStaff = CreateObject("ADODB.Recordset")
                            '    oStaff.ActiveConnection = oConnection
                            '    oStaff.Open("select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, staff_key from staff where staff.is_current=1 order by staffull", , 1, 3)
                            tq2 = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, staff_key from staff where staff.is_current=1 order by staffull"
                            Try
                                StaffStuffCmd.CommandText = tq2
                                daStaffStuff.SelectCommand = StaffStuffCmd
                                daStaffStuff.Fill(dsStaffStuff, "StaffList")
                            Catch ex As Exception
                                MsgBox("Error: Unable to access Staff table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Staff")
                            End Try
                            '                                    If .not.oStaff.eof Then
                            '            public staffray[1,2]
                            '            staffray[1,1]=""
                            '            staffray[1,2]=0
                            '                                        z = 0
                            '                                        Do While .not.oStaff.eof
                            If dsStaffStuff.Tables("StaffList").Rows.Count > 0 Then
                                ReDim ShortStaffList(dsStaffStuff.Tables("StaffList").Rows.Count - 2, 1)
                                Dim k As Integer
                                Dim StaffRow As DataRow
                                k = 0
                                For Each StaffRow In dsStaffStuff.Tables("StaffList").Rows
                                    If Not StaffRow("staff_key") = dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42) Then
                                        ShortStaffList(k, 0) = StaffRow("staffull")
                                        ShortStaffList(k, 1) = StaffRow("staff_key")
                                        k = k + 1
                                    End If
                                Next
                            End If
                            '              dimension staffray[z+1,2]
                            '              staffray[z+1,1]=trim(oStaff.fields("staffull").value)
                            '              staffray[z+1,2]=oStaff.fields("staff_key").value
                            '                                            oStaff.MoveNext()
                            '                                            z = z + 1
                            '                                            enddo()
                            '          endif
                            '                                    oStaff.Close()
                            '                                    oStaff = ""
                            '          set compatible &hc

                            '          dimension allbut1staff[alen(staffray,1),2]
                            '                                    acopy(staffray, allbut1staff)
                            '          adel(allbut1staff,asubscript(allbut1staff,ascan(allbut1staff,.dataray[max(1,.list.listindex),43]),1))
                            '          dimension allbut1staff[alen(allbut1staff,1)-1,2]
                            '          do form transferresp
                            Dim xFerRespForm As New TransferResp
                            xFerRespForm.ShowDialog()
                            xFerRespForm.Dispose()
                            xFerRespForm = Nothing
                            If Really Then
                                'DeferredUpdateCount = IIf(dsStaffStuff.Tables("Servobj").Rows.Count = 0, 0, dsStaffStuff.Tables("Servobj").Rows.Count - 1) + _
                                '                      IIf(dsStaffStuff.Tables("Objectiv").Rows.Count = 0, 0, dsStaffStuff.Tables("Objectiv").Rows.Count - 1) + _
                                '                      IIf(dsStaffStuff.Tables("Schedule").Rows.Count = 0, 0, dsStaffStuff.Tables("Schedule").Rows.Count - 1) + _
                                '                      IIf(dsStaffStuff.Tables("Clients").Rows.Count = 0, 0, dsStaffStuff.Tables("Clients").Rows.Count - 1) + _
                                '                      IIf(dsStaffStuff.Tables("mpfelements").Rows.Count = 0, 0, dsStaffStuff.Tables("mpfelements").Rows.Count - 1) + _
                                '                      IIf(dsStaffStuff.Tables("teammemb").Rows.Count = 0, 0, dsStaffStuff.Tables("teammemb").Rows.Count - 1)
                                DeferredUpdateCount = IIf(dsStaffStuff.Tables("Servobj").Rows.Count = 0, 0, 1) + _
                                                      IIf(dsStaffStuff.Tables("Objectiv").Rows.Count = 0, 0, 1) + _
                                                      IIf(dsStaffStuff.Tables("Schedule").Rows.Count = 0, 0, 1) + _
                                                      IIf(dsStaffStuff.Tables("Clients").Rows.Count = 0, 0, 1) + _
                                                      IIf(dsStaffStuff.Tables("mpfelements").Rows.Count = 0, 0, 1) + _
                                                      IIf(dsStaffStuff.Tables("teammemb").Rows.Count = 0, 0, 1)
                                Dim kounter As Integer
                                kounter = DeferredUpdateRay.GetUpperBound(0)
                                ReDim Preserve DeferredUpdateRay(DeferredUpdateRay.GetUpperBound(0) + DeferredUpdateCount)
                                Dim aRow As DataRow
                                'If .not.oServobj.eof Then
                                '     tranmodi="update servobj set servobj.resp_key='"+ltrim(str(which1key))+"' where servobj.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("Servobj").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("Servobj").Rows
                                        DeferredUpdateRay(kounter) = "update servobj set servobj.resp_key='" + whichkey.ToString.Trim + "' where servobj.resp_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                                'If .not.oTrainobj.eof Then
                                '     tranmodi="update objectiv set objectiv.resp_key='"+ltrim(str(which1key))+"' where objectiv.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("Objectiv").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("Objectiv").Rows
                                        DeferredUpdateRay(kounter) = "update objectiv set objectiv.resp_key='" + whichkey.ToString.Trim + "' where objectiv.resp_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                                'If .not.oSchedule.eof Then
                                '     tranmodi="update schedule set schedule.resp_key='"+ltrim(str(which1key))+"' where schedule.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("Schedule").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("Schedule").Rows
                                        DeferredUpdateRay(kounter) = "update schedule set schedule.resp_key='" + whichkey.ToString.Trim + "' where schedule.resp_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                                'If .not.oClients1.eof Then
                                '     tranmodi="update clients set clients.resp_key='"+ltrim(str(which1key))+"' where clients.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("Clients").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("Clients").Rows
                                        DeferredUpdateRay(kounter) = "update clients set clients.resp_key='" + whichkey.ToString.Trim + "' where clients.resp_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                                'If .not.oMpfelements.eof Then
                                '     tranmodi="update mpfelements set mpfelements.resp_key='"+ltrim(str(which1key))+"' where mpfelements.resp_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("mpfelements").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("mpfelements").Rows
                                        DeferredUpdateRay(kounter) = "update mpfelements set mpfelements.resp_key='" + whichkey.ToString.Trim + "' where mpfelements.resp_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                                'If .not.oTeammemb.eof Then
                                '     tranmodi="update teammemb set teammemb.staff_key='"+ltrim(str(which1key))+"' where teammemb.staff_key="+ltrim(str(.dataray[max(1,.list.listindex),43]))
                                '     thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                                '     dimension thisform.deferredupdates[thisform.deferredupdatecount]
                                '     thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                                'End If
                                If dsStaffStuff.Tables("teammemb").Rows.Count > 0 Then
                                    For Each aRow In dsStaffStuff.Tables("teammemb").Rows
                                        DeferredUpdateRay(kounter) = "update teammemb set teammemb.staff_key='" + whichkey.ToString.Trim + "' where teammemb.staff_key=" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                                        kounter = kounter + 1
                                        Exit For
                                    Next
                                End If
                            End If
                        End If
                    End If
                    '                        With thisform
                    'if .pageframe1.page1.text14.visible .and. ""<>ltrim(.gsel1.dataray[max(1,.gsel1.list.listindex),17])
                    If .Text14.Visible And "" <> dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(16).trim Then
                        Dim kounter As Integer
                        kounter = DeferredUpdateRay.GetUpperBound(0) + 1
                        ReDim Preserve DeferredUpdateRay(DeferredUpdateRay.GetUpperBound(0) + 2)
                        DeferredUpdateRay(kounter) = "exec sp_dropuser '" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(16).ToString.Trim + "'"
                        kounter = kounter + 1
                        DeferredUpdateRay(kounter) = "exec sp_droplogin '" + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(16).ToString.Trim + "'"
                        '     .deferredupdatecount = .deferredupdatecount + 1
                        '     dimension .deferredupdates[.deferredupdatecount]
                        '     .deferredupdates[.deferredupdatecount]="exec sp_dropuser '"+ltrim(.gsel1.dataray[max(1,.gsel1.list.listindex),17])+"'"
                        '     .deferredupdatecount = .deferredupdatecount + 1
                        '     dimension .deferredupdates[.deferredupdatecount]
                        '     .deferredupdates[.deferredupdatecount]="exec sp_droplogin '"+ltrim(.gsel1.dataray[max(1,.gsel1.list.listindex),17])+"'"
                    Else
                        '     icando=.f.
                    End If
                    '.gsel1.refreshthis()
                    '.pageframe1.page2.gsel2.list.interactivechange()
                    'endwith()
                    '.archiveflagfieldname = "is_current"
                    'dodefault()
                    'holdex = .list.listindex
                    'For z = 1 To .rowcount
                    '     .list.listindex = z
                    '     if .dataray[z,32]=.f.
                    '          .list.picture(.list.listitemid) = "redx2.bmp"
                    '     Else
                    '          .list.picture(.list.listitemid) = "whitex2.bmp"
                    '     End If
                    'Next
                    '.list.listindex = holdex
                    'if thisform.check1.value=.t.
                    '     .bcustom.enabled=.t.
                    'Else
                    '     .bcustom.enabled=.f.
                    'End If
                    dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).BeginEdit()
                    dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(31) = 0
                    dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).EndEdit()
                    daStaff.Update(dsStaff.Tables("Staff"))
                Else
                    'oSign = CreateObject("ADODB.Recordset")
                    'oSign.ActiveConnection = oConnection
                    'oSign.Open("select einitial from prognote where printed=0 and prognote.staff_key="+trim(str(.dataray[max(1,.list.listindex),43])), , 1, 3)
                    tq2 = "select einitial from prognote where printed=0 and prognote.staff_key=" & dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(42).ToString.Trim
                    Try
                        StaffStuffCmd.CommandText = tq2
                        daStaffStuff.SelectCommand = StaffStuffCmd
                        daStaffStuff.Fill(dsStaffStuff, "prognote")
                    Catch ex As Exception
                        MsgBox("Error: Unable to access prognote table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select prognote")
                    End Try
                    'If .not.oSign.eof Then
                    '     timedmessage("This staff member has signed notes that have not been printed. Delete cannot be performed.", 64)
                    'else 3,4,2
                    '     if ""==trim(.dataray[max(1,.list.listindex),4])
                    '          staffname=trim(.dataray[max(1,.list.listindex),3])+" "+trim(.dataray[max(1,.list.listindex),2])
                    '     Else
                    '          staffname=trim(.dataray[max(1,.list.listindex),3])+" "+trim(.dataray[max(1,.list.listindex),4])+" "+trim(.dataray[max(1,.list.listindex),2])
                    '     End If
                    '     goforit = timedmessage("This will permanently delete the entire record for " + staffname + ".  Are you sure?", 308)
                    '     If goforit = 6 Then
                    '          .archiveflagfieldname = ""
                    '          dodefault()
                    '     End If
                    'End If
                    If dsStaffStuff.Tables("prognote").Rows.Count > 0 Then
                        MsgBox("This staff member has signed notes that have not been printed. Delete cannot be performed.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    Else
                        Dim result As MsgBoxResult
                        result = MsgBox("This will permanently delete the entire record for " + dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(0) + ".  Are you sure?", MsgBoxStyle.Exclamation + MsgBoxStyle.YesNo)
                        If result = MsgBoxResult.Yes Then
                            DataChanged = True
                            .btnCancel.Enabled = True
                            .BindingContext(dsStaff.Tables("Staff")).RemoveAt(.StaffGrid.DataGrid.CurrentRowIndex)
                        End If
                    End If
                    'oSign.close()
                    'oSign = ""
                End If
                '                thisform.lockscreen = holdlock
                '                If Type("oServobj") = "O" Then
                '                    oServobj.close()
                '                    oServobj = ""
                '                End If
                '                If Type("oTrainobj") = "O" Then
                '                    oTrainobj.close()
                '                    oTrainobj = ""
                '                End If
                '                If Type("oSchedule") = "O" Then
                '                    oSchedule.close()
                '                    oSchedule = ""
                '                End If
                '                If Type("oClients1") = "O" Then
                '                    oClients1.close()
                '                    oClients1 = ""
                '                End If
                '                If Type("oMpfelements") = "O" Then
                '                    oMpfelements.close()
                '                    oMpfelements = ""
                '                End If
                '                If Type("oTeammemb") = "O" Then
                '                    oTeammemb.close()
                '                    oTeammemb = ""
                '                End If
                '                .refreshthis()
                dsStaffStuff.Clear()
                dsStaffStuff.Dispose()
                dsStaffStuff = Nothing
            End If
        End With 'oStaff

    End Sub 'ActionOn_gDelete_Click

    Private Sub PopulatePickLists()
        Dim daPkList As New OdbcDataAdapter
        Dim dsPkList As New DataSet
        Dim oPicklistCmd As New OdbcCommand
        Dim oConn = New OdbcConnection
        oConn.ConnectionString = strconn
        oPicklistCmd = oConn.CreateCommand
        oPicklistCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'STAFF.POSITION' ORDER BY ORDR, ITEM"
        daPkList.SelectCommand = oPicklistCmd
        Try
            daPkList.Fill(dsPkList, "PkList")
        Catch ex As Exception
            MsgBox("Error: Unable to select from PIKLIST table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
        End Try
        If dsPkList.Tables("PkList").Rows.Count > 0 Then
            ReDim StaffPosition(dsPkList.Tables("PkList").Rows.Count - 1)
            Dim k As Integer
            Dim RowPkList As DataRow
            k = 0
            For Each RowPkList In dsPkList.Tables("PkList").Rows
                StaffPosition(k) = RowPkList("item").trim
                k = k + 1
            Next
        End If
        dsPkList.Clear()

        oPicklistCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'STAFF.LOCATION' ORDER BY ORDR, ITEM"
        daPkList.SelectCommand = oPicklistCmd
        Try
            daPkList.Fill(dsPkList, "PkList")
        Catch ex As Exception
            MsgBox("Error: Unable to select from PIKLIST table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
        End Try
        If dsPkList.Tables("PkList").Rows.Count > 0 Then
            ReDim StaffLocation(dsPkList.Tables("PkList").Rows.Count - 1)
            Dim k As Integer
            Dim RowPkList As DataRow
            k = 0
            For Each RowPkList In dsPkList.Tables("PkList").Rows
                StaffLocation(k) = RowPkList("item").trim
                k = k + 1
            Next
        End If
        dsPkList.Clear()

        dsPkList.Dispose()
        dsPkList = Nothing
        daPkList.Dispose()
        daPkList = Nothing
    End Sub
    Private Sub enabler(ByVal param As Boolean)

        With oStaff
            .StaffGrid.DataGrid.ReadOnly = Not param
            .StaffGrid.Enabled = Not param
            .Text1.Enabled = param
            .Text2.Enabled = param
            .Text3.Enabled = param
            .Text4.Enabled = param
            .Text5.Enabled = param
            .Text6.Enabled = param
            .Text7.Enabled = param
            .Text8.Enabled = param
            .Text11.Enabled = param
            .Text14.Enabled = param
            .Text15.Enabled = param
            .Text16.Enabled = param
            .Edit1.Enabled = param
            .Combo1.Enabled = param
            .ComboBox1.Enabled = param
            .ComboBox2.Enabled = param
            .ComboBox3.Enabled = param
            .Check2.Enabled = param
            .DateTimePicker1.Enabled = param
            .DateTimePicker2.Enabled = param
            .NumericUpDown1.Enabled = param
        End With 'oStaff

    End Sub

    'Private Sub Check2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Check2.CheckedChanged
    '    If Me.Check2.Checked Then
    '        Me.Check2.ImageIndex = 0
    '    Else
    '        Me.Check2.ImageIndex = 1
    '    End If
    'End Sub

    Friend Sub ActionOn_Check1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim response As MsgBoxResult

        If DataChanged Then
            response = MsgBox("This will commit you changes to the database and you will no longer be able to cancel these changes.  Do you wish to continue?", MsgBoxStyle.Information + MsgBoxStyle.YesNo)
        Else
            response = MsgBoxResult.Yes
        End If 'DataChanged

        With oStaff
            If response = MsgBoxResult.Yes Then
                If .Check1.Checked Then
                    listoldstaff = True
                Else
                    listoldstaff = False
                End If 'Me.Check1.Checked
                Try
                    .BindingContext(dsStaff.Tables("Staff")).EndCurrentEdit()
                    'daStaff.Update(dsStaff.Tables("Staff"))
                    DataChanged = False
                Catch ex As Exception
                    MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try
                If DeferredUpdateRay.GetUpperBound(0) > 0 Then
                    Dim z As Integer
                    For z = 0 To DeferredUpdateRay.GetUpperBound(0)
                        If "" <> DeferredUpdateRay(z).Trim Then
                            StaffCmd.CommandText = DeferredUpdateRay(z).Trim
                            StaffCmd.ExecuteNonQuery()
                        End If
                    Next
                End If
                Try
                    StaffTrans.Commit()
                Catch ex As Exception
                    MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(StaffConn)
                dsStaff.Clear()
                LoadData()
                .btnCancel.Enabled = False
            End If 'response = MsgBoxResult.Yes 
        End With 'oStaff

    End Sub 'ActionOnCheck1_CheckedChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oStaff.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Check2_Paint(ByVal sender As Object, ByVal e As System.Windows.Forms.PaintEventArgs)

        With oStaff
            Dim rct As Rectangle = New Rectangle(0, _
                                                 CInt((.Check2.Height - .Check2.Font.Size) * 0.5), _
                                                 CInt(.Check2.Font.Size), _
                                                 CInt(.Check2.Font.Size) _
                                                )
            e.Graphics.FillRectangle( _
                                     New SolidBrush(.Check2.BackColor), _
                                     New Rectangle(0, _
                                                   0, _
                                                   .Check2.Width, _
                                                   .Check2.Height) _
                                    )

            Select Case .Check2.CheckState
                Case CheckState.Checked
                    e.Graphics.FillRectangle(New SolidBrush(Color.White), rct)
                    e.Graphics.DrawLine(New System.Drawing.Pen(Color.Red, 2), _
                                            rct.X, _
                                            rct.Y, _
                                            rct.X + rct.Height, _
                                            rct.Y + rct.Width)
                    e.Graphics.DrawLine(New System.Drawing.Pen(Color.Red, 2), _
                                            rct.X + rct.Height, _
                                            rct.Y, _
                                            rct.X, _
                                            rct.Y + rct.Width)
                Case CheckState.Indeterminate
                    e.Graphics.FillRectangle(New SolidBrush(Color.Green), rct)
                Case CheckState.Unchecked
                    e.Graphics.FillRectangle(New SolidBrush(Color.White), rct)
            End Select 'Case .Check2.CheckState

            e.Graphics.DrawString( _
                                  .Check2.Text, _
                                  .Check2.Font, _
                                  New SolidBrush(.Check2.ForeColor), _
                                  CInt(.Check2.Font.Size + 4), _
                                  CInt((.Check2.Height - .Check2.Font.Size) * 0.5) _
                                 )
        End With 'oStaff

    End Sub 'ActionOnCheck2_Paint

    Friend Sub ActionOn_Check2_CheckStateChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oStaff.Check2.Invalidate()

    End Sub 'ActionOnCheck2_CheckStateChanged

    Friend Sub ActionOn_BoolColumn_Paint(ByVal sender As Object, ByVal e As System.Windows.Forms.PaintEventArgs)

        With oStaff

            Dim rct As Rectangle = New Rectangle(0, _
                                                 CInt((.Check2.Height - .Check2.Font.Size) * 0.5), _
                                                 CInt(.Check2.Font.Size), CInt(.Check2.Font.Size))
            e.Graphics.FillRectangle( _
                                      New SolidBrush(.Check2.BackColor), _
                                      New Rectangle(0, 0, .Check2.Width, .Check2.Height) _
                                    )
            Select Case .Check2.CheckState
                Case CheckState.Checked
                    e.Graphics.DrawLine(New System.Drawing.Pen(Color.Red), _
                                        rct.Top, _
                                        rct.Right, _
                                        rct.Bottom, _
                                        rct.Left)
                    e.Graphics.DrawLine(New System.Drawing.Pen(Color.Red), _
                                        rct.Top, _
                                        rct.Left, _
                                        rct.Bottom, _
                                        rct.Right)
                Case CheckState.Indeterminate
                    e.Graphics.FillRectangle(New SolidBrush(Color.Green), rct)
                Case CheckState.Unchecked
                    e.Graphics.FillRectangle(New SolidBrush(Color.White), rct)
            End Select 'Case .Check2.CheckState

            e.Graphics.DrawString( _
                                  .Check2.Text, _
                                  .Check2.Font, _
                                  New SolidBrush(.Check2.ForeColor), _
                                  CInt(.Check2.Font.Size + 4), _
                                  CInt((.Check2.Height - .Check2.Font.Size) * 0.5) _
                                 )
        End With 'oStaff

    End Sub 'ActionOnBoolColumn_Paint

    Private Function GetConnection() As OdbcConnection
        Try
            StaffConn.Open()
            StaffCmd = StaffConn.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return StaffConn
    End Function


    '    THIS.grcColumn1.AddObject("spnQuantity", "SPINNER")
    'THIS.grcColumn1.AddObject("cboQuantity", "COMBOBOX")
    'THIS.grcColumn1.CurrentControl = "spnQuantity"
    '* The following lines of code make sure the control is visible
    '* and is diplayed in every row in the grid
    'THIS.grcColumn1.spnQuantity.Visible = .T.
    'THIS.grcColumn1.Sparse = .F.

    Friend Sub ActionOn_StaffGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oStaff
            If dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(31) Then
                .StaffGrid.gOptions.Enabled = False
            Else
                .StaffGrid.gOptions.Enabled = permitted("Staff", "UPDATE")
            End If
        End With 'oStaff

    End Sub 'ActionOnStaffGrid_CurrentCellChanged

    Friend Sub ActionOn_StaffGrid_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            If Not dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(31) Then
                DataChanged = True
                .btnCancel.Enabled = True
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).BeginEdit()
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(31) = 1
                dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex).EndEdit()
                daStaff.Update(dsStaff.Tables("Staff"))
            End If
        End With 'oStaff

    End Sub 'ActionOn_gOptions_Click

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oStaff
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oStaff

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionMakeFullName(ByVal sender As Object, ByVal e As System.EventArgs)

        With oStaff
            dsStaff.Tables("Staff").Rows(.StaffGrid.DataGrid.CurrentRowIndex)(0) = _
                .Text3.Text.Trim & ", " & .Text1.Text.Trim & " " & .Text2.Text.Trim
        End With 'oStaff

    End Sub 'ActionMakeFullName

    Friend Sub ActionOn_Text2_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            TextToCheck = .Text2.Text
            ControlBeingChecked = .Text2
            .btnSpellChkr.Enabled = True
        End With 'oStaff

    End Sub 'ActionOnText2_GotFocus

    Friend Sub ActionOn_Text3_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            TextToCheck = .Text3.Text
            ControlBeingChecked = .Text3
            .btnSpellChkr.Enabled = True
        End With 'oStaff

    End Sub 'ActionOnText3_GotFocus

    Friend Sub ActionOn_Text4_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oStaff
            TextToCheck = .Text4.Text
            ControlBeingChecked = .Text4
            .btnSpellChkr.Enabled = True
        End With 'oStaff

    End Sub 'ActionOnText4_GotFocus

    Friend Sub ActionOn_Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oStaff
            TextToCheck = .Text5.Text
            ControlBeingChecked = .Text5
            .btnSpellChkr.Enabled = True
        End With 'oStaff

    End Sub 'ActionOnText5_GotFocus

End Class
