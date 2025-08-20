Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection

Public Class cusBehaviorFindCli

    'Friend WithEvents FindCliForm As PPSmain.FindCli2
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oFindCli As cntFindCli
    Private query As String
    Private cn As OdbcConnection
    Private origHeight As Integer
    Private origWidth As Integer
    Private MouseIsDown As Integer = 0
    Private daCli As New OdbcDataAdapter
    Private dsCli As DataSet = New DataSet
    Private rowCli As DataRow
    Private daObj As New OdbcDataAdapter
    Private dsObj As DataSet = New DataSet
    Private rowObj As DataRow
    'Private daCliInfo As New OdbcDataAdapter
    'Private dsCliInfo As New DataSet
    Private Firstpass As Integer
    Private Limiter As String
    Private bailedpps As Boolean
    Private TermCliKey As Integer
    Private Shared TermDate As Date

    Public Sub New()
        MyBase.New()
        'ActionOnLoad()
    End Sub

    Friend Sub ActionOnLoad(ByRef oCtrl As cntFindCli, ByRef oForm As PPSDotNet.Form1) '(ByRef MainForm As Form)

        'Define Local Varibles
        '---------------------
        Dim cap1 As String = ""
        Dim cap2 As String = ""
        Dim lablel1cap1 As String = ""
        Dim lablel1cap2 As String = ""
        Dim lablel1cap3 As String = ""
        Dim lablel1cap4 As String = ""

        Limiter = ""
        ContainerOpen = True
        oFindCli = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        With oFindCli 'FindCliForm
            .Visible = False
            .btnApply.Visible = False
            .btnApply.Enabled = False
            .btnOK.Text = "Open"
            .btnOK.Enabled = True
            .btnOK.Visible = True
            .btnSpellChkr.Visible = False
            .btnSpellChkr.Enabled = False

            'Set up GSel buttons
            '-------------------
            .GSel1.HasInsert = True
            .GSel1.HasEdit = True
            .GSel1.HasDelete = True
            .GSel1.HasOk = True
            .GSel1.HasCancel = True
            .GSel1.HasCustom = True
            .GSel1.HasOptions = True

            If clilimit > 0 Then
                Limiter = "top " + clilimit.ToString.Trim + " "
            Else
                Limiter = ""
            End If

            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gDelete.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gCustom.Text = "Undelete"
            .Visible = False
            origHeight = .ClientSize.Height
            origWidth = .ClientSize.Width
            .Height = oMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = oMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0

            'ResizeMe2(oFindCli)
            getconn()
            LoadClients()

            .GSel1.DataGrid.DataSource = dsCli
            .GSel1.DataGrid.DataMember = "Clients"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Clients"

            Dim iscurrentCol As New ClickableBooleanColumn
            iscurrentCol.MappingName = "is_current"
            iscurrentCol.HeaderText = ""
            iscurrentCol.Width = 30
            iscurrentCol.AllowNull = False
            ts1.GridColumnStyles.Add(iscurrentCol)

            Dim myDataCol As New DataGridTextBoxColumn
            myDataCol.HeaderText = "Clients"
            myDataCol.MappingName = "clifull"
            myDataCol.Width = (.GSel1.DataGrid.Width * 0.9) - 30
            ts1.GridColumnStyles.Add(myDataCol)
            Dim myDataCol3 As New DataGridTextBoxColumn
            ts1.GridColumnStyles.Add(myDataCol3)
            .GSel1.DataGrid.TableStyles.Add(ts1)

            .GSel1.DataGrid.CaptionVisible = False

            FormatGsel("Clients", .GSel1)

            .CheckBox1.Text = "Include discharged " & ReferToCliS.ToLower.Trim & "?"
            'this.check1.caption = "Include discharged " + lower(refertoclis) + "?"
            .Label2.Visible = False
            .btnApply.Visible = False
            lablel1cap1 = "When "
            lablel1cap2 = """"
            lablel1cap3 = "Include discharged " & ReferToCliS.ToLower.Trim
            lablel1cap4 = "?"" is checked, discharged people will be marked with a red X."
            .Label1.Text = lablel1cap1 & lablel1cap2 & lablel1cap3 & lablel1cap4
            If .GSel1.DataGrid.CurrentRowIndex > -1 Then
                If .CheckBox1.Checked Then
                    If Not dsCli.Tables("Clients").Rows(.GSel1.DataGrid.CurrentRowIndex)(4) Then '.dataray[.list.listindex,3]
                        .Label2.Visible = True
                        cap1 = "This " & ReferToCli.ToLower.Trim & " was discharged on "
                        cap2 = dsCli.Tables("Clients").Rows(.GSel1.DataGrid.CurrentRowIndex)(5).ToString
                        .Label2.Text = cap1 + cap2
                    Else
                        .Label2.Visible = False
                    End If
                End If
            End If
            If dsCli.Tables("Clients").Rows.Count > 0 Then
                .GSel1.DataGrid.CurrentRowIndex = 0
                .btnApply.Enabled = True
                .btnApply.Visible = True
            Else
                .btnApply.Enabled = False
                .btnApply.Visible = False
            End If


        End With 'oFindCli


    End Sub 'ActionOnLoad
    Private Sub PerformLogicBindings()
        With oFindCli
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .GSel1.DataGrid.Navigate, AddressOf ActionOnDataGrid1_Navigate
            AddHandler .GSel1.DataGrid.DoubleClick, AddressOf ActionOnDataGrid1_DoubleClick
            AddHandler .CheckBox1.CheckStateChanged, AddressOf ActionOnCheckBox1_CheckedChanged
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionDataGrid1_CurrentCellChanged
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOngOptions_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOngInsert_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOngDelete_Click
            AddHandler .GSel1.gCustom.Click, AddressOf ActionOngCustom_Click
        End With

    End Sub
    Private Sub FormatGsel(ByRef cTable As String, ByRef GC As GSel)
        'Define Local Variables
        '----------------------
        Dim ButtonCount As Integer = 0
        Dim ratio As Double = 0.0

        With GC
            'Determine the number of Buttons the Gsel has
            '--------------------------------------------
            If .HasInsert Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasEdit Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasDelete Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasOptions Then
                ButtonCount = ButtonCount + 1
            End If
            If .HasCustom Then
                ButtonCount = ButtonCount + 1
            End If

            'Define the size of the various Gsel controls
            '--------------------------------------------
            .DataGrid.Width = GC.Width - 4 '1
            .DataGrid.Height = GC.Height - (.gInsert.Height + 5)
            .gInsert.Top = .DataGrid.Top + .DataGrid.Height
            .gEdit.Top = .DataGrid.Top + .DataGrid.Height
            .gDelete.Top = .DataGrid.Top + .DataGrid.Height
            .gOptions.Top = .DataGrid.Top + .DataGrid.Height
            .gCustom.Top = .DataGrid.Top + .DataGrid.Height
            .gOK.Top = .DataGrid.Top + .DataGrid.Height
            .gCancel.Top = .DataGrid.Top + .DataGrid.Height
            ratio = (100 / ButtonCount) * 0.01
            If .HasInsert Then
                .gInsert.Width = .DataGrid.Width * ratio
                .gInsert.Left = .DataGrid.Left
                If .HasEdit Then
                    .gEdit.Width = .DataGrid.Width * ratio
                    .gEdit.Left = .gInsert.Left + .gInsert.Width
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gEdit.Left + .gEdit.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gEdit.Left + .gEdit.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gEdit.Left + .gEdit.Width
                            End If
                        End If
                    End If
                Else
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gInsert.Left + .gInsert.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gInsert.Left + .gInsert.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gInsert.Left + .gInsert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If .HasEdit Then
                    .gEdit.Width = .DataGrid.Width * ratio
                    .gEdit.Left = .DataGrid.Left
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .gEdit.Left + .gEdit.Width
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gEdit.Left + .gEdit.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gEdit.Left + .gEdit.Width
                            End If
                        End If
                    End If
                Else
                    If .HasDelete Then
                        .gDelete.Width = .DataGrid.Width * ratio
                        .gDelete.Left = .DataGrid.Left
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .gDelete.Left + .gDelete.Width
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gDelete.Left + .gDelete.Width
                            End If
                        End If
                    Else
                        If .HasOptions Then
                            .gOptions.Width = .DataGrid.Width * ratio
                            .gOptions.Left = .DataGrid.Left
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .gOptions.Left + .gOptions.Width
                            End If
                        Else
                            If .HasCustom Then
                                .gCustom.Width = .DataGrid.Width * ratio
                                .gCustom.Left = .DataGrid.Left
                            End If
                        End If
                    End If
                End If
            End If
            .gOK.Width = .DataGrid.Width * 0.5
            .gCancel.Width = .gOK.Width
            .gOK.Left = .DataGrid.Left
            .gCancel.Left = .gOK.Left + .gOK.Width
            .gInsert.Visible = .HasInsert
            .gEdit.Visible = .HasEdit
            .gDelete.Visible = .HasDelete
            .gOptions.Visible = .HasOptions
            .gCustom.Visible = .HasCustom
            .gOK.Visible = False
            .gCancel.Visible = False
            .gInsert.Enabled = permitted(cTable, "Insert")
            .gEdit.Enabled = permitted(cTable, "Update")
            .gDelete.Enabled = permitted(cTable, "Delete")
            .gOptions.Enabled = permitted(cTable, "INSERT")
            .gCustom.Enabled = permitted(cTable, "UPDATE") And Not dsCli.Tables("Clients").Rows(.DataGrid.CurrentRowIndex)(4)
        End With
    End Sub

    Public Sub LoadClients()
        If userallrig And listoldcli Then
            query = "select " + Limiter + "rtrim(lname)+', '+rtrim(rtrim(fname)+' '+mname) as clifull,rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,PICTURE, PICTUREEXT,is_current,deldate,clients.clientno,lname as clilast,fname as clifirst,mname as climiddle, client_key, admitted from clients order by clifull"
            '.bcustom.visible=.t.
        ElseIf listoldcli Then
            query = "select " + Limiter + "rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull,rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,PICTURE, PICTUREEXT,is_current,deldate,clients.clientno,lname as clilast,fname as clifirst,mname as climiddle,clients.client_key, admitted  from clients,grants where grants.staff_key="
            query = query + LTrim(Str(userstafky)) + " and grants.client_key=clients.client_key" + " order by clifull"
            '.bcustom.visible=.t.
        ElseIf userallrig Then
            query = "select " + Limiter + "rtrim(lname)+', '+rtrim(rtrim(fname)+' '+mname) as clifull,rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,PICTURE, PICTUREEXT,is_current,deldate,clients.clientno,lname as clilast,fname as clifirst,mname as climiddle,client_key, admitted  from clients where clients.is_current=1"
            query = query + " order by clifull"
            '.bcustom.visible=.f.
        ElseIf oFindCli.CheckBox1.Checked Then
            query = "select " + Limiter + "rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull,rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,PICTURE, PICTUREEXT,is_current,deldate,clients.clientno,lname as clilast,fname as clifirst,mname as climiddle,clients.client_key, admitted  from clients,grants where grants.staff_key="
            query = query + LTrim(Str(userstafky)) + " and grants.client_key=clients.client_key" + " and clients.is_current=0 order by clifull"
            '.bcustom.visible=.t.
        Else
            query = "select " + Limiter + "rtrim(lname)+', '+rtrim(fname)+' '+mname as clifull,rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,PICTURE, PICTUREEXT,is_current,deldate,clients.clientno,lname as clilast,fname as clifirst,mname as climiddle,clients.client_key, admitted  from clients,grants where grants.staff_key="
            query = query + LTrim(Str(userstafky)) + " and grants.client_key=clients.client_key" + " and clients.is_current=1 order by clifull"
            '.bcustom.visible=.f.
        End If
        'query = "SELECT RTRIM(LNAME)+', '+rtrim(fname)+rtrim(' '+MNAME) AS CLIFULL, fname as CLIFNAME, CLIENT_KEY, PICTURE, PICTUREEXT, IS_CURRENT, DELDATE, SEX FROM CLIENTS"
        Firstpass = 1
        Try
            oCmd.CommandText = query
            daCli.SelectCommand = oCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daCli)
            daCli.Fill(dsCli, "Clients")
            Try
                daCli.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Create Insert Command - Clients")
            End Try
            Try
                daCli.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Create Update Command - Clients")
            End Try
            Try
                daCli.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Create Delete Command - Clients")
            End Try
            daCli.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access Clients table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Clients")
        End Try

        Dim ms As New MemoryStream

        ms.Write(dsCli.Tables("Clients").Rows(0)(2), 0, dsCli.Tables("Clients").Rows(0)(2).Length)
        Dim imager As New Bitmap(ms)
        ms.Close()
        Firstpass = 0
        Dim ImageAspect As Double
        Dim BoxAspect As Double
        ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
        BoxAspect = (oFindCli.PictureBox1.Height / oFindCli.PictureBox1.Width)
        If ImageAspect > BoxAspect Then
            oFindCli.PictureBox1.Width = oFindCli.PictureBox1.Width * BoxAspect / ImageAspect
        Else
            oFindCli.PictureBox1.Height = oFindCli.PictureBox1.Height * ImageAspect / BoxAspect
        End If
        oFindCli.PictureBox1.Image = imager

    End Sub 'LoadClients()
    Friend Sub ActionOnDataGrid1_Navigate _
           (ByVal sender As System.Object, _
            ByVal ne As System.Windows.Forms.NavigateEventArgs)

        With dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)
            Dim ms As New MemoryStream
            ms.Write(rowCli("PICTURE"), 0, rowCli("PICTURE").Length)
            Dim imager As New Bitmap(ms)
            ms.Close()
            Dim ImageAspect As Double
            Dim BoxAspect As Double
            ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
            BoxAspect = (oFindCli.PictureBox1.Height / oFindCli.PictureBox1.Width)
            If ImageAspect > BoxAspect Then
                oFindCli.PictureBox1.Width = oFindCli.PictureBox1.Width * BoxAspect / ImageAspect
            Else
                oFindCli.PictureBox1.Height = oFindCli.PictureBox1.Height * ImageAspect / BoxAspect
            End If
            oFindCli.PictureBox1.Image = imager
        End With
        oFindCli.GSel1.gCustom.Enabled = permitted("Clients", "UPDATE") And Not dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(4)

    End Sub 'ActionOnDataGrid1_Navigate
    Friend Sub ActionOnDataGrid1_DoubleClick _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        openclikey = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(10)
        openclifname = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(0)
        openlast = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(7)
        openfirst = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(8)
        openmiddle = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(9)
        admit = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(11)
        dsCli.Clear()
        dsCli.Dispose()
        dsCli = Nothing
        daCli.Dispose()
        daCli = Nothing
        '        Me.Close()
        ActionOnOkClick(sender, e)
    End Sub 'ActionOnDataGrid1_DoubleClick
    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ContainerOpen = False
        'should determine if cliWind exists and if so re-display otherwise show main background
        oFindCli.Visible = False
        PPSmain.PPSDotNet.Form1.ShowMainBackground(True)

    End Sub
    Friend Sub ActionOnOkClick (ByVal sender As System.Object, ByVal e As System.EventArgs)

        openclikey = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(10)
        openclifname = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(0)
        openlast = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(7)
        openfirst = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(8)
        openmiddle = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(9)
        admit = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(11)
        Dim query As String
        query = "select objno,progtitle,priority,status,obj_key from objectiv where client_key=" + openclikey.ToString.Trim + " and is_current=1 order by objectiv.objno"
        oCmd.CommandText = query
        daObj.SelectCommand = oCmd
        daObj.Fill(dsObj, "objectiv")
        If dsObj.Tables(0).Rows.Count > 0 Then
            ReDim AllObj(dsObj.Tables(0).Rows.Count - 1)
            Dim z As Integer = 0
            Dim TableRow As DataRow
            Dim mystatus As String
            For Each TableRow In dsObj.Tables(0).Rows
                If Not TableRow("priority") Then
                    If TableRow("status").trim = "Disapproved" _
                    Or TableRow("status").trim = "Discontinued" _
                    Or TableRow("status").trim = "Proposed" Then
                        mystatus = " (" + TableRow("status").trim + ")"
                    ElseIf TableRow("status").trim = "Approved (start later)" Then
                        mystatus = " (start later)"
                    Else
                        mystatus = " (Hold)"
                    End If
                Else
                    mystatus = ""
                End If
                AllObj(z).ObjNo_Title = TableRow("objno").trim + " " + TableRow("progtitle").trim + mystatus
                AllObj(z).ObjKey = TableRow("obj_key")
                AllObj(z).ObjNo = TableRow("objno")
                AllObj(z).ProgTitle = TableRow("progtitle")
                z = z + 1
            Next
        End If
        ContainerOpen = False
        oFindCli.Visible = False
        oMainForm.ClientOpened()

        'since we are now using a container and not a 
        'seperate form, we no longer need to do this 
        'housekeeping.
        '--------------------------------------------
        'dsCli.Clear()
        'dsCli.Dispose()
        'dsCli = Nothing
        'daCli.Dispose()
        'daCli = Nothing
        'dsObj.Clear()
        'dsObj.Dispose()
        'dsObj = Nothing
        'daObj.Dispose()
        'daObj = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOnCheckBox1_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        listoldcli = oFindCli.CheckBox1.CheckState
        oFindCli.BindingContext(dsCli.Tables("Clients")).EndCurrentEdit()
        dsCli.Clear()
        LoadClients()

    End Sub 'ActionOnCheckBox1_CheckedChanged
    Friend Sub ActionDataGrid1_CurrentCellChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs) ', _
        'ByVal oFindCli As FindCli2)

        Dim cap1 As String = ""
        Dim cap2 As String = ""
        If oFindCli.GSel1.DataGrid.CurrentRowIndex >= 0 Then
            Dim CurrentRowDex As Integer = oFindCli.GSel1.DataGrid.CurrentRowIndex
            'With dsCli.Tables("Clients").Rows(oFindCli.DataGrid1.CurrentRowIndex)
            With dsCli.Tables("Clients").Rows(CurrentRowDex)
                '0. rtrim(lname)+', '+rtrim(rtrim(fname)+' '+mname) as clifull,
                '1. rtrim(fname)+' '+rtrim(mname)+' '+rtrim(lname) as clifirstfull,
                '2. PICTURE, 
                '3. PICTUREEXT,
                '4. is_current,
                '5. deldate,
                '6. clients.clientno,
                '7. lname as clilast,
                '8. fname as clifirst,
                '9. mname as climiddle,
                '10. client_key 
                Dim ms As New MemoryStream
                'ms.Write(rowCli("PICTURE"), 0, rowCli("PICTURE").Length)
                ms.Write(dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(2), 0, dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(2).Length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (oFindCli.PictureBox1.Height / oFindCli.PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    oFindCli.PictureBox1.Width = oFindCli.PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    oFindCli.PictureBox1.Height = oFindCli.PictureBox1.Height * ImageAspect / BoxAspect
                End If
                oFindCli.PictureBox1.Image = imager
            End With
            If oFindCli.CheckBox1.Checked Then
                If Not dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(4) Then '.dataray[.list.listindex,3]
                    oFindCli.Label2.Visible = True
                    cap1 = "This " & ReferToCli.ToLower.Trim & " was discharged on "
                    cap2 = dsCli.Tables("Clients").Rows(oFindCli.GSel1.DataGrid.CurrentRowIndex)(5).ToString
                    oFindCli.Label2.Text = cap1 + cap2
                Else
                    oFindCli.Label2.Visible = False
                End If
            End If
        End If

    End Sub 'ActionDataGrid1_CurrentCellChanged
    Friend Sub ActionOngOptions_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)


        Dim rightsok As String
        rightsok = ""
        If Not permitted("CLIENTS ", "INSERT") Then
            rightsok = rightsok + " CLIENTS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("CLIENTS ", "UPDATE") Then
            rightsok = rightsok + " CLIENTS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("CLIENTS ", "SELECT") Then
            rightsok = rightsok + " CLIENTS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("OBJECTIV ", "INSERT") Then
            rightsok = rightsok + " OBJECTIV - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("OBJECTIV ", "UPDATE") Then
            rightsok = rightsok + " OBJECTIV - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("OBJECTIV ", "SELECT") Then
            rightsok = rightsok + " OBJECTIV - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI", "INSERT") Then
            rightsok = rightsok + "AI - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI", "UPDATE") Then
            rightsok = rightsok + "AI - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI", "SELECT") Then
            rightsok = rightsok + "AI - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("GOALS", "INSERT") Then
            rightsok = rightsok + "GOALS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("GOALS", "UPDATE") Then
            rightsok = rightsok + "GOALS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("GOALS", "SELECT") Then
            rightsok = rightsok + "GOALS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI_INJUR", "INSERT") Then
            rightsok = rightsok + "AI_INJUR - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI_INJUR", "UPDATE") Then
            rightsok = rightsok + "AI_INJUR - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("AI_INJUR", "SELECT") Then
            rightsok = rightsok + "AI_INJUR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS_DONE", "INSERT") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS_DONE", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS_DONE", "SELECT") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "INSERT") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "SELECT") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "INSERT") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "SELECT") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS", "INSERT") Then
            rightsok = rightsok + "ASSESSMENTS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENTS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS", "SELECT") Then
            rightsok = rightsok + "ASSESSMENTS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESS_SECTION", "INSERT") Then
            rightsok = rightsok + "ASSESS_SECTION - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESS_SECTION", "UPDATE") Then
            rightsok = rightsok + "ASSESS_SECTION - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESS_SECTION", "SELECT") Then
            rightsok = rightsok + "ASSESS_SECTION - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSQUES", "INSERT") Then
            rightsok = rightsok + "ASSESSQUES - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSQUES", "UPDATE") Then
            rightsok = rightsok + "ASSESSQUES - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSQUES", "SELECT") Then
            rightsok = rightsok + "ASSESSQUES - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SERVOBJ", "INSERT") Then
            rightsok = rightsok + "SERVOBJ - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SERVOBJ", "UPDATE") Then
            rightsok = rightsok + "SERVOBJ - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("SERVOBJ", "SELECT") Then
            rightsok = rightsok + "SERVOBJ - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASPOSANSWR", "INSERT") Then
            rightsok = rightsok + "ASPOSANSWR - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASPOSANSWR", "UPDATE") Then
            rightsok = rightsok + "ASPOSANSWR - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASPOSANSWR", "SELECT") Then
            rightsok = rightsok + "ASPOSANSWR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSISDEV", "INSERT") Then
            rightsok = rightsok + "ASSISDEV - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSISDEV", "UPDATE") Then
            rightsok = rightsok + "ASSISDEV - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSISDEV", "SELECT") Then
            rightsok = rightsok + "ASSISDEV - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("HYPOTHES", "INSERT") Then
            rightsok = rightsok + "HYPOTHES - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("HYPOTHES", "UPDATE") Then
            rightsok = rightsok + "HYPOTHES - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("HYPOTHES", "SELECT") Then
            rightsok = rightsok + "HYPOTHES - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BTARGETS", "INSERT") Then
            rightsok = rightsok + "BTARGETS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BTARGETS", "UPDATE") Then
            rightsok = rightsok + "BTARGETS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BTARGETS", "SELECT") Then
            rightsok = rightsok + "BTARGETS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENTPLAN", "INSERT") Then
            rightsok = rightsok + "BPREVENTPLAN - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENTPLAN", "UPDATE") Then
            rightsok = rightsok + "BPREVENTPLAN - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENTPLAN", "SELECT") Then
            rightsok = rightsok + "BPREVENTPLAN - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BREPLACEPLAN", "INSERT") Then
            rightsok = rightsok + "BREPLACEPLAN - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BREPLACEPLAN", "UPDATE") Then
            rightsok = rightsok + "BREPLACEPLAN - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BREPLACEPLAN", "SELECT") Then
            rightsok = rightsok + "BREPLACEPLAN - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BRESPONSEPLAN", "INSERT") Then
            rightsok = rightsok + "BRESPONSEPLAN - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BRESPONSEPLAN", "UPDATE") Then
            rightsok = rightsok + "BRESPONSEPLAN - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BRESPONSEPLAN", "SELECT") Then
            rightsok = rightsok + "BRESPONSEPLAN - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BWATCH", "INSERT") Then
            rightsok = rightsok + "BWATCH - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BWATCH", "UPDATE") Then
            rightsok = rightsok + "BWATCH - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BWATCH", "SELECT") Then
            rightsok = rightsok + "BWATCH - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHAVIOR", "INSERT") Then
            rightsok = rightsok + "BEHAVIOR - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHAVIOR", "UPDATE") Then
            rightsok = rightsok + "BEHAVIOR - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHAVIOR", "SELECT") Then
            rightsok = rightsok + "BEHAVIOR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHINTER", "INSERT") Then
            rightsok = rightsok + "BEHINTER - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHINTER", "UPDATE") Then
            rightsok = rightsok + "BEHINTER - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHINTER", "SELECT") Then
            rightsok = rightsok + "BEHINTER - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHFACTR", "INSERT") Then
            rightsok = rightsok + "BEHFACTR - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHFACTR", "UPDATE") Then
            rightsok = rightsok + "BEHFACTR - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BEHFACTR", "SELECT") Then
            rightsok = rightsok + "BEHFACTR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENT", "INSERT") Then
            rightsok = rightsok + "BPREVENT - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENT", "UPDATE") Then
            rightsok = rightsok + "BPREVENT - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("BPREVENT", "SELECT") Then
            rightsok = rightsok + "BPREVENT - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("CONTACTS", "INSERT") Then
            rightsok = rightsok + "CONTACTS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("CONTACTS", "UPDATE") Then
            rightsok = rightsok + "CONTACTS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("CONTACTS", "SELECT") Then
            rightsok = rightsok + "CONTACTS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("DOCUMENTHISTORY", "INSERT") Then
            rightsok = rightsok + "DOCUMENTHISTORY - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("DOCUMENTHISTORY", "UPDATE") Then
            rightsok = rightsok + "DOCUMENTHISTORY - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("DOCUMENTHISTORY", "SELECT") Then
            rightsok = rightsok + "DOCUMENTHISTORY - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("DSM4DIAG", "INSERT") Then
            rightsok = rightsok + "DSM4DIAG - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("DSM4DIAG", "UPDATE") Then
            rightsok = rightsok + "DSM4DIAG - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("DSM4DIAG", "SELECT") Then
            rightsok = rightsok + "DSM4DIAG - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ENROLL", "INSERT") Then
            rightsok = rightsok + "ENROLL - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ENROLL", "UPDATE") Then
            rightsok = rightsok + "ENROLL - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ENROLL", "SELECT") Then
            rightsok = rightsok + "ENROLL - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("EVENTLOG", "INSERT") Then
            rightsok = rightsok + "EVENTLOG - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("EVENTLOG", "UPDATE") Then
            rightsok = rightsok + "EVENTLOG - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("EVENTLOG", "SELECT") Then
            rightsok = rightsok + "EVENTLOG - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("MEDS", "INSERT") Then
            rightsok = rightsok + "MEDS - INSERT+ Chr(13) + Chr(10)"
        End If
        If Not permitted("MEDS", "UPDATE") Then
            rightsok = rightsok + "MEDS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("MEDS", "SELECT") Then
            rightsok = rightsok + "MEDS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("NEEDS", "INSERT") Then
            rightsok = rightsok + "NEEDS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("NEEDS", "UPDATE") Then
            rightsok = rightsok + "NEEDS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("NEEDS", "SELECT") Then
            rightsok = rightsok + "NEEDS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLACEMENT", "INSERT") Then
            rightsok = rightsok + "PLACEMENT - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLACEMENT", "UPDATE") Then
            rightsok = rightsok + "PLACEMENT - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLACEMENT", "SELECT") Then
            rightsok = rightsok + "PLACEMENT - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLANS", "INSERT") Then
            rightsok = rightsok + "PLANS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLANS", "UPDATE") Then
            rightsok = rightsok + "PLANS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("PLANS", "SELECT") Then
            rightsok = rightsok + "PLANS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PROGNOTE", "INSERT") Then
            rightsok = rightsok + "PROGNOTE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("PROGNOTE", "UPDATE") Then
            rightsok = rightsok + "PROGNOTE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("PROGNOTE", "SELECT") Then
            rightsok = rightsok + "PROGNOTE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("RECOMMENDATIONS", "INSERT") Then
            rightsok = rightsok + "RECOMMENDATIONS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("RECOMMENDATIONS", "UPDATE") Then
            rightsok = rightsok + "RECOMMENDATIONS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("RECOMMENDATIONS", "SELECT") Then
            rightsok = rightsok + "RECOMMENDATIONS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("REVIEWS", "INSERT") Then
            rightsok = rightsok + "REVIEWS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("REVIEWS", "UPDATE") Then
            rightsok = rightsok + "REVIEWS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("REVIEWS", "SELECT") Then
            rightsok = rightsok + "REVIEWS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SCHEDULE", "INSERT") Then
            rightsok = rightsok + "SCHEDULE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SCHEDULE", "UPDATE") Then
            rightsok = rightsok + "SCHEDULE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("SCHEDULE", "SELECT") Then
            rightsok = rightsok + "SCHEDULE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SESSIONS", "INSERT") Then
            rightsok = rightsok + "SESSIONS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SESSIONS", "UPDATE") Then
            rightsok = rightsok + "SESSIONS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("SESSIONS", "SELECT") Then
            rightsok = rightsok + "SESSIONS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SIGNEDDOCS", "INSERT") Then
            rightsok = rightsok + "SIGNEDDOCS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SIGNEDDOCS", "UPDATE") Then
            rightsok = rightsok + "SIGNEDDOCS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("SIGNEDDOCS", "SELECT") Then
            rightsok = rightsok + "SIGNEDDOCS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STAYS", "INSERT") Then
            rightsok = rightsok + "STAYS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STAYS", "UPDATE") Then
            rightsok = rightsok + "STAYS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("STAYS", "SELECT") Then
            rightsok = rightsok + "STAYS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STRENGTHS", "INSERT") Then
            rightsok = rightsok + "STRENGTHS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STRENGTHS", "UPDATE") Then
            rightsok = rightsok + "STRENGTHS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("STRENGTHS", "SELECT") Then
            rightsok = rightsok + "STRENGTHS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("TEAMMEMB", "INSERT") Then
            rightsok = rightsok + "TEAMMEMB - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("TEAMMEMB", "UPDATE") Then
            rightsok = rightsok + "TEAMMEMB - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("TEAMMEMB", "SELECT") Then
            rightsok = rightsok + "TEAMMEMB - SELECT" + Chr(13) + Chr(10)
        End If
        bailedpps = False
        If "" = rightsok Then
            bailedpps = False
            'do form imp_exp
            Dim ImpExpForm As New PPSmain.ImpExp
            ImpExpForm.ShowDialog()
            If bailedpps Then
                dsCli.Clear()
                dsCli.Dispose()
                dsCli = Nothing
                daCli.Dispose()
                daCli = Nothing
                'oFindCli.Close()
            Else
                dsCli.Clear()
                LoadClients()
            End If
            If Not oFindCli.btnApply.Visible Then
                oFindCli.btnApply.Visible = True
                oFindCli.btnApply.Enabled = True
                oFindCli.btnOK.Visible = True
                oFindCli.btnOK.Enabled = True
            End If
            If dsCli.Tables("Clients").Rows.Count > 0 Then
                If oFindCli.GSel1.gDelete.Visible Then
                    oFindCli.GSel1.gDelete.Enabled = oFindCli.GSel1.gDelete.Enabled = permitted("Clients", "DELETE")
                End If
                '.showcurpic()
                '.gsel1.list.interactivechange()
            End If
        Else
            MsgBox("You do not have sufficient rights to perform this function" + Chr(13) + Chr(10) + "Please make sure you have the following rights which are necessary to perform this function:" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + rightsok, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End If


    End Sub 'gOptions_Click
    Friend Sub ActionOngDelete_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        ' 0. clifull                                                 
        ' 1. clifirstfull                                           
        ' 2. PICTURE                                                                                                                                                                                                                                                          
        ' 3. PICTUREEXT 
        ' 4. is_current 
        ' 5. deldate                 
        ' 6. clientno     
        ' 7. clilast          
        ' 8. clifirst         
        ' 9. climiddle            
        '10. client_key
        '11. admitted

        With oFindCli
            'if is_current is true then update is_current to false save the dataset and reload clients
            If dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(4) Then
                TermDate = #1/1/1900#
                TermCliKey = dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(10)
                'Dim DelCliDateForm As New PPSmain.DelCliDate
                'DelCliDateForm.ShowDialog()
                If TermDate > #1/1/1900# Then
                    Me.dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex)).BeginEdit()
                    dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(5) = TermDate
                    dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(4) = False
                    dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex)).EndEdit()
                    daCli.Update(dsCli.Tables(0))
                    dsCli.Clear()
                    LoadClients()
                Else
                    .BindingContext(Me.dsCli.Tables(0)).CancelCurrentEdit()
                    Me.dsCli.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex)).RejectChanges()
                End If
            Else
                'if is_current is false then show message that this action will perminately delete the client
                '   and on OK of message box delete client and reload clients
                MsgBox("Permenately deleteing clients is not yet implemented")
            End If

        End With 'oFindCli

        '        local(goforit, holdex)
        '        holdlock = thisform.lockscreen
        'thisform.lockscreen=.t.
        'thisform.canceldelete=.f.
        '        wasdefercount = thisform.deferredupdatecount
        '        With thisform.gsel1
        '  if .dataray[max(1,.list.listindex),3]
        '    do form delclidate
        '                    If bailedpps Then
        '                        thisform.release()
        '                    End If
        '                    If not wasdefercount = thisform.deferredupdatecount Then
        '                        .archiveflagfieldname = "is_current"
        '                        dodefault()
        '      if thisform.check1.value=.t.
        '                            .list.picture(.list.listitemid) = "redx2.bmp"
        '        .bcustom.enabled=.t.
        '                        End If
        '                    Else
        '                        nodefault()
        '                    End If
        '  else
        '    goforit=timedmessage("This will permanently delete the entire record for "+.dataray[.list.listindex,2]+".  Are you sure?",308)
        '                    If goforit = 6 Then
        '                        .archiveflagfieldname = ""
        '                        dodefault()
        '                        holdex = .list.listindex
        '                        For z = 1 To .rowcount
        '                            .list.listindex = z
        '        if .dataray[z,3]=.f.
        '                                .list.picture(.list.listitemid) = "redx2.bmp"
        '                            Else
        '                                .list.picture(.list.listitemid) = "whitex2.bmp"
        '                            End If
        '                        Next
        '                        .list.listindex = holdex
        '                    Else
        '      thisform.canceldelete=.t.
        '                    End If
        '  endif
        '  *thisform.lockscreen=holdlock
        '            If not thisform.canceldelete Then
        '    *thisform.Command1.visible=.t.
        '    *thisform.FormApply.visible=.t.
        '                If .rowcount > 0 Then
        '      .bcustom.visible=.t.
        '      .bcustom.enabled=.t.
        '                Else
        '      .bcustom.visible=.f.
        '      .bcustom.enabled=.f.
        '                End If
        '    if .dataray[.list.listindex,3] .or. .rowcount=0
        '      if thisform.check1.value=.t. .or. thisform.label2.visible=.t. 
        '        thisform.label2.visible=.f.
        '                    End If
        '                Else
        '      .bcustom.enabled=.t.
        '      if thisform.check1.value=.t.
        '        if not  .dataray[.list.listindex,3]
        '          thisform.label2.visible=.t.
        '                            cap1 = "This " + lower(refertocli) + " was discharged on "
        '          cap2=.dataray[.list.listindex,4]
        '                            thisform.label2.caption = cap1 + cap2
        '                        Else
        '          thisform.label2.visible=.f.
        '                        End If
        '                    End If
        '                End If
        '            Else
        '                nodefault()
        '            End If
        '            .list.interactivechange()
        '            endwith()
        '            thisform.lockscreen = holdlock
        '            thisform.showcurpic()

    End Sub 'ActionOngDelete_Click

    Friend Sub ActionOngCustom_Click _
            (ByVal sender As System.Object, _
            ByVal e As System.EventArgs)

        '      local(alray, holdex)
        '      With thisform.gsel1
        '          holdex = .list.listindex
        '.dataray[.list.listindex,3]=.t.
        '          .archiveflagfieldname = "is_current"
        '          alray = alen(.dataray, 2)
        '.dataray[.list.listindex,4]="1/1/1900"
        'tranmodi="UPDATE "+upper(trim(.tablename))+" SET "+.archiveflagfieldname+"=1 WHERE "+upper(trim(.fielname[alray]))+"="+str(.dataray[holdex,alray],10,0)
        '          thisform.deferredupdatecount = thisform.deferredupdatecount + 1
        'dimension thisform.deferredupdates[thisform.deferredupdatecount]
        'thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
        '          For j = 1 To .rowcount
        '              .list.listindex = j
        '  if .dataray[j,3]=.f.
        '                  .list.picture(.list.listitemid) = "redx2.bmp"
        '              Else
        '                  .list.picture(.list.listitemid) = "whitex2.bmp"
        '              End If
        '          Next
        '          .list.listindex = holdex
        '          If .bdelete.visible Then
        '  .bcustom.visible=.t.
        '  if .dataray[.list.listindex,3]
        '    .bcustom.enabled=.f.
        '              Else
        '    .bcustom.enabled=.t.
        '              End If
        '          Else
        '  .bcustom.visible=.f.
        '          End If
        'if .dataray[.list.listindex,3]
        '  .bcustom.enabled=.f.
        '  if thisform.check1.value=.t. .or. thisform.label2.visible=.t.
        '    thisform.label2.visible=.f.
        '              End If
        '          Else
        '  .bcustom.enabled=.t.
        '  if thisform.check1.value=.t.
        '    if not  .dataray[.list.listindex,3]
        '      thisform.label2.visible=.t.
        '                      cap1 = "This " + lower(refertocli) + " was discharged on "
        '      cap2=.dataray[.list.listindex,4]
        '                      thisform.label2.caption = cap1 + cap2
        '                  Else
        '      thisform.label2.visible=.f.
        '                  End If
        '              End If
        '          End If
        'thisform.formapply.visible=.t.
        'thisform.command1.visible=.t.
        '          endwith()

    End Sub 'ActionOngCustom_Click

    Friend Sub ActionOngInsert_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        'wasopenclino = openclino
        'innewcli=.t.
        'fromfindcli=.t.
        'do form cliscres2 with 0

    End Sub 'ActionOngInsert_Click 

End Class
