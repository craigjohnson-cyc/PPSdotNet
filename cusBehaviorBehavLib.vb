Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorBehavLib
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oBehaviorLib As cntBehaviorLib

    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    'Data Adapters
    Friend dabResponse As New OdbcDataAdapter
    Friend daReplace As New OdbcDataAdapter
    Friend daPrevent As New OdbcDataAdapter
    Friend daWatchLib As New OdbcDataAdapter
    Friend daSysInfo As New OdbcDataAdapter

    'Data Sets
    Friend dsbResponse As New DataSet
    Friend dsReplace As New DataSet
    Friend dsPrevent As New DataSet
    Friend dsWatchLib As New DataSet
    Friend dsSysInfo As New DataSet

    'Connections
    Private bResponseConnection As New OdbcConnection(strconn)
    Private ReplaceConnection As New OdbcConnection(strconn)
    Private PreventConnection As New OdbcConnection(strconn)
    Private WatchLibConnection As New OdbcConnection(strconn)
    Private SysInfoConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private bResponseCmd As OdbcCommand
    Private ReplaceCmd As OdbcCommand
    Private PreventCmd As OdbcCommand
    Private WatchLibCmd As OdbcCommand
    Private SysInfoCmd As OdbcCommand

    'ODBC Transactions
    Private bResponseTrans As OdbcTransaction
    Private ReplaceTrans As OdbcTransaction
    Private PreventTrans As OdbcTransaction
    Private WatchLibTrans As OdbcTransaction
    Private SysInfoTrans As OdbcTransaction

    'Transaction Flags
    Friend PreventTransCommitted As Boolean
    Friend SysInfoTransCommitted As Boolean
    Friend bResponseTransCommitted As Boolean
    Friend ReplaceTransCommitted As Boolean
    Friend WatchLibTransCommitted As Boolean

    Friend CanInsertSysInfo As Boolean
    Friend CanEditSysInfo As Boolean
    Friend CanDeleteSysInfo As Boolean
    Friend CanInsertbResponse As Boolean
    Friend CanEditbResponse As Boolean
    Friend CanDeletebResponse As Boolean
    Friend CanInsertReplace As Boolean
    Friend CanEditReplace As Boolean
    Friend CanDeleteReplace As Boolean
    Friend CanInsertPrevent As Boolean
    Friend CanEditPrevent As Boolean
    Friend CanDeletePrevent As Boolean
    Friend CanInsertWatchLib As Boolean
    Friend CanEditWatchLib As Boolean
    Friend CanDeleteWatchLib As Boolean
    Friend InLoad As Boolean = True
    Friend InEdit As Boolean = False
    Friend Canceling As Boolean = False
    Private FirstTime As Boolean = True

    Friend Sub ActionOnBehavLib_Load(ByRef oCtrl As cntBehaviorLib, ByRef oForm As PPSDotNet.Form1)

        oBehaviorLib = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()


        If FirstTime Then
            LoadBehavLibData()
            LoadReplaceLibData()
            LoadPreventData()
            LoadWatchLibData()
            LoadSysInfoData()
            FormatContainer()
        Else
            StartbResponseTransaction()
            StartReplaceLibTransaction()
            StartPreventTransaction()
            StartWatchLibTransaction()
            StartSysInfoTransaction()
        End If

    End Sub 'ActionOnBehavLib_Load
    Private Sub FormatContainer()
        With oBehaviorLib
            .Visible = False
            bResponseTransCommitted = True
            ReplaceTransCommitted = True
            PreventTransCommitted = True
            WatchLibTransCommitted = True
            SysInfoTransCommitted = True
            CanInsertbResponse = permitted("bresponselib", "Insert")
            CanEditbResponse = permitted("bresponselib", "Update")
            CanDeletebResponse = permitted("bresponselib", "Delete")

            CanInsertReplace = permitted("breplacelib", "Insert")
            CanEditReplace = permitted("breplacelib", "Update")
            CanDeleteReplace = permitted("breplacelib", "Delete")

            CanInsertPrevent = permitted("bpreventlib", "Insert")
            CanEditPrevent = permitted("bpreventlib", "Update")
            CanDeletePrevent = permitted("bpreventlib", "Delete")

            CanInsertWatchLib = permitted("bwatchlib", "Insert")
            CanEditWatchLib = permitted("bwatchlib", "Update")
            CanDeleteWatchLib = permitted("bwatchlib", "Delete")


            '0. intervname, 
            '1. notes, 
            '2. isdefault, 
            '3. notify_sup, 
            '4. notify_adv, 
            '5. restrictiv, 
            '6. bresplib_key
            .GSel1.DataGrid.DataSource = dsbResponse
            .GSel1.DataGrid.DataMember = "bResponse"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "bResponse"
            Dim myDataCol As New DataGridTextBoxColumn

            FormatGsel("bResponse", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Interventions used to reduce/manage behaviors"
                    .MappingName = "intervname"
                    .Width = 0.9 * oBehaviorLib.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oBehaviorLib.GSel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False
            .GSel1.gInsert.Enabled = CanInsertbResponse
            .GSel1.gEdit.Enabled = CanEditbResponse
            .GSel1.gDelete.Enabled = CanDeletebResponse
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False

            '0. intervname, 
            .Edit1.DataBindings.Add("Text", dsbResponse, "bResponse.notes") '1. notes, 
            .Check1.DataBindings.Add("Checked", dsbResponse, "bResponse.isdefault") '2. isdefault, 
            .Check2.DataBindings.Add("Checked", dsbResponse, "bResponse.notify_sup") '3. notify_sup, 
            .Check3.DataBindings.Add("Checked", dsbResponse, "bResponse.notify_adv") '4. notify_adv,  
            .Check4.DataBindings.Add("Checked", dsbResponse, "bResponse.restrictiv") '5. restrictiv, 
            '6. bresplib_key
            ResponseEnabler(False)
            .Label2.Text = dsbResponse.Tables(0).Rows(0)(0).trim '.Label2.caption=trim(.gsel1.dataray[max(1,.gsel1.list.listindex),1])


            '0. type,
            '1. notes, 
            '2. brepllib_key 
            .GSel2.DataGrid.DataSource = dsReplace
            .GSel2.DataGrid.DataMember = "Replace"
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "Replace"
            Dim myDataCol2 As New DataGridTextBoxColumn

            FormatGsel("Replace", .GSel2)

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Effective replacements for challenging behaviors"
                    .MappingName = "type"
                    .Width = 0.9 * oBehaviorLib.GSel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol2)
                oBehaviorLib.GSel2.DataGrid.TableStyles.Add(ts2)
            End With
            .GSel2.DataGrid.CaptionVisible = False
            .GSel2.gInsert.Enabled = CanInsertReplace
            .GSel2.gEdit.Enabled = CanEditReplace
            .GSel2.gDelete.Enabled = CanDeleteReplace
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False

            '0. type,
            '1. notes, 
            .HTextBox1.DataBindings.Add("Text", dsReplace, "Replace.notes") '1. notes, 
            '2. brepllib_key 
            .Label3.Text = dsReplace.Tables(0).Rows(0)(0) '.label1.caption=trim(.gsel1.dataray[max(1,.gsel1.list.listindex),1])
            ReplaceEnabler(False)


            '0. intervname,
            '1. notes,
            '2. when_done, 
            '3. bprevlib_
            .GSel3.DataGrid.DataSource = dsPrevent
            .GSel3.DataGrid.DataMember = "Prevent"
            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "Prevent"
            Dim myDataCol3 As New DataGridTextBoxColumn

            FormatGsel("Prevent", .GSel3)

            With ts3.GridColumnStyles
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Interventions used to reduce/manage behaviors"
                    .MappingName = "intervname"
                    .Width = 0.9 * oBehaviorLib.GSel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(myDataCol3)
                oBehaviorLib.GSel3.DataGrid.TableStyles.Add(ts3)
            End With
            .GSel3.DataGrid.CaptionVisible = False
            .GSel3.gInsert.Enabled = CanInsertPrevent
            .GSel3.gEdit.Enabled = CanEditPrevent
            .GSel3.gDelete.Enabled = CanDeletePrevent
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gDelete.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
            '0. intervname,
            .HTextBox2.DataBindings.Add("Text", dsPrevent, "Prevent.notes") '1. notes, 
            .Text1.DataBindings.Add("Text", dsPrevent, "Prevent.notes") '2. when_done, 
            '3. bprevlib_
            .Label5.Text = dsPrevent.Tables(0).Rows(0)(0) '.Label4.caption=.gsel1.dataray[max(1,.gsel1.list.listindex),1]
            PreventEnabler(False)


            '0. factrtitle, 
            '1. isdefault, 
            '2. abcfactors, 
            '3. bwatchlib_key 
            .GSel4.DataGrid.DataSource = dsWatchLib
            .GSel4.DataGrid.DataMember = "WatchLib"
            Dim ts4 As New DataGridTableStyle
            ts4.MappingName = "WatchLib"
            Dim myDataCol4 As New DataGridTextBoxColumn

            FormatGsel("WatchLib", .GSel4)

            With ts4.GridColumnStyles
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "ABC (Antecedent-Behavior-Consequence) Factors"
                    .MappingName = "factrtitle"
                    .Width = 0.9 * oBehaviorLib.GSel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts4.GridColumnStyles.Add(myDataCol4)
                oBehaviorLib.GSel4.DataGrid.TableStyles.Add(ts4)
            End With
            .GSel4.DataGrid.CaptionVisible = False
            .GSel4.gInsert.Enabled = CanInsertWatchLib
            .GSel4.gEdit.Enabled = CanEditWatchLib
            .GSel4.gDelete.Enabled = CanDeleteWatchLib
            .GSel4.gInsert.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gDelete.Visible = True
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
            '0. factrtitle, 
            .HTextBox3.DataBindings.Add("Text", dsWatchLib, "WatchLib.abcfactors") '2. abcfactors, 
            .CheckBox1.DataBindings.Add("Checked", dsWatchLib, "WatchLib.isdefault") '1. isdefault, 
            '3. bwatchlib_key 
            '  .label3.caption=trim(.gsel1.dataray[max(1,.gsel1.list.listindex),1])+",     (one per line)"
            .Label7.Text = dsWatchLib.Tables(0).Rows(0)(0) + ",     (one per line)"
            WatchLibEnabler(False)



            '1. sysinfo_key 
            .HTextBox4.DataBindings.Add("Text", dsSysInfo, "SysInfo.recordbehv") '0. recordbehv,  

        End With 'oBehaviorLib

    End Sub
    Private Sub StartbResponseTransaction()
        GetbResponseConnection()
        bResponseTrans = bResponseConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        bResponseCmd.Transaction = bResponseTrans
        bResponseTransCommitted = False

    End Sub
    Private Sub LoadBehavLibData()
        Dim tq As String = "select intervname, notes, isdefault, notify_sup, notify_adv, restrictiv, bresplib_key from bresponselib"
        If bResponseTransCommitted Then
            StartbResponseTransaction()
        End If
        '0. intervname, 
        '1. notes, 
        '2. isdefault, 
        '3. notify_sup, 
        '4. notify_adv, 
        '5. restrictiv, 
        '6. bresplib_key
        Try
            bResponseCmd.CommandText = tq
            dabResponse.SelectCommand = bResponseCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(dabResponse)
            dabResponse.Fill(dsbResponse, "bResponse")
            Try
                dabResponse.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - bResponse :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                dabResponse.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - bResponse :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                dabResponse.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - bResponse :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access bResponse table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bResponse")
        End Try


    End Sub

    Private Function GetbResponseConnection() As OdbcConnection
        Try
            bResponseConnection.Open()
            bResponseCmd = bResponseConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create bResponse Connection")
        End Try
        Return bResponseConnection
    End Function
    Private Sub StartReplaceLibTransaction()
        GetReplaceConnection()
        ReplaceTrans = ReplaceConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ReplaceCmd.Transaction = ReplaceTrans
        ReplaceTransCommitted = False

    End Sub
    Private Sub LoadReplaceLibData()
        If ReplaceTransCommitted Then
            StartReplaceLibTransaction()
        End If
        Dim tq As String = "select type,notes, brepllib_key from breplacelib"
        '0. type,
        '1. notes, 
        '2. brepllib_key 
        Try
            ReplaceCmd.CommandText = tq
            daReplace.SelectCommand = ReplaceCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daReplace)
            daReplace.Fill(dsReplace, "Replace")
            Try
                daReplace.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - Replace :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daReplace.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - Replace :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daReplace.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - Replace :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access Replace table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Replace")
        End Try

    End Sub

    Private Function GetReplaceConnection() As OdbcConnection
        Try
            ReplaceConnection.Open()
            ReplaceCmd = ReplaceConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Replace Connection")
        End Try
        Return ReplaceConnection
    End Function
    Private Sub StartPreventTransaction()
        GetPreventConnection()
        PreventTrans = PreventConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PreventCmd.Transaction = PreventTrans
        PreventTransCommitted = False

    End Sub
    Private Sub LoadPreventData()
        If PreventTransCommitted Then
            StartPreventTransaction()
        End If
        Dim tq As String = "select intervname,notes,when_done, bprevlib_key from bpreventlib"
        '0. intervname,
        '1. notes,
        '2. when_done, 
        '3. bprevlib_key
        Try
            PreventCmd.CommandText = tq
            daPrevent.SelectCommand = PreventCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPrevent)
            daPrevent.Fill(dsPrevent, "Prevent")
            Try
                daPrevent.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - Prevent :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPrevent.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - Prevent :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPrevent.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - Prevent :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access Prevent table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Prevent")
        End Try
    End Sub

    Private Function GetPreventConnection() As OdbcConnection
        Try
            PreventConnection.Open()
            PreventCmd = PreventConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Prevent Connection")
        End Try
        Return PreventConnection
    End Function
    Private Sub StartWatchLibTransaction()
        GetWatchLibConnection()
        WatchLibTrans = WatchLibConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        WatchLibCmd.Transaction = WatchLibTrans
        WatchLibTransCommitted = False

    End Sub
    Private Sub LoadWatchLibData()
        If WatchLibTransCommitted Then
            StartWatchLibTransaction()
        End If
        Dim tq As String = "select factrtitle, isdefault, abcfactors, bwatchlib_key from bwatchlib order by factrtitle"
        '0. factrtitle, 
        '1. isdefault, 
        '2. abcfactors, 
        '3. bwatchlib_key 
        Try
            WatchLibCmd.CommandText = tq
            daWatchLib.SelectCommand = WatchLibCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daWatchLib)
            daWatchLib.Fill(dsWatchLib, "WatchLib")
            Try
                daWatchLib.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - WatchLib :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daWatchLib.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - WatchLib :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daWatchLib.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - WatchLib :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access WatchLib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select WatchLib")
        End Try
    End Sub

    Private Function GetWatchLibConnection() As OdbcConnection
        Try
            WatchLibConnection.Open()
            WatchLibCmd = WatchLibConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create WatchLib Connection")
        End Try
        Return WatchLibConnection
    End Function
    Private Sub StartSysInfoTransaction()
        GetSysInfoConnection()
        SysInfoTrans = SysInfoConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SysInfoCmd.Transaction = SysInfoTrans
        SysInfoTransCommitted = False

    End Sub
    Private Sub LoadSysInfoData()
        If SysInfoTransCommitted Then
            StartSysInfoTransaction()
        End If
        Dim tq As String = "select recordbehv, sysinfo_key from sysinfo"
        '0. recordbehv, 
        '1. sysinfo_key 
        Try
            SysInfoCmd.CommandText = tq
            daSysInfo.SelectCommand = SysInfoCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSysInfo)
            daSysInfo.Fill(dsSysInfo, "SysInfo")
            Try
                daSysInfo.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - SysInfo :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daSysInfo.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - SysInfo :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daSysInfo.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - SysInfo :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access SysInfo table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SysInfo")
        End Try
    End Sub

    Private Function GetSysInfoConnection() As OdbcConnection
        Try
            SysInfoConnection.Open()
            SysInfoCmd = SysInfoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create SysInfo Connection")
        End Try
        Return SysInfoConnection
    End Function

    Private Sub ResponseEnabler(ByRef param As Boolean)

        With oBehaviorLib
            .Edit1.Enabled = param
            .Check1.Enabled = param
            .Check2.Enabled = param
            .Check3.Enabled = param
            .Check4.Enabled = param

        End With 'oBehaviorLib
    End Sub
    Private Sub ReplaceEnabler(ByRef param As Boolean)

        oBehaviorLib.HTextBox1.Enabled = param

    End Sub
    Private Sub PreventEnabler(ByRef param As Boolean)

        oBehaviorLib.HTextBox2.Enabled = param
        oBehaviorLib.Text1.Enabled = param

    End Sub
    Private Sub WatchLibEnabler(ByRef param As Boolean)

        oBehaviorLib.HTextBox3.Enabled = param
        oBehaviorLib.CheckBox1.Enabled = param

    End Sub
    Private Sub PerformLogicBindings()
        With oBehaviorLib
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel3.gInsert.Click, AddressOf ActionOn_Gsel3_Insert_Click
            AddHandler .GSel3.gEdit.Click, AddressOf ActionOn_Gsel3_Edit_Click
            AddHandler .GSel3.gDelete.Click, AddressOf ActionOn_Gsel3_Delete_Click
            AddHandler .GSel3.gOK.Click, AddressOf ActionOn_Gsel3_OK_Click
            AddHandler .GSel3.gCancel.Click, AddressOf ActionOn_Gsel3_Cancel_Click
            AddHandler .GSel4.gInsert.Click, AddressOf ActionOn_Gsel4_Insert_Click
            AddHandler .GSel4.gEdit.Click, AddressOf ActionOn_Gsel4_Edit_Click
            AddHandler .GSel4.gDelete.Click, AddressOf ActionOn_Gsel4_Delete_Click
            AddHandler .GSel4.gOK.Click, AddressOf ActionOn_Gsel4_OK_Click
            AddHandler .GSel4.gCancel.Click, AddressOf ActionOn_Gsel4_Cancel_Click
            AddHandler .btnApply.Click, AddressOf ActionOnApplyClick
            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .HTextBox1.GotFocus, AddressOf ActionOn_HTextBox1_GotFocus
            AddHandler .HTextBox2.GotFocus, AddressOf ActionOn_HTextBox2_GotFocus
            AddHandler .HTextBox3.GotFocus, AddressOf ActionOn_HTextBox3_GotFocus
            AddHandler .HTextBox4.GotFocus, AddressOf ActionOn_HTextBox4_GotFocus
            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .GSel3.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel3_DataGrid_CurrentCellChanged
            AddHandler .GSel4.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel4_DataGrid_CurrentCellChanged
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oBehaviorLib

    End Sub

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsbResponse.Tables("bResponse")).EndCurrentEdit()
                .BindingContext(dsbResponse.Tables("bResponse")).Position = .BindingContext(dsbResponse.Tables("bResponse")).Count - 1
                .BindingContext(dsbResponse.Tables("bResponse")).AddNew()
                .BindingContext(dsbResponse.Tables("bResponse")).Position = .BindingContext(dsbResponse.Tables("bResponse")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsbResponse.Tables("bResponse")).Position
                dsbResponse.Tables(0).Rows(NewRowDex)(0) = "" '0. intervname, 
                dsbResponse.Tables(0).Rows(NewRowDex)(1) = "" '1. notes, 
                dsbResponse.Tables(0).Rows(NewRowDex)(2) = False '2. isdefault, 
                dsbResponse.Tables(0).Rows(NewRowDex)(3) = False '3. notify_sup, 
                dsbResponse.Tables(0).Rows(NewRowDex)(4) = False '4. notify_adv, 
                dsbResponse.Tables(0).Rows(NewRowDex)(5) = False '5. restrictiv, 
                dsbResponse.Tables(0).Rows(NewRowDex)(6) = -1 '6. bresplib_key

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsbResponse.Tables("bResponse")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex)(6) = GetaKey("bResponse")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the bResponse dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            ResponseEnabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            ResponseEnabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            InEdit = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsbResponse.Tables("bResponse")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            dabResponse.Update(dsbResponse.Tables("bResponse"))

        End With 'oBehaviorLib
    End Sub 'ActionOng1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            If "" <> dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then 'And "" <> dsbResponse.Tables("bResponse").Rows(.Gsel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    dabResponse.Update(dsbResponse.Tables("bResponse"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                ResponseEnabler(False)
                InEdit = True = False
                .GSel1.gDelete.Enabled = CanDeletebResponse
                .GSel1.gInsert.Enabled = CanInsertbResponse
                .GSel1.gEdit.Enabled = CanEditbResponse
                .GSel1.gDelete.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gInsert.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)

                End If
            End If
        End With 'oBehaviorLib
    End Sub 'ActionOng1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsbResponse.Tables("bResponse")).CancelCurrentEdit()
            If InEdit Then
                dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsbResponse.Tables("bResponse")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            ResponseEnabler(False)
            InEdit = False
            .GSel1.gDelete.Enabled = CanDeletebResponse
            .GSel1.gInsert.Enabled = CanInsertbResponse
            .GSel1.gEdit.Enabled = CanEditbResponse
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False

        End With 'oBehaviorLib
    End Sub 'ActionOng1Cancel_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            InEdit = False
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsReplace.Tables("Replace")).EndCurrentEdit()
                .BindingContext(dsReplace.Tables("Replace")).Position = .BindingContext(dsReplace.Tables("Replace")).Count - 1
                .BindingContext(dsReplace.Tables("Replace")).AddNew()
                .BindingContext(dsReplace.Tables("Replace")).Position = .BindingContext(dsReplace.Tables("Replace")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsReplace.Tables("Replace")).Position
                dsReplace.Tables(0).Rows(NewRowDex)(0) = "" '0. type,
                dsReplace.Tables(0).Rows(NewRowDex)(1) = "" '1. notes, 
                dsReplace.Tables(0).Rows(NewRowDex)(2) = -1 '2. brepllib_key 

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsReplace.Tables("Replace")).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex)(2) = GetaKey("breplacelib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the Replace dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            ReplaceEnabler(True)
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            ResponseEnabler(True)
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            InEdit = True
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsReplace.Tables("Replace")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daReplace.Update(dsReplace.Tables("Replace"))

        End With 'oBehaviorLib
    End Sub 'ActionOng2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            If "" <> dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then 'And "" <> dsReplace.Tables("Replace").Rows(.Gsel2.DataGrid.CurrentRowIndex)(1).trim Then
                dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daReplace.Update(dsReplace.Tables("Replace"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                ReplaceEnabler(True)
                InEdit = True
                .GSel2.gDelete.Enabled = CanDeleteReplace
                .GSel2.gInsert.Enabled = CanInsertReplace
                .GSel2.gEdit.Enabled = CanEditReplace
                .GSel2.gDelete.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gInsert.Visible = True
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If

        End With 'oBehaviorLib
    End Sub 'ActionOng2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsReplace.Tables("Replace")).CancelCurrentEdit()
            If InEdit Then
                dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
                dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsReplace.Tables("Replace")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            ResponseEnabler(True)
            InEdit = False
            .GSel2.gDelete.Enabled = CanDeleteReplace
            .GSel2.gInsert.Enabled = CanInsertReplace
            .GSel2.gEdit.Enabled = CanEditReplace
            .GSel2.gDelete.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False

        End With 'oBehaviorLib
    End Sub 'ActionOng2Cancel_Click

    Friend Sub ActionOn_Gsel3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            InEdit = False
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True
            Try
                .BindingContext(dsPrevent.Tables("Prevent")).EndCurrentEdit()
                .BindingContext(dsPrevent.Tables("Prevent")).Position = .BindingContext(dsPrevent.Tables("Prevent")).Count - 1
                .BindingContext(dsPrevent.Tables("Prevent")).AddNew()
                .BindingContext(dsPrevent.Tables("Prevent")).Position = .BindingContext(dsPrevent.Tables("Prevent")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPrevent.Tables("Prevent")).Position
                dsPrevent.Tables(0).Rows(NewRowDex)(0) = "" '0. intervname,
                dsPrevent.Tables(0).Rows(NewRowDex)(1) = "" '1. notes, 
                dsPrevent.Tables(0).Rows(NewRowDex)(2) = -1 '3. bprevlib_key

                .GSel3.DataGrid.CurrentRowIndex = .BindingContext(dsPrevent.Tables("Prevent")).Count - 1
                .GSel3.DataGrid.Refresh()
                .Refresh()
                dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex)(2) = GetaKey("bpreventlib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the Prevent dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            PreventEnabler(True)
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            .GSel3.gDelete.Enabled = False
            .GSel3.gDelete.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng3Insert_Click

    Friend Sub ActionOn_Gsel3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).BeginEdit()
            ResponseEnabler(True)
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            InEdit = True
            .GSel3.gDelete.Enabled = False
            .GSel3.gDelete.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng3Edit_Click

    Friend Sub ActionOn_Gsel3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsPrevent.Tables("Prevent")).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            daPrevent.Update(dsPrevent.Tables("Prevent"))

        End With 'oBehaviorLib
    End Sub 'ActionOng3Delete_Click

    Friend Sub ActionOn_Gsel3_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            If "" <> dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex)(1).trim Then 'And "" <> dsPrevent.Tables("Prevent").Rows(.Gsel3.DataGrid.CurrentRowIndex)(1).trim Then
                dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daPrevent.Update(dsPrevent.Tables("Prevent"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                PreventEnabler(True)
                InEdit = True
                .GSel3.gDelete.Enabled = CanDeletePrevent
                .GSel3.gInsert.Enabled = CanInsertPrevent
                .GSel3.gEdit.Enabled = CanEditPrevent
                .GSel3.gDelete.Visible = True
                .GSel3.gEdit.Visible = True
                .GSel3.gInsert.Visible = True
                .GSel3.gOK.Visible = False
                .GSel3.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel3_Cancel_Click(sender, e)
                End If
            End If

        End With 'oBehaviorLib
    End Sub 'ActionOng3OK_Click

    Friend Sub ActionOn_Gsel3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsPrevent.Tables("Prevent")).CancelCurrentEdit()
            If InEdit Then
                dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).CancelEdit()
                dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsPrevent.Tables("Prevent")).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            ResponseEnabler(True)
            InEdit = False
            .GSel3.gDelete.Enabled = CanDeletePrevent
            .GSel3.gInsert.Enabled = CanInsertPrevent
            .GSel3.gEdit.Enabled = CanEditPrevent
            .GSel3.gDelete.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False

        End With 'oBehaviorLib
    End Sub 'ActionOng3Cancel_Click

    Friend Sub ActionOn_Gsel4_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            InEdit = False
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = True
            .GSel4.DataGrid.Enabled = True
            Try
                .BindingContext(dsWatchLib.Tables("WatchLib")).EndCurrentEdit()
                .BindingContext(dsWatchLib.Tables("WatchLib")).Position = .BindingContext(dsWatchLib.Tables("WatchLib")).Count - 1
                .BindingContext(dsWatchLib.Tables("WatchLib")).AddNew()
                .BindingContext(dsWatchLib.Tables("WatchLib")).Position = .BindingContext(dsWatchLib.Tables("WatchLib")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsWatchLib.Tables("WatchLib")).Position
                dsWatchLib.Tables(0).Rows(NewRowDex)(0) = "" '0. intervname,
                dsWatchLib.Tables(0).Rows(NewRowDex)(1) = "" '1. notes, 
                dsWatchLib.Tables(0).Rows(NewRowDex)(2) = -1 '3. bprevlib_key

                .GSel4.DataGrid.CurrentRowIndex = .BindingContext(dsWatchLib.Tables("WatchLib")).Count - 1
                .GSel4.DataGrid.Refresh()
                .Refresh()
                dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex)(2) = GetaKey("bwatchlib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the WatchLib dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            WatchLibEnabler(True)
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            .GSel4.gDelete.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng4Insert_Click

    Friend Sub ActionOn_Gsel4_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).BeginEdit()
            ResponseEnabler(True)
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            InEdit = True
            .GSel4.gDelete.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True

        End With 'oBehaviorLib
    End Sub 'ActionOng4Edit_Click

    Friend Sub ActionOn_Gsel4_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsWatchLib.Tables("WatchLib")).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            daWatchLib.Update(dsWatchLib.Tables("WatchLib"))

        End With 'oBehaviorLib
    End Sub 'ActionOng4Delete_Click

    Friend Sub ActionOn_Gsel4_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            If "" <> dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex)(1).trim Then 'And "" <> dsWatchLib.Tables("WatchLib").Rows(.Gsel4.DataGrid.CurrentRowIndex)(1).trim Then
                dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daWatchLib.Update(dsWatchLib.Tables("WatchLib"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                WatchLibEnabler(True)
                InEdit = True
                .GSel4.gDelete.Enabled = CanDeleteWatchLib
                .GSel4.gInsert.Enabled = CanInsertWatchLib
                .GSel4.gEdit.Enabled = CanEditWatchLib
                .GSel4.gDelete.Visible = True
                .GSel4.gEdit.Visible = True
                .GSel4.gInsert.Visible = True
                .GSel4.gOK.Visible = False
                .GSel4.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel4_Cancel_Click(sender, e)
                End If
            End If

        End With 'oBehaviorLib
    End Sub 'ActionOng4OK_Click

    Friend Sub ActionOn_Gsel4_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .BindingContext(dsWatchLib.Tables("WatchLib")).CancelCurrentEdit()
            If InEdit Then
                dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).CancelEdit()
                dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsWatchLib.Tables("WatchLib")).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel4.DataGrid.DataSource, .GSel4.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel4.DataGrid.Refresh()
            ResponseEnabler(True)
            InEdit = False
            .GSel4.gDelete.Enabled = CanDeleteWatchLib
            .GSel4.gInsert.Enabled = CanInsertWatchLib
            .GSel4.gEdit.Enabled = CanEditWatchLib
            .GSel4.gDelete.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False

        End With 'oBehaviorLib
    End Sub 'ActionOng4Cancel_Click

    Friend Sub ActionOnApplyClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            Try
                .BindingContext(dsbResponse.Tables("bResponse")).EndCurrentEdit()
                dabResponse.Update(dsbResponse.Tables("bResponse"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                bResponseTrans.Commit()
                bResponseTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save bResponse changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(bResponseConnection)
            dsbResponse.Clear()
            LoadBehavLibData()

            Try
                .BindingContext(dsReplace.Tables("Replace")).EndCurrentEdit()
                daReplace.Update(dsReplace.Tables("Replace"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ReplaceTrans.Commit()
                ReplaceTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Replace changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(ReplaceConnection)
            dsReplace.Clear()
            LoadReplaceLibData()

            Try
                .BindingContext(dsPrevent.Tables("Prevent")).EndCurrentEdit()
                daPrevent.Update(dsPrevent.Tables("Prevent"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                PreventTrans.Commit()
                PreventTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Prevent changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(PreventConnection)
            dsPrevent.Clear()
            LoadPreventData()

            Try
                .BindingContext(dsWatchLib.Tables("WatchLib")).EndCurrentEdit()
                daWatchLib.Update(dsWatchLib.Tables("WatchLib"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                WatchLibTrans.Commit()
                WatchLibTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save WatchLib changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(WatchLibConnection)
            dsWatchLib.Clear()
            LoadWatchLibData()

            Try
                .BindingContext(dsSysInfo.Tables("SysInfo")).EndCurrentEdit()
                daSysInfo.Update(dsSysInfo.Tables("SysInfo"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                SysInfoTrans.Commit()
                SysInfoTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save SysInfo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            'dsSysInfo.Tables("SysInfo").Rows(.Gsel5.DataGrid.CurrentRowIndex).AcceptChanges()
            dsSysInfo.Tables("SysInfo").Rows(0).AcceptChanges()

        End With 'oBehaviorLib

        dropconn(SysInfoConnection)
        dsSysInfo.Clear()
        LoadSysInfoData()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOnOkClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            Try
                .BindingContext(dsbResponse.Tables("bResponse")).EndCurrentEdit()
                dabResponse.Update(dsbResponse.Tables("bResponse"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                bResponseTrans.Commit()
                bResponseTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save bResponse changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsbResponse.Tables("bResponse").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()


            Try
                .BindingContext(dsReplace.Tables("Replace")).EndCurrentEdit()
                daReplace.Update(dsReplace.Tables("Replace"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ReplaceTrans.Commit()
                ReplaceTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Replace changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsReplace.Tables("Replace").Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

            Try
                .BindingContext(dsPrevent.Tables("Prevent")).EndCurrentEdit()
                daPrevent.Update(dsPrevent.Tables("Prevent"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                PreventTrans.Commit()
                PreventTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Prevent changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsPrevent.Tables("Prevent").Rows(.GSel3.DataGrid.CurrentRowIndex).AcceptChanges()


            Try
                .BindingContext(dsWatchLib.Tables("WatchLib")).EndCurrentEdit()
                daWatchLib.Update(dsWatchLib.Tables("WatchLib"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                WatchLibTrans.Commit()
                WatchLibTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save WatchLib changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsWatchLib.Tables("WatchLib").Rows(.GSel4.DataGrid.CurrentRowIndex).AcceptChanges()

            Try
                .BindingContext(dsSysInfo.Tables("SysInfo")).EndCurrentEdit()
                daSysInfo.Update(dsSysInfo.Tables("SysInfo"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                SysInfoTrans.Commit()
                SysInfoTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save SysInfo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            'dsSysInfo.Tables("SysInfo").Rows(.Gsel5.DataGrid.CurrentRowIndex).AcceptChanges()
            dsSysInfo.Tables("SysInfo").Rows(0).AcceptChanges()

        End With 'oBehaviorLib

        dsbResponse.Clear()
        dsbResponse.Dispose()
        dsbResponse = Nothing
        dabResponse.Dispose()
        dabResponse = Nothing

        dsReplace.Clear()
        dsReplace.Dispose()
        dsReplace = Nothing
        daReplace.Dispose()
        daReplace = Nothing

        dsPrevent.Clear()
        dsPrevent.Dispose()
        dsPrevent = Nothing
        daPrevent.Dispose()
        daPrevent = Nothing

        dsWatchLib.Clear()
        dsWatchLib.Dispose()
        dsWatchLib = Nothing
        daWatchLib.Dispose()
        daWatchLib = Nothing

        dsSysInfo.Clear()
        dsSysInfo.Dispose()
        dsSysInfo = Nothing
        daSysInfo.Dispose()
        daSysInfo = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Canceling = True
        bResponseTrans.Rollback()
        PreventTrans.Rollback()
        ReplaceTrans.Rollback()
        WatchLibTrans.Rollback()
        SysInfoTrans.Rollback()
        dsbResponse.Clear()
        dsbResponse.Dispose()
        dsbResponse = Nothing
        dabResponse.Dispose()
        dabResponse = Nothing

        dsReplace.Clear()
        dsReplace.Dispose()
        dsReplace = Nothing
        daReplace.Dispose()
        daReplace = Nothing

        dsPrevent.Clear()
        dsPrevent.Dispose()
        dsPrevent = Nothing
        daPrevent.Dispose()
        daPrevent = Nothing

        dsWatchLib.Clear()
        dsWatchLib.Dispose()
        dsWatchLib = Nothing
        daWatchLib.Dispose()
        daWatchLib = Nothing

        dsSysInfo.Clear()
        dsSysInfo.Dispose()
        dsSysInfo = Nothing
        daSysInfo.Dispose()
        daSysInfo = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True

        End With 'oBehaviorLib
    End Sub 'ActionOnEdit1_GotFocus
    Friend Sub ActionOn_HTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .HTextBox1.Text
            ControlBeingChecked = .HTextBox1
            .btnSpellChkr.Enabled = True
        End With 'oBehaviorLib

    End Sub 'ActionOnHTextBox1_GotFocus

    Friend Sub ActionOn_HTextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .HTextBox2.Text
            ControlBeingChecked = .HTextBox2
            .btnSpellChkr.Enabled = True
        End With 'oBehaviorLib

    End Sub 'ActionOnHTextBox2_GotFocus

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oBehaviorLib

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionOn_HTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .HTextBox3.Text
            ControlBeingChecked = .HTextBox3
            .btnSpellChkr.Enabled = True
        End With 'oBehaviorLib

    End Sub 'ActionOnHTextBox3_GotFocus

    Friend Sub ActionOn_HTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            TextToCheck = .HTextBox4.Text
            ControlBeingChecked = .HTextBox4
            .btnSpellChkr.Enabled = True
        End With 'oBehaviorLib

    End Sub 'ActionOnHTextBox4_GotFocus

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .Label2.Text = IIf(dsbResponse.Tables(0).Rows.Count > 0, _
                               dsbResponse.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, _
                                                              .GSel1.DataGrid.CurrentRowIndex, _
                                                              0) _
                                                          )(0).trim, _
                               "")
        End With 'oBehaviorLib
    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .Label3.Text = IIf(dsReplace.Tables(0).Rows.Count > 0, _
                               dsReplace.Tables(0).Rows(IIf(.GSel2.DataGrid.CurrentRowIndex >= 0, _
                                                            .GSel2.DataGrid.CurrentRowIndex, _
                                                            0) _
                                                        )(0), _
                               "")
        End With 'oBehaviorLib

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionOn_Gsel3_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .Label5.Text = IIf(dsPrevent.Tables(0).Rows.Count > 0, _
                               dsPrevent.Tables(0).Rows(IIf(.GSel3.DataGrid.CurrentRowIndex >= 0, _
                                                            .GSel3.DataGrid.CurrentRowIndex, _
                                                            0) _
                                                        )(0), _
                               "")
        End With 'oBehaviorLib
    End Sub 'ActionOnDataGrid3_CurrentCellChanged

    Friend Sub ActionOn_Gsel4_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBehaviorLib
            .Label7.Text = IIf(dsWatchLib.Tables(0).Rows.Count > 0, _
                               dsWatchLib.Tables(0).Rows(IIf(.GSel4.DataGrid.CurrentRowIndex >= 0, _
                                                             .GSel4.DataGrid.CurrentRowIndex, _
                                                             0) _
                                                         )(0), _
                               "") + ",     (one per line)"
        End With 'oBehaviorLib
    End Sub 'ActionOnDataGrid4_CurrentCellChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oBehaviorLib.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

End Class
