Imports System.Data.Odbc
Imports System.IO

Public Class cusBehaviorVision

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oVision As cntVision

    'Data Adapters
    Friend daVisiInfo As New OdbcDataAdapter

    'Data Sets
    Friend dsVisiInfo As New DataSet

    'Connections
    Private oConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private SqlDeleteCommand1 As OdbcCommand
    Private SqlInsertCommand1 As OdbcCommand
    Private SqlSelectCommand1 As OdbcCommand
    Private SqlUpdateCommand1 As OdbcCommand

    'ODBC Transactions
    Dim SupportsTrans As OdbcTransaction
    Dim TimeSlipTrans As OdbcTransaction
    Dim BillInfoTrans As OdbcTransaction

    'Transaction Flags
    Friend SupportsTransCommitted As Boolean

    'Public origHeight As Integer
    'Public origWidth As Integer
    'Public MouseIsDown = 0
    Public Shared key2use As Integer
    Private HoldEdit1 As String
    Private HoldEdit2 As String
    Private HoldEdit3 As String
    Private HoldEdit4 As String
    Private HoldEdit5 As String
    Private HoldEdit6 As String
    Private HoldEdit7 As String
    Private HoldEdit8 As String
    Private HoldEdit9 As String
    Private HoldEdit10 As String
    Private HoldEdit11 As String
    Private HoldEdit12 As String
    Private HoldEdit13 As String
    Private HoldEdit14 As String
    Private HoldEdit15 As String
    Private HoldEdit16 As String
    Public Shared reactivating = False

    Private nCurrentCli As Integer = -9


    Private Declare Auto Function SendMessage Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

    Private Declare Auto Function SendMessageA Lib "user32" (ByVal hwnd As IntPtr, ByVal wMsg As IntPtr, ByVal wParam As IntPtr, ByVal lParam As IntPtr) As IntPtr

    Friend Sub ActionOnVision_Load(ByRef oCtrl As cntVision, ByRef oForm As PPSDotNet.Form1)
        'Private Sub Vision_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        oVision = oCtrl
        oMainForm = oForm

        Dim WM_SETREDRAW As Integer
        WM_SETREDRAW = 11 '0xB
        SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), IntPtr.Zero, IntPtr.Zero)

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()


        oVision.Text = "People - " & mkplural(openfirst.Trim) & " Vision for the Future"
        oVision.Visible = False


        SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), New IntPtr(1), IntPtr.Zero)
        VisionForm.Visible = True




        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                LoadData()

                'Initial load, format container
                '------------------------------
                'FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsVisiInfo.Clear()

                'Load Data
                '---------
                LoadData()
            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            'StartSupportsTransaction()
            'StartContactsTransaction()
            'StartTeamMbrTransaction()
            'StartMedsTransaction()
            'StartAssisdevTransaction()
            'StartScheduleTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If


        reactivating = True
        'End If
    End Sub

    Private Sub LoadData()
        ' Declare local variables
        '------------------------
        Dim daSysInfo As New OdbcDataAdapter
        Dim dsSysInfo As New DataSet
        Dim SysInfoRow As DataRow
        Dim SysInfoQuery As String = ""
        Dim visioname1 As String = ""
        Dim visioname2 As String = ""
        Dim visioname3 As String = ""
        Dim visioname4 As String = ""
        Dim visioname5 As String = ""
        Dim visioname6 As String = ""
        Dim visioname7 As String = ""
        Dim visioname8 As String = ""

        SysInfoQuery = "select visioname1,visioname2,visioname3,visioname4,visioname5,visioname6,visioname7,visioname8,sysinfo_key from sysinfo"
        Try
            oCmd.CommandText = SysInfoQuery
            daSysInfo.SelectCommand = oCmd
            daSysInfo.Fill(dsSysInfo, "Table")
        Catch ex As Exception
            MsgBox("Error: Unable to access SysInfo - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SysInfo ")
        End Try

        If dsSysInfo.Tables("Table").Rows.Count > 0 Then
            For Each SysInfoRow In dsSysInfo.Tables("Table").Rows
                visioname1 = SysInfoRow("visioname1").ToString.Trim
                visioname2 = SysInfoRow("visioname2").ToString.Trim
                visioname3 = SysInfoRow("visioname3").ToString.Trim
                visioname4 = SysInfoRow("visioname4").ToString.Trim
                visioname5 = SysInfoRow("visioname5").ToString.Trim
                visioname6 = SysInfoRow("visioname6").ToString.Trim
                visioname7 = SysInfoRow("visioname7").ToString.Trim
                visioname8 = SysInfoRow("visioname8").ToString.Trim
            Next
            '            oSysinfo.Close()
            '            oSysinfo = ""
        End If
        If "" = visioname1 Then
            visioname1 = "Living Arrangement"
        End If
        If "" = visioname2 Then
            visioname2 = "Primary Activity"
        End If
        If "" = visioname3 Then
            visioname3 = "Friends"
        End If
        If "" = visioname4 Then
            visioname4 = "Fun"
        End If
        If "" = visioname5 Then
            visioname5 = "Learning"
        End If
        If "" = visioname6 Then
            visioname6 = "Other Areas"
        End If

        With oVision
            .Home.Text = visioname1
            .Work.Text = visioname2
            .Friends.Text = visioname3
            .Fun.Text = visioname4
            .Learning.Text = visioname5
            .Other.Text = visioname6
            .Page7.Text = visioname7
            .Page8.Text = visioname8
            .Label1.Text = .Label1.Text & " " & visioname1
            .Label2.Text = .Label2.Text & " " & visioname1
            .Label3.Text = .Label3.Text & " " & visioname2
            .Label4.Text = .Label4.Text & " " & visioname2
            .Label5.Text = .Label5.Text & " " & visioname3
            .Label6.Text = .Label6.Text & " " & visioname3
            .Label7.Text = .Label7.Text & " " & visioname4
            .Label8.Text = .Label8.Text & " " & visioname4
            .Label9.Text = .Label9.Text & " " & visioname5
            .Label10.Text = .Label10.Text & " " & visioname5
            .Label11.Text = .Label11.Text & " " & visioname6
            .Label12.Text = .Label12.Text & " " & visioname6
            .Label13.Text = .Label13.Text & " " & visioname7
            .Label14.Text = .Label14.Text & " " & visioname7
            .Label15.Text = .Label15.Text & " " & visioname8
            .Label16.Text = .Label16.Text & " " & visioname8

            If "" = visioname8 And "" = visioname7 Then
                .RemovePage7()
                .RemovePage8()
            Else
                .Label13.Text = .Label13.Text & " " & visioname7
                .Label14.Text = .Label14.Text & " " & visioname7
                If "" <> visioname8 Then
                    .Label15.Text = .Label15.Text & " " & visioname8
                    .Label16.Text = .Label16.Text & " " & visioname8
                Else
                    .RemovePage8()
                End If
            End If

            If VisiPage = "Home" Then
                .SelectTabPage(0)
            ElseIf VisiPage = "Work" Then
                .SelectTabPage(1)
            ElseIf VisiPage = "Friends" Then
                .SelectTabPage(2)
            ElseIf VisiPage = "Fun" Then
                .SelectTabPage(3)
            ElseIf VisiPage = "Learning" Then
                .SelectTabPage(4)
            ElseIf VisiPage = "Other" Then
                .SelectTabPage(5)
            Else
                .SelectTabPage(0)
            End If
        End With 'oVision

        '      totlen = Len(visioname1) + Len(visioname1) + Len(visioname1) + Len(visioname4) + Len(visioname5) + Len(visioname6) + Len(visioname7) + Len(visioname8)
        'do case
        'case totlen>128
        '          .tabstretch = 0
        'case totlen>110
        '          For z = 1 To .pagecount
        '    .pages[z].fontsize=.pages[z].fontsize-2
        '          Next
        'case totlen>92
        '          For z = 1 To .pagecount
        '    .pages[z].fontsize=.pages[z].fontsize-1
        '          Next
        Dim tq As String
        key2use = openclikey
        tq = "select homepresnt, homevision, workpresnt, workvision, palspresnt, palsvision, funpresnt, funvision, lernpresnt, lernvision, othrpresnt, othrvision, oth2presnt, oth2vision, oth3presnt, oth3vision, client_key from clients where client_key = " & key2use.ToString.Trim
        Try
            oCmd.CommandText = tq
            daVisiInfo.SelectCommand = oCmd
            daVisiInfo.Fill(dsVisiInfo, "Table")
        Catch ex As Exception
            MsgBox("Error: Unable to access client - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client ")
        End Try
        Dim VisiInfoRow As DataRow
        If dsVisiInfo.Tables("Table").Rows.Count > 0 Then
            For Each VisiInfoRow In dsVisiInfo.Tables("Table").Rows
                oVision.Edit1.Text = VisiInfoRow("homepresnt").ToString.Trim
                oVision.Edit2.Text = VisiInfoRow("homevision").ToString.Trim
                oVision.Edit3.Text = VisiInfoRow("workpresnt").ToString.Trim
                oVision.Edit4.Text = VisiInfoRow("workvision").ToString.Trim
                oVision.Edit5.Text = VisiInfoRow("palspresnt").ToString.Trim
                oVision.Edit6.Text = VisiInfoRow("palsvision").ToString.Trim
                oVision.Edit7.Text = VisiInfoRow("funpresnt").ToString.Trim
                oVision.Edit8.Text = VisiInfoRow("funvision").ToString.Trim
                oVision.Edit9.Text = VisiInfoRow("lernpresnt").ToString.Trim
                oVision.Edit10.Text = VisiInfoRow("lernvision").ToString.Trim
                oVision.Edit11.Text = VisiInfoRow("othrpresnt").ToString.Trim
                oVision.Edit12.Text = VisiInfoRow("othrvision").ToString.Trim
                oVision.Edit13.Text = VisiInfoRow("oth2presnt").ToString.Trim
                oVision.Edit14.Text = VisiInfoRow("oth2vision").ToString.Trim
                oVision.Edit15.Text = VisiInfoRow("oth3presnt").ToString.Trim
                oVision.Edit16.Text = VisiInfoRow("oth3vision").ToString.Trim
            Next
        End If
        Dim Uptext, Valstr As String
        Uptext = "update clients set "
        Dim z As Integer
        Dim fieldray(dsVisiInfo.Tables(0).Columns.Count) As String
        Dim Nopost(dsVisiInfo.Tables(0).Columns.Count) As Boolean
        Dim postedfields As Integer = dsVisiInfo.Tables(0).Columns.Count
        Dim mapray(dsVisiInfo.Tables(0).Columns.Count) As System.Data.Common.DataColumnMapping
        Dim yyy As Integer = 0
        For z = 0 To dsVisiInfo.Tables(0).Columns.Count - 1
            fieldray(z) = dsVisiInfo.Tables(0).Columns(z).ColumnName
            Nopost(z) = False
            If Not Nopost(z) Then
                mapray(yyy) = New System.Data.Common.DataColumnMapping(fieldray(z), fieldray(z))
                yyy = yyy + 1
            End If
        Next
        Valstr = ") VALUES ("
        For z = 0 To dsVisiInfo.Tables(0).Columns.Count - 1
            If Not Nopost(z) Then
                Valstr = "@" & Valstr & fieldray(z) & ", "
                Uptext = Uptext & fieldray(z) & "= @" & fieldray(z) & ", "
                Dim cmcli As New System.Data.Common.DataColumnMapping(fieldray(z), fieldray(z))
                'daCli.TableMappings(0).ColumnMappings.Add(cmcli)
            End If
        Next
        Valstr = Valstr.Substring(0, Valstr.Length - 2)
        Uptext = Uptext.Substring(0, Uptext.Length - 2)

        daVisiInfo.UpdateCommand = New OdbcCommand
        Uptext = Uptext & " WHERE CLIENT_KEY=" & openclikey.ToString.Trim
        daVisiInfo.UpdateCommand.CommandText = Uptext
        daVisiInfo.UpdateCommand.Connection = oConnection
        For z = 0 To dsVisiInfo.Tables(0).Columns.Count - 1
            If Not Nopost(z) Then
                Dim mytype As System.Data.Odbc.OdbcType
                mytype = ConvertType(dsVisiInfo.Tables(0).Columns(z).DataType.Name)
                daVisiInfo.UpdateCommand.Parameters.Add(New System.Data.Odbc.OdbcParameter("@" & fieldray(z), mytype))
                daVisiInfo.UpdateCommand.Parameters(z).SourceColumn = fieldray(z)
            End If
        Next

        With oVision
            .Edit1.DataBindings.Add("Text", dsVisiInfo, "table.homepresnt")
            .Edit2.DataBindings.Add("Text", dsVisiInfo, "table.homevision")
            .Edit3.DataBindings.Add("Text", dsVisiInfo, "table.workpresnt")
            .Edit4.DataBindings.Add("Text", dsVisiInfo, "table.workvision")
            .Edit5.DataBindings.Add("Text", dsVisiInfo, "table.palspresnt")
            .Edit6.DataBindings.Add("Text", dsVisiInfo, "table.palsvision")
            .Edit7.DataBindings.Add("Text", dsVisiInfo, "table.funpresnt")
            .Edit8.DataBindings.Add("Text", dsVisiInfo, "table.funvision")
            .Edit9.DataBindings.Add("Text", dsVisiInfo, "table.lernpresnt")
            .Edit10.DataBindings.Add("Text", dsVisiInfo, "table.lernvision")
            .Edit11.DataBindings.Add("Text", dsVisiInfo, "table.othrpresnt")
            .Edit12.DataBindings.Add("Text", dsVisiInfo, "table.othrvision")
            .Edit13.DataBindings.Add("Text", dsVisiInfo, "table.oth2presnt")
            .Edit14.DataBindings.Add("Text", dsVisiInfo, "table.oth2vision")
            .Edit15.DataBindings.Add("Text", dsVisiInfo, "table.oth3presnt")
            .Edit16.DataBindings.Add("Text", dsVisiInfo, "table.oth3vision")

            HoldEdit1 = .Edit1.Text
            HoldEdit2 = .Edit2.Text
            HoldEdit3 = .Edit3.Text
            HoldEdit4 = .Edit4.Text
            HoldEdit5 = .Edit5.Text
            HoldEdit6 = .Edit6.Text
            HoldEdit7 = .Edit7.Text
            HoldEdit8 = .Edit8.Text
            HoldEdit9 = .Edit9.Text
            HoldEdit10 = .Edit10.Text
            HoldEdit11 = .Edit11.Text
            HoldEdit12 = .Edit12.Text
            HoldEdit13 = .Edit13.Text
            HoldEdit14 = .Edit14.Text
            HoldEdit15 = .Edit15.Text
            HoldEdit16 = .Edit16.Text
            .Visible = True
            .btnSpellChkr.Enabled = False
            'End Sub
            'Private Sub Vision_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Activated
            'If reactivating = False Then
            If VisiPage = "Home" Then
                .SelectTabPage(0)
                .Home.Focus()
                'KeyInfo.Focus()
            ElseIf VisiPage = "Work" Then
                .SelectTabPage(1)
                .Edit4.Focus()
                'Health.Focus()
            ElseIf VisiPage = "Friends" Then
                .SelectTabPage(2)
                .Work.Focus()
                'Behavior.Focus()
            ElseIf VisiPage = "Fun" Then
                .SelectTabPage(3)
                .Fun.Focus()
                'Skills.Focus()
            ElseIf VisiPage = "Learning" Then
                .SelectTabPage(4)
                .Learning.Focus()
                'SocialWrk.Focus()
            ElseIf VisiPage = "Other" Then
                .SelectTabPage(5)
                .Other.Focus()
                'dsm4Diag.Focus()
            Else
                .SelectTabPage(0)
                .Home.Focus()
                'KeyInfo.Focus()
            End If
        End With 'oVision

    End Sub

    Private Sub PerformLogicBindings()

        With oVision
            AddHandler .Edit2.TextChanged, AddressOf ActionOn_Edit2_TextChanged
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Edit3.GotFocus, AddressOf ActionOn_Edit3_GotFocus
            AddHandler .Edit4.GotFocus, AddressOf ActionOn_Edit4_GotFocus
            AddHandler .Edit5.GotFocus, AddressOf ActionOn_Edit5_GotFocus
            AddHandler .Edit6.GotFocus, AddressOf ActionOn_Edit6_GotFocus
            AddHandler .Edit7.GotFocus, AddressOf ActionOn_Edit7_GotFocus
            AddHandler .Edit8.GotFocus, AddressOf ActionOn_Edit8_GotFocus
            AddHandler .Edit9.GotFocus, AddressOf ActionOn_Edit9_GotFocus
            AddHandler .Edit10.GotFocus, AddressOf ActionOn_Edit10_GotFocus
            AddHandler .Edit11.GotFocus, AddressOf ActionOn_Edit11_GotFocus
            AddHandler .Edit12.GotFocus, AddressOf ActionOn_Edit12_GotFocus
            AddHandler .Edit13.GotFocus, AddressOf ActionOn_Edit13_GotFocus
            AddHandler .Edit14.GotFocus, AddressOf ActionOn_Edit14_GotFocus
            AddHandler .Edit15.GotFocus, AddressOf ActionOn_Edit15_GotFocus
            AddHandler .Edit16.GotFocus, AddressOf ActionOn_Edit16_GotFocus

            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
        End With 'oVision

    End Sub

    'Private Sub formApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles formApply.Click
    'Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
    'Friend Sub ActionOnApplyClick(ByVal e As System.EventArgs)
    '    daVisiInfo.Update(dsVisiInfo)
    'End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Friend Sub ActionOnOkClick(ByVal sender As System.Object, ByVal e As System.EventArgs)
        If HoldEdit1 <> oVision.Edit1.Text Or HoldEdit2 <> oVision.Edit2.Text Or HoldEdit3 <> oVision.Edit3.Text Or HoldEdit4 <> oVision.Edit4.Text Or HoldEdit5 <> oVision.Edit5.Text Or HoldEdit6 <> oVision.Edit6.Text Or HoldEdit7 <> oVision.Edit7.Text Or HoldEdit8 <> oVision.Edit8.Text Or HoldEdit9 <> oVision.Edit9.Text Or HoldEdit10 <> oVision.Edit10.Text Or HoldEdit11 <> oVision.Edit11.Text Or HoldEdit12 <> oVision.Edit12.Text Or HoldEdit13 <> oVision.Edit13.Text Or HoldEdit14 <> oVision.Edit14.Text Or HoldEdit15 <> oVision.Edit15.Text Or HoldEdit16 <> oVision.Edit16.Text Then
            Dim Uptext As String
            Uptext = " UPDATE Clients set homepresnt='" & oVision.Edit1.Text.Trim & "'"
            Uptext = Uptext & ", homevision='" & oVision.Edit2.Text.Trim & "',"
            Uptext = Uptext & " workpresnt='" & oVision.Edit3.Text.Trim & "',"
            Uptext = Uptext & " workvision='" & oVision.Edit4.Text.Trim & "',"
            Uptext = Uptext & " palspresnt='" & oVision.Edit5.Text.Trim & "',"
            Uptext = Uptext & " palsvision='" & oVision.Edit6.Text.Trim & "',"
            Uptext = Uptext & " funpresnt='" & oVision.Edit7.Text.Trim & "',"
            Uptext = Uptext & " funvision='" & oVision.Edit8.Text.Trim & "',"
            Uptext = Uptext & " lernpresnt='" & oVision.Edit9.Text.Trim & "',"
            Uptext = Uptext & " lernvision='" & oVision.Edit10.Text.Trim & "',"
            Uptext = Uptext & " othrpresnt='" & oVision.Edit11.Text.Trim & "',"
            Uptext = Uptext & " othrvision='" & oVision.Edit11.Text.Trim & "',"
            Uptext = Uptext & " oth2presnt='" & oVision.Edit12.Text.Trim & "',"
            Uptext = Uptext & " oth2vision='" & oVision.Edit13.Text.Trim & "',"
            Uptext = Uptext & "  oth3presnt='" & oVision.Edit14.Text.Trim & "',"
            Uptext = Uptext & " oth3vision ='" & oVision.Edit16.Text.Trim & "',"
            Uptext = Uptext & " where client_key = " & openclikey.ToString.Trim
            daVisiInfo.UpdateCommand.CommandText = Uptext
            daVisiInfo.Update(dsVisiInfo)

        End If
        'MyBase.OnOkClick(e)
    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'MyBase.OnCancelClick(e)
    End Sub

    Private Sub ActionOn_Edit2_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'dsVisiInfo.Tables(0).Columns(1).value = oVision.Edit2.Text

    End Sub

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oVision
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
        End With 'oCliScres
    End Sub

    Private Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit3.Text
            ControlBeingChecked = .Edit3
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit4.Text
            ControlBeingChecked = .Edit4
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit5.Text
            ControlBeingChecked = .Edit5
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit6.Text
            ControlBeingChecked = .Edit6
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit7.Text
            ControlBeingChecked = .Edit7
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit8.Text
            ControlBeingChecked = .Edit8
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit9_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit9.Text
            ControlBeingChecked = .Edit9
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit10_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit10.Text
            ControlBeingChecked = .Edit10
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit11_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit11.Text
            ControlBeingChecked = .Edit11
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit12_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit12.Text
            ControlBeingChecked = .Edit12
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit13_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit13.Text
            ControlBeingChecked = .Edit13
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit14_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit14.Text
            ControlBeingChecked = .Edit14
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit15_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit15.Text
            ControlBeingChecked = .Edit15
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

    Private Sub ActionOn_Edit16_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oVision
            TextToCheck = .Edit16.Text
            ControlBeingChecked = .Edit16
            .btnSpellChkr.Enabled = True
        End With 'oVision
    End Sub

End Class
