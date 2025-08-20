Imports System.Data.Odbc
Imports System.IO
Public Class Vision
    Public origHeight As Integer
    Public origWidth As Integer
    Public MouseIsDown = 0
    Public oConnection As New OdbcConnection(strconn)
    'Public daVision As New OdbcDataAdapter
    'Public dsVision As New DataSet
    Public Shared key2use As Integer
    Dim daVisiInfo As New OdbcDataAdapter
    Dim dsVisiInfo As New DataSet
    Public SqlDeleteCommand1 As New OdbcCommand
    Public SqlInsertCommand1 As New OdbcCommand
    Public SqlSelectCommand1 As New OdbcCommand
    Public SqlUpdateCommand1 As New OdbcCommand
    Public HoldEdit1, HoldEdit2, HoldEdit3, HoldEdit4, HoldEdit5, HoldEdit6, HoldEdit7, HoldEdit8, HoldEdit9, HoldEdit10, HoldEdit11, HoldEdit12, HoldEdit13, HoldEdit14, HoldEdit15, HoldEdit16 As String
    Public Shared reactivating = False
    Private Declare Auto Function SendMessage Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long


    Private Declare Auto Function SendMessageA Lib "user32" (ByVal hwnd As IntPtr, ByVal wMsg As IntPtr, ByVal wParam As IntPtr, ByVal lParam As IntPtr) As IntPtr
    Private Sub Vision_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Dim WM_SETREDRAW As Integer
        WM_SETREDRAW = 11 '0xB
        SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), IntPtr.Zero, IntPtr.Zero)
        origHeight = Me.Height
        origWidth = Me.Width
        Me.Text = "People - " & mkplural(openfirst.Trim) & " Vision for the Future"
        Me.Visible = False
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        VisionForm = Me
        VisionForm.Visible = False
        ResizeMe2(Me)
        SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), New IntPtr(1), IntPtr.Zero)
        VisionForm.Visible = True
        Dim daSysInfo As New OdbcDataAdapter
        Dim dsSysInfo As New DataSet
        Dim SysInfoQuery As String
        SysInfoQuery = "select visioname1,visioname2,visioname3,visioname4,visioname5,visioname6,visioname7,visioname8,sysinfo_key from sysinfo"
        Try
            oCmd.CommandText = SysInfoQuery
            daSysInfo.SelectCommand = oCmd
            daSysInfo.Fill(dsSysInfo, "Table")
        Catch ex As Exception
            MsgBox("Error: Unable to access SysInfo - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select SysInfo ")
        End Try
        Dim visioname1, visioname2, visioname3, visioname4, visioname5, visioname6, visioname7, visioname8 As String
        visioname1 = ""
        visioname2 = ""
        visioname3 = ""
        visioname4 = ""
        visioname5 = ""
        visioname6 = ""
        visioname7 = ""
        visioname8 = ""
        Dim SysInfoRow As DataRow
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
        Me.Home.Text = visioname1
        Me.Work.Text = visioname2
        Me.Friends.Text = visioname3
        Me.Fun.Text = visioname4
        Me.Learning.Text = visioname5
        Me.Other.Text = visioname6
        Me.Page7.Text = visioname7
        Me.Page8.Text = visioname8
        Me.Label1.Text = Me.Label1.Text & " " & visioname1
        Me.Label2.Text = Me.Label2.Text & " " & visioname1
        Me.Label3.Text = Me.Label3.Text & " " & visioname2
        Me.Label4.Text = Me.Label4.Text & " " & visioname2
        Me.Label5.Text = Me.Label5.Text & " " & visioname3
        Me.Label6.Text = Me.Label6.Text & " " & visioname3
        Me.Label7.Text = Me.Label7.Text & " " & visioname4
        Me.Label8.Text = Me.Label8.Text & " " & visioname4
        Me.Label9.Text = Me.Label9.Text & " " & visioname5
        Me.Label10.Text = Me.Label10.Text & " " & visioname5
        Me.Label11.Text = Me.Label11.Text & " " & visioname6
        Me.Label12.Text = Me.Label12.Text & " " & visioname6
        Me.Label13.Text = Me.Label13.Text & " " & visioname7
        Me.Label14.Text = Me.Label14.Text & " " & visioname7
        Me.Label15.Text = Me.Label15.Text & " " & visioname8
        Me.Label16.Text = Me.Label16.Text & " " & visioname8
        If "" = visioname8 And "" = visioname7 Then
            Me.TabControl1.Controls.Remove(Page7)
            Me.TabControl1.Controls.Remove(Page8)
            'Me.Page7.Visible = False
            'Me.Page8.Visible = False
            'Me.Page7.Enabled = False
            'Me.Page8.Enabled = False
        Else
            'Me.Page7.Visible = True
            'Me.Page7.Enabled = True
            Me.Label13.Text = Me.Label13.Text & " " & visioname7
            Me.Label14.Text = Me.Label14.Text & " " & visioname7
            If "" <> visioname8 Then
                'Me.Page8.Visible = True
                'Me.Page8.Enabled = True
                Me.Label15.Text = Me.Label15.Text & " " & visioname8
                Me.Label16.Text = Me.Label16.Text & " " & visioname8
            Else
                Me.TabControl1.Controls.Remove(Page8)
            End If
        End If
        If VisiPage = "Home" Then
            TabControl1.SelectedIndex = 0
        ElseIf VisiPage = "Work" Then
            TabControl1.SelectedIndex = 1
        ElseIf VisiPage = "Friends" Then
            TabControl1.SelectedIndex = 2
        ElseIf VisiPage = "Fun" Then
            TabControl1.SelectedIndex = 3
        ElseIf VisiPage = "Learning" Then
            TabControl1.SelectedIndex = 4
        ElseIf VisiPage = "Other" Then
            TabControl1.SelectedIndex = 5
        Else
            TabControl1.SelectedIndex = 0
        End If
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
            MsgBox("Error: Unable to access client - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Client ")
        End Try
        Dim VisiInfoRow As DataRow
        If dsVisiInfo.Tables("Table").Rows.Count > 0 Then
            For Each VisiInfoRow In dsVisiInfo.Tables("Table").Rows
                Me.Edit1.Text = VisiInfoRow("homepresnt").ToString.Trim
                Me.Edit2.Text = VisiInfoRow("homevision").ToString.Trim
                Me.Edit3.Text = VisiInfoRow("workpresnt").ToString.Trim
                Me.Edit4.Text = VisiInfoRow("workvision").ToString.Trim
                Me.Edit5.Text = VisiInfoRow("palspresnt").ToString.Trim
                Me.Edit6.Text = VisiInfoRow("palsvision").ToString.Trim
                Me.Edit7.Text = VisiInfoRow("funpresnt").ToString.Trim
                Me.Edit8.Text = VisiInfoRow("funvision").ToString.Trim
                Me.Edit9.Text = VisiInfoRow("lernpresnt").ToString.Trim
                Me.Edit10.Text = VisiInfoRow("lernvision").ToString.Trim
                Me.Edit11.Text = VisiInfoRow("othrpresnt").ToString.Trim
                Me.Edit12.Text = VisiInfoRow("othrvision").ToString.Trim
                Me.Edit13.Text = VisiInfoRow("oth2presnt").ToString.Trim
                Me.Edit14.Text = VisiInfoRow("oth2vision").ToString.Trim
                Me.Edit15.Text = VisiInfoRow("oth3presnt").ToString.Trim
                Me.Edit16.Text = VisiInfoRow("oth3vision").ToString.Trim
            Next
        End If
        Dim Uptext, Valstr As String
        Uptext = "update clients set "
        Dim z As Integer
        Dim fieldray(dsVisiInfo.Tables(0).Columns.Count) As String
        Dim Nopost(dsVisiInfo.Tables(0).Columns.Count) As Boolean
        Dim postedfields = dsVisiInfo.Tables(0).Columns.Count
        Dim mapray(dsVisiInfo.Tables(0).Columns.Count) As System.Data.Common.DataColumnMapping
        Dim yyy = 0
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
                daVisiInfo.UpdateCommand.Parameters.Add(New System.Data.ODBC.OdbcParameter("@" & fieldray(z), mytype))
                daVisiInfo.UpdateCommand.Parameters(z).SourceColumn = fieldray(z)
            End If
        Next
        Me.Edit1.DataBindings.Add("Text", dsVisiInfo, "table.homepresnt")
        Me.Edit2.DataBindings.Add("Text", dsVisiInfo, "table.homevision")
        Me.Edit3.DataBindings.Add("Text", dsVisiInfo, "table.workpresnt")
        Me.Edit4.DataBindings.Add("Text", dsVisiInfo, "table.workvision")
        Me.Edit5.DataBindings.Add("Text", dsVisiInfo, "table.palspresnt")
        Me.Edit6.DataBindings.Add("Text", dsVisiInfo, "table.palsvision")
        Me.Edit7.DataBindings.Add("Text", dsVisiInfo, "table.funpresnt")
        Me.Edit8.DataBindings.Add("Text", dsVisiInfo, "table.funvision")
        Me.Edit9.DataBindings.Add("Text", dsVisiInfo, "table.lernpresnt")
        Me.Edit10.DataBindings.Add("Text", dsVisiInfo, "table.lernvision")
        Me.Edit11.DataBindings.Add("Text", dsVisiInfo, "table.othrpresnt")
        Me.Edit12.DataBindings.Add("Text", dsVisiInfo, "table.othrvision")
        Me.Edit13.DataBindings.Add("Text", dsVisiInfo, "table.oth2presnt")
        Me.Edit14.DataBindings.Add("Text", dsVisiInfo, "table.oth2vision")
        Me.Edit15.DataBindings.Add("Text", dsVisiInfo, "table.oth3presnt")
        Me.Edit16.DataBindings.Add("Text", dsVisiInfo, "table.oth3vision")

        HoldEdit1 = Me.Edit1.Text
        HoldEdit2 = Me.Edit2.Text
        HoldEdit3 = Me.Edit3.Text
        HoldEdit4 = Me.Edit4.Text
        HoldEdit5 = Me.Edit5.Text
        HoldEdit6 = Me.Edit6.Text
        HoldEdit7 = Me.Edit7.Text
        HoldEdit8 = Me.Edit8.Text
        HoldEdit9 = Me.Edit9.Text
        HoldEdit10 = Me.Edit10.Text
        HoldEdit11 = Me.Edit11.Text
        HoldEdit12 = Me.Edit12.Text
        HoldEdit13 = Me.Edit13.Text
        HoldEdit14 = Me.Edit14.Text
        HoldEdit15 = Me.Edit15.Text
        HoldEdit16 = Me.Edit16.Text
        Me.Visible = True
        MyBase.btnSpellChkr.Enabled = False
        'End Sub
        'Private Sub Vision_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Activated
        'If reactivating = False Then
        If VisiPage = "Home" Then
            TabControl1.SelectedIndex = 0
            Me.Home.Focus()
            'KeyInfo.Focus()
        ElseIf VisiPage = "Work" Then
            TabControl1.SelectedIndex = 1
            Me.Edit4.Focus()
            'Health.Focus()
        ElseIf VisiPage = "Friends" Then
            TabControl1.SelectedIndex = 2
            Me.Work.Focus()
            'Behavior.Focus()
        ElseIf VisiPage = "Fun" Then
            TabControl1.SelectedIndex = 3
            Me.Fun.Focus()
            'Skills.Focus()
        ElseIf VisiPage = "Learning" Then
            TabControl1.SelectedIndex = 4
            Me.Learning.Focus()
            'SocialWrk.Focus()
        ElseIf VisiPage = "Other" Then
            TabControl1.SelectedIndex = 5
            Me.Other.Focus()
            'dsm4Diag.Focus()
        Else
            TabControl1.SelectedIndex = 0
            Me.Home.Focus()
            'KeyInfo.Focus()
        End If
        reactivating = True
        'End If
    End Sub


    'Private Sub formApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles formApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        daVisiInfo.Update(dsVisiInfo)
    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        If HoldEdit1 <> Me.Edit1.Text Or HoldEdit2 <> Me.Edit2.Text Or HoldEdit3 <> Me.Edit3.Text Or HoldEdit4 <> Me.Edit4.Text Or HoldEdit5 <> Me.Edit5.Text Or HoldEdit6 <> Me.Edit6.Text Or HoldEdit7 <> Me.Edit7.Text Or HoldEdit8 <> Me.Edit8.Text Or HoldEdit9 <> Me.Edit9.Text Or HoldEdit10 <> Me.Edit10.Text Or HoldEdit11 <> Me.Edit11.Text Or HoldEdit12 <> Me.Edit12.Text Or HoldEdit13 <> Me.Edit13.Text Or HoldEdit14 <> Me.Edit14.Text Or HoldEdit15 <> Me.Edit15.Text Or HoldEdit16 <> Me.Edit16.Text Then
            Dim Uptext As String
            Uptext = " UPDATE Clients set homepresnt='" & Me.Edit1.Text.Trim & "'"
            Uptext = Uptext & ", homevision='" & Me.Edit2.Text.Trim & "',"
            Uptext = Uptext & " workpresnt='" & Me.Edit3.Text.Trim & "',"
            Uptext = Uptext & " workvision='" & Me.Edit4.Text.Trim & "',"
            Uptext = Uptext & " palspresnt='" & Me.Edit5.Text.Trim & "',"
            Uptext = Uptext & " palsvision='" & Me.Edit6.Text.Trim & "',"
            Uptext = Uptext & " funpresnt='" & Me.Edit7.Text.Trim & "',"
            Uptext = Uptext & " funvision='" & Me.Edit8.Text.Trim & "',"
            Uptext = Uptext & " lernpresnt='" & Me.Edit9.Text.Trim & "',"
            Uptext = Uptext & " lernvision='" & Me.Edit10.Text.Trim & "',"
            Uptext = Uptext & " othrpresnt='" & Me.Edit11.Text.Trim & "',"
            Uptext = Uptext & " othrvision='" & Me.Edit11.Text.Trim & "',"
            Uptext = Uptext & " oth2presnt='" & Me.Edit12.Text.Trim & "',"
            Uptext = Uptext & " oth2vision='" & Me.Edit13.Text.Trim & "',"
            Uptext = Uptext & "  oth3presnt='" & Me.Edit14.Text.Trim & "',"
            Uptext = Uptext & " oth3vision ='" & Me.Edit16.Text.Trim & "',"
            Uptext = Uptext & " where client_key = " & openclikey.ToString.Trim
            daVisiInfo.UpdateCommand.CommandText = Uptext
            daVisiInfo.Update(dsVisiInfo)

        End If
        MyBase.OnOkClick(e)
    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
        MyBase.OnCancelClick(e)
    End Sub

    Private Sub Edit2_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Edit2.TextChanged
        'dsVisiInfo.Tables(0).Columns(1).value = Me.Edit2.Text

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus
        TextToCheck = Me.Edit1.Text
        ControlBeingChecked = Me.Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit2.GotFocus
        TextToCheck = Me.Edit2.Text
        ControlBeingChecked = Me.Edit2
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit3.GotFocus
        TextToCheck = Me.Edit3.Text
        ControlBeingChecked = Me.Edit3
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit4.GotFocus
        TextToCheck = Me.Edit4.Text
        ControlBeingChecked = Me.Edit4
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit5.GotFocus
        TextToCheck = Me.Edit5.Text
        ControlBeingChecked = Me.Edit5
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit6.GotFocus
        TextToCheck = Me.Edit6.Text
        ControlBeingChecked = Me.Edit6
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit7.GotFocus
        TextToCheck = Me.Edit7.Text
        ControlBeingChecked = Me.Edit7
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit8.GotFocus
        TextToCheck = Me.Edit8.Text
        ControlBeingChecked = Me.Edit8
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit9_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit9.GotFocus
        TextToCheck = Me.Edit9.Text
        ControlBeingChecked = Me.Edit9
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit10_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit10.GotFocus
        TextToCheck = Me.Edit10.Text
        ControlBeingChecked = Me.Edit10
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit11_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit11.GotFocus
        TextToCheck = Me.Edit11.Text
        ControlBeingChecked = Me.Edit11
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit12_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit12.GotFocus
        TextToCheck = Me.Edit12.Text
        ControlBeingChecked = Me.Edit12
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit13_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit13.GotFocus
        TextToCheck = Me.Edit13.Text
        ControlBeingChecked = Me.Edit13
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit14_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit14.GotFocus
        TextToCheck = Me.Edit14.Text
        ControlBeingChecked = Me.Edit14
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit15_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit15.GotFocus
        TextToCheck = Me.Edit15.Text
        ControlBeingChecked = Me.Edit15
        MyBase.btnSpellChkr.Enabled = True
    End Sub

    Private Sub Edit16_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit16.GotFocus
        TextToCheck = Me.Edit16.Text
        ControlBeingChecked = Me.Edit16
        MyBase.btnSpellChkr.Enabled = True
    End Sub
End Class
