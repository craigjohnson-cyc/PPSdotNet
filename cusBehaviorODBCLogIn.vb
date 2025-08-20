Imports System
Imports System.IO
Imports System.IO.IsolatedStorage
Imports System.Data.Odbc
Public Class cusBehaviorODBCLogIn

    Friend WithEvents LogInForm As PPSmain.ODBCLogInForm

    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend InitialLayout = True
    Friend Shared ControlHeights
    Friend Shared ControlWidths
    Friend Shared ControlTops
    Friend Shared ControlLefts
    Friend Shared ControlFontSizes
    'Public Sub New()
    '    LogInForm = PPSmain.ODBCLogInForm
    'End Sub

    'Friend Sub ActionOnODBCLogInForm_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles LogInForm.Load
    Friend Sub ActionOnODBCLogInForm_Load() 'Handles LogInForm.Load

        LogInForm = New ODBCLogInForm

        With LogInForm
            'With PPSmain.ODBCLogInForm
            .Visible = False
            'origHeight = .Height
            'origWidth = .Width
            'Dim z As Integer
            'ReDim Preserve ControlHeights(.Controls.Count)
            'ReDim Preserve ControlWidths(.Controls.Count)
            'ReDim Preserve ControlTops(.Controls.Count)
            'ReDim Preserve ControlLefts(.Controls.Count)
            'ReDim Preserve ControlFontSizes(.Controls.Count)
            'For z = 0 To .Controls.Count - 1
            '    ControlHeights(z) = .Controls(z).Height
            '    ControlWidths(z) = .Controls(z).Width
            '    ControlTops(z) = .Controls(z).Top
            '    ControlLefts(z) = .Controls(z).Left
            '    Try
            '        ControlFontSizes(z) = .Controls(z).Font.Size
            '    Catch ex As Exception
            '        ControlFontSizes(z) = 0
            '    End Try
            'Next

            .odbcServerName = odbcservername
            Debug.Print(.TextBox1.Text)
            .TextBox1.Refresh()
            Debug.Print(.TextBox1.Text)
            .TextBox2.Text = odbcdatabase
            .TextBox3.Text = odbcusername
            .TextBox4.Text = loginpass

            If .TextBox1.Text.Trim = "" Then
                .TextBox1.Focus()
            ElseIf .TextBox2.Text.Trim = "" Then
                .TextBox2.Focus()
            ElseIf .TextBox3.Text.Trim = "" Then
                .TextBox3.Focus()
            ElseIf .TextBox4.Text.Trim = "" Then
                'Try
                .TextBox4.Focus()
                'Catch ex As Exception
                'End Try
            End If
            Debug.Print(.TextBox1.Text)
            .Refresh()
            Debug.Print(.TextBox1.Text)
            '.Visible = True
            '.Paint()
            'RaiseEvent Paint(LogInForm, e)
        End With 'LogInForm
        LogInForm.Visible = False
        LogInForm.ShowDialog()
    End Sub 'ActionOnODBCLogInForm_Load


    Friend Shadows Sub MouseDown(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
        Me.MouseIsDown = 1
        MouseDown(sender, ne)
    End Sub

    Friend Shadows Sub MouseUp(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
        Me.MouseIsDown = 0
        MouseDown(sender, ne)
    End Sub

    Friend Sub ActionOnTextBox1_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs)

        If e.KeyChar = Microsoft.VisualBasic.ChrW(13) Then
            System.Windows.Forms.SendKeys.Send(Chr(9))
        End If

    End Sub 'ActionOnTextBox1_KeyPress

    Friend Sub ActionOnTextBox2_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs)

        If e.KeyChar = Microsoft.VisualBasic.ChrW(13) Then
            System.Windows.Forms.SendKeys.Send(Chr(9))
        End If

    End Sub 'ActionOnTextBox2_KeyPress

    Friend Sub ActionOnTextBox3_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs)

        If e.KeyChar = Microsoft.VisualBasic.ChrW(13) Then
            System.Windows.Forms.SendKeys.Send(Chr(9))
        End If

    End Sub 'ActionOnTextBox3_KeyPress

    Friend Sub ActionOnTextBox4_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs)

        If e.KeyChar = Microsoft.VisualBasic.ChrW(13) Then
            System.Windows.Forms.SendKeys.Send(Chr(9))
        End If

    End Sub 'ActionOnTextBox4_KeyPress

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs, ByVal oLogInForm As PPSmain.ODBCLogInForm)

        oLogInForm.Visible = False
        Dim elog, inQuery As String
        Dim gotin, bailedpps, notmixed As Boolean
        '        Dim strconn As String
        Dim ret As Integer
        Dim dagotin As OdbcDataAdapter
        Dim dsgotin As DataSet
        Dim SysInfoRow As DataRow
        'odbcservername = LogInForm.TextBox1.Text.Trim
        'odbcdatabase = LogInForm.TextBox2.Text.Trim
        'odbcusername = LogInForm.TextBox3.Text.Trim
        'loginpass = LogInForm.TextBox4.Text.Trim
        odbcservername = oLogInForm.odbcServerName.Trim
        odbcdatabase = oLogInForm.odbcDataBase.Trim
        odbcusername = oLogInForm.odbcUserName.Trim
        loginpass = oLogInForm.odbcUserPW.Trim
        elog = "try me"
        gotin = False
        bailedpps = False
        Do While Not gotin '"" <> elog
            Try
                If loginpass.ToString.Trim.Length = 0 Then
                    strconn = "Driver={SQL Server};SERVER=" & odbcservername.Trim & ";DATABASE=" & odbcdatabase.Trim & ";UID=;PWD=;"
                Else
                    strconn = "Driver={SQL Server};SERVER=" & odbcservername.Trim & ";DATABASE=" & odbcdatabase.Trim & ";UID=" & odbcusername.Trim & ";PWD=" & loginpass.Trim
                End If
                Dim cnn As New OdbcConnection(strconn)
                cnn.Open()
                ret = 1
                elog = ""
                gotin = True
            Catch ex As Exception
                gotin = False
                ret = 2
                elog = "Error1: " & ex.Source & ": " & ex.Message
                'MsgBox("Error1: " & ex.Source & ": " & ex.message, MsgBoxStyle.OKCancel, "Connection Attempt 1")
                'clear(ex)
                Try
                    If loginpass.ToString.Trim.Length = 0 Then
                        strconn = "Driver={SQL Server};SERVER=" + Trim(odbcservername) + ";DATABASE=" + Trim(odbcdatabase) + ";UID=;PWD=;"
                    Else
                        strconn = "Driver={SQL Server};SERVER=" + Trim(odbcservername) + ";DATABASE=" + Trim(odbcdatabase) + ";UID=" + Trim(odbcusername) + ";PWD=" + Trim(loginpass) + ";"
                    End If
                    Dim cn2 As New OdbcConnection(strconn)
                    cn2.Open()
                    ret = 1
                    elog = ""
                    gotin = True
                Catch ex1 As Exception
                    gotin = False
                    ret = 2
                    elog = elog & "Error2: " & ex.Source & ": " & ex.Message
                    'MsgBox("Error2: " & ex.Source & ": " & ex.message, MsgBoxStyle.OKCancel, "Connection Attempt 1")
                    MsgBox("Your login has been denied.  Please have your system manager check your security level." + Chr(13) + ex.Message + Chr(13) + ex1.Message)
                    LogInForm.TextBox4.Focus()
                    'Me.Close()
                    bailpps = True
                    LogInForm.DialogResult = Windows.Forms.DialogResult.Retry
                    Exit Do

                    'Throw ex1

                End Try
            End Try
            If gotin And elog.Trim.Length = 0 Then
                If loginpass.ToString.Trim.Length = 0 Then
                    notmixed = True
                Else
                    notmixed = False
                End If
            End If
            If "" <> elog Then '&& .and. ""<>elog2
                ret = MsgBox(elog, MsgBoxStyle.OkCancel, "Login Failed")
                If ret = 2 Then
                    bailedpps = True
                    LogInForm.Close()
                    Exit Sub
                    'Else
                    '   Return
                End If
            End If
        Loop
        If gotin Then
            Dim oConn As New OdbcConnection(strconn)
            Dim oCmd As New OdbcCommand
            Dim daSysInfo As New OdbcDataAdapter
            Dim dsSysInfo As New DataSet
            Try
                oConn.Open()
                oCmd = oConn.CreateCommand
                oCmd.CommandText = "SELECT AGENCYNAME, KEEP_OPEN FROM SYSINFO"
                daSysInfo.SelectCommand = oCmd
                daSysInfo.Fill(dsSysInfo, "Sysinfo")
                oConn.Close()
            Catch ex As Exception
                MsgBox("Error: Unable to access SYSINFO. " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly, "Select from Sysinfo")
                KeepOpen = False
            End Try
            For Each SysInfoRow In dsSysInfo.Tables("SysInfo").Rows
                KeepOpen = SysInfoRow("KEEP_OPEN")
                AgencyName = SysInfoRow("AGENCYNAME").ToString.Trim
            Next
            Dim oStaffConn As New OdbcConnection(strconn)
            Dim StaffCmd As New OdbcCommand
            Dim daStaffData As New OdbcDataAdapter
            Dim dsStaffData As New DataSet
            Try
                oStaffConn.Open()
                StaffCmd = oStaffConn.CreateCommand
                StaffCmd.CommandText = "exec mystaffdata"
                daStaffData.SelectCommand = StaffCmd
                daStaffData.Fill(dsStaffData, "Staff")
                If dsStaffData.Tables("Staff").Rows.Count = 0 Then
                    Try
                        Dim StaffQuery As String
                        StaffQuery = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, llast, ffirst, middle, security, staff_key, location, mygroup, allrights, lastcli, viewpage1, viewpage2, viewpage3, viewpage4, viewpage5, viewpage7, viewpage8, viewvision from staff "
                        'StaffQuery = StaffQuery & "where upper(rtrim(username)) = '" + odbcusername.ToUpper + "'"
                        StaffQuery = StaffQuery & "where upper(rtrim(username)) = 'HABSOFT1\" + odbcusername.ToUpper + "'"
                        StaffCmd.CommandText = StaffQuery
                        daStaffData.SelectCommand = StaffCmd
                        daStaffData.Fill(dsStaffData, "Staff")
                        bailedpps = False
                    Catch ex2 As Exception
                        elog = ex2.ToString.Trim
                        MsgBox("Your login name was not found in the staff table.  Please contact your system administrator")
                        bailpps = True
                        Exit Sub
                    End Try
                End If
                bailedpps = False
            Catch ex As Exception
                Try
                    Dim odbcuname2 As String
                    odbcuname2 = odbcusername
                    Dim StaffQuery As String
                    StaffQuery = "select rtrim(llast)+', '+rtrim(ffirst)+' '+middle as staffull, llast, ffirst, middle, security, staff_key, location, mygroup, allrights, lastcli, viewpage1, viewpage2, viewpage3, viewpage4, viewpage5, viewpage7, viewpage8, viewvision from staff "
                    StaffQuery = StaffQuery & "where upper(rtrim(username)) = '" + odbcuname2.ToUpper + "'"
                    StaffCmd.CommandText = StaffQuery
                    daStaffData.SelectCommand = StaffCmd
                    daStaffData.Fill(dsStaffData, "Staff")
                    bailedpps = False
                Catch ex1 As Exception
                    elog = ex1.ToString.Trim
                    MsgBox("Your login name was not found in the staff table.  Please contact your system administrator")
                    bailpps = True
                    Exit Sub
                End Try
            End Try
            OtherCrap(dsStaffData, strconn)
            oStaffConn.Close()
            oLogInForm.DialogResult = Windows.Forms.DialogResult.OK
            'LogInForm.Close()
            oLogInForm.Visible = False
        End If

    End Sub 'ActionOnButton1_Click
    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Application.Exit()
    End Sub
    Private Sub OtherCrap(ByVal dsStaffData As DataSet, ByVal strconn As String)
        Dim StaffDataRow As DataRow
        For Each StaffDataRow In dsStaffData.Tables("Staff").Rows
            userlast = StaffDataRow("llast").ToString.Trim
            userfirst = StaffDataRow("ffirst").ToString.Trim
            usermiddle = StaffDataRow("middle").ToString.Trim
            userlevel = StaffDataRow("security")
            userloc = StaffDataRow("location").ToString.Trim
            usergroup = StaffDataRow("mygroup")
            userallrig = StaffDataRow("allrights")
            userstafky = StaffDataRow("staff_key")
            mviewpage1 = StaffDataRow("viewpage1")
            mviewpage2 = StaffDataRow("viewpage2")
            mviewpage3 = StaffDataRow("viewpage3")
            mviewpage4 = StaffDataRow("viewpage4")
            mviewpage5 = StaffDataRow("viewpage5")
            mviewpage7 = StaffDataRow("viewpage7")
            mviewpage8 = StaffDataRow("viewpage8")
            mviewvision = StaffDataRow("viewvision")
            openclikey = StaffDataRow("lastcli")

        Next
        If KeepOpen Then
            If StaffDataRow("lastcli") > 0 Then
                Dim oCliConn As New OdbcConnection(strconn)
                Dim CliCmd As New OdbcCommand
                Dim daClients As New OdbcDataAdapter
                Dim dsClients As New DataSet
                Dim oCliRow As DataRow
                Try
                    oCliConn.Open()
                    CliCmd = oCliConn.CreateCommand
                    CliCmd.CommandText = "select lname, fname, mname, clientno, picture, pictureext, client_key from clients where client_key = " & openclikey.ToString.TrimStart
                    daClients.SelectCommand = CliCmd
                    daClients.Fill(dsClients, "Clients")
                    oCliConn.Close()
                    If dsClients.Tables("Clients").Rows.Count > 0 Then
                        For Each oCliRow In dsClients.Tables("Clients").Rows
                            openlast = oCliRow("lname").ToString.Trim
                            openfirst = oCliRow("fname").ToString.Trim
                            openmiddle = oCliRow("mname").ToString.Trim
                            openclino = oCliRow("clientno").ToString.Trim
                            openclifname = openlast.Trim + " " + openfirst.Trim + IIf(openmiddle.Trim.Length > 0, ", " + openmiddle.Trim, "")
                        Next
                        Try
                            Dim oObjConn As New OdbcConnection(strconn)
                            Dim ObjCmd As New OdbcCommand
                            Dim daObjectv As New OdbcDataAdapter
                            Dim dsObjectv As New DataSet
                            Dim oObjRow As DataRow
                            Dim z As Integer
                            z = 0
                            oObjConn.Open()
                            ObjCmd = oObjConn.CreateCommand
                            ObjCmd.CommandText = "select objno, progtitle, obj_key from objectiv where client_key = " & openclikey.ToString.TrimStart
                            daObjectv.SelectCommand = ObjCmd
                            daObjectv.Fill(dsObjectv, "Objectv")
                            oObjConn.Close()
                            If dsObjectv.Tables("Objectv").Rows.Count > 0 Then
                                ReDim OpenObj(dsObjectv.Tables("Objectv").Rows.Count - 1)
                                For Each oObjRow In dsObjectv.Tables("Objectv").Rows
                                    OpenObj(z).OpenObjKey = oObjRow("obj_key")
                                    OpenObj(z).OpenObjNo = oObjRow("objno").ToString.Trim
                                    OpenObj(z).OpenObjName = oObjRow("progtitle").ToString.Trim
                                    z = z + 1
                                Next
                            Else
                                OpenObj(0).OpenObjKey = 0
                                OpenObj(0).OpenObjNo = ""
                                OpenObj(0).OpenObjName = ""
                            End If

                        Catch ex As Exception
                            MsgBox("Error1: " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkCancel, "Connection Attempt 1")

                        End Try
                    Else
                        OpenObj(0).OpenObjKey = 0
                        OpenObj(0).OpenObjNo = ""
                        OpenObj(0).OpenObjName = ""
                    End If
                Catch ex As Exception
                    MsgBox("Error1: " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkCancel, "Connection Attempt 1")

                End Try
                '    oStream = CreateObject("adodb.stream")
                '    oStream.Type = 1
                '    oStream.Open()
                '    oStream.Write(oClients.fields("picture"))
                '    tempname = "temp" + LTrim(Str(openclikey, 15))
                '    tempname = tempname + oClients.fields("pictureext").value
                '    If oStream.Size > 0 Then
                '        Erase (tempname)
                '        oStream.SaveToFile(tempname)
                '    End If
                '    openpicture = tempname
                'End If
                'If .not.oClients.eof Then
                '    oObjectiv.Close()
                '    oObjectiv = ""
                'End If
                'oClients.Close()
                'oClients = ""
            End If
        End If

    End Sub
 
    Friend Sub ActionOnODBCLogInForm_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles LogInForm.Activated

        If InitialLayout Then
            With LogInForm
                If .TextBox1.Text.Trim = "" Then
                    .TextBox1.Focus()
                ElseIf .TextBox2.Text.Trim = "" Then
                    .TextBox2.Focus()
                ElseIf .TextBox3.Text.Trim = "" Then
                    .TextBox3.Focus()
                ElseIf .TextBox4.Text.Trim = "" Then
                    .TextBox4.Focus()
                End If
                InitialLayout = False
            End With 'LogInForm
        End If
    End Sub 'ActionOnODBCLogInForm_Activated


End Class
