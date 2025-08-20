Imports System.Data.Odbc
Public Class FromStaff
    Public Structure struFStaff
        Public fullname As String
        Public contact As String
        Public last As String
        Public first As String
        Public middle As String
        Public position As String
        Public address As String
        Public address2 As String
        Public city As String
        Public state As String
        Public zip As String
        Public phone As String
        Public otherimpor As Boolean
        Public staff_key As Integer
        Public contac_key As Integer
        Public team_key As Integer
    End Structure
    Public FStaff(0) As struFStaff
    Public daStaff As New OdbcDataAdapter
    Public dsStaff As New DataSet
    Private oConnection As New OdbcConnection(strconn)
    Private oCmd As OdbcCommand
    Private Sub FromStaff_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Try
            oConnection.Open()
            oCmd = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim tq As String
        tq = "select substring(rtrim(ffirst) +' '+ rtrim(middle) +' '+ rtrim(llast)+space(35),1,35) as fullname,space(35) as contact,llast,ffirst,middle,positionn,address,address2,city,state,zip,phone,0 as otherimpor,"
        tq = tq + "staff_key,contac_key,team_key from staff order by llast,ffirst"
        Try
            oCmd.CommandText = tq
            daStaff.SelectCommand = oCmd
            daStaff.Fill(dsStaff, "Staff")
        Catch ex As Exception

        End Try
        If dsStaff.Tables(0).Rows.Count > 0 Then
            Dim z As Integer
            ReDim FStaff(dsStaff.Tables(0).Rows.Count - 1)
            For z = 0 To dsStaff.Tables(0).Rows.Count - 1
                FStaff(z).fullname = dsStaff.Tables(0).Rows(z)(0)
                FStaff(z).contact = dsStaff.Tables(0).Rows(z)(1)
                FStaff(z).last = dsStaff.Tables(0).Rows(z)(2)
                FStaff(z).first = dsStaff.Tables(0).Rows(z)(3)
                FStaff(z).middle = dsStaff.Tables(0).Rows(z)(4)
                FStaff(z).position = dsStaff.Tables(0).Rows(z)(5)
                FStaff(z).address = dsStaff.Tables(0).Rows(z)(6)
                FStaff(z).address2 = dsStaff.Tables(0).Rows(z)(7)
                FStaff(z).city = dsStaff.Tables(0).Rows(z)(8)
                FStaff(z).state = dsStaff.Tables(0).Rows(z)(9)
                FStaff(z).zip = dsStaff.Tables(0).Rows(z)(10)
                FStaff(z).phone = dsStaff.Tables(0).Rows(z)(11)
                FStaff(z).otherimpor = dsStaff.Tables(0).Rows(z)(12)
                FStaff(z).staff_key = dsStaff.Tables(0).Rows(z)(13)
                FStaff(z).contac_key = dsStaff.Tables(0).Rows(z)(14)
                FStaff(z).team_key = dsStaff.Tables(0).Rows(z)(15)
                Me.ListBox1.Items.Add(FStaff(z).fullname)
            Next
        End If
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        'With StafForm.pageframe1.page11.gsel4
        'fullname
        'contact
        'last
        'first
        'middle
        'position
        'address
        'address2
        'city 
        'state
        'zip
        'phone
        'otherimpor 
        'staff_key 
        'contac_key
        'team_key

        ' 0. substring(rtrim(contacts.contact)+space(35),1,35) as fullname,
        ' 1. contacts.contact,
        ' 2. space(16) as llast,
        ' 3. space(16) as ffirst,
        ' 4. space(16) as middle,
        ' 5. substring(contacts.relation+space(32),1,32) as role, 
        ' 6. Contacts.address, 
        ' 7. Contacts.address2,
        ' 8. contacts.city,
        ' 9. contacts.state,
        '10. contacts.zip,
        '11. contacts.hphone as phone,
        '12. otherimpor,
        '13. teammemb.staff_key,
        '14. teammemb.contac_key,
        '15. teammemb.team_key 
        If Me.ListBox1.SelectedIndex >= 0 Then
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(0) = FStaff(Me.ListBox1.SelectedIndex).fullname
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(1) = FStaff(Me.ListBox1.SelectedIndex).contact
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(2) = FStaff(Me.ListBox1.SelectedIndex).last
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(3) = FStaff(Me.ListBox1.SelectedIndex).first
            If FStaff(Me.ListBox1.SelectedIndex).middle.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(4) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(4) = FStaff(Me.ListBox1.SelectedIndex).middle
            End If
            If FStaff(Me.ListBox1.SelectedIndex).position.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(5) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(5) = FStaff(Me.ListBox1.SelectedIndex).position
            End If
            If FStaff(Me.ListBox1.SelectedIndex).address.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(6) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(6) = FStaff(Me.ListBox1.SelectedIndex).address
            End If
            If FStaff(Me.ListBox1.SelectedIndex).address2.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(7) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(7) = FStaff(Me.ListBox1.SelectedIndex).address2
            End If
            If FStaff(Me.ListBox1.SelectedIndex).fullname.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(8) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(8) = FStaff(Me.ListBox1.SelectedIndex).city
            End If
            If FStaff(Me.ListBox1.SelectedIndex).city.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(9) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(9) = FStaff(Me.ListBox1.SelectedIndex).state
            End If
            If FStaff(Me.ListBox1.SelectedIndex).zip.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(10) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(10) = FStaff(Me.ListBox1.SelectedIndex).zip
            End If
            If FStaff(Me.ListBox1.SelectedIndex).phone.Equals(System.DBNull.Value) Then
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(11) = ""
            Else
                PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(11) = FStaff(Me.ListBox1.SelectedIndex).phone
            End If
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(12) = False
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(13) = FStaff(Me.ListBox1.SelectedIndex).staff_key
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(14) = 0
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(15) = FStaff(Me.ListBox1.SelectedIndex).team_key
            'endwith()
            'DoDefault()
            'With StafForm.pageframe1.page11
            '    .role_Text.refresh()
            '    .address_Text.refresh()
            '    .address2_Text.refresh()
            '    .city_Text.refresh()
            '    .state_Combo.refresh()
            '    .zip_Text.refresh()
            '    .phone_Text.refresh()
            '    .isp_Check1.refresh()
            '    endwith()
            Me.Close()
        Else
            PPSmain.CliScres.g4_Cancel_Click(sender, e)
            Me.Close()
        End If
    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        PPSmain.CliScres.g4_Cancel_Click(sender, e)
        Me.Close()

    End Sub

    Protected Overrides Sub Finalize()
        PPSmain.AddTeamMemb.Close()
        MyBase.Finalize()
    End Sub
End Class