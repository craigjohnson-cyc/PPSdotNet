Public Class FromContacts
    Public Structure struContacts
        Public ContactName As String
        '  0. contact, 
        Public address As String
        Public address2 As String
        Public city As String
        Public state As String
        Public zip As String
        Public ssn As String
        Public guardian As String
        Public emergency As String
        Public hphone As String
        Public wphone As String
        Public relation As String
        Public dob As String
        Public notes As String
        Public nxtofkin As Boolean
        Public pager As String
        Public client_key As Integer
        Public cellphone As String
        Public email As String
        Public contactmethod As String
        Public gdntypedesc As String
        Public gdnapptdate As DateTime
        Public selseqno As String
        Public gdntype As String
        Public gdnexpdate As DateTime
        Public ContactKey As Integer
    End Structure
    Public ContactsList(0) As struContacts

    Private Sub FromContacts_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'dimension me.allcontacts[alen(cliscresform.pageframe1.page10.gsel3.dataray,1),alen(cliscresform.pageframe1.page10.gsel3.dataray,2)]
        'acopy(CliScresForm.pageframe1.page10.gsel3.dataray, me.allcontacts)
        ReDim ContactsList(PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows.Count - 1)
        Dim z As Integer
        For z = 0 To ContactsList.GetUpperBound(0)
            ContactsList(z).ContactName = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(0)
            ContactsList(z).address = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(1)
            ContactsList(z).address2 = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(2)
            ContactsList(z).city = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(3)
            ContactsList(z).state = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(4)
            ContactsList(z).zip = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(5)
            ContactsList(z).ssn = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(6)
            ContactsList(z).guardian = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(7)
            ContactsList(z).emergency = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(8)
            ContactsList(z).hphone = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(9)
            ContactsList(z).wphone = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(10)
            ContactsList(z).relation = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(11)
            ContactsList(z).dob = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(12)
            ContactsList(z).notes = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(13)
            ContactsList(z).nxtofkin = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(14)
            ContactsList(z).pager = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(15)
            ContactsList(z).client_key = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(16)
            ContactsList(z).cellphone = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(17)
            ContactsList(z).email = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(18)
            ContactsList(z).contactmethod = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(19)
            ContactsList(z).gdntypedesc = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(20)
            ContactsList(z).gdnapptdate = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(21)
            ContactsList(z).selseqno = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(22)
            ContactsList(z).gdntype = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(23)
            ContactsList(z).gdnexpdate = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(24)
            ContactsList(z).ContactKey = PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Rows(z)(PPSmain.cusBehaviorCliScres.ds_Contacts.Tables(0).Columns.Count - 1)
            Me.ListBox1.Items.Add(ContactsList(z).ContactName)
        Next
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        'TeamMbr - Cliscres DataGrid4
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

        'Contacts - Cliscres DataGrid3
        '  0. contact, 
        '  1. address
        '  2. address2, 
        '  3. city, 
        '  4. state, 
        '  5. zip, 
        '  6. ssn, 
        '  7. guardian, 
        '  8. emergency, 
        '  9. hphone, 
        ' 10. wphone, 
        ' 11. relation, 
        ' 12. dob, 
        ' 13. notes, 
        ' 14. nxtofkin, 
        ' 15. pager, 
        ' 16. client_key,
        ' 17. cellphone,
        ' 18. email,
        ' 19. contactmethod,
        ' 20. gdntypedesc,
        ' 21. gdnapptdate,
        ' 22. selseqno,
        ' 23. gdntype,
        ' 24. gdnexpdate,
        ' 25. contac_key
        If Me.ListBox1.SelectedIndex >= 0 Then
            'With ContactsForm.pageframe1.page11.gsel4 'TeamMbr
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(0) = ContactsList(Me.ListBox1.SelectedIndex).ContactName
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(1) = ContactsList(Me.ListBox1.SelectedIndex).ContactName
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(2) = ""
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(3) = ""
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(4) = ""
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(5) = ContactsList(Me.ListBox1.SelectedIndex).relation
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(6) = ContactsList(Me.ListBox1.SelectedIndex).address
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(7) = ContactsList(Me.ListBox1.SelectedIndex).address2
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(8) = ContactsList(Me.ListBox1.SelectedIndex).city
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(9) = ContactsList(Me.ListBox1.SelectedIndex).state
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(10) = ContactsList(Me.ListBox1.SelectedIndex).zip
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(11) = ContactsList(Me.ListBox1.SelectedIndex).hphone
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(12) = False
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(13) = 0
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(14) = ContactsList(Me.ListBox1.SelectedIndex).ContactKey
            PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows(PPSmain.cusBehaviorCliScres.ds_TeamMbr.Tables(0).Rows.Count - 1)(15) = GetaKey("TEAMMEMB")
            'endwith()
            '        DoDefault()
            '        If Me.list1.listindex > 0 Then
            '            With ContactsForm.pageframe1.page11
            '                .role_Text.refresh()
            '                .address_Text.refresh()
            '                .address2_Text.refresh()
            '                .city_Text.refresh()
            '                .state_Combo.refresh()
            '                .zip_Text.refresh()
            '                .phone_Text.refresh()
            '                .isp_Check1.refresh()
            '                endwith()
            '  *select contact, address, address2, city, state, zip, hphone, relation, contac_key from contacts where client_key = "+ltrim(str(openclikey))+"order by fullname"

            '  *!*	"select substring(rtrim(contact)+space(35),1,35) as fullname, contact, last, first, middle, role, address, address2, city, state, zip,
            '  *!*	phone, otherimpor, client_key, team_key from teammemb where rtrim(last)=' ' and client_key="+trim(str(openclikey))+" union all select
            '  *!*	substring(rtrim(first) +' '+ rtrim(middle) +' '+ rtrim(last)+space(35),1,35) as fullname, contact, last, first, middle, role, address,
            '  *!*	address2, city, state, zip, phone, otherimpor, client_key, team_key from teammemb where rtrim(contact)=' '
            '  *!*	and client_key="+ltrim(str(openclikey))+"order by fullname"
            '                CliScresForm.pageframe1.page11.gsel4.BOK.Click()
            '  cliscresform.AlwaysOnTop=.t.
            'else
            '                CliScresForm.pageframe1.page11.gsel4.BCancel.Click()
            '  cliscresform.AlwaysOnTop=.t.
            'endif
            Me.Close()
        Else
            PPSmain.CliScres.g4_Cancel_click(sender, e)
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