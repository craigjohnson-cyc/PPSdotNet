Public Class cusBehaviorAddTeamMemb

    Friend AddTeamMembForm As Windows.Forms.Form

    Friend Sub ActionOnLoad()
        AddTeamMembForm = PPSmain.AddTeamMemb
    End Sub
    Friend Sub ActionOnButton1_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        Dim FromContactsForm As New FromContacts
        AddTeamMembForm.Visible = False
        FromContactsForm.ShowDialog()
        'Me.Close()
    End Sub

    Friend Sub ActionOnButton2_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        Dim FromStaffForm As New FromStaff
        AddTeamMembForm.Visible = False
        FromStaffForm.ShowDialog()
        'Me.Close()
    End Sub
End Class
