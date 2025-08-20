Public Class TransferResp2

    Private Sub transferresp2_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Me.Button1.Text = "Just this objective"
        Me.Button2.Text = "Just this " + refertocli + "'s objectives"
        Me.Button3.Text = "Entire Caseload"
        Me.Button4.Text = "Cancel"
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        TrainObjForm.just = True
        TrainObjForm.entire = False
        TrainObjForm.justthis = False
        Me.Close()
    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        TrainObjForm.justthis = True
        TrainObjForm.entire = False
        TrainObjForm.just = False
        Me.Close()

    End Sub

    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click
        TrainObjForm.entire = True
        TrainObjForm.justthis = False
        TrainObjForm.just = False
        Me.Close()

    End Sub

    Private Sub Button4_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button4.Click
        TrainObjForm.just = False
        TrainObjForm.entire = False
        TrainObjForm.justthis = False
        Me.Close()
    End Sub
End Class