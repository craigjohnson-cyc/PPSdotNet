Public Class ServObjSign

    Friend WithEvents cusBehaviorServObjSign As cusBehaviorServObjSign

    Private Sub ServObjSign_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorServObjSign.ActionOnServObjSign_Load(sender, e)

    End Sub

    Private Sub Command1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command1.Click

        cusBehaviorServObjSign.ActionOnCommand1_Click(sender, e)

    End Sub

    Private Sub Command2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command2.Click

        cusBehaviorServObjSign.ActionOnCommand2_Click(sender, e)

    End Sub
End Class
