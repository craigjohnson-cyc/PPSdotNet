
Public Class cntCliScres
    Friend WithEvents CliScresClass As PPSmain.cusBehaviorCliScres

    Public Sub SetReference(ByRef sender As cusBehaviorCliScres)
        CliScresClass = sender
    End Sub

    Private Sub Form1_Layout(ByVal sender As Object, ByVal e As System.Windows.Forms.LayoutEventArgs) Handles MyBase.Layout

        CliScresClass.ActionOnForm1_Layout(sender, e)

    End Sub
End Class

