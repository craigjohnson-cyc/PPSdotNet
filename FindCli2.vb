Imports System.IO
Public Class FindCli2

    Public origHeight As Integer = Me.Height
    Public origWidth As Integer = Me.Width

    Friend WithEvents cusBehaviorFindCli As PPSmain.cusBehaviorFindCli

    Friend Sub SetBehaviorReference(ByVal oClass As cusBehaviorFindCli)
        cusBehaviorFindCli = oClass
    End Sub

    Private Sub FindCli2_Load _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs) _
             Handles MyBase.Load

        'cusBehaviorFindCli.ActionOnLoad()

    End Sub
End Class