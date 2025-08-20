Public Class cntChangePassWord
    Friend WithEvents ChangePWClass As PPSmain.cusBehaviorChangePW

    Public Sub SetReference(ByRef sender As cusBehaviorChangePW)
        ChangePWClass = sender
    End Sub
End Class
