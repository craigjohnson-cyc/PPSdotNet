Public Class cntShowPPT
    Friend WithEvents ShowPPTClass As PPSmain.cusBehaviorShowPPT

    Public Sub SetReference(ByRef sender As cusBehaviorShowPPT)
        ShowPPTClass = sender
    End Sub
End Class
