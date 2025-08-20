Public Class cntAboutPPS
    Friend WithEvents AboutPPSClass As PPSmain.cusBehaviorAboutPPS

    Public Sub SetReference(ByRef sender As cusBehaviorAboutPPS)
        AboutPPSClass = sender
    End Sub
End Class
