Public Class cntProviders
    Friend WithEvents ProviderClass As PPSmain.cusBehaviorProviders

    Public Sub SetReference(ByRef sender As cusBehaviorProviders)
        ProviderClass = sender
    End Sub

End Class
