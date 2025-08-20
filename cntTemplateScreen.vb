Public Class cntTemplateScreen
    Friend WithEvents TemplateScreenClass As PPSmain.cusBehaviorTemplateScreen

    Public Sub SetReference(ByRef sender As cusBehaviorTemplateScreen)
        TemplateScreenClass = sender
    End Sub

End Class
