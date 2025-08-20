Public Class cntSqlCommand
    Friend WithEvents SqlCommandClass As PPSmain.cusBehaviorSQLCommand

    Public Sub SetReference(ByRef sender As cusBehaviorSQLCommand)
        SqlCommandClass = sender
    End Sub
End Class
