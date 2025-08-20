Public Class cntAttend
    Friend WithEvents AttendClass As PPSmain.cusBehaviorAttend

    Public Sub SetReference(ByRef sender As cusBehaviorAttend)
        AttendClass = sender
    End Sub
End Class
