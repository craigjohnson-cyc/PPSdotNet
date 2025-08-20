Public Class cntServObj
    Friend WithEvents ServObjClass As PPSmain.cusBehaviorServObj

    Public Sub SetReference(ByRef sender As cusBehaviorServObj)
        ServObjClass = sender
    End Sub
End Class
