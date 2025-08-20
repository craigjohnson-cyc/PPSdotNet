Public Class cntBehaviorLib
    Friend WithEvents BehaviorLibClass As cusBehaviorBehavLib

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorBehavLib)
        BehaviorLibClass = sender
    End Sub
End Class
