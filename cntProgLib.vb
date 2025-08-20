Public Class cntProgLib
    Friend WithEvents ProgLibClass As PPSmain.cusBehaviorProgLib

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorProgLib)
        ProgLibClass = sender
    End Sub
End Class
