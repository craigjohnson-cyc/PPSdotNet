Public Class cntAI
    Friend WithEvents AIClass As PPSmain.cusBehaviorAI

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorAI)
        AIClass = sender
    End Sub

End Class
