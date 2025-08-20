Public Class cntEventLog
    Friend WithEvents EventLogClass As PPSmain.cusBehaviorEventLog

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorEventLog)
        EventLogClass = sender
    End Sub

End Class
