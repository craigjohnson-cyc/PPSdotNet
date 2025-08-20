Public Class cntVision
    Friend WithEvents VisionClass As PPSmain.cusBehaviorVision

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorVision)
        VisionClass = sender
    End Sub

    'Private Sub Form1_Layout(ByVal sender As Object, ByVal e As System.Windows.Forms.LayoutEventArgs) Handles MyBase.Layout

    '    VisionClass.ActionOnForm1_Layout(sender, e)

    'End Sub

    Friend Sub RemovePage7()
        Me.TabControl1.Controls.Remove(Page7)
    End Sub
    Friend Sub RemovePage8()
        Me.TabControl1.Controls.Remove(Page8)
    End Sub

    Friend Sub SelectTabPage(ByVal Idx As Integer)
        Me.TabControl1.SelectedIndex = Idx
    End Sub
End Class
