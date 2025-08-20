Public Class cntToDoList
    Friend WithEvents ToDoListClass As PPSmain.cusBehaviorToDoList

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorToDoList)
        ToDoListClass = sender
    End Sub
End Class
