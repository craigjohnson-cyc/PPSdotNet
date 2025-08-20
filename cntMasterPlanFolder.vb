Public Class cntMasterPlanFolder

    Friend WithEvents MasterPlanFolderClass As PPSmain.cusBehaviorMasterPlanFolder

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorMasterPlanFolder)
        MasterPlanFolderClass = sender
    End Sub
End Class
