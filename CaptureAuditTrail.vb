Public Class CaptureAuditTrail

    Friend WithEvents cusBehaviorCaptureAuditTrail As cusBehaviorCaptureAuditTrail

    Private Sub CaptureAuditTrail_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorCaptureAuditTrail.ActionOnCaptureAuditTrail_Load(sender, e)

    End Sub
End Class
