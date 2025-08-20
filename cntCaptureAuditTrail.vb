Public Class cntCaptureAuditTrail
    Friend WithEvents CaptureAuditTrailClass As PPSmain.cusBehaviorCaptureAuditTrail

    Public Sub SetReference(ByRef sender As cusBehaviorCaptureAuditTrail)
        CaptureAuditTrailClass = sender
    End Sub
End Class
