Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorCaptureAuditTrail

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oCaptureAuditTrail As cntCaptureAuditTrail

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnCaptureAuditTrail_Load(ByRef oCtrl As cntCaptureAuditTrail, ByRef oForm As PPSDotNet.Form1)

        oCaptureAuditTrail = oCtrl
        oMainForm = oForm

        With oCaptureAuditTrail
            .Visible = True

        End With 'oCaptureAuditTrail

    End Sub 'ActionOnCaptureAuditTrail_Load

End Class 'ActionOnCaptureAuditTrail_Load
