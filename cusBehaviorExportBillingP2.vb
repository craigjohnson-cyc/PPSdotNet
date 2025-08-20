Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorExportBillingP2

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oExportBillingP2 As cntExportBillingP2

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnExportBillingP2_Load(ByRef oCtrl As cntExportBillingP2, ByRef oForm As PPSDotNet.Form1)

        oExportBillingP2 = oCtrl
        oMainForm = oForm

        With oExportBillingP2
            .Visible = False

        End With 'oExportBillingP2

    End Sub 'ActionOnExportBillingP2_Load

End Class
