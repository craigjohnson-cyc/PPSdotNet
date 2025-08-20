Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorExportBillingP1

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oExportBillingP1 As cntExportBillingP1

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnExportBillingP1_Load(ByRef oCtrl As cntExportBillingP1, ByRef oForm As PPSDotNet.Form1)

        oExportBillingP1 = oCtrl
        oMainForm = oForm

        With oExportBillingP1
            .Visible = True

        End With 'oExportBillingP1

    End Sub 'ActionOnExportBillingP1_Load

End Class
