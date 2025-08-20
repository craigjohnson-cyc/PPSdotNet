Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorExportBillClients

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oExportBillClients As cntExportBillClients

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnExportBillClients_Load(ByRef oCtrl As cntExportBillClients, ByRef oForm As PPSDotNet.Form1)

        oExportBillClients = oCtrl
        oMainForm = oForm

        With oExportBillClients
            .Visible = False

        End With 'oExportBillingP1

    End Sub 'ActionOnExportBillClients_Load


End Class
