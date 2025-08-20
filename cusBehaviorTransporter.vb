Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorTransporter

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oTransporter As cntTransporter

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnTransporter_Load(ByRef oCtrl As cntTransporter, ByRef oForm As PPSDotNet.Form1)

        oTransporter = oCtrl
        oMainForm = oForm

        With oTransporter
            .Visible = True

        End With 'oTransporter

    End Sub 'ActionOnTransporter_Load
End Class
