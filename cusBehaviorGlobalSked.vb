Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorGlobalSked

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oGlobalSked As cntGlobalSked

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnGlobalSked_Load(ByRef oCtrl As cntGlobalSked, ByRef oForm As PPSDotNet.Form1)

        oGlobalSked = oCtrl
        oMainForm = oForm

        With oGlobalSked
            .Visible = True

        End With

    End Sub 'ActionOnGlobalSked_Load
End Class
