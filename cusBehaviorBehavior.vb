Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorBehavior
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oBehavior As cntBehavior

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnBehavior_Load(ByRef oCtrl As cntBehavior, ByRef oForm As PPSDotNet.Form1)

        oBehavior = oCtrl
        oMainForm = oForm

        With oBehavior
            .Visible = True

        End With 'oBehavior

    End Sub 'ActionOnBehavior_Load
End Class
