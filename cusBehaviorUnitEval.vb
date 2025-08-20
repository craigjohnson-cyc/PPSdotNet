Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorUnitEval
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oUnitEval As cntUnitEval

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnUnitEval_Load(ByRef oCtrl As cntUnitEval, ByRef oForm As PPSDotNet.Form1)

        oUnitEval = oCtrl
        oMainForm = oForm

        With oUnitEval
            .Visible = True

        End With 'oUnitEval

    End Sub 'ActionOnUnitEval_Load
End Class
