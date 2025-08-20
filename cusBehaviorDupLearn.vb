Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorDupLearn

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oDupLearn As cntDupLearn

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnDupLearn_Load(ByRef oCtrl As cntDupLearn, ByRef oForm As PPSDotNet.Form1)

        oDupLearn = oCtrl
        oMainForm = oForm

        With oDupLearn
            .Visible = True

        End With 'oDupLearn

    End Sub 'ActionOnDupLearn_Load

End Class
