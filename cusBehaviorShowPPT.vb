Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorShowPPT

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oShowPPT As cntShowPPT

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnShowPPT_Load(ByRef oCtrl As cntShowPPT, ByRef oForm As PPSDotNet.Form1)

        oShowPPT = oCtrl
        oMainForm = oForm

        With oShowPPT
            .Visible = True

        End With 'oShowPPT

    End Sub 'ActionOnShowPPT_Load


End Class
