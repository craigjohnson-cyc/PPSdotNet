Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorAIGraph

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAIGraph As cntAIGraph

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnAIGraph_Load(ByRef oCtrl As cntAIGraph, ByRef oForm As PPSDotNet.Form1)

        oAIGraph = oCtrl
        oMainForm = oForm

        With oAIGraph
            .Visible = True

        End With 'oAIGraph

    End Sub 'ActionOnAIGraph_Load

End Class
