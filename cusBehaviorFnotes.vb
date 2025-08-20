Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorFnotes
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oFnotes As cntFnotes

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnFnotes_Load(ByRef oCtrl As cntFnotes, ByRef oForm As PPSDotNet.Form1)

        oFnotes = oCtrl
        oMainForm = oForm

        With oFnotes
            .Visible = True

        End With 'oFnotes

    End Sub 'ActionOnFnotes_Load
End Class
