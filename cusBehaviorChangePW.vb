Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorChangePW

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oChangePW As cntChangePassWord

    'Data Adapters
    Friend daUsernames As New OdbcDataAdapter

    'Data Sets
    Friend dsUsernames As New DataSet

    'Connections
    Private oConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Friend UserNamesCmd As New OdbcCommand

    'ODBC Transactions

    'Transaction Flags

    Friend AStaffTable As New DataTable
    Private CMD_PASSWORD As String = ""

    Friend Sub ActionOnChangePW_Load(ByRef oCtrl As cntChangePassWord, ByRef oForm As PPSDotNet.Form1)

        oChangePW = oCtrl
        oMainForm = oForm

        With oChangePW
            .Visible = True

        End With 'oChangePW

    End Sub 'ActionOnChangePW_Load


End Class
