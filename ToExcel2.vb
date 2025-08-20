Imports System.Data.SqlClient
Imports System.IO
Imports System.Reflection
Public Class ToExcel2

    'Variables for DataGrid g1 - SubRepo
    Public g1_ButtonCount As Integer
    Public has_g1_Insert As Boolean = True
    Public has_g1_Edit As Boolean = True
    Public has_g1_Delete As Boolean = True
    Public has_g1_Options As Boolean = True
    Public has_g1_Custom As Boolean = False
    'Public da_SubRepo As New OdbcDataAdapter
    'Public ds_SubRepo As New DataSet
    Private SubRepo_Connection As New SqlConnection(strconn)
    Private SubRepo_Cmd As SQLCommand
    Dim SubRepo_Trans As SqlTransaction
    Public SubRepo_TransCommitted As Boolean

    Private Sub BindingSource1_CurrentChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BindingSource1.CurrentChanged

    End Sub

    Private Sub ToExcel2_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'TODO: This line of code loads data into the 'ToExcelSubRepo1.subrepo' table. You can move, or remove it, as needed.
        'Me.SubrepoTableAdapter.Fill(Me.ToExcelSubRepo1.subrepo)

    End Sub
    Private Sub LoadSubRepoData()
        If SubRepo_TransCommitted Then
            Get_SubRepo_Connection()
            SubRepo_Trans = SubRepo_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            SubRepo_Cmd.Transaction = SubRepo_Trans
            SubRepo_TransCommitted = False
        End If

        '0. descriptio, 
        '1. query, 
        '2. startcell, 
        '3. templatefilename, 
        '4. outputt, 
        '5. subrepo_key()
        Dim tq As String
        tq = "select descriptio, query, startcell, templatefilename, outputt, subrepo_key from subrepo where method='excel'"
        Try
            Dim adp As New ToExcelSubRepoTableAdapters.subrepoTableAdapter
            adp.Connection = SubRepo_Connection
            adp.Fill(Me.ToExcelSubRepo1.subrepo)
            'Me.SubrepoTableAdapter.Fill(Me.ToExcelSubRepo1.subrepo)
            SubRepo_Cmd.CommandText = tq
            Me.ToExcelSubRepo1.

            da_SubRepo.SelectCommand = SubRepo_Cmd
            'Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_SubRepo)
            Me.SubrepoTableAdapter.Fill(Me.ToExcelSubRepo1.subrepo)
        Catch ex As Exception
            MsgBox("Unable to populate SubRepo Dataset : " + ex.Message)
        End Try
    End Sub
    Private Function Get_SubRepo_Connection() As SqlConnection
        Try
            SubRepo_Connection.Open()
            SubRepo_Cmd = New SQLCommand 'SubRepo_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for SubRepo table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SubRepo_Connection
    End Function

End Class