Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class secur2_insert
    Public roles() As String
    Public da_Roles As New OdbcDataAdapter
    Public ds_Roles As New DataSet
    Private Roles_Connection As New OdbcConnection(strconn)
    Private Roles_Cmd As OdbcCommand
    Dim Roles_Trans As OdbcTransaction
    Public Roles_TransCommitted As Boolean
    Public CMD_ADDROLE As String
    Private Sub secur2_insert_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        ReDim roles(PPSmain.Secur.ds_SecurityRoles.Tables(0).Rows.Count)
        Dim z As Integer
        roles(0) = ""
        For z = 0 To roles.GetUpperBound(0)
            roles(z + 1) = PPSmain.Secur.ds_SecurityRoles.Tables(0).Rows(z)(0)
            Me.ComboBox1.Items.Add(roles(z))
        Next
        'Me.ComboBox1.SelectedIndex = SecurForm.datagrid1.CurrentRowIndex + 1
        Me.ComboBox1.SelectedIndex = PPSmain.Secur.DataGrid1.CurrentRowIndex

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        Me.Close()
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        If Not Me.HTextBox1.Text Is Nothing Then 'If "" <> Trim(thisform.text1.value) Then
            If PPSmain.Secur.SecurityRoles_TransCommitted Then
                PPSmain.Secur.Get_SecurityRoles_Connection()
                PPSmain.Secur.SecurityRoles_Trans = PPSmain.Secur.SecurityRoles_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
                PPSmain.Secur.SecurityRoles_Cmd.Transaction = PPSmain.Secur.SecurityRoles_Trans
                PPSmain.Secur.SecurityRoles_TransCommitted = False
            End If
            Dim da_HaveField As New OdbcDataAdapter
            Dim ds_HaveField As New DataSet
            Dim tq As String = "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE lower(INFORMATION_SCHEMA.COLUMNS.COLUMN_NAME)='cmd_addrole' AND lower(INFORMATION_SCHEMA.COLUMNS.TABLE_NAME)='sysinfo'"
            Try
                PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                da_HaveField.SelectCommand = PPSmain.Secur.SecurityRoles_Cmd
                da_HaveField.Fill(ds_HaveField, "havefield")
                CMD_ADDROLE = ds_HaveField.Tables(0).Rows(0)(0)
            Catch ex As Exception
                CMD_ADDROLE = "sp_addrole"
            End Try

            PPSmain.Secur.SecurityRoles_Cmd.CommandText = CMD_ADDROLE + " '" + Me.HTextBox1.Text.Trim + "'"
            PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
            PPSmain.Secur.ds_SecurityRoles.Clear()
            PPSmain.Secur.Load_SecurityRoles_Data()

            If Not Me.ComboBox1.SelectedText Is Nothing Then '"" <> Trim(thisform.combo1.Displayvalue) Then
                Dim da_RoleRights As New OdbcDataAdapter
                Dim ds_RoleRights As New DataSet
                tq = "select TABLE_NAME, PRIVILEGE_TYPE from INFORMATION_SCHEMA.TABLE_PRIVILEGES where GRANTEE='" + Me.ComboBox1.SelectedText + "' order by table_name"
                Try
                    PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                    da_RoleRights.SelectCommand = PPSmain.Secur.SecurityRoles_Cmd
                    da_RoleRights.Fill(ds_RoleRights, "RoleRights")
                Catch ex As Exception

                End Try
                If ds_RoleRights.Tables(0).Rows.Count > 0 Then
                    Dim z, I As Integer
                    For z = 0 To ds_RoleRights.Tables(0).Rows.Count - 1
                        tq = "GRANT " + ds_RoleRights.Tables(0).Rows(z)(1) + " ON " + ds_RoleRights.Tables(0).Rows(z)(0) + " TO '" + Me.HTextBox1.Text.Trim + "'"
                        PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                        PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
                    Next
                    For I = 0 To PPSmain.Secur.TableRights.GetUpperBound(0)
                        If ds_RoleRights.Tables(0).Rows(z)(0) = PPSmain.Secur.TableRights(I).TableName Then
                            If PPSmain.Secur.TableRights(I).SelectRights Then
                                tq = "GRANT SELECT ON " + PPSmain.Secur.TableRights(I).TableName + " TO '" + Me.HTextBox1.Text + "'"
                                PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                                PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
                            End If
                        End If
                        'update insert rights
                        If PPSmain.Secur.TableRights(I).InsertRights Then
                            tq = "GRANT INSERT ON " + PPSmain.Secur.TableRights(I).TableName + " TO '" + Me.HTextBox1.Text + "'"
                            PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                            PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
                        End If
                        'update update rights
                        If PPSmain.Secur.TableRights(I).UpdateRights Then
                            tq = "GRANT UPDATE ON " + PPSmain.Secur.TableRights(I).TableName + " TO '" + Me.HTextBox1.Text + "'"
                            PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                            PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
                        End If
                        'update delete rights
                        If PPSmain.Secur.TableRights(I).DeleteRights Then
                            tq = "GRANT DELETE ON " + PPSmain.Secur.TableRights(I).TableName + " TO '" + Me.HTextBox1.Text + "'"
                            PPSmain.Secur.SecurityRoles_Cmd.CommandText = tq
                            PPSmain.Secur.SecurityRoles_Cmd.ExecuteNonQuery()
                        End If
                        Exit For
                    Next
                End If
                PPSmain.Secur.ds_TableRights.Clear()
                PPSmain.Secur.Load_Rights_Data()
            End If
            Me.Close()
        End If
    End Sub
End Class