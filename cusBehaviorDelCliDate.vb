Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorDelCliDate

    Friend DelCliDateForm As Object
    Friend daStays As New OdbcDataAdapter
    Friend dsStays As New DataSet
    Private StaysConnection As New OdbcConnection(strconn)
    Private StaysCmd As OdbcCommand

    Friend Sub DelCliDate_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        DelCliDateForm = PPSmain.DelCliDate

    End Sub
    Private Function GetStaysConnection() As OdbcConnection
        Try
            StaysConnection.Open()
            StaysCmd = StaysConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return StaysConnection

    End Function

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim Skey As Integer = -9
        With DelCliDateForm
            If .DateTimePicker1.Value >= #1/1/1900# And .DateTimePicker1.Value <= DateAdd(DateInterval.Day, 14, Now) Then 'date()+14
                'PPSmain.findcli.dsCli.Tables(0).Rows(Math.Max(0, PPSmain.findcli.DataGrid1.CurrentRowIndex))(3) = Me.DateTimePicker1.Value 'dtoc(Me.text1.value)
                PPSmain.findcli.TermDate = .DateTimePicker1.Value 'dtoc(Me.text1.value)
                'tranmodi="update clients set clients.deldate='"+findcliform.gsel1.dataray[findcliform.gsel1.list.listindex,4]+"' where clients.client_key="+ltrim(str(findcliform.gsel1.dataray[findcliform.gsel1.list.listindex,6]))
                'FindCliForm.deferredupdatecount = FindCliForm.deferredupdatecount + 1
                'dimension findcliform.deferredupdates[findcliform.deferredupdatecount]
                'findcliform.deferredupdates[findcliform.deferredupdatecount]=tranmodi
                'skey = -9
                GetStaysConnection()
                Dim StayQ As String = ""
                'stayq="SELECT STAY_KEY FROM STAYS WHERE CLIENT_KEY='"+ltrim(str(findcliform.gsel1.dataray[findcliform.gsel1.list.listindex,6],15))+"' AND WENTTO_KEY=0"
                'StayQ = "SELECT STAY_KEY FROM STAYS WHERE CLIENT_KEY='" + PPSmain.findcli.dsCli.Tables(0).Rows(Math.Max(0, PPSmain.findcli.DataGrid1.CurrentRowIndex))(10) + "' AND WENTTO_KEY=0"
                StayQ = "SELECT STAY_KEY FROM STAYS WHERE CLIENT_KEY='" + PPSmain.findcli.TermCliKey.ToString.Trim + "' AND WENTTO_KEY=0"

                Try
                    StaysCmd.CommandText = StayQ
                    daStays.SelectCommand = StaysCmd
                    daStays.Fill(dsStays, "Stays")
                Catch ex As Exception
                    MsgBox("Error: Unable to access Stays table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Stays")
                End Try
                If dsStays.Tables(0).Rows.Count > 0 Then
                    Skey = dsStays.Tables(0).Rows(0)(0)
                End If
                If Skey > 0 Then
                    StayQ = "update stays set wentto_key=-1, leftdate='" + .DateTimePicker1.Value.ToString + "' where stay_key='" + Skey.ToString.Trim + "'"
                    StaysCmd.CommandText = StayQ
                    Try
                        StaysCmd.ExecuteNonQuery()
                    Catch ex2 As Exception
                        MsgBox("Unable to update Stays record.  Please update manually", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    End Try
                End If
                Try
                    StaysConnection.Close()
                Catch ex As Exception
                End Try
                .Close()
            Else
                MsgBox("Invalid date.  Discharge date cannont be more than 14 days in the future!", MsgBoxStyle.OkOnly)
            End If
        End With 'DelCliDateForm

    End Sub 'ActionOnButton1_Click

    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'If FindCliForm.command1.visible Then
        'Else
        '    FindCliForm.command1.visible = False
        '    FindCliForm.formapply.visible = False
        'End If
        'Me.release()
        DelCliDateForm.Close()

    End Sub 'ActionOnButton2_Click
End Class
