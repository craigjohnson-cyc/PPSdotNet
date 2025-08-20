Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorAnotherObj

    Friend AnotherObjForm 'As Windows.Forms.Form
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend ratio As Double
    Friend CliKey As Integer

    Friend da_Cli As New OdbcDataAdapter
    Friend ds_Cli As New DataSet
    Friend CliConnection As New OdbcConnection(strconn)
    Friend CliCmd As OdbcCommand
    Friend CliTrans As OdbcTransaction
    Friend CliTransCommitted As Boolean

    Friend da_Obj As New OdbcDataAdapter
    Friend ds_Obj As New DataSet
    Friend ObjConnection As New OdbcConnection(strconn)
    Friend ObjCmd As OdbcCommand
    Friend ObjTrans As OdbcTransaction
    Friend ObjConnectionOpen As Boolean

    Friend Structure struAllpObj
        Friend LongTitle As String
        Friend ObjKey As Integer
        Friend ObjNo As String
        Friend ProgTitle As String
    End Structure
    Friend AllCliWithObj() As struClients
    Friend AllpObj() As struAllpObj

    Friend Sub ActionOnAnotherOBJ_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        AnotherObjForm = PPSmain.AnotherOBJ

        With AnotherObjForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            origHeight = .ClientSize.Height
            origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            ResizeMe2(AnotherObjForm)
            ObjConnectionOpen = False
            Try
                CliConnection.Open()
                CliCmd = CliConnection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
            CliKey = openclikey
            Dim cq As String = "select rtrim(lname)+' '+rtrim(fname)+' '+rtrim(mname) as fullname, client_key from clients where (select top 1 objectiv.priority from objectiv where objectiv.client_key=clients.client_key)=1 order by clients.lname, clients.fname, clients.mname"
            Try
                CliCmd.CommandText = cq
                da_Cli.SelectCommand = CliCmd
                'Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_cli)
                da_Cli.Fill(ds_Cli, "clients")
            Catch ex As Exception
                MsgBox("Error: Unable to access Clients - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SecurityRoles")
            End Try
            Dim alobdex As Integer = 0
            If ds_Cli.Tables("clients").Rows.Count > 0 Then
                ReDim AllCliWithObj(ds_Cli.Tables("clients").Rows.Count - 1)
                For alobdex = 0 To ds_Cli.Tables("clients").Rows.Count - 1
                    AllCliWithObj(alobdex).clifull = ds_Cli.Tables("clients").Rows(alobdex)(0)
                    AllCliWithObj(alobdex).clikey = ds_Cli.Tables("clients").Rows(alobdex)(1)
                Next
            Else
                ReDim AllCliWithObj(0)
                AllCliWithObj(0).clifull = ""
                AllCliWithObj(0).clikey = -9
            End If
            Dim z As Integer
            For z = 0 To AllCliWithObj.GetUpperBound(0)
                .ComboBox1.Items.Add(AllCliWithObj(z).clifull)
            Next
            LoadOBJs()
            .ComboBox1.SelectedIndex = 0
            If openclikey > 0 Then
                For z = 0 To AllCliWithObj.GetUpperBound(0)
                    If AllCliWithObj(z).clikey = openclikey Then
                        .ComboBox1.SelectedIndex = z
                        Exit For
                    End If
                Next
            End If

        End With 'AnotherObjForm
    End Sub 'ActionOnAnotherOBJ_Load

    Private Sub LoadOBJs()
        If ObjConnectionOpen Then
            Try
                ObjConnection.Open()
                ObjCmd = CliConnection.CreateCommand
                ObjConnectionOpen = True
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Objectiv table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        Else
            ds_Obj.Clear()
        End If
        With AnotherObjForm
            Dim oq As String = "select objno,progtitle,priority,obj_key from objectiv where client_key=" + .CliKey.ToString.Trim + " order by objno"
            Try
                ObjCmd.CommandText = oq
                da_Obj.SelectCommand = ObjCmd
                'Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_cli)
                da_Obj.Fill(ds_Obj, "objectiv")
            Catch ex As Exception
                MsgBox("Error: Unable to access Clients - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SecurityRoles")
            End Try
            Dim alobdex As Integer = 0
            If ds_Obj.Tables(0).Rows.Count > 0 Then
                ReDim AllpObj(ds_Obj.Tables(0).Rows.Count - 1)
                For alobdex = 0 To ds_Obj.Tables(0).Rows.Count - 1
                    If ds_Obj.Tables(0).Rows(alobdex)(2) Then 'oObjectiv.fields("priority").value Then
                        '.allpobj[alobdex,1]=ltrim(trim(oObjectiv.fields("objno").value))+" "+trim(oObjectiv.fields("progtitle").value)+iif(oObjectiv.fields("priority").value,""," (Hold)")
                        .AllpObj(alobdex).LongTitle = ds_Obj.Tables(0).Rows(alobdex)(0).trim + " " + ds_Obj.Tables(0).Rows(alobdex)(1).Trim
                        .AllpObj(alobdex).ObjKey = ds_Obj.Tables(0).Rows(alobdex)(3) 'oObjectiv.fields("obj_key").value
                        .AllpObj(alobdex).ObjNo = ds_Obj.Tables(0).Rows(alobdex)(0) 'oObjectiv.fields("objno").value
                        .AllpObj(alobdex).ProgTitle = ds_Obj.Tables(0).Rows(alobdex)(1) 'oObjectiv.fields("progtitle").value
                    End If
                Next
            Else
                ReDim .AllpObj(0)
                .AllpObj(0).LongTitle = ""
                .AllpObj(0).ObjKey = -9
                .AllpObj(0).ObjNo = ""
                .AllpObj(0).ProgTitle = ""
            End If
            .ComboBox2.Items.Clear()
            Dim z As Integer
            For z = 0 To AllpObj.GetUpperBound(0)
                .ComboBox2.Items.Add(AllpObj(z).LongTitle)
            Next
            .ComboBox2.SelectedIndex = 0
        End With 'AnotherObjForm

    End Sub 'LoadOBJs

    Friend Sub ActionOnComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        AnotherObjForm.CliKey = AnotherObjForm.AllCliWithObj(AnotherObjForm.ComboBox1.SelectedIndex).clikey
        LoadOBJs()

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        openclikey = Me.CliKey
        OpenObj(0).OpenObjKey = AllpObj(AnotherObjForm.ComboBox2.SelectedIndex).ObjKey
        OpenObj(0).OpenObjNo = AllpObj(AnotherObjForm.ComboBox2.SelectedIndex).ObjNo
        OpenObj(0).OpenObjName = AllpObj(AnotherObjForm.ComboBox2.SelectedIndex).ProgTitle
        Try
            CliConnection.Close()
        Catch ex As Exception
        End Try
        Try
            ObjConnection.Close()
        Catch ex As Exception
        End Try
        ds_Cli.Dispose()
        da_Cli.Dispose()
        ds_Obj.Dispose()
        da_Cli.Dispose()

    End Sub 'ActionOnButton1_Click

    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            CliConnection.Close()
        Catch ex As Exception
        End Try
        Try
            ObjConnection.Close()
        Catch ex As Exception
        End Try
        ds_Cli.Dispose()
        da_Cli.Dispose()
        ds_Obj.Dispose()
        da_Cli.Dispose()

    End Sub 'ActionOnButton2_Click
End Class
