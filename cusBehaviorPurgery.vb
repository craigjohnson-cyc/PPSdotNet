Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorPurgery

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oPurgery As cntPurgery

    Private HasBillingTable As Boolean = False
    Friend AllDataBasesTable As New DataTable
    Friend AllAssessTable As New DataTable

    'Data Adapters
    Friend daStuff As New OdbcDataAdapter
    Friend daDataBases As New OdbcDataAdapter

    'Data Sets
    Friend dsStuff As New DataSet
    Friend dsDatabases As New DataSet

    'Connections
    Private StuffConnection As New OdbcConnection(strconn)
    Private TimeSlipsConnection As New OdbcConnection(strconn)

    'Commands
    Private StuffCmd As OdbcCommand
    Private TimeSlipsCmd As OdbcCommand

    'Transactions
    Private ToDoListTrans As OdbcTransaction
    Private TimeSlipsTrans As OdbcTransaction

    Private lFirstTime As Boolean = True

    Friend Sub ActionOnPurgery_Load(ByRef oCtrl As cntPurgery, ByRef oForm As PPSDotNet.Form1)

        oPurgery = oCtrl
        oMainForm = oForm

        If lFirstTime Then
            lFirstTime = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            FormatContainer()
        Else
            'restarttransactions()
        End If

    End Sub 'ActionOnPurgery_Load

    Private Sub FormatContainer()
        Dim dataray(0, 10)
        dataray(0, 0) = 0
        dataray(0, 1) = 0
        dataray(0, 2) = 0
        dataray(0, 3) = 0
        dataray(0, 4) = True
        dataray(0, 5) = 0
        dataray(0, 6) = 0
        dataray(0, 7) = 0
        dataray(0, 8) = 0
        dataray(0, 9) = 0
        dataray(0, 10) = 0

        With oPurgery
            .Label1.Text = .Label1.Text + " " + Now.ToString
            Dim tq As String = "Select TABLE_NAME from INFORMATION_SCHEMA.TABLES where lower(TABLE_NAME)='billing'"
            Try
                StuffConnection.Open()
                StuffCmd = StuffConnection.CreateCommand
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "billing")
                    If dsStuff.Tables("billing").Rows.Count > 0 Then
                        HasBillingTable = True
                    End If
                Catch ex As Exception
                    HasBillingTable = False
                End Try
            Catch ex As Exception
                MsgBox("Error!  Unable to open database connection.  " + ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
            End Try

            tq = "exec sp_databases"
            Dim numdats As Integer = 0
            Try
                StuffCmd.CommandText = tq
                daDataBases.SelectCommand = StuffCmd
                daDataBases.Fill(dsDatabases, "databases")
            Catch ex As Exception
                MsgBox("Error!  Unable to execute stored procedure sp_databases.  " + ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
            End Try
            AllDataBasesTable.Columns.Add("DataBaseName")
            If dsDatabases.Tables(0).Rows.Count > 0 Then
                Dim DataBasesRow As DataRow
                For Each DataBasesRow In dsDatabases.Tables(0).Rows
                    If Not (DataBasesRow("DATABASE_NAME").toupper = odbcdatabase.ToUpper Or _
                            ("," + DataBasesRow("DATABASE_NAME").toupper + ",").IndexOf("MASTER") >= 0 Or _
                            ("," + DataBasesRow("DATABASE_NAME").toupper + ",").IndexOf("MODEL") >= 0 Or _
                            ("," + DataBasesRow("DATABASE_NAME").toupper + ",").IndexOf("MSDB") >= 0 Or _
                            ("," + DataBasesRow("DATABASE_NAME").toupper + ",").IndexOf("TEMPDB") >= 0) Then
                        AllDataBasesTable.Rows.Add(New Object() {DataBasesRow("DATABASE_NAME")})
                        numdats = numdats + 1
                    End If
                Next
                .Combo1.DataSource = AllDataBasesTable
                .Combo1.DisplayMember = "DataBaseName"
            End If

            Try
                tq = "SELECT KEEPNOTES, KEEPSESS, KEEPSERV, KEEPSTAC, KEEPASSESS,  KEEPREVS,  KEEPAI, KEEPHIST, KEEPELOG,  KEEPACTV, KEEPBILLIN FROM SYSINFO"
                StuffCmd.CommandText = tq
                daStuff.SelectCommand = StuffCmd
                daStuff.Fill(dsStuff, "sysinfo")
            Catch ex As Exception
                MsgBox("Error!  Unable to select from table SYSINFO.  " + ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select SYSINFO")
            End Try
            If dsStuff.Tables("sysinfo").Rows.Count >= 0 Then
                ReDim dataray(dsStuff.Tables("sysinfo").Rows.Count - 1, 10)
                Dim StuffRow As DataRow
                Dim x As Integer = 0
                For Each StuffRow In dsStuff.Tables("sysinfo").Rows
                    dataray(x, 0) = StuffRow("KEEPNOTES")
                    dataray(x, 1) = StuffRow("KEEPSESS")
                    dataray(x, 2) = StuffRow("KEEPSERV")
                    dataray(x, 3) = StuffRow("KEEPSTAC")
                    dataray(x, 4) = StuffRow("KEEPASSESS")
                    dataray(x, 5) = StuffRow("KEEPREVS")
                    dataray(x, 6) = StuffRow("KEEPAI")
                    dataray(x, 7) = StuffRow("KEEPHIST")
                    dataray(x, 8) = StuffRow("KEEPELOG")
                    dataray(x, 9) = StuffRow("KEEPACTV")
                    dataray(x, 10) = StuffRow("KEEPBILLIN")
                Next
            End If
            .Check3.Text = "Remove " + ReferToServ + " older than"
            .Check4.Text = "Remove " + ReferToPlan + " older than"
            .Check3.Refresh()
            .Check4.Refresh()
            If Not HasBillingTable Then
                .Check9.Visible = False
                .NumericUpDown9.Visible = False
                .Label11.Visible = False
            End If
            If dataray(0, 0) > 0 Then
                .Check1.CheckState = CheckState.Checked
            End If
            If dataray(0, 1) > 0 Then
                .Check2.CheckState = CheckState.Checked
            End If
            If dataray(0, 2) > 0 Then
                .Check3.CheckState = CheckState.Checked
            End If
            If dataray(0, 3) > 0 Then
                .Check4.CheckState = CheckState.Checked
            End If
            If dataray(0, 5) > 0 Then
                .Check5.CheckState = CheckState.Checked
            End If
            If dataray(0, 6) > 0 Then
                .Check6.CheckState = CheckState.Checked
            End If
            If dataray(0, 7) > 0 Then
                .Check7.CheckState = CheckState.Checked
            End If
            If dataray(0, 8) > 0 Then
                .Check8.CheckState = CheckState.Checked
            End If
            If dataray(0, 9) > 0 Then
                .Check9.CheckState = CheckState.Checked
            End If
            If dataray(0, 10) > 0 Then
                .Check10.CheckState = CheckState.Checked
            End If
            .Refresh()
        End With 'oPurgery
    End Sub

    Private Sub PerformLogicBindings()
        With oPurgery
            AddHandler .FormApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .FormOK.Click, AddressOf ActionOn_OK_Click

        End With 'oPurgery
    End Sub
    Friend Sub ActionOn_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        DoDaPurge()
        'oPurgery.Close()

    End Sub 'ActionOnFormOK_Click

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        DoDaPurge()

    End Sub 'ActionOnFormApply_Click

    Private Sub DoDaPurge()

        Dim ArchPlans As String = ""
        Dim DelPlans As String = ""

        With oPurgery
            If .Check10.Visible And .Check10.CheckState = CheckState.Checked And "" = .Combo1.SelectedText.Trim Then
                MsgBox("Cannot archive unless a target database is selected.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Please Select a DataBase")
                .Combo1.Focus()
                Exit Sub
            End If
            If .Check10.Visible And .Check10.CheckState = CheckState.Checked And "" <> .Combo1.SelectedText.Trim Then
                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].STAFF ( " + tabfiestr("STAFF", "") + " ) SELECT " + tabfiestr("STAFF", "NEWSTAFF") + " FROM STAFF AS NEWSTAFF JOIN CLIENTS ON CLIENTS.RESP_KEY=NEWSTAFF.STAFF_KEY LEFT OUTER JOIN " + .Combo1.SelectedText + ".[dbo].STAFF AS OLDSTAFF ON "
                    ArchPlans = ArchPlans + "NEWSTAFF.STAFF_KEY=OLDSTAFF.STAFF_KEY WHERE OLDSTAFF.STAFF_KEY IS NULL AND CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+"NEWSTAFF.STAFF_KEY=OLDSTAFF.STAFF_KEY WHERE OLDSTAFF.STAFF_KEY IS NULL AND CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].STAFF" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].CLIENTS ( " + tabfiestr("CLIENTS", "") + " ) SELECT " + tabfiestr("CLIENTS", "") + " FROM CLIENTS WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].CLIENTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].OBJECTIV ( " + tabfiestr("OBJECTIV", "") + " ) SELECT " + tabfiestr("OBJECTIV", "") + " FROM OBJECTIV JOIN CLIENTS ON OBJECTIV.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+"CLIENTS.DISCH_DATE < '"+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].OBJECTIV" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].AI ( " + tabfiestr("AI", "") + " ) SELECT " + tabfiestr("AI", "") + " FROM AI JOIN CLIENTS ON AI.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].AI" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].GOALS ( " + tabfiestr("GOALS", "") + " ) SELECT " + tabfiestr("GOALS", "") + " FROM GOALS JOIN CLIENTS ON GOALS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].GOALS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].PLANS ( " + tabfiestr("PLANS", "") + " ) SELECT " + tabfiestr("PLANS", "") + " FROM PLANS JOIN CLIENTS ON PLANS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].PLANS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BTARGETS ( " + tabfiestr("BTARGETS", "") + " ) SELECT " + tabfiestr("BTARGETS", "") + " FROM BTARGETS JOIN CLIENTS ON BTARGETS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BTARGETS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try


                '*!*	  archplans="INSERT "+.Combo1.SelectedText.Trim+".[dbo].LIV_UNIT (  ) SELECT "+tabfiestr("LIV_UNIT")+" FROM OBJECTIV JOIN CLIENTS ON LIV_UNIT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                '*!*	  archplans=archplans+"CLIENTS.DISCH_DATE < '"+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                '*!*	  oConnection.Execute(archplans)
                Try
                    DelPlans = "DELETE PLANS FROM PLANS JOIN CLIENTS ON PLANS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete PLANS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BRESPONSEPLAN ( " + tabfiestr("BRESPONSEPLAN", "") + " ) SELECT " + tabfiestr("BRESPONSEPLAN", "") + " FROM BRESPONSEPLAN JOIN CLIENTS ON BRESPONSEPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BRESPONSEPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BRESPONSEPLAN FROM BRESPONSEPLAN JOIN CLIENTS ON BRESPONSEPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BRESPONSEPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].EVENTLOG ( " + tabfiestr("EVENTLOG", "") + " ) SELECT " + tabfiestr("EVENTLOG", "") + " FROM EVENTLOG JOIN CLIENTS ON EVENTLOG.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].EVENTLOG" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE EVENTLOG FROM EVENTLOG JOIN CLIENTS ON EVENTLOG.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) 
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete EVENTLOG" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BEHAVIOR ( " + tabfiestr("BEHAVIOR", "") + " ) SELECT " + tabfiestr("BEHAVIOR", "") + " FROM BEHAVIOR JOIN CLIENTS ON BEHAVIOR.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BEHAVIOR" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BEHAVIOR FROM BEHAVIOR JOIN CLIENTS ON BEHAVIOR.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) 
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BEHAVIOR" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BWATCH ( " + tabfiestr("BWATCH", "") + " ) SELECT " + tabfiestr("BWATCH", "") + " FROM BWATCH JOIN CLIENTS ON BWATCH.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BWATCH" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BWATCH FROM BWATCH JOIN CLIENTS ON BWATCH.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) 
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BWATCH" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].REVIEWS ( " + tabfiestr("REVIEWS", "") + " ) SELECT " + tabfiestr("REVIEWS", "") + " FROM REVIEWS JOIN CLIENTS ON REVIEWS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"  '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].REVIEWS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE REVIEWS FROM REVIEWS JOIN CLIENTS ON REVIEWS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete REVIEWS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].ASSISDEV ( " + tabfiestr("ASSISDEV", "") + " ) SELECT " + tabfiestr("ASSISDEV", "") + " FROM ASSISDEV JOIN CLIENTS ON ASSISDEV.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].ASSISDEV" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE ASSISDEV FROM ASSISDEV JOIN CLIENTS ON ASSISDEV.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete ASSISDEV" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].GRANTS ( " + tabfiestr("GRANTS", "") + " ) SELECT " + tabfiestr("GRANTS", "") + " FROM GRANTS JOIN CLIENTS ON GRANTS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" '  archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].GRANTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE GRANTS FROM GRANTS JOIN CLIENTS ON GRANTS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete GRANTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BEHFACTR ( " + tabfiestr("BEHFACTR", "") + " ) SELECT " + tabfiestr("BEHFACTR", "") + " FROM BEHFACTR JOIN CLIENTS ON BEHFACTR.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'archplans=archplans+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BEHFACTR" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BEHFACTR FROM BEHFACTR JOIN CLIENTS ON BEHFACTR.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BEHFACTR" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].SCHEDULE ( " + tabfiestr("SCHEDULE", "") + " ) SELECT " + tabfiestr("SCHEDULE", "") + " FROM SCHEDULE JOIN CLIENTS ON SCHEDULE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].SCHEDULE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE SCHEDULE FROM SCHEDULE JOIN CLIENTS ON SCHEDULE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete SCHEDULE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].HYPOTHES ( " + tabfiestr("HYPOTHES", "") + " ) SELECT " + tabfiestr("HYPOTHES", "") + " FROM HYPOTHES JOIN CLIENTS ON HYPOTHES.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].HYPOTHES" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE HYPOTHES FROM HYPOTHES JOIN CLIENTS ON HYPOTHES.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete HYPOTHES" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BEHINTER ( " + tabfiestr("BEHINTER", "") + " ) SELECT " + tabfiestr("BEHINTER", "") + " FROM BEHINTER JOIN CLIENTS ON BEHINTER.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BEHINTER" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BEHINTER FROM BEHINTER JOIN CLIENTS ON BEHINTER.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BEHINTER" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].RECOMMENDATIONS ( " + tabfiestr("RECOMMENDATIONS", "") + " ) SELECT " + tabfiestr("RECOMMENDATIONS", "") + " FROM RECOMMENDATIONS JOIN CLIENTS ON RECOMMENDATIONS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE "
                    ArchPlans = ArchPlans + "<>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].RECOMMENDATIONS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE RECOMMENDATIONS FROM RECOMMENDATIONS JOIN CLIENTS ON RECOMMENDATIONS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete RECOMMENDATIONS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].MEDS ( " + tabfiestr("MEDS", "") + " ) SELECT " + tabfiestr("MEDS", "") + " FROM MEDS JOIN CLIENTS ON MEDS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].MEDS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE MEDS FROM MEDS JOIN CLIENTS ON MEDS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete MEDS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].STAYS ( " + tabfiestr("STAYS", "") + " ) SELECT " + tabfiestr("STAYS", "") + " FROM STAYS JOIN CLIENTS ON STAYS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].STAYS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE STAYS FROM STAYS JOIN CLIENTS ON STAYS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete STAYS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BPREVENT ( " + tabfiestr("BPREVENT", "") + " ) SELECT " + tabfiestr("BPREVENT", "") + " FROM BPREVENT JOIN CLIENTS ON BPREVENT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BPREVENT" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BPREVENT FROM BPREVENT JOIN CLIENTS ON BPREVENT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BPREVENT" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].SERVOBJ ( " + tabfiestr("SERVOBJ", "") + " ) SELECT " + tabfiestr("SERVOBJ", "") + " FROM SERVOBJ JOIN CLIENTS ON SERVOBJ.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE"
                    ArchPlans = ArchPlans + " < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].SERVOBJ" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE SERVOBJ FROM SERVOBJ JOIN CLIENTS ON SERVOBJ.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete SERVOBJ" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].DOCUMENTHISTORY ( " + tabfiestr("DOCUMENTHISTORY", "") + " ) SELECT " + tabfiestr("DOCUMENTHISTORY", "") + " FROM DOCUMENTHISTORY JOIN CLIENTS ON DOCUMENTHISTORY.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE "
                    ArchPlans = ArchPlans + "<>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].DOCUMENTHISTORY" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE DOCUMENTHISTORY FROM DOCUMENTHISTORY JOIN CLIENTS ON DOCUMENTHISTORY.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete DOCUMENTHISTORY" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].PROGNOTE ( " + tabfiestr("PROGNOTE", "") + " ) SELECT " + tabfiestr("PROGNOTE", "") + " FROM PROGNOTE JOIN CLIENTS ON PROGNOTE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].PROGNOTE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE PROGNOTE FROM PROGNOTE JOIN CLIENTS ON PROGNOTE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete PROGNOTE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENTS_DONE ( " + tabfiestr("ASSESSMENTS_DONE", "") + " ) SELECT " + tabfiestr("ASSESSMENTS_DONE", "") + " FROM ASSESSMENTS_DONE JOIN CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE "
                    ArchPlans = ArchPlans + "<>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENTS_DONE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENT_SECTION_DONE ( " + tabfiestr("ASSESSMENT_SECTION_DONE", "") + " ) SELECT " + tabfiestr("ASSESSMENT_SECTION_DONE", "") + " FROM ASSESSMENT_SECTION_DONE JOIN ASSESSMENTS_DONE ON ASSESSMENTS_DONE.ASMDONE_KEY=ASSESSMENT_SECTION_DONE.ASMDONE_KEY JOIN "
                    ArchPlans = ArchPlans + "CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENT_SECTION_DONE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENT_ANSWERS ( " + tabfiestr("ASSESSMENT_ANSWERS", "") + " ) SELECT " + tabfiestr("ASSESSMENT_ANSWERS", "") + " FROM ASSESSMENT_ANSWERS JOIN ASSESSMENT_SECTION_DONE ON ASSESSMENT_ANSWERS.ASECTION_KEY=ASSESSMENT_SECTION_DONE.ASECTION_KEY "
                    ArchPlans = ArchPlans + "JOIN ASSESSMENTS_DONE ON ASSESSMENTS_DONE.ASMDONE_KEY=ASSESSMENT_SECTION_DONE.ASMDONE_KEY JOIN CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].ASSESSMENT_ANSWERS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE ASSESSMENT_ANSWERS FROM ASSESSMENT_ANSWERS JOIN ASSESSMENT_SECTION_DONE ON ASSESSMENT_ANSWERS.ASECTION_KEY=ASSESSMENT_SECTION_DONE.ASECTION_KEY JOIN ASSESSMENTS_DONE ON ASSESSMENTS_DONE.ASMDONE_KEY=ASSESSMENT_SECTION_DONE.ASMDONE_KEY "
                    DelPlans = DelPlans + "JOIN CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete ASSESSMENTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE ASSESSMENT_SECTION_DONE FROM ASSESSMENT_SECTION_DONE JOIN ASSESSMENTS_DONE ON ASSESSMENTS_DONE.ASMDONE_KEY=ASSESSMENT_SECTION_DONE.ASMDONE_KEY JOIN CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 "
                    DelPlans = DelPlans + "AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete ASSESSMENT_SECTION_DONE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE ASSESSMENTS_DONE FROM ASSESSMENTS_DONE JOIN CLIENTS ON ASSESSMENTS_DONE.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete ASSESSMENTS_DONE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].TEAMMEMB ( " + tabfiestr("TEAMMEMB", "") + " ) SELECT " + tabfiestr("TEAMMEMB", "") + " FROM TEAMMEMB JOIN CLIENTS ON TEAMMEMB.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].TEAMMEMB" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE TEAMMEMB FROM TEAMMEMB JOIN CLIENTS ON TEAMMEMB.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete TEAMMEMB" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].NEEDS ( " + tabfiestr("NEEDS", "") + " ) SELECT " + tabfiestr("NEEDS", "") + " FROM NEEDS JOIN CLIENTS ON NEEDS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].NEEDS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE NEEDS FROM NEEDS JOIN CLIENTS ON NEEDS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete NEEDS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].DSM4DIAG ( " + tabfiestr("DSM4DIAG", "") + " ) SELECT " + tabfiestr("DSM4DIAG", "") + " FROM DSM4DIAG JOIN CLIENTS ON DSM4DIAG.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].DSM4DIAG" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE DSM4DIAG FROM DSM4DIAG JOIN CLIENTS ON DSM4DIAG.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete DSM4DIAG" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BPREVENTPLAN ( " + tabfiestr("BPREVENTPLAN", "") + " ) SELECT " + tabfiestr("BPREVENTPLAN", "") + " FROM BPREVENTPLAN JOIN CLIENTS ON BPREVENTPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BPREVENTPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BPREVENTPLAN FROM BPREVENTPLAN JOIN CLIENTS ON BPREVENTPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BPREVENTPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].ENROLL ( " + tabfiestr("ENROLL", "") + " ) SELECT " + tabfiestr("ENROLL", "") + " FROM ENROLL JOIN CLIENTS ON ENROLL.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    ArchPlans = ArchPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].ENROLL" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE ENROLL FROM ENROLL JOIN CLIENTS ON ENROLL.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete ENROLL" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].BREPLACEPLAN ( " + tabfiestr("BREPLACEPLAN", "") + " ) SELECT " + tabfiestr("BREPLACEPLAN", "") + " FROM BREPLACEPLAN JOIN CLIENTS ON BREPLACEPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' "
                    ArchPlans = ArchPlans + "AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].BREPLACEPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BREPLACEPLAN FROM BREPLACEPLAN JOIN CLIENTS ON BREPLACEPLAN.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BREPLACEPLAN" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].PLACEMENT ( " + tabfiestr("PLACEMENT", "") + " ) SELECT " + tabfiestr("PLACEMENT", "") + " FROM PLACEMENT JOIN CLIENTS ON PLACEMENT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].PLACEMENT" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE PLACEMENT FROM PLACEMENT JOIN CLIENTS ON PLACEMENT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete PLACEMENT" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].CONTACTS ( " + tabfiestr("CONTACTS", "") + " ) SELECT " + tabfiestr("CONTACTS", "") + " FROM CONTACTS JOIN CLIENTS ON CONTACTS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].CONTACTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE CONTACTS FROM CONTACTS JOIN CLIENTS ON CONTACTS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete CONTACTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    ArchPlans = "INSERT " + .Combo1.SelectedText.Trim + ".[dbo].STRENGTHS ( " + tabfiestr("STRENGTHS", "") + " ) SELECT " + tabfiestr("STRENGTHS", "") + " FROM STRENGTHS JOIN CLIENTS ON STRENGTHS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND "
                    ArchPlans = ArchPlans + "CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(ArchPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to insert " + .Combo1.SelectedText.Trim + ".[dbo].STRENGTHS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE STRENGTHS FROM STRENGTHS JOIN CLIENTS ON STRENGTHS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"
                    DelPlans = DelPlans + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete STRENGTHS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE GOALS FROM GOALS JOIN CLIENTS ON GOALS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete GOALS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE BTARGETS FROM BTARGETS JOIN CLIENTS ON BTARGETS.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete BTARGETS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                '**delplans="DELETE LIV_UNIT FROM LIV_UNIT JOIN CLIENTS ON LIV_UNIT.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '"+DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) +"'"
                '**oConnection.Execute(delplans)

                Try
                    DelPlans = "DELETE OBJECTIV FROM OBJECTIV JOIN CLIENTS ON OBJECTIV.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete OBJECTIV" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE AI FROM AI JOIN CLIENTS ON AI.CLIENT_KEY=CLIENTS.CLIENT_KEY WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete AI" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try

                Try
                    DelPlans = "DELETE CLIENTS WHERE CLIENTS.IS_CURRENT=0 AND CLIENTS.DISCH_DATE <>'01/01/1900' AND CLIENTS.DISCH_DATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete CLIENTS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try


                '*!*	client_key	plans
                '*!*	client_key	bresponseplan
                '*!*	client_key	eventlog
                '*!*	client_key	behavior
                '*!*	client_key	objectiv
                '*!*	client_key	bwatch
                '*!*	client_key	reviews
                '*!*	client_key	assisdev
                '*!*	client_key	grants
                '*!*	client_key	behfactr
                '*!*	client_key	schedule
                '*!*	client_key	hypothes
                '*!*	client_key	behinter
                '*!*	client_key	clients
                '*!*	client_key	recommendations
                '*!*	client_key	meds
                '*!*	client_key	stays
                '*!*	client_key	bprevent
                '*!*	client_key	servobj
                '*!*	client_key	documenthistory
                '*!*	client_key	prognote
                '*!*	client_key	assessments
                '*!*	client_key	teammemb
                '*!*	client_key	needs
                '*!*	client_key	dsm4diag
                '*!*	client_key	ai
                '*!*	client_key	bpreventplan
                '*!*	client_key	assessments_done
                '*!*	client_key	enroll
                '*!*	client_key	provider
                '*!*	client_key	breplaceplan
                '*!*	client_key	placement
                '*!*	client_key	goals
                '*!*	client_key	btargets
                '*!*	client_key	contacts
                '*!*	client_key	strengths

            End If
            'DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown10.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) 
            If .Check1.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE PROGNOTE WHERE MON_ENDING < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown1.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'" 'dtoc(gomonth(date()-day(date()),-.spinner1.value)+1)+"'")
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete PROGNOTE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check2.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE SESSIONS WHERE DDATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown2.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete SESSIONS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check3.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE SERVOBJ WHERE PLAN_KEY=0 AND TARGET < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown3.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete SERVOBJ" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check4.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE SERVOBJ FROM SERVOBJ JOIN PLANS ON SERVOBJ.PLAN_KEY=PLANS.PLAN_KEY WHERE PLANS.EFFECTIVE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown4.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete SERVOBJ" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check5.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE REVIEWS WHERE MON_ENDING < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown5.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete REVIEWS" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check6.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE AI_INJUR FROM AI_INJUR JOIN AI ON AI_INJUR.AI_KEY=AI.AI_KEY WHERE AI.DDATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown6.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete AI_INJUR" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
                Try
                    DelPlans = "DELETE AI WHERE AI.DDATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown6.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete AI" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check7.CheckState = CheckState.Checked Then
                Try
                    '*DelPlans = "DELETE SESSIONS FROM SESSHIST JOIN OBJECTIV ON OBJECTIV.OBJ_KEY=SESSHIST.OBJ_KEY WHERE OBJECTIV.IS_CURRENT=0 AND OBJECTIV.TERMDATE < '"+dtoc(gomonth(date()-day(date()),-.spinner7.value)+1)+"'")
                    '*DelPlans = "DELETE PROGHIST FROM PROGHIST JOIN OBJECTIV ON OBJECTIV.OBJ_KEY=PROGHIST.OBJ_KEY WHERE OBJECTIV.IS_CURRENT=0 AND OBJECTIV.TERMDATE < '"+dtoc(gomonth(date()-day(date()),-.spinner7.value)+1)+"'")
                    DelPlans = "DELETE OBJECTIV WHERE IS_CURRENT=0 AND TERMDATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown7.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete OBJECTIV" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check8.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE EVENTLOG WHERE NOTEDATE < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown8.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete EVENTLOG" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            If .Check9.CheckState = CheckState.Checked Then
                Try
                    DelPlans = "DELETE PROGNOTE WHERE MON_ENDING < '" + DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Month, .NumericUpDown9.Value * -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) + "'"
                    Dim oAdapt As New OdbcCommand(DelPlans, StuffConnection)
                    oAdapt.Connection.Open()
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to delete PROGNOTE" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ArchPlans, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
                End Try
            End If
            'do dropconn
        End With 'oPurgery

    End Sub
    Private Function tabfiestr(ByRef tabnam As String, ByRef aliasnam As String) As String
        'parameters(tabnam, aliasnam)
        Dim TableFieldList As String = ""
        Dim tq As String = ""
        'If alisnam.Trim = "" Then 'If pcount() < 2 Then
        '    alisnam = tabnam
        'End If
        Try
            tq = "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE lower(INFORMATION_SCHEMA.COLUMNS.TABLE_NAME)='" + tabnam + "'"
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, tabnam)
        Catch ex As Exception
            MsgBox("Error!  Unable to select from table " + tabnam + ".  " + ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select " + tabnam)
        End Try
        If dsStuff.Tables(tabnam).Rows.Count >= 0 Then
            Dim StuffRow As DataRow
            Dim x As Integer = 0
            For Each StuffRow In dsStuff.Tables("sysinfo").Rows
                If Not StuffRow("COLUMN_NAME").tolower.trim = "timestamp_column" Then
                    TableFieldList = TableFieldList + ", " + +aliasnam.Trim + IIf("" = aliasnam.Trim, "", ".") + StuffRow("COLUMN_NAME")
                End If
            Next
        End If


        'For z = 0 To tablestru.fields.count - 1
        '    If lower(tablestru.fields(z).name) <> "timestamp_column" Then
        '        tablefieldlist = tablefieldlist + ", " + aliasnam + IIf("" = aliasnam, "", ".") + tablestru.fields(z).name
        '    End If
        'Next
        'tablefieldlist = subs(tablefieldlist, 3)
        'tablestru.close()
        'tablestru = ""
        'release(tablestru)
        'Return tablefieldlist




    End Function



End Class
